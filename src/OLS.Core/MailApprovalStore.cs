using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;

namespace OLS.Core
{
    public sealed class MailApprovalBinding
    {
        internal MailApprovalBinding(object issuer, string windowsSid, string clientId, string profileId,
            string documentId, string contentVersion, TimeSpan tokenExpiresAt)
        {
            Issuer = issuer;
            WindowsSid = Required(windowsSid, nameof(windowsSid));
            ClientId = Required(clientId, nameof(clientId));
            ProfileId = Required(profileId, nameof(profileId));
            DocumentId = Required(documentId, nameof(documentId));
            ContentVersion = Required(contentVersion, nameof(contentVersion));
            TokenExpiresAt = tokenExpiresAt;

            var bytes = new byte[16];
            using (var random = RandomNumberGenerator.Create())
                random.GetBytes(bytes);
            MailToken = BitConverter.ToString(bytes).Replace("-", string.Empty).ToLowerInvariant();
        }

        internal object Issuer { get; }
        public string WindowsSid { get; }
        public string ClientId { get; }
        public string ProfileId { get; }
        public string MailToken { get; }
        public string DocumentId { get; }
        public string ContentVersion { get; }
        public TimeSpan TokenExpiresAt { get; }

        private static string Required(string value, string name) =>
            string.IsNullOrWhiteSpace(value) ? throw new ArgumentException("A binding value is required.", name) : value;
    }

    public sealed class MailApprovalResult
    {
        internal MailApprovalResult(string code, bool retryable = false, Guid? approvalId = null,
            int expiresInSeconds = 0, bool notify = false)
        {
            Code = code;
            Retryable = retryable;
            ApprovalId = approvalId;
            ExpiresInSeconds = expiresInSeconds;
            Notify = notify;
        }

        public string Code { get; }
        public bool Retryable { get; }
        public Guid? ApprovalId { get; }
        public int ExpiresInSeconds { get; }
        public bool Notify { get; }
        public bool MayReleaseBody => Code == "approval_granted";
    }

    public sealed class PendingApprovalSnapshot
    {
        internal PendingApprovalSnapshot(MailApprovalBinding binding, Guid approvalId, TimeSpan expiresAt)
        {
            Binding = binding;
            ApprovalId = approvalId;
            ExpiresAt = expiresAt;
        }

        internal MailApprovalBinding Binding { get; }
        public Guid ApprovalId { get; }
        public string ClientId => Binding.ClientId;
        public string ProfileId => Binding.ProfileId;
        public string DocumentId => Binding.DocumentId;
        public TimeSpan ExpiresAt { get; }
    }

    // Keep one instance in the trusted approval coordinator shared by the client transports.
    // The host authorizes each call before consulting this store.
    public sealed class MailApprovalStore
    {
        private static readonly TimeSpan TokenLifetime = TimeSpan.FromMinutes(5);
        private static readonly TimeSpan TicketLifetime = TimeSpan.FromSeconds(120);
        private static readonly TimeSpan MaxWait = TimeSpan.FromSeconds(20);
        private const int MaxPendingPerClient = 3;
        private readonly object _sync = new object();
        private readonly object _issuer = new object();
        private readonly Func<TimeSpan> _elapsed;
        private readonly Dictionary<string, Ticket> _tickets = new Dictionary<string, Ticket>(StringComparer.Ordinal);

        public MailApprovalStore(Func<TimeSpan>? elapsed = null)
        {
            var stopwatch = Stopwatch.StartNew();
            _elapsed = elapsed ?? (() => stopwatch.Elapsed);
        }

        // The trusted Outlook UI subscribes once and dispatches the notification to its UI thread.
        public event Action<PendingApprovalSnapshot>? ApprovalRequested;

        // Issue from the authenticated search context, then resolve the opaque token in that same context.
        public MailApprovalBinding IssueBinding(string windowsSid, string clientId, string profileId,
            string documentId, string contentVersion) =>
            new MailApprovalBinding(_issuer, windowsSid, clientId, profileId, documentId, contentVersion,
                _elapsed() + TokenLifetime);

        public MailApprovalResult RequestOrClaim(MailApprovalBinding binding, string? currentContentVersion,
            Guid? approvalId = null)
        {
            if (binding == null) throw new ArgumentNullException(nameof(binding));
            return Evaluate(binding, currentContentVersion, approvalId, allowClaim: true, out _);
        }

        public async Task<MailApprovalResult> WaitAndClaimAsync(MailApprovalBinding binding, Guid? approvalId,
            TimeSpan waitBudget, Func<CancellationToken, Task<string?>> readCurrentContentVersionAsync,
            CancellationToken cancellationToken = default)
        {
            if (binding == null) throw new ArgumentNullException(nameof(binding));
            if (readCurrentContentVersionAsync == null)
                throw new ArgumentNullException(nameof(readCurrentContentVersionAsync));
            if (waitBudget < TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(waitBudget));
            cancellationToken.ThrowIfCancellationRequested();
            if (!ReferenceEquals(binding.Issuer, _issuer)) return new MailApprovalResult("invalid_approval");

            var waitClock = Stopwatch.StartNew();
            TimeSpan callBudget = Min(waitBudget, MaxWait);
            string? currentContentVersion = await readCurrentContentVersionAsync(cancellationToken).ConfigureAwait(false);
            MailApprovalResult result = Evaluate(binding, currentContentVersion, approvalId, allowClaim: true,
                out Ticket? ticket, cancellationToken);
            if (result.Code != "approval_pending" || (!result.Notify && !approvalId.HasValue))
                return result;

            // The creating call or a caller that presented the ticket can claim on the signal.
            TimeSpan remaining = Min(callBudget - waitClock.Elapsed, ticket!.ExpiresAt - _elapsed());
            bool signaled = false;
            if (remaining > TimeSpan.Zero)
            {
                using (var delayCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken))
                {
                    Task delay = Task.Delay(remaining, delayCancellation.Token);
                    signaled = await Task.WhenAny(ticket.Decision.Task, delay).ConfigureAwait(false) == ticket.Decision.Task;
                    if (signaled) delayCancellation.Cancel();
                }
            }

            // A decision that won the wait stays eligible even if resuming or reading the index takes longer.
            if (signaled)
            {
                cancellationToken.ThrowIfCancellationRequested();
                currentContentVersion = await readCurrentContentVersionAsync(cancellationToken).ConfigureAwait(false);
            }

            return Evaluate(binding, currentContentVersion, ticket.Id, allowClaim: signaled, out _, cancellationToken);
        }

        // Called by the trusted Outlook UI with the version just read from the scoped index.
        public bool TryDecide(MailApprovalBinding binding, Guid approvalId, string? currentContentVersion, bool approved)
        {
            if (binding == null) throw new ArgumentNullException(nameof(binding));
            lock (_sync)
            {
                var ticket = FindLiveTicket(binding, approvalId);
                if (ticket == null || RevokeIfContentChanged(ticket, currentContentVersion) ||
                    ticket.State != State.Pending)
                    return false;

                ticket.SetDecision(approved ? State.Approved : State.Denied);
                return true;
            }
        }

        public bool TryDecide(PendingApprovalSnapshot snapshot, string? currentContentVersion, bool approved)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            return TryDecide(snapshot.Binding, snapshot.ApprovalId, currentContentVersion, approved);
        }

        public bool TryRevoke(MailApprovalBinding binding, Guid approvalId)
        {
            if (binding == null) throw new ArgumentNullException(nameof(binding));
            lock (_sync)
            {
                var ticket = FindLiveTicket(binding, approvalId);
                if (ticket == null || !CanRevoke(ticket)) return false;
                ticket.SetDecision(State.Revoked);
                return true;
            }
        }

        public int RevokeAllForClient(string windowsSid, string clientId) =>
            RevokeLiveTickets(binding => binding.WindowsSid == windowsSid && binding.ClientId == clientId);

        public int RevokeAllForDocument(string windowsSid, string profileId, string documentId) =>
            RevokeLiveTickets(binding => binding.WindowsSid == windowsSid && binding.ProfileId == profileId &&
                binding.DocumentId == documentId);

        public IReadOnlyList<PendingApprovalSnapshot> GetPendingSnapshots(string windowsSid)
        {
            lock (_sync)
            {
                TimeSpan now = _elapsed();
                RemoveExpiredTokens(now);
                return Array.AsReadOnly(_tickets.Values
                    .Where(ticket => ticket.Binding.WindowsSid == windowsSid && IsPending(ticket, now))
                    .Select(ticket => ticket.Snapshot()).ToArray());
            }
        }

        private MailApprovalResult Evaluate(MailApprovalBinding binding, string? currentContentVersion, Guid? approvalId,
            bool allowClaim, out Ticket? ticket, CancellationToken cancellationToken = default)
        {
            MailApprovalResult result;
            lock (_sync)
            {
                cancellationToken.ThrowIfCancellationRequested();
                result = EvaluateLocked(binding, currentContentVersion, approvalId, allowClaim, out ticket);
            }

            if (result.Notify) ApprovalRequested?.Invoke(ticket!.Snapshot());
            return result;
        }

        private MailApprovalResult EvaluateLocked(MailApprovalBinding binding, string? currentContentVersion,
            Guid? approvalId, bool allowClaim, out Ticket? ticket)
        {
            ticket = null;
            if (!ReferenceEquals(binding.Issuer, _issuer)) return new MailApprovalResult("invalid_approval");

            TimeSpan now = _elapsed();
            RemoveExpiredTokens(now);
            if (binding.TokenExpiresAt <= now)
                return new MailApprovalResult(approvalId.HasValue ? "approval_expired" : "mail_token_expired");

            if (_tickets.TryGetValue(binding.MailToken, out ticket))
            {
                if (!MatchesIssuedBinding(ticket.Binding, binding) || (approvalId.HasValue && approvalId != ticket.Id))
                    return new MailApprovalResult("invalid_approval");
                if (ticket.ExpiresAt <= now)
                    return new MailApprovalResult("approval_expired");

                RevokeIfContentChanged(ticket, currentContentVersion);
                switch (ticket.State)
                {
                    case State.Consumed: return new MailApprovalResult("approval_already_consumed");
                    case State.Denied: return new MailApprovalResult("approval_denied");
                    case State.Revoked: return new MailApprovalResult("approval_revoked");
                    case State.Approved when approvalId.HasValue && allowClaim:
                        ticket.State = State.Consumed;
                        return new MailApprovalResult("approval_granted");
                    default: return PendingResult(ticket, now, notify: false);
                }
            }

            if (approvalId.HasValue) return new MailApprovalResult("invalid_approval");
            if (!string.Equals(binding.ContentVersion, currentContentVersion, StringComparison.Ordinal))
                return new MailApprovalResult("approval_revoked");

            int pending = _tickets.Values.Count(other =>
                other.Binding.WindowsSid == binding.WindowsSid && other.Binding.ClientId == binding.ClientId &&
                IsPending(other, now));
            if (pending >= MaxPendingPerClient)
                return new MailApprovalResult("approval_queue_full", retryable: true);

            ticket = new Ticket(binding, Min(now + TicketLifetime, binding.TokenExpiresAt));
            _tickets.Add(binding.MailToken, ticket);
            return PendingResult(ticket, now, notify: true);
        }

        private Ticket? FindLiveTicket(MailApprovalBinding binding, Guid approvalId)
        {
            if (ReferenceEquals(binding.Issuer, _issuer) &&
                _tickets.TryGetValue(binding.MailToken, out Ticket? ticket) && ticket.Id == approvalId &&
                MatchesIssuedBinding(ticket.Binding, binding) && ticket.ExpiresAt > _elapsed())
                return ticket;

            return null;
        }

        private static bool MatchesIssuedBinding(MailApprovalBinding issued, MailApprovalBinding supplied) =>
            issued.WindowsSid == supplied.WindowsSid && issued.ClientId == supplied.ClientId &&
            issued.ProfileId == supplied.ProfileId && issued.DocumentId == supplied.DocumentId &&
            issued.ContentVersion == supplied.ContentVersion && issued.TokenExpiresAt == supplied.TokenExpiresAt;

        private static bool RevokeIfContentChanged(Ticket ticket, string? currentContentVersion)
        {
            if (!CanRevoke(ticket) ||
                string.Equals(ticket.Binding.ContentVersion, currentContentVersion, StringComparison.Ordinal))
                return false;

            ticket.SetDecision(State.Revoked);
            return true;
        }

        private int RevokeLiveTickets(Func<MailApprovalBinding, bool> matches)
        {
            lock (_sync)
            {
                TimeSpan now = _elapsed();
                RemoveExpiredTokens(now);
                int count = 0;
                foreach (var ticket in _tickets.Values)
                {
                    if (ticket.ExpiresAt <= now || !CanRevoke(ticket) || !matches(ticket.Binding)) continue;
                    ticket.SetDecision(State.Revoked);
                    count++;
                }
                return count;
            }
        }

        private void RemoveExpiredTokens(TimeSpan now)
        {
            foreach (var key in _tickets.Where(pair => pair.Value.Binding.TokenExpiresAt <= now)
                         .Select(pair => pair.Key).ToArray())
                _tickets.Remove(key);
        }

        private static bool CanRevoke(Ticket ticket) => ticket.State == State.Pending || ticket.State == State.Approved;

        private static bool IsPending(Ticket ticket, TimeSpan now) =>
            ticket.State == State.Pending && ticket.ExpiresAt > now;

        private static TimeSpan Min(TimeSpan left, TimeSpan right) => left < right ? left : right;

        private static MailApprovalResult PendingResult(Ticket ticket, TimeSpan now, bool notify) =>
            new MailApprovalResult(ticket.State == State.Approved ? "approval_ready" : "approval_pending",
                retryable: true, approvalId: ticket.Id,
                expiresInSeconds: (int)Math.Ceiling((ticket.ExpiresAt - now).TotalSeconds), notify: notify);

        private enum State { Pending, Approved, Consumed, Denied, Revoked }

        private sealed class Ticket
        {
            public Ticket(MailApprovalBinding binding, TimeSpan expiresAt)
            {
                Binding = binding;
                ExpiresAt = expiresAt;
            }

            public Guid Id { get; } = Guid.NewGuid();
            public MailApprovalBinding Binding { get; }
            public TimeSpan ExpiresAt { get; }
            public State State { get; set; }
            public TaskCompletionSource<bool> Decision { get; } =
                new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

            public PendingApprovalSnapshot Snapshot() => new PendingApprovalSnapshot(Binding, Id, ExpiresAt);

            public void SetDecision(State state)
            {
                State = state;
                Decision.TrySetResult(true);
            }
        }
    }
}
