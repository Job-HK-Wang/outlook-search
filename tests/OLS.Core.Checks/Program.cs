using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OLS.Core;

internal static class Program
{
    private const string IndexedContentVersion = "v1";
    private static readonly TimeSpan GateBudget = TimeSpan.FromSeconds(4);

    private static int Main(string[] args)
    {
        try
        {
            if (args.Length > 0 && args[0] == "--sqlcipher")
                return SqlCipherCheck.Run(args);

            if (args.Length == 2 && args[0] == "--tokenizer-check")
            {
                SyncProgressCheck.Run();
                TokenizerCheck.Run(args[1]);
                return 0;
            }

            if (args.Length == 4)
            {
                RunWriter(args);
                return 0;
            }

            CheckIndexGate();
            Console.WriteLine("PASS Windows lock order, final retry, clean shutdown and persistent crash recovery");
            CheckApprovals();
            CheckAsyncApprovals().GetAwaiter().GetResult();
            CheckApprovalVersionAndWaitBoundary().GetAwaiter().GetResult();
            Console.WriteLine("PASS approval deadlines, one-time claims, revocation and current content version");
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error);
            return 1;
        }
    }

    private static void CheckIndexGate()
    {
        string directory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "gate-test-" + Guid.NewGuid().ToString("N"));
        string mutexName = @"Local\OLS_Check_" + Guid.NewGuid().ToString("N");
        string database = Path.Combine(directory, "index.db");
        string marker = Path.Combine(directory, "clean_shutdown.state");
        Guid generation = Guid.NewGuid();
        var gate = new IndexOpenGate(directory, mutexName, database, generation);
        try
        {
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            Check(!Directory.Exists(directory), "A reader unexpectedly created the control directory.");
            Check(gate.TryAcquireWriter(GateBudget, out var firstWriter) == IndexGateStatus.Acquired,
                "First writer could not initialize a missing control directory.");
            using (firstWriter)
                Check(firstWriter!.RequiresRecovery && File.ReadAllText(marker).Contains("\ndirty\n"),
                    "First writer did not persist dirty before returning the lease.");

            string gateFile = Path.Combine(directory, "open_gate.lock");
            File.Delete(gateFile);
            Directory.CreateDirectory(gateFile);
            try { CheckRead(gate, IndexGateStatus.AccessDenied); }
            finally { Directory.Delete(gateFile); }

            CreateClosedFiles(database);
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            PublishClean(gate, expectedRecovery: true);
            CheckRead(gate, IndexGateStatus.Acquired);
            CheckRead(new IndexOpenGate(directory, mutexName, database, Guid.NewGuid()), IndexGateStatus.RecoveryRequired);

            File.Delete(database + "-shm");
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            CreateClosedFiles(database);
            File.WriteAllBytes(database + "-wal", new byte[1]);
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            CreateClosedFiles(database);

            File.WriteAllText(marker, "corrupt");
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            PublishClean(gate, expectedRecovery: true, checkpointOk: false);
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            File.Delete(database + "-shm");
            PublishClean(gate, expectedRecovery: true, expectedShutdown: IndexGateStatus.RecoveryRequired);
            CheckRead(gate, IndexGateStatus.RecoveryRequired);
            CreateClosedFiles(database);
            PublishClean(gate, expectedRecovery: true);
            CheckMarkerPublicationRetry(gate, marker);

            Check(gate.TryAcquireOfflineReader(out var first) == IndexGateStatus.Acquired, "Shared read failed.");
            using (first)
            using (Process writer = StartWriter("contend", directory, mutexName, generation))
            {
                var signal = writer.StandardOutput.ReadLineAsync();
                Check(signal.Wait(8000) && signal.Result == "writer_waiting", "Writer did not start.");
                Check(SpinWait.SpinUntil(() =>
                {
                    if (ReadStatus(gate) == IndexGateStatus.Busy) return true;
                    Thread.Sleep(10);
                    return false;
                }, 2000),
                    "Reader did not promptly return busy while the writer waited for the gate.");
                first!.Dispose();
                Check(writer.WaitForExit(8000) && writer.ExitCode == 0, "Writer did not acquire the gate after release.");
            }

            CheckTimedRelease(gate, 260);
            CheckTimedRelease(gate, 285); // After the 25/50/100/100 ms retry intervals.

            using (var keepMutexAlive = new Mutex(false, mutexName))
            using (Process writer = StartWriter("abandon", directory, mutexName, generation))
            {
                Check(writer.WaitForExit(8000) && writer.ExitCode == 0, "Abandonment fixture failed.");
                Check(File.ReadAllText(marker).Contains("\ndirty\n"), "The writer did not persist dirty before opening.");
                CheckRead(gate, IndexGateStatus.RecoveryRequired);
                CheckRead(gate, IndexGateStatus.RecoveryRequired);
                Check(keepMutexAlive.WaitOne(0), "The read probe leaked mutex ownership.");
                keepMutexAlive.ReleaseMutex();
                PublishClean(gate, expectedRecovery: true);
            }

            CheckRead(gate, IndexGateStatus.Acquired);
        }
        finally
        {
            if (Directory.Exists(directory))
            {
                File.Delete(marker);
                File.Delete(Path.Combine(directory, "open_gate.lock"));
                File.Delete(database);
                File.Delete(database + "-wal");
                File.Delete(database + "-shm");
                Directory.Delete(directory);
            }
        }
    }

    private static void CheckMarkerPublicationRetry(IndexOpenGate gate, string marker)
    {
        Check(gate.TryAcquireWriter(GateBudget, out var writer) == IndexGateStatus.Acquired, "Marker writer failed.");
        using (writer)
        {
            writer!.CompleteOpening();
            // Omit delete sharing to prevent ReplaceFile from publishing the new marker.
            using (var held = File.Open(marker, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                var clock = Stopwatch.StartNew();
                var status = writer.TryPublishClean(GateBudget, () => true);
                Check(status != IndexGateStatus.Acquired && clock.ElapsedMilliseconds >= 50,
                    "A locked marker should consume the short retry window before failing closed.");
                Check(File.ReadAllText(marker).Contains("\ndirty\n"), "Failed publication changed the marker.");
            }
        }

        CheckRead(gate, IndexGateStatus.RecoveryRequired);
        PublishClean(gate, expectedRecovery: true);
    }

    private static void CreateClosedFiles(string database)
    {
        File.WriteAllBytes(database, new byte[4096]);
        File.WriteAllBytes(database + "-wal", Array.Empty<byte>());
        File.WriteAllBytes(database + "-shm", new byte[32768]);
    }

    private static IndexGateStatus ReadStatus(IndexOpenGate gate)
    {
        var status = gate.TryAcquireOfflineReader(out var lease);
        using (lease)
        {
            Check((lease != null) == (status == IndexGateStatus.Acquired), "Incorrect read lease ownership.");
            return status;
        }
    }

    private static void CheckRead(IndexOpenGate gate, IndexGateStatus expected) =>
        Check(ReadStatus(gate) == expected, $"Expected reader status {expected}.");

    private static void PublishClean(IndexOpenGate gate, bool expectedRecovery, bool checkpointOk = true,
        IndexGateStatus expectedShutdown = IndexGateStatus.Acquired)
    {
        Check(gate.TryAcquireWriter(GateBudget, out var writer) == IndexGateStatus.Acquired, "Writer lease failed.");
        using (writer)
        {
            Check(writer!.RequiresRecovery == expectedRecovery, "Unexpected writer recovery state.");
            CheckRead(gate, IndexGateStatus.Busy);
            writer.CompleteOpening();
            CheckRead(gate, IndexGateStatus.Busy);
            Check(gate.TryAcquireWriter(TimeSpan.Zero, out _) == IndexGateStatus.Busy,
                "A second writer on the owning thread acquired the mutex recursively.");
            var status = writer.TryPublishClean(GateBudget, () => checkpointOk);
            Check(status == (checkpointOk ? expectedShutdown : IndexGateStatus.RecoveryRequired),
                "The clean marker did not follow the checkpoint result or database files.");
        }
    }

    private static void CheckTimedRelease(IndexOpenGate gate, int releaseAfterMs)
    {
        Check(gate.TryAcquireOfflineReader(out var reader) == IndexGateStatus.Acquired, "Timed reader failed.");
        using (reader)
        using (var start = new ManualResetEventSlim())
        {
            var timer = new Stopwatch();
            var release = new Thread(() =>
            {
                start.Wait();
                Thread.Sleep(releaseAfterMs - 25);
                while (timer.ElapsedMilliseconds < releaseAfterMs) Thread.SpinWait(128);
                reader!.Dispose();
            }) { IsBackground = true };
            release.Start();
            timer.Start();
            start.Set();
            var status = gate.TryAcquireWriter(TimeSpan.FromMilliseconds(300), out var writer);
            using (writer)
            {
                Check(release.Join(3000), "Timed reader did not release.");
                Check(status == IndexGateStatus.Acquired, $"Writer missed the release at {releaseAfterMs} ms.");
                Check(!writer!.RequiresRecovery, "Timed writer saw an unexpected dirty index.");
                writer.CompleteOpening();
                Check(writer.TryPublishClean(GateBudget, () => true) == IndexGateStatus.Acquired,
                    "Timed writer could not publish clean shutdown.");
            }
        }
    }

    private static Process StartWriter(string mode, string directory, string mutexName, Guid generation)
    {
        string executable = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "OLS.Core.Checks.exe");
        var start = new ProcessStartInfo(executable, $"{mode} \"{directory}\" \"{mutexName}\" {generation:N}")
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            CreateNoWindow = true
        };
        return Process.Start(start) ?? throw new InvalidOperationException("Writer test process failed to start.");
    }

    private static void RunWriter(string[] args)
    {
        var gate = new IndexOpenGate(args[1], args[2], Path.Combine(args[1], "index.db"), Guid.ParseExact(args[3], "N"));
        if (args[0] == "contend")
        {
            Console.WriteLine("writer_waiting");
            Console.Out.Flush();
        }

        var clock = Stopwatch.StartNew();
        IndexOpenGate.WriterLease? writer;
        IndexGateStatus status;
        do
        {
            status = gate.TryAcquireWriter(GateBudget - clock.Elapsed, out writer);
            if (status != IndexGateStatus.Busy || args[0] != "contend") break;

            // The parent may briefly own the mutex during a probe before the writer first acquires it.
            Thread.Sleep(10);
        } while (clock.Elapsed < GateBudget);
        Check(status == IndexGateStatus.Acquired, $"Child writer in {args[0]} mode could not acquire the gate ({status}).");
        Check(!writer!.RequiresRecovery, "Child writer did not see a clean index.");
        writer.CompleteOpening();
        if (args[0] == "abandon") return; // Exit without releasing the mutex or publishing clean.

        using (writer)
            Check(writer.TryPublishClean(GateBudget, () => true) == IndexGateStatus.Acquired, "Child failed to publish clean.");
    }

    private static void CheckApprovals()
    {
        TimeSpan now = TimeSpan.Zero;
        var store = new MailApprovalStore(() => now);
        int notifications = 0;
        store.ApprovalRequested += _ => notifications++;
        MailApprovalBinding original = NewBinding(store);
        MailApprovalResult pending = store.RequestOrClaim(original, IndexedContentVersion);
        Check(pending.Notify && pending.Code == "approval_pending" && pending.ExpiresInSeconds == 120, "First request must notify.");
        Guid approval = pending.ApprovalId!.Value;
        Check(!store.RequestOrClaim(original, IndexedContentVersion).Notify && store.RequestOrClaim(original, IndexedContentVersion).ApprovalId == approval && notifications == 1,
            "A repeated pending token duplicated the request.");

        now = TimeSpan.FromSeconds(25);
        Check(store.TryDecide(original, approval, IndexedContentVersion, approved: true), "Approval after 20 seconds should still be valid.");
        var ready = store.RequestOrClaim(original, IndexedContentVersion);
        Check(ready.Code == "approval_ready" && !ready.MayReleaseBody && ready.ApprovalId == approval && !ready.Notify,
            "An approved replay without a ticket must return approval_ready.");

        MailApprovalResult[] results = new MailApprovalResult[2];
        Parallel.Invoke(
            () => results[0] = store.RequestOrClaim(original, IndexedContentVersion, approval),
            () => results[1] = store.RequestOrClaim(original, IndexedContentVersion, approval));
        Check(results[0].MayReleaseBody != results[1].MayReleaseBody, "Exactly one claim must release the body.");
        CheckTerminal(results[0].MayReleaseBody ? results[1] : results[0], "approval_already_consumed");
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion), "approval_already_consumed");

        var fresh = NewBinding(store);
        CheckTerminal(store.RequestOrClaim(fresh, IndexedContentVersion, approval), "invalid_approval");
        CheckTerminal(new MailApprovalStore().RequestOrClaim(original, IndexedContentVersion, approval), "invalid_approval");
        var freshPending = store.RequestOrClaim(fresh, IndexedContentVersion);
        Check(freshPending.Notify && freshPending.ApprovalId != approval, "The new search token must start an independent approval.");

        Check(store.RequestOrClaim(NewBinding(store), IndexedContentVersion).Notify, "Second pending request was refused.");
        Check(store.RequestOrClaim(NewBinding(store, profile: "another-profile"), IndexedContentVersion).Notify, "Third pending request was refused.");
        Check(store.RequestOrClaim(NewBinding(store), IndexedContentVersion).Code == "approval_queue_full", "Pending limit was exceeded.");

        now = TimeSpan.FromSeconds(119);
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion), "approval_already_consumed");
        now = TimeSpan.FromSeconds(120);
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion, approval), "approval_expired");
        now = TimeSpan.FromSeconds(121);
        store.RequestOrClaim(NewBinding(store, client: "another-client"), IndexedContentVersion);
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion, approval), "approval_expired");
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion), "approval_expired");

        now = TimeSpan.FromSeconds(290);
        var late = store.RequestOrClaim(NewBinding(store, client: "late", profile: "p2"), IndexedContentVersion);
        Check(late.ExpiresInSeconds == 120, "A fresh token must get the 120-second approval budget.");
        var older = store.RequestOrClaim(fresh, IndexedContentVersion);
        CheckTerminal(older, "approval_expired");
        now = TimeSpan.FromSeconds(300);
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion, approval), "approval_expired");
        CheckTerminal(store.RequestOrClaim(original, IndexedContentVersion), "mail_token_expired");
        Check(notifications == 6, "Expired replays generated notifications.");

        var nearExpiry = NewBinding(store);
        now = TimeSpan.FromSeconds(595);
        var shortTicket = store.RequestOrClaim(nearExpiry, IndexedContentVersion);
        Check(shortTicket.ExpiresInSeconds == 5, "A ticket overlived its search token.");
        now = TimeSpan.FromSeconds(600);
        Check(!store.TryDecide(nearExpiry, shortTicket.ApprovalId!.Value, IndexedContentVersion, approved: true), "An expired token was approved.");
        CheckTerminal(store.RequestOrClaim(nearExpiry, IndexedContentVersion), "mail_token_expired");
    }

    private static async Task CheckAsyncApprovals()
    {
        var store = new MailApprovalStore();
        var requested = new TaskCompletionSource<PendingApprovalSnapshot>(TaskCreationOptions.RunContinuationsAsynchronously);
        store.ApprovalRequested += snapshot => requested.TrySetResult(snapshot);
        var binding = NewBinding(store);
        var wait = store.WaitAndClaimAsync(binding, approvalId: null, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        Check(requested.Task.IsCompleted && !wait.IsCompleted, "Notification was not delivered before the wait.");
        var duplicate = await store.WaitAndClaimAsync(binding, approvalId: null, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        Check(duplicate.Code == "approval_pending" && !duplicate.Notify, "Duplicate initial call joined the claim wait.");
        await Task.Delay(200);
        Check(store.TryDecide(await requested.Task, IndexedContentVersion, approved: true), "UI decision failed.");
        Check(await Task.WhenAny(wait, Task.Delay(2000)) == wait && (await wait).MayReleaseBody,
            "The first call did not wake and claim upon approval.");
        CheckTerminal(store.RequestOrClaim(binding, IndexedContentVersion), "approval_already_consumed");

        var denied = NewBinding(store);
        var deniedWait = store.WaitAndClaimAsync(denied, approvalId: null, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        Guid deniedId = store.RequestOrClaim(denied, IndexedContentVersion).ApprovalId!.Value;
        Check(store.TryDecide(denied, deniedId, IndexedContentVersion, approved: false), "Deny failed.");
        CheckTerminal(await deniedWait, "approval_denied");

        var timedOut = NewBinding(store, profile: "second-profile");
        var result = await store.WaitAndClaimAsync(timedOut, approvalId: null, TimeSpan.FromMilliseconds(25), ReadIndexedVersion);
        Check(result.Code == "approval_pending" && result.ApprovalId.HasValue && !result.Notify, "Timeout lost the pending ticket.");
        Check(store.TryRevoke(timedOut, result.ApprovalId.GetValueOrDefault()), "Single revocation failed.");
        CheckTerminal(store.RequestOrClaim(timedOut, IndexedContentVersion), "approval_revoked");

        var approved = NewBinding(store);
        var approvedId = store.RequestOrClaim(approved, IndexedContentVersion).ApprovalId!.Value;
        Check(store.TryDecide(approved, approvedId, IndexedContentVersion, approved: true), "Approval fixture failed.");
        var otherProfile = NewBinding(store, profile: "second-profile");
        var otherClient = NewBinding(store, client: "other-client");
        var otherUser = NewBinding(store, sid: "other-user");
        var pendingClient = store.WaitAndClaimAsync(otherProfile, approvalId: null, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        var pendingDocument = store.WaitAndClaimAsync(otherClient, approvalId: null, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        var oldSnapshots = store.GetPendingSnapshots("test-user");
        store.RequestOrClaim(otherUser, IndexedContentVersion);
        Check(oldSnapshots.Count == 2, "The pane snapshot was not scoped to active pending tickets.");
        Check(store.RevokeAllForClient("test-user", "test-client") == 2, "Client revocation did not span profiles.");
        CheckTerminal(await pendingClient, "approval_revoked");
        CheckTerminal(store.RequestOrClaim(approved, IndexedContentVersion, approvedId), "approval_revoked");
        Check(store.RevokeAllForDocument("test-user", "test-profile", "same-mail") == 1, "Document revocation was not scoped.");
        CheckTerminal(await pendingDocument, "approval_revoked");
        Check(store.GetPendingSnapshots("test-user").Count == 0 && store.GetPendingSnapshots("other-user").Count == 1 &&
            oldSnapshots.Count == 2, "Revocation changed another user's request or an existing snapshot.");

        var canceled = NewBinding(store);
        using (var cancellation = new CancellationTokenSource())
        {
            var waiting = store.WaitAndClaimAsync(canceled, approvalId: null, TimeSpan.FromSeconds(5), ReadIndexedVersion, cancellation.Token);
            cancellation.Cancel();
            try
            {
                await waiting;
                throw new InvalidOperationException("The wait ignored cancellation.");
            }
            catch (OperationCanceledException) { }
        }

        var stillPending = store.RequestOrClaim(canceled, IndexedContentVersion);
        Check(stillPending.Code == "approval_pending" && !stillPending.Notify, "Cancellation discarded the existing ticket.");
        Guid id = stillPending.ApprovalId!.Value;
        var one = store.WaitAndClaimAsync(canceled, id, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        var two = store.WaitAndClaimAsync(canceled, id, TimeSpan.FromSeconds(5), ReadIndexedVersion);
        Check(store.TryDecide(canceled, id, IndexedContentVersion, approved: true), "Concurrent decision fixture failed.");
        await Task.WhenAll(one, two);
        Check(one.Result.MayReleaseBody != two.Result.MayReleaseBody, "Concurrent waits granted more or less than one claim.");
        CheckTerminal(one.Result.MayReleaseBody ? two.Result : one.Result, "approval_already_consumed");
    }

    private static async Task CheckApprovalVersionAndWaitBoundary()
    {
        var store = new MailApprovalStore();
        var updated = NewBinding(store);
        CheckTerminal(store.RequestOrClaim(updated, "v2"), "approval_revoked");
        var pending = store.RequestOrClaim(updated, IndexedContentVersion);
        Check(!store.TryDecide(updated, pending.ApprovalId!.Value, "v2", approved: true),
            "An outdated version could still be approved.");
        CheckTerminal(store.RequestOrClaim(updated, IndexedContentVersion, pending.ApprovalId), "approval_revoked");

        var removed = NewBinding(store);
        var removedTicket = store.RequestOrClaim(removed, IndexedContentVersion).ApprovalId!.Value;
        Check(store.TryDecide(removed, removedTicket, IndexedContentVersion, approved: true), "Version fixture failed.");
        CheckTerminal(store.RequestOrClaim(removed, currentContentVersion: null, removedTicket), "approval_revoked");

        var changedWhileWaiting = NewBinding(store);
        int reads = 0;
        Task<string?> ReadChangingVersion(CancellationToken _) =>
            Task.FromResult<string?>(Interlocked.Increment(ref reads) == 1 ? IndexedContentVersion : "v2");
        var changedWait = store.WaitAndClaimAsync(changedWhileWaiting, approvalId: null, TimeSpan.FromSeconds(3),
            ReadChangingVersion);
        var changedTicket = store.RequestOrClaim(changedWhileWaiting, IndexedContentVersion).ApprovalId!.Value;
        Check(store.TryDecide(changedWhileWaiting, changedTicket, IndexedContentVersion, approved: true),
            "Concurrent change fixture failed.");
        CheckTerminal(await changedWait, "approval_revoked");
        Check(reads == 2, "The successful wait must re-read the indexed version before claiming.");

        var nearDeadline = NewBinding(store);
        var secondReadStarted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var secondRead = new TaskCompletionSource<string?>(TaskCreationOptions.RunContinuationsAsynchronously);
        int boundaryReads = 0;
        Task<string?> ReadAcrossDeadline(CancellationToken _)
        {
            if (Interlocked.Increment(ref boundaryReads) == 1) return ReadIndexedVersion(default);
            secondReadStarted.TrySetResult(true);
            return secondRead.Task;
        }

        var budget = TimeSpan.FromSeconds(1);
        var boundaryWait = store.WaitAndClaimAsync(nearDeadline, approvalId: null, budget, ReadAcrossDeadline);
        var boundaryTicket = store.RequestOrClaim(nearDeadline, IndexedContentVersion).ApprovalId!.Value;
        Check(store.TryDecide(nearDeadline, boundaryTicket, IndexedContentVersion, approved: true),
            "Deadline fixture failed.");
        Check(await Task.WhenAny(secondReadStarted.Task, Task.Delay(2500)) == secondReadStarted.Task,
            "The decision did not win the wait.");
        await Task.Delay(budget);
        secondRead.SetResult(IndexedContentVersion);
        Check((await boundaryWait).MayReleaseBody, "A decision that won the wait was downgraded after the wait deadline.");
    }

    private static Task<string?> ReadIndexedVersion(CancellationToken _) => Task.FromResult<string?>(IndexedContentVersion);

    private static MailApprovalBinding NewBinding(MailApprovalStore store, string client = "test-client",
        string profile = "test-profile", string sid = "test-user") =>
        store.IssueBinding(sid, client, profile, "same-mail", IndexedContentVersion);

    private static void CheckTerminal(MailApprovalResult result, string expected) =>
        Check(result.Code == expected && !result.Retryable && !result.Notify && !result.MayReleaseBody,
            $"Expected terminal result {expected}, got {result.Code}.");

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
