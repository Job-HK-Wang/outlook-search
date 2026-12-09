using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;
using Outlook = Microsoft.Office.Interop.Outlook;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    public sealed class FolderReconcilePlan
    {
        public int Missing, RemovalCandidates;
    }

    internal sealed partial class OutlookIndex
    {
        [Flags]
        private enum ReconcileIssues
        {
            None = 0, DeferredInvalidEntry = 1, Other = 2, DeferredRetainedEntry = 4, DeferredRemovalConfirmation = 8
        }

        private const ReconcileIssues DeferredReconcileIssues =
            ReconcileIssues.DeferredInvalidEntry | ReconcileIssues.DeferredRetainedEntry |
            ReconcileIssues.DeferredRemovalConfirmation;

        private enum IndexedRemovalEvidence { NotFound, Moved, SameFolder, NonMail, Unknown, InvalidEntry, CachedInvalidEntry }
        private const int MaxMixedRemovalChecks = 2048;

        internal const int InvalidReconcileEntryId = unchecked((int)0x80040107);
        private readonly Dictionary<(string Store, string Folder), long> reconcileRetryAfter =
            new Dictionary<(string Store, string Folder), long>();
        private readonly Dictionary<(string Store, string Folder, string Entry), long> invalidRemovalRetryAfter =
            new Dictionary<(string Store, string Folder, string Entry), long>();
        private readonly Dictionary<(string Store,string Folder),int> mixedRemovalOffsets =
            new Dictionary<(string Store,string Folder),int>();
        private readonly Dictionary<(string Store,string Folder),(long Due,int Attempt)> removalRecheck =
            new Dictionary<(string Store,string Folder),(long,int)>();

        private bool RemovalRecheckWaiting((string Store,string Folder) key,long now) =>
            removalRecheck.TryGetValue(key,out var retry) && now < retry.Due;

        private void ScheduleRemovalRecheck((string Store,string Folder) key,long now)
        {
            removalRecheck.TryGetValue(key,out var prior);
            int attempt = Math.Min(prior.Attempt + 1,3);
            int minutes = 15 << (attempt - 1);
            removalRecheck[key] = (now + minutes * 60 * Stopwatch.Frequency,attempt);
        }

        private void ScheduleUnconfirmedRemovalRecheck((string Store,string Folder) key,long now)
        {
            // Another complete inventory is required, but incremental scanning and watch events still run.
            removalRecheck[key] = (now + 5 * 60 * Stopwatch.Frequency,0);
        }
        private void InvalidateFolderRemovalRetries((string Store, string Folder) folder)
        {
            var entries = invalidRemovalRetryAfter.Keys.Where(key => key.Store == folder.Store && key.Folder == folder.Folder).ToArray();
            foreach (var key in entries) invalidRemovalRetryAfter.Remove(key);
            if (entries.Length != 0) CountRecheckReset(watched:true, committed:false, rescan:false, cleared:entries.Length);
        }

        private void PruneInvalidRemovalRetries()
        {
            long now = Stopwatch.GetTimestamp();
            foreach (var key in invalidRemovalRetryAfter.Where(pair => pair.Value <= now).Select(pair => pair.Key).ToArray())
            {
                invalidRemovalRetryAfter.Remove(key);
                var counters = FolderRechecks((key.Store,key.Folder));
                if (counters != null) counters.Expired++;
            }
        }

        private void DeferInvalidEntry(PaneArgs args) =>
            reconcileRetryAfter[(args.StoreId,args.FolderEntryId)] = Stopwatch.GetTimestamp() + 60 * Stopwatch.Frequency;

        private async Task<(ReconcileIssues Issues, int DeferredFolders)> ReconcileInventories(
            MailExtractor extractor, CancellationToken token, bool scansComplete)
        {
            long evidenceRevision = watchRevision;
            PruneInvalidRemovalRetries();
            ReconcileIssues issues = scansComplete ? ReconcileIssues.None : ReconcileIssues.Other;
            int deferredFolders = 0;
            void RecordIssue(ReconcileIssues issue)
            {
                issues |= issue;
                if ((issue & DeferredReconcileIssues) != 0) deferredFolders++;
            }
            int folderCount = inventories.Count(folder => folder.Full);
            if (folderCount == 0) return (issues, deferredFolders);
            int checkedFolders = 0;
            void ShowFolders() => BeginProgress(SyncPhase.ReconcilingFolders, "對帳資料夾", folderCount,
                folders: true, previous: checkedFolders);
            ShowFolders();
            var prepared = new List<(PaneArgs Args, FolderReconcilePlan Plan, bool RequiredFull)>();
            async Task Prepare(IEnumerable<(PaneArgs Args, bool Full)> folders)
            {
                foreach (var folder in folders)
                {
                    ProgressActivity(folder.Args.FolderPath);
                    var (plan, issue) = await PrepareFolderReconciliation(folder.Args, extractor, token);
                    EnsureScan(token);
                    if (CurrentProgress.Phase != SyncPhase.ReconcilingFolders) ShowFolders();
                    RecordIssue(issue);
                    if (plan == null) continue;
                    if (!folder.Full) CountCadence(SyncCadenceCounter.SupplementalChecks);
                    prepared.Add((folder.Args,plan,folder.Full));
                    checkedFolders++;
                    CompletedWork(1,folder.Args.FolderPath);
                }
            }

            try
            {
                await Rpc<bool>("EndReconcilePass",new PaneArgs(),token);
                await Prepare(inventories.Where(folder => folder.Full));
                // A move can retain an old modification time and change EntryID. Check potential
                // destinations before removing the previous location from the index.
                if (issues == ReconcileIssues.None && folderCount < inventories.Count &&
                    prepared.Any(folder => folder.Plan.RemovalCandidates > 0))
                {
                    folderCount = inventories.Count;
                    ShowFolders();
                    await Prepare(inventories.Where(folder => !folder.Full));
                }
                var slice = Stopwatch.StartNew();
                foreach (var folder in prepared)
                {
                    await YieldIfNeeded(slice,token);
                    if (!IsReconcileFolderCurrent(folder.Args)) RecordIssue(ReconcileIssues.Other);
                }
                RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                bool completeInventories = issues == ReconcileIssues.None;
                foreach (var folder in prepared)
                {
                    if (folder.Plan.RemovalCandidates > 0 &&
                        (!completeInventories || (issues & ReconcileIssues.Other) != 0)) continue;
                    var issue = await ApplyFolderRemovals(folder.Args,folder.Plan.RemovalCandidates,token,evidenceRevision);
                    RecordIssue(issue);
                    var key = (folder.Args.StoreId,folder.Args.FolderEntryId);
                    if ((issue & ReconcileIssues.Other) != 0)
                        removalRecheck.Remove(key);
                    else if ((issue & ReconcileIssues.DeferredRemovalConfirmation) != 0)
                        ScheduleUnconfirmedRemovalRecheck(key,Stopwatch.GetTimestamp());
                    else if (issue != ReconcileIssues.None)
                        ScheduleRemovalRecheck(key,Stopwatch.GetTimestamp());
                    else removalRecheck.Remove(key);
                    if (issue != ReconcileIssues.None) continue;
                    // Supplemental inventories prove possible destinations; any
                    // repairs or removals have already committed their own changes.
                    if (folder.RequiredFull)
                    {
                        folder.Args.LastFullReconcileUtc = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
                        folder.Args.ReverseReconciled = true;
                        await SaveFolderSyncState(folder.Args,token,SyncCadenceCounter.RequiredStateSaves);
                        consumedDirtyFolders.Remove((folder.Args.StoreId,folder.Args.FolderEntryId));
                        EnsureScan(token);
                    }
                    if (CurrentProgress.Phase != SyncPhase.ReconcilingFolders) ShowFolders();
                    ProgressActivity(folder.Args.FolderPath);
                }
                return (issues, deferredFolders);
            }
            catch (Exception error) when (Denied(error.HResult))
            {
                Failure(error);
                throw;
            }
            finally
            {
                try
                {
                    using (var limit = new CancellationTokenSource(1000))
                        await client.CallAsync<PaneArgs,bool>("EndReconcilePass",new PaneArgs(),limit.Token);
                }
                catch (Exception) { /* The next pass discards an interrupted reconciliation. */ }
            }
        }

        private async Task<(FolderReconcilePlan Plan, ReconcileIssues Issue)> PrepareFolderReconciliation(PaneArgs args,
            MailExtractor extractor, CancellationToken token)
        {
            EnsureScan(token);
            var key = (args.StoreId,args.FolderEntryId);
            if (!IsReconcileFolderCurrent(args)) return (null, ReconcileIssues.Other);
            if (reconcileRetryAfter.TryGetValue(key,out long retryAfter))
            {
                if (Stopwatch.GetTimestamp() < retryAfter)
                {
                    CountCadence(SyncCadenceCounter.DeferredCooldown);
                    return (null, ReconcileIssues.DeferredInvalidEntry);
                }
                reconcileRetryAfter.Remove(key);
            }
            var folder = Read("NameSpace.GetFolderFromID.Reconcile",() => session.GetFolderFromID(args.FolderEntryId,args.StoreId));
            try
            {
                var table = Read("Folder.GetTable.Reconcile",() => folder.GetTable());
                try
                {
                    await SendFolderInventory(args,table,token);
                    if (!IsReconcileFolderCurrent(args)) return (null, ReconcileIssues.Other);
                    args.Complete = true;
                    args.Batches = checked((int)args.Sequence);
                    var plan = await Rpc<FolderReconcilePlan>("PrepareReconcileFolder",args,token);
                    // Keep the provider's table alive while opening the IDs it supplied.
                    var issue = await RepairMissingEntries(args,plan.Missing,extractor,token);
                    if (unresolvedReconcileScans.Contains(key))
                    {
                        DeferInvalidEntry(args);
                        issue |= ReconcileIssues.DeferredInvalidEntry;
                    }
                    if (issue == ReconcileIssues.None) return (plan, issue);
                    dirtyFolders.Add(key);
                    return (null, issue);
                }
                finally { Release(table); }
            }
            finally { Release(folder); }
        }

        private async Task SendFolderInventory(PaneArgs args, Outlook.Table table, CancellationToken token)
        {
            const int byteBudget = 12 * 1024 * 1024 - 65536;
            var entries = new List<string>(2000);
            if (!args.ConfirmingRemovals)
                args.ReconcileId = await Rpc<string>("BeginReconcileFolder",args,token);
            var slice = Stopwatch.StartNew();
            int bytes = 0;
            while (true)
            {
                await YieldIfNeeded(slice,token);
                if (Read("Table.EndOfTable.Reconcile",() => table.EndOfTable)) break;
                var row = Read("Table.GetNextRow.Reconcile",() => table.GetNextRow());
                string entry;
                try { entry = Read("Row.EntryID.Reconcile",() => (string)row["EntryID"]); }
                finally { Release(row); }
                if (string.IsNullOrEmpty(entry) || entry.Length > (byteBudget - 3) / 6)
                    throw new InvalidDataException("Invalid folder inventory entry.");
                int size = entry.Length * 6 + 3;
                if (entries.Count == 2000 || bytes + size > byteBudget)
                {
                    RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                    await SendIds(args,entries,token);
                    bytes = 0;
                    slice.Restart();
                }
                entries.Add(entry);
                bytes += size;
                args.Total++;
                ProgressActivity(args.FolderPath);
            }
            RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
            if (entries.Count != 0) await SendIds(args,entries,token);
        }

        private async Task<ReconcileIssues> RepairMissingEntries(PaneArgs args, int count, MailExtractor extractor,
            CancellationToken token)
        {
            if (count > 0) BeginProgress(SyncPhase.RepairingMissing, "補漏舊信中", count);
            int processed = 0;
            ReconcileIssues issues = ReconcileIssues.None;
            var batch = new List<MailIndexRecord>(50);
            var slice = Stopwatch.StartNew();
            for (args.Offset = 0; args.Offset < count;)
            {
                var missing = await Rpc<string[]>("ReadReconcileMissing",args,token);
                if (missing.Length == 0) throw new InvalidDataException("Incomplete repair receipt.");
                args.Offset += missing.Length;
                slice.Restart();
                foreach (string entry in missing)
                {
                    await YieldIfNeeded(slice,token);
                    if (!ReadMissingEntry(args,entry,extractor,batch,out bool invalidEntry))
                        return issues | ReconcileIssues.Other;
                    if (invalidEntry) issues |= ReconcileIssues.DeferredInvalidEntry;
                    ProgressActivity(args.FolderPath);
                    if (++processed < SyncBatchSize) continue;
                    RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                    if (await CommitBatch(batch,token,extractor))
                        CountFolderCommit((args.StoreId,args.FolderEntryId));
                    CompletedWork(processed,args.FolderPath);
                    processed=0;
                    await YieldBetweenBatches(token);
                    slice.Restart();
                }
                RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
            }
            if (await CommitBatch(batch,token,extractor))
                CountFolderCommit((args.StoreId,args.FolderEntryId));
            if (processed>0) CompletedWork(processed,args.FolderPath);
            EnsureScan(token);
            return IsReconcileFolderCurrent(args) ? issues : issues | ReconcileIssues.Other;
        }

        private bool ReadMissingEntry(PaneArgs args, string entry, MailExtractor extractor,
            List<MailIndexRecord> batch, out bool invalidEntry)
        {
            object item = GetReconcileItem(args,entry,SyncCadenceCounter.InvalidInventoryOpens,out invalidEntry,out _);
            try
            {
                if (item == null) return invalidEntry;
                if (!(item is Outlook.MailItem mail)) return true;
                if (!StillInReconcileFolder(mail,args,checkPath: true)) return false;
                try
                {
                    var record = extractor.Extract(mail,args.StoreId,entry,args.FolderPath);
                    record.LocationVerified = true;
                    batch.Add(record);
                }
                catch (Exception error) when (!Denied(error.HResult) &&
                    (error is COMException || error is UnreadablePropertyException))
                {
                    batch.Add(extractor.Unreadable(args.StoreId,entry,args.FolderPath));
                }
                return true;
            }
            finally { Release(item); }
        }

        private async Task<ReconcileIssues> ApplyFolderRemovals(PaneArgs args, int count, CancellationToken token,
            long? evidenceWatchRevision)
        {
            if (count > 0) BeginProgress(SyncPhase.ConfirmingRemovals, "確認舊索引", count);
            long rescanVersion = folderRescanVersion;
            bool WatchChanged()
            {
                if (rescanVersion == folderRescanVersion &&
                    (!evidenceWatchRevision.HasValue || evidenceWatchRevision.Value == watchRevision)) return false;
                CountCadence(SyncCadenceCounter.RemovalWatchChanged);
                return true;
            }
            bool CurrentFolder()
            {
                if (IsReconcileFolderCurrent(args)) return true;
                CountCadence(SyncCadenceCounter.RemovalFolderChanged);
                return false;
            }
            bool EvidenceIsCurrent() => !WatchChanged() && CurrentFolder();
            var deferred = ReconcileIssues.None;
            List<(string Entry, string Store, string Folder, string Mail)> mixedCandidates = null;
            var key = (args.StoreId,args.FolderEntryId);
            mixedRemovalOffsets.TryGetValue(key,out int mixedOffset);
            int mixedSeen = 0;
            args.Sequence = 0;
            try
            {
                for (args.Offset = 0; args.Offset < count;)
                {
                    if (WatchChanged()) return deferred | ReconcileIssues.Other;
                    var entries = await Rpc<string[]>("ReadReconcileRemovalCandidates",args,token);
                    if (entries.Length == 0) throw new InvalidDataException("Incomplete deletion candidates.");
                    args.Offset += entries.Length;
                    for (int start = 0; start < entries.Length;)
                    {
                        int batchSize = Math.Min(SyncBatchSize,entries.Length-start);
                        var notFound = new List<string>(batchSize);
                        var moved = new List<(string Entry, string Store, string Folder, string Mail)>();
                        var newlyUnchecked = new List<string>();
                        bool retainedInBatch = false;
                        var slice = Stopwatch.StartNew();
                        for (int offset = start; offset < start+batchSize; offset++)
                        {
                            await YieldIfNeeded(slice,token);
                            ProgressActivity(args.FolderPath);
                            string entry = entries[offset];
                            var evidence = ReadIndexedRemovalEvidence(args,entry,out var destination);
                            if (evidence == IndexedRemovalEvidence.InvalidEntry || evidence == IndexedRemovalEvidence.CachedInvalidEntry)
                            {
                                if (evidence == IndexedRemovalEvidence.InvalidEntry) newlyUnchecked.Add(entry);
                                if (evidence == IndexedRemovalEvidence.InvalidEntry && cadenceLogPath != null &&
                                    cadenceCounters[(int)SyncCadenceCounter.InvalidIndexedRemovals] == 1)
                                    await InspectInvalidIndexedRemoval(args,entry,token);
                                deferred |= ReconcileIssues.DeferredInvalidEntry;
                            }
                            else if (evidence == IndexedRemovalEvidence.NotFound) notFound.Add(entry);
                            else if (evidence == IndexedRemovalEvidence.Moved)
                                moved.Add((entry,destination.Store,destination.Folder,destination.Mail));
                            else
                            {
                                if (evidence == IndexedRemovalEvidence.SameFolder) CountCadence(SyncCadenceCounter.RetainedIndexedMail);
                                else if (evidence == IndexedRemovalEvidence.NonMail) CountCadence(SyncCadenceCounter.RetainedIndexedNonMail);
                                deferred |= ReconcileIssues.DeferredRetainedEntry;
                                retainedInBatch = true;
                            }
                        }

                        RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                        if (!EvidenceIsCurrent()) return deferred | ReconcileIssues.Other;
                        if (newlyUnchecked.Count != 0)
                        {
                            args.EntryIds = newlyUnchecked.ToArray();
                            await Rpc<PaneArgs,int>("MarkReconcileLocationsPending",args,token);
                            args.EntryIds = null;
                            EnsureScan(token);
                            PublishLocationStatus(args.StoreId,newlyUnchecked,true);
                            if (!EvidenceIsCurrent()) return deferred | ReconcileIssues.Other;
                            long retryAfter = Stopwatch.GetTimestamp() + 15 * 60 * Stopwatch.Frequency;
                            foreach (string entry in newlyUnchecked)
                            {
                                if (invalidRemovalRetryAfter.Count >= 2048) break;
                                invalidRemovalRetryAfter[(args.StoreId,args.FolderEntryId,entry)] = retryAfter;
                            }
                        }
                        if (retainedInBatch && notFound.Count + moved.Count != 0)
                        {
                            if (mixedCandidates == null)
                                mixedCandidates = new List<(string Entry, string Store, string Folder, string Mail)>();
                            mixedCandidates.AddRange(notFound.Select(entry => (entry,(string)null,(string)null,(string)null)).Concat(moved)
                                .Skip(Math.Max(0,mixedOffset - mixedSeen))
                                .Take(MaxMixedRemovalChecks - mixedCandidates.Count));
                            mixedSeen += notFound.Count + moved.Count;
                        }
                        if (!retainedInBatch && notFound.Count + moved.Count != 0)
                            await CommitConfirmedRemovals(args,notFound.Concat(moved.Select(candidate => candidate.Entry)).ToArray(),token);
                        CompletedWork(batchSize,args.FolderPath);
                        start += batchSize;
                        if (start < entries.Length || args.Offset < count) await YieldBetweenBatches(token);
                    }
                }
                if (mixedCandidates?.Count > 0)
                {
                    var issue = await ConfirmMixedRemovals(args,mixedCandidates,EvidenceIsCurrent,token);
                    if (issue != ReconcileIssues.None) return deferred | issue;
                }
                bool currentEnd = CurrentFolder() && (count == 0 || !WatchChanged());
                if (currentEnd)
                {
                    // The offset is a scheduling hint. Every chosen entry must acquire fresh proof.
                    int next = mixedOffset + (mixedCandidates?.Count ?? 0);
                    if (next < mixedSeen) mixedRemovalOffsets[key] = next;
                    else mixedRemovalOffsets.Remove(key);
                }
                return currentEnd ? deferred : deferred | ReconcileIssues.Other;
            }
            finally
            {
                if (deferred != ReconcileIssues.None) dirtyFolders.Add((args.StoreId,args.FolderEntryId));
            }
        }

        private async Task<ReconcileIssues> ConfirmMixedRemovals(PaneArgs original,
            List<(string Entry, string Store, string Folder, string Mail)> candidates,
            Func<bool> evidenceIsCurrent, CancellationToken token)
        {
            EnsureScan(token);
            if (!evidenceIsCurrent()) return ReconcileIssues.Other;
            var confirmation = new PaneArgs {
                StoreId=original.StoreId, FolderEntryId=original.FolderEntryId, FolderPath=original.FolderPath,
                ConfirmingRemovals=true
            };
            // Pin the Worker's write version before Outlook constructs the second table.
            confirmation.ReconcileId = await Rpc<string>("BeginReconcileFolder",confirmation,token);
            if (!evidenceIsCurrent()) return ReconcileIssues.Other;
            var folder = Read("NameSpace.GetFolderFromID.ConfirmRemovals",
                () => session.GetFolderFromID(confirmation.FolderEntryId,confirmation.StoreId));
            try
            {
                var table = Read("Folder.GetTable.ConfirmRemovals",() => folder.GetTable());
                try { await SendFolderInventory(confirmation,table,token); }
                finally { Release(table); }
            }
            finally { Release(folder); }
            if (!evidenceIsCurrent()) return ReconcileIssues.Other;
            confirmation.Complete = true;
            confirmation.Batches = checked((int)confirmation.Sequence);
            confirmation.Sequence = 0;

            var remaining = candidates.ToDictionary(candidate => candidate.Entry,StringComparer.Ordinal);
            try
            {
                var plan = await Rpc<FolderReconcilePlan>("PrepareReconcileFolder",confirmation,token);
                bool confirmedNonMail = await ConfirmNonMailInventoryRows(confirmation,plan.Missing,evidenceIsCurrent,token);
                if (!evidenceIsCurrent()) return ReconcileIssues.Other;
                if (!confirmedNonMail)
                {
                    CountCadence(SyncCadenceCounter.RemovalConfirmationMissing);
                    return ReconcileIssues.DeferredRemovalConfirmation;
                }
                var confirmed = new List<string>(SyncBatchSize);
                var slice = Stopwatch.StartNew();
                for (; confirmation.Offset < plan.RemovalCandidates && remaining.Count != 0;)
                {
                    if (!evidenceIsCurrent()) return ReconcileIssues.Other;
                    var absent = await Rpc<string[]>("ReadReconcileRemovalCandidates",confirmation,token);
                    if (absent.Length == 0 || absent.Length > plan.RemovalCandidates - confirmation.Offset)
                        throw new InvalidDataException("Incomplete removal confirmation.");
                    confirmation.Offset += absent.Length;
                    foreach (string entry in absent)
                    {
                        await YieldIfNeeded(slice,token);
                        if (!remaining.TryGetValue(entry,out var candidate)) continue;
                        remaining.Remove(entry);
                        object item = GetReconcileItem(confirmation,entry,SyncCadenceCounter.InvalidIndexedRemovals,out _,out bool notFound);
                        try
                        {
                            if (candidate.Store == null ? notFound :
                                item is Outlook.MailItem mail && ReadMovedDestination(mail,confirmation,out var actual) &&
                                SameReconcileEntry(candidate.Store,candidate.Folder,actual.Store,actual.Folder) &&
                                SameReconcileEntry(candidate.Store,candidate.Mail,actual.Store,actual.Mail))
                                confirmed.Add(entry);
                        }
                        finally { Release(item); }
                        if (confirmed.Count != SyncBatchSize) continue;
                        if (!evidenceIsCurrent()) return ReconcileIssues.Other;
                        await CommitConfirmedRemovals(confirmation,confirmed.ToArray(),token);
                        confirmed.Clear();
                        await YieldBetweenBatches(token);
                    }
                }
                RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                if (!evidenceIsCurrent()) return ReconcileIssues.Other;
                if (confirmed.Count != 0) await CommitConfirmedRemovals(confirmation,confirmed.ToArray(),token);
                return ReconcileIssues.None;
            }
            catch (PipeRpcException error) when (error.Message == "reconcile_evidence_stale")
            {
                if (!evidenceIsCurrent()) return ReconcileIssues.Other;
                CountCadence(SyncCadenceCounter.RemovalConfirmationStale);
                return ReconcileIssues.DeferredRemovalConfirmation;
            }
        }

        private async Task<bool> ConfirmNonMailInventoryRows(PaneArgs args,int count,
            Func<bool> evidenceIsCurrent,CancellationToken token)
        {
            // Folder tables include non-mail items. The mail index deliberately has no row for them.
            var slice = Stopwatch.StartNew();
            for (args.Offset = 0; args.Offset < count;)
            {
                if (!evidenceIsCurrent()) return false;
                var entries = await Rpc<string[]>("ReadReconcileMissing",args,token);
                if (entries.Length == 0 || entries.Length > count - args.Offset)
                    throw new InvalidDataException("Incomplete missing-entry confirmation.");
                args.Offset += entries.Length;
                foreach (string entry in entries)
                {
                    await YieldIfNeeded(slice,token);
                    if (!evidenceIsCurrent()) return false;
                    object item = GetReconcileItem(args,entry,SyncCadenceCounter.InvalidInventoryOpens,out _,out _);
                    try
                    {
                        if (item == null || item is Outlook.MailItem) return false;
                        CountCadence(SyncCadenceCounter.RemovalConfirmationNonMail);
                    }
                    finally { Release(item); }
                }
            }
            args.Offset = 0;
            RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
            return true;
        }

        private async Task CommitConfirmedRemovals(PaneArgs args, string[] entries, CancellationToken token)
        {
            args.EntryIds = entries;
            try
            {
                var removed = await Rpc<string[]>("DeletePreparedReconcileEntries",args,token);
                if (removed.Length != 0) resourceGovernor.NoteSyncActivity();
                Revoke(args.StoreId,removed);
                args.Sequence++;
            }
            catch (PipeRpcException error) when (error.Message == "reconcile_evidence_stale") { throw; }
            catch { Revoke(args.StoreId,null); throw; }
            finally { args.EntryIds = null; }
        }

        private async Task InspectInvalidIndexedRemoval(PaneArgs args, string entry, CancellationToken token)
        {
            // Sample one unresolved row per diagnosed pass. The result only classifies the
            // old index row and cannot authorize a deletion or a move.
            var status = SyncCadenceCounter.InvalidIndexedOther;
            try
            {
                var location = new MailLocation { StoreId = args.StoreId, EntryId = entry, FolderPath = args.FolderPath };
                var rows = await Rpc<ManualRequest,MailIndexStatusInfo[]>("GetMailIndexStatus",
                    new ManualRequest { Locations = new[] { location } },token);
                if (rows.Length == 1 && rows[0].Indexed && !rows[0].Deleted && rows[0].FolderMatches)
                {
                    if (rows[0].IndexStatus == "UNREADABLE") status = SyncCadenceCounter.InvalidIndexedUnreadable;
                    else if (rows[0].IndexStatus == "OK") status = SyncCadenceCounter.InvalidIndexedReadable;
                }
            }
            catch (Exception error) when (!token.IsCancellationRequested && !Denied(error.HResult) &&
                (error is IOException || error is TimeoutException || error is InvalidOperationException)) { }
            CountCadence(status);
        }

        private bool IsReconcileFolderCurrent(PaneArgs args)
        {
            if (dirtyFolders.Contains((args.StoreId,args.FolderEntryId))) return false;
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = Read("NameSpace.GetFolderFromID.Reconcile",() => session.GetFolderFromID(args.FolderEntryId,args.StoreId));
                return folder != null && NormalizeFolderPath(Read("Folder.FolderPath.Reconcile",() => folder.FolderPath)) ==
                    NormalizeFolderPath(args.FolderPath);
            }
            catch (COMException error) when (error.ErrorCode == NotFound) { return false; }
            finally { Release(folder); }
        }

        private object GetReconcileItem(PaneArgs args, string entry, SyncCadenceCounter counter,
            out bool invalidEntry, out bool notFound)
        {
            invalidEntry = false;
            notFound = false;
            try { return Read("NameSpace.GetItemFromID.Reconcile",() => session.GetItemFromID(entry,args.StoreId)); }
            catch (COMException error) when (error.ErrorCode == NotFound) { notFound = true; return null; }
            catch (COMException error) when (error.ErrorCode == InvalidReconcileEntryId)
            {
                invalidEntry = true;
                CountCadence(counter);
                if (counter == SyncCadenceCounter.InvalidInventoryOpens) DeferInvalidEntry(args);
                return null;
            }
        }

        private IndexedRemovalEvidence ReadIndexedRemovalEvidence(PaneArgs args, string entry,
            out (string Store,string Folder,string Mail) destination)
        {
            destination = default;
            var key = (args.StoreId,args.FolderEntryId,entry);
            var counters = FolderRechecks((args.StoreId,args.FolderEntryId));
            if (counters != null) counters.Candidates++;
            long now = Stopwatch.GetTimestamp();
            if (invalidRemovalRetryAfter.TryGetValue(key,out long retryAfter))
            {
                if (now < retryAfter)
                {
                    CountCadence(SyncCadenceCounter.CachedInvalidIndexedRemovals);
                    if (counters != null) counters.Cached++;
                    return IndexedRemovalEvidence.CachedInvalidEntry;
                }
                invalidRemovalRetryAfter.Remove(key);
                if (counters != null) counters.Expired++;
            }
            if (counters != null) counters.Opens++;
            object item = GetReconcileItem(args,entry,SyncCadenceCounter.InvalidIndexedRemovals,out bool invalidEntry,out bool notFound);
            try
            {
                if (invalidEntry)
                {
                    if (counters != null) counters.Invalid++;
                    if (cadenceLogPath != null) CountCadence(InvalidRemovalIdShape(entry));
                    return IndexedRemovalEvidence.InvalidEntry;
                }
                if (item == null) return notFound ? IndexedRemovalEvidence.NotFound : IndexedRemovalEvidence.Unknown;
                if (!(item is Outlook.MailItem mail)) return IndexedRemovalEvidence.NonMail;
                if (ReadMovedDestination(mail,args,out destination)) return IndexedRemovalEvidence.Moved;
                return destination.Store == null ? IndexedRemovalEvidence.Unknown : IndexedRemovalEvidence.SameFolder;
            }
            finally { Release(item); }
        }

        private bool ReadMovedDestination(Outlook.MailItem mail, PaneArgs source,
            out (string Store,string Folder,string Mail) destination)
        {
            destination = default;
            object parent = null;
            try
            {
                parent = Read("MailItem.Parent.Reconcile",() => mail.Parent);
                if (!(parent is Outlook.MAPIFolder folder)) return false;
                string store = Read("Folder.StoreID.Reconcile",() => folder.StoreID);
                string entry = Read("Folder.EntryID.Reconcile",() => folder.EntryID);
                if (string.IsNullOrEmpty(store) || string.IsNullOrEmpty(entry)) return false;
                bool moved = !SameReconcileEntry(source.StoreId,source.FolderEntryId,store,entry);
                string mailEntry = moved ? Read("MailItem.EntryID.Reconcile",() => mail.EntryID) : null;
                if (moved && string.IsNullOrEmpty(mailEntry)) return false;
                destination = (store,entry,mailEntry);
                return moved;
            }
            catch (COMException error) when (!Denied(error.HResult)) { return false; }
            finally { Release(parent); }
        }

        private bool SameReconcileEntry(string store, string entry, string otherStore, string otherEntry) =>
            store == otherStore && (entry == otherEntry ||
                Read("NameSpace.CompareEntryIDs.Reconcile",() => session.CompareEntryIDs(entry,otherEntry)));

        private static SyncCadenceCounter InvalidRemovalIdShape(string entry)
        {
            // Only count the documented four-byte MAPI header pattern. Provider data is opaque.
            if (string.IsNullOrEmpty(entry) || entry.Length <= 8 || (entry.Length & 1) != 0 || !entry.All(Uri.IsHexDigit))
                return SyncCadenceCounter.InvalidIndexedUnexpectedEncoding;
            return entry.StartsWith("00000000",StringComparison.Ordinal)
                ? SyncCadenceCounter.InvalidIndexedZeroFlags : SyncCadenceCounter.InvalidIndexedNonzeroFlags;
        }

        private static bool StillInReconcileFolder(Outlook.MailItem item, PaneArgs args, bool checkPath = false)
        {
            object parent = Read("MailItem.Parent.Reconcile",() => item.Parent);
            try
            {
                if (!(parent is Outlook.MAPIFolder folder))
                    throw new InvalidDataException("Unverified reconciliation folder.");
                string store = Read("Folder.StoreID.Reconcile",() => folder.StoreID);
                string entry = Read("Folder.EntryID.Reconcile",() => folder.EntryID);
                if (string.IsNullOrEmpty(store) || string.IsNullOrEmpty(entry))
                    throw new InvalidDataException("Unverified reconciliation folder identity.");
                return store == args.StoreId && entry == args.FolderEntryId &&
                    (!checkPath || NormalizeFolderPath(Read("Folder.FolderPath.Reconcile",() => folder.FolderPath)) ==
                        NormalizeFolderPath(args.FolderPath));
            }
            finally { Release(parent); }
        }
    }
}
