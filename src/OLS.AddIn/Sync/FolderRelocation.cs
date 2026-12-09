using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Outlook = Microsoft.Office.Interop.Outlook;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    public sealed class FolderRelocationArgs
    {
        public string StoreId, OldFolderPath, FolderPath, RelocationId;
        public string[] EntryIds;
        public int Sequence, Batches, Total;
        public bool ExcludedSubtree, Complete;
    }

    public sealed class FolderRelocationReceipt
    {
        public int Updated { get; set; }
        public int Removed { get; set; }
    }

    internal sealed partial class OutlookIndex
    {
        private static readonly Outlook.OlDefaultFolders[] ExcludedDefaultFolders =
        {
            Outlook.OlDefaultFolders.olFolderDeletedItems, Outlook.OlDefaultFolders.olFolderJunk,
            Outlook.OlDefaultFolders.olFolderDrafts, Outlook.OlDefaultFolders.olFolderOutbox,
            Outlook.OlDefaultFolders.olFolderSyncIssues
        };

        private sealed class FolderRelocation
        {
            internal FolderTarget Previous, Destination;
            internal readonly HashSet<string> BlockedPaths = new HashSet<string>(StringComparer.Ordinal);
            internal readonly TaskCompletionSource<bool> Completed = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            internal long Version;
            internal bool Committing;
        }

        private readonly Dictionary<(string, string), FolderRelocation> folderRelocations =
            new Dictionary<(string, string), FolderRelocation>();
        private readonly Dictionary<string, HashSet<string>> excludedFolderIds =
            new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        private readonly List<FolderTarget> folderRescans = new List<FolderTarget>();
        private long folderRescanVersion;

        internal event Action<string, string> FolderRowsRevoked;
        internal bool HasFolderExclusions => folderRelocations.Count != 0;

        internal string[] PeopleStores(string[] searchStores) => !HasFolderExclusions ? searchStores :
            searchStores.Where(store => !folderRelocations.Values.Any(job => job.Previous.StoreId == store)).ToArray();

        internal static bool IsWithinFolder(string path, string root) =>
            path == root || path.StartsWith(root + "/", StringComparison.Ordinal);

        internal bool IsFolderExcluded(string store, string path)
        {
            if (!HasFolderExclusions || path == null) return false;
            string normalized = NormalizeFolderPath(path);
            return folderRelocations.Values.Any(job => job.Previous.StoreId == store &&
                job.BlockedPaths.Any(root => IsWithinFolder(normalized, root)));
        }

        internal Task<bool> PendingFolderRelocation(FolderTarget target)
        {
            if (target == null || !HasFolderExclusions) return null;
            return folderRelocations.Values.FirstOrDefault(job => job.Previous.StoreId == target.StoreId &&
                job.BlockedPaths.Any(root => IsWithinFolder(target.FolderPath, root)))?.Completed.Task;
        }

        internal static string NormalizeFolderPath(string path) => path.Replace('\\', '/').TrimEnd('/');

        internal void RescanRestoredFolder(FolderTarget target)
        {
            if (folderRescans.Any(other => FolderTarget.SameSearch(other, target))) return;
            watermarks.ForgetStore(target.StoreId);
            folderRescans.Add(target);
            folderRescanVersion++;
            CancelScan();
            Start();
        }

        internal HashSet<string> GetExcludedFolderIds(string storeId, Outlook.Store source = null)
        {
            uiDispatcher.VerifyAccess();
            if (excludedFolderIds.TryGetValue(storeId, out var ids)) return ids;
            var store = source ?? Read("NameSpace.GetStoreFromID.FolderScope", () => session.GetStoreFromID(storeId));
            try
            {
                ids = new HashSet<string>(StringComparer.Ordinal);
                foreach (var kind in ExcludedDefaultFolders)
                {
                    Outlook.MAPIFolder folder = null;
                    try
                    {
                        folder = Read("Store.GetDefaultFolder.FolderScope", () => store.GetDefaultFolder(kind));
                        if (folder != null) ids.Add(Read("Folder.EntryID.FolderScope", () => folder.EntryID));
                    }
                    catch (COMException error) when (error.ErrorCode == NotFound) { }
                    finally { Release(folder); }
                }
                excludedFolderIds.Add(storeId, ids);
                return ids;
            }
            finally { if (source == null) Release(store); }
        }

        internal Task<bool> QueueFolderRelocation(FolderTarget previous, FolderTarget destination)
        {
            uiDispatcher.VerifyAccess();
            if (Stopped || Synthetic || !Active.Contains(previous.StoreId)) return Task.FromResult(false);
            var key = (previous.StoreId, previous.FolderEntryId);
            if (folderRelocations.TryGetValue(key, out var job))
            {
                if (job.Destination?.FolderPath == destination?.FolderPath &&
                    job.Destination?.IsExcluded == destination?.IsExcluded) return job.Completed.Task;
            }
            else
            {
                job = new FolderRelocation { Previous = previous };
                folderRelocations.Add(key, job);
            }

            job.Destination = destination;
            job.Version++;
            watermarks.ForgetStore(previous.StoreId);
            if (destination != null && destination.StoreId != previous.StoreId)
                watermarks.ForgetStore(destination.StoreId);
            bool oldAdded = job.BlockedPaths.Add(previous.FolderPath);
            bool newAdded = destination != null && job.BlockedPaths.Add(destination.FolderPath);
            if (!job.Committing) CancelScan();
            RevocationEpoch++;
            if (oldAdded) Publish(FolderRowsRevoked, notify => notify(previous.StoreId, previous.FolderPath), "Pane.FolderRowsRevoked");
            if (newAdded) Publish(FolderRowsRevoked, notify => notify(previous.StoreId, destination.FolderPath), "Pane.FolderRowsRevoked");
            Start();
            return job.Completed.Task;
        }

        private async Task RunFolderRelocation(FolderRelocation job, CancellationToken token)
        {
            BeginProgress(OLS.Core.SyncPhase.Relocating, "正在更新資料夾範圍…");
            var previous = job.Previous;
            var destination = job.Destination;
            long version = job.Version;
            var args = new FolderRelocationArgs
            {
                StoreId = previous.StoreId,
                OldFolderPath = previous.FolderPath,
                ExcludedSubtree = destination == null || destination.IsExcluded
            };
            var observed = new List<(string Id, string Path)>();
            try
            {
                args.RelocationId = await Rpc<FolderRelocationArgs, string>("BeginFolderRelocation", args, token);
                if (!args.ExcludedSubtree) await CollectRelocationSubtree(destination, args, observed, token);
                var slice = Stopwatch.StartNew();
                foreach (var folder in observed)
                {
                    await YieldIfNeeded(slice, token);
                    ConfirmRelocationPath(args.StoreId, folder.Id, folder.Path);
                }
                if (args.ExcludedSubtree) ConfirmRelocationPath(args.StoreId, previous.FolderEntryId, destination?.FolderPath);

                EnsureScan(token);
                if (version != job.Version) throw new OperationCanceledException(token);
                args.Complete = true;
                args.Batches = args.Sequence;
                job.Committing = true;
                var receipt = await Rpc<FolderRelocationArgs, FolderRelocationReceipt>("RelocateFolderEntries", args, token);
                if (receipt.Updated != 0 || receipt.Removed != 0) resourceGovernor.NoteSyncActivity();
                args.RelocationId = null;

                if (version != job.Version)
                {
                    if (destination != null && !destination.IsExcluded) job.Previous = destination;
                    CancelScan();
                    EnsureScan(token);
                }
                folderRelocations.Remove((previous.StoreId, previous.FolderEntryId));
                job.Completed.TrySetResult(true);
            }
            finally
            {
                job.Committing = false;
                if (args.RelocationId != null)
                {
                    try
                    {
                        using (var limit = new CancellationTokenSource(1000))
                            await client.CallAsync<FolderRelocationArgs, bool>("AbortFolderRelocation", args, limit.Token);
                    }
                    catch (Exception) { /* A later Begin discards an abandoned relocation. */ }
                }
            }
        }

        private void ConfirmRelocationPath(string store, string id, string expectedPath)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = Read("NameSpace.GetFolderFromID.Relocation", () => session.GetFolderFromID(id, store));
                string actual = folder == null ? null : NormalizeFolderPath(Read("Folder.FolderPath.Relocation", () => folder.FolderPath));
                if (actual != expectedPath) throw new IOException("Folder changed during location enumeration.");
            }
            catch (COMException ex) when (ex.ErrorCode == NotFound && expectedPath == null) { }
            finally { Release(folder); }
        }

        private async Task CollectRelocationSubtree(FolderTarget target, FolderRelocationArgs args,
            List<(string Id, string Path)> observed, CancellationToken token)
        {
            var queue = new Queue<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            var excluded = GetExcludedFolderIds(target.StoreId);
            var slice = Stopwatch.StartNew();
            queue.Enqueue(target.FolderEntryId);
            while (queue.Count != 0)
            {
                await YieldIfNeeded(slice, token);
                string id = queue.Dequeue();
                if (!seen.Add(id) || excluded.Contains(id)) continue;
                var folder = Read("NameSpace.GetFolderFromID.Relocation", () => session.GetFolderFromID(id, target.StoreId));
                try
                {
                    string path = NormalizeFolderPath(Read("Folder.FolderPath.Relocation", () => folder.FolderPath));
                    if (!IsWithinFolder(path, target.FolderPath) || (id == target.FolderEntryId && path != target.FolderPath))
                        throw new IOException("Folder changed during location enumeration.");
                    observed.Add((id, path));
                    ProgressActivity(path);
                    if (Read("Folder.DefaultItemType.Relocation", () => folder.DefaultItemType) == Outlook.OlItemType.olMailItem)
                    {
                        await CollectRelocationEntryIds(folder, path, args, token);
                        slice.Restart();
                    }
                    var children = Read("Folder.Folders.Relocation", () => folder.Folders);
                    try
                    {
                        int count = Read("Folders.Count.Relocation", () => children.Count);
                        for (int i = 1; i <= count; i++)
                        {
                            var child = Read("Folders.Item.Relocation", () => children[i]);
                            try { queue.Enqueue(Read("Folder.EntryID.Relocation", () => child.EntryID)); }
                            finally { Release(child); }
                            await YieldIfNeeded(slice, token);
                        }
                    }
                    finally { Release(children); }
                }
                finally { Release(folder); }
            }
        }

        private async Task CollectRelocationEntryIds(Outlook.MAPIFolder folder, string path, FolderRelocationArgs args,
            CancellationToken token)
        {
            var table = Read("Folder.GetTable.Relocation", () => folder.GetTable());
            try
            {
                const int byteBudget = 12 * 1024 * 1024 - 65536;
                var entries = new List<string>(2000);
                int bytes = 0;
                var slice = Stopwatch.StartNew();
                while (true)
                {
                    await YieldIfNeeded(slice, token);
                    if (Read("Table.EndOfTable.Relocation", () => table.EndOfTable)) break;
                    var row = Read("Table.GetNextRow.Relocation", () => table.GetNextRow());
                    string id;
                    try { id = Read("Row.EntryID.Relocation", () => (string)row["EntryID"]); }
                    finally { Release(row); }
                    if (string.IsNullOrEmpty(id) || id.Length > (byteBudget - 3) / 6)
                        throw new IOException("Invalid folder inventory entry.");
                    int entrySize = id.Length * 6 + 3;
                    if (entries.Count == 2000 || bytes + entrySize > byteBudget)
                    {
                        await SendRelocationBatch(path, args, entries, token);
                        bytes = 0;
                        slice.Restart();
                    }
                    entries.Add(id);
                    ProgressActivity(path);
                    bytes += entrySize;
                }
                if (entries.Count != 0) await SendRelocationBatch(path, args, entries, token);
            }
            finally { Release(table); }
        }

        private async Task SendRelocationBatch(string path, FolderRelocationArgs args, List<string> entries, CancellationToken token)
        {
            args.FolderPath = path;
            args.EntryIds = entries.ToArray();
            await Rpc<FolderRelocationArgs, bool>("AddFolderRelocationEntries", args, token);
            args.Sequence++;
            args.Total += entries.Count;
            args.EntryIds = null;
            entries.Clear();
        }
    }
}
