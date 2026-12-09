using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    internal sealed class FolderScopeWatcher : IDisposable
    {
        private sealed class CollectionWatch : IDisposable
        {
            private readonly Outlook.Folders folders;
            private readonly Outlook.FoldersEvents_FolderChangeEventHandler change;
            private readonly Outlook.FoldersEvents_FolderAddEventHandler add;
            private readonly Outlook.FoldersEvents_FolderRemoveEventHandler remove;

            internal CollectionWatch(Outlook.Folders folders, Action changed)
            {
                this.folders = folders;
                change = _ => changed();
                add = _ => changed();
                remove = () => changed();
                try
                {
                    folders.FolderChange += change;
                    folders.FolderAdd += add;
                    folders.FolderRemove += remove;
                }
                catch { Dispose(); throw; }
            }

            public void Dispose()
            {
                try
                {
                    try { folders.FolderChange -= change; }
                    finally
                    {
                        try { folders.FolderAdd -= add; }
                        finally { folders.FolderRemove -= remove; }
                    }
                }
                finally { Release(folders); }
            }
        }

        private readonly Dispatcher dispatcher;
        private readonly Outlook.NameSpace session;
        private readonly Outlook.Explorer explorer;
        private readonly OutlookIndex index;
        private readonly SearchPane pane;
        private readonly Action<Exception> stopOnDenial;
        private readonly List<CollectionWatch> watches = new List<CollectionWatch>();
        private FolderTarget[] chain = Array.Empty<FolderTarget>();
        private FolderTarget watched;
        private FolderTarget[] switchSnapshot;
        private DispatcherOperation refresh;
        private Task<bool> pendingRelocation;
        private bool disposed;

        internal FolderScopeWatcher(Dispatcher dispatcher, Outlook.NameSpace session, Outlook.Explorer explorer,
            OutlookIndex index, SearchPane pane, Action<Exception> stopOnDenial)
        {
            this.dispatcher = dispatcher;
            this.session = session;
            this.explorer = explorer;
            this.index = index;
            this.pane = pane;
            this.stopOnDenial = stopOnDenial;
            index.Changed += Recheck;
        }

        internal FolderTarget Current()
        {
            return CurrentChain().LastOrDefault();
        }

        private FolderTarget[] CurrentChain()
        {
            dispatcher.VerifyAccess();
            if (disposed || index.Stopped) return Array.Empty<FolderTarget>();
            try
            {
                var folder = Read("Explorer.CurrentFolder.Scope", () => explorer.CurrentFolder);
                try { return folder == null ? Array.Empty<FolderTarget>() : Snapshot(folder); }
                finally { Release(folder); }
            }
            catch (COMException error) when (error.ErrorCode == NotFound) { return Array.Empty<FolderTarget>(); }
            catch (Exception error) { Failure(error); return Array.Empty<FolderTarget>(); }
        }

        internal FolderTarget Pick()
        {
            dispatcher.VerifyAccess();
            if (disposed || index.Stopped) return null;
            try
            {
                var folder = Read("NameSpace.PickFolder", () => session.PickFolder());
                try { return folder == null || disposed || index.Stopped ? null : Snapshot(folder).Last(); }
                finally { Release(folder); }
            }
            catch (Exception error) { Failure(error); return null; }
        }

        internal FolderTarget FolderSwitch()
        {
            dispatcher.VerifyAccess();
            if (disposed || index.Stopped) return null;
            var folders = CurrentChain();
            if (index.Stopped) return null;
            var current = folders.LastOrDefault();
            if (watched != null && SameIdentity(watched,current))
            {
                refresh?.Abort();
                RefreshWatched(folders);
            }
            if (index.Stopped) return null;
            switchSnapshot = folders;
            try { pane.OnExplorerFolderSwitched(current); }
            finally { switchSnapshot = null; }
            return current;
        }

        internal void Watch(FolderTarget target)
        {
            dispatcher.VerifyAccess();
            if (disposed) return;
            if (SameIdentity(watched,target))
            {
                if (switchSnapshot == null) Recheck();
                return;
            }
            refresh?.Abort();
            refresh = null;
            ClearWatches();
            watched = target;
            pendingRelocation = null;
            chain = Array.Empty<FolderTarget>();
            if (target == null || index.Stopped || !index.Active.Contains(target.StoreId)) return;
            if (switchSnapshot != null && SameIdentity(target,switchSnapshot.LastOrDefault()))
            {
                var snapshot = switchSnapshot;
                refresh = dispatcher.BeginInvoke(DispatcherPriority.Background,new Action(() => RefreshWatched(snapshot)));
            }
            else Recheck();
        }

        internal void Recheck()
        {
            if (dispatcher.HasShutdownStarted) return;
            if (!dispatcher.CheckAccess())
            {
                dispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(Recheck));
                return;
            }
            if (disposed || watched == null || index.Stopped || refresh?.Status == DispatcherOperationStatus.Pending) return;
            refresh = dispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(() => RefreshWatched()));
        }

        private void RefreshWatched(FolderTarget[] snapshot = null)
        {
            refresh = null;
            var previous = watched;
            if (disposed || previous == null || index.Stopped) return;
            if (!index.Active.Contains(previous.StoreId)) { ClearWatches(); return; }
            try
            {
                var next = snapshot ?? Resolve(previous);
                var current = next.LastOrDefault();
                var changed = chain.Length == 0 ? new[] { previous } : chain;
                var oldRoot = current == null ? previous : changed.FirstOrDefault(before => next.Any(after =>
                    SameIdentity(before, after) && (before.FolderPath != after.FolderPath || before.IsExcluded != after.IsExcluded)));
                var newRoot = oldRoot == null ? null : next.FirstOrDefault(after => SameIdentity(oldRoot, after));

                if (watches.Count != next.Length ||
                    !chain.Select(folder => folder.FolderEntryId).SequenceEqual(next.Select(folder => folder.FolderEntryId)))
                    ReplaceWatches(next);
                chain = next;
                watched = current;

                if (oldRoot != null)
                {
                    // The scanner owns the subtree transaction. Check the old job before publishing a path it may be repairing.
                    if (previous.IsExcluded && current != null && !current.IsExcluded)
                        index.RescanRestoredFolder(newRoot ?? current);
                    var completion = previous.IsExcluded ? null : index.QueueFolderRelocation(oldRoot, newRoot);
                    Notify(previous, current, completion);
                }
                else
                {
                    var completion = index.PendingFolderRelocation(current);
                    if (completion != pendingRelocation) Notify(previous, current, completion);
                }
            }
            catch (Exception error) { Failure(error); }
        }

        private void Notify(FolderTarget previous, FolderTarget current, Task<bool> completion)
        {
            pendingRelocation = completion;
            bool updating = completion != null && current != null && !current.IsExcluded;
            pane.OnWatchedFolderChanged(previous, current, updating);
            if (updating) _ = FinishRelocation(current, completion);
        }

        private async Task FinishRelocation(FolderTarget target, Task<bool> completion)
        {
            try
            {
                if (!await completion.ConfigureAwait(false) || dispatcher.HasShutdownStarted) return;
                await dispatcher.InvokeAsync(() =>
                {
                    if (disposed || index.Stopped || pendingRelocation != completion || !SameIdentity(watched, target)) return;
                    pendingRelocation = null;
                    pane.OnWatchedFolderChanged(target, watched, false);
                });
            }
            catch (Exception error) { Failure(error); }
        }

        private FolderTarget[] Resolve(FolderTarget target)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = Read("NameSpace.GetFolderFromID.Scope", () => session.GetFolderFromID(target.FolderEntryId, target.StoreId));
                return folder == null ? Array.Empty<FolderTarget>() : Snapshot(folder);
            }
            catch (COMException error) when (error.ErrorCode == NotFound) { return Array.Empty<FolderTarget>(); }
            finally { Release(folder); }
        }

        private FolderTarget[] Snapshot(Outlook.MAPIFolder folder) => Snapshot(folder,index);

        internal static FolderTarget[] Snapshot(Outlook.MAPIFolder folder,OutlookIndex index)
        {
            var storeId = Read("Folder.StoreID.Scope", () => folder.StoreID);
            var source = index.Sources.FirstOrDefault(value => value.Id == storeId);
            var excluded = source == null || !index.Active.Contains(storeId) ? null : index.GetExcludedFolderIds(storeId);
            bool mail = Read("Folder.DefaultItemType.Scope", () => folder.DefaultItemType) == Outlook.OlItemType.olMailItem;
            var nodes = new List<(string Id, string Path)>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            var node = folder;
            try
            {
                while (node != null)
                {
                    string id = Read("Folder.EntryID.Scope", () => node.EntryID);
                    if (!seen.Add(id)) throw new InvalidOperationException("A folder ancestor was repeated.");
                    nodes.Add((id, Read("Folder.FolderPath.Scope", () => node.FolderPath)));
                    var parent = Read("Folder.Parent.Scope", () => node.Parent);
                    if (node != folder) Release(node);
                    node = parent as Outlook.MAPIFolder;
                    if (node == null) Release(parent);
                }
            }
            finally { if (node != null && node != folder) Release(node); }

            nodes.Reverse();
            bool isExcluded = false;
            return nodes.Select(nodeInfo =>
            {
                isExcluded |= excluded?.Contains(nodeInfo.Id) == true;
                return new FolderTarget(storeId, source?.Name, nodeInfo.Id, nodeInfo.Path, mail, isExcluded, source?.Pst == true);
            }).ToArray();
        }

        private void ReplaceWatches(FolderTarget[] folders)
        {
            ClearWatches();
            try
            {
                foreach (var target in folders)
                {
                    var folder = Read("NameSpace.GetFolderFromID.ScopeWatch", () => session.GetFolderFromID(target.FolderEntryId, target.StoreId));
                    try { watches.Add(new CollectionWatch(Read("Folder.Folders.ScopeWatch", () => folder.Folders), Recheck)); }
                    finally { Release(folder); }
                }
            }
            catch { ClearWatches(); throw; }
        }

        private void ClearWatches()
        {
            foreach (var watch in watches)
            {
                try { watch.Dispose(); }
                catch (Exception error) { Failure(error); }
            }
            watches.Clear();
        }

        private static bool SameIdentity(FolderTarget left, FolderTarget right) =>
            left?.StoreId == right?.StoreId && left?.FolderEntryId == right?.FolderEntryId;

        private void Failure(Exception error)
        {
            if (!dispatcher.CheckAccess())
            {
                if (!dispatcher.HasShutdownStarted) dispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(() => Failure(error)));
                return;
            }
            if (Denied(error.HResult)) stopOnDenial(error);
            else if (!disposed) index.Failure(error);
        }

        public void Dispose()
        {
            dispatcher.VerifyAccess();
            if (disposed) return;
            disposed = true;
            index.Changed -= Recheck;
            refresh?.Abort();
            ClearWatches();
        }
    }
}
