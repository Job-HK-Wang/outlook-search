using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;
using Outlook = Microsoft.Office.Interop.Outlook;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    public sealed class PaneArgs
    {
        public string StoreId, FolderEntryId, FolderPath, ReconcileId, SearchId, Fragment;
        public string[] EntryIds, StoreIds;
        public int Total, Batches, Offset;
        public long Sequence;
        public bool Envelope, ReturnDeleted;
        public long WatermarkUtc;
        public long? LastFullReconcileUtc;
        public long? PolicyEpoch;
        public int? BodyStripperVersion;
        public bool ReverseReconciled;
        public bool Complete, ConfirmingRemovals;
    }
    public sealed class DeletedContentProgress { public bool Complete; }
    public sealed class MoveHit {public int Index;public string StoreId,EntryId;}
    public sealed class FolderState
    {
        public long? WatermarkUtc, LastFullReconcileUtc;
        public long? PolicyEpoch;
        public int BodyStripperVersion;
        public bool ReverseReconciled;
    }
    public sealed class StoreCount { public string StoreId; public long Count; public long? EarliestUtc; }
    internal sealed class MailSource
    {
        public string Id, Name, Cache;
        public bool Pst;
        public long? Indexed;
    }

    internal sealed partial class OutlookIndex : IDisposable
    {
        private readonly Outlook.NameSpace session;
        private readonly IMailSearchClient client;
        private readonly string settings;
        private readonly Dispatcher uiDispatcher = Dispatcher.CurrentDispatcher;
        private readonly string diagnosticDirectory;
        private readonly HashSet<string> selected = new HashSet<string>(StringComparer.Ordinal);
        private List<MailSource> mounted = new List<MailSource>();
        private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval=60000 };
        private readonly SyncResourceGovernor resourceGovernor;
        private readonly Outlook.Stores stores;
        private CancellationTokenSource scan;
        private Task activeRun = Task.CompletedTask;
        private Task sourceCounts = Task.CompletedTask;
        private CancellationTokenSource countRefresh;
        internal Task RunCompletion => Task.WhenAll(activeRun, sourceCounts);
        private bool disposed, maintaining, syncHasStarted, deletedContentScrubComplete;
        private int accessDenied;
        private readonly List<(PaneArgs Args, bool Full)> inventories = new List<(PaneArgs, bool)>();
        private readonly SyncWatermarks watermarks = new SyncWatermarks();
        private readonly Dictionary<(string Store,string Folder),Watch> watches = new Dictionary<(string,string),Watch>();
        private readonly HashSet<(string Store,string Folder)> dirtyFolders = new HashSet<(string,string)>();
        private readonly HashSet<(string Store,string Folder)> consumedDirtyFolders = new HashSet<(string,string)>();
        private const int MaxWatchedEntriesPerFolder = 256;
        private readonly Dictionary<(string Store,string Folder),(HashSet<string> Entries,long Revision)> watchedEntries =
            new Dictionary<(string Store,string Folder),(HashSet<string>,long)>();
        private long syncPollDue;
        private readonly HashSet<(string Store,string Folder)> unresolvedReconcileScans = new HashSet<(string,string)>();
        private long watchRevision;
        private long policyEpoch;
        private string observedPolicy;
        private FileSystemWatcher labelPolicyWatcher;
        private System.Threading.Timer labelPolicyTimer;
        private readonly object policyReadGate = new object();
        private readonly HashSet<object> policySurfaces = new HashSet<object>();
        private int policySurfaceCount;
        private long lastPolicyPoll;
        private int policyPollActive, policyWatcherFailed;
        private MailLabelPolicySnapshot policySnapshot;
        private Task<bool> policyRead;
        private long policyFileGeneration, verifiedPolicyGeneration = -1;
        private int policyNotificationPending;
        internal event Action ProtectionPolicyChanged;
        internal const string PolicyUnavailableMessage = "保護原則無法確認，搜尋與索引已暫停。";

        private void StartLabelPolicyMonitoring()
        {
            string path = MailLabelPolicySnapshot.DefaultPath;
            labelPolicyTimer = new System.Threading.Timer(PollLabelPolicy, null, 2000, 2000);
            try
            {
                labelPolicyWatcher = new FileSystemWatcher(Path.GetDirectoryName(path), Path.GetFileName(path))
                {
                    NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.Size |
                        NotifyFilters.CreationTime | NotifyFilters.Security
                };
                labelPolicyWatcher.Changed += LabelPolicyFileChanged;
                labelPolicyWatcher.Created += LabelPolicyFileChanged;
                labelPolicyWatcher.Deleted += LabelPolicyFileChanged;
                labelPolicyWatcher.Renamed += LabelPolicyFileChanged;
                labelPolicyWatcher.Error += LabelPolicyWatcherError;
                labelPolicyWatcher.EnableRaisingEvents = true;
            }
            catch (Exception failure) when (failure is IOException || failure is UnauthorizedAccessException ||
                failure is ArgumentException)
            {
                labelPolicyWatcher?.Dispose();
                labelPolicyWatcher = null; // The bounded polling path covers unavailable watchers.
            }
            _ = RefreshProtectionPolicyAsync();
        }

        private void LabelPolicyFileChanged(object sender, FileSystemEventArgs e) => InvalidatePolicyRead();
        private void LabelPolicyWatcherError(object sender, ErrorEventArgs e)
        {
            Volatile.Write(ref policyWatcherFailed, 1);
            InvalidatePolicyRead();
        }

        internal void SetPolicyExposure(object owner, bool exposed)
        {
            uiDispatcher.VerifyAccess();
            if (exposed) policySurfaces.Add(owner);
            else policySurfaces.Remove(owner);
            Volatile.Write(ref policySurfaceCount, policySurfaces.Count);
        }

        private async void PollLabelPolicy(object state)
        {
            if (Interlocked.Exchange(ref policyPollActive, 1) != 0) return;
            try
            {
                if (Stopped || Synthetic) return;
                long now = Stopwatch.GetTimestamp();
                if (Volatile.Read(ref policySurfaceCount) == 0 && labelPolicyWatcher != null &&
                    Volatile.Read(ref policyWatcherFailed) == 0 &&
                    now - Interlocked.Read(ref lastPolicyPoll) < Stopwatch.Frequency * 30) return;
                Interlocked.Exchange(ref lastPolicyPoll, now);
                await ReadProtectionPolicyAsync().ConfigureAwait(false);
            }
            catch (OperationCanceledException) { }
            catch (Exception error) { if (!Stopped) OnUi(() => Failure(error)); }
            finally { Volatile.Write(ref policyPollActive, 0); }
        }

        private void InvalidatePolicyRead()
        {
            Interlocked.Increment(ref policyFileGeneration);
            if (Interlocked.Exchange(ref policyNotificationPending,1) != 0) return;
            OnUi(() =>
            {
                Interlocked.Exchange(ref policyNotificationPending,0);
                if (Stopped) return;
                InvalidateProtectionPolicy();
                CancelScan();
                ArmSyncPoll(3000);
                _ = RefreshProtectionPolicyAsync();
            });
        }

        internal bool ProtectionPolicyStillCurrent() => !Stopped && (Synthetic ||
            (policySnapshot?.IsValid == true && verifiedPolicyGeneration == Volatile.Read(ref policyFileGeneration)));

        internal Task<bool> RefreshProtectionPolicyAsync()
        {
            uiDispatcher.VerifyAccess();
            if (Stopped || Synthetic) return Task.FromResult(!Stopped);
            return ReadProtectionPolicyAsync();
        }

        private Task<bool> ReadProtectionPolicyAsync()
        {
            lock (policyReadGate)
            {
                if (policyRead?.IsCompleted == false) return policyRead;
                return policyRead = LoadProtectionPolicyAsync(Volatile.Read(ref policyFileGeneration));
            }
        }

        private async Task<bool> LoadProtectionPolicyAsync(long version)
        {
            var previous = Volatile.Read(ref policySnapshot);
            var snapshot = await Task.Run(() => MailLabelPolicySnapshot.Load(MailLabelPolicySnapshot.DefaultPath, previous)).ConfigureAwait(false);
            if (uiDispatcher.HasShutdownStarted) return false;
            if (Stopped || version != Volatile.Read(ref policyFileGeneration)) return false;
            if (ReferenceEquals(snapshot, previous) && version == Interlocked.Read(ref verifiedPolicyGeneration))
                return snapshot.IsValid;
            try
            {
                return await uiDispatcher.InvokeAsync(() =>
                {
                    if (Stopped || version != Volatile.Read(ref policyFileGeneration)) return false;
                    bool changed = observedPolicy != null && observedPolicy != snapshot.Fingerprint;
                    bool resumed = !ProtectionPolicyStillCurrent() && snapshot.IsValid && observedPolicy != null;
                    observedPolicy = snapshot.Fingerprint;
                    policySnapshot = snapshot;
                    verifiedPolicyGeneration = version;
                    if (changed)
                    {
                        InvalidateProtectionPolicy();
                        CancelScan();
                        ArmSyncPoll(3000);
                    }
                    if (resumed || (changed && snapshot.IsValid)) PublishChanged();
                    return ProtectionPolicyStillCurrent();
                },DispatcherPriority.Background).Task.ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (uiDispatcher.HasShutdownStarted) { return false; }
        }

        private void InvalidateProtectionPolicy()
        {
            RevocationEpoch++;
            Publish(ProtectionPolicyChanged, notify => notify(), "Pane.ProtectionPolicyChanged");
            PublishStatus("保護原則已變更，正在重新確認索引。");
        }

        private sealed class Watch : IDisposable
        {
            private readonly Outlook.Items items;
            private readonly Outlook.ItemsEvents_ItemAddEventHandler add;
            private readonly Outlook.ItemsEvents_ItemChangeEventHandler change;
            private readonly Outlook.ItemsEvents_ItemRemoveEventHandler remove;
            internal Watch(Outlook.Items items, Action<WatchedFolderChange,object> changed)
            {
                this.items = items;
                add = item => changed(WatchedFolderChange.Add,item);
                change = item => changed(WatchedFolderChange.Change,item);
                remove = () => changed(WatchedFolderChange.Remove,null);
                items.ItemAdd+=add;items.ItemChange+=change;items.ItemRemove+=remove;
            }
            public void Dispose()
            {
                try
                {
                    try { items.ItemAdd -= add; }
                    finally
                    {
                        try { items.ItemChange -= change; }
                        finally { items.ItemRemove -= remove; }
                    }
                }
                finally { Release(items); }
            }
        }
        private void ClearWatches()
        {
            foreach(var watch in watches.Values) watch.Dispose();
            watches.Clear();
            dirtyFolders.Clear();
            consumedDirtyFolders.Clear();
            watchedEntries.Clear();
            removalRecheck.Clear();
            if (folderRecheckTrace != null) folderRecheckTrace.WatchClear++;
            invalidRemovalRetryAfter.Clear();
            mixedRemovalOffsets.Clear();
            watermarks.Clear();
            resourceGovernor.CompletePass(false);
        }
        private void WatchFolder(string store,string id,Outlook.MAPIFolder folder)
        {
            var key=(store,id);
            if(watches.ContainsKey(key) || watches.Count>=32) return;
            watches.Add(key,new Watch(Read("Folder.Items",()=>folder.Items),
                (change,item) => CaptureWatchedEntry(key,change,item)));
        }

        private void CaptureWatchedEntry((string Store,string Folder) key, WatchedFolderChange change, object item)
        {
            if (!uiDispatcher.CheckAccess())
            {
                OnUi(() => OnWatchedFolderChanged(key,change));
                return;
            }
            if (Stopped || !selected.Contains(key.Store) || !watches.ContainsKey(key)) return;
            if (change == WatchedFolderChange.Remove) { OnWatchedFolderChanged(key,change); return; }
            if (item != null && !(item is Outlook.MailItem)) return;
            try
            {
                string entry = item is Outlook.MailItem mail ? Read("MailItem.EntryID.Watch", () => mail.EntryID) : null;
                if (!QueueWatchedEntry(key, entry)) { OnWatchedFolderChanged(key,change); return; }
                if (invalidRemovalRetryAfter.Remove((key.Store,key.Folder,entry))) removalRecheck.Remove(key);
                RecordWatchEvent(key,change);
            }
            catch (COMException error) when (!Denied(error.HResult)) { OnWatchedFolderChanged(key,change); }
            catch (Exception error) { Failure(error); }
        }

        private bool QueueWatchedEntry((string Store,string Folder) key, string entry)
        {
            if (string.IsNullOrEmpty(entry)) return false;
            watchedEntries.TryGetValue(key,out var queued);
            var entries = queued.Entries ?? new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!entries.Contains(entry) && entries.Count >= MaxWatchedEntriesPerFolder) return false;
            entries.Add(entry);
            watchedEntries[key] = (entries,queued.Revision+1);
            return true;
        }

        private void OnWatchedFolderChanged((string Store, string Folder) key, WatchedFolderChange change)
        {
            if (Stopped || !selected.Contains(key.Store) || !watches.ContainsKey(key)) return;
            dirtyFolders.Add(key);
            removalRecheck.Remove(key);
            InvalidateFolderRemovalRetries(key);
            RecordWatchEvent(key,change);
        }

        private void RecordWatchEvent((string Store,string Folder) key, WatchedFolderChange change)
        {
            watchRevision++;
            CountFolderEvent(key,change);
            resourceGovernor.CompletePass(false);
            if (activeRun.IsCompleted && (!timer.Enabled || syncPollDue - Stopwatch.GetTimestamp() > 3 * Stopwatch.Frequency))
                ArmSyncPoll(3000);
        }
        internal Task Maintain(bool rebuild) => InUiContext(async () =>
        {
            if(Probing || Synthetic || Stopped || maintaining) return;
            var ids=Active;
            maintaining=true;
            timer.Stop();
            invalidRemovalRetryAfter.Clear();
            watermarks.Clear();
            resourceGovernor.CompletePass(false);
            try
            {
                CancelScan();
                await activeRun;
                foreach(var id in ids)
                {
                    if(Stopped)return;
                    if (!await MaintainStore(id, rebuild)) return;
                }
                if(Stopped)return;
                PublishChanged();PublishStatus("已清除所選來源索引");
            }
            catch(OperationCanceledException) when(Stopped) { }
            finally
            {
                maintaining=false;
                FinishProgress();
                ArmSyncPoll(60000);
            }
            if(rebuild) { rebuilding = true; Start(); }
        });
        internal long RevocationEpoch { get; private set; }
        internal event Action<string,HashSet<string>> Revoked;
        internal event Action<string,HashSet<string>,bool> LocationStatusChanged;

        internal void PublishLocationStatus(string store,IEnumerable<string> entries,bool pending)
        {
            var ids = new HashSet<string>(entries,StringComparer.Ordinal);
            if (ids.Count == 0) return;
            OnUi(() => Publish(LocationStatusChanged, sink => sink(store,ids,pending), "Pane.LocationStatusChanged"));
        }
        internal void Revoke(string store, IEnumerable<string> entries)
        {
            var keys = entries == null ? null : new HashSet<string>(entries,StringComparer.Ordinal);
            if (keys?.Count == 0) return;
            OnUi(()=>{
                RevocationEpoch++;
                Publish(Revoked, listener=>listener(store,keys), "Pane.Revoke");
            });
        }
        public event Action Changed;
        public event Action CountsChanged;
        public event Action<string> Status;
        internal IEnumerable<MailSource> Sources => mounted;
        internal string[] Active => mounted.Where(s=>selected.Contains(s.Id)).Select(s=>s.Id).ToArray();
        internal bool Synthetic {get;}
        internal OutlookIndex(IMailSearchClient client) : this(client, null) { }

        internal OutlookIndex(IMailSearchClient client, string diagnosticDirectory)
        {
            this.client=client; this.diagnosticDirectory=diagnosticDirectory; Synthetic=true;
            resourceGovernor = new SyncResourceGovernor(null, null, null);
            mounted.Add(new MailSource {Id="bench",Name="50,000 封合成驗收"});
            selected.Add("bench");
        }
        internal bool Probing {get;private set;}
        internal bool Stopped => disposed || Volatile.Read(ref accessDenied) != 0;
        internal Task PauseForProbe() => InUiContext(async () =>
        {
            if(Stopped)return;
            Probing=true;timer.Stop();CancelScan();PublishChanged();
            await activeRun;
        });
        internal void ResumeAfterProbe()
        {
            OnUi(() =>
            {
                Probing=false;
                if (Stopped) return;
                PublishChanged();
                if (!TryStartSync(true)) ArmSyncPoll(60000);
            });
        }

        internal OutlookIndex(Outlook.NameSpace session, IMailSearchClient client,string profile,Func<bool> isOutlookForeground)
        {
            this.session=session;
            this.client=client;
            resourceGovernor = new SyncResourceGovernor(isOutlookForeground, SyncResourceGovernor.UnderMemoryOrPowerPressure, null);
            settings=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookLocalSearch","Profiles",profile,"sources.json");
            if (File.Exists(settings))
                using (var file=File.OpenRead(settings))
                    selected.UnionWith((string[])new DataContractJsonSerializer(typeof(string[])).ReadObject(file));
            LoadPendingStoreClears();
            stores=Read("NameSpace.Stores",()=>session.Stores);
            stores.StoreAdd+=StoreAdded;
            stores.BeforeStoreRemove+=StoreRemoving;
            timer.Tick+=Tick;
            Refresh();
            StartLabelPolicyMonitoring();
            ArmSyncPoll(60000);
        }
        private void StoreAdded(Outlook.Store store) => OnUi(GuardRefresh);
        private void StoreRemoving(Outlook.Store store,ref bool cancel)
        {
            if(!uiDispatcher.CheckAccess())
            {
                // A borrowed COM argument must never outlive its event callback.
                OnUi(()=>{
                    if(Stopped)return;
                    CancelScan();
                    foreach(var source in mounted)Revoke(source.Id,null);
                    GuardRefresh();
                });
                return;
            }
            if(Stopped)return;
            try
            {
                var id=Read("Store.StoreID",()=>store.StoreID);
                ClearWatches();
                excludedFolderIds.Remove(id);
                mounted.RemoveAll(s=>s.Id==id);Revoke(id,null);
                CancelScan();
                PublishChanged();
                if (activeRun.IsCompleted) ArmSyncPoll(3000);
            }
            catch(Exception ex) { Failure(ex); }
        }
        private void GuardRefresh() { if(!Stopped) try { Refresh(); } catch(Exception ex) { Failure(ex); } }
        private void ArmSyncPoll(int milliseconds)
        {
            if (Synthetic || Stopped || Probing || maintaining || uiDispatcher.HasShutdownStarted) return;
            timer.Stop();
            timer.Interval = milliseconds;
            syncPollDue = Stopwatch.GetTimestamp() + milliseconds * Stopwatch.Frequency / 1000;
            timer.Start();
        }

        private void Tick(object sender,EventArgs args) => OnUi(()=>{
            timer.Stop();
            if (Stopped || Probing || maintaining || !activeRun.IsCompleted) return;
            GuardRefresh();
            // Keep discovering sources even when the user currently has none selected.
            if (!TryStartSync(true)) ArmSyncPoll(60000);
        });
        private void Refresh()
        {
            uiDispatcher.VerifyAccess();
            var next=new List<MailSource>();
            int count=Read("Stores.Count",()=>stores.Count);
            for(int i=1;i<=count;i++)
            {
                Outlook.Store store=Read("Stores.Item",()=>stores[i]);
                try
                {
                    var kind=Read("Store.ExchangeStoreType",()=>store.ExchangeStoreType);
                    bool pst=kind==Outlook.OlExchangeStoreType.olNotExchange &&
                        string.Equals(Path.GetExtension(Read("Store.FilePath",()=>store.FilePath)),".pst",StringComparison.OrdinalIgnoreCase);
                    if(!pst && kind!=Outlook.OlExchangeStoreType.olPrimaryExchangeMailbox) continue;
                    next.Add(new MailSource {Id=Read("Store.StoreID",()=>store.StoreID),Name=Read("Store.DisplayName",()=>store.DisplayName),Pst=pst,Cache=pst?"已掛載":(Read("Store.IsCachedExchange",()=>store.IsCachedExchange)?"Exchange 快取期間未知":"Exchange 線上")});
                }
                finally { Release(store); }
            }
            if (!next.Select(s=>s.Id).SequenceEqual(mounted.Select(s=>s.Id)))
            {
                var removed=mounted.Select(s=>s.Id).Except(next.Select(s=>s.Id)).ToArray();
                mounted=next;
                foreach(var id in removed){excludedFolderIds.Remove(id);Revoke(id,null);}
                ClearWatches();
                CancelScan();
                PublishChanged();
                if (activeRun.IsCompleted) ArmSyncPoll(3000);
            }
        }
        internal void Select(string id,bool enabled)
        {
            uiDispatcher.VerifyAccess();
            if(Stopped)return;
            var next=new HashSet<string>(selected,StringComparer.Ordinal);
            if(enabled) next.Add(id); else next.Remove(id);
            Directory.CreateDirectory(Path.GetDirectoryName(settings));
            string temp=settings+"."+Guid.NewGuid().ToString("N")+".tmp";
            try
            {
                using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                { new DataContractJsonSerializer(typeof(string[])).WriteObject(stream,next.ToArray()); stream.Flush(true); }
                if(File.Exists(settings)) File.Replace(temp,settings,null); else File.Move(temp,settings);
            }
            finally { if(File.Exists(temp)) File.Delete(temp); }
            selected.Clear(); selected.UnionWith(next);if(!enabled)Revoke(id,null);
            ClearWatches();CancelScan(); PublishChanged();
            if (!TryStartSync(true) && activeRun.IsCompleted) ArmSyncPoll(60000);
        }
        internal void Failure(Exception error)
        {
            bool denied = WorkerStartupRecord.IsAccessDenied(error);
            if (denied && Interlocked.Exchange(ref accessDenied, 1) != 0) return;
            int threadId = Thread.CurrentThread.ManagedThreadId;
            OnUi(() =>
            {
                FinishProgress();
                PaneTiming.RecordSyncError(error, denied, "OutlookIndex", threadId, diagnosticDirectory);
                if (denied)
                {
                    timer.Stop();
                    try { scan?.Cancel(); }
                    finally
                    {
                        PaneTiming.RecordDenial(error, diagnosticDirectory);
                        PublishChanged();
                        PublishStatus("存取遭拒，作業已停止。 " + PaneTiming.OperationName(error) + " " + error.HResult.ToString("X8"));
                    }
                }
                else if (!Stopped) PublishStatus("作業已停止。 " + error.HResult.ToString("X8"));
            });
        }

        private void OnUi(Action action)
        {
            void Run()
            {
                if (disposed) return;
                try { action(); }
                catch (Exception error)
                {
                    if (Denied(error.HResult)) Failure(error);
                    else PaneTiming.RecordSyncError(error, false, "OutlookIndex.Dispatcher", Thread.CurrentThread.ManagedThreadId, diagnosticDirectory);
                }
            }
            if (uiDispatcher.CheckAccess()) Run();
            else if (!uiDispatcher.HasShutdownStarted)
            {
                try { uiDispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(Run)); }
                catch (InvalidOperationException) when (uiDispatcher.HasShutdownStarted) { }
            }
        }

        private Task InUiContext(Func<Task> run)
        {
            if (!uiDispatcher.CheckAccess())
                return uiDispatcher.InvokeAsync(() => InUiContext(run)).Task.Unwrap();

            // Outlook invokes some COM and WinForms callbacks without a synchronization context.
            // Scope this context to our async operation, leaving Office's event thread unchanged.
            var previous = SynchronizationContext.Current;
            try
            {
                SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(uiDispatcher, DispatcherPriority.Background));
                return run();
            }
            finally { SynchronizationContext.SetSynchronizationContext(previous); }
        }

        private void Publish<T>(T handlers, Action<T> invoke, string operation) where T : Delegate
        {
            uiDispatcher.VerifyAccess();
            if (disposed || handlers == null) return;
            foreach (T listener in handlers.GetInvocationList())
            {
                try { invoke(listener); }
                catch (Exception error)
                {
                    if (Denied(error.HResult)) Failure(error);
                    else PaneTiming.RecordSyncError(error, false, operation, Thread.CurrentThread.ManagedThreadId, diagnosticDirectory);
                }
            }
        }

        private void PublishChanged() => Publish(Changed, listener => listener(), "Pane.SourcesChanged");
        private void PublishStatus(string text)
        {
            CurrentStatus = text;
            Publish(Status, listener => listener(text), "Pane.ShowStatus");
        }

        internal void Start() => OnUi(() =>
        {
            invalidRemovalRetryAfter.Clear();
            removalRecheck.Clear();
            TryStartSync(true);
        });
        internal void StartOnOpen() => OnUi(() =>
        {
            if (!syncHasStarted) TryStartSync(true);
        });

        private bool TryStartSync(bool recoverPipe)
        {
            if (Probing || maintaining || Synthetic || Stopped || uiDispatcher.HasShutdownStarted || !activeRun.IsCompleted || Active.Length == 0) return false;
            timer.Stop();
            syncHasStarted = true;
            var current = new CancellationTokenSource();
            scan = current;
            activeRun = uiDispatcher.InvokeAsync(() => InUiContext(() => RunLoopAsync(current,recoverPipe)),
                DispatcherPriority.Background).Task.Unwrap();
            _ = activeRun.ContinueWith(task => Failure(task.Exception.GetBaseException()), CancellationToken.None,
                TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
            return true;
        }

        private async Task RunLoopAsync(CancellationTokenSource current,bool recoverPipe)
        {
            bool restart=false, settled=false;
            var reconcileIssues = ReconcileIssues.Other;
            int deferredFolders = 0;
            long startRevision = resourceGovernor.SyncRevision;
            long startWatchRevision = watchRevision;
            BeginSyncCadencePass();
            consumedDirtyFolders.Clear();
            unresolvedReconcileScans.Clear();
            try
            {
                EnsureScan(current.Token);
                PaneTiming.ResetSyncSlice();
                if (PaneTiming.SyncSliceTimingEnabled(diagnosticDirectory)) foregroundSlices = new SyncSliceHistogram();
                PaneTiming.BeginSyncStaSampling(foregroundSlices != null);
                if (Active.Any(StoreClearPending)) BeginProgress(SyncPhase.Clearing, StoreClearPendingMessage);
                await ResolvePendingStoreClears(current.Token);
                EnsureScan(current.Token);
                foreach (var relocation in folderRelocations.Values.Where(job => SearchableStores.Contains(job.Previous.StoreId)).ToArray())
                    await RunFolderRelocation(relocation, current.Token);
                inventories.Clear();
                if (!await RefreshProtectionPolicyAsync()) { PublishStatus(PolicyUnavailableMessage); return; }
                EnsureScan(current.Token);
                var extractor= Synthetic ? new MailExtractor() : new MailExtractor(policySnapshot);
                var policy = await ReadLabelPolicy(extractor, current.Token);
                if (!policy.CanIndex || extractor.PolicyFingerprint != policy.Fingerprint)
                {
                    PublishStatus(PolicyUnavailableMessage);
                    return;
                }
                if (policyEpoch != 0 && policyEpoch != policy.Epoch) InvalidateProtectionPolicy();
                policyEpoch = policy.Epoch;
                foreach(string sourceId in SearchableStores)
                    await extractor.ReadDecisions(sourceId,client,current.Token);
                long rescanVersion = folderRescanVersion;
                var planned = new List<PlannedFolder>();
                BeginProgress(SyncPhase.Discovering, "正在盤點資料夾…", defer: !rebuilding);
                bool discovered = true;
                foreach(var source in mounted.Where(s=>selected.Contains(s.Id) && !StoreClearPending(s.Id)).OrderBy(s=>s.Pst).ToArray())
                    if (!await DiscoverStoreFolders(source,planned,current.Token)) discovered=false;
                if (discovered) RetainDiscoveredFolders(planned);
                bool scanned = await ScanPlannedFolders(planned,extractor,current.Token) && discovered;
                (reconcileIssues, deferredFolders) = await ReconcileInventories(extractor,current.Token,scanned);
                if (!deletedContentScrubComplete)
                {
                    EnsureScan(current.Token);
                    var cleanup = await Rpc<DeletedContentProgress>("ScrubDeletedContent",new PaneArgs(),current.Token);
                    EnsureScan(current.Token);
                    deletedContentScrubComplete = cleanup.Complete;
                }
                if (scanned && rescanVersion == folderRescanVersion)
                    folderRescans.RemoveAll(target => SearchableStores.Contains(target.StoreId));
                EnsureScan(current.Token);
                string completeStatus = Active.Any(StoreClearPending) ? StoreClearPendingMessage :
                    reconcileIssues == ReconcileIssues.None ? "同步完成，可搜尋" : "本輪結束，部分資料夾待下輪對帳。";
                PublishStatus(completeStatus);
                if (!Active.Any(StoreClearPending) && sourceCounts.IsCompleted)
                {
                    countRefresh = new CancellationTokenSource();
                    sourceCounts = RefreshSourceCounts(SearchableStores.ToArray(), policyEpoch, completeStatus, countRefresh);
                }
                settled = !current.IsCancellationRequested && !Stopped &&
                    !Active.Any(StoreClearPending) && folderRelocations.Count == 0;
            }
            catch(OperationCanceledException) when(current.IsCancellationRequested || Stopped) { restart=true; }
            catch(PipeRpcException error) when(error.Message == "label_policy_changed" ||
                error.Message == "label_policy_unavailable")
            {
                await RefreshProtectionPolicyAsync();
                PublishStatus(PolicyUnavailableMessage);
            }
            catch (Exception error) when (recoverPipe && !Stopped && !current.IsCancellationRequested &&
                WorkerTransport.RetryableSyncFault(error) && PaneTiming.OperationName(error).StartsWith("Pipe.",StringComparison.Ordinal))
            {
                PaneTiming.RecordSyncError(error,false,"Pipe",Thread.CurrentThread.ManagedThreadId,diagnosticDirectory);
                FinishProgress();
                PublishStatus("連線暫時中斷，正在重新核對同步進度…");
                restart = true;
                recoverPipe = false;
                try { await Task.Delay(250,current.Token); }
                catch (OperationCanceledException) when (current.IsCancellationRequested) { }
            }
            catch(Exception ex) { Failure(ex); }
            finally
            {
                long watchEvents = watchRevision - startWatchRevision;
                long contentChanges = resourceGovernor.SyncRevision - startRevision;
                bool pendingWatchEvent = watchedEntries.Count != 0 || (watchEvents != 0 && dirtyFolders.Count != 0);
                bool passComplete = settled && reconcileIssues == ReconcileIssues.None;
                if (!passComplete) dirtyFolders.UnionWith(consumedDirtyFolders);
                consumedDirtyFolders.Clear();
                watermarks.CompletePass(passComplete);
                unresolvedReconcileScans.Clear();
                long now = Stopwatch.GetTimestamp();
                int readyDirty = dirtyFolders.Count(key => !RemovalRecheckWaiting(key,now));
                resourceGovernor.CompletePass(CanBackOffSync(settled, reconcileIssues, readyDirty,
                    contentChanges, watchEvents));
                int nextPoll = restart ? 0 : pendingWatchEvent ? 3000 : resourceGovernor.NextPollMilliseconds;
                var outcome = restart ? SyncCadenceOutcome.Retry : passComplete ? SyncCadenceOutcome.Complete :
                    !settled || (reconcileIssues & ReconcileIssues.Other) != 0 ? SyncCadenceOutcome.Incomplete :
                    (reconcileIssues & ReconcileIssues.DeferredRemovalConfirmation) != 0 ? SyncCadenceOutcome.DeferredRemovalConfirmation :
                    (reconcileIssues & ReconcileIssues.DeferredRetainedEntry) != 0 ? SyncCadenceOutcome.DeferredRetainedRemovals :
                    reconcileIssues == ReconcileIssues.DeferredInvalidEntry ? SyncCadenceOutcome.DeferredInvalidEntry :
                    SyncCadenceOutcome.Incomplete;
                RecordSyncCadence(outcome, nextPoll, contentChanges, watchEvents, deferredFolders, dirtyFolders.Count);
                RecordFolderRechecks(outcome,contentChanges);
                double maxCallMs = PaneTiming.EndSyncStaSampling();
                if (foregroundSlices?.Count > 0) PaneTiming.RecordSyncSliceSummary(foregroundSlices, maxCallMs, diagnosticDirectory);
                foregroundSlices = null;
                FinishProgress();
                scan = null;
                current.Dispose();
                if (!restart) rebuilding = false;
                if (!restart) ArmSyncPoll(nextPoll);
            }
            if (restart && !Stopped) _ = uiDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                if (!TryStartSync(recoverPipe)) ArmSyncPoll(60000);
            }));
        }

        private async Task<LabelPolicyState> ReadLabelPolicy(MailExtractor extractor,CancellationToken token)
        {
            if (Synthetic) return new LabelPolicyState { Fingerprint = extractor.PolicyFingerprint };
            return await Rpc<EmptyArgs,LabelPolicyState>("GetLabelPolicyState",new EmptyArgs(),token);
        }

        private static bool CanBackOffSync(bool settled, ReconcileIssues issues, int dirtyCount,
            long contentChanges, long watchEvents)
        {
            if (!settled || contentChanges != 0 || watchEvents != 0) return false;
            // Retained candidates keep their folders pending. A stale snapshot or a
            // failed scan must still use the normal retry interval.
            return issues == ReconcileIssues.None ? dirtyCount == 0 : (issues & ~DeferredReconcileIssues) == 0;
        }

        private void RetainDiscoveredFolders(List<PlannedFolder> planned)
        {
            var current = new HashSet<(string Store,string Folder)>(
                planned.Select(folder => (folder.Args.StoreId,folder.Args.FolderEntryId)));
            foreach (var key in watches.Keys.Where(key => !current.Contains(key)).ToArray())
            {
                var watch = watches[key];
                watches.Remove(key);
                watch.Dispose();
            }
            dirtyFolders.IntersectWith(current);
            foreach (var key in watchedEntries.Keys.Where(key => !current.Contains(key)).ToArray()) watchedEntries.Remove(key);
            foreach (var key in removalRecheck.Keys.Where(key => !current.Contains(key)).ToArray()) removalRecheck.Remove(key);
            watermarks.RetainFolders(current);
        }

        private void EnsureScan(CancellationToken token)
        {
            uiDispatcher.VerifyAccess();
            token.ThrowIfCancellationRequested();
            if (Stopped) throw new OperationCanceledException(token);
        }

        private Task<T> Rpc<T>(string method,PaneArgs args,CancellationToken token) =>
            Rpc<PaneArgs,T>(method,args,token);

        private async Task<T> Rpc<TArgs,T>(string method, TArgs args, CancellationToken token)
        {
            EnsureScan(token);
            T response;
            try { response = await client.CallAsync<TArgs,T>(method, args, token); }
            catch (Exception error)
            {
                if (!error.Data.Contains("OlsOutlookOperation")) error.Data["OlsOutlookOperation"] = "Pipe." + method;
                throw;
            }
            uiDispatcher.VerifyAccess();
            return response;
        }

        private async Task YieldIfNeeded(Stopwatch slice, CancellationToken token)
        {
            EnsureScan(token);
            double elapsed = slice.Elapsed.TotalMilliseconds;
            int budget = resourceGovernor.Current(true).SliceMilliseconds;
            if (elapsed < budget) return;
            resourceGovernor.ObserveSlice(elapsed, budget);
            RecordSyncSlice(elapsed);
            await uiDispatcher.InvokeAsync(() => EnsureScan(token), DispatcherPriority.Background, token);
            EnsureScan(token);
            slice.Restart();
        }
        private async Task<bool> DiscoverStoreFolders(MailSource source,List<PlannedFolder> planned,CancellationToken token)
        {
            EnsureScan(token);
            var slice=Stopwatch.StartNew();
            var store=Read("NameSpace.GetStoreFromID",()=>session.GetStoreFromID(source.Id));
            var skip=new HashSet<string>(); var seen=new HashSet<string>(); var queue=new Queue<string>();
            bool complete = true;
            try
            {
                skip.UnionWith(GetExcludedFolderIds(source.Id,store));
                foreach(Outlook.OlDefaultFolders kind in new[]{Outlook.OlDefaultFolders.olFolderInbox,Outlook.OlDefaultFolders.olFolderSentMail})
                {
                    Outlook.MAPIFolder folder=null;
                    try
                    {
                        folder=Read("Store.GetDefaultFolder",()=>store.GetDefaultFolder(kind));
                        if(folder!=null)
                        {
                            string id=Read("Folder.EntryID",()=>folder.EntryID);
                            queue.Enqueue(id);
                        }
                    }
                    catch(COMException ex) when(ex.ErrorCode==NotFound) { }
                    finally { Release(folder); }
                    await YieldIfNeeded(slice,token);
                }
                var root=Read("Store.GetRootFolder",()=>store.GetRootFolder());
                try {queue.Enqueue(Read("Folder.EntryID",()=>root.EntryID));} finally {Release(root);}
                while(queue.Count!=0)
                {
                    await YieldIfNeeded(slice,token);
                    string id=queue.Dequeue();
                    if(skip.Contains(id) || !seen.Add(id)) continue;
                    Outlook.MAPIFolder folder;
                    try { folder=Read("NameSpace.GetFolderFromID",()=>session.GetFolderFromID(id,source.Id)); }
                    catch (COMException ex) when(ex.ErrorCode==NotFound) { complete=false; continue; }
                    ProgressActivity();
                    try
                    {
                        if(Read("Folder.DefaultItemType",()=>folder.DefaultItemType)==Outlook.OlItemType.olMailItem)
                        {
                            RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                            var args = new PaneArgs {StoreId=source.Id,FolderEntryId=id,FolderPath=Read("Folder.FolderPath",()=>folder.FolderPath)};
                            ProgressActivity(args.FolderPath);
                            var state = await Rpc<FolderState>("GetSyncState",args,token);
                            EnsureScan(token);
                            string path = NormalizeFolderPath(args.FolderPath);
                            var entry = new PlannedFolder { Args=args, State=state,
                                Rescan=policyEpoch != 0 && state.PolicyEpoch != policyEpoch ||
                                    folderRescans.Any(target=>target.StoreId==source.Id && IsWithinFolder(path,target.FolderPath)) };
                            if (entry.FullRead)
                            {
                                if (CurrentProgress.DeferDisplay) BeginProgress(SyncPhase.Discovering, "正在盤點資料夾…");
                                entry.Count = ContentCount(folder);
                            }
                            planned.Add(entry);
                            slice.Restart();
                        }
                        EnsureScan(token);
                        var children=Read("Folder.Folders",()=>folder.Folders);
                        try
                        {
                            int n=Read("Folders.Count",()=>children.Count);
                            for(int i=1;i<=n;i++)
                            {
                                var child=Read("Folders.Item",()=>children[i]);
                                try {queue.Enqueue(Read("Folder.EntryID",()=>child.EntryID));} finally {Release(child);}
                                ProgressActivity();
                                await YieldIfNeeded(slice,token);
                            }
                        }
                        finally {Release(children);}
                    }
                    finally {Release(folder);}
                }
                RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                return complete;
            }
            finally {Release(store);}
        }
        private async Task ScanFolder(PlannedFolder planned,Outlook.MAPIFolder folder,MailExtractor extractor,CancellationToken token)
        {
            EnsureScan(token);
            var args=planned.Args;
            string store=args.StoreId, folderId=args.FolderEntryId;
            bool rescan=planned.Rescan;
            int processed=0;
            PublishStatus("同步中 · "+args.FolderPath);
            var state=planned.State;
            bool refreshBody = state.BodyStripperVersion < EmailBodyStripper.Version;
            if(!state.WatermarkUtc.HasValue)
                await WarmFolder(store,args.FolderPath,folder,extractor,token);
            EnsureScan(token);
            long start=DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            WatchFolder(store,folderId,folder);
            var key = (store,folderId);
            bool waitingRemoval = !rescan && !refreshBody && RemovalRecheckWaiting(key,Stopwatch.GetTimestamp());
            bool dirty = !waitingRemoval && dirtyFolders.Remove(key);
            if (dirty) consumedDirtyFolders.Add(key);
            bool full=rescan || refreshBody || dirty || (!waitingRemoval && (!state.ReverseReconciled ||
                !state.LastFullReconcileUtc.HasValue || start-state.LastFullReconcileUtc.Value>=86400));
            long? watermark = full ? state.WatermarkUtc : watermarks.Effective(args,state.WatermarkUtc);
            bool forceReindex = rescan || refreshBody;
            bool committedChanges = false;
            bool unresolvedEntry = false;
            var batch=new List<MailIndexRecord>(50);
            var time=Stopwatch.StartNew();
            var table=Read("Folder.GetTable",()=>folder.GetTable());
            try
            {
                if (watchedEntries.TryGetValue(key,out var queued))
                {
                    var entries = queued.Entries.ToArray();
                    foreach (string entry in entries)
                    {
                        await YieldIfNeeded(time,token);
                        unresolvedEntry |= !ReadEntry(batch,store,entry,args.FolderPath,extractor,forceReindex,folderId);
                        if (batch.Count >= SyncBatchSize)
                            committedChanges |= await CommitBatch(batch,token,extractor);
                    }
                    committedChanges |= await CommitBatch(batch,token,extractor);
                    // Keep events received while this snapshot was being committed.
                    if (watchedEntries.TryGetValue(key,out var remaining) && remaining.Revision == queued.Revision)
                        watchedEntries.Remove(key);
                }
                bool sorted=true;
                try {Read("Table.Sort",()=>{table.Sort("[LastModificationTime]",true);return true;});}
                catch(COMException ex) when(!Denied(ex.HResult)) {sorted=false;}
                while(true)
                {
                    await YieldIfNeeded(time,token);
                    if(Read("Table.EndOfTable",()=>table.EndOfTable)) break;
                    var row=Read("Table.GetNextRow",()=>table.GetNextRow());
                    try
                    {
                        string entry=Read("Row.EntryID",()=>(string)row["EntryID"]);
                        long modified=new DateTimeOffset(Read("Row.LastModificationTime",()=>(DateTime)row["LastModificationTime"]).ToUniversalTime()).ToUnixTimeSeconds();
                        bool changed=forceReindex || !watermark.HasValue || modified>=watermark.Value-300;
                        if(!changed && sorted) break;
                        if(changed)
                        {
                            unresolvedEntry |= !ReadEntry(batch,store,entry,args.FolderPath,extractor,forceReindex);
                        }
                    }
                    finally {Release(row);}
                    ProgressActivity(args.FolderPath);
                    if(++processed>=SyncBatchSize)
                    {
                        await YieldIfNeeded(time,token);
                        RecordSyncSlice(time.Elapsed.TotalMilliseconds);
                        committedChanges |= await CommitBatch(batch,token,extractor);
                        if (planned.FullRead) CompletedWork(processed,args.FolderPath);
                        processed=0;
                        await YieldBetweenBatches(token);
                        time.Restart();
                    }
                }
                RecordSyncSlice(time.Elapsed.TotalMilliseconds);
                committedChanges |= await CommitBatch(batch,token,extractor);
                if (committedChanges) CountFolderCommit(key);
                if (planned.FullRead && processed>0) CompletedWork(processed,args.FolderPath);
                EnsureScan(token);
                args.WatermarkUtc=start;
                if (refreshBody && !dirtyFolders.Contains(key) &&
                    Read("Folder.FolderPath.RefreshBody",()=>folder.FolderPath)==args.FolderPath)
                    args.BodyStripperVersion=EmailBodyStripper.Version;
                if (!unresolvedEntry && !dirtyFolders.Contains(key))
                {
                    if (policyEpoch != 0 && state.PolicyEpoch != policyEpoch)
                        args.PolicyEpoch = policyEpoch;
                    if (!state.WatermarkUtc.HasValue || forceReindex || committedChanges)
                        await SaveFolderSyncState(args,token);
                    else if (!full)
                        watermarks.DelayPersistence(args,state.WatermarkUtc.Value);
                }
                if (unresolvedEntry) unresolvedReconcileScans.Add(key);
                inventories.Add((args,full || unresolvedEntry));
            }
            finally { Release(table); }
        }
        private async Task SaveFolderSyncState(PaneArgs args,CancellationToken token,
            SyncCadenceCounter counter = SyncCadenceCounter.ScanStateSaves)
        {
            await Rpc<bool>("SaveSyncState",args,token);
            CountCadence(counter);
            EnsureScan(token);
            watermarks.Persisted(args);
        }

        private bool ReadEntry(List<MailIndexRecord> batch,string store,string entry,string path,MailExtractor extractor,
            bool forceReindex=false,string expectedFolder=null)
        {
            object item=null;
            MailIndexRecord record = null;
            try
            {
                try { item=Read("NameSpace.GetItemFromID.Sync",()=>session.GetItemFromID(entry,store)); }
                catch(COMException ex) when(ex.ErrorCode==InvalidReconcileEntryId)
                {
                    CountCadence(SyncCadenceCounter.InvalidScanOpens);
                    return false;
                }
                if(item is Outlook.MailItem mail)
                {
                    if (expectedFolder != null)
                    {
                        if (ReadMovedDestination(mail,new PaneArgs {StoreId=store,FolderEntryId=expectedFolder},out var location) ||
                            location.Store != store || !SameReconcileEntry(store,entry,store,Read("MailItem.EntryID.WatchConfirm",()=>mail.EntryID)))
                            return false;
                    }
                    record=extractor.Extract(mail,store,entry,path);
                    record.LocationVerified=true;
                }
                else if (expectedFolder != null) return false;
            }
            catch(Exception ex) when(!Denied(ex.HResult) && (ex is COMException || ex is UnreadablePropertyException))
            {
                if (expectedFolder != null) return false;
                record=extractor.Unreadable(store,entry,path);
            }
            finally {Release(item);}
            if (record != null)
            {
                record.ForceReindex = forceReindex;
                batch.Add(record);
            }
            return true;
        }
        private async Task WarmFolder(string store,string path,Outlook.MAPIFolder folder,MailExtractor extractor,CancellationToken token)
        {
            EnsureScan(token);
            var slice=Stopwatch.StartNew();
            var table=Read("Folder.GetTable.Warm",()=>folder.GetTable());
            try
            {
                try {Read("Table.Sort.ReceivedTime",()=>{table.Sort("[ReceivedTime]",true);return true;});}
                catch(COMException ex) when(!Denied(ex.HResult)) { /* Provider supports an unsorted first batch. */ }
                var batch=new List<MailIndexRecord>(50);
                int processed=0;
                for(int n=0;n<500;n++)
                {
                    await YieldIfNeeded(slice,token);
                    if(Read("Table.EndOfTable.Warm",()=>table.EndOfTable)) break;
                    var row=Read("Table.GetNextRow.Warm",()=>table.GetNextRow());
                    try {ReadEntry(batch,store,Read("Row.EntryID.Warm",()=>(string)row["EntryID"]),path,extractor);}
                    finally {Release(row);}
                    ProgressActivity(path);
                    if(++processed>=SyncBatchSize)
                    {
                        await YieldIfNeeded(slice,token);
                        RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                        await CommitBatch(batch,token,extractor);
                        CompletedWork(processed,path);
                        processed=0;
                        await YieldBetweenBatches(token);
                        slice.Restart();
                    }
                }
                RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
                await CommitBatch(batch,token,extractor);
                if (processed>0) CompletedWork(processed,path);
            }
            finally {Release(table);}
        }
        private async Task SendIds(PaneArgs args,List<string> ids,CancellationToken token)
        {
            args.EntryIds=ids.ToArray();
            await Rpc<bool>("AddReconcileEntryIds",args,token);
            args.EntryIds=null; args.Sequence++; ids.Clear();
        }
        private async Task LocateBatchMoves(List<MailIndexRecord> batch,MailExtractor extractor,CancellationToken token,bool readPrevious=false)
        {
            if(batch.Count==0) return;
            var keys=batch.Select(m=>new MailIndexRecord {StoreId=m.StoreId,EntryId=m.EntryId,SearchKey=m.SearchKey??extractor.PendingMove(m)?.SearchKey,InternetMessageId=m.InternetMessageId??extractor.PendingMove(m)?.MessageId}).ToArray();
            var hits=await Rpc<ProbeBatch,MoveHit[]>("LocateMoves",new ProbeBatch {Messages=keys},token);
            var slice=Stopwatch.StartNew();
            foreach(var hit in hits)
            {
                await YieldIfNeeded(slice,token);
                if(!SearchableStores.Contains(hit.StoreId))continue;
                object old=null;
                try {old=Read("NameSpace.GetItemFromID.Move",()=>session.GetItemFromID(hit.EntryId,hit.StoreId));}
                catch(COMException ex) when(ex.ErrorCode==InvalidReconcileEntryId)
                {
                    // An unavailable old ID cannot authorize a move or transfer its manual decision.
                    CountCadence(SyncCadenceCounter.InvalidMoveOpens);
                }
                catch(COMException ex) when(ex.ErrorCode==NotFound)
                {
                    var destination=batch[hit.Index];
                    var previous=extractor.Decision(hit.StoreId,hit.EntryId);
                    if(readPrevious)
                    {
                        var locations=new[]{new MailLocation {StoreId=hit.StoreId,EntryId=hit.EntryId}};
                        var states=await Rpc<ManualRequest,MailIndexStatusInfo[]>("GetMailIndexStatus",new ManualRequest{Locations=locations},token);
                        previous=new ManualDecision {Version=states[0].DecisionVersion,Fingerprint=states[0].ManualAllowFingerprint};
                    }
                    var observed=extractor.PendingMove(destination);
                    if(previous?.Fingerprint!=null && observed?.Fingerprint==previous.Fingerprint)
                    {
                        object candidate=Read("NameSpace.GetItemFromID.VerifyMove",()=>session.GetItemFromID(destination.EntryId,destination.StoreId));
                        try
                        {
                            if(!(candidate is Outlook.MailItem item))continue;
                            var current=CurrentMailFolder(item);
                            if(!EligibleFolder(current) || current.FolderPath!=NormalizeFolderPath(destination.FolderPath))continue;
                            var protection=extractor.EvaluateProtection(item);
                            if(!protection.Eligible || protection.Fingerprint!=observed.Fingerprint)continue;
                            var moved = extractor.ExtractEvaluated(item,destination.StoreId,destination.EntryId,destination.FolderPath,protection,previous.Fingerprint);
                            moved.ForceReindex = destination.ForceReindex;
                            destination=moved;
                            batch[hit.Index]=destination;
                        }
                        finally {Release(candidate);}
                    }
                    if(observed!=null)
                    {
                        destination.SearchKey=observed.SearchKey;
                        destination.InternetMessageId=observed.MessageId;
                    }
                    destination.PreviousStoreId=hit.StoreId;destination.PreviousEntryId=hit.EntryId;
                    destination.PreviousDecisionVersion=previous?.Version??"";
                }
                finally {Release(old);}
            }
            RecordSyncSlice(slice.Elapsed.TotalMilliseconds);
            EnsureScan(token);
        }

        private async Task<bool> CommitBatch(List<MailIndexRecord> batch,CancellationToken token,MailExtractor extractor)
        {
            if (batch.Count == 0) return false;
            await LocateBatchMoves(batch,extractor,token);
            IngestResult result = await WorkerTransport.IngestWithConfirmation(client,batch.ToArray(),Revoke,token,
                error =>
                {
                    if (!Synthetic || diagnosticDirectory != null)
                        PaneTiming.RecordSyncError(error,false,"Pipe.IngestBatch",Thread.CurrentThread.ManagedThreadId,diagnosticDirectory);
                });
            EnsureScan(token);
            bool changed = (result.ChangedCount ?? batch.Count) > 0;
            if (changed) resourceGovernor.NoteSyncActivity();
            foreach(var group in result.DemotedEntries.GroupBy(m=>m.StoreId))Revoke(group.Key,group.Select(m=>m.EntryId));
            if (changed)
            {
                foreach(var group in batch.Where(m=>m.PreviousEntryId!=null).GroupBy(m=>m.PreviousStoreId))
                    Revoke(group.Key,group.Select(m=>m.PreviousEntryId));
                var stale = new HashSet<(string Store,string Entry)>(result.StaleEntries.Select(m=>(m.StoreId,m.EntryId)));
                foreach (var group in batch.Where(m=>m.LocationVerified && m.IndexStatus=="OK" &&
                    !stale.Contains((m.StoreId,m.EntryId))).GroupBy(m=>m.StoreId))
                    PublishLocationStatus(group.Key,group.Select(m=>m.EntryId),false);
            }
            if(result.StaleEntries.Length!=0)throw new InvalidOperationException("sync_decision_changed");
            batch.Clear();
            return changed;
        }
        private async Task RefreshSourceCounts(string[] sourceIds, long epoch, string completeStatus, CancellationTokenSource refresh)
        {
            try
            {
                refresh.CancelAfter(4000);
                var stats = await Rpc<StoreCount[]>("GetStatus", new PaneArgs { StoreIds = sourceIds }, refresh.Token);
                if (disposed || Stopped || refresh.IsCancellationRequested || epoch != policyEpoch ||
                    !sourceIds.SequenceEqual(SearchableStores) || Active.Any(StoreClearPending)) return;
                foreach (var source in mounted)
                    source.Indexed = sourceIds.Contains(source.Id, StringComparer.Ordinal)
                        ? stats.FirstOrDefault(stat => stat.StoreId == source.Id)?.Count ?? 0 : (long?)null;
                Publish(CountsChanged, listener => listener(), "Pane.CountsChanged");
                var dates = stats.Where(s => s.EarliestUtc.HasValue).Select(s => s.EarliestUtc.Value).ToArray();
                if (CurrentStatus == completeStatus)
                    PublishStatus(completeStatus + " " + stats.Sum(s => s.Count) + " 封" +
                        (dates.Length == 0 ? "" : "，最早 " + DateTimeOffset.FromUnixTimeSeconds(dates.Min()).ToLocalTime().ToString("d")));
            }
            catch (OperationCanceledException) when (refresh.IsCancellationRequested) { }
            catch (Exception error)
            {
                if (!disposed && Denied(error.HResult)) Failure(error);
                else if (!disposed)
                    PaneTiming.RecordSyncError(error, false, "Pipe.GetStatus", Thread.CurrentThread.ManagedThreadId, diagnosticDirectory);
            }
            finally
            {
                if (ReferenceEquals(countRefresh, refresh)) countRefresh = null;
                refresh.Dispose();
            }
        }
        public void Dispose()
        {
            uiDispatcher.VerifyAccess();
            if (disposed) return;
            FinishProgress();
            if (progressWatchdog != null) progressWatchdog.Tick -= WatchProgress;
            disposed = true;
            void Cleanup(Action action, string operation)
            {
                try { action(); }
                catch (Exception error)
                {
                    PaneTiming.RecordSyncError(error, Denied(error.HResult), operation, Thread.CurrentThread.ManagedThreadId, diagnosticDirectory);
                }
            }
            Cleanup(() => scan?.Cancel(), "OutlookIndex.CancelScan");
            Cleanup(() => countRefresh?.Cancel(), "OutlookIndex.CancelCount");
            if (labelPolicyTimer != null)
            {
                Cleanup(labelPolicyTimer.Dispose, "OutlookIndex.StopLabelPolicyTimer");
            }
            if (labelPolicyWatcher != null) Cleanup(labelPolicyWatcher.Dispose, "OutlookIndex.DisposeLabelPolicyWatcher");
            foreach (var job in folderRelocations.Values) job.Completed.TrySetResult(false);
            folderRelocations.Clear();
            Cleanup(timer.Dispose, "OutlookIndex.DisposeTimer");
            foreach (var watch in watches.Values) Cleanup(watch.Dispose, "OutlookIndex.DisposeWatch");
            watches.Clear();
            if(Synthetic)return;
            Cleanup(() => stores.StoreAdd -= StoreAdded, "OutlookIndex.DetachStoreAdded");
            Cleanup(() => stores.BeforeStoreRemove -= StoreRemoving, "OutlookIndex.DetachStoreRemoving");
            Cleanup(() => Release(stores), "OutlookIndex.ReleaseStores");
        }
    }
}
