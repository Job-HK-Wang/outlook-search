using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using OLS.Core;
using Outlook = Microsoft.Office.Interop.Outlook;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    internal sealed partial class OutlookIndex
    {
        private readonly SyncProgressEstimator estimator = new SyncProgressEstimator();
        private DispatcherTimer progressWatchdog;
        private long lastPublished;
        private long progressStart;
        private bool rebuilding;
        private SyncProgressSnapshot publishedProgress = SyncProgressSnapshot.Idle;
        internal SyncProgressSnapshot CurrentProgress => estimator.Snapshot();
        internal string CurrentStatus { get; private set; } = "";
        internal bool SyncActiveSince(long ticks) => publishedProgress.IsActive && progressStart <= ticks;
        internal event Action<SyncProgressSnapshot> ProgressChanged;
        internal double RevealDelayMs => Math.Max(0, 1500 -
            (Stopwatch.GetTimestamp() - progressStart) * 1000.0 / Stopwatch.Frequency);

        internal bool ShowSyncPhaseInPane(SyncPhase phase) => rebuilding ||
            (phase != SyncPhase.Discovering && phase != SyncPhase.ReconcilingFolders && phase != SyncPhase.ConfirmingRemovals);

        private void BeginProgress(SyncPhase phase, string label, long? total = null, bool approximate = false,
            bool folders = false, bool defer = false, long previous = 0)
        {
            uiDispatcher.VerifyAccess();
            if (Stopped || scan?.IsCancellationRequested == true) return;
            if (!publishedProgress.IsActive) progressStart = Stopwatch.GetTimestamp();
            estimator.BeginStage(phase, label, total, approximate, folders, defer);
            if (previous > 0) estimator.RecordCompleted(previous);
            if (progressWatchdog == null)
            {
                progressWatchdog = new DispatcherTimer(DispatcherPriority.Background, uiDispatcher)
                { Interval = TimeSpan.FromSeconds(2) };
                progressWatchdog.Tick += WatchProgress;
            }
            progressWatchdog.Start();
            PublishProgress(estimator.Snapshot());
        }

        private void WatchProgress(object sender, EventArgs args)
        {
            if (publishedProgress.IsActive)
                UpdateProgress(estimator.Snapshot().IsStalled != publishedProgress.IsStalled);
        }

        private void ProgressActivity(string folder = null)
        {
            if (!publishedProgress.IsActive || Stopped) return;
            estimator.RecordActivity(folder);
            UpdateProgress(publishedProgress.IsStalled);
        }

        private void CompletedWork(long count, string folder)
        {
            if (!publishedProgress.IsActive || Stopped || scan?.IsCancellationRequested == true) return;
            estimator.RecordCompleted(count, folder);
            var snapshot = estimator.Snapshot();
            UpdateProgress(snapshot.DenominatorInvalidated != publishedProgress.DenominatorInvalidated ||
                publishedProgress.IsStalled);
        }

        private void UpdateProgress(bool force)
        {
            if (force || Stopwatch.GetTimestamp() - lastPublished >= Stopwatch.Frequency / 2)
                PublishProgress(estimator.Snapshot());
        }

        private void PublishProgress(SyncProgressSnapshot snapshot)
        {
            publishedProgress = snapshot;
            lastPublished = Stopwatch.GetTimestamp();
            Publish(ProgressChanged, listener => listener(snapshot), "Pane.ProgressChanged");
        }

        private void FinishProgress()
        {
            progressWatchdog?.Stop();
            if (!publishedProgress.IsActive) return;
            estimator.BeginStage(SyncPhase.Idle, "");
            PublishProgress(SyncProgressSnapshot.Idle);
        }

        private void CancelScan()
        {
            scan?.Cancel();
            FinishProgress();
        }

        private sealed class PlannedFolder
        {
            internal PaneArgs Args;
            internal FolderState State;
            internal bool Rescan;
            internal int? Count;
            internal bool FullRead => Rescan || !State.WatermarkUtc.HasValue || State.BodyStripperVersion < EmailBodyStripper.Version;
        }

        private static int? ContentCount(Outlook.MAPIFolder folder)
        {
            Outlook.PropertyAccessor accessor = null;
            try
            {
                accessor = Read("Folder.PropertyAccessor.Count", () => folder.PropertyAccessor);
                object value = Read("Folder.ContentCount", () => accessor.GetProperty(
                    "http://schemas.microsoft.com/mapi/proptag/0x36020003"));
                int code = value is ErrorWrapper error ? error.ErrorCode : value is int raw ? raw : 0;
                if (Denied(code))
                {
                    var denial = new COMException("Access denied.", code);
                    denial.Data["OlsOutlookOperation"] = "Folder.ContentCount";
                    throw denial;
                }
                return value is int count && count >= 0 ? count : (int?)null;
            }
            catch (Exception ex) when (!Denied(ex.HResult) && !(ex is OperationCanceledException) &&
                !(ex is OutOfMemoryException) && !(ex is AccessViolationException)) { return null; }
            finally { Release(accessor); }
        }

        private async Task<bool> ScanPlannedFolders(List<PlannedFolder> plan, MailExtractor extractor, CancellationToken token)
        {
            var full = plan.Where(folder => folder.FullRead).ToArray();
            bool incremental = full.Length == 0;
            string label = incremental ? "檢查郵件更新" : rebuilding ? "重建索引中" :
                plan.All(folder => !folder.State.WatermarkUtc.HasValue) ? "首次索引中" :
                full.Any(folder => folder.State.WatermarkUtc.HasValue && folder.State.BodyStripperVersion < EmailBodyStripper.Version)
                    ? "重擷取郵件原文" : "同步郵件中";
            long? total = plan.Count;
            if (!incremental)
                total = full.All(folder => folder.Count.HasValue) ? full.Sum(folder => (long)folder.Count.Value +
                    (folder.State.WatermarkUtc.HasValue ? 0 : Math.Min(500, folder.Count.Value))) : (long?)null;
            BeginProgress(SyncPhase.Scanning, label, total, !incremental, incremental, incremental);
            bool complete = true;
            foreach (var entry in plan)
            {
                EnsureScan(token);
                Outlook.MAPIFolder folder;
                try { folder = Read("NameSpace.GetFolderFromID.Scan", () => session.GetFolderFromID(entry.Args.FolderEntryId, entry.Args.StoreId)); }
                catch (COMException ex) when (ex.ErrorCode == NotFound) { complete = false; continue; }
                try
                {
                    if (Read("Folder.FolderPath.Scan", () => folder.FolderPath) != entry.Args.FolderPath)
                    { complete = false; continue; }
                    ProgressActivity(entry.Args.FolderPath);
                    await ScanFolder(entry, folder, extractor, token);
                    EnsureScan(token);
                    if (incremental) CompletedWork(1, entry.Args.FolderPath);
                }
                finally { Release(folder); }
            }
            return complete;
        }
    }
}
