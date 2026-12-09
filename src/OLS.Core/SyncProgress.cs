using System;
using System.Diagnostics;
using System.Globalization;

namespace OLS.Core
{
    public enum SyncPhase
    {
        Idle, Clearing, Discovering, Relocating, Scanning, ReconcilingFolders, RepairingMissing, ConfirmingRemovals
    }

    public sealed class SyncProgressSnapshot
    {
        public static readonly SyncProgressSnapshot Idle = new SyncProgressSnapshot(SyncPhase.Idle, "", null, false,
            false, false, false, false, 0, null, null);
        public SyncPhase Phase { get; }
        public string StageLabel { get; }
        public string? CurrentFolder { get; }
        public long Completed { get; }
        public long? Total { get; }
        public bool FolderUnit { get; }
        public bool ApproximateTotal { get; }
        public bool DeferDisplay { get; }
        public bool DenominatorInvalidated { get; }
        public bool IsStalled { get; }
        public bool IsActive => Phase != SyncPhase.Idle;
        public bool IsIndeterminate => !Total.HasValue || DenominatorInvalidated;
        public double Percent => IsIndeterminate || Total.GetValueOrDefault() == 0 ? 0 :
            Math.Min(99, Math.Floor(100.0 * Completed / Total.GetValueOrDefault()));
        public TimeSpan? EstimatedRemaining { get; }

        internal SyncProgressSnapshot(SyncPhase phase, string label, long? total, bool approximate, bool folders,
            bool defer, bool invalid, bool stalled, long completed, string? folder, TimeSpan? eta)
        {
            Phase = phase;
            StageLabel = label;
            Total = total;
            ApproximateTotal = approximate;
            FolderUnit = folders;
            DeferDisplay = defer;
            DenominatorInvalidated = invalid;
            IsStalled = stalled;
            Completed = completed;
            CurrentFolder = folder;
            EstimatedRemaining = eta;
        }

        public string FormatSummary()
        {
            if (!IsActive) return "";
            string done = Completed.ToString("N0", CultureInfo.InvariantCulture);
            if (IsIndeterminate)
            {
                string change = DenominatorInvalidated ? " · 盤點量已變動" : "";
                return Phase == SyncPhase.Scanning || Completed > 0
                    ? StageLabel + change + " · 已處理 " + done + (FolderUnit ? " 個資料夾" : " 項")
                    : StageLabel + change;
            }
            if (Total == 0) return StageLabel + (FolderUnit ? " · 沒有待檢查的資料夾" : " · 沒有待處理項目");
            string fraction = done + " / " + (ApproximateTotal ? "約 " : "") +
                Total.GetValueOrDefault().ToString("N0", CultureInfo.InvariantCulture);
            if (FolderUnit) return (Phase == SyncPhase.Scanning ? "已檢查 " : StageLabel + " · ") + fraction + " 個資料夾";
            return StageLabel + " · " + fraction + " 項 · " + Percent.ToString("0", CultureInfo.InvariantCulture) + "%";
        }

        public string FormatEta()
        {
            if (!IsActive) return "";
            if (IsStalled) return "等待 Outlook 或索引寫入…";
            if (IsIndeterminate || FolderUnit || Completed >= Total) return "";
            if (!EstimatedRemaining.HasValue) return "計算剩餘時間中…";
            long seconds = (long)Math.Ceiling(EstimatedRemaining.Value.TotalSeconds);
            if (seconds < 10) return "剩餘不到 10 秒";
            if (seconds < 60) return "剩餘約 " + seconds + " 秒";
            if (seconds < 3600) return "剩餘約 " + seconds / 60 + " 分 " + seconds % 60 + " 秒";
            return "剩餘約 " + seconds / 3600 + " 小時 " + seconds / 60 % 60 + " 分";
        }
    }

    public sealed class SyncProgressEstimator
    {
        private readonly Func<long> clock;
        private readonly long frequency;
        private SyncPhase phase;
        private string label = "";
        private string? folder;
        private long? total;
        private long start, activity, lastBatch, completed, sampledCompleted;
        private double rate;
        private bool approximate, folders, defer, invalid;

        public SyncProgressEstimator() : this(Stopwatch.GetTimestamp, Stopwatch.Frequency) { }
        public SyncProgressEstimator(Func<long> clock, long frequency)
        {
            this.clock = clock ?? throw new ArgumentNullException(nameof(clock));
            this.frequency = frequency > 0 ? frequency : throw new ArgumentOutOfRangeException(nameof(frequency));
        }

        public void BeginStage(SyncPhase phase, string stageLabel, long? total = null, bool approximateTotal = false,
            bool folderUnit = false, bool deferDisplay = false)
        {
            if (total < 0) throw new ArgumentOutOfRangeException(nameof(total));
            this.phase = phase;
            label = stageLabel;
            this.total = total;
            approximate = approximateTotal;
            folders = folderUnit;
            defer = deferDisplay;
            invalid = false;
            completed = sampledCompleted = 0;
            rate = 0;
            folder = null;
            start = activity = lastBatch = clock();
        }

        public void RecordActivity(string? currentFolder = null)
        {
            activity = clock();
            if (currentFolder != null) folder = currentFolder;
        }

        public void RecordCompleted(long delta, string? currentFolder = null)
        {
            if (delta < 0) throw new ArgumentOutOfRangeException(nameof(delta));
            RecordActivity(currentFolder);
            completed = checked(completed + delta);
            if (completed > total) invalid = true;
            if (activity > lastBatch && completed > sampledCompleted)
            {
                double sample = (completed - sampledCompleted) * (double)frequency / (activity - lastBatch);
                rate = rate == 0 ? sample : .25 * sample + .75 * rate;
                lastBatch = activity;
                sampledCompleted = completed;
            }
        }

        public SyncProgressSnapshot Snapshot() => CheckStall(clock());
        public SyncProgressSnapshot CheckStall(long nowTicks)
        {
            if (phase == SyncPhase.Idle) return SyncProgressSnapshot.Idle;
            double elapsed = (nowTicks - start) / (double)frequency;
            bool stalled = (nowTicks - activity) / (double)frequency >= 15;
            TimeSpan? eta = null;
            if (!stalled && !invalid && !folders && total > completed && completed >= 50 && elapsed >= 3 && rate > 0)
            {
                double seconds = (total.GetValueOrDefault() - completed) / (.7 * rate + .3 * completed / elapsed);
                if (seconds < TimeSpan.MaxValue.TotalSeconds - 1) eta = TimeSpan.FromSeconds(seconds);
            }
            return new SyncProgressSnapshot(phase, label, total, approximate, folders, defer, invalid,
                stalled, completed, folder, eta);
        }
    }
}
