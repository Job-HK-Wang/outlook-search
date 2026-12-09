using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace OLS.AddIn
{
    internal enum SyncResourceMode { Interactive, Throttled, Balanced, Parked }

    internal readonly struct SyncResourceBudget
    {
        internal readonly SyncResourceMode Mode;
        internal readonly int SliceMilliseconds, BatchSize, BatchDelayMilliseconds;

        internal SyncResourceBudget(SyncResourceMode mode, int slice, int batch, int delay)
        {
            Mode = mode;
            SliceMilliseconds = slice;
            BatchSize = batch;
            BatchDelayMilliseconds = delay;
        }
    }

    // All scheduling decisions are made on Outlook's STA. Capture only the signals
    // needed for a decision and sample Win32 state outside the per-message hot path.
    internal sealed class SyncResourceGovernor
    {
        private readonly Func<long> now;
        private readonly Func<bool> isOutlookForeground, readPressure;
        private long lastSyncActivity;
        private long? lastInteraction, lastForegroundSample, lastPressureSample, lastSlice;
        private bool foreground, pressure;
        private int slowSlices, quietPasses;
        internal long SyncRevision { get; private set; }
        internal int NextPollMilliseconds => quietPasses == 0 ? 60000 : quietPasses == 1 ? 120000 : 180000;

        internal SyncResourceGovernor(Func<bool> isOutlookForeground, Func<bool> readPressure, Func<long> now)
        {
            this.isOutlookForeground = isOutlookForeground;
            this.readPressure = readPressure;
            this.now = now ?? (() => (long)(Stopwatch.GetTimestamp() * (1000d / Stopwatch.Frequency)));
            lastSyncActivity = this.now();
        }

        internal void NoteInteraction()
        {
            lastInteraction = now();
            lastForegroundSample = null;
        }

        internal void NoteSyncActivity()
        {
            lastSyncActivity = now();
            SyncRevision++;
            CompletePass(false);
        }

        internal void CompletePass(bool quiet) => quietPasses = quiet ? Math.Min(2, quietPasses + 1) : 0;

        internal void ObserveSlice(double milliseconds, int budget)
        {
            long time = now();
            if (!lastSlice.HasValue || time - lastSlice.Value >= 5000) slowSlices = 0;
            lastSlice = time;
            slowSlices = milliseconds > budget + 5 ? Math.Min(3, slowSlices + 1) : Math.Max(0, slowSlices - 1);
        }

        internal SyncResourceBudget Current(bool synchronizing)
        {
            long time = now();
            if (!synchronizing && time - Math.Max(lastSyncActivity, lastInteraction ?? lastSyncActivity) >= 90000)
                return new SyncResourceBudget(SyncResourceMode.Parked, 40, 50, 0);

            bool inForeground = ForegroundAt(time);
            if (inForeground && lastInteraction.HasValue && time - lastInteraction.Value < 5000)
                return new SyncResourceBudget(SyncResourceMode.Interactive, 10, 15, 400);

            if (!lastPressureSample.HasValue || time - lastPressureSample.Value >= 2000)
            {
                lastPressureSample = time;
                pressure = readPressure?.Invoke() ?? false;
            }
            bool slow = slowSlices >= 2 && lastSlice.HasValue && time - lastSlice.Value < 5000;
            if (inForeground || pressure)
                return pressure || slow
                    ? new SyncResourceBudget(SyncResourceMode.Throttled, 15, 15, 300)
                    : new SyncResourceBudget(SyncResourceMode.Throttled, 20, 20, 150);
            return slow
                ? new SyncResourceBudget(SyncResourceMode.Balanced, 35, 25, 0)
                : new SyncResourceBudget(SyncResourceMode.Balanced, 40, 50, 0);
        }

        internal bool OutlookIsForeground => ForegroundAt(now());

        private bool ForegroundAt(long time)
        {
            if (!lastForegroundSample.HasValue || time - lastForegroundSample.Value >= 250)
            {
                lastForegroundSample = time;
                foreground = isOutlookForeground?.Invoke() ?? false;
            }
            return foreground;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MemoryStatus
        {
            internal uint Length, MemoryLoad;
            internal ulong TotalPhys, AvailPhys, TotalPageFile, AvailPageFile, TotalVirtual, AvailVirtual, AvailExtended;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PowerStatus
        {
            internal byte ACLineStatus;
            internal byte BatteryFlag, BatteryLifePercent;
            internal byte BatterySaver;
            internal uint BatteryLifeTime, BatteryFullLifeTime;
        }

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GlobalMemoryStatusEx(ref MemoryStatus status);

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetSystemPowerStatus(out PowerStatus status);

        internal static bool UnderMemoryOrPowerPressure()
        {
            var memory = new MemoryStatus { Length = (uint)Marshal.SizeOf<MemoryStatus>() };
            return (GlobalMemoryStatusEx(ref memory) && memory.MemoryLoad > 85) ||
                (GetSystemPowerStatus(out var power) && (power.ACLineStatus == 0 || power.BatterySaver == 1));
        }
    }

    // One bucket per millisecond, with a final overflow bucket. Percentiles use
    // each bucket's upper bound so a measurement cannot pass by rounding down.
    internal sealed class SyncSliceHistogram
    {
        private readonly int[] counts = new int[1001];
        internal int Count { get; private set; }
        internal double MaxMilliseconds { get; private set; }

        internal void Observe(double elapsed)
        {
            counts[(int)Math.Min(counts.Length - 1, Math.Ceiling(elapsed))]++;
            Count++;
            MaxMilliseconds = Math.Max(MaxMilliseconds, elapsed);
        }

        internal double P95UpperMilliseconds
        {
            get
            {
                int target = (int)Math.Ceiling(Count * 0.95);
                int sum = 0;
                for (int i = 0; i < counts.Length - 1; i++)
                    if ((sum += counts[i]) >= target) return i;
                return MaxMilliseconds;
            }
        }
    }

    internal sealed partial class OutlookIndex
    {
        private SyncSliceHistogram foregroundSlices;

        private void RecordSyncSlice(double elapsed)
        {
            PaneTiming.RecordSyncSlice(elapsed);
            if (foregroundSlices != null && resourceGovernor.OutlookIsForeground)
                foregroundSlices.Observe(elapsed);
        }

        internal void NoteInteractiveActivity() => OnUi(() =>
        {
            if (Stopped || Synthetic) return;
            resourceGovernor.NoteInteraction();
        });

        private long lastNativeInteraction;

        internal void NoteNativeInteraction()
        {
            if (Stopped || Synthetic) return;
            long now = Stopwatch.GetTimestamp();
            if (now - lastNativeInteraction < Stopwatch.Frequency / 10) return;
            lastNativeInteraction = now;
            resourceGovernor.NoteInteraction();
        }

        private int SyncBatchSize => resourceGovernor.Current(true).BatchSize;

        private async Task YieldBetweenBatches(CancellationToken token)
        {
            EnsureScan(token);
            int delay = resourceGovernor.Current(true).BatchDelayMilliseconds;
            if (delay != 0) await Task.Delay(delay, token);
            EnsureScan(token);
        }
    }
}
