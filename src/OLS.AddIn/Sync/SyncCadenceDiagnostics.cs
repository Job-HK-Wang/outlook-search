using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;

namespace OLS.AddIn
{
    internal enum SyncCadenceOutcome
    {
        Complete, DeferredInvalidEntry, Incomplete, Retry, DeferredRetainedRemovals, DeferredRemovalConfirmation
    }
    internal enum WatchedFolderChange { Add, Change, Remove }
    internal enum SyncCadenceCounter
    {
        ScanStateSaves, RequiredStateSaves, SupplementalChecks,
        InvalidScanOpens, InvalidInventoryOpens, InvalidIndexedRemovals, InvalidMoveOpens, DeferredCooldown,
        InvalidIndexedUnreadable, InvalidIndexedReadable, InvalidIndexedOther,
        CachedInvalidIndexedRemovals, RetainedIndexedMail, RetainedIndexedNonMail, RemovalFolderChanged,
        RemovalWatchChanged, InvalidIndexedZeroFlags, InvalidIndexedNonzeroFlags, InvalidIndexedUnexpectedEncoding,
        RemovalConfirmationMissing, RemovalConfirmationStale, RemovalConfirmationNonMail, Count
    }

    internal sealed partial class OutlookIndex
    {
        private static readonly object CadenceLogLock = new object();
        private string cadenceLogPath;
        private long cadenceStarted;
        private readonly int[] cadenceCounters = new int[(int)SyncCadenceCounter.Count];
        private FolderRecheckTrace folderRecheckTrace;
        private bool folderRecheckFinished;

        private void BeginSyncCadencePass()
        {
            cadenceLogPath = null;
            string directory = diagnosticDirectory ?? PaneTiming.DiagnosticsPath;
            if (folderRecheckTrace == null && !folderRecheckFinished &&
                File.Exists(Path.Combine(directory,"sync-folder-recheck.enabled")))
                folderRecheckTrace = new FolderRecheckTrace(Path.Combine(directory,"sync-folder-recheck.jsonl"));
            if (!File.Exists(Path.Combine(directory, "sync-cadence-timing.enabled"))) return;

            cadenceLogPath = Path.Combine(directory, "sync-cadence-timing.jsonl");
            cadenceStarted = Stopwatch.GetTimestamp();
            Array.Clear(cadenceCounters, 0, cadenceCounters.Length);
        }

        private void CountCadence(SyncCadenceCounter counter)
        {
            if (cadenceLogPath != null) cadenceCounters[(int)counter]++;
        }

        private void RecordSyncCadence(SyncCadenceOutcome outcome, int nextPollMilliseconds,
            long contentChanges, long watchEvents, int deferredFolders, int dirtyCount)
        {
            string path = cadenceLogPath;
            if (path == null) return;
            cadenceLogPath = null;
            long timestamp = Stopwatch.GetTimestamp();
            double elapsedMs = (timestamp - cadenceStarted) * 1000.0 / Stopwatch.Frequency;
            string row = FormatSyncCadence(timestamp, elapsedMs, outcome, nextPollMilliseconds,
                contentChanges, watchEvents, deferredFolders, dirtyCount, cadenceCounters);
            AppendCadenceRow(path,row);
        }

        private static void AppendCadenceRow(string path, string row)
        {
            _ = Task.Run(() =>
            {
                try
                {
                    lock (CadenceLogLock)
                    {
                        var file = new FileInfo(path);
                        if (file.Exists && file.Length >= 256 * 1024) return;
                        File.AppendAllText(path, row + Environment.NewLine);
                    }
                }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            });
        }

        private sealed class FolderRecheckRow
        {
            internal int Added, Changed, Removed, CommitReports, Candidates, Opens, Invalid, Cached, Expired;
        }

        private sealed class FolderRecheckTrace
        {
            internal readonly string Path;
            internal readonly Guid Run = Guid.NewGuid();
            internal readonly long End = Stopwatch.GetTimestamp() + 15 * 60 * Stopwatch.Frequency;
            internal readonly Dictionary<(string Store,string Folder),int> Numbers =
                new Dictionary<(string Store,string Folder),int>();
            internal readonly Dictionary<int,FolderRecheckRow> Rows = new Dictionary<int,FolderRecheckRow>();
            internal int Pass, WatchResets, CommitResets, RescanResets, Invalidated, WatchClear;
            internal bool Overflow;

            internal FolderRecheckTrace(string path) => Path = path;
        }

        private FolderRecheckRow FolderRechecks((string Store,string Folder) key)
        {
            var trace = folderRecheckTrace;
            if (trace == null) return null;
            if (!trace.Numbers.TryGetValue(key,out int number))
            {
                if (trace.Numbers.Count >= 128)
                {
                    trace.Overflow = true;
                    return null;
                }
                number = trace.Numbers.Count + 1;
                trace.Numbers.Add(key,number);
            }
            if (!trace.Rows.TryGetValue(number,out var row))
                trace.Rows.Add(number,row = new FolderRecheckRow());
            return row;
        }

        private void CountFolderEvent((string Store,string Folder) key, WatchedFolderChange change)
        {
            var row = FolderRechecks(key);
            if (row == null) return;
            switch (change)
            {
                case WatchedFolderChange.Add: row.Added++; break;
                case WatchedFolderChange.Change: row.Changed++; break;
                case WatchedFolderChange.Remove: row.Removed++; break;
            }
        }

        private void CountFolderCommit((string Store,string Folder) key)
        {
            var row = FolderRechecks(key);
            if (row != null) row.CommitReports++;
        }

        private void CountRecheckReset(bool watched, bool committed, bool rescan, int cleared)
        {
            var trace = folderRecheckTrace;
            if (trace == null) return;
            if (watched) trace.WatchResets++;
            if (committed) trace.CommitResets++;
            if (rescan) trace.RescanResets++;
            trace.Invalidated += cleared;
        }

        private void RecordFolderRechecks(SyncCadenceOutcome outcome, long contentChanges)
        {
            var trace = folderRecheckTrace;
            if (trace == null) return;
            int pass = ++trace.Pass;
            var rows = new System.Text.StringBuilder();
            foreach (var pair in trace.Rows)
            {
                if (rows.Length != 0) rows.Append(',');
                var row = pair.Value;
                rows.Append(FormattableString.Invariant(
                    $"{{\"folder\":{pair.Key},\"added\":{row.Added},\"changed\":{row.Changed},\"removed\":{row.Removed},\"commitReports\":{row.CommitReports},\"candidates\":{row.Candidates},\"opens\":{row.Opens},\"invalidOpens\":{row.Invalid},\"cached\":{row.Cached},\"expired\":{row.Expired}}}"));
            }
            string prefix = FormattableString.Invariant(
                $"{{\"run\":\"{trace.Run:N}\",\"pass\":{pass},\"timestamp\":{Stopwatch.GetTimestamp()},\"outcome\":\"{outcome}\",\"contentChanges\":{contentChanges},\"watchResets\":{trace.WatchResets},\"commitResets\":{trace.CommitResets},\"rescanResets\":{trace.RescanResets},\"watchClears\":{trace.WatchClear},\"invalidated\":{trace.Invalidated},\"overflow\":{(trace.Overflow ? "true" : "false")},\"folders\":[");
            AppendCadenceRow(trace.Path,prefix + rows + "]}");
            trace.Rows.Clear();
            trace.WatchResets = trace.CommitResets = trace.RescanResets = trace.WatchClear = trace.Invalidated = 0;
            // Keep events between passes. The next row includes them even if the pass starts after the event arrived.
            if (Stopwatch.GetTimestamp() >= trace.End || pass >= 64)
            {
                folderRecheckFinished = true;
                folderRecheckTrace = null;
            }
        }

        internal static string FormatSyncCadence(long timestamp, double elapsedMs, SyncCadenceOutcome outcome,
            int nextPollMilliseconds, long contentChanges, long watchEvents, int deferredFolders, int dirtyCount,
            int[] counts) => string.Format(CultureInfo.InvariantCulture,
                "{{\"timestamp\":{0},\"elapsedMs\":{1:F3},\"outcome\":\"{2}\",\"nextPollMs\":{3}," +
                "\"contentChanges\":{4},\"watchEvents\":{5},\"deferredFolders\":{6},\"dirtyFolders\":{7},\"stateSaves\":{8}," +
                "\"scanStateSaves\":{9},\"requiredStateSaves\":{10},\"supplementalChecks\":{11}," +
                "\"invalidScanOpens\":{12},\"invalidInventoryOpens\":{13},\"invalidIndexedRemovals\":{14}," +
                "\"invalidMoveOpens\":{15},\"deferredCooldown\":{16},\"invalidIndexedUnreadable\":{17}," +
                "\"invalidIndexedReadable\":{18},\"invalidIndexedOther\":{19},\"cachedInvalidIndexedRemovals\":{20}," +
                "\"retainedIndexedMail\":{21},\"retainedIndexedNonMail\":{22},\"removalFolderChanged\":{23}," +
                "\"removalWatchChanged\":{24},\"invalidIndexedZeroFlags\":{25},\"invalidIndexedNonzeroFlags\":{26}," +
                "\"invalidIndexedUnexpectedEncoding\":{27},\"removalConfirmationMissing\":{28}," +
                "\"removalConfirmationStale\":{29},\"removalConfirmationNonMail\":{30}",
                timestamp, elapsedMs, outcome, nextPollMilliseconds, contentChanges, watchEvents,
                deferredFolders, dirtyCount, counts[0]+counts[1], counts[0], counts[1], counts[2],
                counts[3], counts[4], counts[5], counts[6], counts[7], counts[8], counts[9], counts[10],
                counts[11], counts[12], counts[13], counts[14], counts[15], counts[16], counts[17], counts[18],
                counts[19], counts[20], counts[21]) + "}";
    }
}
