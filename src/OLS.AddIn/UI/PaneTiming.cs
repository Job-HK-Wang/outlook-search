using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Runtime.Serialization.Json;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace OLS.AddIn
{
    internal enum ViewFilterMode { none, search_ids, single_mail, restore, search_count }

    internal sealed class CentralImportTiming
    {
        internal double? QueueMs, WorkerMs, WorkerQueueMs, SqlFirstRowMs, SqlCandidateReadMs, SqlConfirmMs;
        internal double SupplementMs;
        internal double PreflightMs, ApplyMs, VerifyMs;
        internal int PreflightReads, VerifyReads, Skipped;
        internal bool DatePruned, DateFallback, Reused, Supplemented, FirstApply;
        internal bool BatchVerification;
        internal string StopReason;
        internal readonly CentralReadTiming Preflight = new CentralReadTiming(), Verify = new CentralReadTiming();
    }

    internal sealed class CentralReadTiming
    {
        internal double TableMs, ColumnsMs, ArrayMs, EntryCheckMs, NamedReadMs;
        internal double FirstReadMs, RemainingReadMs;
    }

    internal enum NavigationReason
    {
        interrupted, ok, selection_overwritten_recovered, folder_timeout, selection_overwritten,
        not_selectable, rank_null, dir_zero, overshoot, scroll_no_move, covered_by_panel,
        budget_exhausted, source_unavailable, item_missing, row_unconfirmed, provider_unavailable, access_denied,
        user_mouse, user_key, new_click, focus_lost, folder_switch, selection_changed,
        scroll_pattern_unavailable, viewport_unmeasurable, scroll_position_unknown, wheel_scroll_unsupported,
        viewport_probe_timeout
    }

    internal enum NavigationBudgetStop { none, time_limit, step_limit }

    internal enum NativeScrollStop
    {
        none, no_safe_step, center_attempt_used, no_progress, viewport_direction_unknown, crossed_target_band
    }

    internal static class PaneTiming
    {
        internal static readonly string DirectoryPath=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookLocalSearch","PaneMeasurements");
        internal static readonly string DiagnosticsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OutlookLocalSearch", "Diagnostics");
        private static readonly object SyncLogLock = new object();
        private static double latestSyncSliceMs;
        [ThreadStatic] private static bool sampleStaCalls;
        [ThreadStatic] private static double peakStaCallMs;

        internal static void BeginSyncStaSampling(bool enabled) { sampleStaCalls = enabled; peakStaCallMs = 0; }
        internal static long StartStaCall() => sampleStaCalls ? Stopwatch.GetTimestamp() : 0;
        internal static void FinishStaCall(long start) => peakStaCallMs = Math.Max(peakStaCallMs,
            (Stopwatch.GetTimestamp() - start) * 1000d / Stopwatch.Frequency);
        internal static double EndSyncStaSampling() { sampleStaCalls = false; return peakStaCallMs; }
        internal static double LatestSyncSliceMs => Volatile.Read(ref latestSyncSliceMs);

        internal static void ResetSyncSlice() => Volatile.Write(ref latestSyncSliceMs, 0);

        // The Outlook STA is the sole producer. Focus diagnostics can read the last pass's maximum.
        internal static void RecordSyncSlice(double milliseconds) =>
            Volatile.Write(ref latestSyncSliceMs, Math.Max(LatestSyncSliceMs, milliseconds));

        internal static bool SyncSliceTimingEnabled(string directory) =>
            File.Exists(Path.Combine(directory ?? DiagnosticsPath, "sync-slice-timing.enabled"));

        internal static string SyncSliceSummaryJson(long timestamp,int samples,double p95Ms,double maxMs) =>
            string.Format(CultureInfo.InvariantCulture,
                "{{\"timestamp\":{0},\"foregroundSamples\":{1},\"p95UpperMs\":{2:F3},\"maxMs\":{3:F3}",
                timestamp,samples,p95Ms,maxMs) + "}";

        internal static void RecordSyncSliceSummary(SyncSliceHistogram histogram, double maxStaCallMs, string directory)
        {
            long timestamp = Stopwatch.GetTimestamp();
            _ = System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    string path = Path.Combine(directory ?? DiagnosticsPath, "sync-slice-timing.jsonl");
                    string summary = SyncSliceSummaryJson(timestamp,histogram.Count,histogram.P95UpperMilliseconds,histogram.MaxMilliseconds);
                    string row = summary.Substring(0,summary.Length-1) + ",\"maxOutlookCallMs\":" + NumberJson(maxStaCallMs) +
                        ",\"mvid\":\"" + typeof(PaneTiming).Module.ModuleVersionId.ToString("N") + "\"}";
                    lock (SyncLogLock)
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

        internal static string OperationName(Exception error, string fallback = "Outlook")
        {
            var name = error.Data["OlsOutlookOperation"] as string;
            if (string.IsNullOrEmpty(name) || name.Length > 96) return fallback;
            foreach (char character in name)
            {
                if ((character >= 'A' && character <= 'Z') || (character >= 'a' && character <= 'z') ||
                    (character >= '0' && character <= '9') || character == '.' || character == '_') continue;
                return fallback;
            }
            return name;
        }

        internal static void RecordSyncError(Exception error, bool denied, string operation, int threadId,
            string diagnosticDirectory = null)
        {
            try
            {
                if (Equals(error.Data["OlsSyncErrorRecorded"],true)) return;
                var row = new Dictionary<string, object>
                {
                    ["operation"] = OperationName(error, operation),
                    ["HRESULT"] = error.HResult.ToString("X8", CultureInfo.InvariantCulture),
                    ["exceptionType"] = error.GetType().Name,
                    ["threadId"] = threadId,
                    ["denied"] = denied,
                    ["utc"] = DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture),
                    ["timestamp"] = Stopwatch.GetTimestamp()
                };
                if (error.Data["OlsWorkerFailure"] is string startupFailure &&
                    Enum.TryParse(startupFailure, out WorkerStartupFailure parsedFailure) &&
                    Enum.IsDefined(typeof(WorkerStartupFailure), parsedFailure)) row["workerFailure"] = parsedFailure.ToString();
                if (error.Data["OlsWorkerExitCode"] is int exitCode) row["workerExitCode"] = exitCode;
                if (error.Data["OlsPipePhase"] is string pipePhase &&
                    (pipePhase == "connect" || pipePhase == "peer" || pipePhase == "send" || pipePhase == "receive"))
                    row["pipePhase"] = pipePhase;
                if (error.Data["OlsWorkerPhase"] is string workerPhase &&
                    (workerPhase == "admission" || workerPhase == "queue" || workerPhase == "execute"))
                    row["workerPhase"] = workerPhase;
                if (error.Data["OlsWorkerQueueMs"] is double queue && queue >= 0 && queue <= 120000)
                    row["workerQueueMs"] = queue;
                if (error.Data["OlsWorkerExecutionMs"] is double execution && execution >= 0 && execution <= 120000)
                    row["workerExecutionMs"] = execution;
                if (error.Data["OlsWorkerSubphase"] is string subphase &&
                    (subphase == "policy" || subphase == "decode" || subphase == "begin_write" ||
                     subphase == "batch_write" || subphase == "receipt" || subphase == "commit"))
                {
                    row["workerSubphase"] = subphase;
                    if (error.Data["OlsWorkerSubphaseMs"] is double elapsed && elapsed >= 0 && elapsed <= 120000)
                        row["workerSubphaseMs"] = elapsed;
                }
                if (error.Data["OlsIngestReceiptState"] is string receipt &&
                    (receipt == "committed" || receipt == "unknown")) row["ingestReceiptState"] = receipt;
                var serializer = new DataContractJsonSerializer(row.GetType(),
                    new DataContractJsonSerializerSettings { UseSimpleDictionaryFormat = true });
                using (var encoded = new MemoryStream())
                {
                    serializer.WriteObject(encoded, row);
                    encoded.WriteByte((byte)'\n');
                    lock (SyncLogLock)
                    {
                        if (Equals(error.Data["OlsSyncErrorRecorded"],true)) return;
                        string directory = diagnosticDirectory ?? DiagnosticsPath;
                        Directory.CreateDirectory(directory);
                        string path = Path.Combine(directory, "sync-errors.jsonl");
                        var info = new FileInfo(path);
                        if (info.Exists && info.Length + encoded.Length > 256 * 1024)
                        {
                            File.Copy(path, Path.Combine(directory, "sync-errors.previous.jsonl"), true);
                            using (var truncate = new FileStream(path, FileMode.Truncate, FileAccess.Write, FileShare.Read)) { }
                        }
                        using (var file = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.Read))
                        {
                            encoded.Position = 0;
                            encoded.CopyTo(file);
                        }
                        error.Data["OlsSyncErrorRecorded"] = true;
                    }
                }
            }
            catch (Exception) { /* Diagnostics must never replace the original failure. */ }
        }
        internal static void RecordDenial(Exception error, string diagnosticDirectory = null)
        {
            try
            {
                string directory = diagnosticDirectory ?? DirectoryPath;
                Directory.CreateDirectory(directory);
                string operation=OperationName(error);
                var entry=new System.Collections.Generic.Dictionary<string,string> {{"operation",operation},{"HRESULT",error.HResult.ToString("X8")}};
                using(var file=File.Create(Path.Combine(directory,"denied-"+Guid.NewGuid().ToString("N")+".json")))
                    new System.Runtime.Serialization.Json.DataContractJsonSerializer(entry.GetType(),
                        new System.Runtime.Serialization.Json.DataContractJsonSerializerSettings {UseSimpleDictionaryFormat=true}).WriteObject(file,entry);
            }
            catch(Exception) { /* Access denial must still stop work if the marker cannot be written. */ }
        }
        internal static string SessionExitJson(int pid,int code,double milliseconds) =>
            "{\"workerPid\":" + pid.ToString(CultureInfo.InvariantCulture) +
            ",\"exitCode\":" + code.ToString(CultureInfo.InvariantCulture) +
            ",\"elapsedMs\":" + milliseconds.ToString("F3",CultureInfo.InvariantCulture) + "}";

        internal static void RecordSessionExit(int pid,int code,double milliseconds)
        {
            try
            {
                Directory.CreateDirectory(DiagnosticsPath);
                string json = SessionExitJson(pid,code,milliseconds);
                File.WriteAllText(Path.Combine(DiagnosticsPath,"session-exit-" + pid + ".json"),json);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static void RecordNavigation(long click, long? selected, long? visible, bool switched,
            bool expanded, bool initiallySelectable, bool initiallyVisible, bool reselected, NavigationReason reason,
            CentralMailList.ScrollBudget budget = null,
            ColdPreviewProbeResult preview = ColdPreviewProbeResult.not_attempted,
            bool usedViewFilter = false, double? viewFilterMs = null)
        {
            string row = NavigationJson(click, selected, visible, switched, expanded, initiallySelectable, initiallyVisible,
                reselected, reason, budget, preview, usedViewFilter, viewFilterMs);
            _ = System.Threading.Tasks.Task.Run(() =>
            {
                WriteNavigation("navigation-timing.jsonl", row);
                if (!visible.HasValue) WriteNavigation("navigation-failures.jsonl", row);
            });
        }

        internal static string NavigationJson(long click, long? selected, long? visible, bool switched,
            bool expanded, bool initiallySelectable, bool initiallyVisible, bool reselected, NavigationReason reason,
            CentralMailList.ScrollBudget budget, ColdPreviewProbeResult preview, bool usedViewFilter, double? viewFilterMs)
        {
            string Milliseconds(long? ticks) => ticks.HasValue
                ? ((ticks.Value - click) * 1000d / Stopwatch.Frequency).ToString("F3", CultureInfo.InvariantCulture)
                : "null";
            int nativeSteps = budget?.NativeSteps ?? 0;
            var budgetStop = reason == NavigationReason.budget_exhausted
                ? budget?.StopCause ?? NavigationBudgetStop.none : NavigationBudgetStop.none;
            var nativeStop = reason == NavigationReason.dir_zero || reason == NavigationReason.scroll_no_move
                ? budget?.NativeStop ?? NativeScrollStop.none : NativeScrollStop.none;
            var anchor = budget?.Anchor ?? default;
            return "{\"selectedMs\":" + Milliseconds(selected) +
                ",\"visibleMs\":" + Milliseconds(visible) +
                ",\"crossFolder\":" + BooleanJson(switched) + ",\"groupsExpanded\":" + BooleanJson(expanded) +
                ",\"initiallySelectable\":" + BooleanJson(initiallySelectable) +
                ",\"initiallyVisible\":" + BooleanJson(initiallyVisible) + ",\"reselected\":" + BooleanJson(reselected) +
                ",\"usedNativeScrollbar\":" + BooleanJson(nativeSteps > 0) +
                ",\"nativeSteps\":" + nativeSteps.ToString(CultureInfo.InvariantCulture) +
                ",\"closedLoopSteps\":" + NumberJson(budget?.ClosedLoopSteps ?? 0) +
                ",\"budgetStop\":\"" + budgetStop + "\",\"nativeStop\":\"" + nativeStop + "\"" +
                ",\"scrollStart\":" + NumberJson(budget?.ScrollStart) +
                ",\"scrollEnd\":" + NumberJson(budget?.ScrollEnd) +
                ",\"scrollMax\":" + NumberJson(budget?.ScrollMax) +
                ",\"closedLoopDir\":" + NumberJson(budget?.ClosedLoopDirection) +
                ",\"anchorSource\":\"" + anchor.Source.ToString().ToLowerInvariant() + "\"" +
                ",\"anchorRows\":" + NumberJson(anchor.Rows) +
                ",\"anchorGroups\":" + NumberJson(anchor.Groups) +
                ",\"anchorScanStop\":\"" + anchor.ScanStop + "\"" +
                ",\"anchorVisitedNodes\":" + NumberJson(anchor.VisitedNodes) +
                ",\"anchorVisibleRows\":" + NumberJson(anchor.VisibleRows) +
                ",\"targetDeltaDays\":" + NumberJson(anchor.DeltaDays) +
                ",\"probeTimeoutStage\":\"" + (budget?.ProbeTimeoutStage ?? CentralMailList.ProbeStage.none) + "\"" +
                ",\"probeElapsedMs\":" + NumberJson(budget?.ProbeElapsedMs) +
                ",\"probeLimitMs\":" + NumberJson(budget?.ProbeLimitMs) +
                ",\"previewProbe\":\"" + preview + "\"" +
                ",\"usedViewFilter\":" + BooleanJson(usedViewFilter) +
                ",\"viewFilterMode\":\"" + (viewFilterMs.HasValue ? ViewFilterMode.single_mail : ViewFilterMode.none) + "\"" +
                ",\"viewFilterMs\":" + NumberJson(viewFilterMs) +
                ",\"reason\":\"" + reason + "\"}";
        }

        internal static double? ElapsedMilliseconds(long? started, long? finished) =>
            started.HasValue && finished.HasValue ? (finished.Value - started.Value) * 1000d / Stopwatch.Frequency : (double?)null;

        internal static void RecordViewFilter(ViewFilterMode mode, bool changed, long? started,
            long? matched = null, int? confirmed = null, int? displayed = null, CentralImportTiming timing = null,
            bool? matchedExact = null)
        {
            string row = ViewFilterJson(mode, changed, ElapsedMilliseconds(started, Stopwatch.GetTimestamp()),
                matched, confirmed, displayed, timing, matchedExact);
            _ = System.Threading.Tasks.Task.Run(() => WriteNavigation("view-filter-timing.jsonl", row));
        }

        internal static string ViewFilterJson(ViewFilterMode mode, bool changed, double? elapsed,
            long? matched, int? confirmed, int? displayed, CentralImportTiming timing, bool? matchedExact)
        {
            string row = "{\"usedViewFilter\":" + BooleanJson(changed) +
                ",\"viewFilterMode\":\"" + mode + "\",\"viewFilterMs\":" +
                NumberJson(elapsed) +
                ",\"olsMatched\":" + (matched?.ToString(CultureInfo.InvariantCulture) ?? "null") +
                ",\"confirmedInOriginalView\":" + NumberJson(confirmed) +
                ",\"displayed\":" + NumberJson(displayed) +
                ",\"matchedExact\":" + (matchedExact.HasValue ? BooleanJson(matchedExact.Value) : "null");
            if (timing != null)
                row += ",\"mvid\":\"" + typeof(PaneTiming).Module.ModuleVersionId.ToString("N") +
                    "\",\"firstApply\":" + BooleanJson(timing.FirstApply) +
                    ",\"stopReason\":\"" + (timing.StopReason ?? "none") + "\"" +
                    ",\"queueMs\":" + NumberJson(timing.QueueMs) +
                    ",\"workerMs\":" + NumberJson(timing.WorkerMs) +
                    ",\"workerQueueMs\":" + NumberJson(timing.WorkerQueueMs) +
                    ",\"sqlFirstRowMs\":" + NumberJson(timing.SqlFirstRowMs) +
                    ",\"sqlCandidateReadMs\":" + NumberJson(timing.SqlCandidateReadMs) +
                    ",\"sqlConfirmMs\":" + NumberJson(timing.SqlConfirmMs) +
                    ",\"supplementMs\":" + NumberJson(timing.SupplementMs) +
                    ",\"preflightMs\":" + NumberJson(timing.PreflightMs) +
                    ",\"applyMs\":" + NumberJson(timing.ApplyMs) +
                    ",\"verifyMs\":" + NumberJson(timing.VerifyMs) +
                    ",\"preflightReads\":" + NumberJson(timing.PreflightReads) +
                    ",\"verifyReads\":" + NumberJson(timing.VerifyReads) +
                    ",\"skipped\":" + NumberJson(timing.Skipped) +
                    ",\"reused\":" + BooleanJson(timing.Reused) +
                    ",\"batchVerification\":" + BooleanJson(timing.BatchVerification) +
                    ",\"supplemented\":" + BooleanJson(timing.Supplemented) +
                    ",\"datePruned\":" + BooleanJson(timing.DatePruned) +
                    ",\"dateFallback\":" + BooleanJson(timing.DateFallback) +
                    CentralReadJson("preflight", timing.Preflight) + CentralReadJson("verify", timing.Verify);
            return row + "}";
        }

        private static string CentralReadJson(string phase, CentralReadTiming timing) =>
            ",\"" + phase + "GetTableMs\":" + NumberJson(timing.TableMs) +
            ",\"" + phase + "ColumnsMs\":" + NumberJson(timing.ColumnsMs) +
            ",\"" + phase + "GetArrayMs\":" + NumberJson(timing.ArrayMs) +
            ",\"" + phase + "NamedReadMs\":" + NumberJson(timing.NamedReadMs) +
            ",\"" + phase + "FirstReadMs\":" + NumberJson(timing.FirstReadMs) +
            ",\"" + phase + "RemainingReadMs\":" + NumberJson(timing.RemainingReadMs) +
            ",\"" + phase + "EntryCheckMs\":" + NumberJson(timing.EntryCheckMs);

        internal static bool BatchViewVerificationEnabled()
        {
            try { return File.Exists(Path.Combine(DiagnosticsPath, "view-filter-batch-verify.enabled")); }
            catch (IOException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
        }

        internal static void RecordHeaderProbe(long owner, long invalidations, long probes, double milliseconds)
        {
            string row = "{\"utc\":\"" + DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture) +
                "\",\"window\":" + NumberJson(owner) + ",\"invalidations\":" + NumberJson(invalidations) +
                ",\"probes\":" + NumberJson(probes) + ",\"elapsedMs\":" + NumberJson(milliseconds) + "}";
            ThreadPool.QueueUserWorkItem(_ => WriteNavigation("header-probe-timing.jsonl", row));
        }

        private static string BooleanJson(bool value) => value ? "true" : "false";

        private static string NumberJson(double? value) => value?.ToString("R", CultureInfo.InvariantCulture) ?? "null";

        private static void WriteNavigation(string name,string row)
        {
            try
            {
                if (!File.Exists(Path.Combine(DiagnosticsPath,"navigation-timing.enabled"))) return;
                string path = Path.Combine(DiagnosticsPath,name);
                lock (SyncLogLock)
                {
                    var file = new FileInfo(path);
                    if (file.Exists && file.Length >= 256 * 1024) return;
                    File.AppendAllText(path,row + Environment.NewLine);
                }
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        // A process-scoped page shared with the latency driver. No file metadata or
        // filesystem reads on TextChanged. A crashed driver's last ticket expires.
        private static MemoryMappedFile ticketMap; // Keep the named section available to a driver started later.
        private static readonly Lazy<MemoryMappedViewAccessor> ticketPage =
            new Lazy<MemoryMappedViewAccessor>(() =>
            {
                try
                {
                    using (var process = Process.GetCurrentProcess())
                    {
                        ticketMap = MemoryMappedFile.CreateOrOpen(@"Local\OLS.PaneTiming." + process.Id, 32);
                        return ticketMap.CreateViewAccessor(0, 32, MemoryMappedFileAccess.Read);
                    }
                }
                catch (IOException) { return null; }
                catch (UnauthorizedAccessException) { return null; }
            });

        internal static string Ticket()
        {
            var page = ticketPage.Value;
            if (page == null) return null;
            int sequence = page.ReadInt32(0);
            if (sequence == 0 || unchecked((uint)(Environment.TickCount - page.ReadInt32(4))) > 5000) return null;
            Thread.MemoryBarrier();
            page.Read(8, out Guid id);
            Thread.MemoryBarrier();
            return sequence == page.ReadInt32(0) && id != Guid.Empty ? id.ToString("N") : null;
        }
        internal static void Frame(FrameworkElement pane,ListBox list,long criteria,Func<long> current,
            long input,long settled,long sent,long connected,long completed,long received,double? workerMs,double? sqlMs,int debounceTargetMs,
            string ticket,bool synthetic,int sources,bool ime,Func<long,bool> syncActiveSince)
        {
            if(!pane.IsVisible || !Guid.TryParseExact(ticket,"N",out var id))return;
            EventHandler finish=null;
            finish=(_,__)=>{
                if(current()!=criteria || !pane.IsVisible){CompositionTarget.Rendering-=finish;return;}
                int count=list.Items.Count;
                if(!pane.IsArrangeValid || (count>0 && (list.ItemContainerGenerator.ContainerFromIndex(0) as ListBoxItem)?.IsVisible != true)) return;
                CompositionTarget.Rendering-=finish;
                long rendered=Stopwatch.GetTimestamp();
                double Ms(long delta)=>1000d*delta/Stopwatch.Frequency;
                string Phase(long ticks)=>Ms(ticks).ToString("F3",CultureInfo.InvariantCulture);
                string Measurement(double? ms)=>ms?.ToString("F3",CultureInfo.InvariantCulture)??"null";
                string connectMs=connected>0?Phase(connected-sent):"null";
                string queryMs=connected>0?Phase(received-connected):"null";
                string pipeRoundTripMs=connected>0 && completed>=connected?Phase(completed-connected):"null";
                string dispatcherWaitMs=completed>0 && received>=completed?Phase(received-completed):"null";
                string row=string.Format(CultureInfo.InvariantCulture,
                    "{{\"debounceMs\":{0:F3},\"ipcQueryMs\":{1:F3},\"uiRenderMs\":{2:F3},\"totalMs\":{3:F3},\"count\":{4},\"synthetic\":{5},\"sources\":{6},\"ime\":{7},\"duringSync\":{8},"+
                    "\"debounceTargetMs\":{9},\"prepareMs\":{10:F3},\"pipeConnectMs\":{11},\"queryMs\":{12},"+
                    "\"pipeRoundTripMs\":{13},\"workerMs\":{14},\"sqlMs\":{15},\"dispatcherWaitMs\":{16}",
                    Ms(settled-input),Ms(received-sent),Ms(rendered-received),Ms(rendered-input),count,synthetic?"true":"false",sources,
                    ime?"true":"false",syncActiveSince(input)?"true":"false",debounceTargetMs,Ms(sent-settled),connectMs,queryMs,
                    pipeRoundTripMs,Measurement(workerMs),Measurement(sqlMs),dispatcherWaitMs)+"}";
                string path=Path.Combine(DirectoryPath,id.ToString("N")+".json");
                try {using(var file=new StreamWriter(new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.Read))) file.Write(row);}
                catch(IOException) { }
            };
            CompositionTarget.Rendering+=finish;
        }
    }
}
