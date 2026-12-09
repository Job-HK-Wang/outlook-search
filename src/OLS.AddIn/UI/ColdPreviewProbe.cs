using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Automation;

namespace OLS.AddIn
{
    internal enum ColdPreviewProbeResult
    {
        not_attempted,
        disabled,
        already_attempted,
        interrupted,
        expired,
        identity_changed,
        row_unavailable,
        unsupported,
        selection_requested,
        provider_unavailable,
        access_denied
    }

    // One instance belongs to one Explorer. The opt-in is for a controlled cold
    // start, and the caller supplies the verified, visible selection of that grid.
    internal sealed class ColdPreviewProbe
    {
        internal const int BudgetMilliseconds = 300;
        private readonly Lazy<bool> enabledForColdStart = new Lazy<bool>(() =>
            File.Exists(Path.Combine(PaneTiming.DiagnosticsPath, "cold-preview-select.enabled")));
        private int attempted;

        internal bool MayAttempt => Volatile.Read(ref attempted) == 0 &&
            (!enabledForColdStart.IsValueCreated || enabledForColdStart.Value);

        // Run on a background thread. The identity check dispatches to Outlook's
        // STA. A native UIA call that has already started cannot be preempted.
        internal Task<ColdPreviewProbeResult> TrySelectAsync(Func<bool> current,
            Func<Task<bool>> recheckOriginal, Func<AutomationElement> getVisibleSelectedRow,
            CancellationToken cancellation)
        {
            var clock = Stopwatch.StartNew();
            return TrySelectCoreAsync(
                () => enabledForColdStart.Value,
                () => clock.ElapsedMilliseconds, current, recheckOriginal, getVisibleSelectedRow,
                (before, after) => Automation.Compare(before, after), PrepareSelection, cancellation);
        }

        private static Action PrepareSelection(AutomationElement row)
        {
            if (!row.TryGetCurrentPattern(SelectionItemPattern.Pattern, out object pattern) ||
                !(pattern is SelectionItemPattern selection) || !selection.Current.IsSelected)
                return null;
            return selection.Select;
        }

        internal async Task<ColdPreviewProbeResult> TrySelectCoreAsync<TRow>(Func<bool> enabled,
            Func<long> elapsedMilliseconds, Func<bool> current, Func<Task<bool>> recheckOriginal,
            Func<TRow> getVisibleSelectedRow, Func<TRow, TRow, bool> sameRow,
            Func<TRow, Action> prepareSelection, CancellationToken cancellation) where TRow : class
        {
            ColdPreviewProbeResult Guard()
            {
                if (cancellation.IsCancellationRequested || !current()) return ColdPreviewProbeResult.interrupted;
                return elapsedMilliseconds() >= BudgetMilliseconds
                    ? ColdPreviewProbeResult.expired : ColdPreviewProbeResult.not_attempted;
            }

            try
            {
                var status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                if (!enabled()) return ColdPreviewProbeResult.disabled;
                status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                if (Interlocked.Exchange(ref attempted, 1) != 0) return ColdPreviewProbeResult.already_attempted;

                var before = getVisibleSelectedRow();
                status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                if (before == null) return ColdPreviewProbeResult.row_unavailable;

                bool original = await recheckOriginal().ConfigureAwait(false);
                status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                if (!original) return ColdPreviewProbeResult.identity_changed;

                // UIA can replace a realized row while the STA checks the mail.
                // Require the same selected and visible element before issuing Select.
                var after = getVisibleSelectedRow();
                status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                if (after == null || !sameRow(before, after)) return ColdPreviewProbeResult.row_unavailable;
                status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                var select = prepareSelection(after);
                status = Guard();
                if (status != ColdPreviewProbeResult.not_attempted) return status;
                if (select == null) return ColdPreviewProbeResult.unsupported;

                select();
                // Select may itself raise SelectionChange. Only the deadline and
                // navigation cancellation can invalidate the issued request.
                if (cancellation.IsCancellationRequested) return ColdPreviewProbeResult.interrupted;
                return elapsedMilliseconds() < BudgetMilliseconds
                    ? ColdPreviewProbeResult.selection_requested : ColdPreviewProbeResult.expired;
            }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested || !current())
            {
                return ColdPreviewProbeResult.interrupted;
            }
            catch (Exception error) when (!MailExtractor.Denied(error.HResult) &&
                (error is ElementNotAvailableException || error is InvalidOperationException ||
                 error is ArgumentException || error is COMException))
            {
                var status = Guard();
                return status == ColdPreviewProbeResult.not_attempted
                    ? ColdPreviewProbeResult.provider_unavailable : status;
            }
        }
    }
}
