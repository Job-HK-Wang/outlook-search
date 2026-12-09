using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Threading;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    public partial class ThisAddIn
    {
        private bool sessionPaused, resumeQueued;
        private Task<bool> exitSession;
        private const int ExitBudgetMs = 1500;

        private void ExitOlsForSession()
        {
            if (sessionPaused || accessDenied || _ending != 0) return;
            long requestedAt = Stopwatch.GetTimestamp();
            sessionPaused = true;
            var stoppedLifetime = _stop;
            _stop.Cancel();
            var stoppedSync = index?.RunCompletion ?? Task.CompletedTask;
            var attempt = connecting;
            var workerExit = NotifyAndWaitForWorker(attempt,requestedAt);
            // A pending native filter is durably journaled. Restore it when the
            // Explorer reattaches, outside this exit command's synchronous path.
            try { EndPanes(restoreNativeView: false); }
            catch (Exception error) { ExplorerFailure(error); }
            index = null;
            exitSession = CompleteSessionExit(attempt,workerExit,stoppedSync,stoppedLifetime);
        }

        private static int ExitTimeLeft(long requestedAt) => Math.Max(0,
            ExitBudgetMs - (int)((Stopwatch.GetTimestamp() - requestedAt) * 1000d / Stopwatch.Frequency));

        private static async Task RequestWorkerShutdown(WorkerConnection worker,int milliseconds)
        {
            if (worker.Process.HasExited) return;
            try
            {
                using var timeout = new CancellationTokenSource(milliseconds);
                await worker.Client.CallAsync<EmptyArgs,bool>("Shutdown",new EmptyArgs(),timeout.Token).ConfigureAwait(false);
            }
            catch (Exception error) when (WorkerTransport.RetryableSyncFault(error) ||
                error is OperationCanceledException)
            {
                // The Worker may close its connection while acknowledging shutdown.
            }
        }

        private static Task NotifyAndWaitForWorker(Task<WorkerConnection> attempt,long requestedAt)
        {
            if (attempt == null) return Task.CompletedTask;
            return Task.Run(async () =>
            {
                var worker = await attempt.ConfigureAwait(false);
                int remaining = ExitTimeLeft(requestedAt);
                await RequestWorkerShutdown(worker,remaining == 0 ? 150 : Math.Min(500,remaining)).ConfigureAwait(false);
                if (!worker.Process.WaitForExit(ExitTimeLeft(requestedAt)))
                {
                    while (!worker.Process.WaitForExit(0))
                    {
                        await Task.Delay(250).ConfigureAwait(false);
                        if (!worker.Process.HasExited)
                            await RequestWorkerShutdown(worker,150).ConfigureAwait(false);
                    }
                }
                double elapsed = (Stopwatch.GetTimestamp() - requestedAt) * 1000d / Stopwatch.Frequency;
                PaneTiming.RecordSessionExit(worker.Process.Id,worker.Process.ExitCode,elapsed);
            });
        }

        private async Task<bool> CompleteSessionExit(Task<WorkerConnection> attempt,Task workerExit,Task stoppedSync,
            CancellationTokenSource stoppedLifetime)
        {
            await Dispatcher.Yield(DispatcherPriority.Normal);
            try
            {
                // Only the stopped session owns this drain. No click handler waits for it indefinitely.
                try { await Task.WhenAll(workerExit,stoppedSync); }
                catch (OperationCanceledException) when (attempt?.IsCanceled == true || stoppedSync.IsCanceled) { }
                catch (Exception error) when (attempt?.IsFaulted == true || stoppedSync.IsFaulted)
                {
                    ExplorerFailure(error);
                }
                if (!ReferenceEquals(_stop,stoppedLifetime) || !ReferenceEquals(connecting,attempt)) return false;
                if (attempt?.Status == TaskStatus.RanToCompletion)
                {
                    var worker = attempt.Result;
                    if (!worker.Process.HasExited) return false;
                    worker.Dispose();
                }

                connecting = null;
                _client = null;
                MailExtractor.Release(ownedSession);
                ownedSession = null;
                return true;
            }
            catch (Exception error)
            {
                ExplorerFailure(error);
                return false;
            }
        }

        internal static async Task<bool> CanResumeStoppedSession(Task<bool> cleanup,int milliseconds)
        {
            if (cleanup == null) return true;
            using var stopTimer = new CancellationTokenSource();
            try
            {
                return await Task.WhenAny(cleanup,Task.Delay(milliseconds,stopTimer.Token)) == cleanup &&
                    await cleanup;
            }
            finally { stopTimer.Cancel(); }
        }

        private void QueueSessionResume(Office.IRibbonControl control)
        {
            if (resumeQueued || _ending != 0 || accessDenied) return;
            object context = null;
            try
            {
                context = control.Context;
                if (!(context is Outlook.Explorer explorer)) return;
                var handle = ExplorerWindowInterop.ExplorerHandle(explorer,outlookProcess);
                if (handle == IntPtr.Zero) return;
                resumeQueued = true;
                _outlookDispatcher.BeginInvoke(DispatcherPriority.Input,new Action(() => _ = ResumeSession(handle)));
            }
            catch (Exception error) { ExplorerFailure(error); }
            finally { MailExtractor.Release(context); }
        }

        private async Task ResumeSession(IntPtr handle)
        {
            try
            {
                if (!await CanResumeStoppedSession(exitSession,ExitBudgetMs))
                {
                    if (_ending == 0 && !accessDenied)
                        MessageBox.Show("背景程式仍在結束。請等候片刻，再開啟「搜尋郵件」。","OLS");
                    return;
                }
                if (_ending != 0 || accessDenied || InputFocusCoordinator.ForegroundRoot() != handle) return;

                _stop.Dispose();
                _stop = new CancellationTokenSource();
                _busy = false;
                sessionPaused = false;
                exitSession = null;
                InstallShortcut();
                InstallExplorerShells();

                // Attach the initiating window before the deferred enumeration of other Explorers.
                var explorer = Application.ActiveExplorer();
                try
                {
                    if (explorer != null && ExplorerWindowInterop.ExplorerHandle(explorer,outlookProcess) == handle)
                    {
                        AttachExplorer(explorer);
                        if (explorerHandles.TryGetValue(handle,out WindowShell window)) QueueOpen(window);
                    }
                }
                finally { MailExtractor.Release(explorer); }
            }
            catch (Exception error) { ExplorerFailure(error); }
            finally { resumeQueued = false; }
        }
    }
}
