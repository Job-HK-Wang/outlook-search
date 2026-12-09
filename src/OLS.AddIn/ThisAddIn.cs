using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Threading;
using Microsoft.Win32;
using OLS.Core;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;
using OLS.Protocol;

namespace OLS.AddIn
{
    public partial class ThisAddIn
    {
        private CancellationTokenSource _stop;
        private Dispatcher _outlookDispatcher;
        private IMailSearchClient _client;
        private Office.IRibbonUI headerRibbon;
        internal void SetHeaderRibbon(Office.IRibbonUI ribbon) => headerRibbon = ribbon;
        private bool _busy,accessDenied;
        private void StopOnDenial(Exception error)
        {
            if (accessDenied) return;
            accessDenied=true;_stop.Cancel();
            HideAfterDenial();
            if(index!=null) index.Failure(error);else PaneTiming.RecordDenial(error);
        }
        private int _ending;
        private long _startupMs;

        private void InternalStartup()
        {
            Startup += (_,__) => {
                var startup = Stopwatch.StartNew();
                _outlookDispatcher = Dispatcher.CurrentDispatcher;
                _stop = new CancellationTokenSource();
                ((Outlook.ApplicationEvents_11_Event)Application).Quit += End;
                SystemEvents.SessionEnding += SessionEnding;
                InstallShortcut();
                RunExplorerAction(InstallExplorerShells);
                _startupMs = startup.ElapsedMilliseconds;
            };
            Shutdown += (_,__) => End();
        }
        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject() => new ProbeRibbon(this);
        private void SessionEnding(object sender,SessionEndingEventArgs args) => End();
        private void End()
        {
            if (_outlookDispatcher != null && !_outlookDispatcher.CheckAccess())
            {
                if (!_outlookDispatcher.HasShutdownStarted)
                    _outlookDispatcher.BeginInvoke(DispatcherPriority.Send, new Action(End));
                return;
            }
            if (Interlocked.Exchange(ref _ending,1) != 0) return;
            SystemEvents.SessionEnding -= SessionEnding;
            // The Worker also monitors the Outlook process for shutdown during startup or a pipe failure.
            var attempt = connecting;
            if (!sessionPaused && attempt?.Status == TaskStatus.RanToCompletion)
                _ = Task.Run(async () =>
                {
                    try { await RequestWorkerShutdown(attempt.Result,150).ConfigureAwait(false); }
                    catch (Exception) { }
                });
            try
            {
                _stop?.Cancel();
                EndPanes();
            }
            catch (Exception error)
            {
                PaneTiming.RecordSyncError(error, MailExtractor.Denied(error.HResult), "Outlook.Shutdown",
                    Thread.CurrentThread.ManagedThreadId);
            }
        }

        internal void Probe()
        {
            if (_outlookDispatcher == null || _outlookDispatcher.HasShutdownStarted) return;
            _outlookDispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(ProbeOnUi));
        }

        private async void ProbeOnUi()
        {
            var lifetime = _stop;
            if (accessDenied || sessionPaused || _busy || _ending != 0 || BenchmarkId!=null || index?.Stopped==true) return;
            _busy=true;
            var elapsed=Stopwatch.StartNew();
            Outlook.NameSpace session=null;
            try
            {
                session=Application.Session;
                if (_client == null)
                {
                    string profile=session.CurrentProfileName;
                    await Connect(profile);
                }
                if (_ending != 0 || lifetime.IsCancellationRequested || index?.Stopped == true) return;
                if(index!=null)await index.PauseForProbe();
                if (_ending != 0 || lifetime.IsCancellationRequested || index?.Stopped == true) return;
                string report=await new InboxProbe(_client,StopOnDenial,(store,entries)=>index?.Revoke(store,entries)).Run(session,elapsed,_startupMs,lifetime.Token);
                if (_ending == 0 && !lifetime.IsCancellationRequested) MessageBox.Show(report,"OLS 本機探測");
            }
            catch (Exception error) when (WorkerStartupRecord.IsAccessDenied(error))
            {
                StopOnDenial(error);
                if (_ending == 0) MessageBox.Show("使用者拒絕或原則攔截存取，探測已中止。","OLS 本機探測");
            }
            catch (Exception error)
            {
                if (_ending == 0 && !lifetime.IsCancellationRequested) MessageBox.Show("探測已停止。錯誤碼 "+error.HResult.ToString("X8"),"OLS 本機探測");
            }
            finally { MailExtractor.Release(session); if (ReferenceEquals(_stop,lifetime)) { _busy=false;if(_ending==0 && !sessionPaused)index?.ResumeAfterProbe(); } }
        }

        private static string ProfileId(string name)
        {
            using var sha=SHA256.Create();
            return new Guid(sha.ComputeHash(Encoding.UTF8.GetBytes(name)).Take(16).ToArray()).ToString("N");
        }
        private sealed class WorkerConnection : IDisposable
        {
            internal readonly Process Process;
            internal readonly PipeMailSearchClient Client;
            internal WorkerConnection(Process process, PipeMailSearchClient client)
            {
                Process = process;
                Client = client;
            }
            public void Dispose() => Process.Dispose();
        }

        private static WorkerConnection StartWorker(string profileName, CancellationToken lifetime)
        {
            var assembly=typeof(ThisAddIn).Assembly;
            string baseDir=Path.GetDirectoryName(new Uri(assembly.CodeBase).LocalPath);
            string folder=Path.Combine(baseDir,"Worker");
            using var hashing=SHA256.Create();
            string profile=BenchmarkId??ProfileId(profileName);
            using (var input=assembly.GetManifestResourceStream("OLS.Worker.Hashes"))
            using (var pins=new StreamReader(input))
            {
                string row;
                while ((row=pins.ReadLine())!=null)
                {
                    lifetime.ThrowIfCancellationRequested();
                    string name=row.Substring(65);
                    using var file=File.OpenRead(Path.Combine(folder,name));
                    if (!string.Equals(BitConverter.ToString(hashing.ComputeHash(file)).Replace("-",""),row.Substring(0,64),StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("install_damaged");
                }
            }
            string exe=Path.Combine(folder,"OLS.Worker.exe");
            string state=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookLocalSearch","Runtime");
            Directory.CreateDirectory(state);
            Guid build = assembly.ManifestModule.ModuleVersionId;
            string marker = Path.Combine(state, "startup-"+profile+".json");
            return StartWorkerLocked(exe,marker,profile,build,lifetime,StartProcess,VerifyStartupHandshake);
        }

        private static Process StartProcess(string exe, string profile, int hostPid) =>
            Process.Start(new ProcessStartInfo(exe,profile+" "+hostPid+(BenchmarkId==null?"":" --pane-benchmark"))
                {UseShellExecute=false,CreateNoWindow=true});

        private static WorkerConnection StartWorkerLocked(string exe, string marker, string profile, Guid build,
            CancellationToken lifetime, Func<string,string,int,Process> launchProcess,
            Func<Process,PipeMailSearchClient,int,bool,CancellationToken,WorkerHello> handshake)
        {
            using var launch = LockWorkerStartup(marker + ".lock",lifetime);
            using var host = Process.GetCurrentProcess();
            long hostStart = host.StartTime.ToUniversalTime().Ticks;
            string hostName = host.ProcessName;
            string workerName = Path.GetFileNameWithoutExtension(exe);
            var previous = WorkerStartupRecord.ReadForStartup(marker,
                () => !WorkerStartupRecord.WorkerExistsInSession(host.SessionId) && WriterLocksReleased(profile));
            if (previous == null)
                CheckLegacyWorkerMarker(Path.Combine(Path.GetDirectoryName(marker),build.ToString("N")+".json"),host.SessionId);

            for (int attempt = 0; ; attempt++)
            {
                lifetime.ThrowIfCancellationRequested();
                Process worker = null;
                PipeMailSearchClient client = null;
                bool verified = false;
                bool duringHandshake = false;
                var record = previous != null && previous.CanResume(host.Id,hostStart,host.SessionId,build)
                    ? previous : null;
                if (record != null) worker = record.OpenRecordedWorker(exe);
                bool resuming = worker != null;
                if (!resuming)
                {
                    if (previous != null)
                    {
                        bool shutdownSent = false;
                        bool oldHostGone = (previous.HostPid != host.Id || previous.HostStartUtcTicks != hostStart ||
                            previous.Session != host.SessionId) &&
                            WorkerStartupRecord.IsRecordedProcessGone(hostName,previous.HostPid,previous.HostStartUtcTicks,previous.Session);
                        try { WaitForPriorWorker(() =>
                        {
                            var block = previous.LaunchBlock(host.Id,hostStart,host.SessionId,build,
                            (pid,started,session) => WorkerStartupRecord.IsRecordedProcessGone(workerName,pid,started,session),
                            (pid,started,session) => WorkerStartupRecord.IsRecordedProcessGone(hostName,pid,started,session),
                            () => WorkerStartupRecord.WorkerExistsInSession(previous.Session));
                            if (block == WorkerLaunchBlock.PreviousWorker && oldHostGone && !shutdownSent)
                            {
                                shutdownSent = true;
                                RequestPriorWorkerShutdown(previous,exe,profile,lifetime);
                            }
                            return block == WorkerLaunchBlock.None && !WriterLocksReleased(profile)
                                ? WorkerLaunchBlock.PreviousWorker : block;
                        }, lifetime); }
                        catch (Exception error)
                        {
                            AttachStartupFailure(error, previous);
                            throw;
                        }
                    }
                    record = new WorkerStartupRecord { Build=build, Phase=WorkerStartupPhase.Starting,
                        Session=host.SessionId, HostPid=host.Id, HostStartUtcTicks=hostStart,
                        StartupAttempts=(previous?.HostPid == host.Id && previous.HostStartUtcTicks == hostStart ? previous.StartupAttempts : 0) + 1,
                        ManualRetryUsed=previous?.HostPid == host.Id && previous.HostStartUtcTicks == hostStart && previous.ManualRetryUsed };
                    record.Write(marker);
                }
                try
                {
                    if (!resuming)
                    {
                        worker = launchProcess(exe,profile,host.Id);
                        if (worker == null) throw new InvalidOperationException("worker_start_failed");
                        long workerStart = worker.StartTime.ToUniversalTime().Ticks;
                        record.WorkerPid = worker.Id;
                        record.WorkerStartUtcTicks = workerStart;
                        record.Write(marker);
                    }
                    client = new PipeMailSearchClient(PipeNames.ForWorker(WindowsIdentity.GetCurrent().User.Value,
                        host.SessionId,profile,worker.Id),worker.Id);
                    duringHandshake = true;
                    var hello = handshake(worker,client,host.Id,resuming,lifetime);
                    duringHandshake = false;
                    verified = true;
                    lifetime.ThrowIfCancellationRequested();
                    record.IdleReaderCacheKiB = hello.ConfiguredIdleReaderCacheKiB;
                    record.IdleWorkingSetTrimRequested = hello.IdleWorkingSetTrimRequested;
                    record.Phase = WorkerStartupPhase.Ready;
                    record.Failure = WorkerStartupFailure.None;
                    record.Write(marker);
                    var connected = new WorkerConnection(worker,client);
                    worker = null;
                    return connected;
                }
                catch (Exception error)
                {
                    // A cancelled wait does not establish that a child process stopped.
                    if (verified && worker != null && !worker.HasExited)
                    {
                        try { RequestWorkerShutdown(new WorkerConnection(worker,client),150).GetAwaiter().GetResult(); }
                        catch (Exception) { /* The attempt remains tied to its child process. */ }
                    }
                    int? exitCode = worker != null && worker.HasExited ? worker.ExitCode : (int?)null;
                    var failure = WorkerStartupRecord.ClassifyFailure(error,exitCode,duringHandshake,lifetime.IsCancellationRequested);
                    bool denied = failure == WorkerStartupFailure.AccessDenied;
                    bool retry = WorkerStartupRecord.IsTransient(failure);
                    record.Failure = failure;
                    record.LastExitCode = exitCode;
                    record.FailureUtcTicks = DateTime.UtcNow.Ticks;
                    record.Phase = retry || failure == WorkerStartupFailure.Cancelled
                        ? WorkerStartupPhase.Retriable : WorkerStartupPhase.Blocked;
                    if (worker != null && record.WorkerPid == 0 &&
                        (retry || failure == WorkerStartupFailure.Cancelled))
                        record.Phase = WorkerStartupPhase.Starting;
                    try { record.Write(marker); }
                    catch (IOException) when (denied) { /* Preserve the security failure. */ }
                    catch (UnauthorizedAccessException) when (denied) { }
                    AttachStartupFailure(error,record);
                    string diagnosticDirectory = Path.GetDirectoryName(marker);
                    string runtimeDirectory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "OutlookLocalSearch","Runtime");
                    if (string.Equals(diagnosticDirectory,runtimeDirectory,StringComparison.OrdinalIgnoreCase))
                        diagnosticDirectory = PaneTiming.DiagnosticsPath;
                    PaneTiming.RecordSyncError(error,denied,"WorkerStartup.Failed",Thread.CurrentThread.ManagedThreadId,diagnosticDirectory);
                    // Preserve the operation, failure classification and diagnostic
                    // identity on the original exception through the UI boundary.
                    if (denied) throw;
                    lifetime.ThrowIfCancellationRequested();
                    if (!retry) throw;
                    if (attempt != 0) throw new TimeoutException("worker_start_retryable",error);
                    previous = record;
                    if (lifetime.WaitHandle.WaitOne(150)) lifetime.ThrowIfCancellationRequested();
                }
                finally { worker?.Dispose(); }
            }
        }

        private static void AttachStartupFailure(Exception error, WorkerStartupRecord record)
        {
            error.Data["OlsWorkerFailure"] = record.Failure.ToString();
            if (record.LastExitCode.HasValue) error.Data["OlsWorkerExitCode"] = record.LastExitCode.Value;
            error.Data["OlsStartupCanRetry"] = record.Phase == WorkerStartupPhase.Blocked &&
                !record.ManualRetryUsed && WorkerStartupRecord.CanRecover(record.Failure);
        }

        private static bool WriterLocksReleased(string profile)
        {
            string directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OutlookLocalSearch",BenchmarkId == null ? "Profiles" : "Benchmarks",profile);
            return WriterLocksReleasedInDirectory(directory);
        }

        private static bool WriterLocksReleasedInDirectory(string directory)
        {
            foreach (string name in new[] { "writer-session.lock", "open_gate.lock" })
            {
                string path = Path.Combine(directory,name);
                try
                {
                    WorkerStartupRecord.VerifyLockPath(path);
                    using var handle = new FileStream(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None);
                }
                catch (FileNotFoundException) { }
                catch (DirectoryNotFoundException) { }
                catch (IOException) { return false; }
                catch (UnauthorizedAccessException) { return false; }
            }
            return true;
        }

        private static void RequestPriorWorkerShutdown(WorkerStartupRecord record,string exe,string profile,CancellationToken lifetime)
        {
            Process prior;
            try { prior = record.OpenRecordedWorker(exe); }
            catch (UnauthorizedAccessException) { return; } // A different signed version is only waited for.
            catch (Win32Exception) { return; } // Cannot verify ownership; wait without sending anything.
            catch (InvalidOperationException) { return; } // The recorded process may already be exiting.
            using (prior)
            {
                if (prior == null) return;
                var client = new PipeMailSearchClient(PipeNames.ForWorker(WindowsIdentity.GetCurrent().User.Value,
                    record.Session,profile,prior.Id),prior.Id);
                using var deadline = CancellationTokenSource.CreateLinkedTokenSource(lifetime);
                deadline.CancelAfter(150);
                TryPriorWorkerShutdown(() => client.CallAsync<EmptyArgs,bool>("Shutdown",new EmptyArgs(),deadline.Token)
                    .GetAwaiter().GetResult(),lifetime);
            }
        }

        private static void TryPriorWorkerShutdown(Action request,CancellationToken lifetime)
        {
            lifetime.ThrowIfCancellationRequested();
            try { request(); }
            catch (Exception error) when (error is OperationCanceledException || error is TimeoutException ||
                error is IOException || error is PipeRpcException || error is InvalidOperationException ||
                error is UnauthorizedAccessException)
            {
                // This best-effort request never establishes trust in the peer or
                // ownership of the index. The caller must still wait for both.
                lifetime.ThrowIfCancellationRequested();
            }
        }

        private static bool PrepareStartupRetry(string profileName)
        {
            var assembly = typeof(ThisAddIn).Assembly;
            string profile = BenchmarkId ?? ProfileId(profileName);
            string marker = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OutlookLocalSearch","Runtime","startup-"+profile+".json");
            using var startupLock = LockWorkerStartup(marker+".lock",CancellationToken.None);
            using var host = Process.GetCurrentProcess();
            var record = WorkerStartupRecord.Read(marker);
            if (record == null || !WriterLocksReleased(profile) || !record.AuthorizeManualRetry(host.Id,
                host.StartTime.ToUniversalTime().Ticks,host.SessionId,assembly.ManifestModule.ModuleVersionId,
                () => record.WorkerPid == 0 || WorkerStartupRecord.IsRecordedProcessGone("OLS.Worker",record.WorkerPid,
                    record.WorkerStartUtcTicks,record.Session), () => WorkerStartupRecord.WorkerExistsInSession(host.SessionId))) return false;
            record.Write(marker);
            return true;
        }

        internal static void WaitForPriorWorker(Func<WorkerLaunchBlock> check, CancellationToken lifetime)
        {
            var budget = Stopwatch.StartNew();
            for (;;)
            {
                lifetime.ThrowIfCancellationRequested();
                WorkerLaunchBlock block = check();
                if (block == WorkerLaunchBlock.None) return;
                if (block == WorkerLaunchBlock.HardFailure)
                    throw new InvalidOperationException("worker_start_not_safe_to_retry")
                    { Data = { ["OlsOutlookOperation"] = "WorkerStartup.HardFailure" } };
                if (budget.ElapsedMilliseconds >= 1500)
                    throw new TimeoutException("worker_start_previous_busy")
                    { Data = { ["OlsOutlookOperation"] = "WorkerStartup." + block } };
                if (lifetime.WaitHandle.WaitOne(100)) lifetime.ThrowIfCancellationRequested();
            }
        }

        private static WorkerHello VerifyStartupHandshake(Process worker, PipeMailSearchClient client, int hostId,
            bool resuming, CancellationToken lifetime)
        {
            using var startup = CancellationTokenSource.CreateLinkedTokenSource(lifetime);
            startup.CancelAfter(resuming ? 3000 : 120000);
            // The event can already be queued when we detach it at the end of the handshake.
            EventHandler exited = (_,__) =>
            {
                try { startup.Cancel(); }
                catch (ObjectDisposedException) { }
            };
            worker.EnableRaisingEvents = true;
            worker.Exited += exited;
            try
            {
                if (worker.HasExited) startup.Cancel();
                startup.Token.ThrowIfCancellationRequested();
                var hello = client.CallAsync<EmptyArgs,WorkerHello>("Handshake",new EmptyArgs(),startup.Token)
                    .GetAwaiter().GetResult();
                if (hello?.OutlookPid != hostId || hello.Version != 1 ||
                    hello.LabelPolicyVersion != MailLabelPolicySnapshot.ProtocolVersion)
                    throw new UnauthorizedAccessException("worker_handshake_mismatch");
                return hello;
            }
            finally { worker.Exited -= exited; }
        }

        private static FileStream LockWorkerStartup(string path, CancellationToken lifetime)
        {
            var budget = Stopwatch.StartNew();
            while (true)
            {
                lifetime.ThrowIfCancellationRequested();
                try
                {
                    WorkerStartupRecord.VerifyLockPath(path);
                    return new FileStream(path,FileMode.OpenOrCreate,FileAccess.ReadWrite,FileShare.None);
                }
                catch (IOException error) when ((error.HResult & 0xffff) == 32 || (error.HResult & 0xffff) == 33)
                {
                    if (budget.ElapsedMilliseconds >= 2000) throw new TimeoutException("worker_start_in_progress");
                    if (lifetime.WaitHandle.WaitOne(25)) lifetime.ThrowIfCancellationRequested();
                }
            }
        }

        private static void CheckLegacyWorkerMarker(string path,int session)
        {
            string value;
            try
            {
                if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidDataException("startup_record_invalid");
                using var file = new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
                if (file.Length > 128) throw new InvalidDataException("startup_record_invalid");
                using var reader = new StreamReader(file);
                value = reader.ReadToEnd();
            }
            catch (FileNotFoundException) { return; }
            if (value == "{\"mode\":\"worker\"}") return;
            if (value == "{\"mode\":\"checking\"}" && !WorkerStartupRecord.WorkerExistsInSession(session)) return;
            throw new InvalidOperationException("worker_start_not_safe_to_retry");
        }
    }

    public sealed class WorkerHello
    {
        public int Version {get;set;}
        public int LabelPolicyVersion {get;set;}
        public int OutlookPid {get;set;}
        public int ConfiguredIdleReaderCacheKiB {get;set;}
        public bool IdleWorkingSetTrimRequested {get;set;}
    }

    [ComVisible(true),ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class ProbeRibbon : Office.IRibbonExtensibility
    {
        private readonly ThisAddIn _addin;
        internal ProbeRibbon(ThisAddIn addin) { _addin=addin; }
        public string GetCustomUI(string id)
        {
            const string ns="<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>";
            string Commands(string prefix) =>
                "<button id='"+prefix+"Index' label='加入／更新 OLS 索引' onAction='IndexSelectedMail'/>"+
                "<button id='"+prefix+"Revoke' label='撤銷單封核准' onAction='RevokeSelectedMail'/>"+
                "<button id='"+prefix+"Status' label='檢視 OLS 索引狀態' onAction='InspectSelectedMail'/>";
            string Menu(string builtIn,string prefix) => "<contextMenu idMso='"+builtIn+"'><menu id='"+prefix+
                "Menu' label='本機搜尋 (OLS)'>"+Commands(prefix)+"</menu></contextMenu>";
            string HeaderMenu(string builtIn, string prefix) => "<contextMenu idMso='" + builtIn + "'>" +
                "<button idMso='FilterView' insertBeforeMso='CurrentViewSettings'/>" +
                "<button id='" + prefix + "Clear' label='清除篩選' getVisible='CanClearHeaderFilter' onAction='ClearHeaderFilter' insertBeforeMso='CurrentViewSettings'/>" +
                "<button id='" + prefix + "Restore' label='還原篩選' getVisible='CanRestoreHeaderFilter' onAction='RestoreHeaderFilter' insertBeforeMso='CurrentViewSettings'/>" +
                "</contextMenu>";
            if(id=="Microsoft.Outlook.Mail.Read")return ns+"<ribbon><tabs><tab idMso='TabReadMessage'><group id='olsRead' label='本機搜尋 (OLS)'>"+
                Commands("olsRead")+"</group></tab></tabs></ribbon></customUI>";
            if(id!="Microsoft.Outlook.Explorer")return null;
            return ns.Replace(">", " onLoad='HeaderRibbonLoaded'>")+"<ribbon><tabs><tab idMso='TabMail'><group id='olsProbe' label='本機搜尋'><button id='openSearch' label='搜尋郵件' size='large' getImage='SearchIcon' onAction='ShowSearch'/></group></tab></tabs></ribbon><contextMenus>"+
                Menu("ContextMenuMailItem","olsMail")+Menu("ContextMenuMultipleItems","olsSelection")+
                HeaderMenu("ContextMenuTableViewColumn", "olsColumn")+HeaderMenu("ContextMenuFilterAndArrangement", "olsArrangement")+
                "</contextMenus></customUI>";
        }
        public void IndexSelectedMail(Office.IRibbonControl control) => _addin.ManageMail(control,ManualCommand.Index);
        public void RevokeSelectedMail(Office.IRibbonControl control) => _addin.ManageMail(control,ManualCommand.Revoke);
        public void InspectSelectedMail(Office.IRibbonControl control) => _addin.ManageMail(control,ManualCommand.Status);
        private readonly Lazy<stdole.IPictureDisp> icon=new Lazy<stdole.IPictureDisp>(RibbonPicture.Load);
        public stdole.IPictureDisp SearchIcon(Office.IRibbonControl control) => icon.Value;

        private sealed class RibbonPicture : AxHost
        {
            private RibbonPicture() : base("") { }
            internal static stdole.IPictureDisp Load()
            {
                using var stream=typeof(ProbeRibbon).Assembly.GetManifestResourceStream("OLS.Ribbon.Bitmap");
                using var bitmap=new System.Drawing.Bitmap(stream);
                return (stdole.IPictureDisp)GetIPictureDispFromPicture(bitmap);
            }
        }
        public void ShowSearch(Office.IRibbonControl control) => _addin.OpenPane(control);
        public void HeaderRibbonLoaded(Office.IRibbonUI ribbon) => _addin.SetHeaderRibbon(ribbon);
        public bool CanClearHeaderFilter(Office.IRibbonControl control) => _addin.HeaderFilterActions().CanClear;
        public bool CanRestoreHeaderFilter(Office.IRibbonControl control) => _addin.HeaderFilterActions().CanRestore;
        public void ClearHeaderFilter(Office.IRibbonControl control) => _addin.ChangeHeaderFilter(false);
        public void RestoreHeaderFilter(Office.IRibbonControl control) => _addin.ChangeHeaderFilter(true);

    }
}
