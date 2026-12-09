using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Diagnostics;
using System.Windows;
using Keys = System.Windows.Forms.Keys;
using System.Windows.Threading;
using OLS.Storage;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    public partial class ThisAddIn
    {
        private static readonly Lazy<string> BenchmarkMode=new Lazy<string>(()=>
        {
            string root=System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookLocalSearch","Benchmarks");
            string marker=System.IO.Path.Combine(root,"next-session.txt");
            if(!System.IO.File.Exists(marker))return null;
            string id=System.IO.File.ReadAllText(marker).Trim();
            if(!Guid.TryParseExact(id,"N",out _) || !System.IO.File.Exists(System.IO.Path.Combine(root,id,"ready-50000")))
                throw new InvalidOperationException("Invalid benchmark generation.");
            System.IO.File.Delete(marker);
            return id;
        });
        private static string BenchmarkId=>BenchmarkMode.Value;
        private sealed class WindowShell
        {
            internal Outlook.Explorer Explorer;
            internal IntPtr Handle;
            internal ExplorerOverlay Ball;
            internal System.Windows.Controls.Border BallSurface;
            internal System.Windows.Controls.ContextMenu BallMenu;
            internal System.Windows.Controls.Border BallFilterBadge;
            internal HeaderArrows Arrows;
            internal NativeFolderView NativeView;
            internal FloatingSearchWindow Panel;
            internal SearchPane Search;
            internal FolderScopeWatcher Folders;
            internal Outlook.ExplorerEvents_10_ActivateEventHandler Activate;
            internal Outlook.ExplorerEvents_10_DeactivateEventHandler Deactivate;
            internal Outlook.ExplorerEvents_10_CloseEventHandler Close;
            internal Outlook.ExplorerEvents_10_FolderSwitchEventHandler FolderSwitch;
            internal Outlook.ExplorerEvents_10_ViewSwitchEventHandler ViewSwitch;
            internal Outlook.ExplorerEvents_10_SelectionChangeEventHandler SelectionChange;
            internal bool IsMail, Expanded, Opening, Closed, Minimized, NativeDialog, Dragging, GeometryDirty;
            internal bool CentralFilterBusy;
            internal MailSearchRequest CentralFollowRequest;
            internal bool CentralFollowCurrentFolder;
            internal FolderTarget CentralFollowTarget;
            internal string CentralFollowStatus;
            private int centralFollowRetries;
            internal long NavigateSequence, PendingFolderSequence, SelectionVersion, ViewVersion;
            internal CancellationTokenSource NavigationCancellation;
            internal NavigationInterruption NavigationStop;
            internal Task Navigation = Task.CompletedTask;
            internal readonly ViewportProbeGate ViewportProbe = new ViewportProbeGate();
            internal DispatcherOperation FilterRefresh;
            internal DispatcherOperation CentralRestore;
            internal DispatcherOperation CentralRecovery;
            internal CancellationTokenSource CentralImportCancellation, CentralCountCancellation;
            internal IDisposable CentralImportProgress;
            internal string PendingFolderStore, PendingFolderEntry;
            internal Point? Anchor;

            internal bool IsNavigationFolderSwitch(Func<string,string,bool> matches) => PendingFolderEntry != null &&
                PendingFolderSequence == NavigateSequence && matches(PendingFolderStore,PendingFolderEntry);

            internal void ArmCentralFollow(MailSearchRequest request, bool currentFolder)
            {
                CentralFollowRequest = request;
                CentralFollowCurrentFolder = currentFolder;
                CentralFollowTarget = null;
                centralFollowRetries = 0;
            }

            internal bool TrackCentralFolder(FolderTarget previous, FolderTarget next)
            {
                if (next != null && next.MatchesIdentity(previous)) return false;
                CentralFollowTarget = CentralFollowRequest != null && next?.IsMailFolder == true ? next : null;
                centralFollowRetries = 0;
                return true;
            }

            internal bool FinishCentralFollow(FolderTarget target, bool viewChanged)
            {
                if (target == null || !ReferenceEquals(CentralFollowTarget, target)) return false;
                if (viewChanged && centralFollowRetries < 2)
                {
                    centralFollowRetries++;
                    return true;
                }
                CentralFollowTarget = null;
                return false;
            }
        }

        private readonly Dictionary<Outlook.Explorer, WindowShell> windows = new Dictionary<Outlook.Explorer, WindowShell>();
        private readonly Dictionary<IntPtr, WindowShell> explorerHandles = new Dictionary<IntPtr, WindowShell>();
        private Outlook.Explorers explorers;
        private uint outlookProcess;
        private OutlookIndex index;
        private Outlook.NameSpace ownedSession;
        private ViewFilterJournal viewFilterJournal;
        private Task<WorkerConnection> connecting;
        private bool startupNoticeActive;

        private void AssignIndex(OutlookIndex current)
        {
            index = current;
            current.ProtectionPolicyChanged += ProtectionPolicyChanged;
        }

        private void ProtectionPolicyChanged()
        {
            if (_outlookDispatcher == null || _outlookDispatcher.HasShutdownStarted) return;
            var owner = index;
            void RestoreOwnedViews()
            {
                if (owner == null || !ReferenceEquals(index,owner) || accessDenied || sessionPaused || _ending != 0)
                    return;
                foreach (WindowShell shell in windows.Values.ToArray())
                {
                    StopCentralFilterFollow(shell);
                    CancelNavigation(shell);
                    if (shell.Closed || !shell.NativeView.HasOlsFilter) continue;
                    RunExplorerAction(() =>
                    {
                        RestoreCentralFilter(shell,quiet: true,allLayers: true);
                        QueueViewFilterRecovery(shell);
                    });
                    if (accessDenied) return;
                }
            }
            if (_outlookDispatcher.CheckAccess()) RestoreOwnedViews();
            else _outlookDispatcher.BeginInvoke(DispatcherPriority.Send,new Action(RestoreOwnedViews));
        }

        private async Task Connect(string profile)
        {
            var lifetime = _stop;
            var token = lifetime.Token;
            await GetWorkerClient(profile,token);
            token.ThrowIfCancellationRequested();
            _client = _client ?? new OLS.AddIn.WorkerTransport(
                callToken => GetWorkerClient(profile,callToken),token,unchecked((int)outlookProcess));
        }

        private async Task<OLS.Protocol.IMailSearchClient> GetWorkerClient(string profile,CancellationToken token)
        {
            if (!_outlookDispatcher.CheckAccess())
                return await _outlookDispatcher.InvokeAsync(() => GetWorkerClient(profile,token),
                    DispatcherPriority.Normal,token).Task.Unwrap().ConfigureAwait(false);

            token.ThrowIfCancellationRequested();
            if (sessionPaused || accessDenied || _ending != 0) throw new OperationCanceledException(token);
            if (connecting?.Status == TaskStatus.RanToCompletion && connecting.Result.Process.HasExited)
            {
                int exitCode = connecting.Result.Process.ExitCode;
                var exited = new System.IO.IOException("worker_exited");
                exited.Data["OlsWorkerExitCode"] = exitCode;
                exited.Data["OlsWorkerFailure"] = exitCode == 0 ? "None" :
                    WorkerStartupRecord.ClassifyFailure(exited,exitCode,false,false).ToString();
                PaneTiming.RecordSyncError(exited,false,"Worker.Exited",Thread.CurrentThread.ManagedThreadId);
                connecting.Result.Dispose();
                connecting = null;
            }
            var startupLifetime = _stop.Token;
            var attempt = connecting ?? (connecting = Task.Run(() => StartWorker(profile,startupLifetime)));
            try
            {
                if (!attempt.IsCompleted)
                {
                    var cancelled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                    using (token.Register(() => cancelled.TrySetResult(true)))
                        if (await Task.WhenAny(attempt,cancelled.Task) != attempt) token.ThrowIfCancellationRequested();
                }
                var ready = await attempt;
                token.ThrowIfCancellationRequested();
                return ready.Client;
            }
            catch
            {
                if (!sessionPaused && (attempt.IsFaulted || attempt.IsCanceled) && ReferenceEquals(attempt,connecting))
                    connecting = null;
                throw;
            }
        }

        private delegate IntPtr KeyCallback(int code, IntPtr key, IntPtr flags);
        [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr SetWindowsHookEx(int type, KeyCallback callback, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr key, IntPtr flags);
        [DllImport("user32.dll")] private static extern short GetKeyState(int key);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        private KeyCallback callback;
        private IntPtr hook;
        private ExplorerWindowInterop.WinEvent windowEvent;
        private readonly List<IntPtr> windowHooks = new List<IntPtr>();
        private DispatcherOperation refreshWindows;
        private DispatcherTimer geometryTimer;
        private string positionPath;
        private Point? rememberedPosition;

        private bool OutlookIsForeground() =>
            ExplorerWindowInterop.BelongsToProcess(InputFocusCoordinator.ForegroundRoot(), outlookProcess);

        private WindowShell ForegroundShell()
        {
            IntPtr front = InputFocusCoordinator.ForegroundRoot();
            if (explorerHandles.TryGetValue(front, out WindowShell window)) return window;
            return front == IntPtr.Zero ? null : windows.Values.FirstOrDefault(candidate =>
                (candidate.Panel?.Handle == front && ExplorerWindowInterop.OwnedBy(front, candidate.Handle)) ||
                (candidate.BallMenu?.IsOpen == true && PresentationSource.FromVisual(candidate.BallMenu) is System.Windows.Interop.HwndSource popup &&
                    popup.Handle == front));
        }

        private KeyCallback mouseCallback;
        private IntPtr mouseHook;
        private int activeNavigations;
        private IntPtr lastForegroundEvent;
        private WindowShell headerEventOwner, headerGestureOwner;

        private void YieldNavigationToUser(IntPtr handle, NavigationReason reason)
        {
            IntPtr root = ExplorerWindowInterop.GetAncestor(handle,2);
            if (!explorerHandles.TryGetValue(root,out WindowShell window) ||
                window.NavigationCancellation?.IsCancellationRequested != false) return;
            CancelNavigation(window, reason);
            long sequence = window.NavigateSequence;
            _outlookDispatcher.BeginInvoke(new Action(() =>
            {
                if (!window.Closed && window.NavigateSequence == sequence)
                    window.Search?.ShowNavigationStatus(null);
            }));
        }

        private void InstallShortcut()
        {
            mouseCallback = (code, message, data) =>
            {
                if (code == 0 && data != IntPtr.Zero)
                {
                    int kind = message.ToInt32();
                    if (kind == 0x0201 && explorerHandles.TryGetValue(lastForegroundEvent,out var headerOwner) &&
                        headerOwner.Arrows?.IsHeaderGesture(new Point(Marshal.ReadInt32(data),Marshal.ReadInt32(data,sizeof(int)))) == true)
                        headerGestureOwner = headerOwner;
                    if (kind == 0x0202 && headerGestureOwner != null)
                    {
                        if (!headerGestureOwner.Closed) headerGestureOwner.Arrows?.InvalidateGeometry();
                        headerGestureOwner = null;
                    }
                    // WH_MOUSE sees dequeued input. The direct SendMessageTimeout to
                    // OutlookGrid does not enqueue a wheel event.
                    if (kind == 0x020A || kind == 0x020E || kind == 0x0201 || kind == 0x0204 ||
                        kind == 0x0207 || kind == 0x00A1)
                    {
                        index?.NoteNativeInteraction();
                        if (Volatile.Read(ref activeNavigations) != 0)
                            YieldNavigationToUser(Marshal.ReadIntPtr(data,2*sizeof(int)), NavigationReason.user_mouse);
                        if (kind == 0x020E)
                            ForegroundShell()?.Arrows?.InvalidateGeometry();
                    }
                }
                return CallNextHookEx(mouseHook,code,message,data);
            };
            mouseHook = SetWindowsHookEx(7,mouseCallback,IntPtr.Zero,GetCurrentThreadId());
            callback = (code, key, flags) =>
            {
                if (code == 0 && (flags.ToInt64() & 0x80000000L) == 0)
                {
                    index?.NoteNativeInteraction();
                    var nativeKey = (Keys)key.ToInt32();
                    if (Volatile.Read(ref activeNavigations) != 0 && (nativeKey == Keys.PageUp || nativeKey == Keys.PageDown ||
                        nativeKey == Keys.Up || nativeKey == Keys.Down || nativeKey == Keys.Home || nativeKey == Keys.End))
                        YieldNavigationToUser(InputFocusCoordinator.GetFocus(), NavigationReason.user_key);
                }
                if (code == 0 && key.ToInt32() == (int)Keys.F && (flags.ToInt64() & 0x80000000L) == 0 &&
                    GetKeyState((int)Keys.ControlKey) < 0 && GetKeyState((int)Keys.Menu) < 0 &&
                    !accessDenied && _ending == 0)
                {
                    WindowShell window = ForegroundShell();
                    if (window?.IsMail == true && !window.NativeDialog)
                    {
                        if ((flags.ToInt64() & 0x40000000L) == 0) QueueOpen(window);
                        return new IntPtr(1);
                    }
                }
                return CallNextHookEx(hook, code, key, flags);
            };
            hook = SetWindowsHookEx(2, callback, IntPtr.Zero, GetCurrentThreadId());
        }

        private void InstallExplorerShells()
        {
            using (var process = Process.GetCurrentProcess()) outlookProcess = (uint)process.Id;
            explorers = Application.Explorers;
            explorers.NewExplorer += AttachExplorer;
            _outlookDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => RunExplorerAction(() =>
            {
                for (int i = 1; i <= explorers.Count; i++)
                {
                    var explorer = explorers[i];
                    try { AttachExplorer(explorer); }
                    finally { MailExtractor.Release(explorer); }
                }
            })));
            geometryTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(60) };
            geometryTimer.Tick += (_, __) => { geometryTimer.Stop(); QueueWindowRefresh(); };
            windowEvent = (_, kind, handle, objectId, childId, thread, time) =>
            {
                if (_ending != 0 || sessionPaused || accessDenied) return;
                if (kind == ExplorerWindowInterop.Foreground)
                {
                    if (lastForegroundEvent == handle) return;
                    bool wasTracked = TrackedForeground(lastForegroundEvent);
                    lastForegroundEvent = handle;
                    if (!wasTracked && !TrackedForeground(handle)) return;
                }
                if (kind != ExplorerWindowInterop.Foreground)
                {
                    if (!explorerHandles.TryGetValue(handle, out WindowShell owner))
                    {
                        // Include child header resize/reorder and horizontal scrolling. Owned overlay
                        // HWNDs have their own GA_ROOT and cannot trigger a refresh feedback loop.
                        if ((kind == ExplorerWindowInterop.Location || kind == 0x8004 || kind == 0x13) &&
                            (objectId == 0 || objectId == -4 || objectId == -6) &&
                            headerEventOwner?.Arrows?.AffectsHeader(handle,objectId) == true)
                            headerEventOwner.Arrows.InvalidateGeometry();
                        return;
                    }
                    if (kind == 0x13 || kind == 0x8004)
                    {
                        if (owner.Arrows?.AffectsHeader(handle,objectId) == true) owner.Arrows.InvalidateGeometry();
                        return;
                    }
                    if (objectId != 0 || childId != 0) return;
                    if (kind == ExplorerWindowInterop.MinimizeStart) owner.Minimized = true;
                    if (kind == ExplorerWindowInterop.MinimizeEnd) owner.Minimized = false;
                    if (kind == ExplorerWindowInterop.Location)
                    {
                        owner.GeometryDirty = true;
                        if (!geometryTimer.IsEnabled) geometryTimer.Start();
                        return;
                    }
                }
                QueueWindowRefresh();
            };
            // Foreground changes include switching to another process. Geometry events are Outlook-only.
            AddWindowHook(ExplorerWindowInterop.Foreground, ExplorerWindowInterop.Foreground, 0);
            AddWindowHook(ExplorerWindowInterop.MinimizeStart, ExplorerWindowInterop.MinimizeEnd, outlookProcess);
            AddWindowHook(ExplorerWindowInterop.Location, ExplorerWindowInterop.Location, outlookProcess);
            AddWindowHook(0x8004, 0x8004, outlookProcess); // EVENT_OBJECT_REORDER
            AddWindowHook(0x13, 0x13, outlookProcess); // EVENT_SYSTEM_SCROLLINGEND
        }

        private bool TrackedForeground(IntPtr handle) => handle != IntPtr.Zero &&
            (explorerHandles.ContainsKey(handle) || windows.Values.Any(window =>
                window.Panel?.Handle == handle || (window.BallMenu?.IsOpen == true &&
                PresentationSource.FromVisual(window.BallMenu) is System.Windows.Interop.HwndSource popup && popup.Handle == handle)));

        private void AddWindowHook(uint first, uint last, uint process)
        {
            IntPtr eventHook = ExplorerWindowInterop.SetWinEventHook(first, last, IntPtr.Zero, windowEvent, process, 0, 0);
            if (eventHook != IntPtr.Zero) windowHooks.Add(eventHook);
        }

        private void AttachExplorer(Outlook.Explorer explorer)
        {
            if (_ending != 0 || accessDenied || windows.ContainsKey(explorer)) return;
            // Take one RCW reference owned by this shell, independent of the caller's context.
            IntPtr unknown = Marshal.GetIUnknownForObject(explorer);
            WindowShell window;
            try { window = new WindowShell { Explorer = (Outlook.Explorer)Marshal.GetObjectForIUnknown(unknown) }; }
            finally { Marshal.Release(unknown); }
            window.Activate = () => RunExplorerAction(() => { BindExplorer(window); QueueWindowRefresh(); });
            window.Deactivate = QueueWindowRefresh;
            window.Close = () => { try { CloseWindow(window); } catch (Exception error) { ExplorerFailure(error); } };
            window.FolderSwitch = () => RunExplorerAction(() =>
            {
                bool locateSwitch = window.IsNavigationFolderSwitch((store,folder) => AtTargetFolder(window,store,folder));
                if (!locateSwitch)
                {
                    window.PendingFolderStore = window.PendingFolderEntry = null;
                    window.PendingFolderSequence = 0;
                    CancelNavigation(window, NavigationReason.folder_switch);
                }
                window.NativeView.Invalidate();
                window.Arrows?.ResetHeader();
                if (!locateSwitch && window.Folders != null)
                {
                    var previous = window.Search.ExplorerFolder;
                    var next = window.Folders.FolderSwitch();
                    window.IsMail = next?.IsMailFolder == true;
                    if (window.TrackCentralFolder(previous, next))
                    {
                        CancelCentralFilterProgress(window);
                        ReportCentralFilter(window, null);
                    }
                    QueueWindowRefresh();
                }
                else if (!locateSwitch) UpdateMailView(window);
                else
                {
                    window.CentralFollowTarget = null;
                    CancelCentralFilterProgress(window);
                }
                QueueViewFilterRecovery(window);
                QueueFilterActions(window);
            });
            // Outlook also fires this when it restores its own selection after a
            // folder change. Invalidate the UIA snapshot and let the STA recheck it.
            window.SelectionChange = () => Interlocked.Increment(ref window.SelectionVersion);
            window.ViewSwitch = () => RunExplorerAction(() =>
            {
                Interlocked.Increment(ref window.ViewVersion);
                if (!window.NativeView.ApplyingOlsFilter)
                {
                    CancelCentralFilterProgress(window);
                    QueueViewFilterRecovery(window);
                }
                window.NativeView.OnViewSwitch();
                window.Arrows?.ResetHeader();
                QueueFilterActions(window);
                QueueWindowRefresh();
            });
            if (ownedSession == null) ownedSession = Application.Session;
            if (viewFilterJournal == null) viewFilterJournal = new ViewFilterJournal(ProfileId(ownedSession.CurrentProfileName));
            window.NativeView = new NativeFolderView(explorer,
                (store, folder, name) => OtherExplorerUsesView(window, store, folder, name),
                message => window.Search?.ShowCentralFilterStatus(message), viewFilterJournal, ExplorerFailure);
            windows.Add(explorer, window);
            var events = (Outlook.ExplorerEvents_10_Event)explorer;
            events.Activate += window.Activate;
            events.Deactivate += window.Deactivate;
            events.Close += window.Close;
            events.FolderSwitch += window.FolderSwitch;
            events.SelectionChange += window.SelectionChange;
            events.ViewSwitch += window.ViewSwitch;
            RunExplorerAction(() =>
            {
                BindExplorer(window);
                QueueViewFilterRecovery(window);
            });
        }

        private void BindExplorer(WindowShell window)
        {
            if (window.Closed || window.Handle != IntPtr.Zero) return;
            IntPtr handle = ExplorerWindowInterop.ExplorerHandle(window.Explorer, outlookProcess);
            if (handle == IntPtr.Zero || explorerHandles.ContainsKey(handle)) return;
            window.Handle = handle;
            explorerHandles.Add(handle, window);
            LoadBallPosition();
            window.Anchor = rememberedPosition;
            UpdateMailView(window);
            window.Arrows = new HeaderArrows(handle, () => RunExplorerAction(() => ShowNativeFilter(window)), ExplorerFailure, window.ViewportProbe)
            {
                IsForeground = () => ForegroundShell() == window
            };
            window.Ball = CreateBall(window);
            QueueWindowRefresh();
        }

        private void UpdateMailView(WindowShell window)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = window.Explorer.CurrentFolder;
                window.IsMail = folder?.DefaultItemType == Outlook.OlItemType.olMailItem;
            }
            finally { MailExtractor.Release(folder); }
            QueueWindowRefresh();
        }

        private void QueueWindowRefresh()
        {
            if (_ending != 0 || sessionPaused || _outlookDispatcher.HasShutdownStarted || refreshWindows?.Status == DispatcherOperationStatus.Pending) return;
            refreshWindows = _outlookDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                refreshWindows = null;
                RunExplorerAction(RefreshWindows);
            }));
        }

        private void RefreshWindows()
        {
            WindowShell front = ForegroundShell();
            headerEventOwner = front;
            foreach (WindowShell window in windows.Values.ToArray())
            {
                if (window.Ball == null || window.Closed) continue;
                if (window.GeometryDirty)
                {
                    window.GeometryDirty = false;
                    window.Arrows.InvalidateGeometry();
                }
                bool ownedDialog = window.Panel?.IsVisible == true &&
                    ExplorerWindowInterop.OwnedBy(InputFocusCoordinator.ForegroundRoot(), window.Panel.Handle);
                // Keep the owner alive while its modal picker or the native filter is open.
                if (window.NativeDialog || ownedDialog)
                {
                    window.Arrows.Hide();
                    window.Ball.Hide();
                    continue;
                }

                bool visible = window == front && !window.Minimized && window.IsMail &&
                    ExplorerWindowInterop.IsWindowVisible(window.Handle) && !ExplorerWindowInterop.IsIconic(window.Handle);
                if (!visible)
                {
                    window.Arrows.Hide();
                    window.Ball.Hide();
                    if (window.Panel?.IsVisible == true)
                    {
                        CancelNavigation(window, NavigationReason.focus_lost);
                        window.Search.DeactivatePane();
                        window.Panel.Hide();
                    }
                    continue;
                }

                LayoutWindows(window);
                if (!window.Ball.IsVisible) window.Ball.Show();
                if (window.Expanded && window.Panel != null)
                {
                    if (!window.Panel.IsVisible) window.Panel.Show();
                    window.Search.ActivatePane();
                }
                TryFollowCentralFilter(window);
                window.Arrows.SetCovered(window.Panel?.IsVisible == true ? ExplorerWindowInterop.ClientArea(window.Panel.Handle) : Rect.Empty);
                window.Arrows.SetVisible(true);
            }
        }

        internal void OpenPane(Office.IRibbonControl control)
        {
            if (accessDenied)
            {
                ShowStartupDeniedNotice();
                return;
            }
            if (sessionPaused && !accessDenied && _ending == 0)
            {
                QueueSessionResume(control);
                return;
            }
            RunExplorerAction(() =>
            {
                if (!(control.Context is Outlook.Explorer explorer)) return;
                AttachExplorer(explorer);
                if (windows.TryGetValue(explorer, out WindowShell window))
                {
                    BindExplorer(window);
                    QueueOpen(window);
                }
            });
        }

        private void QueueOpen(WindowShell window) =>
            _outlookDispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => _ = OpenPaneCore(window)));

        private async Task OpenPaneCore(WindowShell window)
        {
            if (_ending != 0 || accessDenied || _busy || window.Closed || !window.IsMail ||
                window.Handle == IntPtr.Zero || ForegroundShell() != window || window.Opening || index?.Stopped == true) return;
            window.Opening = true;
            IntPtr originalFocus = InputFocusCoordinator.GetFocus();
            try
            {
                if (window.Search == null)
                {
                    if (ownedSession == null) ownedSession = Application.Session;
                    string profile = ownedSession.CurrentProfileName;
                    await Connect(profile);
                    if (_ending != 0 || accessDenied || window.Closed || ForegroundShell() != window) return;
                    if (index == null)
                        AssignIndex(BenchmarkId == null
                            ? new OutlookIndex(ownedSession, _client, ProfileId(profile), OutlookIsForeground)
                            : new OutlookIndex(_client));
                    CreateSearchPanel(window);
                }
                index.NoteInteractiveActivity();
                window.Expanded = true;
                RefreshWindows();
                UpdateFilterActions(window);
                if (originalFocus == InputFocusCoordinator.GetFocus() && ForegroundShell() == window)
                {
                    window.Panel.Activate();
                    window.Search.FocusInput();
                }
                index.StartOnOpen();
            }
            catch (OperationCanceledException) when (sessionPaused || window.Closed || _ending != 0) { }
            catch (Exception error)
            {
                ExplorerFailure(error);
                if (accessDenied)
                {
                    ShowStartupDeniedNotice();
                    return;
                }
                if (!sessionPaused && !window.Closed && !startupNoticeActive)
                {
                    startupNoticeActive = true;
                    try
                    {
                        if (Equals(error.Data["OlsStartupCanRetry"],true) && ownedSession != null)
                        {
                            if (System.Windows.MessageBox.Show("OLS 背景服務未能啟動。是否安全重試一次？", "OLS",
                                MessageBoxButton.YesNo, MessageBoxImage.Warning) == MessageBoxResult.Yes)
                            {
                                string profile = ownedSession.CurrentProfileName;
                                var status = CreateStartupRecoveryNotice(window.Handle);
                                try
                                {
                                    if (await Task.Run(() => PrepareStartupRetry(profile))) QueueOpen(window);
                                    else System.Windows.MessageBox.Show("仍有背景程序或啟動狀態已變更，請稍後再試。", "OLS");
                                }
                                catch (Exception retryError)
                                {
                                    ExplorerFailure(retryError);
                                    System.Windows.MessageBox.Show("OLS 恢復未完成。請檢查權限或使用相容安裝檔修復。", "OLS");
                                }
                                finally { status.Close(); }
                            }
                            return;
                        }
                        string message = error.Message == "worker_start_previous_busy" || error.Message == "worker_start_in_progress"
                            ? "等待舊 Worker 結束。索引可能仍在完成寫入，請稍候再按「搜尋郵件」。"
                            : error.Message == "worker_start_retryable"
                            ? "OLS 背景程式暫未就緒，稍後可再按「搜尋郵件」。"
                            : error.Message == "worker_start_not_safe_to_retry"
                            ? Equals(error.Data["OlsWorkerFailure"],"IndexIntegrity")
                                ? "本機索引或升級快照需要檢查。請使用相容版本修復，並保留原索引與金鑰。"
                                : "OLS 啟動已停止。請檢查存取權限、安裝完整性，或使用安裝程式修復後再重開 Outlook。"
                            : "搜尋窗格開啟失敗 " + error.HResult.ToString("X8");
                        System.Windows.MessageBox.Show(message, "OLS");
                    }
                    finally { startupNoticeActive = false; }
                }
            }
            finally { window.Opening = false; }
        }

        private void ShowStartupDeniedNotice()
        {
            if (startupNoticeActive || _ending != 0) return;
            startupNoticeActive = true;
            try
            {
                System.Windows.MessageBox.Show("OLS 因存取遭拒或原則限制，已停止本輪作業。請檢查權限與安全軟體；修復後正常重開 Outlook 再試。", "OLS",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally { startupNoticeActive = false; }
        }

        private static Window CreateStartupRecoveryNotice(IntPtr owner)
        {
            var status = new Window { Title = "OLS", Width = 320, Height = 100, ShowInTaskbar = false,
                ShowActivated = false, WindowStartupLocation = WindowStartupLocation.CenterOwner,
                ResizeMode = ResizeMode.NoResize, WindowStyle = WindowStyle.ToolWindow,
                Content = new System.Windows.Controls.TextBlock { Text = "正在安全恢復 OLS，請稍候…", Margin = new Thickness(18) } };
            new System.Windows.Interop.WindowInteropHelper(status).Owner = owner;
            status.Show();
            return status;
        }

        private void CreateSearchPanel(WindowShell window)
        {
            var pane = new SearchPane(_client, index, OpenMail, Probe);
            var panel = new FloatingSearchWindow(window.Handle, pane);
            FolderScopeWatcher folders = null;
            try
            {
                pane.BindFloatingInputHost(panel, window.Handle);
                pane.BindExplorerActions((card, click) => QueueNavigation(window, card, click),
                    () => CancelNavigation(window), () => RunExplorerAction(() => ShowNativeFilter(window)),
                    () => RunExplorerAction(() => ChangeNativeFilter(window, false)),
                    () => RunExplorerAction(() => ChangeNativeFilter(window, true)), () => CollapseSearch(window), ExitOlsForSession,
                    () => RunExplorerAction(() => QueueCentralFilter(window)),
                    () => RunExplorerAction(() => RequestCentralFilterRestore(window)),
                    () => QueueCentralFilterRestore(window));
                if (!index.Synthetic)
                {
                    folders = new FolderScopeWatcher(_outlookDispatcher, ownedSession, window.Explorer, index, pane, StopOnDenial);
                    string profileDirectory = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "OutlookLocalSearch", "Profiles", ProfileId(ownedSession.CurrentProfileName));
                    pane.BindFolderScopePreferences(profileDirectory, ResolveSavedFolder);
                    pane.BindFolderScope(folders.Current(), folders.Pick, folders.Watch);
                }
                panel.Activated += (_, __) => QueueWindowRefresh();
                panel.Deactivated += (_, __) => QueueWindowRefresh();
                panel.DpiChanged += (_, __) => QueueWindowRefresh();
                panel.Closing += (_, args) =>
                {
                    if (window.Closed) return;
                    args.Cancel = true;
                    _outlookDispatcher.BeginInvoke(new Action(() => CollapseSearch(window)));
                };
                window.Search = pane;
                window.Panel = panel;
                window.Folders = folders;
                if (window.NativeView.RecoveryPending) QueueViewFilterRecovery(window);
            }
            catch
            {
                folders?.Dispose();
                pane.Dispose();
                // Closing has only been attached after all potentially failing setup.
                panel.Close();
                throw;
            }
        }

        private void CollapseSearch(WindowShell window)
        {
            if (window.Closed || !window.Expanded) return;
            window.Expanded = false;
            CancelNavigation(window);
            window.Search?.DeactivatePane();
            window.Panel?.Hide();
            QueueCentralFilterRestore(window, stopFollowing: false);
            QueueWindowRefresh();
        }

        private FolderTarget ResolveSavedFolder(string store, string entry)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = MailExtractor.Read("NameSpace.GetFolderFromID.ScopePreference", () => ownedSession.GetFolderFromID(entry, store));
                return folder == null ? null : FolderScopeWatcher.Snapshot(folder, index).LastOrDefault();
            }
            catch (COMException error) when (error.ErrorCode == MailExtractor.NotFound || error.ErrorCode == OutlookIndex.InvalidReconcileEntryId)
            {
                return null;
            }
            finally { MailExtractor.Release(folder); }
        }

        private void RunExplorerAction(Action action)
        {
            if (accessDenied || sessionPaused || _ending != 0) return;
            try { action(); }
            catch (Exception error) { ExplorerFailure(error); }
        }

        private void ExplorerFailure(Exception error)
        {
            if (WorkerStartupRecord.IsAccessDenied(error))
            {
                StopOnDenial(error);
                return;
            }
            PaneTiming.RecordSyncError(error, false, "Outlook.ExplorerUi", System.Threading.Thread.CurrentThread.ManagedThreadId);
        }

        private void HideAfterDenial()
        {
            foreach (WindowShell window in windows.Values.ToArray())
            {
                StopCentralFilterFollow(window);
                CancelNavigation(window);
                window.Arrows?.Hide();
                window.Ball?.Hide();
                window.Search?.DeactivatePane();
                window.Panel?.Hide();
            }
        }

        private void CloseWindow(WindowShell window, bool restoreNativeView = true)
        {
            if (window.Closed) return;
            CancelCentralFilterProgress(window);
            CancelNavigation(window);
            try
            {
                if (restoreNativeView && !accessDenied && window.NativeView.HasOlsFilter)
                    RestoreCentralFilter(window, quiet: true, allowSharedRollback: true, allLayers: true);
            }
            catch (Exception error) { ExplorerFailure(error); }
            window.Closed = true;
            index?.SetPolicyExposure(window, false);
            window.FilterRefresh?.Abort();
            window.CentralRestore?.Abort();
            window.CentralRecovery?.Abort();
            windows.Remove(window.Explorer);
            explorerHandles.Remove(window.Handle);
            var events = (Outlook.ExplorerEvents_10_Event)window.Explorer;
            try
            {
                events.Activate -= window.Activate;
                events.Deactivate -= window.Deactivate;
                events.Close -= window.Close;
                events.FolderSwitch -= window.FolderSwitch;
                events.SelectionChange -= window.SelectionChange;
                events.ViewSwitch -= window.ViewSwitch;
            }
            finally
            {
                try
                {
                    window.Folders?.Dispose();
                    window.Search?.Dispose();
                    window.Panel?.Close();
                    window.Arrows?.Dispose();
                    if (window.BallMenu != null) window.BallMenu.IsOpen = false;
                    window.Ball?.Close();
                }
                finally { MailExtractor.Release(window.Explorer); window.Explorer = null; }
            }
        }

        private void EndPanes(bool restoreNativeView = true)
        {
            if (hook != IntPtr.Zero) { UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
            if (mouseHook != IntPtr.Zero) { UnhookWindowsHookEx(mouseHook); mouseHook = IntPtr.Zero; }
            foreach (IntPtr eventHook in windowHooks) ExplorerWindowInterop.UnhookWinEvent(eventHook);
            windowHooks.Clear();
            geometryTimer?.Stop();
            refreshWindows?.Abort();
            refreshWindows = null;
            if (explorers != null) explorers.NewExplorer -= AttachExplorer;
            foreach (WindowShell window in windows.Values.ToArray())
            {
                try { CloseWindow(window, restoreNativeView); }
                catch (Exception error) { ExplorerFailure(error); }
            }
            if (index != null)
            {
                index.ProtectionPolicyChanged -= ProtectionPolicyChanged;
                index.Dispose();
            }
            MailExtractor.Release(explorers);
            explorers = null;
        }

        private void OpenMail(SearchCard card)
        {
            if(index.Synthetic || index.Stopped || !index.Active.Contains(card.StoreId) ||
                index.IsFolderExcluded(card.StoreId, card.FolderPath))return;
            object opened=null;
            object parent=null;
            void Unconfirmed()
            {
                card.LocationPending=true;
                index.PublishLocationStatus(card.StoreId,new[]{card.EntryId},true);
                MessageBox.Show("位置待確認，暫時無法開啟原信。","OLS");
            }
            try
            {
                opened=MailExtractor.Read("NameSpace.GetItemFromID.Open",()=>ownedSession.GetItemFromID(card.EntryId,card.StoreId));
                if (!(opened is Outlook.MailItem mail)) { Unconfirmed(); return; }
                string entry=MailExtractor.Read("MailItem.EntryID.Open",()=>mail.EntryID);
                if (string.IsNullOrEmpty(entry) || (entry!=card.EntryId &&
                    !MailExtractor.Read("NameSpace.CompareEntryIDs.Open",()=>ownedSession.CompareEntryIDs(entry,card.EntryId))))
                { Unconfirmed(); return; }
                parent=MailExtractor.Read("MailItem.Parent.Open",()=>mail.Parent);
                if (!(parent is Outlook.MAPIFolder folder) ||
                    MailExtractor.Read("Folder.StoreID.Open",()=>folder.StoreID)!=card.StoreId ||
                    index.IsFolderExcluded(card.StoreId,MailExtractor.Read("Folder.FolderPath.Open",()=>folder.FolderPath)))
                { Unconfirmed(); return; }
                MailExtractor.Read("MailItem.Display",()=>{mail.Display(false);return true;});
            }
            catch(COMException ex) when(ex.ErrorCode==MailExtractor.NotFound || ex.ErrorCode==OutlookIndex.InvalidReconcileEntryId)
            { Unconfirmed(); }
            catch(Exception ex){index.Failure(ex);}
            finally {MailExtractor.Release(parent);MailExtractor.Release(opened);}
        }
    }
}
