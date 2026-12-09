using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OLS.Storage;
using Forms = System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    public partial class ThisAddIn
    {
        private void LoadBallPosition()
        {
            if (positionPath != null) return;
            if (ownedSession == null) ownedSession = Application.Session;
            positionPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OutlookLocalSearch", "Profiles", ProfileId(ownedSession.CurrentProfileName), "floating-search-position.txt");
            try
            {
                if (!File.Exists(positionPath)) return;
                string[] parts = File.ReadAllText(positionPath).Split(' ');
                if (parts.Length == 2 && double.TryParse(parts[0], NumberStyles.Float, CultureInfo.InvariantCulture, out double x) &&
                    double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double y) &&
                    x >= 0 && x <= 1 && y >= 0 && y <= 1)
                    rememberedPosition = new Point(x, y);
            }
            catch (IOException error) { ExplorerFailure(error); }
            catch (UnauthorizedAccessException) { /* Position settings are optional. */ }
        }

        private void StoreBallPosition(Point anchor)
        {
            rememberedPosition = anchor;
            if (positionPath == null) return;
            string temp = positionPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(positionPath));
                File.WriteAllText(temp, string.Format(CultureInfo.InvariantCulture, "{0:R} {1:R}", anchor.X, anchor.Y));
                if (File.Exists(positionPath)) File.Replace(temp, positionPath, null);
                else File.Move(temp, positionPath);
            }
            catch (IOException error) { ExplorerFailure(error); }
            catch (UnauthorizedAccessException) { /* Position settings are optional. */ }
            finally
            {
                try { File.Delete(temp); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

        private ExplorerOverlay CreateBall(WindowShell window)
        {
            var icon = new Image { Width = 28, Height = 28 };
            using (Stream stream = typeof(ThisAddIn).Assembly.GetManifestResourceStream("OLS.Ribbon.Icon"))
            {
                var frames = BitmapDecoder.Create(stream, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
                icon.Source = frames.Frames.OrderBy(frame => Math.Abs(frame.PixelWidth - 48)).First();
            }
            var surface = new Grid();
            surface.Children.Add(icon);
            window.BallFilterBadge = new Border
            {
                Width = 10, Height = 10, CornerRadius = new CornerRadius(5), Background = Brushes.Goldenrod,
                BorderBrush = Brushes.White, BorderThickness = new Thickness(1), HorizontalAlignment = HorizontalAlignment.Right,
                VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0, 2, 2, 0),
                Visibility = Visibility.Collapsed, IsHitTestVisible = false
            };
            surface.Children.Add(window.BallFilterBadge);
            var ball = new Border
            {
                Background = new SolidColorBrush(Color.FromRgb(237, 247, 255)), BorderBrush = Brushes.SteelBlue,
                BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(20), Child = surface,
                ToolTip = "OLS 搜尋郵件（拖曳移動）", Cursor = Cursors.Hand
            };
            window.BallSurface = ball;
            var overlay = new ExplorerOverlay(window.Handle, ball) { Opacity = 0.6 };
            overlay.DpiChanged += (_, __) => QueueWindowRefresh();
            ball.MouseEnter += (_, __) => overlay.Opacity = 1;
            ball.MouseLeave += (_, __) => { if (!window.Dragging) overlay.Opacity = 0.6; };
            Point start = default, offset = default;
            ball.MouseLeftButtonDown += (_, args) =>
            {
                if (accessDenied || window.NativeDialog || !ExplorerWindowInterop.GetCursorPos(out var cursor)) return;
                var bounds = ExplorerWindowInterop.ClientArea(new System.Windows.Interop.WindowInteropHelper(overlay).Handle);
                if (bounds.IsEmpty) return;
                start = new Point(cursor.X, cursor.Y);
                offset = new Point(cursor.X - bounds.Left, cursor.Y - bounds.Top);
                ball.CaptureMouse();
                args.Handled = true;
            };
            ball.MouseMove += (_, args) =>
            {
                if (!ball.IsMouseCaptured || args.LeftButton != MouseButtonState.Pressed ||
                    !ExplorerWindowInterop.GetCursorPos(out var cursor)) return;
                double scale = ExplorerWindowInterop.Scale(window.Handle);
                window.Dragging |= Math.Abs(cursor.X - start.X) > SystemParameters.MinimumHorizontalDragDistance * scale ||
                    Math.Abs(cursor.Y - start.Y) > SystemParameters.MinimumVerticalDragDistance * scale;
                if (!window.Dragging) return;
                Rect area = OverlayArea(window.Handle);
                if (area.IsEmpty) return;
                double size = 40 * scale;
                window.Anchor = new Point(
                    Unit((cursor.X - offset.X - area.Left) / Math.Max(1, area.Width - size)),
                    Unit((cursor.Y - offset.Y - area.Top) / Math.Max(1, area.Height - size)));
                LayoutWindows(window);
            };
            ball.LostMouseCapture += (_, __) => { window.Dragging = false; if (!ball.IsMouseOver) overlay.Opacity = 0.6; };
            ball.MouseLeftButtonUp += (_, args) =>
            {
                if (!ball.IsMouseCaptured) return;
                bool dragged = window.Dragging;
                ball.ReleaseMouseCapture();
                if (dragged && window.Anchor.HasValue) StoreBallPosition(window.Anchor.Value);
                else if (!accessDenied && !window.NativeDialog && ForegroundShell() == window)
                {
                    if (window.Expanded) CollapseSearch(window);
                    else QueueOpen(window);
                }
                args.Handled = true;
            };
            var menu = new ContextMenu();
            var toggle = new MenuItem();
            var filter = new MenuItem { Header = "篩選目前資料夾…" };
            var restore = new MenuItem { Header = "還原清單" };
            var reset = new MenuItem { Header = "重置浮球位置" };
            var exit = new MenuItem { Header = "關閉退場 OLS（本輪停止）" };
            toggle.Click += (_, __) =>
            {
                if (window.Expanded) CollapseSearch(window); else QueueOpen(window);
            };
            filter.Click += (_, __) => ShowNativeFilter(window);
            restore.Click += (_, __) => RunExplorerAction(() => RequestCentralFilterRestore(window));
            reset.Click += (_, __) =>
            {
                rememberedPosition = null;
                foreach (var shell in windows.Values) shell.Anchor = null;
                try { if (positionPath != null) File.Delete(positionPath); }
                catch (IOException error) { ExplorerFailure(error); }
                catch (UnauthorizedAccessException) { }
                QueueWindowRefresh();
            };
            exit.Click += (_, __) => ExitOlsForSession();
            menu.Items.Add(toggle);
            menu.Items.Add(filter);
            menu.Items.Add(restore);
            menu.Items.Add(reset);
            menu.Items.Add(new Separator());
            menu.Items.Add(exit);
            menu.Opened += (_, __) =>
            {
                toggle.Header = window.Expanded ? "收合搜尋面板" : "展開搜尋面板";
                restore.Visibility = window.NativeView.HasOlsFilter || window.NativeView.RecoveryPending || window.CentralFollowRequest != null
                    ? Visibility.Visible : Visibility.Collapsed;
            };
            menu.Closed += (_, __) => QueueWindowRefresh();
            ball.ContextMenu = menu;
            window.BallMenu = menu;
            return overlay;
        }

        private static double Unit(double value) => Math.Min(1, Math.Max(0, value));

        private static Rect OverlayArea(IntPtr handle)
        {
            var work = Forms.Screen.FromHandle(handle).WorkingArea;
            return Rect.Intersect(ExplorerWindowInterop.ClientArea(handle), new Rect(work.X, work.Y, work.Width, work.Height));
        }

        private static void LayoutWindows(WindowShell window)
        {
            Rect area = OverlayArea(window.Handle);
            if (area.IsEmpty || area.Width < 40 || area.Height < 40) return;
            double scale = ExplorerWindowInterop.Scale(window.Handle);
            double size = Math.Min(40 * scale, Math.Min(area.Width, area.Height));
            double travelX = area.Width - size, travelY = area.Height - size;
            double x = area.Left + (window.Anchor.HasValue ? window.Anchor.Value.X * travelX : Math.Max(0, travelX - 16 * scale));
            double y = area.Top + (window.Anchor.HasValue ? window.Anchor.Value.Y * travelY : Math.Max(0, travelY - 16 * scale));
            ExplorerWindowInterop.Position(window.Ball, new Rect(x, y, size, size));
            if (window.Panel == null || !window.Expanded) return;
            ExplorerWindowInterop.Position(window.Panel, SearchPanelBounds(area, new Rect(x, y, size, size), scale));
        }

        internal static Rect SearchPanelBounds(Rect area, Rect ball, double scale)
        {
            double gap = 8 * scale;
            double width = Math.Min(440 * scale, area.Width);
            double height = Math.Min(650 * scale, area.Height);
            double left = ball.Left - gap - width, right = ball.Right + gap;
            double top = Math.Min(Math.Max(ball.Bottom - height, area.Top), area.Bottom - height);
            if (left >= area.Left) return new Rect(left, top, width, height);
            if (right + width <= area.Right) return new Rect(right, top, width, height);
            double horizontal = Math.Min(Math.Max(ball.Right - width, area.Left), area.Right - width);
            double above = ball.Top - gap - area.Top, below = area.Bottom - ball.Bottom - gap;
            if (above >= below && above > 0)
            {
                height = Math.Min(height, above);
                return new Rect(horizontal, ball.Top - gap - height, width, height);
            }
            if (below > 0) return new Rect(horizontal, ball.Bottom + gap, width, Math.Min(height, below));
            return new Rect(horizontal, top, width, height);
        }

        private bool OtherExplorerUsesView(WindowShell owner, string store, string folder, string name) =>
            windows.Values.ToArray().Any(window => window != owner && !window.Closed && window.NativeView.Uses(store, folder, name));

        private bool CanChangeCentralFilter(WindowShell window) => !accessDenied && !sessionPaused && _ending == 0 &&
            !window.Closed && window.IsMail && !window.NativeDialog &&
            ForegroundShell() == window && index != null && !index.Stopped && !index.Synthetic;

        internal static bool CentralFilterIncludesFolder(MailSearchRequest request, string store, string folderPath)
        {
            if (string.IsNullOrEmpty(folderPath) || request.StoreIds?.Contains(store, StringComparer.Ordinal) != true ||
                (!string.IsNullOrEmpty(request.StoreId) && request.StoreId != store)) return false;
            string Normalize(string path) => path.Replace('\\', '/').TrimEnd('/');
            string folder = Normalize(folderPath);
            if (!string.IsNullOrEmpty(request.FolderPathExact) &&
                !string.Equals(folder, Normalize(request.FolderPathExact), StringComparison.OrdinalIgnoreCase)) return false;
            if (string.IsNullOrEmpty(request.FolderPathPrefix)) return true;
            string prefix = Normalize(request.FolderPathPrefix);
            return string.Equals(folder, prefix, StringComparison.OrdinalIgnoreCase) ||
                folder.StartsWith(prefix + "/", StringComparison.OrdinalIgnoreCase);
        }

        private void TryFollowCentralFilter(WindowShell window)
        {
            var target = window.CentralFollowTarget;
            var criteria = window.CentralFollowRequest;
            if (target == null || criteria == null || window.CentralFilterBusy ||
                window.CentralRecovery?.Status == DispatcherOperationStatus.Pending || !CanChangeCentralFilter(window) ||
                !target.MatchesIdentity(window.Search?.ExplorerFolder) || !AtTargetFolder(window, target.StoreId, target.FolderEntryId)) return;
            QueueCentralFilter(window, target);
        }

        internal static MailSearchRequest ScopeCentralFollow(MailSearchRequest criteria, bool currentFolder, FolderTarget target,
            string[] searchableStores)
        {
            if (target?.IsMailFolder != true || target.IsExcluded || string.IsNullOrEmpty(target.FolderPath) ||
                !searchableStores.Contains(target.StoreId, StringComparer.Ordinal) ||
                (!currentFolder && !CentralFilterIncludesFolder(criteria, target.StoreId, target.FolderPath))) return null;
            var scoped = SearchPane.CopyCentralRequest(criteria);
            scoped.StoreId = target.StoreId;
            scoped.StoreIds = new[] { target.StoreId };
            scoped.FolderPathExact = target.FolderPath;
            scoped.FolderPathPrefix = null;
            return scoped;
        }

        private void QueueCentralFilter(WindowShell window, FolderTarget followTarget = null)
        {
            if (!CanChangeCentralFilter(window) || window.CentralFilterBusy || (followTarget == null && !window.Expanded)) return;
            long started = Stopwatch.GetTimestamp();
            var pane = window.Search;
            var captured = followTarget == null ? pane.CurrentCentralRequest() : window.CentralFollowRequest;
            if (captured == null)
            {
                ReportCentralFilter(window, "搜尋條件尚未就緒，請等搜尋完成再導入。");
                return;
            }
            var activeIndex = index;
            if (!activeIndex.ProtectionPolicyStillCurrent()) return;

            var target = followTarget ?? pane.ExplorerFolder;
            if (target == null || string.IsNullOrEmpty(target.FolderEntryId) ||
                !AtTargetFolder(window, target.StoreId, target.FolderEntryId))
            {
                window.FinishCentralFollow(followTarget, false);
                ReportCentralFilter(window, "無法確認目前的 Outlook 資料夾。");
                return;
            }
            string store = target.StoreId, entry = target.FolderEntryId, path = target.FolderPath;
            var request = ScopeCentralFollow(captured, followTarget != null && window.CentralFollowCurrentFolder,
                target, activeIndex.SearchableStores);
            bool relocating = activeIndex.PendingFolderRelocation(target) != null;
            if (request == null || activeIndex.IsFolderExcluded(store, path) || relocating)
            {
                window.FinishCentralFollow(followTarget, false);
                ReportCentralFilter(window, activeIndex.StoreClearPending(store) ? OutlookIndex.StoreClearPendingMessage :
                    relocating ? "正在更新目前資料夾的索引範圍。" :
                    "目前資料夾不在已選搜尋範圍內、未納入索引或已排除。");
                QueueFilterActions(window);
                return;
            }
            if (followTarget == null) window.ArmCentralFollow(captured, pane.CentralScopeUsesCurrentFolder);
            long criteria = pane.CentralCriteriaVersion, view = window.ViewVersion, epoch = activeIndex.RevocationEpoch;
            var import = new CentralFilterRequest
            {
                Request = request, Limit = NativeFolderView.CentralImportLimit, StopAfterLimit = true
            };
            CancelCentralFilterCount(window);
            CancelNavigation(window);
            var cancellation = new CancellationTokenSource();
            window.CentralImportCancellation = cancellation;
            var progress = pane.BeginCentralFilterProgress();
            window.CentralImportProgress = progress;
            window.CentralFilterBusy = true;
            pane.UpdateCentralFilterActions(window.NativeView.HasOlsFilter, true, window.NativeView.HasOlsManualFilter);
            long queued = Stopwatch.GetTimestamp();
            _outlookDispatcher.BeginInvoke(DispatcherPriority.Input, new Action(async () =>
            {
                var timing = new CentralImportTiming
                {
                    QueueMs = PaneTiming.ElapsedMilliseconds(queued, Stopwatch.GetTimestamp())
                };
                int visible = 0;
                int? confirmed = null;
                long? total = null;
                bool? matchedExact = null;
                Func<bool> countCurrent = null;
                bool Current()
                {
                    string reason = cancellation.IsCancellationRequested ? "cancelled" :
                        accessDenied || activeIndex.Stopped || activeIndex.RevocationEpoch != epoch ||
                            !activeIndex.ProtectionPolicyStillCurrent() ? "policy_changed" :
                        !ReferenceEquals(index, activeIndex) ? "index_changed" :
                        !ReferenceEquals(window.CentralFollowRequest, captured) ? "criteria_changed" :
                        !CanChangeCentralFilter(window) ? "window_changed" :
                        window.ViewVersion != view && !window.NativeView.ApplyingOlsFilter ? "view_changed" :
                        !activeIndex.SearchableStores.Contains(store) || activeIndex.IsFolderExcluded(store, path) ||
                            activeIndex.PendingFolderRelocation(target) != null ? "scope_changed" :
                        !AtTargetFolder(window, store, entry) ? "folder_changed" : null;
                    if (reason == null) return true;
                    if (timing.StopReason == null) timing.StopReason = reason;
                    return false;
                }
                try
                {
                    if (!await activeIndex.RefreshProtectionPolicyAsync() || !Current()) return;
                    CentralFilterMatches response;
                    long workerStarted = Stopwatch.GetTimestamp();
                    try
                    {
                        response = await _client.CallAsync<CentralFilterRequest, CentralFilterMatches>(
                            "GetCentralFilterMatches", import, cancellation.Token);
                    }
                    finally { timing.WorkerMs = PaneTiming.ElapsedMilliseconds(workerStarted, Stopwatch.GetTimestamp()); }
                    if (!await activeIndex.RefreshProtectionPolicyAsync() || !Current()) return;
                    total = response?.TotalCount;
                    matchedExact = response == null ? (bool?)null : !response.HasMore;
                    if (response == null || response.Items == null || response.TotalCount == 0 || response.Items.Length == 0)
                    {
                        ReportCentralFilter(window, "目前資料夾沒有可導入的 OLS 搜尋結果。");
                        return;
                    }

                    bool more = response.HasMore;
                    timing.WorkerQueueMs = response.WorkerQueueMs;
                    timing.SqlFirstRowMs = response.SqlFirstRowMs;
                    timing.SqlCandidateReadMs = response.SqlCandidateReadMs;
                    timing.SqlConfirmMs = response.SqlConfirmMs;
                    async Task<CentralFilterMatch[]> Supplement(int budget)
                    {
                        long supplementStarted = Stopwatch.GetTimestamp();
                        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellation.Token);
                        deadline.CancelAfter(budget);
                        try
                        {
                            var extended = await _client.CallAsync<CentralFilterRequest, CentralFilterMatches>(
                                "GetCentralFilterMatches", new CentralFilterRequest
                                {
                                    Request = request, Limit = NativeFolderView.CentralCandidateLimit, StopAfterLimit = true
                                }, deadline.Token);
                            return extended?.Items;
                        }
                        catch (OperationCanceledException) when (!cancellation.IsCancellationRequested)
                        {
                            return null;
                        }
                        catch (Exception error) when (!MailExtractor.Denied(error.HResult) &&
                            (error is IOException || error is TimeoutException || error is InvalidOperationException))
                        {
                            return null;
                        }
                        finally { timing.SupplementMs += PaneTiming.ElapsedMilliseconds(supplementStarted, Stopwatch.GetTimestamp()) ?? 0; }
                    }
                    visible = await window.NativeView.ImportOlsMatches(store, entry, response.Items, Current,
                        message => ReportCentralFilter(window, message), count => confirmed = count,
                        () => pane.ShowCentralFilterApplying(progress), timing, criteria, epoch,
                        more ? (Func<int, Task<CentralFilterMatch[]>>)Supplement : null,
                        activeIndex.RefreshProtectionPolicyAsync);
                    if (visible > 0 && !cancellation.IsCancellationRequested && !window.Closed && !accessDenied &&
                        ReferenceEquals(window.CentralFollowRequest, captured) && AtTargetFolder(window, store, entry))
                    {
                        window.CentralFollowStatus = $"中央清單篩選中 · 已導入 {visible:N0} 封";
                        pane.ConfirmCentralFilterCriteria();
                        pane.ShowCentralFilterImportResultWithSkipped(visible, response.TotalCount, more, timing.Skipped);
                        if (more)
                        {
                            object revision = window.NativeView.OlsFilterRevision;
                            long appliedView = window.ViewVersion;
                            countCurrent = () => !window.Closed && !accessDenied && !sessionPaused && _ending == 0 &&
                                ReferenceEquals(window.Search, pane) && pane.CentralCriteriaVersion == criteria &&
                                ReferenceEquals(index, activeIndex) && !activeIndex.Stopped && activeIndex.RevocationEpoch == epoch &&
                                window.ViewVersion == appliedView && ReferenceEquals(revision, window.NativeView.OlsFilterRevision);
                        }
                    }
                }
                catch (OperationCanceledException) when (cancellation.IsCancellationRequested)
                {
                    if (timing.StopReason == null) timing.StopReason = "cancelled";
                }
                catch (Exception error)
                {
                    ExplorerFailure(error);
                    if (!accessDenied && !window.Closed && target.MatchesIdentity(pane.ExplorerFolder))
                        ReportCentralFilter(window, "中央篩選未完成，請確認目前清單。");
                }
                finally
                {
                    PaneTiming.RecordViewFilter(ViewFilterMode.search_ids, visible > 0, started, total, confirmed, visible,
                        timing, matchedExact);
                    window.CentralImportCancellation = null;
                    window.CentralImportProgress = null;
                    progress.Dispose();
                    cancellation.Dispose();
                    window.CentralFilterBusy = false;
                    if (!window.Closed && !accessDenied)
                    {
                        bool viewInterrupted = visible == 0 && window.ViewVersion != view &&
                            (timing.StopReason == "view_changed" || timing.StopReason == "cancelled") &&
                            ReferenceEquals(window.CentralFollowRequest, captured) && target.MatchesIdentity(pane.ExplorerFolder);
                        bool retry = window.FinishCentralFollow(followTarget, viewInterrupted);
                        if (visible == 0 && (timing.StopReason == "cancelled" || timing.StopReason == "view_changed" ||
                            timing.StopReason == "scope_changed") && ReferenceEquals(window.Search, pane) &&
                            !retry && ReferenceEquals(window.CentralFollowRequest, captured) &&
                            ForegroundShell() == window && target.MatchesIdentity(pane.ExplorerFolder))
                            ReportCentralFilter(window, timing.StopReason == "scope_changed" ?
                                "目前資料夾的索引範圍已變更，中央篩選未套用。" : "中央篩選已取消，請在目前資料夾重新導入。");
                        QueueFilterActions(window);
                        RunExplorerAction(() => TryFollowCentralFilter(window));
                    }
                }
                if (countCurrent != null)
                    await UpdateCentralFilterCount(window, pane, request, visible, countCurrent);
            }));
        }

        private static void ReportCentralFilter(WindowShell window, string message)
        {
            window.CentralFollowStatus = message;
            window.Search?.ShowCentralFilterStatus(message);
        }

        private async Task UpdateCentralFilterCount(WindowShell window, SearchPane pane, MailSearchRequest request,
            int displayed, Func<bool> current)
        {
            using var cancellation = new CancellationTokenSource();
            window.CentralCountCancellation = cancellation;
            long started = Stopwatch.GetTimestamp();
            long? matched = null;
            bool OwnsCount() => ReferenceEquals(window.CentralCountCancellation, cancellation);
            try
            {
                // Release the import progress and give the applied list a turn before counting.
                await Task.Delay(750,cancellation.Token);
                if (!OwnsCount() || !current()) return;
                cancellation.CancelAfter(TimeSpan.FromSeconds(10));
                long count = await _client.CallAsync<CentralFilterRequest, long>("CountCentralFilterMatches",
                    new CentralFilterRequest { Request = request, Limit = NativeFolderView.CentralImportLimit }, cancellation.Token);
                if (OwnsCount() && index != null && await index.RefreshProtectionPolicyAsync() && OwnsCount() &&
                    !cancellation.IsCancellationRequested && current() &&
                    pane.CompleteCentralFilterCount(displayed, count))
                    matched = count;
            }
            catch (Exception error) when (MailExtractor.Denied(error.HResult))
            {
                StopOnDenial(error);
            }
            catch (Exception error) when (error is OperationCanceledException || error is IOException ||
                error is TimeoutException || error is InvalidOperationException ||
                error is System.Runtime.Serialization.SerializationException)
            {
                // The already verified Outlook filter remains usable when a background count fails.
            }
            finally
            {
                if (OwnsCount())
                {
                    window.CentralCountCancellation = null;
                    if (!matched.HasValue) pane.CancelCentralFilterCountStatus();
                }
                PaneTiming.RecordViewFilter(ViewFilterMode.search_count, false, started, matched, displayed: displayed,
                    matchedExact: matched.HasValue ? true : (bool?)null);
            }
        }

        private static void CancelCentralFilterCount(WindowShell window)
        {
            var count = window.CentralCountCancellation;
            if (count == null) return;
            window.CentralCountCancellation = null;
            count.Cancel();
            window.Search?.CancelCentralFilterCountStatus();
        }

        private static void CancelCentralFilterProgress(WindowShell window)
        {
            CancelCentralFilterCount(window);
            window.CentralImportCancellation?.Cancel();
            window.CentralImportProgress?.Dispose();
            window.CentralImportProgress = null;
        }

        private bool RestoreCentralFilter(WindowShell window, bool quiet = false, bool allowSharedRollback = false,
            bool allLayers = false)
        {
            CancelCentralFilterCount(window);
            if (!window.NativeView.HasOlsFilter) return true;
            if (accessDenied) return false;
            long started = Stopwatch.GetTimestamp();
            bool restored = false;
            try
            {
                restored = window.NativeView.RestoreOlsFilter(message =>
                {
                    if (!quiet) window.Search?.ShowCentralFilterStatus(message);
                }, allowSharedRollback, allLayers);
                if (!restored && window.NativeView.HasOlsFilter)
                {
                    window.NativeView.MarkRecoveryPending();
                    window.Search?.ShowCentralFilterStatus("中央清單待還原。請回到原資料夾與檢視，再按「還原清單」。");
                }
                return restored;
            }
            finally
            {
                PaneTiming.RecordViewFilter(ViewFilterMode.restore, restored, started);
                QueueFilterActions(window);
            }
        }

        private void QueueCentralFilterRestore(WindowShell window, bool stopFollowing = true)
        {
            if (stopFollowing)
            {
                StopCentralFilterFollow(window);
                QueueFilterActions(window);
            }
            var applied = window.NativeView.OlsFilterRevision;
            if (!window.NativeView.HasOlsSingleFilter || window.Closed || accessDenied || _ending != 0) return;
            window.CentralRestore?.Abort();
            window.CentralRestore = _outlookDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                window.CentralRestore = null;
                if (!window.Closed && ReferenceEquals(applied, window.NativeView.OlsFilterRevision))
                    RunExplorerAction(() => RestoreCentralFilter(window, quiet: window.NativeView.HasOlsManualFilter));
            }));
        }

        private void RequestCentralFilterRestore(WindowShell window)
        {
            StopCentralFilterFollow(window);
            CancelNavigation(window);
            if (window.NativeView.HasOlsFilter) RestoreCentralFilter(window);
            else ReportCentralFilter(window, window.NativeView.RecoveryPending ?
                "中央清單待還原。請回到原資料夾與檢視，再按「還原清單」。" : "已停止中央篩選跟隨。");
            if (window.NativeView.RecoveryPending) QueueViewFilterRecovery(window);
            QueueFilterActions(window);
        }

        private static void StopCentralFilterFollow(WindowShell window)
        {
            window.CentralFollowRequest = null;
            window.CentralFollowStatus = null;
            window.CentralFollowTarget = null;
            CancelCentralFilterProgress(window);
        }

        private void QueueViewFilterRecovery(WindowShell window)
        {
            if (window.Closed || window.CentralRecovery?.Status == DispatcherOperationStatus.Pending) return;
            window.CentralRecovery = _outlookDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                window.CentralRecovery = null;
                RunExplorerAction(() =>
                {
                    if (window.Closed || window.NativeView.ApplyingOlsFilter) return;
                    foreach (var owner in windows.Values.ToArray())
                    {
                        if (owner == window || owner.Closed || !owner.NativeView.HasOlsFilter) continue;
                        if (owner.NativeView.OlsViewMatches(owner.NativeView) && owner.NativeView.OlsViewMatches(window.NativeView))
                            RestoreCentralFilter(owner, quiet: true, allowSharedRollback: true, allLayers: true);
                        if (accessDenied) return;
                    }
                    bool wasPending = window.NativeView.RecoveryPending;
                    window.NativeView.RecoverOlsFilters(ownedSession,activelyOwned: entry =>
                        windows.Values.Any(owner => owner != window && !owner.Closed &&
                            owner.NativeView.OwnsRecoveryEntry(entry)));
                    if (window.NativeView.RecoveryPending)
                        window.Search?.ShowCentralFilterStatus("中央清單待還原。請回到原資料夾與檢視，再按「還原清單」。");
                    else if (wasPending)
                        window.Search?.ShowCentralFilterStatus(null);
                    QueueFilterActions(window);
                    TryFollowCentralFilter(window);
                });
            }));
        }

        private void ShowNativeFilter(WindowShell window)
        {
            _outlookDispatcher.BeginInvoke(new Action(async () =>
            {
                try { await OpenFilterWhenActive(window); }
                catch (Exception error) { ExplorerFailure(error); }
            }));
        }

        private async Task OpenFilterWhenActive(WindowShell window)
        {
            if (accessDenied || _ending != 0 || window.Closed || window.NativeDialog || ForegroundShell() != window || !window.IsMail) return;
            StopCentralFilterFollow(window);
            window.NativeDialog = true;
            window.Arrows?.Hide();
            Microsoft.Office.Core.CommandBars bars = null;
            try
            {
                if (InputFocusCoordinator.ForegroundRoot() != window.Handle) window.Explorer.Activate();
                for (int attempt = 0; InputFocusCoordinator.ForegroundRoot() != window.Handle; attempt++)
                {
                    if (window.Closed || accessDenied || _ending != 0 || ForegroundShell() != window) return;
                    if (attempt == 20) { ReportNativeView(window, "請切回此 Outlook 視窗，再開啟篩選。"); return; }
                    await Task.Delay(25);
                }
                if (accessDenied || _ending != 0 || window.Closed || !window.IsMail) return;
                if (!RestoreCentralFilter(window, allLayers: true)) return;
                bars = window.Explorer.CommandBars;
                if (bars.GetEnabledMso("FilterView")) bars.ExecuteMso("FilterView");
                else ReportNativeView(window, "目前 Outlook 檢視無法開啟篩選。");
            }
            catch (Exception error) when (MailExtractor.Denied(error.HResult))
            {
                ExplorerFailure(error);
            }
            finally
            {
                MailExtractor.Release(bars);
                window.NativeDialog = false;
                if (!accessDenied && !window.Closed)
                {
                    window.NativeView.OnViewSwitch();
                    UpdateFilterActions(window);
                    QueueWindowRefresh();
                }
            }
        }

        internal (bool CanClear, bool CanRestore) HeaderFilterActions()
        {
            (bool, bool) actions = default;
            RunExplorerAction(() =>
            {
                var window = ForegroundShell();
                if (window?.IsMail == true) actions = window.NativeView.Actions();
            });
            return actions;
        }

        internal void ChangeHeaderFilter(bool restore) => RunExplorerAction(() =>
        {
            WindowShell window = ForegroundShell();
            if (window != null) ChangeNativeFilter(window, restore);
        });

        private void ChangeNativeFilter(WindowShell window, bool restore)
        {
            if (window.Closed || window.NativeDialog || ForegroundShell() != window || !window.IsMail) return;
            StopCentralFilterFollow(window);
            if (window.NativeView.HasOlsFilter)
            {
                RestoreCentralFilter(window);
                return;
            }
            if (window.Search == null)
                window.NativeView.Change(restore, message => ReportNativeView(window, message));
            else window.NativeView.Change(restore);
            UpdateFilterActions(window);
            QueueWindowRefresh();
        }

        private static void ReportNativeView(WindowShell window, string message)
        {
            if (window.Search != null) window.Search.ShowNavigationStatus(message);
            else Forms.MessageBox.Show(new NativeOwner(window.Handle), message, "OLS");
        }

        private sealed class NativeOwner : Forms.IWin32Window
        {
            public IntPtr Handle { get; }
            internal NativeOwner(IntPtr handle) { Handle = handle; }
        }

        private void UpdateFilterActions(WindowShell window)
        {
            index?.SetPolicyExposure(window, !window.Closed &&
                (window.NativeView.HasOlsFilter || window.NativeView.RecoveryPending));
            headerRibbon?.InvalidateControl("olsColumnClear");
            headerRibbon?.InvalidateControl("olsColumnRestore");
            headerRibbon?.InvalidateControl("olsArrangementClear");
            headerRibbon?.InvalidateControl("olsArrangementRestore");
            if (window.Closed) return;
            var actions = window.NativeView.Actions();
            if (window.BallFilterBadge != null)
                window.BallFilterBadge.Visibility = window.NativeView.HasOlsFilter || window.NativeView.RecoveryPending || window.CentralFollowRequest != null
                    ? Visibility.Visible : Visibility.Collapsed;
            if (window.BallSurface != null)
                window.BallSurface.ToolTip = window.CentralFollowStatus ?? "OLS 搜尋郵件（拖曳移動）";
            window.Search?.UpdateNativeViewActions(actions.CanClear, actions.CanRestore);
            window.Search?.UpdateCentralFilterActions(window.NativeView.HasOlsFilter || window.NativeView.RecoveryPending || window.CentralFollowRequest != null,
                window.CentralFilterBusy,
                window.NativeView.HasOlsManualFilter);
        }

        private void QueueFilterActions(WindowShell window)
        {
            if (window.Closed || window.FilterRefresh?.Status == System.Windows.Threading.DispatcherOperationStatus.Pending) return;
            window.FilterRefresh = _outlookDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background,
                new Action(() => RunExplorerAction(() =>
                {
                    window.FilterRefresh = null;
                    if (!window.Closed) UpdateFilterActions(window);
                })));
        }

        private bool CanNavigate(WindowShell window, SearchCard card, long sequence, long epoch) =>
            !accessDenied && _ending == 0 && !window.Closed && window.Expanded && sequence == window.NavigateSequence &&
            ForegroundShell() == window && index != null && !index.Stopped && !index.Synthetic && epoch == index.RevocationEpoch &&
            index.Active.Contains(card.StoreId);

        private sealed class NavigationInterruption
        {
            private NavigationReason reason;

            // The Outlook STA records the first cancellation cause before cancelling the token.
            internal NavigationReason Reason => reason;
            internal void Set(NavigationReason value)
            {
                if (reason == NavigationReason.interrupted) reason = value;
            }
        }

        private static void CancelNavigation(WindowShell window, NavigationReason reason = NavigationReason.interrupted)
        {
            window.NavigationStop?.Set(reason);
            Interlocked.Increment(ref window.NavigateSequence);
            window.NavigationCancellation?.Cancel();
        }

        private void QueueNavigation(WindowShell window, SearchCard card, long click)
        {
            if (window.CentralFilterBusy) return;
            window.CentralFollowTarget = null;
            index?.NoteInteractiveActivity();
            CancelNavigation(window, NavigationReason.new_click);
            var cancellation = new CancellationTokenSource();
            var stop = new NavigationInterruption();
            window.NavigationCancellation = cancellation;
            window.NavigationStop = stop;
            long sequence = window.NavigateSequence;
            window.Navigation = RunNavigation(window.Navigation, window, cancellation,
                token => NavigateResult(window, card, click, sequence, token, stop), ExplorerFailure,
                () => PaneTiming.RecordNavigation(click, null, null, false, false, false, false, false,
                    stop.Reason));
            Interlocked.Increment(ref activeNavigations);
            _ = window.Navigation.ContinueWith(_ => Interlocked.Decrement(ref activeNavigations),CancellationToken.None,
                TaskContinuationOptions.ExecuteSynchronously,TaskScheduler.Default);
        }

        private static async Task RunNavigation(Task previous, WindowShell window, CancellationTokenSource cancellation,
            Func<CancellationToken,Task> navigate, Action<Exception> reportFailure, Action skipped)
        {
            try
            {
                // Allow QueueNavigation to publish the task before entering the Outlook object model.
                await Task.Yield();
                await previous;
                if (!cancellation.IsCancellationRequested)
                    await navigate(cancellation.Token);
                else
                    skipped?.Invoke();
            }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { }
            catch (Exception error) { reportFailure(error); }
            finally
            {
                if (window.NavigationCancellation == cancellation)
                {
                    window.NavigationCancellation = null;
                    window.NavigationStop = null;
                }
                cancellation.Dispose();
            }
        }

        private void ReportViewportFailure(Exception error)
        {
            if (_outlookDispatcher.CheckAccess()) ExplorerFailure(error);
            else if (!_outlookDispatcher.HasShutdownStarted)
                _outlookDispatcher.BeginInvoke(DispatcherPriority.Send,new Action(() => ExplorerFailure(error)));
        }

        private static readonly int[] SameFolderDelays = { 0, 25, 45, 80, 120 };
        private static readonly int[] CrossFolderDelays = { 0, 30, 50, 80, 120, 160, 220, 280, 350 };

        private static long NavigationMilliseconds() =>
            (long)(System.Diagnostics.Stopwatch.GetTimestamp() * (1000d / System.Diagnostics.Stopwatch.Frequency));

        private static async Task<bool> WaitForLocation(Func<bool> current, Func<bool> condition, int[] delays,
            long deadline, CancellationToken cancellation)
        {
            foreach (int delay in delays)
            {
                if (!current()) return false;
                int remaining = (int)Math.Max(0, deadline - NavigationMilliseconds());
                if (delay > 0 && remaining > 0) await Task.Delay(Math.Min(delay, remaining), cancellation);
                if (!current()) return false;
                if (condition() && current()) return true;
                if (NavigationMilliseconds() >= deadline) break;
            }
            return false;
        }

        internal static async Task<bool> WaitForStableSelection(long switchedAt, long stableSince, Func<long> now,
            Func<bool> current, Func<bool> selected, Func<Task<bool>> recover, Func<Task> wait)
        {
            while (current())
            {
                if (!selected())
                {
                    if (!current() || !await recover()) return false;
                    stableSince = now();
                }
                if (!current()) return false;
                long sample = now();
                if (sample - switchedAt >= 700 && sample - stableSince >= 150) return true;
                await wait();
            }
            return false;
        }

        internal static bool ConfirmScrollSelection(Func<bool> stillActive, Func<bool> hasSelection,
            Func<long> readVersion, Action<long> advanceVersion)
        {
            if (!stillActive()) return false;
            long latest = readVersion();
            if (!stillActive()) return false;
            bool matches = hasSelection();
            if (!stillActive()) return false;
            if (!matches) return false;
            if (readVersion() == latest) advanceVersion(latest);
            return true;
        }

        internal static async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> ProbeSelection(
            Func<bool> current, Func<bool> selected, Func<long> version, Func<bool> canRetry, Func<Task> yield,
            Func<long, Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)>> probe)
        {
            while (current())
            {
                if (!canRetry()) return (false, false, NavigationReason.budget_exhausted);
                long snapshot = version();
                bool matches = selected();
                if (!current()) break;
                if (!canRetry()) return (false, false, NavigationReason.budget_exhausted);
                if (snapshot == version())
                {
                    if (!matches) return (false, false, NavigationReason.selection_changed);
                    var result = await probe(snapshot);
                    if (!current()) break;
                    if (snapshot == version())
                    {
                        if (!canRetry()) return (false, result.InitiallyVisible, NavigationReason.budget_exhausted);
                        matches = selected();
                        if (!current()) break;
                        if (snapshot == version())
                            return !canRetry() ? (false, result.InitiallyVisible, NavigationReason.budget_exhausted)
                                : matches ? result : (false, false, NavigationReason.selection_changed);
                    }
                }

                // The provider may repeat SelectionChange for the same original. Leave
                // movement paused until the STA can confirm a fresh selection snapshot.
                if (!canRetry()) return (false, false, NavigationReason.budget_exhausted);
                await yield();
            }
            return (false, false, NavigationReason.interrupted);
        }

        private async Task NavigateResult(WindowShell window, SearchCard card, long click, long sequence,
            CancellationToken cancellation, NavigationInterruption stop)
        {
            long epoch = index?.RevocationEpoch ?? -1;
            object item = null;
            Outlook.MAPIFolder parent = null, currentFolder = null;
            bool switched = false, expandedGroups = false, initiallySelectable = false, initiallyVisible = false;
            bool reselected = false, usedViewFilter = false, temporarilyCleared = false;
            long? selected = null, visibleAt = null;
            long? viewFilterStarted = null, viewFilterFinished = null;
            long switchedAt = 0;
            CentralMailList.ScrollBudget budget = null;
            var reason = NavigationReason.interrupted;
            var preview = ColdPreviewProbeResult.not_attempted;
            bool Current() => !cancellation.IsCancellationRequested && CanNavigate(window, card, sequence, epoch);
            void Fail(NavigationReason failure, string message)
            {
                reason = failure;
                if (Current()) window.Search.ShowNavigationStatus(message);
            }

            try
            {
                if (!Current())
                {
                    if (!cancellation.IsCancellationRequested && sequence == window.NavigateSequence &&
                        index != null && !index.Synthetic && !index.Active.Contains(card.StoreId))
                    {
                        reason = NavigationReason.source_unavailable;
                        window.Search?.ShowNavigationStatus("來源已離線或停用。");
                    }
                    return;
                }
                item = ownedSession.GetItemFromID(card.EntryId, card.StoreId);
                if (!Current()) return;
                if (!(item is Outlook.MailItem mail) || !ownedSession.CompareEntryIDs(mail.EntryID, card.EntryId))
                {
                    Fail(NavigationReason.item_missing, "找不到原信。");
                    return;
                }
                parent = mail.Parent as Outlook.MAPIFolder;
                if (!Current()) return;
                if (parent == null || parent.StoreID != card.StoreId || index.IsFolderExcluded(card.StoreId, parent.FolderPath))
                {
                    Fail(NavigationReason.source_unavailable, "原信已不在可用來源或資料夾。");
                    return;
                }
                string targetFolder = parent.EntryID;
                bool InTarget() => Current() && AtTargetFolder(window, card.StoreId, targetFolder) && Current();
                bool HasSelection() => InTarget() && SelectedOriginal(window, card) && Current();
                bool TryFocusSingle()
                {
                    if (viewFilterStarted.HasValue || temporarilyCleared || !InTarget()) return false;
                    viewFilterStarted = Stopwatch.GetTimestamp();
                    try
                    {
                        usedViewFilter = window.NativeView.TryApplySingleOlsFilter(card.StoreId, targetFolder, mail,
                            (left, right) => ownedSession.CompareEntryIDs(left, right), InTarget);
                        if (usedViewFilter)
                        {
                            CancelCentralFilterCount(window);
                            window.Arrows?.ResetHeader();
                        }
                        return usedViewFilter;
                    }
                    finally { viewFilterFinished = Stopwatch.GetTimestamp(); }
                }
                currentFolder = window.Explorer.CurrentFolder;
                switched = currentFolder == null || currentFolder.StoreID != card.StoreId ||
                    !ownedSession.CompareEntryIDs(currentFolder.EntryID, targetFolder);

                long readyBy = NavigationMilliseconds() + (switched ? 1290 : 270);
                int[] delays = switched ? CrossFolderDelays : SameFolderDelays;
                if (switched)
                {
                    if (!Current()) return;
                    window.PendingFolderSequence = sequence;
                    window.PendingFolderStore = card.StoreId;
                    window.PendingFolderEntry = targetFolder;
                    switchedAt = NavigationMilliseconds();
                    window.Explorer.CurrentFolder = parent;
                    await _outlookDispatcher.InvokeAsync(() => { }, System.Windows.Threading.DispatcherPriority.Loaded, cancellation);
                }
                if (!await WaitForLocation(Current, InTarget, delays, readyBy, cancellation))
                {
                    if (Current()) Fail(NavigationReason.folder_timeout, "資料夾尚未就緒");
                    return;
                }

                if (switched && window.NativeView.HasOlsFilter && !window.NativeView.OlsViewMatches(window.NativeView))
                    window.NativeView.AbandonOlsFilterOwnership();

                initiallySelectable = window.Explorer.IsItemSelectableInView(mail);
                if (!initiallySelectable && window.NativeView.HasOlsFilter && InTarget())
                {
                    // Replace A with B directly. Peeling the previous layer is a fallback.
                    if (!TryFocusSingle() && !RestoreCentralFilter(window, quiet: true))
                    {
                        Fail(NavigationReason.not_selectable, "請先還原中央清單，再定位這封信。");
                        return;
                    }
                    await _outlookDispatcher.InvokeAsync(() => { }, DispatcherPriority.Loaded, cancellation);
                    if (!InTarget()) return;
                    // Reloading the unfiltered view can take as long as switching folders.
                    delays = CrossFolderDelays;
                    readyBy = NavigationMilliseconds() + 1290;
                }
                bool selectable = initiallySelectable || await WaitForLocation(InTarget,
                    () => window.Explorer.IsItemSelectableInView(mail), delays, readyBy, cancellation);
                if (!selectable && TryFocusSingle())
                {
                    await _outlookDispatcher.InvokeAsync(() => { }, DispatcherPriority.Loaded, cancellation);
                    selectable = await WaitForLocation(InTarget, () => window.Explorer.IsItemSelectableInView(mail),
                        CrossFolderDelays, NavigationMilliseconds() + 1290, cancellation);
                }
                if (!selectable && usedViewFilter && InTarget())
                {
                    if (RestoreCentralFilter(window, quiet: true))
                    {
                        await _outlookDispatcher.InvokeAsync(() => { }, DispatcherPriority.Loaded, cancellation);
                        selectable = await WaitForLocation(InTarget, () => window.Explorer.IsItemSelectableInView(mail),
                            CrossFolderDelays, NavigationMilliseconds() + 1290, cancellation);
                    }
                }
                if (!selectable)
                {
                    if (!InTarget()) return;
                    temporarilyCleared = await window.NativeView.ConfirmFilterExcludes(card.StoreId, targetFolder, mail, InTarget,
                        () => ConfirmTemporaryClear(window, card, sequence, epoch));
                    if (!InTarget()) return;
                    if (!window.Explorer.IsItemSelectableInView(mail) && InTarget())
                        expandedGroups = window.NativeView.ExpandGroupsForLocation(card.StoreId, targetFolder);
                    if (!await WaitForLocation(InTarget, () => window.Explorer.IsItemSelectableInView(mail),
                        SameFolderDelays, NavigationMilliseconds() + 270, cancellation))
                    {
                        if (InTarget()) Fail(NavigationReason.not_selectable,
                            "Outlook 目前無法選取這封原信。請查看資料夾的篩選、分組或對話。");
                        return;
                    }
                }

                async Task<bool> SelectOriginal(Func<bool> hasTime = null)
                {
                    bool CanSelect() => InTarget() && (hasTime?.Invoke() ?? true);
                    if (!CanSelect()) return false;
                    window.Explorer.ClearSelection();
                    if (!CanSelect()) return false;
                    window.Explorer.AddToSelection(mail);
                    return await WaitForLocation(CanSelect, HasSelection, SameFolderDelays,
                        NavigationMilliseconds() + 270, cancellation);
                }

                if (!HasSelection() && !await SelectOriginal())
                {
                    if (InTarget())
                    {
                        if (usedViewFilter && window.NativeView.HasOlsSingleFilter) RestoreCentralFilter(window, quiet: true);
                        Fail(NavigationReason.not_selectable, "無法確認中央清單已選取原信。");
                    }
                    return;
                }
                if (!Current()) return;
                selected = System.Diagnostics.Stopwatch.GetTimestamp();
                window.Search.ShowNavigationStatus("已選取原信，正在確認清單位置…");
                budget = new CentralMailList.ScrollBudget(switched);

                async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> Probe(bool verifyOnly,
                    NativeFolderView.DateRank? rank = null, long? rankedView = null)
                {
                    budget.BeginProbe(verifyOnly);
                    try
                    {
                        bool SameView() => !rankedView.HasValue ||
                            Interlocked.Read(ref window.ViewVersion) == rankedView.Value;
                        if (!SameView()) return (false, false, NavigationReason.rank_null);
                        if (rank.HasValue) budget.MarkProbeStage(CentralMailList.ProbeStage.ranked_viewport);
                        long activeBaseline = Interlocked.Read(ref window.SelectionVersion);
                        long confirmedSelection = activeBaseline;
                        long SelectionStateVersion()
                        {
                            long actual = Interlocked.Read(ref window.SelectionVersion);
                            if (actual == Interlocked.Read(ref confirmedSelection))
                                return Interlocked.Read(ref activeBaseline);
                            budget.MarkProbeStage(CentralMailList.ProbeStage.selection_retry);
                            return actual;
                        }
                        var outcome = await ProbeSelection(() => InTarget() && SameView(), HasSelection,
                            SelectionStateVersion, () => budget.HasTime,
                            async () => { await _outlookDispatcher.InvokeAsync(() => { },
                                System.Windows.Threading.DispatcherPriority.Loaded, cancellation); },
                            Walk);
                        if (!SameView()) return (false, false, NavigationReason.rank_null);
                        return outcome.Reason == NavigationReason.budget_exhausted
                            ? (false, outcome.InitiallyVisible, budget.TimeoutReason) : outcome;

                        Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> Walk(long selectionVersion)
                        {
                            Interlocked.Exchange(ref activeBaseline, selectionVersion);
                            Interlocked.Exchange(ref confirmedSelection, selectionVersion);
                            budget.MarkProbeStage(rank.HasValue
                                ? CentralMailList.ProbeStage.ranked_viewport : CentralMailList.ProbeStage.find_viewport);
                            IntPtr explorer = window.Handle, panelHandle = window.Panel.Handle;
                            Rect panel = window.Panel.IsVisible ? ExplorerWindowInterop.ClientArea(panelHandle) : Rect.Empty;
                            Rect ball = window.Ball?.IsVisible == true ?
                                ExplorerWindowInterop.ClientArea(new WindowInteropHelper(window.Ball).Handle) : Rect.Empty;
                            var list = window.Arrows.MailList;
                            var header = window.Arrows.Header;
                            int targetLost = 0;
                            bool StillActive()
                            {
                                if (Volatile.Read(ref targetLost) != 0 || cancellation.IsCancellationRequested ||
                                    Interlocked.Read(ref window.NavigateSequence) != sequence || !SameView()) return false;
                                IntPtr front = InputFocusCoordinator.ForegroundRoot();
                                return front == panelHandle || front == explorer;
                            }

                            bool ActiveTarget()
                            {
                                if (!StillActive()) return false;
                                if (InTarget()) return true;
                                Volatile.Write(ref targetLost, 1);
                                return false;
                            }

                            Task<bool> CheckScrollSelection(CancellationToken token) => _outlookDispatcher.InvokeAsync(
                                () => ConfirmScrollSelection(
                                    () => !token.IsCancellationRequested && budget.HasTime && ActiveTarget() && budget.HasTime,
                                    () => SelectedOriginal(window, card),
                                    () => Interlocked.Read(ref window.SelectionVersion),
                                    latest => Interlocked.Exchange(ref confirmedSelection, latest)),
                                System.Windows.Threading.DispatcherPriority.Loaded, token).Task;

                            return window.ViewportProbe.Run(token => CentralMailList.RevealSelection(explorer, list, header,
                                panel, ball, () => !token.IsCancellationRequested && StillActive(),
                                () => CheckScrollSelection(token),
                                token, budget, rank, verifyOnly),cancellation,ReportViewportFailure);
                        }
                    }
                    catch (Exception error) when (!MailExtractor.Denied(error.HResult) &&
                        (error is System.Windows.Automation.ElementNotAvailableException || error is InvalidOperationException ||
                         error is ArgumentException || error is System.Runtime.InteropServices.COMException))
                    {
                        return (false, false, NavigationReason.provider_unavailable);
                    }
                    finally { budget.EndProbe(); }
                }

                async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> Reveal()
                {
                    var result = await Probe(false);
                    if (result.Reason != NavigationReason.rank_null || !HasSelection()) return result;
                    budget.MarkProbeStage(CentralMailList.ProbeStage.rank_estimate);
                    if (!budget.HasTime) return (false, result.InitiallyVisible, budget.TimeoutReason);
                    long viewVersion = Interlocked.Read(ref window.ViewVersion);
                    var rank = window.NativeView.EstimateDateRank(mail,
                        () => budget.HasTime && Interlocked.Read(ref window.ViewVersion) == viewVersion &&
                            HasSelection() && budget.HasTime);
                    if (!Current()) return (false, result.InitiallyVisible, NavigationReason.interrupted);
                    if (!budget.HasTime) return (false, result.InitiallyVisible, budget.TimeoutReason);
                    return rank.HasValue ? await Probe(false, rank, viewVersion) : result;
                }

                async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> RevealFromCurrentSelection()
                {
                    if (usedViewFilter && window.NativeView.HasOlsSingleFilter) return await VerifyFocusedRow();
                    if (temporarilyCleared || viewFilterStarted.HasValue) return await Reveal();

                    var initial = await Probe(true);
                    if (initial.Visible) return (true, true, NavigationReason.ok);
                    if ((initial.Reason != NavigationReason.row_unconfirmed &&
                        !(switched && initial.Reason == NavigationReason.viewport_probe_timeout)) ||
                        !HasSelection() || !TryFocusSingle()) return await Reveal();

                    await _outlookDispatcher.InvokeAsync(() => { }, DispatcherPriority.Loaded, cancellation);
                    if (!InTarget()) return (false, false, NavigationReason.interrupted);
                    if (!await WaitForLocation(InTarget, () => window.Explorer.IsItemSelectableInView(mail),
                        delays, NavigationMilliseconds() + (switched ? 1290 : 270), cancellation) ||
                        (!HasSelection() && !await SelectOriginal()))
                    {
                        if (!InTarget() || !RestoreCentralFilter(window, quiet: true))
                            return (false, false, NavigationReason.not_selectable);
                        await _outlookDispatcher.InvokeAsync(() => { }, DispatcherPriority.Loaded, cancellation);
                        if (!HasSelection() && !await SelectOriginal())
                            return (false, false, NavigationReason.not_selectable);
                        return await Reveal();
                    }

                    return await VerifyFocusedRow();
                }

                async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> VerifyFocusedRow()
                {
                    var outcome = await Probe(true);
                    long retryBy = NavigationMilliseconds() + 270;
                    foreach (int wait in new[] { 60, 120 })
                    {
                        if (outcome.Visible || (outcome.Reason != NavigationReason.provider_unavailable &&
                            outcome.Reason != NavigationReason.row_unconfirmed) || !HasSelection()) break;
                        await Task.Delay(wait, cancellation);
                        if (!HasSelection() || NavigationMilliseconds() >= retryBy) break;
                        window.Arrows?.ResetHeader();
                        outcome = await Probe(true);
                    }
                    return outcome;
                }

                var revealed = await RevealFromCurrentSelection();
                initiallyVisible = revealed.InitiallyVisible;
                if (revealed.Visible && HasSelection())
                {
                    visibleAt = System.Diagnostics.Stopwatch.GetTimestamp();
                    window.Search.ShowNavigationStatus("已定位");
                }
                if (switched)
                {
                    async Task<bool> Recover()
                    {
                        if (reselected || !InTarget() || !budget.HasTime) return false;
                        reselected = true;
                        visibleAt = null;
                        window.Search.ShowNavigationStatus("正在重新確認原信位置…");
                        if (!await SelectOriginal(() => budget.HasTime)) return false;
                        revealed = window.NativeView.HasOlsSingleFilter ? await VerifyFocusedRow() : await Reveal();
                        if (!HasSelection()) return false;
                        if (revealed.Visible)
                        {
                            visibleAt = System.Diagnostics.Stopwatch.GetTimestamp();
                            window.Search.ShowNavigationStatus("已定位");
                        }
                        return true;
                    }

                    // Start with a fresh identity sample after the native reveal.
                    // Its duration alone is not evidence that Outlook kept the selection.
                    bool stable = false;
                    while (InTarget())
                    {
                        stable = await WaitForStableSelection(switchedAt, NavigationMilliseconds(), NavigationMilliseconds,
                            InTarget, HasSelection, Recover, () => Task.Delay(50, cancellation));
                        if (!stable) break;
                        var final = await Probe(true);
                        if (HasSelection())
                        {
                            if (final.Visible || revealed.Visible)
                                revealed = (final.Visible, revealed.InitiallyVisible, final.Reason);
                            break;
                        }
                        stable = false;
                        break;
                    }
                    if (!InTarget()) return;
                    if (!stable || !HasSelection())
                    {
                        Fail(NavigationReason.selection_overwritten, "已切到資料夾，未能保持原信選取");
                        return;
                    }
                }
                if (!InTarget()) return;
                if (!HasSelection())
                {
                    Fail(NavigationReason.selection_changed, "中央清單的選取已變更。");
                    return;
                }

                reason = revealed.Visible && reselected ? NavigationReason.selection_overwritten_recovered : revealed.Reason;
                if (!Current()) return;
                if (revealed.Visible && !visibleAt.HasValue) visibleAt = System.Diagnostics.Stopwatch.GetTimestamp();
                if (!revealed.Visible) visibleAt = null;
                window.Search.ShowNavigationStatus(revealed.Visible ? "已定位" :
                    revealed.Reason == NavigationReason.viewport_probe_timeout
                        ? "已選取原信，確認清單位置逾時。"
                        : "已選取原信，尚未確認畫面位置");
            }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { }
            catch (Exception error)
            {
                if (MailExtractor.Denied(error.HResult))
                {
                    reason = NavigationReason.access_denied;
                    ExplorerFailure(error);
                }
                else if (Current())
                {
                    if (error.HResult == MailExtractor.NotFound || error.HResult == OutlookIndex.InvalidReconcileEntryId)
                    {
                        card.LocationPending = true;
                        index.PublishLocationStatus(card.StoreId,new[]{card.EntryId},true);
                        Fail(NavigationReason.item_missing, "位置待確認，暫時無法定位原信。");
                    }
                    else
                    {
                        Fail(NavigationReason.provider_unavailable, "定位未完成，請檢查目前檢視。");
                        ExplorerFailure(error);
                    }
                }
            }
            finally
            {
                if (stop.Reason != NavigationReason.interrupted && reason != NavigationReason.access_denied)
                    reason = stop.Reason;
                else if (reason == NavigationReason.interrupted && !window.Closed && !cancellation.IsCancellationRequested &&
                    ForegroundShell() != window)
                    reason = NavigationReason.focus_lost;
                if (reason != NavigationReason.ok && reason != NavigationReason.selection_overwritten_recovered)
                    visibleAt = null;
                PaneTiming.RecordNavigation(click, selected, visibleAt, switched, expandedGroups, initiallySelectable,
                    initiallyVisible, reselected, reason, budget, preview, usedViewFilter,
                    PaneTiming.ElapsedMilliseconds(viewFilterStarted, viewFilterFinished));
                MailExtractor.Release(currentFolder);
                MailExtractor.Release(parent);
                MailExtractor.Release(item);
                bool ownsFolder = window.PendingFolderSequence == sequence;
                if (ownsFolder)
                {
                    window.PendingFolderStore = window.PendingFolderEntry = null;
                    window.PendingFolderSequence = 0;
                }
                if (!window.Closed && !accessDenied)
                {
                    RunExplorerAction(() =>
                    {
                        if (ownsFolder) window.Folders?.FolderSwitch();
                        QueueFilterActions(window);
                    });
                }
            }
        }

        private bool ConfirmTemporaryClear(WindowShell window, SearchCard card, long sequence, long epoch)
        {
            window.NativeDialog = true;
            try
            {
                var result = Forms.MessageBox.Show(new NativeOwner(window.Panel?.Handle ?? window.Handle),
                    "目前檢視篩選排除了這封信。要暫時清除篩選並定位嗎？之後可按「還原篩選」。",
                    "暫時清除篩選並定位", Forms.MessageBoxButtons.YesNo, Forms.MessageBoxIcon.Question,
                    Forms.MessageBoxDefaultButton.Button2);
                return result == Forms.DialogResult.Yes && CanNavigate(window, card, sequence, epoch);
            }
            finally { window.NativeDialog = false; QueueWindowRefresh(); }
        }

        private bool AtTargetFolder(WindowShell window, string store, string folderId)
        {
            Outlook.MAPIFolder folder = null;
            try
            {
                folder = window.Explorer.CurrentFolder;
                return folder != null && folder.StoreID == store && ownedSession.CompareEntryIDs(folder.EntryID, folderId);
            }
            finally { MailExtractor.Release(folder); }
        }

        private bool SelectedOriginal(WindowShell window, SearchCard card)
        {
            Outlook.Selection selection = null;
            object item = null;
            Outlook.MAPIFolder folder = null;
            try
            {
                selection = window.Explorer.Selection;
                if (selection == null || selection.Count != 1) return false;
                item = selection[1];
                if (!(item is Outlook.MailItem mail)) return false;
                folder = mail.Parent as Outlook.MAPIFolder;
                return folder?.StoreID == card.StoreId && ownedSession.CompareEntryIDs(mail.EntryID, card.EntryId);
            }
            finally { MailExtractor.Release(folder); MailExtractor.Release(item); MailExtractor.Release(selection); }
        }
    }
}
