using System;
using System.Linq;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Interop;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;

namespace OLS.AddIn
{
    internal sealed class ViewportProbeGate
    {
        internal const int DefaultBudgetMilliseconds = 1500;
        private Task pending;
        internal bool Busy => pending != null && !pending.IsCompleted;

        internal async Task<T> ReadHeader<T>(Func<T> read, Action<Exception> lateFailure) where T : class
        {
            if (Busy) return null;
            var probe = Task.Run(read);
            pending = probe;
            using var timer = new CancellationTokenSource();
            if (await Task.WhenAny(probe, Task.Delay(DefaultBudgetMilliseconds, timer.Token)) == probe)
            {
                timer.Cancel();
                return await probe;
            }
            _ = probe.ContinueWith(result =>
            {
                var error = result.Exception?.GetBaseException();
                if (error != null && MailExtractor.Denied(error.HResult)) lateFailure(error);
            }, CancellationToken.None, TaskContinuationOptions.OnlyOnFaulted, TaskScheduler.Default);
            return null;
        }

        internal async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> Run(
            Func<CancellationToken, Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)>> read,
            CancellationToken cancellation, Action<Exception> report, int milliseconds = DefaultBudgetMilliseconds)
        {
            if (cancellation.IsCancellationRequested) return (false,false,NavigationReason.interrupted);
            if (Busy) return (false,false,NavigationReason.viewport_probe_timeout);
            var lifetime = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
            var token = lifetime.Token;
            async Task<(bool, bool, NavigationReason)> Observe()
            {
                try { return await Task.Run(() => read(token),token); }
                catch (OperationCanceledException) when (token.IsCancellationRequested)
                { return (false,false,NavigationReason.interrupted); }
                catch (Exception error)
                {
                    report(error);
                    return (false,false,MailExtractor.Denied(error.HResult)
                        ? NavigationReason.access_denied : NavigationReason.provider_unavailable);
                }
            }

            var probe = Observe();
            pending = probe;
            using var timerStop = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
            try
            {
                if (await Task.WhenAny(probe,Task.Delay(milliseconds,timerStop.Token)) == probe)
                    return await probe;
                lifetime.Cancel();
                return (false,false,cancellation.IsCancellationRequested
                    ? NavigationReason.interrupted : NavigationReason.viewport_probe_timeout);
            }
            finally
            {
                timerStop.Cancel();
                // The callback may still use the linked token's wait handle. Dispose only on completion.
                _ = probe.ContinueWith(_ => lifetime.Dispose(),CancellationToken.None,
                    TaskContinuationOptions.ExecuteSynchronously,TaskScheduler.Default);
            }
        }
    }

    internal sealed class HeaderArrows : IDisposable
    {
        private readonly IntPtr explorer;
        private readonly Action open;
        internal Func<bool> IsForeground;
        private Rect covered = Rect.Empty;
        private Rect[] anchors = Array.Empty<Rect>();
        private IntPtr nativeHeader, nativeList;
        private Rect headerGestureArea = Rect.Empty;

        internal bool AffectsHeader(IntPtr handle,int objectId) =>
            (nativeHeader != IntPtr.Zero && nativeHeader != nativeList && handle == nativeHeader) ||
            (objectId == -6 && (handle == nativeList || handle == explorer)); // OBJID_HSCROLL

        internal bool IsHeaderGesture(Point screenPoint) => enabled && headerGestureArea.Contains(screenPoint);
        internal AutomationElement MailList => mailList;
        internal AutomationElement Header => header;
        private readonly Action<Exception> failure;
        private readonly ViewportProbeGate probe;
        private readonly DispatcherTimer debounce;
        private readonly Canvas canvas = new Canvas();
        private readonly List<Button> buttons = new List<Button>();
        private ExplorerOverlay strip;
        private AutomationElement header, mailList;
        private Rect[] displayed = Array.Empty<Rect>();
        private bool enabled, reading, discovered, dirty, disposed;
        private long version, viewVersion;
        private int discoveryRetries;
        internal long InvalidationCount { get; private set; }
        internal long ProbeCount { get; private set; }
        internal double ProbeMilliseconds { get; private set; }
        private static long nextProbeOwner;
        private readonly long probeOwner = System.Threading.Interlocked.Increment(ref nextProbeOwner);

        internal HeaderArrows(IntPtr explorer, Action open, Action<Exception> failure, ViewportProbeGate probe = null)
        {
            this.explorer = explorer;
            this.open = open;
            this.failure = failure;
            this.probe = probe ?? new ViewportProbeGate();
            debounce = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(150) };
            debounce.Tick += Refresh;
        }

        internal void SetCovered(Rect panel)
        {
            if (covered == panel) return;
            covered = panel;
            if (enabled && !dirty) DrawUncovered();
        }

        internal void SetVisible(bool visible)
        {
            if (!visible) { Hide(); return; }
            if (enabled || disposed) return;
            enabled = true;
            InvalidateGeometry();
        }

        internal void ResetHeader()
        {
            header = mailList = null;
            nativeHeader = nativeList = IntPtr.Zero;
            headerGestureArea = Rect.Empty;
            discovered = false;
            discoveryRetries = 0;
            viewVersion++;
            anchors = Array.Empty<Rect>();
            strip?.Hide();
            InvalidateGeometry();
        }

        internal void InvalidateGeometry()
        {
            InvalidationCount++;
            dirty = true;
            version++;
            debounce.Stop();
            if (enabled && !disposed && !reading) debounce.Start();
        }

        private async void Refresh(object sender, EventArgs args)
        {
            debounce.Stop();
            if (reading || !enabled || disposed) return;
            if (IsForeground?.Invoke() != true) { dirty = true; return; }
            reading = true;
            ProbeCount++;
            long probeStarted = System.Diagnostics.Stopwatch.GetTimestamp();
            dirty = false;
            long ticket = version, view = viewVersion;
            var list = mailList;
            var head = header;
            bool discover = !discovered;
            IntPtr headerHandle = IntPtr.Zero, listHandle = IntPtr.Zero;
            try
            {
                Rect[] positions = await probe.ReadHeader(() =>
                {
                    if (discover) list = CentralMailList.Find(explorer, out head);
                    if (list != null) listHandle = new IntPtr(list.Current.NativeWindowHandle);
                    if (head != null) headerHandle = new IntPtr(head.Current.NativeWindowHandle);
                    return list == null ? Array.Empty<Rect>() : Anchors(list, head);
                }, error => debounce.Dispatcher.BeginInvoke(new Action(() => failure(error))));
                if (disposed || view != viewVersion || positions == null) return;
                mailList = list;
                header = head;
                discovered = list != null;
                nativeHeader = headerHandle;
                nativeList = listHandle;
                if (enabled && ticket == version && IsForeground?.Invoke() == true)
                {
                    anchors = positions;
                    var area = ExplorerWindowInterop.ClientArea(explorer);
                    headerGestureArea = positions.Length == 0 || area.IsEmpty ? Rect.Empty :
                        new Rect(area.Left,positions.Min(position => position.Top) - 8,area.Width,
                            positions.Max(position => position.Bottom) - positions.Min(position => position.Top) + 16);
                    DrawUncovered();
                }
                if (positions.Length == 0 && discoveryRetries++ == 0) { discovered = false; dirty = true; }
            }
            catch (Exception error)
            {
                if (MailExtractor.Denied(error.HResult)) { failure(error); return; }
                if (disposed || view != viewVersion) return;
                strip?.Hide();
                if (error is ElementNotAvailableException || error is InvalidOperationException ||
                    (error is COMException && (error.HResult == unchecked((int)0x80010108) ||
                     error.HResult == unchecked((int)0x80010001) || error.HResult == unchecked((int)0x8001010A))))
                {
                    header = mailList = null;
                    discovered = false;
                    if (discoveryRetries++ == 0) dirty = true;
                }
                else { displayed = Array.Empty<Rect>(); failure(error); }
            }
            finally
            {
                ProbeMilliseconds += (System.Diagnostics.Stopwatch.GetTimestamp() - probeStarted) * 1000d /
                    System.Diagnostics.Stopwatch.Frequency;
                PaneTiming.RecordHeaderProbe(probeOwner, InvalidationCount, ProbeCount, ProbeMilliseconds);
                reading = false;
                if (dirty && enabled && !disposed) debounce.Start();
            }
        }

        private Rect[] Anchors(AutomationElement list, AutomationElement head)
        {
            Rect client = ExplorerWindowInterop.ClientArea(explorer);
            Rect grid = Rect.Intersect(client, list.Current.BoundingRectangle);
            if (grid.IsEmpty) return Array.Empty<Rect>();
            double scale = ExplorerWindowInterop.Scale(explorer);
            Rect[] columns = CentralMailList.ColumnBounds(head);
            if (columns.Length == 0 && list.TryGetCurrentPattern(TablePattern.Pattern,out object table))
                columns = ((TablePattern)table).Current.GetColumnHeaders().Where(item => !item.Current.IsOffscreen)
                    .Select(item => item.Current.BoundingRectangle).Where(rect => !rect.IsEmpty).ToArray();
            if (columns.Length == 0) columns = AccessibleColumns.Read(list.Current.NativeWindowHandle, grid, scale);
            // Some providers expose the header as an adjacent sibling above the grid.
            Rect stripBounds = new Rect(grid.Left - 2 * scale,grid.Top - 32 * scale,
                grid.Width + 4 * scale,64 * scale);
            if (head != null)
            {
                Rect headerBounds = head.Current.BoundingRectangle;
                if (!headerBounds.IsEmpty)
                    stripBounds = new Rect(stripBounds.Left, headerBounds.Top, stripBounds.Width,headerBounds.Height);
            }

            if (columns.Length == 0 && head != null)
            {
                // A provider can publish a single arrangement header with no per-column children.
                Rect arrangement = head.Current.BoundingRectangle;
                if (!arrangement.IsEmpty && !head.Current.IsOffscreen && arrangement.Width >= 120 * scale &&
                    arrangement.Height >= 16 * scale && arrangement.Height <= 40 * scale)
                    columns = new[] { arrangement };
            }

            return columns.Where(rect => !rect.IsEmpty && rect.Height >= 16 * scale)
                .Select(rect => (Column: rect, Visible: Rect.Intersect(rect, stripBounds)))
                .Where(rect => !rect.Visible.IsEmpty && rect.Visible.Width >= 52 * scale)
                .Select(rect => new Rect(rect.Column.Right - 24 * scale, rect.Column.Top + (rect.Column.Height - 15 * scale) / 2,
                    15 * scale,15 * scale))
                .Where(arrow => client.Contains(arrow) && stripBounds.Contains(arrow))
                .Distinct().ToArray();
        }

        private void DrawUncovered() => Draw(anchors.Where(rect => covered.IsEmpty || !covered.IntersectsWith(rect)).ToArray());

        private Button AddButton()
        {
            int index = buttons.Count;
            var button = new Button { Content = "▾", FontSize = 11, Padding = new Thickness(0),
                Background = Brushes.WhiteSmoke, Foreground = Brushes.DimGray,
                BorderThickness = new Thickness(0), Focusable = false, IsTabStop = false };
            AutomationProperties.SetName(button, "Outlook 檢視篩選");
            button.Click += (_, __) =>
            {
                if (!enabled || disposed || index >= displayed.Length ||
                    IsForeground?.Invoke() != true ||
                    !ExplorerWindowInterop.GetCursorPos(out var cursor)) return;
                if (displayed[index].Contains(cursor.X, cursor.Y) &&
                    ExplorerWindowInterop.WindowFromPoint(cursor) == new WindowInteropHelper(strip).Handle) open();
            };
            buttons.Add(button);
            canvas.Children.Add(button);
            return button;
        }

        private void Draw(Rect[] positions)
        {
            if (positions.Length == 0) { displayed = positions; strip?.Hide(); return; }
            if (strip?.IsVisible == true && displayed.SequenceEqual(positions)) return;
            displayed = positions;
            if (strip == null) strip = new ExplorerOverlay(explorer, canvas, point => displayed.Any(rect => rect.Contains(point)));
            Rect bounds = positions.Aggregate((a, b) => Rect.Union(a, b));
            ExplorerWindowInterop.Position(strip, bounds);
            double scale = HwndSource.FromHwnd(new WindowInteropHelper(strip).Handle).CompositionTarget.TransformToDevice.M11;
            for (int i = 0; i < positions.Length; i++)
            {
                Rect r = positions[i];
                Button button = i < buttons.Count ? buttons[i] : AddButton();
                Canvas.SetLeft(button, (r.Left - bounds.Left) / scale);
                Canvas.SetTop(button, (r.Top - bounds.Top) / scale);
                button.Width = r.Width / scale;
                button.Height = r.Height / scale;
                button.Visibility = Visibility.Visible;
            }
            for (int i = positions.Length; i < buttons.Count; i++) buttons[i].Visibility = Visibility.Collapsed;
            if (!strip.IsVisible) strip.Show();
        }

        internal void Hide()
        {
            if (!enabled) return;
            enabled = false;
            version++;
            debounce.Stop();
            strip?.Hide();
        }

        public void Dispose()
        {
            disposed = true;
            Hide();
            debounce.Tick -= Refresh;
            strip?.Close();
            header = mailList = null;
        }
    }

    internal static class CentralMailList
    {
        private static PropertyCondition Is(ControlType type) =>
            new PropertyCondition(AutomationElement.ControlTypeProperty,type);

        internal static Rect[] ColumnBounds(AutomationElement header) => header == null ? Array.Empty<Rect>() :
            header.FindAll(TreeScope.Descendants,Is(ControlType.HeaderItem)).Cast<AutomationElement>()
                .Where(item => !item.Current.IsOffscreen).Select(item => item.Current.BoundingRectangle).ToArray();

        internal static AutomationElement Find(IntPtr explorer, out AutomationElement header)
        {
            header = null;
            var root = AutomationElement.FromHandle(explorer);
            if (root == null) return null;
            Rect area = ExplorerWindowInterop.ClientArea(explorer);
            var list = root.FindAll(TreeScope.Descendants,new PropertyCondition(AutomationElement.ClassNameProperty,"SuperGrid"))
                .Cast<AutomationElement>().Where(grid => !grid.Current.IsOffscreen)
                .Select(grid => (Grid: grid, Visible: Rect.Intersect(area,grid.Current.BoundingRectangle)))
                .Where(candidate => !candidate.Visible.IsEmpty && candidate.Visible.Width >= 100 && candidate.Visible.Height >= 50)
                .OrderByDescending(candidate => candidate.Visible.Width * candidate.Visible.Height)
                .FirstOrDefault().Grid;
            if (list == null) return null;
            header = list.FindFirst(TreeScope.Descendants,Is(ControlType.Header));
            if (header == null)
            {
                var parent = TreeWalker.ControlViewWalker.GetParent(list);
                Rect grid = list.Current.BoundingRectangle;
                double scale = ExplorerWindowInterop.Scale(explorer);
                header = parent?.FindAll(TreeScope.Children,Is(ControlType.Header)).Cast<AutomationElement>()
                    .FirstOrDefault(candidate =>
                    {
                        Rect bounds = candidate.Current.BoundingRectangle;
                        return !candidate.Current.IsOffscreen && !bounds.IsEmpty && bounds.Right > grid.Left &&
                            bounds.Left < grid.Right && Math.Abs(bounds.Bottom - grid.Top) <= 32 * scale;
                    });
            }
            return list;
        }

        internal enum ProbeStage
        {
            none, find_viewport, selected_row, selection_retry, rank_estimate, ranked_viewport, verify_visibility
        }

        internal sealed class ScrollBudget
        {
            private const int TimeLimitMilliseconds = 1600;
            private const int CrossFolderProbeMilliseconds = 3000;
            private const int CrossFolderVerifyMilliseconds = 2500;
            private readonly bool crossFolder;
            private readonly Func<long> now;
            private long? probeStartedAt;
            private long? crossFolderProbeStartedAt;
            private long? motionStartedAt;
            private long motionElapsed;
            private bool motionStarted;
            private bool verifyOnly;
            private ProbeStage probeStage;
            private int steps;
            private int reversals;
            private bool centered;
            private bool changedPoint;
            private bool stepLimitHit;
            private int previousDirection;
            internal ScrollBudget() : this(false) { }
            internal ScrollBudget(bool crossFolder) : this(crossFolder, () =>
                (long)(System.Diagnostics.Stopwatch.GetTimestamp() * (1000d / System.Diagnostics.Stopwatch.Frequency))) { }

            internal ScrollBudget(Func<long> now) : this(false, now) { }
            internal ScrollBudget(bool crossFolder, Func<long> now)
            {
                this.crossFolder = crossFolder;
                this.now = now;
            }

            internal void BeginProbe(bool verifyOnly)
            {
                this.verifyOnly = verifyOnly;
                probeStartedAt = now();
                probeStage = verifyOnly ? ProbeStage.verify_visibility : ProbeStage.find_viewport;
                if (motionStarted && !verifyOnly) motionStartedAt = probeStartedAt;
                else if (!verifyOnly && crossFolder && !crossFolderProbeStartedAt.HasValue)
                    crossFolderProbeStartedAt = probeStartedAt;
            }

            internal void EndProbe()
            {
                if (motionStartedAt.HasValue) motionElapsed += now() - motionStartedAt.Value;
                motionStartedAt = probeStartedAt = null;
                verifyOnly = false;
            }

            private long MotionMilliseconds => motionElapsed + (motionStartedAt.HasValue ? now() - motionStartedAt.Value : 0);
            private bool UsingMotionTime => motionStarted && !verifyOnly;
            private bool IsCrossFolderPreparation => crossFolder && !verifyOnly;
            private int PreparationLimit => verifyOnly
                ? (crossFolder ? CrossFolderVerifyMilliseconds : TimeLimitMilliseconds)
                : (crossFolder ? CrossFolderProbeMilliseconds : TimeLimitMilliseconds);
            private long PreparationMilliseconds
            {
                get
                {
                    var start = IsCrossFolderPreparation ? crossFolderProbeStartedAt : probeStartedAt;
                    return start.HasValue ? now() - start.Value : 0;
                }
            }

            internal void MarkProbeStage(ProbeStage stage)
            {
                if (!verifyOnly) probeStage = stage;
            }

            internal ProbeStage ProbeTimeoutStage { get; private set; }
            internal long? ProbeElapsedMs { get; private set; }
            internal int? ProbeLimitMs { get; private set; }
            internal bool HasTime => RemainingMilliseconds > 0;
            internal int RemainingMilliseconds => UsingMotionTime
                ? (int)Math.Max(0, TimeLimitMilliseconds - MotionMilliseconds)
                : (int)Math.Max(0, PreparationLimit - PreparationMilliseconds);
            internal NavigationReason TimeoutReason
            {
                get
                {
                    if (UsingMotionTime) return NavigationReason.budget_exhausted;
                    if (!ProbeElapsedMs.HasValue)
                    {
                        ProbeTimeoutStage = probeStage;
                        ProbeElapsedMs = PreparationMilliseconds;
                        ProbeLimitMs = PreparationLimit;
                    }
                    return NavigationReason.viewport_probe_timeout;
                }
            }
            internal bool Correcting => reversals > 0;
            internal int NativeSteps { get; set; }
            internal int ClosedLoopSteps { get; set; }
            internal NativeScrollStop NativeStop { get; set; }
            internal double? ScrollStart { get; private set; }
            internal double? ScrollEnd { get; private set; }
            internal double? ScrollMax { get; private set; }
            internal int? ClosedLoopDirection { get; set; }
            internal ViewportAnchorEvidence Anchor { get; set; }
            private DateScrollbar.Position firstPosition;

            internal void ObserveScroll(DateScrollbar.Position position)
            {
                if (!position.IsUsable) return;
                if (!ScrollStart.HasValue)
                {
                    firstPosition = position;
                    ScrollStart = position.Value;
                    ScrollMax = position.Maximum;
                }
                if (firstPosition.SameRange(position)) ScrollEnd = position.Value;
            }

            internal NavigationBudgetStop StopCause => stepLimitHit ? NavigationBudgetStop.step_limit :
                MotionMilliseconds >= TimeLimitMilliseconds ? NavigationBudgetStop.time_limit : NavigationBudgetStop.none;
            internal bool TakeStep()
            {
                if (verifyOnly || !HasTime) return false;
                if (steps >= 20)
                {
                    stepLimitHit = true;
                    return false;
                }
                if (!motionStarted)
                {
                    motionStarted = true;
                    motionStartedAt = now();
                }
                steps++;
                return true;
            }

            internal bool Reverse()
            {
                if (reversals >= 2) return false;
                reversals++;
                return true;
            }

            internal bool TrackDirection(int direction)
            {
                if (previousDirection != 0 && previousDirection != direction && !Reverse()) return false;
                previousDirection = direction;
                return true;
            }

            internal bool TryCenter()
            {
                if (centered) return false;
                centered = true;
                return true;
            }

            internal bool TryChangePoint()
            {
                if (changedPoint) return false;
                changedPoint = true;
                return true;
            }
        }

        internal static async Task<(bool Visible, bool InitiallyVisible, NavigationReason Reason)> RevealSelection(IntPtr explorer,
            AutomationElement list, AutomationElement header, Rect panel, Rect ball, Func<bool> current,
            Func<Task<bool>> checkSelection, CancellationToken cancellation, ScrollBudget budget,
            NativeFolderView.DateRank? dateRank = null, bool verifyOnly = false)
        {
            var interrupted = (false, false, NavigationReason.interrupted);
            if (!current()) return interrupted;
            if (!budget.HasTime) return (false, false, budget.TimeoutReason);
            budget.MarkProbeStage(dateRank.HasValue ? ProbeStage.ranked_viewport : ProbeStage.find_viewport);
            if (list == null || list.Current.IsOffscreen) list = Find(explorer, out header);
            if (!current()) return interrupted;
            if (!budget.HasTime) return (false, false, budget.TimeoutReason);
            if (list == null || !list.TryGetCurrentPattern(SelectionPattern.Pattern, out object pattern))
                return (false, false, NavigationReason.provider_unavailable);

            var selection = (SelectionPattern)pattern;
            AutomationElement SelectedRow()
            {
                if (!current() || !budget.HasTime) return null;
                var rows = selection.Current.GetSelection();
                return current() && budget.HasTime && rows.Length == 1 ? rows[0] : null;
            }

            NavigationReason RowVisibility(AutomationElement row) =>
                IsRowVisible(explorer, list, header, panel, ball, row);

            // UIA is read-only here. Virtualize/scroll provider calls cannot be interrupted.
            // A guarded Win32 wheel step below is the only visual mutation this probe can request.
            AutomationElement VisibleSelected()
            {
                var row = SelectedRow();
                return row != null && RowVisibility(row) == NavigationReason.ok && current() ? row : null;
            }

            if (!dateRank.HasValue) budget.MarkProbeStage(ProbeStage.selected_row);
            var selected = SelectedRow();
            if (verifyOnly)
            {
                var visibility = selected == null ? NavigationReason.row_unconfirmed : RowVisibility(selected);
                if (!budget.HasTime) return (false, false, budget.TimeoutReason);
                return current() ? (visibility == NavigationReason.ok, false, visibility) : interrupted;
            }
            if (selected == null && dateRank == null)
            {
                foreach (int delay in new[] { 25, 40 })
                {
                    if (!current() || !budget.HasTime || cancellation.WaitHandle.WaitOne(
                        Math.Min(delay, budget.RemainingMilliseconds))) break;
                    selected = SelectedRow();
                    if (selected != null) break;
                }
            }
            if (!current()) return interrupted;
            if (!budget.HasTime) return (false, false, budget.TimeoutReason);
            if (selected != null)
            {
                var visibility = RowVisibility(selected);
                if (!current()) return interrupted;
                if (visibility == NavigationReason.ok || visibility == NavigationReason.covered_by_panel)
                    return (visibility == NavigationReason.ok, dateRank == null && visibility == NavigationReason.ok, visibility);
            }
            if (!dateRank.HasValue) return current() ? (false, false, NavigationReason.rank_null) : interrupted;

            var result = await RevealByDate(explorer, list, header, panel, ball, dateRank.Value, VisibleSelected,
                row => Task.FromResult(RowVisibility(row)), current, checkSelection, cancellation, budget).ConfigureAwait(false);
            return current() ? (result == NavigationReason.ok, false, result) : interrupted;
        }

        private static async Task<NavigationReason> RevealByDate(IntPtr explorer, AutomationElement list, AutomationElement header,
            Rect panel, Rect ball, NativeFolderView.DateRank rank, Func<AutomationElement> selected,
            Func<AutomationElement, Task<NavigationReason>> revealRow, Func<bool> current, Func<Task<bool>> checkSelection,
            CancellationToken cancellation, ScrollBudget budget)
        {
            if (!current()) return NavigationReason.interrupted;
            list.TryGetCurrentPattern(ScrollPattern.Pattern, out object scrollPattern);
            var scroll = scrollPattern as ScrollPattern;
            double viewSize = scroll?.Current.VerticalViewSize ?? -1;

            var viewport = RowViewport(explorer, list, header);
            if (viewport.IsEmpty) return NavigationReason.viewport_unmeasurable;
            int visibleRows = EstimateVisibleRows(rank.Total, viewSize,
                viewport.Height, MedianVisibleRowHeight(list, viewport, current));
            if (visibleRows == 0) return NavigationReason.viewport_unmeasurable;

            double scale = ExplorerWindowInterop.Scale(explorer);
            double scrollbarWidth = ExplorerWindowInterop.VerticalScrollbarWidth(explorer);
            var points = WheelPoints(viewport, panel, ball, scrollbarWidth, scale).ToArray();
            if (points.Length == 0) return NavigationReason.covered_by_panel;
            var grid = new IntPtr(list.Current.NativeWindowHandle);
            if (!ExplorerWindowInterop.TryGetMailGrid(explorer, grid, points, out grid, out Point wheelPoint))
                return NavigationReason.provider_unavailable;

            int range = rank.Total - visibleRows;
            double lower = ClampPercent(100d * (rank.First - visibleRows + 1) / range);
            double upper = ClampPercent(100d * rank.Last / range);
            bool UnobscuredGridPoint(Point point) =>
                viewport.Contains(point) && point.X < viewport.Right - scrollbarWidth &&
                !panel.Contains(point) && !ball.Contains(point) &&
                ExplorerWindowInterop.TryGetMailGrid(explorer, grid, new[] { point }, out IntPtr hit, out _) && hit == grid;
            var scrollbar = DateScrollbar.Find(grid, list, scale, () => current() && budget.HasTime);
            void ObserveScrollbar()
            {
                if (scrollbar != null && current()) budget.ObserveScroll(scrollbar.Read());
            }
            ObserveScrollbar();
            var dateColumn = ViewportDateAnchor.FindDateColumn(list, rank.Sent, () => current() && budget.HasTime);

            // Providers reporting a full or unknown view can also leave the
            // percentage unchanged, so fall back to ViewportDateAnchor closed-loop wheel steps.
            if (!current()) return NavigationReason.interrupted;
            if (!budget.HasTime) return budget.TimeoutReason;
            int lines = System.Windows.Forms.SystemInformation.MouseWheelScrollLines;
            if (lines <= 0) return NavigationReason.wheel_scroll_unsupported;
            bool scrollable = scroll != null && scroll.Current.VerticallyScrollable;
            double at = scrollable ? scroll.Current.VerticalScrollPercent : double.NaN;
            double initialPercent = ValidPercent(at) ? at : double.NaN;
            if (!ValidPercent(initialPercent) && scrollbar != null)
            {
                var pos = scrollbar.Read();
                if (pos.IsUsable) initialPercent = ClampPercent(100d * (pos.Value - pos.Minimum) / (pos.Maximum - pos.Minimum));
            }
            double percentPerNotch = 100d * lines / range;
            int pageNotches = Math.Max(1, visibleRows / lines);

            return await RevealByWheelCore(
                lower,
                upper,
                initialPercent,
                pageNotches,
                percentPerNotch,
                false,
                () => scrollable && current() ? scroll.Current.VerticalScrollPercent : double.NaN,
                () => FirstVisibleRow(list, viewport, current),
                (a, b) => Automation.Compare(a, b),
                null,
                deltaNotches => ExplorerWindowInterop.ScrollMailGrid(explorer, grid, wheelPoint, deltaNotches,
                    current, budget.RemainingMilliseconds),
                () =>
                {
                    Point previous = wheelPoint;
                    return ExplorerWindowInterop.TryGetMailGrid(explorer, grid,
                        points.Where(point => (point - previous).Length >= 12 * scale),
                        out IntPtr retryGrid, out wheelPoint) && retryGrid == grid;
                },
                ObserveScrollbar,
                selected,
                revealRow,
                () =>
                {
                    budget.Anchor = ViewportDateAnchor.InspectWithEvidence(list, viewport, rank.TargetLocal,
                        rank.Descending, rank.Sent, UnobscuredGridPoint, () => current() && budget.HasTime, dateColumn);
                    return budget.Anchor.Direction;
                },
                current,
                checkSelection,
                cancellation,
                budget).ConfigureAwait(false);
        }

        private static AutomationElement FirstVisibleRow(AutomationElement list, Rect viewport, Func<bool> current)
        {
            if (list == null || viewport.IsEmpty || !current()) return null;
            var walker = TreeWalker.RawViewWalker;
            int visited = 0;
            AutomationElement topRow = null;
            double topY = double.PositiveInfinity;

            void Scan(AutomationElement container, int depth)
            {
                if (visited >= 24 || !current()) return;
                try
                {
                    for (var node = walker.GetFirstChild(container); node != null && visited < 24 && current();
                        node = walker.GetNextSibling(node))
                    {
                        visited++;
                        var props = node.Current;
                        var ct = props.ControlType;
                        if (ct == ControlType.Group || props.ClassName == "GroupHeader")
                        {
                            if (depth < 2) Scan(node, depth + 1);
                            continue;
                        }
                        if ((ct == ControlType.DataItem || ct == ControlType.ListItem) && !props.IsOffscreen)
                        {
                            Rect bounds = props.BoundingRectangle;
                            Rect visible = Rect.Intersect(viewport, bounds);
                            if (!visible.IsEmpty && visible.Height >= 2 && visible.Width >= 2 && bounds.Top < topY)
                            {
                                topY = bounds.Top;
                                topRow = node;
                            }
                        }
                    }
                }
                catch (Exception error) when (!MailExtractor.Denied(error.HResult) &&
                    (error is ElementNotAvailableException || error is InvalidOperationException ||
                     error is System.Runtime.InteropServices.COMException)) { }
            }

            Scan(list, 0);
            return topRow;
        }

        internal static async Task<NavigationReason> RevealByWheelCore<TRow>(
            double lower, double upper, double initialPercent, int pageNotches, double percentPerNotch,
            bool initialCanSetScrollPercent,
            Func<double> readScrollPercent,
            Func<TRow> readTopVisibleRow,
            Func<TRow, TRow, bool> sameRow,
            Func<double, bool> trySetScrollPercent,
            Func<int, bool> sendWheel,
            Func<bool> tryChangeWheelPoint,
            Action observeScrollbar,
            Func<TRow> selected,
            Func<TRow, Task<NavigationReason>> revealRow,
            Func<ViewportDirection> readViewportDirection,
            Func<bool> current,
            Func<Task<bool>> checkSelection,
            CancellationToken cancellation,
            ScrollBudget budget) where TRow : class
        {
            budget.NativeStop = NativeScrollStop.none;
            bool canSetScrollPercent = initialCanSetScrollPercent;
            bool retryingPoint = false;
            double at = readScrollPercent();
            if (!ValidPercent(at)) at = initialPercent;
            double stepPerNotch = percentPerNotch;

            NavigationReason NoSafeStep(NativeScrollStop stop)
            {
                budget.NativeStop = stop;
                return NavigationReason.dir_zero;
            }

            async Task<NavigationReason> RevealInBudget(TRow row)
            {
                if (!current()) return NavigationReason.interrupted;
                if (!budget.HasTime) return budget.TimeoutReason;
                var result = await revealRow(row).ConfigureAwait(false);
                if (!current()) return NavigationReason.interrupted;
                return budget.HasTime ? result : budget.TimeoutReason;
            }

            while (current())
            {
                if (!budget.HasTime) return budget.TimeoutReason;
                observeScrollbar?.Invoke();
                var row = selected();
                if (!current()) return NavigationReason.interrupted;
                if (!budget.HasTime) return budget.TimeoutReason;
                if (row != null) return await RevealInBudget(row).ConfigureAwait(false);

                bool usedClosedLoop = budget.ClosedLoopSteps > 0;
                bool hasPercent = ValidPercent(at) && stepPerNotch > 0 && lower <= upper;
                int direction = 0;
                int notches = 0;

                if (!usedClosedLoop && hasPercent)
                {
                    double aim = (lower + upper) / 2d;
                    bool inRange = at >= lower && at <= upper;
                    if (inRange && !retryingPoint)
                    {
                        foreach (int delay in new[] { 25, 50 })
                        {
                            if (!current() || !budget.HasTime || cancellation.WaitHandle.WaitOne(
                                Math.Min(delay, budget.RemainingMilliseconds))) break;
                            row = selected();
                            if (!current()) return NavigationReason.interrupted;
                            if (row != null) return await RevealInBudget(row).ConfigureAwait(false);
                        }
                        if (!current()) return NavigationReason.interrupted;
                        if (!budget.HasTime) return budget.TimeoutReason;

                        int centerNotches = CenterNotches(aim - at, stepPerNotch, pageNotches);
                        if (centerNotches > 0 && budget.TryCenter())
                        {
                            direction = Math.Sign(aim - at);
                            if (!budget.TrackDirection(direction)) return NavigationReason.overshoot;
                            notches = centerNotches;
                        }
                        else
                        {
                            usedClosedLoop = true;
                        }
                    }
                    else
                    {
                        direction = Math.Sign(aim - at);
                        if (direction == 0)
                        {
                            usedClosedLoop = true;
                        }
                        else
                        {
                            double nearEdgeDistance = at < lower ? lower - at : at - upper;
                            double pagePercent = Math.Max(stepPerNotch, pageNotches * stepPerNotch);
                            if (canSetScrollPercent && !budget.Correcting && !retryingPoint &&
                                nearEdgeDistance > 2 * pagePercent)
                            {
                                double nearEdge = at < lower ? lower : upper;
                                double jumpTarget = ClampPercent(at + (nearEdge - at) * 0.8);
                                if (Math.Sign(jumpTarget - at) == direction)
                                {
                                    if (!budget.TrackDirection(direction)) return NavigationReason.overshoot;
                                    var guard = await CheckScroll(current, checkSelection, budget).ConfigureAwait(false);
                                    if (guard != NavigationReason.ok) return guard;
                                    TRow beforeJumpTop = readTopVisibleRow != null ? readTopVisibleRow() : null;
                                    if (!budget.TakeStep()) return budget.TimeoutReason;
                                    bool jumped = trySetScrollPercent != null && trySetScrollPercent(jumpTarget);
                                    if (!current()) return NavigationReason.interrupted;
                                    if (!budget.HasTime) return budget.TimeoutReason;
                                    if (!jumped)
                                    {
                                        canSetScrollPercent = false;
                                        continue;
                                    }
                                    budget.NativeSteps++;
                                    double afterJumpAt = at;
                                    TRow afterJumpTop = null;
                                    bool jumpRowChanged = false;
                                    bool jumpRowUnchanged = false;
                                    bool jumpPercentMoved = false;
                                    bool jumpSettled = WaitForScrollReadback(false,
                                        delay => current() && budget.HasTime &&
                                            !cancellation.WaitHandle.WaitOne(Math.Min(delay, budget.RemainingMilliseconds)) && current(),
                                        () =>
                                        {
                                            if (!current() || !budget.HasTime) return false;
                                            row = selected();
                                            afterJumpAt = readScrollPercent();
                                            afterJumpTop = readTopVisibleRow != null ? readTopVisibleRow() : null;
                                            jumpRowChanged = beforeJumpTop != null && afterJumpTop != null &&
                                                !sameRow(beforeJumpTop, afterJumpTop);
                                            jumpRowUnchanged = beforeJumpTop != null && afterJumpTop != null &&
                                                sameRow(beforeJumpTop, afterJumpTop);
                                            jumpPercentMoved = ValidPercent(afterJumpAt) &&
                                                direction * (afterJumpAt - at) >= 0.001;
                                            return row != null || jumpRowChanged || (jumpPercentMoved && !jumpRowUnchanged);
                                        });
                                    if (!current()) return NavigationReason.interrupted;
                                    if (row != null) return await RevealInBudget(row).ConfigureAwait(false);
                                    if (!budget.HasTime) return budget.TimeoutReason;
                                    if (!jumpSettled || jumpRowUnchanged || (!jumpRowChanged && !jumpPercentMoved))
                                    {
                                        canSetScrollPercent = false;
                                        continue;
                                    }
                                    if (ValidPercent(afterJumpAt)) at = afterJumpAt;
                                    observeScrollbar?.Invoke();
                                    continue;
                                }
                            }
                            if (!budget.TrackDirection(direction)) return NavigationReason.overshoot;
                            notches = inRange
                                ? Math.Max(1, CenterNotches(aim - at, stepPerNotch, pageNotches))
                                : WheelNotches(Math.Abs(aim - at), stepPerNotch, budget.Correcting);
                        }
                    }
                }
                else
                {
                    usedClosedLoop = true;
                }

                if (usedClosedLoop)
                {
                    var hint = readViewportDirection != null ? readViewportDirection() : ViewportDirection.Unknown;
                    if (!current()) return NavigationReason.interrupted;
                    if (!budget.HasTime) return budget.TimeoutReason;
                    if (hint == ViewportDirection.InBand) return NoSafeStep(NativeScrollStop.crossed_target_band);
                    if (hint == ViewportDirection.Unknown) return NoSafeStep(NativeScrollStop.viewport_direction_unknown);

                    direction = hint == ViewportDirection.Up ? -1 : 1;
                    budget.ClosedLoopDirection = direction;
                    if (!budget.TrackDirection(direction)) return NavigationReason.overshoot;
                    int pages = budget.ClosedLoopSteps > 0 && !budget.Correcting &&
                        budget.Anchor.DeltaDays.HasValue && Math.Abs(budget.Anchor.DeltaDays.Value) >= 3 ? 2 : 1;
                    notches = Math.Max(1, Math.Min(ExplorerWindowInterop.MaximumWheelNotches, Math.Max(1, pageNotches) * pages));
                }

                var wheelGuard = await CheckScroll(current, checkSelection, budget).ConfigureAwait(false);
                if (wheelGuard != NavigationReason.ok) return wheelGuard;
                TRow beforeTop = readTopVisibleRow != null ? readTopVisibleRow() : null;
                if (!budget.TakeStep()) return budget.TimeoutReason;
                bool sent = sendWheel(-direction * notches);
                if (!current()) return NavigationReason.interrupted;
                if (sent)
                {
                    budget.NativeSteps++;
                    if (usedClosedLoop) budget.ClosedLoopSteps++;
                }

                double after = at;
                TRow afterTop = null;
                bool rowChanged = false;
                bool rowUnchanged = false;
                bool percentMoved = false;
                bool settled = WaitForScrollReadback(sent,
                    delay => current() && (delay == 0 || budget.HasTime) &&
                        !cancellation.WaitHandle.WaitOne(Math.Min(delay, budget.RemainingMilliseconds)) && current(),
                    () =>
                    {
                        if (!current() || !budget.HasTime) return false;
                        row = selected();
                        if (row != null) return true;
                        if (!sent || !current()) return false;
                        after = readScrollPercent();
                        afterTop = readTopVisibleRow != null ? readTopVisibleRow() : null;
                        rowChanged = beforeTop != null && afterTop != null && !sameRow(beforeTop, afterTop);
                        rowUnchanged = beforeTop != null && afterTop != null && sameRow(beforeTop, afterTop);
                        percentMoved = ValidPercent(after) && ValidPercent(at) && direction * (after - at) >= 0.001;
                        return rowChanged || (percentMoved && !rowUnchanged);
                    });
                if (!current()) return NavigationReason.interrupted;
                if (row != null) return await RevealInBudget(row).ConfigureAwait(false);
                if (!budget.HasTime) return budget.TimeoutReason;
                observeScrollbar?.Invoke();
                if (!settled || rowUnchanged || (!rowChanged && !percentMoved))
                {
                    if (sent && (!ValidPercent(at) || !ValidPercent(after) || Math.Abs(after - at) < 0.001 || rowUnchanged) &&
                        budget.TryChangePoint() && tryChangeWheelPoint != null && tryChangeWheelPoint())
                    {
                        retryingPoint = true;
                        continue;
                    }
                    budget.NativeStop = NativeScrollStop.no_progress;
                    return NavigationReason.scroll_no_move;
                }
                retryingPoint = false;
                if (!usedClosedLoop && ValidPercent(at) && ValidPercent(after))
                {
                    double moved = direction * (after - at);
                    if (moved >= 0.001 && stepPerNotch > 0) stepPerNotch = moved / notches;
                }
                if (ValidPercent(after)) at = after;
            }
            return NavigationReason.interrupted;
        }

        internal static async Task<NavigationReason> RevealByScrollbarCore<TRow>(double lower, double upper,
            Func<DateScrollbar.Position> readPosition, Func<DateScrollbar.Position, double, bool> movePosition,
            Func<TRow> selected, Func<TRow, Task<NavigationReason>> revealRow,
            Func<ViewportDirection> readViewportDirection, Func<bool> current, Func<Task<bool>> checkSelection,
            CancellationToken cancellation, ScrollBudget budget) where TRow : class
        {
            budget.NativeStop = NativeScrollStop.none;

            NavigationReason NoSafeStep(NativeScrollStop stop)
            {
                budget.NativeStop = stop;
                return NavigationReason.dir_zero;
            }

            async Task<NavigationReason> RevealInBudget(TRow row)
            {
                if (!current()) return NavigationReason.interrupted;
                if (!budget.HasTime) return budget.TimeoutReason;
                var result = await revealRow(row).ConfigureAwait(false);
                if (!current()) return NavigationReason.interrupted;
                return budget.HasTime ? result : budget.TimeoutReason;
            }

            bool TryPrepareClosedLoop(DateScrollbar.Position before, out double closedTarget, out int closedDirection,
                out NavigationReason failure)
            {
                closedTarget = 0;
                closedDirection = 0;
                failure = NavigationReason.ok;
                var hint = readViewportDirection != null ? readViewportDirection() : ViewportDirection.Unknown;
                if (!current())
                {
                    failure = NavigationReason.interrupted;
                    return false;
                }
                if (!budget.HasTime)
                {
                    failure = budget.TimeoutReason;
                    return false;
                }
                if (hint == ViewportDirection.InBand)
                {
                    failure = NoSafeStep(NativeScrollStop.crossed_target_band);
                    return false;
                }
                if (hint == ViewportDirection.Unknown)
                {
                    failure = NoSafeStep(NativeScrollStop.viewport_direction_unknown);
                    return false;
                }
                closedDirection = hint == ViewportDirection.Up ? -1 : 1;
                budget.ClosedLoopDirection = closedDirection;
                if (!budget.TrackDirection(closedDirection))
                {
                    failure = NavigationReason.overshoot;
                    return false;
                }
                int pages = budget.ClosedLoopSteps > 0 && !budget.Correcting &&
                    budget.Anchor.DeltaDays.HasValue && Math.Abs(budget.Anchor.DeltaDays.Value) >= 3 ? 2 : 1;
                var stepped = before.PageStep(closedDirection, pages);
                if (!stepped.HasValue)
                {
                    failure = NoSafeStep(NativeScrollStop.no_safe_step);
                    return false;
                }
                closedTarget = stepped.Value;
                return true;
            }

            while (current())
            {
                if (!budget.HasTime) return budget.TimeoutReason;
                var row = selected();
                if (!current()) return NavigationReason.interrupted;
                if (!budget.HasTime) return budget.TimeoutReason;
                if (row != null) return await RevealInBudget(row).ConfigureAwait(false);

                var before = readPosition();
                if (!before.IsUsable) return NavigationReason.scroll_position_unknown;
                budget.ObserveScroll(before);
                double distance = before.DistanceToInterval(lower, upper);
                bool inRange = distance == 0;
                bool correcting = budget.Correcting;
                bool usedClosedLoop = budget.ClosedLoopSteps > 0;
                double? target = usedClosedLoop ? null : before.Target(lower, upper, correcting);
                int direction;

                if (usedClosedLoop || !target.HasValue || (inRange && !budget.TryCenter()))
                {
                    if (!TryPrepareClosedLoop(before, out double closedTarget, out direction, out var failure))
                        return failure;
                    target = closedTarget;
                    usedClosedLoop = true;
                }
                else
                {
                    direction = Math.Sign(target.Value - before.Value);
                    if (!budget.TrackDirection(direction)) return NavigationReason.overshoot;
                    if (!correcting && budget.Correcting)
                    {
                        target = before.Target(lower, upper, true);
                        if (!target.HasValue)
                        {
                            if (!TryPrepareClosedLoop(before, out double closedTarget, out direction, out var failure))
                                return failure;
                            target = closedTarget;
                            usedClosedLoop = true;
                        }
                    }
                }

                var guard = await CheckScroll(current, checkSelection, budget).ConfigureAwait(false);
                if (guard != NavigationReason.ok) return guard;
                if (!budget.TakeStep()) return budget.TimeoutReason;
                if (!movePosition(before, target.Value))
                    return !current() ? NavigationReason.interrupted :
                        budget.HasTime ? NavigationReason.scroll_position_unknown : budget.TimeoutReason;
                budget.NativeSteps++;
                if (usedClosedLoop) budget.ClosedLoopSteps++;

                // The native scrollbar can move while ScrollPattern continues to
                // report its previous percentage. Inspect only the native range here.
                var after = before;
                bool settled = WaitForScrollReadback(false,
                    delay => current() && budget.HasTime &&
                        !cancellation.WaitHandle.WaitOne(Math.Min(delay, budget.RemainingMilliseconds)) && current(),
                    () =>
                    {
                        if (!current() || !budget.HasTime) return false;
                        after = readPosition();
                        budget.ObserveScroll(after);
                        if (!current() || !budget.HasTime) return false;
                        row = selected();
                        return row != null || !before.SameValue(after);
                    });
                if (!current()) return NavigationReason.interrupted;
                if (!budget.HasTime) return budget.TimeoutReason;
                if (!before.SameRange(after)) return NavigationReason.scroll_position_unknown;
                if (row != null) return await RevealInBudget(row).ConfigureAwait(false);
                if (!settled || !before.MovedToward(after, direction)) return NavigationReason.scroll_no_move;
                if (!usedClosedLoop)
                {
                    double remaining = after.DistanceToInterval(lower, upper);
                    if (inRange ? remaining > 0 : !(remaining < distance))
                    {
                        budget.NativeStop = NativeScrollStop.no_progress;
                        return NavigationReason.scroll_no_move;
                    }
                }
            }
            return NavigationReason.interrupted;
        }

        internal static async Task<NavigationReason> CheckScroll(Func<bool> current, Func<Task<bool>> checkSelection,
            ScrollBudget budget)
        {
            if (!current()) return NavigationReason.interrupted;
            if (!budget.HasTime) return budget.TimeoutReason;
            bool same = await checkSelection().ConfigureAwait(false);
            if (!current()) return NavigationReason.interrupted;
            if (!budget.HasTime) return budget.TimeoutReason;
            return same ? NavigationReason.ok : NavigationReason.selection_changed;
        }

        internal static bool WaitForScrollReadback(bool wheelMessageSent, Func<int, bool> wait, Func<bool> settled)
        {
            // SuperGrid can publish the selected UIA row after its scroll
            // percentage stops changing. Give it time without sending another wheel.
            foreach (int delay in new[] { wheelMessageSent ? 65 : 0, 40, 55, 70 })
            {
                if (!wait(delay)) return false;
                if (settled()) return true;
            }
            return false;
        }

        internal static int WheelNotches(double distance, double percentPerNotch, bool correcting) =>
            (int)Math.Max(1, Math.Min(correcting ? 8 : ExplorerWindowInterop.MaximumWheelNotches,
                Math.Ceiling(distance / percentPerNotch)));

        internal static int CenterNotches(double distanceToCenter, double percentPerNotch, int pageNotches)
        {
            if (Math.Abs(distanceToCenter) < 0.001 || percentPerNotch <= 0 || pageNotches <= 0) return 0;
            // Round down so a single notch cannot send a centered viewport past
            // its estimated midpoint when the remaining distance is very small.
            return (int)Math.Min(Math.Min(pageNotches, 8), Math.Floor(Math.Abs(distanceToCenter) / percentPerNotch));
        }

        internal static IEnumerable<Point> WheelPoints(Rect viewport, Rect panel, Rect ball, double scrollbar, double scale)
        {
            if (viewport.IsEmpty || viewport.Width <= scrollbar) yield break;
            var content = new Rect(viewport.X, viewport.Y, viewport.Width - scrollbar, viewport.Height);
            double minimum = 24 * scale;
            foreach (Point point in VisiblePoints(content, panel, ball, minimum).Distinct())
                yield return point;

            // A wide uninterrupted viewport normally produces only one midpoint.
            // Supply a separate exposed point without re-enumerating the UIA tree.
            double half = content.Height / 2;
            var top = new Rect(content.X, content.Y, content.Width, half);
            foreach (Point point in VisiblePoints(top, panel, ball, minimum).Distinct())
                yield return point;
        }

        internal static int EstimateVisibleRows(int total, double viewSize, double height, double medianRowHeight)
        {
            if (total < 2) return 0;
            double byGeometry = medianRowHeight > 0 ? height / medianRowHeight : 0;
            double estimate = viewSize > 0 && viewSize < 100 ? total * viewSize / 100d : byGeometry;
            if (byGeometry > 0)
                estimate = Math.Max(byGeometry * 0.75, Math.Min(byGeometry * 1.25, estimate));
            return estimate > 0 ? (int)Math.Max(1, Math.Min(total - 1, Math.Round(estimate))) : 0;
        }

        private static double MedianVisibleRowHeight(AutomationElement list, Rect viewport, Func<bool> current)
        {
            var walker = TreeWalker.ControlViewWalker;
            return MeasureRowHeight(list, viewport, walker.GetFirstChild, walker.GetNextSibling, node =>
            {
                var properties = node.Current;
                var type = properties.ControlType;
                return (type == ControlType.Group, type == ControlType.DataItem || type == ControlType.ListItem,
                    properties.IsOffscreen, properties.BoundingRectangle);
            }, current);
        }

        internal static double MeasureRowHeight<T>(T list, Rect viewport, Func<T,T> firstChild, Func<T,T> nextSibling,
            Func<T,(bool Group, bool Row, bool Offscreen, Rect Bounds)> inspect, Func<bool> current) where T : class
        {
            const int limit = 24;
            int inspected = 0;
            var heights = new List<double>();

            void Visit(T parent, int depth)
            {
                if (inspected >= limit || !current()) return;
                for (T child = firstChild(parent); child != null && current() && inspected < limit;)
                {
                    inspected++;
                    var node = inspect(child);
                    if (node.Group && depth < 2)
                    {
                        // Outlook exposes date headers and their real mail rows as separate
                        // levels. Only descend into the groups of the verified mail grid.
                        Visit(child, depth + 1);
                    }
                    else if (node.Row && !node.Offscreen && !node.Bounds.IsEmpty && node.Bounds.Height > 0)
                    {
                        Rect bounds = Rect.Intersect(viewport, node.Bounds);
                        if (!bounds.IsEmpty && bounds.Height >= node.Bounds.Height - 1)
                            heights.Add(bounds.Height);
                    }
                    if (inspected >= limit || !current()) break;
                    child = nextSibling(child);
                }
            }

            Visit(list, 0);
            heights.Sort();
            return heights.Count == 0 ? 0 : heights[heights.Count / 2];
        }

        private static bool ValidPercent(double value) => value >= 0 && value <= 100;
        private static double ClampPercent(double value) => Math.Min(100d, Math.Max(0d, value));

        private static Rect RowViewport(IntPtr explorer, AutomationElement list, AutomationElement header)
        {
            Rect viewport = Rect.Intersect(list.Current.BoundingRectangle, ExplorerWindowInterop.ClientArea(explorer));
            if (viewport.IsEmpty || header == null) return viewport;
            Rect bounds = header.Current.BoundingRectangle;
            if (bounds.IsEmpty || bounds.Bottom <= viewport.Top || bounds.Right <= viewport.Left ||
                bounds.Left >= viewport.Right || bounds.Top >= viewport.Bottom) return viewport;
            if (bounds.Bottom >= viewport.Bottom) return Rect.Empty;
            return new Rect(viewport.Left, bounds.Bottom, viewport.Width, viewport.Bottom - bounds.Bottom);
        }

        internal static AutomationElement VisibleSelectedRow(IntPtr explorer, AutomationElement list,
            AutomationElement header, Rect panel, Rect ball, Func<bool> current)
        {
            if (!current() || list == null || !list.TryGetCurrentPattern(SelectionPattern.Pattern, out object pattern))
                return null;
            var rows = ((SelectionPattern)pattern).Current.GetSelection();
            if (!current() || rows.Length != 1 || IsRowVisible(explorer, list, header, panel, ball, rows[0]) != NavigationReason.ok)
                return null;
            Rect viewport = RowViewport(explorer, list, header);
            double scale = ExplorerWindowInterop.Scale(explorer);
            var points = WheelPoints(viewport, panel, ball, ExplorerWindowInterop.VerticalScrollbarWidth(explorer), scale);
            return current() && ExplorerWindowInterop.TryGetMailGrid(explorer, new IntPtr(list.Current.NativeWindowHandle),
                points, out _, out _) && current() ? rows[0] : null;
        }

        private static NavigationReason IsRowVisible(IntPtr explorer, AutomationElement list, AutomationElement header,
            Rect panel, Rect ball, AutomationElement item)
        {
            if (item.Current.IsOffscreen) return NavigationReason.row_unconfirmed;
            Rect row = item.Current.BoundingRectangle;
            Rect visible = Rect.Intersect(RowViewport(explorer, list, header), row);
            double scale = ExplorerWindowInterop.Scale(explorer);
            double height = Math.Min(row.Height, 12 * scale);
            if (visible.IsEmpty || visible.Height < height || visible.Width < 24 * scale)
                return NavigationReason.row_unconfirmed;
            var points = VisiblePoints(visible, panel, ball, 24 * scale, height).ToArray();
            if (points.Length == 0) return NavigationReason.covered_by_panel;
            return points.Any(point => ExplorerWindowInterop.GetAncestor(
                ExplorerWindowInterop.WindowFromPoint(new ExplorerWindowInterop.Pixels(point)), 2) == explorer)
                ? NavigationReason.ok : NavigationReason.row_unconfirmed;
        }

        internal static IEnumerable<Point> VisiblePoints(Rect bounds, Rect panel, Rect ball, double minimumWidth,
            double minimumHeight = 1)
        {
            if (bounds.IsEmpty || bounds.Width < minimumWidth) yield break;
            var overlays = new[] {panel,ball};
            var cuts = new List<double> { bounds.Top,bounds.Bottom };
            foreach (Rect overlay in overlays)
            {
                Rect overlap = Rect.Intersect(bounds,overlay);
                if (!overlap.IsEmpty) { cuts.Add(overlap.Top); cuts.Add(overlap.Bottom); }
            }
            var edges = cuts.Distinct().OrderBy(y => y).ToArray();
            // Test the full height too, so a small overlay cannot fragment an exposed side of the row.
            for (int first = 0; first < edges.Length-1; first++)
            for (int last = edges.Length-1; last > first; last--)
            {
                double top = edges[first], bottom = edges[last];
                if (bottom-top < minimumHeight) break;
                double y = (top+bottom)/2;
                double left = bounds.Left;
                foreach (Rect overlay in overlays.Where(rect => !rect.IsEmpty && top < rect.Bottom && bottom > rect.Top)
                    .OrderBy(rect => rect.Left))
                {
                    double right = Math.Min(bounds.Right,overlay.Left);
                    if (right-left >= minimumWidth) yield return new Point((left+right)/2,y);
                    left = Math.Max(left,overlay.Right);
                }
                if (bounds.Right-left >= minimumWidth) yield return new Point((left+bounds.Right)/2,y);
            }
        }
    }
}
