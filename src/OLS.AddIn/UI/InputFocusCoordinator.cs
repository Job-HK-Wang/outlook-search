using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Forms.Integration;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;

namespace OLS.AddIn
{
    internal sealed class InputFocusCoordinator : IDisposable
    {
        private const uint Root = 2;
        private const uint Owner = 4;
        private readonly SearchPane pane;
        private readonly ElementHost host;
        private readonly FloatingSearchWindow window;
        private readonly IntPtr explorer;
        private readonly TextBox[] editors;
        private readonly bool trace;
        private long ticket;
        private DispatcherOperation retry;
        private bool disposed;

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        internal static extern IntPtr GetFocus();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hwnd, uint flag);

        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hwnd, uint relation);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsChild(IntPtr parent, IntPtr child);

        [DllImport("user32.dll")]
        private static extern IntPtr SetFocus(IntPtr hwnd);

        internal static IntPtr ForegroundRoot() => GetAncestor(GetForegroundWindow(), Root);

        internal InputFocusCoordinator(SearchPane pane, ElementHost host, IntPtr explorer, params TextBox[] editors)
            : this(pane, host, null, explorer, editors) { }

        internal InputFocusCoordinator(SearchPane pane, FloatingSearchWindow window, IntPtr explorer, params TextBox[] editors)
            : this(pane, null, window, explorer, editors) { }

        private InputFocusCoordinator(SearchPane pane, ElementHost host, FloatingSearchWindow window, IntPtr explorer, TextBox[] editors)
        {
            this.pane = pane;
            this.host = host;
            this.window = window;
            this.explorer = explorer;
            this.editors = editors;
            trace = File.Exists(Path.Combine(PaneTiming.DiagnosticsPath, "focus-trace.enabled"));
            pane.AddHandler(UIElement.PreviewMouseDownEvent, new MouseButtonEventHandler(PaneClicked), true);
            foreach (TextBox editor in editors)
            {
                editor.PreviewMouseLeftButtonDown += EditorClicked;
                if (!trace) continue;
                editor.GotKeyboardFocus += FocusChanged;
                editor.LostKeyboardFocus += FocusChanged;
                editor.AddHandler(Keyboard.PreviewKeyDownEvent, new KeyEventHandler(KeyObserved), true);
                editor.AddHandler(TextCompositionManager.PreviewTextInputEvent, new TextCompositionEventHandler(TextObserved), true);
                editor.TextChanged += Changed;
            }
        }

        private IntPtr HostRoot() => window != null ? window.Handle :
            host.IsHandleCreated ? GetAncestor(host.Handle, Root) : IntPtr.Zero;

        private bool ExplorerInForeground()
        {
            IntPtr front = ForegroundRoot();
            if (front == IntPtr.Zero)
                return false;
            IntPtr hosted = HostRoot();
            if (window != null)
                return front == explorer || front == hosted && ExplorerWindowInterop.OwnedBy(hosted, explorer);
            if (hosted == IntPtr.Zero)
                return front == explorer;
            if (front == hosted)
                return true;
            if (front != explorer)
                return false;
            // A floating task pane can receive focus through its own owned window.
            for (IntPtr window = GetWindow(hosted, Owner); window != IntPtr.Zero; window = GetWindow(window, Owner))
                if (window == front) return true;
            return false;
        }

        private bool CanFocus() => !disposed && pane.IsVisible && ExplorerInForeground();

        private static IntPtr WpfHandle(TextBox editor) => (PresentationSource.FromVisual(editor) as HwndSource)?.Handle ?? IntPtr.Zero;

        private static bool NativeContainsFocus(IntPtr hwnd)
        {
            var focused = GetFocus();
            return hwnd != IntPtr.Zero && focused != IntPtr.Zero &&
                (focused == hwnd || IsChild(hwnd, focused));
        }

        private void EnsureHost(TextBox editor)
        {
            IntPtr hwnd = WpfHandle(editor);
            if (window != null)
            {
                if (hwnd != IntPtr.Zero && window.Handle == hwnd && ForegroundRoot() == hwnd && !NativeContainsFocus(hwnd))
                    SetFocus(hwnd);
                return;
            }
            if (!host.IsHandleCreated || hwnd == IntPtr.Zero || NativeContainsFocus(hwnd))
                return;
            host.Focus();
            // Ensure native focus actually reached the WPF child.
            if (CanFocus() && !NativeContainsFocus(hwnd))
                SetFocus(hwnd);
        }

        private bool Ready(TextBox editor) => editor.IsLoaded && editor.IsVisible && editor.IsEnabled;

        private void ApplyFocus(TextBox editor)
        {
            int start = editor.SelectionStart;
            int length = editor.SelectionLength;
            int caret = editor.CaretIndex;
            EnsureHost(editor);
            if (!editor.IsKeyboardFocused)
                Keyboard.Focus(editor);
            if (editor.IsKeyboardFocused)
            {
                if (length == 0 && editor.CaretIndex != caret)
                    editor.CaretIndex = caret;
                else if (length != 0 && (editor.SelectionStart != start || editor.SelectionLength != length))
                    editor.Select(start, length);
            }
            Record(editor, "focus_attempt");
        }

        internal void RequestFocus(TextBox editor)
        {
            Cancel();
            if (disposed || !ExplorerInForeground())
                return;
            if (pane.IsVisible && Ready(editor)) ApplyFocus(editor);
            if (editor.IsKeyboardFocused && NativeContainsFocus(WpfHandle(editor)))
                return;

            long version = ticket;
            IntPtr focus = GetFocus();
            IInputElement keyboard = Keyboard.FocusedElement;
            retry = editor.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
            {
                retry = null;
                IInputElement focused = Keyboard.FocusedElement;
                bool sameEditor = ReferenceEquals(focused, keyboard) || ReferenceEquals(focused, editor) || focused == null;
                bool sameHost = GetFocus() == focus || NativeContainsFocus(WpfHandle(editor));
                if (version == ticket && CanFocus() && Ready(editor) && sameHost && sameEditor)
                    ApplyFocus(editor);
            }));
        }

        private void PaneClicked(object sender, MouseButtonEventArgs args) => Cancel();

        private void EditorClicked(object sender, MouseButtonEventArgs args)
        {
            var editor = (TextBox)sender;
            if (CanFocus() && Ready(editor))
                EnsureHost(editor);
            Record(editor, "mouse");
            // WPF processes mouse selection and caret positioning normally.
        }

        private void FocusChanged(object sender, KeyboardFocusChangedEventArgs args) => Record((TextBox)sender, "focus");
        private void KeyObserved(object sender, KeyEventArgs args) => Record((TextBox)sender, "key");
        private void TextObserved(object sender, TextCompositionEventArgs args) => Record((TextBox)sender, "text_input");
        private void Changed(object sender, TextChangedEventArgs args) =>
            Record((TextBox)sender, "text_changed", args.Changes.Sum(change => change.AddedLength - change.RemovedLength));

        private void Record(TextBox editor, string stage, int delta = 0)
        {
            if (!trace || disposed)
                return;
            FocusTrace.Enqueue(FormatSample(
                Stopwatch.GetTimestamp(), stage, Array.IndexOf(editors, editor), ticket,
                window?.IsKeyboardFocusWithin ?? host.ContainsFocus, NativeContainsFocus(WpfHandle(editor)), editor.IsKeyboardFocused,
                ExplorerInForeground(), delta, PaneTiming.LatestSyncSliceMs));
        }

        private static string FormatSample(long tick, string stage, int editor, long ticket,
            bool hostFocused, bool nativeFocused, bool wpfFocused, bool explorerForeground, int delta, double sliceMs) =>
            // .NET Framework can interpret an adjacent escaped closing brace as part of a numeric format.
            string.Format(CultureInfo.InvariantCulture,
                "{{\"tick\":{0},\"stage\":\"{1}\",\"editor\":{2},\"ticket\":{3},\"hostFocused\":{4},\"nativeFocused\":{5},\"wpfFocused\":{6},\"explorerForeground\":{7},\"delta\":{8},\"lastSyncSliceMs\":{9:F3}",
                tick, stage, editor, ticket, Flag(hostFocused), Flag(nativeFocused), Flag(wpfFocused),
                Flag(explorerForeground), delta, sliceMs) + "}";

        private static string Flag(bool value) => value ? "true" : "false";

        internal void Cancel()
        {
            ticket++;
            retry?.Abort();
            retry = null;
        }

        public void Dispose()
        {
            disposed = true;
            Cancel();
            pane.RemoveHandler(UIElement.PreviewMouseDownEvent, new MouseButtonEventHandler(PaneClicked));
            foreach (TextBox editor in editors)
            {
                editor.PreviewMouseLeftButtonDown -= EditorClicked;
                if (!trace) continue;
                editor.GotKeyboardFocus -= FocusChanged;
                editor.LostKeyboardFocus -= FocusChanged;
                editor.RemoveHandler(Keyboard.PreviewKeyDownEvent, new KeyEventHandler(KeyObserved));
                editor.RemoveHandler(TextCompositionManager.PreviewTextInputEvent, new TextCompositionEventHandler(TextObserved));
                editor.TextChanged -= Changed;
            }
        }

        private static class FocusTrace
        {
            private static readonly ConcurrentQueue<string> Events = new ConcurrentQueue<string>();
            private static readonly string PathName = Path.Combine(PaneTiming.DiagnosticsPath, "focus-trace.jsonl");
            private static int queued;
            private static int writing;

            internal static void Enqueue(string sample)
            {
                if (Interlocked.Increment(ref queued) > 1024)
                {
                    Interlocked.Decrement(ref queued);
                    return;
                }
                Events.Enqueue(sample);
                StartWriter();
            }

            private static void StartWriter()
            {
                if (Interlocked.CompareExchange(ref writing, 1, 0) == 0)
                    _ = Task.Run(Flush);
            }

            private static async Task Flush()
            {
                try
                {
                    await Task.Delay(120).ConfigureAwait(false);
                    var batch = new List<string>();
                    while (batch.Count < 1024 && Events.TryDequeue(out var line))
                    {
                        batch.Add(line);
                        Interlocked.Decrement(ref queued);
                    }
                    if (batch.Count > 0 && (!File.Exists(PathName) || new FileInfo(PathName).Length < 4 * 1024 * 1024))
                    {
                        Directory.CreateDirectory(PaneTiming.DiagnosticsPath);
                        File.AppendAllLines(PathName, batch);
                    }
                }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                finally
                {
                    Interlocked.Exchange(ref writing, 0);
                    if (!Events.IsEmpty) StartWriter();
                }
            }
        }
    }
}
