using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace OLS.AddIn
{
    internal static class ExplorerWindowInterop
    {
        internal const uint Foreground = 3, MinimizeStart = 0x16, MinimizeEnd = 0x17, Location = 0x800B;

        [ComImport, Guid("00000114-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IOleWindow
        {
            [PreserveSig] int GetWindow(out IntPtr hwnd);
            [PreserveSig] int ContextSensitiveHelp(int enterMode);
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct Bounds { internal int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        internal struct Pixels
        {
            internal int X, Y;
            internal Pixels(Point point) { X = (int)point.X; Y = (int)point.Y; }
        }

        internal delegate void WinEvent(IntPtr hook, uint kind, IntPtr window, int objectId, int childId, uint thread, uint time);
        [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll")] internal static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] internal static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] internal static extern IntPtr GetAncestor(IntPtr window, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint relation);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr window, out Bounds bounds);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr window, ref Pixels point);
        [DllImport("user32.dll")] internal static extern IntPtr WindowFromPoint(Pixels point);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)] private static extern int GetClassName(
            IntPtr window,System.Text.StringBuilder name,int capacity);
        [DllImport("user32.dll",SetLastError=true)] private static extern IntPtr SendMessageTimeout(
            IntPtr window,uint message,UIntPtr wParam,IntPtr lParam,uint flags,uint timeout,out UIntPtr result);

        private static bool IsMailGrid(IntPtr explorer, IntPtr grid)
        {
            if (grid == IntPtr.Zero || explorer == IntPtr.Zero || GetAncestor(grid,2) != explorer) return false;
            var name = new System.Text.StringBuilder(32);
            return GetClassName(grid,name,name.Capacity) != 0 &&
                string.Equals(name.ToString(),"OutlookGrid",StringComparison.Ordinal);
        }

        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr window);

        internal static bool TryGetMailGrid(IntPtr explorer, IntPtr nativeGrid, System.Collections.Generic.IEnumerable<Point> samples,
            out IntPtr grid, out Point point)
        {
            bool nativeValid = IsMailGrid(explorer,nativeGrid);
            Rect nativeBounds = nativeValid ? ClientArea(nativeGrid) : Rect.Empty;
            foreach (Point sample in samples)
            {
                IntPtr hit = WindowFromPoint(new Pixels(sample));
                if (nativeValid)
                {
                    if (!nativeBounds.Contains(sample) || (hit != nativeGrid && !IsChild(nativeGrid,hit))) continue;
                    grid = nativeGrid;
                    point = sample;
                    return true;
                }
                for (IntPtr candidate = hit; candidate != IntPtr.Zero && candidate != explorer;
                    candidate = GetAncestor(candidate,1))
                {
                    if (!IsMailGrid(explorer,candidate) || !ClientArea(candidate).Contains(sample)) continue;
                    grid = candidate;
                    point = sample;
                    return true;
                }
            }
            grid = IntPtr.Zero;
            point = default;
            return false;
        }

        internal const int MaximumWheelNotches = 96;

        internal static double VerticalScrollbarWidth(IntPtr explorer)
        {
            // Use the width at the Explorer's DPI, independently of the WPF overlay.
            uint dpi = GetDpiForWindow(explorer);
            return dpi == 0 ? SystemParameters.VerticalScrollBarWidth :
                GetSystemMetricsForDpi(2, dpi);
        }

        internal static bool ScrollMailGrid(IntPtr explorer, IntPtr grid, Point wheelPoint, int notches,
            Func<bool> current, int remainingMilliseconds)
        {
            if (notches == 0 || notches < -MaximumWheelNotches || notches > MaximumWheelNotches ||
                remainingMilliseconds <= 0 || !IsMailGrid(explorer,grid) || !ClientArea(grid).Contains(wheelPoint)) return false;
            var point = new Pixels(wheelPoint);
            if (point.X < short.MinValue || point.X > short.MaxValue || point.Y < short.MinValue || point.Y > short.MaxValue)
                return false;
            IntPtr hit = WindowFromPoint(point);
            if ((hit != grid && !IsChild(grid,hit)) || !current()) return false;
            int position = (point.Y << 16) | (point.X & 0xffff);
            uint delta = unchecked((uint)((notches*120) << 16));
            uint timeout = (uint)Math.Min(180, remainingMilliseconds);
            bool sent = SendMessageTimeout(grid,0x020A,new UIntPtr(delta),new IntPtr(position),0x22,timeout,out _) != IntPtr.Zero;
            if (!sent && Marshal.GetLastWin32Error() == 5) Marshal.ThrowExceptionForHR(unchecked((int)0x80070005));
            return sent;
        }
        [DllImport("user32.dll")] internal static extern bool GetCursorPos(out Pixels point);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern int GetSystemMetricsForDpi(int index, uint dpi);
        [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr window, int index);
        [DllImport("user32.dll")] private static extern int SetWindowLong(IntPtr window, int index, int value);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll")] internal static extern IntPtr SetWinEventHook(uint first, uint last, IntPtr module, WinEvent callback, uint process, uint thread, uint flags);
        [DllImport("user32.dll")] internal static extern bool UnhookWinEvent(IntPtr hook);

        internal static IntPtr ExplorerHandle(object explorer, uint expectedProcess)
        {
            if (!(explorer is IOleWindow oleWindow)) return IntPtr.Zero;
            int result = oleWindow.GetWindow(out IntPtr handle);
            if (MailExtractor.Denied(result)) Marshal.ThrowExceptionForHR(result);
            if (result < 0 || handle == IntPtr.Zero || !IsWindow(handle)) return IntPtr.Zero;
            handle = GetAncestor(handle, 2);
            return BelongsToProcess(handle, expectedProcess) ? handle : IntPtr.Zero;
        }

        internal static bool BelongsToProcess(IntPtr handle, uint expectedProcess) =>
            handle != IntPtr.Zero && expectedProcess != 0 &&
            GetWindowThreadProcessId(handle, out uint process) != 0 && process == expectedProcess;

        internal static bool OwnedBy(IntPtr child, IntPtr owner)
        {
            for (int i = 0; i < 16 && child != IntPtr.Zero; i++)
            {
                child = GetWindow(child, 4);
                if (child == owner && owner != IntPtr.Zero) return true;
            }
            return false;
        }

        internal static Rect ClientArea(IntPtr window)
        {
            var origin = new Pixels();
            if (!GetClientRect(window, out Bounds area) || !ClientToScreen(window, ref origin)) return Rect.Empty;
            return new Rect(origin.X, origin.Y, area.Right, area.Bottom);
        }

        internal static double Scale(IntPtr window)
        {
            try { uint dpi = GetDpiForWindow(window); return dpi == 0 ? 1 : dpi / 96d; }
            catch (EntryPointNotFoundException) { return 1; }
        }

        internal static void Position(Window window, Rect pixels)
        {
            IntPtr handle = new WindowInteropHelper(window).EnsureHandle();
            int x = (int)Math.Round(pixels.X), y = (int)Math.Round(pixels.Y);
            int width = Math.Max(1, (int)Math.Ceiling(pixels.Width)), height = Math.Max(1, (int)Math.Ceiling(pixels.Height));
            var bounds = ClientArea(handle);
            bool moved = bounds.IsEmpty || bounds.X != x || bounds.Y != y;
            if (moved) SetWindowPos(handle, IntPtr.Zero, x, y, width, height, 0x0014);
            var transform = HwndSource.FromHwnd(handle).CompositionTarget.TransformFromDevice;
            Vector dip = transform.Transform(new Vector(width, height));
            if (window.Width != dip.X) window.Width = dip.X;
            if (window.Height != dip.Y) window.Height = dip.Y;
            if (moved || bounds.Width != width || bounds.Height != height)
                SetWindowPos(handle, IntPtr.Zero, x, y, width, height, 0x0014);
        }

        internal static void ConfigureOverlay(IntPtr handle) =>
            SetWindowLong(handle, -20, GetWindowLong(handle, -20) | 0x08000080);
    }

    internal sealed class FloatingSearchWindow : Window
    {
        internal FloatingSearchWindow(IntPtr explorer, SearchPane pane)
        {
            new WindowInteropHelper(this).Owner = explorer;
            Title = "OLS 搜尋郵件";
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            ShowInTaskbar = false;
            ShowActivated = false;
            AllowsTransparency = false;
            Background = Brushes.White;
            Content = pane;
        }

        internal IntPtr Handle => new WindowInteropHelper(this).Handle;
    }

    internal sealed class ExplorerOverlay : Window
    {
        private readonly Func<Point, bool> acceptsPoint;

        internal ExplorerOverlay(IntPtr explorer, UIElement content, Func<Point, bool> acceptsPoint = null)
        {
            new WindowInteropHelper(this).Owner = explorer;
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            ShowInTaskbar = false;
            ShowActivated = false;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            Focusable = false;
            Content = content;
            this.acceptsPoint = acceptsPoint;
        }

        protected override void OnSourceInitialized(EventArgs e)
        {
            base.OnSourceInitialized(e);
            IntPtr handle = new WindowInteropHelper(this).Handle;
            ExplorerWindowInterop.ConfigureOverlay(handle);
            HwndSource.FromHwnd(handle)?.AddHook((IntPtr hwnd, int message, IntPtr wp, IntPtr lp, ref bool handled) =>
            {
                if (message == 0x0084 && acceptsPoint != null) // WM_NCHITTEST, physical screen coordinates
                {
                    long coords = lp.ToInt64();
                    if (!acceptsPoint(new Point(unchecked((short)coords), unchecked((short)(coords >> 16)))))
                    {
                        handled = true;
                        return new IntPtr(-1); // HTTRANSPARENT: keep native sorting and divider dragging
                    }
                }
                if (message != 0x0021) return IntPtr.Zero;
                handled = true;
                return new IntPtr(3); // MA_NOACTIVATE
            });
        }
    }
}
