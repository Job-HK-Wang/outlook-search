using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using Accessibility;

namespace OLS.AddIn
{
    // SuperGrid can publish column headers through MSAA without corresponding UIA HeaderItems.
    // Inspect roles and physical screen bounds only. A provider that does not publish these
    // leaves the native menu and the search panel as the filter entry points.
    internal static class AccessibleColumns
    {
        private const int Client = -4, ColumnHeader = 0x19;
        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd, int objectId, ref Guid iid,
            [MarshalAs(UnmanagedType.Interface)] out IAccessible accessible);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleChildren(IAccessible container, int start, int count,
            [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 2)] object[] children, out int returned);

        internal static Rect[] Read(int handle, Rect grid, double scale)
        {
            if (handle == 0) return Array.Empty<Rect>();
            Guid iid = typeof(IAccessible).GUID;
            int result = AccessibleObjectFromWindow(new IntPtr(handle),Client,ref iid,out var root);
            if (MailExtractor.Denied(result)) Marshal.ThrowExceptionForHR(result);
            if (result < 0 || root == null) return Array.Empty<Rect>();
            var bounds = new List<Rect>();
            try { FindHeaders(root,grid,scale,2,bounds); }
            finally { MailExtractor.Release(root); }
            return bounds.ToArray();
        }

        private static void FindHeaders(IAccessible owner, Rect grid, double scale, int depth, List<Rect> bounds)
        {
            int count = Math.Min(owner.accChildCount,32);
            if (count <= 0) return;
            var children = new object[count];
            int result = AccessibleChildren(owner,0,count,children,out int returned);
            try
            {
                if (MailExtractor.Denied(result)) Marshal.ThrowExceptionForHR(result);
                if (result < 0) return;
                for (int i = 0; i < returned; i++)
                {
                    var accessible = children[i] as IAccessible ?? owner;
                    object id = children[i] is int child ? child : 0;
                    if (!(accessible.get_accRole(id) is int role)) continue;
                    if (role != ColumnHeader && (depth == 0 || ReferenceEquals(accessible,owner) ||
                        (role != 0x9 && role != 0xA && role != 0x10 && role != 0x14 && role != 0x16))) continue;
                    accessible.accLocation(out int left,out int top,out int width,out int height,id);
                    if (width <= 0 || height <= 0 || left >= grid.Right || left + width <= grid.Left ||
                        top > grid.Top + 42 * scale || top + height < grid.Top - 32 * scale) continue;
                    if (role == ColumnHeader) bounds.Add(new Rect(left,top,width,height));
                    else FindHeaders(accessible,grid,scale,depth-1,bounds);
                }
            }
            finally { foreach (object child in children) MailExtractor.Release(child); }
        }
    }
}
