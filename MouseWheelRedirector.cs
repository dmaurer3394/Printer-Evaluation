using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    /// <summary>
    /// Redirects mouse-wheel messages from child controls that cannot currently scroll
    /// in the requested direction to their parent <see cref="ScrollableControl"/>.
    /// </summary>
    internal sealed class MouseWheelRedirector : IMessageFilter
    {
        private const int WM_MOUSEWHEEL = 0x020A;
        private const int SB_VERT = 1;
        private const int SIF_RANGE = 0x0001;
        private const int SIF_PAGE = 0x0002;
        private const int SIF_POS = 0x0004;
        private const int SIF_ALL = SIF_RANGE | SIF_PAGE | SIF_POS;

        [StructLayout(LayoutKind.Sequential)]
        private struct SCROLLINFO
        {
            public int cbSize;
            public int fMask;
            public int nMin;
            public int nMax;
            public uint nPage;
            public int nPos;
            public int nTrackPos;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool GetScrollInfo(IntPtr hwnd, int fnBar, ref SCROLLINFO lpsi);

        private readonly ScrollableControl scrollHost;
        private readonly Control[] targets;
        private bool isRegistered;

        private MouseWheelRedirector(ScrollableControl scrollHost, Control[] targets)
        {
            this.scrollHost = scrollHost;
            this.targets = targets;
        }

        /// <summary>
        /// Attaches a smart mouse-wheel redirector from <paramref name="targets"/> to <paramref name="scrollHost"/>
        /// and automatically unregisters it when the host is removed or disposed.
        /// </summary>
        public static void Attach(ScrollableControl scrollHost, params Control[] targets)
        {
            if (scrollHost == null)
            {
                throw new ArgumentNullException(nameof(scrollHost));
            }

            if (targets == null || targets.Length == 0)
            {
                return;
            }

            var redirector = new MouseWheelRedirector(scrollHost, targets);
            scrollHost.ParentChanged += (_, _) => redirector.UpdateRegistration();
            scrollHost.Disposed += (_, _) => redirector.Unregister();
            redirector.UpdateRegistration();
        }

        public bool PreFilterMessage(ref Message m)
        {
            if (m.Msg != WM_MOUSEWHEEL || scrollHost.IsDisposed || !scrollHost.Visible || !scrollHost.IsHandleCreated)
            {
                return false;
            }

            Point clientCursor = scrollHost.PointToClient(Cursor.Position);
            if (!scrollHost.ClientRectangle.Contains(clientCursor))
            {
                return false;
            }

            Control? target = FindTargetByHandle(m.HWnd);
            if (target == null)
            {
                return false;
            }

            int delta = unchecked((short)((m.WParam.ToInt64() >> 16) & 0xFFFF));
            if (delta == 0 || CanControlScrollInDirection(target, delta))
            {
                return false;
            }

            SendMessage(scrollHost.Handle, WM_MOUSEWHEEL, m.WParam, m.LParam);
            return true;
        }

        private void UpdateRegistration()
        {
            if (scrollHost.Parent != null && !scrollHost.IsDisposed)
            {
                if (!isRegistered)
                {
                    Application.AddMessageFilter(this);
                    isRegistered = true;
                }
            }
            else
            {
                Unregister();
            }
        }

        private void Unregister()
        {
            if (isRegistered)
            {
                Application.RemoveMessageFilter(this);
                isRegistered = false;
            }
        }

        private Control? FindTargetByHandle(IntPtr hwnd)
        {
            foreach (Control target in targets)
            {
                if (!target.IsDisposed && target.IsHandleCreated && target.Handle == hwnd)
                {
                    return target;
                }
            }

            return null;
        }

        private static bool CanControlScrollInDirection(Control control, int delta)
        {
            if (control is ListBox listBox)
            {
                if (listBox.Items.Count == 0 || listBox.ItemHeight <= 0)
                {
                    return false;
                }

                int visibleItems = Math.Max(1, listBox.ClientSize.Height / listBox.ItemHeight);
                if (listBox.Items.Count <= visibleItems)
                {
                    return false;
                }

                return delta > 0
                    ? listBox.TopIndex > 0
                    : listBox.TopIndex + visibleItems < listBox.Items.Count;
            }

            if (control is TextBox textBox)
            {
                if (!textBox.Multiline ||
                    (textBox.ScrollBars != ScrollBars.Vertical && textBox.ScrollBars != ScrollBars.Both))
                {
                    return false;
                }

                var scrollInfo = new SCROLLINFO
                {
                    cbSize = Marshal.SizeOf<SCROLLINFO>(),
                    fMask = SIF_ALL
                };

                if (!GetScrollInfo(textBox.Handle, SB_VERT, ref scrollInfo) ||
                    scrollInfo.nPage == 0 ||
                    scrollInfo.nMax < scrollInfo.nPage)
                {
                    return false;
                }

                return delta > 0
                    ? scrollInfo.nPos > scrollInfo.nMin
                    : scrollInfo.nPos + (int)scrollInfo.nPage - 1 < scrollInfo.nMax;
            }

            return false;
        }
    }
}
