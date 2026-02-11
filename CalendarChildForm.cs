using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelDna.Integration;

namespace DatePicker
{
    public partial class CalendarChildForm : Form
    {
        private readonly MonthCalendar _calendar;

        private bool _sizeLocked = false;
        private Size _lastCalendarSize = Size.Empty;

        private bool _preShown = false;

        public CalendarChildForm()
        {
            DebugLog.Write("CalendarChildForm.ctor");

            this.FormBorderStyle = FormBorderStyle.None;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.Manual;
            this.TopMost = false;
            this.AutoScaleMode = AutoScaleMode.None;

            _calendar = new MonthCalendar();
            _calendar.Location = new Point(0, 0);
            this.Controls.Add(_calendar);

            this.ClientSize = new Size(200, 160);

            this.CreateControl();
            _calendar.CreateControl();

            Native.ShowWindow(this.Handle, Native.SW_HIDE);

            _calendar.HandleCreated += Calendar_HandleCreated;
            _calendar.SizeChanged += Calendar_SizeChanged;
            _calendar.DateSelected += Calendar_DateSelected;

            this.Deactivate += (s, e) =>
            {
                DebugLog.Write("Form.Deactivate → Hide");
                Native.ShowWindow(this.Handle, Native.SW_HIDE);
            };

            this.VisibleChanged += (s, e) => DebugLog.Write("Form.VisibleChanged → " + this.Visible);
            this.HandleCreated += (s, e) => DebugLog.Write("Form.HandleCreated");
            this.HandleDestroyed += (s, e) => DebugLog.Write("Form.HandleDestroyed");
        }

        protected override CreateParams CreateParams
        {
            get
            {
                const int WS_EX_TOOLWINDOW = 0x00000080;

                var cp = base.CreateParams;
                cp.ExStyle |= WS_EX_TOOLWINDOW;
                return cp;
            }
        }

        private void Calendar_HandleCreated(object sender, EventArgs e)
        {
            DebugLog.Write("Calendar.HandleCreated");
        }

        private void Calendar_SizeChanged(object sender, EventArgs e)
        {
            if (_sizeLocked)
                return;

            Size newSize = _calendar.Size;
            DebugLog.Write("Calendar.SizeChanged → " + newSize);

            if (newSize == _lastCalendarSize)
            {
                DebugLog.Write("Calendar.SizeChanged → size stabilized, locking");
                _sizeLocked = true;
                return;
            }

            _lastCalendarSize = newSize;

            this.ClientSize = newSize;
            this.MinimumSize = newSize;
            this.MaximumSize = newSize;

            DebugLog.Write("Form resized to calendar: " + newSize);
        }

        private void Calendar_DateSelected(object sender, DateRangeEventArgs e)
        {
            DebugLog.Write("Calendar.DateSelected → " + e.Start.ToShortDateString());

            try
            {
                var app = (Excel.Application)ExcelDnaUtil.Application;
                var cell = app.ActiveCell;
                if (cell != null)
                {
                    CalendarTriggerManager.InsertDateRespectingFormat(cell, e.Start);
                }
            }
            catch (Exception ex)
            {
                DebugLog.Write("Calendar_DateSelected EXCEPTION: " + ex.Message);
            }

            DebugLog.Write("Calendar_DateSelected → keep calendar open");
        }

        public void ShowNearRange(Excel.Application app, Excel.Range target)
        {
            if (app == null || target == null)
            {
                DebugLog.Write("ShowNearRange: app or target is null");
                return;
            }

            DebugLog.Write("ShowNearRange → " + target.Address);

            if (!_preShown)
            {
                DebugLog.Write("ShowNearRange: first init Show/Hide");
                this.Show();
                this.Hide();
                _preShown = true;
            }

            PositionNearRange(app, target,
                out int cellLeftPx,
                out int cellRightPx,
                out int cellBottomPx,
                out int sheetBottomVisible,
                out int sheetRightVisible,
                out int finalX,
                out int finalY);

            if (this.Visible)
            {
                this.BringToFront();
                return;
            }

            DebugLog.Write("ShowNearRange: !Visible → Animate");

            if (SettingsManager.Current.AnimationType == SettingsManager.ANIM_OFF)
            {
                DebugLog.Write("ShowNearRange: Animation = OFF → Show()");
                this.Show();
                this.BringToFront();
                return;
            }

            int time = 150;
            int flags = 0;

            switch (SettingsManager.Current.AnimationType)
            {
                case SettingsManager.ANIM_HORIZONTAL:
                    {
                        DebugLog.Write("ShowNearRange: Animation = Horizontal");

                        bool placedLeft = (finalX < cellLeftPx);

                        flags = placedLeft
                            ? Native.AW_ACTIVATE | Native.AW_SLIDE | Native.AW_HOR_NEGATIVE
                            : Native.AW_ACTIVATE | Native.AW_SLIDE | Native.AW_HOR_POSITIVE;

                        break;
                    }

                case SettingsManager.ANIM_VERTICAL:
                    {
                        DebugLog.Write("ShowNearRange: Animation = Vertical");

                        int calendarHeight = this.Height;
                        bool poppedUp = (cellBottomPx + calendarHeight > sheetBottomVisible);

                        flags = poppedUp
                            ? Native.AW_ACTIVATE | Native.AW_SLIDE | Native.AW_VER_NEGATIVE
                            : Native.AW_ACTIVATE | Native.AW_SLIDE | Native.AW_VER_POSITIVE;

                        break;
                    }

                case SettingsManager.ANIM_FADE:
                    {
                        DebugLog.Write("ShowNearRange: Animation = Fade");
                        flags = Native.AW_ACTIVATE | Native.AW_BLEND;
                        time = 500;
                        break;
                    }
            }

            DebugLog.Write("ShowNearRange: ShowWindow(SW_HIDE) before AnimateWindow");
            Native.ShowWindow(this.Handle, Native.SW_HIDE);

            Native.AnimateWindow(this.Handle, time, flags);

            this.BringToFront();
        }

        private void PositionNearRange(
            Excel.Application app,
            Excel.Range target,
            out int cellLeftPx,
            out int cellRightPx,
            out int cellBottomPx,
            out int sheetBottomVisible,
            out int sheetRightVisible,
            out int finalX,
            out int finalY)
        {
            DebugLog.Write("PositionNearRange: start");

            Excel.Range cell = target.Cells[1, 1];
            Excel.Window win = app.ActiveWindow;
            Excel.Range vis = win.VisibleRange.Cells[1, 1];

            IntPtr hwndExcel = (IntPtr)app.Hwnd;
            IntPtr hwndXlDesk = Native.FindWindowEx(hwndExcel, IntPtr.Zero, "XLDESK", null);
            IntPtr hwndSheet = Native.FindWindowEx(hwndXlDesk, IntPtr.Zero, "EXCEL7", null);

            DebugLog.Write("XLDESK=" + hwndXlDesk + ", EXCEL7=" + hwndSheet);

            if (hwndSheet == IntPtr.Zero)
            {
                DebugLog.Write("PositionNearRange: hwndSheet == 0, abort");

                cellLeftPx = cellRightPx = cellBottomPx = 0;
                sheetBottomVisible = sheetRightVisible = 0;
                finalX = finalY = 0;
                return;
            }

            Native.RECT sheetRect;
            Native.GetWindowRect(hwndSheet, out sheetRect);

            int sheetLeft = sheetRect.Left;
            int sheetTop = sheetRect.Top;

            int bottomMargin = SystemInformation.HorizontalScrollBarHeight + 14;
            sheetRightVisible = sheetRect.Right - SystemInformation.VerticalScrollBarWidth;
            sheetBottomVisible = sheetRect.Bottom - bottomMargin;

            float dpiX, dpiY;
            using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
            {
                dpiX = g.DpiX;
                dpiY = g.DpiY;
            }

            double dxPoints = cell.Left - vis.Left;
            double dyPoints = cell.Top - vis.Top;

            int dxPx = (int)Math.Round(dxPoints * dpiX / 72.0);
            int dyPx = (int)Math.Round(dyPoints * dpiY / 72.0);

            int cellWidthPx = (int)Math.Round((cell.Width + 20) * dpiX / 72.0);
            int cellHeightPx = (int)Math.Round(cell.Height * dpiY / 72.0);

            cellLeftPx = sheetLeft + dxPx;
            int cellTopPx = sheetTop + dyPx;
            cellRightPx = cellLeftPx + cellWidthPx;
            cellBottomPx = cellTopPx + cellHeightPx;

            int calendarWidth = this.Width;
            int calendarHeight = this.Height;

            finalY = cellBottomPx;
            int calendarBottom = finalY + calendarHeight;
            if (calendarBottom > sheetBottomVisible)
            {
                finalY = sheetBottomVisible - calendarHeight;
            }

            finalX = cellRightPx + SettingsManager.Current.OffsetRight;
            int calendarRight = finalX + calendarWidth;

            if (calendarRight > sheetRightVisible)
            {
                finalX = cellLeftPx - calendarWidth + SettingsManager.Current.OffsetLeft;

                if (finalX < sheetLeft)
                {
                    int sheetWidth = sheetRightVisible - sheetLeft;
                    finalX = sheetLeft + (sheetWidth - calendarWidth) / 2;
                }
            }

            this.Location = new Point(finalX, finalY);

            DebugLog.Write(
                "PositionNearRange: final Location = " + finalX + "x" + finalY +
                ", sheetRightVisible=" + sheetRightVisible +
                ", sheetBottomVisible=" + sheetBottomVisible);
        }

        public static class Native
        {
            public const int AW_ACTIVATE = 0x00020000;
            public const int AW_BLEND = 0x00080000;
            public const int AW_SLIDE = 0x00040000;
            public const int AW_HOR_POSITIVE = 0x00000001;
            public const int AW_HOR_NEGATIVE = 0x00000002;
            public const int AW_VER_POSITIVE = 0x00000004;
            public const int AW_VER_NEGATIVE = 0x00000008;

            public const int SW_HIDE = 0;
            public const int SW_SHOWNOACTIVATE = 4;

            [StructLayout(LayoutKind.Sequential)]
            public struct RECT
            {
                public int Left;
                public int Top;
                public int Right;
                public int Bottom;
            }

            [DllImport("user32.dll")]
            public static extern bool AnimateWindow(IntPtr hWnd, int time, int flags);

            [DllImport("user32.dll")]
            public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

            [DllImport("user32.dll", CharSet = CharSet.Auto)]
            public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

            [DllImport("user32.dll", CharSet = CharSet.Auto)]
            public static extern IntPtr FindWindowEx(IntPtr parent, IntPtr childAfter, string className, string windowTitle);
        }
    }
}
