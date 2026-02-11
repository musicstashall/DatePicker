using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelDna.Integration;

namespace DatePicker
{
    public partial class DatePickerForm : Form
    {
        private readonly bool _yearMode;
        private Control _rootControl;

        public DatePickerForm(bool yearMode)
        {
            _yearMode = yearMode;

            InitializeComponent();
            InitializeCalendar();

            this.Visible = false;

            this.Load += DatePickerForm_Load;
        }

        // ---------------------------------------------------------
        // 1. Создание календарей (Месяц / Год)
        // ---------------------------------------------------------
        private void InitializeCalendar()
        {
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.ControlBox = true;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.Manual;

            this.Padding = new Padding(2);

            if (_yearMode)
            {
                var panel = new Panel();
                panel.Dock = DockStyle.Fill;
                panel.Margin = new Padding(0);
                panel.Padding = new Padding(0);
                this.Controls.Add(panel);
                _rootControl = panel;

                for (int i = 0; i < 12; i++)
                {
                    var cal = new MonthCalendar();
                    cal.MaxSelectionCount = 1;
                    cal.Margin = new Padding(0);

                    DateTime month = new DateTime(DateTime.Now.Year, i + 1, 1);
                    cal.SelectionStart = month;
                    cal.SelectionEnd = month;
                    cal.TodayDate = month;

                    cal.DateSelected += Calendar_DateSelected;

                    panel.Controls.Add(cal);
                }
            }
            else
            {
                var cal = new MonthCalendar();
                cal.MaxSelectionCount = 1;
                cal.Margin = new Padding(0);

                cal.DateSelected += Calendar_DateSelected;

                this.Controls.Add(cal);
                _rootControl = cal;
            }
        }

        // ---------------------------------------------------------
        // 2. Подгон размеров после реального layout
        // ---------------------------------------------------------
        private void DatePickerForm_Load(object sender, EventArgs e)
        {
            this.PerformLayout();
            this.Update();

            if (_yearMode)
                LayoutYearMode();
            else
                LayoutMonthMode();

            SetupWindow();

            this.Visible = true;
        }

        // ---------------------------------------------------------
        // 2A. Месяц — один календарь
        // ---------------------------------------------------------
        private void LayoutMonthMode()
        {
            MonthCalendar cal = (MonthCalendar)_rootControl;

            int w = cal.Width;
            int h = cal.Height;

            int clientW = w + this.Padding.Left + this.Padding.Right;
            int clientH = h + this.Padding.Top + this.Padding.Bottom;

            this.ClientSize = new Size(clientW, clientH);

            cal.Location = new Point(this.Padding.Left, this.Padding.Top);
        }

        // ---------------------------------------------------------
        // 2B. Год — 12 календарей 4×3
        // ---------------------------------------------------------
        private void LayoutYearMode()
        {
            Panel panel = (Panel)_rootControl;

            MonthCalendar sample = (MonthCalendar)panel.Controls[0];
            int calW = sample.Width;
            int calH = sample.Height;

            int cols = 4;
            int rows = 3;

            int clientW = cols * calW + this.Padding.Left + this.Padding.Right;
            int clientH = rows * calH + this.Padding.Top + this.Padding.Bottom;

            this.ClientSize = new Size(clientW, clientH);

            for (int i = 0; i < 12; i++)
            {
                MonthCalendar cal = (MonthCalendar)panel.Controls[i];

                int col = i % cols;
                int row = i / cols;

                cal.Location = new Point(
                    this.Padding.Left + col * calW,
                    this.Padding.Top + row * calH
                );
            }
        }

        // ---------------------------------------------------------
        // 3. Установка владельца окна и центрирование по Excel
        // ---------------------------------------------------------
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowLongPtr(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        private const int GWL_HWNDPARENT = -8;

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        private void SetupWindow()
        {
            IntPtr excelHwnd = (IntPtr)ExcelDnaUtil.WindowHandle;

            SetWindowLongPtr(this.Handle, GWL_HWNDPARENT, excelHwnd);

            RECT r;
            if (GetWindowRect(excelHwnd, out r))
            {
                int excelW = r.Right - r.Left;
                int excelH = r.Bottom - r.Top;

                int x = r.Left + (excelW - this.Width) / 2;
                int y = r.Top + (excelH - this.Height) / 2;

                this.Location = new Point(x, y);
            }
        }

        // ---------------------------------------------------------
        // 4. Выбор даты — вставить в Excel, НЕ закрывать окно
        // ---------------------------------------------------------
        private void Calendar_DateSelected(object sender, DateRangeEventArgs e)
        {
            DateTime date = e.Start.Date;

            try
            {
                Excel.Application app = (Excel.Application)ExcelDnaUtil.Application;

                if (app.ActiveCell == null)
                    return;

                CalendarTriggerManager.InsertDateRespectingFormat(app.ActiveCell, date);

                try
                {
                    app.ActiveCell.EntireColumn.AutoFit();
                }
                catch
                {
                    // AutoFit может падать при скрытых столбцах — игнорируем
                }
            }
            catch
            {
                // Excel мог быть без листа, без книги или в состоянии диалога
            }
        }
    }
}
