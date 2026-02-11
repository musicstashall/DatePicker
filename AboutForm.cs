using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace DatePicker
{
    public class AboutForm : Form
    {
        private bool _preShown = false;
        private bool _allowHide = false;

        public AboutForm()
        {
            DebugLog.Write("AboutForm ctor start");

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            TopMost = false;

            BackColor = Color.White;
            Size = new Size(420, 280);
            Padding = new Padding(1);

            Paint += (s, e) =>
            {
                using (Pen pen = new Pen(Color.FromArgb(200, 200, 200)))
                    e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
            };

            Label lblTitle = new Label
            {
                Text = Localization.T("About_Name"),
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(20, 20)
            };

            Label lblVersion = new Label
            {
                Text = "v" + Assembly.GetExecutingAssembly().GetName().Version.ToString(3),
                Font = new Font("Segoe UI", 9),
                AutoSize = true,
                ForeColor = Color.Gray,
                Location = new Point(22, 50)
            };

            Label lblDesc = new Label
            {
                Text = Localization.T("About_Description"),
                Font = new Font("Segoe UI", 9),
                AutoSize = false,
                Size = new Size(380, 100),
                Location = new Point(20, 80)
            };

            Label lblAuthor = new Label
            {
                Text = Localization.T("About_Author"),
                Font = new Font("Segoe UI", 9),
                AutoSize = true,
                Location = new Point(20, 185)
            };

            Label lblCoDev = new Label
            {
                Text = Localization.T("About_CoDev"),
                Font = new Font("Segoe UI", 9),
                AutoSize = true,
                Location = new Point(20, 210)
            };

            Button btnOk = new Button
            {
                Text = Localization.T("About_OK"),
                Font = new Font("Segoe UI", 9),
                Size = new Size(80, 30),
                Location = new Point(310, 235),
                BackColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnOk.FlatAppearance.BorderColor = Color.Silver;
            btnOk.Click += (s, e) => HideAnimated();

            Controls.Add(lblTitle);
            Controls.Add(lblVersion);
            Controls.Add(lblDesc);
            Controls.Add(lblAuthor);
            Controls.Add(lblCoDev);
            Controls.Add(btnOk);

            // -----------------------------
            // Скрытие по деактивации (корректное)
            // -----------------------------
            this.Deactivate += (s, e) =>
            {
                if (_allowHide)
                {
                    DebugLog.Write("AboutForm.Deactivate → Hide");
                    Native.ShowWindow(this.Handle, Native.SW_HIDE);
                }
            };

            DebugLog.Write("AboutForm ctor end");
        }

        // -----------------------------
        // WS_EX_TOOLWINDOW — чтобы Excel не перехватывал фокус
        // -----------------------------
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

        // -----------------------------
        // Показ с анимацией
        // -----------------------------
        public void ShowAnimated()
        {
            DebugLog.Write("AboutForm.ShowAnimated");

            _allowHide = false;

            if (!_preShown)
            {
                DebugLog.Write("AboutForm: first init Show/Hide");
                this.Show();
                this.Hide();
                _preShown = true;
            }

            CenterRelativeToExcel();

            Native.ShowWindow(this.Handle, Native.SW_HIDE);

            Native.AnimateWindow(this.Handle, 500, Native.AW_ACTIVATE | Native.AW_BLEND);

            this.BringToFront();

            // Разрешаем скрытие только после полного показа
            _allowHide = true;
        }

        // -----------------------------
        // Скрытие с анимацией (по кнопке OK)
        // -----------------------------
        private void HideAnimated()
        {
            _allowHide = false;
            Native.AnimateWindow(this.Handle, 200, Native.AW_BLEND | Native.AW_HIDE);
            Native.ShowWindow(this.Handle, Native.SW_HIDE);
        }

        // -----------------------------
        // Центрирование относительно Excel
        // -----------------------------
        private void CenterRelativeToExcel()
        {
            IntPtr hwndExcel = Native.FindWindow("XLMAIN", null);
            if (hwndExcel == IntPtr.Zero)
                return;

            Native.RECT r;
            Native.GetWindowRect(hwndExcel, out r);

            int x = r.Left + (r.Right - r.Left - this.Width) / 2;
            int y = r.Top + (r.Bottom - r.Top - this.Height) / 2;

            this.Location = new Point(x, y);
        }

        // -----------------------------
        // Native
        // -----------------------------
        public static class Native
        {
            public const int AW_ACTIVATE = 0x00020000;
            public const int AW_BLEND = 0x00080000;
            public const int AW_HIDE = 0x00010000;

            public const int SW_HIDE = 0;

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

            [DllImport("user32.dll")]
            public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

            [DllImport("user32.dll")]
            public static extern IntPtr FindWindow(string className, string windowName);
        }
    }
}
