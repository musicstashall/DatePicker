using System;
using System.Drawing;
using System.Windows.Forms;

namespace DatePicker
{
    public class DebugForm : Form
    {
        private TextBox _box;
        private Timer _refreshTimer;

        public DebugForm()
        {
            Text = "Debug Log";
            FormBorderStyle = FormBorderStyle.SizableToolWindow;

            // Позиция и размер
            StartPosition = FormStartPosition.Manual;
            Left = 0;
            Top = 0;
            Width = 440;
            Height = 850;

            _box = new TextBox();
            _box.Multiline = true;
            _box.ScrollBars = ScrollBars.Vertical;
            _box.ReadOnly = true;
            _box.Font = new Font("Consolas", 10);
            _box.Dock = DockStyle.Fill;

            Button btnClear = new Button();
            btnClear.Text = "Очистить";
            btnClear.Width = 90;
            btnClear.Click += delegate
            {
                DebugLog.Clear();
                RefreshLog();
            };

            Button btnCopy = new Button();
            btnCopy.Text = "Копировать";
            btnCopy.Width = 90;
            btnCopy.Click += delegate
            {
                Clipboard.SetText(_box.Text);
            };

            Button btnClose = new Button();
            btnClose.Text = "Закрыть";
            btnClose.Width = 90;
            btnClose.Click += delegate { Close(); };

            FlowLayoutPanel panel = new FlowLayoutPanel();
            panel.FlowDirection = FlowDirection.LeftToRight;
            panel.Height = 40;
            panel.Dock = DockStyle.Bottom;
            panel.Padding = new Padding(10);
            panel.Controls.Add(btnClear);
            panel.Controls.Add(btnCopy);
            panel.Controls.Add(btnClose);

            Controls.Add(_box);
            Controls.Add(panel);

            _refreshTimer = new Timer();
            _refreshTimer.Interval = 500;
            _refreshTimer.Tick += delegate { RefreshLog(); };
            _refreshTimer.Start();

            RefreshLog();
        }


        private void RefreshLog()
        {
            string text = DebugLog.ReadAll();
            if (_box.Text != text)
            {
                _box.Text = text;
                _box.SelectionStart = _box.Text.Length;
                _box.ScrollToCaret();
            }
        }
    }
}
