using System;
using System.Text;
using System.Windows.Forms;

namespace DatePicker
{
    public static class DebugLog
    {
#if DEBUG
        private static readonly object _lock = new object();
        private static readonly StringBuilder _buffer = new StringBuilder(4096);
        private static bool _windowShown = false;
#endif

        public static void Init()
        {
#if DEBUG
            // Показываем окно только один раз
            if (!_windowShown)
            {
                try
                {
                    var dbg = new DebugForm();
                    dbg.Show(); // немодально
                    _windowShown = true;
                }
                catch
                {
                    // игнорируем ошибки
                }
            }
#endif
        }

        public static void Write(string message)
        {
#if DEBUG
            try
            {
                lock (_lock)
                {
                    _buffer.AppendLine(DateTime.Now.ToString("HH:mm:ss.fff") + "  " + message);
                }
            }
            catch
            {
                // игнорируем ошибки
            }
#endif
        }

        public static string ReadAll()
        {
#if DEBUG
            lock (_lock)
            {
                return _buffer.ToString();
            }
#else
            return string.Empty;
#endif
        }

        public static void Clear()
        {
#if DEBUG
            lock (_lock)
            {
                _buffer.Clear();
            }
#endif
        }
    }
}
