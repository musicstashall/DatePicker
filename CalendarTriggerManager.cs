using System;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace DatePicker
{
    public static class CalendarTriggerManager
    {
        private static CalendarChildForm _calendarForm;
        private static Excel.Application _application;

        public static void Initialize(Excel.Application application)
        {
            DebugLog.Write("CalendarTriggerManager.Initialize");
            _application = application;
        }

        public static void SetForm(CalendarChildForm form)
        {
            DebugLog.Write("CalendarTriggerManager.SetForm");
            _calendarForm = form;
        }

        // Парковка окна при активации листа (оставляем отключённой)
        public static void ReparkWindow()
        {
            DebugLog.Write("CalendarTriggerManager.ReparkWindow");

            if (_calendarForm == null || _calendarForm.IsDisposed)
            {
                DebugLog.Write("ReparkWindow: _calendarForm is null or disposed");
                return;
            }

            if (_application == null)
            {
                DebugLog.Write("ReparkWindow: _application is null");
                return;
            }

            IntPtr hwnd = new IntPtr(_application.ActiveWindow.Hwnd);
            DebugLog.Write("ReparkWindow: ActiveWindow.Hwnd = " + hwnd);
        }

        // =========================================================
        //  ПОКАЗ КАЛЕНДАРЯ ПО КЛИКУ / ДВОЙНОМУ КЛИКУ
        // =========================================================
        public static void ShowCalendarByClick(Excel.Range target, int eventId)
        {
            DebugLog.Write($"ShowCalendarByClick: eventId={eventId}, target={target?.Address}");

            if (_application == null)
            {
                DebugLog.Write("ShowCalendarByClick: _application is null");
                return;
            }

            if (!CustomUIRibbon.TriggerEnabled)
            {
                DebugLog.Write("ShowCalendarByClick: TriggerEnabled = false");
                return;
            }

            if (CustomUIRibbon.SelectedEventId != eventId)
            {
                DebugLog.Write($"ShowCalendarByClick: SelectedEventId={CustomUIRibbon.SelectedEventId} != {eventId}");
                return;
            }

            if (!IsColumnMatched(target))
            {
                DebugLog.Write("ShowCalendarByClick: column not matched");
                return;
            }

            if (_calendarForm == null || _calendarForm.IsDisposed)
            {
                DebugLog.Write("ShowCalendarByClick: _calendarForm is null or disposed");
                return;
            }

            DebugLog.Write("ShowCalendarByClick: calling ShowNearRange");
            _calendarForm.ShowNearRange(_application, target);
        }

        public static void HideCalendar()
        {
            DebugLog.Write("CalendarTriggerManager.HideCalendar");

            if (_calendarForm != null && _calendarForm.Visible)
            {
                DebugLog.Write("HideCalendar: Hide()");
                _calendarForm.Hide();
            }
        }

        // =========================================================
        //  СРАВНЕНИЕ КОЛОНКИ (int → буква)
        // =========================================================
        private static bool IsColumnMatched(Excel.Range target)
        {
            if (target == null)
            {
                DebugLog.Write("IsColumnMatched: target is null");
                return false;
            }

            Excel.Range cell = target.Cells[1, 1];

            int col = cell.Column;
            string colLetter = ColumnNumberToLetter(col);

            string expectedCol = ColumnIdToLetter(CustomUIRibbon.SelectedColumnId);

            DebugLog.Write($"IsColumnMatched: col={col}, colLetter={colLetter}, expectedCol={expectedCol}");

            if (expectedCol == null)
                return false;

            return string.Equals(colLetter, expectedCol, StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsColumnMatchedForExternal(Excel.Range target)
        {
            return IsColumnMatched(target);
        }

        private static string ColumnIdToLetter(int id)
        {
            switch (id)
            {
                case SettingsManager.COL_A: return "A";
                case SettingsManager.COL_B: return "B";
                case SettingsManager.COL_C: return "C";
                case SettingsManager.COL_D: return "D";
                case SettingsManager.COL_E: return "E";
                default: return null;
            }
        }

        private static string ColumnNumberToLetter(int columnNumber)
        {
            int temp;
            string letter = string.Empty;

            while (columnNumber > 0)
            {
                temp = (columnNumber - 1) % 26;
                letter = Convert.ToChar(temp + 65) + letter;
                columnNumber = (columnNumber - temp - 1) / 26;
            }

            return letter;
        }

        // =====================================================================
        //  ВСТАВКА ДАТЫ С УЧЁТОМ ТЕКУЩЕГО ФОРМАТА
        // =====================================================================
        public static void InsertDateRespectingFormat(Excel.Range cell, DateTime date)
        {
            if (cell == null)
                return;

            string oldFormat = cell.NumberFormat;

            cell.Value = date;

            if (IsDateFormat(oldFormat))
            {
                DebugLog.Write("InsertDate: existing date format preserved → " + oldFormat);
                return;
            }

            string fmt = SettingsManager.Current.DateFormat;
            cell.NumberFormat = fmt;

            DebugLog.Write("InsertDate: applied new format → " + fmt);
        }

        // =====================================================================
        //  ОПРЕДЕЛЕНИЕ ДАТНОГО ФОРМАТА
        // =====================================================================
        private static bool IsDateFormat(string fmt)
        {
            if (string.IsNullOrEmpty(fmt))
                return false;

            fmt = fmt.ToLowerInvariant();

            bool hasDateTokens =
                fmt.Contains("d") ||
                fmt.Contains("m") ||
                fmt.Contains("y") ||
                fmt.Contains("г");

            bool hasNumericTokens =
                fmt.Contains("0") ||
                fmt.Contains("#") ||
                fmt.Contains("?");

            return hasDateTokens && !hasNumericTokens;
        }
    }
}
