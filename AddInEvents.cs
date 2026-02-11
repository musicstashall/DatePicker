using System;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace DatePicker
{
    public class AddInEvents : IExcelAddIn
    {
        private Excel.Application _application;

        public void AutoOpen()
        {
            DebugLog.Init();
            DebugLog.Write("AddInEvents.AutoOpen");

            _application = (Excel.Application)ExcelDnaUtil.Application;

            // Создаём окно один раз при инициализации книги
            DebugLog.Write("AutoOpen → SetForm(new CalendarChildForm())");
            CalendarTriggerManager.SetForm(new CalendarChildForm());

            // Передаём ссылку на приложение
            DebugLog.Write("AutoOpen → Initialize(_application)");
            CalendarTriggerManager.Initialize(_application);

            // Подписки
            _application.SheetBeforeDoubleClick += Application_SheetBeforeDoubleClick;
            _application.SheetSelectionChange += Application_SheetSelectionChange;
            _application.SheetActivate += Application_SheetActivate;
            _application.WorkbookActivate += Application_WorkbookActivate;
        }

        public void AutoClose()
        {
            DebugLog.Write("AddInEvents.AutoClose");

            if (_application != null)
            {
                _application.SheetBeforeDoubleClick -= Application_SheetBeforeDoubleClick;
                _application.SheetSelectionChange -= Application_SheetSelectionChange;
                _application.SheetActivate -= Application_SheetActivate;
                _application.WorkbookActivate -= Application_WorkbookActivate;
                _application = null;
            }

            CalendarTriggerManager.HideCalendar();
        }

        private void Application_WorkbookActivate(Excel.Workbook wb)
        {
            DebugLog.Write("WorkbookActivate → " + wb.Name);

            // Активируем текущий лист вручную
            var sheet = _application.ActiveSheet as Excel.Worksheet;
            if (sheet != null)
                Application_SheetActivate(sheet);
        }

        private void Application_SheetActivate(object Sh)
        {
            DebugLog.Write("SheetActivate");

            CalendarTriggerManager.ReparkWindow();
        }

        private void Application_SheetSelectionChange(object Sh, Excel.Range Target)
        {
            DebugLog.Write("SheetSelectionChange → " + Target.Address);

            // Было: "evClick"
            CalendarTriggerManager.ShowCalendarByClick(Target, SettingsManager.EVT_CLICK);
        }

        private void Application_SheetBeforeDoubleClick(object Sh, Excel.Range Target, ref bool Cancel)
        {
            DebugLog.Write("SheetBeforeDoubleClick → " + Target.Address);

            // Если триггер выключен — НЕ блокируем двойной клик
            if (!CustomUIRibbon.TriggerEnabled)
                return;

            // Если выбран не двойной клик — НЕ блокируем
            if (CustomUIRibbon.SelectedEventId != SettingsManager.EVT_DBLCLICK)
                return;

            // Если колонка не совпадает — НЕ блокируем
            if (!CalendarTriggerManager.IsColumnMatchedForExternal(Target))
                return;

            // Если дошли сюда — календарь действительно будет показан
            Cancel = true;

            CalendarTriggerManager.ShowCalendarByClick(Target, SettingsManager.EVT_DBLCLICK);
        }

    }
}
