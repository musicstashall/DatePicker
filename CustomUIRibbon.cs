using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace DatePicker
{
    [ComVisible(true)]
    public class CustomUIRibbon : ExcelRibbon
    {
        private static IRibbonUI _ribbon;

        private static bool _triggerEnabled = false;

        private static int _selectedColumnId = SettingsManager.COL_A;      // по умолчанию B
        private static int _selectedEventId = SettingsManager.EVT_CLICK;  // по умолчанию Click

        private static string _volatileLanguage = null;
        private static bool _settingsExpanded = false;

        private static DatePickerForm _openForm = null;

        public static bool TriggerEnabled => _triggerEnabled;
        public static int SelectedEventId => _selectedEventId;
        public static int SelectedColumnId => _selectedColumnId;

        public static string CurrentLanguage =>
            _volatileLanguage ?? Localization.AutoLanguage;

        // =========================================================
        //  RibbonLoaded
        // =========================================================
        public void RibbonLoaded(IRibbonUI ribbon)
        {
            _ribbon = ribbon;

            // Загружаем настройки
            SettingsManager.Load();

            // Синхронизируем ColumnId и EventId с SettingsManager
            _selectedColumnId = SettingsManager.Current.ColumnId;
            _selectedEventId = SettingsManager.Current.EventId;

            try
            {
                var app = (Excel.Application)ExcelDnaUtil.Application;
                var events = (Excel.AppEvents_Event)app;

                events.SheetActivate += (sh) => _ribbon?.Invalidate();
                events.SheetSelectionChange += (sh, t) => _ribbon?.Invalidate();
                events.SheetChange += (sh, t) => _ribbon?.Invalidate();
                events.WorkbookActivate += (wb) => _ribbon?.Invalidate();
                events.WorkbookOpen += (wb) => _ribbon?.Invalidate();
                events.NewWorkbook += (wb) => _ribbon?.Invalidate();
            }
            catch { }

            _ribbon.Invalidate();
        }

        // =========================================================
        //  КАЛЕНДАРЬ — ОДНО ОКНО
        // =========================================================

        public bool GetCalendarButtonsVisible(IRibbonControl control)
        {
            try
            {
                var app = (Excel.Application)ExcelDnaUtil.Application;
                return app.ActiveSheet != null;
            }
            catch
            {
                return false;
            }
        }

        public void DisplayMonthDatepicker(IRibbonControl control)
        {
            if (_openForm != null && !_openForm.IsDisposed)
            {
                _openForm.Activate();
                return;
            }

            _openForm = new DatePickerForm(false);
            _openForm.FormClosed += (s, e) => _openForm = null;
            _openForm.Show();
        }

        public void DisplayYearDatepicker(IRibbonControl control)
        {
            if (_openForm != null && !_openForm.IsDisposed)
            {
                _openForm.Activate();
                return;
            }

            _openForm = new DatePickerForm(true);
            _openForm.FormClosed += (s, e) => _openForm = null;
            _openForm.Show();
        }

        public string GetMonthButtonLabel(IRibbonControl control)
        {
            return Localization.T("Ribbon_ButtonMonth");
        }

        public string GetYearButtonLabel(IRibbonControl control)
        {
            return Localization.T("Ribbon_ButtonYear");
        }

        // =========================================================
        //  ПЛАВАЮЩИЙ
        // =========================================================

        public void TriggerClicked(IRibbonControl control, bool pressed)
        {
            _triggerEnabled = pressed;

            _ribbon.InvalidateControl("ColumnSplitSettings");
            _ribbon.InvalidateControl("EventSplitSettings");
        }

        public bool GetTriggerState(IRibbonControl control) => _triggerEnabled;

        public string GetTriggerButtonLabel(IRibbonControl c)
        {
            return Localization.T("Ribbon_ButtonFloating");
        }

        // =========================================================
        //  ЯЧЕЙКА (ColumnId = int)
        // =========================================================

        public string GetColumnMainLabel(IRibbonControl control)
        {
            return Localization.T("Ribbon_Cell") + ": " + ColumnIdToLabel(_selectedColumnId);
        }

        public void ColumnMainClicked(IRibbonControl control)
        {
            switch (_selectedColumnId)
            {
                case SettingsManager.COL_A: _selectedColumnId = SettingsManager.COL_B; break;
                case SettingsManager.COL_B: _selectedColumnId = SettingsManager.COL_C; break;
                case SettingsManager.COL_C: _selectedColumnId = SettingsManager.COL_D; break;
                case SettingsManager.COL_D: _selectedColumnId = SettingsManager.COL_E; break;
                default: _selectedColumnId = SettingsManager.COL_A; break;
            }

            SettingsManager.Current.ColumnId = _selectedColumnId;
            SettingsManager.Save();

            _ribbon.InvalidateControl("ColumnMainSettings");
            _ribbon.InvalidateControl("ColumnMenuSettings");
        }

        public void ColumnMenuItemClicked(IRibbonControl control)
        {
            // Раньше тут был int.TryParse(control.Id),
            // теперь ID = "COL_A" / "COL_B" / ... → маппим явно
            switch (control.Id)
            {
                case "COL_A": _selectedColumnId = SettingsManager.COL_A; break;
                case "COL_B": _selectedColumnId = SettingsManager.COL_B; break;
                case "COL_C": _selectedColumnId = SettingsManager.COL_C; break;
                case "COL_D": _selectedColumnId = SettingsManager.COL_D; break;
                case "COL_E": _selectedColumnId = SettingsManager.COL_E; break;
            }

            SettingsManager.Current.ColumnId = _selectedColumnId;
            SettingsManager.Save();

            _ribbon.InvalidateControl("ColumnMainSettings");
            _ribbon.InvalidateControl("ColumnMenuSettings");
        }

        private string ColumnIdToLabel(int id)
        {
            switch (id)
            {
                case SettingsManager.COL_A: return "A";
                case SettingsManager.COL_B: return "B";
                case SettingsManager.COL_C: return "C";
                case SettingsManager.COL_D: return "D";
                case SettingsManager.COL_E: return "E";
                default: return "?";
            }
        }

        // =========================================================
        //  КЛИК / ДВОЙНОЙ КЛИК (EventId = int)
        // =========================================================

        public string GetEventMainLabel(IRibbonControl control)
        {
            return _selectedEventId == SettingsManager.EVT_CLICK
                ? Localization.T("Event_Click")
                : Localization.T("Event_DblClick");
        }

        public string GetEventClickLabel(IRibbonControl control)
        {
            return Localization.T("Event_Click");
        }

        public string GetEventDblClickLabel(IRibbonControl control)
        {
            return Localization.T("Event_DblClick");
        }

        public void EventMainClicked(IRibbonControl control)
        {
            _selectedEventId = _selectedEventId == SettingsManager.EVT_CLICK
                ? SettingsManager.EVT_DBLCLICK
                : SettingsManager.EVT_CLICK;

            SettingsManager.Current.EventId = _selectedEventId;
            SettingsManager.Save();

            _ribbon.InvalidateControl("EventMainSettings");
            _ribbon.InvalidateControl("EventMenuSettings");
        }

        public void EventMenuItemClicked(IRibbonControl control)
        {
            // Раньше тут был int.TryParse(control.Id),
            // теперь ID = "EVT_CLICK" / "EVT_DBLCLICK"
            switch (control.Id)
            {
                case "EVT_CLICK": _selectedEventId = SettingsManager.EVT_CLICK; break;
                case "EVT_DBLCLICK": _selectedEventId = SettingsManager.EVT_DBLCLICK; break;
            }

            SettingsManager.Current.EventId = _selectedEventId;
            SettingsManager.Save();

            _ribbon.InvalidateControl("EventMainSettings");
            _ribbon.InvalidateControl("EventMenuSettings");
        }

        // =========================================================
        //  АНИМАЦИЯ — ОДНА БОЛЬШАЯ КНОПКА (int + константы)
        // =========================================================

        public string GetAnimationTypeLabel(IRibbonControl control)
        {
            switch (SettingsManager.Current.AnimationType)
            {
                case SettingsManager.ANIM_HORIZONTAL:
                    return Localization.T("Anim_Horizontal");

                case SettingsManager.ANIM_VERTICAL:
                    return Localization.T("Anim_Vertical");

                case SettingsManager.ANIM_FADE:
                    return Localization.T("Anim_Fade");

                case SettingsManager.ANIM_OFF:
                default:
                    return Localization.T("Anim_Off");
            }
        }

        public void AnimationTypeCycle(IRibbonControl control)
        {
            switch (SettingsManager.Current.AnimationType)
            {
                case SettingsManager.ANIM_HORIZONTAL:
                    SettingsManager.Current.AnimationType = SettingsManager.ANIM_VERTICAL;
                    break;

                case SettingsManager.ANIM_VERTICAL:
                    SettingsManager.Current.AnimationType = SettingsManager.ANIM_FADE;
                    break;

                case SettingsManager.ANIM_FADE:
                    SettingsManager.Current.AnimationType = SettingsManager.ANIM_OFF;
                    break;

                case SettingsManager.ANIM_OFF:
                default:
                    SettingsManager.Current.AnimationType = SettingsManager.ANIM_HORIZONTAL;
                    break;
            }

            SettingsManager.Save();

            _ribbon.InvalidateControl("AnimTypeButton");
        }

        public string GetAnimationTypeImage(IRibbonControl control)
        {
            switch (SettingsManager.Current.AnimationType)
            {
                case SettingsManager.ANIM_HORIZONTAL:
                    return "MoveRight";

                case SettingsManager.ANIM_VERTICAL:
                    return "SortDown";

                case SettingsManager.ANIM_FADE:
                    return "PictureCorrectionsGallery";

                case SettingsManager.ANIM_OFF:
                default:
                    return "CancelRequest";
            }
        }

        // =========================================================
        //  HELP / INFO
        // =========================================================

        public void OnHelpClick(IRibbonControl control)
        {
            DebugLog.Write("OnHelpClick → AboutForm.ShowAnimated");

            var f = new AboutForm();
            f.ShowAnimated();
        }

        // =========================================================
        //  ЛЕЙБЛЫ ГРУПП
        // =========================================================

        public string GetTabLabel(IRibbonControl c) => Localization.T("Ribbon_Tab");
        public string GetDatePickerGroupLabel(IRibbonControl c) => Localization.T("Ribbon_GroupDatePicker");
        public string GetSettingsGroupLabel(IRibbonControl c) => Localization.T("Ribbon_GroupSettings");
        public string GetAboutGroupLabel(IRibbonControl c) => Localization.T("Ribbon_GroupInfo");

        public string GetHelpButtonLabel(IRibbonControl c) => Localization.T("Ribbon_ButtonHelp");

        // =========================================================
        //  КНОПКА ПОКАЗА / СКРЫТИЯ НАСТРОЕК
        // =========================================================

        public string GetSettingsToggleLabel(IRibbonControl c)
        {
            return _settingsExpanded
                ? Localization.T("Ribbon_Hide")
                : Localization.T("Ribbon_Show");
        }

        public void OnSettingsToggle(IRibbonControl control, bool pressed)
        {
            _settingsExpanded = pressed;

            _ribbon.InvalidateControl("SettingsToggle");
            _ribbon.InvalidateControl("AnimTypeButton");
            _ribbon.InvalidateControl("sepSettings");
            _ribbon.InvalidateControl("ColumnSplitSettings");
            _ribbon.InvalidateControl("EventSplitSettings");
            _ribbon.InvalidateControl("sepLang");
            _ribbon.InvalidateControl("LangGallery");
        }

        public bool GetSettingsToggleState(IRibbonControl control)
        {
            return _settingsExpanded;
        }

        public bool GetSettingsContentVisible(IRibbonControl control)
        {
            return _settingsExpanded;
        }

        // =========================================================
        //  ЯЗЫК (GALLERY)
        // =========================================================

        public string GetLangSwitchLabel(IRibbonControl c)
        {
            return CurrentLanguage == "ru"
                ? Localization.T("Lang_Ru")
                : Localization.T("Lang_En");
        }

        public int GetLangSelectedIndex(IRibbonControl control)
        {
            switch (CurrentLanguage)
            {
                case "ru": return 0;
                case "en": return 1;
                case "de": return 2;
                case "fr": return 3;
                case "zh": return 4;
                default: return 1; // default English
            }
        }

        public void OnLangGallerySelect(IRibbonControl control, string selectedId, int selectedIndex)
        {
            // Раньше: "20"–"24", теперь ID = "LANG_RU" и т.п.
            switch (selectedId)
            {
                case "LANG_RU": _volatileLanguage = "ru"; break;
                case "LANG_EN": _volatileLanguage = "en"; break;
                case "LANG_DE": _volatileLanguage = "de"; break;
                case "LANG_FR": _volatileLanguage = "fr"; break;
                case "LANG_ZH": _volatileLanguage = "zh"; break;
            }

            _ribbon.Invalidate();
        }

        public string GetSettingsToggleImage(IRibbonControl control)
        {
            return _settingsExpanded ? "Delete" : "AddAccount";
        }

        // ===============================
        //  ЛОКАЛИЗАЦИЯ ПОДСКАЗОК
        // ===============================

        public string GetTip_ButtonMonth(IRibbonControl c) => Localization.T("Tip_ButtonMonth");
        public string GetSuperTip_ButtonMonth(IRibbonControl c) => Localization.T("SuperTip_ButtonMonth");

        public string GetTip_ButtonYear(IRibbonControl c) => Localization.T("Tip_ButtonYear");
        public string GetSuperTip_ButtonYear(IRibbonControl c) => Localization.T("SuperTip_ButtonYear");

        public string GetTip_Trigger(IRibbonControl c) => Localization.T("Tip_Trigger");
        public string GetSuperTip_Trigger(IRibbonControl c) => Localization.T("SuperTip_Trigger");

        public string GetTip_Anim(IRibbonControl c) => Localization.T("Tip_Anim");
        public string GetSuperTip_Anim(IRibbonControl c) => Localization.T("SuperTip_Anim");

        public string GetTip_SettingsToggle(IRibbonControl c) => Localization.T("Tip_SettingsToggle");
        public string GetSuperTip_SettingsToggle(IRibbonControl c) => Localization.T("SuperTip_SettingsToggle");

        public string GetTip_Column(IRibbonControl c) => Localization.T("Tip_Column");
        public string GetSuperTip_Column(IRibbonControl c) => Localization.T("SuperTip_Column");

        public string GetTip_Event(IRibbonControl c) => Localization.T("Tip_Event");
        public string GetSuperTip_Event(IRibbonControl c) => Localization.T("SuperTip_Event");

        public string GetTip_Lang(IRibbonControl c) => Localization.T("Tip_Lang");
        public string GetSuperTip_Lang(IRibbonControl c) => Localization.T("SuperTip_Lang");

        public string GetTip_Help(IRibbonControl c) => Localization.T("Tip_Help");
        public string GetSuperTip_Help(IRibbonControl c) => Localization.T("SuperTip_Help");
    }
}
