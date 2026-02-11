using System.Collections.Generic;
using System.Globalization;

namespace DatePicker
{
    public static class Localization
    {
        // =========================================================
        //  АВТОВЫБОР ЯЗЫКА
        // =========================================================
        public static string AutoLanguage
        {
            get
            {
                string sys = CultureInfo.CurrentUICulture.TwoLetterISOLanguageName;

                // Если язык поддерживается — используем его
                if (_dict.ContainsKey(sys))
                    return sys;

                // Иначе — английский
                return "en";
            }
        }

        // =========================================================
        //  СЛОВАРИ
        // =========================================================
        private static readonly Dictionary<string, Dictionary<string, string>> _dict =
            new Dictionary<string, Dictionary<string, string>>
            {
                // =========================================================
                //  RUSSIAN
                // =========================================================
                ["ru"] = new Dictionary<string, string>
                {
                    // --- Ribbon ---
                    ["Ribbon_Tab"] = "Календарь",

                    ["Ribbon_GroupDatePicker"] = "Календарь",
                    ["Ribbon_GroupSettings"] = "Настройки",
                    ["Ribbon_GroupInfo"] = "Инфо",

                    ["Ribbon_ButtonMonth"] = "Месяц",
                    ["Ribbon_ButtonYear"] = "Год",
                    ["Ribbon_ButtonFloating"] = "Плавающий",
                    ["Ribbon_ButtonHelp"] = "Справка",

                    ["Ribbon_Cell"] = "Ячейка",

                    ["Ribbon_Show"] = "Больше",
                    ["Ribbon_Hide"] = "Меньше",

                    ["Event_Click"] = "1 клик",
                    ["Event_DblClick"] = "2 клика",

                    ["Anim_Horizontal"] = "Горизонтально",
                    ["Anim_Vertical"] = "Вертикально",
                    ["Anim_Fade"] = "Проявление",
                    ["Anim_Off"] = "Отключено",

                    ["Lang_Ru"] = "Русский",
                    ["Lang_En"] = "English",

                    // --- About window ---
                    ["About_Name"] = "DatePicker — надстройка для Excel",
                    ["About_Description"] =
                        "Удобный календарь для Excel:\n" +
                        "• Быстрый выбор даты\n" +
                        "• Всплывающее окно рядом с ячейкой\n" +
                        "• Настройки анимации, языка и поведения",
                    ["About_Author"] = "Автор: Станислав Ка",
                    ["About_CoDev"] = "Разработано совместно с интеллектуальным ассистентом Copilot",
                    ["About_OK"] = "OK",

                    // --- Help text ---
                    ["Help_Usage"] = "Использование календаря:",
                    ["Help_SelectCell"] = "— Выберите ячейку и нажмите кнопку «Календарь».",
                    ["Help_SelectDate"] = "— Выберите дату — она вставится автоматически.",
                    ["Help_Close"] = "— Календарь закрывается при потере фокуса.",
                    ["Help_Settings"] = "Настройки сохраняются автоматически.",
                    ["Help_Title"] = "Справка",

                    // --- Tooltips ---
                    ["Tip_ButtonMonth"] = "Календарь на месяц",
                    ["SuperTip_ButtonMonth"] =
                        "Показывает маленький календарь в отдельном окне\n" +
                        "• Выберите дату\n" +
                        "• Дата вставится в ячейку\n" +
                        "• Всегда под рукой\n\n" +
                        "Нажмите, чтобы показать календарь.",

                    ["Tip_ButtonYear"] = "Календарь на год",
                    ["SuperTip_ButtonYear"] =
                        "Показывает большой календарь в отдельном окне\n" +
                        "• Выберите дату\n" +
                        "• Дата вставится в ячейку\n" +
                        "• Удобно для выбора года\n\n" +
                        "Нажмите, чтобы показать календарь.",

                    ["Tip_Trigger"] = "Всплывающий календарь",
                    ["SuperTip_Trigger"] =
                        "Включает режим показа календаря рядом с активной ячейкой прямо на листе.\n\n" +
                        "Нажмите, чтобы изменить режим.",

                    ["Tip_Anim"] = "Тип анимации",
                    ["SuperTip_Anim"] =
                        "Переключает режим анимации всплывающего календаря:\n" +
                        "• Горизонтальная\n" +
                        "• Вертикальная\n" +
                        "• Плавное проявление\n" +
                        "• Отключено\n\n" +
                        "Нажмите, чтобы изменить режим.",

                    ["Tip_SettingsToggle"] = "Дополнительные настройки",
                    ["SuperTip_SettingsToggle"] =
                        "Отображает или скрывает настройки:\n" +
                        "• Ячейка\n" +
                        "• Действие\n" +
                        "• Язык\n\n" +
                        "Нажмите, чтобы показать или скрыть.",

                    ["Tip_Column"] = "Колонка",
                    ["SuperTip_Column"] =
                        "Выберите колонку для показа всплывающего календаря через меню или переключение кнопки.\n\n" +
                        "Нажмите кнопку, чтобы переключить состояние, или язычок, чтобы открыть меню.",

                    ["Tip_Event"] = "Действие",
                    ["SuperTip_Event"] =
                        "Выберите действие для показа всплывающего календаря:\n" +
                        "• Один клик\n" +
                        "• Двойной клик\n\n" +
                        "Нажмите кнопку, чтобы переключить состояние, или язычок, чтобы открыть меню.",

                    ["Tip_Lang"] = "Язык интерфейса",
                    ["SuperTip_Lang"] =
                        "Выберите язык интерфейса надстройки.\n\n" +
                        "Нажмите, чтобы открыть меню.",

                    ["Tip_Help"] = "Справочная информация",
                    ["SuperTip_Help"] =
                        "Нажмите, чтобы открыть окно О программе."
                },

                // =========================================================
                //  ENGLISH
                // =========================================================
                ["en"] = new Dictionary<string, string>
                {
                    ["Ribbon_Tab"] = "DatePicker",

                    ["Ribbon_GroupDatePicker"] = "Calendar",
                    ["Ribbon_GroupSettings"] = "Settings",
                    ["Ribbon_GroupInfo"] = "Info",

                    ["Ribbon_ButtonMonth"] = "Month",
                    ["Ribbon_ButtonYear"] = "Year",
                    ["Ribbon_ButtonFloating"] = "Floating",
                    ["Ribbon_ButtonHelp"] = "Help",

                    ["Ribbon_Cell"] = "Cell",

                    ["Ribbon_Show"] = "More",
                    ["Ribbon_Hide"] = "Less",

                    ["Event_Click"] = "1 click",
                    ["Event_DblClick"] = "2 clicks",

                    ["Anim_Horizontal"] = "Horizontal",
                    ["Anim_Vertical"] = "Vertical",
                    ["Anim_Fade"] = "Fade",
                    ["Anim_Off"] = "Off",

                    ["Lang_Ru"] = "Russian",
                    ["Lang_En"] = "English",

                    ["About_Name"] = "DatePicker — Excel Add‑In",
                    ["About_Description"] =
                        "A convenient calendar for Excel:\n" +
                        "• Quick date selection\n" +
                        "• Popup window near the cell\n" +
                        "• Animation, language and behavior settings",
                    ["About_Author"] = "Author: Stanislav Ka",
                    ["About_CoDev"] = "Developed in collaboration with an intelligent assistant",
                    ["About_OK"] = "OK",

                    ["Help_Usage"] = "Using the calendar:",
                    ["Help_SelectCell"] = "— Select a cell and click the Calendar button.",
                    ["Help_SelectDate"] = "— Pick a date — it will be inserted automatically.",
                    ["Help_Close"] = "— The calendar closes when it loses focus.",
                    ["Help_Settings"] = "Settings are saved automatically.",
                    ["Help_Title"] = "Help",

                    ["Tip_ButtonMonth"] = "Month calendar",
                    ["SuperTip_ButtonMonth"] =
                        "Shows a small calendar window.\n" +
                        "• Pick a date\n" +
                        "• The date is inserted into the cell\n" +
                        "• Always at hand\n\n" +
                        "Click to open the calendar.",

                    ["Tip_ButtonYear"] = "Year calendar",
                    ["SuperTip_ButtonYear"] =
                        "Shows a large calendar window.\n" +
                        "• Pick a date\n" +
                        "• The date is inserted into the cell\n" +
                        "• Convenient for selecting a year\n\n" +
                        "Click to open the calendar.",

                    ["Tip_Trigger"] = "Floating calendar",
                    ["SuperTip_Trigger"] =
                        "Enables showing the calendar next to the active cell directly on the sheet.\n\n" +
                        "Click to toggle.",

                    ["Tip_Anim"] = "Animation type",
                    ["SuperTip_Anim"] =
                        "Switches the animation mode of the floating calendar:\n" +
                        "• Horizontal\n" +
                        "• Vertical\n" +
                        "• Fade\n" +
                        "• Off\n\n" +
                        "Click to change the mode.",

                    ["Tip_SettingsToggle"] = "Additional settings",
                    ["SuperTip_SettingsToggle"] =
                        "Shows or hides settings:\n" +
                        "• Cell\n" +
                        "• Action\n" +
                        "• Language\n\n" +
                        "Click to toggle.",

                    ["Tip_Column"] = "Column",
                    ["SuperTip_Column"] =
                        "Select the column for the floating calendar via menu or button cycling.\n\n" +
                        "Click the button to cycle, or the arrow to open the menu.",

                    ["Tip_Event"] = "Action",
                    ["SuperTip_Event"] =
                        "Choose which action opens the floating calendar:\n" +
                        "• Single click\n" +
                        "• Double click\n\n" +
                        "Click the button to cycle, or the arrow to open the menu.",

                    ["Tip_Lang"] = "Interface language",
                    ["SuperTip_Lang"] =
                        "Select the preferred interface language.\n\n" +
                        "Click to open the menu.",

                    ["Tip_Help"] = "Help",
                    ["SuperTip_Help"] =
                        "Click to open the About window."
                },

                // =========================================================
                //  GERMAN
                // =========================================================
                ["de"] = new Dictionary<string, string>
                {
                    ["Ribbon_Tab"] = "DatePicker",

                    ["Ribbon_GroupDatePicker"] = "Kalender",
                    ["Ribbon_GroupSettings"] = "Einstellungen",
                    ["Ribbon_GroupInfo"] = "Info",

                    ["Ribbon_ButtonMonth"] = "Monat",
                    ["Ribbon_ButtonYear"] = "Jahr",
                    ["Ribbon_ButtonFloating"] = "Schwebend",
                    ["Ribbon_ButtonHelp"] = "Hilfe",

                    ["Ribbon_Cell"] = "Zelle",

                    ["Ribbon_Show"] = "Mehr",
                    ["Ribbon_Hide"] = "Weniger",

                    ["Event_Click"] = "1 Klick",
                    ["Event_DblClick"] = "2 Klicks",

                    ["Anim_Horizontal"] = "Horizontal",
                    ["Anim_Vertical"] = "Vertikal",
                    ["Anim_Fade"] = "Einblenden",
                    ["Anim_Off"] = "Aus",

                    ["Lang_Ru"] = "Russisch",
                    ["Lang_En"] = "Englisch",

                    ["About_Name"] = "DatePicker — Excel‑Add‑In",
                    ["About_Description"] =
                        "Ein praktischer Kalender für Excel:\n" +
                        "• Schnelle Datumsauswahl\n" +
                        "• Popup‑Fenster neben der Zelle\n" +
                        "• Animation, Sprache und Verhalten einstellbar",
                    ["About_Author"] = "Autor: Stanislav Ka",
                    ["About_CoDev"] = "Entwickelt in Zusammenarbeit mit einem intelligenten Assistenten",
                    ["About_OK"] = "OK",

                    ["Tip_Help"] = "Info",
                    ["SuperTip_Help"] = "Klicken, um das Infofenster zu öffnen."
                },

                // =========================================================
                //  FRENCH
                // =========================================================
                ["fr"] = new Dictionary<string, string>
                {
                    ["Ribbon_Tab"] = "DatePicker",

                    ["Ribbon_GroupDatePicker"] = "Calendrier",
                    ["Ribbon_GroupSettings"] = "Paramètres",
                    ["Ribbon_GroupInfo"] = "Info",

                    ["Ribbon_ButtonMonth"] = "Mois",
                    ["Ribbon_ButtonYear"] = "Année",
                    ["Ribbon_ButtonFloating"] = "Flottant",
                    ["Ribbon_ButtonHelp"] = "Aide",

                    ["Ribbon_Cell"] = "Cellule",

                    ["Ribbon_Show"] = "Plus",
                    ["Ribbon_Hide"] = "Moins",

                    ["Event_Click"] = "1 clic",
                    ["Event_DblClick"] = "2 clics",

                    ["Anim_Horizontal"] = "Horizontal",
                    ["Anim_Vertical"] = "Vertical",
                    ["Anim_Fade"] = "Fondu",
                    ["Anim_Off"] = "Désactivé",

                    ["Lang_Ru"] = "Russe",
                    ["Lang_En"] = "Anglais",

                    ["About_Name"] = "DatePicker — module Excel",
                    ["About_Description"] =
                        "Un calendrier pratique pour Excel :\n" +
                        "• Sélection rapide de date\n" +
                        "• Fenêtre contextuelle près de la cellule\n" +
                        "• Animation, langue et comportement configurables",
                    ["About_Author"] = "Auteur : Stanislav Ka",
                    ["About_CoDev"] = "Développé en collaboration avec un assistant intelligent",
                    ["About_OK"] = "OK",

                    ["Tip_Help"] = "Aide",
                    ["SuperTip_Help"] = "Cliquez pour ouvrir la fenêtre À propos."
                },

                // =========================================================
                //  CHINESE (Simplified)
                // =========================================================
                ["zh"] = new Dictionary<string, string>
                {
                    ["Ribbon_Tab"] = "日期选择器",

                    ["Ribbon_GroupDatePicker"] = "日历",
                    ["Ribbon_GroupSettings"] = "设置",
                    ["Ribbon_GroupInfo"] = "信息",

                    ["Ribbon_ButtonMonth"] = "月份",
                    ["Ribbon_ButtonYear"] = "年份",
                    ["Ribbon_ButtonFloating"] = "浮动",
                    ["Ribbon_ButtonHelp"] = "帮助",

                    ["Ribbon_Cell"] = "单元格",

                    ["Ribbon_Show"] = "更多",
                    ["Ribbon_Hide"] = "更少",

                    ["Event_Click"] = "单击",
                    ["Event_DblClick"] = "双击",

                    ["Anim_Horizontal"] = "水平",
                    ["Anim_Vertical"] = "垂直",
                    ["Anim_Fade"] = "淡入",
                    ["Anim_Off"] = "关闭",

                    ["Lang_Ru"] = "俄语",
                    ["Lang_En"] = "英语",

                    ["About_Name"] = "DatePicker — Excel 插件",
                    ["About_Description"] =
                        "适用于 Excel 的便捷日历：\n" +
                        "• 快速选择日期\n" +
                        "• 在单元格旁弹出窗口\n" +
                        "• 可配置动画、语言和行为",
                    ["About_Author"] = "作者：Stanislav Ka",
                    ["About_CoDev"] = "由 与智能助手协作开发",
                    ["About_OK"] = "确定",

                    ["Tip_Help"] = "帮助",
                    ["SuperTip_Help"] = "点击打开关于窗口。"
                }
            };

        // =========================================================
        //  ДОСТУП К ПЕРЕВОДАМ
        // =========================================================
        public static string T(string key)
        {
            string lang = CustomUIRibbon.CurrentLanguage;

            if (_dict.TryGetValue(lang, out var langDict) &&
                langDict.TryGetValue(key, out var value))
                return value;

            if (_dict.TryGetValue("en", out var enDict) &&
                enDict.TryGetValue(key, out var enValue))
                return enValue;

            return key;
        }
    }
}
