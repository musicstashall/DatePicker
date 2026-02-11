using Microsoft.Win32;
using System;

namespace DatePicker
{
    public static class SettingsManager
    {
        private const string Root = @"Software\StanislavKa\DatePicker";

        // =========================================================
        //  КОНСТАНТЫ — ЕДИНЫЙ ИСТОЧНИК ИСТИНЫ
        // =========================================================

        // Animation
        public const int ANIM_OFF = 0;   // default (ключ отсутствует)
        public const int ANIM_HORIZONTAL = 1;
        public const int ANIM_VERTICAL = 2;
        public const int ANIM_FADE = 3;

        // Columns
        public const int COL_A = 0;  // default (ключ отсутствует)
        public const int COL_B = 1;
        public const int COL_C = 2;
        public const int COL_D = 3;
        public const int COL_E = 4;

        // Events
        public const int EVT_CLICK = 0;  // default (ключ отсутствует)
        public const int EVT_DBLCLICK = 1;

        // Default date format (используется, если ключ отсутствует)
        public const string DEFAULT_DATE_FORMAT = "dd.mm.yyyy";

        // =========================================================
        //  ТЕКУЩИЕ НАСТРОЙКИ
        // =========================================================

        public static Settings Current { get; private set; } = new Settings();

        // =========================================================
        //  ЗАГРУЗКА
        // =========================================================

        public static void Load()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(Root))
                {
                    if (key == null)
                        return;

                    // AnimationType: отсутствие ключа = OFF
                    object animObj = key.GetValue("AnimationType");
                    Current.AnimationType = animObj == null
                        ? ANIM_OFF
                        : (int)animObj;

                    // ColumnId: отсутствие ключа = COL_A
                    object colObj = key.GetValue("ColumnId");
                    Current.ColumnId = colObj == null
                        ? COL_A
                        : (int)colObj;

                    // EventId: отсутствие ключа = EVT_CLICK
                    object evObj = key.GetValue("EventId");
                    Current.EventId = evObj == null
                        ? EVT_CLICK
                        : (int)evObj;

                    // Offsets: отсутствие ключа = 0
                    Current.OffsetLeft = (int)(key.GetValue("OffsetLeft", 0));
                    Current.OffsetRight = (int)(key.GetValue("OffsetRight", 0));

                    // Language: отсутствие ключа = авто
                    Current.Language = (string)key.GetValue("Language", "");

                    // DateFormat: отсутствие ключа = DEFAULT_DATE_FORMAT
                    Current.DateFormat = (string)key.GetValue("DateFormat", DEFAULT_DATE_FORMAT);
                }
            }
            catch (Exception ex)
            {
                DebugLog.Write("SettingsManager.Load EX: " + ex.Message);
            }
        }

        // =========================================================
        //  СОХРАНЕНИЕ
        // =========================================================

        public static void Save()
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(Root))
                {
                    // AnimationType: default = OFF → ключ удаляется
                    if (Current.AnimationType != ANIM_OFF)
                        key.SetValue("AnimationType", Current.AnimationType, RegistryValueKind.DWord);
                    else
                        key.DeleteValue("AnimationType", false);

                    // ColumnId: default = COL_A → ключ удаляется
                    if (Current.ColumnId != COL_A)
                        key.SetValue("ColumnId", Current.ColumnId, RegistryValueKind.DWord);
                    else
                        key.DeleteValue("ColumnId", false);

                    // EventId: default = EVT_CLICK → ключ удаляется
                    if (Current.EventId != EVT_CLICK)
                        key.SetValue("EventId", Current.EventId, RegistryValueKind.DWord);
                    else
                        key.DeleteValue("EventId", false);

                    // OffsetLeft: default = 0 → ключ удаляется
                    if (Current.OffsetLeft != 0)
                        key.SetValue("OffsetLeft", Current.OffsetLeft, RegistryValueKind.DWord);
                    else
                        key.DeleteValue("OffsetLeft", false);

                    // OffsetRight: default = 0 → ключ удаляется
                    if (Current.OffsetRight != 0)
                        key.SetValue("OffsetRight", Current.OffsetRight, RegistryValueKind.DWord);
                    else
                        key.DeleteValue("OffsetRight", false);

                    // Language: default = авто (empty) → ключ удаляется
                    if (!string.IsNullOrEmpty(Current.Language))
                        key.SetValue("Language", Current.Language, RegistryValueKind.String);
                    else
                        key.DeleteValue("Language", false);

                    // DateFormat: default = DEFAULT_DATE_FORMAT → ключ удаляется
                    if (!string.Equals(Current.DateFormat, DEFAULT_DATE_FORMAT, StringComparison.OrdinalIgnoreCase))
                        key.SetValue("DateFormat", Current.DateFormat, RegistryValueKind.String);
                    else
                        key.DeleteValue("DateFormat", false);
                }
            }
            catch (Exception ex)
            {
                DebugLog.Write("SettingsManager.Save EX: " + ex.Message);
            }
        }

        // =========================================================
        //  КЛАСС ДАННЫХ
        // =========================================================

        public class Settings
        {
            public int AnimationType = ANIM_OFF;  // default
            public int ColumnId = COL_A;          // default
            public int EventId = EVT_CLICK;       // default

            public int OffsetLeft = 0;
            public int OffsetRight = 0;

            public string Language = "";          // auto

            public string DateFormat = DEFAULT_DATE_FORMAT;
        }
    }
}
