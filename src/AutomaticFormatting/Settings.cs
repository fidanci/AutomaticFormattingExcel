using System;
using Microsoft.Win32;

namespace AutomaticFormatting
{
    /// <summary>User preferences, stored per user in HKCU so nothing is written into workbooks.</summary>
    internal static class Settings
    {
        private const string KeyPath = @"Software\AutomaticFormatting";

        /// <summary>Ready-made header colors (RGB).</summary>
        public static readonly int[] Colors = { 0x1F4E78, 0x217346, 0x595959, 0x7B2C3B, 0x5B3F8C, 0x0F6B6B };
        public static readonly string[] ColorNames = { "Lacivert", "Yeşil", "Gri", "Bordo", "Mor", "Petrol" };

        public static int ColorIndex { get; private set; }
        /// <summary>A color the user picked, or -1. Its index comes after the last ready-made one.</summary>
        public static int CustomColor { get; private set; } = -1;
        public static int Color => ColorIndex < Colors.Length ? Colors[ColorIndex] : CustomColor;
        /// <summary>White, or black on a light color.</summary>
        public static int TextColor => IsLight(Color) ? 0 : 0xFFFFFF;
        /// <summary>Format by itself after typing or pasting. Off by default: it can clear Excel's undo history.</summary>
        public static bool Auto { get; private set; }
        /// <summary>Fit the column and the row to a cell while the user types.</summary>
        public static bool Resize { get; private set; } = true;
        public static bool FreezeHeader { get; private set; } = true;
        /// <summary>A light fill on every second row.</summary>
        public static bool Stripes { get; private set; } = true;
        /// <summary>Filter arrows in the header. Not added while the user types.</summary>
        public static bool Filter { get; private set; } = true;

        public static void Load()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
            {
                if (key == null) return;
                int custom = Read(key, nameof(CustomColor), -1);
                CustomColor = custom >= 0 && custom <= 0xFFFFFF ? custom : -1;
                int color = Read(key, nameof(ColorIndex), 0);
                ColorIndex = color >= 0 && color < ColorCount ? color : 0;
                Auto = Read(key, nameof(Auto), 0) != 0;
                Resize = Read(key, nameof(Resize), 1) != 0;
                FreezeHeader = Read(key, nameof(FreezeHeader), 1) != 0;
                Stripes = Read(key, nameof(Stripes), 1) != 0;
                Filter = Read(key, nameof(Filter), 1) != 0;
            }
        }

        public static void SetColorIndex(int value) { ColorIndex = value; Write(nameof(ColorIndex), value); }
        public static void SetCustomColor(int rgb)
        {
            CustomColor = rgb;
            Write(nameof(CustomColor), rgb);
            SetColorIndex(Colors.Length);
        }

        public static int ColorCount => Colors.Length + (CustomColor < 0 ? 0 : 1);

        public static bool IsHeaderColor(int rgb) => rgb == CustomColor || Array.IndexOf(Colors, rgb) >= 0;

        internal static bool IsLight(int rgb) => (rgb >> 16) * 299 + (rgb >> 8 & 0xFF) * 587 + (rgb & 0xFF) * 114 > 150000;

        public static void SetAuto(bool value) { Auto = value; Write(nameof(Auto), value ? 1 : 0); }
        public static void SetResize(bool value) { Resize = value; Write(nameof(Resize), value ? 1 : 0); }
        public static void SetFreezeHeader(bool value) { FreezeHeader = value; Write(nameof(FreezeHeader), value ? 1 : 0); }

        public static void SetStripes(bool value) { Stripes = value; Write(nameof(Stripes), value ? 1 : 0); }
        public static void SetFilter(bool value) { Filter = value; Write(nameof(Filter), value ? 1 : 0); }

        private static int Read(RegistryKey key, string name, int fallback) =>
            key.GetValue(name) is int value ? value : fallback;

        private static void Write(string name, int value)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
                key.SetValue(name, value, RegistryValueKind.DWord);
        }
    }
}
