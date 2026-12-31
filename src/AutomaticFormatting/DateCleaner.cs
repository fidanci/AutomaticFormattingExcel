using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace AutomaticFormatting
{
    internal enum DateOrder { DayFirst, MonthFirst, Unknown, Mixed }

    /// <summary>
    /// Reads dates that arrived as text, such as "1.5.26", "01/05/2026", "2026-05-01" and "1 Mayıs 2026".
    /// Works on plain values, without Excel.
    /// </summary>
    internal sealed class DateCleaner
    {
        private const int YearsAhead = 20; // "46" can still be 2046 in 2026; "47" is 1947
        private static readonly Regex Digits = new Regex(@"^(\d{1,2})([./-])(\d{1,2})\2(\d{4}|\d{2})$", RegexOptions.CultureInvariant);
        private static readonly Regex YearFirst = new Regex(@"^(\d{4})([./-])(\d{1,2})\2(\d{1,2})$", RegexOptions.CultureInvariant);
        private static readonly Regex Named = new Regex(@"^(\d{1,2})[ .\-]+(\p{L}+)\.?[ .\-]+(\d{4}|\d{2})$", RegexOptions.CultureInvariant);
        private static readonly string[] Months = { "ocak", "şubat", "mart", "nisan", "mayıs", "haziran", "temmuz", "ağustos", "eylül", "ekim", "kasım", "aralık" };
        private static readonly CultureInfo Turkish = CultureInfo.GetCultureInfo("tr-TR");

        private readonly int _thisYear;

        public DateCleaner(int thisYear) => _thisYear = thisYear;

        /// <summary>
        /// Which part is the day in a column of texts: a part above 12 can only be a day. Points mean the day comes
        /// first, as in Turkish. Unknown when slashes or dashes leave both readings open.
        /// </summary>
        public static DateOrder OrderOf(IEnumerable<string> texts)
        {
            bool day = false, month = false, open = false;
            foreach (string text in texts)
            {
                var match = Digits.Match(TextCleaner.Trim(text));
                if (!match.Success) continue;
                int first = int.Parse(match.Groups[1].Value), second = int.Parse(match.Groups[3].Value);
                if (first > 12 || match.Groups[2].Value == ".") day = true;
                if (second > 12) month = true;
                if (first <= 12 && second <= 12 && first != second && match.Groups[2].Value != ".") open = true;
            }
            return day && month ? DateOrder.Mixed : day ? DateOrder.DayFirst : month ? DateOrder.MonthFirst :
                open ? DateOrder.Unknown : DateOrder.DayFirst;
        }

        /// <summary>Null when the text is not a date that exists.</summary>
        public DateTime? Read(string text, bool monthFirst = false)
        {
            text = TextCleaner.Trim(text);
            var match = Digits.Match(text);
            if (match.Success) return Date(match.Groups[4].Value, match.Groups[monthFirst ? 1 : 3].Value, match.Groups[monthFirst ? 3 : 1].Value);
            match = YearFirst.Match(text);
            if (match.Success) return Date(match.Groups[1].Value, match.Groups[3].Value, match.Groups[4].Value);
            match = Named.Match(text);
            if (!match.Success) return null;
            string name = match.Groups[2].Value.ToLower(Turkish);
            int month = name.Length < 3 ? 0 : Array.FindIndex(Months, m => m == name || m.Substring(0, 3) == name) + 1;
            return month == 0 ? null : Date(match.Groups[3].Value, month.ToString(), match.Groups[1].Value);
        }

        /// <summary>Whether every text is a date in one of the two readings.</summary>
        public bool IsDates(IEnumerable<string> texts) => texts.All(t => Read(t) != null || Read(t, true) != null);

        private DateTime? Date(string year, string month, string day)
        {
            int y = int.Parse(year), m = int.Parse(month), d = int.Parse(day);
            if (year.Length == 2)
            {
                y += _thisYear / 100 * 100;
                if (y > _thisYear + YearsAhead) y -= 100;
            }
            if (y < 1901 || m < 1 || m > 12 || d < 1 || d > DateTime.DaysInMonth(y, m)) return null;
            return new DateTime(y, m, d);
        }
    }
}
