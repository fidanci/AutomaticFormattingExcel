using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace AutomaticFormatting
{
    /// <summary>
    /// Finds texts with spaces around them, and columns of numbers that arrived as text. Works on plain values,
    /// without Excel. Codes must stay text: a column is only turned into numbers when every cell in it is one.
    /// </summary>
    internal sealed class TextCleaner
    {
        private const int LongestNumber = 11; // longer ones are barcodes and the like
        private static readonly char[] Spaces = { ' ', '\u00A0', '\t' };
        private static readonly Regex CodeHeading = new Regex(
            @"kod|barkod|numara|telefon|iban|seri|\b(no|tel|gsm|tc|vergi|posta|sku|ean|id|code|phone)\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private readonly Regex _number;
        private readonly string _decimal, _thousands;

        public TextCleaner(string decimalSeparator, string thousandsSeparator)
        {
            _decimal = decimalSeparator;
            _thousands = thousandsSeparator;
            string d = Regex.Escape(_decimal), t = Regex.Escape(_thousands);
            _number = new Regex($@"^-?(0|[1-9][0-9]*|[1-9][0-9]{{0,2}}({t}[0-9]{{3}})+)({d}[0-9]+)?$", RegexOptions.CultureInvariant);
        }

        /// <summary>Whether a heading says that the column holds codes, not amounts.</summary>
        public static bool IsCode(string heading) => CodeHeading.IsMatch(heading);

        public static string Trim(string text) => text.Trim(Spaces);

        /// <summary>Null when the text is not surely a number: "007", "1.2.3" or "12 kg".</summary>
        public double? Number(string text)
        {
            text = Trim(text);
            if (!_number.IsMatch(text)) return null;
            string plain = (_thousands == "" ? text : text.Replace(_thousands, "")).Replace(_decimal, ".");
            if (plain.TrimStart('-').Split('.')[0].Length > LongestNumber) return null;
            return double.Parse(plain, CultureInfo.InvariantCulture);
        }

        /// <summary>Whether the texts in a column are all numbers. Formulas do not count.</summary>
        public bool IsNumbers(string heading, IEnumerable<object> values)
        {
            if (heading != null && IsCode(heading)) return false;
            bool any = false;
            foreach (object value in values)
            {
                if (value is bool) return false;
                if (!(value is string text) || Trim(text) == "") continue;
                if (Number(text) == null) return false;
                any = true;
            }
            return any;
        }
    }
}
