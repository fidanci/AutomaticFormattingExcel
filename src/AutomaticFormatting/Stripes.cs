using System;
using System.Collections.Generic;
using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>A light fill on every second row. Cells the user filled keep their own color.</summary>
    internal static class Stripes
    {
        private const int Rgb = 0xEEF3F9; // not one of Excel's own colors, so our stripes can be told apart
        private const int UnionLimit = 30;

        /// <summary>Takes the old stripes off, also when rows have moved, and puts new ones on.</summary>
        public static void Apply(Excel.Application app, Excel.Range body, bool on)
        {
            if (!IsPlain(body)) Clear(app, body);
            if (!on) return;
            var plain = new List<Excel.Range>();
            Collect(body, 1, body.Rows.Count, plain);
            // Many areas at once are much faster. Union instead of an address: that needs the local list separator.
            for (int i = 0; i < plain.Count; i += UnionLimit)
            {
                var part = new object[UnionLimit];
                for (int k = 0; k < UnionLimit; k++) part[k] = i + k < plain.Count ? plain[i + k] : Type.Missing;
                var cells = i + 1 < plain.Count
                    ? (Excel.Range)app.GetType().InvokeMember("Union", BindingFlags.InvokeMethod, null, app, part)
                    : plain[i];
                cells.Interior.Color = Formatter.Bgr(Rgb);
            }
        }

        /// <summary>Whether the second row has a stripe of ours.</summary>
        public static bool Has(Excel.Range body)
        {
            for (int c = 1; body.Rows.Count > 1 && c <= body.Columns.Count; c++)
                if ((double)((Excel.Range)body.Cells[2, c]).Interior.Color == Formatter.Bgr(Rgb)) return true;
            return false;
        }

        private static void Clear(Excel.Application app, Excel.Range body)
        {
            if (body.CountLarge == 1) // Replace would search the whole sheet
            {
                if ((double)body.Interior.Color == Formatter.Bgr(Rgb)) body.Interior.Pattern = Excel.Constants.xlNone;
                return;
            }
            try
            {
                app.FindFormat.Clear();
                app.ReplaceFormat.Clear();
                app.FindFormat.Interior.Color = Formatter.Bgr(Rgb);
                app.ReplaceFormat.Interior.Pattern = Excel.Constants.xlNone;
                body.Replace("", "", Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, false, false, true, true);
            }
            finally
            {
                app.FindFormat.Clear();
                app.ReplaceFormat.Clear();
            }
        }

        /// <summary>Finds the even rows without a fill; halves the rows until every part is plain.</summary>
        private static void Collect(Excel.Range body, int first, int last, List<Excel.Range> plain)
        {
            int columns = body.Columns.Count;
            if (IsPlain(body.Worksheet.Range[body.Rows[first], body.Rows[last]]))
            {
                for (int r = first + first % 2; r <= last; r += 2) plain.Add((Excel.Range)body.Rows[r]);
                return;
            }
            if (first == last)
            {
                if (first % 2 == 1) return;
                for (int c = 1; c <= columns; c++)
                    if (IsPlain((Excel.Range)body.Cells[first, c])) plain.Add((Excel.Range)body.Cells[first, c]);
                return;
            }
            int middle = (first + last) / 2;
            Collect(body, first, middle, plain);
            Collect(body, middle + 1, last, plain);
        }

        private static bool IsPlain(Excel.Range cells) =>
            cells.Interior.ColorIndex is int index && index == (int)Excel.Constants.xlNone;

        internal static string Letters(int column)
        {
            string letters = "";
            for (; column > 0; column = (column - 1) / 26) letters = (char)('A' + (column - 1) % 26) + letters;
            return letters;
        }
    }
}
