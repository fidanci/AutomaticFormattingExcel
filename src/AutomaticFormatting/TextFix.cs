using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Turns numbers that arrived as text into numbers and removes spaces around texts, after asking.</summary>
    internal static class TextFix
    {
        internal sealed class Change
        {
            public Excel.Range Cell;
            public string Old;
            public object New; // null when only the look of a date changes
            public string Format; // for dates, in the letters of this Excel
            public object NumberFormat, Alignment, Prefix;
        }

        public static string Apply(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message != null) return message;
            message = Formatter.Prepare(range, table, out var job);
            if (message != null) return message;

            var cleaner = new TextCleaner((string)app.International[Excel.XlApplicationInternational.xlDecimalSeparator],
                (string)app.International[Excel.XlApplicationInternational.xlThousandsSeparator]);
            var changes = new List<Change>();
            var lines = new List<string>();
            var values = Formatter.Values(range);
            var formulas = Formatter.AsArray(range.Formula);
            int rows = values.GetLength(0), trimmed = 0;
            for (int c = 1; c <= values.GetLength(1); c++)
            {
                string heading = job.Header > 0 ? values[job.Header, c] as string : null;
                // A text whose formula is the text itself was typed; anything else is calculated.
                var typed = Enumerable.Range(job.Header + 1, rows - job.Header)
                    .Where(r => !(values[r, c] is string s) || s == formulas[r, c] as string).ToList();
                bool numbers = cleaner.IsNumbers(heading, typed.Select(r => values[r, c]));
                int before = changes.Count;
                foreach (int r in typed)
                {
                    if (!(values[r, c] is string old)) continue;
                    string trim = TextCleaner.Trim(old);
                    object fresh = numbers && trim != "" ? (object)cleaner.Number(old) : trim;
                    if (!(fresh is string) || trim != old)
                        changes.Add(new Change { Cell = (Excel.Range)range.Cells[r, c], Old = old, New = fresh });
                }
                if (!numbers) { trimmed += changes.Count - before; continue; }
                var sample = changes[before];
                lines.Add($"• {heading ?? Stripes.Letters(range.Column + c - 1) + " sütunu"}: {changes.Count - before} hücre sayıya çevrilecek. Örnek: \"{sample.Old}\" yerine {sample.New}");
            }
            if (trimmed > 0) lines.Add($"• {trimmed} hücrede baştaki ve sondaki boşluklar silinecek.");
            if (changes.Count == 0) return "Düzeltilecek bir şey yok.";
            if (AddIn.Tell(string.Join("\n", lines) + "\n\nDevam edilsin mi?", MessageBoxButtons.YesNo) != DialogResult.Yes) return null;

            return Make(app, "Metinleri Düzelt", changes);
        }

        /// <summary>Makes the changes as one step that can be undone.</summary>
        internal static string Make(Excel.Application app, string name, List<Change> changes)
        {
            var done = new List<Change>();
            var widths = new List<(Excel.Range Cell, double Width)>();
            return UndoHistory.Do(app, name,
                () =>
                {
                    foreach (var change in changes) Make(change, done);
                    foreach (var column in changes.Where(c => !(c.New is string)).GroupBy(c => c.Cell.Column)) Widen(column, widths);
                },
                () =>
                {
                    foreach (var change in done) TakeBack(change);
                    foreach (var (cell, width) in widths) cell.ColumnWidth = width;
                });
        }

        /// <summary>Numbers and dates need the whole width where a text could run over its neighbour. Otherwise they show as ####.</summary>
        private static void Widen(IEnumerable<Change> column, List<(Excel.Range Cell, double Width)> widths)
        {
            var cell = column.OrderByDescending(c => Convert.ToString(c.New).Length).First().Cell; // dates are all equally wide
            if (cell.EntireColumn.Hidden is true || !((string)cell.Text).StartsWith("#")) return;
            widths.Add((cell, (double)cell.ColumnWidth));
            cell.Columns.AutoFit();
            cell.ColumnWidth = (double)cell.ColumnWidth + Formatter.WidthPadding;
        }

        private static void Make(Change change, List<Change> done)
        {
            var cell = change.Cell;
            // A text with several fonts would lose them.
            if (change.New is string && (cell.Font.Color is DBNull || cell.Font.Bold is DBNull || cell.Font.Name is DBNull)) return;
            change.NumberFormat = cell.NumberFormat;
            change.Alignment = cell.HorizontalAlignment;
            change.Prefix = cell.PrefixCharacter;
            done.Add(change);
            if (change.New is string text)
            {
                Write(change, text);
                return;
            }
            if (change.Format != null)
            {
                cell.NumberFormatLocal = change.Format;
                if (change.New == null) return;
            }
            else if (cell.NumberFormat as string == "@")
                cell.NumberFormat = cell.Application.International[Excel.XlApplicationInternational.xlGeneralFormatName]; // "Genel" in Turkish
            cell.Value2 = change.New;
            if (cell.HorizontalAlignment is int side && side == (int)Excel.XlHAlign.xlHAlignLeft)
                cell.HorizontalAlignment = Excel.XlHAlign.xlHAlignRight;
        }

        private static void TakeBack(Change change)
        {
            if (change.New == null)
            {
                change.Cell.NumberFormat = change.NumberFormat;
                return;
            }
            if (!Equals(change.Cell.Value2 ?? "", change.New)) return; // changed since
            change.Cell.HorizontalAlignment = change.Alignment;
            Write(change, change.Old);
        }

        /// <summary>Writes a text that must stay text, also when it looks like a number, a date or a formula.</summary>
        private static void Write(Change change, string text)
        {
            var cell = change.Cell;
            cell.NumberFormat = change.NumberFormat;
            if (text == "") { cell.Value2 = null; return; }
            bool mark = change.Prefix as string == "'" || "=+-@".IndexOf(text[0]) >= 0 && change.NumberFormat as string != "@";
            cell.Value2 = mark ? "'" + text : text;
            if (Equals(cell.Value2, text)) return;
            cell.NumberFormat = change.NumberFormat;
            cell.Value2 = "'" + text;
        }
    }
}
