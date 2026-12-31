using System;
using System.Collections.Generic;
using System.Globalization;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>
    /// Colors the values that occur more than once in the column of the active cell, and takes the color off
    /// again. A rule of Excel does the coloring, so it follows later changes and leaves the cells' own look alone.
    /// </summary>
    internal static class Duplicates
    {
        private const int FillRgb = 0xFFD9B3, TextRgb = 0x8A3B00;

        public static string Toggle(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message != null) return message;
            message = Formatter.Prepare(range, table, out var job);
            if (message != null) return message;

            int column = app.ActiveCell.Column - range.Column + 1;
            int last = range.Rows.Count - (Formatter.HasTotal(range, job.Header) ? 1 : 0);
            if (last <= job.Header) return "Burada veri yok.";
            var cells = range.Worksheet.Range[range.Cells[job.Header + 1, column], range.Cells[last, column]];
            if (Rule(cells) != null)
                return UndoHistory.Do(app, "Tekrar Rengini Kaldır", () => Remove(cells), () => { if (Rule(cells) == null) Add(cells); });

            int count = Count(Formatter.Values(cells));
            string name = job.Header > 0 ? "\"" + ((Excel.Range)range.Cells[job.Header, column]).Text + "\" sütununda" : "Bu sütunda";
            if (count == 0) return name + " tekrar eden değer yok.";
            message = UndoHistory.Do(app, "Tekrarları Göster", () => Add(cells), () => Remove(cells));
            return message ?? $"{name} {count} hücre tekrar ediyor ve renklendirildi.\n\nRengi kaldırmak için düğmeye yeniden basın.";
        }

        /// <summary>How many cells hold a value that another one holds too. Like Excel, ignores upper and lower case.</summary>
        internal static int Count(object[,] values)
        {
            var seen = new Dictionary<string, int>(StringComparer.CurrentCultureIgnoreCase);
            foreach (object value in values)
            {
                string key = Convert.ToString(value, CultureInfo.InvariantCulture);
                if (key == "" || value is int) continue; // Value2 returns cell errors as int
                seen.TryGetValue(key, out int times);
                seen[key] = times + 1;
            }
            int count = 0;
            foreach (int times in seen.Values)
                if (times > 1) count += times;
            return count;
        }

        private static void Add(Excel.Range cells)
        {
            var rule = (Excel.UniqueValues)cells.FormatConditions.AddUniqueValues();
            rule.DupeUnique = Excel.XlDupeUnique.xlDuplicate;
            rule.Interior.Color = Formatter.Bgr(FillRgb);
            rule.Font.Color = Formatter.Bgr(TextRgb);
        }

        private static void Remove(Excel.Range cells)
        {
            for (var rule = Rule(cells); rule != null; rule = Rule(cells)) rule.Delete();
        }

        private static Excel.UniqueValues Rule(Excel.Range cells)
        {
            foreach (object condition in cells.FormatConditions)
                if (condition is Excel.UniqueValues rule && rule.Interior.Color is double fill && fill == Formatter.Bgr(FillRgb))
                    return rule;
            return null;
        }
    }
}
