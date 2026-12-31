using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Turns dates that arrived as text into dates and shows every date in a column the same way, after asking.</summary>
    internal static class DateFix
    {
        public static string Apply(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message != null) return message;
            message = Formatter.Prepare(range, table, out var job);
            if (message != null) return message;

            var cleaner = new DateCleaner(DateTime.Today.Year);
            string format = Format(app);
            double shift = ((Excel.Workbook)range.Worksheet.Parent).Date1904 ? 1462 : 0;
            object[,] values = Formatter.AsArray(range.Value[Type.Missing]); // dates come as DateTime
            object[,] formulas = Formatter.AsArray(range.Formula);
            var changes = new List<TextFix.Change>();
            var lines = new List<string>();
            var skipped = new List<string>();
            for (int c = 1; c <= values.GetLength(1); c++)
            {
                string name = "\"" + (job.Header > 0 ? values[job.Header, c] as string : null) + "\"";
                if (name == "\"\"") name = Stripes.Letters(range.Column + c - 1) + " sütunu";
                var rows = Enumerable.Range(job.Header + 1, values.GetLength(0) - job.Header).ToList();
                var texts = rows.Where(r => values[r, c] is string s && s == formulas[r, c] as string && TextCleaner.Trim(s) != "").ToList();
                var dates = rows.Where(r => values[r, c] is DateTime).ToList();
                if (texts.Count + dates.Count == 0 || !cleaner.IsDates(texts.Select(r => (string)values[r, c]))) continue;

                var order = DateCleaner.OrderOf(texts.Select(r => (string)values[r, c]));
                if (order == DateOrder.Unknown)
                {
                    string sample = (string)values[texts.First(r => cleaner.Read((string)values[r, c]) != cleaner.Read((string)values[r, c], true)), c];
                    var answer = AddIn.Tell($"{name}: \"{sample}\" tarihinde önce gün mü yazılmış?\n\n" +
                        $"Evet: {cleaner.Read(sample):d MMMM yyyy}\nHayır: {cleaner.Read(sample, true):d MMMM yyyy}", MessageBoxButtons.YesNoCancel);
                    if (answer == DialogResult.Cancel) return null;
                    order = answer == DialogResult.Yes ? DateOrder.DayFirst : DateOrder.MonthFirst;
                }
                // Excel has read the dates it could as day first, so with real dates in between those may be swapped.
                if (order == DateOrder.Mixed || order == DateOrder.MonthFirst && dates.Count > 0)
                {
                    skipped.Add($"• {name}: gün ve ayın sırası karışık, dokunulmadı. Elle kontrol edin.");
                    continue;
                }
                var read = texts.ToDictionary(r => r, r => cleaner.Read((string)values[r, c], order == DateOrder.MonthFirst));
                if (read.Values.Any(d => d == null)) continue;

                int before = changes.Count;
                foreach (int r in texts)
                    changes.Add(new TextFix.Change { Cell = (Excel.Range)range.Cells[r, c], Old = (string)values[r, c], New = read[r].Value.ToOADate() - shift, Format = format });
                int turned = changes.Count - before;
                foreach (int r in dates)
                {
                    var cell = (Excel.Range)range.Cells[r, c];
                    if (((DateTime)values[r, c]).TimeOfDay == TimeSpan.Zero && cell.NumberFormatLocal as string != format)
                        changes.Add(new TextFix.Change { Cell = cell, Format = format });
                }
                int shown = changes.Count - before - turned;
                if (turned > 0) lines.Add($"• {name}: {turned} metin tarihe çevrilecek. Örnek: \"{values[texts[0], c]}\" yerine {read[texts[0]]:dd.MM.yyyy}");
                if (shown > 0) lines.Add($"• {name}: {shown} tarihin görünümü gg.aa.yyyy olacak.");
            }
            string left = skipped.Count == 0 ? "" : "\n\n" + string.Join("\n", skipped);
            if (changes.Count == 0) return "Düzeltilecek tarih yok." + left;
            if (AddIn.Tell(string.Join("\n", lines) + left + "\n\nDevam edilsin mi?", MessageBoxButtons.YesNo) != DialogResult.Yes) return null;
            return TextFix.Make(app, "Tarihleri Düzelt", changes);
        }

        /// <summary>"dd.mm.yyyy" in the letters of this Excel: "gg.aa.yyyy" in Turkish.</summary>
        private static string Format(Excel.Application app)
        {
            string Letter(Excel.XlApplicationInternational code, int times) => string.Concat(Enumerable.Repeat((string)app.International[code], times));
            return Letter(Excel.XlApplicationInternational.xlDayCode, 2) + "." +
                   Letter(Excel.XlApplicationInternational.xlMonthCode, 2) + "." +
                   Letter(Excel.XlApplicationInternational.xlYearCode, 4);
        }
    }
}
