using System.Collections.Generic;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Formats every table in the workbook as one step.</summary>
    internal static class AllSheets
    {
        private const long CellLimit = 2000000;

        public static string Format(Excel.Application app)
        {
            var book = app.ActiveWorkbook;
            if (book == null) return "Açık dosya yok.";
            var jobs = new List<Formatter.Job>();
            var skipped = new List<string>();
            int sheets = 0;
            foreach (Excel.Worksheet sheet in book.Worksheets)
            {
                if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible) continue;
                int before = jobs.Count;
                string problem = Find(sheet, jobs);
                if (problem != null) skipped.Add(sheet.Name + ": " + problem);
                if (jobs.Count > before) sheets++;
            }
            string left = skipped.Count == 0 ? "" : "\n\nAtlanacak sayfalar:\n" + string.Join("\n", skipped);
            if (jobs.Count == 0) return "Biçimlendirilecek tablo yok." + left;
            if (AddIn.Tell($"{sheets} sayfada {jobs.Count} tablo biçimlenecek. Devam edilsin mi?" + left, MessageBoxButtons.YesNo) != DialogResult.Yes)
                return null;
            return Formatter.Format(app, "Tüm Sayfaları Biçimle", jobs.ToArray());
        }

        /// <summary>Finds the blocks of cells on a sheet that look like tables. Returns why the sheet is left out.</summary>
        internal static string Find(Excel.Worksheet sheet, List<Formatter.Job> jobs)
        {
            var used = sheet.UsedRange;
            if (used.CountLarge == 1) return null; // empty
            if (sheet.ProtectContents) return Formatter.Protected;
            if ((long)used.CountLarge > CellLimit) return "Çok büyük.";
            var found = new List<Formatter.Job>();
            var values = Formatter.Values(used);
            var seen = new bool[values.GetLength(0) + 1, values.GetLength(1) + 1];
            foreach (Excel.ListObject table in sheet.ListObjects)
            {
                string problem = Add(table.Range, table, found);
                if (problem != null) return problem;
                Mark(seen, used, table.Range);
            }
            for (int r = 1; r < seen.GetLength(0); r++)
                for (int c = 1; c < seen.GetLength(1); c++)
                {
                    if (seen[r, c] || values[r, c] == null) continue;
                    var region = ((Excel.Range)used.Cells[r, c]).CurrentRegion;
                    Mark(seen, used, region);
                    if (region.Rows.Count < 2 || region.Columns.Count < 2) continue; // a title or a plain list
                    string problem = Add(region, null, found);
                    if (problem != null) return problem;
                }
            jobs.AddRange(found);
            return null;
        }

        private static string Add(Excel.Range range, Excel.ListObject table, List<Formatter.Job> found)
        {
            string problem = Formatter.Prepare(range, table, out var job);
            if (problem == null) found.Add(job);
            return problem;
        }

        private static void Mark(bool[,] seen, Excel.Range used, Excel.Range range)
        {
            int top = range.Row - used.Row + 1, left = range.Column - used.Column + 1;
            int bottom = top + range.Rows.Count, right = left + range.Columns.Count;
            for (int r = System.Math.Max(top, 1); r < System.Math.Min(bottom, seen.GetLength(0)); r++)
                for (int c = System.Math.Max(left, 1); c < System.Math.Min(right, seen.GetLength(1)); c++)
                    seen[r, c] = true;
        }
    }
}
