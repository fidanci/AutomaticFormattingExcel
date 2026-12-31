using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>
    /// Widens the columns that a pasted block does not fit in. Only Excel's own commands are used, on the
    /// selection: they add to Excel's undo list, so the paste itself can still be undone. They cannot set an exact
    /// width; for very long texts the column is fitted to a shorter text and the long ones are wrapped.
    /// </summary>
    internal static class PasteSizer
    {
        private const long CellLimit = 500000;
        private const int Samples = 8;
        private const double Border = 3.75, Shortest = 25, Longest = 100; // Border in points, the others in characters

        public static void Resize(Excel.Application app, Excel.Range pasted)
        {
            var sheet = pasted.Worksheet;
            if (pasted.Areas.Count > 1 || sheet.ProtectContents || !(app.ActiveSheet is Excel.Worksheet active) ||
                active.Cells.Address[External: true] != sheet.Cells.Address[External: true]) return;
            var block = app.Intersect(pasted, sheet.UsedRange);
            if (block == null || (long)block.CountLarge > CellLimit || !(block.MergeCells is false)) return;

            var values = Formatter.Values(block);
            Excel.Range fit = null, wrap = null;
            using (var ruler = new TextRuler())
                for (int c = 1; c <= values.GetLength(1); c++)
                {
                    var column = (Excel.Range)block.Columns[c];
                    if (column.EntireColumn.Hidden is true || !(column.WrapText is false)) continue;
                    if (Look(column, values, c, ruler, out var target, out var tooLong))
                    {
                        if (target != null) fit = Join(app, fit, target);
                        if (tooLong != null) wrap = Join(app, wrap, tooLong);
                    }
                }
            if (fit == null && wrap == null) return;

            Formatter.Quietly(app, () =>
            {
                var selection = app.Selection as Excel.Range;
                var cell = app.ActiveCell;
                var window = app.ActiveWindow;
                int top = window.ScrollRow, left = window.ScrollColumn;
                if (fit != null)
                {
                    fit.Select();
                    app.CommandBars.ExecuteMso("ColumnWidthAutoFit");
                }
                if (wrap != null && app.CutCopyMode == 0) // wrapping would end the copy, which may be pasted again
                {
                    wrap.Select();
                    app.CommandBars.ExecuteMso("WrapText");
                    app.CommandBars.ExecuteMso("RowHeightAutoFit");
                }
                if (selection != null)
                {
                    selection.Select();
                    cell.Activate();
                }
                if (window.ScrollRow != top) window.ScrollRow = top;
                if (window.ScrollColumn != left) window.ScrollColumn = left;
                return null;
            });
            UndoHistory.SizedByExcel(app);
        }

        /// <summary>Which cells the column must be fitted to, and which are too long for that.</summary>
        private static bool Look(Excel.Range column, object[,] values, int c, TextRuler ruler, out Excel.Range target, out Excel.Range tooLong)
        {
            target = tooLong = null;
            var look = column.Font;
            if (!(look.Name is string name) || !(look.Size is double size)) { target = column; return true; } // mixed fonts: leave it to Excel
            double width = (double)column.Width, digit = (width - Border) / (double)column.ColumnWidth;
            using (var font = new Font(name, (float)size, look.Bold is false ? FontStyle.Regular : FontStyle.Bold))
            {
                double Wide(string text) => ruler.Size(text, font, 0).Width;
                var texts = Enumerable.Range(1, values.GetLength(0)).Where(r => values[r, c] is string)
                    .GroupBy(r => ((string)values[r, c]).Length).OrderByDescending(g => g.Key).SelectMany(g => g.Take(Samples)).ToList();
                double widest = texts.Take(Samples).Select(r => Wide((string)values[r, c])).DefaultIfEmpty(0).Max();
                if (widest <= digit * Formatter.MaxWidth)
                {
                    if (widest + Border > width || NumberHidden(column, values, c)) target = column;
                    return target != null;
                }
                // The longest text that still fits, so that the column gets a usual width.
                var fitting = texts.FirstOrDefault(r => Wide((string)values[r, c]) <= digit * Formatter.MaxWidth);
                double have = (double)column.ColumnWidth, best = fitting == 0 ? 0 : Wide((string)values[fitting, c]) / digit;
                if (best < Shortest)
                {
                    int shortest = texts.LastOrDefault(r => Wide((string)values[r, c]) > digit * Formatter.MaxWidth);
                    double wide = Wide((string)values[shortest, c]) / digit;
                    if (wide <= Longest) { fitting = shortest; best = wide; }
                }
                if (best > have) target = (Excel.Range)column.Cells[fitting, 1];
                if (Math.Max(best, have) < Shortest) return target != null; // too narrow to wrap a long text in
                tooLong = column;
                return true;
            }
        }

        /// <summary>Numbers and dates that do not fit are shown as ####. The largest ones are the widest.</summary>
        private static bool NumberHidden(Excel.Range column, object[,] values, int c)
        {
            var rows = Enumerable.Range(1, values.GetLength(0)).Where(r => values[r, c] is double).ToList();
            if (rows.Count == 0) return false;
            return rows.OrderByDescending(r => Math.Abs((double)values[r, c])).Take(3).Concat(rows.OrderBy(r => (double)values[r, c]).Take(1))
                .Any(r => ((string)((Excel.Range)column.Cells[r, 1]).Text).StartsWith("#"));
        }

        private static Excel.Range Join(Excel.Application app, Excel.Range all, Excel.Range more) => all == null ? more : app.Union(all, more);
    }
}
