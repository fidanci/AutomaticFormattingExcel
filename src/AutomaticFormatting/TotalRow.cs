using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Adds a row with the sums under a table. The sums follow the filter.</summary>
    internal static class TotalRow
    {
        /// <summary>Headings of numbers that make no sense as a sum.</summary>
        private static readonly Regex NoSum = new Regex(@"birim|oran|yüzde|%|\b(yıl|ay|kur|sıra|iskonto|yaş)\b",
            RegexOptions.CultureInvariant);
        private static readonly CultureInfo Turkish = CultureInfo.GetCultureInfo("tr-TR");

        public static string Add(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message != null) return message;
            message = Formatter.Prepare(range, table, out var job);
            if (message != null) return message;
            if (table != null && table.ShowTotals || Formatter.HasTotal(range, job.Header)) return "Bu tablonun toplam satırı zaten var.";
            int rows = range.Rows.Count, columns = range.Columns.Count;
            if (rows <= job.Header) return "Burada veri yok.";

            var sums = new List<int>();
            for (int c = 1; c <= columns; c++)
                if (job.Layout.Columns[c - 1] == ColumnKind.Number && CanSum(Heading(range, job.Header, c)) &&
                    !HoldsDates((Excel.Range)range.Cells[job.Header + 1, c])) sums.Add(c);
            if (sums.Count == 0) return "Toplanacak sayı sütunu yok.";

            if (table != null)
                message = UndoHistory.Do(app, "Toplam Satırı Ekle", () => Show(table, sums), () => table.ShowTotals = false);
            else
            {
                if (range.Row + rows > range.Worksheet.Rows.Count) return "Tablonun altında yer yok.";
                var row = ((Excel.Range)range.Rows[rows]).Offset[1];
                if (app.WorksheetFunction.CountA(row) > 0 || !(row.MergeCells is false))
                    return "Seçili alanın altındaki satır dolu. Tablodan tek bir hücre seçip yeniden deneyin.";
                Snapshot look = null;
                double height = (double)row.RowHeight; // for an unused row, Excel reports the height of the row above when both are read together
                message = UndoHistory.Do(app, "Toplam Satırı Ekle", () =>
                {
                    look = new Snapshot(row.Offset[-1].Resize[2]); // the line between the rows belongs to both
                    Write(range, row, job.Header + 1, sums);
                }, () =>
                {
                    if (look == null) return;
                    row.ClearContents();
                    look.Restore();
                    row.RowHeight = height;
                }, true);
            }
            return message ?? "Toplanan sütunlar: " + string.Join(", ", sums.Select(c =>
                Heading(range, job.Header, c) ?? Stripes.Letters(range.Column + c - 1) + " sütunu")) + ".";
        }

        internal static bool CanSum(string heading)
        {
            string name = heading?.ToLower(Turkish) ?? "";
            return !NoSum.IsMatch(name) && (name.Contains("tutar") || !TextCleaner.IsCode(name));
        }

        private static string Heading(Excel.Range range, int header, int column) =>
            header > 0 && ((Excel.Range)range.Cells[header, column]).Value2 is string text ? text.Trim() : null;

        private static bool HoldsDates(Excel.Range first) => first.Value[Type.Missing] is DateTime;

        private static void Show(Excel.ListObject table, List<int> sums)
        {
            table.ShowTotals = true;
            for (int c = 1; c <= table.ListColumns.Count; c++)
                table.ListColumns[c].TotalsCalculation = sums.Contains(c)
                    ? Excel.XlTotalsCalculation.xlTotalsCalculationSum : Excel.XlTotalsCalculation.xlTotalsCalculationNone;
            Label(table.TotalsRowRange, sums);
            Widen(table.TotalsRowRange, sums);
        }

        private static void Write(Excel.Range range, Excel.Range row, int first, List<int> sums)
        {
            int rows = range.Rows.Count;
            var above = (Excel.Range)range.Rows[rows];
            foreach (int c in sums)
            {
                var cell = (Excel.Range)row.Cells[1, c];
                cell.NumberFormatLocal = ((Excel.Range)above.Cells[1, c]).NumberFormatLocal;
                string from = ((Excel.Range)range.Cells[first, c]).Address[false, false], to = ((Excel.Range)range.Cells[rows, c]).Address[false, false];
                cell.Formula = $"=SUBTOTAL(109,{from}:{to})"; // 109: rows that a filter hides do not count
                cell.HorizontalAlignment = ((Excel.Range)above.Cells[1, c]).HorizontalAlignment;
            }
            Label(row, sums);
            row.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            if (Formatter.IsBordered(above)) Formatter.DrawGrid(row);
            Formatter.StyleTotal(row);
            if ((double)row.RowHeight < Formatter.BodyHeight && Formatter.IsBordered(above)) row.RowHeight = Formatter.BodyHeight;
            Widen(row, sums);
        }

        private static void Label(Excel.Range row, List<int> sums)
        {
            int column = Enumerable.Range(1, row.Columns.Count).FirstOrDefault(c => !sums.Contains(c));
            if (column > 0) ((Excel.Range)row.Cells[1, column]).Value2 = "Toplam";
        }

        /// <summary>A sum can be wider than the numbers above it.</summary>
        private static void Widen(Excel.Range row, List<int> sums)
        {
            foreach (int c in sums)
            {
                var cell = (Excel.Range)row.Cells[1, c];
                if (cell.EntireColumn.Hidden is true) continue;
                double before = (double)cell.ColumnWidth;
                cell.Columns.AutoFit();
                double fit = (double)cell.ColumnWidth;
                cell.ColumnWidth = fit <= before ? before : fit + Formatter.WidthPadding;
            }
        }
    }
}
