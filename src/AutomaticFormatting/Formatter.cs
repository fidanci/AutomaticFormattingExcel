using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Finds the table around a cell and formats it. Never changes values or number formats.</summary>
    internal static class Formatter
    {
        private const int SampleRows = 200;
        private const int LastFreezableHeaderRow = 10;
        private const long AutoCellLimit = 200000;
        private const double MinWidth = 8, HeaderHeight = 24, MaxHeight = 409;
        private const double LineSpace = 1.12; // Excel's lines are a little higher than the font's own
        private const double Slack = 1.04; // measured texts can be a little wider than Excel's
        private const string Formatted = "";
        internal const double MaxWidth = 50, WidthPadding = 2, BodyHeight = 18;
        private const int BorderRgb = 0xD9D9D9;

        /// <summary>Formats the selected cells, or the table around the active cell. Returns a message when it cannot.</summary>
        public static string FormatSelection(Excel.Application app)
        {
            if (!(app.Selection is Excel.Range selection)) return "Önce tablodan bir hücre seçin.";
            if (selection.Areas.Count > 1) return "Tek bir alan seçin.";
            var cell = app.ActiveCell;
            var table = cell.ListObject;
            Excel.Range range;
            if (table != null) range = table.Range;
            else if (selection.Address == cell.MergeArea.Address) range = cell.CurrentRegion;
            else range = app.Intersect(selection, selection.Worksheet.UsedRange);
            if (range == null || app.WorksheetFunction.CountA(range) == 0) return "Burada biçimlendirilecek veri yok.";
            string message = Format(app, range, table, false);
            return message == Formatted ? null : message;
        }

        /// <summary>
        /// After a change by the user: formats the table around it when it has a header, and the changed
        /// cells are not formatted yet. Tables the user styled themselves are left alone. Returns whether it formatted.
        /// </summary>
        public static bool FormatChanged(Excel.Application app, Excel.Range changed)
        {
            if (changed.Areas.Count > 1) return false;
            var cell = (Excel.Range)changed.Cells[1, 1];
            var table = cell.ListObject;
            if (table != null && changed.CountLarge == 1) return false;
            var range = table != null ? table.Range : cell.CurrentRegion;
            if ((long)range.CountLarge > AutoCellLimit || app.WorksheetFunction.CountA(changed) == 0) return false;
            return Format(app, range, table, true, changed) == Formatted;
        }

        /// <summary>Returns Formatted, a message for the user, or null when there was nothing to do.</summary>
        private static string Format(Excel.Application app, Excel.Range range, Excel.ListObject table, bool auto,
            Excel.Range changed = null)
        {
            var sheet = range.Worksheet;
            if (sheet.ProtectContents) return "Sayfa korumalı. Önce korumayı kaldırın.";
            // Copying a filtered range skips its hidden rows, so the old look could not be saved for undo.
            if (sheet.FilterMode || table?.AutoFilter != null && table.AutoFilter.FilterMode)
                return "Filtre açık. Önce filtreyi temizleyin.";

            int rows = range.Rows.Count;
            var layout = TableLayout.Read(Values(range.Resize[Math.Min(rows, SampleRows)]));
            int header = table == null ? layout.HeaderRow : table.ShowHeaders ? 1 : 0;
            if (auto && table == null && (header == 0 || !WantsFormat(range, header, changed))) return null;

            return Quietly(app, () =>
            {
                UndoHistory.TakeOver(app);
                var look = new Snapshot(range); // before any change: if this fails, nothing is touched
                try
                {
                    Apply(app, range, table, layout, header, look);
                }
                catch
                {
                    look.Restore();
                    UndoHistory.Commit(app);
                    throw;
                }
                UndoHistory.Commit(app, new UndoStep
                {
                    Name = "Tabloyu Biçimle",
                    UsesScratch = true,
                    Undo = () => { look.Restore(); return true; }
                });
                return Formatted;
            });
        }

        private static bool WantsFormat(Excel.Range range, int header, Excel.Range changed)
        {
            var head = (Excel.Range)range.Rows[header];
            bool ours = head.Interior.Color is double fill && head.Font.Bold is true &&
                        Array.Exists(Settings.Colors, c => Bgr(c) == (int)fill);
            bool plain = IsNone(head.Interior.ColorIndex) && IsNone(head.Borders.LineStyle);
            return ours ? !IsBordered(changed) : plain;
        }

        private static bool IsNone(object value) => value is int i && i == (int)Excel.Constants.xlNone;

        internal static bool IsBordered(Excel.Range cells) =>
            cells.Borders[Excel.XlBordersIndex.xlEdgeBottom].LineStyle is int bottom && bottom == (int)Excel.XlLineStyle.xlContinuous &&
            cells.Borders[Excel.XlBordersIndex.xlEdgeRight].LineStyle is int right && right == (int)Excel.XlLineStyle.xlContinuous;

        private static void Apply(Excel.Application app, Excel.Range range, Excel.ListObject table, TableLayout layout,
            int header, Snapshot undo)
        {
            var sheet = range.Worksheet;
            int rows = range.Rows.Count, columns = range.Columns.Count;
            int first = Math.Max(header, 1); // titles above the header stay as they are
            var grid = sheet.Range[range.Cells[first, 1], range.Cells[rows, columns]];
            var body = sheet.Range[range.Cells[header + 1, 1], range.Cells[rows, columns]];
            var head = header > 0 ? (Excel.Range)range.Rows[header] : null;

            grid.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            if (table == null) // an Excel table keeps its own style
            {
                grid.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                grid.Borders.Weight = Excel.XlBorderWeight.xlThin;
                grid.Borders.Color = Bgr(BorderRgb);
                if (head != null)
                {
                    head.Interior.Color = Bgr(Settings.Color);
                    head.Font.Color = 0xFFFFFF;
                    head.Font.Bold = true;
                }
                var last = (Excel.Range)range.Rows[rows];
                if (rows > header + 1 && TableLayout.IsTotalRow(Values(last)))
                {
                    last.Font.Bold = true;
                    var line = last.Borders[Excel.XlBordersIndex.xlEdgeTop];
                    line.Weight = Excel.XlBorderWeight.xlMedium;
                    line.Color = Bgr(Settings.Color);
                }
            }

            for (int c = 1; c <= columns; c++)
            {
                var column = (Excel.Range)grid.Columns[c];
                column.HorizontalAlignment = Alignment(layout.Columns[c - 1]);
                if (!(column.EntireColumn.Hidden is true))
                    SizeColumn(app, column, (Excel.Range)body.Columns[c]);
            }

            body.EntireRow.AutoFit();
            foreach (var run in RowRun.Read(body))
                if (run.Height < BodyHeight) run.Of(body).RowHeight = BodyHeight;
            FitWrapped(body);
            undo.HideRows(); // setting a height shows a hidden row
            if (head != null && head.EntireRow.Hidden is false)
            {
                head.EntireRow.AutoFit();
                if (head.RowHeight is double height && height < HeaderHeight) head.RowHeight = HeaderHeight;
                if (Settings.FreezeHeader) Freeze(app, range, head, undo);
            }
        }

        /// <summary>
        /// Raises the rows that Excel left at the height of one line although a wrapped text in them needs more.
        /// AutoFit should have done that, but on some computers it does not. Taller rows are left to Excel,
        /// which knows best where its lines break.
        /// </summary>
        private static void FitWrapped(Excel.Range body)
        {
            var runs = RowRun.Read(body);
            var needed = new double[body.Rows.Count + 1]; // the height each row needs; 0 when it has enough
            using (var ruler = new TextRuler())
                foreach (Excel.Range column in body.Columns) MeasureWrapped(column, ruler, runs, needed);
            for (int r = 1; r < needed.Length; r++)
                if (needed[r] > 0) ((Excel.Range)body.Rows[r]).RowHeight = Math.Min(MaxHeight, needed[r] * LineSpace);
        }

        private static void MeasureWrapped(Excel.Range column, TextRuler ruler, List<RowRun> runs, double[] needed)
        {
            var look = column.Font;
            object wrap = column.WrapText, merged = column.MergeCells; // neither true nor false when mixed
            if (wrap is false || merged is true || column.EntireColumn.Hidden is true ||
                !(look.Name is string name) || !(look.Size is double size)) return;
            var values = Values(column);
            double width = ((double)column.Width - CellSizer.Margin) * Slack;
            using (var font = new Font(name, (float)size, look.Bold is true ? FontStyle.Bold : FontStyle.Regular))
            {
                double line = font.GetHeight(72);
                foreach (var run in runs)
                {
                    if (run.Height == 0 || run.Height >= 2 * line - 0.5) continue; // hidden, or room for two lines
                    for (int r = run.First; r <= run.Last; r++)
                    {
                        if (!(values[r, 1] is string text)) continue;
                        int count = ruler.Lines(text, font, width);
                        if (count < 2 || count * line <= needed[r]) continue;
                        if (!(wrap is true && merged is false))
                        {
                            var cell = (Excel.Range)column.Cells[r, 1];
                            if (!(cell.WrapText is true) || cell.MergeCells is true) continue;
                        }
                        needed[r] = count * line;
                    }
                }
            }
        }

        private static Excel.XlHAlign Alignment(ColumnKind kind)
        {
            switch (kind)
            {
                case ColumnKind.Number: return Excel.XlHAlign.xlHAlignRight;
                case ColumnKind.Logical: return Excel.XlHAlign.xlHAlignCenter;
                default: return Excel.XlHAlign.xlHAlignLeft;
            }
        }

        private static void SizeColumn(Excel.Application app, Excel.Range column, Excel.Range body)
        {
            double before = (double)column.ColumnWidth;
            column.Columns.AutoFit();
            double wanted = Math.Max(MinWidth, (double)column.ColumnWidth + WidthPadding);
            if (wanted > MaxWidth)
            {
                wanted = MaxWidth;
                body.WrapText = true;
            }
            // Cells above or below the table may need the width the column had.
            var count = app.WorksheetFunction;
            if (wanted < before && count.CountA(column.EntireColumn) > count.CountA(column)) wanted = before;
            column.ColumnWidth = wanted;
        }

        /// <summary>Keeps the header in view when the table is taller than the window.</summary>
        private static void Freeze(Excel.Application app, Excel.Range range, Excel.Range head, Snapshot undo)
        {
            var window = app.ActiveWindow;
            var sheet = range.Worksheet;
            if (window == null || head.Row > LastFreezableHeaderRow) return;
            if (!(app.ActiveSheet is Excel.Worksheet active) || active.Name != sheet.Name ||
                ((Excel.Workbook)active.Parent).FullName != ((Excel.Workbook)sheet.Parent).FullName) return;
            if (window.View != Excel.XlWindowView.xlNormalView || window.FreezePanes || window.Split) return;
            if (range.Rows.Count <= window.VisibleRange.Rows.Count) return;

            int scroll = window.ScrollRow;
            window.ScrollRow = 1;
            window.SplitColumn = 0;
            window.SplitRow = head.Row;
            window.FreezePanes = true;
            undo.FrozenWindow = window;
            if (scroll > head.Row) window.ScrollRow = scroll;
        }

        /// <summary>Runs with events, alerts and redrawing off, and reports what Excel refused.</summary>
        internal static string Quietly(Excel.Application app, Func<string> work)
        {
            bool events = app.EnableEvents, alerts = app.DisplayAlerts, screen = app.ScreenUpdating;
            try
            {
                app.EnableEvents = false;
                app.DisplayAlerts = false;
                app.ScreenUpdating = false;
                return work();
            }
            catch (COMException e)
            {
                return "Excel işlemi kabul etmedi: " + e.Message;
            }
            finally
            {
                app.ScreenUpdating = screen;
                app.DisplayAlerts = alerts;
                app.EnableEvents = events;
            }
        }

        /// <summary>Value2 as a 1-based array, also for a single cell.</summary>
        private static object[,] Values(Excel.Range range)
        {
            if (range.Value2 is object[,] values) return values;
            var single = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
            single[1, 1] = range.Value2;
            return single;
        }

        /// <summary>Excel stores colors as BGR.</summary>
        private static int Bgr(int rgb) => (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF;
    }
}
