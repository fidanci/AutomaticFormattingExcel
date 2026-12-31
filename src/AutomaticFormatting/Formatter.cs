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
        private const int ArrowIndent = 2;
        private const double LineSpace = 1.12; // Excel's lines are a little higher than the font's own
        private const double Slack = 1.04; // measured texts can be a little wider than Excel's
        internal const double MaxWidth = 50, WidthPadding = 2, ArrowWidth = 4, BodyHeight = 18;
        internal const string Protected = "Sayfa korumalı. Önce korumayı kaldırın.";
        private const int BorderRgb = 0xD9D9D9;

        /// <summary>Formats the selected cells, or the table around the active cell. Returns a message when it cannot.</summary>
        public static string FormatSelection(Excel.Application app)
        {
            string message = Selected(app, out var range, out var table);
            if (message != null) return message;
            message = Prepare(range, table, out var job);
            return message ?? Format(app, "Tabloyu Biçimle", job);
        }

        /// <summary>Finds the selected cells, or the table around the active cell. Returns a message when there is none.</summary>
        internal static string Selected(Excel.Application app, out Excel.Range range, out Excel.ListObject table)
        {
            range = null;
            table = null;
            if (!(app.Selection is Excel.Range selection)) return "Önce tablodan bir hücre seçin.";
            if (selection.Areas.Count > 1) return "Tek bir alan seçin.";
            if (selection.Worksheet.ProtectContents) return Protected; // CurrentRegion fails there
            var cell = app.ActiveCell;
            table = cell.ListObject;
            if (table != null) range = table.Range;
            else if (selection.Address == cell.MergeArea.Address) range = cell.CurrentRegion;
            else range = app.Intersect(selection, selection.Worksheet.UsedRange);
            return range == null || app.WorksheetFunction.CountA(range) == 0 ? "Burada veri yok." : null;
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
            if (Prepare(range, table, out var job) != null) return false;
            if (table == null && (job.Header == 0 || !WantsFormat(range, job.Header, changed))) return false;
            job.Auto = true;
            return Format(app, "Tabloyu Biçimle", job) == null;
        }

        /// <summary>A table that can be formatted.</summary>
        internal sealed class Job
        {
            public Excel.Range Range;
            public Excel.ListObject Table;
            public TableLayout Layout;
            public int Header;
            public bool Auto;
        }

        /// <summary>Works out the layout, or returns a message when the table cannot be formatted now.</summary>
        internal static string Prepare(Excel.Range range, Excel.ListObject table, out Job job)
        {
            job = null;
            var sheet = range.Worksheet;
            if (sheet.ProtectContents) return Protected;
            // Copying a filtered range skips its hidden rows, so the old look could not be saved for undo.
            if (sheet.FilterMode || table?.AutoFilter != null && table.AutoFilter.FilterMode)
                return "Filtre açık. Önce filtreyi temizleyin.";
            var layout = TableLayout.Read(Values(range.Resize[Math.Min(range.Rows.Count, SampleRows)]));
            job = new Job { Range = range, Table = table, Layout = layout,
                Header = table == null ? layout.HeaderRow : table.ShowHeaders ? 1 : 0 };
            return null;
        }

        /// <summary>Formats the tables as one step that can be undone. Returns a message when Excel refuses.</summary>
        internal static string Format(Excel.Application app, string name, params Job[] jobs)
        {
            return Quietly(app, () =>
            {
                UndoHistory.TakeOver(app);
                UndoHistory.DropScratch();
                Snapshot.Begin();
                var looks = new List<Snapshot>();
                bool Restore()
                {
                    for (int i = looks.Count - 1; i >= 0; i--) looks[i].Restore();
                    return true;
                }
                try
                {
                    foreach (var job in jobs)
                    {
                        var look = new Snapshot(job.Range); // before any change: if this fails, the table is not touched
                        looks.Add(look);
                        Apply(app, job, look);
                    }
                }
                catch
                {
                    Restore();
                    UndoHistory.Commit(app);
                    throw;
                }
                UndoHistory.Commit(app, new UndoStep { Name = name, UsesScratch = true, Undo = Restore });
                return null;
            });
        }

        private static bool WantsFormat(Excel.Range range, int header, Excel.Range changed)
        {
            var head = (Excel.Range)range.Rows[header];
            bool ours = head.Interior.Color is double fill && head.Font.Bold is true &&
                        Settings.IsHeaderColor(Bgr((int)fill));
            bool plain = IsNone(head.Interior.ColorIndex) && IsNone(head.Borders.LineStyle);
            return ours ? !IsBordered(changed) : plain;
        }

        private static bool IsNone(object value) => value is int i && i == (int)Excel.Constants.xlNone;

        /// <summary>Whether the last row holds the totals.</summary>
        internal static bool HasTotal(Excel.Range range, int header)
        {
            int rows = range.Rows.Count;
            var last = (Excel.Range)range.Rows[rows];
            return rows > header + 1 && (TableLayout.IsTotalRow(Values(last)) || HasSubtotal(last));
        }

        /// <summary>A row with SUBTOTAL formulas, which Excel leaves out of filtering and sorting.</summary>
        private static bool HasSubtotal(Excel.Range row)
        {
            foreach (object formula in AsArray(row.Formula))
                if (formula is string text && text.StartsWith("=SUBTOTAL(", StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        internal static void DrawGrid(Excel.Range cells)
        {
            cells.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            cells.Borders.Weight = Excel.XlBorderWeight.xlThin;
            cells.Borders.Color = Bgr(BorderRgb);
        }

        internal static void StyleTotal(Excel.Range row)
        {
            row.Font.Bold = true;
            var line = row.Borders[Excel.XlBordersIndex.xlEdgeTop];
            line.LineStyle = Excel.XlLineStyle.xlContinuous;
            line.Weight = Excel.XlBorderWeight.xlMedium;
            line.Color = Bgr(Settings.Color);
        }

        internal static bool IsBordered(Excel.Range cells) =>
            cells.Borders[Excel.XlBordersIndex.xlEdgeBottom].LineStyle is int bottom && bottom == (int)Excel.XlLineStyle.xlContinuous &&
            cells.Borders[Excel.XlBordersIndex.xlEdgeRight].LineStyle is int right && right == (int)Excel.XlLineStyle.xlContinuous;

        /// <summary>Notes in undo what the old look needs to come back; null when nobody will ask for it.</summary>
        internal static void Apply(Excel.Application app, Job job, Snapshot undo)
        {
            var range = job.Range;
            var table = job.Table;
            int header = job.Header;
            var sheet = range.Worksheet;
            int rows = range.Rows.Count, columns = range.Columns.Count;
            int first = Math.Max(header, 1); // titles above the header stay as they are
            var grid = sheet.Range[range.Cells[first, 1], range.Cells[rows, columns]];
            var body = sheet.Range[range.Cells[header + 1, 1], range.Cells[rows, columns]];
            var head = header > 0 ? (Excel.Range)range.Rows[header] : null;

            grid.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            if (table == null) // an Excel table keeps its own style
            {
                DrawGrid(grid);
                if (head != null)
                {
                    head.Interior.Color = Bgr(Settings.Color);
                    head.Font.Color = Bgr(Settings.TextColor);
                    head.Font.Bold = true;
                }
                Stripes.Apply(app, body, Settings.Stripes);
                var last = (Excel.Range)range.Rows[rows];
                bool total = HasTotal(range, header);
                // A sheet has one filter at most. Excel stretches it over a total row, and sorting would mix that in,
                // unless the row is made of SUBTOTAL formulas.
                if (Settings.Filter && !job.Auto && (!total || HasSubtotal(last)) && head != null && rows > header && !sheet.AutoFilterMode)
                {
                    sheet.Range[head, range.Rows[rows]].AutoFilter(1);
                    if (undo != null) undo.FilteredSheet = sheet;
                }
                if (total) StyleTotal(last);
            }

            bool arrows = head != null && (table != null ? table.ShowAutoFilter : sheet.AutoFilterMode);
            for (int c = 1; c <= columns; c++)
            {
                var column = (Excel.Range)grid.Columns[c];
                column.HorizontalAlignment = Alignment(job.Layout.Columns[c - 1]);
                if (head != null && job.Layout.Columns[c - 1] == ColumnKind.Number) // the arrow sits at the right edge
                    ((Excel.Range)head.Cells[1, c]).IndentLevel = arrows ? ArrowIndent : 0;
                if (!(column.EntireColumn.Hidden is true))
                    SizeColumn(app, column, (Excel.Range)body.Columns[c], arrows);
            }

            body.EntireRow.AutoFit();
            foreach (var run in RowRun.Read(body))
                if (run.Height < BodyHeight) run.Of(body).RowHeight = BodyHeight;
            FitWrapped(body);
            undo?.HideRows(); // setting a height shows a hidden row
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

        private static void SizeColumn(Excel.Application app, Excel.Range column, Excel.Range body, bool arrows)
        {
            double before = (double)column.ColumnWidth;
            column.Columns.AutoFit();
            double wanted = Math.Max(MinWidth, (double)column.ColumnWidth + WidthPadding);
            if (arrows) // the filter arrow must not cover the heading
            {
                ((Excel.Range)column.Cells[1, 1]).Columns.AutoFit();
                wanted = Math.Max(wanted, (double)column.ColumnWidth + ArrowWidth);
            }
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
            if (undo != null) undo.FrozenWindow = window;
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
        internal static object[,] Values(Excel.Range range)
        {
            return AsArray(range.Value2);
        }

        internal static object[,] AsArray(object content)
        {
            if (content is object[,] values) return values;
            var single = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
            single[1, 1] = content;
            return single;
        }

        /// <summary>Excel stores colors as BGR.</summary>
        internal static int Bgr(int rgb) => (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF;
    }
}
