using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>
    /// The look of a range before it was formatted. Changes made by an add-in clear Excel's own undo
    /// history, so the add-in brings the old look back itself. Cell formats are kept in a hidden
    /// scratch workbook, which preserves theme colors and mixed borders exactly.
    /// </summary>
    internal sealed class Snapshot
    {
        private static Excel.Workbook _scratch;

        private readonly Excel.Range _range;
        private readonly string _address;
        private readonly double[] _widths;
        private readonly List<RowRun> _heights;

        /// <summary>Set when formatting froze the panes of this window.</summary>
        public Excel.Window FrozenWindow;

        /// <summary>Call with events, alerts and screen updating off.</summary>
        public Snapshot(Excel.Range range)
        {
            _range = range;
            _address = range.Address;

            var sheet = EmptyScratchSheet(range.Application);
            range.Copy(sheet.Range[_address]);
            // Keep only direct formatting: a table's style belongs to the table, not to its cells.
            foreach (Excel.ListObject table in sheet.ListObjects)
            {
                table.TableStyle = "";
                table.Unlist();
            }
            sheet.Cells.ClearContents();
            _scratch.Saved = true;

            _widths = new double[range.Columns.Count];
            for (int c = 0; c < _widths.Length; c++)
                _widths[c] = (double)((Excel.Range)range.Columns[c + 1]).ColumnWidth;
            _heights = RowRun.Read(range);
        }

        public void Restore()
        {
            var app = _range.Application;
            var selection = app.Selection as Excel.Range;
            var activeCell = app.ActiveCell;
            ((Excel.Worksheet)_scratch.Worksheets[1]).Range[_address].Copy();
            _range.PasteSpecial(Excel.XlPasteType.xlPasteFormats);
            app.CutCopyMode = 0;
            if (selection != null) // pasting selects the whole range; go back to the user's cells
            {
                selection.Select();
                activeCell.Activate();
            }

            for (int c = 0; c < _widths.Length; c++)
                ((Excel.Range)_range.Columns[c + 1]).ColumnWidth = _widths[c];
            foreach (var run in _heights)
                run.Of(_range).RowHeight = run.Height;
            if (FrozenWindow != null)
            {
                FrozenWindow.FreezePanes = false;
                FrozenWindow.SplitRow = 0;
            }
        }

        /// <summary>Hides the rows again that were hidden before.</summary>
        public void HideRows()
        {
            foreach (var run in _heights)
                if (run.Height == 0) run.Of(_range).EntireRow.Hidden = true;
        }

        public static void CloseScratch()
        {
            try { _scratch?.Close(false); }
            catch (System.Runtime.InteropServices.COMException) { } // Excel is already closing it
            _scratch = null;
        }

        private static Excel.Worksheet EmptyScratchSheet(Excel.Application app)
        {
            if (_scratch == null)
            {
                _scratch = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                _scratch.IsAddin = true; // no window, not in the list of open workbooks
            }
            var sheet = (Excel.Worksheet)_scratch.Worksheets[1];
            sheet.Cells.Clear();
            return sheet;
        }
    }
}
