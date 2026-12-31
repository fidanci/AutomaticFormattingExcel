using System;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>
    /// Fits the column and the row to a cell the user has just typed in. The size is first estimated without
    /// touching the sheet. When UndoHistory knows every step in Excel's undo list, the add-in sets the size
    /// itself; otherwise Excel's own commands do it, because they leave the list alone.
    /// </summary>
    internal static class CellSizer
    {
        /// <summary>Space Excel keeps around the text in a cell, and the extra two characters, in points.</summary>
        private const double Margin = 5, Border = 3.75, Padding = 11;
        private const double Tolerance = 3;

        private static State _active;
        private static readonly List<State> _typed = new List<State>();
        private static bool _otherChanges;

        /// <summary>Remembers the active cell before the user types in it.</summary>
        public static void Watch(Excel.Application app)
        {
            _active = null;
            if (!Settings.Resize && !Settings.Auto) return;
            try
            {
                var cell = app.ActiveCell;
                // While something is cut, the next change moves cells; that cannot be taken back here.
                if (cell != null && app.CutCopyMode == 0) _active = State.Read(cell);
            }
            catch (COMException) { } // a chart sheet or no workbook
        }

        /// <summary>Notes a change. Only typing in the watched cell counts; pasted blocks and other macros do not.</summary>
        public static void Changed(Excel.Range target)
        {
            if (_active != null && target.CountLarge == 1 && target.Address[External: true] == _active.Address)
            {
                _active.NewValue = target.Value2;
                _typed.Add(_active);
            }
            else
                _otherChanges = true;
            _active = null;
        }

        /// <summary>Hands over the cells typed in since the last call; null when the changes came from Undo or Redo.</summary>
        public static List<State> TakeTyped(Excel.Application app)
        {
            var typed = new List<State>(_typed);
            bool others = _otherChanges;
            _typed.Clear();
            _otherChanges = false;
            var steps = typed.ConvertAll(old => new UndoStep { Name = "Yazma", Undo = old.Restore });
            if (!UndoHistory.Typed(app, steps, others)) return null;
            // A cell emptied together with other changes was moved, not cleared.
            if (others) typed.RemoveAll(old => old.Cell.Value2 == null);
            return typed;
        }

        public static void Resize(Excel.Application app, List<State> typed)
        {
            foreach (var old in typed)
            {
                // The cells typed in just before this one may have changed the column since it was read.
                if (old != typed[0]) old.Width = (double)old.Cell.ColumnWidth;
                if (!Needed(old, out bool grow, out bool shrink, out bool row, out bool tooLong)) continue;
                var cell = old.Cell;
                bool widen = grow && tooLong && (double)cell.ColumnWidth < Formatter.MaxWidth - 0.5;
                Formatter.Quietly(app, () =>
                {
                    // Excel has no command for an exact width that works without a dialog, so widening for a
                    // very long text is always done here. Then only the steps UndoHistory knows are kept.
                    if (UndoHistory.IsComplete || widen)
                    {
                        UndoHistory.TakeOver(app);
                        try { Apply(cell, grow, shrink, row); }
                        finally { UndoHistory.Commit(app); }
                    }
                    else if (((Excel.Worksheet)app.ActiveSheet).Cells.Address[External: true] == cell.Worksheet.Cells.Address[External: true])
                    {
                        ApplyByExcel(app, cell, grow, shrink, row, tooLong);
                        UndoHistory.SizedByExcel(app);
                    }
                    return null;
                });
            }
        }

        public static void Release()
        {
            _typed.Clear();
            _otherChanges = false;
            _active = null;
        }

        private static bool Needed(State old, out bool grow, out bool shrink, out bool row, out bool tooLong)
        {
            grow = shrink = row = tooLong = false;
            var cell = old.Cell;
            if (cell.Worksheet.ProtectContents || cell.MergeCells is true ||
                cell.EntireColumn.Hidden is true || cell.EntireRow.Hidden is true) return false;

            string text = TextOf(cell);
            double width = (double)cell.Width, height = (double)cell.RowHeight;
            using (var font = old.NewFont())
            {
                bool wrapped = cell.WrapText is true;
                double now = TextSize(text, font).Width, before = TextSize(old.Text, font).Width;
                bool atLimit = (double)cell.ColumnWidth >= Formatter.MaxWidth - 0.5;
                if (!wrapped)
                    grow = cell.Value2 is double && text.StartsWith("#") || now + Border > width;
                double digit = (width - Border) / (double)cell.ColumnWidth;
                tooLong = !(cell.Value2 is double) && now > digit * Math.Max(Formatter.MaxWidth, (double)cell.ColumnWidth);
                // The old text filled the column, so the column was fitted to it.
                shrink = !grow && (!wrapped || atLimit) && now < before - Tolerance &&
                         now + Margin + Padding < width && before + Margin + Padding + Tolerance >= width &&
                         (double)cell.ColumnWidth > (double)cell.Worksheet.StandardWidth;
                if (wrapped)
                {
                    double line = font.GetHeight(72);
                    double tall = TextSize(text, font, width - Margin).Height;
                    double was = TextSize(old.Text, font, width - Margin).Height;
                    row = tall > height + Tolerance && tall > 1.5 * line ||
                          tall < was - line / 2 && was + line >= height;
                }
            }
            return grow || shrink || row;
        }

        private static void Apply(Excel.Range cell, bool grow, bool shrink, bool row)
        {
            double before = (double)cell.ColumnWidth;
            if (grow)
            {
                double limit = Math.Max(Formatter.MaxWidth, before);
                cell.Columns.AutoFit();
                double fit = (double)cell.ColumnWidth;
                cell.ColumnWidth = fit <= before ? before : Math.Min(limit, fit + Formatter.WidthPadding);
                if (fit > limit && !(cell.Value2 is double))
                {
                    cell.WrapText = true;
                    row = true;
                }
            }
            if (shrink)
            {
                if (cell.WrapText is true && !TextOf(cell).Contains("\n"))
                {
                    cell.WrapText = false;
                    row = true;
                }
                var column = cell.EntireColumn;
                if (column.WrapText is false) // other wrapped texts need the width they have
                {
                    double fit = (double)cell.Worksheet.StandardWidth;
                    if (cell.Application.WorksheetFunction.CountA(column) > 0) // AutoFit skips an empty column
                    {
                        column.AutoFit();
                        fit = Math.Max(fit, (double)cell.ColumnWidth + Formatter.WidthPadding);
                    }
                    cell.ColumnWidth = Math.Min(before, fit);
                }
            }
            if (row)
            {
                cell.EntireRow.AutoFit();
                if (Formatter.IsBordered(cell) && (double)cell.RowHeight < Formatter.BodyHeight)
                    cell.RowHeight = Formatter.BodyHeight;
            }
        }

        /// <summary>The same through Excel's own commands. They work on the selection, which is put back.</summary>
        private static void ApplyByExcel(Excel.Application app, Excel.Range cell, bool grow, bool shrink, bool row, bool tooLong)
        {
            var selection = app.Selection as Excel.Range;
            var active = app.ActiveCell;
            var window = app.ActiveWindow;
            int top = window.ScrollRow, left = window.ScrollColumn;
            double before = (double)cell.ColumnWidth;

            cell.Select();
            if (grow && tooLong || shrink && cell.WrapText is true && !TextOf(cell).Contains("\n"))
            {
                app.CommandBars.ExecuteMso("WrapText"); // switches wrapping on or off
                row = true;
            }
            else if (grow) app.CommandBars.ExecuteMso("ColumnWidthAutoFit");
            if (shrink && cell.EntireColumn.WrapText is false)
            {
                cell.EntireColumn.Select();
                app.CommandBars.ExecuteMso("ColumnWidthAutoFit");
                if ((double)cell.ColumnWidth > before) app.CommandBars.ExecuteMso("Undo"); // a title needs more
            }
            if (row)
            {
                cell.Select();
                app.CommandBars.ExecuteMso("RowHeightAutoFit");
            }

            if (selection != null)
            {
                selection.Select();
                active.Activate();
            }
            if (window.ScrollRow != top) window.ScrollRow = top;
            if (window.ScrollColumn != left) window.ScrollColumn = left;
        }

        private static string TextOf(Excel.Range cell) => cell.Value2 as string ?? (string)cell.Text;

        /// <summary>Size of a text in points; with a width, the text is wrapped to it.</summary>
        internal static SizeF TextSize(string text, Font font, double width = 0)
        {
            using (var bitmap = new Bitmap(1, 1))
            using (var g = Graphics.FromImage(bitmap))
            using (var format = new StringFormat(StringFormat.GenericTypographic))
            {
                g.PageUnit = GraphicsUnit.Point;
                format.FormatFlags = StringFormatFlags.MeasureTrailingSpaces;
                return g.MeasureString(text, font, new SizeF(width > 0 ? (float)width : 1e6f, 1e6f), format);
            }
        }

        /// <summary>What a cell held, and its size, before the user typed in it.</summary>
        internal sealed class State
        {
            public Excel.Range Cell;
            public string Address, Text;
            public object NewValue;
            private string _formula, _prefix, _fontName;
            private object _value, _numberFormat, _wrap, _color, _underline;
            public double Width;
            private double _height, _fontSize;
            private bool _bold, _link;

            /// <summary>Null when the cell could not be put back exactly.</summary>
            public static State Read(Excel.Range cell)
            {
                var font = cell.Font;
                // Mixed fonts inside one text, merged cells and old array formulas are left alone.
                if (!(font.Name is string name) || !(font.Size is double size) || !(font.Bold is bool bold) ||
                    !(font.Color is double) || cell.MergeCells is true) return null;
                bool spill = Get(cell, "HasSpill") is true;
                if (cell.HasArray is true && !spill) return null;
                if (spill && ((Excel.Range)Get(cell, "SpillParent")).Address != cell.Address) return null;
                return new State
                {
                    Cell = cell,
                    Address = cell.Address[External: true],
                    Text = TextOf(cell),
                    _formula = (Get(cell, "Formula2") ?? cell.Formula) as string ?? "",
                    _prefix = cell.PrefixCharacter as string ?? "",
                    _value = cell.Value2,
                    _numberFormat = cell.NumberFormat,
                    _wrap = cell.WrapText,
                    Width = (double)cell.ColumnWidth,
                    _height = (double)cell.RowHeight,
                    _fontName = name,
                    _fontSize = size,
                    _bold = bold,
                    _color = font.Color,
                    _underline = font.Underline,
                    _link = cell.Hyperlinks.Count > 0
                };
            }

            public Font NewFont() => new Font(_fontName, (float)_fontSize, _bold ? FontStyle.Bold : FontStyle.Regular);

            /// <summary>Leaves the cell alone when something else has changed it since.</summary>
            public bool Restore()
            {
                if (!Equals(Cell.Value2, NewValue)) return false;
                if (!_link && Cell.Hyperlinks.Count > 0) // Excel made a link of the typed address
                {
                    Cell.ClearHyperlinks();
                    Cell.Font.Color = _color;
                    Cell.Font.Underline = _underline;
                }
                Cell.NumberFormat = _numberFormat;
                Write(_prefix == "'" ? "'" + _formula : _formula);
                // Text that looks like a number or a date must stay text.
                if (_value is string && !Equals(Cell.Value2, _value) && !_formula.StartsWith("=")) Write("'" + _formula);
                Cell.NumberFormat = _numberFormat;
                Cell.WrapText = _wrap;
                Cell.ColumnWidth = Width;
                if ((double)Cell.RowHeight != _height) Cell.RowHeight = _height;
                Cell.Worksheet.Activate();
                Cell.Select();
                return true;
            }

            private void Write(string formula)
            {
                if (Get(Cell, "Formula2") == null) Cell.Formula = formula;
                else Cell.GetType().InvokeMember("Formula2", BindingFlags.SetProperty, null, Cell, new object[] { formula });
            }

            /// <summary>Reads a member newer than the interop library; null in an Excel that lacks it.</summary>
            private static object Get(Excel.Range cell, string name)
            {
                try { return cell.GetType().InvokeMember(name, BindingFlags.GetProperty, null, cell, null); }
                catch (Exception e) when (e is COMException || e is TargetInvocationException || e is MissingMemberException) { return null; }
            }
        }
    }
}
