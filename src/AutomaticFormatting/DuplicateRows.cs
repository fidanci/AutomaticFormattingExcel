using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Deletes the rows whose value in the active column has occurred further up, after asking.</summary>
    internal static class DuplicateRows
    {
        private const long CellLimit = 2000000;

        public static string Delete(Excel.Application app)
        {
            string message = Duplicates.Column(app, out var range, out var table, out var cells, out string name);
            if (message != null) return message;
            int first = cells.Row - range.Row + 1, column = cells.Column - range.Column + 1, count = cells.Rows.Count;
            var body = range.Worksheet.Range[range.Cells[first, 1], range.Cells[first + count - 1, range.Columns.Count]];
            if (!(body.MergeCells is false)) return "Tabloda birleştirilmiş hücreler var. Önce birleştirmeyi kaldırın.";
            var rows = Repeated(Formatter.Values(body), column, out int different);
            if (rows.Count == 0) return name + " tekrar eden değer yok.";

            string question = $"{name} tekrar eden {rows.Count} satır silinecek. Her değerin geçtiği ilk satır kalır.";
            if (different > 0) question += $"\n\nDikkat: Bunların {different} tanesinde başka sütunlar, kalan satırdan farklı. O bilgiler de silinir.";
            if (AddIn.Tell(question + "\n\nDevam edilsin mi?", MessageBoxButtons.YesNo) != DialogResult.Yes) return null;

            var removal = new Removal(body, table, Runs(rows));
            return UndoHistory.Do(app, "Tekrarları Sil", removal.Do, removal.Undo, true) ?? $"{rows.Count} satır silindi.";
        }

        /// <summary>Rows that repeat an earlier value, and how many of them differ from that earlier row elsewhere.</summary>
        internal static List<int> Repeated(object[,] values, int column, out int different)
        {
            different = 0;
            var rows = new List<int>();
            var seen = new Dictionary<string, int>(StringComparer.CurrentCultureIgnoreCase);
            for (int r = 1; r <= values.GetLength(0); r++)
            {
                string key = Duplicates.Key(values[r, column]);
                if (key == null) continue;
                if (!seen.TryGetValue(key, out int kept)) { seen[key] = r; continue; }
                rows.Add(r);
                for (int c = 1; c <= values.GetLength(1); c++)
                    if (c != column && !Equals(values[r, c], values[kept, c])) { different++; break; }
            }
            return rows;
        }

        /// <summary>Joins neighbouring rows: first and last row of each run.</summary>
        internal static List<(int First, int Last)> Runs(List<int> rows)
        {
            var runs = new List<(int First, int Last)>();
            foreach (int r in rows)
                if (runs.Count > 0 && runs[runs.Count - 1].Last == r - 1) runs[runs.Count - 1] = (runs[runs.Count - 1].First, r);
                else runs.Add((r, r));
            return runs;
        }

        private sealed class Removal
        {
            private readonly Excel.Worksheet _sheet;
            private readonly Excel.ListObject _table;
            private readonly List<(int First, int Last)> _runs;
            private readonly int _row, _column, _rows, _columns;
            private readonly List<(int First, int Last)> _deleted = new List<(int First, int Last)>();
            private readonly List<(Excel.Range Cells, object[,] Formulas)> _formulas = new List<(Excel.Range, object[,])>();
            private Excel.Worksheet _copy;
            private List<RowRun> _heights;
            private bool _striped;

            public Removal(Excel.Range body, Excel.ListObject table, List<(int First, int Last)> runs)
            {
                _sheet = body.Worksheet;
                _table = table;
                _runs = runs;
                _row = body.Row;
                _column = body.Column;
                _rows = body.Rows.Count;
                _columns = body.Columns.Count;
            }

            private Excel.Range Rows(int first, int last) =>
                _sheet.Range[_sheet.Cells[_row + first - 1, _column], _sheet.Cells[_row + last - 1, _column + _columns - 1]];

            public void Do()
            {
                var app = _sheet.Application;
                var body = Rows(1, _rows);
                _striped = Stripes.Has(body);
                _heights = RowRun.Read(body);
                KeepFormulas();
                _copy = Snapshot.EmptyScratchSheet(app);
                body.Copy(_copy.Range[body.Address]);
                Snapshot.Saved();

                for (int i = _runs.Count - 1; i >= 0; i--) // from the bottom up, so the rows above keep their place
                {
                    Rows(_runs[i].First, _runs[i].Last).Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                    _deleted.Insert(0, _runs[i]);
                }
                int left = _rows - _runs.Sum(run => run.Last - run.First + 1);
                MoveHeights();
                if (_striped) Stripes.Apply(app, Rows(1, left), true);
            }

            /// <summary>Puts the rows back from the top down, then the formulas that lost cells they refer to.</summary>
            public void Undo()
            {
                if (_copy == null) return;
                int left = _rows - _deleted.Sum(run => run.Last - run.First + 1);
                foreach (var (first, last) in _deleted)
                {
                    if (_table != null && first > left)
                        for (int r = first; r <= last; r++) _table.ListRows.Add();
                    else Rows(first, last).Insert(Excel.XlInsertShiftDirection.xlShiftDown);
                    left += last - first + 1;
                    _copy.Range[Rows(first, last).Address].Copy(Rows(first, last));
                }
                _deleted.Clear();
                foreach (var run in _heights) run.Of(Rows(1, _rows)).RowHeight = run.Height;
                foreach (var (cells, old) in _formulas)
                {
                    object[,] now = Formatter.AsArray(cells.Formula);
                    for (int r = 1; r <= old.GetLength(0); r++)
                        for (int c = 1; c <= old.GetLength(1); c++)
                            if (old[r, c] is string formula && formula.StartsWith("=") && !Equals(now[r, c], formula))
                                ((Excel.Range)cells.Cells[r, c]).Formula = formula;
                }
                if (_striped) Stripes.Apply(_sheet.Application, Rows(1, _rows), true);
            }

            /// <summary>Formulas anywhere in the workbook can refer to the rows. Excel shortens them, also "A2:A9".</summary>
            private void KeepFormulas()
            {
                long cells = 0;
                foreach (Excel.Worksheet sheet in ((Excel.Workbook)_sheet.Parent).Worksheets)
                {
                    var used = sheet.UsedRange;
                    if (used.HasFormula is false || sheet.ProtectContents || (cells += (long)used.CountLarge) > CellLimit) continue;
                    // The address stays the same when cells inside are deleted and put back.
                    _formulas.Add((sheet.Range[used.Address], Formatter.AsArray(used.Formula)));
                }
            }

            /// <summary>Heights belong to the rows of the sheet, not to the cells that moved up.</summary>
            private void MoveHeights()
            {
                if (_heights.Count == 1) return;
                var gone = new HashSet<int>(_runs.SelectMany(run => Enumerable.Range(run.First, run.Last - run.First + 1)));
                var kept = _heights.SelectMany(run => Enumerable.Range(run.First, run.Last - run.First + 1)
                    .Where(r => !gone.Contains(r)).Select(r => run.Height)).ToList();
                for (int first = 0; first < kept.Count;)
                {
                    int last = first;
                    while (last + 1 < kept.Count && kept[last + 1] == kept[first]) last++;
                    Rows(first + 1, last + 1).RowHeight = kept[first];
                    first = last + 1;
                }
                Rows(kept.Count + 1, _rows).RowHeight = _sheet.StandardHeight;
            }
        }
    }
}
