using System;
using System.Collections.Generic;
using System.Linq;

namespace AutomaticFormatting
{
    internal enum ColumnKind { Text, Number, Logical }

    /// <summary>
    /// Works out where the header and total rows of a block of cells are and what each column holds.
    /// Takes plain values (as Range.Value2 returns them, 1-based), so it runs without Excel.
    /// </summary>
    internal sealed class TableLayout
    {
        private const int HeaderSearchRows = 5;
        private const double HeaderFill = 0.6;

        /// <summary>1-based row of the header, or 0 when no row looks like one.</summary>
        public int HeaderRow { get; private set; }
        public ColumnKind[] Columns { get; private set; }

        /// <summary>Reads the layout from the top rows of the block.</summary>
        public static TableLayout Read(object[,] top)
        {
            int rows = top.GetLength(0), columns = top.GetLength(1);
            var layout = new TableLayout { HeaderRow = FindHeader(top, rows, columns), Columns = new ColumnKind[columns] };
            for (int c = 1; c <= columns; c++)
                layout.Columns[c - 1] = KindOf(Column(top, c, layout.HeaderRow + 1, rows));
            return layout;
        }

        /// <summary>True when the first filled cell of a row says "Toplam", "Genel Toplam" or "Total".</summary>
        public static bool IsTotalRow(object[,] row)
        {
            for (int c = 1; c <= row.GetLength(1); c++)
            {
                if (IsBlank(row[1, c])) continue;
                if (!(row[1, c] is string text)) return false;
                var words = text.Trim().TrimEnd(':').ToLowerInvariant().Split(' ');
                return words[0] == "toplam" || words[0] == "total" ||
                       words.Length > 1 && (words[0] == "genel" || words[0] == "grand") &&
                       (words[1] == "toplam" || words[1] == "total");
            }
            return false;
        }

        private static int FindHeader(object[,] top, int rows, int columns)
        {
            // The header needs at least one row of data under it.
            for (int r = 1; r <= Math.Min(HeaderSearchRows, rows - 1); r++)
            {
                var cells = Enumerable.Range(1, columns).Select(c => top[r, c]).Where(v => !IsBlank(v)).ToList();
                if (cells.Count < columns * HeaderFill) continue; // a title above the table
                if (columns == 1)
                    // One column of text could be a plain list, so only a heading over other data counts.
                    return cells[0] is string && KindOf(Column(top, 1, r + 1, rows)) != ColumnKind.Text ? r : 0;
                return cells.Count >= 2 && IsHeader(cells) ? r : 0;
            }
            return 0;
        }

        /// <summary>All text, or text followed by consecutive years (Product, 2023, 2024).</summary>
        private static bool IsHeader(List<object> cells)
        {
            var years = cells.OfType<double>().ToList();
            if (cells.Count(v => v is string) + years.Count != cells.Count || years.Count == cells.Count) return false;
            if (years.Count == 0) return true;
            return years.Count >= 2 && years.All(y => y >= 1900 && y <= 2100) &&
                   years.Zip(years.Skip(1), (a, b) => Math.Abs(a - b)).All(step => step == 1);
        }

        private static ColumnKind KindOf(IEnumerable<object> values)
        {
            // Value2 returns cell errors (#N/A) as int; they say nothing about the column.
            var filled = values.Where(v => !IsBlank(v) && !(v is int)).ToList();
            if (filled.Count == 0) return ColumnKind.Text;
            if (filled.Count(v => v is double) >= filled.Count * 0.8) return ColumnKind.Number;
            return filled.All(v => v is bool) ? ColumnKind.Logical : ColumnKind.Text;
        }

        private static IEnumerable<object> Column(object[,] values, int column, int from, int to)
        {
            for (int r = from; r <= to; r++) yield return values[r, column];
        }

        internal static bool IsBlank(object value) => value == null || value is string s && string.IsNullOrWhiteSpace(s);
    }
}
