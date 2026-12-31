using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace AutomaticFormatting
{
    /// <summary>
    /// Finds what was added, deleted and changed between two lists that share a key column, such as the stock code.
    /// Works on plain values, with the headings in the first row.
    /// </summary>
    internal sealed class ListComparer
    {
        /// <summary>One row of the result. A changed row comes twice, first with its old values.</summary>
        public sealed class Row
        {
            public string State;
            public object[] Values;
            public bool[] Changed;
        }

        public const string Added = "Eklendi", Deleted = "Silindi", Old = "Eski", New = "Yeni";

        public string[] Headings { get; private set; }
        /// <summary>Columns of the new list behind the headings, 1-based.</summary>
        public int[] Columns { get; private set; }
        /// <summary>Headings that only one of the lists has.</summary>
        public List<string> Alone { get; } = new List<string>();
        public string Key { get; private set; }
        public List<Row> Rows { get; } = new List<Row>();
        public int AddedCount, DeletedCount, ChangedCount;
        /// <summary>Rows left out because their key is empty or was there before.</summary>
        public int Unmatched;

        /// <summary>Null when the lists have no heading in common.</summary>
        public static ListComparer Compare(object[,] old, object[,] fresh)
        {
            var before = Titles(old);
            var after = Titles(fresh);
            var common = after.Keys.Where(before.ContainsKey).ToList();
            if (common.Count == 0) return null;
            var result = new ListComparer
            {
                Key = common.FirstOrDefault(TextCleaner.IsCode) ?? common[0],
                Headings = common.ToArray(),
                Columns = common.Select(h => after[h]).ToArray()
            };
            result.Alone.AddRange(after.Keys.Where(h => !before.ContainsKey(h)).Concat(before.Keys.Where(h => !after.ContainsKey(h))));

            var oldColumns = common.Select(h => before[h]).ToArray();
            int key = common.IndexOf(result.Key);
            var oldRows = result.Index(old, before[result.Key]);
            var newRows = result.Index(fresh, after[result.Key]);
            foreach (var pair in newRows)
            {
                var now = Pick(fresh, pair.Value, result.Columns);
                if (!oldRows.TryGetValue(pair.Key, out int row))
                {
                    result.Rows.Add(new Row { State = Added, Values = now });
                    result.AddedCount++;
                    continue;
                }
                var was = Pick(old, row, oldColumns);
                var changed = now.Select((value, i) => i != key && !Same(value, was[i])).ToArray();
                if (!changed.Contains(true)) continue;
                result.Rows.Add(new Row { State = Old, Values = was, Changed = changed });
                result.Rows.Add(new Row { State = New, Values = now, Changed = changed });
                result.ChangedCount++;
            }
            foreach (var pair in oldRows.Where(p => !newRows.ContainsKey(p.Key)))
            {
                result.Rows.Add(new Row { State = Deleted, Values = Pick(old, pair.Value, oldColumns) });
                result.DeletedCount++;
            }
            return result;
        }

        private static Dictionary<string, int> Titles(object[,] values)
        {
            var titles = new Dictionary<string, int>(StringComparer.CurrentCultureIgnoreCase);
            for (int c = 1; c <= values.GetLength(1); c++)
            {
                string text = Text(values[1, c]);
                if (text != "" && !titles.ContainsKey(text)) titles[text] = c;
            }
            return titles;
        }

        private Dictionary<string, int> Index(object[,] values, int column)
        {
            var rows = new Dictionary<string, int>(StringComparer.CurrentCultureIgnoreCase);
            for (int r = 2; r <= values.GetLength(0); r++)
            {
                string key = Text(values[r, column]);
                if (key == "" || rows.ContainsKey(key)) Unmatched++;
                else rows[key] = r;
            }
            return rows;
        }

        private static object[] Pick(object[,] values, int row, int[] columns) => columns.Select(c => values[row, c]).ToArray();

        /// <summary>A number equals the same number kept as text; the last digits of a calculation do not count.</summary>
        private static bool Same(object a, object b) =>
            a is double x && b is double y ? Math.Abs(x - y) <= 1e-9 * Math.Max(1, Math.Abs(x)) : Text(a) == Text(b);

        private static string Text(object value) => TextCleaner.Trim(Convert.ToString(value, CultureInfo.InvariantCulture) ?? "");
    }
}
