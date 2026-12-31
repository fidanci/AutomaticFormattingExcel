using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Neighbouring rows of a range that have the same height; the height of hidden rows is 0.</summary>
    internal sealed class RowRun
    {
        public int First, Last;
        public double Height;

        public Excel.Range Of(Excel.Range range) => range.Worksheet.Range[range.Rows[First], range.Rows[Last]];

        public static List<RowRun> Read(Excel.Range range)
        {
            var runs = new List<RowRun>();
            Read(range, 1, range.Rows.Count, runs);
            return runs;
        }

        /// <summary>Halves the rows until every part has one height, so even tall ranges take few calls.</summary>
        private static void Read(Excel.Range range, int first, int last, List<RowRun> runs)
        {
            var run = new RowRun { First = first, Last = last };
            if (run.Of(range).RowHeight is double height)
            {
                run.Height = height;
                runs.Add(run);
                return;
            }
            int middle = (first + last) / 2;
            Read(range, first, middle, runs);
            Read(range, middle + 1, last, runs);
        }
    }
}
