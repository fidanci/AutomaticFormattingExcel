using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Colors the empty cells of a table with a rule of Excel, and takes the color off again.</summary>
    internal static class Blanks
    {
        private const int FillRgb = 0xFFF0A3;

        public static string Toggle(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message != null) return message;
            message = Formatter.Prepare(range, table, out var job);
            if (message != null) return message;
            int last = range.Rows.Count - (Formatter.HasTotal(range, job.Header) ? 1 : 0);
            if (last <= job.Header) return "Burada veri yok.";
            var cells = range.Worksheet.Range[range.Cells[job.Header + 1, 1], range.Cells[last, range.Columns.Count]];
            if (Rule(cells) != null)
                return UndoHistory.Do(app, "Boş Hücre Rengini Kaldır", () => Remove(cells), () => { if (Rule(cells) == null) Add(cells); });

            var values = Formatter.Values(cells);
            var lines = new List<string>();
            for (int c = 1; c <= values.GetLength(1); c++)
            {
                int count = 0;
                for (int r = 1; r <= values.GetLength(0); r++)
                    if (TableLayout.IsBlank(values[r, c])) count++;
                if (count == 0) continue;
                string heading = job.Header > 0 ? ((Excel.Range)range.Cells[job.Header, c]).Value2 as string : null;
                lines.Add($"• {heading ?? Stripes.Letters(range.Column + c - 1) + " sütunu"}: {count}");
            }
            if (lines.Count == 0) return "Boş hücre yok.";
            return UndoHistory.Do(app, "Boş Hücreleri Göster", () => Add(cells), () => Remove(cells)) ??
                "Boş hücreler renklendirildi:\n" + string.Join("\n", lines) + "\n\nHücreyi doldurunca renk kalkar. Hepsini kaldırmak için düğmeye yeniden basın.";
        }

        private static void Add(Excel.Range cells)
        {
            var rule = (Excel.FormatCondition)cells.FormatConditions.Add(Excel.XlFormatConditionType.xlBlanksCondition);
            rule.Interior.Color = Formatter.Bgr(FillRgb);
        }

        private static void Remove(Excel.Range cells)
        {
            for (var rule = Rule(cells); rule != null; rule = Rule(cells)) rule.Delete();
        }

        private static Excel.FormatCondition Rule(Excel.Range cells)
        {
            foreach (object condition in cells.FormatConditions)
                if (condition is Excel.FormatCondition rule && rule.Type == (int)Excel.XlFormatConditionType.xlBlanksCondition &&
                    rule.Interior.Color is double fill && fill == Formatter.Bgr(FillRgb)) return rule;
            return null;
        }
    }
}
