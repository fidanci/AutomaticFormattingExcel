using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Compares the active list with an older one and puts the differences on a new sheet. The lists stay as they are.</summary>
    internal static class Comparison
    {
        private const int AddedRgb = 0xD5F0DC, DeletedRgb = 0xF8D7DA, ChangedRgb = 0xFFE699;

        private sealed class List
        {
            public Excel.Range Range;
            public string Name;
            public override string ToString() => Name;
        }

        public static string Run(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message == null) message = Formatter.Prepare(range, table, out var job) ?? (job.Header == 0 ? "Listenin başlık satırı bulunamadı." : null);
            if (message != null) return message;
            var sheet = range.Worksheet;
            var book = (Excel.Workbook)sheet.Parent;
            if (book.ProtectStructure) return "Dosyanın yapısı korumalı, sonuç sayfası eklenemiyor. Önce korumayı kaldırın.";

            var others = Others(app, sheet);
            if (others.Count == 0)
                return "Karşılaştırılacak başka liste yok.\n\nEski liste ayrı bir sayfada ya da açık olan başka bir dosyada olmalı. Yeni listeye tıklayıp yeniden deneyin.";
            var old = others.Count > 1 ? Choose(others, sheet.Name)
                : AddIn.Tell($"Bu sayfa (\"{sheet.Name}\") yeni liste, \"{others[0]}\" eski liste sayılacak.\n\nKarşılaştırılsın mı?", MessageBoxButtons.YesNo) == DialogResult.Yes
                ? others[0] : null;
            if (old == null) return null;

            var result = ListComparer.Compare(Read(old.Range), Read(range));
            if (result == null) return "İki listede aynı adda bir sütun başlığı yok.";
            string notes = "";
            if (result.Unmatched > 0) notes += $"\n\n{result.Unmatched} satır karşılaştırılmadı: \"{result.Key}\" boş ya da aynı listede daha önce geçiyor.";
            if (result.Alone.Count > 0) notes += "\n\nYalnızca bir listede olan sütunlara bakılmadı: " + string.Join(", ", result.Alone) + ".";
            if (result.Rows.Count == 0) return $"\"{result.Key}\" sütununa göre iki liste aynı." + notes;

            Excel.Worksheet report = null;
            message = UndoHistory.Do(app, "İki Listeyi Karşılaştır", () =>
            {
                report = (Excel.Worksheet)book.Worksheets.Add(After: sheet);
                report.Name = FreeName(book);
                Write(app, report, result, range);
            }, () =>
            {
                if (report == null) return;
                // Excel crashes when a sheet is deleted while it is undoing.
                ExcelAsyncUtil.QueueAsMacro(() => Formatter.Quietly(app, () =>
                {
                    sheet.Activate();
                    report.Delete();
                    return null;
                }));
            });
            return message ?? $"\"{result.Key}\" sütununa göre karşılaştırıldı.\n\n• Eklenen: {result.AddedCount}\n• Silinen: {result.DeletedCount}\n• Değişen: {result.ChangedCount}" +
                $"\n\nFarklar \"{report.Name}\" sayfasında. Listelerinize dokunulmadı." + notes;
        }

        /// <summary>The first table on every other visible sheet of the open workbooks.</summary>
        private static List<List> Others(Excel.Application app, Excel.Worksheet sheet)
        {
            var lists = new List<List>();
            string own = sheet.Cells.Address[External: true];
            foreach (Excel.Workbook book in app.Workbooks)
            {
                if (book.IsAddin || !book.Windows.Cast<Excel.Window>().Any(w => w.Visible)) continue;
                foreach (Excel.Worksheet other in book.Worksheets)
                {
                    if (other.Visible != Excel.XlSheetVisibility.xlSheetVisible || other.Cells.Address[External: true] == own) continue;
                    var jobs = new List<Formatter.Job>();
                    if (AllSheets.Find(other, jobs) != null) continue;
                    var job = jobs.FirstOrDefault(j => j.Header > 0);
                    if (job != null) lists.Add(new List { Range = job.Range, Name = book.Name == ((Excel.Workbook)sheet.Parent).Name ? other.Name : book.Name + " / " + other.Name });
                }
            }
            return lists;
        }

        /// <summary>The values from the header down, without the totals.</summary>
        private static object[,] Read(Excel.Range range)
        {
            Formatter.Prepare(range, ((Excel.Range)range.Cells[1, 1]).ListObject, out var job);
            int last = range.Rows.Count - (Formatter.HasTotal(range, job.Header) ? 1 : 0);
            return Formatter.Values(range.Worksheet.Range[range.Cells[job.Header, 1], range.Cells[last, range.Columns.Count]]);
        }

        private static string FreeName(Excel.Workbook book)
        {
            var taken = new HashSet<string>(book.Sheets.Cast<object>().Select(s => (string)((dynamic)s).Name), StringComparer.CurrentCultureIgnoreCase);
            string name = "Karşılaştırma";
            for (int i = 2; taken.Contains(name); i++) name = "Karşılaştırma " + i;
            return name;
        }

        private static void Write(Excel.Application app, Excel.Worksheet report, ListComparer result, Excel.Range source)
        {
            int rows = result.Rows.Count + 1, columns = result.Headings.Length + 1;
            var cells = new object[rows, columns];
            cells[0, 0] = "Durum";
            for (int c = 1; c < columns; c++) cells[0, c] = "'" + result.Headings[c - 1];
            for (int r = 1; r < rows; r++)
            {
                cells[r, 0] = result.Rows[r - 1].State;
                for (int c = 1; c < columns; c++)
                {
                    object value = result.Rows[r - 1].Values[c - 1];
                    cells[r, c] = value is string text ? "'" + text // a code like 007 must stay text
                        : value is int error ? new System.Runtime.InteropServices.ErrorWrapper(error) : value;
                }
            }
            for (int c = 1; c < columns; c++)
            {
                object format = ((Excel.Range)source.Cells[source.Rows.Count > 2 ? source.Rows.Count - 1 : source.Rows.Count, result.Columns[c - 1]]).NumberFormatLocal;
                if (format as string != "@") ((Excel.Range)report.Columns[c + 1]).NumberFormatLocal = format;
            }
            var range = report.Range[report.Cells[1, 1], report.Cells[rows, columns]];
            range.Value2 = cells;
            Formatter.Prepare(range, null, out Formatter.Job job);
            job.Header = 1;
            Formatter.Apply(app, job, null);

            for (int r = 1; r < rows; r++)
            {
                var row = result.Rows[r - 1];
                var line = report.Range[report.Cells[r + 1, 1], report.Cells[r + 1, columns]];
                if (row.State == ListComparer.Added || row.State == ListComparer.Deleted)
                    line.Interior.Color = Formatter.Bgr(row.State == ListComparer.Added ? AddedRgb : DeletedRgb);
                else
                    for (int c = 1; c < columns; c++)
                        if (row.Changed[c - 1]) ((Excel.Range)line.Cells[1, c + 1]).Interior.Color = Formatter.Bgr(ChangedRgb);
            }
            ((Excel.Range)report.Cells[2, 1]).Select();
        }

        private static List Choose(List<List> lists, string own)
        {
            using (var form = new Form
            {
                Text = "Otomatik Biçim", Font = SystemFonts.MessageBoxFont, FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false, ShowInTaskbar = false,
                AutoScaleMode = AutoScaleMode.Font, ClientSize = new Size(400, 270), Padding = new Padding(12)
            })
            {
                var label = new Label { Dock = DockStyle.Top, Height = 42, Text = $"Bu sayfa (\"{own}\") yeni liste.\nEski liste hangisi?" };
                var box = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
                box.Items.AddRange(lists.ToArray());
                box.SelectedIndex = 0;
                var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(0, 8, 0, 0) };
                var cancel = new Button { Text = "Vazgeç", AutoSize = true, DialogResult = DialogResult.Cancel };
                var ok = new Button { Text = "Karşılaştır", AutoSize = true, DialogResult = DialogResult.OK };
                buttons.Controls.Add(cancel);
                buttons.Controls.Add(ok);
                form.Controls.Add(box);
                form.Controls.Add(label);
                form.Controls.Add(buttons);
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                box.DoubleClick += (s, e) => form.DialogResult = DialogResult.OK;
                return form.ShowDialog(AddIn.Window) == DialogResult.OK ? (List)box.SelectedItem : null;
            }
        }
    }
}
