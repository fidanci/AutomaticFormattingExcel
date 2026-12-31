using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Sets the sheet up for printing and saves it as a PDF file.</summary>
    internal static class Pdf
    {
        public static string Save(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message == null) message = Formatter.Prepare(range, table, out _);
            if (message != null) return message;

            var sheet = range.Worksheet;
            var book = (Excel.Workbook)sheet.Parent;
            string name = Path.GetFileNameWithoutExtension(book.Name);
            if (book.Worksheets.Count > 1) name += " - " + sheet.Name;
            foreach (char bad in Path.GetInvalidFileNameChars()) name = name.Replace(bad, '_');
            string path;
            using (var dialog = new SaveFileDialog
            {
                Title = "PDF Olarak Kaydet",
                Filter = "PDF dosyası (*.pdf)|*.pdf",
                FileName = name + ".pdf",
                InitialDirectory = Directory.Exists(book.Path) ? book.Path : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            })
            {
                if (dialog.ShowDialog(AddIn.Window) != DialogResult.OK) return null;
                path = dialog.FileName;
            }

            message = PrintSetup.Set(app, range, table);
            if (message != null) return message;
            message = Formatter.Quietly(app, () =>
            {
                sheet.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, path, OpenAfterPublish: false);
                return null;
            });
            if (message != null) return "PDF kaydedilemedi. Dosya başka bir programda açıksa kapatıp yeniden deneyin.\n\n" + message;
            if (AddIn.Tell("PDF kaydedildi:\n" + path + "\n\nŞimdi açılsın mı?", MessageBoxButtons.YesNo) == DialogResult.Yes)
                try { System.Diagnostics.Process.Start(path)?.Dispose(); }
                catch (System.ComponentModel.Win32Exception e) { return "PDF açılamadı: " + e.Message; }
            return null;
        }
    }
}
