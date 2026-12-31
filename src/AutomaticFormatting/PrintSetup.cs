using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Sets a sheet up for printing: all columns on one page, the header on every page, page numbers.</summary>
    internal static class PrintSetup
    {
        private const double PortraitWidth = 520, SideMargin = 36; // points, on A4

        public static string Apply(Excel.Application app)
        {
            string message = Formatter.Selected(app, out var range, out var table);
            if (message != null) return message;
            return Set(app, range, table) ??
                "Sayfa yazdırmaya hazır: bütün sütunlar sayfaya sığar, başlık her sayfada tekrarlanır.\n\nGörmek için Ctrl+P'ye basın.";
        }

        internal static string Set(Excel.Application app, Excel.Range range, Excel.ListObject table)
        {
            string message = Formatter.Prepare(range, table, out var job);
            if (message != null) return message;

            var page = range.Worksheet.PageSetup;
            object zoom = page.Zoom, wide = page.FitToPagesWide, tall = page.FitToPagesTall;
            var orientation = page.Orientation;
            string titles = page.PrintTitleRows, footer = page.CenterFooter;
            double left = page.LeftMargin, right = page.RightMargin;
            bool noFooter = page.LeftFooter + footer + page.RightFooter == "";
            string header = job.Header > 0 ? ((Excel.Range)range.Rows[job.Header]).EntireRow.Address : titles;
            bool landscape = (double)range.Worksheet.UsedRange.Width > PortraitWidth;

            return UndoHistory.Do(app, "Yazdırmaya Hazırla", () => AtOnce(app, () =>
            {
                page.Zoom = false;
                page.FitToPagesWide = 1;
                page.FitToPagesTall = false; // as many pages as it takes
                page.Orientation = landscape ? Excel.XlPageOrientation.xlLandscape : Excel.XlPageOrientation.xlPortrait;
                page.PrintTitleRows = header;
                page.LeftMargin = page.RightMargin = SideMargin;
                if (noFooter) page.CenterFooter = "&P / &N";
            }), () => AtOnce(app, () =>
            {
                page.FitToPagesWide = wide;
                page.FitToPagesTall = tall;
                page.Zoom = zoom;
                page.Orientation = orientation;
                page.PrintTitleRows = titles;
                page.LeftMargin = left;
                page.RightMargin = right;
                page.CenterFooter = footer;
            }));
        }

        /// <summary>Sends the settings to the printer driver together; one by one takes seconds.</summary>
        private static void AtOnce(Excel.Application app, Action change)
        {
            app.PrintCommunication = false;
            try { change(); }
            finally { app.PrintCommunication = true; }
        }
    }
}
