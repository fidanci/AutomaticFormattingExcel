using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Excel-DNA entry point, the commands and the automatic mode.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        private const string FormatKey = "^+b"; // Ctrl+Shift+B

        private static Excel.Application _app;
        private static Excel.Range _changed;

        public void AutoOpen()
        {
            Settings.Load();
            // Wait until Excel is ready for object-model calls.
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                _app = (Excel.Application)ExcelDnaUtil.Application;
                _app.OnKey(FormatKey, "AutomaticFormatting.Format");
                _app.SheetChange += OnSheetChange;
            });
        }

        public void AutoClose() => Stop();

        internal static void Stop()
        {
            if (_app == null) return;
            _app.SheetChange -= OnSheetChange;
            try { _app.OnKey(FormatKey); } catch (COMException) { }
            Snapshot.CloseScratch();
            _app = null;
        }

        [ExcelCommand(Name = "AutomaticFormatting.Format")]
        public static void Format()
        {
            string message = Formatter.FormatSelection(_app);
            if (message != null)
                MessageBox.Show(new ExcelWindow(), message, "Otomatik Biçim", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        [ExcelCommand(Name = "AutomaticFormatting.Undo")]
        public static void Undo() => Formatter.Undo(_app);

        private static void OnSheetChange(object sheet, Excel.Range target)
        {
            if (!Settings.Auto) return;
            // One run per burst of changes, after Excel has finished the edit.
            bool queued = _changed != null;
            _changed = target;
            if (!queued) ExcelAsyncUtil.QueueAsMacro(FormatChanged);
        }

        private static void FormatChanged()
        {
            var changed = _changed;
            _changed = null;
            if (_app == null || changed == null) return;
            try { Formatter.FormatChanged(_app, changed); }
            catch (COMException) { } // the cells, the sheet or the workbook are gone by now
        }

        private sealed class ExcelWindow : IWin32Window
        {
            public IntPtr Handle => ExcelDnaUtil.WindowHandle;
        }
    }
}
