using System;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace AutomaticFormatting
{
    /// <summary>Excel-DNA entry point, the commands and what runs while the user types.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        private const string FormatKey = "^+b"; // Ctrl+Shift+B

        private static Excel.Application _app;
        private static Excel.Range _changed;
        private static Timer _afterChange;
        private static Version _updated; // installed since Excel started

        public void AutoOpen()
        {
            Settings.Load();
            Updater.CleanUp(ExcelDnaUtil.XllPath);
            // Wait until Excel is ready for object-model calls.
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                _app = (Excel.Application)ExcelDnaUtil.Application;
                _app.OnKey(FormatKey, "AutomaticFormatting.Format");
                _app.SheetChange += OnSheetChange;
                _app.SheetSelectionChange += OnSelectionChange;
                _app.SheetActivate += OnSheetActivate;
                _app.WindowActivate += OnWindowActivate;
                _afterChange = new Timer { Interval = 30 };
                _afterChange.Tick += AfterChange;
                CellSizer.Watch(_app);
            });
        }

        public void AutoClose() => Stop();

        internal static void Stop()
        {
            if (_app == null) return;
            _afterChange.Dispose();
            _app.SheetChange -= OnSheetChange;
            _app.SheetSelectionChange -= OnSelectionChange;
            _app.SheetActivate -= OnSheetActivate;
            _app.WindowActivate -= OnWindowActivate;
            try { _app.OnKey(FormatKey); } catch (COMException) { }
            _app = null;
            _changed = null;
            CellSizer.Release();
            UndoHistory.Clear();
            Snapshot.CloseScratch();
            ReleaseExcelObjects();
        }

        /// <summary>
        /// Lets go of every Excel object .NET still holds. Otherwise Excel stays in memory after its window
        /// closes, or crashes when .NET releases an object that Excel has already destroyed.
        /// </summary>
        private static void ReleaseExcelObjects()
        {
            for (int pass = 0; pass < 2; pass++) // the first pass can free objects that hold others
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            Marshal.CleanupUnusedObjectsInCurrentContext();
        }

        [ExcelCommand(Name = "AutomaticFormatting.Format")]
        public static void Format() => Run(Formatter.FormatSelection);

        [ExcelCommand(Name = "AutomaticFormatting.FormatAll")]
        public static void FormatAll() => Run(AllSheets.Format);

        [ExcelCommand(Name = "AutomaticFormatting.PreparePrint")]
        public static void PreparePrint() => Run(PrintSetup.Apply);

        [ExcelCommand(Name = "AutomaticFormatting.ShowDuplicates")]
        public static void ShowDuplicates() => Run(Duplicates.Toggle);

        [ExcelCommand(Name = "AutomaticFormatting.FixTexts")]
        public static void FixTexts() => Run(TextFix.Apply);

        [ExcelCommand(Name = "AutomaticFormatting.FixDates")]
        public static void FixDates() => Run(DateFix.Apply);

        [ExcelCommand(Name = "AutomaticFormatting.AddTotal")]
        public static void AddTotal() => Run(TotalRow.Add);

        [ExcelCommand(Name = "AutomaticFormatting.DeleteDuplicates")]
        public static void DeleteDuplicates() => Run(DuplicateRows.Delete);

        [ExcelCommand(Name = "AutomaticFormatting.ShowBlanks")]
        public static void ShowBlanks() => Run(Blanks.Toggle);

        [ExcelCommand(Name = "AutomaticFormatting.Compare")]
        public static void Compare() => Run(Comparison.Run);

        [ExcelCommand(Name = "AutomaticFormatting.SavePdf")]
        public static void SavePdf() => Run(Pdf.Save);

        private static void Run(Func<Excel.Application, string> command)
        {
            string message;
            try { message = command(_app); }
            catch (COMException e) { message = "Excel işlemi kabul etmedi: " + e.Message; }
            CellSizer.Watch(_app);
            if (message != null) Tell(message);
        }

        internal static IWin32Window Window => new ExcelWindow();

        internal static DialogResult Tell(string message, MessageBoxButtons buttons = MessageBoxButtons.OK) =>
            MessageBox.Show(Window, message, "Otomatik Biçim", buttons, MessageBoxIcon.Information);

        [ExcelCommand(Name = "AutomaticFormatting.Update")]
        public static void Update()
        {
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                var newest = Updater.Newest();
                if (_updated != null && newest <= _updated)
                    Tell($"Sürüm {_updated} kuruldu. Kullanmak için bütün Excel pencerelerini kapatıp yeniden açın.");
                else if (newest <= Updater.Installed)
                    Tell($"Eklenti güncel. Sürüm: {Updater.Installed}");
                else if (Tell($"Yeni sürüm var: {newest}. Sizdeki: {Updater.Installed}.\n\nŞimdi güncellensin mi?", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    Cursor.Current = Cursors.WaitCursor;
                    Updater.Install(newest, ExcelDnaUtil.XllPath);
                    _updated = newest;
                    Tell($"Sürüm {newest} kuruldu. Dosyalarınızı kaydedin, bütün Excel pencerelerini kapatıp yeniden açın.");
                }
            }
            catch (Exception e) when (e is WebException || e is IOException || e is InvalidDataException || e is UnauthorizedAccessException)
            {
                Tell("Güncellenemedi, eklenti eskisi gibi çalışmaya devam ediyor.\n\n" + e.Message);
            }
        }

        [ExcelCommand(Name = "AutomaticFormatting.Undo")]
        public static void Undo()
        {
            UndoHistory.Undo(_app);
            CellSizer.Watch(_app);
        }

        internal static void SetResize(bool on)
        {
            Settings.SetResize(on);
            ExcelAsyncUtil.QueueAsMacro(() => { if (_app != null) CellSizer.Watch(_app); });
        }

        private static void OnSelectionChange(object sheet, Excel.Range target) => CellSizer.Watch(_app);
        private static void OnSheetActivate(object sheet) => CellSizer.Watch(_app);
        private static void OnWindowActivate(Excel.Workbook book, Excel.Window window) => CellSizer.Watch(_app);

        private static void OnSheetChange(object sheet, Excel.Range target)
        {
            if (!Settings.Auto && !Settings.Resize) return;
            CellSizer.Changed(target);
            _changed = target;
            _afterChange.Start();
        }

        /// <summary>
        /// Runs once per burst of changes. This is a timer and not a macro on purpose: Excel's own commands
        /// keep the undo list only when they do not come from a macro.
        /// </summary>
        private static void AfterChange(object sender, EventArgs e)
        {
            if (_app == null || Control.MouseButtons != MouseButtons.None) return;
            try { if (!_app.CommandBars.GetEnabledMso("FileNewDefault")) return; } // the user is typing; try again
            catch (COMException) { return; }

            _afterChange.Stop();
            var changed = _changed;
            _changed = null;
            try
            {
                var typed = CellSizer.TakeTyped(_app, out var pasted);
                if (typed != null && !(Settings.Auto && Formatter.FormatChanged(_app, changed)) && Settings.Resize)
                {
                    CellSizer.Resize(_app, typed);
                    // A macro that fills cells leaves Excel nothing to undo; only the user's own changes are sized.
                    if (pasted != null && UndoHistory.CanUndo(_app)) PasteSizer.Resize(_app, pasted);
                }
            }
            catch (COMException) { } // the cells, the sheet or the workbook are gone by now
            CellSizer.Watch(_app);
        }

        private sealed class ExcelWindow : IWin32Window
        {
            public IntPtr Handle => ExcelDnaUtil.WindowHandle;
        }
    }
}
