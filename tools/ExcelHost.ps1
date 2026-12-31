# Dev helper: starts real Microsoft Excel and returns its COM Application object
# by window handle, so it works even when the Excel.Application ProgID points elsewhere.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class XlHost {
    [DllImport("oleacc.dll")]
    static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IDispatch)] out object obj);
    [DllImport("user32.dll")] static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string c, string t);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
    [DllImport("user32.dll")] static extern IntPtr GetDlgItem(IntPtr h, int id);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    // Texts of the message boxes answered so far.
    public static readonly System.Collections.Generic.List<string> Messages = new System.Collections.Generic.List<string>();
    // Answers every message box of a process with Yes or OK.
    public static void AnswerMessages(int processId) {
        var thread = new System.Threading.Thread(() => {
            for (;; System.Threading.Thread.Sleep(150)) {
                IntPtr box = IntPtr.Zero;
                while ((box = FindWindowEx(IntPtr.Zero, box, "#32770", "Otomatik Biçim")) != IntPtr.Zero) {
                    uint pid; GetWindowThreadProcessId(box, out pid);
                    if (pid != processId) continue;
                    var all = new StringBuilder();
                    EnumChildWindows(box, (h, l) => { var t = new StringBuilder(2000); GetWindowText(h, t, 2000); all.Append(t).Append('|'); return true; }, IntPtr.Zero);
                    Messages.Add(all.ToString());
                    int answer = GetDlgItem(box, 6) == IntPtr.Zero ? 2 : all.ToString().Contains("açılsın mı") ? 7 : 6; // OK, No or Yes
                    PostMessage(box, 0x111, (IntPtr)answer, IntPtr.Zero);
                    System.Threading.Thread.Sleep(400);
                    break;
                }
                // The dialog for the PDF file, and the add-in's own list of sheets.
                box = FindWindowEx(IntPtr.Zero, IntPtr.Zero, "#32770", "PDF Olarak Kaydet");
                if (Owner(box) == processId) { PostMessage(box, 0x111, (IntPtr)1, IntPtr.Zero); System.Threading.Thread.Sleep(400); }
                for (box = FindWindowEx(IntPtr.Zero, IntPtr.Zero, null, "Otomatik Biçim"); box != IntPtr.Zero; box = FindWindowEx(IntPtr.Zero, box, null, "Otomatik Biçim")) {
                    if (Owner(box) != processId) continue;
                    IntPtr button = IntPtr.Zero;
                    EnumChildWindows(box, (h, l) => { var t = new StringBuilder(200); GetWindowText(h, t, 200); if (t.ToString() == "Karşılaştır") button = h; return true; }, IntPtr.Zero);
                    if (button != IntPtr.Zero) { Messages.Add("liste"); PostMessage(button, 0xF5, IntPtr.Zero, IntPtr.Zero); System.Threading.Thread.Sleep(400); }
                }
            }
        });
        thread.IsBackground = true;
        thread.Start();
    }
    static int Owner(IntPtr window) { uint pid = 0; if (window != IntPtr.Zero) GetWindowThreadProcessId(window, out pid); return (int)pid; }
    public static void Close(IntPtr window) { PostMessage(window, 0x10, IntPtr.Zero, IntPtr.Zero); } // WM_CLOSE
    // Types a text and Enter into the active cell; an empty text presses Delete.
    public static void Type(IntPtr main, string text) {
        IntPtr grid = FindWindowEx(FindWindowEx(main, IntPtr.Zero, "XLDESK", null), IntPtr.Zero, "EXCEL7", null);
        if (text == "") { PostMessage(grid, 0x100, (IntPtr)0x2E, (IntPtr)0x1530001); return; }
        foreach (char c in text) PostMessage(grid, 0x102, (IntPtr)c, (IntPtr)1);
        PostMessage(grid, 0x100, (IntPtr)13, (IntPtr)0x1C0001);
    }
    public static object FromProcess(int processId) {
        IntPtr main = IntPtr.Zero;
        while ((main = FindWindowEx(IntPtr.Zero, main, "XLMAIN", null)) != IntPtr.Zero) {
            uint pid; GetWindowThreadProcessId(main, out pid);
            if (pid == processId) { object app = FromMainWindow(main); if (app != null) return app; }
        }
        return null;
    }
    public static object FromMainWindow(IntPtr main) {
        IntPtr desk = FindWindowEx(main, IntPtr.Zero, "XLDESK", null);
        if (desk == IntPtr.Zero) return null;
        IntPtr grid = FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null);
        if (grid == IntPtr.Zero) return null;
        Guid iid = new Guid("00020400-0000-0000-C000-000000000046"); // IDispatch
        object win;
        if (AccessibleObjectFromWindow(grid, 0xFFFFFFF0, ref iid, out win) != 0) return null; // OBJID_NATIVEOM
        return win.GetType().InvokeMember("Application", System.Reflection.BindingFlags.GetProperty, null, win, null);
    }
}
'@

# /automation keeps installed add-ins out, so only the build under test is loaded.
function Start-RealExcel([string]$csv) {
    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
    $p = Start-Process $exe -ArgumentList "/x","/automation","`"$csv`"" -PassThru -WindowStyle Maximized
    for ($i = 0; $i -lt 60; $i++) {
        Start-Sleep -Milliseconds 500
        $p.Refresh()
        $app = $null
        try { $app = [XlHost]::FromProcess($p.Id) } catch { } # Excel is still busy starting; try again
        if ($app) { return @{ Process = $p; App = $app } }
    }
    throw "Excel window not found"
}

function Get-RealExcel([int]$ProcessId) {
    return [XlHost]::FromProcess($ProcessId)
}
