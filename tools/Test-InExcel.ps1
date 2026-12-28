# Runs the built add-in in its own instance of real Excel. The two parts are independent; run them at the same time.
# Does not touch the Excel windows that are already open. The user's settings are put back right after loading.
param([ValidateSet('manual', 'auto')][string]$Part, [string]$Shots)
. "$PSScriptRoot\ExcelHost.ps1"
$xll = Resolve-Path "$PSScriptRoot\..\src\AutomaticFormatting\bin\Release\net48\publish\AutomaticFormatting64-packed.xll" -ErrorAction SilentlyContinue
if (-not $xll) { $xll = Get-ChildItem "$PSScriptRoot\..\src\AutomaticFormatting\bin\Release" -Recurse -Filter '*64*packed.xll' | Select-Object -First 1 -ExpandProperty FullName }
$key = 'HKCU:\Software\AutomaticFormatting'
$dir = Join-Path $env:TEMP 'AutomaticFormattingTest'
New-Item -ItemType Directory -Force $dir | Out-Null
$script:failed = 0
function Check($name, $ok, $detail) {
    if (-not $ok) { $script:failed++ }
    "{0}  {1}  {2}" -f $(if ($ok) { 'OK  ' } else { 'FAIL' }), $name, $detail
}
function Fill($ws, $rows) {
    $r = 1
    foreach ($row in $rows) { for ($c = 0; $c -lt $row.Count; $c++) { if ($null -ne $row[$c]) { $ws.Cells.Item($r, $c + 1).Formula = [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0}', $row[$c]) } }; $r++ }
}
function Look($range) {
    ($range.Cells | ForEach-Object { "$($_.Interior.Color)|$($_.Interior.ThemeColor)|$($_.Font.Bold)|$($_.Font.Color)|$($_.HorizontalAlignment)|$($_.VerticalAlignment)|$($_.WrapText)|$($_.Borders.Item(9).LineStyle)|$($_.ColumnWidth)|$($_.RowHeight)" }) -join "`n"
}
function Wait-Until([scriptblock]$condition) {
    for ($i = 0; $i -lt 30; $i++) { if (& $condition) { return $true }; Start-Sleep -Milliseconds 100 }
    return $false
}
# Application.Undo skips the add-in's undo entry; the ribbon button and Ctrl+Z do not.
function Undo-LikeUser($app) { $app.CommandBars.ExecuteMso('Undo'); Start-Sleep -Milliseconds 700 }
function Test-Manual($m) {
    # --- one table with a title, a long text, a hidden column, a total row and the user's own fill
    $ws = $m.ActiveSheet; [void]$ws.Cells.Clear()
    $long = 'Uzun bir açıklama metni ' * 6
    Fill $ws @(@('2024 Satış Raporu'), @('Ürün', 'Adet', 'Tutar', 'Açıklama', 'Gizli'), @('Kalem', 5, 1234.5, $long, 1), @('Defter', 12, 99.9, 'Kısa', 2), @('Toplam', 17, 1334.4, $null, 3))
    $ws.Range('C3:C5').NumberFormat = '#,##0.00'
    $ws.Range('B4').Interior.ThemeColor = 6
    $ws.Range('A3').Borders.Item(9).LineStyle = 1
    $ws.Columns.Item(5).Hidden = $true
    $area = $ws.Range('A1:E5')
    $format = $ws.Range('C3').NumberFormat; $before = Look $area; $values = ($area.Value2 | ForEach-Object { "$_" }) -join ';'
    [void]$ws.Range('B3').Select(); $books = $m.Workbooks.Count
    [void]$m.Run('AutomaticFormatting.Format')
    Check 'header style' ($ws.Range('A2').Font.Bold -and $ws.Range('A2').Interior.Color -eq 0x784E1F)
    Check 'title untouched' ($ws.Range('A1').Interior.ColorIndex -eq -4142)
    Check 'values untouched' ($values -eq (($area.Value2 | ForEach-Object { "$_" }) -join ';'))
    Check 'number format untouched' ($ws.Range('C3').NumberFormat -eq $format)
    Check 'numbers right, text left' ($ws.Range('B3').HorizontalAlignment -eq -4152 -and $ws.Range('A3').HorizontalAlignment -eq -4131)
    Check 'long text wrapped' ($ws.Range('D3').WrapText -and $ws.Range('D3').ColumnWidth -eq 50 -and $ws.Range('D3').RowHeight -gt 30) "width $($ws.Range('D3').ColumnWidth) height $($ws.Range('D3').RowHeight)"
    Check 'no ####' ($ws.Range('C3').Text -notlike '*#*')
    Check 'hidden column stays hidden' $ws.Columns.Item(5).Hidden
    Check 'total row bold' $ws.Range('A5').Font.Bold
    Check 'own fill kept' ($ws.Range('B4').Interior.ThemeColor -eq 6)
    Check 'no extra visible window' ($m.Windows.Count -eq 1) "books $books -> $($m.Workbooks.Count)"
    if ($Shots) { [void]$ws.Range('A1:D5').CopyPicture(1, 2); Add-Type -AssemblyName System.Windows.Forms; $img = [Windows.Forms.Clipboard]::GetImage(); if ($img) { $img.Save($Shots) } }
    $once = Look $area; [void]$m.Run('AutomaticFormatting.Format')
    Check 'second run changes nothing' ($once -eq (Look $area))
    [void]$m.Run('AutomaticFormatting.Undo'); [void]$m.Run('AutomaticFormatting.Undo')
    Check 'undo after second run restores the first result' ($once -eq (Look $area))

    # --- undo, through Excel's own Undo
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Ürün', 'Adet'), @('Kalem', 5), @('Defter', 7))
    $ws.Range('B2').Interior.ThemeColor = 6; $ws.Range('A2').Borders.Item(9).LineStyle = 1; $ws.Rows.Item(3).RowHeight = 33
    $area = $ws.Range('A1:B3'); $before = Look $area; [void]$ws.Range('A1').Select()
    [void]$m.Run('AutomaticFormatting.Format'); $changed = (Look $area) -ne $before
    Undo-LikeUser $m
    $after = Look $area
    Check 'Excel Undo restores the old look' ($changed -and $after -eq $before) $(if ($after -ne $before) { "`n$before`n--`n$after" })

    # --- merged title and conditional formatting survive format and undo
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Rapor'), @('Ürün', 'Adet', 'Tutar'), @('Kalem', 5, 1), @('Defter', 7, 2))
    $ws.Range('A1:C1').Merge(); $rule = $ws.Range('B3:B4').FormatConditions.Add(1, 5, '=6'); $rule.Interior.Color = 255
    $area = $ws.Range('A1:C4'); $before = Look $area; [void]$ws.Range('A3').Select()
    [void]$m.Run('AutomaticFormatting.Format'); $merged = $ws.Range('A1').MergeArea.Address($false, $false)
    Undo-LikeUser $m
    Check 'merged title kept' ($merged -eq 'A1:C1' -and $ws.Range('A1').MergeArea.Address($false, $false) -eq 'A1:C1' -and (Look $area) -eq $before)
    Check 'conditional formatting kept' ($ws.Cells.FormatConditions.Count -eq 1 -and $ws.Range('B4').DisplayFormat.Interior.Color -eq 255) "rules $($ws.Cells.FormatConditions.Count)"

    # --- freeze and speed on a tall table
    $ws = $m.Worksheets.Add()
    $ws.Range('A1:J1').Value2 = 'Baslik'; $ws.Range('A2:J20001').Formula = '=ROW()*COLUMN()'; [void]$ws.Range('A2').Select()
    $t = [Diagnostics.Stopwatch]::StartNew(); [void]$m.Run('AutomaticFormatting.Format'); $t.Stop()
    Check 'header frozen' ($m.ActiveWindow.FreezePanes -and $m.ActiveWindow.SplitRow -eq 1)
    Check '200,000 cells under 5 s' ($t.ElapsedMilliseconds -lt 5000) "$($t.ElapsedMilliseconds) ms"
    Undo-LikeUser $m; Check 'undo unfreezes' (-not $m.ActiveWindow.FreezePanes)

    # --- Excel table keeps its style
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Ürün', 'Adet'), @('Kalem', 5), @('Defter', 7))
    $lo = $ws.ListObjects.Add(1, $ws.Range('A1:B3'), $null, 1); $style = $lo.TableStyle.Name; [void]$ws.Range('A2').Select()
    [void]$m.Run('AutomaticFormatting.Format')
    Check 'Excel table keeps style' ($lo.TableStyle.Name -eq $style -and $ws.Range('A1').Interior.ColorIndex -eq -4142 -and $ws.Range('A1').RowHeight -ge 24)
    Undo-LikeUser $m; Check 'Excel table survives undo' ($ws.ListObjects.Count -eq 1 -and $lo.TableStyle.Name -eq $style)

}
function Test-Auto($a) {
    $ws = $a.ActiveSheet; [void]$ws.Cells.Clear(); Start-Sleep 1
    $ws.Range('A1').Value2 = 'Ürün'; $ws.Range('B1').Value2 = 'Adet'; Start-Sleep 1
    Check 'auto: header alone is not formatted' ($ws.Range('A1').Interior.ColorIndex -eq -4142)
    $ws.Range('A2').Value2 = 'Kalem'
    Check 'auto: formats when data arrives' (Wait-Until { $ws.Range('A1').Interior.Color -eq 0x784E1F })
    $ws.Range('A3').Value2 = 'Defter'
    Check 'auto: new row joins the table' (Wait-Until { $ws.Range('B3').Borders.Item(9).LineStyle -eq 1 })
    $ws.Range('B2').Font.Italic = $true; $ws.Columns.Item(1).ColumnWidth = 30; $ws.Range('B2').Value2 = 9; Start-Sleep 1
    Check 'auto: edit inside the table does nothing' ($ws.Range('A1').ColumnWidth -eq 30)
    $ws = $a.Worksheets.Add(); $ws.Range('A1:B1').Interior.Color = 255; Fill $ws @(@('Ad', 'Not'), @('Ali', 5)); Start-Sleep 1
    Check 'auto: own styling left alone' ($ws.Range('A1').Interior.Color -eq 255 -and $ws.Range('A2').Borders.Item(9).LineStyle -ne 1)
    $source = $ws; $ws = $a.Worksheets.Add(); $source.Range('A1:B1').Interior.ColorIndex = -4142
    [void]$source.Range('A1:B2').Copy(); [void]$ws.Range('A1').Select(); $ws.Paste()
    Check 'auto: formats after pasting inside Excel' (Wait-Until { $ws.Range('A1').Interior.Color -eq 0x784E1F })
    $ws = $a.Worksheets.Add(); $a.EnableEvents = $false; Fill $ws @(@('Ad', 'Not'), @('Ali', 5), @('Can', 6)); [void]$ws.Range('A1:B3').AutoFilter(1, 'Ali'); $a.EnableEvents = $true
    $ws.Range('B2').Value2 = 8; Start-Sleep 1
    Check 'auto: filtered table left alone' ($ws.Range('A1').Interior.ColorIndex -eq -4142 -and $ws.Rows.Item(3).Hidden)
}
$excel = $null
try {
    Set-Content "$dir\$Part.csv" 'x' -Encoding ascii
    $excel = Start-RealExcel "$dir\$Part.csv"
    # The add-in reads its settings when it loads; only one part at a time may set them.
    $mutex = New-Object Threading.Mutex $false, 'AutomaticFormattingTest'
    [void]$mutex.WaitOne()
    $old = $null; if (Test-Path $key) { $old = Get-ItemProperty $key }
    try {
        New-Item $key -Force | Out-Null
        Set-ItemProperty $key Auto ([int]($Part -eq 'auto')) -Type DWord
        Check 'load' $excel.App.RegisterXLL("$xll")
        Start-Sleep 1
    }
    finally {
        Remove-Item $key -Recurse
        if ($old) { New-Item $key | Out-Null; foreach ($p in $old.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' }) { Set-ItemProperty $key $p.Name $p.Value } }
        $mutex.ReleaseMutex()
    }
    if ($Part -eq 'manual') { Test-Manual $excel.App } else { Test-Auto $excel.App }
}
catch { $script:failed++; "ERROR $($_ | Out-String)" }
finally {
    if ($excel) {
        $excel.App.DisplayAlerts = $false
        $excel.App.Quit()
        "Excel process $($excel.Process.Id)" # closes once this script has ended and released it
    }
}
"failed: $script:failed"
exit $script:failed
