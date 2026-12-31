# Runs the built add-in in its own instance of real Excel. The parts are independent; run them at the same time.
# Does not touch the Excel windows that are already open. The user's settings are put back right after loading.
param([ValidateSet('manual', 'auto', 'typing', 'tools', 'lists', 'paste')][string]$Part, [string]$Shots, [switch]$Automate)
. "$PSScriptRoot\ExcelHost.ps1"
if (-not $Automate) {
    # The checks run in a process of their own, so that nobody else holds Excel's objects when its window is
    # closed here, the way a user does it. A crash also ends Excel, so its exit code is checked too.
    $failed = 1; $process = $null
    & powershell -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Automate -Part $Part @(if ($Shots) { '-Shots', $Shots }) | ForEach-Object {
        if ($_ -match '^excel (\d+) (\d+) failed (\d+)$') {
            $process = Get-Process -Id $Matches[1]; [void]$process.Handle; $window = [IntPtr][long]$Matches[2]; $failed = [int]$Matches[3]
        } else { $_ }
    }
    if ($process) {
        [XlHost]::Close($window)
        $closed = $process.WaitForExit(20000)
        $exit = if ($closed) { '0x{0:X}' -f $process.ExitCode } else { 'still open' }
        if ($exit -eq '0x0') { 'OK    Excel closes completely and without a crash' } else { $failed++; "FAIL  Excel closes completely and without a crash  pid $($process.Id) $exit" }
    }
    Remove-Item "$env:TEMP\AutomaticFormattingTest\$Part-*.csv" -ErrorAction SilentlyContinue
    "failed: $failed"
    exit $failed
}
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
    $area = $ws.Range('A1:B3'); $before = Look $area; [void]$ws.Range('A3').Select()
    [void]$m.Run('AutomaticFormatting.Format'); $changed = (Look $area) -ne $before
    Undo-LikeUser $m
    $after = Look $area
    Check 'undo keeps the selected cell' ($m.Selection.Address($false, $false) -eq 'A3') $m.Selection.Address($false, $false)
    [void]$ws.Range('A1:B3').Select(); [void]$ws.Range('B2').Activate(); [void]$m.Run('AutomaticFormatting.Format'); Undo-LikeUser $m
    Check 'undo keeps a selected area and its active cell' ($m.Selection.Address($false, $false) -eq 'A1:B3' -and $m.ActiveCell.Address($false, $false) -eq 'B2')
    Check 'Excel Undo restores the old look' ($changed -and $after -eq $before) $(if ($after -ne $before) { "`n$before`n--`n$after" })

    # --- rows of different heights all get the usual height
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Ürün', 'Not'), @('Kalem', 'a'), @('Defter', $long), @('Silgi', 'b')); [void]$ws.Range('A2').Select()
    [void]$m.Run('AutomaticFormatting.Format')
    Check 'low rows raised next to a tall one' ($ws.Range('A2').RowHeight -eq 18 -and $ws.Range('A3').RowHeight -gt 30 -and $ws.Range('A4').RowHeight -eq 18)

    # --- wrapped texts in a narrow column with rows of a fixed height, as other programs export them; one row is hidden
    $ws = $m.Worksheets.Add(); $ws.Cells.Font.Name = 'Tahoma'; $ws.Cells.Font.Size = 8
    Fill $ws @(@('Kod', 'Stok Adı'), @('1', 'HOK EM.9000 ESCORT MERKEZI ÇELIK KAPI KİLİDİ (KARSILIKLI)'), @('2', 'PANİK BAR'), @('3', 'Gizli'), @('4', $long))
    $ws.Range('B2:B5').WrapText = $true; $ws.Columns.Item(2).ColumnWidth = 30; $ws.Range('A2:A5').RowHeight = 18; $ws.Rows.Item(4).Hidden = $true
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.Format')
    $have = 2, 3, 5 | ForEach-Object { $ws.Rows.Item($_).RowHeight }; $hidden = $ws.Rows.Item(4).Hidden
    [void]$ws.Range('A2:A5').EntireRow.AutoFit(); $need = 2, 3, 5 | ForEach-Object { $ws.Rows.Item($_).RowHeight }
    Check 'exported table: no text is cut off' ($have[0] -ge $need[0] -and $have[1] -ge $need[1] -and $have[2] -ge $need[2] -and $have[2] -lt $need[2] + 12) "have $have need $need"
    Check 'hidden row stays hidden' $hidden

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
# Types with key messages: only real typing gets into Excel's undo list. Needs no focus.
function Type-In($m, $address, $text) {
    $cell = $m.ActiveSheet.Range($address); $want = $text.TrimStart("'")
    # Excel drops key messages that come right after a call from outside, with or without the add-in (real
    # keys are never lost), so type again when nothing has arrived.
    for ($try = 0; $try -lt 8; $try++) {
        [void]$cell.Select(); Start-Sleep -Milliseconds 150
        [XlHost]::Type([IntPtr]$m.Hwnd, $text); Start-Sleep -Milliseconds 500
        try { if ($cell.Formula -ceq $want) { return } } catch { Start-Sleep -Milliseconds 500; if ($cell.Formula -ceq $want) { return } }
    }
    throw "typing in $address did not arrive"
}
function Undo-Count($m) { $n = $m.CommandBars.FindControl([Type]::Missing, 128).ListCount; if ($n) { $n } else { 0 } }
function Test-Typing($m) {
    $long = 'Müşteri teslimattan önce aranacak, fatura şirket adına kesilecek ve kargo ücreti alınmayacak'
    $ws = $m.Worksheets.Add(); $a2 = $ws.Range('A2'); $std = $ws.StandardWidth
    Type-In $m 'A2' 'Kısa'
    Check 'typing: short text changes nothing' ($a2.ColumnWidth -eq $std)
    Type-In $m 'A2' 'Mekanik Oyuncu Klavyesi'
    $grown = $a2.ColumnWidth; Check 'typing: column grows' ($grown -gt 20 -and $grown -lt 35 -and -not $a2.WrapText) $grown
    Type-In $m 'A2' 'Mouse kablosuz'
    $less = $a2.ColumnWidth; Check 'typing: column shrinks' ($less -lt $grown -and $less -gt $std) $less
    Undo-LikeUser $m
    Check 'typing: undo brings back text and width' ($a2.Value2 -eq 'Mekanik Oyuncu Klavyesi' -and $a2.ColumnWidth -eq $grown) "$($a2.Value2) $($a2.ColumnWidth)"
    Type-In $m 'A2' $long
    Check 'typing: very long text wraps' ($a2.WrapText -and $a2.ColumnWidth -eq 50 -and $a2.RowHeight -ge 28) "width $($a2.ColumnWidth) height $($a2.RowHeight)"
    Undo-LikeUser $m
    Check 'typing: undo of wrapping' ($a2.WrapText -eq $false -and $a2.ColumnWidth -eq $grown -and $a2.RowHeight -lt 20) "$($a2.WrapText) $($a2.ColumnWidth) $($a2.RowHeight)"
    Type-In $m 'A2' $long; Type-In $m 'A2' 'Kısa'
    Check 'typing: long to short returns to normal' ($a2.WrapText -eq $false -and $a2.ColumnWidth -eq $std -and $a2.RowHeight -lt 20) "$($a2.WrapText) $($a2.ColumnWidth) $($a2.RowHeight)"
    Type-In $m 'A2' $long; Type-In $m 'A2' ''
    Check 'typing: clearing the cell returns to normal' ($a2.ColumnWidth -eq $std -and $a2.RowHeight -lt 20) "$($a2.ColumnWidth) $($a2.RowHeight)"

    Type-In $m 'C1' 'Oldukça uzun bir ürün adı'; Type-In $m 'C2' 'Orta uzunlukta ad'; $w = $ws.Range('C1').ColumnWidth; Type-In $m 'C2' 'Ad'
    Check 'typing: other texts keep the width they need' ($ws.Range('C1').ColumnWidth -eq $w)
    $ws.Range('E:E').ColumnWidth = 30; Type-In $m 'E1' 'Ad'; Type-In $m 'E1' 'B'
    Check 'typing: width set by hand is kept' ($ws.Range('E1').ColumnWidth -eq 30)
    $ws.Range('G:G').ColumnWidth = 3; Type-In $m 'G1' '123456789'
    Check 'typing: no ####' ($ws.Range('G1').Text -notlike '*#*' -and $ws.Range('G1').Value2 -eq 123456789) $ws.Range('G1').Text
    $ws.Range('I1').NumberFormat = '@'; Type-In $m 'I1' '007'; Type-In $m 'I1' 'Uzunca bir metin yazıldı buraya'; Undo-LikeUser $m
    Check 'typing: undo keeps text that looks like a number' ($ws.Range('I1').Value2 -is [string] -and $ws.Range('I1').Value2 -eq '007')
    Type-In $m 'K1' "'0012"; Type-In $m 'K1' 'Uzunca bir metin yazıldı buraya'; Undo-LikeUser $m
    Check 'typing: undo keeps the apostrophe' ($ws.Range('K1').Value2 -is [string] -and $ws.Range('K1').Value2 -eq '0012')
    Type-In $m 'M1' '=2+3'; Type-In $m 'M1' 'Uzunca bir metin yazıldı buraya'; Undo-LikeUser $m
    Check 'typing: undo brings back a formula' ($ws.Range('M1').Formula -eq '=2+3')

    # --- the undo list survives: every step known to the add-in
    $ws = $m.Worksheets.Add(); $start = Look $ws.Range('A1:A5')
    Type-In $m 'A1' 'Ali'; Type-In $m 'A2' 'Can'; Type-In $m 'A3' 'Mekanik Oyuncu Klavyesi'; Type-In $m 'A4' 'Deniz'; Type-In $m 'A5' $long
    Check 'undo list: sized' ($ws.Range('A5').WrapText -and $ws.Range('A1').ColumnWidth -eq 50)
    $seen = 1..5 | ForEach-Object { Undo-LikeUser $m; $m.WorksheetFunction.CountA($ws.Range('A1:A5')) }
    Check 'undo list: five texts, five times back' (("$seen" -eq '4 3 2 1 0') -and (Look $ws.Range('A1:A5')) -eq $start) "$seen width $($ws.Range('A1').ColumnWidth)"
    Type-In $m 'A1' 'Yeni ve uzunca bir metin'; Undo-LikeUser $m
    Check 'undo list: works again afterwards' ($null -eq $ws.Range('A1').Value2 -and $ws.Range('A1').ColumnWidth -eq $std)

    # typed without a pause: the next cell is being edited before the add-in gets its turn
    $arrived = $false
    for ($try = 0; $try -lt 15 -and -not $arrived; $try++) {
        $ws = $m.Worksheets.Add(); [void]$ws.Range('A1').Select(); Start-Sleep -Milliseconds 300
        'Ali', 'Mekanik Oyuncu Klavyesi', $long | ForEach-Object { [XlHost]::Type([IntPtr]$m.Hwnd, $_) }; Start-Sleep 1
        $arrived = $ws.Range('A1').Value2 -ceq 'Ali' -and $ws.Range('A2').Value2 -ceq 'Mekanik Oyuncu Klavyesi' -and $ws.Range('A3').Value2 -ceq $long
    }
    if ($arrived) {
        $w = $ws.Range('A1').ColumnWidth; Undo-LikeUser $m; $w1 = $ws.Range('A1').ColumnWidth; Undo-LikeUser $m; $w2 = $ws.Range('A1').ColumnWidth
        Check 'undo list: fast typing, the width follows each step' ($w -eq 50 -and $w1 -gt 18 -and $w1 -lt 35 -and $w2 -eq $std -and $ws.Range('A1').Value2 -eq 'Ali' -and $null -eq $ws.Range('A2').Value2) "$w $w1 $w2"
    } else { 'SKIP  undo list: fast typing  Excel dropped the test key messages; try it with a real keyboard' }

    # --- the undo list survives: steps the add-in does not know, so Excel's own commands do the sizing
    $ws = $m.Worksheets.Add(); Type-In $m 'A1' 'Ali'; [void]$ws.Range('A1').Select(); $m.CommandBars.ExecuteMso('Bold'); Start-Sleep -Milliseconds 300
    $n = Undo-Count $m; Type-In $m 'A2' 'Mekanik Oyuncu Klavyesi'; $grown = $ws.Range('A2').ColumnWidth
    Check 'undo list: kept when growing' ((Undo-Count $m) -eq $n + 2 -and $grown -gt 18) "$n -> $(Undo-Count $m) width $grown"
    Check 'undo list: selection stays with the user' ($m.Selection.Address($false, $false) -eq 'A3') $m.Selection.Address($false, $false)
    Type-In $m 'A2' 'Mouse kablosuz'
    Check 'undo list: kept when shrinking' ((Undo-Count $m) -eq $n + 4 -and $ws.Range('A2').ColumnWidth -lt $grown) "$(Undo-Count $m) width $($ws.Range('A2').ColumnWidth)"
    1..4 | ForEach-Object { Undo-LikeUser $m }
    Check 'undo list: back to before' ($null -eq $ws.Range('A2').Value2 -and $ws.Range('A2').ColumnWidth -eq $std -and $ws.Range('A1').Font.Bold)
    Undo-LikeUser $m; Check 'undo list: earlier formatting undone too' ($ws.Range('A1').Font.Bold -eq $false -and $ws.Range('A1').Value2 -eq 'Ali')
    $ws.Range('C:C').ColumnWidth = 50; [void]$ws.Range('C1').Select(); $m.CommandBars.ExecuteMso('Bold'); Start-Sleep -Milliseconds 300
    $n = Undo-Count $m; Type-In $m 'C2' $long
    Check 'undo list: kept when wrapping' ((Undo-Count $m) -gt $n -and $ws.Range('C2').WrapText -and $ws.Range('C2').RowHeight -ge 28) "$n -> $(Undo-Count $m) height $($ws.Range('C2').RowHeight)"
    while ((Undo-Count $m) -gt 0) { Undo-LikeUser $m }
    Check 'undo list: wrapping undone' ($ws.Range('C2').WrapText -eq $false -and $null -eq $ws.Range('C2').Value2 -and $ws.Range('C1').Font.Bold -eq $false)

    # --- typing, then the format button, then undo of both
    $ws = $m.Worksheets.Add(); Type-In $m 'A1' 'Ad'; Type-In $m 'B1' 'Not'; Type-In $m 'A2' 'Ali'; Type-In $m 'B2' '5'
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.Format'); $bold = $ws.Range('A1').Font.Bold
    Undo-LikeUser $m; $plain = -not $ws.Range('A1').Font.Bold; Undo-LikeUser $m; Undo-LikeUser $m
    Check 'undo list: typing before the format button can be undone' ($bold -and $plain -and $null -eq $ws.Range('B2').Value2 -and $null -eq $ws.Range('A2').Value2 -and $ws.Range('B1').Value2 -eq 'Not')

    # A pasted text widens its column, and both can be undone.
    $ws = $m.Worksheets.Add(); $ws.Range('A1').Value2 = 'eski'; [void]$ws.Range('D1').Select()
    $ws.Range('D1').Value2 = 'x'; $ws.Range('F1').Value2 = 'Uzunca bir metin yazıldı buraya'
    # The parts share one clipboard, and another one can end this copy; then copy again.
    for ($i = 0; $i -lt 10; $i++) { [void]$ws.Range('F1').Copy(); [void]$ws.Range('A1').Select(); if ($m.CutCopyMode -ne 0) { break }; Start-Sleep -Milliseconds 200 }
    $m.CommandBars.ExecuteMso('Paste'); Start-Sleep 1
    Check 'typing: paste is sized' ($ws.Range('A1').Value2 -like 'Uzunca*' -and $ws.Range('A1').ColumnWidth -gt 20) $ws.Range('A1').ColumnWidth
    $m.CutCopyMode = 0; Undo-LikeUser $m; Undo-LikeUser $m
    Check 'typing: paste can still be undone' ($ws.Range('A1').Value2 -eq 'eski') $ws.Range('A1').Value2

    $ws = $m.Worksheets.Add(); Type-In $m 'A1' 'eski'; [void]$ws.Range('A1').Select()
    Add-Type -AssemblyName System.Windows.Forms
    for ($i = 0; $i -lt 10 -and $ws.Range('A1').Value2 -notlike 'Uzunca*'; $i++) { # again when another part took the clipboard
        try { [Windows.Forms.Clipboard]::SetText('Uzunca bir metin buraya geldi'); $m.CommandBars.ExecuteMso('Paste') } catch { }; Start-Sleep 1
    }
    $pasted = $ws.Range('A1').Value2; $w = $ws.Range('A1').ColumnWidth
    Undo-LikeUser $m; if ($ws.Range('A1').Value2 -ne 'eski') { Undo-LikeUser $m } # sized by Excel: the size is a step of its own
    Check 'text pasted from another program is sized and undone' ($pasted -like 'Uzunca*' -and $w -gt 18 -and $ws.Range('A1').Value2 -eq 'eski' -and $ws.Range('A1').ColumnWidth -eq $std) "$pasted $w -> $($ws.Range('A1').Value2)"

    # --- inside a formatted table
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Ürün', 'Adet'), @('Kalem', 5), @('Defter', 7)); [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.Format')
    Type-In $m 'A2' $long
    Check 'typing: grows inside a table' ($ws.Range('A2').WrapText -and $ws.Range('A2').RowHeight -ge 28 -and $ws.Range('A3').RowHeight -eq 18)
    Type-In $m 'A2' "$long $long"
    $tall = $ws.Range('A2').RowHeight; Check 'typing: row grows again' ($tall -ge 55) $tall
    Type-In $m 'A2' 'Kalem'
    Check 'typing: shrinks inside a table' ($ws.Range('A2').RowHeight -eq 18 -and $ws.Range('A2').ColumnWidth -lt 15) "$($ws.Range('A2').RowHeight) $($ws.Range('A2').ColumnWidth)"
}
function Test-Tools($excel) {
    $m = $excel.App; $plain = -4142; $stripe = 0xF9F3EE
    function Said { if ([XlHost]::Messages.Count) { [XlHost]::Messages[[XlHost]::Messages.Count - 1] } }

    # --- stripes and filter arrows
    $ws = $m.ActiveSheet; [void]$ws.Cells.Clear()
    Fill $ws @(@('Kod', 'Fiyat Listesi Tutarı'), @('A', 5), @('B', 7), @('C', 9), @('D', 11), @('Toplam', 32))
    $ws.Range('B3').Interior.Color = 255; $area = $ws.Range('A1:B6'); $before = Look $area
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.Format')
    Check 'stripes on every second row' ($ws.Range('A3').Interior.Color -eq $stripe -and $ws.Range('A5').Interior.Color -eq $stripe -and $ws.Range('A2').Interior.ColorIndex -eq $plain -and $ws.Range('A4').Interior.ColorIndex -eq $plain)
    Check 'stripes keep own fill' ($ws.Range('B3').Interior.Color -eq 255)
    Check 'no filter arrows on a table with a total row' (-not $ws.AutoFilterMode)
    [void]$ws.Rows.Item(3).Delete(); [void]$m.Run('AutomaticFormatting.Format')
    Check 'stripes are set right after a row was deleted' ($ws.Range('A2').Interior.ColorIndex -eq $plain -and $ws.Range('A3').Interior.Color -eq $stripe -and $ws.Range('A4').Interior.ColorIndex -eq $plain -and $ws.Range('A5').Interior.Color -eq $stripe)
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Kod', 'Tutar'), @('A', 5), @('B', 7)); $area = $ws.Range('A1:B3'); $before = Look $area; [void]$ws.Range('A2').Select()
    [void]$m.Run('AutomaticFormatting.Format'); $on = $ws.AutoFilterMode; $indent = $ws.Range('B1').IndentLevel; [void]$ws.Range('A1:B3').AutoFilter(1, 'A'); # with a filter in use
    [void]$m.Run('AutomaticFormatting.Undo')
    Check 'filter arrow does not cover a right-aligned heading' ($indent -eq 2 -and $ws.Range('B1').IndentLevel -eq 0)
    Check 'undo takes off stripes and filter' ($on -and -not $ws.AutoFilterMode -and (Look $area) -eq $before -and -not $ws.Rows.Item(3).Hidden)
    $ws = $m.Worksheets.Add(); $ws.Range('A1:J1').Value2 = 'Baslik'; $ws.Range('A2:J20001').Formula = '=ROW()*COLUMN()'; [void]$ws.Range('A2').Select()
    [void]$m.Run('AutomaticFormatting.Format'); $t = [Diagnostics.Stopwatch]::StartNew(); [void]$m.Run('AutomaticFormatting.Format'); $t.Stop()
    Check 'second format of 200,000 cells under 6 s' ($t.ElapsedMilliseconds -lt 6000 -and $ws.Range('J20001').Interior.Color -eq $stripe) "$($t.ElapsedMilliseconds) ms"

    # --- all sheets, one of them protected, one empty, one hidden, two tables on one
    $book = $m.Workbooks.Add(); $s1 = $book.Worksheets.Item(1); while ($book.Worksheets.Count -lt 5) { [void]$book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count)) }
    $s2, $s3, $s4, $s5 = 2..5 | ForEach-Object { $book.Worksheets.Item($_) }
    Fill $s1 @(@('Ad', 'Tutar'), @('Ali', 5), @('Can', 6), @($null), @('Ürün', 'Adet'), @('Kalem', 1), @('Defter', 2))
    $s2.Range('A1:C1').Value2 = 'Baslik'; $s2.Range('A2:C300').Value2 = 5
    Fill $s3 @(@('Ad', 'Tutar'), @('Ali', 5)); $s3.Protect(); Fill $s4 @(@('Ad', 'Tutar'), @('Ali', 5)); $s4.Visible = 0
    $s1.Activate(); [void]$s1.Range('B2').Select(); $b1 = Look $s1.Range('A1:B7'); $b2 = Look $s2.Range('A1:C4')
    [void]$m.Run('AutomaticFormatting.FormatAll'); $blue = 0x784E1F
    Check 'all sheets: asks first and names the skipped one' ((Said) -match '2 sayfada 3 tablo' -and (Said) -match "$($s3.Name): Sayfa korumal") (Said)
    Check 'all sheets: every table formatted' ($s1.Range('A1').Interior.Color -eq $blue -and $s1.Range('A5').Interior.Color -eq $blue -and $s2.Range('A1').Interior.Color -eq $blue)
    Check 'all sheets: protected and hidden left alone' ($s3.Range('A1').Interior.ColorIndex -eq $plain -and $s4.Range('A1').Interior.ColorIndex -eq $plain)
    Check 'all sheets: user stays where he was' ($m.ActiveSheet.Name -eq $s1.Name -and $m.Selection.Address($false, $false) -eq 'B2')
    Undo-LikeUser $m
    Check 'all sheets: one undo takes everything back' ((Look $s1.Range('A1:B7')) -eq $b1 -and (Look $s2.Range('A1:C4')) -eq $b2 -and -not $s1.AutoFilterMode -and -not $s2.AutoFilterMode)

    # --- printing
    $s1.Activate(); $s2.Activate(); [void]$s2.Range('A2').Select(); $p = $s2.PageSetup; $zoom = $p.Zoom
    $t = [Diagnostics.Stopwatch]::StartNew(); [void]$m.Run('AutomaticFormatting.PreparePrint'); $t.Stop()
    Check 'print: one page wide, header on each, page number' ($p.Zoom -eq $false -and $p.FitToPagesWide -eq 1 -and $p.FitToPagesTall -eq $false -and $p.PrintTitleRows -eq '$1:$1' -and $p.CenterFooter -eq '&P / &N' -and $p.Orientation -eq 1) "$($p.PrintTitleRows) $($p.CenterFooter) $($t.ElapsedMilliseconds) ms $(Said)"
    Undo-LikeUser $m
    Check 'print: undo' ($p.Zoom -eq $zoom -and $p.PrintTitleRows -eq '' -and $p.CenterFooter -eq '') "zoom $($p.Zoom) '$($p.PrintTitleRows)' '$($p.CenterFooter)'"

    # --- duplicates
    $ws = $book.Worksheets.Add(); Fill $ws @(@('Stok Kodu', 'Adet'), @('A1', 5), @('a1', 5), @('B2', 6), @($null, 6), @($null, 7), @('C3', 8), @('Toplam', 37))
    [void]$ws.Range('A3').Select(); [void]$m.Run('AutomaticFormatting.ShowDuplicates')
    $shown = 2..8 | Where-Object { $ws.Cells.Item($_, 1).DisplayFormat.Interior.ColorIndex -ne $plain }
    Check 'duplicates: colored' ("$shown" -eq '2 3' -and (Said) -match '"Stok Kodu" sütununda 2 hücre') "$shown $(Said)"
    [void]$m.Run('AutomaticFormatting.ShowDuplicates'); Check 'duplicates: second press takes the color off' ($ws.Cells.FormatConditions.Count -eq 0)
    Undo-LikeUser $m; $back = $ws.Cells.FormatConditions.Count; Undo-LikeUser $m
    Check 'duplicates: undo of both' ($back -eq 1 -and $ws.Cells.FormatConditions.Count -eq 0) $back
    $ws.Range('A3').Value2 = 'D4'; [void]$ws.Range('A3').Select(); [void]$m.Run('AutomaticFormatting.ShowDuplicates')
    Check 'duplicates: says when there are none' ((Said) -match 'tekrar eden de' -and $ws.Cells.FormatConditions.Count -eq 0)

    # --- numbers that arrived as text
    $d = $m.International(3); $k = $m.International(4)
    $ws = $book.Worksheets.Add(); $ws.Range('A1:E4').NumberFormat = '@'
    $rows = @(@('Stok Kodu', 'Tutar', 'Ad', 'Karışık', 'Boyut'), @('007', "1${k}250${d}50", ' Kalem ', '12', ' 1-2 '), @('12', "75", 'Defter', '007', '3-4'), @('13', " 8${d}5 ", ' =1+1 ', '5', '5-6'))
    for ($r = 0; $r -lt 4; $r++) { for ($c = 0; $c -lt 5; $c++) { $ws.Cells.Item($r + 1, $c + 1).Value2 = $rows[$r][$c] } }
    $ws.Range('E1:E4').NumberFormat = $m.International(26); $ws.Range('F1').Value2 = 'Hesap'; $ws.Range('F2:F4').Formula = '="5"'
    $old = ($ws.Range('A1:F4').Cells | ForEach-Object { "$($_.Value2)/$($_.Value2.GetType().Name)/$($_.NumberFormat)/$($_.HorizontalAlignment)" }) -join '|'
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.FixTexts')
    Check 'fix: numbers' ($ws.Range('B2').Value2 -is [double] -and $ws.Range('B2').Value2 -eq 1250.5 -and $ws.Range('B3').Value2 -eq 75 -and $ws.Range('B4').Value2 -eq 8.5 -and $ws.Range('B3').Text -eq '75') "$($ws.Range('B3').Text) $(Said)"
    Check 'fix: codes stay text' ($ws.Range('A2').Value2 -is [string] -and $ws.Range('A2').Value2 -eq '007' -and $ws.Range('A3').Value2 -is [string] -and $ws.Range('D2').Value2 -is [string] -and $ws.Range('D3').Value2 -eq '007')
    Check 'fix: spaces gone, texts stay texts' ($ws.Range('C2').Value2 -eq 'Kalem' -and $ws.Range('C4').Value2 -eq '=1+1' -and -not $ws.Range('C4').HasFormula -and $ws.Range('E2').Value2 -is [string] -and $ws.Range('E2').Value2 -eq '1-2') "$($ws.Range('C4').Value2) $($ws.Range('E2').Value2)"
    Check 'fix: formulas untouched' ($ws.Range('F2').Formula -eq '="5"')
    Undo-LikeUser $m
    $now = ($ws.Range('A1:F4').Cells | ForEach-Object { "$($_.Value2)/$($_.Value2.GetType().Name)/$($_.NumberFormat)/$($_.HorizontalAlignment)" }) -join '|'
    Check 'fix: undo' ($now -eq $old) $(if ($now -ne $old) { "`n$old`n$now" })
}
function Said { if ([XlHost]::Messages.Count) { [XlHost]::Messages[[XlHost]::Messages.Count - 1] } }
function Cells-Of($range) { ($range.Cells | ForEach-Object { "$($_.Formula)/$($_.NumberFormat)/$($_.HorizontalAlignment)" }) -join '|' }
function Test-Lists($m) {
    $plain = -4142; $amount = "#$($m.International(4))##0$($m.International(3))00"
    # --- total row: under a formatted table with a filter, with a code, a unit price and a date column
    $ws = $m.ActiveSheet; [void]$ws.Cells.Clear()
    Fill $ws @(@('Stok Kodu', 'Marka', 'Adet', 'Birim Fiyat', 'Tutar', 'Tarih'), @(101, 'x', 5, 10, 50, 46143), @(102, 'y', 7, 10, 70, 46144), @(103, 'x', 9, 10, 9999999, 46145))
    $ws.Range('F2:F4').NumberFormatLocal = 'gg.aa.yyyy'; $ws.Range('E2:E4').NumberFormatLocal = $amount
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.Format'); $area = $ws.Range('A1:F5'); $before = Look $area; $cells = Cells-Of $area
    [void]$m.Run('AutomaticFormatting.AddTotal')
    Check 'total: sums amounts only' ($ws.Range('A5').Value2 -eq 'Toplam' -and $ws.Range('C5').Value2 -eq 21 -and $ws.Range('E5').Value2 -eq 10000119 -and $null -eq $ws.Range('D5').Value2 -and $null -eq $ws.Range('F5').Value2) (Said)
    Check 'total: look' ($ws.Range('A5').Font.Bold -and $ws.Range('A5').Borders.Item(8).Weight -eq -4138 -and $ws.Range('E5').Text -notlike '*#*' -and $ws.Range('E5').NumberFormat -eq $ws.Range('E4').NumberFormat) "$($ws.Range('E5').Text) $($ws.Range('E5').NumberFormat) $($ws.Range('E4').NumberFormat) $($ws.Range('A5').Borders.Item(8).Weight)"
    [void]$ws.Range('A1').AutoFilter(2, 'x')
    Check 'total: follows the filter and stays in view' ($ws.Range('C5').Value2 -eq 14 -and -not $ws.Rows.Item(5).Hidden -and $ws.Rows.Item(3).Hidden) $ws.Range('C5').Value2
    $ws.ShowAllData(); [void]$m.Run('AutomaticFormatting.AddTotal'); Check 'total: not twice' ((Said) -match 'zaten var' -and $null -eq $ws.Range('A6').Value2)
    [void]$m.Run('AutomaticFormatting.Undo'); Check 'total: undo' ((Look $area) -eq $before -and (Cells-Of $area) -eq $cells) (Compare-Object ($before -split "`n") ((Look $area) -split "`n") | Out-String)
    [void]$m.Run('AutomaticFormatting.Undo'); Check 'total: the formatting before it can be undone too' ($ws.Range('A1').Interior.ColorIndex -eq $plain)
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Ürün', 'Adet'), @('Kalem', 5), @('Defter', 7)); $list = $ws.ListObjects.Add(1, $ws.Range('A1:B3'), $null, 1)
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.AddTotal')
    Check 'total: Excel table' ($list.ShowTotals -and $ws.Range('B4').Value2 -eq 12 -and $ws.Range('A4').Value2 -eq 'Toplam') $ws.Range('B4').Value2
    Undo-LikeUser $m; Check 'total: undo in an Excel table' (-not $list.ShowTotals -and $null -eq $ws.Range('B4').Value2)

    # --- delete duplicates: codes as text, a formula column, a total under it, a sum on another sheet, a list below
    $ws = $m.Worksheets.Add(); $ws.Range('A2:A7').NumberFormat = '@'
    $ws.Range('A1:D1').Value2 = [object[]]('Kod', 'Ad', 'Adet', 'Çift')
    $rows = @(@('007', 'Kalem', 1), @('8', 'Defter', 2), @('007', 'Kalem', 1), @('9', 'Silgi', 3), @('8', 'Başka ad', 4), @($null, 'Kodsuz', 5))
    for ($r = 0; $r -lt 6; $r++) { for ($c = 0; $c -lt 3; $c++) { if ($null -ne $rows[$r][$c]) { $ws.Cells.Item($r + 2, $c + 1).Formula = [string]$rows[$r][$c] } }; $ws.Cells.Item($r + 2, 4).Formula = "=C$($r + 2)*2" }
    $ws.Range('A8').Value2 = 'Toplam'; $ws.Range('C8').Formula = '=SUM(C2:C7)'; $ws.Range('A11').Value2 = 'alt'; $ws.Range('F4').Value2 = 'yan'
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.Format'); $ws.Rows.Item(5).RowHeight = 40; $ws.Range('B6').Interior.Color = 255
    $o = $m.Worksheets.Add(); $o.Range('A1').Formula = "=SUM('$($ws.Name)'!C4:C6)"; $o.Range('A2').Formula = "='$($ws.Name)'!C6"; $ws.Activate()
    $area = $ws.Range('A1:F11'); $before = Look $area; $cells = Cells-Of $area; [void]$ws.Range('A4').Select()
    [void]$m.Run('AutomaticFormatting.DeleteDuplicates')
    $asked = [XlHost]::Messages[[XlHost]::Messages.Count - 2]
    Check 'delete duplicates: asks, and warns about a different row' ($asked -match '2 satır silinecek' -and $asked -match '1 tanesinde') $asked
    Check 'delete duplicates: first ones and rows without a code stay' ($ws.Range('A2').Value2 -eq '007' -and $ws.Range('A2').Value2 -is [string] -and $ws.Range('A3').Value2 -eq '8' -and $ws.Range('A4').Value2 -eq '9' -and $ws.Range('B5').Value2 -eq 'Kodsuz' -and $ws.Range('C6').Value2 -eq 11 -and $ws.Range('D4').Value2 -eq 6)
    Check 'delete duplicates: heights move along, side column stays' ($ws.Rows.Item(4).RowHeight -eq 40 -and $ws.Range('F4').Value2 -eq 'yan' -and $ws.Range('A9').Value2 -eq 'alt') $ws.Rows.Item(4).RowHeight
    Undo-LikeUser $m
    Check 'delete duplicates: undo brings all back' ((Cells-Of $area) -eq $cells -and $ws.Range('C8').Value2 -eq 16 -and $ws.Range('A4').Value2 -is [string]) $(if ((Cells-Of $area) -ne $cells) { "`n$cells`n$(Cells-Of $area)" })
    Check 'delete duplicates: undo brings the look back' ((Look $area) -eq $before) $(if ((Look $area) -ne $before) { "`n$before`n--`n$(Look $area)" })
    Check 'delete duplicates: undo mends formulas on another sheet' ($o.Range('A1').Value2 -eq 8 -and $o.Range('A2').Value2 -eq 4) "$($o.Range('A1').Formula) $($o.Range('A2').Formula)"
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Kod', 'Adet'), @('a', 1), @('b', 2), @('b', 2), @('a', 1)); $list = $ws.ListObjects.Add(1, $ws.Range('A1:B5'), $null, 1); $cells = Cells-Of $ws.Range('A1:B6')
    [void]$ws.Range('A2').Select(); [void]$m.Run('AutomaticFormatting.DeleteDuplicates'); $left = $list.ListRows.Count; Undo-LikeUser $m
    Check 'delete duplicates: Excel table' ($left -eq 2 -and $list.ListRows.Count -eq 4 -and (Cells-Of $ws.Range('A1:B6')) -eq $cells) "$left $($list.ListRows.Count)"
    $ws = $m.Worksheets.Add(); $ws.Range('A1:C1').Value2 = 'Baslik'; $ws.Range('A2:C20001').Formula = '=MOD(ROW(),7000)'; $ws.Range('A2:C20001').Value2 = $ws.Range('A2:C20001').Value2
    [void]$ws.Range('A2').Select(); $t = [Diagnostics.Stopwatch]::StartNew(); [void]$m.Run('AutomaticFormatting.DeleteDuplicates'); $t.Stop()
    Check 'delete duplicates: 13,000 rows under 8 s' ($t.ElapsedMilliseconds -lt 8000 -and $ws.UsedRange.Rows.Count -eq 7001) "$($t.ElapsedMilliseconds) ms, $($ws.UsedRange.Rows.Count) rows"

    # --- empty cells
    $ws = $m.Worksheets.Add(); Fill $ws @(@('Kod', 'Marka', 'Adet'), @('a', $null, 1), @($null, ' ', 2), @('c', 'x', $null), @('Toplam', $null, 3)); [void]$ws.Range('A2').Select()
    [void]$m.Run('AutomaticFormatting.ShowBlanks')
    $shown = 2..5 | ForEach-Object { $r = $_; 1..3 | Where-Object { $ws.Cells.Item($r, $_).DisplayFormat.Interior.ColorIndex -ne $plain } | ForEach-Object { "$r,$_" } }
    Check 'blanks: colored and counted, not in the total row' ("$shown" -eq '2,2 3,1 3,2 4,3' -and (Said) -match 'Marka: 2') "$shown $(Said)"
    [void]$m.Run('AutomaticFormatting.ShowBlanks'); $gone = $ws.Cells.FormatConditions.Count; Undo-LikeUser $m; $back = $ws.Cells.FormatConditions.Count; Undo-LikeUser $m
    Check 'blanks: second press, undo of both' ($gone -eq 0 -and $back -eq 1 -and $ws.Cells.FormatConditions.Count -eq 0) "$gone $back"

    # --- dates
    $ws = $m.Worksheets.Add(); $ws.Range('A1:E4').NumberFormat = '@'
    $rows = @(@('Tarih', 'Teslim', 'Karışık', 'Boyut', 'Ay başta'), @('1.5.26', '01/05/2026', '13/05/2026', '1-2', '05/13/2026'), @('2026-12-31', '02/06/2026', '05/13/2026', '3-4', '05/01/2026'), @('3 Mayıs 2026', $null, '01/02/2026', 'x', '12/31/2026'))
    for ($r = 0; $r -lt 4; $r++) { for ($c = 0; $c -lt 5; $c++) { if ($null -ne $rows[$r][$c]) { $ws.Cells.Item($r + 1, $c + 1).Value2 = $rows[$r][$c] } } }
    $ws.Range('A5').NumberFormatLocal = 'g aaaa yyyy'; $ws.Range('A5').Value2 = 46150; $ws.Range('D5').Value2 = 'y'; $cells = Cells-Of $ws.Range('A1:E5')
    [void]$ws.Range('A2').Select(); $n = [XlHost]::Messages.Count; [void]$m.Run('AutomaticFormatting.FixDates')
    Check 'dates: turned into dates that look the same' ((2..5 | ForEach-Object { $ws.Cells.Item($_, 1).Text }) -join ' ' -eq '01.05.2026 31.12.2026 03.05.2026 08.05.2026' -and $ws.Range('A2').Value2 -is [double]) ((2..5 | ForEach-Object { $ws.Cells.Item($_, 1).Text }) -join ' ')
    Check 'dates: asks when day and month can be mixed up' ([XlHost]::Messages[$n] -match 'Teslim' -and $ws.Range('B2').Text -eq '01.05.2026') $ws.Range('B2').Text
    Check 'dates: month first is found out' ($ws.Range('E2').Text -eq '13.05.2026' -and $ws.Range('E3').Text -eq '01.05.2026') $ws.Range('E3').Text
    Check 'dates: a mixed column and other texts are left alone' ($ws.Range('C2').Value2 -eq '13/05/2026' -and $ws.Range('D2').Value2 -eq '1-2' -and (Said) -match 'Karışık') (Said)
    Undo-LikeUser $m; Check 'dates: undo' ((Cells-Of $ws.Range('A1:E5')) -eq $cells -and $ws.Columns.Item(2).ColumnWidth -eq $ws.StandardWidth) "`n$cells`n$(Cells-Of $ws.Range('A1:E5'))"

    # --- compare: two sheets of a new file, then a choice between three
    $book = $m.Workbooks.Add(); $old = $book.Worksheets.Item(1); $old.Name = 'Eski liste'; $new = $book.Worksheets.Add(); $new.Name = 'Yeni liste'
    foreach ($s in $old, $new) { $s.Range('A1:A9').NumberFormat = '@' }
    Fill $old @(@('Stok Kodu', 'Ad', 'Fiyat', 'Eski not'), @('007', 'Kalem', 10, 'a'), @('8', 'Defter', 20, 'b'), @('9', 'Silgi', 30, 'c'), @('9', 'Silgi', 31, 'c'))
    Fill $new @(@('Ad', 'Stok Kodu', 'Fiyat'), @('Kalem', '007', 12.5), @('Silgi', '9', 30), @('Cetvel', '10', 40)); $new.Range('B2').Value2 = "'007"; $new.Range('C2:C4').NumberFormatLocal = $amount
    $m.Workbooks | Where-Object { $_.Name -ne $book.Name } | ForEach-Object { $_.Windows.Item(1).Visible = $false }
    $new.Activate(); [void]$new.Range('A2').Select(); $was = (Cells-Of $old.UsedRange) + (Cells-Of $new.UsedRange); [void]$m.Run('AutomaticFormatting.Compare')
    $r = $m.ActiveSheet; $got = 2..5 | ForEach-Object { $row = $_; (1..4 | ForEach-Object { $r.Cells.Item($row, $_).Text }) -join ';' }
    $d = $m.International(3)
    Check 'compare: differences on a new sheet' ($r.Name -eq 'Karşılaştırma' -and ($got -join '|') -eq "Eski;Kalem;007;10${d}00|Yeni;Kalem;007;12${d}50|Eklendi;Cetvel;10;40${d}00|Silindi;Defter;8;20${d}00") ($got -join '|')
    Check 'compare: changed cell colored, code stays text' ($r.Range('D3').Interior.Color -eq 0x99E6FF -and $r.Range('B3').Interior.Color -ne 0x99E6FF -and $r.Range('C2').Value2 -is [string] -and $r.Range('A4').Interior.Color -eq 0xDCF0D5)
    Check 'compare: counts and notes' ((Said) -match 'Eklenen: 1' -and (Said) -match 'Silinen: 1' -and (Said) -match 'De.i.en: 1' -and (Said) -match '1 satır' -and (Said) -match 'Eski not') (Said)
    Check 'compare: the lists stay as they are' ($was -eq (Cells-Of $old.UsedRange) + (Cells-Of $new.UsedRange))
    Undo-LikeUser $m; Check 'compare: undo removes the sheet' ($book.Worksheets.Count -eq 2 -and $m.ActiveSheet.Name -eq 'Yeni liste')
    $third = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item(2)); Fill $third @(@('Stok Kodu', 'Fiyat'), @('A1', 1)); $new.Activate(); $n = [XlHost]::Messages.Count
    [void]$m.Run('AutomaticFormatting.Compare'); Check 'compare: choice when there are several lists' ([XlHost]::Messages[$n] -eq 'liste' -and $m.ActiveSheet.Name -eq 'Karşılaştırma') ([XlHost]::Messages[$n])

    # --- PDF, next to the saved file
    $file = "$dir\pdf-$PID.xlsx"; $m.DisplayAlerts = $false; $book.SaveAs($file, 51); $m.DisplayAlerts = $true; $new.Activate(); [void]$new.Range('A2').Select(); $pdf = "$dir\pdf-$PID - Yeni liste.pdf"
    $t = [Diagnostics.Stopwatch]::StartNew(); [void]$m.Run('AutomaticFormatting.SavePdf'); $t.Stop()
    Check 'pdf: saved' ((Test-Path -LiteralPath $pdf) -and (Get-Content -LiteralPath $pdf -TotalCount 1) -like '%PDF*') "$($t.ElapsedMilliseconds) ms $(Said)"
    $book.Close($false); Remove-Item -LiteralPath $file, $pdf -ErrorAction SilentlyContinue
    foreach ($b in $m.Workbooks) { if (-not $b.IsAddin) { $b.Windows.Item(1).Visible = $true } }
}
function Test-Paste($m) {
    $long = 'Uzun bir açıklama metni ' * 6; $src = $m.ActiveSheet; [void]$src.Cells.Clear(); $std = $src.StandardWidth
    Fill $src @(@('Kod', 'Stok Adı', 'Tutar', 'Not', 'Uzun'), @('a', 'Mekanik oyuncu klavyesi', 1234567, 'x', $long), @('b', 'Kalem', 5, 'y', 'Orta uzunlukta bir metin yazıldı buraya'))
    $src.Range('C2:C3').NumberFormatLocal = "#$($m.International(4))##0$($m.International(3))00"; $src.Columns.Item(3).ColumnWidth = 20
    function Paste-In($ws, $from, $to) {
        for ($i = 0; $i -lt 10; $i++) { [void]$from.Copy(); $ws.Activate(); [void]$ws.Range($to).Select(); if ($m.CutCopyMode -ne 0) { break }; Start-Sleep -Milliseconds 200 }
        $m.CommandBars.ExecuteMso('Paste'); Start-Sleep 1
    }
    $ws = $m.Worksheets.Add(); $ws.Range('B9').Value2 = 'eski'; Paste-In $ws $src.Range('A1:E3') 'B2'
    $w = 2..6 | ForEach-Object { $ws.Columns.Item($_).ColumnWidth }
    Check 'paste: columns fit' ($w[0] -eq $std -and $w[1] -gt 18 -and $ws.Range('D3').Text -notlike '*#*' -and $w[3] -eq $std) "$w $($ws.Range('D3').Text)"
    Check 'paste: selection and copy mode stay' ($m.Selection.Address($false, $false) -eq 'B2:F4' -and $m.CutCopyMode -eq 1) "$($m.Selection.Address($false, $false)) $($m.CutCopyMode)"
    [void]$ws.Range('B12').Select(); $m.CommandBars.ExecuteMso('Paste'); Start-Sleep 1; Check 'paste: the same copy can be pasted again' ($ws.Range('C13').Value2 -like 'Mekanik*')
    $m.CutCopyMode = 0; for ($i = 0; $i -lt 12 -and (Undo-Count $m) -gt 0; $i++) { Undo-LikeUser $m }
    Check 'paste: undone completely' ($null -eq $ws.Range('C3').Value2 -and $ws.Columns.Item(3).ColumnWidth -eq $std -and $ws.Range('B9').Value2 -eq 'eski') "$i steps $($ws.Columns.Item(3).ColumnWidth)"
    # from another program
    $ws = $m.Worksheets.Add(); [void]$ws.Range('A1').Select(); Add-Type -AssemblyName System.Windows.Forms
    for ($i = 0; $i -lt 10 -and $ws.Range('A1').Value2 -ne 'Not'; $i++) { try { [Windows.Forms.Clipboard]::SetText("Not`tAd`r`n$long`tAli`r`nOrta uzunlukta bir metin yazıldı buraya`tCan"); $m.CommandBars.ExecuteMso('Paste') } catch { }; Start-Sleep 1 }
    Check 'paste: long text wrapped at a usual width' ($ws.Columns.Item(1).ColumnWidth -gt 25 -and $ws.Columns.Item(1).ColumnWidth -le 52 -and $ws.Range('A2').WrapText -and $ws.Range('A2').RowHeight -ge 28 -and $ws.Range('A2').RowHeight -lt 120) "$($ws.Columns.Item(1).ColumnWidth) $($ws.Range('A2').RowHeight)"
    for ($i = 0; $i -lt 6 -and (Undo-Count $m) -gt 0; $i++) { Undo-LikeUser $m }; Check 'paste: wrapping undone too' ($null -eq $ws.Range('A2').Value2 -and $ws.Range('A2').WrapText -eq $false -and $ws.Columns.Item(1).ColumnWidth -eq $std) "$i steps"
    $ws = $m.Worksheets.Add(); $ws.Range('A5').Value2 = 'x'; $ws.Columns.Item(1).ColumnWidth = 40; Paste-In $ws $src.Range('A1:A3') 'A1'
    Check 'paste: a wide column is not narrowed' ($ws.Columns.Item(1).ColumnWidth -eq 40)
    $ws = $m.Worksheets.Add(); $m.CutCopyMode = 0; $ws.Range('A1').Value2 = 'Makronun yazdığı uzunca bir metin'; $ws.Range('A2:A3').Value2 = 'Makronun yazdığı uzunca bir metin'; Start-Sleep 1
    Check 'paste: cells filled by a macro are left alone' ($ws.Columns.Item(1).ColumnWidth -eq $std)
    $src.Range('A5').Value2 = 'baslik'; $src.Range('A6:D20005').Formula = '=REPT("abc ",MOD(ROW(),9)+1)'; $src.Range('A6:D20005').Value2 = $src.Range('A6:D20005').Value2
    $ws = $m.Worksheets.Add(); $t = [Diagnostics.Stopwatch]::StartNew(); Paste-In $ws $src.Range('A5:D20005') 'A1'; for ($i = 0; $i -lt 50 -and $ws.Columns.Item(4).ColumnWidth -eq $std; $i++) { Start-Sleep -Milliseconds 100 }; $t.Stop()
    Check 'paste: 80,000 cells under 5 s' ($ws.Columns.Item(4).ColumnWidth -gt 25 -and $t.ElapsedMilliseconds -lt 5000) "$($t.ElapsedMilliseconds) ms width $($ws.Columns.Item(4).ColumnWidth)"
    $m.CutCopyMode = 0
}
$excel = $null
try {
    # A new name each time: Excel refuses a file that was open when an earlier test run was killed.
    Set-Content "$dir\$Part-$PID.csv" 'x' -Encoding ascii
    $excel = Start-RealExcel "$dir\$Part-$PID.csv"
    [XlHost]::AnswerMessages($excel.Process.Id)
    # The add-in reads its settings when it loads; only one part at a time may set them.
    $mutex = New-Object Threading.Mutex $false, 'AutomaticFormattingTest'
    [void]$mutex.WaitOne()
    $old = $null; if (Test-Path $key) { $old = Get-ItemProperty $key }
    try {
        New-Item $key -Force | Out-Null
        Set-ItemProperty $key Auto ([int]($Part -eq 'auto')) -Type DWord
        Set-ItemProperty $key Resize ([int]($Part -in 'typing', 'paste')) -Type DWord
        $others = @($excel.Process.Modules | Where-Object { $_.FileName -like '*.xll' }).Count
    Check 'no other add-in loaded' ($others -eq 0) $others
    Check 'load' $excel.App.RegisterXLL("$xll")
        Start-Sleep 1
    }
    finally {
        Remove-Item $key -Recurse
        if ($old) { New-Item $key | Out-Null; foreach ($p in $old.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' }) { Set-ItemProperty $key $p.Name $p.Value } }
        $mutex.ReleaseMutex()
    }
    switch ($Part) { 'manual' { Test-Manual $excel.App } 'auto' { Test-Auto $excel.App } 'typing' { Test-Typing $excel.App } 'tools' { Test-Tools $excel } 'lists' { Test-Lists $excel.App } 'paste' { Test-Paste $excel.App } }
}
catch { $script:failed++; "ERROR $($_ | Out-String)" }
finally {
    if ($excel) {
        foreach ($book in $excel.App.Workbooks) { $book.Saved = $true } # no question about saving when it closes
        "excel $($excel.Process.Id) $($excel.App.Hwnd) failed $script:failed"
    }
}
