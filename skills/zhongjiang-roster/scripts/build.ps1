# 用 Excel 產生名冊。來源檔不會被改。用法見 SKILL.md。
param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Plan, [Parameter(Mandatory)][string]$Out,
      [string]$Dorm, [string]$Log, [switch]$NewDay, [string]$Unit)
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $Out) { throw "輸出檔已存在：$Out" }
$p = Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
$white = 16777215; $thin = 2; $medium = -4138
function Set-Padded($cell, [string]$text, [string]$pad) {
    $cell.Value2 = $text + $pad
    $cell.Characters(1, $text.Length).Font.Color = 0
    if ($pad) { $cell.Characters($text.Length + 1, $pad.Length).Font.Color = $white }
}
function Set-Dotted($cell, [string]$text, $dots) {
    $cell.Value2 = $text; $cell.Font.Color = 0; $cell.Font.Size = 20
    foreach ($w in $dots) { $f = $cell.Characters([int]$w[0], [int]$w[1]).Font; $f.Size = [double]$w[2]; $f.Color = $white }
}
function Get-TotalRow($s) { for ($r = 3; $r -le 60; $r++) { if ([string]$s.Cells.Item($r, 1).Value2 -like '共計*') { return $r } }; throw "$($s.Name) 找不到共計列" }
function Set-Line($range, [int]$edge, [int]$weight) { $b = $range.Borders.Item($edge); $b.LineStyle = 1; $b.Weight = $weight }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
try {
    $wb = $x.Workbooks.Open((Resolve-Path -LiteralPath $Source).Path, 0, $true)
    $old = @($wb.Worksheets | Where-Object { $_.Name.Trim() -like '中獎*' } | ForEach-Object { $_.Name })
    # 母版：挑共計、簽章、批示三列連續的那張（舊檔有缺列的），縮成只剩一列內容
    $pick = $null
    foreach ($o in $old) {
        $s = $wb.Worksheets.Item($o)
        for ($r = 4; $r -le 60 -and -not $pick; $r++) {
            if ([string]$s.Cells.Item($r, 1).Value2 -like '共計*' -and [string]$s.Cells.Item($r + 1, 1).Value2 -like '*實習班部*' -and [string]$s.Cells.Item($r + 2, 1).Value2 -like '*批*示*') { $pick = $o }
        }
    }
    if (-not $pick) { throw '來源檔沒有一張表有完整的共計、簽章、批示，換一個來源檔' }
    $wb.Worksheets.Item($pick).Copy($wb.Worksheets.Item(1)); $m = $wb.Worksheets.Item(1); $m.Name = 'tmp_master'
    $t = Get-TotalRow $m
    [void]$m.Range("A3:G$($t-1)").UnMerge()
    if ($t -gt 4) { [void]$m.Range("4:$($t-1)").EntireRow.Delete() }
    [void]$m.Range('A3:G3').ClearContents(); $m.Rows.Item(3).RowHeight = 75
    $m.Range('A3:G3').Font.Size = 20; $m.Range('A3:G3').Font.Color = 0; $m.Range('G3').HorizontalAlignment = -4117
    $title = [regex]::Replace([string]$m.Range('A1').Value2, '\d{3}年\d{1,2}月\d{1,2}日', $p.title)
    if ($title -notlike "*$($p.title)*") { throw '標題找不到日期' }
    if ($Unit) { $title = $title.Replace('第○中隊', $Unit) }   # 空白範本的標題寫「第○中隊」
    $m.Range('A1').Value2 = $title
    $k = 0
    foreach ($pg in $p.pages) {
        $k++; $m.Copy($m); $s = $wb.Worksheets.Item($m.Index - 1); $s.Name = "tmp_$k"
        $s.Columns.Item(4).ColumnWidth = 123.875   # 事由欄放寬，長句才不會在列印時換行（roster.py 的 WIDTH 跟著這個寬度）
        $n = 0; foreach ($q in $pg) { $n += $q.rows.Count }
        if ($n -gt 1) { [void]$s.Range('3:3').EntireRow.Copy(); [void]$s.Range("4:$($n+2)").EntireRow.Insert(-4121) }
        $r = 3; $i = 0
        foreach ($q in $pg) {
            $i++; $r0 = $r
            $s.Cells.Item($r, 1).Value2 = [double]$i; $s.Cells.Item($r, 2).Value2 = [double]$q.id
            $s.Cells.Item($r, 3).Value2 = [string]$q.name; $d = ([string]$q.name).IndexOf('。')
            if ($d -ge 0) { $s.Cells.Item($r, 3).Characters($d + 1, 1).Font.Color = $white }
            foreach ($e in $q.rows) {
                Set-Dotted $s.Cells.Item($r, 4) $e.d $e.dots; Set-Padded $s.Cells.Item($r, 5) $e.e $e.epad
                $s.Cells.Item($r, 6).Value2 = [string]$e.f; $s.Rows.Item($r).RowHeight = 75; $r++
            }
            if ($r - $r0 -gt 1) { foreach ($c in 'A', 'B', 'C') { [void]$s.Range("$c${r0}:$c$($r-1)").Merge() } }
        }
        $t = $r; $L = $r - 1
        # 框線：內部全細線，外框與整列合併列的右側粗線
        $b = $s.Range("A3:G$L"); foreach ($e in 8, 9, 11) { Set-Line $b $e $thin }; if ($L -gt 3) { Set-Line $b 12 $thin }
        foreach ($e in 7, 10) { Set-Line $b $e $medium }
        foreach ($q in 1, $t, ($t + 1), ($t + 2), ($t + 3)) { Set-Line $s.Range("A${q}:G${q}") 10 $medium }
        # 備註：同一人相鄰且相同就合併
        $r = 3
        foreach ($q in $pg) {
            $j = 0
            while ($j -lt $q.rows.Count) {
                $g = [string]$q.rows[$j].g; $z = $j
                while ($g -ne '' -and $z + 1 -lt $q.rows.Count -and [string]$q.rows[$z + 1].g -eq $g) { $z++ }
                if ($g -ne '') {
                    $a = $s.Range("G$($r+$j):G$($r+$z)"); if ($z -gt $j) { [void]$a.Merge() }
                    $a.Cells.Item(1, 1).Value2 = $g; $a.Font.Size = 16; $a.HorizontalAlignment = -4108
                }
                $j = $z + 1
            }
            $r += $q.rows.Count
        }
        $s.Cells.Item($t, 1).Value2 = "共計$($pg.Count)員"
        $s.PageSetup.PrintArea = "A1:H$($t+3)"
    }
    foreach ($o in $old) { [void]$wb.Worksheets.Item($o).Delete() }; [void]$m.Delete()
    for ($i = $k; $i -ge 1; $i--) {
        $s = $wb.Worksheets.Item("tmp_$i"); $s.Name = $(if ($i -eq 1) { '中獎  ' } else { "中獎   ($i)" })
        if ($s.Index -ne 1) { $s.Move($wb.Worksheets.Item(1)) }
        $s.Activate(); $x.ActiveWindow.View = 2; $x.ActiveWindow.Zoom = 60; $x.ActiveWindow.ScrollRow = 1; [void]$s.Range('A1').Select()
    }
    if ($Dorm) {
        $nd = $x.Workbooks.Open((Resolve-Path -LiteralPath $Dorm).Path, 0, $true); $o = $wb.Worksheets.Item('寢室表')
        $nd.Worksheets.Item('寢室表').Copy($o); $new = $wb.Worksheets.Item($o.Index - 1); [void]$o.Delete(); $new.Name = '寢室表'; $nd.Close($false)
    }
    if ($Log) {
        $j = Get-Content -LiteralPath $Log -Raw -Encoding UTF8 | ConvertFrom-Json; $g = $null
        foreach ($w in $wb.Worksheets) { if ($w.Name -in 'AI Log', 'Claude Log') { $g = $w } }   # 舊名冊叫 Claude Log
        if (-not $g) {
            $g = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($k)); $g.Name = 'AI Log'
            $h = 'Turn #', 'Date', 'User Request', 'Action Taken', 'Details', 'Outcome'; for ($c = 0; $c -lt 6; $c++) { $g.Cells.Item(1, $c + 1).Value2 = $h[$c] }
        }
        if ($NewDay) { [void]$g.Range('A2:F200').ClearContents() }
        $r = 2; while ($null -ne $g.Cells.Item($r, 1).Value2) { $r++ }
        $g.Cells.Item($r, 1).Value2 = [double]($r - 1); $g.Cells.Item($r, 2).NumberFormat = '@'; $g.Cells.Item($r, 2).Value2 = [string]$p.iso
        $c = 3; foreach ($v in $j) { $g.Cells.Item($r, $c).Value2 = [string]$v; $g.Cells.Item($r, $c).WrapText = $true; $c++ }
    }
    # 檢查：在 Excel 裡看顏色、行數、框線；列高用副本量，免得改到成品
    $bad = @(); $rows = 0
    for ($i = 1; $i -le $k; $i++) {
        $s = $wb.Worksheets.Item($i); $t = Get-TotalRow $s
        for ($r = 1; $r -le $t + 3; $r++) { if ($s.Cells.Item($r, 7).MergeArea.Borders.Item(10).Weight -ne $medium) { $bad += "$i 右框 $r" } }
        for ($r = 3; $r -lt $t; $r++) {
            $rows++
            foreach ($c in 4, 5) {
                $q = $s.Cells.Item($r, $c); $v = [string]$q.Value2
                if ($v.Split([char]10).Count -ne 2 -or $q.Characters($v.Length, 1).Font.Color -ne $white -or $q.Characters(1, 1).Font.Color -ne 0) { $bad += "$i 補點 $r/$c" }
            }
            foreach ($c in 1, 2, 3, 4, 5, 6, 7) { foreach ($e in 8, 9) { if ($s.Cells.Item($r, $c).MergeArea.Borders.Item($e).LineStyle -ne 1) { $bad += "$i 橫線 $r/$c" } } }
        }
        if ($s.PageSetup.Zoom -ne $false -or $s.PageSetup.FitToPagesTall -ne 1) { $bad += "$i 不是一頁" }
    }
    if ($bad) { throw "格式檢查不過：$(($bad | Select-Object -First 10) -join '、')" }
    $wb.Worksheets.Item(1).Activate(); $wb.SaveAs($Out, 51)
    for ($i = 1; $i -le $k; $i++) {
        $s = $wb.Worksheets.Item($i); $t = Get-TotalRow $s
        for ($r = 3; $r -lt $t; $r++) { [void]$s.Rows.Item($r).AutoFit(); if ($s.Rows.Item($r).RowHeight -gt 60) { $bad += "$i 第${r}列超過兩行" } }
    }
    $wb.Close($false)
    if ($bad) { Remove-Item -LiteralPath $Out -Confirm:$false; throw ($bad -join '、') }
    "完成 $k 張、$rows 項，格式檢查通過：$Out"
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
