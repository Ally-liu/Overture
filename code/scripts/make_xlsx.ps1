# make_xlsx.ps1 - builds formatted XLSX from rules JSON and corpus CSV.
# ASCII-only script: all Chinese content comes from the data files (JSON/CSV read as UTF-8).
param(
    [string]$RulesJsonPath,
    [string]$CorpusCsvPath,
    [string]$RulesXlsxPath,
    [string]$CorpusXlsxPath
)
$ErrorActionPreference = "Stop"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# ---------- load data ----------
$rulesText = [System.IO.File]::ReadAllText($RulesJsonPath, $utf8NoBom)
$data = $rulesText | ConvertFrom-Json
$rules = @($data.rules)
$headers = @($data.meta.export_columns)
$sheetName = [string]$data.meta.sheet_name
$corpusSheetName = [string]$data.meta.corpus_sheet_name
$riskColorMap = $data.meta.risk_colors

$corpusText = [System.IO.File]::ReadAllText($CorpusCsvPath, $utf8NoBom)
$corpus = @($corpusText | ConvertFrom-Csv)
$corpusHeaders = @($corpus[0].PSObject.Properties.Name)

Write-Output ("Loaded rules: " + $rules.Count + "; corpus rows: " + $corpus.Count)

# ---------- colors (RGB -> OLE color) ----------
$redFill    = 204 + 204 * 256 + 255 * 65536   # light red
$yellowFill = 204 + 255 * 256 + 255 * 65536   # light yellow
$greyFill   = 238 + 238 * 256 + 238 * 65536   # header grey

function Write-Sheet($ws, $cols, $rowsData) {
    for ($i = 0; $i -lt $cols.Count; $i++) {
        $cell = $ws.Cells.Item(1, $i + 1)
        $cell.Value2 = [string]$cols[$i]
        $cell.Font.Bold = $true
        $cell.Interior.Color = $greyFill
    }
    $r = 1
    foreach ($rowVals in $rowsData) {
        $r++
        for ($i = 0; $i -lt $cols.Count; $i++) {
            if ($i -lt $rowVals.Count) {
                $ws.Cells.Item($r, $i + 1) = [string]$rowVals[$i]
            }
        }
    }
    # layout: autofit then cap widths, wrap text
    $used = $ws.UsedRange
    $used.Columns.AutoFit() | Out-Null
    for ($i = 1; $i -le $cols.Count; $i++) {
        $col = $ws.Columns.Item($i)
        if ($col.ColumnWidth -gt 45) { $col.ColumnWidth = 45 }
    }
    $body = $ws.Range($ws.Cells(2, 1), $ws.Cells($r, $cols.Count))
    $body.WrapText = $true
    $body.Rows.AutoFit() | Out-Null
    $ws.Rows.Item(1).RowHeight = 22
    try {
        $ws.Activate()
        $excel.ActiveWindow.SplitRow = 1
        $excel.ActiveWindow.FreezePanes = $true
    } catch { }
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    # ===== rules workbook =====
    $wb = $excel.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = $sheetName
    $rowsData = @()
    foreach ($rule in $rules) {
        $vals = @()
        foreach ($h in $headers) { $vals += [string]$rule.$h }
        $rowsData += , $vals
    }
    Write-Sheet $ws $headers $rowsData
    # color the risk-level column
    $riskCol0 = [array]::IndexOf($headers, [string]$data.meta.risk_header)   # 0-based
    if ($riskCol0 -ge 0) {
        $r = 1
        foreach ($rule in $rules) {
            $r++
            $riskVal = [string]$rule.($headers[$riskCol0])
            $mapped = $null
            foreach ($p in $riskColorMap.PSObject.Properties) {
                if ($riskVal.StartsWith($p.Name)) { $mapped = $p.Value; break }
            }
            if ($mapped -eq "red")    { $ws.Cells.Item($r, $riskCol0 + 1).Interior.Color = $redFill }
            if ($mapped -eq "yellow") { $ws.Cells.Item($r, $riskCol0 + 1).Interior.Color = $yellowFill }
        }
    }
    $wb.SaveAs($RulesXlsxPath, 51)
    $wb.Close($false)
    Write-Output ("Saved: " + $RulesXlsxPath)

    # ===== corpus workbook =====
    $wb2 = $excel.Workbooks.Add()
    while ($wb2.Worksheets.Count -gt 1) { $wb2.Worksheets.Item($wb2.Worksheets.Count).Delete() }
    $ws2 = $wb2.Worksheets.Item(1)
    $ws2.Name = $corpusSheetName
    $rows2 = @()
    foreach ($row in $corpus) {
        $vals = @()
        foreach ($h in $corpusHeaders) { $vals += [string]$row.$h }
        $rows2 += , $vals
    }
    Write-Sheet $ws2 $corpusHeaders $rows2
    $wb2.SaveAs($CorpusXlsxPath, 51)
    $wb2.Close($false)
    Write-Output ("Saved: " + $CorpusXlsxPath)
} finally {
    $excel.Quit()
    [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel)
}
Write-Output "DONE"
