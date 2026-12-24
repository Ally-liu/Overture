# verify_xlsx.ps1 - ASCII-only; dumps a few cells from the two xlsx files to a UTF-8 text file
param(
    [string]$RulesXlsxPath,
    [string]$CorpusXlsxPath,
    [string]$OutTxtPath
)
$out = New-Object System.Collections.Generic.List[string]
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $wb = $excel.Workbooks.Open($RulesXlsxPath, 0, $true)
    $ws = $wb.Worksheets.Item(1)
    $out.Add("=== RULES SHEET: " + $ws.Name + " | UsedRange rows=" + $ws.UsedRange.Rows.Count + " cols=" + $ws.UsedRange.Columns.Count)
    for ($c = 1; $c -le 10; $c++) { $out.Add("HEADER" + $c + ": " + [string]$ws.Cells.Item(1, $c).Value2) }
    for ($r = 2; $r -le 4; $r++) {
        $out.Add("ROW" + $r + " [ID=" + [string]$ws.Cells.Item($r, 1).Value2 + "] NAME=" + [string]$ws.Cells.Item($r, 2).Value2)
        $out.Add("  RISK=" + [string]$ws.Cells.Item($r, 6).Value2 + " | FILL=" + [string]$ws.Cells.Item($r, 6).Interior.Color)
        $out.Add("  SRC=" + [string]$ws.Cells.Item($r, 7).Value2)
    }
    $wb.Close($false)

    $wb2 = $excel.Workbooks.Open($CorpusXlsxPath, 0, $true)
    $ws2 = $wb2.Worksheets.Item(1)
    $out.Add("")
    $out.Add("=== CORPUS SHEET: " + $ws2.Name + " | UsedRange rows=" + $ws2.UsedRange.Rows.Count + " cols=" + $ws2.UsedRange.Columns.Count)
    for ($c = 1; $c -le 8; $c++) { $out.Add("HEADER" + $c + ": " + [string]$ws2.Cells.Item(1, $c).Value2) }
    $out.Add("ROW2: " + [string]$ws2.Cells.Item(2, 1).Value2 + " | " + [string]$ws2.Cells.Item(2, 3).Value2 + " -> " + [string]$ws2.Cells.Item(2, 5).Value2)
    $out.Add("ROW41: " + [string]$ws2.Cells.Item(41, 1).Value2 + " | " + [string]$ws2.Cells.Item(41, 3).Value2 + " -> " + [string]$ws2.Cells.Item(41, 5).Value2)
    $wb2.Close($false)
} finally {
    $excel.Quit()
    [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel)
}
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllLines($OutTxtPath, $out, $utf8)
Write-Output "VERIFY WRITTEN"
