$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open('E:\claude\FBMツール\250803_miniletter最新版_r3.xlsm')
Write-Host 'Sheets:'
foreach ($s in $wb.Sheets) { Write-Host $s.Name }

# Read first sheet
$ws = $wb.Sheets.Item(1)
Write-Host "`n=== Sheet 1: First 5 rows ==="
for ($r = 1; $r -le 5; $r++) {
    $row = ""
    for ($c = 1; $c -le 20; $c++) {
        $val = $ws.Cells($r, $c).Text
        if ($val -ne "") { $row += "[$c]:$val  " }
    }
    Write-Host "Row $r`: $row"
}

$wb.Close($false)
$excel.Quit()
