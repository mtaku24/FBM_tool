$excelApp = New-Object -ComObject "Excel.Application"
$excelApp.Visible = $false
$excelApp.DisplayAlerts = $false

$wb = $excelApp.Workbooks.Open("E:\claude\FBMツール\250803_miniletter最新版_r3.xlsm")

Write-Host "=== シート一覧 ==="
for ($i = 1; $i -le $wb.Sheets.Count; $i++) {
    Write-Host "Sheet $i`: " $wb.Sheets.Item($i).Name
}

Write-Host ""
Write-Host "=== Sheet1 最初の10行 ==="
$ws = $wb.Sheets.Item(1)
for ($r = 1; $r -le 10; $r++) {
    $row = "Row $r`: "
    for ($c = 1; $c -le 30; $c++) {
        $val = $ws.Cells.Item($r, $c).Text
        if ($val -ne "") {
            $row += "[Col$c]=$val  "
        }
    }
    if ($row -ne "Row $r`: ") {
        Write-Host $row
    }
}

$wb.Close($false)
$excelApp.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excelApp) | Out-Null
