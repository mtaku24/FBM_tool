# Excelファイルをzipとして展開して中身を読む
$xlsmPath = "E:\claude\FBMツール\250803_miniletter最新版_r3.xlsm"
$extractPath = "E:\claude\FBMツール\excel_extracted"

# 既存の展開先を削除
if (Test-Path $extractPath) { Remove-Item $extractPath -Recurse -Force }

# zipとして展開
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($xlsmPath, $extractPath)

# シート一覧
Write-Host "=== シート (xl/workbook.xml) ==="
$workbookXml = [xml](Get-Content "$extractPath\xl\workbook.xml" -Encoding UTF8)
$workbookXml.workbook.sheets.sheet | ForEach-Object {
    Write-Host "  シート: $($_.name)  id=$($_.sheetId)"
}

# 共有文字列テーブルを読む
Write-Host ""
Write-Host "=== 共有文字列 (最初の50個) ==="
if (Test-Path "$extractPath\xl\sharedStrings.xml") {
    $ssXml = [xml](Get-Content "$extractPath\xl\sharedStrings.xml" -Encoding UTF8)
    $idx = 0
    $ssXml.sst.si | Select-Object -First 50 | ForEach-Object {
        $text = if ($_.t) { $_.t } elseif ($_.r) { ($_.r | ForEach-Object { $_.t }) -join "" } else { "" }
        Write-Host "  [$idx] $text"
        $idx++
    }
} else {
    Write-Host "  (sharedStrings.xml なし)"
}

# Sheet1のXML
Write-Host ""
Write-Host "=== Sheet1 XML (最初の3000文字) ==="
$sheet1Path = "$extractPath\xl\worksheets\sheet1.xml"
if (Test-Path $sheet1Path) {
    $content = Get-Content $sheet1Path -Encoding UTF8 -Raw
    Write-Host $content.Substring(0, [Math]::Min(3000, $content.Length))
}
