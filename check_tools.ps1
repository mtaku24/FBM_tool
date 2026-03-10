# Check for Node.js
try { $node = & node --version 2>$null; Write-Host "Node.js: $node" } catch { Write-Host "Node.js: not found" }

# Check for npm
try { $npm = & npm --version 2>$null; Write-Host "npm: $npm" } catch { Write-Host "npm: not found" }

# Check for Ruby
try { $ruby = & ruby --version 2>$null; Write-Host "Ruby: $ruby" } catch { Write-Host "Ruby: not found" }

# Check if Excel is installed
$excel = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Office\*\Excel\InstallRoot" -ErrorAction SilentlyContinue
if ($excel) { Write-Host "Excel installed at: $($excel.Path)" } else {
    $excel2 = Get-ItemProperty "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\*\Excel\InstallRoot" -ErrorAction SilentlyContinue
    if ($excel2) { Write-Host "Excel (32bit) installed at: $($excel2.Path)" } else {
        Write-Host "Excel: checking via other method"
        $excelPath = Get-ChildItem "C:\Program Files\Microsoft Office" -Recurse -Name "EXCEL.EXE" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($excelPath) { Write-Host "Excel found: $excelPath" } else { Write-Host "Excel: not found in standard location" }
    }
}

# Check PowerShell version
Write-Host "PowerShell: $($PSVersionTable.PSVersion)"

# Check if pip or pip3 is available
try { $pip = & pip --version 2>$null; Write-Host "pip: $pip" } catch { Write-Host "pip: not found" }
