$paths = @('C:\ProgramData\Miniconda3', 'C:\ProgramData\Anaconda3', 'C:\Users\total\Miniconda3', 'C:\Users\total\anaconda3')
foreach ($p in $paths) { if (Test-Path $p) { Write-Host "Found: $p" } }

# Check PATH for python
$env:PATH -split ';' | Where-Object { $_ -like '*python*' -or $_ -like '*conda*' -or $_ -like '*Scripts*' } | ForEach-Object { Write-Host "PATH: $_" }

# Find python.exe in common locations
$pys = Get-ChildItem -Path 'C:\', 'D:\', 'E:\' -Recurse -Name 'python.exe' -ErrorAction SilentlyContinue 2>$null | Select-Object -First 10
Write-Host "Python exes found:"
$pys | ForEach-Object { Write-Host $_ }
