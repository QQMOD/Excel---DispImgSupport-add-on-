$ErrorActionPreference = "Stop"

$addInsDir = Join-Path $env:APPDATA "Microsoft\AddIns"
$destXll   = Join-Path $addInsDir "DispImgSupport.xll"

$excel = New-Object -ComObject Excel.Application
try {
    $wb = $excel.Workbooks.Add()
    foreach ($a in $excel.AddIns) {
        if ($a.Name -like "DispImgSupport*") {
            $a.Installed = $false
            Write-Host "Disabled add-in: $($a.Name)" -ForegroundColor Yellow
        }
    }
    $wb.Close($false)
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}

if (Test-Path $destXll) {
    Remove-Item $destXll -Force
    Write-Host "Removed file: $destXll" -ForegroundColor Green
}

Write-Host "DISPIMG Support Add-in uninstalled." -ForegroundColor Green
