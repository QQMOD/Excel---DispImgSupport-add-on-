$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$distDir  = Join-Path $repoRoot "dist"
$addInsDir = Join-Path $env:APPDATA "Microsoft\AddIns"
New-Item -ItemType Directory -Force -Path $addInsDir | Out-Null

$runningExcel = Get-Process EXCEL -ErrorAction SilentlyContinue
if ($runningExcel) {
    Write-Host "WARNING: Microsoft Excel is currently running (PID: $(($runningExcel.Id) -join ', '))." -ForegroundColor Yellow
    Write-Host "Please close ALL Microsoft Excel windows first, then run Install.bat again." -ForegroundColor Yellow
    Write-Host "(If Excel is open while installing, closing Excel later can overwrite the Add-in registry entry.)" -ForegroundColor Yellow
    exit 1
}

Write-Host "Detecting Microsoft Excel installation..." -ForegroundColor Cyan
$beforePids = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = New-Object -ComObject Excel.Application
$afterPids = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$myPid = $afterPids | Where-Object { $beforePids -notcontains $_ } | Select-Object -First 1
$ver = $excel.Version
$destXll = Join-Path $addInsDir "DispImgSupport.xll"
try {
    $excelExe = Join-Path $excel.Path "EXCEL.EXE"
    $pe = [System.IO.File]::ReadAllBytes($excelExe)
    $peOffset = [BitConverter]::ToInt32($pe, 0x3C)
    $machine  = [BitConverter]::ToUInt16($pe, $peOffset + 4)
    $is64Bit  = ($machine -eq 0x8664)
    Write-Host ("Detected Excel {0} ({1})" -f $ver, $(if ($is64Bit) { "64-bit" } else { "32-bit" })) -ForegroundColor Green

    $srcXll = if ($is64Bit) {
        Join-Path $distDir "DispImgSupport-64bit.xll"
    } else {
        Join-Path $distDir "DispImgSupport-32bit.xll"
    }

    if (-not (Test-Path $srcXll)) {
        throw "Add-in file not found: $srcXll"
    }

    Copy-Item -Path $srcXll -Destination $destXll -Force
    Write-Host "Copied add-in to: $destXll" -ForegroundColor Green

    # Register & enable in Excel Add-ins (Excel COM requires an open workbook for AddIns.Add)
    $wb = $excel.Workbooks.Add()
    $addin = $excel.AddIns.Add($destXll, $false)
    $addin.Installed = $true
    $wb.Close($false)
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($myPid) { Stop-Process -Id $myPid -Force -ErrorAction SilentlyContinue }
}

# Write OPENx AFTER Excel has fully exited so Excel cannot overwrite it on close
$optKey = "HKCU:\Software\Microsoft\Office\$ver\Excel\Options"
if (-not (Test-Path $optKey)) { New-Item -Path $optKey -Force | Out-Null }
$props = Get-ItemProperty -Path $optKey
$alreadyRegistered = $false
foreach ($p in $props.PSObject.Properties) {
    if ($p.Name -like "OPEN*" -and "$($p.Value)" -like "*DispImgSupport.xll*") {
        $alreadyRegistered = $true
        break
    }
}
if (-not $alreadyRegistered) {
    $slot = "OPEN"
    $idx = 1
    while ($null -ne $props.$slot) {
        $slot = "OPEN$idx"
        $idx++
    }
    New-ItemProperty -Path $optKey -Name $slot -Value '"DispImgSupport.xll"' -PropertyType String -Force | Out-Null
    Write-Host "Registered auto-load key: $slot = `"DispImgSupport.xll`"" -ForegroundColor Green
}

Write-Host "DISPIMG Support Add-in installed and enabled in Excel!" -ForegroundColor Green
Write-Host "Open Microsoft Excel and you will see the 'DISPIMG' tab next to 'Home'." -ForegroundColor Yellow
