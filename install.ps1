# Installs the add-ins next to this script into Excel's user add-ins folder and switches them on.
# Run: powershell -ExecutionPolicy Bypass -File install.ps1   (close Excel first)

$ErrorActionPreference = "Stop"

$source = Join-Path $PSScriptRoot "addins"

$target = Join-Path $env:APPDATA "Microsoft\AddIns"

New-Item -ItemType Directory -Force $target | Out-Null

$files = Get-ChildItem $source -Filter "*.xlam"

if (-not $files) {
    throw "No .xlam files in $source"
}

foreach ($f in $files) {
    $dest = Join-Path $target $f.Name

    Copy-Item $f.FullName $dest -Force

    # Downloaded files carry the "from the internet" mark, and Excel blocks their macros.
    Unblock-File $dest

    Write-Host "Copied $($f.Name)"
}

$xl = New-Object -ComObject Excel.Application

try {
    # AddIns.Add fails while no workbook is open.
    $wb = $xl.Workbooks.Add()

    foreach ($f in $files) {
        $xl.AddIns.Add((Join-Path $target $f.Name)).Installed = $true

        Write-Host "Switched on $($f.BaseName)"
    }

    $wb.Close($false)
}
finally {
    $xl.Quit()

    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

Write-Host "Done. Start Excel and press Ctrl+Shift+P to try the search palette."
