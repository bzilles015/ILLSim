# ILLSim installer
#   pwsh -File install.ps1              install / update ILLSim (close Excel first)
#   pwsh -File install.ps1 -Uninstall   stop Excel loading ILLSim (files are kept)
# Copies build\ILLSim.xlam (or ILLSim.xlam next to this script, as in the release zip) to
# %APPDATA%\Microsoft\AddIns and tells Excel to load it at startup. The previous copy is kept as .bak.
param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
$src = @((Join-Path $PSScriptRoot 'ILLSim.xlam'), (Join-Path $PSScriptRoot 'build\ILLSim.xlam')) | Where-Object { Test-Path $_ } | Select-Object -First 1
$dir = Join-Path $env:APPDATA 'Microsoft\AddIns'
$dst = Join-Path $dir 'ILLSim.xlam'
$reg = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { throw "Close Excel first - it rewrites its add-in list when it exits, which would undo this." }
$opens = (Get-Item $reg).Property | Where-Object { $_ -match '^OPEN\d*$' }
$mine = $opens | Where-Object { (Get-ItemPropertyValue $reg $_) -match 'ILLSim\.xlam' }
if ($Uninstall) {
    foreach ($o in $mine) { $was = Get-ItemPropertyValue $reg $o; Remove-ItemProperty $reg $o; "Excel will no longer load: $was" }
    "Done. The add-in file was left in place."; return
}
if (-not $src) { throw "ILLSim.xlam not found. Build it first:  pwsh -File build.ps1" }
New-Item -ItemType Directory -Force $dir | Out-Null
if (Test-Path $dst) { Copy-Item $dst "$dst.bak" -Force; "Backed up the previous copy to $dst.bak" }
Copy-Item $src $dst -Force
Unblock-File $dst
$value = '"' + $dst + '"'
if ($mine) {
    Set-ItemProperty $reg ($mine | Select-Object -First 1) $value
    foreach ($extra in ($mine | Select-Object -Skip 1)) { Remove-ItemProperty $reg $extra }
} else {
    $n = 0; while ($opens -contains ($(if ($n) { "OPEN$n" } else { 'OPEN' }))) { $n++ }
    New-ItemProperty $reg ($(if ($n) { "OPEN$n" } else { 'OPEN' })) -Value $value -PropertyType String | Out-Null
}
"Installed: $dst"
"Excel will load it the next time it starts."
