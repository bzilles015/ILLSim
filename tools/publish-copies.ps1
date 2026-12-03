# Back up ILLSim on every `git push` (.git/hooks/pre-push), or by hand:  pwsh -File tools\publish-copies.ps1
#   This PC  -> installs build\ILLSim.xlam into %APPDATA%\Microsoft\AddIns (skipped while Excel is open)
#   Optional -> copies to backup folders listed in tools\publish-targets.local.ps1 (NOT in git; it sets
#               $onedrive = '<folder for the whole project>' and $company = '<folder for add-in + docs + examples>')
# A folder that is not reachable is skipped with a warning; it never blocks the push.
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$build = Join-Path $repo 'build\ILLSim.xlam'
$onedrive = $null; $company = $null
$local = Join-Path $PSScriptRoot 'publish-targets.local.ps1'
if (Test-Path $local) { . $local }
function Put([string]$src, [string]$dst) {
    New-Item -ItemType Directory -Force (Split-Path $dst) | Out-Null
    if ((Test-Path $dst) -and ((Get-FileHash $src).Hash -eq (Get-FileHash $dst).Hash)) { return 0 }
    Copy-Item $src $dst -Force; return 1
}
if (-not (Test-Path $build)) { "ILLSim copies: no build\ILLSim.xlam - run build.ps1 first"; return }
$installed = Join-Path $env:APPDATA 'Microsoft\AddIns\ILLSim.xlam'
if (Get-Process EXCEL -EA SilentlyContinue) { "ILLSim copies: WARNING Excel is open - not installed on this PC" }
elseif ((Test-Path $installed) -and ((Get-FileHash $build).Hash -eq (Get-FileHash $installed).Hash)) { "ILLSim copies: this PC - already up to date" }
else { if (Test-Path $installed) { Copy-Item $installed "$installed.bak" -Force }; Copy-Item $build $installed -Force; Unblock-File $installed; "ILLSim copies: this PC - installed" }
if ($onedrive) {
    if (Test-Path (Split-Path $onedrive)) {
        $n = 0
        foreach ($f in (git -C $repo ls-files)) { $n += Put (Join-Path $repo $f) (Join-Path $onedrive ($f -replace '/', '\')) }
        $n += Put $build (Join-Path $onedrive 'ILLSim.xlam')
        "ILLSim copies: project backup - $n file(s) updated"
    } else { "ILLSim copies: WARNING project backup folder not reachable, skipped" }
}
if ($company) {
    if (Test-Path (Split-Path $company)) {
        $n = 0
        $n += Put $build (Join-Path $company 'ILLSim.xlam')
        foreach ($f in 'README.md', 'LICENSE') { $n += Put (Join-Path $repo $f) (Join-Path $company $f) }
        foreach ($f in (Get-ChildItem (Join-Path $repo 'docs') -Filter *.pdf)) { $n += Put $f.FullName (Join-Path $company "docs\$($f.Name)") }
        foreach ($f in (Get-ChildItem (Join-Path $repo 'examples') -File)) { $n += Put $f.FullName (Join-Path $company "examples\$($f.Name)") }
        "ILLSim copies: share folder - $n file(s) updated"
    } else { "ILLSim copies: WARNING share folder not reachable, skipped" }
}
