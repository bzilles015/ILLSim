# ILLSim build - assembles the add-in from src\*.bas
#
#   pwsh -File build.ps1                    -> build\ILLSim.xlam
#   pwsh -File build.ps1 -Dev -Out X.xlam   -> also imports tests\vba\modSelfTest.bas (for run-tests.ps1; never shipped)
#
# Starts from a blank workbook, then:
#   - imports every module in src\ (UTF-8 -> Windows-1252 + CRLF for the VBA editor)
#   - names the VBA project "ILLSim" (so it never collides with ILLXL's project)
#   - injects the ribbon (tools\inject_ribbon.py) after saving
# Requires Excel option: Trust access to the VBA project object model.
param(
    [string]$Out,
    [switch]$Dev,
    [string]$Version = '0.1.0'
)
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path $PSScriptRoot 'build\ILLSim.xlam' }
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null

$tmp = Join-Path $env:TEMP "illsim_build"
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory $tmp | Out-Null

$srcDirs = @("$PSScriptRoot\src")
if ($Dev) { $srcDirs += "$PSScriptRoot\tests\vba" }
foreach ($d in $srcDirs) {
    python -I -c @"
import pathlib, sys
src, dst, ver = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]), sys.argv[3]
for pat in ('*.bas', '*.cls'):
    for f in src.glob(pat):
        t = f.read_text(encoding='utf-8').replace('\r\n', '\n').replace('\n', '\r\n')
        t = t.replace('ILLSIM_VERSION As String = "dev"', 'ILLSIM_VERSION As String = "' + ver + '"')
        (dst / f.name).write_bytes(t.encode('cp1252'))
"@ $d $tmp $Version
}

$xl = New-Object -ComObject Excel.Application
Add-Type -Namespace B -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xlPid = 0; [void][B.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets($wb.Worksheets.Count).Delete() }
    $proj = $wb.VBProject
    $proj.Name = 'ILLSim'
    foreach ($f in Get-ChildItem $tmp -Filter *.bas) { [void]$proj.VBComponents.Import($f.FullName) }
    # UserForms: created empty (they build their controls in code), then given their code.
    # Adding a form also adds the Microsoft Forms 2.0 reference the class below needs.
    foreach ($f in Get-ChildItem "$PSScriptRoot\src" -Filter *.vba) {
        $form = $proj.VBComponents.Add(3)                  # 3 = vbext_ct_MSForm
        $form.Name = $f.BaseName
        $cm = $form.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString([IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8))
    }
    foreach ($f in Get-ChildItem $tmp -Filter *.cls) { [void]$proj.VBComponents.Import($f.FullName) }

    $info = $wb.Worksheets(1); $info.Name = '_Info'
    $info.Range('A1').Value2 = 'ILLSim'
    $info.Range('A2').Value2 = "Monte Carlo simulation add-in. Version $Version"
    $info.Range('A3').Value2 = 'github.com/bzilles015'

    $props = $wb.BuiltinDocumentProperties
    $set = { param($n, $v) $p = [__ComObject].InvokeMember('Item', 'GetProperty', $null, $props, @($n))
             [void][__ComObject].InvokeMember('Value', 'SetProperty', $null, $p, @($v)) }
    & $set 'Title'    'ILLSim'
    & $set 'Comments' 'Monte Carlo simulation for Excel. github.com/bzilles015'
    & $set 'Author'   'Bruce Zachary Illes'

    $wb.IsAddin = $true
    if (Test-Path $Out) { Remove-Item $Out -Force }
    $wb.SaveAs($Out, 55)                # 55 = xlOpenXMLAddIn
    $wb.Close($false)
    "Built: $Out"
} finally {
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($xlPid) { Wait-Process -Id $xlPid -Timeout 20 -EA SilentlyContinue }
}

python -I "$PSScriptRoot\tools\inject_ribbon.py" $Out "$PSScriptRoot\src\ribbon.xml" "$PSScriptRoot\assets\icons"
if ($LASTEXITCODE -ne 0) { throw "ribbon injection failed" }
