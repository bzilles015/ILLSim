# Opens the Add Input window (PERT, Lognormal, Discrete) and the Manager in a hidden Excel and saves PNGs
# to tests\screens\ (for checking layout without clicking through).  Uses a DEV build (test hooks).
#   pwsh -File tests\screenshots.ps1
param([string]$AddIn)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (-not $AddIn) {
    $stage = Join-Path $env:TEMP 'illsim_stage'; New-Item -ItemType Directory -Force $stage | Out-Null
    $AddIn = "$stage\ILLSim_shot_" + [guid]::NewGuid().ToString('N').Substring(0, 6) + ".xlam"
    & pwsh -NoProfile -File "$root\build.ps1" -Dev -Out $AddIn | Out-Host
}
Add-Type -AssemblyName System.Drawing
Add-Type -Namespace W -Name U -MemberDefinition @'
[DllImport("user32.dll")] public static extern System.IntPtr FindWindow(string c, string t);
[DllImport("user32.dll")] public static extern bool PrintWindow(System.IntPtr h, System.IntPtr dc, uint f);
[DllImport("user32.dll")] public static extern bool GetWindowRect(System.IntPtr h, out RECT r);
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);
public struct RECT { public int L, T, R, B; }
'@
$out = Join-Path $PSScriptRoot 'screens'; New-Item -ItemType Directory -Force $out | Out-Null
$rootTmp = Join-Path $env:TEMP ("illsim_shots_" + [guid]::NewGuid().ToString('N').Substring(0, 6))
function Shot($title, $file) {
    Start-Sleep -Milliseconds 900
    $h = [W.U]::FindWindow('ThunderDFrame', $title)
    if ($h -eq [IntPtr]::Zero) { "no window titled '$title'"; return }
    $r = New-Object W.U+RECT; [void][W.U]::GetWindowRect($h, [ref]$r)
    $bmp = New-Object Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
    $g = [Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc()
    [void][W.U]::PrintWindow($h, $dc, 2); $g.ReleaseHdc($dc); $g.Dispose()
    $bmp.Save("$out\$file"); $bmp.Dispose()
    "saved $out\$file"
}
$xl = New-Object -ComObject Excel.Application
$xlPid = 0; [void][W.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$dog = Start-Job { param($p) Start-Sleep 150; Stop-Process -Id $p -Force -EA SilentlyContinue } -ArgumentList $xlPid
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
    $ai = $xl.Workbooks.Open((Resolve-Path $AddIn).Path); $tag = "'" + $ai.Name + "'!"
    [void]$xl.Run($tag + 'SetSettingsRoot', $rootTmp)
    $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets(1); $ws.Name = 'Model'
    $ws.Range('A2').Value2 = 'Time to hire (months)'; $ws.Range('B2').Value2 = 2
    $ws.Range('A3').Value2 = 'Annual attrition %'; $ws.Range('B3').Value2 = 0.12
    $ws.Range('A4').Value2 = 'Cloud spend'; $ws.Range('B4').Value2 = 50000
    $ws.Range('A5').Value2 = 'Total'; $ws.Range('B5').Formula = '=B2+B3+B4'
    [void]$xl.Run($tag + 'ST_DemoInput', $ws.Range('B2'), 'PERT', 1, 2, 5, '')
    Shot 'ILLSim - Add Input' 'input-pert.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoInput', $ws.Range('B4'), 'Lognormal', 50000, 15000, 0, '')
    Shot 'ILLSim - Add Input' 'input-lognormal.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoInput', $ws.Range('B3'), 'Discrete', 0, 0, 0, '0.08:0.25;0.12:0.5;0.18:0.25')
    Shot 'ILLSim - Add Input' 'input-discrete.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    # (a VBA empty-string result cannot cross COM, hence the try)
    try { [void]$xl.Run($tag + 'Setup_AddInput', $ws.Range('B2'), 'PERT', 1, 2, 5) } catch {}
    try { [void]$xl.Run($tag + 'Setup_AddInput', $ws.Range('B4'), 'Lognormal', 50000, 15000, 0) } catch {}
    try { [void]$xl.Run($tag + 'Setup_AddOutput', $ws.Range('B5')) } catch {}
    [void]$xl.Run($tag + 'ST_DemoInput', $ws.Range('B2'), 'PERT', 1, 2, 5, '')
    Shot 'ILLSim - Edit Input' 'input-edit.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoManager', $wb)
    Shot ("ILLSim - Inputs and Outputs  (" + $wb.Name + ")") 'manager.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    # charts: a run with a target typed, exported as pictures
    $wb.Activate(); [void]$xl.Run($tag + 'ST_SetSilent', $true)
    [void]$xl.Run($tag + 'Sim_Run', 5000)
    $rb = $xl.Workbooks.Item(($xl.Run($tag + 'Sim_LastResultsName')))
    $rb.Worksheets('Summary').Range('P5').Value2 = 56000
    $cs = $rb.Worksheets('Charts')
    [void]$cs.ChartObjects('Hist_1').Chart.Export("$out\chart-hist.png")
    [void]$cs.ChartObjects('SCurve_1').Chart.Export("$out\chart-scurve.png")
    [void]$rb.Worksheets('Sensitivity').ChartObjects('Tornado_1').Chart.Export("$out\chart-tornado.png")
    "saved chart-hist.png, chart-scurve.png"
    $rb.Close($false)
    $wb.Activate()
    [void]$xl.Run($tag + 'ST_DemoInput', $ws.Range('B3'), 'Binomial', 400, 0.12, 0, '')
    Shot 'ILLSim - Add Input' 'input-binomial.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoInput', $ws.Range('B3'), 'Beta', 12, 88, 0, '')
    Shot 'ILLSim - Add Input' 'input-beta.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoAttrition', $ws.Range('B10:M10'), '400', '12%')
    Shot 'ILLSim - Attrition Helper' 'attrition.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_CorrAdd', $wb, 1, 2, -0.4)
    [void]$xl.Run($tag + 'ST_CorrAdd', $wb, 1, 3, 0.6)
    [void]$xl.Run($tag + 'ST_DemoCorr', $wb)
    Shot ("ILLSim - Correlations  (" + $wb.Name + ")") 'correlations.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoProgress', 5000, 1850, 14.2)
    Shot 'ILLSim - Running' 'progress.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    [void]$xl.Run($tag + 'ST_DemoSettings')
    Shot 'ILLSim - Settings' 'settings.png'
    [void]$xl.Run($tag + 'ST_DemoClose')
    $wb.Close($false)
} finally {
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Stop-Job $dog -EA SilentlyContinue; Remove-Job $dog -Force -EA SilentlyContinue
    Remove-Item $rootTmp -Recurse -Force -EA SilentlyContinue
}
