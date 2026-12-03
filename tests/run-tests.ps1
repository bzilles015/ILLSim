# ILLSim regression tests - runs a DEV build of the add-in in a hidden Excel instance.
# Usage:  pwsh -File tests\run-tests.ps1            (builds the dev add-in first)
# Never touches your open workbooks or %APPDATA%\ILLSim (settings go to a temp folder).
param([string]$AddIn)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (-not $AddIn) {
    $stage = Join-Path $env:TEMP 'illsim_stage'; New-Item -ItemType Directory -Force $stage | Out-Null
    $AddIn = "$stage\ILLSim_dev_" + [guid]::NewGuid().ToString("N").Substring(0,6) + ".xlam"
    & pwsh -NoProfile -File "$root\build.ps1" -Dev -Out $AddIn | Out-Host
}
$AddIn = (Resolve-Path $AddIn).Path
$script:pass = 0; $script:fail = 0
function Check($name, $cond, $detail = '') {
    if ($cond) { $script:pass++; "PASS  $name" } else { $script:fail++; "FAIL  $name  $detail" }
}
function Near($a, $b, $tol) { [math]::Abs($a - $b) -le $tol }


# --- package: ribbon + icons ----------------------------------------------
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($AddIn)
$names = $zip.Entries.FullName; $zip.Dispose()
Check 'ribbon XML is in the package' ($names -contains 'customUI/customUI14.xml')
Check 'ribbon icons are in the package' (($names | Where-Object { $_ -like 'customUI/images/*.png' }).Count -ge 15)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
Add-Type -Namespace W -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xlPid = 0; [void][W.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$dog = Start-Job { param($p) Start-Sleep 500; Stop-Process -Id $p -Force -EA SilentlyContinue } -ArgumentList $xlPid

$ai = $xl.Workbooks.Open($AddIn)
$tag = "'" + $ai.Name + "'!"
function RunM {
    param($m)
    $t = $tag + $m
    try { switch ($args.Count) {
        0 { $xl.Run($t) }
        1 { $xl.Run($t, $args[0]) }
        2 { $xl.Run($t, $args[0], $args[1]) }
        3 { $xl.Run($t, $args[0], $args[1], $args[2]) }
        4 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3]) }
        5 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4]) }
        6 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4], $args[5]) }
        7 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4], $args[5], $args[6]) }
        10 { $xl.Run($t, $args[0], $args[1], $args[2], $args[3], $args[4], $args[5], $args[6], $args[7], $args[8], $args[9]) }
        default { throw "RunM: unsupported arg count $($args.Count)" }
    } }
    catch { if ($_.Exception.Message -match "Parameter 'ptr'") { '' } else { throw } }      # a VBA empty string cannot cross COM
}
$tmpRoot = Join-Path $env:TEMP ("illsim_test_" + [guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    [void]$xl.Run($tag + 'SetSettingsRoot', $tmpRoot)
    [void]$xl.Run($tag + 'ST_SetSilent', $true)
    # --- compile ---------------------------------------------------------------
    $vbe = $xl.VBE; $vbe.ActiveVBProject = $ai.VBProject
    $ctl = $vbe.CommandBars.FindControl(1, 578)
    if ($ctl.Enabled) { $ctl.Execute() }
    $ctl = $vbe.CommandBars.FindControl(1, 578)
    Check 'VBA compiles (Debug > Compile)' (-not $ctl.Enabled)

    # --- random numbers ---------------------------------------------------------
    Check 'MT19937 known answer (seed 5489 -> 3499211612)' ((RunM 'ST_MTFirst' 5489) -eq 3499211612)
    Check 'MT19937 known answer (seed 1 -> 1791095845)' ((RunM 'ST_MTFirst' 1) -eq 1791095845)
    $u = RunM 'ST_Uniform' 42 1000000
    Check 'Uniform draws: mean 0.5' (Near $u[0] 0.5 0.002) "got $($u[0])"
    Check 'Uniform draws: sd 0.2887' (Near $u[1] 0.288675 0.002) "got $($u[1])"
    Check 'Same seed -> identical draws' (RunM 'ST_Repeatable' 777)

    # --- inverse CDFs vs Excel ----------------------------------------------------
    $worst = 0
    foreach ($p in 0.000001, 0.0001, 0.001, 0.01, 0.02425, 0.05, 0.1, 0.25, 0.4, 0.5, 0.6, 0.75, 0.9, 0.95, 0.975, 0.99, 0.9999, 0.999999) {
        $d = [math]::Abs((RunM 'ST_NormInv' $p) - $xl.WorksheetFunction.Norm_S_Inv($p)); if ($d -gt $worst) { $worst = $d }
    }
    Check 'NormSInv matches NORM.S.INV (max error < 1e-8)' ($worst -lt 1e-8) "worst $worst"
    $worst = 0
    foreach ($ab in @(1, 1), @(1.8, 4.2), @(2.6, 3.4), @(5, 1.4), @(3, 3), @(1, 5)) {
        foreach ($p in 0.001, 0.05, 0.3, 0.5, 0.8, 0.99, 0.999) {
            $d = [math]::Abs((RunM 'ST_BetaInv' $p $ab[0] $ab[1]) - $xl.WorksheetFunction.Beta_Inv($p, $ab[0], $ab[1])); if ($d -gt $worst) { $worst = $d }
        }
    }
    Check 'BetaInv matches BETA.INV (max error < 1e-9)' ($worst -lt 1e-9) "worst $worst"

    # --- distribution shapes (1M draws; PERT 200k) ---------------------------------
    $s = RunM 'ST_Stats' 'Normal' 100 10 0 '' 1000000 1
    Check 'Normal(100,10): mean' (Near $s[0] 100 0.05) "got $($s[0])"
    Check 'Normal(100,10): sd' (Near $s[1] 10 0.05) "got $($s[1])"
    Check 'Normal(100,10): P10 = 87.18' (Near $s[2] 87.184 0.08) "got $($s[2])"
    $s = RunM 'ST_Stats' 'Lognormal' 100 30 0 '' 1000000 2
    Check 'Lognormal(mean 100, sd 30): mean' (Near $s[0] 100 0.2) "got $($s[0])"
    Check 'Lognormal(mean 100, sd 30): sd' (Near $s[1] 30 0.6) "got $($s[1])"
    Check 'Lognormal never negative' ($s[5] -gt 0)
    $s = RunM 'ST_Stats' 'Triangular' 0 2 10 '' 1000000 3
    Check 'Triangular(0,2,10): mean 4' (Near $s[0] 4 0.01) "got $($s[0])"
    Check 'Triangular(0,2,10): sd 2.160' (Near $s[1] 2.1602 0.01) "got $($s[1])"
    Check 'Triangular stays inside min/max' (($s[5] -ge 0) -and ($s[6] -le 10))
    $s = RunM 'ST_Stats' 'PERT' 0 2 10 '' 200000 4
    Check 'PERT(0,2,10): mean 3' (Near $s[0] 3 0.02) "got $($s[0])"
    Check 'PERT(0,2,10): sd 1.732' (Near $s[1] 1.732 0.02) "got $($s[1])"
    $exp50 = 10 * $xl.WorksheetFunction.Beta_Inv(0.5, 1.8, 4.2)
    Check 'PERT(0,2,10): median matches BETA.INV' (Near $s[3] $exp50 0.03) "got $($s[3]) vs $exp50"
    $s = RunM 'ST_Stats' 'Uniform' 10 20 0 '' 1000000 5
    Check 'Uniform(10,20): mean 15' (Near $s[0] 15 0.01) "got $($s[0])"
    Check 'Uniform(10,20): sd 2.887' (Near $s[1] 2.8868 0.01) "got $($s[1])"
    $s = RunM 'ST_Stats' 'Discrete' 0 0 0 '10:0.2;20:0.5;30:0.3' 1000000 6
    Check 'Discrete: mean 21' (Near $s[0] 21 0.02) "got $($s[0])"
    Check 'Discrete: sd 7.0' (Near $s[1] 7.0 0.02) "got $($s[1])"
    Check 'Bad PERT rejected' ((RunM 'ST_Stats' 'PERT' 5 2 10 '' 10 1) -is [string])
    Check 'Bad discrete (sums to 0.9) rejected' ((RunM 'ST_Stats' 'Discrete' 0 0 0 '1:0.4;2:0.5' 10 1) -is [string])
    Check 'Negative sd rejected' ((RunM 'ST_Stats' 'Normal' 0 -1 0 '' 10 1) -is [string])


    # --- phase 4: Bernoulli / Binomial / Poisson / Beta ---------------------------------
    $worst = 0
    foreach ($nn in @(@(10,0.3), @(100,0.12), @(400,0.12), @(5000,0.02), @(100000,0.3))) {
        foreach ($p in 0.001, 0.05, 0.3, 0.5, 0.8, 0.99, 0.999) {
            $exp = $xl.WorksheetFunction.Binom_Inv($nn[0], $nn[1], $p)
            $got = RunM 'ST_DistInv' 'Binomial' $nn[0] $nn[1] 0 $p
            if ([math]::Abs($got - $exp) -gt $worst) { $worst = [math]::Abs($got - $exp) }
        }
    }
    Check 'Binomial inverse matches BINOM.INV (n up to 100,000)' ($worst -eq 0) "worst $worst"
    $worst = 0
    foreach ($lam in 0.5, 4, 25, 400, 10000) {
        foreach ($p in 0.001, 0.05, 0.3, 0.5, 0.8, 0.99, 0.999) {
            $got = RunM 'ST_DistInv' 'Poisson' $lam 0 0 $p
            # smallest k with POISSON.DIST(k, lam, TRUE) >= p
            $k = [math]::Max(0, [math]::Floor($lam - 6 * [math]::Sqrt($lam) - 5))
            while ($xl.WorksheetFunction.Poisson_Dist($k, $lam, $true) -lt $p) { $k++ }
            if ([math]::Abs($got - $k) -gt $worst) { $worst = [math]::Abs($got - $k) }
        }
    }
    Check 'Poisson inverse matches POISSON.DIST (lambda 0.5 to 10,000)' ($worst -eq 0) "worst $worst"
    $worst = 0
    foreach ($ab in @(@(12,88), @(0.5,0.5), @(13,89), @(2,5), @(0.3,4))) {
        foreach ($p in 0.001, 0.05, 0.5, 0.95, 0.999) {
            $d = [math]::Abs((RunM 'ST_DistInv' 'Beta' $ab[0] $ab[1] 0 $p) - $xl.WorksheetFunction.Beta_Inv($p, $ab[0], $ab[1])); if ($d -gt $worst) { $worst = $d }
        }
    }
    Check 'Beta distribution matches BETA.INV (incl. alpha or beta below 1)' ($worst -lt 1e-9) "worst $worst"
    $s = RunM 'ST_Stats' 'Bernoulli' 0.15 0 0 '' 1000000 11
    Check 'Bernoulli(0.15): mean 0.15, only 0 and 1' ((Near $s[0] 0.15 0.002) -and ($s[5] -eq 0) -and ($s[6] -eq 1)) "got $($s[0])"
    $s = RunM 'ST_Stats' 'Binomial' 400 0.12 0 '' 200000 12
    Check 'Binomial(400,0.12): mean 48, sd 6.50' ((Near $s[0] 48 0.06) -and (Near $s[1] 6.4992 0.06)) "got $($s[0]) / $($s[1])"
    $s = RunM 'ST_Stats' 'Poisson' 4 0 0 '' 500000 13
    Check 'Poisson(4): mean 4, sd 2' ((Near $s[0] 4 0.02) -and (Near $s[1] 2 0.02) -and ($s[5] -ge 0)) "got $($s[0]) / $($s[1])"
    $s = RunM 'ST_Stats' 'Beta' 12 88 0 '' 500000 14
    Check 'Beta(12,88): mean 0.12, sd 0.0323, inside 0 to 1' ((Near $s[0] 0.12 0.0005) -and (Near $s[1] 0.03232 0.0005) -and ($s[5] -gt 0) -and ($s[6] -lt 1)) "got $($s[0]) / $($s[1])"
    Check 'Bernoulli rejects p = 1.5' ((RunM 'ST_Stats' 'Bernoulli' 1.5 0 0 '' 10 1) -is [string])
    Check 'Binomial rejects 12.5 trials and p = 2' (((RunM 'ST_Stats' 'Binomial' 12.5 0.1 0 '' 10 1) -is [string]) -and ((RunM 'ST_Stats' 'Binomial' 10 2 0 '' 10 1) -is [string]))
    Check 'Poisson rejects lambda 0' ((RunM 'ST_Stats' 'Poisson' 0 0 0 '' 10 1) -is [string])
    Check 'Beta rejects alpha 0' ((RunM 'ST_Stats' 'Beta' 0 5 0 '' 10 1) -is [string])
    $g = RunM 'Guide_Text' 8
    Check 'Guide names Binomial and mentions attrition' (($g -match '^BINOMIAL') -and ($g -match 'attrition'))

    # --- phase 4: Spearman ---------------------------------------------------------------
    $r = RunM 'ST_Spearman' ([double[]](1,2,3,4,5)) ([double[]](10,20,30,40,50))
    Check 'Spearman: perfectly rising = +1' (Near $r[0] 1 1e-12)
    $r = RunM 'ST_Spearman' ([double[]](1,2,3,4,5)) ([double[]](50,40,30,20,10))
    Check 'Spearman: perfectly falling = -1' (Near $r[0] -1 1e-12)
    $r = RunM 'ST_Spearman' ([double[]](1,2,2,4,5,5,5)) ([double[]](3,1,4,1,5,9,2))
    $rk = $r[1]
    Check 'Ranks: ties share their average rank (2,2 -> 2.5; 5,5,5 -> 6)' ((Near $rk[1] 2.5 1e-12) -and (Near $rk[2] 2.5 1e-12) -and (Near $rk[4] 6 1e-12) -and (Near $rk[6] 6 1e-12) -and (Near $rk[0] 1 1e-12))
    $rng = New-Object System.Random 7
    $xa = 1..300 | ForEach-Object { $rng.NextDouble() * 10 }
    $ya = $xa | ForEach-Object { $_ * $_ + $rng.NextDouble() * 20 }
    $r = RunM 'ST_Spearman' ([double[]]$xa) ([double[]]$ya)
    $tmpb = $xl.Workbooks.Add(); $tw = $tmpb.Worksheets(1)
    for ($i = 0; $i -lt 300; $i++) { $tw.Cells($i + 1, 1).Value2 = $xa[$i]; $tw.Cells($i + 1, 2).Value2 = $ya[$i] }
    $tw.Range('C1:C300').Formula = '=RANK.AVG(A1,A$1:A$300,1)'; $tw.Range('D1:D300').Formula = '=RANK.AVG(B1,B$1:B$300,1)'
    $exp = $xl.WorksheetFunction.Correl($tw.Range('C1:C300'), $tw.Range('D1:D300'))
    $tmpb.Close($false)
    Check 'Spearman matches Excel RANK.AVG + CORREL on 300 random pairs' (Near $r[0] $exp 1e-9) "got $($r[0]) vs $exp"

    # --- distribution guide ----------------------------------------------------------
    $allGuide = $true; $allShort = $true
    foreach ($k in 1..10) { $g = RunM 'Guide_Text' $k; if ($g.Length -lt 200) { $allGuide = $false }; if ($g.Length -gt 1000) { $allShort = $false } }
    Check 'Guide has a real entry for each of the 10 distributions' $allGuide
    Check 'Guide texts fit a message box (under 1,000 characters)' ($allShort -and ((RunM 'Guide_Overview').Length -lt 1000))
    Check 'Guide names the right distribution' (((RunM 'Guide_Text' 4) -match '^PERT') -and ((RunM 'Guide_Text' 2) -match '^LOGNORMAL'))

    # --- end to end on a small model -------------------------------------------------
    $m = $xl.Workbooks.Add(); $xl.Calculation = -4105; $ws = $m.Worksheets(1); $ws.Name = 'Model'
    $ws.Range('A2').Value2 = 'Price'; $ws.Range('B2').Value2 = 100
    $ws.Range('A3').Value2 = 'Volume'; $ws.Range('B3').Value2 = 1000
    $ws.Range('A4').Value2 = 'Revenue'; $ws.Range('B4').Formula = '=B2*B3'
    $ws.Range('A5').Value2 = 'Half-year error'; $ws.Range('B5').Formula = '=IF(B2>100,NA(),B2)'
    $ws.Range('B6').Formula = '=B2+1'

    Check 'AddInput refuses a formula cell' ((RunM 'Setup_AddInput' $ws.Range('B4') 'Normal' 1 1 0) -match 'formula')
    Check 'AddInput refuses bad parameters' ((RunM 'Setup_AddInput' $ws.Range('B2') 'PERT' 9 5 1) -match 'min')
    Check 'AddInput accepts Normal price' ((RunM 'Setup_AddInput' $ws.Range('B2') 'Normal' 100 10 0) -eq '')
    Check 'AddInput accepts Uniform volume' ((RunM 'Setup_AddInput' $ws.Range('B3') 'Uniform' 800 1200 0) -eq '')
    Check 'AddOutput accepts Revenue' ((RunM 'Setup_AddOutput' $ws.Range('B4')) -eq '')
    Check 'Setup sheet is very hidden' ($m.Worksheets('_ILLSim').Visible -eq 2)
    Check 'Setup counts: 2 inputs, 1 output' (((RunM 'Setup_InputCount' $m) -eq 2) -and ((RunM 'Setup_OutputCount' $m) -eq 1))
    Check 'Re-adding the same cell updates, not duplicates' (((RunM 'Setup_AddInput' $ws.Range('B2') 'Normal' 100 10 0) -eq '') -and ((RunM 'Setup_InputCount' $m) -eq 2))
    Check 'Label comes from the cell to the left' ($m.Worksheets('_ILLSim').Range('C2').Value2 -eq 'Price')

    $m.Activate()
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $ok = $xl.Run($tag + 'Sim_Run', 5000)
    $sw.Stop()
    Check 'Run 5,000 iterations succeeds' ($ok -eq $true) (RunM 'ST_LastError')
    "      (5,000 iterations on a 3-cell model: $([math]::Round($sw.Elapsed.TotalSeconds,1)) s)"
    Check 'Original inputs restored' (($ws.Range('B2').Value2 -eq 100) -and ($ws.Range('B3').Value2 -eq 1000))
    Check 'Revenue formula recalculated back to the original' ($ws.Range('B4').Value2 -eq 100000)
    Check 'Calculation mode restored to automatic' ($xl.Calculation -eq -4105)
    $rn = RunM 'Sim_LastResultsName'
    $rb = $xl.Workbooks.Item($rn); $sum = $rb.Worksheets('Summary')
    Check 'Results workbook has Summary / Charts / Sensitivity / Raw Data / Chart Data / Run Log' (($rb.Worksheets.Count -eq 6) -and ($rb.Worksheets(2).Name -eq 'Charts') -and ($rb.Worksheets(3).Name -eq 'Sensitivity') -and ($rb.Worksheets(4).Name -eq 'Raw Data') -and ($rb.Worksheets(5).Name -eq 'Chart Data') -and ($rb.Worksheets(6).Name -eq 'Run Log'))
    Check 'Summary: iterations = 5000' ($sum.Range('C5').Value2 -eq 5000)
    Check 'Summary: Revenue mean near 100,000' (Near $sum.Range('E5').Value2 100000 700) "got $($sum.Range('E5').Value2)"
    Check 'Summary: Revenue sd near 15,318' (Near $sum.Range('F5').Value2 15318 600) "got $($sum.Range('F5').Value2)"
    Check 'Summary: percentiles ordered P5<P10<P50<P90<P95' (($sum.Range('H5').Value2 -lt $sum.Range('I5').Value2) -and ($sum.Range('I5').Value2 -lt $sum.Range('K5').Value2) -and ($sum.Range('K5').Value2 -lt $sum.Range('M5').Value2) -and ($sum.Range('M5').Value2 -lt $sum.Range('N5').Value2))
    # percentile cross-check against Excel
    $raw = $rb.Worksheets('Raw Data'); $last = $raw.Cells($raw.Rows.Count, 1).End(-4162).Row
    Check 'Raw Data has 5000 rows + header' ($last -eq 5001) "last row $last"
    $col = $raw.Range('D2:D5001')
    $p90 = $xl.WorksheetFunction.Percentile_Inc($col, 0.9)
    Check 'P90 matches Excel PERCENTILE.INC' (Near $sum.Range('M5').Value2 $p90 0.001) "got $($sum.Range('M5').Value2) vs $p90"
    $sd = $xl.WorksheetFunction.StDev_S($col)
    Check 'Std dev matches Excel STDEV.S' (Near $sum.Range('F5').Value2 $sd 0.001)
    Check 'Raw Data: Revenue = Price x Volume in every row (spot check)' (Near ($raw.Range('D50').Value2) ($raw.Range('B50').Value2 * $raw.Range('C50').Value2) 0.001)
    Check 'Inputs table lists Price and Volume' (($sum.Range('A10').Value2 -eq 'Price') -and ($sum.Range('A11').Value2 -eq 'Volume'))
    # --- charts (phase 3) ---
    $cd = $rb.Worksheets('Chart Data'); $chs = $rb.Worksheets('Charts')
    Check 'Charts sheet holds a histogram and an S-curve for the one output' ($chs.ChartObjects().Count -eq 2)
    $ch = $chs.ChartObjects('Hist_1').Chart
    Check 'Histogram: column bins + P10/P50/P90/Target lines (5 series)' ($ch.SeriesCollection().Count -eq 5)
    Check 'Histogram title says the takeaway' ($ch.ChartTitle.Text -like 'Revenue: 80% chance between*') $ch.ChartTitle.Text
    Check 'S-curve has 2 series (curve + target)' ($chs.ChartObjects('SCurve_1').Chart.SeriesCollection().Count -eq 2)
    Check 'Bin counts add up to 5000' ($xl.WorksheetFunction.Sum($cd.Range('C5:C44')) -eq 5000)
    $lo = $cd.Range('A5').Value2; $w = $cd.Range('A6').Value2 - $lo
    $x = $xl.WorksheetFunction.CountIfs($col, '>=' + [string]$cd.Range('A15').Value2, $col, '<' + [string]$cd.Range('A16').Value2)
    Check 'Bin 11 count matches Excel COUNTIFS' ($cd.Range('C15').Value2 -eq $x) "$($cd.Range('C15').Value2) vs $x"
    $x = $xl.WorksheetFunction.CountIfs($col, '>=' + [string]$cd.Range('A44').Value2)
    Check 'Last bin (includes the max) matches Excel' ($cd.Range('C44').Value2 -eq $x) "$($cd.Range('C44').Value2) vs $x"
    $p50 = $sum.Range('K5').Value2
    Check 'P50 line sits at the right bin position' (Near $cd.Range('I8').Value2 (($p50 - $lo) / $w + 0.5) 0.0001) "$($cd.Range('I8').Value2)"
    Check 'S-curve at 50% equals the Summary P50' (Near $cd.Range('E55').Value2 $p50 0.001) "$($cd.Range('E55').Value2) vs $p50"
    Check 'No target typed: target line is #N/A (not drawn)' ($cd.Range('I14').Text -eq '#N/A')
    $sum.Range('P5').Value2 = $p50
    $below = $xl.WorksheetFunction.CountIf($col, '<=' + [string]$p50) / 5000
    Check 'Target = P50: chance at or below about 50% and matches COUNTIF' ((Near $sum.Range('Q5').Value2 $below 0.00001) -and (Near $sum.Range('Q5').Value2 0.5 0.002)) "$($sum.Range('Q5').Value2)"
    Check 'Chance above = 1 - chance at or below' (Near $sum.Range('R5').Value2 (1 - $below) 0.00001)
    Check 'Typing a target moves the chart line (no longer #N/A)' ($cd.Range('I14').Text -ne '#N/A')
    $png = Join-Path $env:TEMP 'illsim_hist.png'; Remove-Item $png -EA SilentlyContinue
    [void]$ch.Export($png)
    Check 'Histogram exports to a picture' ((Test-Path $png) -and ((Get-Item $png).Length -gt 3000))
    Remove-Item $png -EA SilentlyContinue
    # --- phase 4: Sensitivity sheet (tornado) ---
    $sn = $rb.Worksheets('Sensitivity')
    Check 'Sensitivity: Revenue table lists Volume first, then Price' (($sn.Range('A4').Value2 -eq 'Revenue') -and ($sn.Range('A6').Value2 -eq 'Volume') -and ($sn.Range('A7').Value2 -eq 'Price'))
    Check 'Sensitivity: rank correlations near +0.77 (Volume) and +0.61 (Price)' ((Near $sn.Range('B6').Value2 0.77 0.04) -and (Near $sn.Range('B7').Value2 0.61 0.04)) "$($sn.Range('B6').Value2) / $($sn.Range('B7').Value2)"
    Check 'Sensitivity: shares of influence add to 100%' (Near ($sn.Range('C6').Value2 + $sn.Range('C7').Value2) 1 1e-9)
    $tb = $xl.Workbooks.Add(); $tw = $tb.Worksheets(1)
    [void]$raw.Range('B2:B5001').Copy($tw.Range('A1'))
    [void]$raw.Range('D2:D5001').Copy($tw.Range('B1'))
    $tw.Range('C1:C5000').Formula = '=RANK.AVG(A1,A$1:A$5000,1)'; $tw.Range('D1:D5000').Formula = '=RANK.AVG(B1,B$1:B$5000,1)'
    $exp = $xl.WorksheetFunction.Correl($tw.Range('C1:C5000'), $tw.Range('D1:D5000'))
    $tb.Close($false)
    Check 'Sensitivity: Price vs Revenue matches Excel RANK.AVG + CORREL on the real run' (Near $sn.Range('B7').Value2 $exp 1e-9) "got $($sn.Range('B7').Value2) vs $exp"
    Check 'Sensitivity: tornado chart (2 series) with a takeaway title' (($sn.ChartObjects().Count -eq 1) -and ($sn.ChartObjects('Tornado_1').Chart.SeriesCollection().Count -eq 2) -and ($sn.ChartObjects('Tornado_1').Chart.ChartTitle.Text -like 'Revenue: Volume matters most*')) $sn.ChartObjects('Tornado_1').Chart.ChartTitle.Text
    $png = Join-Path $env:TEMP 'illsim_tor.png'; Remove-Item $png -EA SilentlyContinue
    [void]$sn.ChartObjects('Tornado_1').Chart.Export($png)
    Check 'Tornado exports to a picture' ((Test-Path $png) -and ((Get-Item $png).Length -gt 3000))
    Remove-Item $png -EA SilentlyContinue
    $mean1 = $sum.Range('E5').Value2
    $rb.Close($false)

    # reproducible
    $m.Activate(); [void]$xl.Run($tag + 'Sim_Run', 5000)
    $rb2 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    Check 'Same seed -> identical results' ($rb2.Worksheets('Summary').Range('E5').Value2 -eq $mean1)
    $rb2.Close($false)

    # iterations from settings (ribbon box)
    [void]$xl.Run($tag + 'SaveSetting', 'Iterations', '300')
    $m.Activate(); [void]$xl.Run($tag + 'Sim_Run', 0)
    Check 'Iterations = 0 uses the Settings value (300)' ((RunM 'ST_LastDone') -eq 300)
    $xl.Workbooks.Item((RunM 'Sim_LastResultsName')).Close($false)
    [void]$xl.Run($tag + 'SaveSetting', 'SeedMode', 'Random')
    $m.Activate(); [void]$xl.Run($tag + 'Sim_Run', 300); $a1 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    $v1 = $a1.Worksheets('Summary').Range('E5').Value2; $a1.Close($false)
    Start-Sleep -Milliseconds 1100
    $m.Activate(); [void]$xl.Run($tag + 'Sim_Run', 300); $a2 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    $v2 = $a2.Worksheets('Summary').Range('E5').Value2; $a2.Close($false)
    Check 'Random seed mode gives different runs' ($v1 -ne $v2)
    [void]$xl.Run($tag + 'SaveSetting', 'SeedMode', 'Fixed')

    # outputs that error: ~50% of iterations (B2 > 100 -> #N/A)
    [void](RunM 'Setup_AddOutput' $ws.Range('B5'))
    $m.Activate(); [void]$xl.Run($tag + 'Sim_Run', 1000)
    $rb = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $sum = $rb.Worksheets('Summary')
    Check 'Error outputs are counted, not crashed on' ((Near $sum.Range('D6').Value2 500 80) -and (($sum.Range('C6').Value2 + $sum.Range('D6').Value2) -eq 1000)) "errors $($sum.Range('D6').Value2)"
    $rb.Close($false)

    # whole-number + clip
    [void](RunM 'Setup_AddInput' $ws.Range('B6') 'Normal' 50 20 0 '' 'Headcount' 30 70 $true)
    $ws.Range('B6').Value2 = 50
    [void](RunM 'Setup_AddInput' $ws.Range('B6') 'Normal' 50 20 0 '' 'Headcount' 30 70 $true)
    $m.Activate(); [void]$xl.Run($tag + 'Sim_Run', 500)
    $rb = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $raw = $rb.Worksheets('Raw Data')
    $mn = $xl.WorksheetFunction.Min($raw.Range('D2:D501')); $mx = $xl.WorksheetFunction.Max($raw.Range('D2:D501'))
    $allInt = $true; foreach ($c in $raw.Range('D2:D501').Value2) { if ($c -ne [math]::Floor($c)) { $allInt = $false; break } }
    Check 'Clip to min 30 / max 70' (($mn -ge 30) -and ($mx -le 70)) "min $mn max $mx"
    Check 'Whole-number input draws are integers' $allInt
    $rb.Close($false)

    # a failing run must still restore everything: protect the sheet so writes fail
    $ws.Range('B6').Value2 = 50
    $ws.Protect()
    $xl.Calculation = -4105
    $m.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 50)
    Check 'Run on a protected sheet fails cleanly' ($ok -eq $false)
    Check 'Failure message is shown to the user' ((RunM 'ST_LastError') -match 'error')
    Check 'After failure: calc mode back to automatic' ($xl.Calculation -eq -4105)
    Check 'After failure: inputs unchanged' (($ws.Range('B2').Value2 -eq 100) -and ($ws.Range('B3').Value2 -eq 1000))
    Check 'After failure: screen updating back on' ($xl.ScreenUpdating -eq $true)
    $ws.Unprotect()

    # restore inputs from the saved originals
    $ws.Range('B2').Value2 = 7
    $n = RunM 'Setup_RestoreInputs' $m
    Check 'Restore Inputs puts the saved originals back' (($ws.Range('B2').Value2 -eq 100) -and ($n -ge 2)) "n=$n B2=$($ws.Range('B2').Value2)"

    # refuses a formula that appeared after setup
    $ws.Range('B3').Formula = '=500+500'
    $ok = $xl.Run($tag + 'Sim_Run', 50)
    Check 'Run refuses an input that became a formula' (($ok -eq $false) -and ((RunM 'ST_LastError') -match 'formula'))
    $ws.Range('B3').Value2 = 1000


    # --- phase 2: preview, Add Input window, Manager, markers ------------------------
    $pv = RunM 'ST_Preview' 'Normal' 100 10 0 ''
    Check 'Preview stats: Normal(100,10) mean / P10 / P90' ((Near $pv[0] 100 0.6) -and (Near $pv[1] 87.2 1.0) -and (Near $pv[3] 112.8 1.0)) "got $($pv[0]) $($pv[1]) $($pv[3])"
    Check 'Preview picture is a 24-bit BMP of the right size' ($pv[4] -eq (54 + 300 * 3 * 112)) "len $($pv[4])"
    $m3 = $xl.Workbooks.Add(); $xl.Calculation = -4105; $w3 = $m3.Worksheets(1); $w3.Name = 'M3'
    $w3.Range('A2').Value2 = 'Rent'; $w3.Range('B2').Value2 = 100
    $w3.Range('A3').Value2 = 'Salary'; $w3.Range('B3').Value2 = 200
    $w3.Range('A4').Value2 = 'Total'; $w3.Range('B4').Formula = '=B2+B3'
    $w3.Range('B5').Value2 = 50
    $w3.Range('D2').Value2 = 10; $w3.Range('D3').Value2 = 30
    [void]$w3.Range('B2').FormatConditions.Add(1, 5, '=50')       # the user's own conditional format
    $r = (RunM 'ST_InputForm' $w3.Range('B2:B3') 'PERT' 90 100 110 '' $true) -split '\|'
    Check 'Add Input window: preview line shows mean / P10 / P50 / P90' ($r[0] -match '^Mean .*P10 .*P50 .*P90 ') $r[0]
    Check 'Add Input window: saves both selected cells' (($r[1] -eq '') -and ((RunM 'Setup_InputCount' $m3) -eq 2)) "msg '$($r[1])'"
    $sh = $m3.Worksheets('_ILLSim')
    Check 'Scale-to-each-cell: first cell keeps 90/100/110' (($sh.Range('E2').Value2 -eq 90) -and ($sh.Range('F2').Value2 -eq 100) -and ($sh.Range('G2').Value2 -eq 110))
    Check 'Scale-to-each-cell: second cell (200) scales to 180/200/220' (Near $sh.Range('E3').Value2 180 1e-9) "E3=$($sh.Range('E3').Value2)"
    Check 'Add Input window reports bad numbers (PERT 10,5,1)' (((RunM 'ST_InputForm' $w3.Range('B5') 'PERT' 10 5 1 '' $false) -split '\|')[1] -match 'min')
    $r = (RunM 'ST_InputForm' $w3.Range('D2:D3') 'Discrete' 0 0 0 '9:0.5;11:0.5' $true) -split '\|'
    Check 'Discrete values scale with the cell (10 -> 9/11, 30 -> 27/33)' (($m3.Worksheets('_ILLSim').Range('H4').Value2 -eq '9:0.5;11:0.5') -and ($m3.Worksheets('_ILLSim').Range('H5').Value2 -eq '27:0.5;33:0.5')) "H5=$($m3.Worksheets('_ILLSim').Range('H5').Value2)"
    $ld = RunM 'ST_InputFormLoad' $w3.Range('B3')
    Check 'Opening the window on an existing input loads its numbers' ($ld -eq 'PERT|180|200|220') "got '$ld'"
    [void](RunM 'Setup_AddOutput' $w3.Range('B4'))
    Check 'Markers: input cell gets purple rule, user''s own rule kept' (($w3.Range('B2').FormatConditions.Count -eq 2) -and ($w3.Range('B3').FormatConditions.Count -eq 1))
    Check 'Markers: output cell gets a green rule' ($w3.Range('B4').FormatConditions.Count -eq 1)
    Check 'Markers: purple rule sits first so it shows' ($w3.Range('B2').FormatConditions.Item(1).Interior.Color -eq (228 + 214 * 256 + 246 * 65536))
    Check 'Manager lists 4 inputs and 1 output = 5 rows' ((RunM 'ST_ManagerRows' $m3) -eq 5)
    $list = $xl.Run($tag + 'Setup_List', $m3)
    Check 'Setup_List: first row is the Rent input, last row the Total output' (($list.GetValue(1, 2) -eq 'Rent') -and ($list.GetValue(5, 1) -eq 'Output') -and ($list.GetValue(5, 2) -eq 'Total'))
    [void](RunM 'Setup_RemoveRow' $m3 $false 4)
    [void](RunM 'Setup_RemoveRow' $m3 $false 4)
    Check 'Removing the two D inputs leaves 2 inputs' ((RunM 'Setup_InputCount' $m3) -eq 2)
    [void](RunM 'ST_ManagerToggle' $m3 1)
    Check 'Turn Off: Rent shows No and loses its marker (user rule stays)' (((($xl.Run($tag + 'Setup_List', $m3)).GetValue(1, 6)) -eq 'No') -and ($w3.Range('B2').FormatConditions.Count -eq 1))
    $m3.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 200)
    $rb = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    Check 'A turned-off input is left alone by the run' (($ok -eq $true) -and ($rb.Worksheets('Raw Data').Range('B1').Value2 -eq 'IN: Salary') -and ($rb.Worksheets('Raw Data').Range('C1').Value2 -like 'OUT:*') -and ($w3.Range('B2').Value2 -eq 100))
    $rb.Close($false)
    [void](RunM 'ST_ManagerRemove' $m3 2)
    Check 'Manager Remove deletes the Salary input and its marker' (((RunM 'Setup_InputCount' $m3) -eq 1) -and ($w3.Range('B3').FormatConditions.Count -eq 0))
    [void](RunM 'ST_ManagerToggle' $m3 1)
    Check 'Turn On puts the marker back' ($w3.Range('B2').FormatConditions.Count -eq 2)
    [void](RunM 'Setup_RemoveMarkers' $m3)
    Check 'Remove markers leaves only the user''s own rule' (($w3.Range('B2').FormatConditions.Count -eq 1) -and ($w3.Range('B4').FormatConditions.Count -eq 0))
    [void](RunM 'Setup_ApplyMarkers' $m3)
    Check 'Apply markers puts them back' (($w3.Range('B2').FormatConditions.Count -eq 2) -and ($w3.Range('B4').FormatConditions.Count -eq 1))
    $ca = RunM 'ST_ClearAll' $m3
    Check 'Clear Setup runs without error' ($ca -eq 'ok') $ca
    $gone = $true; foreach ($sht in $m3.Worksheets) { if ($sht.Name -eq '_ILLSim') { $gone = $false } }
    Check 'Clear Setup removes the setup sheet and every marker, keeps the user rule' ($gone -and ($w3.Range('B2').FormatConditions.Count -eq 1) -and ($w3.Range('B4').FormatConditions.Count -eq 0) -and ($w3.Range('B2').Value2 -eq 100))
    $m3.Close($false)

    # refuses to simulate with no setup / on the add-in
    $m2 = $xl.Workbooks.Add(); $m2.Activate()
    $ok = $xl.Run($tag + 'Sim_Run', 50)
    Check 'Run with no setup is refused with guidance' (($ok -eq $false) -and ((RunM 'ST_LastError') -match 'No inputs'))
    $m2.Close($false)

    # --- phase 4: three known drivers, a negative one, run through the engine ---
    $m4 = $xl.Workbooks.Add(); $w4 = $m4.Worksheets(1); $w4.Name = 'Drivers'
    $w4.Range('A2').Value2 = 'A'; $w4.Range('B2').Value2 = 1
    $w4.Range('A3').Value2 = 'B'; $w4.Range('B3').Value2 = 1
    $w4.Range('A4').Value2 = 'C'; $w4.Range('B4').Value2 = 1
    $w4.Range('A5').Value2 = 'Result'; $w4.Range('B5').Formula = '=3*B2+B3-2*B4'
    foreach ($a in 'B2','B3','B4') { [void](RunM 'Setup_AddInput' $w4.Range($a) 'Normal' 0 10 0) }
    [void](RunM 'Setup_AddOutput' $w4.Range('B5'))
    $m4.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 4000)
    $rb4 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $s4 = $rb4.Worksheets('Sensitivity')
    Check 'Drivers: order is A, C, B (strongest first)' (($s4.Range('A6').Value2 -eq 'A') -and ($s4.Range('A7').Value2 -eq 'C') -and ($s4.Range('A8').Value2 -eq 'B'))
    Check 'Drivers: A = +0.80, C = -0.53, B = +0.27 (known from the formula)' ((Near $s4.Range('B6').Value2 0.802 0.03) -and (Near $s4.Range('B7').Value2 -0.535 0.03) -and (Near $s4.Range('B8').Value2 0.267 0.03)) "$($s4.Range('B6').Value2) $($s4.Range('B7').Value2) $($s4.Range('B8').Value2)"
    Check 'Drivers: C reads as higher input, lower output; chart columns split up/down' (($s4.Range('D7').Value2 -like '*lower*') -and ($s4.Range('E7').Value2 -eq 0) -and ($s4.Range('F7').Value2 -lt -0.4) -and ($s4.Range('E6').Value2 -gt 0.7))
    $rb4.Close($false)
    # an input that never varies (sd 0) and an output with no variation do not break it
    [void](RunM 'Setup_AddInput' $w4.Range('B3') 'Normal' 5 0 0)
    $m4.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 300)
    $rb4 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $s4 = $rb4.Worksheets('Sensitivity')
    $zeroRow = 0; foreach ($r in 6,7,8) { if ($s4.Cells($r, 1).Value2 -eq 'B') { $zeroRow = $r } }
    Check 'Constant input gets correlation 0 (no divide-by-zero)' (($ok -eq $true) -and ($zeroRow -gt 0) -and ($s4.Cells($zeroRow, 2).Value2 -eq 0)) "row $zeroRow"
    $rb4.Close($false)
    [void](RunM 'ST_ClearAll' $m4)
    $m4.Close($false)

    # --- phase 4: Add Input window with the new distributions ---
    $m6 = $xl.Workbooks.Add(); $w6 = $m6.Worksheets(1); $w6.Name = 'Dists'
    $w6.Range('B2').Value2 = 100; $w6.Range('B3').Value2 = 200
    $r = RunM 'ST_InputForm' $w6.Range('B2:B3') 'Binomial' 400 0.12 0 '' $true
    $parts = $r -split '\|'
    Check 'Add Input window: Binomial preview shows a mean near 48' ($parts[0] -match 'mean 4[6-9]') $parts[0]
    Check 'Add Input window: Binomial saved on both cells without scaling the probability' (($parts[1] -eq '') -and ((RunM 'Setup_InputCount' $m6) -eq 2) -and ($m6.Worksheets('_ILLSim').Range('F2').Value2 -eq 0.12) -and ($m6.Worksheets('_ILLSim').Range('F3').Value2 -eq 0.12) -and ($m6.Worksheets('_ILLSim').Range('E3').Value2 -eq 400)) "$r"
    $r = RunM 'ST_InputForm' $w6.Range('B2') 'Binomial' 400 1.5 0 '' $false
    Check 'Add Input window: bad probability is explained, not saved' (($r -match 'probability') -and ($r -match '\|.+\|' -or $r.Length -gt 20)) $r
    foreach ($d in @(@('Bernoulli',0.15,0,0), @('Poisson',4,0,0), @('Beta',12,88,0))) {
        $r = RunM 'ST_InputForm' $w6.Range('B2') $d[0] $d[1] $d[2] $d[3] '' $false
        Check "Add Input window: $($d[0]) previews and saves" ((($r -split '\|')[0] -match 'mean') -and (($r -split '\|')[1] -eq '')) $r
    }
    $load = RunM 'ST_InputFormLoad' $w6.Range('B2')
    Check 'Reopening on a Beta input loads Beta|12|88' ($load -like 'Beta|12|88*') $load
    [void](RunM 'ST_ClearAll' $m6); $m6.Close($false)

    # --- phase 4: Attrition Helper ---
    $m5 = $xl.Workbooks.Add(); $w5 = $m5.Worksheets(1); $w5.Name = 'Attr'
    $w5.Range('A2').Value2 = 'Leavers FY'
    $r = RunM 'ST_Attrition' $w5.Range('B2') '400' '12%'
    Check 'Attrition Helper: one cell previews Binomial(400, 12.0%) with about 48 leavers' (($r[0] -match 'Binomial\(400, 12\.0%\)') -and ($r[0] -match '48\.0') -and ($r[1].Trim() -eq '')) "$($r[0]) / $($r[1])"
    $sh = $m5.Worksheets('_ILLSim')
    Check 'Attrition Helper: saved as Binomial(400, 0.12), whole numbers, empty cell starts at 48' (($sh.Range('D2').Value2 -eq 'Binomial') -and ($sh.Range('E2').Value2 -eq 400) -and (Near $sh.Range('F2').Value2 0.12 1e-12) -and ($sh.Range('K2').Value2 -eq 1) -and ($w5.Range('B2').Value2 -eq 48))
    foreach ($t in '12', '0.12', ' 12 % ') {
        $r = RunM 'ST_Attrition' $w5.Range('B2') '400' $t
        Check "Attrition Helper: '$t' all mean 12%" ($r[0] -match '12\.0%') $r[0]
    }
    $r = RunM 'ST_Attrition' $w5.Range('B2') '12.5' '12%'
    Check 'Attrition Helper: refuses a fractional headcount' ($r[1] -match 'whole number') $r[1]
    $r = RunM 'ST_Attrition' $w5.Range('B2') '400' '150%'
    Check 'Attrition Helper: refuses 150%' ($r[1] -match 'between 0% and 100%') $r[1]
    $r = RunM 'ST_Attrition' $w5.Range('B2:B6') '400' '12%'
    Check 'Attrition Helper: 5 cells refused with guidance' (($r[1] -match '1 cell') -and ($r[0] -match '1 cell')) "$($r[0]) / $($r[1])"
    $w5.Range('D4').Formula = '=1+1'
    $r = RunM 'ST_Attrition' $w5.Range('D4') '400' '12%'
    Check 'Attrition Helper: refuses a formula cell' ($r[1] -match 'formula') $r[1]
    [void](RunM 'ST_ClearAll' $m5)
    $r = RunM 'ST_Attrition' $w5.Range('B8:M8') '400' '12%'
    $sh = $m5.Worksheets('_ILLSim'); $pm = 1 - [math]::Pow(0.88, 1/12)
    Check 'Attrition Helper: 12 cells = 12 monthly Binomials at 1 - 0.88^(1/12)' (($r[1].Trim() -eq '') -and ((RunM 'Setup_InputCount' $m5) -eq 12) -and (Near $sh.Range('F2').Value2 $pm 1e-12) -and (Near $sh.Range('F13').Value2 $pm 1e-12) -and ($sh.Range('C2').Value2 -eq 'Leavers, month 1') -and ($sh.Range('C13').Value2 -eq 'Leavers, month 12')) $r[0]
    Check 'Attrition Helper: monthly preview names the monthly rate' ($r[0] -match '1\.06%') $r[0]
    $w5.Range('B9').Formula = '=SUM(B8:M8)'
    [void](RunM 'Setup_AddOutput' $w5.Range('B9'))
    $m5.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 3000)
    $rb5 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $s5 = $rb5.Worksheets('Summary')
    $exp5 = 12 * 400 * $pm
    Check 'Attrition run: total leavers mean matches 12 x 400 x monthly rate (about 50.9)' (($ok -eq $true) -and (Near $s5.Range('E5').Value2 $exp5 0.35)) "got $($s5.Range('E5').Value2) vs $exp5"
    Check 'Attrition run: total leavers are whole numbers, sd about 7' ((Near $s5.Range('F5').Value2 ([math]::Sqrt(12 * 400 * $pm * (1 - $pm))) 0.4) -and ($rb5.Worksheets('Raw Data').Range('N2').Value2 -eq [math]::Floor($rb5.Worksheets('Raw Data').Range('N2').Value2))) "sd $($s5.Range('F5').Value2)"
    $rb5.Close($false)
    [void](RunM 'ST_ClearAll' $m5); $m5.Close($false)
    $m.Activate()


    # ================= phase 5: correlation, Latin Hypercube, progress =================
    $worst = 0; $worstRel = 0
    foreach ($x in -9, -7.5, -6, -4, -3, -2, -1, -0.5, -0.1, 0, 0.1, 0.5, 1, 2, 3, 4, 6, 7.5, 9) {
        $e = $xl.WorksheetFunction.Norm_S_Dist($x, $true); $g = RunM 'ST_NormCdf' $x
        if ([math]::Abs($g - $e) -gt $worst) { $worst = [math]::Abs($g - $e) }
        if ($e -gt 0 -and $e -lt 0.5) { $rel = [math]::Abs($g - $e) / $e; if ($rel -gt $worstRel) { $worstRel = $rel } }
    }
    Check 'NormCdf matches NORM.S.DIST (abs error < 1e-14; relative < 1e-7 even at 9 sigma)' (($worst -lt 1e-14) -and ($worstRel -lt 1e-7)) "abs $worst rel $worstRel"
    $r = RunM 'ST_Chol' 0.5 0.3 0.2
    Check 'Cholesky factor reproduces a 3x3 correlation matrix' (($r[0] -eq $true) -and ($r[1] -lt 1e-14)) "$($r[1])"
    $r = RunM 'ST_Chol' 0.9 0.9 -0.9
    Check 'Cholesky refuses 0.9 / 0.9 / -0.9 (not possible together)' ($r[0] -eq $false)

    function SpearmanOf($rawSheet, $colX, $colY, $n) {
        $tb = $xl.Workbooks.Add(); $tw = $tb.Worksheets(1)
        [void]$rawSheet.Range("$($colX)2:$($colX)$($n + 1)").Copy($tw.Range('A1'))
        [void]$rawSheet.Range("$($colY)2:$($colY)$($n + 1)").Copy($tw.Range('B1'))
        $tw.Range("C1:C$n").Formula = "=RANK.AVG(A1,A`$1:A`$$n,1)"; $tw.Range("D1:D$n").Formula = "=RANK.AVG(B1,B`$1:B`$$n,1)"
        $v = $xl.WorksheetFunction.Correl($tw.Range("C1:C$n"), $tw.Range("D1:D$n"))
        $tb.Close($false); $v
    }

    $m7 = $xl.Workbooks.Add(); $w7 = $m7.Worksheets(1); $w7.Name = 'Corr'
    $w7.Range('A2').Value2 = 'A'; $w7.Range('B2').Value2 = 0
    $w7.Range('A3').Value2 = 'B'; $w7.Range('B3').Value2 = 0
    $w7.Range('A4').Value2 = 'C'; $w7.Range('B4').Value2 = 10
    $w7.Range('A5').Value2 = 'A+B'; $w7.Range('B5').Formula = '=B2+B3'
    [void](RunM 'Setup_AddInput' $w7.Range('B2') 'Normal' 0 10 0)
    [void](RunM 'Setup_AddInput' $w7.Range('B3') 'Normal' 0 10 0)
    [void](RunM 'Setup_AddInput' $w7.Range('B4') 'Discrete' 0 0 0 '5:0.25;10:0.5;15:0.25')
    [void](RunM 'Setup_AddOutput' $w7.Range('B5'))

    $r = RunM 'ST_CorrAdd' $m7 1 1 0.5
    Check 'Correlations: an input cannot be paired with itself' ($r[0] -match 'two different') $r[0]
    $r = RunM 'ST_CorrAdd' $m7 1 2 1
    Check 'Correlations: +1 is refused with a plain explanation' ($r[0] -match 'below \+1') $r[0]
    $r = RunM 'ST_CorrAdd' $m7 1 9 0.5
    Check 'Correlations: a missing input is refused' ($r[0] -match 'Pick two') $r[0]
    $r = RunM 'ST_CorrAdd' $m7 1 2 0.6
    Check 'Correlations window: A-B at +0.60 is saved and listed' (($r[0].Trim() -eq '') -and ($r[1] -eq 1) -and ($r[2] -match '\+0\.60') -and ($r[3] -eq 3)) "$($r[2])"
    $r = RunM 'ST_CorrAdd' $m7 2 1 0.4
    Check 'Correlations: the same pair in the other order updates it, no duplicate' (($r[1] -eq 1) -and ($r[2] -match '\+0\.40')) "$($r[2])"
    $r = RunM 'ST_CorrAdd' $m7 1 2 0.6
    Check 'Correlations: setting it back to 0.60' ($r[2] -match '\+0\.60')
    Check 'Correlation is stored on the setup sheet (U:W)' (($m7.Worksheets('_ILLSim').Range('W2').Value2 -eq 0.6) -and ($m7.Worksheets('_ILLSim').Range('U2').Value2 -eq 'Corr!B2'))

    $m7.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 4000)
    $rb7 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $s7 = $rb7.Worksheets('Summary'); $raw7 = $rb7.Worksheets('Raw Data')
    $rs = SpearmanOf $raw7 'B' 'C' 4000
    Check 'Correlated run: A and B come out with rank correlation 0.60 (measured by Excel)' (($ok -eq $true) -and (Near $rs 0.6 0.03)) "got $rs"
    $pr = 2 * [math]::Sin([math]::PI * 0.6 / 6)
    $expSd = 10 * [math]::Sqrt(2 * (1 + $pr))
    Check "Correlated run: sd of A+B is about $([math]::Round($expSd,1)) (14.1 if they were independent)" (Near $s7.Range('F5').Value2 $expSd 0.7) "got $($s7.Range('F5').Value2)"
    $iA = $s7.Range('A10:H12').Value2
    Check 'Correlated run: each input keeps its own mean 0 / sd 10 (drawn mean near 0)' ((Near $s7.Range('F10').Value2 0 0.6) -and (Near $s7.Range('F11').Value2 0 0.6)) "$($s7.Range('F10').Value2) $($s7.Range('F11').Value2)"
    $log = $rb7.Worksheets('Run Log'); $logText = ($log.Range('A3:B20').Value2 | ForEach-Object { $_ }) -join '|'
    Check 'Run Log records the copula and the pair count' (($logText -match 'Gaussian copula') -and ($logText -match 'Correlated pairs\|1')) $logText
    $rb7.Close($false)

    # a negative pair plus a pair with the Discrete input
    [void](RunM 'ST_CorrAdd' $m7 1 2 -0.5)
    [void](RunM 'ST_CorrAdd' $m7 1 3 0.7)
    $m7.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 4000)
    $rb7 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $raw7 = $rb7.Worksheets('Raw Data'); $s7 = $rb7.Worksheets('Summary')
    $rAB = SpearmanOf $raw7 'B' 'C' 4000; $rAC = SpearmanOf $raw7 'B' 'D' 4000
    Check 'Negative pair: A-B comes out near -0.50' (($ok -eq $true) -and (Near $rAB -0.5 0.03)) "got $rAB"
    Check 'Normal-to-Discrete pair: A-C clearly positive (ties limit it, so 0.55 to 0.72)' (($rAC -gt 0.55) -and ($rAC -lt 0.72)) "got $rAC"
    Check 'Discrete input still only takes its 3 values' (($xl.WorksheetFunction.CountIf($raw7.Range('D2:D4001'), 5) + $xl.WorksheetFunction.CountIf($raw7.Range('D2:D4001'), 10) + $xl.WorksheetFunction.CountIf($raw7.Range('D2:D4001'), 15)) -eq 4000)
    Check 'Discrete proportions stay 25% / 50% / 25% under correlation' ((Near ($xl.WorksheetFunction.CountIf($raw7.Range('D2:D4001'), 10) / 4000) 0.5 0.03))
    Check 'Correlated run restores the original inputs' (($w7.Range('B2').Value2 -eq 0) -and ($w7.Range('B3').Value2 -eq 0) -and ($w7.Range('B4').Value2 -eq 10))
    $rb7.Close($false)

    # impossible set
    [void](RunM 'ST_CorrAdd' $m7 1 2 0.9); [void](RunM 'ST_CorrAdd' $m7 2 3 0.9); [void](RunM 'ST_CorrAdd' $m7 1 3 -0.9)
    $m7.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 200)
    Check 'Impossible correlations (0.9, 0.9, -0.9) are refused with an explanation' (($ok -eq $false) -and ((RunM 'ST_LastError') -match "can't all be true")) (RunM 'ST_LastError')
    Check 'After a refused run nothing was changed' (($w7.Range('B2').Value2 -eq 0) -and ($xl.Calculation -eq -4105))

    # turned-off input: its pairs are skipped, the run still works
    [void](RunM 'ST_CorrAdd' $m7 1 3 0)         # remove A-C
    [void](RunM 'ST_CorrAdd' $m7 2 3 0)         # remove B-C
    $m7.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 200)
    Check 'Removing pairs with correlation 0 leaves a runnable set' ($ok -eq $true) (RunM 'ST_LastError')
    $xl.Workbooks.Item((RunM 'Sim_LastResultsName')).Close($false)
    Check 'A pair is dropped when its input is removed (Manager remove)' ((RunM 'ST_CorrCount' $m7) -ge 1)
    [void](RunM 'ST_ManagerRemove' $m7 2)       # list row 2 = input B
    Check 'Removing input B also removes its pair(s)' ((RunM 'ST_CorrCount' $m7) -eq 0) (RunM 'ST_CorrCount' $m7)
    $r = RunM 'ST_CorrAdd' $m7 1 2 0.3
    Check 'Correlations window works on the remaining two inputs' (($r[3] -eq 2) -and ($r[1] -eq 1))
    $r = RunM 'ST_CorrRemove' $m7 1
    Check 'Correlations window: Remove empties the list' ($r -eq 0)
    [void](RunM 'ST_ClearAll' $m7); $m7.Close($false)

    # ---- Latin Hypercube ----
    $m8 = $xl.Workbooks.Add(); $w8 = $m8.Worksheets(1); $w8.Name = 'Lhs'
    $w8.Range('A2').Value2 = 'U'; $w8.Range('B2').Value2 = 0.5
    $w8.Range('A3').Value2 = 'Out'; $w8.Range('B3').Formula = '=B2*1'
    [void](RunM 'Setup_AddInput' $w8.Range('B2') 'Uniform' 0 1 0)
    [void](RunM 'Setup_AddOutput' $w8.Range('B3'))
    Check 'Sampling setting defaults to Simple' ((RunM 'Set_Sampling') -eq 'Simple')
    $m8.Activate(); [void]$xl.Run($tag + 'Sim_Run', 100)
    $rbS = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $rawS = $rbS.Worksheets('Raw Data')
    $allTen = $true; foreach ($k in 0..9) { if ($xl.WorksheetFunction.CountIfs($rawS.Range('B2:B101'), '>=' + ($k / 10), $rawS.Range('B2:B101'), '<' + (($k + 1) / 10)) -ne 10) { $allTen = $false } }
    Check 'Simple sampling: 100 draws are NOT perfectly spread (some decile is not 10)' (-not $allTen)
    $rbS.Close($false)
    [void]$xl.Run($tag + 'SaveSetting', 'Sampling', 'LHS')
    Check 'Sampling setting reads back LHS' ((RunM 'Set_Sampling') -eq 'LHS')
    $m8.Activate(); [void]$xl.Run($tag + 'Sim_Run', 100)
    $rbL = $xl.Workbooks.Item((RunM 'Sim_LastResultsName')); $rawL = $rbL.Worksheets('Raw Data')
    $allTen = $true; foreach ($k in 0..9) { if ($xl.WorksheetFunction.CountIfs($rawL.Range('B2:B101'), '>=' + ($k / 10), $rawL.Range('B2:B101'), '<' + (($k + 1) / 10)) -ne 10) { $allTen = $false } }
    Check 'Latin Hypercube: every decile holds exactly 10 of 100 draws' $allTen
    Check 'Latin Hypercube: mean of 100 draws is within 0.004 of 0.5' (Near $xl.WorksheetFunction.Average($rawL.Range('B2:B101')) 0.5 0.004) "$($xl.WorksheetFunction.Average($rawL.Range('B2:B101')))"
    Check 'Latin Hypercube: min and max inside 0 to 1' (($xl.WorksheetFunction.Min($rawL.Range('B2:B101')) -gt 0) -and ($xl.WorksheetFunction.Max($rawL.Range('B2:B101')) -lt 1))
    $lg = ($rbL.Worksheets('Run Log').Range('A3:B20').Value2 | ForEach-Object { $_ }) -join '|'
    Check 'Run Log says Latin Hypercube' ($lg -match 'Latin Hypercube') $lg
    $mean1 = $xl.WorksheetFunction.Average($rawL.Range('B2:B101'))
    $rbL.Close($false)
    $m8.Activate(); [void]$xl.Run($tag + 'Sim_Run', 100)
    $rbL = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    Check 'Latin Hypercube is repeatable with the same seed' ($xl.WorksheetFunction.Average($rbL.Worksheets('Raw Data').Range('B2:B101')) -eq $mean1)
    $rbL.Close($false)
    [void]$xl.Run($tag + 'SaveSetting', 'Sampling', 'Simple')
    [void](RunM 'ST_ClearAll' $m8); $m8.Close($false)

    # LHS + correlation together; LHS accuracy on the revenue model
    [void]$xl.Run($tag + 'SaveSetting', 'Sampling', 'LHS')
    $m9 = $xl.Workbooks.Add(); $w9 = $m9.Worksheets(1); $w9.Name = 'Both'
    $w9.Range('A2').Value2 = 'Price'; $w9.Range('B2').Value2 = 100
    $w9.Range('A3').Value2 = 'Volume'; $w9.Range('B3').Value2 = 1000
    $w9.Range('A4').Value2 = 'Revenue'; $w9.Range('B4').Formula = '=B2*B3'
    [void](RunM 'Setup_AddInput' $w9.Range('B2') 'Normal' 100 10 0); [void](RunM 'Setup_AddInput' $w9.Range('B3') 'Uniform' 800 1200 0)
    [void](RunM 'Setup_AddOutput' $w9.Range('B4'))
    $m9.Activate(); [void]$xl.Run($tag + 'Sim_Run', 500)
    $rb9 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    $e1 = [math]::Abs($rb9.Worksheets('Summary').Range('E5').Value2 - 100000)
    Check 'Latin Hypercube on 500 iterations: revenue mean within 250 of 100,000 (simple sampling typically misses by ~700)' ($e1 -lt 250) "error $e1"
    $rb9.Close($false)
    [void](RunM 'ST_CorrAdd' $m9 1 2 -0.5)
    $m9.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 3000)
    $rb9 = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    $rs = SpearmanOf $rb9.Worksheets('Raw Data') 'B' 'C' 3000
    Check 'Latin Hypercube together with correlation: Price-Volume rank correlation near -0.50' (($ok -eq $true) -and (Near $rs -0.5 0.04)) "got $rs"
    $rb9.Close($false)
    [void]$xl.Run($tag + 'SaveSetting', 'Sampling', 'Simple')
    [void](RunM 'ST_ClearAll' $m9); $m9.Close($false)

    # ---- progress window ----
    $r = RunM 'ST_Progress' 200 50 10
    Check 'Progress window text: 50 of 200 (25%), 0:30 left' (($r[0] -match '50 of 200') -and ($r[0] -match '25%') -and ($r[0] -match 'About 0:30 left')) $r[0]
    Check 'Progress window Stop button sets Stopped' (($r[1] -eq $false) -and ($r[2] -eq $true))
    Check 'Progress clock formats h:mm:ss for long runs (3725 s = 1:02:05)' ($r[3] -eq '1:02:05') $r[3]
    $m10 = $xl.Workbooks.Add(); $w10 = $m10.Worksheets(1); $w10.Name = 'Prog'
    $w10.Range('A2').Value2 = 'Price'; $w10.Range('B2').Value2 = 100
    $w10.Range('A3').Value2 = 'Out'; $w10.Range('B3').Formula = '=B2*2'
    [void](RunM 'Setup_AddInput' $w10.Range('B2') 'Normal' 100 10 0); [void](RunM 'Setup_AddOutput' $w10.Range('B3'))
    $before = RunM 'ST_FormCount'
    [void](RunM 'ST_SetProgress' $true 0)
    $m10.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 400)
    Check 'Run with the progress window open completes all 400 iterations' (($ok -eq $true) -and ((RunM 'ST_LastDone') -eq 400))
    Check 'Progress window is closed again after the run' ((RunM 'ST_FormCount') -eq $before) "$before -> $(RunM 'ST_FormCount')"
    $xl.Workbooks.Item((RunM 'Sim_LastResultsName')).Close($false)
    [void](RunM 'ST_SetProgress' $true 120)
    $m10.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 400)
    $rbP = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    Check 'Pressing Stop in the progress window ends the run at that iteration (120) and still reports' (($ok -eq $true) -and ((RunM 'ST_LastDone') -eq 120) -and ($rbP.Worksheets('Run Log').Range('B8').Value2 -eq 'Yes')) "done $((RunM 'ST_LastDone'))"
    Check 'After Stop: window closed, input restored, calc mode restored' (((RunM 'ST_FormCount') -eq $before) -and ($w10.Range('B2').Value2 -eq 100) -and ($xl.Calculation -eq -4105))
    $rbP.Close($false)
    [void](RunM 'ST_SetProgress' $false 0)
    [void](RunM 'ST_ClearAll' $m10); $m10.Close($false)
    $m.Activate()


    # ================= phase 6: settings window, results into this workbook =================
    [void]$xl.Run($tag + 'SaveSetting', 'Iterations', '5000')
    $r = RunM 'ST_SettingsForm' '' '' ''
    Check 'Settings window loads the current settings (5,000 | fixed seed 12345 | simple | markers on | new workbook)' ($r[0] -eq '5,000|True|12345|False|True|False') $r[0]
    $r = RunM 'ST_SettingsForm' 'deep' '' ''
    Check 'Deep preset: 25,000 iterations with Latin Hypercube ticked' ($r[2] -like '25,000|*|True|*') $r[2]
    $r = RunM 'ST_SettingsForm' '' '20000' '777'
    Check 'Settings window saves and the engine settings read back (20,000 / seed 777)' (($r[1].Trim() -eq '') -and ((RunM 'Set_Iterations') -eq 20000) -and ((RunM 'Set_Seed') -eq 777) -and ((RunM 'Set_SeedIsFixed') -eq $true)) $r[1]
    $r = RunM 'ST_SettingsForm' 'deep' '' ''
    $r = RunM 'ST_SettingsForm' '' '1' '5'
    Check 'Settings window refuses 1 iteration' ($r[1] -match 'from 2 to') $r[1]
    $r = RunM 'ST_SettingsForm' '' '5000' '-5'
    Check 'Settings window refuses a negative seed' ($r[1] -match 'seed') $r[1]
    $r = RunM 'ST_SettingsForm' '' '5000.5' '5'
    Check 'Settings window refuses a fractional iteration count' ($r[1] -match 'whole number') $r[1]
    Check 'Refused values were not saved (still the last good value, 25,000 from the Deep preset)' ((RunM 'Set_Iterations') -eq 25000)
    [void]$xl.Run($tag + 'SaveSetting', 'Iterations', '5000'); [void]$xl.Run($tag + 'SaveSetting', 'Seed', '12345')

    $m11 = $xl.Workbooks.Add(); $w11 = $m11.Worksheets(1); $w11.Name = 'Model'
    $w11.Range('A2').Value2 = 'Price'; $w11.Range('B2').Value2 = 100
    $w11.Range('A3').Value2 = 'Volume'; $w11.Range('B3').Value2 = 1000
    $w11.Range('A4').Value2 = 'Revenue'; $w11.Range('B4').Formula = '=B2*B3'
    [void](RunM 'Setup_AddInput' $w11.Range('B2') 'Normal' 100 10 0); [void](RunM 'Setup_AddInput' $w11.Range('B3') 'Uniform' 800 1200 0)
    [void](RunM 'Setup_AddOutput' $w11.Range('B4'))
    [void]$xl.Run($tag + 'SaveSetting', 'ResultsTarget', 'This')
    Check 'Results target setting reads back (This)' ((RunM 'Set_ResultsHere') -eq $true)
    $wbCount = $xl.Workbooks.Count
    $m11.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 1000)
    $names = @(); foreach ($sh in $m11.Worksheets) { $names += $sh.Name }
    Check 'Results into this workbook: no new workbook opened' (($ok -eq $true) -and ($xl.Workbooks.Count -eq $wbCount)) "count $($xl.Workbooks.Count) vs $wbCount"
    Check 'Results into this workbook: six ILLSim sheets added after the model sheet' ((@($names | Where-Object { $_ -like 'ILLSim *' }).Count -eq 6) -and ($names -contains 'ILLSim Summary') -and ($names -contains 'ILLSim Charts') -and ($names -contains 'ILLSim Sensitivity') -and ($names -contains 'ILLSim Raw Data') -and ($names -contains 'ILLSim Chart Data') -and ($names -contains 'ILLSim Run Log')) ($names -join ', ')
    Check 'Results into this workbook: the model sheet and hidden setup are untouched' (($names[0] -eq 'Model') -and ($m11.Worksheets('_ILLSim').Visible -eq 2) -and ($w11.Range('B2').Value2 -eq 100) -and ($w11.Range('B4').Formula -eq '=B2*B3'))
    $sum = $m11.Worksheets('ILLSim Summary')
    Check 'Results into this workbook: summary numbers are right (1,000 iterations, mean near 100,000)' (($sum.Range('C5').Value2 -eq 1000) -and (Near $sum.Range('E5').Value2 100000 2500)) "$($sum.Range('C5').Value2) / $($sum.Range('E5').Value2)"
    Check 'Results into this workbook: charts were built' (($m11.Worksheets('ILLSim Charts').ChartObjects().Count -eq 2) -and ($m11.Worksheets('ILLSim Sensitivity').ChartObjects().Count -eq 1))
    $sum.Range('P5').Value2 = $sum.Range('K5').Value2
    Check 'Results into this workbook: typing a target works (chance at or below the median is about 50%)' (Near $sum.Range('Q5').Value2 0.5 0.01) "$($sum.Range('Q5').Value2)"
    Check 'Results into this workbook: the target line on the chart data follows (not #N/A)' ($m11.Worksheets('ILLSim Chart Data').Range('I14').Text -ne '#N/A')
    $lg = ($m11.Worksheets('ILLSim Run Log').Range('A3:B20').Value2 | ForEach-Object { $_ }) -join '|'
    Check 'Results into this workbook: the Run Log says so' ($lg -match 'Added to the model workbook') $lg
    $m11.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 500)
    $names = @(); foreach ($sh in $m11.Worksheets) { $names += $sh.Name }
    Check 'Running again replaces the ILLSim sheets (still six, now 500 iterations)' ((@($names | Where-Object { $_ -like 'ILLSim *' }).Count -eq 6) -and ($m11.Worksheets('ILLSim Summary').Range('C5').Value2 -eq 500)) ($names -join ', ')
    $w11.Activate(); [void]$xl.Run($tag + 'Sim_OpenResults')
    Check 'Open Last Results jumps to the ILLSim Summary sheet' ($m11.ActiveSheet.Name -eq 'ILLSim Summary') $m11.ActiveSheet.Name
    [void]$xl.Run($tag + 'SaveSetting', 'ResultsTarget', 'New')
    $m11.Activate(); $ok = $xl.Run($tag + 'Sim_Run', 200)
    $rbN = $xl.Workbooks.Item((RunM 'Sim_LastResultsName'))
    Check 'Switching back to New workbook opens a separate results workbook again' (($rbN.Name -ne $m11.Name) -and ($rbN.Worksheets('Summary').Range('C5').Value2 -eq 200))
    $rbN.Close($false)
    [void](RunM 'ST_ClearAll' $m11); $m11.Close($false)
    $m.Activate()

    $m.Close($false)
}
finally {
    $dog | Stop-Job -EA SilentlyContinue; $dog | Remove-Job -Force -EA SilentlyContinue
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    if ($xlPid) { Wait-Process -Id $xlPid -Timeout 20 -EA SilentlyContinue }
    Remove-Item $tmpRoot -Recurse -Force -EA SilentlyContinue
}
"`n$script:pass passed, $script:fail failed"
if ($script:fail -gt 0) { exit 1 }
