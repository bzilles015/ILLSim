# Builds the example models in examples\ (each with its inputs and outputs already set up), runs every one with
# the release add-in, and saves the numbers (docs\results.json) and chart pictures (docs\img\) that the PDF guides use.
#   pwsh -File tools\build-examples.ps1
# Uses a hidden Excel and a temporary settings folder, so it never touches your open workbooks or %APPDATA%\ILLSim.
param([string]$AddIn)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (-not $AddIn) { $AddIn = Join-Path $root 'build\ILLSim.xlam' }
$AddIn = (Resolve-Path $AddIn).Path
$exDir = Join-Path $root 'examples'; New-Item -ItemType Directory -Force $exDir | Out-Null
$imgDir = Join-Path $root 'docs\img'; New-Item -ItemType Directory -Force $imgDir | Out-Null
$tmpRoot = Join-Path $env:TEMP ("illsim_ex_" + [guid]::NewGuid().ToString('N').Substring(0, 8))

Add-Type -Namespace W -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
$xlPid = 0; [void][W.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$dog = Start-Job { param($p) Start-Sleep 900; Stop-Process -Id $p -Force -EA SilentlyContinue } -ArgumentList $xlPid
$M = [System.Reflection.Missing]::Value
$results = [ordered]@{}

function Fill($ws, $rows) {              # rows: @(label, value-or-formula, note, number format, isInput)
    $r = 4
    foreach ($row in $rows) {
        $ws.Cells($r, 1).Value2 = $row[0]
        if ($row[1] -is [string] -and $row[1].StartsWith('=')) { $ws.Cells($r, 2).Formula = $row[1] } else { $ws.Cells($r, 2).Formula = [string]$row[1] }
        $ws.Cells($r, 3).Value2 = $row[2]
        if ($row[3]) { $ws.Cells($r, 2).NumberFormat = $row[3] }
        if ($row[4]) { $ws.Cells($r, 2).Interior.Color = 0xF7EBDD }          # soft blue = typed in (RGB 221,235,247)
        $r++
    }
}
function Rng($ws, $label) { $f = $ws.Columns(1).Find($label, $M, -4163, 1); $ws.Cells($f.Row, 2) }
function AddIn($ws, $label, $dist, $p1, $p2, $p3, $extra = '', $whole = $false) {
    try { [void]$xl.Run("'$script:aiName'!Setup_AddInput", (Rng $ws $label), $dist, [double]$p1, [double]$p2, [double]$p3, $extra, '', $M, $M, $whole) } catch { if ($_.Exception.Message -notmatch "ptr") { throw } }
}
function AddOut($ws, $label) { try { [void]$xl.Run("'$script:aiName'!Setup_AddOutput", (Rng $ws $label)) } catch { if ($_.Exception.Message -notmatch "ptr") { throw } } }
function Frame($ws, $title, $story) {
    $ws.Range('A1').Value2 = $title; $ws.Range('A1').Font.Size = 14; $ws.Range('A1').Font.Bold = $true; $ws.Range('A1').Font.Color = 0xC07000
    $ws.Range('A2').Value2 = $story; $ws.Range('A2').Font.Italic = $true
    $ws.Columns(1).ColumnWidth = 38; $ws.Columns(2).ColumnWidth = 16; $ws.Columns(3).ColumnWidth = 90
    $ws.Range('A3:C3').Value2 = [object[]]('Item', 'Value', 'How it is used'); $ws.Range('A3:C3').Font.Bold = $true
    $ws.Range('A3:C3').Interior.Color = 0x64381F; $ws.Range('A3:C3').Font.Color = 0xFFFFFF
}
function Finish($name, $target, $outRow) {
    # run, read the numbers, type a target, export the pictures, close the results
    $wbm = $xl.ActiveWorkbook
    [void]$xl.Run("'$script:aiName'!Sim_Run", 10000)
    $rb = $xl.ActiveWorkbook
    $sum = $rb.Worksheets('Summary')
    $sum.Range("P5").Formula = [string]$target
    $o = [ordered]@{ target = $target }
    $o.output = $sum.Range('A5').Value2
    foreach ($k in @(@('mean','E'), @('sd','F'), @('min','G'), @('p5','H'), @('p10','I'), @('p25','J'), @('p50','K'), @('p75','L'), @('p90','M'), @('p95','N'), @('max','O'), @('below','Q'), @('above','R'))) { $o[$k[0]] = $sum.Range("$($k[1])5").Value2 }
    $o.iterations = $sum.Range('C5').Value2
    $o.output2 = $sum.Range('A6').Value2; if ($o.output2) { $o.mean2 = $sum.Range('E6').Value2; $o.sd2 = $sum.Range('F6').Value2; $o.p10_2 = $sum.Range('I6').Value2; $o.p50_2 = $sum.Range('K6').Value2; $o.p90_2 = $sum.Range('M6').Value2 }
    $drivers = @(); $sn = $rb.Worksheets('Sensitivity'); $r = 6
    while ($sn.Cells($r, 1).Value2 -and $drivers.Count -lt 6) { $drivers += [ordered]@{ input = $sn.Cells($r, 1).Value2; rho = [math]::Round($sn.Cells($r, 2).Value2, 3); share = [math]::Round($sn.Cells($r, 3).Value2, 3) }; $r++ }
    $o.drivers = $drivers
    $inputs = @()
    $hdr = $rb.Worksheets('Summary').Cells.Find('Random inputs').Row + 2
    while ($sum.Cells($hdr, 1).Value2) { $inputs += [ordered]@{ name = $sum.Cells($hdr, 1).Value2; dist = $sum.Cells($hdr, 3).Value2; params = $sum.Cells($hdr, 4).Value2 }; $hdr++ }
    $o.inputs = $inputs
    $ch = $rb.Worksheets('Charts')
    [void]$ch.ChartObjects('Hist_1').Chart.Export((Join-Path $imgDir "$name-hist.png"))
    [void]$ch.ChartObjects('SCurve_1').Chart.Export((Join-Path $imgDir "$name-scurve.png"))
    [void]$sn.ChartObjects('Tornado_1').Chart.Export((Join-Path $imgDir "$name-tornado.png"))
    $script:results[$name] = $o
    $rb.Close($false)
    $wbm.Activate()
}
function NewModel($title, $story, $rows) {
    $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets(1); $ws.Name = 'Model'
    Frame $ws $title $story
    Fill $ws $rows
    $ws.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
    $ws
}
try {
    $ai = $xl.Workbooks.Open($AddIn); $script:aiName = $ai.Name
    [void]$xl.Run("'$aiName'!SetSettingsRoot", $tmpRoot)
    foreach ($kv in @(@('Iterations', '10000'), @('SeedMode', 'Fixed'), @('Seed', '12345'), @('Sampling', 'Simple'), @('ResultsTarget', 'New'))) { [void]$xl.Run("'$aiName'!SaveSetting", $kv[0], $kv[1]) }

    # ---------- 00 starter ----------
    $ws = NewModel 'Starter: price x volume' 'The smallest possible model. Revenue = Price x Volume. Both are uncertain.' @(
        @('Price', 100, 'Random: Normal, mean 100, sd 10 (we know the average and the spread)', '#,##0.00', $true),
        @('Volume', 1000, 'Random: Uniform 800 to 1,200 (we only know the range)', '#,##0', $true),
        @('Revenue', '=B4*B5', 'OUTPUT: tracked in every iteration', '#,##0', $false))
    AddIn $ws 'Price' 'Normal' 100 10 0
    AddIn $ws 'Volume' 'Uniform' 800 1200 0
    AddOut $ws 'Revenue'
    $ws.Parent.SaveAs((Join-Path $exDir '00 Starter - price x volume.xlsx'), 51); Finish '00-starter' 100000 5

    # ---------- 01 headcount ----------
    $ws = NewModel 'Headcount and attrition (FY27)' 'How many people will we have at year end, given who leaves and how long backfills take?' @(
        @('Starting headcount', 400, 'Typed in. Not random.', '#,##0', $true),
        @('Planned new hires', 60, 'Typed in. Hired evenly through the year; each lands "time to hire" months after the req opens.', '#,##0', $true),
        @('Backfill policy (share of leavers we replace)', 0.9, 'Typed in.', '0%', $true),
        @('Budget ending headcount', 425, 'The number to beat. Type it as the Target on the results Summary.', '#,##0', $true),
        @('Leavers in the year', 48, 'Random: Binomial, 400 people each with a 12% chance (set up with the Attrition Helper), whole numbers', '#,##0', $true),
        @('Time to hire (months)', 2.5, 'Random: PERT min 1, most likely 2.5, max 5', '0.0', $true),
        @('New hires landed', '=B5*MAX(0,(12-B9)/12)', 'Planned hires x the share of the year left after the delay', '#,##0.0', $false),
        @('Backfills landed', '=B8*B7*MAX(0,(6-B9)/6)', 'Leavers leave on average mid-year, so six months minus the delay is what is left to fill them', '#,##0.0', $false),
        @('Ending headcount', '=B4-B8+B10+B11', 'OUTPUT 1', '#,##0.0', $false),
        @('Gap to budget headcount', '=B12-B7', 'OUTPUT 2 (negative = short of budget)', '#,##0.0;(#,##0.0)', $false))
    # row numbers: labels start at row 4 -> B4 start, B5 hires, B6 policy, B7 budget, B8 leavers, B9 ttH, B10 hires landed, B11 backfills, B12 ending, B13 gap
    $ws.Range('B10').Formula = '=B5*MAX(0,(12-B9)/12)'; $ws.Range('B11').Formula = '=B8*B6*MAX(0,(6-B9)/6)'; $ws.Range('B12').Formula = '=B4-B8+B10+B11'; $ws.Range('B13').Formula = '=B12-B7'
    AddIn $ws 'Leavers in the year' 'Binomial' 400 0.12 0 '' $true
    AddIn $ws 'Time to hire (months)' 'PERT' 1 2.5 5
    AddOut $ws 'Ending headcount'; AddOut $ws 'Gap to budget headcount'
    $ws.Parent.SaveAs((Join-Path $exDir '01 Headcount and attrition.xlsx'), 51); Finish '01-headcount' 425 12

    # ---------- 02 comp cost ----------
    $ws = NewModel 'Compensation cost vs budget (FY27)' 'What is the chance total comp lands under budget?' @(
        @('Existing employees', 300, 'Typed in.', '#,##0', $true),
        @('Average base salary', 120000, 'Typed in.', '#,##0', $true),
        @('Planned new hires', 20, 'Typed in. Planned to start on day one.', '#,##0', $true),
        @('New hire salary', 130000, 'Typed in.', '#,##0', $true),
        @('Merit effective share of the year', 0.75, 'Typed in: merit starts April 1, so 9 of 12 months.', '0%', $true),
        @('Comp budget', 47500000, 'The number to beat (type it as the Target).', '#,##0', $true),
        @('Merit increase %', 0.03, 'Random: Triangular min 2%, most likely 3%, max 4.5%', '0.0%', $true),
        @('Benefits and tax load %', 0.22, 'Random: Normal mean 22%, sd 1.5%', '0.0%', $true),
        @('New hire start slip (months)', 1, 'Random: Discrete  0 months 30% | 1 month 30% | 2 months 25% | 4 months 15%', '0', $true),
        @('Existing employee base cost', '=B4*B5*(1+B10*B8)', 'Salaries after merit', '#,##0', $false),
        @('New hire base cost', '=B6*B7*(12-B12)/12', 'Hires are paid only for the months they are here', '#,##0', $false),
        @('Total comp cost', '=(B13+B14)*(1+B11)', 'OUTPUT 1: (existing + new hires) x (1 + load)', '#,##0', $false),
        @('Variance to budget', '=B15-B9', 'OUTPUT 2 (positive = over budget)', '#,##0;(#,##0)', $false))
    $ws.Range('B13').Formula = '=B4*B5*(1+B10*B8)'; $ws.Range('B14').Formula = '=B6*B7*(12-B12)/12'; $ws.Range('B15').Formula = '=(B13+B14)*(1+B11)'; $ws.Range('B16').Formula = '=B15-B9'
    AddIn $ws 'Merit increase %' 'Triangular' 0.02 0.03 0.045
    AddIn $ws 'Benefits and tax load %' 'Normal' 0.22 0.015 0
    AddIn $ws 'New hire start slip (months)' 'Discrete' 0 0 0 '0:0.3;1:0.3;2:0.25;4:0.15'
    AddOut $ws 'Total comp cost'; AddOut $ws 'Variance to budget'
    $ws.Parent.SaveAs((Join-Path $exDir '02 Comp cost vs budget.xlsx'), 51); Finish '02-comp' 47500000 15

    # ---------- 03 vendor ----------
    $ws = NewModel 'Cloud vendor spend and renewal' 'Usage is unpredictable and the renewal price is still being negotiated.' @(
        @('Fixed platform fee (annual)', 150000, 'Typed in.', '#,##0', $true),
        @('Cloud budget', 2000000, 'The number to beat (type it as the Target).', '#,##0', $true),
        @('Monthly usage (units)', 8000, 'Random: Lognormal, mean 8,000, sd 2,000 (cannot go below zero, occasional big months)', '#,##0', $true),
        @('Renewal price per unit', 21, 'Random: Uniform $18 to $24 (still negotiating, no favorite)', '#,##0.00', $true),
        @('Commit discount %', 0.1, 'Random: Triangular min 5%, most likely 10%, max 15%', '0.0%', $true),
        @('Annual cloud spend', '=B4+12*B6*B7*(1-B8)', 'OUTPUT: fixed fee + 12 months of usage x price x (1 - discount)', '#,##0', $false))
    $ws.Range('B9').Formula = '=B4+12*B6*B7*(1-B8)'
    AddIn $ws 'Monthly usage (units)' 'Lognormal' 8000 2000 0
    AddIn $ws 'Renewal price per unit' 'Uniform' 18 24 0
    AddIn $ws 'Commit discount %' 'Triangular' 0.05 0.1 0.15
    AddOut $ws 'Annual cloud spend'
    $ws.Parent.SaveAs((Join-Path $exDir '03 Vendor spend and renewal.xlsx'), 51); Finish '03-vendor' 2000000 9

    # ---------- 04 revenue ----------
    $ws = NewModel 'Revenue: growth, churn and price (ARR)' 'Ending ARR depends on new business, churn and a price increase. Strong years also tend to churn less.' @(
        @('Starting ARR', 20000000, 'Typed in.', '#,##0', $true),
        @('ARR budget', 23500000, 'The number to beat (type it as the Target).', '#,##0', $true),
        @('New business growth %', 0.25, 'Random: Normal mean 25%, sd 6% (of starting ARR)', '0.0%', $true),
        @('Churn %', 0.12, 'Random: Beta alpha 24, beta 176 (a rate near 12%, tighter with more history)', '0.0%', $true),
        @('Price uplift %', 0.03, 'Random: Triangular min 0%, most likely 3%, max 6% (on retained customers)', '0.0%', $true),
        @('Ending ARR', '=B4*(1-B7)*(1+B8)+B4*B6', 'OUTPUT 1: retained base with the price increase, plus new business', '#,##0', $false),
        @('Net ARR growth %', '=B9/B4-1', 'OUTPUT 2', '0.0%', $false))
    $ws.Range('B9').Formula = '=B4*(1-B7)*(1+B8)+B4*B6'; $ws.Range('B10').Formula = '=B9/B4-1'
    AddIn $ws 'New business growth %' 'Normal' 0.25 0.06 0
    AddIn $ws 'Churn %' 'Beta' 24 176 0
    AddIn $ws 'Price uplift %' 'Triangular' 0 0.03 0.06
    AddOut $ws 'Ending ARR'; AddOut $ws 'Net ARR growth %'
    $wb4 = $ws.Parent
    # first without correlation (for the comparison in the guide), then with growth vs churn at -0.5
    $wb4.SaveAs((Join-Path $exDir '04 Revenue growth and churn.xlsx'), 51)
    Finish '04-revenue-independent' 23500000 9
    try { [void]$xl.Run("'$aiName'!Corr_Set", $wb4, 'Model!B6', 'Model!B7', -0.5) } catch { if ($_.Exception.Message -notmatch "ptr") { throw } }
    $wb4.Activate()
    Finish '04-revenue' 23500000 9
    $wb4.Save()

    # ---------- 05 risks ----------
    $ws = NewModel 'Risk events and contingency' 'A plan plus a few things that might go wrong. How much contingency should we hold?' @(
        @('Base plan cost', 10000000, 'Typed in. Costs if nothing goes wrong.', '#,##0', $true),
        @('Cost budget (plan + contingency)', 10800000, 'The number to beat (type it as the Target).', '#,##0', $true),
        @('Customer loss impact', 800000, 'Typed in: cost if the customer is lost.', '#,##0', $true),
        @('Monthly cost of a delayed hire', 60000, 'Typed in.', '#,##0', $true),
        @('Euro costs (in EUR)', 3000000, 'Typed in.', '#,##0', $true),
        @('Customer lost? (1 = yes)', 0, 'Random: Bernoulli, 15% chance', '0', $true),
        @('Hire delay (months)', 0, 'Random: Discrete  0 months 50% | 1 month 30% | 3 months 20%', '0', $true),
        @('USD per EUR', 1.08, 'Random: Normal mean 1.08, sd 0.04', '0.000', $true),
        @('Contract overrun', 150000, 'Random: Triangular min 0, most likely 150,000, max 600,000', '#,##0', $true),
        @('Total cost', '=B4+B6*B9+B7*B10+B8*(B11-1.08)+B12', 'OUTPUT: plan + loss + delay + euro costs above the planning rate + overrun', '#,##0', $false))
    $ws.Range('B13').Formula = '=B4+B6*B9+B7*B10+B8*(B11-1.08)+B12'
    AddIn $ws 'Customer lost? (1 = yes)' 'Bernoulli' 0.15 0 0
    AddIn $ws 'Hire delay (months)' 'Discrete' 0 0 0 '0:0.5;1:0.3;3:0.2'
    AddIn $ws 'USD per EUR' 'Normal' 1.08 0.04 0
    AddIn $ws 'Contract overrun' 'Triangular' 0 150000 600000
    AddOut $ws 'Total cost'
    $ws.Parent.SaveAs((Join-Path $exDir '05 Risk events and contingency.xlsx'), 51); Finish '05-risk' 10800000 13

    $results | ConvertTo-Json -Depth 8 | Set-Content (Join-Path $root 'docs\results.json') -Encoding UTF8
    "done: $($results.Count) runs"
} finally {
    try { foreach ($w in @($xl.Workbooks)) { try { $w.Close($false) } catch {} } } catch {}
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Stop-Job $dog -EA SilentlyContinue; Remove-Job $dog -Force -EA SilentlyContinue
    Remove-Item $tmpRoot -Recurse -Force -EA SilentlyContinue
}
