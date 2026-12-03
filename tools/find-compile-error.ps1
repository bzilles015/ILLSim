# Finds the VBA compile error in a built add-in.
#   pwsh -File tools\find-compile-error.ps1 -AddIn <file.xlam>
# A hidden Excel shows compile errors as a modal dialog that nothing can read through COM, so this
# starts the compile in a background job and reads the dialog text with UI Automation (read-only),
# then clicks OK so the job can finish and close its own Excel.
param([Parameter(Mandatory)][string]$AddIn)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$AddIn = (Resolve-Path $AddIn).Path
$pidFile = Join-Path $env:TEMP ("illsim_cc_" + [guid]::NewGuid().ToString('N').Substring(0, 6) + ".pid")
$job = Start-Job -ArgumentList $AddIn, $pidFile {
    param($f, $pidFile)
    Add-Type -Namespace W -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
    $xl = New-Object -ComObject Excel.Application
    try {
        $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
        $p = 0; [void][W.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$p)
        Set-Content $pidFile $p
        $wb = $xl.Workbooks.Open($f)
        $vbe = $xl.VBE; $vbe.ActiveVBProject = $wb.VBProject
        $ctl = $vbe.CommandBars.FindControl(1, 578)
        if ($ctl.Enabled) { $ctl.Execute() }
        'compile finished'
    } finally { try { $xl.Quit() } catch {} }
}
$deadline = (Get-Date).AddSeconds(90); $xlPid = $null; $found = $false
while ((Get-Date) -lt $deadline -and $job.State -eq 'Running') {
    if (-not $xlPid -and (Test-Path $pidFile)) { $xlPid = [int](Get-Content $pidFile) }
    if ($xlPid) {
        $root = [Windows.Automation.AutomationElement]::RootElement
        $cond = New-Object Windows.Automation.PropertyCondition ([Windows.Automation.AutomationElement]::ProcessIdProperty), $xlPid
        foreach ($w in $root.FindAll([Windows.Automation.TreeScope]::Children, $cond)) {
            foreach ($e in $w.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)) {
                if ($e.Current.Name -like 'Compile error*' -or $e.Current.Name -like 'Microsoft Visual Basic for Applications - *') {
                    if ($e.Current.Name -like 'Compile error*') {
                        "ERROR: " + ($e.Current.Name -replace "`r?`n", ' ')
                        $found = $true
                    } else { "in: " + $e.Current.Name }
                }
            }
            if ($found) {
                $ok = $w.FindFirst([Windows.Automation.TreeScope]::Descendants, (New-Object Windows.Automation.PropertyCondition ([Windows.Automation.AutomationElement]::NameProperty), 'OK'))
                if ($ok) { $ok.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke() }
            }
        }
        if ($found) { break }
    }
    Start-Sleep -Milliseconds 500
}
if (-not $found) { "no compile error dialog seen (job state: $($job.State))" }
Wait-Job $job -Timeout 30 | Out-Null
Receive-Job $job -ErrorAction SilentlyContinue | Out-Host
Remove-Job $job -Force -ErrorAction SilentlyContinue
Remove-Item $pidFile -ErrorAction SilentlyContinue
