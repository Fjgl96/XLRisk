<#
.SYNOPSIS
    Runs the XLRisk self tests of an add-in from a script, without clicking in Excel.

.DESCRIPTION
    Starts its own hidden Excel, loads the add-in and runs XLRiskSelfTestsUnattended:
    the same checks as the XLRiskSelfTests macro, without message boxes. Every check is
    written to a CSV report. The exit code is 0 when all checks passed, 1 when some
    failed, 2 when the tests did not finish in TimeoutSec and 3 when Excel showed a
    dialog (for example a compile error): its text is printed.

    The Excel you have open is not touched: the script works on an instance it starts
    and closes itself, and it only stops that instance. The add-in is not registered in
    Excel, nothing is saved, and the option "Trust access to the VBA project object
    model" is not needed (only build.ps1 needs it).

    A full run takes from a few minutes to a quarter of an hour, depending on the
    computer. Use Group to run the checks of one version while developing.
    Excel can stop answering in a session started by a script, in the interface code of
    Excel itself. When that happens (TimeoutSec) the run is repeated Retries times.
    Isolate runs every group in its own Excel and joins the reports: the longer a session,
    the more charts it draws and the more chances Excel has to stop answering.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam -Group "Version 1.3"

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam -Retries 2

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam -Isolate
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Addin,
    [string]$Report,
    [string]$Group,
    [int]$TimeoutSec = 900,
    [int]$Retries = 0,
    [switch]$Isolate,
    [switch]$Child,
    [string]$PidFile,
    [string]$ResultFile
)

$ErrorActionPreference = 'Stop'

function Write-Result([string]$Text) {
    if ($ResultFile) { Add-Content -Path $ResultFile -Value $Text -Encoding UTF8 }
    Write-Host $Text
}

if ($Child) {
    # ------------------------------------------------------------------ child
    $excel = $null
    $exitCode = 1
    try {
        $excel = New-Object -ComObject Excel.Application
        # msoAutomationSecurityLow: the macros of the add-in run in this instance only
        $excel.AutomationSecurity = 1
        $excel.Visible = $false
        $excel.DisplayAlerts = $false

        Add-Type -Namespace XLRiskSelfTest -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);'
        $excelPid = [uint32]0
        [XLRiskSelfTest.Native]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid) | Out-Null
        Set-Content -Path $PidFile -Value $excelPid

        $addinWb = $excel.Workbooks.Open($Addin)
        if (-not $addinWb.IsAddin) { $addinWb.IsAddin = $true }
        $version = $excel.Run('XLRiskVersion')
        Write-Result "XLRisk $version - $Addin"

        $result = $excel.Run($addinWb.Name + '!XLRiskSelfTestsUnattended', $Group)
        Write-Result $result
        if ($result -like 'PASSED*') { $exitCode = 0 }

        # The report is the sheet "XLRisk Self Tests" of the workbook the tests created
        $reportWs = $null
        foreach ($wb in $excel.Workbooks) {
            foreach ($ws in $wb.Worksheets) {
                if ($ws.Name -eq 'XLRisk Self Tests') { $reportWs = $ws }
            }
        }
        if ($reportWs -ne $null -and $Report) {
            $data = $reportWs.UsedRange.Value2
            if ($data -is [array]) {
                $lines = New-Object System.Collections.Generic.List[string]
                for ($r = 1; $r -le $data.GetLength(0); $r++) {
                    $cells = for ($c = 1; $c -le $data.GetLength(1); $c++) {
                        '"' + ([string]$data[$r, $c] -replace '"', '""') + '"'
                    }
                    $lines.Add(($cells -join ','))
                }
                [System.IO.File]::WriteAllLines($Report, $lines, (New-Object System.Text.UTF8Encoding($false)))
            }
        }
    }
    catch {
        Write-Result ("ERROR " + $_.Exception.Message)
        $exitCode = 1
    }
    finally {
        if ($excel -ne $null) {
            try { foreach ($wb in @($excel.Workbooks)) { $wb.Close($false) } } catch { }
            try { $excel.Quit() } catch { }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    exit $exitCode
}

# ----------------------------------------------------------------- parent
$addinPath = (Resolve-Path $Addin).Path
if (-not $Report) { $Report = Join-Path (Split-Path $addinPath) 'selftest.csv' }
$Report = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
$tempDir = Join-Path ([System.IO.Path]::GetTempPath()) ('xlrisk-selftest-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempDir | Out-Null

# The Excel processes that already run are never stopped
$excelBefore = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })

# Reads the text of the visible windows (and their controls) of one process: what a dialog says
$dialogSource = '
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class XLRiskDialogs {
    delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    public static List<string> Texts(uint pid) {
        List<string> result = new List<string>();
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid && IsWindowVisible(h)) {
                StringBuilder t = new StringBuilder(512); GetWindowText(h, t, 512);
                StringBuilder c = new StringBuilder(128); GetClassName(h, c, 128);
                result.Add("window [" + c + "] " + t);
                EnumChildWindows(h, delegate(IntPtr ch, IntPtr cl) {
                    StringBuilder ct = new StringBuilder(4096); GetWindowText(ch, ct, 4096);
                    if (ct.Length > 0) result.Add("   " + ct);
                    return true;
                }, IntPtr.Zero);
            }
            return true;
        }, IntPtr.Zero);
        return result;
    }
}'
Add-Type -TypeDefinition $dialogSource

# Runs the tests in a hidden Excel, repeating when Excel stops answering.
# Returns 0 passed, 1 some check failed, 2 Excel stopped answering, 3 a dialog waited for a click
function Invoke-TestRun([string]$Group, [string]$ReportPath) {
    $pidFile = Join-Path $tempDir 'excel.pid'
    $resultFile = Join-Path $tempDir 'result.txt'
    $arguments = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -Child -Addin "{1}" -Report "{2}" -Group "{5}" -PidFile "{3}" -ResultFile "{4}"' -f
        $PSCommandPath, $addinPath, $ReportPath, $pidFile, $resultFile, $Group
    $attempt = 0
    do {
        $attempt++
        $timedOut = $true
        $dialog = ''
        $code = 1
        Remove-Item -Path $pidFile, $resultFile -ErrorAction SilentlyContinue
        $runner = Start-Process -FilePath 'powershell' -ArgumentList $arguments -PassThru -WindowStyle Hidden
        $deadline = (Get-Date).AddSeconds($TimeoutSec)
        while ((Get-Date) -lt $deadline) {
            if ($runner.WaitForExit(1000)) { $timedOut = $false; $code = $runner.ExitCode; break }
            if (Test-Path $pidFile) {
                $excelPid = [int](Get-Content -Path $pidFile -TotalCount 1)
                # A visible window of the hidden Excel is a dialog the tests are waiting for
                $title = (Get-Process -Id $excelPid -ErrorAction SilentlyContinue).MainWindowTitle
                if ($title) {
                    $dialog = $title
                    Start-Sleep -Milliseconds 300
                    foreach ($text in [XLRiskDialogs]::Texts([uint32]$excelPid)) { Write-Host $text }
                    break
                }
            }
        }
        if ($timedOut -or $dialog) {
            if (Test-Path $pidFile) {
                $excelPid = [int](Get-Content -Path $pidFile -TotalCount 1)
                if ($excelBefore -notcontains $excelPid) {
                    Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
                }
            }
            if (-not $runner.HasExited) { Stop-Process -Id $runner.Id -Force -ErrorAction SilentlyContinue }
            Start-Sleep -Seconds 2
        }
        if (Test-Path $resultFile) { Get-Content -Path $resultFile | ForEach-Object { Write-Host $_ } }
        if ($timedOut -and $attempt -le $Retries) {
            Write-Host "Excel stopped responding (attempt $attempt of $($Retries + 1)). Starting again."
        }
    } while ($timedOut -and $attempt -le $Retries)
    if ($timedOut) { Write-Host "Excel stopped answering after $($Retries + 1) attempts."; return 2 }
    if ($dialog) { Write-Host "Excel showed a dialog: $dialog"; return 3 }
    return $code
}

$exitCode = 0
if ($Isolate) {
    # One Excel per group, then one report with the groups in order
    $groups = @('Generator', 'Latin Hypercube', 'Simulation', 'Version 1.2', 'Version 1.3', 'Version 1.4', 'Results Summary')
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($g in $groups) {
        Write-Host ""
        Write-Host "=== Group: $g ==="
        $part = Join-Path $tempDir ('group-' + $parts.Count + '.csv')
        $code = Invoke-TestRun -Group $g -ReportPath $part
        if ($code -ne 0 -and $exitCode -eq 0) { $exitCode = $code }
        if (Test-Path $part) { $parts.Add($part) }
    }
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($part in $parts) { foreach ($row in @(Get-Content -Path $part -Encoding UTF8)) { $lines.Add($row) } }
    [System.IO.File]::WriteAllLines($Report, $lines, (New-Object System.Text.UTF8Encoding($false)))
}
else {
    $exitCode = Invoke-TestRun -Group $Group -ReportPath $Report
}

if (Test-Path $Report) {
    $lines = @(Get-Content -Path $Report -Encoding UTF8)
    $lines | Where-Object { $_ -match '"FAIL"$' } | ForEach-Object { Write-Host "FAIL: $_" }
    Write-Host ("Checks passed: {0}, failed: {1}" -f @($lines | Where-Object { $_ -match '"PASS"$' }).Count,
        @($lines | Where-Object { $_ -match '"FAIL"$' }).Count)
    Write-Host "Report: $Report"
}
exit $exitCode
