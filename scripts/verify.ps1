param([string]$Path = "$PSScriptRoot/../ExcelEngine.xlsm", [switch]$Worker)
$ErrorActionPreference = 'Stop'
$target = (Resolve-Path -LiteralPath $Path).Path
# Use a new Excel instance and open read-only so the tests cannot persist edits.
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
function Invoke-WorkbookTests {
    $excel = New-Object -ComObject Excel.Application
    $closed = $false
    try {
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open($target,0,$true)
        & "$PSScriptRoot/test.ps1" $excel $wb
    } finally {
        try {
            if ($wb) { $wb.Close($false) }
            $wb = $null
            # Release the test's Range and Sheet wrappers before Excel shuts down, not after.
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            $excel.Quit()
            $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
            $closed = $true
        } catch {
            Write-Warning $_.Exception.Message
        }
    }
    if (-not $closed) { throw "Could not close Excel normally" }
}
if ($Worker) {
    Invoke-WorkbookTests
    return
}
$start = Get-Date
# The worker owns the COM references. Check shutdown after its PowerShell process has exited.
# A frame loop that never stops would hang the worker, so it gets a time limit.
$testRun = Start-Process powershell.exe -ArgumentList @('-NoProfile','-File',"`"$PSCommandPath`"",'-Path',"`"$target`"",'-Worker') -NoNewWindow -PassThru
# Reading Handle first keeps ExitCode available after the process exits.
$null = $testRun.Handle
if (-not $testRun.WaitForExit(600000)) { throw "Excel test worker did not finish in 10 minutes (PID $($testRun.Id))" }
if ($testRun.ExitCode -ne 0) { throw 'Excel test worker failed' }
Start-Sleep -Seconds 3
# Get-WinEvent reports "no events" as an error; any other error means the check did not run.
try {
    $events = @(Get-WinEvent -FilterHashtable @{LogName='Application'; Id=1000; StartTime=$start} -ErrorAction Stop)
} catch {
    if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { throw "Could not read the Application event log: $($_.Exception.Message)" }
    $events = @()
}
foreach ($event in $events) {
    if ($event.Properties[0].Value -eq 'EXCEL.EXE') { throw "Excel fault during test: $($event.Message)" }
}
$stillRunning = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $before -and !$_.MainWindowTitle }
if ($stillRunning) { Write-Warning "Excel is still exiting: $($stillRunning.Id)" }
Write-Output 'Workbook closed without a recorded Excel fault'
