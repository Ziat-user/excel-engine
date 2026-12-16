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
        # The project choice is made once per file, so the empty scene gets a fresh copy.
        $wb.Close($false)
        $wb = $null
        $wb = $excel.Workbooks.Open($target,0,$true)
        & "$PSScriptRoot/test-empty.ps1" $excel $wb
    } finally {
        try {
            if ($wb) { $wb.Close($false) }
            $excel.Quit()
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
& powershell.exe -NoProfile -File $PSCommandPath -Path $target -Worker
if ($LASTEXITCODE -ne 0) { throw 'Excel test worker failed' }
Start-Sleep -Seconds 3
$events = Get-WinEvent -FilterHashtable @{LogName='Application'; Id=1000; StartTime=$start} -ErrorAction SilentlyContinue
foreach ($event in $events) {
    if ($event.Properties[0].Value -eq 'EXCEL.EXE') { throw "Excel fault during test: $($event.Message)" }
}
$stillRunning = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $before -and !$_.MainWindowTitle }
if ($stillRunning) { Write-Warning "Excel is still exiting: $($stillRunning.Id)" }
Write-Output 'Workbook closed without a recorded Excel fault'
