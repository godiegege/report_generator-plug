# Isolated Excel self-test: import every module (except local credentials) and run
# the requested test entries. Modal dialogs are dismissed by the shared watchdog.
# Results land in run-one-results.json.
# ASCII only: Windows PowerShell 5.1 reads BOM-less UTF-8 as GBK.
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$watchdogScript = Join-Path $PSScriptRoot 'dialog-watchdog.ps1'
if (-not (Test-Path -LiteralPath $watchdogScript -PathType Leaf)) {
    throw "Missing Excel dialog watchdog: $watchdogScript"
}
$pidFile  = Join-Path $PSScriptRoot 'excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'watchdog-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class H {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
}
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File', $watchdogScript,
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)
Start-Sleep -Milliseconds 600
if ($watchdog.HasExited) {
    throw "Excel dialog watchdog exited before the tests started."
}

# Restore the calibration-bridge registry values even if Excel dies mid-test.
$bridgeKey = 'HKCU:\Software\VB and VBA Program Settings\EmissionReport\CalibrationBridge'
$bridgeNames = @('Script', 'Host', 'Port')
$bridgeKeyExisted = Test-Path $bridgeKey
$bridgeSaved = @{}
foreach ($n in $bridgeNames) {
    $v = $null
    if ($bridgeKeyExisted) {
        $v = (Get-ItemProperty -Path $bridgeKey -Name $n -ErrorAction SilentlyContinue).$n
    }
    $bridgeSaved[$n] = $v
}

$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excelPid = 0
    [void][H]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    Write-Host "excel pid = $excelPid"

    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
        $type = 1
        if ($file.Extension -eq '.cls') {
            $type = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($type)
        $component.Name = $file.BaseName
        try {
            $component.CodeModule.AddFromString($source)
        } catch {
            Write-Host "IMPORT FAILED: $($file.Name)"
            throw
        }
    }
    Write-Host "imported $($files.Count) modules"

    $tests = @($args)
    if ($tests.Count -eq 0) { $tests = @('RunMultiVehicleReportSelfTests') }
    if ($tests.Count -eq 1 -and $tests[0] -eq 'all') {
        $tests = @(
            'RunCredentialTests',
            'RunDeviceExpiryRefreshSelfTests',
            'RunDeviceRefreshWorkflowSelfTests',
            'RunReportProofreadingCacheSelfTests',
            'RunMultiVehicleReportSelfTests',
            'RunMultiVehicleDeviceExpirySelfTests',
            'RunOutputFormulaValidationSelfTests',
            'RunQueryCredentialSecuritySelfTests',
            'RunAdapterControlledTests',
            'RunBudgetControlledTests',
            'RunAdapterInfoTests',
            'RunEmbeddedBridgeScriptSelfTests',
            'RunCalibrationBridgeProcessSelfTests',
            'RunReportPackageSeamSelfTests'
        )
    }
    foreach ($test in $tests) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try   { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
        $results.Add([pscustomobject]@{
            test = $test; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds })
        Write-Host ("{0,-38} {1}" -f $test, $value)
    }
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ test='FATAL'; result="$($_.Exception.Message)"; elapsedMs=0 })
} finally {
    if ($bridgeKeyExisted) {
        foreach ($n in $bridgeNames) {
            if ($null -eq $bridgeSaved[$n]) {
                Remove-ItemProperty -Path $bridgeKey -Name $n -ErrorAction SilentlyContinue
            } else {
                Set-ItemProperty -Path $bridgeKey -Name $n -Value $bridgeSaved[$n]
            }
        }
    } elseif (Test-Path $bridgeKey) {
        Remove-Item -Path $bridgeKey -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) {
        Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue
    }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'run-one-results.json')
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}

$failed = $results | Where-Object { $_.result -ne 'PASS' }
if ($failed) {
    Write-Host "`nFAILED: $($failed.Count)"
    exit 1
}
Write-Host "`nALL PASS"
