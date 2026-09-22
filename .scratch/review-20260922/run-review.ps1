# 使用工作区模块运行四个伪表头探针、八个边界探针与内置双路径自测。
param([string]$OutFile = 'workspace-tests.json', [switch]$WorkbookModules)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$watchdogScript = Join-Path $root '.scratch/sheet-credential-input/dialog-watchdog.ps1'
$pidFile  = Join-Path $PSScriptRoot 'excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'watchdog-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class H{ [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h,out int pid); }
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File', $watchdogScript,
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)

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
    $probeDir = Join-Path $root '.scratch/calibration-boundary-review'
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    $files += Get-Item -LiteralPath (Join-Path $probeDir 'modBoundaryBugProbe2.bas')
    $files += Get-Item -LiteralPath (Join-Path $probeDir 'modBoundaryBugProbe3.bas')
    $files += Get-Item -LiteralPath (Join-Path $probeDir 'modBoundaryBugProbe.bas')
    foreach ($file in $files) {
        $sourcePath = $file.FullName
        if ($WorkbookModules -and $file.BaseName -in @('modDeviceExpiryRefresh', 'modEmissionReportCore')) {
            $sourcePath = Join-Path $PSScriptRoot ($file.BaseName + '.workbook.bas')
        }
        $source = [IO.File]::ReadAllText($sourcePath)
        if ($file.BaseName -eq 'modEmissionReportCore') {
            $source += [Environment]::NewLine + [IO.File]::ReadAllText(
                (Join-Path $PSScriptRoot 'core-probe.bas'))
        }
        $type = 1
        if ($file.Extension -eq '.cls') {
            $type = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($type)
        $component.Name = $file.BaseName
        $component.CodeModule.AddFromString($source)
    }
    Write-Host "imported $($files.Count) modules (workspace source)"

    $probeResults = @()
    foreach ($scenario in @('plain-date', 'nameless-date', 'named-date', 'annotation')) {
        $value = $excel.Run("'$($book.Name)'!ReviewNamelessBoundary", $scenario)
        Write-Host ($scenario + ': ' + $value)
        $probeResults += [pscustomobject]@{scenario=$scenario; result="$value"}
    }
    $probeResults | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot ($OutFile + '.probes.json'))
    $tests = @('RunBoundaryBugProbes3', 'RunBoundaryBugProbes', 'RunCalibrationScanBoundarySelfTests')
    if ($WorkbookModules) { $tests = @('RunBoundaryBugProbes3', 'RunBoundaryBugProbes') }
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
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot $OutFile)
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}

$failed = $results | Where-Object { $_.result -ne 'PASS' }
if ($failed) {
    Write-Host "`nFAILED: $($failed.Count)"
    exit 1
}
Write-Host "`nALL PASS"
