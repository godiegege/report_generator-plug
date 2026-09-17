# 在全新的 Excel 实例里导入全部模块并跑 VBA 自测与审查探针。
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$watchdogScript = Join-Path $root '.scratch/sheet-credential-input/dialog-watchdog.ps1'
$pidFile  = Join-Path $PSScriptRoot 'excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'watchdog-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class HReview{ [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h,out int pid); }
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File', $watchdogScript,
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)

$results = [Collections.Generic.List[object]]::new()
$failed = $false
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excelPid = 0
    [void][HReview]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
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
        $component.CodeModule.AddFromString($source)
    }
    Write-Host "imported $($files.Count) modules"

    $probeSource = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'review-probes.bas'))
    $probeSource = [regex]::Replace($probeSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
    $probeModule = $book.VBProject.VBComponents.Add(1)
    $probeModule.Name = 'modReviewProbes20260917'
    $probeModule.CodeModule.AddFromString($probeSource)

    $coreSource = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'core-probes.bas'))
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString($coreSource)

    $tests = @(
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunQueryCredentialSecuritySelfTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunAdapterInfoTests',
        'RunEmbeddedBridgeScriptSelfTests',
        'RunCalibrationBridgeProcessSelfTests',
        'RunReportPackageSeamSelfTests',
        'ProbeAmbiguousDateParsing',
        'ProbeMergedCellNumberFormat'
    )
    foreach ($test in $tests) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try   { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
        $results.Add([pscustomobject]@{
            test = $test; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds })
        Write-Host ("{0,-38} {1}" -f $test, $value)
    }
    $copyPath = Join-Path $PSScriptRoot 'synthetic-credential-copy.xlsm'
    $value = $excel.Run("'$($book.Name)'!ReviewCredentialModuleCopy", $copyPath)
    $results.Add([pscustomobject]@{
        test = 'ReviewCredentialModuleCopy'; result = "$value"; elapsedMs = 0 })
    Write-Host "ReviewCredentialModuleCopy : $value"
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    $failed = $true
    $results.Add([pscustomobject]@{ test='FATAL'; result="$($_.Exception.Message)"; elapsedMs=0 })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'review-results.json')
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}

# 审查裁定 2026-09-17：每项测试都登记期望结论，任何一项不满足（含 HARNESS_ERROR、
# 空结果、FATAL）都以非零退出码结束，杜绝「脚本失败时退出码仍为 0」。
$expectedFragments = @{
    'RunDeviceExpiryRefreshSelfTests'      = @('^PASS')
    'RunDeviceRefreshWorkflowSelfTests'    = @('^PASS')
    'RunReportProofreadingCacheSelfTests'  = @('^PASS')
    'RunQueryCredentialSecuritySelfTests'  = @('^PASS')
    'RunAdapterControlledTests'            = @('^PASS')
    'RunBudgetControlledTests'             = @('^PASS')
    'RunAdapterInfoTests'                  = @('^PASS')
    'RunEmbeddedBridgeScriptSelfTests'     = @('^PASS')
    'RunCalibrationBridgeProcessSelfTests' = @('^PASS')
    'RunReportPackageSeamSelfTests'        = @('^PASS')
    'ProbeAmbiguousDateParsing'            = @(
        'parsed1_2=False', 'parsed1_div_2=False', 'parsed01_02=False',
        'parsed3=False', 'parsed2023=True',
        'parsed9_17_2020=True', 'date9_17_2020=2020-09-17', 'semantic9_17_2020=True',
        'parsed2020_09=True', 'date2020_09=2020-09-30', 'semantic2020_09=True',
        'semantic1_2=False', 'semantic1_div_2=False')
    'ProbeMergedCellNumberFormat'          = @('isNull=False', 'cstrThrowsError94=False')
    'ReviewCredentialModuleCopy'           = @('cellVerification=PASS', 'localModuleRetained=True')
}

# 逐项核对期望结论；任何一项不满足（或 FATAL/HARNESS_ERROR/空结果）即置失败。
foreach ($item in $results) {
    $name = [string]$item.test
    $value = [string]$item.result
    if ($name -eq 'FATAL' -or $value -match 'HARNESS_ERROR' -or
        [string]::IsNullOrWhiteSpace($value)) {
        Write-Host ("EXPECT FAIL {0}: {1}" -f $name, $value)
        $failed = $true
        continue
    }
    if (-not $expectedFragments.ContainsKey($name)) {
        Write-Host ("EXPECT FAIL {0}: no expectation registered" -f $name)
        $failed = $true
        continue
    }
    foreach ($fragment in $expectedFragments[$name]) {
        if ($value -notmatch $fragment) {
            Write-Host ("EXPECT FAIL {0}: missing '{1}' in {2}" -f $name, $fragment, $value)
            $failed = $true
        }
    }
}

if ($failed) { exit 1 }
Write-Host "RESULT: all 13 expectations satisfied"
exit 0
