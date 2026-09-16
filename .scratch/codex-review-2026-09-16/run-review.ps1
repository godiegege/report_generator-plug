# 在全新的 Excel 实例里导入全部仓库模块，跑现有自测并验证本轮两项修复。
# 弹窗由共用的看门狗脚本关掉；失败结果按文本记录，不中断整轮。
param([switch]$ProbesOnly)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$watchdogScript = Join-Path $root '.scratch/sheet-credential-input/dialog-watchdog.ps1'
$pidFile  = Join-Path $PSScriptRoot 'excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'watchdog-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class H2{ [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h,out int pid); }
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File', $watchdogScript,
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)

$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excelPid = 0
    [void][H2]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    Write-Host "excel pid = $excelPid"

    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
                $sourcePath = Join-Path $PSScriptRoot ('snapshot/' + $file.Name)
        if (-not (Test-Path -LiteralPath $sourcePath)) { $sourcePath = $file.FullName }
        $source = [IO.File]::ReadAllText($sourcePath)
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

    $probeSource = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ledger-probes.bas'))
    $probeSource = [regex]::Replace($probeSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
    $probeModule = $book.VBProject.VBComponents.Add(1)
    $probeModule.Name = 'modLedgerReview'
    $probeModule.CodeModule.AddFromString($probeSource)
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(
        [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'core-cache-probe.bas')))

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
        'FixLargeScopeCache'
    )
    if ($ProbesOnly) { $tests = @('FixLargeScopeCache') }
    foreach ($test in $tests) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try   { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
        $results.Add([pscustomobject]@{
            test = $test; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds })
        Write-Host ("{0,-38} {1}" -f $test, $value)
    }

    foreach ($scenario in @('unchanged','insertrow','rename','hidden','printarea',
            'devicechanged','date1904')) {
        $value = $excel.Run("'$($book.Name)'!ReviewLedgerScenario", $scenario)
        $results.Add([pscustomobject]@{ test=$scenario; result="$value"; elapsedMs=0 })
        Write-Host "$scenario : $value"
    }
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ test='FATAL'; result="$($_.Exception.Message)"; elapsedMs=0 })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    $resultFile = 'review-results.json'
    if ($ProbesOnly) { $resultFile = 'probe-results.json' }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot $resultFile)
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}
