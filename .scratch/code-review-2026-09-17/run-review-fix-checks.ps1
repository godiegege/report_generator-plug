# 2026-09-17 审查修复验证：在全新的 Excel 实例里导入全部仓库模块，跑现有自测。
# 与 review-fixes-round2 的 run-fix-checks.ps1 同构；探针复用 round2 目录，
# 结果写入本目录，覆盖 2026-09-17 删除 IsDate 分支 + 新增 E8D2 补例的验证。
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$probeDir = Join-Path $root '.scratch/review-fixes-round2-2026-09-16'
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
$failed = $false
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

    $probeSource = [IO.File]::ReadAllText((Join-Path $probeDir 'fix-probes.bas'))
    $probeSource = [regex]::Replace($probeSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
    $probeModule = $book.VBProject.VBComponents.Add(1)
    $probeModule.Name = 'modFixProbes'
    $probeModule.CodeModule.AddFromString($probeSource)
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(
        [IO.File]::ReadAllText((Join-Path $probeDir 'core-cache-probe.bas')))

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
        'FixCrossRoundExpiry',
        'FixLargeScopeCache'
    )
    foreach ($test in $tests) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try   { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
        $results.Add([pscustomobject]@{
            test = $test; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds })
        Write-Host ("{0,-38} {1}" -f $test, $value)
    }

    $reopenPath = Join-Path $probeDir 'reopen-fixture.xlsx'
    try   { $value = $excel.Run("'$($book.Name)'!FixReopenExpiry", $reopenPath) }
    catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
    $results.Add([pscustomobject]@{ test = 'FixReopenExpiry'; result = "$value"; elapsedMs = 0 })
    Write-Host ("{0,-38} {1}" -f 'FixReopenExpiry', $value)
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
        Join-Path $PSScriptRoot 'fix-results-2026-09-17.json')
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
    'FixCrossRoundExpiry'                  = @('nextRoundQueries=0', 'afterManualEditIssues=0')
    'FixLargeScopeCache'                   = @('normalScopeCacheable=True', 'normalScopeReused=True')
    'FixReopenExpiry'                      = @('writtenCell=([0-9-]{10});reopenedCell=\1', 'reopenedQueries=0')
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
