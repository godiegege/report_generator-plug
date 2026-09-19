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
. (Join-Path $PSScriptRoot 'assert-expectations.ps1')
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
        # 结果 JSON 只登记结论：耗时每次都变，写进入库文件必然留下脏树。
        # 耗时只打屏，供人看运行开销。
        $results.Add([pscustomobject]@{ test = $test; result = "$value" })
        Write-Host ("{0,-38} {1} ({2} ms)" -f $test, $value, $watch.ElapsedMilliseconds)
    }

    $reopenPath = Join-Path $probeDir 'reopen-fixture.xlsx'
    try   { $value = $excel.Run("'$($book.Name)'!FixReopenExpiry", $reopenPath) }
    catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+',' ') }
    # 探针把绝对日期放在 '|' 之后：写回值恒为「今天 + 1 年」，登记进 JSON 会让
    # 入库文件随运行日漂移。JSON 只留相对断言，绝对日期只打屏供人核对。
    $results.Add([pscustomobject]@{
        test = 'FixReopenExpiry'; result = (($value -split '\|', 2)[0]) })
    Write-Host ("{0,-38} {1}" -f 'FixReopenExpiry', $value)
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
    $failed = $true
    $results.Add([pscustomobject]@{ test='FATAL'; result="$($_.Exception.Message)" })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    # 结果文件按 UTF-8 BOM + LF 写出：Set-Content 会把行尾统一成 CRLF，
    # 每次运行都让入库文件整篇变脏；这里固定行尾，运行结果可逐字复现。
    # 结尾补一个 LF：fe0cfb9 的两个结果 JSON 尾字节都是 0a，上一次提交把结尾换行
    # 弄丢了；显式用 "`n"（LF），不要用 [Environment]::NewLine，避免再引入 CRLF。
    $jsonText = ($results | ConvertTo-Json -Depth 4) -replace "`r`n", "`n"
    $jsonPath = Join-Path $PSScriptRoot 'fix-results-2026-09-17.json'
    [IO.File]::WriteAllText($jsonPath, $jsonText + "`n", (New-Object Text.UTF8Encoding($true)))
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
    'FixLargeScopeCache'                   = @(
        'normalScopeCacheable=True', 'normalScopeReused=True')
    # 2026-09-18 审查修复：结果字段改为相对断言形式，期望片段同步收窄
    # （原先的 writtenCell=([0-9-]{10});reopenedCell=\1 依赖绝对日期）。
    'FixReopenExpiry'                      = @(
        'writtenCell==reopenedCell=True', 'reopenedQueries=0')
}

# 逐项核对期望结论（含「期望项缺席」与「结果未登记期望」），并判定弹窗日志；
# 任何一项不满足即 exit 1。校验逻辑与 run-review.ps1 共用同一份实现。
# 2026-09-19 第四轮审查修复：这里必须与 catch 里已置位的 $failed 取并，不能直接赋值。
# FATAL 结果登记与 $failed 是两道独立保护，互不替代：覆盖式赋值会把 catch 的结论丢掉，
# 只剩「FATAL 行恰好也被期望校验判失败」这一条间接保护。
$expectationsFailed = -not (Test-ReviewExpectations -Results $results `
    -ExpectedFragments $expectedFragments)
$failed = $failed -or $expectationsFailed
if (-not (Test-NoUnexpectedDialogs -LogPath $dlgLog)) { $failed = $true }

# 入库 JSON 不得含绝对日期（等价于「两日连跑不漂移」，口径见 assert-expectations.ps1）。
# 2026-09-19 第三轮审查修复（Standards 2）：断言块下沉到共享缝，此处只留指引。
if (-not (Test-JsonHasNoAbsoluteDate -JsonPath $jsonPath)) { $failed = $true }

if ($failed) { exit 1 }
Write-Host ("RESULT: all {0} expectations satisfied" -f $expectedFragments.Count)
exit 0
