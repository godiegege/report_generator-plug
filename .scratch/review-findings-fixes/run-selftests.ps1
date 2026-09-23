# 隔离 Excel 全量自测：导入全部模块（不含本地凭据），跑所有自测入口。
# 本轮在原 11 项门禁之外补跑扫描窗口边界自测与统一聚合器入口。
# 模态对话框由共享看门狗兜底关闭；结果落 selftests.json。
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

# 桥接配置兜底还原：自测入口会把 Script/Host/Port 临时改成替身脚本 + localhost，
# 正常情况下由 VBA 的 Cleanup 还原。Excel 崩溃、被强杀或自测中途编译失败时 Cleanup
# 不会跑，配置就留在注册表里；更坏的是下一次自测会把这份被污染的值当成"原值"再还原，
# 于是它一直粘着，之后的真实校对都在查替身脚本和不存在的 localhost:8081，
# 表现为设备查询 ROUND_TIMEOUT。因此这里在 Excel 之外再兜一道，无论如何都还原。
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
        $component.CodeModule.AddFromString($source)
    }
    Write-Host "imported $($files.Count) modules"

    $tests = @(
        'RunCredentialTests',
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
        'RunCalibrationScanBoundarySelfTests',
        'RunAllDeviceExpiryTests'
    )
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
        Join-Path $PSScriptRoot 'selftests.json')
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}

# RunAllDeviceExpiryTests 返回的是各子项汇总报文，不是单个 PASS：
# 判失败看报文里是否出现 FAIL/ERROR，其余入口仍要求严格等于 PASS。
$failed = $results | Where-Object {
    if ($_.test -eq 'RunAllDeviceExpiryTests') {
        $_.result -match 'FAIL|ERROR'
    } else {
        $_.result -ne 'PASS'
    }
}
if ($failed) {
    Write-Host "`nFAILED: $($failed.Count)"
    exit 1
}
Write-Host "`nALL PASS"
