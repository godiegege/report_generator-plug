# 第二批变异测试：两个改动模块换回 HEAD 旧版，探针必须变红（证明探针能捕获该 bug）。
# 其余模块仍用工作区版本。基于 run-mutant.ps1，探针模块换成第二批。
param([string]$OutFile = 'mutant2-results.json')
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
    $oldDir = Join-Path $PSScriptRoot 'old-modules'
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    $files += Get-Item -LiteralPath (Join-Path $PSScriptRoot 'modBoundaryBugProbe2.bas')
    foreach ($file in $files) {
        # 变异：两个改动模块用 HEAD 旧版替换
        $old = Join-Path $oldDir $file.Name
        if (Test-Path -LiteralPath $old) { $file = Get-Item -LiteralPath $old }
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
    Write-Host "imported $($files.Count) modules (mutant: 2 modules at HEAD)"

    $tests = @('RunBoundaryBugProbes2')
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

Write-Host "`n(mutant run: red is expected)"
