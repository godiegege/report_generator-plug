# E8D2 诊断探针运行器：全新 Excel 实例导入仓库模块与探针，输出探针日志。
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$probeFile = Join-Path $PSScriptRoot 'modE8D2Probe.bas'
$watchdogScript = Join-Path $root '.scratch/sheet-credential-input/dialog-watchdog.ps1'
$pidFile  = Join-Path $PSScriptRoot 'probe-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'probe-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'probe-dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class H3{ [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h,out int pid); }
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File', $watchdogScript,
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)

$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excelPid = 0
    [void][H3]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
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
    $probeSource = [IO.File]::ReadAllText($probeFile)
    $probeSource = [regex]::Replace($probeSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
    $probeModule = $book.VBProject.VBComponents.Add(1)
    $probeModule.Name = 'modE8D2Probe'
    $probeModule.CodeModule.AddFromString($probeSource)

    $log = $excel.Run("'$($book.Name)'!RunE8D2Probe")
    $log -split '\|' | ForEach-Object { Write-Host $_ }
} catch {
    Write-Host "FATAL: $($_.Exception.Message)"
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
}
