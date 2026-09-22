# 仅同步两个已修复模块；验证时的探针仅存在内存，不写入交付文件。
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [ValidateSet('patch', 'verify')][string]$Mode = 'patch',
    [string]$Output = ''
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$Source = (Resolve-Path -LiteralPath $Source).Path
if ($Output) { $Output = [IO.Path]::GetFullPath($Output) }
if ($Mode -eq 'patch' -and (!$Output -or (Test-Path -LiteralPath $Output))) {
    throw '必须指定不存在的输出文件。'
}
$pidFile = Join-Path $PSScriptRoot 'fix-excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'fix-watchdog-stop.txt'
$logFile = Join-Path $PSScriptRoot 'fix-dialogs.log'
foreach ($path in @($pidFile, $stopFile, $logFile)) {
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
}
Add-Type @'
using System;
using System.Runtime.InteropServices;
public class FixWindow {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr handle, out int pid);
}
'@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
    (Join-Path $root '.scratch/sheet-credential-input/dialog-watchdog.ps1'),
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $logFile
)
$excel = $null
$book = $null
$results = [Collections.Generic.List[object]]::new()
try {
    $excel = New-Object -ComObject Excel.Application
    $excelPid = 0
    [void][FixWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    if ($Mode -eq 'verify') { $excel.AutomationSecurity = 1 }
    $book = $excel.Workbooks.Open($Source, 0, $true)
    $excel.Calculation = -4135
    $excel.CalculateBeforeSave = $false
    if ($Mode -eq 'patch') {
        foreach ($name in @('modDeviceExpiryRefresh', 'modEmissionReportCore')) {
            $body = [IO.File]::ReadAllText((Join-Path $root ($name + '.bas')))
            $body = [regex]::Replace($body, '(?m)^Attribute[^\r\n]*\r?\n', '')
            $module = $book.VBProject.VBComponents.Item($name).CodeModule
            $module.DeleteLines(1, $module.CountOfLines)
            $module.AddFromString($body)
            Write-Output "updated=$name"
        }
        $book.SaveAs($Output, 52)
        Write-Output "intermediate=$Output"
    } else {
        foreach ($name in @('modBoundaryBugProbe3', 'modBoundaryBugProbe')) {
            $path = Join-Path $root ('.scratch/calibration-boundary-review/' + $name + '.bas')
            $body = [IO.File]::ReadAllText($path)
            $body = [regex]::Replace($body, '(?m)^Attribute[^\r\n]*\r?\n', '')
            $component = $book.VBProject.VBComponents.Add(1)
            $component.Name = $name
            $module = $component.CodeModule
            if ($module.CountOfLines -gt 0) { $module.DeleteLines(1, $module.CountOfLines) }
            $module.AddFromString($body)
        }
        foreach ($test in @(
            'RunBoundaryBugProbes3', 'RunBoundaryBugProbes',
            'RunCalibrationScanBoundarySelfTests'
        )) {
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $value = $excel.Run("'$($book.Name)'!$test")
            $results.Add([pscustomobject]@{
                test = $test; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds
            })
            Write-Output "$test=$value"
            if ($value -ne 'PASS') { throw "回归验证失败：$test" }
        }
    }
} finally {
    if ($null -ne $book) {
        try { $book.Close($false) } catch { Write-Warning $_.Exception.Message }
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { Write-Warning $_.Exception.Message }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    if (!$watchdog.WaitForExit(2000)) {
        Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue
    }
    if ($Mode -eq 'verify') {
        $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 -LiteralPath (
            Join-Path $PSScriptRoot 'delivered-workbook-tests.json')
    }
}
