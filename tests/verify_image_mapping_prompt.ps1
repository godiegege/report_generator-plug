$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$tempDir = Join-Path $env:TEMP ("image-mapping-probe-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempDir | Out-Null
$pidFile = Join-Path $tempDir 'excel-pid.txt'
$stopFile = Join-Path $tempDir 'watchdog-stop.txt'
$dialogLog = Join-Path $tempDir 'dialogs.log'
$excel = New-Object -ComObject Excel.Application
$book = $null
$watchdog = $null

Add-Type @'
using System;
using System.Runtime.InteropServices;
public class ImageProbeWindowProcess {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr handle, out int processId);
}
'@

try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $excelPid = 0
    [void][ImageProbeWindowProcess]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    $watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $PSScriptRoot 'dismiss_excel_dialogs.ps1'),
        '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dialogLog)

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

    $review = $book.Worksheets.Item(1)
    $review.Range('XFD1').Value2 = 'ER_ARK_IMAGE_REVIEW_V1'
    $review.Range('A8').Value2 = '蒸发'
    $review.Range('M8').Value2 = '是'
    $review.Range('P8').Value2 = 'existing audit'
    $review.Activate()
    $excel.Run("'$($book.Name)'!modArkImageMapping.ApplyReviewedImageResults")
    $dialogs = Get-Content -LiteralPath $dialogLog -Raw
    if ($dialogs -notmatch '已写入过，未重') {
        throw 'Prior-write prompt was not observed'
    }
    if ([string]$review.Range('P8').Value2 -ne 'existing audit') {
        throw 'Prior-write audit was changed'
    }

    $review.Range('M8').Value2 = '否'
    $excel.Run("'$($book.Name)'!modArkImageMapping.ApplyReviewedImageResults")
    if ((Get-Content -LiteralPath $dialogLog -Raw) -notmatch '没有可写入的行') {
        throw 'No-selection prompt was not observed'
    }
    Write-Output 'PASS'
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    if ($null -ne $watchdog) {
        Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
        [void]$watchdog.WaitForExit(5000)
        if (-not $watchdog.HasExited) { $watchdog.Kill() }
        $watchdog.Dispose()
    }
    $resolvedTemp = [IO.Path]::GetFullPath($tempDir)
    $tempRoot = [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') + '\'
    if ($resolvedTemp.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase)) {
        Remove-Item -LiteralPath $resolvedTemp -Recurse -Force
    }
}
