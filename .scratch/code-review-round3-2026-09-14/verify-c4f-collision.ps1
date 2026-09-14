# 探针：工作簿里已经有真实的“自动化设置”表时，RunCredentialTests 的 C4f 段能否运行。
# 只在新建 Excel 实例和内存夹具里跑，不碰业务工作簿，不写任何凭据。
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path

Add-Type @"
using System;using System.Runtime.InteropServices;
public class ReviewWin32b { [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid); }
"@

$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$excelPid = 0
[void][ReviewWin32b]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
Write-Output "review excel pid = $excelPid"
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $repoRoot -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
        $componentType = 1
        if ($file.Extension -eq '.cls') {
            $componentType = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($componentType)
        $component.Name = $file.BaseName
        $component.CodeModule.AddFromString($source)
    }
    Write-Output "imported $($files.Count) modules"

    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString(@'

' Simulate the production workbook: the real settings sheet already exists and holds operator values
Public Function ReviewC4fCollisionProbe() As String
    Dim ws As Worksheet
    Dim outcome As String
    Dim report As String
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws
    ws.Range("B9").Value2 = "operator-user"
    ws.Range("D9").Value2 = "Operat01"
    outcome = modDeviceExpiryRefreshSelfTest.RunCredentialTests()
    report = "sheetCountBefore=" & CStr(ThisWorkbook.Worksheets.Count) & _
        "; result=" & outcome & _
        "; B9kept=" & CStr(ws.Range("B9").Value2 = "operator-user") & _
        "; D9kept=" & CStr(ws.Range("D9").Value2 = "Operat01")
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    ReviewC4fCollisionProbe = report
    Exit Function
ProbeFailed:
    report = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = True
    ReviewC4fCollisionProbe = report
End Function
'@)

    $watch = [Diagnostics.Stopwatch]::StartNew()
    try { $value = $excel.Run("'$($book.Name)'!ReviewC4fCollisionProbe") }
    catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+', ' ') }
    $results.Add([pscustomobject]@{ test = 'ReviewC4fCollisionProbe'; result = "$value"; elapsedMs = $watch.ElapsedMilliseconds })
    Write-Output ("{0,-30} {1}" -f 'ReviewC4fCollisionProbe', $value)
} catch {
    Write-Output "FATAL: $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ test = 'FATAL'; result = "$($_.Exception.Message)"; elapsedMs = 0 })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Start-Sleep -Seconds 2
    if ($excelPid -gt 0 -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
        Write-Output "review excel $excelPid still alive, stopping it"
        Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
    }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (Join-Path $PSScriptRoot 'verify-c4f-collision-results.json')
}
