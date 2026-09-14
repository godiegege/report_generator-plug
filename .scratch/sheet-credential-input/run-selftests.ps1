# 导入全部模块并运行自测；模态对话框由 watchdog 点掉，失败以文本形式记录。
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$pidFile  = Join-Path $PSScriptRoot 'excel-pid.txt'
$stopFile = Join-Path $PSScriptRoot 'watchdog-stop.txt'
$dlgLog   = Join-Path $PSScriptRoot 'dialogs.log'
Remove-Item $pidFile, $stopFile, $dlgLog -ErrorAction SilentlyContinue

Add-Type @"
using System;using System.Runtime.InteropServices;
public class H{ [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h,out int pid); }
"@
$watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-File',
    (Join-Path $PSScriptRoot 'dialog-watchdog.ps1'),
    '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dlgLog)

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

    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(@"
Public Function VerifyCompileProbe() As String
    VerifyCompileProbe = "COMPILED"
End Function
"@)
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(@'
Public Function VerifyCredentialPanelProbe() As String
    Dim ws As Worksheet
    Dim report As String
    Dim previousAlerts As Boolean

    On Error GoTo ProbeFailed

    Set ws = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = ChrW$(&H81EA) & ChrW$(&H52A8) & ChrW$(&H5316) & ChrW$(&H8BBE) & ChrW$(&H7F6E)

    ' 旧版布局：B10:G10 合并的状态行，D9 里是操作员已经手填的密码
    ws.Range("B10:G10").Merge
    ws.Range("B10").Value2 = "OLD-STATUS-TEXT"
    ws.Range("B9").Value2 = "probe-business"
    ws.Range("D9").Value2 = "ProbePw1"

    EnsureQueryCredentialUi ws

    report = "A9=" & CStr(ws.Range("A9").Value2) & _
        "|C9=" & CStr(ws.Range("C9").Value2) & _
        "|A10=" & CStr(ws.Range("A10").Value2) & _
        "|C10=" & CStr(ws.Range("C10").Value2) & _
        "|B9=" & CStr(ws.Range("B9").Value2) & _
        "|D9=" & CStr(ws.Range("D9").Value2) & _
        "|B10=[" & CStr(ws.Range("B10").Value2) & "]" & _
        "|D10=[" & CStr(ws.Range("D10").Value2) & "]" & _
        "|B10merged=" & CStr(ws.Range("B10").MergeCells) & _
        "|E10merged=" & CStr(ws.Range("E10").MergeCells) & _
        "|D9fmt=" & CStr(ws.Range("D9").NumberFormat) & _
        "|D10fmt=" & CStr(ws.Range("D10").NumberFormat) & _
        "|status=" & CStr(ws.Range("E10").Value2) & _
        "|buttons=" & CStr(ws.Buttons.Count)

    ' 第二次调用（准备工作流会重复执行）不得清掉已经填好的四格
    ws.Range("B10").Value2 = "boot-user"
    ws.Range("D10").Value2 = "boot-pw"
    EnsureQueryCredentialUi ws

    report = report & "|2nd:B9=" & CStr(ws.Range("B9").Value2) & _
        ",D9=" & CStr(ws.Range("D9").Value2) & _
        ",B10=" & CStr(ws.Range("B10").Value2) & _
        ",D10=" & CStr(ws.Range("D10").Value2) & _
        ",buttons=" & CStr(ws.Buttons.Count)

    previousAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = previousAlerts

    VerifyCredentialPanelProbe = report
    Exit Function

ProbeFailed:
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    VerifyCredentialPanelProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function
'@)
    $tests = @(
        'VerifyCompileProbe',
        'VerifyCredentialPanelProbe',
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunCredentialTests',
        'RunQueryCredentialSecuritySelfTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunEmbeddedBridgeScriptSelfTests',
        'RunCalibrationBridgeProcessSelfTests',
        'RunReportPackageSeamSelfTests'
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
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Set-Content -LiteralPath $stopFile -Value 'stop' -Encoding ascii
    Start-Sleep -Milliseconds 900
    if (-not $watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'selftest-results.json')
    if (Test-Path $dlgLog) { Write-Host "`n--- dialogs ---"; Get-Content $dlgLog }
}

# 自测以返回字符串报告失败，不抛异常：这里显式检查，任一失败就以非零状态退出。
$failed = $results | Where-Object {
    $_.result -ne 'PASS' -and $_.result -ne 'COMPILED' -and $_.test -ne 'VerifyCredentialPanelProbe'
}
if ($failed) {
    Write-Host "`nFAILED: $($failed.Count)"
    exit 1
}
Write-Host "`nALL PASS"
