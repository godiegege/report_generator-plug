# Import every module into a fresh Excel instance and run the VBA self-tests.
# Modal dialogs are dismissed by the shared watchdog; failures are recorded as text.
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

    # Probe: with no sheet / ini / local module / credential manager entry the
    # bootstrap account must come from the built-in default and the check-connection
    # texts must label it as such without echoing the password.
    $book.VBProject.VBComponents.Item('modQueryAdapter').CodeModule.AddFromString(@'

Public Function VerifyBuiltInBootstrapProbe() As String
    Dim cred As Object
    Dim report As String

    On Error GoTo ProbeFailed
    ClearCredentialCache
    Set cred = GetBootstrapCredential()
    If cred Is Nothing Then
        VerifyBuiltInBootstrapProbe = "NOTHING"
        Exit Function
    End If
    report = "source=" & CStr(cred("Source")) & _
        "|userLen=" & CStr(Len(CStr(cred("UserName")))) & _
        "|pwLen=" & CStr(Len(CStr(cred("Password")))) & _
        "|short=" & GetBootstrapCredentialSourceShortText() & _
        "|desc=" & GetBootstrapCredentialSourceDescription() & _
        "|descHasPw=" & CStr(InStr(1, GetBootstrapCredentialSourceDescription(), _
            CStr(cred("Password")), vbBinaryCompare) > 0)
    OverrideBuiltInBootstrapDefault True
    ClearCredentialCache
    Set cred = GetBootstrapCredential()
    If cred Is Nothing Then
        report = report & "|disabled=NOTHING"
    Else
        report = report & "|disabled=" & CStr(cred("Source"))
    End If
    report = report & "|disabledDesc=" & GetBootstrapCredentialSourceDescription()
    OverrideBuiltInBootstrapDefault False
    ClearCredentialCache
    VerifyBuiltInBootstrapProbe = report
    Exit Function

ProbeFailed:
    OverrideBuiltInBootstrapDefault False
    VerifyBuiltInBootstrapProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function
'@)
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(@"
Public Function VerifyCompileProbe() As String
    VerifyCompileProbe = "COMPILED"
End Function
"@)
    $tests = @(
        'VerifyCompileProbe',
        'VerifyBuiltInBootstrapProbe',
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

$failed = $results | Where-Object {
    $_.result -ne 'PASS' -and $_.result -ne 'COMPILED' -and $_.test -ne 'VerifyBuiltInBootstrapProbe'
}
if ($failed) {
    Write-Host "`nFAILED: $($failed.Count)"
    exit 1
}
Write-Host "`nALL PASS"
