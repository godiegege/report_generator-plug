param(
    [string]$Source = 'C:\Users\lyb\Desktop\19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm',
    [switch]$RepairSettings
)
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($Source, 0, $true)
    $excel.Calculation = -4135
    $excel.AutomationSecurity = 1
    foreach ($name in @('modCalibrationBridge', 'modQueryAdapter', 'modDeviceExpiryRefresh')) {
        $module = $book.VBProject.VBComponents.Item($name).CodeModule
        $body = $module.Lines(1, $module.CountOfLines)
        Write-Output "$name lines=$($module.CountOfLines)"
        if ($name -eq 'modQueryAdapter') {
            $hasSegments = $body.Contains('Public Sub BeginQuerySegment()')
            Write-Output "query_segments=$hasSegments"
        }
        if ($name -eq 'modCalibrationBridge') {
            $hasBatch = $body.Contains('Public Function QueryDevices(')
            Write-Output "batch_queries=$hasBatch"
            [regex]::Matches($body, '(?m)^Private Const DEFAULT_(HOST|PORT)[^\r\n]*') |
                ForEach-Object { Write-Output $_.Value }
        }
    }
    $probe = $book.VBProject.VBComponents.Add(1)
    $probe.Name = 'modLiveDeviceDiagnostic'
    $probe.CodeModule.AddFromString(@'
Option Explicit
Public Function ReadBridgeSettings() As String
    ReadBridgeSettings = "Script=" & GetSetting("EmissionReport", "CalibrationBridge", "Script", "<missing>") & _
        vbLf & "Host=" & GetSetting("EmissionReport", "CalibrationBridge", "Host", "<missing>") & _
        vbLf & "Port=" & GetSetting("EmissionReport", "CalibrationBridge", "Port", "<missing>")
End Function
Public Sub RepairStaleBridgeSettings()
    If GetSetting("EmissionReport", "CalibrationBridge", "Host", "") <> "localhost" Then
        Err.Raise 5, , "Unexpected host; no settings changed"
    End If
    If GetSetting("EmissionReport", "CalibrationBridge", "Script", "") <> _
        "C:\Users\lyb\AppData\Local\Temp\rad5C37A.vbs" Then
        Err.Raise 5, , "Unexpected script; no settings changed"
    End If
    DeleteSetting "EmissionReport", "CalibrationBridge", "Script"
    DeleteSetting "EmissionReport", "CalibrationBridge", "Host"
    DeleteSetting "EmissionReport", "CalibrationBridge", "Port"
End Sub
Public Function DiagnoseLiveDevice() As String
    Dim result As Object, key As Variant, output As String
    modQueryAdapter.InitializeQueryAdapters
    modQueryAdapter.EnableRealAdapters
    modQueryAdapter.StartRoundBudget 30000
    modQueryAdapter.BeginQuerySegment
    Set result = modCalibrationBridge.QueryDevice("45502987")
    modQueryAdapter.EndQuerySegment
    output = "elapsed_ms=" & CStr(modQueryAdapter.GetRoundElapsedMs())
    For Each key In result.Keys
        output = output & vbLf & CStr(key) & "=" & CStr(result(key))
    Next key
    If result("Status") <> "QUERY_SUCCESS" Then Err.Raise 5, , output
    DiagnoseLiveDevice = output
End Function
Public Function DiagnoseRecordSection() As String
    Dim issues As Collection, issue As Variant, output As String
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        ThisWorkbook.Worksheets("记录单"), 277, 367, "加油", "QC26D71EE9N71", _
        DateSerial(2026, 8, 29), False, "")
    For Each issue In issues
        output = output & CStr(issue("Location")) & " " & CStr(issue("Summary")) & vbLf
    Next issue
    If InStr(output, "ROUND_TIMEOUT") > 0 Or InStr(output, "NETWORK_ERROR") > 0 Then
        Err.Raise 5, , output
    End If
    If InStr(output, "45502987") = 0 Then Err.Raise 5, , "Target device not exercised"
    DiagnoseRecordSection = output
End Function
'@)
    Write-Output ($excel.Run("'$($book.Name)'!modLiveDeviceDiagnostic.ReadBridgeSettings"))
    if ($RepairSettings) {
        $excel.Run("'$($book.Name)'!modLiveDeviceDiagnostic.RepairStaleBridgeSettings")
        Write-Output ($excel.Run("'$($book.Name)'!modLiveDeviceDiagnostic.ReadBridgeSettings"))
    }
    foreach ($entry in @(
        'modQueryAdapter.GetCredentialSourceDescription',
        'modCalibrationBridge.GetCalibrationBridgeSourceDescription',
        'modLiveDeviceDiagnostic.DiagnoseLiveDevice',
        'modLiveDeviceDiagnostic.DiagnoseRecordSection'
    )) {
        Write-Output "entry=$entry"
        Write-Output ($excel.Run("'$($book.Name)'!$entry"))
    }
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
