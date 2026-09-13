$ErrorActionPreference = 'Stop'
$reviewRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$progressPath = Join-Path $env:TEMP 'device-expiry-selftest-progress.txt'
if (Test-Path -LiteralPath $progressPath) {
    Remove-Item -LiteralPath $progressPath -Force
}

$reviewExcel = New-Object -ComObject Excel.Application
$reviewBook = $null
try {
    $reviewExcel.Visible = $false
    $reviewExcel.DisplayAlerts = $false
    $reviewBook = $reviewExcel.Workbooks.Add()
    $reviewFiles = Get-ChildItem -LiteralPath $reviewRoot -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($reviewFile in $reviewFiles) {
        $reviewSource = [IO.File]::ReadAllText($reviewFile.FullName)
        if ($reviewFile.Name -eq 'modDeviceExpiryRefreshSelfTest.bas') {
            $reviewSource += @'

Public Sub WriteDeviceSelfTestProgress(ByVal labelText As String)
    Dim fileNumber As Integer

    fileNumber = FreeFile
    Open Environ$("TEMP") & "\device-expiry-selftest-progress.txt" For Append As #fileNumber
    Print #fileNumber, Format$(Now, "hh:nn:ss") & " " & labelText
    Close #fileNumber
End Sub

Public Function DiagnoseDirectRefresh() As String
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim issues As Collection

    On Error GoTo Failed
    Set fixtureWorkbook = CreateDeviceFixture(vbNullString, "DeviceName", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    WriteDeviceSelfTestProgress("DIRECT BEFORE REFRESH")
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordSheet, 1, 20, "Report", "DIAG", DateSerial(2024, 6, 15))
    WriteDeviceSelfTestProgress("DIRECT AFTER REFRESH")
    DiagnoseDirectRefresh = "DONE " & CStr(issues.Count)
    fixtureWorkbook.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
    Exit Function
Failed:
    DiagnoseDirectRefresh = "FAIL " & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixtureWorkbook Is Nothing Then fixtureWorkbook.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
End Function
'@
            $testNumber = 0
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    '' ------- 测试 .*$', {
                param($match)
                $script:testNumber++
                "    WriteDeviceSelfTestProgress(`"TEST $script:testNumber`")`r`n$($match.Value)"
            })
            $beforeRefresh = '    WriteDeviceSelfTestProgress("BEFORE-REFRESH")' + [Environment]::NewLine + '    WriteDeviceSelfTestProgress("RANGE=" & recordSheet.UsedRange.Address)' + [Environment]::NewLine + '    recordSheet.Range("C2").Value = DateSerial(2027, 1, 1)' + [Environment]::NewLine + '    deviceRefreshResult = RunRefresh'
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    deviceRefreshResult = RunRefresh', $beforeRefresh)
            $beforePrepare = '    WriteDeviceSelfTestProgress("BEFORE-PREPARE")' + [Environment]::NewLine + '    PrepareControlledRound'
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    PrepareControlledRound', $beforePrepare)
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    modQueryAdapter.EnableControlledAdapters', '    WriteDeviceSelfTestProgress("BEFORE-ENABLE")' + [Environment]::NewLine + '    modQueryAdapter.EnableControlledAdapters')
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    modDeviceExpiryRefresh.InitializeDeviceRefreshRound', '    WriteDeviceSelfTestProgress("BEFORE-INITIALIZE")' + [Environment]::NewLine + '    modDeviceExpiryRefresh.InitializeDeviceRefreshRound')
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    modQueryAdapter.BeginControlledWritebackFixture', '    WriteDeviceSelfTestProgress("BEFORE-BEGIN-FIXTURE")' + [Environment]::NewLine + '    modQueryAdapter.BeginControlledWritebackFixture')
            $reviewSource = [regex]::Replace($reviewSource, '(?m)^    modDeviceExpiryRefresh.InitializeDeviceRefreshRound', '    WriteDeviceSelfTestProgress("SKIPPED-INITIALIZE")')
        }
        if ($reviewFile.Name -eq 'modDeviceExpiryRefresh.bas') {
            $reviewSource = $reviewSource.Replace(
                '    Set issues = New Collection',
                '    modDeviceExpiryRefreshSelfTest.WriteDeviceSelfTestProgress("AUTO-EXECUTE")' + [Environment]::NewLine + '    Set issues = New Collection')
            $reviewSource = $reviewSource.Replace(
                '        scanWindowTruncated, scanTimedOut)',
                '        scanWindowTruncated, scanTimedOut)' + [Environment]::NewLine + '    modDeviceExpiryRefreshSelfTest.WriteDeviceSelfTestProgress("AUTO-AFTER-COLLECT")')
            $reviewSource = $reviewSource.Replace(
                '    Set printableRange = GetPrintableSearchRange(ws)',
                '    modDeviceExpiryRefreshSelfTest.WriteDeviceSelfTestProgress("AUTO-COLLECT-START")' + [Environment]::NewLine + '    Set printableRange = GetPrintableSearchRange(ws)')
        }
        if ($reviewFile.Name -eq 'modEmissionReportCore.bas') {
            $reviewSource = $reviewSource.Replace(
                '    Dim refreshIssues As Collection',
                '    Dim refreshIssues As Collection')
            $reviewSource = $reviewSource.Replace(
                '    On Error GoTo RefreshFailed',
                '    modDeviceExpiryRefreshSelfTest.WriteDeviceSelfTestProgress("CORE-REFRESH-START")' + [Environment]::NewLine + '    On Error GoTo RefreshFailed')
            $reviewSource = $reviewSource.Replace(
                '        recordWs, sectionStartRow, sectionEndRow, reportSheetName, reportNumber, reportTestEnd, False)',
                '        recordWs, sectionStartRow, sectionEndRow, reportSheetName, reportNumber, reportTestEnd, False)' + [Environment]::NewLine + '    modDeviceExpiryRefreshSelfTest.WriteDeviceSelfTestProgress("CORE-AFTER-REFRESH")')
        }
        $reviewType = 1
        if ($reviewFile.Extension -eq '.cls') {
            $reviewType = 2
            $reviewSource = $reviewSource.Substring($reviewSource.IndexOf('Option Explicit'))
        }
        $reviewSource = [regex]::Replace($reviewSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $reviewComponent = $reviewBook.VBProject.VBComponents.Add($reviewType)
        $reviewComponent.Name = $reviewFile.BaseName
        $reviewComponent.CodeModule.AddFromString($reviewSource)
    }
    $reviewProbe = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '../code-review-2026-09-12/review-probes.bas'))
    $reviewBook.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString($reviewProbe)
    $reviewBook.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(@"
Public Function DiagnoseNoOp() As String
    DiagnoseNoOp = ""OK""
End Function

Public Function DiagnoseInitialize() As String
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    DiagnoseInitialize = ""OK""
End Function
"@)
    $result = $reviewExcel.Run("'$($reviewBook.Name)'!DiagnoseInitialize")
    Write-Output $result
} finally {
    if ($null -ne $reviewBook) { $reviewBook.Close($false) }
    $reviewExcel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($reviewExcel)
}
if (Test-Path -LiteralPath $progressPath) {
    Get-Content -LiteralPath $progressPath
}
