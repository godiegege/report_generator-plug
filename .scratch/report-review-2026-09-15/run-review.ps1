# 在隔离 Excel 内存工作簿中验证，不访问用户工作簿和真实凭据。
param([switch]$ProbeOnly)
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$results = [Collections.Generic.List[object]]::new()
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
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
    $module = $book.VBProject.VBComponents.Item('modDeviceExpiryRefresh').CodeModule
    $module.AddFromString(@'
Public Function ReviewBoundaryProbe() As String
    Dim wb As Workbook, ws As Worksheet, findings As Collection
    Dim info As Object, query As Object, result As Object, issue As Object
    Dim output As String
    On Error GoTo Failed
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1").Value2 = DecodeU("7F16,53F7")
    ws.Range("B1").Value2 = DecodeU("8BBE,5907,540D,79F0")
    ws.Range("C1").Value2 = DecodeU("6709,6548,671F")
    ws.Range("A2").NumberFormat = "@"
    ws.Range("A2").Value2 = "0045502987"
    ws.Range("B2").Value2 = "fixture-device"
    ws.Range("C2").NumberFormat = "yyyy-mm-dd"
    ws.Range("C2").Value = DateSerial(2023, 1, 1)
    modQueryAdapter.EnableControlledAdapters
    modQueryAdapter.BeginControlledWritebackFixture
    InitializeDeviceRefreshRound
    output = "textNumber=" & ReadDeviceNumber(ws, 2, 1, 20, 1, 3)
    ws.Range("A2").NumberFormat = "0000000000"
    ws.Range("A2").Value2 = 45502987
    output = output & ";formattedNumber=" & ReadDeviceNumber(ws, 2, 1, 20, 1, 3)
    output = output & ";pemsNumber=" & NormalizeDeviceNumberText("VMJ9GFUB-PN")
    ws.Range("A2").NumberFormat = "@"
    ws.Range("A2").Value2 = "DEV-LATE-CAL"
    Set findings = ExecuteDeviceExpiryRefresh(ws, 1, 20, "LateReport", "R-LATE", Date)
    output = output & ";lateCount=" & findings.Count
    If findings.Count > 0 Then output = output & ";lateSeverity=" & findings(1)("Severity")
    Set findings = ExecuteDeviceExpiryRefresh(ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    output = output & ";earlyCount=" & findings.Count
    output = output & ";sharedCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")
    ws.Range("C2").Value = DateSerial(2023, 1, 1)
    InitializeDeviceRefreshRound
    Set findings = ExecuteDeviceExpiryRefresh(ws, 1, 20, "EarlyReport", "R-EARLY", Date - 1)
    output = output & ";reverseEarlyCount=" & findings.Count
    If findings.Count > 0 Then
        output = output & ";reverseEarlySeverity=" & findings(1)("Severity")
    End If
    Set findings = ExecuteDeviceExpiryRefresh(ws, 1, 20, "LateReport", "R-LATE", Date)
    output = output & ";reverseLateCount=" & findings.Count
    Set info = CreateObject("Scripting.Dictionary")
    info("DeviceNumber") = "DEV-001"
    info("DeviceName") = "fixture-device"
    info("CellAddress") = ws.Name & "!C2"
    info("ExpiryDate") = DateSerial(2023, 1, 1)
    Set info("CellRef") = ws.Range("C2")
    Set info("HeaderRef") = ws.Range("C1")
    Set query = CreateQueryResult("DEV-001", QS_SUCCESS, DateSerial(2027, 1, 1), _
        True, vbNullString, vbNullString, DateSerial(2024, 1, 1), True)
    ws.Range("C2").Formula = "=DATE(2023,1,1)"
    Set result = ApplyDeviceRefreshResult(ws, info, query, DateSerial(2024, 6, 15))
    Set issue = BuildRefreshIssue(result)
    output = output & vbLf & "formulaActual=" & issue("Actual")
    output = output & ";formulaCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")
    output = output & vbLf & "formulaSummary=" & issue("Summary")
    ws.Range("C2").Value = DateSerial(2023, 1, 1)
    ws.Protect Password:="fixture"
    Set result = ApplyDeviceRefreshResult(ws, info, query, DateSerial(2024, 6, 15))
    Set issue = BuildRefreshIssue(result)
    output = output & vbLf & "protectedActual=" & issue("Actual")
    output = output & ";protectedCell=" & Format$(ws.Range("C2").Value, "yyyy-mm-dd")
    output = output & vbLf & "protectedSummary=" & issue("Summary")
    ws.Unprotect Password:="fixture"
    wb.Close False
    modQueryAdapter.EndControlledWritebackFixture
    ReviewBoundaryProbe = output
    Exit Function
Failed:
    output = output & ";ERROR=" & Err.Number & ":" & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    modQueryAdapter.EndControlledWritebackFixture
    ReviewBoundaryProbe = output
End Function
'@)
    $tests = @(
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunQueryCredentialSecuritySelfTests',
        'RunCredentialTests',
        'RunAdapterInfoTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunEmbeddedBridgeScriptSelfTests',
        'RunCalibrationBridgeProcessSelfTests',
        'RunReportPackageSeamSelfTests',
        'ReviewBoundaryProbe'
    )
    if ($ProbeOnly) { $tests = @('ReviewBoundaryProbe') }
    foreach ($test in $tests) {
        try { $value = $excel.Run("'$($book.Name)'!$test") }
        catch { $value = 'ERROR: ' + $_.Exception.Message }
        $results.Add([pscustomobject]@{ test = $test; result = "$value" })
        Write-Output "$test : $value"
    }
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $resultName = 'results.json'
    if ($ProbeOnly) { $resultName = 'boundary-results.json' }
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot $resultName)
}
