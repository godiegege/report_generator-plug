# 在独立 Excel 实例中运行现有自测及边界探针，不访问业务工作簿。
$ErrorActionPreference = 'Stop'
$reviewRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $reviewRoot -File | Where-Object {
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
    $tests = @(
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
        $value = $excel.Run("'$($book.Name)'!$test")
        $results.Add([pscustomobject]@{test = $test; result = "$value"})
        Write-Output "$test : $value"
    }
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString(@'
Public Function ReviewLegacyLayoutProbe() As String
    Dim fixture As Workbook
    Dim ws As Worksheet
    Dim errorNumber As Long
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = SETTINGS_SHEET
    ws.Range("B10:G10").Merge
    ws.Range("B10").Value2 = "old-status"
    On Error Resume Next
    ScrubQueryCredentialCells fixture
    errorNumber = Err.Number
    On Error GoTo 0
    fixture.Close False
    ReviewLegacyLayoutProbe = "scrubError=" & CStr(errorNumber)
End Function

Public Function ReviewFailedSaveProbe() As String
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws
    ws.Range("B9").Value2 = "original-user"
    ws.Range("D9").Value2 = "Original1"
    SaveQueryCredentialFromSettings
    ReviewFailedSaveProbe = "originalUserRetained=" & _
        CStr(ws.Range("B9").Value2 = "original-user") & _
        "; originalPasswordRetained=" & CStr(ws.Range("D9").Value2 = "Original1")
    ws.Delete
End Function
'@)
    $value = $excel.Run("'$($book.Name)'!ReviewLegacyLayoutProbe")
    $results.Add([pscustomobject]@{test = 'ReviewLegacyLayoutProbe'; result = "$value"})
    Write-Output "ReviewLegacyLayoutProbe : $value"

    # 仅替换内存夹具里的外部对话框、凭据保存和末尾提示，不修改源码。
    $adapter = $book.VBProject.VBComponents.Item('modQueryAdapter').CodeModule
    $start = $adapter.ProcStartLine('PromptQueryCredential', 0)
    $count = $adapter.ProcCountLines('PromptQueryCredential', 0)
    $adapter.DeleteLines($start, $count)
    $adapter.AddFromString(@'
Public Function PromptQueryCredential(ByRef userName As String, _
    ByRef password As String, Optional ByVal forBootstrap As Boolean = False) As Boolean
    userName = "replacement-user"
    password = "Replace1"
    PromptQueryCredential = True
End Function
'@)
    $start = $adapter.ProcStartLine('SaveQueryCredential', 0)
    $count = $adapter.ProcCountLines('SaveQueryCredential', 0)
    $adapter.DeleteLines($start, $count)
    $adapter.AddFromString(@'
Public Function SaveQueryCredential(ByVal userName As String, _
    ByVal password As String) As Boolean
    SaveQueryCredential = False
End Function
'@)
    $start = $core.ProcStartLine('SaveQueryCredentialFromSettings', 0)
    $count = $core.ProcCountLines('SaveQueryCredentialFromSettings', 0)
    $source = $core.Lines($start, $count)
    $source = $source.Replace('RefreshQueryCredentialStatus ws, False', 'Exit Sub')
    $core.DeleteLines($start, $count)
    $core.AddFromString($source)
    $value = $excel.Run("'$($book.Name)'!ReviewFailedSaveProbe")
    $results.Add([pscustomobject]@{test = 'ReviewFailedSaveProbe'; result = "$value"})
    Write-Output "ReviewFailedSaveProbe : $value"
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'review-results.json')
}
