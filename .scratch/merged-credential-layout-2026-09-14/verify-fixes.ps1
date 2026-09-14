# 验证两项修复：
#   1) 旧版 B10:G10 合并布局下取出/清理/写回不再报 1004
#   2) 保存失败时不改表内账号格，不留下"新账号 + 旧密码"
# 全部在新建的 Excel 实例和内存夹具里跑：不修改业务工作簿，不写任何凭据。
$ErrorActionPreference = 'Stop'
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
$results = [Collections.Generic.List[object]]::new()
$fixturePath = Join-Path $PSScriptRoot ('fixture-' + [guid]::NewGuid() + '.xlsm')

function Add-Result($name, $value, $expected) {
    $results.Add([pscustomobject]@{ test = $name; result = "$value"; expected = $expected })
    Write-Output ("{0} : {1}" -f $name, $value)
}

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
    Write-Output "Imported $($files.Count) modules"

    # ---- 只在内存夹具里打桩：弹窗、写入凭据管理器、来源探测都不真跑 ----
    $adapter = $book.VBProject.VBComponents.Item('modQueryAdapter').CodeModule
    $adapterSource = $adapter.Lines(1, $adapter.CountOfLines)
    $adapterSource = $adapterSource.Replace(
        "    Optional ByVal forBootstrap As Boolean = False) As Boolean`r`n`r`n    Dim info As QueryCredentialUiInfo",
        "    Optional ByVal forBootstrap As Boolean = False) As Boolean`r`n" +
        "    userName = `"probe-new-business`"`r`n" +
        "    password = `"ProbeNew1`"`r`n" +
        "    PromptQueryCredential = True`r`n" +
        "    Exit Function`r`n`r`n    Dim info As QueryCredentialUiInfo")
    $adapterSource = $adapterSource.Replace(
        "    ByVal userName As String, ByVal password As String) As Boolean`r`n`r`n    Dim saved As Boolean",
        "    ByVal userName As String, ByVal password As String) As Boolean`r`n" +
        "    SaveQueryCredential = modEmissionReportCore.ProbeSaveShouldSucceed()`r`n" +
        "    Exit Function`r`n`r`n    Dim saved As Boolean")
    $adapterSource = $adapterSource.Replace(
        "Public Function GetCredentialSourceShortText() As String`r`n",
        "Public Function GetCredentialSourceShortText() As String`r`n    GetCredentialSourceShortText = `"probe`"`r`n    Exit Function`r`n")
    $adapterSource = $adapterSource.Replace(
        "Public Function GetBootstrapCredentialSourceShortText() As String`r`n",
        "Public Function GetBootstrapCredentialSourceShortText() As String`r`n    GetBootstrapCredentialSourceShortText = `"probe`"`r`n    Exit Function`r`n")
    $adapter.DeleteLines(1, $adapter.CountOfLines)
    $adapter.AddFromString($adapterSource)

    $bridge = $book.VBProject.VBComponents.Item('modCalibrationBridge').CodeModule
    $bridgeSource = $bridge.Lines(1, $bridge.CountOfLines)
    $bridgeSource = $bridgeSource.Replace(
        "Public Function GetCalibrationBridgeSourceShortText( _",
        "Public Function GetCalibrationBridgeSourceShortTextProbeShadowed( _")
    $bridge.DeleteLines(1, $bridge.CountOfLines)
    $bridge.AddFromString($bridgeSource)
    $bridge.AddFromString(@'

Public Function GetCalibrationBridgeSourceShortText( _
    Optional ByVal materializeBridge As Boolean = True) As String
    GetCalibrationBridgeSourceShortText = "probe"
End Function
'@)

    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString(@'

' ---- 以下仅为复审探针，不进仓库 ----

' 模块内的 Private MsgBox 会遮住 VBA.MsgBox，让探针不被弹窗挡住
Private Function MsgBox( _
    ByVal prompt As Variant, Optional ByVal buttons As Variant, _
    Optional ByVal title As Variant, Optional ByVal helpFile As Variant, _
    Optional ByVal context As Variant) As Long
    MsgBox = vbOK
End Function

Public Function ProbeSaveShouldSucceed(Optional ByVal newValue As Variant) As Boolean
    Static current As Boolean
    If Not IsMissing(newValue) Then current = CBool(newValue)
    ProbeSaveShouldSucceed = current
End Function

Public Function ProbeSelfTests() As String
    ProbeSelfTests = RunQueryCredentialSecuritySelfTests()
End Function

' 旧实现：一次性清四格。只用来证明旧版布局下这一步确实会报 1004。
Public Function ProbeLegacyLayoutOldImplementation() As String
    Dim ws As Worksheet
    On Error GoTo ProbeFailed
    Set ws = ProbeLegacySheet()
    ws.Range(QueryCredentialCellsAddress()).ClearContents
    ProbeLegacyLayoutOldImplementation = "cleared=True"
    Exit Function
ProbeFailed:
    ProbeLegacyLayoutOldImplementation = "raised=" & CStr(Err.Number)
End Function

' 现实现：旧版布局下取出、清理、写回三步都必须过，并且值要还原
Public Function ProbeLegacyLayoutCurrent() As String
    Dim ws As Worksheet
    Dim captured As Variant
    On Error GoTo ProbeFailed
    Set ws = ProbeLegacySheet()
    captured = CaptureQueryCredentialCells(ThisWorkbook)
    ScrubQueryCredentialCells ThisWorkbook
    VerifyNoQueryCredentialCells ThisWorkbook
    ProbeLegacyLayoutCurrent = "scrubbed=" & _
        CStr(Len(CStr(ws.Range("B9").Value2)) = 0 And _
             Len(CStr(ws.Range("D9").Value2)) = 0 And _
             Len(CStr(ws.Range("B10").Value2)) = 0)
    RestoreQueryCredentialCells ThisWorkbook, captured
    ProbeLegacyLayoutCurrent = ProbeLegacyLayoutCurrent & "; restored=" & _
        CStr(ws.Range("B9").Value2 = "legacy-business" And _
             ws.Range("D9").Value2 = "Legacy01" And _
             ws.Range("B10").Value2 = "legacy-status")
    Exit Function
ProbeFailed:
    ProbeLegacyLayoutCurrent = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function

' 把设置表恢复成旧版形状：第 10 行是 B10:G10 合并的状态行
Private Function ProbeLegacySheet() As Worksheet
    Dim ws As Worksheet
    If WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    Else
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = SETTINGS_SHEET
    End If
    ws.Range("A1:H20").UnMerge
    ws.Range("A1:H20").ClearContents
    ws.Range("B10:G10").Merge
    ws.Range("B9").Value2 = "legacy-business"
    ws.Range("D9").Value2 = "Legacy01"
    ws.Range("B10").Value2 = "legacy-status"
    Set ProbeLegacySheet = ws
End Function

' 端到端：跑真正的"账号存入凭据管理器"按钮入口，看两格怎么变
Public Function ProbeSavePairing(ByVal saveSucceeds As Boolean) As String
    Dim ws As Worksheet
    On Error GoTo ProbeFailed
    If WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    Else
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = SETTINGS_SHEET
    End If
    ws.Range("A1:H20").UnMerge
    ws.Range("A1:H20").ClearContents
    EnsureQueryCredentialUi ws
    ws.Range("B9").Value2 = "probe-old-business"
    ws.Range("D9").Value2 = "ProbeOld1"

    ProbeSaveShouldSucceed saveSucceeds
    SaveQueryCredentialFromSettings

    ProbeSavePairing = "user=" & CStr(ws.Range("B9").Value2) & _
        "; password=" & CStr(ws.Range("D9").Value2)
    Exit Function
ProbeFailed:
    ProbeSavePairing = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function
'@)

    $book.SaveAs($fixturePath, 52)
    $name = $book.Name

    Add-Result 'ProbeLegacyLayoutOldImplementation' `
        $excel.Run("'$name'!ProbeLegacyLayoutOldImplementation") 'raised=1004'
    Add-Result 'ProbeLegacyLayoutCurrent' `
        $excel.Run("'$name'!ProbeLegacyLayoutCurrent") 'scrubbed=True; restored=True'
    Add-Result 'ProbeSavePairing(saveFails)' `
        $excel.Run("'$name'!ProbeSavePairing", $false) 'user=probe-old-business; password=ProbeOld1'
    Add-Result 'ProbeSavePairing(saveSucceeds)' `
        $excel.Run("'$name'!ProbeSavePairing", $true) 'user=probe-new-business; password='
    Add-Result 'RunQueryCredentialSecuritySelfTests' `
        $excel.Run("'$name'!ProbeSelfTests") 'PASS'
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Remove-Item $fixturePath -ErrorAction SilentlyContinue
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (
        Join-Path $PSScriptRoot 'verify-fixes-results.json')
}

$failed = $results | Where-Object { $_.result -ne $_.expected }
if ($failed) {
    foreach ($item in $failed) {
        Write-Output "MISMATCH $($item.test): got [$($item.result)] expected [$($item.expected)]"
    }
    exit 1
}
Write-Output "`nALL EXPECTED"
