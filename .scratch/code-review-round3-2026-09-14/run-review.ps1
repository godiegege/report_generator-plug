# 第三轮复审：在独立 Excel 实例中运行现有自测与边界探针，不访问业务工作簿、不写任何凭据。
# 探针只在内存夹具和本目录下的临时文件里运行，结束后删除临时文件并退出实例。
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$fixturePath = Join-Path $PSScriptRoot ('fixture-' + [guid]::NewGuid() + '.xlsm')
$archivePath = Join-Path $PSScriptRoot ('archive-' + [guid]::NewGuid() + '.xlsx')
$tempCopyPath = Join-Path $PSScriptRoot ('tempcopy-' + [guid]::NewGuid() + '.xlsm')

Add-Type @"
using System;using System.Runtime.InteropServices;
public class ReviewWin32 { [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid); }
"@

$results = [Collections.Generic.List[object]]::new()
function Add-Result($name, $value, $expected, $elapsed) {
    $results.Add([pscustomobject]@{ test = $name; result = "$value"; expected = $expected; elapsedMs = $elapsed })
    Write-Output ("{0,-42} {1}" -f $name, $value)
}
function Invoke-Macro($name, $expected) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    try { $value = $excel.Run("'$($book.Name)'!$name") }
    catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+', ' ') }
    Add-Result $name $value $expected $watch.ElapsedMilliseconds
}

$excel = New-Object -ComObject Excel.Application
$excelPid = 0
[void][ReviewWin32]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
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

    # ---- 复审探针：加进 modEmissionReportCore 以便调用 Private 成员；只存在于内存夹具 ----
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString(@'

Public Function ReviewCompileProbe() As String
    ReviewCompileProbe = "COMPILED"
End Function

' Artifact check must cover each of the four input cells individually
Public Function ReviewVerifyEachCellProbe() As String
    Dim fixture As Workbook
    Dim ws As Worksheet
    Dim cellList As Variant
    Dim i As Long
    Dim raised As Long
    Dim report As String
    On Error GoTo ProbeFailed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws
    cellList = Array("B9", "D9", "B10", "D10")
    For i = 0 To 3
        ScrubQueryCredentialCells fixture
        ws.Range(CStr(cellList(i))).Value2 = "residual"
        raised = 0
        On Error Resume Next
        VerifyNoQueryCredentialCells fixture
        raised = Err.Number
        Err.Clear
        On Error GoTo ProbeFailed
        If raised <> 0 Then
            report = report & CStr(cellList(i)) & "=raised;"
        Else
            report = report & CStr(cellList(i)) & "=MISSED;"
        End If
    Next i
    fixture.Close False
    ReviewVerifyEachCellProbe = report
    Exit Function
ProbeFailed:
    report = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close False
    ReviewVerifyEachCellProbe = report
End Function

' Capture/scrub/restore fidelity for tricky text. useTextFormat=True is the prepared-UI state;
' False simulates an input cell that lost its text format (e.g. pasted with General format).
Public Function ReviewRoundTripProbe(ByVal useTextFormat As Boolean) As String
    Dim fixture As Workbook
    Dim ws As Worksheet
    Dim samples As Variant
    Dim i As Long
    Dim captured As Variant
    Dim before As String
    Dim after As String
    Dim report As String
    Dim target As Range
    Dim setErr As Long
    Dim readBack As String
    Dim viaPrefix As String
    On Error GoTo ProbeFailed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws
    If Not useTextFormat Then ws.Range(QueryCredentialCellsAddress()).NumberFormat = "General"
    samples = Array("=abc", "00123456", "1/2", "1E5", "TRUE", " x ", "+5", "-", "12345678")
    Set target = ws.Range(QUERY_CRED_PASSWORD_CELL)
    For i = LBound(samples) To UBound(samples)
        target.ClearContents
        viaPrefix = ""
        On Error Resume Next
        target.Value2 = samples(i)
        setErr = Err.Number
        Err.Clear
        On Error GoTo ProbeFailed
        readBack = vbNullString
        If Not IsError(target.Value2) Then readBack = CStr(target.Value2)
        ' If direct assignment did not yield the same text, enter it the way an operator would (leading apostrophe)
        If setErr <> 0 Or readBack <> CStr(samples(i)) Or target.HasFormula Then
            target.ClearContents
            target.Formula = "'" & CStr(samples(i))
            viaPrefix = " (typed via prefix; direct set err=" & CStr(setErr) & ")"
        End If
        If IsError(target.Value2) Then
            before = "ERRVAL"
        Else
            before = TypeName(target.Value2) & ":" & CStr(target.Value2)
        End If
        captured = CaptureQueryCredentialCells(fixture)
        ScrubQueryCredentialCells fixture
        RestoreQueryCredentialCells fixture, captured
        If IsError(target.Value2) Then
            after = "ERRVAL"
        Else
            after = TypeName(target.Value2) & ":" & CStr(target.Value2)
        End If
        If target.HasFormula Then after = after & "(FORMULA " & target.Formula & ")"
        If before = after Then
            report = report & "[" & CStr(samples(i)) & "] ok" & viaPrefix & "; "
        Else
            report = report & "[" & CStr(samples(i)) & "] CHANGED " & before & " -> " & after & viaPrefix & "; "
        End If
    Next i
    fixture.Close False
    ReviewRoundTripProbe = report
    Exit Function
ProbeFailed:
    report = report & "PROBE_ERROR at [" & CStr(samples(i)) & "] " & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close False
    ReviewRoundTripProbe = report
End Function

' Legacy B10:G10 merged layout (module updated, settings UI not re-run):
'   1) the sheet source must not treat the status text as a bootstrap account;
'   2) where does the status refresh land.
Public Function ReviewLegacySheetSourceProbe() As String
    Dim ws As Worksheet
    Dim cred As Object
    Dim bizSource As String
    Dim bootSource As String
    Dim report As String
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SETTINGS_SHEET
    ws.Range("B10:G10").Merge
    ws.Range("B10").Value2 = "legacy-status-text"
    ws.Range("B9").Value2 = "legacy-user"
    ws.Range("D9").Value2 = "Legacy01"
    modQueryAdapter.OverrideSharedCredentialPath Environ$("TEMP") & "\review-no-such-credential.ini"
    modQueryAdapter.ClearCredentialCache
    Set cred = modQueryAdapter.GetQueryCredential()
    If cred Is Nothing Then bizSource = "Nothing" Else bizSource = CStr(cred("Source"))
    Set cred = modQueryAdapter.GetBootstrapCredential()
    If cred Is Nothing Then bootSource = "Nothing" Else bootSource = CStr(cred("Source"))
    RefreshQueryCredentialStatus ws, False
    report = "businessSource=" & bizSource & "; bootstrapSource=" & bootSource & _
        "; B10after=[" & CStr(ws.Range("B10").Value2) & "]; E10after=[" & CStr(ws.Range("E10").Value2) & "]"
    modQueryAdapter.ClearCredentialCache
    modQueryAdapter.OverrideSharedCredentialPath vbNullString
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    ReviewLegacySheetSourceProbe = report
    Exit Function
ProbeFailed:
    report = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    modQueryAdapter.ClearCredentialCache
    modQueryAdapter.OverrideSharedCredentialPath vbNullString
    Application.DisplayAlerts = False
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = True
    ReviewLegacySheetSourceProbe = report
End Function

' Regression: link-free archive must not carry the four cells (same probe as previous round)
Public Function VerifyArchiveProbe(ByVal archivePath As String) As String
    Dim ws As Worksheet
    Dim archived As Workbook
    Dim archivedWs As Worksheet
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws
    ws.Range("B9").Value2 = "review-business"
    ws.Range("D9").Value2 = "Review12"
    ws.Range("B10").Value2 = "review-bootstrap"
    ws.Range("D10").Value2 = "Review34"
    CreateArchiveWithoutLinks ThisWorkbook, archivePath
    Set archived = modOfficeSafety.OpenWorkbookSafely(archivePath)
    Set archivedWs = archived.Worksheets(SETTINGS_SHEET)
    VerifyArchiveProbe = "businessPasswordRetained=" & _
        CStr(archivedWs.Range("D9").Value2 = "Review12") & _
        "; bootstrapPasswordRetained=" & _
        CStr(archivedWs.Range("D10").Value2 = "Review34") & _
        "; businessUserRetained=" & _
        CStr(archivedWs.Range("B9").Value2 = "review-business") & _
        "; bootstrapUserRetained=" & _
        CStr(archivedWs.Range("B10").Value2 = "review-bootstrap") & _
        "; sourceWorkbookKept=" & _
        CStr(ws.Range("D9").Value2 = "Review12" And ws.Range("D10").Value2 = "Review34")
    archived.Close False
    Exit Function
ProbeFailed:
    VerifyArchiveProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function

' Regression: scrub-before-copy temp copy must not carry the four cells; source values must be restored
Public Function VerifyTempCopyProbe(ByVal copyPath As String) As String
    Dim ws As Worksheet
    Dim copied As Workbook
    Dim copiedWs As Worksheet
    Dim captured As Variant
    Dim leaked As Boolean
    Dim wasSaved As Boolean
    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    ws.Range("B9").Value2 = "copy-business"
    ws.Range("D9").Value2 = "Copy12"
    ws.Range("B10").Value2 = "copy-bootstrap"
    ws.Range("D10").Value2 = "Copy34"
    ThisWorkbook.Save
    wasSaved = ThisWorkbook.Saved

    captured = CaptureQueryCredentialCells(ThisWorkbook)
    ScrubQueryCredentialCells ThisWorkbook
    SaveWorkbookCopyOrRaise ThisWorkbook, copyPath
    RestoreQueryCredentialCells ThisWorkbook, captured

    Set copied = modOfficeSafety.OpenWorkbookSafely(copyPath)
    Set copiedWs = copied.Worksheets(SETTINGS_SHEET)
    leaked = (Len(CStr(copiedWs.Range("B9").Value2)) > 0) Or _
             (Len(CStr(copiedWs.Range("D9").Value2)) > 0) Or _
             (Len(CStr(copiedWs.Range("B10").Value2)) > 0) Or _
             (Len(CStr(copiedWs.Range("D10").Value2)) > 0)
    VerifyTempCopyProbe = "tempCopyHasCredentials=" & CStr(leaked) & _
        "; sourceRestored=" & CStr( _
            ws.Range("B9").Value2 = "copy-business" And _
            ws.Range("D9").Value2 = "Copy12" And _
            ws.Range("B10").Value2 = "copy-bootstrap" And _
            ws.Range("D10").Value2 = "Copy34") & _
        "; savedBefore=" & CStr(wasSaved) & "; savedAfter=" & CStr(ThisWorkbook.Saved)
    copied.Close False
    Exit Function
ProbeFailed:
    VerifyTempCopyProbe = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function
'@)

    Invoke-Macro 'ReviewCompileProbe' 'COMPILED'
    foreach ($test in @(
        'RunDeviceExpiryRefreshSelfTests',
        'RunDeviceRefreshWorkflowSelfTests',
        'RunReportProofreadingCacheSelfTests',
        'RunCredentialTests',
        'RunQueryCredentialSecuritySelfTests',
        'RunAdapterControlledTests',
        'RunBudgetControlledTests',
        'RunEmbeddedBridgeScriptSelfTests',
        'RunCalibrationBridgeProcessSelfTests',
        'RunReportPackageSeamSelfTests')) {
        Invoke-Macro $test 'PASS'
    }
    # The process self-test used to flake; run it three more times
    foreach ($round in 1..3) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try { $value = $excel.Run("'$($book.Name)'!RunCalibrationBridgeProcessSelfTests") }
        catch { $value = "HARNESS_ERROR: " + ($_.Exception.Message -replace '\s+', ' ') }
        Add-Result "RunCalibrationBridgeProcessSelfTests#$round" $value 'PASS' $watch.ElapsedMilliseconds
    }

    Invoke-Macro 'ReviewVerifyEachCellProbe' 'B9=raised;D9=raised;B10=raised;D10=raised;'
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $value = $excel.Run("'$($book.Name)'!ReviewRoundTripProbe", $true)
    Add-Result 'ReviewRoundTripProbe(textFormat)' $value '(all ok)' $watch.ElapsedMilliseconds
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $value = $excel.Run("'$($book.Name)'!ReviewRoundTripProbe", $false)
    Add-Result 'ReviewRoundTripProbe(generalFormat)' $value '(characterize)' $watch.ElapsedMilliseconds
    Invoke-Macro 'ReviewLegacySheetSourceProbe' '(bootstrapSource<>SettingsSheet)'

    $book.SaveAs($fixturePath, 52)
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $value = $excel.Run("'$($book.Name)'!VerifyArchiveProbe", $archivePath)
    Add-Result 'VerifyArchiveProbe' $value 'businessPasswordRetained=False; bootstrapPasswordRetained=False; businessUserRetained=False; bootstrapUserRetained=False; sourceWorkbookKept=True' $watch.ElapsedMilliseconds
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $value = $excel.Run("'$($book.Name)'!VerifyTempCopyProbe", $tempCopyPath)
    Add-Result 'VerifyTempCopyProbe' $value '(tempCopyHasCredentials=False; sourceRestored=True)' $watch.ElapsedMilliseconds
} catch {
    Write-Output "FATAL: $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ test = 'FATAL'; result = "$($_.Exception.Message)"; expected = ''; elapsedMs = 0 })
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Start-Sleep -Seconds 2
    if ($excelPid -gt 0 -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
        Write-Output "review excel $excelPid still alive, stopping it"
        Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
    }
    Remove-Item $fixturePath, $archivePath, $tempCopyPath -ErrorAction SilentlyContinue
    Get-ChildItem -LiteralPath $PSScriptRoot -Filter '~*' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    $results | ConvertTo-Json -Depth 4 | Set-Content -Encoding utf8 (Join-Path $PSScriptRoot 'review-results.json')
}
