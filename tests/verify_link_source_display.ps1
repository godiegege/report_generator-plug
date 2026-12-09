$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$tempDir = Join-Path $env:TEMP ("link-source-O'Brien-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempDir | Out-Null
$oldPath = Join-Path $tempDir 'old.xlsx'
$newPath = Join-Path $tempDir 'selected.xlsx'
$excel = New-Object -ComObject Excel.Application
$book = $null
$watchdog = $null
$pidFile = Join-Path $tempDir 'excel-pid.txt'
$stopFile = Join-Path $tempDir 'watchdog-stop.txt'
$dialogLog = Join-Path $tempDir 'dialogs.log'

Add-Type @'
using System;
using System.Runtime.InteropServices;
public class ExcelWindowProcess {
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr handle, out int processId);
}
'@

try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $excelPid = 0
    [void][ExcelWindowProcess]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    Set-Content -LiteralPath $pidFile -Value $excelPid -Encoding ascii
    $watchdog = Start-Process powershell -PassThru -WindowStyle Hidden -ArgumentList @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $PSScriptRoot 'dismiss_excel_dialogs.ps1'),
        '-PidFile', $pidFile, '-StopFile', $stopFile, '-LogFile', $dialogLog)
    foreach ($path in @($oldPath, $newPath)) {
        $sourceBook = $excel.Workbooks.Add()
        $sourceBook.Worksheets.Item(1).Range('A1').Value2 = 42
        $sourceBook.SaveAs($path, 51)
        $sourceBook.Close($false)
    }
    $book = $excel.Workbooks.Add()
    $book.Worksheets.Item(1).Name = 'ReportFixture'
    $formulaFolder = $tempDir.Replace("'", "''")
    $book.Worksheets.Item(1).Range('A1').Formula = "='$formulaFolder\[old.xlsx]Sheet1'!" + '$A$1'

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
    $book.SaveAs((Join-Path $tempDir 'link-probe.xlsm'), 52)

    $probe = @'
Public Function RunLinkSourceDisplayProbe( _
    ByVal oldSource As String, ByVal newSource As String) As String
    Dim ws As Worksheet
    Dim saved As Object
    Dim savedItem As Variant
    Dim linkType As String
    Dim key As String
    Dim errorText As String
    Dim validationLog As String
    Dim importLog As String
    Dim issueLog As String
    Dim replacedCount As Long
    Dim skippedCount As Long
    Dim attemptedCount As Long
    Dim fileUrlNewSource As String
    Dim customFrontLabel As String
    Dim links As Variant
    Dim changeDetail As String

    On Error GoTo Failed
    links = ThisWorkbook.LinkSources(xlLinkTypeExcelLinks)
    If IsEmpty(links) Then FailProbe "real external link missing"
    If StrComp(CStr(links(LBound(links))), oldSource, vbTextCompare) <> 0 Then
        FailProbe "real external link path"
    End If
    linkType = U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F")
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = LinkMapSheetName()
    ws.Cells(5, "B").Value2 = linkType
    ws.Cells(5, "C").Value2 = oldSource

    SetLinkMappingRowSource ws, 5, newSource
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "selected source"
    If CStr(ws.Cells(5, "G").Value2) <> newSource Then FailProbe "visible path"
    If ws.Cells(5, "G").Hyperlinks.Count <> 1 Then FailProbe "hyperlink count"
    If ws.Cells(5, "G").Hyperlinks(1).Address <> newSource Then FailProbe "hyperlink target"

    RebaseLinkMappingRowToCurrentSource ws, 5, newSource
    If CStr(ws.Cells(5, "C").Value2) <> newSource Then FailProbe "current source"
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "rebased source"
    If CStr(ws.Cells(5, "G").Value2) <> newSource Then FailProbe "rebased display"
    PrepareExternalLinkMappingsForAutomaticSave ThisWorkbook
    If CStr(ws.Cells(5, "G").Value2) <> newSource Then FailProbe "save display"
    If SetLinkMappingRowSource(ws, 5, newSource) Then FailProbe "same source counted"
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then FailProbe "same source action"
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "same source path"

    ws.Cells(5, "E").Value2 = U("66FF,6362")
    If Not ValidateAllLinkMappings(ThisWorkbook, validationLog) Then
        FailProbe "completed row validation"
    End If
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then
        FailProbe "completed row action"
    End If
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "completed source"
    If CStr(ws.Cells(5, "G").Value2) <> newSource Then FailProbe "completed display"
    If CStr(ws.Cells(5, "J").Value2) <> U("4FDD,7559,65E7,6E90") Then
        FailProbe "completed status"
    End If

    ws.Cells(5, "E").Value2 = U("4FDD,7559")
    RebaseLinkMappingRowToCurrentSource ws, 5, newSource

    ws.Cells(5, "E").Value2 = U("66FF,6362")
    Set saved = CreateObject("Scripting.Dictionary")
    SaveExistingLinkMappings ws, saved
    key = LinkMappingKey(linkType, newSource)
    If Not saved.Exists(key) Then FailProbe "saved mapping"
    savedItem = saved(key)
    If CStr(savedItem(0)) <> U("4FDD,7559") Then FailProbe "scanned action"
    If CStr(savedItem(1)) <> newSource Then FailProbe "scanned source"
    ws.Cells.Clear
    WriteLinkMapRow ws, 5, 1, linkType, newSource, CStr(savedItem(0)), _
                    CStr(savedItem(1)), 0, vbNullString, CStr(savedItem(2))
    If CStr(ws.Cells(5, "G").Value2) <> newSource Then FailProbe "refresh display"

    ws.Cells(5, "F").Value2 = oldSource
    PrepareExternalLinkMappingsForAutomaticSave ThisWorkbook
    If Len(CStr(ws.Cells(5, "F").Value2)) > 0 Then FailProbe "manual keep source"
    If Len(CStr(ws.Cells(5, "G").Value2)) > 0 Then FailProbe "manual keep display"

    ws.Cells(5, "C").Value2 = oldSource
    ws.Cells(5, "D").Value2 = LinkSourceFileName(oldSource)
    SetLinkMappingRowSource ws, 5, newSource
    SaveExternalLinkMappings
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "manual save source"
    If CStr(ws.Cells(5, "G").Value2) <> newSource Then FailProbe "manual save display"
    If CStr(ws.Cells(5, "J").Value2) <> U("6587,4EF6,5B58,5728") Then
        FailProbe "manual save status"
    End If

    WriteCustomLinkCheckSheet ThisWorkbook, vbNullString, vbNullString
    If CStr(ThisWorkbook.Worksheets(CHECK_SHEET).Cells(6, "D").Value2) <> _
       LinkSourceFileName(newSource) Then FailProbe "export filename"
    If CStr(ThisWorkbook.Worksheets(CHECK_SHEET).Cells(6, "F").Value2) <> _
       newSource Then FailProbe "export path"

    If Not TryChangeWorkbookLink( _
        ThisWorkbook, oldSource, newSource, xlLinkTypeExcelLinks, changeDetail) Then
        FailProbe "real link replacement: " & changeDetail
    End If
    links = ThisWorkbook.LinkSources(xlLinkTypeExcelLinks)
    If StrComp(CStr(links(LBound(links))), newSource, vbTextCompare) <> 0 Then
        FailProbe "real link target"
    End If

    RebaseLinkMappingRowToCurrentSource ws, 5, newSource
    If CStr(ws.Cells(5, "D").Value2) <> LinkSourceFileName(oldSource) Then
        FailProbe "front label changed on rebase"
    End If
    WriteCustomLinkCheckSheet ThisWorkbook, vbNullString, vbNullString
    If Len(CStr(ThisWorkbook.Worksheets(CHECK_SHEET).Cells(6, "D").Value2)) > 0 Then
        FailProbe "completed keep filename"
    End If
    If Len(CStr(ThisWorkbook.Worksheets(CHECK_SHEET).Cells(6, "F").Value2)) > 0 Then
        FailProbe "completed keep path"
    End If

    ' Re-running link replacement on an unchanged completed link must skip directly
    ' and keep the front-most column label (D) unchanged.
    importLog = vbNullString
    issueLog = vbNullString
    ApplyConfiguredLinkMappings ThisWorkbook, importLog, issueLog, _
        replacedCount, skippedCount, attemptedCount
    If replacedCount <> 0 Or attemptedCount <> 0 Or skippedCount <> 1 Then
        FailProbe "completed keep row not skipped"
    End If
    If CStr(ws.Cells(5, "J").Value2) <> U("94FE,63A5,672A,6539,53D8,FF0C,5DF2,8DF3,8FC7") Then
        FailProbe "skipped status on keep row"
    End If
    If CStr(ws.Cells(5, "D").Value2) <> LinkSourceFileName(oldSource) Then
        FailProbe "front label changed on skip"
    End If

    ws.Cells(5, "E").Value2 = U("66FF,6362")
    importLog = vbNullString
    issueLog = vbNullString
    ApplyConfiguredLinkMappings ThisWorkbook, importLog, issueLog, _
        replacedCount, skippedCount, attemptedCount
    If replacedCount <> 0 Or attemptedCount <> 0 Or skippedCount <> 1 Then
        FailProbe "same-source replace row not skipped"
    End If
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then
        FailProbe "same-source replace action not normalized"
    End If
    If CStr(ws.Cells(5, "J").Value2) <> U("94FE,63A5,672A,6539,53D8,FF0C,5DF2,8DF3,8FC7") Then
        FailProbe "skipped status on replace row"
    End If
    If CStr(ws.Cells(5, "D").Value2) <> LinkSourceFileName(oldSource) Then
        FailProbe "front label changed on same-source replace"
    End If

    ws.Cells(5, "C").Value2 = oldSource
    ws.Cells(5, "E").Value2 = U("66FF,6362")
    ws.Cells(5, "F").Value2 = newSource
    importLog = vbNullString
    issueLog = vbNullString
    ApplyConfiguredLinkMappings ThisWorkbook, importLog, issueLog, _
        replacedCount, skippedCount, attemptedCount
    If replacedCount <> 0 Or attemptedCount <> 0 Or skippedCount <> 1 Then
        FailProbe "already-replaced unrebased row not skipped"
    End If
    If StrComp(CStr(ws.Cells(5, "C").Value2), newSource, vbTextCompare) <> 0 Then
        FailProbe "unrebased row current source not synced"
    End If
    If CStr(ws.Cells(5, "D").Value2) <> LinkSourceFileName(oldSource) Then
        FailProbe "front label changed on unrebased sync"
    End If

    If Not TryChangeWorkbookLink( _
        ThisWorkbook, newSource, newSource, xlLinkTypeExcelLinks, changeDetail) Then
        FailProbe "unchanged TryChangeWorkbookLink failed"
    End If
    If changeDetail <> U("94FE,63A5,672A,6539,53D8,FF0C,5DF2,8DF3,8FC7") Then
        FailProbe "unchanged TryChangeWorkbookLink detail"
    End If

    ' file:/// URL and local path must match consistently across link lookup helpers.
    fileUrlNewSource = "file:///" & Replace(Replace(newSource, "\", "/"), " ", "%20")
    If Not IsCompletedLinkMappingSource(newSource, fileUrlNewSource) Then
        FailProbe "file URL IsCompletedLinkMappingSource mismatch"
    End If
    If StrComp(ExactCurrentLinkSource(ThisWorkbook, fileUrlNewSource, xlLinkTypeExcelLinks), _
               newSource, vbTextCompare) <> 0 Then
        FailProbe "file URL ExactCurrentLinkSource mismatch"
    End If
    If StrComp(ResolveCurrentLinkSource(ThisWorkbook, fileUrlNewSource, xlLinkTypeExcelLinks), _
               newSource, vbTextCompare) <> 0 Then
        FailProbe "file URL ResolveCurrentLinkSource mismatch"
    End If

    If HasPendingOrInvalidLinkMappings(ThisWorkbook) Then
        FailProbe "completed keep-only sheet should not require pre-replacement save"
    End If

    importLog = vbNullString
    If Not ReplaceLinkByAnchor(ThisWorkbook, "ReportFixture", "A1", newSource, importLog) Then
        FailProbe "unchanged ReplaceLinkByAnchor returned False"
    End If
    If InStr(1, importLog, U("5DF2,8DF3,8FC7,FF08,94FE,63A5,672A,6539,53D8,FF09,FF1A"), _
             vbBinaryCompare) = 0 Then
        FailProbe "unchanged ReplaceLinkByAnchor skip log missing"
    End If

    customFrontLabel = "CustomFrontLinkLabel"
    ws.Cells(5, "D").Value2 = customFrontLabel
    RebaseLinkMappingRowToCurrentSource ws, 5, newSource
    If CStr(ws.Cells(5, "D").Value2) <> customFrontLabel Then
        FailProbe "custom front label changed on rebase"
    End If

    ws.Cells(5, "E").Value2 = U("66FF,6362")
    If Not HasPendingOrInvalidLinkMappings(ThisWorkbook) Then
        FailProbe "pending replace row must require pre-replacement save"
    End If
    SaveExternalLinkMappings
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then FailProbe "manual action"
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "manual source"
    If CStr(ws.Cells(5, "J").Value2) <> U("4FDD,7559,65E7,6E90") Then
        FailProbe "manual keep status"
    End If
    If Not ThisWorkbook.Saved Then FailProbe "manual workbook save"

    ws.Cells(5, "E").Value2 = U("66FF,6362")
    PrepareExternalLinkMappingsForAutomaticSave ThisWorkbook
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then FailProbe "automatic action"
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "automatic source"
    If CStr(ws.Cells(5, "J").Value2) <> U("4FDD,7559,65E7,6E90") Then
        FailProbe "automatic keep status"
    End If

    ws.Cells(5, "E").Value2 = U("66FF,6362")
    RefreshAllExternalLinks
    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    If CStr(ws.Cells(5, "D").Value2) <> customFrontLabel Then
        FailProbe "custom front label changed on rescan"
    End If
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then FailProbe "rescan action"
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "rescan source"
    If Not ValidateAllLinkMappings(ThisWorkbook, validationLog) Then
        FailProbe "rescan validation"
    End If

    VerifyMixedExternalReferences oldSource, newSource
    RunLinkSourceDisplayProbe = "PASS"
    Exit Function
Failed:
    errorText = Err.Description
    RunLinkSourceDisplayProbe = "FAIL: " & errorText
End Function

Private Sub FailProbe(ByVal message As String)
    Err.Raise vbObjectError + 2900, "RunLinkSourceDisplayProbe", message
End Sub

Private Sub VerifyMixedExternalReferences( _
    ByVal closedSource As String, ByVal openSource As String)
    Dim sourceBook As Workbook
    Dim formulaText As String
    Dim validationLog As String
    Dim mapSheet As Worksheet
    Dim failureNumber As Long
    Dim failureText As String
    Dim rowIndex As Long

    On Error GoTo Failed
    Set sourceBook = modOfficeSafety.OpenWorkbookSafely(openSource)
    formulaText = "='" & Replace(GetFolderPath(closedSource) & "\[" & _
        GetFileName(closedSource) & "]Sheet1", "'", "''") & "'!$A$1+" & _
        "[" & sourceBook.Name & "]Sheet1!$A$1"
    ThisWorkbook.Worksheets("ReportFixture").Range("A2").Formula = formulaText
    RefreshAllExternalLinks
    Set mapSheet = ThisWorkbook.Worksheets(LinkMapSheetName())
    If mapSheet.Cells(mapSheet.Rows.Count, "C").End(xlUp).Row <> FirstLinkMapRow() + 1 Then
        For rowIndex = FirstLinkMapRow() To mapSheet.Cells(mapSheet.Rows.Count, "C").End(xlUp).Row
            validationLog = validationLog & " [" & CStr(mapSheet.Cells(rowIndex, "C").Value2) & "]"
        Next rowIndex
        FailProbe "mixed reference sources:" & validationLog & "; formula=" & _
            CStr(ThisWorkbook.Worksheets("ReportFixture").Range("A2").Formula)
    End If
    If Not LinkInventoryMatchesWorkbook(ThisWorkbook, validationLog) Then
        FailProbe "mixed reference inventory: " & validationLog
    End If
    sourceBook.Close SaveChanges:=False
    Exit Sub
Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not sourceBook Is Nothing Then sourceBook.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise failureNumber, "VerifyMixedExternalReferences", failureText
End Sub
'@
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString($probe)
    $result = [string]$excel.Run(
        "'$($book.Name)'!modEmissionReportCore.RunLinkSourceDisplayProbe", $oldPath, $newPath)
    Write-Output $result
    if ($result -ne 'PASS') { throw $result }

    if (-not (Test-Path $dialogLog) -or
        (Get-Content $dialogLog -Raw) -notmatch '已保存外部链接设置数') {
        throw 'Manual save dialog was not observed'
    }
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
