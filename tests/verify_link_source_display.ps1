$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$tempDir = Join-Path $env:TEMP ("link-source-probe-" + [guid]::NewGuid().ToString('N'))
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
    $book.Worksheets.Item(1).Range('A1').Formula = "='$tempDir\[old.xlsx]Sheet1'!" + '$A$1'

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
    WriteCustomLinkCheckSheet ThisWorkbook, vbNullString, vbNullString
    If Len(CStr(ThisWorkbook.Worksheets(CHECK_SHEET).Cells(6, "D").Value2)) > 0 Then
        FailProbe "completed keep filename"
    End If
    If Len(CStr(ThisWorkbook.Worksheets(CHECK_SHEET).Cells(6, "F").Value2)) > 0 Then
        FailProbe "completed keep path"
    End If

    ws.Cells(5, "E").Value2 = U("66FF,6362")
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
    If CStr(ws.Cells(5, "E").Value2) <> U("4FDD,7559") Then FailProbe "rescan action"
    If CStr(ws.Cells(5, "F").Value2) <> newSource Then FailProbe "rescan source"
    If Not ValidateAllLinkMappings(ThisWorkbook, validationLog) Then
        FailProbe "rescan validation"
    End If

    RunLinkSourceDisplayProbe = "PASS"
    Exit Function
Failed:
    errorText = Err.Description
    RunLinkSourceDisplayProbe = "FAIL: " & errorText
End Function

Private Sub FailProbe(ByVal message As String)
    Err.Raise vbObjectError + 2900, "RunLinkSourceDisplayProbe", message
End Sub
'@
    $core = $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule
    $core.AddFromString($probe)
    $result = [string]$excel.Run(
        "'$($book.Name)'!modEmissionReportCore.RunLinkSourceDisplayProbe", $oldPath, $newPath)
    Write-Output $result
    if ($result -ne 'PASS') { throw $result }

    $menuProbe = @'
Public Function RunImagePanelOrderProbe() As String
    Dim unrelated As Worksheet
    Dim panel As Worksheet
    Dim linkMap As Worksheet

    On Error GoTo Failed
    Set unrelated = ThisWorkbook.Worksheets.Add
    unrelated.Name = "结果识别"
    Set panel = modArkImageResults.ImageResultPanel(ThisWorkbook)
    If panel.Name <> "结果识别_1" Then Err.Raise 2891, , "panel collision"
    ArrangeWorkflowSheetOrder
    Set linkMap = ThisWorkbook.Worksheets("链接替换设置")
    If panel.Index <> linkMap.Index + 1 Then Err.Raise 2892, , "panel order"
    RunImagePanelOrderProbe = "PASS"
    Exit Function
Failed:
    RunImagePanelOrderProbe = "FAIL: " & Err.Description
End Function
'@
    $menu = $book.VBProject.VBComponents.Item('modEmissionReportMenu').CodeModule
    $menu.AddFromString($menuProbe)
    $panelResult = [string]$excel.Run(
        "'$($book.Name)'!modEmissionReportMenu.RunImagePanelOrderProbe")
    Write-Output $panelResult
    if ($panelResult -ne 'PASS') { throw $panelResult }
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
