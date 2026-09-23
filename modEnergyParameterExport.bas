Attribute VB_Name = "modEnergyParameterExport"
Option Explicit

' V96 package: energy-parameter behavior unchanged; core link replacement was hardened.

' V95 package: retains the existing energy-parameter behavior; workflow navigation is handled by the menu module.
Option Private Module

' Energy parameter Word export module (format-protected).
' Reads values from worksheet Parameter (Chinese name), fills the provided Word template,
' saves a new DOCX next to the current XLSM, and opens it for manual review.
' All Chinese UI strings are generated at runtime so the BAS file remains ASCII-safe.

Private Const OLD_SETTINGS_SHEET As String = "AutomationSettings"
Private Const OLD_ENERGY_SETTINGS_SHEET As String = "EnergyParameterSettings"
Private Const BUTTON_NAME As String = "btnEnergyParameterExport"
Private Const WORD_DOCX_FORMAT As Long = 16
Private Const WD_AUTOFIT_FIXED As Long = 0
Private Const WD_ADJUST_NONE As Long = 0
Private Const WD_NO_PROTECTION As Long = -1
Private Const WD_FIELD_FORM_TEXT_INPUT As Long = 70

Private Function U(ByVal hexUnits As String) As String
    Static cache As Object
    Dim parts As Variant
    Dim i As Long
    Dim resultText As String
    If Len(hexUnits) = 0 Then Exit Function
    If cache Is Nothing Then Set cache = CreateObject("Scripting.Dictionary")

    ' PERF: reading a missing key returns Empty and costs one COM call instead
    ' of the Exists + item pair. A decoded name is never a zero length string.
    resultText = cache(hexUnits)
    If Len(resultText) > 0 Then
        U = resultText
        Exit Function
    End If

    parts = Split(hexUnits, ",")
    For i = LBound(parts) To UBound(parts)
        resultText = resultText & ChrW$(CLng("&H" & CStr(parts(i))))
    Next i
    cache(hexUnits) = resultText
    U = resultText
End Function

' PERF: decoded once per session and then returned from a Static local.
' Return values are unchanged.
Private Function SETTINGS_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("81EA,52A8,5316,8BBE,7F6E")
    SETTINGS_SHEET = cachedName
End Function

Private Function ENERGY_SETTINGS_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("80FD,8017,53C2,6570,8BBE,7F6E")
    ENERGY_SETTINGS_SHEET = cachedName
End Function

Private Sub EnsureChineseEnergySheetNames()
    On Error Resume Next
    modEmissionReportCore.EnsureChineseHelperSheetNames

    If WorksheetExists(ThisWorkbook, OLD_SETTINGS_SHEET) And _
       Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        ThisWorkbook.Worksheets(OLD_SETTINGS_SHEET).Name = SETTINGS_SHEET
    End If

    If WorksheetExists(ThisWorkbook, OLD_ENERGY_SETTINGS_SHEET) And _
       Not WorksheetExists(ThisWorkbook, ENERGY_SETTINGS_SHEET) Then
        ThisWorkbook.Worksheets(OLD_ENERGY_SETTINGS_SHEET).Name = ENERGY_SETTINGS_SHEET
    End If
    On Error GoTo 0
End Sub

Public Sub EnsureEnergyParameterButton()

    Dim ws As Worksheet
    Dim targetRange As Range
    Dim btn As Object

    EnsureChineseEnergySheetNames

    If Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)

    On Error Resume Next
    ws.Buttons(BUTTON_NAME).Delete
    On Error GoTo 0

    Set targetRange = ws.Range("H8")
    ' Same fixed size as the other main panel buttons (168 x 34) so the
    ' three buttons on the settings sheet match.
    Set btn = ws.Buttons.Add(targetRange.Left + 2, targetRange.Top + 2, 168, 34)
    With btn
        .Name = BUTTON_NAME
        .Caption = U("751F,6210,80FD,8017,53C2,6570,8868")
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!modEnergyParameterExport.GenerateEnergyParameterDocument"
        .PrintObject = False
        .Placement = xlFreeFloating
    End With
    modEmissionReportCore.ApplySettingsActionButtonTextStyle btn
    ws.Columns("H:J").ColumnWidth = 12
End Sub

Public Sub GenerateEnergyParameterDocument()

    Dim ws As Worksheet
    Dim templatePath As String
    Dim outputPath As String
    Dim wordApp As Object
    Dim wordDoc As Object
    Dim tbl As Object
    Dim labelCell As Object
    Dim valueCell2 As Object
    Dim valueCell3 As Object
    Dim rowIndex As Long
    Dim rowCount As Long
    Dim labelText As String
    Dim rawLabelText As String
    Dim valueText As String
    Dim valueIsMissing As Boolean
    Dim issueText As String
    Dim mapped As Boolean
    Dim tableTouched As Boolean
    Dim filledCount As Long
    Dim missingCount As Long
    Dim missingList As String
    Dim structureErrorCount As Long
    Dim structureErrorList As String
    Dim createdWord As Boolean
    Dim oldScreenUpdating As Boolean
    Dim messageText As String
    Dim originalColumnWidths As Variant
    Dim parameterLabel As String
    Dim remarkLabel As String
    Dim oldWordDisplayAlerts As Variant
    Dim oldWordScreenUpdating As Variant
    Dim wordStateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String
    Dim maintenanceWarning As String
    Dim originalWordProtectionType As Long
    Dim wordProtectionPassword As String
    Dim wordProtectionRemoved As Boolean
    Dim excelState As Object

    EnsureChineseEnergySheetNames

    oldScreenUpdating = Application.ScreenUpdating
    Set excelState = modOfficeSafety.CaptureExcelState()
    On Error GoTo ErrorHandler

    If ThisWorkbook.Path = vbNullString Then
        MsgBox U("8BF7,5148,4FDD,5B58,5F53,524D,0058,004C,0053,004D,6587,4EF6,3002"), vbExclamation
        Exit Sub
    End If

    If Not WorksheetExists(ThisWorkbook, U("53C2,6570")) Then
        MsgBox U("5F53,524D,5DE5,4F5C,7C3F,4E2D,6CA1,6709,627E,5230,201C,53C2,6570,201D,5DE5,4F5C,8868,3002"), vbCritical
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets(U("53C2,6570"))

    templatePath = ResolveTemplatePath()
    If templatePath = vbNullString Then Exit Sub

    outputPath = BuildOutputPath(ws)

    Application.ScreenUpdating = False
    Application.StatusBar = U("6B63,5728,751F,6210,80FD,8017,53C2,6570,8868,2026,2026")

    On Error Resume Next
    Set wordApp = GetObject(, "Word.Application")
    Err.Clear
    On Error GoTo ErrorHandler

    If wordApp Is Nothing Then
        Set wordApp = CreateObject("Word.Application")
        createdWord = True
    End If

    On Error Resume Next
    oldWordDisplayAlerts = wordApp.DisplayAlerts
    oldWordScreenUpdating = wordApp.ScreenUpdating
    wordStateCaptured = (Err.Number = 0)
    Err.Clear
    On Error GoTo ErrorHandler

    wordApp.DisplayAlerts = 0

    On Error Resume Next
    wordApp.ScreenUpdating = False
    Err.Clear
    On Error GoTo ErrorHandler

    Set wordDoc = modOfficeSafety.OpenWordDocumentSafely(wordApp, templatePath)

    PrepareWordDocumentForEditing _
        wordDoc, _
        originalWordProtectionType, _
        wordProtectionPassword, _
        wordProtectionRemoved

    parameterLabel = U("53C2,6570")
    remarkLabel = U("5907,6CE8")

    For Each tbl In wordDoc.Tables
        tableTouched = False
        originalColumnWidths = Empty
        rowCount = SafeWordTableRowCount(tbl)

        For rowIndex = 1 To rowCount
            Set labelCell = Nothing
            Set valueCell2 = Nothing
            Set valueCell3 = Nothing

            If TryGetWordTableCell(tbl, rowIndex, 1, labelCell) Then
                rawLabelText = CleanWordLabelText(labelCell)
                labelText = NormalizeLabel(rawLabelText)

                If labelText <> vbNullString And labelText <> parameterLabel And _
                   InStr(1, labelText, remarkLabel, vbTextCompare) = 0 Then

                    mapped = False
                    valueIsMissing = False
                    valueText = ResolveEnergyParameterForExport( _
                        labelText, ws, mapped, issueText)

                    ' Unrecognised rows and unrelated Word tables are left intact.
                    If mapped Then
                        ' A mapped label is processed only when its primary
                        ' value cell exists. This safely skips merged/layout rows.
                        If TryGetWordTableCell(tbl, rowIndex, 2, valueCell2) Then
                            If Not tableTouched Then
                                originalColumnWidths = CaptureTableColumnWidths(tbl)
                                LockWordTableLayout tbl
                                tableTouched = True
                            End If

                            valueIsMissing = HasMissingComponent(valueText)
                            If valueIsMissing Then
                                valueText = DashValue()
                                missingCount = missingCount + 1
                                If missingCount <= 10 Then
                                    If missingList <> vbNullString Then missingList = missingList & vbCrLf
                                    missingList = missingList & rawLabelText
                                    If issueText <> vbNullString Then
                                        missingList = missingList & U("FF08") & _
                                            issueText & U("FF09")
                                    End If
                                End If
                            Else
                                filledCount = filledCount + 1
                            End If

                            SetWordCellText valueCell2, valueText, valueIsMissing

                            ' Some templates intentionally have only two columns.
                            If TryGetWordTableCell(tbl, rowIndex, 3, valueCell3) Then
                                If ShouldWriteThirdValueCell(valueCell3) Then
                                    SetWordCellText valueCell3, valueText, valueIsMissing
                                End If
                            End If
                        Else
                            structureErrorCount = structureErrorCount + 1
                            If structureErrorCount <= 10 Then
                                If structureErrorList <> vbNullString Then
                                    structureErrorList = structureErrorList & vbCrLf
                                End If
                                structureErrorList = structureErrorList & rawLabelText
                            End If
                        End If
                    End If
                End If
            End If
        Next rowIndex

        If tableTouched Then
            RestoreTableColumnWidths tbl, originalColumnWidths
        End If
    Next tbl

    If filledCount + missingCount = 0 Then
        Err.Raise vbObjectError + 2101, , U("0057,006F,0072,0064,6A21,677F,4E2D,672A,627E,5230,53EF,5339,914D,7684,80FD,8017,53C2,6570,884C,3002")
    End If

    ' Missing parameters are written as a red dash and reported after saving.
    ' Only an actual template structure error still prevents document generation.
    If structureErrorCount > 0 Then
        Err.Raise vbObjectError + 2102, , _
            U("80FD,8017,53C2,6570,8868,6A21,677F,7ED3,6784,9519,8BEF,FF0C,672A,751F,6210,6587,4EF6,3002") & _
            vbCrLf & U("7ED3,6784,9519,8BEF,6570,FF1A") & CStr(structureErrorCount) & _
            IIf(structureErrorList = vbNullString, vbNullString, vbCrLf & structureErrorList)
    End If

    UpdateWordDocumentBeforeSave wordDoc
    Call HideEnergyParameterFieldCodes(wordDoc)
    RestoreWordDocumentProtection _
        wordDoc, _
        originalWordProtectionType, _
        wordProtectionPassword, _
        wordProtectionRemoved
    SaveWordDocumentCompatible wordDoc, outputPath

    If Not FileExists(outputPath) Then
        Err.Raise vbObjectError + 2103, , _
            U("0057,006F,0072,0064,6587,4EF6,4FDD,5B58,540E,9A8C,8BC1,5931,8D25,FF1A") & outputPath
    End If

    If FileLen(outputPath) <= 0 Then
        Err.Raise vbObjectError + 2104, , _
            U("0057,006F,0072,0064,6587,4EF6,4FDD,5B58,540E,9A8C,8BC1,5931,8D25,FF1A") & outputPath
    End If

    If wordStateCaptured Then
        On Error Resume Next
        wordApp.DisplayAlerts = oldWordDisplayAlerts
        wordApp.ScreenUpdating = oldWordScreenUpdating
        Err.Clear
        On Error GoTo ErrorHandler
    Else
        wordApp.DisplayAlerts = -1
        On Error Resume Next
        wordApp.ScreenUpdating = True
        Err.Clear
        On Error GoTo ErrorHandler
    End If

    wordApp.Visible = True
    wordDoc.Activate

    On Error Resume Next
    SaveTemplatePath templatePath
    If Err.Number <> 0 Then
        maintenanceWarning = U("6A21,677F,8DEF,5F84,4FDD,5B58,5931,8D25,FF1A") & Err.Description
    End If
    Err.Clear
    EnsureEnergyParameterButton
    If Err.Number <> 0 Then
        If maintenanceWarning <> vbNullString Then maintenanceWarning = maintenanceWarning & vbCrLf
        maintenanceWarning = maintenanceWarning & _
            U("529F,80FD,6309,94AE,7EF4,62A4,5931,8D25,FF1A") & Err.Description
    End If
    Err.Clear
    On Error GoTo ErrorHandler

    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    modOfficeSafety.RestoreExcelState excelState

    messageText = U("80FD,8017,53C2,6570,8868,5DF2,751F,6210,3002") & vbCrLf & vbCrLf & _
                  U("5DF2,5BFC,5165,FF1A") & filledCount & U("0020,9879") & vbCrLf & _
                  U("7F3A,9879,5DF2,7528,7EA2,8272,201C,2014,2014,201D,6807,8BB0,FF1A") & missingCount & U("0020,9879") & vbCrLf & _
                  U("4FDD,5B58,4F4D,7F6E,FF1A") & outputPath

    If missingList <> vbNullString Then
        messageText = messageText & vbCrLf & vbCrLf & _
            U("5DF2,6807,7EA2,3001,9700,8981,540E,7EED,4EBA,5DE5,8865,5145,7684,524D,0031,0030,9879,FF1A") & _
            vbCrLf & missingList
    End If

    If maintenanceWarning <> vbNullString Then
        messageText = messageText & vbCrLf & vbCrLf & _
            U("9644,52A0,8B66,544A,FF1A") & vbCrLf & maintenanceWarning
    End If

    MsgBox messageText, vbInformation, U("80FD,8017,53C2,6570,5BFC,51FA")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    On Error Resume Next
    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    If Not excelState Is Nothing Then modOfficeSafety.RestoreExcelState excelState

    If Not wordApp Is Nothing Then
        If wordStateCaptured Then
            wordApp.DisplayAlerts = oldWordDisplayAlerts
            wordApp.ScreenUpdating = oldWordScreenUpdating
        Else
            wordApp.DisplayAlerts = -1
            wordApp.ScreenUpdating = True
        End If
    End If

    If Not wordDoc Is Nothing Then wordDoc.Close False
    If createdWord And Not wordApp Is Nothing Then wordApp.Quit
    On Error GoTo 0

    MsgBox U("751F,6210,80FD,8017,53C2,6570,8868,5931,8D25,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText, vbCritical
End Sub

Private Sub PrepareWordDocumentForEditing( _
    ByVal wordDoc As Object, _
    ByRef originalProtectionType As Long, _
    ByRef protectionPassword As String, _
    ByRef protectionRemoved As Boolean)

    Dim firstFailureNumber As Long
    Dim firstFailureDescription As String

    originalProtectionType = WD_NO_PROTECTION
    protectionPassword = vbNullString
    protectionRemoved = False

    On Error Resume Next
    originalProtectionType = CLng(wordDoc.ProtectionType)
    If Err.Number <> 0 Then
        Err.Clear
        originalProtectionType = WD_NO_PROTECTION
    End If
    On Error GoTo 0

    If originalProtectionType = WD_NO_PROTECTION Then Exit Sub

    On Error Resume Next
    Err.Clear
    wordDoc.Unprotect vbNullString

    If Err.Number = 0 Then
        protectionRemoved = True
        On Error GoTo 0
        Exit Sub
    End If

    firstFailureNumber = Err.Number
    firstFailureDescription = Err.Description
    Err.Clear
    On Error GoTo 0

    protectionPassword = InputBox( _
        U("0057,006F,0072,0064,6A21,677F,5DF2,542F,7528,4FDD,62A4,FF0C,8BF7,8F93,5165,6A21,677F,4FDD,62A4,5BC6,7801,3002") & vbCrLf & _
        U("5BC6,7801,4EC5,7528,4E8E,672C,6B21,751F,6210,FF0C,4E0D,4F1A,4FDD,5B58,5230,0058,004C,0053,004D,4E2D,3002"), _
        U("0057,006F,0072,0064,6A21,677F,4FDD,62A4"))

    If protectionPassword = vbNullString Then
        Err.Raise vbObjectError + 2201, , _
            U("0057,006F,0072,0064,6A21,677F,53D7,4FDD,62A4,FF0C,4E14,672A,8F93,5165,4FDD,62A4,5BC6,7801,3002") & _
            vbCrLf & CStr(firstFailureNumber) & " - " & firstFailureDescription
    End If

    On Error GoTo PasswordFailed
    wordDoc.Unprotect protectionPassword
    protectionRemoved = True
    Exit Sub

PasswordFailed:
    Err.Raise vbObjectError + 2202, , _
        U("0057,006F,0072,0064,6A21,677F,89E3,9664,4FDD,62A4,5931,8D25,FF0C,8BF7,68C0,67E5,5BC6,7801,662F,5426,6B63,786E,3002") & _
        vbCrLf & CStr(Err.Number) & " - " & Err.Description
End Sub

Private Sub RestoreWordDocumentProtection( _
    ByVal wordDoc As Object, _
    ByVal originalProtectionType As Long, _
    ByVal protectionPassword As String, _
    ByVal protectionRemoved As Boolean)

    If Not protectionRemoved Then Exit Sub
    If originalProtectionType = WD_NO_PROTECTION Then Exit Sub

    On Error GoTo ProtectFailed
    wordDoc.Protect originalProtectionType, True, protectionPassword
    Exit Sub

ProtectFailed:
    Err.Raise vbObjectError + 2203, , _
        U("0057,006F,0072,0064,8F93,51FA,6587,4EF6,6062,590D,6A21,677F,4FDD,62A4,5931,8D25,FF1A") & _
        CStr(Err.Number) & " - " & Err.Description
End Sub

Private Sub UpdateWordDocumentBeforeSave(ByVal wordDoc As Object)

    Dim sectionItem As Object
    Dim headerItem As Object
    Dim footerItem As Object

    wordDoc.Fields.Update

    For Each sectionItem In wordDoc.Sections
        For Each headerItem In sectionItem.Headers
            headerItem.Range.Fields.Update
        Next headerItem

        For Each footerItem In sectionItem.Footers
            footerItem.Range.Fields.Update
        Next footerItem
    Next sectionItem

    wordDoc.Repaginate
End Sub

Private Function ShouldWriteThirdValueCell(ByVal wordCell As Object) As Boolean

    ShouldWriteThirdValueCell = IsBlankLike( _
        CleanWordCellText(CStr(wordCell.Range.Text)))
End Function


Private Function SafeWordTableRowCount(ByVal wordTable As Object) As Long

    Dim wordCell As Object

    On Error Resume Next
    SafeWordTableRowCount = CLng(wordTable.Rows.Count)
    If Err.Number <> 0 Then
        Err.Clear
        For Each wordCell In wordTable.Range.Cells
            If CLng(wordCell.RowIndex) > SafeWordTableRowCount Then
                SafeWordTableRowCount = CLng(wordCell.RowIndex)
            End If
        Next wordCell
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function TryGetWordTableCell( _
    ByVal wordTable As Object, _
    ByVal rowIndex As Long, _
    ByVal columnIndex As Long, _
    ByRef wordCell As Object) As Boolean

    Set wordCell = Nothing

    On Error Resume Next
    Err.Clear
    Set wordCell = wordTable.Cell(rowIndex, columnIndex)
    TryGetWordTableCell = (Err.Number = 0 And Not wordCell Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function

Private Sub SaveWordDocumentCompatible( _
    ByVal wordDoc As Object, _
    ByVal outputPath As String)

    Dim firstFailureNumber As Long
    Dim firstFailureText As String

    On Error Resume Next
    Err.Clear
    wordDoc.SaveAs2 outputPath, WORD_DOCX_FORMAT

    If Err.Number = 0 Then
        On Error GoTo 0
        Exit Sub
    End If

    firstFailureNumber = Err.Number
    firstFailureText = Err.Description
    Err.Clear

    ' Word 2007 and some compatibility installations do not expose SaveAs2.
    wordDoc.SaveAs outputPath, WORD_DOCX_FORMAT

    If Err.Number <> 0 Then
        firstFailureText = firstFailureText & " / " & Err.Description
        If firstFailureNumber = 0 Then firstFailureNumber = Err.Number
        Err.Clear
        On Error GoTo 0
        Err.Raise firstFailureNumber, , firstFailureText
    End If

    Err.Clear
    On Error GoTo 0
End Sub

Private Function ResolveTemplatePath() As String
    Dim candidate As String
    Dim savedPath As String
    Dim fd As Object

    candidate = CombinePath(ThisWorkbook.Path, U("80FD,8017,53C2,6570,6A21,677F,002E,0064,006F,0063,0078"))
    If FileExists(candidate) Then
        ResolveTemplatePath = candidate
        Exit Function
    End If

    savedPath = ReadTemplatePath()
    If FileExists(savedPath) And IsSupportedWordTemplate(savedPath) Then
        ResolveTemplatePath = savedPath
        Exit Function
    End If

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = U("8BF7,9009,62E9,80FD,8017,53C2,6570,0057,006F,0072,0064,6A21,677F")
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add U("0057,006F,0072,0064,6587,6863,548C,6A21,677F"), "*.docx;*.docm;*.dotx;*.dotm"
        If .Show <> -1 Then Exit Function
        ResolveTemplatePath = .SelectedItems(1)
    End With
End Function

Private Function IsSupportedWordTemplate(ByVal filePath As String) As Boolean

    Dim extensionText As String
    Dim separatorPosition As Long

    separatorPosition = InStrRev(filePath, ".")
    If separatorPosition <= 0 Then Exit Function

    extensionText = LCase$(Mid$(filePath, separatorPosition))
    IsSupportedWordTemplate = _
        (extensionText = ".docx" Or extensionText = ".docm" Or _
         extensionText = ".dotx" Or extensionText = ".dotm")
End Function

Private Function BuildOutputPath(ByVal ws As Worksheet) As String
    Dim baseName As String
    Dim candidate As String
    Dim indexValue As Long

    baseName = CleanFileName(OutputNameCellText(ws, "V8"))
    If IsBlankLike(baseName) Then baseName = CleanFileName(OutputNameCellText(ws, "H6"))
    If IsBlankLike(baseName) Then baseName = U("80FD,8017,53C2,6570") & "_" & Format$(Now, "yyyymmdd_hhnnss")

    candidate = CombinePath(ThisWorkbook.Path, baseName & "_" & U("80FD,8017,53C2,6570,8868") & ".docx")
    If Not FileExists(candidate) Then
        BuildOutputPath = candidate
        Exit Function
    End If

    indexValue = 1
    Do
        candidate = CombinePath(ThisWorkbook.Path, baseName & "_" & U("80FD,8017,53C2,6570,8868") & _
                                "_" & CStr(indexValue) & ".docx")
        indexValue = indexValue + 1
    Loop While FileExists(candidate)
    BuildOutputPath = candidate
End Function

' An error-valued naming cell counts as blank so the fallback name is used.
Private Function OutputNameCellText(ByVal ws As Worksheet, ByVal addressText As String) As String
    Dim v As Variant
    v = ws.Range(addressText).Value2
    If Not IsError(v) Then OutputNameCellText = CStr(v)
End Function

' Missing, error-valued or unrecognised parameters are only flagged as missing
' (red dash plus reason) and never stop generation. Only template structure
' errors still block the caller.
Public Function ResolveEnergyParameterForExport( _
    ByVal key As String, _
    ByVal ws As Worksheet, _
    ByRef mapped As Boolean, _
    ByRef issueText As String) As String

    issueText = vbNullString
    On Error GoTo ResolveFailed
    ResolveEnergyParameterForExport = ResolveEnergyParameter(key, ws, mapped)
    Exit Function

ResolveFailed:
    ' Case Else never reads the sheet, so a failure implies a mapped label.
    mapped = True
    issueText = Err.Description
    ResolveEnergyParameterForExport = DashValue()
End Function

Private Function ResolveEnergyParameter(ByVal key As String, ByVal ws As Worksheet, ByRef mapped As Boolean) As String
    mapped = False
    Select Case key
        Case U("8F66,8F86,7C7B,578B")
            ResolveEnergyParameter = CellValue(ws, "H14")
            mapped = True
        Case U("6837,8F66,0056,0049,004E,53F7")
            ResolveEnergyParameter = CellValue(ws, "O18")
            mapped = True
        Case U("6574,8F66,6574,5907,8D28,91CF,0028,006B,0067,0029")
            ResolveEnergyParameter = CellValue(ws, "H21")
            mapped = True
        Case U("6700,5927,603B,8D28,91CF,0028,006B,0067,0029")
            ResolveEnergyParameter = CellValue(ws, "V21")
            mapped = True
        Case U("6D4B,8BD5,8D28,91CF,0028,006B,0067,0029")
            ResolveEnergyParameter = CellValue(ws, "H22")
            mapped = True
        Case U("5E95,76D8,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H17")
            mapped = True
        Case U("5E95,76D8,751F,4EA7,5382")
            ResolveEnergyParameter = CellValue(ws, "V17")
            mapped = True
        Case U("91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029")
            ResolveEnergyParameter = CellValue(ws, "H20")
            mapped = True
        Case U("5EA7,6905,6392,6570")
            ResolveEnergyParameter = CellValue(ws, "V25")
            mapped = True
        Case U("8BBE,8BA1,4E58,5458,6570,0028,4EBA,0029")
            ResolveEnergyParameter = CellValue(ws, "V14")
            mapped = True
        Case U("8FCE,98CE,9762,79EF,0028,006D,0032,0029")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("8F6E,80CE,89C4,683C,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H23")
            mapped = True
        Case U("9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029")
            ResolveEnergyParameter = NormalizeTirePressureForExport( _
                CellValue(ws, "H24"))
            mapped = True
        Case U("53D1,52A8,673A,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H31")
            mapped = True
        Case U("53D1,52A8,673A,751F,4EA7,5382")
            ResolveEnergyParameter = CellValue(ws, "V31")
            mapped = True
        Case U("53D1,52A8,673A,7F16,53F7")
            ResolveEnergyParameter = CellValue(ws, "H35")
            mapped = True
        Case U("53D1,52A8,673A,6392,91CF,0028,004C,0029")
            ResolveEnergyParameter = CellValue(ws, "V32")
            mapped = True
        Case U("53D1,52A8,673A,70B9,706B,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, "H38")
            mapped = True
        Case U("53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,0028,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,0029")
            ResolveEnergyParameter = CellValue(ws, "H36")
            mapped = True
        Case U("8FDB,6C14,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, "V33")
            mapped = True
        Case U("71C3,6599,7C7B,578B,53CA,6807,53F7")
            ResolveEnergyParameter = CellValue(ws, "V41")
            mapped = True
        Case U("71C3,6599,4F9B,7ED9,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, "H41")
            mapped = True
        Case U("51B7,5374,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, "V40")
            mapped = True
        Case U("6C14,7F38,6570")
            ResolveEnergyParameter = CellValue(ws, "H34")
            mapped = True
        Case U("6C14,7F38,6392,5217,578B,5F0F")
            ResolveEnergyParameter = CellValue(ws, "V34")
            mapped = True
        Case U("6020,901F,8F6C,901F,0028,0072,002F,006D,0069,006E,0029")
            ResolveEnergyParameter = CellValue(ws, "V37")
            mapped = True
        Case U("9A71,52A8,578B,5F0F")
            ResolveEnergyParameter = CellValue(ws, "H25")
            mapped = True
        Case U("53D8,901F,5668,578B,5F0F")
            ResolveEnergyParameter = SplitValuePart(CellValue(ws, "H27"), 1)
            mapped = True
        Case U("53D8,901F,5668,6863,4F4D,6570")
            ResolveEnergyParameter = SplitValuePart(CellValue(ws, "H27"), 2)
            mapped = True
        Case U("4E3B,51CF,901F,6BD4")
            ResolveEnergyParameter = CellValue(ws, "V27")
            mapped = True
        Case U("5404,6863,901F,6BD4")
            ResolveEnergyParameter = CellValue(ws, "H28")
            mapped = True
        Case U("53D1,52A8,673A,0045,0043,0055,786C,4EF6,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H81")
            mapped = True
        Case U("53D1,52A8,673A,0045,0043,0055,8F6F,4F53,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H82")
            mapped = True
        Case U("55B7,6CB9,6CF5,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H71")
            mapped = True
        Case U("55B7,6CB9,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H72")
            mapped = True
        Case U("589E,538B,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H78")
            mapped = True
        Case U("4E2D,51B7,5668,578B,5F0F")
            ResolveEnergyParameter = CellValue(ws, "H80")
            mapped = True
        Case U("662F,5426,5E26,6709,6020,901F,542F,505C")
            ResolveEnergyParameter = CellValue(ws, "V80")
            mapped = True
        Case U("6C27,4F20,611F,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H86")
            mapped = True
        Case U("0045,0047,0052,0028,5E9F,6C14,518D,5FAA,73AF,0029,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H96")
            mapped = True
        Case U("004E,004F,0078,4F20,611F,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H104")
            mapped = True
        Case U("4E8C,6B21,7A7A,6C14,55B7,5C04,88C5,7F6E,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H95")
            mapped = True
        Case U("004C,0050,0047,002F,004E,0047,55B7,5C04,88C5,7F6E,89C4,683C,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H107")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H87")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,7684,4F5C,7528,578B,5F0F")
            ResolveEnergyParameter = CellValue(ws, "H88")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,88C5,8F66,6570,91CF,0028,4E2A,0029")
            ResolveEnergyParameter = CellValue(ws, "H89")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029")
            ResolveEnergyParameter = NumberBeforeMm(CellValue(ws, "H92"))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F")
            ResolveEnergyParameter = CellValue(ws, "V89")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8F7D,4F53,7684,6750,6599,548C,7ED3,6784")
            ResolveEnergyParameter = CellValue(ws, "H90")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8F7D,4F53,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "H91")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5B54,5BC6,5EA6,0028,76EE,0029")
            ResolveEnergyParameter = CellValue(ws, "V90")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6")
            ResolveEnergyParameter = SizeAndShape(CellValue(ws, "V92"), U("5706,67F1,5F62"))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029")
            ResolveEnergyParameter = ValueAfterSlash(CellValue(ws, "V92"))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8F7D,4F53,6D82,5C42,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "V91")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,548C,6BD4,4F8B")
            ResolveEnergyParameter = CellValue(ws, "V89")
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H97")
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,8F7D,4F53,751F,4EA7,5382")
            ResolveEnergyParameter = CellValue(ws, "H99")
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,8F7D,4F53,5B54,5BC6,5EA6")
            ResolveEnergyParameter = CellValue(ws, "H102")
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,7684,5C3A,5BF8,0028,006D,006D,0029,3001,5F62,72B6")
            ResolveEnergyParameter = SizeAndShape(CellValue(ws, "H101"), CellValue(ws, "V101"))
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,7684,5BB9,79EF,0028,006D,004C,0029")
            ResolveEnergyParameter = ValueAfterSlash(CellValue(ws, "H101"))
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,8F7D,4F53,6D82,5C42,751F,4EA7,5382")
            ResolveEnergyParameter = CellValue(ws, "V99")
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029")
            ResolveEnergyParameter = NumberBeforeMm(CellValue(ws, "V103"))
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,8F7D,4F53,8D35,91D1,5C5E,603B,542B,91CF,548C,6BD4,4F8B,0028,0067,0029")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,518D,751F,65B9,6CD5,63CF,8FF0")
            ResolveEnergyParameter = CellValue(ws, "H103")
            mapped = True
        Case U("6DF7,5408,52A8,529B,6C7D,8F66,5206,7C7B,0028,4E32,8054,3001,5E76,8054,3001,6DF7,8054,0029")
            ResolveEnergyParameter = CellValue(ws, "H112")
            mapped = True
        Case U("6DF7,5408,52A8,529B,7535,52A8,6C7D,8F66,662F,5426,5141,8BB8,5916,63A5,5145,7535")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("662F,5426,5177,6709,884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD")
            ResolveEnergyParameter = NormalizeYesNo(CellValue(ws, "V112"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,7C7B,578B")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("6210,7BB1,540E,7684,50A8,80FD,88C5,7F6E,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "V113")
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,603B,6210,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "H114")
            mapped = True
        Case U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,79CD,7C7B")
            ResolveEnergyParameter = CellValue(ws, "V114")
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF")
            ResolveEnergyParameter = SplitValuePart(CellValue(ws, "H115"), 1)
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7")
            ResolveEnergyParameter = SplitValuePart(CellValue(ws, "H115"), 2)
            mapped = True
        Case U("52A8,529B,84C4,7535,6C60,603B,6210,6807,79F0,5BB9,91CF,0028,0041,0068,0029")
            ResolveEnergyParameter = CellValue(ws, "V115")
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,603B,6210,6807,79F0,7535,538B,0028,0056,0029")
            ResolveEnergyParameter = CellValue(ws, "H116")
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,7EC4,5408,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, "V116")
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029")
            ResolveEnergyParameter = SplitValuePart(CellValue(ws, "H117"), 1)
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "V117")
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,7C7B,578B")
            ResolveEnergyParameter = CellValue(ws, "V119")
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H120")
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "V120")
            mapped = True
        Case U("9A71,52A8,7535,673A,5E03,7F6E,4F4D,7F6E")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("9A71,52A8,7535,673A,5B89,88C5,6570,91CF")
            ResolveEnergyParameter = CountSeparatedItems(CellValue(ws, "H120"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H123")
            mapped = True
        Case U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "V123")
            mapped = True
        Case U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,578B,53F7,0028,5305,62EC,8F6F,4EF6,548C,786C,4EF6,0029")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("9A71,52A8,7535,673A,63A7,5236,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H124")
            mapped = True
        Case U("9A71,52A8,7535,673A,63A7,5236,5668,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "V124")
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,51B7,5374,578B,5F0F")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029")
            ResolveEnergyParameter = ReadRatedMotorCombination(ws)
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,5CF0,503C,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029")
            ResolveEnergyParameter = ReadPeakMotorCombination(ws)
            mapped = True
        Case U("8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570")
            ResolveEnergyParameter = ReadRoadLoadText(ws)
            mapped = True
        Case Else
            ResolveEnergyParameter = DashValue()
    End Select
End Function

Private Function CellValue(ByVal ws As Worksheet, ByVal addressText As String) As String
    Dim v As Variant
    v = ws.Range(addressText).Value2
    If IsError(v) Then
        Err.Raise vbObjectError + 2110, , _
            U("53C2,6570,5355,5143,683C,5B58,5728,9519,8BEF,503C,FF1A") & _
            ws.Name & "!" & addressText
    Else
        CellValue = Trim$(CStr(v))
        If IsBlankLike(CellValue) Then CellValue = DashValue()
    End If
End Function

' PERF: DashValue is called for every unmapped row, so it is decoded once.
Private Function DashValue() As String
    Static cachedValue As String
    If Len(cachedValue) = 0 Then cachedValue = U("2014,2014")
    DashValue = cachedValue
End Function

Private Function IsBlankLike(ByVal valueText As String) As Boolean
    Dim t As String
    t = Trim$(valueText)
    IsBlankLike = (t = vbNullString Or t = "-" Or t = "--" Or _
                   t = U("2014,2014"))
End Function

Private Function HasMissingComponent(ByVal valueText As String) As Boolean

    HasMissingComponent = IsBlankLike(valueText) Or _
                          InStr(1, valueText, DashValue(), vbBinaryCompare) > 0
End Function

Private Function NormalizeYesNo(ByVal valueText As String) As String
    If valueText = U("6709") Then
        NormalizeYesNo = U("662F")
    ElseIf valueText = U("65E0") Then
        NormalizeYesNo = U("5426")
    Else
        NormalizeYesNo = valueText
    End If
End Function

Private Function KpaToMpa(ByVal valueText As String) As String

    Dim normalizedText As String
    Dim pressureParts As Variant
    Dim pressurePart As String
    Dim labelText As String
    Dim scalarText As String
    Dim resultText As String
    Dim separatorPosition As Long
    Dim i As Long

    normalizedText = Trim$(valueText)
    normalizedText = Replace(normalizedText, U("FF0C"), ",")
    normalizedText = Replace(normalizedText, U("FF1B"), ",")
    normalizedText = Replace(normalizedText, U("3001"), ",")
    normalizedText = Replace(normalizedText, ";", ",")
    normalizedText = Replace(normalizedText, U("FF1A"), ":")
    pressureParts = Split(normalizedText, ",")

    For i = LBound(pressureParts) To UBound(pressureParts)
        pressurePart = Trim$(CStr(pressureParts(i)))
        If pressurePart = vbNullString Then
            RaisePressureNotRecognized valueText
        End If

        separatorPosition = InStr(1, pressurePart, ":", vbBinaryCompare)
        If separatorPosition > 0 Then
            labelText = Trim$(Left$(pressurePart, separatorPosition - 1))
            scalarText = Trim$(Mid$(pressurePart, separatorPosition + 1))
            If labelText = vbNullString Or scalarText = vbNullString Then
                RaisePressureNotRecognized valueText
            End If
            pressurePart = labelText & ":" & _
                PressureScalarToMpa(scalarText, valueText)
        Else
            pressurePart = PressureScalarToMpa(pressurePart, valueText)
        End If

        If resultText <> vbNullString Then resultText = resultText & ","
        resultText = resultText & pressurePart
    Next i

    KpaToMpa = resultText
End Function

Private Function PressureScalarToMpa( _
    ByVal valueText As String, _
    ByVal originalValueText As String) As String

    Dim normalizedText As String
    Dim numericText As String
    Dim numericValue As Double
    Dim containsKpa As Boolean
    Dim containsMpa As Boolean

    normalizedText = LCase$(Trim$(valueText))
    containsKpa = (InStr(1, normalizedText, "kpa", vbTextCompare) > 0)
    containsMpa = (InStr(1, normalizedText, "mpa", vbTextCompare) > 0)
    numericText = Replace(normalizedText, "kpa", vbNullString, 1, -1, vbTextCompare)
    numericText = Replace(numericText, "mpa", vbNullString, 1, -1, vbTextCompare)
    numericText = Trim$(numericText)

    If Not IsNumeric(numericText) Then
        RaisePressureNotRecognized originalValueText
    End If

    numericValue = CDbl(numericText)

    If numericValue <= 0# Or numericValue > 5000# Then
        Err.Raise vbObjectError + 2112, , _
            U("538B,529B,503C,8D85,51FA,5408,7406,8303,56F4,FF1A") & originalValueText
    End If

    If containsKpa Then
        numericValue = numericValue / 1000#
    ElseIf containsMpa Then
        ' locale-safe
    ElseIf numericValue <= 5# Then
        ' locale-safe
    ElseIf numericValue >= 20# Then
        numericValue = numericValue / 1000#
    Else
        Err.Raise vbObjectError + 2113, , _
            U("538B,529B,503C,5355,4F4D,4E0D,660E,786E,FF0C,8BF7,5728,53C2,6570,8868,4E2D,660E,786E,0050,0061,6216,004D,0050,0061,3002")
    End If

    PressureScalarToMpa = Format$(numericValue, "0.###")
End Function

Private Sub RaisePressureNotRecognized(ByVal valueText As String)

    Err.Raise vbObjectError + 2111, , _
        U("538B,529B,503C,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5,53C2,6570,53CA,5355,4F4D,FF1A") & valueText
End Sub

Public Function NormalizeTirePressureForExport( _
    ByVal valueText As String) As String

    ' A blank pressure is simply missing; only filled values are parsed.
    If IsBlankLike(valueText) Then
        NormalizeTirePressureForExport = DashValue()
    Else
        NormalizeTirePressureForExport = KpaToMpa(valueText)
    End If
End Function

Private Function SplitValuePart(ByVal valueText As String, ByVal partIndex As Long) As String
    Dim normalized As String
    Dim parts As Variant
    normalized = Replace(valueText, U("FF0F"), "/")
    parts = Split(normalized, "/")
    If partIndex >= 1 And partIndex <= UBound(parts) + 1 Then
        SplitValuePart = Trim$(CStr(parts(partIndex - 1)))
    Else
        SplitValuePart = DashValue()
    End If
    If IsBlankLike(SplitValuePart) Then SplitValuePart = DashValue()
End Function

Private Function NumberBeforeMm(ByVal valueText As String) As String
    Static regex As Object
    Dim matches As Object
    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "([0-9]+(\.[0-9]+)?)\s*mm"
        regex.IgnoreCase = True
        regex.Global = False
    End If
    Set matches = regex.Execute(valueText)
    If matches.Count > 0 Then
        NumberBeforeMm = matches(0).SubMatches(0)
    Else
        NumberBeforeMm = valueText
    End If
End Function

Private Function ValueAfterSlash(ByVal valueText As String) As String
    Dim parts As Variant
    Dim resultText As String
    parts = Split(Replace(valueText, U("FF0F"), "/"), "/")
    If UBound(parts) >= 1 Then
        resultText = Trim$(CStr(parts(UBound(parts))))
        resultText = Replace(resultText, "mL", "", 1, -1, vbTextCompare)
        ValueAfterSlash = Trim$(resultText)
    Else
        ValueAfterSlash = DashValue()
    End If
End Function

Private Function SizeAndShape(ByVal sizeValue As String, ByVal shapeValue As String) As String
    Dim sizeText As String
    sizeText = SplitValuePart(sizeValue, 1)
    If IsBlankLike(sizeText) Then
        SizeAndShape = shapeValue
    ElseIf IsBlankLike(shapeValue) Then
        SizeAndShape = sizeText
    Else
        SizeAndShape = sizeText & U("FF1B") & shapeValue
    End If
End Function

Private Function CountSeparatedItems(ByVal valueText As String) As String

    Dim normalized As String
    Dim parts As Variant
    Dim i As Long
    Dim countValue As Long

    If IsBlankLike(valueText) Then
        CountSeparatedItems = DashValue()
        Exit Function
    End If

    normalized = Replace(valueText, U("FF1B"), "/")
    normalized = Replace(normalized, ";", "/")
    normalized = Replace(normalized, U("3001"), "/")
    normalized = Replace(normalized, ",", "/")
    normalized = Replace(normalized, U("FF0C"), "/")
    parts = Split(normalized, "/")

    For i = LBound(parts) To UBound(parts)
        If Not IsBlankLike(Trim$(CStr(parts(i)))) Then
            countValue = countValue + 1
        End If
    Next i

    If countValue = 0 Then
        CountSeparatedItems = DashValue()
    Else
        CountSeparatedItems = CStr(countValue)
    End If
End Function

Private Function CombineRatedMotor(ByVal ws As Worksheet) As String

    Dim powerSpeed As Variant
    Dim torqueParts As Variant
    Dim powerSpeedText As String
    Dim torqueText As String
    Dim motorCount As Long
    Dim i As Long
    Dim resultText As String

    powerSpeedText = RatedMotorPowerSpeedText(ws)
    torqueText = MotorTorqueText(ws)
    powerSpeed = Split(Replace(powerSpeedText, U("FF0F"), "/"), "/")
    torqueParts = Split(Replace(torqueText, U("FF0F"), "/"), "/")
    motorCount = (UBound(powerSpeed) + 1) \ 2

    For i = 0 To motorCount - 1
        If resultText <> vbNullString Then resultText = resultText & U("FF1B")
        resultText = resultText & Trim$(CStr(powerSpeed(i * 2))) & "/" & _
            Trim$(CStr(powerSpeed(i * 2 + 1))) & "/" & _
            SafePart(torqueParts, i)
    Next i

    CombineRatedMotor = resultText
End Function

Public Function ReadRatedMotorCombination(ByVal ws As Worksheet) As String

    ValidateRequiredEnergyParameters ws
    ReadRatedMotorCombination = CombineRatedMotor(ws)
End Function

Private Sub ValidateRequiredEnergyParameters(ByVal ws As Worksheet)

    Dim powerSpeed As Variant
    Dim torqueParts As Variant
    Dim powerSpeedText As String
    Dim torqueText As String

    powerSpeedText = RatedMotorPowerSpeedText(ws)
    torqueText = MotorTorqueText(ws)
    If IsBlankLike(powerSpeedText) Or IsBlankLike(torqueText) Then
        Err.Raise vbObjectError + 2105, "ValidateRequiredEnergyParameters", _
            modEmissionReportCore.DecodeUnicodeText( _
                "989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C,8F6C,77E9,4E3A,5FC5,586B,9879,3002")
    End If

    powerSpeed = Split(Replace(powerSpeedText, U("FF0F"), "/"), "/")
    torqueParts = Split(Replace(torqueText, U("FF0F"), "/"), "/")
    If (UBound(powerSpeed) + 1) Mod 2 <> 0 Or _
       UBound(torqueParts) + 1 <> (UBound(powerSpeed) + 1) \ 2 Then

        Err.Raise vbObjectError + 2106, "ValidateRequiredEnergyParameters", _
            modEmissionReportCore.DecodeUnicodeText( _
                "989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C,8F6C,77E9,5FC5,987B,6784,6210,5B8C,6574,53C2,6570,7EC4,3002")
    End If
End Sub

Private Function CombinePeakMotor(ByVal ws As Worksheet) As String

    Dim powerText As String
    Dim speedText As String
    Dim torqueText As String
    Dim powerParts As Variant
    Dim speedParts As Variant
    Dim torqueParts As Variant
    Dim itemCount As Long
    Dim i As Long
    Dim resultText As String

    powerText = ParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,529F,7387,0028,006B,0057,0029"), 15, 22)
    speedText = ParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,8F6C,901F,0028,0072,002F,006D,0069,006E,0029"), 15, 22)
    torqueText = MotorTorqueText(ws)

    If IsBlankLike(powerText) And IsBlankLike(speedText) And _
       IsBlankLike(torqueText) Then

        CombinePeakMotor = DashValue()
        Exit Function
    End If

    powerParts = Split(Replace(powerText, U("FF0F"), "/"), "/")
    speedParts = Split(Replace(speedText, U("FF0F"), "/"), "/")
    torqueParts = Split(Replace(torqueText, U("FF0F"), "/"), "/")

    itemCount = MaxLong(UBound(powerParts) + 1, _
        MaxLong(UBound(speedParts) + 1, UBound(torqueParts) + 1))

    For i = 0 To itemCount - 1
        If resultText <> vbNullString Then resultText = resultText & U("FF1B")
        resultText = resultText & SafePart(powerParts, i) & "/" & _
            SafePart(speedParts, i) & "/" & SafePart(torqueParts, i)
    Next i

    If IsBlankLike(resultText) Then resultText = DashValue()
    CombinePeakMotor = resultText
End Function

Public Function ReadPeakMotorCombination(ByVal ws As Worksheet) As String

    ReadPeakMotorCombination = CombinePeakMotor(ws)
End Function

Private Function RatedMotorPowerSpeedText(ByVal ws As Worksheet) As String

    RatedMotorPowerSpeedText = ParameterValueByLabel(ws, _
        U("7535,52A8,673A,989D,5B9A,529F,7387,002F,8F6C,901F,0028,004B,0077,002F,0028,0072,002F,006D,0069,006E,0029,0029"), _
        2, 8)
End Function

Private Function MotorTorqueText(ByVal ws As Worksheet) As String

    MotorTorqueText = ParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029"), _
        2, 8)
End Function

Private Function ParameterValueByLabel( _
    ByVal ws As Worksheet, _
    ByVal labelText As String, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long) As String

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim candidate As Variant
    Dim normalizedLabel As String

    normalizedLabel = NormalizeLabel(labelText)
    lastRow = ws.Cells(ws.Rows.Count, labelColumn).End(xlUp).Row

    For rowIndex = 1 To lastRow
        candidate = ws.Cells(rowIndex, labelColumn).Value2
        If Not IsError(candidate) Then
            If StrComp(NormalizeLabel(CStr(candidate)), _
                       normalizedLabel, vbTextCompare) = 0 Then

                ParameterValueByLabel = CellValue(ws, _
                    ws.Cells(rowIndex, valueColumn).Address(False, False))
                Exit Function
            End If
        End If
    Next rowIndex

    ParameterValueByLabel = DashValue()
End Function

Private Function RoadLoadText(ByVal ws As Worksheet) As String

    Dim roadLoadRow As Long

    roadLoadRow = FindRoadLoadRow(ws)
    RoadLoadText = "f0=" & RoadLoadCoefficientText( _
        CellValue(ws, "H" & CStr(roadLoadRow))) & " (N)," & _
        "f1=" & RoadLoadCoefficientText( _
        CellValue(ws, "O" & CStr(roadLoadRow))) & " (N/(km/h))," & _
        "f2=" & RoadLoadCoefficientText( _
        CellValue(ws, "V" & CStr(roadLoadRow))) & " (N/(km/h)^2)"
End Function

Public Function ReadRoadLoadText(ByVal ws As Worksheet) As String

    ReadRoadLoadText = RoadLoadText(ws)
End Function

Private Function FindRoadLoadRow(ByVal ws As Worksheet) As Long

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim sectionValue As Variant
    Dim regulationValue As Variant
    Dim sectionLabel As String
    Dim regulationLabel As String

    sectionLabel = NormalizeLabel(U("9053,8DEF,963B,529B"))
    regulationLabel = NormalizeLabel(U("56FD,516D"))
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row

    For rowIndex = 1 To lastRow
        sectionValue = ws.Cells(rowIndex, 1).Value2
        regulationValue = ws.Cells(rowIndex, 2).Value2
        If Not IsError(sectionValue) And Not IsError(regulationValue) Then
            If StrComp(NormalizeLabel(CStr(sectionValue)), _
                       sectionLabel, vbTextCompare) = 0 And _
               StrComp(NormalizeLabel(CStr(regulationValue)), _
                       regulationLabel, vbTextCompare) = 0 Then

                FindRoadLoadRow = rowIndex
                Exit Function
            End If
        End If
    Next rowIndex

    Err.Raise vbObjectError + 2114, "FindRoadLoadRow", _
        U("672A,627E,5230,201C,9053,8DEF,963B,529B,201D,4E2D,7684,201C,56FD,516D,201D,7CFB,6570,884C,3002")
End Function

Private Function RoadLoadCoefficientText(ByVal valueText As String) As String

    Static regex As Object
    Dim normalizedText As String
    Dim separatorPosition As Long
    Dim matches As Object

    normalizedText = Replace(Trim$(valueText), U("FF1A"), ":")
    separatorPosition = InStrRev(normalizedText, ":")
    If separatorPosition > 0 Then
        normalizedText = Trim$(Mid$(normalizedText, separatorPosition + 1))
    End If

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "[-+]?[0-9]+([.][0-9]+)?([Ee][-+]?[0-9]+)?"
        regex.IgnoreCase = True
        regex.Global = False
    End If

    Set matches = regex.Execute(normalizedText)
    If matches.Count = 0 Then
        Err.Raise vbObjectError + 2115, "RoadLoadCoefficientText", _
            U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5,53C2,6570,503C,FF1A") & _
            valueText
    End If

    RoadLoadCoefficientText = FormatNumberText(CStr(matches(0).Value))
End Function

Private Function FormatNumberText(ByVal valueText As String) As String
    If IsNumeric(valueText) Then
        FormatNumberText = Format$(CDbl(valueText), "0.######")
    Else
        FormatNumberText = valueText
    End If
End Function

Private Function SafePart(ByVal parts As Variant, ByVal indexValue As Long) As String
    On Error GoTo MissingPart
    If indexValue >= LBound(parts) And indexValue <= UBound(parts) Then
        SafePart = Trim$(CStr(parts(indexValue)))
        If SafePart <> vbNullString Then Exit Function
    End If
MissingPart:
    SafePart = DashValue()
End Function

Private Function MaxLong(ByVal firstValue As Long, ByVal secondValue As Long) As Long
    If firstValue > secondValue Then MaxLong = firstValue Else MaxLong = secondValue
End Function

Private Function NormalizeLabel(ByVal valueText As String) As String
    Dim t As String
    t = valueText
    t = Replace(t, vbCr, vbNullString)
    t = Replace(t, vbLf, vbNullString)
    t = Replace(t, vbTab, vbNullString)
    t = Replace(t, " ", vbNullString)
    t = Replace(t, U("FF08"), "(")
    t = Replace(t, U("FF09"), ")")
    t = Replace(t, U("FF0A"), vbNullString)
    t = Replace(t, "*", vbNullString)
    NormalizeLabel = Trim$(t)
End Function

Private Function CleanWordCellText(ByVal valueText As String) As String
    Dim t As String
    t = Replace(valueText, Chr$(13), vbNullString)
    t = Replace(t, Chr$(7), vbNullString)
    CleanWordCellText = Trim$(t)
End Function

Private Function CleanWordLabelText(ByVal wordCell As Object) As String

    Dim labelRange As Object

    Call HideWordLabelFieldCodes(wordCell)
    Set labelRange = wordCell.Range.Duplicate
    If labelRange.End > labelRange.Start Then labelRange.End = labelRange.End - 1
    labelRange.TextRetrievalMode.IncludeHiddenText = False
    labelRange.TextRetrievalMode.IncludeFieldCodes = False
    CleanWordLabelText = CleanWordCellText(CStr(labelRange.Text))
End Function

Private Function HideWordLabelFieldCodes(ByVal wordCell As Object) As Long

    Dim fieldItem As Object

    For Each fieldItem In wordCell.Range.Fields
        If CLng(fieldItem.Type) = WD_FIELD_FORM_TEXT_INPUT Then
            fieldItem.Result.Font.Hidden = True
            HideWordLabelFieldCodes = HideWordLabelFieldCodes + 1
        End If
    Next fieldItem
End Function

Public Function HideEnergyParameterFieldCodes( _
    ByVal wordDoc As Object) As Long

    Dim wordTable As Object
    Dim labelCell As Object
    Dim rowIndex As Long
    Dim rowCount As Long

    For Each wordTable In wordDoc.Tables
        rowCount = SafeWordTableRowCount(wordTable)
        For rowIndex = 1 To rowCount
            Set labelCell = Nothing
            If TryGetWordTableCell(wordTable, rowIndex, 1, labelCell) Then
                HideEnergyParameterFieldCodes = _
                    HideEnergyParameterFieldCodes + _
                    HideWordLabelFieldCodes(labelCell)
            End If
        Next rowIndex
    Next wordTable
End Function

Private Sub SetWordCellText(ByVal wordCell As Object, ByVal valueText As String, Optional ByVal highlightMissing As Boolean = False)
    Dim rng As Object
    Dim contentControl As Object
    Dim contentControlCount As Long
    Dim sampleRange As Object
    Dim sampleFont As Object
    Dim sampleParagraph As Object
    Dim targetFont As Object
    Dim targetParagraph As Object
    Dim fontName As Variant
    Dim fontNameFarEast As Variant
    Dim fontSize As Variant
    Dim fontBold As Variant
    Dim fontItalic As Variant
    Dim paraAlignment As Variant
    Dim spaceBefore As Variant
    Dim spaceAfter As Variant
    Dim lineSpacingRule As Variant
    Dim keepTogether As Variant
    Dim keepWithNext As Variant
    Dim oldLockContents As Boolean
    Dim oldLockControl As Boolean
    Dim lockStateCaptured As Boolean
    Dim writeFailureNumber As Long
    Dim writeFailureDescription As String

    Set rng = wordCell.Range
    rng.End = rng.End - 1

    On Error Resume Next
    contentControlCount = CLng(rng.ContentControls.Count)
    On Error GoTo 0

    If contentControlCount > 0 Then
        Set contentControl = rng.ContentControls(1)

        On Error Resume Next
        oldLockContents = CBool(contentControl.LockContents)
        oldLockControl = CBool(contentControl.LockContentControl)
        lockStateCaptured = (Err.Number = 0)
        Err.Clear
        contentControl.LockContents = False
        contentControl.LockContentControl = False
        Err.Clear
        On Error GoTo ContentControlWriteFailed

        contentControl.Range.Text = valueText

        On Error Resume Next
        If highlightMissing Then contentControl.Range.Font.Color = 255
        If lockStateCaptured Then
            contentControl.LockContents = oldLockContents
            contentControl.LockContentControl = oldLockControl
        End If
        On Error GoTo 0
        Exit Sub

ContentControlWriteFailed:
        writeFailureNumber = Err.Number
        writeFailureDescription = Err.Description

        On Error Resume Next
        If lockStateCaptured Then
            contentControl.LockContents = oldLockContents
            contentControl.LockContentControl = oldLockControl
        End If
        On Error GoTo 0

        Err.Raise writeFailureNumber, "SetWordCellText", _
            U("5199,5165,0057,006F,0072,0064,5185,5BB9,63A7,4EF6,5931,8D25,FF1A") & _
            writeFailureDescription
    End If

    Set sampleRange = rng.Duplicate

    On Error Resume Next
    If sampleRange.Characters.Count > 0 Then
        sampleRange.End = sampleRange.Start + 1
    End If

    ' PERF: Font and ParagraphFormat are live references to the range, so
    ' resolving each of them once is equivalent to walking the property chain
    ' for every single property, and saves 18 cross process calls per cell.
    Set sampleFont = sampleRange.Font
    Set sampleParagraph = sampleRange.ParagraphFormat

    fontName = sampleFont.Name
    fontNameFarEast = sampleFont.NameFarEast
    fontSize = sampleFont.Size
    fontBold = sampleFont.Bold
    fontItalic = sampleFont.Italic
    paraAlignment = sampleParagraph.Alignment
    spaceBefore = sampleParagraph.SpaceBefore
    spaceAfter = sampleParagraph.SpaceAfter
    lineSpacingRule = sampleParagraph.LineSpacingRule
    keepTogether = sampleParagraph.KeepTogether
    keepWithNext = sampleParagraph.KeepWithNext
    On Error GoTo 0

    rng.Text = valueText

    ' Reapply the original cell text formatting after replacing the content.
    On Error Resume Next
    Set targetFont = rng.Font
    Set targetParagraph = rng.ParagraphFormat

    If Not IsEmpty(fontName) Then targetFont.Name = fontName
    If Not IsEmpty(fontNameFarEast) Then targetFont.NameFarEast = fontNameFarEast
    If IsNumeric(fontSize) Then
        If CDbl(fontSize) > 0 And CDbl(fontSize) < 500 Then targetFont.Size = fontSize
    End If
    If Not IsEmpty(fontBold) Then targetFont.Bold = fontBold
    If Not IsEmpty(fontItalic) Then targetFont.Italic = fontItalic
    If highlightMissing Then targetFont.Color = 255
    If Not IsEmpty(paraAlignment) Then targetParagraph.Alignment = paraAlignment
    If IsNumeric(spaceBefore) Then targetParagraph.SpaceBefore = spaceBefore
    If IsNumeric(spaceAfter) Then targetParagraph.SpaceAfter = spaceAfter
    If Not IsEmpty(lineSpacingRule) Then targetParagraph.LineSpacingRule = lineSpacingRule
    If Not IsEmpty(keepTogether) Then targetParagraph.KeepTogether = keepTogether
    If Not IsEmpty(keepWithNext) Then targetParagraph.KeepWithNext = keepWithNext
    On Error GoTo 0
End Sub

Private Function CaptureTableColumnWidths(ByVal wordTable As Object) As Variant
    Dim widths() As Single
    Dim i As Long
    Dim columnCount As Long

    On Error Resume Next
    columnCount = wordTable.Columns.Count
    On Error GoTo 0

    If columnCount <= 0 Then
        CaptureTableColumnWidths = Empty
        Exit Function
    End If

    ReDim widths(1 To columnCount)
    For i = 1 To columnCount
        On Error Resume Next
        widths(i) = wordTable.Columns(i).Width
        On Error GoTo 0
    Next i

    CaptureTableColumnWidths = widths
End Function

Private Sub LockWordTableLayout(ByVal wordTable As Object)
    ' Freeze the template's current column widths before writing long values.
    On Error Resume Next
    wordTable.AutoFitBehavior WD_AUTOFIT_FIXED
    wordTable.AllowAutoFit = False
    On Error GoTo 0
End Sub

Private Sub RestoreTableColumnWidths(ByVal wordTable As Object, ByVal widths As Variant)
    Dim i As Long

    If IsEmpty(widths) Then Exit Sub

    On Error Resume Next
    wordTable.AllowAutoFit = False
    For i = LBound(widths) To UBound(widths)
        If CSng(widths(i)) > 0 Then
            wordTable.Columns(i).SetWidth CSng(widths(i)), WD_ADJUST_NONE
        End If
    Next i
    On Error GoTo 0
End Sub

Private Function WorksheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    WorksheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Function CombinePath(ByVal folderPath As String, ByVal fileName As String) As String
    If Right$(folderPath, 1) = "\" Then
        CombinePath = folderPath & fileName
    Else
        CombinePath = folderPath & "\" & fileName
    End If
End Function

Private Function FileExists(ByVal filePath As String) As Boolean
    If Trim$(filePath) = vbNullString Then Exit Function
    On Error Resume Next
    FileExists = (Len(Dir$(filePath, vbNormal Or vbHidden Or vbReadOnly Or vbSystem)) > 0)
    On Error GoTo 0
End Function

Private Function CleanFileName(ByVal fileName As String) As String
    Dim invalidChars As Variant
    Dim item As Variant
    invalidChars = Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
    For Each item In invalidChars
        fileName = Replace(fileName, CStr(item), "_")
    Next item

    fileName = Trim$(fileName)
    Do While Len(fileName) > 0 And _
        (Right$(fileName, 1) = "." Or Right$(fileName, 1) = " ")
        fileName = Left$(fileName, Len(fileName) - 1)
    Loop

    CleanFileName = fileName
End Function

Private Function ReadTemplatePath() As String
    If WorksheetExists(ThisWorkbook, ENERGY_SETTINGS_SHEET) Then
        ReadTemplatePath = CStr(ThisWorkbook.Worksheets(ENERGY_SETTINGS_SHEET).Range("A1").Value2)
    End If
End Function

Private Sub SaveTemplatePath(ByVal templatePath As String)
    Dim ws As Worksheet
    If WorksheetExists(ThisWorkbook, ENERGY_SETTINGS_SHEET) Then
        Set ws = ThisWorkbook.Worksheets(ENERGY_SETTINGS_SHEET)
    Else
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = ENERGY_SETTINGS_SHEET
    End If
    ws.Range("A1").Value = templatePath
    ws.Visible = xlSheetVeryHidden
End Sub
