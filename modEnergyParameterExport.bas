Attribute VB_Name = "modEnergyParameterExport"
Option Explicit

' V103 package: adds semantic workbook fallback and placeholder-aware value resolution.
' V104 package: robust manual tyre-pressure token parsing plus V103 semantic fallback fixes.
' V101 package: separate filing/inspection values; label-driven parameter lookup; no stale Word values.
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

' V103 semantic-fallback cache. The best local source table is discovered once
' per workbook and reused for every Word row in the same export run.
Private mSemanticFallbackWorkbook As Workbook
Private mSemanticFallbackSheet As Worksheet
Private mSemanticFallbackHeaderRow As Long
Private mSemanticFallbackLabelColumn As Long
Private mSemanticFallbackValueColumn As Long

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
        .Font.Bold = True
        .Font.Size = 11
        .PrintObject = False
        .Placement = xlFreeFloating
    End With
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
    Dim enterpriseText As String
    Dim checkText As String
    Dim enterpriseMissing As Boolean
    Dim checkMissing As Boolean
    Dim mapped As Boolean
    Dim parameterTableWs As Worksheet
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
    Set parameterTableWs = ResolveEnergyParameterTableSheet(ThisWorkbook)

    ' The verification source sheet is formula-backed. Force calculation before
    ' reading Value2 so the new source selected by the user is reflected here.
    On Error Resume Next
    Application.CalculateFull
    Err.Clear
    On Error GoTo ErrorHandler

    ResetSemanticFallbackCache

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
                    enterpriseText = DashValue()
                    checkText = DashValue()
                    ResolveEnergyParameterPair _
                        labelText, ws, parameterTableWs, _
                        enterpriseText, checkText, mapped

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

                            enterpriseMissing = HasMissingComponent(enterpriseText)
                            checkMissing = HasMissingComponent(checkText)
                            If enterpriseMissing Then enterpriseText = DashValue()
                            If checkMissing Then checkText = DashValue()

                            If enterpriseMissing Or checkMissing Then
                                missingCount = missingCount + 1
                                If missingCount <= 10 Then
                                    If missingList <> vbNullString Then missingList = missingList & vbCrLf
                                    missingList = missingList & rawLabelText
                                End If
                            Else
                                filledCount = filledCount + 1
                            End If

                            SetWordCellText valueCell2, enterpriseText, enterpriseMissing

                            ' The third column is the independent inspection result.
                            ' Always overwrite it so stale values in a Word template
                            ' can never survive into a newly generated document.
                            If TryGetWordTableCell(tbl, rowIndex, 3, valueCell3) Then
                                SetWordCellText valueCell3, checkText, checkMissing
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

    baseName = CleanFileName(CStr(ws.Range("V8").Value2))
    If IsBlankLike(baseName) Then baseName = CleanFileName(CStr(ws.Range("H6").Value2))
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

Private Sub ResolveEnergyParameterPair( _
    ByVal key As String, _
    ByVal rawWs As Worksheet, _
    ByVal tableWs As Worksheet, _
    ByRef enterpriseText As String, _
    ByRef checkText As String, _
    ByRef mapped As Boolean)

    Dim rawMapped As Boolean
    Dim rawValue As String
    Dim tableFound As Boolean
    Dim tableEnterprise As String
    Dim tableCheck As String
    Dim transformedValue As String
    Dim fallbackValue As String
    Dim enterpriseResolved As Boolean
    Dim checkResolved As Boolean

    enterpriseText = DashValue()
    checkText = DashValue()
    mapped = IsKnownEnergyParameterKey(key)
    If Not mapped Then Exit Sub

    rawValue = ResolveEnergyParameter(key, rawWs, rawMapped)

    If Not tableWs Is Nothing Then
        tableFound = TryReadEnergyTablePair( _
            tableWs, key, tableEnterprise, tableCheck)
    End If

    ' A verification-table dash is authoritative and must remain a dash.
    ' Empty or slash-only cells are weak placeholders and are allowed to fall
    ' back to the parameter sheet and then to a semantic source table.
    If tableFound Then
        If IsExplicitDashValue(tableEnterprise) Then
            enterpriseText = DashValue()
            enterpriseResolved = True
        ElseIf IsMeaningfulEnergyValue(tableEnterprise) Then
            transformedValue = SafeTransformEnergySourceValue( _
                key, tableEnterprise, rawWs)
            If IsMeaningfulEnergyValue(transformedValue) Then
                enterpriseText = transformedValue
                enterpriseResolved = True
            End If
        End If

        If IsExplicitDashValue(tableCheck) Then
            checkText = DashValue()
            checkResolved = True
        ElseIf IsMeaningfulEnergyValue(tableCheck) Then
            transformedValue = SafeTransformEnergySourceValue( _
                key, tableCheck, rawWs)
            If IsMeaningfulEnergyValue(transformedValue) Then
                checkText = transformedValue
                checkResolved = True
            End If
        End If
    End If

    If Not enterpriseResolved And rawMapped Then
        If IsMeaningfulEnergyValue(rawValue) Then
            enterpriseText = rawValue
            enterpriseResolved = True
        End If
    End If

    If Not checkResolved And rawMapped Then
        If IsMeaningfulEnergyValue(rawValue) Then
            checkText = rawValue
            checkResolved = True
        End If
    End If

    If Not enterpriseResolved Or Not checkResolved Then
        fallbackValue = ResolveSemanticWorkbookFallbackValue( _
            rawWs.Parent, key, rawWs, tableWs)
        If IsMeaningfulEnergyValue(fallbackValue) Then
            fallbackValue = SafeTransformEnergySourceValue( _
                key, fallbackValue, rawWs)
        End If

        If IsMeaningfulEnergyValue(fallbackValue) Then
            If Not enterpriseResolved Then
                enterpriseText = fallbackValue
                enterpriseResolved = True
            End If
            If Not checkResolved Then
                checkText = fallbackValue
                checkResolved = True
            End If
        End If
    End If

    If Not enterpriseResolved Or Len(enterpriseText) = 0 Then _
        enterpriseText = DashValue()
    If Not checkResolved Or Len(checkText) = 0 Then _
        checkText = DashValue()
End Sub

Private Function ResolveEnergyParameterTableSheet( _
    ByVal workbook As Workbook) As Worksheet

    Dim ws As Worksheet
    Dim headerRow As Long
    Dim labelColumn As Long
    Dim enterpriseColumn As Long
    Dim checkColumn As Long
    Dim candidateScore As Long
    Dim bestScore As Long
    Dim bestSheet As Worksheet

    bestScore = -32768

    For Each ws In workbook.Worksheets
        ' The raw Parameter sheet is a two-block source layout, not the
        ' three-column filing/inspection verification table.
        If NormalizeLabel(ws.Name) <> NormalizeLabel(U("53C2,6570")) Then
            If TryGetEnergyTableLayout( _
                ws, headerRow, labelColumn, enterpriseColumn, checkColumn) Then

                candidateScore = ScoreEnergyParameterTableSheet( _
                    ws, headerRow, labelColumn, enterpriseColumn, checkColumn)

                If candidateScore > bestScore Then
                    bestScore = candidateScore
                    Set bestSheet = ws
                End If
            End If
        End If
    Next ws

    ' A valid source must contain several semantic anchor rows. This prevents
    ' an unrelated 3-column table from being selected accidentally.
    If bestScore >= 30 Then
        Set ResolveEnergyParameterTableSheet = bestSheet
    End If
End Function

Private Function ScoreEnergyParameterTableSheet( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal labelColumn As Long, _
    ByVal enterpriseColumn As Long, _
    ByVal checkColumn As Long) As Long

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim labelText As String
    Dim score As Long

    lastRow = ws.Cells(ws.Rows.Count, labelColumn).End(xlUp).Row
    If lastRow > headerRow + 120 Then lastRow = headerRow + 120

    For rowIndex = headerRow + 1 To lastRow
        labelText = SafeWorksheetCellText(ws.Cells(rowIndex, labelColumn))
        If IsEnergyTableAnchorLabel(labelText) Then score = score + 10

        ' A populated pair is a useful tie-breaker between similar layouts.
        If Len(SafeWorksheetCellText(ws.Cells(rowIndex, enterpriseColumn))) > 0 Then _
            score = score + 1
        If Len(SafeWorksheetCellText(ws.Cells(rowIndex, checkColumn))) > 0 Then _
            score = score + 1
    Next rowIndex

    ' E7 is the native 19753-style parameter-verification source used by the
    ' energy-parameter Word table. Avoid choosing a derived announcement copy
    ' when both are present, but do not require a specific report number.
    If InStr(1, ws.Name, "E7", vbTextCompare) > 0 Then score = score + 25
    If InStr(1, ws.Name, U("516C,544A"), vbTextCompare) > 0 Then score = score - 15

    ScoreEnergyParameterTableSheet = score
End Function

Private Function IsEnergyTableAnchorLabel(ByVal labelText As String) As Boolean
    Dim key As String
    key = NormalizeLabel(labelText)

    Select Case key
        Case NormalizeLabel(U("8F66,8F86,7C7B,578B")), _
             NormalizeLabel(U("6837,8F66,0056,0049,004E,53F7")), _
             NormalizeLabel(U("8F6E,80CE,89C4,683C,578B,53F7")), _
             NormalizeLabel(U("53D1,52A8,673A,578B,53F7")), _
             NormalizeLabel(U("6DF7,5408,52A8,529B,7535,52A8,8F66,8F86,79CD,7C7B")), _
             NormalizeLabel(U("7535,52A8,673A,578B,53F7")), _
             NormalizeLabel(U("8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570"))
            IsEnergyTableAnchorLabel = True
    End Select
End Function

Private Function TryGetEnergyTableLayout( _
    ByVal ws As Worksheet, _
    ByRef headerRow As Long, _
    ByRef labelColumn As Long, _
    ByRef enterpriseColumn As Long, _
    ByRef checkColumn As Long) As Boolean

    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim cellText As String
    Dim normalizedText As String

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastColumn = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastRow > 120 Then lastRow = 120
    If lastColumn > 40 Then lastColumn = 40

    For rowIndex = 1 To lastRow
        labelColumn = 0
        enterpriseColumn = 0
        checkColumn = 0

        For columnIndex = 1 To lastColumn
            cellText = SafeWorksheetCellText(ws.Cells(rowIndex, columnIndex))
            normalizedText = NormalizeLabel(cellText)

            If normalizedText = NormalizeLabel(U("53C2,6570")) Then
                labelColumn = columnIndex
            ElseIf normalizedText = NormalizeLabel(U("4F01,4E1A,5907,6848")) Then
                enterpriseColumn = columnIndex
            ElseIf normalizedText = NormalizeLabel(U("68C0,67E5,7ED3,679C")) Then
                checkColumn = columnIndex
            End If
        Next columnIndex

        If labelColumn > 0 And enterpriseColumn > 0 And checkColumn > 0 Then
            headerRow = rowIndex
            TryGetEnergyTableLayout = True
            Exit Function
        End If
    Next rowIndex
End Function

Private Function TryReadEnergyTablePair( _
    ByVal ws As Worksheet, _
    ByVal key As String, _
    ByRef enterpriseText As String, _
    ByRef checkText As String) As Boolean

    Dim headerRow As Long
    Dim labelColumn As Long
    Dim enterpriseColumn As Long
    Dim checkColumn As Long
    Dim rowIndex As Long
    Dim lastRow As Long
    Dim candidateLabel As String

    If Not TryGetEnergyTableLayout( _
        ws, headerRow, labelColumn, enterpriseColumn, checkColumn) Then Exit Function

    lastRow = ws.Cells(ws.Rows.Count, labelColumn).End(xlUp).Row
    For rowIndex = headerRow + 1 To lastRow
        candidateLabel = SafeWorksheetCellText(ws.Cells(rowIndex, labelColumn))
        If EnergyLabelsEquivalent(key, candidateLabel) Then
            enterpriseText = SafeWorksheetCellText( _
                ws.Cells(rowIndex, enterpriseColumn))
            checkText = SafeWorksheetCellText( _
                ws.Cells(rowIndex, checkColumn))
            TryReadEnergyTablePair = True
            Exit Function
        End If
    Next rowIndex
End Function

Private Sub ResetSemanticFallbackCache()

    Set mSemanticFallbackWorkbook = Nothing
    Set mSemanticFallbackSheet = Nothing
    mSemanticFallbackHeaderRow = 0
    mSemanticFallbackLabelColumn = 0
    mSemanticFallbackValueColumn = 0
End Sub

Private Function ResolveSemanticWorkbookFallbackValue( _
    ByVal workbook As Workbook, _
    ByVal key As String, _
    ByVal rawWs As Worksheet, _
    ByVal tableWs As Worksheet) As String

    Dim candidateValue As String

    EnsureSemanticFallbackSource workbook, rawWs, tableWs

    If Not mSemanticFallbackSheet Is Nothing Then
        If TryReadSemanticFallbackTableValue( _
            mSemanticFallbackSheet, _
            mSemanticFallbackHeaderRow, _
            mSemanticFallbackLabelColumn, _
            mSemanticFallbackValueColumn, _
            key, candidateValue) Then

            ResolveSemanticWorkbookFallbackValue = candidateValue
            Exit Function
        End If
    End If

    ' Last-resort search for workbooks that do not contain the compact
    ' Parameter/Enterprise filing table. This path is deliberately reached
    ' only after the structured sources and raw parameter sheet both failed.
    If TryReadGenericSemanticFallbackValue( _
        workbook, key, rawWs, tableWs, candidateValue) Then
        ResolveSemanticWorkbookFallbackValue = candidateValue
    Else
        ResolveSemanticWorkbookFallbackValue = DashValue()
    End If
End Function

Private Sub EnsureSemanticFallbackSource( _
    ByVal workbook As Workbook, _
    ByVal rawWs As Worksheet, _
    ByVal tableWs As Worksheet)

    Dim ws As Worksheet
    Dim headerRow As Long
    Dim labelColumn As Long
    Dim valueColumn As Long
    Dim candidateScore As Long
    Dim bestScore As Long

    If Not mSemanticFallbackWorkbook Is Nothing Then
        If mSemanticFallbackWorkbook Is workbook Then Exit Sub
    End If

    ResetSemanticFallbackCache
    Set mSemanticFallbackWorkbook = workbook

    For Each ws In workbook.Worksheets
        If Not ws Is rawWs Then
            If Not ws Is tableWs Then
                headerRow = 0
                labelColumn = 0
                valueColumn = 0
                If TryGetSimpleEnergySourceLayout( _
                    ws, headerRow, labelColumn, valueColumn) Then

                    candidateScore = SimpleEnergySourceScore( _
                        ws, headerRow, labelColumn, valueColumn)
                    If candidateScore > bestScore Then
                        bestScore = candidateScore
                        Set mSemanticFallbackSheet = ws
                        mSemanticFallbackHeaderRow = headerRow
                        mSemanticFallbackLabelColumn = labelColumn
                        mSemanticFallbackValueColumn = valueColumn
                    End If
                End If
            End If
        End If
    Next ws
End Sub

Private Function TryGetSimpleEnergySourceLayout( _
    ByVal ws As Worksheet, _
    ByRef headerRow As Long, _
    ByRef labelColumn As Long, _
    ByRef valueColumn As Long) As Boolean

    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim labelHeader As String
    Dim valueHeader As String

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    lastColumn = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lastRow > 40 Then lastRow = 40
    If lastColumn > 30 Then lastColumn = 30

    For rowIndex = 1 To lastRow
        For columnIndex = 1 To lastColumn - 1
            labelHeader = NormalizeLabel( _
                SafeWorksheetCellText(ws.Cells(rowIndex, columnIndex)))
            valueHeader = NormalizeLabel( _
                SafeWorksheetCellText(ws.Cells(rowIndex, columnIndex + 1)))

            If labelHeader = NormalizeLabel(U("53C2,6570")) And _
               valueHeader = NormalizeLabel(U("4F01,4E1A,5907,6848")) Then
                headerRow = rowIndex
                labelColumn = columnIndex
                valueColumn = columnIndex + 1
                TryGetSimpleEnergySourceLayout = True
                Exit Function
            End If
        Next columnIndex
    Next rowIndex
End Function

Private Function SimpleEnergySourceScore( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long) As Long

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim labelText As String
    Dim valueText As String
    Dim score As Long

    lastRow = ws.Cells(ws.Rows.Count, labelColumn).End(xlUp).Row
    If lastRow > headerRow + 250 Then lastRow = headerRow + 250

    For rowIndex = headerRow + 1 To lastRow
        labelText = SafeWorksheetCellText(ws.Cells(rowIndex, labelColumn))
        valueText = SafeWorksheetCellText(ws.Cells(rowIndex, valueColumn))
        If IsKnownEnergyParameterKey(labelText) Then
            score = score + 4
            If IsMeaningfulEnergyValue(valueText) Then score = score + 2
        End If
    Next rowIndex

    SimpleEnergySourceScore = score
End Function

Private Function TryReadSemanticFallbackTableValue( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long, _
    ByVal key As String, _
    ByRef valueText As String) As Boolean

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim candidateLabel As String
    Dim candidateValue As String

    lastRow = ws.Cells(ws.Rows.Count, labelColumn).End(xlUp).Row
    If lastRow > headerRow + 300 Then lastRow = headerRow + 300

    For rowIndex = headerRow + 1 To lastRow
        candidateLabel = SafeWorksheetCellText(ws.Cells(rowIndex, labelColumn))
        If EnergyLabelsEquivalent(key, candidateLabel) Then
            candidateValue = SafeWorksheetCellText(ws.Cells(rowIndex, valueColumn))
            If IsMeaningfulEnergyValue(candidateValue) Then
                valueText = candidateValue
                TryReadSemanticFallbackTableValue = True
                Exit Function
            End If
        End If
    Next rowIndex
End Function

Private Function TryReadGenericSemanticFallbackValue( _
    ByVal workbook As Workbook, _
    ByVal key As String, _
    ByVal rawWs As Worksheet, _
    ByVal tableWs As Worksheet, _
    ByRef valueText As String) As Boolean

    Dim ws As Worksheet
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim firstRow As Long
    Dim firstColumn As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim candidateLabel As String
    Dim candidateValue As String

    For Each ws In workbook.Worksheets
        If Not ws Is rawWs Then
            If Not ws Is tableWs Then
                firstRow = ws.UsedRange.Row
                firstColumn = ws.UsedRange.Column
                lastRow = firstRow + ws.UsedRange.Rows.Count - 1
                lastColumn = firstColumn + ws.UsedRange.Columns.Count - 1
                If lastRow > firstRow + 250 Then lastRow = firstRow + 250
                If lastColumn > firstColumn + 31 Then lastColumn = firstColumn + 31

                For rowIndex = firstRow To lastRow
                    For columnIndex = firstColumn To lastColumn - 1
                        candidateLabel = SafeWorksheetCellText( _
                            ws.Cells(rowIndex, columnIndex))
                        If EnergyLabelsEquivalent(key, candidateLabel) Then
                            candidateValue = SafeWorksheetCellText( _
                                ws.Cells(rowIndex, columnIndex + 1))
                            If IsMeaningfulEnergyValue(candidateValue) Then
                                valueText = candidateValue
                                TryReadGenericSemanticFallbackValue = True
                                Exit Function
                            End If
                        End If
                    Next columnIndex
                Next rowIndex
            End If
        End If
    Next ws
End Function

Private Function IsExplicitDashValue(ByVal valueText As String) As Boolean

    Dim t As String

    t = NormalizeParameterParsingText(valueText)
    t = Replace(t, " ", vbNullString)
    IsExplicitDashValue = (t = "-" Or t = "--" Or _
                           t = U("2014") Or t = DashValue())
End Function

Private Function IsWeakPlaceholderValue(ByVal valueText As String) As Boolean

    Dim t As String

    t = NormalizeParameterParsingText(valueText)
    t = Replace(t, " ", vbNullString)
    If t = vbNullString Then
        IsWeakPlaceholderValue = True
        Exit Function
    End If

    t = Replace(t, "/", vbNullString)
    t = Replace(t, "\", vbNullString)
    t = Replace(t, "|", vbNullString)
    t = Replace(t, "-", vbNullString)
    t = Replace(t, U("2014"), vbNullString)
    t = Replace(t, U("2013"), vbNullString)
    t = Replace(t, "=", vbNullString)
    t = Replace(t, ":", vbNullString)
    t = Replace(t, ",", vbNullString)
    t = Replace(t, ";", vbNullString)

    IsWeakPlaceholderValue = (t = vbNullString)
End Function

Private Function IsMeaningfulEnergyValue(ByVal valueText As String) As Boolean

    If IsExplicitDashValue(valueText) Then Exit Function
    If IsWeakPlaceholderValue(valueText) Then Exit Function
    IsMeaningfulEnergyValue = True
End Function

Private Function IsDeclaredNotApplicableValue( _
    ByVal valueText As String) As Boolean

    Dim t As String

    t = UCase$(NormalizeParameterParsingText(valueText))
    t = Replace(t, " ", vbNullString)
    IsDeclaredNotApplicableValue = (t = "N/A" Or t = "NA" Or _
        t = U("4E0D,9002,7528"))
End Function

Private Function SafeWorksheetCellText(ByVal targetCell As Range) As String

    Dim valueData As Variant

    valueData = targetCell.Value2
    If IsError(valueData) Or IsEmpty(valueData) Then Exit Function

    SafeWorksheetCellText = CleanParameterInputText(CStr(valueData))
End Function

Private Function EnergyLabelsEquivalent( _
    ByVal targetLabel As String, _
    ByVal candidateLabel As String) As Boolean

    Dim targetKey As String
    Dim candidateKey As String

    targetKey = NormalizeLabel(targetLabel)
    candidateKey = NormalizeLabel(candidateLabel)

    ' EGR is written differently across Word templates and Excel sources:
    ' EGR(...) model, EGR model, and EGR model/appearance number. Treat these
    ' as the same semantic field while excluding labels such as diesel-EGR
    ' differential-pressure sensor model.
    If IsEgrModelLabel(targetKey) And IsEgrModelLabel(candidateKey) Then
        EnergyLabelsEquivalent = True
        Exit Function
    End If

    If LabelsEquivalentIgnoringQcSuffix(targetKey, candidateKey) Then
        EnergyLabelsEquivalent = True
        Exit Function
    End If

    If targetKey = candidateKey Then
        EnergyLabelsEquivalent = True
        Exit Function
    End If

    Select Case targetKey
        Case NormalizeLabel(U("6837,8F66,0056,0049,004E,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("0056,0049,004E,7801")))
        Case NormalizeLabel(U("6574,8F66,6574,5907,8D28,91CF,0028,006B,0067,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("6574,5907,8D28,91CF,FF08,006B,0067,FF09")))
        Case NormalizeLabel(U("91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("884C,9A76,91CC,7A0B,FF08,006B,006D,FF09")))
        Case NormalizeLabel(U("8BBE,8BA1,4E58,5458,6570,0028,4EBA,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F66,8F86,5EA7,4F4D,6570,FF08,5305,542B,9A7E,9A76,5458,FF09")))
        Case NormalizeLabel(U("8F6E,80CE,89C4,683C,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F6E,80CE,578B,53F7")))
        Case NormalizeLabel(U("9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("9A71,52A8,8F6E,8F6E,80CE,6C14,538B,FF08,006B,0050,0061,FF09")) Or _
                                candidateKey = NormalizeLabel(U("9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,006B,0050,0061,0029")))
        Case NormalizeLabel(U("53D1,52A8,673A,70B9,706B,65B9,5F0F"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("53D1,52A8,673A,70B9,706B,65B9,5F0F,0028,70B9,71C3,5F0F,002F,538B,71C3,5F0F,0029")) Or _
                                candidateKey = NormalizeLabel(U("53D1,52A8,673A,578B,5F0F")))
        Case NormalizeLabel(U("53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,0028,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,0029"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("6700,5927,51C0,529F,7387,002F,8F6C,901F,FF08,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,FF09")) Or _
                candidateKey = NormalizeLabel(U("53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,FF08,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,FF09")))

        Case NormalizeLabel(U("53D1,52A8,673A,6392,91CF,0028,004C,0029"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("53D1,52A8,673A,6392,91CF")) Or _
                candidateKey = NormalizeLabel(U("53D1,52A8,673A,6392,91CF,0028,006D,004C,0029")))
        Case NormalizeLabel(U("71C3,6599,4F9B,7ED9,65B9,5F0F"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("71C3,6599,4F9B,7ED9,65B9,5F0F,0028,76F4,55B7,002F,975E,76F4,55B7,002F,7B49,FF09")))
        Case NormalizeLabel(U("9A71,52A8,578B,5F0F"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F66,8F86,9A71,52A8,65B9,5F0F")))
        Case NormalizeLabel(U("53D8,901F,5668,578B,5F0F"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("53D8,901F,5668,578B,5F0F,002F,6863,4F4D,6570,FF08,004D,0054,002F,0041,0054,002F,0043,0056,0054,0029")) Or _
                                candidateKey = NormalizeLabel(U("53D8,901F,5668,578B,5F0F,002F,6863,4F4D,6570")))
        Case NormalizeLabel(U("53D8,901F,5668,6863,4F4D,6570"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("53D8,901F,5668,578B,5F0F,002F,6863,4F4D,6570,FF08,004D,0054,002F,0041,0054,002F,0043,0056,0054,0029")) Or _
                                candidateKey = NormalizeLabel(U("53D8,901F,5668,578B,5F0F,002F,6863,4F4D,6570")))
        Case NormalizeLabel(U("53D1,52A8,673A,0045,0043,0055,786C,4EF6,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("0045,0043,0055,786C,4EF6,578B,53F7")))
        Case NormalizeLabel(U("53D1,52A8,673A,0045,0043,0055,8F6F,4F53,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("0045,0043,0055,8F6F,4F53,578B,53F7")))
        Case NormalizeLabel(U("589E,538B,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("589E,538B,5668,578B,53F7,002F,5916,89C2,53F7")))
        Case NormalizeLabel(U("662F,5426,5E26,6709,6020,901F,542F,505C"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("662F,5426,6709,6020,901F,542F,505C")))
        Case NormalizeLabel(U("6C27,4F20,611F,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("6C27,4F20,611F,5668,578B,53F7,002F,5916,89C2,53F7")))
        Case NormalizeLabel(U("0045,0047,0052,0028,5E9F,6C14,518D,5FAA,73AF,0029,578B,53F7"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("0045,0047,0052,578B,53F7")) Or _
                                candidateKey = NormalizeLabel(U("0045,0047,0052,578B,53F7,002F,5916,89C2,53F7")))
        Case NormalizeLabel(U("004E,004F,0078,4F20,611F,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("6C2E,6C27,4F20,611F,5668,578B,53F7,002F,5B89,88C5,4F4D,7F6E")))
        Case NormalizeLabel(U("4E8C,6B21,7A7A,6C14,55B7,5C04,88C5,7F6E,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("7A7A,6C14,55B7,5C04,88C5,7F6E,578B,53F7,002F,5916,89C2,53F7")))
        Case NormalizeLabel(U("004C,0050,0047,002F,004E,0047,55B7,5C04,88C5,7F6E,89C4,683C,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("004C,0050,0047,002F,004E,0047,71C3,6599,55B7,5C04,88C5,7F6E,578B,53F7")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("50AC,5316,8F6C,5316,5668,578B,53F7,002F,5916,89C2,53F7")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,88C5,8F66,6570,91CF,0028,4E2A,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("50AC,5316,8F6C,5316,5668,FF08,88C5,8F66,6570,FF09")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("50AC,5316,5668,5B89,88C5,4F4D,7F6E,FF08,5728,6392,6C14,7CFB,7EDF,4E2D,7684,4F4D,7F6E,548C,57FA,51C6,8DDD,79BB,FF09")) Or _
                                candidateKey = NormalizeLabel(U("50AC,5316,5668,5B89,88C5,4F4D,7F6E")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,7684,6750,6599,548C,7ED3,6784"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F7D,4F53,FF08,7ED3,6784,548C,6750,6599,FF09")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F7D,4F53,751F,4EA7,5382")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5B54,5BC6,5EA6,0028,76EE,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("5B54,5BC6,5EA6,FF08,76EE,FF09")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F7D,4F53,5C3A,5BF8,0028,006D,006D,0029,002F,4F53,79EF,0028,006D,004C,0029")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8F7D,4F53,5C3A,5BF8,0028,006D,006D,0029,002F,4F53,79EF,0028,006D,004C,0029")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,6D82,5C42,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("6D82,5C42,751F,4EA7,5382")))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,548C,6BD4,4F8B"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,53CA,8D35,91D1,5C5E,6BD4,4F8B,FF08,0050,0074,003A,0050,0064,003A,0052,0068,FF09")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,578B,53F7,002F,5916,89C2,53F7")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,5B54,5BC6,5EA6"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("9897,7C92,7269,6355,96C6,5668,8F7D,4F53,5B54,5BC6,5EA6,FF08,76EE,FF09")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,7684,5C3A,5BF8,0028,006D,006D,0029,3001,5F62,72B6"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,5C3A,5BF8,FF08,006D,006D,FF09,002F,4F53,79EF,FF08,006D,006C,FF09")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,7684,5BB9,79EF,0028,006D,004C,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,5C3A,5BF8,FF08,006D,006D,FF09,002F,4F53,79EF,FF08,006D,006C,FF09")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,6D82,5C42,751F,4EA7,5382"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,6D82,5C42,751F,4EA7,5382")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,5B89,88C5,4F4D,7F6E")))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,518D,751F,65B9,6CD5,63CF,8FF0"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,518D,751F,7CFB,7EDF,6216,65B9,6CD5")) Or _
                                candidateKey = NormalizeLabel(U("9897,7C92,6355,96C6,5668,518D,751F,65B9,6CD5")))
        Case NormalizeLabel(U("6DF7,5408,52A8,529B,6C7D,8F66,5206,7C7B,0028,4E32,8054,3001,5E76,8054,3001,6DF7,8054,0029"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("6DF7,5408,52A8,529B,7535,52A8,8F66,8F86,79CD,7C7B")) Or _
                                candidateKey = NormalizeLabel(U("6DF7,5408,52A8,529B,7535,52A8,6C7D,8F66,79CD,7C7B")))
        Case NormalizeLabel(U("662F,5426,5177,6709,884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD")))
        Case NormalizeLabel(U("6210,7BB1,540E,7684,50A8,80FD,88C5,7F6E,578B,53F7"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("80FD,91CF,50A8,5B58,88C5,7F6E,578B,53F7")) Or _
                                candidateKey = NormalizeLabel(U("7535,6C60,7EC4,578B,53F7")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,603B,6210,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("80FD,91CF,50A8,5B58,88C5,7F6E,751F,4EA7,5382")) Or _
                                candidateKey = NormalizeLabel(U("7535,6C60,7EC4,751F,4EA7,5382")))
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,79CD,7C7B"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,79CD,7C7B")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,5355,4F53,6570,76EE,002F,578B,53F7")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,5355,4F53,6570,76EE,002F,578B,53F7")))
        Case NormalizeLabel(U("52A8,529B,84C4,7535,6C60,603B,6210,6807,79F0,5BB9,91CF,0028,0041,0068,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,5BB9,91CF,FF08,0041,0068,FF09")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,603B,6210,6807,79F0,7535,538B,0028,0056,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,603B,7535,538B,FF08,0056,FF09")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,7EC4,5408,65B9,5F0F"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,5355,4F53,8FDE,63A5,65B9,5F0F")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,5355,4F53,7535,538B,002F,7535,5BB9")))
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("84C4,7535,6C60,5355,4F53,751F,4EA7,5382")))
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,7C7B,578B"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("7535,52A8,673A,578B,5F0F")))
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,578B,53F7"))
            EnergyLabelsEquivalent = ( _
                candidateKey = NormalizeLabel(U("7535,52A8,673A,578B,53F7")) Or _
                                candidateKey = NormalizeLabel(U("7535,52A8,673A,68B0,578B,53F7")))
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("7535,52A8,673A,751F,4EA7,5382")))
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("63A7,5236,5355,5143,0028,0048,0043,0055,0029,0020,578B,53F7")))
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("63A7,5236,5355,5143,0028,0048,0043,0055,0029,751F,4EA7,5382")))
        Case NormalizeLabel(U("9A71,52A8,7535,673A,63A7,5236,5668,578B,53F7"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("529F,7387,63A7,5236,5668,578B,53F7")))
        Case NormalizeLabel(U("9A71,52A8,7535,673A,63A7,5236,5668,751F,4EA7,4F01,4E1A"))
            EnergyLabelsEquivalent = (candidateKey = NormalizeLabel(U("529F,7387,63A7,5236,5668,751F,4EA7,5382")))
    End Select
End Function

Private Function LabelsEquivalentIgnoringQcSuffix( _
    ByVal firstLabel As String, _
    ByVal secondLabel As String) As Boolean

    Dim firstBase As String
    Dim secondBase As String

    firstBase = StripTrailingQcCode(NormalizeLabel(firstLabel))
    secondBase = StripTrailingQcCode(NormalizeLabel(secondLabel))

    If firstBase = vbNullString Or secondBase = vbNullString Then Exit Function
    LabelsEquivalentIgnoringQcSuffix = (firstBase = secondBase)
End Function

Private Function StripTrailingQcCode(ByVal valueText As String) As String

    Dim upperText As String
    Dim qcPosition As Long
    Dim suffixText As String
    Dim i As Long
    Dim oneChar As String

    upperText = UCase$(valueText)
    qcPosition = InStrRev(upperText, "QC", -1, vbTextCompare)
    If qcPosition <= 1 Then
        StripTrailingQcCode = valueText
        Exit Function
    End If

    suffixText = Mid$(upperText, qcPosition + 2)
    If suffixText = vbNullString Then
        StripTrailingQcCode = valueText
        Exit Function
    End If

    For i = 1 To Len(suffixText)
        oneChar = Mid$(suffixText, i, 1)
        If oneChar < "0" Or oneChar > "9" Then
            StripTrailingQcCode = valueText
            Exit Function
        End If
    Next i

    StripTrailingQcCode = Left$(valueText, qcPosition - 1)
End Function

Private Function IsEgrModelLabel(ByVal valueText As String) As Boolean

    Dim key As String
    Dim upperKey As String

    key = NormalizeLabel(valueText)
    upperKey = UCase$(key)

    ' Normal EGR model labels start with EGR. A secondary form such as
    ' exhaust-gas recirculation (EGR) model is also accepted. Sensor
    ' labels containing EGR are explicitly excluded to avoid false matches.
    If InStr(1, key, U("4F20,611F,5668"), vbTextCompare) > 0 Then Exit Function
    If InStr(1, key, U("578B,53F7"), vbTextCompare) = 0 Then Exit Function

    If Left$(upperKey, 3) = "EGR" Then
        IsEgrModelLabel = True
    ElseIf InStr(1, key, U("5E9F,6C14,518D,5FAA,73AF"), vbTextCompare) > 0 And _
           InStr(1, upperKey, "EGR", vbTextCompare) > 0 Then
        IsEgrModelLabel = True
    End If
End Function

Private Function IsKnownEnergyParameterKey(ByVal key As String) As Boolean

    Dim normalizedKey As String

    normalizedKey = NormalizeLabel(key)
    If IsEgrModelLabel(normalizedKey) Then
        IsKnownEnergyParameterKey = True
        Exit Function
    End If

    Select Case normalizedKey
        Case NormalizeLabel(U("8F66,8F86,7C7B,578B"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6837,8F66,0056,0049,004E,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6574,8F66,6574,5907,8D28,91CF,0028,006B,0067,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6700,5927,603B,8D28,91CF,0028,006B,0067,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6D4B,8BD5,8D28,91CF,0028,006B,0067,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("5E95,76D8,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("5E95,76D8,751F,4EA7,5382"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("5EA7,6905,6392,6570"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8BBE,8BA1,4E58,5458,6570,0028,4EBA,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8FCE,98CE,9762,79EF,0028,006D,0032,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8F6E,80CE,89C4,683C,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,751F,4EA7,5382"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,7F16,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,6392,91CF,0028,004C,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,70B9,706B,65B9,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,0028,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8FDB,6C14,65B9,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("71C3,6599,7C7B,578B,53CA,6807,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("71C3,6599,4F9B,7ED9,65B9,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("51B7,5374,65B9,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6C14,7F38,6570"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6C14,7F38,6392,5217,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6020,901F,8F6C,901F,0028,0072,002F,006D,0069,006E,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9A71,52A8,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D8,901F,5668,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D8,901F,5668,6863,4F4D,6570"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("4E3B,51CF,901F,6BD4"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("5404,6863,901F,6BD4"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,0045,0043,0055,786C,4EF6,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("53D1,52A8,673A,0045,0043,0055,8F6F,4F53,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("55B7,6CB9,6CF5,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("55B7,6CB9,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("589E,538B,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("4E2D,51B7,5668,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("662F,5426,5E26,6709,6020,901F,542F,505C"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6C27,4F20,611F,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("0045,0047,0052,0028,5E9F,6C14,518D,5FAA,73AF,0029,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("004E,004F,0078,4F20,611F,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("4E8C,6B21,7A7A,6C14,55B7,5C04,88C5,7F6E,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("004C,0050,0047,002F,004E,0047,55B7,5C04,88C5,7F6E,89C4,683C,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,7684,4F5C,7528,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,88C5,8F66,6570,91CF,0028,4E2A,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,7684,6750,6599,548C,7ED3,6784"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5B54,5BC6,5EA6,0028,76EE,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,6D82,5C42,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,548C,6BD4,4F8B"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,751F,4EA7,5382"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,5B54,5BC6,5EA6"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,7684,5C3A,5BF8,0028,006D,006D,0029,3001,5F62,72B6"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,7684,5BB9,79EF,0028,006D,004C,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,6D82,5C42,751F,4EA7,5382"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,8D35,91D1,5C5E,603B,542B,91CF,548C,6BD4,4F8B,0028,0067,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,518D,751F,65B9,6CD5,63CF,8FF0"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6DF7,5408,52A8,529B,6C7D,8F66,5206,7C7B,0028,4E32,8054,3001,5E76,8054,3001,6DF7,8054,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6DF7,5408,52A8,529B,7535,52A8,6C7D,8F66,662F,5426,5141,8BB8,5916,63A5,5145,7535"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("662F,5426,5177,6709,884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,7C7B,578B"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("6210,7BB1,540E,7684,50A8,80FD,88C5,7F6E,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,603B,6210,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,79CD,7C7B"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("52A8,529B,84C4,7535,6C60,603B,6210,6807,79F0,5BB9,91CF,0028,0041,0068,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,603B,6210,6807,79F0,7535,538B,0028,0056,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,7EC4,5408,65B9,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,7C7B,578B"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9A71,52A8,7535,673A,5E03,7F6E,4F4D,7F6E"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9A71,52A8,7535,673A,5B89,88C5,6570,91CF"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,578B,53F7,0028,5305,62EC,8F6F,4EF6,548C,786C,4EF6,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9A71,52A8,7535,673A,63A7,5236,5668,578B,53F7"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("9A71,52A8,7535,673A,63A7,5236,5668,751F,4EA7,4F01,4E1A"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,51B7,5374,578B,5F0F"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,5CF0,503C,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029"))
            IsKnownEnergyParameterKey = True
        Case NormalizeLabel(U("8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570"))
            IsKnownEnergyParameterKey = True
    End Select
End Function

Private Function TryReadRawParameterValue( _
    ByVal ws As Worksheet, _
    ByVal key As String, _
    ByRef valueText As String) As Boolean

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim candidateLabel As String

    lastRow = MaxLong( _
        ws.Cells(ws.Rows.Count, 2).End(xlUp).Row, _
        ws.Cells(ws.Rows.Count, 15).End(xlUp).Row)

    For rowIndex = 1 To lastRow
        candidateLabel = SafeWorksheetCellText(ws.Cells(rowIndex, 2))
        If EnergyLabelsEquivalent(key, candidateLabel) Then
            valueText = SafeWorksheetCellText(ws.Cells(rowIndex, 8))
            If Len(valueText) = 0 Then valueText = DashValue()
            TryReadRawParameterValue = True
            Exit Function
        End If

        candidateLabel = SafeWorksheetCellText(ws.Cells(rowIndex, 15))
        If EnergyLabelsEquivalent(key, candidateLabel) Then
            valueText = SafeWorksheetCellText(ws.Cells(rowIndex, 22))
            If Len(valueText) = 0 Then valueText = DashValue()
            TryReadRawParameterValue = True
            Exit Function
        End If
    Next rowIndex
End Function

Private Function SafeTransformEnergySourceValue( _
    ByVal key As String, _
    ByVal valueText As String, _
    ByVal rawWs As Worksheet) As String

    On Error GoTo InvalidValue
    SafeTransformEnergySourceValue = _
        TransformEnergySourceValue(key, valueText, rawWs)
    If Len(SafeTransformEnergySourceValue) = 0 Then _
        SafeTransformEnergySourceValue = DashValue()
    Exit Function

InvalidValue:
    SafeTransformEnergySourceValue = DashValue()
End Function

Private Function TransformEnergySourceValue( _
    ByVal key As String, _
    ByVal valueText As String, _
    ByVal rawWs As Worksheet) As String

    Dim normalizedKey As String

    If Len(valueText) = 0 Then Exit Function
    If IsBlankLike(valueText) Then
        TransformEnergySourceValue = DashValue()
        Exit Function
    End If

    ' N/A is a declared business value, not a parsing separator. Preserve it
    ' before parameter-specific split/number logic can turn N/A into N or A.
    If IsDeclaredNotApplicableValue(valueText) Then
        TransformEnergySourceValue = CleanParameterInputText(valueText)
        Exit Function
    End If

    normalizedKey = NormalizeLabel(key)
    Select Case normalizedKey
        Case NormalizeLabel(U("9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029"))
            TransformEnergySourceValue = SafeNormalizeTirePressure(valueText)
        Case NormalizeLabel(U("53D8,901F,5668,578B,5F0F"))
            TransformEnergySourceValue = SplitValuePart(valueText, 1)
        Case NormalizeLabel(U("53D8,901F,5668,6863,4F4D,6570"))
            TransformEnergySourceValue = SplitValuePart(valueText, 2)
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029"))
            TransformEnergySourceValue = NumberBeforeMm(valueText)
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6"))
            TransformEnergySourceValue = _
                SizeAndShape(DimensionPartBeforeVolume(valueText), U("5706,67F1,5F62"))
        Case NormalizeLabel(U("50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029"))
            TransformEnergySourceValue = VolumePartFromDimension(valueText)
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,7684,5C3A,5BF8,0028,006D,006D,0029,3001,5F62,72B6"))
            TransformEnergySourceValue = SizeAndShape( _
                DimensionPartBeforeVolume(valueText), _
                RawParticleShape(rawWs))
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,7684,5BB9,79EF,0028,006D,004C,0029"))
            TransformEnergySourceValue = VolumePartFromDimension(valueText)
        Case NormalizeLabel(U("9897,7C92,6355,96C6,5668,5B89,88C5,4F4D,7F6E,8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029"))
            TransformEnergySourceValue = NumberBeforeMm(valueText)
        Case NormalizeLabel(U("662F,5426,5177,6709,884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD"))
            TransformEnergySourceValue = NormalizeYesNo(valueText)
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF"))
            TransformEnergySourceValue = SplitValuePart(valueText, 1)
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7"))
            TransformEnergySourceValue = SplitValuePart(valueText, 2)
        Case NormalizeLabel(U("50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029"))
            TransformEnergySourceValue = SplitValuePart(valueText, 1)
        Case NormalizeLabel(U("8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570"))
            TransformEnergySourceValue = NormalizeRoadLoadComposite(valueText)
        Case Else
            TransformEnergySourceValue = valueText
    End Select
End Function

Private Function ResolveEnergyParameter( _
    ByVal key As String, _
    ByVal ws As Worksheet, _
    ByRef mapped As Boolean) As String

    On Error GoTo InvalidValue

    Dim valueText As String
    Dim normalizedKey As String

    mapped = IsKnownEnergyParameterKey(key)
    If Not mapped Then
        ResolveEnergyParameter = DashValue()
        Exit Function
    End If

    normalizedKey = NormalizeLabel(key)

    Select Case normalizedKey
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029"))
            ResolveEnergyParameter = CombineRatedMotor(ws)
            Exit Function
        Case NormalizeLabel(U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,5CF0,503C,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029"))
            ResolveEnergyParameter = CombinePeakMotor(ws)
            Exit Function
        Case NormalizeLabel(U("8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570"))
            ResolveEnergyParameter = SafeReadRoadLoadText(ws)
            Exit Function
        Case NormalizeLabel(U("8FCE,98CE,9762,79EF,0028,006D,0032,0029")), _
             NormalizeLabel(U("6DF7,5408,52A8,529B,7535,52A8,6C7D,8F66,662F,5426,5141,8BB8,5916,63A5,5145,7535")), _
             NormalizeLabel(U("9897,7C92,6355,96C6,5668,8F7D,4F53,8D35,91D1,5C5E,603B,542B,91CF,548C,6BD4,4F8B,0028,0067,0029"))
            ResolveEnergyParameter = DashValue()
            Exit Function
    End Select

    If TryReadRawParameterValue(ws, key, valueText) Then
        ResolveEnergyParameter = SafeTransformEnergySourceValue(key, valueText, ws)
    Else
        ResolveEnergyParameter = DashValue()
    End If
    Exit Function

InvalidValue:
    ResolveEnergyParameter = DashValue()
End Function

Private Function SafeNormalizeTirePressure(ByVal valueText As String) As String
    On Error GoTo InvalidPressure
    If IsBlankLike(valueText) Then
        SafeNormalizeTirePressure = DashValue()
    Else
        SafeNormalizeTirePressure = NormalizeTirePressureForExport(valueText)
    End If
    Exit Function
InvalidPressure:
    SafeNormalizeTirePressure = DashValue()
End Function

Private Function SafeReadRoadLoadText(ByVal ws As Worksheet) As String
    On Error GoTo InvalidRoadLoad
    SafeReadRoadLoadText = ReadRoadLoadText(ws)
    Exit Function
InvalidRoadLoad:
    SafeReadRoadLoadText = DashValue()
End Function

Private Function NormalizeRoadLoadComposite(ByVal valueText As String) As String
    On Error GoTo InvalidComposite

    Dim normalizedText As String
    Dim parts As Variant
    Dim onePart As Variant
    Dim coefficientA As String
    Dim coefficientB As String
    Dim coefficientC As String
    Dim matches As Object

    If IsBlankLike(valueText) Then
        NormalizeRoadLoadComposite = DashValue()
        Exit Function
    End If

    normalizedText = NormalizeParameterParsingText(valueText)
    If InStr(1, LCase$(normalizedText), "f0=", vbBinaryCompare) > 0 And _
       InStr(1, LCase$(normalizedText), "f1=", vbBinaryCompare) > 0 And _
       InStr(1, LCase$(normalizedText), "f2=", vbBinaryCompare) > 0 Then
        NormalizeRoadLoadComposite = normalizedText
        Exit Function
    End If

    parts = Split(normalizedText, ";")
    For Each onePart In parts
        If Left$(LCase$(Trim$(CStr(onePart))), 1) = "a" Then
            coefficientA = RoadLoadCoefficientText(CStr(onePart))
        ElseIf Left$(LCase$(Trim$(CStr(onePart))), 1) = "b" Then
            coefficientB = RoadLoadCoefficientText(CStr(onePart))
        ElseIf Left$(LCase$(Trim$(CStr(onePart))), 1) = "c" Then
            coefficientC = RoadLoadCoefficientText(CStr(onePart))
        End If
    Next onePart

    If Len(coefficientA) = 0 Or Len(coefficientB) = 0 Or Len(coefficientC) = 0 Then
        Set matches = NumericMatches(normalizedText)
        If matches.Count >= 3 Then
            coefficientA = CStr(matches(0).Value)
            coefficientB = CStr(matches(1).Value)
            coefficientC = CStr(matches(2).Value)
        End If
    End If

    If Len(coefficientA) = 0 Or Len(coefficientB) = 0 Or Len(coefficientC) = 0 Then
        NormalizeRoadLoadComposite = DashValue()
    Else
        ' Preserve source decimal precision (for example 1.0320) because the
        ' report should not silently change a declared coefficient's display.
        NormalizeRoadLoadComposite = _
            "f0=" & coefficientA & " (N)," & _
            "f1=" & coefficientB & " (N/(km/h))," & _
            "f2=" & coefficientC & " (N/(km/h)^2)"
    End If
    Exit Function

InvalidComposite:
    NormalizeRoadLoadComposite = DashValue()
End Function

Private Function DimensionPartBeforeVolume(ByVal valueText As String) As String

    Dim normalizedText As String
    Dim separatorPosition As Long

    normalizedText = FlexibleSlashText(valueText)
    normalizedText = Replace(normalizedText, ",", "/")
    separatorPosition = InStrRev(normalizedText, "/")

    If separatorPosition > 0 Then
        DimensionPartBeforeVolume = Trim$(Left$(normalizedText, separatorPosition - 1))
    Else
        DimensionPartBeforeVolume = Trim$(normalizedText)
    End If

    If IsBlankLike(DimensionPartBeforeVolume) Then _
        DimensionPartBeforeVolume = DashValue()
End Function

Private Function VolumePartFromDimension(ByVal valueText As String) As String

    Dim normalizedText As String
    Dim separatorPosition As Long
    Dim resultText As String

    normalizedText = FlexibleSlashText(valueText)
    normalizedText = Replace(normalizedText, ",", "/")
    separatorPosition = InStrRev(normalizedText, "/")

    If separatorPosition > 0 Then
        resultText = Trim$(Mid$(normalizedText, separatorPosition + 1))
        resultText = Replace(resultText, "mL", vbNullString, 1, -1, vbTextCompare)
        resultText = Replace(resultText, "ml", vbNullString, 1, -1, vbTextCompare)
        resultText = Trim$(resultText)
    End If

    If IsBlankLike(resultText) Then resultText = DashValue()
    VolumePartFromDimension = resultText
End Function

Private Function RawParticleShape(ByVal ws As Worksheet) As String

    Dim valueText As String

    If TryReadRawParameterValue(ws, U("9897,7C92,6355,96C6,5668,7684,5C3A,5BF8,0028,006D,006D,0029,3001,5F62,72B6"), valueText) Then
        ' The alias above can return the combined size/volume field, not shape.
        valueText = vbNullString
    End If

    ' Read the dedicated shape label directly because it is not an output key.
    valueText = RawValueByExactLabel(ws, U("9897,7C92,6355,96C6,5668,5F62,72B6"))
    If IsBlankLike(valueText) Then valueText = U("5706,67F1,5F62")
    RawParticleShape = valueText
End Function

Private Function RawValueByExactLabel( _
    ByVal ws As Worksheet, _
    ByVal labelText As String) As String

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim normalizedLabel As String
    Dim candidateLabel As String

    normalizedLabel = NormalizeLabel(labelText)
    lastRow = MaxLong( _
        ws.Cells(ws.Rows.Count, 2).End(xlUp).Row, _
        ws.Cells(ws.Rows.Count, 15).End(xlUp).Row)

    For rowIndex = 1 To lastRow
        candidateLabel = NormalizeLabel( _
            SafeWorksheetCellText(ws.Cells(rowIndex, 2)))
        If candidateLabel = normalizedLabel Then
            RawValueByExactLabel = SafeWorksheetCellText(ws.Cells(rowIndex, 8))
            Exit Function
        End If

        candidateLabel = NormalizeLabel( _
            SafeWorksheetCellText(ws.Cells(rowIndex, 15)))
        If candidateLabel = normalizedLabel Then
            RawValueByExactLabel = SafeWorksheetCellText(ws.Cells(rowIndex, 22))
            Exit Function
        End If
    Next rowIndex
End Function

Private Function CellValue(ByVal ws As Worksheet, ByVal addressText As String) As String
    Dim v As Variant
    v = ws.Range(addressText).Value2
    If IsError(v) Then
        Err.Raise vbObjectError + 2110, , _
            U("53C2,6570,5355,5143,683C,5B58,5728,9519,8BEF,503C,FF1A") & _
            ws.Name & "!" & addressText
    Else
        ' All exported parameters pass through one conservative cleanup layer.
        ' It removes invisible whitespace without changing business text, units,
        ' visible punctuation or intentional line breaks. Parameter-specific
        ' parsers perform additional normalization only when they need it.
        CellValue = CleanParameterInputText(CStr(v))
        If IsBlankLike(CellValue) Then CellValue = DashValue()
    End If
End Function

Private Function CleanParameterInputText(ByVal valueText As String) As String

    Dim t As String

    t = valueText
    t = Replace(t, ChrW$(&HA0), " ")
    t = Replace(t, U("3000"), " ")
    t = Replace(t, vbTab, " ")

    Do While InStr(1, t, "  ", vbBinaryCompare) > 0
        t = Replace(t, "  ", " ")
    Loop

    CleanParameterInputText = Trim$(t)
End Function

Private Function NormalizeParameterParsingText(ByVal valueText As String) As String

    Dim t As String
    Dim resultText As String
    Dim i As Long
    Dim codePoint As Long
    Dim oneChar As String

    ' Preserve structural line breaks as separators before the general cleanup.
    t = Replace(valueText, vbCrLf, ";")
    t = Replace(t, vbCr, ";")
    t = Replace(t, vbLf, ";")
    t = Replace(t, vbTab, " ")
    t = Replace(t, ChrW$(&HA0), " ")
    t = Replace(t, U("3000"), " ")

    ' Remove invisible formatting characters that can survive Word/Excel copy
    ' operations and make visually identical labels compare as different text.
    t = Replace(t, ChrW$(&H200B), vbNullString)
    t = Replace(t, ChrW$(&H200C), vbNullString)
    t = Replace(t, ChrW$(&H200D), vbNullString)
    t = Replace(t, ChrW$(&H2060), vbNullString)
    t = Replace(t, ChrW$(&HFEFF), vbNullString)
    t = Replace(t, ChrW$(&HAD), vbNullString)

    ' Convert full-width ASCII (digits, letters and common punctuation) to
    ' half-width explicitly. This avoids locale-dependent StrConv(vbNarrow).
    For i = 1 To Len(t)
        oneChar = Mid$(t, i, 1)
        codePoint = AscW(oneChar)
        If codePoint < 0 Then codePoint = codePoint + 65536

        ' Without the Long type suffix VBA treats &HFF01/&HFF5E as signed
        ' 16-bit values. codePoint is normalized to a positive Long above,
        ' so full-width ASCII (for example, （ and ）) would never match.
        If codePoint >= &HFF01& And codePoint <= &HFF5E& Then
            resultText = resultText & ChrW$(codePoint - &HFEE0&)
        Else
            resultText = resultText & oneChar
        End If
    Next i

    resultText = Replace(resultText, U("3001"), ",")

    Do While InStr(1, resultText, "  ", vbBinaryCompare) > 0
        resultText = Replace(resultText, "  ", " ")
    Loop

    NormalizeParameterParsingText = Trim$(resultText)
End Function

Private Function NumericMatches(ByVal valueText As String) As Object

    Static regex As Object

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "[-+]?[0-9]*[.]?[0-9]+([Ee][-+]?[0-9]+)?"
        regex.IgnoreCase = True
        regex.Global = True
    End If

    Set NumericMatches = regex.Execute(NormalizeParameterParsingText(valueText))
End Function

Private Function FirstNumericText(ByVal valueText As String) As String

    Dim matches As Object

    Set matches = NumericMatches(valueText)
    If matches.Count > 0 Then FirstNumericText = CStr(matches(0).Value)
End Function

Private Function LastNumericText(ByVal valueText As String) As String

    Dim matches As Object

    Set matches = NumericMatches(valueText)
    If matches.Count > 0 Then LastNumericText = CStr(matches(matches.Count - 1).Value)
End Function

Private Function FormatInvariantNumber(ByVal numericValue As Double, ByVal formatMask As String) As String

    Dim resultText As String
    Dim decimalSeparator As String

    resultText = Format$(numericValue, formatMask)
    decimalSeparator = Application.International(xlDecimalSeparator)
    If decimalSeparator <> "." Then
        resultText = Replace(resultText, decimalSeparator, ".")
    End If

    FormatInvariantNumber = resultText
End Function

' PERF: DashValue is called for every unmapped row, so it is decoded once.
Private Function DashValue() As String
    Static cachedValue As String
    If Len(cachedValue) = 0 Then cachedValue = U("2014,2014")
    DashValue = cachedValue
End Function

Private Function IsBlankLike(ByVal valueText As String) As Boolean
    IsBlankLike = IsExplicitDashValue(valueText) Or _
                  IsWeakPlaceholderValue(valueText)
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
    Dim resultText As String
    Dim globalUnitHint As String
    Dim i As Long

    normalizedText = NormalizeParameterParsingText(valueText)
    normalizedText = Replace(normalizedText, ";", ",")

    Do While InStr(1, normalizedText, ",,", vbBinaryCompare) > 0
        normalizedText = Replace(normalizedText, ",,", ",")
    Loop

    normalizedText = Trim$(normalizedText)
    If normalizedText = vbNullString Then
        RaisePressureNotRecognized valueText
    End If

    globalUnitHint = PressureUnitHint(normalizedText)
    pressureParts = Split(normalizedText, ",")

    For i = LBound(pressureParts) To UBound(pressureParts)
        pressurePart = Trim$(CStr(pressureParts(i)))
        If pressurePart = vbNullString Then
            RaisePressureNotRecognized valueText
        End If

        pressurePart = NormalizePressureSegmentToMpa( _
            pressurePart, valueText, globalUnitHint)

        If resultText <> vbNullString Then resultText = resultText & ","
        resultText = resultText & pressurePart
    Next i

    KpaToMpa = resultText
End Function

Private Function NormalizePressureSegmentToMpa( _
    ByVal pressurePart As String, _
    ByVal originalValueText As String, _
    ByVal globalUnitHint As String) As String

    Dim normalizedPart As String
    Dim partUnitHint As String
    Dim unitHint As String
    Dim labelPrefix As String
    Dim numericZone As String
    Dim resultText As String
    Dim tokenText As String
    Dim localUnit As String
    Dim colonPosition As Long
    Dim i As Long
    Dim nextPosition As Long
    Dim unitNextPosition As Long
    Dim foundNumber As Boolean
    Dim oneChar As String

    normalizedPart = NormalizeParameterParsingText(pressurePart)
    If normalizedPart = vbNullString Then
        RaisePressureNotRecognized originalValueText
    End If

    ' If a label explicitly ends with a colon, never interpret digits in the
    ' label itself as tyre pressure. Example: "axle1:250/250".
    colonPosition = InStrRev(normalizedPart, ":", -1, vbBinaryCompare)
    If colonPosition > 0 Then
        labelPrefix = Left$(normalizedPart, colonPosition)
        numericZone = Mid$(normalizedPart, colonPosition + 1)
    Else
        numericZone = normalizedPart
    End If

    numericZone = Trim$(numericZone)
    If numericZone = vbNullString Then
        RaisePressureNotRecognized originalValueText
    End If

    partUnitHint = PressureUnitHint(normalizedPart)
    If partUnitHint <> vbNullString Then
        unitHint = partUnitHint
    Else
        unitHint = globalUnitHint
    End If

    i = 1
    Do While i <= Len(numericZone)
        oneChar = Mid$(numericZone, i, 1)

        If IsPressureNumberStart(numericZone, i) Then
            tokenText = ReadPressureNumberToken(numericZone, i, nextPosition)
            If tokenText = vbNullString Or nextPosition <= i Then
                RaisePressureNotRecognized originalValueText
            End If

            localUnit = PressureUnitAfterNumber( _
                numericZone, nextPosition, unitNextPosition)
            If localUnit = vbNullString Then localUnit = unitHint

            resultText = resultText & PressureNumericToMpa( _
                tokenText, localUnit, originalValueText)
            foundNumber = True

            If unitNextPosition > nextPosition Then
                i = unitNextPosition
            Else
                i = nextPosition
            End If
        Else
            resultText = resultText & oneChar
            i = i + 1
        End If
    Loop

    If Not foundNumber Then
        RaisePressureNotRecognized originalValueText
    End If

    resultText = labelPrefix & resultText
    resultText = Replace(resultText, "mpa", vbNullString, 1, -1, vbTextCompare)
    resultText = Replace(resultText, "kpa", vbNullString, 1, -1, vbTextCompare)
    resultText = Replace(resultText, "bar", vbNullString, 1, -1, vbTextCompare)
    resultText = Replace(resultText, "psi", vbNullString, 1, -1, vbTextCompare)
    resultText = Replace(resultText, "pa", vbNullString, 1, -1, vbTextCompare)
    resultText = CleanPressureOutput(resultText)
    resultText = EnsurePressureLabelSeparator(resultText)

    If Trim$(resultText) = vbNullString Then
        RaisePressureNotRecognized originalValueText
    End If

    NormalizePressureSegmentToMpa = resultText
End Function

Private Function IsPressureNumberStart( _
    ByVal valueText As String, _
    ByVal position As Long) As Boolean

    Dim oneChar As String
    Dim nextChar As String

    If position < 1 Or position > Len(valueText) Then Exit Function

    oneChar = Mid$(valueText, position, 1)
    If oneChar >= "0" And oneChar <= "9" Then
        IsPressureNumberStart = True
        Exit Function
    End If

    If oneChar = "." Then
        If position < Len(valueText) Then
            nextChar = Mid$(valueText, position + 1, 1)
            IsPressureNumberStart = (nextChar >= "0" And nextChar <= "9")
        End If
        Exit Function
    End If

    If oneChar = "+" Or oneChar = "-" Then
        If position < Len(valueText) Then
            nextChar = Mid$(valueText, position + 1, 1)
            IsPressureNumberStart = _
                (nextChar >= "0" And nextChar <= "9") Or nextChar = "."
        End If
    End If
End Function

Private Function ReadPressureNumberToken( _
    ByVal valueText As String, _
    ByVal startPosition As Long, _
    ByRef nextPosition As Long) As String

    Dim p As Long
    Dim exponentStart As Long
    Dim hasDigit As Boolean
    Dim hasExponentDigit As Boolean
    Dim oneChar As String

    p = startPosition
    If p > Len(valueText) Then Exit Function

    oneChar = Mid$(valueText, p, 1)
    If oneChar = "+" Or oneChar = "-" Then p = p + 1

    Do While p <= Len(valueText)
        oneChar = Mid$(valueText, p, 1)
        If oneChar >= "0" And oneChar <= "9" Then
            hasDigit = True
            p = p + 1
        Else
            Exit Do
        End If
    Loop

    If p <= Len(valueText) And Mid$(valueText, p, 1) = "." Then
        p = p + 1
        Do While p <= Len(valueText)
            oneChar = Mid$(valueText, p, 1)
            If oneChar >= "0" And oneChar <= "9" Then
                hasDigit = True
                p = p + 1
            Else
                Exit Do
            End If
        Loop
    End If

    If Not hasDigit Then Exit Function

    If p <= Len(valueText) Then
        oneChar = Mid$(valueText, p, 1)
        If oneChar = "e" Or oneChar = "E" Then
            exponentStart = p
            p = p + 1
            If p <= Len(valueText) Then
                oneChar = Mid$(valueText, p, 1)
                If oneChar = "+" Or oneChar = "-" Then p = p + 1
            End If

            Do While p <= Len(valueText)
                oneChar = Mid$(valueText, p, 1)
                If oneChar >= "0" And oneChar <= "9" Then
                    hasExponentDigit = True
                    p = p + 1
                Else
                    Exit Do
                End If
            Loop

            If Not hasExponentDigit Then p = exponentStart
        End If
    End If

    ReadPressureNumberToken = Mid$(valueText, startPosition, p - startPosition)
    nextPosition = p
End Function

Private Function PressureUnitAfterNumber( _
    ByVal valueText As String, _
    ByVal startPosition As Long, _
    ByRef nextPosition As Long) As String

    Dim p As Long
    Dim tailText As String

    p = startPosition
    Do While p <= Len(valueText) And Mid$(valueText, p, 1) = " "
        p = p + 1
    Loop

    tailText = LCase$(Mid$(valueText, p))
    If Left$(tailText, 3) = "mpa" Then
        PressureUnitAfterNumber = "mpa"
        nextPosition = p + 3
    ElseIf Left$(tailText, 3) = "kpa" Then
        PressureUnitAfterNumber = "kpa"
        nextPosition = p + 3
    ElseIf Left$(tailText, 3) = "bar" Then
        PressureUnitAfterNumber = "bar"
        nextPosition = p + 3
    ElseIf Left$(tailText, 3) = "psi" Then
        PressureUnitAfterNumber = "psi"
        nextPosition = p + 3
    ElseIf Left$(tailText, 2) = "pa" Then
        PressureUnitAfterNumber = "pa"
        nextPosition = p + 2
    Else
        nextPosition = startPosition
    End If
End Function

Private Function PressureUnitHint(ByVal valueText As String) As String

    Dim normalizedText As String
    Dim paCheckText As String
    Dim unitCount As Long
    Dim detectedUnit As String

    normalizedText = LCase$(NormalizeParameterParsingText(valueText))

    If InStr(1, normalizedText, "mpa", vbTextCompare) > 0 Then
        unitCount = unitCount + 1
        detectedUnit = "mpa"
    End If
    If InStr(1, normalizedText, "kpa", vbTextCompare) > 0 Then
        unitCount = unitCount + 1
        detectedUnit = "kpa"
    End If
    If InStr(1, normalizedText, "bar", vbTextCompare) > 0 Then
        unitCount = unitCount + 1
        detectedUnit = "bar"
    End If
    If InStr(1, normalizedText, "psi", vbTextCompare) > 0 Then
        unitCount = unitCount + 1
        detectedUnit = "psi"
    End If

    paCheckText = Replace(normalizedText, "mpa", vbNullString, 1, -1, vbTextCompare)
    paCheckText = Replace(paCheckText, "kpa", vbNullString, 1, -1, vbTextCompare)
    If InStr(1, paCheckText, "pa", vbTextCompare) > 0 Then
        unitCount = unitCount + 1
        detectedUnit = "pa"
    End If

    If unitCount = 1 Then PressureUnitHint = detectedUnit
End Function

Private Function PressureNumericToMpa( _
    ByVal numericText As String, _
    ByVal unitHint As String, _
    ByVal originalValueText As String) As String

    Dim numericValue As Double

    numericText = Trim$(numericText)
    If numericText = vbNullString Then
        RaisePressureNotRecognized originalValueText
    End If

    ' Val uses a period as the decimal separator independent of Windows locale.
    numericValue = Val(numericText)

    If numericValue <= 0# Or numericValue > 5000000# Then
        Err.Raise vbObjectError + 2112, , _
            U("538B,529B,503C,8D85,51FA,5408,7406,8303,56F4,FF1A") & originalValueText
    End If

    Select Case LCase$(Trim$(unitHint))
        Case "mpa"
            ' Already MPa.
        Case "kpa"
            numericValue = numericValue / 1000#
        Case "pa"
            numericValue = numericValue / 1000000#
        Case "bar"
            numericValue = numericValue / 10#
        Case "psi"
            numericValue = numericValue * 0.006894757293168#
        Case Else
            ' Backward-compatible heuristic: normal tyre pressures expressed in
            ' MPa are <= 5, while values >= 20 are interpreted as kPa.
            If numericValue <= 5# Then
                ' Already MPa.
            ElseIf numericValue >= 20# Then
                numericValue = numericValue / 1000#
            Else
                Err.Raise vbObjectError + 2113, , _
                    U("538B,529B,503C,5355,4F4D,4E0D,660E,786E,FF0C,8BF7,5728,53C2,6570,8868,4E2D,660E,786E,004D,0050,0061,002F,006B,0050,0061,002F,0062,0061,0072,002F,0070,0073,0069,002F,0050,0061,3002")
            End If
    End Select

    If numericValue <= 0# Or numericValue > 5# Then
        Err.Raise vbObjectError + 2112, , _
            U("538B,529B,503C,8D85,51FA,5408,7406,8303,56F4,FF1A") & originalValueText
    End If

    PressureNumericToMpa = FormatInvariantNumber(numericValue, "0.###")
End Function

Private Function CleanPressureOutput(ByVal valueText As String) As String

    Dim t As String

    t = Trim$(valueText)
    t = Replace(t, " :", ":")
    t = Replace(t, ": ", ":")
    t = Replace(t, " /", "/")
    t = Replace(t, "/ ", "/")
    t = Replace(t, " ,", ",")
    t = Replace(t, ", ", ",")

    Do While InStr(1, t, "  ", vbBinaryCompare) > 0
        t = Replace(t, "  ", " ")
    Loop

    CleanPressureOutput = Trim$(t)
End Function

Private Function EnsurePressureLabelSeparator(ByVal valueText As String) As String

    Static regex As Object
    Dim matches As Object
    Dim firstNumber As Object
    Dim prefixText As String
    Dim suffixText As String
    Dim lastPrefixChar As String

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "[-+]?[0-9]*[.]?[0-9]+([Ee][-+]?[0-9]+)?"
        regex.IgnoreCase = True
        regex.Global = False
    End If

    Set matches = regex.Execute(valueText)
    If matches.Count = 0 Then
        EnsurePressureLabelSeparator = valueText
        Exit Function
    End If

    Set firstNumber = matches(0)
    If firstNumber.FirstIndex = 0 Then
        EnsurePressureLabelSeparator = valueText
        Exit Function
    End If

    prefixText = RTrim$(Left$(valueText, firstNumber.FirstIndex))
    suffixText = Mid$(valueText, firstNumber.FirstIndex + 1)
    If prefixText = vbNullString Then
        EnsurePressureLabelSeparator = valueText
        Exit Function
    End If

    lastPrefixChar = Right$(prefixText, 1)
    If lastPrefixChar = ":" Or lastPrefixChar = "=" Or _
       lastPrefixChar = "/" Or lastPrefixChar = "(" Then
        EnsurePressureLabelSeparator = prefixText & suffixText
    Else
        EnsurePressureLabelSeparator = prefixText & ":" & suffixText
    End If
End Function

Private Sub RaisePressureNotRecognized(ByVal valueText As String)

    Err.Raise vbObjectError + 2111, , _
        U("538B,529B,503C,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5,53C2,6570,53CA,5355,4F4D,FF1A") & valueText
End Sub

Public Function ResolveEnergyParameterPairForTest( _
    ByVal rawWs As Worksheet, _
    ByVal tableWs As Worksheet, _
    ByVal labelText As String, _
    ByVal returnCheckValue As Boolean) As String

    Dim enterpriseText As String
    Dim checkText As String
    Dim mapped As Boolean

    ResolveEnergyParameterPair _
        NormalizeLabel(StripTrailingWordTemplateFieldCode(labelText)), _
        rawWs, tableWs, _
        enterpriseText, checkText, mapped

    If Not mapped Then
        ResolveEnergyParameterPairForTest = DashValue()
    ElseIf returnCheckValue Then
        ResolveEnergyParameterPairForTest = checkText
    Else
        ResolveEnergyParameterPairForTest = enterpriseText
    End If
End Function

Public Function NormalizeTirePressureForExport( _
    ByVal valueText As String) As String

    NormalizeTirePressureForExport = KpaToMpa(valueText)
End Function

Private Function FlexibleSlashText(ByVal valueText As String) As String

    Dim normalized As String

    normalized = NormalizeParameterParsingText(valueText)
    normalized = Replace(normalized, "\", "/")
    normalized = Replace(normalized, ";", "/")
    normalized = Replace(normalized, "|", "/")

    Do While InStr(1, normalized, "//", vbBinaryCompare) > 0
        normalized = Replace(normalized, "//", "/")
    Loop

    FlexibleSlashText = normalized
End Function

Private Function SplitValuePart(ByVal valueText As String, ByVal partIndex As Long) As String
    Dim normalized As String
    Dim parts As Variant

    normalized = FlexibleSlashText(valueText)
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
    Dim normalized As String
    Dim numericText As String

    normalized = NormalizeParameterParsingText(valueText)

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "([-+]?[0-9]*[.]?[0-9]+([Ee][-+]?[0-9]+)?)[ ]*mm"
        regex.IgnoreCase = True
        regex.Global = False
    End If

    Set matches = regex.Execute(normalized)
    If matches.Count > 0 Then
        NumberBeforeMm = CStr(matches(0).SubMatches(0))
        Exit Function
    End If

    numericText = FirstNumericText(normalized)
    If numericText <> vbNullString Then
        NumberBeforeMm = numericText
    Else
        NumberBeforeMm = CleanParameterInputText(valueText)
    End If
End Function

Private Function ValueAfterSlash(ByVal valueText As String) As String
    Dim parts As Variant
    Dim resultText As String

    parts = Split(FlexibleSlashText(valueText), "/")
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

    normalized = NormalizeParameterParsingText(valueText)
    normalized = Replace(normalized, "\", "/")
    normalized = Replace(normalized, ";", "/")
    normalized = Replace(normalized, ",", "/")
    normalized = Replace(normalized, "|", "/")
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

    Dim powerSpeed As Object
    Dim torqueParts As Object
    Dim powerSpeedText As String
    Dim torqueText As String
    Dim motorCount As Long
    Dim i As Long
    Dim resultText As String

    powerSpeedText = RatedMotorPowerSpeedText(ws)
    torqueText = MotorTorqueText(ws)
    Set powerSpeed = NumericMatches(powerSpeedText)
    Set torqueParts = NumericMatches(torqueText)

    motorCount = powerSpeed.Count \ 2

    For i = 0 To motorCount - 1
        If resultText <> vbNullString Then resultText = resultText & U("FF1B")
        resultText = resultText & CStr(powerSpeed(i * 2).Value) & "/" & _
            CStr(powerSpeed(i * 2 + 1).Value) & "/" & _
            NumericMatchTextOrDash(torqueParts, i)
    Next i

    If resultText = vbNullString Then resultText = DashValue()
    CombineRatedMotor = resultText
End Function

Private Function NumericMatchTextOrDash(ByVal matches As Object, ByVal indexValue As Long) As String

    If matches Is Nothing Then
        NumericMatchTextOrDash = DashValue()
    ElseIf indexValue >= 0 And indexValue < matches.Count Then
        NumericMatchTextOrDash = CStr(matches(indexValue).Value)
    Else
        NumericMatchTextOrDash = DashValue()
    End If
End Function

Public Function ReadRatedMotorCombination(ByVal ws As Worksheet) As String

    ValidateRequiredEnergyParameters ws
    ReadRatedMotorCombination = CombineRatedMotor(ws)
End Function

Private Sub ValidateRequiredEnergyParameters(ByVal ws As Worksheet)

    Dim powerSpeed As Object
    Dim torqueParts As Object
    Dim powerSpeedText As String
    Dim torqueText As String

    powerSpeedText = RatedMotorPowerSpeedText(ws)
    torqueText = MotorTorqueText(ws)
    If IsBlankLike(powerSpeedText) Or IsBlankLike(torqueText) Then
        Err.Raise vbObjectError + 2105, "ValidateRequiredEnergyParameters", _
            modEmissionReportCore.DecodeUnicodeText( _
                "989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C,8F6C,77E9,4E3A,5FC5,586B,9879,3002")
    End If

    Set powerSpeed = NumericMatches(powerSpeedText)
    Set torqueParts = NumericMatches(torqueText)

    If powerSpeed.Count = 0 Or powerSpeed.Count Mod 2 <> 0 Or _
       torqueParts.Count <> powerSpeed.Count \ 2 Then

        Err.Raise vbObjectError + 2106, "ValidateRequiredEnergyParameters", _
            modEmissionReportCore.DecodeUnicodeText( _
                "989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C,8F6C,77E9,5FC5,987B,6784,6210,5B8C,6574,53C2,6570,7EC4,3002")
    End If
End Sub

Private Function CombinePeakMotor(ByVal ws As Worksheet) As String

    Dim powerText As String
    Dim speedText As String
    Dim torqueText As String
    Dim powerParts As Object
    Dim speedParts As Object
    Dim torqueParts As Object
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

    Set powerParts = NumericMatches(powerText)
    Set speedParts = NumericMatches(speedText)
    Set torqueParts = NumericMatches(torqueText)

    itemCount = MaxLong(powerParts.Count, _
        MaxLong(speedParts.Count, torqueParts.Count))

    For i = 0 To itemCount - 1
        If resultText <> vbNullString Then resultText = resultText & U("FF1B")
        resultText = resultText & NumericMatchTextOrDash(powerParts, i) & "/" & _
            NumericMatchTextOrDash(speedParts, i) & "/" & _
            NumericMatchTextOrDash(torqueParts, i)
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

    Static prefixRegex As Object
    Dim normalizedText As String
    Dim candidateText As String
    Dim numericText As String
    Dim separatorPosition As Long
    Dim equalsPosition As Long

    normalizedText = NormalizeParameterParsingText(valueText)
    candidateText = normalizedText

    separatorPosition = InStrRev(normalizedText, ":")
    equalsPosition = InStrRev(normalizedText, "=")
    If equalsPosition > separatorPosition Then separatorPosition = equalsPosition

    If separatorPosition > 0 Then
        candidateText = Trim$(Mid$(normalizedText, separatorPosition + 1))
    Else
        ' Tolerate common row prefixes such as "1.A 90.75 N" without
        ' accidentally reading the prefix number as the coefficient.
        If prefixRegex Is Nothing Then
            Set prefixRegex = CreateObject("VBScript.RegExp")
            prefixRegex.Pattern = "^[ ]*([0-9]+[.][A-Za-z]|[fF][0-9]+)[ ]*"
            prefixRegex.IgnoreCase = True
            prefixRegex.Global = False
        End If
        candidateText = prefixRegex.Replace(candidateText, vbNullString)
    End If

    ' Use the first number in the value portion so a unit exponent such as
    ' (km/h)^2 can never be mistaken for the road-load coefficient.
    numericText = FirstNumericText(candidateText)

    If numericText = vbNullString Then
        Err.Raise vbObjectError + 2115, "RoadLoadCoefficientText", _
            U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5,53C2,6570,503C,FF1A") & _
            valueText
    End If

    ' FirstNumericText already returns an invariant numeric token. Keep its
    ' decimal precision rather than normalizing away meaningful trailing zeros.
    RoadLoadCoefficientText = numericText
End Function

Private Function FormatNumberText(ByVal valueText As String) As String

    Dim normalizedText As String

    normalizedText = NormalizeParameterParsingText(valueText)
    If FirstNumericText(normalizedText) = normalizedText Then
        FormatNumberText = FormatInvariantNumber(Val(normalizedText), "0.######")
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

    t = NormalizeParameterParsingText(valueText)
    t = Replace(t, " ", vbNullString)
    t = Replace(t, "*", vbNullString)
    t = Replace(t, ";", vbNullString)
    NormalizeLabel = UCase$(Trim$(t))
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
    CleanWordLabelText = StripTrailingWordTemplateFieldCode( _
        CleanWordCellText(CStr(labelRange.Text)))
End Function

' Some Word templates render their internal form-field identifiers as ordinary
' label text (for example, "QC0011" or "AHB0272"). They are not business
' names and must not prevent the visible label from matching its Excel source.
Private Function StripTrailingWordTemplateFieldCode( _
    ByVal valueText As String) As String

    Static codeRegex As Object
    Dim cleanedText As String

    cleanedText = NormalizeParameterParsingText(valueText)
    cleanedText = Replace(cleanedText, "*", vbNullString)
    cleanedText = Trim$(cleanedText)

    If codeRegex Is Nothing Then
        Set codeRegex = CreateObject("VBScript.RegExp")
        codeRegex.Pattern = _
            "[ ]*(?:(?:QA|QB|QC|QD|QH|AHB)[0-9]+(?:[,/][A-Z0-9]+)*|AFDJPL|ALCBDS|AVIN)$"
        codeRegex.IgnoreCase = True
        codeRegex.Global = False
    End If

    StripTrailingWordTemplateFieldCode = _
        Trim$(codeRegex.Replace(cleanedText, vbNullString))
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
