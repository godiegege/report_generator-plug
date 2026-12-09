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
Private Const WD_COLOR_RED As Long = 255
Private Const WD_COLOR_AUTOMATIC As Long = -16777216
Private Const WD_COLOR_UNDEFINED As Long = 9999999
Private Const MAX_OUTPUT_BASE_LENGTH As Long = 80

Private mPendingErrorValueText As String
Private mParamCacheWs As Worksheet
Private mParamCacheValues As Variant
Private mParamCacheLastRow As Long
Private mParamCacheLastCol As Long
Private mParamCacheColLabels As Object
Private mParamCacheRoadLoadRow As Long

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
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & _
            "'!modEnergyParameterExport.GenerateEnergyParameterDocument"
        .PrintObject = False
        .Placement = xlFreeFloating
    End With
    modEmissionReportCore.ApplySettingsActionButtonTextStyle btn
    ws.Columns("H:J").ColumnWidth = 12
End Sub

Private Sub EnsureEnergyParameterButtonIfMissing()
    Dim ws As Worksheet
    Dim existingBtn As Object

    If Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)

    On Error Resume Next
    Set existingBtn = ws.Buttons(BUTTON_NAME)
    On Error GoTo 0

    If existingBtn Is Nothing Then EnsureEnergyParameterButton
End Sub

Public Sub GenerateEnergyParameterDocument()

    Dim ws As Worksheet
    Dim templatePath As String
    Dim outputPath As String
    Dim exportResult As Object
    Dim messageText As String
    Dim maintenanceWarning As String
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo ErrorHandler
    EnsureChineseEnergySheetNames

    If ThisWorkbook.Path = vbNullString Then
        MsgBox U("8BF7,5148,4FDD,5B58,5F53,524D,0058,004C,0053,004D,6587,4EF6,3002"), vbExclamation
        Exit Sub
    End If

    If Not WorksheetExists(ThisWorkbook, U("53C2,6570")) Then
        MsgBox U("5F53,524D,5DE5,4F5C,7C3F,4E2D,6CA1,6709,627E,5230,201C,53C2,6570,201D," & _
                 "5DE5,4F5C,8868,3002"), vbCritical
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets(U("53C2,6570"))

    templatePath = ResolveTemplatePath()
    If templatePath = vbNullString Then Exit Sub

    outputPath = BuildOutputPath(ws)

    Set exportResult = ExportEnergyParameterDocument( _
        ws, templatePath, outputPath, True)

    maintenanceWarning = CStr(exportResult("MaintenanceWarning"))

    On Error Resume Next
    SaveTemplatePath templatePath
    If Err.Number <> 0 Then
        AppendLine maintenanceWarning, _
            U("6A21,677F,8DEF,5F84,4FDD,5B58,5931,8D25,FF1A") & Err.Description
        Err.Clear
    End If
    EnsureEnergyParameterButtonIfMissing
    If Err.Number <> 0 Then
        AppendLine maintenanceWarning, _
            U("529F,80FD,6309,94AE,7EF4,62A4,5931,8D25,FF1A") & Err.Description
        Err.Clear
    End If
    On Error GoTo 0

    messageText = BuildExportSummaryMessage(exportResult, maintenanceWarning)
    MsgBox messageText, vbInformation, U("80FD,8017,53C2,6570,5BFC,51FA")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description
    MsgBox U("751F,6210,80FD,8017,53C2,6570,8868,5931,8D25,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText, vbCritical
End Sub

Public Function ExportEnergyParameterDocument( _
    ByVal ws As Worksheet, _
    ByVal templatePath As String, _
    ByVal outputPath As String, _
    Optional ByVal keepOpenForReview As Boolean = False) As Object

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
    Dim highlightRed As Boolean
    Dim issueText As String
    Dim mapped As Boolean
    Dim tableTouched As Boolean
    Dim skipThirdColumn As Boolean
    Dim filledCount As Long
    Dim missingCount As Long
    Dim missingList As String
    Dim errorCount As Long
    Dim errorList As String
    Dim cellWriteWarning As String
    Dim structureErrorCount As Long
    Dim structureErrorList As String
    Dim createdWord As Boolean
    Dim originalColumnWidths As Variant
    Dim parameterLabel As String
    Dim remarkLabel As String
    Dim oldWordDisplayAlerts As Variant
    Dim oldWordScreenUpdating As Variant
    Dim wordStateCaptured As Boolean
    Dim oldWordPagination As Variant
    Dim oldWordCheckSpelling As Variant
    Dim oldWordCheckGrammar As Variant
    Dim wordOptionsCaptured As Boolean
    Dim docHasContentControls As Boolean
    Dim docFieldCount As Long
    Dim docHasFields As Boolean
    Dim totalTableFieldsVisited As Long
    Dim tableFieldCount As Long
    Dim tableFieldsHiddenOk As Boolean
    Dim tableCanSkipCol2Write As Boolean
    Dim docHasNonFormTextBodyFields As Boolean
    Dim fieldsPreHidden As Boolean
    Dim tableFieldHiddenCount As Long
    Dim tableHasNonFormText As Boolean
    Dim col1Cells As Object
    Dim col2Cells As Object
    Dim col3Cells As Object
    Dim col1Texts As Object
    Dim col2Texts As Object
    Dim col3Texts As Object
    Dim tableIndexed As Boolean
    Dim tableIsRectangular As Boolean
    Dim tableLazyCells As Boolean
    Dim tableUniformColor As Long
    Dim tableKnownNonRed As Boolean
    Dim hasBulkTexts As Boolean
    Dim hasKnownCol2Text As Boolean
    Dim knownCol2Text As String
    Dim col2WriteOk As Boolean
    Dim cleanCol2Candidate As String
    Dim col3BlankFast As Boolean
    Dim failureNumber As Long
    Dim failureText As String
    Dim restoreFailureText As String
    Dim maintenanceWarning As String
    Dim originalWordProtectionType As Long
    Dim wordProtectionPassword As String
    Dim wordProtectionRemoved As Boolean
    Dim excelState As Object
    Dim tempTemplatePath As String
    Dim result As Object

    On Error GoTo ErrorHandler
    Set excelState = modOfficeSafety.CaptureExcelState()
    BeginParameterSheetCache ws

    Application.ScreenUpdating = False
    Application.StatusBar = U("6B63,5728,751F,6210,80FD,8017,53C2,6570,8868,2026,2026")

    tempTemplatePath = CreateStagingTemplateCopy(templatePath, outputPath)

    On Error Resume Next
    Set wordApp = GetObject(, "Word.Application")
    If Not wordApp Is Nothing Then
        Dim docCountProbe As Long
        docCountProbe = CLng(wordApp.Documents.Count)
        If Err.Number <> 0 Then Set wordApp = Nothing
    End If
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
    wordApp.DisplayAlerts = 0
    wordApp.ScreenUpdating = False
    Err.Clear
    oldWordPagination = wordApp.Options.Pagination
    If Err.Number = 0 Then oldWordCheckSpelling = wordApp.Options.CheckSpellingAsYouType
    If Err.Number = 0 Then oldWordCheckGrammar = wordApp.Options.CheckGrammarAsYouType
    wordOptionsCaptured = (Err.Number = 0)
    Err.Clear
    If wordOptionsCaptured Then
        wordApp.Options.Pagination = False
        wordApp.Options.CheckSpellingAsYouType = False
        wordApp.Options.CheckGrammarAsYouType = False
        Err.Clear
    End If
    On Error GoTo ErrorHandler

    Set wordDoc = modOfficeSafety.OpenWordDocumentSafely(wordApp, tempTemplatePath)

    PrepareWordDocumentForEditing _
        wordDoc, _
        originalWordProtectionType, _
        wordProtectionPassword, _
        wordProtectionRemoved

    docHasContentControls = DocumentHasContentControls(wordDoc)
    docFieldCount = GetDocumentFieldCount(wordDoc)
    docHasFields = (docFieldCount <> 0)
    totalTableFieldsVisited = 0
    docHasNonFormTextBodyFields = False
    fieldsPreHidden = True

    parameterLabel = U("53C2,6570")
    remarkLabel = U("5907,6CE8")

    For Each tbl In wordDoc.Tables
        tableTouched = False
        tableIsRectangular = False
        tableLazyCells = False
        tableUniformColor = WD_COLOR_UNDEFINED
        tableKnownNonRed = False
        originalColumnWidths = Empty
        Set col1Cells = Nothing
        Set col2Cells = Nothing
        Set col3Cells = Nothing
        Set col1Texts = Nothing
        Set col2Texts = Nothing
        Set col3Texts = Nothing
        hasBulkTexts = False
        tableFieldHiddenCount = 0
        tableFieldCount = 0
        tableHasNonFormText = False
        tableFieldsHiddenOk = False

        tableIndexed = IndexWordTableFast( _
            tbl, docHasFields, col1Cells, col2Cells, col3Cells, _
            col1Texts, col2Texts, col3Texts, rowCount, hasBulkTexts, _
            tableFieldHiddenCount, tableHasNonFormText, tableFieldCount, _
            tableFieldsHiddenOk, tableIsRectangular, tableLazyCells)

        totalTableFieldsVisited = totalTableFieldsVisited + tableFieldCount
        If tableHasNonFormText Then docHasNonFormTextBodyFields = True
        If Not tableFieldsHiddenOk Then fieldsPreHidden = False
        ' Only allow known-text skip on col 2 when the table has no non-col-1 fields
        ' (otherwise bulk text with IncludeFieldCodes=False could hide a col-2 field).
        tableCanSkipCol2Write = (tableIndexed And hasBulkTexts And _
            tableFieldsHiddenOk And (tableFieldCount = tableFieldHiddenCount))

        If tableIndexed Then
            If tableLazyCells And hasBulkTexts Then
                If col3Texts.Count = 0 Then
                    skipThirdColumn = True
                ElseIf IsThirdColumnRemarkHeaderFromTexts(col3Texts) Then
                    skipThirdColumn = True
                Else
                    skipThirdColumn = Not HasAnyBlankColumnText(col3Texts, rowCount)
                End If
            ElseIf col3Cells.Count = 0 Then
                skipThirdColumn = True
            ElseIf hasBulkTexts Then
                skipThirdColumn = IsThirdColumnRemarkHeaderFromTexts(col3Texts)
            Else
                skipThirdColumn = IsThirdColumnRemarkHeaderIndexed( _
                    col3Cells, Not fieldsPreHidden)
            End If
        Else
            skipThirdColumn = IsThirdColumnRemarkHeader(tbl)
            rowCount = SafeWordTableRowCount(tbl)
        End If

        For rowIndex = 1 To rowCount
            Set labelCell = Nothing
            Set valueCell2 = Nothing
            Set valueCell3 = Nothing
            rawLabelText = vbNullString

            If tableIndexed And hasBulkTexts Then
                If col1Texts.Exists(rowIndex) Then
                    rawLabelText = CleanWordCellText(CStr(col1Texts(rowIndex)))
                End If
            Else
                If tableIndexed Then
                    If col1Cells.Exists(rowIndex) Then Set labelCell = col1Cells(rowIndex)
                Else
                    Call TryGetWordTableCell(tbl, rowIndex, 1, labelCell)
                End If
                If Not labelCell Is Nothing Then
                    rawLabelText = CleanWordLabelText(labelCell, Not fieldsPreHidden)
                End If
            End If

            If rawLabelText <> vbNullString Then
                labelText = NormalizeLabel(rawLabelText)

                If labelText <> vbNullString And labelText <> parameterLabel And _
                   InStr(1, labelText, remarkLabel, vbTextCompare) = 0 Then

                    mapped = False
                    highlightRed = False
                    issueText = vbNullString
                    valueText = ResolveEnergyParameterForExport( _
                        labelText, ws, mapped, issueText, highlightRed)

                    ' Unrecognised rows and unrelated Word tables are left intact.
                    If mapped Then
                        If tableIndexed And Not tableLazyCells Then
                            If col2Cells.Exists(rowIndex) Then Set valueCell2 = col2Cells(rowIndex)
                        Else
                            Call TryGetWordTableCell(tbl, rowIndex, 2, valueCell2)
                        End If

                        If Not valueCell2 Is Nothing Then
                            If Not tableTouched Then
                                originalColumnWidths = CaptureTableColumnWidths( _
                                    tbl, IIf(tableIndexed, tableIsRectangular, True))
                                LockWordTableLayout tbl
                                If tableIndexed And tableIsRectangular Then
                                    tableUniformColor = GetUniformRangeFontColor(tbl.Range)
                                    tableKnownNonRed = _
                                        (tableUniformColor <> WD_COLOR_UNDEFINED And _
                                         tableUniformColor <> WD_COLOR_RED)
                                Else
                                    tableUniformColor = WD_COLOR_UNDEFINED
                                    tableKnownNonRed = False
                                End If
                                tableTouched = True
                            End If

                            hasKnownCol2Text = (tableCanSkipCol2Write And col2Texts.Exists(rowIndex))
                            If hasKnownCol2Text Then
                                knownCol2Text = CStr(col2Texts(rowIndex))
                            Else
                                knownCol2Text = vbNullString
                            End If

                            col2WriteOk = False
                            If hasKnownCol2Text And Not docHasContentControls And _
                               tableKnownNonRed And Not highlightRed And _
                               knownCol2Text <> vbNullString Then
                                cleanCol2Candidate = SanitizeWordCellValueText(valueText)
                                If StrComp(knownCol2Text, cleanCol2Candidate, vbBinaryCompare) = 0 Then
                                    col2WriteOk = True
                                End If
                            End If

                            If Not col2WriteOk Then
                                col2WriteOk = TrySetWordCellText( _
                                    valueCell2, valueText, highlightRed, cellWriteWarning, _
                                    docHasContentControls, hasKnownCol2Text, knownCol2Text, _
                                    tableKnownNonRed)
                            End If

                            If col2WriteOk Then

                                If issueText <> vbNullString Then
                                    errorCount = errorCount + 1
                                    If errorCount <= 10 Then
                                        AppendLine errorList, FormatErrorListEntry( _
                                            rawLabelText, valueText, issueText)
                                    End If
                                ElseIf highlightRed Then
                                    missingCount = missingCount + 1
                                    If missingCount <= 10 Then
                                        AppendLine missingList, rawLabelText
                                    End If
                                Else
                                    filledCount = filledCount + 1
                                End If
                            Else
                                structureErrorCount = structureErrorCount + 1
                                If structureErrorCount <= 10 Then
                                    AppendLine structureErrorList, _
                                        rawLabelText & U("FF1A") & cellWriteWarning
                                End If
                            End If

                            ' Some templates have two parallel value columns; skip remark/unit columns.
                            If Not skipThirdColumn Then
                                If tableIndexed And hasBulkTexts Then
                                    col3BlankFast = False
                                    If tableLazyCells Then
                                        If col3Texts.Exists(rowIndex) Then
                                            col3BlankFast = (TrimParameterText(CleanWordCellText(CStr(col3Texts(rowIndex)))) = vbNullString)
                                        End If
                                        If col3BlankFast Then
                                            Call TryGetWordTableCell(tbl, rowIndex, 3, valueCell3)
                                        End If
                                    ElseIf col3Cells.Exists(rowIndex) Then
                                        If col3Texts.Exists(rowIndex) Then
                                            col3BlankFast = (TrimParameterText(CleanWordCellText(CStr(col3Texts(rowIndex)))) = vbNullString)
                                        Else
                                            col3BlankFast = True
                                        End If
                                        If col3BlankFast Then
                                            Set valueCell3 = col3Cells(rowIndex)
                                        End If
                                    End If
                                    If col3BlankFast And Not valueCell3 Is Nothing Then
                                        If Not TrySetWordCellText( _
                                            valueCell3, valueText, highlightRed, cellWriteWarning, _
                                            docHasContentControls, True, vbNullString, _
                                            tableKnownNonRed) Then

                                            structureErrorCount = structureErrorCount + 1
                                            If structureErrorCount <= 10 Then
                                                AppendLine structureErrorList, _
                                                    rawLabelText & " (Col3)" & U("FF1A") & _
                                                    cellWriteWarning
                                            End If
                                        End If
                                    End If
                                Else
                                    If tableIndexed And Not tableLazyCells Then
                                        If col3Cells.Exists(rowIndex) Then Set valueCell3 = col3Cells(rowIndex)
                                    Else
                                        Call TryGetWordTableCell(tbl, rowIndex, 3, valueCell3)
                                    End If

                                    If Not valueCell3 Is Nothing Then
                                        If ShouldWriteThirdValueCell(valueCell3) Then
                                            If Not TrySetWordCellText( _
                                                valueCell3, valueText, highlightRed, cellWriteWarning, _
                                                docHasContentControls, False, vbNullString, _
                                                tableKnownNonRed) Then

                                                structureErrorCount = structureErrorCount + 1
                                                If structureErrorCount <= 10 Then
                                                    AppendLine structureErrorList, _
                                                        rawLabelText & " (Col3)" & U("FF1A") & _
                                                        cellWriteWarning
                                                End If
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                        Else
                            structureErrorCount = structureErrorCount + 1
                            If structureErrorCount <= 10 Then
                                AppendLine structureErrorList, rawLabelText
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

    ' Only scan document-level fields when there are body fields outside tables.
    If docHasFields And Not docHasNonFormTextBodyFields Then
        If docFieldCount < 0 Or totalTableFieldsVisited < docFieldCount Then
            If DocumentHasNonFormTextBodyFields(wordDoc) Then
                docHasNonFormTextBodyFields = True
            End If
        End If
    End If

    ' Erroneous and missing parameters are highlighted in red and never stop export.
    ' Template structure or cell-write failures block document generation before saving.
    If structureErrorCount > 0 Then
        Err.Raise vbObjectError + 2102, "ExportEnergyParameterDocument", _
            U("80FD,8017,53C2,6570,8868,6A21,677F,7ED3,6784,9519,8BEF," & _
              "FF0C,672A,751F,6210,6587,4EF6,3002") & vbCrLf & _
            U("7ED3,6784,9519,8BEF,6570,FF1A") & CStr(structureErrorCount) & _
            IIf(structureErrorList = vbNullString, vbNullString, vbCrLf & structureErrorList)
    End If

    If filledCount + missingCount + errorCount = 0 Then
        Err.Raise vbObjectError + 2101, "ExportEnergyParameterDocument", _
            U("0057,006F,0072,0064,6A21,677F,4E2D,672A,627E,5230," & _
              "53EF,5339,914D,7684,80FD,8017,53C2,6570,884C,3002")
    End If

    UpdateWordDocumentBeforeSave wordDoc, maintenanceWarning, _
        (docHasNonFormTextBodyFields Or Not fieldsPreHidden)
    If docHasNonFormTextBodyFields Or Not fieldsPreHidden Then
        Call HideEnergyParameterFieldCodes(wordDoc)
    End If
    RestoreWordDocumentProtection _
        wordDoc, _
        originalWordProtectionType, _
        wordProtectionPassword, _
        wordProtectionRemoved
    SaveWordDocumentCompatible wordDoc, outputPath

    If Not FileExists(outputPath) Then
        Err.Raise vbObjectError + 2103, "ExportEnergyParameterDocument", _
            U("0057,006F,0072,0064,6587,4EF6,4FDD,5B58,540E,9A8C,8BC1,5931,8D25,FF1A") & _
            outputPath
    End If

    If FileLen(outputPath) <= 0 Then
        DeleteFileQuietly outputPath
        Err.Raise vbObjectError + 2104, "ExportEnergyParameterDocument", _
            U("0057,006F,0072,0064,6587,4EF6,4FDD,5B58,540E,9A8C,8BC1,5931,8D25,FF1A") & _
            outputPath
    End If

    ' Document is committed on disk; post-save cleanup and activation must not abort,
    ' but any Word cleanup or state-restore error must be recorded in MaintenanceWarning.
    ' Word Options.* are persistent registry settings and MUST be restored before Quit
    ' even when createdWord = True (Issue 10).
    If keepOpenForReview Then
        RestoreWordApplicationState wordApp, wordStateCaptured, _
            oldWordDisplayAlerts, oldWordScreenUpdating, maintenanceWarning, _
            wordOptionsCaptured, oldWordPagination, oldWordCheckSpelling, oldWordCheckGrammar
        FinalizeWordSessionAfterSave wordApp, wordDoc, createdWord, _
            True, maintenanceWarning
    Else
        ' Close the saved document before restoring Pagination/Spellcheck options
        ' so Word does not synchronously repaginate and spellcheck a doc being discarded.
        CloseWordDocumentQuietly wordDoc, maintenanceWarning
        Set wordDoc = Nothing
        RestoreWordPersistentOptions wordApp, wordOptionsCaptured, _
            oldWordPagination, oldWordCheckSpelling, oldWordCheckGrammar, maintenanceWarning
        QuitWordApplicationQuietly wordApp, createdWord, maintenanceWarning
        If Not createdWord Then
            RestoreWordApplicationState wordApp, wordStateCaptured, _
                oldWordDisplayAlerts, oldWordScreenUpdating, maintenanceWarning, _
                False
        End If
    End If
    DeleteFileQuietly tempTemplatePath
    If tempTemplatePath <> vbNullString And FileExists(tempTemplatePath) Then
        AppendLine maintenanceWarning, _
            U("4E34,65F6,6A21,677F,526F,672C,6E05,7406,5931,8D25,FF1A") & tempTemplatePath
    End If

    ClearParameterSheetCache
    If Not modOfficeSafety.TryRestoreExcelStateOnce(excelState, restoreFailureText) Then
        AppendLine maintenanceWarning, restoreFailureText
    End If

    Set result = CreateObject("Scripting.Dictionary")
    result("OutputPath") = outputPath
    result("FilledCount") = filledCount
    result("MissingCount") = missingCount
    result("ErrorCount") = errorCount
    result("MissingList") = missingList
    result("ErrorList") = errorList
    result("MaintenanceWarning") = maintenanceWarning
    Set ExportEnergyParameterDocument = result
    Exit Function

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error GoTo -1
    On Error GoTo 0

    ClearParameterSheetCache
    Call modOfficeSafety.TryRestoreExcelStateOnce(excelState, restoreFailureText)
    If restoreFailureText <> vbNullString Then
        failureText = failureText & U("FF1B") & restoreFailureText
    End If

    CloseWordDocumentQuietly wordDoc, maintenanceWarning
    Set wordDoc = Nothing
    RestoreWordPersistentOptions wordApp, wordOptionsCaptured, _
        oldWordPagination, oldWordCheckSpelling, oldWordCheckGrammar, maintenanceWarning
    QuitWordApplicationQuietly wordApp, createdWord, maintenanceWarning
    If (Not createdWord) And (Not wordApp Is Nothing) Then
        RestoreWordApplicationState wordApp, wordStateCaptured, _
            oldWordDisplayAlerts, oldWordScreenUpdating, maintenanceWarning, _
            False
    End If
    DeleteFileQuietly tempTemplatePath
    If tempTemplatePath <> vbNullString And FileExists(tempTemplatePath) Then
        AppendLine maintenanceWarning, _
            U("4E34,65F6,6A21,677F,526F,672C,6E05,7406,5931,8D25,FF1A") & tempTemplatePath
    End If
    If maintenanceWarning <> vbNullString Then
        failureText = failureText & U("FF1B") & Replace(maintenanceWarning, vbCrLf, U("FF1B"))
    End If

    Err.Raise failureNumber, "ExportEnergyParameterDocument", failureText
End Function

Private Sub RestoreWordPersistentOptions( _
    ByVal wordApp As Object, _
    ByVal wordOptionsCaptured As Boolean, _
    ByVal oldWordPagination As Variant, _
    ByVal oldWordCheckSpelling As Variant, _
    ByVal oldWordCheckGrammar As Variant, _
    Optional ByRef warningLog As String = vbNullString)

    Dim errNum As Long
    Dim errDesc As String

    If wordApp Is Nothing Or Not wordOptionsCaptured Then Exit Sub

    On Error Resume Next
    Err.Clear
    wordApp.Options.Pagination = oldWordPagination
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("6062,590D,0057,006F,0072,0064,0020,004F,0070,0074,0069,006F,006E,0073,002E,0050,0061,0067,0069,006E,0061,0074,0069,006F,006E,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If

    Err.Clear
    wordApp.Options.CheckSpellingAsYouType = oldWordCheckSpelling
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("6062,590D,0057,006F,0072,0064,0020,004F,0070,0074,0069,006F,006E,0073,002E,0043,0068,0065,0063,006B,0053,0070,0065,006C,006C,0069,006E,0067,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If

    Err.Clear
    wordApp.Options.CheckGrammarAsYouType = oldWordCheckGrammar
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("6062,590D,0057,006F,0072,0064,0020,004F,0070,0074,0069,006F,006E,0073,002E,0043,0068,0065,0063,006B,0047,0072,0061,006D,006D,0061,0072,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If
    On Error GoTo 0
End Sub

Private Sub RestoreWordApplicationState( _
    ByVal wordApp As Object, _
    ByVal wordStateCaptured As Boolean, _
    ByVal oldWordDisplayAlerts As Variant, _
    ByVal oldWordScreenUpdating As Variant, _
    Optional ByRef warningLog As String = vbNullString, _
    Optional ByVal wordOptionsCaptured As Boolean = False, _
    Optional ByVal oldWordPagination As Variant, _
    Optional ByVal oldWordCheckSpelling As Variant, _
    Optional ByVal oldWordCheckGrammar As Variant)

    Dim errNum As Long
    Dim errDesc As String

    If wordApp Is Nothing Then Exit Sub

    RestoreWordPersistentOptions wordApp, wordOptionsCaptured, _
        oldWordPagination, oldWordCheckSpelling, oldWordCheckGrammar, warningLog

    On Error Resume Next
    Err.Clear
    If wordStateCaptured Then
        wordApp.DisplayAlerts = oldWordDisplayAlerts
    Else
        wordApp.DisplayAlerts = -1
    End If
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("6062,590D,0057,006F,0072,0064,0020,0044,0069,0073,0070,006C,0061,0079,0041,006C,0065,0072,0074,0073,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If

    If wordStateCaptured Then
        wordApp.ScreenUpdating = oldWordScreenUpdating
    Else
        wordApp.ScreenUpdating = True
    End If
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("6062,590D,0057,006F,0072,0064,0020,0053,0063,0072,0065,0065,006E,0055,0070,0064,0061,0074,0069,006E,0067,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If
    On Error GoTo 0
End Sub

Private Sub CloseWordDocumentQuietly( _
    ByVal wordDoc As Object, _
    ByRef warningLog As String)

    Dim errNum As Long
    Dim errDesc As String

    If wordDoc Is Nothing Then Exit Sub

    On Error Resume Next
    Err.Clear
    wordDoc.Close False
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("5173,95ED,0057,006F,0072,0064,6587,6863,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub QuitWordApplicationQuietly( _
    ByVal wordApp As Object, _
    ByVal createdWord As Boolean, _
    ByRef warningLog As String)

    Dim errNum As Long
    Dim errDesc As String

    If (Not createdWord) Or (wordApp Is Nothing) Then Exit Sub

    On Error Resume Next
    Err.Clear
    wordApp.Quit
    If Err.Number <> 0 Then
        errNum = Err.Number
        errDesc = Err.Description
        Err.Clear
        AppendLine warningLog, _
            U("9000,51FA,0057,006F,0072,0064,8FDB,7A0B,5931,8D25,FF1A") & _
            CStr(errNum) & " - " & errDesc
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub FinalizeWordSessionAfterSave( _
    ByVal wordApp As Object, _
    ByVal wordDoc As Object, _
    ByVal createdWord As Boolean, _
    ByVal keepOpenForReview As Boolean, _
    ByRef warningLog As String)

    Dim errNum As Long
    Dim errDesc As String

    On Error Resume Next
    If keepOpenForReview Then
        If Not wordApp Is Nothing Then
            Err.Clear
            wordApp.Visible = True
            If Err.Number <> 0 Then
                errNum = Err.Number
                errDesc = Err.Description
                Err.Clear
                AppendLine warningLog, _
                    U("663E,793A,0057,006F,0072,0064,7A97,53E3,5931,8D25,FF1A") & _
                    CStr(errNum) & " - " & errDesc
            End If
        End If
        If Not wordDoc Is Nothing Then
            Err.Clear
            wordDoc.Activate
            If Err.Number <> 0 Then
                errNum = Err.Number
                errDesc = Err.Description
                Err.Clear
                AppendLine warningLog, _
                    U("6FC0,6D3B,0057,006F,0072,0064,6587,6863,5931,8D25,FF1A") & _
                    CStr(errNum) & " - " & errDesc
            End If
        End If
    Else
        CloseWordDocumentQuietly wordDoc, warningLog
        QuitWordApplicationQuietly wordApp, createdWord, warningLog
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub AppendLine(ByRef targetText As String, ByVal itemText As String)
    If itemText = vbNullString Then Exit Sub
    If targetText <> vbNullString Then targetText = targetText & vbCrLf
    targetText = targetText & itemText
End Sub

Private Function FormatErrorListEntry( _
    ByVal rawLabelText As String, _
    ByVal valueText As String, _
    ByVal issueText As String) As String

    If valueText <> vbNullString And valueText <> DashValue() Then
        FormatErrorListEntry = rawLabelText & U("FF1A") & valueText & _
            U("FF08") & issueText & U("FF09")
    Else
        FormatErrorListEntry = rawLabelText & U("FF08") & issueText & U("FF09")
    End If
End Function

Private Function BuildExportSummaryMessage( _
    ByVal exportResult As Object, _
    ByVal maintenanceWarning As String) As String

    Dim msg As String
    Dim errorCount As Long
    Dim errorList As String
    Dim missingList As String

    errorCount = CLng(exportResult("ErrorCount"))
    errorList = CStr(exportResult("ErrorList"))
    missingList = CStr(exportResult("MissingList"))

    msg = U("80FD,8017,53C2,6570,8868,5DF2,751F,6210,3002") & vbCrLf & vbCrLf & _
          U("5DF2,5BFC,5165,FF1A") & CStr(exportResult("FilledCount")) & _
          U("0020,9879") & vbCrLf
    If errorCount > 0 Then
        msg = msg & U("9519,9879,5DF2,4FDD,7559,539F,503C,6807,7EA2,FF1A") & _
              CStr(errorCount) & U("0020,9879") & vbCrLf
    End If
    msg = msg & U("7F3A,9879,5DF2,7528,7EA2,8272,201C,2014,2014,201D,6807,8BB0,FF1A") & _
          CStr(exportResult("MissingCount")) & U("0020,9879") & vbCrLf & _
          U("4FDD,5B58,4F4D,7F6E,FF1A") & CStr(exportResult("OutputPath"))

    If errorList <> vbNullString Then
        msg = msg & vbCrLf & vbCrLf & _
            U("5DF2,4FDD,7559,539F,503C,6807,7EA2,3001,9700,6838,6539,7684," & _
              "524D,0031,0030,9879,9519,9879,FF1A") & vbCrLf & errorList
    End If

    If missingList <> vbNullString Then
        msg = msg & vbCrLf & vbCrLf & _
            U("5DF2,6807,7EA2,201C,2014,2014,201D,3001,9700,4EBA,5DE5,8865,5145,7684," & _
              "524D,0031,0030,9879,7F3A,9879,FF1A") & vbCrLf & missingList
    End If

    If maintenanceWarning <> vbNullString Then
        msg = msg & vbCrLf & vbCrLf & _
            U("9644,52A0,8B66,544A,FF1A") & vbCrLf & maintenanceWarning
    End If

    BuildExportSummaryMessage = msg
End Function

Private Function CreateStagingTemplateCopy( _
    ByVal templatePath As String, _
    ByVal outputPath As String) As String

    Dim fso As Object
    Dim tempFolder As String
    Dim extensionText As String
    Dim dotPosition As Long
    Dim stagingPath As String

    Dim slashPosition As Long
    slashPosition = InStrRev(templatePath, "\")
    dotPosition = InStrRev(templatePath, ".")
    If dotPosition > slashPosition And dotPosition > 0 Then
        extensionText = Mid$(templatePath, dotPosition)
    Else
        extensionText = ".docx"
    End If

    tempFolder = Trim$(Environ$("TEMP"))
    If tempFolder = vbNullString Or Not FolderExists(tempFolder) Then
        dotPosition = InStrRev(outputPath, "\")
        If dotPosition > 1 Then tempFolder = Left$(outputPath, dotPosition - 1)
    End If

    stagingPath = CombinePath(tempFolder, _
        "~ep_stage_" & Format$(Now, "yyyymmddhhnnss") & "_" & _
        CStr( CLng(Timer * 1000) ) & extensionText)

    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile templatePath, stagingPath, True

    On Error Resume Next
    SetAttr stagingPath, vbNormal
    Err.Clear
    On Error GoTo 0

    CreateStagingTemplateCopy = stagingPath
End Function

Private Sub DeleteFileQuietly(ByVal filePath As String)
    If Trim$(filePath) = vbNullString Then Exit Sub
    On Error Resume Next
    SetAttr filePath, vbNormal
    Kill filePath
    Err.Clear
    On Error GoTo 0
End Sub

Private Function FolderExists(ByVal folderPath As String) As Boolean
    Dim fso As Object
    If Trim$(folderPath) = vbNullString Then Exit Function
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    FolderExists = fso.FolderExists(folderPath)
    Err.Clear
    On Error GoTo 0
End Function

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
        U("0057,006F,0072,0064,6A21,677F,5DF2,542F,7528,4FDD,62A4,FF0C," & _
          "8BF7,8F93,5165,6A21,677F,4FDD,62A4,5BC6,7801,3002") & vbCrLf & _
        U("5BC6,7801,4EC5,7528,4E8E,672C,6B21,751F,6210,FF0C," & _
          "4E0D,4F1A,4FDD,5B58,5230,0058,004C,0053,004D,4E2D,3002"), _
        U("0057,006F,0072,0064,6A21,677F,4FDD,62A4"))

    If protectionPassword = vbNullString Then
        Err.Raise vbObjectError + 2201, "PrepareWordDocumentForEditing", _
            U("0057,006F,0072,0064,6A21,677F,53D7,4FDD,62A4,FF0C," & _
              "4E14,672A,8F93,5165,4FDD,62A4,5BC6,7801,3002") & _
            vbCrLf & CStr(firstFailureNumber) & " - " & firstFailureDescription
    End If

    On Error GoTo PasswordFailed
    wordDoc.Unprotect protectionPassword
    protectionRemoved = True
    Exit Sub

PasswordFailed:
    Err.Raise vbObjectError + 2202, "PrepareWordDocumentForEditing", _
        U("0057,006F,0072,0064,6A21,677F,89E3,9664,4FDD,62A4,5931,8D25,FF0C," & _
          "8BF7,68C0,67E5,5BC6,7801,662F,5426,6B63,786E,3002") & _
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
    Err.Raise vbObjectError + 2203, "RestoreWordDocumentProtection", _
        U("0057,006F,0072,0064,8F93,51FA,6587,4EF6,6062,590D,6A21,677F,4FDD,62A4,5931,8D25,FF1A") & _
        CStr(Err.Number) & " - " & Err.Description
End Sub

Private Sub UpdateWordDocumentBeforeSave( _
    ByVal wordDoc As Object, _
    Optional ByRef warningLog As String = vbNullString, _
    Optional ByVal updateBodyFields As Boolean = True)

    Dim sectionItem As Object
    Dim headerItem As Object
    Dim footerItem As Object
    Dim errNum As Long
    Dim errDesc As String
    Dim anyFieldUpdated As Boolean
    Dim fldCount As Long

    On Error Resume Next
    If updateBodyFields Then
        Err.Clear
        wordDoc.Fields.Update
        If Err.Number <> 0 Then
            errNum = Err.Number
            errDesc = Err.Description
            Err.Clear
            AppendLine warningLog, _
                U("66F4,65B0,0057,006F,0072,0064,6B63,6587,57DF,5931,8D25,FF1A") & _
                CStr(errNum) & " - " & errDesc
        Else
            anyFieldUpdated = True
        End If
    End If

    For Each sectionItem In wordDoc.Sections
        For Each headerItem In sectionItem.Headers
            If headerItem.Exists Then
                Err.Clear
                fldCount = CLng(headerItem.Range.Fields.Count)
                If Err.Number <> 0 Or fldCount > 0 Then
                    Err.Clear
                    headerItem.Range.Fields.Update
                    If Err.Number <> 0 Then
                        errNum = Err.Number
                        errDesc = Err.Description
                        Err.Clear
                        AppendLine warningLog, _
                            U("66F4,65B0,0057,006F,0072,0064,9875,7709,57DF,5931,8D25,FF1A") & _
                            CStr(errNum) & " - " & errDesc
                    Else
                        anyFieldUpdated = True
                    End If
                End If
            End If
        Next headerItem

        For Each footerItem In sectionItem.Footers
            If footerItem.Exists Then
                Err.Clear
                fldCount = CLng(footerItem.Range.Fields.Count)
                If Err.Number <> 0 Or fldCount > 0 Then
                    Err.Clear
                    footerItem.Range.Fields.Update
                    If Err.Number <> 0 Then
                        errNum = Err.Number
                        errDesc = Err.Description
                        Err.Clear
                        AppendLine warningLog, _
                            U("66F4,65B0,0057,006F,0072,0064,9875,811A,57DF,5931,8D25,FF1A") & _
                            CStr(errNum) & " - " & errDesc
                    Else
                        anyFieldUpdated = True
                    End If
                End If
            End If
        Next footerItem
    Next sectionItem

    If anyFieldUpdated Then
        Err.Clear
        wordDoc.Repaginate
        If Err.Number <> 0 Then
            errNum = Err.Number
            errDesc = Err.Description
            Err.Clear
            AppendLine warningLog, _
                U("0057,006F,0072,0064,6587,6863,91CD,65B0,5206,9875,5931,8D25,FF1A") & _
                CStr(errNum) & " - " & errDesc
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function DocumentHasContentControls(ByVal wordDoc As Object) As Boolean
    On Error Resume Next
    Err.Clear
    DocumentHasContentControls = (CLng(wordDoc.ContentControls.Count) > 0)
    If Err.Number <> 0 Then
        DocumentHasContentControls = True
        Err.Clear
    End If
    On Error GoTo 0
End Function

Private Function GetDocumentFieldCount(ByVal wordDoc As Object) As Long
    On Error Resume Next
    Err.Clear
    GetDocumentFieldCount = CLng(wordDoc.Fields.Count)
    If Err.Number <> 0 Then
        GetDocumentFieldCount = -1
        Err.Clear
    End If
    On Error GoTo 0
End Function

Private Function DocumentHasNonFormTextBodyFields(ByVal wordDoc As Object) As Boolean
    Dim fieldItem As Object

    On Error GoTo AssumeYes
    For Each fieldItem In wordDoc.Fields
        If CLng(fieldItem.Type) <> WD_FIELD_FORM_TEXT_INPUT Then
            DocumentHasNonFormTextBodyFields = True
            Exit Function
        End If
    Next fieldItem
    Exit Function

AssumeYes:
    Err.Clear
    DocumentHasNonFormTextBodyFields = True
End Function

' Maps a non-nested Word table's bulk text (single COM call with IncludeHiddenText=False
' and IncludeFieldCodes=False) onto exact true (RowIndex, ColumnIndex) coordinates using
' single-token Split on Chr(13)&Chr(7) guided by the actual per-row cell counts collected
' from wordTable.Range.Cells. Empty cells (producing consecutive Chr(13)&Chr(7) tokens),
' horizontal merges (gridSpan), and vertical merges (vMerge) are handled unambiguously;
' any sentinel or count mismatch returns False so callers fall back to per-cell reads.
Private Function TryPopulateBulkTableTexts( _
    ByVal wordTable As Object, _
    ByVal maxRow As Long, _
    ByVal totalCells As Long, _
    ByRef rowActualCellCounts() As Long, _
    ByRef cellRows() As Long, _
    ByRef cellCols() As Long, _
    ByVal col1Texts As Object, _
    ByVal col2Texts As Object, _
    ByVal col3Texts As Object) As Boolean

    Dim tblRange As Object
    Dim rawText As String
    Dim cellSep As String
    Dim tokens As Variant
    Dim tokenBase As Long
    Dim tokenCount As Long
    Dim expectedTokenCount As Long
    Dim pos As Long
    Dim rIdx As Long
    Dim cellIdx As Long
    Dim cNum As Long
    Dim rowCellCnt As Long
    Dim trueRow As Long
    Dim trueCol As Long
    Dim cellText As String

    col1Texts.RemoveAll
    col2Texts.RemoveAll
    col3Texts.RemoveAll
    If maxRow <= 0 Or totalCells <= 0 Then Exit Function

    On Error GoTo BulkFailed
    Set tblRange = wordTable.Range
    tblRange.TextRetrievalMode.IncludeHiddenText = False
    tblRange.TextRetrievalMode.IncludeFieldCodes = False
    rawText = CStr(tblRange.Text)

    cellSep = Chr$(13) & Chr$(7)
    tokens = Split(rawText, cellSep)
    tokenBase = LBound(tokens)
    tokenCount = UBound(tokens) - tokenBase + 1

    ' Every cell emits 1 delimiter, every row end emits 1 extra delimiter (empty token),
    ' plus 1 trailing empty token after the final row-end delimiter.
    expectedTokenCount = totalCells + maxRow + 1
    If tokenCount <> expectedTokenCount Then Exit Function

    pos = tokenBase
    cellIdx = 0
    For rIdx = 1 To maxRow
        rowCellCnt = rowActualCellCounts(rIdx)
        For cNum = 1 To rowCellCnt
            cellIdx = cellIdx + 1
            If cellIdx > totalCells Then GoTo BulkFailed
            trueRow = cellRows(cellIdx)
            trueCol = cellCols(cellIdx)
            If trueRow <> rIdx Then GoTo BulkFailed
            cellText = CStr(tokens(pos))
            pos = pos + 1
            Select Case trueCol
                Case 1
                    If Not col1Texts.Exists(trueRow) Then col1Texts.Add trueRow, cellText
                Case 2
                    If Not col2Texts.Exists(trueRow) Then col2Texts.Add trueRow, cellText
                Case 3
                    If Not col3Texts.Exists(trueRow) Then col3Texts.Add trueRow, cellText
            End Select
        Next cNum

        ' Verify the row-end delimiter sentinel is strictly empty.
        If CStr(tokens(pos)) <> vbNullString Then GoTo BulkFailed
        pos = pos + 1
    Next rIdx

    If cellIdx <> totalCells Then GoTo BulkFailed
    If pos <> tokenBase + tokenCount - 1 Then GoTo BulkFailed
    If CStr(tokens(pos)) <> vbNullString Then GoTo BulkFailed

    TryPopulateBulkTableTexts = True
    Exit Function

BulkFailed:
    Err.Clear
    col1Texts.RemoveAll
    col2Texts.RemoveAll
    col3Texts.RemoveAll
    TryPopulateBulkTableTexts = False
End Function

Private Function SafeWordRangeFirstColumnIndex(ByVal targetRange As Object) As Long
    Dim cellCount As Long

    SafeWordRangeFirstColumnIndex = -1
    On Error Resume Next
    Err.Clear
    cellCount = CLng(targetRange.Cells.Count)
    If Err.Number = 0 And cellCount > 0 Then
        SafeWordRangeFirstColumnIndex = CLng(targetRange.Cells(1).ColumnIndex)
        If Err.Number <> 0 Then SafeWordRangeFirstColumnIndex = -1
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function HasAnyBlankColumnText( _
    ByVal colTexts As Object, _
    ByVal maxRow As Long) As Boolean

    Dim r As Long

    If colTexts Is Nothing Then
        HasAnyBlankColumnText = True
        Exit Function
    End If

    For r = 1 To maxRow
        If Not colTexts.Exists(r) Then
            HasAnyBlankColumnText = True
            Exit Function
        End If
        If TrimParameterText(CleanWordCellText(CStr(colTexts(r)))) = vbNullString Then
            HasAnyBlankColumnText = True
            Exit Function
        End If
    Next r
End Function

Private Function GetUniformRangeFontColor(ByVal targetRange As Object) As Long
    GetUniformRangeFontColor = WD_COLOR_UNDEFINED
    On Error Resume Next
    Err.Clear
    GetUniformRangeFontColor = CLng(targetRange.Font.Color)
    If Err.Number <> 0 Then
        GetUniformRangeFontColor = WD_COLOR_UNDEFINED
        Err.Clear
    End If
    On Error GoTo 0
End Function

' Indexes a non-nested Word table without calling Range.Information() (which forces full
' synchronous Word pagination). On rectangular unmerged tables (Rows.Count * Columns.Count
' = Range.Cells.Count), builds coordinates in memory, hides column-1 FORMTEXT fields via
' field.Result.Cells(1).ColumnIndex, and bulk-reads texts without enumerating Range.Cells.
' Rejects tables with nested sub-tables so callers fall back to outer TryGetWordTableCell.
Private Function IndexWordTableFast( _
    ByVal wordTable As Object, _
    ByVal docHasFields As Boolean, _
    ByRef col1Cells As Object, _
    ByRef col2Cells As Object, _
    ByRef col3Cells As Object, _
    ByRef col1Texts As Object, _
    ByRef col2Texts As Object, _
    ByRef col3Texts As Object, _
    ByRef maxRow As Long, _
    ByRef hasBulkTexts As Boolean, _
    ByRef hiddenFieldCount As Long, _
    ByRef hasNonFormTextFields As Boolean, _
    Optional ByRef outTableFieldCount As Long = 0, _
    Optional ByRef outFieldsHiddenOk As Boolean = False, _
    Optional ByRef outTableIsRectangular As Boolean = False, _
    Optional ByRef outUseLazyCells As Boolean = False) As Boolean

    Dim tableFieldCount As Long
    Dim oneCell As Object
    Dim cellRange As Object
    Dim fieldRes As Object
    Dim rIdx As Long
    Dim cIdx As Long
    Dim colCount As Long
    Dim actualCellsCount As Long
    Dim cellRows() As Long
    Dim cellCols() As Long
    Dim cellCap As Long
    Dim totalCells As Long
    Dim rowCounts() As Long
    Dim rowCap As Long
    Dim c1Starts() As Long
    Dim c1Ends() As Long
    Dim c1Count As Long
    Dim c1Cap As Long
    Dim fieldItem As Object
    Dim fPos As Long
    Dim fieldColIdx As Long
    Dim k As Long
    Dim inCol1 As Boolean
    Dim prevRow As Long
    Dim rowsMonotonic As Boolean

    maxRow = 0
    hasBulkTexts = False
    hiddenFieldCount = 0
    hasNonFormTextFields = False
    outTableFieldCount = 0
    outFieldsHiddenOk = False
    outTableIsRectangular = False
    outUseLazyCells = False
    Set col1Cells = CreateObject("Scripting.Dictionary")
    Set col2Cells = CreateObject("Scripting.Dictionary")
    Set col3Cells = CreateObject("Scripting.Dictionary")
    Set col1Texts = CreateObject("Scripting.Dictionary")
    Set col2Texts = CreateObject("Scripting.Dictionary")
    Set col3Texts = CreateObject("Scripting.Dictionary")

    On Error GoTo IndexFailed
    ' Nested tables pollute wordTable.Range.Cells with sub-table coordinates; fall back to
    ' outer TryGetWordTableCell when any nested table is present.
    If CLng(wordTable.Tables.Count) > 0 Then Exit Function

    If docHasFields Then
        tableFieldCount = CLng(wordTable.Range.Fields.Count)
    End If

    On Error GoTo RectangularFallback
    maxRow = CLng(wordTable.Rows.Count)
    colCount = CLng(wordTable.Columns.Count)
    actualCellsCount = CLng(wordTable.Range.Cells.Count)
    If maxRow > 0 And colCount > 0 And _
       CDbl(actualCellsCount) = CDbl(maxRow) * CDbl(colCount) Then
        ' Verify every column exists unmerged/unsplit with exact length maxRow
        ' (Word throws 5992 on horizontal merges/splits, and returns < maxRow on vMerge).
        For cIdx = 1 To colCount
            If CLng(wordTable.Columns(cIdx).Cells.Count) <> maxRow Then
                GoTo RectangularFallback
            End If
        Next cIdx

        outTableIsRectangular = True
        totalCells = actualCellsCount
        ReDim rowCounts(1 To maxRow)
        ReDim cellRows(1 To totalCells)
        ReDim cellCols(1 To totalCells)
        k = 0
        For rIdx = 1 To maxRow
            rowCounts(rIdx) = colCount
            For cIdx = 1 To colCount
                k = k + 1
                cellRows(k) = rIdx
                cellCols(k) = cIdx
            Next cIdx
        Next rIdx

        If tableFieldCount > 0 Then
            For Each fieldItem In wordTable.Range.Fields
                If CLng(fieldItem.Type) = WD_FIELD_FORM_TEXT_INPUT Then
                    Set fieldRes = fieldItem.Result
                    fieldColIdx = SafeWordRangeFirstColumnIndex(fieldRes)
                    If fieldColIdx < 0 Then GoTo RectangularFallback
                    If fieldColIdx = 1 Then
                        fieldRes.Font.Hidden = True
                        hiddenFieldCount = hiddenFieldCount + 1
                    End If
                Else
                    hasNonFormTextFields = True
                End If
            Next fieldItem
        End If

        hasBulkTexts = TryPopulateBulkTableTexts( _
            wordTable, maxRow, totalCells, rowCounts, cellRows, cellCols, _
            col1Texts, col2Texts, col3Texts)

        If hasBulkTexts Then
            outUseLazyCells = True
            outTableFieldCount = tableFieldCount
            outFieldsHiddenOk = True
            IndexWordTableFast = True
            Exit Function
        End If
    End If

RectangularFallback:
    Err.Clear
    On Error GoTo IndexFailed
    maxRow = 0
    totalCells = 0
    cellCap = 0
    rowCap = 0
    c1Count = 0
    c1Cap = 0
    hiddenFieldCount = 0
    hasNonFormTextFields = False
    hasBulkTexts = False
    outTableIsRectangular = False
    outUseLazyCells = False
    col1Cells.RemoveAll
    col2Cells.RemoveAll
    col3Cells.RemoveAll
    col1Texts.RemoveAll
    col2Texts.RemoveAll
    col3Texts.RemoveAll

    rowsMonotonic = True
    prevRow = 0
    For Each oneCell In wordTable.Range.Cells
        rIdx = CLng(oneCell.RowIndex)
        cIdx = CLng(oneCell.ColumnIndex)
        If rIdx < prevRow Then rowsMonotonic = False
        prevRow = rIdx
        If rIdx > maxRow Then maxRow = rIdx

        totalCells = totalCells + 1
        If totalCells > cellCap Then
            cellCap = cellCap * 2 + 64
            ReDim Preserve cellRows(1 To cellCap)
            ReDim Preserve cellCols(1 To cellCap)
        End If
        cellRows(totalCells) = rIdx
        cellCols(totalCells) = cIdx

        If rIdx > rowCap Then
            rowCap = rIdx + 64
            ReDim Preserve rowCounts(1 To rowCap)
        End If
        rowCounts(rIdx) = rowCounts(rIdx) + 1

        Select Case cIdx
            Case 1
                If Not col1Cells.Exists(rIdx) Then col1Cells.Add rIdx, oneCell
                If tableFieldCount > 0 Then
                    Set cellRange = oneCell.Range
                    c1Count = c1Count + 1
                    If c1Count > c1Cap Then
                        c1Cap = c1Cap * 2 + 32
                        ReDim Preserve c1Starts(1 To c1Cap)
                        ReDim Preserve c1Ends(1 To c1Cap)
                    End If
                    c1Starts(c1Count) = CLng(cellRange.Start)
                    c1Ends(c1Count) = CLng(cellRange.End)
                End If
            Case 2
                If Not col2Cells.Exists(rIdx) Then col2Cells.Add rIdx, oneCell
            Case 3
                If Not col3Cells.Exists(rIdx) Then col3Cells.Add rIdx, oneCell
        End Select
    Next oneCell

    If tableFieldCount > 0 Then
        For Each fieldItem In wordTable.Range.Fields
            If CLng(fieldItem.Type) = WD_FIELD_FORM_TEXT_INPUT Then
                Set fieldRes = fieldItem.Result
                fPos = CLng(fieldRes.Start)
                inCol1 = False
                For k = 1 To c1Count
                    If fPos >= c1Starts(k) And fPos < c1Ends(k) Then
                        inCol1 = True
                        Exit For
                    End If
                Next k
                If inCol1 Then
                    fieldRes.Font.Hidden = True
                    hiddenFieldCount = hiddenFieldCount + 1
                End If
            Else
                hasNonFormTextFields = True
            End If
        Next fieldItem
    End If

    outTableFieldCount = tableFieldCount
    outFieldsHiddenOk = True

    If rowsMonotonic And maxRow > 0 And totalCells > 0 Then
        hasBulkTexts = TryPopulateBulkTableTexts( _
            wordTable, maxRow, totalCells, rowCounts, cellRows, cellCols, _
            col1Texts, col2Texts, col3Texts)
    End If

    IndexWordTableFast = True
    Exit Function

IndexFailed:
    Err.Clear
    hasBulkTexts = False
    outTableFieldCount = 0
    outFieldsHiddenOk = False
    outTableIsRectangular = False
    outUseLazyCells = False
    Set col1Cells = Nothing
    Set col2Cells = Nothing
    Set col3Cells = Nothing
    Set col1Texts = Nothing
    Set col2Texts = Nothing
    Set col3Texts = Nothing
    maxRow = 0
    IndexWordTableFast = False
End Function

Private Function IsThirdColumnRemarkHeaderFromTexts(ByVal col3Texts As Object) As Boolean
    Dim checkRow As Long
    Dim headerText As String

    If col3Texts Is Nothing Then Exit Function
    For checkRow = 1 To 2
        If col3Texts.Exists(checkRow) Then
            headerText = NormalizeLabel(CleanWordCellText(CStr(col3Texts(checkRow))))
            If headerText <> vbNullString Then
                If InStr(1, headerText, U("5907,6CE8"), vbTextCompare) > 0 Or _
                   InStr(1, headerText, U("8BF4,660E"), vbTextCompare) > 0 Or _
                   InStr(1, headerText, U("5355,4F4D"), vbTextCompare) > 0 Then

                    IsThirdColumnRemarkHeaderFromTexts = True
                    Exit Function
                End If
            End If
        End If
    Next checkRow
End Function

Private Function CollectWordTableRowCells( _
    ByVal wordTable As Object, _
    ByRef col1Cells As Object, _
    ByRef col2Cells As Object, _
    ByRef col3Cells As Object, _
    ByRef maxRow As Long) As Boolean

    Dim oneCell As Object
    Dim rIdx As Long
    Dim cIdx As Long

    maxRow = 0
    Set col1Cells = CreateObject("Scripting.Dictionary")
    Set col2Cells = CreateObject("Scripting.Dictionary")
    Set col3Cells = CreateObject("Scripting.Dictionary")

    On Error GoTo FallbackFailed
    If CLng(wordTable.Tables.Count) > 0 Then Exit Function
    For Each oneCell In wordTable.Range.Cells
        rIdx = CLng(oneCell.RowIndex)
        cIdx = CLng(oneCell.ColumnIndex)
        If rIdx > maxRow Then maxRow = rIdx
        Select Case cIdx
            Case 1
                If Not col1Cells.Exists(rIdx) Then col1Cells.Add rIdx, oneCell
            Case 2
                If Not col2Cells.Exists(rIdx) Then col2Cells.Add rIdx, oneCell
            Case 3
                If Not col3Cells.Exists(rIdx) Then col3Cells.Add rIdx, oneCell
        End Select
    Next oneCell

    CollectWordTableRowCells = True
    Exit Function

FallbackFailed:
    Err.Clear
    Set col1Cells = Nothing
    Set col2Cells = Nothing
    Set col3Cells = Nothing
    maxRow = 0
    CollectWordTableRowCells = False
End Function

Private Function IsThirdColumnRemarkHeaderIndexed( _
    ByVal col3Cells As Object, _
    ByVal hideFieldCodes As Boolean) As Boolean

    Dim checkRow As Long
    Dim headerText As String

    If col3Cells Is Nothing Then Exit Function
    For checkRow = 1 To 2
        If col3Cells.Exists(checkRow) Then
            headerText = NormalizeLabel(CleanWordLabelText( _
                col3Cells(checkRow), hideFieldCodes))
            If headerText <> vbNullString Then
                If InStr(1, headerText, U("5907,6CE8"), vbTextCompare) > 0 Or _
                   InStr(1, headerText, U("8BF4,660E"), vbTextCompare) > 0 Or _
                   InStr(1, headerText, U("5355,4F4D"), vbTextCompare) > 0 Then

                    IsThirdColumnRemarkHeaderIndexed = True
                    Exit Function
                End If
            End If
        End If
    Next checkRow
End Function

Private Function IsThirdColumnRemarkHeader(ByVal wordTable As Object) As Boolean
    Dim headerCell As Object
    Dim headerText As String
    Dim checkRow As Long

    For checkRow = 1 To 2
        If TryGetWordTableCell(wordTable, checkRow, 3, headerCell) Then
            headerText = NormalizeLabel(CleanWordLabelText(headerCell))
            If headerText <> vbNullString Then
                If InStr(1, headerText, U("5907,6CE8"), vbTextCompare) > 0 Or _
                   InStr(1, headerText, U("8BF4,660E"), vbTextCompare) > 0 Or _
                   InStr(1, headerText, U("5355,4F4D"), vbTextCompare) > 0 Then

                    IsThirdColumnRemarkHeader = True
                    Exit Function
                End If
            End If
        End If
    Next checkRow
End Function

Private Function ShouldWriteThirdValueCell(ByVal wordCell As Object) As Boolean

    ShouldWriteThirdValueCell = _
        (TrimParameterText(CleanWordCellText(CStr(wordCell.Range.Text))) = vbNullString)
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
    Dim rawName As String
    Dim baseName As String
    Dim candidate As String
    Dim indexValue As Long

    rawName = OutputNameCellText(ws, "V8")
    If Not IsBlankLike(rawName) Then baseName = CleanFileName(rawName)
    If IsBlankLike(baseName) Then
        rawName = OutputNameCellText(ws, "H6")
        If Not IsBlankLike(rawName) Then baseName = CleanFileName(rawName)
    End If
    If IsBlankLike(baseName) Then
        baseName = U("80FD,8017,53C2,6570") & "_" & Format$(Now, "yyyymmdd_hhnnss")
    End If
    If Len(baseName) > MAX_OUTPUT_BASE_LENGTH Then
        baseName = CleanFileName(Left$(baseName, MAX_OUTPUT_BASE_LENGTH))
    End If

    candidate = CombinePath(ThisWorkbook.Path, _
        baseName & "_" & U("80FD,8017,53C2,6570,8868") & ".docx")
    If Not FileExists(candidate) Then
        BuildOutputPath = candidate
        Exit Function
    End If

    indexValue = 1
    Do
        candidate = CombinePath(ThisWorkbook.Path, _
            baseName & "_" & U("80FD,8017,53C2,6570,8868") & _
            "_" & CStr(indexValue) & ".docx")
        indexValue = indexValue + 1
    Loop While FileExists(candidate)
    BuildOutputPath = candidate
End Function

' An error-valued or formula-error-text naming cell counts as blank so fallback name is used.
Private Function OutputNameCellText(ByVal ws As Worksheet, ByVal addressText As String) As String
    Dim v As Variant
    Dim textValue As String
    v = ws.Range(addressText).Value2
    If Not IsError(v) And Not IsEmpty(v) Then
        textValue = TrimParameterText(CStr(v))
        If Not IsFormulaErrorLiteral(textValue) Then OutputNameCellText = textValue
    End If
End Function

' Erroneous parameters preserve their original value text in red with issueText;
' blank parameters are written as a red dash without blocking generation.
Public Function ResolveEnergyParameterForExport( _
    ByVal key As String, _
    ByVal ws As Worksheet, _
    ByRef mapped As Boolean, _
    ByRef issueText As String, _
    Optional ByRef highlightRed As Boolean = False) As String

    Dim resolvedText As String

    mapped = False
    issueText = vbNullString
    highlightRed = False
    mPendingErrorValueText = vbNullString

    On Error GoTo ResolveFailed
    resolvedText = ResolveEnergyParameter(key, ws, mapped)
    If Not mapped Then
        mPendingErrorValueText = vbNullString
        ResolveEnergyParameterForExport = DashValue()
        Exit Function
    End If

    If IsBlankLike(resolvedText) Then
        ResolveEnergyParameterForExport = DashValue()
        highlightRed = True
    ElseIf HasMissingComponent(resolvedText) Then
        ResolveEnergyParameterForExport = resolvedText
        highlightRed = True
        issueText = U("590D,5408,53C2,6570,4E0D,5B8C,6574,FF0C,90E8,5206,5B50,9879,7F3A,5931,3002")
    Else
        ResolveEnergyParameterForExport = resolvedText
    End If
    mPendingErrorValueText = vbNullString
    Exit Function

ResolveFailed:
    ' Case Else never reads the sheet, so a failure implies a mapped label.
    mapped = True
    issueText = Err.Description
    highlightRed = True
    If IsBlankLike(mPendingErrorValueText) Then
        ResolveEnergyParameterForExport = DashValue()
    Else
        ResolveEnergyParameterForExport = mPendingErrorValueText
    End If
    mPendingErrorValueText = vbNullString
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
            ResolveEnergyParameter = PositiveNumericCell(ws, "H21", False)
            mapped = True
        Case U("6700,5927,603B,8D28,91CF,0028,006B,0067,0029")
            ResolveEnergyParameter = PositiveNumericCell(ws, "V21", False)
            mapped = True
        Case U("6D4B,8BD5,8D28,91CF,0028,006B,0067,0029")
            ResolveEnergyParameter = PositiveNumericCell(ws, "H22", False)
            mapped = True
        Case U("5E95,76D8,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, "H17")
            mapped = True
        Case U("5E95,76D8,751F,4EA7,5382")
            ResolveEnergyParameter = CellValue(ws, "V17")
            mapped = True
        Case U("91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029")
            ResolveEnergyParameter = PositiveNumericCell(ws, "H20", True)
            mapped = True
        Case U("5EA7,6905,6392,6570")
            ResolveEnergyParameter = CountParameterText(CellValue(ws, "V25"), False)
            mapped = True
        Case U("8BBE,8BA1,4E58,5458,6570,0028,4EBA,0029")
            ResolveEnergyParameter = CountParameterText(CellValue(ws, "V14"), False)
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
            ResolveEnergyParameter = PositiveNumericCell(ws, "V32", False)
            mapped = True
        Case U("53D1,52A8,673A,70B9,706B,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, "H38")
            mapped = True
        Case U("53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F," & _
               "0028,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,0029")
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
            ResolveEnergyParameter = CountParameterText(CellValue(ws, "H34"))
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
            ResolveEnergyParameter = CountParameterText(CellValue(ws, "H89"))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
               "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029")
            ResolveEnergyParameter = NumberBeforeMm(CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("50AC,5316,5668,5B89,88C5,4F4D,7F6E,0028,5728,6392,6C14," & _
                      "7CFB,7EDF,4E2D,7684,4F4D,7F6E,548C,57FA,51C6,8DDD,79BB,0029"), _
                    2, 8, "H92")))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F"), _
                    15, 22, "V88"))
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
            ResolveEnergyParameter = CatalystSizeAndDefaultShape( _
                CellValue(ws, ParameterCellAddress(ws, _
                    U("8F7D,4F53,5C3A,5BF8,0028,006D,006D,0029,002F,4F53,79EF,0028,006D,004C,0029"), _
                    15, 22, "V92")), U("5706,67F1,5F62"))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029")
            ResolveEnergyParameter = ValueAfterSlash(CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("8F7D,4F53,5C3A,5BF8,0028,006D,006D,0029,002F,4F53,79EF,0028,006D,004C,0029"), _
                    15, 22, "V92")))
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8F7D,4F53,6D82,5C42,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, "V91")
            mapped = True
        Case U("50AC,5316,8F6C,5316,5668,8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,548C,6BD4,4F8B")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,53CA," & _
                      "8D35,91D1,5C5E,6BD4,4F8B,0028,0050,0074,003A,0050,0064,003A,0052,0068,0029"), _
                    15, 22, "V89"))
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
        Case U("9897,7C92,6355,96C6,5668,5B89,88C5,4F4D,7F6E," & _
               "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029")
            ResolveEnergyParameter = NumberBeforeMm(CellValue(ws, "V103"))
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,8F7D,4F53,8D35,91D1,5C5E,603B,542B,91CF,548C,6BD4,4F8B,0028,0067,0029")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("9897,7C92,6355,96C6,5668,518D,751F,65B9,6CD5,63CF,8FF0")
            ResolveEnergyParameter = CellValue(ws, "H103")
            mapped = True
        Case U("6DF7,5408,52A8,529B,6C7D,8F66,5206,7C7B,0028,4E32,8054,3001,5E76,8054,3001,6DF7,8054,0029")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("6DF7,5408,52A8,529B,7535,52A8,6C7D,8F66,79CD,7C7B"), _
                    2, 8, "H112"))
            mapped = True
        Case U("6DF7,5408,52A8,529B,7535,52A8,6C7D,8F66,662F,5426,5141,8BB8,5916,63A5,5145,7535")
            ResolveEnergyParameter = DashValue()
            mapped = True
        Case U("662F,5426,5177,6709,884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD")
            ResolveEnergyParameter = NormalizeYesNo(CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("884C,9A76,6A21,5F0F,624B,52A8,9009,62E9,529F,80FD"), _
                    15, 22, "V112")))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,7C7B,578B")
            ResolveEnergyParameter = OptionalParameterCellValue(ws, _
                U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,7C7B,578B"), 2, 8)
            mapped = True
        Case U("6210,7BB1,540E,7684,50A8,80FD,88C5,7F6E,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("80FD,91CF,50A8,5B58,88C5,7F6E,578B,53F7"), _
                    15, 22, "V113"))
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,603B,6210,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    Array(U("80FD,91CF,50A8,5B58,88C5,7F6E,751F,4EA7,5382"), _
                          U("50A8,80FD,88C5,7F6E,603B,6210,751F,4EA7,4F01,4E1A")), _
                    2, 8, "H114"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,79CD,7C7B")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    Array(U("84C4,7535,6C60,79CD,7C7B"), _
                          U("7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,79CD,7C7B")), _
                    15, 22, "V114"))
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF")
            ResolveEnergyParameter = ResolveSplitCountCell(ws, _
                ParameterCellAddress(ws, _
                    U("84C4,7535,6C60,5355,4F53,6570,76EE,002F,578B,53F7"), _
                    2, 8, "H115"), 1, True)
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7")
            ResolveEnergyParameter = SplitValuePart(CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("84C4,7535,6C60,5355,4F53,6570,76EE,002F,578B,53F7"), _
                    2, 8, "H115")), 2)
            mapped = True
        Case U("52A8,529B,84C4,7535,6C60,603B,6210,6807,79F0,5BB9,91CF,0028,0041,0068,0029")
            ResolveEnergyParameter = PositiveNumericCell(ws, _
                ParameterCellAddress(ws, _
                    Array(U("84C4,7535,6C60,5BB9,91CF,0028,0041,0068,0029"), _
                          U("84C4,7535,6C60,5BB9,91CF")), _
                    15, 22, "V115"), False)
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,603B,6210,6807,79F0,7535,538B,0028,0056,0029")
            ResolveEnergyParameter = PositiveNumericCell(ws, _
                ParameterCellAddress(ws, _
                    Array(U("84C4,7535,6C60,603B,7535,538B,0028,0056,0029"), _
                          U("84C4,7535,6C60,603B,7535,538B")), _
                    2, 8, "H116"), False)
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,7EC4,5408,65B9,5F0F")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("84C4,7535,6C60,5355,4F53,8FDE,63A5,65B9,5F0F"), _
                    15, 22, "V116"))
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029")
            ResolveEnergyParameter = ResolveSplitPositiveNumericCell(ws, _
                ParameterCellAddress(ws, _
                    Array(U("84C4,7535,6C60,5355,4F53,7535,538B,0028,0056,0029,002F,7535,5BB9,0028,0041,0068,0029"), _
                          U("84C4,7535,6C60,5355,4F53,7535,538B,002F,7535,5BB9")), _
                    2, 8, "H117"), 1, False)
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,5355,4F53,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    Array(U("84C4,7535,6C60,5355,4F53,751F,4EA7,5382"), _
                          U("50A8,80FD,88C5,7F6E,5355,4F53,751F,4EA7,4F01,4E1A")), _
                    15, 22, "V117"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,7C7B,578B")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("7535,52A8,673A,578B,5F0F"), 15, 22, "V119"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    Array(U("7535,52A8,673A,68B0,578B,53F7"), _
                          U("7535,52A8,673A,578B,53F7")), 2, 8, "H120"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("7535,52A8,673A,751F,4EA7,5382"), 15, 22, "V120"))
            mapped = True
        Case U("9A71,52A8,7535,673A,5E03,7F6E,4F4D,7F6E")
            ResolveEnergyParameter = OptionalParameterCellValue(ws, _
                U("9A71,52A8,7535,673A,5E03,7F6E,4F4D,7F6E"), 15, 22)
            mapped = True
        Case U("9A71,52A8,7535,673A,5B89,88C5,6570,91CF")
            ResolveEnergyParameter = ResolveMotorInstallCount(ws)
            mapped = True
        Case U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("63A7,5236,5355,5143,0028,0048,0043,0055,0029,578B,53F7"), _
                    2, 8, "H123"))
            mapped = True
        Case U("7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("63A7,5236,5355,5143,0028,0048,0043,0055,0029,751F,4EA7,5382"), _
                    15, 22, "V123"))
            mapped = True
        Case U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,578B,53F7," & _
               "0028,5305,62EC,8F6F,4EF6,548C,786C,4EF6,0029")
            ResolveEnergyParameter = OptionalParameterCellValue(ws, _
                U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,578B,53F7," & _
                  "0028,5305,62EC,8F6F,4EF6,548C,786C,4EF6,0029"), 2, 8)
            mapped = True
        Case U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = OptionalParameterCellValue(ws, _
                U("8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,751F,4EA7,4F01,4E1A"), _
                15, 22)
            mapped = True
        Case U("9A71,52A8,7535,673A,63A7,5236,5668,578B,53F7")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("529F,7387,63A7,5236,5668,578B,53F7"), 2, 8, "H124"))
            mapped = True
        Case U("9A71,52A8,7535,673A,63A7,5236,5668,751F,4EA7,4F01,4E1A")
            ResolveEnergyParameter = CellValue(ws, _
                ParameterCellAddress(ws, _
                    U("529F,7387,63A7,5236,5668,751F,4EA7,5382"), 15, 22, "V124"))
            mapped = True
        Case U("50A8,80FD,88C5,7F6E,51B7,5374,578B,5F0F")
            ResolveEnergyParameter = OptionalParameterCellValue(ws, _
                U("50A8,80FD,88C5,7F6E,51B7,5374,578B,5F0F"), 15, 22)
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F," & _
               "8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069," & _
               "006E,002F,004E,00B7,006D,0029")
            ResolveEnergyParameter = ResolveRatedMotorForExport(ws)
            mapped = True
        Case U("7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,5CF0,503C,529F,7387,002F," & _
               "8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069," & _
               "006E,002F,004E,00B7,006D,0029")
            ResolveEnergyParameter = ReadPeakMotorCombination(ws)
            mapped = True
        Case U("8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570")
            ResolveEnergyParameter = ReadRoadLoadText(ws)
            mapped = True
        Case Else
            ResolveEnergyParameter = DashValue()
    End Select
End Function

Private Sub RaiseParameterValueError( _
    ByVal errorOffset As Long, _
    ByVal sourceName As String, _
    ByVal rawValueText As String, _
    ByVal descriptionText As String)

    mPendingErrorValueText = TrimParameterText(rawValueText)
    Err.Raise vbObjectError + errorOffset, sourceName, descriptionText
End Sub

Private Function CellValue(ByVal ws As Worksheet, ByVal addressText As String) As String
    Dim v As Variant
    Dim errLiteral As String
    Dim trimmedText As String

    v = ws.Range(addressText).Value2
    If IsError(v) Then
        errLiteral = ExcelErrorText(v)
        RaiseParameterValueError 2110, "CellValue", errLiteral, _
            U("53C2,6570,5355,5143,683C,5B58,5728,9519,8BEF,503C,FF1A") & _
            ws.Name & "!" & addressText & " (" & errLiteral & ")"
    ElseIf IsEmpty(v) Then
        CellValue = DashValue()
    Else
        trimmedText = TrimParameterText(CStr(v))
        If IsFormulaErrorLiteral(trimmedText) Then
            RaiseParameterValueError 2110, "CellValue", trimmedText, _
                U("53C2,6570,5355,5143,683C,5B58,5728,9519,8BEF,503C,FF1A") & _
                ws.Name & "!" & addressText & " (" & trimmedText & ")"
        ElseIf IsBlankLike(trimmedText) Then
            CellValue = DashValue()
        Else
            CellValue = trimmedText
        End If
    End If
End Function

Private Function RawCellTextNonThrowing( _
    ByVal ws As Worksheet, _
    ByVal addressText As String, _
    Optional ByRef isFormulaErr As Boolean = False) As String

    Dim v As Variant
    Dim trimmedText As String

    isFormulaErr = False
    v = ws.Range(addressText).Value2
    If IsError(v) Then
        isFormulaErr = True
        RawCellTextNonThrowing = ExcelErrorText(v)
    ElseIf IsEmpty(v) Then
        RawCellTextNonThrowing = vbNullString
    Else
        trimmedText = TrimParameterText(CStr(v))
        If IsFormulaErrorLiteral(trimmedText) Then isFormulaErr = True
        RawCellTextNonThrowing = trimmedText
    End If
End Function

Private Function ExcelErrorText(ByVal errVariant As Variant) As String
    Dim errCode As Long

    On Error Resume Next
    errCode = CLng(errVariant)
    On Error GoTo 0

    Select Case errCode
        Case 2000: ExcelErrorText = "#NULL!"
        Case 2007: ExcelErrorText = "#DIV/0!"
        Case 2015: ExcelErrorText = "#VALUE!"
        Case 2023: ExcelErrorText = "#REF!"
        Case 2029: ExcelErrorText = "#NAME?"
        Case 2036: ExcelErrorText = "#NUM!"
        Case 2042: ExcelErrorText = "#N/A"
        Case Else: ExcelErrorText = "#ERROR!"
    End Select
End Function

Private Function IsFormulaErrorLiteral(ByVal valueText As String) As Boolean
    Select Case UCase$(TrimParameterText(valueText))
        Case "#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", _
             "#NUM!", "#NULL!", "#CALC!", "#SPILL!", "#GETTING_DATA", "#ERROR!"
            IsFormulaErrorLiteral = True
    End Select
End Function

Private Function TrimParameterText(ByVal valueText As String) As String
    Dim startPos As Long
    Dim endPos As Long
    Dim textLen As Long

    textLen = Len(valueText)
    If textLen = 0 Then Exit Function

    startPos = 1
    Do While startPos <= textLen
        If Not IsParameterWhitespaceCode(AscW(Mid$(valueText, startPos, 1))) Then Exit Do
        startPos = startPos + 1
    Loop

    If startPos > textLen Then Exit Function

    endPos = textLen
    Do While endPos >= startPos
        If Not IsParameterWhitespaceCode(AscW(Mid$(valueText, endPos, 1))) Then Exit Do
        endPos = endPos - 1
    Loop

    TrimParameterText = Mid$(valueText, startPos, endPos - startPos + 1)
End Function

Private Function IsParameterWhitespaceCode(ByVal charCode As Integer) As Boolean
    Dim codeLong As Long
    codeLong = CLng(charCode) And &HFFFF&
    Select Case codeLong
        Case 9, 10, 11, 12, 13, 32, &HA0&, &H3000&, &HFEFF&
            IsParameterWhitespaceCode = True
    End Select
End Function

Private Function IsNotApplicableWord(ByVal valueText As String) As Boolean
    Dim t As String
    t = TrimParameterText(valueText)
    IsNotApplicableWord = (t = U("65E0") Or t = U("4E0D,9002,7528"))
End Function

Private Function IsNaPlaceholderToken(ByVal valueText As String) As Boolean
    Dim t As String
    t = UCase$(Replace(TrimParameterText(valueText), U("FF0F"), "/"))
    IsNaPlaceholderToken = (t = "N/A")
End Function

Private Function ResolveSplitCountCell( _
    ByVal ws As Worksheet, _
    ByVal addressText As String, _
    ByVal partIndex As Long, _
    ByVal allowZero As Boolean) As String

    Dim rawCellText As String

    rawCellText = CellValue(ws, addressText)
    ResolveSplitCountCell = CountParameterText( _
        SplitValuePart(rawCellText, partIndex), allowZero, rawCellText)
End Function

Private Function ResolveSplitPositiveNumericCell( _
    ByVal ws As Worksheet, _
    ByVal addressText As String, _
    ByVal partIndex As Long, _
    ByVal allowZero As Boolean) As String

    Dim rawCellText As String

    rawCellText = CellValue(ws, addressText)
    ResolveSplitPositiveNumericCell = ValidatePositiveNumericText( _
        SplitValuePart(rawCellText, partIndex), allowZero, rawCellText)
End Function

Private Function PositiveNumericCell( _
    ByVal ws As Worksheet, _
    ByVal addressText As String, _
    ByVal allowZero As Boolean) As String

    PositiveNumericCell = ValidatePositiveNumericText( _
        CellValue(ws, addressText), allowZero)
End Function

Private Function ValidatePositiveNumericText( _
    ByVal valueText As String, _
    ByVal allowZero As Boolean, _
    Optional ByVal originalCellText As String = vbNullString) As String

    Static regex As Object
    Dim normalized As String
    Dim parts As Variant
    Dim partText As String
    Dim matches As Object
    Dim numVal As Double
    Dim reportText As String
    Dim i As Long

    If IsBlankLike(valueText) Then
        ValidatePositiveNumericText = DashValue()
        Exit Function
    End If

    reportText = IIf(originalCellText <> vbNullString, originalCellText, valueText)

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "^[+]?([0-9]+(\.[0-9]+)?)\s*(kg|km|l|ml|cm3|cm" & _
            U("00B3") & "|cc|ah|a" & U("00B7") & "h|v|kw|nm|n" & U("00B7") & "m)?$"
        regex.IgnoreCase = True
        regex.Global = False
    End If

    normalized = Replace(valueText, U("FF0F"), "/")
    normalized = Replace(normalized, U("FF1B"), "/")
    normalized = Replace(normalized, ";", "/")
    normalized = Replace(normalized, U("FF0C"), "/")
    normalized = Replace(normalized, ",", "/")
    normalized = Replace(normalized, U("3001"), "/")
    parts = Split(normalized, "/")

    For i = LBound(parts) To UBound(parts)
        partText = TrimParameterText(CStr(parts(i)))
        If IsBlankLike(partText) Then
            RaiseParameterValueError 2119, "ValidatePositiveNumericText", reportText, _
                U("6570,503C,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & reportText
        End If
        Set matches = regex.Execute(partText)
        If matches.Count = 0 Then
            RaiseParameterValueError 2119, "ValidatePositiveNumericText", reportText, _
                U("6570,503C,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & reportText
        End If
        numVal = Val(CStr(matches(0).SubMatches(0)))
        If (allowZero And numVal < 0#) Or ((Not allowZero) And numVal <= 0#) Then
            RaiseParameterValueError 2119, "ValidatePositiveNumericText", reportText, _
                U("6570,503C,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & reportText
        End If
    Next i

    ValidatePositiveNumericText = valueText
End Function

Private Function CountParameterText( _
    ByVal valueText As String, _
    Optional ByVal allowZero As Boolean = True, _
    Optional ByVal originalCellText As String = vbNullString) As String

    Static latinRegex As Object
    Static posDigitRegex As Object
    Static cnNumRegex As Object
    Static zeroCountRegex As Object
    Dim reportText As String

    If IsBlankLike(valueText) Then
        CountParameterText = DashValue()
        Exit Function
    End If

    reportText = IIf(originalCellText <> vbNullString, originalCellText, valueText)

    If Left$(valueText, 1) = "-" Or Left$(valueText, 1) = U("FF0D") Then
        RaiseParameterValueError 2120, "CountParameterText", reportText, _
            U("6570,91CF,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & reportText
    End If

    If latinRegex Is Nothing Then
        Set latinRegex = CreateObject("VBScript.RegExp")
        latinRegex.Pattern = "[A-Za-z]"
        latinRegex.Global = False
    End If
    If posDigitRegex Is Nothing Then
        Set posDigitRegex = CreateObject("VBScript.RegExp")
        posDigitRegex.Pattern = "[1-9]"
        posDigitRegex.Global = False
    End If
    If cnNumRegex Is Nothing Then
        Set cnNumRegex = CreateObject("VBScript.RegExp")
        cnNumRegex.Pattern = "[" & _
            U("4E00,4E8C,4E24,4E09,56DB,4E94,516D,4E03,516B,4E5D,5341,5355,53CC,591A") & "]"
        cnNumRegex.Global = False
    End If
    If zeroCountRegex Is Nothing Then
        Set zeroCountRegex = CreateObject("VBScript.RegExp")
        zeroCountRegex.Pattern = "^(0|" & U("96F6") & ")(\s*[" & _
            U("4E2A,7F38,53EA,5957,7EC4,8282,6392,4EBA") & "])?(\s*[/,;+" & _
            U("FF0F,FF0C,FF1B,3001") & "]\s*(0|" & U("96F6") & ")(\s*[" & _
            U("4E2A,7F38,53EA,5957,7EC4,8282,6392,4EBA") & "])?)*$"
        zeroCountRegex.Global = False
    End If

    If latinRegex.Test(valueText) Then
        RaiseParameterValueError 2120, "CountParameterText", reportText, _
            U("6570,91CF,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & reportText
    End If

    If (Not posDigitRegex.Test(valueText)) And (Not cnNumRegex.Test(valueText)) Then
        If (Not allowZero) Or (Not zeroCountRegex.Test(valueText)) Then
            RaiseParameterValueError 2120, "CountParameterText", reportText, _
                U("6570,91CF,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & reportText
        End If
    End If

    CountParameterText = valueText
End Function

' PERF: DashValue is called for every unmapped row, so it is decoded once.
Private Function DashValue() As String
    Static cachedValue As String
    If Len(cachedValue) = 0 Then cachedValue = U("2014,2014")
    DashValue = cachedValue
End Function

Private Function IsBlankLike(ByVal valueText As String) As Boolean
    Dim t As String
    Dim upperText As String

    t = TrimParameterText(valueText)
    If t = vbNullString Then
        IsBlankLike = True
        Exit Function
    End If

    upperText = UCase$(t)
    Select Case upperText
        Case "-", "--", "---", "/", _
             U("2014"), U("2014,2014"), _
             U("2013"), U("2013,2013"), _
             U("2015"), U("2015,2015"), _
             U("FF0D"), U("FF0D,FF0D"), _
             U("FF0F")
            IsBlankLike = True
    End Select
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
    Dim unitKind As Long
    Dim sawUnitlessMpa As Boolean
    Dim sawKpaScale As Boolean
    Dim allUnlabelled As Boolean
    Dim i As Long

    normalizedText = TrimParameterText(valueText)
    normalizedText = Replace(normalizedText, U("FF0C"), ",")
    normalizedText = Replace(normalizedText, U("FF1B"), ",")
    normalizedText = Replace(normalizedText, U("3001"), ",")
    normalizedText = Replace(normalizedText, U("FF0F"), ",")
    normalizedText = Replace(normalizedText, "/", ",")
    normalizedText = Replace(normalizedText, ";", ",")
    normalizedText = Replace(normalizedText, U("FF1A"), ":")
    pressureParts = Split(normalizedText, ",")
    allUnlabelled = True

    For i = LBound(pressureParts) To UBound(pressureParts)
        pressurePart = TrimParameterText(CStr(pressureParts(i)))
        If pressurePart = vbNullString Then
            RaisePressureNotRecognized valueText
        End If

        separatorPosition = InStr(1, pressurePart, ":", vbBinaryCompare)
        If separatorPosition > 0 Then
            allUnlabelled = False
            labelText = TrimParameterText(Left$(pressurePart, separatorPosition - 1))
            scalarText = TrimParameterText(Mid$(pressurePart, separatorPosition + 1))
            If labelText = vbNullString Or scalarText = vbNullString Then
                RaisePressureNotRecognized valueText
            End If
            pressurePart = labelText & ":" & _
                PressureScalarToMpa(scalarText, valueText, unitKind)
        Else
            pressurePart = PressureScalarToMpa(pressurePart, valueText, unitKind)
        End If

        If unitKind = 1 Then sawUnitlessMpa = True
        If unitKind = 2 Then sawKpaScale = True

        If resultText <> vbNullString Then resultText = resultText & ","
        resultText = resultText & pressurePart
    Next i

    ' Reject thousand-separator splits such as "1,280kPa" where unlabelled parts mix scales.
    If UBound(pressureParts) > LBound(pressureParts) And allUnlabelled And _
       sawUnitlessMpa And sawKpaScale Then

        RaiseParameterValueError 2113, "KpaToMpa", valueText, _
            U("538B,529B,503C,5355,4F4D,4E0D,660E,786E,FF0C,8BF7,5728,53C2,6570," & _
              "8868,4E2D,660E,786E,006B,0050,0061,6216,004D,0050,0061,FF1A") & valueText
    End If

    KpaToMpa = resultText
End Function

Private Function PressureScalarToMpa( _
    ByVal valueText As String, _
    ByVal originalValueText As String, _
    Optional ByRef unitKind As Long = 0) As String

    Static decimalRegex As Object
    Dim normalizedText As String
    Dim numericText As String
    Dim numericValue As Double
    Dim containsKpa As Boolean
    Dim containsMpa As Boolean
    Dim containsPa As Boolean

    unitKind = 0
    normalizedText = LCase$(TrimParameterText(valueText))
    containsKpa = (InStr(1, normalizedText, "kpa", vbTextCompare) > 0)
    containsMpa = (InStr(1, normalizedText, "mpa", vbTextCompare) > 0)
    If containsKpa And containsMpa Then
        RaisePressureNotRecognized originalValueText
    End If

    numericText = Replace(normalizedText, "kpa", vbNullString, 1, -1, vbTextCompare)
    numericText = Replace(numericText, "mpa", vbNullString, 1, -1, vbTextCompare)
    If Not containsKpa And Not containsMpa Then
        If Right$(numericText, 2) = "pa" Then
            containsPa = True
            numericText = Left$(numericText, Len(numericText) - 2)
        End If
    End If
    numericText = TrimParameterText(numericText)

    If decimalRegex Is Nothing Then
        Set decimalRegex = CreateObject("VBScript.RegExp")
        decimalRegex.Pattern = "^[-+]?[0-9]+(\.[0-9]+)?$"
        decimalRegex.Global = False
    End If

    If Not decimalRegex.Test(numericText) Then
        RaisePressureNotRecognized originalValueText
    End If

    numericValue = Val(numericText)

    If containsPa Then
        If numericValue <= 0# Or numericValue > 5000000# Then
            RaiseParameterValueError 2112, "PressureScalarToMpa", originalValueText, _
                U("538B,529B,503C,8D85,51FA,5408,7406,8303,56F4,FF1A") & originalValueText
        End If
        numericValue = numericValue / 1000000#
        unitKind = 3
    Else
        If numericValue <= 0# Or numericValue > 5000# Then
            RaiseParameterValueError 2112, "PressureScalarToMpa", originalValueText, _
                U("538B,529B,503C,8D85,51FA,5408,7406,8303,56F4,FF1A") & originalValueText
        End If

        If containsKpa Then
            numericValue = numericValue / 1000#
            unitKind = 2
        ElseIf containsMpa Then
            unitKind = 3
        ElseIf numericValue <= 5# Then
            unitKind = 1
        ElseIf numericValue >= 20# Then
            numericValue = numericValue / 1000#
            unitKind = 2
        Else
            RaiseParameterValueError 2113, "PressureScalarToMpa", originalValueText, _
                U("538B,529B,503C,5355,4F4D,4E0D,660E,786E,FF0C,8BF7,5728,53C2,6570," & _
                  "8868,4E2D,660E,786E,006B,0050,0061,6216,004D,0050,0061,FF1A") & _
                originalValueText
        End If
    End If

    PressureScalarToMpa = FormatDecimalClean(numericValue, 3)
End Function

Private Sub RaisePressureNotRecognized(ByVal valueText As String)

    RaiseParameterValueError 2111, "RaisePressureNotRecognized", valueText, _
        U("538B,529B,503C,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5,53C2,6570," & _
          "53CA,5355,4F4D,FF1A") & valueText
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

    If IsBlankLike(valueText) Then
        SplitValuePart = DashValue()
        Exit Function
    End If
    If IsNaPlaceholderToken(valueText) Then
        RaiseParameterValueError 2119, "SplitValuePart", valueText, _
            U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & valueText
    End If

    normalized = Replace(valueText, U("FF0F"), "/")
    parts = Split(normalized, "/")
    If partIndex >= 1 And partIndex <= UBound(parts) + 1 Then
        SplitValuePart = TrimParameterText(CStr(parts(partIndex - 1)))
    Else
        SplitValuePart = DashValue()
    End If
    If IsBlankLike(SplitValuePart) Then SplitValuePart = DashValue()
End Function

Private Function NumberBeforeMm(ByVal valueText As String) As String
    Static mmRegex As Object
    Static slashNumRegex As Object
    Static commaMmRegex As Object
    Static commaBetweenNumsRegex As Object
    Static badUnitRegex As Object
    Dim trimmed As String
    Dim matches As Object
    Dim matchPos As Long

    trimmed = TrimParameterText(valueText)
    If IsBlankLike(trimmed) Then
        NumberBeforeMm = DashValue()
        Exit Function
    End If

    If mmRegex Is Nothing Then
        Set mmRegex = CreateObject("VBScript.RegExp")
        mmRegex.Pattern = "([0-9]+(\.[0-9]+)?)\s*mm"
        mmRegex.IgnoreCase = True
        mmRegex.Global = True
    End If
    If slashNumRegex Is Nothing Then
        Set slashNumRegex = CreateObject("VBScript.RegExp")
        slashNumRegex.Pattern = "^[+]?[0-9]+(\.[0-9]+)?(\s*mm)?(\s*[/+" & _
            U("FF0F") & "]\s*[+]?[0-9]+(\.[0-9]+)?(\s*mm)?)*$"
        slashNumRegex.IgnoreCase = True
        slashNumRegex.Global = False
    End If
    If commaMmRegex Is Nothing Then
        Set commaMmRegex = CreateObject("VBScript.RegExp")
        commaMmRegex.Pattern = "^[+]?[0-9]+(\.[0-9]+)?\s*mm(\s*[,;" & _
            U("FF0C,FF1B,3001") & "]\s*[+]?[0-9]+(\.[0-9]+)?\s*mm)+$"
        commaMmRegex.IgnoreCase = True
        commaMmRegex.Global = False
    End If
    If commaBetweenNumsRegex Is Nothing Then
        Set commaBetweenNumsRegex = CreateObject("VBScript.RegExp")
        commaBetweenNumsRegex.Pattern = "[0-9]\s*[," & U("FF0C") & _
            "]\s*[+]?[0-9]+(\.[0-9]+)?\s*mm"
        commaBetweenNumsRegex.IgnoreCase = True
        commaBetweenNumsRegex.Global = False
    End If
    If badUnitRegex Is Nothing Then
        Set badUnitRegex = CreateObject("VBScript.RegExp")
        badUnitRegex.Pattern = "[0-9]\s*(cm|dm|km|m\b)"
        badUnitRegex.IgnoreCase = True
        badUnitRegex.Global = False
    End If

    If Left$(trimmed, 1) = "-" Or Left$(trimmed, 1) = U("FF0D") Or _
       badUnitRegex.Test(trimmed) Then

        RaiseParameterValueError 2117, "NumberBeforeMm", valueText, _
            U("8DDD,79BB,53C2,6570,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5," & _
              "6570,503C,53CA,5355,4F4D,0028,006D,006D,0029,FF1A") & valueText
    End If

    If slashNumRegex.Test(trimmed) Or commaMmRegex.Test(trimmed) Then
        Set matches = mmRegex.Execute(trimmed)
        If matches.Count = 1 And _
           InStr(1, trimmed, "/", vbBinaryCompare) = 0 And _
           InStr(1, trimmed, "+", vbBinaryCompare) = 0 And _
           InStr(1, trimmed, U("FF0F"), vbBinaryCompare) = 0 Then
            NumberBeforeMm = CStr(matches(0).SubMatches(0))
        Else
            NumberBeforeMm = TrimParameterText(Replace(trimmed, "mm", vbNullString, 1, -1, vbTextCompare))
        End If
        Exit Function
    End If

    Set matches = mmRegex.Execute(trimmed)
    If matches.Count = 1 Then
        If commaBetweenNumsRegex.Test(trimmed) Then
            RaiseParameterValueError 2117, "NumberBeforeMm", valueText, _
                U("8DDD,79BB,53C2,6570,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5," & _
                  "6570,503C,53CA,5355,4F4D,0028,006D,006D,0029,FF1A") & valueText
        End If
        matchPos = CLng(matches(0).FirstIndex)
        If matchPos > 0 Then
            If Mid$(trimmed, matchPos, 1) = "-" Or _
               Mid$(trimmed, matchPos, 1) = U("FF0D") Or _
               Mid$(trimmed, matchPos, 1) = "," Then
                RaiseParameterValueError 2117, "NumberBeforeMm", valueText, _
                    U("8DDD,79BB,53C2,6570,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5," & _
                      "6570,503C,53CA,5355,4F4D,0028,006D,006D,0029,FF1A") & valueText
            End If
        End If
        NumberBeforeMm = CStr(matches(0).SubMatches(0))
        Exit Function
    ElseIf matches.Count > 1 Then
        Dim multiMmResult As String
        If TryExtractMultiClauseMm(trimmed, mmRegex, badUnitRegex, multiMmResult) Then
            NumberBeforeMm = multiMmResult
            Exit Function
        End If
    End If

    RaiseParameterValueError 2117, "NumberBeforeMm", valueText, _
        U("8DDD,79BB,53C2,6570,65E0,6CD5,8BC6,522B,FF0C,8BF7,68C0,67E5," & _
          "6570,503C,53CA,5355,4F4D,0028,006D,006D,0029,FF1A") & valueText
End Function

Private Function TryExtractMultiClauseMm( _
    ByVal trimmedText As String, _
    ByVal mmRegex As Object, _
    ByVal badUnitRegex As Object, _
    ByRef extractedText As String) As Boolean

    Static labeledMmRegex As Object
    Dim normalizedClauses As String
    Dim clauses As Variant
    Dim clauseText As String
    Dim clauseMatches As Object
    Dim labeledMatches As Object
    Dim i As Long
    Dim firstIdx As Long
    Dim prevChar As String
    Dim numberOut As String
    Dim labeledOut As String
    Dim allLabeled As Boolean

    extractedText = vbNullString
    normalizedClauses = Replace(trimmedText, U("FF0C"), ",")
    normalizedClauses = Replace(normalizedClauses, U("FF1B"), ",")
    normalizedClauses = Replace(normalizedClauses, ";", ",")
    normalizedClauses = Replace(normalizedClauses, U("3001"), ",")
    clauses = Split(normalizedClauses, ",")
    If UBound(clauses) < 1 Then Exit Function

    If labeledMmRegex Is Nothing Then
        Set labeledMmRegex = CreateObject("VBScript.RegExp")
        labeledMmRegex.Pattern = "^([^:" & U("FF1A") & "]+)[" & ":" & U("FF1A") & _
            "]\s*[+]?([0-9]+(\.[0-9]+)?)\s*mm$"
        labeledMmRegex.IgnoreCase = True
        labeledMmRegex.Global = False
    End If

    allLabeled = True
    For i = LBound(clauses) To UBound(clauses)
        clauseText = TrimParameterText(CStr(clauses(i)))
        If IsBlankLike(clauseText) Then Exit Function
        If Left$(clauseText, 1) = "-" Or Left$(clauseText, 1) = U("FF0D") Or _
           badUnitRegex.Test(clauseText) Then
            Exit Function
        End If

        Set clauseMatches = mmRegex.Execute(clauseText)
        If clauseMatches.Count <> 1 Then Exit Function
        firstIdx = CLng(clauseMatches(0).FirstIndex)
        If firstIdx > 0 Then
            prevChar = Mid$(clauseText, firstIdx, 1)
            If prevChar = "-" Or prevChar = U("FF0D") Or prevChar = "," Then Exit Function
        End If

        If numberOut <> vbNullString Then numberOut = numberOut & ","
        numberOut = numberOut & CStr(clauseMatches(0).SubMatches(0))

        If allLabeled Then
            Set labeledMatches = labeledMmRegex.Execute(clauseText)
            If labeledMatches.Count = 1 Then
                If labeledOut <> vbNullString Then labeledOut = labeledOut & ","
                labeledOut = labeledOut & TrimParameterText(CStr(labeledMatches(0).SubMatches(0))) & _
                    ":" & CStr(labeledMatches(0).SubMatches(1))
            Else
                allLabeled = False
            End If
        End If
    Next i

    If allLabeled And labeledOut <> vbNullString Then
        extractedText = labeledOut
    Else
        extractedText = numberOut
    End If
    TryExtractMultiClauseMm = True
End Function

Private Function ValueAfterSlash(ByVal valueText As String) As String
    Static volRegex As Object
    Dim segments As Variant
    Dim segCount As Long
    Dim i As Long
    Dim segText As String
    Dim prefixText As String
    Dim colonText As String
    Dim bodyText As String
    Dim bodyParts As Variant
    Dim rawPart As String
    Dim cleanedPart As String
    Dim resultText As String

    If IsBlankLike(valueText) Then
        ValueAfterSlash = DashValue()
        Exit Function
    End If
    If IsNaPlaceholderToken(valueText) Then
        RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
            U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
              "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
            valueText
    End If

    If volRegex Is Nothing Then
        Set volRegex = CreateObject("VBScript.RegExp")
        volRegex.Pattern = "^[+]?[0-9]+(\.[0-9]+)?(\s*ml)?(\s*[+*" & _
            U("00D7") & "]\s*[+]?[0-9]+(\.[0-9]+)?(\s*ml)?)*$"
        volRegex.IgnoreCase = True
        volRegex.Global = False
    End If

    segments = SplitSizeVolumeSegments(valueText)
    segCount = UBound(segments) - LBound(segments) + 1

    For i = LBound(segments) To UBound(segments)
        segText = TrimParameterText(CStr(segments(i)))
        If IsBlankLike(segText) Or IsNaPlaceholderToken(segText) Then
            RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
                U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
                  "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
                valueText
        End If

        Dim hasColon As Boolean
        SplitSegmentPrefixAndBody segText, prefixText, colonText, bodyText, hasColon
        If (hasColon And IsBlankLike(prefixText)) Or _
           IsBlankLike(bodyText) Or IsNaPlaceholderToken(bodyText) Then
            RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
                U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
                  "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
                valueText
        End If
        bodyParts = Split(Replace(bodyText, U("FF0F"), "/"), "/")
        If UBound(bodyParts) <> 1 Then
            RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
                U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
                  "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
                valueText
        End If

        rawPart = TrimParameterText(CStr(bodyParts(1)))
        If IsBlankLike(rawPart) Then
            If segCount = 1 And prefixText = vbNullString And _
               IsBlankLike(TrimParameterText(CStr(bodyParts(0)))) Then
                ValueAfterSlash = DashValue()
                Exit Function
            End If
            RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
                U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
                  "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
                valueText
        End If

        If Not volRegex.Test(rawPart) Then
            RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
                U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
                  "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
                valueText
        End If

        cleanedPart = TrimParameterText(Replace(rawPart, "mL", vbNullString, 1, -1, vbTextCompare))
        If Val(cleanedPart) <= 0# Then
            RaiseParameterValueError 2118, "ValueAfterSlash", valueText, _
                U("8F7D,4F53,4F53,79EF,002F,5BB9,79EF,65E0,6CD5,8BC6,522B,FF0C," & _
                  "8BF7,68C0,67E5,6570,503C,53CA,5355,4F4D,0028,006D,004C,0029,FF1A") & _
                valueText
        End If

        If resultText <> vbNullString Then resultText = resultText & ","
        If prefixText <> vbNullString Then
            resultText = resultText & prefixText & colonText & cleanedPart
        Else
            resultText = resultText & cleanedPart
        End If
    Next i

    ValueAfterSlash = resultText
End Function

Private Function SplitSizeVolumeSegments(ByVal valueText As String) As Variant
    Dim normalized As String

    normalized = Replace(valueText, U("FF0C"), ",")
    normalized = Replace(normalized, U("FF1B"), ",")
    normalized = Replace(normalized, ";", ",")
    normalized = Replace(normalized, U("3001"), ",")
    SplitSizeVolumeSegments = Split(normalized, ",")
End Function

Private Sub SplitSegmentPrefixAndBody( _
    ByVal segText As String, _
    ByRef prefixText As String, _
    ByRef colonText As String, _
    ByRef bodyText As String, _
    Optional ByRef hasColon As Boolean = False)

    Dim asciiColon As Long
    Dim fullColon As Long
    Dim colonPos As Long

    prefixText = vbNullString
    colonText = vbNullString
    hasColon = False
    asciiColon = InStr(1, segText, ":", vbBinaryCompare)
    fullColon = InStr(1, segText, U("FF1A"), vbBinaryCompare)
    If asciiColon > 0 And (fullColon = 0 Or asciiColon < fullColon) Then
        colonPos = asciiColon
    Else
        colonPos = fullColon
    End If

    If colonPos > 0 Then
        hasColon = True
        prefixText = TrimParameterText(Left$(segText, colonPos - 1))
        colonText = Mid$(segText, colonPos, 1)
        bodyText = TrimParameterText(Mid$(segText, colonPos + 1))
    Else
        bodyText = segText
    End If
End Sub

Private Function TextContainsAsciiDigit(ByVal valueText As String) As Boolean
    Dim idx As Long
    Dim chCode As Integer

    For idx = 1 To Len(valueText)
        chCode = AscW(Mid$(valueText, idx, 1))
        If chCode >= 48 And chCode <= 57 Then
            TextContainsAsciiDigit = True
            Exit Function
        End If
    Next idx
End Function

Private Function ExtractSizeFromSizeVolumeText(ByVal sizeValue As String) As String
    Dim segments As Variant
    Dim segCount As Long
    Dim i As Long
    Dim segText As String
    Dim prefixText As String
    Dim colonText As String
    Dim bodyText As String
    Dim hasColon As Boolean
    Dim bodyParts As Variant
    Dim sizePart As String
    Dim resultText As String

    If IsBlankLike(sizeValue) Then
        ExtractSizeFromSizeVolumeText = DashValue()
        Exit Function
    End If
    If IsNaPlaceholderToken(sizeValue) Then
        RaiseParameterValueError 2119, "ExtractSizeFromSizeVolumeText", sizeValue, _
            U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & sizeValue
    End If

    segments = SplitSizeVolumeSegments(sizeValue)
    segCount = UBound(segments) - LBound(segments) + 1

    For i = LBound(segments) To UBound(segments)
        segText = TrimParameterText(CStr(segments(i)))
        If IsBlankLike(segText) Or IsNaPlaceholderToken(segText) Then
            RaiseParameterValueError 2119, "ExtractSizeFromSizeVolumeText", sizeValue, _
                U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & sizeValue
        End If

        SplitSegmentPrefixAndBody segText, prefixText, colonText, bodyText, hasColon
        If (hasColon And IsBlankLike(prefixText)) Or _
           IsBlankLike(bodyText) Or IsNaPlaceholderToken(bodyText) Then
            RaiseParameterValueError 2119, "ExtractSizeFromSizeVolumeText", sizeValue, _
                U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & sizeValue
        End If

        bodyParts = Split(Replace(bodyText, U("FF0F"), "/"), "/")
        If UBound(bodyParts) > 1 Then
            RaiseParameterValueError 2119, "ExtractSizeFromSizeVolumeText", sizeValue, _
                U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & sizeValue
        End If

        sizePart = TrimParameterText(CStr(bodyParts(0)))
        If IsBlankLike(sizePart) Then
            If segCount = 1 And Not hasColon Then
                ExtractSizeFromSizeVolumeText = DashValue()
                Exit Function
            End If
            RaiseParameterValueError 2119, "ExtractSizeFromSizeVolumeText", sizeValue, _
                U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & sizeValue
        End If

        If Not TextContainsAsciiDigit(sizePart) Then
            RaiseParameterValueError 2119, "ExtractSizeFromSizeVolumeText", sizeValue, _
                U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                  "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & sizeValue
        End If

        If resultText <> vbNullString Then resultText = resultText & ","
        If prefixText <> vbNullString Then
            resultText = resultText & prefixText & colonText & sizePart
        Else
            resultText = resultText & sizePart
        End If
    Next i

    ExtractSizeFromSizeVolumeText = resultText
End Function

Private Function CatalystSizeAndDefaultShape( _
    ByVal sizeCellValue As String, _
    ByVal defaultShape As String) As String

    If IsBlankLike(sizeCellValue) Then
        CatalystSizeAndDefaultShape = DashValue()
    Else
        CatalystSizeAndDefaultShape = SizeAndShape(sizeCellValue, defaultShape)
    End If
End Function

Private Function SizeAndShape(ByVal sizeValue As String, ByVal shapeValue As String) As String
    Dim sizeText As String
    Dim shapeMissing As Boolean
    Dim sizeMissing As Boolean

    If IsBlankLike(sizeValue) And IsBlankLike(shapeValue) Then
        SizeAndShape = DashValue()
        Exit Function
    End If

    sizeText = ExtractSizeFromSizeVolumeText(sizeValue)
    sizeMissing = IsBlankLike(sizeText)
    shapeMissing = IsBlankLike(shapeValue)

    If IsNaPlaceholderToken(shapeValue) Then
        RaiseParameterValueError 2119, "SizeAndShape", _
            IIf(sizeMissing, DashValue(), sizeText) & U("FF1B") & shapeValue, _
            U("53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & shapeValue
    End If

    If sizeMissing And shapeMissing Then
        SizeAndShape = DashValue()
    ElseIf sizeMissing Then
        SizeAndShape = DashValue() & U("FF1B") & shapeValue
    ElseIf shapeMissing Then
        SizeAndShape = sizeText & U("FF1B") & DashValue()
    Else
        SizeAndShape = sizeText & U("FF1B") & shapeValue
    End If
End Function

Private Function CountSeparatedItems(ByVal valueText As String) As String

    Dim normalized As String
    Dim parts As Variant
    Dim partText As String
    Dim i As Long
    Dim countValue As Long

    If IsBlankLike(valueText) Then
        CountSeparatedItems = DashValue()
        Exit Function
    End If
    If IsNotApplicableWord(valueText) Or IsNaPlaceholderToken(valueText) Then
        RaiseParameterValueError 2120, "CountSeparatedItems", valueText, _
            U("6570,91CF,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & valueText
    End If

    normalized = Replace(valueText, U("FF0F"), "/")
    normalized = Replace(normalized, U("FF1B"), "/")
    normalized = Replace(normalized, ";", "/")
    normalized = Replace(normalized, U("3001"), "/")
    normalized = Replace(normalized, ",", "/")
    normalized = Replace(normalized, U("FF0C"), "/")
    parts = Split(normalized, "/")

    For i = LBound(parts) To UBound(parts)
        partText = TrimParameterText(CStr(parts(i)))
        If Not IsBlankLike(partText) Then
            If IsNotApplicableWord(partText) Or IsNaPlaceholderToken(partText) Then
                RaiseParameterValueError 2120, "CountSeparatedItems", valueText, _
                    U("6570,91CF,53C2,6570,683C,5F0F,9519,8BEF,FF0C," & _
                      "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & valueText
            End If
            countValue = countValue + 1
        End If
    Next i

    If countValue = 0 Then
        CountSeparatedItems = DashValue()
    Else
        CountSeparatedItems = CStr(countValue)
    End If
End Function

Private Function SplitMotorTokens(ByVal sourceText As String) As Variant
    Dim normalized As String
    Dim parts As Variant
    Dim i As Long

    ' Protect "r/min" before normalizing slash/semicolon delimiters.
    normalized = Replace(sourceText, "r/min", "r" & Chr$(1) & "min", 1, -1, vbTextCompare)
    normalized = Replace(normalized, "r" & U("FF0F") & "min", _
        "r" & Chr$(1) & "min", 1, -1, vbTextCompare)
    normalized = Replace(normalized, U("FF0F"), "/")
    normalized = Replace(normalized, U("FF1B"), "/")
    normalized = Replace(normalized, ";", "/")
    normalized = Replace(normalized, U("3001"), "/")
    normalized = Replace(normalized, U("FF0C"), "/")
    normalized = Replace(normalized, ",", "/")

    parts = Split(normalized, "/")
    For i = LBound(parts) To UBound(parts)
        parts(i) = Replace(CStr(parts(i)), "r" & Chr$(1) & "min", "r/min")
    Next i

    SplitMotorTokens = parts
End Function

Private Function ResolveRatedMotorForExport(ByVal ws As Worksheet) As String
    Dim rawPowerSpeed As String
    Dim rawTorque As String
    Dim psErr As Boolean
    Dim tqErr As Boolean

    rawPowerSpeed = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,989D,5B9A,529F,7387,002F,8F6C,901F," & _
          "0028,004B,0077,002F,0028,0072,002F,006D,0069,006E,0029,0029"), _
        2, 8, psErr)
    rawTorque = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029"), _
        2, 8, tqErr)

    If (Not psErr) And (Not tqErr) Then
        If IsBlankLike(rawPowerSpeed) And IsBlankLike(rawTorque) Then
            ResolveRatedMotorForExport = DashValue()
            Exit Function
        End If
    End If

    ResolveRatedMotorForExport = ReadRatedMotorCombination(ws)
End Function

Private Function CombineRatedMotor(ByVal ws As Worksheet) As String

    Dim powerSpeed As Variant
    Dim torqueParts As Variant
    Dim powerSpeedText As String
    Dim torqueText As String
    Dim motorCount As Long
    Dim i As Long
    Dim pClean As String
    Dim sClean As String
    Dim tClean As String
    Dim resultText As String

    powerSpeedText = RatedMotorPowerSpeedText(ws)
    torqueText = MotorTorqueText(ws)
    powerSpeed = SplitMotorTokens(powerSpeedText)
    torqueParts = SplitMotorTokens(torqueText)
    motorCount = (UBound(powerSpeed) + 1) \ 2

    For i = 0 To motorCount - 1
        Call IsValidMotorScalarToken(CStr(powerSpeed(i * 2)), pClean)
        Call IsValidMotorScalarToken(CStr(powerSpeed(i * 2 + 1)), sClean)
        Call IsValidMotorScalarToken(SafePart(torqueParts, i), tClean)
        If pClean = vbNullString Then pClean = TrimParameterText(CStr(powerSpeed(i * 2)))
        If sClean = vbNullString Then sClean = TrimParameterText(CStr(powerSpeed(i * 2 + 1)))
        If tClean = vbNullString Then tClean = SafePart(torqueParts, i)
        If resultText <> vbNullString Then resultText = resultText & U("FF1B")
        resultText = resultText & pClean & "/" & sClean & "/" & tClean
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
    Dim rawPowerSpeed As String
    Dim rawTorque As String
    Dim powerSpeedText As String
    Dim torqueText As String
    Dim previewText As String
    Dim psErr As Boolean
    Dim tqErr As Boolean
    Dim i As Long

    rawPowerSpeed = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,989D,5B9A,529F,7387,002F,8F6C,901F," & _
          "0028,004B,0077,002F,0028,0072,002F,006D,0069,006E,0029,0029"), _
        2, 8, psErr)
    rawTorque = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029"), _
        2, 8, tqErr)
    previewText = JoinMotorRawPreview(rawPowerSpeed, rawTorque)

    On Error GoTo CaptureMotorCellFailure
    powerSpeedText = RatedMotorPowerSpeedText(ws)
    torqueText = MotorTorqueText(ws)
    On Error GoTo 0

    If IsBlankLike(powerSpeedText) Or IsBlankLike(torqueText) Then
        RaiseParameterValueError 2105, "ValidateRequiredEnergyParameters", _
            previewText, _
            U("989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C," & _
              "8F6C,77E9,4E3A,5FC5,586B,9879,3002")
    End If

    powerSpeed = SplitMotorTokens(powerSpeedText)
    torqueParts = SplitMotorTokens(torqueText)
    If (UBound(powerSpeed) + 1) Mod 2 <> 0 Or _
       UBound(torqueParts) + 1 <> (UBound(powerSpeed) + 1) \ 2 Then

        RaiseParameterValueError 2106, "ValidateRequiredEnergyParameters", _
            previewText, _
            U("989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C," & _
              "8F6C,77E9,5FC5,987B,6784,6210,5B8C,6574,6570,503C,53C2,6570,7EC4,3002")
    End If

    For i = LBound(powerSpeed) To UBound(powerSpeed)
        If Not IsValidMotorScalarToken(CStr(powerSpeed(i))) Then
            RaiseParameterValueError 2106, "ValidateRequiredEnergyParameters", _
                previewText, _
                U("989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C," & _
                  "8F6C,77E9,5FC5,987B,6784,6210,5B8C,6574,6570,503C,53C2,6570,7EC4,3002")
        End If
    Next i

    For i = LBound(torqueParts) To UBound(torqueParts)
        If Not IsValidMotorScalarToken(CStr(torqueParts(i))) Then
            RaiseParameterValueError 2106, "ValidateRequiredEnergyParameters", _
                previewText, _
                U("989D,5B9A,7535,673A,529F,7387,3001,8F6C,901F,548C," & _
                  "8F6C,77E9,5FC5,987B,6784,6210,5B8C,6574,6570,503C,53C2,6570,7EC4,3002")
        End If
    Next i
    Exit Sub

CaptureMotorCellFailure:
    mPendingErrorValueText = previewText
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Private Function JoinMotorRawPreview( _
    ByVal rawPowerSpeed As String, _
    ByVal rawTorque As String) As String

    Dim psDisplay As String
    Dim tqDisplay As String

    If IsBlankLike(rawPowerSpeed) And IsBlankLike(rawTorque) Then Exit Function
    If IsBlankLike(rawPowerSpeed) Then
        psDisplay = DashValue()
    Else
        psDisplay = rawPowerSpeed
    End If
    If IsBlankLike(rawTorque) Then
        tqDisplay = DashValue()
    Else
        tqDisplay = rawTorque
    End If
    JoinMotorRawPreview = psDisplay & U("FF1B") & tqDisplay
End Function

Private Function IsValidMotorScalarToken( _
    ByVal tokenText As String, _
    Optional ByRef cleanNumber As String = vbNullString) As Boolean

    Static regex As Object
    Dim t As String
    Dim matches As Object

    cleanNumber = vbNullString
    t = TrimParameterText(tokenText)
    If IsBlankLike(t) Then Exit Function

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "^[+]?([0-9]+(\.[0-9]+)?)\s*(kw|r/min|rpm|n" & _
            U("00B7") & "m|nm)?$"
        regex.IgnoreCase = True
        regex.Global = False
    End If

    Set matches = regex.Execute(t)
    If matches.Count = 0 Then Exit Function
    If Val(CStr(matches(0).SubMatches(0))) > 0# Then
        cleanNumber = CStr(matches(0).SubMatches(0))
        IsValidMotorScalarToken = True
    End If
End Function

Private Function CombinePeakMotor(ByVal ws As Worksheet) As String

    Dim rawPower As String
    Dim rawSpeed As String
    Dim rawTorque As String
    Dim pErr As Boolean
    Dim sErr As Boolean
    Dim tErr As Boolean
    Dim powerText As String
    Dim speedText As String
    Dim torqueText As String
    Dim powerParts As Variant
    Dim speedParts As Variant
    Dim torqueParts As Variant
    Dim itemCount As Long
    Dim i As Long
    Dim pToken As String
    Dim sToken As String
    Dim tToken As String
    Dim pClean As String
    Dim sClean As String
    Dim tClean As String
    Dim validText As String
    Dim rawPreviewText As String
    Dim hasInvalid As Boolean

    rawPower = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,529F,7387,0028,006B,0057,0029"), 15, 22, pErr)
    rawSpeed = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,8F6C,901F,0028,0072,002F,006D,0069,006E,0029"), _
        15, 22, sErr)
    rawTorque = RawParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029"), 2, 8, tErr)

    If (Not pErr) And (Not sErr) And (Not tErr) Then
        If IsBlankLike(rawPower) And IsBlankLike(rawSpeed) And IsBlankLike(rawTorque) Then
            CombinePeakMotor = DashValue()
            Exit Function
        End If
    End If

    If IsBlankLike(rawPower) And Not pErr Then
        powerText = DashValue()
    Else
        powerText = rawPower
    End If
    If IsBlankLike(rawSpeed) And Not sErr Then
        speedText = DashValue()
    Else
        speedText = rawSpeed
    End If
    If IsBlankLike(rawTorque) And Not tErr Then
        torqueText = DashValue()
    Else
        torqueText = rawTorque
    End If

    powerParts = SplitMotorTokens(powerText)
    speedParts = SplitMotorTokens(speedText)
    torqueParts = SplitMotorTokens(torqueText)

    itemCount = MaxLong(UBound(powerParts) + 1, _
        MaxLong(UBound(speedParts) + 1, UBound(torqueParts) + 1))

    If (UBound(powerParts) + 1 <> itemCount) Or _
       (UBound(speedParts) + 1 <> itemCount) Or _
       (UBound(torqueParts) + 1 <> itemCount) Or _
       pErr Or sErr Or tErr Then

        hasInvalid = True
    End If

    For i = 0 To itemCount - 1
        pToken = SafePart(powerParts, i)
        sToken = SafePart(speedParts, i)
        tToken = SafePart(torqueParts, i)
        If (Not IsValidMotorScalarToken(pToken, pClean)) Or _
           (Not IsValidMotorScalarToken(sToken, sClean)) Or _
           (Not IsValidMotorScalarToken(tToken, tClean)) Then
            hasInvalid = True
        End If
        If rawPreviewText <> vbNullString Then rawPreviewText = rawPreviewText & U("FF1B")
        rawPreviewText = rawPreviewText & pToken & "/" & sToken & "/" & tToken
        If validText <> vbNullString Then validText = validText & U("FF1B")
        validText = validText & pClean & "/" & sClean & "/" & tClean
    Next i

    If pErr Or sErr Or tErr Then
        On Error GoTo CapturePeakCellFailure
        Call ParameterValueByLabel(ws, _
            U("7535,52A8,673A,6700,5927,529F,7387,0028,006B,0057,0029"), 15, 22)
        Call ParameterValueByLabel(ws, _
            U("7535,52A8,673A,6700,5927,8F6C,901F," & _
              "0028,0072,002F,006D,0069,006E,0029"), 15, 22)
        Call MotorTorqueText(ws)
        On Error GoTo 0
    End If

    If hasInvalid Then
        RaiseParameterValueError 2116, "CombinePeakMotor", rawPreviewText, _
            U("5CF0,503C,7535,673A,529F,7387,3001,8F6C,901F,548C," & _
              "8F6C,77E9,5FC5,987B,6784,6210,5B8C,6574,6570,503C,53C2,6570,7EC4,3002")
    End If

    CombinePeakMotor = validText
    Exit Function

CapturePeakCellFailure:
    mPendingErrorValueText = rawPreviewText
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

Public Function ReadPeakMotorCombination(ByVal ws As Worksheet) As String

    ReadPeakMotorCombination = CombinePeakMotor(ws)
End Function

Private Function RatedMotorPowerSpeedText(ByVal ws As Worksheet) As String

    RatedMotorPowerSpeedText = ParameterValueByLabel(ws, _
        U("7535,52A8,673A,989D,5B9A,529F,7387,002F,8F6C,901F," & _
          "0028,004B,0077,002F,0028,0072,002F,006D,0069,006E,0029,0029"), _
        2, 8)
End Function

Private Function MotorTorqueText(ByVal ws As Worksheet) As String

    MotorTorqueText = ParameterValueByLabel(ws, _
        U("7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029"), _
        2, 8)
End Function

Private Function ParameterCellAddress( _
    ByVal ws As Worksheet, _
    ByVal labelCandidates As Variant, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long, _
    ByVal fallbackAddress As String) As String

    Dim rowIndex As Long
    Dim candidate As Variant

    If IsArray(labelCandidates) Then
        For Each candidate In labelCandidates
            rowIndex = FindParameterRowByLabel(ws, CStr(candidate), labelColumn)
            If rowIndex > 0 Then
                ParameterCellAddress = ws.Cells(rowIndex, valueColumn).Address(False, False)
                Exit Function
            End If
        Next candidate
    Else
        rowIndex = FindParameterRowByLabel(ws, CStr(labelCandidates), labelColumn)
        If rowIndex > 0 Then
            ParameterCellAddress = ws.Cells(rowIndex, valueColumn).Address(False, False)
            Exit Function
        End If
    End If

    ParameterCellAddress = fallbackAddress
End Function

Private Function OptionalParameterCellValue( _
    ByVal ws As Worksheet, _
    ByVal labelCandidates As Variant, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long) As String

    Dim targetAddr As String

    targetAddr = ParameterCellAddress( _
        ws, labelCandidates, labelColumn, valueColumn, vbNullString)
    If targetAddr = vbNullString Then
        OptionalParameterCellValue = DashValue()
    Else
        OptionalParameterCellValue = CellValue(ws, targetAddr)
    End If
End Function

Private Function ResolveMotorInstallCount(ByVal ws As Worksheet) As String

    Dim dedicatedAddr As String
    Dim motorModelAddr As String

    dedicatedAddr = ParameterCellAddress(ws, _
        U("9A71,52A8,7535,673A,5B89,88C5,6570,91CF"), 2, 8, vbNullString)
    If dedicatedAddr <> vbNullString Then
        ResolveMotorInstallCount = CountParameterText(CellValue(ws, dedicatedAddr), True)
        Exit Function
    End If

    motorModelAddr = ParameterCellAddress(ws, _
        Array(U("7535,52A8,673A,68B0,578B,53F7"), _
              U("7535,52A8,673A,578B,53F7")), 2, 8, "H120")
    ResolveMotorInstallCount = CountSeparatedItems(CellValue(ws, motorModelAddr))
End Function

Private Function ParameterValueByLabel( _
    ByVal ws As Worksheet, _
    ByVal labelText As String, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long) As String

    Dim rowIndex As Long

    rowIndex = FindParameterRowByLabel(ws, labelText, labelColumn)
    If rowIndex > 0 Then
        ParameterValueByLabel = CellValue(ws, _
            ws.Cells(rowIndex, valueColumn).Address(False, False))
    Else
        ParameterValueByLabel = DashValue()
    End If
End Function

Private Function RawParameterValueByLabel( _
    ByVal ws As Worksheet, _
    ByVal labelText As String, _
    ByVal labelColumn As Long, _
    ByVal valueColumn As Long, _
    Optional ByRef isFormulaErr As Boolean = False) As String

    Dim rowIndex As Long

    isFormulaErr = False
    rowIndex = FindParameterRowByLabel(ws, labelText, labelColumn)
    If rowIndex > 0 Then
        RawParameterValueByLabel = RawCellTextNonThrowing(ws, _
            ws.Cells(rowIndex, valueColumn).Address(False, False), isFormulaErr)
    End If
End Function

Private Sub BeginParameterSheetCache(ByVal ws As Worksheet)
    Dim usedRng As Range
    Dim endRow As Long
    Dim endCol As Long

    ClearParameterSheetCache
    If ws Is Nothing Then Exit Sub

    On Error GoTo CacheUnavailable
    Set usedRng = ws.UsedRange
    If usedRng Is Nothing Then Exit Sub

    endRow = usedRng.Row + usedRng.Rows.Count - 1
    endCol = usedRng.Column + usedRng.Columns.Count - 1
    If endRow < 1 Or endCol < 1 Then Exit Sub
    If endRow > 5000 Or endCol > 60 Then Exit Sub

    mParamCacheValues = ws.Range(ws.Cells(1, 1), ws.Cells(endRow, endCol)).Value2
    If Not IsArray(mParamCacheValues) Then Exit Sub

    Set mParamCacheWs = ws
    mParamCacheLastRow = endRow
    mParamCacheLastCol = endCol
    Set mParamCacheColLabels = CreateObject("Scripting.Dictionary")
    mParamCacheRoadLoadRow = 0
    Exit Sub

CacheUnavailable:
    Err.Clear
    ClearParameterSheetCache
End Sub

Private Sub ClearParameterSheetCache()
    Set mParamCacheWs = Nothing
    mParamCacheValues = Empty
    mParamCacheLastRow = 0
    mParamCacheLastCol = 0
    Set mParamCacheColLabels = Nothing
    mParamCacheRoadLoadRow = 0
End Sub

Private Function FindParameterRowByLabel( _
    ByVal ws As Worksheet, _
    ByVal labelText As String, _
    ByVal labelColumn As Long) As Long

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim candidate As Variant
    Dim normalizedLabel As String
    Dim colMap As Object
    Dim normCandidate As String

    normalizedLabel = NormalizeLabel(labelText)

    If Not mParamCacheWs Is Nothing Then
        If mParamCacheWs Is ws And labelColumn >= 1 And labelColumn <= mParamCacheLastCol Then
            If Not mParamCacheColLabels.Exists(labelColumn) Then
                Set colMap = CreateObject("Scripting.Dictionary")
                colMap.CompareMode = vbTextCompare
                For rowIndex = 1 To mParamCacheLastRow
                    candidate = mParamCacheValues(rowIndex, labelColumn)
                    If Not IsError(candidate) And Not IsEmpty(candidate) Then
                        normCandidate = NormalizeLabel(CStr(candidate))
                        If normCandidate <> vbNullString Then
                            If Not colMap.Exists(normCandidate) Then
                                colMap.Add normCandidate, rowIndex
                            End If
                        End If
                    End If
                Next rowIndex
                Set mParamCacheColLabels(labelColumn) = colMap
            Else
                Set colMap = mParamCacheColLabels(labelColumn)
            End If

            If colMap.Exists(normalizedLabel) Then
                FindParameterRowByLabel = CLng(colMap(normalizedLabel))
            End If
            Exit Function
        End If
    End If

    lastRow = ws.Cells(ws.Rows.Count, labelColumn).End(xlUp).Row

    For rowIndex = 1 To lastRow
        candidate = ws.Cells(rowIndex, labelColumn).Value2
        If Not IsError(candidate) And Not IsEmpty(candidate) Then
            If StrComp(NormalizeLabel(CStr(candidate)), _
                       normalizedLabel, vbTextCompare) = 0 Then

                FindParameterRowByLabel = rowIndex
                Exit Function
            End If
        End If
    Next rowIndex
End Function

Private Function RoadLoadText(ByVal ws As Worksheet) As String

    Dim roadLoadRow As Long
    Dim rawA As String
    Dim rawB As String
    Dim rawC As String
    Dim errA As Boolean
    Dim errB As Boolean
    Dim errC As Boolean
    Dim dispA As String
    Dim dispB As String
    Dim dispC As String
    Dim okA As Boolean
    Dim okB As Boolean
    Dim okC As Boolean
    Dim countA As Long
    Dim countB As Long
    Dim countC As Long
    Dim previewText As String
    Dim badToken As String

    roadLoadRow = FindRoadLoadRow(ws)

    rawA = RawCellTextNonThrowing(ws, "H" & CStr(roadLoadRow), errA)
    rawB = RawCellTextNonThrowing(ws, "O" & CStr(roadLoadRow), errB)
    rawC = RawCellTextNonThrowing(ws, "V" & CStr(roadLoadRow), errC)

    If (Not errA) And (Not errB) And (Not errC) And _
       IsBlankLike(rawA) And IsBlankLike(rawB) And IsBlankLike(rawC) Then

        RoadLoadText = DashValue()
        Exit Function
    End If

    okA = TryFormatRoadLoadToken(rawA, errA, dispA, countA)
    okB = TryFormatRoadLoadToken(rawB, errB, dispB, countB)
    okC = TryFormatRoadLoadToken(rawC, errC, dispC, countC)

    previewText = "f0=" & dispA & " (N)," & _
                  "f1=" & dispB & " (N/(km/h))," & _
                  "f2=" & dispC & " (N/(km/h)^2)"

    If errA Or errB Or errC Then
        On Error GoTo CaptureRoadCellError
        Call CellValue(ws, "H" & CStr(roadLoadRow))
        Call CellValue(ws, "O" & CStr(roadLoadRow))
        Call CellValue(ws, "V" & CStr(roadLoadRow))
        On Error GoTo 0
    End If

    If Not (okA And okB And okC) Then
        If Not okA Then
            badToken = IIf(rawA = vbNullString, DashValue(), rawA)
        ElseIf Not okB Then
            badToken = IIf(rawB = vbNullString, DashValue(), rawB)
        Else
            badToken = IIf(rawC = vbNullString, DashValue(), rawC)
        End If
        RaiseParameterValueError 2115, "RoadLoadCoefficientText", previewText, _
            U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & badToken
    End If

    If countA <> countB Or countA <> countC Then
        RaiseParameterValueError 2115, "RoadLoadCoefficientText", previewText, _
            U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C," & _
              "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & previewText
    End If

    RoadLoadText = previewText
    Exit Function

CaptureRoadCellError:
    mPendingErrorValueText = previewText
    Err.Raise Err.Number, Err.Source, Err.Description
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

    If Not mParamCacheWs Is Nothing Then
        If mParamCacheWs Is ws And mParamCacheRoadLoadRow > 0 Then
            FindRoadLoadRow = mParamCacheRoadLoadRow
            Exit Function
        End If
    End If

    sectionLabel = NormalizeLabel(U("9053,8DEF,963B,529B"))
    regulationLabel = NormalizeLabel(U("56FD,516D"))
    lastRow = MaxLong( _
        ws.Cells(ws.Rows.Count, 1).End(xlUp).Row, _
        ws.Cells(ws.Rows.Count, 2).End(xlUp).Row)

    For rowIndex = 1 To lastRow
        sectionValue = ws.Cells(rowIndex, 1).MergeArea.Cells(1, 1).Value2
        regulationValue = ws.Cells(rowIndex, 2).MergeArea.Cells(1, 1).Value2
        If Not IsError(sectionValue) And Not IsError(regulationValue) Then
            If StrComp(NormalizeLabel(CStr(sectionValue)), _
                       sectionLabel, vbTextCompare) = 0 And _
               StrComp(NormalizeLabel(CStr(regulationValue)), _
                       regulationLabel, vbTextCompare) = 0 Then

                If Not mParamCacheWs Is Nothing Then
                    If mParamCacheWs Is ws Then mParamCacheRoadLoadRow = rowIndex
                End If
                FindRoadLoadRow = rowIndex
                Exit Function
            End If
        End If
    Next rowIndex

    RaiseParameterValueError 2114, "FindRoadLoadRow", vbNullString, _
        U("672A,627E,5230,201C,9053,8DEF,963B,529B,201D,4E2D,7684," & _
          "201C,56FD,516D,201D,7CFB,6570,884C,3002")
End Function

Private Function TryFormatRoadLoadToken( _
    ByVal rawText As String, _
    ByVal isFormulaErr As Boolean, _
    ByRef displayText As String, _
    Optional ByRef partCount As Long = 0) As Boolean

    partCount = 0
    If isFormulaErr Then
        displayText = rawText
        Exit Function
    End If

    If IsBlankLike(rawText) Then
        displayText = DashValue()
        Exit Function
    End If

    On Error GoTo ParseFailed
    displayText = RoadLoadCoefficientText(rawText, partCount)
    TryFormatRoadLoadToken = True
    Exit Function

ParseFailed:
    Err.Clear
    mPendingErrorValueText = vbNullString
    partCount = 0
    displayText = rawText
End Function

Private Function RoadLoadCoefficientText( _
    ByVal valueText As String, _
    Optional ByRef partCount As Long = 0) As String

    Static regex As Object
    Static compoundUnitRegex As Object
    Dim normalizedText As String
    Dim separatorPosition As Long
    Dim matches As Object
    Dim strippedUnitsText As String
    Dim subParts As Variant
    Dim subPartText As String
    Dim formattedText As String
    Dim i As Long

    partCount = 0
    normalizedText = Replace(TrimParameterText(valueText), U("FF1A"), ":")
    separatorPosition = InStrRev(normalizedText, ":")
    If separatorPosition = 0 Then
        separatorPosition = InStrRev(normalizedText, "=")
    End If
    If separatorPosition > 0 Then
        normalizedText = TrimParameterText(Mid$(normalizedText, separatorPosition + 1))
    End If

    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = "^([-+]?[0-9]+(\.[0-9]+)?([Ee][-+]?[0-9]+)?)" & _
            "\s*(n(\s*\/\s*\(?km\/h\)?(\^2|" & U("00B2") & ")?)?)?$"
        regex.IgnoreCase = True
        regex.Global = False
    End If

    Set matches = regex.Execute(normalizedText)
    If matches.Count > 0 Then
        partCount = 1
        RoadLoadCoefficientText = FormatDecimalClean( _
            Val(CStr(matches(0).SubMatches(0))), 6)
        Exit Function
    End If

    If compoundUnitRegex Is Nothing Then
        Set compoundUnitRegex = CreateObject("VBScript.RegExp")
        compoundUnitRegex.Pattern = "\s*n\s*\/\s*\(?km\/h\)?(\^2|" & U("00B2") & ")?"
        compoundUnitRegex.IgnoreCase = True
        compoundUnitRegex.Global = True
    End If

    strippedUnitsText = Replace(compoundUnitRegex.Replace(normalizedText, vbNullString), U("FF0F"), "/")
    If InStr(1, strippedUnitsText, "/", vbBinaryCompare) > 0 Then
        subParts = Split(strippedUnitsText, "/")
        If UBound(subParts) >= 1 Then
            For i = LBound(subParts) To UBound(subParts)
                subPartText = TrimParameterText(CStr(subParts(i)))
                If IsBlankLike(subPartText) Then
                    RaiseParameterValueError 2115, "RoadLoadCoefficientText", valueText, _
                        U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C," & _
                          "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & valueText
                End If
                Set matches = regex.Execute(subPartText)
                If matches.Count = 0 Then
                    RaiseParameterValueError 2115, "RoadLoadCoefficientText", valueText, _
                        U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C," & _
                          "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & valueText
                End If
                If formattedText <> vbNullString Then formattedText = formattedText & "/"
                formattedText = formattedText & FormatDecimalClean( _
                    Val(CStr(matches(0).SubMatches(0))), 6)
            Next i
            partCount = UBound(subParts) - LBound(subParts) + 1
            RoadLoadCoefficientText = formattedText
            Exit Function
        End If
    End If

    RaiseParameterValueError 2115, "RoadLoadCoefficientText", valueText, _
        U("9053,8DEF,8F7D,8377,7CFB,6570,65E0,6CD5,8BC6,522B,FF0C," & _
          "8BF7,68C0,67E5,53C2,6570,503C,FF1A") & valueText
End Function

Private Function FormatDecimalClean( _
    ByVal numericValue As Double, _
    ByVal maxDecimals As Long) As String

    Dim rounded As Double
    Dim intPart As Double
    Dim fracText As String
    Dim scaleFactor As Double
    Dim fracInt As Double
    Dim signPrefix As String
    Dim absValue As Double

    If maxDecimals <= 0 Then
        FormatDecimalClean = CStr(CLng(numericValue))
        Exit Function
    End If

    If numericValue < 0# Then signPrefix = "-"
    absValue = Abs(numericValue)
    scaleFactor = 10# ^ maxDecimals
    rounded = Int(absValue * scaleFactor + 0.5#) / scaleFactor
    intPart = Fix(rounded)
    fracInt = Int((rounded - intPart) * scaleFactor + 0.5#)

    If fracInt <= 0# Then
        If intPart = 0# Then signPrefix = vbNullString
        FormatDecimalClean = signPrefix & Format$(intPart, "0")
    Else
        fracText = Right$(String$(maxDecimals, "0") & Format$(fracInt, "0"), maxDecimals)
        Do While Len(fracText) > 0 And Right$(fracText, 1) = "0"
            fracText = Left$(fracText, Len(fracText) - 1)
        Loop
        If fracText = vbNullString Then
            FormatDecimalClean = signPrefix & Format$(intPart, "0")
        Else
            FormatDecimalClean = signPrefix & Format$(intPart, "0") & "." & fracText
        End If
    End If
End Function

Private Function SafePart(ByVal parts As Variant, ByVal indexValue As Long) As String
    Dim candidate As String
    On Error GoTo MissingPart
    If indexValue >= LBound(parts) And indexValue <= UBound(parts) Then
        candidate = TrimParameterText(CStr(parts(indexValue)))
        If Not IsBlankLike(candidate) Then
            SafePart = candidate
            Exit Function
        End If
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
    t = Replace(t, U("00A0"), vbNullString)
    t = Replace(t, U("3000"), vbNullString)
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

Private Function CleanWordLabelText( _
    ByVal wordCell As Object, _
    Optional ByVal hideFieldCodes As Boolean = True) As String

    Dim labelRange As Object

    If hideFieldCodes Then Call HideWordLabelFieldCodes(wordCell)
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

    Dim fieldItem As Object
    Dim wordTable As Object
    Dim oneCell As Object
    Dim cellRange As Object
    Dim labelCell As Object
    Dim rowIndex As Long
    Dim rowCount As Long
    Dim hiddenCount As Long
    Dim c1Starts() As Long
    Dim c1Ends() As Long
    Dim c1Count As Long
    Dim c1Cap As Long
    Dim fPos As Long
    Dim k As Long

    On Error GoTo FallbackTableWalk
    If CLng(wordDoc.Fields.Count) = 0 Then Exit Function

    For Each wordTable In wordDoc.Tables
        If CLng(wordTable.Range.Fields.Count) > 0 Then
            If CLng(wordTable.Tables.Count) > 0 Then
                rowCount = SafeWordTableRowCount(wordTable)
                For rowIndex = 1 To rowCount
                    Set labelCell = Nothing
                    If TryGetWordTableCell(wordTable, rowIndex, 1, labelCell) Then
                        hiddenCount = hiddenCount + HideWordLabelFieldCodes(labelCell)
                    End If
                Next rowIndex
            Else
                c1Count = 0
                c1Cap = 0
                For Each oneCell In wordTable.Range.Cells
                    If CLng(oneCell.ColumnIndex) = 1 Then
                        Set cellRange = oneCell.Range
                        c1Count = c1Count + 1
                        If c1Count > c1Cap Then
                            c1Cap = c1Cap * 2 + 32
                            ReDim Preserve c1Starts(1 To c1Cap)
                            ReDim Preserve c1Ends(1 To c1Cap)
                        End If
                        c1Starts(c1Count) = CLng(cellRange.Start)
                        c1Ends(c1Count) = CLng(cellRange.End)
                    End If
                Next oneCell

                For Each fieldItem In wordTable.Range.Fields
                    If CLng(fieldItem.Type) = WD_FIELD_FORM_TEXT_INPUT Then
                        Dim fldRes As Object
                        Set fldRes = fieldItem.Result
                        fPos = CLng(fldRes.Start)
                        For k = 1 To c1Count
                            If fPos >= c1Starts(k) And fPos < c1Ends(k) Then
                                fldRes.Font.Hidden = True
                                hiddenCount = hiddenCount + 1
                                Exit For
                            End If
                        Next k
                    End If
                Next fieldItem
            End If
        End If
    Next wordTable

    HideEnergyParameterFieldCodes = hiddenCount
    Exit Function

FallbackTableWalk:
    Err.Clear
    On Error GoTo 0
    hiddenCount = 0
    For Each wordTable In wordDoc.Tables
        rowCount = SafeWordTableRowCount(wordTable)
        For rowIndex = 1 To rowCount
            Set labelCell = Nothing
            If TryGetWordTableCell(wordTable, rowIndex, 1, labelCell) Then
                hiddenCount = hiddenCount + HideWordLabelFieldCodes(labelCell)
            End If
        Next rowIndex
    Next wordTable
    HideEnergyParameterFieldCodes = hiddenCount
End Function

Private Function SanitizeWordCellValueText(ByVal valueText As String) As String
    Dim cleanText As String
    cleanText = Replace(valueText, Chr$(7), vbNullString)
    cleanText = Replace(cleanText, Chr$(0), vbNullString)
    cleanText = Replace(cleanText, vbCrLf, Chr$(11))
    cleanText = Replace(cleanText, vbCr, Chr$(11))
    cleanText = Replace(cleanText, vbLf, Chr$(11))
    SanitizeWordCellValueText = cleanText
End Function

Private Function TrySetWordCellText( _
    ByVal wordCell As Object, _
    ByVal valueText As String, _
    ByVal highlightRed As Boolean, _
    ByRef warningText As String, _
    Optional ByVal checkContentControls As Boolean = True, _
    Optional ByVal hasKnownExistingText As Boolean = False, _
    Optional ByVal knownExistingText As String = vbNullString, _
    Optional ByVal knownNonRedFontColor As Boolean = False) As Boolean

    warningText = vbNullString
    On Error GoTo CellWriteFailed
    SetWordCellText wordCell, valueText, highlightRed, checkContentControls, _
        hasKnownExistingText, knownExistingText, knownNonRedFontColor
    TrySetWordCellText = True
    Exit Function

CellWriteFailed:
    warningText = Err.Description
    Err.Clear
End Function

Private Sub SetWordCellText( _
    ByVal wordCell As Object, _
    ByVal valueText As String, _
    Optional ByVal highlightRed As Boolean = False, _
    Optional ByVal checkContentControls As Boolean = True, _
    Optional ByVal hasKnownExistingText As Boolean = False, _
    Optional ByVal knownExistingText As String = vbNullString, _
    Optional ByVal knownNonRedFontColor As Boolean = False)

    Dim rng As Object
    Dim contentControl As Object
    Dim contentControlCount As Long
    Dim targetFont As Object
    Dim existingColor As Long
    Dim existingText As String
    Dim textAlreadyMatches As Boolean
    Dim oldLockContents As Boolean
    Dim oldLockControl As Boolean
    Dim lockStateCaptured As Boolean
    Dim oldTemporary As Boolean
    Dim temporaryCaptured As Boolean
    Dim temporaryClearFailed As Boolean
    Dim temporaryClearErrorNumber As Long
    Dim temporaryClearErrorDescription As String
    Dim colorFailureNumber As Long
    Dim colorFailureDescription As String
    Dim cleanText As String
    Dim desiredColor As Long
    Dim writeFailureNumber As Long
    Dim writeFailureDescription As String

    cleanText = SanitizeWordCellValueText(valueText)
    desiredColor = IIf(highlightRed, WD_COLOR_RED, WD_COLOR_AUTOMATIC)

    Set rng = wordCell.Range
    rng.MoveEnd 1, -1

    If Not checkContentControls And hasKnownExistingText And _
       knownExistingText <> vbNullString And _
       StrComp(knownExistingText, cleanText, vbBinaryCompare) = 0 Then
        textAlreadyMatches = True
    End If

    If checkContentControls Then
        On Error Resume Next
        contentControlCount = CLng(rng.ContentControls.Count)
        Err.Clear
        On Error GoTo 0
    End If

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
        oldTemporary = CBool(contentControl.Temporary)
        temporaryCaptured = (Err.Number = 0)
        Err.Clear
        If temporaryCaptured And oldTemporary Then
            contentControl.Temporary = False
            If Err.Number <> 0 Then
                temporaryClearFailed = True
                temporaryClearErrorNumber = Err.Number
                temporaryClearErrorDescription = Err.Description
                Err.Clear
            ElseIf CBool(contentControl.Temporary) Then
                temporaryClearFailed = True
                temporaryClearErrorNumber = vbObjectError + 2102
                temporaryClearErrorDescription = _
                    U("65E0,6CD5,4FDD,7559,53D7,9650,4E34,65F6,5185,5BB9,63A7,4EF6,FF0C,5DF2,963B,65AD,5199,5165,3002")
            End If
            Err.Clear
        End If
        If temporaryClearFailed Then
            If lockStateCaptured Then
                contentControl.LockContents = oldLockContents
                contentControl.LockContentControl = oldLockControl
            End If
            Err.Clear
            On Error GoTo 0
            Err.Raise IIf(temporaryClearErrorNumber <> 0, temporaryClearErrorNumber, vbObjectError + 2102), _
                "SetWordCellText", _
                U("5199,5165,0057,006F,0072,0064,5355,5143,683C,63A7,4EF6,5931,8D25,FF1A") & _
                temporaryClearErrorDescription
        End If
        If InStr(1, cleanText, Chr$(11), vbBinaryCompare) > 0 Then
            If Not CBool(contentControl.MultiLine) Then contentControl.MultiLine = True
        End If
        Err.Clear
        On Error GoTo ContentControlWriteFailed

        contentControl.Range.Text = cleanText

        On Error Resume Next
        Err.Clear
        contentControl.Range.Font.Color = desiredColor
        If Err.Number <> 0 Then
            colorFailureNumber = Err.Number
            colorFailureDescription = Err.Description
            Err.Clear
            On Error GoTo 0
            Err.Raise colorFailureNumber, "SetWordCellText", _
                U("5199,5165,0057,006F,0072,0064,5355,5143,683C,63A7,4EF6,540E,63A7,4EF6,5931,6548,FF1A") & _
                colorFailureDescription
        End If
        If temporaryCaptured And oldTemporary Then contentControl.Temporary = True
        If lockStateCaptured Then
            contentControl.LockContents = oldLockContents
            contentControl.LockContentControl = oldLockControl
        End If
        Err.Clear
        On Error GoTo 0
        Exit Sub

ContentControlWriteFailed:
        writeFailureNumber = Err.Number
        writeFailureDescription = Err.Description
        On Error GoTo -1
        On Error GoTo 0

        ' Retry once with single-line text if line breaks rejected by single-line control.
        If InStr(1, cleanText, Chr$(11), vbBinaryCompare) > 0 Then
            On Error Resume Next
            contentControl.Range.Text = Replace(cleanText, Chr$(11), " ")
            If Err.Number = 0 Then
                contentControl.Range.Font.Color = desiredColor
                If Err.Number <> 0 Then
                    colorFailureNumber = Err.Number
                    colorFailureDescription = Err.Description
                    Err.Clear
                    On Error GoTo 0
                    Err.Raise colorFailureNumber, "SetWordCellText", _
                        U("5199,5165,0057,006F,0072,0064,5355,5143,683C,63A7,4EF6,540E,63A7,4EF6,5931,6548,FF1A") & _
                        colorFailureDescription
                End If
                If temporaryCaptured And oldTemporary Then contentControl.Temporary = True
                If lockStateCaptured Then
                    contentControl.LockContents = oldLockContents
                    contentControl.LockContentControl = oldLockControl
                End If
                Err.Clear
                On Error GoTo 0
                Exit Sub
            End If
            Err.Clear
            On Error GoTo 0
        End If

        On Error Resume Next
        If temporaryCaptured And oldTemporary Then contentControl.Temporary = True
        If lockStateCaptured Then
            contentControl.LockContents = oldLockContents
            contentControl.LockContentControl = oldLockControl
        End If
        Err.Clear
        On Error GoTo 0

        Err.Raise writeFailureNumber, "SetWordCellText", _
            U("5199,5165,0057,006F,0072,0064,5355,5143,683C,63A7,4EF6,5931,8D25,FF1A") & _
            writeFailureDescription
    End If

    If Not knownNonRedFontColor Then
        existingColor = WD_COLOR_UNDEFINED
        On Error Resume Next
        existingColor = CLng(rng.Font.Color)
        Err.Clear
        On Error GoTo 0
    End If

    If Not textAlreadyMatches Then
        If hasKnownExistingText Then
            existingText = knownExistingText
        Else
            On Error Resume Next
            existingText = CStr(rng.Text)
            If Err.Number <> 0 Then
                existingText = vbNullString
                Err.Clear
            End If
            On Error GoTo 0
        End If

        ' Assigning rng.Text in place preserves cell font and paragraph formatting;
        ' skipping unchanged text avoids unnecessary Word layout churn.
        If existingText = vbNullString Or _
           StrComp(existingText, cleanText, vbBinaryCompare) <> 0 Then
            rng.Text = cleanText
        End If
    End If

    If knownNonRedFontColor Then
        If highlightRed Then
            On Error Resume Next
            rng.Font.Color = WD_COLOR_RED
            Err.Clear
            On Error GoTo 0
        End If
    Else
        On Error Resume Next
        If highlightRed Then
            If existingColor <> WD_COLOR_RED Then
                Set targetFont = rng.Font
                targetFont.Color = WD_COLOR_RED
            End If
        ElseIf existingColor = WD_COLOR_RED Or existingColor = WD_COLOR_UNDEFINED Then
            Set targetFont = rng.Font
            targetFont.Color = WD_COLOR_AUTOMATIC
        End If
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Function CaptureTableColumnWidths( _
    ByVal wordTable As Object, _
    Optional ByVal tableIsRectangular As Boolean = True) As Variant

    Dim widths() As Single
    Dim i As Long
    Dim columnCount As Long

    If Not tableIsRectangular Then
        CaptureTableColumnWidths = Empty
        Exit Function
    End If

    On Error Resume Next
    Err.Clear
    columnCount = wordTable.Columns.Count
    If Err.Number <> 0 Or columnCount <= 0 Then
        Err.Clear
        On Error GoTo 0
        CaptureTableColumnWidths = Empty
        Exit Function
    End If

    ReDim widths(1 To columnCount)
    For i = 1 To columnCount
        Err.Clear
        widths(i) = wordTable.Columns(i).Width
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            CaptureTableColumnWidths = Empty
            Exit Function
        End If
    Next i
    On Error GoTo 0

    CaptureTableColumnWidths = widths
End Function

Private Sub LockWordTableLayout(ByVal wordTable As Object)
    ' Freeze the template's current column widths before writing long values.
    On Error Resume Next
    If CBool(wordTable.AllowAutoFit) Then
        wordTable.AutoFitBehavior WD_AUTOFIT_FIXED
        wordTable.AllowAutoFit = False
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub RestoreTableColumnWidths(ByVal wordTable As Object, ByVal widths As Variant)
    Dim i As Long
    Dim currentWidth As Single

    If IsEmpty(widths) Then Exit Sub

    On Error Resume Next
    wordTable.AllowAutoFit = False
    For i = LBound(widths) To UBound(widths)
        If CSng(widths(i)) > 0 And CSng(widths(i)) < 10000 Then
            Err.Clear
            currentWidth = CSng(wordTable.Columns(i).Width)
            If Err.Number <> 0 Or Abs(currentWidth - CSng(widths(i))) > 0.5 Then
                Err.Clear
                wordTable.Columns(i).SetWidth CSng(widths(i)), WD_ADJUST_NONE
            End If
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
    Dim i As Long
    Dim chCode As Integer
    Dim cleaned As String

    fileName = TrimParameterText(fileName)
    For i = 1 To Len(fileName)
        chCode = AscW(Mid$(fileName, i, 1))
        If (CLng(chCode) And &HFFFF&) >= 32 Then
            cleaned = cleaned & Mid$(fileName, i, 1)
        Else
            cleaned = cleaned & " "
        End If
    Next i
    fileName = TrimParameterText(cleaned)

    invalidChars = Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
    For Each item In invalidChars
        fileName = Replace(fileName, CStr(item), "_")
    Next item

    fileName = TrimParameterText(fileName)
    Do While Len(fileName) > 0 And _
        (Right$(fileName, 1) = "." Or Right$(fileName, 1) = " ")
        fileName = Left$(fileName, Len(fileName) - 1)
    Loop

    CleanFileName = fileName
End Function

Private Function ReadTemplatePath() As String
    Dim v As Variant
    If WorksheetExists(ThisWorkbook, ENERGY_SETTINGS_SHEET) Then
        v = ThisWorkbook.Worksheets(ENERGY_SETTINGS_SHEET).Range("A1").Value2
        If Not IsError(v) And Not IsEmpty(v) Then
            ReadTemplatePath = TrimParameterText(CStr(v))
        End If
    End If
End Function

Private Sub SaveTemplatePath(ByVal templatePath As String)
    Dim ws As Worksheet
    If WorksheetExists(ThisWorkbook, ENERGY_SETTINGS_SHEET) Then
        Set ws = ThisWorkbook.Worksheets(ENERGY_SETTINGS_SHEET)
        If ReadTemplatePath() = templatePath And _
           ws.Visible = xlSheetVeryHidden Then Exit Sub
    Else
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = ENERGY_SETTINGS_SHEET
    End If
    ws.Range("A1").Value = templatePath
    ws.Visible = xlSheetVeryHidden
End Sub
