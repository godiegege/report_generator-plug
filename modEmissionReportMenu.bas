Attribute VB_Name = "modEmissionReportMenu"
Option Explicit

' V96 package: menu behavior is unchanged; core adds safe continuous external-link replacement.
' V95 package: menu behavior is unchanged; core proofreading uses three-level calibration reference dates.
' V93: one visible macro, workflow sheets are stage-specific and ordered.
' Running OpenEmissionReportConsole once prepares the operational worksheets
' used by the workflow: data preparation, photo handling, proofreading,
' PDF generation, and printing. Existing user settings/results are preserved.
' Alt+F8 exposes only OpenEmissionReportConsole from this module.

Private Const ACTION_PREFIX As String = "ER88_ACTION_"
Private Const PDF_MARKER As String = "ER92_PDF_STAGE_V4"
Private Const PDF_BUTTON_PREFIX As String = "ER88_PDFBTN_"
Private Const PROOF_BUTTON_NAME As String = "ER88_ACTION_PROOFREAD"
Private Const MARKER_CELL As String = "XFD1"
Private Const RETIRED_PANEL_MARKER As String = "ER_ARK_IMAGE_PANEL_V1"
Private Const RETIRED_REVIEW_MARKER As String = "ER_ARK_IMAGE_REVIEW_V1"
' Buttons only. ER_ARK_SOURCE_IMAGE is the review sheet's source evidence and must stay.
Private Const RETIRED_BUTTON_LIST As String = _
    "ER_ARK_SELECT,ER_ARK_EXTRACT,ER_ARK_API_KEY,ER_ARK_APPLY"
Private Const RETIRED_PROCEDURE_LIST As String = _
    "SelectResultFile,ExtractResultFile,SetResultApiKey,ApplyReviewedImageResults"
Private mBusy As Boolean

Private Function U(ByVal hexUnits As String) As String
    Dim parts As Variant
    Dim i As Long
    Dim s As String

    If Len(hexUnits) = 0 Then Exit Function
    parts = Split(hexUnits, ",")
    For i = LBound(parts) To UBound(parts)
        s = s & ChrW$(CLng("&H" & CStr(parts(i))))
    Next i
    U = s
End Function

' Intentionally the only normal public no-argument macro in this module.
Public Sub OpenEmissionReportConsole()
    Dim callerValue As Variant
    Dim callerName As String
    Dim actionKey As String
    Dim oldScreenUpdating As Boolean
    Dim oldStatusBar As Variant
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    On Error GoTo ErrorHandler

    oldScreenUpdating = Application.ScreenUpdating
    oldStatusBar = Application.StatusBar
    stateCaptured = True

    On Error Resume Next
    callerValue = Application.Caller
    Err.Clear
    On Error GoTo ErrorHandler

    If VarType(callerValue) = vbString Then
        callerName = CStr(callerValue)
        If Left$(callerName, Len(ACTION_PREFIX)) = ACTION_PREFIX Then
            actionKey = Mid$(callerName, Len(ACTION_PREFIX) + 1)
            If Len(actionKey) > 0 Then
                HandleWorkflowAction actionKey
                Exit Sub
            End If
        End If
    End If

    PrepareWorkflowSheets
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description
    mBusy = False

    On Error Resume Next
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.StatusBar = oldStatusBar
    End If
    On Error GoTo 0

    MsgBox U("65E0,6CD5,51C6,5907,6392,653E,62A5,544A,5DE5,4F5C,6D41,7A0B,5DE5,4F5C,8868,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText & vbCrLf & _
           "Source: " & failureSource, _
           vbCritical, U("6392,653E,62A5,544A,81EA,52A8,5316")
End Sub

Private Sub PrepareWorkflowSheets()
    Dim oldScreenUpdating As Boolean
    Dim oldStatusBar As Variant
    Dim startWs As Worksheet

    If mBusy Then Exit Sub

    On Error GoTo ErrorHandler
    mBusy = True
    oldScreenUpdating = Application.ScreenUpdating
    oldStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.StatusBar = U("6B63,5728,51C6,5907,5DE5,4F5C,6D41,7A0B,5DE5,4F5C,8868,2026,2026")

    ' V93: PDF view settings are window-specific, so activate this workbook first.
    ThisWorkbook.Activate

    RemoveLegacyConsoleSheets
    CleanRetiredResultRecognitionForWorkflow
    modEmissionReportCore.PrepareWorkflowInteractionSheets
    modEnergyParameterExport.EnsureEnergyParameterButton
    EnsurePdfGenerationSheet
    EnsureProofreadingActionButton
    ApplyWorkflowTabHints
    ArrangeWorkflowSheetOrder

    Set startWs = GetWorksheetIfExists(U("81EA,52A8,5316,8BBE,7F6E"))
    If startWs Is Nothing Then
        Set startWs = GetWorksheetIfExists(U("94FE,63A5,66FF,6362,8BBE,7F6E"))
    End If

    ThisWorkbook.Activate
    If Not startWs Is Nothing Then
        startWs.Visible = xlSheetVisible
        startWs.Activate
        On Error Resume Next
        startWs.Range("A1").Select
        On Error GoTo ErrorHandler
    End If

SafeExit:
    On Error Resume Next
    Application.ScreenUpdating = oldScreenUpdating
    Application.StatusBar = oldStatusBar
    On Error GoTo 0
    mBusy = False
    Exit Sub

ErrorHandler:
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    On Error Resume Next
    Application.ScreenUpdating = oldScreenUpdating
    Application.StatusBar = oldStatusBar
    On Error GoTo 0
    mBusy = False

    Err.Raise failureNumber, IIf(failureSource = vbNullString, "PrepareWorkflowSheets", failureSource), failureText
End Sub

Private Sub EnsurePdfGenerationSheet()
    Dim ws As Worksheet
    Dim desiredName As String
    Dim i As Long
    Dim candidateName As String
    Dim createdSheet As Boolean

    desiredName = U("751F,6210,0050,0044,0046")

    Set ws = GetWorksheetIfExists(desiredName)
    If Not ws Is Nothing Then
        On Error Resume Next
        If Not IsGeneratedPdfStageMarker(CStr(ws.Range(MARKER_CELL).Value2)) Then Set ws = Nothing
        On Error GoTo 0
    End If

    If ws Is Nothing Then
        For Each ws In ThisWorkbook.Worksheets
            On Error Resume Next
            If IsGeneratedPdfStageMarker(CStr(ws.Range(MARKER_CELL).Value2)) Then
                On Error GoTo 0
                Exit For
            End If
            On Error GoTo 0
            Set ws = Nothing
        Next ws
    End If

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        createdSheet = True
        On Error Resume Next
        ws.Name = desiredName
        If Err.Number <> 0 Then
            Err.Clear
            For i = 2 To 99
                candidateName = desiredName & "_" & CStr(i)
                ws.Name = candidateName
                If Err.Number = 0 Then Exit For
                Err.Clear
            Next i
        End If
        On Error GoTo 0
    End If

    If createdSheet Then
        BuildPdfGenerationSheet ws
    Else
        RepairPdfGenerationButtons ws
        RefreshPdfGenerationSheet ws
    End If
End Sub

Private Function IsGeneratedPdfStageMarker(ByVal markerValue As String) As Boolean
    markerValue = Trim$(markerValue)
    If markerValue = PDF_MARKER Then
        IsGeneratedPdfStageMarker = True
    ElseIf InStr(1, markerValue, "_PDF_STAGE_", vbTextCompare) > 0 And _
           Left$(markerValue, 2) = "ER" Then
        IsGeneratedPdfStageMarker = True
    End If
End Function

Private Function PdfButtonsReady(ByVal ws As Worksheet) As Boolean
    Dim obj As Object

    On Error Resume Next
    Set obj = ws.Shapes(ACTION_PREFIX & "ONEPDF")
    If obj Is Nothing Then Exit Function
    Set obj = Nothing
    Set obj = ws.Shapes(ACTION_PREFIX & "ALLPDF")
    If obj Is Nothing Then Exit Function
    Set obj = Nothing
    Set obj = ws.Shapes(ACTION_PREFIX & "SAVETEMPLATE")
    If obj Is Nothing Then Exit Function
    On Error GoTo 0

    PdfButtonsReady = True
End Function

Private Sub RepairPdfGenerationButtons(ByVal ws As Worksheet)

    EnsurePdfGenerationButton ws, "ONEPDF", _
        U("751F,6210,5355,4EFD,0020,0050,0044,0046"), "A3:C3"
    EnsurePdfGenerationButton ws, "ALLPDF", _
        U("6279,91CF,751F,6210,0020,0050,0044,0046"), "D3:F3"
    EnsurePdfGenerationButton ws, "SAVETEMPLATE", _
        U("5B89,5168,4FDD,5B58,6A21,677F"), "G3:H3"
End Sub

Private Sub EnsurePdfGenerationButton( _
    ByVal ws As Worksheet, _
    ByVal actionKey As String, _
    ByVal captionText As String, _
    ByVal rangeAddress As String)

    Dim buttonShape As Object
    Dim buttonName As String

    buttonName = ACTION_PREFIX & UCase$(actionKey)
    On Error Resume Next
    Set buttonShape = ws.Shapes(buttonName)
    On Error GoTo 0

    If buttonShape Is Nothing Then
        AddStageButton ws, actionKey, captionText, rangeAddress
    Else
        buttonShape.OnAction = MenuMacroName("OpenEmissionReportConsole")
        SetDrawingObjectDoNotPrint ws, buttonName
    End If
End Sub

Private Sub BuildPdfGenerationSheet(ByVal ws As Worksheet)
    Dim i As Long

    On Error GoTo ErrorHandler

    ' V92: the PDF stage follows the same visual grammar as the
    ' link/photo/print setting sheets: title row, description row, compact
    ' toolbar row, blue table header and bordered 24-point data rows.
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(PDF_BUTTON_PREFIX)) = PDF_BUTTON_PREFIX Or _
           Left$(ws.Shapes(i).Name, Len(ACTION_PREFIX)) = ACTION_PREFIX Then
            ws.Shapes(i).Delete
        End If
    Next i

    ws.Range("A1:H14").UnMerge
    ws.Range("A1:H14").Clear

    ' Match the page geometry used by the other workflow sheets. Do not apply
    ' a PDF-only background/font theme; the workbook's normal Excel style is
    ' deliberately retained, just as on Link Replacement and Photo Insertion.
    ws.Columns("A:H").ColumnWidth = 14
    ws.Rows("1:14").RowHeight = 20
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 24
    ws.Rows(3).RowHeight = 28
    ws.Rows(4).RowHeight = 25
    ws.Rows("5:7").RowHeight = 24

    With ws.Range("A1:H1")
        .Merge
        .Value2 = U("751F,6210,0050,0044,0046")
        .Font.Bold = True
        .Font.Size = 16
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("A2:H2")
        .Merge
        .Value2 = U("6839,636E,9700,6C42,9009,62E9,5355,4EFD,6216,6279,91CF,751F,6210,0050,0044,0046,3002,6B63,5F0F,751F,6210,524D,7CFB,7EDF,4F1A,6267,884C,6700,7EC8,5168,91CF,8BA1,7B97,FF0C,751F,6210,540E,8BF7,4ECD,4EBA,5DE5,6821,6838,0050,0044,0046,5185,5BB9,3002")
        .WrapText = False
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    AddStageButton ws, "ONEPDF", U("751F,6210,5355,4EFD,0020,0050,0044,0046"), "A3:C3"
    AddStageButton ws, "ALLPDF", U("6279,91CF,751F,6210,0020,0050,0044,0046"), "D3:F3"
    AddStageButton ws, "SAVETEMPLATE", U("5B89,5168,4FDD,5B58,6A21,677F"), "G3:H3"

    ' Same light-blue header/bordered-table treatment as the other setting
    ' sheets. The table also removes the large blank-page feeling of V90.
    ws.Range("A4:B4").Merge
    ws.Range("C4:D4").Merge
    ws.Range("E4:H4").Merge
    ws.Range("A4").Value2 = U("529F,80FD")
    ws.Range("C4").Value2 = U("9002,7528,573A,666F")
    ws.Range("E4").Value2 = U("64CD,4F5C,8BF4,660E")

    With ws.Range("A4:H4")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
        .WrapText = False
    End With

    WritePdfInstructionRow ws, 5, _
        U("751F,6210,5355,4EFD,0020,0050,0044,0046"), _
        U("5355,4E2A,62A5,544A"), _
        U("4EC5,751F,6210,5F53,524D,9009,5B9A,7684,5355,4EFD,62A5,544A,0050,0044,0046,FF0C,9002,5408,5355,4EFD,6821,5BF9,548C,8865,751F,3002")
    WritePdfInstructionRow ws, 6, _
        U("6279,91CF,751F,6210,0020,0050,0044,0046"), _
        U("591A,4E2A,62A5,544A"), _
        U("6309,81EA,52A8,5316,8BBE,7F6E,4E2D,7684,0050,0044,0046,8F93,51FA,72B6,6001,6279,91CF,751F,6210,62A5,544A,FF0C,751F,6210,524D,8BF7,4ECD,4EBA,5DE5,590D,6838,3002")
    WritePdfInstructionRow ws, 7, _
        U("5B89,5168,4FDD,5B58,6A21,677F"), _
        U("6A21,677F,7EF4,62A4"), _
        U("5FEB,901F,4FDD,5B58,5F53,524D,0058,004C,0053,004D,6A21,677F,FF0C,4E0D,989D,5916,89E6,53D1,5B8C,6574,8BA1,7B97,3002")

    With ws.Range("A5:H7")
        .Borders.LineStyle = xlContinuous
        .VerticalAlignment = xlCenter
        .WrapText = False
    End With

    ' V92: every cell in the operational page block has a real border.
    ' Gridlines are also left visible below the block, matching the other
    ' workflow sheets instead of creating a borderless white canvas.
    With ws.Range("A1:H7")
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    ws.Range(MARKER_CELL).Value2 = PDF_MARKER
    ws.Range(MARKER_CELL).NumberFormat = ";;;"
    ws.Visible = xlSheetVisible

    RefreshPdfGenerationSheet ws
    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, "BuildPdfGenerationSheet", Err.Description
End Sub

Private Sub RefreshPdfGenerationSheet(ByVal ws As Worksheet)
    On Error GoTo ErrorHandler

    ' V93: lightweight self-repair. Preserve user content while restoring
    ' borders, current workbook-qualified button actions and window layout.
    With ws.Range("A1:H7")
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    ws.Range(MARKER_CELL).Value2 = PDF_MARKER
    ws.Range(MARKER_CELL).NumberFormat = ";;;"
    ws.Visible = xlSheetVisible

    RefreshPdfButtonActions ws
    ApplyPdfWindowLayout ws
    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, "RefreshPdfGenerationSheet", Err.Description
End Sub

Private Sub RefreshPdfButtonActions(ByVal ws As Worksheet)
    Dim buttonName As Variant
    Dim buttonShape As Object

    For Each buttonName In Array( _
        ACTION_PREFIX & "ONEPDF", _
        ACTION_PREFIX & "ALLPDF", _
        ACTION_PREFIX & "SAVETEMPLATE")

        Set buttonShape = Nothing
        On Error Resume Next
        Set buttonShape = ws.Shapes(CStr(buttonName))
        On Error GoTo 0

        If Not buttonShape Is Nothing Then
            buttonShape.OnAction = MenuMacroName("OpenEmissionReportConsole")
            SetDrawingObjectDoNotPrint ws, CStr(buttonName)
        End If
    Next buttonName
End Sub

Private Sub ApplyPdfWindowLayout(ByVal ws As Worksheet)
    On Error Resume Next
    ThisWorkbook.Activate
    ws.Activate
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.Zoom = 90
    ActiveWindow.FreezePanes = False
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub WritePdfInstructionRow(ByVal ws As Worksheet, _
                                   ByVal rowIndex As Long, _
                                   ByVal functionText As String, _
                                   ByVal scenarioText As String, _
                                   ByVal descriptionText As String)
    ws.Range("A" & CStr(rowIndex) & ":B" & CStr(rowIndex)).Merge
    ws.Range("C" & CStr(rowIndex) & ":D" & CStr(rowIndex)).Merge
    ws.Range("E" & CStr(rowIndex) & ":H" & CStr(rowIndex)).Merge

    ws.Cells(rowIndex, "A").Value2 = functionText
    ws.Cells(rowIndex, "C").Value2 = scenarioText
    ws.Cells(rowIndex, "E").Value2 = descriptionText
End Sub

Private Function MenuMacroName(ByVal macroName As String) As String
    MenuMacroName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
End Function

Private Sub AddStageButton(ByVal ws As Worksheet, _
                           ByVal actionKey As String, _
                           ByVal captionText As String, _
                           ByVal rangeAddress As String)
    Dim target As Range
    Dim btn As Object
    Dim macroName As String

    Set target = ws.Range(rangeAddress)
    macroName = MenuMacroName("OpenEmissionReportConsole")

    ' Use the same Excel Form Control button class as AddPanelButton and
    ' AddPhotoPanelButton in the core module. This avoids the visual mismatch
    ' caused by AutoShapes and keeps Office-version rendering consistent.
    Set btn = ws.Buttons.Add( _
        target.Left + 2, _
        target.Top + 2, _
        target.Width - 4, _
        target.Height - 4)

    With btn
        .Name = ACTION_PREFIX & UCase$(actionKey)
        .Caption = captionText
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .Font.Size = 9
    End With

    SetDrawingObjectDoNotPrint ws, CStr(btn.Name)
End Sub

Private Sub EnsureProofreadingActionButton()
    Dim ws As Worksheet
    Dim btn As Object
    Dim macroName As String
    Dim target As Range
    Dim buttonWidth As Double
    Dim buttonHeight As Double

    Set ws = GetWorksheetIfExists(U("62A5,544A,6821,5BF9"))
    If ws Is Nothing Then Exit Sub

    macroName = MenuMacroName("OpenEmissionReportConsole")
    Set target = ws.Range("A3:H3")
    ws.Rows(3).RowHeight = 30
    buttonWidth = 142
    buttonHeight = 24

    On Error Resume Next
    ws.Shapes(PROOF_BUTTON_NAME).Delete
    On Error GoTo 0

    Set btn = ws.Buttons.Add( _
        target.Left + target.Width - buttonWidth - 4, _
        target.Top + (target.Height - buttonHeight) / 2, _
        buttonWidth, buttonHeight)

    With btn
        .Name = PROOF_BUTTON_NAME
        .Caption = U("91CD,65B0,6821,5BF9")
        .OnAction = macroName
        .Placement = xlMoveAndSize
        .Font.Name = U("5FAE,8F6F,96C5,9ED1")
        .Font.Size = 10
        .Font.Bold = False
    End With

    SetDrawingObjectDoNotPrint ws, PROOF_BUTTON_NAME
End Sub

Private Sub HandleWorkflowAction(ByVal actionKey As String)
    If mBusy Then
        Beep
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    mBusy = True
    ThisWorkbook.Activate

    Select Case UCase$(Trim$(actionKey))
        Case "PROOFREAD"
            modEmissionReportCore.ProofreadCurrentReports
            EnsureProofreadingActionButton
        Case "ONEPDF"
            modEmissionReportCore.GenerateSingleReportFromCurrentWorkbook
        Case "ALLPDF"
            modEmissionReportCore.GenerateFinalReportsFromCurrentWorkbook
        Case "SAVETEMPLATE"
            modEmissionReportCore.SafeSaveCurrentTemplate
        Case Else
            MsgBox U("672A,77E5,5DE5,4F5C,6D41,7A0B,529F,80FD,FF1A") & actionKey, _
                   vbExclamation, U("6392,653E,62A5,544A,81EA,52A8,5316")
    End Select

SafeExit:
    mBusy = False
    Exit Sub

ErrorHandler:
    MsgBox U("5DE5,4F5C,6D41,7A0B,529F,80FD,6267,884C,5931,8D25,FF1A") & vbCrLf & _
           CStr(Err.Number) & " - " & Err.Description, _
           vbCritical, U("6392,653E,62A5,544A,81EA,52A8,5316")
    Resume SafeExit
End Sub

Private Sub ArrangeWorkflowSheetOrder()
    Dim names As Variant
    Dim i As Long
    Dim ws As Worksheet
    Dim previousWs As Worksheet

    ' V89: keep all workflow sheets together at the left side of the workbook
    ' in the same order as the real operator process. Existing report sheets
    ' are not otherwise reordered. If workbook structure is protected, leave
    ' the existing order intact rather than blocking initialization.
    names = Array( _
        U("81EA,52A8,5316,8BBE,7F6E"), _
        U("94FE,63A5,66FF,6362,8BBE,7F6E"), _
        U("7167,7247,63D2,5165,8BBE,7F6E"), _
        U("62A5,544A,6821,5BF9"), _
        U("751F,6210,0050,0044,0046"), _
        U("6253,5370,8BBE,7F6E"))

    On Error GoTo SafeExit

    For i = LBound(names) To UBound(names)
        Set ws = GetWorksheetIfExists(CStr(names(i)))
        If Not ws Is Nothing Then
            If previousWs Is Nothing Then
                If ws.Index <> 1 Then ws.Move Before:=ThisWorkbook.Worksheets(1)
            Else
                If ws.Index <> previousWs.Index + 1 Then ws.Move After:=previousWs
            End If
            Set previousWs = ws
        End If
        Set ws = Nothing
    Next i

SafeExit:
End Sub

Private Sub ApplyWorkflowTabHints()
    SetTabColorIfExists U("81EA,52A8,5316,8BBE,7F6E"), RGB(91, 155, 213)
    SetTabColorIfExists U("94FE,63A5,66FF,6362,8BBE,7F6E"), RGB(91, 155, 213)
    SetTabColorIfExists U("7167,7247,63D2,5165,8BBE,7F6E"), RGB(112, 173, 71)
    SetTabColorIfExists U("62A5,544A,6821,5BF9"), RGB(255, 192, 0)
    SetTabColorIfExists U("751F,6210,0050,0044,0046"), RGB(31, 78, 121)
    SetTabColorIfExists U("6253,5370,8BBE,7F6E"), RGB(165, 165, 165)
End Sub

Private Sub SetTabColorIfExists(ByVal sheetName As String, ByVal tabColor As Long)
    Dim ws As Worksheet
    Set ws = GetWorksheetIfExists(sheetName)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.Tab.Color = tabColor
    On Error GoTo 0
End Sub

Private Function GetWorksheetIfExists(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetIfExists = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
End Function

Private Sub RemoveLegacyConsoleSheets()
    Dim i As Long
    Dim ws As Worksheet
    Dim oldDisplayAlerts As Boolean
    Dim stateCaptured As Boolean
    Dim warningText As String

    On Error GoTo FatalError

    oldDisplayAlerts = Application.DisplayAlerts
    stateCaptured = True
    Application.DisplayAlerts = False

    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set ws = ThisWorkbook.Worksheets(i)
        TryRemoveLegacyConsoleSheet ws, warningText
    Next i

SafeExit:
    On Error Resume Next
    If stateCaptured Then Application.DisplayAlerts = oldDisplayAlerts
    On Error GoTo 0

    If Len(warningText) > 0 Then
        MsgBox U("65E7,63A7,5236,53F0,5DE5,4F5C,8868,6E05,7406,672A,5168,90E8,5B8C,6210,FF1A") & _
               vbCrLf & warningText, vbExclamation
    End If
    Exit Sub

FatalError:
    warningText = warningText & IIf(Len(warningText) > 0, vbCrLf, vbNullString) & _
                  CStr(Err.Number) & " - " & Err.Description
    Resume SafeExit
End Sub

' Retired objects are identified by their original markers and macro owner.
' The importer calls this before saving and treats any warning as a failed migration.
Public Function MigrateRetiredResultRecognition() As String
    Dim warningText As String

    On Error GoTo Failed
    RemoveRetiredResultRecognitionSheets warningText
    If Len(warningText) > 0 Then
        MigrateRetiredResultRecognition = "ERROR: " & warningText
    Else
        MigrateRetiredResultRecognition = "OK"
    End If
    Exit Function
Failed:
    MigrateRetiredResultRecognition = "ERROR: " & CStr(Err.Number) & " - " & Err.Description
End Function

' Workflow entry: a sheet that cannot be cleaned is reported but does not block preparation.
Private Sub CleanRetiredResultRecognitionForWorkflow()
    Dim warningText As String

    RemoveRetiredResultRecognitionSheets warningText
    If Len(warningText) > 0 Then
        MsgBox U("65E7,7ED3,679C,8BC6,522B,9875,9762,6E05,7406,672A,5168,90E8,5B8C,6210,FF1A") & _
               vbCrLf & warningText, vbExclamation
    End If
End Sub

' Per-sheet failures are appended to warningText and the remaining sheets are still processed.
Private Sub RemoveRetiredResultRecognitionSheets(ByRef warningText As String)
    Dim i As Long
    Dim buttonNames As Object
    Dim procedureNames As Object
    Dim oldDisplayAlerts As Boolean
    Dim stateCaptured As Boolean

    On Error GoTo FatalError
    Set buttonNames = SplitToSet(RETIRED_BUTTON_LIST)
    Set procedureNames = SplitToSet(RETIRED_PROCEDURE_LIST)
    oldDisplayAlerts = Application.DisplayAlerts
    stateCaptured = True
    Application.DisplayAlerts = False

    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        TryRemoveRetiredFromSheet ThisWorkbook.Worksheets(i), buttonNames, procedureNames, _
                                  warningText
    Next i

SafeExit:
    On Error Resume Next
    If stateCaptured Then Application.DisplayAlerts = oldDisplayAlerts
    On Error GoTo 0
    Exit Sub

FatalError:
    warningText = warningText & IIf(Len(warningText) > 0, vbCrLf, vbNullString) & _
                  CStr(Err.Number) & " - " & Err.Description
    Resume SafeExit
End Sub

' The marked panel is generated content. Review sheets keep their audit trail and marker.
Private Sub TryRemoveRetiredFromSheet(ByVal ws As Worksheet, _
                                      ByVal buttonNames As Object, _
                                      ByVal procedureNames As Object, _
                                      ByRef warningText As String)
    Dim markerValue As String
    Dim sheetName As String

    On Error Resume Next
    sheetName = ws.Name
    markerValue = CStr(ws.Range(MARKER_CELL).Value2)
    Err.Clear
    On Error GoTo SheetError

    If StrComp(markerValue, RETIRED_PANEL_MARKER, vbTextCompare) = 0 Then
        If ThisWorkbook.Worksheets.Count <= 1 Then
            Err.Raise vbObjectError + 2911, "TryRemoveRetiredFromSheet", _
                      "Cannot delete the only worksheet."
        End If
        ws.Delete
    Else
        TryRemoveRetiredButtons ws, _
            StrComp(markerValue, RETIRED_REVIEW_MARKER, vbTextCompare) = 0, _
            buttonNames, procedureNames
    End If
    Exit Sub

SheetError:
    warningText = warningText & IIf(Len(warningText) > 0, vbCrLf, vbNullString) & _
                  sheetName & ": " & CStr(Err.Number) & " - " & Err.Description
    Err.Clear
End Sub

' Build a case-insensitive set from a comma-separated list.
Private Function SplitToSet(ByVal items As String) As Object
    Dim parts As Variant
    Dim i As Long
    Dim result As Object

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = 1
    parts = Split(items, ",")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(CStr(parts(i)))) > 0 Then
            result(Trim$(CStr(parts(i)))) = True
        End If
    Next i
    Set SplitToSet = result
End Function

Private Sub TryRemoveRetiredButtons(ByVal ws As Worksheet, _
                                    ByVal isReview As Boolean, _
                                    ByVal buttonNames As Object, _
                                    ByVal procedureNames As Object)
    Dim shape As Object
    Dim shapeName As Variant
    Dim shapeNames As Collection
    Dim actionText As String

    Set shapeNames = New Collection
    For Each shape In ws.Shapes
        actionText = vbNullString
        On Error Resume Next
        actionText = CStr(shape.OnAction)
        Err.Clear
        On Error GoTo 0
        If IsRetiredQualifiedAction(actionText) Or _
           (buttonNames.Exists(shape.Name) And IsRetiredModuleMacro(actionText)) Then
            shapeNames.Add shape.Name
        ElseIf isReview And buttonNames.Exists(shape.Name) Then
            ' Shapes without an action (such as the source image) are never matched here.
            If IsOwnWorkbookAction(actionText) And _
               procedureNames.Exists(BareProcedureName(actionText)) Then
                shapeNames.Add shape.Name
            End If
        End If
    Next shape

    For Each shapeName In shapeNames
        ws.Shapes(CStr(shapeName)).Delete
    Next shapeName
End Sub

Private Function IsRetiredQualifiedAction(ByVal actionText As String) As Boolean
    IsRetiredQualifiedAction = IsOwnWorkbookAction(actionText) And _
                               IsRetiredModuleMacro(actionText)
End Function

' True when the action has no workbook qualifier or names this workbook.
Private Function IsOwnWorkbookAction(ByVal actionText As String) As Boolean
    Dim position As Long
    Dim ownerName As String

    position = InStrRev(actionText, "!")
    If position > 0 Then
        ownerName = Left$(actionText, position - 1)
        If Left$(ownerName, 1) = "'" And Right$(ownerName, 1) = "'" Then
            ownerName = Replace(Mid$(ownerName, 2, Len(ownerName) - 2), "''", "'")
        End If
        If InStrRev(ownerName, "\") > 0 Then
            ownerName = Mid$(ownerName, InStrRev(ownerName, "\") + 1)
        End If
        If StrComp(ownerName, ThisWorkbook.Name, vbTextCompare) <> 0 Then Exit Function
    End If
    IsOwnWorkbookAction = True
End Function

Private Function IsRetiredModuleMacro(ByVal actionText As String) As Boolean
    Dim macroName As String

    macroName = Mid$(actionText, InStrRev(actionText, "!") + 1)
    IsRetiredModuleMacro = _
        LCase$(Left$(macroName, Len("modArkImageResults."))) = "modarkimageresults." Or _
        LCase$(Left$(macroName, Len("modArkImageMapping."))) = "modarkimagemapping."
End Function

' "'Book.xlsm'!Procedure" -> "Procedure"; module-qualified actions return an empty string.
Private Function BareProcedureName(ByVal actionText As String) As String
    Dim macroName As String

    macroName = Mid$(actionText, InStrRev(actionText, "!") + 1)
    If InStr(1, macroName, ".") = 0 Then BareProcedureName = macroName
End Function

Private Sub TryRemoveLegacyConsoleSheet(ByVal ws As Worksheet, ByRef warningText As String)
    Dim markerValue As String

    On Error GoTo SheetError

    markerValue = CStr(ws.Range(MARKER_CELL).Value2)
    If InStr(1, markerValue, "SHEET_CONSOLE", vbTextCompare) > 0 Then
        ws.Delete
    End If
    Exit Sub

SheetError:
    warningText = warningText & IIf(Len(warningText) > 0, vbCrLf, vbNullString) & _
                  ws.Name & ": " & CStr(Err.Number) & " - " & Err.Description
    Err.Clear
End Sub

Private Sub SetDrawingObjectDoNotPrint(ByVal ws As Worksheet, ByVal objectName As String)
    On Error Resume Next
    ws.DrawingObjects(objectName).PrintObject = False
    Err.Clear
    On Error GoTo 0
End Sub
