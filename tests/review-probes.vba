' Injected into the core module of a disposable workbook only; never shipped.
Private Sub ReviewAssert(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise vbObjectError + 3900, "ReviewRegression", message
End Sub

Public Function ReviewPhotoRegression(ByVal folder As String) As String
    Dim wb As Workbook, ws As Worksheet, oldPhoto As Object, userShape As Object
    Dim failure As Long, description As String, mode As Long
    On Error GoTo Failed
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    Set userShape = ws.Shapes.AddShape(1, 200, 0, 20, 20)
    userShape.Name = "UserPicture"
    For mode = 1 To 3
        If mode = 1 Then
            ReplaceAutoPhotosSafely ws, vbNullString, folder & "\photo.png", "A1:B4", "C1:D4"
        ElseIf mode = 2 Then
            ReplaceAutoPhotosSafely ws, folder & "\photo.png", vbNullString, "A1:B4", "C1:D4"
        Else
            ReplaceAutoPhotosSafely ws, folder & "\photo.png", folder & "\photo.png", "A1:B4", "C1:D4"
        End If
        ReviewAssert ws.Shapes.Count = IIf(mode = 3, 3, 2), "Wrong photo count after replacement."
        ReviewAssert userShape.Name = "UserPicture", "User shape changed."
    Next mode
    Set oldPhoto = ws.Shapes(PHOTO_PREFIX & "LEFT")
    On Error Resume Next
    ReplaceAutoPhotosSafely ws, folder & "\photo.png", folder & "\photo.png", "A1:B4", "NOT_A_RANGE"
    failure = Err.Number
    Err.Clear
    On Error GoTo Failed
    ReviewAssert failure <> 0, "Invalid second photo target must fail."
    ReviewAssert ws.Shapes.Count = 3, "Failure lost old photos or leaked staging objects."
    ReviewAssert oldPhoto.Name = PHOTO_PREFIX & "LEFT", "Old photo did not survive."
    ws.Name = "FailCommitFixture"
    On Error Resume Next
    ReplaceAutoPhotosSafely ws, folder & "\photo.png", folder & "\photo.png", "A1:B4", "C1:D4"
    failure = Err.Number
    Err.Clear
    On Error GoTo Failed
    ReviewAssert failure = vbObjectError + 3990, "Original commit failure was not preserved."
    ReviewAssert ws.Shapes.Count = 3, "Commit rollback lost old photos or leaked objects."
    ReviewAssert oldPhoto.Name = PHOTO_PREFIX & "LEFT", "Commit rollback lost original name."
    wb.Close False
    ReviewPhotoRegression = "PASS"
    Exit Function
Failed:
    description = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    ReviewPhotoRegression = "FAIL: " & description
End Function

Public Function ReviewLinkRegression(ByVal folder As String) As String
    Dim original As String, actual As String, failure As Long
    On Error GoTo Failed
    original = "='C:\B\[same.xlsx]Sheet1'!A1"
    actual = ReplaceExcelLinkText(original, "C:\A\same.xlsx", "C:\New\new.xlsx")
    ReviewAssert actual = original, "An unrelated directory's same.xlsx was rewritten: " & actual
    actual = ReplaceExcelLinkText("='C:\A\[same.xlsx]Sheet1'!A1", "C:\A\same.xlsx", "C:\New\new.xlsx")
    ReviewAssert actual = "='C:\New\[new.xlsx]Sheet1'!A1", "Exact source not replaced."
    ReviewAssert Not FormulaReferencesLink(original, "C:\A\same.xlsx", 0), "Wrong directory accepted as source."
    ReviewAssert FormulaReferencesLink(original, "C:\B\same.xlsx", 0), "Exact source not confirmed."
    ReviewAssert Not TextContainsResidualOldLink(original, "C:\A\same.xlsx", "C:\New\new.xlsx"), "Unrelated old filename blocked replacement."
    original = "='C:\A\[same.xlsx]Sheet1'!A1+'C:\B\[same.xlsx]Sheet1'!A1"
    actual = ReplaceExcelLinkText(original, "C:\A\same.xlsx", "C:\New\new.xlsx")
    ReviewAssert actual = "='C:\New\[new.xlsx]Sheet1'!A1+'C:\B\[same.xlsx]Sheet1'!A1", "Multi-source formula changed unrelated reference."
    original = "='C:/A/[same.xlsx]Sheet1'!A1"
    actual = ReplaceExcelLinkText(original, "C:\A\same.xlsx", "C:\O'Brien\new.xlsx")
    ReviewAssert actual = "='C:\O''Brien\[new.xlsx]Sheet1'!A1", "Separator or apostrophe escaping failed."
    original = "='C:\A\[same.xlsx]Sheet1'!A1"
    original = "=" & Chr$(34) & original & Chr$(34)
    ReviewAssert ReplaceExcelLinkText(original, "C:\A\same.xlsx", "C:\New\new.xlsx") = original, "Formula string literal was rewritten."
    ReviewAssert Not FormulaReferencesLink(original, "C:\A\same.xlsx", 0), "String literal counted as external source."
    ReviewAssert CountFormulaWorkbookSourcesForTest("=[same.xlsx]" & U("53C2,6570") & "!A1") = 1, "Unquoted Unicode worksheet source was omitted."
    On Error Resume Next
    actual = ReplaceExcelLinkText("=[same.xlsx]Sheet1!A1", "C:\A\same.xlsx", "C:\New\new.xlsx")
    failure = Err.Number
    Err.Clear
    On Error GoTo Failed
    ReviewAssert failure <> 0, "Ambiguous filename-only reference must be rejected."
    ReviewLinkRegression = "PASS"
    Exit Function
Failed:
    ReviewLinkRegression = "FAIL: " & Err.Description
End Function

Public Function ReviewCacheRegression(ByVal folder As String) As String
    Dim wb As Workbook, ws As Worksheet, keeper As Worksheet, shape As Object
    Dim tracker As clsReportProofreadChangeTracker, description As String
    On Error GoTo Failed
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    Set keeper = wb.Worksheets.Add
    Set tracker = New clsReportProofreadChangeTracker
    tracker.StartTracking wb
    ws.Range("A1").Formula = "=12345"
    ws.Range("A2").Value2 = 45000
    ws.Visible = xlSheetHidden
    MarkReportContentChanged wb, Nothing
    MarkReportProofreadingCompleted wb, vbNullString
    ReviewAssert Not IsReportProofreadingRequired(wb, vbNullString), "Unchanged cache must be reusable."
    ws.Visible = xlSheetVisible
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Unhidden report reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    ws.Rows(2).Hidden = True
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Hidden record row reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    ws.Columns(1).ColumnWidth = 3
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Changed width reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    ws.Range("A1").Font.Size = 25
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Changed font reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    ws.PageSetup.PrintArea = "$A$1:$B$4"
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Changed print area reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    Set shape = ws.Shapes.AddShape(1, 0, 0, 30, 30)
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "New obstruction reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    shape.Left = 100
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Moved obstruction reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    ws.Range("A2").NumberFormat = "yyyy-mm-dd"
    ReviewAssert IsReportProofreadingRequired(wb, vbNullString), "Changed calibration date format reused stale cache."
    MarkReportProofreadingCompleted wb, vbNullString
    ReviewAssert Not IsReportProofreadingRequired(wb, vbNullString), "Unchanged layout must remain reusable."
    wb.Close False
    ReviewCacheRegression = "PASS"
    Exit Function
Failed:
    description = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    ReviewCacheRegression = "FAIL: " & description
End Function

' PERSISTENCE PROBES
Public Sub ReviewArchiveFixture(ByVal source As Workbook, ByVal path As String)
    Dim archive As Workbook
    Set archive = Workbooks.Add(xlWBATWorksheet)
    archive.Worksheets(1).Range("A1").Value2 = "Controlled archive artifact for package-state tests"
    archive.SaveAs path, xlOpenXMLWorkbook
    archive.Close False
End Sub

Public Sub ReviewTrace(ByVal message As String)
    Dim handle As Integer
    handle = FreeFile
    Open CStr(ThisWorkbook.Worksheets("ReviewControl").Range("B1").Value2) & "\trace.txt" For Append As #handle
    Print #handle, message
    Close #handle
End Sub

Public Function ReviewMessage(ByVal Prompt As String, Optional ByVal Buttons As Long = 0, Optional ByVal Title As String = "") As Long
    ReviewTrace Prompt
    ReviewMessage = vbYes
End Function

Public Function ReviewInputBox(ByVal Prompt As String, Optional ByVal Title As String = "", Optional ByVal Default As String = "") As String
    ReviewInputBox = CStr(ThisWorkbook.Worksheets("ReviewControl").Range("B2").Value2)
End Function

Public Function ReviewCustomPackageRegression(ByVal folder As String) As String
    Dim control As Worksheet, parameters As Worksheet, record As Worksheet, mapping As Worksheet
    Dim settings As Worksheet, result As Object, copy As Workbook
    Dim required As Variant, mode As Long, batch As String, copyPath As String
    Dim description As String, state As Object, status As String
    On Error GoTo Failed
    Set state = modOfficeSafety.CaptureExcelState()
    InitializeReportProofreadingChangeTracking
    Set control = ThisWorkbook.Worksheets.Add
    control.Name = "ReviewControl"
    control.Range("B1").Value2 = folder
    Set parameters = ThisWorkbook.Worksheets.Add
    parameters.Name = U("53C2,6570")
    For Each required In Array("H6", "H9", "H14", "H15", "H16", "H21", "H22", "H31")
        parameters.Range(CStr(required)).Value2 = "Fixture"
    Next required
    parameters.Range("A35").Value2 = U("9053,8DEF,963B,529B")
    parameters.Range("B35").Value2 = U("56FD,516D")
    parameters.Range("H35").Value2 = "A:90.75"
    parameters.Range("O35").Value2 = "B:0.9956"
    parameters.Range("V35").Value2 = "C:0.0266"
    Set record = ThisWorkbook.Worksheets.Add
    record.Name = U("65B0,8BB0,5F55,5355")
    record.Range("B2").Value2 = U("76EE,6807,963B,529B,7CFB,6570")
    Set settings = ThisWorkbook.Worksheets.Add
    settings.Name = SETTINGS_SHEET
    Set settings = ThisWorkbook.Worksheets.Add
    settings.Name = PROOF_SHEET
    Set settings = ThisWorkbook.Worksheets.Add
    settings.Name = CHECK_SHEET
    Set mapping = ThisWorkbook.Worksheets.Add
    mapping.Name = LinkMapSheetName()
    mapping.Range("C5").Formula = "=" & Chr$(34) & Chr$(34)
    For mode = 1 To 2
        control.Range("B2").Value2 = IIf(mode = 1, "SUCCESS", "FAIL")
        ReviewTrace "Starting custom package"
        Set result = modReportPackage.ExecuteReportPackage(ThisWorkbook, "CUSTOM_LINKS")
        ReviewTrace CStr(result("Status")) & ": " & CStr(result("Detail"))
        batch = CStr(result("BatchId"))
        status = IIf(mode = 1, "COMPLETED", "FAILED_RECOVERABLE")
        ReviewAssert CStr(result("Status")) = status, "Custom workflow failed: " & CStr(result("Detail"))
        copyPath = folder & "\" & CStr(control.Range("B2").Value2) & U("005F,5DE5,4F5C,7248,002E,0078,006C,0073,006D")
        If mode = 1 Then
            Set copy = result("Workbook")
            copy.Close False
            Set copy = Nothing
        End If
        Set copy = modOfficeSafety.OpenWorkbookSafely(copyPath)
        ReviewAssert modReportPackage.ReportPackageLogContains(copy, batch, status), "Custom workflow did not persist terminal status to working copy."
        ReviewAssert Not modReportPackage.ReportPackageLogContains(ThisWorkbook, batch, status), "Custom workflow wrote copy status to template."
        With copy.Worksheets(modReportPackage.ReportPackageLogSheetName())
            ReviewAssert InStr(1, CStr(.Cells(.Cells(.Rows.Count, "A").End(xlUp).Row, "F").Value2), "ARCHIVE", vbTextCompare) > 0, "Custom artifact log missing archive."
        End With
        copy.Close False
        Set copy = Nothing
        ReviewAssert CBool(state("EnableEvents")) = Application.EnableEvents, "Custom workflow did not restore events."
        ReviewAssert CLng(state("Calculation")) = Application.Calculation, "Custom workflow did not restore calculation."
    Next mode
    ReviewCustomPackageRegression = "PASS"
    Exit Function
Failed:
    description = Err.Description
    On Error Resume Next
    If Not copy Is Nothing Then copy.Close False
    modOfficeSafety.RestoreExcelState state
    ReviewCustomPackageRegression = "FAIL: " & description
End Function

Public Function ReviewPackagePersistenceRegression(ByVal folder As String) As String
    Dim template As Workbook, copy As Workbook, reopened As Workbook
    Dim result As Object, batch As String, copyPath As String
    Dim description As String, failure As Long, mode As Long, status As String
    On Error GoTo Failed
    Set template = Workbooks.Add(xlWBATWorksheet)
    template.SaveAs folder & "\template.xlsx", xlOpenXMLWorkbook
    For mode = 1 To 2
        Set result = modReportPackage.StartReportPackage(template, "CUSTOM_LINKS")
        batch = CStr(result("BatchId"))
        copyPath = folder & "\working" & CStr(mode) & ".xlsx"
        template.SaveCopyAs copyPath
        Set copy = modOfficeSafety.OpenWorkbookSafely(copyPath, 0, False)
        modReportPackage.AttachReportPackageWorkbook result, copy
        modReportPackage.RecordReportPackageArtifact result, "WORKING_WORKBOOK", copyPath
        If mode = 1 Then
            status = "COMPLETED"
            modReportPackage.MarkReportPackageCompleted result, "WORKING_WORKBOOK=" & copyPath
        Else
            status = "FAILED_RECOVERABLE"
            modReportPackage.MarkReportPackageFailed result, "INJECTED_PDF_FAILURE", "PDF export failed."
        End If
        ReviewAssert copy.Saved, "Terminal log must be saved before closing."
        copy.Close False
        Set copy = Nothing
        Set reopened = modOfficeSafety.OpenWorkbookSafely(copyPath)
        ReviewAssert modReportPackage.ReportPackageLogContains(reopened, batch, status), "Terminal state missing after reopen."
        ReviewAssert Not modReportPackage.ReportPackageLogContains(template, batch, status), "Copy status leaked into template."
        With reopened.Worksheets(modReportPackage.ReportPackageLogSheetName())
            ReviewAssert InStr(CStr(.Cells(.Cells(.Rows.Count, "A").End(xlUp).Row, "F").Value2), copyPath) > 0, "Artifact missing after reopen."
        End With
        reopened.Close False
        Set reopened = Nothing
    Next mode

    ' A successful in-memory status must not hide failure to persist it.
    Set result = modReportPackage.StartReportPackage(template, "CUSTOM_LINKS")
    copyPath = folder & "\readonly.xlsx"
    template.SaveCopyAs copyPath
    Set copy = modOfficeSafety.OpenWorkbookSafely(copyPath, 0, False)
    modReportPackage.AttachReportPackageWorkbook result, copy
    copy.ChangeFileAccess xlReadOnly
    On Error Resume Next
    modReportPackage.MarkReportPackageCompleted result, "TEST"
    failure = Err.Number
    Err.Clear
    On Error GoTo Failed
    ReviewAssert failure <> 0, "Read-only log save must fail explicitly."
    ReviewAssert CStr(result("Status")) = "FAILED_RECOVERABLE", "Save failure incorrectly reported COMPLETED."
    ReviewAssert InStr(CStr(result("Detail")), "LOG_PERSISTENCE_FAILURE") > 0, "Save failure detail missing."
    copy.Close False
    Set copy = Nothing
    template.Close False
    ReviewPackagePersistenceRegression = "PASS"
    Exit Function
Failed:
    description = Err.Description
    On Error Resume Next
    If Not copy Is Nothing Then copy.Close False
    If Not reopened Is Nothing Then reopened.Close False
    If Not template Is Nothing Then template.Close False
    ReviewPackagePersistenceRegression = "FAIL: " & description
End Function
