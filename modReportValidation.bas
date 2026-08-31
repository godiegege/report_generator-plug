Attribute VB_Name = "modReportValidation"
Option Explicit
Option Private Module

' V105: hidden physical report worksheets are out of scope even when the
' Parameters sheet still contains a formal report number for them.
Private Const SEVERITY_BLOCKING As Long = 2
Private Const SEVERITY_WARNING As Long = 1
Private Const VIN_VALUE_SEARCH_COLUMNS As Long = 16

Public Function ValidateReportPackage( _
    ByVal workbook As Workbook, _
    Optional ByVal scope As String = "ALL", _
    Optional ByVal selectedReportSheetName As String = vbNullString, _
    Optional ByVal selectedReportNumber As String = vbNullString) As Object

    Dim result As Object
    Dim reportSheet As Worksheet
    Dim recordSheet As Worksheet
    Dim configuredReportName As String
    Dim resolvedReportNumber As String

    If workbook Is Nothing Then
        Err.Raise vbObjectError + 3401, "ValidateReportPackage", _
            modEmissionReportCore.DecodeUnicodeText( _
                "62A5,544A,6821,5BF9,9700,8981,5DE5,4F5C,7C3F,3002")
    End If

    Set result = CreateValidationResult(scope)
    Set recordSheet = FindRecordWorksheet(workbook)

    If StrComp(Trim$(scope), "SINGLE", vbTextCompare) = 0 Then
        If modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
            workbook, selectedReportSheetName, configuredReportName, _
            resolvedReportNumber) Then

            AppendIssues result, ValidateRecordReportConsistency( _
                workbook, selectedReportSheetName, resolvedReportNumber, recordSheet, _
                configuredReportName)
        End If
    Else
        For Each reportSheet In workbook.Worksheets
            configuredReportName = vbNullString
            If modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
                workbook, reportSheet.Name, configuredReportName, _
                resolvedReportNumber) Then
                AppendIssues result, ValidateRecordReportConsistency( _
                    workbook, reportSheet.Name, resolvedReportNumber, recordSheet, _
                    configuredReportName)
            End If
        Next reportSheet
    End If

    Set ValidateReportPackage = result
End Function

Public Function ValidateRecordReportConsistency( _
    ByVal workbook As Workbook, _
    ByVal reportSheetName As String, _
    ByVal reportNumber As String, _
    Optional ByVal recordSheet As Worksheet, _
    Optional ByVal configuredReportName As String = vbNullString) As Collection

    Dim issues As New Collection
    Dim reportSheet As Worksheet
    Dim effectiveRecordSheet As Worksheet
    Dim fieldNames As Variant
    Dim fieldName As Variant
    Dim reportValue As String
    Dim recordValue As String
    Dim reportLocation As String
    Dim recordLocation As String
    Dim lookupName As String
    Dim recordSectionStartRow As Long
    Dim recordSectionEndRow As Long

    If workbook Is Nothing Then
        Err.Raise vbObjectError + 3402, "ValidateRecordReportConsistency", _
            modEmissionReportCore.DecodeUnicodeText( _
                "4E00,81F4,6027,6821,5BF9,9700,8981,5DE5,4F5C,7C3F,3002")
    End If

    If Not modEmissionReportCore.IsReportNumberEligibleForPdf(reportNumber) Then
        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    If Not WorksheetExists(workbook, reportSheetName) Then
        issues.Add CreateIssue("REPORT_SHEET_NOT_FOUND", SEVERITY_BLOCKING, _
            reportNumber, reportSheetName, vbNullString, vbNullString, _
            modEmissionReportCore.DecodeUnicodeText( _
                "672A,627E,5230,5DF2,914D,7F6E,7684,62A5,544A,5DE5,4F5C,8868,3002"))
        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    Set reportSheet = workbook.Worksheets(reportSheetName)
    If Not modEmissionReportCore.IsReportWorksheetActiveForCurrentRun( _
        workbook, reportSheetName) Then

        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    If recordSheet Is Nothing Then Set effectiveRecordSheet = FindRecordWorksheet(workbook) Else Set effectiveRecordSheet = recordSheet

    If effectiveRecordSheet Is Nothing Then
        issues.Add CreateIssue("RECORD_SHEET_NOT_FOUND", SEVERITY_BLOCKING, _
            reportNumber, reportSheetName, vbNullString, vbNullString, _
            modEmissionReportCore.DecodeUnicodeText( _
                "672A,627E,5230,8BB0,5F55,5355,5DE5,4F5C,8868,3002"))
        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    lookupName = Trim$(configuredReportName)
    If lookupName = vbNullString Then lookupName = reportSheetName

    If Not modEmissionReportCore.TryGetRecordSectionBoundsForReport( _
        effectiveRecordSheet, lookupName, reportSheetName, _
        recordSectionStartRow, recordSectionEndRow) Then

        issues.Add CreateIssue("RECORD_SECTION_NOT_FOUND", SEVERITY_BLOCKING, _
            reportNumber, effectiveRecordSheet.Name, lookupName, _
            modEmissionReportCore.DecodeUnicodeText( _
                "9700,8981,5339,914D,7684,8BB0,5F55,5355,533A,6BB5,3002"), _
            modEmissionReportCore.DecodeUnicodeText( _
                "672A,627E,5230,8BB0,5F55,5355,4E0E,62A5,544A,4E00,81F4,6027,6821,5BF9,6240,9700,7684,8BB0,5F55,5355,533A,6BB5,3002"))
        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    fieldNames = Array("VIN")
    For Each fieldName In fieldNames
        reportValue = FindFieldValue(reportSheet, CStr(fieldName), reportLocation)
        recordValue = FindFieldValue( _
            effectiveRecordSheet, CStr(fieldName), recordLocation, _
            recordSectionStartRow, recordSectionEndRow)

        If reportValue = vbNullString Or recordValue = vbNullString Then
            issues.Add CreateIssue("RECORD_REPORT_FIELD_MISSING", SEVERITY_BLOCKING, _
                reportNumber, CStr(fieldName), _
                modEmissionReportCore.DecodeUnicodeText("62A5,544A,003D") & _
                reportValue & modEmissionReportCore.DecodeUnicodeText( _
                "FF1B,8BB0,5F55,5355,003D") & recordValue, _
                modEmissionReportCore.DecodeUnicodeText( _
                    "62A5,544A,548C,8BB0,5F55,5355,5747,987B,586B,5199,8BE5,5B57,6BB5,3002"), _
                modEmissionReportCore.DecodeUnicodeText( _
                    "8BB0,5F55,5355,4E0E,62A5,544A,4E00,81F4,6027,5B57,6BB5,7F3A,5931,FF1A") & CStr(fieldName))
        ElseIf Not FieldValuesMatch(CStr(fieldName), reportValue, recordValue) Then
            issues.Add CreateIssue("RECORD_REPORT_FIELD_MISMATCH", SEVERITY_BLOCKING, _
                reportNumber, CStr(fieldName), _
                modEmissionReportCore.DecodeUnicodeText("62A5,544A,003D") & _
                reportValue & modEmissionReportCore.DecodeUnicodeText( _
                "FF1B,8BB0,5F55,5355,003D") & recordValue, _
                modEmissionReportCore.DecodeUnicodeText( _
                    "5B57,6BB5,89C4,8303,5316,540E,5FC5,987B,5B8C,5168,4E00,81F4,3002"), _
                modEmissionReportCore.DecodeUnicodeText( _
                    "8BB0,5F55,5355,4E0E,62A5,544A,5B57,6BB5,4E0D,4E00,81F4,FF1A") & CStr(fieldName))
        End If
    Next fieldName

    Set ValidateRecordReportConsistency = issues
End Function

Public Function HasBlockingIssues(ByVal validationResult As Object) As Boolean
    If validationResult Is Nothing Then Exit Function
    HasBlockingIssues = (CLng(validationResult("BlockingCount")) > 0)
End Function

Public Function IssueCount(ByVal issues As Collection) As Long
    If issues Is Nothing Then Exit Function
    IssueCount = issues.Count
End Function

Public Function CreateIssue( _
    ByVal code As String, _
    ByVal severity As Long, _
    ByVal reportNumber As String, _
    ByVal locationText As String, _
    ByVal actualValue As String, _
    ByVal expectedValue As String, _
    ByVal summary As String) As Object

    Dim issue As Object

    Set issue = CreateObject("Scripting.Dictionary")
    issue.CompareMode = vbTextCompare
    issue("Code") = code
    issue("Severity") = severity
    issue("ReportNumber") = reportNumber
    issue("Location") = locationText
    issue("Actual") = actualValue
    issue("Expected") = expectedValue
    issue("Confirmed") = False
    issue("Summary") = summary
    Set CreateIssue = issue
End Function

Public Sub AppendIssues(ByVal validationResult As Object, ByVal issues As Collection)
    Dim issue As Variant

    If validationResult Is Nothing Then Exit Sub
    If issues Is Nothing Then Exit Sub

    For Each issue In issues
        validationResult("Issues").Add issue
        If CLng(issue("Severity")) >= SEVERITY_BLOCKING Then
            validationResult("BlockingCount") = CLng(validationResult("BlockingCount")) + 1
        ElseIf CLng(issue("Severity")) = SEVERITY_WARNING Then
            validationResult("WarningCount") = CLng(validationResult("WarningCount")) + 1
        End If
    Next issue
End Sub

Private Function CreateValidationResult(ByVal scope As String) As Object
    Dim result As Object
    Dim issues As Collection

    Set result = CreateObject("Scripting.Dictionary")
    Set issues = New Collection
    result.CompareMode = vbTextCompare
    result("Scope") = UCase$(Trim$(scope))
    result.Add "Issues", issues
    result("BlockingCount") = CLng(0)
    result("WarningCount") = CLng(0)
    Set CreateValidationResult = result
End Function

Private Function FindRecordWorksheet(ByVal workbook As Workbook) As Worksheet
    Dim candidate As Worksheet

    For Each candidate In workbook.Worksheets
        If modEmissionReportCore.IsRecognizedRecordFormWorksheet(candidate) Then
            Set FindRecordWorksheet = candidate
            Exit Function
        End If
    Next candidate
End Function

Private Function IsConfiguredReportWorksheet( _
    ByVal workbook As Workbook, _
    ByVal worksheet As Worksheet) As Boolean

    Dim settingsSheet As Worksheet
    Dim rowIndex As Long
    Dim lastRow As Long

    If Not modEmissionReportCore.IsReportWorksheetActiveForCurrentRun( _
        workbook, worksheet.Name) Then Exit Function
    If InStr(1, worksheet.Name, ChrW$(&H8BB0) & ChrW$(&H5F55), vbTextCompare) > 0 Then Exit Function
    If InStr(1, worksheet.Name, ChrW$(&H8BBE) & ChrW$(&H7F6E), vbTextCompare) > 0 Then Exit Function
    If InStr(1, worksheet.Name, "PDF", vbTextCompare) > 0 Then Exit Function

    For Each settingsSheet In workbook.Worksheets
        If InStr(1, settingsSheet.Name, ChrW$(&H8BBE) & ChrW$(&H7F6E), vbTextCompare) > 0 Or _
           StrComp(settingsSheet.Name, "AutomationSettings", vbTextCompare) = 0 Then

            lastRow = settingsSheet.Cells(settingsSheet.Rows.Count, "A").End(xlUp).Row
            For rowIndex = 1 To lastRow
                If StrComp(Trim$(CStr(settingsSheet.Cells(rowIndex, "A").Value2)), _
                    worksheet.Name, vbTextCompare) = 0 Then

                    IsConfiguredReportWorksheet = True
                    Exit Function
                End If
            Next rowIndex
        End If
    Next settingsSheet
End Function

Private Function FindFieldValue( _
    ByVal worksheet As Worksheet, _
    ByVal fieldName As String, _
    ByRef locationText As String, _
    Optional ByVal sectionStartRow As Long = 0, _
    Optional ByVal sectionEndRow As Long = 0) As String

    Dim labels As Variant
    Dim labelItem As Variant
    Dim searchRange As Range
    Dim foundCell As Range
    Dim nextCell As Range
    Dim candidate As Range
    Dim firstAddress As String
    Dim sectionRows As Range

    Set searchRange = worksheet.UsedRange
    If sectionStartRow > 0 Then
        If sectionEndRow < sectionStartRow Then Exit Function

        On Error Resume Next
        Set sectionRows = worksheet.Rows( _
            CStr(sectionStartRow) & ":" & CStr(sectionEndRow))
        Set searchRange = Intersect(searchRange, sectionRows)
        On Error GoTo 0
        If searchRange Is Nothing Then Exit Function
    End If
    labels = FieldLabels(fieldName)
    For Each labelItem In labels
        Set foundCell = Nothing
        On Error Resume Next
        Set foundCell = searchRange.Find(What:=CStr(labelItem), _
            After:=searchRange.Cells(searchRange.Cells.Count), _
            LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, MatchCase:=False)
        On Error GoTo 0

        If Not foundCell Is Nothing Then
            firstAddress = foundCell.Address
            Do
                If IsVisibleRecordCell(foundCell) Then
                    Set candidate = FirstUsableSameRowValueCell( _
                        CStr(fieldName), foundCell)
                    If Not candidate Is Nothing Then
                        If Not IsError(candidate.Value2) Then
                            FindFieldValue = Trim$(CStr(candidate.Value2))
                            locationText = worksheet.Name & "!" & candidate.Address(False, False)
                            Exit Function
                        End If
                    End If
                End If

                Set nextCell = Nothing
                On Error Resume Next
                Set nextCell = searchRange.FindNext(After:=foundCell)
                On Error GoTo 0
                Set foundCell = nextCell
                If foundCell Is Nothing Then Exit Do
            Loop While StrComp(foundCell.Address, firstAddress, vbTextCompare) <> 0
        End If
    Next labelItem
End Function

Private Function FieldLabels(ByVal fieldName As String) As Variant
    Select Case fieldName
        Case "VIN"
            FieldLabels = Array("VIN", "VIN:", _
                modEmissionReportCore.DecodeUnicodeText("0056,0049,004E,FF1A"), _
                modEmissionReportCore.DecodeUnicodeText("8F66,8F86,8BC6,522B,4EE3,53F7"), _
                modEmissionReportCore.DecodeUnicodeText("8F66,8F86,8BC6,522B,4EE3,53F7,003A"), _
                modEmissionReportCore.DecodeUnicodeText("8F66,8F86,8BC6,522B,4EE3,53F7,FF1A"), _
                modEmissionReportCore.DecodeUnicodeText("6837,8F66,0056,0049,004E,53F7"), _
                modEmissionReportCore.DecodeUnicodeText("6837,8F66,0020,0056,0049,004E,0020,53F7"), _
                modEmissionReportCore.DecodeUnicodeText("8F66,67B6,53F7"))
        Case "VEHICLE_MODEL"
            FieldLabels = Array( _
                modEmissionReportCore.DecodeUnicodeText("8F66,8F86,578B,53F7"), _
                modEmissionReportCore.DecodeUnicodeText("6837,54C1,578B,53F7"))
        Case "ROAD_LOAD_A"
            FieldLabels = Array( _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,8F7D,8377,7CFB,6570,0041"), _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,884C,9A76,963B,529B,0041"), _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,963B,529B,0041"), _
                "Road load A")
        Case "ROAD_LOAD_B"
            FieldLabels = Array( _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,8F7D,8377,7CFB,6570,0042"), _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,884C,9A76,963B,529B,0042"), _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,963B,529B,0042"), _
                "Road load B")
        Case "ROAD_LOAD_C"
            FieldLabels = Array( _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,8F7D,8377,7CFB,6570,0043"), _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,884C,9A76,963B,529B,0043"), _
                modEmissionReportCore.DecodeUnicodeText("9053,8DEF,963B,529B,0043"), _
                "Road load C")
    End Select
End Function

Private Function FirstUsableSameRowValueCell( _
    ByVal fieldName As String, _
    ByVal labelCell As Range) As Range

    Dim candidate As Range
    Dim firstValueColumn As Long
    Dim columnOffset As Long

    If labelCell.MergeCells Then
        firstValueColumn = labelCell.MergeArea.Column + _
            labelCell.MergeArea.Columns.Count
    Else
        firstValueColumn = labelCell.Column + 1
    End If

    For columnOffset = 0 To VIN_VALUE_SEARCH_COLUMNS - 1
        Set candidate = labelCell.Worksheet.Cells( _
            labelCell.Row, firstValueColumn + columnOffset)
        If IsVisibleRecordCell(candidate) Then
            If Not IsError(candidate.Value2) Then
            If IsAcceptedFieldValue(fieldName, CStr(candidate.Value2)) Then
                Set FirstUsableSameRowValueCell = candidate
                Exit Function
            End If
            End If
        End If
    Next columnOffset
End Function

Private Function IsVisibleRecordCell(ByVal candidate As Range) As Boolean

    Dim inspectRange As Range
    Dim inspectCell As Range

    If candidate Is Nothing Then Exit Function
    If candidate.MergeCells Then
        Set inspectRange = candidate.MergeArea
    Else
        Set inspectRange = candidate
    End If

    For Each inspectCell In inspectRange.Cells
        If inspectCell.EntireRow.Hidden Or inspectCell.EntireColumn.Hidden Then Exit Function
    Next inspectCell

    IsVisibleRecordCell = True
End Function

Private Function IsAcceptedFieldValue( _
    ByVal fieldName As String, _
    ByVal valueText As String) As Boolean

    Select Case fieldName
        Case "VIN"
            IsAcceptedFieldValue = IsLikelyVin(valueText)
        Case Else
            IsAcceptedFieldValue = (Trim$(valueText) <> vbNullString)
    End Select
End Function

Private Function IsLikelyVin(ByVal valueText As String) As Boolean

    Static matcher As Object
    Dim normalizedText As String

    normalizedText = NormalizeVin(valueText)
    If Len(normalizedText) <> 17 Then Exit Function

    If matcher Is Nothing Then
        Set matcher = CreateObject("VBScript.RegExp")
        matcher.Global = False
        matcher.IgnoreCase = True
        matcher.Pattern = "^[A-HJ-NPR-Z0-9]{17}$"
    End If

    IsLikelyVin = matcher.Test(normalizedText)
End Function

Private Function FieldValuesMatch( _
    ByVal fieldName As String, _
    ByVal reportValue As String, _
    ByVal recordValue As String) As Boolean

    Dim normalizedReportValue As String
    Dim normalizedRecordValue As String

    Select Case fieldName
        Case "VIN"
            FieldValuesMatch = (NormalizeVin(reportValue) = NormalizeVin(recordValue))
        Case "VEHICLE_MODEL"
            FieldValuesMatch = (Trim$(reportValue) = Trim$(recordValue))
        Case Else
            normalizedReportValue = NormalizeRoadLoad(fieldName, reportValue)
            normalizedRecordValue = NormalizeRoadLoad(fieldName, recordValue)
            If normalizedReportValue = vbNullString Or _
               normalizedRecordValue = vbNullString Then Exit Function

            FieldValuesMatch = (normalizedReportValue = normalizedRecordValue)
    End Select
End Function

Private Function NormalizeVin(ByVal valueText As String) As String
    valueText = Replace(valueText, " ", vbNullString)
    valueText = Replace(valueText, "-", vbNullString)
    valueText = Replace(valueText, Chr$(160), vbNullString)
    valueText = Replace(valueText, ChrW$(&H3000), vbNullString)
    valueText = Replace(valueText, ChrW$(&HFF0D), vbNullString)
    valueText = Replace(valueText, vbTab, vbNullString)
    valueText = Replace(valueText, vbCr, vbNullString)
    valueText = Replace(valueText, vbLf, vbNullString)
    NormalizeVin = UCase$(valueText)
End Function

Private Function NormalizeRoadLoad( _
    ByVal fieldName As String, _
    ByVal valueText As String) As String

    Dim matcher As Object
    Dim oneMatch As Object
    Dim numericText As String
    Dim decimalSeparator As String
    Dim unitScale As Double
    Dim numericValue As Double

    Set matcher = CreateObject("VBScript.RegExp")
    matcher.Global = False
    matcher.Pattern = "[-+]?(?:\d+(?:[\.,]\d*)?|[\.,]\d+)(?:[Ee][-+]?\d+)?"
    If Not matcher.Test(valueText) Then Exit Function

    Set oneMatch = matcher.Execute(valueText)(0)
    If Not TryGetRoadLoadUnitScale(fieldName, valueText, oneMatch, unitScale) Then Exit Function

    numericText = CStr(oneMatch.Value)
    decimalSeparator = Application.International(xlDecimalSeparator)
    If decimalSeparator = "." Then
        numericText = Replace(numericText, ",", ".")
    Else
        numericText = Replace(numericText, ".", decimalSeparator)
        numericText = Replace(numericText, ",", decimalSeparator)
    End If

    On Error GoTo InvalidValue
    numericValue = CDbl(numericText) * unitScale
    NormalizeRoadLoad = Format$(numericValue, "0.###############")
    Exit Function

InvalidValue:
    NormalizeRoadLoad = vbNullString
End Function

Private Function TryGetRoadLoadUnitScale( _
    ByVal fieldName As String, _
    ByVal valueText As String, _
    ByVal numericMatch As Object, _
    ByRef unitScale As Double) As Boolean

    Dim unitText As String
    Dim numeratorScale As Double
    Dim hasKilometresPerHour As Boolean
    Dim hasMetresPerSecond As Boolean
    Dim hasSquaredSpeed As Boolean

    unitText = Left$(valueText, CLng(numericMatch.FirstIndex)) & _
        Mid$(valueText, CLng(numericMatch.FirstIndex) + CLng(numericMatch.Length) + 1)
    unitText = LCase$(Trim$(unitText))
    unitText = Replace(unitText, " ", vbNullString)
    unitText = Replace(unitText, vbTab, vbNullString)
    unitText = Replace(unitText, Chr$(160), vbNullString)
    unitText = Replace(unitText, ChrW$(&HFF08), "(")
    unitText = Replace(unitText, ChrW$(&HFF09), ")")

    If unitText = vbNullString Then
        unitScale = 1#
        TryGetRoadLoadUnitScale = True
        Exit Function
    End If

    If InStr(1, unitText, "kn", vbTextCompare) > 0 Then
        numeratorScale = 1000#
    ElseIf InStr(1, unitText, "n", vbTextCompare) > 0 Then
        numeratorScale = 1#
    Else
        Exit Function
    End If

    hasKilometresPerHour = _
        (InStr(1, unitText, "km/h", vbTextCompare) > 0)
    hasMetresPerSecond = _
        (InStr(1, unitText, "m/s", vbTextCompare) > 0 Or _
         InStr(1, unitText, "s/m", vbTextCompare) > 0)
    hasSquaredSpeed = _
        (InStr(1, unitText, "^2", vbTextCompare) > 0 Or _
         InStr(1, unitText, ChrW$(&HB2), vbTextCompare) > 0)

    Select Case fieldName
        Case "ROAD_LOAD_A"
            If hasKilometresPerHour Or hasMetresPerSecond Then Exit Function
            unitScale = numeratorScale

        Case "ROAD_LOAD_B"
            If hasSquaredSpeed Then Exit Function
            If hasMetresPerSecond And Not hasKilometresPerHour Then
                unitScale = numeratorScale / 3.6
            ElseIf hasKilometresPerHour Then
                unitScale = numeratorScale
            Else
                Exit Function
            End If

        Case "ROAD_LOAD_C"
            If Not hasSquaredSpeed Then Exit Function
            If hasMetresPerSecond And Not hasKilometresPerHour Then
                unitScale = numeratorScale / 12.96
            ElseIf hasKilometresPerHour Then
                unitScale = numeratorScale
            Else
                Exit Function
            End If

        Case Else
            Exit Function
    End Select

    TryGetRoadLoadUnitScale = True
End Function

Private Function WorksheetExists( _
    ByVal workbook As Workbook, _
    ByVal sheetName As String) As Boolean

    Dim worksheet As Worksheet

    If workbook Is Nothing Then Exit Function
    If Trim$(sheetName) = vbNullString Then Exit Function

    On Error Resume Next
    Set worksheet = workbook.Worksheets(sheetName)
    WorksheetExists = Not worksheet Is Nothing
    On Error GoTo 0
End Function
