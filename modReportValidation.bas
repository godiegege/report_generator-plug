Attribute VB_Name = "modReportValidation"
Option Explicit
Option Private Module

Private Const SEVERITY_BLOCKING As Long = 2
Private Const SEVERITY_WARNING As Long = 1
Private Const VIN_VALUE_SEARCH_COLUMNS As Long = 16

Public Function ValidateReportPackage( _
    ByVal workbook As Workbook, _
    Optional ByVal scope As String = "ALL", _
    Optional ByVal selectedReportSheetName As String = vbNullString, _
    Optional ByVal selectedReportNumber As String = vbNullString) As Object

    Dim result As Object
    Dim recordSheet As Worksheet
    Dim activeReports As Collection
    Dim reportEntry As Variant
    Dim entrySheetName As String
    Dim entryConfiguredName As String
    Dim entryReportNumber As String
    Dim sectionMatchState As Object
    Dim dummyStart As Long
    Dim dummyEnd As Long
    Dim isSingleScope As Boolean

    If workbook Is Nothing Then
        Err.Raise vbObjectError + 3401, "ValidateReportPackage", _
            modEmissionReportCore.DecodeUnicodeText( _
                "62A5,544A,6821,5BF9,9700,8981,5DE5,4F5C,7C3F,3002")
    End If

    Set result = CreateValidationResult(scope)
    Set recordSheet = FindRecordWorksheet(workbook)
    Set sectionMatchState = CreateObject("Scripting.Dictionary")
    sectionMatchState.CompareMode = vbTextCompare
    Set activeReports = modEmissionReportCore.CollectConfiguredActiveReports(workbook)
    isSingleScope = (StrComp(Trim$(scope), "SINGLE", vbTextCompare) = 0)

    For Each reportEntry In activeReports
        entrySheetName = CStr(reportEntry("SheetName"))
        entryConfiguredName = CStr(reportEntry("ConfiguredName"))
        entryReportNumber = CStr(reportEntry("ReportNumber"))

        If isSingleScope Then
            If StrComp(entrySheetName, selectedReportSheetName, vbTextCompare) = 0 Then
                AppendIssues result, ValidateRecordReportConsistency( _
                    workbook, entrySheetName, entryReportNumber, recordSheet, _
                    entryConfiguredName, sectionMatchState)
                Exit For
            ElseIf Not recordSheet Is Nothing Then
                If modEmissionReportCore.IsReportNumberEligibleForPdf(entryReportNumber) Then
                    Call modEmissionReportCore.TryGetRecordSectionBoundsForReport( _
                        recordSheet, entryConfiguredName, entrySheetName, _
                        dummyStart, dummyEnd, sectionMatchState)
                End If
            End If
        Else
            AppendIssues result, ValidateRecordReportConsistency( _
                workbook, entrySheetName, entryReportNumber, recordSheet, _
                entryConfiguredName, sectionMatchState)
        End If
    Next reportEntry

    Set ValidateReportPackage = result
End Function

Public Function ValidateRecordReportConsistency( _
    ByVal workbook As Workbook, _
    ByVal reportSheetName As String, _
    ByVal reportNumber As String, _
    Optional ByVal recordSheet As Worksheet, _
    Optional ByVal configuredReportName As String = vbNullString, _
    Optional ByVal sectionMatchState As Object = Nothing, _
    Optional ByVal skipSlotLayoutCheck As Boolean = False) As Collection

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
    If reportSheet.Visible <> xlSheetVisible Then
        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    lookupName = Trim$(configuredReportName)
    If lookupName = vbNullString Then lookupName = reportSheetName

    If recordSheet Is Nothing Then Set effectiveRecordSheet = FindRecordWorksheet(workbook) Else Set effectiveRecordSheet = recordSheet

    ' CONTEXT.md: multi-vehicle slot reports maintain record forms manually and
    ' must skip VIN consistency validation instead of comparing slot 1# against the record form.
    If Not skipSlotLayoutCheck Then
        Dim slotStateBySheet As Long
        Dim slotStateByLookup As Long
        Dim partialActual As String
        Dim partialSummary As String
        Dim lookupPartialActual As String
        Dim lookupPartialSummary As String

        slotStateBySheet = modEmissionReportCore.InspectMultiVehicleSlotLayoutState( _
            reportSheet, reportSheetName, partialActual, partialSummary)
        If StrComp(reportSheetName, lookupName, vbBinaryCompare) = 0 Then
            slotStateByLookup = slotStateBySheet
            lookupPartialActual = partialActual
            lookupPartialSummary = partialSummary
        Else
            slotStateByLookup = modEmissionReportCore.InspectMultiVehicleSlotLayoutState( _
                reportSheet, lookupName, lookupPartialActual, lookupPartialSummary)
        End If

        If slotStateBySheet = 2 Or slotStateByLookup = 2 Then
            If Not effectiveRecordSheet Is Nothing And Not sectionMatchState Is Nothing Then
                Call modEmissionReportCore.TryGetRecordSectionBoundsForReport( _
                    effectiveRecordSheet, lookupName, reportSheetName, _
                    recordSectionStartRow, recordSectionEndRow, sectionMatchState)
            End If
            Set ValidateRecordReportConsistency = issues
            Exit Function
        ElseIf slotStateBySheet = 1 Or slotStateByLookup = 1 Then
            If Not effectiveRecordSheet Is Nothing And Not sectionMatchState Is Nothing Then
                Call modEmissionReportCore.TryGetRecordSectionBoundsForReport( _
                    effectiveRecordSheet, lookupName, reportSheetName, _
                    recordSectionStartRow, recordSectionEndRow, sectionMatchState)
            End If
            If partialActual = vbNullString Then
                partialActual = lookupPartialActual
                partialSummary = lookupPartialSummary
            End If
            issues.Add CreateIssue("MULTI_VEHICLE_SLOT_LAYOUT_PARTIAL", SEVERITY_BLOCKING, _
                reportNumber, reportSheetName, partialActual, _
                modEmissionReportCore.DecodeUnicodeText( _
                    "591A,8F66,62A5,544A,5168,90E8,8F66,8F86,5B57,6BB5,5747,987B,5177,5907,6837,8F66,5E8F,53F7,6807,7B7E,3002"), _
                partialSummary)
            Set ValidateRecordReportConsistency = issues
            Exit Function
        End If
    End If

    If effectiveRecordSheet Is Nothing Then
        issues.Add CreateIssue("RECORD_SHEET_NOT_FOUND", SEVERITY_BLOCKING, _
            reportNumber, reportSheetName, vbNullString, vbNullString, _
            modEmissionReportCore.DecodeUnicodeText( _
                "672A,627E,5230,8BB0,5F55,5355,5DE5,4F5C,8868,3002"))
        Set ValidateRecordReportConsistency = issues
        Exit Function
    End If

    If Not modEmissionReportCore.TryGetRecordSectionBoundsForReport( _
        effectiveRecordSheet, lookupName, reportSheetName, _
        recordSectionStartRow, recordSectionEndRow, sectionMatchState) Then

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
        ElseIf Not FieldValuesMatch(reportValue, recordValue) Then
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

    If worksheet.Visible <> xlSheetVisible Then Exit Function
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
    Dim labelMap As Object
    Dim labelBuckets() As Collection
    Dim labelIdx As Long
    Dim labelCount As Long
    Dim searchRange As Range
    Dim sectionRows As Range
    Dim rawValues As Variant
    Dim baseRow As Long
    Dim baseCol As Long
    Dim rowCount As Long
    Dim colCount As Long
    Dim r As Long
    Dim c As Long
    Dim cellVal As Variant
    Dim hitCoord As Variant
    Dim foundCell As Range
    Dim candidate As Range

    Set searchRange = worksheet.UsedRange
    If searchRange Is Nothing Then Exit Function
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
    If IsEmpty(labels) Then Exit Function
    labelCount = UBound(labels) - LBound(labels) + 1
    If labelCount <= 0 Then Exit Function

    Set labelMap = CreateObject("Scripting.Dictionary")
    labelMap.CompareMode = vbTextCompare
    ReDim labelBuckets(0 To labelCount - 1)
    For labelIdx = 0 To labelCount - 1
        Set labelBuckets(labelIdx) = New Collection
        If Not labelMap.Exists(CStr(labels(LBound(labels) + labelIdx))) Then
            labelMap.Add CStr(labels(LBound(labels) + labelIdx)), labelIdx
        End If
    Next labelIdx

    baseRow = searchRange.Row
    baseCol = searchRange.Column
    rawValues = searchRange.Value2

    If Not IsArray(rawValues) Then
        If VarType(rawValues) = vbString Then
            If labelMap.Exists(CStr(rawValues)) Then
                labelBuckets(CLng(labelMap(CStr(rawValues)))).Add Array(baseRow, baseCol)
            End If
        End If
    Else
        rowCount = UBound(rawValues, 1)
        colCount = UBound(rawValues, 2)
        For r = 1 To rowCount
            For c = 1 To colCount
                cellVal = rawValues(r, c)
                If VarType(cellVal) = vbString Then
                    If labelMap.Exists(CStr(cellVal)) Then
                        labelBuckets(CLng(labelMap(CStr(cellVal)))).Add _
                            Array(baseRow + r - 1, baseCol + c - 1)
                    End If
                End If
            Next c
        Next r
    End If

    For labelIdx = 0 To labelCount - 1
        For Each hitCoord In labelBuckets(labelIdx)
            Set foundCell = worksheet.Cells(CLng(hitCoord(0)), CLng(hitCoord(1)))
            If IsVisibleRecordCell(foundCell) Then
                Set candidate = FirstUsableSameRowValueCell( _
                    foundCell, rawValues, baseRow, baseCol, rowCount, colCount)
                If Not candidate Is Nothing Then
                    If Not IsError(candidate.Value2) Then
                        FindFieldValue = Trim$(CStr(candidate.Value2))
                        locationText = worksheet.Name & "!" & candidate.Address(False, False)
                        Exit Function
                    End If
                End If
            End If
        Next hitCoord
    Next labelIdx
End Function

Private Function FieldLabels(ByVal fieldName As String) As Variant
    Select Case fieldName
        Case "VIN"
            FieldLabels = Array( _
                "VIN", "VIN:", "VIN" & DecodeU("FF1A"), _
                DecodeU("8F66,8F86,8BC6,522B,4EE3,53F7"), _
                DecodeU("8F66,8F86,8BC6,522B,4EE3,53F7") & ":", _
                DecodeU("8F66,8F86,8BC6,522B,4EE3,53F7") & DecodeU("FF1A"), _
                DecodeU("6837,8F66") & "VIN" & DecodeU("53F7"), _
                DecodeU("6837,8F66") & " VIN " & DecodeU("53F7"), _
                DecodeU("8F66,67B6,53F7"))
    End Select
End Function

Private Function FirstUsableSameRowValueCell( _
    ByVal labelCell As Range, _
    Optional ByVal rawValues As Variant, _
    Optional ByVal baseRow As Long = 0, _
    Optional ByVal baseCol As Long = 0, _
    Optional ByVal rowCount As Long = 0, _
    Optional ByVal colCount As Long = 0) As Range

    Dim candidate As Range
    Dim firstValueColumn As Long
    Dim columnOffset As Long
    Dim targetRow As Long
    Dim targetCol As Long
    Dim relRow As Long
    Dim relCol As Long
    Dim cellVal As Variant
    Dim hasArray As Boolean

    targetRow = labelCell.Row
    If labelCell.MergeCells Then
        firstValueColumn = labelCell.MergeArea.Column + _
            labelCell.MergeArea.Columns.Count
    Else
        firstValueColumn = labelCell.Column + 1
    End If

    hasArray = IsArray(rawValues) And rowCount > 0 And colCount > 0
    relRow = targetRow - baseRow + 1

    For columnOffset = 0 To VIN_VALUE_SEARCH_COLUMNS - 1
        targetCol = firstValueColumn + columnOffset
        relCol = targetCol - baseCol + 1

        If hasArray And relRow >= 1 And relRow <= rowCount And _
           relCol >= 1 And relCol <= colCount Then
            cellVal = rawValues(relRow, relCol)
            If Not IsEmpty(cellVal) And Not IsError(cellVal) Then
                If IsLikelyVin(CStr(cellVal)) Then
                    Set candidate = labelCell.Worksheet.Cells(targetRow, targetCol)
                    If IsVisibleRecordCell(candidate) Then
                        Set FirstUsableSameRowValueCell = candidate
                        Exit Function
                    End If
                End If
            End If
        Else
            Set candidate = labelCell.Worksheet.Cells(targetRow, targetCol)
            cellVal = candidate.Value2
            If Not IsEmpty(cellVal) And Not IsError(cellVal) Then
                If IsLikelyVin(CStr(cellVal)) Then
                    If IsVisibleRecordCell(candidate) Then
                        Set FirstUsableSameRowValueCell = candidate
                        Exit Function
                    End If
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
    ByVal reportValue As String, _
    ByVal recordValue As String) As Boolean

    FieldValuesMatch = (NormalizeVin(reportValue) = NormalizeVin(recordValue))
End Function

Private Function NormalizeVin(ByVal valueText As String) As String
    valueText = Replace(valueText, " ", vbNullString)
    valueText = Replace(valueText, "-", vbNullString)
    valueText = Replace(valueText, Chr$(160), vbNullString)
    valueText = Replace(valueText, ChrW$(&H00A0), vbNullString)
    valueText = Replace(valueText, ChrW$(&H3000), vbNullString)
    valueText = Replace(valueText, ChrW$(&HFF0D), vbNullString)
    valueText = Replace(valueText, vbTab, vbNullString)
    valueText = Replace(valueText, vbCr, vbNullString)
    valueText = Replace(valueText, vbLf, vbNullString)
    NormalizeVin = UCase$(valueText)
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

' 本地化无关的 Unicode 文本解码。实现统一放在 modEmissionReportCore，
' 四个模块共用同一份缓存，解码口径要改也只落一处。
Private Function DecodeU(ByVal hexUnits As String) As String
    DecodeU = modEmissionReportCore.DecodeUnicodeText(hexUnits)
End Function
