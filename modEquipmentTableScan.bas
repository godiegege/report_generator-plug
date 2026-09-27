Attribute VB_Name = "modEquipmentTableScan"
Option Explicit

Public Const RECORD_CALIBRATION_SCAN_DOWN_ROWS As Long = 40
Public Const RECORD_CALIBRATION_SCAN_RIGHT_COLS As Long = 8
Public Const RECORD_CALIBRATION_SCAN_BUDGET_MS As Long = 30000
Public Const PROOF_MIN_YEAR As Long = 2000
Public Const PROOF_MAX_YEAR As Long = 2099

' Stable Long rejection codes avoid cross-module VBA enum loading failures.
Public Const ceRejectNone As Long = 0
Public Const ceRejectInvalidInput As Long = 1
Public Const ceRejectNoDateSemantic As Long = 2
Public Const ceRejectNoEquipmentName As Long = 3
Public Const ceRejectParseFailed As Long = 4
Public Const ceRejectYearOutOfWindow As Long = 5

Private Const PROOF_DATE_PRECISION_MONTH As Long = 2
Private Const PROOF_DATE_PRECISION_DAY As Long = 3
Private Const EXPIRY_CACHE_REASON_INDEX As Long = 0
Private Const EXPIRY_CACHE_DATE_INDEX As Long = 1
Private mScanRoundStartTime As Double
Private mScanRoundStarted As Boolean
Private mForcedScanBudgetExpired As Boolean

' The existing refresh-round initializer starts both clocks once per proofreading round.
' Forced expiry is deliberately preserved across rounds until the fixture ends.
Public Sub InitializeCalibrationScanRound()
    mScanRoundStarted = False
    EnsureScanRoundClock
End Sub

' Both scan passes share one round budget, independently of the query budget.
Public Function IsCalibrationScanBudgetExpired() As Boolean
    If mForcedScanBudgetExpired Then
        IsCalibrationScanBudgetExpired = True
        Exit Function
    End If

    IsCalibrationScanBudgetExpired = _
        (GetCalibrationScanElapsedMs() >= RECORD_CALIBRATION_SCAN_BUDGET_MS)
End Function

' Query time is excluded from the scan clock; neither budget consumes the other.
Public Function GetCalibrationScanElapsedMs() As Long
    Dim elapsedSec As Double
    Dim scanMs As Double

    EnsureScanRoundClock
    elapsedSec = Timer - mScanRoundStartTime
    If elapsedSec < 0 Then elapsedSec = elapsedSec + 86400# ' Across midnight.

    scanMs = elapsedSec * 1000# - CDbl(modQueryAdapter.GetRoundElapsedMs())
    If scanMs < 0 Then scanMs = 0
    GetCalibrationScanElapsedMs = CLng(scanMs)
End Function

Public Sub BeginForcedScanBudgetExpiredFixture()
    mForcedScanBudgetExpired = True
End Sub

Public Sub EndForcedScanBudgetExpiredFixture()
    mForcedScanBudgetExpired = False
End Sub

Public Sub EnsureScanRoundClock()
    If mScanRoundStarted Then Exit Sub
    mScanRoundStartTime = Timer
    mScanRoundStarted = True
End Sub

' Preserve the shared table boundary: only a same-column header with a name column
' starts another table. Invalid or out-of-window equipment dates still extend the boundary.
' Blank rows, ordinary numbers, hidden rows and nameless annotations do not extend it.
' Boundary discovery consumes the same scan budget as traversal.
Public Sub ResolveCalibrationScanWindow( _
    ByVal ws As Worksheet, ByVal headerCell As Range, _
    ByVal sectionEndRow As Long, ByVal sectionLastCol As Long, _
    ByRef scanLastRow As Long, ByRef scanLastCol As Long, _
    ByRef windowTruncated As Boolean, ByRef scanTimedOut As Boolean)

    Dim firstCol As Long, lastCol As Long, lastEquipmentRow As Long
    Dim r As Long, c As Long, cellKey As String
    Dim valueCell As Range, seen As Object

    firstCol = MergedFirstColumn(headerCell)
    lastCol = MergedLastColumn(headerCell)
    scanLastCol = lastCol + RECORD_CALIBRATION_SCAN_RIGHT_COLS
    If scanLastCol > sectionLastCol Then scanLastCol = sectionLastCol
    If scanLastCol > ws.Columns.Count Then scanLastCol = ws.Columns.Count
    lastEquipmentRow = headerCell.Row
    scanLastRow = headerCell.Row
    windowTruncated = False
    Set seen = CreateObject("Scripting.Dictionary")

    For r = headerCell.Row + 1 To sectionEndRow
        For c = firstCol To lastCol
            If IsCalibrationScanBudgetExpired() Then
                scanTimedOut = True
                Exit Sub
            End If
            Set valueCell = ws.Cells(r, c)
            If valueCell.MergeCells Then Set valueCell = valueCell.MergeArea.Cells(1, 1)
            cellKey = valueCell.Address(False, False)
            If Not seen.Exists(cellKey) Then
                seen.Add cellKey, True
                If valueCell.Row > headerCell.Row And _
                   Not AreaHasHiddenRowsOrColumns(valueCell) Then
                    If IsCalibrationExpiryScanCandidate( _
                        ws, headerCell, valueCell) Then
                        lastEquipmentRow = valueCell.Row
                    ElseIf IsRefreshCalibrationHeaderText( _
                        NormalizeRefreshTitleText(SafeReadCellText(valueCell))) Then
                        If CalibrationHeaderHasNameColumn( _
                            ws, valueCell) Then GoTo BoundaryFound
                    End If
                End If
            End If
        Next c
    Next r
BoundaryFound:
    scanLastRow = headerCell.Row + RECORD_CALIBRATION_SCAN_DOWN_ROWS
    windowTruncated = (lastEquipmentRow > scanLastRow)
    If lastEquipmentRow < scanLastRow Then scanLastRow = lastEquipmentRow
End Sub

Private Function CalibrationHeaderLabels() As Variant
    CalibrationHeaderLabels = Array( _
        U("6709,6548,671F"), _
        U("6709,6548,65E5,671F"), _
        U("6821,51C6,6709,6548,671F"), _
        U("5230,671F,65E5,671F"), _
        U("6709,6548,5230,671F"))
End Function

' Preserve the existing refresh/boundary header policy for this relocation ticket.
' Alignment with the validity-check policy belongs to the later consumer migration.
Public Function IsRefreshCalibrationHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    Dim labels As Variant
    Dim i As Long

    If normalizedHeaderText = vbNullString Then Exit Function

    labels = CalibrationHeaderLabels()
    For i = LBound(labels) To UBound(labels)
        If InStr(1, normalizedHeaderText, CStr(labels(i)), vbTextCompare) > 0 Then
            IsRefreshCalibrationHeaderText = True
            Exit Function
        End If
    Next i

    If (InStr(1, normalizedHeaderText, U("6821,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, U("68C0,5B9A"), vbTextCompare) > 0) And _
       (InStr(1, normalizedHeaderText, U("6709,6548"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, U("5230,671F"), vbTextCompare) > 0) Then
        IsRefreshCalibrationHeaderText = True
    End If
End Function

' Refresh normalization intentionally retains its existing newline and colon semantics.
Public Function NormalizeRefreshTitleText(ByVal sourceText As String) As String
    Dim result As String
    result = Trim$(sourceText)
    result = Replace(result, " ", vbNullString)
    result = Replace(result, vbTab, vbNullString)
    result = Replace(result, Chr$(160), vbNullString)
    result = Replace(result, ChrW$(&H3000), vbNullString)
    result = Replace(result, ChrW$(&HFF1A), ":")
    result = Replace(result, ChrW$(&HFF0C), ",")
    NormalizeRefreshTitleText = result
End Function

' Preserve the refresh/boundary policy: inspect the complete merged area.
Public Function AreaHasHiddenRowsOrColumns(ByVal target As Range) As Boolean
    Dim cell As Range

    If target Is Nothing Then
        AreaHasHiddenRowsOrColumns = True
        Exit Function
    End If

    If target.MergeCells Then
        For Each cell In target.MergeArea.Cells
            If cell.EntireRow.Hidden Or cell.EntireColumn.Hidden Then
                AreaHasHiddenRowsOrColumns = True
                Exit Function
            End If
        Next cell
    Else
        If target.EntireRow.Hidden Or target.EntireColumn.Hidden Then
            AreaHasHiddenRowsOrColumns = True
        End If
    End If
End Function

Public Function MergedFirstColumn(ByVal target As Range) As Long
    If target.MergeCells Then
        MergedFirstColumn = target.MergeArea.Column
    Else
        MergedFirstColumn = target.Column
    End If
End Function

Public Function MergedLastColumn(ByVal target As Range) As Long
    If target.MergeCells Then
        MergedLastColumn = target.MergeArea.Column + target.MergeArea.Columns.Count - 1
    Else
        MergedLastColumn = target.Column
    End If
End Function

Public Function SafeReadCellText(ByVal cell As Range) As String
    If cell Is Nothing Then Exit Function
    If IsError(cell.Value2) Then Exit Function
    SafeReadCellText = Trim$(CStr(cell.Value2))
End Function

Public Function IsCalibrationExpiryScanCandidate( _
    ByVal ws As Worksheet, ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range) As Boolean

    Dim expiryDate As Date
    Dim reason As Long

    If TryGetCalibrationExpiryDateForValidation( _
        ws, expiryHeaderCell, candidateCell, expiryDate, reason) Then
        IsCalibrationExpiryScanCandidate = True
    Else
        IsCalibrationExpiryScanCandidate = _
            (reason = ceRejectParseFailed Or reason = ceRejectYearOutOfWindow)
    End If
End Function

Public Function TryGetCalibrationExpiryDateForValidation( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByRef expiryDate As Date, _
    Optional ByRef rejectReason As Long) As Boolean

    Dim noCache As Object

    TryGetCalibrationExpiryDateForValidation = _
        TryGetCalibrationExpiryDateForValidationCached( _
            ws, expiryHeaderCell, candidateCell, expiryDate, rejectReason, noCache)
End Function

' Classification order: date semantics, equipment name, then invalid date/year rejection.
' The name requirement follows CONTEXT.md: record equipment calibration validity check.
' Only the date classification is cached; equipment names depend on the current header.
Public Function TryGetCalibrationExpiryDateForValidationCached( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByRef expiryDate As Date, _
    ByRef rejectReason As Long, _
    ByVal parsedExpiryCache As Object) As Boolean

    Dim valueCell As Range

    rejectReason = ceRejectNone

    If ws Is Nothing Then
        rejectReason = ceRejectInvalidInput
        Exit Function
    End If
    If expiryHeaderCell Is Nothing Then
        rejectReason = ceRejectInvalidInput
        Exit Function
    End If
    If candidateCell Is Nothing Then
        rejectReason = ceRejectInvalidInput
        Exit Function
    End If

    Set valueCell = candidateCell
    If valueCell.MergeCells Then Set valueCell = valueCell.MergeArea.Cells(1, 1)
    If IsError(valueCell.Value2) Then
        rejectReason = ceRejectInvalidInput
        Exit Function
    End If

    rejectReason = ClassifyCalibrationExpiryCellCached( _
        valueCell, expiryDate, parsedExpiryCache)

    If rejectReason = ceRejectNoDateSemantic Then Exit Function

    If Not CalibrationExpiryRowHasEquipmentName( _
        ws, expiryHeaderCell, valueCell) Then
        rejectReason = ceRejectNoEquipmentName
        Exit Function
    End If

    If rejectReason <> ceRejectNone Then Exit Function

    TryGetCalibrationExpiryDateForValidationCached = True
End Function

' Stable names keep cross-module assertions independent of VBA enum types.
Public Function CalibrationExpiryRejectReasonNameForTest( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range) As String

    Dim expiryDate As Date
    Dim reasonCode As Long

    TryGetCalibrationExpiryDateForValidation _
        ws, expiryHeaderCell, candidateCell, expiryDate, reasonCode
    CalibrationExpiryRejectReasonNameForTest = _
        CalibrationExpiryRejectReasonName(reasonCode)
End Function

Private Function CalibrationExpiryRejectReasonName( _
    ByVal reasonCode As Long) As String

    Select Case reasonCode
        Case ceRejectNone
            CalibrationExpiryRejectReasonName = "NONE"
        Case ceRejectInvalidInput
            CalibrationExpiryRejectReasonName = "INVALID_INPUT"
        Case ceRejectNoDateSemantic
            CalibrationExpiryRejectReasonName = "NO_DATE_SEMANTIC"
        Case ceRejectNoEquipmentName
            CalibrationExpiryRejectReasonName = "NO_EQUIPMENT_NAME"
        Case ceRejectParseFailed
            CalibrationExpiryRejectReasonName = "PARSE_FAILED"
        Case ceRejectYearOutOfWindow
            CalibrationExpiryRejectReasonName = "YEAR_OUT_OF_WINDOW"
        Case Else
            CalibrationExpiryRejectReasonName = "UNKNOWN_" & CStr(CLng(reasonCode))
    End Select
End Function

' Cache by merged anchor within a section; callers own the cache lifetime.
Private Function ClassifyCalibrationExpiryCellCached( _
    ByVal valueCell As Range, _
    ByRef expiryDate As Date, _
    ByVal parsedExpiryCache As Object) As Long

    Dim cacheKey As String
    Dim cachedValue As Variant
    Dim parsedDate As Date
    Dim reasonCode As Long
    Dim dateSerial As Double

    If parsedExpiryCache Is Nothing Then
        ClassifyCalibrationExpiryCellCached = _
            ClassifyCalibrationExpiryCell(valueCell, expiryDate)
        Exit Function
    End If

    cacheKey = valueCell.Address(False, False)
    If parsedExpiryCache.Exists(cacheKey) Then
        cachedValue = parsedExpiryCache(cacheKey)
        reasonCode = CLng(cachedValue(EXPIRY_CACHE_REASON_INDEX))
        If reasonCode = ceRejectNone Or reasonCode = ceRejectYearOutOfWindow Then _
            expiryDate = CDate(cachedValue(EXPIRY_CACHE_DATE_INDEX))
        ClassifyCalibrationExpiryCellCached = reasonCode
        Exit Function
    End If

    reasonCode = ClassifyCalibrationExpiryCell(valueCell, parsedDate)
    If reasonCode = ceRejectNone Or reasonCode = ceRejectYearOutOfWindow Then
        expiryDate = parsedDate
        dateSerial = CDbl(parsedDate)
    End If
    parsedExpiryCache.Add cacheKey, Array(CLng(reasonCode), dateSerial)
    ClassifyCalibrationExpiryCellCached = reasonCode
End Function

' Real dates, numeric date formats and explicit text dates share the same year window.
' Ordinary numeric values have no date semantics and remain silent.
Private Function ClassifyCalibrationExpiryCell( _
    ByVal valueCell As Range, _
    ByRef expiryDate As Date) As Long

    Dim rawDate As Date
    Dim valueText As String
    Dim textPrecision As Long
    Dim textReason As Long

    ClassifyCalibrationExpiryCell = ceRejectNoDateSemantic
    If valueCell Is Nothing Then Exit Function
    If IsError(valueCell.Value2) Or IsEmpty(valueCell.Value2) Then Exit Function

    If CalibrationExpiryCellHoldsDateValue(valueCell) Then
        If Not TryParseCalibrationExpiryRawValue(valueCell.Value, rawDate) Then
            ClassifyCalibrationExpiryCell = ceRejectParseFailed
            Exit Function
        End If

        expiryDate = rawDate
        If Not IsYearInProofWindow(rawDate) Then
            ClassifyCalibrationExpiryCell = ceRejectYearOutOfWindow
            Exit Function
        End If

        ClassifyCalibrationExpiryCell = ceRejectNone
        Exit Function
    End If

    If IsNumeric(valueCell.Value2) Then Exit Function

    valueText = Trim$(CStr(valueCell.Value2))
    If valueText = vbNullString Then Exit Function

    textReason = ClassifyCalibrationExpiryText(valueText, rawDate, textPrecision)
    If textReason = ceRejectNone Or textReason = ceRejectYearOutOfWindow Then _
        expiryDate = ApplyCalibrationExpiryPrecision(rawDate, textPrecision)

    ClassifyCalibrationExpiryCell = textReason
End Function

Private Function CalibrationExpiryCellHoldsDateValue( _
    ByVal valueCell As Range) As Boolean

    Dim formatText As String

    If VarType(valueCell.Value) = vbDate Then
        CalibrationExpiryCellHoldsDateValue = True
        Exit Function
    End If

    If Not IsNumeric(valueCell.Value2) Then Exit Function

    formatText = LCase$(CStr(valueCell.NumberFormat))
    CalibrationExpiryCellHoldsDateValue = _
        (InStr(1, formatText, "yy", vbTextCompare) > 0 Or _
         InStr(1, formatText, U("5E74"), vbTextCompare) > 0) And _
        (InStr(1, formatText, "d", vbTextCompare) > 0 Or _
         InStr(1, formatText, U("65E5"), vbTextCompare) > 0)
End Function

' Month precision means the last day of that month for equipment expiry.
Private Function ApplyCalibrationExpiryPrecision( _
    ByVal parsedDate As Date, _
    ByVal datePrecision As Long) As Date

    If datePrecision = PROOF_DATE_PRECISION_MONTH Then
        ApplyCalibrationExpiryPrecision = _
            DateSerial(Year(parsedDate), Month(parsedDate) + 1, 0)
    Else
        ApplyCalibrationExpiryPrecision = parsedDate
    End If
End Function

Private Function IsYearInProofWindow(ByVal candidate As Date) As Boolean

    IsYearInProofWindow = Year(candidate) >= PROOF_MIN_YEAR And _
                          Year(candidate) <= PROOF_MAX_YEAR
End Function

' Resolve merged anchors and search leftward on the expiry header row.
Private Function FindEquipmentNameHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal searchFromColumn As Long) As Long

    Dim c As Long
    Dim headerCell As Range

    For c = searchFromColumn To 1 Step -1
        Set headerCell = ws.Cells(headerRow, c)
        If headerCell.MergeCells Then Set headerCell = headerCell.MergeArea.Cells(1, 1)
        If IsEquipmentNameHeaderText(modEmissionReportCore.NormalizeRecordTitleText( _
            modEmissionReportCore.ReadCellDisplayText(headerCell))) Then
            FindEquipmentNameHeaderColumn = c
            Exit Function
        End If
    Next c
End Function

Public Function CalibrationHeaderHasNameColumn( _
    ByVal ws As Worksheet, ByVal expiryHeaderCell As Range) As Boolean

    Dim headerCell As Range

    If ws Is Nothing Then Exit Function
    If expiryHeaderCell Is Nothing Then Exit Function

    Set headerCell = expiryHeaderCell
    If headerCell.MergeCells Then Set headerCell = headerCell.MergeArea.Cells(1, 1)

    CalibrationHeaderHasNameColumn = _
        (FindEquipmentNameHeaderColumn( _
            ws, headerCell.Row, headerCell.Column - 1) > 0)
End Function

' Any populated name column to the left qualifies, even if the nearest one is empty.
Private Function CalibrationExpiryRowHasEquipmentName( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range) As Boolean

    Dim headerCell As Range
    Dim nameCell As Range
    Dim nameColumn As Long
    Dim equipmentName As String

    If ws Is Nothing Then Exit Function
    If expiryHeaderCell Is Nothing Then Exit Function
    If candidateCell Is Nothing Then Exit Function
    If candidateCell.Row <= expiryHeaderCell.Row Then Exit Function

    Set headerCell = expiryHeaderCell
    If headerCell.MergeCells Then Set headerCell = headerCell.MergeArea.Cells(1, 1)

    nameColumn = FindEquipmentNameHeaderColumn( _
        ws, headerCell.Row, headerCell.Column - 1)
    Do While nameColumn > 0
        Set nameCell = ws.Cells(candidateCell.Row, nameColumn)
        If nameCell.MergeCells Then Set nameCell = nameCell.MergeArea.Cells(1, 1)
        equipmentName = Trim$(modEmissionReportCore.ReadCellDisplayText(nameCell))
        If equipmentName <> vbNullString Then
            CalibrationExpiryRowHasEquipmentName = True
            Exit Function
        End If
        nameColumn = FindEquipmentNameHeaderColumn(ws, headerCell.Row, nameColumn - 1)
    Loop
End Function

Private Function IsEquipmentNameHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    IsEquipmentNameHeaderText = _
        (normalizedHeaderText = modEmissionReportCore.NormalizeRecordTitleText(U("540D,79F0"))) Or _
        (InStr(1, normalizedHeaderText, _
            modEmissionReportCore.NormalizeRecordTitleText(U("8BBE,5907,540D,79F0")), _
            vbTextCompare) > 0) Or _
        (InStr(1, normalizedHeaderText, _
            modEmissionReportCore.NormalizeRecordTitleText(U("4EEA,5668,540D,79F0")), _
            vbTextCompare) > 0)
End Function

' The ledger reopen path and scan classification share the same expiry parser.
' Apply the year window to Date, numeric serial and text inputs alike.
Public Function TryParseCalibrationExpiryValue( _
    ByVal sourceValue As Variant, _
    ByRef expiryDate As Date) As Boolean

    Dim rawDate As Date

    If Not TryParseCalibrationExpiryRawValue(sourceValue, rawDate) Then Exit Function
    If Not IsYearInProofWindow(rawDate) Then Exit Function

    expiryDate = rawDate
    TryParseCalibrationExpiryValue = True
End Function

' Parse without the year gate so callers can distinguish invalid dates from invalid years.
Private Function TryParseCalibrationExpiryRawValue( _
    ByVal sourceValue As Variant, _
    ByRef parsedDate As Date) As Boolean

    Dim sourceText As String
    Dim textDate As Date
    Dim textPrecision As Long
    Dim textReason As Long

    On Error GoTo InvalidDate

    If IsError(sourceValue) Or IsEmpty(sourceValue) Then Exit Function

    If VarType(sourceValue) <> vbString Then
        If IsDate(sourceValue) Then
            parsedDate = CDate(sourceValue)
            TryParseCalibrationExpiryRawValue = True
            Exit Function
        End If

        If IsNumeric(sourceValue) Then
            If CDbl(sourceValue) > 1 And CDbl(sourceValue) < 100000 Then
                parsedDate = CDate(CDbl(sourceValue))
                TryParseCalibrationExpiryRawValue = True
                Exit Function
            End If
        End If
    End If

    sourceText = Trim$(CStr(sourceValue))
    If sourceText = vbNullString Then Exit Function

    textReason = ClassifyCalibrationExpiryText(sourceText, textDate, textPrecision)
    If textReason <> ceRejectNone And textReason <> ceRejectYearOutOfWindow Then _
        Exit Function

    parsedDate = ApplyCalibrationExpiryPrecision(textDate, textPrecision)
    TryParseCalibrationExpiryRawValue = True
    Exit Function

InvalidDate:
    TryParseCalibrationExpiryRawValue = False
End Function

' Text expiry uses the last complete date token; report dates keep their first-token policy.
' Pure numeric strings have no date semantics. Month precision is expanded by the caller.
' Shape matches distinguish malformed dates from text with no date semantics.
Private Function ClassifyCalibrationExpiryText( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    ByRef datePrecision As Long) As Long

    Dim datesFound As Collection
    Dim candidateDate As Date
    Dim shapeMatched As Boolean

    datePrecision = 0
    ClassifyCalibrationExpiryText = ceRejectNoDateSemantic
    If Trim$(sourceText) = vbNullString Then Exit Function
    If IsNumeric(sourceText) Then Exit Function

    Set datesFound = modEmissionReportCore.ExtractDatesFromText(sourceText, shapeMatched)
    If datesFound.Count > 0 Then
        candidateDate = CDate(datesFound(datesFound.Count))
        datePrecision = PROOF_DATE_PRECISION_DAY
    ElseIf modEmissionReportCore.TryParseYearMonth( _
        sourceText, candidateDate, shapeMatched, scanPastInvalidMonth:=True) Then
        datePrecision = PROOF_DATE_PRECISION_MONTH
    ElseIf TryParseNumericYearMonth(sourceText, candidateDate, shapeMatched) Then
        datePrecision = PROOF_DATE_PRECISION_MONTH
    ElseIf TryParseUnambiguousTextDate(sourceText, candidateDate, shapeMatched) Then
        datePrecision = PROOF_DATE_PRECISION_DAY
    ElseIf shapeMatched Then
        ClassifyCalibrationExpiryText = ceRejectParseFailed
        Exit Function
    Else
        Exit Function
    End If

    parsedDate = candidateDate
    If Not IsYearInProofWindow(candidateDate) Then
        ClassifyCalibrationExpiryText = ceRejectYearOutOfWindow
        Exit Function
    End If

    ClassifyCalibrationExpiryText = ceRejectNone
End Function

' Accept day/month/four-digit-year only when month and day positions are unambiguous.
' Avoid locale-dependent CDate/IsDate parsing for text.
Private Function TryParseUnambiguousTextDate( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    Optional ByRef shapeMatched As Boolean) As Boolean

    Static regexObject As Object
    Dim matches As Object
    Dim firstValue As Long
    Dim secondValue As Long
    Dim yearValue As Long
    Dim monthValue As Long
    Dim dayValue As Long
    Dim candidateDate As Date

    If regexObject Is Nothing Then
        Set regexObject = CreateObject("VBScript.RegExp")
        regexObject.Global = False
        regexObject.IgnoreCase = True
        regexObject.Pattern = _
            "^[ ]*([0-9]{1,2})[ ]*[-/.][ ]*([0-9]{1,2})[ ]*[-/.][ ]*([0-9]{4})[ ]*$"
    End If

    Set matches = regexObject.Execute(sourceText)
    If matches.Count = 0 Then Exit Function

    firstValue = CLng(matches(0).SubMatches(0))
    secondValue = CLng(matches(0).SubMatches(1))
    yearValue = CLng(matches(0).SubMatches(2))

    If firstValue > 12 And secondValue <= 12 Then
        dayValue = firstValue
        monthValue = secondValue
    ElseIf secondValue > 12 And firstValue <= 12 Then
        monthValue = firstValue
        dayValue = secondValue
    Else
        Exit Function
    End If

    shapeMatched = True

    On Error GoTo InvalidDate
    candidateDate = DateSerial(yearValue, monthValue, dayValue)
    If Year(candidateDate) <> yearValue Or Month(candidateDate) <> monthValue Or _
       Day(candidateDate) <> dayValue Then Exit Function

    parsedDate = candidateDate
    TryParseUnambiguousTextDate = True
    Exit Function

InvalidDate:
    TryParseUnambiguousTextDate = False
End Function

' Whole-string YYYY-MM or YYYY/MM only; identifier fragments and decimals are excluded.
Private Function TryParseNumericYearMonth( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    Optional ByRef shapeMatched As Boolean) As Boolean

    Static regexNumeric As Object
    Dim matches As Object
    Dim yearValue As Long
    Dim monthValue As Long

    If regexNumeric Is Nothing Then
        Set regexNumeric = CreateObject("VBScript.RegExp")
        regexNumeric.Global = False
        regexNumeric.IgnoreCase = True
        regexNumeric.Pattern = "^[ ]*([0-9]{4})[-/]([0-9]{1,2})[ ]*$"
    End If

    Set matches = regexNumeric.Execute(sourceText)
    If matches.Count = 0 Then Exit Function

    shapeMatched = True
    yearValue = CLng(matches(0).SubMatches(0))
    monthValue = CLng(matches(0).SubMatches(1))
    If monthValue < 1 Or monthValue > 12 Then Exit Function

    parsedDate = DateSerial(yearValue, monthValue, 1)
    TryParseNumericYearMonth = True
End Function

Private Function U(ByVal hexUnits As String) As String
    U = modEmissionReportCore.DecodeUnicodeText(hexUnits)
End Function
