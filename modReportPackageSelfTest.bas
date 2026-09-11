Attribute VB_Name = "modReportPackageSelfTest"
Option Explicit

' Controlled VBA self-tests for the approved public seams. Import this module
' into a disposable XLSM workbook and run RunReportPackageSeamSelfTests.

Public Function RunReportPackageSeamSelfTests() As String

    Dim fixtureWorkbook As Workbook
    Dim collisionWorkbook As Workbook
    Dim validationWorkbook As Workbook
    Dim labelLookupWorkbook As Workbook
    Dim productionLayoutWorkbook As Workbook
    Dim multiVinWorkbook As Workbook
    Dim calibrationDateWorkbook As Workbook
    Dim calibrationExpiryWorkbook As Workbook
    Dim namedRecordWorkbook As Workbook
    Dim hiddenRecordWorkbook As Workbook
    Dim energyParameterWorkbook As Workbook
    Dim packageResult As Object
    Dim unsupportedResult As Object
    Dim collisionResult As Object
    Dim originalScreenUpdating As Boolean
    Dim originalStatusBar As Variant
    Dim failureNumber As Long
    Dim failureText As String
    Dim collisionErrorNumber As Long
    Dim validationIssues As Collection
    Dim validationResult As Object
    Dim otherReportSheet As Worksheet
    Dim e7ReportSheet As Worksheet
    Dim parameterSheet As Worksheet
    Dim settingsSheet As Worksheet
    Dim configuredReportName As String
    Dim resolvedReportNumber As String
    Dim reportTestEnd As Date
    Dim calibrationExpiryDate As Date
    Dim pressureErrorNumber As Long
    Dim formulaLinkSource As String

    On Error GoTo TestFailed

    Set fixtureWorkbook = Workbooks.Add(xlWBATWorksheet)
    fixtureWorkbook.Worksheets(1).Name = "Fixture"

    AssertTrue Not modEmissionReportCore.IsZeroPdfOutputUnexpected( _
        fixtureWorkbook, 0), _
        "Zero PDFs must be valid when no formal reports are configured."
    AssertEqual "PASS", modEmissionReportCore.RunReportProofreadingCacheSelfTests(), _
        "Proofreading cache scope and invalidation checks must pass."
    formulaLinkSource = modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
        "='C:\fixtures\[report-template-parameters--200042.xlsm]Parameters'!$A$1")
    AssertEqual "C:\fixtures\report-template-parameters--200042.xlsm", _
        formulaLinkSource, _
        modEmissionReportCore.DecodeUnicodeText( _
            "5F53,524D,94FE,63A5,626B,63CF,5FC5,987B,80FD,591F,73B0,5B9A,4E49,4E49,4E3A,0020,004C,0069,006E,006B,0053,006F,0075,0072,0063,0065,0073,0020,7684,62A5,544A,6A21,677F,3002")
    AssertEqual "1", CStr( _
        modEmissionReportCore.CountFormulaWorkbookSourcesForTest( _
            "='C:\fixtures\[report-template-parameters--200042.xlsm]Parameters'!$A$1")), _
        modEmissionReportCore.DecodeUnicodeText( _
            "672A,88AB,004C,0069,006E,006B,0053,006F,0075,0072,0063,0065,0073,8FD4,56DE,7684,002E,0078,006C,0073,006D,94FE,63A5,5FC5,987B,51FA,4E00,884C,3002")

    Set unsupportedResult = modReportPackage.ExecuteReportPackage( _
        fixtureWorkbook, "UNSUPPORTED")
    AssertEqual "BLOCKED", CStr(unsupportedResult("Status")), _
        "An unsupported report package scope must be blocked."

    Set packageResult = modReportPackage.StartReportPackage( _
        fixtureWorkbook, "BATCH")
    modReportPackage.MarkReportPackageBlocked packageResult, _
        "REPORT_NUMBER_MISSING", "Fixture report has no report number."

    AssertEqual "BLOCKED", CStr(packageResult("Status")), _
        "A blocked report package must expose BLOCKED status."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(packageResult("BatchId")), "BLOCKED"), _
        "A blocked report package must append a log row."
    modReportPackage.RemoveReportPackageLogForArchive fixtureWorkbook
    AssertTrue Not modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(packageResult("BatchId")), "BLOCKED"), _
        "An archive copy must not retain the internal report package log."

    Set collisionWorkbook = Workbooks.Add(xlWBATWorksheet)
    collisionWorkbook.Worksheets(1).Name = ChrW$(&H62A5) & ChrW$(&H544A) & _
        ChrW$(&H5305) & ChrW$(&H6267) & ChrW$(&H884C) & _
        ChrW$(&H65E5) & ChrW$(&H5FD7)
    On Error Resume Next
    Set collisionResult = modReportPackage.StartReportPackage( _
        collisionWorkbook, "BATCH")
    collisionErrorNumber = Err.Number
    Err.Clear
    On Error GoTo TestFailed
    AssertTrue collisionErrorNumber <> 0, _
        "A user sheet using the log name must not be overwritten."
    collisionWorkbook.Close SaveChanges:=False
    Set collisionWorkbook = Nothing

    originalScreenUpdating = Application.ScreenUpdating
    originalStatusBar = Application.StatusBar
    modOfficeSafety.VerifyExcelStateRoundTrip
    AssertEqual CStr(originalScreenUpdating), CStr(Application.ScreenUpdating), _
        "Excel ScreenUpdating must be restored after the Office safety round trip."
    AssertEqual CStr(originalStatusBar), CStr(Application.StatusBar), _
        "Excel StatusBar must be restored after the Office safety round trip."

    Set energyParameterWorkbook = CreateEnergyParameterFixture
    AssertEqual "67/13000/251", _
        modEnergyParameterExport.ReadRatedMotorCombination( _
            energyParameterWorkbook.Worksheets(1)), _
        modEmissionReportCore.DecodeUnicodeText( _
            "5355,9A71,52A8,7535,673A,7684,989D,5B9A,529F,7387,3001,8F6C,901F,548C,8F6C,77E9,5FC5,987B,7EC4,6210,4E00,4E2A,5B8C,6574,53C2,6570,7EC4,3002")
    AssertEqual "160/18000/251", _
        modEnergyParameterExport.ReadPeakMotorCombination( _
            energyParameterWorkbook.Worksheets(1)), _
        modEmissionReportCore.DecodeUnicodeText( _
            "6700,5927,529F,7387,3001,6700,5927,8F6C,901F,548C,6700,5927,626D,77E9,5FC5,987B,4ECE,5404,81EA,7684,53C2,6570,884C,7EC4,5408,3002")
    AssertEqual _
        modEmissionReportCore.DecodeUnicodeText( _
            "7A7A,8F7D,003A,0030,002E,0032,0038,002C,6EE1,8F7D,003A,0030,002E,0032,0038"), _
        modEnergyParameterExport.NormalizeTirePressureForExport( _
            modEmissionReportCore.DecodeUnicodeText( _
                "7A7A,8F7D,003A,0030,002E,0032,0038,002C,6EE1,8F7D,003A,0030,002E,0032,0038")), _
        modEmissionReportCore.DecodeUnicodeText( _
            "5E26,7A7A,8F7D,548C,6EE1,8F7D,6807,7B7E,7684,8F6E,80CE,6C14,538B,5FC5,987B,9010,9879,8F6C,6362,5E76,4FDD,7559,6807,7B7E,3002")
    AssertEqual _
        modEmissionReportCore.DecodeUnicodeText( _
            "7A7A,8F7D,003A,0030,002E,0032,0038,002C,6EE1,8F7D,003A,0030,002E,0032,0038"), _
        modEnergyParameterExport.NormalizeTirePressureForExport( _
            modEmissionReportCore.DecodeUnicodeText( _
                "7A7A,8F7D,FF1A,0032,0038,0030,006B,0050,0061,FF0C,6EE1,8F7D,FF1A,0032,0038,0030,006B,0050,0061")), _
        modEmissionReportCore.DecodeUnicodeText( _
            "5E26,7A7A,8F7D,548C,6EE1,8F7D,6807,7B7E,7684,8F6E,80CE,6C14,538B,5FC5,987B,9010,9879,8F6C,6362,5E76,4FDD,7559,6807,7B7E,3002")
    AssertEqual "0.28", _
        modEnergyParameterExport.NormalizeTirePressureForExport( _
            modEmissionReportCore.DecodeUnicodeText( _
                "0032,0038,0030,0020,006B,0050,0061")), _
        modEmissionReportCore.DecodeUnicodeText( _
            "538B,529B,5355,4F4D,6362,7B97,5FC5,987B,4FDD,6301,539F,6709,884C,4E3A,3002")
    On Error Resume Next
    Call modEnergyParameterExport.NormalizeTirePressureForExport( _
        modEmissionReportCore.DecodeUnicodeText( _
            "7A7A,8F7D,003A,0030,002E,0032,0038,002C,6EE1,8F7D,003A"))
    pressureErrorNumber = Err.Number
    Err.Clear
    On Error GoTo TestFailed
    AssertEqual CStr(vbObjectError + 2111), CStr(pressureErrorNumber), _
        modEmissionReportCore.DecodeUnicodeText( _
            "4E0D,5B8C,6574,7684,5E26,6807,7B7E,8F6E,80CE,6C14,538B,5FC5,987B,7EE7,7EED,62A5,9519,3002")
    AssertEqual _
        "f0=90.75 (N),f1=0.9956 (N/(km/h)),f2=0.0266 (N/(km/h)^2)", _
        modEnergyParameterExport.ReadRoadLoadText( _
            energyParameterWorkbook.Worksheets(1)), _
        modEmissionReportCore.DecodeUnicodeText( _
            "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570,5FC5,987B,8BFB,53D6,9053,8DEF,963B,529B,4E2D,7684,56FD,516D,0020,0041,002F,0042,002F,0043,0020,503C,3002")
    energyParameterWorkbook.Close SaveChanges:=False
    Set energyParameterWorkbook = Nothing

    AssertTrue modEmissionReportCore.IsReportDateNotFuture(Date - 1), _
        "A report date before today must be allowed."
    AssertTrue modEmissionReportCore.IsReportDateNotFuture(Date), _
        "A report date on today must be allowed."
    AssertTrue Not modEmissionReportCore.IsReportDateNotFuture(Date + 1), _
        "A production, sample-submission, or test date after today must be blocked."

    AssertTrue Not modEmissionReportCore.IsReportNumberEligibleForPdf("D2"), _
        "A two-character internal report identifier must be excluded from PDF generation."
    AssertTrue Not modEmissionReportCore.IsReportNumberEligibleForPdf("  D33  "), _
        "A three-character internal report identifier must be excluded after trimming."
    AssertTrue Not modEmissionReportCore.IsReportNumberEligibleForPdf("74"), _
        "A two-digit report identifier must be excluded from PDF generation."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration("D2"), _
        "A two-character report identifier must be classified as intentionally excluded."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration("D33"), _
        "A three-character report identifier must be classified as intentionally excluded."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration(vbNullString), _
        "A missing report identifier must be classified as intentionally excluded."
    AssertTrue modEmissionReportCore.IsReportNumberEligibleForPdf("QC26D01FEHFP1"), _
        "A formal report identifier must remain eligible for PDF generation."

    Set namedRecordWorkbook = Workbooks.Add(xlWBATWorksheet)
    namedRecordWorkbook.Worksheets(1).Name = RecordSheetAlias(1)
    AssertTrue modEmissionReportCore.IsRecognizedRecordFormWorksheet( _
        namedRecordWorkbook.Worksheets(1)), _
        "The combined ambient-emissions and energy record-form title must be recognized."
    namedRecordWorkbook.Worksheets(1).Name = RecordSheetAlias(2)
    AssertTrue modEmissionReportCore.IsRecognizedRecordFormWorksheet( _
        namedRecordWorkbook.Worksheets(1)), _
        "The ambient-emissions record-form title must be recognized."
    namedRecordWorkbook.Worksheets(1).Name = RecordSheetAlias(3)
    AssertTrue modEmissionReportCore.IsRecognizedRecordFormWorksheet( _
        namedRecordWorkbook.Worksheets(1)), _
        "The ambient energy record-form title must be recognized."
    namedRecordWorkbook.Worksheets(1).Name = "RecordForm"
    namedRecordWorkbook.Worksheets(1).Range("B1").Value2 = RecordSheetAlias(1)
    AssertTrue modEmissionReportCore.IsRecognizedRecordFormWorksheet( _
        namedRecordWorkbook.Worksheets(1)), _
        "A record-form title calculated into B1 must be recognized."
    namedRecordWorkbook.Close SaveChanges:=False
    Set namedRecordWorkbook = Nothing

    Set hiddenRecordWorkbook = CreateHiddenRecordCellFixture
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        hiddenRecordWorkbook, "Report", "R-006")
    AssertEqual "0", CStr(validationIssues.Count), _
        "Hidden record-form cells must not affect consistency validation."
    hiddenRecordWorkbook.Close SaveChanges:=False
    Set hiddenRecordWorkbook = Nothing

    Set validationWorkbook = CreateConsistencyFixture
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "Report", "R-001")
    AssertEqual "0", CStr(validationIssues.Count), _
        "Normalized VIN values must match. " & _
        DescribeIssues(validationIssues)

    Set labelLookupWorkbook = CreateMisleadingVinLabelFixture
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        labelLookupWorkbook, "Report", "R-002")
    AssertEqual "0", CStr(validationIssues.Count), _
        "A blank VIN label cell must not fall through to the next-row test-mass label. " & _
        DescribeIssues(validationIssues)
    labelLookupWorkbook.Close SaveChanges:=False
    Set labelLookupWorkbook = Nothing

    Set productionLayoutWorkbook = CreateProductionVinLayoutFixture
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        productionLayoutWorkbook, "Report", "R-003")
    AssertEqual "0", CStr(validationIssues.Count), _
        "VIN extraction must support an unmerged report label and a merged record-form VIN: label. " & _
        DescribeIssues(validationIssues)
    productionLayoutWorkbook.Close SaveChanges:=False
    Set productionLayoutWorkbook = Nothing

    Set multiVinWorkbook = CreateMultiVinRecordSectionFixture
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        multiVinWorkbook, "EVAP", "R-004", Nothing, "EVAP")
    AssertEqual "0", CStr(validationIssues.Count), _
        "Each report must use the VIN inside its own record-form section. " & _
        DescribeIssues(validationIssues)

    multiVinWorkbook.Worksheets(RecordSheetName()).Range("B11").Value2 = _
        "LS5A2DME5TA200024"
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        multiVinWorkbook, "EVAP", "R-004", Nothing, "EVAP")
    AssertEqual "1", CStr(validationIssues.Count), _
        "A mismatch in the matched record-form section must remain blocking."
    AssertEqual "RECORD_REPORT_FIELD_MISMATCH", _
        CStr(validationIssues(1)("Code")), _
        "The matched record-form VIN mismatch must retain its problem code."
    multiVinWorkbook.Close SaveChanges:=False
    Set multiVinWorkbook = Nothing

    validationWorkbook.Worksheets(RecordSheetName()).Range("B2").Value2 = "Different model"
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "Report", "R-001")
    AssertEqual "0", CStr(validationIssues.Count), _
        "A vehicle model mismatch must not be part of consistency validation."

    validationWorkbook.Worksheets("Report").Range("B3").Value2 = "1 kN"
    validationWorkbook.Worksheets(RecordSheetName()).Range("B3").Value2 = "1 N"
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "Report", "R-001")
    AssertEqual "0", CStr(validationIssues.Count), _
        "Road-load differences must not be part of consistency validation."

    validationWorkbook.Worksheets(RecordSheetName()).Range("B1").Value2 = "LS5A2DME5TA200025"
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "Report", "R-001")
    AssertEqual "1", CStr(validationIssues.Count), _
        "A VIN mismatch must remain blocking."
    AssertEqual "RECORD_REPORT_FIELD_MISMATCH", _
        CStr(validationIssues(1)("Code")), _
        "A VIN mismatch must have a stable problem code."

    validationWorkbook.Worksheets(RecordSheetName()).Range("B1").Value2 = "LS5A2DME5TA200024"

    Set otherReportSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    otherReportSheet.Name = "OtherReport"
    otherReportSheet.Range("A1:B5").Value2 = _
        validationWorkbook.Worksheets("Report").Range("A1:B5").Value2
    otherReportSheet.Range("B2").Value2 = "Unrelated mismatch"
    Set validationResult = modReportValidation.ValidateReportPackage( _
        validationWorkbook, "SINGLE", "Report", "R-001")
    AssertEqual "0", CStr(validationResult("BlockingCount")), _
        "Single-report validation must ignore unselected report worksheets."

    otherReportSheet.Range("B1").Value2 = "DIFFERENT-VIN"
    otherReportSheet.Visible = xlSheetHidden
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "OtherReport", "R-002")
    AssertEqual "0", CStr(validationIssues.Count), _
        "A hidden report and its associated record-form section must be ignored."
    Set validationResult = modReportValidation.ValidateReportPackage( _
        validationWorkbook, "SINGLE", "OtherReport", "R-002")
    AssertEqual "0", CStr(validationResult("BlockingCount")), _
        "Single-report validation must ignore a hidden selected report."

    otherReportSheet.Visible = xlSheetVisible
    otherReportSheet.Name = "D2Report"
    otherReportSheet.Range("B1").Value2 = "DIFFERENT-VIN"
    otherReportSheet.Range("C1").Value2 = "D2"
    Set settingsSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    settingsSheet.Name = ChrW$(&H81EA) & ChrW$(&H52A8) & ChrW$(&H5316) & _
        ChrW$(&H8BBE) & ChrW$(&H7F6E)
    settingsSheet.Range("A13").Value2 = "D2Report"
    settingsSheet.Range("D13").Value2 = "D2Report!C1"
    Set validationResult = modReportValidation.ValidateReportPackage( _
        validationWorkbook, "BATCH")
    AssertEqual "0", CStr(validationResult("BlockingCount")), _
        "A visible configured sheet with a two-character identifier must not be proofread."
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "D2Report", "D2")
    AssertEqual "0", CStr(validationIssues.Count), _
        "A direct consistency request for a short report identifier must be ignored."

    otherReportSheet.Range("C1").Value2 = "QC26D01FEHFP1"
    AssertTrue modEmissionReportCore.IsZeroPdfOutputUnexpected( _
        validationWorkbook, 0), _
        "Zero PDFs must remain an error when a formal report is configured."

    Set e7ReportSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    e7ReportSheet.Name = "E7"
    e7ReportSheet.Range("A1").Value2 = ChrW$(&H62A5) & ChrW$(&H544A) & _
        ChrW$(&H7F16) & ChrW$(&H53F7)
    e7ReportSheet.Range("C1").Value2 = "QC25E71JEA951"
    Set parameterSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    parameterSheet.Name = ChrW$(&H53C2) & ChrW$(&H6570)
    parameterSheet.Range("V12").Value2 = "QC25E71JEA951"
    parameterSheet.PageSetup.PrintArea = "$V$12"
    AssertTrue modEmissionReportCore.EnsureE7ReportConfigurationForTest( _
        validationWorkbook), _
        "An existing settings sheet must receive the missing E7 configuration without rebuilding it."
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7", configuredReportName, resolvedReportNumber), _
        "An E7 report configured with its controlled report-number reference must be scanned."
    AssertEqual "E7", configuredReportName, _
        "E7 must retain its configured report project name."
    AssertEqual "QC25E71JEA951", resolvedReportNumber, _
        "E7 must resolve its formal report number without requiring hyphens."

    validationWorkbook.Close SaveChanges:=False
    Set validationWorkbook = Nothing

    Set calibrationDateWorkbook = CreateCalibrationDateFixture
    AssertTrue modEmissionReportCore.TryGetReportTestEndForCalibration( _
        calibrationDateWorkbook.Worksheets("Report"), _
        ChrW$(&H8010) & ChrW$(&H4E45), reportTestEnd), _
        "The report test date must be available for calibration validation."
    AssertEqual "2024-01-03", Format$(reportTestEnd, "yyyy-mm-dd"), _
        "Calibration validation must use the report test end date."
    calibrationDateWorkbook.Close SaveChanges:=False
    Set calibrationDateWorkbook = Nothing

    Set calibrationDateWorkbook = Workbooks.Add(xlWBATWorksheet)
    AssertTrue Not modEmissionReportCore.TryGetReportTestEndForCalibration( _
        calibrationDateWorkbook.Worksheets(1), "Report", reportTestEnd), _
        "A missing report test date must not be replaced by another date source."
    calibrationDateWorkbook.Close SaveChanges:=False
    Set calibrationDateWorkbook = Nothing

    Set calibrationExpiryWorkbook = CreateCalibrationExpiryFixture
    AssertTrue modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R2"), _
        calibrationExpiryDate), _
        "A date-formatted expiry cell with a preceding equipment name must be accepted."
    AssertEqual "2027-12-31", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The accepted calibration expiry date must retain its value."
    AssertTrue Not modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R3"), _
        calibrationExpiryDate), _
        "A numeric weighing-column label without a device name must not be parsed as an expiry date."
    AssertTrue modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R4"), _
        calibrationExpiryDate), _
        "A textual expiry date with a preceding equipment name must be accepted."
    calibrationExpiryWorkbook.Close SaveChanges:=False
    Set calibrationExpiryWorkbook = Nothing

    RunDeviceCalibrationRefreshSelfTests

    fixtureWorkbook.Close SaveChanges:=False
    RunReportPackageSeamSelfTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not fixtureWorkbook Is Nothing Then fixtureWorkbook.Close SaveChanges:=False
    If Not collisionWorkbook Is Nothing Then collisionWorkbook.Close SaveChanges:=False
    If Not validationWorkbook Is Nothing Then validationWorkbook.Close SaveChanges:=False
    If Not labelLookupWorkbook Is Nothing Then labelLookupWorkbook.Close SaveChanges:=False
    If Not productionLayoutWorkbook Is Nothing Then productionLayoutWorkbook.Close SaveChanges:=False
    If Not multiVinWorkbook Is Nothing Then multiVinWorkbook.Close SaveChanges:=False
    If Not calibrationDateWorkbook Is Nothing Then calibrationDateWorkbook.Close SaveChanges:=False
    If Not calibrationExpiryWorkbook Is Nothing Then calibrationExpiryWorkbook.Close SaveChanges:=False
    If Not energyParameterWorkbook Is Nothing Then energyParameterWorkbook.Close SaveChanges:=False
    RunReportPackageSeamSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureText
    On Error GoTo 0
End Function

Private Function CreateEnergyParameterFixture() As Workbook

    Dim workbook As Workbook
    Dim parameterSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set parameterSheet = workbook.Worksheets(1)
    parameterSheet.Name = ChrW$(&H53C2) & ChrW$(&H6570)
    parameterSheet.Range("B121").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,68B0,578B,53F7")
    parameterSheet.Range("H121").Value2 = "ATDM08"
    parameterSheet.Range("B122").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029")
    parameterSheet.Range("H122").Value2 = 251
    parameterSheet.Range("B123").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,989D,5B9A,529F,7387,002F,8F6C,901F,0028,004B,0077,002F,0028,0072,002F,006D,0069,006E,0029,0029")
    parameterSheet.Range("H123").Value2 = "67/13000"
    parameterSheet.Range("O122").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,6700,5927,529F,7387,0028,006B,0057,0029")
    parameterSheet.Range("V122").Value2 = 160
    parameterSheet.Range("O123").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,6700,5927,8F6C,901F,0028,0072,002F,006D,0069,006E,0029")
    parameterSheet.Range("V123").Value2 = 18000
    parameterSheet.Range("H134").Value2 = "1 mm"
    parameterSheet.Range("O134").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "51B7,542F,52A8,51CF,6392,7B56,7565,7C7B,578B")
    parameterSheet.Range("V134").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "63A8,8FDF,70B9,706B")
    parameterSheet.Range("A137").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "9053,8DEF,963B,529B")
    parameterSheet.Range("B137").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "56FD,516D")
    parameterSheet.Range("H137").Value2 = _
        "1.A" & ChrW$(&HFF1A) & "90.75"
    parameterSheet.Range("O137").Value2 = _
        "1.B" & ChrW$(&HFF1A) & "0.9956"
    parameterSheet.Range("V137").Value2 = _
        "1.C" & ChrW$(&HFF1A) & "0.0266"
    Set CreateEnergyParameterFixture = workbook
End Function

Private Function CreateMisleadingVinLabelFixture() As Workbook

    Dim workbook As Workbook
    Dim reportSheet As Worksheet
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set reportSheet = workbook.Worksheets(1)
    reportSheet.Name = "Report"
    Set recordSheet = workbook.Worksheets.Add(After:=reportSheet)
    recordSheet.Name = RecordSheetName()

    reportSheet.Range("A1").Value2 = "VIN"
    reportSheet.Range("B1").Value2 = "LS5A2DME5TA200024"
    reportSheet.Range("A4").Value2 = "VIN"
    reportSheet.Range("A5").Value2 = ChrW$(&H6D4B) & ChrW$(&H8BD5) & _
        ChrW$(&H8D28) & ChrW$(&H91CF) & " (kg)"
    reportSheet.Range("B5").Value2 = 1530

    recordSheet.Range("A1").Value2 = "VIN"
    recordSheet.Range("B1").Value2 = "LS5A2DME5TA200024"
    recordSheet.Range("D1").Value2 = RecordSectionTitle("Report")

    Set CreateMisleadingVinLabelFixture = workbook
End Function

Private Function CreateProductionVinLayoutFixture() As Workbook

    Dim workbook As Workbook
    Dim reportSheet As Worksheet
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set reportSheet = workbook.Worksheets(1)
    reportSheet.Name = "Report"
    Set recordSheet = workbook.Worksheets.Add(After:=reportSheet)
    recordSheet.Name = RecordSheetName()

    reportSheet.Range("B2").Value2 = "VIN"
    reportSheet.Range("G2").Value2 = "LS5A2DME5TA200024"

    recordSheet.Range("H4:I4").Merge
    recordSheet.Range("H4").Value2 = "VIN:"
    recordSheet.Range("J4:P4").Merge
    recordSheet.Range("J4").Value2 = "LS5A2DME5TA200024"
    recordSheet.Range("B1").Value2 = RecordSectionTitle("Report")

    Set CreateProductionVinLayoutFixture = workbook
End Function

Private Function CreateCalibrationDateFixture() As Workbook

    Dim workbook As Workbook
    Dim reportSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set reportSheet = workbook.Worksheets(1)
    reportSheet.Name = "Report"
    reportSheet.PageSetup.PrintArea = "$A$1:$AD$123"
    reportSheet.Range("AD122").Value = DateSerial(2024, 1, 1)
    reportSheet.Range("AD123").Value = DateSerial(2024, 1, 3)

    Set CreateCalibrationDateFixture = workbook
End Function

Private Function CreateCalibrationExpiryFixture() As Workbook

    Dim workbook As Workbook
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set recordSheet = workbook.Worksheets(1)
    recordSheet.Name = RecordSheetName()

    recordSheet.Range("D1").Value2 = ChrW$(&H540D) & ChrW$(&H79F0)
    recordSheet.Range("R1").Value2 = ChrW$(&H6821) & ChrW$(&H51C6) & _
        ChrW$(&H6709) & ChrW$(&H6548) & ChrW$(&H65E5) & ChrW$(&H671F)
    recordSheet.Range("D2").Value2 = ChrW$(&H7535) & ChrW$(&H5B50) & _
        ChrW$(&H5929) & ChrW$(&H5E73)
    recordSheet.Range("R2").Value = DateSerial(2027, 12, 31)
    recordSheet.Range("R2").NumberFormat = "yyyy/mm/dd"
    recordSheet.Range("R3").Value2 = 3
    recordSheet.Range("D4").Value2 = ChrW$(&H79F0) & ChrW$(&H91CD) & _
        ChrW$(&H8BBE) & ChrW$(&H5907)
    recordSheet.Range("R4").Value2 = "2028/01/31"

    Set CreateCalibrationExpiryFixture = workbook
End Function

' 03 号票据：单设备校对更新闭环。
' 在隔离工作簿与受控计量响应下验证查询、回填、重判、更新记录与阻断保持。
' 受控响应不等于真实计量验证。
Private Sub RunDeviceCalibrationRefreshSelfTests()

    Dim recordWorkbook As Workbook
    Dim resultWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim queryStub As Object
    Dim reportTestEnd As Date
    Dim reparsedDate As Date
    Dim outputRow As Long
    Dim issueCount As Long
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo RefreshTestFailed

    reportTestEnd = DateSerial(2026, 6, 1)
    Set recordWorkbook = CreateDeviceCalibrationRefreshFixture
    Set recordSheet = recordWorkbook.Worksheets(1)
    Set resultWorkbook = Workbooks.Add(xlWBATWorksheet)
    Set resultSheet = resultWorkbook.Worksheets(1)

    ' 编号读取是本次新增能力：名称列之外还要能按编号定位。
    AssertEqual "JL-001", modEmissionReportCore.GetCalibrationExpiryRowEquipmentNumber( _
        recordSheet, recordSheet.Range("R1"), recordSheet.Range("R2")), _
        "The equipment number column must be resolved for an expiry candidate row."
    AssertEqual "JL-002", modEmissionReportCore.GetCalibrationExpiryRowEquipmentNumber( _
        recordSheet, recordSheet.Range("R1"), recordSheet.Range("R3")), _
        "Each candidate row must resolve its own equipment number."

    ' 场景一：未注入查询组件时不发起查询，沿用原有过期阻断。
    modDeviceCalibrationRefresh.ClearDeviceValidityQueryProvider
    AssertTrue modDeviceCalibrationRefresh.QueryDeviceValidity("JL-001") Is Nothing, _
        "Without a configured provider no device query may be issued."

    ResetDeviceCalibrationRefreshFixture recordSheet
    modDeviceCalibrationRefresh.BeginDeviceValidityRound
    outputRow = 5
    issueCount = modEmissionReportCore.RunRecordCalibrationValidityCheckForTest( _
        recordSheet, 1, 10, "Report", "R-1", reportTestEnd, resultSheet, outputRow)
    AssertEqual "4", CStr(issueCount), _
        "Without a provider every expired calibration cell must stay blocking."
    AssertEqual "2025-01-31", Format$(recordSheet.Range("R2").Value, "yyyy-mm-dd"), _
        "Without a provider an expired calibration cell must keep its original date."
    AssertTrue recordWorkbook.Saved, _
        "A proofreading round without a provider must not modify the record workbook."

    ' 场景二：唯一匹配且日期不同，覆盖后该项通过；同轮同编号只查询一次；
    ' 公式单元格不被覆盖，其过期阻断保留。
    Set queryStub = New clsDeviceValidityQueryStub
    queryStub.SetResponse "JL-001", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2027, 6, 30)
    queryStub.SetResponse "JL-005", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2027, 6, 30)
    queryStub.SetResponse "JL-007", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2027, 6, 30)
    modDeviceCalibrationRefresh.SetDeviceValidityQueryProvider queryStub

    ResetDeviceCalibrationRefreshFixture recordSheet
    modDeviceCalibrationRefresh.BeginDeviceValidityRound
    queryStub.ResetCallCount
    outputRow = 5
    issueCount = modEmissionReportCore.RunRecordCalibrationValidityCheckForTest( _
        recordSheet, 1, 10, "Report", "R-1", reportTestEnd, resultSheet, outputRow)

    AssertEqual "2027-06-30", Format$(recordSheet.Range("R2").Value, "yyyy-mm-dd"), _
        "A differing remote validity date must overwrite the expired cell."
    AssertEqual "2027-06-30", Format$(recordSheet.Range("R4").Value, "yyyy-mm-dd"), _
        "Every expired cell of the same device must use the same query result."
    AssertEqual "yyyy/mm/dd", CStr(recordSheet.Range("R2").NumberFormat), _
        "Writing back a calibration date must preserve the original cell format."
    AssertEqual "3", CStr(queryStub.CallCount), _
        "A device number must be queried once per round regardless of its cell count."
    AssertTrue recordSheet.Range("R6").HasFormula, _
        "A formula calibration cell must not be replaced by a written date."

    ' 文本型有效期单元格：保持文本，且写入的日期必须仍可被后续轮次解析，
    ' 否则该设备会在下一轮悄悄脱离有效期校验。
    AssertEqual "2027-06-30", CStr(recordSheet.Range("R7").Value2), _
        "A text expiry cell must be refreshed with a year-first date string."
    AssertTrue modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        recordSheet, recordSheet.Range("R1"), recordSheet.Range("R7"), _
        reparsedDate), _
        "A refreshed text expiry cell must still be recognised as a date."
    AssertEqual "2027-06-30", Format$(reparsedDate, "yyyy-mm-dd"), _
        "A refreshed text expiry cell must re-parse to the written date."
    AssertEqual "2", CStr(issueCount), _
        "A formula cell that cannot be written must stay blocking with its reason."
    AssertTrue Not recordWorkbook.Saved, _
        "A calibration write-back must not save the workbook on the proofreading path."

    ' 场景三：远端日期与原日期相同时不写回，过期仍阻断。
    ResetDeviceCalibrationRefreshFixture recordSheet
    recordWorkbook.Saved = True
    Set queryStub = New clsDeviceValidityQueryStub
    queryStub.SetResponse "JL-001", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2025, 1, 31)
    queryStub.SetResponse "JL-005", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2025, 2, 28)
    queryStub.SetResponse "JL-007", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2025, 1, 31)
    modDeviceCalibrationRefresh.SetDeviceValidityQueryProvider queryStub
    modDeviceCalibrationRefresh.BeginDeviceValidityRound
    outputRow = 5
    issueCount = modEmissionReportCore.RunRecordCalibrationValidityCheckForTest( _
        recordSheet, 1, 10, "Report", "R-1", reportTestEnd, resultSheet, outputRow)

    AssertEqual "2025-01-31", Format$(recordSheet.Range("R2").Value, "yyyy-mm-dd"), _
        "An identical remote date must not be written back."
    AssertTrue recordWorkbook.Saved, _
        "An identical remote date must leave the record workbook untouched."
    AssertTrue issueCount >= 3, _
        "Cells left expired after an identical remote date must stay blocking."

    ' 场景四：远端日期更早但仍过期时按差异覆盖，并继续阻断。
    ResetDeviceCalibrationRefreshFixture recordSheet
    Set queryStub = New clsDeviceValidityQueryStub
    queryStub.SetResponse "JL-001", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_UNIQUE_WITH_DATE, _
        DateSerial(2025, 6, 30)
    modDeviceCalibrationRefresh.SetDeviceValidityQueryProvider queryStub
    modDeviceCalibrationRefresh.BeginDeviceValidityRound
    outputRow = 5
    issueCount = modEmissionReportCore.RunRecordCalibrationValidityCheckForTest( _
        recordSheet, 1, 10, "Report", "R-1", reportTestEnd, resultSheet, outputRow)

    AssertEqual "2025-06-30", Format$(recordSheet.Range("R2").Value, "yyyy-mm-dd"), _
        "A remote date that is different but still expired must still be written."
    AssertTrue issueCount >= 2, _
        "A still expired device must keep blocking after a successful query."

    ' 场景五：匹配不唯一时不猜测、不覆盖，保留原值与阻断。
    ResetDeviceCalibrationRefreshFixture recordSheet
    recordWorkbook.Saved = True
    Set queryStub = New clsDeviceValidityQueryStub
    queryStub.SetResponse "JL-001", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_MULTIPLE_MATCH, Empty
    queryStub.SetResponse "JL-005", _
        modDeviceCalibrationRefresh.DEVICE_VALIDITY_QUERY_FAILED, Empty
    modDeviceCalibrationRefresh.SetDeviceValidityQueryProvider queryStub
    modDeviceCalibrationRefresh.BeginDeviceValidityRound
    outputRow = 5
    issueCount = modEmissionReportCore.RunRecordCalibrationValidityCheckForTest( _
        recordSheet, 1, 10, "Report", "R-1", reportTestEnd, resultSheet, outputRow)

    AssertEqual "2025-01-31", Format$(recordSheet.Range("R2").Value, "yyyy-mm-dd"), _
        "An ambiguous device match must not overwrite the local expiry date."
    AssertTrue recordWorkbook.Saved, _
        "A failed or ambiguous query must leave the record workbook untouched."
    AssertTrue issueCount >= 3, _
        "A failed or ambiguous query must keep the original blocking result."

    modDeviceCalibrationRefresh.ClearDeviceValidityQueryProvider
    modDeviceCalibrationRefresh.EndDeviceValidityRound
    resultWorkbook.Close SaveChanges:=False
    recordWorkbook.Close SaveChanges:=False
    Exit Sub

RefreshTestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    modDeviceCalibrationRefresh.ClearDeviceValidityQueryProvider
    modDeviceCalibrationRefresh.EndDeviceValidityRound
    On Error Resume Next
    If Not resultWorkbook Is Nothing Then resultWorkbook.Close SaveChanges:=False
    If Not recordWorkbook Is Nothing Then recordWorkbook.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise failureNumber, "RunDeviceCalibrationRefreshSelfTests", failureText
End Sub

' 记录单夹具：名称列之外增加编号列，并提供同编号多处、有效设备与公式有效期。
Private Function CreateDeviceCalibrationRefreshFixture() As Workbook

    Dim workbook As Workbook
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set recordSheet = workbook.Worksheets(1)
    recordSheet.Name = RecordSheetName()

    recordSheet.Range("C1").Value2 = ChrW$(&H7F16) & ChrW$(&H53F7)
    recordSheet.Range("D1").Value2 = ChrW$(&H540D) & ChrW$(&H79F0)
    recordSheet.Range("R1").Value2 = ChrW$(&H6821) & ChrW$(&H51C6) & _
        ChrW$(&H6709) & ChrW$(&H6548) & ChrW$(&H65E5) & ChrW$(&H671F)

    recordSheet.Range("C2").Value2 = "JL-001"
    recordSheet.Range("D2").Value2 = ChrW$(&H8BBE) & ChrW$(&H5907) & "A"
    recordSheet.Range("C3").Value2 = "JL-002"
    recordSheet.Range("D3").Value2 = ChrW$(&H8BBE) & ChrW$(&H5907) & "B"
    recordSheet.Range("C4").Value2 = "JL-001"
    recordSheet.Range("D4").Value2 = ChrW$(&H8BBE) & ChrW$(&H5907) & "A"
    recordSheet.Range("C6").Value2 = "JL-005"
    recordSheet.Range("D6").Value2 = ChrW$(&H8BBE) & ChrW$(&H5907) & "E"
    recordSheet.Range("C7").Value2 = "JL-007"
    recordSheet.Range("D7").Value2 = ChrW$(&H8BBE) & ChrW$(&H5907) & "F"

    ResetDeviceCalibrationRefreshFixture recordSheet
    workbook.Saved = True

    Set CreateDeviceCalibrationRefreshFixture = workbook
End Function

' 每个场景前恢复有效期原值，使各场景互不影响。
Private Sub ResetDeviceCalibrationRefreshFixture(ByVal recordSheet As Worksheet)

    recordSheet.Range("R2").Value = DateSerial(2025, 1, 31)
    recordSheet.Range("R2").NumberFormat = "yyyy/mm/dd"
    recordSheet.Range("R3").Value = DateSerial(2027, 12, 31)
    recordSheet.Range("R3").NumberFormat = "yyyy/mm/dd"
    recordSheet.Range("R4").Value = DateSerial(2025, 1, 31)
    recordSheet.Range("R4").NumberFormat = "yyyy/mm/dd"
    recordSheet.Range("R6").Formula = "=DATE(2025,2,28)"
    recordSheet.Range("R6").NumberFormat = "yyyy/mm/dd"
    ' 文本型有效期：回填后必须仍能在后续轮次被识别为日期。
    recordSheet.Range("R7").NumberFormat = "@"
    recordSheet.Range("R7").Value2 = "2025-01-31"
    recordSheet.Parent.Saved = True
End Sub

Private Function CreateConsistencyFixture() As Workbook

    Dim workbook As Workbook
    Dim reportSheet As Worksheet
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set reportSheet = workbook.Worksheets(1)
    reportSheet.Name = "Report"
    Set recordSheet = workbook.Worksheets.Add(After:=reportSheet)
    recordSheet.Name = RecordSheetName()

    reportSheet.Range("A1").Value2 = "VIN"
    reportSheet.Range("B1").Value2 = "ls5-a2dme5ta200024"
    reportSheet.Range("A2").Value2 = ChrW$(&H8F66) & ChrW$(&H8F86) & ChrW$(&H578B) & ChrW$(&H53F7)
    reportSheet.Range("B2").Value2 = "Model X"
    reportSheet.Range("A3").Value2 = ChrW$(&H9053) & ChrW$(&H8DEF) & ChrW$(&H8F7D) & ChrW$(&H8377) & ChrW$(&H7CFB) & ChrW$(&H6570) & "A"
    reportSheet.Range("B3").Value2 = "1.00 N"
    reportSheet.Range("A4").Value2 = ChrW$(&H9053) & ChrW$(&H8DEF) & ChrW$(&H8F7D) & ChrW$(&H8377) & ChrW$(&H7CFB) & ChrW$(&H6570) & "B"
    reportSheet.Range("B4").Value2 = "2.00"
    reportSheet.Range("A5").Value2 = ChrW$(&H9053) & ChrW$(&H8DEF) & ChrW$(&H8F7D) & ChrW$(&H8377) & ChrW$(&H7CFB) & ChrW$(&H6570) & "C"
    reportSheet.Range("B5").Value2 = "3.00"
    recordSheet.Range("A1:B5").Value2 = reportSheet.Range("A1:B5").Value2
    recordSheet.Range("B1").Value2 = "LS5A2DME5TA200024"
    recordSheet.Range("B3").Value2 = "1"
    recordSheet.Range("D1").Value2 = RecordSectionTitle("Report")

    Set CreateConsistencyFixture = workbook
End Function

Private Function CreateHiddenRecordCellFixture() As Workbook

    Dim workbook As Workbook
    Dim reportSheet As Worksheet
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set reportSheet = workbook.Worksheets(1)
    reportSheet.Name = "Report"
    Set recordSheet = workbook.Worksheets.Add(After:=reportSheet)
    recordSheet.Name = RecordSheetName()

    reportSheet.Range("A1").Value2 = "VIN"
    reportSheet.Range("B1").Value2 = "LS5A2DME5TA200024"
    recordSheet.Range("D3").Value2 = RecordSectionTitle("Report")
    recordSheet.Range("A4").Value2 = "VIN"
    recordSheet.Range("B4").Value2 = "LS5A2DME5TA200025"
    recordSheet.Rows(4).Hidden = True
    recordSheet.Range("A5").Value2 = "VIN"
    recordSheet.Range("B5").Value2 = "LS5A2DME5TA200024"

    Set CreateHiddenRecordCellFixture = workbook
End Function

Private Function CreateMultiVinRecordSectionFixture() As Workbook

    Dim workbook As Workbook
    Dim rdeSheet As Worksheet
    Dim evapSheet As Worksheet
    Dim recordSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set rdeSheet = workbook.Worksheets(1)
    rdeSheet.Name = "RDE"
    Set evapSheet = workbook.Worksheets.Add(After:=rdeSheet)
    evapSheet.Name = "EVAP"
    Set recordSheet = workbook.Worksheets.Add(After:=evapSheet)
    recordSheet.Name = RecordSheetName()

    rdeSheet.Range("A1").Value2 = "VIN"
    rdeSheet.Range("B1").Value2 = "LS5A2DME5TA200024"
    evapSheet.Range("A1").Value2 = "VIN"
    evapSheet.Range("B1").Value2 = "LS5A2DME7TA200025"

    recordSheet.Range("A1").Value2 = RecordSectionTitle("RDE")
    recordSheet.Range("A2").Value2 = "VIN"
    recordSheet.Range("B2").Value2 = "LS5A2DME5TA200024"
    recordSheet.Range("A10").Value2 = RecordSectionTitle("EVAP")
    recordSheet.Range("A11").Value2 = "VIN"
    recordSheet.Range("B11").Value2 = "LS5A2DME7TA200025"

    Set CreateMultiVinRecordSectionFixture = workbook
End Function

Private Function RecordSheetName() As String
    RecordSheetName = ChrW$(&H8BB0) & ChrW$(&H5F55)
End Function

Private Function RecordSheetAlias(ByVal variantIndex As Long) As String

    Select Case variantIndex
        Case 1
            RecordSheetAlias = ChrW$(&H5E38) & ChrW$(&H6E29) & _
                ChrW$(&H6392) & ChrW$(&H6C14) & ChrW$(&H6392) & _
                ChrW$(&H653E) & ChrW$(&H3001) & ChrW$(&H80FD) & _
                ChrW$(&H8017) & ChrW$(&H8BB0) & ChrW$(&H5F55) & ChrW$(&H5355)
        Case 2
            RecordSheetAlias = ChrW$(&H5E38) & ChrW$(&H6E29) & _
                ChrW$(&H6392) & ChrW$(&H6C14) & ChrW$(&H6392) & _
                ChrW$(&H653E) & ChrW$(&H8BB0) & ChrW$(&H5F55) & ChrW$(&H5355)
        Case 3
            RecordSheetAlias = ChrW$(&H5E38) & ChrW$(&H6E29) & _
                ChrW$(&H80FD) & ChrW$(&H8017) & ChrW$(&H8BB0) & _
                ChrW$(&H5F55) & ChrW$(&H5355)
    End Select
End Function

Private Function RecordSectionTitle(ByVal reportName As String) As String
    RecordSectionTitle = reportName & ChrW$(&H8BB0) & _
        ChrW$(&H5F55) & ChrW$(&H5355)
End Function

Private Function DescribeIssues(ByVal issues As Collection) As String

    Dim issue As Variant
    Dim resultText As String

    If issues Is Nothing Then Exit Function
    For Each issue In issues
        If resultText <> vbNullString Then resultText = resultText & "; "
        resultText = resultText & CStr(issue("Code")) & _
            "@" & CStr(issue("Location")) & _
            "[" & CStr(issue("Actual")) & "]"
    Next issue
    DescribeIssues = resultText
End Function

Private Sub AssertTrue(ByVal condition As Boolean, ByVal messageText As String)
    If Not condition Then Err.Raise vbObjectError + 3401, _
        "modReportPackageSelfTest", messageText
End Sub

Private Sub AssertEqual( _
    ByVal expectedValue As String, _
    ByVal actualValue As String, _
    ByVal messageText As String)

    If StrComp(expectedValue, actualValue, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 3402, "modReportPackageSelfTest", _
            messageText & " Expected=" & expectedValue & "; Actual=" & actualValue
    End If
End Sub
