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
    Dim completedResult As Object
    Dim unsupportedResult As Object
    Dim collisionResult As Object
    Dim deliveryWorkbook As Workbook
    Dim deliveryResult As Object
    Dim mockOfficeState As Object
    Dim mockRestoreFailure As String
    Dim combinedFailureDetail As String
    Dim recoveryTestResult As Object
    Dim logSheetBefore As Worksheet
    Dim lastLogStatus As String
    Dim lastRowIndex As Long
    Dim originalScreenUpdating As Boolean
    Dim originalStatusBar As Variant
    Dim failureNumber As Long
    Dim failureText As String
    Dim collisionErrorNumber As Long
    Dim validationIssues As Collection
    Dim validationResult As Object
    Dim otherReportSheet As Worksheet
    Dim e7ReportSheet As Worksheet
    Dim hiddenReportSheet As Worksheet
    Dim hiddenTwinSheet As Worksheet
    Dim visibleTwinSheet As Worksheet
    Dim duplicateTwinSheet As Worksheet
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

    AssertEqual "PASS", RunExternalWorkbookSourceParsingSelfTests(), _
        "External reference boundaries and escaped apostrophes must be preserved."

    AssertTrue Not modEmissionReportCore.IsZeroPdfOutputUnexpected( _
        fixtureWorkbook, 0), _
        "Zero PDFs must be valid when no formal reports are configured."
    AssertEqual "PASS", modEmissionReportCore.RunReportProofreadingCacheSelfTests(), _
        "Proofreading cache scope and invalidation checks must pass."
    AssertEqual "PASS", modEmissionReportCore.RunMultiVehicleReportSelfTests(), _
        "Multi-vehicle slot reading and per-vehicle proofreading checks must pass."
    AssertEqual "PASS", modEmissionReportCore.RunMultiVehicleDeviceExpirySelfTests(), _
        "Multi-vehicle device expiry checks must pass."
    AssertEqual "PASS", modEmissionReportCore.RunOutputFormulaValidationSelfTests(), _
        "Output formula validation checks must pass."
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
    ' 源工作簿已在 Excel 中打开时，公式只显示 [文件名]，不带文件夹。
    AssertEqual "1", CStr( _
        modEmissionReportCore.CountFormulaWorkbookSourcesForTest( _
            "=[4#.xlsx]Sheet1!$A$1")), _
        "An open source workbook reference must still be discovered."
    AssertTrue modEmissionReportCore.ExternalWorkbookSourceAlreadyKnownForTest( _
        "4#.xlsx", "\\server\share\4#.xlsx"), _
        "An open source workbook without a folder must match its LinkSources path by file name."
    AssertTrue modEmissionReportCore.ExternalWorkbookSourceAlreadyKnownForTest( _
        "4#.xlsx", "\\server\share\4%23.xlsx"), _
        "An open source workbook must match a URL-encoded LinkSources file name."
    AssertTrue Not modEmissionReportCore.ExternalWorkbookSourceAlreadyKnownForTest( _
        "5#.xlsx", "\\server\share\4%23.xlsx"), _
        "A different open source workbook must not match a URL-encoded LinkSources file."
    AssertTrue Not modEmissionReportCore.ExternalWorkbookSourceAlreadyKnownForTest( _
        "5#.xlsx", "\\server\share\4#.xlsx"), _
        "A different open source workbook must not match another LinkSources file."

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

    Set completedResult = modReportPackage.StartReportPackage( _
        fixtureWorkbook, "SINGLE")
    modReportPackage.MarkReportPackageCompleted completedResult, "fixture.pdf"
    modReportPackage.MarkReportPackageFailed completedResult, _
        "POST_COMPLETION_FAILURE", "A post-completion failure must remain visible."
    AssertEqual "FAILED_RECOVERABLE", CStr(completedResult("Status")), _
        "A failure after completion must supersede COMPLETED status."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(completedResult("BatchId")), "FAILED_RECOVERABLE"), _
        "A post-completion failure must append a failure log row."

    ' 交付副本：登记后产物与终态同时写入模板和副本；解除后不再写副本
    Set deliveryWorkbook = Workbooks.Add(xlWBATWorksheet)
    Set deliveryResult = modReportPackage.StartReportPackage( _
        fixtureWorkbook, "CUSTOM_LINKS")
    modReportPackage.AttachReportPackageDeliveryWorkbook deliveryResult, deliveryWorkbook
    modReportPackage.RecordReportPackageArtifact deliveryResult, _
        "WORKING_WORKBOOK", "C:\fixtures\working.xlsm", "VERIFIED"
    modReportPackage.MarkReportPackageCompleted deliveryResult, "fixture.pdf"
    AssertTrue modReportPackage.ReportPackageLogContains( _
        deliveryWorkbook, CStr(deliveryResult("BatchId")), "COMPLETED"), _
        "The delivery workbook must receive the terminal COMPLETED row."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(deliveryResult("BatchId")), "COMPLETED"), _
        "The template must keep the batch history after a delivery workbook is attached."
    modReportPackage.DetachReportPackageDeliveryWorkbook deliveryResult
    modReportPackage.MarkReportPackageFailed deliveryResult, _
        "POST_COMPLETION_FAILURE", "Detached delivery workbooks must not be written."
    AssertTrue Not modReportPackage.ReportPackageLogContains( _
        deliveryWorkbook, CStr(deliveryResult("BatchId")), "FAILED_RECOVERABLE"), _
        "A detached delivery workbook must not receive further log rows."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(deliveryResult("BatchId")), "FAILED_RECOVERABLE"), _
        "The template must still receive the failure row after detaching."
    deliveryWorkbook.Close SaveChanges:=False
    Set deliveryWorkbook = Nothing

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

    Set mockOfficeState = modOfficeSafety.CaptureExcelState()
    mockOfficeState("AutomationSecurity") = 0
    mockOfficeState("Calculation") = "INVALID"
    mockRestoreFailure = vbNullString
    On Error Resume Next
    Err.Clear
    modOfficeSafety.RestoreExcelState mockOfficeState
    If Err.Number <> 0 Then mockRestoreFailure = Err.Description
    On Error GoTo TestFailed

    AssertTrue mockRestoreFailure <> vbNullString, _
        "Corrupted office state must cause RestoreExcelState to report a restore failure."
    AssertTrue InStr(1, mockRestoreFailure, "Calculation", vbTextCompare) > 0, _
        "Restore failure description must identify Calculation as unrestored."

    combinedFailureDetail = "1004 - Main calculation error; " & mockRestoreFailure
    Set recoveryTestResult = modReportPackage.StartReportPackage(fixtureWorkbook, "BATCH")
    modReportPackage.MarkReportPackageFailed recoveryTestResult, _
        "BATCH_EXECUTION_FAILURE", combinedFailureDetail

    AssertEqual "FAILED_RECOVERABLE", CStr(recoveryTestResult("Status")), _
        "Package with recovery failure must expose FAILED_RECOVERABLE."
    AssertTrue InStr(1, CStr(recoveryTestResult("Detail")), "Main calculation error") > 0, _
        "Package detail must retain the primary execution error."
    AssertTrue InStr(1, CStr(recoveryTestResult("Detail")), "Calculation") > 0, _
        "Package detail must record the secondary recovery failure."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(recoveryTestResult("BatchId")), "FAILED_RECOVERABLE"), _
        "Package log row must record the recovery failure alongside the primary error."

    ' 验证旧出具兼容入口：ExportNumberedPdfReports 必须转入报告包模块并记录日志 (ADR-0001)
    modEmissionReportCore.ExportNumberedPdfReports
    Set logSheetBefore = Nothing
    On Error Resume Next
    Set logSheetBefore = ThisWorkbook.Worksheets(modReportPackage.ReportPackageLogSheetName())
    On Error GoTo TestFailed
    AssertTrue Not logSheetBefore Is Nothing, _
        "Calling ExportNumberedPdfReports must create the report package log sheet."
    lastRowIndex = logSheetBefore.Cells(logSheetBefore.Rows.Count, "A").End(xlUp).Row
    AssertTrue lastRowIndex >= 2, _
        "ExportNumberedPdfReports must append at least one log row to the report package log."
    lastLogStatus = CStr(logSheetBefore.Cells(lastRowIndex, "D").Value2)
    AssertEqual "BLOCKED", lastLogStatus, _
        "ExportNumberedPdfReports on unsaved workbook must be handled by report package seam with BLOCKED status."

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
    AssertEnergyParameterFlaggedMissing energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        "A blank tire pressure must be flagged as missing without blocking.", False
    energyParameterWorkbook.Worksheets(1).Range("H24").Value2 = "abc"
    AssertEnergyParameterFlaggedMissing energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        "An unrecognised tire pressure must be flagged as missing without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H122").Value2 = "251/300"
    AssertEnergyParameterFlaggedMissing energyParameterWorkbook.Worksheets(1), _
        "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F,8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069,006E,002F,004E,00B7,006D,0029", _
        "An incomplete rated motor combination must be flagged as missing without blocking."
    energyParameterWorkbook.Worksheets(1).Range("A137").ClearContents
    AssertEnergyParameterFlaggedMissing energyParameterWorkbook.Worksheets(1), _
        "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570", _
        "A missing road load row must be flagged as missing without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H14").Formula = "=NA()"
    AssertEnergyParameterFlaggedMissing energyParameterWorkbook.Worksheets(1), _
        "8F66,8F86,7C7B,578B", _
        "An error-valued parameter cell must be flagged as missing without blocking."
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
    AssertTrue Not modEmissionReportCore.IsReportNumberEligibleForPdf("A"), _
        "A one-character report identifier must be excluded from PDF generation."
    AssertTrue Not modEmissionReportCore.IsReportNumberEligibleForPdf("7"), _
        "A one-digit report identifier must be excluded from PDF generation."
    AssertTrue modEmissionReportCore.IsReportNumberEligibleForPdf("D333"), _
        "A four-character report identifier must remain eligible for PDF generation."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration("D2"), _
        "A two-character report identifier must be classified as intentionally excluded."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration("D33"), _
        "A three-character report identifier must be classified as intentionally excluded."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration("A"), _
        "A one-character report identifier must be classified as intentionally excluded."
    AssertTrue modEmissionReportCore.IsReportNumberExcludedFromGeneration("7"), _
        "A one-digit report identifier must be classified as intentionally excluded."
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

    ' 报告工作表被隐藏时按"不需生成"处理：参数表填了报告编号也必须先认出这张
    ' 隐藏报告，否则会退回"未找到已配置的报告工作表"并阻断校对与出具。
    parameterSheet.Range("V13").Value2 = "QC25E71JEA952"
    parameterSheet.PageSetup.PrintArea = "$V$12:$V$13"
    Set hiddenReportSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    hiddenReportSheet.Name = "E7Hidden"
    hiddenReportSheet.Range("A1").Value2 = ChrW$(&H62A5) & ChrW$(&H544A) & _
        ChrW$(&H7F16) & ChrW$(&H53F7)
    hiddenReportSheet.Range("C1").Value2 = "QC25E71JEA952"
    hiddenReportSheet.Visible = xlSheetHidden
    settingsSheet.Range("A15").Value2 = "E7H"
    settingsSheet.Range("D15").Value2 = ChrW$(&H53C2) & ChrW$(&H6570) & "!V13"
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7Hidden", configuredReportName, resolvedReportNumber), _
        "A configured report whose only worksheet is hidden must still be identified."
    AssertEqual "E7H", configuredReportName, _
        "A hidden report must resolve to the configured project row that owns it."
    AssertEqual "QC25E71JEA952", resolvedReportNumber, _
        "A hidden report must resolve the report number its settings row references."

    ' 同号报告全部隐藏时无需唯一识别：它们都不参与校对与出具。
    Set hiddenTwinSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    hiddenTwinSheet.Name = "HiddenEndurance"
    hiddenTwinSheet.Range("A1").Value2 = ChrW$(&H62A5) & ChrW$(&H544A) & _
        ChrW$(&H7F16) & ChrW$(&H53F7) & ChrW$(&HFF1A) & "QC25E71JEA952"
    hiddenTwinSheet.Visible = xlSheetVeryHidden
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7Hidden", configuredReportName, resolvedReportNumber), _
        "同号报告全部隐藏时，配置行必须仍识别为隐藏报告并跳过。"

    ' 同一编号另有可见报告时，配置行仍须落到可见报告，隐藏副本不得抢走
    Set visibleTwinSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    visibleTwinSheet.Name = "E7Visible"
    visibleTwinSheet.Range("A1").Value2 = ChrW$(&H62A5) & ChrW$(&H544A) & _
        ChrW$(&H7F16) & ChrW$(&H53F7) & ChrW$(&HFF1A) & "QC25E71JEA952"
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7Visible", configuredReportName, resolvedReportNumber), _
        "A visible report must take precedence over a hidden copy of the same number."
    AssertTrue Not modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7Hidden", configuredReportName, resolvedReportNumber), _
        "A hidden copy must not claim a settings row that a visible report matches."

    ' 同号可见报告重复是歧义配置：必须维持未解析并阻断，不得因为"可见那趟没解析
    ' 出名字"就退到隐藏报告，把这一行当成不需生成悄悄跳过。
    Set duplicateTwinSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    duplicateTwinSheet.Name = "E7VisibleCopy"
    duplicateTwinSheet.Range("A1").Value2 = visibleTwinSheet.Range("A1").Value2
    AssertTrue Not modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7Hidden", configuredReportName, resolvedReportNumber), _
        "Two visible reports sharing a number must not fall back to a hidden report."
    AssertTrue Not modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7Visible", configuredReportName, resolvedReportNumber), _
        "Two visible reports sharing a number must stay an unresolved configuration."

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
    AssertTrue modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R2"), _
        calibrationExpiryDate), _
        "A date-formatted expiry cell with a preceding equipment name must be accepted."
    AssertEqual "2027-12-31", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The accepted calibration expiry date must retain its value."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R3"), _
        calibrationExpiryDate), _
        "A numeric weighing-column label without a device name must not be parsed as an expiry date."
    AssertTrue modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R4"), _
        calibrationExpiryDate), _
        "A textual expiry date with a preceding equipment name must be accepted."

    ' 恢复的文本日期分支与数字年月分支经正式单元格分类链路验证，不另设语义薄包装。
    AssertTrue modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R5"), _
        calibrationExpiryDate), _
        "An unambiguous manual text date (9/17/2020) must be accepted."
    AssertEqual "2020-09-17", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "An unambiguous manual text date must keep the same day on every locale."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R6"), _
        calibrationExpiryDate), _
        "A month/day text date that differs per locale (3/4/2020) must not be accepted."
    AssertTrue modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R7"), _
        calibrationExpiryDate), _
        "A numeric year-month text (2020-09) must be accepted as an expiry date."
    AssertEqual "2020-09-30", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A year-month expiry must keep the end-of-month convention."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R8"), _
        calibrationExpiryDate), _
        "A plain numeric text (2020.09) must not gain date semantics."

    ' 2026-09-18 审查修复（P0 年份窗上界）：扫描侧的两条真实路径都必须拒绝越界年份。
    ' R9 是真实日期序列（NumberFormat = "yyyy-mm-dd"，走 vbDate 短路），
    ' R10 是 ISO 文本（NumberFormat = "@"，走 ISO 正则），两者原先都只查年份下限。
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R9"), _
        calibrationExpiryDate), _
        "A date serial beyond the year window (9999-08-19) must not be accepted."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R10"), _
        calibrationExpiryDate), _
        "An ISO text date beyond the year window (9999-08-19) must not be accepted."

    ' 2026-09-19 第四轮审查修复（计划 §5.1）：光断言「不接受」不够——修复前文本格式的
    ' 越窗日期会走成 NO_DATE_SEMANTIC，扫描侧据此输出「整体无法解析为日期」，对这一格
    ' 是假陈述。原因必须与真实日期序列（R9）一致地落在年份越窗一类。
    ' 原因用名字断言：跨模块走 modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest，
    ' 不依赖拒绝原因常量的数值（理由见该函数与 CalibrationExpiryRejectReasonName 的注释）。
    AssertEqual "YEAR_OUT_OF_WINDOW", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R10")), _
        "A text-formatted date beyond the year window must be rejected as out-of-window."
    AssertEqual "YEAR_OUT_OF_WINDOW", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R9")), _
        "A date serial beyond the year window must be rejected as out-of-window."

    ' 计划 §5.3：解析失败与「压根不是在写日期」必须分开——两种写法的非法日期
    ' （ASCII 的 2026-13-45 与中文的 2026年13月45日）都归 PARSE_FAILED；
    ' 普通文本与纯数字文本仍归 NO_DATE_SEMANTIC，维持静默。
    ' 这只钉拒绝原因，不把中文日期加入正式接受集合。
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R11"), _
        calibrationExpiryDate), _
        "An illegal ASCII date (2026-13-45) must not be accepted."
    AssertEqual "PARSE_FAILED", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R11")), _
        "An illegal ASCII date must be rejected as a parse failure."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R12"), _
        calibrationExpiryDate), _
        "An illegal Chinese date must not be accepted."
    AssertEqual "PARSE_FAILED", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R12")), _
        "An illegal Chinese date must be rejected as a parse failure, not silently."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R13"), _
        calibrationExpiryDate), _
        "An ordinary label must not be accepted as an expiry date."
    AssertEqual "NO_DATE_SEMANTIC", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R13")), _
        "An ordinary label must stay in the silent no-date-semantic class."
    AssertTrue Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        calibrationExpiryWorkbook.Worksheets(1), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
        calibrationExpiryWorkbook.Worksheets(1).Range("R14"), _
        calibrationExpiryDate), _
        "A plain numeric text must not be accepted as an expiry date."
    AssertEqual "NO_DATE_SEMANTIC", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R14")), _
        "A plain numeric text must stay in the silent no-date-semantic class."

    ' 2026-09-19 收尾（议题 03）：标准号与设备编号不得获得日期语义——ISO 正则非锚定
    ' 时会从它们身上切出一段合法日期。R17 是最危险的一例：切出的 2026-05-01 在年份窗内，
    ' 会被当成有效期接受，静默参与校准判断（修复前实测 reason = NONE）。
    AssertEqual "NO_DATE_SEMANTIC", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R15")), _
        "A standard number must not be sliced into a date shape."
    AssertEqual "NO_DATE_SEMANTIC", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R16")), _
        "A device number must not be sliced into a date shape."
    AssertEqual "NO_DATE_SEMANTIC", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R17")), _
        "A device number whose tail looks like a date must not gain date semantics."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "GB18352.6-2016", calibrationExpiryDate), _
        "A standard number must not be accepted as an expiry date."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "SN-2024-12-3456", calibrationExpiryDate), _
        "A device number must not be accepted as an expiry date."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "SN-2026-05-01", calibrationExpiryDate), _
        "A device number with a date-shaped tail must not be accepted as an expiry date."

    ' 2026-09-20 审查修复（议题 02）：锚定必须左右严格镜像。R22 是 R17 的镜像写法
    ' （日期形态 + 分隔符 + 字母部件代码），修复前会被静默接受为有效期并取到切出来的
    ' 2026-05-01。拒绝原因必须是 NO_DATE_SEMANTIC——与 R13/R14 同类，扫描侧据此
    ' 不出提示行（出提示行的是 PARSE_FAILED 与 YEAR_OUT_OF_WINDOW 两类）。
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026-05-01-GS", calibrationExpiryDate), _
        "A date-shaped head of a device number must not be accepted as an expiry date."
    AssertEqual "NO_DATE_SEMANTIC", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R22")), _
        "A date-shaped head of a device number must stay in the silent no-date class."

    ' 右侧规则只作用于紧邻的一个分隔符，与左侧那句严格镜像：空格不是分隔符，
    ' 「2026-05-01 GS」这类注记必须继续被接受，取值也不受影响。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026-05-01 GS", calibrationExpiryDate), _
        "A space-separated note after a date must keep its date semantics."
    AssertEqual "2026-05-01", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A space-separated note must not change the parsed date."

    ' 锚定只挡「标识符尾巴」：中文前缀后的真日期、连字符连接的两个日期必须保持原结论，
    ' 否则修复会把这两种既有写法一起变成静默跳过。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        ChrW$(&H6709) & ChrW$(&H6548) & ChrW$(&H671F) & ChrW$(&H81F3) & _
        "2026-08-19", calibrationExpiryDate), _
        "A prose prefix before a real date must keep its date semantics."
    AssertEqual "2026-08-19", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A prose-prefixed date must keep its exact value."
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026-08-19-2029-08-18", calibrationExpiryDate), _
        "A dash-joined date range must keep its date semantics."
    AssertEqual "2029-08-18", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A dash-joined range must still take the last date."

    ' 2026-09-19 收尾（议题 03）：无设备名的行无论填的是非法日期还是越窗日期，
    ' 都按 CONTEXT.md「记录单设备校准有效期检查」不参与校准判断，拒绝原因必须是
    ' 同一个 NO_EQUIPMENT_NAME。
    ' 修复前 R20 因「解析失败先返回」走成 PARSE_FAILED，扫描侧据此为它出一行提示。
    AssertEqual "NO_EQUIPMENT_NAME", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R20")), _
        "A nameless row with an illegal date must be skipped for the missing name."
    AssertEqual "NO_EQUIPMENT_NAME", _
        modEquipmentTableScan.CalibrationExpiryRejectReasonNameForTest( _
            calibrationExpiryWorkbook.Worksheets(1), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R1"), _
            calibrationExpiryWorkbook.Worksheets(1).Range("R21")), _
        "A nameless row with an out-of-window date must be skipped for the missing name."

    ' 同一解析入口也是台账重开复判的口径（modDeviceExpiryRefresh.TryReadCellDateSerial
    ' 的 vbString 分支直接转发 TryParseCalibrationExpiryValue），因此在此用固定文本
    ' 锁定「什么算日期、取哪一天」，与扫描侧结论必须一致。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "9/17/2020", calibrationExpiryDate), _
        "The shared expiry parser must accept an unambiguous manual text date."
    AssertEqual "2020-09-17", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The shared expiry parser must not depend on the machine locale."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "3/4/2020", calibrationExpiryDate), _
        "The shared expiry parser must reject a month/day text date that differs per locale."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "1-2", calibrationExpiryDate), _
        "The shared expiry parser must reject a year-less text date."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2020", calibrationExpiryDate), _
        "The shared expiry parser must reject a bare four-digit number."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2020.09", calibrationExpiryDate), _
        "The shared expiry parser must reject a plain numeric text."
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2020-09", calibrationExpiryDate), _
        "The shared expiry parser must accept a numeric year-month text."
    AssertEqual "2020-09-30", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A numeric year-month expiry must keep the end-of-month convention."
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2020" & ChrW$(&H5E74) & "9" & ChrW$(&H6708), calibrationExpiryDate), _
        "The Chinese year-month text must keep its existing meaning."
    AssertEqual "2020-09-30", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The Chinese year-month expiry must keep the end-of-month convention."

    ' 2026-09-20 审查修复（议题 03）：年月解析遇非法月份不得中止。修复前循环体内取到
    ' 独立词元就无条件返回，月份合法与否只决定返回值、不决定是否继续找——`2026年13月
    ' 2027年5月` 因此在首个越界月份处收工，整格被报成「整体无法解析为日期」，而同类
    ' 输入走完整日期路径（2026年13月45日 2027年5月18日）却能取到后一个。两条路径对
    ' 「写错一个、写对一个」的填写结论必须一致，校对人员不必为一处笔误重填整格。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026" & ChrW$(&H5E74) & "13" & ChrW$(&H6708) & " 2027" & _
        ChrW$(&H5E74) & "5" & ChrW$(&H6708), calibrationExpiryDate), _
        "A mistyped year-month must not stop the parser from reading a valid one."
    AssertEqual "2027-05-31", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The year-month parser must take the first valid standalone token."

    ' 取值仍是「第一个合法的独立词元」，不是「最后一个」（生产侧理由见 TryParseYearMonth
    ' 注释：改成取最后一个会连带改变校准基准日口径）。两个词元都合法时因此取靠前的那个。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2027" & ChrW$(&H5E74) & "5" & ChrW$(&H6708) & " 2028" & _
        ChrW$(&H5E74) & "6" & ChrW$(&H6708), calibrationExpiryDate), _
        "Two valid year-month tokens must both be readable."
    AssertEqual "2027-05-31", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The year-month parser must still take the first valid token, not the last."

    ' 继续扫描只解除「遇错中止」：全部月份越界的填写仍归「命中日期形态但月份非法」，
    ' 扫描侧据此继续出提示行——不得把漏检换成静默。
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026" & ChrW$(&H5E74) & "13" & ChrW$(&H6708) & " 2027" & _
        ChrW$(&H5E74) & "13" & ChrW$(&H6708), calibrationExpiryDate), _
        "A text whose year-month tokens are all illegal must stay rejected."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026" & ChrW$(&H5E74) & "13" & ChrW$(&H6708) & "45" & ChrW$(&H65E5), _
        calibrationExpiryDate), _
        "An illegal Chinese date must stay rejected."

    ' 非独立词元继续跳过：GB2026年5月 里的数字段不是日期，跳过它之后没有别的命中，
    ' 因此整格仍无日期语义（议题 02 的锚定规则在年月路径上同样成立）。
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "GB2026" & ChrW$(&H5E74) & "5" & ChrW$(&H6708), calibrationExpiryDate), _
        "A year-month token inside an identifier must not gain date semantics."

    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2023-01-01", calibrationExpiryDate), _
        "The ISO text date must keep its existing meaning."
    AssertEqual "2023-01-01", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The ISO text date must keep its exact value."

    ' 2026-09-18 第二轮审查修复（Spec (a) 补断言）：第一轮 plan.md §一 验收声称
    ' 「"2026-08-19" 结论不变」但无独立断言支撑，此处补上一对，使该声明有据。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026-08-19", calibrationExpiryDate), _
        "The ISO text date must keep its existing meaning."
    AssertEqual "2026-08-19", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The ISO text date must keep its exact value."

    ' 2026-09-18 审查修复（P0 年份窗上界）：解析器对外契约必须一致——
    ' 四条文本分支解析出的年份都落在有效期年份窗
    ' （CALIBRATION_EXPIRY_MIN_YEAR..CALIBRATION_EXPIRY_MAX_YEAR）内，
    ' 台账侧重开复判因此继承同一道窗。
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "9999-08-19", calibrationExpiryDate), _
        "The shared expiry parser must reject an ISO text date beyond the year window."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "1900-05", calibrationExpiryDate), _
        "The shared expiry parser must reject a year-month below the year window."

    ' 2026-09-19 第四轮审查修复（计划 §5.2）：年份窗此前只卡文本分支，vbDate 与
    ' 数值日期序列可以绕过——同一天用 Date 传进来为真、用 "9999-08-19" 传进来为假。
    ' 三类 Variant 入参必须得到同一个结论。
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        DateSerial(9999, 8, 19), calibrationExpiryDate), _
        "The shared expiry parser must reject a Date beyond the year window."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        CDbl(DateSerial(9999, 8, 19)), calibrationExpiryDate), _
        "The shared expiry parser must reject a date serial beyond the year window."
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        DateSerial(2026, 8, 19), calibrationExpiryDate), _
        "The shared expiry parser must still accept a Date inside the year window."
    AssertEqual "2026-08-19", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A Date inside the year window must keep its exact value."

    ' 有效期入口固定取格内最后一个日期；报告日期链路另有「取第一个」断言。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026-08-19 2029-08-18", calibrationExpiryDate), _
        "The shared expiry parser must accept a cell text holding several dates."
    AssertEqual "2029-08-18", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "The expiry entry point must take the last date found in the cell."

    ' 混写时仍按原文位置取末项；具体抽取规则由生产函数的契约注释持有。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026" & ChrW$(&H5E74) & "8" & ChrW$(&H6708) & "19" & ChrW$(&H65E5) & _
        "-2029-08-18", calibrationExpiryDate), _
        "A cell mixing Chinese and ISO date shapes must keep its date semantics."
    AssertEqual "2029-08-18", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A cell mixing Chinese and ISO date shapes must take the latest date."

    ' 中文完整日期可以直接接时刻；ISO 形态仍不得从更长数字串里切出部分日期。
    AssertTrue modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026" & ChrW$(&H5E74) & "8" & ChrW$(&H6708) & "19" & ChrW$(&H65E5) & _
        "8:00-2026" & ChrW$(&H5E74) & "8" & ChrW$(&H6708) & "19" & _
        ChrW$(&H65E5) & "17:00", calibrationExpiryDate), _
        "A Chinese date followed immediately by a time must keep its date semantics."
    AssertEqual "2026-08-19", Format$(calibrationExpiryDate, "yyyy-mm-dd"), _
        "A Chinese date-time range must retain its calendar date."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026-05-012", calibrationExpiryDate), _
        "An ISO date shape inside a longer numeric token must stay rejected."
    AssertTrue Not modEquipmentTableScan.TryParseCalibrationExpiryValue( _
        "2026" & ChrW$(&H5E74) & "8" & ChrW$(&H6708) & "19" & ChrW$(&H65E5) & _
        "8X", calibrationExpiryDate), _
        "A Chinese date followed by numeric identifier text must stay rejected."
    calibrationExpiryWorkbook.Close SaveChanges:=False
    Set calibrationExpiryWorkbook = Nothing

    fixtureWorkbook.Close SaveChanges:=False
    RunReportPackageSeamSelfTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not fixtureWorkbook Is Nothing Then fixtureWorkbook.Close SaveChanges:=False
    If Not deliveryWorkbook Is Nothing Then deliveryWorkbook.Close SaveChanges:=False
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

Public Function RunExternalWorkbookSourceParsingSelfTests() As String
    Dim formulaText As String

    On Error GoTo Failed
    AssertEqual "C:\O'Brien\a.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "='C:\O''Brien\[a.xlsx]Sheet1'!A1"), _
        "An escaped directory apostrophe must not truncate the source path."
    AssertEqual "C:\fixtures\O'Brien.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "='C:\fixtures\[O''Brien.xlsx]Driver''s sheet'!A1"), _
        "File and sheet apostrophes must be decoded within their own reference."
    formulaText = "='[a.xlsx]Sheet 1'!A1+[b.xlsx]Sheet1!A1+[b.xlsx]Sheet1!B1"
    AssertEqual "2", CStr( _
        modEmissionReportCore.CountFormulaWorkbookSourcesForTest(formulaText)), _
        "Repeated unquoted sources after a quoted reference must deduplicate."
    AssertEqual "b.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "='Local sheet'!A1+[b.xlsx]Sheet1!A1"), _
        "A preceding local reference must not become an external source prefix."
    AssertEqual "0", CStr( _
        modEmissionReportCore.CountFormulaWorkbookSourcesForTest( _
            "=""[fake.xlsx]Sheet1!A1""")), _
        "Formula string literals must not create external sources."
    AssertEqual "real.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "=""Text """"[fake.xlsx]Sheet1!A1""""""&[real.xlsx]Sheet1!A1"), _
        "Escaped double quotes must not expose a literal as an external source."
    AssertEqual "real.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "=Table1[fake.xlsx]+[real.xlsx]Sheet1!A1"), _
        "A structured reference must not borrow a later reference's exclamation mark."
    AssertEqual "2", CStr( _
        modEmissionReportCore.CountFormulaWorkbookSourcesForTest( _
            "='C:\one\[a.xlsx]Sheet1'!A1+'C:\two\[a.xlsx]Sheet1'!A1")), _
        "The same file name in distinct folders must remain distinct."

    ' 结构化引用整体跳过：其中的 ' 转义符、" 字符和嵌套括号不得影响后续外链
    AssertEqual "C:\fixtures\real.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "=Table1[Qty'#]+'C:\fixtures\[real.xlsx]Sheet1'!A1"), _
        "An escaped apostrophe in a structured reference must not break a later quoted source."
    AssertEqual "real.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "=Table1[[#This Row],[A'[1']]]+[real.xlsx]Sheet1!A1"), _
        "Escaped brackets in a nested structured reference must be skipped as a whole."
    AssertEqual "real.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "=Table1[a""b]+[real.xlsx]Sheet1!A1"), _
        "A double quote in a structured reference must not start a string literal."
    AssertEqual "C:\x\b.xlsx", _
        modEmissionReportCore.ExtractFirstExcelWorkbookSourceForTest( _
            "=SUM(Table1[[Col1]:[Col2]])+'C:\x\[b.xlsx]S'!A1"), _
        "A source after a column-range structured reference must be recognized."

    ' 使用次数匹配：有路径按完整路径，无路径仅在文件名唯一时归属，[n] 按语法识别
    AssertEqual "1", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "='C:\x\[O''Brien.xlsx]Sheet1'!A1", OneBasedLinks("C:\x\O'Brien.xlsx")), _
        "A file name containing an apostrophe must match its link."
    AssertEqual "1", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "='C:\one\[a.xlsx]Sheet1'!A1", _
        OneBasedLinks("C:\one\a.xlsx", "C:\two\a.xlsx")), _
        "Same-named files in distinct folders must match by full path only."
    AssertEqual "", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "=""[fake.xlsx]Sheet1!A1""", OneBasedLinks("C:\x\fake.xlsx")), _
        "A fake source inside a string literal must not count as usage."
    AssertEqual "", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "=[a.xlsx]Sheet1!A1", OneBasedLinks("C:\one\a.xlsx", "C:\two\a.xlsx")), _
        "A pathless reference with an ambiguous file name must not match."
    AssertEqual "1,2", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "=[a.xlsx]Sheet1!A1+[a.xlsx]Sheet1!B1+'C:\x\[b.xlsx]S'!A1", _
        OneBasedLinks("C:\one\a.xlsx", "C:\x\b.xlsx")), _
        "A pathless unique file name must match, counted once per location and link."
    AssertEqual "2", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "=[2]Sheet1!A1+'[2]Sheet 1'!B1", OneBasedLinks("C:\x\a.xlsx", "C:\x\b.xlsx")), _
        "An [n] index reference must match by index."
    AssertEqual "", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "=Table1[2]+Table1[[#Headers],[1]]", OneBasedLinks("C:\x\a.xlsx", "C:\x\b.xlsx")), _
        "Numeric column names in structured references must not be link indexes."
    AssertEqual "1", modEmissionReportCore.MatchFormulaLinkIndexesForTest( _
        "='https://host/dir/[c d.xlsx]S'!A1", OneBasedLinks("https://host/dir/c%20d.xlsx")), _
        "URL sources must match by normalized full path."

    ' 新源校验：候选为当前链接加新源
    AssertTrue modEmissionReportCore.FormulaReferencesSourceForTest( _
        "=[selected.xlsx]Sheet1!A1", Empty, "C:\new\selected.xlsx"), _
        "With no other same-named link, a pathless reference must match the new source."
    AssertTrue Not modEmissionReportCore.FormulaReferencesSourceForTest( _
        "=[selected.xlsx]Sheet1!A1", OneBasedLinks("C:\old\selected.xlsx"), _
        "C:\new\selected.xlsx"), _
        "With a same-named old link, a pathless reference must not match the new source."
    AssertTrue modEmissionReportCore.FormulaReferencesSourceForTest( _
        "='C:\new\[selected.xlsx]Sheet1'!A1", OneBasedLinks("C:\old\selected.xlsx"), _
        "C:\new\selected.xlsx"), _
        "A reference with a path must match the new source by full path."
    AssertTrue Not modEmissionReportCore.FormulaReferencesSourceForTest( _
        "='C:\old\[selected.xlsx]Sheet1'!A1", OneBasedLinks("C:\old\selected.xlsx"), _
        "C:\new\selected.xlsx"), _
        "A same-named reference in the old folder must not count as the new source."

    RunExternalWorkbookSourceParsingSelfTests = "PASS"
    Exit Function
Failed:
    RunExternalWorkbookSourceParsingSelfTests = "FAIL: " & Err.Description
End Function

' 按 LinkSources 的约定构造从 1 开始的链接数组
Private Function OneBasedLinks(ParamArray linkItems() As Variant) As Variant
    Dim links() As String
    Dim i As Long

    ReDim links(1 To UBound(linkItems) + 1)
    For i = 0 To UBound(linkItems)
        links(i + 1) = CStr(linkItems(i))
    Next i
    OneBasedLinks = links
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

Private Sub AssertEnergyParameterFlaggedMissing( _
    ByVal parameterSheet As Worksheet, _
    ByVal keyHexUnits As String, _
    ByVal messageText As String, _
    Optional ByVal expectReason As Boolean = True)

    Dim mapped As Boolean
    Dim issueText As String
    Dim valueText As String
    Dim reasonReported As Boolean

    valueText = modEnergyParameterExport.ResolveEnergyParameterForExport( _
        modEmissionReportCore.DecodeUnicodeText(keyHexUnits), _
        parameterSheet, mapped, issueText)
    AssertTrue mapped, messageText & " (label must stay mapped)"
    AssertEqual ChrW$(&H2014) & ChrW$(&H2014), valueText, messageText
    reasonReported = (Len(issueText) > 0)
    AssertTrue reasonReported = expectReason, _
        messageText & " (reason presence must match; got: " & issueText & ")"
End Sub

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

    ' 2026-09-17 第三轮：文本日期分支的固定日期用例。文本单元格一律先设 "@"，
    ' 避免 Excel 在赋值时把日期写法自动转成真实日期序列而绕过文本解析。
    recordSheet.Range("D5:D14").Value2 = recordSheet.Range("D2").Value2
    recordSheet.Range("R5").NumberFormat = "@"
    recordSheet.Range("R5").Value2 = "9/17/2020"
    recordSheet.Range("R6").NumberFormat = "@"
    recordSheet.Range("R6").Value2 = "3/4/2020"
    recordSheet.Range("R7").NumberFormat = "@"
    recordSheet.Range("R7").Value2 = "2020-09"
    recordSheet.Range("R8").NumberFormat = "@"
    recordSheet.Range("R8").Value2 = "2020.09"

    ' 2026-09-18 审查修复（P0 年份窗上界）：9999-08-19 是合法日期且远在未来，
    ' 两条真实路径都必须拒绝它——真实日期序列走 vbDate 短路（R9），
    ' ISO 文本走 ExtractDatesFromText 的 ISO 正则（R10）。放行会让设备被判为
    ' 「在有效期内」，该校准有效期检查被静默绕过。
    recordSheet.Range("R9").Value = DateSerial(9999, 8, 19)
    recordSheet.Range("R9").NumberFormat = "yyyy-mm-dd"
    recordSheet.Range("R10").NumberFormat = "@"
    recordSheet.Range("R10").Value2 = "9999-08-19"

    ' 2026-09-19 第四轮审查修复（计划 §5.3）：拒绝原因分类的固定夹具。
    ' R11/R12 是两种写法的非法日期（命中日期形态但月、日非法）——必须都归
    ' PARSE_FAILED；R13/R14 是普通文本与纯数字文本——必须都归
    ' NO_DATE_SEMANTIC，维持静默。中文写法只补「失败原因可见性」，
    ' 不进入正式接受集合。
    recordSheet.Range("R11").NumberFormat = "@"
    recordSheet.Range("R11").Value2 = "2026-13-45"
    recordSheet.Range("R12").NumberFormat = "@"
    recordSheet.Range("R12").Value2 = _
        "2026" & ChrW$(&H5E74) & "13" & ChrW$(&H6708) & "45" & ChrW$(&H65E5)
    recordSheet.Range("R13").NumberFormat = "@"
    recordSheet.Range("R13").Value2 = _
        ChrW$(&H5E95) & ChrW$(&H76D8) & ChrW$(&H6D4B) & ChrW$(&H529F) & ChrW$(&H673A)
    recordSheet.Range("R14").NumberFormat = "@"
    recordSheet.Range("R14").Value2 = "3"

    ' 2026-09-19 收尾（议题 03）：日期形态必须是独立词元，不能从标准号、设备编号里
    ' 切出一段当日期。ISO 正则非锚定，"GB18352.6-2016" 会被切出 8352.6-20（年份越窗）、
    ' "SN-2024-12-3456" 切出 2024-12-34（日非法）、"SN-2026-05-01" 更糟——切出的
    ' 2026-05-01 落在年份窗内，会被当成有效期接受，静默参与校准判断。
    ' R18/R19 是必须保住的既有接受写法：中文前缀 + 真日期、连字符连接的两个日期。
    ' 锚定只该挡住「标识符尾巴」，不该把这两种一起静默掉（静默跳过就是漏检）。
    recordSheet.Range("D15:D19").Value2 = recordSheet.Range("D2").Value2
    recordSheet.Range("R15").NumberFormat = "@"
    recordSheet.Range("R15").Value2 = "GB18352.6-2016"
    recordSheet.Range("R16").NumberFormat = "@"
    recordSheet.Range("R16").Value2 = "SN-2024-12-3456"
    recordSheet.Range("R17").NumberFormat = "@"
    recordSheet.Range("R17").Value2 = "SN-2026-05-01"
    recordSheet.Range("R18").NumberFormat = "@"
    recordSheet.Range("R18").Value2 = ChrW$(&H6709) & ChrW$(&H6548) & _
        ChrW$(&H671F) & ChrW$(&H81F3) & "2026-08-19"
    recordSheet.Range("R19").NumberFormat = "@"
    recordSheet.Range("R19").Value2 = "2026-08-19-2029-08-18"

    ' 2026-09-19 收尾（议题 03）：设备名是 CONTEXT.md「记录单设备校准有效期检查」的
    ' 独立条件，判定顺序必须在「在写日期但写错了」之前。R20、R21 都不填设备名
    ' （D 列留空），一个填非法日期、一个填年份越窗的日期：修复前 R20 走成
    ' PARSE_FAILED（扫描侧据此出提示行）、R21 走成 NO_EQUIPMENT_NAME（静默），
    ' 同一类行两种可见性。
    recordSheet.Range("R20").NumberFormat = "@"
    recordSheet.Range("R20").Value2 = "2026-13-45"
    recordSheet.Range("R21").NumberFormat = "@"
    recordSheet.Range("R21").Value2 = "9999-08-19"

    ' 2026-09-20 审查修复（议题 02）：词元锚定必须左右严格镜像。上一轮只挡了
    ' 「标识符 + 分隔符 + 日期形态」的尾巴（R17 的 SN-2026-05-01），镜像的
    ' 「日期形态 + 分隔符 + 标识符」没有被挡住。R22 正是这种写法：CONTEXT.md
    ' 「RDE 试验设备前缀规则」记载记录单「编号」列按「主机编号-部件代码」填写，
    ' 部件代码是 2 到 3 个英文字母（如 VMJ9GFUB-GS），同样的写法落在有效期列
    ' 就是「2026-05-01-GS」。ISO 正则非锚定，会从它身上切出 2026-05-01——落在
    ' 年份窗内，于是被静默接受为有效期、参与校准判断（比报错更危险）。
    ' 与 R15/R16/R17 一样要补齐 D 列设备名，否则会落进「无设备名」分类，
    ' 观察到的就不是锚定本身。
    recordSheet.Range("D22").Value2 = recordSheet.Range("D2").Value2
    recordSheet.Range("R22").NumberFormat = "@"
    recordSheet.Range("R22").Value2 = "2026-05-01-GS"

    Set CreateCalibrationExpiryFixture = workbook
End Function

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
