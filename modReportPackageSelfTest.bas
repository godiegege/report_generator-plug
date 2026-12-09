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
    Dim realOfficeState As Object
    Dim mockOfficeState As Object
    Dim mockRestoreFailure As String
    Dim packageTestResult As Object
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
    AssertEqual "PASS", RunPhotoReplacementSelfTests(), _
        "Photo replacements must preserve the selected mode and retain old images on failure."
    AssertEqual "PASS", RunCustomLinksWarningFlowSelfTests(), _
        "Custom-links warning classification and confirmation flow must not cancel clean runs or double-run."

    AssertTrue Not modEmissionReportCore.IsZeroPdfOutputUnexpected( _
        fixtureWorkbook, 0), _
        "Zero PDFs must be valid when no formal reports are configured."
    AssertEqual "PASS", modEmissionReportCore.RunReportProofreadingCacheSelfTests(), _
        "Proofreading cache scope and invalidation checks must pass."
    AssertEqual "PASS", modEmissionReportCore.RunMultiVehicleReportSelfTests(), _
        "Multi-vehicle slot reading and per-vehicle proofreading checks must pass."
    AssertEqual "PASS", modEmissionReportCore.RunMultiVehicleDeviceExpirySelfTests(), _
        "Multi-vehicle device expiry checks must pass."
    AssertEqual "PASS", modEmissionReportCore.RunCopCompatibilitySelfTests(), _
        "COP template compatibility checks must pass."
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

    Set realOfficeState = modOfficeSafety.CaptureExcelState()
    Set mockOfficeState = modOfficeSafety.CaptureExcelState()
    mockOfficeState("Calculation") = "INVALID"
    mockRestoreFailure = vbNullString
    On Error Resume Next
    Err.Clear
    modOfficeSafety.RestoreExcelState mockOfficeState
    If Err.Number <> 0 Then mockRestoreFailure = Err.Description
    modOfficeSafety.RestoreExcelState realOfficeState
    Err.Clear
    On Error GoTo TestFailed

    AssertTrue mockRestoreFailure <> vbNullString, _
        "Corrupted office state must cause RestoreExcelState to report a restore failure."

    AssertEqual "PASS", RunReportPackageRecoverySeamSelfTests(), _
        "ExecuteReportPackage must record recovery failures cleanly across terminal paths."

    Set packageTestResult = modReportPackage.ExecuteReportPackage(fixtureWorkbook, "BATCH")
    AssertEqual "BLOCKED", CStr(packageTestResult("Status")), _
        "Batch execution on an unsaved workbook must return BLOCKED."
    AssertEqual "WORKBOOK_NOT_SAVED", CStr(packageTestResult("ProblemCode")), _
        "Unsaved batch execution must expose WORKBOOK_NOT_SAVED."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        fixtureWorkbook, CStr(packageTestResult("BatchId")), "BLOCKED"), _
        "Batch execution on an unsaved workbook must append a BLOCKED log row."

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
    AssertEqual "1", _
        modEnergyParameterExport.NormalizeTirePressureForExport("1000 kPa"), _
        "Integer MPa values must not end with a trailing decimal point."
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "A blank tire pressure must be written as red dash without blocking.", False
    energyParameterWorkbook.Worksheets(1).Range("H24").Value2 = "/"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "A slash placeholder must be treated as blank and written as red dash.", False
    energyParameterWorkbook.Worksheets(1).Range("H24").Value2 = ChrW$(&H3000)
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "Fullwidth whitespace must be treated as blank and written as red dash.", False
    energyParameterWorkbook.Worksheets(1).Range("H24").Value2 = "abc"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        "abc", _
        "An unrecognised tire pressure must preserve original text in red without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H24").Value2 = "1,280kPa"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", _
        "1,280kPa", _
        "Ambiguous comma-separated tire pressure must preserve original text in red."
    energyParameterWorkbook.Worksheets(1).Range("V92").ClearContents
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "Blank catalyst size must be flagged as red dash instead of default shape.", False
    energyParameterWorkbook.Worksheets(1).Range("H101").Value2 = "118*120/1310"
    energyParameterWorkbook.Worksheets(1).Range("V101").ClearContents
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9897,7C92,6355,96C6,5668,7684,5C3A,5BF8,0028,006D,006D,0029,3001,5F62,72B6", _
        "118*120" & ChrW$(&HFF1B) & ChrW$(&H2014) & ChrW$(&H2014), _
        "Partial GPF size/shape must preserve filled size and highlight red."
    energyParameterWorkbook.Worksheets(1).Range("H122").Value2 = "251/300"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F," & _
        "8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069," & _
        "006E,002F,004E,00B7,006D,0029", _
        "67/13000" & ChrW$(&HFF1B) & "251/300", _
        "An incomplete rated motor combination must preserve original text in red."
    energyParameterWorkbook.Worksheets(1).Range("H123").Value2 = "67/"
    energyParameterWorkbook.Worksheets(1).Range("H122").Value2 = "251"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,989D,5B9A,529F,7387,002F," & _
        "8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069," & _
        "006E,002F,004E,00B7,006D,0029", _
        "67/" & ChrW$(&HFF1B) & "251", _
        "Trailing-slash rated motor value must preserve original text in red."
    energyParameterWorkbook.Worksheets(1).Range("V122").Value2 = "160/-"
    energyParameterWorkbook.Worksheets(1).Range("V123").Value2 = "18000/18000"
    energyParameterWorkbook.Worksheets(1).Range("H122").Value2 = "251/300"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,5CF0,503C,529F,7387,002F," & _
        "8F6C,901F,002F,8F6C,77E9,0028,006B,0057,002F,0072,002F,006D,0069," & _
        "006E,002F,004E,00B7,006D,0029", _
        "160/18000/251" & ChrW$(&HFF1B) & ChrW$(&H2014) & ChrW$(&H2014) & "/18000/300", _
        "Incomplete peak motor sub-part must preserve combined text in red."
    energyParameterWorkbook.Worksheets(1).Range("O137").Value2 = _
        "1.B" & ChrW$(&HFF1A) & "abc"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570", _
        "f0=90.75 (N),f1=1.B" & ChrW$(&HFF1A) & "abc (N/(km/h)),f2=0.0266 (N/(km/h)^2)", _
        "Invalid road load coefficient must preserve original token in red."
    energyParameterWorkbook.Worksheets(1).Range("A137").ClearContents
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "A missing road load row must be flagged as red dash without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H14").Formula = "=NA()"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "8F66,8F86,7C7B,578B", _
        "#N/A", _
        "An error-valued parameter cell must preserve #N/A in red without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H14").Value2 = "#REF!"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "8F66,8F86,7C7B,578B", _
        "#REF!", _
        "A pasted error literal must preserve #REF! in red without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H21").Value2 = "-100"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "6574,8F66,6574,5907,8D28,91CF,0028,006B,0067,0029", _
        "-100", _
        "A negative mass must preserve original text in red without blocking."
    energyParameterWorkbook.Worksheets(1).Range("H34").Value2 = "0"
    AssertEnergyParameterValid energyParameterWorkbook.Worksheets(1), _
        "6C14,7F38,6570", "0", _
        "Zero cylinders on a pure electric vehicle must be accepted as valid."
    energyParameterWorkbook.Worksheets(1).Range("H89").Value2 = "0"
    AssertEnergyParameterValid energyParameterWorkbook.Worksheets(1), _
        "50AC,5316,8F6C,5316,5668,88C5,8F66,6570,91CF,0028,4E2A,0029", "0", _
        "Zero catalytic converters on a pure electric vehicle must be accepted as valid."
    energyParameterWorkbook.Worksheets(1).Range("H115").Value2 = "0/NCM"
    AssertEnergyParameterValid energyParameterWorkbook.Worksheets(1), _
        "50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF", "0", _
        "Zero battery cells on an ICE vehicle must be accepted as valid."
    energyParameterWorkbook.Worksheets(1).Range("V25").Value2 = "0"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "5EA7,6905,6392,6570", "0", _
        "Zero seat rows must still be flagged as an invalid count."
    energyParameterWorkbook.Worksheets(1).Range("H21").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("65E0")
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "6574,8F66,6574,5907,8D28,91CF,0028,006B,0067,0029", _
        modEmissionReportCore.DecodeUnicodeText("65E0"), _
        "Curb mass filled with '无' must be flagged red instead of silently passing."
    energyParameterWorkbook.Worksheets(1).Range("V25").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("4E0D,9002,7528")
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "5EA7,6905,6392,6570", _
        modEmissionReportCore.DecodeUnicodeText("4E0D,9002,7528"), _
        "Seat rows filled with '不适用' must be flagged red instead of silently passing."
    AssertEnergyParameterValid energyParameterWorkbook.Worksheets(1), _
        "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,578B,53F7", "ATDM08", _
        "Motor model must resolve by label on shifted 19753-2024 parameter sheets."
    AssertEnergyParameterValid energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", "1", _
        "Motor install count must resolve from the labeled motor model row."
    energyParameterWorkbook.Worksheets(1).Range("H121").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("65E0")
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", _
        modEmissionReportCore.DecodeUnicodeText("65E0"), _
        "Motor count derived from '无' must be flagged red instead of passing or counting 1."
    energyParameterWorkbook.Worksheets(1).Range("H121").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("65E0") & "/" & _
        modEmissionReportCore.DecodeUnicodeText("65E0")
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", _
        modEmissionReportCore.DecodeUnicodeText("65E0") & "/" & _
        modEmissionReportCore.DecodeUnicodeText("65E0"), _
        "Motor count derived from '无/无' must be flagged red instead of counting 2."
    energyParameterWorkbook.Worksheets(1).Range("H121").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", "N/A", _
        "Motor count derived from 'N/A' must be flagged red instead of splitting into 2."
    energyParameterWorkbook.Worksheets(1).Range("H27").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "53D8,901F,5668,578B,5F0F", "N/A", _
        "Gearbox type 'N/A' must be flagged red instead of splitting into 'N'."
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "53D8,901F,5668,6863,4F4D,6570", "N/A", _
        "Gearbox gears 'N/A' must be flagged red instead of splitting into 'A'."
    energyParameterWorkbook.Worksheets(1).Range("V92").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", "N/A", _
        "Catalyst size/shape 'N/A' must be flagged red instead of outputting 'N；圆柱形'."
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029", "N/A", _
        "Catalyst volume 'N/A' must preserve N/A in red."
    energyParameterWorkbook.Worksheets(1).Range("H115").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7", "N/A", _
        "Battery cell model 'N/A' must be flagged red instead of splitting into 'A'."
    energyParameterWorkbook.Worksheets(1).Range("H21").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "6574,8F66,6574,5907,8D28,91CF,0028,006B,0067,0029", "N/A", _
        "Numeric parameter 'N/A' must preserve N/A in red instead of rewriting to dash."
    energyParameterWorkbook.Worksheets(1).Range("H24").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029", "N/A", _
        "Tire pressure 'N/A' must preserve N/A in red instead of rewriting to dash."
    energyParameterWorkbook.Worksheets(1).Range("H115").Value2 = "abc/NCM"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF", "abc/NCM", _
        "Invalid battery cell count must preserve the full cell value in red."
    energyParameterWorkbook.Worksheets(1).Range("H117").Value2 = "abc/3.2"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029", "abc/3.2", _
        "Invalid cell nominal voltage must preserve the full cell value in red."
    energyParameterWorkbook.Worksheets(1).Range("V92").Value2 = "118*120/abc"
    AssertEnergyParameterFlaggedRed energyParameterWorkbook.Worksheets(1), _
        "50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029", "118*120/abc", _
        "Invalid catalyst volume must preserve the full cell value in red."
    VerifyEnergyParameterMultiCatalystAndHybridLayout energyParameterWorkbook.Worksheets(1)
    AssertTrue modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.1"), _
        "Low-temp road load formula '=H137*1.1' must be preserved."
    AssertTrue modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=ROUND(1.1 * H137, 2)"), _
        "Low-temp road load formula '=ROUND(1.1 * H137, 2)' must be preserved."
    AssertTrue modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.10"), _
        "Low-temp road load formula '=H137*1.10' must be preserved."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.15"), _
        "Formula '=H137*1.15' must not be misidentified as a 1.1x low-temp formula."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=21.1*H137"), _
        "Formula '=21.1*H137' must not be misidentified as a 1.1x low-temp formula."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.105"), _
        "Formula '=H137*1.105' must not be misidentified as a 1.1x low-temp formula."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.1E2"), _
        "Formula '=H137*1.1E2' must not be misidentified as a 1.1x low-temp formula."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.1%"), _
        "Formula '=H137*1.1%' must not be misidentified as a 1.1x low-temp formula."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=H137*1.1^2"), _
        "Formula '=H137*1.1^2' must not be misidentified as a 1.1x low-temp formula."
    AssertTrue Not modEmissionReportCore.ShouldPreserveLowTempRoadLoadFormulaText("=Factor1.1*H137"), _
        "Formula '=Factor1.1*H137' must not be misidentified as a 1.1x low-temp formula."
    VerifyEnergyParameterWordExportRedHighlight energyParameterWorkbook.Worksheets(1)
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
    validationWorkbook.Worksheets("Report").Range("B1").Value2 = _
        "ls5-a2dme5ta200024" & ChrW$(&H00A0)
    Set validationIssues = modReportValidation.ValidateRecordReportConsistency( _
        validationWorkbook, "Report", "R-001")
    AssertEqual "0", CStr(validationIssues.Count), _
        "VIN values carrying U+00A0 must match in record-report consistency checks. " & _
        DescribeIssues(validationIssues)
    validationWorkbook.Worksheets("Report").Range("B1").Value2 = "ls5-a2dme5ta200024"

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

    VerifySameCategoryRecordSectionsAndPackageSafety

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
    modOfficeSafety.EndForcedRestoreFailureFixture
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

Private Sub AssertEnergyParameterFlaggedRed( _
    ByVal parameterSheet As Worksheet, _
    ByVal keyHexUnits As String, _
    ByVal expectedValueText As String, _
    ByVal messageText As String, _
    Optional ByVal expectReason As Boolean = True)

    Dim mapped As Boolean
    Dim issueText As String
    Dim highlightRed As Boolean
    Dim valueText As String
    Dim reasonReported As Boolean

    valueText = modEnergyParameterExport.ResolveEnergyParameterForExport( _
        modEmissionReportCore.DecodeUnicodeText(keyHexUnits), _
        parameterSheet, mapped, issueText, highlightRed)
    AssertTrue mapped, messageText & " (label must stay mapped)"
    AssertTrue highlightRed, messageText & " (must be highlighted in red)"
    AssertEqual expectedValueText, valueText, messageText
    reasonReported = (Len(issueText) > 0)
    AssertTrue reasonReported = expectReason, _
        messageText & " (reason presence must match; got: " & issueText & ")"
End Sub

Private Sub AssertEnergyParameterValid( _
    ByVal parameterSheet As Worksheet, _
    ByVal keyHexUnits As String, _
    ByVal expectedValueText As String, _
    ByVal messageText As String)

    Dim mapped As Boolean
    Dim issueText As String
    Dim highlightRed As Boolean
    Dim valueText As String

    valueText = modEnergyParameterExport.ResolveEnergyParameterForExport( _
        modEmissionReportCore.DecodeUnicodeText(keyHexUnits), _
        parameterSheet, mapped, issueText, highlightRed)
    AssertTrue mapped, messageText & " (label must stay mapped)"
    AssertTrue Not highlightRed, messageText & " (must not be highlighted in red)"
    AssertEqual vbNullString, issueText, messageText & " (must have no issue reason)"
    AssertEqual expectedValueText, valueText, messageText
End Sub

Private Sub VerifyEnergyParameterMultiCatalystAndHybridLayout( _
    ByVal parameterSheet As Worksheet)

    Dim wb As Workbook
    Dim ws As Worksheet

    ' P0-1: V88 (shell type) vs V89 (precious metal) must not collide.
    parameterSheet.Range("V88").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("585E,5165,5F0F")
    parameterSheet.Range("V89").Value2 = "1.5956,0.3049:1.1586:0.1321"
    AssertEnergyParameterValid parameterSheet, _
        "50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F", _
        modEmissionReportCore.DecodeUnicodeText("585E,5165,5F0F"), _
        "Catalyst shell type must read V88 instead of precious-metal cell V89."
    AssertEnergyParameterValid parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,548C,6BD4,4F8B", _
        "1.5956,0.3049:1.1586:0.1321", _
        "Catalyst precious-metal content must continue reading V89."

    ' P0-2: Multi-catalyst size/volume with SCR/ASC slash prefix and malformed cases.
    parameterSheet.Range("V92").Value2 = _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127/2063.0," & _
        "SCR/ASC:" & ChrW$(&H3A6) & "190.5" & ChrW$(&HD7) & "152.4/4343.7"
    AssertEnergyParameterValid parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127," & _
        "SCR/ASC:" & ChrW$(&H3A6) & "190.5" & ChrW$(&HD7) & "152.4" & _
        ChrW$(&HFF1B) & modEmissionReportCore.DecodeUnicodeText("5706,67F1,5F62"), _
        "Multi-catalyst size/shape must preserve both DOC and SCR/ASC dimensions."
    AssertEnergyParameterValid parameterSheet, _
        "50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029", _
        "DOC:2063.0,SCR/ASC:4343.7", _
        "Multi-catalyst volume must preserve both DOC and SCR/ASC volumes."
    parameterSheet.Range("V92").Value2 = _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127," & _
        "SCR/ASC:" & ChrW$(&H3A6) & "190.5" & ChrW$(&HD7) & "152.4"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,7684,8F7D,4F53,4F53,79EF,0028,006D,004C,0029", _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127," & _
        "SCR/ASC:" & ChrW$(&H3A6) & "190.5" & ChrW$(&HD7) & "152.4", _
        "Multi-catalyst entry missing /volume must not misparse SCR/ASC slash as volume."
    parameterSheet.Range("V92").Value2 = "DOC:N/A"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        "DOC:N/A", _
        "Prefixed DOC:N/A size/shape must preserve original text in red instead of DOC:N."
    parameterSheet.Range("V92").Value2 = _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127/2063.0,SCR/ASC:N/A"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127/2063.0,SCR/ASC:N/A", _
        "Prefixed SCR/ASC:N/A in multi-catalyst size/shape must preserve original text in red."
    parameterSheet.Range("V92").Value2 = _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127/2063.0,SCR/ASC"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        "DOC:" & ChrW$(&H3A6) & "143.81" & ChrW$(&HD7) & "127/2063.0,SCR/ASC", _
        "Unprefixed SCR/ASC missing :size/volume must be flagged red instead of outputting SCR."
    parameterSheet.Range("V92").Value2 = ":100*120/2063.0"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        ":100*120/2063.0", _
        "Empty colon prefix in size/volume must be flagged red."
    parameterSheet.Range("V92").Value2 = "DOC:100*120/2063.0/999"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,8F7D,4F53,5C3A,5BF8,3001,5F62,72B6", _
        "DOC:100*120/2063.0/999", _
        "Extra slash in catalyst size/volume body must be flagged red."

    ' P1-1: Multi-catalyst distance mm prose, invalid mm edge cases, and dual road-load coefficients.
    parameterSheet.Range("H92").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "589E,538B,5668,51FA,53E3,5230,0044,004F,0043,8DDD,79BB,7EA6,0039,0033,002E,0036,006D,006D,002C," & _
            "589E,538B,5668,51FA,53E3,5230,0053,0043,0052,8DDD,79BB,7EA6,0031,0034,0034,0037,002E,0031,006D,006D")
    AssertEnergyParameterValid parameterSheet, _
        "50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
        "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029", _
        "93.6,1447.1", _
        "Multi-catalyst distance prose must extract all mm distances."
    parameterSheet.Range("H92").Value2 = "DOC:93.6mm,SCR/ASC:1447.1mm"
    AssertEnergyParameterValid parameterSheet, _
        "50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
        "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029", _
        "DOC:93.6,SCR/ASC:1447.1", _
        "Labeled multi-catalyst distance text must preserve component prefixes."
    parameterSheet.Range("H92").Value2 = "1,200mm"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
        "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029", _
        "1,200mm", _
        "Thousands-comma distance 1,200mm must be flagged red instead of truncating to 200."
    parameterSheet.Range("H92").Value2 = "-50mm"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
        "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029", _
        "-50mm", _
        "Negative distance must be flagged red."
    parameterSheet.Range("H92").Value2 = "17.1cm"
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
        "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029", _
        "17.1cm", _
        "Non-mm unit (cm) must be flagged red."
    parameterSheet.Range("H92").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("8DDD,79BB,0031,0030,0030,006D,006D,5230,0032,0030,0030,006D,006D")
    AssertEnergyParameterFlaggedRed parameterSheet, _
        "50AC,5316,8F6C,5316,5668,5B89,88C5,4F4D,7F6E," & _
        "8DDD,589E,538B,5668,51FA,53E3,8DDD,79BB,0028,006D,006D,0029", _
        modEmissionReportCore.DecodeUnicodeText("8DDD,79BB,0031,0030,0030,006D,006D,5230,0032,0030,0030,006D,006D"), _
        "Ambiguous single-clause multi-mm range prose must be flagged red."

    ' P0-3 & P1-1: Shifted 19753-2024 hybrid rows and dual road-load A/B/C.
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = ChrW$(&H53C2) & ChrW$(&H6570)
    ws.Range("B114").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,7C7B,578B")
    ws.Range("H114").Value2 = "REESS-TypeA"
    ws.Range("O114").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "50A8,80FD,88C5,7F6E,51B7,5374,578B,5F0F")
    ws.Range("V114").Value2 = "Liquid"
    ws.Range("B115").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "80FD,91CF,50A8,5B58,88C5,7F6E,751F,4EA7,5382")
    ws.Range("H115").Value2 = "SVOLT"
    ws.Range("O115").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,79CD,7C7B")
    ws.Range("V115").Value2 = "NCM"
    ws.Range("B116").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,5355,4F53,6570,76EE,002F,578B,53F7")
    ws.Range("H116").Value2 = "96/CE086D2LA"
    ws.Range("O116").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,5BB9,91CF,FF08,0041,0068,FF09")
    ws.Range("V116").Value2 = "10.4"
    ws.Range("B117").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,603B,7535,538B,FF08,0056,FF09")
    ws.Range("H117").Value2 = "350.4"
    ws.Range("B118").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,5355,4F53,7535,538B,002F,7535,5BB9")
    ws.Range("H118").Value2 = "3.65/10.8"
    ws.Range("B121").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "7535,52A8,673A,68B0,578B,53F7")
    ws.Range("H121").Value2 = "TZ220XH009/QT36TZ220001"
    ws.Range("B124").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "9A71,52A8,7535,673A,5B89,88C5,6570,91CF")
    ws.Range("H124").Value2 = "2"
    ws.Range("O124").Value2 = " " & modEmissionReportCore.DecodeUnicodeText( _
        "9A71,52A8,7535,673A,5E03,7F6E,4F4D,7F6E")
    ws.Range("V124").Value2 = "Front+Rear"
    ws.Range("B125").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,578B,53F7,FF08,5305,62EC,8F6F,4EF6,548C,786C,4EF6,FF09")
    ws.Range("H125").Value2 = "EMS-V2"
    ws.Range("O125").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,751F,4EA7,4F01,4E1A")
    ws.Range("V125").Value2 = "UAES"
    ws.Range("B126").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "63A7,5236,5355,5143,0028,0048,0043,0055,0029,0020,578B,53F7")
    ws.Range("H126").Value2 = "HCU-01"
    ws.Range("B127").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "529F,7387,63A7,5236,5668,578B,53F7")
    ws.Range("H127").Value2 = "MCU-01/MCU-02"
    ws.Range("A137").Value2 = modEmissionReportCore.DecodeUnicodeText("9053,8DEF,963B,529B")
    ws.Range("B137").Value2 = modEmissionReportCore.DecodeUnicodeText("56FD,516D")
    ws.Range("H137").Value2 = "A" & ChrW$(&HFF1A) & "255.19/231.19"
    ws.Range("V137").Value2 = "C" & ChrW$(&HFF1A) & "0.06579/0.05679"
    ws.Range("O137").Value2 = "B" & ChrW$(&HFF1A) & "0.8859/1.2829"
    ws.Range("V137").Value2 = "C" & ChrW$(&HFF1A) & "0.06579/0.05679"

    ' Shifted catalyst shell & precious-metal labels off rows 88/89 (P0-1 label-first lookup).
    ws.Range("O90").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F")
    ws.Range("V90").Value2 = "ClamShell"
    ws.Range("O91").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,53CA,8D35,91D1,5C5E,6BD4,4F8B,FF08,0050,0074,003A,0050,0064,003A,0052,0068,FF09")
    ws.Range("V91").Value2 = "2.5g,1:4:0"
    ws.Range("O117").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,5355,4F53,8FDE,63A5,65B9,5F0F")
    ws.Range("V117").Value2 = "1P96S"
    ws.Range("O118").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84C4,7535,6C60,5355,4F53,751F,4EA7,5382")
    ws.Range("V118").Value2 = "SVOLT-Cell"
    ws.Range("O120").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "7535,52A8,673A,578B,5F0F")
    ws.Range("V120").Value2 = "PMSM"
    ws.Range("O121").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "7535,52A8,673A,751F,4EA7,5382")
    ws.Range("V121").Value2 = "HYCET"
    ws.Range("O126").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "63A7,5236,5355,5143,0028,0048,0043,0055,0029,751F,4EA7,5382")
    ws.Range("V126").Value2 = "UAES-HCU"
    ws.Range("O127").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "529F,7387,63A7,5236,5668,751F,4EA7,5382")
    ws.Range("V127").Value2 = "HYCET-MCU"

    AssertEnergyParameterValid ws, "50AC,5316,8F6C,5316,5668,58F3,4F53,7684,578B,5F0F", "ClamShell", _
        "Shifted catalyst shell type label on O90 must override fallback V88."
    AssertEnergyParameterValid ws, "50AC,5316,8F6C,5316,5668,8D35,91D1,5C5E,603B,542B,91CF,0028,0067,0029,548C,6BD4,4F8B", "2.5g,1:4:0", _
        "Shifted precious-metal label on O91 must override fallback V89."
    AssertEnergyParameterValid ws, "7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,7C7B,578B", "REESS-TypeA", _
        "Shifted REESS type row must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,51B7,5374,578B,5F0F", "Liquid", _
        "Shifted REESS cooling row must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,603B,6210,751F,4EA7,4F01,4E1A", "SVOLT", _
        "Shifted REESS manufacturer row B115 must resolve by label."
    AssertEnergyParameterValid ws, "7535,52A8,6C7D,8F66,50A8,80FD,88C5,7F6E,79CD,7C7B", "NCM", _
        "Shifted battery chemistry row O115 must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,5355,4F53,6570,91CF", "96", _
        "Shifted cell count row B116 must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,5355,4F53,578B,53F7", "CE086D2LA", _
        "Shifted cell model row B116 must resolve by label."
    AssertEnergyParameterValid ws, "52A8,529B,84C4,7535,6C60,603B,6210,6807,79F0,5BB9,91CF,0028,0041,0068,0029", "10.4", _
        "Shifted pack capacity row O116 must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,603B,6210,6807,79F0,7535,538B,0028,0056,0029", "350.4", _
        "Shifted pack voltage row B117 must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,7EC4,5408,65B9,5F0F", "1P96S", _
        "Shifted cell connection row O117 must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,5355,4F53,7684,6807,79F0,7535,538B,0028,0056,0029", "3.65", _
        "Shifted cell voltage row B118 without units in label must resolve by label."
    AssertEnergyParameterValid ws, "50A8,80FD,88C5,7F6E,5355,4F53,751F,4EA7,4F01,4E1A", "SVOLT-Cell", _
        "Shifted cell manufacturer row O118 must resolve by label."
    AssertEnergyParameterValid ws, "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,7C7B,578B", "PMSM", _
        "Shifted motor type row O120 must resolve by label."
    AssertEnergyParameterValid ws, "7535,52A8,6C7D,8F66,9A71,52A8,7535,673A,751F,4EA7,4F01,4E1A", "HYCET", _
        "Shifted motor manufacturer row O121 must resolve by label."
    AssertEnergyParameterValid ws, "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", "2", _
        "Dedicated motor install count row B124 must resolve by label."
    AssertEnergyParameterValid ws, "9A71,52A8,7535,673A,5E03,7F6E,4F4D,7F6E", "Front+Rear", _
        "Motor layout position row O124 must resolve by label."
    AssertEnergyParameterValid ws, "8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,578B,53F7,0028,5305,62EC,8F6F,4EF6,548C,786C,4EF6,0029", "EMS-V2", _
        "On-board EMS model row B125 must resolve by label."
    AssertEnergyParameterValid ws, "8F66,8F7D,80FD,6E90,7BA1,7406,7CFB,7EDF,751F,4EA7,4F01,4E1A", "UAES", _
        "On-board EMS manufacturer row O125 must resolve by label."
    AssertEnergyParameterValid ws, "7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,578B,53F7", "HCU-01", _
        "Shifted HCU model row B126 must resolve by label."
    AssertEnergyParameterValid ws, "7535,52A8,6C7D,8F66,6574,8F66,63A7,5236,5668,751F,4EA7,4F01,4E1A", "UAES-HCU", _
        "Shifted HCU manufacturer row O126 must resolve by label."
    AssertEnergyParameterValid ws, "9A71,52A8,7535,673A,63A7,5236,5668,578B,53F7", "MCU-01/MCU-02", _
        "Shifted power controller model row B127 must resolve by label."
    AssertEnergyParameterValid ws, "9A71,52A8,7535,673A,63A7,5236,5668,751F,4EA7,4F01,4E1A", "HYCET-MCU", _
        "Shifted power controller manufacturer row O127 must resolve by label."

    ' Dedicated motor install count edge cases: "0", "/" (must NOT fall back to 电动机械型号), "无", "N/A".
    ws.Range("H124").Value2 = "0"
    AssertEnergyParameterValid ws, "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", "0", _
        "Dedicated motor install count '0' on ICE vehicle must be accepted."
    ws.Range("H121").Value2 = modEmissionReportCore.DecodeUnicodeText("65E0")
    ws.Range("H124").Value2 = "/"
    AssertEnergyParameterFlaggedRed ws, "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "Blank '/' dedicated motor count must report red dash without falling through to motor model '无'.", False
    ws.Range("H121").Value2 = "TZ220XH009"
    AssertEnergyParameterFlaggedRed ws, "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", _
        ChrW$(&H2014) & ChrW$(&H2014), _
        "Blank '/' dedicated motor count must not fabricate '1' from single motor model.", False
    ws.Range("H124").Value2 = modEmissionReportCore.DecodeUnicodeText("65E0")
    AssertEnergyParameterFlaggedRed ws, "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", _
        modEmissionReportCore.DecodeUnicodeText("65E0"), _
        "Dedicated motor count '无' must preserve '无' in red."
    ws.Range("H124").Value2 = "N/A"
    AssertEnergyParameterFlaggedRed ws, "9A71,52A8,7535,673A,5B89,88C5,6570,91CF", "N/A", _
        "Dedicated motor count 'N/A' must preserve 'N/A' in red."

    AssertEnergyParameterValid ws, "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570", _
        "f0=255.19/231.19 (N),f1=0.8859/1.2829 (N/(km/h)),f2=0.06579/0.05679 (N/(km/h)^2)", _
        "Dual-configuration slash-separated road-load coefficients must be formatted cleanly."
    ws.Range("H137").Value2 = "90.75 N"
    ws.Range("O137").Value2 = "0.9956 N/(km/h)"
    ws.Range("V137").Value2 = "0.0266 N/(km/h)^2"
    AssertEnergyParameterValid ws, "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570", _
        "f0=90.75 (N),f1=0.9956 (N/(km/h)),f2=0.0266 (N/(km/h)^2)", _
        "Single road-load values with explicit N/(km/h) units must not split on unit slashes."
    ws.Range("H137").Value2 = "A" & ChrW$(&HFF1A) & "255.19/231.19"
    ws.Range("V137").Value2 = "C" & ChrW$(&HFF1A) & "0.06579/0.05679"

    ws.Range("O137").Value2 = "B" & ChrW$(&HFF1A) & "0.8859"
    AssertEnergyParameterFlaggedRed ws, "8F66,8F86,9053,8DEF,8F7D,8377,7CFB,6570", _
        "f0=255.19/231.19 (N),f1=0.8859 (N/(km/h)),f2=0.06579/0.05679 (N/(km/h)^2)", _
        "Mismatched road-load configuration counts must be flagged red."

    wb.Close SaveChanges:=False
End Sub

Private Sub VerifyEnergyParameterWordExportRedHighlight( _
    ByVal parameterSheet As Worksheet)

    Dim wordApp As Object
    Dim createdWord As Boolean
    Dim oldWordDisplayAlerts As Variant
    Dim wordAlertsCaptured As Boolean
    Dim tplDoc As Object
    Dim outDoc As Object
    Dim tbl As Object
    Dim cc As Object
    Dim ccRange As Object
    Dim fso As Object
    Dim tempFolder As String
    Dim templatePath As String
    Dim outputPath As String
    Dim badTemplatePath As String
    Dim badOutputPath As String
    Dim exportResult As Object
    Dim blockedErrNum As Long
    Dim errNum As Long
    Dim errDesc As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    tempFolder = Environ$("TEMP") & "\ep_word_test_" & _
        Format$(Now, "yyyymmddhhnnss") & "_" & CStr(CLng(Timer * 1000))
    MkDir tempFolder
    templatePath = tempFolder & "\template.docx"
    outputPath = tempFolder & "\output.docx"

    On Error GoTo CleanupFailed
    parameterSheet.Range("H14").Value2 = "M1"
    parameterSheet.Range("V33").Value2 = "NA"
    parameterSheet.Range("O18").Formula = "=NA()"
    parameterSheet.Range("H24").Value2 = "abc"
    parameterSheet.Range("H20").Value2 = "/"

    On Error Resume Next
    Set wordApp = GetObject(, "Word.Application")
    If Not wordApp Is Nothing Then
        Dim probeCount As Long
        probeCount = CLng(wordApp.Documents.Count)
        If Err.Number <> 0 Then Set wordApp = Nothing
    End If
    Err.Clear
    On Error GoTo CleanupFailed

    If wordApp Is Nothing Then
        Set wordApp = CreateObject("Word.Application")
        createdWord = True
        wordApp.Visible = False
    Else
        On Error Resume Next
        oldWordDisplayAlerts = wordApp.DisplayAlerts
        wordAlertsCaptured = (Err.Number = 0)
        Err.Clear
        On Error GoTo CleanupFailed
    End If
    wordApp.DisplayAlerts = 0

    Set tplDoc = wordApp.Documents.Add
    Set tbl = tplDoc.Tables.Add(tplDoc.Range(0, 0), 6, 3)
    tbl.Cell(1, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText("53C2,6570")
    tbl.Cell(1, 2).Range.Text = "Value"
    tbl.Cell(1, 3).Range.Text = modEmissionReportCore.DecodeUnicodeText("5907,6CE8")

    ' Row 2: valid parameter on a cell with pre-existing red placeholder text.
    tbl.Cell(2, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText( _
        "8F66,8F86,7C7B,578B")
    tbl.Cell(2, 2).Range.Text = "OLD_RED"
    tbl.Cell(2, 2).Range.Font.Color = 255

    ' Row 3: formula error (#N/A) on VIN.
    tbl.Cell(3, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText( _
        "6837,8F66,0056,0049,004E,53F7")

    ' Row 4: erroneous tire pressure ("abc") inside a Temporary=True ContentControl.
    tbl.Cell(4, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText( _
        "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029")
    Set ccRange = tbl.Cell(4, 2).Range
    ccRange.End = ccRange.End - 1
    Set cc = tplDoc.ContentControls.Add(1, ccRange)
    cc.Temporary = True

    ' Row 5: blank parameter ("/" -> red dash).
    tbl.Cell(5, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText( _
        "91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029")

    ' Row 6: valid "NA" (Naturally Aspirated) on intake mode must stay "NA" in normal color.
    tbl.Cell(6, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText( _
        "8FDB,6C14,65B9,5F0F")

    tplDoc.SaveAs2 templatePath, 16
    tplDoc.Close False
    Set tplDoc = Nothing

    ' Reuse the live wordApp instance cleanly without Quit->GetObject ROT race.
    Set exportResult = modEnergyParameterExport.ExportEnergyParameterDocument( _
        parameterSheet, templatePath, outputPath, False)

    AssertEqual "2", CStr(exportResult("FilledCount")), _
        "Word export must count valid parameters in FilledCount."
    AssertEqual "2", CStr(exportResult("ErrorCount")), _
        "Word export must count erroneous parameters in ErrorCount."
    AssertEqual "1", CStr(exportResult("MissingCount")), _
        "Word export must count blank parameters in MissingCount."

    Set outDoc = wordApp.Documents.Open(outputPath, False, True, False)
    Set tbl = outDoc.Tables(1)

    AssertEqual "M1", TrimWordCell(tbl.Cell(2, 2)), _
        "Valid parameter must write M1."
    AssertTrue CLng(tbl.Cell(2, 2).Range.Characters(1).Font.Color) <> 255, _
        "Valid parameter must clear stale red font color."

    AssertEqual "#N/A", TrimWordCell(tbl.Cell(3, 2)), _
        "Formula error parameter must preserve #N/A text."
    AssertEqual "255", CStr(CLng(tbl.Cell(3, 2).Range.Characters(1).Font.Color)), _
        "Formula error parameter must be highlighted in red."

    AssertEqual "abc", TrimWordCell(tbl.Cell(4, 2)), _
        "Invalid tire pressure in Temporary ContentControl must preserve abc."
    AssertEqual "255", CStr(CLng(tbl.Cell(4, 2).Range.Characters(1).Font.Color)), _
        "Temporary ContentControl error value must be highlighted in red."
    AssertEqual "1", CStr(CLng(tbl.Cell(4, 2).Range.ContentControls.Count)), _
        "Temporary ContentControl must be preserved intact in the exported Word document."
    AssertTrue CBool(tbl.Cell(4, 2).Range.ContentControls(1).Temporary), _
        "Temporary ContentControl must keep its original Temporary=True flag after export."

    AssertEqual ChrW$(&H2014) & ChrW$(&H2014), TrimWordCell(tbl.Cell(5, 2)), _
        "Slash placeholder parameter must write dash value."
    AssertEqual "255", CStr(CLng(tbl.Cell(5, 2).Range.Characters(1).Font.Color)), _
        "Blank parameter dash must be highlighted in red."

    AssertEqual "NA", TrimWordCell(tbl.Cell(6, 2)), _
        "Naturally aspirated intake mode NA must be preserved."
    AssertTrue CLng(tbl.Cell(6, 2).Range.Characters(1).Font.Color) <> 255, _
        "Naturally aspirated intake mode NA must not be highlighted in red."

    AssertEqual vbNullString, TrimWordCell(tbl.Cell(2, 3)), _
        "Remark third column must not be overwritten with parameter values."

    outDoc.Close False
    Set outDoc = Nothing

    ' Restricted non-text ContentControl (CheckBox = 8) must fail export with 2102 without deleting control or creating output.
    badTemplatePath = tempFolder & "\bad_cc_template.docx"
    badOutputPath = tempFolder & "\bad_cc_output.docx"
    Set tplDoc = wordApp.Documents.Add
    Set tbl = tplDoc.Tables.Add(tplDoc.Range(0, 0), 2, 2)
    tbl.Cell(1, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText("53C2,6570")
    tbl.Cell(1, 2).Range.Text = "Value"
    tbl.Cell(2, 1).Range.Text = modEmissionReportCore.DecodeUnicodeText("8F66,8F86,7C7B,578B")
    Set ccRange = tbl.Cell(2, 2).Range
    ccRange.End = ccRange.End - 1
    Set cc = tplDoc.ContentControls.Add(8, ccRange)
    cc.LockContentControl = True
    tplDoc.SaveAs2 badTemplatePath, 16
    tplDoc.Close False
    Set tplDoc = Nothing

    On Error Resume Next
    Set exportResult = modEnergyParameterExport.ExportEnergyParameterDocument( _
        parameterSheet, badTemplatePath, badOutputPath, False)
    blockedErrNum = Err.Number
    Err.Clear
    On Error GoTo CleanupFailed

    AssertEqual CStr(vbObjectError + 2102), CStr(blockedErrNum), _
        "Unwritable restricted ContentControl must block export with error 2102."
    AssertTrue Not fso.FileExists(badOutputPath), _
        "Blocked Word export must not leave an incomplete output document on disk."

    If createdWord And Not wordApp Is Nothing Then
        wordApp.Quit
    ElseIf wordAlertsCaptured And Not wordApp Is Nothing Then
        wordApp.DisplayAlerts = oldWordDisplayAlerts
    End If
    Set wordApp = Nothing
    createdWord = False

    On Error Resume Next
    fso.DeleteFolder tempFolder, True
    Err.Clear
    On Error GoTo 0
    Exit Sub

CleanupFailed:
    errNum = Err.Number
    errDesc = Err.Description
    On Error GoTo -1
    On Error Resume Next
    If Not tplDoc Is Nothing Then tplDoc.Close False
    If Not outDoc Is Nothing Then outDoc.Close False
    If createdWord And Not wordApp Is Nothing Then
        wordApp.Quit
    ElseIf wordAlertsCaptured And Not wordApp Is Nothing Then
        wordApp.DisplayAlerts = oldWordDisplayAlerts
    End If
    If Not fso Is Nothing Then fso.DeleteFolder tempFolder, True
    On Error GoTo 0
    Err.Raise errNum, "VerifyEnergyParameterWordExportRedHighlight", errDesc
End Sub

Private Function TrimWordCell(ByVal wordCell As Object) As String
    Dim t As String
    t = CStr(wordCell.Range.Text)
    t = Replace(t, Chr$(13), vbNullString)
    t = Replace(t, Chr$(7), vbNullString)
    TrimWordCell = Trim$(t)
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

Public Function RunReportPackageRecoverySeamSelfTests() As String

    Dim fso As Object
    Dim tempDir As String
    Dim templatePath As String
    Dim savedWb As Workbook
    Dim diskCheckWb As Workbook
    Dim proofSheet As Worksheet
    Dim diskCopyPath As String
    Dim request As Object
    Dim pkgResult As Object
    Dim restoreMsg As String
    Dim detailText As String

    On Error GoTo Failed

    Set fso = CreateObject("Scripting.FileSystemObject")
    tempDir = fso.BuildPath(fso.GetSpecialFolder(2), "rp_recovery_" & fso.GetTempName)
    fso.CreateFolder tempDir
    templatePath = fso.BuildPath(tempDir, "template.xlsm")
    Set savedWb = CreateCustomLinksPackageFixture(templatePath)

    ' 1. Completion path with restore failure: artifact recorded first, no duplicate restore message.
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    modOfficeSafety.BeginForcedRestoreFailureFixture
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "BATCH", request)
    modOfficeSafety.EndForcedRestoreFailureFixture

    restoreMsg = CStr(pkgResult("RestoreFailure"))
    detailText = CStr(pkgResult("Detail"))
    AssertEqual "FAILED_RECOVERABLE", CStr(pkgResult("Status")), _
        "Completion-time restore failure must mark the package FAILED_RECOVERABLE."
    AssertTrue InStr(1, CStr(pkgResult("ArtifactSummary")), "PDF_FOLDER=") > 0, _
        "Generated PDF_FOLDER artifact must be recorded before state restoration."
    AssertTrue restoreMsg <> vbNullString, _
        "Completion-time restore failure must expose RestoreFailure."
    AssertEqual "1", CStr(CountSubstringOccurrences(detailText, restoreMsg)), _
        "Completion-time restore failure must appear only once in Detail: " & detailText

    ' 2. Pre-marked BLOCKED path with restore failure: status stays BLOCKED, secondary failure appended,
    '    and unsaved user edits are NOT overwritten on disk.
    savedWb.Worksheets(1).Range("Z99").Value2 = "unsaved_marker"
    AssertTrue Not savedWb.Saved, _
        "Fixture workbook must be dirty before blocked/cancelled persistence checks."
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    modOfficeSafety.BeginForcedRestoreFailureFixture
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "SINGLE", request)
    modOfficeSafety.EndForcedRestoreFailureFixture

    AssertEqual "BLOCKED", CStr(pkgResult("Status")), _
        "Blocked single-report package must remain BLOCKED after restore failure."
    AssertTrue Not savedWb.Saved, _
        "Blocked package must not overwrite unsaved workbook edits on disk."
    AssertTrue InStr(1, CStr(pkgResult("Detail")), CStr(pkgResult("RestoreFailure"))) > 0, _
        "Blocked package Detail must append the secondary restore failure."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        savedWb, CStr(pkgResult("BatchId")), "BLOCKED"), _
        "Blocked package log must retain BLOCKED status with secondary restore failure."

    ' 2b. Pre-capture CANCELLED path preserves caller StatusBar and does not save dirty workbook.
    Application.StatusBar = "CALLER_STATUS_SENTINEL"
    Set request = modReportPackage.CreateReportPackageRequest()
    request("CancelledDetail") = "Caller cancelled before state capture."
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "BATCH", request)
    AssertEqual "CANCELLED", CStr(pkgResult("Status")), _
        "Pre-capture cancellation must mark package CANCELLED."
    AssertEqual "CALLER_STATUS_SENTINEL", CStr(Application.StatusBar), _
        "Pre-capture exit must not clobber caller Application.StatusBar."
    AssertTrue Not savedWb.Saved, _
        "Cancelled batch package must not save dirty workbook to disk."
    Application.StatusBar = False
    savedWb.Worksheets(1).Range("Z99").ClearContents

    ' 3. Custom-links UserCancelled path with restore failure: status stays CANCELLED, restore error recorded.
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("CancelDelivery") = True
    modOfficeSafety.BeginForcedRestoreFailureFixture 1
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "CUSTOM_LINKS", request)
    modOfficeSafety.EndForcedRestoreFailureFixture

    AssertEqual "CANCELLED", CStr(pkgResult("Status")), _
        "Cancelled custom-links package must remain CANCELLED when RestoreExcelState fails."
    AssertTrue CStr(pkgResult("RestoreFailure")) <> vbNullString, _
        "Custom-links cancellation must not swallow RestoreExcelState errors."
    AssertTrue InStr(1, CStr(pkgResult("Detail")), CStr(pkgResult("RestoreFailure"))) > 0, _
        "Cancelled custom-links Detail must include the secondary restore failure."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        savedWb, CStr(pkgResult("BatchId")), "CANCELLED"), _
        "Cancelled custom-links package must log CANCELLED status."

    ' 4. Clean BATCH completion persists COMPLETED to disk.
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "BATCH", request)
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Clean batch package must complete when restore succeeds."
    AssertTrue savedWb.Saved, _
        "Completed batch package must persist its terminal log to disk."

    ' 5. Pre-save runtime failure in BATCH and SINGLE must NOT overwrite unsaved edits on disk.
    savedWb.Worksheets(1).Range("A2").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("62A5,544A,7F16,53F7,FF1A") & "RPT-CRASH-001"
    Set proofSheet = savedWb.Worksheets( _
        modEmissionReportCore.DecodeUnicodeText("62A5,544A,6821,5BF9"))
    savedWb.Worksheets(1).Range("Z99").Value2 = "disk_baseline"
    proofSheet.Protect "lock_proof"
    savedWb.Save

    savedWb.Worksheets(1).Range("Z99").Value2 = "unsaved_dirty_edit"
    AssertTrue Not savedWb.Saved, _
        "Workbook must be dirty before pre-save crash persistence checks."

    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "BATCH", request)
    AssertEqual "FAILED_RECOVERABLE", CStr(pkgResult("Status")), _
        "Pre-save runtime crash in BATCH must mark package FAILED_RECOVERABLE."
    AssertEqual "BATCH_EXECUTION_FAILURE", CStr(pkgResult("ProblemCode")), _
        "Pre-save runtime crash in BATCH must record BATCH_EXECUTION_FAILURE."
    AssertTrue Not savedWb.Saved, _
        "Pre-save BATCH crash must not save dirty user edits to disk."

    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportSheetName") = modEmissionReportCore.DecodeUnicodeText("6392,6C14")
    Set pkgResult = modReportPackage.ExecuteReportPackage(savedWb, "SINGLE", request)
    AssertEqual "FAILED_RECOVERABLE", CStr(pkgResult("Status")), _
        "Pre-save runtime crash in SINGLE must mark package FAILED_RECOVERABLE."
    AssertEqual "SINGLE_EXECUTION_FAILURE", CStr(pkgResult("ProblemCode")), _
        "Pre-save runtime crash in SINGLE must record SINGLE_EXECUTION_FAILURE."
    AssertTrue Not savedWb.Saved, _
        "Pre-save SINGLE crash must not save dirty user edits to disk."

    diskCopyPath = fso.BuildPath(tempDir, "disk_verify.xlsm")
    fso.CopyFile templatePath, diskCopyPath, True
    Set diskCheckWb = modOfficeSafety.OpenWorkbookSafely(diskCopyPath, 0, True)
    AssertEqual "disk_baseline", CStr(diskCheckWb.Worksheets(1).Range("Z99").Value2), _
        "Disk workbook must retain baseline content without unsaved dirty edits."
    diskCheckWb.Close SaveChanges:=False
    Set diskCheckWb = Nothing
    proofSheet.Unprotect "lock_proof"

    RunReportPackageRecoverySeamSelfTests = "PASS"
    GoTo Cleanup

Failed:
    RunReportPackageRecoverySeamSelfTests = "FAIL: " & CStr(Err.Number) & " - " & Err.Description
Cleanup:
    On Error Resume Next
    modOfficeSafety.EndForcedRestoreFailureFixture
    If Not diskCheckWb Is Nothing Then diskCheckWb.Close SaveChanges:=False
    If Not savedWb Is Nothing Then savedWb.Close SaveChanges:=False
    If tempDir <> vbNullString Then
        If fso.FolderExists(tempDir) Then fso.DeleteFolder tempDir, True
    End If
    On Error GoTo 0
End Function

Public Function RunPhotoReplacementSelfTests() As String

    Dim fileSystem As Object
    Dim tempDir As String
    Dim templatePath As String
    Dim imagePath As String
    Dim invalidImagePath As String
    Dim imageNode As Object
    Dim imageStream As Object
    Dim badFileNum As Integer
    Dim templateWb As Workbook
    Dim workingWb As Workbook
    Dim request As Object
    Dim pkgResult As Object
    Dim reportSheetName As String
    Dim photoMapName As String
    Dim workingPath As String

    On Error GoTo Failed
    reportSheetName = modEmissionReportCore.DecodeUnicodeText("6392,6C14")
    photoMapName = modEmissionReportCore.DecodeUnicodeText("7167,7247,63D2,5165,8BBE,7F6E")

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    tempDir = fileSystem.BuildPath(fileSystem.GetSpecialFolder(2), _
        "rp_photos_" & fileSystem.GetTempName)
    fileSystem.CreateFolder tempDir
    imagePath = fileSystem.BuildPath(tempDir, "valid.png")
    invalidImagePath = fileSystem.BuildPath(tempDir, "corrupt.png")
    templatePath = fileSystem.BuildPath(tempDir, "photo_template.xlsm")

    Set imageNode = CreateObject("MSXML2.DOMDocument.6.0").createElement("image")
    imageNode.DataType = "bin.base64"
    imageNode.Text = _
        "iVBORw0KGgoAAAANSUhEUgAAABQAAAAUCAYAAACNiR0NAAAAAXNSR0IArs4c6QAAAARn" & _
        "QU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAAaSURBVDhPY/jPwPCfYRSM" & _
        "glEwCkbBKKAcAACdZQH/EJn4lwAAAABJRU5ErkJggg=="
    Set imageStream = CreateObject("ADODB.Stream")
    imageStream.Type = 1
    imageStream.Open
    imageStream.Write imageNode.nodeTypedValue
    imageStream.SaveToFile imagePath, 2
    imageStream.Close
    Set imageStream = Nothing

    badFileNum = FreeFile
    Open invalidImagePath For Output As #badFileNum
    Print #badFileNum, "not-a-valid-png"
    Close #badFileNum

    Set templateWb = CreateCustomLinksPackageFixture(templatePath)
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("AllowConfirmedWarnings") = True
    request("CloseWorkingWorkbook") = True

    ' 1. Two configured photos produce two images in the delivered working workbook.
    request("ReportBaseName") = "photo_pkg_1"
    ConfigureFixturePhotoRow templateWb.Worksheets(photoMapName), _
        reportSheetName, imagePath, imagePath
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Two configured photos must complete custom-links package: " & CStr(pkgResult("Detail"))
    workingPath = CStr(pkgResult("WorkingPath"))
    AssertEqual "2", CStr(CountDeliveredReportShapes(workingPath, reportSheetName)), _
        "Two configured photos must produce two images."

    ' Carry the two inserted images into the template to test replacement modes & rollback.
    templateWb.Close SaveChanges:=False
    Set templateWb = Nothing
    fileSystem.CopyFile workingPath, templatePath, True
    Set templateWb = modOfficeSafety.OpenWorkbookSafely( _
        templatePath, 0, False, True, False, False)

    ' 2. Right-only replacement leaves exactly one image (regression for singlePhoto flag).
    request("ReportBaseName") = "photo_pkg_2"
    ConfigureFixturePhotoRow templateWb.Worksheets(photoMapName), _
        reportSheetName, vbNullString, imagePath
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Right-only photo replacement must complete custom-links package: " & CStr(pkgResult("Detail"))
    AssertEqual "1", CStr(CountDeliveredReportShapes(CStr(pkgResult("WorkingPath")), reportSheetName)), _
        "A right-only replacement must leave exactly one image."

    ' 3. Left-only replacement leaves exactly one image.
    request("ReportBaseName") = "photo_pkg_3"
    ConfigureFixturePhotoRow templateWb.Worksheets(photoMapName), _
        reportSheetName, imagePath, vbNullString
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Left-only photo replacement must complete custom-links package: " & CStr(pkgResult("Detail"))
    AssertEqual "1", CStr(CountDeliveredReportShapes(CStr(pkgResult("WorkingPath")), reportSheetName)), _
        "A left-only replacement must leave exactly one image."

    ' 4. Restore two photos on disk, then verify in-place replacement failure rolls back
    '    and preserves the exact original two images (with zero leftover staging/backup shapes).
    Dim inPlacePhotoLog As String
    Dim inPlaceErrNum As Long
    Dim origLeftId As Long
    Dim origRightId As Long
    Dim reportWs As Worksheet
    Dim shp As Shape
    Dim failedPkgWorkingPath As String

    request("ReportBaseName") = "photo_pkg_4"
    ConfigureFixturePhotoRow templateWb.Worksheets(photoMapName), _
        reportSheetName, imagePath, imagePath
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Restoring two photos must complete custom-links package: " & CStr(pkgResult("Detail"))
    workingPath = CStr(pkgResult("WorkingPath"))

    Set workingWb = modOfficeSafety.OpenWorkbookSafely( _
        workingPath, 0, False, True, False, False)
    Set reportWs = workingWb.Worksheets(reportSheetName)
    AssertEqual "2", CStr(reportWs.Shapes.Count), _
        "Delivered workbook must start with two auto-generated photos before rollback test."
    origLeftId = reportWs.Shapes("AUTO_VEHICLE_PHOTO_LEFT").ID
    origRightId = reportWs.Shapes("AUTO_VEHICLE_PHOTO_RIGHT").ID

    ConfigureFixturePhotoRow workingWb.Worksheets(photoMapName), _
        reportSheetName, imagePath, invalidImagePath
    On Error Resume Next
    modEmissionReportCore.InsertConfiguredVehiclePhotos workingWb, inPlacePhotoLog
    inPlaceErrNum = Err.Number
    Err.Clear
    On Error GoTo Failed

    AssertTrue inPlaceErrNum <> 0, _
        "In-place replacement with an unreadable second photo must fail instead of succeeding silently."
    AssertEqual "2", CStr(reportWs.Shapes.Count), _
        "In-place replacement failure must preserve exactly two images without staging leftovers."
    AssertEqual CStr(origLeftId), CStr(reportWs.Shapes("AUTO_VEHICLE_PHOTO_LEFT").ID), _
        "In-place replacement failure must keep the original LEFT photo intact."
    AssertEqual CStr(origRightId), CStr(reportWs.Shapes("AUTO_VEHICLE_PHOTO_RIGHT").ID), _
        "In-place replacement failure must keep the original RIGHT photo intact."
    For Each shp In reportWs.Shapes
        AssertTrue Left$(shp.Name, 17) <> "ER88_PHOTO_STAGE_" And _
            Left$(shp.Name, 18) <> "ER88_PHOTO_BACKUP_", _
            "No staging or backup photo shape may remain after rollback: " & shp.Name
        AssertTrue shp.Width > 0, "Preserved photo shape must remain visible/usable."
    Next shp
    workingWb.Close SaveChanges:=False
    Set workingWb = Nothing

    ' 5. End-to-end custom-links run with a failing second photo reports FAILED_RECOVERABLE
    '    plus secondary restore failure and writes no partial working workbook for photo_pkg_5.
    request("ReportBaseName") = "photo_pkg_5"
    ConfigureFixturePhotoRow templateWb.Worksheets(photoMapName), _
        reportSheetName, imagePath, invalidImagePath
    modOfficeSafety.BeginForcedRestoreFailureFixture 1
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    modOfficeSafety.EndForcedRestoreFailureFixture

    AssertEqual "FAILED_RECOVERABLE", CStr(pkgResult("Status")), _
        "An unreadable second photo must fail the package as FAILED_RECOVERABLE."
    AssertEqual "CUSTOM_LINK_EXECUTION_FAILURE", CStr(pkgResult("ProblemCode")), _
        "An unreadable second photo must fail during custom-links execution, not only on restore."
    AssertTrue InStr(1, CStr(pkgResult("Detail")), CStr(vbObjectError + 1417)) > 0, _
        "Custom-links failure Detail must retain the corrupt photo error code: " & CStr(pkgResult("Detail"))
    AssertTrue InStr(1, CStr(pkgResult("Detail")), CStr(pkgResult("RestoreFailure"))) > 0, _
        "Custom-links failure must also retain secondary RestoreExcelState failure."
    failedPkgWorkingPath = fileSystem.BuildPath(tempDir, _
        "photo_pkg_5" & modEmissionReportCore.DecodeUnicodeText( _
            "005F,5DE5,4F5C,7248,002E,0078,006C,0073,006D"))
    AssertTrue Not fileSystem.FileExists(failedPkgWorkingPath), _
        "Failed custom-links photo replacement must not create photo_pkg_5 working workbook."

    RunPhotoReplacementSelfTests = "PASS"
    GoTo Cleanup
Failed:
    RunPhotoReplacementSelfTests = "FAIL: " & CStr(Err.Number) & " - " & Err.Description
Cleanup:
    On Error Resume Next
    modOfficeSafety.EndForcedRestoreFailureFixture
    If Not workingWb Is Nothing Then workingWb.Close SaveChanges:=False
    If Not templateWb Is Nothing Then templateWb.Close SaveChanges:=False
    If Not imageStream Is Nothing Then imageStream.Close
    If tempDir <> vbNullString Then
        If fileSystem.FolderExists(tempDir) Then fileSystem.DeleteFolder tempDir, True
    End If
    On Error GoTo 0
End Function

Private Function CreateCustomLinksPackageFixture(ByVal savePath As String) As Workbook

    Dim fso As Object
    Dim folderPath As String
    Dim sourcePath As String
    Dim sourceSheetName As String
    Dim sourceWb As Workbook
    Dim wb As Workbook
    Dim reportWs As Worksheet
    Dim paramWs As Worksheet
    Dim recordWs As Worksheet
    Dim settingsWs As Worksheet
    Dim linkMapWs As Worksheet
    Dim photoMapWs As Worksheet
    Dim oldAlerts As Boolean

    Set fso = CreateObject("Scripting.FileSystemObject")
    folderPath = fso.GetParentFolderName(savePath)
    sourcePath = fso.BuildPath(folderPath, "link_source.xlsx")

    oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False

    Set sourceWb = Workbooks.Add(xlWBATWorksheet)
    sourceSheetName = sourceWb.Worksheets(1).Name
    sourceWb.Worksheets(1).Range("A1").Value2 = 1
    sourceWb.SaveAs Filename:=sourcePath, FileFormat:=xlOpenXMLWorkbook
    sourceWb.Close SaveChanges:=False
    Set sourceWb = Nothing

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set reportWs = wb.Worksheets(1)
    reportWs.Name = modEmissionReportCore.DecodeUnicodeText("6392,6C14")
    reportWs.Range("A1:I1").Merge
    reportWs.Range("A1").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "9644,5F55,0032,FF1A,68C0,6D4B,7167,7247")
    reportWs.Range("A12").Value2 = " "

    Set paramWs = wb.Worksheets.Add(After:=reportWs)
    paramWs.Name = modEmissionReportCore.DecodeUnicodeText("53C2,6570")
    paramWs.Range("A1").Value2 = modEmissionReportCore.DecodeUnicodeText("9053,8DEF,963B,529B,0020,56FD,516D")
    paramWs.Range("B1").Value2 = "A:100"
    paramWs.Range("C1").Value2 = "B:1.2"
    paramWs.Range("D1").Value2 = "C:0.03"
    paramWs.Range("E1").Formula = "='" & Replace(folderPath, "'", "''") & _
        "\[link_source.xlsx]" & Replace(sourceSheetName, "'", "''") & "'!$A$1"
    paramWs.Visible = xlSheetHidden

    Set recordWs = wb.Worksheets.Add(After:=paramWs)
    recordWs.Name = RecordSheetName()
    recordWs.Range("B1").Value2 = modEmissionReportCore.DecodeUnicodeText("76EE,6807,963B,529B,7CFB,6570")

    Set settingsWs = wb.Worksheets.Add(After:=recordWs)
    settingsWs.Name = modEmissionReportCore.DecodeUnicodeText("81EA,52A8,5316,8BBE,7F6E")
    settingsWs.Range("A13").Value2 = reportWs.Name
    settingsWs.Range("C13").Value2 = modEmissionReportCore.DecodeUnicodeText("662F")
    settingsWs.Range("F13").Value2 = "A2:D6"
    settingsWs.Range("G13").Value2 = "F2:I6"

    Set linkMapWs = wb.Worksheets.Add(After:=settingsWs)
    linkMapWs.Name = modEmissionReportCore.DecodeUnicodeText("94FE,63A5,66FF,6362,8BBE,7F6E")
    linkMapWs.Range("B5").Value2 = modEmissionReportCore.DecodeUnicodeText("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F")
    linkMapWs.Range("C5").Value2 = sourcePath
    linkMapWs.Range("E5").Value2 = modEmissionReportCore.DecodeUnicodeText("4FDD,7559")

    Set photoMapWs = wb.Worksheets.Add(After:=linkMapWs)
    photoMapWs.Name = modEmissionReportCore.DecodeUnicodeText("7167,7247,63D2,5165,8BBE,7F6E")

    wb.SaveAs Filename:=savePath, FileFormat:=xlOpenXMLWorkbookMacroEnabled
    Application.DisplayAlerts = oldAlerts

    Set CreateCustomLinksPackageFixture = wb
End Function

Private Sub ConfigureFixturePhotoRow( _
    ByVal photoMapWs As Worksheet, _
    ByVal reportName As String, _
    ByVal leftPath As String, _
    ByVal rightPath As String)

    photoMapWs.Range("B5").Value2 = reportName
    photoMapWs.Range("C5").Value2 = modEmissionReportCore.DecodeUnicodeText("662F")
    photoMapWs.Range("D5").Value2 = "A2:D6"
    photoMapWs.Range("E5").Value2 = "F2:I6"
    photoMapWs.Range("K5").Value2 = leftPath
    photoMapWs.Range("L5").Value2 = rightPath
End Sub

Private Function CountDeliveredReportShapes( _
    ByVal workbookPath As String, _
    ByVal reportSheetName As String) As Long

    Dim wb As Workbook

    Set wb = modOfficeSafety.OpenWorkbookSafely( _
        workbookPath, 0, True, True, False, False)
    CountDeliveredReportShapes = wb.Worksheets(reportSheetName).Shapes.Count
    wb.Close SaveChanges:=False
End Function

Private Function CountSubstringOccurrences( _
    ByVal sourceText As String, _
    ByVal tokenText As String) As Long

    Dim pos As Long
    Dim count As Long

    If sourceText = vbNullString Or tokenText = vbNullString Then Exit Function
    pos = 1
    Do
        pos = InStr(pos, sourceText, tokenText, vbTextCompare)
        If pos = 0 Then Exit Do
        count = count + 1
        pos = pos + Len(tokenText)
    Loop
    CountSubstringOccurrences = count
End Function

Private Sub AssertEqual( _
    ByVal expectedValue As String, _
    ByVal actualValue As String, _
    ByVal messageText As String)

    If StrComp(expectedValue, actualValue, vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 3402, "modReportPackageSelfTest", _
            messageText & " Expected=" & expectedValue & "; Actual=" & actualValue
    End If
End Sub

Public Function RunCustomLinksWarningFlowSelfTests() As String

    Dim fso As Object
    Dim tempDir As String
    Dim templatePath As String
    Dim templateWb As Workbook
    Dim deliveredWb As Workbook
    Dim preparedWb As Workbook
    Dim checkSheet As Worksheet
    Dim reportSheetName As String
    Dim settingsSheetName As String
    Dim checkSheetName As String
    Dim recordSheetName As String
    Dim request As Object
    Dim pkgResult As Object
    Dim batchId As String
    Dim tempWorkingPath As String
    Dim checkSheetDump As String

    On Error GoTo Failed
    reportSheetName = "RDE"
    settingsSheetName = modEmissionReportCore.DecodeUnicodeText("81EA,52A8,5316,8BBE,7F6E")
    checkSheetName = modEmissionReportCore.DecodeUnicodeText("81EA,52A8,5316,68C0,67E5")
    recordSheetName = modReportPackageSelfTest.RecordSheetName()

    Set fso = CreateObject("Scripting.FileSystemObject")
    tempDir = fso.BuildPath(fso.GetSpecialFolder(2), "rp_cl_warn_" & fso.GetTempName)
    fso.CreateFolder tempDir
    templatePath = fso.BuildPath(tempDir, "clean_template.xlsm")

    Set templateWb = CreateCustomLinksPackageFixture(templatePath)
    templateWb.Worksheets(1).Name = reportSheetName
    templateWb.Worksheets(settingsSheetName).Range("A13").Value2 = reportSheetName
    ' Short marker <= 3 chars is excluded from generation with 0 proofreading warnings.
    templateWb.Worksheets(reportSheetName).Range("B2").Value2 = "1#"
    templateWb.Worksheets(settingsSheetName).Range("D13").Value2 = _
        "'" & reportSheetName & "'!B2"
    templateWb.Save

    ' 1. Zero-warning interactive run completes in a single pass without false warning cancellation.
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "clean_custom_links"
    request("PauseOnPendingWarnings") = True
    request("CloseWorkingWorkbook") = True

    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    batchId = CStr(pkgResult("BatchId"))
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Zero-warning custom-links package must complete without AllowConfirmedWarnings."
    AssertTrue Not (pkgResult.Exists("PendingWarningConfirmation") And _
        CBool(pkgResult("PendingWarningConfirmation"))), _
        "Zero-warning custom-links package must not flag PendingWarningConfirmation."
    AssertTrue Not modReportPackage.ReportPackageLogContains( _
        templateWb, batchId, "CANCELLED"), _
        "Zero-warning custom-links package must not write any CANCELLED row."

    Set deliveredWb = modOfficeSafety.OpenWorkbookSafely( _
        CStr(pkgResult("WorkingPath")), 0, True, True, False, False)
    Set checkSheet = deliveredWb.Worksheets(checkSheetName)
    checkSheetDump = JoinWorksheetColumnText(checkSheet, "B")
    AssertTrue InStr(1, checkSheetDump, "RefreshAll", vbTextCompare) > 0, _
        "Check sheet link processing log must retain RefreshAll progress output."
    AssertTrue InStr(1, checkSheetDump, _
        modEmissionReportCore.DecodeUnicodeText("672A,53D1,73B0,5F02,5E38,3002"), _
        vbBinaryCompare) > 0, _
        "Zero-warning check sheet must record no anomalies found."
    deliveredWb.Close SaveChanges:=False
    Set deliveredWb = Nothing

    ' 2. Genuine non-blocking warning + PauseOnPendingWarnings=True + confirm=True:
    '    suspends with Status=STARTED, preserves check sheet, and commits in the SAME BatchId
    '    without re-running proofreading or metrology queries.
    templateWb.Worksheets(reportSheetName).Range("B2").Value2 = "WT2026-0001"
    templateWb.Worksheets(reportSheetName).Range("A3:B3").Value = Array("VIN", "LS5A2DME5TA200024")
    templateWb.Worksheets(reportSheetName).Range("A4:B4").Value = Array( _
        modEmissionReportCore.DecodeUnicodeText("91CC,7A0B,8868,8BFB,6570"), "600000")
    templateWb.Worksheets(reportSheetName).Range("C113").NumberFormat = "yyyy-mm-dd"
    templateWb.Worksheets(reportSheetName).Range("C113").Value = DateSerial(2024, 6, 15)
    templateWb.Worksheets(recordSheetName).Range("A2").Value2 = _
        "RDE" & modEmissionReportCore.DecodeUnicodeText("8BD5,9A8C,8BB0,5F55,5355")
    templateWb.Worksheets(recordSheetName).Range("A3:B3").Value = Array("VIN", "LS5A2DME5TA200024")
    templateWb.Worksheets(recordSheetName).Range("A4:C4").Value = Array( _
        modEmissionReportCore.DecodeUnicodeText("8BBE,5907,7F16,53F7"), _
        modEmissionReportCore.DecodeUnicodeText("8BBE,5907,540D,79F0"), _
        modEmissionReportCore.DecodeUnicodeText("6709,6548,671F"))
    templateWb.Worksheets(recordSheetName).Range("A5:B5").Value = Array("DEV-001", "Analyzer")
    templateWb.Worksheets(recordSheetName).Range("C5").NumberFormat = "yyyy-mm-dd"
    templateWb.Worksheets(recordSheetName).Range("C5").Value = DateSerial(2020, 1, 1)
    templateWb.Worksheets(recordSheetName).Columns("C").ColumnWidth = 20
    templateWb.Save

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture

    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "warn_confirm_pkg"
    request("PauseOnPendingWarnings") = True
    request("CloseWorkingWorkbook") = True

    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    batchId = CStr(pkgResult("BatchId"))
    tempWorkingPath = CStr(pkgResult("TempWorkingPath"))

    AssertEqual "STARTED", CStr(pkgResult("Status")), _
        "Interactive warning pause must keep package in STARTED state before user decision: " & _
        CStr(pkgResult("Detail"))
    AssertTrue CBool(pkgResult("PendingWarningConfirmation")), _
        "Interactive warning pause must expose PendingWarningConfirmation=True."
    AssertTrue Not modReportPackage.ReportPackageLogContains( _
        templateWb, batchId, "CANCELLED"), _
        "Interactive warning pause must not pre-write a false CANCELLED row."
    AssertEqual "1", CStr(modDeviceExpiryRefresh.GetControlledQueryCount()), _
        "Preparation pass must query expired device once."

    Set preparedWb = pkgResult("PreparedWorkbook")
    AssertTrue Not preparedWb Is Nothing, _
        "Prepared workbook must remain open while awaiting user confirmation."
    Set checkSheet = preparedWb.Worksheets(checkSheetName)
    AssertTrue Not checkSheet Is Nothing, _
        "Prepared workbook must keep the check sheet alive for user inspection."
    Set preparedWb = Nothing

    Set pkgResult = modReportPackage.ResolveReportPackageWarningConfirmation( _
        pkgResult, True, request)
    AssertEqual batchId, CStr(pkgResult("BatchId")), _
        "Confirmed warning commit must complete under the same BatchId."
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Confirmed warning commit must mark the package COMPLETED: " & CStr(pkgResult("Detail"))
    AssertTrue InStr(1, CStr(pkgResult("Detail")), "WarningsConfirmed=True", vbTextCompare) > 0, _
        "Confirmed warning commit must record confirmation in Detail."
    AssertEqual "1", CStr(modDeviceExpiryRefresh.GetControlledQueryCount()), _
        "Confirmed warning commit must NOT re-run proofreading or metrology queries."
    AssertTrue Not modReportPackage.ReportPackageLogContains( _
        templateWb, batchId, "CANCELLED"), _
        "Confirmed warning commit must have zero CANCELLED rows for the batch."
    AssertTrue fso.FileExists(CStr(pkgResult("WorkingPath"))), _
        "Confirmed warning commit must save the working workbook."
    AssertTrue fso.FileExists(CStr(pkgResult("ArchivePath"))), _
        "Confirmed warning commit must save the archive workbook."
    AssertTrue Not fso.FileExists(tempWorkingPath), _
        "Confirmed warning commit must clean up the temporary staging workbook."
    Set pkgResult = modReportPackage.ResolveReportPackageWarningConfirmation( _
        pkgResult, True, request)
    AssertEqual "COMPLETED", CStr(pkgResult("Status")), _
        "Repeating ResolveReportPackageWarningConfirmation on a completed package must stay COMPLETED."

    ' 3. Genuine warning + PauseOnPendingWarnings=True + confirm=False:
    '    cleans up temp workbook and marks the same BatchId CANCELLED once.
    modQueryAdapter.BeginControlledWritebackFixture
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "warn_decline_pkg"
    request("PauseOnPendingWarnings") = True
    request("CloseWorkingWorkbook") = True

    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    batchId = CStr(pkgResult("BatchId"))
    tempWorkingPath = CStr(pkgResult("TempWorkingPath"))
    AssertEqual "STARTED", CStr(pkgResult("Status")), _
        "Second interactive warning run must also pause in STARTED state."

    Set pkgResult = modReportPackage.ResolveReportPackageWarningConfirmation( _
        pkgResult, False, request)
    AssertEqual batchId, CStr(pkgResult("BatchId")), _
        "Declined warning cancellation must stay on the same BatchId."
    AssertEqual "CANCELLED", CStr(pkgResult("Status")), _
        "Declining pending warnings must mark the package CANCELLED."
    AssertTrue modReportPackage.ReportPackageLogContains( _
        templateWb, batchId, "CANCELLED"), _
        "Declined warning cancellation must append a CANCELLED log row."
    AssertTrue Not fso.FileExists(tempWorkingPath), _
        "Declining pending warnings must delete the temporary staging workbook."
    AssertTrue Not fso.FileExists(CStr(pkgResult("WorkingPath"))), _
        "Declining pending warnings must not create the working workbook."

    ' 4. Headless unconfirmed warning (PauseOnPendingWarnings=False) cancels immediately and cleans up.
    modQueryAdapter.BeginControlledWritebackFixture
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "warn_headless_pkg"
    request("CloseWorkingWorkbook") = True

    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "CANCELLED", CStr(pkgResult("Status")), _
        "Headless unconfirmed warning must return CANCELLED immediately."
    AssertTrue CBool(pkgResult("PendingWarningConfirmation")), _
        "Headless unconfirmed warning must still expose PendingWarningConfirmation=True."

    ' 5. Existing output file conflict must report BLOCKED (OUTPUT_FILE_EXISTS), never CANCELLED,
    '    and fail fast before creating any staging workbook.
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "clean_custom_links"
    request("CloseWorkingWorkbook") = True
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "BLOCKED", CStr(pkgResult("Status")), _
        "Existing output file conflict must be BLOCKED rather than CANCELLED."
    AssertEqual "OUTPUT_FILE_EXISTS", CStr(pkgResult("ProblemCode")), _
        "Existing output file conflict must expose OUTPUT_FILE_EXISTS."

    ' 6. Abandoning a suspended warning package (without calling Resolve) cleans up its temp workbook
    '    and transitions its status out of STARTED when a subsequent run starts.
    Dim abandonedPkg As Object
    Dim abandonedTempPath As String

    modQueryAdapter.BeginControlledWritebackFixture
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "warn_abandoned_pkg"
    request("PauseOnPendingWarnings") = True
    request("CloseWorkingWorkbook") = True
    Set abandonedPkg = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    abandonedTempPath = CStr(abandonedPkg("TempWorkingPath"))
    AssertEqual "STARTED", CStr(abandonedPkg("Status")), _
        "Suspended package must begin in STARTED state before abandonment test."
    AssertTrue fso.FileExists(abandonedTempPath), _
        "Suspended package must hold a temp staging file while paused."

    ' Starting a new custom-links execution must clean up the orphaned suspended package.
    Set request = modReportPackage.CreateReportPackageRequest()
    request("OutputFolder") = tempDir
    request("ReportBaseName") = "clean_custom_links"
    request("CloseWorkingWorkbook") = True
    Set pkgResult = modReportPackage.ExecuteReportPackage( _
        templateWb, "CUSTOM_LINKS", request)
    AssertEqual "BLOCKED", CStr(pkgResult("Status")), _
        "Subsequent run against existing output must still report BLOCKED."
    AssertEqual "CANCELLED", CStr(abandonedPkg("Status")), _
        "Abandoned suspended package must transition out of STARTED to CANCELLED."
    AssertTrue Not fso.FileExists(abandonedTempPath), _
        "Abandoned suspended package must delete its leaked temporary staging workbook."
    AssertTrue Not abandonedPkg.Exists("PreparedWorkbook"), _
        "Abandoned suspended package must release its PreparedWorkbook reference."

    modQueryAdapter.EnableRealAdapters
    RunCustomLinksWarningFlowSelfTests = "PASS"
    GoTo Cleanup

Failed:
    RunCustomLinksWarningFlowSelfTests = "FAIL: " & CStr(Err.Number) & " - " & Err.Description
Cleanup:
    On Error Resume Next
    modEmissionReportCore.AbandonPendingCustomLinksPackage abandonedPkg
    modEmissionReportCore.AbandonPendingCustomLinksPackage
    modQueryAdapter.EnableRealAdapters
    If Not deliveredWb Is Nothing Then deliveredWb.Close SaveChanges:=False
    If Not preparedWb Is Nothing Then preparedWb.Close SaveChanges:=False
    If Not pkgResult Is Nothing Then
        If pkgResult.Exists("PreparedWorkbook") Then
            If IsObject(pkgResult("PreparedWorkbook")) Then
                pkgResult("PreparedWorkbook").Close SaveChanges:=False
            End If
        End If
    End If
    If Not templateWb Is Nothing Then templateWb.Close SaveChanges:=False
    If tempDir <> vbNullString Then
        If fso.FolderExists(tempDir) Then fso.DeleteFolder tempDir, True
    End If
    On Error GoTo 0
End Function

Private Function JoinWorksheetColumnText( _
    ByVal ws As Worksheet, _
    ByVal colLetter As String) As String

    Dim lastRow As Long
    Dim r As Long
    Dim v As Variant
    Dim joined As String

    lastRow = ws.Cells(ws.Rows.Count, colLetter).End(xlUp).Row
    For r = 1 To lastRow
        v = ws.Cells(r, colLetter).Value2
        If Not IsError(v) And Not IsEmpty(v) Then
            joined = joined & CStr(v) & vbLf
        End If
    Next r
    JoinWorksheetColumnText = joined
End Function

Private Sub VerifySameCategoryRecordSectionsAndPackageSafety()

    Dim wb As Workbook
    Dim evap1 As Worksheet
    Dim evap2 As Worksheet
    Dim recordWs As Worksheet
    Dim settingsWs As Worksheet
    Dim legacyHiddenWs As Worksheet
    Dim legacyLinkWs As Worksheet
    Dim archiveWb As Workbook
    Dim valResult As Object
    Dim pkgDict As Object
    Dim formulaIn As String
    Dim formulaOut As String
    Dim fso As Object
    Dim tempFolder As String
    Dim archivePath As String

    ' P1-3: Two visible single-vehicle reports of the same category (蒸发1, 蒸发2)
    ' must consume record-form sections sequentially rather than both matching Section 1.
    Dim evap1Name As String
    Dim evap2Name As String
    evap1Name = modEmissionReportCore.DecodeUnicodeText("84B8,53D1") & "1"
    evap2Name = modEmissionReportCore.DecodeUnicodeText("84B8,53D1") & "2"

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set evap1 = wb.Worksheets(1)
    evap1.Name = evap1Name
    evap1.Range("A1").Value2 = "VIN"
    evap1.Range("B1").Value2 = "LS5A2DME5TA200111"
    evap1.Range("C1").Value2 = "QC26EVAP0001"

    Set evap2 = wb.Worksheets.Add(After:=evap1)
    evap2.Name = evap2Name
    evap2.Range("A1").Value2 = "VIN"
    evap2.Range("B1").Value2 = "LS5A2DME5TA200222"
    evap2.Range("C1").Value2 = "QC26EVAP0002"

    Set recordWs = wb.Worksheets.Add(After:=evap2)
    recordWs.Name = RecordSheetName()
    recordWs.Range("A1").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84B8,53D1,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
    recordWs.Range("A2").Value2 = "VIN"
    recordWs.Range("B2").Value2 = "LS5A2DME5TA200111"
    recordWs.Range("A10").Value2 = modEmissionReportCore.DecodeUnicodeText( _
        "84B8,53D1,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
    recordWs.Range("A11").Value2 = "VIN"
    recordWs.Range("B11").Value2 = "LS5A2DME5TA200222"

    Set settingsWs = wb.Worksheets.Add(After:=recordWs)
    settingsWs.Name = ChrW$(&H81EA) & ChrW$(&H52A8) & ChrW$(&H5316) & _
        ChrW$(&H8BBE) & ChrW$(&H7F6E)
    settingsWs.Range("A13").Value2 = evap1Name
    settingsWs.Range("D13").Value2 = evap1Name & "!C1"
    settingsWs.Range("A14").Value2 = evap2Name
    settingsWs.Range("D14").Value2 = evap2Name & "!C1"

    Set valResult = modReportValidation.ValidateReportPackage(wb, "BATCH")
    AssertEqual "0", CStr(valResult("BlockingCount")), _
        "Two visible EVAP reports must match their respective sequential EVAP record sections."

    ' Corrupt Section 2 to match EVAP1's VIN: EVAP2 must detect the mismatch in Section 2
    ' in both BATCH and SINGLE validation scopes.
    recordWs.Range("B11").Value2 = "LS5A2DME5TA200111"
    Set valResult = modReportValidation.ValidateReportPackage(wb, "BATCH")
    AssertEqual "1", CStr(valResult("BlockingCount")), _
        "EVAP2 must be compared against the second EVAP section rather than re-matching Section 1."
    Set valResult = modReportValidation.ValidateReportPackage( _
        wb, "SINGLE", evap2Name, "QC26EVAP0002")
    AssertEqual "1", CStr(valResult("BlockingCount")), _
        "SINGLE validation for EVAP2 must pre-claim EVAP1's section and detect Section 2 mismatch."
    wb.Close SaveChanges:=False
    Set wb = Nothing

    ' P1-3: Two visible EXHAUST reports when only ONE exhaust+energy record section exists
    ' must NOT let EXHAUST2 reuse EXHAUST1's section, while EXHAUST1 + WLTC MUST share Section 1.
    Dim ex1Name As String
    Dim ex2Name As String
    Dim ex1Ws As Worksheet
    Dim ex2Ws As Worksheet
    Dim wltcWs As Worksheet
    ex1Name = modEmissionReportCore.DecodeUnicodeText("6392,6C14") & "1"
    ex2Name = modEmissionReportCore.DecodeUnicodeText("6392,6C14") & "2"

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ex1Ws = wb.Worksheets(1)
    ex1Ws.Name = ex1Name
    ex1Ws.Range("A1").Value2 = "VIN"
    ex1Ws.Range("B1").Value2 = "LS5A2DME5TA200111"
    ex1Ws.Range("C1").Value2 = "QC26EXH00001"

    Set wltcWs = wb.Worksheets.Add(After:=ex1Ws)
    wltcWs.Name = "WLTC"
    wltcWs.Range("A1").Value2 = "VIN"
    wltcWs.Range("B1").Value2 = "LS5A2DME5TA200111"
    wltcWs.Range("C1").Value2 = "QC26WLTC0001"

    Set recordWs = wb.Worksheets.Add(After:=wltcWs)
    recordWs.Name = RecordSheetName()
    recordWs.Range("A1").Value2 = RecordSheetAlias(1)
    recordWs.Range("A2").Value2 = "VIN"
    recordWs.Range("B2").Value2 = "LS5A2DME5TA200111"

    Set settingsWs = wb.Worksheets.Add(After:=recordWs)
    settingsWs.Name = ChrW$(&H81EA) & ChrW$(&H52A8) & ChrW$(&H5316) & _
        ChrW$(&H8BBE) & ChrW$(&H7F6E)
    settingsWs.Range("A13").Value2 = ex1Name
    settingsWs.Range("D13").Value2 = ex1Name & "!C1"
    settingsWs.Range("A14").Value2 = "WLTC"
    settingsWs.Range("D14").Value2 = "WLTC!C1"

    Set valResult = modReportValidation.ValidateReportPackage(wb, "BATCH")
    AssertEqual "0", CStr(valResult("BlockingCount")), _
        "EXHAUST + WLTC must continue sharing a single combined exhaust+energy record section."

    Set ex2Ws = wb.Worksheets.Add(After:=wltcWs)
    ex2Ws.Name = ex2Name
    ex2Ws.Range("A1").Value2 = "VIN"
    ex2Ws.Range("B1").Value2 = "LS5A2DME5TA200111"
    ex2Ws.Range("C1").Value2 = "QC26EXH00002"
    settingsWs.Range("A15").Value2 = ex2Name
    settingsWs.Range("D15").Value2 = ex2Name & "!C1"

    Set valResult = modReportValidation.ValidateReportPackage(wb, "BATCH")
    AssertEqual "1", CStr(valResult("BlockingCount")), _
        "A second visible EXHAUST report missing its own record section must block with RECORD_SECTION_NOT_FOUND."

    ' Add a second combined exhaust+energy section (Vehicle 2 VIN) + WLTC2:
    ' [排气1, WLTC, 排气2, WLTC2] must pair (排气1, WLTC)->Section 1 and (排气2, WLTC2)->Section 2,
    ' AND full/single RunReportProofreading must validate Section 2's expired equipment on 排气2!
    Dim wltc2Ws As Worksheet
    Dim proofLog As String
    Dim proofCount As Long
    Dim checkSheetName As String
    Dim checkText As String

    Dim testDateText As String
    checkSheetName = modEmissionReportCore.DecodeUnicodeText("62A5,544A,6821,5BF9")
    testDateText = modEmissionReportCore.DecodeUnicodeText( _
        "68C0,6D4B,4E8E,0032,0030,0032,0035,5E74,0033,6708,0032,0030,65E5")
    recordWs.Name = modEmissionReportCore.DecodeUnicodeText("65B0,8BB0,5F55,5355")
    ex1Ws.Range("C116").Value2 = testDateText
    wltcWs.Range("C116").Value2 = testDateText
    ex2Ws.Range("B1").Value2 = "LS5A2DME5TA200999"
    ex2Ws.Range("C116").Value2 = testDateText

    Set wltc2Ws = wb.Worksheets.Add(After:=ex2Ws)
    wltc2Ws.Name = "WLTC2"
    wltc2Ws.Range("A1").Value2 = "VIN"
    wltc2Ws.Range("B1").Value2 = "LS5A2DME5TA200999"
    wltc2Ws.Range("C1").Value2 = "QC26WLTC0002"
    wltc2Ws.Range("C116").Value2 = testDateText
    settingsWs.Range("A16").Value2 = "WLTC2"
    settingsWs.Range("D16").Value2 = "WLTC2!C1"

    ' Section 1 (rows 1..8): valid equipment expiry 2027-12-31
    recordWs.Range("A4").Value2 = modEmissionReportCore.DecodeUnicodeText("8BBE,5907,7F16,53F7")
    recordWs.Range("B4").Value2 = modEmissionReportCore.DecodeUnicodeText("8BBE,5907,540D,79F0")
    recordWs.Range("C4").Value2 = modEmissionReportCore.DecodeUnicodeText("6821,51C6,6709,6548,671F")
    recordWs.Range("A5").Value2 = "DEV-SEC1"
    recordWs.Range("B5").Value2 = "Analyzer-1"
    recordWs.Range("C5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C5").Value = DateSerial(2027, 12, 31)

    ' Section 2 (rows 12..20): Vehicle 2 VIN + unrefreshable expired equipment 2020-01-01
    recordWs.Range("A12").Value2 = RecordSheetAlias(1)
    recordWs.Range("A13").Value2 = "VIN"
    recordWs.Range("B13").Value2 = "LS5A2DME5TA200999"
    recordWs.Range("A15").Value2 = modEmissionReportCore.DecodeUnicodeText("8BBE,5907,7F16,53F7")
    recordWs.Range("B15").Value2 = modEmissionReportCore.DecodeUnicodeText("8BBE,5907,540D,79F0")
    recordWs.Range("C15").Value2 = modEmissionReportCore.DecodeUnicodeText("6821,51C6,6709,6548,671F")
    recordWs.Range("A16").Value2 = "DEV-QUERY-FAIL"
    recordWs.Range("B16").Value2 = "Analyzer-2"
    recordWs.Range("C16").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C16").Value = DateSerial(2020, 1, 1)

    Set valResult = modReportValidation.ValidateReportPackage(wb, "BATCH")
    AssertEqual "0", CStr(valResult("BlockingCount")), _
        "[排气1, WLTC, 排气2, WLTC2] must pair cleanly with two combined record sections."

    modQueryAdapter.EnableControlledAdapters
    modEmissionReportCore.RunReportProofreading wb, proofLog, proofCount
    checkText = JoinWorksheetColumnText(wb.Worksheets(checkSheetName), "E")
    AssertTrue InStr(1, checkText, "C16", vbTextCompare) > 0, _
        "Full RunReportProofreading must inspect Section 2 (C16) for the second EXHAUST report."

    proofLog = vbNullString
    proofCount = 0
    modEmissionReportCore.RunReportProofreading wb, proofLog, proofCount, ex2Name
    checkText = JoinWorksheetColumnText(wb.Worksheets(checkSheetName), "E")
    AssertTrue InStr(1, checkText, "C16", vbTextCompare) > 0, _
        "Single-report RunReportProofreading on 排气2 must pre-claim Section 1 and inspect Section 2 (C16)."
    modQueryAdapter.EnableRealAdapters

    wb.Close SaveChanges:=False
    Set wb = Nothing

    ' P0-4: Same-filename cross-folder Excel formulas, file:/// URIs, '' apostrophes,
    ' residual link checks, and OLE ProgId|/!moniker preservation.
    formulaIn = "='D:\dirA\[result.xlsx]Sheet1'!$A$1+'D:\dirB\[result.xlsx]Sheet1'!$A$1"
    formulaOut = modEmissionReportCore.ReplaceExcelLinkText( _
        formulaIn, "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx", True)
    AssertEqual "='D:\dirA\[replaced.xlsx]Sheet1'!$A$1+'D:\dirB\[result.xlsx]Sheet1'!$A$1", _
        formulaOut, _
        "Cross-folder same-filename Excel formula in dirB must remain untouched even when bare replacement is allowed."
    AssertTrue Not modEmissionReportCore.ResidualSourceMatches( _
        "D:\dirB\result.xlsx", "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx"), _
        "ResidualSourceMatches must not false-positive on a retained same-filename link in dirB."
    AssertTrue modEmissionReportCore.ResidualSourceMatches( _
        "D:\dirA\result.xlsx", "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx"), _
        "ResidualSourceMatches must still flag an unreplaced link in dirA."
    AssertTrue Not modEmissionReportCore.TextContainsResidualOldLink( _
        formulaOut, "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx", False), _
        "TextContainsResidualOldLink must not false-positive on dirB\[result.xlsx] after dirA replacement."
    AssertTrue modEmissionReportCore.TextContainsResidualOldLink( _
        formulaIn, "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx", False), _
        "TextContainsResidualOldLink must detect unreplaced dirA\[result.xlsx]."

    formulaIn = "='file:///D:/dirA/[result.xlsx]Sheet1'!$A$1+'file:///D:/dirB/[result.xlsx]Sheet1'!$A$1"
    formulaOut = modEmissionReportCore.ReplaceExcelLinkText( _
        formulaIn, "file:///D:/dirA/result.xlsx", "D:\dirA\replaced.xlsx", False)
    AssertEqual "='file:///D:/dirA/[replaced.xlsx]Sheet1'!$A$1+'file:///D:/dirB/[result.xlsx]Sheet1'!$A$1", _
        formulaOut, _
        "file:/// oldSource must replace dirA URI token without touching dirB."

    formulaIn = "='D:\O''Brien\[result.xlsx]Sheet1'!$A$1+'D:\dirB\[result.xlsx]Sheet1'!$A$1"
    formulaOut = modEmissionReportCore.ReplaceExcelLinkText( _
        formulaIn, "D:\O'Brien\result.xlsx", "D:\Smith's\replaced.xlsx", False)
    AssertEqual "='D:\Smith''s\[replaced.xlsx]Sheet1'!$A$1+'D:\dirB\[result.xlsx]Sheet1'!$A$1", _
        formulaOut, _
        "Single-quoted Excel formulas with apostrophes must preserve '' escaping on replacement."
    AssertTrue Not modEmissionReportCore.TextContainsResidualOldLink( _
        formulaOut, "D:\O'Brien\result.xlsx", "D:\Smith's\replaced.xlsx", False), _
        "Apostrophe-escaped replaced formula must pass residual check."

    formulaIn = "='D:\dirA\[result.xlsx]Sheet1'!$A$1+'[result.xlsx]Sheet1'!$B$2"
    formulaOut = modEmissionReportCore.ReplaceExcelLinkText( _
        formulaIn, "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx", False)
    AssertEqual "='D:\dirA\[replaced.xlsx]Sheet1'!$A$1+'[result.xlsx]Sheet1'!$B$2", _
        formulaOut, _
        "Bare open-workbook reference must not be rewritten when a conflicting same-filename link exists."
    formulaOut = modEmissionReportCore.ReplaceExcelLinkText( _
        formulaIn, "D:\dirA\result.xlsx", "D:\dirA\replaced.xlsx", True)
    AssertEqual "='D:\dirA\[replaced.xlsx]Sheet1'!$A$1+'[replaced.xlsx]Sheet1'!$B$2", _
        formulaOut, _
        "Bare open-workbook reference must still be rewritten when unambiguous."

    AssertTrue modEmissionReportCore.OleSourceNamesMatch( _
        "Word.Document.12|D:\dirA\spec.docx!OLE_LINK1", "D:\dirA\spec.docx!OLE_LINK1"), _
        "OLE link matching must accept matching full path with optional ProgId prefix."
    AssertTrue modEmissionReportCore.OleSourceNamesMatch( _
        "Word.Document.12|D:\dirA\spec.docx!OLE_LINK1", "D:\dirA\spec.docx"), _
        "OLE link matching must match file-only oldSource against moniker-Bearing SourceName."
    AssertTrue Not modEmissionReportCore.OleSourceNamesMatch( _
        "D:\dirB\spec.docx!OLE_LINK1", "D:\dirA\spec.docx!OLE_LINK1"), _
        "OLE link matching must reject same-filename OLE links from a different folder."
    AssertEqual "Word.Document.12|D:\dirA\new_spec.docx!OLE_LINK1", _
        modEmissionReportCore.BuildUpdatedOleSourceName( _
            "Word.Document.12|D:\dirA\spec.docx!OLE_LINK1", "D:\dirA\new_spec.docx"), _
        "OLE SourceName replacement must preserve ProgId| prefix and !item moniker."

    ' P1-4: Completed package PDF folder must report OutputFolder and fall back to wbTemplate.Path when empty.
    Set pkgDict = CreateObject("Scripting.Dictionary")
    pkgDict.CompareMode = vbTextCompare
    pkgDict("OutputFolder") = "D:\ExportedReports\Batch01"
    AssertEqual "D:\ExportedReports\Batch01", _
        modEmissionReportCore.ResolveCompletedPackagePdfFolder(pkgDict, ThisWorkbook), _
        "Completed package summary must report packageResult(OutputFolder) when present."
    pkgDict("OutputFolder") = vbNullString
    AssertEqual ThisWorkbook.Path, _
        modEmissionReportCore.ResolveCompletedPackagePdfFolder(pkgDict, ThisWorkbook), _
        "Completed package summary must fall back to wbTemplate.Path when OutputFolder is empty."

    ' P0-5: Legacy VeryHidden English helper sheets must be scrubbed of stored file paths in archives.
    AssertTrue modEmissionReportCore.IsArchivePathMetadataSheet("AutomationSettings"), _
        "AutomationSettings must be classified as an archive path metadata sheet."
    AssertTrue modEmissionReportCore.IsArchivePathMetadataSheet("LinkReplacementSettings"), _
        "LinkReplacementSettings must be classified as an archive path metadata sheet."
    AssertTrue modEmissionReportCore.IsArchivePathMetadataSheet("PhotoInsertionSettings"), _
        "PhotoInsertionSettings must be classified as an archive path metadata sheet."
    AssertTrue modEmissionReportCore.IsArchivePathMetadataSheet("AutomationCheck"), _
        "AutomationCheck must be classified as an archive path metadata sheet."
    AssertTrue modEmissionReportCore.IsArchivePathMetadataSheet("EnergyParameterSettings"), _
        "EnergyParameterSettings must be classified as an archive path metadata sheet."

    Set fso = CreateObject("Scripting.FileSystemObject")
    tempFolder = Environ$("TEMP") & "\er_legacy_archive_" & _
        Format$(Now, "yyyymmddhhnnss") & "_" & CStr(CLng(Timer * 1000))
    MkDir tempFolder
    archivePath = tempFolder & "\archive_clean.xlsx"

    Set wb = Workbooks.Add(xlWBATWorksheet)
    wb.Worksheets(1).Name = "Report"
    wb.Worksheets(1).Range("A1").Value2 = "Clean report value"

    Set legacyHiddenWs = wb.Worksheets.Add(After:=wb.Worksheets(1))
    legacyHiddenWs.Name = "AutomationSettings"
    legacyHiddenWs.Range("B8").Value2 = "D:\Confidential\ClientFolder\output"
    legacyHiddenWs.Visible = xlSheetVeryHidden

    Set legacyLinkWs = wb.Worksheets.Add(After:=legacyHiddenWs)
    legacyLinkWs.Name = "LinkReplacementSettings"
    legacyLinkWs.Range("C5").Value2 = "\\fileserver\lab\raw\result.xlsx"
    legacyLinkWs.Visible = xlSheetVeryHidden

    Dim legacyEnergyWs As Worksheet
    Set legacyEnergyWs = wb.Worksheets.Add(After:=legacyLinkWs)
    legacyEnergyWs.Name = "EnergyParameterSettings"
    legacyEnergyWs.Range("B3").Value2 = "file:///D:/Templates/energy_template.docx"
    legacyEnergyWs.Visible = xlSheetVeryHidden

    wb.SaveAs tempFolder & "\source.xlsm", xlOpenXMLWorkbookMacroEnabled
    modEmissionReportCore.CreateArchiveWithoutLinks wb, archivePath
    wb.Close SaveChanges:=False
    Set wb = Nothing

    Set archiveWb = modOfficeSafety.OpenWorkbookSafely( _
        archivePath, 0, True, True, False, False)
    AssertEqual vbNullString, _
        Trim$(CStr(archiveWb.Worksheets("AutomationSettings").Range("B8").Value2)), _
        "Archive must scrub file paths stored on VeryHidden AutomationSettings."
    AssertEqual vbNullString, _
        Trim$(CStr(archiveWb.Worksheets("LinkReplacementSettings").Range("C5").Value2)), _
        "Archive must scrub UNC paths stored on VeryHidden LinkReplacementSettings."
    AssertEqual vbNullString, _
        Trim$(CStr(archiveWb.Worksheets("EnergyParameterSettings").Range("B3").Value2)), _
        "Archive must scrub file:// URIs stored on VeryHidden EnergyParameterSettings."
    archiveWb.Close SaveChanges:=False
    Set archiveWb = Nothing

    On Error Resume Next
    fso.DeleteFolder tempFolder, True
    Err.Clear
    On Error GoTo 0
End Sub
