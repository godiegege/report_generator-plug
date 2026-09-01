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
    Dim e7AlternateSheet As Worksheet
    Dim legacyE7ParameterSheet As Worksheet
    Dim durabilityReportSheet As Worksheet
    Dim parameterSheet As Worksheet
    Dim settingsSheet As Worksheet
    Dim configuredReportName As String
    Dim resolvedReportNumber As String
    Dim detectedReportName As String
    Dim detectedHeaderCell As String
    Dim detectedLeftArea As String
    Dim detectedRightArea As String
    Dim reportTestEnd As Date
    Dim calibrationExpiryDate As Date
    Dim pressureErrorNumber As Long
    Dim formulaLinkSource As String
    Dim recordTitleStartPages As Collection
    Dim paginationOriginalSheet As Worksheet
    Dim paginationOriginalView As Long
    Dim paginationTargetView As Long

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
    AssertTrue modEmissionReportCore.ExternalLinkPathIsUnchangedForTest( _
        "C:\fixtures\same.xlsx", "c:/fixtures/SAME.xlsx"), _
        "The same complete external-link path must be skipped despite case or slash differences."
    AssertTrue Not modEmissionReportCore.ExternalLinkPathIsUnchangedForTest( _
        "C:\fixtures\same.xlsx", "D:\fixtures\same.xlsx"), _
        "Same-named files in different folders must remain distinct external links."
    AssertEqual "0", CStr(modEmissionReportCore.CountNewExternalLinkPathsForTest( _
        Array("C:\fixtures\same.xlsx"), _
        Array("c:/fixtures/SAME.xlsx"))), _
        "An unchanged external-link path must not be inserted again."
    AssertEqual "1", CStr(modEmissionReportCore.CountNewExternalLinkPathsForTest( _
        Array("C:\fixtures\same.xlsx"), _
        Array("c:/fixtures/SAME.xlsx", "D:\fixtures\new.xlsx", "d:/fixtures/NEW.xlsx"))), _
        "A mixed selection must insert only one distinct new external-link path."
    fixtureWorkbook.Worksheets(1).Range("C5").Value2 = "C:\fixtures\current.xlsx"
    fixtureWorkbook.Worksheets(1).Range("D5").Value2 = "current.xlsx"
    fixtureWorkbook.Worksheets(1).Range("E5").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("66FF,6362")
    fixtureWorkbook.Worksheets(1).Range("F5").Value2 = "D:\fixtures\new.xlsx"
    fixtureWorkbook.Worksheets(1).Range("G5").Value2 = "new.xlsx"
    modEmissionReportCore.RebaseLinkMappingRowForTest _
        fixtureWorkbook.Worksheets(1), 5, "D:\fixtures\new.xlsx"
    AssertEqual "D:\fixtures\new.xlsx", _
        CStr(fixtureWorkbook.Worksheets(1).Range("C5").Value2), _
        "The hidden current-source path must be synchronized after replacement."
    AssertEqual "current.xlsx", _
        CStr(fixtureWorkbook.Worksheets(1).Range("D5").Value2), _
        "The current source file-name prompt must remain the original file name."
    AssertEqual "D:\fixtures\new.xlsx", _
        CStr(fixtureWorkbook.Worksheets(1).Range("F5").Value2), _
        "The selected replacement path must remain in the new-source field."
    AssertEqual "new.xlsx", _
        CStr(fixtureWorkbook.Worksheets(1).Range("G5").Value2), _
        "The replacement file name must remain visible only in the new-source field."
    With fixtureWorkbook.Worksheets(1).PageSetup
        .Zoom = 82
        .Orientation = xlLandscape
        .LeftMargin = Application.CentimetersToPoints(1.25)
    End With
    modEmissionReportCore.ConfigureRecordFormPageSetupForTest _
        fixtureWorkbook.Worksheets(1)
    AssertEqual "82", _
        CStr(fixtureWorkbook.Worksheets(1).PageSetup.Zoom), _
        "Printing preparation must preserve the worksheet's original Zoom."
    AssertEqual CStr(xlLandscape), _
        CStr(fixtureWorkbook.Worksheets(1).PageSetup.Orientation), _
        "Printing preparation must preserve the worksheet's original orientation."
    AssertTrue Abs( _
        fixtureWorkbook.Worksheets(1).PageSetup.LeftMargin - _
        Application.CentimetersToPoints(1.25)) < 0.01, _
        "Printing preparation must preserve the worksheet's original margins."
    With fixtureWorkbook.Worksheets(1)
        .Range("A1:A120").Value2 = "Page fixture"
        .PageSetup.PrintArea = "$A$1:$A$120"
        .ResetAllPageBreaks
        .HPageBreaks.Add Before:=.Range("A41")
        .HPageBreaks.Add Before:=.Range("A81")
        .Activate
    End With
    paginationTargetView = ActiveWindow.View
    ThisWorkbook.Activate
    Set paginationOriginalSheet = ActiveSheet
    paginationOriginalView = ActiveWindow.View
    AssertTrue modEmissionReportCore.BatchPrintedPageNumbersMatchScalarForTest( _
        fixtureWorkbook.Worksheets(1), Array("A1", "A50", "A100")), _
        "Batched page lookup must match the existing scalar page calculation."
    AssertEqual paginationOriginalSheet.Name, ActiveSheet.Name, _
        "Batched page lookup must restore the active worksheet."
    AssertEqual CStr(paginationOriginalView), CStr(ActiveWindow.View), _
        "Batched page lookup must restore the workbook view."
    fixtureWorkbook.Activate
    AssertEqual CStr(paginationTargetView), CStr(ActiveWindow.View), _
        "Batched page lookup must restore the target workbook view."
    Set recordTitleStartPages = New Collection
    recordTitleStartPages.Add 1
    recordTitleStartPages.Add 3
    recordTitleStartPages.Add 4
    recordTitleStartPages.Add 5
    recordTitleStartPages.Add 7
    recordTitleStartPages.Add 8
    recordTitleStartPages.Add 10
    AssertEqual "3", modEmissionReportCore.BuildPrintedPageRangeForTest( _
        3, 5, 13, 3, recordTitleStartPages), _
        "An unconfigured record title on page 4 must prevent RDE from claiming that page."
    AssertEqual "8-9", modEmissionReportCore.BuildPrintedPageRangeForTest( _
        8, 0, 13, 3, recordTitleStartPages), _
        "An OBD title on page 10 must prevent ORVR from claiming that page."
    AssertEqual "10-13", modEmissionReportCore.BuildPrintedPageRangeForTest( _
        10, 0, 13, 3, Nothing), _
        "Without a later title, the range must continue through the actual final printed page."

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

    AssertEqual "170/6000", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,FF08,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,FF09"), _
            False), _
        "The enterprise value must come from the semantic verification table."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("2014,2014"), _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,FF08,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,FF09"), _
            True), _
        "The independent inspection value must preserve an intentional dash."
    AssertEqual "170/6000", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "53D1,52A8,673A,6700,5927,51C0,529F,7387,002F,8F6C,901F,FF08,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,FF09,0020,0051,0043,0030,0030,0031,0031,002A,002A"), _
            False), _
        "A visible Word field code must not prevent engine-power lookup."
    AssertEqual "0.28", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,004D,0050,0061,0029"), _
            True), _
        "A kPa verification-table pressure must be converted to MPa."
    AssertEqual "F 01R 00Y 325", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "0045,0047,0052,FF08,5E9F,6C14,518D,5FAA,73AF,FF09,578B,53F7,0020,002A,002A"), _
            False), _
        "The Word EGR label must resolve to the enterprise EGR model."
    AssertEqual "F 01R 00Y 325", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "0045,0047,0052,FF08,5E9F,6C14,518D,5FAA,73AF,FF09,578B,53F7,0020,002A,002A"), _
            True), _
        "The Word EGR label must resolve to the inspection EGR model."
    AssertEqual "F 01R 00Y 325", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "0045,0047,0052,FF08,5E9F,6C14,518D,5FAA,73AF,7CFB,7EDF,FF09,578B,53F7,0020,002A,002A"), _
            False), _
        "An EGR-system wording variant must still resolve to the EGR model."
    AssertEqual "CTRL-X", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "9A71,52A8,7535,673A,63A7,5236,5668,578B,53F7"), _
            False), _
        "Raw parameter lookup must follow labels rather than fixed row numbers."

    AssertEqual "FR01", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "55B7,6CB9,5668,578B,53F7,0020,002A,002A"), _
            False), _
        "A slash-only injector value must fall back to the semantic source table."
    AssertEqual "FR01", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "55B7,6CB9,5668,578B,53F7,0020,002A,002A"), _
            True), _
        "Injector fallback must also populate a missing inspection value."
    AssertEqual _
        modEmissionReportCore.DecodeUnicodeText( _
            "524D,FF1A,004C,0053,0055,0020,0035,002E,0032,002F,540E,FF1A,004C,0053,0046,0020,0036"), _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "6C27,4F20,611F,5668,578B,53F7,0020,002A,002A"), _
            False), _
        "Semantic fallback must apply to parameters other than the injector."
    AssertEqual "N/A", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "55B7,6CB9,6CF5,578B,53F7,0020,002A,002A"), _
            False), _
        "N/A is a meaningful declared value and must not be treated as missing."
    AssertEqual "1498ml", _
        modEnergyParameterExport.ResolveEnergyParameterPairForTest( _
            energyParameterWorkbook.Worksheets(1), _
            energyParameterWorkbook.Worksheets(2), _
            modEmissionReportCore.DecodeUnicodeText( _
                "53D1,52A8,673A,6392,91CF,0028,004C,0029"), _
            False), _
        "A source label without the trailing displacement unit must still match."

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
    AssertEqual _
        modEmissionReportCore.DecodeUnicodeText( _
            "7A7A,534A,8F7D,003A,0030,002E,0032,0035,002F,0030,002E,0032,0035,002C,6EE1,8F7D,003A,0030,002E,0032,0036,002F,0030,002E,0032,0038"), _
        modEnergyParameterExport.NormalizeTirePressureForExport( _
            modEmissionReportCore.DecodeUnicodeText( _
                "7A7A,534A,8F7D,FF1A,0030,002E,0032,0035,002F,0030,002E,0032,0035,FF0C,6EE1,8F7D,0030,002E,0032,0036,002F,0030,002E,0032,0038")), _
        modEmissionReportCore.DecodeUnicodeText( _
            "590D,5408,6807,7B7E,3001,53CC,538B,529B,503C,4E14,7F3A,5C11,7B49,53F7,7684,8F6E,80CE,6C14,538B,5E94,53EF,88AB,7A33,5B9A,89E3,6790,3002")
    AssertEqual _
        modEmissionReportCore.DecodeUnicodeText( _
            "7A7A,534A,8F7D,003A,0030,002E,0032,0035,002F,0030,002E,0032,0035,002C,6EE1,8F7D,003A,0030,002E,0032,0036,002F,0030,002E,0032,0036"), _
        modEnergyParameterExport.NormalizeTirePressureForExport( _
            modEmissionReportCore.DecodeUnicodeText( _
                "7A7A,534A,8F7D,FF1A,0032,0035,0030,002F,0032,0035,0030,FF0C,6EE1,8F7D,003A,0032,0036,0030,002F,0032,0036,0030")), _
        "Integer kPa axle-pair pressure text must be converted token by token."
    AssertEqual _
        modEmissionReportCore.DecodeUnicodeText( _
            "7A7A,534A,8F7D,003A,0030,002E,0032,0035,002F,0030,002E,0032,0035,002C,6EE1,8F7D,003A,0030,002E,0032,0036,002F,0030,002E,0032,0036"), _
        modEnergyParameterExport.NormalizeTirePressureForExport( _
            modEmissionReportCore.DecodeUnicodeText( _
                "7A7A,534A,8F7D,003A,0032,0035,0030,0020,006B,0050,0061,002F,0030,002E,0032,0035,0020,004D,0050,0061,002C,6EE1,8F7D,003A,0032,002E,0036,0020,0062,0061,0072,002F,0032,0036,0030,0020,006B,0050,0061")), _
        "Mixed explicit pressure units in one composite value must normalize to MPa."
    AssertEqual "0.25", _
        modEnergyParameterExport.NormalizeTirePressureForExport("2.5 bar"), _
        "Common bar units must be converted to MPa."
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
    e7ReportSheet.PageSetup.PrintArea = "$A$1:$C$1"
    Set parameterSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    parameterSheet.Name = ChrW$(&H53C2) & ChrW$(&H6570)
    parameterSheet.Range("O13").Value2 = "E7"
    parameterSheet.Range("V13").Value2 = "QC25E71JEA951"
    ' Both controlled report-number references must be eligible output cells.
    ' V5 covers the hidden/re-enabled physical-report case; V13 covers E7.
    parameterSheet.PageSetup.PrintArea = "$V$5:$V$13"

    ' V105: a formal number left on the Parameters sheet must have no effect
    ' when the corresponding physical report worksheet is hidden.
    parameterSheet.Range("V5").Value2 = "QC26D01FEHFP1"
    settingsSheet.Range("D13").Value2 = parameterSheet.Name & "!V5"
    otherReportSheet.Visible = xlSheetHidden
    AssertTrue Not modEmissionReportCore.IsReportWorksheetActiveForCurrentRun( _
        validationWorkbook, "D2Report"), _
        "A hidden physical report worksheet must be outside the current run."
    configuredReportName = vbNullString
    resolvedReportNumber = vbNullString
    AssertTrue Not modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "D2Report", configuredReportName, resolvedReportNumber), _
        "A Parameters-sheet report number must be ignored when its report sheet is hidden."
    AssertEqual vbNullString, resolvedReportNumber, _
        "A hidden report must not expose its Parameters-sheet report number."
    AssertTrue Not modEmissionReportCore.IsZeroPdfOutputUnexpected( _
        validationWorkbook, 0), _
        "A hidden report with a formal Parameters-sheet number must not make zero PDF output an error."
    Set validationResult = modReportValidation.ValidateReportPackage( _
        validationWorkbook, "BATCH")
    AssertEqual "0", CStr(validationResult("BlockingCount")), _
        "A hidden report must contribute no batch consistency findings."

    otherReportSheet.Visible = xlSheetVeryHidden
    AssertTrue Not modEmissionReportCore.IsReportWorksheetActiveForCurrentRun( _
        validationWorkbook, "D2Report"), _
        "A very-hidden physical report worksheet must also be outside the current run."

    otherReportSheet.Visible = xlSheetVisible
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "D2Report", configuredReportName, resolvedReportNumber), _
        "Making the report sheet visible must reactivate the same Parameters-sheet report number."
    AssertEqual "QC26D01FEHFP1", resolvedReportNumber, _
        "A visible report must resolve the Parameters-sheet report number again."

    ' A logical configuration name resolves only through its number reference.
    ' A hidden matching report must be ignored, never recorded as missing.
    otherReportSheet.Visible = xlSheetHidden
    settingsSheet.Range("A14").Value2 = "E7LogicalProject"
    settingsSheet.Range("D14").Value2 = parameterSheet.Name & "!V13"
    e7ReportSheet.Visible = xlSheetHidden
    AssertTrue modEmissionReportCore.IsConfiguredReportHiddenForCurrentRunForTest( _
        validationWorkbook, "E7LogicalProject", parameterSheet.Name & "!V13"), _
        "A hidden report header must be matched through its printable layout."
    Set validationResult = modReportValidation.ValidateReportPackage( _
        validationWorkbook, "BATCH")
    AssertEqual "0", CStr(validationResult("BlockingCount")), _
        "A hidden report found only through a configuration reference must be ignored."
    e7ReportSheet.Visible = xlSheetVisible
    settingsSheet.Range("A14:D14").ClearContents

    ' E7 may shift with the parameter layout. Migrate only the legacy V12
    ' mapping to the row identified by the E7 marker; V12 is intentionally blank.
    settingsSheet.Range("A14").Value2 = "E7"
    settingsSheet.Range("D14").Value2 = parameterSheet.Name & "!V12"

    AssertTrue modEmissionReportCore.EnsureE7ReportConfigurationForTest( _
        validationWorkbook), _
        "An existing settings sheet must receive the missing E7 configuration without rebuilding it."
    AssertEqual parameterSheet.Name & "!V13", _
        CStr(settingsSheet.Range("D14").Value2), _
        "A legacy E7 V12 reference must migrate to the row marked E7 in Parameters."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("E14").Value2), _
        "An existing E7 row must use automatic photo-title detection."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("F14").Value2), _
        "An existing E7 row must use automatic left-photo detection."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("G14").Value2), _
        "An existing E7 row must use automatic right-photo detection."
    settingsSheet.Range("E14").Formula = "=""B244"""
    AssertTrue modEmissionReportCore.IsDetectedPhotoFieldFormulaCurrentForTest( _
        settingsSheet.Range("E14"), "B244"), _
        "An unchanged detected E7 field must not be rewritten during startup."
    AssertTrue Not modEmissionReportCore.IsDetectedPhotoFieldFormulaCurrentForTest( _
        settingsSheet.Range("E14"), "B245"), _
        "A changed detected E7 field must still be refreshed."
    settingsSheet.Range("E14").Value2 = "Operator maintained"
    AssertTrue modEmissionReportCore.EnsureE7ReportConfigurationForTest( _
        validationWorkbook), _
        "Refreshing an existing E7 row must preserve an operator-maintained field."
    AssertEqual "Operator maintained", CStr(settingsSheet.Range("E14").Value2), _
        "A nonblank E7 photo field must never be overwritten by the default value."
    settingsSheet.Range("E14").ClearContents
    AssertTrue modEmissionReportCore.EnsureE7ReportConfigurationForTest( _
        validationWorkbook), _
        "A cleared E7 field must be restored to its explicit not-applicable value."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("E14").Value2), _
        "Restoring a cleared E7 field must restore automatic photo detection."
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7", configuredReportName, resolvedReportNumber), _
        "An E7 report configured with its controlled report-number reference must be scanned."
    AssertEqual "E7", configuredReportName, _
        "E7 must retain its configured report project name."
    AssertEqual "QC25E71JEA951", resolvedReportNumber, _
        "E7 must resolve its formal report number without requiring hyphens."

    e7ReportSheet.Visible = xlSheetHidden
    settingsSheet.Range("H14").Formula = _
        "=AutomationSettingsReportNumberFormula(A14,D14)"
    settingsSheet.Range("I14").Formula = _
        "=AutomationSettingsReportStatusFormula(A14,D14)"
    modEmissionReportCore.RefreshAutomationSettingsRunStatusForTest _
        validationWorkbook
    AssertTrue Not settingsSheet.Range("H14").HasFormula And _
               Not settingsSheet.Range("I14").HasFormula, _
        "Automation Settings status cells must be static values outside the formula dependency graph."
    AssertEqual "QC25E71JEA951", CStr(settingsSheet.Range("H14").Value2), _
        "A refreshed status row must retain the resolved report number."
    AssertEqual modEmissionReportCore.DecodeUnicodeText( _
        "5DE5,4F5C,8868,9690,85CF,FF1A,4E0D,6821,5BF9,002F,4E0D,751F,6210"), _
        CStr(settingsSheet.Range("I14").Value2), _
        "A refreshed status row must retain the hidden-report status."
    AssertEqual "QC25E71JEA951", _
        modEmissionReportCore.ResolveAutomationSettingsReportNumberForTest( _
            validationWorkbook, "E7", parameterSheet.Name & "!V13"), _
        "A hidden E7 report must still display its migrated formal report number."
    AssertEqual modEmissionReportCore.DecodeUnicodeText( _
        "5DE5,4F5C,8868,9690,85CF,FF1A,4E0D,6821,5BF9,002F,4E0D,751F,6210"), _
        modEmissionReportCore.ResolveAutomationSettingsRunStatusForTest( _
            validationWorkbook, "E7", parameterSheet.Name & "!V13"), _
        "A hidden E7 report must display the same hidden-sheet status as other reports."
    AssertTrue Not modEmissionReportCore.IsReportWorksheetActiveForCurrentRun( _
        validationWorkbook, "E7"), _
        "Status display must not reactivate a hidden E7 report."
    e7ReportSheet.Visible = xlSheetVisible
    AssertEqual modEmissionReportCore.DecodeUnicodeText( _
        "53C2,4E0E,6821,5BF9,002F,751F,6210"), _
        modEmissionReportCore.ResolveAutomationSettingsRunStatusForTest( _
            validationWorkbook, "E7", parameterSheet.Name & "!V13"), _
        "The live status resolver must clear a hidden E7 status after unhide."

    ' A newly inserted E7 row must also be explicit about fields that the
    ' report never uses, rather than leaving photo configuration cells blank.
    settingsSheet.Range("A14:I14").ClearContents
    AssertTrue modEmissionReportCore.EnsureE7ReportConfigurationForTest( _
        validationWorkbook), _
        "A missing E7 row must be recreated from the controlled parameter mapping."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("E14").Value2), _
        "A new E7 row must use automatic photo-title detection."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("F14").Value2), _
        "A new E7 row must use automatic left-photo detection."
    AssertEqual modEmissionReportCore.DecodeUnicodeText("81EA,52A8,68C0,6D4B"), _
        CStr(settingsSheet.Range("G14").Value2), _
        "A new E7 row must use automatic right-photo detection."

    ' An old E7 reference must migrate when the controlled Parameters tab has
    ' harmless whitespace and its project marker includes the applicable standard.
    parameterSheet.Name = " " & ChrW$(&H53C2) & ChrW$(&H6570) & " "
    parameterSheet.Range("O13").Value2 = "E7(19753-2024)"
    settingsSheet.Range("D14").Value2 = _
        ChrW$(&H53C2) & ChrW$(&H6570) & "!V12"
    AssertTrue modEmissionReportCore.EnsureE7ReportConfigurationForTest( _
        validationWorkbook), _
        "An annotated E7 parameter marker must migrate the legacy reference."
    AssertEqual parameterSheet.Name & "!V13", _
        CStr(settingsSheet.Range("D14").Value2), _
        "E7 migration must use the normalized Parameters sheet name."
    AssertTrue modEmissionReportCore.IsConfigRowVisibleNumberedReportForTest( _
        validationWorkbook, 14), _
        "The migrated E7 project must remain eligible for both functional panels."

    ' A physical but unnumbered report is redundant. It must disappear from
    ' every functional panel, while a later project number restores it.
    Set durabilityReportSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    durabilityReportSheet.Name = "Durability"
    durabilityReportSheet.Range("A1").Value2 = "Report"
    settingsSheet.Range("A15").Value2 = "Durability"
    ' V13 belongs to E7, not Durability. A copied neighbouring number must
    ' not make the redundant Durability report appear in any functional area.
    settingsSheet.Range("D15").Value2 = parameterSheet.Name & "!V13"

    AssertTrue Not modEmissionReportCore.IsConfigRowAvailableForFunctionalAreasForTest( _
        validationWorkbook, 15), _
        "A report without a parameter project number must be excluded from functional areas."
    AssertTrue modEmissionReportCore.SynchronizeUnnumberedReportConfigurationVisibilityForTest( _
        validationWorkbook, 15), _
        "The unnumbered Durability report must be hidden in Automation Settings."

    parameterSheet.Range("O14").Value2 = "Durability"
    parameterSheet.Range("V14").Value2 = "QC25DURABILITY001"
    settingsSheet.Range("D15").Value2 = parameterSheet.Name & "!V14"
    AssertTrue modEmissionReportCore.IsConfigRowAvailableForFunctionalAreasForTest( _
        validationWorkbook, 15), _
        "A restored parameter project number must reactivate the report configuration."
    AssertTrue Not modEmissionReportCore.SynchronizeUnnumberedReportConfigurationVisibilityForTest( _
        validationWorkbook, 15), _
        "A report whose project number returns must be shown in Automation Settings again."

    ' The workbook may retain a hidden legacy E7 Parameters sheet beside the
    ' visible current report. A parameter sheet with the same report number is
    ' never a physical report candidate and must not mask the visible report.
    e7ReportSheet.Name = "E7(19753-2024)"
    e7ReportSheet.Range("B4:F4").Merge
    e7ReportSheet.Range("B4").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "9644,5F55,0032,FF1A,68C0,6D4B,7167,7247")
    e7ReportSheet.PageSetup.PrintArea = "$A$1:$F$8"
    modEmissionReportCore.RefreshAutomationSettingsRunStatusForTest _
        validationWorkbook
    AssertEqual "B4", CStr(settingsSheet.Range("E14").Value2), _
        "The detected E7 photo title must be written to Automation Settings."
    AssertEqual "B5:D8", CStr(settingsSheet.Range("F14").Value2), _
        "The detected E7 left-photo area must be written to Automation Settings."
    AssertEqual "E5:F8", CStr(settingsSheet.Range("G14").Value2), _
        "The detected E7 right-photo area must be written to Automation Settings."
    AssertTrue settingsSheet.Range("E14").HasFormula And _
               settingsSheet.Range("F14").HasFormula And _
               settingsSheet.Range("G14").HasFormula, _
        "Stored detection results must remain marked for automatic refresh."
    Set legacyE7ParameterSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    legacyE7ParameterSheet.Name = "E7(19753)" & ChrW$(&H53C2) & ChrW$(&H6570)
    legacyE7ParameterSheet.Range("A1").Value2 = ChrW$(&H62A5) & _
        ChrW$(&H544A) & ChrW$(&H7F16) & ChrW$(&H53F7)
    legacyE7ParameterSheet.Range("C1").Value2 = "QC25E71JEA951"
    legacyE7ParameterSheet.PageSetup.PrintArea = "$A$1:$C$1"
    legacyE7ParameterSheet.Visible = xlSheetHidden

    modEmissionReportCore.RefreshAutomationSettingsRunStatusForTest _
        validationWorkbook
    AssertEqual modEmissionReportCore.DecodeUnicodeText( _
        "53C2,4E0E,6821,5BF9,002F,751F,6210"), _
        modEmissionReportCore.ResolveAutomationSettingsRunStatusForTest( _
            validationWorkbook, "E7", parameterSheet.Name & "!V13"), _
        "A hidden Parameters sheet must not make a visible E7 report appear hidden."
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, "E7(19753-2024)", configuredReportName, _
        resolvedReportNumber), _
        "The visible E7 report must remain eligible when a same-number Parameters sheet is hidden."
    AssertEqual "E7", configuredReportName, _
        "The visible physical report must retain the E7 logical configuration."
    AssertTrue Not modEmissionReportCore.IsReportWorksheetActiveForCurrentRun( _
        validationWorkbook, legacyE7ParameterSheet.Name), _
        "A Parameters sheet must never become a current-run report worksheet."
    AssertTrue modEmissionReportCore.IsConfigRowVisibleNumberedReportForTest( _
        validationWorkbook, 14), _
        "A visible E7 report with a formal report number must appear in project panels."
    e7ReportSheet.Visible = xlSheetHidden
    AssertTrue Not modEmissionReportCore.IsConfigRowVisibleNumberedReportForTest( _
        validationWorkbook, 14), _
        "A hidden E7 report must not appear in project panels."
    e7ReportSheet.Visible = xlSheetVisible
    AssertTrue modEmissionReportCore.ResolvePhotoTargetConfigurationForTest( _
        validationWorkbook, "E7", CStr(settingsSheet.Range("F14").Value2), _
        CStr(settingsSheet.Range("G14").Value2), detectedReportName, _
        detectedHeaderCell, detectedLeftArea, detectedRightArea), _
        "E7 automatic photo detection must resolve its visible physical report."
    AssertEqual "E7(19753-2024)", detectedReportName, _
        "E7 automatic photo detection must use the visible physical report sheet."
    AssertEqual "B4", detectedHeaderCell, _
        "The detected photo title must be returned to the photo workflow."
    AssertEqual "B5:D8", detectedLeftArea, _
        "The detected E7 left-photo area must follow the photo title."
    AssertEqual "E5:F8", detectedRightArea, _
        "The detected E7 right-photo area must follow the photo title."

    ' A visible E7 report can carry its number in Parameters while its printed
    ' header is incomplete. Its controlled annotated sheet name must still
    ' resolve directly, without accidentally accepting an E7A worksheet.
    e7ReportSheet.Range("A1:C1").ClearContents
    Set e7AlternateSheet = validationWorkbook.Worksheets.Add( _
        After:=validationWorkbook.Worksheets(validationWorkbook.Worksheets.Count))
    e7AlternateSheet.Name = "E7A"
    e7AlternateSheet.Range("A1").Value2 = ChrW$(&H62A5) & _
        ChrW$(&H544A) & ChrW$(&H7F16) & ChrW$(&H53F7)
    e7AlternateSheet.Range("C1").Value2 = "QC25E71JEA951"
    e7AlternateSheet.PageSetup.PrintArea = "$A$1:$C$1"

    AssertTrue modEmissionReportCore.IsConfigRowVisibleNumberedReportForTest( _
        validationWorkbook, 14), _
        "An annotated E7 worksheet must remain visible to project panels when its header is incomplete."
    AssertTrue modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, e7ReportSheet.Name, configuredReportName, _
        resolvedReportNumber), _
        "The logical E7 project must resolve to its annotated physical worksheet."
    AssertEqual "E7", configuredReportName, _
        "An E7A worksheet must not take the E7 project configuration."
    AssertTrue Not modEmissionReportCore.TryGetConfiguredReportNameForWorksheet( _
        validationWorkbook, e7AlternateSheet.Name, configuredReportName, _
        resolvedReportNumber), _
        "An E7A worksheet must remain outside the E7 project configuration."
    AssertTrue modEmissionReportCore.IsSharedNormalRecordFormReportForTest("E7") And _
               modEmissionReportCore.IsSharedNormalRecordFormReportForTest("WLTC"), _
        "E7 and fuel-consumption projects must share the same record-form section."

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
    Dim verificationSheet As Worksheet
    Dim fallbackSheet As Worksheet

    Set workbook = Workbooks.Add(xlWBATWorksheet)
    Set parameterSheet = workbook.Worksheets(1)
    parameterSheet.Name = ChrW$(&H53C2) & ChrW$(&H6570)

    Set verificationSheet = workbook.Worksheets.Add(After:=parameterSheet)
    verificationSheet.Name = "E7-Test" & ChrW$(&H53C2) & ChrW$(&H6570)

    Set fallbackSheet = workbook.Worksheets.Add(After:=verificationSheet)
    fallbackSheet.Name = "SourceTable"
    fallbackSheet.Range("A1").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("53C2,6570")
    fallbackSheet.Range("B1").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("4F01,4E1A,5907,6848")
    fallbackSheet.Range("A2").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "55B7,6CB9,5668,578B,53F7,0020,002A,002A")
    fallbackSheet.Range("B2").Value2 = "FR01"
    fallbackSheet.Range("A3").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "6C27,4F20,611F,5668,578B,53F7,0020,002A,002A")
    fallbackSheet.Range("B3").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "524D,FF1A,004C,0053,0055,0020,0035,002E,0032,002F,540E,FF1A,004C,0053,0046,0020,0036")
    fallbackSheet.Range("A4").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "55B7,6CB9,6CF5,578B,53F7,0020,002A,002A")
    fallbackSheet.Range("B4").Value2 = "N/A"
    fallbackSheet.Range("A5").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "53D1,52A8,673A,6392,91CF,0020,002A,002A")
    fallbackSheet.Range("B5").Value2 = "1498ml"
    verificationSheet.Range("C5").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("53C2,6570")
    verificationSheet.Range("F5").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("4F01,4E1A,5907,6848")
    verificationSheet.Range("I5").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("68C0,67E5,7ED3,679C")
    verificationSheet.Range("C6").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "6700,5927,51C0,529F,7387,002F,8F6C,901F,FF08,006B,0057,002F,0028,0072,002F,006D,0069,006E,0029,FF09")
    verificationSheet.Range("F6").Value2 = "170/6000"
    verificationSheet.Range("I6").Value2 = _
        modEmissionReportCore.DecodeUnicodeText("2014,2014")
    verificationSheet.Range("C7").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "9A71,52A8,8F6E,8F6E,80CE,6C14,538B,0028,006B,0050,0061,0029")
    verificationSheet.Range("F7").Value2 = 280
    verificationSheet.Range("I7").Value2 = 280
    verificationSheet.Range("C8").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "0045,0047,0052,578B,53F7")
    verificationSheet.Range("F8").Value2 = "F 01R 00Y 325"
    verificationSheet.Range("I8").Value2 = "F 01R 00Y 325"
    verificationSheet.Range("C9").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "55B7,6CB9,5668,578B,53F7")
    verificationSheet.Range("F9").Value2 = "/"
    verificationSheet.Range("I9").Value2 = "/"
    verificationSheet.Range("C10").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "6C27,4F20,611F,5668,578B,53F7")
    verificationSheet.Range("F10").Value2 = "/"
    verificationSheet.Range("I10").Value2 = "/"
    verificationSheet.Range("C11").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "55B7,6CB9,6CF5,578B,53F7")
    verificationSheet.Range("F11").Value2 = "/"
    verificationSheet.Range("I11").Value2 = "/"
    verificationSheet.Range("C12").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "53D1,52A8,673A,6392,91CF")
    verificationSheet.Range("F12").Value2 = "/"
    verificationSheet.Range("I12").Value2 = "/"
    parameterSheet.Range("B71").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "55B7,6CB9,6CF5,578B,53F7")
    parameterSheet.Range("H71").Value2 = "/"
    parameterSheet.Range("B72").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "55B7,6CB9,5668,578B,53F7")
    parameterSheet.Range("H72").Value2 = "/"
    parameterSheet.Range("B86").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "6C27,4F20,611F,5668,578B,53F7,002F,5916,89C2,53F7")
    parameterSheet.Range("H86").Value2 = "/"
    parameterSheet.Range("B96").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "0045,0047,0052,578B,53F7,002F,5916,89C2,53F7")
    parameterSheet.Range("H96").Value2 = "F 01R 00Y 325"
    parameterSheet.Range("B121").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,68B0,578B,53F7")
    parameterSheet.Range("H121").Value2 = "ATDM08"
    parameterSheet.Range("B122").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,6700,5927,626D,77E9,0028,004E,006D,0029")
    parameterSheet.Range("H122").Value2 = "251 N.m"
    parameterSheet.Range("B123").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,989D,5B9A,529F,7387,002F,8F6C,901F,0028,004B,0077,002F,0028,0072,002F,006D,0069,006E,0029,0029")
    parameterSheet.Range("H123").Value2 = "67 kW / 13000 r/min"
    parameterSheet.Range("O122").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,6700,5927,529F,7387,0028,006B,0057,0029")
    parameterSheet.Range("V122").Value2 = "160 kW"
    parameterSheet.Range("O123").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "7535,52A8,673A,6700,5927,8F6C,901F,0028,0072,002F,006D,0069,006E,0029")
    parameterSheet.Range("V123").Value2 = "18000 r/min"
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
    parameterSheet.Range("H137").Value2 = "1.A 90.75 N"
    parameterSheet.Range("O137").Value2 = "f1=0.9956 N/(km/h)"
    parameterSheet.Range("V137").Value2 = "1.C:0.0266 N/(km/h)^2"

    ' Deliberately place this far away from the historical row 124.
    parameterSheet.Range("B150").Value2 = _
        modEmissionReportCore.DecodeUnicodeText( _
            "529F,7387,63A7,5236,5668,578B,53F7")
    parameterSheet.Range("H150").Value2 = "CTRL-X"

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
