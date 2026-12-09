Attribute VB_Name = "modDeviceExpiryRefreshSelfTest"
Option Explicit

' 受控自测试——设备有效期自动更新模块（票据 02-07 离线验证）
'   02/03: 编号读取、单设备更新闭环
'   04:    同轮多设备去重与范围保护
'   05:    查询或写回失败时保留原值与阻断
'   06:    连续校对重试与缓存一致性
'   07:    适配器框架、时间预算、凭据接口
'
' 受控模拟必须由本模块显式开启（EnableControlledAdapters），
' 结束时恢复默认的真实适配器模式，避免模拟结果流入正式校对。

Private Const FIXTURE_NUMBER_COL As String = "A"   ' 设备编号
Private Const FIXTURE_NAME_COL As String = "B"     ' 设备名称
Private Const FIXTURE_EXPIRY_COL As String = "C"   ' 有效期

' 并排设备表夹具：左表 A/B/C，右表 E/F/G，两张表共用同一表头行
Private Const SIDE_LEFT_NUMBER_COL As String = "A"
Private Const SIDE_LEFT_NAME_COL As String = "B"
Private Const SIDE_LEFT_EXPIRY_COL As String = "C"
Private Const SIDE_RIGHT_NUMBER_COL As String = "E"
Private Const SIDE_RIGHT_NAME_COL As String = "F"
Private Const SIDE_RIGHT_EXPIRY_COL As String = "G"

' 缺列并排夹具：左表 A/B/C 齐全，右表只有 E=名称、F=有效期，没有编号列
Private Const PARTIAL_LEFT_NUMBER_COL As String = "A"
Private Const PARTIAL_LEFT_NAME_COL As String = "B"
Private Const PARTIAL_LEFT_EXPIRY_COL As String = "C"
Private Const PARTIAL_RIGHT_NAME_COL As String = "E"
Private Const PARTIAL_RIGHT_EXPIRY_COL As String = "F"

' 并列双有效期夹具：同一张表 A=设备编号，B=设备名称，C=检定有效期，D=校准有效期
Private Const DUAL_NUMBER_COL As String = "A"
Private Const DUAL_NAME_COL As String = "B"
Private Const DUAL_INSPECT_COL As String = "C"
Private Const DUAL_CALIBRATE_COL As String = "D"

' 国环编号夹具：A=国环设备编号（不得用于查询），B=名称，C=设备编号，D=有效期
Private Const NAT_NATIONAL_COL As String = "A"
Private Const NAT_NAME_COL As String = "B"
Private Const NAT_NUMBER_COL As String = "C"
Private Const NAT_EXPIRY_COL As String = "D"

' ============ 统一入口 ============

' 全部离线自测
Public Function RunAllDeviceExpiryTests() As String
    Dim workbookResult As String
    Dim ticketResult As String
    Dim workflowResult As String
    Dim boundaryResult As String
    Dim baselineResult As String
    Dim parityResult As String
    Dim hiddenRecordResult As String

    workflowResult = modEmissionReportCore.RunDeviceRefreshWorkflowSelfTests()
    workbookResult = RunDeviceExpiryRefreshSelfTests()
    ticketResult = RunTicket07Tests()
    boundaryResult = modEmissionReportCore.RunCalibrationScanBoundarySelfTests()
    baselineResult = modEmissionReportCore.RunCalibrationValidityBaselineSelfTests()
    parityResult = modEmissionReportCore.RunCalibrationValidityParitySelfTests()
    hiddenRecordResult = modEmissionReportCore.RunHiddenRecordSheetRefreshSelfTests()

    RunAllDeviceExpiryTests = _
        "工作簿级校对验证: " & workbookResult & vbCrLf & vbCrLf & _
        "适配器与预算验证: " & ticketResult & vbCrLf & vbCrLf & _
        "正式校对流程验证: " & workflowResult & vbCrLf & vbCrLf & _
        "扫描窗口边界验证: " & boundaryResult & vbCrLf & vbCrLf & _
        "有效期检查基线验证: " & baselineResult & vbCrLf & vbCrLf & _
        "有效期扫描一致性验证: " & parityResult & vbCrLf & vbCrLf & _
        "隐藏记录单不进入自动更新验证: " & hiddenRecordResult
End Function

' 票据 07 测试统一入口
Public Function RunTicket07Tests() As String
    Dim adapterResult As String
    Dim budgetResult As String
    Dim credResult As String
    Dim infoResult As String
    Dim allPass As Boolean

    allPass = True

    adapterResult = RunAdapterControlledTests()
    If Left$(adapterResult, 4) <> "PASS" Then allPass = False

    budgetResult = RunBudgetControlledTests()
    If Left$(budgetResult, 4) <> "PASS" Then allPass = False

    credResult = RunCredentialTests()
    If Left$(credResult, 4) <> "PASS" Then allPass = False

    infoResult = RunAdapterInfoTests()
    If Left$(infoResult, 4) <> "PASS" Then allPass = False

    RunTicket07Tests = IIf(allPass, "PASS", "FAIL") & vbCrLf & _
        "  A. 受控适配器场景: " & adapterResult & vbCrLf & _
        "  B. 时间预算验证: " & budgetResult & vbCrLf & _
        "  C. 凭据接口验证: " & credResult & vbCrLf & _
        "  D. 未就绪分支文档: " & infoResult
End Function

' ============ 工作簿级校对验证 ============

Public Function RunDeviceExpiryRefreshSelfTests() As String

    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim deviceRefreshResult As Boolean
    Dim secondRoundRow As Long
    Dim secondRoundLog As String
    Dim secondRoundCount As Long
    Dim secondRoundResult As Boolean
    Dim testEndDate As Date
    Dim expectedNewDate As Date
    Dim e8d2ExpectedDate As Date
    Dim failureNumber As Long
    Dim failureText As String
    Dim summaryText As String
    Dim actualText As String
    Dim tempReopenPath As String

    On Error GoTo TestFailed

    testEndDate = DateSerial(2024, 6, 15)
    actualText = RunProtectedExpiryWriteSelfTests()
    AssertTest actualText = "PASS", "受保护单元格写回验证：" & actualText
    actualText = RunRetainedExpiryLedgerSelfTests()
    AssertTest actualText = "PASS", "保留日期台账验证：" & actualText
    actualText = RunHeaderAlignmentRefreshSelfTests()
    AssertTest actualText = "PASS", "表头口径对齐验证：" & actualText
    actualText = RunMergedDeviceNumberAndHeaderSelfTests()
    AssertTest actualText = "PASS", "纵向合并编号与双行表头并排边界验证：" & actualText
    expectedNewDate = DateAdd("yyyy", 1, Date)
    ' E8D2 用例必须独立于共用 expectedNewDate：其后 F/G/H 等多处断言以
    ' expectedNewDate 为基准，E8D2 只能读写自己的期望值变量 e8d2ExpectedDate。

    ' ------- 测试 1：编号缺失保留阻断 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        vbNullString, "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-001", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest deviceRefreshResult, "编号缺失时必须保留阻断"
    AssertTest issueCount > 0, "编号缺失时必须计入阻断计数"
    AssertTest outputRow > 5, "编号缺失时必须输出结果行"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "编号缺失时原值必须保留"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "编号缺失时不应发起查询"
    CloseFixture fixtureWorkbook

    ' ------- 测试 2：公式单元格查到新有效期后替换为日期值并登记原公式 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").Formula = "=DATE(2023,1,1)"
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-002", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not recordSheet.Range(FIXTURE_EXPIRY_COL & "2").HasFormula, _
        "公式单元格查到新有效期后应替换为日期值"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "公式单元格应写回计量系统有效期"
    AssertTest Not deviceRefreshResult, "公式单元格替换为有效日期后不应阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "=DATE(2023,1,1)", vbTextCompare) > 0, _
        "公式替换：记录须登记原公式，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 3：受保护单元格不强行写入 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Protect Password:="test"
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-003", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2023, 1, 1), _
        "受保护单元格不得被写入"
    AssertTest deviceRefreshResult, "受保护单元格不写入时仍须阻断"
    recordSheet.Unprotect Password:="test"
    CloseFixture fixtureWorkbook

    ' ------- 测试 4：查询失败保留原值和阻断 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-QUERY-FAIL", "底盘测功机", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-004", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2023, 1, 1), _
        "查询失败时原值必须保留"
    AssertTest deviceRefreshResult, "查询失败时须保留阻断"
    CloseFixture fixtureWorkbook

    ' ------- 测试 5：日期相同不写回但仍阻断 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-SAME-EXPIRED", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-005", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "日期相同时不得写回"
    AssertTest deviceRefreshResult, "日期相同但过期时仍须阻断"
    CloseFixture fixtureWorkbook

    ' ------- 测试 6：一台失败不影响另一台成功 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-QUERY-FAIL", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "NORMAL-DEVICE", "排放分析仪", DateSerial(2020, 6, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-006", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest outputRow >= 7, _
        "多台设备时每台都应有结果行，当前 outputRow=" & CStr(outputRow)
    AssertTest deviceRefreshResult, "单台失败时整体仍须阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "失败设备必须保留原值"
    AssertTest ExpiryValue(recordSheet, 3) = expectedNewDate, _
        "成功设备必须写回新日期"
    AssertTest issueCount = 1, _
        "只应有失败设备计入阻断计数，当前 issueCount=" & CStr(issueCount)
    CloseFixture fixtureWorkbook

    ' ------- 测试 7：同轮同编号只查询一次，多处都更新 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DUP-DEVICE", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "DUP-DEVICE", "底盘测功机", DateSerial(2021, 3, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-007", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "同轮同编号只应查询一次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    AssertTest outputRow >= 7, "同编号的每处位置都应有结果行"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "同编号第一处应更新"
    AssertTest ExpiryValue(recordSheet, 3) = expectedNewDate, _
        "同编号第二处应使用同一查询结果更新"
    CloseFixture fixtureWorkbook

    ' ------- 测试 8：跨轮——首轮查询失败、次轮重新查询 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-QUERY-FAIL", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-008", _
        testEndDate, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "跨轮测试8：首轮查询失败必须阻断"

    PrepareControlledRound secondRoundRow, secondRoundLog, secondRoundCount
    secondRoundRow = outputRow
    secondRoundResult = RunRefresh(recordSheet, resultSheet, "R-008", _
        testEndDate, secondRoundRow, secondRoundLog, secondRoundCount)

    AssertTest secondRoundResult, "跨轮测试8：第二轮仍须阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "跨轮测试8：失败设备在下一轮必须重新查询"
    AssertTest secondRoundRow > outputRow, "跨轮测试8：第二轮必须有新结果行"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "跨轮测试8：第二轮后原值仍必须保留"
    CloseFixture fixtureWorkbook

    ' ------- 测试 9：首轮更新有效后，次轮不再查询 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-RENEWED", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-009", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not deviceRefreshResult, "跨轮测试9：首轮更新成功后不应阻断"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "跨轮测试9：首轮必须写回查询到的新日期"
    AssertTest issueCount = 0, "跨轮测试9：更新成功后不应计入阻断计数"

    PrepareControlledRound secondRoundRow, secondRoundLog, secondRoundCount
    secondRoundRow = outputRow
    secondRoundResult = RunRefresh(recordSheet, resultSheet, "R-009", _
        testEndDate, secondRoundRow, secondRoundLog, secondRoundCount)

    AssertTest Not secondRoundResult, "跨轮测试9：设备已有效时第二轮不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "跨轮测试9：设备已有效时第二轮不应查询"
    AssertTest secondRoundRow = outputRow, _
        "跨轮测试9：设备已有效时第二轮不应新增结果行"
    CloseFixture fixtureWorkbook

    ' ------- 测试 10：相同日期仍过期时次轮仍可重新查询 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-SAME-EXPIRED", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-010", _
        testEndDate, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "跨轮测试10：首轮相同日期过期必须阻断"

    PrepareControlledRound secondRoundRow, secondRoundLog, secondRoundCount
    secondRoundRow = outputRow
    secondRoundResult = RunRefresh(recordSheet, resultSheet, "R-010", _
        testEndDate, secondRoundRow, secondRoundLog, secondRoundCount)

    AssertTest secondRoundResult, "跨轮测试10：第二轮相同日期过期仍须阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "跨轮测试10：仍过期的设备下一轮必须重新查询"
    AssertTest secondRoundRow > outputRow, "跨轮测试10：第二轮必须有新结果行"
    CloseFixture fixtureWorkbook

    ' ------- 测试 11：非日期数字不得被当作有效期 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "电子天平", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    ' 称重次数等普通数字：无日期格式
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").ClearContents
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").NumberFormat = "General"
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").Value = 3
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-011", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not deviceRefreshResult, "普通数字不得被判为过期设备"
    AssertTest outputRow = 5, "普通数字不得产生更新记录"
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "2").Value = 3, _
        "普通数字不得被覆盖"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "普通数字不得触发查询"
    CloseFixture fixtureWorkbook

    ' ------- 测试 12：无设备名称的行不纳入 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", vbNullString, DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-012", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not deviceRefreshResult, "无设备名称的行不得被判为过期设备"
    AssertTest outputRow = 5, "无设备名称的行不得产生更新记录"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "无设备名称的行不得被覆盖"
    CloseFixture fixtureWorkbook

    ' ------- 测试 13：隐藏行不纳入 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Rows(2).Hidden = True
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-013", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not deviceRefreshResult, "隐藏行不得纳入更新范围"
    AssertTest outputRow = 5, "隐藏行不得产生更新记录"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "隐藏行不得被覆盖"
    CloseFixture fixtureWorkbook

    ' ------- 测试 14：受控模式未获写回夹具时必须保留阻断 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    outputRow = 5
    issueLog = vbNullString
    issueCount = 0

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-013B", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest deviceRefreshResult, "受控模式未获写回夹具时必须阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "受控模式未获写回夹具时不得写入模拟日期"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "受控适配器", vbTextCompare) > 0 And _
        InStr(1, summaryText, "不得写回", vbTextCompare) > 0, _
        "受控模式结果必须登记来源和拒绝写回，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 15：未开启受控模拟时不得出现模拟成功 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)

    ' 默认真实适配器模式：认证与查询未就绪
    modQueryAdapter.EnableRealAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    outputRow = 5
    issueLog = vbNullString
    issueCount = 0

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-014", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest deviceRefreshResult, "真实适配器未就绪时必须保留阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), _
        "真实适配器未就绪时不得写入任何日期"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "真实适配器模式下不得调用受控模拟查询"
    ' 未就绪的具体原因取决于本机环境：没部署桥接=适配器未就绪，
    ' 部署了没配账号=缺凭据，配了账号但连不上内网=网络超时。
    ' 本测试断言的是不变式：记录里必须写明原因并保留阻断，不能只丢一个空结论。
    ' 注意：本机已配置真实账号时，这一步会真的发起一次查询，耗时取决于网络。
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "适配器未就绪", vbTextCompare) > 0 Or _
        InStr(1, summaryText, "查询失败", vbTextCompare) > 0, _
        "正式校对结果应记录未就绪原因，当前=" & summaryText
    AssertTest InStr(1, summaryText, "阻断", vbTextCompare) > 0, _
        "未就绪时必须保留阻断结论，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 16：并排设备表各取各的编号 ----------------
    Set fixtureWorkbook = CreateSideBySideFixture( _
        "NORMAL-DEVICE", "底盘测功机", DateSerial(2020, 1, 1), _
        "DEV-QUERY-FAIL", "排放分析仪", DateSerial(2020, 3, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-015", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest CDate(recordSheet.Range(SIDE_LEFT_EXPIRY_COL & "2").Value) = expectedNewDate, _
        "并排设备表：左表应按本表编号查询并更新"
    AssertTest CDate(recordSheet.Range(SIDE_RIGHT_EXPIRY_COL & "2").Value) = DateSerial(2020, 3, 1), _
        "并排设备表：右表必须按本表编号查询，查询失败时保留原值"
    AssertTest deviceRefreshResult, "并排设备表：右表查询失败时须保留阻断"
    AssertTest issueCount = 1, _
        "并排设备表：只应右表计入阻断计数，当前 issueCount=" & CStr(issueCount)
    CloseFixture fixtureWorkbook

    ' ------- 测试 17：预算耗尽不得丢弃同轮已查到的结果 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DUP-DEVICE", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "DUP-DEVICE", "底盘测功机", DateSerial(2021, 3, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    ' 先只处理第 2 行，让本轮缓存里存下 DUP-DEVICE 的成功结果
    deviceRefreshResult = RunRefreshSection(recordSheet, resultSheet, "R-016", _
        testEndDate, 1, 2, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "预算测试17：首个区段必须写回查询到的新日期"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "预算测试17：首个区段应发起一次查询"

    ' 同一轮内预算耗尽：不得再发起新查询，但缓存里已有的成功结果必须继续使用
    modQueryAdapter.StartRoundBudget 0
    deviceRefreshResult = RunRefreshSection(recordSheet, resultSheet, "R-016", _
        testEndDate, 1, 20, outputRow, issueLog, issueCount)

    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "预算测试17：预算耗尽后不得发起新查询"
    AssertTest ExpiryValue(recordSheet, 3) = expectedNewDate, _
        "预算测试17：预算耗尽也必须复用同轮已查到的结果"
    AssertTest Not deviceRefreshResult, _
        "预算测试17：复用同轮成功结果后不应阻断"
    CloseFixture fixtureWorkbook

    ' ------- 测试 18：更新记录必须登记查询时间 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "NORMAL-DEVICE", "底盘测功机", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "DEV-QUERY-FAIL", "排放分析仪", DateSerial(2020, 6, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-017", _
        testEndDate, outputRow, issueLog, issueCount)

    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "查询时间：", vbTextCompare) > 0, _
        "更新成功的记录必须登记查询时间，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "查询时间：", vbTextCompare) > 0, _
        "查询失败的记录同样必须登记查询时间，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 19：国环设备编号不得用于查询 ----------------
    Set fixtureWorkbook = CreateNationalNumberFixture( _
        "NORMAL-DEVICE", "底盘测功机", "DEV-QUERY-FAIL", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-018", _
        testEndDate, outputRow, issueLog, issueCount)

    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "DEV-QUERY-FAIL", vbTextCompare) > 0, _
        "取号必须使用设备编号列，当前=" & summaryText
    AssertTest InStr(1, summaryText, "NORMAL-DEVICE", vbTextCompare) = 0, _
        "取号不得使用国环设备编号列，当前=" & summaryText
    AssertTest CDate(recordSheet.Range(NAT_EXPIRY_COL & "2").Value) = DateSerial(2020, 1, 1), _
        "按设备编号查询失败时必须保留原值"
    AssertTest deviceRefreshResult, "按设备编号查询失败时须保留阻断"
    CloseFixture fixtureWorkbook

    ' ------- 测试 20：非 RDE 区段编号原样送查，不剥离 PEMS 后缀、不截取前缀 ----------------
    ' 未传记录单类别即非 RDE 区段：即使编号长得像车载排放部件编号，也不得按前缀归组
    Set fixtureWorkbook = CreateDeviceFixture( _
        "VMJ9GFUB-GS/" & vbLf & "200702CL/" & vbLf & "8060HT2286/" & vbLf & "AA19093838", _
        "车载颗粒物排放测试系统", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "VMJ9GFUB-PN", "车载式排放PN测试仪", DateSerial(2020, 2, 1)
    ' 非 RDE 编号一律原样送查：数字结尾的是独立设备，斜杠是编号本身的一部分
    AppendDeviceRow recordSheet, 4, "12100051-2", "电子天平", DateSerial(2020, 3, 1)
    AppendDeviceRow recordSheet, 5, "51527065/0221", "轮胎气压表", DateSerial(2020, 4, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-019", _
        testEndDate, outputRow, issueLog, issueCount)

    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：VMJ9GFUB-GS/", vbTextCompare) > 0, _
        "多段编号必须原样送查，不得截取前缀，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：VMJ9GFUB-PN;", vbTextCompare) > 0, _
        "部件后缀编号必须原样送查，不得剥离后缀，当前=" & summaryText
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 4, _
        "四个编号各不相同，同轮各查一次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    summaryText = CStr(resultSheet.Cells(7, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：12100051-2;", vbTextCompare) > 0, _
        "以数字结尾的编号必须原样保留，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(8, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：51527065/0221;", vbTextCompare) > 0, _
        "非 RDE 编号含斜杠时必须原样保留，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 21：并排表右表缺编号列时不得借用左表编号 ----------------
    Set fixtureWorkbook = CreatePartialSideBySideFixture( _
        "NORMAL-DEVICE", "底盘测功机", DateSerial(2020, 1, 1), _
        "排放分析仪", DateSerial(2020, 3, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-020", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest CDate(recordSheet.Range(PARTIAL_LEFT_EXPIRY_COL & "2").Value) = _
        expectedNewDate, "缺列并排表：左表应按本表编号查询并更新"
    AssertTest CDate(recordSheet.Range(PARTIAL_RIGHT_EXPIRY_COL & "2").Value) = _
        DateSerial(2020, 3, 1), _
        "缺列并排表：右表没有编号列时必须保留原值，不得写入左表设备的日期"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "缺列并排表：右表不得借左表编号发起查询，当前查询次数=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    AssertTest deviceRefreshResult, "缺列并排表：右表缺编号必须保留阻断"
    AssertTest issueCount = 1, _
        "缺列并排表：右表缺编号应计入一条阻断，当前 issueCount=" & CStr(issueCount)
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "未填设备编号", vbTextCompare) > 0, _
        "缺列并排表：右表应登记未填设备编号，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 22：同一张表并列两个有效期列仍按本表编号查询 ----------------
    Set fixtureWorkbook = CreateDualExpiryFixture( _
        "NORMAL-DEVICE", "底盘测功机", DateSerial(2020, 1, 1), DateSerial(2020, 2, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-021", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest CDate(recordSheet.Range(DUAL_INSPECT_COL & "2").Value) = expectedNewDate, _
        "并列双有效期：检定有效期应按本表编号更新"
    AssertTest CDate(recordSheet.Range(DUAL_CALIBRATE_COL & "2").Value) = expectedNewDate, _
        "并列双有效期：校准有效期应按本表编号更新"
    AssertTest Not deviceRefreshResult, _
        "并列双有效期：编号可读且新日期有效时不应阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "NORMAL-DEVICE", vbTextCompare) > 0, _
        "并列双有效期：第二个有效期列不得把本表编号判成跨表，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 A：最新校准发生在检测结束日之后，不得追溯替换 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2024, 6, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE-CAL", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2024, 6, 1), _
        "校准晚于检测结束日：不得写回新有效期"
    AssertTest deviceRefreshResult, "校准晚于检测结束日：必须阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "校准晚于检测结束日：记录须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2024-06-15", vbTextCompare) > 0, _
        "校准晚于检测结束日：记录须写明检测结束日期，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2024-06-01", vbTextCompare) > 0, _
        "校准晚于检测结束日：记录须写明原有效期，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 B：计量系统最新有效期仍早于检测结束日，不替换 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-STILL-EXPIRED", "电子天平", DateSerial(2023, 6, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-STILL-EXPIRED", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2023, 6, 1), _
        "最新有效期仍早于检测结束日：不得写回"
    AssertTest deviceRefreshResult, "最新有效期仍早于检测结束日：必须阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "最新有效期仍早于检测结束日：记录须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2024-01-01", vbTextCompare) > 0, _
        "最新有效期仍早于检测结束日：记录须写明计量系统有效期，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 C：计量系统未返回校准日期，无法确认则不替换 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-NO-CAL-DATE", "电子天平", DateSerial(2024, 6, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-NO-CAL-DATE", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2024, 6, 1), _
        "无校准日期：不得写回"
    AssertTest deviceRefreshResult, "无校准日期：必须阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "CALIBRATION_DATE_UNAVAILABLE", vbTextCompare) > 0, _
        "无校准日期：记录须标记 CALIBRATION_DATE_UNAVAILABLE，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 D：校准早于检测结束日且有效期覆盖检测日，允许替换并写明依据 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "电子天平", DateSerial(2024, 6, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-VALID-AT-TEST", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "检测当日有效：应写回计量系统有效期"
    AssertTest Not deviceRefreshResult, "检测当日有效：不应阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "2000-01-01", vbTextCompare) > 0, _
        "检测当日有效：记录须写明最近校准日期，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2024-06-01", vbTextCompare) > 0, _
        "检测当日有效：记录须写明原有效期，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 21：前导零必须保留——文本单元格与全零数字格式 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "0045502987", "电子天平", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    ' 列宽不足时单元格只显示 ####，这一行专门压住"按全零格式自行补零"的兜底分支
    recordSheet.Columns(FIXTURE_NUMBER_COL).ColumnWidth = 4
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").NumberFormat = "@"
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "0045502987"
    AppendDeviceRow recordSheet, 3, "placeholder", "电子天平", DateSerial(2020, 2, 1)
    recordSheet.Range(FIXTURE_NUMBER_COL & "3").NumberFormat = "0000000000"
    recordSheet.Range(FIXTURE_NUMBER_COL & "3").Value2 = 45502987
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-021", _
        testEndDate, outputRow, issueLog, issueCount)

    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：0045502987;", vbTextCompare) > 0, _
        "文本编号必须原样保留前导零，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：0045502987;", vbTextCompare) > 0, _
        "全零数字格式显示的前导零必须保留，当前=" & summaryText
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "两行解析为同一出厂编号，同轮只查一次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' ------- 测试 21B：补零格式不止全零一种，编号按单元格显示的原样取 ------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "0045502987", "电子天平", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Columns(FIXTURE_NUMBER_COL).ColumnWidth = 24
    ' 记录单里常见的补零格式带对齐占位，不是纯全零格式
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").NumberFormat = "0000000000_ "
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = 45502987
    AppendDeviceRow recordSheet, 3, "placeholder", "电子天平", DateSerial(2020, 2, 1)
    ' 千分位属于显示装饰而非编号的一部分，不得跟着进出厂编号
    recordSheet.Range(FIXTURE_NUMBER_COL & "3").NumberFormat = "#,##0"
    recordSheet.Range(FIXTURE_NUMBER_COL & "3").Value2 = 12100051
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-021B", _
        testEndDate, outputRow, issueLog, issueCount)

    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：0045502987;", vbTextCompare) > 0, _
        "补零格式显示的前导零必须保留，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：12100051;", vbTextCompare) > 0, _
        "千分位不得混进出厂编号，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 21C：自定义补零格式遇窄列只给 ####，按格式位数自行补零 -------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "0045502987", "电子天平", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    ' 列宽不足时 .Text 只给 ####，显示路径不可用，必须走格式兜底
    recordSheet.Columns(FIXTURE_NUMBER_COL).ColumnWidth = 4
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").NumberFormat = "0000000000_ "
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = 45502987
    AppendDeviceRow recordSheet, 3, "placeholder", "电子天平", DateSerial(2020, 2, 1)
    ' 千分位不是纯补零格式，窄列下同样拿不到显示文本，只能按数值字面值取
    recordSheet.Range(FIXTURE_NUMBER_COL & "3").NumberFormat = "#,##0"
    recordSheet.Range(FIXTURE_NUMBER_COL & "3").Value2 = 12100051
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-021C", _
        testEndDate, outputRow, issueLog, issueCount)

    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：0045502987;", vbTextCompare) > 0, _
        "窄列补零格式必须按格式位数自行补零，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：12100051;", vbTextCompare) > 0, _
        "千分位格式窄列下按数值字面值取，不得补零或带分隔符，当前=" & summaryText
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 2, _
        "两个不同编号各查一次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' ------- 测试 E：共享记录单先晚后早——较早报告仍须按自身试验结束日判定 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        Date, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "先晚后早：较晚报告校准日不晚于其试验结束日，应更新且不阻断"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, "先晚后早：较晚报告应写回新有效期"

    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "先晚后早：较早报告不得因本轮写回而跳过判定，必须阻断"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "先晚后早：较早报告须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest InStr(1, summaryText, "R-LATE", vbTextCompare) > 0, _
        "先晚后早：记录须写明本轮由哪份报告更新，当前=" & summaryText
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, "先晚后早：较晚报告写回的有效期应保留"

    ' 下一轮校对：轮次状态已清空，单元格里是新有效期，较早报告不会再被判为过期，
    ' 只有工作簿写回台账能让它继续按自身试验结束日复判（审查 2026-09-16 第 1 项）
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "跨轮：下一轮校对必须保留较早报告的阻断"
    AssertTest outputRow > secondRoundRow, "跨轮：下一轮仍须登记一条复判记录"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "跨轮：复判走台账，不应重新发起查询，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0 And _
        InStr(1, summaryText, "R-LATE", vbTextCompare) > 0, _
        "跨轮：记录须写明由 R-LATE 更新且仍标记检测时已过期，当前=" & summaryText
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, "跨轮：不得改动已写回的有效期"

    ' 有效期被人工改过之后台账失效：不得再凭旧依据阻断
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").Value = DateSerial(2030, 1, 1)
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "台账失效：单元格被改过后不得再按旧依据阻断"
    AssertTest outputRow = secondRoundRow, "台账失效：不应再登记共享判定记录"
    CloseFixture fixtureWorkbook

    ' ------- 测试 E2：结构调整不等于人工修改——插行、改名后仍保留阻断 ----------------
    ' 审查 2026-09-16 第 1 项：台账位置改由随结构调整的锚点引用给出
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        Date, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "插行：较晚报告应先写回新有效期"

    ' 设备上方插入一行：设备与有效期都没有变，只是整行下移
    recordSheet.Rows(2).Insert
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "插行：位置下移不得让较早报告的阻断丢失"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "插行：复判走台账，不应重新发起查询，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "E").Value2)
    AssertTest InStr(1, summaryText, "C3", vbTextCompare) > 0, _
        "插行：记录位置须跟到当前单元格，当前=" & summaryText
    AssertTest ExpiryValue(recordSheet, 3) = expectedNewDate, "插行：不得改动已写回的有效期"

    ' 工作表改名：台账键里登记的表名已失效，位置仍须由锚点给出
    recordSheet.Name = "新记录单"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "改名：工作表改名不得让较早报告的阻断丢失"
    AssertTest outputRow > secondRoundRow, "改名：仍须登记一条复判记录"
    CloseFixture fixtureWorkbook

    ' ------- 测试 E3：历史台账不得绕过当前校对范围 ----------------
    ' 审查 2026-09-16 第 3 项：复判复用设备扫描的隐藏行列与有效输出范围口径
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        Date, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "范围：较晚报告应先写回新有效期"

    ' 设备行隐藏：隐藏行不参与校对，历史记录同样不得产生结论
    recordSheet.Rows(2).Hidden = True
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "隐藏行：隐藏的设备行不得凭台账阻断"
    AssertTest outputRow = secondRoundRow, "隐藏行：不应登记共享判定记录"
    recordSheet.Rows(2).Hidden = False

    ' 打印范围排除有效期列：该单元格已不在有效输出范围内
    recordSheet.PageSetup.PrintArea = "$A$1:$B$20"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "打印范围：有效期列被排除后不得凭台账阻断"
    AssertTest outputRow = secondRoundRow, "打印范围：不应登记共享判定记录"

    ' 恢复范围后台账仍在：结论跟着校对范围回来，不是被永久丢弃
    recordSheet.PageSetup.PrintArea = vbNullString
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "范围恢复：重新进入校对范围后必须恢复阻断"
    AssertTest outputRow > secondRoundRow, "范围恢复：须重新登记复判记录"
    CloseFixture fixtureWorkbook

    ' ------- 测试 E4：1904 日期系统工作簿——台账跨轮仍然有效 ----------------
    ' 审查 2026-09-16 第 2 项：单元格序列须换算到 VBA 日期基准再与台账比较
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2023, 1, 1), True)
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        Date, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "1904：较晚报告应先写回新有效期"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "1904：写回的有效期应为新日期"

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "1904：日期基准不同不得让台账失效，必须保留阻断"
    AssertTest outputRow > secondRoundRow, "1904：仍须登记一条复判记录"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "1904：复判走台账，不应重新发起查询，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' ------- 测试 E5：设备更换——不得继续套用旧设备的校准依据 ----------------
    ' 审查 2026-09-16 第 4 项：台账复判须按当前行重新核对设备编号
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        Date, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "换设备：较晚报告应先写回新有效期"

    ' 同一行换成另一台设备，有效期数值保持不变——只比日期是看不出来的
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "NEW-DEVICE"
    recordSheet.Range(FIXTURE_NAME_COL & "2").Value2 = "替换设备"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "换设备：不得按旧设备的校准依据阻断"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "DEV-LATE-CAL", vbTextCompare) = 0, _
        "换设备：不应登记旧设备的共享判定记录，当前=" & summaryText

    ' 设备名称被清空：该行已不是需校验的设备行，历史记录同样不得产生结论
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "DEV-LATE-CAL"
    recordSheet.Range(FIXTURE_NAME_COL & "2").ClearContents
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "名称清空：该行不再参与校准判定，不得阻断"
    AssertTest outputRow = secondRoundRow, "名称清空：不应登记共享判定记录"

    ' 换回原设备：台账在换成替换设备时已解绑并清除旧依据，换回原设备须重新核验查询并阻断
    recordSheet.Range(FIXTURE_NAME_COL & "2").Value2 = "电子天平"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "换回原设备：重新核验后校准日晚于检测日必须阻断"
    AssertTest outputRow > secondRoundRow, "换回原设备：须重新登记复判记录"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "换回原设备：因台账此前已绑定替换设备，换回旧设备须发起核验查询，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' ------- 测试 E6：同一套 RDE 设备换部件行——主机前缀不变，阻断不得丢 ----------------
    ' 审查 2026-09-16 第 1 项：台账身份按“这一行现在会用哪个编号去查”判定，
    ' RDE 区段同一套 PEMS 的各部件行解析出同一主机前缀，共用同一份校准依据
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL-GS", "车载式排放气体分析仪", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-LATE", _
        Date, "RDE", outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "RDE 换部件：较晚报告应先按主机前缀写回新有效期"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "RDE 换部件：应写回前缀查询到的有效期"

    ' 同一行改填同一套设备的另一个部件编号：主机前缀没变，校准依据仍是同一份
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "DEV-LATE-CAL-PN"
    recordSheet.Range(FIXTURE_NAME_COL & "2").Value2 = "车载式排放PN测试仪"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-EARLY", _
        Date - 1, "RDE", outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, _
        "RDE 换部件：同一套设备换部件编号不得让较早报告的阻断丢失"
    AssertTest outputRow > secondRoundRow, "RDE 换部件：仍须登记一条复判记录"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "RDE 换部件：复判走台账，不应重新发起查询，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "RDE 换部件：须仍标记检测时已过期，当前=" & summaryText
    AssertTest InStr(1, summaryText, "设备：DEV-LATE-CAL-PN;", vbTextCompare) > 0, _
        "RDE 换部件：记录须写当前行读到的出厂编号，当前=" & summaryText

    ' 换成另一套设备：主机前缀变了，旧依据不再成立
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "OTHER-SET-PN"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-EARLY", _
        Date - 1, "RDE", outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, _
        "RDE 换整套：主机前缀不同不得沿用旧设备的校准依据"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "DEV-LATE-CAL", vbTextCompare) = 0, _
        "RDE 换整套：不应登记旧设备的共享判定记录，当前=" & summaryText

    ' 非 RDE 区段：同样的两个编号不归组，仍按整串出厂编号比对
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "DEV-PLAIN-OK"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-PLAIN-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, _
        "非 RDE 区段：前缀归组规则不生效，整串编号不同不得沿用旧依据"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "DEV-LATE-CAL", vbTextCompare) = 0, _
        "非 RDE 区段：不应登记共享判定记录，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 E7：同一单元格多次自动更新——按试验结束日挑校准区间 ----------------
    ' 审查 2026-09-16 第 2 项：只保留最新一次校准区间，会把试验结束日落在更早区间里的
    ' 报告误判为检测时已过期。DEV-RECAL 夹具先后给出两段区间：
    '   第一段 2024-01-01 校准，有效期 2025-12-31
    '   第二段 2026-03-01 校准，有效期 2028-12-31
    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-RECAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    ' 第一次自动更新：试验结束日落在第一段区间里
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-FIRST", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "多次更新：第一段区间覆盖首份报告，不应阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "多次更新：应写回第一段区间的有效期"

    ' 第二次自动更新：设备重新校准，同一单元格被改写成第二段区间的有效期
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-SECOND", _
        DateSerial(2027, 6, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "多次更新：第二段区间覆盖第二份报告，不应阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2028, 12, 31), _
        "多次更新：应写回第二段区间的有效期"

    ' 复判试验结束日落在第一段区间里的报告：不得拿第二次校准日期判它过期
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-MIDDLE", _
        DateSerial(2025, 6, 2), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, _
        "多次更新：试验结束日落在第一段区间内，设备检测当日有效，不得阻断"
    AssertTest outputRow > secondRoundRow, "多次更新：仍须登记一条复判记录"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) = 0, _
        "多次更新：不得按第二次校准日期判为检测时已过期，当前=" & summaryText
    AssertTest InStr(1, summaryText, "R-FIRST", vbTextCompare) > 0, _
        "多次更新：记录须写明依据的是 R-FIRST 那次更新，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2028-12-31", vbTextCompare) > 0, _
        "多次更新：记录须补一句单元格现值，当前=" & summaryText

    ' 两段区间之间的空档：设备当时确实没有有效校准，仍须阻断
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-GAP", _
        DateSerial(2026, 1, 15), outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, _
        "多次更新：试验结束日落在两段区间的空档里，必须阻断"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "多次更新：空档须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "多次更新：复判走台账，不应重新发起查询，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' ------- 测试 E8：更换设备后不得沿用旧设备的校准区间 (P1) ----------------
    ' 审查 2026-09-16 第 3 轮：设备 A 写回后，同一单元格换为设备 B 并再次写回；
    ' 设备 B 首次校准日晚于较早报告的试验结束日，复判时绝不得沿用设备 A 的区间而误放行。
    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-RECAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-A", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "设备更换：设备 A 覆盖首份报告，不应阻断"

    ' 更换设备为 DEV-LATE-CAL（不再手动重置 C2 有效期，严格模拟残留设备 A 写回日期）
    recordSheet.Range("A2").Value2 = "DEV-LATE-CAL"

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-B-LATE", _
        DateAdd("yyyy", 1, Date), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "设备更换：设备 B 覆盖最新报告，不应阻断"

    ' 核对较早报告 (2025-06-02)：设备 B 首次校准日为今天，在 2025 年未校准，必须阻断！
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-B-EARLY", _
        DateSerial(2025, 6, 2), outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "设备更换：设备 B 在检测时不具备有效校准，必须阻断"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "设备更换：必须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest InStr(1, summaryText, "DEV-LATE-CAL", vbTextCompare) > 0, _
        "设备更换：记录须显示当前设备 B 编号，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 E8B：仅换编号未碰有效期且直接核对较早报告，强制查询并阻断 (方案 A) ----
    ' 审查 2026-09-16 第 4 轮：设备 A 写回未来有效期 2025-12-31；用户仅将编号改为 DEV-LATE-CAL，
    ' 未碰有效期单元格（仍为 2025-12-31），直接针对 2025-06-02 报告运行校对。
    ' DEV-LATE-CAL 首次校准日为今天，在 2025 年未校准。
    ' 修复前：扫描视为未过期、台账被跳过，queries=0, issues=0，错误放行。
    ' 修复后：检测到台账身份变更，强制查询 DEV-LATE-CAL 并触发 EXPIRED_AT_TEST_DATE 阻断。
    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-RECAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-A", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "设备更换 E8B：设备 A 覆盖首份报告，不应阻断"
    AssertTest DateDiff("d", CDate(recordSheet.Range("C2").Value), DateSerial(2025, 12, 31)) = 0, _
        "设备更换 E8B：设备 A 应成功写回 2025-12-31"

    ' 用户仅更换设备编号为 DEV-LATE-CAL，完全不修改 C2
    recordSheet.Range("A2").Value2 = "DEV-LATE-CAL"

    ' 直接核对 2025-06-02 报告
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-B-DIRECT-EARLY", _
        DateSerial(2025, 6, 2), outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "设备更换 E8B：仅换编号未改日期时，新设备必须强制核对并阻断"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "设备更换 E8B：必须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest InStr(1, summaryText, "DEV-LATE-CAL", vbTextCompare) > 0, _
        "设备更换 E8B：记录须显示当前设备 B 编号，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 E8C：同日期换设备后台账绑定新设备 (P2) ----------------
    ' 审查 2026-09-16 第 5 轮：设备 A 写回未来有效期；用户仅将编号换为设备 B，
    ' B 查询返回相同有效期且通过检测当日校验。
    ' 修复前：同日期分支直接返回，未调用台账登记，导致旧设备 A 身份保留，下一轮仍被强制查询，
    '         当查询预算设为 0ms 时直接阻断并报“整轮查询预算耗尽”。
    ' 修复后：同日期换设备成功绑定新设备台账并持久化；下一轮查询次数为 0 且不阻断；
    '         0ms 预算下不阻断；存盘重开后仍不查询；检测当日无效时仍阻断；RDE 同前缀换部件不误判。
    tempReopenPath = Environ$("TEMP") & "\same_date_reopen_selftest.xlsx"
    If Len(Dir$(tempReopenPath)) > 0 Then Kill tempReopenPath

    ' 1) 初始：设备 A (DEV-DEVICE-A) 写回未来有效期（默认受控适配器返回 DateAdd("yyyy", 1, Date)）
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-DEVICE-A", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-A", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C：设备 A 首轮应写回且不阻断"
    AssertTest DateDiff("d", CDate(recordSheet.Range("C2").Value), DateAdd("yyyy", 1, Date)) = 0, _
        "同日期换设备 E8C：设备 A 应写回未来日期"

    ' 2) 用户仅将设备编号改为 DEV-DEVICE-B（其受控查询结果同样为 DateAdd("yyyy", 1, Date)）
    recordSheet.Range("A2").Value2 = "DEV-DEVICE-B"

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-B-SAME", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C：设备 B 查询同日期应不阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "同日期换设备 E8C：换设备当轮应核验查询一次新设备 B，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())

    ' 3) 下一轮未修改任何内容：查询次数必须为 0 且不阻断
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-NEXT-ROUND", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C：下一轮未修改任何内容不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "同日期换设备 E8C：台账已绑定新设备 B，下一轮查询次数须为 0，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())

    ' 4) 模拟整轮预算 0ms：因查询次数为 0，绝不能触发“预算耗尽”严重度 2 阻断
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    modQueryAdapter.StartRoundBudget 0
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-ZERO-BUDGET", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C：预算 0ms 下因无需查询，不得阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "同日期换设备 E8C：预算 0ms 下查询次数仍须为 0"

    ' 5) 保存并重新打开工作簿：复判走台账，仍不查询且不阻断
    fixtureWorkbook.SaveAs Filename:=tempReopenPath, FileFormat:=xlOpenXMLWorkbook
    CloseFixture fixtureWorkbook

    Set fixtureWorkbook = Application.Workbooks.Open(tempReopenPath)
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-REOPEN-SAME", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C：存盘重开后不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "同日期换设备 E8C：存盘重开后台账生效，查询次数须为 0，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook
    If Len(Dir$(tempReopenPath)) > 0 Then Kill tempReopenPath

    ' 6) 同日期但检测当日无效时仍阻断（且不得更新台账）：
    '    DEV-DEVICE-A 写回未来有效期，用户换为 DEV-LATE-CAL；
    '    DEV-LATE-CAL 查询有效期同为 DateAdd("yyyy", 1, Date)，但校准日为今天(> 2024-06-15)；
    '    必须触发 EXPIRED_AT_TEST_DATE 阻断，且台账不被绑定。
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-DEVICE-A", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-DEVICE-A", _
        DateSerial(2024, 1, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C-无效：设备 A 首轮应写回"

    ' 换为 DEV-LATE-CAL，未动有效期（同为 DateAdd("yyyy", 1, Date)），核对早于今天的报告
    recordSheet.Range("A2").Value2 = "DEV-LATE-CAL"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE-CAL-SAME", _
        DateSerial(2024, 6, 15), outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "同日期换设备 E8C-无效：校准日晚于检测日必须阻断"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) > 0, _
        "同日期换设备 E8C-无效：必须标记 EXPIRED_AT_TEST_DATE，当前=" & summaryText
    AssertTest InStr(1, summaryText, "DEV-LATE-CAL", vbTextCompare) > 0, _
        "同日期换设备 E8C-无效：记录须显示 DEV-LATE-CAL，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' 7) RDE 同主机前缀换部件不被误判为换设备：
    '    VMJ9GFUB-GS 写回未来日期，改填同套 VMJ9GFUB-PN，不误判为换设备，下一轮查询次数为 0
    Set fixtureWorkbook = CreateDeviceFixture( _
        "VMJ9GFUB-GS", "车载式排放气体分析仪", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-GS", _
        Date, "RDE", outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C-RDE：GS 部件应正常写回"

    ' 改填同一套主机前缀的 PN 部件
    recordSheet.Range("A2").Value2 = "VMJ9GFUB-PN"
    recordSheet.Range("B2").Value2 = "车载式排放PN测试仪"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-PN", _
        Date, "RDE", outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "同日期换设备 E8C-RDE：同主机前缀不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "同日期换设备 E8C-RDE：同前缀换部件不被误判为换设备，不应发起查询，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' ------- 测试 E8D：文本格式单元格在同日期换设备与重开后台账保留 (P1 修复) ----------------
    ' 审查 2026-09-17 P1 缺陷：单元格为文本格式（NumberFormat = "@"）或文本输入日期，
    ' 同日期换设备或写回后，存盘并重新打开工作簿，TryReadCellDateSerial 须正确解析文本日期，
    ' 不得将有效台账误判为失效并从工作簿隐藏定义名称中删除。
    tempReopenPath = Environ$("TEMP") & "\text_cell_reopen_selftest.xlsx"
    If Len(Dir$(tempReopenPath)) > 0 Then Kill tempReopenPath

    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-DEVICE-A", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range("C2").NumberFormat = "@"
    recordSheet.Range("C2").Value = "2023-01-01"
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-TEXT-A", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "文本单元格 E8D：首轮应写回且不阻断"

    recordSheet.Range("A2").Value2 = "DEV-DEVICE-B"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-TEXT-B-SAME", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "文本单元格 E8D：同日期换设备应不阻断"

    fixtureWorkbook.SaveAs Filename:=tempReopenPath, FileFormat:=xlOpenXMLWorkbook
    CloseFixture fixtureWorkbook

    Set fixtureWorkbook = Application.Workbooks.Open(tempReopenPath)
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-TEXT-REOPEN", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "文本单元格 E8D：存盘重开后台账保留，不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "文本单元格 E8D：存盘重开后台账生效，查询次数须为 0，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook
    If Len(Dir$(tempReopenPath)) > 0 Then Kill tempReopenPath

    ' ------- 测试 E8D2：普通格式单元格手工输入文本日期，台账重开保留 (P1 修复补例) ----------------
    ' 审查 2026-09-17 补例：非文本格式（General）单元格以撇号前缀手工输入文本日期，
    ' 扫描与台账读取同样走 vbString 分支：首轮按过期识别并写回；换设备走同日期换设备流程
    ' （新设备不能沿用旧设备依据，按 Round3SameDateReplace step2 同口径自证查询一次，
    ' 返回同日不写回不阻断）；存盘重开后台账保留，不再查询。
    ' 注意：夹具 AppendDeviceRow 已把 C 列设为 yyyy-mm-dd 且从未复位，若直接
    ' 写撇号文本，用例就不是注释口径的「General 单元格」；因此两个手输点都必须
    ' 先显式复位 NumberFormat = "General"。首轮写回会把 C2 变成真实日期序列
    ' （Excel 自动套日期格式），重录前同样先复位 General。
    ' 第三轮补强：首轮手输文本改为非 ISO 的「月/日/四位年」写法 1/31/2023。
    ' 此前用 yyyy-mm-dd，改动前 ExtractDatesFromText 就已接走，走不到新增的
    ' 无歧义文本日期分支；1/31/2023 的两段中 31 > 12，月日位置唯一，必须由
    ' TryParseUnambiguousTextDate 解析为 2023-01-31（与机器区域设置无关）。
    ' 本用例的期望值一律读写 e8d2ExpectedDate，不得触碰共用 expectedNewDate。
    tempReopenPath = Environ$("TEMP") & "\manual_text_cell_reopen_selftest.xlsx"
    If Len(Dir$(tempReopenPath)) > 0 Then Kill tempReopenPath

    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-DEVICE-A", "电子天平", DateSerial(2023, 1, 31))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range("C2").NumberFormat = "General"
    recordSheet.Range("C2").Value = "'1/31/2023"
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-MTEXT-A", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "手输文本日期 E8D2：首轮应写回且不阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "手输文本日期 E8D2：首轮应恰好查询一次，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    e8d2ExpectedDate = recordSheet.Range("C2").Value
    AssertTest DateDiff("d", e8d2ExpectedDate, DateAdd("yyyy", 1, Date)) = 0, _
        "手输文本日期 E8D2：首轮写回值须等于受控查询返回的未来有效期，当前=" & _
        Format$(e8d2ExpectedDate, "yyyy-mm-dd")

    ' 改换设备并手工重录同一日期的文本，台账比对仍应按文本解析日期保留。
    ' 重录刻意沿用 ISO 写法：写回值是「今天 + 1 年」，月日可能都 <= 12
    ' （例如 10/5/2027），此时月/日写法按无歧义口径必须被拒绝，用例不能
    ' 随运行日期漂移；新增分支的固定日期覆盖见首轮 1/31/2023 与
    ' modReportPackageSelfTest 的校准有效期文本日期用例。
    recordSheet.Range("A2").Value2 = "DEV-DEVICE-B"
    recordSheet.Range("C2").NumberFormat = "General"
    recordSheet.Range("C2").Value = "'" & Format$(e8d2ExpectedDate, "yyyy-mm-dd")
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-MTEXT-B", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "手输文本日期 E8D2：换设备后同日期校验应不阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "手输文本日期 E8D2：换设备后新设备须自证查询一次，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())

    fixtureWorkbook.SaveAs Filename:=tempReopenPath, FileFormat:=xlOpenXMLWorkbook
    CloseFixture fixtureWorkbook

    Set fixtureWorkbook = Application.Workbooks.Open(tempReopenPath)
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-MTEXT-REOPEN", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "手输文本日期 E8D2：存盘重开后台账保留，不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "手输文本日期 E8D2：存盘重开后台账生效，查询次数须为 0，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook
    If Len(Dir$(tempReopenPath)) > 0 Then Kill tempReopenPath

    ' ------- 测试 E8D3：写回的有效期显示格式统一为 yyyy-mm-dd ----------------
    ' 用户 2026-09-20 口径：设备有效期格式均统一为 XXXX-XX-XX（年-月-日）。
    ' 写回前单元格格式各不相同（General、yyyy/m/d），写回后显示必须统一为
    ' yyyy-mm-dd；日期值本身不变，仅统一显示格式。文本格式（"@"）单元格
    ' 本就写 yyyy-mm-dd 字符串，一并断言防回归。
    ' General 行用文本日期承载日期语义：General 格式下的裸日期序列号是普通
    ' 数字，无日期语义不得参与校准判断（CONTEXT.md，同测试 11），由第 5 行
    ' 钉住静默跳过——写回日期进 General 单元格会被 Excel 自动改成日期格式，
    ' 想留 General 只能放文本或裸数字。
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-FMT-GEN", "电子天平", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").NumberFormat = "General"
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").Value2 = "2020-01-01"
    AppendDeviceRow recordSheet, 3, "DEV-FMT-SLASH", "排放分析仪", DateSerial(2020, 6, 1)
    recordSheet.Range(FIXTURE_EXPIRY_COL & "3").NumberFormat = "yyyy/m/d"
    AppendDeviceRow recordSheet, 4, "DEV-FMT-TEXT", "底盘测功机", DateSerial(2020, 9, 1)
    recordSheet.Range(FIXTURE_EXPIRY_COL & "4").NumberFormat = "@"
    recordSheet.Range(FIXTURE_EXPIRY_COL & "4").Value = "2020-09-01"
    AppendDeviceRow recordSheet, 5, "DEV-FMT-SERIAL", "温湿度计", DateSerial(2020, 12, 1)
    recordSheet.Range(FIXTURE_EXPIRY_COL & "5").NumberFormat = "General"
    recordSheet.Range(FIXTURE_EXPIRY_COL & "5").Value2 = 43831
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-FMT", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not deviceRefreshResult, _
        "E8D3：三行写回、General 裸序列号静默跳过时不得阻断"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "E8D3：General 文本日期行应写回新有效期"
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "2").NumberFormat = "yyyy-mm-dd", _
        "E8D3：General 文本日期行写回后显示须统一为 yyyy-mm-dd，当前=" & _
        CStr(recordSheet.Range(FIXTURE_EXPIRY_COL & "2").NumberFormat)
    AssertTest ExpiryValue(recordSheet, 3) = expectedNewDate, _
        "E8D3：yyyy/m/d 格式行应写回新有效期"
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "3").NumberFormat = "yyyy-mm-dd", _
        "E8D3：yyyy/m/d 格式写回后显示须统一为 yyyy-mm-dd，当前=" & _
        CStr(recordSheet.Range(FIXTURE_EXPIRY_COL & "3").NumberFormat)
    AssertTest ExpiryValue(recordSheet, 4) = expectedNewDate, _
        "E8D3：文本格式行应写回新有效期"
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "4").NumberFormat = "@", _
        "E8D3：文本格式单元格须保持文本格式"
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "4").Value = _
        Format$(expectedNewDate, "yyyy-mm-dd"), _
        "E8D3：文本格式单元格写回值须为 yyyy-mm-dd 字符串，当前=" & _
        CStr(recordSheet.Range(FIXTURE_EXPIRY_COL & "4").Value)
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "5").Value2 = 43831, _
        "E8D3：General 裸序列号无日期语义，不得写回"
    AssertTest recordSheet.Range(FIXTURE_EXPIRY_COL & "5").NumberFormat = "General", _
        "E8D3：General 裸序列号行格式不得被改动"
    CloseFixture fixtureWorkbook

    ' ------- 测试 E9：历史区间审计信息与各次写回快照匹配 (P2) ----------------
    ' DEV-RECAL 两次写回：第一次 2023-01-01 -> 2025-12-31，第二次 2025-12-31 -> 2028-12-31
    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-RECAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-FIRST", _
        DateSerial(2025, 3, 1), outputRow, issueLog, issueCount)
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-SECOND", _
        DateSerial(2027, 6, 1), outputRow, issueLog, issueCount)

    ' 复判第一次区间：2025-06-02
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-MIDDLE-AUDIT", _
        DateSerial(2025, 6, 2), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "审计元数据：复判第一次区间应有效"
    actualText = CStr(resultSheet.Cells(secondRoundRow, "F").Value2)
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest actualText = "2023-01-01 " & ChrW$(&H2192) & " 2025-12-31", _
        "审计元数据：第一次区间实际值应为 2023-01-01 → 2025-12-31，当前=" & actualText
    AssertTest InStr(1, summaryText, "2023-01-01", vbTextCompare) > 0 And _
               InStr(1, summaryText, "2025-12-31", vbTextCompare) > 0, _
        "审计元数据：说明文本应包含 2023-01-01 → 2025-12-31，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2028-12-31", vbTextCompare) > 0, _
        "审计元数据：说明文本应注明单元格现值 2028-12-31，当前=" & summaryText

    ' 复判第二次区间：2027-08-01
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE-AUDIT", _
        DateSerial(2027, 8, 1), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "审计元数据：复判第二次区间应有效"
    actualText = CStr(resultSheet.Cells(secondRoundRow, "F").Value2)
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest actualText = "2025-12-31 " & ChrW$(&H2192) & " 2028-12-31", _
        "审计元数据：第二次区间实际值应为 2025-12-31 → 2028-12-31，当前=" & actualText
    AssertTest InStr(1, summaryText, "2025-12-31", vbTextCompare) > 0 And _
               InStr(1, summaryText, "2028-12-31", vbTextCompare) > 0, _
        "审计元数据：说明文本应包含 2025-12-31 → 2028-12-31，当前=" & summaryText
    AssertTest InStr(1, summaryText, "2023-01-01", vbTextCompare) = 0, _
        "审计元数据：第二次区间说明文本不得混入 2023-01-01，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 F：共享记录单先早后晚——结论与正序一致 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-LATE-CAL", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        Date - 1, outputRow, issueLog, issueCount)
    AssertTest deviceRefreshResult, "先早后晚：较早报告校准日晚于其试验结束日，必须阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2023, 1, 1), "先早后晚：较早报告不得写回"

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        Date, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "先早后晚：较晚报告应更新且不阻断"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, "先早后晚：较晚报告应写回新有效期"
    CloseFixture fixtureWorkbook

    ' ------- 测试 G：共享记录单本轮更新对较早报告亦有效——登记通过记录、不阻断 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "电子天平", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-LATE", _
        testEndDate, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "共享有效：较晚报告应更新且不阻断"

    secondRoundRow = outputRow
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-EARLY", _
        DateSerial(2024, 6, 10), outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "共享有效：校准早于较早报告试验结束日且有效期覆盖，不应阻断"
    AssertTest outputRow > secondRoundRow, "共享有效：较早报告仍须登记一条通过记录"
    summaryText = CStr(resultSheet.Cells(secondRoundRow, "H").Value2)
    AssertTest InStr(1, summaryText, "EXPIRED_AT_TEST_DATE", vbTextCompare) = 0 And _
        InStr(1, summaryText, "R-LATE", vbTextCompare) > 0, _
        "共享有效：记录须写明由 R-LATE 更新且不带失败状态码，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 H：RDE 区段同前缀归为同一套设备——一次查询、同一有效期 ----------------
    ' 现场记录单（2026-09-15）：颗粒物系统一格多段编号，PN、THC 各一行，三者同属 VMJ9GFUB 一套；
    ' 电子天平 12100051-2 与轮胎气压表 51527065/0221 不是部件编号，仍各自原样送查
    Set fixtureWorkbook = CreateDeviceFixture( _
        "VMJ9GFUB-GS/" & vbLf & "200702CL/" & vbLf & "8060HT2286/" & vbLf & _
        "8060HT2286/" & vbLf & "AA19093838", _
        "车载颗粒物排放测试系统", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "VMJ9GFUB-PN", "车载式排放PN测试仪", DateSerial(2020, 2, 1)
    AppendDeviceRow recordSheet, 4, "VMJ9GFUB-FA", "车载式排放THC分析仪", DateSerial(2020, 3, 1)
    AppendDeviceRow recordSheet, 5, "12100051-2", "电子天平", DateSerial(2020, 4, 1)
    AppendDeviceRow recordSheet, 6, "51527065/0221", "轮胎气压表", DateSerial(2020, 5, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-SET", _
        testEndDate, "RDE", outputRow, issueLog, issueCount)

    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 3, _
        "RDE 归组：三个部件编号只查一次前缀，其余两台各查一次，共三次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate, _
        "RDE 归组：颗粒物系统应写回前缀查询到的有效期"
    AssertTest ExpiryValue(recordSheet, 3) = expectedNewDate, _
        "RDE 归组：PN 测试仪应写回同一有效期"
    AssertTest ExpiryValue(recordSheet, 4) = expectedNewDate, _
        "RDE 归组：THC 分析仪应写回同一有效期"
    AssertTest Not deviceRefreshResult, "RDE 归组：全部更新有效后不应阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：VMJ9GFUB-GS/", vbTextCompare) > 0, _
        "RDE 归组：记录须保留原出厂编号，当前=" & summaryText
    AssertTest InStr(1, summaryText, "查询编号：VMJ9GFUB（", vbTextCompare) > 0, _
        "RDE 归组：记录须写明按前缀查询，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：VMJ9GFUB-PN;", vbTextCompare) > 0 And _
        InStr(1, summaryText, "查询编号：VMJ9GFUB（", vbTextCompare) > 0, _
        "RDE 归组：PN 行须同时登记出厂编号与查询编号，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(8, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：12100051-2;", vbTextCompare) > 0 And _
        InStr(1, summaryText, "查询编号", vbTextCompare) = 0, _
        "RDE 区段内数字后缀编号不得归组、不得出现查询编号，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(9, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：51527065/0221;", vbTextCompare) > 0 And _
        InStr(1, summaryText, "查询编号", vbTextCompare) = 0, _
        "RDE 区段内斜杠编号不得截取、不得出现查询编号，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 I：RDE 区段前缀查询失败——同一套各行同样保留原值并阻断 ----------------
    Set fixtureWorkbook = CreateDeviceFixture( _
        "NOTFOUND-GS/" & vbLf & "200702CL", "车载颗粒物排放测试系统", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "NOTFOUND-PN", "车载式排放PN测试仪", DateSerial(2020, 2, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefreshWithCategory(recordSheet, resultSheet, "R-RDE-MISS", _
        testEndDate, "RDE", outputRow, issueLog, issueCount)

    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "RDE 归组失败：同一前缀只查一次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    AssertTest deviceRefreshResult, "RDE 归组失败：编号未找到必须阻断"
    AssertTest issueCount = 2, _
        "RDE 归组失败：同一套的两处位置都应计入阻断，当前 issueCount=" & CStr(issueCount)
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1) And _
        ExpiryValue(recordSheet, 3) = DateSerial(2020, 2, 1), _
        "RDE 归组失败：两处原值都必须保留"
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：NOTFOUND-PN;", vbTextCompare) > 0 And _
        InStr(1, summaryText, "查询编号：NOTFOUND（", vbTextCompare) > 0 And _
        InStr(1, summaryText, "编号未在计量系统中找到", vbTextCompare) > 0, _
        "RDE 归组失败：记录须写明出厂编号、查询编号与失败原因，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 测试 J：微粒计数分析仪只按出厂编号括号前的主体查询 ----------------
    ' 现场记录单（2026-09-27）：“编号”列在出厂编号后用括号附注 CPC 编号，半角左括号配全角右括号
    ' 的写法也有；计量系统登记的出厂编号只是括号前的主体。规则按设备名称生效、不限区段，
    ' 其他设备即便带括号也原样送查。
    Set fixtureWorkbook = CreateDeviceFixture( _
        "S2101234094000060(CPC编号：C100184611）", "微粒计数分析仪", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "S2100772706000050（CPC编号：C100174904）", _
        "微粒计数分析仪", DateSerial(2020, 2, 1)
    AppendDeviceRow recordSheet, 4, "DEV-BALANCE(备注)", "电子天平", DateSerial(2020, 3, 1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-PN-CPC", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 3, _
        "微粒计数分析仪：三台设备各查一次，当前 = " & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    AssertTest Not deviceRefreshResult, "微粒计数分析仪：全部更新有效后不应阻断"
    AssertTest ExpiryValue(recordSheet, 2) = expectedNewDate And _
        ExpiryValue(recordSheet, 3) = expectedNewDate, _
        "微粒计数分析仪：两台都应写回查询到的有效期"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：S2101234094000060(CPC编号：C100184611）;", _
        vbTextCompare) > 0, _
        "微粒计数分析仪：记录须保留原出厂编号，当前=" & summaryText
    AssertTest InStr(1, summaryText, "查询编号：S2101234094000060（微粒计数分析仪", _
        vbTextCompare) > 0, _
        "微粒计数分析仪：记录须写明按括号前主体查询，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "查询编号：S2100772706000050（微粒计数分析仪", _
        vbTextCompare) > 0, _
        "微粒计数分析仪：全角括号同样截取，当前=" & summaryText
    summaryText = CStr(resultSheet.Cells(7, "H").Value2)
    AssertTest InStr(1, summaryText, "设备：DEV-BALANCE(备注);", vbTextCompare) > 0 And _
        InStr(1, summaryText, "查询编号", vbTextCompare) = 0, _
        "非微粒计数分析仪带括号不得截取、不得出现查询编号，当前=" & summaryText

    ' 只改括号里的 CPC 附注：查询编号不变，写回依据仍归同一台设备，不重新查询
    recordSheet.Range("A2").Value2 = "S2101234094000060(CPC编号：C999999999）"
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-PN-CPC-2", _
        testEndDate, outputRow, issueLog, issueCount)
    AssertTest Not deviceRefreshResult, "微粒计数分析仪：只改 CPC 附注不应阻断"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "微粒计数分析仪：只改 CPC 附注不被误判为换设备，不应发起查询，当前=" & _
        CStr(modDeviceExpiryRefresh.GetControlledQueryCount())
    CloseFixture fixtureWorkbook

    ' 纵向合并设备名称：第二行的设备名称单元格属于合并区域非首格，必须读出合并区域首格名称
    Set fixtureWorkbook = CreateDeviceFixture( _
        "S2101234094000060(CPC编号：C100184611）", "微粒计数分析仪", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    AppendDeviceRow recordSheet, 3, "S2100772706000050（CPC编号：C100174904）", _
        vbNullString, DateSerial(2020, 2, 1)
    recordSheet.Range("B2:B3").Merge
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    deviceRefreshResult = RunRefresh(recordSheet, resultSheet, "R-PN-MERGED", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not deviceRefreshResult, "纵向合并微粒计数分析仪：全部更新有效后不应阻断"
    summaryText = CStr(resultSheet.Cells(6, "H").Value2)
    AssertTest InStr(1, summaryText, "查询编号：S2100772706000050（微粒计数分析仪", _
        vbTextCompare) > 0, _
        "纵向合并设备名称第二行必须正确识别微粒计数分析仪并截取查询编号，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' ------- 全部通过 ----------------
    modQueryAdapter.EnableRealAdapters
    RunDeviceExpiryRefreshSelfTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not fixtureWorkbook Is Nothing Then fixtureWorkbook.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunDeviceExpiryRefreshSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureText
End Function

' ============ 受保护单元格写回验证 ============

' 工作表保护与写回失败时的有效期写回：原值、原公式和原格式都不得残留半截改动
Public Function RunProtectedExpiryWriteSelfTests() As String
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim blocked As Boolean
    Dim useFormula As Variant
    Dim originalFormula As Variant
    Dim expiryCell As Range
    Dim summaryText As String
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed

    ' 场景 1：保护禁止改格式时按"受保护"登记，常量与公式原值都原样保留
    For Each useFormula In Array(False, True)
        Set fixtureWorkbook = CreateProtectedWriteFixture(recordSheet, resultSheet, expiryCell)
        If CBool(useFormula) Then expiryCell.Formula = "=DATE(2020,1,1)"
        expiryCell.NumberFormat = "yyyy/mm/dd"
        originalFormula = expiryCell.Formula
        recordSheet.Protect Password:="test"
        PrepareControlledRound outputRow, issueLog, issueCount
        blocked = RunRefresh(recordSheet, resultSheet, "R-WRITE", _
            DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
        AssertTest blocked, "保护禁止改格式时必须阻断"
        AssertTest expiryCell.Formula = originalFormula, _
            "保护禁止改格式时必须保留原值或原公式"
        AssertTest expiryCell.NumberFormat = "yyyy/mm/dd", "保护禁止改格式时必须保留原格式"
        summaryText = CStr(resultSheet.Cells(5, "H").Value2)
        AssertTest InStr(1, summaryText, "单元格受保护", vbBinaryCompare) > 0, _
            "保护禁止改格式时须登记为受保护，当前=" & summaryText
        PrepareControlledRound outputRow, issueLog, issueCount
        blocked = RunRefresh(recordSheet, resultSheet, "R-BEFORE-CAL", _
            DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
        AssertTest blocked, "写回失败后，校准前的报告仍须阻断"
        recordSheet.Unprotect Password:="test"
        PrepareControlledRound outputRow, issueLog, issueCount
        blocked = RunRefresh(recordSheet, resultSheet, "R-RETRY", _
            DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
        AssertTest Not blocked, "解除保护后重试必须成功"
        AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
            "重试必须写入已核验的有效期"
        PrepareControlledRound outputRow, issueLog, issueCount
        blocked = RunRefresh(recordSheet, resultSheet, "R-LEDGER", _
            DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
        AssertTest blocked, "重试成功后须保留校准证据"
        CloseFixture fixtureWorkbook
    Next useFormula

    ' 场景 2：格式已是 yyyy-mm-dd 时无需改格式，普通保护下未锁定单元格可直接写值
    Set fixtureWorkbook = CreateProtectedWriteFixture(recordSheet, resultSheet, expiryCell)
    expiryCell.NumberFormat = "yyyy-mm-dd"
    recordSheet.Protect Password:="test"
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-SAME-FORMAT", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "格式已一致时不应因禁止改格式而阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "格式已一致时必须写入已核验的有效期"
    AssertTest expiryCell.NumberFormat = "yyyy-mm-dd", "格式已一致时显示格式不变"
    recordSheet.Unprotect Password:="test"
    CloseFixture fixtureWorkbook

    ' 场景 3：UserInterfaceOnly 保护只限制界面操作，宏可以改格式并写回
    Set fixtureWorkbook = CreateProtectedWriteFixture(recordSheet, resultSheet, expiryCell)
    expiryCell.NumberFormat = "yyyy/mm/dd"
    recordSheet.Protect Password:="test", UserInterfaceOnly:=True
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-UI-ONLY", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "UserInterfaceOnly 保护下宏写回不应阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "UserInterfaceOnly 保护下必须写入已核验的有效期"
    AssertTest expiryCell.NumberFormat = "yyyy-mm-dd", _
        "UserInterfaceOnly 保护下显示格式须统一为 yyyy-mm-dd"
    recordSheet.Unprotect Password:="test"
    CloseFixture fixtureWorkbook

    ' 场景 4：写值后出错，回滚恢复原值与原格式，登记"保留原值"
    Set fixtureWorkbook = CreateProtectedWriteFixture(recordSheet, resultSheet, expiryCell)
    expiryCell.NumberFormat = "yyyy/mm/dd"
    modDeviceExpiryRefresh.BeginForcedExpiryWriteFaultFixture False
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-WRITE-FAULT", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    modDeviceExpiryRefresh.EndForcedExpiryWriteFaultFixture
    AssertTest blocked, "写回出错时必须阻断"
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2020, 1, 1), "写回出错时必须恢复原值"
    AssertTest expiryCell.NumberFormat = "yyyy/mm/dd", "写回出错时必须恢复原格式"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "保留原值", vbBinaryCompare) > 0, _
        "回滚成功时须登记保留原值，当前=" & summaryText
    CloseFixture fixtureWorkbook

    ' 场景 5：回滚也出错时只归这台设备，登记"未能恢复原值"，不误报保留原值，也不抛出中断区段
    Set fixtureWorkbook = CreateProtectedWriteFixture(recordSheet, resultSheet, expiryCell)
    expiryCell.NumberFormat = "yyyy/mm/dd"
    modDeviceExpiryRefresh.BeginForcedExpiryWriteFaultFixture True
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-ROLLBACK-FAULT", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    modDeviceExpiryRefresh.EndForcedExpiryWriteFaultFixture
    AssertTest blocked, "回滚出错时必须阻断"
    summaryText = CStr(resultSheet.Cells(5, "H").Value2)
    AssertTest InStr(1, summaryText, "未能恢复原值", vbBinaryCompare) > 0, _
        "回滚出错须按设备登记未能恢复原值，当前=" & summaryText
    AssertTest InStr(1, summaryText, "保留原值", vbBinaryCompare) = 0, _
        "回滚出错时不得登记保留原值，当前=" & summaryText
    CloseFixture fixtureWorkbook

    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    RunProtectedExpiryWriteSelfTests = "PASS"
    Exit Function
Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    modDeviceExpiryRefresh.EndForcedExpiryWriteFaultFixture
    CloseFixture fixtureWorkbook
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunProtectedExpiryWriteSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureText
End Function

Public Function RunRetainedExpiryLedgerSelfTests() As String
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim expiryCell As Range
    Dim readbackFailure As Variant
    Dim textFormat As Variant
    Dim date1904 As Variant
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim blocked As Boolean
    Dim scenario As String
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    AssertTest RunOriginalExpiryCoverageSelfTests() = "PASS", _
        "Originally valid test dates must retain coverage after a later refresh."
    For Each readbackFailure In Array(False, True)
        For Each textFormat In Array(False, True)
            For Each date1904 In Array(False, True)
                scenario = "readback=" & CStr(readbackFailure) & _
                    "; text=" & CStr(textFormat) & "; date1904=" & CStr(date1904)
                Set fixtureWorkbook = CreateProtectedWriteFixture( _
                    recordSheet, resultSheet, expiryCell)
                fixtureWorkbook.Date1904 = CBool(date1904)
                If CBool(textFormat) Then
                    expiryCell.NumberFormat = "@"
                    expiryCell.Value2 = "2020-01-01"
                Else
                    expiryCell.NumberFormat = "yyyy/mm/dd"
                    expiryCell.Value = DateSerial(2020, 1, 1)
                End If

                If CBool(readbackFailure) Then
                    modDeviceExpiryRefresh.BeginForcedExpiryReadbackFailureFixture
                Else
                    modDeviceExpiryRefresh.BeginForcedExpiryWriteFaultFixture True, True
                End If
                PrepareControlledRound outputRow, issueLog, issueCount
                blocked = RunRefresh(recordSheet, resultSheet, "R-RETAINED", _
                    DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
                modDeviceExpiryRefresh.EndForcedExpiryWriteFaultFixture
                AssertTest blocked, "失败轮次必须保持阻断：" & scenario
                AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
                    "夹具必须把新有效期留在单元格：" & scenario

                ' 新一轮必须从工作簿定义名称重载校准依据。
                PrepareControlledRound outputRow, issueLog, issueCount
                blocked = RunRefresh(recordSheet, resultSheet, "R-BEFORE-CAL", _
                    DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
                AssertTest blocked, "校准日期之前的报告必须被阻断：" & scenario
                AssertTest issueCount > 0, "较早的报告必须登记结论：" & scenario
                AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
                    "下一轮必须使用持久化的校准依据：" & scenario

                blocked = RunRefresh(recordSheet, resultSheet, "R-AFTER-CAL", _
                    DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
                AssertTest Not blocked, "校准区间内的报告保持有效：" & scenario
                CloseFixture fixtureWorkbook
            Next date1904
        Next textFormat
    Next readbackFailure

    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    RunRetainedExpiryLedgerSelfTests = "PASS"
    Exit Function
Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    modDeviceExpiryRefresh.EndForcedExpiryWriteFaultFixture
    CloseFixture fixtureWorkbook
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunRetainedExpiryLedgerSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureText
End Function

Public Function RunOriginalExpiryCoverageSelfTests() As String
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim testDates As Collection
    Dim tempPath As String
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim blocked As Boolean

    On Error GoTo Failed

    ' 场景 1 & 4 & 5（同设备）：原有效期覆盖早期报告、多车混合覆盖与缺口阻断、保存重开一致
    Set fixtureWorkbook = CreateDeviceFixture( _
        "PER-VEHICLE-CAL", "Review device", DateSerial(2025, 4, 3))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)

    PrepareControlledRound outputRow, issueLog, issueCount
    Set testDates = New Collection
    testDates.Add DateSerial(2025, 4, 2)
    testDates.Add DateSerial(2025, 4, 10)
    blocked = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordSheet, 1, 20, "Report", "R-MIXED-FIRST", DateSerial(2025, 4, 10), _
        resultSheet, outputRow, issueLog, issueCount, vbNullString, testDates)
    AssertTest Not blocked, _
        "A multi-vehicle report running first may use original coverage and a queried interval."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "A mixed-coverage multi-vehicle report running first must write the verified expiry."
    CloseFixture fixtureWorkbook

    Set fixtureWorkbook = CreateDeviceFixture( _
        "PER-VEHICLE-CAL", "Review device", DateSerial(2025, 4, 3))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)

    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-BEFORE-CAL", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "The original expiry must cover the earlier report."
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "An originally valid device must not be queried."

    blocked = RunRefresh(recordSheet, resultSheet, "R-AFTER-CAL", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "The later report must accept the new calibration interval."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "The later report must write its verified expiry."
    blocked = RunRefresh(recordSheet, resultSheet, "R-BEFORE-CAL", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "The earlier report must remain valid in the same round."

    ' 保存并重新打开工作簿（场景 5：同设备绑定跨重开保持一致）
    Set fixtureWorkbook = ReopenLedgerFixtureWorkbook( _
        fixtureWorkbook, recordSheet, resultSheet, tempPath)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-ORIGINAL-BOUNDARY", _
        DateSerial(2025, 4, 3), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Persisted original coverage must include its final valid day after reopen."

    Set testDates = New Collection
    testDates.Add DateSerial(2025, 4, 2)
    testDates.Add DateSerial(2025, 4, 10)
    blocked = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordSheet, 1, 20, "Report", "R-MIXED-COVERAGE", DateSerial(2025, 4, 10), _
        resultSheet, outputRow, issueLog, issueCount, vbNullString, testDates)
    AssertTest Not blocked, _
        "A multi-vehicle report may use both original coverage and a queried interval after reopen."

    Set testDates = New Collection
    testDates.Add DateSerial(2025, 4, 4)
    testDates.Add DateSerial(2025, 4, 10)
    blocked = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordSheet, 1, 20, "Report", "R-GAP", DateSerial(2025, 4, 10), _
        resultSheet, outputRow, issueLog, issueCount, vbNullString, testDates)
    AssertTest blocked, "A date between original expiry and the next calibration must block."
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "Shared verdicts must use the persisted ledger without another query."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "Historical verdicts must not change the retained expiry."

    ' 场景 6：旧 V2 台账缺少原有效期归属信息，但有覆盖日期的校准区间 -> 区间内继续通过，区间外阻断
    AssertWorkbookLedgerUsesV2WithOwner fixtureWorkbook
    DowngradeWorkbookLedgerToV2 fixtureWorkbook
    Set fixtureWorkbook = ReopenLedgerFixtureWorkbook( _
        fixtureWorkbook, recordSheet, resultSheet, tempPath)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-V2-INTERVAL-COVERED", _
        DateSerial(2025, 4, 8), outputRow, issueLog, issueCount)
    AssertTest Not blocked, _
        "A V2 ledger entry without owner key must still pass when its calibration interval covers the test date."
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "A V2 ledger interval check must not re-query the device."
    blocked = RunRefresh(recordSheet, resultSheet, "R-V2-UNOWNED-ORIGINAL", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "A V2 ledger entry without owner key must not infer ownership of OriginalDate."
    CloseFixture fixtureWorkbook
    DeleteTempFixtureFile tempPath

    ' 场景 6 补充：归属未知的旧记录，后续同设备再次查询成功也不能自动把原有效期补成当前设备
    modDeviceExpiryRefresh.ResetControlledRecalFixture
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-RECAL", "Review device", DateSerial(2023, 12, 15))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-RECAL-STAGE1", _
        DateSerial(2024, 6, 15), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "First recalibration stage must succeed."
    AssertWorkbookLedgerUsesV2WithOwner fixtureWorkbook
    DowngradeWorkbookLedgerToV2 fixtureWorkbook
    Set fixtureWorkbook = ReopenLedgerFixtureWorkbook( _
        fixtureWorkbook, recordSheet, resultSheet, tempPath)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-RECAL-STAGE2", _
        DateSerial(2026, 6, 15), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Second recalibration query on V2 entry must succeed."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2028, 12, 31), _
        "Second recalibration stage must write 2028-12-31."
    blocked = RunRefresh(recordSheet, resultSheet, "R-RECAL-UNOWNED-ORIG", _
        DateSerial(2023, 12, 10), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "Subsequent query success on an unowned ledger entry must not bind OriginalDate to the current device."
    blocked = RunRefresh(recordSheet, resultSheet, "R-RECAL-STAGE1-STILL-VALID", _
        DateSerial(2024, 6, 15), outputRow, issueLog, issueCount)
    AssertTest Not blocked, _
        "Existing first calibration interval from the V2 ledger must remain valid after stage 2 update."
    CloseFixture fixtureWorkbook
    DeleteTempFixtureFile tempPath
    modDeviceExpiryRefresh.ResetControlledRecalFixture

    ' 场景 2：更换设备（写回日期变化）后，试验日期早于新设备校准日 -> 单车与多车均阻断，跨轮与重开一致
    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-INITIAL-A", "Review device", DateSerial(2025, 4, 3))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-INIT-A", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Initial device A refresh must succeed."

    ' 更换为新设备 PER-VEHICLE-CAL-NEW（校准日 2025-04-05，有效期 2025-12-31 与旧写回日期不同），保留旧写回日期
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "PER-VEHICLE-CAL-NEW"
    blocked = RunRefresh(recordSheet, resultSheet, "R-REPLACE-DIFF-DATE", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Replaced device must pass on 2025-04-10 within its new interval."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "Replaced device must write its new expiry date."

    blocked = RunRefresh(recordSheet, resultSheet, "R-EARLY-AFTER-REPLACE", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "After device replacement, an earlier report before the new device's calibration date must block."

    Set testDates = New Collection
    testDates.Add DateSerial(2025, 4, 2)
    testDates.Add DateSerial(2025, 4, 10)
    blocked = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordSheet, 1, 20, "Report", "R-MULTI-AFTER-REPLACE", DateSerial(2025, 4, 10), _
        resultSheet, outputRow, issueLog, issueCount, vbNullString, testDates)
    AssertTest blocked, _
        "A multi-vehicle report must block when one vehicle lacks valid basis after device replacement."

    Set fixtureWorkbook = ReopenLedgerFixtureWorkbook( _
        fixtureWorkbook, recordSheet, resultSheet, tempPath)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-EARLY-REOPEN", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "After workbook reopen, the replaced device must still block the earlier report."
    CloseFixture fixtureWorkbook
    DeleteTempFixtureFile tempPath

    ' 场景 3：更换设备，新旧有效期相同（无需写单元格） -> 同样清空原有效期归属并阻断早期报告
    Set fixtureWorkbook = CreateDeviceFixture( _
        "PER-VEHICLE-CAL-OLD", "Review device", DateSerial(2025, 4, 3))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-OLD-WRITE", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Old device writeback must succeed."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 12, 31), _
        "Old device must write 2025-12-31."

    ' 更换为另一台返回相同有效期 2025-12-31（校准日 2025-04-05）的设备 PER-VEHICLE-CAL-SAME
    recordSheet.Range(FIXTURE_NUMBER_COL & "2").Value2 = "PER-VEHICLE-CAL-SAME"
    blocked = RunRefresh(recordSheet, resultSheet, "R-SAME-DATE-REPLACE", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Same-expiry replacement must pass on 2025-04-10."

    blocked = RunRefresh(recordSheet, resultSheet, "R-SAME-DATE-EARLY", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "Same-expiry device replacement must still clear OriginalDate ownership and block 2025-04-02."

    Set testDates = New Collection
    testDates.Add DateSerial(2025, 4, 2)
    testDates.Add DateSerial(2025, 4, 10)
    blocked = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordSheet, 1, 20, "Report", "R-SAME-DATE-MULTI", DateSerial(2025, 4, 10), _
        resultSheet, outputRow, issueLog, issueCount, vbNullString, testDates)
    AssertTest blocked, _
        "Same-expiry device replacement must also block a multi-vehicle report with an uncovered vehicle."

    Set fixtureWorkbook = ReopenLedgerFixtureWorkbook( _
        fixtureWorkbook, recordSheet, resultSheet, tempPath)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-SAME-DATE-EARLY-REOPEN", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "Same-expiry replacement must still block 2025-04-02 in a new round after reopen."
    CloseFixture fixtureWorkbook
    DeleteTempFixtureFile tempPath

    ' 场景 7：既有原有效期虽覆盖试验日，但当前单元格过期而触发查询且系统返回事后校准 -> 不得写回并阻断
    Set fixtureWorkbook = CreateDeviceFixture( _
        "PER-VEHICLE-CAL-EDGE", "Review device", DateSerial(2025, 4, 3))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-EDGE-SEED", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    AssertTest Not blocked, "Seed writeback for post-test calibration guard must succeed."
    ' 模拟台账原有效期 2025-04-03（归属当前设备）晚于当前写回日期 2025-04-01 的边缘态
    MutateWorkbookLedgerField fixtureWorkbook, 2, CStr(CLng(DateSerial(2025, 4, 1)))
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2").Value2 = DateSerial(2025, 4, 1)
    Set fixtureWorkbook = ReopenLedgerFixtureWorkbook( _
        fixtureWorkbook, recordSheet, resultSheet, tempPath)
    PrepareControlledRound outputRow, issueLog, issueCount
    blocked = RunRefresh(recordSheet, resultSheet, "R-EDGE-POST-CAL", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    AssertTest blocked, _
        "A post-test calibration must still be rejected even when prior basis covers all test dates."
    AssertTest ExpiryValue(recordSheet, 2) = DateSerial(2025, 4, 1), _
        "Post-test calibration guard must not overwrite the cell when rejecting writeback."

    RunOriginalExpiryCoverageSelfTests = "PASS"
    GoTo Cleanup
Failed:
    RunOriginalExpiryCoverageSelfTests = "FAIL: " & CStr(Err.Number) & " - " & Err.Description
Cleanup:
    On Error Resume Next
    CloseFixture fixtureWorkbook
    DeleteTempFixtureFile tempPath
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
End Function

Private Function ReopenLedgerFixtureWorkbook( _
    ByVal wb As Workbook, _
    ByRef recordSheet As Worksheet, _
    ByRef resultSheet As Worksheet, _
    ByRef tempPath As String) As Workbook

    Dim reopened As Workbook
    Dim oldDisplayAlerts As Boolean

    oldDisplayAlerts = Application.DisplayAlerts
    On Error GoTo RestoreAlerts
    DeleteTempFixtureFile tempPath
    tempPath = Environ$("TEMP") & "\orig_expiry_ledger_" & _
        Format$(Now, "yyyymmddhhnnss") & "_" & CStr(Int(Rnd() * 100000)) & ".xlsx"
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=tempPath, FileFormat:=xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    Set reopened = Workbooks.Open(tempPath)
    Set recordSheet = reopened.Worksheets(1)
    Set resultSheet = reopened.Worksheets(2)
    Set ReopenLedgerFixtureWorkbook = reopened
RestoreAlerts:
    Application.DisplayAlerts = oldDisplayAlerts
    If Err.Number <> 0 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Sub DeleteTempFixtureFile(ByRef tempPath As String)
    On Error Resume Next
    If tempPath <> vbNullString Then
        If Dir(tempPath) <> vbNullString Then Kill tempPath
        tempPath = vbNullString
    End If
    On Error GoTo 0
End Sub

Private Function ReadLedgerPayloadsForTest(ByVal wb As Workbook) As Object
    Const LEDGER_PREFIX As String = "__DevExpiryWB_"
    Const CHUNK_TAG As String = "_Z"
    Dim payloads As Object
    Dim chunkMap As Object
    Dim chunkSet As Object
    Dim definedName As Name
    Dim nameText As String
    Dim baseKey As String
    Dim tagPos As Long
    Dim chunkHex As String
    Dim chunkIndex As Long
    Dim rawRefersTo As String
    Dim unquoted As String
    Dim keyItem As Variant
    Dim payload As String
    Dim i As Long

    Set payloads = CreateObject("Scripting.Dictionary")
    payloads.CompareMode = vbTextCompare
    Set chunkMap = CreateObject("Scripting.Dictionary")
    chunkMap.CompareMode = vbTextCompare

    For Each definedName In wb.Names
        nameText = CStr(definedName.Name)
        If StrComp(Left$(nameText, Len(LEDGER_PREFIX)), LEDGER_PREFIX, vbTextCompare) = 0 Then
            tagPos = InStrRev(nameText, CHUNK_TAG)
            If tagPos > Len(LEDGER_PREFIX) Then
                baseKey = Mid$(nameText, Len(LEDGER_PREFIX) + 1, tagPos - Len(LEDGER_PREFIX) - 1)
                chunkHex = Mid$(nameText, tagPos + Len(CHUNK_TAG))
                chunkIndex = CLng("&H" & chunkHex)
                rawRefersTo = CStr(definedName.RefersTo)
                AssertTest Len(rawRefersTo) >= 3 And Left$(rawRefersTo, 2) = "=""" And Right$(rawRefersTo, 1) = """", _
                    "Unexpected ledger chunk RefersTo format: " & rawRefersTo
                unquoted = Replace(Mid$(rawRefersTo, 3, Len(rawRefersTo) - 3), """""", """")
                If Not chunkMap.Exists(baseKey) Then
                    Set chunkSet = CreateObject("Scripting.Dictionary")
                    chunkSet.CompareMode = vbTextCompare
                    chunkMap.Add baseKey, chunkSet
                End If
                chunkMap(baseKey)(CStr(chunkIndex)) = unquoted
            End If
        End If
    Next definedName

    For Each keyItem In chunkMap.Keys
        Set chunkSet = chunkMap(keyItem)
        payload = vbNullString
        For i = 0 To chunkSet.Count - 1
            AssertTest chunkSet.Exists(CStr(i)), _
                "Ledger chunks must be contiguous for key " & CStr(keyItem)
            payload = payload & CStr(chunkSet(CStr(i)))
        Next i
        payloads.Add CStr(keyItem), payload
    Next keyItem

    Set ReadLedgerPayloadsForTest = payloads
End Function

Private Sub WriteLedgerPayloadForTest( _
    ByVal wb As Workbook, _
    ByVal baseKey As String, _
    ByVal payload As String)

    Const LEDGER_PREFIX As String = "__DevExpiryWB_"
    Const CHUNK_TAG As String = "_Z"
    Const CHUNK_LEN As Long = 180
    Dim definedName As Name
    Dim chunkPrefix As String
    Dim toDelete As Collection
    Dim itemName As Variant
    Dim chunkCount As Long
    Dim i As Long
    Dim chunkText As String
    Dim markerName As String

    chunkPrefix = LEDGER_PREFIX & baseKey & CHUNK_TAG
    Set toDelete = New Collection
    For Each definedName In wb.Names
        If StrComp(Left$(CStr(definedName.Name), Len(chunkPrefix)), chunkPrefix, vbTextCompare) = 0 Then
            toDelete.Add CStr(definedName.Name)
        End If
    Next definedName
    For Each itemName In toDelete
        wb.Names(CStr(itemName)).Delete
    Next itemName

    chunkCount = -Int(-Len(payload) / CHUNK_LEN)
    If chunkCount < 1 Then chunkCount = 1
    For i = 0 To chunkCount - 1
        chunkText = Mid$(payload, i * CHUNK_LEN + 1, CHUNK_LEN)
        markerName = chunkPrefix & Right$("00" & Hex$(i), 2)
        wb.Names.Add Name:=markerName, _
            RefersTo:="=""" & Replace(chunkText, """", """""") & """", _
            Visible:=False
    Next i
End Sub

Private Sub AssertWorkbookLedgerUsesV2WithOwner(ByVal wb As Workbook)
    Dim payloads As Object
    Dim keyItem As Variant
    Dim fields As Variant

    Set payloads = ReadLedgerPayloadsForTest(wb)
    AssertTest payloads.Count > 0, "Expected at least one persisted ledger entry."
    For Each keyItem In payloads.Keys
        fields = Split(CStr(payloads(keyItem)), "|")
        AssertTest UBound(fields) >= 16, _
            "Persisted V2 ledger entry must include the 17th trailing owner field."
        AssertTest CStr(fields(0)) = "V2", _
            "Persisted ledger version must stay V2 for backward compatibility, got: " & CStr(fields(0))
        AssertTest CStr(fields(16)) <> vbNullString, _
            "Persisted ledger entry must store OriginalDateDeviceKey in field 16."
    Next keyItem
End Sub

Private Sub DowngradeWorkbookLedgerToV2(ByVal wb As Workbook)
    Dim payloads As Object
    Dim keyItem As Variant
    Dim fields As Variant
    Dim legacyFields(0 To 15) As String
    Dim i As Long
    Dim downgradedCount As Long

    Set payloads = ReadLedgerPayloadsForTest(wb)
    For Each keyItem In payloads.Keys
        fields = Split(CStr(payloads(keyItem)), "|")
        AssertTest UBound(fields) >= 16, _
            "Ledger entry must have at least 17 fields before stripping owner key."
        legacyFields(0) = "V2"
        For i = 1 To 15
            legacyFields(i) = CStr(fields(i))
        Next i
        WriteLedgerPayloadForTest wb, CStr(keyItem), Join(legacyFields, "|")
        downgradedCount = downgradedCount + 1
    Next keyItem
    AssertTest downgradedCount > 0, "DowngradeWorkbookLedgerToV2 must downgrade at least one ledger entry."
End Sub

Private Sub MutateWorkbookLedgerField( _
    ByVal wb As Workbook, _
    ByVal fieldIndex As Long, _
    ByVal newFieldValue As String)

    Dim payloads As Object
    Dim keyItem As Variant
    Dim fields As Variant

    Set payloads = ReadLedgerPayloadsForTest(wb)
    AssertTest payloads.Count > 0, "Expected at least one ledger entry to mutate."
    For Each keyItem In payloads.Keys
        fields = Split(CStr(payloads(keyItem)), "|")
        AssertTest fieldIndex <= UBound(fields), "Ledger field index out of range."
        fields(fieldIndex) = newFieldValue
        WriteLedgerPayloadForTest wb, CStr(keyItem), Join(fields, "|")
    Next keyItem
End Sub

' ============ 议题 05：自动更新与有效期检查对齐表头口径 ============

' 四项对报告校对人员可见的变化，都以有效期检查的既有判定为准：
'   1) 单元格内换行的有效期表头（有效↵期）现在会触发自动更新；
'   2) 冒号断开的有效期表头（有效：期）现在会触发自动更新；
'   3) 缺少设备上下文的裸“有效期”文本不再触发查询或写回；
'   4) 不含“校准/检定”的单独“有效到期”表头不再触发自动更新。
' 另有三例守护随之对齐的消费点：并排设备表切分认换行表头（右表设备不得读到左表编号）、
' 名称列认换行表头（更新记录带出设备名称）、台账复判的隐藏判定只看锚点（与扫描一致）。
' 只看外部可观察行为：是否发起查询、单元格是否被写回。
Public Function RunHeaderAlignmentRefreshSelfTests() As String
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed
    AssertHeaderAlignmentRefresh "换行表头", _
        "设备编号", "设备名称", "有效" & vbLf & "期", True
    AssertHeaderAlignmentRefresh "冒号断开的表头", _
        "设备编号", "设备名称", "有效：期", True
    AssertHeaderAlignmentRefresh "缺少设备上下文的裸有效期", _
        "编号", "名称", "有效期", False
    AssertHeaderAlignmentRefresh "单独的有效到期", _
        "设备编号", "设备名称", "有效到期", False
    AssertNewlineHeaderSideBySideRefresh
    AssertNewlineNameHeaderInRecord
    AssertLedgerScopeFollowsAnchorHidden

    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    RunHeaderAlignmentRefreshSelfTests = "PASS"
    Exit Function
Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunHeaderAlignmentRefreshSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureText
End Function

' 过期设备 DEV-001（2023-01-01，试验结束 2024-06-15）：表头被认下时，受控查询返回
' 新有效期并写回；不被认下时既不查询也不改动单元格。设备名“底盘测功机”不含设备
' 上下文词，上下文只能来自表头行。
Private Sub AssertHeaderAlignmentRefresh( _
    ByVal caseName As String, _
    ByVal numberHeader As String, _
    ByVal nameHeader As String, _
    ByVal expiryHeader As String, _
    ByVal expectRefresh As Boolean)

    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim queryCount As Long
    Dim actualExpiry As Date

    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range(FIXTURE_NUMBER_COL & "1").Value2 = numberHeader
    recordSheet.Range(FIXTURE_NAME_COL & "1").Value2 = nameHeader
    recordSheet.Range(FIXTURE_EXPIRY_COL & "1").Value2 = expiryHeader
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    RunRefresh recordSheet, resultSheet, "R-HEADER", DateSerial(2024, 6, 15), _
        outputRow, issueLog, issueCount
    queryCount = modDeviceExpiryRefresh.GetControlledQueryCount()
    actualExpiry = ExpiryValue(recordSheet, 2)
    CloseFixture fixtureWorkbook

    If expectRefresh Then
        AssertTest queryCount = 1, caseName & "：应发起一次查询，实际 " & CStr(queryCount)
        AssertTest actualExpiry = DateAdd("yyyy", 1, Date), _
            caseName & "：应写回计量系统有效期，实际 " & Format$(actualExpiry, "yyyy-mm-dd")
    Else
        AssertTest queryCount = 0, caseName & "：不应发起查询，实际 " & CStr(queryCount)
        AssertTest actualExpiry = DateSerial(2023, 1, 1), _
            caseName & "：不应改动有效期，实际 " & Format$(actualExpiry, "yyyy-mm-dd")
    End If
End Sub

' 换行表头现在会被自动更新识别，并排设备表的切分也必须认得它：左表表头“有效↵期”、
' 右表过期设备 DEV-001。切分漏掉左表头时，右表设备会越界读到左表的编号
' DEV-LEFT-NOT-FOUND（受控查询返回未找到、不写回）。
Private Sub AssertNewlineHeaderSideBySideRefresh()
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim queryCount As Long
    Dim leftExpiry As Date
    Dim rightExpiry As Date

    Set fixtureWorkbook = CreateSideBySideFixture( _
        "DEV-LEFT-NOT-FOUND", "排放分析仪", DateSerial(2027, 1, 1), _
        "DEV-001", "底盘测功机", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range(SIDE_LEFT_EXPIRY_COL & "1").Value2 = "有效" & vbLf & "期"
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    RunRefresh recordSheet, resultSheet, "R-HEADER-SIDE", DateSerial(2024, 6, 15), _
        outputRow, issueLog, issueCount
    queryCount = modDeviceExpiryRefresh.GetControlledQueryCount()
    leftExpiry = CDate(recordSheet.Range(SIDE_LEFT_EXPIRY_COL & "2").Value)
    rightExpiry = CDate(recordSheet.Range(SIDE_RIGHT_EXPIRY_COL & "2").Value)
    CloseFixture fixtureWorkbook

    AssertTest queryCount = 1, "换行表头并排表：应只查询右表设备一次，实际 " & CStr(queryCount)
    AssertTest rightExpiry = DateAdd("yyyy", 1, Date), _
        "换行表头并排表：右表设备应按本表编号写回，实际 " & Format$(rightExpiry, "yyyy-mm-dd")
    AssertTest leftExpiry = DateSerial(2027, 1, 1), _
        "换行表头并排表：左表未过期设备不应改动，实际 " & Format$(leftExpiry, "yyyy-mm-dd")
End Sub

' 名称列表头写成“设备↵名称”：扫描按它判定行内有设备名，自动更新读设备名称时也必须认得它，
' 更新记录才会带出“仪器名称：底盘测功机”（受控查询不返回计量系统的仪器名称）。
Private Sub AssertNewlineNameHeaderInRecord()
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim summaryText As String
    Dim r As Long

    Set fixtureWorkbook = CreateDeviceFixture( _
        "DEV-001", "底盘测功机", DateSerial(2023, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range(FIXTURE_NAME_COL & "1").Value2 = "设备" & vbLf & "名称"
    Set resultSheet = CreateResultSheet(fixtureWorkbook)
    PrepareControlledRound outputRow, issueLog, issueCount

    RunRefresh recordSheet, resultSheet, "R-NAME-HEADER", DateSerial(2024, 6, 15), _
        outputRow, issueLog, issueCount
    For r = 5 To outputRow - 1
        summaryText = summaryText & CStr(resultSheet.Cells(r, "H").Value2) & vbLf
    Next r
    CloseFixture fixtureWorkbook

    AssertTest InStr(1, summaryText, "仪器名称：底盘测功机", vbBinaryCompare) > 0, _
        "换行名称列表头：更新记录应带出设备名称，实际 " & summaryText
End Sub

' 台账复判的隐藏判定与区段扫描同口径（只看锚点）：已写回的有效期单元格合并 C2:D2，
' 写回后只隐藏非锚点列 D。扫描照常认这一格，台账复判也必须照常按较早报告的试验结束日
' 阻断（受控夹具：2025-04-05 校准，较早报告 2025-04-02 结束试验）。
Private Sub AssertLedgerScopeFollowsAnchorHidden()
    Dim fixtureWorkbook As Workbook
    Dim recordSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim firstBlocked As Boolean
    Dim writtenExpiry As Date
    Dim laterBlocked As Boolean
    Dim queryCount As Long

    Set fixtureWorkbook = CreateDeviceFixture( _
        "PER-VEHICLE-CAL", "Review device", DateSerial(2020, 1, 1))
    Set recordSheet = fixtureWorkbook.Worksheets(1)
    recordSheet.Range(FIXTURE_EXPIRY_COL & "2:D2").Merge
    Set resultSheet = CreateResultSheet(fixtureWorkbook)

    PrepareControlledRound outputRow, issueLog, issueCount
    firstBlocked = RunRefresh(recordSheet, resultSheet, "R-AFTER-CAL", _
        DateSerial(2025, 4, 10), outputRow, issueLog, issueCount)
    writtenExpiry = ExpiryValue(recordSheet, 2)

    recordSheet.Columns("D").Hidden = True
    PrepareControlledRound outputRow, issueLog, issueCount
    laterBlocked = RunRefresh(recordSheet, resultSheet, "R-BEFORE-CAL", _
        DateSerial(2025, 4, 2), outputRow, issueLog, issueCount)
    queryCount = modDeviceExpiryRefresh.GetControlledQueryCount()
    CloseFixture fixtureWorkbook

    AssertTest Not firstBlocked, "锚点隐藏口径：首轮应写回且不阻断"
    AssertTest writtenExpiry = DateSerial(2025, 12, 31), _
        "锚点隐藏口径：首轮应写回计量系统有效期，实际 " & _
        Format$(writtenExpiry, "yyyy-mm-dd")
    AssertTest laterBlocked, "锚点隐藏口径：只隐藏非锚点列时，较早的报告仍须按台账阻断"
    AssertTest queryCount = 0, _
        "锚点隐藏口径：复判应使用台账依据，不应再查询，实际 " & CStr(queryCount)
End Sub

' 受保护写回夹具：第 2 行有效期单元格解锁，其余保持默认锁定
Private Function CreateProtectedWriteFixture( _
    ByRef recordSheet As Worksheet, _
    ByRef resultSheet As Worksheet, _
    ByRef expiryCell As Range) As Workbook

    Dim wb As Workbook

    Set wb = CreateDeviceFixture("PER-VEHICLE-CAL", "Review device", DateSerial(2020, 1, 1))
    Set recordSheet = wb.Worksheets(1)
    Set resultSheet = CreateResultSheet(wb)
    Set expiryCell = recordSheet.Range(FIXTURE_EXPIRY_COL & "2")
    expiryCell.Locked = False
    Set CreateProtectedWriteFixture = wb
End Function

' ============ 票据 07 适配器与时间预算验证 ============

' 受控适配器场景（验收条件 6：受控成功、异常与未就绪响应）
Public Function RunAdapterControlledTests() As String
    Dim testInfo As Object
    Dim queryResult As Object
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo TestFailed

    ' ---- A1：适配器框架初始化，默认真实适配器 ----
    modQueryAdapter.EnableRealAdapters
    modQueryAdapter.InitializeQueryAdapters
    AssertTest modQueryAdapter.IsAdapterInitialized(), "适配器初始化后应可用"
    AssertTest modQueryAdapter.IsUsingRealAdapters(), "默认应使用真实适配器"
    AssertTest Not modQueryAdapter.IsControlledModeEnabled(), _
        "未显式开启时受控模拟必须关闭"

    Set testInfo = CreateObject("Scripting.Dictionary")
    testInfo("DeviceNumber") = "REAL-TEST"

    ' ---- A2：真实适配器在本机拿不到真实日期时，绝不能给出成功结果 ----
    ' 具体状态取决于本机部署：未部署桥接=ADAPTER_NOT_READY，
    ' 已部署但没配账号=QUERY_FAILED CREDENTIAL_UNAVAILABLE。
    ' 这里断言的是不变式本身——不回退到模拟成功。
    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("REAL-TEST", testInfo)
    AssertTest Not queryResult Is Nothing, "适配器应返回结果对象"
    AssertTest IsRealAdapterNotReadyStatus(CStr(queryResult("Status"))), _
        "真实适配器未就绪应返回 ADAPTER_NOT_READY 或 QUERY_FAILED，当前=" & _
        CStr(queryResult("Status"))
    AssertTest Not CBool(queryResult("DateAvailable")), _
        "未就绪结果不得携带有效日期"

    ' ---- A3：开启受控模拟后返回标准查询结果 ----
    modQueryAdapter.EnableControlledAdapters
    AssertTest modQueryAdapter.IsControlledModeEnabled(), "受控模式应已开启"

    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("CONTROLLED-TEST", testInfo)
    AssertTest CStr(queryResult("Status")) = modDeviceExpiryRefresh.QS_SUCCESS, _
        "默认受控查询应返回 QUERY_SUCCESS，当前=" & CStr(queryResult("Status"))
    AssertTest CBool(queryResult("DateAvailable")), "默认受控查询应返回有效日期"

    ' ---- A4：受控 NOT_FOUND 场景 ----
    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("DEV-NOT-FOUND", testInfo)
    AssertTest CStr(queryResult("Status")) = modDeviceExpiryRefresh.QS_NOT_FOUND, _
        "NOT-FOUND 请求应返回 DEVICE_NOT_FOUND，当前=" & CStr(queryResult("Status"))

    ' ---- A5：受控 MULTI 场景 ----
    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("DEV-MULTI", testInfo)
    AssertTest CStr(queryResult("Status")) = modDeviceExpiryRefresh.QS_MULTIPLE, _
        "MULTI 请求应返回 DEVICE_MULTIPLE_MATCHES"

    ' ---- A6：受控 QUERY_FAIL 场景 ----
    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("DEV-QUERY-FAIL", testInfo)
    AssertTest CStr(queryResult("Status")) = modDeviceExpiryRefresh.QS_QUERY_FAILED, _
        "QUERY-FAIL 请求应返回 QUERY_FAILED"

    ' ---- A7：受控 NO-DATE 场景 ----
    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("DEV-NO-DATE", testInfo)
    AssertTest CStr(queryResult("Status")) = modDeviceExpiryRefresh.QS_NO_VALID_DATE, _
        "NO-DATE 请求应返回 NO_VALID_DATE"

    ' ---- A8：恢复真实适配器模式后不再提供模拟结果 ----
    modQueryAdapter.EnableRealAdapters
    Set queryResult = modQueryAdapter.QueryDeviceViaAdapter("CONTROLLED-TEST", testInfo)
    AssertTest IsRealAdapterNotReadyStatus(CStr(queryResult("Status"))), _
        "恢复真实模式后不得再返回受控模拟结果，当前=" & CStr(queryResult("Status"))
    AssertTest Not CBool(queryResult("DateAvailable")), _
        "恢复真实模式后不得携带有效日期"

    RunAdapterControlledTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunAdapterControlledTests = "FAIL: " & CStr(failureNumber) & " - " & failureText
End Function

' 真实适配器拿不到真实日期时的合法状态：未部署桥接或缺凭据都算未就绪，
' 但不论哪种都必须是失败态，不能是 QUERY_SUCCESS。
Private Function IsRealAdapterNotReadyStatus(ByVal status As String) As Boolean
    IsRealAdapterNotReadyStatus = _
        (status = modDeviceExpiryRefresh.QS_ADAPTER_NOT_READY) Or _
        (status = modDeviceExpiryRefresh.QS_QUERY_FAILED)
End Function

' 时间预算验证（验收条件 5：连接 3s、响应 5s、整轮 30s）
Public Function RunBudgetControlledTests() As String
    Dim budgetCheck As Object
    Dim scanElapsedBefore As Long
    Dim scanElapsedAfter As Long

    On Error GoTo TestFailed

    ' ---- B1：整轮 30s 预算 ----
    modQueryAdapter.StartRoundBudget 30000
    AssertTest modQueryAdapter.GetRoundTotalBudgetMs() = 30000, "整轮预算应为 30000ms"
    AssertTest Not modQueryAdapter.IsRoundBudgetExpired(), "新预算不应已耗尽"

    ' ---- B2：连接与响应预算在整轮预算内应充足 ----
    AssertTest Not modQueryAdapter.IsConnectionBudgetExpired(3000), _
        "30s 整轮预算下 3s 连接预算应充足"
    AssertTest Not modQueryAdapter.IsResponseBudgetExpired(5000), _
        "30s 整轮预算下 5s 响应预算应充足"

    ' ---- B3：整轮剩余不足时，单次连接和响应预算判定为不可用 ----
    modQueryAdapter.StartRoundBudget 1000
    AssertTest modQueryAdapter.IsConnectionBudgetExpired(3000), _
        "剩余 1s 时 3s 连接预算应判为不足"
    AssertTest modQueryAdapter.IsResponseBudgetExpired(5000), _
        "剩余 1s 时 5s 响应预算应判为不足"

    ' ---- B4：预算耗尽后检查点返回查询失败结果 ----
    modQueryAdapter.StartRoundBudget 0
    Set budgetCheck = modQueryAdapter.CheckBudgetAtCheckpoint("TEST", "预算耗尽检查点")
    AssertTest Not budgetCheck Is Nothing, "预算耗尽时检查点应返回结果"
    AssertTest CStr(budgetCheck("Status")) = modDeviceExpiryRefresh.QS_QUERY_FAILED, _
        "预算耗尽结果状态应为 QUERY_FAILED"
    AssertTest modQueryAdapter.IsRoundBudgetExpired(), "0ms 预算应立即判为耗尽"

    ' ---- B5：预算充足时检查点返回 Nothing ----
    modQueryAdapter.StartRoundBudget 30000
    Set budgetCheck = modQueryAdapter.CheckBudgetAtCheckpoint("TEST", "预算充足检查点")
    AssertTest budgetCheck Is Nothing, "预算充足时检查点应返回 Nothing"

    ' ---- B6：等待不超过剩余预算 ----
    AssertTest modQueryAdapter.WaitWithinBudget(20), "预算充足时等待应返回 True"

    ' ---- B7：整轮查询预算只计查询时间 ----
    ' 这条预算挡的是计量系统慢，不是记录单大：一次查询都没发起时，
    ' 墙钟流逝不得消耗预算，否则慢工作簿会在首次查询前就被判为预算耗尽。
    modQueryAdapter.StartRoundBudget 400
    BusyWaitMs 600
    AssertTest Not modQueryAdapter.IsRoundBudgetExpired(), _
        "未发起查询时，墙钟流逝不得消耗整轮查询预算"
    modQueryAdapter.BeginQuerySegment
    BusyWaitMs 600
    modQueryAdapter.EndQuerySegment
    AssertTest Not modQueryAdapter.IsQuerySegmentOpen(), _
        "查询计时段必须成对合上，否则此后的时间都会被当成查询时间"
    AssertTest modQueryAdapter.IsRoundBudgetExpired(), _
        "查询计时段内的耗时必须消耗整轮查询预算"

    ' ---- B8：查询耗时不得计入记录单扫描预算 ----
    ' 两者共用一段墙钟时，一次慢查询会把扫描预算一并吃光：扫描随即在第一个
    ' 单元格就判超时，headerCount 停在 0，"没来得及扫到有效期表头"于是被写成
    ' "记录单里没有有效期字段"——记录单里明明有那一列，这是假阴性。
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    scanElapsedBefore = modEquipmentTableScan.GetCalibrationScanElapsedMs()
    modQueryAdapter.BeginQuerySegment
    BusyWaitMs 600
    modQueryAdapter.EndQuerySegment
    scanElapsedAfter = modEquipmentTableScan.GetCalibrationScanElapsedMs()
    AssertTest modQueryAdapter.GetRoundElapsedMs() >= 500, _
        "查询计时段内的 600ms 必须计入整轮查询预算，当前：" & _
        CStr(modQueryAdapter.GetRoundElapsedMs()) & "ms"
    AssertTest scanElapsedAfter - scanElapsedBefore < 300, _
        "查询耗时不得计入记录单扫描预算，扫描时钟多走了 " & _
        CStr(scanElapsedAfter - scanElapsedBefore) & "ms"

    ' 非扫描与非查询操作（如样车读取、写回等）耗时同样不得计入记录单扫描预算
    scanElapsedBefore = modEquipmentTableScan.GetCalibrationScanElapsedMs()
    BusyWaitMs 400
    scanElapsedAfter = modEquipmentTableScan.GetCalibrationScanElapsedMs()
    AssertTest scanElapsedAfter - scanElapsedBefore < 100, _
        "非扫描操作耗时不得计入记录单扫描预算，当前多走了 " & _
        CStr(scanElapsedAfter - scanElapsedBefore) & "ms"

    ' 扫描计时段内的耗时必须计入扫描预算
    scanElapsedBefore = modEquipmentTableScan.GetCalibrationScanElapsedMs()
    modEquipmentTableScan.BeginCalibrationScanSegment
    BusyWaitMs 300
    modEquipmentTableScan.EndCalibrationScanSegment
    scanElapsedAfter = modEquipmentTableScan.GetCalibrationScanElapsedMs()
    AssertTest scanElapsedAfter - scanElapsedBefore >= 200, _
        "扫描计时段内的耗时必须计入扫描预算，当前仅记录 " & _
        CStr(scanElapsedAfter - scanElapsedBefore) & "ms"

    RunBudgetControlledTests = "PASS"
    Exit Function

TestFailed:
    RunBudgetControlledTests = "FAIL: " & CStr(Err.Number) & " - " & Err.Description
End Function

' 凭据接口验证（验收条件 2：凭据来自系统凭据管理器）
' 本测试不写入真实凭据，只验证"凭据不可用即未就绪"的不变式
Public Function RunCredentialTests() As String
    Dim cred As Object
    Dim encoded As String
    Dim tempCredPath As String
    Dim fixtureWorkbook As Workbook
    Dim sheetFixture As Worksheet
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo TestFailed

    ' ---- C1：Base64 往返（凭据经标准输入传递的编码基础） ----
    encoded = modQueryAdapter.ToBase64Unicode("a'b c-测试")
    AssertTest Len(encoded) > 0, "Base64 编码不应为空"
    AssertTest modQueryAdapter.FromBase64Unicode(encoded) = "a'b c-测试", _
        "Base64 往返必须还原原文"

    ' ---- C2：清除缓存后仍按系统凭据管理器结果判断 ----
    modQueryAdapter.ClearCredentialCache

    ' ---- C3：凭据读取结果与适配器就绪状态一致 ----
    Set cred = modQueryAdapter.GetQueryCredential()
    If cred Is Nothing Then
        AssertTest Not modQueryAdapter.IsCredentialConfigured(), _
            "读不到凭据时 IsCredentialConfigured 应为 False"
    Else
        AssertTest cred.Exists("UserName") And cred.Exists("PasswordAvailable"), _
            "凭据结果必须包含 UserName 与 PasswordAvailable"
    End If

    ' ---- C4：共享凭据文件优先于系统凭据管理器 ----
    ' 所有来源测试都在临时工作簿里运行，真实设置表不会盖过共享文件
    Set fixtureWorkbook = Workbooks.Add(xlWBATWorksheet)
    Set sheetFixture = fixtureWorkbook.Worksheets(1)
    sheetFixture.Name = "SelfTestCredentialSheet"
    modQueryAdapter.OverrideCredentialWorkbook fixtureWorkbook
    ' 只写临时目录，不碰真实部署目录，也不读真实凭据
    tempCredPath = Environ$("TEMP") & "\er_cred_selftest.ini"
    ' 账号两侧留空格验证会被裁剪；密码两侧留空格验证原样保留，
    ' 密码被悄悄裁剪只表现为认证失败，很难从现场排查出来
    WriteTempCredentialFile tempCredPath, _
        "; 自测临时凭据" & vbCrLf & "UserName= selftest-user " & vbCrLf & _
        "Password= p@ss w0rd " & vbCrLf & _
        "BootstrapUserName=selftest-boot" & vbCrLf & "BootstrapPassword= boot pw "
    modQueryAdapter.OverrideSharedCredentialPath tempCredPath
    modQueryAdapter.ClearCredentialCache

    Set cred = modQueryAdapter.GetQueryCredential()
    AssertTest Not cred Is Nothing, "共享凭据文件存在时必须能读到凭据"
    AssertTest CStr(cred("UserName")) = "selftest-user", _
        "共享凭据文件的账号必须原样读出，当前=" & CStr(cred("UserName"))
    AssertTest CStr(cred("Password")) = " p@ss w0rd ", _
        "共享凭据文件的密码必须原样读出（含首尾空格与符号）"
    AssertTest CBool(cred("PasswordAvailable")), "共享凭据文件有密码时应标记为可用"
    AssertTest CStr(cred("Source")) = "SharedCredentialFile", _
        "凭据来源应标记为共享凭据文件，当前=" & CStr(cred("Source"))
    AssertTest modQueryAdapter.IsCredentialConfigured(), _
        "共享凭据文件可用时 IsCredentialConfigured 应为 True"
    AssertTest InStr(1, modQueryAdapter.GetCredentialSourceDescription(), _
        "selftest-user", vbTextCompare) = 0, "凭据来源描述不得回显账号"
    AssertTest InStr(1, modQueryAdapter.GetCredentialSourceDescription(), _
        "p@ss w0rd", vbTextCompare) = 0, "凭据来源描述不得回显密码"

    ' ---- C4b：同一个共享凭据文件里的接入账号与业务账号互不串用 ----
    Set cred = modQueryAdapter.GetBootstrapCredential()
    AssertTest Not cred Is Nothing, "共享凭据文件里的接入账号必须能读到"
    AssertTest CStr(cred("UserName")) = "selftest-boot", _
        "接入账号必须来自 BootstrapUserName，当前=" & CStr(cred("UserName"))
    AssertTest CStr(cred("Password")) = " boot pw ", _
        "接入密码必须原样读出（含首尾空格）"
    AssertTest modQueryAdapter.IsBootstrapCredentialConfigured(), _
        "共享凭据文件配了接入账号时 IsBootstrapCredentialConfigured 应为 True"
    AssertTest InStr(1, modQueryAdapter.GetBootstrapCredentialSourceDescription(), _
        "boot pw", vbTextCompare) = 0, "接入账号来源描述不得回显密码"

    ' ---- C4b-2：旧部署文件常见的 Key = value 不得带入分隔空格 ----
    WriteTempCredentialFile tempCredPath, _
        "UserName = selftest-user" & vbCrLf & "Password = old-pw" & vbCrLf & _
        "BootstrapUserName = selftest-boot" & vbCrLf & _
        "BootstrapPassword = old-boot-pw"
    modQueryAdapter.ClearCredentialCache
    Set cred = modQueryAdapter.GetQueryCredential()
    AssertTest CStr(cred("Password")) = "old-pw", _
        "Key = value 的业务密码不得包含分隔空格"
    Set cred = modQueryAdapter.GetBootstrapCredential()
    AssertTest CStr(cred("Password")) = "old-boot-pw", _
        "Key = value 的接入密码不得包含分隔空格"

    ' ---- C4c：工作表输入区优先于共享凭据文件 ----
    ' 多个工位共用同一套账号，账号直接填在随工作簿分发的表里，必须盖过其他来源
    modQueryAdapter.OverrideCredentialSheet sheetFixture
    sheetFixture.Range("B9").Value2 = " sheet-user "
    sheetFixture.Range("D9").Value2 = " sheet pw "
    ' 上一版的接入账号输入区已取消，第 10 行整行是状态行：这里照上一版填满，
    ' 用来确认接入账号不会再被工作表里的内容顶掉
    sheetFixture.Range("B10").Value2 = " sheet-boot "
    sheetFixture.Range("D10").Value2 = " sheet boot pw "
    modQueryAdapter.ClearCredentialCache

    Set cred = modQueryAdapter.GetQueryCredential()
    AssertTest Not cred Is Nothing, "工作表填了账号密码就必须能读到"
    AssertTest CStr(cred("Source")) = "SettingsSheet", _
        "工作表来源必须盖过共享凭据文件，当前=" & CStr(cred("Source"))
    AssertTest CStr(cred("UserName")) = "sheet-user", _
        "工作表账号必须去掉首尾空格，当前=[" & CStr(cred("UserName")) & "]"
    AssertTest CStr(cred("Password")) = " sheet pw ", _
        "工作表密码必须原样读出（含首尾空格）"
    AssertTest CBool(cred("PasswordAvailable")), "工作表有密码时应标记为可用"

    ' 接入账号不再从工作表读：第 10 行是状态行，填了也不能盖过共享凭据文件，
    ' 否则状态文本会被当成接入账号，只表现为握手失败
    Set cred = modQueryAdapter.GetBootstrapCredential()
    AssertTest Not cred Is Nothing, "接入账号必须仍能从共享凭据文件读到"
    AssertTest CStr(cred("Source")) = "SharedCredentialFile", _
        "工作表第 10 行不得成为接入账号来源，当前=" & CStr(cred("Source"))
    AssertTest CStr(cred("UserName")) <> "sheet-boot", _
        "接入账号不得取工作表第 10 行的内容"

    AssertTest InStr(1, modQueryAdapter.GetCredentialSourceDescription(), _
        "sheet-user", vbTextCompare) = 0, "工作表来源描述不得回显账号"
    AssertTest InStr(1, modQueryAdapter.GetCredentialSourceDescription(), _
        "sheet pw", vbTextCompare) = 0, "工作表来源描述不得回显密码"
    AssertTest InStr(1, modQueryAdapter.GetCredentialSourceShortText(), "明文") > 0, _
        "工作表来源短标签必须标注明文"

    ' ---- C4d：只填账号不填密码视为未配置，回退共享凭据文件 ----
    ' 否则"账号存入凭据管理器"清空密码格之后，残留的账号会一直挡住后面的来源，
    ' 现场只看到 CREDENTIAL_UNAVAILABLE，很难想到是表里剩了半组账号
    sheetFixture.Range("D9").ClearContents
    modQueryAdapter.ClearCredentialCache

    Set cred = modQueryAdapter.GetQueryCredential()
    AssertTest Not cred Is Nothing, "工作表缺密码时必须回退到共享凭据文件"
    AssertTest CStr(cred("Source")) = "SharedCredentialFile", _
        "工作表只填账号不得被采纳，当前=" & CStr(cred("Source"))

    ' ---- C4e：没有输入区的工作簿照常回退，不报错 ----
    modQueryAdapter.OverrideCredentialSheet Nothing
    modQueryAdapter.ClearCredentialCache
    Set cred = modQueryAdapter.GetQueryCredential()
    AssertTest Not cred Is Nothing, "没有输入区时必须回退到共享凭据文件"
    AssertTest CStr(cred("Source")) = "SharedCredentialFile", _
        "没有输入区时来源应为共享凭据文件，当前=" & CStr(cred("Source"))

    ' ---- C4f：不走覆盖钩子，按真实表名定位输入区 ----
    ' 覆盖钩子只能验证读取逻辑；表名或单元格地址写错的表现同样是"填了不生效"，
    ' 在独立工作簿里使用真实表名，确认默认查找路径能命中
    sheetFixture.Name = "自动化设置"
    sheetFixture.Range("B9").Value2 = "real-sheet-user"
    sheetFixture.Range("D9").Value2 = "real-sheet-pw"
    modQueryAdapter.ClearCredentialCache

    Set cred = modQueryAdapter.GetQueryCredential()
    AssertTest Not cred Is Nothing, "真实表名的输入区必须能读到账号"
    AssertTest CStr(cred("Source")) = "SettingsSheet", _
        "默认查找路径应命中自动化设置表，当前=" & CStr(cred("Source"))
    AssertTest CStr(cred("UserName")) = "real-sheet-user", _
        "业务账号必须取 B9，当前=" & CStr(cred("UserName"))

    sheetFixture.Name = "SelfTestCredentialSheet"
    modQueryAdapter.ClearCredentialCache

    ' ---- C5：缺账号的凭据文件视为无效，回退系统凭据管理器 ----
    WriteTempCredentialFile tempCredPath, "; 只有注释与空密码" & vbCrLf & "Password=only-pwd"
    modQueryAdapter.ClearCredentialCache
    Set cred = modQueryAdapter.GetQueryCredential()
    If Not cred Is Nothing Then
        AssertTest CStr(cred("Source")) <> "SharedCredentialFile", _
            "缺账号的凭据文件不得被采纳"
    End If

    ' ---- C6：凭据文件不存在时不报错，回退系统凭据管理器 ----
    DeleteTempCredentialFile tempCredPath
    modQueryAdapter.ClearCredentialCache
    Set cred = modQueryAdapter.GetQueryCredential()
    If Not cred Is Nothing Then
        AssertTest CStr(cred("Source")) <> "SharedCredentialFile", _
            "凭据文件已删除时不得再返回文件来源"
    End If

    ' ---- C7：接入账号三个来源都缺失时回退内置默认，业务账号没有默认 ----
    ' 官方客户端内置的握手凭据各工位相同，内置后现场只需填业务账号。
    ' 本机凭据管理器可能配过接入账号，因此只在来源确为内置默认时断言取值。
    Set cred = modQueryAdapter.GetBootstrapCredential()
    AssertTest Not cred Is Nothing, "三个来源都缺失时接入账号必须回退内置默认"
    If CStr(cred("Source")) = "BuiltInDefault" Then
        AssertTest Len(CStr(cred("UserName"))) > 0 And Len(CStr(cred("Password"))) > 0, _
            "内置默认接入账号的账号和密码都不得为空"
        AssertTest CBool(cred("PasswordAvailable")), "内置默认接入账号应标记密码可用"
        AssertTest modQueryAdapter.IsBootstrapCredentialConfigured(), _
            "内置默认生效时 IsBootstrapCredentialConfigured 应为 True"
        AssertTest InStr(1, modQueryAdapter.GetBootstrapCredentialSourceShortText(), _
            "内置默认") > 0, "内置默认的短标签必须标明内置默认"
        AssertTest InStr(1, modQueryAdapter.GetBootstrapCredentialSourceDescription(), _
            CStr(cred("Password")), vbBinaryCompare) = 0, "内置默认来源描述不得回显密码"
        AssertTest InStr(1, modQueryAdapter.GetBootstrapCredentialSourceDescription(), _
            CStr(cred("UserName")), vbBinaryCompare) = 0, "内置默认来源描述不得回显账号"
    End If

    ' 自测关闭内置默认后必须回到未配置，BOOTSTRAP_CREDENTIAL_UNAVAILABLE 路径仍然可达
    modQueryAdapter.OverrideBuiltInBootstrapDefault True
    modQueryAdapter.ClearCredentialCache
    Set cred = modQueryAdapter.GetBootstrapCredential()
    If Not cred Is Nothing Then
        AssertTest CStr(cred("Source")) <> "BuiltInDefault", _
            "关闭内置默认后不得再返回内置默认来源"
    End If
    modQueryAdapter.OverrideBuiltInBootstrapDefault False
    modQueryAdapter.ClearCredentialCache

    ' 业务账号没有内置默认：所有来源都缺失时仍视为未配置
    Set cred = modQueryAdapter.GetQueryCredential()
    If Not cred Is Nothing Then
        AssertTest CStr(cred("Source")) <> "BuiltInDefault", "业务账号不得有内置默认"
    End If

    modQueryAdapter.OverrideSharedCredentialPath vbNullString
    modQueryAdapter.OverrideCredentialWorkbook Nothing
    modQueryAdapter.ClearCredentialCache
    fixtureWorkbook.Close SaveChanges:=False

    RunCredentialTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    DeleteTempCredentialFile tempCredPath
    modQueryAdapter.OverrideCredentialSheet Nothing
    modQueryAdapter.OverrideSharedCredentialPath vbNullString
    modQueryAdapter.OverrideCredentialWorkbook Nothing
    modQueryAdapter.OverrideBuiltInBootstrapDefault False
    modQueryAdapter.ClearCredentialCache
    If Not fixtureWorkbook Is Nothing Then fixtureWorkbook.Close SaveChanges:=False
    On Error GoTo 0
    RunCredentialTests = "FAIL: " & CStr(failureNumber) & " - " & failureText
End Function

' 自测辅助：按 UTF-8 写临时凭据文件
Private Sub WriteTempCredentialFile( _
    ByVal filePath As String, ByVal fileText As String)

    Dim stream As Object

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText fileText
    stream.SaveToFile filePath, 2
    stream.Close
End Sub

Private Sub DeleteTempCredentialFile(ByVal filePath As String)
    Dim fileSystem As Object

    If filePath = vbNullString Then Exit Sub
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If fileSystem.FileExists(filePath) Then fileSystem.DeleteFile filePath, True
End Sub

' 未就绪分支说明（验收条件 8）
Public Function RunAdapterInfoTests() As String
    Dim info As String
    Dim notReadyInfo As String

    On Error GoTo TestFailed

    modQueryAdapter.EnableRealAdapters

    info = modQueryAdapter.GetAdapterConfigDescription()
    AssertTest Len(info) > 0, "适配器配置描述不应为空"
    AssertTest InStr(1, info, "受控适配器", vbTextCompare) = 0, _
        "真实适配器模式下描述不应标注为受控适配器"

    notReadyInfo = modQueryAdapter.GetNotReadyAdapterInfo()
    AssertTest InStr(1, notReadyInfo, "CalibrationBridge.Authentication") > 0, _
        "应列出 CalibrationBridge.Authentication"
    AssertTest InStr(1, notReadyInfo, "CalibrationBridge.DeviceQuery") > 0, _
        "应列出 CalibrationBridge.DeviceQuery"
    AssertTest InStr(1, notReadyInfo, "CalibrationBridge.EffectiveExpiryDate") > 0, _
        "应列出 CalibrationBridge.EffectiveExpiryDate"

    RunAdapterInfoTests = "PASS"
    Exit Function

TestFailed:
    RunAdapterInfoTests = "FAIL: " & CStr(Err.Number) & " - " & Err.Description
End Function

' ============ 夹具与断言 ============

' 创建记录单夹具：A=设备编号，B=设备名称，C=有效期，设备行从第 2 行开始
Private Function CreateDeviceFixture( _
    ByVal deviceNumberValue As String, _
    ByVal deviceNameValue As String, _
    ByVal expiryDate As Date, _
    Optional ByVal useDate1904 As Boolean = False) As Workbook

    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim reportWs As Worksheet

    Set wb = Workbooks.Add(xlWBATWorksheet)
    ' 日期基准必须在写入任何日期之前切换，否则已有单元格会跟着位移
    If useDate1904 Then wb.Date1904 = True

    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range(FIXTURE_NUMBER_COL & "1").Value2 = "设备编号"
    recordWs.Range(FIXTURE_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(FIXTURE_EXPIRY_COL & "1").Value2 = "有效期"

    AppendDeviceRow recordWs, 2, deviceNumberValue, deviceNameValue, expiryDate

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"

    Set CreateDeviceFixture = wb
End Function

' 创建并排设备表夹具：左右两张设备表共用第 1 行表头，各有独立的编号/名称/有效期列
Private Function CreateSideBySideFixture( _
    ByVal leftNumberValue As String, _
    ByVal leftNameValue As String, _
    ByVal leftExpiryDate As Date, _
    ByVal rightNumberValue As String, _
    ByVal rightNameValue As String, _
    ByVal rightExpiryDate As Date) As Workbook

    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim reportWs As Worksheet

    Set wb = Workbooks.Add(xlWBATWorksheet)

    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range(SIDE_LEFT_NUMBER_COL & "1").Value2 = "设备编号"
    recordWs.Range(SIDE_LEFT_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(SIDE_LEFT_EXPIRY_COL & "1").Value2 = "有效期"
    recordWs.Range(SIDE_RIGHT_NUMBER_COL & "1").Value2 = "设备编号"
    recordWs.Range(SIDE_RIGHT_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(SIDE_RIGHT_EXPIRY_COL & "1").Value2 = "有效期"

    AppendSideDeviceRow recordWs, 2, SIDE_LEFT_NUMBER_COL, SIDE_LEFT_NAME_COL, _
        SIDE_LEFT_EXPIRY_COL, leftNumberValue, leftNameValue, leftExpiryDate
    AppendSideDeviceRow recordWs, 2, SIDE_RIGHT_NUMBER_COL, SIDE_RIGHT_NAME_COL, _
        SIDE_RIGHT_EXPIRY_COL, rightNumberValue, rightNameValue, rightExpiryDate

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"

    Set CreateSideBySideFixture = wb
End Function

Private Sub AppendSideDeviceRow( _
    ByVal recordWs As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal numberCol As String, _
    ByVal nameCol As String, _
    ByVal expiryCol As String, _
    ByVal deviceNumberValue As String, _
    ByVal deviceNameValue As String, _
    ByVal expiryDate As Date)

    recordWs.Range(numberCol & CStr(rowIndex)).Value2 = deviceNumberValue
    recordWs.Range(nameCol & CStr(rowIndex)).Value2 = deviceNameValue
    recordWs.Range(expiryCol & CStr(rowIndex)).NumberFormat = "yyyy-mm-dd"
    recordWs.Range(expiryCol & CStr(rowIndex)).Value = expiryDate
End Sub

' 创建缺列并排夹具：右表只有设备名称和有效期，没有自己的设备编号列。
' 右设备无号可取时必须保留原值并阻断，绝不能回退去读左表的编号列。
Private Function CreatePartialSideBySideFixture( _
    ByVal leftNumberValue As String, _
    ByVal leftNameValue As String, _
    ByVal leftExpiryDate As Date, _
    ByVal rightNameValue As String, _
    ByVal rightExpiryDate As Date) As Workbook

    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim reportWs As Worksheet

    Set wb = Workbooks.Add(xlWBATWorksheet)

    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range(PARTIAL_LEFT_NUMBER_COL & "1").Value2 = "设备编号"
    recordWs.Range(PARTIAL_LEFT_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(PARTIAL_LEFT_EXPIRY_COL & "1").Value2 = "有效期"
    recordWs.Range(PARTIAL_RIGHT_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(PARTIAL_RIGHT_EXPIRY_COL & "1").Value2 = "有效期"

    recordWs.Range(PARTIAL_LEFT_NUMBER_COL & "2").Value2 = leftNumberValue
    recordWs.Range(PARTIAL_LEFT_NAME_COL & "2").Value2 = leftNameValue
    recordWs.Range(PARTIAL_LEFT_EXPIRY_COL & "2").NumberFormat = "yyyy-mm-dd"
    recordWs.Range(PARTIAL_LEFT_EXPIRY_COL & "2").Value = leftExpiryDate
    recordWs.Range(PARTIAL_RIGHT_NAME_COL & "2").Value2 = rightNameValue
    recordWs.Range(PARTIAL_RIGHT_EXPIRY_COL & "2").NumberFormat = "yyyy-mm-dd"
    recordWs.Range(PARTIAL_RIGHT_EXPIRY_COL & "2").Value = rightExpiryDate

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"

    Set CreatePartialSideBySideFixture = wb
End Function

' 创建并列双有效期夹具：同一张表有"检定有效期"和"校准有效期"两列，
' 两列之间没有另一张表的身份列，编号仍应从本表最左侧的设备编号列读到。
Private Function CreateDualExpiryFixture( _
    ByVal deviceNumberValue As String, _
    ByVal deviceNameValue As String, _
    ByVal inspectExpiryDate As Date, _
    ByVal calibrateExpiryDate As Date) As Workbook

    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim reportWs As Worksheet

    Set wb = Workbooks.Add(xlWBATWorksheet)

    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range(DUAL_NUMBER_COL & "1").Value2 = "设备编号"
    recordWs.Range(DUAL_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(DUAL_INSPECT_COL & "1").Value2 = "检定有效期"
    recordWs.Range(DUAL_CALIBRATE_COL & "1").Value2 = "校准有效期"

    recordWs.Range(DUAL_NUMBER_COL & "2").Value2 = deviceNumberValue
    recordWs.Range(DUAL_NAME_COL & "2").Value2 = deviceNameValue
    recordWs.Range(DUAL_INSPECT_COL & "2:" & DUAL_CALIBRATE_COL & "2").NumberFormat = _
        "yyyy-mm-dd"
    recordWs.Range(DUAL_INSPECT_COL & "2").Value = inspectExpiryDate
    recordWs.Range(DUAL_CALIBRATE_COL & "2").Value = calibrateExpiryDate

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"

    Set CreateDualExpiryFixture = wb
End Function

' 创建同时带"国环设备编号"和"设备编号"两列的夹具：查询只能认设备编号列
Private Function CreateNationalNumberFixture( _
    ByVal nationalNumberValue As String, _
    ByVal deviceNameValue As String, _
    ByVal deviceNumberValue As String, _
    ByVal expiryDate As Date) As Workbook

    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim reportWs As Worksheet

    Set wb = Workbooks.Add(xlWBATWorksheet)

    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range(NAT_NATIONAL_COL & "1").Value2 = "国环设备编号"
    recordWs.Range(NAT_NAME_COL & "1").Value2 = "设备名称"
    recordWs.Range(NAT_NUMBER_COL & "1").Value2 = "设备编号"
    recordWs.Range(NAT_EXPIRY_COL & "1").Value2 = "校准有效日期"

    recordWs.Range(NAT_NATIONAL_COL & "2").Value2 = nationalNumberValue
    recordWs.Range(NAT_NAME_COL & "2").Value2 = deviceNameValue
    recordWs.Range(NAT_NUMBER_COL & "2").Value2 = deviceNumberValue
    recordWs.Range(NAT_EXPIRY_COL & "2").NumberFormat = "yyyy-mm-dd"
    recordWs.Range(NAT_EXPIRY_COL & "2").Value = expiryDate

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"

    Set CreateNationalNumberFixture = wb
End Function

' 追加一行设备记录；有效期单元格显式使用日期格式，保证具备日期语义
Private Sub AppendDeviceRow( _
    ByVal recordWs As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal deviceNumberValue As String, _
    ByVal deviceNameValue As String, _
    ByVal expiryDate As Date)

    recordWs.Range(FIXTURE_NUMBER_COL & CStr(rowIndex)).Value2 = deviceNumberValue
    recordWs.Range(FIXTURE_NAME_COL & CStr(rowIndex)).Value2 = deviceNameValue
    recordWs.Range(FIXTURE_EXPIRY_COL & CStr(rowIndex)).NumberFormat = "yyyy-mm-dd"
    recordWs.Range(FIXTURE_EXPIRY_COL & CStr(rowIndex)).Value = expiryDate
End Sub

' 读取夹具中某行的有效期
Private Function ExpiryValue( _
    ByVal recordWs As Worksheet, _
    ByVal rowIndex As Long) As Date

    ExpiryValue = CDate(recordWs.Range(FIXTURE_EXPIRY_COL & CStr(rowIndex)).Value)
End Function

' 开启受控模拟并重置一轮状态
Private Sub PrepareControlledRound( _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    modQueryAdapter.EnableControlledAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.BeginControlledWritebackFixture
    outputRow = 5
    issueLog = vbNullString
    issueCount = 0
End Sub

' 统一调用被测入口：区段固定为第 1-20 行
Private Function RunRefresh( _
    ByVal recordWs As Worksheet, _
    ByVal resultWs As Worksheet, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long) As Boolean

    RunRefresh = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordWs, 1, 20, "Report", reportNumber, reportTestEnd, _
        resultWs, outputRow, issueLog, issueCount)
End Function

' 带记录单类别调用被测入口：只有 "RDE" 会启用按出厂编号前缀归组的查询规则
Private Function RunRefreshWithCategory( _
    ByVal recordWs As Worksheet, _
    ByVal resultWs As Worksheet, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByVal recordFormCategory As String, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long) As Boolean

    RunRefreshWithCategory = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordWs, 1, 20, "Report", reportNumber, reportTestEnd, _
        resultWs, outputRow, issueLog, issueCount, recordFormCategory)
End Function

' 指定区段范围调用被测入口，用于验证同一轮内跨区段的缓存与预算行为
Private Function RunRefreshSection( _
    ByVal recordWs As Worksheet, _
    ByVal resultWs As Worksheet, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long) As Boolean

    RunRefreshSection = modEmissionReportCore.RefreshRecordDevicesForProofreading( _
        recordWs, sectionStartRow, sectionEndRow, "Report", reportNumber, reportTestEnd, _
        resultWs, outputRow, issueLog, issueCount)
End Function

Private Sub CloseFixture(ByRef fixtureWorkbook As Workbook)
    If fixtureWorkbook Is Nothing Then Exit Sub
    fixtureWorkbook.Close SaveChanges:=False
    Set fixtureWorkbook = Nothing
End Sub

Private Function CreateResultSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets("校对结果")
    On Error GoTo 0
    If Not ws Is Nothing Then
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "校对结果"
    End If
    ws.Range("A1:J1").Value = Array( _
        "报告表", "报告编号", "项目", "位置", "设备编号", _
        "严重程度", "说明", "原日期", "新日期", "状态详情")
    ws.Range("A1:J1").Font.Bold = True
    Set CreateResultSheet = ws
End Function

' 墙钟等待：不走 modQueryAdapter.WaitWithinBudget（那一支自带预算判定），
' 预算用例要的正是"时间确实流逝了"这件事本身。
Private Sub BusyWaitMs(ByVal waitMs As Long)
    Dim startTick As Double
    Dim elapsedMs As Double

    startTick = Timer
    Do
        elapsedMs = (Timer - startTick) * 1000#
        If elapsedMs < 0 Then elapsedMs = elapsedMs + 86400000# ' 跨午夜
        If elapsedMs >= waitMs Then Exit Do
        DoEvents
    Loop
End Sub

Private Sub AssertTest(ByVal condition As Boolean, ByVal messageText As String)
    If Not condition Then
        Err.Raise vbObjectError + 3501, "modDeviceExpiryRefreshSelfTest", messageText
    End If
End Sub

' P1-2 回归验证：
'   1) 设备编号列存在纵向合并（多通道共用一个出厂编号格，含补零数值格式）时，非首行设备必须能读到锚点编号；
'   2) 并排设备表采用双行表头（设备名称/设备编号纵向合并 rows 1:2，校准有效期在 row 2）时，
'      右表缺编号列不得越界偷读左表编号列。
Public Function RunMergedDeviceNumberAndHeaderSelfTests() As String

    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim reportWs As Worksheet
    Dim resultWs As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim blocked As Boolean
    Dim testEndDate As Date
    Dim expectedNewDate As Date
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo TestFailed

    testEndDate = DateSerial(2024, 6, 15)
    expectedNewDate = DateAdd("yyyy", 1, Date)

    ' 用例 1：纵向合并设备编号（A2:A3 合并，补零格式 0045502987）
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range("A1").Value2 = "设备编号"
    recordWs.Range("B1").Value2 = "设备名称"
    recordWs.Range("C1").Value2 = "校准有效期"

    recordWs.Range("A2").NumberFormat = "0000000000"
    recordWs.Range("A2").Value2 = 45502987#
    recordWs.Range("A2:A3").Merge

    recordWs.Range("B2").Value2 = "排气分析仪通道1"
    recordWs.Range("C2").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C2").Value = DateSerial(2023, 1, 1)

    recordWs.Range("B3").Value2 = "排气分析仪通道2"
    recordWs.Range("C3").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C3").Value = DateSerial(2023, 1, 1)

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"
    Set resultWs = CreateResultSheet(wb)
    PrepareControlledRound outputRow, issueLog, issueCount

    blocked = RunRefresh(recordWs, resultWs, "R-MERGE-NUM", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest Not blocked, "纵向合并编号格的非首行设备应正常更新且不阻断"
    AssertTest CDate(recordWs.Range("C2").Value) = expectedNewDate, _
        "纵向合并首行有效期应更新为计量系统新日期"
    AssertTest CDate(recordWs.Range("C3").Value) = expectedNewDate, _
        "纵向合并次行有效期应读到锚点编号并更新为计量系统新日期"
    AssertTest InStr(1, CStr(resultWs.Cells(5, "H").Value2), "设备：0045502987;", vbTextCompare) > 0, _
        "纵向合并编号格首行应保留前导零出厂编号 0045502987"
    AssertTest InStr(1, CStr(resultWs.Cells(6, "H").Value2), "设备：0045502987;", vbTextCompare) > 0, _
        "纵向合并编号格次行应读到锚点前导零出厂编号 0045502987"
    CloseFixture wb

    ' 用例 2：双行纵向合并表头的并排设备表（左表 A1:A2 编号、B1:B2 名称、C2 校准有效期；
    ' 右表 E1:E2 名称、F2 校准有效期，无编号列）
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range("A1").Value2 = "设备编号"
    recordWs.Range("A1:A2").Merge
    recordWs.Range("B1").Value2 = "设备名称"
    recordWs.Range("B1:B2").Merge
    recordWs.Range("C1").Value2 = "计量信息"
    recordWs.Range("C2").Value2 = "校准有效期"

    recordWs.Range("E1").Value2 = "设备名称"
    recordWs.Range("E1:E2").Merge
    recordWs.Range("F1").Value2 = "计量信息"
    recordWs.Range("F2").Value2 = "校准有效期"

    recordWs.Range("A3").Value2 = "DEV-LEFT-MERGE"
    recordWs.Range("B3").Value2 = "底盘测功机"
    recordWs.Range("C3").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C3").Value = DateSerial(2023, 1, 1)

    recordWs.Range("E3").Value2 = "温湿度计"
    recordWs.Range("F3").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("F3").Value = DateSerial(2023, 1, 1)

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"
    Set resultWs = CreateResultSheet(wb)
    PrepareControlledRound outputRow, issueLog, issueCount

    blocked = RunRefresh(recordWs, resultWs, "R-MERGE-HDR", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest blocked, "双行合并表头下右表缺编号列必须保留阻断，不得越界读左表编号"
    AssertTest CDate(recordWs.Range("C3").Value) = expectedNewDate, _
        "双行合并表头下左表设备应正常匹配本表纵向合并编号列并更新"
    AssertTest CDate(recordWs.Range("F3").Value) = DateSerial(2023, 1, 1), _
        "双行合并表头下右表缺编号列时原过期日期不得被左表编号覆盖"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        "双行合并表头下只应查询左表设备一次，右表无号不得发起查询"
    CloseFixture wb

    ' 用例 3：跨表横向合并单元格（左表 C4:E4 横向越界延伸到右表设备编号列 E）不得被右表当作本表设备编号
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.Range("A1").Value2 = "设备编号"
    recordWs.Range("B1").Value2 = "设备名称"
    recordWs.Range("C1").Value2 = "校准有效期"
    recordWs.Range("E1").Value2 = "设备编号"
    recordWs.Range("F1").Value2 = "设备名称"
    recordWs.Range("G1").Value2 = "校准有效期"

    recordWs.Range("C2").Value2 = "DEV-CROSS-MERGE"
    recordWs.Range("C2:E2").Merge
    recordWs.Range("F2").Value2 = "右表气压计"
    recordWs.Range("G2").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("G2").Value = DateSerial(2023, 1, 1)

    Set reportWs = wb.Worksheets.Add(After:=recordWs)
    reportWs.Name = "Report"
    Set resultWs = CreateResultSheet(wb)
    PrepareControlledRound outputRow, issueLog, issueCount

    blocked = RunRefresh(recordWs, resultWs, "R-CROSS-MERGE", _
        testEndDate, outputRow, issueLog, issueCount)

    AssertTest blocked, "跨表横向合并入右表编号列时必须拒绝越界锚点并保留阻断"
    AssertTest CDate(recordWs.Range("G2").Value) = DateSerial(2023, 1, 1), _
        "跨表横向合并入右表编号列时右表过期日期不得被更新"
    AssertTest modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        "跨表横向合并入右表编号列时不得发起查询"
    CloseFixture wb

    modQueryAdapter.EnableRealAdapters
    RunMergedDeviceNumberAndHeaderSelfTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    CloseFixture wb
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunMergedDeviceNumberAndHeaderSelfTests = _
        "FAIL: " & CStr(failureNumber) & " - " & failureText
End Function
