Attribute VB_Name = "modDeviceExpiryRefresh"
Option Explicit
Option Private Module

'==========================================================================
' 设备有效期自动更新模块
' 涵盖票据 02-06：
'   02: 设备编号读取与离线查询契约
'   03: 完成单设备校对更新闭环
'   04: 同轮多设备去重与范围保护
'   05: 查询或写回失败时保留阻断
'   06: 连续校对重试与缓存一致性
'
' 关键约束：
'   - 过期设备只从 modEquipmentTableScan.ScanRecordSectionValidityCandidates 的区段扫描
'     结果中取（议题 05）：区段遍历、有效期表头识别、隐藏判定、可打印范围、窗口与单元格
'     判定都不在本模块另建，与记录单设备校准有效期检查认出同一批有效期单元格。
'   - 受控模拟查询只能由 modQueryAdapter.EnableControlledAdapters 显式开启，
'     任何异常都不得回退到"模拟成功"，否则会把虚构日期写进记录单并解除出具阻断。
'   - 一轮校对调用一次 InitializeDeviceRefreshRound；整轮时间预算在那里启动，
'     区段入口只消费预算，不重置预算。
'   - 共享记录单的写回依据必须落到工作簿台账（隐藏定义名称）：轮次状态每轮清空，
'     而单元格里已是新有效期，只靠进程内缓存会在下一轮和重开工作簿后丢掉阻断。
'   - 同一单元格先后多次自动更新时，每次的校准区间都要留存：复判按报告自身的试验
'     结束日挑覆盖它的那一段，只保留最新一次会把更早的报告误判为检测时已过期。
'   - 出厂编号原样进入更新记录；查询编号由 ResolveDeviceQueryNumber 得出：微粒计数分析仪
'     取括号前的主体，RDE 记录单区段按主机前缀归组，其余原样；两者不同时记录里同时写明。
'==========================================================================

' ---- 查询结果状态代码 ----
Public Const QS_SUCCESS As String = "QUERY_SUCCESS"           ' 查询成功，有有效日期
Public Const QS_NO_NUMBER As String = "DEVICE_NO_NUMBER"      ' 设备行无编号
Public Const QS_NOT_FOUND As String = "DEVICE_NOT_FOUND"      ' 编号未找到
Public Const QS_MULTIPLE As String = "DEVICE_MULTIPLE_MATCHES"' 多条匹配
Public Const QS_QUERY_FAILED As String = "QUERY_FAILED"       ' 查询过程失败
Public Const QS_NO_VALID_DATE As String = "NO_VALID_DATE"     ' 无有效日期
Public Const QS_PARSE_FAILED As String = "RESPONSE_PARSE_FAILED"' 响应不可解析
Public Const QS_ADAPTER_NOT_READY As String = "ADAPTER_NOT_READY"' 适配器未就绪

' ---- 写回状态代码 ----
Private Const WS_WRITTEN As String = "DATE_WRITTEN"            ' 已覆盖新日期
Private Const WS_SAME_DATE As String = "SAME_DATE_SKIPPED"     ' 相同日期跳过
Private Const WS_PROTECTED As String = "CELL_PROTECTED"        ' 受保护/只读
Private Const WS_WRITE_FAILED As String = "WRITE_FAILED"       ' 写回出错
' 写回出错且回滚也出错：单元格可能已被改动，不能登记为"保留原值"
Private Const WS_ROLLBACK_FAILED As String = "WRITE_ROLLBACK_FAILED"
Private Const WS_NO_WRITE_NEEDED As String = "NO_WRITE_NEEDED" ' 无需写回
' 写回有效期的统一显示格式（年-月-日）
Private Const EXPIRY_NUMBER_FORMAT As String = "yyyy-mm-dd"
Private Const WS_CONTROLLED_REJECTED As String = "CONTROLLED_WRITEBACK_REJECTED"
' 检测当日实际已过期（校准晚于检测结束日，或最新有效期仍早于检测结束日）：不替换
Private Const WS_EXPIRED_AT_TEST As String = "EXPIRED_AT_TEST_DATE"
' 计量系统未返回最近校准日期，无法确认检测当日是否有效：不替换
Private Const WS_NO_CALIBRATION_DATE As String = "CALIBRATION_DATE_UNAVAILABLE"
' 共享记录单：已由其他报告写回，对本报告检测结束日亦有效，不重复写回、不阻断
Private Const WS_SHARED_VALID As String = "SHARED_UPDATE_VALID_AT_TEST"

' ---- 写回台账：工作簿级隐藏定义名称 ----
' 共享记录单的阻断结论必须跨轮、跨"关闭再打开"保留。轮次状态在
' InitializeDeviceRefreshRound 会被清空，而单元格里已经是新有效期，较早的报告
' 不再被判为过期，也就不会再核对最近校准日期，上一轮的阻断就此丢失。
' 因此把原日期、写回日期和查询依据一并写进工作簿的隐藏定义名称，
' 之后每一轮都重新载入，按各报告自己的试验结束日复判。
' 单元格位置另存为一条引用型隐藏定义名称（锚点）：插行、删列和工作表改名时
' Excel 会自行调整该引用，台账不会被结构调整误判为失效。
' 台账只对登记时那台设备成立：复判前按当前行重新读设备编号，换了设备就不再套用。
Private Const WRITEBACK_LEDGER_PREFIX As String = "__DevExpiryWB_"
' 分片标记用 Z：十六进制键里不会出现该字母，InStrRev 定位不会切错位置
Private Const WRITEBACK_LEDGER_CHUNK_TAG As String = "_Z"
' 锚点标记用 Y/X：同样不会出现在十六进制键里，分片枚举不会把锚点当成载荷。
' Y 锚有效期单元格，X 锚该设备所属的有效期表头——复判读设备编号要靠它定位列。
Private Const WRITEBACK_LEDGER_ANCHOR_TAG As String = "_Y"
Private Const WRITEBACK_LEDGER_HEADER_TAG As String = "_X"
Private Const WRITEBACK_LEDGER_CHUNK_LEN As Long = 180
Private Const WRITEBACK_LEDGER_MAX_CHUNKS As Long = 64
' 同一行列可能先后登记过多条记录（早先那条已随插行移走），键位按序探测空位
Private Const WRITEBACK_LEDGER_MAX_SLOTS As Long = 256
Private Const WRITEBACK_LEDGER_VERSION As String = "V2"
' 兼容过渡期可能已写入的 V3 载荷；新写入始终保持 V2 并在尾部追加可选字段，避免旧版插件清空台账
Private Const WRITEBACK_LEDGER_VERSION_COMPAT_V3 As String = "V3"
Private Const WRITEBACK_LEDGER_SEPARATOR As String = "|"
Private Const WRITEBACK_LEDGER_FIELD_COUNT As Long = 15
' 校准区间表是在原有 15 个字段之后追加的第 16 个字段：没有该字段的早期记录仍可解析，
' 按顶层字段补出单段区间。段间用分号、段内用逗号，报告编号转义后写入。
Private Const WRITEBACK_LEDGER_INTERVAL_FIELD As Long = 15
' 在校准区间表之后追加的第 17 个可选字段：OriginalDateDeviceKey（原有效期归属的稳定设备身份键）
Private Const WRITEBACK_LEDGER_ORIGINAL_OWNER_FIELD As Long = 16
Private Const WRITEBACK_LEDGER_INTERVAL_SEPARATOR As String = ";"
Private Const WRITEBACK_LEDGER_INTERVAL_FIELD_SEPARATOR As String = ","
Private Const WRITEBACK_LEDGER_INTERVAL_FIELD_COUNT As Long = 5
' 同一单元格保留的校准区间条数上限：相同区间不重复登记，正常一台设备一年才多一段；
' 超出上限时丢最早的一段，避免载荷撑破分片上限导致整条台账保不住
Private Const WRITEBACK_LEDGER_MAX_INTERVALS As Long = 64
' 1904 日期系统的单元格序列比 VBA 日期序列小 1462 天
Private Const WORKBOOK_DATE1904_OFFSET_DAYS As Double = 1462


' ---- 整轮默认时间预算 ----
Public Const DEFAULT_ROUND_BUDGET_MS As Long = 30000

' ---- RDE 记录单区段的类别标识：与 modEmissionReportCore.GetRecordFormCategory 的返回值一致 ----
Public Const RDE_RECORD_FORM_CATEGORY As String = "RDE"


' ---- 已检查设备缓存（同轮去重） ----
Private mRoundDeviceCache As Object
' 已写回的单元格：原日期与查询依据，供共享记录单的其他报告按自身试验结束日重新判定。
' 本轮登记的记录与从工作簿台账载入的历史记录都放在这里，两者结构一致
Private mRoundWrittenCells As Object
' 本轮已载入过写回台账的工作簿：每个工作簿只枚举一次定义名称
Private mLedgerLoadedWorkbooks As Object

' ---- 区段表头位置缓存（每轮清空） ----
Private mSectionHeaderCache As Object

' ---- 受控查询计数（每轮清零，供自测验证同轮去重） ----
Private mControlledQueryCount As Long
' DEV-RECAL 受控夹具已进到第几段校准区间：跨轮保留，由 ResetControlledRecalFixture 归零
Private mControlledRecalStage As Long
' ---- 受控夹具：有效期写回故障模式 ----
Private Const FEW_FAULT_NONE As Long = 0              ' 不注入故障
Private Const FEW_FAULT_WRITE As Long = 1             ' 写值时报错，回滚正常恢复原值
Private Const FEW_FAULT_ROLLBACK_RESTORED As Long = 2 ' 回滚已恢复原值后再报错
Private Const FEW_FAULT_NO_RESTORE As Long = 3        ' 回滚报错且未恢复原值：新日期留在单元格
Private Const FEW_FAULT_READBACK As Long = 4          ' 写回成功但读回复核失败
Private mForcedExpiryWriteFault As Long


' 受控夹具：让有效期写回注入故障。回滚可以在恢复原值之后再报错，也可以
' 报错且不恢复原值（新日期留在单元格）。跨轮保留，由自测显式关闭。
Public Sub BeginForcedExpiryWriteFaultFixture( _
    ByVal rollbackAlsoFails As Boolean, _
    Optional ByVal leaveWrittenValue As Boolean = False)

    If leaveWrittenValue Then
        mForcedExpiryWriteFault = FEW_FAULT_NO_RESTORE
    ElseIf rollbackAlsoFails Then
        mForcedExpiryWriteFault = FEW_FAULT_ROLLBACK_RESTORED
    Else
        mForcedExpiryWriteFault = FEW_FAULT_WRITE
    End If
End Sub

' 受控夹具：写回成功后让读回复核失败，供自测复现"读回失败仍登记保留日期台账"。
Public Sub BeginForcedExpiryReadbackFailureFixture()
    mForcedExpiryWriteFault = FEW_FAULT_READBACK
End Sub

' 受控夹具统一收尾：无论哪种故障模式都归零
' （与 modEquipmentTableScan.EndForcedScanBudgetExpiredFixture 同一口径）。
Public Sub EndForcedExpiryWriteFaultFixture()
    mForcedExpiryWriteFault = FEW_FAULT_NONE
End Sub


' ---- 设备编号表头判定 ----
' 1 = 明确的设备编号表头；2 = 裸"编号"，仅在没有明确表头时兜底；0 = 不是编号表头
Private Function DeviceNumberHeaderRank( _
    ByVal normalizedHeaderText As String) As Long

    If normalizedHeaderText = vbNullString Then Exit Function
    If IsExcludedNumberHeaderText(normalizedHeaderText) Then Exit Function

    If InStr(1, normalizedHeaderText, DecodeU("8BBE,5907,7F16,53F7"), vbTextCompare) > 0 Or _
       InStr(1, normalizedHeaderText, DecodeU("4EEA,5668,7F16,53F7"), vbTextCompare) > 0 Or _
       InStr(1, normalizedHeaderText, DecodeU("5668,5177,7F16,53F7"), vbTextCompare) > 0 Or _
       InStr(1, normalizedHeaderText, "DeviceNo", vbTextCompare) > 0 Or _
       InStr(1, normalizedHeaderText, "DeviceNumber", vbTextCompare) > 0 Or _
       InStr(1, normalizedHeaderText, "EquipmentNo", vbTextCompare) > 0 Then
        DeviceNumberHeaderRank = 1
        Exit Function
    End If

    If InStr(1, normalizedHeaderText, DecodeU("7F16,53F7"), vbTextCompare) > 0 Then
        DeviceNumberHeaderRank = 2
    End If
End Function

' 排除非设备编号的"编号"列，避免按证书号或报告号查询计量系统。
' "国环设备编号/国环编号"是本所内部台账编号，计量系统按出厂编号匹配（"编号"列即出厂编号），
' 因此一并排除，取号只认同表的"设备编号/编号"列。
Private Function IsExcludedNumberHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    Dim labels As Variant
    Dim i As Long

    labels = Array( _
        DecodeU("8BC1,4E66"), DecodeU("62A5,544A"), DecodeU("5408,540C"), DecodeU("59D4,6258"), _
        DecodeU("6837,54C1"), DecodeU("8F66,8F86"), DecodeU("53D1,52A8,673A"), DecodeU("5E8F,53F7"), _
        DecodeU("56FD,73AF"))

    For i = LBound(labels) To UBound(labels)
        If InStr(1, normalizedHeaderText, CStr(labels(i)), vbTextCompare) > 0 Then
            IsExcludedNumberHeaderText = True
            Exit Function
        End If
    Next i
End Function

' ============ 公开接口 ============

' 初始化一轮设备刷新（在校对开始时调用一次）
' 同时启动整轮时间预算：一轮 = 一次报告校对执行，不是一个记录单区段
Public Sub InitializeDeviceRefreshRound( _
    Optional ByVal roundBudgetMs As Long = DEFAULT_ROUND_BUDGET_MS)

    EnsureRoundState
    mRoundDeviceCache.RemoveAll
    mSectionHeaderCache.RemoveAll
    mRoundWrittenCells.RemoveAll
    mLedgerLoadedWorkbooks.RemoveAll
    mControlledQueryCount = 0
    modEquipmentTableScan.InitializeCalibrationScanRound

    ' 初始化查询适配器框架（票据 07）；默认真实适配器，未就绪即显式报错
    modQueryAdapter.InitializeQueryAdapters
    modQueryAdapter.StartRoundBudget roundBudgetMs
End Sub

' 保证轮次状态容器存在：调用方漏调 InitializeDeviceRefreshRound 时不抛 91 错误
Private Sub EnsureRoundState()
    If mRoundDeviceCache Is Nothing Then
        Set mRoundDeviceCache = CreateObject("Scripting.Dictionary")
        mRoundDeviceCache.CompareMode = vbTextCompare
    End If
    If mSectionHeaderCache Is Nothing Then
        Set mSectionHeaderCache = CreateObject("Scripting.Dictionary")
        mSectionHeaderCache.CompareMode = vbTextCompare
    End If
    If mRoundWrittenCells Is Nothing Then
        Set mRoundWrittenCells = CreateObject("Scripting.Dictionary")
        mRoundWrittenCells.CompareMode = vbTextCompare
    End If
    If mLedgerLoadedWorkbooks Is Nothing Then
        Set mLedgerLoadedWorkbooks = CreateObject("Scripting.Dictionary")
        mLedgerLoadedWorkbooks.CompareMode = vbTextCompare
    End If

    ' 调用方漏调 InitializeDeviceRefreshRound 时，仍按默认预算执行，
    ' 否则预算总额为 0 会让所有设备立刻被判为"预算耗尽"
    If Not modQueryAdapter.IsRoundBudgetStarted() Then
        modQueryAdapter.StartRoundBudget DEFAULT_ROUND_BUDGET_MS
    End If
End Sub

' ============ 按样车试验结束日期判定 ============
' 只有一个日期时，结论与文案都与单车口径一致；有多个日期时，写回门槛与共享单元格复判
' 对每个日期分别成立才算通过，更新记录列出参与判定的全部日期。

' 按样车顺序追加日期，同一天只保留一次
Public Sub AddDistinctTestEndDate(ByVal testEnds As Collection, ByVal testEnd As Date)

    Dim existing As Variant

    If testEnds Is Nothing Then Exit Sub
    For Each existing In testEnds
        If DateDiff("d", CDate(existing), testEnd) = 0 Then Exit Sub
    Next existing
    testEnds.Add testEnd
End Sub

' 日期去重；调用方没有给出逐车日期时退回单一试验结束日期
Public Function NormalizePerVehicleTestEnds( _
    ByVal perVehicleTestEnds As Collection, _
    ByVal fallbackTestEnd As Date) As Collection

    Dim normalized As Collection
    Dim testEnd As Variant

    Set normalized = New Collection
    If Not perVehicleTestEnds Is Nothing Then
        For Each testEnd In perVehicleTestEnds
            AddDistinctTestEndDate normalized, CDate(testEnd)
        Next testEnd
    End If
    If normalized.Count = 0 Then normalized.Add fallbackTestEnd
    Set NormalizePerVehicleTestEnds = normalized
End Function

' 最晚的试验结束日期：过期扫描按它判定，即可找出对任一辆车已过期的设备
Public Function LatestTestEndDate(ByVal testEnds As Collection, _
    Optional ByVal fallbackDate As Date = #1/1/1900#) As Date

    LatestTestEndDate = BoundaryTestEndDate(testEnds, True, fallbackDate)
End Function

' 最早的试验结束日期：校准日期晚于它时，更新记录把校准日期标为“下一次校准日期”
Public Function EarliestTestEndDate(ByVal testEnds As Collection, _
    Optional ByVal fallbackDate As Date = #1/1/1900#) As Date

    EarliestTestEndDate = BoundaryTestEndDate(testEnds, False, fallbackDate)
End Function

' 取日期集合的最晚（wantLatest = True）或最早日期；集合为空时返回 fallbackDate
Private Function BoundaryTestEndDate( _
    ByVal testEnds As Collection, _
    ByVal wantLatest As Boolean, _
    ByVal fallbackDate As Date) As Date

    Dim testEnd As Variant
    Dim boundary As Date
    Dim found As Boolean

    BoundaryTestEndDate = fallbackDate
    If testEnds Is Nothing Then Exit Function

    For Each testEnd In testEnds
        If Not found Then
            boundary = CDate(testEnd)
            found = True
        ElseIf wantLatest Then
            If CDate(testEnd) > boundary Then boundary = CDate(testEnd)
        ElseIf CDate(testEnd) < boundary Then
            boundary = CDate(testEnd)
        End If
    Next testEnd
    If found Then BoundaryTestEndDate = boundary
End Function

' 按样车顺序列出全部日期，供更新记录的“检测结束日期”一栏展示
Public Function JoinTestEndDateList(ByVal testEnds As Collection) As String

    Dim testEnd As Variant
    Dim joined As String

    If testEnds Is Nothing Then Exit Function
    If testEnds.Count = 0 Then Exit Function

    For Each testEnd In testEnds
        If Len(joined) > 0 Then joined = joined & DecodeU("3001")
        joined = joined & Format$(CDate(testEnd), "yyyy-mm-dd")
    Next testEnd
    JoinTestEndDateList = joined
End Function

' 多个日期时附在失败说明之后，指明第一个不满足的样车试验结束日期；
' 写回门槛与共享单元格复判共用这一句，两条路径的文案保持一致
Private Function FailingTestEndSuffix(ByVal testEnd As Date) As String
    FailingTestEndSuffix = _
        DecodeU("FF08,672A,6EE1,8DB3,7684,6837,8F66,8BD5,9A8C") & _
        DecodeU("7ED3,675F,65E5,671F,FF1A") & _
        Format$(testEnd, "yyyy-mm-dd") & DecodeU("FF09")
End Function

' 判定结果登记检测结束日期：TestEndDate 取最晚日期；有多个日期时另记全部日期与最早日期，
' 单一日期的结果结构与文案不变
Private Sub SetResultTestEndDates(ByVal result As Object, ByVal testEnds As Collection)
    result("TestEndDate") = LatestTestEndDate(testEnds)
    If testEnds.Count > 1 Then
        result("TestEndDateText") = JoinTestEndDateList(testEnds)
        result("TestEndDateMin") = EarliestTestEndDate(testEnds)
    End If
End Sub

' 主入口：对记录单中指定区段执行设备有效期自动更新
' 包括编号读取、查询、写回、重新校验及结果记录
' 返回是否至少有一个设备需要阻断（仍过期或失败）
' recordFormCategory 为该区段对应报告的记录单类别（GetRecordFormCategory 的返回值）：
' 只有 "RDE" 会启用按出厂编号前缀归组查询的规则，其余类别出厂编号原样送查。
' perVehicleTestEnds 为各样车的试验结束日期；省略时按 reportTestEnd 单一日期判定，与单车口径一致。
Public Function ExecuteDeviceExpiryRefresh( _
    ByVal recordWs As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportSheetName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    Optional ByVal includeScanDiagnostics As Boolean = True, _
    Optional ByVal recordFormCategory As String = vbNullString, _
    Optional ByVal perVehicleTestEnds As Collection, _
    Optional ByRef reusableScanResult As Object) As Collection

    Dim issues As Collection
    Dim expiredDevices As Collection
    Dim sectionScanResult As Object
    Dim deviceIndex As Long
    Dim deviceInfo As Object
    Dim deviceNumber As String
    Dim queryNumber As String
    Dim queryResult As Object
    Dim refreshResult As Object
    Dim budgetCheck As Object
    Dim budgetExhausted As Boolean
    Dim scanWindowTruncated As Boolean
    Dim scanTimedOut As Boolean
    Dim scanWindowDiagnostic As String
    Dim effectiveTestEnds As Collection

    Set issues = New Collection
    Set ExecuteDeviceExpiryRefresh = issues
    Set reusableScanResult = Nothing

    ' 过期扫描按最晚日期找出对任一辆车过期的设备；写回门槛与共享复判再逐个日期判定
    Set effectiveTestEnds = NormalizePerVehicleTestEnds(perVehicleTestEnds, reportTestEnd)

    EnsureRoundState
    ' 提前载入工作簿台账：扫描区段时需检测单元格是否残留旧设备写回的未来有效期
    EnsureWorkbookLedgerLoaded recordWs.Parent

    ' 第一步：收集本节中所有过期设备及编号
    Set expiredDevices = CollectExpiredDevicesInSection( _
        recordWs, sectionStartRow, sectionEndRow, _
        reportSheetName, reportNumber, LatestTestEndDate(effectiveTestEnds), _
        scanWindowTruncated, scanTimedOut, scanWindowDiagnostic, recordFormCategory, _
        sectionScanResult)

    ' 校对入口会对同一区段另跑一遍有效期校验扫描并自行登记这两条诊断，
    ' 由调用方关掉这里的登记，避免同一区段出现两条相同的截断/超时结果。
    If includeScanDiagnostics Then
        If scanWindowTruncated Then
            issues.Add BuildScanWindowWarningIssue( _
                recordWs, sectionStartRow, sectionEndRow, scanWindowDiagnostic)
        End If
        If scanTimedOut Then
            issues.Add BuildScanTimeoutIssue( _
                recordWs, sectionStartRow, sectionEndRow)
        End If
    End If

    ' 共享记录单：已被其他报告写回、对本报告已不显示为过期的单元格，
    ' 仍按本报告自身的试验结束日重新判定，不因已写回而跳过
    AppendSharedWrittenCellVerdicts issues, recordWs, sectionStartRow, sectionEndRow, _
        reportNumber, effectiveTestEnds, expiredDevices, recordFormCategory

    If expiredDevices Is Nothing Then
        If Not sectionScanResult Is Nothing And Not scanTimedOut And _
           Not modEquipmentTableScan.IsCalibrationScanBudgetExpired() Then
            Set reusableScanResult = sectionScanResult
        End If
        Exit Function
    End If
    If expiredDevices.Count = 0 Then
        If Not sectionScanResult Is Nothing And Not scanTimedOut And _
           Not modEquipmentTableScan.IsCalibrationScanBudgetExpired() Then
            Set reusableScanResult = sectionScanResult
        End If
        Exit Function
    End If

    ' 第二步：本区段待查编号一次查完——桥接在一个子进程里复用同一会话，
    ' 握手与两层认证只做一次；结果预填本轮缓存，下面的逐台循环照旧从缓存取。
    PrefetchDeviceQueries expiredDevices

    ' 第三步：按查询编号去重，逐台应用（受整轮预算控制）
    ' 查询编号通常就是出厂编号；微粒计数分析仪取括号前主体，RDE 区段按主机前缀归组
    ' （见 ResolveDeviceQueryNumber），同一查询编号的各行共用一次查询，因此拿到同一有效期。
    ' 预取没能覆盖到的编号（预算已耗尽、或适配器逐台失败）仍走单台路径，不静默跳过。
    For deviceIndex = 1 To expiredDevices.Count
        Set deviceInfo = expiredDevices(deviceIndex)
        deviceNumber = CStr(deviceInfo("DeviceNumber"))
        queryNumber = CStr(deviceInfo("QueryNumber"))

        budgetExhausted = False

        If queryNumber <> vbNullString And mRoundDeviceCache.Exists(queryNumber) Then
            ' 同轮去重：已查询过的编号直接复用结果。
            ' 缓存命中不发起新查询，因此预算耗尽也不得丢弃本轮已经查到的结果。
            Set queryResult = mRoundDeviceCache(queryNumber)
        Else
            ' ---- 预算检查点：耗尽后不再发起新查询，但仍逐台记录并保留阻断 ----
            Set budgetCheck = modQueryAdapter.CheckBudgetAtCheckpoint( _
                queryNumber, DecodeU("7B2C,0020") & CStr(deviceIndex) & _
                DecodeU("0020,53F0,8BBE,5907,67E5,8BE2,524D"))

            If Not budgetCheck Is Nothing Then
                Set queryResult = budgetCheck
                budgetExhausted = True
            Else
                Set queryResult = QueryDeviceExpiryTimed(queryNumber, deviceInfo)
                If queryNumber <> vbNullString And Not queryResult Is Nothing Then
                    mRoundDeviceCache.Add queryNumber, queryResult
                End If
            End If
        End If

        ' 第四步：根据查询结果执行写回和重新校验
        Set refreshResult = ApplyDeviceRefreshResult( _
            recordWs, deviceInfo, queryResult, effectiveTestEnds)

        If budgetExhausted Then refreshResult("TimedOut") = True

        ' 第五步：生成更新记录，交由校对流程按既有格式登记
        issues.Add BuildRefreshIssue(refreshResult)
    Next deviceIndex
End Function

' ============ 共享记录单：本轮写回登记与其他报告的重新判定 ============

' 检测当日有效性判定（写回门槛）：每个试验结束日期都满足
' 校准日期 <= 检测结束日期 <= 有效期 才返回 True；否则返回 False 并给出写回状态与原因。
' 单一日期沿用原文案；多个日期时在原因后注明第一个不满足的日期。
Private Function EvaluateValidityAtTestDate( _
    ByVal calibrationAvailable As Boolean, _
    ByVal calibrationDate As Variant, _
    ByVal systemExpiryDate As Date, _
    ByVal testEndDates As Collection, _
    ByRef failStatus As String, _
    ByRef failDetail As String, _
    Optional ByVal priorEntry As Object = Nothing) As Boolean

    Dim testEnd As Variant
    Dim singleFailStatus As String
    Dim singleFailDetail As String
    Dim checkedByNewQuery As Boolean
    Dim latestTestEnd As Date

    failStatus = vbNullString
    failDetail = vbNullString
    If testEndDates Is Nothing Then Exit Function
    If testEndDates.Count = 0 Then Exit Function

    For Each testEnd In testEndDates
        If Not IsTestDateCoveredByPriorBasis(priorEntry, CDate(testEnd)) Then
            checkedByNewQuery = True
            If Not EvaluateValidityAtSingleTestDate( _
                calibrationAvailable, calibrationDate, systemExpiryDate, _
                CDate(testEnd), singleFailStatus, singleFailDetail) Then

                failStatus = singleFailStatus
                failDetail = singleFailDetail
                If testEndDates.Count > 1 Then _
                    failDetail = failDetail & FailingTestEndSuffix(CDate(testEnd))
                Exit Function
            End If
        End If
    Next testEnd

    ' 即使所有试验日都已被既有原有效期或历史区间覆盖，也不得把未经核验的事后校准
    ' 或无校准日期的查询结果直接写回单元格；至少须满足最晚试验结束日的检测当日有效性。
    If Not checkedByNewQuery Then
        latestTestEnd = LatestTestEndDate(testEndDates)
        If Not EvaluateValidityAtSingleTestDate( _
            calibrationAvailable, calibrationDate, systemExpiryDate, _
            latestTestEnd, singleFailStatus, singleFailDetail) Then

            failStatus = singleFailStatus
            failDetail = singleFailDetail
            If testEndDates.Count > 1 Then _
                failDetail = failDetail & FailingTestEndSuffix(latestTestEnd)
            Exit Function
        End If
    End If

    EvaluateValidityAtTestDate = True
End Function

' 统一的原有效期覆盖判定：只有原有效期明确归属当前设备（OriginalDateDeviceKey 非空且与
' 当前设备稳定身份一致），且试验结束日期不晚于原有效期时，才可直接认可。
Private Function IsOriginalDateCoveringCurrentDevice( _
    ByVal entry As Object, _
    ByVal testEnd As Date) As Boolean

    Dim ownerKey As String
    Dim currentKey As String

    If entry Is Nothing Then Exit Function
    If Not entry.Exists("OriginalDate") Then Exit Function
    If Not IsDate(entry("OriginalDate")) Then Exit Function

    ownerKey = Trim$(LedgerOptionalText(entry, "OriginalDateDeviceKey"))
    If ownerKey = vbNullString Then Exit Function

    currentKey = DeviceIdentityKeyFromObject(entry)
    If currentKey = vbNullString Then Exit Function
    If StrComp(ownerKey, currentKey, vbTextCompare) <> 0 Then Exit Function

    IsOriginalDateCoveringCurrentDevice = (testEnd <= CDate(entry("OriginalDate")))
End Function

' Whether a single vehicle test end date is already covered by the current device's
' bound original expiry date or a previously verified calibration interval.
Private Function IsTestDateCoveredByPriorBasis( _
    ByVal priorEntry As Object, _
    ByVal testEnd As Date) As Boolean

    Dim matchedInterval As Object

    If priorEntry Is Nothing Then Exit Function

    If IsOriginalDateCoveringCurrentDevice(priorEntry, testEnd) Then
        IsTestDateCoveredByPriorBasis = True
        Exit Function
    End If
    If SelectIntervalForTestEnd(priorEntry, testEnd, matchedInterval) Then
        IsTestDateCoveredByPriorBasis = True
    End If
End Function

' 构造写回门槛用于判断既有覆盖的依据记录：
'   - 台账中已有本单元格记录时：同设备返回该台账记录（沿用其 OriginalDateDeviceKey 与历史区间），
'     换设备且单元格仍为旧写回日期时返回 Nothing；
'   - 单元格首次刷新当前设备时，将当前单元格原有效期绑定到当前设备作为初始依据。
Private Function BuildPriorBasisEntry( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal expiryDate As Date, _
    ByVal result As Object) As Object

    Dim key As String
    Dim entry As Object
    Dim initialBasis As Object
    Dim currentKey As String

    If ws Is Nothing Or valueCell Is Nothing Or result Is Nothing Then Exit Function

    EnsureRoundState
    EnsureWorkbookLedgerLoaded ws.Parent
    key = RoundCellKey(ws, valueCell)
    If mRoundWrittenCells.Exists(key) Then
        Set entry = mRoundWrittenCells(key)
        If IsSameDeviceIdentity(entry, result) Then
            Set BuildPriorBasisEntry = entry
            Exit Function
        End If
        If entry.Exists("WrittenDate") Then
            If DateDiff("d", expiryDate, CDate(entry("WrittenDate"))) = 0 Then
                Exit Function
            End If
        End If
    End If

    currentKey = DeviceIdentityKeyFromObject(result)
    If currentKey = vbNullString Then Exit Function

    Set initialBasis = CreateObject("Scripting.Dictionary")
    initialBasis.CompareMode = vbTextCompare
    initialBasis("OriginalDate") = expiryDate
    initialBasis("OriginalDateDeviceKey") = currentKey
    initialBasis("DeviceNumber") = CStr(result("DeviceNumber"))
    If result.Exists("QueryNumber") Then
        initialBasis("QueryNumber") = CStr(result("QueryNumber"))
    End If
    Set BuildPriorBasisEntry = initialBasis
End Function

' 单个试验结束日期的有效性判定：校准日期 <= 检测结束日期 <= 有效期
Private Function EvaluateValidityAtSingleTestDate( _
    ByVal calibrationAvailable As Boolean, _
    ByVal calibrationDate As Variant, _
    ByVal systemExpiryDate As Date, _
    ByVal reportTestEnd As Date, _
    ByRef failStatus As String, _
    ByRef failDetail As String) As Boolean

    failStatus = vbNullString
    failDetail = vbNullString
    If Not calibrationAvailable Then
        failStatus = WS_NO_CALIBRATION_DATE
        failDetail = _
            DecodeU("8BA1,91CF,7CFB,7EDF,672A,8FD4,56DE,6700,8FD1,6821,51C6,65E5") & _
            DecodeU("671F,FF0C,65E0,6CD5,786E,8BA4,68C0,6D4B,5F53,65E5,662F,5426") & _
            DecodeU("6709,6548")
        Exit Function
    End If
    If CDate(calibrationDate) > reportTestEnd Then
        failStatus = WS_EXPIRED_AT_TEST
        failDetail = _
            DecodeU("68C0,6D4B,65F6,8BBE,5907,5DF2,8FC7,671F,FF0C,6700,8FD1,4E00") & _
            DecodeU("6B21,6821,51C6,53D1,751F,5728,68C0,6D4B,7ED3,675F,65E5,4E4B") & _
            DecodeU("540E,FF0C,4E0D,80FD,8FFD,6EAF,8986,76D6,68C0,6D4B,65F6,7684") & _
            DecodeU("8FC7,671F,72B6,6001")
        Exit Function
    End If
    If systemExpiryDate < reportTestEnd Then
        failStatus = WS_EXPIRED_AT_TEST
        failDetail = _
            DecodeU("68C0,6D4B,65F6,8BBE,5907,5DF2,8FC7,671F,FF0C,8BA1,91CF,7CFB") & _
            DecodeU("7EDF,6700,65B0,6709,6548,671F,4ECD,65E9,4E8E,68C0,6D4B,7ED3") & _
            DecodeU("675F,65E5")
        Exit Function
    End If
    EvaluateValidityAtSingleTestDate = True
End Function

Private Function RoundCellKey(ByVal ws As Worksheet, ByVal cell As Range) As String
    RoundCellKey = RoundCellKeyFromParts( _
        ws.Parent.Name, ws.Name, cell.Address(False, False))
End Function

' 台账还原出来的记录没有 Range 对象，键必须按同一口径拼装
Private Function RoundCellKeyFromParts( _
    ByVal workbookName As String, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As String

    RoundCellKeyFromParts = workbookName & "|" & sheetName & "|" & cellAddress
End Function

' 稳定设备身份比对：
'   - RDE 区段使用查询前缀（QueryNumber 为主机编号，VMJ9GFUB-GS 与 VMJ9GFUB-PN 属于同一套设备）；
'   - 普通设备使用出厂编号（DeviceNumber，无 QueryNumber 时亦回退到 DeviceNumber）。
' 身份相同时视为同一设备（累加校准区间、保留最早原日期）；身份不同时清空区间、重置原日期。
' 提取台账记录或刷新结果中的稳定设备身份键：优先使用查询编号（QueryNumber），否则使用出厂编号（DeviceNumber）
Private Function DeviceIdentityKeyFromObject(ByVal source As Object) As String

    Dim identityKey As String

    If source Is Nothing Then Exit Function
    identityKey = LedgerOptionalText(source, "QueryNumber")
    If identityKey = vbNullString And source.Exists("DeviceNumber") Then
        identityKey = CStr(source("DeviceNumber"))
    End If
    DeviceIdentityKeyFromObject = Trim$(identityKey)
End Function

Private Function IsSameDeviceIdentity( _
    ByVal entry As Object, _
    ByVal result As Object) As Boolean

    Dim oldId As String
    Dim newId As String

    oldId = DeviceIdentityKeyFromObject(entry)
    newId = DeviceIdentityKeyFromObject(result)
    If oldId = vbNullString Or newId = vbNullString Then Exit Function

    IsSameDeviceIdentity = (StrComp(oldId, newId, vbTextCompare) = 0)
End Function

' 台账登记（已验证设备依据登记）：共享记录单的同一单元格无论是因为新日期写回（WS_WRITTEN），
' 还是因同日期换设备校验成功（WS_SAME_DATE），都将已验证的设备身份、查询编号与本次校准依据
' 登记到轮次状态和工作簿台账里，并持久化到工作簿隐藏定义名称。
' 该逻辑与“是否物理写入单元格”解耦：即使单元格已有相同日期无需写回，新设备的有效依据同样必须绑定。
' 供其他报告按自身试验结束日重新判定，下一轮和重开工作簿后同样有效。
' 同一单元格再次更新时，若稳定设备身份未变（同设备重新校准，或 RDE 同套设备换部件），
' 原日期保持最早一次的登记值；顶层的写回日期、有效期和校准日期跟到最新一次，
' 历次校准区间逐段留存供复判挑选。
' 若单元格更换了设备（稳定设备身份改变），则清空历史区间，重置原日期为本次写回前日期，
' 并覆盖设备元数据，避免新设备误沿用旧设备的校准区间。
Private Sub RegisterVerifiedDeviceLedger( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal deviceInfo As Object, _
    ByVal result As Object)

    Dim key As String
    Dim entry As Object
    Dim isNewOrReplaced As Boolean
    Dim isReplacedWithOldDate As Boolean

    EnsureRoundState
    ' 先载入台账：同一单元格此前已被自动更新过时，原日期要沿用最早那次的值，
    ' 否则试验结束日落在两次写回之间的报告会被当成"本来就有效"而漏判。
    EnsureWorkbookLedgerLoaded ws.Parent
    key = RoundCellKey(ws, valueCell)
    If mRoundWrittenCells.Exists(key) Then
        Set entry = mRoundWrittenCells(key)
        If Not IsSameDeviceIdentity(entry, result) Then
            isNewOrReplaced = True
        End If
    Else
        Set entry = CreateObject("Scripting.Dictionary")
        entry.CompareMode = vbTextCompare
        mRoundWrittenCells.Add key, entry
        isNewOrReplaced = True
    End If

    If isNewOrReplaced Then
        isReplacedWithOldDate = False
        If entry.Exists("WrittenDate") Then
            isReplacedWithOldDate = (DateDiff("d", CDate(deviceInfo("ExpiryDate")), CDate(entry("WrittenDate"))) = 0)
        End If

        If isReplacedWithOldDate Then
            ' 单元格系更换设备且残留旧写回日期：沿用此单元格最初的原日期作追溯，
            ' 但清空原有效期归属绑定，避免将旧设备的原有效期套用到新设备上
            If entry.Exists("OriginalDateDeviceKey") Then
                entry.Remove "OriginalDateDeviceKey"
            End If
        Else
            entry("OriginalDate") = deviceInfo("ExpiryDate")
            entry("OriginalDateDeviceKey") = DeviceIdentityKeyFromObject(result)
        End If
        Set entry("Intervals") = New Collection
        If entry.Exists("ManagementNumber") Then entry.Remove "ManagementNumber"
        If entry.Exists("MatchedFactoryNumber") Then entry.Remove "MatchedFactoryNumber"
        If entry.Exists("QueryNumber") Then entry.Remove "QueryNumber"
    End If

    entry("WrittenDate") = result("NewDate")
    entry("DeviceNumber") = CStr(result("DeviceNumber"))
    If result.Exists("QueryNumber") Then
        entry("QueryNumber") = CStr(result("QueryNumber"))
    ElseIf entry.Exists("QueryNumber") Then
        entry.Remove "QueryNumber"
    End If
    entry("DeviceName") = CStr(result("DeviceName"))
    entry("CellAddress") = CStr(result("CellAddress"))
    entry("CellRange") = valueCell.Address(False, False)
    ' 位置一律以活单元格为准，复判时不再凭登记当时的行号
    Set entry("CellRef") = valueCell
    ' 有效期表头：复判时按它定位本表的设备编号列，并排设备表不会串列
    Set entry("HeaderRef") = deviceInfo("HeaderRef")
    entry("Row") = valueCell.Row
    entry("SheetName") = ws.Name
    entry("WorkbookName") = ws.Parent.Name
    entry("ReportNumber") = CStr(deviceInfo("ReportNumber"))
    entry("ReportTestEnd") = deviceInfo("ReportTestEnd")
    entry("SystemExpiryDate") = result("SystemExpiryDate")
    entry("CalibrationDate") = result("CalibrationDate")
    entry("CalibrationDateAvailable") = result("CalibrationDateAvailable")
    entry("QueryTime") = result("QueryTime")
    entry("AdapterSource") = result("AdapterSource")
    If result.Exists("ManagementNumber") Then
        entry("ManagementNumber") = result("ManagementNumber")
    ElseIf entry.Exists("ManagementNumber") Then
        entry.Remove "ManagementNumber"
    End If
    If result.Exists("MatchedFactoryNumber") Then
        entry("MatchedFactoryNumber") = result("MatchedFactoryNumber")
    ElseIf entry.Exists("MatchedFactoryNumber") Then
        entry.Remove "MatchedFactoryNumber"
    End If

    ' 本次写回对应计量系统里一段独立的校准区间（最近校准日 → 查到的有效期）：
    ' 逐段留存，复判时才能按报告自身的试验结束日挑出当时真正生效的那一段。
    ' 保存写回前日期与查询元数据快照，确保各区间审计信息独立准确。
    RegisterWrittenCellInterval entry, result("CalibrationDate"), _
        CBool(result("CalibrationDateAvailable")), CDate(result("SystemExpiryDate")), _
        CDate(result("NewDate")), CStr(deviceInfo("ReportNumber")), _
        deviceInfo("ExpiryDate"), result("QueryTime"), _
        CStr(result("AdapterSource")), CStr(result("DeviceName")), _
        LedgerOptionalText(result, "ManagementNumber"), _
        LedgerOptionalText(result, "MatchedFactoryNumber")

    ' 同步写进工作簿台账：轮次状态下一轮就被清空，跨轮和重开后的复判只能靠它
    PersistWrittenCellEntry ws, valueCell, entry
End Sub

' 已被其他报告写回（本轮或此前若干轮）、对本报告已不显示为过期的单元格，
' 仍按本报告自身试验结束日重新判定；写回该单元格的那份报告本身（同一报告编号、
' 同一试验结束日）和本报告仍判为过期并正常处理的单元格不重复登记。
' 原日期本来就不早于本报告试验结束日的，设备对本报告本就有效，不登记。
' 台账记录必须落在当前校对范围内：位置取锚点解析出的实际单元格，
' 隐藏行列和有效输出范围之外的记录不产生结论，与设备扫描的取舍口径一致。
' 设备身份也要对得上：当前行换了设备时，旧设备的校准依据不再代表这一行；
' 判定按“这一行现在会用哪个编号去查”进行，RDE 区段同一套设备的各部件行因此仍然通用。
Private Sub AppendSharedWrittenCellVerdicts( _
    ByVal issues As Collection, _
    ByVal recordWs As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportNumber As String, _
    ByVal testEndDates As Collection, _
    ByVal expiredDevices As Collection, _
    ByVal recordFormCategory As String)

    Dim reportTestEnd As Date
    Dim key As Variant
    Dim entry As Object
    Dim processed As Object
    Dim printableRange As Range
    Dim valueCell As Range
    Dim cellAddress As String
    Dim currentDeviceNumber As String
    Dim i As Long
    Dim sameReport As Boolean
    Dim sharedVerdict As Object

    ' 同一报告与“原日期不早于试验结束日”的判断按最晚日期；逐车判定在 BuildSharedCellVerdict 中完成
    reportTestEnd = LatestTestEndDate(testEndDates)

    EnsureRoundState
    ' 上一轮（或上一次打开工作簿）写回的单元格已经不再显示为过期，
    ' 只有工作簿台账能让本报告按自身试验结束日重新判定。
    EnsureWorkbookLedgerLoaded recordWs.Parent

    If mRoundWrittenCells.Count = 0 Then Exit Sub

    ' 有效输出范围整段取一次：与区段扫描同源，超出范围的历史记录不参与复判
    Set printableRange = modEquipmentTableScan.GetSectionPrintableRange(recordWs)
    If printableRange Is Nothing Then Exit Sub

    Set processed = CreateObject("Scripting.Dictionary")
    processed.CompareMode = vbTextCompare
    If Not expiredDevices Is Nothing Then
        For i = 1 To expiredDevices.Count
            processed(CStr(expiredDevices(i)("CellAddress"))) = True
        Next i
    End If

    For Each key In mRoundWrittenCells.Keys
        Set entry = mRoundWrittenCells(key)
        Set valueCell = LedgerEntryCellOnSheet(entry, recordWs, "CellRef")
        If Not valueCell Is Nothing Then
            If valueCell.Row >= sectionStartRow And valueCell.Row <= sectionEndRow Then
                If IsCellInProofreadScope(printableRange, valueCell) And _
                   IsLedgerEntryDeviceUnchanged(recordWs, entry, valueCell, _
                       sectionStartRow, sectionEndRow, recordFormCategory, _
                       currentDeviceNumber) Then
                    ' 位置可能已随插行改变：地址与行号按当前单元格刷新后再去重、再展示
                    cellAddress = recordWs.Name & "!" & valueCell.Address(False, False)
                    entry("CellAddress") = cellAddress
                    ' RDE 同一套设备换部件行时出厂编号会变：记录写当前行读到的那个，
                    ' 查询编号（主机前缀）不变，校准依据仍是同一份
                    entry("DeviceNumber") = currentDeviceNumber
                    entry("CellRange") = valueCell.Address(False, False)
                    entry("Row") = valueCell.Row
                    entry("SheetName") = recordWs.Name
                    If Not processed.Exists(cellAddress) Then
                        sameReport = _
                            (StrComp(CStr(entry("ReportNumber")), reportNumber, _
                                vbTextCompare) = 0) And _
                            (DateDiff("d", CDate(entry("ReportTestEnd")), reportTestEnd) = 0)
                        ' 多个日期时同一报告也要复判：登记时只记了最晚日期；
                        ' 只有原有效期明确归属当前设备且覆盖最晚试验结束日时才可直接放行
                        If (Not sameReport Or testEndDates.Count > 1) And _
                           Not IsOriginalDateCoveringCurrentDevice(entry, reportTestEnd) Then
                            Set sharedVerdict = BuildSharedCellVerdict(entry, testEndDates)
                            If CBool(sharedVerdict("Blocking")) Or Not sameReport Then
                                issues.Add BuildRefreshIssue(sharedVerdict)
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next key
End Sub

' 取台账记录里某个锚点当前所在的单元格（keyName 为 CellRef 或 HeaderRef）；
' 不属于本工作表、或引用已失效时返回 Nothing
Private Function LedgerEntryCellOnSheet( _
    ByVal entry As Object, _
    ByVal ws As Worksheet, _
    ByVal keyName As String) As Range

    Dim anchoredCell As Range

    If entry Is Nothing Then Exit Function
    If Not entry.Exists(keyName) Then Exit Function

    On Error GoTo CellUnavailable
    Set anchoredCell = entry(keyName)
    If anchoredCell Is Nothing Then Exit Function
    If Not anchoredCell.Worksheet Is ws Then Exit Function

    Set LedgerEntryCellOnSheet = anchoredCell
    Exit Function

CellUnavailable:
    Err.Clear
End Function

' 台账只对登记时那台设备成立。换了设备后有效期数值可能一模一样，光比日期看不出来，
' 因此按当前行重新读设备编号，用与扫描完全相同的读取口径比对：
'   - 该行必须仍是需校验的设备行（日期语义 + 同行设备名称）；
'   - 该行现在会用的查询编号必须与登记那次一致，否则旧依据不再代表这一行。
' 比的是查询编号而不是整串出厂编号：台账那条记录的校准依据来自 QueryNumber 那一次查询，
' 同样的查询编号今天查还是同一份结果。一般设备查询编号就是出厂编号本身，仍是整串比对；
' RDE 区段同一套 PEMS 的各部件行（VMJ9GFUB-GS、VMJ9GFUB-PN…）解析出同一个主机前缀，
' 记录单把某一行改填同套的另一个部件编号时，校准依据不变，阻断不能就此丢掉；
' 微粒计数分析仪只改括号里的 CPC 附注时同理。
' 记录本身不删：换回原设备时，同一台设备的历史依据仍然成立。
' 刻意不重判 HeaderRef 是否仍被区段扫描认作有效期表头（议题 06 评估后保留）：旧口径下
' （如“有效到期”、缺设备上下文的裸“有效期”）写回过的记录，其校准依据来自对该设备的
' 真实查询，对本报告仍是真的；按新表头口径丢掉它只会在漏判方向上放松阻断。
' 新的写回只出自区段扫描认出的候选，这类记录不会再新增。
Private Function IsLedgerEntryDeviceUnchanged( _
    ByVal ws As Worksheet, _
    ByVal entry As Object, _
    ByVal valueCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal recordFormCategory As String, _
    ByRef currentDeviceNumber As String) As Boolean

    Dim headerCell As Range
    Dim currentExpiryDate As Date
    Dim currentNumber As String
    Dim currentQueryNumber As String
    Dim ledgerQueryNumber As String

    currentDeviceNumber = vbNullString
    Set headerCell = LedgerEntryCellOnSheet(entry, ws, "HeaderRef")
    If headerCell Is Nothing Then Exit Function

    If Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
        ws, headerCell, valueCell, currentExpiryDate) Then Exit Function

    currentNumber = ReadDeviceNumber(ws, valueCell.Row, _
        sectionStartRow, sectionEndRow, headerCell.Row, headerCell.Column)
    If currentNumber = vbNullString Then Exit Function

    currentQueryNumber = ResolveDeviceQueryNumber(currentNumber, recordFormCategory, _
        ReadDeviceNameAtRow(ws, valueCell.Row, sectionStartRow, sectionEndRow, _
            headerCell.Row, headerCell.Column))
    ' 早期台账记录没有单独登记查询编号，那时查询编号就等于出厂编号
    ledgerQueryNumber = LedgerOptionalText(entry, "QueryNumber")
    If ledgerQueryNumber = vbNullString Then _
        ledgerQueryNumber = CStr(entry("DeviceNumber"))

    If StrComp(currentQueryNumber, ledgerQueryNumber, vbTextCompare) <> 0 Then Exit Function

    currentDeviceNumber = currentNumber
    IsLedgerEntryDeviceUnchanged = True
End Function

' 台账复判复用区段扫描的范围口径：隐藏行列不参与（只看锚点，与扫描一致），有效输出
' 范围之外的也不参与。历史记录不得凭旧行号绕开当前工作簿的可见性与打印范围设置。
Private Function IsCellInProofreadScope( _
    ByVal printableRange As Range, _
    ByVal valueCell As Range) As Boolean

    Dim visiblePart As Range

    If printableRange Is Nothing Then Exit Function
    If valueCell Is Nothing Then Exit Function
    If modEquipmentTableScan.AnchorHasHiddenRowsOrColumns(valueCell) Then Exit Function

    On Error Resume Next
    Set visiblePart = Intersect(printableRange, valueCell)
    On Error GoTo 0
    If visiblePart Is Nothing Then Exit Function

    IsCellInProofreadScope = True
End Function

' 共享单元格对本报告的判定结果：结构与 ApplyDeviceRefreshResult 一致，供更新记录登记。
' 判定依据取自轮次状态或工作簿台账里登记的原日期与历次校准区间：同一单元格可能先后
' 被多份报告自动更新，按本报告自身的试验结束日挑出当时真正生效的那一段，
' 而不是一律用最新一次查询的结果。
' testEndDates 为各样车的试验结束日期（已去重）：每个日期各自挑出当日生效的那一段历史区间，
' 后一次写回不能抹掉前一段仍然有效的依据；全部有效才算有效。
Private Function BuildSharedCellVerdict( _
    ByVal entry As Object, _
    ByVal testEndDates As Collection) As Object

    Dim result As Object
    Dim interval As Object
    Dim dateInterval As Object
    Dim testEnd As Variant
    Dim latestTestEnd As Date
    Dim failStatus As String
    Dim failDetail As String
    Dim allDatesValid As Boolean

    latestTestEnd = LatestTestEndDate(testEndDates)
    allDatesValid = True

    ' 覆盖该试验结束日的那一段校准区间；都不覆盖时给出最有说明力的一段作阻断依据。
    ' 全部有效时展示最晚日期所依据的区间，否则展示第一个不满足日期的区间。
    For Each testEnd In testEndDates
        ' Original coverage remains valid only when bound to the current device.
        If Not IsOriginalDateCoveringCurrentDevice(entry, CDate(testEnd)) Then
            If Not SelectIntervalForTestEnd(entry, CDate(testEnd), dateInterval) Then
                ' Older ledgers without interval entries retain their top-level fallback.
                If dateInterval Is Nothing Then Set dateInterval = LedgerTopLevelInterval(entry)
            End If
            If DateDiff("d", CDate(testEnd), latestTestEnd) = 0 Then Set interval = dateInterval
            If Not EvaluateValidityAtSingleTestDate( _
                CBool(dateInterval("CalibrationDateAvailable")), _
                dateInterval("CalibrationDate"), CDate(dateInterval("SystemExpiryDate")), _
                CDate(testEnd), failStatus, failDetail) Then

                allDatesValid = False
                Set interval = dateInterval
                If testEndDates.Count > 1 Then _
                    failDetail = failDetail & FailingTestEndSuffix(CDate(testEnd))
                Exit For
            End If
        End If
    Next testEnd
    If interval Is Nothing Then Set interval = LedgerTopLevelInterval(entry)

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("DeviceNumber") = CStr(entry("DeviceNumber"))
    If entry.Exists("QueryNumber") Then result("QueryNumber") = CStr(entry("QueryNumber"))
    If interval.Exists("DeviceName") And Len(CStr(interval("DeviceName"))) > 0 Then
        result("DeviceName") = CStr(interval("DeviceName"))
    Else
        result("DeviceName") = CStr(entry("DeviceName"))
    End If
    result("CellAddress") = CStr(entry("CellAddress"))
    If interval.Exists("BeforeWrittenDate") And Not IsEmpty(interval("BeforeWrittenDate")) Then
        result("OldDate") = interval("BeforeWrittenDate")
    Else
        result("OldDate") = entry("OriginalDate")
    End If
    ' 新日期取选中区间那一次写回的有效期：它才是本报告试验结束日所依据的那一段
    result("NewDate") = interval("WrittenDate")
    result("ErrorMessage") = vbNullString
    result("StatusDetail") = vbNullString
    result("TimedOut") = False
    If interval.Exists("QueryTime") And Not IsEmpty(interval("QueryTime")) Then
        result("QueryTime") = interval("QueryTime")
    Else
        result("QueryTime") = entry("QueryTime")
    End If
    If interval.Exists("AdapterSource") And Len(CStr(interval("AdapterSource"))) > 0 Then
        result("AdapterSource") = CStr(interval("AdapterSource"))
    Else
        result("AdapterSource") = CStr(entry("AdapterSource"))
    End If
    If interval.Exists("ManagementNumber") Then
        result("ManagementNumber") = interval("ManagementNumber")
    ElseIf entry.Exists("ManagementNumber") Then
        result("ManagementNumber") = entry("ManagementNumber")
    End If
    If interval.Exists("MatchedFactoryNumber") Then
        result("MatchedFactoryNumber") = interval("MatchedFactoryNumber")
    ElseIf entry.Exists("MatchedFactoryNumber") Then
        result("MatchedFactoryNumber") = entry("MatchedFactoryNumber")
    End If
    SetResultTestEndDates result, testEndDates
    result("SystemExpiryDate") = interval("SystemExpiryDate")
    result("CalibrationDate") = interval("CalibrationDate")
    result("CalibrationDateAvailable") = interval("CalibrationDateAvailable")
    result("SharedUpdateNote") = BuildSharedUpdateNote(entry, interval)

    If allDatesValid Then
        result("WriteStatus") = WS_SHARED_VALID
        result("Blocking") = False
    Else
        result("WriteStatus") = failStatus
        result("StatusDetail") = failDetail
        result("Blocking") = True
    End If
    Set BuildSharedCellVerdict = result
End Function

' 按台账顶层字段拼出当前这一段校准区间：区间表为空时的兜底依据
Private Function LedgerTopLevelInterval(ByVal entry As Object) As Object
    Set LedgerTopLevelInterval = BuildCalibrationInterval(entry("CalibrationDate"), _
        CBool(entry("CalibrationDateAvailable")), _
        CDate(entry("SystemExpiryDate")), CDate(entry("WrittenDate")), _
        CStr(entry("ReportNumber")), entry("OriginalDate"), _
        entry("QueryTime"), LedgerOptionalText(entry, "AdapterSource"), _
        LedgerOptionalText(entry, "DeviceName"), _
        LedgerOptionalText(entry, "ManagementNumber"), _
        LedgerOptionalText(entry, "MatchedFactoryNumber"))
End Function

' ============ 共享单元格的历次校准区间 ============

' 一段校准区间：计量系统某一次查询给出的“最近校准日 → 有效期”，外加那次写回的
' 有效期、发起写回的报告编号，以及写回前日期、查询时间与来源元数据快照。
' 同一单元格被先后多份报告自动更新时，每次写回都对应这样一段独立依据；
' 复判必须按报告自身的试验结束日挑段，不能一律用最新那一段。
Private Function BuildCalibrationInterval( _
    ByVal calibrationDate As Variant, _
    ByVal calibrationAvailable As Boolean, _
    ByVal systemExpiryDate As Date, _
    ByVal writtenDate As Date, _
    ByVal reportNumber As String, _
    Optional ByVal beforeWrittenDate As Variant, _
    Optional ByVal queryTime As Variant, _
    Optional ByVal adapterSource As String = vbNullString, _
    Optional ByVal deviceName As String = vbNullString, _
    Optional ByVal managementNumber As String = vbNullString, _
    Optional ByVal matchedFactoryNumber As String = vbNullString) As Object

    Dim interval As Object

    Set interval = CreateObject("Scripting.Dictionary")
    interval.CompareMode = vbTextCompare
    If calibrationAvailable Then
        interval("CalibrationDate") = CDate(calibrationDate)
    Else
        interval("CalibrationDate") = Empty
    End If
    interval("CalibrationDateAvailable") = calibrationAvailable
    interval("SystemExpiryDate") = systemExpiryDate
    interval("WrittenDate") = writtenDate
    interval("ReportNumber") = reportNumber

    If Not IsMissing(beforeWrittenDate) Then
        If Not IsEmpty(beforeWrittenDate) Then
            If IsDate(beforeWrittenDate) Then
                interval("BeforeWrittenDate") = CDate(beforeWrittenDate)
            End If
        End If
    End If

    If Not IsMissing(queryTime) Then
        If Not IsEmpty(queryTime) Then
            If IsDate(queryTime) Then
                interval("QueryTime") = CDate(queryTime)
            End If
        End If
    End If

    If adapterSource <> vbNullString Then interval("AdapterSource") = adapterSource
    If deviceName <> vbNullString Then interval("DeviceName") = deviceName
    If managementNumber <> vbNullString Then interval("ManagementNumber") = managementNumber
    If matchedFactoryNumber <> vbNullString Then interval("MatchedFactoryNumber") = matchedFactoryNumber

    Set BuildCalibrationInterval = interval
End Function

' 取台账记录的校准区间表；没有就先建一张空表挂上去
Private Function WrittenCellIntervals(ByVal entry As Object) As Collection

    Dim intervals As Collection

    If entry.Exists("Intervals") Then
        Set WrittenCellIntervals = entry("Intervals")
        Exit Function
    End If

    Set intervals = New Collection
    Set entry("Intervals") = intervals
    Set WrittenCellIntervals = intervals
End Function

' 追加一段校准区间。多份报告拿到同一次校准结果时只留一条，区间表因此按设备实际
' 重新校准的次数增长；仍超出上限时丢最早的一段，保住其余依据。
Private Sub RegisterWrittenCellInterval( _
    ByVal entry As Object, _
    ByVal calibrationDate As Variant, _
    ByVal calibrationAvailable As Boolean, _
    ByVal systemExpiryDate As Date, _
    ByVal writtenDate As Date, _
    ByVal reportNumber As String, _
    Optional ByVal beforeWrittenDate As Variant, _
    Optional ByVal queryTime As Variant, _
    Optional ByVal adapterSource As String = vbNullString, _
    Optional ByVal deviceName As String = vbNullString, _
    Optional ByVal managementNumber As String = vbNullString, _
    Optional ByVal matchedFactoryNumber As String = vbNullString)

    Dim intervals As Collection
    Dim i As Long

    Set intervals = WrittenCellIntervals(entry)

    For i = 1 To intervals.Count
        If IsSameCalibrationInterval(intervals(i), calibrationDate, _
            calibrationAvailable, systemExpiryDate) Then Exit Sub
    Next i

    intervals.Add BuildCalibrationInterval(calibrationDate, calibrationAvailable, _
        systemExpiryDate, writtenDate, reportNumber, beforeWrittenDate, _
        queryTime, adapterSource, deviceName, managementNumber, matchedFactoryNumber)

    Do While intervals.Count > WRITEBACK_LEDGER_MAX_INTERVALS
        intervals.Remove 1
    Loop
End Sub

' 同一段校准区间：校准日期（含“有没有拿到”）与有效期都相同
Private Function IsSameCalibrationInterval( _
    ByVal interval As Object, _
    ByVal calibrationDate As Variant, _
    ByVal calibrationAvailable As Boolean, _
    ByVal systemExpiryDate As Date) As Boolean

    If CBool(interval("CalibrationDateAvailable")) <> calibrationAvailable Then Exit Function
    If DateDiff("d", CDate(interval("SystemExpiryDate")), systemExpiryDate) <> 0 Then _
        Exit Function
    If Not calibrationAvailable Then
        IsSameCalibrationInterval = True
        Exit Function
    End If

    IsSameCalibrationInterval = (DateDiff("d", _
        CDate(interval("CalibrationDate")), CDate(calibrationDate)) = 0)
End Function

' 按报告自身的试验结束日在历次校准区间里挑依据，返回是否挑到了覆盖它的一段：
'   - 有区间覆盖（校准日 <= 试验结束日 <= 有效期）的，设备检测当日确实有效，返回 True；
'   - 都不覆盖时返回 False，并给出最有说明力的一段作为阻断依据，优先级从高到低：
'     校准日不晚于试验结束日但有效期仍早于它（取其中有效期最晚的一条，最接近“还有效”）、
'     最近校准发生在试验结束日之后（取校准日最早的一条，最接近试验结束日）、
'     没拿到校准日期。
Private Function SelectIntervalForTestEnd( _
    ByVal entry As Object, _
    ByVal reportTestEnd As Date, _
    ByRef selectedInterval As Object) As Boolean

    Dim intervals As Collection
    Dim interval As Object
    Dim bestRank As Long
    Dim currentRank As Long
    Dim isBetter As Boolean
    Dim i As Long

    Set selectedInterval = Nothing
    Set intervals = WrittenCellIntervals(entry)

    For i = 1 To intervals.Count
        Set interval = intervals(i)
        If IsIntervalCoveringTestEnd(interval, reportTestEnd) Then
            Set selectedInterval = interval
            SelectIntervalForTestEnd = True
            Exit Function
        End If
    Next i

    bestRank = 0
    For i = 1 To intervals.Count
        Set interval = intervals(i)
        currentRank = FailingIntervalRank(interval, reportTestEnd)
        If selectedInterval Is Nothing Then
            isBetter = True
        ElseIf currentRank > bestRank Then
            isBetter = True
        ElseIf currentRank = bestRank Then
            isBetter = IsFailingIntervalPreferred(interval, selectedInterval, currentRank)
        Else
            isBetter = False
        End If
        If isBetter Then
            Set selectedInterval = interval
            bestRank = currentRank
        End If
    Next i
End Function

' 该区间是否覆盖试验结束日：校准日 <= 试验结束日 <= 有效期，口径与写回门槛一致
Private Function IsIntervalCoveringTestEnd( _
    ByVal interval As Object, _
    ByVal reportTestEnd As Date) As Boolean

    If Not CBool(interval("CalibrationDateAvailable")) Then Exit Function
    If CDate(interval("CalibrationDate")) > reportTestEnd Then Exit Function
    If CDate(interval("SystemExpiryDate")) < reportTestEnd Then Exit Function

    IsIntervalCoveringTestEnd = True
End Function

' 不覆盖时的说明力排序，数值越大越贴切（见 SelectIntervalForTestEnd 的优先级说明）
Private Function FailingIntervalRank( _
    ByVal interval As Object, _
    ByVal reportTestEnd As Date) As Long

    If Not CBool(interval("CalibrationDateAvailable")) Then
        FailingIntervalRank = 1
    ElseIf CDate(interval("CalibrationDate")) > reportTestEnd Then
        FailingIntervalRank = 2
    Else
        FailingIntervalRank = 3
    End If
End Function

' 同一档内的取舍：有效期最晚、或校准日最早的那一条离“检测当日有效”最近
Private Function IsFailingIntervalPreferred( _
    ByVal candidate As Object, _
    ByVal current As Object, _
    ByVal rank As Long) As Boolean

    Select Case rank
        Case 3
            IsFailingIntervalPreferred = (CDate(candidate("SystemExpiryDate")) > _
                CDate(current("SystemExpiryDate")))
        Case 2
            IsFailingIntervalPreferred = (CDate(candidate("CalibrationDate")) < _
                CDate(current("CalibrationDate")))
    End Select
End Function

' 更新说明：写明本报告依据的是哪一次自动更新（该次写回前日期 → 那次写回的有效期）。
' 之后该单元格又被改写过时补一句现值，免得记录与操作员看到的单元格对不上。
Private Function BuildSharedUpdateNote( _
    ByVal entry As Object, _
    ByVal interval As Object) As String

    Dim noteText As String
    Dim intervalOldDate As Variant

    If interval.Exists("BeforeWrittenDate") And Not IsEmpty(interval("BeforeWrittenDate")) Then
        intervalOldDate = interval("BeforeWrittenDate")
    Else
        intervalOldDate = entry("OriginalDate")
    End If

    noteText = DecodeU("5DF2,7531,62A5,544A,0020") & CStr(interval("ReportNumber")) & _
        DecodeU("0020,66F4,65B0,FF08") & FormatResultDate(intervalOldDate) & " " & _
        DecodeU("2192") & " " & FormatResultDate(interval("WrittenDate")) & DecodeU("FF09")

    If DateDiff("d", CDate(interval("WrittenDate")), CDate(entry("WrittenDate"))) <> 0 Then
        ' “；单元格现值 <日期> 由报告 <编号> 写回”
        noteText = noteText & DecodeU("FF1B,5355,5143,683C,73B0,503C,0020") & _
            FormatResultDate(entry("WrittenDate")) & _
            DecodeU("0020,7531,62A5,544A,0020") & CStr(entry("ReportNumber")) & _
            DecodeU("0020,5199,56DE")
    End If

    BuildSharedUpdateNote = noteText
End Function

' ============ 写回台账：工作簿级持久化 ============

' 一轮校对里每个工作簿只载入一次台账
Private Sub EnsureWorkbookLedgerLoaded(ByVal wb As Workbook)

    Dim workbookKey As String

    If wb Is Nothing Then Exit Sub
    EnsureRoundState

    workbookKey = wb.Name & "|" & wb.Path
    If mLedgerLoadedWorkbooks.Exists(workbookKey) Then Exit Sub
    mLedgerLoadedWorkbooks.Add workbookKey, True

    LoadWorkbookWritebackLedger wb
End Sub

' 从工作簿的隐藏定义名称还原写回记录：
'   - 本轮已登记的单元格以本轮数据为准，台账不覆盖；
'   - 单元格现值与登记的写回日期不一致（用户改过、或已被其他流程改写）的记录失效，
'     连同分片缺失和工作表已不存在的记录一并清除，不做部分解析。
Private Sub LoadWorkbookWritebackLedger(ByVal wb As Workbook)

    Dim payloads As Object
    Dim staleKeys As Collection
    Dim baseKey As Variant
    Dim entry As Object
    Dim roundKey As String

    Set staleKeys = New Collection
    Set payloads = CollectWritebackLedgerPayloads(wb, staleKeys)

    For Each baseKey In payloads.Keys
        Set entry = Nothing
        If TryBuildLedgerEntry(wb, CStr(baseKey), CStr(payloads(baseKey)), entry) Then
            roundKey = RoundCellKeyFromParts( _
                CStr(entry("WorkbookName")), CStr(entry("SheetName")), _
                CStr(entry("CellRange")))
            If Not mRoundWrittenCells.Exists(roundKey) Then
                mRoundWrittenCells.Add roundKey, entry
            End If
        Else
            staleKeys.Add CStr(baseKey)
        End If
    Next baseKey

    For Each baseKey In staleKeys
        DeleteLedgerEntryNames wb, CStr(baseKey)
    Next baseKey
End Sub

' 枚举属于写回台账的隐藏定义名称，按单元格键把分片拼回完整载荷。
' 分片不连续的键不解析，直接列入待清理。
Private Function CollectWritebackLedgerPayloads( _
    ByVal wb As Workbook, _
    ByRef staleKeys As Collection) As Object

    Dim payloads As Object
    Dim chunkMap As Object
    Dim chunkSet As Object
    Dim definedName As Name
    Dim nameText As String
    Dim baseKey As String
    Dim chunkIndex As Long
    Dim tagPos As Long
    Dim prefixLen As Long
    Dim keyItem As Variant
    Dim payload As String
    Dim i As Long
    Dim chunksComplete As Boolean

    Set payloads = CreateObject("Scripting.Dictionary")
    payloads.CompareMode = vbTextCompare
    Set CollectWritebackLedgerPayloads = payloads

    Set chunkMap = CreateObject("Scripting.Dictionary")
    chunkMap.CompareMode = vbTextCompare
    prefixLen = Len(WRITEBACK_LEDGER_PREFIX)

    On Error GoTo LedgerUnavailable

    For Each definedName In wb.Names
        nameText = SafeDefinedNameText(definedName)
        If StrComp(Left$(nameText, prefixLen), WRITEBACK_LEDGER_PREFIX, _
            vbTextCompare) = 0 Then

            tagPos = InStrRev(nameText, WRITEBACK_LEDGER_CHUNK_TAG)
            If tagPos > prefixLen Then
                baseKey = Mid$(nameText, prefixLen + 1, tagPos - prefixLen - 1)
                If TryParseHexValue( _
                    Mid$(nameText, tagPos + Len(WRITEBACK_LEDGER_CHUNK_TAG)), _
                    chunkIndex) Then

                    If Not chunkMap.Exists(baseKey) Then
                        Set chunkSet = CreateObject("Scripting.Dictionary")
                        chunkSet.CompareMode = vbTextCompare
                        chunkMap.Add baseKey, chunkSet
                    End If
                    Set chunkSet = chunkMap(baseKey)
                    chunkSet(CStr(chunkIndex)) = SafeDefinedNameTextValue(definedName)
                End If
            End If
        End If
    Next definedName

    For Each keyItem In chunkMap.Keys
        Set chunkSet = chunkMap(keyItem)
        payload = vbNullString
        chunksComplete = True
        For i = 0 To chunkSet.Count - 1
            If Not chunkSet.Exists(CStr(i)) Then
                chunksComplete = False
                Exit For
            End If
            payload = payload & CStr(chunkSet(CStr(i)))
        Next i

        If chunksComplete Then
            payloads.Add CStr(keyItem), payload
        Else
            staleKeys.Add CStr(keyItem)
        End If
    Next keyItem
    Exit Function

LedgerUnavailable:
    ' 定义名称不可枚举时按"没有台账"处理：宁可少一条复判记录，也不让校对入口报错
    Err.Clear
End Function

' 由锚点与载荷还原一条写回记录。锚点给出当前单元格，载荷给出原日期与查询依据。
' 锚点丢失、失效，或单元格现值不等于登记的写回日期时返回 False，由调用方清除该条记录。
Private Function TryBuildLedgerEntry( _
    ByVal wb As Workbook, _
    ByVal baseKey As String, _
    ByVal payload As String, _
    ByRef entry As Object) As Boolean

    Dim fields As Variant
    Dim versionText As String
    Dim ws As Worksheet
    Dim valueCell As Range
    Dim headerCell As Range
    Dim originalSerial As Double
    Dim writtenSerial As Double
    Dim systemSerial As Double
    Dim testEndSerial As Double
    Dim cellSerial As Double

    ' 位置只认锚点：插行、删列和工作表改名由 Excel 调整该引用，
    ' 键里的行列只是登记当时的位置，不再参与解析。
    Set valueCell = ResolveLedgerAnchorCell(wb, baseKey, WRITEBACK_LEDGER_ANCHOR_TAG)
    If valueCell Is Nothing Then Exit Function
    Set ws = valueCell.Worksheet

    ' 表头锚点丢了就无法核对设备身份，这条记录不再可用
    Set headerCell = ResolveLedgerAnchorCell(wb, baseKey, WRITEBACK_LEDGER_HEADER_TAG)
    If headerCell Is Nothing Then Exit Function
    If Not headerCell.Worksheet Is ws Then Exit Function

    fields = Split(payload, WRITEBACK_LEDGER_SEPARATOR)
    If UBound(fields) - LBound(fields) + 1 < WRITEBACK_LEDGER_FIELD_COUNT Then Exit Function
    versionText = LedgerField(fields, 0)
    If StrComp(versionText, WRITEBACK_LEDGER_VERSION, vbBinaryCompare) <> 0 And _
       StrComp(versionText, WRITEBACK_LEDGER_VERSION_COMPAT_V3, vbBinaryCompare) <> 0 Then
        Exit Function
    End If

    originalSerial = LedgerSerialValue(LedgerField(fields, 1))
    writtenSerial = LedgerSerialValue(LedgerField(fields, 2))
    systemSerial = LedgerSerialValue(LedgerField(fields, 3))
    testEndSerial = LedgerSerialValue(LedgerField(fields, 7))
    If originalSerial <= 0 Or writtenSerial <= 0 Or systemSerial <= 0 Or _
       testEndSerial <= 0 Then Exit Function

    ' 台账只在单元格仍保持登记的写回日期时有效：人工改过就不再代表本次自动更新
    If Not TryReadCellDateSerial(valueCell, cellSerial) Then Exit Function
    If Int(cellSerial) <> Int(writtenSerial) Then Exit Function

    Set entry = CreateObject("Scripting.Dictionary")
    entry.CompareMode = vbTextCompare
    entry("OriginalDate") = CDate(originalSerial)
    entry("WrittenDate") = CDate(writtenSerial)
    entry("SystemExpiryDate") = CDate(systemSerial)
    If LedgerField(fields, 5) = "1" Then
        entry("CalibrationDateAvailable") = True
        entry("CalibrationDate") = CDate(LedgerSerialValue(LedgerField(fields, 4)))
    Else
        entry("CalibrationDateAvailable") = False
        entry("CalibrationDate") = Empty
    End If
    entry("ReportNumber") = UnescapeLedgerText(LedgerField(fields, 6))
    entry("ReportTestEnd") = CDate(testEndSerial)
    entry("DeviceNumber") = UnescapeLedgerText(LedgerField(fields, 8))
    If LedgerField(fields, 9) <> vbNullString Then _
        entry("QueryNumber") = UnescapeLedgerText(LedgerField(fields, 9))
    entry("DeviceName") = UnescapeLedgerText(LedgerField(fields, 10))
    If LedgerField(fields, 11) <> vbNullString Then _
        entry("ManagementNumber") = UnescapeLedgerText(LedgerField(fields, 11))
    If LedgerField(fields, 12) <> vbNullString Then _
        entry("MatchedFactoryNumber") = UnescapeLedgerText(LedgerField(fields, 12))
    If LedgerField(fields, 13) <> vbNullString Then
        entry("QueryTime") = CDate(LedgerSerialValue(LedgerField(fields, 13)))
    Else
        entry("QueryTime") = Empty
    End If
    entry("AdapterSource") = UnescapeLedgerText(LedgerField(fields, 14))
    If LedgerField(fields, WRITEBACK_LEDGER_ORIGINAL_OWNER_FIELD) <> vbNullString Then
        entry("OriginalDateDeviceKey") = UnescapeLedgerText( _
            LedgerField(fields, WRITEBACK_LEDGER_ORIGINAL_OWNER_FIELD))
    End If

    ' 历次校准区间；没有该字段的早期记录按顶层字段补出当前这一段，结论与旧版一致
    Set entry("Intervals") = DecodeWritebackIntervals( _
        LedgerField(fields, WRITEBACK_LEDGER_INTERVAL_FIELD))
    If entry("Intervals").Count = 0 Then
        RegisterWrittenCellInterval entry, entry("CalibrationDate"), _
            CBool(entry("CalibrationDateAvailable")), _
            CDate(entry("SystemExpiryDate")), CDate(entry("WrittenDate")), _
            CStr(entry("ReportNumber")), entry("OriginalDate"), _
            entry("QueryTime"), LedgerOptionalText(entry, "AdapterSource"), _
            LedgerOptionalText(entry, "DeviceName"), _
            LedgerOptionalText(entry, "ManagementNumber"), _
            LedgerOptionalText(entry, "MatchedFactoryNumber")
    End If

    entry("CellRange") = valueCell.Address(False, False)
    entry("CellAddress") = ws.Name & "!" & valueCell.Address(False, False)
    Set entry("CellRef") = valueCell
    Set entry("HeaderRef") = headerCell
    entry("Row") = valueCell.Row
    entry("SheetName") = ws.Name
    entry("WorkbookName") = wb.Name
    ' 记住本条记录占用的键位：同一单元格再次写回时覆盖原记录，不另开一条
    entry("LedgerKey") = baseKey

    TryBuildLedgerEntry = True
End Function

' 把一条写回记录写进工作簿的隐藏定义名称。
' 载荷超出分片上限时保留原记录不覆盖：宁可沿用更早的原日期，也不要丢掉复判依据。
Private Sub PersistWrittenCellEntry( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal entry As Object)

    Dim baseKey As String
    Dim payload As String
    Dim headerCell As Range
    Dim chunkCount As Long
    Dim i As Long

    ' 表头锚点是复判核对设备身份的前提，取不到就不留这条记录
    Set headerCell = LedgerEntryCellOnSheet(entry, ws, "HeaderRef")
    If headerCell Is Nothing Then Exit Sub

    ' 本单元格此前已有台账记录时沿用同一键位，避免同一单元格留下两条记录
    baseKey = LedgerOptionalText(entry, "LedgerKey")
    If baseKey = vbNullString Then baseKey = AllocateWritebackLedgerKey(ws, valueCell)
    If baseKey = vbNullString Then Exit Sub

    payload = EncodeWritebackEntry(entry)
    If payload = vbNullString Then Exit Sub

    chunkCount = -Int(-Len(payload) / WRITEBACK_LEDGER_CHUNK_LEN)
    If chunkCount < 1 Then chunkCount = 1
    If chunkCount > WRITEBACK_LEDGER_MAX_CHUNKS Then Exit Sub

    DeleteLedgerEntryNames ws.Parent, baseKey
    For i = 0 To chunkCount - 1
        SetLedgerChunk ws.Parent, baseKey, i, Mid$(payload, _
            i * WRITEBACK_LEDGER_CHUNK_LEN + 1, WRITEBACK_LEDGER_CHUNK_LEN)
    Next i
    ' 锚点最后写：分片齐全后才登记位置，半截记录不会被下一轮当成有效台账
    SetLedgerAnchor ws.Parent, baseKey, WRITEBACK_LEDGER_HEADER_TAG, headerCell
    SetLedgerAnchor ws.Parent, baseKey, WRITEBACK_LEDGER_ANCHOR_TAG, valueCell
    entry("LedgerKey") = baseKey
End Sub

' 台账键：工作表名按 UTF-16 码元转十六进制，行列各自转十六进制，末段是键位序号，
' 各段用下划线相连，保证定义名称只含合法字符。
' 键只用于区分记录，位置以锚点为准；登记当时的行列已被占用时顺延到下一个空键位，
' 随插行移走的旧记录因此不会被新记录覆盖。
Private Function AllocateWritebackLedgerKey( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range) As String

    Dim seedKey As String
    Dim candidateKey As String
    Dim i As Long

    If ws Is Nothing Then Exit Function
    If valueCell Is Nothing Then Exit Function

    seedKey = HexEncodeText(ws.Name)
    If seedKey = vbNullString Then Exit Function

    seedKey = seedKey & "_" & Hex$(valueCell.Row) & "_" & Hex$(valueCell.Column)

    For i = 0 To WRITEBACK_LEDGER_MAX_SLOTS - 1
        candidateKey = seedKey & "_" & Right$("0" & Hex$(i), 2)
        If Not LedgerAnchorExists(ws.Parent, candidateKey, _
            WRITEBACK_LEDGER_ANCHOR_TAG) Then
            AllocateWritebackLedgerKey = candidateKey
            Exit Function
        End If
    Next i
End Function

' 位置锚点：引用型隐藏定义名称，插行、删列和工作表改名由 Excel 自行调整。
' anchorTag 区分有效期单元格锚点与有效期表头锚点。
Private Function LedgerAnchorName( _
    ByVal baseKey As String, _
    ByVal anchorTag As String) As String

    LedgerAnchorName = WRITEBACK_LEDGER_PREFIX & baseKey & anchorTag
End Function

Private Function LedgerAnchorExists( _
    ByVal wb As Workbook, _
    ByVal baseKey As String, _
    ByVal anchorTag As String) As Boolean

    Dim anchorName As Name

    On Error GoTo AnchorMissing
    Set anchorName = wb.Names(LedgerAnchorName(baseKey, anchorTag))
    LedgerAnchorExists = Not anchorName Is Nothing
    Exit Function

AnchorMissing:
    Err.Clear
End Function

' 解析锚点指向的单元格；名称不存在、已变成 #REF!，或不是本工作簿的单个单元格时返回 Nothing
Private Function ResolveLedgerAnchorCell( _
    ByVal wb As Workbook, _
    ByVal baseKey As String, _
    ByVal anchorTag As String) As Range

    Dim anchorCell As Range

    On Error GoTo AnchorUnavailable
    Set anchorCell = wb.Names(LedgerAnchorName(baseKey, anchorTag)).RefersToRange
    If anchorCell Is Nothing Then Exit Function
    If anchorCell.Areas.Count <> 1 Then Exit Function
    If anchorCell.Cells.Count <> 1 Then Exit Function
    If Not anchorCell.Worksheet.Parent Is wb Then Exit Function

    Set ResolveLedgerAnchorCell = anchorCell
    Exit Function

AnchorUnavailable:
    Err.Clear
End Function

Private Sub SetLedgerAnchor( _
    ByVal wb As Workbook, _
    ByVal baseKey As String, _
    ByVal anchorTag As String, _
    ByVal anchoredCell As Range)

    Dim anchorNameText As String

    anchorNameText = LedgerAnchorName(baseKey, anchorTag)

    ' 只读工作簿或名称受限时写不进去：此时有效期本来也没写回，没有要保留的结论
    On Error Resume Next
    wb.Names(anchorNameText).Delete
    Err.Clear
    wb.Names.Add Name:=anchorNameText, RefersTo:=anchoredCell, Visible:=False
    Err.Clear
    On Error GoTo 0
End Sub

Private Function LedgerChunkName( _
    ByVal baseKey As String, _
    ByVal chunkIndex As Long) As String

    LedgerChunkName = WRITEBACK_LEDGER_PREFIX & baseKey & _
        WRITEBACK_LEDGER_CHUNK_TAG & Right$("00" & Hex$(chunkIndex), 2)
End Function

Private Sub SetLedgerChunk( _
    ByVal wb As Workbook, _
    ByVal baseKey As String, _
    ByVal chunkIndex As Long, _
    ByVal chunkText As String)

    Dim markerName As String

    markerName = LedgerChunkName(baseKey, chunkIndex)

    ' 只读工作簿或名称受限时写不进去：此时有效期本来也没写回，没有要保留的结论
    On Error Resume Next
    wb.Names(markerName).Delete
    Err.Clear
    wb.Names.Add Name:=markerName, _
        RefersTo:="=""" & Replace(chunkText, """", """""") & """", _
        Visible:=False
    Err.Clear
    On Error GoTo 0
End Sub

' 清除一条台账记录的全部定义名称：载荷分片与位置锚点一并删除，不留半截记录
Private Sub DeleteLedgerEntryNames(ByVal wb As Workbook, ByVal baseKey As String)

    Dim i As Long

    On Error Resume Next
    For i = 0 To WRITEBACK_LEDGER_MAX_CHUNKS - 1
        wb.Names(LedgerChunkName(baseKey, i)).Delete
        Err.Clear
    Next i
    wb.Names(LedgerAnchorName(baseKey, WRITEBACK_LEDGER_ANCHOR_TAG)).Delete
    Err.Clear
    wb.Names(LedgerAnchorName(baseKey, WRITEBACK_LEDGER_HEADER_TAG)).Delete
    Err.Clear
    On Error GoTo 0
End Sub

' 台账载荷：版本 + 判定依据 + 更新记录展示字段，字段间用竖线分隔。
' 日期一律存序列号，文本字段先转义，分隔符、方括号、引号和换行都不会原样出现。
' 末尾第 16 个字段是历次校准区间表（见 EncodeWritebackIntervals），第 17 个可选字段是原有效期归属设备键。
Private Function EncodeWritebackEntry(ByVal entry As Object) As String

    Dim fields(0 To 16) As String

    If entry Is Nothing Then Exit Function

    fields(0) = WRITEBACK_LEDGER_VERSION
    fields(1) = LedgerSerialText(entry("OriginalDate"))
    fields(2) = LedgerSerialText(entry("WrittenDate"))
    fields(3) = LedgerSerialText(entry("SystemExpiryDate"))
    fields(4) = LedgerSerialText(entry("CalibrationDate"))
    If CBool(entry("CalibrationDateAvailable")) Then
        fields(5) = "1"
    Else
        fields(5) = "0"
    End If
    fields(6) = EscapeLedgerText(CStr(entry("ReportNumber")))
    fields(7) = LedgerSerialText(entry("ReportTestEnd"))
    fields(8) = EscapeLedgerText(CStr(entry("DeviceNumber")))
    fields(9) = EscapeLedgerText(LedgerOptionalText(entry, "QueryNumber"))
    fields(10) = EscapeLedgerText(CStr(entry("DeviceName")))
    fields(11) = EscapeLedgerText(LedgerOptionalText(entry, "ManagementNumber"))
    fields(12) = EscapeLedgerText(LedgerOptionalText(entry, "MatchedFactoryNumber"))
    fields(13) = LedgerSerialText(entry("QueryTime"))
    fields(14) = EscapeLedgerText(CStr(entry("AdapterSource")))
    fields(WRITEBACK_LEDGER_INTERVAL_FIELD) = EncodeWritebackIntervals(entry)
    fields(WRITEBACK_LEDGER_ORIGINAL_OWNER_FIELD) = EscapeLedgerText( _
        LedgerOptionalText(entry, "OriginalDateDeviceKey"))

    EncodeWritebackEntry = Join(fields, WRITEBACK_LEDGER_SEPARATOR)
End Function


' 历次校准区间表：各段之间用分号，段内字段依次是
' 校准日期序列号、校准日期是否拿到、有效期序列号、该次写回的有效期序列号、报告编号、
' 写回前日期序列号、查询时间序列号、数据来源、设备名称、管理编号、匹配出厂编号。
' 日期与时间一律存序列号；文本字段由 EscapeLedgerText 转义。
Private Function EncodeWritebackIntervals(ByVal entry As Object) As String

    Dim intervals As Collection
    Dim interval As Object
    Dim parts() As String
    Dim fields(0 To 10) As String
    Dim i As Long

    Set intervals = WrittenCellIntervals(entry)
    If intervals.Count = 0 Then Exit Function

    ReDim parts(0 To intervals.Count - 1)
    For i = 1 To intervals.Count
        Set interval = intervals(i)
        fields(0) = LedgerSerialText(interval("CalibrationDate"))
        If CBool(interval("CalibrationDateAvailable")) Then
            fields(1) = "1"
        Else
            fields(1) = "0"
        End If
        fields(2) = LedgerSerialText(interval("SystemExpiryDate"))
        fields(3) = LedgerSerialText(interval("WrittenDate"))
        fields(4) = EscapeLedgerText(CStr(interval("ReportNumber")))
        fields(5) = LedgerSerialText(IntervalOptionalDate(interval, "BeforeWrittenDate"))
        fields(6) = LedgerSerialText(IntervalOptionalDate(interval, "QueryTime"))
        fields(7) = EscapeLedgerText(LedgerOptionalText(interval, "AdapterSource"))
        fields(8) = EscapeLedgerText(LedgerOptionalText(interval, "DeviceName"))
        fields(9) = EscapeLedgerText(LedgerOptionalText(interval, "ManagementNumber"))
        fields(10) = EscapeLedgerText(LedgerOptionalText(interval, "MatchedFactoryNumber"))
        parts(i - 1) = Join(fields, WRITEBACK_LEDGER_INTERVAL_FIELD_SEPARATOR)
    Next i

    EncodeWritebackIntervals = Join(parts, WRITEBACK_LEDGER_INTERVAL_SEPARATOR)
End Function

' 还原校准区间表。字段缺失或日期读不出来的单段跳过，不影响其余各段：
' 少一段依据只会让复判回落到别的区间，整表作废才会把阻断整个丢掉。
Private Function DecodeWritebackIntervals(ByVal intervalsText As String) As Collection

    Dim intervals As Collection
    Dim parts As Variant
    Dim fields As Variant
    Dim expirySerial As Double
    Dim writtenSerial As Double
    Dim calibrationSerial As Double
    Dim calibrationAvailable As Boolean
    Dim beforeWrittenSerial As Double
    Dim queryTimeSerial As Double
    Dim beforeWrittenDateVal As Variant
    Dim queryTimeVal As Variant
    Dim adapterSourceVal As String
    Dim deviceNameVal As String
    Dim managementNumberVal As String
    Dim matchedFactoryNumberVal As String
    Dim i As Long

    Set intervals = New Collection
    Set DecodeWritebackIntervals = intervals
    If intervalsText = vbNullString Then Exit Function

    parts = Split(intervalsText, WRITEBACK_LEDGER_INTERVAL_SEPARATOR)
    For i = LBound(parts) To UBound(parts)
        fields = Split(CStr(parts(i)), WRITEBACK_LEDGER_INTERVAL_FIELD_SEPARATOR)
        If UBound(fields) - LBound(fields) + 1 >= _
            WRITEBACK_LEDGER_INTERVAL_FIELD_COUNT Then

            expirySerial = LedgerSerialValue(LedgerField(fields, 2))
            writtenSerial = LedgerSerialValue(LedgerField(fields, 3))
            calibrationAvailable = (LedgerField(fields, 1) = "1")
            calibrationSerial = LedgerSerialValue(LedgerField(fields, 0))
            If expirySerial > 0 And writtenSerial > 0 And _
               (calibrationSerial > 0 Or Not calibrationAvailable) Then

                beforeWrittenDateVal = Empty
                queryTimeVal = Empty
                adapterSourceVal = vbNullString
                deviceNameVal = vbNullString
                managementNumberVal = vbNullString
                matchedFactoryNumberVal = vbNullString

                If UBound(fields) - LBound(fields) + 1 >= 6 Then
                    beforeWrittenSerial = LedgerSerialValue(LedgerField(fields, 5))
                    If beforeWrittenSerial > 0 Then beforeWrittenDateVal = CDate(beforeWrittenSerial)
                End If
                If UBound(fields) - LBound(fields) + 1 >= 7 Then
                    queryTimeSerial = LedgerSerialValue(LedgerField(fields, 6))
                    If queryTimeSerial > 0 Then queryTimeVal = CDate(queryTimeSerial)
                End If
                If UBound(fields) - LBound(fields) + 1 >= 8 Then
                    adapterSourceVal = UnescapeLedgerText(LedgerField(fields, 7))
                End If
                If UBound(fields) - LBound(fields) + 1 >= 9 Then
                    deviceNameVal = UnescapeLedgerText(LedgerField(fields, 8))
                End If
                If UBound(fields) - LBound(fields) + 1 >= 10 Then
                    managementNumberVal = UnescapeLedgerText(LedgerField(fields, 9))
                End If
                If UBound(fields) - LBound(fields) + 1 >= 11 Then
                    matchedFactoryNumberVal = UnescapeLedgerText(LedgerField(fields, 10))
                End If

                intervals.Add BuildCalibrationInterval(CDate(calibrationSerial), _
                    calibrationAvailable, CDate(expirySerial), CDate(writtenSerial), _
                    UnescapeLedgerText(LedgerField(fields, 4)), beforeWrittenDateVal, _
                    queryTimeVal, adapterSourceVal, deviceNameVal, managementNumberVal, _
                    matchedFactoryNumberVal)
            End If
        End If
    Next i
End Function

Private Function LedgerField( _
    ByVal fields As Variant, _
    ByVal fieldIndex As Long) As String

    If fieldIndex < LBound(fields) Then Exit Function
    If fieldIndex > UBound(fields) Then Exit Function

    LedgerField = CStr(fields(fieldIndex))
End Function

Private Function LedgerOptionalText( _
    ByVal entry As Object, _
    ByVal keyName As String) As String

    If entry Is Nothing Then Exit Function
    If Not entry.Exists(keyName) Then Exit Function
    If IsEmpty(entry(keyName)) Then Exit Function

    LedgerOptionalText = CStr(entry(keyName))
End Function

Private Function IntervalOptionalDate( _
    ByVal interval As Object, _
    ByVal keyName As String) As Variant

    If interval Is Nothing Then
        IntervalOptionalDate = Empty
        Exit Function
    End If
    If Not interval.Exists(keyName) Then
        IntervalOptionalDate = Empty
        Exit Function
    End If
    If IsEmpty(interval(keyName)) Then
        IntervalOptionalDate = Empty
        Exit Function
    End If
    If Not IsDate(interval(keyName)) Then
        IntervalOptionalDate = Empty
        Exit Function
    End If

    IntervalOptionalDate = interval(keyName)
End Function

' 日期按序列号存取，读写都不依赖区域设置的日期格式；Str$/Val 固定使用小数点
Private Function LedgerSerialText(ByVal dateValue As Variant) As String
    If IsEmpty(dateValue) Then Exit Function
    If Not IsDate(dateValue) Then Exit Function

    LedgerSerialText = Trim$(Str$(CDbl(CDate(dateValue))))
End Function

Private Function LedgerSerialValue(ByVal serialText As String) As Double
    If serialText = vbNullString Then Exit Function

    LedgerSerialValue = Val(serialText)
End Function

' 转义分隔符、方括号、引号和换行：
' 方括号会被外链扫描当成外部引用，引号会破坏 RefersTo 里的字符串常量；
' 分号和逗号会切断校准区间表的分段。
Private Function EscapeLedgerText(ByVal sourceText As String) As String
    Dim result As String

    result = Replace(sourceText, "^", "^^")
    result = Replace(result, WRITEBACK_LEDGER_SEPARATOR, "^p")
    result = Replace(result, WRITEBACK_LEDGER_INTERVAL_SEPARATOR, "^s")
    result = Replace(result, WRITEBACK_LEDGER_INTERVAL_FIELD_SEPARATOR, "^c")
    result = Replace(result, "[", "^b")
    result = Replace(result, "]", "^d")
    result = Replace(result, """", "^q")
    result = Replace(result, vbCr, "^r")
    result = Replace(result, vbLf, "^n")
    result = Replace(result, vbTab, "^t")

    EscapeLedgerText = result
End Function

Private Function UnescapeLedgerText(ByVal sourceText As String) As String
    Dim result As String
    Dim currentChar As String
    Dim i As Long

    i = 1
    Do While i <= Len(sourceText)
        currentChar = Mid$(sourceText, i, 1)
        If currentChar = "^" And i < Len(sourceText) Then
            i = i + 1
            Select Case Mid$(sourceText, i, 1)
                Case "^"
                    result = result & "^"
                Case "p"
                    result = result & WRITEBACK_LEDGER_SEPARATOR
                Case "s"
                    result = result & WRITEBACK_LEDGER_INTERVAL_SEPARATOR
                Case "c"
                    result = result & WRITEBACK_LEDGER_INTERVAL_FIELD_SEPARATOR
                Case "b"
                    result = result & "["
                Case "d"
                    result = result & "]"
                Case "q"
                    result = result & """"
                Case "r"
                    result = result & vbCr
                Case "n"
                    result = result & vbLf
                Case "t"
                    result = result & vbTab
                Case Else
                    result = result & "^" & Mid$(sourceText, i, 1)
            End Select
        Else
            result = result & currentChar
        End If
        i = i + 1
    Loop

    UnescapeLedgerText = result
End Function

Private Function HexEncodeText(ByVal sourceText As String) As String
    Dim result As String
    Dim characterCode As Long
    Dim i As Long

    For i = 1 To Len(sourceText)
        characterCode = AscW(Mid$(sourceText, i, 1))
        If characterCode < 0 Then characterCode = characterCode + 65536
        result = result & Right$("0000" & Hex$(characterCode), 4)
    Next i

    HexEncodeText = result
End Function

' 解析十六进制串；出现非法字符一律判为不属于台账，不抛错
Private Function TryParseHexValue( _
    ByVal hexText As String, _
    ByRef parsedValue As Long) As Boolean

    Dim characterCode As Long
    Dim i As Long

    If Len(hexText) = 0 Or Len(hexText) > 8 Then Exit Function
    For i = 1 To Len(hexText)
        characterCode = AscW(UCase$(Mid$(hexText, i, 1)))
        If Not ((characterCode >= 48 And characterCode <= 57) Or _
                (characterCode >= 65 And characterCode <= 70)) Then Exit Function
    Next i

    parsedValue = CLng("&H" & hexText)
    TryParseHexValue = True
End Function

Private Function SafeDefinedNameText(ByVal definedName As Name) As String
    On Error Resume Next
    SafeDefinedNameText = CStr(definedName.Name)
    If Err.Number <> 0 Then
        Err.Clear
        SafeDefinedNameText = vbNullString
    End If
    On Error GoTo 0
End Function

' 取定义名称里保存的文本载荷：RefersTo 形如 ="..."，按 Excel 规则还原成对的双引号
Private Function SafeDefinedNameTextValue(ByVal definedName As Name) As String
    Dim formulaText As String

    On Error Resume Next
    formulaText = CStr(definedName.RefersTo)
    If Err.Number <> 0 Then
        Err.Clear
        formulaText = vbNullString
    End If
    On Error GoTo 0

    formulaText = Trim$(formulaText)
    If Left$(formulaText, 1) = "=" Then formulaText = Mid$(formulaText, 2)
    If Len(formulaText) < 2 Then Exit Function
    If Left$(formulaText, 1) <> """" Or Right$(formulaText, 1) <> """" Then Exit Function

    formulaText = Mid$(formulaText, 2, Len(formulaText) - 2)
    SafeDefinedNameTextValue = Replace(formulaText, """""", """")
End Function

' 读取单元格的日期序列号：错误值与空单元格一律视为不可比较。
' Value2 给出的是工作簿日期基准下的原始序列；1904 日期系统与 VBA 日期相差 1462 天，
' 台账存的是 VBA 序列，必须先换算到同一基准再比较，否则正常日期会被误判为人工改过。
' 文本格式单元格（如 NumberFormat="@"）或文本输入日期由 TryParseCalibrationExpiryValue 解析为 Date，
' 其序列值统一采用 VBA 基准，与台账序列完全一致。
Private Function TryReadCellDateSerial( _
    ByVal cell As Range, _
    ByRef serialValue As Double) As Boolean

    Dim cellValue As Variant
    Dim parsedDate As Date

    If cell Is Nothing Then Exit Function

    On Error GoTo ReadFailed
    If IsError(cell.Value2) Then Exit Function
    cellValue = cell.Value2
    If IsEmpty(cellValue) Then Exit Function

    Select Case VarType(cellValue)
        Case vbDate
            ' 已是 Date 变体，本身就按 VBA 基准，不再换算
            serialValue = CDbl(cellValue)
            TryReadCellDateSerial = True
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal
            serialValue = CDbl(cellValue) + WorkbookDateBaseOffset(cell)
            TryReadCellDateSerial = True
        Case vbString
            If modEquipmentTableScan.TryParseCalibrationExpiryValue( _
                CStr(cellValue), parsedDate) Then
                serialValue = CDbl(parsedDate)
                TryReadCellDateSerial = True
            End If
    End Select
    Exit Function

ReadFailed:
    TryReadCellDateSerial = False
End Function

' 单元格序列换算到 VBA 日期序列需要加的天数：1904 日期系统为 1462，其余为 0
Private Function WorkbookDateBaseOffset(ByVal cell As Range) As Double

    On Error GoTo BaseUnavailable
    If cell.Worksheet.Parent.Date1904 Then
        WorkbookDateBaseOffset = WORKBOOK_DATE1904_OFFSET_DAYS
    End If
    Exit Function

BaseUnavailable:
    Err.Clear
End Function

' ============ 区段表头定位（票据 02） ============

' 解析区段内的设备编号列、设备名称列和有效期表头，按区段缓存，避免逐行全列扫描
' 返回 Dictionary：
'   NumberHeaders / NameHeaders 元素为 Array(表头首行, 表头列, 优先级, 表头末行)
'   ExpiryHeaders 元素为 Array(表头首行, 起始列, 结束列, 表头末行)，用于切分并排设备表
Private Function ResolveSectionHeaders( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Object

    Dim cacheKey As String
    Dim headers As Object
    Dim numberHeaders As Collection
    Dim nameHeaders As Collection
    Dim expiryHeaders As Collection
    Dim printableRange As Range
    Dim sectionRange As Range
    Dim currentCell As Range
    Dim headerText As String
    Dim normalizedText As String
    Dim rank As Long

    EnsureRoundState

    cacheKey = ws.Parent.Name & "|" & ws.Name & "|" & _
        CStr(sectionStartRow) & ":" & CStr(sectionEndRow)
    If mSectionHeaderCache.Exists(cacheKey) Then
        Set ResolveSectionHeaders = mSectionHeaderCache(cacheKey)
        Exit Function
    End If

    Set headers = CreateObject("Scripting.Dictionary")
    headers.CompareMode = vbTextCompare
    Set numberHeaders = New Collection
    Set nameHeaders = New Collection
    Set expiryHeaders = New Collection

    ' 范围与区段扫描同源：有效期候选只会出自这一范围，设备列也只在这里找。
    Set printableRange = modEquipmentTableScan.GetSectionPrintableRange(ws)
    If Not printableRange Is Nothing Then
        On Error Resume Next
        Set sectionRange = Intersect( _
            printableRange, ws.Rows(CStr(sectionStartRow) & ":" & CStr(sectionEndRow)))
        On Error GoTo 0
    End If

    ' 编号列表头本身沿用原有的归一化与隐藏口径。名称列与有效期表头改用扫描模块的口径
    ' （议题 05）：有效期表头是并排设备表的切分标记，必须与区段扫描认出的表头是同一批——
    ' 否则换行表头所在表的旁边那张表会失去表界，其设备越界读到隔壁表的编号列。因此并排表
    ' 里取哪一列编号会随之变化（这是修正），名称列新认换行写法也会改变记录里的设备名称。
    If Not sectionRange Is Nothing Then
        For Each currentCell In sectionRange.Cells
            If Not IsError(currentCell.Value2) Then
                headerText = modEquipmentTableScan.SafeReadCellText(currentCell)
                normalizedText = modEquipmentTableScan.NormalizeLayoutHeaderText(headerText)
                If normalizedText <> vbNullString Then
                    rank = DeviceNumberHeaderRank(normalizedText)
                    If rank > 0 Then
                        If Not modEquipmentTableScan.MergedAreaHasHiddenRowsOrColumns( _
                            currentCell) Then
                            numberHeaders.Add Array( _
                                currentCell.Row, currentCell.Column, rank, _
                                MergedCellLastRow(currentCell))
                        End If
                    ElseIf modEquipmentTableScan.IsEquipmentNameHeaderRawText(headerText) Then
                        If Not modEquipmentTableScan.MergedAreaHasHiddenRowsOrColumns( _
                            currentCell) Then
                            nameHeaders.Add Array( _
                                currentCell.Row, currentCell.Column, 1, _
                                MergedCellLastRow(currentCell))
                        End If
                    ElseIf modEquipmentTableScan.IsCalibrationValidityHeaderCell( _
                        ws, currentCell, sectionStartRow, sectionEndRow) Then
                        If Not modEquipmentTableScan.AnchorHasHiddenRowsOrColumns( _
                            currentCell) Then
                            expiryHeaders.Add Array( _
                                currentCell.Row, _
                                modEquipmentTableScan.MergedFirstColumn(currentCell), _
                                modEquipmentTableScan.MergedLastColumn(currentCell), _
                                MergedCellLastRow(currentCell))
                        End If
                    End If
                End If
            End If
        Next currentCell
    End If


    Set headers("NumberHeaders") = numberHeaders
    Set headers("NameHeaders") = nameHeaders
    Set headers("ExpiryHeaders") = expiryHeaders
    Set mSectionHeaderCache(cacheKey) = headers
    Set ResolveSectionHeaders = headers
End Function

' 在表头列表中为设备行选列，anchor 为该设备所属有效期表头的位置：
'   1) 先按并排设备表的列边界裁剪候选：边界外的列属于另一张表，一律不取。
'      本表缺少该列时宁可返回 0（编号缺失即阻断），也不得跨界读隔壁设备的列。
'   2) 同一表头行的候选优先，保证取本表而不是上一张表的表头
'   3) 其次按表头优先级，再取离该行最近的表头行；同等条件保留最左侧候选
Private Function FindHeaderColumnForRow( _
    ByVal headers As Object, _
    ByVal headerListKey As String, _
    ByVal deviceRow As Long, _
    ByVal anchorHeaderRow As Long, _
    ByVal anchorHeaderColumn As Long) As Long

    Dim headerList As Collection
    Dim i As Long
    Dim entry As Variant
    Dim band As Long
    Dim bestBand As Long
    Dim bestRank As Long
    Dim bestRow As Long
    Dim bestCol As Long
    Dim leftBound As Long
    Dim rightBound As Long
    Dim anchorFirstRow As Long
    Dim anchorLastRow As Long
    Dim entryLastRow As Long

    If headers Is Nothing Then Exit Function
    If Not headers.Exists(headerListKey) Then Exit Function
    Set headerList = headers(headerListKey)
    If headerList Is Nothing Then Exit Function

    ResolveAnchorTableColumnBounds headers, anchorHeaderRow, anchorHeaderColumn, _
        leftBound, rightBound
    ResolveAnchorHeaderRowSpan headers, anchorHeaderRow, anchorHeaderColumn, _
        anchorFirstRow, anchorLastRow

    For i = 1 To headerList.Count
        entry = headerList(i)
        entryLastRow = CLng(entry(3))
        If entry(0) < deviceRow And entryLastRow < deviceRow And _
           entry(1) >= leftBound And (rightBound = 0 Or entry(1) <= rightBound) Then

            band = 1
            If anchorHeaderColumn > 0 And _
               HeaderRowSpansOverlap(CLng(entry(0)), entryLastRow, _
                   anchorFirstRow, anchorLastRow) Then
                band = 0
            End If

            If bestCol = 0 Or band < bestBand Or _
               (band = bestBand And entry(2) < bestRank) Or _
               (band = bestBand And entry(2) = bestRank And entryLastRow > bestRow) Then
                bestBand = band
                bestRank = entry(2)
                bestRow = entryLastRow
                bestCol = entry(1)
            End If
        End If
    Next i

    FindHeaderColumnForRow = bestCol
End Function

Private Function MergedCellLastRow(ByVal targetCell As Range) As Long
    If targetCell Is Nothing Then Exit Function
    If targetCell.MergeCells Then
        MergedCellLastRow = targetCell.MergeArea.Row + targetCell.MergeArea.Rows.Count - 1
    Else
        MergedCellLastRow = targetCell.Row
    End If
End Function

Private Function HeaderRowSpansOverlap( _
    ByVal startA As Long, _
    ByVal endA As Long, _
    ByVal startB As Long, _
    ByVal endB As Long) As Boolean

    HeaderRowSpansOverlap = (startA <= endB And endA >= startB)
End Function

Private Sub ResolveAnchorHeaderRowSpan( _
    ByVal headers As Object, _
    ByVal anchorHeaderRow As Long, _
    ByVal anchorHeaderColumn As Long, _
    ByRef anchorFirstRow As Long, _
    ByRef anchorLastRow As Long)

    Dim expiryHeaders As Collection
    Dim entry As Variant
    Dim i As Long

    anchorFirstRow = anchorHeaderRow
    anchorLastRow = anchorHeaderRow
    If headers Is Nothing Then Exit Sub
    If anchorHeaderColumn <= 0 Then Exit Sub
    If Not headers.Exists("ExpiryHeaders") Then Exit Sub

    Set expiryHeaders = headers("ExpiryHeaders")
    If expiryHeaders Is Nothing Then Exit Sub

    For i = 1 To expiryHeaders.Count
        entry = expiryHeaders(i)
        If anchorHeaderRow >= CLng(entry(0)) And anchorHeaderRow <= CLng(entry(3)) And _
           anchorHeaderColumn >= CLng(entry(1)) And anchorHeaderColumn <= CLng(entry(2)) Then
            anchorFirstRow = CLng(entry(0))
            anchorLastRow = CLng(entry(3))
            Exit For
        End If
    Next i
End Sub

' 计算锚点有效期表头所属设备表的列边界，返回 [leftBound, rightBound]；
' rightBound = 0 表示右侧不设边界。
'
' 并排设备表的切分依据：同一表头行上另一张表的有效期表头，与本表有效期表头之间
' 夹着的第一列"设备编号/设备名称"表头，就是另一张表的起始列。
' 只有出现这种起始列才判定为跨表；同一张表并列的第二个有效期列
' （如"检定有效期"与"校准有效期"）之间没有身份列，不构成边界，
' 本表左侧的编号列照常可取，不需要靠取消边界来兼容。
Private Sub ResolveAnchorTableColumnBounds( _
    ByVal headers As Object, _
    ByVal anchorHeaderRow As Long, _
    ByVal anchorHeaderColumn As Long, _
    ByRef leftBound As Long, _
    ByRef rightBound As Long)

    Dim expiryHeaders As Collection
    Dim entry As Variant
    Dim i As Long
    Dim anchorFirst As Long
    Dim anchorLast As Long
    Dim anchorFirstRow As Long
    Dim anchorLastRow As Long
    Dim bandFirstRow As Long
    Dim bandLastRow As Long
    Dim tableStart As Long

    leftBound = 1
    rightBound = 0
    If headers Is Nothing Then Exit Sub
    If anchorHeaderColumn <= 0 Then Exit Sub
    If Not headers.Exists("ExpiryHeaders") Then Exit Sub

    Set expiryHeaders = headers("ExpiryHeaders")
    If expiryHeaders Is Nothing Then Exit Sub

    ' 锚点自身的合并区域：并排表共用表头行时，合并行列区间才是本表有效期列的范围
    anchorFirst = anchorHeaderColumn
    anchorLast = anchorHeaderColumn
    anchorFirstRow = anchorHeaderRow
    anchorLastRow = anchorHeaderRow
    For i = 1 To expiryHeaders.Count
        entry = expiryHeaders(i)
        If anchorHeaderRow >= CLng(entry(0)) And anchorHeaderRow <= CLng(entry(3)) And _
           anchorHeaderColumn >= CLng(entry(1)) And anchorHeaderColumn <= CLng(entry(2)) Then
            anchorFirst = CLng(entry(1))
            anchorLast = CLng(entry(2))
            anchorFirstRow = CLng(entry(0))
            anchorLastRow = CLng(entry(3))
            Exit For
        End If
    Next i

    For i = 1 To expiryHeaders.Count
        entry = expiryHeaders(i)
        If HeaderRowSpansOverlap(CLng(entry(0)), CLng(entry(3)), _
            anchorFirstRow, anchorLastRow) Then

            If CLng(entry(0)) < anchorFirstRow Then
                bandFirstRow = CLng(entry(0))
            Else
                bandFirstRow = anchorFirstRow
            End If
            If CLng(entry(3)) > anchorLastRow Then
                bandLastRow = CLng(entry(3))
            Else
                bandLastRow = anchorLastRow
            End If

            If entry(2) < anchorFirst Then
                ' 左侧另有一张表：本表从两者之间的第一列身份列开始
                tableStart = FirstIdentityHeaderColumnBetween( _
                    headers, bandFirstRow, bandLastRow, CLng(entry(2)), anchorFirst)
                If tableStart > leftBound Then leftBound = tableStart
            ElseIf entry(1) > anchorLast Then
                ' 右侧另有一张表：那张表从两者之间的第一列身份列开始，本表到其前一列为止
                tableStart = FirstIdentityHeaderColumnBetween( _
                    headers, bandFirstRow, bandLastRow, anchorLast, CLng(entry(1)))
                If tableStart > 0 Then
                    If rightBound = 0 Or tableStart - 1 < rightBound Then
                        rightBound = tableStart - 1
                    End If
                End If
            End If
        End If
    Next i
End Sub

' 取同一表头行带 [headerFirstRow, headerLastRow] 上、(lowColumn, highColumn) 开区间内
' 最靠左的身份列（设备编号或设备名称）表头列；没有则返回 0
Private Function FirstIdentityHeaderColumnBetween( _
    ByVal headers As Object, _
    ByVal headerFirstRow As Long, _
    ByVal headerLastRow As Long, _
    ByVal lowColumn As Long, _
    ByVal highColumn As Long) As Long

    Dim result As Long

    result = LeftmostHeaderColumnBetween( _
        headers, "NumberHeaders", headerFirstRow, headerLastRow, lowColumn, highColumn, 0)
    result = LeftmostHeaderColumnBetween( _
        headers, "NameHeaders", headerFirstRow, headerLastRow, lowColumn, highColumn, result)

    FirstIdentityHeaderColumnBetween = result
End Function

Private Function LeftmostHeaderColumnBetween( _
    ByVal headers As Object, _
    ByVal headerListKey As String, _
    ByVal headerFirstRow As Long, _
    ByVal headerLastRow As Long, _
    ByVal lowColumn As Long, _
    ByVal highColumn As Long, _
    ByVal currentBest As Long) As Long

    Dim headerList As Collection
    Dim entry As Variant
    Dim i As Long

    LeftmostHeaderColumnBetween = currentBest
    If headers Is Nothing Then Exit Function
    If Not headers.Exists(headerListKey) Then Exit Function
    Set headerList = headers(headerListKey)
    If headerList Is Nothing Then Exit Function

    For i = 1 To headerList.Count
        entry = headerList(i)
        If HeaderRowSpansOverlap(CLng(entry(0)), CLng(entry(3)), _
            headerFirstRow, headerLastRow) And _
           entry(1) > lowColumn And entry(1) < highColumn Then
            If LeftmostHeaderColumnBetween = 0 Or _
               entry(1) < LeftmostHeaderColumnBetween Then
                LeftmostHeaderColumnBetween = entry(1)
            End If
        End If
    Next i
End Function


' 从设备所在行读取设备编号（表头必须在该行上方）
' anchorHeaderRow/anchorHeaderColumn 为该设备有效期表头的位置，用于区分并排设备表
Private Function ReadDeviceNumber( _
    ByVal ws As Worksheet, _
    ByVal deviceRow As Long, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal anchorHeaderRow As Long, _
    ByVal anchorHeaderColumn As Long) As String

    Dim headers As Object
    Dim numberCol As Long
    Dim leftBound As Long
    Dim rightBound As Long
    Dim targetCell As Range

    Set headers = ResolveSectionHeaders(ws, sectionStartRow, sectionEndRow)
    If headers Is Nothing Then Exit Function

    numberCol = FindHeaderColumnForRow( _
        headers, "NumberHeaders", deviceRow, anchorHeaderRow, anchorHeaderColumn)
    If numberCol = 0 Then Exit Function

    ResolveAnchorTableColumnBounds headers, anchorHeaderRow, anchorHeaderColumn, _
        leftBound, rightBound
    Set targetCell = ws.Cells(deviceRow, numberCol)
    If targetCell.MergeCells Then
        If targetCell.MergeArea.Column < leftBound Then Exit Function
        If rightBound > 0 And _
           (targetCell.MergeArea.Column + targetCell.MergeArea.Columns.Count - 1) > rightBound Then
            Exit Function
        End If
        Set targetCell = targetCell.MergeArea.Cells(1, 1)
    End If

    ReadDeviceNumber = NormalizeDeviceNumberText( _
        ReadDeviceNumberCellText(targetCell))
End Function

' 出厂编号只做首尾去空白，不剥离部件后缀、不截取前缀、不转数字：
'   "51527065/0221" 斜杠是编号的一部分；"12100051-2" 是独立设备。
' 读到的出厂编号原样进入更新记录。RDE 车载排放设备按主机前缀、微粒计数分析仪按括号前主体
' 查询是独立的业务规则，由 ResolveDeviceQueryNumber 另行得出查询编号并在记录中留痕，
' 不在这里改写出厂编号。
Private Function NormalizeDeviceNumberText(ByVal rawText As String) As String
    NormalizeDeviceNumberText = TrimDeviceNumberText(rawText)
End Function

' ---- RDE 试验设备：按出厂编号前缀归为同一套设备（用户 2026-09-15 给定的业务规则） ----
' 车载排放测试系统（PEMS）在计量系统里登记为一套，出厂编号是主机编号（如 VMJ9GFUB）；
' 记录单"编号"列按部件分行填写 "主机编号-部件代码"（VMJ9GFUB-GS、VMJ9GFUB-PN、VMJ9GFUB-FA），
' 颗粒物系统一格还会用斜杠或换行附带各部件自己的编号。查询时统一用主机前缀 VMJ9GFUB；
' 同一区段内出现相同前缀的各行视为同一套设备，共用一次查询、写回同一有效期。
' 规则边界：
'   - 只对 RDE 记录单区段生效（recordFormCategory = "RDE"），其他区段出厂编号原样送查；
'   - 只看单元格的第一段（换行或斜杠之前），且第一段必须形如 "前缀-部件代码"，
'     部件代码为 2 到 3 个英文字母（GS 气体分析、PN 颗粒计数、FA 碳氢分析、EFM 流量计…）；
'   - "12100051-2"（数字后缀）、"JDHM241010-4-2" 之类不是部件编号，原样送查；
'   - 更新记录同时登记原出厂编号与查询编号，不做无痕替换。
'
' 微粒计数分析仪（用户 2026-09-27 给定的业务规则）：记录单“编号”列在出厂编号后用括号附注
' CPC 编号，如 "S2101234094000060(CPC编号：C100184611）"，计量系统登记的出厂编号只是括号前的
' 主体。设备名称含“微粒计数分析仪”时，不分记录单区段，一律取第一个半角或全角左括号之前的部分
' 作为查询编号；没有括号、或括号前为空时原样送查。该规则优先于 RDE 前缀规则。
Private Function ResolveDeviceQueryNumber( _
    ByVal deviceNumber As String, _
    ByVal recordFormCategory As String, _
    ByVal deviceName As String) As String

    Dim firstSegment As String
    Dim dashPos As Long
    Dim prefixText As String

    ResolveDeviceQueryNumber = deviceNumber
    If deviceNumber = vbNullString Then Exit Function
    If IsParticleCounterDeviceName(deviceName) Then
        ResolveDeviceQueryNumber = ParticleCounterQueryNumber(deviceNumber)
        Exit Function
    End If
    If StrComp(Trim$(recordFormCategory), RDE_RECORD_FORM_CATEGORY, vbTextCompare) <> 0 Then
        Exit Function
    End If

    firstSegment = FirstDeviceNumberSegment(deviceNumber)
    dashPos = InStrRev(firstSegment, "-")
    If dashPos <= 1 Then Exit Function
    If Not IsRdeComponentSuffix(Mid$(firstSegment, dashPos + 1)) Then Exit Function

    prefixText = TrimDeviceNumberText(Left$(firstSegment, dashPos - 1))
    If prefixText = vbNullString Then Exit Function
    ResolveDeviceQueryNumber = prefixText
End Function

' 设备名称含“微粒计数分析仪”（忽略名称中的空白）
Private Function IsParticleCounterDeviceName(ByVal deviceName As String) As Boolean
    Dim normalizedName As String

    normalizedName = Replace(deviceName, " ", vbNullString)
    normalizedName = Replace(normalizedName, ChrW$(&H3000), vbNullString)
    normalizedName = Replace(normalizedName, ChrW$(&HA0), vbNullString)
    normalizedName = Replace(normalizedName, vbTab, vbNullString)
    normalizedName = Replace(normalizedName, vbCr, vbNullString)
    normalizedName = Replace(normalizedName, vbLf, vbNullString)
    IsParticleCounterDeviceName = InStr(1, normalizedName, _
        DecodeU("5FAE,7C92,8BA1,6570,5206,6790,4EEA"), vbTextCompare) > 0
End Function

' 微粒计数分析仪的查询编号：第一个半角或全角左括号之前的部分；没有括号或括号前为空时原样
Private Function ParticleCounterQueryNumber(ByVal deviceNumber As String) As String
    Dim bracketPos As Long
    Dim fullWidthPos As Long
    Dim bodyText As String

    ParticleCounterQueryNumber = deviceNumber
    bracketPos = InStr(1, deviceNumber, "(")
    fullWidthPos = InStr(1, deviceNumber, ChrW$(&HFF08))
    If fullWidthPos > 0 And (bracketPos = 0 Or fullWidthPos < bracketPos) Then
        bracketPos = fullWidthPos
    End If
    If bracketPos <= 1 Then Exit Function

    bodyText = TrimDeviceNumberText(Left$(deviceNumber, bracketPos - 1))
    If bodyText = vbNullString Then Exit Function
    ParticleCounterQueryNumber = bodyText
End Function

' 取换行或斜杠（含全角斜杠）分隔的第一段，只供 RDE 前缀规则使用
Private Function FirstDeviceNumberSegment(ByVal sourceText As String) As String
    Dim working As String
    Dim segments As Variant

    working = Replace(sourceText, vbCrLf, vbLf)
    working = Replace(working, vbCr, vbLf)
    working = Replace(working, "/", vbLf)
    working = Replace(working, ChrW$(&HFF0F), vbLf)
    segments = Split(working, vbLf)
    FirstDeviceNumberSegment = TrimDeviceNumberText(CStr(segments(LBound(segments))))
End Function

' RDE 部件代码：2 到 3 个英文字母；数字或更长的后缀不视为部件代码
Private Function IsRdeComponentSuffix(ByVal suffixText As String) As Boolean
    Dim i As Long
    Dim code As Long

    suffixText = TrimDeviceNumberText(suffixText)
    If Len(suffixText) < 2 Or Len(suffixText) > 3 Then Exit Function
    For i = 1 To Len(suffixText)
        code = AscW(UCase$(Mid$(suffixText, i, 1)))
        If code < 65 Or code > 90 Then Exit Function
    Next i
    IsRdeComponentSuffix = True
End Function

' 去掉首尾的空格、制表符、换行、不换行空格和全角空格；中间字符一律保留
Private Function TrimDeviceNumberText(ByVal rawText As String) As String
    Dim startPos As Long
    Dim endPos As Long

    startPos = 1
    endPos = Len(rawText)
    Do While startPos <= endPos
        If Not IsDeviceNumberPadding(Mid$(rawText, startPos, 1)) Then Exit Do
        startPos = startPos + 1
    Loop
    Do While endPos >= startPos
        If Not IsDeviceNumberPadding(Mid$(rawText, endPos, 1)) Then Exit Do
        endPos = endPos - 1
    Loop
    If endPos < startPos Then Exit Function
    TrimDeviceNumberText = Mid$(rawText, startPos, endPos - startPos + 1)
End Function

Private Function IsDeviceNumberPadding(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 32, 9, 10, 13, 160, &H3000
            IsDeviceNumberPadding = True
    End Select
End Function

' 设备编号单元格按文本读取，绝不数值化：
'   文本单元格原样；数字单元格先取单元格显示出来的原始字符串（记录单里
'   "0045502987" 这种补零格式一律按显示还原，不限于全零格式），显示文本
'   不可用（列宽不足只给出 ####，或带千分位等非数字装饰）时，再从数字
'   格式推出补零位数自行补零，两条都不成立才退回 Value2 的字面值。
'   前导零是出厂编号的一部分，丢了就查不到。
Private Function ReadDeviceNumberCellText(ByVal cell As Range) As String
    Dim shownText As String

    If cell Is Nothing Then Exit Function
    If cell.MergeCells Then Set cell = cell.MergeArea.Cells(1, 1)
    If IsError(cell.Value2) Then Exit Function
    Select Case VarType(cell.Value2)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal
            shownText = LeadingZeroDisplayText(cell)
            If Len(shownText) > 0 Then
                ReadDeviceNumberCellText = shownText
                Exit Function
            End If

            ' 列宽不够时 .Text 只会给出 ####；从纯补零格式推出位数自行补零
            shownText = ZeroPaddedNumberText(cell)
            If Len(shownText) > 0 Then
                ReadDeviceNumberCellText = shownText
                Exit Function
            End If
    End Select
    ReadDeviceNumberCellText = TrimDeviceNumberText(CStr(cell.Value2))
End Function

' 数字单元格的显示文本只在"与数值同数字、仅多出前导零"时采用。
' 这一条既能还原任意补零格式（"0000000000"、"0000000000_ " 等）写出的
' 出厂编号，又把 ####、千分位、小数位和带文字的格式挡在外面：
' 它们的显示文本不是纯数字或不是"前导零 + 原数字"，一律不作为编号。
Private Function LeadingZeroDisplayText(ByVal cell As Range) As String
    Dim shownText As String
    Dim plainText As String
    Dim zeroCount As Long
    Dim i As Long

    plainText = TrimDeviceNumberText(CStr(cell.Value2))
    If Not IsAllAsciiDigits(plainText) Then Exit Function

    On Error Resume Next
    shownText = TrimDeviceNumberText(CStr(cell.Text))
    On Error GoTo 0

    If Len(shownText) <= Len(plainText) Then Exit Function
    If Not IsAllAsciiDigits(shownText) Then Exit Function

    zeroCount = Len(shownText) - Len(plainText)
    For i = 1 To zeroCount
        If Mid$(shownText, i, 1) <> "0" Then Exit Function
    Next i
    If StrComp(Mid$(shownText, zeroCount + 1), plainText, vbBinaryCompare) <> 0 Then
        Exit Function
    End If

    LeadingZeroDisplayText = shownText
End Function

Private Function IsAllAsciiDigits(ByVal valueText As String) As Boolean
    Dim i As Long
    Dim code As Long

    If Len(valueText) = 0 Then Exit Function
    For i = 1 To Len(valueText)
        code = AscW(Mid$(valueText, i, 1))
        If code < 48 Or code > 57 Then Exit Function
    Next i
    IsAllAsciiDigits = True
End Function

' 纯补零数字格式兜底（"0000000000"、"0000000000_ " 等）：列宽不足时 .Text
' 只给出 ####，显示文本不可用，改为从格式的整数段数出补零位数，按
' "前导零 + 原数字"自行还原，与宽列下的显示口径一致。千分位、小数位、
' 文字段等非补零格式一律不适用，返回空串交回上层按数值字面值回退。
Private Function ZeroPaddedNumberText(ByVal cell As Range) As String
    Dim zeroCount As Long
    Dim plainText As String

    zeroCount = PureZeroPaddingCount(CStr(cell.NumberFormat))
    If zeroCount < 2 Then Exit Function

    plainText = TrimDeviceNumberText(CStr(cell.Value2))
    If Not IsAllAsciiDigits(plainText) Then Exit Function
    If Len(plainText) >= zeroCount Then Exit Function

    ZeroPaddedNumberText = String$(zeroCount - Len(plainText), "0") & plainText
End Function

' 纯补零格式的补零位数，非纯补零格式返回 0：开头允许空格类装饰，随后是
' 连续 "0" 占位（至少两位），之后只允许空格类装饰和 "_ 字符" 让位写法；
' 出现千分位、小数点、引号文字、分节号等任何其他字符即不算纯补零。
Private Function PureZeroPaddingCount(ByVal formatText As String) As Long
    Dim i As Long
    Dim zeroCount As Long
    Dim ch As String

    i = 1
    Do While i <= Len(formatText)
        If Not IsDeviceNumberPadding(Mid$(formatText, i, 1)) Then Exit Do
        i = i + 1
    Loop
    Do While i <= Len(formatText)
        If Mid$(formatText, i, 1) <> "0" Then Exit Do
        zeroCount = zeroCount + 1
        i = i + 1
    Loop
    If zeroCount < 2 Then Exit Function

    Do While i <= Len(formatText)
        ch = Mid$(formatText, i, 1)
        If IsDeviceNumberPadding(ch) Then
            i = i + 1
        ElseIf ch = "_" And i < Len(formatText) Then
            i = i + 2
        Else
            Exit Function
        End If
    Loop
    PureZeroPaddingCount = zeroCount
End Function

' 读取设备行中的设备名称，用于结果展示与查询编号判定
Private Function ReadDeviceNameAtRow( _
    ByVal ws As Worksheet, _
    ByVal deviceRow As Long, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal anchorHeaderRow As Long, _
    ByVal anchorHeaderColumn As Long) As String

    Dim headers As Object
    Dim nameCol As Long
    Dim targetCell As Range

    Set headers = ResolveSectionHeaders(ws, sectionStartRow, sectionEndRow)
    If headers Is Nothing Then Exit Function

    nameCol = FindHeaderColumnForRow( _
        headers, "NameHeaders", deviceRow, anchorHeaderRow, anchorHeaderColumn)
    If nameCol = 0 Then Exit Function

    Set targetCell = ws.Cells(deviceRow, nameCol)
    If targetCell.MergeCells Then Set targetCell = targetCell.MergeArea.Cells(1, 1)

    ReadDeviceNameAtRow = modEquipmentTableScan.SafeReadCellText(targetCell)
End Function

' ============ 收集过期设备（票据 02/03） ============

' 收集区段内所有过期设备信息。议题 05 起不再自己遍历区段：区段遍历、有效期表头识别
' （含设备上下文判定）、隐藏判定、可打印范围、扫描窗口与预算、单元格判定和跨表头去重
' 都由 modEquipmentTableScan.ScanRecordSectionValidityCandidates 回答，与记录单设备
' 校准有效期检查消费同一份扫描结果，两条路径认出同一批有效期单元格。
' 本过程只取“已识别日期”的候选：解析失败、年份越窗、无日期语义、无设备名称的填写
' 都不自动更新（与此前只收 TryGetCalibrationExpiryDateForValidation 成功者的口径一致），
' 由有效期检查按原因登记提示；未知原因同样不收，不会落穿成已识别日期。
' 扫描未完成时已产出的候选照常处理，未扫描范围由调用方登记“扫描未完成”保留阻断。
Private Function CollectExpiredDevicesInSection( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByRef scanWindowTruncated As Boolean, _
    ByRef scanTimedOut As Boolean, _
    ByRef scanWindowDiagnostic As String, _
    Optional ByVal recordFormCategory As String = vbNullString, _
    Optional ByRef outScanResult As Object) As Collection

    Dim results As New Collection
    Dim scanResult As Object
    Dim scanEvent As Object

    Set CollectExpiredDevicesInSection = results
    Set outScanResult = Nothing

    ' 返回 Nothing 表示区段不可扫描（工作表不可见或无可用打印范围），静默跳过。
    Set scanResult = modEquipmentTableScan.ScanRecordSectionValidityCandidates( _
        ws, sectionStartRow, sectionEndRow)
    If scanResult Is Nothing Then Exit Function
    Set outScanResult = scanResult

    For Each scanEvent In scanResult("Events")
        Select Case CStr(scanEvent("Event"))
            Case modEquipmentTableScan.SCAN_EVENT_WINDOW_TRUNCATED
                ' 扫描模块保证每区段至多一条截断诊断：记下截断的表头和它的实际窗口
                ' 末行，光有 DOWN_ROWS 这个常量定位不到是哪张表被截断。
                scanWindowTruncated = True
                scanWindowDiagnostic = "HEADER=" & _
                    scanEvent("HeaderCell").Address(False, False) & "; " & _
                    modEquipmentTableScan.FormatScanWindowDiagnostic( _
                        CLng(scanEvent("WindowLastRow")))
            Case modEquipmentTableScan.SCAN_EVENT_CANDIDATE
                If CLng(scanEvent("RejectReason")) = _
                   modEquipmentTableScan.EXPIRY_REJECT_NONE Then
                    CollectExpiredFromCandidate ws, scanEvent("HeaderCell"), _
                        scanEvent("ValueCell"), CDate(scanEvent("ExpiryDate")), _
                        sectionStartRow, sectionEndRow, _
                        reportName, reportNumber, reportTestEnd, results, recordFormCategory
                End If
        End Select
    Next scanEvent

    If Not CBool(scanResult("Complete")) Then scanTimedOut = True
End Function

' 读取候选行的设备身份：名称、出厂编号，以及据此得出的查询编号。
' 以本设备所属的有效期表头为锚点取号，避免并排设备表串列。
Private Sub ReadDeviceIdentityAtRow( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal expiryHeaderCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal recordFormCategory As String, _
    ByRef deviceName As String, _
    ByRef deviceNumber As String, _
    ByRef queryNumber As String)

    deviceName = ReadDeviceNameAtRow(ws, valueCell.Row, _
        sectionStartRow, sectionEndRow, _
        expiryHeaderCell.Row, expiryHeaderCell.Column)
    deviceNumber = ReadDeviceNumber(ws, valueCell.Row, _
        sectionStartRow, sectionEndRow, _
        expiryHeaderCell.Row, expiryHeaderCell.Column)
    queryNumber = ResolveDeviceQueryNumber(deviceNumber, recordFormCategory, deviceName)
End Sub

' 判定单元格是否属于"更换了设备但仍残留旧设备自动写回的未来有效期"：
' 若单元格在工作簿写回台账中有记录，且当前行的设备身份（QueryNumber / DeviceNumber）与
' 台账已不一致，且单元格现值仍等于旧台账的写回日期，则该日期并非新设备的真实校准依据，
' 绝不能按"未过期"放行，必须强制将新设备加入待查询集合进行刷新核对。
' 需要比对身份时会读取当前行的设备身份，经 ByRef 交回并置 identityRead，
' 调用方据此复用，不再重读一遍。
Private Function IsCellHoldingReplacedDeviceOldDate( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal expiryHeaderCell As Range, _
    ByVal expiryDate As Date, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal recordFormCategory As String, _
    ByRef currentDeviceName As String, _
    ByRef currentDeviceNumber As String, _
    ByRef currentQueryNumber As String, _
    ByRef identityRead As Boolean) As Boolean

    Dim roundKey As String
    Dim ledgerEntry As Object
    Dim ledgerQueryNumber As String

    identityRead = False
    If mRoundWrittenCells Is Nothing Then Exit Function
    If mRoundWrittenCells.Count = 0 Then Exit Function

    roundKey = RoundCellKey(ws, valueCell)
    If Not mRoundWrittenCells.Exists(roundKey) Then Exit Function

    Set ledgerEntry = mRoundWrittenCells(roundKey)
    If ledgerEntry Is Nothing Then Exit Function
    If Not ledgerEntry.Exists("WrittenDate") Then Exit Function

    ' 仅当单元格现值仍等于旧台账登记的写回日期时，才属于残留旧写回日期
    If DateDiff("d", expiryDate, CDate(ledgerEntry("WrittenDate"))) <> 0 Then Exit Function

    ReadDeviceIdentityAtRow ws, valueCell, expiryHeaderCell, _
        sectionStartRow, sectionEndRow, recordFormCategory, _
        currentDeviceName, currentDeviceNumber, currentQueryNumber
    identityRead = True
    If currentDeviceNumber = vbNullString Then Exit Function

    ledgerQueryNumber = LedgerOptionalText(ledgerEntry, "QueryNumber")
    If ledgerQueryNumber = vbNullString And ledgerEntry.Exists("DeviceNumber") Then
        ledgerQueryNumber = CStr(ledgerEntry("DeviceNumber"))
    End If

    If currentQueryNumber = vbNullString Or ledgerQueryNumber = vbNullString Then Exit Function

    ' 稳定设备身份不一致：说明发生了设备更换
    If StrComp(Trim$(currentQueryNumber), Trim$(ledgerQueryNumber), vbTextCompare) <> 0 Then
        IsCellHoldingReplacedDeviceOldDate = True
    End If
End Function

' 一个已识别日期的有效期候选（值单元格为合并区锚点，跨表头已去重）：过期，或更换设备后
' 残留旧写回日期时，登记为待查询设备。日期语义、同行设备名称与年份窗已由扫描模块判定。
Private Sub CollectExpiredFromCandidate( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal valueCell As Range, _
    ByVal expiryDate As Date, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByVal results As Collection, _
    ByVal recordFormCategory As String)

    Dim deviceName As String
    Dim deviceNumber As String
    Dim queryNumber As String
    Dim identityRead As Boolean
    Dim deviceInfo As Object
    Dim isDeviceReplacedWithOldWrittenDate As Boolean

    isDeviceReplacedWithOldWrittenDate = IsCellHoldingReplacedDeviceOldDate( _
        ws, valueCell, expiryHeaderCell, expiryDate, _
        sectionStartRow, sectionEndRow, recordFormCategory, _
        deviceName, deviceNumber, queryNumber, identityRead)

    ' 过期判断或更换设备残留旧写回日期判断
    If expiryDate < reportTestEnd Or isDeviceReplacedWithOldWrittenDate Then
        ' 查询编号在这里一次算定，批量预取与逐台循环都直接取用
        If Not identityRead Then
            ReadDeviceIdentityAtRow ws, valueCell, expiryHeaderCell, _
                sectionStartRow, sectionEndRow, recordFormCategory, _
                deviceName, deviceNumber, queryNumber
        End If

        Set deviceInfo = CreateObject("Scripting.Dictionary")
        deviceInfo.CompareMode = vbTextCompare
        deviceInfo("DeviceName") = deviceName
        deviceInfo("DeviceNumber") = deviceNumber
        deviceInfo("QueryNumber") = queryNumber
        deviceInfo("CellAddress") = ws.Name & "!" & valueCell.Address(False, False)
        Set deviceInfo("CellRef") = valueCell
        Set deviceInfo("HeaderRef") = expiryHeaderCell
        deviceInfo("Row") = valueCell.Row
        deviceInfo("Column") = valueCell.Column
        deviceInfo("ExpiryDate") = expiryDate
        deviceInfo("ReportTestEnd") = reportTestEnd
        deviceInfo("ReportName") = reportName
        deviceInfo("ReportNumber") = reportNumber
        deviceInfo("SectionStartRow") = sectionStartRow
        deviceInfo("SectionEndRow") = sectionEndRow
        If isDeviceReplacedWithOldWrittenDate Then
            deviceInfo("DeviceReplacedWithOldWrittenDate") = True
        End If

        results.Add deviceInfo
    End If
End Sub

' ============ 查询契约（票据 02） ============

' 创建查询结果对象
' ErrorCode 是给程序判定用的稳定错误码（如 CREDENTIAL_UNAVAILABLE、ROUND_TIMEOUT），
' ErrorMessage 是给操作员看的文案，可以随时补充说明，两者不得互相替代。
Public Function CreateQueryResult( _
    ByVal deviceNumber As String, _
    ByVal status As String, _
    Optional ByVal validDate As Date = #1/1/1900#, _
    Optional ByVal dateAvailable As Boolean = False, _
    Optional ByVal errorMessage As String = vbNullString, _
    Optional ByVal errorCode As String = vbNullString, _
    Optional ByVal calibrationDate As Date = #1/1/1900#, _
    Optional ByVal calibrationDateAvailable As Boolean = False) As Object

    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("DeviceNumber") = deviceNumber
    result("Status") = status
    result("ValidDate") = validDate
    result("DateAvailable") = dateAvailable
    ' 最近一次校准日期：写回门槛用，缺失时按"无法确认检测当日有效"处理
    result("CalibrationDate") = calibrationDate
    result("CalibrationDateAvailable") = calibrationDateAvailable
    result("QueryTime") = Now
    result("ErrorMessage") = errorMessage
    result("ErrorCode") = errorCode
    Set CreateQueryResult = result
End Function

' ============ 受控查询场景（票据 02/07） ============
' 仅供离线自测：必须先调用 modQueryAdapter.EnableControlledAdapters 显式开启。
' 真实联调由票据 09 在 modQueryAdapter 中实现真实查询适配器。
Private Function ControlledQuery(ByVal deviceNumber As String) As Object

    Dim budgetNewDate As Date
    Dim newDate As Date

    mControlledQueryCount = mControlledQueryCount + 1

    ' 两车夹具：最近校准日期落在两辆车的试验结束日期之间
    If InStr(1, deviceNumber, "PER-VEHICLE-CAL", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, DateSerial(2025, 12, 31), True, vbNullString, _
            vbNullString, DateSerial(2025, 4, 5), True)
        Exit Function
    End If

    ' DEV-NOT-FOUND: 模拟编号未找到
    If InStr(1, deviceNumber, "NOT-FOUND", vbTextCompare) > 0 Or _
       InStr(1, deviceNumber, "NOTFOUND", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_NOT_FOUND, , False, _
            DecodeU("7F16,53F7,672A,5728,7CFB,7EDF,4E2D,627E,5230,3002"))
        Exit Function
    End If

    ' DEV-MULTI: 模拟多条匹配
    If InStr(1, deviceNumber, "MULTI", vbTextCompare) > 0 Or _
       InStr(1, deviceNumber, "MULTIPLE", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_MULTIPLE, , False, _
            DecodeU("7F16,53F7,5339,914D,591A,6761,FF0C,65E0,6CD5,786E,5B9A,3002"))
        Exit Function
    End If

    ' DEV-QUERY-FAIL: 模拟查询失败
    If InStr(1, deviceNumber, "QUERY-FAIL", vbTextCompare) > 0 Or _
       InStr(1, deviceNumber, "QUERYFAIL", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_QUERY_FAILED, , False, _
            DecodeU("8FDE,63A5,8D85,65F6,6216,670D,52A1,5668,4E0D,53EF,8FBE,3002"))
        Exit Function
    End If

    ' DEV-SAME-EXPIRED: 返回与原日期相同的值（仍过期）
    If InStr(1, deviceNumber, "SAME-EXPIRED", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, DateSerial(2020, 1, 1), True, vbNullString, _
            vbNullString, DateSerial(2019, 1, 1), True)
        Exit Function
    End If

    ' DEV-LATE-CAL: 最新校准发生在检测结束日之后（校准日取今天），不得追溯替换
    If InStr(1, deviceNumber, "LATE-CAL", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, DateAdd("yyyy", 1, Date), True, vbNullString, _
            vbNullString, Date, True)
        Exit Function
    End If

    ' DEV-RECAL: 同一台设备先后两段校准区间，用于验证同一单元格多次自动更新后，
    ' 复判仍按各报告自身的试验结束日挑出当时生效的那一段。
    '   第一次查询：2024-01-01 校准，有效期到 2025-12-31
    '   之后的查询：2026-03-01 重新校准，有效期到 2028-12-31
    ' 两段之间 2026-01-01 至 2026-02-28 是空档，落在空档里的报告仍须阻断。
    If InStr(1, deviceNumber, "RECAL", vbTextCompare) > 0 Then
        If mControlledRecalStage = 0 Then
            mControlledRecalStage = 1
            Set ControlledQuery = CreateQueryResult( _
                deviceNumber, QS_SUCCESS, DateSerial(2025, 12, 31), True, vbNullString, _
                vbNullString, DateSerial(2024, 1, 1), True)
        Else
            Set ControlledQuery = CreateQueryResult( _
                deviceNumber, QS_SUCCESS, DateSerial(2028, 12, 31), True, vbNullString, _
                vbNullString, DateSerial(2026, 3, 1), True)
        End If
        Exit Function
    End If

    ' DEV-STILL-EXPIRED: 计量系统最新有效期仍早于检测结束日（自测检测结束日 2024-06-15）
    If InStr(1, deviceNumber, "STILL-EXPIRED", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, DateSerial(2024, 1, 1), True, vbNullString, _
            vbNullString, DateSerial(2023, 1, 1), True)
        Exit Function
    End If

    ' DEV-NO-CAL-DATE: 查询成功但计量系统没有返回校准日期
    If InStr(1, deviceNumber, "NO-CAL-DATE", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, DateAdd("yyyy", 1, Date), True, vbNullString)
        Exit Function
    End If

    ' DEV-NO-DATE: 查询成功但无有效日期
    If InStr(1, deviceNumber, "NO-DATE", vbTextCompare) > 0 Or _
       InStr(1, deviceNumber, "NODATE", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_NO_VALID_DATE, , False, _
            DecodeU("67E5,8BE2,6210,529F,4F46,8FD4,56DE,7A7A,65E5,671F,3002"))
        Exit Function
    End If

    ' DEV-SAME: 返回当天日期，测试相同日期不写回
    If InStr(1, deviceNumber, "SAME", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, Date, True, vbNullString, _
            vbNullString, DateSerial(2000, 1, 1), True)
        Exit Function
    End If

    ' DEV-CONNECTION-TIMEOUT: 模拟连接超时
    If InStr(1, deviceNumber, "CONNECTION-TIMEOUT", vbTextCompare) > 0 Or _
       InStr(1, deviceNumber, "CONNTIMEOUT", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_QUERY_FAILED, , False, _
            DecodeU("8FDE,63A5,8D85,65F6,FF08,53D7,63A7,6A21,62DF,FF09,FF0C,8FDE,63A5,8D85,65F6,0033,0073,3002"))
        Exit Function
    End If

    ' DEV-RESPONSE-TIMEOUT: 模拟响应超时
    If InStr(1, deviceNumber, "RESPONSE-TIMEOUT", vbTextCompare) > 0 Or _
       InStr(1, deviceNumber, "RESPTIMEOUT", vbTextCompare) > 0 Then
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_QUERY_FAILED, , False, _
            DecodeU("54CD,5E94,8D85,65F6,FF08,53D7,63A7,6A21,62DF,FF09,FF0C,54CD,5E94,8D85,65F6,0035,0073,3002"))
        Exit Function
    End If

    ' DEV-BUDGET: 模拟预算边界测试
    If InStr(1, deviceNumber, "BUDGET", vbTextCompare) > 0 Then
        If modQueryAdapter.IsRoundBudgetExpired() Then
            Set ControlledQuery = CreateQueryResult( _
                deviceNumber, QS_QUERY_FAILED, , False, _
                DecodeU("6574,8F6E,67E5,8BE2,9884,7B97,5DF2,8017,5C3D,FF0C,65E0,6CD5,5B8C,6210,67E5,8BE2,3002"))
            Exit Function
        End If

        budgetNewDate = DateAdd("yyyy", 1, Date)
        Set ControlledQuery = CreateQueryResult( _
            deviceNumber, QS_SUCCESS, budgetNewDate, True, vbNullString, _
            vbNullString, DateSerial(2000, 1, 1), True)
        Exit Function
    End If

    ' ---- 默认：受控模拟成功，返回当天起一年的有效期 ----
    ' 校准日期取一个极早的固定日期，保证默认场景满足"校准日期 <= 检测结束日期"的写回门槛
    newDate = DateAdd("yyyy", 1, Date)

    Set ControlledQuery = CreateQueryResult( _
        deviceNumber, QS_SUCCESS, newDate, True, vbNullString, _
        vbNullString, DateSerial(2000, 1, 1), True)
End Function

' 本轮受控查询次数（自测用：验证同轮同编号只查询一次）
Public Function GetControlledQueryCount() As Long
    GetControlledQueryCount = mControlledQueryCount
End Function

' DEV-RECAL 夹具归零（自测用）：轮次状态每轮清空，这一段位置跨轮保留，
' 需要重新从第一段校准区间开始的用例自行调用
Public Sub ResetControlledRecalFixture()
    mControlledRecalStage = 0
End Sub

' ============ 适配器集成（票据 07） ============

' 受控查询扩展（公开接口，供 modQueryAdapter 的受控适配器调用）
' 受控模式未显式开启时拒绝服务，避免模拟结果进入正式校对
Public Function ControlledQueryExtension( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object) As Object

    If Not modQueryAdapter.IsControlledModeEnabled() Then
        Set ControlledQueryExtension = CreateQueryResult( _
            deviceNumber, QS_ADAPTER_NOT_READY, , False, _
            DecodeU("53D7,63A7,6A21,62DF,67E5,8BE2,672A,5F00,542F,FF0C,4E0D,63D0,4F9B,6A21,62DF,7ED3,679C,3002"))
        Exit Function
    End If

    Set ControlledQueryExtension = ControlledQuery(deviceNumber)
End Function

' 基于适配器的设备有效期查询
' 适配器链返回统一的查询结果；任何异常都返回可识别错误，不回退到模拟成功
Public Function QueryDeviceExpiry( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object) As Object

    Dim adapterResult As Object

    If deviceNumber = vbNullString Then
        Set QueryDeviceExpiry = CreateQueryResult( _
            vbNullString, QS_NO_NUMBER, , False, _
            DecodeU("8BBE,5907,884C,672A,8BC6,522B,5230,8BBE,5907,7F16,53F7,FF0C,65E0,6CD5,6267,884C,67E5,8BE2,3002"))
        Exit Function
    End If

    If Not modQueryAdapter.IsAdapterInitialized() Then
        modQueryAdapter.InitializeQueryAdapters
    End If

    Set adapterResult = modQueryAdapter.QueryDeviceViaAdapter(deviceNumber, deviceInfo)

    If adapterResult Is Nothing Then
        Set QueryDeviceExpiry = CreateQueryResult( _
            deviceNumber, QS_QUERY_FAILED, , False, _
            DecodeU("67E5,8BE2,9002,914D,5668,672A,8FD4,56DE,7ED3,679C,3002"))
        Exit Function
    End If

    Set QueryDeviceExpiry = adapterResult
End Function

' 带计时的查询：整轮查询预算只计这对括号之间的时间，记录单扫描预算也只扣这一段。
' 两个预算的边界都划在这里，因此计时段必须一处开始、一处结束——查询抛错时同样
' 要先合上计时段再把错误原样上抛，否则计时段一直开着，此后的扫描时间会被当成
' 查询时间，扫描预算就再也不会到期。
Private Function QueryDeviceExpiryTimed( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object) As Object

    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    modQueryAdapter.BeginQuerySegment

    On Error GoTo QueryRaised
    Set QueryDeviceExpiryTimed = QueryDeviceExpiry(deviceNumber, deviceInfo)
    On Error GoTo 0

    modQueryAdapter.EndQuerySegment
    Exit Function

QueryRaised:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description
    On Error GoTo 0
    modQueryAdapter.EndQuerySegment
    Err.Raise failureNumber, failureSource, failureText
End Function

' 带计时的批量查询：计时口径与单台查询一致，计时段一处开、一处合。
Private Function QueryDevicesTimed(ByVal deviceInfoByNumber As Object) As Object
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    modQueryAdapter.BeginQuerySegment

    On Error GoTo QueryRaised
    Set QueryDevicesTimed = modQueryAdapter.QueryDevicesViaAdapter(deviceInfoByNumber)
    On Error GoTo 0

    modQueryAdapter.EndQuerySegment
    Exit Function

QueryRaised:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description
    On Error GoTo 0
    modQueryAdapter.EndQuerySegment
    Err.Raise failureNumber, failureSource, failureText
End Function

' 批量预取：把本区段待查的编号一次交给查询适配器，结果填进本轮缓存。
' 去重按查询编号（RDE 同一套设备、同一主体编号的微粒计数分析仪共用一次查询），已在缓存里的不再查；
' 编号为空的设备行不参与批量，由逐台路径按"未识别到设备编号"处理。
' 预算已经耗尽时不发起批量：逐台循环里的预算检查点会按原口径登记并保留阻断。
Private Sub PrefetchDeviceQueries(ByVal expiredDevices As Collection)

    Dim deviceInfo As Object
    Dim deviceIndex As Long
    Dim queryNumber As String
    Dim pending As Object
    Dim batchResults As Object
    Dim key As Variant

    If expiredDevices Is Nothing Then Exit Sub
    If expiredDevices.Count = 0 Then Exit Sub
    If modQueryAdapter.IsRoundBudgetExpired() Then Exit Sub

    ' 去重口径与本轮缓存一致（不区分大小写）：计量系统按出厂编号不区分大小写匹配
    Set pending = CreateObject("Scripting.Dictionary")
    pending.CompareMode = vbTextCompare
    For deviceIndex = 1 To expiredDevices.Count
        Set deviceInfo = expiredDevices(deviceIndex)
        queryNumber = CStr(deviceInfo("QueryNumber"))
        If queryNumber <> vbNullString Then
            If Not mRoundDeviceCache.Exists(queryNumber) Then
                If Not pending.Exists(queryNumber) Then pending.Add queryNumber, deviceInfo
            End If
        End If
    Next deviceIndex
    If pending.Count = 0 Then Exit Sub

    If Not modQueryAdapter.IsAdapterInitialized() Then
        modQueryAdapter.InitializeQueryAdapters
    End If

    Set batchResults = QueryDevicesTimed(pending)
    If batchResults Is Nothing Then Exit Sub

    For Each key In pending.Keys
        If batchResults.Exists(CStr(key)) Then
            If Not mRoundDeviceCache.Exists(CStr(key)) Then
                mRoundDeviceCache.Add CStr(key), batchResults(CStr(key))
            End If
        End If
    Next key
End Sub

' 应用设备刷新结果：每个样车试验结束日期都通过检测当日有效性门槛才写回，
' 写回后按单元格实际值重新校验。testEndDates 为已去重的试验结束日期集合。
Private Function ApplyDeviceRefreshResult( _
    ByVal ws As Worksheet, _
    ByVal deviceInfo As Object, _
    ByVal queryResult As Object, _
    ByVal testEndDates As Collection) As Object

    Dim result As Object
    Dim valueCell As Range
    Dim headerCell As Range
    Dim expiryDate As Date
    Dim newExpiryDate As Date
    Dim actualExpiryDate As Date
    Dim dateAvailable As Boolean
    Dim status As String
    Dim writeStatus As String
    Dim gateStatus As String
    Dim gateDetail As String
    Dim isReplacedWithOldDate As Boolean
    Dim reportTestEnd As Date

    ' 仍过期与写回后复核按最晚日期判定：对最晚日期有效即对全部日期不过期
    reportTestEnd = LatestTestEndDate(testEndDates)

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("DeviceNumber") = CStr(deviceInfo("DeviceNumber"))
    result("DeviceName") = CStr(deviceInfo("DeviceName"))
    ' 查询编号：通常等于出厂编号；RDE 前缀规则生效时是主机前缀，更新记录要写明
    If deviceInfo.Exists("QueryNumber") Then _
        result("QueryNumber") = CStr(deviceInfo("QueryNumber"))
    result("CellAddress") = CStr(deviceInfo("CellAddress"))
    result("OldDate") = deviceInfo("ExpiryDate")
    result("NewDate") = Empty
    result("WriteStatus") = WS_NO_WRITE_NEEDED
    result("Blocking") = True ' 默认阻断
    result("ErrorMessage") = vbNullString
    result("StatusDetail") = vbNullString
    result("TimedOut") = False
    result("QueryTime") = Empty
    ' 更新记录要能追溯判定依据：检测结束日、计量系统有效期、最近校准日期
    SetResultTestEndDates result, testEndDates
    result("SystemExpiryDate") = Empty
    result("CalibrationDate") = Empty
    result("CalibrationDateAvailable") = False
    result("AdapterSource") = modQueryAdapter.GetAdapterSourceCode()
    If Not queryResult Is Nothing Then
        If queryResult.Exists("AdapterSource") Then _
            result("AdapterSource") = CStr(queryResult("AdapterSource"))
        If queryResult.Exists("CalibrationDateAvailable") Then
            If CBool(queryResult("CalibrationDateAvailable")) Then
                result("CalibrationDate") = CDate(queryResult("CalibrationDate"))
                result("CalibrationDateAvailable") = True
            End If
        End If
        ' 计量系统记录的管理编号与仪器名称：只用于更新记录展示，缺失时不写
        If queryResult.Exists("ManagementNumber") Then _
            result("ManagementNumber") = CStr(queryResult("ManagementNumber"))
        If queryResult.Exists("MatchedFactoryNumber") Then _
            result("MatchedFactoryNumber") = CStr(queryResult("MatchedFactoryNumber"))
        If queryResult.Exists("DeviceName") Then _
            result("DeviceName") = CStr(queryResult("DeviceName"))
    End If

    Set valueCell = deviceInfo("CellRef")
    Set headerCell = deviceInfo("HeaderRef")
    expiryDate = CDate(deviceInfo("ExpiryDate"))

    ' ---- 处理查询结果 ----
    If queryResult Is Nothing Then
        ' 查询结果为空——未知错误
        result("StatusDetail") = QS_QUERY_FAILED
        result("ErrorMessage") = DecodeU("67E5,8BE2,7ED3,679C,4E3A,7A7A,FF0C,672A,77E5,539F,56E0,3002")
        Set ApplyDeviceRefreshResult = result
        Exit Function
    End If

    ' 查询时间随结果一路带到更新记录，便于追溯这次日期是什么时候查到的
    If queryResult.Exists("QueryTime") Then result("QueryTime") = queryResult("QueryTime")

    status = CStr(queryResult("Status"))

    Select Case status
        Case QS_NO_NUMBER, QS_NOT_FOUND, QS_MULTIPLE, QS_QUERY_FAILED, _
             QS_PARSE_FAILED, QS_ADAPTER_NOT_READY, QS_NO_VALID_DATE
            ' 查询阶段即失败：保留原值并阻断
            result("StatusDetail") = status
            result("ErrorMessage") = queryResult("ErrorMessage")
            Set ApplyDeviceRefreshResult = result
            Exit Function

        Case QS_SUCCESS
            dateAvailable = CBool(queryResult("DateAvailable"))
            If Not dateAvailable Then
                result("StatusDetail") = QS_NO_VALID_DATE
                result("ErrorMessage") = DecodeU("67E5,8BE2,6210,529F,4F46,65E0,6709,6548,65E5,671F,3002")
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            newExpiryDate = CDate(queryResult("ValidDate"))
            result("SystemExpiryDate") = newExpiryDate

            ' 受控查询即使返回成功日期，也不得在正式路径写回或解除阻断。
            ' 必须放在日期比较之前：日期相同分支同样会解除阻断。
            If modQueryAdapter.IsControlledModeEnabled() And _
               Not modQueryAdapter.IsControlledWritebackFixtureEnabled() Then
                result("WriteStatus") = WS_CONTROLLED_REJECTED
                result("StatusDetail") = DecodeU( _
                    "53D7,63A7,67E5,8BE2,7ED3,679C,88AB,62D2,7EDD,5199,56DE,FF0C,4FDD,7559,539F,503C,5E76,963B,65AD,3002")
                result("Blocking") = True
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            ' ---- 日期比较：按实际日期比较，显示格式不同不算变化 ----
            ' 若属于更换设备但单元格残留旧设备写回日期，当前日期并不代表新设备的有效依据，
            ' 必须严格核验新设备在检测当日是否有效；若核验不通过（如最新校准晚于检测日），必须阻断
            isReplacedWithOldDate = False
            If deviceInfo.Exists("DeviceReplacedWithOldWrittenDate") Then
                isReplacedWithOldDate = CBool(deviceInfo("DeviceReplacedWithOldWrittenDate"))
            End If

            If DateDiff("d", expiryDate, newExpiryDate) = 0 Then
                If isReplacedWithOldDate Then
                    If Not EvaluateValidityAtTestDate( _
                        CBool(result("CalibrationDateAvailable")), result("CalibrationDate"), _
                        newExpiryDate, testEndDates, gateStatus, gateDetail) Then
                        result("WriteStatus") = gateStatus
                        result("StatusDetail") = gateDetail
                        result("Blocking") = True
                        Set ApplyDeviceRefreshResult = result
                        Exit Function
                    End If

                    ' 同日期换设备校验成功：单元格已有该日期，不需物理写回单元格，
                    ' 但必须将新设备身份、查询编号与校准区间绑定到新设备并持久化台账，
                    ' 避免下一轮或重新打开后仍被视为残留旧设备写回日期而重复强制查询
                    result("NewDate") = newExpiryDate
                    result("WriteStatus") = WS_SAME_DATE
                    result("StatusDetail") = DecodeU("65E5,671F,76F8,540C,672A,8986,76D6,3002")
                    result("Blocking") = False
                    RegisterVerifiedDeviceLedger ws, valueCell, deviceInfo, result
                    Set ApplyDeviceRefreshResult = result
                    Exit Function
                End If

                ' 日期相同——不写回
                result("NewDate") = newExpiryDate
                result("WriteStatus") = WS_SAME_DATE
                result("StatusDetail") = DecodeU("65E5,671F,76F8,540C,672A,8986,76D6,3002")

                ' 仍过期则阻断
                If newExpiryDate < reportTestEnd Then
                    result("Blocking") = True
                    result("StatusDetail") = result("StatusDetail") & " " & _
                        DecodeU("4ECD,8FC7,671F,FF0C,4FDD,7559,963B,65AD,3002")
                Else
                    result("Blocking") = False
                End If
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            ' ---- 检测当日有效性门槛：只有 校准日期 <= 检测结束日期 <= 有效期 才允许替换 ----
            ' 报告里的旧日期可以修正，但不能用检测之后才发生的校准去"修复"检测时真实的过期状态；
            ' 最新有效期仍早于检测结束日的，设备在检测时确实已过期；
            ' 计量系统没有返回校准日期的，无法确认，同样不替换。三种情况都保留原值并阻断。
            If Not EvaluateValidityAtTestDate( _
                CBool(result("CalibrationDateAvailable")), result("CalibrationDate"), _
                newExpiryDate, testEndDates, gateStatus, gateDetail, _
                BuildPriorBasisEntry(ws, valueCell, expiryDate, result)) Then
                result("WriteStatus") = gateStatus
                result("StatusDetail") = gateDetail
                result("Blocking") = True
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            ' ---- 日期不同且检测当日有效——尝试写回 ----
            ' 有效期为公式时同样替换为计量系统日期：公式算出的是旧有效期，保留公式会让
            ' 已查到并通过检测当日核验的新日期无法落地。原公式登记到更新记录备查。
            If Left$(valueCell.Formula, 1) = "=" Then
                result("OriginalFormula") = CStr(valueCell.Formula)
            End If

            ' 受保护单元格、只读工作簿和写入异常分别登记，不混为一谈
            If Not TryWriteExpiryDate(valueCell, newExpiryDate, writeStatus) Then
                result("WriteStatus") = writeStatus
                If writeStatus = WS_PROTECTED Then
                    result("StatusDetail") = DecodeU("5355,5143,683C,53D7,4FDD,62A4,6216,5DE5,4F5C,7C3F,53EA,8BFB,FF0C,65E0,6CD5,5199,56DE,3002")
                ElseIf writeStatus = WS_ROLLBACK_FAILED Then
                    RegisterRetainedExpiryDate ws, valueCell, deviceInfo, result, newExpiryDate
                    ' 写回单元格时出错，且未能恢复原值，请人工核对该单元格。
                    result("StatusDetail") = DecodeU( _
                        "5199,56DE,5355,5143,683C,65F6,51FA,9519,FF0C,4E14,672A,80FD,6062," & _
                        "590D,539F,503C,FF0C,8BF7,4EBA,5DE5,6838,5BF9,8BE5,5355,5143,683C,3002")
                Else
                    ' 写回出错但已恢复原值：汇总文案可以声称"保留原值"
                    result("OriginalRetained") = True
                    result("StatusDetail") = DecodeU("5199,56DE,5355,5143,683C,65F6,51FA,9519,FF0C,4FDD,7559,539F,503C,3002")
                End If
                result("Blocking") = True
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            ' 写回成功——按单元格实际值重新校验，不复用写回前的结论；
            ' NewDate 只在读回确认后设置，未替换的记录不得显示"旧日期 → 新日期"
            result("WriteStatus") = WS_WRITTEN
            result("StatusDetail") = DecodeU("5DF2,66F4,65B0,65E5,671F,3002")

            If mForcedExpiryWriteFault = FEW_FAULT_READBACK Or _
               Not modEquipmentTableScan.TryGetCalibrationExpiryDateForValidation( _
                ws, headerCell, valueCell, actualExpiryDate) Then
                result("WriteStatus") = WS_WRITE_FAILED
                result("StatusDetail") = DecodeU("5199,56DE,540E,5355,5143,683C,65E5,671F,65E0,6CD5,8BC6,522B,FF0C,4FDD,7559,963B,65AD,3002")
                result("Blocking") = True
                RegisterRetainedExpiryDate ws, valueCell, deviceInfo, result, newExpiryDate
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            result("NewDate") = actualExpiryDate
            RegisterVerifiedDeviceLedger ws, valueCell, deviceInfo, result

            If actualExpiryDate < reportTestEnd Then
                result("Blocking") = True
                result("StatusDetail") = result("StatusDetail") & " " & _
                    DecodeU("65B0,65E5,671F,4ECD,8FC7,671F,FF0C,4FDD,7559,963B,65AD,3002")
            Else
                result("Blocking") = False
                result("StatusDetail") = result("StatusDetail") & " " & _
                    DecodeU("65B0,65E5,671F,5DF2,6709,6548,FF0C,672A,8FC7,671F,3002")
            End If

        Case Else
            ' 未知状态
            result("StatusDetail") = QS_QUERY_FAILED
            result("ErrorMessage") = DecodeU("672A,77E5,67E5,8BE2,72B6,6001,FF1A") & status
            Set ApplyDeviceRefreshResult = result
            Exit Function
    End Select

    Set ApplyDeviceRefreshResult = result
End Function

' 写回失败但可能有经核实的新日期留在单元格：为其保留校准依据，
' 供后续轮次与其他报告按校准区间判定；本轮失败状态与阻断不变。
Private Sub RegisterRetainedExpiryDate( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal deviceInfo As Object, _
    ByVal result As Object, _
    ByVal newExpiryDate As Date)

    Dim currentSerial As Double

    If Not TryReadCellDateSerial(valueCell, currentSerial) Then Exit Sub
    If currentSerial <> CDbl(newExpiryDate) Then Exit Sub

    result("NewDate") = newExpiryDate
    RegisterVerifiedDeviceLedger ws, valueCell, deviceInfo, result
End Sub

' ============ 单元格写回（票据 05） ============

' 尝试写入有效期，显示格式统一为 yyyy-mm-dd（年-月-日）
' 返回 True 表示写入成功；失败时 failStatus 区分受保护/只读与写入异常
Private Function TryWriteExpiryDate( _
    ByVal targetCell As Range, _
    ByVal newExpiryDate As Date, _
    ByRef failStatus As String) As Boolean

    Dim originalFormula As Variant
    Dim originalNumberFormat As String
    Dim needsFormatChange As Boolean
    Dim formatChanged As Boolean
    Dim valueWriteAttempted As Boolean

    On Error GoTo WriteFailed

    failStatus = vbNullString

    ' 只读工作簿不强行写入
    If targetCell.Worksheet.Parent.ReadOnly Then
        failStatus = WS_PROTECTED
        Exit Function
    End If

    ' 受保护工作表中被锁定的单元格不强行写入
    If targetCell.Worksheet.ProtectContents Then
        If targetCell.Locked Then
            failStatus = WS_PROTECTED
            Exit Function
        End If
    End If

    ' 有效期显示格式统一为 yyyy-mm-dd（年-月-日）：
    '   文本格式单元格写标准 yyyy-mm-dd 字符串，避免受区域设置影响产生非标准日期格式；
    '   其余单元格写日期值后把 NumberFormat 统一为 yyyy-mm-dd，不随单元格既有格式
    '   （如 yyyy/m/d）产生第二种显示。日期值本身不变，只改显示格式。
    originalFormula = targetCell.Formula
    originalNumberFormat = CStr(targetCell.NumberFormat)
    needsFormatChange = (originalNumberFormat <> "@" And _
        originalNumberFormat <> EXPIRY_NUMBER_FORMAT)

    ' 单元格未锁定时，工作表保护仍可能禁止改格式；此时按受保护处理，不进入写入。
    ' UserInterfaceOnly 保护（ProtectionMode）只限制界面操作，宏仍可改格式。
    If needsFormatChange And targetCell.Worksheet.ProtectContents Then
        If Not targetCell.Worksheet.ProtectionMode And _
           Not targetCell.Worksheet.Protection.AllowFormattingCells Then
            failStatus = WS_PROTECTED
            Exit Function
        End If
    End If

    If originalNumberFormat = "@" Then
        valueWriteAttempted = True
        targetCell.Value = Format$(newExpiryDate, EXPIRY_NUMBER_FORMAT)
        RaiseForcedExpiryWriteFault
    Else
        ' 先改格式再写值：改格式失败时旧值或旧公式仍原样保留
        If needsFormatChange Then
            targetCell.NumberFormat = EXPIRY_NUMBER_FORMAT
            formatChanged = True
        End If
        valueWriteAttempted = True
        targetCell.Value = newExpiryDate
        RaiseForcedExpiryWriteFault
    End If

    TryWriteExpiryDate = True
    Exit Function

WriteFailed:
    failStatus = WS_WRITE_FAILED
    ' 先退出错误处理状态再回滚：处理状态中再出错会直接抛给调用方，中断整个区段的设备刷新
    Resume RollbackChanges

RollbackChanges:
    ' 只回滚已生效的改动；回滚本身出错时登记为独立状态，只归这一台设备，
    ' 不能误报"原值已保留"
    On Error Resume Next
    If valueWriteAttempted Then
        If CStr(targetCell.Formula) <> CStr(originalFormula) Then
            If mForcedExpiryWriteFault = FEW_FAULT_NO_RESTORE Then
                Err.Raise vbObjectError + 3102
            Else
                targetCell.Formula = originalFormula
            End If
        End If
        If mForcedExpiryWriteFault = FEW_FAULT_ROLLBACK_RESTORED Then Err.Raise vbObjectError + 3102
        If Err.Number <> 0 Then failStatus = WS_ROLLBACK_FAILED
        Err.Clear
    End If
    If formatChanged Then
        targetCell.NumberFormat = originalNumberFormat
        If Err.Number <> 0 Then failStatus = WS_ROLLBACK_FAILED
        Err.Clear
    End If
    On Error GoTo 0
    TryWriteExpiryDate = False
End Function

Private Sub RaiseForcedExpiryWriteFault()
    If mForcedExpiryWriteFault >= FEW_FAULT_WRITE And mForcedExpiryWriteFault <= FEW_FAULT_NO_RESTORE Then _
        Err.Raise vbObjectError + 3101, "TryWriteExpiryDate", "forced expiry write fault"
End Sub

' ============ 结果记录（票据 05） ============

' 将设备刷新结果记录到校对结果工作表
Private Function BuildRefreshIssue(ByVal refreshResult As Object) As Object
    Dim issue As Object

    Set issue = CreateObject("Scripting.Dictionary")
    issue.CompareMode = vbTextCompare
    issue("Code") = DecodeU("8BBE,5907,6709,6548,671F,81EA,52A8,66F4,65B0")
    issue("Location") = CStr(refreshResult("CellAddress"))
    issue("Actual") = BuildRefreshActualText(refreshResult)
    issue("Summary") = BuildRefreshSummary(refreshResult)
    issue("QueryTime") = FormatResultDateTime(refreshResult("QueryTime"))

    ' 严重程度沿用校对结果口径：仍需阻断=错误，已更新且有效=通过
    If CBool(refreshResult("Blocking")) Then
        issue("Severity") = 2
    Else
        issue("Severity") = 0
    End If

    Set BuildRefreshIssue = issue
End Function

' 更新记录的"当前内容"列：原日期，以及实际写回后的新日期
Private Function BuildRefreshActualText(ByVal refreshResult As Object) As String
    Dim oldText As String
    Dim newText As String

    oldText = FormatResultDate(refreshResult("OldDate"))
    newText = FormatResultDate(refreshResult("NewDate"))

    If newText = vbNullString Or newText = oldText Then
        BuildRefreshActualText = oldText
    Else
        BuildRefreshActualText = oldText & " " & DecodeU("2192") & " " & newText
    End If
End Function

' 更新记录中的日期一律按 yyyy-mm-dd 登记，不随区域设置变化
Private Function FormatResultDate(ByVal dateValue As Variant) As String
    If IsEmpty(dateValue) Then Exit Function
    If Not IsDate(dateValue) Then
        FormatResultDate = CStr(dateValue)
        Exit Function
    End If
    FormatResultDate = Format$(CDate(dateValue), "yyyy-mm-dd")
End Function

' 查询时间一律按 yyyy-mm-dd hh:nn:ss 登记，不随区域设置变化
Private Function FormatResultDateTime(ByVal dateValue As Variant) As String
    If IsEmpty(dateValue) Then Exit Function
    If Not IsDate(dateValue) Then Exit Function
    FormatResultDateTime = Format$(CDate(dateValue), "yyyy-mm-dd hh:nn:ss")
End Function

' 构建设备刷新摘要文本；末尾统一补登查询时间
Private Function BuildRefreshSummary(ByVal result As Object) As String
    BuildRefreshSummary = BuildRefreshSummaryText(result) & BuildQueryTimeText(result)
End Function

' 更新记录必须写明查询时间：保留原值时要看是哪一次查询失败，
' 写回新日期时要看这个日期取自哪一刻的计量系统数据
Private Function BuildQueryTimeText(ByVal result As Object) As String
    Dim queryTimeText As String

    If Not result.Exists("QueryTime") Then Exit Function

    queryTimeText = FormatResultDateTime(result("QueryTime"))
    If queryTimeText = vbNullString Then Exit Function

    BuildQueryTimeText = " " & DecodeU("67E5,8BE2,65F6,95F4,FF1A") & _
        queryTimeText & DecodeU("3002")
End Function

Private Function BuildRefreshSummaryText(ByVal result As Object) As String
    Dim sb As String
    Dim deviceNum As String

    deviceNum = CStr(result("DeviceNumber"))
    If deviceNum = vbNullString Then
        deviceNum = DecodeU("FF08,672A,77E5,7F16,53F7,FF09")
    End If

    ' 记录顺序：设备、查询编号（仅前缀规则生效时）、计量系统记录（管理编号、仪器名称）、
    ' 数据来源，再按处理结果登记各项日期
    sb = DecodeU("8BBE,5907,FF1A") & deviceNum & "; " & _
        BuildQueryNumberText(result) & _
        BuildMatchedRecordText(result) & _
        DecodeU("6570,636E,6765,6E90,FF1A") & _
        BuildAdapterSourceDescription(result) & "; "
    ' 共享记录单：已由其他报告写回的单元格，写明是谁更新的、从什么改成什么
    If result.Exists("SharedUpdateNote") Then
        If Len(CStr(result("SharedUpdateNote"))) > 0 Then
            sb = sb & CStr(result("SharedUpdateNote")) & "; "
        End If
    End If

    If CBool(result("TimedOut")) Then
        sb = sb & DecodeU("6574,8F6E,67E5,8BE2,9884,7B97,FF08") & _
            CStr(modQueryAdapter.GetRoundTotalBudgetMs()) & DecodeU("006D,0073,FF09,8017,5C3D,FF0C,672A,5B8C,6210,67E5,8BE2,3002,4FDD,7559,539F,503C,5E76,963B,65AD,3002")
        BuildRefreshSummaryText = sb
        Exit Function
    End If

    Select Case CStr(result("WriteStatus"))
        Case WS_WRITTEN
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5904,7406,FF1A,81EA,52A8,66F4,65B0,3002")
            ' 原单元格为公式（…），已替换为日期值。
            If result.Exists("OriginalFormula") Then
                sb = sb & DecodeU("539F,5355,5143,683C,4E3A,516C,5F0F,FF08") & _
                    CStr(result("OriginalFormula")) & _
                    DecodeU("FF09,FF0C,5DF2,66FF,6362,4E3A,65E5,671F,503C,3002")
            End If
            If CBool(result("Blocking")) Then
                sb = sb & DecodeU("65B0,65E5,671F,4ECD,8FC7,671F,FF0C,7EE7,7EED,963B,65AD,3002")
            Else
                sb = sb & DecodeU("65B0,65E5,671F,6709,6548,3002")
            End If

        Case WS_SAME_DATE
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5904,7406,FF1A,65E5,671F,76F8,540C,FF0C,672A,66F4,65B0,3002")
            If CBool(result("Blocking")) Then
                sb = sb & DecodeU("4ECD,8FC7,671F,FF0C,963B,65AD,3002")
            End If

        Case WS_EXPIRED_AT_TEST, WS_NO_CALIBRATION_DATE
            ' 不替换：写明状态码和原因，原值保留并阻断
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5904,7406,FF1A,4E0D,66FF,6362,3002,72B6,6001,FF1A") & _
                CStr(result("WriteStatus")) & DecodeU("FF08") & _
                CStr(result("StatusDetail")) & DecodeU("FF09,3002,963B,65AD,3002")

        Case WS_SHARED_VALID
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5904,7406,FF1A,4E0D,91CD,590D,5199,56DE,FF1B,5BF9,672C,62A5") & _
                DecodeU("544A,68C0,6D4B,7ED3,675F,65E5,4EA6,6709,6548,FF0C,4E0D,963B") & _
                DecodeU("65AD,3002")

        Case WS_CONTROLLED_REJECTED
            sb = sb & BuildDateContextText(result) & DecodeU( _
                "53D7,63A7,6A21,62DF,67E5,8BE2,7ED3,679C,4E0D,5F97,5199,56DE,FF0C,4FDD,7559,539F,503C,5E76,963B,65AD,3002")

        Case WS_PROTECTED
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5355,5143,683C,53D7,4FDD,62A4,6216,5DE5,4F5C,7C3F,53EA,8BFB") & _
                DecodeU("FF0C,65E0,6CD5,5199,56DE,3002,963B,65AD,3002")

        Case WS_WRITE_FAILED
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5199,56DE,5931,8D25,FF1A") & CStr(result("StatusDetail"))
            ' 只有原值确实还在（写回前就失败并正常回滚）才声称"保留原值"；
            ' 新日期已核实留存、或写回已发生而残留值无法核实时，都不得声称。
            If IsEmpty(result("NewDate")) And Not IsEmpty(result("OriginalRetained")) Then
                sb = sb & DecodeU("4FDD,7559,539F,503C,5E76,963B,65AD,3002")
            Else
                sb = sb & DecodeU("963B,65AD,3002")
            End If

        Case WS_ROLLBACK_FAILED
            ' 写回失败：…阻断。（回滚失败时原值未必保留，不写"保留原值"）
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5199,56DE,5931,8D25,FF1A") & CStr(result("StatusDetail")) & _
                DecodeU("963B,65AD,3002")

        Case Else
            ' 查询阶段即失败
            Select Case CStr(result("StatusDetail"))
                Case QS_NO_NUMBER
                    sb = sb & DecodeU("884C,672A,586B,8BBE,5907,7F16,53F7,FF0C,65E0,6CD5,67E5,8BE2,3002,963B,65AD,3002")
                Case QS_NOT_FOUND
                    sb = sb & DecodeU("7F16,53F7,672A,5728,8BA1,91CF,7CFB,7EDF,4E2D,627E,5230,3002,963B,65AD,3002")
                Case QS_MULTIPLE
                    sb = sb & DecodeU("7F16,53F7,5339,914D,591A,6761,FF0C,65E0,6CD5,786E,5B9A,3002,963B,65AD,3002")
                Case QS_QUERY_FAILED
                    sb = sb & DecodeU("67E5,8BE2,5931,8D25,FF1A") & CStr(result("ErrorMessage")) & _
                        DecodeU("3002,4FDD,7559,539F,503C,5E76,963B,65AD,3002")
                Case QS_NO_VALID_DATE
                    sb = sb & DecodeU("67E5,8BE2,6210,529F,4F46,65E0,6709,6548,65E5,671F,3002,4FDD,7559,539F,503C,5E76,963B,65AD,3002")
                Case QS_PARSE_FAILED
                    sb = sb & DecodeU("54CD,5E94,6570,636E,65E0,6CD5,89E3,6790,3002,963B,65AD,3002")
                Case QS_ADAPTER_NOT_READY
                    sb = sb & DecodeU("9002,914D,5668,672A,5C31,7EEA,FF1A") & CStr(result("ErrorMessage")) & _
                        DecodeU("3002,4FDD,7559,539F,503C,5E76,963B,65AD,3002")
                Case Else
                    sb = sb & CStr(result("StatusDetail")) & DecodeU("3002,4FDD,7559,539F,503C,5E76,963B,65AD,3002")
            End Select
    End Select

    BuildRefreshSummaryText = sb
End Function

' 判定依据各项日期：原有效期、计量系统有效期、最近（或下一次）校准日期、检测结束日期
' 只登记实际取得的项；校准发生在检测结束日之后时标为"下一次校准日期"
Private Function BuildDateContextText(ByVal result As Object) As String
    Dim text As String
    Dim calibrationLabel As String

    text = DecodeU("539F,6709,6548,671F,FF1A") & FormatResultDate(result("OldDate")) & "; "
    If result.Exists("SystemExpiryDate") Then
        If Not IsEmpty(result("SystemExpiryDate")) Then
            text = text & DecodeU("8BA1,91CF,7CFB,7EDF,6709,6548,671F,FF1A") & _
                FormatResultDate(result("SystemExpiryDate")) & "; "
        End If
    End If
    If result.Exists("CalibrationDateAvailable") Then
        If CBool(result("CalibrationDateAvailable")) Then
            calibrationLabel = DecodeU("6700,8FD1,6821,51C6,65E5,671F,FF1A")
            If result.Exists("TestEndDateMin") Then
                If CDate(result("CalibrationDate")) > CDate(result("TestEndDateMin")) Then
                    calibrationLabel = DecodeU("4E0B,4E00,6B21,6821,51C6,65E5,671F,FF1A")
                End If
            ElseIf result.Exists("TestEndDate") Then
                If CDate(result("CalibrationDate")) > CDate(result("TestEndDate")) Then
                    calibrationLabel = DecodeU("4E0B,4E00,6B21,6821,51C6,65E5,671F,FF1A")
                End If
            End If
            text = text & calibrationLabel & _
                FormatResultDate(result("CalibrationDate")) & "; "
        End If
    End If
    If result.Exists("TestEndDate") Then
        If result.Exists("TestEndDateText") Then
            text = text & DecodeU("68C0,6D4B,7ED3,675F,65E5,671F,FF1A") & _
                CStr(result("TestEndDateText")) & "; "
        Else
            text = text & DecodeU("68C0,6D4B,7ED3,675F,65E5,671F,FF1A") & _
                FormatResultDate(result("TestEndDate")) & "; "
        End If
    End If
    BuildDateContextText = text
End Function

' "查询编号：VMJ9GFUB（RDE 车载排放设备，按出厂编号前缀归为同一套）; " 或
' "查询编号：S2101234094000060（微粒计数分析仪，按出厂编号括号前部分查询）; "：
' 只在查询编号与出厂编号不同（前缀规则生效）时出现，留痕说明这次查的不是原编号。
' 说明按两串的关系重新判定，不另存规则标记，台账回放的旧结果也能写出正确说明。
Private Function BuildQueryNumberText(ByVal result As Object) As String
    Dim queryNumber As String

    If Not result.Exists("QueryNumber") Then Exit Function
    queryNumber = CStr(result("QueryNumber"))
    If queryNumber = vbNullString Then Exit Function
    If StrComp(queryNumber, CStr(result("DeviceNumber")), vbBinaryCompare) = 0 Then Exit Function

    If StrComp(ParticleCounterQueryNumber(CStr(result("DeviceNumber"))), queryNumber, _
        vbBinaryCompare) = 0 Then
        BuildQueryNumberText = DecodeU("67E5,8BE2,7F16,53F7,FF1A") & queryNumber & _
            DecodeU("FF08,5FAE,7C92,8BA1,6570,5206,6790,4EEA,FF0C,6309,51FA,5382") & _
            DecodeU("7F16,53F7,62EC,53F7,524D,90E8,5206,67E5,8BE2,FF09") & "; "
        Exit Function
    End If

    BuildQueryNumberText = DecodeU("67E5,8BE2,7F16,53F7,FF1A") & queryNumber & _
        DecodeU("FF08,0052,0044,0045,0020,8F66,8F7D,6392,653E,8BBE,5907,FF0C,6309,51FA,5382") & _
        DecodeU("7F16,53F7,524D,7F00,5F52,4E3A,540C,4E00,5957,FF09") & "; "
End Function

' "管理编号：BZ…; 仪器名称：…; "：只有查询命中且桥接回传了这些字段时才出现
Private Function BuildMatchedRecordText(ByVal result As Object) As String
    Dim text As String

    If result.Exists("MatchedFactoryNumber") Then
        If Len(CStr(result("MatchedFactoryNumber"))) > 0 Then
            text = text & DecodeU("8BA1,91CF,7CFB,7EDF,51FA,5382,7F16,53F7,FF1A") & _
                CStr(result("MatchedFactoryNumber")) & "; "
        End If
    End If
    If result.Exists("ManagementNumber") Then
        If Len(CStr(result("ManagementNumber"))) > 0 Then
            text = text & DecodeU("7BA1,7406,7F16,53F7,FF1A") & _
                CStr(result("ManagementNumber")) & "; "
        End If
    End If
    If result.Exists("DeviceName") Then
        If Len(CStr(result("DeviceName"))) > 0 Then
            text = text & DecodeU("4EEA,5668,540D,79F0,FF1A") & _
                CStr(result("DeviceName")) & "; "
        End If
    End If
    BuildMatchedRecordText = text
End Function

Private Function BuildAdapterSourceDescription(ByVal result As Object) As String
    Dim sourceCode As String

    If result Is Nothing Then Exit Function
    If result.Exists("AdapterSource") Then sourceCode = CStr(result("AdapterSource"))

    If StrComp(sourceCode, "CONTROLLED", vbTextCompare) = 0 Then
        BuildAdapterSourceDescription = DecodeU("53D7,63A7,9002,914D,5668,FF08,4EC5,81EA,6D4B,FF09")
    Else
        BuildAdapterSourceDescription = DecodeU("771F,5B9E,9002,914D,5668")
    End If
End Function

' 截断只由设备末行超出表头下方 DOWN_ROWS 行触发，与右侧列预算无关，诊断串因此
' 不输出 RIGHT_COLS。本条是区段级警告、Location 只到区段，实际边界由扫描侧经
' scanWindowDiagnostic 带上来（表头地址 + 实际窗口末行），与校验路径口径一致。
Private Function BuildScanWindowWarningIssue( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal scanWindowDiagnostic As String) As Object

    Dim issue As Object

    Set issue = CreateObject("Scripting.Dictionary")
    issue.CompareMode = vbTextCompare
    issue("Code") = "CALIBRATION_SCAN_WINDOW_TRUNCATED"
    issue("Location") = ws.Name & "!" & CStr(sectionStartRow) & ":" & CStr(sectionEndRow)
    issue("Actual") = scanWindowDiagnostic
    issue("Severity") = 1
    issue("Summary") = DecodeU( _
        "6709,6548,671F,626B,63CF,7A97,53E3,5DF2,5230,8FBE,4E0A,9650,FF1B,8D85,51FA,8303,56F4,7684,8BBE,5907,4E0D,4F1A,88AB,81EA,52A8,66F4,65B0,FF0C,8BF7,4EBA,5DE5,786E,8BA4,3002")
    issue("QueryTime") = Empty
    Set BuildScanWindowWarningIssue = issue
End Function

Private Function BuildScanTimeoutIssue( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Object

    Dim issue As Object

    Set issue = CreateObject("Scripting.Dictionary")
    issue.CompareMode = vbTextCompare
    issue("Code") = "CALIBRATION_SCAN_TIMEOUT"
    issue("Location") = ws.Name & "!" & CStr(sectionStartRow) & ":" & CStr(sectionEndRow)
    issue("Actual") = "SCAN_BUDGET=" & _
        CStr(modEquipmentTableScan.RECORD_CALIBRATION_SCAN_BUDGET_MS) & "ms"
    issue("Severity") = 2
    issue("Summary") = DecodeU( _
        "8BB0,5F55,5355,6709,6548,671F,626B,63CF,672A,5B8C,6210,FF0C,5DF2,8FBE,5230,672C,8F6E,9884,7B97,4E0A,9650,FF1B,672A,626B,63CF,8303,56F4,4FDD,7559,963B,65AD,3002")
    issue("QueryTime") = Empty
    Set BuildScanTimeoutIssue = issue
End Function

' ============ 工具函数 ============

' 本地化无关的 Unicode 文本解码。实现统一放在 modEmissionReportCore，
' 四个模块共用同一份缓存，解码口径要改也只落一处。
Private Function DecodeU(ByVal hexUnits As String) As String
    DecodeU = modEmissionReportCore.DecodeUnicodeText(hexUnits)
End Function
