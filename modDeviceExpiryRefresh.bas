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
'   - 有效期识别复用 modEmissionReportCore.TryGetCalibrationExpiryDateForValidation，
'     保持"日期语义 + 同行设备名称 + 最小年份"三重判定，不在本模块另建解析规则。
'   - 受控模拟查询只能由 modQueryAdapter.EnableControlledAdapters 显式开启，
'     任何异常都不得回退到"模拟成功"，否则会把虚构日期写进记录单并解除出具阻断。
'   - 一轮校对调用一次 InitializeDeviceRefreshRound；整轮时间预算在那里启动，
'     区段入口只消费预算，不重置预算。
'   - 出厂编号原样进入更新记录；只有 RDE 记录单区段按 ResolveDeviceQueryNumber 的
'     主机前缀规则得出查询编号并归组，且记录里同时写明出厂编号与查询编号。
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
Private Const WS_FORMULA As String = "FORMULA_NOT_REPLACED"    ' 公式不替换
Private Const WS_PROTECTED As String = "CELL_PROTECTED"        ' 受保护/只读
Private Const WS_WRITE_FAILED As String = "WRITE_FAILED"       ' 写回出错
Private Const WS_NO_WRITE_NEEDED As String = "NO_WRITE_NEEDED" ' 无需写回
Private Const WS_CONTROLLED_REJECTED As String = "CONTROLLED_WRITEBACK_REJECTED"
' 检测当日实际已过期（校准晚于检测结束日，或最新有效期仍早于检测结束日）：不替换
Private Const WS_EXPIRED_AT_TEST As String = "EXPIRED_AT_TEST_DATE"
' 计量系统未返回最近校准日期，无法确认检测当日是否有效：不替换
Private Const WS_NO_CALIBRATION_DATE As String = "CALIBRATION_DATE_UNAVAILABLE"
' 共享记录单：本轮已由其他报告写回，对本报告检测结束日亦有效，不重复写回、不阻断
Private Const WS_SHARED_VALID As String = "SHARED_UPDATE_VALID_AT_TEST"

' 记录单校准有效期扫描窗口的唯一来源；核心校对模块直接引用这些常量。
Public Const RECORD_CALIBRATION_SCAN_DOWN_ROWS As Long = 40
Public Const RECORD_CALIBRATION_SCAN_RIGHT_COLS As Long = 8
Public Const RECORD_CALIBRATION_SCAN_BUDGET_MS As Long = 30000

' ---- 整轮默认时间预算 ----
Public Const DEFAULT_ROUND_BUDGET_MS As Long = 30000

' ---- RDE 记录单区段的类别标识：与 modEmissionReportCore.GetRecordFormCategory 的返回值一致 ----
Public Const RDE_RECORD_FORM_CATEGORY As String = "RDE"

' ---- 本轮扫描起点：整轮共用一个扫描截止时间 ----
Private mScanRoundStartTime As Double
Private mScanRoundStarted As Boolean

' ---- 已检查设备缓存（同轮去重） ----
Private mRoundDeviceCache As Object
' 本轮已写回的单元格：原日期与查询依据，供共享记录单的其他报告按自身试验结束日重新判定
Private mRoundWrittenCells As Object

' ---- 区段表头位置缓存（每轮清空） ----
Private mSectionHeaderCache As Object

' ---- 受控查询计数（每轮清零，供自测验证同轮去重） ----
Private mControlledQueryCount As Long

' 扫描预算按"轮"计，不按"趟"计：一轮校对会对每个区段各跑一遍设备刷新扫描和
' 有效期校验扫描，各自重新计时会让总扫描时间随区段数线性放大，预算就形同虚设。
' 与整轮查询预算相互独立：查询预算耗尽时扫描仍须继续，否则同轮已缓存的结果用不上。
Public Function IsCalibrationScanBudgetExpired() As Boolean
    Dim elapsedSec As Double

    EnsureScanRoundClock
    elapsedSec = Timer - mScanRoundStartTime
    If elapsedSec < 0 Then elapsedSec = elapsedSec + 86400#
    IsCalibrationScanBudgetExpired = _
        (CLng(elapsedSec * 1000) >= RECORD_CALIBRATION_SCAN_BUDGET_MS)
End Function

Private Sub EnsureScanRoundClock()
    If mScanRoundStarted Then Exit Sub
    mScanRoundStartTime = Timer
    mScanRoundStarted = True
End Sub

' ---- 有效期表头标签（与现有匹配） ----
Private Function CalibrationHeaderLabels() As Variant
    CalibrationHeaderLabels = Array( _
        DecodeU("6709,6548,671F"), _
        DecodeU("6709,6548,65E5,671F"), _
        DecodeU("6821,51C6,6709,6548,671F"), _
        DecodeU("5230,671F,65E5,671F"), _
        DecodeU("6709,6548,5230,671F"))
End Function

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

' ---- 设备名称表头判定（与 modEmissionReportCore 的口径一致） ----
Private Function IsDeviceNameHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    If normalizedHeaderText = vbNullString Then Exit Function

    IsDeviceNameHeaderText = _
        (normalizedHeaderText = DecodeU("540D,79F0")) Or _
        (normalizedHeaderText = DecodeU("540D,79F0") & ":") Or _
        (InStr(1, normalizedHeaderText, DecodeU("8BBE,5907,540D,79F0"), vbTextCompare) > 0) Or _
        (InStr(1, normalizedHeaderText, DecodeU("4EEA,5668,540D,79F0"), vbTextCompare) > 0)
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
    mControlledQueryCount = 0
    mScanRoundStarted = False
    EnsureScanRoundClock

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

    ' 调用方漏调 InitializeDeviceRefreshRound 时，仍按默认预算执行，
    ' 否则预算总额为 0 会让所有设备立刻被判为"预算耗尽"
    If Not modQueryAdapter.IsRoundBudgetStarted() Then
        modQueryAdapter.StartRoundBudget DEFAULT_ROUND_BUDGET_MS
    End If
    EnsureScanRoundClock
End Sub

' 主入口：对记录单中指定区段执行设备有效期自动更新
' 包括编号读取、查询、写回、重新校验及结果记录
' 返回是否至少有一个设备需要阻断（仍过期或失败）
' recordFormCategory 为该区段对应报告的记录单类别（GetRecordFormCategory 的返回值）：
' 只有 "RDE" 会启用按出厂编号前缀归组查询的规则，其余类别出厂编号原样送查。
Public Function ExecuteDeviceExpiryRefresh( _
    ByVal recordWs As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportSheetName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    Optional ByVal includeScanDiagnostics As Boolean = True, _
    Optional ByVal recordFormCategory As String = vbNullString) As Collection

    Dim issues As Collection
    Dim expiredDevices As Collection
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

    Set issues = New Collection
    Set ExecuteDeviceExpiryRefresh = issues

    EnsureRoundState

    ' 第一步：收集本节中所有过期设备及编号
    Set expiredDevices = CollectExpiredDevicesInSection( _
        recordWs, sectionStartRow, sectionEndRow, _
        reportSheetName, reportNumber, reportTestEnd, _
        scanWindowTruncated, scanTimedOut)

    ' 校对入口会对同一区段另跑一遍有效期校验扫描并自行登记这两条诊断，
    ' 由调用方关掉这里的登记，避免同一区段出现两条相同的截断/超时结果。
    If includeScanDiagnostics Then
        If scanWindowTruncated Then
            issues.Add BuildScanWindowWarningIssue( _
                recordWs, sectionStartRow, sectionEndRow)
        End If
        If scanTimedOut Then
            issues.Add BuildScanTimeoutIssue( _
                recordWs, sectionStartRow, sectionEndRow)
        End If
    End If

    ' 共享记录单：本轮已被其他报告写回、对本报告已不显示为过期的单元格，
    ' 仍按本报告自身的试验结束日重新判定，不因本轮写回而跳过
    AppendSharedWrittenCellVerdicts issues, recordWs, sectionStartRow, sectionEndRow, _
        reportNumber, reportTestEnd, expiredDevices

    If expiredDevices Is Nothing Then Exit Function
    If expiredDevices.Count = 0 Then Exit Function

    ' 第二步：按查询编号去重，逐台查询（受整轮预算控制）
    ' 查询编号通常就是出厂编号；RDE 区段按主机前缀归组（见 ResolveDeviceQueryNumber），
    ' 同前缀的各行共用一次查询，因此拿到同一有效期。
    For deviceIndex = 1 To expiredDevices.Count
        Set deviceInfo = expiredDevices(deviceIndex)
        deviceNumber = CStr(deviceInfo("DeviceNumber"))
        queryNumber = ResolveDeviceQueryNumber(deviceNumber, recordFormCategory)
        deviceInfo("QueryNumber") = queryNumber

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
                Set queryResult = QueryDeviceExpiry(queryNumber, deviceInfo)
                If queryNumber <> vbNullString And Not queryResult Is Nothing Then
                    mRoundDeviceCache.Add queryNumber, queryResult
                End If
            End If
        End If

        ' 第三步：根据查询结果执行写回和重新校验
        Set refreshResult = ApplyDeviceRefreshResult( _
            recordWs, deviceInfo, queryResult, reportTestEnd)

        If budgetExhausted Then refreshResult("TimedOut") = True

        ' 第四步：生成更新记录，交由校对流程按既有格式登记
        issues.Add BuildRefreshIssue(refreshResult)
    Next deviceIndex
End Function

' ============ 共享记录单：本轮写回登记与其他报告的重新判定 ============

' 检测当日有效性判定（写回门槛与共享单元格重判共用）：
' 校准日期 <= 检测结束日期 <= 有效期 返回 True；否则返回 False 并给出写回状态与原因
Private Function EvaluateValidityAtTestDate( _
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
    EvaluateValidityAtTestDate = True
End Function

Private Function RoundCellKey(ByVal ws As Worksheet, ByVal cell As Range) As String
    RoundCellKey = ws.Parent.Name & "|" & ws.Name & "|" & cell.Address(False, False)
End Function

' 本轮写回登记：共享记录单的同一单元格被一份报告更新后，其他报告从单元格看不到原来的
' 过期日期，因此把原日期与查询依据留在轮次状态里，供其他报告按自身试验结束日重新判定。
' 同轮再次写回同一单元格时，原日期保持首次登记值。
Private Sub RegisterRoundWrittenCell( _
    ByVal ws As Worksheet, _
    ByVal valueCell As Range, _
    ByVal deviceInfo As Object, _
    ByVal result As Object)

    Dim key As String
    Dim entry As Object

    EnsureRoundState
    key = RoundCellKey(ws, valueCell)
    If mRoundWrittenCells.Exists(key) Then
        Set entry = mRoundWrittenCells(key)
    Else
        Set entry = CreateObject("Scripting.Dictionary")
        entry.CompareMode = vbTextCompare
        entry("OriginalDate") = deviceInfo("ExpiryDate")
        mRoundWrittenCells.Add key, entry
    End If
    entry("WrittenDate") = result("NewDate")
    entry("DeviceNumber") = CStr(result("DeviceNumber"))
    If result.Exists("QueryNumber") Then entry("QueryNumber") = CStr(result("QueryNumber"))
    entry("DeviceName") = CStr(result("DeviceName"))
    entry("CellAddress") = CStr(result("CellAddress"))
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
    If result.Exists("ManagementNumber") Then _
        entry("ManagementNumber") = result("ManagementNumber")
    If result.Exists("MatchedFactoryNumber") Then _
        entry("MatchedFactoryNumber") = result("MatchedFactoryNumber")
End Sub

' 本轮已被其他报告写回、对本报告已不显示为过期的单元格，仍按本报告自身试验结束日重新判定；
' 本报告自己刚写回的（同一报告、同一试验结束日）和本报告仍判为过期并正常处理的单元格不重复登记。
' 原日期本来就不早于本报告试验结束日的，设备对本报告本就有效，不登记。
Private Sub AppendSharedWrittenCellVerdicts( _
    ByVal issues As Collection, _
    ByVal recordWs As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByVal expiredDevices As Collection)

    Dim key As Variant
    Dim entry As Object
    Dim processed As Object
    Dim i As Long
    Dim sameReport As Boolean

    If mRoundWrittenCells Is Nothing Then Exit Sub
    If mRoundWrittenCells.Count = 0 Then Exit Sub

    Set processed = CreateObject("Scripting.Dictionary")
    processed.CompareMode = vbTextCompare
    If Not expiredDevices Is Nothing Then
        For i = 1 To expiredDevices.Count
            processed(CStr(expiredDevices(i)("CellAddress"))) = True
        Next i
    End If

    For Each key In mRoundWrittenCells.Keys
        Set entry = mRoundWrittenCells(key)
        If StrComp(CStr(entry("WorkbookName")), recordWs.Parent.Name, vbTextCompare) = 0 And _
           StrComp(CStr(entry("SheetName")), recordWs.Name, vbTextCompare) = 0 Then
            If CLng(entry("Row")) >= sectionStartRow And CLng(entry("Row")) <= sectionEndRow Then
                If Not processed.Exists(CStr(entry("CellAddress"))) Then
                    sameReport = _
                        (StrComp(CStr(entry("ReportNumber")), reportNumber, vbTextCompare) = 0) And _
                        (DateDiff("d", CDate(entry("ReportTestEnd")), reportTestEnd) = 0)
                    If Not sameReport Then
                        If CDate(entry("OriginalDate")) < reportTestEnd Then
                            issues.Add BuildRefreshIssue( _
                                BuildSharedCellVerdict(entry, reportTestEnd))
                        End If
                    End If
                End If
            End If
        End If
    Next key
End Sub

' 共享单元格对本报告的判定结果：结构与 ApplyDeviceRefreshResult 一致，供更新记录登记
Private Function BuildSharedCellVerdict( _
    ByVal entry As Object, _
    ByVal reportTestEnd As Date) As Object

    Dim result As Object
    Dim failStatus As String
    Dim failDetail As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("DeviceNumber") = CStr(entry("DeviceNumber"))
    If entry.Exists("QueryNumber") Then result("QueryNumber") = CStr(entry("QueryNumber"))
    result("DeviceName") = CStr(entry("DeviceName"))
    result("CellAddress") = CStr(entry("CellAddress"))
    result("OldDate") = entry("OriginalDate")
    result("NewDate") = entry("WrittenDate")
    result("ErrorMessage") = vbNullString
    result("StatusDetail") = vbNullString
    result("TimedOut") = False
    result("QueryTime") = entry("QueryTime")
    result("AdapterSource") = entry("AdapterSource")
    If entry.Exists("ManagementNumber") Then _
        result("ManagementNumber") = entry("ManagementNumber")
    If entry.Exists("MatchedFactoryNumber") Then _
        result("MatchedFactoryNumber") = entry("MatchedFactoryNumber")
    result("TestEndDate") = reportTestEnd
    result("SystemExpiryDate") = entry("SystemExpiryDate")
    result("CalibrationDate") = entry("CalibrationDate")
    result("CalibrationDateAvailable") = entry("CalibrationDateAvailable")
    result("SharedUpdateNote") = _
        DecodeU("672C,8F6E,5DF2,7531,62A5,544A,0020") & CStr(entry("ReportNumber")) & _
        DecodeU("0020,66F4,65B0,FF08") & FormatResultDate(entry("OriginalDate")) & " " & _
        DecodeU("2192") & " " & FormatResultDate(entry("WrittenDate")) & DecodeU("FF09")

    If EvaluateValidityAtTestDate( _
        CBool(entry("CalibrationDateAvailable")), entry("CalibrationDate"), _
        CDate(entry("SystemExpiryDate")), reportTestEnd, failStatus, failDetail) Then
        result("WriteStatus") = WS_SHARED_VALID
        result("Blocking") = False
    Else
        result("WriteStatus") = failStatus
        result("StatusDetail") = failDetail
        result("Blocking") = True
    End If
    Set BuildSharedCellVerdict = result
End Function

' ============ 区段表头定位（票据 02） ============

' 解析区段内的设备编号列、设备名称列和有效期表头，按区段缓存，避免逐行全列扫描
' 返回 Dictionary：
'   NumberHeaders / NameHeaders 元素为 Array(表头行, 表头列, 优先级)
'   ExpiryHeaders 元素为 Array(表头行, 起始列, 结束列)，用于切分并排设备表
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

    Set printableRange = GetPrintableSearchRange(ws)
    If Not printableRange Is Nothing Then
        On Error Resume Next
        Set sectionRange = Intersect( _
            printableRange, ws.Rows(CStr(sectionStartRow) & ":" & CStr(sectionEndRow)))
        On Error GoTo 0
    End If

    If Not sectionRange Is Nothing Then
        For Each currentCell In sectionRange.Cells
            If Not IsError(currentCell.Value2) Then
                normalizedText = NormalizeRecordTitleText(SafeReadCellText(currentCell))
                If normalizedText <> vbNullString Then
                    rank = DeviceNumberHeaderRank(normalizedText)
                    If rank > 0 Then
                        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
                            numberHeaders.Add Array( _
                                currentCell.Row, currentCell.Column, rank)
                        End If
                    ElseIf IsDeviceNameHeaderText(normalizedText) Then
                        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
                            nameHeaders.Add Array( _
                                currentCell.Row, currentCell.Column, 1)
                        End If
                    ElseIf IsCalibrationHeaderText(normalizedText) Then
                        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
                            expiryHeaders.Add Array( _
                                currentCell.Row, _
                                MergedFirstColumn(currentCell), _
                                MergedLastColumn(currentCell))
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

    If headers Is Nothing Then Exit Function
    If Not headers.Exists(headerListKey) Then Exit Function
    Set headerList = headers(headerListKey)
    If headerList Is Nothing Then Exit Function

    ResolveAnchorTableColumnBounds headers, anchorHeaderRow, anchorHeaderColumn, _
        leftBound, rightBound

    For i = 1 To headerList.Count
        entry = headerList(i)
        If entry(0) < deviceRow And entry(1) >= leftBound And _
           (rightBound = 0 Or entry(1) <= rightBound) Then

            band = 1
            If anchorHeaderColumn > 0 And entry(0) = anchorHeaderRow Then band = 0

            If bestCol = 0 Or band < bestBand Or _
               (band = bestBand And entry(2) < bestRank) Or _
               (band = bestBand And entry(2) = bestRank And entry(0) > bestRow) Then
                bestBand = band
                bestRank = entry(2)
                bestRow = entry(0)
                bestCol = entry(1)
            End If
        End If
    Next i

    FindHeaderColumnForRow = bestCol
End Function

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
    Dim tableStart As Long

    leftBound = 1
    rightBound = 0
    If headers Is Nothing Then Exit Sub
    If anchorHeaderColumn <= 0 Then Exit Sub
    If Not headers.Exists("ExpiryHeaders") Then Exit Sub

    Set expiryHeaders = headers("ExpiryHeaders")
    If expiryHeaders Is Nothing Then Exit Sub

    ' 锚点自身的合并区域：并排表共用表头行时，合并列区间才是本表有效期列的范围
    anchorFirst = anchorHeaderColumn
    anchorLast = anchorHeaderColumn
    For i = 1 To expiryHeaders.Count
        entry = expiryHeaders(i)
        If entry(0) = anchorHeaderRow And _
           anchorHeaderColumn >= entry(1) And anchorHeaderColumn <= entry(2) Then
            anchorFirst = entry(1)
            anchorLast = entry(2)
            Exit For
        End If
    Next i

    For i = 1 To expiryHeaders.Count
        entry = expiryHeaders(i)
        If entry(0) = anchorHeaderRow Then
            If entry(2) < anchorFirst Then
                ' 左侧另有一张表：本表从两者之间的第一列身份列开始
                tableStart = FirstIdentityHeaderColumnBetween( _
                    headers, anchorHeaderRow, entry(2), anchorFirst)
                If tableStart > leftBound Then leftBound = tableStart
            ElseIf entry(1) > anchorLast Then
                ' 右侧另有一张表：那张表从两者之间的第一列身份列开始，本表到其前一列为止
                tableStart = FirstIdentityHeaderColumnBetween( _
                    headers, anchorHeaderRow, anchorLast, entry(1))
                If tableStart > 0 Then
                    If rightBound = 0 Or tableStart - 1 < rightBound Then
                        rightBound = tableStart - 1
                    End If
                End If
            End If
        End If
    Next i
End Sub

' 取同一表头行上、(lowColumn, highColumn) 开区间内最靠左的身份列
' （设备编号或设备名称）表头列；没有则返回 0
Private Function FirstIdentityHeaderColumnBetween( _
    ByVal headers As Object, _
    ByVal headerRow As Long, _
    ByVal lowColumn As Long, _
    ByVal highColumn As Long) As Long

    Dim result As Long

    result = LeftmostHeaderColumnBetween( _
        headers, "NumberHeaders", headerRow, lowColumn, highColumn, 0)
    result = LeftmostHeaderColumnBetween( _
        headers, "NameHeaders", headerRow, lowColumn, highColumn, result)

    FirstIdentityHeaderColumnBetween = result
End Function

Private Function LeftmostHeaderColumnBetween( _
    ByVal headers As Object, _
    ByVal headerListKey As String, _
    ByVal headerRow As Long, _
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
        If entry(0) = headerRow And entry(1) > lowColumn And entry(1) < highColumn Then
            If LeftmostHeaderColumnBetween = 0 Or _
               entry(1) < LeftmostHeaderColumnBetween Then
                LeftmostHeaderColumnBetween = entry(1)
            End If
        End If
    Next i
End Function

' 合并单元格的起止列；非合并单元格即其自身列
Private Function MergedFirstColumn(ByVal target As Range) As Long
    If target.MergeCells Then
        MergedFirstColumn = target.MergeArea.Column
    Else
        MergedFirstColumn = target.Column
    End If
End Function

Private Function MergedLastColumn(ByVal target As Range) As Long
    If target.MergeCells Then
        MergedLastColumn = target.MergeArea.Column + target.MergeArea.Columns.Count - 1
    Else
        MergedLastColumn = target.Column
    End If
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

    Set headers = ResolveSectionHeaders(ws, sectionStartRow, sectionEndRow)
    If headers Is Nothing Then Exit Function

    numberCol = FindHeaderColumnForRow( _
        headers, "NumberHeaders", deviceRow, anchorHeaderRow, anchorHeaderColumn)
    If numberCol = 0 Then Exit Function

    ReadDeviceNumber = NormalizeDeviceNumberText( _
        ReadDeviceNumberCellText(ws.Cells(deviceRow, numberCol)))
End Function

' 出厂编号只做首尾去空白，不剥离部件后缀、不截取前缀、不转数字：
'   "51527065/0221" 斜杠是编号的一部分；"12100051-2" 是独立设备。
' 读到的出厂编号原样进入更新记录。RDE 车载排放设备按主机前缀查询是独立的业务规则，
' 由 ResolveDeviceQueryNumber 另行得出查询编号并在记录中留痕，不在这里改写出厂编号。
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
Private Function ResolveDeviceQueryNumber( _
    ByVal deviceNumber As String, _
    ByVal recordFormCategory As String) As String

    Dim firstSegment As String
    Dim dashPos As Long
    Dim prefixText As String

    ResolveDeviceQueryNumber = deviceNumber
    If deviceNumber = vbNullString Then Exit Function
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
'   文本单元格原样；数字单元格若用全零格式（如 0000000000）显示前导零，按该格式补零后取文本，
'   其余数字按 Value2 转文本。前导零是出厂编号的一部分，丢了就查不到。
Private Function ReadDeviceNumberCellText(ByVal cell As Range) As String
    Dim shownText As String

    If cell Is Nothing Then Exit Function
    If IsError(cell.Value2) Then Exit Function
    Select Case VarType(cell.Value2)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal
            ' 不用 .Text：列宽不够时 .Text 只会给出 ####；按同一格式自行补零
            If IsZeroPaddingNumberFormat(CStr(cell.NumberFormat)) Then
                shownText = TrimDeviceNumberText( _
                    Format$(cell.Value2, Trim$(CStr(cell.NumberFormat))))
                If Len(shownText) > 0 Then
                    ReadDeviceNumberCellText = shownText
                    Exit Function
                End If
            End If
    End Select
    ReadDeviceNumberCellText = TrimDeviceNumberText(CStr(cell.Value2))
End Function

' 全零数字格式（"00"、"0000000000"）：只用来给数字补前导零
Private Function IsZeroPaddingNumberFormat(ByVal formatText As String) As Boolean
    Dim i As Long

    formatText = Trim$(formatText)
    If Len(formatText) < 2 Then Exit Function
    For i = 1 To Len(formatText)
        If Mid$(formatText, i, 1) <> "0" Then Exit Function
    Next i
    IsZeroPaddingNumberFormat = True
End Function

' 读取设备行中的设备名称（仅用于结果展示，不参与查询）
Private Function ReadDeviceNameAtRow( _
    ByVal ws As Worksheet, _
    ByVal deviceRow As Long, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal anchorHeaderRow As Long, _
    ByVal anchorHeaderColumn As Long) As String

    Dim headers As Object
    Dim nameCol As Long

    Set headers = ResolveSectionHeaders(ws, sectionStartRow, sectionEndRow)
    If headers Is Nothing Then Exit Function

    nameCol = FindHeaderColumnForRow( _
        headers, "NameHeaders", deviceRow, anchorHeaderRow, anchorHeaderColumn)
    If nameCol = 0 Then Exit Function

    ReadDeviceNameAtRow = SafeReadCellText(ws.Cells(deviceRow, nameCol))
End Function

' ============ 收集过期设备（票据 02/03） ============

' 扫描记录单区段，收集所有过期设备信息
Private Function CollectExpiredDevicesInSection( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByRef scanWindowTruncated As Boolean, _
    ByRef scanTimedOut As Boolean) As Collection

    Dim results As New Collection
    Dim printableRange As Range
    Dim sectionRange As Range
    Dim currentCell As Range
    Dim headerCell As Range
    Dim seenHeaders As Object
    Dim seenDateCells As Object
    Dim headerKey As String

    Set printableRange = GetPrintableSearchRange(ws)
    If printableRange Is Nothing Then
        Set CollectExpiredDevicesInSection = results
        Exit Function
    End If

    On Error Resume Next
    Set sectionRange = Intersect( _
        printableRange, ws.Rows(CStr(sectionStartRow) & ":" & CStr(sectionEndRow)))
    On Error GoTo 0
    If sectionRange Is Nothing Then
        Set CollectExpiredDevicesInSection = results
        Exit Function
    End If

    Set seenHeaders = CreateObject("Scripting.Dictionary")
    seenHeaders.CompareMode = vbTextCompare
    Set seenDateCells = CreateObject("Scripting.Dictionary")
    seenDateCells.CompareMode = vbTextCompare

    For Each currentCell In sectionRange.Cells
        If IsCalibrationScanBudgetExpired() Then
            scanTimedOut = True
            Exit For
        End If

        Set headerCell = currentCell
        If currentCell.MergeCells Then _
            Set headerCell = currentCell.MergeArea.Cells(1, 1)

        headerKey = headerCell.Address(False, False)
        If Not seenHeaders.Exists(headerKey) Then
            seenHeaders.Add headerKey, True

            If Not AreaHasHiddenRowsOrColumns(headerCell) Then
                If IsCalibrationHeaderInSection(ws, headerCell, sectionStartRow, sectionEndRow) Then
                    CollectExpiredFromHeader ws, headerCell, _
                        sectionStartRow, sectionEndRow, _
                        reportName, reportNumber, reportTestEnd, _
                        sectionRange.Column + sectionRange.Columns.Count - 1, _
                        seenDateCells, results, scanWindowTruncated, scanTimedOut
                End If
            End If
        End If
    Next currentCell

    Set CollectExpiredDevicesInSection = results
End Function

' 判断是否是有效期表头
Private Function IsCalibrationHeaderInSection( _
    ByVal ws As Worksheet, _
    ByVal headerCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Boolean

    If IsError(headerCell.Value2) Then Exit Function

    IsCalibrationHeaderInSection = IsCalibrationHeaderText( _
        NormalizeRecordTitleText(CStr(headerCell.Value2)))
End Function

' 有效期表头的文本判定，供区段扫描与并排表切分共用同一口径
Private Function IsCalibrationHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    Dim labels As Variant
    Dim i As Long

    If normalizedHeaderText = vbNullString Then Exit Function

    labels = CalibrationHeaderLabels()
    For i = LBound(labels) To UBound(labels)
        If InStr(1, normalizedHeaderText, CStr(labels(i)), vbTextCompare) > 0 Then
            IsCalibrationHeaderText = True
            Exit Function
        End If
    Next i

    ' 兼容：包含"校准/检定"和"有效"的组合
    If (InStr(1, normalizedHeaderText, DecodeU("6821,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, DecodeU("68C0,5B9A"), vbTextCompare) > 0) And _
       (InStr(1, normalizedHeaderText, DecodeU("6709,6548"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, DecodeU("5230,671F"), vbTextCompare) > 0) Then
        IsCalibrationHeaderText = True
    End If
End Function

' 从有效期表头收集过期设备信息
Private Sub CollectExpiredFromHeader( _
    ByVal ws As Worksheet, _
    ByVal headerCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByVal sectionLastCol As Long, _
    ByRef seenDateCells As Object, _
    ByRef results As Collection, _
    ByRef scanWindowTruncated As Boolean, _
    ByRef scanTimedOut As Boolean)

    Dim firstCol As Long
    Dim lastCol As Long
    Dim scanLastRow As Long
    Dim scanLastCol As Long
    Dim r As Long
    Dim c As Long

    firstCol = headerCell.Column
    lastCol = headerCell.Column
    If headerCell.MergeCells Then
        firstCol = headerCell.MergeArea.Column
        lastCol = headerCell.MergeArea.Column + headerCell.MergeArea.Columns.Count - 1
    End If

    ' 检查表头本身
    CollectExpiredFromCell ws, headerCell, headerCell, sectionStartRow, sectionEndRow, _
        reportName, reportNumber, reportTestEnd, seenDateCells, results

    ' 向右扫描
    scanLastCol = lastCol + RECORD_CALIBRATION_SCAN_RIGHT_COLS
    If scanLastCol > ws.Columns.Count Then scanLastCol = ws.Columns.Count
    If sectionLastCol > scanLastCol Then scanWindowTruncated = True
    For c = lastCol + 1 To scanLastCol
        If IsCalibrationScanBudgetExpired() Then
            scanTimedOut = True
            Exit Sub
        End If
        CollectExpiredFromCell ws, headerCell, ws.Cells(headerCell.Row, c), _
            sectionStartRow, sectionEndRow, _
            reportName, reportNumber, reportTestEnd, seenDateCells, results
    Next c

    ' 向下扫描
    scanLastRow = headerCell.Row + RECORD_CALIBRATION_SCAN_DOWN_ROWS
    If scanLastRow > sectionEndRow Then scanLastRow = sectionEndRow
    If sectionEndRow > scanLastRow Then scanWindowTruncated = True
    For r = headerCell.Row + 1 To scanLastRow
        For c = firstCol To lastCol
            If IsCalibrationScanBudgetExpired() Then
                scanTimedOut = True
                Exit Sub
            End If
            CollectExpiredFromCell ws, headerCell, ws.Cells(r, c), _
                sectionStartRow, sectionEndRow, _
                reportName, reportNumber, reportTestEnd, seenDateCells, results
        Next c
    Next r
End Sub

' 检查单个单元格是否是过期设备
Private Sub CollectExpiredFromCell( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByRef seenDateCells As Object, _
    ByRef results As Collection)

    Dim valueCell As Range
    Dim cellKey As String
    Dim expiryDate As Date
    Dim deviceName As String
    Dim deviceNumber As String
    Dim deviceInfo As Object

    Set valueCell = candidateCell
    If candidateCell.MergeCells Then _
        Set valueCell = candidateCell.MergeArea.Cells(1, 1)

    cellKey = valueCell.Address(False, False)
    If seenDateCells.Exists(cellKey) Then Exit Sub
    If AreaHasHiddenRowsOrColumns(valueCell) Then Exit Sub
    If IsError(valueCell.Value) Then Exit Sub

    ' 复用现有校对的有效期判定：日期语义 + 同行设备名称 + 最小年份
    ' 普通数字、称重次数和无设备名称的行不会进入本功能
    If Not modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
        ws, expiryHeaderCell, valueCell, expiryDate) Then Exit Sub

    seenDateCells.Add cellKey, True

    ' 过期判断
    If expiryDate < reportTestEnd Then
        ' 以本设备所属的有效期表头为锚点取号，避免并排设备表串列
        deviceName = ReadDeviceNameAtRow(ws, valueCell.Row, _
            sectionStartRow, sectionEndRow, _
            expiryHeaderCell.Row, expiryHeaderCell.Column)
        deviceNumber = ReadDeviceNumber(ws, valueCell.Row, _
            sectionStartRow, sectionEndRow, _
            expiryHeaderCell.Row, expiryHeaderCell.Column)

        Set deviceInfo = CreateObject("Scripting.Dictionary")
        deviceInfo.CompareMode = vbTextCompare
        deviceInfo("DeviceName") = deviceName
        deviceInfo("DeviceNumber") = deviceNumber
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

' 应用设备刷新结果：写回并按单元格实际值重新校验
Private Function ApplyDeviceRefreshResult( _
    ByVal ws As Worksheet, _
    ByVal deviceInfo As Object, _
    ByVal queryResult As Object, _
    ByVal reportTestEnd As Date) As Object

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
    result("TestEndDate") = reportTestEnd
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
            If DateDiff("d", expiryDate, newExpiryDate) = 0 Then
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
                newExpiryDate, reportTestEnd, gateStatus, gateDetail) Then
                result("WriteStatus") = gateStatus
                result("StatusDetail") = gateDetail
                result("Blocking") = True
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            ' ---- 日期不同且检测当日有效——尝试写回 ----
            ' 有效期为公式时保留公式，不追改来源
            If Left$(valueCell.Formula, 1) = "=" Then
                result("WriteStatus") = WS_FORMULA
                result("StatusDetail") = DecodeU("5355,5143,683C,4E3A,516C,5F0F,FF0C,4E0D,66FF,6362,3002")
                result("Blocking") = True
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            ' 受保护单元格、只读工作簿和写入异常分别登记，不混为一谈
            If Not TryWriteExpiryDate(valueCell, newExpiryDate, writeStatus) Then
                result("WriteStatus") = writeStatus
                If writeStatus = WS_PROTECTED Then
                    result("StatusDetail") = DecodeU("5355,5143,683C,53D7,4FDD,62A4,6216,5DE5,4F5C,7C3F,53EA,8BFB,FF0C,65E0,6CD5,5199,56DE,3002")
                Else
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

            If Not modEmissionReportCore.TryGetCalibrationExpiryDateForValidation( _
                ws, headerCell, valueCell, actualExpiryDate) Then
                result("WriteStatus") = WS_WRITE_FAILED
                result("StatusDetail") = DecodeU("5199,56DE,540E,5355,5143,683C,65E5,671F,65E0,6CD5,8BC6,522B,FF0C,4FDD,7559,963B,65AD,3002")
                result("Blocking") = True
                Set ApplyDeviceRefreshResult = result
                Exit Function
            End If

            result("NewDate") = actualExpiryDate
            RegisterRoundWrittenCell ws, valueCell, deviceInfo, result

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

' ============ 单元格写回（票据 05） ============

' 尝试写入有效期，保留单元格原有格式
' 返回 True 表示写入成功；失败时 failStatus 区分受保护/只读与写入异常
Private Function TryWriteExpiryDate( _
    ByVal targetCell As Range, _
    ByVal newExpiryDate As Date, _
    ByRef failStatus As String) As Boolean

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

    ' 直接写日期，由单元格既有格式决定显示，不改写 NumberFormat
    targetCell.Value = newExpiryDate

    TryWriteExpiryDate = True
    Exit Function

WriteFailed:
    failStatus = WS_WRITE_FAILED
    TryWriteExpiryDate = False
End Function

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

    ' 记录顺序：设备、查询编号（仅 RDE 前缀规则生效时）、计量系统记录（管理编号、仪器名称）、
    ' 数据来源，再按处理结果登记各项日期
    sb = DecodeU("8BBE,5907,FF1A") & deviceNum & "; " & _
        BuildQueryNumberText(result) & _
        BuildMatchedRecordText(result) & _
        DecodeU("6570,636E,6765,6E90,FF1A") & _
        BuildAdapterSourceDescription(result) & "; "
    ' 共享记录单：本轮已由其他报告写回的单元格，写明是谁更新的、从什么改成什么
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

        Case WS_FORMULA
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5355,5143,683C,4E3A,516C,5F0F,FF0C,672A,66FF,6362,3002,963B,65AD,3002")

        Case WS_CONTROLLED_REJECTED
            sb = sb & BuildDateContextText(result) & DecodeU( _
                "53D7,63A7,6A21,62DF,67E5,8BE2,7ED3,679C,4E0D,5F97,5199,56DE,FF0C,4FDD,7559,539F,503C,5E76,963B,65AD,3002")

        Case WS_PROTECTED
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5355,5143,683C,53D7,4FDD,62A4,6216,5DE5,4F5C,7C3F,53EA,8BFB") & _
                DecodeU("FF0C,65E0,6CD5,5199,56DE,3002,963B,65AD,3002")

        Case WS_WRITE_FAILED
            sb = sb & BuildDateContextText(result) & _
                DecodeU("5199,56DE,5931,8D25,FF1A") & CStr(result("StatusDetail")) & _
                DecodeU("4FDD,7559,539F,503C,5E76,963B,65AD,3002")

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
            If result.Exists("TestEndDate") Then
                If CDate(result("CalibrationDate")) > CDate(result("TestEndDate")) Then
                    calibrationLabel = DecodeU("4E0B,4E00,6B21,6821,51C6,65E5,671F,FF1A")
                End If
            End If
            text = text & calibrationLabel & _
                FormatResultDate(result("CalibrationDate")) & "; "
        End If
    End If
    If result.Exists("TestEndDate") Then
        text = text & DecodeU("68C0,6D4B,7ED3,675F,65E5,671F,FF1A") & _
            FormatResultDate(result("TestEndDate")) & "; "
    End If
    BuildDateContextText = text
End Function

' "查询编号：VMJ9GFUB（RDE 车载排放设备，按出厂编号前缀归为同一套）; "：
' 只在查询编号与出厂编号不同（即 RDE 前缀规则生效）时出现，留痕说明这次查的不是原编号
Private Function BuildQueryNumberText(ByVal result As Object) As String
    Dim queryNumber As String

    If Not result.Exists("QueryNumber") Then Exit Function
    queryNumber = CStr(result("QueryNumber"))
    If queryNumber = vbNullString Then Exit Function
    If StrComp(queryNumber, CStr(result("DeviceNumber")), vbBinaryCompare) = 0 Then Exit Function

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

Private Function BuildScanWindowWarningIssue( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Object

    Dim issue As Object

    Set issue = CreateObject("Scripting.Dictionary")
    issue.CompareMode = vbTextCompare
    issue("Code") = "CALIBRATION_SCAN_WINDOW_TRUNCATED"
    issue("Location") = ws.Name & "!" & CStr(sectionStartRow) & ":" & CStr(sectionEndRow)
    issue("Actual") = "DOWN_ROWS=" & CStr(RECORD_CALIBRATION_SCAN_DOWN_ROWS) & _
        "; RIGHT_COLS=" & CStr(RECORD_CALIBRATION_SCAN_RIGHT_COLS)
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
        CStr(RECORD_CALIBRATION_SCAN_BUDGET_MS) & "ms"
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

Private Function SafeReadCellText(ByVal cell As Range) As String
    If cell Is Nothing Then Exit Function
    If IsError(cell.Value2) Then Exit Function
    SafeReadCellText = Trim$(CStr(cell.Value2))
End Function

Private Function NormalizeRecordTitleText(ByVal sourceText As String) As String
    Dim result As String
    result = Trim$(sourceText)
    result = Replace(result, " ", vbNullString)
    result = Replace(result, vbTab, vbNullString)
    result = Replace(result, Chr$(160), vbNullString)
    result = Replace(result, ChrW$(&H3000), vbNullString)
    result = Replace(result, ChrW$(&HFF1A), ":")
    result = Replace(result, ChrW$(&HFF0C), ",")
    NormalizeRecordTitleText = result
End Function

Private Function GetPrintableSearchRange(ByVal ws As Worksheet) As Range
    Dim printAreaText As String
    Dim usedRange As Range

    On Error Resume Next
    printAreaText = Trim$(ws.PageSetup.PrintArea)
    If Len(printAreaText) > 0 Then
        Set GetPrintableSearchRange = ws.Range(printAreaText)
        If Err.Number = 0 Then
            On Error GoTo 0
            Exit Function
        End If
    End If
    Err.Clear
    On Error GoTo 0

    Set usedRange = ws.UsedRange
    If Not usedRange Is Nothing Then
        Set GetPrintableSearchRange = usedRange
    End If
End Function

Private Function AreaHasHiddenRowsOrColumns(ByVal target As Range) As Boolean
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
