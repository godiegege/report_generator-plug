Attribute VB_Name = "modEquipmentTableScan"
Option Explicit
Option Private Module

' 设备表扫描：记录单区段中“哪些单元格是有效期填写、扫描是否完整”的共享规则。
' 设备有效期自动更新（modDeviceExpiryRefresh）与记录单设备校准有效期检查
' （modEmissionReportCore）都调用本模块，二者之间不再互相调用校准规则。
' 两者都只消费区段扫描结果（ScanRecordSectionValidityCandidates，议题 04/05），
' 对同一区段认出同一批有效期单元格。
' 本模块对报告核心的依赖仅限与校准无关的通用工具：Unicode 解码、单元格显示文本，
' 以及日期词元抽取（ExtractDatesFromText / TryParseYearMonth）。有效期检查侧的表头
' 文本归一化（NormalizeValidityHeaderText）自议题 04 起由本模块私有实现，不再回调
' 报告核心；报告核心的 NormalizeRecordTitleText 只服务记录单标题匹配等非校准用途。
' Option Private Module：Public 过程只在本工程内可见，不出现在“宏”对话框里，
' 也不会成为工作表公式可调用的函数——强制预算耗尽夹具尤其不能被用户误运行。

' 记录单校准有效期扫描窗口与扫描预算的唯一来源。
Public Const RECORD_CALIBRATION_SCAN_DOWN_ROWS As Long = 40
Public Const RECORD_CALIBRATION_SCAN_RIGHT_COLS As Long = 8
Public Const RECORD_CALIBRATION_SCAN_BUDGET_MS As Long = 30000

' 有效期年份窗。越界年份（如 9999-08-19）是合法日期且远在未来，解析成功就会让设备
' 被判为“在有效期内”，校准有效期检查被静默绕过；这类值也永远不算“已过期”，设备
' 有效期自动更新同样不会触发，等于彻底静默。上界只挡“有日期语义但年份不可信”这一类，
' 与“仅解析具有明确日期语义的有效期值”（记录单设备校准有效期检查）不冲突。
' 年份窗只有 IsYearInProofWindow 一份实现，由各调用方在“已拿到日期”的那一刻施加。
' 报告核心的 PROOF_MIN_YEAR 是报告日期字段的合理性下限，与本窗口是两回事。
Public Const CALIBRATION_EXPIRY_MIN_YEAR As Long = 2000
Public Const CALIBRATION_EXPIRY_MAX_YEAR As Long = 2099

' 有效期拒绝原因。各条 False 出口语义不同：“压根不是在写日期”“在写日期但写错了”
' “行内无设备名（本就不参与判断）”“解析成功但年份越窗”必须区分，扫描侧登记疑似
' 日期时按原因分桶，提示文案才能对每一类值都为真。
' 用 Long 常量而不是 Public Enum：审查门禁用 VBComponents.AddFromString 动态装载模块，
' 别的模块里出现“以本模块 Public Enum 为类型的局部变量”时，Excel 进程会在运行该过程
' 时直接崩溃（2026-09-19 实测，Application.Run 返回 0x800706BE）。
Public Const EXPIRY_REJECT_NONE As Long = 0
Public Const EXPIRY_REJECT_INVALID_INPUT As Long = 1      ' 对象为 Nothing / IsError
Public Const EXPIRY_REJECT_NO_DATE_SEMANTIC As Long = 2   ' 没有命中任何受支持的日期形态
Public Const EXPIRY_REJECT_NO_EQUIPMENT_NAME As Long = 3  ' 行内无设备名，本就不参与判断
Public Const EXPIRY_REJECT_PARSE_FAILED As Long = 4       ' 命中日期形态但月/日/整体非法
Public Const EXPIRY_REJECT_YEAR_OUT_OF_WINDOW As Long = 5 ' 解析成功但年份超出判定窗

' 区段扫描结果的事件类型（议题 04）。供有效期检查按事件分流登记；
' 事件语义见 ScanRecordSectionValidityCandidates 的说明。
Public Const SCAN_EVENT_CANDIDATE As String = "Candidate"
Public Const SCAN_EVENT_WINDOW_TRUNCATED As String = "WindowTruncated"

' datePrecision 的取值：2=只精确到年月（有效期取当月最后一天），3=精确到日。
Private Const EXPIRY_DATE_PRECISION_MONTH As Long = 2
Private Const EXPIRY_DATE_PRECISION_DAY As Long = 3
Private Const EXPIRY_CACHE_REASON_INDEX As Long = 0
Private Const EXPIRY_CACHE_DATE_INDEX As Long = 1

' ---- 本轮扫描计时段状态 ----
' 扫描预算只计花在遍历记录单单元格上的时间，查询耗时、样车读取、结果登记与写回等
' 其他校对操作耗时均不占用它，两者各自计时、互不侵占。
Private mScanElapsedMs As Double
Private mScanSegmentStart As Double
Private mScanSegmentDepth As Long
' 受控夹具：强制判定扫描预算已耗尽（跨轮保留，由自测显式开关）
Private mForcedScanBudgetExpired As Boolean
' 校对轮次内的打印范围缓存（仅在 BeginRoundPrintableRangeCache..EndRoundPrintableRangeCache 期间生效）
Private mRoundPrintableRangeCache As Object

Private Type ValiditySectionScanState
    Sheet As Worksheet
    SectionEndRow As Long
    SectionLastCol As Long
    PrintableRange As Range
    Events As Collection
    ReportedCandidates As Object
    ParsedExpiryCache As Object
    TruncationReported As Boolean
    Complete As Boolean
End Type

' 一轮校对开始时由 modDeviceExpiryRefresh.InitializeDeviceRefreshRound 调用一次，
' 与整轮查询预算同时起算、各自计时。强制耗尽夹具跨轮保留，不在这里清除。
Public Sub InitializeCalibrationScanRound()
    mScanElapsedMs = 0#
    mScanSegmentStart = 0#
    mScanSegmentDepth = 0
End Sub

Public Sub BeginRoundPrintableRangeCache()
    Set mRoundPrintableRangeCache = CreateObject("Scripting.Dictionary")
End Sub

Public Sub EndRoundPrintableRangeCache()
    Set mRoundPrintableRangeCache = Nothing
End Sub

' 扫描预算按“轮”计，不按“趟”计：一轮校对会对每个区段各跑一遍设备刷新扫描和
' 有效期校验扫描，各自重新计时会让总扫描时间随区段数线性放大，预算就形同虚设。
' 与整轮查询预算相互独立：查询预算耗尽时扫描仍须继续，否则同轮已缓存的结果用不上；
' 反过来查询花掉的时间以及样车读取、写回等其他校对操作耗时也不算进扫描预算。
Public Function IsCalibrationScanBudgetExpired() As Boolean
    If mForcedScanBudgetExpired Then
        IsCalibrationScanBudgetExpired = True
        Exit Function
    End If

    IsCalibrationScanBudgetExpired = _
        (GetCalibrationScanElapsedMs() >= RECORD_CALIBRATION_SCAN_BUDGET_MS)
End Function

' 本轮已用的扫描时间（毫秒）：仅累计记录单单元格扫描耗时。
Public Function GetCalibrationScanElapsedMs() As Long
    Dim totalMs As Double

    totalMs = mScanElapsedMs
    If mScanSegmentDepth > 0 Then
        totalMs = totalMs + ElapsedMsSince(mScanSegmentStart)
    End If
    If totalMs < 0 Then totalMs = 0
    GetCalibrationScanElapsedMs = CLng(totalMs)
End Function

' 开始扫描计时段，嵌套调用按最外层计时
Public Sub BeginCalibrationScanSegment()
    If mScanSegmentDepth = 0 Then mScanSegmentStart = Timer
    mScanSegmentDepth = mScanSegmentDepth + 1
End Sub

' 结束当前扫描计时段，把耗时累计进整轮扫描预算
Public Sub EndCalibrationScanSegment()
    If mScanSegmentDepth = 0 Then Exit Sub

    mScanSegmentDepth = mScanSegmentDepth - 1
    If mScanSegmentDepth > 0 Then Exit Sub

    mScanElapsedMs = mScanElapsedMs + ElapsedMsSince(mScanSegmentStart)
End Sub

Private Function ElapsedMsSince(ByVal startTick As Double) As Double
    Dim elapsedSec As Double

    elapsedSec = Timer - startTick
    If elapsedSec < 0 Then elapsedSec = elapsedSec + 86400# ' 跨午夜
    ElapsedMsSince = elapsedSec * 1000#
End Function

' 受控夹具：把本轮扫描预算强制判为已耗尽，供自测复现“扫描未完成”的结果登记。
' 与自动更新模块的受控夹具同一口径——跨轮保留，由自测显式关闭。
Public Sub BeginForcedScanBudgetExpiredFixture()
    mForcedScanBudgetExpired = True
End Sub

Public Sub EndForcedScanBudgetExpiredFixture()
    mForcedScanBudgetExpired = False
End Sub

' 两条扫描路径共用设备表边界：下一个同列有效期表头开始新表；其前只有带设备名的
' 有效期/疑似日期填写才延长本表。空白、普通测量值和隐藏行不表示设备遗漏。
' 表头行右侧不属于设备数据行，所以打印区更宽本身不构成扫描截断。
' 能开新表的只有同行左侧带名称列的表头：没有名称列的“有效期”文本（如附注
' “有效期见附页”）下方取不到设备名、本就不参与校准判断，把它当成新表只会把
' 上一张表提前截断、静默漏掉其后的设备。
' 越界检查同样计入扫描预算；未检查完只能报扫描超时，不能推断没有遗漏。
Public Sub ResolveCalibrationScanWindow( _
    ByVal ws As Worksheet, ByVal headerCell As Range, _
    ByVal sectionEndRow As Long, ByVal sectionLastCol As Long, _
    ByRef scanLastRow As Long, ByRef scanLastCol As Long, _
    ByRef windowTruncated As Boolean, ByRef scanTimedOut As Boolean, _
    Optional ByVal printableRange As Range = Nothing)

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
    If printableRange Is Nothing Then Set printableRange = GetSectionPrintableRange(ws)
    If printableRange Is Nothing Then Exit Sub

    BeginCalibrationScanSegment
    On Error GoTo WindowFailed

    For r = headerCell.Row + 1 To sectionEndRow
        For c = firstCol To lastCol
            If IsCalibrationScanBudgetExpired() Then
                scanTimedOut = True
                EndCalibrationScanSegment
                Exit Sub
            End If
            Set valueCell = ws.Cells(r, c)
            If valueCell.MergeCells Then Set valueCell = valueCell.MergeArea.Cells(1, 1)
            cellKey = valueCell.Address(False, False)
            If Not seen.Exists(cellKey) Then
                seen.Add cellKey, True
                If valueCell.Row > headerCell.Row And _
                   Not AnchorHasHiddenRowsOrColumns(valueCell) And _
                   Not Intersect(printableRange, valueCell) Is Nothing Then
                    ' 先保留设备日期，避免“有效期至”等数据文本被当成下一表头。
                    If IsCalibrationExpiryScanCandidate( _
                        ws, headerCell, valueCell) Then
                        lastEquipmentRow = valueCell.Row
                    ElseIf IsNextTableHeaderText( _
                        NormalizeLayoutHeaderText(SafeReadCellText(valueCell))) Then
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
    EndCalibrationScanSegment
    Exit Sub

WindowFailed:
    EndCalibrationScanSegment
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

' ---- 设备表边界的“下一张表”标签（不是有效期表头识别口径）----
Private Function NextTableHeaderLabels() As Variant
    NextTableHeaderLabels = Array( _
        U("6709,6548,671F"), _
        U("6709,6548,65E5,671F"), _
        U("6821,51C6,6709,6548,671F"), _
        U("5230,671F,65E5,671F"), _
        U("6709,6548,5230,671F"))
End Function

' 设备表边界的“下一张表”文本判定，只由 ResolveCalibrationScanWindow 使用，且须配合
' 同行左侧名称列（CalibrationHeaderHasNameColumn）才开新表。它不是有效期表头识别：
' 区段扫描认哪些表头，唯一口径是 IsCalibrationValidityHeaderCell（议题 05 起自动更新
' 也不再用本函数认表头）。窗口是两条路径共用的实现，规格说明要求其语义不变，因此保留
' 原口径。议题 06 起以“下一张表”命名，免得与有效期表头识别混淆。
Public Function IsNextTableHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    Dim labels As Variant
    Dim i As Long

    If normalizedHeaderText = vbNullString Then Exit Function

    labels = NextTableHeaderLabels()
    For i = LBound(labels) To UBound(labels)
        If InStr(1, normalizedHeaderText, CStr(labels(i)), vbTextCompare) > 0 Then
            IsNextTableHeaderText = True
            Exit Function
        End If
    Next i

    ' 兼容：包含“校准/检定”和“有效/到期”的组合
    If (InStr(1, normalizedHeaderText, U("6821,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, U("68C0,5B9A"), vbTextCompare) > 0) And _
       (InStr(1, normalizedHeaderText, U("6709,6548"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, U("5230,671F"), vbTextCompare) > 0) Then
        IsNextTableHeaderText = True
    End If
End Function

' 表头文本归一化：去空白、全角冒号与逗号转半角，保留换行、不转小写。
' 只服务窗口边界的“下一张表”判定与自动更新的设备编号列定位（编号读取口径不变）；
' 有效期表头与名称列的识别一律用 NormalizeValidityHeaderText（去换行、去冒号、转小写）。
' 议题 06 起以“版式”命名：它服务的是设备表版式定位，不是区段扫描口径。
Public Function NormalizeLayoutHeaderText(ByVal sourceText As String) As String
    Dim result As String
    result = Trim$(sourceText)
    result = Replace(result, " ", vbNullString)
    result = Replace(result, vbTab, vbNullString)
    result = Replace(result, Chr$(160), vbNullString)
    result = Replace(result, ChrW$(&H00A0), vbNullString)
    result = Replace(result, ChrW$(&H3000), vbNullString)
    result = Replace(result, ChrW$(&HFF1A), ":")
    result = Replace(result, ChrW$(&HFF0C), ",")
    NormalizeLayoutHeaderText = result
End Function

' 隐藏判定：合并区内任一行或列隐藏即视为隐藏（看整个合并区）。
' 只服务窗口边界与自动更新的设备编号/名称列定位；区段扫描（两条路径共用）判隐藏只看
' 锚点，见 AnchorHasHiddenRowsOrColumns，名字刻意区分。
Public Function MergedAreaHasHiddenRowsOrColumns(ByVal target As Range) As Boolean
    Dim cell As Range

    If target Is Nothing Then
        MergedAreaHasHiddenRowsOrColumns = True
        Exit Function
    End If

    If target.MergeCells Then
        For Each cell In target.MergeArea.Cells
            If cell.EntireRow.Hidden Or cell.EntireColumn.Hidden Then
                MergedAreaHasHiddenRowsOrColumns = True
                Exit Function
            End If
        Next cell
    Else
        If target.EntireRow.Hidden Or target.EntireColumn.Hidden Then
            MergedAreaHasHiddenRowsOrColumns = True
        End If
    End If
End Function

' 合并单元格的起止列；非合并单元格即其自身列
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

' 读取单元格存储值文本（Value2）；错误值与 Nothing 返回空串。
Public Function SafeReadCellText(ByVal cell As Range) As String
    If cell Is Nothing Then Exit Function
    If IsError(cell.Value2) Then Exit Function
    SafeReadCellText = Trim$(CStr(cell.Value2))
End Function

' 边界查找必须保留写错或年份越窗的设备日期，不能只把成功解析的日期视作数据行。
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
            (reason = EXPIRY_REJECT_PARSE_FAILED Or _
             reason = EXPIRY_REJECT_YEAR_OUT_OF_WINDOW)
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

' 单元格有效期判定。判定顺序：无日期语义 → 设备名 → 解析失败/年份越窗。
' 值只解析一次，原因直接取自 ClassifyCalibrationExpiryCell，不“先问有没有日期语义、
' 再重新解析一遍”。设备名是记录单设备校准有效期检查的独立条件，必须早于“在写日期
' 但写错了”判定：同一无设备名行填 2026-13-45 与填 9999-08-19 都不参与校准判断，
' 可见性必须一致；否则会一个出提示行、一个静默。
' 原因经 Optional 出参返回：不关心原因的调用者省略该出参即可。
Public Function TryGetCalibrationExpiryDateForValidationCached( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByRef expiryDate As Date, _
    ByRef rejectReason As Long, _
    ByVal parsedExpiryCache As Object) As Boolean

    Dim valueCell As Range

    rejectReason = EXPIRY_REJECT_NONE

    If ws Is Nothing Then
        rejectReason = EXPIRY_REJECT_INVALID_INPUT
        Exit Function
    End If
    If expiryHeaderCell Is Nothing Then
        rejectReason = EXPIRY_REJECT_INVALID_INPUT
        Exit Function
    End If
    If candidateCell Is Nothing Then
        rejectReason = EXPIRY_REJECT_INVALID_INPUT
        Exit Function
    End If

    Set valueCell = candidateCell
    If valueCell.MergeCells Then Set valueCell = valueCell.MergeArea.Cells(1, 1)
    If IsError(valueCell.Value2) Then
        rejectReason = EXPIRY_REJECT_INVALID_INPUT
        Exit Function
    End If

    rejectReason = ClassifyCalibrationExpiryCellCached( _
        valueCell, expiryDate, parsedExpiryCache)

    ' 没有日期语义的值（普通数字、称重次数、普通文本）本就不参与校准判断，静默返回。
    If rejectReason = EXPIRY_REJECT_NO_DATE_SEMANTIC Then Exit Function

    If Not CalibrationExpiryRowHasEquipmentName( _
        ws, expiryHeaderCell, valueCell) Then
        rejectReason = EXPIRY_REJECT_NO_EQUIPMENT_NAME
        Exit Function
    End If

    ' 剩下的两类都返回 False，但原因不同：调用方据此把“解析失败”与“年份越窗”分流成
    ' 两种文案。expiryDate 只在 NONE / YEAR_OUT_OF_WINDOW 下有效，解析失败本就没有日期。
    If rejectReason <> EXPIRY_REJECT_NONE Then Exit Function

    TryGetCalibrationExpiryDateForValidationCached = True
End Function

' 自测用：把拒绝原因以稳定名字返回，跨模块断言不依赖原因的数值。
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

' 拒绝原因的稳定外部名字。断言用名字而不是数值：数值改了断言照样过，名字改了
' 断言立刻红，且失败消息能直接读懂。
Private Function CalibrationExpiryRejectReasonName( _
    ByVal reasonCode As Long) As String

    Select Case reasonCode
        Case EXPIRY_REJECT_NONE
            CalibrationExpiryRejectReasonName = "NONE"
        Case EXPIRY_REJECT_INVALID_INPUT
            CalibrationExpiryRejectReasonName = "INVALID_INPUT"
        Case EXPIRY_REJECT_NO_DATE_SEMANTIC
            CalibrationExpiryRejectReasonName = "NO_DATE_SEMANTIC"
        Case EXPIRY_REJECT_NO_EQUIPMENT_NAME
            CalibrationExpiryRejectReasonName = "NO_EQUIPMENT_NAME"
        Case EXPIRY_REJECT_PARSE_FAILED
            CalibrationExpiryRejectReasonName = "PARSE_FAILED"
        Case EXPIRY_REJECT_YEAR_OUT_OF_WINDOW
            CalibrationExpiryRejectReasonName = "YEAR_OUT_OF_WINDOW"
        Case Else
            CalibrationExpiryRejectReasonName = "UNKNOWN_" & CStr(CLng(reasonCode))
    End Select
End Function

' 同一记录单区段可能有多个有效期表头，扫描窗会重叠。设备名判定依赖当前表头，不能缓存；
' 单元格自身的日期分类只依赖值与格式，可按合并锚点缓存，避免拒绝路径为每个表头重复跑
' 正则。缓存的生命周期由调用方负责（按区段）。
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
        If reasonCode = EXPIRY_REJECT_NONE Or _
           reasonCode = EXPIRY_REJECT_YEAR_OUT_OF_WINDOW Then _
            expiryDate = CDate(cachedValue(EXPIRY_CACHE_DATE_INDEX))
        ClassifyCalibrationExpiryCellCached = reasonCode
        Exit Function
    End If

    reasonCode = ClassifyCalibrationExpiryCell(valueCell, parsedDate)
    If reasonCode = EXPIRY_REJECT_NONE Or reasonCode = EXPIRY_REJECT_YEAR_OUT_OF_WINDOW Then
        expiryDate = parsedDate
        dateSerial = CDbl(parsedDate)
    End If
    parsedExpiryCache.Add cacheKey, Array(CLng(reasonCode), dateSerial)
    ClassifyCalibrationExpiryCellCached = reasonCode
End Function

' 单元格取值分类：把“真实日期序列 / 日期格式的数值 / 文本”三条取值路径收成一个
' 拒绝原因，并在取到日期时填好 expiryDate（年月精度按既有有效期语义取月末）。
' 返回 YEAR_OUT_OF_WINDOW 时 expiryDate 同样有效——调用方据此分流提示文案。
' 本函数不判设备名：那是独立条件，由调用方按自己的顺序施加。
Private Function ClassifyCalibrationExpiryCell( _
    ByVal valueCell As Range, _
    ByRef expiryDate As Date) As Long

    Dim rawDate As Date
    Dim valueText As String
    Dim textPrecision As Long
    Dim textReason As Long

    ClassifyCalibrationExpiryCell = EXPIRY_REJECT_NO_DATE_SEMANTIC
    If valueCell Is Nothing Then Exit Function
    If IsError(valueCell.Value2) Or IsEmpty(valueCell.Value2) Then Exit Function

    ' 真实日期序列与日期数字格式的数值：Excel 已按日期存值，不走文本形态判定。
    If CalibrationExpiryCellHoldsDateValue(valueCell) Then
        If Not TryParseCalibrationExpiryRawValue(valueCell.Value, rawDate) Then
            ClassifyCalibrationExpiryCell = EXPIRY_REJECT_PARSE_FAILED
            Exit Function
        End If

        expiryDate = rawDate
        If Not IsYearInProofWindow(rawDate) Then
            ClassifyCalibrationExpiryCell = EXPIRY_REJECT_YEAR_OUT_OF_WINDOW
            Exit Function
        End If

        ClassifyCalibrationExpiryCell = EXPIRY_REJECT_NONE
        Exit Function
    End If

    ' 数值但没有日期数字格式（普通数字、称重次数）：维持静默。
    If IsNumeric(valueCell.Value2) Then Exit Function

    valueText = Trim$(CStr(valueCell.Value2))
    If valueText = vbNullString Then Exit Function

    textReason = ClassifyCalibrationExpiryText(valueText, rawDate, textPrecision)
    If textReason = EXPIRY_REJECT_NONE Or textReason = EXPIRY_REJECT_YEAR_OUT_OF_WINDOW Then _
        expiryDate = ApplyCalibrationExpiryPrecision(rawDate, textPrecision)

    ClassifyCalibrationExpiryCell = textReason
End Function

' 单元格是否按“日期”存值：vbDate 变体，或带“年”和“日”的数字格式的数值。
' 后一条沿用既有数值日期口径，覆盖 .Value 未退化成 Date 的自定义日期格式。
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

' 年月精度沿用既有有效期语义：取当月最后一天（2020年9月 → 2020-09-30）。
' 其余精度原样返回。
Private Function ApplyCalibrationExpiryPrecision( _
    ByVal parsedDate As Date, _
    ByVal datePrecision As Long) As Date

    If datePrecision = EXPIRY_DATE_PRECISION_MONTH Then
        ApplyCalibrationExpiryPrecision = _
            DateSerial(Year(parsedDate), Month(parsedDate) + 1, 0)
    Else
        ApplyCalibrationExpiryPrecision = parsedDate
    End If
End Function

' 年份窗判定只有这一份实现，由 ClassifyCalibrationExpiryText、
' ClassifyCalibrationExpiryCell 与 TryParseCalibrationExpiryValue 在各自
' “已拿到日期”的那一刻施加。
Private Function IsYearInProofWindow(ByVal candidate As Date) As Boolean

    IsYearInProofWindow = Year(candidate) >= CALIBRATION_EXPIRY_MIN_YEAR And _
                          Year(candidate) <= CALIBRATION_EXPIRY_MAX_YEAR
End Function

' 有效期表头所在行左侧最近的一个名称列，没有则返回 0。设备名称取有效期列前方同一
' 表头行的“名称/设备名称/仪器名称”列（记录单设备校准有效期检查）——边界判定与设备
' 名称判定必须共用这一套列定位，否则会出现“能当表头、其下却永远取不到设备名”的表。
' 多行表头常把名称列纵向合并，表头行落在合并区的非左上角格上，直接读只会得到空串：
' 先归位到合并区左上角，这类真表在边界判定和设备名判定里才都认得出来。
Private Function FindEquipmentNameHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal searchFromColumn As Long) As Long

    Dim c As Long
    Dim headerCell As Range

    For c = searchFromColumn To 1 Step -1
        Set headerCell = ws.Cells(headerRow, c)
        If headerCell.MergeCells Then Set headerCell = headerCell.MergeArea.Cells(1, 1)
        If IsEquipmentNameHeaderText(NormalizeValidityHeaderText( _
            modEmissionReportCore.ReadCellDisplayText(headerCell))) Then
            FindEquipmentNameHeaderColumn = c
            Exit Function
        End If
    Next c
End Function

' 设备表边界判定：真正的设备表头在同一行左侧必须有名称列。没有名称列的“有效期”
' 文本（如附注“有效期见附页”）即便被当成新表，其下方任何填写也取不到设备名、
' 不会参与校准判断，只会把上一张表提前截断，因此不作为下一张表的开始。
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

    ' 同一表头行可能有多个名称列（如“名称”与“仪器名称”并存）：最近的一列在本行
    ' 为空时继续向左找，保持“任一名称列填了就算有设备名”的原有口径。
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

' 名称列表头口径（归一化用本模块 NormalizeValidityHeaderText，去换行、去冒号）。
' 自动更新读取设备名称、切分并排设备表时经 IsEquipmentNameHeaderRawText（入参为未归一化
' 的单元格文本）共用本口径（议题 05），不再保留一份保留换行的私有副本。
Public Function IsEquipmentNameHeaderRawText(ByVal headerText As String) As Boolean
    IsEquipmentNameHeaderRawText = _
        IsEquipmentNameHeaderText(NormalizeValidityHeaderText(headerText))
End Function

Private Function IsEquipmentNameHeaderText( _
    ByVal normalizedHeaderText As String) As Boolean

    IsEquipmentNameHeaderText = _
        (normalizedHeaderText = NormalizeValidityHeaderText(U("540D,79F0"))) Or _
        (InStr(1, normalizedHeaderText, _
            NormalizeValidityHeaderText(U("8BBE,5907,540D,79F0")), _
            vbTextCompare) > 0) Or _
        (InStr(1, normalizedHeaderText, _
            NormalizeValidityHeaderText(U("4EEA,5668,540D,79F0")), _
            vbTextCompare) > 0)
End Function

' 公共有效期解析器：台账重开复判（modDeviceExpiryRefresh.TryReadCellDateSerial 的
' vbString 分支）直接转发本函数，与扫描侧共用同一套“什么算日期、日期取哪一天”的口径；
' “1-2”“1/2”这类无年份串、以及 46647、2020.09 这类纯数字文本，两侧一律不得获得
' 日期语义。三条 Variant 分支（vbDate、数值序列、文本）都先取原始日期，再由本函数
' 统一施加同一道年份窗，DateSerial(9999,8,19) 与 "9999-08-19" 结论一致。
Public Function TryParseCalibrationExpiryValue( _
    ByVal sourceValue As Variant, _
    ByRef expiryDate As Date) As Boolean

    Dim rawDate As Date

    If Not TryParseCalibrationExpiryRawValue(sourceValue, rawDate) Then Exit Function
    If Not IsYearInProofWindow(rawDate) Then Exit Function

    expiryDate = rawDate
    TryParseCalibrationExpiryValue = True
End Function

' 原始值解析：只回答“这个 Variant 代表哪一天”，不施加年份窗——窗口由调用方在
' 自己需要的那一刻施加，扫描侧才能把“解析成功但年份越窗”和“根本解析不了”分开说。
' 文本分支取分类入口的结果：NONE 与 YEAR_OUT_OF_WINDOW 都算“解析出来了”。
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
    If textReason <> EXPIRY_REJECT_NONE And _
       textReason <> EXPIRY_REJECT_YEAR_OUT_OF_WINDOW Then Exit Function

    parsedDate = ApplyCalibrationExpiryPrecision(textDate, textPrecision)
    TryParseCalibrationExpiryRawValue = True
    Exit Function

InvalidDate:
    TryParseCalibrationExpiryRawValue = False
End Function

' 扫描侧与台账侧共用的文本日期分类入口。返回值口径：
'   NONE               解析成功且年份落在有效期年份窗内；
'   NO_DATE_SEMANTIC   空串、纯数字，或没有命中任何受支持的日期形态；
'   PARSE_FAILED       命中了日期形态，但月、日或整体日期非法
'                      （2026-13-45、2026年13月45日 都归这一类）；
'   YEAR_OUT_OF_WINDOW 日期本身解析成功，只是年份超出判定窗（9999-08-19）。
' parsedDate 只在 NONE 与 YEAR_OUT_OF_WINDOW 下有效；解析失败没有日期可填。
' 同一格在扫描与台账复判两条路径上必须得到同一结论。
' 判定顺序：中文/ISO 正则 → 中文年月 → 数字年月 → 无歧义的“日/月/四位年”。
' 纯数字文本（IsNumeric，如 46647、2020.09、20200917）没有日期语义：扫描侧本来就
' 由数值闸门挡下，这里用同一口径挡下，台账侧才不会比扫描侧放宽。
' “形态命中但没取到日期”靠各解析器的 shapeMatched 出参累积判定。
Private Function ClassifyCalibrationExpiryText( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    ByRef datePrecision As Long) As Long

    Dim datesFound As Collection
    Dim candidateDate As Date
    Dim shapeMatched As Boolean

    datePrecision = 0
    ClassifyCalibrationExpiryText = EXPIRY_REJECT_NO_DATE_SEMANTIC
    If Trim$(sourceText) = vbNullString Then Exit Function
    If IsNumeric(sourceText) Then Exit Function

    Set datesFound = modEmissionReportCore.ExtractDatesFromText(sourceText, shapeMatched)
    If datesFound.Count > 0 Then
        ' 取最后一个匹配（与报告日期链路 TryParseDateValue 取第一个不同，见该函数注释）：
        ' 有效期列同一格里出现多个日期时以最晚一个为准。
        candidateDate = CDate(datesFound(datesFound.Count))
        datePrecision = EXPIRY_DATE_PRECISION_DAY
    ElseIf modEmissionReportCore.TryParseYearMonth( _
        sourceText, candidateDate, shapeMatched, scanPastInvalidMonth:=True) Then
        ' 有效期口径：独立词元月份越界时继续往后找（“2026年13月 2027年5月”取 2027年5月），
        ' 与完整日期路径逐个丢弃非法日期的结论一致。报告日期链路不启用此选项。
        datePrecision = EXPIRY_DATE_PRECISION_MONTH
    ElseIf TryParseNumericYearMonth(sourceText, candidateDate, shapeMatched) Then
        datePrecision = EXPIRY_DATE_PRECISION_MONTH
    ElseIf TryParseUnambiguousTextDate(sourceText, candidateDate, shapeMatched) Then
        datePrecision = EXPIRY_DATE_PRECISION_DAY
    ElseIf shapeMatched Then
        ClassifyCalibrationExpiryText = EXPIRY_REJECT_PARSE_FAILED
        Exit Function
    Else
        Exit Function
    End If

    parsedDate = candidateDate
    If Not IsYearInProofWindow(candidateDate) Then
        ClassifyCalibrationExpiryText = EXPIRY_REJECT_YEAR_OUT_OF_WINDOW
        Exit Function
    End If

    ClassifyCalibrationExpiryText = EXPIRY_REJECT_NONE
End Function

' 无歧义的“日/月/四位年”文本日期（如 9/17/2020、17/9/2020）：只接受月、日位置
' 唯一可判定的写法——两段都 <= 12 时（如 3/4/2020）在 en-US 与 en-GB 会落到不同
' 日期，语义并不明确，一律拒绝。全程不使用 CDate/IsDate 等区域相关解析，同一文本
' 在任何机器上结果一致。年份窗由唯一调用方 ClassifyCalibrationExpiryText 统一收口。
' shapeMatched：只有“月日位置已唯一判定、但组出来的日期非法”（如 31/2/2020）才置
' True——那是在写日期却写错了。歧义写法（3/4/2020）不置 True，按无日期语义维持静默。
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

    ' 月日位置已唯一判定，无论日期本身是否合法，这里都是在写日期。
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

' 数字年月（2020-09、2020/9）与中文“2020年9月”同义：按年月语义返回当月 1 日，
' 由调用方决定取月末还是别的精度。整串锚定，避免把“2020-09-17”这类完整日期
' 或设备编号里的数字段误读成年月；不收“2020.09”——那是纯数字（小数）文本，
' 由 ClassifyCalibrationExpiryText 的 IsNumeric 闸门挡下。
' 该分支不得并进报告核心共用的 TryParseYearMonth：报告日期链路也调用它，并入会
' 连带改变校准基准日口径。
' shapeMatched：整串命中“四位年 + 分隔符 + 月”即置 True，月份越界（2026-13）
' 因此归为“在写日期但月份非法”，而不是静默。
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

' 有效期检查侧的表头文本归一化（议题 04）：去掉大小写、空白、换行与冒号差异，
' 语义与报告核心 NormalizeRecordTitleText 逐字一致。两份刻意各自保留（议题 06 定）：
' 报告核心那份只服务记录单标题匹配等非校准用途，本份是有效期表头识别口径的一部分。
' 任一侧因自身用途调整时不得牵动另一侧，校准代码也不得改回调用报告核心那份。
Private Function NormalizeValidityHeaderText( _
    ByVal valueText As String) As String

    valueText = LCase$(Trim$(valueText))
    valueText = Replace(valueText, " ", vbNullString)
    valueText = Replace(valueText, ChrW$(&H3000), vbNullString)
    valueText = Replace(valueText, ChrW$(&HA0), vbNullString)
    valueText = Replace(valueText, vbCr, vbNullString)
    valueText = Replace(valueText, vbLf, vbNullString)
    valueText = Replace(valueText, vbTab, vbNullString)
    valueText = Replace(valueText, ":", vbNullString)
    valueText = Replace(valueText, U("FF1A"), vbNullString)

    NormalizeValidityHeaderText = valueText
End Function

' ---- 区段扫描结果（议题 04/05）----
'
' 有效期检查与设备有效期自动更新都不再自己遍历区段：本模块回答“这个区段里有哪些
' 有效期候选、各自判定结果、扫描是否完整、窗口是否截断”，调用方只保留自己的业务动作
' （有效期检查：按试验结束日期的过期判定与校对结果登记；自动更新：取已识别日期的
' 过期设备去查询、写回、登记台账）。
' 输入：记录单工作表、区段起止行。返回一个字典：
'   "Complete"    扫描是否完整。扫描预算在任一环节耗尽即为 False，否则为 True；
'   "HeaderCount" 识别到的有效期表头数（含因预算耗尽而中断遍历的那一个）；
'   "Events"      按遍历顺序（表头本身、向右、向下，表头按区段遍历顺序）排列的事件，
'                 候选以值单元格锚点地址为 Collection 键：
'     · SCAN_EVENT_CANDIDATE——一个有效期候选。ValueCell=值单元格（合并区锚点），
'       HeaderCell=所属有效期表头（锚点），RejectReason=EXPIRY_REJECT_* 常量，
'       ExpiryDate 只在 NONE / YEAR_OUT_OF_WINDOW 下有效（与
'       TryGetCalibrationExpiryDateForValidation 的出参口径一致）；
'     · SCAN_EVENT_WINDOW_TRUNCATED——首个扫描窗口截断的诊断。HeaderCell=截断表头
'       （锚点），WindowLastRow=该表头解析出的窗口末行。每区段至多一条，出现时机与
'       既有“窗口截断警告”的登记点一致（该表头右扫之后、下扫之前）。
' 表头本身与向右的填写行号不大于表头行，本就不参与校准判断，不产出候选；窗口内其余
' 候选只包含通过隐藏判定、落在区段与可打印范围内、属于某张设备表窗口的单元格。同一
' 合并区（锚点）在结果中只出现一次，跨表头去重：候选位于该锚点首次得出最终判定的
' 遍历位置，规则见 PutValidityCandidate。四种拒绝原因照实产出候选：其中无日期语义与
' 无设备名称两类按 CONTEXT.md 记录单设备校准有效期检查本就不参与校准判断，是否登记
' 由消费方按口径决定；无效输入（错误值）在过滤阶段已排除，不产出候选。
' 区段遍历、有效期表头识别（含设备上下文判定）、隐藏行列判定与可打印范围都按有效期
' 检查侧的现有语义实现；表头识别原样迁自报告核心 IsCalibrationValidityHeaderCell，
' 出具门槛判定在现有夹具上逐条不变。议题 05 起自动更新也消费本结果，两条路径对同一
' 区段认出同一批有效期单元格。共享窗口边界（ResolveCalibrationScanWindow）的“下一张
' 表”判定仍用 IsNextTableHeaderText + 名称列，窗口语义不变。
' 本过程只读：不写校对结果表、不弹窗、不修改记录单、不发起查询。
' 返回 Nothing 表示区段不可扫描（工作表不可见或无可用打印范围），调用方静默跳过。

Public Function ScanRecordSectionValidityCandidates( _
    ByVal ws As Worksheet, _
    ByVal startRow As Long, _
    ByVal endRow As Long) As Object

    Dim printableRange As Range
    Dim sectionRange As Range
    Dim sectionArea As Range
    Dim headerCell As Range
    Dim seenHeaders As Object
    Dim result As Object
    Dim headerCount As Long
    Dim areaLastCol As Long
    Dim scanState As ValiditySectionScanState

    Set printableRange = GetSectionPrintableRange(ws)
    If printableRange Is Nothing Then Exit Function

    On Error Resume Next
    Set sectionRange = Intersect( _
        printableRange, ws.Rows(CStr(startRow) & ":" & CStr(endRow)))
    On Error GoTo 0
    If sectionRange Is Nothing Then Exit Function
    For Each sectionArea In sectionRange.Areas
        areaLastCol = sectionArea.Column + sectionArea.Columns.Count - 1
        If areaLastCol > scanState.SectionLastCol Then scanState.SectionLastCol = areaLastCol
    Next sectionArea

    BeginCalibrationScanSegment
    On Error GoTo ScanFailed

    Set scanState.Sheet = ws
    scanState.SectionEndRow = endRow
    Set scanState.PrintableRange = printableRange
    Set scanState.Events = New Collection
    Set seenHeaders = CreateObject("Scripting.Dictionary")
    seenHeaders.CompareMode = vbTextCompare
    Set scanState.ReportedCandidates = CreateObject("Scripting.Dictionary")
    scanState.ReportedCandidates.CompareMode = vbTextCompare
    Set scanState.ParsedExpiryCache = CreateObject("Scripting.Dictionary")
    scanState.ParsedExpiryCache.CompareMode = vbTextCompare
    scanState.Complete = True

    ' seenHeaders 已经按合并锚点去重：未合并单元格的 key 与自身地址相同，
    ' 合并区更是收敛到同一个锚点，再按单元格地址去重一次不会改变任何结果。
    If IsCalibrationScanBudgetExpired() Then
        scanState.Complete = False
    Else
        Dim candidateHeaders As Collection
        Dim candidateIndex As Long
        Set candidateHeaders = CollectSectionValidityHeaderAnchors( _
            ws, sectionRange, seenHeaders, scanState.Complete)

        If scanState.Complete And Not candidateHeaders Is Nothing Then
            For candidateIndex = 1 To candidateHeaders.Count
                If IsCalibrationScanBudgetExpired() Then
                    scanState.Complete = False
                    Exit For
                End If

                Set headerCell = candidateHeaders(candidateIndex)
                If Not AnchorHasHiddenRowsOrColumns(headerCell) Then
                    If IsCalibrationValidityHeaderCell( _
                        ws, headerCell, startRow, endRow) Then

                        headerCount = headerCount + 1
                        WalkValiditySectionHeader scanState, headerCell
                        If Not scanState.Complete Then Exit For
                    End If
                End If
            Next candidateIndex
        End If
    End If

    EndCalibrationScanSegment

    Set result = CreateObject("Scripting.Dictionary")
    result.Add "Complete", scanState.Complete
    result.Add "HeaderCount", headerCount
    result.Add "Events", scanState.Events
    Set ScanRecordSectionValidityCandidates = result
    Exit Function

ScanFailed:
    EndCalibrationScanSegment
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

' 批量读取 Value2 数组筛出可能命中有效期表头的锚点，并按 sectionRange.Areas 的逐格遍历顺序去重产出。
' 任何合法有效期表头在 NormalizeValidityHeaderText 后必含"有效"或"到期"，空白与无关数值/文本
' 直接在内存中排除，避免对数万个空白/普通单元格逐一发起 COM Range 调用。
Private Function CollectSectionValidityHeaderAnchors( _
    ByVal ws As Worksheet, _
    ByVal sectionRange As Range, _
    ByVal seenHeaders As Object, _
    ByRef scanComplete As Boolean) As Collection

    Dim results As New Collection
    Dim oneArea As Range
    Dim usedRng As Range
    Dim maxRow As Long
    Dim maxCol As Long
    Dim usedEndRow As Long
    Dim usedEndCol As Long
    Dim readLastRow As Long
    Dim readLastCol As Long
    Dim rawValues As Variant
    Dim r As Long
    Dim c As Long
    Dim cellVal As Variant
    Dim normText As String
    Dim tokenValid As String
    Dim tokenDue As String
    Dim charYou As String
    Dim charDao As String
    Dim rawText As String
    Dim matchRows() As Long
    Dim matchCols() As Long
    Dim matchCount As Long
    Dim matchCap As Long
    Dim i As Long
    Dim j As Long
    Dim anchorCells() As Range
    Dim anchorKeys() As String
    Dim r1() As Long
    Dim r2() As Long
    Dim c1() As Long
    Dim c2() As Long
    Dim fullArea As Range
    Dim ar1 As Long
    Dim ar2 As Long
    Dim ac1 As Long
    Dim ac2 As Long
    Dim hitRow As Long
    Dim hitCol As Long
    Dim hitIdx() As Long
    Dim hitKeys() As Double
    Dim hitCount As Long
    Dim tmpIdx As Long
    Dim tmpKey As Double

    Set CollectSectionValidityHeaderAnchors = results
    If ws Is Nothing Or sectionRange Is Nothing Then Exit Function

    For Each oneArea In sectionRange.Areas
        If oneArea.Row + oneArea.Rows.Count - 1 > maxRow Then
            maxRow = oneArea.Row + oneArea.Rows.Count - 1
        End If
        If oneArea.Column + oneArea.Columns.Count - 1 > maxCol Then
            maxCol = oneArea.Column + oneArea.Columns.Count - 1
        End If
    Next oneArea

    Set usedRng = ws.UsedRange
    If usedRng Is Nothing Then Exit Function
    usedEndRow = usedRng.Row + usedRng.Rows.Count - 1
    usedEndCol = usedRng.Column + usedRng.Columns.Count - 1

    readLastRow = maxRow
    If readLastRow > usedEndRow Then readLastRow = usedEndRow
    readLastCol = maxCol
    If readLastCol > usedEndCol Then readLastCol = usedEndCol
    If readLastRow < 1 Or readLastCol < 1 Then Exit Function

    tokenValid = U("6709,6548")
    tokenDue = U("5230,671F")
    charYou = U("6709")
    charDao = U("5230")
    rawValues = ws.Range(ws.Cells(1, 1), ws.Cells(readLastRow, readLastCol)).Value2

    If readLastRow = 1 And readLastCol = 1 And Not IsArray(rawValues) Then
        If VarType(rawValues) = vbString Then
            rawText = CStr(rawValues)
            If InStr(1, rawText, charYou, vbBinaryCompare) > 0 Or _
               InStr(1, rawText, charDao, vbBinaryCompare) > 0 Then
                normText = NormalizeValidityHeaderText(rawText)
                If normText <> vbNullString Then
                    If InStr(1, normText, tokenValid, vbTextCompare) > 0 Or _
                       InStr(1, normText, tokenDue, vbTextCompare) > 0 Then
                        matchCount = 1
                        ReDim matchRows(1 To 1)
                        ReDim matchCols(1 To 1)
                        matchRows(1) = 1
                        matchCols(1) = 1
                    End If
                End If
            End If
        End If
    ElseIf IsArray(rawValues) Then
        For r = 1 To readLastRow
            If (r And 63) = 0 Then
                If IsCalibrationScanBudgetExpired() Then
                    scanComplete = False
                    Exit Function
                End If
            End If
            For c = 1 To readLastCol
                cellVal = rawValues(r, c)
                If VarType(cellVal) = vbString Then
                    rawText = CStr(cellVal)
                    If InStr(1, rawText, charYou, vbBinaryCompare) > 0 Or _
                       InStr(1, rawText, charDao, vbBinaryCompare) > 0 Then
                        normText = NormalizeValidityHeaderText(rawText)
                        If normText <> vbNullString Then
                            If InStr(1, normText, tokenValid, vbTextCompare) > 0 Or _
                               InStr(1, normText, tokenDue, vbTextCompare) > 0 Then
                                matchCount = matchCount + 1
                                If matchCount > matchCap Then
                                    matchCap = matchCap * 2 + 16
                                    ReDim Preserve matchRows(1 To matchCap)
                                    ReDim Preserve matchCols(1 To matchCap)
                                End If
                                matchRows(matchCount) = r
                                matchCols(matchCount) = c
                            End If
                        End If
                    End If
                End If
            Next c
        Next r
    End If

    If matchCount = 0 Then Exit Function

    ReDim anchorCells(1 To matchCount)
    ReDim anchorKeys(1 To matchCount)
    ReDim r1(1 To matchCount)
    ReDim r2(1 To matchCount)
    ReDim c1(1 To matchCount)
    ReDim c2(1 To matchCount)

    For i = 1 To matchCount
        If IsCalibrationScanBudgetExpired() Then
            scanComplete = False
            Exit Function
        End If
        Set anchorCells(i) = ws.Cells(matchRows(i), matchCols(i))
        If anchorCells(i).MergeCells Then
            Set fullArea = anchorCells(i).MergeArea
            Set anchorCells(i) = fullArea.Cells(1, 1)
            r1(i) = fullArea.Row
            r2(i) = fullArea.Row + fullArea.Rows.Count - 1
            c1(i) = fullArea.Column
            c2(i) = fullArea.Column + fullArea.Columns.Count - 1
        Else
            r1(i) = matchRows(i)
            r2(i) = matchRows(i)
            c1(i) = matchCols(i)
            c2(i) = matchCols(i)
        End If
        anchorKeys(i) = anchorCells(i).Address(False, False)
    Next i

    ReDim hitIdx(1 To matchCount)
    ReDim hitKeys(1 To matchCount)

    For Each oneArea In sectionRange.Areas
        If IsCalibrationScanBudgetExpired() Then
            scanComplete = False
            Exit Function
        End If
        ar1 = oneArea.Row
        ar2 = oneArea.Row + oneArea.Rows.Count - 1
        ac1 = oneArea.Column
        ac2 = oneArea.Column + oneArea.Columns.Count - 1
        hitCount = 0

        For i = 1 To matchCount
            If Not seenHeaders.Exists(anchorKeys(i)) Then
                If r1(i) > ar1 Then hitRow = r1(i) Else hitRow = ar1
                If c1(i) > ac1 Then hitCol = c1(i) Else hitCol = ac1
                If hitRow <= r2(i) And hitRow <= ar2 And _
                   hitCol <= c2(i) And hitCol <= ac2 Then
                    hitCount = hitCount + 1
                    hitIdx(hitCount) = i
                    hitKeys(hitCount) = CDbl(hitRow) * 100000# + CDbl(hitCol)
                End If
            End If
        Next i

        For i = 1 To hitCount - 1
            For j = i + 1 To hitCount
                If hitKeys(j) < hitKeys(i) Then
                    tmpKey = hitKeys(i): hitKeys(i) = hitKeys(j): hitKeys(j) = tmpKey
                    tmpIdx = hitIdx(i): hitIdx(i) = hitIdx(j): hitIdx(j) = tmpIdx
                End If
            Next j
        Next i

        For i = 1 To hitCount
            If Not seenHeaders.Exists(anchorKeys(hitIdx(i))) Then
                seenHeaders.Add anchorKeys(hitIdx(i)), True
                results.Add anchorCells(hitIdx(i))
            End If
        Next i
    Next oneArea
End Function

' 单个有效期表头的窗口内遍历（议题 04 迁自报告核心原有的逐表头遍历）：
' 表头本身与向右的填写行号不大于表头行，本就不参与校准判断，只保留逐格预算检查，使
' 扫描截断时机与现有实现一致；窗口截断诊断的产出点也保持在右扫之后、下扫之前。
' 窗口解析沿用共享实现 ResolveCalibrationScanWindow，语义不变。
Private Sub WalkValiditySectionHeader( _
    ByRef state As ValiditySectionScanState, _
    ByVal expiryHeaderCell As Range)

    Dim firstCol As Long
    Dim lastCol As Long
    Dim scanLastRow As Long
    Dim scanLastCol As Long
    Dim headerWindowTruncated As Boolean
    Dim windowTimedOut As Boolean
    Dim r As Long
    Dim c As Long

    firstCol = expiryHeaderCell.Column
    lastCol = expiryHeaderCell.Column
    If expiryHeaderCell.MergeCells Then
        firstCol = expiryHeaderCell.MergeArea.Column
        lastCol = expiryHeaderCell.MergeArea.Column + _
            expiryHeaderCell.MergeArea.Columns.Count - 1
    End If

    If IsCalibrationScanBudgetExpired() Then
        state.Complete = False
        Exit Sub
    End If

    ResolveCalibrationScanWindow state.Sheet, expiryHeaderCell, _
        state.SectionEndRow, state.SectionLastCol, _
        scanLastRow, scanLastCol, headerWindowTruncated, windowTimedOut, _
        state.PrintableRange
    If windowTimedOut Then
        state.Complete = False
        Exit Sub
    End If

    ' 右扫：表头行右侧窗口内的填写行号不大于表头行，本就不参与校准判断，
    ' 只保留逐格预算检查，维持截断时机与现有实现一致。
    For c = lastCol + 1 To scanLastCol
        If IsCalibrationScanBudgetExpired() Then
            state.Complete = False
            Exit Sub
        End If
    Next c

    If headerWindowTruncated And Not state.TruncationReported Then
        EndCalibrationScanSegment
        state.Events.Add BuildValidityTruncationEvent(expiryHeaderCell, scanLastRow)
        state.TruncationReported = True
        BeginCalibrationScanSegment
    End If

    For r = expiryHeaderCell.Row + 1 To scanLastRow
        For c = firstCol To lastCol
            If IsCalibrationScanBudgetExpired() Then
                state.Complete = False
                Exit Sub
            End If
            AppendValiditySectionCandidate state, expiryHeaderCell, state.Sheet.Cells(r, c)
        Next c
    Next r
End Sub

' 窗口内的一个单元格：按有效期检查侧的现有过滤顺序（隐藏→错误值→行号不大于表头行）
' 过滤后交给共享的单元格判定，每个锚点至多产出一条候选（跨表头去重）。
' 已得出最终判定的锚点直接跳过，与原实现“已识别日期的格跨表头不再重评”一致。
Private Sub AppendValiditySectionCandidate( _
    ByRef state As ValiditySectionScanState, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range)

    Dim valueCell As Range
    Dim anchorKey As String
    Dim expiryDate As Date
    Dim rejectReason As Long

    Set valueCell = candidateCell
    If candidateCell.MergeCells Then _
        Set valueCell = candidateCell.MergeArea.Cells(1, 1)

    anchorKey = valueCell.Address(False, False)
    If state.ReportedCandidates.Exists(anchorKey) Then
        If CLng(state.ReportedCandidates(anchorKey)) <> EXPIRY_REJECT_NO_EQUIPMENT_NAME Then _
            Exit Sub
    End If

    If AnchorHasHiddenRowsOrColumns(valueCell) Then Exit Sub
    If Intersect(state.PrintableRange, valueCell) Is Nothing Then Exit Sub
    If IsError(valueCell.Value) Then Exit Sub
    If valueCell.Row <= expiryHeaderCell.Row Then Exit Sub

    ' 判定成功时 rejectReason 保持 EXPIRY_REJECT_NONE；四种拒绝原因照实产出候选，
    ' 是否登记、如何提示由消费方按口径决定（无日期语义与无设备名称两类不参与校准
    ' 判断，登记侧应维持静默）。
    TryGetCalibrationExpiryDateForValidationCached _
        state.Sheet, expiryHeaderCell, valueCell, expiryDate, rejectReason, _
        state.ParsedExpiryCache
    EndCalibrationScanSegment
    PutValidityCandidate state, anchorKey, valueCell, expiryHeaderCell, rejectReason, expiryDate
    BeginCalibrationScanSegment
End Sub

' 每个锚点至多一条候选，位于它首次得出最终判定的遍历位置。设备名判定依赖所属表头，
' “无设备名称”只是随表头变化的暂定结论；其余判定只取决于单元格自身（解析结果按锚点
' 缓存），一经得出即为最终。暂定候选在后续表头下得出最终判定时撤下、在当前位置重新
' 产出，否则同一锚点不再产出。登记侧由此与原实现逐条一致：已识别日期的格跨表头只计
' 一次，疑似填写按格登记且登记顺序不变，无设备名称的行维持静默。
Private Sub PutValidityCandidate( _
    ByRef state As ValiditySectionScanState, _
    ByVal anchorKey As String, _
    ByVal valueCell As Range, _
    ByVal expiryHeaderCell As Range, _
    ByVal rejectReason As Long, _
    ByVal expiryDate As Date)

    If state.ReportedCandidates.Exists(anchorKey) Then
        If CLng(state.ReportedCandidates(anchorKey)) <> EXPIRY_REJECT_NO_EQUIPMENT_NAME Then _
            Exit Sub
        If rejectReason = EXPIRY_REJECT_NO_EQUIPMENT_NAME Then Exit Sub
        state.Events.Remove anchorKey
        state.ReportedCandidates(anchorKey) = rejectReason
    Else
        state.ReportedCandidates.Add anchorKey, rejectReason
    End If

    state.Events.Add BuildValidityCandidateEvent( _
        valueCell, expiryHeaderCell, rejectReason, expiryDate), anchorKey
End Sub

Private Function BuildValidityCandidateEvent( _
    ByVal valueCell As Range, _
    ByVal expiryHeaderCell As Range, _
    ByVal rejectReason As Long, _
    ByVal expiryDate As Date) As Object

    Dim item As Object
    Set item = CreateObject("Scripting.Dictionary")
    item.Add "Event", SCAN_EVENT_CANDIDATE
    item.Add "ValueCell", valueCell
    item.Add "HeaderCell", expiryHeaderCell
    item.Add "RejectReason", rejectReason
    item.Add "ExpiryDate", expiryDate
    Set BuildValidityCandidateEvent = item
End Function

Private Function BuildValidityTruncationEvent( _
    ByVal expiryHeaderCell As Range, _
    ByVal windowLastRow As Long) As Object

    Dim item As Object
    Set item = CreateObject("Scripting.Dictionary")
    item.Add "Event", SCAN_EVENT_WINDOW_TRUNCATED
    item.Add "HeaderCell", expiryHeaderCell
    item.Add "WindowLastRow", windowLastRow
    Set BuildValidityTruncationEvent = item
End Function

' 窗口截断诊断串（DOWN_ROWS 常量 + 截断表头的实际窗口末行）。有效期检查与自动更新登记
' 同一串，文案只在这里改；截断只由下行上限触发，因此不输出 RIGHT_COLS。
Public Function FormatScanWindowDiagnostic(ByVal windowLastRow As Long) As String
    FormatScanWindowDiagnostic = _
        "DOWN_ROWS=" & CStr(RECORD_CALIBRATION_SCAN_DOWN_ROWS) & _
        "; SCAN_LAST_ROW=" & CStr(windowLastRow)
End Function

' 区段扫描的隐藏判定（取有效期检查侧口径，原报告核心 AreaHasHiddenRowsOrColumns 在
' 校准路径上的用法）：只看单元格（合并区锚点）所在行列是否隐藏，合并表头只隐藏非锚点列
' 时照常识别。议题 05 起自动更新同样消费区段扫描结果，台账复判与并排设备表切分
' 也用这一判定，与扫描结果的取舍一致。与 MergedAreaHasHiddenRowsOrColumns（看整个
' 合并区，只剩窗口边界与设备编号/名称列定位在用）刻意区分。报告核心的
' AreaHasHiddenRowsOrColumns 只服务报告编号、VIN、记录单标题等非校准定位，两份各自
' 保留（议题 06 定）。
Public Function AnchorHasHiddenRowsOrColumns( _
    ByVal anchorCell As Range) As Boolean

    AnchorHasHiddenRowsOrColumns = _
        anchorCell.EntireRow.Hidden Or anchorCell.EntireColumn.Hidden
End Function

' 区段扫描的可打印范围（取有效期检查侧口径，原报告核心 GetPrintableSearchRange →
' GetEffectiveReportOutputRange）：PageSetup.PrintArea，未设置时用 UsedRange；
' 工作表不可见或打印区无效时返回 Nothing，调用方对整个区段静默跳过。
' 自动更新的设备列定位与台账复判取同一范围，不另留私有实现（议题 05）。报告核心的
' GetEffectiveReportOutputRange 服务报告输出、记录单标题与区段边界定位等非校准用途，
' 口径相同但两份各自保留（议题 06 定），校准扫描不得改回调用它。
Public Function GetSectionPrintableRange(ByVal ws As Worksheet) As Range

    Dim printAreaText As String
    Dim outputRange As Range
    Dim cacheKey As String

    If ws Is Nothing Then Exit Function
    If ws.Visible <> xlSheetVisible Then Exit Function

    If Not mRoundPrintableRangeCache Is Nothing Then
        cacheKey = CStr(ObjPtr(ws))
        If mRoundPrintableRangeCache.Exists(cacheKey) Then
            If IsObject(mRoundPrintableRangeCache(cacheKey)) Then
                Set GetSectionPrintableRange = mRoundPrintableRangeCache(cacheKey)
            End If
            Exit Function
        End If
    End If

    On Error GoTo InvalidOutputRange

    printAreaText = Trim$(ws.PageSetup.PrintArea)
    If printAreaText <> vbNullString Then
        Set outputRange = ws.Range(printAreaText)
    End If

    ' 未显式设置 PrintArea 时 Excel 打印 UsedRange，以此作为有效的页面布局输出范围。
    If outputRange Is Nothing Then Set outputRange = ws.UsedRange
    If outputRange Is Nothing Then
        If Not mRoundPrintableRangeCache Is Nothing Then
            mRoundPrintableRangeCache.Add cacheKey, False
        End If
        Exit Function
    End If
    If Not mRoundPrintableRangeCache Is Nothing Then
        mRoundPrintableRangeCache.Add cacheKey, outputRange
    End If
    Set GetSectionPrintableRange = outputRange
    Exit Function

InvalidOutputRange:
    If Not mRoundPrintableRangeCache Is Nothing Then
        If Not mRoundPrintableRangeCache.Exists(cacheKey) Then
            mRoundPrintableRangeCache.Add cacheKey, False
        End If
    End If
    Set GetSectionPrintableRange = Nothing
End Function

' 有效期表头识别（议题 04 原样迁自报告核心 IsCalibrationValidityHeaderCell）：
' 归一化用本模块 NormalizeValidityHeaderText（去换行、去冒号、转小写）；裸“有效期 /
' 有效日期 / 到期日期”必须周边有设备上下文才认作表头。议题 05 起这是有效期表头的唯一
' 识别口径：区段扫描、自动更新切分并排设备表都用它。窗口边界的“下一张表”判定
' （IsNextTableHeaderText + 名称列）是另一回事，见 ResolveCalibrationScanWindow。
Public Function IsCalibrationValidityHeaderCell( _
    ByVal ws As Worksheet, _
    ByVal headerCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Boolean

    Dim headerText As String
    Dim normalizedText As String

    If IsError(headerCell.Value2) Then Exit Function
    headerText = CStr(headerCell.Value2)
    normalizedText = NormalizeValidityHeaderText(headerText)
    If normalizedText = vbNullString Then Exit Function

    If (InStr(1, normalizedText, U("6821,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6548,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("68C0,5B9A"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("8BA1,91CF"), vbTextCompare) > 0) And _
       (InStr(1, normalizedText, U("6709,6548"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("5230,671F"), vbTextCompare) > 0) Then

        IsCalibrationValidityHeaderCell = True
        Exit Function
    End If

    If InStr(1, normalizedText, U("6709,6548,671F"), vbTextCompare) > 0 Or _
       InStr(1, normalizedText, U("6709,6548,65E5,671F"), vbTextCompare) > 0 Or _
       InStr(1, normalizedText, U("5230,671F,65E5,671F"), vbTextCompare) > 0 Then

        IsCalibrationValidityHeaderCell = _
            CalibrationHeaderHasEquipmentContext( _
                ws, headerCell, sectionStartRow, sectionEndRow)
    End If
End Function

Private Function CalibrationHeaderHasEquipmentContext( _
    ByVal ws As Worksheet, _
    ByVal headerCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Boolean

    Dim firstRow As Long
    Dim lastRow As Long
    Dim firstCol As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim contextText As String

    firstRow = headerCell.Row - 2
    If firstRow < sectionStartRow Then firstRow = sectionStartRow
    lastRow = headerCell.Row + 2
    If lastRow > sectionEndRow Then lastRow = sectionEndRow

    firstCol = headerCell.Column - 8
    If firstCol < 1 Then firstCol = 1
    lastCol = headerCell.Column + 8
    If lastCol > ws.Columns.Count Then lastCol = ws.Columns.Count

    For r = firstRow To lastRow
        For c = firstCol To lastCol
            If Not IsError(ws.Cells(r, c).Value2) Then
                contextText = NormalizeValidityHeaderText( _
                    CStr(ws.Cells(r, c).Value2))

                If InStr(1, contextText, U("8BBE,5907"), vbTextCompare) > 0 Or _
                   InStr(1, contextText, U("4EEA,5668"), vbTextCompare) > 0 Or _
                   InStr(1, contextText, U("8BA1,91CF,5668,5177"), vbTextCompare) > 0 Or _
                   InStr(1, contextText, U("6D4B,91CF,8BBE,5907"), vbTextCompare) > 0 Or _
                   InStr(1, contextText, U("8BD5,9A8C,8BBE,5907"), vbTextCompare) > 0 Or _
                   InStr(1, contextText, U("6821,51C6"), vbTextCompare) > 0 Or _
                   InStr(1, contextText, U("68C0,5B9A"), vbTextCompare) > 0 Then

                    CalibrationHeaderHasEquipmentContext = True
                    Exit Function
                End If
            End If
        Next c
    Next r
End Function
