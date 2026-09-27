Attribute VB_Name = "modEquipmentTableScan"
Option Explicit
Option Private Module

' 设备表扫描：记录单区段中“哪些单元格是有效期填写、扫描是否完整”的共享规则。
' 设备有效期自动更新（modDeviceExpiryRefresh）与记录单设备校准有效期检查
' （modEmissionReportCore）都调用本模块，二者之间不再互相调用校准规则。
' 本模块对报告核心的依赖仅限通用工具：Unicode 解码、单元格显示文本、记录单标题
' 归一化，以及日期词元抽取（ExtractDatesFromText / TryParseYearMonth）。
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

' datePrecision 的取值：2=只精确到年月（有效期取当月最后一天），3=精确到日。
Private Const EXPIRY_DATE_PRECISION_MONTH As Long = 2
Private Const EXPIRY_DATE_PRECISION_DAY As Long = 3
Private Const EXPIRY_CACHE_REASON_INDEX As Long = 0
Private Const EXPIRY_CACHE_DATE_INDEX As Long = 1

' ---- 本轮扫描起点：整轮共用一个扫描截止时间 ----
Private mScanRoundStartTime As Double
Private mScanRoundStarted As Boolean
' 受控夹具：强制判定扫描预算已耗尽（跨轮保留，由自测显式开关）
Private mForcedScanBudgetExpired As Boolean

' 一轮校对开始时由 modDeviceExpiryRefresh.InitializeDeviceRefreshRound 调用一次，
' 与整轮查询预算同时起算、各自计时。强制耗尽夹具跨轮保留，不在这里清除。
Public Sub InitializeCalibrationScanRound()
    mScanRoundStarted = False
    EnsureScanRoundClock
End Sub

' 扫描预算按“轮”计，不按“趟”计：一轮校对会对每个区段各跑一遍设备刷新扫描和
' 有效期校验扫描，各自重新计时会让总扫描时间随区段数线性放大，预算就形同虚设。
' 与整轮查询预算相互独立：查询预算耗尽时扫描仍须继续，否则同轮已缓存的结果用不上；
' 反过来查询花掉的时间也不算进扫描预算（见 GetCalibrationScanElapsedMs）。
Public Function IsCalibrationScanBudgetExpired() As Boolean
    If mForcedScanBudgetExpired Then
        IsCalibrationScanBudgetExpired = True
        Exit Function
    End If

    IsCalibrationScanBudgetExpired = _
        (GetCalibrationScanElapsedMs() >= RECORD_CALIBRATION_SCAN_BUDGET_MS)
End Function

' 本轮已用的扫描时间（毫秒）：墙钟耗时扣掉花在查询上的那一部分。
' 两者共用一段墙钟时，一次慢查询会把扫描预算一并吃光：扫描随即在第一个单元格
' 就判超时，headerCount 停在 0，于是“没来得及扫到有效期表头”被写成
' “记录单里没有有效期字段”——记录单里明明有那一列，这是假阴性。
Public Function GetCalibrationScanElapsedMs() As Long
    Dim elapsedSec As Double
    Dim scanMs As Double

    EnsureScanRoundClock
    elapsedSec = Timer - mScanRoundStartTime
    If elapsedSec < 0 Then elapsedSec = elapsedSec + 86400# ' 跨午夜

    scanMs = elapsedSec * 1000# - CDbl(modQueryAdapter.GetRoundElapsedMs())
    If scanMs < 0 Then scanMs = 0
    GetCalibrationScanElapsedMs = CLng(scanMs)
End Function

' 受控夹具：把本轮扫描预算强制判为已耗尽，供自测复现“扫描未完成”的结果登记。
' 与自动更新模块的受控夹具同一口径——跨轮保留，由自测显式关闭。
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
                   Not MergedAreaHasHiddenRowsOrColumns(valueCell) Then
                    ' 先保留设备日期，避免“有效期至”等数据文本被当成下一表头。
                    If IsCalibrationExpiryScanCandidate( _
                        ws, headerCell, valueCell) Then
                        lastEquipmentRow = valueCell.Row
                    ElseIf IsCalibrationHeaderText( _
                        NormalizeScanHeaderText(SafeReadCellText(valueCell))) Then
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

' ---- 有效期表头标签 ----
Private Function CalibrationHeaderLabels() As Variant
    CalibrationHeaderLabels = Array( _
        U("6709,6548,671F"), _
        U("6709,6548,65E5,671F"), _
        U("6821,51C6,6709,6548,671F"), _
        U("5230,671F,65E5,671F"), _
        U("6709,6548,5230,671F"))
End Function

' 有效期表头的文本判定，供自动更新的区段扫描与设备表边界判定共用同一口径。
' 本票是纯搬迁，沿用自动更新侧的现有口径（裸“有效期”无条件认作表头、认“有效到期”）；
' 与有效期检查侧口径（报告核心 IsCalibrationValidityHeaderCell）的对齐属于议题 04/05。
Public Function IsCalibrationHeaderText( _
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

    ' 兼容：包含“校准/检定”和“有效/到期”的组合
    If (InStr(1, normalizedHeaderText, U("6821,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, U("68C0,5B9A"), vbTextCompare) > 0) And _
       (InStr(1, normalizedHeaderText, U("6709,6548"), vbTextCompare) > 0 Or _
        InStr(1, normalizedHeaderText, U("5230,671F"), vbTextCompare) > 0) Then
        IsCalibrationHeaderText = True
    End If
End Function

' 表头文本归一化：去空白、全角冒号与逗号转半角，保留换行、不转小写。
' 与报告核心 NormalizeRecordTitleText（去换行、去冒号、转小写）口径不同，
' 本票沿用自动更新侧的现有口径，统一归议题 04/05。
Public Function NormalizeScanHeaderText(ByVal sourceText As String) As String
    Dim result As String
    result = Trim$(sourceText)
    result = Replace(result, " ", vbNullString)
    result = Replace(result, vbTab, vbNullString)
    result = Replace(result, Chr$(160), vbNullString)
    result = Replace(result, ChrW$(&H3000), vbNullString)
    result = Replace(result, ChrW$(&HFF1A), ":")
    result = Replace(result, ChrW$(&HFF0C), ",")
    NormalizeScanHeaderText = result
End Function

' 隐藏判定：合并区内任一行或列隐藏即视为隐藏（看整个合并区）。
' 报告核心的同类判定只看锚点单元格，口径不同，名字也刻意区分；统一归议题 04/05。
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
        If IsEquipmentNameHeaderText(modEmissionReportCore.NormalizeRecordTitleText( _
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

' 有效期检查侧的名称列表头口径（归一化用报告核心 NormalizeRecordTitleText，去换行、
' 去冒号）。自动更新模块 IsDeviceNameHeaderText 标签相同但保留换行，口径对齐归议题 05。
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
