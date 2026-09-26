Attribute VB_Name = "modEmissionReportCore"
Option Explicit
Option Private Module

' V99: two- and three-character report identifiers are treated as intentionally
' excluded from generation (for example, D2, 74 and D33).
' V98: PDF validation removed. PDF export only requires that Excel creates a
' non-empty output file; page-object, page-count and content checks are not run.
' V96 package: safe continuous external-link replacement on top of V95.
' - synchronizes stale A->B mappings before a second source selection;
' - replacement success requires both zero old-source residuals and confirmed new-source presence;
' - after successful validation the mapping baseline is rebased automatically (A->B becomes current B).
' V97：设备校准有效期仅使用关联报告的车辆试验结束日期，不从设备字段或记录单日期回退。
' V94 package: selected-record equipment calibration validity proofreading on top of V93.
' V93 package: stability fixes on top of V92; one visible entry macro; no console worksheet is created
' - removes the external Python PDF validator from the blocking export path;
' - fixes one-level source-file matching by replacing nested Dir enumeration with FileSystemObject scanning;
' - detects duplicate same-name source files and requires manual resolution instead of silently selecting the first match;
' - treats duplicate report worksheets, report numbers and PDF output paths as blocking preflight configuration errors;
' - keeps the final full recalculation before report generation, while preserving the fast non-recalculating template-save behavior.
' V78 compile-order repair and non-blocking template-save repair
' - moves FAST_SAVE module constants into the declaration section before all procedures;
' - all automatic Save/SaveAs/SaveCopyAs calls suppress CalculateBeforeSave and workbook events;
' - avoids a second full recalculation while serializing linked formulas and VBA;
' - adds a user-facing SafeSaveTemplate macro and verifies that the target file was written.
' V76 historical behavior (superseded by V92 PDF validation simplification):
' - verifies that every replaced old external-link source has zero residual references after refresh/recalculation;
' - validates every generated PDF for file integrity, actual page count and rendered blank pages before commit;
' - PDF validation failures keep the new PDF temporary and trigger the existing batch rollback.
' V75 strict output-scope validation repair
' - proofreading and generation checks consider only each visible worksheet's effective Page Layout output area;
' - cells outside PrintArea/UsedRange output, hidden worksheets, hidden rows and hidden columns are ignored;
' - the same scope applies to formula errors, required data, dates, mileage, VIN and cross-report checks.
' V74 link-replacement compatibility and native Page Layout scaling repair
' - error 438 is isolated by stage; optional host properties and full recalculation use safe fallbacks;
' - ChangeLink failures fall back to rewriting Excel formula/name/chart references;
' - manual printing and record-form preparation preserve each worksheet's existing Page Layout scale.
' V73 detected-photo-title dynamic positioning and warning repair
' V72 error-9 and logical-report mapping fixes:
' - prevents non-short-circuit Worksheets(name) access;
' - resolves logical settings rows to a unique physical report sheet by report number;
' - applies the same mapping to proofreading, formula checks, page indexing and PDF export.

' V71 proofreading/generation reliability fixes:
' - formula-error validation is limited to the effective print/output area;
' - proofreading addresses fall back to label-based dynamic detection;
' - proofreading failures show stage and error number and safely restore Excel state.

' V69 photo-import repair: missing WLTC/NEDC report sheets transparently reuse the exhaust photo target,
' configured photo ranges remain authoritative when a template title moves, and unselected missing rows are skipped silently.
' V67 legacy print-output update used fixed worksheet-specific scales; V74 now preserves each sheet's own Page Layout scale.
' V66 reset-button update remains: black bold text with explicit horizontal/vertical centering and fixed centered geometry.
' V65 print-panel reset-button update: enlarge the per-row reset controls, use a muted red flat style,
' a fixed height, and controls that move with rows without stretching after Print Preview.
' V64 print-panel layout update: enlarge and evenly arrange the four toolbar buttons, apply a flat professional style,
' keep the toolbar row at a fixed height, and restore the exact layout after every preview or print operation.
' V63 encoding-safe update (retains V62 separate-preview behavior): parameter, cover and new-record-form sheets are previewed one by one.
' Closing the first preview opens the next selected sheet, so the three worksheets are no longer grouped into one preview window.
' V61 page-range input repair: force page-range cells to Text before writing values,
' recover ranges such as 1-2 when Excel has already converted them to a date,
' and use one centralized reader/writer for preview validation, persistence and job fingerprints.
' V60 print-preview optimization: use the already selected active printer, skip the expensive full print-settings/page-index rebuild,
' recalculate page counts only for selected custom page ranges, batch PageSetup communication,
' and avoid rewriting/recalculating unchanged road-load values.
' V59 update: before report export or manual printing, read the China-6 road-load A/B/C values from the parameter sheet,
' write them into every target-resistance row on the new record-form sheet, and use one-page-wide A4 scaling
' with reduced margins so the printed record form fills the page width instead of retaining the old 79% scale.
' V58 hard rule: for the same VIN, when the test end date becomes later, the mileage must strictly increase.
' Equal or lower mileage on a later date is a blocking physical-logic error and cannot be force-exported.
' V57 repair: compact the second self-check confirmation into short lines with no blank lines.
' This prevents the final question from being clipped by Windows DPI or enlarged system fonts.
' V56 repair: a manually hidden report worksheet means "exclude this report from the current run".
' Hidden reports are skipped by PDF export, single-report selection, proofreading,
' formula validation and report page indexing; they are never temporarily unhidden for export.
' V55 repair: unresolved report numbers and duplicate/conflicting export targets are skipped and logged instead of blocking all PDF exports.
' Missing configured worksheets remain blocking because the export configuration itself is invalid.
' V54 repair: use one centralized, short, stable confirmation dialog for second self-check warnings.
' This avoids clipped text/stray title characters under some Windows DPI/font settings.
' V53 repair: every minimum mileage increase is a post-test requirement.
' The threshold is determined by the test just completed, and is checked against
' the mileage of the next test for the same VIN: normal/energy 24 km, RDE 80 km,
' low-temperature 40 km, evaporative/refuelling 80 km. Mileage-only findings remain
' force-exportable; date conflicts and all other non-mileage errors remain blocking.
' Compatibility audit: all Shape, Button and FileDialog objects are late-bound.
' This avoids compile failures caused by ambiguous or older Office object libraries.
' Auto-save update: replacement-link and photo-insertion actions persist manually selected source paths.
' Saved replacement filenames are clickable links; settings persist after the workbook is saved.
' V51 repair: visible line and connector shapes are included in parameter-obstruction checks.
' Thin objects use line-aware geometry; hidden rows/columns and manually hidden shapes remain excluded.
' V50 repair: inserted-photo source paths can be captured and saved.
' Auto-inserted pictures store their original external file path in
' AlternativeText; linked pictures can be scanned back into photo settings.
' V49 repair: WLTC and NEDC fuel-consumption reports share the same
' new-record-form title occurrence and page range as normal exhaust.
' V48 repair: WLTC fuel-consumption and normal exhaust reports share the
' same new-record-form title occurrence and therefore the same page range.
' V47 repair: unified report-number resolution for export, proofreading,
' single-report selection and page indexing.
' V47 repair: duplicate-aware record-form title allocation with specific
' category precedence for OBD, ORVR, low-temperature, RDE and other forms.
' V47 repair: external-link refresh failures are logged and raised; PDF
' completion dialogs show the actual export log and zero-output is an error.

' V46 core module: fixes the single-report button silently exiting when the report-selection prompt exceeds Application.InputBox's 255-character limit.
' Report-number page indexing still reads the number from each actual report sheet first, fixing NEDC/OBD mapping errors.
' The new-record-form maximum page count remains user-configurable on the print-settings sheet (default 3 pages).
' Fix 1: picture scale is applied only once when LockAspectRatio is enabled.
' Fix 2: manually selected photos are inserted even when the report number is blank.
' Fix 3: all configured links are replaced silently as one batch; only one Save As dialog is shown after completion.
' Option Private Module hides implementation procedures from the Excel Macro dialog.
' Worksheet buttons can continue to call the public procedures in this project.
' Only the user-facing entry procedures in modEmissionReportMenu remain visible.


'====================================================================
' locale-safe
'
' locale-safe
' locale-safe
' locale-safe
' locale-safe
' locale-safe
' locale-safe
'====================================================================

Private Const OLD_SETTINGS_SHEET As String = "AutomationSettings"
Private Const OLD_CHECK_SHEET As String = "AutomationCheck"
Private Const OLD_PROOF_SHEET As String = "ReportProofreading"
Private Const OLD_LINK_MAP_SHEET As String = "LinkReplacementSettings"
Private Const OLD_PHOTO_MAP_SHEET As String = "PhotoInsertionSettings"
Private Const OLD_MANUAL_PRINT_SHEET As String = "ManualPrintSettings"
Private Const OLD_ENERGY_SETTINGS_SHEET As String = "EnergyParameterSettings"
Private Const PROOF_BUTTON_NAME As String = "btnReportProofreading"
Private Const REPORT_GENERATE_BUTTON_NAME As String = "btnGenerateFinalReports"
Private Const SINGLE_REPORT_BUTTON_NAME As String = "btnGenerateSingleReport"
Private Const PDF_OUTPUT_BUTTON_NAME As String = "btnSelectPdfOutputFolder"
Private Const BASELINE_REPORT_NAME As String = "Report"
Private Const BASELINE_REPORT_NUMBER As String = "TEST-BASELINE"
Private Const BASELINE_SECTION_START_ROW As Long = 1
Private Const BASELINE_SECTION_END_ROW As Long = 90

Private Const PROOF_MIN_YEAR As Long = 2000
' 年份窗上界，与 PROOF_MIN_YEAR 配对。越界年份（如 9999-08-19）是合法日期且远在
' 未来，解析成功就会让设备被判为「在有效期内」，该设备的校准有效期检查被静默绕过：
' 本闸门保护的比较是 EvaluateCalibrationExpiryCell 里的 expiryDate < referenceDate
' （referenceDate = 报告试验结束日期），即 CONTEXT.md L22「核验记录单所载设备在车辆
' 试验日期是否处于校准有效期内」；远期值让它恒为假，门槛形同虚设，而且这类值永远不算
' 「已过期」，连 L25 的设备有效期自动更新都不会触发，等于彻底静默。上界只挡「有日期
' 语义但年份不可信」这一类，与 L22「仅解析具有明确日期语义的有效期值」不冲突。
' （2026-09-19 第三轮审查后勘误：此处原引 L31「校准日期 ≤ 试验结束日期 ≤ 有效期」，
' 那是「更新后有效性判断」的写回口径，与本闸门所在链路无关。）
' 2026-09-19 第四轮审查修复：年份窗只有 IsYearInProofWindow 一份实现，由三处调用方
' 在各自「已拿到日期」的那一刻施加——ClassifyCalibrationExpiryText（文本形态）、
' TryParseCalibrationExpiryValue（公共 Variant 契约）、
' TryGetCalibrationExpiryDateForValidation（单元格链路，放在设备名判定之后）。
' 原注释称两条真实路径「在 TryGetCalibrationExpiryDateForValidation 的年份闸门汇合」
' 是失真的：文本路径早在语义判定里就被同一道窗挡下，越窗事实因此丢成「无日期语义」。
Private Const PROOF_MAX_YEAR As Long = 2099
' 「疑似日期未能解析」提示行最多列出的单元格地址数，超出部分只记数量。
Private Const PROOF_SUSPECTED_DATE_MAX_LOCATIONS As Long = 5
' 2026-09-18 第二轮审查修复（P2 具名常量）：datePrecision 的取值口径编码一次——
' 2=只精确到年月（调用方按月末取日），3=精确到日。替换散落的字面量。
Private Const PROOF_DATE_PRECISION_MONTH As Long = 2
Private Const PROOF_DATE_PRECISION_DAY As Long = 3
Private Const DATE_CANDIDATE_START_INDEX As Long = 0
Private Const DATE_CANDIDATE_SPAN_INDEX As Long = 1
Private Const DATE_CANDIDATE_VALUE_INDEX As Long = 2
Private Const EXPIRY_CACHE_REASON_INDEX As Long = 0
Private Const EXPIRY_CACHE_DATE_INDEX As Long = 1

' 2026-09-18 第二轮审查修复（P0 按拒绝原因分流）：TryGetCalibrationExpiryDateForValidation
' 的各条 False 出口语义不同——「真的解析不了」「该行本就不参与判断（CONTEXT.md L22
' 的独立设备名条件）」「解析成功但年份超窗」必须区分，扫描侧登记疑似日期时按原因
' 分桶，提示文案才可能对每类值都为真。
' 2026-09-19 第四轮审查修复：原因由解析器自己产出（ClassifyCalibrationExpiryText），
' 扫描侧不再用 .Text 前缀正则反推。分类口径见该函数注释。
Public Enum CalibrationExpiryRejectReason
    ceRejectNone = 0
    ceRejectInvalidInput = 1        ' 对象为 Nothing / IsError
    ceRejectNoDateSemantic = 2      ' 没有命中任何受支持的日期形态
    ceRejectNoEquipmentName = 3     ' 行内无设备名——CONTEXT.md L22 的独立条件
    ceRejectParseFailed = 4         ' 命中日期形态但月/日/整体日期非法
    ceRejectYearOutOfWindow = 5     ' 解析成功但年份超出判定窗
End Enum
Private Const PROOF_MILEAGE_WARN As Double = 500000#
Private Const PROOF_MILEAGE_MAX As Double = 1000000#
Private Const PROOF_VISUAL_LIMIT As Long = 25

Private Const SLOT_MAX_NUMBER As Long = 3
Private Const SLOT_LABEL_SEARCH_COLUMNS As Long = 4
Private Const SAMPLE_COUNT_SEARCH_COLUMNS As Long = 8

Private Const MULTI_VEHICLE_VIN_1 As String = "LS5A2DME5TA200024"
Private Const MULTI_VEHICLE_VIN_2 As String = "LS5A2DME5TA200025"
Private Const MULTI_VEHICLE_VIN_3 As String = "LS5A2DME5TA200026"

' Issue 05 self-test expectations, pinned as hex literals (pass through U())
' so a mutated notice check type or text can never satisfy its own assertion.
Private Const RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE As String = _
    "8BB0,5F55,4E0E,62A5,544A,4E00,81F4,6027"
Private Const RECORD_VIN_NOTICE_EXPECTED_TEXT As String = _
    "591A,8F66,62A5,544A,FF0C,8BB0,5F55,5355,0020,0056,0049,004E,0020,7531,4EBA,5DE5,6838,5BF9"

Private mMultiVehicleSelfTestStep As String

' 校对缓存签名的扫描上限：区域块数与单次签名读取的单元格总数。
' 超限时只记录截断标记，避免异常庞大的已用区域拖慢每次缓存判定。
Private Const PROOF_SCOPE_MAX_AREAS As Long = 4096
Private Const PROOF_SCOPE_MAX_CELLS As Double = 200000#

Private Const RECORD_USE_DATE_HEADER_LOOKUP_ROWS As Long = 12
Private Const RECORD_USE_DATE_NEARBY_ROWS As Long = 12
Private Const RECORD_USE_DATE_NEARBY_COLS As Long = 24
Private Const RECORD_USE_DATE_VALUE_RIGHT_COLS As Long = 16
Private Const RECORD_USE_DATE_VALUE_DOWN_ROWS As Long = 4
Private Const CROSS_SAME_DAY_MILEAGE_WARN As Double = 300#
Private Const CROSS_DAILY_MILEAGE_WARN As Double = 1500#
Private Const MIN_MILEAGE_INCREASE_NORMAL_KM As Double = 24#
Private Const MIN_MILEAGE_INCREASE_RDE_KM As Double = 80#
Private Const MIN_MILEAGE_INCREASE_LOW_TEMP_KM As Double = 40#
Private Const MIN_MILEAGE_INCREASE_EVAP_ORVR_KM As Double = 80#
Private Const MILEAGE_COMPARE_TOLERANCE_KM As Double = 0.01
Private Const CROSS_SEND_DATE_WARN_DAYS As Long = 7
Private Const PHOTO_PREFIX As String = "AUTO_VEHICLE_PHOTO_"
Private Const PHOTO_SOURCE_META_PREFIX As String = "AUTO_PHOTO_SOURCE="
Private Const FIRST_CONFIG_ROW As Long = 13

' 计量账号输入区：自动化设置第 9 行只填业务（用户）查询账号。
' 第 8 行由 RemovePdfOutputFolderUi 清理，不能占用；第 10 行整行是状态行。
' 这两格的取值由 modQueryAdapter 按同样的单元格地址读取，改地址要一起改。
Private Const QUERY_CRED_USER_CELL As String = "B9"
Private Const QUERY_CRED_PASSWORD_CELL As String = "D9"
' 上一版第 10 行是接入账号输入区（B10 账号 / D10 密码），状态行挤在 E10:G10。
' 接入账号已有内置默认值，现场不需要再配置，输入区随之取消，
' B10 改回状态行左上角。但按上一版填过的工作簿里 D10 可能还留着明文接入密码、
' E10 还留着上一版的状态文本，副本清理仍然覆盖这两格，不能随输入区一起删掉。
Private Const QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL As String = "D10"
Private Const QUERY_CRED_LEGACY_STATUS_CELL As String = "E10"
Private Const QUERY_CRED_STATUS_CELL As String = "B10"
Private Const QUERY_CRED_STATUS_RANGE As String = "B10:G10"
Private Const QUERY_CRED_SAVE_BUTTON As String = "btnSaveQueryCredential"
Private Const QUERY_CRED_CHECK_BUTTON As String = "btnCheckCalibrationBridge"

Private Const LINK_ROW_BUTTON_PREFIX As String = "btnLinkSource_"
Private Const LINK_ROW_CLEAR_PREFIX As String = "btnLinkClear_"
Private Const LINK_PANEL_BUTTON_PREFIX As String = "btnLinkPanel_"
Private Const PHOTO_ROW_SELECT_PREFIX As String = "btnPhotoSelect_"
Private Const PHOTO_ROW_CLEAR_PREFIX As String = "btnPhotoClear_"
Private Const PHOTO_PANEL_BUTTON_PREFIX As String = "btnPhotoPanel_"
Private Const MANUAL_PRINT_BUTTON_NAME As String = "btnManualPrintSettings"
Private Const MANUAL_PRINT_ROW_SELECT_PREFIX As String = "btnManualPrintRange_"
Private Const MANUAL_PRINT_ROW_CLEAR_PREFIX As String = "btnManualPrintClear_"
Private Const MANUAL_PRINT_PANEL_PREFIX As String = "btnManualPrintPanel_"
Private Const MANUAL_PRINT_TOOLBAR_ROW_HEIGHT As Double = 44#
Private Const MANUAL_PRINT_TOOLBAR_BUTTON_HEIGHT As Double = 34#
Private Const MANUAL_PRINT_TOOLBAR_OUTER_MARGIN As Double = 6#
Private Const MANUAL_PRINT_TOOLBAR_BUTTON_GAP As Double = 7#
Private Const MANUAL_PRINT_TOOLBAR_FONT_SIZE As Double = 11#
Private Const MANUAL_PRINT_DATA_ROW_HEIGHT As Double = 27#
Private Const MANUAL_PRINT_ROW_BUTTON_HEIGHT As Double = 21#
Private Const MANUAL_PRINT_ROW_BUTTON_SIDE_MARGIN As Double = 5#
Private Const MANUAL_PRINT_ROW_BUTTON_FONT_SIZE As Double = 9.5
Private Const FIRST_MANUAL_PRINT_ROW As Long = 5
Private Const DEFAULT_RECORD_FORM_PAGES_PER_PROJECT As Long = 3
Private Const MIN_RECORD_FORM_PAGES_PER_PROJECT As Long = 1
Private Const MAX_RECORD_FORM_PAGE_LIMIT As Long = 20
Private Const CALCULATION_WAIT_TIMEOUT_SECONDS As Long = 120
Private Const FAST_SAVE_NORMAL As Long = 0
Private Const FAST_SAVE_AS As Long = 1
Private Const FAST_SAVE_COPY As Long = 2

' Shared geometry so every main panel button is the same size regardless of
' the underlying row heights, and shares one consistent look.
Private mSuppressInitializationMessage As Boolean
Private mSuppressWorkflowPreparationMessages As Boolean
Private mPdfConfigCache As Object
Private mRecordFormPageSetupKey As String
Private mReportProofreadChangeTracker As clsReportProofreadChangeTracker
Private mWritingProofreadingResults As Boolean
Private mProofreadingSessionRefreshByWorkbook As Object
Private Const REPORT_DATA_CHANGED_MARKER As String = "__ReportDataChangedAt"
Private Const REPORT_PROOFREAD_MARKER_PREFIX As String = "__ReportProofreadAt_"
Private Const REPORT_PROOFREAD_RESULT_SCOPE_MARKER As String = "__ReportProofreadResultScope"
Private Const REPORT_PROOFREAD_FORMULA_SIGNATURE_MARKER As String = "__ReportProofreadFormulaSignature"

' locale-safe
' locale-safe
Private Const ANCHOR_MANUFACTURER_CELL As String = "H6"

Private Const ANCHOR_WLTC_GAS_SHEET As String = "DATE"
Private Const ANCHOR_WLTC_GAS_CELL As String = "P2"

Private Const ANCHOR_WLTC_DIESEL_SHEET As String = "DATE"
Private Const ANCHOR_WLTC_DIESEL_CELL As String = "T2"

Private Const ANCHOR_NEDC_GAS_SHEET As String = "DATE"
Private Const ANCHOR_NEDC_GAS_CELL As String = "U2"

Private Const ANCHOR_NEDC_DIESEL_SHEET As String = "DATE"
Private Const ANCHOR_NEDC_DIESEL_CELL As String = "V2"

Private Const ANCHOR_VETS_SHEET As String = "DATE"
Private Const ANCHOR_VETS_CELL As String = "W2"

Private Const ANCHOR_HEV_CELL As String = "K96"

Private Const ANCHOR_RAW_TEST_CELL As String = "Z7"

' 外链归属查找表：公式来源按此归属到链接序号（规则见 MatchFormulaLinkIndexes）
Private Type LinkLookup
    pathIndex As Object     ' 归一化完整路径 → 链接序号
    nameIndex As Object     ' 归一化文件名 → 链接序号；文件名不唯一时为 Null
    indexLow As Long        ' [n] 序号引用的有效范围
    indexHigh As Long
End Type

' 外链使用扫描的累计状态：已有链接的引用计数与位置，以及公式中新发现的来源
Private Type LinkUsageTally
    lookup As LinkLookup
    refCounts() As Long
    locCounts() As Long
    locText() As String
    separatorText As String
    discoveredSources As Object
    discoveredCounts As Object
    discoveredLocations As Object
End Type

' Locale-independent Unicode string decoder. Source file remains ASCII only.
Private Function U(ByVal hexUnits As String) As String
    Static cache As Object
    Dim parts As Variant
    Dim i As Long
    Dim resultText As String

    If Len(hexUnits) = 0 Then
        U = vbNullString
        Exit Function
    End If

    If cache Is Nothing Then Set cache = CreateObject("Scripting.Dictionary")

    ' PERF: reading a missing key returns Empty and costs one COM call instead
    ' of the Exists + item pair. A decoded name is never a zero length string,
    ' so Len() is a safe "cache hit" test.
    resultText = cache(hexUnits)
    If Len(resultText) > 0 Then
        U = resultText
        Exit Function
    End If

    parts = Split(hexUnits, ",")
    For i = LBound(parts) To UBound(parts)
        resultText = resultText & ChrW$(CLng("&H" & CStr(parts(i))))
    Next i

    cache(hexUnits) = resultText
    U = resultText
End Function

Public Function DecodeUnicodeText(ByVal hexUnits As String) As String
    DecodeUnicodeText = U(hexUnits)
End Function

' Centralized confirmation shown after the second self-check when there are
' warnings but no blocking errors. Keep every line short so the native VBA
' MsgBox is not clipped by Windows DPI/font scaling. The title contains no
' control characters.
Private Function ConfirmNonBlockingProofIssues( _
    ByVal proofIssueCount As Long, _
    ByVal proofMileageIssueCount As Long, _
    ByVal continueAction As String) As Boolean

    Dim messageText As String
    Dim titleText As String

    ' Keep the dialog compact: native VBA MsgBox can clip its final line when
    ' Windows display scaling or system text size is enlarged. Do not insert
    ' blank lines here.
    messageText = _
        U("7B2C,4E8C,6B21,81EA,68C0,5DF2,5B8C,6210,3002") & vbCrLf & _
        U("9700,8981,786E,8BA4") & " " & CStr(proofIssueCount) & " " & U("9879,FF0C,5176,4E2D,91CC,7A0B,63D0,9192") & _
        " " & CStr(proofMileageIssueCount) & " " & U("9879,3002") & vbCrLf & _
        U("5F53,524D,65E0,963B,65AD,9519,8BEF,3002") & vbCrLf & _
        U("91CC,7A0B,95EE,9898,53EA,63D0,9192,FF0C,4E0D,963B,6B62,751F,6210,3002") & vbCrLf & _
        U("662F,5426,7EE7,7EED") & continueAction & U("FF1F")

    titleText = U("62A5,544A,751F,6210,786E,8BA4")

    ConfirmNonBlockingProofIssues = _
        (MsgBox(messageText, _
                vbQuestion + vbYesNo + vbDefaultButton2, _
                titleText) = vbYes)
End Function

' Chinese helper worksheet names. The BAS source remains ASCII-only.
' PERF: these accessors are called inside loops. The decoded value is a
' compile time constant in practice, so it is decoded once per session and
' then returned from a Static local. Return values are unchanged.
Private Function SETTINGS_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("81EA,52A8,5316,8BBE,7F6E")
    SETTINGS_SHEET = cachedName
End Function

Private Function CHECK_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("81EA,52A8,5316,68C0,67E5")
    CHECK_SHEET = cachedName
End Function

Private Function PROOF_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("62A5,544A,6821,5BF9")
    PROOF_SHEET = cachedName
End Function

Private Function PHOTO_MAP_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("7167,7247,63D2,5165,8BBE,7F6E")
    PHOTO_MAP_SHEET = cachedName
End Function

Private Function MANUAL_PRINT_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("6253,5370,8BBE,7F6E")
    MANUAL_PRINT_SHEET = cachedName
End Function

Private Function PRINT_LOG_SHEET() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("6253,5370,65E5,5FD7")
    PRINT_LOG_SHEET = cachedName
End Function

Private Function ENERGY_SETTINGS_SHEET_NAME() As String
    Static cachedName As String
    If Len(cachedName) = 0 Then cachedName = U("80FD,8017,53C2,6570,8BBE,7F6E")
    ENERGY_SETTINGS_SHEET_NAME = cachedName
End Function

Public Sub EnsureChineseHelperSheetNames()
    Dim oldDisplayAlerts As Boolean
    Dim stateCaptured As Boolean
    Dim warningText As String

    On Error GoTo FatalError

    oldDisplayAlerts = Application.DisplayAlerts
    stateCaptured = True
    Application.DisplayAlerts = False

    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_SETTINGS_SHEET, SETTINGS_SHEET, warningText
    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_CHECK_SHEET, CHECK_SHEET, warningText
    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_PROOF_SHEET, PROOF_SHEET, warningText
    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_LINK_MAP_SHEET, LinkMapSheetName(), warningText
    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_PHOTO_MAP_SHEET, PHOTO_MAP_SHEET, warningText
    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_MANUAL_PRINT_SHEET, MANUAL_PRINT_SHEET, warningText
    TryRenameHelperSheetIfNeeded ThisWorkbook, OLD_ENERGY_SETTINGS_SHEET, ENERGY_SETTINGS_SHEET_NAME(), warningText

SafeExit:
    On Error Resume Next
    If stateCaptured Then Application.DisplayAlerts = oldDisplayAlerts
    On Error GoTo 0

    If Len(warningText) > 0 Then
        MsgBox U("8F85,52A9,5DE5,4F5C,8868,540D,79F0,8FC1,79FB,672A,5168,90E8,5B8C,6210,FF1A") & _
               vbCrLf & warningText, vbExclamation
    End If
    Exit Sub

FatalError:
    warningText = warningText & IIf(Len(warningText) > 0, vbCrLf, vbNullString) & _
                  CStr(Err.Number) & " - " & Err.Description
    Resume SafeExit
End Sub

Private Sub TryRenameHelperSheetIfNeeded( _
    ByVal wb As Workbook, _
    ByVal oldName As String, _
    ByVal newName As String, _
    ByRef warningText As String)

    On Error GoTo RenameError
    RenameHelperSheetIfNeeded wb, oldName, newName
    Exit Sub

RenameError:
    warningText = warningText & IIf(Len(warningText) > 0, vbCrLf, vbNullString) & _
                  oldName & " -> " & newName & ": " & _
                  CStr(Err.Number) & " - " & Err.Description
    Err.Clear
End Sub

Private Sub RenameHelperSheetIfNeeded( _
    ByVal wb As Workbook, _
    ByVal oldName As String, _
    ByVal newName As String)

    Dim oldSheet As Worksheet
    Dim newSheet As Worksheet

    If StrComp(oldName, newName, vbBinaryCompare) = 0 Then Exit Sub
    If Not WorksheetExists(wb, oldName) Then Exit Sub

    Set oldSheet = wb.Worksheets(oldName)

    If Not WorksheetExists(wb, newName) Then
        oldSheet.Name = newName
        Exit Sub
    End If

    Set newSheet = wb.Worksheets(newName)

    ' If a Chinese sheet already exists, keep it and hide the obsolete English sheet.
    ' This avoids deleting user settings or mappings during an upgrade.
    oldSheet.Visible = xlSheetVeryHidden
End Sub


'====================================================================
' locale-safe
'====================================================================

Public Sub GenerateEmissionReportLegacy()

    Dim wbTemplate As Workbook
    Dim wbReport As Workbook
    Dim manufacturerFile As String
    Dim resultFiles As Collection
    Dim photoFolder As String
    Dim outputFolder As String
    Dim tempWorkingPath As String
    Dim finalWorkingPath As String
    Dim archivePath As String
    Dim reportBaseName As String
    Dim importLog As String
    Dim issueLog As String
    Dim photoLog As String
    Dim updatedTypes As Object
    Dim formulaIssueCount As Long
    Dim proofIssueCount As Long
    Dim proofErrorCount As Long
    Dim proofLog As String
    Dim validationLog As String
    Dim pdfCount As Long
    Dim pdfExportLog As String

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim appStateChanged As Boolean
    Dim finalWorkingCreated As Boolean
    Dim archiveCreated As Boolean
    Dim capturedCredentials As Variant
    Dim templateWasSaved As Boolean
    Dim credentialCleanupChanges As Boolean
    Dim credentialScrubPending As Boolean

    On Error GoTo ErrorHandler

    Set wbTemplate = ThisWorkbook

    If wbTemplate.Path = vbNullString Then
        MsgBox U("8BF7,5148,4FDD,5B58,6A21,677F,6587,4EF6,3002,6A21,677F,5FC5,987B,5148,4FDD,5B58,4E3A,0020,002E,0078,006C,0073,006D,0020,683C,5F0F,3002"), vbExclamation
        Exit Sub
    End If

    If LCase$(Right$(wbTemplate.Name, 5)) <> ".xlsm" And _
       LCase$(Right$(wbTemplate.Name, 5)) <> ".xlsb" Then
        MsgBox U("5F53,524D,6A21,677F,4E0D,662F,542F,7528,5B8F,7684,5DE5,4F5C,7C3F,3002") & vbCrLf & _
               U("8BF7,5148,6267,884C,201C,6587,4EF6,0020,2192,0020,53E6,5B58,4E3A,0020,2192,0020,0045,0078,0063,0065,006C,542F,7528,5B8F,7684,5DE5,4F5C,7C3F,FF08,002A,002E,0078,006C,0073,006D,FF09,201D,3002"), vbExclamation
        Exit Sub
    End If

    If Not WorksheetExists(wbTemplate, SETTINGS_SHEET) Then
        InitializeAndScanExternalLinks
        Exit Sub
    End If

    ' locale-safe
    manufacturerFile = PickOneExcelFile(U("8BF7,9009,62E9,5382,5BB6,53C2,6570,8868"))
    If manufacturerFile = vbNullString Then Exit Sub

    If Not SourceContainsSheet(manufacturerFile, U("5E38,6E29,002B,4F4E,6E29,002B,66F2,8F74,7BB1")) Then
        MsgBox U("6240,9009,5382,5BB6,53C2,6570,8868,7F3A,5C11,5DE5,4F5C,8868,FF1A,201C,5E38,6E29,002B,4F4E,6E29,002B,66F2,8F74,7BB1,201D,3002") & vbCrLf & _
               U("8BE5,6A21,677F,7684,53C2,6570,5DE5,4F5C,8868,5171,6709,7EA6,0032,0032,0039,4E2A,516C,5F0F,5F15,7528,6B64,5DE5,4F5C,8868,FF0C,4E0D,80FD,7EE7,7EED,3002"), vbCritical
        Exit Sub
    End If

    ' locale-safe
    Set resultFiles = PickMultipleExcelFiles( _
        U("8BF7,9009,62E9,8BD5,9A8C,7ED3,679C,6587,4EF6,FF08,53EF,6309,0043,0074,0072,006C,6216,0053,0068,0069,0066,0074,4E00,6B21,9009,62E9,591A,4E2A,6587,4EF6,FF09"))

    If resultFiles Is Nothing Then Exit Sub
    If resultFiles.Count = 0 Then Exit Sub

    photoFolder = PickFolder(U("8BF7,9009,62E9,8F66,8F86,7167,7247,6587,4EF6,5939,FF1B,4E0D,63D2,5165,7167,7247,53EF,53D6,6D88"))

    outputFolder = PickFolder(U("8BF7,9009,62E9,62A5,544A,8F93,51FA,6587,4EF6,5939"))
    If outputFolder = vbNullString Then Exit Sub

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = U("6B63,5728,521B,5EFA,5DE5,4F5C,526F,672C,2026,2026")
    appStateChanged = True

    tempWorkingPath = BuildUniqueTemporaryPath( _
        outputFolder, U("007E,6392,653E,62A5,544A,81EA,52A8,751F,6210,005F"), ".xlsm")

    ' 先清后复制：临时副本在输出目录里要存在整个出具过程，不能带着明文凭据
    templateWasSaved = wbTemplate.Saved
    capturedCredentials = CaptureQueryCredentialCells(wbTemplate)
    credentialCleanupChanges = QueryCredentialCleanupChangesWorkbook( _
        wbTemplate, capturedCredentials)
    credentialScrubPending = True
    ScrubQueryCredentialCells wbTemplate
    SaveWorkbookCopyOrRaise wbTemplate, tempWorkingPath
    RestoreQueryCredentialCellsAndSavedState wbTemplate, capturedCredentials, _
        templateWasSaved, credentialCleanupChanges
    credentialScrubPending = False

    Set wbReport = modOfficeSafety.OpenWorkbookSafely( _
        tempWorkingPath, 0, False, True, False, False)

    ' 副本已经是干净的，这里再清一次作兜底：将来改了复制方式也不会把凭据带进产物
    ScrubQueryCredentialCells wbReport
    VerifyNoQueryCredentialCells wbReport

    ' locale-safe
    Application.StatusBar = U("6B63,5728,66F4,6362,5382,5BB6,53C2,6570,94FE,63A5,2026,2026")

    If Not ReplaceLinkByAnchor( _
        wbReport, _
        U("53C2,6570"), _
        ANCHOR_MANUFACTURER_CELL, _
        manufacturerFile, _
        importLog) Then

        Err.Raise vbObjectError + 1101, , _
            U("672A,80FD,901A,8FC7,201C,53C2,6570,0021,0048,0036,201D,8BC6,522B,5E76,66F4,6362,5382,5BB6,53C2,6570,94FE,63A5,3002")
    End If

    ' locale-safe
    Application.StatusBar = U("6B63,5728,8BC6,522B,5E76,66F4,6362,8BD5,9A8C,7ED3,679C,94FE,63A5,2026,2026")
    Set updatedTypes = CreateObject("Scripting.Dictionary")

    ImportTestResultFiles wbReport, resultFiles, updatedTypes, importLog, issueLog

    If updatedTypes.Count = 0 Then
        Err.Raise vbObjectError + 1102, , _
            U("9009,62E9,7684,6587,4EF6,672A,5339,914D,672C,6A21,677F,652F,6301,7684,4EFB,4F55,8BD5,9A8C,7ED3,679C,683C,5F0F,3002")
    End If

    ' locale-safe
    Application.StatusBar = U("6B63,5728,5237,65B0,5916,90E8,94FE,63A5,5E76,5B8C,6574,8BA1,7B97,62A5,544A,2026,2026")
    RefreshAndRecalculate wbReport
    PrepareRecordFormForOutput wbReport, validationLog

    ' locale-safe
    Application.StatusBar = U("6B63,5728,68C0,67E5,516C,5F0F,548C,6570,636E,5B8C,6574,6027,2026,2026")
    CheckCoreParameters wbReport, validationLog
    CheckImportedResultData wbReport, updatedTypes, validationLog
    formulaIssueCount = CheckFormulaErrors(wbReport, validationLog)

    If Trim$(validationLog) <> vbNullString Or formulaIssueCount > 0 Then
        Err.Raise vbObjectError + 1103, , _
            U("62A5,544A,5B58,5728,5FC5,586B,9879,6216,516C,5F0F,9519,8BEF,FF0C,5DF2,505C,6B62,751F,6210,FF1A") & _
            vbCrLf & BuildLogPreview(validationLog)
    End If

    ' locale-safe
    If photoFolder <> vbNullString Then
        Application.StatusBar = U("6B63,5728,63D2,5165,8F66,8F86,7167,7247,2026,2026")
        InsertVehiclePhotos wbReport, photoFolder, photoLog
        AppendLog issueLog, photoLog
    Else
        AppendLog issueLog, U("672A,9009,62E9,8F66,8F86,7167,7247,6587,4EF6,5939,FF0C,62A5,544A,672A,63D2,5165,8F66,8F86,7167,7247,3002")
    End If

    RunReportProofreadingIfRequired wbReport, proofLog, proofIssueCount
    AppendLog issueLog, proofLog
    proofErrorCount = CountProofreadingErrors(wbReport)

    If proofErrorCount > 0 Then
        Err.Raise vbObjectError + 1104, , _
            U("62A5,544A,6821,5BF9,53D1,73B0") & " " & CStr(proofErrorCount) & _
            U("0020,9879,9519,8BEF,FF0C,5FC5,987B,4FEE,540E,518D,751F,6210,3002")
    End If

    WriteCheckSheet wbReport, manufacturerFile, resultFiles, importLog, issueLog

    ' locale-safe
    reportBaseName = BuildDefaultReportName(wbReport)

    Application.ScreenUpdating = True
    reportBaseName = InputBox( _
        Prompt:=U("8BF7,8F93,5165,62A5,544A,6587,4EF6,540D,FF08,65E0,9700,6269,5C55,540D,FF09,FF1A"), _
        Title:=U("62A5,544A,6587,4EF6,540D"), _
        Default:=reportBaseName)
    Application.ScreenUpdating = False

    reportBaseName = CleanFileName(Trim$(reportBaseName))
    If reportBaseName = vbNullString Then GoTo UserCancelled

    finalWorkingPath = CombinePath(outputFolder, reportBaseName & U("005F,5DE5,4F5C,7248,002E,0078,006C,0073,006D"))
    archivePath = CombinePath(outputFolder, reportBaseName & U("005F,5F52,6863,7248,002E,0078,006C,0073,0078"))
    If Not ConfirmOverwrite(finalWorkingPath, archivePath) Then
        GoTo UserCancelled
    End If

    ' locale-safe
    If Trim$(issueLog) <> vbNullString Then
        Application.ScreenUpdating = True

        If MsgBox( _
            U("81EA,52A8,68C0,67E5,53D1,73B0,5F02,5E38,6216,5F85,786E,8BA4,9879,76EE,3002") & vbCrLf & _
            U("8BE6,7EC6,5185,5BB9,5DF2,5199,5165,201C,81EA,52A8,5316,68C0,67E5,201D,5DE5,4F5C,8868,3002") & vbCrLf & vbCrLf & _
            U("662F,5426,4ECD,7136,7EE7,7EED,751F,6210,5DE5,4F5C,7248,3001,5F52,6863,7248,548C,0050,0044,0046,FF1F"), _
            vbQuestion + vbYesNo, _
            U("68C0,67E5,7ED3,679C")) = vbNo Then

            Application.ScreenUpdating = False
            GoTo UserCancelled
        End If

        Application.ScreenUpdating = False
    End If

    ' locale-safe
    Application.StatusBar = U("6B63,5728,4FDD,5B58,5DE5,4F5C,7248,62A5,544A,2026,2026")
    SaveWorkbookAsOrRaise wbReport, finalWorkingPath, _
        xlOpenXMLWorkbookMacroEnabled
    VerifyNonEmptyFile finalWorkingPath, U("5DE5,4F5C,7248")
    finalWorkingCreated = (Dir(finalWorkingPath) <> vbNullString)
    DeleteFileIfExists tempWorkingPath

    ' locale-safe
    Application.StatusBar = U("6B63,5728,751F,6210,65E0,94FE,63A5,5F52,6863,7248,2026,2026")
    CreateArchiveWithoutLinks wbReport, archivePath
    archiveCreated = (Dir(archivePath) <> vbNullString)

    ' locale-safe
    Application.StatusBar = U("6B63,5728,6309,62A5,544A,7F16,53F7,5BFC,51FA,0050,0044,0046,2026,2026")
    pdfCount = ExportReportsByReportNumber(wbReport, outputFolder, pdfExportLog)
    AppendLog issueLog, pdfExportLog
    If pdfCount = 0 And GetConfiguredReportSheets(wbReport).Count > 0 Then
        Err.Raise vbObjectError + 1802, , _
            U("672A,751F,6210,4EFB,4F55,0050,0044,0046,3002") & vbCrLf & _
            BuildLogPreview(pdfExportLog)
    End If

    RestoreApplicationState oldCalculation, oldScreenUpdating, _
        oldEnableEvents, oldDisplayAlerts
    appStateChanged = False

    wbReport.Activate

    MsgBox U("62A5,544A,751F,6210,5B8C,6210,3002") & vbCrLf & vbCrLf & _
           U("5DE5,4F5C,7248,FF1A") & vbCrLf & finalWorkingPath & vbCrLf & vbCrLf & _
           U("65E0,94FE,63A5,5F52,6863,7248,FF1A") & vbCrLf & archivePath & vbCrLf & vbCrLf & _
           U("0050,0044,0046,6587,4EF6,5939,FF1A") & vbCrLf & wbTemplate.Path & vbCrLf & _
           U("5DF2,751F,6210,0050,0044,0046,6570,91CF,FF1A") & CStr(pdfCount) & vbCrLf & vbCrLf & _
           U("5B9E,9645,5BFC,51FA,65E5,5FD7,FF1A") & vbCrLf & BuildLogPreview(pdfExportLog), _
           vbInformation, U("5B8C,6210")

    Exit Sub

UserCancelled:
    On Error Resume Next

    ' 取消或出错都可能落在"清掉凭据"和"写回凭据"之间，这里必须再写回一次，
    ' 否则本工作簿里配好的账号会停在被清空的状态
    If credentialScrubPending Then
        RestoreQueryCredentialCellsAndSavedState wbTemplate, capturedCredentials, _
            templateWasSaved, credentialCleanupChanges
    End If

    If Not wbReport Is Nothing Then
        wbReport.Close SaveChanges:=False
    End If

    DeleteFileIfExists tempWorkingPath

    If appStateChanged Then
        RestoreApplicationState oldCalculation, oldScreenUpdating, _
            oldEnableEvents, oldDisplayAlerts
    End If

    MsgBox U("64CD,4F5C,5DF2,53D6,6D88,FF0C,539F,59CB,6A21,677F,672A,88AB,4FEE,6539,3002"), vbInformation
    Exit Sub

ErrorHandler:
    Dim errorText As String

    errorText = U("751F,6210,5931,8D25,FF1A") & vbCrLf & _
                Err.Number & " - " & Err.Description

    On Error Resume Next

    ' 取消或出错都可能落在"清掉凭据"和"写回凭据"之间，这里必须再写回一次，
    ' 否则本工作簿里配好的账号会停在被清空的状态
    If credentialScrubPending Then
        RestoreQueryCredentialCellsAndSavedState wbTemplate, capturedCredentials, _
            templateWasSaved, credentialCleanupChanges
    End If

    If Not wbReport Is Nothing Then
        wbReport.Close SaveChanges:=False
    End If

    DeleteFileIfExists tempWorkingPath

    If appStateChanged Then
        RestoreApplicationState oldCalculation, oldScreenUpdating, _
            oldEnableEvents, oldDisplayAlerts
    End If

    MsgBox errorText, vbCritical, U("6392,653E,62A5,544A,81EA,52A8,5316")
End Sub

'====================================================================
' locale-safe
'====================================================================

Private Sub BuildAutomationSettingsSheet()

    Dim ws As Worksheet
    Dim data As Variant
    Dim i As Long
    Dim j As Long
    Dim listSeparator As String

    EnsureChineseHelperSheetNames

    If WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
        ws.Cells.Clear
    Else
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SETTINGS_SHEET
    End If

    ws.Range("A1:G1").Merge
    ws.Range("A1").Value = U("6392,653E,62A5,544A,81EA,52A8,5316,8BBE,7F6E")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").HorizontalAlignment = xlCenter

    ws.Range("A3").Value = U("5DE6,4FA7,8F66,8F86,7167,7247,5173,952E,8BCD")
    ws.Range("B3").Value = U("5DE6,524D,007C,524D,0034,0035,007C,5DE6,524D,0034,0035,007C,8F66,8F86,524D")

    ws.Range("A4").Value = U("53F3,4FA7,8F66,8F86,7167,7247,5173,952E,8BCD")
    ws.Range("B4").Value = U("53F3,540E,007C,540E,0034,0035,007C,53F3,540E,0034,0035,007C,8F66,8F86,540E")

    ws.Range("A5").Value = U("8BF4,660E")
    ws.Range("B5:G7").Merge
    ws.Range("B5").Value = _
        U("0050,0044,0046,6309,62A5,544A,7F16,53F7,81EA,52A8,751F,6210,FF1A,5BF9,5E94,62A5,544A,7F16,53F7,4E0D,4E3A,7A7A,5219,751F,6210,FF0C,6587,4EF6,540D,4E3A,62A5,544A,7F16,53F7,FF0C,4FDD,5B58,5728,5F53,524D,0058,004C,0053,004D,6587,4EF6,5939,3002") & vbCrLf & _
        U("63D2,5165,7167,7247,FF1A,662F,002F,5426,002F,81EA,52A8,FF0C,81EA,52A8,8868,793A,8DDF,968F,0050,0044,0046,8F93,51FA,72B6,6001,3002") & vbCrLf & _
        U("7167,7247,4F1A,6309,6BD4,4F8B,7F29,653E,5E76,5C45,4E2D,FF0C,4E0D,4F1A,62C9,4F38,53D8,5F62,3002")
    ws.Range("B5").WrapText = True

    ws.Range("A11:G11").Value = Array( _
        U("5DE5,4F5C,8868"), U("0050,0044,0046,8F93,51FA"), U("63D2,5165,7167,7247"), U("62A5,544A,7F16,53F7,5355,5143,683C"), _
        U("7167,7247,6807,9898,5355,5143,683C"), U("5DE6,56FE,533A,57DF"), U("53F3,56FE,533A,57DF"))

    ' V45 mapping correction: NEDC shares the WLTC fuel-consumption report number; OBD uses the independent number previously referenced by NEDC.
    data = Array( _
        Array(U("5C01,9762"), U("5426"), U("5426"), "", "", "", ""), _
        Array(U("6392,6C14"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0034"), "B208", "B209:M216", "N209:Y216"), _
        Array(U("0057,004C,0054,0043,6CB9,8017"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0038"), "B208", "B209:M218", "N209:Y218"), _
        Array(U("004E,0045,0044,0043,6CB9,8017"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0038"), "B175", "B176:M183", "N176:Y183"), _
        Array("RDE", U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0035"), "B202", "B203:M214", "N203:Y214"), _
        Array(U("4F4E,6E29"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0039"), "B188", "B189:M204", "N189:Y204"), _
        Array(U("66F2,8F74,7BB1"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0036"), "B156", "B157:M159", "N157:Y159"), _
        Array(U("84B8,53D1"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0037"), "B181", "B182:M193", "N182:Y193"), _
        Array(U("8010,4E45"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0031,0033"), "B274", "B275:N278", "O275:Z278"), _
        Array(U("52A0,6CB9"), U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0031,0031"), "B186", "B187:M200", "N187:Y200"), _
        Array("E7", U("5426"), U("5426"), U("53C2,6570,0021,0056,0031,0032"), "", "", ""), _
        Array("OBD", U("81EA,52A8"), U("81EA,52A8"), U("53C2,6570,0021,0056,0031,0030"), "B214", "B215:M230", "N215:Y230"))

    For i = LBound(data) To UBound(data)
        For j = LBound(data(i)) To UBound(data(i))
            ws.Cells(FIRST_CONFIG_ROW + i, j + 1).Value = data(i)(j)
        Next j
    Next i

    With ws.Range("A11:G11")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With

    With ws.Range("A13:G24")
        .Borders.LineStyle = xlContinuous
        .VerticalAlignment = xlCenter
    End With

    listSeparator = Application.International(xlListSeparator)
    ws.Range("B13:C24").Validation.Delete
    ws.Range("B13:C24").Validation.Add _
        Type:=xlValidateList, _
        AlertStyle:=xlValidAlertStop, _
        Operator:=xlBetween, _
        Formula1:=U("662F") & listSeparator & U("5426") & listSeparator & U("81EA,52A8")

    ws.Columns("A").ColumnWidth = 20
    ws.Columns("B:C").ColumnWidth = 14
    ws.Columns("D:G").ColumnWidth = 22
    ws.Rows("5:7").RowHeight = 28
    RefreshPhotoInsertionSettings
    RefreshManualPrintSettings False
    EnsurePrintButtonsOnEligibleSheets ThisWorkbook
    RemoveReportActionButtonsFromAutomationSheet ws
    RemovePdfOutputFolderUi ws
    EnsureQueryCredentialUi ws
    ws.Activate

End Sub

Public Sub InitializeAutomationSettings()
    InitializeAndScanExternalLinks
End Sub

' V89: prepare all user-facing workflow sheets without rebuilding sheets that
' already exist. This makes OpenEmissionReportConsole a one-click initializer
' while preserving any mappings/settings/results the operator has already entered.
Public Sub PrepareWorkflowInteractionSheets()

    Dim oldScreenUpdating As Boolean
    Dim oldStatusBar As Variant
    Dim proofWs As Worksheet
    Dim linkWs As Worksheet
    Dim photoWs As Worksheet
    Dim printWs As Worksheet
    Dim linkLastRow As Long
    Dim photoLastRow As Long
    Dim stateCaptured As Boolean

    EnsureChineseHelperSheetNames
    On Error GoTo ErrorHandler

    oldScreenUpdating = Application.ScreenUpdating
    oldStatusBar = Application.StatusBar
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.StatusBar = U("6B63,5728,51C6,5907,5DE5,4F5C,6D41,7A0B,5DE5,4F5C,8868,2026,2026")
    mSuppressInitializationMessage = True
    mSuppressWorkflowPreparationMessages = True

    ' Data preparation configuration. Building it once also creates the photo
    ' and print setting sheets through the established core routines.
    If Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        BuildAutomationSettingsSheet
    Else
        EnsureE7ReportConfiguration ThisWorkbook
        RemoveReportActionButtonsFromAutomationSheet ThisWorkbook.Worksheets(SETTINGS_SHEET)
        RemovePdfOutputFolderUi ThisWorkbook.Worksheets(SETTINGS_SHEET)
        EnsureQueryCredentialUi ThisWorkbook.Worksheets(SETTINGS_SHEET)
        EnsurePrintButtonsOnEligibleSheets ThisWorkbook
    End If

    ' Only create missing operational sheets. Do not overwrite work already
    ' performed by the operator when the entry macro is run again.
    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        RefreshAllExternalLinks
    Else
        ' V92: refresh only the visual layout of an existing link sheet.
        ' Mapping values are left untouched. This also restores normal gridlines
        ' and reapplies continuous borders to the full operational area.
        Set linkWs = ThisWorkbook.Worksheets(LinkMapSheetName())
        linkLastRow = linkWs.Cells(linkWs.Rows.Count, "C").End(xlUp).Row
        If linkLastRow < FirstLinkMapRow() Then linkLastRow = FirstLinkMapRow()
        FormatLinkMapSheet linkWs, linkLastRow
        CreateLinkPanelActionButtons linkWs
        CreateLinkRowSelectionButtons linkWs, linkLastRow
    End If

    If Not WorksheetExists(ThisWorkbook, PhotoMapSheetName()) Then
        RefreshPhotoInsertionSettings
    Else
        ' V93: rebuild only photo controls, not mapping data. This refreshes
        ' OnAction after Save As / workbook rename while preserving selections.
        Set photoWs = ThisWorkbook.Worksheets(PhotoMapSheetName())
        CreatePhotoPanelActionButtons photoWs
        photoLastRow = photoWs.Cells(photoWs.Rows.Count, "B").End(xlUp).Row
        If photoLastRow < FirstPhotoMapRow() Then photoLastRow = FirstPhotoMapRow()
        CreatePhotoRowButtons photoWs, photoLastRow
    End If

    If Not WorksheetExists(ThisWorkbook, MANUAL_PRINT_SHEET) Then
        RefreshManualPrintSettings False
    Else
        ' V92: preserve all print settings and only refresh button geometry.
        Set printWs = ThisWorkbook.Worksheets(MANUAL_PRINT_SHEET)
        ApplyManualPrintPanelLayout printWs
        AlignManualPrintResetButtons printWs
    End If

    If Not WorksheetExists(ThisWorkbook, PROOF_SHEET) Then
        Set proofWs = PrepareProofreadingSheet(ThisWorkbook)
    End If

SafeExit:
    mSuppressInitializationMessage = False
    mSuppressWorkflowPreparationMessages = False
    On Error Resume Next
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.StatusBar = oldStatusBar
    Else
        Application.StatusBar = False
    End If
    On Error GoTo 0
    Exit Sub

ErrorHandler:
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    mSuppressInitializationMessage = False
    mSuppressWorkflowPreparationMessages = False
    On Error Resume Next
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.StatusBar = oldStatusBar
    Else
        Application.StatusBar = False
    End If
    On Error GoTo 0

    Err.Raise failureNumber, IIf(failureSource = vbNullString, "PrepareWorkflowInteractionSheets", failureSource), failureText
End Sub

Public Sub ResetAutomationSettings()

    Dim oldScreenUpdating As Boolean
    Dim oldStatusBar As Variant
    Dim stateCaptured As Boolean
    Dim failureText As String

    On Error GoTo ErrorHandler

    If MsgBox(U("662F,5426,91CD,7F6E,81EA,52A8,5316,8BBE,7F6E,5E76,91CD,65B0,626B,63CF,5916,90E8,94FE,63A5,FF1F"), _
              vbQuestion + vbYesNo, U("91CD,7F6E,81EA,52A8,5316,8BBE,7F6E")) = vbNo Then Exit Sub

    oldScreenUpdating = Application.ScreenUpdating
    oldStatusBar = Application.StatusBar
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.StatusBar = U("6B63,5728,91CD,7F6E,81EA,52A8,5316,8BBE,7F6E,5E76,626B,63CF,5916,90E8,94FE,63A5,2026")

    BuildAutomationSettingsSheet
    RefreshAllExternalLinks

    If WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        ThisWorkbook.Worksheets(LinkMapSheetName()).Activate
    End If

SafeExit:
    On Error Resume Next
    If stateCaptured Then
        Application.StatusBar = oldStatusBar
        Application.ScreenUpdating = oldScreenUpdating
    End If
    On Error GoTo 0

    If Len(failureText) > 0 Then
        MsgBox U("91CD,7F6E,548C,626B,63CF,5931,8D25,FF1A") & vbCrLf & failureText, vbCritical
    Else
        MsgBox U("81EA,52A8,5316,8BBE,7F6E,5DF2,91CD,7F6E,FF0C,5E76,5DF2,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,3002"), vbInformation
    End If
    Exit Sub

ErrorHandler:
    failureText = CStr(Err.Number) & " - " & Err.Description
    Resume SafeExit
End Sub

'====================================================================
' locale-safe
'====================================================================

Private Function PickOneExcelFile(ByVal dialogTitle As String) As String

    Dim fd As Object

    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = dialogTitle
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add U("0045,0078,0063,0065,006C,6587,4EF6"), "*.xls;*.xlsx;*.xlsm;*.xlsb"

        If .Show = -1 Then
            PickOneExcelFile = .SelectedItems(1)
        Else
            PickOneExcelFile = vbNullString
        End If
    End With
End Function

Private Function PickMultipleExcelFiles(ByVal dialogTitle As String) As Collection

    Dim fd As Object
    Dim selectedFiles As New Collection
    Dim item As Variant

    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = dialogTitle
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add U("0045,0078,0063,0065,006C,6587,4EF6"), "*.xls;*.xlsx;*.xlsm;*.xlsb"

        If .Show <> -1 Then
            Set PickMultipleExcelFiles = Nothing
            Exit Function
        End If

        For Each item In .SelectedItems
            selectedFiles.Add CStr(item)
        Next item
    End With

    Set PickMultipleExcelFiles = selectedFiles
End Function

Private Function PickFolder(ByVal dialogTitle As String) As String

    Dim fd As Object

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    With fd
        .Title = dialogTitle
        .AllowMultiSelect = False

        If .Show = -1 Then
            PickFolder = .SelectedItems(1)
        Else
            PickFolder = vbNullString
        End If
    End With
End Function

'====================================================================
' locale-safe
'====================================================================

Private Function ReplaceLinkByAnchor( _
    ByVal wb As Workbook, _
    ByVal anchorSheet As String, _
    ByVal anchorCell As String, _
    ByVal newSourceFile As String, _
    ByRef importLog As String) As Boolean

    Dim oldLink As String
    Dim changeDetail As String

    oldLink = GetLinkSourceFromAnchor(wb, anchorSheet, anchorCell)

    If oldLink = vbNullString Then
        ReplaceLinkByAnchor = False
        Exit Function
    End If

    If Not TryChangeWorkbookLink( _
        wb, oldLink, newSourceFile, xlLinkTypeExcelLinks, changeDetail) Then

        Err.Raise vbObjectError + 1713, , changeDetail
    End If

    AppendLog importLog, _
        anchorSheet & "!" & anchorCell & U("FF1A") & vbCrLf & _
        U("0020,0020,65E7,6E90,003D") & oldLink & vbCrLf & _
        U("0020,0020,65B0,6E90,003D") & newSourceFile

    If changeDetail <> vbNullString Then
        AppendLog importLog, U("0020,0020,56DE,9000,65E5,5FD7,003D") & changeDetail
    End If

    ReplaceLinkByAnchor = True
End Function

Private Function GetLinkSourceFromAnchor( _
    ByVal wb As Workbook, _
    ByVal anchorSheet As String, _
    ByVal anchorCell As String) As String

    Dim formulaText As String
    Dim token As String
    Dim leftBracket As Long
    Dim rightBracket As Long
    Dim links As Variant
    Dim i As Long
    Dim normalizedLink As String
    Dim normalizedToken As String

    If Not WorksheetExists(wb, anchorSheet) Then Exit Function

    formulaText = wb.Worksheets(anchorSheet).Range(anchorCell).Formula

    leftBracket = InStr(1, formulaText, "[", vbTextCompare)
    rightBracket = InStr(leftBracket + 1, formulaText, "]", vbTextCompare)

    If leftBracket = 0 Or rightBracket = 0 Then Exit Function

    token = Mid$(formulaText, leftBracket + 1, rightBracket - leftBracket - 1)
    links = wb.LinkSources(Type:=xlLinkTypeExcelLinks)

    If IsEmpty(links) Then Exit Function

    ' locale-safe
    If IsNumeric(token) Then
        i = CLng(token)

        If i >= LBound(links) And i <= UBound(links) Then
            GetLinkSourceFromAnchor = CStr(links(i))
            Exit Function
        End If
    End If

    normalizedToken = NormalizeLinkText(token)

    For i = LBound(links) To UBound(links)
        normalizedLink = NormalizeLinkText(CStr(links(i)))

        If InStr(1, normalizedLink, normalizedToken, vbTextCompare) > 0 Then
            GetLinkSourceFromAnchor = CStr(links(i))
            Exit Function
        End If
    Next i
End Function

Private Sub ImportTestResultFiles( _
    ByVal wbReport As Workbook, _
    ByVal files As Collection, _
    ByVal updatedTypes As Object, _
    ByRef importLog As String, _
    ByRef issueLog As String)

    Dim fileItem As Variant
    Dim sourceWb As Workbook
    Dim matchedCount As Long
    Dim fileMatched As Boolean
    Dim filePath As String
    Dim sourceSheets As Object
    Dim sourceSheet As Worksheet

    For Each fileItem In files

        filePath = CStr(fileItem)
        fileMatched = False

        On Error GoTo FileOpenError

        Set sourceWb = modOfficeSafety.OpenWorkbookSafely( _
            filePath, 0, True, True, False, False)

        ' Index the source sheet names once (trimmed, case-insensitive).
        Set sourceSheets = CreateObject("Scripting.Dictionary")
        sourceSheets.CompareMode = vbTextCompare
        For Each sourceSheet In sourceWb.Worksheets
            sourceSheets(Trim$(sourceSheet.Name)) = True
        Next sourceSheet

        ' locale-safe
        If sourceSheets.Exists(Trim$("Gasoline(E0) 4Phase")) Then

            If ReplaceLinkByAnchor(wbReport, ANCHOR_WLTC_GAS_SHEET, _
                ANCHOR_WLTC_GAS_CELL, filePath, importLog) Then
                updatedTypes(U("0057,004C,0054,0043,6C7D,6CB9")) = True
                fileMatched = True
            End If

            If ReplaceLinkByAnchor(wbReport, U("65B0,8BB0,5F55,5355"), _
                ANCHOR_RAW_TEST_CELL, filePath, importLog) Then
                updatedTypes(U("539F,59CB,8BD5,9A8C,6587,4EF6")) = True
            End If
        End If

        ' locale-safe
        If sourceSheets.Exists(Trim$("Diesel 4Phase")) Then
            If ReplaceLinkByAnchor(wbReport, ANCHOR_WLTC_DIESEL_SHEET, _
                ANCHOR_WLTC_DIESEL_CELL, filePath, importLog) Then
                updatedTypes(U("0057,004C,0054,0043,67F4,6CB9")) = True
                fileMatched = True
            End If
        End If

        ' locale-safe
        If sourceSheets.Exists(Trim$("Gasoline")) Then
            If ReplaceLinkByAnchor(wbReport, ANCHOR_NEDC_GAS_SHEET, _
                ANCHOR_NEDC_GAS_CELL, filePath, importLog) Then
                updatedTypes(U("004E,0045,0044,0043,6C7D,6CB9")) = True
                fileMatched = True
            End If
        End If

        ' locale-safe
        If sourceSheets.Exists(Trim$("Diesel")) Then
            If ReplaceLinkByAnchor(wbReport, ANCHOR_NEDC_DIESEL_SHEET, _
                ANCHOR_NEDC_DIESEL_CELL, filePath, importLog) Then
                updatedTypes(U("004E,0045,0044,0043,67F4,6CB9")) = True
                fileMatched = True
            End If
        End If

        ' locale-safe
        If sourceSheets.Exists(Trim$("VETS Report")) Then
            If ReplaceLinkByAnchor(wbReport, ANCHOR_VETS_SHEET, _
                ANCHOR_VETS_CELL, filePath, importLog) Then
                updatedTypes("4#VETS") = True
                fileMatched = True
            End If
        End If

        ' locale-safe
        If sourceSheets.Exists(Trim$(U("8BD5,9A8C,7ED3,679C"))) Then
            If ReplaceLinkByAnchor(wbReport, U("6392,6C14"), _
                ANCHOR_HEV_CELL, filePath, importLog) Then
                updatedTypes(U("0048,0045,0056,8BD5,9A8C,7ED3,679C")) = True
                fileMatched = True
            End If
        End If

        sourceWb.Close SaveChanges:=False
        Set sourceWb = Nothing

        If fileMatched Then
            matchedCount = matchedCount + 1
        Else
            AppendLog issueLog, _
                U("8BD5,9A8C,7ED3,679C,6587,4EF6,672A,5339,914D,4EFB,4F55,5DF2,652F,6301,683C,5F0F,FF1A") & filePath
        End If

        GoTo NextFile

FileOpenError:
        AppendLog issueLog, _
            U("65E0,6CD5,6253,5F00,8BD5,9A8C,7ED3,679C,6587,4EF6,FF1A") & filePath & _
            U("FF1B,539F,56E0,FF1A") & Err.Description

        On Error Resume Next
        If Not sourceWb Is Nothing Then sourceWb.Close SaveChanges:=False
        Set sourceWb = Nothing
        Err.Clear
        On Error GoTo 0

NextFile:
    Next fileItem

    If matchedCount = 0 Then
        AppendLog issueLog, U("6CA1,6709,4EFB,4F55,8BD5,9A8C,7ED3,679C,6587,4EF6,6210,529F,5339,914D,3002")
    End If
End Sub

'====================================================================
' locale-safe
'====================================================================

Private Sub RefreshAndRecalculate(ByVal wb As Workbook)

    Dim links As Variant
    Dim i As Long
    Dim failureCount As Long
    Dim failureDetails As String
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String
    Dim refreshAllDetail As String

    On Error GoTo RefreshFailed

    links = wb.LinkSources(Type:=xlLinkTypeExcelLinks)

    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            On Error Resume Next
            Err.Clear
            wb.UpdateLink Name:=CStr(links(i)), Type:=xlLinkTypeExcelLinks

            If Err.Number <> 0 Then
                failureCount = failureCount + 1
                AppendLog failureDetails, CStr(links(i)) & " - " & Err.Description
            End If

            Err.Clear
            On Error GoTo RefreshFailed
        Next i
    End If

    If failureCount > 0 Then
        Err.Raise vbObjectError + 1711, , _
            U("5916,90E8,94FE,63A5,66F4,65B0,5931,8D25,FF1A") & vbCrLf & _
            BuildLogPreview(failureDetails)
    End If

    RunWorkbookRefreshAll wb, refreshAllDetail
    WaitForAsyncQueries

    Application.Calculation = xlCalculationManual
    RunFullRecalculation
    WaitForCalculationComplete

    Application.Calculation = xlCalculationManual
    Exit Sub

RefreshFailed:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description
    Err.Raise failureNumber, failureSource, failureText
End Sub

Private Function PrepareRecordFormForOutput( _
    ByVal wb As Workbook, _
    ByRef preparationLog As String) As Boolean

    Dim parameterWs As Worksheet
    Dim recordWs As Worksheet
    Dim coefficientA As Double
    Dim coefficientB As Double
    Dim coefficientC As Double
    Dim roadLoadChanged As Boolean

    On Error GoTo PreparationFailed

    Set recordWs = FindRecordFormWorksheet(wb)
    If recordWs Is Nothing Then
        AppendLog preparationLog, _
            U("672A,627E,5230,201C,65B0,8BB0,5F55,5355,201D,5DE5,4F5C,8868,FF0C,65E0,6CD5,586B,5145,9053,8DEF,963B,529B,3002")
        Exit Function
    End If

    ConfigureRecordFormPageSetup recordWs

    Set parameterWs = FindWorksheetByNormalizedName(wb, U("53C2,6570"))
    If parameterWs Is Nothing Then
        AppendLog preparationLog, _
            U("672A,627E,5230,201C,53C2,6570,201D,5DE5,4F5C,8868,FF0C,65E0,6CD5,8BFB,53D6,9053,8DEF,963B,529B,3002")
        Exit Function
    End If

    If Not ReadChina6RoadLoadCoefficients( _
        parameterWs, coefficientA, coefficientB, coefficientC) Then

        AppendLog preparationLog, _
            U("672A,80FD,4ECE,201C,53C2,6570,201D,8868,8BFB,53D6,5B8C,6574,7684,56FD,516D,9053,8DEF,963B,529B,0020,0041,002F,0042,002F,0043,3002")
        Exit Function
    End If

    If Not WriteRoadLoadToEveryRecordForm( _
        recordWs, coefficientA, coefficientB, coefficientC, roadLoadChanged) Then

        AppendLog preparationLog, _
            U("201C,65B0,8BB0,5F55,5355,201D,4E2D,672A,627E,5230,201C,76EE,6807,963B,529B,7CFB,6570,201D,9879,76EE,3002")
        Exit Function
    End If

    ' Recalculate only when at least one road-load target actually changed.
    ' Repeated print previews therefore do not trigger a full record-form recalc.
    If roadLoadChanged Then recordWs.Calculate

    PrepareRecordFormForOutput = True
    Exit Function

PreparationFailed:
    AppendLog preparationLog, _
        U("65B0,8BB0,5F55,5355,51C6,5907,5931,8D25,FF1A") & Err.Description
End Function

Private Sub ConfigureRecordFormPageSetup(ByVal ws As Worksheet)

    Dim setupKey As String
    Dim printCommunicationSuspended As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    setupKey = ws.Parent.FullName & "|" & ws.CodeName

    ' Page setup is stable during one Excel session. Reapplying it before every
    ' preview forces the printer driver to paginate the entire record form again.
    If StrComp(mRecordFormPageSetupKey, setupKey, vbBinaryCompare) = 0 Then Exit Sub

    On Error Resume Next
    Err.Clear
    Application.PrintCommunication = False
    printCommunicationSuspended = (Err.Number = 0)
    Err.Clear
    On Error GoTo SetupFailed

    ' Keep all existing manual page breaks, print area and Page Layout scaling.
    ' V74 changes paper/margins only; the worksheet's current Zoom or Fit-to-page
    ' mode remains exactly as configured by the user in Page Layout.
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlPortrait
        .LeftMargin = Application.CentimetersToPoints(0.7)
        .RightMargin = Application.CentimetersToPoints(0.7)
        .TopMargin = Application.CentimetersToPoints(0.7)
        .BottomMargin = Application.CentimetersToPoints(0.7)
        .HeaderMargin = Application.CentimetersToPoints(0.3)
        .FooterMargin = Application.CentimetersToPoints(0.3)
        .CenterHorizontally = True
        .CenterVertically = False
        .Order = xlDownThenOver
    End With

    If printCommunicationSuspended Then Application.PrintCommunication = True
    mRecordFormPageSetupKey = setupKey
    Exit Sub

SetupFailed:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    On Error Resume Next
    If printCommunicationSuspended Then Application.PrintCommunication = True
    On Error GoTo 0

    Err.Raise failureNumber, failureSource, failureText
End Sub

Private Function ReadChina6RoadLoadCoefficients( _
    ByVal parameterWs As Worksheet, _
    ByRef coefficientA As Double, _
    ByRef coefficientB As Double, _
    ByRef coefficientC As Double) As Boolean

    Dim usedArea As Range
    Dim oneCell As Range
    Dim anchorRow As Long
    Dim sourceRow As Long
    Dim firstColumn As Long
    Dim lastColumn As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim rowHasChina6 As Boolean

    Set usedArea = parameterWs.UsedRange
    firstColumn = usedArea.Column
    lastColumn = usedArea.Column + usedArea.Columns.Count - 1

    For Each oneCell In usedArea.Cells
        If Not IsError(oneCell.Value) Then
            If InStr(1, Trim$(CStr(oneCell.Value2)), _
                     U("9053,8DEF,963B,529B"), vbTextCompare) > 0 Then
                anchorRow = oneCell.Row
                Exit For
            End If
        End If
    Next oneCell

    If anchorRow = 0 Then Exit Function

    sourceRow = anchorRow

    For rowIndex = anchorRow To _
        Application.Min(anchorRow + 5, usedArea.Row + usedArea.Rows.Count - 1)

        rowHasChina6 = False

        For columnIndex = firstColumn To lastColumn
            If Not IsError(parameterWs.Cells(rowIndex, columnIndex).Value) Then
                If InStr(1, Trim$(CStr(parameterWs.Cells(rowIndex, columnIndex).Value2)), _
                         U("56FD,516D"), vbTextCompare) > 0 Then
                    rowHasChina6 = True
                    Exit For
                End If
            End If
        Next columnIndex

        If rowHasChina6 Then
            sourceRow = rowIndex
            Exit For
        End If
    Next rowIndex

    If Not FindRoadLoadCoefficientOnRow( _
        parameterWs, sourceRow, firstColumn, lastColumn, "A", coefficientA) Then Exit Function

    If Not FindRoadLoadCoefficientOnRow( _
        parameterWs, sourceRow, firstColumn, lastColumn, "B", coefficientB) Then Exit Function

    If Not FindRoadLoadCoefficientOnRow( _
        parameterWs, sourceRow, firstColumn, lastColumn, "C", coefficientC) Then Exit Function

    ReadChina6RoadLoadCoefficients = True
End Function

Private Function FindRoadLoadCoefficientOnRow( _
    ByVal ws As Worksheet, _
    ByVal sourceRow As Long, _
    ByVal firstColumn As Long, _
    ByVal lastColumn As Long, _
    ByVal coefficientName As String, _
    ByRef coefficientValue As Double) As Boolean

    Dim columnIndex As Long
    Dim offsetIndex As Long
    Dim cellText As String
    Dim adjacentValue As Variant

    For columnIndex = firstColumn To lastColumn
        If Not IsError(ws.Cells(sourceRow, columnIndex).Value) Then
            cellText = Trim$(CStr(ws.Cells(sourceRow, columnIndex).Value2))

            If TryExtractNamedRoadLoadCoefficient( _
                cellText, coefficientName, coefficientValue) Then

                FindRoadLoadCoefficientOnRow = True
                Exit Function
            End If

            If IsRoadLoadCoefficientLabel(cellText, coefficientName) Then
                For offsetIndex = 1 To 5
                    If columnIndex + offsetIndex > lastColumn Then Exit For

                    adjacentValue = ws.Cells(sourceRow, columnIndex + offsetIndex).Value2
                    If TryParseRoadLoadCellValue( _
                        adjacentValue, coefficientValue) Then

                        FindRoadLoadCoefficientOnRow = True
                        Exit Function
                    End If
                Next offsetIndex
            End If
        End If
    Next columnIndex
End Function

Private Function TryExtractNamedRoadLoadCoefficient( _
    ByVal sourceText As String, _
    ByVal coefficientName As String, _
    ByRef coefficientValue As Double) As Boolean

    Dim normalizedText As String
    Dim valueText As String

    normalizedText = UCase$(Trim$(sourceText))
    normalizedText = Replace(normalizedText, vbTab, vbNullString)
    normalizedText = Replace(normalizedText, " ", vbNullString)
    normalizedText = Replace(normalizedText, ChrW$(160), vbNullString)
    normalizedText = Replace(normalizedText, U("3000"), vbNullString)
    normalizedText = Replace(normalizedText, U("FF1A"), ":")
    normalizedText = Replace(normalizedText, "=", ":")

    If Left$(normalizedText, 2) <> UCase$(coefficientName) & ":" Then Exit Function

    valueText = Mid$(normalizedText, 3)
    If TryParseRoadLoadNumber(valueText, coefficientValue) Then
        TryExtractNamedRoadLoadCoefficient = True
    End If
End Function

Private Function TryParseRoadLoadNumber( _
    ByVal sourceText As String, _
    ByRef coefficientValue As Double) As Boolean

    Static regexObject As Object
    Dim matches As Object
    Dim normalizedText As String

    normalizedText = Replace(sourceText, ",", vbNullString)
    normalizedText = Replace(normalizedText, U("FF0C"), vbNullString)

    If regexObject Is Nothing Then
        Set regexObject = CreateObject("VBScript.RegExp")
        regexObject.Global = False
        regexObject.IgnoreCase = True
        regexObject.Pattern = "[-+]?[0-9]+([.][0-9]+)?"
    End If

    Set matches = regexObject.Execute(normalizedText)
    If matches.Count > 0 Then
        coefficientValue = Val(matches(0).Value)
        TryParseRoadLoadNumber = True
    End If
End Function

Private Function TryParseRoadLoadCellValue( _
    ByVal sourceValue As Variant, _
    ByRef coefficientValue As Double) As Boolean

    Static regexObject As Object
    Dim normalizedText As String

    If IsError(sourceValue) Or IsEmpty(sourceValue) Then Exit Function

    If VarType(sourceValue) <> vbString Then
        If IsNumeric(sourceValue) Then
            coefficientValue = CDbl(sourceValue)
            TryParseRoadLoadCellValue = True
        End If
        Exit Function
    End If

    normalizedText = Trim$(CStr(sourceValue))
    normalizedText = Replace(normalizedText, " ", vbNullString)
    normalizedText = Replace(normalizedText, ",", vbNullString)
    normalizedText = Replace(normalizedText, U("FF0C"), vbNullString)

    If regexObject Is Nothing Then
        Set regexObject = CreateObject("VBScript.RegExp")
        regexObject.Global = False
        regexObject.IgnoreCase = True
        regexObject.Pattern = "^[-+]?[0-9]+([.][0-9]+)?$"
    End If

    If regexObject.Test(normalizedText) Then
        coefficientValue = Val(normalizedText)
        TryParseRoadLoadCellValue = True
    End If
End Function

Private Function IsRoadLoadCoefficientLabel( _
    ByVal sourceText As String, _
    ByVal coefficientName As String) As Boolean

    Dim normalizedText As String

    normalizedText = UCase$(Trim$(sourceText))
    normalizedText = Replace(normalizedText, vbTab, vbNullString)
    normalizedText = Replace(normalizedText, " ", vbNullString)
    normalizedText = Replace(normalizedText, ChrW$(160), vbNullString)
    normalizedText = Replace(normalizedText, U("3000"), vbNullString)
    normalizedText = Replace(normalizedText, U("FF1A"), ":")

    IsRoadLoadCoefficientLabel = _
        (normalizedText = UCase$(coefficientName) Or _
         normalizedText = UCase$(coefficientName) & ":")
End Function

Private Function WriteRoadLoadToEveryRecordForm( _
    ByVal recordWs As Worksheet, _
    ByVal coefficientA As Double, _
    ByVal coefficientB As Double, _
    ByVal coefficientC As Double, _
    ByRef valuesChanged As Boolean) As Boolean

    Dim lastRow As Long
    Dim rowIndex As Long
    Dim targetText As String
    Dim targetCount As Long
    Dim roadLoadValueArea As Range
    Dim displayText As String

    valuesChanged = False
    displayText = BuildRoadLoadDisplayText( _
        coefficientA, coefficientB, coefficientC)
    lastRow = recordWs.UsedRange.Row + recordWs.UsedRange.Rows.Count - 1

    For rowIndex = 1 To lastRow
        If Not IsError(recordWs.Cells(rowIndex, "B").Value) Then
            targetText = Trim$(CStr(recordWs.Cells(rowIndex, "B").Value2))

            If InStr(1, targetText, _
                     U("76EE,6807,963B,529B,7CFB,6570"), vbTextCompare) > 0 Then

                Set roadLoadValueArea = recordWs.Cells(rowIndex, "H").MergeArea

                If roadLoadValueArea.Column = 8 And _
                   roadLoadValueArea.Columns.Count >= 10 Then

                    If StrComp(CStr(recordWs.Cells(rowIndex, "H").Value2), _
                               displayText, vbBinaryCompare) <> 0 Then
                        recordWs.Cells(rowIndex, "H").Value = displayText
                        valuesChanged = True
                    End If
                Else
                    If WriteRoadLoadNumericCell( _
                        recordWs.Cells(rowIndex, "I"), coefficientA) Then
                        valuesChanged = True
                    End If
                    If WriteRoadLoadNumericCell( _
                        recordWs.Cells(rowIndex, "M"), coefficientB) Then
                        valuesChanged = True
                    End If
                    If WriteRoadLoadNumericCell( _
                        recordWs.Cells(rowIndex, "R"), coefficientC) Then
                        valuesChanged = True
                    End If
                End If

                targetCount = targetCount + 1
            End If
        End If
    Next rowIndex

    WriteRoadLoadToEveryRecordForm = (targetCount > 0)
End Function

Private Function WriteRoadLoadNumericCell( _
    ByVal targetCell As Range, _
    ByVal coefficientValue As Double) As Boolean

    Dim currentValue As Variant

    currentValue = targetCell.Value2

    If IsNumeric(currentValue) Then
        If Abs(CDbl(currentValue) - coefficientValue) < 0.000000001 Then
            If StrComp(targetCell.NumberFormat, "0.#####", vbBinaryCompare) = 0 Then
                Exit Function
            End If
        End If
    End If

    targetCell.Value2 = coefficientValue
    targetCell.NumberFormat = "0.#####"
    WriteRoadLoadNumericCell = True
End Function

Private Function BuildRoadLoadDisplayText( _
    ByVal coefficientA As Double, _
    ByVal coefficientB As Double, _
    ByVal coefficientC As Double) As String

    BuildRoadLoadDisplayText = _
        "A" & U("FF1A") & Format$(coefficientA, "0.#####") & " N    " & _
        "B" & U("FF1A") & Format$(coefficientB, "0.#####") & " N/(km/h)    " & _
        "C" & U("FF1A") & Format$(coefficientC, "0.#####") & " N/(km/h)2"
End Function

Private Function TryGetApplicationBooleanProperty( _
    ByVal propertyName As String, _
    ByRef propertyValue As Boolean) As Boolean

    Dim rawValue As Variant

    On Error Resume Next
    Err.Clear
    rawValue = CallByName(Application, propertyName, VbGet)

    If Err.Number = 0 Then
        propertyValue = CBool(rawValue)
        TryGetApplicationBooleanProperty = True
    End If

    Err.Clear
    On Error GoTo 0
End Function

Private Sub TrySetApplicationBooleanProperty( _
    ByVal propertyName As String, _
    ByVal propertyValue As Boolean)

    On Error Resume Next
    Err.Clear
    CallByName Application, propertyName, VbLet, propertyValue
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub RunFullRecalculation()

    Dim rebuildFailureNumber As Long
    Dim rebuildFailureDescription As String
    Dim fullFailureNumber As Long
    Dim fullFailureDescription As String

    On Error Resume Next
    Err.Clear
    CallByName Application, "CalculateFullRebuild", VbMethod
    rebuildFailureNumber = Err.Number
    rebuildFailureDescription = Err.Description
    Err.Clear

    If rebuildFailureNumber = 0 Then
        On Error GoTo 0
        Exit Sub
    End If

    CallByName Application, "CalculateFull", VbMethod
    fullFailureNumber = Err.Number
    fullFailureDescription = Err.Description
    Err.Clear

    If fullFailureNumber = 0 Then
        On Error GoTo 0
        Exit Sub
    End If

    Application.Calculate
    fullFailureNumber = Err.Number
    If Err.Description <> vbNullString Then _
        fullFailureDescription = Err.Description
    Err.Clear
    On Error GoTo 0

    If fullFailureNumber <> 0 Then
        Err.Raise fullFailureNumber, , _
            fullFailureDescription & U("FF1B,0043,0061,006C,0063,0075,006C,0061,0074,0065,0046,0075,006C,006C,0052,0065,0062,0075,0069,006C,0064,5931,8D25,FF1A") & _
            CStr(rebuildFailureNumber) & " - " & rebuildFailureDescription
    End If
End Sub

Private Function TryGetCalculationState( _
    ByRef calculationStateValue As Long) As Boolean

    Dim rawValue As Variant

    On Error Resume Next
    Err.Clear
    rawValue = CallByName(Application, "CalculationState", VbGet)

    If Err.Number = 0 Then
        calculationStateValue = CLng(rawValue)
        TryGetCalculationState = True
    End If

    Err.Clear
    On Error GoTo 0
End Function

Private Sub WaitForAsyncQueries()

    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    ' CalculateUntilAsyncQueriesDone is unavailable in some older Excel
    ' object libraries. Error 438 means "not supported" and is harmless.
    On Error Resume Next
    Err.Clear
    CallByName Application, "CalculateUntilAsyncQueriesDone", VbMethod
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description
    Err.Clear
    On Error GoTo 0

    If failureNumber <> 0 And failureNumber <> 438 Then
        Err.Raise failureNumber, failureSource, failureText
    End If
End Sub

Private Function RunWorkbookRefreshAll( _
    ByVal wb As Workbook, _
    ByRef detailText As String) As Boolean

    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureDescription As String

    detailText = vbNullString

    On Error Resume Next
    Err.Clear
    CallByName wb, "RefreshAll", VbMethod
    failureNumber = Err.Number
    failureSource = Err.Source
    failureDescription = Err.Description
    Err.Clear
    On Error GoTo 0

    If failureNumber = 0 Then
        RunWorkbookRefreshAll = True
        Exit Function
    End If

    If failureNumber = 438 Then
        detailText = CStr(failureNumber) & " - " & failureDescription
        Exit Function
    End If

    Err.Raise failureNumber, failureSource, failureDescription
End Function

Private Sub WaitForCalculationComplete()

    Dim startedAt As Date
    Dim calculationStateValue As Long

    ' Some compatible VBA hosts do not expose CalculationState. In that
    ' case the calculation command itself has already run, so do not turn
    ' an optional status property into error 438.
    If Not TryGetCalculationState(calculationStateValue) Then
        DoEvents
        Exit Sub
    End If

    startedAt = Now

    Do While calculationStateValue <> xlDone
        DoEvents

        If DateDiff("s", startedAt, Now) >= CALCULATION_WAIT_TIMEOUT_SECONDS Then
            Err.Raise vbObjectError + 1712, , _
                U("7B49,5F85,0045,0078,0063,0065,006C,8BA1,7B97,5B8C,6210,8D85,65F6,FF0C,5DF2,505C,6B62,751F,6210,3002")
        End If

        If Not TryGetCalculationState(calculationStateValue) Then Exit Do
    Loop
End Sub

'====================================================================
' locale-safe
'====================================================================

Private Sub CheckCoreParameters( _
    ByVal wb As Workbook, _
    ByRef issueLog As String)

    CheckRequiredCell wb, U("53C2,6570"), "H6", U("4EFB,52A1,5355,7F16,53F7"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H9", U("53D7,68C0,5355,4F4D"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H14", U("8F66,8F86,7C7B,578B"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H15", U("6837,54C1,540D,79F0"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H16", U("6837,54C1,578B,53F7"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H21", U("6574,5907,8D28,91CF"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H22", U("6D4B,8BD5,8D28,91CF"), issueLog
    CheckRequiredCell wb, U("53C2,6570"), "H31", U("53D1,52A8,673A,578B,53F7"), issueLog
End Sub

Private Sub CheckImportedResultData( _
    ByVal wb As Workbook, _
    ByVal updatedTypes As Object, _
    ByRef issueLog As String)

    Dim dateOutputRange As Range
    Dim validateDateOutput As Boolean

    If WorksheetExists(wb, "DATE") Then
        If wb.Worksheets("DATE").Visible = xlSheetVisible Then
            Set dateOutputRange = GetEffectiveReportOutputRange(wb.Worksheets("DATE"))
            If Not dateOutputRange Is Nothing Then
                validateDateOutput = True
            End If
        End If
    End If

    ' Imported helper data is checked only when it belongs to a visible Page
    ' Layout output area. Hidden DATE sheets and non-print helper cells do not
    ' block report generation; visible report formulas remain checked separately.
    If validateDateOutput Then
        If updatedTypes.Exists(U("0057,004C,0054,0043,6C7D,6CB9")) Then
            CheckRequiredCell wb, "DATE", "P2", U("0057,004C,0054,0043,6C7D,6CB9,0056,0049,004E"), issueLog
            CheckRequiredCell wb, "DATE", "P5", U("0057,004C,0054,0043,6C7D,6CB9,8BD5,9A8C,65E5,671F"), issueLog
            CheckRequiredCell wb, "DATE", "P6", U("0057,004C,0054,0043,6C7D,6CB9,91CC,7A0B"), issueLog
            CheckRequiredRange wb, "DATE", "P10:P16", U("0057,004C,0054,0043,6C7D,6CB9,6392,653E,7ED3,679C"), issueLog
        End If

        If updatedTypes.Exists(U("0057,004C,0054,0043,67F4,6CB9")) Then
            CheckRequiredCell wb, "DATE", "T2", U("0057,004C,0054,0043,67F4,6CB9,0056,0049,004E"), issueLog
            CheckRequiredCell wb, "DATE", "T5", U("0057,004C,0054,0043,67F4,6CB9,8BD5,9A8C,65E5,671F"), issueLog
            CheckRequiredCell wb, "DATE", "T6", U("0057,004C,0054,0043,67F4,6CB9,91CC,7A0B"), issueLog
            CheckRequiredRange wb, "DATE", "T10:T16", U("0057,004C,0054,0043,67F4,6CB9,6392,653E,7ED3,679C"), issueLog
        End If

        If updatedTypes.Exists(U("004E,0045,0044,0043,6C7D,6CB9")) Then
            CheckRequiredCell wb, "DATE", "U2", U("004E,0045,0044,0043,6C7D,6CB9,0056,0049,004E"), issueLog
            CheckRequiredCell wb, "DATE", "U5", U("004E,0045,0044,0043,6C7D,6CB9,8BD5,9A8C,65E5,671F"), issueLog
            CheckRequiredRange wb, "DATE", "U10:U15", U("004E,0045,0044,0043,6C7D,6CB9,7ED3,679C"), issueLog
        End If

        If updatedTypes.Exists(U("004E,0045,0044,0043,67F4,6CB9")) Then
            CheckRequiredCell wb, "DATE", "V2", U("004E,0045,0044,0043,67F4,6CB9,0056,0049,004E"), issueLog
            CheckRequiredCell wb, "DATE", "V5", U("004E,0045,0044,0043,67F4,6CB9,8BD5,9A8C,65E5,671F"), issueLog
            CheckRequiredRange wb, "DATE", "V10:V16", U("004E,0045,0044,0043,67F4,6CB9,7ED3,679C"), issueLog
        End If

        If updatedTypes.Exists("4#VETS") Then
            CheckRequiredCell wb, "DATE", "W2", U("0034,0023,8BD5,9A8C,0056,0049,004E"), issueLog
            CheckRequiredCell wb, "DATE", "W5", U("0034,0023,8BD5,9A8C,65E5,671F"), issueLog
            CheckRequiredRange wb, "DATE", "W10:W16", U("0034,0023,8BD5,9A8C,7ED3,679C"), issueLog
        End If
    End If

    If updatedTypes.Exists(U("0048,0045,0056,8BD5,9A8C,7ED3,679C")) Then
        CheckRequiredRange wb, U("6392,6C14"), "K96:K102", U("6392,6C14,6C61,67D3,7269,7ED3,679C"), issueLog
        CheckRequiredRange wb, U("6392,6C14"), "K109:W109", U("0043,004F,0032,5206,9636,6BB5,53CA,7EFC,5408,7ED3,679C"), issueLog
    End If
End Sub

' 扫描各工作表可见输出区内的公式错误，返回错误个数。
' formulaErrors 省略时，逐条错误写入 issueLog（每表最多列 20 条，其余只报个数）；
' 传入时全部逐条收进该集合、不写 issueLog，元素为
' Array(工作表名, 锚点地址, 显示区域地址, 显示文本)。
Private Function CheckFormulaErrors( _
    ByVal wb As Workbook, _
    ByRef issueLog As String, _
    Optional ByVal formulaErrors As Collection = Nothing) As Long

    Dim ws As Worksheet
    Dim validationRange As Range
    Dim errorCells As Range
    Dim cell As Range
    Dim displayArea As Range
    Dim shown As Long
    Dim countAll As Long
    Dim errorCellCount As Long

    Set mPdfConfigCache = CreateObject("Scripting.Dictionary")

    For Each ws In wb.Worksheets
        If ShouldCheckFormulaSheet(wb, ws.Name) Then
            Set validationRange = Nothing
            Set errorCells = Nothing

            On Error Resume Next
            Set validationRange = GetEffectiveReportOutputRange(ws)
            If Not validationRange Is Nothing Then
                Set validationRange = Intersect(validationRange, ws.UsedRange)
            End If
            On Error GoTo 0

            ' A hidden sheet or a sheet with no effective output area is not
            ' part of the generated report and therefore cannot block export.
            If Not validationRange Is Nothing Then
                On Error Resume Next
                Set errorCells = validationRange.SpecialCells( _
                    Type:=xlCellTypeFormulas, _
                    Value:=xlErrors)
                On Error GoTo 0
            End If

            If Not errorCells Is Nothing Then
                errorCellCount = 0
                shown = 0

                For Each cell In errorCells.Cells
                    ' SpecialCells 可能返回合并区域里的每个单元格；公式与错误只属于左上角
                    ' 的锚点。输出资格按整块合并区域判定，因此只看锚点不会漏掉错误。
                    If cell.MergeCells Then
                        Set displayArea = cell.MergeArea
                        If cell.Address <> displayArea.Cells(1, 1).Address Then _
                            GoTo NextFormulaErrorCell
                    Else
                        Set displayArea = cell
                    End If

                    If IsRangeEligibleForReportOutput(ws, cell) Then
                        errorCellCount = errorCellCount + 1
                        If Not formulaErrors Is Nothing Then
                            formulaErrors.Add Array(ws.Name, cell.Address(False, False), _
                                displayArea.Address(False, False), CStr(cell.Text))
                        ElseIf shown < 20 Then
                            AppendLog issueLog, _
                                FormulaErrorLogText(ws.Name, cell.Address(False, False), _
                                    CStr(cell.Text))
                            shown = shown + 1
                        End If
                    End If
NextFormulaErrorCell:
                Next cell

                countAll = countAll + errorCellCount
                If formulaErrors Is Nothing And errorCellCount > 20 Then
                    AppendLog issueLog, _
                        U("5DE5,4F5C,8868,201C") & ws.Name & U("201D,8FD8,6709") & _
                        (errorCellCount - 20) & U("4E2A,516C,5F0F,9519,8BEF,672A,9010,9879,5217,51FA,3002")
                End If
            End If
        End If
    Next ws

    CheckFormulaErrors = countAll
End Function

' 一条公式错误的日志文案：“公式错误：表名!地址 = 显示文本”
Private Function FormulaErrorLogText( _
    ByVal sheetName As String, _
    ByVal cellAddress As String, _
    ByVal displayText As String) As String

    FormulaErrorLogText = U("516C,5F0F,9519,8BEF,FF1A") & sheetName & "!" & _
        cellAddress & " = " & displayText
End Function

' 出具前检查：填充记录单道路阻力、核对必填参数并扫描可见输出区的公式错误。
' 返回公式错误个数；其余问题写入 validationLog。formulaErrors 的含义同 CheckFormulaErrors。
' 调用方需处于自动计算模式：写入道路阻力后，引用记录单的公式才会随之重算。
Private Function RunPreExportValidation( _
    ByVal wb As Workbook, _
    ByRef validationLog As String, _
    Optional ByVal formulaErrors As Collection = Nothing) As Long

    PrepareRecordFormForOutput wb, validationLog
    CheckCoreParameters wb, validationLog
    RunPreExportValidation = CheckFormulaErrors(wb, validationLog, formulaErrors)
End Function

Private Function ShouldCheckFormulaSheet( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Boolean

    If Not WorksheetExists(wb, sheetName) Then Exit Function
    If wb.Worksheets(sheetName).Visible <> xlSheetVisible Then Exit Function

    If sheetName = U("53C2,6570") Then
        ShouldCheckFormulaSheet = True
        Exit Function
    End If

    ShouldCheckFormulaSheet = IsConfiguredForPdf(wb, sheetName)
End Function

Private Sub CheckRequiredCell( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String, _
    ByVal itemName As String, _
    ByRef issueLog As String)

    Dim ws As Worksheet
    Dim targetCell As Range

    If Not WorksheetExists(wb, sheetName) Then
        AppendLog issueLog, U("7F3A,5C11,5DE5,4F5C,8868,FF1A,201C") & sheetName & U("201D,3002")
        Exit Sub
    End If

    Set ws = wb.Worksheets(sheetName)
    If ws.Visible <> xlSheetVisible Then Exit Sub

    On Error GoTo InvalidTarget
    Set targetCell = ws.Range(cellAddress)
    If Not IsRangeEligibleForReportOutput(ws, targetCell) Then Exit Sub

    If Not CellHasValidValue(targetCell) Then
        AppendLog issueLog, _
            U("5FC5,586B,9879,4E3A,7A7A,6216,9519,8BEF,FF1A") & itemName & _
            U("FF08") & sheetName & "!" & cellAddress & U("FF09")
    End If
    Exit Sub

InvalidTarget:
    ' Invalid or non-output addresses are outside the report-validation scope.
End Sub

Private Sub CheckRequiredRange( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal rangeAddress As String, _
    ByVal itemName As String, _
    ByRef issueLog As String)

    Dim ws As Worksheet
    Dim rng As Range
    Dim cell As Range
    Dim invalidCount As Long
    Dim eligibleCount As Long

    If Not WorksheetExists(wb, sheetName) Then
        AppendLog issueLog, U("7F3A,5C11,5DE5,4F5C,8868,FF1A,201C") & sheetName & U("201D,3002")
        Exit Sub
    End If

    Set ws = wb.Worksheets(sheetName)
    If ws.Visible <> xlSheetVisible Then Exit Sub

    On Error GoTo InvalidTarget
    Set rng = ws.Range(rangeAddress)

    For Each cell In rng.Cells
        If IsRangeEligibleForReportOutput(ws, cell) Then
            eligibleCount = eligibleCount + 1
            If Not CellHasValidValue(cell) Then invalidCount = invalidCount + 1
        End If
    Next cell

    If eligibleCount = 0 Then Exit Sub

    If invalidCount > 0 Then
        AppendLog issueLog, _
            U("6570,636E,533A,57DF,4E3A,7A7A,6216,5305,542B,9519,8BEF,FF1A") & itemName & _
            U("FF08") & sheetName & "!" & rangeAddress & U("FF0C,65E0,6548,5355,5143,683C,6570,FF1A") & _
            CStr(invalidCount) & U("FF09")
    End If
    Exit Sub

InvalidTarget:
    ' Invalid or non-output ranges are outside the report-validation scope.
End Sub

Private Function CellHasValidValue(ByVal targetCell As Range) As Boolean

    Dim valueText As String

    If IsError(targetCell.Value) Then Exit Function
    If IsEmpty(targetCell.Value) Then Exit Function

    valueText = Trim$(CStr(targetCell.Value2))

    If valueText = vbNullString Then Exit Function
    If valueText = "-" Or valueText = "--" Or valueText = U("2014") Or valueText = U("2014,2014") Then Exit Function

    CellHasValidValue = True
End Function

'====================================================================
' locale-safe
'====================================================================

Private Sub InsertVehiclePhotos( _
    ByVal wb As Workbook, _
    ByVal photoFolder As String, _
    ByRef photoLog As String)

    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim sheetName As String
    Dim targetReportName As String
    Dim photoMode As String
    Dim headerCell As String
    Dim configuredLeftArea As String
    Dim configuredRightArea As String
    Dim leftArea As String
    Dim rightArea As String
    Dim leftKeywords As String
    Dim rightKeywords As String
    Dim leftPhoto As String
    Dim rightPhoto As String
    Dim allPhotos As Collection
    Dim ws As Worksheet

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    leftKeywords = CStr(settingsWs.Range("B3").Value)
    rightKeywords = CStr(settingsWs.Range("B4").Value)

    Set allPhotos = ListImageFiles(photoFolder)

    If allPhotos.Count = 0 Then
        AppendLog photoLog, U("7167,7247,6587,4EF6,5939,4E2D,6CA1,6709,627E,5230,004A,0050,0047,3001,004A,0050,0045,0047,3001,0050,004E,0047,6216,0042,004D,0050,56FE,7247,3002")
        Exit Sub
    End If

    leftPhoto = FindPhotoByKeywords(allPhotos, leftKeywords)
    rightPhoto = FindPhotoByKeywords(allPhotos, rightKeywords)

    If leftPhoto = vbNullString Then leftPhoto = CStr(allPhotos(1))

    If rightPhoto = vbNullString And allPhotos.Count >= 2 Then
        If StrComp(CStr(allPhotos(2)), leftPhoto, vbTextCompare) <> 0 Then
            rightPhoto = CStr(allPhotos(2))
        End If
    End If

    If rightPhoto = leftPhoto Then rightPhoto = vbNullString

    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        sheetName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        photoMode = Trim$(CStr(settingsWs.Cells(rowIndex, "C").Value))
        configuredLeftArea = Trim$(CStr(settingsWs.Cells(rowIndex, "F").Value))
        configuredRightArea = Trim$(CStr(settingsWs.Cells(rowIndex, "G").Value))

        If sheetName <> vbNullString And _
           ShouldInsertPhoto(wb, rowIndex, photoMode) Then

            If ResolvePhotoTargetConfiguration( _
                wb, sheetName, configuredLeftArea, configuredRightArea, _
                targetReportName, headerCell, leftArea, rightArea) Then

                Set ws = wb.Worksheets(targetReportName)

                If ws.Visible = xlSheetVisible Then
                    ReplaceAutoPhotosSafely ws, leftPhoto, rightPhoto, _
                        leftArea, rightArea
                End If
            Else
                AppendLog photoLog, _
                    BuildPhotoTargetWarning(wb, sheetName, targetReportName)
            End If
        End If

        Set ws = Nothing
        targetReportName = vbNullString
        headerCell = vbNullString
        leftArea = vbNullString
        rightArea = vbNullString
    Next rowIndex
End Sub

Private Function ShouldInsertPhoto( _
    ByVal wb As Workbook, _
    ByVal configRow As Long, _
    ByVal photoMode As String) As Boolean

    Select Case LCase$(Trim$(photoMode))
        Case U("662F"), "yes", "y", "1", "true"
            ShouldInsertPhoto = True
        Case U("81EA,52A8")
            ShouldInsertPhoto = ShouldExportConfigRow(wb, configRow)
        Case Else
            ShouldInsertPhoto = False
    End Select
End Function

' Manual photo selection has priority over report-number-based automatic output.
' A selected photo should be inserted immediately so the operator can adjust
' the report layout before the final PDF is generated.  Only an explicit No
' setting disables insertion.  Whether a PDF is exported is still controlled
' separately by the report number on the Parameters sheet.
Private Function ShouldInsertSelectedPhoto( _
    ByVal photoMode As String, _
    ByVal leftPath As String, _
    ByVal rightPath As String) As Boolean

    If Trim$(leftPath) = vbNullString And Trim$(rightPath) = vbNullString Then
        ShouldInsertSelectedPhoto = False
        Exit Function
    End If

    Select Case LCase$(Trim$(photoMode))
        Case U("5426"), "no", "n", "0", "false"
            ShouldInsertSelectedPhoto = False
        Case Else
            ShouldInsertSelectedPhoto = True
    End Select
End Function

Private Sub InsertPictureIntoRange( _
    ByVal ws As Worksheet, _
    ByVal picturePath As String, _
    ByVal targetAddress As String, _
    ByVal shapeName As String)

    Dim targetRange As Range
    Dim pic As Object
    Dim widthRatio As Double
    Dim heightRatio As Double
    Dim scaleRatio As Double
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    If Trim$(picturePath) = vbNullString Then Exit Sub
    If Trim$(targetAddress) = vbNullString Then Exit Sub

    On Error GoTo InsertFailed

    If Not FilePathExists(picturePath) Then
        Err.Raise vbObjectError + 1410, , _
            U("7167,7247,6587,4EF6,4E0D,5B58,5728,FF1A") & picturePath
    End If

    Set targetRange = ws.Range(targetAddress)
    If targetRange Is Nothing Then
        Err.Raise vbObjectError + 1411, , _
            U("7167,7247,63D2,5165,533A,57DF,65E0,6548,FF1A") & targetAddress
    End If

    If targetRange.Width <= 0 Or targetRange.Height <= 0 Then
        Err.Raise vbObjectError + 1412, , _
            U("7167,7247,63D2,5165,533A,57DF,5C3A,5BF8,65E0,6548,FF1A") & targetAddress
    End If

    Set pic = ws.Shapes.AddPicture( _
        Filename:=picturePath, _
        LinkToFile:=msoFalse, _
        SaveWithDocument:=msoTrue, _
        Left:=targetRange.Left, _
        Top:=targetRange.Top, _
        Width:=-1, _
        Height:=-1)

    pic.Name = shapeName

    ' Preserve the original source path inside the embedded picture.
    On Error Resume Next
    pic.AlternativeText = PHOTO_SOURCE_META_PREFIX & picturePath
    Err.Clear
    On Error GoTo InsertFailed

    pic.LockAspectRatio = msoTrue

    ' Placement is optional. Invoke it late so an older object library cannot
    ' stop the project at compile time or block picture insertion at run time.
    On Error Resume Next
    CallByName pic, "Placement", VbLet, xlMoveAndSize
    Err.Clear
    On Error GoTo InsertFailed

    If pic.Width <= 0 Or pic.Height <= 0 Then
        Err.Raise vbObjectError + 1413, , _
            U("7167,7247,539F,59CB,5C3A,5BF8,65E0,6548,3002")
    End If

    widthRatio = targetRange.Width / pic.Width
    heightRatio = targetRange.Height / pic.Height

    If widthRatio < heightRatio Then
        scaleRatio = widthRatio
    Else
        scaleRatio = heightRatio
    End If

    If scaleRatio <= 0 Then
        Err.Raise vbObjectError + 1414, , _
            U("7167,7247,7F29,653E,6BD4,4F8B,65E0,6548,3002")
    End If

    ' LockAspectRatio is enabled, so changing Width scales both dimensions.
    pic.Width = pic.Width * scaleRatio
    pic.Left = targetRange.Left + (targetRange.Width - pic.Width) / 2
    pic.Top = targetRange.Top + (targetRange.Height - pic.Height) / 2
    Exit Sub

InsertFailed:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    On Error Resume Next
    If Not pic Is Nothing Then pic.Delete
    On Error GoTo 0

    Err.Raise failureNumber, failureSource, failureText
End Sub

Private Sub DeleteAutoPhotos(ByVal ws As Worksheet)

    Dim i As Long
    Dim allShapes As Object
    Dim oneShape As Object

    ' PERF: the Shapes collection and each item are resolved once instead of
    ' twice per iteration. The deleted shapes are exactly the same.
    Set allShapes = ws.Shapes

    For i = allShapes.Count To 1 Step -1
        Set oneShape = allShapes(i)
        If Left$(oneShape.Name, Len(PHOTO_PREFIX)) = PHOTO_PREFIX Then
            oneShape.Delete
        End If
    Next i
End Sub

Private Sub ReplaceAutoPhotosSafely( _
    ByVal ws As Worksheet, _
    ByVal leftPhoto As String, _
    ByVal rightPhoto As String, _
    ByVal leftArea As String, _
    ByVal rightArea As String)

    Const STAGING_PREFIX As String = "ER88_PHOTO_STAGE_"

    If Trim$(leftPhoto) = vbNullString And Trim$(rightPhoto) = vbNullString Then Exit Sub
    If leftPhoto <> vbNullString And Not FilePathExists(leftPhoto) Then
        Err.Raise vbObjectError + 1415, "ReplaceAutoPhotosSafely", _
            U("672A,627E,5230,914D,7F6E,7684,5DE6,4FA7,7167,7247,FF1A") & leftPhoto
    End If
    If rightPhoto <> vbNullString And Not FilePathExists(rightPhoto) Then
        Err.Raise vbObjectError + 1416, "ReplaceAutoPhotosSafely", _
            U("672A,627E,5230,914D,7F6E,7684,53F3,4FA7,7167,7247,FF1A") & rightPhoto
    End If

    On Error GoTo ReplaceFailed

    If rightPhoto = vbNullString Or leftPhoto = vbNullString Then
        If leftPhoto = vbNullString Then leftPhoto = rightPhoto
        InsertPictureIntoRange ws, leftPhoto, _
            RangeUnionAddress(leftArea, rightArea), STAGING_PREFIX & "ONE"
    Else
        InsertPictureIntoRange ws, leftPhoto, leftArea, STAGING_PREFIX & "LEFT"
        InsertPictureIntoRange ws, rightPhoto, rightArea, STAGING_PREFIX & "RIGHT"
    End If

    DeleteAutoPhotosExcept ws, STAGING_PREFIX
    If rightPhoto = vbNullString Or leftPhoto = vbNullString Then
        ws.Shapes(STAGING_PREFIX & "ONE").Name = PHOTO_PREFIX & "ONE"
    Else
        ws.Shapes(STAGING_PREFIX & "LEFT").Name = PHOTO_PREFIX & "LEFT"
        ws.Shapes(STAGING_PREFIX & "RIGHT").Name = PHOTO_PREFIX & "RIGHT"
    End If
    Exit Sub

ReplaceFailed:
    DeletePhotosWithPrefix ws, STAGING_PREFIX
    Err.Raise Err.Number, "ReplaceAutoPhotosSafely", Err.Description
End Sub

Private Sub DeletePhotosWithPrefix(ByVal ws As Worksheet, ByVal namePrefix As String)

    Dim i As Long

    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(namePrefix)) = namePrefix Then
            ws.Shapes(i).Delete
        End If
    Next i
End Sub

Private Sub DeleteAutoPhotosExcept(ByVal ws As Worksheet, ByVal retainedPrefix As String)

    Dim i As Long

    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(PHOTO_PREFIX)) = PHOTO_PREFIX And _
           (retainedPrefix = vbNullString Or _
            Left$(ws.Shapes(i).Name, Len(retainedPrefix)) <> retainedPrefix) Then

            ws.Shapes(i).Delete
        End If
    Next i
End Sub

Private Function ListImageFiles(ByVal folderPath As String) As Collection

    Dim files As New Collection
    Dim fileName As String
    Dim extensionName As String

    folderPath = RemoveTrailingSlash(folderPath)
    fileName = Dir(folderPath & "\*.*")

    Do While fileName <> vbNullString
        extensionName = LCase$(Mid$(fileName, InStrRev(fileName, ".") + 1))

        If extensionName = "jpg" Or extensionName = "jpeg" Or _
           extensionName = "png" Or extensionName = "bmp" Then
            files.Add folderPath & "\" & fileName
        End If

        fileName = Dir
    Loop

    Set ListImageFiles = files
End Function

Private Function FindPhotoByKeywords( _
    ByVal files As Collection, _
    ByVal keywordExpression As String) As String

    Dim keywords As Variant
    Dim keywordItem As Variant
    Dim fileItem As Variant
    Dim normalizedExpression As String

    normalizedExpression = Replace(keywordExpression, U("FF5C"), "|")
    keywords = Split(normalizedExpression, "|")

    For Each fileItem In files
        For Each keywordItem In keywords
            If Trim$(CStr(keywordItem)) <> vbNullString Then
                If InStr(1, GetFileName(CStr(fileItem)), _
                    Trim$(CStr(keywordItem)), vbTextCompare) > 0 Then

                    FindPhotoByKeywords = CStr(fileItem)
                    Exit Function
                End If
            End If
        Next keywordItem
    Next fileItem
End Function

Private Function RangeUnionAddress( _
    ByVal leftAddress As String, _
    ByVal rightAddress As String) As String

    Dim leftStart As String
    Dim rightEnd As String

    leftStart = Split(leftAddress, ":")(0)
    rightEnd = Split(rightAddress, ":")(1)
    RangeUnionAddress = leftStart & ":" & rightEnd
End Function

'====================================================================
' locale-safe
'====================================================================

Private Sub CreateArchiveWithoutLinks( _
    ByVal sourceWb As Workbook, _
    ByVal archivePath As String)

    Dim tempArchivePath As String
    Dim archiveWb As Workbook
    Dim oldDisplayAlerts As Boolean
    Dim failureNumber As Long
    Dim failureDescription As String

    oldDisplayAlerts = Application.DisplayAlerts
    On Error GoTo ArchiveFailed

    If Dir(archivePath) <> vbNullString Then
        Err.Raise vbObjectError + 1202, , _
            U("5F52,6863,76EE,6807,6587,4EF6,5DF2,5B58,5728,FF0C,4E0D,4F1A,8986,76D6,FF1A") & archivePath
    End If

    tempArchivePath = BuildUniqueTemporaryPath( _
        GetFolderPath(archivePath), _
        U("007E,5F52,6863,4E34,65F6,6587,4EF6,005F"), ".xlsm")

    SaveWorkbookCopyOrRaise sourceWb, tempArchivePath

    Set archiveWb = modOfficeSafety.OpenWorkbookSafely( _
        tempArchivePath, 0, False, True, False, False)

    BreakAllExcelLinks archiveWb
    RemoveArchiveExternalMetadata archiveWb
    VerifyArchiveWithoutExternalReferences archiveWb
    VerifyNoQueryCredentialCells archiveWb

    Application.DisplayAlerts = False
    SaveWorkbookAsOrRaise archiveWb, archivePath, _
        xlOpenXMLWorkbook
    VerifyNonEmptyFile archivePath, U("65E0,94FE,63A5,5F52,6863,7248")
    Application.DisplayAlerts = oldDisplayAlerts

    archiveWb.Close SaveChanges:=False
    DeleteFileIfExists tempArchivePath
    Exit Sub

ArchiveFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description

    On Error Resume Next
    Application.DisplayAlerts = oldDisplayAlerts
    If Not archiveWb Is Nothing Then archiveWb.Close SaveChanges:=False
    If tempArchivePath <> vbNullString Then DeleteFileIfExists tempArchivePath
    On Error GoTo 0

    Err.Raise failureNumber, , failureDescription
End Sub

Private Sub BreakAllExcelLinks(ByVal wb As Workbook)

    BreakLinksByType wb, xlLinkTypeExcelLinks
    BreakLinksByType wb, xlLinkTypeOLELinks
End Sub

Private Sub BreakLinksByType(ByVal wb As Workbook, ByVal linkType As XlLinkType)

    Dim links As Variant
    Dim i As Long

    On Error Resume Next
    links = wb.LinkSources(Type:=linkType)
    On Error GoTo 0
    If IsEmpty(links) Then Exit Sub

    For i = LBound(links) To UBound(links)
        wb.BreakLink Name:=CStr(links(i)), Type:=linkType
    Next i
End Sub

Private Sub RemoveArchiveExternalMetadata(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim oneShape As Object

    modReportPackage.RemoveReportPackageLogForArchive wb
    ScrubQueryCredentialCells wb

    For Each ws In wb.Worksheets
        On Error Resume Next
        ws.Hyperlinks.Delete
        For Each oneShape In ws.Shapes
            oneShape.AlternativeText = vbNullString
            oneShape.Title = vbNullString
        Next oneShape
        On Error GoTo 0
    Next ws

    ScrubArchiveStoredPathMetadata wb
End Sub

Private Sub ScrubArchiveStoredPathMetadata(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim oneCell As Range

    For Each ws In wb.Worksheets
        If IsArchivePathMetadataSheet(ws.Name) Then
            For Each oneCell In ws.UsedRange.Cells
                If Not IsError(oneCell.Value2) Then
                    If TextContainsStoredFilePath(CStr(oneCell.Value2)) Then
                        If oneCell.MergeCells Then
                            oneCell.MergeArea.ClearContents
                        Else
                            oneCell.ClearContents
                        End If
                    End If
                End If
            Next oneCell
        End If
    Next ws
End Sub

Private Function IsArchivePathMetadataSheet(ByVal sheetName As String) As Boolean

    IsArchivePathMetadataSheet = _
        (StrComp(sheetName, SETTINGS_SHEET, vbTextCompare) = 0 Or _
         StrComp(sheetName, LinkMapSheetName(), vbTextCompare) = 0 Or _
         StrComp(sheetName, PhotoMapSheetName(), vbTextCompare) = 0 Or _
         StrComp(sheetName, CHECK_SHEET, vbTextCompare) = 0 Or _
         StrComp(sheetName, _
             U("80FD,8017,53C2,6570,8BBE,7F6E"), vbTextCompare) = 0)
End Function

Private Function TextContainsStoredFilePath(ByVal valueText As String) As Boolean

    Dim characterIndex As Long
    Dim currentCharacter As String
    Dim followingCharacters As String

    valueText = Trim$(valueText)
    If valueText = vbNullString Then Exit Function

    If InStr(1, valueText, "\\", vbBinaryCompare) > 0 Or _
       InStr(1, valueText, "file://", vbTextCompare) > 0 Then

        TextContainsStoredFilePath = True
        Exit Function
    End If

    For characterIndex = 1 To Len(valueText) - 2
        currentCharacter = Mid$(valueText, characterIndex, 1)
        followingCharacters = Mid$(valueText, characterIndex + 1, 2)
        If currentCharacter Like "[A-Za-z]" And _
           (followingCharacters = ":\" Or followingCharacters = ":/") Then

            TextContainsStoredFilePath = True
            Exit Function
        End If
    Next characterIndex
End Function

Private Sub VerifyArchiveWithoutExternalReferences(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim links As Variant

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=xlLinkTypeExcelLinks)
    On Error GoTo 0
    If Not IsEmpty(links) Then
        Err.Raise vbObjectError + 1203, "VerifyArchiveWithoutExternalReferences", _
            U("5F52,6863,4E2D,4ECD,5B58,5728,0020,0045,0078,0063,0065,006C,0020,5916,90E8,94FE,63A5,3002")
    End If

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=xlLinkTypeOLELinks)
    On Error GoTo 0
    If Not IsEmpty(links) Then
        Err.Raise vbObjectError + 1204, "VerifyArchiveWithoutExternalReferences", _
            U("5F52,6863,4E2D,4ECD,5B58,5728,0020,004F,004C,0045,0020,5916,90E8,94FE,63A5,3002")
    End If

    For Each ws In wb.Worksheets
        If ws.Hyperlinks.Count > 0 Then
            Err.Raise vbObjectError + 1205, "VerifyArchiveWithoutExternalReferences", _
                U("5F52,6863,4E2D,4ECD,5B58,5728,8D85,94FE,63A5,3002")
        End If
    Next ws

    VerifyArchiveStoredPathMetadata wb
End Sub

Private Sub VerifyArchiveStoredPathMetadata(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim oneCell As Range

    For Each ws In wb.Worksheets
        If IsArchivePathMetadataSheet(ws.Name) Then
            For Each oneCell In ws.UsedRange.Cells
                If Not IsError(oneCell.Value2) Then
                    If TextContainsStoredFilePath(CStr(oneCell.Value2)) Then
                        Err.Raise vbObjectError + 1206, _
                            "VerifyArchiveStoredPathMetadata", _
                            U("5F52,6863,4E2D,4ECD,5B58,5728,8DEF,5F84,5143,6570,636E,FF0C,4F4D,7F6E,4E3A,0020") & _
                            ws.Name & "!" & oneCell.Address(False, False) & "."
                    End If
                End If
            Next oneCell
        End If
    Next ws
End Sub

'====================================================================
' locale-safe
'====================================================================

Public Sub ExportNumberedPdfReports()

    Dim exportLog As String
    Dim exportCount As Long
    Dim pdfOutputFolder As String
    Dim oldScreenUpdating As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureText As String
    Dim oldCalculation As XlCalculation
    Dim validationLog As String
    Dim linkResidualLog As String
    Dim proofLog As String
    Dim formulaIssueCount As Long
    Dim proofIssueCount As Long
    Dim proofErrorCount As Long
    Dim proofMileageIssueCount As Long

    If ThisWorkbook.Path = vbNullString Then
        MsgBox U("8BF7,5148,4FDD,5B58,5F53,524D,0058,004C,0053,004D,6587,4EF6,3002"), vbExclamation
        Exit Sub
    End If

    pdfOutputFolder = PickFolder(U("8BF7,9009,62E9,0050,0044,0046,62A5,544A,8F93,51FA,6587,4EF6,5939"))
    If pdfOutputFolder = vbNullString Then Exit Sub

    On Error GoTo ExportError

    oldScreenUpdating = Application.ScreenUpdating
    oldDisplayAlerts = Application.DisplayAlerts
    oldCalculation = Application.Calculation
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.StatusBar = U("6B63,5728,6309,62A5,544A,7F16,53F7,5BFC,51FA,0050,0044,0046,2026,2026")

    Application.Calculation = xlCalculationAutomatic
    RunFullRecalculation
    WaitForCalculationComplete

    If WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        If Not ValidateNoResidualReplacedLinks( _
            ThisWorkbook, linkResidualLog) Then

            Err.Raise vbObjectError + 1821, , _
                U("62A5,544A,751F,6210,524D,68C0,53D1,73B0,65E7,94FE,63A5,6B8B,7559,FF0C,5DF2,505C,6B62,751F,6210,3002") & vbCrLf & _
                BuildLogPreview(linkResidualLog)
        End If
    End If

    formulaIssueCount = RunPreExportValidation(ThisWorkbook, validationLog)

    If Trim$(validationLog) <> vbNullString Or formulaIssueCount > 0 Then
        Err.Raise vbObjectError + 1220, , _
            U("62A5,544A,5B58,5728,5FC5,586B,9879,6216,516C,5F0F,9519,8BEF,FF0C,5DF2,505C,6B62,751F,6210,FF1A") & _
            vbCrLf & BuildLogPreview(validationLog)
    End If

    Application.Calculation = xlCalculationManual
    RunReportProofreadingIfRequired ThisWorkbook, proofLog, proofIssueCount
    proofErrorCount = CountProofreadingErrors(ThisWorkbook)
    proofMileageIssueCount = CountMileageProofreadingIssues(ThisWorkbook)

    If proofErrorCount > 0 Then
        Err.Raise vbObjectError + 1221, , _
            U("7B2C,4E8C,6B21,81EA,68C0,53D1,73B0") & " " & CStr(proofErrorCount) & _
            U("0020,9879,963B,65AD,9519,8BEF,3002,65E5,671F,51B2,7A81,3001,65E5,671F,91CC,7A0B,7269,7406,903B,8F91,9519,8BEF,53CA,5176,4ED6,975E,91CC,7A0B,9519,8BEF,5FC5,987B,5B8C,5168,89E3,51B3,540E,624D,53EF,751F,6210,62A5,544A,3002")
    End If

    If proofIssueCount > 0 Then
        Application.ScreenUpdating = True
        If Not ConfirmNonBlockingProofIssues( _
            proofIssueCount, proofMileageIssueCount, _
            U("5BFC,51FA,0050,0044,0046")) Then
            Application.StatusBar = False
            Application.ScreenUpdating = oldScreenUpdating
            Application.DisplayAlerts = oldDisplayAlerts
            Application.Calculation = oldCalculation
            Exit Sub
        End If
        Application.ScreenUpdating = False
    End If

    exportCount = ExportReportsByReportNumber( _
        ThisWorkbook, pdfOutputFolder, exportLog)

    If exportCount = 0 Then
        Err.Raise vbObjectError + 1211, , _
            U("6CA1,6709,751F,6210,4EFB,4F55,0050,0044,0046,3002") & vbCrLf & BuildLogPreview(exportLog)
    End If

    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.DisplayAlerts = oldDisplayAlerts
    Application.Calculation = oldCalculation

    MsgBox U("0050,0044,0046,5BFC,51FA,5B8C,6210,3002") & vbCrLf & vbCrLf & _
           U("0050,0044,0046,6587,4EF6,5939,FF1A") & vbCrLf & pdfOutputFolder & vbCrLf & _
           U("5DF2,751F,6210,0050,0044,0046,6570,91CF,FF1A") & CStr(exportCount) & vbCrLf & vbCrLf & _
           U("5B9E,9645,5BFC,51FA,65E5,5FD7,FF1A") & vbCrLf & BuildLogPreview(exportLog), _
           vbInformation, U("5B8C,6210")
    Exit Sub

ExportError:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    Application.StatusBar = False
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.DisplayAlerts = oldDisplayAlerts
        Application.Calculation = oldCalculation
    End If
    On Error GoTo 0

    MsgBox U("0050,0044,0046,5BFC,51FA,5931,8D25,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText & _
           IIf(exportLog = vbNullString, vbNullString, _
               vbCrLf & vbCrLf & U("5B9E,9645,5BFC,51FA,65E5,5FD7,FF1A") & vbCrLf & _
               BuildLogPreview(exportLog)), _
           vbCritical, U("9519,8BEF")
End Sub
Private Function ExportReportsByReportNumber( _
    ByVal wb As Workbook, _
    ByVal outputFolder As String, _
    ByRef exportLog As String) As Long

    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configuredReportName As String
    Dim reportSheetName As String
    Dim reportNumberReference As String
    Dim reportNumber As String
    Dim cleanReportNumber As String
    Dim pdfPath As String
    Dim seenNumbers As Object
    Dim seenSheets As Object
    Dim seenPaths As Object
    Dim exportTasks As New Collection
    Dim createdPaths As New Collection
    Dim backupRecords As New Collection
    Dim exportTask As Variant
    Dim createdPath As Variant
    Dim backupRecord As Variant
    Dim backupPath As String
    Dim restoreTargetPath As String
    Dim restoreBackupPath As String
    Dim backupIndex As Long
    Dim exportCount As Long
    Dim preflightIssues As String
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim rollbackIssues As String

    exportLog = vbNullString
    Set seenNumbers = CreateObject("Scripting.Dictionary")
    seenNumbers.CompareMode = vbTextCompare
    Set seenSheets = CreateObject("Scripting.Dictionary")
    seenSheets.CompareMode = vbTextCompare
    Set seenPaths = CreateObject("Scripting.Dictionary")
    seenPaths.CompareMode = vbTextCompare

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then
        AppendLog exportLog, U("7F3A,5C11,81EA,52A8,5316,8BBE,7F6E,5DE5,4F5C,8868,FF1A") & SETTINGS_SHEET
        ExportReportsByReportNumber = 0
        Exit Function
    End If

    If outputFolder = vbNullString Then outputFolder = wb.Path
    If outputFolder = vbNullString Then outputFolder = ThisWorkbook.Path

    If outputFolder = vbNullString Then
        Err.Raise vbObjectError + 1212, , _
            U("0050,0044,0046,8F93,51FA,6587,4EF6,5939,4E0D,5B58,5728,6216,65E0,6548,FF1A") & outputFolder
    End If

    If Dir(outputFolder, vbDirectory) = vbNullString Then
        Err.Raise vbObjectError + 1212, , _
            U("0050,0044,0046,8F93,51FA,6587,4EF6,5939,4E0D,5B58,5728,6216,65E0,6548,FF1A") & outputFolder
    End If

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    ' V72: column A may contain a logical project name rather than a physical
    ' worksheet name. Resolve it before any Worksheets(name) access.
    For rowIndex = FIRST_CONFIG_ROW To lastRow
        configuredReportName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        reportNumberReference = Trim$(CStr(settingsWs.Cells(rowIndex, "D").Value))
        reportSheetName = ResolveConfiguredReportSheetName( _
            wb, configuredReportName, reportNumberReference)

        If configuredReportName <> vbNullString Then
            If reportSheetName = vbNullString Then
                If IsOptionalLogicalEnergyReportName(configuredReportName) Then
                    AppendLog exportLog, _
                        "Skipped logical energy project without a matching worksheet: " & _
                        configuredReportName
                Else
                    AppendLog preflightIssues, _
                        U("62A5,544A,5DE5,4F5C,8868,4E0D,5B58,5728,FF1A") & _
                        configuredReportName
                End If

            ElseIf IsExcludedPdfSheet(reportSheetName) Then
                AppendLog exportLog, U("5DF2,8DF3,8FC7,4E0D,5141,8BB8,5BFC,51FA,7684,5DE5,4F5C,8868,FF1A") & reportSheetName

            ElseIf wb.Worksheets(reportSheetName).Visible <> xlSheetVisible Then
                AppendLog exportLog, _
                    U("5DF2,8DF3,8FC7,624B,52A8,9690,85CF,7684,62A5,544A,5DE5,4F5C,8868,FF1A") & reportSheetName

            Else
                reportNumber = ResolveReportNumber( _
                    wb, reportSheetName, reportNumberReference)

                If reportNumber = vbNullString Then
                    AppendLog exportLog, _
                        U("5DF2,8DF3,8FC7,672A,89E3,6790,5230,62A5,544A,7F16,53F7,7684,5DE5,4F5C,8868,FF1A") & reportSheetName & _
                        IIf(reportNumberReference = vbNullString, _
                            U("FF08,8BBE,7F6E,5F15,7528,4E3A,7A7A,FF09"), _
                            U("FF08,8BBE,7F6E,5F15,7528,FF1A") & reportNumberReference & U("FF09"))

                ElseIf seenSheets.Exists(reportSheetName) Then
                    AppendLog exportLog, _
                        U("5DF2,8DF3,8FC7,91CD,590D,914D,7F6E,7684,62A5,544A,5DE5,4F5C,8868,FF1A") & reportSheetName

                ElseIf seenNumbers.Exists(reportNumber) Then
                    AppendLog preflightIssues, _
                        U("62A5,544A,7F16,53F7,51B2,7A81,FF1A") & reportNumber & _
                        U("FF08,5DF2,7528,4E8E,FF1A") & CStr(seenNumbers(reportNumber)) & _
                        U("FF1B,51B2,7A81,FF1A") & reportSheetName & U("FF09")
                Else
                    cleanReportNumber = CleanFileName(reportNumber)
                    pdfPath = CombinePath(outputFolder, cleanReportNumber & ".pdf")

                    If cleanReportNumber = vbNullString Then
                        AppendLog exportLog, _
                            U("5DF2,8DF3,8FC7,65E0,6CD5,8F6C,6362,4E3A,6709,6548,6587,4EF6,540D,7684,62A5,544A,7F16,53F7,FF1A") & reportNumber
                    ElseIf seenPaths.Exists(pdfPath) Then
                        AppendLog preflightIssues, _
                            U("0050,0044,0046,6587,4EF6,540D,51B2,7A81,7684,62A5,544A,7F16,53F7,FF1A") & _
                            reportNumber & U("0020,548C,0020") & CStr(seenPaths(pdfPath))
                    Else
                        seenSheets.Add reportSheetName, True
                        seenNumbers.Add reportNumber, reportSheetName
                        seenPaths.Add pdfPath, reportNumber
                        exportTasks.Add Array(reportSheetName, reportNumber, pdfPath)
                    End If
                End If
            End If
        End If
    Next rowIndex
    If preflightIssues <> vbNullString Then
        AppendLog exportLog, U("0050,0044,0046,5BFC,51FA,9884,68C0,672A,901A,8FC7,FF1A")
        AppendLog exportLog, preflightIssues
        Err.Raise vbObjectError + 1213, , _
            U("0050,0044,0046,5BFC,51FA,9884,68C0,672A,901A,8FC7,FF0C,672A,751F,6210,4EFB,4F55,6587,4EF6,3002") & _
            vbCrLf & BuildLogPreview(preflightIssues)
    End If

    If exportTasks.Count = 0 Then
        AppendLog exportLog, U("672A,751F,6210,4EFB,4F55,0050,0044,0046,3002")
        ExportReportsByReportNumber = 0
        Exit Function
    End If

    On Error GoTo ExportFailed

    For Each exportTask In exportTasks
        backupPath = vbNullString
        pdfPath = CStr(exportTask(2))

        If Dir(pdfPath) <> vbNullString Then
            backupPath = BuildUniqueTemporaryPath( _
                GetFolderPath(pdfPath), "~PDF_BACKUP_", ".pdf")
            Name pdfPath As backupPath
            backupRecords.Add Array(pdfPath, backupPath)
        End If

        ExportOneNumberedReportPdf wb, CStr(exportTask(0)), pdfPath
        createdPaths.Add pdfPath
        exportCount = exportCount + 1

        If backupPath = vbNullString Then
            AppendLog exportLog, _
                U("5DF2,751F,6210,0050,0044,0046,FF1A") & CStr(exportTask(0)) & _
                " [" & CStr(exportTask(1)) & "] -> " & CStr(exportTask(2))
        Else
            AppendLog exportLog, _
                U("5DF2,8986,76D6,0050,0044,0046,FF1A") & CStr(exportTask(0)) & _
                " [" & CStr(exportTask(1)) & "] -> " & CStr(exportTask(2))
        End If
    Next exportTask

    For Each backupRecord In backupRecords
        DeleteFileIfExists CStr(backupRecord(1))
    Next backupRecord

    ExportReportsByReportNumber = exportCount
    Exit Function

ExportFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description

    For Each createdPath In createdPaths
        AppendLog rollbackIssues, _
            U("5DF2,4FDD,7559,672C,6B21,5DF2,6210,529F,7684,0050,0044,0046,FF1A") & _
            CStr(createdPath)
    Next createdPath

    On Error Resume Next
    For backupIndex = backupRecords.Count To 1 Step -1
        backupRecord = backupRecords(backupIndex)
        restoreTargetPath = CStr(backupRecord(0))
        restoreBackupPath = CStr(backupRecord(1))

        Err.Clear
        If Dir(restoreBackupPath) <> vbNullString Then
            If Dir(restoreTargetPath) = vbNullString Then
                Name restoreBackupPath As restoreTargetPath
                If Err.Number <> 0 Then
                    AppendLog rollbackIssues, _
                        restoreTargetPath & " - " & Err.Description
                End If
            Else
                AppendLog rollbackIssues, _
                    U("65E7,7248,672C,6B21,5DF2,4FDD,7559,4E8E,6062,590D,6587,4EF6,FF1A") & _
                    restoreBackupPath
            End If
        End If
    Next backupIndex
    On Error GoTo 0

    AppendLog exportLog, _
        U("6279,91CF,5BFC,51FA,5931,8D25,FF0C,5DF2,4FDD,7559,672C,6B21,5DF2,6210,529F,5E76,6062,590D,6587,4EF6,4EE5,4F9B,6062,590D,3002")

    If rollbackIssues <> vbNullString Then
        AppendLog exportLog, _
            U("5931,8D25,5F85,6062,590D,4FE1,606F,FF1A") & vbCrLf & rollbackIssues
        failureDescription = failureDescription & vbCrLf & _
            U("5DF2,4FDD,7559,672C,6B21,5B8C,6210,4EA7,7269,548C,6062,590D,6587,4EF6,FF1A") & _
            vbCrLf & rollbackIssues
    End If

    Err.Raise failureNumber, , failureDescription
End Function

Private Function TryExportNumberedReportPdf( _
    ByVal wb As Workbook, _
    ByVal reportSheetName As String, _
    ByVal pdfPath As String, _
    ByRef failureText As String) As Boolean

    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo ExportFailed

    ExportOneNumberedReportPdf wb, reportSheetName, pdfPath
    TryExportNumberedReportPdf = True
    Exit Function

ExportFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    failureText = CStr(failureNumber) & " - " & failureDescription
    TryExportNumberedReportPdf = False
End Function
Private Function GetReportNumberFromReference( _
    ByVal wb As Workbook, _
    ByVal referenceText As String, _
    Optional ByVal requireOutputEligibility As Boolean = False) As String

    Dim separatorPos As Long
    Dim sheetName As String
    Dim cellAddress As String
    Dim valueText As String
    Dim ws As Worksheet
    Dim targetCell As Range

    separatorPos = InStrRev(referenceText, "!")
    If separatorPos = 0 Then Exit Function

    sheetName = Replace( _
        Left$(referenceText, separatorPos - 1), "'", vbNullString)
    cellAddress = Replace( _
        Mid$(referenceText, separatorPos + 1), "$", vbNullString)

    If Not WorksheetExists(wb, sheetName) Then Exit Function

    On Error GoTo InvalidReference

    Set ws = wb.Worksheets(sheetName)
    Set targetCell = ws.Range(cellAddress)

    If requireOutputEligibility Then
        If Not IsRangeEligibleForReportOutput(ws, targetCell) Then Exit Function
    End If

    If IsError(targetCell.Value) Then Exit Function

    valueText = Trim$(CStr(targetCell.Value2))

    If valueText = vbNullString Or _
       valueText = U("2014,2014") Or _
       valueText = "-" Then Exit Function

    GetReportNumberFromReference = valueText
    Exit Function

InvalidReference:
    GetReportNumberFromReference = vbNullString
End Function

Private Function IsExcludedPdfSheet( _
    ByVal sheetName As String) As Boolean

    Dim normalizedName As String

    normalizedName = Trim$(sheetName)

    IsExcludedPdfSheet = _
        (InStr(1, normalizedName, U("64CD,4F5C,63A7,5236,53F0"), vbTextCompare) = 1) Or _
        (InStr(1, normalizedName, U("751F,6210,0050,0044,0046"), vbTextCompare) = 1) Or _
        (StrComp(normalizedName, U("5C01,9762"), vbTextCompare) = 0) Or _
        (InStr(1, normalizedName, U("65B0,8BB0,5F55,5355"), vbTextCompare) > 0) Or _
        (InStr(1, normalizedName, U("539F,59CB,8BB0,5F55"), vbTextCompare) > 0) Or _
        (InStr(1, normalizedName, U("8BB0,5F55,5355"), vbTextCompare) > 0)
End Function

Private Function IsExcludedProofreadingSheet( _
    ByVal sheetName As String) As Boolean

    Dim normalizedName As String

    normalizedName = Trim$(sheetName)

    If IsExcludedPdfSheet(normalizedName) Then
        IsExcludedProofreadingSheet = True
        Exit Function
    End If

    IsExcludedProofreadingSheet = _
        (InStr(1, normalizedName, U("539F,59CB,6570,636E"), vbTextCompare) > 0) Or _
        (InStr(1, normalizedName, U("539F,59CB,8BD5,9A8C,6570,636E"), vbTextCompare) > 0)
End Function


Private Sub ExportOneNumberedReportPdf( _
    ByVal wb As Workbook, _
    ByVal reportSheetName As String, _
    ByVal pdfPath As String)

    Dim reportWs As Worksheet
    Dim oldReportVisibility As XlSheetVisibility
    Dim activeSheetName As String
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim temporaryPdfPath As String
    Dim backupPdfPath As String
    Dim restoreFailureText As String
    On Error GoTo ExportError

    If IsExcludedPdfSheet(reportSheetName) Then
        Err.Raise vbObjectError + 1210, , _
            U("8BE5,5DE5,4F5C,8868,4E0D,5141,8BB8,5BFC,51FA,4E3A,0050,0044,0046,FF1A") & _
            reportSheetName
    End If

    Set reportWs = wb.Worksheets(reportSheetName)

    If reportWs.Visible <> xlSheetVisible Then
        Err.Raise vbObjectError + 1214, , _
            U("62A5,544A,5DE5,4F5C,8868,5904,4E8E,9690,85CF,72B6,6001,FF0C,672C,6B21,4E0D,751F,6210,0050,0044,0046,FF1A") & _
            reportSheetName
    End If

    activeSheetName = wb.ActiveSheet.Name
    oldReportVisibility = reportWs.Visible

    If Dir(pdfPath) <> vbNullString Then
        backupPdfPath = BuildUniqueTemporaryPath( _
            GetFolderPath(pdfPath), "~PDF_BACKUP_", ".pdf")
        Name pdfPath As backupPdfPath
    End If

    temporaryPdfPath = pdfPath & ".tmp_" & Format$(Now, "yyyymmdd_hhnnss") & _
                       "_" & Format$(CLng(Timer * 100), "00000000") & ".pdf"

    ' Export only the report worksheet. Cover and raw-record sheets are never selected.
    reportWs.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=temporaryPdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    If Dir(temporaryPdfPath) = vbNullString Then
        Err.Raise vbObjectError + 1215, , _
            U("0050,0044,0046,5BFC,51FA,540E,672A,751F,6210,6587,4EF6,FF1A") & temporaryPdfPath
    End If

    If FileLen(temporaryPdfPath) <= 0 Then
        Err.Raise vbObjectError + 1216, , _
            U("0050,0044,0046,5BFC,51FA,7ED3,679C,4E3A,7A7A,6587,4EF6,3002")
    End If

    Name temporaryPdfPath As pdfPath
    If backupPdfPath <> vbNullString Then DeleteFileIfExists backupPdfPath

RestoreState:
    On Error Resume Next

    reportWs.Visible = oldReportVisibility

    If WorksheetExists(wb, activeSheetName) Then
        wb.Worksheets(activeSheetName).Activate
    End If

    On Error GoTo 0
    Exit Sub

ExportError:
    errorNumber = Err.Number
    errorDescription = Err.Description

    On Error Resume Next
    If temporaryPdfPath <> vbNullString Then DeleteFileIfExists temporaryPdfPath

    If backupPdfPath <> vbNullString Then
        If Dir(backupPdfPath) <> vbNullString Then
            If Dir(pdfPath) <> vbNullString Then DeleteFileIfExists pdfPath
            Err.Clear
            Name backupPdfPath As pdfPath
            If Err.Number <> 0 Then restoreFailureText = Err.Description
        End If
    End If

    reportWs.Visible = oldReportVisibility

    If WorksheetExists(wb, activeSheetName) Then
        wb.Worksheets(activeSheetName).Activate
    End If

    On Error GoTo 0

    If restoreFailureText <> vbNullString Then
        errorDescription = errorDescription & vbCrLf & _
            U("65E7,0050,0044,0046,6062,590D,5931,8D25,FF1A") & restoreFailureText
    End If

    Err.Raise errorNumber, , errorDescription
End Sub

'====================================================================
' Legacy combined-PDF helper retained for compatibility.
'====================================================================

Private Sub ExportConfiguredSheetsToPdf( _
    ByVal wb As Workbook, _
    ByVal pdfPath As String)

    Dim sheetNames As Collection
    Dim sheetArray As Variant
    Dim i As Long
    Dim activeSheetName As String
    Dim temporaryPdfPath As String
    Dim backupPdfPath As String
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim restoreFailureText As String

    On Error GoTo ExportFailed

    Set sheetNames = GetConfiguredPdfSheets(wb)

    If sheetNames.Count = 0 Then
        Err.Raise vbObjectError + 1201, , _
            U("6CA1,6709,7B26,5408,201C,81EA,52A8,5316,8BBE,7F6E,201D,7684,53EF,89C1,0050,0044,0046,8F93,51FA,5DE5,4F5C,8868,3002")
    End If

    ReDim sheetArray(1 To sheetNames.Count)

    For i = 1 To sheetNames.Count
        sheetArray(i) = CStr(sheetNames(i))
    Next i

    activeSheetName = wb.ActiveSheet.Name

    If Dir(pdfPath) <> vbNullString Then
        backupPdfPath = BuildUniqueTemporaryPath( _
            GetFolderPath(pdfPath), "~PDF_BACKUP_", ".pdf")
        Name pdfPath As backupPdfPath
    End If

    temporaryPdfPath = BuildUniqueTemporaryPath( _
        GetFolderPath(pdfPath), U("007E,6279,91CF,0050,0044,0046,005F"), ".pdf")

    wb.Worksheets(sheetArray).Select

    ActiveSheet.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=temporaryPdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    If Dir(temporaryPdfPath) = vbNullString Then
        Err.Raise vbObjectError + 1204, , _
            U("0050,0044,0046,5BFC,51FA,540E,9A8C,8BC1,5931,8D25,3002")
    End If

    If FileLen(temporaryPdfPath) <= 0 Then
        Err.Raise vbObjectError + 1204, , _
            U("0050,0044,0046,5BFC,51FA,540E,9A8C,8BC1,5931,8D25,3002")
    End If

    Name temporaryPdfPath As pdfPath
    If backupPdfPath <> vbNullString Then DeleteFileIfExists backupPdfPath
    wb.Worksheets(activeSheetName).Select
    Exit Sub

ExportFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description

    On Error Resume Next
    If temporaryPdfPath <> vbNullString Then DeleteFileIfExists temporaryPdfPath

    If backupPdfPath <> vbNullString Then
        If Dir(backupPdfPath) <> vbNullString Then
            If Dir(pdfPath) <> vbNullString Then DeleteFileIfExists pdfPath
            Err.Clear
            Name backupPdfPath As pdfPath
            If Err.Number <> 0 Then restoreFailureText = Err.Description
        End If
    End If

    If WorksheetExists(wb, activeSheetName) Then wb.Worksheets(activeSheetName).Select
    On Error GoTo 0

    If restoreFailureText <> vbNullString Then
        failureDescription = failureDescription & vbCrLf & _
            U("65E7,0050,0044,0046,6062,590D,5931,8D25,FF1A") & restoreFailureText
    End If

    Err.Raise failureNumber, , failureDescription
End Sub

' Returns the logical configured report name only for a formal report worksheet.
' This is the shared generation and validation eligibility seam.
Public Function TryGetConfiguredReportNameForWorksheet( _
    ByVal wb As Workbook, _
    ByVal reportSheetName As String, _
    ByRef configuredReportName As String, _
    Optional ByRef resolvedReportNumber As String) As Boolean

    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim candidateName As String
    Dim reportNumberReference As String
    Dim resolvedSheetName As String

    configuredReportName = vbNullString
    resolvedReportNumber = vbNullString
    If wb Is Nothing Then Exit Function
    If Trim$(reportSheetName) = vbNullString Then Exit Function
    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        candidateName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        reportNumberReference = Trim$(CStr(settingsWs.Cells(rowIndex, "D").Value))
        If candidateName <> vbNullString Then
            resolvedSheetName = ResolveConfiguredReportSheetName( _
                wb, candidateName, reportNumberReference)
            If StrComp(resolvedSheetName, reportSheetName, vbTextCompare) = 0 Then
                resolvedReportNumber = ResolveReportNumber( _
                    wb, resolvedSheetName, reportNumberReference)
                If resolvedReportNumber = vbNullString Then

                    Exit Function
                End If
                configuredReportName = candidateName
                TryGetConfiguredReportNameForWorksheet = True
                Exit Function
            End If
        End If
    Next rowIndex
End Function

' V72: resolve a logical project row on the settings sheet to the physical
' report worksheet. Exact worksheet names remain authoritative. When the
' logical name does not exist (for example WLTC/NEDC in compact templates),
' the report-number reference is used to locate one unique report sheet.
Private Function ResolveConfiguredReportSheetName( _
    ByVal wb As Workbook, _
    ByVal configuredReportName As String, _
    ByVal reportNumberReference As String) As String

    Dim normalizedName As String
    Dim referenceReportNumber As String

    normalizedName = Trim$(configuredReportName)
    If normalizedName = vbNullString Then Exit Function

    If WorksheetExists(wb, normalizedName) Then
        ResolveConfiguredReportSheetName = normalizedName
        Exit Function
    End If

    referenceReportNumber = GetReportNumberFromReference( _
        wb, reportNumberReference)
    If referenceReportNumber = vbNullString Then Exit Function

    ResolveConfiguredReportSheetName = _
        FindUniqueReportWorksheetByNumber(wb, referenceReportNumber)
End Function

Private Function FindUniqueReportWorksheetByNumber( _
    ByVal wb As Workbook, _
    ByVal reportNumber As String) As String

    Dim visibleMatchCount As Long

    reportNumber = Trim$(reportNumber)
    If reportNumber = vbNullString Then Exit Function

    ' 可见报告优先：隐藏的旧副本不得把可见报告挤成多重命中而无法解析
    FindUniqueReportWorksheetByNumber = _
        FindUniqueVisibleReportWorksheetByNumber( _
            wb, reportNumber, visibleMatchCount)

    ' 可见报告只要有命中就以可见报告为准：恰好一张时解析到它；多于一张是
    ' 同号重复配置，必须维持未解析并阻断，不得退到隐藏报告把这一行悄悄跳过。
    If visibleMatchCount > 0 Then Exit Function

    ' 可见报告一张都没命中时才认隐藏报告：认出来才能按"隐藏即不需生成"跳过，
    ' 而不是报"未找到已配置的报告工作表"阻断校对与出具。
    FindUniqueReportWorksheetByNumber = _
        FindHiddenReportWorksheetByNumber(wb, reportNumber)
End Function

' matchCount 回传可见报告的命中张数（多于一张时按 2 封顶），让调用方区分
' "一张都没有"与"同号重复"——两者都解析不出名字，但后者不得走隐藏兜底。
Private Function FindUniqueVisibleReportWorksheetByNumber( _
    ByVal wb As Workbook, _
    ByVal reportNumber As String, _
    ByRef matchCount As Long) As String

    Dim ws As Worksheet
    Dim matchedName As String

    matchCount = 0

    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            If Not IsExcludedPdfSheet(ws.Name) Then
                If WorksheetHeaderContainsReportNumber(ws, reportNumber) Then
                    matchCount = matchCount + 1
                    matchedName = ws.Name
                    If matchCount > 1 Then Exit For
                End If
            End If
        End If
    Next ws

    If matchCount = 1 Then
        FindUniqueVisibleReportWorksheetByNumber = matchedName
    End If
End Function

' 隐藏报告只做身份识别：识别出来的工作表既不参与校对也不出具，
' 各流程拿到名字后按既有的可见性判断跳过（隐藏即不需生成）。
' 识别口径比可见报告宽——报告模板常把"报告编号"标签与编号分格填写，
' 只按同格文本匹配会认不出——因此同格与分格两种写法都算命中。
' 可见报告已确认没有命中；即使多张隐藏报告同号，本轮也都不需生成。
' 返回首张隐藏匹配仅供调用方按可见性跳过，不用于选出待校对或出具的报告。
Private Function FindHiddenReportWorksheetByNumber( _
    ByVal wb As Workbook, _
    ByVal reportNumber As String) As String

    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If ws.Visible <> xlSheetVisible Then
            If Not IsExcludedPdfSheet(ws.Name) Then
                If HiddenWorksheetHasReportNumber(ws, reportNumber) Then
                    FindHiddenReportWorksheetByNumber = ws.Name
                    Exit Function
                End If
            End If
        End If
    Next ws
End Function

' 隐藏报告认号：表头区域里"报告编号"标签所在格、其合并区首格或右侧相邻格
' 出现该报告编号即认定。位置口径与报告表内取号一致（模板常把标签与编号分格
' 填写），但不要求编号是带连字符的词元——正式报告编号多为连写。
Private Function HiddenWorksheetHasReportNumber( _
    ByVal ws As Worksheet, _
    ByVal reportNumber As String) As Boolean

    Dim searchRange As Range
    Dim currentCell As Range
    Dim candidateCell As Range
    Dim cellText As String
    Dim reportNumberLabel As String
    Dim rightOffset As Long

    Set searchRange = GetReportHeaderSearchRangeIgnoringVisibility(ws)
    If searchRange Is Nothing Then Exit Function

    reportNumberLabel = U("62A5,544A,7F16,53F7")

    For Each currentCell In searchRange.Cells
        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
            If Not IsError(currentCell.Value2) Then
                cellText = Trim$(CStr(currentCell.Value2))

                If InStr(1, cellText, reportNumberLabel, vbTextCompare) > 0 Then
                    If InStr(1, cellText, reportNumber, vbTextCompare) > 0 Then
                        HiddenWorksheetHasReportNumber = True
                        Exit Function
                    End If

                    If currentCell.MergeCells Then
                        If InStr(1, CStr(currentCell.MergeArea.Cells(1, 1).Value2), _
                                 reportNumber, vbTextCompare) > 0 Then

                            HiddenWorksheetHasReportNumber = True
                            Exit Function
                        End If
                    End If

                    For rightOffset = 1 To 6
                        Set candidateCell = Nothing
                        On Error Resume Next
                        Set candidateCell = currentCell.Offset(0, rightOffset)
                        On Error GoTo 0

                        If Not candidateCell Is Nothing Then
                            If IsRangeEligibleForReportOutputIgnoringVisibility( _
                                ws, candidateCell) Then
                                If Not IsError(candidateCell.Value2) Then
                                    If StrComp(Trim$(CStr(candidateCell.Value2)), _
                                        reportNumber, vbTextCompare) = 0 Then

                                        HiddenWorksheetHasReportNumber = True
                                        Exit Function
                                    End If
                                End If
                            End If
                        End If
                    Next rightOffset
                End If
            End If
        End If
    Next currentCell
End Function

' 报告表头的扫描范围：输出区域顶端起 40 行，认号与取号共用同一口径。
' 不看工作表可见性，可见性由各调用方在入口处自行把关。
Private Function GetReportHeaderSearchRangeIgnoringVisibility( _
    ByVal ws As Worksheet) As Range

    Dim outputRange As Range
    Dim firstOutputRow As Long
    Dim lastSearchRow As Long

    Set outputRange = GetReportOutputRangeIgnoringVisibility(ws)
    If outputRange Is Nothing Then Exit Function

    firstOutputRow = outputRange.Row
    lastSearchRow = firstOutputRow + 39
    If lastSearchRow > ws.Rows.Count Then lastSearchRow = ws.Rows.Count

    On Error Resume Next
    Set GetReportHeaderSearchRangeIgnoringVisibility = Intersect( _
        outputRange, ws.Rows(CStr(firstOutputRow) & ":" & CStr(lastSearchRow)))
    On Error GoTo 0
End Function

Private Function WorksheetHeaderContainsReportNumber( _
    ByVal ws As Worksheet, _
    ByVal reportNumber As String) As Boolean

    If ws Is Nothing Then Exit Function
    If ws.Visible <> xlSheetVisible Then Exit Function

    WorksheetHeaderContainsReportNumber = _
        WorksheetHeaderContainsReportNumberIgnoringVisibility(ws, reportNumber)
End Function

Private Function WorksheetHeaderContainsReportNumberIgnoringVisibility( _
    ByVal ws As Worksheet, _
    ByVal reportNumber As String) As Boolean

    Dim searchRange As Range
    Dim currentCell As Range
    Dim cellText As String
    Dim reportNumberLabel As String

    Set searchRange = GetReportHeaderSearchRangeIgnoringVisibility(ws)
    If searchRange Is Nothing Then Exit Function

    reportNumberLabel = U("62A5,544A,7F16,53F7")

    For Each currentCell In searchRange.Cells
        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
            If Not IsError(currentCell.Value2) Then
                cellText = Trim$(CStr(currentCell.Value2))
                If InStr(1, cellText, reportNumberLabel, vbTextCompare) > 0 And _
                   InStr(1, cellText, reportNumber, vbTextCompare) > 0 Then

                    WorksheetHeaderContainsReportNumberIgnoringVisibility = True
                    Exit Function
                End If
            End If
        End If
    Next currentCell
End Function

Private Function IsOptionalLogicalEnergyReportName( _
    ByVal reportName As String) As Boolean

    Dim normalizedName As String

    normalizedName = LCase$(Trim$(reportName))
    IsOptionalLogicalEnergyReportName = _
        (InStr(1, normalizedName, "wltc", vbTextCompare) > 0) Or _
        (InStr(1, normalizedName, "nedc", vbTextCompare) > 0)
End Function
Private Function GetConfiguredPdfSheets(ByVal wb As Workbook) As Collection

    Dim results As New Collection
    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configuredReportName As String
    Dim reportSheetName As String
    Dim reportNumberReference As String
    Dim seenSheets As Object

    Set GetConfiguredPdfSheets = results
    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function

    Set seenSheets = CreateObject("Scripting.Dictionary")
    seenSheets.CompareMode = vbTextCompare
    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        configuredReportName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        reportNumberReference = Trim$(CStr(settingsWs.Cells(rowIndex, "D").Value))
        reportSheetName = ResolveConfiguredReportSheetName( _
            wb, configuredReportName, reportNumberReference)

        If reportSheetName <> vbNullString Then
            If Not IsExcludedPdfSheet(reportSheetName) Then
                If wb.Worksheets(reportSheetName).Visible = xlSheetVisible Then
                    If ShouldExportConfigRow(wb, rowIndex) Then
                        If Not seenSheets.Exists(reportSheetName) Then
                            seenSheets.Add reportSheetName, True
                            results.Add reportSheetName
                        End If
                    End If
                End If
            End If
        End If
    Next rowIndex
End Function
Private Function ShouldExportConfigRow( _
    ByVal wb As Workbook, _
    ByVal configRow As Long) As Boolean

    Dim settingsWs As Worksheet
    Dim configuredReportName As String
    Dim reportSheetName As String
    Dim reportNumberReference As String

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function
    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)

    configuredReportName = Trim$(CStr( _
        settingsWs.Cells(configRow, "A").Value))
    reportNumberReference = Trim$(CStr( _
        settingsWs.Cells(configRow, "D").Value))
    reportSheetName = ResolveConfiguredReportSheetName( _
        wb, configuredReportName, reportNumberReference)

    If reportSheetName = vbNullString Then Exit Function
    If Not WorksheetExists(wb, reportSheetName) Then Exit Function
    If wb.Worksheets(reportSheetName).Visible <> xlSheetVisible Then Exit Function

    ShouldExportConfigRow = _
        (ResolveReportNumber( _
            wb, reportSheetName, reportNumberReference) <> vbNullString)
End Function
Private Function IsConfiguredForPdf( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Boolean

    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configuredReportName As String
    Dim reportNumberReference As String
    Dim resolvedSheetName As String
    Dim cacheKey As String

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function

    cacheKey = LCase$(Trim$(sheetName))
    If Not mPdfConfigCache Is Nothing Then
        If mPdfConfigCache.Exists(cacheKey) Then
            IsConfiguredForPdf = mPdfConfigCache(cacheKey)
            Exit Function
        End If
    End If

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        configuredReportName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        reportNumberReference = Trim$(CStr(settingsWs.Cells(rowIndex, "D").Value))
        resolvedSheetName = ResolveConfiguredReportSheetName( _
            wb, configuredReportName, reportNumberReference)

        If StrComp(resolvedSheetName, sheetName, vbTextCompare) = 0 Then
            IsConfiguredForPdf = ShouldExportConfigRow(wb, rowIndex)
            Exit For
        End If
    Next rowIndex

    If Not mPdfConfigCache Is Nothing Then _
        mPdfConfigCache(cacheKey) = IsConfiguredForPdf
End Function
Private Function ReferenceHasReportNumber( _
    ByVal wb As Workbook, _
    ByVal referenceText As String) As Boolean

    Dim separatorPos As Long
    Dim sheetName As String
    Dim cellAddress As String
    Dim valueText As String

    separatorPos = InStrRev(referenceText, "!")
    If separatorPos = 0 Then Exit Function

    sheetName = Replace(Left$(referenceText, separatorPos - 1), "'", "")
    cellAddress = Mid$(referenceText, separatorPos + 1)

    If Not WorksheetExists(wb, sheetName) Then Exit Function

    If IsError(wb.Worksheets(sheetName).Range(cellAddress).Value) Then Exit Function

    valueText = Trim$(CStr(wb.Worksheets(sheetName).Range(cellAddress).Value2))

    If valueText = vbNullString Or valueText = U("2014,2014") Or valueText = "-" Then Exit Function

    ReferenceHasReportNumber = True
End Function


'====================================================================
' Report proofreading - numbered reports only
'====================================================================

Public Sub ProofreadReports()

    Dim proofLog As String
    Dim issueCount As Long
    Dim oldScreenUpdating As Boolean
    Dim oldCalculation As XlCalculation
    Dim stateCaptured As Boolean
    Dim currentStage As String
    Dim failureNumber As Long
    Dim failureText As String
    Dim outputValidationRows As Collection

    On Error GoTo ErrorHandler

    currentStage = "Initialize helper sheets"
    EnsureChineseHelperSheetNames

    oldScreenUpdating = Application.ScreenUpdating
    oldCalculation = Application.Calculation
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = U("6B63,5728,6821,5BF9,6709,62A5,544A,7F16,53F7,7684,9879,76EE,2026,2026")

    currentStage = "Full calculation rebuild"
    RunFullRecalculation
    WaitForCalculationComplete

    ' 出具前检查要在自动计算模式下执行：写入道路阻力后引用记录单的公式随即重算，
    ' 公式错误扫描与随后的记录单校对读到的都是新值。
    currentStage = "Run output validation"
    Set outputValidationRows = CollectOutputValidationRows(ThisWorkbook)

    ' PERF: every value is current after the full rebuild above. Writing the
    ' proofreading rows in manual mode avoids a dependency pass per cell; the
    ' caller's original mode is restored below, which recalculates as before.
    currentStage = "Run report proofreading"
    Application.Calculation = xlCalculationManual
    RunReportProofreading ThisWorkbook, proofLog, issueCount, vbNullString, _
        outputValidationRows
    MarkReportProofreadingCompleted ThisWorkbook, vbNullString
    Application.Calculation = xlCalculationAutomatic

    currentStage = "Restore Excel state"
    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.Calculation = oldCalculation

    If WorksheetExists(ThisWorkbook, PROOF_SHEET) Then
        ThisWorkbook.Worksheets(PROOF_SHEET).Activate
    End If

    If issueCount = 0 Then
        MsgBox U("62A5,544A,6821,5BF9,5B8C,6210,FF0C,672A,53D1,73B0,65E5,671F,3001,91CC,7A0B,6216,53C2,6570,663E,793A,5F02,5E38,3002"), _
               vbInformation, U("62A5,544A,6821,5BF9")
    Else
        MsgBox U("62A5,544A,6821,5BF9,5B8C,6210,FF0C,5171,53D1,73B0") & " " & CStr(issueCount) & _
               U("9879,9700,8981,786E,8BA4,3002,8BE6,7EC6,7ED3,679C,5DF2,5199,5165,5DE5,4F5C,8868,FF1A") & " " & PROOF_SHEET, _
               vbExclamation, U("62A5,544A,6821,5BF9")
    End If
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    Application.StatusBar = False
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.Calculation = oldCalculation
    End If
    On Error GoTo 0

    MsgBox U("62A5,544A,6821,5BF9,5931,8D25,FF1A") & vbCrLf & _
           "Stage: " & currentStage & vbCrLf & _
           CStr(failureNumber) & " - " & failureText, _
           vbCritical, U("62A5,544A,6821,5BF9")
End Sub

Public Sub ProofreadCurrentReports()
    ProofreadReports
End Sub

Public Sub Auto_Open()
    InitializeReportProofreadingChangeTracking
End Sub

Public Sub InitializeReportProofreadingChangeTracking()

    If mReportProofreadChangeTracker Is Nothing Then
        Set mReportProofreadChangeTracker = _
            New clsReportProofreadChangeTracker
    End If

    EnsureProofreadingSessionRefreshRegistry
    If Not mProofreadingSessionRefreshByWorkbook.Exists( _
        ReportProofreadingSessionKey(ThisWorkbook)) Then

        mProofreadingSessionRefreshByWorkbook.Add _
            ReportProofreadingSessionKey(ThisWorkbook), True
    End If
    mReportProofreadChangeTracker.StartTracking ThisWorkbook
End Sub

Public Function ShouldTrackReportProofreadingSheet( _
    ByVal candidateSheet As Object) As Boolean

    Dim sheetName As String

    If candidateSheet Is Nothing Then Exit Function

    sheetName = CStr(candidateSheet.Name)
    If StrComp(sheetName, PROOF_SHEET, vbTextCompare) = 0 Then Exit Function
    If StrComp(sheetName, CHECK_SHEET, vbTextCompare) = 0 Then Exit Function
    If StrComp(sheetName, modReportPackage.ReportPackageLogSheetName(), _
        vbTextCompare) = 0 Then Exit Function

    ShouldTrackReportProofreadingSheet = True
End Function

Public Sub MarkReportContentChanged( _
    ByVal wb As Workbook, _
    ByVal changedSheet As Object)

    If wb Is Nothing Then Exit Sub

    If Not changedSheet Is Nothing Then
        If StrComp(CStr(changedSheet.Name), PROOF_SHEET, _
            vbTextCompare) = 0 Then

            If mWritingProofreadingResults Then Exit Sub
        ElseIf Not ShouldTrackReportProofreadingSheet(changedSheet) Then
            Exit Sub
        End If
    End If

    IncrementReportContentRevision wb
End Sub

Private Sub RunReportProofreadingIfRequired( _
    ByVal wb As Workbook, _
    ByRef issueLog As String, _
    ByRef issueCount As Long, _
    Optional ByVal selectedReportSheetName As String = vbNullString)

    InitializeReportProofreadingChangeTracking

    If IsReportProofreadingRequired(wb, selectedReportSheetName) Then
        RunReportProofreading wb, issueLog, issueCount, selectedReportSheetName
        MarkReportProofreadingCompleted wb, selectedReportSheetName
    Else
        issueLog = U("62A5,544A,5185,5BB9,672A,4FEE,6539,FF0C,6CBF,7528,6700,8FD1,4E00,6B21,6821,5BF9,7ED3,679C,3002")
        issueCount = CountStoredProofreadingIssues(wb)
    End If
End Sub

Private Sub MarkReportProofreadingCompleted( _
    ByVal wb As Workbook, _
    ByVal selectedReportSheetName As String)

    Dim contentRevision As Double
    Dim scopeKey As String

    If Not TryGetReportProofreadingMarker( _
        wb, REPORT_DATA_CHANGED_MARKER, contentRevision) Then

        contentRevision = 1
        SetReportProofreadingMarkerValue wb, REPORT_DATA_CHANGED_MARKER, _
            contentRevision
    End If

    scopeKey = BuildReportProofreadingScopeKey(selectedReportSheetName)
    SetReportProofreadingMarkerValue wb, _
        ReportProofreadingMarkerName(scopeKey), contentRevision
    SetReportProofreadingTextMarker wb, _
        REPORT_PROOFREAD_RESULT_SCOPE_MARKER, scopeKey
    SetReportProofreadingTextMarker wb, _
        REPORT_PROOFREAD_FORMULA_SIGNATURE_MARKER, _
        BuildReportProofreadingFormulaSignature(wb)
    SetProofreadingSessionRefreshRequired wb, False
End Sub

Private Function IsReportProofreadingRequired( _
    ByVal wb As Workbook, _
    ByVal selectedReportSheetName As String) As Boolean

    Dim contentRevision As Double
    Dim proofreadRevision As Double
    Dim cachedScopeKey As String
    Dim scopeKey As String
    Dim cachedFormulaSignature As String
    Dim currentFormulaSignature As String

    ' 阻断结果不可跳过下一轮查询，允许计量服务恢复后自动重试。
    If CountProofreadingErrors(wb) > 0 Then
        IsReportProofreadingRequired = True
        Exit Function
    End If

    If IsProofreadingSessionRefreshRequired(wb) Then
        IsReportProofreadingRequired = True
        Exit Function
    End If

    scopeKey = BuildReportProofreadingScopeKey(selectedReportSheetName)
    If Not TryGetReportProofreadingTextMarker( _
        wb, REPORT_PROOFREAD_RESULT_SCOPE_MARKER, cachedScopeKey) Then

        IsReportProofreadingRequired = True
        Exit Function
    End If

    If StrComp(cachedScopeKey, scopeKey, vbBinaryCompare) <> 0 Then
        IsReportProofreadingRequired = True
        Exit Function
    End If

    If Not TryGetReportProofreadingTextMarker( _
        wb, REPORT_PROOFREAD_FORMULA_SIGNATURE_MARKER, _
        cachedFormulaSignature) Then

        IsReportProofreadingRequired = True
        Exit Function
    End If

    currentFormulaSignature = BuildReportProofreadingFormulaSignature(wb)
    If currentFormulaSignature = vbNullString Or _
        StrComp(cachedFormulaSignature, currentFormulaSignature, _
        vbBinaryCompare) <> 0 Then

        IsReportProofreadingRequired = True
        Exit Function
    End If

    If Not TryGetReportProofreadingMarker( _
        wb, REPORT_DATA_CHANGED_MARKER, contentRevision) Then

        IsReportProofreadingRequired = True
        Exit Function
    End If

    If Not TryGetReportProofreadingMarker( _
        wb, ReportProofreadingMarkerName(scopeKey), proofreadRevision) Then

        IsReportProofreadingRequired = True
        Exit Function
    End If

    IsReportProofreadingRequired = (contentRevision <> proofreadRevision)
End Function

Private Sub IncrementReportContentRevision(ByVal wb As Workbook)

    Dim currentRevision As Double

    If Not TryGetReportProofreadingMarker( _
        wb, REPORT_DATA_CHANGED_MARKER, currentRevision) Then

        currentRevision = 0
    End If

    SetReportProofreadingMarkerValue wb, REPORT_DATA_CHANGED_MARKER, _
        currentRevision + 1
End Sub

Private Sub EnsureProofreadingSessionRefreshRegistry()

    If mProofreadingSessionRefreshByWorkbook Is Nothing Then
        Set mProofreadingSessionRefreshByWorkbook = _
            CreateObject("Scripting.Dictionary")
        mProofreadingSessionRefreshByWorkbook.CompareMode = vbTextCompare
    End If
End Sub

Private Function ReportProofreadingSessionKey(ByVal wb As Workbook) As String

    If wb Is Nothing Then Exit Function
    ReportProofreadingSessionKey = wb.Name & "|" & wb.Path
End Function

Private Function IsProofreadingSessionRefreshRequired( _
    ByVal wb As Workbook) As Boolean

    Dim workbookKey As String

    EnsureProofreadingSessionRefreshRegistry
    workbookKey = ReportProofreadingSessionKey(wb)
    If Not mProofreadingSessionRefreshByWorkbook.Exists(workbookKey) Then
        IsProofreadingSessionRefreshRequired = True
        Exit Function
    End If

    IsProofreadingSessionRefreshRequired = _
        CBool(mProofreadingSessionRefreshByWorkbook(workbookKey))
End Function

Private Sub SetProofreadingSessionRefreshRequired( _
    ByVal wb As Workbook, _
    ByVal refreshRequired As Boolean)

    Dim workbookKey As String

    EnsureProofreadingSessionRefreshRegistry
    workbookKey = ReportProofreadingSessionKey(wb)
    mProofreadingSessionRefreshByWorkbook(workbookKey) = refreshRequired
End Sub

Private Function BuildReportProofreadingFormulaSignature( _
    ByVal wb As Workbook) As String

    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim oneCell As Range
    Dim signatureValue As Double
    Dim cellCount As Long
    Dim scannedCells As Double
    Dim signatureIncomplete As Boolean

    If wb Is Nothing Then Exit Function

    On Error GoTo SignatureUnavailable
    signatureValue = 5381#

    For Each ws In wb.Worksheets
        If ShouldTrackReportProofreadingSheet(ws) Then
            ' 显隐变化不会触发单元格变更事件，但会改变设备校对范围。
            signatureValue = HashReportProofreadingText(signatureValue, ws.Name)
            signatureValue = HashReportProofreadingText(signatureValue, CStr(ws.Visible))
            signatureValue = HashReportProofreadingScopeState( _
                ws, signatureValue, scannedCells, signatureIncomplete)
            Set formulaCells = Nothing
            On Error Resume Next
            Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            If Err.Number <> 0 Then Err.Clear
            On Error GoTo SignatureUnavailable

            If Not formulaCells Is Nothing Then
                For Each oneCell In formulaCells.Cells
                    cellCount = cellCount + 1
                    signatureValue = HashReportProofreadingText( _
                        signatureValue, ws.CodeName)
                    signatureValue = HashReportProofreadingText( _
                        signatureValue, oneCell.Address(False, False))
                    signatureValue = HashReportProofreadingText( _
                        signatureValue, CStr(oneCell.Formula))
                    signatureValue = HashReportProofreadingText( _
                        signatureValue, _
                        ReportProofreadingFormulaValueText(oneCell))
                Next oneCell
            End If
        End If
    Next ws

    ' 扫描被截断或中途出错时签名已不能代表实际内容：返回空串表示"不可缓存"，
    ' 由 IsReportProofreadingRequired 强制重新校对。否则超限区域只剩一个固定标记，
    ' 把普通数字改成日期格式这类不触发单元格事件的修改会继续沿用上一次结论。
    If signatureIncomplete Then Exit Function

    BuildReportProofreadingFormulaSignature = CStr(cellCount) & ":" & _
        Format$(signatureValue, "0")
    Exit Function

SignatureUnavailable:
    BuildReportProofreadingFormulaSignature = vbNullString
End Function

' 校对范围只覆盖打印区域内的可见单元格，日期识别还依赖单元格数字格式。
' 打印区域调整、行列显隐（含筛选）和纯格式修改都不会触发单元格修改事件，
' 因此必须由缓存签名自己纳入这些状态：否则取消隐藏过期设备行之后，
' 上一次"零错误"的结论会被继续复用，新纳入范围的设备不再复查。
' signatureIncomplete 为"本次签名不可代表实际内容"的出参：区域块数或单元格数
' 超限、以及扫描中途出错时置 True，调用方据此把整个签名判为不可缓存。
Private Function HashReportProofreadingScopeState( _
    ByVal ws As Worksheet, _
    ByVal currentValue As Double, _
    ByRef scannedCells As Double, _
    ByRef signatureIncomplete As Boolean) As Double

    Dim outputRange As Range
    Dim visibleCells As Range
    Dim oneArea As Range
    Dim areaIndex As Long

    HashReportProofreadingScopeState = currentValue
    If ws Is Nothing Then Exit Function

    On Error GoTo ScopeUnavailable

    ' 打印区域即校对的输出范围；未设置打印区域时退化为已用区域
    Set outputRange = GetEffectiveReportOutputRange(ws)
    If outputRange Is Nothing Then
        HashReportProofreadingScopeState = _
            HashReportProofreadingText(currentValue, "NOSCOPE")
        Exit Function
    End If

    currentValue = HashReportProofreadingText( _
        currentValue, outputRange.Address(False, False))

    ' 单个单元格调用 SpecialCells 会被 Excel 扩大到整张表，这里直接按单元格处理。
    ' 行列数相乘按 Double 计算，避免整表区域的单元格数超出 Long 范围。
    If CDbl(outputRange.Rows.Count) * CDbl(outputRange.Columns.Count) = 1# Then
        HashReportProofreadingScopeState = HashReportProofreadingScopeCellTypes( _
            outputRange, currentValue, scannedCells, signatureIncomplete)
        Exit Function
    End If

    On Error Resume Next
    Set visibleCells = outputRange.SpecialCells(xlCellTypeVisible)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo ScopeUnavailable

    If visibleCells Is Nothing Then
        HashReportProofreadingScopeState = _
            HashReportProofreadingText(currentValue, "NOVISIBLE")
        Exit Function
    End If

    ' 可见区域的块数与几何形状随行列显隐变化，取消隐藏一行即改变签名
    currentValue = HashReportProofreadingText( _
        currentValue, "V" & CStr(visibleCells.Areas.Count))

    For areaIndex = 1 To visibleCells.Areas.Count
        If areaIndex > PROOF_SCOPE_MAX_AREAS Then
            ' 截断标记对所有未扫描区域都一样，无法反映其中的变化
            signatureIncomplete = True
            currentValue = HashReportProofreadingText(currentValue, "AREACAP")
            Exit For
        End If

        Set oneArea = visibleCells.Areas(areaIndex)
        currentValue = HashReportProofreadingText(currentValue, _
            CStr(oneArea.Row) & ":" & CStr(oneArea.Column) & ":" & _
            CStr(oneArea.Rows.Count) & ":" & CStr(oneArea.Columns.Count))
        currentValue = HashReportProofreadingScopeCellTypes( _
            oneArea, currentValue, scannedCells, signatureIncomplete)
    Next areaIndex

    HashReportProofreadingScopeState = currentValue
    Exit Function

ScopeUnavailable:
    signatureIncomplete = True
    HashReportProofreadingScopeState = _
        HashReportProofreadingText(currentValue, "SCOPEERROR")
End Function

' Range.Value 按单元格数字格式返回值，日期格式的数值会以 Date 类型返回，
' 因此登记日期类型单元格的位置就能覆盖"只改格式不改值"造成的日期语义变化。
' 单次签名的扫描量设上限，异常大的已用区域只记录一个截断标记。
Private Function HashReportProofreadingScopeCellTypes( _
    ByVal targetArea As Range, _
    ByVal currentValue As Double, _
    ByRef scannedCells As Double, _
    ByRef signatureIncomplete As Boolean) As Double

    Dim areaValues As Variant
    Dim areaCellCount As Double
    Dim rowIndex As Long
    Dim columnIndex As Long

    HashReportProofreadingScopeCellTypes = currentValue
    If targetArea Is Nothing Then Exit Function

    On Error GoTo CellTypesUnavailable

    areaCellCount = CDbl(targetArea.Rows.Count) * CDbl(targetArea.Columns.Count)
    If scannedCells + areaCellCount > PROOF_SCOPE_MAX_CELLS Then
        ' 超出扫描额度的区域没有登记任何日期格式，纯格式修改就看不出来
        signatureIncomplete = True
        HashReportProofreadingScopeCellTypes = _
            HashReportProofreadingText(currentValue, "FMTCAP")
        Exit Function
    End If
    scannedCells = scannedCells + areaCellCount

    areaValues = targetArea.Value
    If Not IsArray(areaValues) Then
        If VarType(areaValues) = vbDate Then
            HashReportProofreadingScopeCellTypes = _
                HashReportProofreadingNumber(currentValue, 1#)
        End If
        Exit Function
    End If

    For rowIndex = LBound(areaValues, 1) To UBound(areaValues, 1)
        For columnIndex = LBound(areaValues, 2) To UBound(areaValues, 2)
            If VarType(areaValues(rowIndex, columnIndex)) = vbDate Then
                currentValue = HashReportProofreadingNumber( _
                    currentValue, CDbl(rowIndex) * 16384# + CDbl(columnIndex))
            End If
        Next columnIndex
    Next rowIndex

    HashReportProofreadingScopeCellTypes = currentValue
    Exit Function

CellTypesUnavailable:
    signatureIncomplete = True
    HashReportProofreadingScopeCellTypes = _
        HashReportProofreadingText(currentValue, "FMTERROR")
End Function

Private Function HashReportProofreadingNumber( _
    ByVal currentValue As Double, _
    ByVal numberValue As Double) As Double

    currentValue = currentValue * 257# + numberValue
    currentValue = currentValue - _
        Fix(currentValue / 2147483629#) * 2147483629#

    HashReportProofreadingNumber = currentValue
End Function

Private Function ReportProofreadingFormulaValueText( _
    ByVal formulaCell As Range) As String

    If IsError(formulaCell.Value2) Then
        ReportProofreadingFormulaValueText = "ERROR:" & formulaCell.Text
    Else
        ReportProofreadingFormulaValueText = CStr(formulaCell.Value2)
    End If
End Function

Private Function HashReportProofreadingText( _
    ByVal currentValue As Double, _
    ByVal valueText As String) As Double

    Dim characterIndex As Long
    Dim characterCode As Long

    For characterIndex = 1 To Len(valueText)
        characterCode = AscW(Mid$(valueText, characterIndex, 1))
        If characterCode < 0 Then characterCode = characterCode + 65536
        currentValue = currentValue * 257# + characterCode
        currentValue = currentValue - _
            Fix(currentValue / 2147483629#) * 2147483629#
    Next characterIndex

    HashReportProofreadingText = currentValue
End Function

Private Function BuildReportProofreadingScopeKey( _
    ByVal selectedReportSheetName As String) As String

    Dim characterIndex As Long
    Dim characterCode As Long

    selectedReportSheetName = Trim$(selectedReportSheetName)
    If selectedReportSheetName = vbNullString Then
        BuildReportProofreadingScopeKey = "ALL"
        Exit Function
    End If

    BuildReportProofreadingScopeKey = "S"
    For characterIndex = 1 To Len(selectedReportSheetName)
        characterCode = AscW(Mid$(selectedReportSheetName, characterIndex, 1))
        If characterCode < 0 Then characterCode = characterCode + 65536
        BuildReportProofreadingScopeKey = BuildReportProofreadingScopeKey & _
            Right$("0000" & Hex$(characterCode), 4)
    Next characterIndex
End Function

Private Function ReportProofreadingMarkerName( _
    ByVal scopeKey As String) As String

    ReportProofreadingMarkerName = REPORT_PROOFREAD_MARKER_PREFIX & scopeKey
End Function

Private Sub SetReportProofreadingMarkerValue( _
    ByVal wb As Workbook, _
    ByVal markerName As String, _
    ByVal markerValue As Double)

    Dim workbookName As Name
    Dim markerFormula As String

    If wb Is Nothing Then Exit Sub

    markerFormula = "=" & Trim$(Str$(markerValue))

    On Error Resume Next
    wb.Names(markerName).Delete
    On Error GoTo 0

    Set workbookName = wb.Names.Add( _
        Name:=markerName, RefersTo:=markerFormula, Visible:=False)
End Sub

Private Sub SetReportProofreadingTextMarker( _
    ByVal wb As Workbook, _
    ByVal markerName As String, _
    ByVal markerValue As String)

    Dim workbookName As Name
    Dim markerFormula As String

    If wb Is Nothing Then Exit Sub

    markerFormula = "=""" & Replace(markerValue, """", """""") & """"

    On Error Resume Next
    wb.Names(markerName).Delete
    On Error GoTo 0

    Set workbookName = wb.Names.Add( _
        Name:=markerName, RefersTo:=markerFormula, Visible:=False)
End Sub

Private Function TryGetReportProofreadingMarker( _
    ByVal wb As Workbook, _
    ByVal markerName As String, _
    ByRef markerValue As Double) As Boolean

    Dim workbookName As Name
    Dim markerFormula As String

    If wb Is Nothing Then Exit Function

    On Error GoTo MarkerUnavailable
    Set workbookName = wb.Names(markerName)
    markerFormula = Trim$(CStr(workbookName.RefersTo))
    If Left$(markerFormula, 1) = "=" Then _
        markerFormula = Mid$(markerFormula, 2)
    If markerFormula = vbNullString Then Exit Function

    markerValue = Val(markerFormula)
    TryGetReportProofreadingMarker = (markerValue > 0)
    Exit Function

MarkerUnavailable:
    TryGetReportProofreadingMarker = False
End Function

Private Function TryGetReportProofreadingTextMarker( _
    ByVal wb As Workbook, _
    ByVal markerName As String, _
    ByRef markerValue As String) As Boolean

    Dim workbookName As Name
    Dim markerFormula As String

    If wb Is Nothing Then Exit Function

    On Error GoTo MarkerUnavailable
    Set workbookName = wb.Names(markerName)
    markerFormula = Trim$(CStr(workbookName.RefersTo))
    If Left$(markerFormula, 1) = "=" Then _
        markerFormula = Mid$(markerFormula, 2)
    If Len(markerFormula) < 2 Then Exit Function
    If Left$(markerFormula, 1) <> """" Or _
        Right$(markerFormula, 1) <> """" Then Exit Function

    markerValue = Mid$(markerFormula, 2, Len(markerFormula) - 2)
    markerValue = Replace(markerValue, """""", """")
    TryGetReportProofreadingTextMarker = True
    Exit Function

MarkerUnavailable:
    TryGetReportProofreadingTextMarker = False
End Function

Public Function RunReportProofreadingCacheSelfTests() As String

    Dim fixtureWorkbook As Workbook
    Dim fixtureSheet As Worksheet
    Dim proofSheet As Worksheet
    Dim logSheet As Worksheet
    Dim tracker As clsReportProofreadChangeTracker
    Dim contentRevisionBefore As Double
    Dim contentRevisionAfter As Double
    Dim originalEnableEvents As Boolean
    Dim originalCalculation As XlCalculation
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo TestFailed

    Set fixtureWorkbook = Workbooks.Add(xlWBATWorksheet)
    Set fixtureSheet = fixtureWorkbook.Worksheets(1)
    fixtureSheet.Name = "CacheFixture"
    fixtureSheet.Range("A1").Value2 = 1
    fixtureSheet.Range("A2").Formula = "=A1"

    Set tracker = New clsReportProofreadChangeTracker
    tracker.StartTracking fixtureWorkbook

    MarkReportContentChanged fixtureWorkbook, fixtureSheet
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    AssertProofreadingCacheCondition _
        Not IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        "A completed single-report cache must be reusable for the same report."
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportB"), _
        "A completed single-report cache must not satisfy another report."
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, vbNullString), _
        "A completed single-report cache must not satisfy a batch run."

    Set logSheet = fixtureWorkbook.Worksheets.Add(After:=fixtureSheet)
    logSheet.Name = modReportPackage.ReportPackageLogSheetName()
    TryGetReportProofreadingMarker fixtureWorkbook, _
        REPORT_DATA_CHANGED_MARKER, contentRevisionBefore
    MarkReportContentChanged fixtureWorkbook, logSheet
    TryGetReportProofreadingMarker fixtureWorkbook, _
        REPORT_DATA_CHANGED_MARKER, contentRevisionAfter
    AssertProofreadingCacheCondition _
        contentRevisionBefore = contentRevisionAfter, _
        "Internal report-package log writes must not invalidate proofreading."

    Set proofSheet = fixtureWorkbook.Worksheets.Add(After:=logSheet)
    proofSheet.Name = PROOF_SHEET
    MarkReportContentChanged fixtureWorkbook, proofSheet
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        "A manual proofreading-result edit must invalidate its cache."

    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.Visible = xlSheetHidden
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("9690,85CF,62A5,544A,540E,5FC5,987B,91CD,65B0,786E,5B9A,6821,5BF9,8303,56F4,3002")
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.Visible = xlSheetVisible
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("53D6,6D88,9690,85CF,540E,5FC5,987B,91CD,65B0,6821,5BF9,65B0,589E,62A5,544A,3002")

    ' 行列显隐、打印区域和数字格式都不触发单元格修改事件，只能由缓存签名兜住：
    ' 取消隐藏过期设备行后若继续复用上一次结果，新纳入范围的设备就不再复查。
    fixtureSheet.Range("A5").Value2 = 44927
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.Rows(5).Hidden = True
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("9690,85CF,8BBE,5907,884C,540E,5FC5,987B,91CD,65B0,786E,5B9A,6821,5BF9,8303,56F4,3002")

    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.Rows(5).Hidden = False
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("53D6,6D88,9690,85CF,8BBE,5907,884C,540E,5FC5,987B,91CD,65B0,6821,5BF9,65B0,7EB3,5165,8303,56F4,7684,8BBE,5907,3002")

    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.PageSetup.PrintArea = "$A$1:$A$3"
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("7F29,5C0F,6253,5370,533A,57DF,540E,5FC5,987B,91CD,65B0,786E,5B9A,6821,5BF9,8303,56F4,3002")

    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.PageSetup.PrintArea = vbNullString
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    fixtureSheet.Range("A5").NumberFormat = "yyyy-mm-dd"
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("6570,503C,6539,6210,65E5,671F,683C,5F0F,540E,5FC5,987B,91CD,65B0,8BC6,522B,6709,6548,671F,3002")
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"

    ' 打印区域超出扫描额度时，超限区段只留一个固定截断标记，签名不再代表实际内容；
    ' 纯格式修改不触发单元格事件，继续复用上一次结论就会漏掉新识别出来的有效期。
    fixtureSheet.PageSetup.PrintArea = "$A$1:$CV$2500"
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("626B,63CF,989D,5EA6,7528,5C3D,540E,7B7E,540D,4E0D,53EF,590D,7528,FF0C") & _
        U("5FC5,987B,91CD,65B0,6821,5BF9,3002")

    fixtureSheet.PageSetup.PrintArea = vbNullString
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    AssertProofreadingCacheCondition _
        Not IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("6253,5370,533A,57DF,6062,590D,6B63,5E38,540E") & _
        U("6821,5BF9,7ED3,679C,5E94,91CD,65B0,53EF,7F13,5B58,3002")

    proofSheet.Range("D5").Value2 = U("8BBE,5907,6709,6548,671F,81EA,52A8,66F4,65B0")
    proofSheet.Range("G5").Value2 = U("9519,8BEF")
    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        U("8BBE,5907,66F4,65B0,5931,8D25,540E,5FC5,987B,5141,8BB8,4E0B,4E00,8F6E,91CD,65B0,67E5,8BE2,3002")
    proofSheet.Range("D5:G5").ClearContents

    MarkReportProofreadingCompleted fixtureWorkbook, "ReportA"
    originalEnableEvents = Application.EnableEvents
    originalCalculation = Application.Calculation
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    fixtureSheet.Range("A1").Value2 = 2
    Application.EnableEvents = originalEnableEvents
    fixtureSheet.Calculate
    Application.Calculation = originalCalculation
    AssertProofreadingCacheCondition _
        IsReportProofreadingRequired(fixtureWorkbook, "ReportA"), _
        "A formula-result change must invalidate its cache even without SheetChange."

    fixtureWorkbook.Close SaveChanges:=False
    RunReportProofreadingCacheSelfTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error Resume Next
    Application.EnableEvents = originalEnableEvents
    Application.Calculation = originalCalculation
    If Not fixtureWorkbook Is Nothing Then fixtureWorkbook.Close SaveChanges:=False
    On Error GoTo 0
    RunReportProofreadingCacheSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureDescription
End Function

Public Function RunDeviceRefreshWorkflowSelfTests() As String

    Dim fixture As Workbook
    Dim reportWs As Worksheet
    Dim recordWs As Worksheet
    Dim settingsWs As Worksheet
    Dim issueLog As String
    Dim issueCount As Long
    Dim failureText As String
    Dim parsedDate As Date
    Dim datePrecision As Long
    ' 2026-09-19 第四轮审查修复（§6.3 消除重复扫描）：结果表读取每次都要从第 5 行
    ' 扫到末行，而断言的条件与失败消息都要用同一个值。先一次性读进本地变量，
    ' 断言只读变量——既省掉一半扫描，也保证「判定用的值」与「打印出来的值」一致。
    Dim c5Level As String
    Dim c5Detail As String
    Dim c6Level As String
    Dim c7Level As String
    Dim c7Detail As String
    Dim c8Level As String
    Dim parseFailLocation As String
    Dim parseFailCountText As String
    Dim c13Level As String
    Dim c9Level As String
    Dim c14Level As String
    Dim d3Level As String
    Dim c15Level As String
    Dim c16Level As String
    Dim scanTimeoutRows As Long
    Dim missingFieldRows As Long

    On Error GoTo TestFailed

    ' 报告日期链路固定取原文最先出现的日期；有效期链路另有「取最后一个」断言。
    AssertProofreadingCacheCondition _
        TryParseDateValue("2026-08-19 2029-08-18", parsedDate, datePrecision) And _
        Format$(parsedDate, "yyyy-mm-dd") = "2026-08-19", _
        U("62A5,544A,65E5,671F,94FE,8DEF,4E0E,6709,6548,671F,5165,53E3,7684,53D6,65E5,671F") & _
        U("53E3,5F84,5FC5,987B,5404,81EA,4FDD,6301,FF1A") & _
        U("62A5,544A,94FE,8DEF,53D6,7B2C,4E00,4E2A,3001") & _
        U("6709,6548,671F,5165,53E3,53D6,6700,540E,4E00,4E2A,3002")

    ' 混写时仍按原文位置取首项；具体抽取规则由 ExtractDatesFromText 的契约注释持有。
    AssertProofreadingCacheCondition _
        TryParseDateValue("2029-08-18 2026" & U("5E74") & "8" & U("6708") & "19" & _
            U("65E5"), parsedDate, datePrecision) And _
        Format$(parsedDate, "yyyy-mm-dd") = "2029-08-18", _
        U("62A5,544A,65E5,671F,94FE,8DEF,5FC5,987B,53D6,539F,6587,6700,5148,51FA,73B0") & _
        U("7684,65E5,671F,FF1A,6DF7,5199,65F6,4E0D,5F97,53D6,5230,540E,51FA,73B0") & _
        U("7684,90A3,4E2A,3002")

    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set reportWs = fixture.Worksheets(1)
    reportWs.Name = "RDE"
    reportWs.Range("B1").Value2 = "TEST-001"
    reportWs.Range("A2:B2").Value = Array("VIN", "LS5A2DME5TA200024")
    AssertDateExtractionConsumerPaths fixture, reportWs
    reportWs.Range("C113").NumberFormat = "yyyy-mm-dd"
    reportWs.Range("C113").Value = DateSerial(2024, 6, 15)
    Set recordWs = fixture.Worksheets.Add(After:=reportWs)
    recordWs.Name = U("65B0,8BB0,5F55,5355")
    recordWs.Range("A1").Value2 = "RDE" & U("8BB0,5F55,5355")
    recordWs.Range("A2:B2").Value = reportWs.Range("A2:B2").Value
    recordWs.Range("A3:C3").Value = Array( _
        U("8BBE,5907,7F16,53F7"), U("8BBE,5907,540D,79F0"), U("6709,6548,671F"))
    recordWs.Range("A4:B4").Value = Array("DEV-001", U("5E95,76D8,6D4B,529F,673A"))
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)

    ' 有效期列按真实记录单的列宽设置。实测（2026-09-18 第二轮红轮）：默认列宽下
    ' C8.Text 会返回 "#######"——日期语义的单元格放不下时 Excel 用 # 填充显示。
    ' 2026-09-19 第四轮审查修复后判别已不读 .Text（原因直接来自解析器），列宽不再
    ' 影响结论；仍然保留这一行，让夹具在人工打开时可读，也留住这条实测结论。
    recordWs.Columns("C").ColumnWidth = 20

    ' 2026-09-18 审查修复（P1 消除静默跳过）用例夹具：有效期列里一处「命中日期形态、
    ' 但整体解析失败」的填写（C5，2026-13-45 是人工录入笔误），
    ' 以及一处纯数字填写（C6，称重次数 3）。前者必须出提示行，后者维持静默。
    ' 2026-09-18 第二轮审查修复（P0 按拒绝原因分流）新增两行：
    ' C7 = 9999-08-19（B7 有设备名）：解析成功但年份越窗，必须出「年份超出判定窗」
    ' 的独立提示（第一轮会把它混进「无法解析」，文案为假——红轮）；
    ' C8 = 2026-08-19（B8 留空）：日期完全可解析，仅因行内无设备名被跳过——按
    ' CONTEXT.md L22 该行本就不参与校准判断，必须维持静默（第一轮会报「无法解析」，
    ' 对该格为假——红轮核心用例）。
    recordWs.Range("A5").Value2 = "DEV-SUSPECT"
    recordWs.Range("B5").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C5").NumberFormat = "General"
    recordWs.Range("C5").Value2 = "2026-13-45"
    recordWs.Range("A6").Value2 = "DEV-COUNT"
    recordWs.Range("B6").Value2 = U("79F0,91CD,6B21,6570")
    recordWs.Range("C6").NumberFormat = "General"
    recordWs.Range("C6").Value2 = 3
    recordWs.Range("A7").Value2 = "DEV-YEAROUT"
    recordWs.Range("B7").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C7").NumberFormat = "General"
    recordWs.Range("C7").Value2 = "9999-08-19"
    recordWs.Range("A8").Value2 = "DEV-NO-NAME"
    recordWs.Range("C8").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C8").Value = DateSerial(2026, 8, 19)

    ' 2026-09-19 第四轮审查修复（计划 §5.4 重叠扫描窗去重）：第二个有效期表头放在
    ' 第 10 行——与首个表头（第 3 行）相距 7 行，远小于
    ' RECORD_CALIBRATION_SCAN_DOWN_ROWS=40，两个表头的向下扫描窗因此必然重叠。
    ' C12、C13 落在重叠区且行内有设备名，会被两个表头各评估一次：
    '   C12 = 2026-13-45（ASCII 写法）——修复前拒绝登记不去重，同一格计数两次、
    '         地址列出两次（"C12,C12"），这是本用例的红态；
    '   C13 = 2026年13月45日（中文写法）——修复前 .Text 前缀正则只认 ASCII 分隔符，
    '         整类静默，修复后必须与 ASCII 写法同样可见，且同样只登记一次。
    recordWs.Range("A10:C10").Value = Array( _
        U("8BBE,5907,7F16,53F7"), U("8BBE,5907,540D,79F0"), U("6709,6548,671F"))
    recordWs.Range("A12").Value2 = "DEV-OVERLAP-ASCII"
    recordWs.Range("B12").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C12").NumberFormat = "@"
    recordWs.Range("C12").Value2 = "2026-13-45"
    recordWs.Range("A13").Value2 = "DEV-OVERLAP-CN"
    recordWs.Range("B13").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C13").NumberFormat = "@"
    recordWs.Range("C13").Value2 = _
        "2026" & U("5E74") & "13" & U("6708") & "45" & U("65E5")

    ' 2026-09-19 收尾（议题 03）：标准号与设备编号不是日期值。ISO 正则是非锚定的，
    ' "GB18352.6-2016" 会被切出 8352.6-20（合法日期、年份越窗）、"SN-2024-12-3456"
    ' 会被切出 2024-12-34（日非法）：两者在删除 LooksLikeYearPrefixedDateText 之前
    ' 都是静默的，之后各出一条提示行——这就是「日期形态必须锚定成独立词元」被一起
    ' 删掉后露出来的误报面。两格行内都有设备名，走的是真实扫描路径。
    recordWs.Range("A9").Value2 = "DEV-STD-NUMBER"
    recordWs.Range("B9").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C9").NumberFormat = "@"
    recordWs.Range("C9").Value2 = "GB18352.6-2016"
    recordWs.Range("A14").Value2 = "DEV-SN-NUMBER"
    recordWs.Range("B14").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C14").NumberFormat = "@"
    recordWs.Range("C14").Value2 = "SN-2024-12-3456"

    ' 表头行右侧 8 列同样在扫描窗内，但表头行不是设备数据行，不应进入日期解析。
    ' D3 与数据行 C5 放同一个非法日期：C5 必须可见，D3 必须静默，才能证明行位置条件。
    recordWs.Range("D3").NumberFormat = "@"
    recordWs.Range("D3").Value2 = "2026-13-45"

    ' 2026-09-19 收尾（议题 03）：同一类「无设备名」的行，可见性必须一致。C15、C16 都
    ' 不填设备名，一个填非法日期（2026-13-45），一个填年份越窗的日期（9999-08-19）。
    ' 按 CONTEXT.md L22 两行都不参与校准判断、都必须静默；修复前「解析失败」先于设备名
    ' 判定返回，C15 因此出了一条提示行，而 C16 静默——同类行两种可见性。
    recordWs.Range("A15").Value2 = "DEV-NO-NAME-BAD"
    recordWs.Range("C15").NumberFormat = "@"
    recordWs.Range("C15").Value2 = "2026-13-45"
    recordWs.Range("A16").Value2 = "DEV-NO-NAME-YEAROUT"
    recordWs.Range("C16").NumberFormat = "@"
    recordWs.Range("C16").Value2 = "9999-08-19"

    Set settingsWs = fixture.Worksheets.Add(After:=recordWs)
    settingsWs.Name = SETTINGS_SHEET
    settingsWs.Range("A13").Value2 = "RDE"
    settingsWs.Range("D13").Value2 = "'RDE'!B1"

    modQueryAdapter.EnableControlledAdapters

    ' 受控写回夹具由自测自己开启：正式校对入口不接受任何"允许模拟写回"的开关，
    ' 且每次执行结束都会关闭夹具，因此每次调用入口前都要重新开启。
    modQueryAdapter.BeginControlledWritebackFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    AssertProofreadingCacheCondition _
        CDate(recordWs.Range("C4").Value) = DateAdd("yyyy", 1, Date), _
        U("6B63,5F0F,6821,5BF9,5165,53E3,5FC5,987B,66F4,65B0,8FC7,671F,8BBE,5907,3002")
    AssertProofreadingCacheCondition _
        modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        U("6BCF,8F6E,53EA,67E5,8BE2,4E00,6B21,3002")

    ' 2026-09-19 第四轮审查修复（§6.3）：结果表只扫一遍，断言条件与失败消息共用同一值。
    c5Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C5")
    c5Detail = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C5")
    c6Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C6")
    c7Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C7")
    c7Detail = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C7")
    c8Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C8")
    c13Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C13")
    parseFailLocation = ProofreadingResultFieldAtLocation( _
        fixture, recordWs.Name, "C12", "E")
    ' 2026-09-19 收尾（议题 01）：同一行还要读「当前内容」列（F，本处为 COUNT=n）。
    ' 复用同一个通用字段读取器，不新增生产测试接口，也不碰拒绝登记簿的内部结构。
    parseFailCountText = ProofreadingResultFieldAtLocation( _
        fixture, recordWs.Name, "C12", "F")
    ' 2026-09-19 收尾（议题 03）：标准号、设备编号所在格与表头行右侧格，三处都要看。
    c9Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C9")
    c14Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C14")
    d3Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "D3")
    ' 2026-09-19 收尾（议题 03）：无设备名的两行——非法日期与年份越窗必须同样静默。
    c15Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C15")
    c16Level = ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C16")

    ' 2026-09-18 审查修复（P1 消除静默跳过）：疑似日期未能解析必须看得见——
    ' C5 的结果行必须是「警告」级（提示级、非阻断），C6 的纯数字填写不得出结果行。
    AssertProofreadingCacheCondition _
        StrComp(c5Level, U("8B66,544A"), vbTextCompare) = 0, _
        U("7591,4F3C,65E5,671F,672A,80FD,89E3,6790,7684,586B,5199") & _
        U("5FC5,987B,51FA,63D0,793A,884C") & _
        U("FF08,975E,963B,65AD,FF09,FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c5Level
    ' 2026-09-19 第三轮审查修复（Spec (a)1）：plan-round2.md:193 夹具表要求 C5 的文案
    ' 为「无法解析」，此前只断言级别——该文案在绿态无任何断言钉住。C7 钉的是年份越窗
    ' 那条，两条分流必须各自为真，少任何一条都留出「合并回一句」的回归口子。
    AssertProofreadingCacheCondition _
        InStr(1, c5Detail, _
            U("6574,4F53,65E0,6CD5,89E3,6790,4E3A,65E5,671F"), _
            vbTextCompare) > 0, _
        U("89E3,6790,5931,8D25,7C7B,7684,63D0,793A,5FC5,987B,9648,8FF0") & _
        U("6574,4F53,65E0,6CD5,89E3,6790,4E3A,65E5,671F,FF0C") & _
        U("4E0D,5F97,9648,8FF0,5E74,4EFD,8D85,7A97") & _
        U("FF08,5BF9,8BE5,683C,4E3A,5047,FF09,FF0C,5F53,524D,5185,5BB9,FF1A") & _
        c5Detail
    AssertProofreadingCacheCondition _
        c6Level = vbNullString, _
        U("7EAF,6570,5B57,586B,5199,FF08,79F0,91CD,6B21,6570,0020,0033,FF09") & _
        U("4E0D,5F97,4EA7,751F,63D0,793A,884C,FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c6Level

    ' 2026-09-18 第二轮审查修复（P0/P1 按拒绝原因分流）：
    ' C7（9999-08-19，B7 有设备名）：解析成功但年份越窗——必须出「警告」级提示行，
    ' 且文案必须是「年份超出判定窗」而非「无法解析」（后者对该格为假）。
    AssertProofreadingCacheCondition _
        StrComp(c7Level, U("8B66,544A"), vbTextCompare) = 0, _
        U("5E74,4EFD,8D85,7A97,7684,586B,5199,5FC5,987B,51FA,8B66,544A,7EA7,63D0,793A,884C") & _
        U("FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c7Level
    AssertProofreadingCacheCondition _
        InStr(1, c7Detail, _
            U("5E74,4EFD,8D85,51FA") & CStr(PROOF_MIN_YEAR) & U("2013") & _
                CStr(PROOF_MAX_YEAR) & U("5224,5B9A,7A97"), _
            vbTextCompare) > 0, _
        U("5E74,4EFD,8D85,7A97,7684,63D0,793A,5FC5,987B,9648,8FF0") & _
        U("5E74,4EFD,8D85,51FA,5224,5B9A,7A97") & _
        U("FF0C,4E0D,5F97,9648,8FF0,65E0,6CD5,89E3,6790,FF08,5BF9,8BE5,683C,4E3A,5047,FF09") & _
        U("FF0C,5F53,524D,5185,5BB9,FF1A") & _
        c7Detail
    ' C8（2026-08-19，B8 留空）：日期完全可解析，仅因行内无设备名被跳过——
    ' 按 CONTEXT.md L22 该行本就不参与校准判断，不得出任何结果行。
    AssertProofreadingCacheCondition _
        c8Level = vbNullString, _
        U("65E0,8BBE,5907,540D,7684,884C,672C,5C31,4E0D,53C2,4E0E,6821,51C6,5224,65AD") & _
        U("FF08,0043,004F,004E,0054,0045,0058,0054,002E,006D,0064,0020,004C,0032,0032,FF09") & _
        U("FF0C,4E0D,5F97,62A5,65E0,6CD5,89E3,6790,FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c8Level

    ' 2026-09-19 第四轮审查修复（计划 §5.4）：重叠扫描窗下同一格只登记一次。
    ' C12 落在两个有效期表头的向下扫描窗重叠区，修复前会被登记两次，地址列出两次。
    AssertProofreadingCacheCondition _
        ProofreadingLocationMatchCount( _
            parseFailLocation, recordWs.Name, "C12") = 1, _
        U("91CD,53E0,626B,63CF,7A97,4E0B,540C,4E00,683C,53EA,5F97,767B,8BB0,4E00,6B21,FF0C") & _
        U("5F53,524D,4F4D,7F6E,4E32,FF1A") & _
        parseFailLocation
    ' 中文写法的非法日期必须与 ASCII 写法同样可见：旧前缀正则只认 - / . 三种分隔符，
    ' 「2026年13月45日」整类静默，正是本轮要消灭的漏检。
    AssertProofreadingCacheCondition _
        StrComp(c13Level, U("8B66,544A"), vbTextCompare) = 0, _
        U("4E2D,6587,5199,6CD5,7684,975E,6CD5,65E5,671F,5FC5,987B,540C,6837,51FA,63D0,793A") & _
        U("884C,FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c13Level
    AssertProofreadingCacheCondition _
        ProofreadingLocationMatchCount( _
            parseFailLocation, recordWs.Name, "C13") = 1, _
        U("4E2D,6587,5199,6CD5,7684,975E,6CD5,65E5,671F,4E5F,53EA,5F97,767B,8BB0,4E00,6B21") & _
        U("FF0C,5F53,524D,4F4D,7F6E,4E32,FF1A") & _
        parseFailLocation

    ' 日期形态必须是独立词元，不得从标准号、设备编号里切出一段当日期。C9（标准号）
    ' 修复前被判成年份越窗、C14（设备编号）被判成解析失败；两格都不得产出提示行。
    ' 放在计数断言之前：这两格一旦重新出提示行，先红的就是「它们本不该有提示行」，
    ' 而不是下游那个被撑大的 COUNT。
    AssertProofreadingCacheCondition _
        c9Level = vbNullString, _
        U("6807,51C6,53F7,FF08,0047,0042,0031,0038") & _
        U("0033,0035,0032,002E,0036,002D,0032,0030") & _
        U("0031,0036,FF09,4E0D,662F,65E5,671F,503C") & _
        U("FF0C,4E0D,5F97,4EA7,751F,63D0,793A,884C") & _
        U("FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c9Level
    AssertProofreadingCacheCondition _
        c14Level = vbNullString, _
        U("8BBE,5907,7F16,53F7,FF08,0053,004E,002D") & _
        U("0032,0030,0032,0034,002D,0031,0032,002D") & _
        U("0033,0034,0035,0036,FF09,4E0D,662F,65E5") & _
        U("671F,503C,FF0C,4E0D,5F97,4EA7,751F,63D0") & _
        U("793A,884C,FF0C,5F53,524D,7ED3,679C,8868") & _
        U("FF1A") & _
        c14Level
    AssertProofreadingCacheCondition _
        d3Level = vbNullString, _
        U("6709,6548,671F,8868,5934,53F3,4FA7,975E,6CD5,65E5,671F") & _
        U("4E0D,662F,8BBE,5907,6570,636E,884C,FF0C,4E0D,5F97,4EA7,751F") & _
        U("63D0,793A,884C,FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        d3Level

    ' 2026-09-19 收尾（议题 03）：设备名是 CONTEXT.md L22 的独立条件，判定顺序必须在
    ' 「在写日期但写错了」之前。C15 与 C16 都没填设备名：修复前 C15（2026-13-45）因
    ' 解析失败先返回而出了提示行，C16（9999-08-19）却静默——同一类行两种可见性。
    ' 两行都必须静默，这条断言与 C16 那条一起把「同类行可见性一致」钉死。
    AssertProofreadingCacheCondition _
        c15Level = vbNullString, _
        U("65E0,8BBE,5907,540D,7684,884C,672C,5C31") & _
        U("4E0D,53C2,4E0E,6821,51C6,5224,65AD,FF0C") & _
        U("586B,0020,0032,0030,0032,0036,002D,0031") & _
        U("0033,002D,0034,0035,0020,4E0E,586B,0020") & _
        U("0039,0039,0039,0039,002D,0030,0038,002D") & _
        U("0031,0039,0020,5FC5,987B,540C,6837,9759") & _
        U("9ED8,FF0C,4E0D,5F97,4EA7,751F,63D0,793A") & _
        U("884C,FF0C,5F53,524D,7ED3,679C,8868,FF1A") & _
        c15Level
    AssertProofreadingCacheCondition _
        c16Level = vbNullString, _
        U("65E0,8BBE,5907,540D,7684,884C,672C,5C31") & _
        U("4E0D,53C2,4E0E,6821,51C6,5224,65AD,FF0C") & _
        U("5E74,4EFD,8D8A,7A97,7684,586B,5199,540C") & _
        U("6837,5FC5,987B,9759,9ED8,FF0C,5F53,524D") & _
        U("7ED3,679C,8868,FF1A") & _
        c16Level

    ' 2026-09-19 收尾（议题 01）：地址唯一只是这条提示的两种输出之一——「当前内容」的
    ' COUNT 必须同样按唯一单元格计。C5、C12、C13 是三个唯一的解析失败格，只许数出 3。
    ' 生产实现先去重再递增，当前结论正确；但此前没有任何断言钉住计数，于是「地址修好、
    ' 计数仍重复」这种半回归可以悄悄通过。断言与失败消息共用上面读到的同一个值。
    AssertProofreadingCacheCondition _
        StrComp(parseFailCountText, "COUNT=3", vbTextCompare) = 0, _
        U("89E3,6790,5931,8D25,63D0,793A,7684,8BA1") & _
        U("6570,5FC5,987B,6309,552F,4E00,5355,5143") & _
        U("683C,8BA1,FF1A,4E09,4E2A,552F,4E00,89E3") & _
        U("6790,5931,8D25,683C,FF08,0043,0035,3001") & _
        U("0043,0031,0032,3001,0043,0031,0033,FF09") & _
        U("5FC5,987B,6570,51FA,0020,0043,004F,0055") & _
        U("004E,0054,003D,0033,FF0C,5F53,524D,5185") & _
        U("5BB9,FF1A") & _
        parseFailCountText

    ' 2026-09-19 第四轮审查修复（计划 §6.1）：「位置」列的表名只出现在整串开头，
    ' 后续地址继承它。修复前按逗号先切分、再逐段找表名，没有前缀的后续段一律当作
    ' 表名匹配，于是别的表的地址串会误命中本表的同名单元格。
    AssertProofreadingCacheCondition _
        Not ProofreadingLocationCoversCell( _
            U("5176,4ED6") & recordWs.Name & "!C5,C8", recordWs.Name, "C8"), _
        U("5176,4ED6,8868,7684,4F4D,7F6E,4E32,4E0D,5F97,547D,4E2D") & _
        U("672C,8868,7684,540C,540D,5355,5143,683C,3002")
    AssertProofreadingCacheCondition _
        ProofreadingLocationCoversCell( _
            recordWs.Name & "!C5,C8", recordWs.Name, "C8"), _
        U("672C,8868,4F4D,7F6E,4E32,4E2D,7684,540E,7EED,5730,5740") & _
        U("5FC5,987B,7EE7,627F,9996,6BB5,8868,540D,3002")

    ' 提示级结果不得阻断：警告不计入 CountProofreadingErrors，内容未再修改时下一轮
    ' 必须沿用最近一次校对结果（若它被当成阻断，这里会重跑而不是复用缓存）。
    ' 作用域必须与首轮一致（首轮不限定报告），否则缓存键不同、必然重跑。
    modQueryAdapter.BeginControlledWritebackFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    AssertProofreadingCacheCondition _
        InStr(1, issueLog, U("6CBF,7528,6700,8FD1,4E00,6B21,6821,5BF9,7ED3,679C"), _
            vbTextCompare) > 0, _
        U("7591,4F3C,65E5,671F,672A,80FD,89E3,6790,53EA,51FA,63D0,793A,884C") & _
        U("FF0C,4E0D,5F97,963B,65AD,FF1A") & _
        U("5185,5BB9,672A,518D,4FEE,6539,65F6,4E0B,4E00,8F6E,5FC5,987B") & _
        U("6CBF,7528,6700,8FD1,4E00,6B21,6821,5BF9,7ED3,679C,3002")

    recordWs.Range("A4").Value2 = "DEV-SAME-EXPIRED"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)
    MarkReportContentChanged fixture, recordWs
    modQueryAdapter.BeginControlledWritebackFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount, "RDE"
    AssertProofreadingCacheCondition CountProofreadingErrors(fixture) > 0, _
        U("5355,4EFD,8303,56F4,5185,4ECD,8FC7,671F,8BBE,5907,5FC5,987B,963B,65AD,3002")
    modQueryAdapter.BeginControlledWritebackFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount, "RDE"
    AssertProofreadingCacheCondition _
        modDeviceExpiryRefresh.GetControlledQueryCount() = 1, _
        U("6CA1,6709,5185,5BB9,4FEE,6539,65F6,4ECD,987B,5728,4E0B,4E00,8F6E,91CD,67E5,FF0C,4E0D,80FD,8DE8,8F6E,590D,7528,5931,8D25,7ED3,679C,3002")

    reportWs.Visible = xlSheetHidden
    modQueryAdapter.BeginControlledWritebackFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    AssertProofreadingCacheCondition _
        modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        U("9690,85CF,62A5,544A,4E0D,5F97,89E6,53D1,67E5,8BE2,3002")
    reportWs.Visible = xlSheetVisible

    ' 2026-09-21 修复（扫描超时的假阴性）：扫描预算被截断时不得断言
    ' 「未识别到校准/检定有效期字段」——夹具记录单 C 列就是有效期列，这句为假。
    ' 超时行必须在（阻断由它承担），结论行必须不在。
    MarkReportContentChanged fixture, recordWs
    modQueryAdapter.BeginControlledWritebackFixture
    modDeviceExpiryRefresh.BeginForcedScanBudgetExpiredFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount, "RDE"
    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture
    scanTimeoutRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", "CALIBRATION_SCAN_TIMEOUT")
    missingFieldRows = CountProofreadingResultsWithFieldText( _
        fixture, "F", U("672A,8BC6,522B,5230,6821,51C6,002F,68C0") & _
        U("5B9A,6709,6548,671F,5B57,6BB5"))
    AssertProofreadingCacheCondition scanTimeoutRows > 0, _
        U("626B,63CF,88AB,9884,7B97,622A,65AD,65F6") & _
        U("5FC5,987B,767B,8BB0,8D85,65F6,7ED3,679C") & _
        U("5E76,963B,65AD,FF0C,5F53,524D,884C,6570") & _
        U("FF1A") & CStr(scanTimeoutRows)
    AssertProofreadingCacheCondition missingFieldRows = 0, _
        U("626B,63CF,672A,5B8C,6210,4E0D,5F97,65AD") & _
        U("8A00,672A,8BC6,522B,5230,6709,6548,671F") & _
        U("5B57,6BB5,FF08,8BB0,5F55,5355,91CC,6709") & _
        U("8FD9,4E00,5217,FF09,FF0C,5F53,524D,884C") & _
        U("6570,FF1A") & CStr(missingFieldRows)
    AssertProofreadingCacheCondition CountProofreadingErrors(fixture) > 0, _
        U("626B,63CF,672A,5B8C,6210,5FC5,987B,4FDD") & _
        U("6301,963B,65AD,3002")

    reportWs.Range("C113").ClearContents
    MarkReportContentChanged fixture, reportWs
    modQueryAdapter.BeginControlledWritebackFixture
    RunReportProofreadingIfRequired fixture, issueLog, issueCount
    AssertProofreadingCacheCondition _
        modDeviceExpiryRefresh.GetControlledQueryCount() = 0, _
        U("7F3A,5C11,8BD5,9A8C,65E5,671F,4E0D,5F97,67E5,8BE2,3002")
    AssertProofreadingCacheCondition CountProofreadingErrors(fixture) > 0, _
        U("7F3A,5C11,8BD5,9A8C,65E5,671F,5FC5,987B,4FDD,6301,963B,65AD,3002")

    fixture.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
    RunDeviceRefreshWorkflowSelfTests = "PASS"
    Exit Function

TestFailed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunDeviceRefreshWorkflowSelfTests = "FAIL: " & failureText
End Function

' ============================================================================
' ----------------------------------------------------------------------------
' ============================================================================
Public Function RunMultiVehicleReportSelfTests() As String

    Dim fixture As Workbook
    Dim exhaustWs As Worksheet
    Dim crankWs As Worksheet
    Dim evapWs As Worksheet
    Dim recordWs As Worksheet
    Dim settingsWs As Worksheet
    Dim failureText As String
    Dim exhaustName As String
    Dim crankName As String
    Dim evapName As String
    Dim slotRows As Long
    Dim levelText As String
    Dim summaryText As String
    Dim locationText As String
    Dim actualText As String
    Dim reportNumberBefore As String
    Dim originalTestText As String
    Dim originalTestFormat As String
    Dim dateSeparator As Variant
    Dim separatorIndex As Long
    Dim segmentEndDay As Long
    Dim expectedLevel As String
    Dim expectedFirstLevel As String
    Dim originalCrankTestText As String
    Dim crossDateRows As Long
    Dim crossMileageRows As Long
    Dim noticeRows As Long

    On Error GoTo TestFailed

    exhaustName = U("6392,6C14")
    crankName = U("66F2,8F74,7BB1")
    evapName = U("84B8,53D1")

    mMultiVehicleSelfTestStep = "build-exhaust"
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set exhaustWs = fixture.Worksheets(1)
    exhaustWs.Name = exhaustName
    BuildMultiVehicleExhaustLayout exhaustWs, "WT-20250401-01"
    originalTestText = CStr(exhaustWs.Range("C116").Value2)
    mMultiVehicleSelfTestStep = "build-crankcase"
    Set crankWs = fixture.Worksheets.Add(After:=exhaustWs)
    crankWs.Name = crankName
    BuildMultiVehicleReferenceSlotLayout crankWs, "WT-20250401-02", exhaustName
    mMultiVehicleSelfTestStep = "build-evap"
    Set evapWs = fixture.Worksheets.Add(After:=crankWs)
    evapWs.Name = evapName
    BuildMultiVehicleReferenceSlotLayout evapWs, "WT-20250401-03", exhaustName
    mMultiVehicleSelfTestStep = "build-record"
    Set recordWs = fixture.Worksheets.Add(After:=evapWs)
    recordWs.Name = U("65B0,8BB0,5F55,5355")
    recordWs.Range("A1").Value2 = exhaustName & U("8BB0,5F55,5355")
    recordWs.Range("A2:B2").Value = Array("VIN", MULTI_VEHICLE_VIN_1)
    mMultiVehicleSelfTestStep = "build-settings"
    Set settingsWs = fixture.Worksheets.Add(After:=recordWs)
    settingsWs.Name = SETTINGS_SHEET
    settingsWs.Range("A13").Value2 = exhaustName
    settingsWs.Range("D13").Value2 = "'" & exhaustName & "'!B1"
    settingsWs.Range("A14").Value2 = crankName
    settingsWs.Range("D14").Value2 = "'" & crankName & "'!B1"
    settingsWs.Range("A15").Value2 = evapName
    settingsWs.Range("D15").Value2 = "'" & evapName & "'!B1"

    modQueryAdapter.EnableControlledAdapters

    ' One filled slot still uses the labeled layout and its actual value cells.
    mMultiVehicleSelfTestStep = "single-car"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("58F9,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("58F9,8F86,62A5,544A,4E0D,5F97,51FA,591A,8F66,69FD,4F4D,7ED3,679C,FF0C,5F53,524D") & _
        U("884C,6570,FF1A") & _
        CStr(slotRows)
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "R65") = vbNullString, _
        "A slot label must not be read as the sample date."

    ' A future date in the first slot must be reported at the slot location.
    exhaustWs.Range("S65").NumberFormat = "yyyy-mm-dd"
    exhaustWs.Range("S65").Value = DateSerial(2999, 1, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#")
    AssertMultiVehicleCondition slotRows = 0 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0, _
        "The first slot's future date must be reported at 1#: " & _
        levelText

    mMultiVehicleSelfTestStep = "two-cars"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("4E24,8F86,90FD,586B,9F50,65F6,4E0D,5F97,51FA,69FD,4F4D,7ED3,679C,FF0C,5F53,524D") & _
        U("884C,6570,FF1A") & _
        CStr(slotRows)
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
        U("653E,884C,7684,4E24,8F86,62A5,544A,4E0D,5F97,51FA,9010,8F66,7ED3,679C,884C,3002")

    mMultiVehicleSelfTestStep = "shared-partial-year"
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 2), True)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
        "One abbreviated date range must apply to both vehicles."

    mMultiVehicleSelfTestStep = "per-vehicle-date-segments"
    exhaustWs.Range("S66").Value = DateSerial(2025, 4, 10)
    For Each dateSeparator In Array(U("3001"), U("FF0C"), U("FF1B"), vbLf)
        separatorIndex = separatorIndex + 1
        segmentEndDay = 11
        expectedLevel = vbNullString
        expectedFirstLevel = vbNullString
        If separatorIndex Mod 2 = 0 Then
            segmentEndDay = 4
            expectedLevel = U("9519,8BEF")
        End If
        If separatorIndex = 4 Then
            exhaustWs.Range("S65").Value = DateSerial(2025, 4, 3)
            segmentEndDay = 11
            expectedLevel = vbNullString
            expectedFirstLevel = U("9519,8BEF")
        End If
        exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
            SlotTestDateText(DateSerial(2025, 4, 1)) & U("81F3") & _
            SlotTestDateText(DateSerial(2025, 4, 2)) & CStr(dateSeparator) & _
            SlotTestDateText(DateSerial(2025, 4, segmentEndDay))
        slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
        AssertMultiVehicleCondition slotRows = 0 And _
            ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = _
                expectedFirstLevel And _
            ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = expectedLevel, _
            "Each separator must assign the second date to 2#."
    Next dateSeparator
    AssertMultiVehicleCondition separatorIndex = 4, _
        "All four date separators must be exercised."
    exhaustWs.Range("S65").Value = DateSerial(2025, 3, 20)

    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 4))
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = U("9519,8BEF"), _
        "The second vehicle must be checked against its own test end date."

    ' Slot 2 arrives on April 10, so losing the April 11 end date must fail.
    mMultiVehicleSelfTestStep = "range-separator-variants"
    For Each dateSeparator In Array("~", U("5230"))
        exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
            SlotTestDateText(DateSerial(2025, 4, 1)) & CStr(dateSeparator) & _
            SlotTestDateText(DateSerial(2025, 4, 11), True)
        slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
        AssertMultiVehicleCondition slotRows = 0 And _
            ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
            ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
            "A range joined by " & CStr(dateSeparator) & " must keep its end date."
    Next dateSeparator

    mMultiVehicleSelfTestStep = "day-only-end"
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("81F3") & "11" & U("65E5")
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
        "An end date without year and month must reuse the start month."

    mMultiVehicleSelfTestStep = "yearless-segment"
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 2), True) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 11), True)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
        "A later segment without a year must reuse the previous segment's year."

    mMultiVehicleSelfTestStep = "partial-year-reversed"
    exhaustWs.Range("S66").Value = DateSerial(2025, 3, 21)
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 12)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 2), True)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    summaryText = ProofreadingResultDetailAtLocation(fixture, exhaustName, "1#")
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = U("9519,8BEF") And _
        InStr(1, summaryText, U("5F00,59CB,65E5,671F,665A,4E8E,7ED3,675F,65E5,671F")) > 0, _
        "An abbreviated end date before the start date must block."

    mMultiVehicleSelfTestStep = "dash-in-location"
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("5728") & "A" & U("2014") & "B"
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
        "A dash in the location text must not start a date range."

    ' A date cell must remain readable when its displayed format is unrecognized.
    mMultiVehicleSelfTestStep = "date-value-fallback"
    originalTestFormat = CStr(exhaustWs.Range("C116").NumberFormat)
    exhaustWs.Range("C116").NumberFormat = "dd.mm.yyyy"
    exhaustWs.Range("C116").Value = DateSerial(2025, 4, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#") = vbNullString, _
        "A date value with an unrecognized display format must still be read: " & _
        "rows=" & CStr(slotRows) & "; 1#=" & _
        ProofreadingResultDetailAtLocation(fixture, exhaustName, "1#") & "; 2#=" & _
        ProofreadingResultDetailAtLocation(fixture, exhaustName, "2#")
    exhaustWs.Range("C116").NumberFormat = originalTestFormat
    exhaustWs.Range("C116").Value2 = originalTestText

    mMultiVehicleSelfTestStep = "same-month-date-order"
    exhaustWs.Range("S66").Value = DateSerial(2025, 4, 1)
    exhaustWs.Range("S69").Value = DateSerial(2025, 4, 3)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        CountProofreadingResultsWithFieldText( _
            fixture, "D", U("65E5,671F,987A,5E8F")) = 2, _
        "Both production-after-send and production-after-test must block " & _
        "within the same month."
    exhaustWs.Range("S66").Value = DateSerial(2025, 3, 21)
    exhaustWs.Range("S69").Value = DateSerial(2025, 3, 2)

    exhaustWs.Range("S66").NumberFormat = "yyyy-mm-dd"
    exhaustWs.Range("S66").Value = DateSerial(2025, 5, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#")
    actualText = ProofreadingResultFieldAtLocation(fixture, exhaustName, "2#", "F")
    AssertMultiVehicleCondition slotRows = 0 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 And _
        InStr(1, actualText, CStr(CDbl(DateSerial(2025, 5, 1))), vbTextCompare) > 0, _
        U("591A,8F66,62A5,544A,7684,9010,8F66,7ED3,679C,5FC5,987B,843D,5728,6837,8F66,5E8F") & _
        U("53F7,4E0A,FF0C,5F53,524D,7EA7,522B,FF1A") & _
        levelText & U("FF1B,5F53,524D,5185,5BB9,FF1A") & actualText
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "S66") = vbNullString, _
        U("591A,8F66,62A5,544A,4E0D,5F97,518D,628A,7ED3,679C,5199,5728,69FD,4F4D,5355,5143") & _
        U("683C,5730,5740,4E0A,3002")

    exhaustWs.Range("S66").Value = DateSerial(2025, 3, 21)
    mMultiVehicleSelfTestStep = "two-car-mileage"
    exhaustWs.Range("T121").Value = -5
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultLevelAtLocation(fixture, exhaustName, "2#")
    AssertMultiVehicleCondition slotRows = 0 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0, _
        U("591A,8F66,62A5,544A,7684,91CC,7A0B,95EE,9898,5FC5,987B,9010,8F66,5F52,5C5E,FF0C") & _
        U("5F53,524D,7EA7,522B,FF1A") & _
        levelText

    exhaustWs.Range("T121").Value = 1300
    exhaustWs.Range("T120").Value = 600000
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#")
    AssertMultiVehicleCondition slotRows = 0 And _
        StrComp(levelText, U("8B66,544A"), vbTextCompare) = 0, _
        U("7B2C,4E00,8F86,7684,91CC,7A0B,63D0,793A,5FC5,987B,5199,5728,0020,0031,0023,0020") & _
        U("4E0A,FF0C,5F53,524D,7EA7,522B,FF1A") & _
        levelText

    mMultiVehicleSelfTestStep = "three-cars"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("53C1,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    FillMultiVehicleExhaustSlot exhaustWs, 3, DateSerial(2025, 3, 22), _
        DateSerial(2025, 3, 3), MULTI_VEHICLE_VIN_3, 1400
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("4E09,8F86,90FD,586B,9F50,65F6,4E0D,5F97,51FA,69FD,4F4D,7ED3,679C,FF0C,5F53,524D") & _
        U("884C,6570,FF1A") & _
        CStr(slotRows)

    mMultiVehicleSelfTestStep = "three-date-segments"
    exhaustWs.Range("S67").Value = DateSerial(2025, 4, 10)
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 11))
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "3#") = vbNullString, _
        "The third date segment must belong to 3#."
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 4))
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "3#") = U("9519,8BEF"), _
        "The third vehicle must use its own test end date."
    exhaustWs.Range("S67").Value = DateSerial(2025, 3, 22)
    exhaustWs.Range("C116").Value2 = originalTestText

    mMultiVehicleSelfTestStep = "date-segment-count"
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 2))
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 1 And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "1#") = U("9519,8BEF"), _
        "Two date segments for three vehicles must block."
    exhaustWs.Range("C116").Value2 = originalTestText

    exhaustWs.Range("S70").NumberFormat = "yyyy-mm-dd"
    exhaustWs.Range("S70").Value = DateSerial(2999, 1, 1)
    exhaustWs.Range("T135").Value = 600000
    exhaustWs.Range("L97").Value = DateSerial(2999, 1, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultLevelAtLocation(fixture, exhaustName, "3#")
    AssertMultiVehicleCondition slotRows = 0 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0, _
        U("7B2C,4E09,8F86,7684,65E5,671F,95EE,9898,5FC5,987B,5199,5728,0020,0033,0023,0020") & _
        U("4E0A,FF0C,5F53,524D,7EA7,522B,FF1A") & _
        levelText
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "S70") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "K97") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "H111") = vbNullString And _
        ProofreadingResultLevelAtLocation(fixture, exhaustName, "S135") = vbNullString, _
        U("7ED3,679C,533A,7684,0020,0031,0023,002F,0032,0023,002F,0033,0023,0020,4E0D,5F97") & _
        U("88AB,5F53,6210,6837,8F66,69FD,4F4D,3002")

    mMultiVehicleSelfTestStep = "slot-count-mismatch"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("58F9,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "G")
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    AssertMultiVehicleCondition slotRows = 1 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 And _
        InStr(1, summaryText, U("5DF2,586B,6837,8F66,6570"), vbTextCompare) > 0, _
        U("5DF2,586B,69FD,4F4D,6570,4E0E,8868,5934,6837,54C1,6570,91CF,4E0D,4E00,81F4,65F6") & _
        U("5FC5,987B,963B,65AD,FF0C,5F53,524D,884C,6570,FF1A") & _
        CStr(slotRows) & U("FF1B,6587,6848,FF1A") & summaryText

    reportNumberBefore = CStr(exhaustWs.Range("B1").Value2)
    exhaustWs.Range("B1").Value2 = "WT-1#2#3#"
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    AssertMultiVehicleCondition slotRows = 1 And _
        InStr(1, summaryText, U("5DF2,586B,6837,8F66,6570"), vbTextCompare) > 0, _
        U("62A5,544A,7F16,53F7,4E0D,5F97,53C2,4E0E,6837,8F66,69FD,4F4D,5224,5B9A,3002")
    exhaustWs.Range("B1").Value2 = reportNumberBefore

    mMultiVehicleSelfTestStep = "partial-fill"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    ClearMultiVehicleCell exhaustWs.Range("S69")
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "G")
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    locationText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "E")
    AssertMultiVehicleCondition slotRows = 1 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 And _
        InStr(1, summaryText, U("53EA,586B,4E86,90E8,5206,5B57,6BB5"), vbTextCompare) > 0 And _
        InStr(1, summaryText, U("751F,4EA7,65E5,671F"), vbTextCompare) > 0 And _
        InStr(1, locationText, "2#", vbTextCompare) > 0, _
        U("69FD,4F4D,90E8,5206,586B,5199,65F6,5FC5,987B,963B,65AD,5E76,6307,51FA,7F3A,4EC0") & _
        U("4E48,FF0C,5F53,524D,4F4D,7F6E,FF1A") & _
        locationText & U("FF1B,6587,6848,FF1A") & summaryText

    mMultiVehicleSelfTestStep = "sequence-gap"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    FillMultiVehicleExhaustSlot exhaustWs, 3, DateSerial(2025, 3, 22), _
        DateSerial(2025, 3, 3), MULTI_VEHICLE_VIN_3, 1400
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    AssertMultiVehicleCondition slotRows = 1 And _
        InStr(1, summaryText, U("8DF3,53F7"), vbTextCompare) > 0, _
        U("5DF2,586B,69FD,4F4D,8DF3,53F7,65F6,5FC5,987B,963B,65AD,FF0C,5F53,524D,884C,6570") & _
        U("FF1A") & _
        CStr(slotRows) & U("FF1B,6587,6848,FF1A") & summaryText

    mMultiVehicleSelfTestStep = "vin-duplicate"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_1, 1300
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    AssertMultiVehicleCondition slotRows = 1 And _
        InStr(1, summaryText, U("0056,0049,004E,76F8,540C"), vbTextCompare) > 0, _
        U("540C,4E00,62A5,544A,5185,4E24,4E2A,69FD,4F4D,0056,0049,004E,76F8,540C,65F6,5FC5") & _
        U("987B,963B,65AD,FF0C,5F53,524D,884C,6570,FF1A") & _
        CStr(slotRows) & U("FF1B,6587,6848,FF1A") & summaryText

    mMultiVehicleSelfTestStep = "layout-partial"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    ClearMultiVehicleCell exhaustWs.Range("B120")
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "G")
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    actualText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "F")
    AssertMultiVehicleCondition slotRows = 1 And _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 And _
        InStr(1, actualText, "VIN", vbTextCompare) > 0 And _
        InStr(1, summaryText, U("53EA,6709,90E8,5206"), vbTextCompare) > 0, _
        U("53EA,6709,90E8,5206,5B57,6BB5,627E,5230,5E8F,53F7,6807,7B7E,65F6,5FC5,987B,963B") & _
        U("65AD,FF0C,5F53,524D,884C,6570,FF1A") & _
        CStr(slotRows) & U("FF1B,5F53,524D,5185,5BB9,FF1A") & actualText & _
        U("FF1B,6587,6848,FF1A") & summaryText

    exhaustWs.Range("S65").NumberFormat = "yyyy-mm-dd"
    exhaustWs.Range("S65").Value = DateSerial(2999, 1, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    levelText = ProofreadingResultLevelAtLocation(fixture, exhaustName, "S65")
    AssertMultiVehicleCondition _
        StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0, _
        U("6A21,677F,5F02,5E38,65F6,5FC5,987B,4FDD,7559,73B0,6709,5355,8F66,8BFB,53D6,8DEF") & _
        U("5F84,FF0C,5F53,524D,7EA7,522B,FF1A") & _
        levelText
    exhaustWs.Range("B120").Value2 = "VIN"

    mMultiVehicleSelfTestStep = "empty-values"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    exhaustWs.Range("S67").NumberFormat = _
        "yyyy" & """" & U("5E74") & """" & "mm" & """" & U("6708") & """" & _
        "dd" & """" & U("65E5") & """"
    exhaustWs.Range("S67").Formula = "=Z200"
    exhaustWs.Range("S70").Value2 = U("2014,2014")
    exhaustWs.Range("H122").Value2 = "/"
    exhaustWs.Range("T122").Value = 0
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("7A7A,767D,3001,0030,3001,96F6,503C,65E5,671F,3001,2014,2014,3001,002F,0020,90FD") & _
        U("5FC5,987B,89C6,4E3A,672A,586B,FF0C,5F53,524D,884C,6570,FF1A") & _
        CStr(slotRows)

    mMultiVehicleSelfTestStep = "crankcase-reference"
    crankWs.Range("F68").Value2 = U("8D30,8F86")
    slotRows = RunMultiVehicleSlotRound(fixture, crankName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("5F15,7528,7A7A,767D,683C,4EA7,751F,7684,96F6,503C,65E5,671F,5FC5,987B,89C6,4E3A") & _
        U("672A,586B,FF0C,5F53,524D,884C,6570,FF1A") & _
        CStr(slotRows)
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, crankName, "3#") = vbNullString, _
        U("672A,586B,7684,69FD,4F4D,4E0D,5F97,51FA,9010,8F66,7ED3,679C,884C,3002")

    mMultiVehicleSelfTestStep = "out-of-list"
    evapWs.Range("F68").Value2 = U("58F9,8F86")
    slotRows = RunMultiVehicleSlotRound(fixture, evapName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("540D,5355,5916,62A5,544A,4E0D,5F97,6309,6837,8F66,69FD,4F4D,8BFB,53D6,FF0C,5F53") & _
        U("524D,884C,6570,FF1A") & _
        CStr(slotRows)
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, evapName, "2#") = vbNullString, _
        U("540D,5355,5916,62A5,544A,4E0D,5F97,628A,7ED3,679C,5199,5728,6837,8F66,5E8F,53F7") & _
        U("4E0A,3002")

    mMultiVehicleSelfTestStep = "scope-exclusion"
    ClearMultiVehicleExhaustSlots exhaustWs
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    exhaustWs.Rows(66).Hidden = True
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "H")
    actualText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "F")
    AssertMultiVehicleCondition slotRows = 1 And _
        InStr(1, actualText, U("9001,6837,65E5,671F"), vbTextCompare) > 0 And _
        InStr(1, summaryText, U("53EA,6709,90E8,5206"), vbTextCompare) > 0, _
        U("5B57,6BB5,540D,5408,5E76,533A,5185,7684,9690,85CF,884C,5FC5,987B,6309,73B0,6709") & _
        U("8303,56F4,89C4,5219,6392,9664,FF0C,5F53,524D,5F53,524D,5185,5BB9,FF1A") & _
        actualText & U("FF1B,6587,6848,FF1A") & summaryText
    exhaustWs.Rows(66).Hidden = False

    mMultiVehicleSelfTestStep = "hidden-label-column"
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        "Restoring the hidden row must restore the complete slot layout."
    exhaustWs.Columns("R").Hidden = True
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    actualText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "F")
    AssertMultiVehicleCondition slotRows = 1 And _
        InStr(1, actualText, U("9001,6837,65E5,671F"), vbTextCompare) > 0 And _
        InStr(1, actualText, U("751F,4EA7,65E5,671F"), vbTextCompare) > 0, _
        "Hidden label columns must exclude their slot fields: " & actualText
    exhaustWs.Columns("R").Hidden = False

    exhaustWs.Visible = xlSheetHidden
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("9690,85CF,62A5,544A,4E0D,5F97,4EA7,751F,69FD,4F4D,7ED3,679C,FF0C,5F53,524D,884C") & _
        U("6570,FF1A") & _
        CStr(slotRows)
    exhaustWs.Visible = xlSheetVisible

    ' Labels below a one-row field name are outside that field's slot area.
    mMultiVehicleSelfTestStep = "anchor-height"
    exhaustWs.Range("N65:Q67").UnMerge
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    actualText = ProofreadingResultFieldForCheckType( _
        fixture, MultiVehicleSlotCheckType(), "F")
    AssertMultiVehicleCondition slotRows = 1 And _
        InStr(1, actualText, U("9001,6837,65E5,671F"), vbTextCompare) > 0, _
        "Labels below the field anchor must not fill that field: " & actualText
    exhaustWs.Range("N65:Q67").Merge

    ' Cross-report checks must treat each filled slot as its own vehicle
    ' record and name every record 报告名!样车序号 in the results. The
    ' crankcase mirrors the exhaust slots through formulas, so both reports
    ' describe the same two VINs. The out-of-list evaporation report is
    ' dropped from the settings for these rounds so the cross groups stay
    ' exactly the two VINs of the two slot reports.
    originalCrankTestText = CStr(crankWs.Range("C108").Value2)
    settingsWs.Range("A15").ClearContents
    settingsWs.Range("D15").ClearContents
    exhaustWs.Range("F68").Value2 = U("8D30,8F86")
    ClearMultiVehicleExhaustSlots exhaustWs
    FillMultiVehicleExhaustSlot exhaustWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot exhaustWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    exhaustWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 1)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 3)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 4))
    crankWs.Range("C108").Value2 = exhaustWs.Range("C116").Value2

    ' A crankcase production date that differs from its exhaust slot must be
    ' reported once, naming both records as 报告名!样车序号.
    mMultiVehicleSelfTestStep = "cross-production"
    crankWs.Range("S68").NumberFormat = "yyyy-mm-dd"
    crankWs.Range("S68").Value = DateSerial(2025, 3, 5)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName, wholeWorkbook:=True)
    crossDateRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", CrossDateConsistencyCheckType())
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, CrossDateConsistencyCheckType(), "F")
    AssertMultiVehicleCondition slotRows = 0 And crossDateRows = 1 And _
        StrComp(summaryText, exhaustName & "!1#=2025-03-01; " & _
            crankName & "!1#=2025-03-05", vbTextCompare) = 0, _
        "Cross-report production mismatch must name both slot records: " & _
        "rows=" & CStr(crossDateRows) & "; text=" & summaryText
    crankWs.Range("S68").Formula = "='" & exhaustName & "'!S68"

    ' A later crankcase test end over unchanged mileage must trip the mileage
    ' rule for each VIN, naming both records with their slot labels.
    mMultiVehicleSelfTestStep = "cross-mileage"
    crankWs.Range("C108").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 10)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 11)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 12)) & U("81F3") & _
        SlotTestDateText(DateSerial(2025, 4, 13))
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName, wholeWorkbook:=True)
    crossMileageRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", CrossMileagePhysicsCheckType())
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, CrossMileagePhysicsCheckType(), "F")
    crossDateRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", CrossDateConsistencyCheckType())
    AssertMultiVehicleCondition slotRows = 0 And crossMileageRows = 2 And _
        crossDateRows = 0 And _
        StrComp(summaryText, exhaustName & "!1#[2025-04-02, 1200.0 km] <-> " & _
            crankName & "!1#[2025-04-11, 1200.0 km]", vbTextCompare) = 0, _
        "Cross-report mileage rule must name both slot records: rows=" & _
        CStr(crossMileageRows) & "; dateRows=" & CStr(crossDateRows) & _
        "; text=" & summaryText

    ' A crankcase send date drifting beyond the warning window must carry the
    ' slot label of each report in the send-date summary.
    mMultiVehicleSelfTestStep = "cross-send-gap"
    crankWs.Range("C108").Value2 = exhaustWs.Range("C116").Value2
    crankWs.Range("S66").NumberFormat = "yyyy-mm-dd"
    crankWs.Range("S66").Value = DateSerial(2025, 4, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName, wholeWorkbook:=True)
    crossDateRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", CrossDateConsistencyCheckType())
    summaryText = ProofreadingResultFieldForCheckType( _
        fixture, CrossDateConsistencyCheckType(), "F")
    levelText = ProofreadingResultFieldForCheckType( _
        fixture, CrossDateConsistencyCheckType(), "G")
    AssertMultiVehicleCondition slotRows = 0 And crossDateRows = 1 And _
        StrComp(summaryText, exhaustName & "!2#=2025-03-21; " & _
            crankName & "!2#=2025-04-01", vbTextCompare) = 0 And _
        StrComp(levelText, U("8B66,544A"), vbTextCompare) = 0, _
        "Cross-report send-date gap must name both slot records: rows=" & _
        CStr(crossDateRows) & "; level=" & levelText & "; text=" & summaryText
    crankWs.Range("S66").Formula = "='" & exhaustName & "'!S66"
    crankWs.Range("C108").Value2 = originalCrankTestText
    settingsWs.Range("A15").Value2 = evapName
    settingsWs.Range("D15").Value2 = "'" & evapName & "'!B1"

    ' Issue 05: the record form of a multi-vehicle report is maintained by
    ' hand, so no slot VIN may be compared with it. Even a record VIN matching
    ' no slot must not raise a mismatch, and the skipped comparison must stay
    ' visible as exactly one non-blocking notice per multi-vehicle report.
    mMultiVehicleSelfTestStep = "record-vin-notice"
    recordWs.Range("B2").Value2 = "LS5A2DME5TA299999"
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName)
    AssertMultiVehicleCondition slotRows = 0, _
        U("591A,8F66,62A5,544A,4E0D,5F97,51FA,69FD,4F4D,7ED3,679C,FF0C,5F53,524D,884C,6570,FF1A") & _
        CStr(slotRows)
    AssertMultiVehicleCondition _
        CountProofreadingResultsWithFieldText( _
            fixture, "D", "RECORD_REPORT_FIELD_MISMATCH") = 0, _
        "A multi-vehicle report must not compare any slot VIN with the record form."
    noticeRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", U(RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE))
    levelText = ProofreadingResultFieldForCheckType( _
        fixture, U(RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE), "G")
    actualText = ProofreadingResultFieldForCheckType( _
        fixture, U(RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE), "H")
    AssertMultiVehicleCondition noticeRows = 1 And _
        StrComp(levelText, U("8B66,544A"), vbTextCompare) = 0 And _
        StrComp(actualText, U(RECORD_VIN_NOTICE_EXPECTED_TEXT), vbTextCompare) = 0, _
        "One non-blocking notice must say the record VIN is checked by hand: " & _
        "rows=" & CStr(noticeRows) & "; level=" & levelText & "; text=" & actualText

    ' A report without labeled slots (here the out-of-list evaporation sheet)
    ' keeps comparing its record-form VIN: the mismatch stays blocking and no
    ' manual-check notice appears.
    mMultiVehicleSelfTestStep = "record-vin-single-car"
    recordWs.Range("A4").Value2 = evapName & U("8BB0,5F55,5355")
    recordWs.Range("A5:B5").Value = Array("VIN", "LS5A2DME5TA200099")
    slotRows = RunMultiVehicleSlotRound(fixture, evapName)
    AssertMultiVehicleCondition slotRows = 0, _
        "An out-of-list report must not produce slot results: " & CStr(slotRows)
    AssertMultiVehicleCondition _
        CountProofreadingResultsWithFieldText( _
            fixture, "D", "RECORD_REPORT_FIELD_MISMATCH") = 1, _
        "A single-vehicle report must keep blocking on a record-form VIN mismatch."
    AssertMultiVehicleCondition _
        CountProofreadingResultsWithFieldText( _
            fixture, "D", U(RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE)) = 0, _
        "A single-vehicle report must not get the manual-check notice."

    ' In a whole-workbook round every multi-vehicle report registers exactly
    ' one notice of its own, and the out-of-list report registers none.
    slotRows = RunMultiVehicleSlotRound(fixture, exhaustName, wholeWorkbook:=True)
    noticeRows = CountProofreadingResultsWithFieldText( _
        fixture, "D", U(RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE))
    AssertMultiVehicleCondition slotRows = 0 And noticeRows = 2, _
        "Each multi-vehicle report must register its own notice once: rows=" & _
        CStr(noticeRows) & "; dump=" & DumpProofreadingRowsForCheckType( _
            fixture, U(RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE))

    fixture.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
    RunMultiVehicleReportSelfTests = "PASS"
    Exit Function

TestFailed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunMultiVehicleReportSelfTests = "FAIL: " & failureText & " @" & mMultiVehicleSelfTestStep
End Function

Public Function RunMultiVehicleDeviceExpirySelfTests() As String

    Dim fixture As Workbook
    Dim reportWs As Worksheet
    Dim sharedReportWs As Worksheet
    Dim recordWs As Worksheet
    Dim settingsWs As Worksheet
    Dim reportName As String
    Dim stepName As String
    Dim resultText As String
    Dim slotRows As Long
    Dim calibrationTestEnd As Date
    Dim reopenPath As String

    On Error GoTo TestFailed
    reportName = U("6392,6C14")
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set reportWs = fixture.Worksheets(1)
    reportWs.Name = reportName
    BuildMultiVehicleExhaustLayout reportWs, "WT-ISSUE06"
    reportWs.Range("F68").Value2 = U("8D30,8F86")
    FillMultiVehicleExhaustSlot reportWs, 1, DateSerial(2025, 3, 20), _
        DateSerial(2025, 3, 1), MULTI_VEHICLE_VIN_1, 1200
    FillMultiVehicleExhaustSlot reportWs, 2, DateSerial(2025, 3, 21), _
        DateSerial(2025, 3, 2), MULTI_VEHICLE_VIN_2, 1300
    reportWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 11))

    Set recordWs = fixture.Worksheets.Add(After:=reportWs)
    recordWs.Name = U("65B0,8BB0,5F55,5355")
    recordWs.Range("A1").Value2 = reportName & U("8BB0,5F55,5355")
    recordWs.Range("A2:B2").Value = Array("VIN", MULTI_VEHICLE_VIN_1)
    recordWs.Range("A3:C3").Value = Array( _
        U("8BBE,5907,7F16,53F7"), U("8BBE,5907,540D,79F0"), U("6709,6548,671F"))
    recordWs.Range("B4").Value2 = U("5E95,76D8,6D4B,529F,673A")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Columns("C").ColumnWidth = 20

    Set settingsWs = fixture.Worksheets.Add(After:=recordWs)
    settingsWs.Name = SETTINGS_SHEET
    settingsWs.Range("A13").Value2 = reportName
    settingsWs.Range("D13").Value2 = "'" & reportName & "'!B1"
    modQueryAdapter.EnableControlledAdapters

    stepName = "invalid-date-preserves-valid-vehicle-scan"
    reportWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 11)) & U("3001") & _
        "2025" & U("5E74") & "13" & U("6708") & "45" & U("65E5")
    recordWs.Range("A4").Value2 = "DEV-PER-VEHICLE-VALID"
    recordWs.Range("C4").Value = DateSerial(2025, 4, 5)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    AssertMultiVehicleCondition _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("9519,8BEF") And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 4, 5), _
        "An invalid vehicle date must block writeback while valid dates still scan: " & _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") & "; " & _
        CStr(recordWs.Range("C4").Value2) & "; slots=" & CStr(slotRows)
    AssertMultiVehicleCondition _
        CountProofreadingResultsWithFieldText( _
            fixture, "H", PartialReportTestEndCalibrationDetail()) = 1, _
        "An unparseable vehicle date must add one blocking calibration result."

    stepName = "invalid-date-blocks-valid-device"
    recordWs.Range("C4").Value = DateSerial(2025, 12, 31)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    AssertMultiVehicleCondition _
        CountProofreadingResultsWithFieldText( _
            fixture, "H", PartialReportTestEndCalibrationDetail()) = 1 And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 12, 31), _
        "A device valid on the readable dates must still be blocked by the unparseable date."
    AssertMultiVehicleCondition _
        Not TryGetReportTestEndForCalibration(reportWs, reportName, calibrationTestEnd), _
        "An unparseable vehicle date must not yield a calibration reference date."
    reportWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 11))
    AssertMultiVehicleCondition _
        TryGetReportTestEndForCalibration(reportWs, reportName, calibrationTestEnd) And _
        DateDiff("d", calibrationTestEnd, DateSerial(2025, 4, 11)) = 0, _
        "Readable vehicle dates must yield the latest one as the calibration reference date."

    stepName = "second-vehicle-expired"
    recordWs.Range("A4").Value2 = "DEV-NOT-FOUND"
    recordWs.Range("C4").Value = DateSerial(2025, 4, 5)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("9519,8BEF") And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 4, 5), _
        "The second vehicle must block when its test end exceeds device expiry."

    stepName = "calibration-after-first-vehicle"
    recordWs.Range("A4").Value2 = "DEV-PER-VEHICLE-CAL"
    recordWs.Range("C4").Value = DateSerial(2025, 3, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    resultText = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C4")
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("9519,8BEF") And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 3, 1) And _
        InStr(1, resultText, "2025-04-02", vbTextCompare) > 0 And _
        InStr(1, resultText, "2025-04-11", vbTextCompare) > 0 And _
        InStr(1, resultText, U("672A,6EE1,8DB3,7684,6837,8F66,8BD5,9A8C"), vbBinaryCompare) > 0, _
        "A calibration after vehicle 1's test must block the writeback: " & resultText

    stepName = "all-vehicle-dates-valid"
    recordWs.Range("A4").Value2 = "DEV-PER-VEHICLE-VALID"
    recordWs.Range("C4").Value = DateSerial(2025, 3, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    resultText = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C4")
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("901A,8FC7") And _
        CDate(recordWs.Range("C4").Value) = DateAdd("yyyy", 1, Date) And _
        InStr(1, resultText, "2025-04-02", vbTextCompare) > 0 And _
        InStr(1, resultText, "2025-04-11", vbTextCompare) > 0 And _
        CountProofreadingResultsWithFieldText( _
            fixture, "H", PartialReportTestEndCalibrationDetail()) = 0, _
        "A valid writeback must list every vehicle test end: " & resultText

    stepName = "same-report-next-round"
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    AssertMultiVehicleCondition slotRows = 0 And _
        CountProofreadingResultsWithFieldText( _
            fixture, "D", U("8BBE,5907,6709,6548,671F,81EA,52A8,66F4,65B0")) = 0, _
        "An unchanged report must not add another device update record."

    stepName = "shared-test-date"
    reportWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 2))
    recordWs.Range("A4").Value2 = "DEV-PER-VEHICLE-SHARED"
    recordWs.Range("C4").Value = DateSerial(2025, 3, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    resultText = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C4")
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("901A,8FC7") And _
        CDate(recordWs.Range("C4").Value) = DateAdd("yyyy", 1, Date) And _
        InStr(1, resultText, "2025-04-02", vbTextCompare) > 0 And _
        InStr(1, resultText, "2025-04-11", vbTextCompare) = 0, _
        "A shared test date must retain the single-date result: " & resultText

    stepName = "shared-record-across-rounds"
    reportName = U("0057,004C,0054,0043,6CB9,8017")
    reportWs.Name = reportName
    recordWs.Range("A1").Value2 = reportName & U("8BB0,5F55,5355")
    settingsWs.Range("A13").Value2 = reportName
    settingsWs.Range("D13").Value2 = "'" & reportName & "'!B1"
    Set sharedReportWs = fixture.Worksheets.Add(After:=reportWs)
    sharedReportWs.Name = U("004E,0045,0044,0043,6CB9,8017")
    BuildMultiVehicleReferenceSlotLayout sharedReportWs, "WT-ISSUE06-SHARED", reportName
    sharedReportWs.Range("F68").Value2 = U("8D30,8F86")
    sharedReportWs.Range("C108").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 2)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 11))
    settingsWs.Range("A14").Value2 = sharedReportWs.Name
    settingsWs.Range("D14").Value2 = "'" & sharedReportWs.Name & "'!B1"
    reportWs.Range("C116").Value2 = U("68C0,6D4B,4E8E") & _
        SlotTestDateText(DateSerial(2025, 4, 11)) & U("3001") & _
        SlotTestDateText(DateSerial(2025, 4, 12))
    recordWs.Range("A4").Value2 = "DEV-PER-VEHICLE-CAL"
    recordWs.Range("C4").Value = DateSerial(2025, 3, 1)
    slotRows = RunMultiVehicleSlotRound(fixture, reportName)
    AssertMultiVehicleCondition slotRows = 0 And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 12, 31), _
        "The later report must write the calibration interval first."
    slotRows = RunMultiVehicleSlotRound(fixture, sharedReportWs.Name)
    resultText = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C4")
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("9519,8BEF") And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 12, 31) And _
        InStr(1, resultText, "2025-04-02", vbTextCompare) > 0 And _
        InStr(1, resultText, "2025-04-11", vbTextCompare) > 0 And _
        InStr(1, resultText, U("672A,6EE1,8DB3,7684,6837,8F66,8BD5,9A8C"), vbBinaryCompare) > 0, _
        "A shared writeback must be checked against both vehicle dates: " & resultText

    stepName = "reopened-shared-record"
    reopenPath = Environ$("TEMP") & "\issue06_device_expiry_" & _
        Format$(Now, "yyyymmddhhnnss") & ".xlsx"
    fixture.SaveAs Filename:=reopenPath, FileFormat:=xlOpenXMLWorkbook
    fixture.Close SaveChanges:=False
    Set fixture = Application.Workbooks.Open(reopenPath)
    Set recordWs = fixture.Worksheets(U("65B0,8BB0,5F55,5355"))
    Set sharedReportWs = fixture.Worksheets(U("004E,0045,0044,0043,6CB9,8017"))
    slotRows = RunMultiVehicleSlotRound(fixture, sharedReportWs.Name)
    resultText = ProofreadingResultDetailAtLocation(fixture, recordWs.Name, "C4")
    AssertMultiVehicleCondition slotRows = 0 And _
        ProofreadingResultLevelAtLocation(fixture, recordWs.Name, "C4") = _
            U("9519,8BEF") And _
        CDate(recordWs.Range("C4").Value) = DateSerial(2025, 12, 31) And _
        InStr(1, resultText, "2025-04-02", vbTextCompare) > 0 And _
        InStr(1, resultText, "2025-04-11", vbTextCompare) > 0, _
        "Reopening must retain the per-vehicle ledger verdict: " & resultText

    fixture.Close SaveChanges:=False
    If Len(Dir$(reopenPath)) > 0 Then Kill reopenPath
    modQueryAdapter.EnableRealAdapters
    RunMultiVehicleDeviceExpirySelfTests = "PASS"
    Exit Function

TestFailed:
    resultText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    If Len(reopenPath) > 0 Then
        If Len(Dir$(reopenPath)) > 0 Then Kill reopenPath
    End If
    modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunMultiVehicleDeviceExpirySelfTests = "FAIL: " & resultText & " @" & stepName
End Function

Private Sub AssertMultiVehicleCondition( _
    ByVal condition As Boolean, _
    ByVal messageText As String)

    If Not condition Then
        Err.Raise vbObjectError + 1744, "RunMultiVehicleReportSelfTests", messageText
    End If
End Sub

Private Function RunMultiVehicleSlotRound( _
    ByVal fixture As Workbook, _
    ByVal anyReportSheetName As String, _
    Optional ByVal wholeWorkbook As Boolean = False) As Long

    Dim issueLog As String
    Dim issueCount As Long

    MarkReportContentChanged fixture, fixture.Worksheets(anyReportSheetName)
    modQueryAdapter.BeginControlledWritebackFixture
    If wholeWorkbook Then
        RunReportProofreadingIfRequired fixture, issueLog, issueCount
    Else
        RunReportProofreadingIfRequired fixture, issueLog, issueCount, _
            anyReportSheetName
    End If
    RunMultiVehicleSlotRound = CountProofreadingResultsWithFieldText( _
        fixture, "D", MultiVehicleSlotCheckType())
End Function

Private Function ProofreadingResultFieldForCheckType( _
    ByVal wb As Workbook, _
    ByVal checkType As String, _
    ByVal columnLetter As String) As String

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, "D").Value2)), _
            checkType, vbTextCompare) = 0 Then

            ProofreadingResultFieldForCheckType = _
                Trim$(CStr(ws.Cells(rowIndex, columnLetter).Value2))
            Exit Function
        End If
    Next rowIndex
End Function

' 诊断用：转储指定检查类型结果行的「报告项目|报告编号|位置」。
Private Function DumpProofreadingRowsForCheckType( _
    ByVal wb As Workbook, _
    ByVal checkType As String) As String

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim dumpText As String

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, "D").Value2)), _
            checkType, vbTextCompare) = 0 Then

            dumpText = dumpText & "[" & _
                CStr(ws.Cells(rowIndex, "B").Value2) & "|" & _
                CStr(ws.Cells(rowIndex, "C").Value2) & "|" & _
                CStr(ws.Cells(rowIndex, "E").Value2) & "]"
        End If
    Next rowIndex

    DumpProofreadingRowsForCheckType = dumpText
End Function

Private Function MultiVehicleExhaustSlotAddresses( _
    ByVal slotNumber As Long) As Variant

    MultiVehicleExhaustSlotAddresses = Array( _
        "S" & CStr(64 + slotNumber), _
        "S" & CStr(67 + slotNumber), _
        "H" & CStr(119 + slotNumber), _
        "T" & CStr(119 + slotNumber))
End Function

Private Function SlotTestDateText( _
    ByVal dateValue As Date, _
    Optional ByVal omitYear As Boolean = False) As String

    If Not omitYear Then
        SlotTestDateText = Format$(dateValue, "yyyy") & U("5E74")
    End If
    SlotTestDateText = SlotTestDateText & Format$(dateValue, "mm") & U("6708") & _
        Format$(dateValue, "dd") & U("65E5")
End Function

Private Sub ClearMultiVehicleCell(ByVal targetCell As Range)

    If targetCell Is Nothing Then Exit Sub

    If targetCell.MergeCells Then
        targetCell.MergeArea.ClearContents
    Else
        targetCell.ClearContents
    End If
End Sub

Private Sub ClearMultiVehicleExhaustSlots(ByVal ws As Worksheet)

    Dim slotNumber As Long
    Dim addresses As Variant
    Dim addressItem As Variant

    For slotNumber = 1 To SLOT_MAX_NUMBER
        addresses = MultiVehicleExhaustSlotAddresses(slotNumber)
        For Each addressItem In addresses
            ClearMultiVehicleCell ws.Range(CStr(addressItem))
        Next addressItem
    Next slotNumber
End Sub

Private Sub FillMultiVehicleExhaustSlot( _
    ByVal ws As Worksheet, _
    ByVal slotNumber As Long, _
    ByVal sendDate As Date, _
    ByVal productionDate As Date, _
    ByVal vinText As String, _
    ByVal mileage As Double)

    Dim addresses As Variant

    addresses = MultiVehicleExhaustSlotAddresses(slotNumber)
    ws.Range(CStr(addresses(0))).NumberFormat = "yyyy-mm-dd"
    ws.Range(CStr(addresses(0))).Value = sendDate
    ws.Range(CStr(addresses(1))).NumberFormat = "yyyy-mm-dd"
    ws.Range(CStr(addresses(1))).Value = productionDate
    ws.Range(CStr(addresses(2))).Value2 = vinText
    ws.Range(CStr(addresses(3))).Value = mileage
End Sub

Private Sub BuildMultiVehicleExhaustLayout( _
    ByVal ws As Worksheet, _
    ByVal reportNumber As String)

    Dim slotNumber As Long
    Dim slotLabel As String

    ws.Range("B1").Value2 = reportNumber
    ws.Range("A2:B2").Value = Array("VIN", MULTI_VEHICLE_VIN_1)

    ws.Range("N65").Value2 = U("9001,6837,65E5,671F")
    ws.Range("N65:Q67").Merge
    ws.Range("N68").Value2 = U("751F,4EA7,65E5,671F")
    ws.Range("N68:Q70").Merge
    ws.Range("B120").Value2 = "VIN"
    ws.Range("B120:F122").Merge
    ws.Range("N120").Value2 = U("91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029")
    ws.Range("N120:R122").Merge

    For slotNumber = 1 To SLOT_MAX_NUMBER
        slotLabel = CStr(slotNumber) & "#"

        ws.Range("R" & CStr(64 + slotNumber)).Value2 = slotLabel
        ws.Range("S" & CStr(64 + slotNumber) & ":Y" & CStr(64 + slotNumber)).Merge
        ws.Range("R" & CStr(67 + slotNumber)).Value2 = slotLabel
        ws.Range("S" & CStr(67 + slotNumber) & ":Y" & CStr(67 + slotNumber)).Merge
        ws.Range("G" & CStr(119 + slotNumber)).Value2 = slotLabel
        ws.Range("H" & CStr(119 + slotNumber) & ":M" & CStr(119 + slotNumber)).Merge
        ws.Range("S" & CStr(119 + slotNumber)).Value2 = slotLabel
        ws.Range("T" & CStr(119 + slotNumber) & ":Y" & CStr(119 + slotNumber)).Merge

        ws.Range("H" & CStr(110 + slotNumber)).Value2 = slotLabel
        ws.Range("S" & CStr(134 + slotNumber)).Value2 = slotLabel
        ws.Range("T" & CStr(134 + slotNumber) & ":Y" & CStr(134 + slotNumber)).Merge
    Next slotNumber

    ws.Range("E111:G113").Merge
    ws.Range("K96").Value2 = U("68C0,6D4B,7ED3,679C,FF08,006D,0067,002F,006B,006D,FF09")
    ws.Range("K96:V96").Merge
    ws.Range("K97:M97").Merge
    ws.Range("N97:P97").Merge
    ws.Range("Q97:S97").Merge
    ws.Range("K97").Value2 = "1#"
    ws.Range("N97").Value2 = "2#"
    ws.Range("Q97").Value2 = "3#"
    ws.Range("T97").Value2 = U("5E73,5747,503C")
    ws.Range("T97:V97").Merge
    ws.Range("N135:R137").Merge
    ws.Range("H110").Value2 = U("6837,8F66,7F16,53F7")

    ws.Range("B68").Value2 = U("6837,54C1,6570,91CF")
    ws.Range("B68:E68").Merge
    ws.Range("F68").Value2 = U("58F9,8F86")
    ws.Range("C116").Value2 = U("68C0,6D4B,4E8E,0032,0030,0032,0035,5E74,0030,0034,6708,0030") & _
        U("0031,65E5,81F3,0032,0030,0032,0035,5E74,0030,0034,6708,0030,0032,65E5,002C,5728") & _
        U("8944,9633,8FBE,5B89,6C7D,8F66,68C0,6D4B,4E2D,5FC3,6709,9650,516C,53F8,8282,80FD") & _
        U("6392,653E,5BA4,8FDB,884C,3002")
End Sub

Private Sub BuildMultiVehicleReferenceSlotLayout( _
    ByVal ws As Worksheet, _
    ByVal reportNumber As String, _
    ByVal sourceSheetName As String)

    Dim slotNumber As Long
    Dim slotLabel As String
    Dim sourceReference As String

    sourceReference = "'" & sourceSheetName & "'!"
    ws.Range("B1").Value2 = reportNumber

    ws.Range("N65").Value2 = U("9001,6837,65E5,671F")
    ws.Range("N65:Q67").Merge
    ws.Range("N68").Value2 = U("751F,4EA7,65E5,671F")
    ws.Range("N68:Q70").Merge
    ws.Range("B112").Value2 = "VIN"
    ws.Range("B112:F114").Merge
    ws.Range("N112").Value2 = U("91CC,7A0B,8868,8BFB,6570,0028,006B,006D,0029")
    ws.Range("N112:R114").Merge

    For slotNumber = 1 To SLOT_MAX_NUMBER
        slotLabel = CStr(slotNumber) & "#"

        ws.Range("R" & CStr(64 + slotNumber)).Value2 = slotLabel
        ws.Range("S" & CStr(64 + slotNumber) & ":Y" & CStr(64 + slotNumber)).Merge
        ws.Range("S" & CStr(64 + slotNumber)).Formula = _
            "=" & sourceReference & "S" & CStr(64 + slotNumber)

        ws.Range("R" & CStr(67 + slotNumber)).Value2 = slotLabel
        ws.Range("S" & CStr(67 + slotNumber) & ":Y" & CStr(67 + slotNumber)).Merge
        ws.Range("S" & CStr(67 + slotNumber)).Formula = _
            "=" & sourceReference & "S" & CStr(67 + slotNumber)

        ws.Range("G" & CStr(111 + slotNumber)).Value2 = slotLabel
        ws.Range("H" & CStr(111 + slotNumber) & ":M" & CStr(111 + slotNumber)).Merge
        ws.Range("H" & CStr(111 + slotNumber)).Formula = _
            "=" & sourceReference & "H" & CStr(119 + slotNumber)

        ws.Range("S" & CStr(111 + slotNumber)).Value2 = slotLabel
        ws.Range("T" & CStr(111 + slotNumber) & ":Y" & CStr(111 + slotNumber)).Merge
        ws.Range("T" & CStr(111 + slotNumber)).Formula = _
            "=" & sourceReference & "T" & CStr(119 + slotNumber)
    Next slotNumber

    ws.Range("B68").Value2 = U("6837,54C1,6570,91CF")
    ws.Range("B68:E68").Merge
    ws.Range("F68").Value2 = U("58F9,8F86")
    ws.Range("C108").Value2 = U("68C0,6D4B,4E8E,0032,0030,0032,0035,5E74,0030,0034,6708,0030") & _
        U("0031,65E5,81F3,0032,0030,0032,0035,5E74,0030,0034,6708,0030,0032,65E5,002C,5728") & _
        U("8944,9633,8FBE,5B89,6C7D,8F66,68C0,6D4B,4E2D,5FC3,6709,9650,516C,53F8,8282,80FD") & _
        U("6392,653E,5BA4,8FDB,884C,3002")
End Sub

Private Sub AssertDateExtractionConsumerPaths( _
    ByVal fixture As Workbook, _
    ByVal reportWs As Worksheet)

    Dim chineseDateTimeRange As String
    Dim invalidThenValidYearMonth As String
    Dim parsedDate As Date
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim vehicles As Collection
    Dim slotIssues As Collection
    Dim isSlotLayout As Boolean

    chineseDateTimeRange = _
        "2026" & U("5E74") & "8" & U("6708") & "19" & U("65E5") & "8:00-2026" & _
        U("5E74") & "8" & U("6708") & "19" & U("65E5") & "17:00"

    ' The fixed address passes through IsProofTestAddressValid and the unified
    ' vehicle reader, which preserves the former ReadCrossReportTestPeriod rules.
    reportWs.Range("C113").NumberFormat = "@"
    reportWs.Range("C113").Value2 = chineseDateTimeRange
    AssertProofreadingCacheCondition _
        TryGetReportTestEndForCalibration(reportWs, "RDE", parsedDate) And _
        Format$(parsedDate, "yyyy-mm-dd") = "2026-08-19", _
        U("4E2D,6587,65E5,671F,7D27,8DDF,65F6,523B,8303,56F4,4FDD,7559,65E5,671F,8BED,4E49") & _
        U("FF0C,4E0D,5F97,963B,65AD,6821,51C6,57FA,51C6,65E5,3002")

    ' 正式日期合理性校对使用同一文本时不得产出阻断结果。
    outputRow = 200
    Set vehicles = CollectReportVehicleSet( _
        reportWs, "RDE", "TEST-001", isSlotLayout, slotIssues)
    CheckReportDateReasonableness _
        vehicles, "RDE", "TEST-001", reportWs, outputRow, issueLog, issueCount
    AssertProofreadingCacheCondition _
        issueCount = 0, _
        U("4E2D,6587,65E5,671F,7D27,8DDF,65F6,523B,4E0D,5F97,4EA7,751F,65E5,671F") & _
        U("5408,7406,6027,963B,65AD,7ED3,679C,3002")

    ' 记录单日期读取器同样必须保留日期语义，并继续取文本里的最后一个日期。
    reportWs.Range("A20").NumberFormat = "@"
    reportWs.Range("A20").Value2 = chineseDateTimeRange
    AssertProofreadingCacheCondition _
        TryGetRecordDateFromCell(reportWs.Range("A20"), parsedDate) And _
        Format$(parsedDate, "yyyy-mm-dd") = "2026-08-19", _
        U("8BB0,5F55,5355,65E5,671F,8BFB,53D6,94FE,8DEF,5FC5,987B,4FDD,7559") & _
        U("4E2D,6587,65E5,671F,7D27,8DDF,65F6,523B,7684,65E5,671F,8BED,4E49,3002")

    ' 固定地址无效时，FindProofTestDateAddress 必须能从打印范围发现同一写法。
    reportWs.Range("C113").Value2 = "not-a-date"
    reportWs.Range("A20").Value2 = U("68C0,6D4B,4E8E") & chineseDateTimeRange
    AssertProofreadingCacheCondition _
        TryGetReportTestEndForCalibration(reportWs, "RDE", parsedDate) And _
        Format$(parsedDate, "yyyy-mm-dd") = "2026-08-19", _
        U("672A,80FD,4ECE,6253,5370,8303,56F4,53D1,73B0,4E2D,6587,65E5,671F,65F6,95F4,3002")

    ' 继续扫描非法月份只属于有效期链路，报告日期链路仍在首个非法词元处失败。
    reportWs.Range("A20").ClearContents
    invalidThenValidYearMonth = _
        "2026" & U("5E74") & "13" & U("6708") & " 2027" & U("5E74") & "5" & U("6708")
    reportWs.Range("C113").Value2 = invalidThenValidYearMonth
    AssertProofreadingCacheCondition _
        Not TryGetReportTestEndForCalibration(reportWs, "RDE", parsedDate), _
        U("62A5,544A,65E5,671F,94FE,8DEF,4E0D,5F97,8DF3,8FC7,975E,6CD5,5E74,6708") & _
        U("5E76,63A5,53D7,540E,7EED,5408,6CD5,5E74,6708,FF0C,4E0D,5F97,653E,5BBD") & _
        U("6821,51C6,57FA,51C6,65E5,7684,6B63,5F0F,8F93,5165,96C6,5408,3002")
End Sub

' 表内凭据不得随产物外发：验证副本清理、产物检查与"只有保存成功才清密码"三条规则。
' 只在临时工作簿里跑，不碰本工作簿的配置，也不写任何文件。
Public Function RunQueryCredentialSecuritySelfTests() As String

    Dim fixture As Workbook
    Dim ws As Worksheet
    Dim raisedNumber As Long
    Dim capturedValues As Variant
    Dim failureText As String
    Dim wasSaved As Boolean
    Dim cleanupChanges As Boolean

    On Error GoTo TestFailed

    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set ws = fixture.Worksheets(1)
    ws.Name = SETTINGS_SHEET
    EnsureQueryCredentialUi ws

    ' ---- 0. 第 9 行只留业务（用户）账号，第 10 行整行是状态行 ----
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_STATUS_RANGE).MergeCells, _
        "第 10 行必须是 B10:G10 合并的状态行"
    AssertQueryCredentialSecurity ws.Range("C10").Value2 = vbNullString, _
        "第 10 行不得再有接入账号的密码标签"

    ws.Range(QUERY_CRED_USER_CELL).Value2 = "selftest-business"
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "SelfTe01"
    ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "selftest-status"

    ' ---- 1. 副本清理必须清掉两个输入格与状态行 ----
    ScrubQueryCredentialCells fixture
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = vbNullString, _
        "副本清理后业务账号格必须为空"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = vbNullString, _
        "副本清理后业务密码格必须为空"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_STATUS_CELL).Value2 = vbNullString, _
        "副本清理后状态行必须为空"

    ' ---- 2. 清干净的副本通过检查 ----
    VerifyNoQueryCredentialCells fixture

    ' ---- 3. 漏掉任何一格都必须显式失败，不能静默发出去 ----
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "SelfTe01"
    raisedNumber = 0
    On Error Resume Next
    VerifyNoQueryCredentialCells fixture
    raisedNumber = Err.Number
    Err.Clear
    On Error GoTo TestFailed
    AssertQueryCredentialSecurity raisedNumber <> 0, _
        "残留业务密码时产物检查必须报错"
    ws.Range(QUERY_CRED_PASSWORD_CELL).ClearContents

    ' ---- 4. 取消或写入失败不清密码格：表里可能是唯一有效来源 ----
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "SelfTe03"
    ClearSheetPasswordAfterSave ws, False
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "SelfTe03", _
        "保存未成功时必须保留表内密码"

    ' ---- 5. 保存未成功不得改账号格：新账号配上表里的旧密码就是一组无效凭据 ----
    ws.Range(QUERY_CRED_USER_CELL).Value2 = "selftest-old-business"
    WriteSheetUserNameAfterSave ws, False, "selftest-new-business"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_USER_CELL).Value2 = "selftest-old-business", _
        "保存未成功时必须保留表内账号"

    ' ---- 6. 写入凭据管理器成功才清掉密码格 ----
    ClearSheetPasswordAfterSave ws, True
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = vbNullString, _
        "保存成功后必须清空表内密码"

    ' ---- 7. 写入成功才把新账号写回账号格 ----
    WriteSheetUserNameAfterSave ws, True, "selftest-new-business"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_USER_CELL).Value2 = "selftest-new-business", _
        "保存成功后必须写回新账号"

    ' ---- 8. 取出、清理、写回的往返：临时工作副本靠这一对保证不带凭据 ----
    ws.Range(QUERY_CRED_USER_CELL).Value2 = "roundtrip-business"
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "RoundTr1"
    ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "roundtrip-status"

    fixture.Saved = True
    wasSaved = fixture.Saved
    capturedValues = CaptureQueryCredentialCells(fixture)
    cleanupChanges = QueryCredentialCleanupChangesWorkbook(fixture, capturedValues)
    ScrubQueryCredentialCells fixture
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = vbNullString, _
        "复制之前必须先清掉密码格"

    RestoreQueryCredentialCellsAndSavedState fixture, capturedValues, _
        wasSaved, cleanupChanges
    AssertQueryCredentialSecurity fixture.Saved, _
        "无格式变化时清理与写回应保留原工作簿的已保存状态"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = "roundtrip-business", _
        "写回后业务账号必须还原"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "RoundTr1", _
        "写回后业务密码必须还原"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "roundtrip-status", _
        "写回后状态行必须还原"

    ' ---- 8b. 粘贴覆盖格式后，文本写回不能被 Excel 重新解析 ----
    ws.Range(QUERY_CRED_USER_CELL).Value2 = "00123456"
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "=abc"
    ws.Range(QueryCredentialInputCellsAddress()).NumberFormat = "General"
    fixture.Saved = True
    wasSaved = fixture.Saved
    capturedValues = CaptureQueryCredentialCells(fixture)
    cleanupChanges = QueryCredentialCleanupChangesWorkbook(fixture, capturedValues)
    AssertQueryCredentialSecurity cleanupChanges, _
        "常规格式的凭据需要在写回时修正格式"
    ScrubQueryCredentialCells fixture
    RestoreQueryCredentialCellsAndSavedState fixture, capturedValues, _
        wasSaved, cleanupChanges
    AssertQueryCredentialSecurity Not fixture.Saved, _
        "修正被覆盖的文本格式后应提示保存工作簿"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = "00123456", _
        "常规格式下写回业务账号必须保留前导零"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "=abc", _
        "常规格式下写回业务密码不得变成公式"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).NumberFormat = "@", _
        "写回后的密码格必须恢复文本格式"

    ' ---- 9. 没取到过就不写回：出错路径会在没有备份时也调一次 ----
    RestoreQueryCredentialCells fixture, Empty
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = "00123456", _
        "没有备份时写回不得改动单元格"

    ' ---- 10. 上一版布局：第 10 行是接入账号输入区，状态行挤在 E10:G10 ----
    ' 按上一版在表里填过接入账号的工作簿就是这个状态：更新模块后直接跑出具宏，
    ' 残留的接入密码必须被清掉并被产物检查拦住，不能随工作版和归档版发出去。
    ws.Range(QUERY_CRED_STATUS_RANGE).UnMerge
    ws.Range(QUERY_CRED_STATUS_RANGE).ClearContents
    ws.Range("E10:G10").Merge
    ws.Range(QUERY_CRED_USER_CELL).Value2 = "legacy-business"
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "Legacy01"
    ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "legacy-boot"
    ws.Range(QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL).Value2 = "LegacyB2"
    ws.Range(QUERY_CRED_LEGACY_STATUS_CELL).Value2 = "legacy-status"

    raisedNumber = 0
    On Error Resume Next
    VerifyNoQueryCredentialCells fixture
    raisedNumber = Err.Number
    Err.Clear
    On Error GoTo TestFailed
    AssertQueryCredentialSecurity raisedNumber <> 0, _
        "上一版第 10 行残留的接入账号密码必须被产物检查拦下"

    ' 上一版的残留只清不写回，等于改了工作簿内容：必须按"已修改"处理，
    ' 否则关闭时不提示保存，清掉的明文下次打开又回来了
    fixture.Saved = True
    wasSaved = fixture.Saved
    capturedValues = CaptureQueryCredentialCells(fixture)
    cleanupChanges = QueryCredentialCleanupChangesWorkbook(fixture, capturedValues)
    AssertQueryCredentialSecurity cleanupChanges, _
        "上一版第 10 行有残留时必须按内容已改动处理"

    ScrubQueryCredentialCells fixture
    VerifyNoQueryCredentialCells fixture
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL).Value2 = vbNullString, _
        "副本清理必须清掉上一版第 10 行的接入密码"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_LEGACY_STATUS_CELL).Value2 = vbNullString, _
        "副本清理必须清掉上一版 E10 的状态文本"

    RestoreQueryCredentialCellsAndSavedState fixture, capturedValues, _
        wasSaved, cleanupChanges
    AssertQueryCredentialSecurity Not fixture.Saved, _
        "清掉上一版残留后不得恢复已保存状态"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = "legacy-business", _
        "上一版布局下业务账号仍必须写回"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "Legacy01", _
        "上一版布局下业务密码仍必须写回"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_STATUS_CELL).Value2 = vbNullString, _
        "上一版第 10 行的接入账号不得被写回"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL).Value2 = vbNullString, _
        "上一版第 10 行的接入密码不得被写回"

    ' ---- 10b. 打开设置界面即完成迁移：明文清掉、整行改回状态行、状态文本不丢 ----
    ws.Range(QUERY_CRED_USER_CELL).Value2 = "legacy-business"
    ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "Legacy01"
    ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "legacy-boot"
    ws.Range(QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL).Value2 = "LegacyB2"
    ws.Range(QUERY_CRED_LEGACY_STATUS_CELL).Value2 = "legacy-status"

    EnsureQueryCredentialUi ws
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_STATUS_RANGE).MergeCells, _
        "迁移后第 10 行必须是 B10:G10 合并的状态行"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "legacy-status", _
        "迁移必须保留上一版 E10 里的状态文本"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL).Value2 = vbNullString, _
        "迁移必须清掉上一版第 10 行的接入密码"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = "legacy-business", _
        "迁移不得动第 9 行已配好的业务账号"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "Legacy01", _
        "迁移不得动第 9 行已配好的业务密码"

    ' ---- 11. 合并状态行下的取出、清理、写回 ----
    ' 合并区不能局部操作，取出、清理、写回任何一步按单格来都会报 1004，
    ' 整轮出具就地中止。
    WriteQueryCredentialStatus ws, "merged-refreshed"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "merged-refreshed", _
        "合并状态行刷新必须写入合并区左上角"
    ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "merged-status"

    fixture.Saved = True
    wasSaved = fixture.Saved
    capturedValues = CaptureQueryCredentialCells(fixture)
    cleanupChanges = QueryCredentialCleanupChangesWorkbook(fixture, capturedValues)
    ScrubQueryCredentialCells fixture
    VerifyNoQueryCredentialCells fixture
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_STATUS_CELL).Value2 = vbNullString, _
        "副本清理必须整块清掉第 10 行合并区"

    RestoreQueryCredentialCellsAndSavedState fixture, capturedValues, _
        wasSaved, cleanupChanges
    AssertQueryCredentialSecurity fixture.Saved, _
        "合并状态行下清理与写回应保留原工作簿的已保存状态"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_USER_CELL).Value2 = "legacy-business", _
        "合并状态行下写回后业务账号必须还原"
    AssertQueryCredentialSecurity ws.Range(QUERY_CRED_PASSWORD_CELL).Value2 = "Legacy01", _
        "合并状态行下写回后业务密码必须还原"
    AssertQueryCredentialSecurity _
        ws.Range(QUERY_CRED_STATUS_CELL).Value2 = "merged-status", _
        "合并状态行下写回后第 10 行合并区必须还原"

    fixture.Close SaveChanges:=False
    Set fixture = Nothing

    RunQueryCredentialSecuritySelfTests = "PASS"
    Exit Function

TestFailed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunQueryCredentialSecuritySelfTests = "FAIL: " & failureText
End Function

Private Sub AssertQueryCredentialSecurity( _
    ByVal condition As Boolean, _
    ByVal messageText As String)

    If Not condition Then
        Err.Raise vbObjectError + 1742, "RunQueryCredentialSecuritySelfTests", messageText
    End If
End Sub

Private Sub AssertProofreadingCacheCondition( _
    ByVal condition As Boolean, _
    ByVal messageText As String)

    If Not condition Then
        Err.Raise vbObjectError + 1740, "RunReportProofreadingCacheSelfTests", _
            messageText
    End If
End Sub

Private Function CountStoredProofreadingIssues(ByVal wb As Workbook) As Long

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim levelText As String

    If Not WorksheetExists(wb, PROOF_SHEET) Then Exit Function

    Set ws = wb.Worksheets(PROOF_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, "G").End(xlUp).Row

    For rowIndex = 5 To lastRow
        levelText = Trim$(CStr(ws.Cells(rowIndex, "G").Value2))
        If StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 Or _
           StrComp(levelText, U("8B66,544A"), vbTextCompare) = 0 Then

            CountStoredProofreadingIssues = _
                CountStoredProofreadingIssues + 1
        End If
    Next rowIndex
End Function

' 工作簿级校对入口：与手动校对、正式出具共用规则，结果写入报告校对表。
' 调用者负责重算与界面状态；本入口不弹消息框，也不保存工作簿。
' outputValidationRows：手动校对预先收集的出具前检查结果（CollectOutputValidationRows），
' 省略时不登记这一类结果。
Private Sub RunReportProofreading( _
    ByVal wb As Workbook, _
    ByRef issueLog As String, _
    ByRef issueCount As Long, _
    Optional ByVal selectedReportSheetName As String = vbNullString, _
    Optional ByVal outputValidationRows As Collection = Nothing)

    Dim wsResult As Worksheet
    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim configRow As Long
    Dim outputRow As Long
    Dim activeReportCount As Long
    Dim configuredReportName As String
    Dim reportSheetName As String
    Dim reportReference As String
    Dim reportNumber As String
    Dim rawReportNumber As String
    Dim countBefore As Long
    Dim excludedReportCount As Long
    Dim crossRecords As Collection
    Dim seenSheets As Object
    Dim recordWs As Worksheet
    Dim recordTitleCells As Collection
    Dim usedRecordTitleCells As Object
    Dim sharedRecordTitles As Object
    Dim checkedRecordSections As Object
    Dim recordReportIssues As Collection
    Dim structuredIssue As Variant
    Dim vehicles As Collection
    Dim slotIssues As Collection
    Dim slotIssue As Variant
    Dim isSlotLayout As Boolean
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo ProofreadingFailed
    mWritingProofreadingResults = True

    issueLog = vbNullString
    issueCount = 0

    Set wsResult = PrepareProofreadingSheet(wb)
    ' 每轮只初始化一次，全部报告区段共享去重缓存和查询预算。
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set crossRecords = New Collection
    Set seenSheets = CreateObject("Scripting.Dictionary")
    seenSheets.CompareMode = vbTextCompare
    Set usedRecordTitleCells = CreateObject("Scripting.Dictionary")
    usedRecordTitleCells.CompareMode = vbTextCompare
    Set sharedRecordTitles = CreateObject("Scripting.Dictionary")
    sharedRecordTitles.CompareMode = vbTextCompare
    Set checkedRecordSections = CreateObject("Scripting.Dictionary")
    checkedRecordSections.CompareMode = vbTextCompare
    Set recordWs = FindRecordFormWorksheet(wb)
    If Not recordWs Is Nothing Then
        Set recordTitleCells = CollectRecordFormTitleCells(recordWs)
    End If
    outputRow = 5

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then
        AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
            U("8BBE,7F6E,68C0,67E5"), SETTINGS_SHEET, vbNullString, 2, _
            U("672A,627E,5230,81EA,52A8,5316,8BBE,7F6E,5DE5,4F5C,8868,FF0C,65E0,6CD5,786E,5B9A,9700,8981,6821,5BF9,7684,62A5,544A,3002"), issueLog, issueCount
        FormatProofreadingSheet wsResult, outputRow - 1, issueCount, 0
        GoTo CleanExit
    End If

    EnsureE7ReportConfiguration wb
    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For configRow = FIRST_CONFIG_ROW To lastRow
        configuredReportName = Trim$(CStr(settingsWs.Cells(configRow, "A").Value))
        reportReference = Trim$(CStr(settingsWs.Cells(configRow, "D").Value))

        If configuredReportName <> vbNullString Then
            reportSheetName = ResolveConfiguredReportSheetName( _
                wb, configuredReportName, reportReference)

            If selectedReportSheetName <> vbNullString Then
                If StrComp(reportSheetName, selectedReportSheetName, _
                    vbTextCompare) <> 0 Then GoTo NextConfigRow
            End If

            If reportSheetName = vbNullString Then
                ' WLTC/NEDC are logical project rows in some compact templates.
                ' When no uniquely matching physical report sheet exists, skip them
                ' instead of indexing wb.Worksheets(logicalName) and raising error 9.
                If Not IsOptionalLogicalEnergyReportName(configuredReportName) Then
                    AddProofResult wsResult, outputRow, configuredReportName, vbNullString, _
                        U("8BBE,7F6E,68C0,67E5"), configuredReportName, reportReference, 2, _
                        U("672A,627E,5230,5DF2,914D,7F6E,7684,62A5,544A,5DE5,4F5C,8868,3002"), issueLog, issueCount
                End If

            ElseIf Not IsExcludedProofreadingSheet(reportSheetName) Then
                If wb.Worksheets(reportSheetName).Visible = xlSheetVisible Then
                    If Not seenSheets.Exists(reportSheetName) Then
                        seenSheets.Add reportSheetName, True

                        reportNumber = ResolveReportNumber( _
                            wb, reportSheetName, reportReference, rawReportNumber)

                        If reportNumber <> vbNullString Then
                            activeReportCount = activeReportCount + 1
                            countBefore = issueCount

                            Set vehicles = CollectReportVehicleSet( _
                                wb.Worksheets(reportSheetName), reportSheetName, _
                                reportNumber, isSlotLayout, slotIssues)
                            For Each slotIssue In slotIssues
                                AddProofResult wsResult, outputRow, reportSheetName, _
                                    reportNumber, MultiVehicleSlotCheckType(), _
                                    CStr(slotIssue("Location")), _
                                    CStr(slotIssue("Actual")), _
                                    CLng(slotIssue("Severity")), _
                                    CStr(slotIssue("Summary")), _
                                    issueLog, issueCount
                            Next slotIssue

                            CheckReportDateReasonableness vehicles, reportSheetName, _
                                reportNumber, wsResult, outputRow, issueLog, issueCount
                            CheckReportMileageReasonableness vehicles, reportSheetName, _
                                reportNumber, wsResult, outputRow, issueLog, issueCount
                            CheckReportVisualObstruction wb, reportSheetName, reportNumber, _
                                wsResult, outputRow, issueLog, issueCount
                            CollectCrossReportProofRecord vehicles, reportSheetName, _
                                reportNumber, crossRecords, wsResult, outputRow, _
                                issueLog, issueCount
                            CheckRecordCalibrationValidityForReport wb, recordWs, _
                                recordTitleCells, usedRecordTitleCells, _
                                sharedRecordTitles, checkedRecordSections, _
                                configuredReportName, reportSheetName, reportNumber, _
                                vehicles, wsResult, outputRow, issueLog, issueCount

                            If isSlotLayout Then
                                ' Issue 05: the record form of a multi-vehicle report
                                ' is maintained by hand, so no slot VIN is compared
                                ' with it (CONTEXT.md「记录单与报告一致性校对」).
                                ' Skipping must stay visible: exactly one non-blocking
                                ' notice per multi-vehicle report, never silence.
                                AddProofResult wsResult, outputRow, reportSheetName, _
                                    reportNumber, RecordVinManualCheckType(), _
                                    reportSheetName, RecordVinManualNoticeField(), 1, _
                                    RecordVinManualNoticeText(), issueLog, issueCount
                            Else
                                Set recordReportIssues = _
                                    modReportValidation.ValidateRecordReportConsistency( _
                                        wb, reportSheetName, reportNumber, recordWs, _
                                        configuredReportName)
                                For Each structuredIssue In recordReportIssues
                                    AddProofResult wsResult, outputRow, reportSheetName, _
                                        reportNumber, CStr(structuredIssue("Code")), _
                                        CStr(structuredIssue("Location")), _
                                        CStr(structuredIssue("Actual")), _
                                        CLng(structuredIssue("Severity")), _
                                        CStr(structuredIssue("Summary")), _
                                        issueLog, issueCount
                                Next structuredIssue
                            End If

                            If issueCount = countBefore Then
                                AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
                                    U("7EFC,5408,6821,5BF9"), reportSheetName, U("65E5,671F,3001,91CC,7A0B,3001,7248,5F0F"), 0, _
                                    U("672A,53D1,73B0,9700,8981,786E,8BA4,7684,95EE,9898,3002"), issueLog, issueCount
                            End If
                        ElseIf IsReportNumberExcludedFromGeneration(rawReportNumber) Then
                            excludedReportCount = excludedReportCount + 1
                        Else
                            AddProofResult wsResult, outputRow, reportSheetName, vbNullString, _
                                U("62A5,544A,7F16,53F7"), reportSheetName, reportReference, 2, _
                                U("5DF2,914D,7F6E,4E14,53EF,89C1,7684,62A5,544A,5DE5,4F5C,8868,672A,586B,5199,62A5,544A,7F16,53F7,3002"), _
                                issueLog, issueCount
                        End If
                    End If
                End If
            End If
        End If
NextConfigRow:
    Next configRow

    If activeReportCount > 0 Then
        CheckCrossReportVinDateMileageReasonableness crossRecords, wsResult, _
            outputRow, issueLog, issueCount
    End If

    If activeReportCount = 0 And excludedReportCount = 0 Then
        AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
            U("62A5,544A,7F16,53F7"), U("62A5,544A,5DE5,4F5C,8868,002F,53C2,6570,5DE5,4F5C,8868"), vbNullString, 1, _
            U("672A,53D1,73B0,6709,6548,62A5,544A,7F16,53F7,FF0C,672C,6B21,6CA1,6709,9700,8981,6821,5BF9,7684,62A5,544A,9879,76EE,3002"), issueLog, issueCount
    End If

    If Not outputValidationRows Is Nothing Then
        AddOutputValidationToProofreading wb, wsResult, outputRow, _
            outputValidationRows, issueLog, issueCount
    End If

    FormatProofreadingSheet wsResult, outputRow - 1, issueCount, activeReportCount
 
CleanExit:
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.ClearCredentialCache
    mWritingProofreadingResults = False
    Exit Sub

ProofreadingFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    modQueryAdapter.EndControlledWritebackFixture
    modQueryAdapter.ClearCredentialCache
    mWritingProofreadingResults = False
    Err.Raise failureNumber, "RunReportProofreading", failureDescription
End Sub

' 手动校对的出具前检查：与正式出具同一套检查（旧链接残留、道路阻力填充、必填参数、
' 公式错误），逐条整理成待登记的校对结果。须在自动计算模式下调用。
' 元素为 Array(检查类型, 位置, 当前内容, 校对结果, 去重表名, 去重地址)；
' 去重地址为空的结果不参与去重。
Private Function CollectOutputValidationRows(ByVal wb As Workbook) As Collection

    Dim validationRows As Collection
    Dim validationLog As String
    Dim linkResidualLog As String
    Dim formulaErrors As Collection
    Dim formulaError As Variant
    Dim validationLine As Variant
    Dim lineText As String

    Set validationRows = New Collection
    Set formulaErrors = New Collection

    If WorksheetExists(wb, LinkMapSheetName()) Then
        If Not ValidateNoResidualReplacedLinks(wb, linkResidualLog) Then
            AppendLog validationLog, linkResidualLog
        End If
    End If
    RunPreExportValidation wb, validationLog, formulaErrors

    For Each validationLine In Split(validationLog, vbCrLf)
        lineText = Trim$(CStr(validationLine))
        If lineText <> vbNullString Then
            validationRows.Add Array(U("51FA,5177,524D,68C0,67E5"), vbNullString, _
                vbNullString, lineText, vbNullString, vbNullString)
        End If
    Next validationLine

    ' 位置取显示区域（合并单元格为整块区域），与报告显示检查登记的位置同一口径
    For Each formulaError In formulaErrors
        validationRows.Add Array(U("516C,5F0F,9519,8BEF"), _
            CStr(formulaError(0)) & "!" & CStr(formulaError(2)), CStr(formulaError(3)), _
            FormulaErrorLogText(CStr(formulaError(0)), CStr(formulaError(1)), _
                CStr(formulaError(3))), _
            CStr(formulaError(0)), CStr(formulaError(2)))
    Next formulaError

    Set CollectOutputValidationRows = validationRows
End Function

' 登记出具前检查结果（均为阻断）。报告显示检查已按同一位置登记过“错误”的公式错误
' 不再重复登记，保证同一单元格只有一行结果。
Private Sub AddOutputValidationToProofreading( _
    ByVal wb As Workbook, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByVal validationRows As Collection, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim errorLocations As Collection
    Dim validationRow As Variant
    Dim errorLocation As Variant
    Dim isDuplicate As Boolean

    ' 先取已有的错误行位置，再登记本批结果
    Set errorLocations = ProofreadingErrorLocations(wb)

    For Each validationRow In validationRows
        isDuplicate = False
        If CStr(validationRow(5)) <> vbNullString Then
            For Each errorLocation In errorLocations
                If ProofreadingLocationCoversCell(CStr(errorLocation), _
                    CStr(validationRow(4)), CStr(validationRow(5))) Then

                    isDuplicate = True
                    Exit For
                End If
            Next errorLocation
        End If

        If Not isDuplicate Then
            AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                CStr(validationRow(0)), CStr(validationRow(1)), CStr(validationRow(2)), _
                2, CStr(validationRow(3)), issueLog, issueCount
        End If
    Next validationRow
End Sub

' 结果表中级别为“错误”的各结果行的「位置」列文本。E:G 一次读入数组，不逐格读取。
Private Function ProofreadingErrorLocations(ByVal wb As Workbook) As Collection

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim resultValues As Variant
    Dim i As Long

    Set ProofreadingErrorLocations = New Collection
    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function
    If lastRow < 5 Then Exit Function

    ' E = 位置，G = 级别；F 列可能存着错误值，不做文本转换
    resultValues = ws.Range(ws.Cells(5, "E"), ws.Cells(lastRow, "G")).Value2
    For i = 1 To UBound(resultValues, 1)
        If Not IsError(resultValues(i, 3)) Then
            If Trim$(CStr(resultValues(i, 3))) = U("9519,8BEF") And _
               Not IsError(resultValues(i, 1)) Then

                ProofreadingErrorLocations.Add Trim$(CStr(resultValues(i, 1)))
            End If
        End If
    Next i
End Function

Public Function RunOutputFormulaValidationSelfTests() As String

    Dim fixture As Workbook
    Dim parameterWs As Worksheet
    Dim resultWs As Worksheet
    Dim validationLog As String
    Dim proofLog As String
    Dim formulaErrors As Collection
    Dim formulaIssueCount As Long
    Dim issueCount As Long
    Dim outputRow As Long
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo TestFailed

    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set parameterWs = fixture.Worksheets(1)
    parameterWs.Name = U("53C2,6570")
    parameterWs.Range("H125:AB125").Merge
    parameterWs.Range("H125").Formula = "=1/0"

    formulaIssueCount = CheckFormulaErrors(fixture, validationLog)
    If formulaIssueCount <> 1 Or _
       InStr(1, validationLog, "H125", vbBinaryCompare) = 0 Or _
       InStr(1, validationLog, "I125", vbBinaryCompare) > 0 Then

        Err.Raise vbObjectError + 1861, , _
            "A merged formula error must be reported once at its anchor."
    End If

    ' 逐条收集时不写日志，位置给出整块合并区域
    Set formulaErrors = New Collection
    validationLog = vbNullString
    formulaIssueCount = CheckFormulaErrors(fixture, validationLog, formulaErrors)
    If formulaIssueCount <> 1 Or formulaErrors.Count <> 1 Or _
       validationLog <> vbNullString Then

        Err.Raise vbObjectError + 1864, , _
            "Collected formula errors must bypass the log: " & validationLog
    End If
    If CStr(formulaErrors(1)(1)) <> "H125" Or _
       CStr(formulaErrors(1)(2)) <> "H125:AB125" Then

        Err.Raise vbObjectError + 1865, , _
            "A collected formula error must carry its anchor and merged area."
    End If

    Set resultWs = fixture.Worksheets.Add(After:=parameterWs)
    resultWs.Name = PROOF_SHEET
    outputRow = 5
    AddOutputValidationToProofreading fixture, resultWs, outputRow, _
        CollectOutputValidationRows(fixture), proofLog, issueCount
    If ProofreadingResultLevelAtLocation( _
        fixture, parameterWs.Name, "H125:AB125") <> U("9519,8BEF") Then

        Err.Raise vbObjectError + 1862, , _
            "Manual proofreading must show the blocking formula error."
    End If

    ' 结果表已有同一合并区域的错误行（与报告显示检查登记的位置同形）：不得重复登记
    AddOutputValidationToProofreading fixture, resultWs, outputRow, _
        CollectOutputValidationRows(fixture), proofLog, issueCount
    If CountProofreadingResultsWithFieldText( _
        fixture, "D", U("516C,5F0F,9519,8BEF")) <> 1 Then

        Err.Raise vbObjectError + 1866, , _
            "A merged formula error already listed must not be registered twice."
    End If

    parameterWs.Range("H125").Formula = "=1"
    validationLog = vbNullString
    formulaIssueCount = CheckFormulaErrors(fixture, validationLog)
    If formulaIssueCount <> 0 Or validationLog <> vbNullString Then
        Err.Raise vbObjectError + 1863, , _
            "A corrected formula must clear the output validation error."
    End If

    fixture.Close SaveChanges:=False
    RunOutputFormulaValidationSelfTests = "PASS"
    Exit Function

TestFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunOutputFormulaValidationSelfTests = "FAIL: " & _
        CStr(failureNumber) & " - " & failureText
End Function

' Existing workbooks preserve their automation settings when the workflow opens.
' Add the missing E7 row without rebuilding the settings sheet or replacing
' operator-maintained mappings.
Private Sub EnsureE7ReportConfiguration(ByVal wb As Workbook)

    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim targetRow As Long
    Dim listSeparator As String

    If wb Is Nothing Then Exit Sub
    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Sub
    If Not WorksheetExists(wb, "E7") Then Exit Sub

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row
    If lastRow < FIRST_CONFIG_ROW Then lastRow = FIRST_CONFIG_ROW - 1

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        If StrComp(Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value2)), _
                   "E7", vbTextCompare) = 0 Then Exit Sub
    Next rowIndex

    targetRow = lastRow + 1
    settingsWs.Cells(targetRow, "A").Value2 = "E7"
    settingsWs.Cells(targetRow, "B").Value2 = U("5426")
    settingsWs.Cells(targetRow, "C").Value2 = U("5426")
    settingsWs.Cells(targetRow, "D").Value2 = U("53C2,6570,0021,0056,0031,0032")
    settingsWs.Range("A" & CStr(targetRow) & ":G" & CStr(targetRow)).Borders.LineStyle = xlContinuous
    settingsWs.Range("A" & CStr(targetRow) & ":G" & CStr(targetRow)).VerticalAlignment = xlCenter

    listSeparator = Application.International(xlListSeparator)
    With settingsWs.Range("B" & CStr(targetRow) & ":C" & CStr(targetRow)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:=U("662F") & listSeparator & _
             U("5426") & listSeparator & U("81EA,52A8")
    End With
End Sub

Public Function EnsureE7ReportConfigurationForTest( _
    ByVal wb As Workbook) As Boolean

    Dim configuredReportName As String
    Dim resolvedReportNumber As String

    EnsureE7ReportConfiguration wb
    EnsureE7ReportConfigurationForTest = _
        TryGetConfiguredReportNameForWorksheet( _
            wb, "E7", configuredReportName, resolvedReportNumber)
End Function

' 2026-09-18 第二轮审查修复（P2 序言提取）：结果表扫描序言（WorksheetExists /
' G 列 End(xlUp) / 行 5 起循环）此前在三个函数里各写一份，这里单源化。
' 返回 False 表示结果表不存在；否则 ws/lastRow 供调用方从第 5 行起循环。
Private Function TryGetProofreadingScanBounds( _
    ByVal wb As Workbook, _
    ByRef ws As Worksheet, _
    ByRef lastRow As Long) As Boolean

    If wb Is Nothing Then Exit Function
    If Not WorksheetExists(wb, PROOF_SHEET) Then Exit Function

    Set ws = wb.Worksheets(PROOF_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, "G").End(xlUp).Row
    TryGetProofreadingScanBounds = True
End Function

Private Function CountProofreadingErrors(ByVal wb As Workbook) As Long

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim levelText As String
    Dim checkType As String

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        levelText = Trim$(CStr(ws.Cells(rowIndex, "G").Value2))

        If StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 Then
            checkType = Trim$(CStr(ws.Cells(rowIndex, "D").Value2))

            ' Ordinary mileage findings remain reminders. The date-mileage physical
            ' logic rule is explicitly blocking even though its check name contains
            ' the word mileage. Date conflicts and all other non-mileage errors block too.
            If IsHardMileagePhysicalLogicCheck(checkType) Or _
               InStr(1, checkType, U("91CC,7A0B"), vbTextCompare) = 0 Then

                CountProofreadingErrors = CountProofreadingErrors + 1
            End If
        End If
    Next rowIndex
End Function

' 自测用：返回结果表中「位置」列覆盖指定单元格的结果行在指定列上的文本，
' 没有任何匹配行时返回空串。列口径见表头：G = 级别（通过/警告/错误），
' H = 校对结果与建议（分流文案）。两个读取器此前各写一份同构循环，现只留这一份。
' 「位置」列可能是一串地址（如 "记录单!C5,C8"）：按逗号切分后逐段比对，命中即算
' 该行覆盖此单元格。整段相等而不是子串包含，既避免 "C8" 误命中 "C80"，也避免把
' 逗号列表里的地址漏判成「没有这一行」——本自测曾因此把一条真断言漏成假通过。
Private Function ProofreadingResultFieldAtLocation( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String, _
    ByVal columnLetter As String) As String

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        If ProofreadingLocationCoversCell( _
            Trim$(CStr(ws.Cells(rowIndex, "E").Value2)), sheetName, cellAddress) Then

            ProofreadingResultFieldAtLocation = _
                Trim$(CStr(ws.Cells(rowIndex, columnLetter).Value2))
            Exit Function
        End If
    Next rowIndex
End Function

' 自测用：返回结果表中「位置」列覆盖指定单元格的结果行的级别文本（G 列，
' 取值：通过/警告/错误）。用于断言某条结果到底出了没有、出在哪个级别上。
Private Function ProofreadingResultLevelAtLocation( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As String

    ProofreadingResultLevelAtLocation = _
        ProofreadingResultFieldAtLocation(wb, sheetName, cellAddress, "G")
End Function

' 自测用：结果表中指定列文本等于 expectedText 的结果行数。列口径见表头：
' D = 检查类型（如 CALIBRATION_SCAN_TIMEOUT），F = 当前内容（分流文案）。
' 位置读取器按「位置」列定位单条结果，这一支按类别数行——用于钉住
' 「某一类结果出了几行」，包括必须为 0 的那一类。
Private Function CountProofreadingResultsWithFieldText( _
    ByVal wb As Workbook, _
    ByVal columnLetter As String, _
    ByVal expectedText As String) As Long

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, columnLetter).Value2)), _
            expectedText, vbTextCompare) = 0 Then

            CountProofreadingResultsWithFieldText = _
                CountProofreadingResultsWithFieldText + 1
        End If
    Next rowIndex
End Function

' 「位置」列文本是否覆盖 sheetName!cellAddress。位置列的形状是
' 「表名!地址1,地址2,...」：表名只出现在整串开头，后续地址沿用它。
' 2026-09-19 第四轮审查修复：此前按逗号先切分、再对每段单独找表名，没有表名前缀的
' 后续段一律当作「表名匹配」，于是「其他记录单!C5,C8」会被当成目标表的 C8 命中。
' 现在先整串分离一次表名、校验通过后再切地址，后续地址真正继承首段表名。
' sheetName 传空串，或位置串本身不带表名前缀时，不校验表名。
' 整段相等而不是子串包含：既避免 "C8" 误命中 "C80"，也避免把逗号列表里的地址
' 漏判成「没有这一行」。
Private Function ProofreadingLocationCoversCell( _
    ByVal locationText As String, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As Boolean

    ProofreadingLocationCoversCell = _
        ProofreadingLocationMatchCount(locationText, sheetName, cellAddress) > 0
End Function

' 「位置」列里 cellAddress 出现了几次。用于把「同一格只登记一次」钉死：
' 重叠扫描窗下的重复登记会让同一地址在这一串里出现两次。
Private Function ProofreadingLocationMatchCount( _
    ByVal locationText As String, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As Long

    Dim segments As Variant
    Dim i As Long

    segments = ProofreadingLocationAddresses(locationText, sheetName)
    For i = LBound(segments) To UBound(segments)
        If StrComp(Trim$(CStr(segments(i))), cellAddress, vbTextCompare) = 0 Then
            ProofreadingLocationMatchCount = ProofreadingLocationMatchCount + 1
        End If
    Next i
End Function

' 从「表名!地址1,地址2,...」中分离出地址段数组。先整串取一次表名再切地址，
' 后续地址因此真正继承首段表名；表名与 sheetName 不符时返回空数组。
' 表名里可能含 "!"，地址段不会，因此按最后一个 "!" 分离。
Private Function ProofreadingLocationAddresses( _
    ByVal locationText As String, _
    ByVal sheetName As String) As Variant

    Dim trimmedText As String
    Dim locationSheet As String
    Dim addressList As String
    Dim bangPos As Long

    ProofreadingLocationAddresses = Split(vbNullString, ",")

    trimmedText = Trim$(locationText)
    If trimmedText = vbNullString Then Exit Function

    bangPos = InStrRev(trimmedText, "!")
    If bangPos > 0 Then
        locationSheet = Trim$(Left$(trimmedText, bangPos - 1))
        addressList = Mid$(trimmedText, bangPos + 1)
    Else
        locationSheet = vbNullString
        addressList = trimmedText
    End If

    If sheetName <> vbNullString And locationSheet <> vbNullString Then
        If StrComp(locationSheet, sheetName, vbTextCompare) <> 0 Then Exit Function
    End If

    ProofreadingLocationAddresses = Split(addressList, ",")
End Function

' 自测用：返回结果表中「位置」列覆盖指定单元格的结果行的「校对结果与建议」列文本
' （H 列）。与 ProofreadingResultLevelAtLocation 配套，用于断言提示行的文案内容
' （如「年份超出判定窗」与「无法解析」的分流）。
' 文案在 H 列而不是 F 列：F 列是「当前内容」（本处为 COUNT=n），分流结论写在 H 列。
Private Function ProofreadingResultDetailAtLocation( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As String

    ProofreadingResultDetailAtLocation = _
        ProofreadingResultFieldAtLocation(wb, sheetName, cellAddress, "H")
End Function

Private Function CountMileageProofreadingIssues(ByVal wb As Workbook) As Long
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim levelText As String
    Dim checkType As String

    If Not TryGetProofreadingScanBounds(wb, ws, lastRow) Then Exit Function

    For rowIndex = 5 To lastRow
        levelText = Trim$(CStr(ws.Cells(rowIndex, "G").Value2))
        checkType = Trim$(CStr(ws.Cells(rowIndex, "D").Value2))

        If (StrComp(levelText, U("9519,8BEF"), vbTextCompare) = 0 Or _
            StrComp(levelText, U("8B66,544A"), vbTextCompare) = 0) And _
           InStr(1, checkType, U("91CC,7A0B"), vbTextCompare) > 0 And _
           Not IsHardMileagePhysicalLogicCheck(checkType) Then

            CountMileageProofreadingIssues = CountMileageProofreadingIssues + 1
        End If
    Next rowIndex
End Function

Private Function IsHardMileagePhysicalLogicCheck( _
    ByVal checkType As String) As Boolean

    IsHardMileagePhysicalLogicCheck = _
        (InStr(1, checkType, _
            U("65E5,671F,91CC,7A0B,7269,7406,903B,8F91"), _
            vbTextCompare) > 0)
End Function

Private Function PrepareProofreadingSheet(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet

    If WorksheetExists(wb, PROOF_SHEET) Then
        Set ws = wb.Worksheets(PROOF_SHEET)
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = PROOF_SHEET
    End If

    ws.Visible = xlSheetVisible
    ws.Range("A1:H1").Merge
    ws.Range("A1").Value = U("8F66,8F86,6392,653E,62A5,544A,81EA,52A8,6821,5BF9,7ED3,679C")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").HorizontalAlignment = xlCenter

    ws.Range("A2").Value = U("6821,5BF9,65F6,95F4")
    ws.Range("B2").Value = Now
    ws.Range("B2").NumberFormat = "yyyy-mm-dd hh:mm:ss"

    ws.Range("A4:H4").Value = Array( _
        U("5E8F,53F7"), U("62A5,544A,9879,76EE"), U("62A5,544A,7F16,53F7"), U("68C0,67E5,7C7B,578B"), _
        U("4F4D,7F6E"), U("5F53,524D,5185,5BB9"), U("7EA7,522B"), U("6821,5BF9,7ED3,679C,4E0E,5EFA,8BAE"))

    Set PrepareProofreadingSheet = ws
End Function

Private Sub FormatProofreadingSheet( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long, _
    ByVal issueCount As Long, _
    ByVal activeReportCount As Long)

    Dim rowIndex As Long
    Dim levelText As String

    ws.Range("D2").Value = U("6709,62A5,544A,7F16,53F7,9879,76EE,6570")
    ws.Range("E2").Value = activeReportCount
    ws.Range("F2").Value = U("9700,786E,8BA4,95EE,9898,6570")
    ws.Range("G2").Value = issueCount

    With ws.Range("A4:H4")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With

    If lastRow >= 5 Then
        With ws.Range("A5:H" & lastRow)
            .Borders.LineStyle = xlContinuous
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With

        For rowIndex = 5 To lastRow
            levelText = Trim$(CStr(ws.Cells(rowIndex, "G").Value))

            If levelText = U("9519,8BEF") Then
                ws.Range("A" & rowIndex & ":H" & rowIndex).Interior.Color = RGB(255, 199, 206)
            ElseIf levelText = U("8B66,544A") Then
                ws.Range("A" & rowIndex & ":H" & rowIndex).Interior.Color = RGB(255, 235, 156)
            ElseIf levelText = U("901A,8FC7") Then
                ws.Range("A" & rowIndex & ":H" & rowIndex).Interior.Color = RGB(198, 239, 206)
            End If
        Next rowIndex
    End If

    ws.Columns("A").ColumnWidth = 7
    ws.Columns("B").ColumnWidth = 15
    ws.Columns("C").ColumnWidth = 28
    ws.Columns("D").ColumnWidth = 15
    ws.Columns("E").ColumnWidth = 20
    ws.Columns("F").ColumnWidth = 28
    ws.Columns("G").ColumnWidth = 10
    ws.Columns("H").ColumnWidth = 55
    ws.Rows(1).RowHeight = 26
    ws.Rows(4).RowHeight = 24
    ws.UsedRange.Rows.AutoFit
    ws.Activate
    ActiveWindow.Zoom = 90
    ActiveWindow.FreezePanes = False
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Sub AddProofResult( _
    ByVal ws As Worksheet, _
    ByRef outputRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal checkType As String, _
    ByVal locationText As String, _
    ByVal currentContent As String, _
    ByVal severity As Long, _
    ByVal resultText As String, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim levelText As String
    Dim logText As String

    Select Case severity
        Case 2
            levelText = U("9519,8BEF")
        Case 1
            levelText = U("8B66,544A")
        Case Else
            levelText = U("901A,8FC7")
    End Select

    ' PERF: one array assignment instead of eight separate cell writes.
    ' The written values and their order are unchanged.
    ws.Range(ws.Cells(outputRow, "A"), ws.Cells(outputRow, "H")).Value = _
        Array(outputRow - 4, reportName, reportNumber, checkType, _
              locationText, currentContent, levelText, resultText)
    outputRow = outputRow + 1

    If severity > 0 Then
        issueCount = issueCount + 1
        logText = U("62A5,544A,6821,5BF9") & " " & reportName & " [" & reportNumber & "] - " & _
                  checkType & U("FF1A") & " " & resultText

        If locationText <> vbNullString Then
            logText = logText & " (" & locationText & ")"
        End If

        AppendLog issueLog, logText
    End If
End Sub

Private Sub CheckRecordCalibrationValidityForReport( _
    ByVal wb As Workbook, _
    ByVal recordWs As Worksheet, _
    ByVal titleCells As Collection, _
    ByVal usedTitleCells As Object, _
    ByVal sharedRecordTitles As Object, _
    ByVal checkedSections As Object, _
    ByVal configuredReportName As String, _
    ByVal reportSheetName As String, _
    ByVal reportNumber As String, _
    ByVal vehicles As Collection, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim lookupName As String
    Dim matchedTitle As Range
    Dim testEnd As Date
    Dim testEndDates As Collection
    Dim reportTestEndFound As Boolean
    Dim allTestDatesValid As Boolean
    Dim sectionEndRow As Long
    Dim sectionKey As String
    Dim reportDateKey As String
    Dim category As String
    Dim isSharedRecordForm As Boolean

    If recordWs Is Nothing Then
        AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), U("65B0,8BB0,5F55,5355"), vbNullString, 2, _
            U("672A,627E,5230,201C,65B0,8BB0,5F55,5355,201D,5DE5,4F5C,8868,FF0C,65E0,6CD5,6821,5BF9,672C,6B21,62A5,544A,5BF9,5E94,539F,59CB,8BB0,5F55,4E2D,7684,8BBE,5907,6821,51C6,002F,68C0,5B9A,6709,6548,671F,3002"), _
            issueLog, issueCount
        Exit Sub
    End If

    If titleCells Is Nothing Then
        AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), recordWs.Name, vbNullString, 1, _
            U("672A,627E,5230,53EF,8BC6,522B,7684,8BB0,5F55,5355,6807,9898,FF0C,65E0,6CD5,81EA,52A8,5B9A,4F4D,672C,6B21,62A5,544A,5BF9,5E94,7684,539F,59CB,8BB0,5F55,FF0C,8BF7,4EBA,5DE5,786E,8BA4,8BBE,5907,6709,6548,671F,3002"), _
            issueLog, issueCount
        Exit Sub
    End If

    lookupName = Trim$(configuredReportName)
    If lookupName = vbNullString Then lookupName = reportSheetName

    category = GetRecordFormCategory(lookupName)
    isSharedRecordForm = (category = "EXHAUST" Or category = "ENERGY")

    If isSharedRecordForm Then
        If Not sharedRecordTitles.Exists(category) Then
            Set matchedTitle = TakeNextRecordFormTitleCell( _
                titleCells, usedTitleCells, lookupName)
            If Not matchedTitle Is Nothing Then _
                sharedRecordTitles.Add category, matchedTitle
        Else
            Set matchedTitle = sharedRecordTitles(category)
        End If
    Else
        Set matchedTitle = TakeNextRecordFormTitleCell( _
            titleCells, usedTitleCells, lookupName)
    End If

    If matchedTitle Is Nothing Then
        AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), recordWs.Name, lookupName, 1, _
            U("672A,5B9A,4F4D,5230,672C,6B21,62A5,544A,5BF9,5E94,7684,8BB0,5F55,5355,533A,57DF,FF0C,56E0,6B64,6CA1,6709,81EA,52A8,68C0,67E5,8BBE,5907,6821,51C6,002F,68C0,5B9A,6709,6548,671F,FF1B,8BF7,4EBA,5DE5,786E,8BA4,3002"), _
            issueLog, issueCount
        Exit Sub
    End If

    Set testEndDates = CollectReportTestEndsForCalibration(vehicles, allTestDatesValid)
    reportTestEndFound = (testEndDates.Count > 0)
    If reportTestEndFound Then _
        testEnd = modDeviceExpiryRefresh.LatestTestEndDate(testEndDates)

    sectionEndRow = FindRecordCalibrationSectionEndRow( _
        recordWs, titleCells, matchedTitle.Row)
    If sectionEndRow < matchedTitle.Row Then sectionEndRow = matchedTitle.Row

    If reportTestEndFound Then
        reportDateKey = Format$(testEnd, "yyyymmdd")
    Else
        reportDateKey = "NO_REPORT_TEST_DATE"
    End If

    sectionKey = LCase$(recordWs.Name) & "|" & _
        CStr(matchedTitle.Row) & "|" & LCase$(reportSheetName) & "|" & _
        LCase$(reportNumber) & "|" & reportDateKey
    If checkedSections.Exists(sectionKey) Then Exit Sub
    checkedSections.Add sectionKey, True

    If reportTestEndFound And allTestDatesValid Then
        ' 记录单类别随区段传下去：只有 RDE 区段按出厂编号前缀把车载排放设备归为同一套查询
        RefreshRecordDevicesForProofreading recordWs, matchedTitle.Row, sectionEndRow, _
            reportSheetName, reportNumber, testEnd, wsResult, outputRow, issueLog, issueCount, _
            category, testEndDates
    ElseIf reportTestEndFound Then
        ' 部分样车试验日期不可解析：不自动更新，下面的有效期检查也只覆盖可解析的日期，
        ' 未覆盖的样车无从判定，必须单独阻断，不能因其余日期检查通过而放行
        AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
            reportSheetName, vbNullString, 2, _
            PartialReportTestEndCalibrationDetail(), _
            issueLog, issueCount
    End If

    ' 始终按实际单元格重新检查；缺失试验日期仍由原检查阻断。
    ScanCalibrationValidityInRecordSection recordWs, matchedTitle.Row, _
        sectionEndRow, reportSheetName, reportNumber, reportTestEndFound, testEnd, _
        wsResult, outputRow, issueLog, issueCount
End Sub

' recordFormCategory：该区段对应报告的记录单类别（GetRecordFormCategory 的返回值），
' 缺省为空表示不启用任何类别专属规则；只有 "RDE" 会按出厂编号前缀归组查询。
Public Function RefreshRecordDevicesForProofreading( _
    ByVal recordWs As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportSheetName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEnd As Date, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long, _
    Optional ByVal recordFormCategory As String = vbNullString, _
    Optional ByVal testEndDates As Collection) As Boolean

    Dim refreshIssues As Collection
    Dim refreshIssue As Variant
    Dim failureText As String

    On Error GoTo RefreshFailed
    Set refreshIssues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, sectionStartRow, sectionEndRow, reportSheetName, reportNumber, _
        reportTestEnd, False, recordFormCategory, testEndDates)
    For Each refreshIssue In refreshIssues
        AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
            CStr(refreshIssue("Code")), CStr(refreshIssue("Location")), _
            CStr(refreshIssue("Actual")), CLng(refreshIssue("Severity")), _
            CStr(refreshIssue("Summary")), issueLog, issueCount
        If CLng(refreshIssue("Severity")) = 2 Then
            RefreshRecordDevicesForProofreading = True
        End If
    Next refreshIssue
    Exit Function

RefreshFailed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    RefreshRecordDevicesForProofreading = True
    AddProofResult wsResult, outputRow, reportSheetName, reportNumber, _
        U("8BBE,5907,6709,6548,671F,81EA,52A8,66F4,65B0"), recordWs.Name, _
        vbNullString, 2, failureText, issueLog, issueCount
End Function

Private Function FindRecordCalibrationSectionEndRow( _
    ByVal ws As Worksheet, _
    ByVal titleCells As Collection, _
    ByVal startRow As Long) As Long

    Dim titleCell As Range
    Dim searchRange As Range
    Dim candidateRow As Long
    Dim lastRow As Long

    Set searchRange = GetPrintableSearchRange(ws)
    If Not searchRange Is Nothing Then
        lastRow = searchRange.Row + searchRange.Rows.Count - 1
    Else
        lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    End If

    For Each titleCell In titleCells
        candidateRow = titleCell.Row
        If candidateRow > startRow Then
            If candidateRow - 1 < lastRow Then lastRow = candidateRow - 1
            Exit For
        End If
    Next titleCell

    FindRecordCalibrationSectionEndRow = lastRow
End Function

' Resolves the single record-form section that corresponds to one report.
' The caller receives row bounds so field lookups cannot fall into another
' report's record form on the same worksheet.
Public Function TryGetRecordSectionBoundsForReport( _
    ByVal recordWs As Worksheet, _
    ByVal configuredReportName As String, _
    ByVal reportSheetName As String, _
    ByRef sectionStartRow As Long, _
    ByRef sectionEndRow As Long) As Boolean

    Dim titleCells As Collection
    Dim usedTitleCells As Object
    Dim lookupName As String
    Dim matchedTitle As Range

    sectionStartRow = 0
    sectionEndRow = 0
    If recordWs Is Nothing Then Exit Function

    lookupName = Trim$(configuredReportName)
    If lookupName = vbNullString Then lookupName = Trim$(reportSheetName)
    If lookupName = vbNullString Then Exit Function

    Set titleCells = CollectRecordFormTitleCells(recordWs)
    If titleCells Is Nothing Then Exit Function
    If titleCells.Count = 0 Then Exit Function

    Set usedTitleCells = CreateObject("Scripting.Dictionary")
    usedTitleCells.CompareMode = vbTextCompare
    Set matchedTitle = TakeNextRecordFormTitleCell( _
        titleCells, usedTitleCells, lookupName)
    If matchedTitle Is Nothing Then Exit Function

    sectionStartRow = matchedTitle.Row
    sectionEndRow = FindRecordCalibrationSectionEndRow( _
        recordWs, titleCells, sectionStartRow)
    If sectionEndRow < sectionStartRow Then sectionEndRow = sectionStartRow
    TryGetRecordSectionBoundsForReport = True
End Function

' 有效期校验的区段级入口，与自动更新的 RefreshRecordDevicesForProofreading 成对：
' 两者按 CONTEXT.md L28-36 共用同一套设备表边界，结果都写进报告校对表。
' 本入口只登记结果行，不弹消息框、不改记录单，可单独驱动一个区段。
Public Sub ScanCalibrationValidityInRecordSection( _
    ByVal recordWs As Worksheet, _
    ByVal startRow As Long, _
    ByVal endRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal reportTestEndFound As Boolean, _
    ByVal reportTestEnd As Date, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim printableRange As Range
    Dim sectionRange As Range
    Dim currentCell As Range
    Dim headerCell As Range
    Dim seenHeaders As Object
    Dim seenDateCells As Object
    Dim parsedExpiryCache As Object
    Dim headerKey As String
    Dim headerCount As Long
    Dim dateCount As Long
    Dim expiredCount As Long
    ' 2026-09-18 第二轮审查修复（P0 按拒绝原因分流）：单一登记簿取代原先
    ' suspectedDateCount + suspectedDateLocation 两个透传参数——key 为拒绝原因，
    ' value 为 Dictionary("Count" -> Long, "Locations" -> String)。此后新增拒绝
    ' 原因不再增加参数。
    Dim suspectRegistry As Object
    Dim sectionLastCol As Long
    Dim scanWindowWarningAdded As Boolean
    Dim scanTimedOut As Boolean

    Set printableRange = GetPrintableSearchRange(recordWs)
    If printableRange Is Nothing Then Exit Sub

    On Error Resume Next
    Set sectionRange = Intersect( _
        printableRange, recordWs.Rows(CStr(startRow) & ":" & CStr(endRow)))
    On Error GoTo 0
    If sectionRange Is Nothing Then Exit Sub
    sectionLastCol = sectionRange.Column + sectionRange.Columns.Count - 1

    Set seenHeaders = CreateObject("Scripting.Dictionary")
    seenHeaders.CompareMode = vbTextCompare
    Set seenDateCells = CreateObject("Scripting.Dictionary")
    seenDateCells.CompareMode = vbTextCompare
    Set parsedExpiryCache = CreateObject("Scripting.Dictionary")
    parsedExpiryCache.CompareMode = vbTextCompare
    Set suspectRegistry = CreateObject("Scripting.Dictionary")
    suspectRegistry.CompareMode = vbTextCompare

    ' seenHeaders 已经按合并锚点去重：未合并单元格的 key 与自身地址相同，
    ' 合并区更是收敛到同一个锚点，再按单元格地址去重一次不会改变任何结果。
    For Each currentCell In sectionRange.Cells
        If modDeviceExpiryRefresh.IsCalibrationScanBudgetExpired() Then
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
                If IsCalibrationValidityHeaderCell( _
                    recordWs, headerCell, startRow, endRow) Then

                    headerCount = headerCount + 1
                    ScanCalibrationDatesFromHeader recordWs, headerCell, _
                        startRow, endRow, reportTestEndFound, reportTestEnd, _
                        reportName, reportNumber, seenDateCells, dateCount, expiredCount, _
                        suspectRegistry, parsedExpiryCache, _
                        sectionLastCol, scanWindowWarningAdded, scanTimedOut, _
                        wsResult, outputRow, issueLog, issueCount
                End If
            End If
        End If
    Next currentCell

    If scanTimedOut Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            "CALIBRATION_SCAN_TIMEOUT", recordWs.Name & "!" & _
            CStr(startRow) & ":" & CStr(endRow), _
            "SCAN_BUDGET=" & _
            CStr(modDeviceExpiryRefresh.RECORD_CALIBRATION_SCAN_BUDGET_MS) & "ms", 2, _
            U("8BB0,5F55,5355,6709,6548,671F,626B,63CF,672A,5B8C,6210,FF0C,5DF2,8FBE,5230,672C,8F6E,9884,7B97,4E0A,9650,FF1B,672A,626B,63CF,8303,56F4,4FDD,7559,963B,65AD,3002"), _
            issueLog, issueCount
    End If

    ' 2026-09-21 修复（扫描超时的假阴性）：下面四条结论里，"未识别到字段"
    ' "未识别到日期""均已核查"三条都建立在把整个区段扫完之上——扫描被预算截断时
    ' 一概不成立。截断本身已由上面的 CALIBRATION_SCAN_TIMEOUT 按错误登记并阻断，
    ' 这里再断言"未找到可识别的有效期字段"，就是把超时说成记录单缺字段（记录单里
    ' 明明有那一列）；断言"均已核查"更会把没扫完的区段说成通过。
    ' "关联报告试验结束日期缺失"与扫描完成度无关，超时时同样照原口径登记并阻断。
    If headerCount = 0 And Not scanTimedOut Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
            recordWs.Name & "!" & CStr(startRow) & ":" & CStr(endRow), _
            U("672A,8BC6,522B,5230,6821,51C6,002F,68C0,5B9A,6709,6548,671F,5B57,6BB5"), 1, _
            U("672C,6B21,62A5,544A,5BF9,5E94,539F,59CB,8BB0,5F55,4E2D,672A,627E,5230,53EF,8BC6,522B,7684,8BBE,5907,6821,51C6,002F,68C0,5B9A,6709,6548,671F,5B57,6BB5,FF0C,8BF7,4EBA,5DE5,786E,8BA4,3002"), _
            issueLog, issueCount
    ElseIf Not reportTestEndFound Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
            reportName, vbNullString, 2, _
            U("5173,8054,62A5,544A,8F66,8F86,8BD5,9A8C,7ED3,675F,65E5,671F,7F3A,5931,6216,4E0D,53EF,89E3,6790,FF0C,8BBE,5907,6821,51C6,6709,6548,671F,68C0,67E5,5DF2,963B,65AD,6B63,5F0F,51FA,5177,3002"), _
            issueLog, issueCount
    ElseIf dateCount = 0 And Not scanTimedOut Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
            recordWs.Name & "!" & CStr(startRow) & ":" & CStr(endRow), _
            U("5DF2,627E,5230,6709,6548,671F,5B57,6BB5,FF0C,4F46,672A,8BC6,522B,5230,65E5,671F"), 2, _
            U("5DF2,627E,5230,8BBE,5907,6821,51C6,002F,68C0,5B9A,6709,6548,671F,5B57,6BB5,FF0C,4F46,6CA1,6709,8BC6,522B,5230,6709,6548,65E5,671F,FF1B,8BF7,68C0,67E5,539F,59CB,8BB0,5F55,4E2D,7684,6709,6548,671F,586B,5199,6216,516C,5F0F,3002"), _
            issueLog, issueCount
    ElseIf expiredCount = 0 And Not scanTimedOut Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
            recordWs.Name & "!" & CStr(startRow) & ":" & CStr(endRow), _
            U("5DF2,6838,67E5") & CStr(dateCount) & U("4E2A,6709,6548,671F,FF1B,57FA,51C6,65E5,671F,6309,4F18,5148,987A,5E8F,9009,62E9"), 0, _
            U("8BBE,5907,6821,51C6,002F,68C0,5B9A,6709,6548,671F,5747,5DF2,6309,201C,8BBE,5907,5B9E,9645,4F7F,7528,65E5,671F,003E,539F,59CB,8BB0,5F55,68C0,6D4B,7ED3,675F,65E5,671F,003E,62A5,544A,68C0,6D4B,7ED3,675F,65E5,671F,201D,7684,4F18,5148,987A,5E8F,5224,5B9A,3002"), _
            issueLog, issueCount
    End If

    ' 2026-09-18 审查修复（P1 消除静默跳过）：疑似日期未能解析的填写汇总成
    ' 提示级结果（severity 1 = 警告，不计入阻断——CountProofreadingErrors 只统计
    ' 「错误」），把单元格地址交给人工确认。文案口径参照 ValidateSingleDate 的
    ' 年份越界提示。年份越界的值（如 9999-08-19）被年份窗挡下后同样进入提示，
    ' 形成「拦得住，且看得见」的闭环。
    ' 2026-09-18 第二轮审查修复（P0/P1）：按拒绝原因分桶输出——「解析失败」与
    ' 「年份越窗」是两件不同的事（后者解析成功、只是年份超出判定窗），合并成一句
    ' 「无法解析」对后者为假。按固定原因顺序各出至多一条提示行；行内无设备名的
    ' 跳过（ceRejectNoEquipmentName）按 CONTEXT.md L22 本就不参与校准判断，维持静默。
    ' 2026-09-19 第四轮审查修复：解析失败类只剩 ceRejectParseFailed 一个原因——
    ' ceRejectNoDateSemantic 是「压根不是在写日期」（普通文本、纯数字、称重次数），
    ' 按 CONTEXT.md L22 本就不参与校准判断，登记侧不再收它，这里也就不必再合桶。
    ' 文案同步改口径：判别依据已不是「起手是四位年」而是「命中日期形态」；主语用
    ' 「这些填写」而不是「这些设备」——无设备名的行也可能落进本类。
    ReportCalibrationExpirySuspects suspectRegistry, _
        Array(ceRejectParseFailed), _
        U("5904,586B,5199,542B,65E5,671F,5F62,6001,3001,4F46") & _
            U("6574,4F53,65E0,6CD5,89E3,6790,4E3A,65E5,671F,FF1B") & _
            U("8FD9,4E9B,586B,5199,672A,53C2,4E0E,6821,51C6,6709,6548,671F,5224,65AD,FF0C") & _
            U("8BF7,4EBA,5DE5,786E,8BA4,3002"), _
        recordWs, reportName, reportNumber, wsResult, outputRow, issueLog, issueCount
    ReportCalibrationExpirySuspects suspectRegistry, _
        Array(ceRejectYearOutOfWindow), _
        U("5904,586B,5199,7684,5E74,4EFD,8D85,51FA") & _
            CStr(PROOF_MIN_YEAR) & U("2013") & CStr(PROOF_MAX_YEAR) & _
            U("5224,5B9A,7A97,FF1B,8FD9,4E9B,8BBE,5907,672A,53C2,4E0E") & _
            U("6821,51C6,6709,6548,671F,5224,65AD,FF0C,8BF7,4EBA,5DE5,786E,8BA4,3002"), _
        recordWs, reportName, reportNumber, wsResult, outputRow, issueLog, issueCount
End Sub

' 2026-09-18 第二轮审查修复（P0/P1）：把登记簿中一组拒绝原因的计数与地址汇总成
' 至多一条提示级结果（severity 1 = 警告，非阻断）。文案由调用方按原因给出：
' 解析失败类断言「整体无法解析为日期」，年份越窗类断言「年份超出判定窗」——
' 各自必须为真。窗口上下界用常量拼接，不在文案里写字面量。
Private Sub ReportCalibrationExpirySuspects( _
    ByVal suspectRegistry As Object, _
    ByVal rejectReasons As Variant, _
    ByVal detailText As String, _
    ByVal recordWs As Worksheet, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim suspectCount As Long
    Dim locationText As String
    Dim resultText As String

    suspectCount = CollectCalibrationExpirySuspects( _
        suspectRegistry, rejectReasons, locationText)
    If suspectCount <= 0 Then Exit Sub

    resultText = U("6709,6548,671F,5217,6709") & CStr(suspectCount) & detailText

    AddProofResult wsResult, outputRow, reportName, reportNumber, _
        U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
        recordWs.Name & "!" & locationText, _
        "COUNT=" & CStr(suspectCount), 1, _
        resultText, _
        issueLog, issueCount
End Sub

' 汇总一组拒绝原因的计数与待人工确认的地址。入参保留「一组原因」的形状：调用方
' 可以把对操作员是同一件事的几个原因合成一条提示行，避免其中一类被静默丢掉。
' 地址已在 RegisterCalibrationExpiryReject 按单元格去重，这里至多列出
' PROOF_SUSPECTED_DATE_MAX_LOCATIONS 个，超出部分以 "..." 收尾。
Private Function CollectCalibrationExpirySuspects( _
    ByVal suspectRegistry As Object, _
    ByVal rejectReasons As Variant, _
    ByRef locationText As String) As Long

    Dim entry As Object
    Dim addresses As Variant
    Dim i As Long
    Dim j As Long
    Dim listedCount As Long
    Dim total As Long

    locationText = vbNullString
    If suspectRegistry Is Nothing Then Exit Function
    If Not IsArray(rejectReasons) Then Exit Function

    For i = LBound(rejectReasons) To UBound(rejectReasons)
        If suspectRegistry.Exists(CStr(rejectReasons(i))) Then
            Set entry = suspectRegistry(CStr(rejectReasons(i)))
            total = total + CLng(entry("Count"))

            addresses = Split(CStr(entry("Locations")), ",")
            For j = LBound(addresses) To UBound(addresses)
                If listedCount >= PROOF_SUSPECTED_DATE_MAX_LOCATIONS Then Exit For
                If Trim$(CStr(addresses(j))) <> vbNullString Then
                    If locationText = vbNullString Then
                        locationText = CStr(addresses(j))
                    Else
                        locationText = locationText & "," & CStr(addresses(j))
                    End If
                    listedCount = listedCount + 1
                End If
            Next j
        End If
    Next i

    If total > listedCount Then locationText = locationText & ",..."
    CollectCalibrationExpirySuspects = total
End Function

Private Function IsCalibrationValidityHeaderCell( _
    ByVal ws As Worksheet, _
    ByVal headerCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long) As Boolean

    Dim headerText As String
    Dim normalizedText As String

    If IsError(headerCell.Value2) Then Exit Function
    headerText = CStr(headerCell.Value2)
    normalizedText = NormalizeRecordTitleText(headerText)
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
                contextText = NormalizeRecordTitleText( _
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

Public Function RunCalibrationScanBoundarySelfTests() As String
    Dim fixture As Workbook
    Dim recordWs As Worksheet
    Dim failureText As String

    On Error GoTo Failed
    Set fixture = Workbooks.Add(xlWBATWorksheet)
    Set recordWs = fixture.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Range("A4:B4").Value = Array("DEV-BOUNDARY", "电子天平")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2027, 1, 1)
    recordWs.Range("P3").Value2 = "备注"
    recordWs.Range("B80:C80").Value = Array("称重次数", 3)
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 0

    ' 含表头关键词的有效期文本仍是设备数据，自身及后续过期设备都必须阻断。
    ' 留空编号让自动更新保留阻断，避免自测依赖外部查询或改写有效期。
    recordWs.Range("A4").ClearContents
    recordWs.Range("C4").NumberFormat = "@"
    recordWs.Range("C4").Value2 = "有效期至2024-01-01"
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 1
    recordWs.Range("A5:B5").Value = Array(vbNullString, "电子天平")
    recordWs.Range("C5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C5").Value = DateSerial(2024, 6, 1)
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 2
    recordWs.Range("C4").Value2 = "已校准，有效期至2025-06-30"
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 2

    ' 2026-09-22 回归：没有日期语义的附注（“有效期见附页”）同一行左侧没有名称列，
    ' 其下方设备取不到设备名，因此不能当作下一张表的表头把本表提前截断。
    ' 两台过期设备让断言与“未识别到日期”这条兜底阻断（只有一条）区分开。
    recordWs.Range("C4").Value2 = "有效期见附页"
    recordWs.Range("B6").Value2 = "电子天平"
    recordWs.Range("C6").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C6").Value = DateSerial(2024, 6, 1)
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 2

    recordWs.Range("A5:C6").ClearContents
    recordWs.Range("A4").Value2 = "DEV-BOUNDARY"
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2027, 1, 1)

    ' 空白间隔不代表设备表结束，窗口外的真实设备仍须提示。
    recordWs.Range("A50:B50").Value = Array("DEV-OUTSIDE", "电子天平")
    recordWs.Range("C50").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C50").Value = DateSerial(2027, 1, 1)
    AssertCalibrationScanBoundaryCase fixture, recordWs, 1, 0
    recordWs.Range("C50").NumberFormat = "@"
    recordWs.Range("C50").Value2 = "2026-13-45"
    AssertCalibrationScanBoundaryCase fixture, recordWs, 1, 0
    recordWs.Range("C50").Value2 = "9999-08-19"
    AssertCalibrationScanBoundaryCase fixture, recordWs, 1, 0

    ' 无设备名称或已隐藏的填写不属于本轮校对范围。
    recordWs.Range("B50").ClearContents
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 0
    recordWs.Range("B50").Value2 = "电子天平"
    recordWs.Rows(50).Hidden = True
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 0
    recordWs.Rows(50).Hidden = False

    ' 后面的独立设备表由它自己的表头扫描，不算前表遗漏；它自己的过期设备仍须阻断。
    ' 编号留空，避免自动更新为它查询计量系统。
    recordWs.Range("A50").ClearContents
    recordWs.Range("C50").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C50").Value = DateSerial(2024, 6, 1)
    recordWs.Range("A45:C45").Value = recordWs.Range("A3:C3").Value
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 1

    ' 2026-09-22 回归：多行表头把名称列纵向合并（B86:B87“仪器名称”），有效期表头
    ' 落在合并区的下半格。这类真表必须能开新表，否则上一张表的窗口一路延到第 88 行，
    ' 凭空多出一条截断警告，第 88 行的设备也被记到上一张表名下。编号留空不触发查询。
    recordWs.Range("B86:B87").Merge
    recordWs.Range("B86").Value2 = "仪器名称"
    recordWs.Range("C86").Value2 = "校准"
    recordWs.Range("C87").Value2 = "有效期"
    recordWs.Range("B88").Value2 = "电子天平"
    recordWs.Range("C88").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C88").Value = DateSerial(2024, 6, 1)
    AssertCalibrationScanBoundaryCase fixture, recordWs, 0, 2

    fixture.Close SaveChanges:=False
    RunCalibrationScanBoundarySelfTests = "PASS"
    Exit Function
Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunCalibrationScanBoundarySelfTests = "FAIL: " & failureText
End Function

' 两条扫描路径都只看公开行为：自动更新看 ExecuteDeviceExpiryRefresh 返回的问题集合，
' 有效期校验走区段级入口 ScanCalibrationValidityInRecordSection、只看写进报告校对表
' 的结果行，不调私有扫描过程，也不断言它的内部计数（技术设计 §14）。
' 窗口内的设备日期不再单独断言：漏掉窗口内唯一的日期会让校验登记“已找到有效期字段，
' 但未识别到日期”这条阻断结果，漏掉过期设备会让阻断数对不上，两者都会在下面失败。
' 2026-09-22 第五轮审查修复（零阻断用例的假阴性）：仅数警告和阻断还不够——有效期
' 表头被漏识时，校验路径只写一条“未识别到有效期字段”的普通警告，上面的断言仍然
' 全部通过。因此零阻断用例必须额外在结果行里找到“已核查N个有效期”这条通过行：
' 它只在表头被识别、日期确实逐格核查过之后才会写出，漏识表头时必然缺失。
Private Sub AssertCalibrationScanBoundaryCase( _
    ByVal fixture As Workbook, ByVal recordWs As Worksheet, _
    ByVal expectedWarnings As Long, ByVal expectedBlocked As Long)

    Dim issues As Collection, issue As Variant, refreshWarnings As Long
    Dim resultWs As Worksheet, outputRow As Long, issueCount As Long
    Dim validationWarnings As Long, validationTimeouts As Long, r As Long
    Dim issueLog As String, refreshBlocked As Long, validationBlocked As Long
    Dim checkType As String
    Dim checkedPassRows As Long

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, 1, 90, "Report", "TEST-BOUNDARY", DateSerial(2026, 1, 1))
    For Each issue In issues
        If CStr(issue("Code")) = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then
            refreshWarnings = refreshWarnings + 1
        End If
        If CLng(issue("Severity")) = 2 Then refreshBlocked = refreshBlocked + 1
    Next issue
    AssertProofreadingCacheCondition refreshWarnings = expectedWarnings, _
        "自动更新扫描截断警告数错误：" & CStr(refreshWarnings)
    AssertProofreadingCacheCondition refreshBlocked = expectedBlocked, _
        "自动更新阻断数错误：" & CStr(refreshBlocked)

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set resultWs = PrepareProofreadingSheet(fixture)
    outputRow = 5
    ScanCalibrationValidityInRecordSection recordWs, 1, 90, _
        "Report", "TEST-BOUNDARY", True, DateSerial(2026, 1, 1), _
        resultWs, outputRow, issueLog, issueCount
    For r = 5 To outputRow - 1
        checkType = CStr(resultWs.Cells(r, "D").Value2)
        If checkType = "CALIBRATION_SCAN_WINDOW_TRUNCATED" Then
            validationWarnings = validationWarnings + 1
        End If
        If checkType = "CALIBRATION_SCAN_TIMEOUT" Then
            validationTimeouts = validationTimeouts + 1
        End If
        If resultWs.Cells(r, "G").Value2 = "错误" Then
            validationBlocked = validationBlocked + 1
        End If
        If resultWs.Cells(r, "G").Value2 = "通过" And _
           InStr(CStr(resultWs.Cells(r, "F").Value2), _
                 U("5DF2,6838,67E5")) > 0 Then
            checkedPassRows = checkedPassRows + 1
        End If
    Next r
    AssertProofreadingCacheCondition validationTimeouts = 0, _
        "边界夹具不应扫描超时。"
    AssertProofreadingCacheCondition validationWarnings = expectedWarnings, _
        "有效期校验扫描截断警告数错误：" & CStr(validationWarnings)
    AssertProofreadingCacheCondition validationBlocked = expectedBlocked, _
        "有效期校验阻断数错误：" & CStr(validationBlocked)
    If expectedWarnings = 0 And expectedBlocked = 0 Then
        AssertProofreadingCacheCondition checkedPassRows >= 1, _
            "零阻断用例缺少“已核查有效期”通过行：有效期表头可能被漏识，" & _
            "日期未实际参与核查。"
    End If
End Sub

' Issue 02: freeze registered D:H rows at the existing section-level entry points.
' Keep these literal expectations independent of production constants and formatters.
' Parity fixtures use expired dates so every accepted date has an observable location.
' Invalid dates stay in the baseline: refresh emits no per-cell event for rejected dates.
' Divergent header rules are covered by issue 05, not changed here.

Public Function RunCalibrationValidityBaselineSelfTests() As String
    Dim fixture As Workbook
    Dim failureText As String

    On Error GoTo Failed
    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture

    Set fixture = BuildBaselineSingleTableFixture()
    AssertBaselineSingleTableRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineSideBySideFixture()
    AssertBaselineSideBySideRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineAnnotationFixture()
    AssertBaselineAnnotationRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineMergedHeaderFixture()
    AssertBaselineMergedHeaderRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineHiddenRowFixture()
    AssertBaselineHiddenRowRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineSuspectDateFixture()
    AssertBaselineSuspectDateRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineNoNameFixture()
    AssertBaselineNoNameRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineWindowTruncationFixture()
    AssertBaselineWindowTruncationRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineBudgetExhaustedFixture()
    AssertBaselineBudgetExhaustedRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineSingleTableFixture()
    AssertBaselineMissingTestDateRows fixture
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineNoHeaderFixture()
    AssertBaselineNoHeaderRows fixture
    CloseBaselineFixture fixture

    Set fixture = Nothing
    RunCalibrationValidityBaselineSelfTests = "PASS"
    Exit Function

Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    On Error GoTo 0
    RunCalibrationValidityBaselineSelfTests = "FAIL: " & failureText
End Function

Public Function RunCalibrationValidityParitySelfTests() As String
    Dim fixture As Workbook
    Dim failureText As String
    Dim wasControlled As Boolean

    On Error GoTo Failed
    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture
    wasControlled = modQueryAdapter.IsControlledModeEnabled()
    modQueryAdapter.EnableControlledAdapters

    Set fixture = BuildBaselineSingleTableFixture()
    fixture.Worksheets(1).Range("A5").Value2 = "DEV-SAME-EXPIRED-2"
    fixture.Worksheets(1).Range("C5").Value = DateSerial(2020, 1, 1)
    AssertParityCellsAgree "single table", fixture, "C4,C5"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineSideBySideFixture()
    AssertParityCellsAgree "side-by-side tables", fixture, "C4,G5"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineAnnotationFixture()
    AssertParityCellsAgree "annotation", fixture, "C6"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineMergedHeaderFixture()
    AssertParityCellsAgree "merged headers", fixture, "C6,C9"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineHiddenRowFixture()
    fixture.Worksheets(1).Range("A4").Value2 = "DEV-SAME-EXPIRED-1"
    fixture.Worksheets(1).Range("C4").Value = DateSerial(2020, 1, 1)
    AssertParityCellsAgree "hidden row", fixture, "C4"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineNoNameFixture()
    AssertParityCellsAgree "missing name", fixture, "(empty)"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineWindowTruncationFixture()
    AssertParityCellsAgree "window truncation", fixture, "C4"
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineBudgetExhaustedFixture()
    AssertParityCellsAgree "exhausted budget", fixture, "(empty)", True
    CloseBaselineFixture fixture

    Set fixture = BuildBaselineNoHeaderFixture()
    AssertParityCellsAgree "missing header", fixture, "(empty)"
    CloseBaselineFixture fixture

    Set fixture = Nothing
    If Not wasControlled Then modQueryAdapter.EnableRealAdapters
    RunCalibrationValidityParitySelfTests = "PASS"
    Exit Function

Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture
    If Not fixture Is Nothing Then fixture.Close SaveChanges:=False
    If Not wasControlled Then modQueryAdapter.EnableRealAdapters
    On Error GoTo 0
    RunCalibrationValidityParitySelfTests = "FAIL: " & failureText
End Function

Private Function BuildBaselineFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = Workbooks.Add(xlWBATWorksheet)
    wb.Date1904 = False
    Set recordWs = wb.Worksheets(1)
    recordWs.Name = "记录单"
    recordWs.PageSetup.PrintArea = "$A$1:$P$90"
    Set BuildBaselineFixture = wb
End Function

Private Function BuildBaselineSingleTableFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("A4:B4").Value = Array("DEV-SAME-EXPIRED-1", "电子天平")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)
    recordWs.Range("A5:B5").Value = Array("DEV-VALID-1", "排放分析仪")
    recordWs.Range("C5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C5").Value = DateSerial(2027, 6, 1)
    Set BuildBaselineSingleTableFixture = wb
End Function

Private Function BuildBaselineSideBySideFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Range("E3:G3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Columns("G").ColumnWidth = 14
    recordWs.Range("A4:B4").Value = Array("DEV-SAME-EXPIRED-1", "电子天平")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)
    recordWs.Range("E5:F5").Value = Array("DEV-SAME-EXPIRED-2", "排放分析仪")
    recordWs.Range("G5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("G5").Value = DateSerial(2020, 1, 1)
    Set BuildBaselineSideBySideFixture = wb
End Function

Private Function BuildBaselineAnnotationFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("C4").Value2 = "有效期见附页"
    recordWs.Range("A6:B6").Value = Array("DEV-SAME-EXPIRED-1", "电子天平")
    recordWs.Range("C6").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C6").Value = DateSerial(2020, 1, 1)
    Set BuildBaselineAnnotationFixture = wb
End Function

Private Function BuildBaselineMergedHeaderFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Columns("D").ColumnWidth = 14
    recordWs.Range("B4:B5").Merge
    recordWs.Range("B4").Value2 = "仪器名称"
    recordWs.Range("C4").Value2 = "校准"
    recordWs.Range("C5").Value2 = "有效期"
    recordWs.Range("A5").Value2 = "设备编号"
    recordWs.Range("A6:B6").Value = Array("DEV-SAME-EXPIRED-1", "电子天平")
    recordWs.Range("C6").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C6").Value = DateSerial(2020, 1, 1)
    recordWs.Range("A8:B8").Value = Array("设备编号", "设备名称")
    recordWs.Range("C8:D8").Merge
    recordWs.Range("C8").Value2 = "有效期"
    recordWs.Range("A9:B9").Value = Array("DEV-SAME-EXPIRED-2", "排放分析仪")
    recordWs.Range("C9").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C9").Value = DateSerial(2020, 1, 1)
    Set BuildBaselineMergedHeaderFixture = wb
End Function

Private Function BuildBaselineHiddenRowFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("A4:B4").Value = Array("DEV-VALID-1", "电子天平")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2027, 6, 1)
    recordWs.Range("A5:B5").Value = Array("DEV-SAME-EXPIRED-1", "排放分析仪")
    recordWs.Range("C5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C5").Value = DateSerial(2020, 1, 1)
    recordWs.Rows(5).Hidden = True
    Set BuildBaselineHiddenRowFixture = wb
End Function

Private Function BuildBaselineSuspectDateFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("B4").Value2 = "电子天平"
    recordWs.Range("C4").NumberFormat = "@"
    recordWs.Range("C4").Value2 = "2026-13-45"
    recordWs.Range("B5").Value2 = "排放分析仪"
    recordWs.Range("C5").NumberFormat = "@"
    recordWs.Range("C5").Value2 = "9999-08-19"
    Set BuildBaselineSuspectDateFixture = wb
End Function

Private Function BuildBaselineNoNameFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("A4").Value2 = "DEV-NO-NAME-1"
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)
    recordWs.Range("C5").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C5").Value = DateSerial(2020, 1, 1)
    Set BuildBaselineNoNameFixture = wb
End Function

Private Function BuildBaselineWindowTruncationFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet
    Dim farRow As Long

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("A4:B4").Value = Array("DEV-SAME-EXPIRED-1", "电子天平")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)
    farRow = 50
    recordWs.Range("A" & CStr(farRow) & ":B" & CStr(farRow)).Value = _
        Array("DEV-SAME-EXPIRED-2", "排放分析仪")
    recordWs.Range("C" & CStr(farRow)).NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C" & CStr(farRow)).Value = DateSerial(2020, 1, 1)
    Set BuildBaselineWindowTruncationFixture = wb
End Function

Private Function BuildBaselineBudgetExhaustedFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:C3").Value = Array("设备编号", "设备名称", "有效期")
    recordWs.Columns("C").ColumnWidth = 14
    recordWs.Range("A4:B4").Value = Array("DEV-SAME-EXPIRED-1", "电子天平")
    recordWs.Range("C4").NumberFormat = "yyyy-mm-dd"
    recordWs.Range("C4").Value = DateSerial(2020, 1, 1)
    Set BuildBaselineBudgetExhaustedFixture = wb
End Function

Private Function BuildBaselineNoHeaderFixture() As Workbook
    Dim wb As Workbook
    Dim recordWs As Worksheet

    Set wb = BuildBaselineFixture()
    Set recordWs = wb.Worksheets(1)
    recordWs.Range("A3:B3").Value = Array("项目", "数值")
    recordWs.Range("A4:B4").Value = Array("称重次数", 3)
    Set BuildBaselineNoHeaderFixture = wb
End Function

Private Sub RunBaselineValidityCheck( _
    ByVal fixture As Workbook, _
    ByVal reportTestEndFound As Boolean, _
    ByVal reportTestEnd As Date, _
    ByRef resultWs As Worksheet, _
    ByRef lastOutputRow As Long)

    Dim recordWs As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set recordWs = fixture.Worksheets(1)
    Set resultWs = PrepareProofreadingSheet(fixture)
    outputRow = 5
    ScanCalibrationValidityInRecordSection recordWs, _
        BASELINE_SECTION_START_ROW, BASELINE_SECTION_END_ROW, _
        BASELINE_REPORT_NAME, BASELINE_REPORT_NUMBER, _
        reportTestEndFound, reportTestEnd, resultWs, outputRow, issueLog, issueCount
    lastOutputRow = outputRow - 1
End Sub

Private Function BaselineCellLocation( _
    ByVal fixture As Workbook, ByVal cellAddress As String) As String

    BaselineCellLocation = fixture.Worksheets(1).Name & "!" & cellAddress
End Function

Private Function BaselineSectionLocation(ByVal fixture As Workbook) As String
    BaselineSectionLocation = fixture.Worksheets(1).Name & "!" & _
        CStr(BASELINE_SECTION_START_ROW) & ":" & CStr(BASELINE_SECTION_END_ROW)
End Function

Private Function BaselineExpiredResultText(ByVal expiryDateText As String) As String
    BaselineExpiredResultText = _
        "设备校准/检定有效期已早于车辆试验结束日期。判定基准日期：2026-01-01" & _
        "（来源：" & BASELINE_REPORT_NAME & "）；有效期至：" & expiryDateText & _
        "。请更换为试验时处于有效期内的设备记录，或核对原始记录。"
End Function

Private Function BaselineRow( _
    ByVal checkType As String, _
    ByVal locationText As String, _
    ByVal currentContent As String, _
    ByVal levelText As String, _
    ByVal resultText As String) As Variant

    BaselineRow = Array(checkType, locationText, currentContent, levelText, resultText)
End Function

Private Sub AssertBaselineRows( _
    ByVal caseName As String, _
    ByVal resultWs As Worksheet, _
    ByVal lastOutputRow As Long, _
    ByVal expectedRows As Variant)

    Dim registeredCount As Long
    Dim expectedCount As Long
    Dim rowIndex As Long
    Dim fieldIndex As Long
    Dim actualText As String
    Dim expectedText As String
    Dim columnName As Variant

    columnName = Array("D", "E", "F", "G", "H")
    registeredCount = lastOutputRow - 4
    expectedCount = UBound(expectedRows) - LBound(expectedRows) + 1
    AssertProofreadingCacheCondition registeredCount = expectedCount, _
        caseName & ": row count; expected " & CStr(expectedCount) & _
        "; actual " & CStr(registeredCount) & " rows."
    If registeredCount <> expectedCount Then Exit Sub

    For rowIndex = 0 To expectedCount - 1
        For fieldIndex = 0 To 4
            actualText = CStr(resultWs.Cells(5 + rowIndex, _
                columnName(fieldIndex)).Value2)
            expectedText = CStr(expectedRows(rowIndex)(fieldIndex))
            AssertProofreadingCacheCondition _
                StrComp(actualText, expectedText, vbBinaryCompare) = 0, _
                caseName & ": row " & CStr(rowIndex + 1) & " column " & _
                CStr(columnName(fieldIndex)) & " differs." & vbCrLf & _
                "  expected: " & expectedText & vbCrLf & "  actual: " & actualText
        Next fieldIndex
    Next rowIndex
End Sub

Private Sub CloseBaselineFixture(ByRef fixture As Workbook)
    If fixture Is Nothing Then Exit Sub
    fixture.Close SaveChanges:=False
    Set fixture = Nothing
End Sub

Private Sub AssertBaselineSingleTableRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 1: single table", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C4"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")))
End Sub

Private Sub AssertBaselineSideBySideRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 2: side-by-side tables", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C4"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")), _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "G5"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")))
End Sub

Private Sub AssertBaselineAnnotationRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 3: annotation", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C6"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")))
End Sub

Private Sub AssertBaselineMergedHeaderRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 4: merged headers", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C6"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")), _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C9"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")))
End Sub

Private Sub AssertBaselineHiddenRowRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 5: hidden row", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineSectionLocation(fixture), _
            "已核查1个有效期；基准日期按优先顺序选择", "通过", _
            "设备校准/检定有效期均已按“设备实际使用日期>原始记录检测结束日期" & _
            ">报告检测结束日期”的优先顺序判定。"))
End Sub

Private Sub AssertBaselineSuspectDateRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 6: rejected dates", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineSectionLocation(fixture), _
            "已找到有效期字段，但未识别到日期", "错误", _
            "已找到设备校准/检定有效期字段，但没有识别到有效日期；" & _
            "请检查原始记录中的有效期填写或公式。"), _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C4"), _
            "COUNT=1", "警告", _
            "有效期列有1处填写含日期形态、但整体无法解析为日期；" & _
            "这些填写未参与校准有效期判断，请人工确认。"), _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C5"), _
            "COUNT=1", "警告", _
            "有效期列有1处填写的年份超出" & "2000" & _
            ChrW$(&H2013) & "2099" & _
            "判定窗；这些设备未参与校准有效期判断，请人工确认。"))
End Sub

Private Sub AssertBaselineNoNameRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 7: missing name", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineSectionLocation(fixture), _
            "已找到有效期字段，但未识别到日期", "错误", _
            "已找到设备校准/检定有效期字段，但没有识别到有效日期；" & _
            "请检查原始记录中的有效期填写或公式。"))
End Sub

Private Sub AssertBaselineWindowTruncationRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 8: window truncation", resultWs, lastOutputRow, Array( _
        BaselineRow("CALIBRATION_SCAN_WINDOW_TRUNCATED", _
            BaselineCellLocation(fixture, "C3"), _
            "DOWN_ROWS=40; SCAN_LAST_ROW=43", "警告", _
            "有效期扫描窗口已到达上限；超出范围的设备不会被自动更新，请人工确认。"), _
        BaselineRow("原始记录设备有效期", BaselineCellLocation(fixture, "C4"), _
            "43831", "错误", BaselineExpiredResultText("2020-01-01")))
End Sub

Private Sub AssertBaselineBudgetExhaustedRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    modDeviceExpiryRefresh.BeginForcedScanBudgetExpiredFixture
    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture
    AssertBaselineRows "case 9: exhausted budget", resultWs, lastOutputRow, Array( _
        BaselineRow("CALIBRATION_SCAN_TIMEOUT", BaselineSectionLocation(fixture), _
            "SCAN_BUDGET=30000ms", _
            "错误", _
            "记录单有效期扫描未完成，已达到本轮预算上限；未扫描范围保留阻断。"))
End Sub

Private Sub AssertBaselineMissingTestDateRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, False, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 10: missing test date", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BASELINE_REPORT_NAME, vbNullString, _
            "错误", _
            "关联报告车辆试验结束日期缺失或不可解析，设备校准有效期检查已阻断正式出具。"))
End Sub

Private Sub AssertBaselineNoHeaderRows(ByVal fixture As Workbook)
    Dim resultWs As Worksheet
    Dim lastOutputRow As Long

    RunBaselineValidityCheck fixture, True, DateSerial(2026, 1, 1), _
        resultWs, lastOutputRow
    AssertBaselineRows "case 11: missing header", resultWs, lastOutputRow, Array( _
        BaselineRow("原始记录设备有效期", BaselineSectionLocation(fixture), _
            "未识别到校准/检定有效期字段", "警告", _
            "本次报告对应原始记录中未找到可识别的设备校准/检定有效期字段，请人工确认。"))
End Sub

Private Sub AssertParityCellsAgree( _
    ByVal caseName As String, _
    ByVal fixture As Workbook, _
    ByVal expectedAddresses As String, _
    Optional ByVal forceBudgetExhausted As Boolean = False)

    Dim recordWs As Worksheet
    Dim issues As Collection
    Dim issue As Variant
    Dim updateCells As Object
    Dim validationCells As Object
    Dim updateTruncated As Long
    Dim updateTimeout As Long
    Dim checkTruncated As Long
    Dim checkTimeout As Long
    Dim resultWs As Worksheet
    Dim outputRow As Long
    Dim issueLog As String
    Dim issueCount As Long
    Dim r As Long

    Set updateCells = CreateObject("Scripting.Dictionary")
    Set validationCells = CreateObject("Scripting.Dictionary")
    Set recordWs = fixture.Worksheets(1)

    If forceBudgetExhausted Then _
        modDeviceExpiryRefresh.BeginForcedScanBudgetExpiredFixture

    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set issues = modDeviceExpiryRefresh.ExecuteDeviceExpiryRefresh( _
        recordWs, BASELINE_SECTION_START_ROW, BASELINE_SECTION_END_ROW, _
        BASELINE_REPORT_NAME, BASELINE_REPORT_NUMBER, DateSerial(2026, 1, 1))
    For Each issue In issues
        Select Case CStr(issue("Code"))
            Case "设备有效期自动更新"
                updateCells(Split(CStr(issue("Location")), "!")(1)) = True
            Case "CALIBRATION_SCAN_WINDOW_TRUNCATED"
                updateTruncated = updateTruncated + 1
            Case "CALIBRATION_SCAN_TIMEOUT"
                updateTimeout = updateTimeout + 1
        End Select
    Next issue
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    Set resultWs = PrepareProofreadingSheet(fixture)
    outputRow = 5
    ScanCalibrationValidityInRecordSection recordWs, _
        BASELINE_SECTION_START_ROW, BASELINE_SECTION_END_ROW, _
        BASELINE_REPORT_NAME, BASELINE_REPORT_NUMBER, True, DateSerial(2026, 1, 1), _
        resultWs, outputRow, issueLog, issueCount
    For r = 5 To outputRow - 1
        Select Case CStr(resultWs.Cells(r, "D").Value2)
            Case "原始记录设备有效期"
                If CStr(resultWs.Cells(r, "G").Value2) = "错误" And _
                    IsPerCellExpiryLocation(CStr(resultWs.Cells(r, "E").Value2)) Then

                    validationCells(Split(CStr(resultWs.Cells(r, "E").Value2), "!")(1)) = True
                End If
            Case "CALIBRATION_SCAN_WINDOW_TRUNCATED"
                checkTruncated = checkTruncated + 1
            Case "CALIBRATION_SCAN_TIMEOUT"
                checkTimeout = checkTimeout + 1
        End Select
    Next r

    modDeviceExpiryRefresh.EndForcedScanBudgetExpiredFixture
    AssertProofreadingCacheCondition _
        JoinSortedLocationSet(updateCells) = JoinSortedLocationSet(validationCells), _
        caseName & ": expiry cell sets differ." & vbCrLf & _
        "  refresh: " & JoinSortedLocationSet(updateCells) & vbCrLf & _
        "  validation: " & JoinSortedLocationSet(validationCells)
    AssertProofreadingCacheCondition _
        JoinSortedLocationSet(validationCells) = expectedAddresses, _
        caseName & ": expected cells " & expectedAddresses & _
        "; actual " & JoinSortedLocationSet(validationCells)
    AssertProofreadingCacheCondition updateTruncated = checkTruncated, _
        caseName & ": truncation counts differ; refresh " & CStr(updateTruncated) & _
        "; validation " & CStr(checkTruncated) & "."
    AssertProofreadingCacheCondition updateTimeout = checkTimeout, _
        caseName & ": timeout counts differ; refresh " & CStr(updateTimeout) & _
        "; validation " & CStr(checkTimeout) & "."
End Sub

Private Function JoinSortedLocationSet(ByVal locations As Object) As String
    Dim keys() As String
    Dim i As Long
    Dim j As Long
    Dim swapText As String
    Dim keysVariant As Variant

    If locations.Count = 0 Then
        JoinSortedLocationSet = "(empty)"
        Exit Function
    End If

    keysVariant = locations.keys
    ReDim keys(LBound(keysVariant) To UBound(keysVariant))
    For i = LBound(keysVariant) To UBound(keysVariant)
        keys(i) = CStr(keysVariant(i))
    Next i
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If StrComp(keys(i), keys(j), vbTextCompare) > 0 Then
                swapText = keys(i)
                keys(i) = keys(j)
                keys(j) = swapText
            End If
        Next j
    Next i
    JoinSortedLocationSet = Join(keys, ",")
End Function

' Exclude section summaries and report names; accept multi-letter cell columns too.
Private Function IsPerCellExpiryLocation(ByVal locationText As String) As Boolean
    Dim matcher As Object

    Set matcher = CreateObject("VBScript.RegExp")
    matcher.Pattern = "^[^!]+![A-Z]+[1-9][0-9]*$"
    IsPerCellExpiryLocation = matcher.Test(locationText)
End Function

Private Sub ScanCalibrationDatesFromHeader( _
    ByVal ws As Worksheet, _
    ByVal headerCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportTestEndFound As Boolean, _
    ByVal reportTestEnd As Date, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal seenDateCells As Object, _
    ByRef dateCount As Long, _
    ByRef expiredCount As Long, _
    ByVal suspectRegistry As Object, _
    ByVal parsedExpiryCache As Object, _
    ByVal sectionLastCol As Long, _
    ByRef scanWindowWarningAdded As Boolean, _
    ByRef scanTimedOut As Boolean, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim firstCol As Long
    Dim lastCol As Long
    Dim scanLastRow As Long
    Dim scanLastCol As Long
    Dim headerWindowTruncated As Boolean
    Dim r As Long
    Dim c As Long

    firstCol = headerCell.Column
    lastCol = headerCell.Column
    If headerCell.MergeCells Then
        firstCol = headerCell.MergeArea.Column
        lastCol = headerCell.MergeArea.Column + headerCell.MergeArea.Columns.Count - 1
    End If

    If modDeviceExpiryRefresh.IsCalibrationScanBudgetExpired() Then
        scanTimedOut = True
        Exit Sub
    End If
    EvaluateCalibrationExpiryCell ws, headerCell, headerCell, sectionStartRow, sectionEndRow, _
        reportTestEndFound, reportTestEnd, reportName, reportNumber, seenDateCells, dateCount, expiredCount, _
        suspectRegistry, parsedExpiryCache, _
        wsResult, outputRow, issueLog, issueCount

    modDeviceExpiryRefresh.ResolveCalibrationScanWindow ws, headerCell, _
        sectionEndRow, sectionLastCol, scanLastRow, scanLastCol, _
        headerWindowTruncated, scanTimedOut
    If scanTimedOut Then Exit Sub

    For c = lastCol + 1 To scanLastCol
        If modDeviceExpiryRefresh.IsCalibrationScanBudgetExpired() Then
            scanTimedOut = True
            Exit Sub
        End If
        EvaluateCalibrationExpiryCell ws, headerCell, ws.Cells(headerCell.Row, c), _
            sectionStartRow, sectionEndRow, reportTestEndFound, reportTestEnd, _
            reportName, reportNumber, seenDateCells, dateCount, expiredCount, _
            suspectRegistry, parsedExpiryCache, _
            wsResult, outputRow, issueLog, issueCount
    Next c

    If Not scanWindowWarningAdded And headerWindowTruncated Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            "CALIBRATION_SCAN_WINDOW_TRUNCATED", _
            ws.Name & "!" & headerCell.Address(False, False), _
            "DOWN_ROWS=" & CStr(modDeviceExpiryRefresh.RECORD_CALIBRATION_SCAN_DOWN_ROWS) & _
            "; SCAN_LAST_ROW=" & CStr(scanLastRow), 1, _
            U("6709,6548,671F,626B,63CF,7A97,53E3,5DF2,5230,8FBE,4E0A,9650,FF1B,8D85,51FA,8303,56F4,7684,8BBE,5907,4E0D,4F1A,88AB,81EA,52A8,66F4,65B0,FF0C,8BF7,4EBA,5DE5,786E,8BA4,3002"), _
            issueLog, issueCount
        scanWindowWarningAdded = True
    End If

    For r = headerCell.Row + 1 To scanLastRow
        For c = firstCol To lastCol
            If modDeviceExpiryRefresh.IsCalibrationScanBudgetExpired() Then
                scanTimedOut = True
                Exit Sub
            End If
            EvaluateCalibrationExpiryCell ws, headerCell, ws.Cells(r, c), _
                sectionStartRow, sectionEndRow, reportTestEndFound, reportTestEnd, _
                reportName, reportNumber, seenDateCells, dateCount, expiredCount, _
                suspectRegistry, parsedExpiryCache, _
                wsResult, outputRow, issueLog, issueCount
        Next c
    Next r
End Sub

Private Sub EvaluateCalibrationExpiryCell( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByVal reportTestEndFound As Boolean, _
    ByVal reportTestEnd As Date, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal seenDateCells As Object, _
    ByRef dateCount As Long, _
    ByRef expiredCount As Long, _
    ByVal suspectRegistry As Object, _
    ByVal parsedExpiryCache As Object, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim valueCell As Range
    Dim cellKey As String
    Dim expiryDate As Date
    Dim rejectReason As CalibrationExpiryRejectReason
    Dim valueText As String
    Dim referenceDate As Date
    Dim referenceSource As String
    Dim referenceLocation As String

    Set valueCell = candidateCell
    If candidateCell.MergeCells Then _
        Set valueCell = candidateCell.MergeArea.Cells(1, 1)

    cellKey = valueCell.Address(False, False)
    If seenDateCells.Exists(cellKey) Then Exit Sub
    If AreaHasHiddenRowsOrColumns(valueCell) Then Exit Sub
    If IsError(valueCell.Value) Then Exit Sub
    If valueCell.Row <= expiryHeaderCell.Row Then Exit Sub

    If Not TryGetCalibrationExpiryDateForValidationCached( _
        ws, expiryHeaderCell, valueCell, expiryDate, rejectReason, parsedExpiryCache) Then

        ' 2026-09-18 审查修复（P1 消除静默跳过）：在写日期却未能参与校准判断的填写
        ' 不得静默跳过——按 CONTEXT.md L22 这类值本应参与校准判断，静默跳过就是
        ' 合规门禁在漏检方向上失效。这里只登记可观测性，不改变阻断语义。
        ' 2026-09-19 第四轮审查修复：原因完全由解析器给出，登记侧不再用 .Text 前缀
        ' 正则反推「像不像日期」——旧前缀闸门只认 ASCII 分隔符，中文写法
        ' （2026年13月45日）整类静默；而且它读的 .Text 在列宽不足时会退化成 "####"。
        '   · ceRejectParseFailed：命中日期形态但月/日/整体非法，登记进解析失败类；
        '   · ceRejectYearOutOfWindow：日期解析成功、只是年份超出判定窗，另出一类；
        '   · ceRejectNoDateSemantic：普通文本、纯数字、称重次数等，按 CONTEXT.md L22
        '     本就不参与校准判断，维持静默；
        '   · ceRejectNoEquipmentName：该行本就不参与校准判断，同口径维持静默；
        '   · ceRejectInvalidInput：调用点已过滤 IsError/Nothing，留空分支防御。
        Select Case rejectReason
            Case ceRejectParseFailed, ceRejectYearOutOfWindow
                RegisterCalibrationExpiryReject _
                    suspectRegistry, rejectReason, valueCell
            Case Else
                ' 其余原因维持静默。
        End Select
        Exit Sub
    End If

    seenDateCells.Add cellKey, True
    dateCount = dateCount + 1
    valueText = SafeRecordCalibrationCellText(valueCell)

    If reportTestEndFound Then
        referenceDate = reportTestEnd
        referenceLocation = reportName
        referenceSource = U("8F66,8F86,8BD5,9A8C,7ED3,675F,65E5,671F")
    Else
        Exit Sub
    End If

    If expiryDate < referenceDate Then
        expiredCount = expiredCount + 1
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("539F,59CB,8BB0,5F55,8BBE,5907,6709,6548,671F"), _
            ws.Name & "!" & valueCell.Address(False, False), _
            IIf(valueText = vbNullString, _
                Format$(expiryDate, "yyyy-mm-dd"), valueText), 2, _
            U("8BBE,5907,6821,51C6,002F,68C0,5B9A,6709,6548,671F,5DF2,65E9,4E8E") & _
                referenceSource & U("3002,5224,5B9A,57FA,51C6,65E5,671F,FF1A") & _
                Format$(referenceDate, "yyyy-mm-dd") & _
                IIf(referenceLocation <> vbNullString, _
                    U("FF08,6765,6E90,FF1A") & referenceLocation & U("FF09"), vbNullString) & _
                U("FF1B,6709,6548,671F,81F3,FF1A") & Format$(expiryDate, "yyyy-mm-dd") & _
                U("3002,8BF7,66F4,6362,4E3A,8BD5,9A8C,65F6,5904,4E8E,6709,6548,671F,5185,7684,8BBE,5907,8BB0,5F55,FF0C,6216,6838,5BF9,539F,59CB,8BB0,5F55,3002"), _
            issueLog, issueCount
    End If
End Sub

' 2026-09-18 第二轮审查修复（P0 按拒绝原因分流）：登记一处未能参与校准判断的
' 疑似日期单元格——按拒绝原因分桶：key 为原因码，value 为
' Dictionary("Count" -> Long, "Locations" -> String, "SeenLocations" -> Dictionary)。
' 地址只记前 PROOF_SUSPECTED_DATE_MAX_LOCATIONS 个，避免异常大的记录单把提示行撑爆。
' （取代第一轮的 RegisterSuspectedUnparsedDate：原先计数与地址不分原因，
' 「解析失败」与「年份越窗」混在一个桶里，文案只能二选一、必有一类为假。）
' 2026-09-19 第四轮审查修复（重复登记）：同一格会被多个有效期表头的扫描窗覆盖
' （RECORD_CALIBRATION_SCAN_DOWN_ROWS=40 / RIGHT_COLS=8，同段内两个表头的窗口必然
' 重叠），成功路径由 seenDateCells 去重，拒绝路径此前没有任何去重，于是同一格
' 被计数两次、地址列出两次（"记录单!C35,C35"）。这里按单元格地址建唯一集合。
' 不能把 seenDateCells.Add 提到验证之前：拒绝结论依赖当前表头的设备名上下文，
' 提前占用会让同一格无法再由后续正确表头得到有效结论；单元格自身的解析结果已由
' parsedExpiryCache 复用，不会随重叠表头重复跑正则。
Private Sub RegisterCalibrationExpiryReject( _
    ByVal suspectRegistry As Object, _
    ByVal rejectReason As CalibrationExpiryRejectReason, _
    ByVal valueCell As Range)

    Dim registryKey As String
    Dim entry As Object
    Dim seenLocations As Object
    Dim cellAddress As String

    If suspectRegistry Is Nothing Then Exit Sub
    If valueCell Is Nothing Then Exit Sub

    registryKey = CStr(rejectReason)
    If Not suspectRegistry.Exists(registryKey) Then
        Set seenLocations = CreateObject("Scripting.Dictionary")
        seenLocations.CompareMode = vbTextCompare
        Set entry = CreateObject("Scripting.Dictionary")
        entry.Add "Count", 0&
        entry.Add "Locations", vbNullString
        entry.Add "SeenLocations", seenLocations
        suspectRegistry.Add registryKey, entry
    Else
        Set entry = suspectRegistry(registryKey)
        Set seenLocations = entry("SeenLocations")
    End If

    cellAddress = valueCell.Address(False, False)
    If seenLocations.Exists(cellAddress) Then Exit Sub
    seenLocations.Add cellAddress, True

    entry("Count") = entry("Count") + 1
    If entry("Count") > PROOF_SUSPECTED_DATE_MAX_LOCATIONS Then Exit Sub

    If entry("Locations") = vbNullString Then
        entry("Locations") = cellAddress
    Else
        entry("Locations") = entry("Locations") & "," & cellAddress
    End If
End Sub

Private Function FindEquipmentUseDateForCalibrationCell( _
    ByVal ws As Worksheet, _
    ByVal calibrationCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByRef useDate As Date, _
    ByRef sourceLocation As String) As Boolean

    Dim printableRange As Range
    Dim currentCell As Range
    Dim headerCell As Range
    Dim candidateDate As Date
    Dim bestDate As Date
    Dim bestDistance As Long
    Dim currentDistance As Long
    Dim r As Long
    Dim c As Long
    Dim minRow As Long
    Dim maxRow As Long
    Dim minCol As Long
    Dim maxCol As Long
    Dim headerRow As Long
    Dim headerText As String
    Dim candidateLocation As String

    Set printableRange = GetPrintableSearchRange(ws)
    If printableRange Is Nothing Then Exit Function

    ' Priority 1A: a date column whose header is above the same equipment row.
    minCol = printableRange.Column
    maxCol = printableRange.Column + printableRange.Columns.Count - 1
    If calibrationCell.Column - RECORD_USE_DATE_NEARBY_COLS > minCol Then _
        minCol = calibrationCell.Column - RECORD_USE_DATE_NEARBY_COLS
    If calibrationCell.Column + RECORD_USE_DATE_NEARBY_COLS < maxCol Then _
        maxCol = calibrationCell.Column + RECORD_USE_DATE_NEARBY_COLS

    For c = minCol To maxCol
        If TryGetRecordDateFromCell(ws.Cells(calibrationCell.Row, c), candidateDate) Then
            For headerRow = calibrationCell.Row - 1 To _
                calibrationCell.Row - RECORD_USE_DATE_HEADER_LOOKUP_ROWS Step -1

                If headerRow < sectionStartRow Then Exit For
                Set headerCell = ws.Cells(headerRow, c)
                If headerCell.MergeCells Then _
                    Set headerCell = headerCell.MergeArea.Cells(1, 1)

                headerText = SafeRecordCalibrationCellText(headerCell)
                If IsEquipmentSpecificUseDateLabel(headerText) Then
                    useDate = candidateDate
                    sourceLocation = ws.Name & "!" & _
                        ws.Cells(calibrationCell.Row, c).Address(False, False)
                    FindEquipmentUseDateForCalibrationCell = True
                    Exit Function
                End If
            Next headerRow
        End If
    Next c

    ' Priority 1B: nearest explicit use/test-date label and its attached value.
    minRow = calibrationCell.Row - RECORD_USE_DATE_NEARBY_ROWS
    If minRow < sectionStartRow Then minRow = sectionStartRow
    maxRow = calibrationCell.Row + RECORD_USE_DATE_NEARBY_ROWS
    If maxRow > sectionEndRow Then maxRow = sectionEndRow

    bestDistance = 2147483647
    For r = minRow To maxRow
        For c = minCol To maxCol
            Set currentCell = ws.Cells(r, c)
            If Not AreaHasHiddenRowsOrColumns(currentCell) Then
                headerText = SafeRecordCalibrationCellText(currentCell)
                If IsEquipmentSpecificUseDateLabel(headerText) Then
                    If TryReadDateAttachedToLabel( _
                        ws, currentCell, sectionStartRow, sectionEndRow, _
                        candidateDate, candidateLocation) Then

                        currentDistance = Abs(r - calibrationCell.Row) + _
                            Abs(c - calibrationCell.Column)
                        If currentDistance < bestDistance Then
                            bestDistance = currentDistance
                            bestDate = candidateDate
                            sourceLocation = candidateLocation
                        End If
                    End If
                End If
            End If
        Next c
    Next r

    If bestDistance < 2147483647 Then
        useDate = bestDate
        FindEquipmentUseDateForCalibrationCell = True
    End If
End Function

Private Function FindRecordSectionTestEndDate( _
    ByVal ws As Worksheet, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByRef testEnd As Date, _
    ByRef sourceLocation As String) As Boolean

    Dim printableRange As Range
    Dim sectionRange As Range
    Dim currentCell As Range
    Dim currentDate As Date
    Dim currentLocation As String
    Dim headerText As String
    Dim latestDate As Date
    Dim latestLocation As String
    Dim foundAny As Boolean

    Set printableRange = GetPrintableSearchRange(ws)
    If printableRange Is Nothing Then Exit Function

    On Error Resume Next
    Set sectionRange = Intersect( _
        printableRange, ws.Rows(CStr(sectionStartRow) & ":" & CStr(sectionEndRow)))
    On Error GoTo 0
    If sectionRange Is Nothing Then Exit Function

    For Each currentCell In sectionRange.Cells
        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
            headerText = SafeRecordCalibrationCellText(currentCell)
            If IsRecordSectionTestDateLabel(headerText) Then
                If TryReadDateAttachedToLabel( _
                    ws, currentCell, sectionStartRow, sectionEndRow, _
                    currentDate, currentLocation) Then

                    If Not foundAny Or currentDate > latestDate Then
                        latestDate = currentDate
                        latestLocation = currentLocation
                    End If
                    foundAny = True
                End If
            End If
        End If
    Next currentCell

    If foundAny Then
        testEnd = latestDate
        sourceLocation = latestLocation
        FindRecordSectionTestEndDate = True
    End If
End Function

Private Function IsEquipmentSpecificUseDateLabel( _
    ByVal sourceText As String) As Boolean

    Dim normalizedText As String

    normalizedText = NormalizeRecordTitleText(sourceText)
    If normalizedText = vbNullString Then Exit Function
    If IsExcludedCalibrationReferenceDateLabel(normalizedText) Then Exit Function

    IsEquipmentSpecificUseDateLabel = _
        InStr(1, normalizedText, U("4F7F,7528,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("4F7F,7528,65F6,95F4"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("8BD5,9A8C,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("68C0,6D4B,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6D4B,8BD5,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("8BD5,9A8C,65F6,95F4"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("68C0,6D4B,65F6,95F4"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6D4B,8BD5,65F6,95F4"), vbTextCompare) > 0
End Function

Private Function IsRecordSectionTestDateLabel( _
    ByVal sourceText As String) As Boolean

    Dim normalizedText As String

    normalizedText = NormalizeRecordTitleText(sourceText)
    If normalizedText = vbNullString Then Exit Function
    If IsExcludedCalibrationReferenceDateLabel(normalizedText) Then Exit Function

    IsRecordSectionTestDateLabel = _
        InStr(1, normalizedText, U("8BD5,9A8C,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("68C0,6D4B,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6D4B,8BD5,65E5,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("8BD5,9A8C,65F6,95F4"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("68C0,6D4B,65F6,95F4"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6D4B,8BD5,65F6,95F4"), vbTextCompare) > 0
End Function

Private Function IsExcludedCalibrationReferenceDateLabel( _
    ByVal normalizedText As String) As Boolean

    IsExcludedCalibrationReferenceDateLabel = _
        InStr(1, normalizedText, U("9001,6837"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("751F,4EA7"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6709,6548"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("5230,671F"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6821,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("6548,51C6"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("68C0,5B9A"), vbTextCompare) > 0 Or _
        InStr(1, normalizedText, U("8BA1,91CF"), vbTextCompare) > 0
End Function

Private Function TryReadDateAttachedToLabel( _
    ByVal ws As Worksheet, _
    ByVal labelCell As Range, _
    ByVal sectionStartRow As Long, _
    ByVal sectionEndRow As Long, _
    ByRef parsedDate As Date, _
    ByRef sourceLocation As String) As Boolean

    Dim anchorCell As Range
    Dim candidateCell As Range
    Dim currentDate As Date
    Dim firstCol As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long

    Set anchorCell = labelCell
    If labelCell.MergeCells Then _
        Set anchorCell = labelCell.MergeArea.Cells(1, 1)

    If TryGetRecordDateFromCell(anchorCell, currentDate) Then
        parsedDate = currentDate
        sourceLocation = ws.Name & "!" & anchorCell.Address(False, False)
        TryReadDateAttachedToLabel = True
        Exit Function
    End If

    firstCol = anchorCell.Column + 1
    If labelCell.MergeCells Then
        firstCol = labelCell.MergeArea.Column + labelCell.MergeArea.Columns.Count
    End If
    lastCol = firstCol + RECORD_USE_DATE_VALUE_RIGHT_COLS - 1
    If lastCol > ws.Columns.Count Then lastCol = ws.Columns.Count

    For c = firstCol To lastCol
        Set candidateCell = ws.Cells(anchorCell.Row, c)
        If candidateCell.Row >= sectionStartRow And _
           candidateCell.Row <= sectionEndRow Then

            If Not IsRecordDateCandidateLinkedToExcludedLabel( _
                ws, candidateCell, sectionStartRow) Then

                If TryGetRecordDateFromCell(candidateCell, currentDate) Then
                    parsedDate = currentDate
                    sourceLocation = ws.Name & "!" & candidateCell.Address(False, False)
                    TryReadDateAttachedToLabel = True
                    Exit Function
                End If
            End If
        End If
    Next c

    For r = anchorCell.Row + 1 To _
        anchorCell.Row + RECORD_USE_DATE_VALUE_DOWN_ROWS

        If r > sectionEndRow Then Exit For
        For c = anchorCell.Column To anchorCell.Column + _
            RECORD_USE_DATE_VALUE_RIGHT_COLS

            If c > ws.Columns.Count Then Exit For
            Set candidateCell = ws.Cells(r, c)
            If Not IsRecordDateCandidateLinkedToExcludedLabel( _
                ws, candidateCell, sectionStartRow) Then

                If TryGetRecordDateFromCell(candidateCell, currentDate) Then
                    parsedDate = currentDate
                    sourceLocation = ws.Name & "!" & candidateCell.Address(False, False)
                    TryReadDateAttachedToLabel = True
                    Exit Function
                End If
            End If
        Next c
    Next r
End Function

Private Function IsRecordDateCandidateLinkedToExcludedLabel( _
    ByVal ws As Worksheet, _
    ByVal candidateCell As Range, _
    ByVal sectionStartRow As Long) As Boolean

    Dim checkCell As Range
    Dim checkText As String
    Dim r As Long
    Dim c As Long
    Dim firstRow As Long
    Dim firstCol As Long

    firstRow = candidateCell.Row - RECORD_USE_DATE_HEADER_LOOKUP_ROWS
    If firstRow < sectionStartRow Then firstRow = sectionStartRow

    For r = candidateCell.Row - 1 To firstRow Step -1
        Set checkCell = ws.Cells(r, candidateCell.Column)
        If checkCell.MergeCells Then _
            Set checkCell = checkCell.MergeArea.Cells(1, 1)

        checkText = NormalizeRecordTitleText( _
            SafeRecordCalibrationCellText(checkCell))
        If checkText <> vbNullString Then
            If IsExcludedCalibrationReferenceDateLabel(checkText) Or _
               IsCalibrationValidityHeaderCell( _
                    ws, checkCell, sectionStartRow, candidateCell.Row) Then

                IsRecordDateCandidateLinkedToExcludedLabel = True
                Exit Function
            End If

            If IsEquipmentSpecificUseDateLabel(checkText) Or _
               IsRecordSectionTestDateLabel(checkText) Then Exit For
        End If
    Next r

    firstCol = candidateCell.Column - RECORD_USE_DATE_VALUE_RIGHT_COLS
    If firstCol < 1 Then firstCol = 1

    For c = candidateCell.Column - 1 To firstCol Step -1
        Set checkCell = ws.Cells(candidateCell.Row, c)
        If checkCell.MergeCells Then _
            Set checkCell = checkCell.MergeArea.Cells(1, 1)

        checkText = NormalizeRecordTitleText( _
            SafeRecordCalibrationCellText(checkCell))
        If checkText <> vbNullString Then
            If IsExcludedCalibrationReferenceDateLabel(checkText) Or _
               IsCalibrationValidityHeaderCell( _
                    ws, checkCell, sectionStartRow, candidateCell.Row) Then

                IsRecordDateCandidateLinkedToExcludedLabel = True
                Exit Function
            End If

            If IsEquipmentSpecificUseDateLabel(checkText) Or _
               IsRecordSectionTestDateLabel(checkText) Then Exit For
        End If
    Next c
End Function

Private Function TryGetRecordDateFromCell( _
    ByVal targetCell As Range, _
    ByRef parsedDate As Date) As Boolean

    Dim sourceCell As Range
    Dim dateItems As Collection
    Dim sourceText As String
    Dim serialValue As Double

    Set sourceCell = targetCell
    If targetCell.MergeCells Then _
        Set sourceCell = targetCell.MergeArea.Cells(1, 1)

    If Not IsRangeEligibleForReportOutput(sourceCell.Parent, sourceCell) Then Exit Function
    If AreaHasHiddenRowsOrColumns(sourceCell) Then Exit Function
    If IsError(sourceCell.Value) Or IsEmpty(sourceCell.Value) Then Exit Function

    sourceText = SafeRecordCalibrationCellText(sourceCell)
    If sourceText <> vbNullString Then
        Set dateItems = ExtractDatesFromText(sourceText)
        If dateItems.Count > 0 Then
            parsedDate = CDate(dateItems(dateItems.Count))
            TryGetRecordDateFromCell = True
            Exit Function
        End If
    End If

    ' Only accept a raw numeric value when it is in a realistic Excel-date
    ' serial range. This prevents mileage, equipment numbers and other numeric
    ' cells beside a date label from being interpreted as dates.
    If IsNumeric(sourceCell.Value2) Then
        serialValue = CDbl(sourceCell.Value2)
        If serialValue >= CDbl(DateSerial(2000, 1, 1)) And _
           serialValue <= CDbl(DateSerial(2100, 12, 31)) Then

            parsedDate = CDate(serialValue)
            TryGetRecordDateFromCell = True
        End If
    End If
End Function

' 边界查找必须保留写错或年份越窗的设备日期，不能只把成功解析的日期视作数据行。
' 枚举留在本模块内部，避免 VBA 动态装载时的跨模块枚举类型问题。
Public Function IsCalibrationExpiryScanCandidate( _
    ByVal ws As Worksheet, ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range) As Boolean

    Dim expiryDate As Date
    Dim reason As CalibrationExpiryRejectReason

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
    Optional ByRef rejectReason As CalibrationExpiryRejectReason) As Boolean

    Dim noCache As Object

    TryGetCalibrationExpiryDateForValidation = _
        TryGetCalibrationExpiryDateForValidationCached( _
            ws, expiryHeaderCell, candidateCell, expiryDate, rejectReason, noCache)
End Function

Private Function TryGetCalibrationExpiryDateForValidationCached( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range, _
    ByRef expiryDate As Date, _
    ByRef rejectReason As CalibrationExpiryRejectReason, _
    ByVal parsedExpiryCache As Object) As Boolean

    Dim valueCell As Range

    ' 2026-09-18 第二轮审查修复（P0 按拒绝原因分流）：本函数的各条 False 出口语义不同，
    ' 扫描侧的疑似日期登记必须区分「压根不是在写日期」「在写日期但写错了」「行内无设备名
    ' （本就不参与判断）」「解析成功但年份越窗」四类，否则提示文案对其中几类为假。
    ' 2026-09-19 第四轮审查修复：值只解析一次，原因直接取自 ClassifyCalibrationExpiryCell，
    ' 不再「先问有没有日期语义、再重新解析一遍」；年份窗挪到设备名判定之后，无设备名的行
    ' （CONTEXT.md L22 本就不参与判断）因此不会被报成年份越窗。
    ' 2026-09-19 收尾（议题 03）：设备名判定再往前挪到「解析失败」之前。上一版只把年份窗
    ' 挪了过去，解析失败仍在设备名之前返回，于是同样无设备名的行填 2026-13-45 出提示行、
    ' 填 9999-08-19 静默。顺序现在是：无日期语义 → 设备名 → 解析失败/年份越窗。
    ' 原因经 Optional 出参返回：不关心原因的既有调用者省略该出参即可，一字不改。
    ' 这里刻意不记调用点总数——总数会随新增自测漂移，上一版注释就是这么失真的。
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

    ' 没有日期语义的值（普通数字、称重次数、普通文本）本就不参与校准判断，静默返回。
    If rejectReason = ceRejectNoDateSemantic Then Exit Function

    ' 设备名是 CONTEXT.md L22 的独立条件，必须早于「在写日期但写错了」判定：同一行填
    ' 2026-13-45 与填 9999-08-19 都因无设备名而不参与校准判断，可见性必须一致。
    ' 把解析失败放在设备名之前，这两种写法会一个出提示行、一个静默——2026-09-19 收尾
    ' （议题 03）实测：无设备名行填 2026-13-45 出「无法解析」提示，填 9999-08-19 静默。
    If Not CalibrationExpiryRowHasEquipmentName( _
        ws, expiryHeaderCell, valueCell) Then
        rejectReason = ceRejectNoEquipmentName
        Exit Function
    End If

    ' 剩下的两类都返回 False，但原因不同：调用方据此把「解析失败」与「年份越窗」分流成
    ' 两种文案。走到这里 expiryDate 只在 ceRejectNone / ceRejectYearOutOfWindow 下有效，
    ' 解析失败本就不该有日期。
    If rejectReason <> ceRejectNone Then Exit Function

    TryGetCalibrationExpiryDateForValidationCached = True
End Function

' 自测用：把 TryGetCalibrationExpiryDateForValidation 的拒绝原因以稳定名字返回。
' 为什么不让自测自己 Dim 一个 CalibrationExpiryRejectReason 局部变量：审查门禁用
' VBComponents.AddFromString 把各模块动态装进工作簿，在这种装载方式下，只要别的模块里
' 出现「以本模块 Public Enum 为类型的局部变量」，Excel 进程就会在运行该过程时直接崩溃
' （2026-09-19 实测：RunReportPackageSeamSelfTests 必崩，Application.Run 返回
' 0x800706BE「远程过程调用失败」；同一行改成 As Long 立即恢复 PASS）。
' 因此枚举类型只在声明它的模块内部当类型用，跨模块一律走本函数返回的名字。
Public Function CalibrationExpiryRejectReasonNameForTest( _
    ByVal ws As Worksheet, _
    ByVal expiryHeaderCell As Range, _
    ByVal candidateCell As Range) As String

    Dim expiryDate As Date
    Dim reasonCode As CalibrationExpiryRejectReason

    TryGetCalibrationExpiryDateForValidation _
        ws, expiryHeaderCell, candidateCell, expiryDate, reasonCode
    CalibrationExpiryRejectReasonNameForTest = _
        CalibrationExpiryRejectReasonName(reasonCode)
End Function

' 拒绝原因的稳定外部名字。断言用名字而不是数值：数值改了断言照样过，名字改了
' 断言立刻红，且失败消息能直接读懂。
Private Function CalibrationExpiryRejectReasonName( _
    ByVal reasonCode As CalibrationExpiryRejectReason) As String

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

' 同一记录单区段可能有多个有效期表头，扫描窗会重叠。设备名判定依赖当前表头，不能缓存；
' 单元格自身的日期分类只依赖值与格式，可按合并锚点缓存，避免拒绝路径为每个表头重复跑正则。
Private Function ClassifyCalibrationExpiryCellCached( _
    ByVal valueCell As Range, _
    ByRef expiryDate As Date, _
    ByVal parsedExpiryCache As Object) As CalibrationExpiryRejectReason

    Dim cacheKey As String
    Dim cachedValue As Variant
    Dim parsedDate As Date
    Dim reasonCode As CalibrationExpiryRejectReason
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

' 单元格取值分类：把「真实日期序列 / 日期格式的数值 / 文本」三条取值路径收成一个
' 拒绝原因，并在取到日期时填好 expiryDate（年月精度按既有有效期语义取月末）。
' 返回 ceRejectYearOutOfWindow 时 expiryDate 同样有效——调用方据此分流提示文案。
' 本函数不判设备名：那是 CONTEXT.md L22 的独立条件，由调用方按自己的顺序施加。
Private Function ClassifyCalibrationExpiryCell( _
    ByVal valueCell As Range, _
    ByRef expiryDate As Date) As CalibrationExpiryRejectReason

    Dim rawDate As Date
    Dim valueText As String
    Dim textPrecision As Long
    Dim textReason As CalibrationExpiryRejectReason

    ClassifyCalibrationExpiryCell = ceRejectNoDateSemantic
    If valueCell Is Nothing Then Exit Function
    If IsError(valueCell.Value2) Or IsEmpty(valueCell.Value2) Then Exit Function

    ' 真实日期序列与日期数字格式的数值：Excel 已按日期存值，不走文本形态判定。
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

    ' 数值但没有日期数字格式（普通数字、称重次数）：按 CONTEXT.md L22 维持静默。
    If IsNumeric(valueCell.Value2) Then Exit Function

    valueText = Trim$(CStr(valueCell.Value2))
    If valueText = vbNullString Then Exit Function

    textReason = ClassifyCalibrationExpiryText(valueText, rawDate, textPrecision)
    If textReason = ceRejectNone Or textReason = ceRejectYearOutOfWindow Then _
        expiryDate = ApplyCalibrationExpiryPrecision(rawDate, textPrecision)

    ClassifyCalibrationExpiryCell = textReason
End Function

' 单元格是否按「日期」存值：vbDate 变体，或带「年」和「日」的数字格式的数值。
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

' 年月精度（2=只精确到年月）沿用既有有效期语义：取当月最后一天
' （2020年9月 → 2020-09-30）。其余精度原样返回。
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

' 2026-09-18 第二轮审查修复（P2 谓词单源化）：年份窗判定只有这一份实现，
' 由 ClassifyCalibrationExpiryText、ClassifyCalibrationExpiryCell 与
' TryParseCalibrationExpiryValue 在各自「已拿到日期」的那一刻施加。
Private Function IsYearInProofWindow(ByVal candidate As Date) As Boolean

    IsYearInProofWindow = Year(candidate) >= PROOF_MIN_YEAR And _
                          Year(candidate) <= PROOF_MAX_YEAR
End Function

' 有效期表头所在行左侧最近的一个名称列，没有则返回 0。CONTEXT.md L28 规定设备
' 名称取有效期列前方同一表头行的“名称/设备名称/仪器名称”列——边界判定与设备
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
        If IsEquipmentNameHeaderText(NormalizeRecordTitleText( _
            SafeRecordCalibrationCellText(headerCell))) Then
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
        equipmentName = Trim$(SafeRecordCalibrationCellText(nameCell))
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
        (normalizedHeaderText = NormalizeRecordTitleText(U("540D,79F0"))) Or _
        (InStr(1, normalizedHeaderText, _
            NormalizeRecordTitleText(U("8BBE,5907,540D,79F0")), _
            vbTextCompare) > 0) Or _
        (InStr(1, normalizedHeaderText, _
            NormalizeRecordTitleText(U("4EEA,5668,540D,79F0")), _
            vbTextCompare) > 0)
End Function

' 公共有效期解析器：台账重开复判（modDeviceExpiryRefresh.TryReadCellDateSerial 的
' vbString 分支）直接转发本函数，与扫描侧共用同一套「什么算日期、日期取哪一天」的口径；
' 「1-2」「1/2」这类无年份串、以及 46647、2020.09 这类纯数字文本，两侧一律不得
' 获得日期语义。
' 2026-09-19 第四轮审查修复（对外契约一致）：年份窗过去只卡文本分支，
' vbDate 与数值日期序列可以绕过——TryParseCalibrationExpiryValue(DateSerial(9999,8,19))
' 为真而同义的 "9999-08-19" 为假。现在三条 Variant 分支都先取原始日期
' （TryParseCalibrationExpiryRawValue），再由本函数统一施加同一道年份窗。
Public Function TryParseCalibrationExpiryValue( _
    ByVal sourceValue As Variant, _
    ByRef expiryDate As Date) As Boolean

    Dim rawDate As Date

    If Not TryParseCalibrationExpiryRawValue(sourceValue, rawDate) Then Exit Function
    If Not IsYearInProofWindow(rawDate) Then Exit Function

    expiryDate = rawDate
    TryParseCalibrationExpiryValue = True
End Function

' 原始值解析：只回答「这个 Variant 代表哪一天」，不施加业务年份窗——
' 窗口由调用方在自己需要的那一刻施加，扫描侧才能把「解析成功但年份越窗」
' 和「根本解析不了」分成两件事说（计划 §3.3）。
' 文本分支取分类入口的结果：ceRejectNone 与 ceRejectYearOutOfWindow 都算「解析出来了」。
Private Function TryParseCalibrationExpiryRawValue( _
    ByVal sourceValue As Variant, _
    ByRef parsedDate As Date) As Boolean

    Dim sourceText As String
    Dim textDate As Date
    Dim textPrecision As Long
    Dim textReason As CalibrationExpiryRejectReason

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

Private Function SafeRecordCalibrationCellText( _
    ByVal targetCell As Range) As String

    On Error GoTo Failed
    If IsError(targetCell.Value) Then Exit Function

    SafeRecordCalibrationCellText = Trim$(CStr(targetCell.Text))
    If SafeRecordCalibrationCellText = vbNullString Then _
        SafeRecordCalibrationCellText = Trim$(CStr(targetCell.Value2))
    Exit Function

Failed:
    SafeRecordCalibrationCellText = vbNullString
End Function

' Read the visible fields for one report vehicle. Consumers own result wording
' and severity; this reader owns field lookup and parsing.
Private Function BuildReportVehicleInfo( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByVal reportNumber As String) As clsReportVehicleInfo

    Dim vehicleInfo As clsReportVehicleInfo
    Dim sendAddress As String
    Dim productionAddress As String
    Dim testAddress As String
    Dim mileageAddress As String
    Dim startAddress As String
    Dim endAddress As String
    Dim sendDate As Date
    Dim productionDate As Date
    Dim sendPrecision As Long
    Dim productionPrecision As Long
    Dim mileageValue As Double

    Set vehicleInfo = New clsReportVehicleInfo
    vehicleInfo.ReportName = reportName
    vehicleInfo.ReportNumber = reportNumber

    GetReportProofAddresses ws, reportName, sendAddress, productionAddress, _
        testAddress, mileageAddress, startAddress, endAddress
    vehicleInfo.SendAddress = sendAddress
    vehicleInfo.ProductionAddress = productionAddress
    vehicleInfo.TestAddress = testAddress
    vehicleInfo.TestStartAddress = startAddress
    vehicleInfo.TestEndAddress = endAddress
    vehicleInfo.MileageAddress = mileageAddress

    vehicleInfo.VinAddress = GetReportVinAddress(ws, reportName)
    vehicleInfo.VinRaw = SafeProofCellText(ws, vehicleInfo.VinAddress)
    vehicleInfo.Vin = NormalizeVinForProof(vehicleInfo.VinRaw)

    vehicleInfo.SendValid = ReadDateFromAddress(ws, sendAddress, sendDate, sendPrecision)
    vehicleInfo.SendDate = sendDate
    vehicleInfo.SendText = SafeProofCellText(ws, sendAddress)
    vehicleInfo.SendPrecision = sendPrecision

    vehicleInfo.ProductionValid = ReadDateFromAddress( _
        ws, productionAddress, productionDate, productionPrecision)
    vehicleInfo.ProductionDate = productionDate
    vehicleInfo.ProductionText = SafeProofCellText(ws, productionAddress)
    vehicleInfo.ProductionPrecision = productionPrecision

    ApplyReportTestDates ws, vehicleInfo, testAddress, startAddress, endAddress

    vehicleInfo.MileageText = SafeProofCellText(ws, mileageAddress)
    vehicleInfo.MileageParsed = TryParseNumber(vehicleInfo.MileageText, mileageValue)
    vehicleInfo.Mileage = mileageValue
    vehicleInfo.MileageNegative = (mileageValue < 0)
    vehicleInfo.MileageValid = vehicleInfo.MileageParsed And _
                               Not vehicleInfo.MileageNegative

    vehicleInfo.SendLocation = vehicleInfo.SendAddress
    vehicleInfo.ProductionLocation = vehicleInfo.ProductionAddress
    vehicleInfo.VinLocation = vehicleInfo.VinAddress
    vehicleInfo.MileageLocation = vehicleInfo.MileageAddress

    Set BuildReportVehicleInfo = vehicleInfo
End Function

Private Sub ApplyReportTestDates( _
    ByVal ws As Worksheet, _
    ByVal vehicleInfo As clsReportVehicleInfo, _
    ByVal testAddress As String, _
    ByVal startAddress As String, _
    ByVal endAddress As String)

    Dim testStart As Date
    Dim testEnd As Date
    Dim testPrecision As Long
    Dim dateItems As Collection

    vehicleInfo.TestEligible = _
        ((startAddress <> vbNullString And endAddress <> vbNullString) Or _
         testAddress <> vbNullString)

    If Not vehicleInfo.TestEligible Then Exit Sub

    If startAddress <> vbNullString And endAddress <> vbNullString Then
        vehicleInfo.TestValid = ReadDateFromAddress( _
            ws, startAddress, testStart, testPrecision)
        vehicleInfo.TestValid = vehicleInfo.TestValid And ReadDateFromAddress( _
            ws, endAddress, testEnd, testPrecision)
        vehicleInfo.TestText = SafeProofCellText(ws, startAddress) & " ~ " & _
                               SafeProofCellText(ws, endAddress)
        vehicleInfo.TestLocation = startAddress & "," & endAddress
    Else
        vehicleInfo.TestText = SafeProofCellText(ws, testAddress)
        vehicleInfo.TestLocation = testAddress
        Set dateItems = ExtractDatesFromText(vehicleInfo.TestText)

        If dateItems.Count = 0 Then
            If ReadDateFromAddress(ws, testAddress, testStart, testPrecision) Then
                testEnd = testStart
                vehicleInfo.TestValid = True
            End If
        Else
            testStart = CDate(dateItems(1))
            testEnd = CDate(dateItems(dateItems.Count))
            vehicleInfo.TestValid = True
        End If
    End If

    vehicleInfo.TestStart = testStart
    vehicleInfo.TestEnd = testEnd
End Sub

' Assign date segments to labeled vehicles; the legacy reader handles unlabeled reports.
Private Sub ApplySlotTestDates( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByVal vehicles As Collection, _
    ByVal testAddress As String, _
    ByVal startAddress As String, _
    ByVal endAddress As String, _
    ByVal slotIssues As Collection)

    Dim segments As Collection
    Dim vehicleInfo As clsReportVehicleInfo
    Dim testText As String
    Dim segmentText As String
    Dim segmentIndex As Long
    Dim segmentCountMatches As Boolean
    Dim referenceYear As Long
    Dim testStart As Date
    Dim testEnd As Date
    Dim parsed As Boolean

    ' Keep the existing result for separate date cells or a missing date cell.
    If startAddress <> vbNullString And endAddress <> vbNullString Then Exit Sub
    If testAddress = vbNullString Then Exit Sub

    testText = SafeProofCellText(ws, testAddress)
    Set segments = SplitSlotTestDateSegments(testText)
    ' If no text segment is found, retain the date read from the cell value.
    If segments.Count = 0 Then Exit Sub

    segmentCountMatches = (segments.Count = 1 Or segments.Count = vehicles.Count)
    If Not segmentCountMatches Then
        slotIssues.Add CreateSlotIntegrityIssue( _
            "MULTI_VEHICLE_TEST_DATE_COUNT", 2, reportName, _
            CStr(segments.Count) & "/" & CStr(vehicles.Count), _
            U("6837,8F66,8BD5,9A8C,65E5,671F,6BB5,6570,5FC5,987B,4E3A,0031") & _
            U("FF0C,6216,4E0E,5DF2,586B,6837,8F66,6570,4E00,81F4,3002"))
    End If

    segmentIndex = 0
    For Each vehicleInfo In vehicles
        segmentIndex = segmentIndex + 1
        vehicleInfo.TestEligible = True
        vehicleInfo.TestValid = False
        vehicleInfo.TestStart = 0
        vehicleInfo.TestEnd = 0
        If Not segmentCountMatches Then
            vehicleInfo.TestText = testText
        Else
            If segments.Count = 1 Then
                segmentText = CStr(segments(1))
            Else
                segmentText = CStr(segments(segmentIndex))
            End If
            parsed = TryParseSlotTestDateSegment( _
                segmentText, referenceYear, testStart, testEnd)
            vehicleInfo.TestText = segmentText
            vehicleInfo.TestValid = parsed
            If parsed Then
                vehicleInfo.TestStart = testStart
                vehicleInfo.TestEnd = testEnd
                ' A later yearless segment inherits the previous start year.
                referenceYear = Year(testStart)
            End If
        End If
    Next vehicleInfo
End Sub

Private Function SplitSlotTestDateSegments(ByVal sourceText As String) As Collection

    Dim segments As New Collection
    Dim normalizedText As String
    Dim pieces As Variant
    Dim piece As Variant
    Dim pieceText As String

    normalizedText = Replace(sourceText, vbCrLf, vbLf)
    normalizedText = Replace(normalizedText, vbCr, vbLf)
    normalizedText = Replace(normalizedText, U("3001"), vbLf)
    normalizedText = Replace(normalizedText, U("FF0C"), vbLf)
    normalizedText = Replace(normalizedText, U("FF1B"), vbLf)
    normalizedText = Replace(normalizedText, ",", vbLf)
    normalizedText = Replace(normalizedText, ";", vbLf)
    pieces = Split(normalizedText, vbLf)

    For Each piece In pieces
        pieceText = Trim$(CStr(piece))
        If TextMayContainChineseDateShape(pieceText) Or _
           TextMayContainIsoDateShape(pieceText) Or _
           (InStr(1, pieceText, U("6708"), vbBinaryCompare) > 0 And _
            InStr(1, pieceText, U("65E5"), vbBinaryCompare) > 0) Then
            segments.Add pieceText
        End If
    Next piece

    Set SplitSlotTestDateSegments = segments
End Function

' Each segment contains a range or one date. The end may omit its year or month.
' A yearless segment uses the previous segment's start year.
Private Function TryParseSlotTestDateSegment( _
    ByVal segmentText As String, _
    ByVal referenceYear As Long, _
    ByRef testStart As Date, _
    ByRef testEnd As Date) As Boolean

    Dim datesFound As Collection
    Dim separatorLength As Long
    Dim rangeSeparator As Long
    Dim startText As String
    Dim partialEnd As String

    Set datesFound = ExtractDatesFromText(segmentText)
    rangeSeparator = FindSlotRangeSeparator(segmentText, separatorLength)

    Select Case datesFound.Count
        Case 2
            testStart = CDate(datesFound(1))
            testEnd = CDate(datesFound(2))
            TryParseSlotTestDateSegment = True
            Exit Function
        Case 1
            testStart = CDate(datesFound(1))
        Case 0
            If referenceYear = 0 Then Exit Function
            startText = segmentText
            If rangeSeparator > 0 Then startText = Left$(segmentText, rangeSeparator - 1)
            If Not TryParseSlotYearlessDate( _
                startText, False, referenceYear, 0, testStart) Then Exit Function
        Case Else
            Exit Function
    End Select

    If rangeSeparator = 0 Then
        testEnd = testStart
    Else
        partialEnd = Mid$(segmentText, rangeSeparator + separatorLength)
        If Not TryParseSlotYearlessDate(partialEnd, True, _
            Year(testStart), Month(testStart), testEnd) Then Exit Function
    End If

    TryParseSlotTestDateSegment = True
End Function

' Find the earliest range separator. Other than the Chinese "to" separator,
' it must precede a digit.
' Ignore ASCII hyphens because they also separate parts of an ISO date.
Private Function FindSlotRangeSeparator( _
    ByVal segmentText As String, _
    ByRef separatorLength As Long) As Long

    Dim separator As Variant
    Dim position As Long

    For Each separator In Array(U("81F3"), U("5230"), "~", U("FF5E"), _
                                U("FF0D"), U("2014"), U("2013"))
        position = InStr(1, segmentText, CStr(separator), vbBinaryCompare)
        If position > 0 And CStr(separator) <> U("81F3") Then
            If Not LTrim$(Mid$(segmentText, position + Len(CStr(separator)))) _
                Like "[0-9]*" Then position = 0
        End If
        If position > 0 Then
            If FindSlotRangeSeparator = 0 Or position < FindSlotRangeSeparator Then
                FindSlotRangeSeparator = position
                separatorLength = Len(CStr(separator))
            End If
        End If
    Next separator
End Function

' Parse a yearless date. An end part must start at the text boundary and may
' also omit the month. A start part searches for the first month-day pair.
Private Function TryParseSlotYearlessDate( _
    ByVal sourceText As String, _
    ByVal endPart As Boolean, _
    ByVal defaultYear As Long, _
    ByVal defaultMonth As Long, _
    ByRef parsedDate As Date) As Boolean

    Static endPattern As Object
    Static startPattern As Object
    Dim matches As Object
    Dim monthText As String
    Dim monthNumber As Long
    Dim dayNumber As Long

    If endPattern Is Nothing Then
        Set endPattern = CreateObject("VBScript.RegExp")
        endPattern.Pattern = "^[ ]*(?:([0-9]{1,2})[ ]*" & U("6708") & ")?" & _
                             "[ ]*([0-9]{1,2})[ ]*" & U("65E5")
        Set startPattern = CreateObject("VBScript.RegExp")
        startPattern.Pattern = "([0-9]{1,2})[ ]*" & U("6708") & _
                               "[ ]*([0-9]{1,2})[ ]*" & U("65E5")
    End If

    If endPart Then
        Set matches = endPattern.Execute(sourceText)
    Else
        Set matches = startPattern.Execute(sourceText)
    End If
    If matches.Count = 0 Then Exit Function

    monthText = CStr(matches(0).SubMatches(0))
    If monthText = vbNullString Then
        monthNumber = defaultMonth
    Else
        monthNumber = CLng(monthText)
    End If
    dayNumber = CLng(matches(0).SubMatches(1))
    If monthNumber < 1 Or monthNumber > 12 Then Exit Function
    If dayNumber < 1 Or dayNumber > 31 Then Exit Function

    parsedDate = DateSerial(defaultYear, monthNumber, dayNumber)
    If Month(parsedDate) <> monthNumber Or Day(parsedDate) <> dayNumber Then Exit Function
    TryParseSlotYearlessDate = True
End Function

' A single-vehicle report produces one item. Multi-vehicle layouts can extend
' this list without changing its consumers.
Private Function CollectReportVehicles( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByVal reportNumber As String) As Collection

    Dim vehicles As Collection
    Set vehicles = New Collection
    Set CollectReportVehicles = vehicles

    vehicles.Add BuildReportVehicleInfo(ws, reportName, reportNumber)
End Function

Private Function IsMultiVehicleSlotTemplate(ByVal reportName As String) As Boolean

    Select Case reportName
        Case U("6392,6C14"), _
             U("0057,004C,0054,0043,6CB9,8017"), _
             U("004E,0045,0044,0043,6CB9,8017"), _
             U("66F2,8F74,7BB1")
            IsMultiVehicleSlotTemplate = True
    End Select
End Function

Private Function SlotFieldKeys() As Variant
    SlotFieldKeys = Array("SEND", "PRODUCTION", "VIN", "MILEAGE")
End Function

Private Function SlotFieldDisplayName(ByVal fieldKey As String) As String

    Select Case fieldKey
        Case "SEND"
            SlotFieldDisplayName = U("9001,6837,65E5,671F")
        Case "PRODUCTION"
            SlotFieldDisplayName = U("751F,4EA7,65E5,671F")
        Case "VIN"
            SlotFieldDisplayName = "VIN"
        Case "MILEAGE"
            SlotFieldDisplayName = U("91CC,7A0B,8868,8BFB,6570")
    End Select
End Function

Private Function SlotFieldAnchorMatches( _
    ByVal fieldKey As String, _
    ByVal anchorCell As Range) As Boolean

    Dim valueText As String
    Dim matched As Boolean

    On Error GoTo InvalidCell

    If IsError(anchorCell.Value) Then Exit Function
    valueText = Trim$(CStr(anchorCell.Value2))
    If valueText = vbNullString Then Exit Function

    Select Case fieldKey
        Case "SEND"
            matched = InStr(1, valueText, U("9001,6837,65E5,671F"), vbTextCompare) > 0
        Case "PRODUCTION"
            matched = InStr(1, valueText, U("751F,4EA7,65E5,671F"), vbTextCompare) > 0
        Case "VIN"
            matched = InStr(1, valueText, "VIN", vbTextCompare) > 0 Or _
                      InStr(1, valueText, U("8F66,8F86,8BC6,522B,4EE3,53F7"), _
                          vbTextCompare) > 0
        Case "MILEAGE"
            matched = InStr(1, valueText, U("91CC,7A0B,8868,8BFB,6570"), vbTextCompare) > 0
    End Select

    If Not matched Then Exit Function
    If Not IsRangeEligibleForReportOutput(anchorCell.Parent, anchorCell) Then Exit Function

    SlotFieldAnchorMatches = True
    Exit Function

InvalidCell:
    SlotFieldAnchorMatches = False
End Function

' Read report vehicles once for all proofreading consumers.
' Only the listed templates are searched for labeled slots. No labels preserve
' the legacy reader; partial labels create a blocking integrity issue.
Private Function CollectReportVehicleSet( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByRef isSlotLayout As Boolean, _
    ByRef slotIssues As Collection) As Collection

    Dim vehicles As Collection
    Dim fieldKeys As Variant
    Dim slotCellsByField As Object
    Dim fieldKey As Variant
    Dim fieldSlots As Object
    Dim labeledFieldCount As Long
    Dim labeledNames As String
    Dim unlabeledNames As String
    Dim slotNumbers As Collection
    Dim filledNumbers As Collection
    Dim slotVehicles As Collection
    Dim slotNumber As Long
    Dim index As Long
    Dim vehicleInfo As clsReportVehicleInfo
    Dim sendAddress As String
    Dim productionAddress As String
    Dim testAddress As String
    Dim mileageAddress As String
    Dim startAddress As String
    Dim endAddress As String

    ' The ByRef flag is an output of this seam: every exit path must define it,
    ' otherwise a caller looping over reports inherits the previous report's
    ' value whenever this one exits early.
    isSlotLayout = False

    Set vehicles = New Collection
    Set CollectReportVehicleSet = vehicles
    Set slotIssues = New Collection

    If Not IsMultiVehicleSlotTemplate(reportName) Then
        vehicles.Add BuildReportVehicleInfo(ws, reportName, reportNumber)
        Exit Function
    End If

    Set slotCellsByField = CreateObject("Scripting.Dictionary")
    slotCellsByField.CompareMode = vbTextCompare
    fieldKeys = SlotFieldKeys()

    For Each fieldKey In fieldKeys
        Set fieldSlots = ReadSlotFieldCells(ws, CStr(fieldKey))
        Set slotCellsByField(CStr(fieldKey)) = fieldSlots
        If fieldSlots.Count > 0 Then
            labeledFieldCount = labeledFieldCount + 1
            labeledNames = AppendListText(labeledNames, SlotFieldDisplayName(CStr(fieldKey)))
        Else
            unlabeledNames = AppendListText(unlabeledNames, SlotFieldDisplayName(CStr(fieldKey)))
        End If
    Next fieldKey

    If labeledFieldCount = 0 Then
        vehicles.Add BuildReportVehicleInfo(ws, reportName, reportNumber)
        Exit Function
    End If

    If labeledFieldCount < (UBound(fieldKeys) - LBound(fieldKeys) + 1) Then
        slotIssues.Add CreateSlotIntegrityIssue( _
            "MULTI_VEHICLE_SLOT_LAYOUT_PARTIAL", 2, reportName, _
            U("6709,6807,7B7E,FF1A") & labeledNames & _
            U("FF1B,65E0,6807,7B7E,FF1A") & unlabeledNames, _
            U("591A,8F66,62A5,544A,6A21,677F,4E2D,53EA,6709,90E8,5206,8F66,8F86") & _
            U("5B57,6BB5,627E,5230,6837,8F66,5E8F,53F7,6807,7B7E,FF0C,65E0,6CD5") & _
            U("9010,8F66,6821,5BF9,FF0C,5DF2,963B,65AD,3002"))
        vehicles.Add BuildReportVehicleInfo(ws, reportName, reportNumber)
        Exit Function
    End If

    Set slotNumbers = CollectSlotNumbers(slotCellsByField)
    Set filledNumbers = New Collection
    Set slotVehicles = New Collection

    GetReportProofAddresses ws, reportName, sendAddress, productionAddress, _
        testAddress, mileageAddress, startAddress, endAddress

    For index = 1 To slotNumbers.Count
        slotNumber = CLng(slotNumbers(index))
        If SlotAnyFieldFilled(slotCellsByField, slotNumber) Then
            filledNumbers.Add slotNumber
            slotVehicles.Add BuildSlotVehicleInfo(ws, reportName, reportNumber, _
                slotNumber, slotCellsByField, testAddress, startAddress, endAddress)
        End If
    Next index

    CheckSlotCompleteness ws, reportName, filledNumbers, slotVehicles, slotIssues
    ApplySlotTestDates ws, reportName, slotVehicles, testAddress, _
        startAddress, endAddress, slotIssues

    ' A labeled layout always uses slot values, even when only one slot is filled.
    ' Unlabeled single-vehicle templates took the legacy path above.
    isSlotLayout = True
    For Each vehicleInfo In slotVehicles
        vehicleInfo.SlotQualified = True
        vehicleInfo.SendLocation = vehicleInfo.SlotLabel
        vehicleInfo.ProductionLocation = vehicleInfo.SlotLabel
        vehicleInfo.VinLocation = vehicleInfo.SlotLabel
        vehicleInfo.MileageLocation = vehicleInfo.SlotLabel
        vehicleInfo.TestLocation = vehicleInfo.SlotLabel
        vehicles.Add vehicleInfo
    Next vehicleInfo
End Function

' Find numbered values only to the right of an eligible field-name anchor.
Private Function ReadSlotFieldCells( _
    ByVal ws As Worksheet, _
    ByVal fieldKey As String) As Object

    Dim results As Object
    Dim searchRange As Range
    Dim currentCell As Range
    Dim anchorCell As Range
    Dim seenAnchors As Object
    Dim anchorKey As String
    Dim labelColumn As Long

    Set results = CreateObject("Scripting.Dictionary")
    results.CompareMode = vbTextCompare
    Set ReadSlotFieldCells = results

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    Set seenAnchors = CreateObject("Scripting.Dictionary")
    seenAnchors.CompareMode = vbTextCompare

    For Each currentCell In searchRange.Cells
        Set anchorCell = currentCell
        If currentCell.MergeCells Then Set anchorCell = currentCell.MergeArea.Cells(1, 1)

        anchorKey = anchorCell.Address(False, False)
        If Not seenAnchors.Exists(anchorKey) Then
            seenAnchors.Add anchorKey, True

            If SlotFieldAnchorMatches(fieldKey, anchorCell) Then
                labelColumn = FindSlotLabelColumn(ws, anchorCell)
                If labelColumn > 0 Then
                    CollectSlotCells ws, anchorCell, labelColumn, results
                    If results.Count > 0 Then Exit Function
                End If
            End If
        End If
    Next currentCell
End Function

Private Function FindSlotLabelColumn( _
    ByVal ws As Worksheet, _
    ByVal anchorCell As Range) As Long

    Dim firstRow As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim labelCell As Range

    If anchorCell Is Nothing Then Exit Function

    firstRow = anchorCell.Row
    lastRow = firstRow
    lastColumn = anchorCell.Column
    If anchorCell.MergeCells Then
        lastRow = anchorCell.MergeArea.Row + anchorCell.MergeArea.Rows.Count - 1
        lastColumn = anchorCell.MergeArea.Column + _
                     anchorCell.MergeArea.Columns.Count - 1
    End If
    If lastRow > firstRow + SLOT_MAX_NUMBER - 1 Then
        lastRow = firstRow + SLOT_MAX_NUMBER - 1
    End If

    For columnIndex = lastColumn + 1 To lastColumn + SLOT_LABEL_SEARCH_COLUMNS
        If columnIndex > ws.Columns.Count Then Exit Function
        For rowIndex = firstRow To lastRow
            Set labelCell = MergedProofCell(ws, rowIndex, columnIndex)
            If Not labelCell Is Nothing Then
                If Not IsRangeEligibleForReportOutput(ws, labelCell) Then _
                    GoTo NextLabelCandidate
            End If
            If SlotLabelNumber(labelCell) > 0 Then
                FindSlotLabelColumn = columnIndex
                Exit Function
            End If
NextLabelCandidate:
        Next rowIndex
    Next columnIndex
End Function

Private Sub CollectSlotCells( _
    ByVal ws As Worksheet, _
    ByVal anchorCell As Range, _
    ByVal labelColumn As Long, _
    ByVal results As Object)

    Dim rowIndex As Long
    Dim lastRow As Long
    Dim slotNumber As Long
    Dim labelCell As Range
    Dim valueCell As Range

    lastRow = anchorCell.Row
    If anchorCell.MergeCells Then
        lastRow = anchorCell.MergeArea.Row + anchorCell.MergeArea.Rows.Count - 1
    End If
    If lastRow > anchorCell.Row + SLOT_MAX_NUMBER - 1 Then
        lastRow = anchorCell.Row + SLOT_MAX_NUMBER - 1
    End If

    For rowIndex = anchorCell.Row To lastRow
        Set labelCell = MergedProofCell(ws, rowIndex, labelColumn)
        If labelCell Is Nothing Then GoTo NextSlotRow
        If Not IsRangeEligibleForReportOutput(ws, labelCell) Then GoTo NextSlotRow
        slotNumber = SlotLabelNumber(labelCell)
        If slotNumber > 0 Then
            Set valueCell = MergedProofCell(ws, rowIndex, labelColumn + 1)
            If Not valueCell Is Nothing Then
                If IsRangeEligibleForReportOutput(ws, valueCell) Then
                    Set results(CStr(slotNumber)) = valueCell
                End If
            End If
        End If
NextSlotRow:
    Next rowIndex
End Sub

Private Function MergedProofCell( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal columnIndex As Long) As Range

    Dim targetCell As Range

    On Error GoTo InvalidCell
    If ws Is Nothing Then Exit Function
    If rowIndex < 1 Or columnIndex < 1 Then Exit Function
    If rowIndex > ws.Rows.Count Or columnIndex > ws.Columns.Count Then Exit Function

    Set targetCell = ws.Cells(rowIndex, columnIndex)
    If targetCell.MergeCells Then Set targetCell = targetCell.MergeArea.Cells(1, 1)
    Set MergedProofCell = targetCell
    Exit Function

InvalidCell:
    Set MergedProofCell = Nothing
End Function

Private Function SlotLabelNumber(ByVal labelCell As Range) As Long

    Dim textValue As String

    If labelCell Is Nothing Then Exit Function
    If IsError(labelCell.Value) Then Exit Function

    textValue = Trim$(CStr(labelCell.Text))
    If textValue = vbNullString Then textValue = Trim$(CStr(labelCell.Value2))
    If textValue = vbNullString Then Exit Function

    textValue = Replace(textValue, " ", vbNullString)
    textValue = Replace(textValue, vbTab, vbNullString)
    textValue = Replace(textValue, ChrW$(&H3000), vbNullString)
    textValue = Replace(textValue, ChrW$(&HFF03), "#")
    textValue = Replace(textValue, ChrW$(&HFF11), "1")
    textValue = Replace(textValue, ChrW$(&HFF12), "2")
    textValue = Replace(textValue, ChrW$(&HFF13), "3")

    If Len(textValue) <> 2 Then Exit Function
    If Mid$(textValue, 2, 1) <> "#" Then Exit Function

    Select Case Mid$(textValue, 1, 1)
        Case "1"
            SlotLabelNumber = 1
        Case "2"
            SlotLabelNumber = 2
        Case "3"
            SlotLabelNumber = 3
    End Select
End Function

Private Function SlotValueIsEmpty(ByVal valueCell As Range) As Boolean

    Dim textValue As String

    SlotValueIsEmpty = True
    If valueCell Is Nothing Then Exit Function
    If IsEmpty(valueCell.Value) Then Exit Function
    If IsError(valueCell.Value) Then Exit Function

    If IsNumeric(valueCell.Value2) Then
        If CDbl(valueCell.Value2) = 0 Then Exit Function
    End If

    textValue = Trim$(CStr(valueCell.Text))
    If textValue = vbNullString Then textValue = Trim$(CStr(valueCell.Value2))
    If textValue = vbNullString Then Exit Function
    If textValue = U("2014,2014") Then Exit Function
    If textValue = "/" Then Exit Function

    SlotValueIsEmpty = False
End Function

Private Function SlotCellFor( _
    ByVal slotCellsByField As Object, _
    ByVal fieldKey As String, _
    ByVal slotNumber As Long) As Range

    Dim fieldSlots As Object

    If slotCellsByField Is Nothing Then Exit Function
    If Not slotCellsByField.Exists(fieldKey) Then Exit Function

    Set fieldSlots = slotCellsByField(fieldKey)
    If fieldSlots Is Nothing Then Exit Function
    If Not fieldSlots.Exists(CStr(slotNumber)) Then Exit Function

    Set SlotCellFor = fieldSlots(CStr(slotNumber))
End Function

Private Function SlotAnyFieldFilled( _
    ByVal slotCellsByField As Object, _
    ByVal slotNumber As Long) As Boolean

    Dim fieldKeys As Variant
    Dim fieldKey As Variant
    Dim anyCell As Range

    fieldKeys = SlotFieldKeys()
    For Each fieldKey In fieldKeys
        Set anyCell = SlotCellFor(slotCellsByField, CStr(fieldKey), slotNumber)
        If Not SlotValueIsEmpty(anyCell) Then

            SlotAnyFieldFilled = True
            Exit Function
        End If
    Next fieldKey
End Function

Private Function SlotMissingFieldNames( _
    ByVal slotCellsByField As Object, _
    ByVal slotNumber As Long) As String

    Dim fieldKeys As Variant
    Dim fieldKey As Variant
    Dim missingNames As String

    fieldKeys = SlotFieldKeys()
    For Each fieldKey In fieldKeys
        If SlotValueIsEmpty( _
            SlotCellFor(slotCellsByField, CStr(fieldKey), slotNumber)) Then

            missingNames = AppendListText(missingNames, SlotFieldDisplayName(CStr(fieldKey)))
        End If
    Next fieldKey

    SlotMissingFieldNames = missingNames
End Function

Private Function CollectSlotNumbers(ByVal slotCellsByField As Object) As Collection

    Dim numbers As New Collection
    Dim seen As Object
    Dim fieldKeys As Variant
    Dim fieldKey As Variant
    Dim fieldSlots As Object
    Dim slotKey As Variant
    Dim slotNumber As Long
    Dim insertAt As Long

    Set CollectSlotNumbers = numbers
    If slotCellsByField Is Nothing Then Exit Function

    Set seen = CreateObject("Scripting.Dictionary")
    fieldKeys = SlotFieldKeys()
    For Each fieldKey In fieldKeys
        If slotCellsByField.Exists(CStr(fieldKey)) Then
            Set fieldSlots = slotCellsByField(CStr(fieldKey))
            For Each slotKey In fieldSlots.Keys
                seen(CLng(slotKey)) = True
            Next slotKey
        End If
    Next fieldKey

    For Each slotKey In seen.Keys
        slotNumber = CLng(slotKey)
        insertAt = 1
        Do While insertAt <= numbers.Count
            If CLng(numbers(insertAt)) > slotNumber Then Exit Do
            insertAt = insertAt + 1
        Loop

        If insertAt > numbers.Count Then
            numbers.Add slotNumber
        Else
            numbers.Add slotNumber, , insertAt
        End If
    Next slotKey
End Function

Private Function BuildSlotVehicleInfo( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal slotNumber As Long, _
    ByVal slotCellsByField As Object, _
    ByVal testAddress As String, _
    ByVal startAddress As String, _
    ByVal endAddress As String) As clsReportVehicleInfo

    Dim vehicleInfo As clsReportVehicleInfo
    Dim sendCell As Range
    Dim productionCell As Range
    Dim vinCell As Range
    Dim mileageCell As Range
    Dim sendDate As Date
    Dim productionDate As Date
    Dim sendPrecision As Long
    Dim productionPrecision As Long
    Dim mileageValue As Double

    Set vehicleInfo = New clsReportVehicleInfo
    vehicleInfo.ReportName = reportName
    vehicleInfo.ReportNumber = reportNumber
    vehicleInfo.SlotNumber = slotNumber
    vehicleInfo.SlotLabel = SlotLabelText(slotNumber)
    vehicleInfo.SlotFilled = True
    vehicleInfo.SlotMissingFields = SlotMissingFieldNames(slotCellsByField, slotNumber)

    Set sendCell = SlotCellFor(slotCellsByField, "SEND", slotNumber)
    If Not sendCell Is Nothing Then
        vehicleInfo.SendAddress = sendCell.Address(False, False)
        vehicleInfo.SendValid = ReadDateFromAddress( _
            ws, vehicleInfo.SendAddress, sendDate, sendPrecision)
        vehicleInfo.SendDate = sendDate
        vehicleInfo.SendText = SafeProofCellText(ws, vehicleInfo.SendAddress)
        vehicleInfo.SendPrecision = sendPrecision
    End If

    Set productionCell = SlotCellFor(slotCellsByField, "PRODUCTION", slotNumber)
    If Not productionCell Is Nothing Then
        vehicleInfo.ProductionAddress = productionCell.Address(False, False)
        vehicleInfo.ProductionValid = ReadDateFromAddress( _
            ws, vehicleInfo.ProductionAddress, productionDate, productionPrecision)
        vehicleInfo.ProductionDate = productionDate
        vehicleInfo.ProductionText = SafeProofCellText(ws, vehicleInfo.ProductionAddress)
        vehicleInfo.ProductionPrecision = productionPrecision
    End If

    Set vinCell = SlotCellFor(slotCellsByField, "VIN", slotNumber)
    If Not vinCell Is Nothing Then
        vehicleInfo.VinAddress = vinCell.Address(False, False)
        vehicleInfo.VinRaw = SafeProofCellText(ws, vehicleInfo.VinAddress)
        vehicleInfo.Vin = NormalizeVinForProof(vehicleInfo.VinRaw)
    End If

    Set mileageCell = SlotCellFor(slotCellsByField, "MILEAGE", slotNumber)
    If Not mileageCell Is Nothing Then
        vehicleInfo.MileageAddress = mileageCell.Address(False, False)
        vehicleInfo.MileageText = SafeProofCellText(ws, vehicleInfo.MileageAddress)
        vehicleInfo.MileageParsed = TryParseNumber(vehicleInfo.MileageText, mileageValue)
        vehicleInfo.Mileage = mileageValue
        vehicleInfo.MileageNegative = (mileageValue < 0)
        vehicleInfo.MileageValid = vehicleInfo.MileageParsed And _
                                   Not vehicleInfo.MileageNegative
    End If

    vehicleInfo.TestAddress = testAddress
    vehicleInfo.TestStartAddress = startAddress
    vehicleInfo.TestEndAddress = endAddress
    ApplyReportTestDates ws, vehicleInfo, testAddress, startAddress, endAddress

    vehicleInfo.SendLocation = vehicleInfo.SendAddress
    vehicleInfo.ProductionLocation = vehicleInfo.ProductionAddress
    vehicleInfo.VinLocation = vehicleInfo.VinAddress
    vehicleInfo.MileageLocation = vehicleInfo.MileageAddress

    Set BuildSlotVehicleInfo = vehicleInfo
End Function

' Check sequence, sample count, missing fields, and duplicate VINs before
' the consumer writes any proofreading results.
Private Sub CheckSlotCompleteness( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByVal filledNumbers As Collection, _
    ByVal vehicles As Collection, _
    ByVal slotIssues As Collection)

    Dim index As Long
    Dim labelIndex As Long
    Dim labelsText As String
    Dim sampleCount As Long
    Dim vehicleInfo As clsReportVehicleInfo
    Dim seenVins As Object
    Dim vinKey As String

    For index = 1 To filledNumbers.Count
        If CLng(filledNumbers(index)) <> index Then
            labelsText = vbNullString
            For labelIndex = 1 To filledNumbers.Count
                labelsText = AppendListText( _
                    labelsText, SlotLabelText(CLng(filledNumbers(labelIndex))))
            Next labelIndex
            slotIssues.Add CreateSlotIntegrityIssue( _
                "MULTI_VEHICLE_SLOT_SEQUENCE_GAP", 2, reportName, labelsText, _
                U("6837,8F66,69FD,4F4D,8DF3,53F7,FF0C,5DF2,963B,65AD,3002") & _
                U("5DF2,586B,69FD,4F4D,FF1A") & labelsText)
            Exit For
        End If
    Next index

    sampleCount = ReadConfiguredSampleCount(ws)
    If sampleCount > 0 Then
        If sampleCount <> filledNumbers.Count Then
            slotIssues.Add CreateSlotIntegrityIssue( _
                "MULTI_VEHICLE_SLOT_COUNT_MISMATCH", 2, reportName, _
                U("5DF2,586B,6837,8F66,6570,003D") & CStr(filledNumbers.Count) & _
                U("FF1B,6837,54C1,6570,91CF,003D") & CStr(sampleCount), _
                U("5DF2,586B,6837,8F66,6570,4E0E,8868,5934,6837,54C1,6570,91CF") & _
                U("4E0D,4E00,81F4,FF0C,5DF2,963B,65AD,3002"))
        End If
    End If

    For Each vehicleInfo In vehicles
        If vehicleInfo.SlotMissingFields <> vbNullString Then
            slotIssues.Add CreateSlotIntegrityIssue( _
                "MULTI_VEHICLE_SLOT_PARTIAL_FILL", 2, _
                reportName & "!" & vehicleInfo.SlotLabel, _
                vehicleInfo.SlotMissingFields, _
                U("8BE5,6837,8F66,53EA,586B,4E86,90E8,5206,5B57,6BB5,FF0C,5DF2,963B") & _
                U("65AD,3002,7F3A,FF1A") & vehicleInfo.SlotMissingFields)
        End If
    Next vehicleInfo

    Set seenVins = CreateObject("Scripting.Dictionary")
    seenVins.CompareMode = vbTextCompare
    For Each vehicleInfo In vehicles
        vinKey = vehicleInfo.Vin
        If vinKey <> vbNullString Then
            If seenVins.Exists(vinKey) Then
                slotIssues.Add CreateSlotIntegrityIssue( _
                    "MULTI_VEHICLE_VIN_DUPLICATE", 2, _
                    reportName & "!" & vehicleInfo.SlotLabel, vehicleInfo.VinRaw, _
                    U("540C,4E00,62A5,544A,5185,4E24,4E2A,6837,8F66,69FD,4F4D,7684") & _
                    U("0056,0049,004E,76F8,540C,FF0C,5DF2,963B,65AD,3002"))
            Else
                seenVins(vinKey) = True
            End If
        End If
    Next vehicleInfo
End Sub

Private Function CreateSlotIntegrityIssue( _
    ByVal code As String, _
    ByVal severity As Long, _
    ByVal locationText As String, _
    ByVal actualText As String, _
    ByVal summaryText As String) As Object

    Dim issue As Object

    Set issue = CreateObject("Scripting.Dictionary")
    issue.CompareMode = vbTextCompare
    issue("Code") = code
    issue("Severity") = severity
    issue("Location") = locationText
    issue("Actual") = actualText
    issue("Summary") = summaryText
    Set CreateSlotIntegrityIssue = issue
End Function

Private Function SlotLabelText(ByVal slotNumber As Long) As String

    If slotNumber < 1 Then Exit Function
    SlotLabelText = CStr(slotNumber) & "#"
End Function

Private Function MultiVehicleSlotCheckType() As String
    MultiVehicleSlotCheckType = U("591A,8F66,62A5,544A,69FD,4F4D")
End Function

Private Function CrossDateConsistencyCheckType() As String
    CrossDateConsistencyCheckType = U("8DE8,62A5,544A,65E5,671F,4E00,81F4,6027")
End Function

Private Function CrossMileagePhysicsCheckType() As String
    CrossMileagePhysicsCheckType = _
        U("8DE8,62A5,544A,65E5,671F,91CC,7A0B,7269,7406,903B,8F91")
End Function

' Issue 05: the record form of a multi-vehicle report is maintained by hand
' (CONTEXT.md「记录单与报告一致性校对」). The skipped comparison must stay
' visible: one non-blocking notice per multi-vehicle report, never silence.
' The label spells the check's full name; the truncated「记录单一致性」is an
' avoid-term in CONTEXT.md (device-expiry entry) and must not appear here.
Private Function RecordVinManualCheckType() As String
    RecordVinManualCheckType = U("8BB0,5F55,4E0E,62A5,544A,4E00,81F4,6027")
End Function

Private Function RecordVinManualNoticeField() As String
    RecordVinManualNoticeField = U("8BB0,5F55,5355,0020,0056,0049,004E")
End Function

Private Function RecordVinManualNoticeText() As String
    RecordVinManualNoticeText = _
        U("591A,8F66,62A5,544A,FF0C,8BB0,5F55,5355,0020,0056,0049,004E,0020,7531,4EBA,5DE5,6838,5BF9")
End Function

Private Function AppendListText( _
    ByVal existingText As String, _
    ByVal itemText As String) As String

    If itemText = vbNullString Then
        AppendListText = existingText
    ElseIf existingText = vbNullString Then
        AppendListText = itemText
    Else
        AppendListText = existingText & U("3001") & itemText
    End If
End Function

Private Function ReadConfiguredSampleCount(ByVal ws As Worksheet) As Long

    Dim searchRange As Range
    Dim currentCell As Range
    Dim anchorCell As Range
    Dim seenAnchors As Object
    Dim anchorKey As String
    Dim candidateCell As Range
    Dim firstColumn As Long
    Dim lastColumn As Long
    Dim columnIndex As Long
    Dim textValue As String
    Dim parsedCount As Long

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    Set seenAnchors = CreateObject("Scripting.Dictionary")
    seenAnchors.CompareMode = vbTextCompare

    For Each currentCell In searchRange.Cells
        Set anchorCell = currentCell
        If currentCell.MergeCells Then Set anchorCell = currentCell.MergeArea.Cells(1, 1)

        anchorKey = anchorCell.Address(False, False)
        If Not seenAnchors.Exists(anchorKey) Then
            seenAnchors.Add anchorKey, True

            If SampleCountLabelMatches(anchorCell) Then
                firstColumn = anchorCell.Column + 1
                If anchorCell.MergeCells Then
                    firstColumn = anchorCell.MergeArea.Column + _
                                  anchorCell.MergeArea.Columns.Count
                End If
                lastColumn = firstColumn + SAMPLE_COUNT_SEARCH_COLUMNS
                If lastColumn > ws.Columns.Count Then lastColumn = ws.Columns.Count

                For columnIndex = firstColumn To lastColumn
                    Set candidateCell = MergedProofCell(ws, anchorCell.Row, columnIndex)
                    If Not candidateCell Is Nothing Then
                        If IsRangeEligibleForReportOutput(ws, candidateCell) Then
                            textValue = SafeProofCellText( _
                                ws, candidateCell.Address(False, False))
                            parsedCount = SampleCountFromText(textValue)
                            If parsedCount > 0 Then
                                ReadConfiguredSampleCount = parsedCount
                                Exit Function
                            End If
                        End If
                    End If
                Next columnIndex
            End If
        End If
    Next currentCell
End Function

Private Function SampleCountLabelMatches(ByVal anchorCell As Range) As Boolean

    Dim valueText As String

    On Error GoTo InvalidCell

    If IsError(anchorCell.Value) Then Exit Function
    valueText = Trim$(CStr(anchorCell.Value2))
    If valueText = vbNullString Then Exit Function
    If InStr(1, valueText, U("6837,54C1,6570,91CF"), vbTextCompare) = 0 Then Exit Function
    If Not IsRangeEligibleForReportOutput(anchorCell.Parent, anchorCell) Then Exit Function

    SampleCountLabelMatches = True
    Exit Function

InvalidCell:
    SampleCountLabelMatches = False
End Function

Private Function SampleCountFromText(ByVal sourceText As String) As Long

    Dim textValue As String
    Dim digitsText As String

    textValue = Trim$(sourceText)
    If textValue = vbNullString Then Exit Function

    If InStr(1, textValue, U("58F9"), vbTextCompare) > 0 Then
        SampleCountFromText = 1
        Exit Function
    End If
    If InStr(1, textValue, U("8D30"), vbTextCompare) > 0 Then
        SampleCountFromText = 2
        Exit Function
    End If
    If InStr(1, textValue, U("53C1"), vbTextCompare) > 0 Then
        SampleCountFromText = 3
        Exit Function
    End If
    If InStr(1, textValue, U("4E24"), vbTextCompare) > 0 Then
        SampleCountFromText = 2
        Exit Function
    End If

    digitsText = Replace(textValue, U("8F86"), vbNullString)
    digitsText = Replace(digitsText, " ", vbNullString)
    digitsText = Replace(digitsText, ChrW$(&H3000), vbNullString)

    If Len(digitsText) = 1 Then
        If digitsText Like "#" Then
            If CLng(digitsText) >= 1 And CLng(digitsText) <= SLOT_MAX_NUMBER Then
                SampleCountFromText = CLng(digitsText)
            End If
        End If
    End If
End Function

' 部分样车试验结束日期不可解析时，设备有效期检查登记的阻断说明
Private Function PartialReportTestEndCalibrationDetail() As String
    PartialReportTestEndCalibrationDetail = _
        U("90E8,5206,6837,8F66,8BD5,9A8C,7ED3,675F,65E5,671F,7F3A,5931") & _
        U("6216,4E0D,53EF,89E3,6790,FF0C,672A,6267,884C,8BBE,5907,6709") & _
        U("6548,671F,81EA,52A8,66F4,65B0,FF0C,8BBE,5907,6821,51C6,6709") & _
        U("6548,671F,4EC5,6309,53EF,89E3,6790,7684,8BD5,9A8C,7ED3,675F") & _
        U("65E5,671F,68C0,67E5,FF0C,5DF2,963B,65AD,6B63,5F0F,51FA,5177") & _
        U("3002")
End Function

' 收集各样车可解析的试验结束日期（按样车顺序去重）；
' 有样车日期不可解析时 allTestDatesValid 返回 False
Private Function CollectReportTestEndsForCalibration( _
    ByVal vehicles As Collection, _
    ByRef allTestDatesValid As Boolean) As Collection

    Dim testEnds As Collection
    Dim vehicleInfo As clsReportVehicleInfo

    Set testEnds = New Collection
    Set CollectReportTestEndsForCalibration = testEnds
    If vehicles Is Nothing Then Exit Function
    If vehicles.Count = 0 Then Exit Function
    allTestDatesValid = True

    For Each vehicleInfo In vehicles
        If Not vehicleInfo.TestValid Then
            allTestDatesValid = False
        Else
            modDeviceExpiryRefresh.AddDistinctTestEndDate testEnds, vehicleInfo.TestEnd
        End If
    Next vehicleInfo
End Function

Private Sub CheckReportDateReasonableness( _
    ByVal vehicles As Collection, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim vehicleInfo As clsReportVehicleInfo

    For Each vehicleInfo In vehicles

        If vehicleInfo.SendAddress <> vbNullString Then
            If Not vehicleInfo.SendValid Then
                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("65E5,671F,5408,7406,6027"), reportName & "!" & vehicleInfo.SendLocation, _
                    vehicleInfo.SendText, 2, _
                    U("9001,6837,65E5,671F,4E3A,7A7A,3001,9519,8BEF,6216,65E0,6CD5,8BC6,522B,3002"), issueLog, issueCount
            Else
                ValidateSingleDate wsResult, outputRow, reportName, reportNumber, _
                    U("9001,6837,65E5,671F"), reportName & "!" & vehicleInfo.SendLocation, _
                    vehicleInfo.SendDate, _
                    issueLog, issueCount
            End If
        End If

        If vehicleInfo.ProductionAddress <> vbNullString Then
            If Not vehicleInfo.ProductionValid Then
                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("65E5,671F,5408,7406,6027"), reportName & "!" & _
                    vehicleInfo.ProductionLocation, _
                    vehicleInfo.ProductionText, 2, _
                    U("751F,4EA7,65E5,671F,4E3A,7A7A,3001,9519,8BEF,6216,65E0,6CD5,8BC6,522B,3002"), issueLog, issueCount
            Else
                ValidateSingleDate wsResult, outputRow, reportName, reportNumber, _
                    U("751F,4EA7,65E5,671F"), reportName & "!" & vehicleInfo.ProductionLocation, _
                    vehicleInfo.ProductionDate, issueLog, issueCount
            End If
        End If

        If vehicleInfo.TestEligible Then
            If Not vehicleInfo.TestValid Then
                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("65E5,671F,5408,7406,6027"), _
                    reportName & "!" & vehicleInfo.TestLocation, vehicleInfo.TestText, 2, _
                    U("68C0,6D4B,65E5,671F,4E3A,7A7A,3001,516C,5F0F,9519,8BEF,6216,65E0,6CD5,4ECE,68C0,6D4B,65F6,95F4,6587,5B57,4E2D,8BC6,522B,3002"), _
                    issueLog, issueCount
            Else
                If vehicleInfo.TestStart > vehicleInfo.TestEnd Then
                    AddProofResult wsResult, outputRow, reportName, reportNumber, _
                        U("65E5,671F,5408,7406,6027"), _
                        reportName & "!" & vehicleInfo.TestLocation, vehicleInfo.TestText, 2, _
                        U("68C0,6D4B,5F00,59CB,65E5,671F,665A,4E8E,7ED3,675F,65E5,671F,3002"), issueLog, issueCount
                End If

                ValidateSingleDate wsResult, outputRow, reportName, reportNumber, _
                    U("68C0,6D4B,5F00,59CB,65E5,671F"), _
                    reportName & "!" & vehicleInfo.TestLocation, vehicleInfo.TestStart, _
                    issueLog, issueCount
                ValidateSingleDate wsResult, outputRow, reportName, reportNumber, _
                    U("68C0,6D4B,7ED3,675F,65E5,671F"), _
                    reportName & "!" & vehicleInfo.TestLocation, vehicleInfo.TestEnd, _
                    issueLog, issueCount
            End If
        End If

        If vehicleInfo.TestValid And vehicleInfo.ProductionValid Then
            If ProductionDateIsAfter( _
                vehicleInfo, vehicleInfo.TestEnd, PROOF_DATE_PRECISION_DAY) Then

                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("65E5,671F,987A,5E8F"), reportName & "!" & vehicleInfo.ProductionLocation, _
                    Format$(vehicleInfo.ProductionDate, "yyyy-mm-dd"), 2, _
                    U("751F,4EA7,65E5,671F,665A,4E8E,68C0,6D4B,65E5,671F,FF0C,8BF7,6838,5BF9,8F66,8F86,751F,4EA7,65E5,671F,6216,8BD5,9A8C,65E5,671F,3002"), _
                    issueLog, issueCount
            End If
        End If

        If vehicleInfo.TestValid And vehicleInfo.SendValid Then
            If vehicleInfo.SendDate > vehicleInfo.TestEnd Then
                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("65E5,671F,987A,5E8F"), reportName & "!" & vehicleInfo.SendLocation, _
                    Format$(vehicleInfo.SendDate, "yyyy-mm-dd"), 2, _
                    U("9001,6837,65E5,671F,665A,4E8E,68C0,6D4B,7ED3,675F,65E5,671F,FF0C,8BF7,6838,5BF9,65E5,671F,987A,5E8F,3002"), _
                    issueLog, issueCount
            End If
        End If

        If vehicleInfo.ProductionValid And vehicleInfo.SendValid Then
            If ProductionDateIsAfter( _
                vehicleInfo, vehicleInfo.SendDate, vehicleInfo.SendPrecision) Then

                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("65E5,671F,987A,5E8F"), reportName & "!" & vehicleInfo.ProductionLocation, _
                    Format$(vehicleInfo.ProductionDate, "yyyy-mm-dd"), 2, _
                    U("751F,4EA7,65E5,671F,665A,4E8E,9001,6837,65E5,671F,3002"), issueLog, issueCount
            End If
        End If
    Next vehicleInfo
End Sub

Private Function ProductionDateIsAfter( _
    ByVal vehicleInfo As clsReportVehicleInfo, _
    ByVal comparedDate As Date, _
    ByVal comparedPrecision As Long) As Boolean

    If vehicleInfo.SlotQualified And _
       vehicleInfo.ProductionPrecision = PROOF_DATE_PRECISION_DAY And _
       comparedPrecision = PROOF_DATE_PRECISION_DAY Then

        ProductionDateIsAfter = (vehicleInfo.ProductionDate > comparedDate)
    Else
        ProductionDateIsAfter = _
            DateSerial(Year(vehicleInfo.ProductionDate), _
                       Month(vehicleInfo.ProductionDate), 1) > _
            DateSerial(Year(comparedDate), Month(comparedDate), 1)
    End If
End Function

Public Function IsReportDateNotFuture(ByVal dateValue As Date) As Boolean
    IsReportDateNotFuture = (dateValue <= Date)
End Function

Private Sub ValidateSingleDate( _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal itemName As String, _
    ByVal locationText As String, _
    ByVal dateValue As Date, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    If Year(dateValue) < PROOF_MIN_YEAR Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("65E5,671F,5408,7406,6027"), locationText, Format$(dateValue, "yyyy-mm-dd"), 1, _
            itemName & U("65E9,4E8E") & " " & CStr(PROOF_MIN_YEAR) & _
            U("5E74,FF0C,8BF7,786E,8BA4,662F,5426,6B63,786E,3002"), issueLog, issueCount
    ElseIf Not IsReportDateNotFuture(dateValue) Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("65E5,671F,5408,7406,6027"), locationText, Format$(dateValue, "yyyy-mm-dd"), 2, _
            itemName & U("4E0D,5F97,665A,4E8E,5F53,524D,65E5,671F,3002"), _
            issueLog, issueCount
    End If
End Sub

Private Sub CheckReportMileageReasonableness( _
    ByVal vehicles As Collection, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim vehicleInfo As clsReportVehicleInfo

    For Each vehicleInfo In vehicles
        CheckVehicleMileageReasonableness vehicleInfo, reportName, reportNumber, _
            wsResult, outputRow, issueLog, issueCount
    Next vehicleInfo
End Sub

Private Sub CheckVehicleMileageReasonableness( _
    ByVal vehicleInfo As clsReportVehicleInfo, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim mileageAddress As String
    Dim mileageLocation As String
    Dim mileageText As String
    Dim mileageValue As Double

    mileageAddress = vehicleInfo.MileageAddress
    mileageLocation = vehicleInfo.MileageLocation

    If mileageAddress = vbNullString Then Exit Sub
    mileageText = vehicleInfo.MileageText

    If mileageText = vbNullString Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 2, _
            U("91CC,7A0B,8868,8BFB,6570,4E3A,7A7A,3002"), issueLog, issueCount
        Exit Sub
    End If

    If InStr(1, mileageText, U("65E0,6CD5,6838,67E5"), vbTextCompare) > 0 Or _
       mileageText = "-" Or mileageText = U("2014,2014") Then

        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 1, _
            U("91CC,7A0B,8868,8BFB,6570,672A,63D0,4F9B,6216,6807,8BB0,4E3A,65E0,6CD5,6838,67E5,FF0C,8BF7,786E,8BA4,62A5,544A,662F,5426,5141,8BB8,3002"), _
            issueLog, issueCount
        Exit Sub
    End If

    If Not vehicleInfo.MileageParsed Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 2, _
            U("91CC,7A0B,8868,8BFB,6570,4E0D,662F,53EF,8BC6,522B,7684,6570,503C,3002"), issueLog, issueCount
        Exit Sub
    End If

    mileageValue = vehicleInfo.Mileage
    If vehicleInfo.MileageNegative Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 2, _
            U("91CC,7A0B,8868,8BFB,6570,4E0D,80FD,4E3A,8D1F,6570,3002"), issueLog, issueCount
    ElseIf mileageValue = 0 Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 1, _
            U("91CC,7A0B,8868,8BFB,6570,4E3A,0030,0020,006B,006D,FF0C,8BF7,786E,8BA4,662F,5426,4E3A,771F,5B9E,8BFB,6570,3002"), issueLog, issueCount
    ElseIf mileageValue > PROOF_MILEAGE_MAX Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 2, _
            U("91CC,7A0B,8868,8BFB,6570,8D85,8FC7,0031,0030,0030,0030,0030,0030,0030,0020,006B,006D,FF0C,660E,663E,5F02,5E38,3002"), issueLog, issueCount
    ElseIf mileageValue > PROOF_MILEAGE_WARN Then
        AddProofResult wsResult, outputRow, reportName, reportNumber, _
            U("91CC,7A0B,5408,7406,6027"), reportName & "!" & mileageLocation, mileageText, 1, _
            U("91CC,7A0B,8868,8BFB,6570,8D85,8FC7,0035,0030,0030,0030,0030,0030,0020,006B,006D,FF0C,8BF7,4EBA,5DE5,786E,8BA4,3002"), issueLog, issueCount
    End If
End Sub


Private Sub CollectCrossReportProofRecord( _
    ByVal vehicles As Collection, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal records As Collection, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim vehicleInfo As clsReportVehicleInfo
    Dim recordItem As Object
    Dim vinAddress As String
    Dim vinLocation As String
    Dim vinRaw As String
    Dim vinNormalized As String

    For Each vehicleInfo In vehicles

        vinAddress = vehicleInfo.VinAddress
        vinLocation = vehicleInfo.VinLocation

        If vinAddress <> vbNullString Then
            vinRaw = vehicleInfo.VinRaw
            vinNormalized = vehicleInfo.Vin

            If vinNormalized = vbNullString Then
                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("8DE8,62A5,544A,0056,0049,004E,68C0,67E5"), _
                    reportName & "!" & vinLocation, vinRaw, 2, _
                    U("0056,0049,004E,4E3A,7A7A,6216,65E0,6CD5,8BC6,522B,FF0C,4E0D,80FD,8FDB,884C,8DE8,62A5,544A,6BD4,8F83,3002"), _
                    issueLog, issueCount
            ElseIf Not IsLikelyVinForProof(vinNormalized) Then
                AddProofResult wsResult, outputRow, reportName, reportNumber, _
                    U("8DE8,62A5,544A,0056,0049,004E,68C0,67E5"), _
                    reportName & "!" & vinLocation, vinRaw, 1, _
                    U("0056,0049,004E,683C,5F0F,4E0D,662F,6709,6548,7684,0031,0036,6216,0031,0037,4F4D,5B57,7B26,FF0C,8BF7,6838,5BF9,3002"), _
                    issueLog, issueCount
            End If
        End If

        ' Keep the existing cross-report record schema at this consumer boundary.
        Set recordItem = CreateObject("Scripting.Dictionary")
        recordItem.CompareMode = vbTextCompare
        recordItem("ReportName") = vehicleInfo.ReportName
        recordItem("ReportNumber") = vehicleInfo.ReportNumber
        recordItem("Vin") = vehicleInfo.Vin
        recordItem("VinRaw") = vehicleInfo.VinRaw
        recordItem("VinAddress") = vehicleInfo.VinAddress
        recordItem("SlotNumber") = vehicleInfo.SlotNumber
        recordItem("SlotLabel") = vehicleInfo.SlotLabel
        recordItem("SendValid") = vehicleInfo.SendValid
        recordItem("SendDate") = CDbl(vehicleInfo.SendDate)
        recordItem("SendPrecision") = vehicleInfo.SendPrecision
        recordItem("ProductionValid") = vehicleInfo.ProductionValid
        recordItem("ProductionDate") = CDbl(vehicleInfo.ProductionDate)
        recordItem("ProductionPrecision") = vehicleInfo.ProductionPrecision
        recordItem("TestValid") = vehicleInfo.TestValid
        recordItem("TestStart") = CDbl(vehicleInfo.TestStart)
        recordItem("TestEnd") = CDbl(vehicleInfo.TestEnd)
        recordItem("MileageValid") = vehicleInfo.MileageValid
        recordItem("Mileage") = vehicleInfo.Mileage
        recordItem("MileageText") = vehicleInfo.MileageText
        records.Add recordItem
    Next vehicleInfo
End Sub

Private Sub CheckCrossReportVinDateMileageReasonableness( _
    ByVal records As Collection, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim vinGroups As Object
    Dim reportItem As Object
    Dim reportGroup As Collection
    Dim vinKey As Variant
    Dim vinSummary As String
    Dim crossBefore As Long
    Dim reportCount As Long

    If records Is Nothing Then Exit Sub

    reportCount = CountDistinctCrossReportReports(records)
    If reportCount < 2 Then
        AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
            U("8DE8,62A5,544A,6570,636E"), SETTINGS_SHEET, CStr(reportCount), 0, _
            U("6709,6548,62A5,544A,4E0D,8DB3,0032,4EFD,FF0C,65E0,9700,8FDB,884C,8DE8,62A5,544A,6BD4,8F83,3002"), _
            issueLog, issueCount
        Exit Sub
    End If

    Set vinGroups = CreateObject("Scripting.Dictionary")
    vinGroups.CompareMode = vbTextCompare

    For Each reportItem In records
        If CStr(reportItem("Vin")) <> vbNullString Then
            If Not vinGroups.Exists(CStr(reportItem("Vin"))) Then
                Set reportGroup = New Collection
                vinGroups.Add CStr(reportItem("Vin")), reportGroup
            End If

            Set reportGroup = vinGroups(CStr(reportItem("Vin")))
            reportGroup.Add reportItem
        End If
    Next reportItem

    ' Different VIN values are allowed in one batch. Comparisons are performed only within each VIN group.

    For Each vinKey In vinGroups.Keys
        Set reportGroup = vinGroups(CStr(vinKey))

        If reportGroup.Count >= 2 Then
            crossBefore = issueCount
            CheckCrossReportProductionAndSendDates CStr(vinKey), reportGroup, _
                wsResult, outputRow, issueLog, issueCount
            CheckCrossReportMileageSequence CStr(vinKey), reportGroup, _
                wsResult, outputRow, issueLog, issueCount

            If issueCount = crossBefore Then
                AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                    U("8DE8,62A5,544A,6821,5BF9,901A,8FC7"), _
                    "VIN=" & CStr(vinKey), _
                    U("62A5,544A,6570") & "=" & CStr(reportGroup.Count), 0, _
                    U("540C,4E00,0056,0049,004E,7684,62A5,544A,65E5,671F,53CA,91CC,7A0B,987A,5E8F,672A,53D1,73B0,5F02,5E38,3002"), _
                    issueLog, issueCount
            End If
        End If
    Next vinKey
End Sub

Private Function CountDistinctCrossReportReports( _
    ByVal records As Collection) As Long

    Dim seen As Object
    Dim reportItem As Object
    Dim reportKey As String

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    For Each reportItem In records
        reportKey = CStr(reportItem("ReportName")) & "|" & _
                    CStr(reportItem("ReportNumber"))
        If Not seen.Exists(reportKey) Then seen.Add reportKey, True
    Next reportItem

    CountDistinctCrossReportReports = seen.Count
End Function

Private Sub CheckCrossReportProductionAndSendDates( _
    ByVal vinText As String, _
    ByVal reportGroup As Collection, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim reportItem As Object
    Dim baseProduction As Date
    Dim baseProductionPrecision As Long
    Dim productionFound As Boolean
    Dim currentProduction As Date
    Dim currentPrecision As Long
    Dim minSendDate As Date
    Dim maxSendDate As Date
    Dim sendFound As Boolean
    Dim currentSend As Date
    Dim productionSummary As String
    Dim sendSummary As String
    Dim productionMismatch As Boolean

    For Each reportItem In reportGroup
        If CBool(reportItem("ProductionValid")) Then
            currentProduction = CDate(CDbl(reportItem("ProductionDate")))
            currentPrecision = CLng(reportItem("ProductionPrecision"))

            If Not productionFound Then
                baseProduction = currentProduction
                baseProductionPrecision = currentPrecision
                productionFound = True
            ElseIf Not DatesRepresentSameProductionDate( _
                baseProduction, baseProductionPrecision, _
                currentProduction, currentPrecision) Then

                productionMismatch = True
            End If

            If productionSummary <> vbNullString Then productionSummary = productionSummary & "; "
            productionSummary = productionSummary & CrossRecordDisplayName(reportItem) & "=" & _
                FormatProofDate(currentProduction, currentPrecision)
        End If

        If CBool(reportItem("SendValid")) Then
            currentSend = CDate(CDbl(reportItem("SendDate")))

            If Not sendFound Then
                minSendDate = currentSend
                maxSendDate = currentSend
                sendFound = True
            Else
                If currentSend < minSendDate Then minSendDate = currentSend
                If currentSend > maxSendDate Then maxSendDate = currentSend
            End If

            If sendSummary <> vbNullString Then sendSummary = sendSummary & "; "
            sendSummary = sendSummary & CrossRecordDisplayName(reportItem) & "=" & _
                Format$(currentSend, "yyyy-mm-dd")
        End If
    Next reportItem

    If productionMismatch Then
        AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
            U("8DE8,62A5,544A,65E5,671F,4E00,81F4,6027"), _
            "VIN=" & vinText, productionSummary, 2, _
            U("540C,4E00,0056,0049,004E,7684,751F,4EA7,65E5,671F,5728,4E0D,540C,62A5,544A,4E2D,4E0D,4E00,81F4,3002"), _
            issueLog, issueCount
    End If

    If sendFound Then
        If DateDiff("d", minSendDate, maxSendDate) > CROSS_SEND_DATE_WARN_DAYS Then
            AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                U("8DE8,62A5,544A,65E5,671F,4E00,81F4,6027"), _
                "VIN=" & vinText, sendSummary, 1, _
                U("540C,4E00,0056,0049,004E,7684,9001,6837,65E5,671F,76F8,5DEE,8D85,8FC7,0037,5929,FF0C,8BF7,6838,5BF9,3002"), _
                issueLog, issueCount
        End If
    End If
End Sub

Private Sub CheckCrossReportMileageSequence( _
    ByVal vinText As String, _
    ByVal reportGroup As Collection, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim sortedRecords() As Object
    Dim reportItem As Object
    Dim tempItem As Object
    Dim validCount As Long
    Dim i As Long
    Dim j As Long
    Dim firstDate As Date
    Dim secondDate As Date
    Dim firstMileage As Double
    Dim secondMileage As Double
    Dim dateDays As Long
    Dim mileageDifference As Double
    Dim minimumIncrease As Double
    Dim mileageRuleName As String
    Dim dailyMileage As Double
    Dim pairSummary As String

    ReDim sortedRecords(1 To reportGroup.Count)

    For Each reportItem In reportGroup
        If CBool(reportItem("TestValid")) Then
            validCount = validCount + 1
            Set sortedRecords(validCount) = reportItem
        End If
    Next reportItem

    If validCount < 2 Then Exit Sub

    For i = 1 To validCount - 1
        For j = i + 1 To validCount
            If CrossRecordSortValue(sortedRecords(j)) < _
               CrossRecordSortValue(sortedRecords(i)) Then

                Set tempItem = sortedRecords(i)
                Set sortedRecords(i) = sortedRecords(j)
                Set sortedRecords(j) = tempItem
            End If
        Next j
    Next i

    For i = 1 To validCount - 1
        If CBool(sortedRecords(i)("MileageValid")) And _
           CBool(sortedRecords(i + 1)("MileageValid")) Then

            firstDate = CDate(CDbl(sortedRecords(i)("TestEnd")))
            secondDate = CDate(CDbl(sortedRecords(i + 1)("TestEnd")))
            firstMileage = CDbl(sortedRecords(i)("Mileage"))
            secondMileage = CDbl(sortedRecords(i + 1)("Mileage"))
            dateDays = DateDiff("d", firstDate, secondDate)
            mileageDifference = secondMileage - firstMileage
            ' The mileage threshold belongs to the test that has just finished,
            ' not to the next test. The next report mileage is the verification point.
            minimumIncrease = GetMinimumMileageIncreaseKm( _
                CStr(sortedRecords(i)("ReportName")))
            mileageRuleName = GetMileageRuleName( _
                CStr(sortedRecords(i)("ReportName")))
            pairSummary = BuildCrossPairSummary(sortedRecords(i), sortedRecords(i + 1))

            ' Hard physical rule: once the test end date moves forward, the
            ' odometer must also move forward. Equal or lower mileage blocks
            ' report generation and is not included in force-exportable mileage reminders.
            If dateDays > 0 And _
               mileageDifference <= MILEAGE_COMPARE_TOLERANCE_KM Then

                AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                    U("8DE8,62A5,544A,65E5,671F,91CC,7A0B,7269,7406,903B,8F91"), _
                    "VIN=" & vinText, pairSummary, 2, _
                    U("540C,4E00,0056,0049,004E,4E0B,FF0C,8BD5,9A8C,7ED3,675F,65E5,671F,589E,52A0,65F6,FF0C,91CC,7A0B,5FC5,987B,540C,6B65,589E,52A0,FF0C,4E0D,5F97,6301,5E73,6216,51CF,5C11,3002,8BE5,9879,4E3A,786C,6027,89C4,5219,FF0C,5FC5,987B,4FEE,6B63,540E,624D,53EF,751F,6210,62A5,544A,3002"), _
                    issueLog, issueCount

            ElseIf minimumIncrease > 0# And _
                   mileageDifference + MILEAGE_COMPARE_TOLERANCE_KM < minimumIncrease Then

                AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                    U("8DE8,62A5,544A,91CC,7A0B"), _
                    "VIN=" & vinText, pairSummary, 1, _
                    mileageRuleName & U("5B8C,6210,540E,81F3,4E0B,4E00,9879,8BD5,9A8C,524D,FF0C,91CC,7A0B,81F3,5C11,589E,52A0") & " " & _
                    Format$(minimumIncrease, "0") & " km" & _
                    U("FF0C,5F53,524D,4EC5,589E,52A0") & " " & Format$(mileageDifference, "0.0") & _
                    " km" & U("FF0C,8BF7,6838,5BF9,3002"), _
                    issueLog, issueCount

            ElseIf dateDays = 0 And _
                   Abs(mileageDifference) > CROSS_SAME_DAY_MILEAGE_WARN Then

                AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                    U("8DE8,62A5,544A,91CC,7A0B"), _
                    "VIN=" & vinText, pairSummary, 1, _
                    U("540C,4E00,5929,4E0D,540C,62A5,544A,7684,91CC,7A0B,5DEE,8D85,8FC7,0033,0030,0030,0020,006B,006D,FF0C,8BF7,6838,5BF9,3002"), _
                    issueLog, issueCount

            ElseIf dateDays > 0 And mileageDifference >= 0 Then
                dailyMileage = mileageDifference / CDbl(dateDays)

                If dailyMileage > CROSS_DAILY_MILEAGE_WARN Then
                    AddProofResult wsResult, outputRow, vbNullString, vbNullString, _
                        U("8DE8,62A5,544A,91CC,7A0B"), _
                        "VIN=" & vinText, pairSummary, 1, _
                        U("76F8,90BB,62A5,544A,5E73,5747,91CC,7A0B,589E,52A0,8D85,8FC7,0031,0035,0030,0030,0020,006B,006D,002F,5929,FF0C,8BF7,6838,5BF9,65E5,671F,6216,91CC,7A0B,3002"), _
                        issueLog, issueCount
                End If
            End If
        End If
    Next i
End Sub

Private Function GetMinimumMileageIncreaseKm( _
    ByVal reportName As String) As Double

    Select Case GetRecordFormCategory(reportName)
        Case "EXHAUST", "ENERGY"
            GetMinimumMileageIncreaseKm = MIN_MILEAGE_INCREASE_NORMAL_KM
        Case "RDE"
            GetMinimumMileageIncreaseKm = MIN_MILEAGE_INCREASE_RDE_KM
        Case "LOW_TEMP"
            GetMinimumMileageIncreaseKm = MIN_MILEAGE_INCREASE_LOW_TEMP_KM
        Case "EVAP", "ORVR"
            GetMinimumMileageIncreaseKm = MIN_MILEAGE_INCREASE_EVAP_ORVR_KM
    End Select
End Function

Private Function GetMileageRuleName( _
    ByVal reportName As String) As String

    Select Case GetRecordFormCategory(reportName)
        Case "EXHAUST", "ENERGY"
            GetMileageRuleName = U("5E38,6E29,8BD5,9A8C")
        Case "RDE"
            GetMileageRuleName = "RDE"
        Case "LOW_TEMP"
            GetMileageRuleName = U("4F4E,6E29,8BD5,9A8C")
        Case "EVAP"
            GetMileageRuleName = U("84B8,53D1,8BD5,9A8C")
        Case "ORVR"
            GetMileageRuleName = U("52A0,6CB9,8BD5,9A8C")
        Case Else
            GetMileageRuleName = reportName
    End Select
End Function

Public Function TryGetReportTestEndForCalibration( _
    ByVal reportWorksheet As Worksheet, _
    ByVal reportName As String, _
    ByRef reportTestEnd As Date) As Boolean

    Dim vehicles As Collection
    Dim slotIssues As Collection
    Dim isSlotLayout As Boolean
    Dim testEndDates As Collection
    Dim allTestDatesValid As Boolean

    If reportWorksheet Is Nothing Then
        Err.Raise vbObjectError + 3410, "TryGetReportTestEndForCalibration", _
            U("6821,51C6,6709,6548,671F,6821,5BF9,9700,8981,62A5,544A,5DE5,4F5C,8868,3002")
    End If

    Set vehicles = CollectReportVehicleSet(reportWorksheet, reportName, _
        vbNullString, isSlotLayout, slotIssues)

    ' 与校对入口同一口径：全部样车日期可解析时取最晚的一个；有样车日期不可解析时
    ' 校对入口会登记阻断，这里同样不给出校准基准日
    Set testEndDates = CollectReportTestEndsForCalibration(vehicles, allTestDatesValid)
    If Not allTestDatesValid Then Exit Function
    If testEndDates.Count = 0 Then Exit Function

    reportTestEnd = modDeviceExpiryRefresh.LatestTestEndDate(testEndDates)
    TryGetReportTestEndForCalibration = True
End Function

Private Function GetReportVinAddress( _
    ByVal ws As Worksheet, _
    ByVal reportName As String) As String

    Dim fixedAddress As String
    Dim candidateAddress As String
    Dim vinText As String
    Dim fixedAddressEligible As Boolean

    Select Case reportName
        Case U("6392,6C14")
            fixedAddress = "G120"
        Case U("0057,004C,0054,0043,6CB9,8017")
            fixedAddress = "Q121"
        Case U("004E,0045,0044,0043,6CB9,8017")
            fixedAddress = "Q106"
        Case "RDE"
            fixedAddress = "G117"
        Case U("4F4E,6E29")
            fixedAddress = "G106"
        Case U("66F2,8F74,7BB1")
            fixedAddress = "G104"
        Case U("84B8,53D1")
            fixedAddress = "G104"
        Case U("8010,4E45")
            fixedAddress = "G134"
        Case U("52A0,6CB9")
            fixedAddress = "G110"
        Case "OBD"
            fixedAddress = "G128"
    End Select

    fixedAddressEligible = _
        IsAddressEligibleForReportOutput(ws, fixedAddress)

    If fixedAddressEligible Then
        vinText = NormalizeVinForProof( _
            SafeProofCellText(ws, fixedAddress))
        If IsLikelyVinForProof(vinText) Then
            GetReportVinAddress = fixedAddress
            Exit Function
        End If
    End If

    candidateAddress = FindProofVinAddress(ws)
    If candidateAddress <> vbNullString Then
        GetReportVinAddress = candidateAddress
    ElseIf fixedAddressEligible Then
        ' The visible output field exists but is blank/invalid, so return it and
        ' allow proofreading to report the visible problem.
        GetReportVinAddress = fixedAddress
    End If
End Function

Private Function FindProofVinAddress(ByVal ws As Worksheet) As String

    Dim searchRange As Range
    Dim labelCell As Range
    Dim candidateCell As Range
    Dim firstColumn As Long
    Dim lastColumn As Long
    Dim columnIndex As Long
    Dim vinText As String

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    For Each labelCell In searchRange.Cells
        If ProofCellContainsText(labelCell, "VIN") Or _
           ProofCellContainsText( _
                labelCell, U("8F66,8F86,8BC6,522B,4EE3,53F7")) Then

            firstColumn = labelCell.Column + 1
            If labelCell.MergeCells Then
                firstColumn = labelCell.MergeArea.Column + _
                              labelCell.MergeArea.Columns.Count
            End If
            lastColumn = firstColumn + 15
            If lastColumn > ws.Columns.Count Then lastColumn = ws.Columns.Count

            For columnIndex = firstColumn To lastColumn
                Set candidateCell = ws.Cells(labelCell.Row, columnIndex)
                If Not Intersect(candidateCell, searchRange) Is Nothing Then
                    If candidateCell.MergeCells Then
                        Set candidateCell = candidateCell.MergeArea.Cells(1, 1)
                    End If

                    vinText = NormalizeVinForProof( _
                        SafeProofCellText( _
                            ws, candidateCell.Address(False, False)))
                    If IsLikelyVinForProof(vinText) Then
                        FindProofVinAddress = _
                            candidateCell.Address(False, False)
                        Exit Function
                    End If
                End If
            Next columnIndex
        End If
    Next labelCell
End Function

Private Function NormalizeVinForProof(ByVal sourceText As String) As String

    Dim normalizedText As String

    normalizedText = UCase$(Trim$(sourceText))
    normalizedText = Replace(normalizedText, " ", vbNullString)
    normalizedText = Replace(normalizedText, vbTab, vbNullString)
    normalizedText = Replace(normalizedText, vbCr, vbNullString)
    normalizedText = Replace(normalizedText, vbLf, vbNullString)
    normalizedText = Replace(normalizedText, "-", vbNullString)
    normalizedText = Replace(normalizedText, U("3000"), vbNullString)
    normalizedText = Replace(normalizedText, U("FF0D"), vbNullString)

    If normalizedText = U("2014,2014") Or _
       normalizedText = "/" Or _
       Left$(normalizedText, 1) = "#" Then

        normalizedText = vbNullString
    End If

    NormalizeVinForProof = normalizedText
End Function

Private Function IsLikelyVinForProof(ByVal vinText As String) As Boolean

    Static regexObject As Object

    If Len(vinText) <> 16 And Len(vinText) <> 17 Then Exit Function

    If regexObject Is Nothing Then
        Set regexObject = CreateObject("VBScript.RegExp")
        regexObject.Global = False
        regexObject.IgnoreCase = True
        regexObject.Pattern = "^[A-HJ-NPR-Z0-9]{16,17}$"
    End If
    IsLikelyVinForProof = regexObject.Test(vinText)
End Function

Private Function DatesRepresentSameProductionDate( _
    ByVal firstDate As Date, _
    ByVal firstPrecision As Long, _
    ByVal secondDate As Date, _
    ByVal secondPrecision As Long) As Boolean

    If Year(firstDate) <> Year(secondDate) Or _
       Month(firstDate) <> Month(secondDate) Then Exit Function

    If firstPrecision >= 3 And secondPrecision >= 3 Then
        DatesRepresentSameProductionDate = (Day(firstDate) = Day(secondDate))
    Else
        DatesRepresentSameProductionDate = True
    End If
End Function

Private Function FormatProofDate( _
    ByVal dateValue As Date, _
    ByVal precisionValue As Long) As String

    If precisionValue >= 3 Then
        FormatProofDate = Format$(dateValue, "yyyy-mm-dd")
    Else
        FormatProofDate = Format$(dateValue, "yyyy-mm")
    End If
End Function

Private Function CrossRecordSortValue(ByVal reportItem As Object) As Double

    Dim sortValue As Double

    sortValue = CDbl(reportItem("TestEnd"))

    If CBool(reportItem("MileageValid")) Then
        sortValue = sortValue + CDbl(reportItem("Mileage")) / 1000000000#
    End If

    CrossRecordSortValue = sortValue
End Function

' Issue 04: cross-report results name each record 报告名!样车序号 when it comes
' from a labeled sample-vehicle slot; legacy single-vehicle records keep the
' plain report name so their wording stays byte-identical.
Private Function CrossRecordDisplayName(ByVal reportItem As Object) As String

    If CStr(reportItem("SlotLabel")) <> vbNullString Then
        CrossRecordDisplayName = CStr(reportItem("ReportName")) & "!" & _
            CStr(reportItem("SlotLabel"))
    Else
        CrossRecordDisplayName = CStr(reportItem("ReportName"))
    End If
End Function

Private Function BuildCrossPairSummary( _
    ByVal firstItem As Object, _
    ByVal secondItem As Object) As String

    BuildCrossPairSummary = _
        CrossRecordDisplayName(firstItem) & "[" & _
        Format$(CDate(CDbl(firstItem("TestEnd"))), "yyyy-mm-dd") & ", " & _
        Format$(CDbl(firstItem("Mileage")), "0.0") & " km] <-> " & _
        CrossRecordDisplayName(secondItem) & "[" & _
        Format$(CDate(CDbl(secondItem("TestEnd"))), "yyyy-mm-dd") & ", " & _
        Format$(CDbl(secondItem("Mileage")), "0.0") & " km]"
End Function

Private Function BuildCrossVinSummary(ByVal vinGroups As Object) As String

    Dim vinKey As Variant
    Dim reportGroup As Collection
    Dim reportItem As Object
    Dim oneVinSummary As String
    Dim resultText As String

    For Each vinKey In vinGroups.Keys
        Set reportGroup = vinGroups(CStr(vinKey))
        oneVinSummary = CStr(vinKey) & ": "

        For Each reportItem In reportGroup
            If Right$(oneVinSummary, 2) <> ": " Then oneVinSummary = oneVinSummary & ", "
            oneVinSummary = oneVinSummary & CStr(reportItem("ReportName"))
        Next reportItem

        If resultText <> vbNullString Then resultText = resultText & "; "
        resultText = resultText & oneVinSummary
    Next vinKey

    BuildCrossVinSummary = resultText
End Function

Private Sub CheckReportVisualObstruction( _
    ByVal wb As Workbook, _
    ByVal reportName As String, _
    ByVal reportNumber As String, _
    ByVal wsResult As Worksheet, _
    ByRef outputRow As Long, _
    ByRef issueLog As String, _
    ByRef issueCount As Long)

    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim printRange As Range
    Dim targetCell As Range
    Dim displayArea As Range
    Dim displayText As String
    Dim coveringShapeName As String
    Dim foundCount As Long
    Dim shapeBounds As Variant
    Dim shapeNames As Variant
    Dim shapeCount As Long
    Dim hiddenCache As Object

    Set ws = wb.Worksheets(reportName)

    Set printRange = GetEffectiveReportOutputRange(ws)
    If printRange Is Nothing Then Exit Sub

    On Error Resume Next
    Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    If Not formulaCells Is Nothing Then
        Set formulaCells = Intersect(formulaCells, printRange)
    End If
    On Error GoTo 0

    If formulaCells Is Nothing Then Exit Sub

    ' Cache blocking-shape bounds once per sheet; the loop then does pure
    ' in-memory comparisons instead of repeated Shape COM property reads.
    BuildBlockingShapeCache ws, shapeBounds, shapeNames, shapeCount

    ' PERF: hidden row and column states cannot change while the loop runs,
    ' so each row and column is queried from Excel at most once per sheet.
    Set hiddenCache = CreateObject("Scripting.Dictionary")

    For Each targetCell In formulaCells.Cells
        If foundCount >= PROOF_VISUAL_LIMIT Then
            AddProofResult wsResult, outputRow, reportName, reportNumber, _
                U("53C2,6570,663E,793A"), reportName, vbNullString, 1, _
                U("7591,4F3C,663E,793A,5F02,5E38,8D85,8FC7,68C0,67E5,4E0A,9650,FF0C,4EC5,5217,51FA,524D") & " " & _
                CStr(PROOF_VISUAL_LIMIT) & U("9879,FF0C,8BF7,4EBA,5DE5,6D4F,89C8,6574,4EFD,62A5,544A,3002"), _
                issueLog, issueCount
            Exit For
        End If

        ' PERF: an unmerged cell is its own display area, so the MergeArea
        ' object and the two address strings are only built when the cell is
        ' actually part of a merge. The accepted cells are the same as before.
        If targetCell.MergeCells Then
            Set displayArea = targetCell.MergeArea
            If targetCell.Address <> displayArea.Cells(1, 1).Address Then GoTo NextCell
        Else
            Set displayArea = targetCell
        End If

        ' Hidden rows/columns must be excluded before evaluating either the
        ' formula result or its displayed text. Otherwise a hidden error would
        ' still be reported by this visual-obstruction pass.
        If AreaHasHiddenRowsOrColumnsCached(displayArea, hiddenCache) Then GoTo NextCell

        If IsError(targetCell.Value) Then
            AddProofResult wsResult, outputRow, reportName, reportNumber, _
                U("516C,5F0F,9519,8BEF"), reportName & "!" & displayArea.Address(False, False), _
                CStr(targetCell.Text), 2, _
                U("62A5,544A,533A,57DF,5185,5B58,5728,516C,5F0F,9519,8BEF,FF0C,5FC5,987B,4FEE,516C,5F0F,6216,6570,636E,6E90,540E,518D,751F,6210,3002"), _
                issueLog, issueCount
            foundCount = foundCount + 1
            GoTo NextCell
        End If

        displayText = Trim$(CStr(targetCell.Text))
        If displayText = vbNullString Then GoTo NextCell

        coveringShapeName = FindCoveringShapeNameCached( _
            displayArea, shapeBounds, shapeNames, shapeCount)

        If coveringShapeName <> vbNullString Then
            AddProofResult wsResult, outputRow, reportName, reportNumber, _
                U("53C2,6570,663E,793A"), reportName & "!" & displayArea.Address(False, False), _
                Left$(displayText, 100) & " / " & U("53C2,6570,88AB,5BF9,8C61,906E,6321,FF0C,8986,76D6,5BF9,8C61,FF1A") & coveringShapeName, 2, _
                U("53C2,6570,88AB,56FE,7247,3001,6587,672C,6846,3001,7EBF,6761,6216,5176,4ED6,5BF9,8C61,8986,76D6,FF0C,8BF7,79FB,52A8,6216,8C03,6574,5BF9,8C61,4F4D,7F6E,3002"), _
                issueLog, issueCount
            foundCount = foundCount + 1
        ElseIf InStr(1, displayText, "###", vbBinaryCompare) > 0 Then
            AddProofResult wsResult, outputRow, reportName, reportNumber, _
                U("53C2,6570,663E,793A"), reportName & "!" & displayArea.Address(False, False), _
                displayText, 2, _
                U("5355,5143,683C,663E,793A,4E3A,0023,0023,0023,FF0C,901A,5E38,7531,5217,5BBD,4E0D,8DB3,6216,8D1F,65E5,671F,65F6,95F4,5F15,8D77,3002"), _
                issueLog, issueCount
            foundCount = foundCount + 1
        ElseIf FormulaTextMatchesFill(targetCell) Then
            AddProofResult wsResult, outputRow, reportName, reportNumber, _
                U("53C2,6570,663E,793A"), reportName & "!" & displayArea.Address(False, False), _
                Left$(displayText, 120), 1, _
                U("6587,5B57,989C,8272,4E0E,5355,5143,683C,5E95,8272,76F8,540C,FF0C,5185,5BB9,53EF,80FD,88AB,9690,85CF,3002"), _
                issueLog, issueCount
            foundCount = foundCount + 1
        ElseIf IsFormulaTextLikelyClipped(targetCell, displayText, displayArea) Then
            AddProofResult wsResult, outputRow, reportName, reportNumber, _
                U("53C2,6570,663E,793A"), reportName & "!" & displayArea.Address(False, False), _
                Left$(displayText, 120), 1, _
                U("516C,5F0F,7ED3,679C,53EF,80FD,8D85,51FA,5F53,524D,5355,5143,683C,663E,793A,533A,57DF,FF0C,5EFA,8BAE,68C0,67E5,5217,5BBD,3001,884C,9AD8,6216,6362,884C,8BBE,7F6E,3002"), _
                issueLog, issueCount
            foundCount = foundCount + 1
        End If

NextCell:
        Set displayArea = Nothing
    Next targetCell
End Sub

Private Sub GetReportProofAddresses( _
    ByVal ws As Worksheet, _
    ByVal reportName As String, _
    ByRef sendAddress As String, _
    ByRef productionAddress As String, _
    ByRef testAddress As String, _
    ByRef mileageAddress As String, _
    ByRef startAddress As String, _
    ByRef endAddress As String)

    sendAddress = vbNullString
    productionAddress = vbNullString
    testAddress = vbNullString
    mileageAddress = vbNullString
    startAddress = vbNullString
    endAddress = vbNullString

    ' Fixed addresses remain the fast path for existing templates. V71 then
    ' validates them and falls back to printed labels/content if rows shifted.
    Select Case reportName
        Case U("6392,6C14")
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C116": mileageAddress = "S124"
        Case U("0057,004C,0054,0043,6CB9,8017")
            sendAddress = "R66": productionAddress = "R68"
            testAddress = "C116": mileageAddress = "Q133"
        Case U("004E,0045,0044,0043,6CB9,8017")
            sendAddress = "R66": productionAddress = "R68"
            testAddress = "B101": mileageAddress = "Q112"
        Case "RDE"
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C113": mileageAddress = "S121"
        Case U("4F4E,6E29")
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C102": mileageAddress = "S110"
        Case U("66F2,8F74,7BB1")
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C100": mileageAddress = "S108"
        Case U("84B8,53D1")
            sendAddress = "R66": productionAddress = "R68"
            testAddress = "C100": mileageAddress = "S108"
        Case U("8010,4E45")
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C125": mileageAddress = "S138"
            startAddress = "AD122": endAddress = "AD123"
        Case U("52A0,6CB9")
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C106": mileageAddress = "S114"
        Case "OBD"
            sendAddress = "R65": productionAddress = "R67"
            testAddress = "C120": mileageAddress = "S132"
    End Select

    ResolveReportProofAddresses ws, sendAddress, productionAddress, _
        testAddress, mileageAddress, startAddress, endAddress

    ' Final scope filter: a proof address outside the effective Page Layout
    ' output area, or in a hidden row/column, is not part of the report.
    KeepProofAddressOnlyWhenOutputVisible ws, sendAddress
    KeepProofAddressOnlyWhenOutputVisible ws, productionAddress
    KeepProofAddressOnlyWhenOutputVisible ws, testAddress
    KeepProofAddressOnlyWhenOutputVisible ws, mileageAddress
    KeepProofAddressOnlyWhenOutputVisible ws, startAddress
    KeepProofAddressOnlyWhenOutputVisible ws, endAddress
End Sub

Private Sub ResolveReportProofAddresses( _
    ByVal ws As Worksheet, _
    ByRef sendAddress As String, _
    ByRef productionAddress As String, _
    ByRef testAddress As String, _
    ByRef mileageAddress As String, _
    ByRef startAddress As String, _
    ByRef endAddress As String)

    Dim candidateAddress As String
    Dim parsedDate As Date
    Dim precisionValue As Long
    Dim startValid As Boolean
    Dim endValid As Boolean

    If Not ReadDateFromAddress(ws, sendAddress, parsedDate, precisionValue) Then
        candidateAddress = FindProofDateAddressByLabel( _
            ws, U("9001,6837,65E5,671F"))
        If candidateAddress <> vbNullString Then sendAddress = candidateAddress
    End If

    If Not ReadDateFromAddress(ws, productionAddress, parsedDate, precisionValue) Then
        candidateAddress = FindProofDateAddressByLabel( _
            ws, U("751F,4EA7,65E5,671F"))
        If candidateAddress <> vbNullString Then productionAddress = candidateAddress
    End If

    If startAddress <> vbNullString And endAddress <> vbNullString Then
        startValid = ReadDateFromAddress( _
            ws, startAddress, parsedDate, precisionValue)
        endValid = ReadDateFromAddress( _
            ws, endAddress, parsedDate, precisionValue)
    End If

    If Not (startValid And endValid) Then
        If Not IsProofTestAddressValid(ws, testAddress) Then
            candidateAddress = FindProofTestDateAddress(ws)
            If candidateAddress <> vbNullString Then
                testAddress = candidateAddress
                startAddress = vbNullString
                endAddress = vbNullString
            End If
        End If
    End If

    If Not IsProofMileageAddressValid(ws, mileageAddress) Then
        candidateAddress = FindProofMileageAddress(ws)
        If candidateAddress <> vbNullString Then mileageAddress = candidateAddress
    End If
End Sub

Private Function FindProofDateAddressByLabel( _
    ByVal ws As Worksheet, _
    ByVal labelText As String) As String

    Dim labelCell As Range
    Dim searchRange As Range
    Dim candidateCell As Range
    Dim candidateDate As Date
    Dim precisionValue As Long
    Dim firstColumn As Long
    Dim lastColumn As Long
    Dim columnIndex As Long

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    For Each labelCell In searchRange.Cells
        If ProofCellContainsText(labelCell, labelText) Then
            firstColumn = labelCell.Column + 1
            If labelCell.MergeCells Then
                firstColumn = labelCell.MergeArea.Column + _
                              labelCell.MergeArea.Columns.Count
            End If
            lastColumn = firstColumn + 15
            If lastColumn > ws.Columns.Count Then lastColumn = ws.Columns.Count

            For columnIndex = firstColumn To lastColumn
                Set candidateCell = ws.Cells(labelCell.Row, columnIndex)
                If Not Intersect(candidateCell, searchRange) Is Nothing Then
                    If candidateCell.MergeCells Then
                        Set candidateCell = candidateCell.MergeArea.Cells(1, 1)
                    End If

                    If IsRangeEligibleForReportOutput(ws, candidateCell) Then
                        If Not IsError(candidateCell.Value) Then
                            If TryParseDateValue(candidateCell.Value, _
                            candidateDate, precisionValue) Or _
                           TryParseDateValue(candidateCell.Text, _
                            candidateDate, precisionValue) Then

                            FindProofDateAddressByLabel = _
                                candidateCell.Address(False, False)
                                Exit Function
                            End If
                        End If
                    End If
                End If
            Next columnIndex
        End If
    Next labelCell
End Function

Private Function FindProofTestDateAddress( _
    ByVal ws As Worksheet) As String

    Dim searchRange As Range
    Dim currentCell As Range
    Dim targetCell As Range
    Dim dateItems As Collection
    Dim cellText As String

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    For Each currentCell In searchRange.Cells
        Set targetCell = currentCell
        If currentCell.MergeCells Then
            Set targetCell = currentCell.MergeArea.Cells(1, 1)
        End If

        cellText = SafeProofCellText( _
            ws, targetCell.Address(False, False))
        If InStr(1, cellText, U("68C0,6D4B,4E8E"), vbTextCompare) > 0 Then
            Set dateItems = ExtractDatesFromText(cellText)
            If dateItems.Count > 0 Then
                FindProofTestDateAddress = _
                    targetCell.Address(False, False)
                Exit Function
            End If
        End If
    Next currentCell
End Function

Private Function FindProofMileageAddress( _
    ByVal ws As Worksheet) As String

    Dim searchRange As Range
    Dim labelCell As Range
    Dim candidateCell As Range
    Dim firstColumn As Long
    Dim lastColumn As Long
    Dim columnIndex As Long
    Dim mileageValue As Double
    Dim mileageText As String

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    For Each labelCell In searchRange.Cells
        If ProofCellContainsText( _
            labelCell, U("91CC,7A0B,8868,8BFB,6570")) Then

            firstColumn = labelCell.Column + 1
            If labelCell.MergeCells Then
                firstColumn = labelCell.MergeArea.Column + _
                              labelCell.MergeArea.Columns.Count
            End If
            lastColumn = firstColumn + 15
            If lastColumn > ws.Columns.Count Then lastColumn = ws.Columns.Count

            For columnIndex = firstColumn To lastColumn
                Set candidateCell = ws.Cells(labelCell.Row, columnIndex)
                If Not Intersect(candidateCell, searchRange) Is Nothing Then
                    If candidateCell.MergeCells Then
                        Set candidateCell = candidateCell.MergeArea.Cells(1, 1)
                    End If

                    mileageText = SafeProofCellText( _
                        ws, candidateCell.Address(False, False))
                    If TryParseNumber(mileageText, mileageValue) Then
                        FindProofMileageAddress = _
                            candidateCell.Address(False, False)
                        Exit Function
                    End If
                End If
            Next columnIndex
        End If
    Next labelCell
End Function

Private Function IsProofTestAddressValid( _
    ByVal ws As Worksheet, _
    ByVal testAddress As String) As Boolean

    Dim dateItems As Collection
    Dim testText As String
    Dim parsedDate As Date
    Dim precisionValue As Long

    If testAddress = vbNullString Then Exit Function

    testText = SafeProofCellText(ws, testAddress)
    Set dateItems = ExtractDatesFromText(testText)
    If dateItems.Count > 0 Then
        IsProofTestAddressValid = True
    Else
        IsProofTestAddressValid = ReadDateFromAddress( _
            ws, testAddress, parsedDate, precisionValue)
    End If
End Function

Private Function IsProofMileageAddressValid( _
    ByVal ws As Worksheet, _
    ByVal mileageAddress As String) As Boolean

    Dim mileageValue As Double
    Dim mileageText As String

    If mileageAddress = vbNullString Then Exit Function

    mileageText = SafeProofCellText(ws, mileageAddress)
    IsProofMileageAddressValid = _
        TryParseNumber(mileageText, mileageValue)
End Function

Private Function ProofCellContainsText( _
    ByVal targetCell As Range, _
    ByVal searchText As String) As Boolean

    Dim checkCell As Range
    Dim valueText As String

    On Error GoTo InvalidCell

    Set checkCell = targetCell
    If targetCell.MergeCells Then
        Set checkCell = targetCell.MergeArea.Cells(1, 1)
    End If

    If Not IsRangeEligibleForReportOutput(checkCell.Parent, checkCell) Then _
        Exit Function
    If IsError(checkCell.Value) Then Exit Function

    valueText = Trim$(CStr(checkCell.Value2))
    ProofCellContainsText = _
        InStr(1, valueText, searchText, vbTextCompare) > 0
    Exit Function

InvalidCell:
    ProofCellContainsText = False
End Function

Private Function ReadDateFromAddress( _
    ByVal ws As Worksheet, _
    ByVal cellAddress As String, _
    ByRef parsedDate As Date, _
    ByRef datePrecision As Long) As Boolean

    Dim targetCell As Range

    If cellAddress = vbNullString Then Exit Function

    On Error GoTo InvalidValue

    Set targetCell = ws.Range(cellAddress)
    If Not IsRangeEligibleForReportOutput(ws, targetCell) Then Exit Function
    If IsError(targetCell.Value) Then Exit Function

    ReadDateFromAddress = TryParseDateValue( _
        targetCell.Value, parsedDate, datePrecision)

    If Not ReadDateFromAddress Then
        ReadDateFromAddress = TryParseDateValue( _
            targetCell.Text, parsedDate, datePrecision)
    End If
    Exit Function

InvalidValue:
    ReadDateFromAddress = False
End Function

Private Function TryParseDateValue( _
    ByVal sourceValue As Variant, _
    ByRef parsedDate As Date, _
    ByRef datePrecision As Long) As Boolean

    Dim sourceText As String
    Dim datesFound As Collection

    On Error GoTo InvalidDate

    If IsError(sourceValue) Or IsEmpty(sourceValue) Then Exit Function

    If IsDate(sourceValue) Then
        parsedDate = CDate(sourceValue)
        datePrecision = PROOF_DATE_PRECISION_DAY
        TryParseDateValue = True
        Exit Function
    End If

    If IsNumeric(sourceValue) Then
        If CDbl(sourceValue) > 1 And CDbl(sourceValue) < 100000 Then
            parsedDate = CDate(CDbl(sourceValue))
            datePrecision = PROOF_DATE_PRECISION_DAY
            TryParseDateValue = True
            Exit Function
        End If
    End If

    sourceText = Trim$(CStr(sourceValue))
    If sourceText = vbNullString Then Exit Function

    Set datesFound = ExtractDatesFromText(sourceText)
    If datesFound.Count > 0 Then
        ' 取第一个匹配：本函数服务报告日期链路（ReadDateFromAddress →
        ' TryGetReportTestEndForCalibration 取校准基准日），同一格里出现多个日期时
        ' 以最先出现的为准。有效期入口 ClassifyCalibrationExpiryText 取最后一个，
        ' 两条链路口径不同是有意保留的（2026-09-18 审查裁定），不要顺手「统一」。
        parsedDate = CDate(datesFound(1))
        datePrecision = PROOF_DATE_PRECISION_DAY
        TryParseDateValue = True
        Exit Function
    End If

    If TryParseYearMonth(sourceText, parsedDate) Then
        datePrecision = PROOF_DATE_PRECISION_MONTH
        TryParseDateValue = True
    End If
    Exit Function

InvalidDate:
    TryParseDateValue = False
End Function

' 日期形态必须是独立词元（2026-09-19 收尾，议题 03）：删除 LooksLikeYearPrefixedDateText
' 时，「日期形态要锚定」这条约束被一起删掉了，非锚定的正则于是从标准号、设备编号里
' 切出一段当日期——"GB18352.6-2016" 切出 8352.6-20（年份越窗，误报「年份超出判定窗」）、
' "SN-2024-12-3456" 切出 2024-12-34（日非法，误报「整体无法解析为日期」），
' "SN-2026-05-01" 切出的 2026-05-01 更会被当成有效期接受、静默参与校准判断。
' 2026-09-20 审查修复（议题 02）：上一轮只补了第 2 句，第 2 句没有右侧对应物——
' 镜像的「日期形态 + 分隔符 + 标识符」没有被挡住，"2026-05-01-GS"（正是 CONTEXT.md
' 「RDE 试验设备前缀规则」记载的「主机编号-部件代码」形状）仍被静默接受为有效期，
' 取到切出来的 2026-05-01 去判过期。
' 判定分四句，问的都是「这段形态是不是独立词元」：
'   1. 紧邻形态左侧的字符不得是 ASCII 字母或数字——挡住 "GB18352.6-2016"（左邻 "B"、
'      更左还有数字）与 "SN-2024-12-3456"（左邻 "-"、再左是字母）；
'   2. 形态左侧若是分隔符、而分隔符左边又是 ASCII 字母，就是「标识符 + 分隔符 + 日期
'      形态」的尾巴（SN-2026-05-01），同样不是日期值；
'   3. 紧邻形态右侧的字符不得是 ASCII 字母；数字通常也不得紧邻，只有以「日」收尾的
'      中文完整日期允许直接接时刻（2026年8月19日8:00）；
'   4. 形态右侧若是分隔符、而分隔符右边又是 ASCII 字母，就是「日期形态 + 分隔符 +
'      标识符」的头（2026-05-01-GS），同样不是日期值——与第 2 句镜像。
' 第 2、4 句只看紧邻的一个分隔符与它外侧的一位字符，不做整串锚定。
' 刻意不做整串锚定：那样会把「有效期至2026-08-19」这类中文前缀后的真日期、
' 「2026-08-19-2029-08-18」这类连字符连接的两个日期一起变成静默跳过——修误报不能
' 换来漏检。中文前缀、数字尾巴与空格分隔的多日期因此照旧成立。
Private Function DateShapeIsStandalone( _
    ByVal sourceText As String, _
    ByVal matchItem As Object) As Boolean

    Dim beforeIndex As Long
    Dim afterIndex As Long

    ' matchItem.FirstIndex 是 0 基；1 基下标 FirstIndex 恰好是形态左侧那一格。
    beforeIndex = matchItem.FirstIndex
    If beforeIndex >= 1 Then
        If Mid$(sourceText, beforeIndex, 1) Like "[0-9A-Za-z]" Then Exit Function
        If Mid$(sourceText, beforeIndex, 1) Like "[-/.]" And beforeIndex >= 2 Then
            If Mid$(sourceText, beforeIndex - 1, 1) Like "[A-Za-z]" Then Exit Function
        End If
    End If

    afterIndex = matchItem.FirstIndex + matchItem.Length + 1
    If afterIndex <= Len(sourceText) Then
        If Mid$(sourceText, afterIndex, 1) Like "[A-Za-z]" Then Exit Function
        If Mid$(sourceText, afterIndex, 1) Like "[0-9]" And _
           Not DateShapeIsFollowedByTime(sourceText, matchItem, afterIndex) Then Exit Function
        If Mid$(sourceText, afterIndex, 1) Like "[-/.]" And _
           afterIndex + 1 <= Len(sourceText) Then
            If Mid$(sourceText, afterIndex + 1, 1) Like "[A-Za-z]" Then Exit Function
        End If
    End If

    DateShapeIsStandalone = True
End Function

Private Function DateShapeIsFollowedByTime( _
    ByVal sourceText As String, _
    ByVal matchItem As Object, _
    ByVal afterIndex As Long) As Boolean

    Dim trailingText As String

    If Right$(CStr(matchItem.Value), 1) <> U("65E5") Then Exit Function
    trailingText = Mid$(sourceText, afterIndex)
    DateShapeIsFollowedByTime = _
        trailingText Like "#:##*" Or _
        trailingText Like "##:##*" Or _
        trailingText Like ("#" & U("FF1A") & "##*") Or _
        trailingText Like ("##" & U("FF1A") & "##*")
End Function

' 日期抽取入口：具备必要形态的正则各自对整串执行，命中按原文起始位置升序返回。
' 2026-09-20 审查修复（议题 01）：此前只有中文正则一个都没组出合法日期时才跑 ISO 正则，
' 同一格里中英混写时 ISO 那些日期根本不进候选集合，「有效期取最后一个」因此失真——
' 2026年8月19日-2029-08-18 会按 2026-08-19 判定，一台实际有效到 2029-08-18 的设备
' 被报成「检测时设备已过期」，阻断正式出具并按过期设备发起一次计量系统查询与写回。
' 本函数只回答「原文里哪些位置在写日期、各代表哪一天」；「取第一个」（报告日期链路
' TryParseDateValue）还是「取最后一个」（有效期入口 ClassifyCalibrationExpiryText）
' 由调用方按各自链路决定，不受写法影响，也不由两条正则的执行先后决定。
' shapeMatched（2026-09-19 第四轮审查修复，可选出参）：文本是否命中过「完整日期形态」，
' 与是否真的取到合法日期无关。调用方据此区分「压根不是在写日期」（无形态）与
' 「在写日期但月/日非法」（有形态、无结果，如 2026-13-45、2026年13月45日）。
' 只在命中时置 True、从不置回 False，便于调用方跨多个解析器累积同一个标志；
' 置位时机不受本轮修复影响：独立词元即置位，与它是否组出合法日期无关。
Private Function ExtractDatesFromText( _
    ByVal sourceText As String, _
    Optional ByRef shapeMatched As Boolean) As Collection

    Dim results As New Collection
    Dim candidates As New Collection
    Dim orderedCandidates As Collection
    Dim candidate As Variant
    Dim candidateDate As Date
    Static regexCn As Object
    Static regexIso As Object

    If regexCn Is Nothing Then
        Set regexCn = CreateObject("VBScript.RegExp")
        regexCn.Global = True
        regexCn.IgnoreCase = True
        regexCn.Pattern = "([0-9]{4})[ ]*" & U("5E74") & _
                          "[ ]*([0-9]{1,2})[ ]*" & U("6708") & _
                          "[ ]*([0-9]{1,2})[ ]*" & U("65E5")
    End If

    If regexIso Is Nothing Then
        Set regexIso = CreateObject("VBScript.RegExp")
        regexIso.Global = True
        regexIso.IgnoreCase = True
        regexIso.Pattern = "([0-9]{4})[-/.]([0-9]{1,2})[-/.]([0-9]{1,2})"
    End If

    If TextMayContainChineseDateShape(sourceText) Then _
        CollectDateCandidates sourceText, regexCn, candidates, shapeMatched
    If TextMayContainIsoDateShape(sourceText) Then _
        CollectDateCandidates sourceText, regexIso, candidates, shapeMatched
    Set orderedCandidates = OrderAndFilterDateCandidates(candidates)

    For Each candidate In orderedCandidates
        candidateDate = CDate(candidate(DATE_CANDIDATE_VALUE_INDEX))
        results.Add candidateDate
    Next candidate

    Set ExtractDatesFromText = results
End Function

' 先用必要条件挡掉不可能命中的正则执行。混写文本会同时通过两道闸门，候选仍完整合并；
' 普通文本、纯中文日期与纯 ISO 日期只运行实际可能命中的那一套正则。
Private Function TextMayContainChineseDateShape( _
    ByVal sourceText As String) As Boolean

    TextMayContainChineseDateShape = _
        sourceText Like "*####*" And _
        InStr(1, sourceText, U("5E74"), vbBinaryCompare) > 0 And _
        InStr(1, sourceText, U("6708"), vbBinaryCompare) > 0 And _
        InStr(1, sourceText, U("65E5"), vbBinaryCompare) > 0
End Function

Private Function TextMayContainIsoDateShape( _
    ByVal sourceText As String) As Boolean

    Dim characterIndex As Long

    For characterIndex = 1 To Len(sourceText) - 5
        If Mid$(sourceText, characterIndex, 4) Like "####" Then
            If Mid$(sourceText, characterIndex + 4, 1) Like "[-/.]" And _
               Mid$(sourceText, characterIndex + 5, 1) Like "[0-9]" Then

                TextMayContainIsoDateShape = True
                Exit Function
            End If
        End If
    Next characterIndex
End Function

' 收进一套正则的命中：只有独立词元才算「在写日期」，标准号、设备编号里的数字段不得置
' shapeMatched，否则它们会以「解析失败」或「年份越窗」的名义出提示行（议题 03）。
' 词元独立但月/日非法的命中仍然置位，只是不产出日期。
' 候选项是 (起始下标, 跨度长度, 日期) 三元组，供排序与重叠取舍使用。
Private Sub CollectDateCandidates( _
    ByVal sourceText As String, _
    ByVal regexObject As Object, _
    ByVal candidates As Collection, _
    ByRef shapeMatched As Boolean)

    Dim matches As Object
    Dim matchItem As Object
    Dim candidateDate As Date
    Dim yearValue As Long
    Dim monthValue As Long
    Dim dayValue As Long

    Set matches = regexObject.Execute(sourceText)
    For Each matchItem In matches
        If DateShapeIsStandalone(sourceText, matchItem) Then
            shapeMatched = True
            yearValue = CLng(matchItem.SubMatches(0))
            monthValue = CLng(matchItem.SubMatches(1))
            dayValue = CLng(matchItem.SubMatches(2))
            If TryBuildValidDate(yearValue, monthValue, dayValue, candidateDate) Then
                candidates.Add Array(matchItem.FirstIndex, matchItem.Length, candidateDate)
            End If
        End If
    Next matchItem
End Sub

' 候选按原文起始下标升序排列（插入排序，同下标保持先收进来的在前），再丢掉与已保留
' 命中跨度重叠的后来者——跨两套正则出现重叠时保留起始位置靠前的那一个。
' 当前两套形态互不相交（中文形态要求「年月日」、ISO 形态要求分隔符），这条取舍是
' 防御性约定：写进实现是为了让排序结果在任何输入下都确定，不是因为它现在可复现。
' 候选三元组的布局见 CollectDateCandidates 的注释；此处按名拆开再比较，
' 免得读的人要靠位置记住哪个下标是什么。
Private Function OrderAndFilterDateCandidates( _
    ByVal candidates As Collection) As Collection

    Dim ordered As New Collection
    Dim result As New Collection
    Dim candidate As Variant
    Dim orderedItem As Variant
    Dim insertAt As Long
    Dim index As Long
    Dim candidateStart As Long
    Dim candidateSpan As Long
    Dim keptEnd As Long

    For Each candidate In candidates
        candidateStart = candidate(DATE_CANDIDATE_START_INDEX)
        insertAt = ordered.Count + 1
        For index = 1 To ordered.Count
            orderedItem = ordered(index)
            If orderedItem(DATE_CANDIDATE_START_INDEX) > candidateStart Then
                insertAt = index
                Exit For
            End If
        Next index
        If insertAt > ordered.Count Then
            ordered.Add candidate
        Else
            ordered.Add candidate, Before:=insertAt
        End If
    Next candidate

    keptEnd = 0
    For Each candidate In ordered
        candidateStart = candidate(DATE_CANDIDATE_START_INDEX)
        candidateSpan = candidate(DATE_CANDIDATE_SPAN_INDEX)
        If candidateStart >= keptEnd Then
            result.Add candidate
            keptEnd = candidateStart + candidateSpan
        End If
    Next candidate

    Set OrderAndFilterDateCandidates = result
End Function

' 只有真能组成合法日期的命中才产出日期：DateSerial 会把 2026-13-45 静默进位成
' 2027-02-14，回读校验挡下这种进位。非法日期因此不产出候选，但仍已置 shapeMatched，
' 调用方据此把这一类填报告成「解析失败」而不是「压根不是在写日期」。
Private Function TryBuildValidDate( _
    ByVal yearValue As Long, _
    ByVal monthValue As Long, _
    ByVal dayValue As Long, _
    ByRef candidateDate As Date) As Boolean

    On Error GoTo InvalidDate
    candidateDate = DateSerial(yearValue, monthValue, dayValue)

    If Year(candidateDate) = yearValue And _
       Month(candidateDate) = monthValue And _
       Day(candidateDate) = dayValue Then

        TryBuildValidDate = True
    End If
    Exit Function

InvalidDate:
    TryBuildValidDate = False
End Function

' 扫描侧与台账侧共用的文本日期分类入口（2026-09-19 第四轮审查修复：由原来的
' Boolean 版 TryParseCalibrationExpiryText 改成返回结构化拒绝原因）。返回值口径：
'   ceRejectNone            解析成功且年份落在 PROOF_MIN_YEAR..PROOF_MAX_YEAR 内；
'   ceRejectNoDateSemantic  空串、纯数字，或没有命中任何受支持的日期形态；
'   ceRejectParseFailed     命中了日期形态，但月、日或整体日期非法
'                           （2026-13-45、2026年13月45日 都归这一类）；
'   ceRejectYearOutOfWindow 日期本身解析成功，只是年份超出判定窗（9999-08-19）。
' parsedDate 只在 ceRejectNone 与 ceRejectYearOutOfWindow 下有效；解析失败没有日期可填。
' datePrecision 沿用本模块既有口径：2=只精确到年月（调用方按月末取日），3=精确到日。
' 这是核心模块里唯一的有效期文本日期入口：单元格分类与
' TryParseCalibrationExpiryValue（台账 TryReadCellDateSerial 转发）都走这里，
' 同一格在扫描与台账复判两条路径上必须得到同一结论。
' 判定顺序：中文/ISO 正则 → 中文年月 → 数字年月 → 无歧义的「日/月/四位年」。
' 纯数字文本（IsNumeric，如 46647、2020.09、20200917）没有日期语义：扫描侧本来就
' 由数值闸门挡下，这里用同一口径挡下，台账侧才不会比扫描侧放宽。
' 「形态命中但没取到日期」靠各解析器的 shapeMatched 出参累积判定，不再由下游用
' 前缀正则去猜——前缀正则只认 ASCII 分隔符，中文写法（2026年13月45日）会整类静默。
Private Function ClassifyCalibrationExpiryText( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    ByRef datePrecision As Long) As CalibrationExpiryRejectReason

    Dim datesFound As Collection
    Dim candidateDate As Date
    Dim shapeMatched As Boolean

    datePrecision = 0
    ClassifyCalibrationExpiryText = ceRejectNoDateSemantic
    If Trim$(sourceText) = vbNullString Then Exit Function
    If IsNumeric(sourceText) Then Exit Function

    Set datesFound = ExtractDatesFromText(sourceText, shapeMatched)
    If datesFound.Count > 0 Then
        ' 取最后一个匹配（与报告日期链路 TryParseDateValue 取第一个不同，见该函数注释）：
        ' 有效期列同一格里出现多个日期时以最晚一个为准。
        candidateDate = CDate(datesFound(datesFound.Count))
        datePrecision = PROOF_DATE_PRECISION_DAY
    ElseIf TryParseYearMonth( _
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

' 无歧义的「日/月/四位年」文本日期（如 9/17/2020、17/9/2020）：
' 只接受月、日位置唯一可判定的写法——两段都 <= 12 时（如 3/4/2020）
' 在 en-US 与 en-GB 会落到不同日期，语义并不明确，一律拒绝。
' 全程不使用 CDate/IsDate 等区域相关解析，同一文本在任何机器上结果一致；
' 「必须含四位年」只是必要条件，消除区域歧义靠的是这里的位置判定，
' 而不是把区域解析的结论写死在门禁里。
' 年份窗（PROOF_MIN_YEAR..PROOF_MAX_YEAR）2026-09-18 起由唯一调用方
' ClassifyCalibrationExpiryText 统一收口，本函数不再自带窗口；
' 「2020-09」这类数字年月由 TryParseNumericYearMonth 按年月语义处理，
' 不经过本函数。
' shapeMatched：只有「月日位置已唯一判定、但组出来的日期非法」（如 31/2/2020）才置
' True——那是在写日期却写错了。两段都 <= 12 的歧义写法（3/4/2020）不置 True：
' 它不是「日期非法」而是「没有明确日期语义」，按 CONTEXT.md L22 维持静默，
' 口径与 2026-09-18 之前一致。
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

' 数字年月（2020-09、2020/9）与中文「2020年9月」同义：按年月语义返回当月 1 日，
' 由调用方决定取月末还是别的精度。整串锚定，避免把「2020-09-17」这类完整日期
' 或设备编号里的数字段误读成年月；不收「2020.09」——那是纯数字（小数）文本，
' 由 ClassifyCalibrationExpiryText 的 IsNumeric 闸门挡下，与扫描侧口径一致。
' 2026-09-17 复审（第三轮）：该分支不得并进共用的 TryParseYearMonth——
' 报告检测日期链路 TryParseDateValue（TryGetReportTestEndForCalibration 取校准
' 基准日）也调用 TryParseYearMonth，并入会连带改变基准日口径，超出本次修复范围。
' shapeMatched：整串命中「四位年 + 分隔符 + 月」即置 True，月份越界（2026-13）
' 因此归为「在写日期但月份非法」，而不是静默。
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

' shapeMatched（2026-09-19 第四轮审查修复，可选出参）：命中「四位年 + 年 + 月 + 月」
' 形态即置 True，月份越界（2026年13月）因此归为「在写日期但月份非法」而不是静默。
' 报告日期链路 TryParseDateValue 不传这个出参，也不启用 scanPastInvalidMonth；
' 它仍在首个独立词元月份越界时返回失败，不放宽校准基准日的正式输入集合。
' 2026-09-19 收尾（议题 03）：形态同样必须是独立词元——"GB2026年5月" 里的数字段
' 是标识符的一部分，不是日期；首个命中若不独立，继续找后面真正的独立写法。
' 2026-09-20 审查修复（议题 03）：有效期文本里独立词元的月份越界不得中止扫描。上一版
' 取到独立词元就无条件返回，月份合法与否只决定返回值、不决定是否继续找，于是
' "2026年13月 2027年5月" 在首个越界月份处收工，整格被报成「整体无法解析为日期」；
' 而同类输入走完整日期路径（2026年13月45日 2027年5月18日）由日期抽取逐个收集、
' 丢弃非法的那个，能正确取到后一个——同一类「写错一个、写对一个」的填写两条路径
' 结论相反。现在改成继续往后找：非独立词元跳过（既有行为），独立词元但月份不在 1..12
' 时也不返回，取到合法月份即返回该月，命中耗尽仍未取到才返回失败。
' 只要出现过独立词元就置形态命中标志，因此「全都写错」的填写仍归「命中日期形态但
' 月份非法」（ceRejectParseFailed），继续出提示行，不得把漏检换成静默。
' scanPastInvalidMonth 只由有效期分类入口启用，取值仍是第一个合法独立词元。报告日期链路
' 保持原行为：首个独立词元月份越界即失败，避免把试验结束日期这个校准基准日的接受集合
' 从阻断侧放宽。
Private Function TryParseYearMonth( _
    ByVal sourceText As String, _
    ByRef parsedDate As Date, _
    Optional ByRef shapeMatched As Boolean, _
    Optional ByVal scanPastInvalidMonth As Boolean = False) As Boolean

    Static regexObject As Object
    Dim matches As Object
    Dim matchItem As Object
    Dim yearValue As Long
    Dim monthValue As Long

    If regexObject Is Nothing Then
        Set regexObject = CreateObject("VBScript.RegExp")
        regexObject.Global = True
        regexObject.IgnoreCase = True
        regexObject.Pattern = "([0-9]{4})[ ]*" & U("5E74") & _
                              "[ ]*([0-9]{1,2})[ ]*" & U("6708")
    End If

    Set matches = regexObject.Execute(sourceText)
    For Each matchItem In matches
        If DateShapeIsStandalone(sourceText, matchItem) Then
            shapeMatched = True
            yearValue = CLng(matchItem.SubMatches(0))
            monthValue = CLng(matchItem.SubMatches(1))

            If monthValue >= 1 And monthValue <= 12 Then
                parsedDate = DateSerial(yearValue, monthValue, 1)
                TryParseYearMonth = True
                Exit Function
            End If
            If Not scanPastInvalidMonth Then Exit Function
        End If
    Next matchItem
End Function

Private Function TryParseNumber( _
    ByVal sourceText As String, _
    ByRef numberValue As Double) As Boolean

    Static regexObject As Object
    Dim matches As Object
    Dim normalizedText As String

    normalizedText = Replace(sourceText, ",", vbNullString)
    normalizedText = Replace(normalizedText, U("FF0C"), vbNullString)

    If regexObject Is Nothing Then
        Set regexObject = CreateObject("VBScript.RegExp")
        regexObject.Global = False
        regexObject.IgnoreCase = True
        regexObject.Pattern = "[-+]?[0-9]+([.][0-9]+)?"
    End If

    Set matches = regexObject.Execute(normalizedText)
    If matches.Count > 0 Then
        numberValue = CDbl(matches(0).Value)
        TryParseNumber = True
    End If
End Function

Private Function SafeProofCellText( _
    ByVal ws As Worksheet, _
    ByVal cellAddress As String) As String

    Dim targetCell As Range

    On Error GoTo InvalidCell

    If cellAddress = vbNullString Then Exit Function

    Set targetCell = ws.Range(cellAddress)
    If Not IsRangeEligibleForReportOutput(ws, targetCell) Then Exit Function

    If IsError(targetCell.Value) Then
        SafeProofCellText = CStr(targetCell.Text)
    Else
        SafeProofCellText = Trim$(CStr(targetCell.Text))

        If SafeProofCellText = vbNullString Then
            SafeProofCellText = Trim$(CStr(targetCell.Value2))
        End If
    End If
    Exit Function

InvalidCell:
    SafeProofCellText = vbNullString
End Function

Private Function AreaHasHiddenRowsOrColumns(ByVal targetArea As Range) As Boolean

    Dim oneRow As Range
    Dim oneColumn As Range

    ' Fast path: the common case is a single, non-merged cell.
    If targetArea.Cells.Count = 1 Then
        AreaHasHiddenRowsOrColumns = _
            targetArea.EntireRow.Hidden Or targetArea.EntireColumn.Hidden
        Exit Function
    End If

    For Each oneRow In targetArea.Rows
        If oneRow.EntireRow.Hidden Then
            AreaHasHiddenRowsOrColumns = True
            Exit Function
        End If
    Next oneRow

    For Each oneColumn In targetArea.Columns
        If oneColumn.EntireColumn.Hidden Then
            AreaHasHiddenRowsOrColumns = True
            Exit Function
        End If
    Next oneColumn
End Function


' PERF: same result as AreaHasHiddenRowsOrColumns, but each row and column
' is only asked once per sheet. Hidden states do not change while the
' proofreading loop runs, so the cached answer is always the live answer.
Private Function AreaHasHiddenRowsOrColumnsCached( _
    ByVal targetArea As Range, _
    ByVal hiddenCache As Object) As Boolean

    Dim oneRow As Range
    Dim oneColumn As Range

    If targetArea.Cells.Count = 1 Then
        AreaHasHiddenRowsOrColumnsCached = _
            RowIsHiddenCached(targetArea, hiddenCache) Or _
            ColumnIsHiddenCached(targetArea, hiddenCache)
        Exit Function
    End If

    For Each oneRow In targetArea.Rows
        If RowIsHiddenCached(oneRow, hiddenCache) Then
            AreaHasHiddenRowsOrColumnsCached = True
            Exit Function
        End If
    Next oneRow

    For Each oneColumn In targetArea.Columns
        If ColumnIsHiddenCached(oneColumn, hiddenCache) Then
            AreaHasHiddenRowsOrColumnsCached = True
            Exit Function
        End If
    Next oneColumn
End Function

Private Function RowIsHiddenCached( _
    ByVal targetArea As Range, _
    ByVal hiddenCache As Object) As Boolean

    Dim cacheKey As String
    Dim cachedValue As Variant

    cacheKey = "R" & CStr(targetArea.Row)
    cachedValue = hiddenCache(cacheKey)

    If IsEmpty(cachedValue) Then
        cachedValue = targetArea.EntireRow.Hidden
        hiddenCache(cacheKey) = cachedValue
    End If

    RowIsHiddenCached = CBool(cachedValue)
End Function

Private Function ColumnIsHiddenCached( _
    ByVal targetArea As Range, _
    ByVal hiddenCache As Object) As Boolean

    Dim cacheKey As String
    Dim cachedValue As Variant

    cacheKey = "C" & CStr(targetArea.Column)
    cachedValue = hiddenCache(cacheKey)

    If IsEmpty(cachedValue) Then
        cachedValue = targetArea.EntireColumn.Hidden
        hiddenCache(cacheKey) = cachedValue
    End If

    ColumnIsHiddenCached = CBool(cachedValue)
End Function


Private Sub BuildBlockingShapeCache( _
    ByVal ws As Worksheet, _
    ByRef shapeBounds As Variant, _
    ByRef shapeNames As Variant, _
    ByRef shapeCount As Long)

    Dim oneShape As Object
    Dim total As Long
    Dim idx As Long
    Dim blockKind As Long
    Dim linePadding As Double
    Dim shapeLeft As Double
    Dim shapeTop As Double
    Dim shapeWidth As Double
    Dim shapeHeight As Double
    Dim shapeName As String
    Dim readFailed As Boolean
    Dim boundsArr() As Double
    Dim namesArr() As String

    shapeCount = 0
    shapeBounds = Empty
    shapeNames = Empty

    On Error GoTo Done
    total = ws.Shapes.Count
    If total <= 0 Then Exit Sub

    ReDim boundsArr(1 To total, 1 To 7)
    ReDim namesArr(1 To total)

    idx = 0

    For Each oneShape In ws.Shapes
        blockKind = GetBlockingShapeKind(oneShape)

        If blockKind > 0 Then
            readFailed = False

            On Error Resume Next
            Err.Clear
            shapeLeft = CDbl(oneShape.Left)
            shapeTop = CDbl(oneShape.Top)
            shapeWidth = CDbl(oneShape.Width)
            shapeHeight = CDbl(oneShape.Height)
            shapeName = CStr(oneShape.Name)
            If Err.Number <> 0 Then readFailed = True
            Err.Clear
            On Error GoTo Done

            If Not readFailed Then
                idx = idx + 1

                If blockKind = 2 Then
                    linePadding = GetBlockingLinePadding(oneShape)
                    boundsArr(idx, 1) = shapeLeft - linePadding
                    boundsArr(idx, 2) = shapeTop - linePadding
                    boundsArr(idx, 3) = shapeLeft + shapeWidth + linePadding
                    boundsArr(idx, 4) = shapeTop + shapeHeight + linePadding
                Else
                    boundsArr(idx, 1) = shapeLeft
                    boundsArr(idx, 2) = shapeTop
                    boundsArr(idx, 3) = shapeLeft + shapeWidth
                    boundsArr(idx, 4) = shapeTop + shapeHeight
                End If

                boundsArr(idx, 5) = blockKind
                boundsArr(idx, 6) = shapeWidth
                boundsArr(idx, 7) = shapeHeight
                namesArr(idx) = shapeName
            End If
        End If
    Next oneShape

    shapeCount = idx

    If idx > 0 Then
        shapeBounds = boundsArr
        shapeNames = namesArr
    End If

Done:
    ' A malformed object must never prevent the other worksheet objects from
    ' being checked. Successfully cached objects remain available.
    If idx > 0 Then
        shapeCount = idx
        shapeBounds = boundsArr
        shapeNames = namesArr
    End If
End Sub

Private Function FindCoveringShapeNameCached( _
    ByVal targetArea As Range, _
    ByVal shapeBounds As Variant, _
    ByVal shapeNames As Variant, _
    ByVal shapeCount As Long) As String

    Dim i As Long
    Dim areaLeft As Double
    Dim areaTop As Double
    Dim areaRight As Double
    Dim areaBottom As Double
    Dim areaWidth As Double
    Dim areaHeight As Double
    Dim targetCenterX As Double
    Dim targetCenterY As Double
    Dim targetAreaSize As Double
    Dim shapeLeft As Double
    Dim shapeTop As Double
    Dim shapeRight As Double
    Dim shapeBottom As Double
    Dim overlapLeft As Double
    Dim overlapTop As Double
    Dim overlapRight As Double
    Dim overlapBottom As Double
    Dim overlapWidth As Double
    Dim overlapHeight As Double
    Dim overlapArea As Double
    Dim blockKind As Long

    If shapeCount <= 0 Then Exit Function

    On Error GoTo NoCover

    areaLeft = targetArea.Left
    areaTop = targetArea.Top
    areaWidth = targetArea.Width
    areaHeight = targetArea.Height
    areaRight = areaLeft + areaWidth
    areaBottom = areaTop + areaHeight
    targetCenterX = areaLeft + areaWidth / 2
    targetCenterY = areaTop + areaHeight / 2
    targetAreaSize = areaWidth * areaHeight

    For i = 1 To shapeCount
        shapeLeft = shapeBounds(i, 1)
        shapeTop = shapeBounds(i, 2)
        shapeRight = shapeBounds(i, 3)
        shapeBottom = shapeBounds(i, 4)
        blockKind = CLng(shapeBounds(i, 5))

        If blockKind = 2 Then
            If ThinBlockingShapeOverlapsArea( _
                areaLeft, areaTop, areaRight, areaBottom, _
                areaWidth, areaHeight, _
                shapeLeft, shapeTop, shapeRight, shapeBottom, _
                CDbl(shapeBounds(i, 6)), CDbl(shapeBounds(i, 7))) Then

                FindCoveringShapeNameCached = CStr(shapeNames(i))
                Exit Function
            End If
        Else
            If shapeLeft > areaLeft Then overlapLeft = shapeLeft Else overlapLeft = areaLeft
            If shapeTop > areaTop Then overlapTop = shapeTop Else overlapTop = areaTop
            If shapeRight < areaRight Then overlapRight = shapeRight Else overlapRight = areaRight
            If shapeBottom < areaBottom Then overlapBottom = shapeBottom Else overlapBottom = areaBottom

            overlapWidth = overlapRight - overlapLeft
            overlapHeight = overlapBottom - overlapTop

            If overlapWidth > 0 And overlapHeight > 0 Then
                ' Covering the center is a strong indication that the parameter is obscured.
                If targetCenterX >= shapeLeft And targetCenterX <= shapeRight And _
                   targetCenterY >= shapeTop And targetCenterY <= shapeBottom Then
                    FindCoveringShapeNameCached = CStr(shapeNames(i))
                    Exit Function
                End If

                overlapArea = overlapWidth * overlapHeight
                If targetAreaSize > 0 Then
                    ' Ignore tiny edge contacts from borders or nearby decorative objects.
                    If overlapArea >= 36 And overlapArea / targetAreaSize >= 0.08 Then
                        FindCoveringShapeNameCached = CStr(shapeNames(i))
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
    Exit Function

NoCover:
    FindCoveringShapeNameCached = vbNullString
End Function

Private Function FindCoveringShapeName( _
    ByVal ws As Worksheet, _
    ByVal targetArea As Range) As String

    Dim oneShape As Object

    On Error GoTo NoCover

    For Each oneShape In ws.Shapes
        If GetBlockingShapeKind(oneShape) > 0 Then
            If ShapeSubstantiallyOverlapsRange(oneShape, targetArea) Then
                FindCoveringShapeName = oneShape.Name
                Exit Function
            End If
        End If
    Next oneShape
    Exit Function

NoCover:
    FindCoveringShapeName = vbNullString
End Function

Private Function IsPotentialBlockingShape(ByVal oneShape As Object) As Boolean
    IsPotentialBlockingShape = (GetBlockingShapeKind(oneShape) > 0)
End Function

Private Function GetBlockingShapeKind(ByVal oneShape As Object) As Long

    Dim hasVisibleFill As Boolean
    Dim hasText As Boolean
    Dim hasVisibleLine As Boolean
    Dim isConnector As Boolean
    Dim actionText As String
    Dim shapeType As Long
    Dim visibleState As Long
    Dim shapeWidth As Double
    Dim shapeHeight As Double
    Dim propertyAvailable As Boolean

    If oneShape Is Nothing Then Exit Function

    ' Objects hidden through the Selection Pane are intentionally ignored.
    propertyAvailable = False
    On Error Resume Next
    Err.Clear
    visibleState = CLng(oneShape.Visible)
    propertyAvailable = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    If propertyAvailable Then
        If visibleState = msoFalse Then Exit Function
    End If

    On Error Resume Next
    Err.Clear
    shapeWidth = CDbl(oneShape.Width)
    shapeHeight = CDbl(oneShape.Height)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    If shapeWidth < 0.5 And shapeHeight < 0.5 Then Exit Function

    ' Macro buttons and form controls are interface elements, not report content.
    actionText = vbNullString
    On Error Resume Next
    Err.Clear
    actionText = Trim$(CStr(oneShape.OnAction))
    Err.Clear
    On Error GoTo 0

    If actionText <> vbNullString Then Exit Function

    shapeType = -1
    On Error Resume Next
    Err.Clear
    shapeType = CLng(oneShape.Type)
    Err.Clear
    On Error GoTo 0

    If shapeType = msoFormControl Or shapeType = 12 Then Exit Function

    isConnector = False
    On Error Resume Next
    Err.Clear
    isConnector = (oneShape.Connector = msoTrue)
    Err.Clear
    On Error GoTo 0

    ' Assume a line is visible when an old library cannot expose Line.Visible;
    ' this avoids silently missing an obstruction.
    hasVisibleLine = True
    On Error Resume Next
    Err.Clear
    hasVisibleLine = (oneShape.Line.Visible = msoTrue)
    If Err.Number <> 0 Then hasVisibleLine = True
    Err.Clear
    On Error GoTo 0

    If shapeType = msoLine Or isConnector Then
        If hasVisibleLine Then GetBlockingShapeKind = 2
        Exit Function
    End If

    Select Case shapeType
        Case msoPicture, msoLinkedPicture, msoEmbeddedOLEObject, _
             msoLinkedOLEObject, msoGroup
            GetBlockingShapeKind = 1
            Exit Function
    End Select

    hasVisibleFill = False
    On Error Resume Next
    Err.Clear
    hasVisibleFill = _
        (oneShape.Fill.Visible = msoTrue And oneShape.Fill.Transparency < 0.85)
    Err.Clear
    On Error GoTo 0

    hasText = False
    On Error Resume Next
    Err.Clear
    hasText = (oneShape.TextFrame2.HasText = msoTrue)
    If Err.Number <> 0 Then
        Err.Clear
        hasText = (Len(Trim$(CStr(oneShape.TextFrame.Characters.Text))) > 0)
    End If
    Err.Clear
    On Error GoTo 0

    If hasVisibleFill Or hasText Then GetBlockingShapeKind = 1
End Function

Private Function GetBlockingLinePadding(ByVal oneShape As Object) As Double

    Dim lineWeight As Double
    Dim paddingValue As Double

    paddingValue = 2.5

    On Error Resume Next
    lineWeight = CDbl(oneShape.Line.Weight)
    On Error GoTo 0

    If lineWeight > 0 Then
        If lineWeight / 2 + 1.5 > paddingValue Then
            paddingValue = lineWeight / 2 + 1.5
        End If
    End If

    GetBlockingLinePadding = paddingValue
End Function

Private Function ThinBlockingShapeOverlapsArea( _
    ByVal areaLeft As Double, _
    ByVal areaTop As Double, _
    ByVal areaRight As Double, _
    ByVal areaBottom As Double, _
    ByVal areaWidth As Double, _
    ByVal areaHeight As Double, _
    ByVal shapeLeft As Double, _
    ByVal shapeTop As Double, _
    ByVal shapeRight As Double, _
    ByVal shapeBottom As Double, _
    ByVal originalWidth As Double, _
    ByVal originalHeight As Double) As Boolean

    Dim overlapLeft As Double
    Dim overlapTop As Double
    Dim overlapRight As Double
    Dim overlapBottom As Double
    Dim overlapWidth As Double
    Dim overlapHeight As Double
    Dim minimumSpan As Double

    If shapeRight <= areaLeft Or shapeLeft >= areaRight Or _
       shapeBottom <= areaTop Or shapeTop >= areaBottom Then Exit Function

    If shapeLeft > areaLeft Then overlapLeft = shapeLeft Else overlapLeft = areaLeft
    If shapeTop > areaTop Then overlapTop = shapeTop Else overlapTop = areaTop
    If shapeRight < areaRight Then overlapRight = shapeRight Else overlapRight = areaRight
    If shapeBottom < areaBottom Then overlapBottom = shapeBottom Else overlapBottom = areaBottom

    overlapWidth = overlapRight - overlapLeft
    overlapHeight = overlapBottom - overlapTop
    If overlapWidth <= 0 Or overlapHeight <= 0 Then Exit Function

    If originalWidth >= originalHeight * 2 Or originalHeight < 4 Then
        minimumSpan = areaWidth * 0.05
        If minimumSpan < 8 Then minimumSpan = 8
        ThinBlockingShapeOverlapsArea = (overlapWidth >= minimumSpan)
    ElseIf originalHeight >= originalWidth * 2 Or originalWidth < 4 Then
        minimumSpan = areaHeight * 0.15
        If minimumSpan < 6 Then minimumSpan = 6
        ThinBlockingShapeOverlapsArea = (overlapHeight >= minimumSpan)
    Else
        ' Diagonal line/connector: require meaningful travel in both axes.
        ThinBlockingShapeOverlapsArea = _
            (overlapWidth >= 6 And overlapHeight >= 6)
    End If
End Function

Private Function ShapeSubstantiallyOverlapsRange( _
    ByVal oneShape As Object, _
    ByVal targetArea As Range) As Boolean

    Dim shapeLeft As Double
    Dim shapeTop As Double
    Dim shapeRight As Double
    Dim shapeBottom As Double
    Dim areaLeft As Double
    Dim areaTop As Double
    Dim areaRight As Double
    Dim areaBottom As Double
    Dim overlapLeft As Double
    Dim overlapTop As Double
    Dim overlapRight As Double
    Dim overlapBottom As Double
    Dim overlapWidth As Double
    Dim overlapHeight As Double
    Dim overlapArea As Double
    Dim targetAreaSize As Double
    Dim targetCenterX As Double
    Dim targetCenterY As Double
    Dim blockKind As Long
    Dim linePadding As Double

    On Error GoTo NoOverlap

    blockKind = GetBlockingShapeKind(oneShape)
    If blockKind = 0 Then Exit Function

    shapeLeft = oneShape.Left
    shapeTop = oneShape.Top
    shapeRight = shapeLeft + oneShape.Width
    shapeBottom = shapeTop + oneShape.Height

    areaLeft = targetArea.Left
    areaTop = targetArea.Top
    areaRight = areaLeft + targetArea.Width
    areaBottom = areaTop + targetArea.Height

    If blockKind = 2 Then
        linePadding = GetBlockingLinePadding(oneShape)
        ShapeSubstantiallyOverlapsRange = ThinBlockingShapeOverlapsArea( _
            areaLeft, areaTop, areaRight, areaBottom, _
            targetArea.Width, targetArea.Height, _
            shapeLeft - linePadding, shapeTop - linePadding, _
            shapeRight + linePadding, shapeBottom + linePadding, _
            oneShape.Width, oneShape.Height)
        Exit Function
    End If

    overlapLeft = Application.Max(shapeLeft, areaLeft)
    overlapTop = Application.Max(shapeTop, areaTop)
    overlapRight = Application.Min(shapeRight, areaRight)
    overlapBottom = Application.Min(shapeBottom, areaBottom)

    overlapWidth = overlapRight - overlapLeft
    overlapHeight = overlapBottom - overlapTop

    If overlapWidth <= 0 Or overlapHeight <= 0 Then Exit Function

    targetCenterX = areaLeft + targetArea.Width / 2
    targetCenterY = areaTop + targetArea.Height / 2

    ' Covering the center is a strong indication that the parameter is obscured.
    If targetCenterX >= shapeLeft And targetCenterX <= shapeRight And _
       targetCenterY >= shapeTop And targetCenterY <= shapeBottom Then
        ShapeSubstantiallyOverlapsRange = True
        Exit Function
    End If

    overlapArea = overlapWidth * overlapHeight
    targetAreaSize = targetArea.Width * targetArea.Height

    If targetAreaSize <= 0 Then Exit Function

    ' Ignore tiny edge contacts from borders or nearby decorative objects.
    If overlapArea >= 36 And overlapArea / targetAreaSize >= 0.08 Then
        ShapeSubstantiallyOverlapsRange = True
    End If
    Exit Function

NoOverlap:
    ShapeSubstantiallyOverlapsRange = False
End Function

Private Function FormulaTextMatchesFill(ByVal targetCell As Range) As Boolean

    On Error GoTo NoMatch

    If targetCell.Font.ColorIndex = xlColorIndexAutomatic Then Exit Function
    If targetCell.Interior.Pattern = xlPatternNone Then Exit Function

    FormulaTextMatchesFill = _
        (CLng(targetCell.Font.Color) = CLng(targetCell.Interior.Color))
    Exit Function

NoMatch:
    FormulaTextMatchesFill = False
End Function

Private Function IsFormulaTextLikelyClipped( _
    ByVal targetCell As Range, _
    Optional ByVal knownText As String = vbNullString, _
    Optional ByVal knownArea As Range) As Boolean

    Dim displayArea As Range
    Dim displayText As String
    Dim availableWidth As Double
    Dim availableHeight As Double
    Dim estimatedWidth As Double
    Dim requiredHeight As Double
    Dim lineCount As Long
    Dim fontSize As Double

    On Error GoTo NotClipped

    If targetCell.ShrinkToFit Then Exit Function
    If targetCell.HorizontalAlignment = xlCenterAcrossSelection Then Exit Function
    If targetCell.Orientation <> 0 Then Exit Function

    ' PERF: the caller already resolved the merge area, so it is reused when
    ' supplied. Without it the behaviour is exactly as before.
    If knownArea Is Nothing Then
        Set displayArea = targetCell.MergeArea
    Else
        Set displayArea = knownArea
    End If

    If knownText <> vbNullString Then
        displayText = knownText
    Else
        displayText = CStr(targetCell.Text)
        If displayText = vbNullString Then displayText = CStr(targetCell.Value2)
    End If
    If displayText = vbNullString Then Exit Function

    availableWidth = displayArea.Width - 4
    availableHeight = displayArea.Height - 2
    fontSize = targetCell.Font.Size

    If availableWidth <= 2 Or availableHeight <= 2 Or fontSize <= 0 Then Exit Function

    estimatedWidth = EstimateTextWidthPoints(displayText, fontSize)

    If targetCell.WrapText Then
        lineCount = EstimateWrappedLineCount(displayText, fontSize, availableWidth)
        requiredHeight = CDbl(lineCount) * fontSize * 1.25

        If requiredHeight > availableHeight * 1.12 Then
            IsFormulaTextLikelyClipped = True
        End If
    Else
        If estimatedWidth > availableWidth * 1.12 Then
            IsFormulaTextLikelyClipped = True
        End If
    End If
    Exit Function

NotClipped:
    IsFormulaTextLikelyClipped = False
End Function

Private Function EstimateWrappedLineCount( _
    ByVal sourceText As String, _
    ByVal fontSize As Double, _
    ByVal availableWidth As Double) As Long

    Dim lines As Variant
    Dim oneLine As Variant
    Dim oneLineWidth As Double
    Dim lineCount As Long

    lines = Split(Replace(sourceText, vbCrLf, vbLf), vbLf)

    For Each oneLine In lines
        ' PERF: the text was already split above, so the single line helper
        ' is called directly instead of splitting each line again.
        oneLineWidth = EstimateSingleLineWidthPoints(CStr(oneLine), fontSize)

        If oneLineWidth <= availableWidth Then
            lineCount = lineCount + 1
        Else
            lineCount = lineCount + Int((oneLineWidth - 0.0001) / availableWidth) + 1
        End If
    Next oneLine

    If lineCount < 1 Then lineCount = 1
    EstimateWrappedLineCount = lineCount
End Function

Private Function EstimateTextWidthPoints( _
    ByVal sourceText As String, _
    ByVal fontSize As Double) As Double

    Dim lines As Variant
    Dim oneLine As Variant
    Dim currentWidth As Double
    Dim maximumWidth As Double

    lines = Split(Replace(sourceText, vbCrLf, vbLf), vbLf)

    For Each oneLine In lines
        currentWidth = EstimateSingleLineWidthPoints(CStr(oneLine), fontSize)
        If currentWidth > maximumWidth Then maximumWidth = currentWidth
    Next oneLine

    EstimateTextWidthPoints = maximumWidth
End Function

' Width of a single line. Extracted unchanged from EstimateTextWidthPoints so
' that callers which already split the text do not split it a second time.
Private Function EstimateSingleLineWidthPoints( _
    ByVal lineText As String, _
    ByVal fontSize As Double) As Double

    Dim i As Long
    Dim codeValue As Long
    Dim currentWidth As Double

    For i = 1 To Len(lineText)
        codeValue = AscW(Mid$(lineText, i, 1))
        If codeValue < 0 Then codeValue = codeValue + 65536

        If codeValue = 32 Then
            currentWidth = currentWidth + fontSize * 0.35
        ElseIf codeValue < 128 Then
            currentWidth = currentWidth + fontSize * 0.56
        Else
            currentWidth = currentWidth + fontSize * 1#
        End If
    Next i

    EstimateSingleLineWidthPoints = currentWidth
End Function


'====================================================================
' User-configurable printing: parameter/cover/new-record sheets only
'====================================================================

Public Sub OpenManualPrintSettings()

    EnsureChineseHelperSheetNames
    RefreshManualPrintSettings
    If WorksheetExists(ThisWorkbook, MANUAL_PRINT_SHEET) Then
        ThisWorkbook.Worksheets(MANUAL_PRINT_SHEET).Activate
    End If
End Sub

Public Sub OpenPrintSettings()
    OpenManualPrintSettings
End Sub

Public Sub RefreshManualPrintSettings(Optional ByVal activatePanel As Boolean = True)

    Dim wb As Workbook
    Dim panelWs As Worksheet
    Dim sourceWs As Worksheet
    Dim eligibleSheets As Collection
    Dim savedSettings As Object
    Dim savedItem As Variant
    Dim outputRow As Long
    Dim listSeparator As String
    Dim printFlag As String
    Dim pageSpec As String
    Dim copyCount As Long
    Dim eligibleCount As Long
    Dim pageCount As Long
    Dim recordPageLimit As Long
    Dim limitRow As Long
    Dim savedPreviewPrinter As String
    Dim savedPreviewFingerprint As String
    Dim recordFormPreparationLog As String
    Dim oldScreenUpdating As Boolean
    Dim screenStateCaptured As Boolean
    Dim failureText As String

    On Error GoTo ErrorHandler

    oldScreenUpdating = Application.ScreenUpdating
    screenStateCaptured = True

    Set wb = ThisWorkbook
    PrepareRecordFormForOutput wb, recordFormPreparationLog

    If WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        savedPreviewPrinter = Trim$(CStr( _
            wb.Worksheets(MANUAL_PRINT_SHEET).Range("J2").Value2))
        savedPreviewFingerprint = Trim$(CStr( _
            wb.Worksheets(MANUAL_PRINT_SHEET).Range("J3").Value2))
    End If

    Set savedSettings = GetSavedManualPrintSettings(wb)
    recordPageLimit = GetSavedRecordFormPageLimit(wb)

    Application.ScreenUpdating = False

    If WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        Set panelWs = wb.Worksheets(MANUAL_PRINT_SHEET)
        DeleteManualPrintButtons panelWs
        panelWs.Cells.UnMerge
        panelWs.Cells.Clear
    Else
        Set panelWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        panelWs.Name = MANUAL_PRINT_SHEET
    End If

    panelWs.Range("A1:H1").Merge
    panelWs.Range("A1").Value = U("53C2,6570,002F,5C01,9762,002F,65B0,8BB0,5F55,5355,6309,9875,7801,6253,5370,8BBE,7F6E")
    panelWs.Range("A1").Font.Bold = True
    panelWs.Range("A1").Font.Size = 16
    panelWs.Range("A1").HorizontalAlignment = xlCenter

    panelWs.Range("A2:H2").Merge
    panelWs.Range("A2").Value = U("4EC5,5217,51FA,201C,53C2,6570,8868,201D,201C,5C01,9762,201D,548C,201C,65B0,8BB0,5F55,5355,201D,4E09,4E2A,6253,5370,5BF9,8C61,3002,9875,7801,8303,56F4,652F,6301,FF1A,0031,3001,0031,002D,0033,3001,0031,002D,0033,002C,0035,002C,0037,002D,0039,3001,0032,002D,3001,002D,0033,FF1B,53EF,7528,4E2D,6587,6216,82F1,6587,9017,53F7,5206,9694,3002,91CD,590D,9875,7801,4F1A,81EA,52A8,53BB,91CD,FF0C,8FDE,7EED,9875,7801,4F1A,81EA,52A8,5408,5E76,FF1B,4EFD,6570,8868,793A,5B8C,6574,6253,5370,7EC4,5408,7684,5957,6570,3002,4E0B,65B9,81EA,52A8,5217,51FA,5404,62A5,544A,5728,5C01,9762,548C,65B0,8BB0,5F55,5355,4E2D,7684,9875,7801,FF0C,6253,5370,524D,8BF7,70B9,51FB,201C,91CD,65B0,5217,8868,201D,66F4,65B0,3002")
    panelWs.Range("A2").WrapText = True
    panelWs.Range("J1").Value = U("6700,8FD1,4E00,6B21,9884,89C8,8BB0,5F55")
    panelWs.Range("J2").Value = savedPreviewPrinter
    panelWs.Range("J3").Value = savedPreviewFingerprint

    ' V64: establish the toolbar geometry before the controls are created.
    ' This prevents Excel/printer preview from inheriting an arbitrary row height.
    PrepareManualPrintToolbarBase panelWs

    AddManualPrintPanelButton panelWs, "A3:B3", MANUAL_PRINT_PANEL_PREFIX & "REFRESH", _
        U("91CD,65B0,5217,8868"), "RefreshManualPrintSettings"
    AddManualPrintPanelButton panelWs, "C3:D3", MANUAL_PRINT_PANEL_PREFIX & "PRINTER", _
        U("9009,62E9,6253,5370,673A"), "SelectPrinterForManualJobs"
    AddManualPrintPanelButton panelWs, "E3:F3", MANUAL_PRINT_PANEL_PREFIX & "PREVIEW", _
        U("6253,5370,9884,89C8"), "PreviewConfiguredPrintJobs"
    AddManualPrintPanelButton panelWs, "G3:H3", MANUAL_PRINT_PANEL_PREFIX & "PRINT", _
        U("5F00,59CB,6253,5370"), "PrintConfiguredSpecialSheets"

    panelWs.Range("A4:H4").Value = Array( _
        U("5E8F,53F7"), U("6253,5370,5BF9,8C61"), U("603B,9875,6570"), U("662F,5426,6253,5370"), _
        U("9875,7801,8303,56F4"), U("4EFD,6570"), U("72B6,6001"), U("91CD,7F6E"))

    With panelWs.Range("A4:H4")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With

    outputRow = FIRST_MANUAL_PRINT_ROW
    Set eligibleSheets = GetManualPrintSheets(wb)

    For Each sourceWs In eligibleSheets
        eligibleCount = eligibleCount + 1
        printFlag = U("5426")
        pageSpec = U("5168,90E8")
        copyCount = 1

        If savedSettings.Exists(LCase$(sourceWs.Name)) Then
            savedItem = savedSettings(LCase$(sourceWs.Name))
            printFlag = CStr(savedItem(0))
            pageSpec = NormalizeSavedPageSpec(CStr(savedItem(1)))
            If IsNumeric(savedItem(2)) Then copyCount = CLng(savedItem(2))
        End If

        pageCount = GetManualPrintPageCount(sourceWs)

        panelWs.Cells(outputRow, "A").Value = eligibleCount
        panelWs.Cells(outputRow, "B").Value = ManualPrintDisplayName(sourceWs.Name)
        If pageCount > 0 Then
            panelWs.Cells(outputRow, "C").Value = pageCount
        Else
            panelWs.Cells(outputRow, "C").Value = U("672A,77E5")
        End If
        panelWs.Cells(outputRow, "D").Value = printFlag
        WriteManualPrintPageSpec panelWs.Cells(outputRow, "E"), pageSpec
        panelWs.Cells(outputRow, "F").Value = copyCount
        panelWs.Cells(outputRow, "G").Value = U("5F85,6821,9A8C")
        panelWs.Cells(outputRow, "I").Value = sourceWs.Name

        AddManualPrintRowButton panelWs, outputRow, "H", _
            MANUAL_PRINT_ROW_CLEAR_PREFIX & Format$(outputRow, "000"), _
            U("91CD,7F6E"), "ClearManualPrintRangeForRow"

        outputRow = outputRow + 1
    Next sourceWs

    If eligibleCount > 0 Then
        With panelWs.Range("A5:H" & CStr(outputRow - 1))
            .Borders.LineStyle = xlContinuous
            .VerticalAlignment = xlCenter
            .WrapText = False
        End With

        listSeparator = Application.International(xlListSeparator)
        panelWs.Range("D5:D" & CStr(outputRow - 1)).Validation.Delete
        panelWs.Range("D5:D" & CStr(outputRow - 1)).Validation.Add _
            Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
            Operator:=xlBetween, Formula1:=U("662F") & listSeparator & U("5426")

        panelWs.Range("F5:F" & CStr(outputRow - 1)).Validation.Delete
        panelWs.Range("F5:F" & CStr(outputRow - 1)).Validation.Add _
            Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
            Operator:=xlBetween, Formula1:="1", Formula2:="99"

        panelWs.Range("E5:E" & CStr(outputRow - 1)).NumberFormat = "@"
        panelWs.Rows("5:" & CStr(outputRow - 1)).RowHeight = MANUAL_PRINT_DATA_ROW_HEIGHT
    Else
        panelWs.Range("A5:H5").Merge
        panelWs.Range("A5").Value = U("672A,627E,5230,53EF,914D,7F6E,7684,201C,53C2,6570,8868,201D,201C,5C01,9762,201D,6216,201C,65B0,8BB0,5F55,5355,201D,3002")
    End If

    limitRow = outputRow + 1
    AppendRecordFormPageLimitSetting panelWs, limitRow, recordPageLimit
    AppendManualPrintReportPageIndex panelWs, wb, limitRow + 2, recordPageLimit

    panelWs.Columns("A").ColumnWidth = 7
    panelWs.Columns("B").ColumnWidth = 22
    panelWs.Columns("C").ColumnWidth = 9
    panelWs.Columns("D").ColumnWidth = 11
    panelWs.Columns("E").ColumnWidth = 26
    panelWs.Columns("F").ColumnWidth = 8
    panelWs.Columns("G").ColumnWidth = 18
    panelWs.Columns("H").ColumnWidth = 12
    panelWs.Columns("I").Hidden = True
    panelWs.Columns("J").Hidden = True
    panelWs.Rows("1").RowHeight = 30
    panelWs.Rows("2").RowHeight = 68
    panelWs.Rows("3").RowHeight = MANUAL_PRINT_TOOLBAR_ROW_HEIGHT
    panelWs.Rows("4").RowHeight = 26
    ApplyManualPrintPanelLayout panelWs

    ' Remove old entry buttons from other sheets and keep one only here.
    EnsurePrintButtonsOnEligibleSheets wb

    If activatePanel Then
        panelWs.Activate
        ActiveWindow.Zoom = 95
    End If

SafeExit:
    On Error Resume Next
    If screenStateCaptured Then Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0

    If Len(failureText) > 0 Then
        MsgBox U("521B,5EFA,6253,5370,8BBE,7F6E,754C,9762,5931,8D25,FF1A") & vbCrLf & failureText, vbCritical
    End If
    Exit Sub

ErrorHandler:
    failureText = CStr(Err.Number) & " - " & Err.Description
    Resume SafeExit
End Sub

Private Function GetSavedRecordFormPageLimit(ByVal wb As Workbook) As Long

    Dim ws As Worksheet
    Dim savedValue As Variant
    Dim pageLimit As Long

    pageLimit = DEFAULT_RECORD_FORM_PAGES_PER_PROJECT

    If WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        Set ws = wb.Worksheets(MANUAL_PRINT_SHEET)
        savedValue = ws.Range("J1").Value2

        If IsNumeric(savedValue) Then
            pageLimit = CLng(savedValue)
        End If
    End If

    If pageLimit < MIN_RECORD_FORM_PAGES_PER_PROJECT Or _
       pageLimit > MAX_RECORD_FORM_PAGE_LIMIT Then
        pageLimit = DEFAULT_RECORD_FORM_PAGES_PER_PROJECT
    End If

    GetSavedRecordFormPageLimit = pageLimit
End Function

Private Sub AppendRecordFormPageLimitSetting( _
    ByVal panelWs As Worksheet, _
    ByVal settingRow As Long, _
    ByVal pageLimit As Long)

    If pageLimit < MIN_RECORD_FORM_PAGES_PER_PROJECT Or _
       pageLimit > MAX_RECORD_FORM_PAGE_LIMIT Then
        pageLimit = DEFAULT_RECORD_FORM_PAGES_PER_PROJECT
    End If

    panelWs.Range("A" & CStr(settingRow) & ":F" & CStr(settingRow)).Merge
    panelWs.Range("G" & CStr(settingRow) & ":H" & CStr(settingRow)).Merge

    panelWs.Cells(settingRow, "A").Value = _
        U("65B0,8BB0,5F55,5355,5355,4E2A,9879,76EE,6700,5927,9875,6570,FF08,5EFA,8BAE,4FDD,6301,0033,FF1B,53EF,6309,5B9E,9645,60C5,51B5,8C03,6574,FF09")
    panelWs.Cells(settingRow, "G").Value2 = pageLimit

    With panelWs.Range("A" & CStr(settingRow) & ":H" & CStr(settingRow))
        .Borders.LineStyle = xlContinuous
        .VerticalAlignment = xlCenter
    End With

    With panelWs.Range("A" & CStr(settingRow) & ":F" & CStr(settingRow))
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With

    With panelWs.Range("G" & CStr(settingRow) & ":H" & CStr(settingRow))
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(255, 255, 153)
        .NumberFormat = "0"
    End With

    panelWs.Cells(settingRow, "G").Validation.Delete
    panelWs.Cells(settingRow, "G").Validation.Add _
        Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
        Operator:=xlBetween, _
        Formula1:=CStr(MIN_RECORD_FORM_PAGES_PER_PROJECT), _
        Formula2:=CStr(MAX_RECORD_FORM_PAGE_LIMIT)
    panelWs.Cells(settingRow, "G").Validation.ErrorTitle = U("8F93,5165,65E0,6548")
    panelWs.Cells(settingRow, "G").Validation.ErrorMessage = _
        U("6700,5927,9875,6570,5E94,4E3A,0031,81F3,0032,0030,4E4B,95F4,7684,6574,6570,3002")

    panelWs.Rows(settingRow).RowHeight = 24

    ' J1 is a hidden persistence helper. Its formula follows the visible
    ' setting so a user edit survives the next complete panel rebuild.
    panelWs.Range("J1").Formula = "=G" & CStr(settingRow)
End Sub

Private Function GetSavedManualPrintSettings(ByVal wb As Workbook) As Object

    Dim result As Object
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim sheetName As String
    Dim printFlag As String
    Dim pageSpec As String
    Dim copiesValue As Variant

    Set result = CreateObject("Scripting.Dictionary")

    If WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        Set ws = wb.Worksheets(MANUAL_PRINT_SHEET)
        lastRow = ws.Cells(ws.Rows.Count, "I").End(xlUp).Row

        For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
            sheetName = Trim$(CStr(ws.Cells(rowIndex, "I").Value))
            If sheetName <> vbNullString Then
                ' V16 layout: C=flag, D=cell range, E=copies.
                ' V17 layout: D=flag, E=page range, F=copies.
                If IsYesNoValue(CStr(ws.Cells(rowIndex, "D").Value)) Then
                    printFlag = CStr(ws.Cells(rowIndex, "D").Value)
                    pageSpec = ReadManualPrintPageSpec(ws.Cells(rowIndex, "E"))
                    copiesValue = ws.Cells(rowIndex, "F").Value
                Else
                    printFlag = CStr(ws.Cells(rowIndex, "C").Value)
                    pageSpec = ReadManualPrintPageSpec(ws.Cells(rowIndex, "D"))
                    copiesValue = ws.Cells(rowIndex, "E").Value
                End If

                result(LCase$(sheetName)) = Array( _
                    printFlag, NormalizeSavedPageSpec(pageSpec), copiesValue)
            End If
        Next rowIndex
    End If

    Set GetSavedManualPrintSettings = result
End Function

Private Function IsYesNoValue(ByVal valueText As String) As Boolean
    valueText = Trim$(valueText)
    IsYesNoValue = (valueText = U("662F") Or valueText = U("5426"))
End Function

Private Function ReadManualPrintPageSpec(ByVal targetCell As Range) As String

    Dim rawValue As Variant
    Dim pageSpec As String

    rawValue = targetCell.Value
    If IsError(rawValue) Then Exit Function

    ' Under General format Excel interprets values such as 1-2 as a date and
    ' displays them as a date. Range.Value then returns a Date subtype. Recover
    ' the intended page range before forcing the cell back to Text format.
    If VarType(rawValue) = vbDate Then
        pageSpec = CStr(Month(CDate(rawValue))) & "-" & _
                   CStr(Day(CDate(rawValue)))
    Else
        pageSpec = Trim$(CStr(targetCell.Value2))
    End If

    ' Keeping the input cell as Text prevents a later edit such as 1-2 from
    ' being converted by Excel before the preview macro can parse it.
    WriteManualPrintPageSpec targetCell, pageSpec
    ReadManualPrintPageSpec = pageSpec
End Function

Private Sub WriteManualPrintPageSpec( _
    ByVal targetCell As Range, _
    ByVal pageSpec As String)

    targetCell.NumberFormat = "@"
    targetCell.Value2 = CStr(pageSpec)
End Sub

Private Function NormalizeSavedPageSpec(ByVal pageSpec As String) As String

    pageSpec = Trim$(pageSpec)

    If pageSpec = vbNullString Then
        NormalizeSavedPageSpec = U("5168,90E8")
    ElseIf InStr(1, pageSpec, ":", vbBinaryCompare) > 0 Or _
           InStr(1, pageSpec, "$", vbBinaryCompare) > 0 Or _
           InStr(1, pageSpec, "!", vbBinaryCompare) > 0 Then
        ' Old V16 cell-range setting; migrate to all pages.
        NormalizeSavedPageSpec = U("5168,90E8")
    ElseIf StrComp(pageSpec, "ALL", vbTextCompare) = 0 Then
        NormalizeSavedPageSpec = U("5168,90E8")
    Else
        NormalizeSavedPageSpec = pageSpec
    End If
End Function

Private Function NormalizePrintSheetName(ByVal sheetName As String) As String

    sheetName = Trim$(sheetName)
    sheetName = Replace(sheetName, " ", vbNullString)
    sheetName = Replace(sheetName, ChrW$(&H3000), vbNullString)
    sheetName = Replace(sheetName, ChrW$(&HA0), vbNullString)
    NormalizePrintSheetName = LCase$(sheetName)
End Function

Private Function FindWorksheetByNormalizedName( _
    ByVal wb As Workbook, _
    ByVal targetName As String) As Worksheet

    Dim ws As Worksheet
    Dim normalizedTarget As String

    normalizedTarget = NormalizePrintSheetName(targetName)

    For Each ws In wb.Worksheets
        If NormalizePrintSheetName(ws.Name) = normalizedTarget Then
            Set FindWorksheetByNormalizedName = ws
            Exit Function
        End If
    Next ws
End Function

Private Function FindRecordFormWorksheet(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet
    Dim normalizedName As String
    Dim preferredName As String

    preferredName = NormalizePrintSheetName(U("65B0,8BB0,5F55,5355"))

    For Each ws In wb.Worksheets
        normalizedName = NormalizePrintSheetName(ws.Name)
        If normalizedName = preferredName Then
            Set FindRecordFormWorksheet = ws
            Exit Function
        End If
    Next ws

    For Each ws In wb.Worksheets
        If IsRecognizedRecordFormWorksheet(ws) Then
            Set FindRecordFormWorksheet = ws
            Exit Function
        End If
    Next ws
End Function

Public Function IsRecognizedRecordFormWorksheet( _
    ByVal worksheet As Worksheet) As Boolean

    Dim titleText As String

    If worksheet Is Nothing Then Exit Function

    If IsKnownRecordFormTitle(worksheet.Name) Then
        IsRecognizedRecordFormWorksheet = True
        Exit Function
    End If

    On Error Resume Next
    titleText = CStr(worksheet.Range("B1").Value2)
    On Error GoTo 0

    IsRecognizedRecordFormWorksheet = IsKnownRecordFormTitle(titleText)
End Function

Private Function IsKnownRecordFormTitle(ByVal valueText As String) As Boolean

    Dim normalizedText As String
    Dim genericName As String
    Dim legacyName As String

    normalizedText = NormalizePrintSheetName(valueText)
    genericName = NormalizePrintSheetName(U("8BB0,5F55,5355"))
    legacyName = NormalizePrintSheetName(U("8BB0,5F55"))

    IsKnownRecordFormTitle = _
        (normalizedText = genericName) Or _
        (normalizedText = legacyName) Or _
        (normalizedText = NormalizePrintSheetName( _
            U("5E38,6E29,6392,6C14,6392,653E,3001,80FD,8017,8BB0,5F55,5355"))) Or _
        (normalizedText = NormalizePrintSheetName( _
            U("5E38,6E29,6392,6C14,6392,653E,8BB0,5F55,5355"))) Or _
        (normalizedText = NormalizePrintSheetName( _
            U("5E38,6E29,80FD,8017,8BB0,5F55,5355"))) Or _
        (InStr(1, normalizedText, legacyName, vbTextCompare) > 0)
End Function

' V36: worksheets configured as reports on the settings sheet, restricted to
' those that currently resolve to a report number. The selection rules are the
' same ones ExportReportsByReportNumber uses, so the panel and the PDF export
' always agree on what counts as a report.
' Each item is Array(sheetName, reportNumber), in configuration order.
Private Function GetConfiguredReportSheets(ByVal wb As Workbook) As Collection

    Dim results As New Collection
    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configuredReportName As String
    Dim reportSheetName As String
    Dim reportNumberReference As String
    Dim reportNumber As String
    Dim seenSheets As Object

    Set GetConfiguredReportSheets = results

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function

    Set seenSheets = CreateObject("Scripting.Dictionary")
    seenSheets.CompareMode = vbTextCompare

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        configuredReportName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        reportNumberReference = Trim$(CStr(settingsWs.Cells(rowIndex, "D").Value))
        reportSheetName = ResolveConfiguredReportSheetName( _
            wb, configuredReportName, reportNumberReference)

        If reportSheetName <> vbNullString Then
            If WorksheetExists(wb, reportSheetName) Then
                If Not IsExcludedPdfSheet(reportSheetName) Then
                    If wb.Worksheets(reportSheetName).Visible = xlSheetVisible Then
                        reportNumber = ResolveReportNumber( _
                            wb, reportSheetName, reportNumberReference)

                        If reportNumber <> vbNullString Then
                            If Not seenSheets.Exists(reportSheetName) Then
                                seenSheets.Add reportSheetName, True
                                results.Add Array(reportSheetName, reportNumber, reportNumberReference)
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next rowIndex
End Function
' V45: page-index rows represent report projects/sheets. Different projects
' may share one report number (for example WLTC and NEDC), so rows are
' deduplicated by configured sheet name. For accuracy, the report number is
' read from the actual report sheet header first; the settings reference is
' used only as a fallback. This also allows OBD to appear when an old settings
' sheet still contains a blank or stale reference.
Public Function IsZeroPdfOutputUnexpected( _
    ByVal wb As Workbook, _
    ByVal pdfCount As Long) As Boolean

    If pdfCount <> 0 Then Exit Function
    IsZeroPdfOutputUnexpected = (GetConfiguredReportSheets(wb).Count > 0)
End Function

Private Function GetConfiguredReportPageIndexItems(ByVal wb As Workbook) As Collection

    Dim results As New Collection
    Dim settingsWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configuredReportName As String
    Dim reportSheetName As String
    Dim reportNumberReference As String
    Dim reportNumber As String
    Dim seenSheets As Object

    Set GetConfiguredReportPageIndexItems = results

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function

    Set seenSheets = CreateObject("Scripting.Dictionary")
    seenSheets.CompareMode = vbTextCompare

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
    lastRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        configuredReportName = Trim$(CStr(settingsWs.Cells(rowIndex, "A").Value))
        reportNumberReference = Trim$(CStr(settingsWs.Cells(rowIndex, "D").Value))
        reportSheetName = ResolveConfiguredReportSheetName( _
            wb, configuredReportName, reportNumberReference)

        If reportSheetName <> vbNullString Then
            If WorksheetExists(wb, reportSheetName) Then
                If Not IsExcludedPdfSheet(reportSheetName) Then
                    If wb.Worksheets(reportSheetName).Visible = xlSheetVisible Then
                        If Not seenSheets.Exists(reportSheetName) Then
                            reportNumber = ResolveReportNumber( _
                                wb, reportSheetName, reportNumberReference)

                            If reportNumber <> vbNullString Then
                                seenSheets.Add reportSheetName, True
                                results.Add Array(reportSheetName, reportNumber)
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next rowIndex
End Function
Private Function ResolveReportNumber( _
    ByVal wb As Workbook, _
    ByVal reportSheetName As String, _
    ByVal reportNumberReference As String, _
    Optional ByRef resolvedIdentifier As String) As String

    Dim sheetReportNumber As String
    Dim referenceReportNumber As String

    If Trim$(reportSheetName) <> vbNullString Then
        If WorksheetExists(wb, reportSheetName) Then
            sheetReportNumber = FindReportNumberOnReportSheet( _
                wb.Worksheets(reportSheetName))
        End If
    End If

    If Trim$(reportNumberReference) <> vbNullString Then
        referenceReportNumber = GetReportNumberFromReference( _
            wb, reportNumberReference, True)
    End If

    If sheetReportNumber <> vbNullString And _
       referenceReportNumber <> vbNullString Then

        If StrComp(Trim$(sheetReportNumber), Trim$(referenceReportNumber), vbTextCompare) <> 0 Then
            Err.Raise vbObjectError + 1217, , _
                U("62A5,544A,7F16,53F7,4E0D,4E00,81F4,FF1A") & reportSheetName & _
                U("0020,8868,5185,FF1A") & sheetReportNumber & _
                U("FF1B,8BBE,7F6E,5F15,7528,FF1A") & referenceReportNumber
        End If
    End If

    If sheetReportNumber <> vbNullString Then
        resolvedIdentifier = Trim$(sheetReportNumber)
    Else
        resolvedIdentifier = Trim$(referenceReportNumber)
    End If

    If IsReportNumberEligibleForPdf(resolvedIdentifier) Then
        ResolveReportNumber = resolvedIdentifier
    End If
End Function

' Report identifiers used as short internal markers are not formal reports.
' They are excluded consistently from PDF selection, export and proofreading.
' 用户 2026-09-20 口径：报告号唯一，少于或等于三位的报告号视为无报告号——
' 长度 1..3 与空串同归"无号"，不参与 PDF 命名、出具与校对。
Public Function IsReportNumberEligibleForPdf( _
    ByVal reportNumber As String) As Boolean

    Dim identifierLength As Long

    identifierLength = Len(Trim$(reportNumber))
    IsReportNumberEligibleForPdf = (identifierLength > 3)
End Function

Public Function IsReportNumberExcludedFromGeneration( _
    ByVal reportNumber As String) As Boolean

    Dim identifierLength As Long

    identifierLength = Len(Trim$(reportNumber))
    IsReportNumberExcludedFromGeneration = (identifierLength <= 3)
End Function

Private Function FindReportNumberOnReportSheet( _
    ByVal ws As Worksheet) As String

    Dim searchRange As Range
    Dim currentCell As Range
    Dim candidateCell As Range
    Dim cellText As String
    Dim reportNumber As String
    Dim reportNumberLabel As String
    Dim rightOffset As Long

    If ws Is Nothing Then Exit Function
    If ws.Visible <> xlSheetVisible Then Exit Function

    Set searchRange = GetReportHeaderSearchRangeIgnoringVisibility(ws)
    If searchRange Is Nothing Then Exit Function

    reportNumberLabel = U("62A5,544A,7F16,53F7")

    For Each currentCell In searchRange.Cells
        If Not AreaHasHiddenRowsOrColumns(currentCell) Then
            If Not IsError(currentCell.Value2) Then
                cellText = Trim$(CStr(currentCell.Value2))

                If InStr(1, cellText, reportNumberLabel, vbTextCompare) > 0 Then
                    reportNumber = ExtractReportNumberToken(cellText)

                    If reportNumber = vbNullString Then
                        If currentCell.MergeCells Then
                            reportNumber = ExtractReportNumberToken( _
                                CStr(currentCell.MergeArea.Cells(1, 1).Value2))
                        End If
                    End If

                    If reportNumber = vbNullString Then
                        For rightOffset = 1 To 6
                            Set candidateCell = Nothing
                            On Error Resume Next
                            Set candidateCell = currentCell.Offset(0, rightOffset)
                            On Error GoTo 0

                            If Not candidateCell Is Nothing Then
                                If IsRangeEligibleForReportOutputIgnoringVisibility( _
                                    ws, candidateCell) Then
                                    If Not IsError(candidateCell.Value2) Then
                                        reportNumber = ExtractReportNumberToken( _
                                            CStr(candidateCell.Value2))
                                        If reportNumber <> vbNullString Then Exit For
                                    End If
                                End If
                            End If
                        Next rightOffset
                    End If

                    If reportNumber <> vbNullString Then
                        FindReportNumberOnReportSheet = reportNumber
                        Exit Function
                    End If
                End If
            End If
        End If
    Next currentCell
End Function

Private Function ExtractReportNumberToken( _
    ByVal sourceText As String) As String

    Dim regex As Object
    Dim matches As Object
    Dim normalizedText As String

    normalizedText = Trim$(sourceText)
    If normalizedText = vbNullString Then Exit Function

    normalizedText = Replace(normalizedText, U("2010"), "-")
    normalizedText = Replace(normalizedText, U("2011"), "-")
    normalizedText = Replace(normalizedText, U("2012"), "-")
    normalizedText = Replace(normalizedText, U("2013"), "-")
    normalizedText = Replace(normalizedText, U("2212"), "-")
    normalizedText = Replace(normalizedText, " -", "-")
    normalizedText = Replace(normalizedText, "- ", "-")

    Set regex = CreateObject("VBScript.RegExp")
    With regex
        .Global = False
        .IgnoreCase = True
        .Pattern = "[0-9A-Z]+(-[0-9A-Z]+){2,}"
    End With

    If regex.Test(normalizedText) Then
        Set matches = regex.Execute(normalizedText)
        ExtractReportNumberToken = CStr(matches(0).Value)
    End If
End Function

Private Function IsConfiguredReportSheetName( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Boolean

    Dim reportItems As Collection
    Dim reportItem As Variant

    Set reportItems = GetConfiguredReportSheets(wb)

    For Each reportItem In reportItems
        If StrComp(CStr(reportItem(0)), sheetName, vbTextCompare) = 0 Then
            IsConfiguredReportSheetName = True
            Exit Function
        End If
    Next reportItem
End Function

Private Sub ApplyManualPrintScale(ByVal ws As Worksheet)

    ' V74: the worksheet's own Page Layout settings are authoritative.
    ' Do not overwrite Zoom, FitToPagesWide or FitToPagesTall before preview,
    ' page counting, PDF export or physical printing.
    If ws Is Nothing Then Exit Sub
End Sub

' V36: report worksheets are often hidden. GetWorksheetPageCount has to
' activate the sheet to read the page count, so a hidden sheet is made visible
' for the measurement only and its original visibility is restored right
' afterwards. A visible sheet takes exactly the same path as before.
Private Function GetManualPrintPageCount(ByVal ws As Worksheet) As Long

    Dim oldVisibility As XlSheetVisibility

    ApplyManualPrintScale ws
    oldVisibility = ws.Visible

    If oldVisibility = xlSheetVisible Then
        GetManualPrintPageCount = GetWorksheetPageCount(ws)
        Exit Function
    End If

    On Error GoTo RestoreVisibility
    ws.Visible = xlSheetVisible
    GetManualPrintPageCount = GetWorksheetPageCount(ws)

RestoreVisibility:
    On Error Resume Next
    ws.Visible = oldVisibility
    On Error GoTo 0
End Function

Private Function GetManualPrintSheets(ByVal wb As Workbook) As Collection

    Dim result As New Collection
    Dim ws As Worksheet
    Dim added As Object

    Set added = CreateObject("Scripting.Dictionary")

    Set ws = FindWorksheetByNormalizedName(wb, U("53C2,6570"))
    If Not ws Is Nothing Then
        result.Add ws
        added(LCase$(ws.Name)) = True
    End If

    Set ws = FindWorksheetByNormalizedName(wb, U("5C01,9762"))
    If Not ws Is Nothing Then
        If Not added.Exists(LCase$(ws.Name)) Then
            result.Add ws
            added(LCase$(ws.Name)) = True
        End If
    End If

    Set ws = FindRecordFormWorksheet(wb)
    If Not ws Is Nothing Then
        If Not added.Exists(LCase$(ws.Name)) Then
            result.Add ws
            added(LCase$(ws.Name)) = True
        End If
    End If

    Set GetManualPrintSheets = result
End Function

Private Function IsAllowedManualPrintSheetName(ByVal sheetName As String) As Boolean

    Dim normalizedName As String

    normalizedName = NormalizePrintSheetName(sheetName)

    If normalizedName = NormalizePrintSheetName(U("53C2,6570")) Then
        IsAllowedManualPrintSheetName = True
        Exit Function
    End If

    If normalizedName = NormalizePrintSheetName(U("5C01,9762")) Then
        IsAllowedManualPrintSheetName = True
        Exit Function
    End If

    If normalizedName = NormalizePrintSheetName(U("65B0,8BB0,5F55,5355")) Or _
       InStr(1, normalizedName, NormalizePrintSheetName(U("8BB0,5F55,5355")), vbTextCompare) > 0 Then
        IsAllowedManualPrintSheetName = True
    End If
End Function

Private Function ManualPrintDisplayName(ByVal sheetName As String) As String

    Dim normalizedName As String

    normalizedName = NormalizePrintSheetName(sheetName)

    If normalizedName = NormalizePrintSheetName(U("53C2,6570")) Then
        ManualPrintDisplayName = U("53C2,6570,8868")
    ElseIf normalizedName = NormalizePrintSheetName(U("5C01,9762")) Then
        ManualPrintDisplayName = U("5C01,9762")
    ElseIf InStr(1, normalizedName, NormalizePrintSheetName(U("8BB0,5F55,5355")), vbTextCompare) > 0 Then
        ManualPrintDisplayName = U("65B0,8BB0,5F55,5355")
    Else
        ManualPrintDisplayName = sheetName
    End If
End Function

Private Sub AppendManualPrintReportPageIndex( _
    ByVal panelWs As Worksheet, _
    ByVal wb As Workbook, _
    ByVal startRow As Long, _
    ByVal maxPagesPerProject As Long)

    Dim reportItems As Collection
    Dim reportItem As Variant
    Dim coverWs As Worksheet
    Dim recordWs As Worksheet
    Dim reportNames() As String
    Dim reportNumbers() As String
    Dim coverStarts() As Long
    Dim recordStarts() As Long
    Dim coverTotalPages As Long
    Dim recordTotalPages As Long
    Dim titleRow As Long
    Dim noteRow As Long
    Dim headerRow As Long
    Dim dataRow As Long
    Dim itemIndex As Long
    Dim itemCount As Long

    titleRow = startRow
    noteRow = titleRow + 1
    headerRow = noteRow + 1
    dataRow = headerRow + 1

    panelWs.Range("A" & CStr(titleRow) & ":H" & CStr(titleRow)).Merge
    panelWs.Cells(titleRow, "A").Value = U("5C01,9762,4E0E,65B0,8BB0,5F55,5355,9875,7801,7D22,5F15")
    With panelWs.Range("A" & CStr(titleRow) & ":H" & CStr(titleRow))
        .Font.Bold = True
        .Font.Size = 13
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With
    panelWs.Rows(titleRow).RowHeight = 26

    panelWs.Range("A" & CStr(noteRow) & ":H" & CStr(noteRow)).Merge
    panelWs.Cells(noteRow, "A").Value = U("5C01,9762,6309,62A5,544A,7F16,53F7,5B9A,4F4D,FF1B,65B0,8BB0,5F55,5355,6309,8BB0,5F55,5355,6807,9898,5B9A,4F4D,3002,6BCF,4E2A,9879,76EE,7684,6700,5927,9875,6570,7531,4E0A,65B9,8BBE,7F6E,63A7,5236,3002,5206,9875,8C03,6574,540E,8BF7,70B9,51FB,201C,91CD,65B0,5217,8868,201D,66F4,65B0,3002")
    With panelWs.Range("A" & CStr(noteRow) & ":H" & CStr(noteRow))
        .WrapText = True
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
    End With
    panelWs.Rows(noteRow).RowHeight = 42

    Set reportItems = GetConfiguredReportPageIndexItems(wb)
    itemCount = reportItems.Count

    If itemCount = 0 Then
        panelWs.Range("A" & CStr(headerRow) & ":H" & CStr(headerRow)).Merge
        panelWs.Cells(headerRow, "A").Value = U("672A,627E,5230,6709,6548,62A5,544A,7F16,53F7,3002")
        panelWs.Cells(headerRow, "A").HorizontalAlignment = xlCenter
        panelWs.Range("A" & CStr(headerRow) & ":H" & CStr(headerRow)).Borders.LineStyle = xlContinuous
        panelWs.Rows(headerRow).RowHeight = 24
        Exit Sub
    End If

    ReDim reportNames(1 To itemCount)
    ReDim reportNumbers(1 To itemCount)
    ReDim coverStarts(1 To itemCount)
    ReDim recordStarts(1 To itemCount)

    Set coverWs = FindWorksheetByNormalizedName(wb, U("5C01,9762"))
    Set recordWs = FindRecordFormWorksheet(wb)

    If Not coverWs Is Nothing Then coverTotalPages = GetManualPrintPageCount(coverWs)
    If Not recordWs Is Nothing Then recordTotalPages = GetManualPrintPageCount(recordWs)

    itemIndex = 0
    For Each reportItem In reportItems
        itemIndex = itemIndex + 1
        reportNames(itemIndex) = CStr(reportItem(0))
        reportNumbers(itemIndex) = CStr(reportItem(1))

        If Not coverWs Is Nothing Then
            coverStarts(itemIndex) = FindReportFirstPrintedPage( _
                coverWs, reportNumbers(itemIndex))
        End If
    Next reportItem

    If Not recordWs Is Nothing Then
        AssignRecordFormStartPages _
            recordWs, reportNames, itemCount, recordStarts
    End If

    panelWs.Range("A" & CStr(headerRow) & ":B" & CStr(headerRow)).Merge
    panelWs.Range("C" & CStr(headerRow) & ":E" & CStr(headerRow)).Merge
    panelWs.Range("G" & CStr(headerRow) & ":H" & CStr(headerRow)).Merge
    panelWs.Cells(headerRow, "A").Value = U("62A5,544A,9879,76EE")
    panelWs.Cells(headerRow, "C").Value = U("62A5,544A,7F16,53F7")
    panelWs.Cells(headerRow, "F").Value = U("5C01,9762,9875,7801")
    panelWs.Cells(headerRow, "G").Value = U("65B0,8BB0,5F55,5355,9875,7801")

    With panelWs.Range("A" & CStr(headerRow) & ":H" & CStr(headerRow))
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With
    panelWs.Rows(headerRow).RowHeight = 24

    For itemIndex = 1 To itemCount
        panelWs.Range("A" & CStr(dataRow) & ":B" & CStr(dataRow)).Merge
        panelWs.Range("C" & CStr(dataRow) & ":E" & CStr(dataRow)).Merge
        panelWs.Range("G" & CStr(dataRow) & ":H" & CStr(dataRow)).Merge

        ' V39: keep the source worksheet/config name unchanged, but display
        ' the refuelling project with its standard ORVR description.
        panelWs.Cells(dataRow, "A").Value = _
            GetReportPageIndexDisplayName(reportNames(itemIndex))
        panelWs.Cells(dataRow, "C").Value = reportNumbers(itemIndex)

        ' Page ranges such as 6-7 must remain text; otherwise Excel may
        ' automatically display them as date values.
        panelWs.Range("F" & CStr(dataRow) & ":H" & CStr(dataRow)).NumberFormat = "@"
        panelWs.Cells(dataRow, "F").Value2 = FormatSinglePrintedPage( _
            coverStarts(itemIndex))
        panelWs.Cells(dataRow, "G").Value2 = BuildPrintedPageRange( _
            recordStarts, itemIndex, recordTotalPages, maxPagesPerProject)

        With panelWs.Range("A" & CStr(dataRow) & ":H" & CStr(dataRow))
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
        End With
        panelWs.Range("F" & CStr(dataRow) & ":H" & CStr(dataRow)).HorizontalAlignment = xlCenter
        panelWs.Rows(dataRow).RowHeight = 24
        dataRow = dataRow + 1
    Next itemIndex
End Sub

Private Function GetReportPageIndexDisplayName( _
    ByVal reportName As String) As String

    Dim normalizedName As String

    normalizedName = NormalizePrintSheetName(reportName)

    If InStr(1, normalizedName, U("52A0,6CB9"), vbTextCompare) > 0 Or _
       InStr(1, normalizedName, "orvr", vbTextCompare) > 0 Then
        GetReportPageIndexDisplayName = "ORVR"
    Else
        GetReportPageIndexDisplayName = reportName
    End If
End Function

Private Function FindReportFirstPrintedPage( _
    ByVal ws As Worksheet, _
    ByVal reportNumber As String) As Long

    FindReportFirstPrintedPage = FindTextFirstPrintedPage(ws, reportNumber)
End Function

' V38: the new-record-form sheet does not reliably contain the report number.
' Locate each form by its printed title instead. Common title variants are
' tried first, followed by a keyword-based fallback for small wording changes.
Private Function FindRecordFormFirstPrintedPage( _
    ByVal ws As Worksheet, _
    ByVal reportName As String) As Long

    Dim titleCells As Collection
    Dim usedCells As Object
    Dim matchedCell As Range

    Set titleCells = CollectRecordFormTitleCells(ws)
    Set usedCells = CreateObject("Scripting.Dictionary")
    usedCells.CompareMode = vbTextCompare

    Set matchedCell = TakeNextRecordFormTitleCell( _
        titleCells, usedCells, reportName)

    If Not matchedCell Is Nothing Then
        FindRecordFormFirstPrintedPage = _
            GetPrintedPageNumberForCell(ws, matchedCell)
    End If
End Function
Private Function GetRecordFormTitleCandidates( _
    ByVal reportName As String) As Collection

    Dim results As New Collection
    Dim seen As Object
    Dim category As String
    Dim rawName As String

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    category = GetRecordFormCategory(reportName)

    Select Case category
        Case "OBD"
            AddRecordTitleCandidate results, seen, U("004F,0042,0044,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("004F,0042,0044,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("8F66,8F7D,8BCA,65AD,7CFB,7EDF,8BD5,9A8C,8BB0,5F55,5355")

        Case "ORVR"
            AddRecordTitleCandidate results, seen, U("004F,0052,0056,0052,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("004F,0052,0056,0052,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("8F66,8F7D,52A0,6CB9,6CB9,6C14,56DE,6536,7CFB,7EDF,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("52A0,6CB9,6CB9,6C14,56DE,6536,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("52A0,6CB9,8FC7,7A0B,6C61,67D3,7269,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("52A0,6CB9,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("52A0,6CB9,8BB0,5F55,5355")

        Case "LOW_TEMP"
            AddRecordTitleCandidate results, seen, U("4F4E,6E29,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("4F4E,6E29,80FD,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("4F4E,6E29,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("4F4E,6E29,73AF,5883,6E29,5EA6,4E0B,51B7,542F,52A8,6392,653E,8BD5,9A8C,8BB0,5F55,5355")

        Case "RDE"
            AddRecordTitleCandidate results, seen, U("0052,0044,0045,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("0052,0044,0045,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("5B9E,9645,9053,8DEF,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("5B9E,9645,884C,9A76,6C61,67D3,7269,6392,653E,8BD5,9A8C,8BB0,5F55,5355")

        Case "CRANKCASE"
            AddRecordTitleCandidate results, seen, U("66F2,8F74,7BB1,6C61,67D3,7269,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("66F2,8F74,7BB1,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("66F2,8F74,7BB1,8BB0,5F55,5355")

        Case "EVAP"
            AddRecordTitleCandidate results, seen, U("84B8,53D1,6C61,67D3,7269,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("84B8,53D1,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("84B8,53D1,8BB0,5F55,5355")

        Case "DURABILITY"
            AddRecordTitleCandidate results, seen, U("6392,653E,8010,4E45,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("8010,4E45,6027,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("8010,4E45,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("8010,4E45,8BB0,5F55,5355")

        Case "ENERGY"
            AddRecordTitleCandidate results, seen, U("5E38,6E29,80FD,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("80FD,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("0057,004C,0054,0043,6CB9,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("0057,004C,0054,0043,80FD,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("004E,0045,0044,0043,6CB9,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("004E,0045,0044,0043,80FD,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("5E38,6E29,6392,6C14,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("5E38,6E29,6392,653E,8BB0,5F55,5355")

        Case "EXHAUST"
            AddRecordTitleCandidate results, seen, U("5E38,6E29,6392,6C14,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("5E38,6E29,6392,653E,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("6392,6C14,6C61,67D3,7269,6392,653E,8BD5,9A8C,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("6392,6C14,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("5E38,6E29,80FD,8017,8BB0,5F55,5355")
            AddRecordTitleCandidate results, seen, U("80FD,8017,8BB0,5F55,5355")
    End Select

    rawName = Trim$(reportName)
    If rawName <> vbNullString Then
        If InStr(1, NormalizeRecordTitleText(rawName), _
            NormalizeRecordTitleText(U("8BB0,5F55,5355")), vbTextCompare) > 0 Then
            AddRecordTitleCandidate results, seen, rawName
        Else
            AddRecordTitleCandidate results, seen, rawName & U("8BB0,5F55,5355")
        End If
    End If

    Set GetRecordFormTitleCandidates = results
End Function

Private Sub AddRecordTitleCandidate( _
    ByVal results As Collection, _
    ByVal seen As Object, _
    ByVal candidateText As String)

    Dim keyText As String

    candidateText = Trim$(candidateText)
    If candidateText = vbNullString Then Exit Sub

    keyText = NormalizeRecordTitleText(candidateText)
    If keyText = vbNullString Then Exit Sub

    If Not seen.Exists(keyText) Then
        seen.Add keyText, True
        results.Add candidateText
    End If
End Sub

Private Function GetRecordFormCategory( _
    ByVal reportName As String) As String

    Dim normalizedName As String

    normalizedName = NormalizeRecordTitleText(reportName)

    If InStr(1, normalizedName, "obd", vbTextCompare) > 0 Or _
       InStr(1, normalizedName, U("8F66,8F7D,8BCA,65AD"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "OBD"

    ElseIf InStr(1, normalizedName, "orvr", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, U("52A0,6CB9"), vbTextCompare) > 0 Or _
           InStr(1, normalizedName, U("6CB9,6C14,56DE,6536"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "ORVR"

    ElseIf InStr(1, normalizedName, U("4F4E,6E29"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "LOW_TEMP"

    ElseIf InStr(1, normalizedName, "rde", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, U("5B9E,9645,9053,8DEF"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "RDE"

    ElseIf InStr(1, normalizedName, U("66F2,8F74,7BB1"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "CRANKCASE"

    ElseIf InStr(1, normalizedName, U("84B8,53D1"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "EVAP"

    ElseIf InStr(1, normalizedName, U("8010,4E45"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "DURABILITY"

    ElseIf InStr(1, normalizedName, "wltc", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, "nedc", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, "e7", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, "19573", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, "19578", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, "19753", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, U("6CB9,8017"), vbTextCompare) > 0 Or _
           InStr(1, normalizedName, U("80FD,8017"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "ENERGY"

    ElseIf InStr(1, normalizedName, U("6392,6C14"), vbTextCompare) > 0 Then
        GetRecordFormCategory = "EXHAUST"

    Else
        GetRecordFormCategory = "OTHER"
    End If
End Function

Private Function CollectRecordFormTitleCells( _
    ByVal ws As Worksheet) As Collection

    Dim results As New Collection
    Dim searchRange As Range
    Dim currentCell As Range
    Dim titleCell As Range
    Dim seenAddresses As Object
    Dim addressKey As String
    Dim normalizedText As String

    Set CollectRecordFormTitleCells = results
    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    Set seenAddresses = CreateObject("Scripting.Dictionary")
    seenAddresses.CompareMode = vbTextCompare

    For Each currentCell In searchRange.Cells
        Set titleCell = currentCell
        If currentCell.MergeCells Then
            Set titleCell = currentCell.MergeArea.Cells(1, 1)
        End If

        addressKey = titleCell.Address(False, False)
        If Not seenAddresses.Exists(addressKey) Then
            seenAddresses.Add addressKey, True

            If Not AreaHasHiddenRowsOrColumns(titleCell) Then
                If Not IsError(titleCell.Value2) Then
                normalizedText = NormalizeRecordTitleText( _
                    CStr(titleCell.Value2))

                If normalizedText <> vbNullString Then
                    If InStr(1, normalizedText, _
                        NormalizeRecordTitleText(U("8BB0,5F55,5355")), _
                        vbTextCompare) > 0 Then

                        results.Add titleCell
                    End If
                End If
            End If
            End If
        End If
    Next currentCell
End Function

Private Function TakeNextRecordFormTitleCell( _
    ByVal titleCells As Collection, _
    ByVal usedCells As Object, _
    ByVal reportName As String) As Range

    Dim candidates As Collection
    Dim candidate As Variant
    Dim titleCell As Range
    Dim addressKey As String
    Dim candidateText As String
    Dim titleText As String

    Set candidates = GetRecordFormTitleCandidates(reportName)

    ' Pass 1: exact title match. Candidate priority separates exhaust and energy.
    For Each candidate In candidates
        candidateText = NormalizeRecordTitleText(CStr(candidate))

        For Each titleCell In titleCells
            addressKey = titleCell.Address(False, False)
            If Not usedCells.Exists(addressKey) Then
                titleText = NormalizeRecordTitleText(CStr(titleCell.Value2))

                If StrComp(titleText, candidateText, vbTextCompare) = 0 Then
                    usedCells.Add addressKey, True
                    Set TakeNextRecordFormTitleCell = titleCell
                    Exit Function
                End If
            End If
        Next titleCell
    Next candidate

    ' Pass 2: tolerate a prefix/suffix around a known title.
    For Each candidate In candidates
        candidateText = NormalizeRecordTitleText(CStr(candidate))

        If Len(candidateText) >= 4 Then
            For Each titleCell In titleCells
                addressKey = titleCell.Address(False, False)
                If Not usedCells.Exists(addressKey) Then
                    titleText = NormalizeRecordTitleText(CStr(titleCell.Value2))

                    If InStr(1, titleText, candidateText, vbTextCompare) > 0 Then
                        usedCells.Add addressKey, True
                        Set TakeNextRecordFormTitleCell = titleCell
                        Exit Function
                    End If
                End If
            Next titleCell
        End If
    Next candidate

    ' Pass 3: category keyword fallback, still consuming a unique occurrence.
    For Each titleCell In titleCells
        addressKey = titleCell.Address(False, False)
        If Not usedCells.Exists(addressKey) Then
            titleText = NormalizeRecordTitleText(CStr(titleCell.Value2))

            If IsRecordTitleTextForReport(titleText, reportName) Then
                usedCells.Add addressKey, True
                Set TakeNextRecordFormTitleCell = titleCell
                Exit Function
            End If
        End If
    Next titleCell
End Function

Private Function IsSharedExhaustRecordFormReport( _
    ByVal reportName As String) As Boolean

    Dim normalizedName As String

    normalizedName = NormalizeRecordTitleText(reportName)
    IsSharedExhaustRecordFormReport = _
        InStr(1, normalizedName, "wltc", vbTextCompare) > 0 Or _
        InStr(1, normalizedName, "nedc", vbTextCompare) > 0
End Function

Private Sub AssignRecordFormStartPages( _
    ByVal ws As Worksheet, _
    ByRef reportNames() As String, _
    ByVal itemCount As Long, _
    ByRef pageStarts() As Long)

    Dim titleCells As Collection
    Dim usedCells As Object
    Dim matchedCell As Range
    Dim itemIndex As Long
    Dim sharedRecordItemIndex As Long

    Set titleCells = CollectRecordFormTitleCells(ws)
    Set usedCells = CreateObject("Scripting.Dictionary")
    usedCells.CompareMode = vbTextCompare

    ' Normal exhaust, WLTC and NEDC use one normal-temperature record form.
    ' Prefer the exhaust item as the shared anchor. If it is absent, use the
    ' first WLTC/NEDC item so the remaining shared item still reuses its page.
    For itemIndex = 1 To itemCount
        If GetRecordFormCategory(reportNames(itemIndex)) = "EXHAUST" Then
            sharedRecordItemIndex = itemIndex
            Exit For
        End If
    Next itemIndex

    If sharedRecordItemIndex = 0 Then
        For itemIndex = 1 To itemCount
            If IsSharedExhaustRecordFormReport(reportNames(itemIndex)) Then
                sharedRecordItemIndex = itemIndex
                Exit For
            End If
        Next itemIndex
    End If

    For itemIndex = 1 To itemCount
        Set matchedCell = Nothing

        If itemIndex = sharedRecordItemIndex Or _
           Not IsSharedExhaustRecordFormReport(reportNames(itemIndex)) Then

            Set matchedCell = TakeNextRecordFormTitleCell( _
                titleCells, usedCells, reportNames(itemIndex))

            If Not matchedCell Is Nothing Then
                pageStarts(itemIndex) = _
                    GetPrintedPageNumberForCell(ws, matchedCell)
            End If
        End If
    Next itemIndex

    If sharedRecordItemIndex > 0 Then
        For itemIndex = 1 To itemCount
            If IsSharedExhaustRecordFormReport(reportNames(itemIndex)) Then
                pageStarts(itemIndex) = pageStarts(sharedRecordItemIndex)
            End If
        Next itemIndex
    End If
End Sub
Private Function FindTextFirstPrintedPage( _
    ByVal ws As Worksheet, _
    ByVal searchText As String) As Long

    Dim searchRange As Range
    Dim foundCell As Range
    Dim findText As String

    searchText = Trim$(searchText)
    If searchText = vbNullString Then Exit Function

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    findText = EscapeExcelFindText(searchText)

    On Error Resume Next
    Set foundCell = searchRange.Find( _
        What:=findText, _
        After:=searchRange.Cells(1), _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlNext, _
        MatchCase:=False)
    On Error GoTo 0

    If foundCell Is Nothing Then
        On Error Resume Next
        Set foundCell = searchRange.Find( _
            What:=findText, _
            After:=searchRange.Cells(1), _
            LookIn:=xlValues, _
            LookAt:=xlPart, _
            SearchOrder:=xlByRows, _
            SearchDirection:=xlNext, _
            MatchCase:=False)
        On Error GoTo 0
    End If

    If Not foundCell Is Nothing Then
        FindTextFirstPrintedPage = GetPrintedPageNumberForCell(ws, foundCell)
    End If
End Function

Private Function FindRecordFormPageByKeywords( _
    ByVal ws As Worksheet, _
    ByVal reportName As String) As Long

    Dim searchRange As Range
    Dim currentCell As Range
    Dim cellValue As Variant
    Dim normalizedText As String

    Set searchRange = GetPrintableSearchRange(ws)
    If searchRange Is Nothing Then Exit Function

    For Each currentCell In searchRange.Cells
        cellValue = currentCell.Value2

        If Not IsError(cellValue) Then
            If Len(CStr(cellValue)) > 0 Then
                normalizedText = NormalizeRecordTitleText(CStr(cellValue))

                If IsRecordTitleTextForReport( _
                    normalizedText, reportName) Then

                    FindRecordFormPageByKeywords = _
                        GetPrintedPageNumberForCell(ws, currentCell)
                    Exit Function
                End If
            End If
        End If
    Next currentCell
End Function

Private Function IsRecordTitleTextForReport( _
    ByVal normalizedTitleText As String, _
    ByVal reportName As String) As Boolean

    Dim category As String

    If InStr(1, normalizedTitleText, _
        NormalizeRecordTitleText(U("8BB0,5F55,5355")), _
        vbTextCompare) = 0 Then Exit Function

    category = GetRecordFormCategory(reportName)

    Select Case category
        Case "OBD"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, "obd", vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("8F66,8F7D,8BCA,65AD"), vbTextCompare) > 0

        Case "ORVR"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, "orvr", vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("52A0,6CB9"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("6CB9,6C14,56DE,6536"), vbTextCompare) > 0

        Case "LOW_TEMP"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, U("4F4E,6E29"), vbTextCompare) > 0

        Case "RDE"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, "rde", vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("5B9E,9645,9053,8DEF"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("5B9E,9645,884C,9A76"), vbTextCompare) > 0

        Case "CRANKCASE"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, U("66F2,8F74,7BB1"), vbTextCompare) > 0

        Case "EVAP"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, U("84B8,53D1"), vbTextCompare) > 0

        Case "DURABILITY"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, U("8010,4E45"), vbTextCompare) > 0

        Case "ENERGY"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, U("80FD,8017"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("6CB9,8017"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, "wltc", vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, "nedc", vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("5E38,6E29,6392,6C14,6392,653E"), vbTextCompare) > 0

        Case "EXHAUST"
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, U("5E38,6E29,6392,6C14,6392,653E"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("6392,6C14,6392,653E"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("6392,6C14"), vbTextCompare) > 0 Or _
                InStr(1, normalizedTitleText, U("5E38,6E29,80FD,8017"), vbTextCompare) > 0

        Case Else
            IsRecordTitleTextForReport = _
                InStr(1, normalizedTitleText, _
                    NormalizeRecordTitleText(reportName), _
                    vbTextCompare) > 0
    End Select
End Function
Private Function NormalizeRecordTitleText( _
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

    NormalizeRecordTitleText = valueText
End Function

Private Function GetEffectiveReportOutputRange( _
    ByVal ws As Worksheet) As Range

    If ws Is Nothing Then Exit Function
    If ws.Visible <> xlSheetVisible Then Exit Function

    Set GetEffectiveReportOutputRange = GetReportOutputRangeIgnoringVisibility(ws)
End Function

' 与 GetEffectiveReportOutputRange 取值口径相同，但不看工作表可见性。
' 只供"这张工作表是不是设置表某一行配置的报告"这类身份识别使用：
' 隐藏报告不参与校对与出具，但必须先认出来才能按"不需生成"跳过。
Private Function GetReportOutputRangeIgnoringVisibility( _
    ByVal ws As Worksheet) As Range

    Dim printAreaText As String
    Dim outputRange As Range

    On Error GoTo InvalidOutputRange

    If ws Is Nothing Then Exit Function

    printAreaText = Trim$(ws.PageSetup.PrintArea)
    If printAreaText <> vbNullString Then
        Set outputRange = ws.Range(printAreaText)
    End If

    ' When no explicit PrintArea is configured, Excel prints the used range.
    ' Treat that as the effective Page Layout output area.
    If outputRange Is Nothing Then Set outputRange = ws.UsedRange
    If outputRange Is Nothing Then Exit Function

    Set GetReportOutputRangeIgnoringVisibility = outputRange
    Exit Function

InvalidOutputRange:
    Set GetReportOutputRangeIgnoringVisibility = Nothing
End Function

Private Function IsRangeEligibleForReportOutput( _
    ByVal ws As Worksheet, _
    ByVal targetRange As Range) As Boolean

    If ws Is Nothing Then Exit Function
    If ws.Visible <> xlSheetVisible Then Exit Function

    IsRangeEligibleForReportOutput = _
        IsRangeEligibleForReportOutputIgnoringVisibility(ws, targetRange)
End Function

' 同上：只在隐藏报告的身份识别链路里使用，不放宽校对与出具的可见性要求
Private Function IsRangeEligibleForReportOutputIgnoringVisibility( _
    ByVal ws As Worksheet, _
    ByVal targetRange As Range) As Boolean

    Dim outputRange As Range
    Dim checkArea As Range
    Dim overlapRange As Range

    On Error GoTo InvalidRange

    If ws Is Nothing Then Exit Function
    If targetRange Is Nothing Then Exit Function

    Set checkArea = targetRange
    If targetRange.MergeCells Then Set checkArea = targetRange.MergeArea

    Set outputRange = GetReportOutputRangeIgnoringVisibility(ws)
    If outputRange Is Nothing Then Exit Function

    Set overlapRange = Intersect(checkArea, outputRange)
    If overlapRange Is Nothing Then Exit Function

    ' A field that only partly overlaps the Page Layout output area is not a
    ' complete report field. It must not be used to validate or block export.
    If overlapRange.Cells.Count <> checkArea.Cells.Count Then Exit Function

    If AreaHasHiddenRowsOrColumns(checkArea) Then Exit Function

    IsRangeEligibleForReportOutputIgnoringVisibility = True
    Exit Function

InvalidRange:
    IsRangeEligibleForReportOutputIgnoringVisibility = False
End Function

Private Function IsAddressEligibleForReportOutput( _
    ByVal ws As Worksheet, _
    ByVal cellAddress As String) As Boolean

    Dim targetRange As Range

    If Trim$(cellAddress) = vbNullString Then Exit Function

    On Error GoTo InvalidAddress
    Set targetRange = ws.Range(cellAddress)
    IsAddressEligibleForReportOutput = _
        IsRangeEligibleForReportOutput(ws, targetRange)
    Exit Function

InvalidAddress:
    IsAddressEligibleForReportOutput = False
End Function

Private Sub KeepProofAddressOnlyWhenOutputVisible( _
    ByVal ws As Worksheet, _
    ByRef cellAddress As String)

    If cellAddress = vbNullString Then Exit Sub

    If Not IsAddressEligibleForReportOutput(ws, cellAddress) Then
        cellAddress = vbNullString
    End If
End Sub

Private Function GetPrintableSearchRange(ByVal ws As Worksheet) As Range

    Set GetPrintableSearchRange = GetEffectiveReportOutputRange(ws)
End Function

Private Function EscapeExcelFindText(ByVal valueText As String) As String

    valueText = Replace(valueText, "~", "~~")
    valueText = Replace(valueText, "*", "~*")
    valueText = Replace(valueText, "?", "~?")
    EscapeExcelFindText = valueText
End Function

Private Function GetPrintedPageNumberForCell( _
    ByVal ws As Worksheet, _
    ByVal targetCell As Range) As Long

    Dim previousSheet As Object
    Dim previousView As Long
    Dim oldVisibility As XlSheetVisibility
    Dim horizontalBreak As HPageBreak
    Dim verticalBreak As VPageBreak
    Dim rowPageIndex As Long
    Dim columnPageIndex As Long
    Dim rowPageCount As Long
    Dim columnPageCount As Long

    On Error GoTo SafeExit

    oldVisibility = ws.Visible
    If oldVisibility <> xlSheetVisible Then ws.Visible = xlSheetVisible

    Set previousSheet = ActiveSheet
    previousView = Application.ActiveWindow.View

    ws.Activate
    Application.ActiveWindow.View = xlPageBreakPreview
    DoEvents

    rowPageIndex = 1
    columnPageIndex = 1

    For Each horizontalBreak In ws.HPageBreaks
        If horizontalBreak.Location.Row <= targetCell.Row Then
            rowPageIndex = rowPageIndex + 1
        End If
    Next horizontalBreak

    For Each verticalBreak In ws.VPageBreaks
        If verticalBreak.Location.Column <= targetCell.Column Then
            columnPageIndex = columnPageIndex + 1
        End If
    Next verticalBreak

    rowPageCount = ws.HPageBreaks.Count + 1
    columnPageCount = ws.VPageBreaks.Count + 1

    If ws.PageSetup.Order = xlOverThenDown Then
        GetPrintedPageNumberForCell = _
            (rowPageIndex - 1) * columnPageCount + columnPageIndex
    Else
        GetPrintedPageNumberForCell = _
            (columnPageIndex - 1) * rowPageCount + rowPageIndex
    End If

SafeExit:
    On Error Resume Next
    Application.ActiveWindow.View = previousView
    If Not previousSheet Is Nothing Then previousSheet.Activate
    ws.Visible = oldVisibility
    On Error GoTo 0
End Function

Private Function FormatSinglePrintedPage(ByVal pageNumber As Long) As String

    If pageNumber > 0 Then
        FormatSinglePrintedPage = CStr(pageNumber)
    Else
        FormatSinglePrintedPage = U("672A,627E,5230")
    End If
End Function

Private Function BuildPrintedPageRange( _
    ByRef pageStarts() As Long, _
    ByVal itemIndex As Long, _
    ByVal totalPages As Long, _
    ByVal maxPagesPerProject As Long) As String

    Dim startPage As Long
    Dim nextStartPage As Long
    Dim endPage As Long
    Dim otherIndex As Long

    If maxPagesPerProject < MIN_RECORD_FORM_PAGES_PER_PROJECT Or _
       maxPagesPerProject > MAX_RECORD_FORM_PAGE_LIMIT Then
        maxPagesPerProject = DEFAULT_RECORD_FORM_PAGES_PER_PROJECT
    End If

    startPage = pageStarts(itemIndex)
    If startPage <= 0 Then
        BuildPrintedPageRange = U("672A,627E,5230")
        Exit Function
    End If

    For otherIndex = LBound(pageStarts) To UBound(pageStarts)
        If pageStarts(otherIndex) > startPage Then
            If nextStartPage = 0 Or pageStarts(otherIndex) < nextStartPage Then
                nextStartPage = pageStarts(otherIndex)
            End If
        End If
    Next otherIndex

    If nextStartPage > 0 Then
        endPage = nextStartPage - 1
    ElseIf totalPages >= startPage Then
        endPage = totalPages
    Else
        endPage = startPage
    End If

    If endPage < startPage Then endPage = startPage

    ' V44: the per-project page cap is configurable on the print-settings
    ' sheet. Keeping a cap prevents an undetected following title from
    ' extending the displayed range across unrelated record forms.
    If endPage > startPage + maxPagesPerProject - 1 Then
        endPage = startPage + maxPagesPerProject - 1
    End If

    If endPage = startPage Then
        BuildPrintedPageRange = CStr(startPage)
    Else
        BuildPrintedPageRange = CStr(startPage) & "-" & CStr(endPage)
    End If
End Function

Private Function GetWorksheetPageCount(ByVal ws As Worksheet) As Long

    Dim previousSheet As Object
    Dim resultValue As Variant

    On Error GoTo SafeExit

    Set previousSheet = ActiveSheet
    ws.Activate
    DoEvents
    resultValue = Application.ExecuteExcel4Macro("GET.DOCUMENT(50)")

    If IsNumeric(resultValue) Then
        If CLng(resultValue) > 0 Then GetWorksheetPageCount = CLng(resultValue)
    End If

SafeExit:
    On Error Resume Next
    If Not previousSheet Is Nothing Then previousSheet.Activate
    On Error GoTo 0
End Function

Private Function NormalizePageSpecText(ByVal pageSpec As String) As String

    pageSpec = Trim$(pageSpec)
    pageSpec = Replace(pageSpec, " ", vbNullString)
    pageSpec = Replace(pageSpec, vbTab, vbNullString)
    pageSpec = Replace(pageSpec, U("FF0D"), "-")
    pageSpec = Replace(pageSpec, U("2013"), "-")
    pageSpec = Replace(pageSpec, U("2014"), "-")
    pageSpec = Replace(pageSpec, "~", "-")
    pageSpec = Replace(pageSpec, U("FF5E"), "-")
    pageSpec = Replace(pageSpec, U("81F3"), "-")
    pageSpec = Replace(pageSpec, U("FF0C"), ",")
    pageSpec = Replace(pageSpec, U("3001"), ",")
    pageSpec = Replace(pageSpec, ";", ",")
    pageSpec = Replace(pageSpec, U("FF1B"), ",")

    NormalizePageSpecText = pageSpec
End Function

Private Function TryParsePositiveLong( _
    ByVal valueText As String, _
    ByRef parsedValue As Long) As Boolean

    Dim numericValue As Double

    valueText = Trim$(valueText)
    If valueText = vbNullString Then Exit Function
    If Not IsNumeric(valueText) Then Exit Function

    numericValue = CDbl(valueText)
    If numericValue <> Fix(numericValue) Then Exit Function
    If numericValue < 1 Or numericValue > 32767 Then Exit Function

    parsedValue = CLng(numericValue)
    TryParsePositiveLong = True
End Function

Private Function ParsePageRange( _
    ByVal pageSpec As String, _
    ByRef fromPage As Long, _
    ByRef toPage As Long, _
    ByRef allPages As Boolean, _
    ByRef openEnded As Boolean, _
    ByRef errorText As String) As Boolean

    Dim normalizedText As String
    Dim separatorPosition As Long
    Dim leftText As String
    Dim rightText As String

    fromPage = 0
    toPage = 0
    allPages = False
    openEnded = False
    errorText = vbNullString

    normalizedText = NormalizePageSpecText(pageSpec)

    If normalizedText = vbNullString Or _
       StrComp(normalizedText, U("5168,90E8"), vbTextCompare) = 0 Or _
       StrComp(normalizedText, "ALL", vbTextCompare) = 0 Then
        allPages = True
        ParsePageRange = True
        Exit Function
    End If

    If InStr(1, normalizedText, ",", vbBinaryCompare) > 0 Or _
       InStr(1, normalizedText, U("FF0C"), vbBinaryCompare) > 0 Then
        errorText = U("4EC5,652F,6301,8FDE,7EED,9875,7801,8303,56F4,FF0C,4E0D,652F,6301,9017,53F7,5206,9694,7684,79BB,6563,9875,7801,3002")
        Exit Function
    End If

    If TryParsePositiveLong(normalizedText, fromPage) Then
        toPage = fromPage
        ParsePageRange = True
        Exit Function
    End If

    separatorPosition = InStr(1, normalizedText, "-", vbBinaryCompare)
    If separatorPosition = 0 Or _
       InStr(separatorPosition + 1, normalizedText, "-", vbBinaryCompare) > 0 Then
        errorText = U("9875,7801,683C,5F0F,65E0,6548,3002,8BF7,8F93,5165,201C,5168,90E8,201D,3001,5355,9875,5982,0033,3001,8303,56F4,5982,0031,002D,0033,FF0C,6216,4ECE,67D0,9875,5230,672B,9875,5982,0032,002D,3002")
        Exit Function
    End If

    leftText = Left$(normalizedText, separatorPosition - 1)
    rightText = Mid$(normalizedText, separatorPosition + 1)

    If leftText = vbNullString Then
        fromPage = 1
    ElseIf Not TryParsePositiveLong(leftText, fromPage) Then
        errorText = U("8D77,59CB,9875,5FC5,987B,662F,5927,4E8E,7B49,4E8E,0031,7684,6574,6570,3002")
        Exit Function
    End If

    If rightText = vbNullString Then
        openEnded = True
        ParsePageRange = True
        Exit Function
    End If

    If Not TryParsePositiveLong(rightText, toPage) Then
        errorText = U("7ED3,675F,9875,5FC5,987B,662F,5927,4E8E,7B49,4E8E,0031,7684,6574,6570,3002")
        Exit Function
    End If

    If toPage < fromPage Then
        errorText = U("7ED3,675F,9875,4E0D,80FD,5C0F,4E8E,8D77,59CB,9875,3002")
        Exit Function
    End If

    ParsePageRange = True
End Function

Private Sub AppendPageSegment( _
    ByRef fromPages() As Long, _
    ByRef toPages() As Long, _
    ByRef segmentCount As Long, _
    ByVal fromPage As Long, _
    ByVal toPage As Long)

    segmentCount = segmentCount + 1

    If segmentCount = 1 Then
        ReDim fromPages(1 To 1)
        ReDim toPages(1 To 1)
    Else
        ReDim Preserve fromPages(1 To segmentCount)
        ReDim Preserve toPages(1 To segmentCount)
    End If

    fromPages(segmentCount) = fromPage
    toPages(segmentCount) = toPage
End Sub

Private Function BuildNormalizedPageSpec( _
    ByRef fromPages() As Long, _
    ByRef toPages() As Long, _
    ByVal segmentCount As Long) As String

    Dim segmentIndex As Long
    Dim onePart As String
    Dim resultText As String

    For segmentIndex = 1 To segmentCount
        If toPages(segmentIndex) = 0 Then
            onePart = CStr(fromPages(segmentIndex)) & "-"
        ElseIf fromPages(segmentIndex) = toPages(segmentIndex) Then
            onePart = CStr(fromPages(segmentIndex))
        Else
            onePart = CStr(fromPages(segmentIndex)) & "-" & CStr(toPages(segmentIndex))
        End If

        If resultText <> vbNullString Then resultText = resultText & ","
        resultText = resultText & onePart
    Next segmentIndex

    BuildNormalizedPageSpec = resultText
End Function

Private Function ParsePageSelection( _
    ByVal pageSpec As String, _
    ByVal pageCount As Long, _
    ByRef fromPages() As Long, _
    ByRef toPages() As Long, _
    ByRef segmentCount As Long, _
    ByRef allPages As Boolean, _
    ByRef normalizedSpec As String, _
    ByRef errorText As String) As Boolean

    Dim normalizedText As String
    Dim pageTokens As Variant
    Dim tokenIndex As Long
    Dim tokenText As String
    Dim oneFrom As Long
    Dim oneTo As Long
    Dim oneAll As Boolean
    Dim oneOpenEnded As Boolean
    Dim oneError As String
    Dim selectedPages() As Boolean
    Dim pageIndex As Long
    Dim runStart As Long
    Dim runEnd As Long

    Erase fromPages
    Erase toPages
    segmentCount = 0
    allPages = False
    normalizedSpec = vbNullString
    errorText = vbNullString

    normalizedText = NormalizePageSpecText(pageSpec)

    If normalizedText = vbNullString Or _
       StrComp(normalizedText, U("5168,90E8"), vbTextCompare) = 0 Or _
       StrComp(normalizedText, "ALL", vbTextCompare) = 0 Then
        allPages = True
        normalizedSpec = U("5168,90E8")
        ParsePageSelection = True
        Exit Function
    End If

    pageTokens = Split(normalizedText, ",")
    If pageCount > 0 Then ReDim selectedPages(1 To pageCount)

    For tokenIndex = LBound(pageTokens) To UBound(pageTokens)
        tokenText = Trim$(CStr(pageTokens(tokenIndex)))

        If tokenText = vbNullString Then
            errorText = U("9875,7801,8303,56F4,4E2D,5B58,5728,7A7A,9879,FF0C,8BF7,68C0,67E5,8FDE,7EED,9017,53F7,6216,672B,5C3E,9017,53F7,3002")
            Exit Function
        End If

        If StrComp(tokenText, U("5168,90E8"), vbTextCompare) = 0 Or _
           StrComp(tokenText, "ALL", vbTextCompare) = 0 Then
            errorText = U("201C,5168,90E8,201D,4E0D,80FD,4E0E,5176,4ED6,9875,7801,6DF7,5408,4F7F,7528,3002")
            Exit Function
        End If

        If Not ParsePageRange(tokenText, oneFrom, oneTo, oneAll, oneOpenEnded, oneError) Then
            errorText = U("7B2C") & CStr(tokenIndex + 1) & _
                U("9879,201C") & tokenText & U("201D,FF1A") & oneError
            Exit Function
        End If

        If pageCount > 0 Then
            If oneFrom > pageCount Or _
               (Not oneOpenEnded And oneTo > pageCount) Then
                errorText = U("7B2C") & CStr(tokenIndex + 1) & _
                    U("9879,201C") & tokenText & _
                    U("201D,8D85,51FA,603B,9875,6570") & _
                    CStr(pageCount) & U("9875,3002")
                Exit Function
            End If

            If oneOpenEnded Then oneTo = pageCount

            For pageIndex = oneFrom To oneTo
                selectedPages(pageIndex) = True
            Next pageIndex
        Else
            If oneOpenEnded Then oneTo = 0
            AppendPageSegment fromPages, toPages, segmentCount, oneFrom, oneTo
        End If
    Next tokenIndex

    If pageCount > 0 Then
        pageIndex = 1

        Do While pageIndex <= pageCount
            If selectedPages(pageIndex) Then
                runStart = pageIndex
                runEnd = pageIndex

                Do While runEnd < pageCount
                    If Not selectedPages(runEnd + 1) Then Exit Do
                    runEnd = runEnd + 1
                Loop

                AppendPageSegment fromPages, toPages, segmentCount, runStart, runEnd
                pageIndex = runEnd + 1
            Else
                pageIndex = pageIndex + 1
            End If
        Loop
    End If

    If segmentCount = 0 Then
        errorText = U("9875,7801,8303,56F4,6CA1,6709,5305,542B,4EFB,4F55,6709,6548,9875,9762,3002")
        Exit Function
    End If

    normalizedSpec = BuildNormalizedPageSpec(fromPages, toPages, segmentCount)
    ParsePageSelection = True
End Function

Public Sub SelectManualPrintRangeForRow()
    MsgBox U("0056,0031,0038,652F,6301,5728,201C,9875,7801,8303,56F4,201D,5217,8F93,5165,591A,6BB5,9875,7801,FF0C,4F8B,5982,0031,002D,0033,002C,0035,002C,0037,002D,0039,3002,53EF,4F7F,7528,4E2D,6587,6216,82F1,6587,9017,53F7,FF0C,91CD,590D,9875,7801,81EA,52A8,53BB,91CD,3002"), vbInformation
End Sub

Public Sub ClearManualPrintRangeForRow()

    Dim panelWs As Worksheet
    Dim callerName As String
    Dim rowIndex As Long

    If Not WorksheetExists(ThisWorkbook, MANUAL_PRINT_SHEET) Then Exit Sub

    Set panelWs = ThisWorkbook.Worksheets(MANUAL_PRINT_SHEET)
    callerName = CStr(Application.Caller)

    If Left$(callerName, Len(MANUAL_PRINT_ROW_CLEAR_PREFIX)) <> MANUAL_PRINT_ROW_CLEAR_PREFIX Then Exit Sub

    rowIndex = CLng(Mid$(callerName, Len(MANUAL_PRINT_ROW_CLEAR_PREFIX) + 1))
    panelWs.Cells(rowIndex, "D").Value = U("5426")
    WriteManualPrintPageSpec panelWs.Cells(rowIndex, "E"), U("5168,90E8")
    panelWs.Cells(rowIndex, "F").Value = 1
    panelWs.Cells(rowIndex, "G").Value = U("5DF2,91CD,7F6E")
End Sub

Private Function IsAllPagesPrintSpec(ByVal pageSpec As String) As Boolean

    Dim normalizedText As String

    normalizedText = NormalizePageSpecText(pageSpec)
    IsAllPagesPrintSpec = _
        (normalizedText = vbNullString Or _
         StrComp(normalizedText, U("5168,90E8"), vbTextCompare) = 0 Or _
         StrComp(normalizedText, "ALL", vbTextCompare) = 0)
End Function

Private Sub RefreshSelectedManualPrintPageCountsFast( _
    ByVal wb As Workbook, _
    ByVal panelWs As Worksheet, _
    ByRef refreshLog As String)

    Dim lastRow As Long
    Dim rowIndex As Long
    Dim sheetName As String
    Dim pageSpec As String
    Dim pageCount As Long

    refreshLog = vbNullString
    lastRow = panelWs.Cells(panelWs.Rows.Count, "I").End(xlUp).Row

    ' Full-sheet preview does not need a page count. Only custom page ranges
    ' are repaginated, and only for the sheets actually selected by the user.
    For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
        If Trim$(CStr(panelWs.Cells(rowIndex, "D").Value2)) = U("662F") Then
            sheetName = Trim$(CStr(panelWs.Cells(rowIndex, "I").Value2))
            pageSpec = ReadManualPrintPageSpec(panelWs.Cells(rowIndex, "E"))

            If Not IsAllPagesPrintSpec(pageSpec) Then
                If WorksheetExists(wb, sheetName) Then
                    pageCount = GetManualPrintPageCount(wb.Worksheets(sheetName))
                    If pageCount > 0 Then
                        panelWs.Cells(rowIndex, "C").Value2 = pageCount
                    Else
                        panelWs.Cells(rowIndex, "C").Value = U("672A,77E5")
                        AppendLog refreshLog, _
                            sheetName & U("FF1A,65E0,6CD5,83B7,53D6,6253,5370,603B,9875,6570,3002")
                    End If
                End If
            End If
        End If
    Next rowIndex
End Sub

Private Sub PreviewEnabledFullSheetsSeparately( _
    ByVal wb As Workbook, _
    ByVal panelWs As Worksheet, _
    ByVal selectedPrinter As String)

    Dim lastRow As Long
    Dim rowIndex As Long
    Dim sheetName As String
    Dim copiesCount As Long
    Dim sourceWs As Worksheet
    Dim previousSheet As Object
    Dim originalVisibility As XlSheetVisibility
    Dim sheetMadeVisible As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    lastRow = panelWs.Cells(panelWs.Rows.Count, "I").End(xlUp).Row
    Set previousSheet = ActiveSheet

    On Error GoTo PreviewFailed

    ' V63: preview each selected whole worksheet as an independent job.
    ' PrintOut Preview:=True is modal; after the user closes one preview,
    ' the next selected worksheet opens in its own preview window.
    For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
        If Trim$(CStr(panelWs.Cells(rowIndex, "D").Value2)) = U("662F") Then
            sheetName = Trim$(CStr(panelWs.Cells(rowIndex, "I").Value2))
            copiesCount = CLng(panelWs.Cells(rowIndex, "F").Value2)
            Set sourceWs = wb.Worksheets(sheetName)

            originalVisibility = sourceWs.Visible
            sheetMadeVisible = (sourceWs.Visible <> xlSheetVisible)
            If sheetMadeVisible Then sourceWs.Visible = xlSheetVisible

            ApplyManualPrintScale sourceWs
            sourceWs.Activate
            Application.ScreenUpdating = True
            sourceWs.PrintOut Copies:=1, Preview:=True, Collate:=True
            Application.ScreenUpdating = False

            AppendPrintAudit wb, selectedPrinter, sourceWs.Name, _
                U("5168,90E8"), copiesCount, U("9884,89C8,5B8C,6210"), vbNullString

            panelWs.Activate
            If sheetMadeVisible Then sourceWs.Visible = originalVisibility

            sheetMadeVisible = False
            Set sourceWs = Nothing
        End If
    Next rowIndex

    If Not previousSheet Is Nothing Then previousSheet.Activate
    Exit Sub

PreviewFailed:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    On Error Resume Next
    If Not sourceWs Is Nothing Then
        If sheetMadeVisible Then sourceWs.Visible = originalVisibility
    End If
    panelWs.Activate
    If Not previousSheet Is Nothing Then previousSheet.Activate
    On Error GoTo 0

    Err.Raise failureNumber, failureSource, failureText
End Sub

Public Sub ValidateManualPrintSettings()

    Dim validationLog As String

    If ValidateManualPrintSettingsInternal(ThisWorkbook, validationLog) Then
        MsgBox U("6253,5370,8BBE,7F6E,6821,9A8C,901A,8FC7,3002"), vbInformation
    Else
        MsgBox U("6253,5370,8BBE,7F6E,5B58,5728,95EE,9898,FF1A") & vbCrLf & vbCrLf & validationLog, vbExclamation
    End If
End Sub

Private Function IsValidPrintCopyCount(ByVal copiesValue As Variant) As Boolean

    Dim numericValue As Double

    If Not IsNumeric(copiesValue) Then Exit Function
    numericValue = CDbl(copiesValue)
    If numericValue <> Fix(numericValue) Then Exit Function
    If numericValue < 1 Or numericValue > 99 Then Exit Function

    IsValidPrintCopyCount = True
End Function

Private Function ValidateManualPrintSettingsInternal( _
    ByVal wb As Workbook, _
    ByRef validationLog As String) As Boolean

    Dim panelWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim sheetName As String
    Dim printFlag As String
    Dim pageSpec As String
    Dim copiesValue As Variant
    Dim pageCountValue As Variant
    Dim pageCount As Long
    Dim fromPages() As Long
    Dim toPages() As Long
    Dim segmentCount As Long
    Dim allPages As Boolean
    Dim normalizedSpec As String
    Dim parseError As String
    Dim enabledCount As Long

    validationLog = vbNullString

    If Not WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        validationLog = U("5C1A,672A,521B,5EFA,6253,5370,8BBE,7F6E,754C,9762,3002")
        Exit Function
    End If

    Set panelWs = wb.Worksheets(MANUAL_PRINT_SHEET)
    lastRow = panelWs.Cells(panelWs.Rows.Count, "I").End(xlUp).Row

    For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
        sheetName = Trim$(CStr(panelWs.Cells(rowIndex, "I").Value))
        printFlag = Trim$(CStr(panelWs.Cells(rowIndex, "D").Value))

        If sheetName <> vbNullString Then
            If printFlag = U("662F") Then
                enabledCount = enabledCount + 1
                pageSpec = ReadManualPrintPageSpec(panelWs.Cells(rowIndex, "E"))
                copiesValue = panelWs.Cells(rowIndex, "F").Value
                pageCountValue = panelWs.Cells(rowIndex, "C").Value
                pageCount = 0
                If IsNumeric(pageCountValue) Then pageCount = CLng(pageCountValue)

                If Not WorksheetExists(wb, sheetName) Then
                    panelWs.Cells(rowIndex, "G").Value = U("5DE5,4F5C,8868,4E0D,5B58,5728")
                    AppendLog validationLog, sheetName & U("FF1A,5DE5,4F5C,8868,4E0D,5B58,5728,3002")
                ElseIf Not IsAllowedManualPrintSheetName(sheetName) Then
                    panelWs.Cells(rowIndex, "G").Value = U("4E0D,5141,8BB8,6253,5370")
                    AppendLog validationLog, sheetName & U("FF1A,8BE5,5DE5,4F5C,8868,4E0D,5728,5141,8BB8,6253,5370,8303,56F4,5185,3002")
                ElseIf Not ParsePageSelection( _
                    pageSpec, pageCount, fromPages, toPages, segmentCount, _
                    allPages, normalizedSpec, parseError) Then
                    panelWs.Cells(rowIndex, "G").Value = U("9875,7801,65E0,6548")
                    AppendLog validationLog, sheetName & U("FF1A") & parseError
                ElseIf (Not allPages) And pageCount <= 0 Then
                    panelWs.Cells(rowIndex, "G").Value = U("603B,9875,6570,672A,77E5")
                    AppendLog validationLog, _
                        sheetName & U("FF1A,65E0,6CD5,83B7,53D6,603B,9875,6570,FF0C,8BF7,68C0,67E5,6253,5370,673A,548C,9875,9762,8BBE,7F6E,3002")
                ElseIf Not IsValidPrintCopyCount(copiesValue) Then
                    panelWs.Cells(rowIndex, "G").Value = U("4EFD,6570,65E0,6548")
                    AppendLog validationLog, sheetName & U("FF1A,6253,5370,4EFD,6570,5FC5,987B,4E3A,0031,81F3,0039,0039,4E4B,95F4,7684,6574,6570,3002")
                Else
                    WriteManualPrintPageSpec panelWs.Cells(rowIndex, "E"), normalizedSpec
                    panelWs.Cells(rowIndex, "G").Value = U("8BBE,7F6E,6709,6548")
                End If
            Else
                panelWs.Cells(rowIndex, "G").Value = U("4E0D,6253,5370")
            End If
        End If
    Next rowIndex

    If enabledCount = 0 Then
        AppendLog validationLog, U("6CA1,6709,9009,62E9,4EFB,4F55,9700,8981,6253,5370,7684,5DE5,4F5C,8868,3002")
    End If

    ValidateManualPrintSettingsInternal = (validationLog = vbNullString)
End Function

Public Sub SelectPrinterForManualJobs()

    On Error GoTo ErrorHandler

    If Application.Dialogs(xlDialogPrinterSetup).Show Then
        MsgBox U("5DF2,9009,62E9,6253,5370,673A,FF1A") & vbCrLf & _
               Application.ActivePrinter, vbInformation
    End If
    Exit Sub

ErrorHandler:
    MsgBox U("6253,5370,673A,9009,62E9,5931,8D25,FF1A") & vbCrLf & _
           Err.Description, vbCritical
End Sub

Public Sub ChoosePrinter()
    SelectPrinterForManualJobs
End Sub

Public Sub PreviewConfiguredPrintJobs()
    RunConfiguredManualPrintJobs True
End Sub

Public Sub PrintConfiguredSpecialSheets()
    RunConfiguredManualPrintJobs False
End Sub

Public Sub PrintSelectedSpecialSheets()
    PrintConfiguredSpecialSheets
End Sub

Private Sub RunConfiguredManualPrintJobs(ByVal previewOnly As Boolean)

    Dim wb As Workbook
    Dim panelWs As Worksheet
    Dim sourceWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim sheetName As String
    Dim pageSpec As String
    Dim copiesCount As Long
    Dim validationLog As String
    Dim summaryText As String
    Dim jobCount As Long
    Dim pageCount As Long
    Dim fromPages() As Long
    Dim toPages() As Long
    Dim segmentCount As Long
    Dim allPages As Boolean
    Dim normalizedSpec As String
    Dim parseError As String
    Dim restoreWs As Worksheet
    Dim restoreVisibility As XlSheetVisibility
    Dim failureText As String
    Dim selectedPrinter As String
    Dim previewPrinter As String
    Dim currentFingerprint As String
    Dim previewFingerprint As String
    Dim currentJobStarted As Boolean
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim recordFormPreparationLog As String
    Dim fastPageCountLog As String
    Dim allPreviewJobsAreFullSheets As Boolean

    On Error GoTo ErrorHandler

    Set wb = ThisWorkbook
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    Application.EnableEvents = False
    Application.StatusBar = U("6B63,5728,51C6,5907,5FEB,901F,6253,5370,9884,89C8,2026")

    ' V60: printer selection is handled by the dedicated Select Printer button.
    ' Reopening the printer dialog for every preview caused an unnecessary delay.
    On Error Resume Next
    selectedPrinter = Trim$(CStr(Application.ActivePrinter))
    On Error GoTo ErrorHandler

    If selectedPrinter = vbNullString Then
        If Not Application.Dialogs(xlDialogPrinterSetup).Show Then GoTo CleanExit
        selectedPrinter = Application.ActivePrinter
    End If

    If Not PrepareRecordFormForOutput(wb, recordFormPreparationLog) Then
        Application.ScreenUpdating = True
        If MsgBox( _
            U("65B0,8BB0,5F55,5355,51C6,5907,5931,8D25,FF1A") & vbCrLf & _
            BuildLogPreview(recordFormPreparationLog) & vbCrLf & vbCrLf & _
            U("9053,8DEF,963B,529B,81EA,52A8,586B,5145,672A,5B8C,6210,FF0C,662F,5426,4ECD,7EE7,7EED,6253,5370,FF1F"), _
            vbExclamation + vbYesNo + vbDefaultButton2) = vbNo Then
            GoTo CleanExit
        End If
        Application.ScreenUpdating = oldScreenUpdating
    End If

    ' V60: keep the existing settings panel. The old path rebuilt the report
    ' page index on every preview and repeatedly entered Page Break Preview.
    If Not WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        RefreshManualPrintSettings False
    End If

    If Not WorksheetExists(wb, MANUAL_PRINT_SHEET) Then
        Err.Raise vbObjectError + 1730, , _
            U("5C1A,672A,521B,5EFA,6253,5370,8BBE,7F6E,754C,9762,3002")
    End If

    Set panelWs = wb.Worksheets(MANUAL_PRINT_SHEET)

    ' Only custom page ranges need a fresh page count. Full-sheet previews are
    ' sent directly to the printer driver without a separate pagination pass.
    RefreshSelectedManualPrintPageCountsFast wb, panelWs, fastPageCountLog
    If fastPageCountLog <> vbNullString Then
        Err.Raise vbObjectError + 1731, , BuildLogPreview(fastPageCountLog)
    End If

    If Not ValidateManualPrintSettingsInternal(wb, validationLog) Then
        MsgBox U("6253,5370,8BBE,7F6E,5B58,5728,95EE,9898,FF1A") & vbCrLf & vbCrLf & validationLog, vbExclamation
        panelWs.Activate
        GoTo CleanExit
    End If

    lastRow = panelWs.Cells(panelWs.Rows.Count, "I").End(xlUp).Row
    currentFingerprint = BuildManualPrintJobFingerprint(panelWs, selectedPrinter)
    allPreviewJobsAreFullSheets = previewOnly

    For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
        If Trim$(CStr(panelWs.Cells(rowIndex, "D").Value)) = U("662F") Then
            sheetName = Trim$(CStr(panelWs.Cells(rowIndex, "I").Value))
            pageSpec = ReadManualPrintPageSpec(panelWs.Cells(rowIndex, "E"))
            copiesCount = CLng(panelWs.Cells(rowIndex, "F").Value)
            jobCount = jobCount + 1
            summaryText = summaryText & sheetName & "  " & U("9875,7801,FF1A") & pageSpec & "  x" & CStr(copiesCount) & vbCrLf

            If Not IsAllPagesPrintSpec(pageSpec) Then
                allPreviewJobsAreFullSheets = False
            End If
        End If
    Next rowIndex

    If Not previewOnly Then
        previewPrinter = Trim$(CStr(panelWs.Range("J2").Value2))
        previewFingerprint = Trim$(CStr(panelWs.Range("J3").Value2))

        If StrComp(previewPrinter, selectedPrinter, vbTextCompare) <> 0 Or _
           StrComp(previewFingerprint, currentFingerprint, vbBinaryCompare) <> 0 Then

            MsgBox U("5F53,524D,6253,5370,673A,6216,6253,5370,8303,56F4,4E0E,6700,8FD1,4E00,6B21,9884,89C8,4E0D,4E00,81F4,3002") & _
                   vbCrLf & U("8BF7,4F7F,7528,5F53,524D,6253,5370,673A,548C,5F53,524D,8BBE,7F6E,5148,6267,884C,201C,6253,5370,9884,89C8,201D,FF0C,786E,8BA4,65E0,8BEF,540E,518D,5F00,59CB,6253,5370,3002"), _
                   vbExclamation, U("9700,8981,91CD,65B0,9884,89C8")
            GoTo CleanExit
        End If

        If MsgBox(U("5373,5C06,6253,5370,4EE5,4E0B,5185,5BB9,FF1A") & vbCrLf & vbCrLf & _
                  summaryText & vbCrLf & _
                  U("5F53,524D,6253,5370,673A,FF1A") & vbCrLf & _
                  selectedPrinter & vbCrLf & vbCrLf & _
                  U("662F,5426,53D1,9001,5230,4EE5,4E0A,6253,5370,673A,FF1F"), _
                  vbQuestion + vbYesNo, U("786E,8BA4,6253,5370")) = vbNo Then GoTo CleanExit
    End If

    Application.ScreenUpdating = False

    ' V63: when the selected jobs are whole worksheets, keep the fast path but
    ' open parameter, cover and new-record-form as separate preview windows.
    If allPreviewJobsAreFullSheets Then
        PreviewEnabledFullSheetsSeparately wb, panelWs, selectedPrinter

        panelWs.Range("J2").Value = selectedPrinter
        panelWs.Range("J3").Value = currentFingerprint
        MsgBox U("6253,5370,9884,89C8,5DF2,5B8C,6210,FF0C,5DF2,8BB0,5F55,5F53,524D,6253,5370,673A,548C,6253,5370,8303,56F4,3002"), _
               vbInformation
        GoTo CleanExit
    End If

    For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
        If Trim$(CStr(panelWs.Cells(rowIndex, "D").Value)) = U("662F") Then
            sheetName = Trim$(CStr(panelWs.Cells(rowIndex, "I").Value))
            pageSpec = ReadManualPrintPageSpec(panelWs.Cells(rowIndex, "E"))
            copiesCount = CLng(panelWs.Cells(rowIndex, "F").Value)
            currentJobStarted = True

            Set sourceWs = wb.Worksheets(sheetName)

            ' A hidden report sheet cannot be activated or printed, so it is
            ' shown for the duration of its own job only.
            If sourceWs.Visible <> xlSheetVisible Then
                Set restoreWs = sourceWs
                restoreVisibility = sourceWs.Visible
                sourceWs.Visible = xlSheetVisible
            End If

            pageCount = 0
            If IsNumeric(panelWs.Cells(rowIndex, "C").Value2) Then
                pageCount = CLng(panelWs.Cells(rowIndex, "C").Value2)
            End If

            If Not ParsePageSelection( _
                pageSpec, pageCount, fromPages, toPages, segmentCount, _
                allPages, normalizedSpec, parseError) Then
                Err.Raise vbObjectError + 1717, , _
                    sheetName & U("FF1A,9875,7801,8303,56F4,65E0,6548,3002")
            End If

            WriteManualPrintPageSpec panelWs.Cells(rowIndex, "E"), normalizedSpec
            sourceWs.Activate
            Application.ScreenUpdating = True

            If Not previewOnly Then
                AppendPrintAudit wb, selectedPrinter, sheetName, normalizedSpec, _
                    copiesCount, U("5F00,59CB,53D1,9001"), vbNullString
            End If

            PrintWorksheetByPageSelection sourceWs, fromPages, toPages, _
                segmentCount, allPages, copiesCount, previewOnly

            If previewOnly Then
                AppendPrintAudit wb, selectedPrinter, sheetName, normalizedSpec, _
                    copiesCount, U("9884,89C8,5B8C,6210"), vbNullString
            Else
                AppendPrintAudit wb, selectedPrinter, sheetName, normalizedSpec, _
                    copiesCount, U("5DF2,53D1,9001,5230,6253,5370,673A"), vbNullString
            End If

            Application.ScreenUpdating = False
            currentJobStarted = False

            If Not restoreWs Is Nothing Then
                restoreWs.Visible = restoreVisibility
                Set restoreWs = Nothing
            End If
        End If
    Next rowIndex

    Application.ScreenUpdating = True
    panelWs.Activate

    If previewOnly Then
        panelWs.Range("J2").Value = selectedPrinter
        panelWs.Range("J3").Value = currentFingerprint
        MsgBox U("6253,5370,9884,89C8,5DF2,5B8C,6210,FF0C,5DF2,8BB0,5F55,5F53,524D,6253,5370,673A,548C,6253,5370,8303,56F4,3002"), _
               vbInformation
    Else
        MsgBox U("6253,5370,4EFB,52A1,5DF2,53D1,9001,FF0C,5171") & CStr(jobCount) & U("4E2A,5DE5,4F5C,8868,3002"), vbInformation
    End If

CleanExit:
    On Error Resume Next
    If Not panelWs Is Nothing Then RestoreManualPrintPanelAfterOutput panelWs
    Application.StatusBar = False
    Application.EnableEvents = oldEnableEvents
    Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0
    Exit Sub

ErrorHandler:
    failureText = Err.Description

    On Error Resume Next
    If currentJobStarted And Not previewOnly Then
        AppendPrintAudit ThisWorkbook, selectedPrinter, sheetName, pageSpec, _
            copiesCount, U("53D1,9001,5931,8D25"), failureText
    End If
    If Not restoreWs Is Nothing Then restoreWs.Visible = restoreVisibility
    Application.StatusBar = False
    Application.EnableEvents = oldEnableEvents
    Application.ScreenUpdating = oldScreenUpdating
    If WorksheetExists(ThisWorkbook, MANUAL_PRINT_SHEET) Then
        Set panelWs = ThisWorkbook.Worksheets(MANUAL_PRINT_SHEET)
        RestoreManualPrintPanelAfterOutput panelWs
    End If
    On Error GoTo 0

    MsgBox U("6253,5370,64CD,4F5C,5931,8D25,FF1A") & vbCrLf & failureText, vbCritical
End Sub

Private Function BuildManualPrintJobFingerprint( _
    ByVal panelWs As Worksheet, _
    ByVal printerName As String) As String

    Dim lastRow As Long
    Dim rowIndex As Long
    Dim fingerprintText As String

    fingerprintText = Trim$(printerName)
    lastRow = panelWs.Cells(panelWs.Rows.Count, "I").End(xlUp).Row

    For rowIndex = FIRST_MANUAL_PRINT_ROW To lastRow
        If Trim$(CStr(panelWs.Cells(rowIndex, "D").Value2)) = U("662F") Then
            fingerprintText = fingerprintText & vbLf & _
                LCase$(Trim$(CStr(panelWs.Cells(rowIndex, "I").Value2))) & "|" & _
                Trim$(CStr(panelWs.Cells(rowIndex, "C").Value2)) & "|" & _
                ReadManualPrintPageSpec(panelWs.Cells(rowIndex, "E")) & "|" & _
                Trim$(CStr(panelWs.Cells(rowIndex, "F").Value2))
        End If
    Next rowIndex

    BuildManualPrintJobFingerprint = fingerprintText
End Function

Private Sub AppendPrintAudit( _
    ByVal wb As Workbook, _
    ByVal printerName As String, _
    ByVal sheetName As String, _
    ByVal pageSpec As String, _
    ByVal copiesCount As Long, _
    ByVal statusText As String, _
    ByVal detailText As String)

    Dim logWs As Worksheet
    Dim outputRow As Long

    If WorksheetExists(wb, PRINT_LOG_SHEET) Then
        Set logWs = wb.Worksheets(PRINT_LOG_SHEET)
    Else
        Set logWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        logWs.Name = PRINT_LOG_SHEET
        logWs.Range("A1:G1").Value = Array( _
            U("65F6,95F4"), U("6253,5370,673A"), U("5DE5,4F5C,8868"), _
            U("9875,7801,8303,56F4"), U("4EFD,6570"), U("72B6,6001"), U("8BE6,7EC6"))
        logWs.Range("A1:G1").Font.Bold = True
        logWs.Columns("A").ColumnWidth = 20
        logWs.Columns("B").ColumnWidth = 35
        logWs.Columns("C").ColumnWidth = 25
        logWs.Columns("D").ColumnWidth = 18
        logWs.Columns("E").ColumnWidth = 10
        logWs.Columns("F").ColumnWidth = 18
        logWs.Columns("G").ColumnWidth = 50
    End If

    outputRow = logWs.Cells(logWs.Rows.Count, "A").End(xlUp).Row + 1
    logWs.Cells(outputRow, "A").Value = Now
    logWs.Cells(outputRow, "A").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    logWs.Cells(outputRow, "B").Value = printerName
    logWs.Cells(outputRow, "C").Value = sheetName
    logWs.Cells(outputRow, "D").Value = pageSpec
    logWs.Cells(outputRow, "E").Value = copiesCount
    logWs.Cells(outputRow, "F").Value = statusText
    logWs.Cells(outputRow, "G").Value = detailText
End Sub

Private Sub PrintOnePageSegment( _
    ByVal ws As Worksheet, _
    ByVal fromPage As Long, _
    ByVal toPage As Long, _
    ByVal previewOnly As Boolean)

    If toPage = 0 Then
        ws.PrintOut From:=fromPage, Copies:=1, _
            Preview:=previewOnly, Collate:=True
    Else
        ws.PrintOut From:=fromPage, To:=toPage, Copies:=1, _
            Preview:=previewOnly, Collate:=True
    End If
End Sub

Private Sub PrintWorksheetByPageSelection( _
    ByVal ws As Worksheet, _
    ByRef fromPages() As Long, _
    ByRef toPages() As Long, _
    ByVal segmentCount As Long, _
    ByVal allPages As Boolean, _
    ByVal copiesCount As Long, _
    ByVal previewOnly As Boolean)

    Dim copyIndex As Long
    Dim segmentIndex As Long

    ApplyManualPrintScale ws

    If allPages Then
        If previewOnly Then
            ws.PrintOut Copies:=1, Preview:=True, Collate:=True
        Else
            ws.PrintOut Copies:=copiesCount, Preview:=False, Collate:=True
        End If
        Exit Sub
    End If

    If previewOnly Then
        For segmentIndex = 1 To segmentCount
            PrintOnePageSegment ws, fromPages(segmentIndex), _
                toPages(segmentIndex), True
        Next segmentIndex
    Else
        For copyIndex = 1 To copiesCount
            For segmentIndex = 1 To segmentCount
                PrintOnePageSegment ws, fromPages(segmentIndex), _
                    toPages(segmentIndex), False
            Next segmentIndex
        Next copyIndex
    End If
End Sub

Private Sub PrepareManualPrintToolbarBase(ByVal ws As Worksheet)

    On Error Resume Next

    ws.Rows("3").RowHeight = MANUAL_PRINT_TOOLBAR_ROW_HEIGHT

    With ws.Range("A3:H3")
        .Interior.Color = RGB(242, 246, 252)
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Color = RGB(190, 202, 218)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = RGB(190, 202, 218)
        .VerticalAlignment = xlCenter
    End With

    On Error GoTo 0
End Sub

Private Sub AddManualPrintPanelButton( _
    ByVal ws As Worksheet, _
    ByVal targetAddress As String, _
    ByVal buttonName As String, _
    ByVal captionText As String, _
    ByVal macroName As String)

    Dim targetRange As Range
    Dim buttonObject As Object

    Set targetRange = ws.Range(targetAddress)
    Set buttonObject = ws.Buttons.Add( _
        targetRange.Left + 2, targetRange.Top + 2, _
        targetRange.Width - 4, targetRange.Height - 4)

    With buttonObject
        .Name = buttonName
        .Caption = captionText
        .OnAction = WorkbookMacroName(macroName)
        .Font.Bold = True
    End With

    StyleAndPositionManualPrintPanelButton ws, buttonName
End Sub

Private Sub ApplyManualPrintPanelLayout(ByVal ws As Worksheet)

    PrepareManualPrintToolbarBase ws

    StyleAndPositionManualPrintPanelButton ws, MANUAL_PRINT_PANEL_PREFIX & "REFRESH"
    StyleAndPositionManualPrintPanelButton ws, MANUAL_PRINT_PANEL_PREFIX & "PRINTER"
    StyleAndPositionManualPrintPanelButton ws, MANUAL_PRINT_PANEL_PREFIX & "PREVIEW"
    StyleAndPositionManualPrintPanelButton ws, MANUAL_PRINT_PANEL_PREFIX & "PRINT"
    AlignManualPrintResetButtons ws
End Sub

Private Sub StyleAndPositionManualPrintPanelButton( _
    ByVal ws As Worksheet, _
    ByVal buttonName As String)

    Dim toolbarRange As Range
    Dim buttonObject As Object
    Dim buttonShape As Object
    Dim buttonIndex As Long
    Dim fillColor As Long
    Dim lineColor As Long
    Dim availableWidth As Double
    Dim buttonWidth As Double
    Dim buttonLeft As Double
    Dim buttonTop As Double
    Dim macroName As String

    On Error GoTo SafeExit

    Select Case buttonName
        Case MANUAL_PRINT_PANEL_PREFIX & "REFRESH"
            buttonIndex = 1
            fillColor = RGB(91, 112, 135)
            lineColor = RGB(70, 88, 108)
            macroName = "RefreshManualPrintSettings"

        Case MANUAL_PRINT_PANEL_PREFIX & "PRINTER"
            buttonIndex = 2
            fillColor = RGB(65, 105, 170)
            lineColor = RGB(48, 82, 139)
            macroName = "SelectPrinterForManualJobs"

        Case MANUAL_PRINT_PANEL_PREFIX & "PREVIEW"
            buttonIndex = 3
            fillColor = RGB(0, 122, 153)
            lineColor = RGB(0, 92, 116)
            macroName = "PreviewConfiguredPrintJobs"

        Case MANUAL_PRINT_PANEL_PREFIX & "PRINT"
            buttonIndex = 4
            fillColor = RGB(46, 125, 85)
            lineColor = RGB(34, 94, 64)
            macroName = "PrintConfiguredSpecialSheets"

        Case Else
            Exit Sub
    End Select

    Set toolbarRange = ws.Range("A3:H3")
    Set buttonObject = ws.Buttons(buttonName)

    availableWidth = toolbarRange.Width - _
        (MANUAL_PRINT_TOOLBAR_OUTER_MARGIN * 2#) - _
        (MANUAL_PRINT_TOOLBAR_BUTTON_GAP * 3#)
    buttonWidth = availableWidth / 4#
    buttonLeft = toolbarRange.Left + MANUAL_PRINT_TOOLBAR_OUTER_MARGIN + _
        ((buttonIndex - 1) * (buttonWidth + MANUAL_PRINT_TOOLBAR_BUTTON_GAP))
    buttonTop = toolbarRange.Top + _
        ((toolbarRange.Height - MANUAL_PRINT_TOOLBAR_BUTTON_HEIGHT) / 2#)

    With buttonObject
        ' V93: rebind workbook-qualified actions after Save As / rename.
        .OnAction = WorkbookMacroName(macroName)
        .Left = buttonLeft
        .Top = buttonTop
        .Width = buttonWidth
        .Height = MANUAL_PRINT_TOOLBAR_BUTTON_HEIGHT
        .Placement = xlFreeFloating
        .Display3DShading = False
        .Font.Name = "Microsoft YaHei"
        .Font.Size = MANUAL_PRINT_TOOLBAR_FONT_SIZE
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = fillColor
        .Border.Color = lineColor
    End With

    ' The underlying Shape receives the same fixed placement and colors.
    ' Some Office builds ignore one of the Form-control appearance properties,
    ' so applying both paths keeps the result consistent across Excel versions.
    Set buttonShape = ws.Shapes(buttonName)
    With buttonShape
        .Left = buttonLeft
        .Top = buttonTop
        .Width = buttonWidth
        .Height = MANUAL_PRINT_TOOLBAR_BUTTON_HEIGHT
        .Placement = xlFreeFloating
        .Fill.Visible = -1
        .Fill.Solid
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = -1
        .Line.ForeColor.RGB = lineColor
        .Line.Weight = 1.25
        .Shadow.Visible = 0
    End With

SafeExit:
    On Error GoTo 0
End Sub

Private Sub RestoreManualPrintPanelAfterOutput(ByVal panelWs As Worksheet)

    On Error Resume Next

    panelWs.Activate
    Application.ActiveWindow.View = xlNormalView
    Application.ActiveWindow.Zoom = 95
    ApplyManualPrintPanelLayout panelWs
    DoEvents

    On Error GoTo 0
End Sub

Private Sub AddManualPrintRowButton( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal columnLetter As String, _
    ByVal buttonName As String, _
    ByVal captionText As String, _
    ByVal macroName As String)

    Dim targetRange As Range
    Dim buttonObject As Object
    Dim buttonShape As Object
    Dim buttonLeft As Double
    Dim buttonTop As Double
    Dim buttonWidth As Double
    Dim buttonHeight As Double
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo ErrorHandler

    ' Set the final row height before reading the target geometry.  This avoids
    ' the common Excel behaviour where a form control stretches after the row
    ' is resized or after returning from Print Preview.
    ws.Rows(rowIndex).RowHeight = MANUAL_PRINT_DATA_ROW_HEIGHT
    Set targetRange = ws.Range(columnLetter & CStr(rowIndex))

    ' V92: the reset control must fill its H-column cell exactly.
    ' No side/top margin is retained, so the button edges coincide with the
    ' cell boundaries even after row/column resizing.
    buttonLeft = targetRange.Left
    buttonTop = targetRange.Top
    buttonWidth = targetRange.Width
    buttonHeight = targetRange.Height

    Set buttonObject = ws.Buttons.Add(buttonLeft, buttonTop, buttonWidth, buttonHeight)
    ' 在重命名前完成 Button 对象的基础设置；重命名后该对象引用在部分
    ' Excel 版本中会失效，后续可见文字统一通过 Shape 写入。
    With buttonObject
        .Caption = captionText
        .OnAction = WorkbookMacroName(macroName)
        .Font.Size = MANUAL_PRINT_ROW_BUTTON_FONT_SIZE
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .Placement = xlMoveAndSize
        .PrintObject = False
        On Error Resume Next
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        On Error GoTo ErrorHandler
    End With

    ' 某些 Excel 环境中，对新建表单按钮直接赋值 Button.Name
    ' 会触发 1004。通过其底层 Shape 命名可同步更新 Button 视图。
    Set buttonShape = ws.Shapes(CStr(buttonObject.Name))
    buttonShape.Name = buttonName

    ' Give the reset column a subtle card background and style the underlying
    ' form-control shape as a clear secondary/destructive action.
    targetRange.Interior.Color = RGB(252, 245, 245)

    Set buttonShape = ws.Shapes(buttonName)
    With buttonShape
        ' Shape 是实际渲染对象；在重命名后直接写入，避免显示“按钮 N”。
        .TextFrame.Characters.Text = captionText
        .OnAction = WorkbookMacroName(macroName)
        .Left = buttonLeft
        .Top = buttonTop
        .Width = buttonWidth
        .Height = buttonHeight
        .Placement = xlMoveAndSize
        .Fill.Visible = -1
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(192, 80, 77)
        .Line.Visible = -1
        .Line.ForeColor.RGB = RGB(139, 52, 50)
        .Line.Weight = 1.1
        .Shadow.Visible = 0
        On Error Resume Next
        .TextFrame2.VerticalAnchor = 3
        .TextFrame2.TextRange.ParagraphFormat.Alignment = 2
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        .TextFrame.VerticalAlignment = xlVAlignCenter
        On Error GoTo ErrorHandler
    End With
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description

    ' 创建链路任一步骤失败都删除刚创建的控件，不能遗留默认“按钮 N”。
    ' 直接使用对象引用，避免名称冲突时误删其他 Shape 或遗漏新按钮。
    On Error Resume Next
    If Not buttonObject Is Nothing Then buttonObject.Delete
    If Not buttonShape Is Nothing Then buttonShape.Delete
    On Error GoTo 0

    Err.Raise failureNumber, "AddManualPrintRowButton", failureText
End Sub

Private Sub AlignManualPrintResetButtons(ByVal ws As Worksheet)

    Dim allButtons As Object
    Dim oneButton As Object
    Dim buttonName As String
    Dim expectedName As String
    Dim rowIndex As Long
    Dim resetColumn As Long
    Dim targetRange As Range
    Dim buttonShape As Object

    On Error GoTo ErrorHandler

    Set allButtons = ws.Buttons
    resetColumn = ws.Range("H1").Column

    For Each oneButton In allButtons
        buttonName = CStr(oneButton.Name)
        rowIndex = 0
        Set targetRange = Nothing
        Set buttonShape = Nothing

        If Left$(buttonName, Len(MANUAL_PRINT_ROW_CLEAR_PREFIX)) = MANUAL_PRINT_ROW_CLEAR_PREFIX Then
            If IsNumeric(Mid$(buttonName, Len(MANUAL_PRINT_ROW_CLEAR_PREFIX) + 1)) Then
                rowIndex = CLng(Mid$(buttonName, Len(MANUAL_PRINT_ROW_CLEAR_PREFIX) + 1))
            End If
        Else
            ' 修复历史版本遗留的默认“按钮 N”：按其所在 H 列数据行识别，
            ' 而不是依赖已经失败的内部名称。
            Set targetRange = oneButton.TopLeftCell
            If targetRange.Column = resetColumn And _
               targetRange.Row >= FIRST_MANUAL_PRINT_ROW Then
                rowIndex = targetRange.Row
            End If
        End If

        If rowIndex >= FIRST_MANUAL_PRINT_ROW Then
            expectedName = MANUAL_PRINT_ROW_CLEAR_PREFIX & Format$(rowIndex, "000")
            Set targetRange = ws.Cells(rowIndex, "H")
            Set buttonShape = ws.Shapes(buttonName)

            If StrComp(CStr(buttonShape.Name), expectedName, vbBinaryCompare) <> 0 Then
                buttonShape.Name = expectedName
                Set buttonShape = ws.Shapes(expectedName)
            End If

            With buttonShape
                .TextFrame.Characters.Text = U("91CD,7F6E")
                .OnAction = WorkbookMacroName("ClearManualPrintRangeForRow")
                .Left = targetRange.Left
                .Top = targetRange.Top
                .Width = targetRange.Width
                .Height = targetRange.Height
                .Placement = xlMoveAndSize
            End With
        End If
    Next oneButton
    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, "AlignManualPrintResetButtons", Err.Description
End Sub

Private Sub DeleteManualPrintButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim allButtons As Object

    ' “打印设置”页面会被完整重建；删除全部表单按钮，
    ' 同时清理命名失败后留下的 Button N 孤儿控件。
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        allButtons(i).Delete
    Next i
End Sub

Private Function GetPrintButtonTargetRange(ByVal ws As Worksheet) As Range

    Dim lastColumn As Long
    Dim targetColumn As Long
    Dim printAreaText As String
    Dim printAreaRange As Range

    On Error Resume Next
    printAreaText = ws.PageSetup.PrintArea
    If printAreaText <> vbNullString Then
        Set printAreaRange = ws.Range(printAreaText)
        If Not printAreaRange Is Nothing Then
            lastColumn = printAreaRange.Columns(printAreaRange.Columns.Count).Column
        End If
    End If
    On Error GoTo 0

    If lastColumn = 0 Then
        lastColumn = ws.UsedRange.Columns(ws.UsedRange.Columns.Count).Column
    End If

    targetColumn = lastColumn + 2
    If targetColumn < 27 Then targetColumn = 27
    If targetColumn > ws.Columns.Count - 2 Then targetColumn = ws.Columns.Count - 2

    Set GetPrintButtonTargetRange = ws.Range( _
        ws.Cells(1, targetColumn), ws.Cells(2, targetColumn + 2))
End Function

Private Sub EnsureManualPrintSettingsButton(ByVal ws As Worksheet)

    Dim targetRange As Range
    Dim buttonObject As Object

    On Error Resume Next
    ws.Buttons(MANUAL_PRINT_BUTTON_NAME).Delete
    On Error GoTo 0

    If StrComp(ws.Name, MANUAL_PRINT_SHEET, vbTextCompare) <> 0 Then Exit Sub

    Set targetRange = ws.Range("J1:L2")
    Set buttonObject = ws.Buttons.Add( _
        targetRange.Left + 2, targetRange.Top + 2, _
        targetRange.Width - 4, targetRange.Height - 4)

    With buttonObject
        .Name = MANUAL_PRINT_BUTTON_NAME
        .Caption = U("6253,5370,8BBE,7F6E")
        .OnAction = WorkbookMacroName("OpenManualPrintSettings")
        .Font.Bold = True
        .PrintObject = False
        .Placement = xlFreeFloating
    End With
End Sub

Private Sub EnsurePrintButtonsOnEligibleSheets(ByVal wb As Workbook)

    Dim ws As Worksheet

    ' V89: the PrintSettings sheet already has its own Refresh / Printer /
    ' Preview / Print toolbar. Remove the old self-entry button everywhere so
    ' the workflow sheet contains only useful actions.
    For Each ws In wb.Worksheets
        On Error Resume Next
        ws.Buttons(MANUAL_PRINT_BUTTON_NAME).Delete
        On Error GoTo 0
    Next ws
End Sub

Private Sub RemoveReportActionButtonsFromAutomationSheet(ByVal ws As Worksheet)

    ' V89: report proofreading and PDF generation belong to their own workflow
    ' sheets. Remove legacy entry buttons from AutomationSettings so this sheet
    ' remains a configuration-only page.
    On Error Resume Next
    ws.Buttons(PROOF_BUTTON_NAME).Delete
    ws.Buttons(REPORT_GENERATE_BUTTON_NAME).Delete
    ws.Buttons(SINGLE_REPORT_BUTTON_NAME).Delete
    On Error GoTo 0
End Sub

Private Sub RemovePdfOutputFolderUi(ByVal ws As Worksheet)

    ' V34: PDF output folder is selected when Report Generation is clicked.
    ' Remove the legacy dedicated folder button and stored-path row.
    On Error Resume Next
    ws.Buttons(PDF_OUTPUT_BUTTON_NAME).Delete
    ws.Range("B8:G8").UnMerge
    ws.Range("A8:G8").Clear
    On Error GoTo 0
End Sub

' 两个凭据输入格的合并地址；设置文本格式用这一份，避免各处各写一遍
Private Function QueryCredentialInputCellsAddress() As String
    QueryCredentialInputCellsAddress = _
        QUERY_CRED_USER_CELL & "," & QUERY_CRED_PASSWORD_CELL
End Function

' 产物检查要覆盖的格：两个输入格，加上第 10 行里可能留着凭据的两格——
' B10 是本版状态行左上角，也是上一版的接入账号格；D10 是上一版的接入密码格。
' 这一份只用于读：D10 在本版落在 B10:G10 合并区里，按多区域写会报 1004。
Private Function QueryCredentialCellsAddress() As String
    QueryCredentialCellsAddress = _
        QUERY_CRED_USER_CELL & "," & QUERY_CRED_PASSWORD_CELL & "," & _
        QUERY_CRED_STATUS_CELL & "," & QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL
End Function

' 指定工作簿里的设置表；旧工作簿还叫 AutomationSettings，一并按旧名找一次。
' 两个名字都没有时返回 Nothing，调用方照常继续（模板可以没有这张表）。
Private Function QueryCredentialSheet(ByVal wb As Workbook) As Worksheet
    If WorksheetExists(wb, SETTINGS_SHEET) Then
        Set QueryCredentialSheet = wb.Worksheets(SETTINGS_SHEET)
    ElseIf WorksheetExists(wb, OLD_SETTINGS_SHEET) Then
        Set QueryCredentialSheet = wb.Worksheets(OLD_SETTINGS_SHEET)
    End If
End Function

' 清掉副本里的账号和密码。
' 表内凭据是明文，而工作版和归档版都会外发并长期留存，副本必须先清干净；
' 只动传进来的副本，本工作簿里配好的账号不受影响。
Private Sub ScrubQueryCredentialCells(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim addresses As Variant
    Dim i As Long

    Set ws = QueryCredentialSheet(wb)
    If ws Is Nothing Then Exit Sub

    ' 状态行是派生信息（来源名与脚本路径），一并清掉，重新打开时由按钮刷新。
    ' 逐格清而不是一次清整个多区域：只要其中一格落在合并区里（状态行的
    ' B10:G10 就是这样），整批 ClearContents 会按"合并单元格"报 1004 中止。
    addresses = QueryCredentialCellAddresses()
    For i = LBound(addresses) To UBound(addresses)
        QueryCredentialCellTarget(ws, CStr(addresses(i))).ClearContents
    Next i

    ' 上一版第 10 行的接入密码和状态文本只清不写回（接入账号输入区已取消），
    ' 但副本仍然不能带出去；本版这两格落在状态行合并区里，跟着整块一起清。
    ' 本工作簿里清掉这些残留算内容改动，由 QueryCredentialCleanupChangesWorkbook
    ' 保留"已修改"，不会被错误地恢复成"已保存"。
    QueryCredentialCellTarget(ws, QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL).ClearContents
    QueryCredentialCellTarget(ws, QUERY_CRED_LEGACY_STATUS_CELL).ClearContents
End Sub

' 把单元格地址落到实际可读写的区域上。
' 合并区只有左上角那一格存值，而且对合并区的任何局部操作都按 1004 失败——
' 连单独清左上角那一格也不行，必须整块来。状态行是 B10:G10 合并区，
' 上一版接入账号的两格正好落在里面，模块更新后先跑出具宏、还没迁移设置界面的
' 工作簿就卡在这里，因此取出、写回和清理一律先走这一步。
Private Function QueryCredentialCellTarget( _
    ByVal ws As Worksheet, ByVal cellAddress As String) As Range

    Dim oneCell As Range

    Set oneCell = ws.Range(cellAddress)
    If oneCell.MergeCells Then
        Set QueryCredentialCellTarget = oneCell.MergeArea
    Else
        Set QueryCredentialCellTarget = oneCell
    End If
End Function

' 取出表内凭据备用。SaveCopyAs 落盘的是内存里的当前状态，
' 不先清掉的话，临时工作副本会带着明文账号密码在输出目录里存在整个出具过程。
' 只动内存，本工作簿不保存，因此取出与写回之间出任何错都不会改到磁盘上的配置。
Private Function CaptureQueryCredentialCells(ByVal wb As Workbook) As Variant

    Dim ws As Worksheet
    Dim addresses As Variant
    Dim values As Variant
    Dim i As Long

    If wb Is Nothing Then Exit Function
    Set ws = QueryCredentialSheet(wb)
    If ws Is Nothing Then Exit Function

    addresses = QueryCredentialCellAddresses()
    ReDim values(LBound(addresses) To UBound(addresses))
    For i = LBound(addresses) To UBound(addresses)
        ' 合并区里的值只在左上角那一格，直接读成员格会读成空
        values(i) = QueryCredentialCellTarget(ws, CStr(addresses(i))).Cells(1, 1).Value2
        ' 错误值写回时会连同错误一起塞进单元格，按空处理即可
        If IsError(values(i)) Then values(i) = Empty
    Next i

    ' 名单最后一位是状态行。上一版布局里第 10 行没有合并，B10 是接入账号残留
    ' 而不是状态文本：和 D10、E10 一样只清不写回，否则已经取消的接入账号
    ' 会被原样写回工作簿，和"迁移即清掉"的说明对不上。
    If Not ws.Range(QUERY_CRED_STATUS_CELL).MergeCells Then
        values(UBound(values)) = Empty
    End If

    CaptureQueryCredentialCells = values
End Function

' 原本已保存的工作簿只在"清理与写回不改动内容和格式"时才能恢复 Saved 标志。
' 两种情况必须保留“已修改”供用户保存：
'   1) 粘贴把输入格的文本格式改成了常规，写回时会重新设为文本格式；
'   2) 第 10 行还留着上一版的接入账号、接入密码或旧状态文本——这几格只清不写回，
'      清理确实改了工作簿内容，照原样恢复“已保存”的话关闭时不会提示保存，
'      清掉的明文下次打开又回来了。
Private Function QueryCredentialCleanupChangesWorkbook( _
    ByVal wb As Workbook, ByVal capturedValues As Variant) As Boolean

    Dim ws As Worksheet
    Dim addresses As Variant
    Dim i As Long

    If wb Is Nothing Then Exit Function
    Set ws = QueryCredentialSheet(wb)
    If ws Is Nothing Then Exit Function

    If QueryCredentialLegacyContentPending(ws) Then
        QueryCredentialCleanupChangesWorkbook = True
        Exit Function
    End If

    If IsEmpty(capturedValues) Then Exit Function
    If Not IsArray(capturedValues) Then Exit Function

    addresses = QueryCredentialCellAddresses()
    For i = LBound(addresses) To UBound(addresses) - 1
        If VarType(capturedValues(i)) = vbString Then
            If QueryCredentialCellTarget(ws, CStr(addresses(i))).NumberFormat <> "@" Then
                QueryCredentialCleanupChangesWorkbook = True
                Exit Function
            End If
        End If
    Next i
End Function

' 第 10 行是否还留着上一版、清理时只清不写回的内容：接入密码 D10、旧状态文本 E10，
' 以及上一版布局（第 10 行没有合并）里当接入账号用的 B10。
' 必须按原始单元格读：本版这几格都在 B10:G10 合并区内，走合并区会读到状态行文本，
' 把每一轮正常出具都误判成"内容改过"，白白让用户去保存工作簿。
Private Function QueryCredentialLegacyContentPending(ByVal ws As Worksheet) As Boolean

    If Not ws.Range(QUERY_CRED_STATUS_CELL).MergeCells Then
        If QueryCredentialRawCellHasContent(ws, QUERY_CRED_STATUS_CELL) Then
            QueryCredentialLegacyContentPending = True
            Exit Function
        End If
    End If

    QueryCredentialLegacyContentPending = _
        QueryCredentialRawCellHasContent(ws, QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL) Or _
        QueryCredentialRawCellHasContent(ws, QUERY_CRED_LEGACY_STATUS_CELL)
End Function

' 按原始单元格判断有没有内容；错误值也算内容，清理同样会把它清掉。
Private Function QueryCredentialRawCellHasContent( _
    ByVal ws As Worksheet, ByVal cellAddress As String) As Boolean

    Dim cellValue As Variant

    cellValue = ws.Range(cellAddress).Value2
    If IsError(cellValue) Then
        QueryCredentialRawCellHasContent = True
    Else
        QueryCredentialRawCellHasContent = (Len(Trim$(CStr(cellValue))) > 0)
    End If
End Function

' 写回 CaptureQueryCredentialCells 取出的内容；没取到过就什么都不做。
' 正常路径、取消路径和出错路径都要调用，否则本工作簿里配好的账号
' 会停在被清空的状态。重复写回同样的值没有副作用。
Private Sub RestoreQueryCredentialCells( _
    ByVal wb As Workbook, ByVal capturedValues As Variant)

    Dim ws As Worksheet
    Dim addresses As Variant
    Dim i As Long
    Dim target As Range

    If wb Is Nothing Then Exit Sub
    If IsEmpty(capturedValues) Then Exit Sub
    If Not IsArray(capturedValues) Then Exit Sub

    Set ws = QueryCredentialSheet(wb)
    If ws Is Nothing Then Exit Sub

    addresses = QueryCredentialCellAddresses()
    For i = LBound(addresses) To UBound(addresses)
        ' 写成员格不报错但值会落到被合并区盖住的位置上，等于悄悄丢掉；
        ' 必须写左上角。旧版布局下几个地址会落到同一格，写回同一个值无副作用。
        Set target = QueryCredentialCellTarget(ws, CStr(addresses(i)))
        If i < UBound(addresses) And VarType(capturedValues(i)) = vbString Then
            target.NumberFormat = "@"
        End If
        target.Cells(1, 1).Value2 = capturedValues(i)
    Next i
End Sub

Private Sub RestoreQueryCredentialCellsAndSavedState( _
    ByVal wb As Workbook, ByVal capturedValues As Variant, _
    ByVal wasSaved As Boolean, ByVal cleanupChanges As Boolean)

    RestoreQueryCredentialCells wb, capturedValues
    If wasSaved And Not cleanupChanges Then wb.Saved = True
End Sub

' 两个输入格加状态行；取出和写回按同一顺序遍历。
' 状态行必须排在最后一位：前面几格按文本写回，状态行是派生文本，不参与格式修正；
' 上一版布局里 B10 是接入账号残留而不是状态行，由 CaptureQueryCredentialCells
' 按"只清不写回"处理。
Private Function QueryCredentialCellAddresses() As Variant
    QueryCredentialCellAddresses = Array( _
        QUERY_CRED_USER_CELL, QUERY_CRED_PASSWORD_CELL, QUERY_CRED_STATUS_CELL)
End Function

' 产物检查：清理漏掉任何一格都必须显式失败，不能把明文密码静默发出去。
' 只报单元格地址，不回显账号和密码。
Private Sub VerifyNoQueryCredentialCells(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim oneCell As Range

    Set ws = QueryCredentialSheet(wb)
    If ws Is Nothing Then Exit Sub

    For Each oneCell In ws.Range(QueryCredentialCellsAddress()).Cells
        If Not IsError(oneCell.Value2) Then
            If Len(Trim$(CStr(oneCell.Value2))) > 0 Then
                Err.Raise vbObjectError + 1222, "VerifyNoQueryCredentialCells", _
                    U("526F,672C,4E2D,4ECD,5B58,5728,8BA1,91CF,8D26,53F7,6216,5BC6,7801,5355,5143,683C,FF1A") & _
                    oneCell.Address(False, False)
            End If
        End If
    Next oneCell
End Sub

'====================================================================
' 计量账号输入区（自动化设置第 9 行）
'
' 这里只填业务（用户）查询账号。接入（Bootstrap）账号是官方客户端内置的握手凭据，
' 各工位相同、与操作员无关，modQueryAdapter 已内置默认值，现场不需要再配置，
' 因此上一版第 10 行的接入账号输入区取消，第 10 行整行改回状态行。
' 确需覆盖接入账号时改用共享凭据文件、本地凭据模块或系统凭据管理器（见 README）。
'
' 现场多个工位共用同一套账号，所以账号可以直接填在表里：工作簿发下去就是配置好的，
' 不用每台机器再配一遍。代价是密码以明文留在本工作簿内，本工作簿不得外发；
' 工作版和归档版由 ScrubQueryCredentialCells 清掉这两格（连同上一版可能留在
' 第 10 行的接入账号），并由 VerifyNoQueryCredentialCells 复查，产物不带出账号密码。
' 不接受明文的场合把密码格留空，改用"账号存入凭据管理器"按钮或共享凭据文件。
'
' 读取顺序由 modQueryAdapter 决定：本表 > 共享凭据文件 > 本地凭据模块 >
' 系统凭据管理器；账号和密码同时填写才算配置，只填一半自动回退下一来源。
' 状态行显示当前实际生效的来源，避免这里填了却被其他来源遮蔽。
'====================================================================
Private Sub EnsureQueryCredentialUi(ByVal ws As Worksheet)

    Dim statusText As String

    On Error GoTo SafeExit

    ws.Rows("9:10").RowHeight = 22

    ' 第 10 行整行是状态行。上一版把它当接入账号输入区（B10 账号 / D10 密码），
    ' 先把现有状态文本取出来，再整行清空：上一版留下的接入账号明文要一起清掉，
    ' 而且合并前这一行必须为空，否则 Excel 会弹"只保留左上角值"的确认框。
    statusText = ExistingQueryCredentialStatus(ws)
    ws.Range(QUERY_CRED_STATUS_RANGE).UnMerge
    ws.Range(QUERY_CRED_STATUS_RANGE).ClearContents
    ws.Range(QUERY_CRED_STATUS_RANGE).Merge

    ws.Range("A9").Value2 = U("8BA1,91CF,67E5,8BE2,8D26,53F7")
    ws.Range("C9").Value2 = U("5BC6,7801")
    ws.Range("A10").Value2 = U("51ED,636E,4E0E,6865,63A5,72B6,6001")

    With ws.Range("A9:A10,C9")
        .Font.Bold = False
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    ' 两个输入格一律按文本保存：纯数字密码被 Excel 当成数值就会丢前导零，
    ' 或者以科学计数法读出来，只表现为认证失败，现场很难查。
    With ws.Range(QueryCredentialInputCellsAddress())
        .NumberFormat = "@"
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With

    On Error Resume Next
    ws.Buttons(QUERY_CRED_SAVE_BUTTON).Delete
    ws.Buttons(QUERY_CRED_CHECK_BUTTON).Delete
    On Error GoTo SafeExit

    AddPanelButton ws, "E9:F9", QUERY_CRED_SAVE_BUTTON, _
        U("8D26,53F7,5B58,5165,51ED,636E,7BA1,7406,5668"), "SaveQueryCredentialFromSettings"
    AddPanelButton ws, "G9", QUERY_CRED_CHECK_BUTTON, _
        U("68C0,67E5,8FDE,63A5"), "CheckCalibrationBridgeStatus"
    ApplySettingsActionButtonTextStyle ws.Buttons(QUERY_CRED_SAVE_BUTTON)
    ApplySettingsActionButtonTextStyle ws.Buttons(QUERY_CRED_CHECK_BUTTON)

    With ws.Range(QUERY_CRED_STATUS_CELL)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = False
    End With

    ws.Range("A9:G10").Borders.LineStyle = xlContinuous

    ' 准备阶段只写静态说明：读取凭据来源要启动 PowerShell 辅助进程，
    ' 放在这里会让每次打开工作流都多等几秒，因此改由两个按钮按需刷新。
    If Len(statusText) = 0 Then
        statusText = U("70B9,68C0,67E5,8FDE,63A5,67E5,770B,6765,6E90")
    End If
    ws.Range(QUERY_CRED_STATUS_CELL).Value2 = statusText

SafeExit:
End Sub

' 取第 10 行当前显示的状态文本，兼容改版前后的三种布局：
' 本版与旧版都是 B10:G10 合并、状态在左上角；上一版把状态挪到了 E10:G10，
' B10 是接入账号不是状态文本，不能拿来当状态留下。
Private Function ExistingQueryCredentialStatus(ByVal ws As Worksheet) As String

    Dim statusCell As Range

    If ws.Range(QUERY_CRED_STATUS_CELL).MergeCells Then
        Set statusCell = ws.Range(QUERY_CRED_STATUS_CELL).MergeArea.Cells(1, 1)
    Else
        Set statusCell = ws.Range(QUERY_CRED_LEGACY_STATUS_CELL)
        If statusCell.MergeCells Then Set statusCell = statusCell.MergeArea.Cells(1, 1)
    End If

    If IsError(statusCell.Value2) Then Exit Function
    ExistingQueryCredentialStatus = Trim$(CStr(statusCell.Value2))
End Function

' 刷新状态行。materializeBridge = False 时不触发内嵌脚本释放。
' 本函数会读取凭据来源（可能启动 PowerShell 辅助进程），只由按钮调用。
Private Sub RefreshQueryCredentialStatus( _
    ByVal ws As Worksheet, _
    ByVal materializeBridge As Boolean)

    Dim statusText As String

    ' 状态行一行放三段来源，这里用短标签；完整路径由"检查连接"弹窗分行显示
    On Error Resume Next
    statusText = U("51ED,636E,FF1A") & _
        modQueryAdapter.GetCredentialSourceShortText() & _
        U("0020,0020,007C,0020,0020,63A5,5165,FF1A") & _
        modQueryAdapter.GetBootstrapCredentialSourceShortText() & _
        U("0020,0020,007C,0020,0020,811A,672C,FF1A") & _
        modCalibrationBridge.GetCalibrationBridgeSourceShortText(materializeBridge)
    WriteQueryCredentialStatus ws, statusText
    On Error GoTo 0
End Sub

' 状态行是 B10:G10 合并区；上一版的 E10 在这里只是成员格，一律写左上角。
Private Sub WriteQueryCredentialStatus(ByVal ws As Worksheet, ByVal statusText As String)
    QueryCredentialCellTarget(ws, QUERY_CRED_STATUS_CELL).Cells(1, 1).Value2 = statusText
End Sub

' "账号存入凭据管理器"按钮：通过系统掩码对话框输入凭据，写入本机凭据管理器，
' 并清空表内密码格，把生效来源从工作表交回凭据管理器。
Public Sub SaveQueryCredentialFromSettings()

    Dim ws As Worksheet
    Dim userName As String
    Dim password As String
    Dim saved As Boolean

    On Error GoTo SaveFailed

    EnsureChineseHelperSheetNames
    If Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        MsgBox U("672A,627E,5230,81EA,52A8,5316,8BBE,7F6E,5DE5,4F5C,8868,3002"), _
               vbExclamation, U("8BA1,91CF,67E5,8BE2,8D26,53F7")
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
    userName = Trim$(CStr(ws.Range(QUERY_CRED_USER_CELL).Value2))

    ' 密码格不能在弹窗之前清：现在它可能是唯一有效的密码来源，
    ' 用户在弹窗上点取消就等于配置被删掉，下一轮只表现为查询失败
    If Not modQueryAdapter.PromptQueryCredential(userName, password) Then Exit Sub

    If Len(userName) = 0 Or Len(password) = 0 Then
        password = vbNullString
        MsgBox U("8BF7,5148,5728,540C,4E00,884C,586B,5199,67E5,8BE2,8D26,53F7,548C,5BC6,7801,3002"), _
               vbExclamation, U("8BA1,91CF,67E5,8BE2,8D26,53F7")
        Exit Sub
    End If

    saved = modQueryAdapter.SaveQueryCredential(userName, password)
    password = vbNullString

    ' 账号格和密码格必须成对变更，而且顺序是先清密码再写账号。
    ' 保存失败时表内旧密码可能是唯一有效来源，这时把新账号写进去就留下
    ' "新账号 + 旧密码"，而表内凭据的读取优先级最高，下一轮会先拿这组
    ' 对不上的凭据去认证，只表现为查询失败，现场很难查到是这里改的。
    ClearSheetPasswordAfterSave ws, saved
    WriteSheetUserNameAfterSave ws, saved, userName

    RefreshQueryCredentialStatus ws, False

    If saved Then
        MsgBox U("8D26,53F7,5DF2,4FDD,5B58,5230,0020,0057,0069,006E,0064,006F,0077,0073,0020,51ED,636E,7BA1,7406,5668,FF0C,5BC6,7801,5355,5143,683C,5DF2,6E05,7A7A,3002") & _
               vbCrLf & vbCrLf & _
               U("5F53,524D,751F,6548,6765,6E90,FF1A") & _
               modQueryAdapter.GetCredentialSourceDescription(), _
               vbInformation, U("8BA1,91CF,67E5,8BE2,8D26,53F7")
    Else
        MsgBox U("4FDD,5B58,5931,8D25,3002,53EF,5728,0020,0057,0069,006E,0064,006F,0077,0073,0020,51ED,636E,7BA1,7406,5668,624B,52A8,6DFB,52A0,901A,7528,51ED,636E,FF0C,76EE,6807,540D,79F0,FF1A") & _
               vbCrLf & modQueryAdapter.GetCredentialTargetName(), _
               vbExclamation, U("8BA1,91CF,67E5,8BE2,8D26,53F7")
    End If
    Exit Sub

SaveFailed:
    ' 失败路径不清密码格：写入凭据管理器没成功时，表里可能是唯一的密码来源
    password = vbNullString
    MsgBox U("4FDD,5B58,5931,8D25,3002,53EF,5728,0020,0057,0069,006E,0064,006F,0077,0073,0020,51ED,636E,7BA1,7406,5668,624B,52A8,6DFB,52A0,901A,7528,51ED,636E,FF0C,76EE,6807,540D,79F0,FF1A") & _
           vbCrLf & CStr(Err.Number) & " - " & Err.Description, _
           vbCritical, U("8BA1,91CF,67E5,8BE2,8D26,53F7")
End Sub

' 只有写入凭据管理器成功才清空表内密码格：
' 取消和写入失败时表里可能是唯一有效的密码来源，清掉等于把配置删了。
Private Sub ClearSheetPasswordAfterSave( _
    ByVal ws As Worksheet, ByVal saved As Boolean)

    If Not saved Then Exit Sub
    ws.Range(QUERY_CRED_PASSWORD_CELL).ClearContents
End Sub

' 同样只有写入成功才把新账号写回表内账号格。
' 表内账号和密码是一组：写入失败时旧密码还留在表里，这时单独换掉账号就凑出
' "新账号 + 旧密码"，而表内凭据的读取优先级最高（见 modQueryAdapter），
' 下一轮会先拿这组对不上的凭据去认证，只表现为查询失败，很难查到根因。
Private Sub WriteSheetUserNameAfterSave( _
    ByVal ws As Worksheet, ByVal saved As Boolean, ByVal userName As String)

    If Not saved Then Exit Sub
    ws.Range(QUERY_CRED_USER_CELL).Value2 = userName
End Sub

' "检查连接"按钮：释放并运行桥接脚本做一次不需要凭据的连通性检查
Public Sub CheckCalibrationBridgeStatus()

    Dim ws As Worksheet
    Dim probeResult As String
    Dim oldStatusBar As Variant
    Dim configuredUser As String

    On Error GoTo CheckFailed

    EnsureChineseHelperSheetNames
    oldStatusBar = Application.StatusBar
    Application.StatusBar = U("8BA1,91CF,670D,52A1,8FDE,63A5,68C0,67E5")

    probeResult = modCalibrationBridge.ProbeCalibrationService()

    Application.StatusBar = oldStatusBar

    If WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET)
        RefreshQueryCredentialStatus ws, True

        ' 账号单元格为空但本机已配置过凭据时回填账号名，密码永不回显
        If Len(Trim$(CStr(ws.Range(QUERY_CRED_USER_CELL).Value2))) = 0 Then
            configuredUser = modQueryAdapter.GetConfiguredQueryUserName()
            If Len(configuredUser) > 0 Then
                ws.Range(QUERY_CRED_USER_CELL).Value2 = configuredUser
            End If
        End If
    End If

    MsgBox U("8FDE,63A5,68C0,67E5,7ED3,679C,FF1A") & vbCrLf & probeResult & vbCrLf & vbCrLf & _
           U("6865,63A5,811A,672C,FF1A") & vbCrLf & _
           modCalibrationBridge.GetCalibrationBridgeSourceDescription(True) & vbCrLf & vbCrLf & _
           U("51ED,636E,6765,6E90,FF1A") & _
           modQueryAdapter.GetCredentialSourceDescription() & vbCrLf & _
           U("63A5,5165,8D26,53F7,6765,6E90,FF1A") & _
           modQueryAdapter.GetBootstrapCredentialSourceDescription(), _
           vbInformation, U("8BA1,91CF,670D,52A1,8FDE,63A5,68C0,67E5")
    Exit Sub

CheckFailed:
    On Error Resume Next
    Application.StatusBar = oldStatusBar
    On Error GoTo 0
    MsgBox U("8FDE,63A5,68C0,67E5,7ED3,679C,FF1A") & vbCrLf & _
           CStr(Err.Number) & " - " & Err.Description, _
           vbCritical, U("8BA1,91CF,670D,52A1,8FDE,63A5,68C0,67E5")
End Sub

Private Function FolderExistsSafe(ByVal folderPath As String) As Boolean

    ' PERF: the FileSystemObject is created once per session instead of once
    ' per call. Behaviour on failure is unchanged: the function stays False.
    Static fileSystem As Object

    If Trim$(folderPath) = vbNullString Then Exit Function

    On Error Resume Next
    If fileSystem Is Nothing Then Set fileSystem = CreateObject("Scripting.FileSystemObject")
    FolderExistsSafe = fileSystem.FolderExists(folderPath)
    On Error GoTo 0
End Function


'====================================================================
' locale-safe
'====================================================================

Private Sub WriteCheckSheet( _
    ByVal wb As Workbook, _
    ByVal manufacturerFile As String, _
    ByVal resultFiles As Collection, _
    ByVal importLog As String, _
    ByVal issueLog As String)

    Dim ws As Worksheet
    Dim item As Variant
    Dim rowIndex As Long
    Dim lines As Variant
    Dim i As Long

    If WorksheetExists(wb, CHECK_SHEET) Then
        Set ws = wb.Worksheets(CHECK_SHEET)
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add( _
            After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = CHECK_SHEET
    End If

    ws.Range("A1:D1").Merge
    ws.Range("A1").Value = U("6392,653E,62A5,544A,81EA,52A8,751F,6210,68C0,67E5,8BB0,5F55")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 15
    ws.Range("A1").HorizontalAlignment = xlCenter

    ws.Range("A3").Value = U("751F,6210,65F6,95F4")
    ws.Range("B3").Value = Now
    ws.Range("B3").NumberFormat = "yyyy-mm-dd hh:mm:ss"

    ws.Range("A4").Value = U("5382,5BB6,53C2,6570,8868")
    ws.Range("B4").Value = manufacturerFile

    ws.Range("A6").Value = U("8BD5,9A8C,7ED3,679C,6587,4EF6")
    rowIndex = 6

    For Each item In resultFiles
        ws.Cells(rowIndex, "B").Value = CStr(item)
        rowIndex = rowIndex + 1
    Next item

    rowIndex = rowIndex + 1
    ws.Cells(rowIndex, "A").Value = U("94FE,63A5,66F4,6362,8BB0,5F55")
    ws.Cells(rowIndex, "A").Font.Bold = True
    rowIndex = rowIndex + 1

    If Trim$(importLog) <> vbNullString Then
        lines = Split(importLog, vbCrLf)
        For i = LBound(lines) To UBound(lines)
            If Trim$(CStr(lines(i))) <> vbNullString Then
                ws.Cells(rowIndex, "B").Value = CStr(lines(i))
                rowIndex = rowIndex + 1
            End If
        Next i
    End If

    rowIndex = rowIndex + 1
    ws.Cells(rowIndex, "A").Value = U("5F02,5E38,53CA,5F85,786E,8BA4,9879,76EE")
    ws.Cells(rowIndex, "A").Font.Bold = True
    rowIndex = rowIndex + 1

    If Trim$(issueLog) = vbNullString Then
        ws.Cells(rowIndex, "B").Value = U("672A,53D1,73B0,5F02,5E38,3002")
    Else
        lines = Split(issueLog, vbCrLf)

        For i = LBound(lines) To UBound(lines)
            If Trim$(CStr(lines(i))) <> vbNullString Then
                ws.Cells(rowIndex, "B").Value = CStr(lines(i))
                rowIndex = rowIndex + 1
            End If
        Next i
    End If

    ws.Columns("A").ColumnWidth = 20
    ws.Columns("B").ColumnWidth = 95
    ws.Columns("B").WrapText = True
    ws.UsedRange.Rows.AutoFit
End Sub

'====================================================================
' locale-safe
'====================================================================

Private Function SourceContainsSheet( _
    ByVal filePath As String, _
    ByVal requiredSheetName As String) As Boolean

    Dim sourceWb As Workbook
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo Failed

    Set sourceWb = modOfficeSafety.OpenWorkbookSafely( _
        filePath, 0, True, True, False, False)

    SourceContainsSheet = WorkbookHasTrimmedSheet( _
        sourceWb, requiredSheetName)

    sourceWb.Close SaveChanges:=False
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    If Not sourceWb Is Nothing Then sourceWb.Close SaveChanges:=False
    On Error GoTo 0

    Err.Raise failureNumber, "SourceContainsSheet", failureText
End Function

Private Function WorkbookHasTrimmedSheet( _
    ByVal wb As Workbook, _
    ByVal expectedName As String) As Boolean

    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If StrComp(Trim$(ws.Name), Trim$(expectedName), vbTextCompare) = 0 Then
            WorkbookHasTrimmedSheet = True
            Exit Function
        End If
    Next ws
End Function

'====================================================================
' locale-safe
'====================================================================

Private Function WorksheetExists( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Boolean

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    WorksheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

Private Sub AppendLog(ByRef targetLog As String, ByVal message As String)

    If Trim$(message) = vbNullString Then Exit Sub

    If targetLog <> vbNullString Then
        targetLog = targetLog & vbCrLf
    End If

    targetLog = targetLog & message
End Sub

Private Function BuildDefaultReportName(ByVal wb As Workbook) As String

    Dim taskNumber As String
    Dim modelName As String

    taskNumber = SafeCellText(wb, U("53C2,6570"), "H6")
    modelName = SafeCellText(wb, U("53C2,6570"), "H16")

    taskNumber = Replace(taskNumber, vbTab, vbNullString)
    modelName = Replace(modelName, vbTab, vbNullString)

    If taskNumber <> vbNullString And modelName <> vbNullString Then
        BuildDefaultReportName = CleanFileName( _
            taskNumber & "_" & modelName & U("005F,6392,653E,62A5,544A"))
    ElseIf modelName <> vbNullString Then
        BuildDefaultReportName = CleanFileName(modelName & U("005F,6392,653E,62A5,544A"))
    Else
        BuildDefaultReportName = U("8F66,8F86,6392,653E,62A5,544A,005F") & Format$(Date, "yyyymmdd")
    End If
End Function

Private Function SafeCellText( _
    ByVal wb As Workbook, _
    ByVal sheetName As String, _
    ByVal cellAddress As String) As String

    If Not WorksheetExists(wb, sheetName) Then Exit Function
    If IsError(wb.Worksheets(sheetName).Range(cellAddress).Value) Then Exit Function

    SafeCellText = Trim$(CStr( _
        wb.Worksheets(sheetName).Range(cellAddress).Value2))
End Function

Private Function NormalizeLinkText(ByVal sourceText As String) As String

    sourceText = Replace(sourceText, "%20", " ")
    sourceText = Replace(sourceText, "%23", "#")
    sourceText = Replace(sourceText, "%3A", ":")
    sourceText = Replace(sourceText, "%3a", ":")
    sourceText = Replace(sourceText, "/", "\")

    NormalizeLinkText = LCase$(sourceText)
End Function

Private Function CleanFileName(ByVal fileName As String) As String

    Dim illegalCharacters As Variant
    Dim characterItem As Variant

    illegalCharacters = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For Each characterItem In illegalCharacters
        fileName = Replace(fileName, CStr(characterItem), "_")
    Next characterItem

    fileName = Trim$(fileName)

    Do While Len(fileName) > 0 And _
        (Right$(fileName, 1) = "." Or Right$(fileName, 1) = " ")
        fileName = Left$(fileName, Len(fileName) - 1)
    Loop

    CleanFileName = fileName
End Function

Private Function CombinePath( _
    ByVal folderPath As String, _
    ByVal fileName As String) As String

    CombinePath = RemoveTrailingSlash(folderPath) & "\" & fileName
End Function

Private Function BuildUniqueTemporaryPath( _
    ByVal folderPath As String, _
    ByVal filePrefix As String, _
    ByVal fileExtension As String) As String

    Dim timeStamp As String
    Dim candidatePath As String
    Dim sequenceNumber As Long

    timeStamp = Format$(Now, "yyyymmdd_hhnnss")
    candidatePath = CombinePath(folderPath, filePrefix & timeStamp & fileExtension)
    sequenceNumber = 1

    Do While Dir(candidatePath) <> vbNullString
        sequenceNumber = sequenceNumber + 1
        candidatePath = CombinePath(folderPath, filePrefix & timeStamp & _
                                     "_" & CStr(sequenceNumber) & fileExtension)
    Loop

    BuildUniqueTemporaryPath = candidatePath
End Function

Private Function RemoveTrailingSlash(ByVal folderPath As String) As String

    Do While Len(folderPath) > 0 And _
        (Right$(folderPath, 1) = "\" Or Right$(folderPath, 1) = "/")

        folderPath = Left$(folderPath, Len(folderPath) - 1)
    Loop

    RemoveTrailingSlash = folderPath
End Function

Private Function GetFolderPath(ByVal fullPath As String) As String

    Dim slashPosition As Long

    ' 源工作簿已打开时，公式里的外部引用只有 [文件名]，没有文件夹；
    ' 此时返回空串，不能用 Left$(..., -1) 触发错误 5。
    slashPosition = InStrRev(fullPath, "\")
    If slashPosition = 0 Then Exit Function

    GetFolderPath = Left$(fullPath, slashPosition - 1)
End Function

Private Function GetFileName(ByVal fullPath As String) As String

    GetFileName = Mid$(fullPath, InStrRev(fullPath, "\") + 1)
End Function

Private Sub DeleteFileIfExists(ByVal filePath As String)

    On Error Resume Next

    If filePath <> vbNullString Then
        If Dir(filePath) <> vbNullString Then Kill filePath
    End If

    On Error GoTo 0
End Sub

Private Sub VerifyNonEmptyFile( _
    ByVal filePath As String, _
    ByVal itemLabel As String)

    If Dir(filePath) = vbNullString Then
        Err.Raise vbObjectError + 1218, , _
            itemLabel & U("672A,6210,529F,751F,6210,6587,4EF6,FF1A") & filePath
    End If

    If FileLen(filePath) <= 0 Then
        Err.Raise vbObjectError + 1219, , _
            itemLabel & U("751F,6210,4E86,7A7A,6587,4EF6,FF1A") & filePath
    End If
End Sub

Private Function ConfirmOverwrite(ParamArray filePaths() As Variant) As Boolean

    Dim i As Long
    Dim existingFiles As String

    For i = LBound(filePaths) To UBound(filePaths)
        If Dir(CStr(filePaths(i))) <> vbNullString Then
            existingFiles = existingFiles & CStr(filePaths(i)) & vbCrLf
        End If
    Next i

    If existingFiles <> vbNullString Then
        MsgBox U("4EE5,4E0B,6587,4EF6,5DF2,7ECF,5B58,5728,FF0C,4E3A,4FDD,62A4,65E7,7248,4E0D,4F1A,8986,76D6,FF1A") & _
               vbCrLf & vbCrLf & existingFiles & vbCrLf & _
               U("8BF7,4F7F,7528,65B0,7684,62A5,544A,540D,79F0,6216,9009,62E9,5176,4ED6,8F93,51FA,76EE,5F55,3002"), _
               vbExclamation
        ConfirmOverwrite = False
        Exit Function
    End If

    ConfirmOverwrite = True
End Function

Private Sub RestoreApplicationState( _
    ByVal oldCalculation As XlCalculation, _
    ByVal oldScreenUpdating As Boolean, _
    ByVal oldEnableEvents As Boolean, _
    ByVal oldDisplayAlerts As Boolean)

    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    Application.DisplayAlerts = oldDisplayAlerts
    Application.StatusBar = False
End Sub

'====================================================================
' locale-safe
'
' locale-safe
' locale-safe
' locale-safe
' locale-safe
'====================================================================

Public Sub InitializeAndScanExternalLinks()

    Dim settingsCreated As Boolean

    EnsureChineseHelperSheetNames

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.StatusBar = U("6B63,5728,521D,59CB,5316,8BBE,7F6E,5E76,626B,63CF,5916,90E8,94FE,63A5,2026")

    If Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        settingsCreated = True
        mSuppressInitializationMessage = True
        BuildAutomationSettingsSheet
        mSuppressInitializationMessage = False
    Else
        RemoveReportActionButtonsFromAutomationSheet ThisWorkbook.Worksheets(SETTINGS_SHEET)
        RemovePdfOutputFolderUi ThisWorkbook.Worksheets(SETTINGS_SHEET)
        RefreshPhotoInsertionSettings
        RefreshManualPrintSettings False
        EnsurePrintButtonsOnEligibleSheets ThisWorkbook
    End If

    RefreshAllExternalLinks

    If WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        ThisWorkbook.Worksheets(LinkMapSheetName()).Activate
    End If

    Application.StatusBar = False
    Application.ScreenUpdating = True

    If settingsCreated Then
        MsgBox U("81EA,52A8,5316,8BBE,7F6E,5DF2,521B,5EFA,FF0C,4E14,5DF2,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,3002") & vbCrLf & _
               U("8BF7,76F4,63A5,5728,94FE,63A5,9009,62E9,754C,9762,4E2D,4E3A,9700,8981,7684,94FE,63A5,9009,62E9,65B0,6E90,6587,4EF6,3002"), vbInformation
    Else
        MsgBox U("5DF2,91CD,65B0,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,3002") & vbCrLf & _
               U("539F,6709,81EA,52A8,5316,8BBE,7F6E,672A,88AB,8986,76D6,3002"), vbInformation
    End If

    Exit Sub

ErrorHandler:
    mSuppressInitializationMessage = False
    Application.StatusBar = False
    Application.ScreenUpdating = True
    MsgBox U("521D,59CB,5316,548C,626B,63CF,94FE,63A5,5931,8D25,FF1A") & vbCrLf & Err.Description, vbCritical
End Sub

Public Sub ScanAllExternalLinks()
    InitializeAndScanExternalLinks
End Sub

Public Sub OpenLinkSourceSelector()
    InitializeAndScanExternalLinks
End Sub

Public Sub SelectNewSourceForSelectedLinks()
    ChooseNewSourceForSelectedLinks
End Sub

Public Sub SelectAllPendingLinkSources()
    ChooseSourcesForAllReplacementRows
End Sub

Public Sub SaveSelectedExternalLinks()
    SaveExternalLinkMappings
End Sub

Public Sub GenerateReportWithCustomLinks()
    GenerateFinalReportsFromCurrentWorkbook
End Sub

Public Sub GenerateEmissionReport()
    GenerateFinalReportsFromCurrentWorkbook
End Sub

Public Sub GenerateEmissionReportFullWorkflow()
    GenerateEmissionReportCustomLinks
End Sub

Public Sub CheckPdfValidatorEnvironment()

    ' Kept only for compatibility with older buttons/macros. V79 no longer
    ' requires Python or an external PDF validator.
    MsgBox U("0056,0037,0039,5DF2,53D6,6D88,5916,90E8,0050,0044,0046,6821,9A8C,5668,4F9D,8D56,3002,0050,0044,0046,751F,6210,540E,4EC5,8FDB,884C,57FA,7840,6587,4EF6,5B8C,6574,6027,68C0,67E5,FF0C,9875,6570,3001,7A7A,767D,9875,548C,62A5,544A,5185,5BB9,7531,4EBA,5458,624B,5DE5,6821,6838,3002"), _
           vbInformation, U("0050,0044,0046,6821,6838,65B9,5F0F")
End Sub

Public Sub CheckResidualOldLinksNow()

    Dim validationLog As String

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        MsgBox U("7F3A,5C11,201C,94FE,63A5,66FF,6362,8BBE,7F6E,201D,5DE5,4F5C,8868,FF0C,8BF7,5148,6267,884C,521D,59CB,5316,5E76,626B,63CF,5916,90E8,94FE,63A5,3002"), _
               vbExclamation, U("65E7,94FE,63A5,6B8B,7559,68C0,67E5")
        Exit Sub
    End If

    If ValidateNoResidualReplacedLinks(ThisWorkbook, validationLog) Then
        MsgBox validationLog, vbInformation, U("65E7,94FE,63A5,6B8B,7559,68C0,67E5")
    Else
        MsgBox validationLog, vbCritical, U("65E7,94FE,63A5,6B8B,7559,68C0,67E5")
    End If
End Sub

Private Function LinkMapSheetName() As String
    LinkMapSheetName = U("94FE,63A5,66FF,6362,8BBE,7F6E")
End Function

Private Function FirstLinkMapRow() As Long
    FirstLinkMapRow = 5
End Function

'--------------------------------------------------------------------
' locale-safe
' locale-safe
'--------------------------------------------------------------------
Public Sub RefreshAllExternalLinks()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim savedMappings As Object
    Dim links As Variant
    Dim i As Long
    Dim outputRow As Long
    Dim linkSource As String
    Dim mapKey As String
    Dim savedItem As Variant
    Dim referenceCount As Long
    Dim referenceLocations As String
    Dim listSeparator As String
    Dim usageCounts As Object
    Dim usageLocations As Object
    Dim knownExcelSources As Object
    Dim discoveredExcelSources As Object
    Dim discoveredUsageCounts As Object
    Dim discoveredUsageLocations As Object
    Dim sourceKey As Variant
    Dim oldCalculation As XlCalculation
    Dim failureText As String

    EnsureChineseHelperSheetNames

    On Error GoTo ErrorHandler

    Set wb = ThisWorkbook
    Set savedMappings = CreateObject("Scripting.Dictionary")

    If WorksheetExists(wb, LinkMapSheetName()) Then
        Set ws = wb.Worksheets(LinkMapSheetName())
        SaveExistingLinkMappings ws, savedMappings
        DeleteLinkSelectorButtons ws
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add( _
            After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = LinkMapSheetName()
    End If

    Application.ScreenUpdating = False

    ' PERF: the panel sheet is a plain helper table. Suspending calculation
    ' while it is rebuilt avoids a dependency pass per written cell; the
    ' previous mode is restored on both the normal and the error path.
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.StatusBar = U("6B63,5728,8BFB,53D6,5168,90E8,0045,0078,0063,0065,006C,5916,90E8,94FE,63A5,5E76,7EDF,8BA1,5F15,7528,4F4D,7F6E,2026,2026")

    With ws
        .Range("A1:M1").Merge
        .Range("A1").Value = U("5916,90E8,94FE,63A5,81EA,5B9A,4E49,66FF,6362,8BBE,7F6E")
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 16
        .Range("A1").HorizontalAlignment = xlCenter

        .Range("A2:M2").Merge
        .Range("A2").Value = U("9ED8,8BA4,4FDD,7559,6240,6709,65E7,94FE,63A5,3002,53EA,9700,70B9,51FB,9700,8981,66FF,6362,7684,94FE,63A5,53F3,4FA7,201C,9009,62E9,201D,6309,94AE,FF1B,9009,62E9,6587,4EF6,540E,4F1A,81EA,52A8,6539,4E3A,201C,66FF,6362,201D,3002,672A,9009,62E9,7684,94FE,63A5,4E0D,4F1A,6821,9A8C,FF0C,4E5F,4E0D,4F1A,66F4,6362,3002")
        .Range("A2").WrapText = False

        .Range("A4:M4").Value = Array( _
            U("5E8F,53F7"), U("94FE,63A5,7C7B,578B"), U("5F53,524D,6E90,5B8C,6574,8DEF,5F84"), U("5F53,524D,6E90,6587,4EF6,540D"), _
            U("5904,7406,65B9,5F0F"), U("65B0,6E90,5B8C,6574,8DEF,5F84"), _
            U("65B0,6E90,6587,4EF6,8DEF,5F84"), U("5F15,7528,6B21,6570"), _
            U("4E3B,8981,5F15,7528,4F4D,7F6E,FF08,6700,591A,0032,0030,5904,FF09"), U("6821,9A8C,72B6,6001"), U("5907,6CE8"), U("9009,62E9,65B0,6E90"), _
            U("6E05,9664"))
    End With

    outputRow = FirstLinkMapRow()

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=xlLinkTypeExcelLinks)
    On Error GoTo ErrorHandler

    Set usageCounts = CreateObject("Scripting.Dictionary")
    Set usageLocations = CreateObject("Scripting.Dictionary")
    Set knownExcelSources = CreateObject("Scripting.Dictionary")
    Set discoveredExcelSources = CreateObject("Scripting.Dictionary")
    Set discoveredUsageCounts = CreateObject("Scripting.Dictionary")
    Set discoveredUsageLocations = CreateObject("Scripting.Dictionary")

    If IsEmpty(links) Then
        ScanExcelLinkUsage wb, Array(vbNullString), _
            usageCounts, usageLocations, discoveredExcelSources, _
            discoveredUsageCounts, discoveredUsageLocations
    Else
        ScanExcelLinkUsage wb, links, usageCounts, usageLocations, _
            discoveredExcelSources, discoveredUsageCounts, _
            discoveredUsageLocations

        For i = LBound(links) To UBound(links)
            linkSource = CStr(links(i))
            knownExcelSources(NormalizeLinkText(linkSource)) = linkSource
            referenceCount = CLng(usageCounts(i))
            referenceLocations = CStr(usageLocations(i))

            mapKey = LinkMappingKey(U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F"), linkSource)
            If savedMappings.Exists(mapKey) Then
                savedItem = savedMappings(mapKey)
            Else
                savedItem = Array(U("4FDD,7559"), vbNullString, vbNullString)
            End If

            WriteLinkMapRow ws, outputRow, outputRow - FirstLinkMapRow() + 1, _
                U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F"), linkSource, CStr(savedItem(0)), _
                CStr(savedItem(1)), referenceCount, referenceLocations, _
                CStr(savedItem(2))

            outputRow = outputRow + 1
        Next i
    End If

    For Each sourceKey In discoveredExcelSources.Keys
        linkSource = CStr(discoveredExcelSources(CStr(sourceKey)))

        If Not ExternalWorkbookSourceAlreadyKnown( _
            linkSource, knownExcelSources) Then

            referenceCount = CLng(discoveredUsageCounts(CStr(sourceKey)))
            referenceLocations = CStr(discoveredUsageLocations(CStr(sourceKey)))
            mapKey = LinkMappingKey( _
                U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F"), linkSource)
            If savedMappings.Exists(mapKey) Then
                savedItem = savedMappings(mapKey)
            Else
                savedItem = Array(U("4FDD,7559"), vbNullString, vbNullString)
            End If

            WriteLinkMapRow ws, outputRow, _
                outputRow - FirstLinkMapRow() + 1, _
                U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F"), _
                linkSource, CStr(savedItem(0)), CStr(savedItem(1)), _
                referenceCount, referenceLocations, CStr(savedItem(2))
            knownExcelSources(NormalizeLinkText(linkSource)) = linkSource
            outputRow = outputRow + 1
        End If
    Next sourceKey

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=xlLinkTypeOLELinks)
    On Error GoTo ErrorHandler

    If Not IsEmpty(links) Then
        For i = LBound(links) To UBound(links)
            linkSource = CStr(links(i))
            referenceCount = 0
            referenceLocations = U("004F,004C,0045,5BF9,8C61,6216,94FE,63A5,5BF9,8C61")

            mapKey = LinkMappingKey(U("004F,004C,0045,94FE,63A5"), linkSource)
            If savedMappings.Exists(mapKey) Then
                savedItem = savedMappings(mapKey)
            Else
                savedItem = Array(U("4FDD,7559"), vbNullString, vbNullString)
            End If

            WriteLinkMapRow ws, outputRow, outputRow - FirstLinkMapRow() + 1, _
                U("004F,004C,0045,94FE,63A5"), linkSource, CStr(savedItem(0)), _
                CStr(savedItem(1)), referenceCount, referenceLocations, _
                CStr(savedItem(2))

            outputRow = outputRow + 1
        Next i
    End If

    If outputRow = FirstLinkMapRow() Then
        ws.Cells(outputRow, "C").Value = U("5F53,524D,5DE5,4F5C,7C3F,672A,53D1,73B0,0045,0078,0063,0065,006C,6216,004F,004C,0045,5916,90E8,94FE,63A5,3002")
    Else
        listSeparator = Application.International(xlListSeparator)
        With ws.Range("E" & FirstLinkMapRow() & ":E" & outputRow - 1)
            .Validation.Delete
            .Validation.Add _
                Type:=xlValidateList, _
                AlertStyle:=xlValidAlertStop, _
                Operator:=xlBetween, _
                Formula1:=U("66FF,6362") & listSeparator & U("4FDD,7559")
        End With
    End If

    FormatLinkMapSheet ws, outputRow - 1
    CreateLinkPanelActionButtons ws
    CreateLinkRowSelectionButtons ws, outputRow - 1
    ws.Activate
    ws.Range("A1").Select

    Application.StatusBar = False
    Application.Calculation = oldCalculation
    Application.ScreenUpdating = True

    If Not mSuppressWorkflowPreparationMessages Then
        MsgBox U("5916,90E8,94FE,63A5,626B,63CF,5B8C,6210,3002") & vbCrLf & _
               U("672C,6B21,8BFB,53D6,5230,0020") & CStr(outputRow - FirstLinkMapRow()) & U("0020,6761,94FE,63A5,3002") & vbCrLf & _
               U("8BF7,70B9,51FB,6BCF,6761,94FE,63A5,53F3,4FA7,7684,201C,9009,62E9,6587,4EF6,201D,6309,94AE,6307,5B9A,65B0,6E90,3002"), _
               vbInformation, U("94FE,63A5,626B,63CF")
    End If
    Exit Sub

ErrorHandler:
    ' The message is captured before any further On Error statement, because
    ' On Error resets the Err object.
    failureText = Err.Description

    Application.StatusBar = False
    On Error Resume Next
    If oldCalculation <> 0 Then Application.Calculation = oldCalculation
    On Error GoTo 0
    Application.ScreenUpdating = True
    MsgBox U("626B,63CF,5916,90E8,94FE,63A5,5931,8D25,FF1A") & failureText, vbCritical, U("94FE,63A5,626B,63CF")
End Sub

Private Sub SaveExistingLinkMappings( _
    ByVal ws As Worksheet, _
    ByVal savedMappings As Object)

    Dim lastRow As Long
    Dim rowIndex As Long
    Dim linkType As String
    Dim oldSource As String
    Dim actionText As String
    Dim newSource As String
    Dim noteText As String
    Dim mapKey As String

    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        linkType = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
        oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))

        If linkType <> vbNullString And oldSource <> vbNullString Then
            actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
            newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
            noteText = Trim$(CStr(ws.Cells(rowIndex, "K").Value))

            ' V9 migration: an old pending Replace row with no selected file
            ' becomes Keep, so only explicitly selected links are replaced.
            If actionText = U("66FF,6362") And newSource = vbNullString Then
                actionText = U("4FDD,7559")
            ElseIf actionText = U("66FF,6362") And _
                   IsCompletedLinkMappingSource(oldSource, newSource) Then
                actionText = U("4FDD,7559")
            End If

            mapKey = LinkMappingKey(linkType, oldSource)
            savedMappings(mapKey) = Array(actionText, newSource, noteText)
        End If
    Next rowIndex
End Sub

Private Sub WriteLinkMapRow( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal sequenceNumber As Long, _
    ByVal linkType As String, _
    ByVal oldSource As String, _
    ByVal actionText As String, _
    ByVal newSource As String, _
    ByVal referenceCount As Long, _
    ByVal referenceLocations As String, _
    ByVal noteText As String)

    ' PERF: columns A to I are written in one assignment instead of nine.
    ' Column J is still derived from the value read back out of column E, so
    ' the stored validation text is identical to before.
    ws.Range(ws.Cells(rowIndex, "A"), ws.Cells(rowIndex, "I")).Value = _
        Array(sequenceNumber, linkType, oldSource, LinkSourceFileName(oldSource), _
              IIf(actionText = vbNullString, U("66FF,6362"), actionText), _
              newSource, LinkSourceFileName(newSource), referenceCount, referenceLocations)

    ws.Cells(rowIndex, "J").Value = ValidateMappingRowText( _
        CStr(ws.Cells(rowIndex, "E").Value), newSource)
    ws.Cells(rowIndex, "K").Value = noteText

    If Trim$(newSource) <> vbNullString Then
        SetLinkMapHyperlinkCell ws, rowIndex, newSource
    Else
        ClearLinkMapHyperlinkCell ws, rowIndex
    End If
End Sub

Private Sub FormatLinkMapSheet(ByVal ws As Worksheet, ByVal lastRow As Long)

    Dim borderLastRow As Long

    ' Keep the full link data in hidden columns, but show only the fields
    ' needed for normal operation: sequence, old file, action, new source path,
    ' validation status and the file-picker button.
    With ws.Range("A4:M4")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
        .WrapText = False
    End With

    If lastRow >= FirstLinkMapRow() Then
        With ws.Range("A" & FirstLinkMapRow() & ":M" & lastRow)
            .Borders.LineStyle = xlContinuous
            .VerticalAlignment = xlCenter
            .WrapText = False
            .RowHeight = 24
        End With
    End If

    ' V92: keep a continuous cell grid across the whole operational block,
    ' including title/description/toolbar rows and the no-link placeholder row.
    borderLastRow = lastRow
    If borderLastRow < FirstLinkMapRow() Then borderLastRow = FirstLinkMapRow()
    With ws.Range("A1:M" & CStr(borderLastRow))
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    ' Visible compact columns.
    ws.Columns("A").ColumnWidth = 6
    ws.Columns("D").ColumnWidth = 38
    ws.Columns("E").ColumnWidth = 11
    ws.Columns("G").ColumnWidth = 65
    ws.Columns("J").ColumnWidth = 18
    ws.Columns("L").ColumnWidth = 14
    ws.Columns("M").ColumnWidth = 14

    ' Internal detail columns remain available to the macros but are hidden.
    ws.Columns("B:C").Hidden = True
    ws.Columns("F").Hidden = True
    ws.Columns("H:I").Hidden = True
    ws.Columns("K").Hidden = True

    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 20
    ws.Rows(3).RowHeight = 26
    ws.Rows(4).RowHeight = 24

    ws.Range("A4:M4").AutoFilter
    ws.Activate
    ' V92: match Photo/Print sheets. Blank cells keep normal Excel gridlines,
    ' while the operational table above also has explicit borders.
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.Zoom = 90
    ActiveWindow.FreezePanes = False
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Sub DeleteLinkSelectorButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim objectName As String
    Dim allButtons As Object
    Dim oneButton As Object

    ' PERF: ws.Buttons rebuilds a collection on every reference, so it is
    ' resolved once and each item is fetched once. Same items, same order.
    On Error Resume Next
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        Set oneButton = allButtons(i)
        objectName = oneButton.Name
        If Left$(objectName, Len(LINK_ROW_BUTTON_PREFIX)) = LINK_ROW_BUTTON_PREFIX Or _
           Left$(objectName, Len(LINK_ROW_CLEAR_PREFIX)) = LINK_ROW_CLEAR_PREFIX Or _
           Left$(objectName, Len(LINK_PANEL_BUTTON_PREFIX)) = LINK_PANEL_BUTTON_PREFIX Then
            oneButton.Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub CreateLinkPanelActionButtons(ByVal ws As Worksheet)

    DeletePanelActionButtons ws

    ' The normal workflow actions are shown in one compact panel row.
    AddPanelButton ws, "A3:D3", LINK_PANEL_BUTTON_PREFIX & "Scan", _
        U("521D,59CB,5316,5E76,626B,63CF"), "InitializeAndScanExternalLinks"

    AddPanelButton ws, "E3:G3", LINK_PANEL_BUTTON_PREFIX & "ChooseAll", _
        U("9010,6761,9009,62E9"), "SelectAllPendingLinkSources"

    AddPanelButton ws, "H3:J3", LINK_PANEL_BUTTON_PREFIX & "Validate", _
        U("6821,9A8C"), "ValidateLinkSourceMappingsUI"

    AddPanelButton ws, "K3:L3", LINK_PANEL_BUTTON_PREFIX & "Apply", _
        U("66FF,6362,94FE,63A5"), "ApplyCustomLinksToCurrentWorkbook"

    AddPanelButton ws, "M3:M3", LINK_PANEL_BUTTON_PREFIX & "Save", _
        U("4FDD,5B58,94FE,63A5"), "SaveExternalLinkMappings"
End Sub

Private Sub DeletePanelActionButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim objectName As String
    Dim allButtons As Object
    Dim oneButton As Object

    ' PERF: ws.Buttons rebuilds a collection on every reference, so it is
    ' resolved once and each item is fetched once. Same items, same order.
    On Error Resume Next
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        Set oneButton = allButtons(i)
        objectName = oneButton.Name
        If Left$(objectName, Len(LINK_PANEL_BUTTON_PREFIX)) = LINK_PANEL_BUTTON_PREFIX Then
            oneButton.Delete
        End If
    Next i
    On Error GoTo 0
End Sub

' 设置页的三个操作按钮统一文字样式，不改变其他面板按钮的默认字号。
Public Sub ApplySettingsActionButtonTextStyle(ByVal buttonObject As Object)
    With buttonObject.Font
        .Name = U("5B8B,4F53")
        .Size = 11
        .Bold = True
    End With
End Sub

Private Sub AddPanelButton( _
    ByVal ws As Worksheet, _
    ByVal targetAddress As String, _
    ByVal buttonName As String, _
    ByVal buttonCaption As String, _
    ByVal macroName As String)

    Dim targetRange As Range
    Dim buttonObject As Object

    Set targetRange = ws.Range(targetAddress)
    Set buttonObject = ws.Buttons.Add( _
        targetRange.Left + 2, _
        targetRange.Top + 2, _
        targetRange.Width - 4, _
        targetRange.Height - 4)

    With buttonObject
        .Name = buttonName
        .Caption = buttonCaption
        .OnAction = WorkbookMacroName(macroName)
        .Placement = xlMoveAndSize
        .Font.Size = 9
    End With
End Sub

Private Sub CreateLinkRowSelectionButtons( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long)

    Dim rowIndex As Long
    Dim targetRange As Range
    Dim buttonObject As Object
    Dim buttonName As String

    DeleteRowSelectionButtons ws

    If lastRow < FirstLinkMapRow() Then Exit Sub

    For rowIndex = FirstLinkMapRow() To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, "C").Value)) <> vbNullString Then
            Set targetRange = ws.Cells(rowIndex, "L")
            buttonName = LINK_ROW_BUTTON_PREFIX & CStr(rowIndex)

            Set buttonObject = ws.Buttons.Add( _
                targetRange.Left + 2, _
                targetRange.Top + 1, _
                targetRange.Width - 4, _
                targetRange.Height - 2)

            With buttonObject
                .Name = buttonName
                .Caption = U("9009,62E9")
                .OnAction = WorkbookMacroName("SelectSourceForLinkRow")
                .Placement = xlMoveAndSize
                .Font.Size = 9
            End With

            Set targetRange = ws.Cells(rowIndex, "M")
            buttonName = LINK_ROW_CLEAR_PREFIX & CStr(rowIndex)

            Set buttonObject = ws.Buttons.Add( _
                targetRange.Left + 2, _
                targetRange.Top + 1, _
                targetRange.Width - 4, _
                targetRange.Height - 2)

            With buttonObject
                .Name = buttonName
                .Caption = U("6E05,9664")
                .OnAction = WorkbookMacroName("ClearSourceForLinkRow")
                .Placement = xlMoveAndSize
                .Font.Size = 9
            End With
        End If
    Next rowIndex
End Sub

Private Sub DeleteRowSelectionButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim objectName As String
    Dim allButtons As Object
    Dim oneButton As Object

    ' PERF: ws.Buttons rebuilds a collection on every reference, so it is
    ' resolved once and each item is fetched once. Same items, same order.
    On Error Resume Next
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        Set oneButton = allButtons(i)
        objectName = oneButton.Name
        If Left$(objectName, Len(LINK_ROW_BUTTON_PREFIX)) = LINK_ROW_BUTTON_PREFIX Or _
           Left$(objectName, Len(LINK_ROW_CLEAR_PREFIX)) = LINK_ROW_CLEAR_PREFIX Then
            oneButton.Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Private Function WorkbookMacroName(ByVal macroName As String) As String
    WorkbookMacroName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
End Function

Public Sub SelectSourceForLinkRow()

    Dim ws As Worksheet
    Dim callerName As String
    Dim rowIndex As Long
    Dim oldFileName As String
    Dim newSource As String

    On Error GoTo ErrorHandler

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        RefreshAllExternalLinks
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    callerName = CStr(Application.Caller)

    If Left$(callerName, Len(LINK_ROW_BUTTON_PREFIX)) <> LINK_ROW_BUTTON_PREFIX Then
        MsgBox U("8BF7,901A,8FC7,94FE,63A5,9009,62E9,754C,9762,4E2D,7684,201C,9009,62E9,6587,4EF6,201D,6309,94AE,8FD0,884C,672C,5B8F,3002"), vbInformation
        Exit Sub
    End If

    rowIndex = CLng(Mid$(callerName, Len(LINK_ROW_BUTTON_PREFIX) + 1))
    SynchronizeCompletedLinkMappingRow ThisWorkbook, ws, rowIndex
    oldFileName = Trim$(CStr(ws.Cells(rowIndex, "D").Value))

    newSource = PickOneExcelFile( _
        U("8BF7,9009,62E9,201C") & oldFileName & U("201D,5BF9,5E94,7684,65B0,6E90,6587,4EF6"))

    If newSource = vbNullString Then Exit Sub

    SetLinkMappingRowSource ws, rowIndex, newSource
    ws.Activate
    ws.Cells(rowIndex, "F").Select
    Exit Sub

ErrorHandler:
    MsgBox U("9009,62E9,65B0,6E90,6587,4EF6,5931,8D25,FF1A") & Err.Description, vbCritical
End Sub

Public Sub ClearSourceForLinkRow()

    Dim ws As Worksheet
    Dim callerName As String
    Dim rowIndex As Long

    On Error GoTo ErrorHandler

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        RefreshAllExternalLinks
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    callerName = CStr(Application.Caller)

    If Left$(callerName, Len(LINK_ROW_CLEAR_PREFIX)) <> LINK_ROW_CLEAR_PREFIX Then
        MsgBox U("8BF7,901A,8FC7,94FE,63A5,754C,9762,4E2D,7684,201C,6E05,9664,201D,6309,94AE,8FD0,884C,672C,5B8F,3002"), vbInformation
        Exit Sub
    End If

    rowIndex = CLng(Mid$(callerName, Len(LINK_ROW_CLEAR_PREFIX) + 1))

    ' Same effect as clearing a selected row: keep the old link and drop the
    ' chosen new source.
    ws.Cells(rowIndex, "E").Value = U("4FDD,7559")
    ws.Cells(rowIndex, "F").ClearContents
    ClearLinkMapHyperlinkCell ws, rowIndex
    ws.Cells(rowIndex, "J").Value = U("4FDD,7559,65E7,6E90")

    ws.Activate
    ws.Cells(rowIndex, "E").Select
    Exit Sub

ErrorHandler:
    MsgBox U("6E05,9664,65B0,6E90,5931,8D25,FF1A") & Err.Description, vbCritical
End Sub

' Return True only when the selected file is a replacement source.
Private Function SetLinkMappingRowSource( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal newSource As String) As Boolean

    If IsCompletedLinkMappingSource(CStr(ws.Cells(rowIndex, "C").Value2), newSource) Then
        ws.Cells(rowIndex, "E").Value = U("4FDD,7559")
        ws.Cells(rowIndex, "F").Value2 = Trim$(CStr(ws.Cells(rowIndex, "C").Value2))
        SetLinkMapHyperlinkCell ws, rowIndex, CStr(ws.Cells(rowIndex, "F").Value2)
        ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(U("4FDD,7559"), vbNullString)
        Exit Function
    End If

    ws.Cells(rowIndex, "E").Value = U("66FF,6362")
    ws.Cells(rowIndex, "F").Value = newSource
    SetLinkMapHyperlinkCell ws, rowIndex, newSource
    ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(U("66FF,6362"), newSource)
    SetLinkMappingRowSource = True
End Function

Private Sub SetLinkMapHyperlinkCell( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal sourcePath As String)

    Dim targetCell As Range

    Set targetCell = ws.Cells(rowIndex, "G")
    sourcePath = Trim$(sourcePath)

    On Error Resume Next
    targetCell.Hyperlinks.Delete
    On Error GoTo 0

    If sourcePath = vbNullString Then
        targetCell.ClearContents
        Exit Sub
    End If

    targetCell.NumberFormat = "@"
    targetCell.Value2 = sourcePath

    ' A long or unusual path can exceed Excel's hyperlink limits. The full
    ' path remains visible in G and stored in F if hyperlink creation fails.
    On Error Resume Next
    ws.Hyperlinks.Add _
        Anchor:=targetCell, _
        Address:=sourcePath, _
        TextToDisplay:=sourcePath
    On Error GoTo 0
End Sub

Private Sub ClearLinkMapHyperlinkCell( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long)

    Dim targetCell As Range

    Set targetCell = ws.Cells(rowIndex, "G")

    On Error Resume Next
    targetCell.Hyperlinks.Delete
    On Error GoTo 0
    targetCell.ClearContents
End Sub

Private Function ExactCurrentLinkSource( _
    ByVal wb As Workbook, _
    ByVal expectedSource As String, _
    ByVal linkType As XlLinkType) As String

    Dim links As Variant
    Dim i As Long
    Dim expectedNormalized As String
    Dim candidateNormalized As String

    expectedSource = Trim$(expectedSource)
    If expectedSource = vbNullString Then Exit Function

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=linkType)
    On Error GoTo 0

    If IsEmpty(links) Then Exit Function

    expectedNormalized = NormalizeLinkText(expectedSource)

    For i = LBound(links) To UBound(links)
        candidateNormalized = NormalizeLinkText(CStr(links(i)))
        If StrComp(candidateNormalized, expectedNormalized, vbTextCompare) = 0 Then
            ExactCurrentLinkSource = CStr(links(i))
            Exit Function
        End If
    Next i
End Function

Private Function LinkTypeFromMappingText(ByVal linkTypeText As String) As XlLinkType
    If Trim$(linkTypeText) = U("004F,004C,0045,94FE,63A5") Then
        LinkTypeFromMappingText = xlLinkTypeOLELinks
    Else
        LinkTypeFromMappingText = xlLinkTypeExcelLinks
    End If
End Function

Private Sub RebaseLinkMappingRowToCurrentSource( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal currentSource As String)

    currentSource = Trim$(currentSource)
    If currentSource = vbNullString Then Exit Sub

    ws.Cells(rowIndex, "C").Value = currentSource
    ws.Cells(rowIndex, "D").Value = LinkSourceFileName(currentSource)
    ws.Cells(rowIndex, "E").Value = U("4FDD,7559")
    ws.Cells(rowIndex, "F").Value2 = currentSource
    SetLinkMapHyperlinkCell ws, rowIndex, currentSource
    ws.Cells(rowIndex, "J").Value = _
        U("5F53,524D,6E90,5DF2,540C,6B65,FF0C,53EF,7EE7,7EED,9009,62E9,65B0,6E90")
End Sub

Private Function IsCompletedLinkMappingSource( _
    ByVal currentSource As String, _
    ByVal displayedSource As String) As Boolean

    If Trim$(displayedSource) = vbNullString Then Exit Function
    IsCompletedLinkMappingSource = StrComp( _
        NormalizeLinkText(currentSource), NormalizeLinkText(displayedSource), _
        vbTextCompare) = 0
End Function

Private Function RestoreCompletedLinkMappingAsKeep( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long, _
    ByRef actionText As String, _
    ByVal oldSource As String, _
    ByVal newSource As String) As Boolean

    If actionText <> U("66FF,6362") Then Exit Function
    If Not IsCompletedLinkMappingSource(oldSource, newSource) Then Exit Function

    ' A completed row displays its current source in F. Selecting Replace
    ' without choosing another file leaves the completed mapping as Keep.
    actionText = U("4FDD,7559")
    ws.Cells(rowIndex, "E").Value = actionText
    RestoreCompletedLinkMappingAsKeep = True
End Function

Private Function SynchronizeCompletedLinkMappingRow( _
    ByVal wb As Workbook, _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long) As Boolean

    Dim actionText As String
    Dim linkTypeText As String
    Dim oldSource As String
    Dim configuredNewSource As String
    Dim currentOldSource As String
    Dim currentNewSource As String
    Dim linkType As XlLinkType

    If rowIndex < FirstLinkMapRow() Then Exit Function

    actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
    If actionText <> U("66FF,6362") Then Exit Function

    oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))
    configuredNewSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
    If oldSource = vbNullString Or configuredNewSource = vbNullString Then Exit Function

    linkTypeText = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
    linkType = LinkTypeFromMappingText(linkTypeText)

    currentOldSource = ResolveCurrentLinkSource(wb, oldSource, linkType)
    If currentOldSource <> vbNullString Then Exit Function

    currentNewSource = ExactCurrentLinkSource(wb, configuredNewSource, linkType)
    If currentNewSource = vbNullString Then Exit Function

    RebaseLinkMappingRowToCurrentSource ws, rowIndex, currentNewSource
    SynchronizeCompletedLinkMappingRow = True
End Function

Private Sub SynchronizeCompletedLinkMappingsWithWorkbook(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    If Not WorksheetExists(wb, LinkMapSheetName()) Then Exit Sub

    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, "C").Value)) <> vbNullString Then
            SynchronizeCompletedLinkMappingRow wb, ws, rowIndex
        End If
    Next rowIndex
End Sub

Private Sub SynchronizeSelectedCompletedLinkMappings( _
    ByVal wb As Workbook, _
    ByVal ws As Worksheet, _
    ByVal selectedRange As Range)

    Dim area As Range
    Dim rowRange As Range
    Dim rowIndex As Long
    Dim processedRows As Object

    Set processedRows = CreateObject("Scripting.Dictionary")

    For Each area In selectedRange.Areas
        For Each rowRange In area.Rows
            rowIndex = rowRange.Row
            If rowIndex >= FirstLinkMapRow() Then
                If Not processedRows.Exists(CStr(rowIndex)) Then
                    SynchronizeCompletedLinkMappingRow wb, ws, rowIndex
                    processedRows(CStr(rowIndex)) = True
                End If
            End If
        Next rowRange
    Next area
End Sub

Private Sub RebaseValidatedLinkMappings(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim actionText As String
    Dim linkTypeText As String
    Dim newSource As String
    Dim currentNewSource As String
    Dim linkType As XlLinkType

    If Not WorksheetExists(wb, LinkMapSheetName()) Then Exit Sub

    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
        If actionText = U("66FF,6362") Then
            newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
            linkTypeText = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
            linkType = LinkTypeFromMappingText(linkTypeText)
            currentNewSource = ExactCurrentLinkSource(wb, newSource, linkType)

            If currentNewSource <> vbNullString Then
                RebaseLinkMappingRowToCurrentSource ws, rowIndex, currentNewSource
            End If
        End If
    Next rowIndex
End Sub

Private Sub PrepareExternalLinkMappingsForAutomaticSave(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim actionText As String
    Dim oldSource As String
    Dim newSource As String

    If Not WorksheetExists(wb, LinkMapSheetName()) Then Exit Sub

    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))

        If oldSource <> vbNullString Then
            actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
            newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
            RestoreCompletedLinkMappingAsKeep ws, rowIndex, actionText, oldSource, newSource

            If actionText = U("66FF,6362") Then
                If newSource <> vbNullString Then
                    SetLinkMapHyperlinkCell ws, rowIndex, newSource
                Else
                    ClearLinkMapHyperlinkCell ws, rowIndex
                End If
                ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, newSource)
            ElseIf actionText = U("4FDD,7559") Then
                If IsCompletedLinkMappingSource(oldSource, newSource) Then
                    SetLinkMapHyperlinkCell ws, rowIndex, newSource
                Else
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                End If
                ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, vbNullString)
            Else
                ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, newSource)
            End If
        End If
    Next rowIndex
End Sub

Private Function ExecuteFastWorkbookSave( _
    ByVal wb As Workbook, _
    ByVal saveMode As Long, _
    ByVal targetPath As String, _
    ByVal targetFormat As Long, _
    ByRef failureText As String) As Boolean

    Dim oldDisplayAlerts As Boolean
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim enableEventsSupported As Boolean
    Dim oldCalculateBeforeSave As Boolean
    Dim calculateBeforeSaveSupported As Boolean
    Dim oldAskToUpdateLinks As Boolean
    Dim askToUpdateLinksSupported As Boolean
    Dim oldStatusBar As Variant
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureDescription As String

    failureText = vbNullString
    On Error GoTo SaveFailed

    If wb Is Nothing Then
        Err.Raise vbObjectError + 1730, , U("5DE5,4F5C,7C3F,5BF9,8C61,4E0D,53EF,7528,3002")
    End If

    If saveMode = FAST_SAVE_NORMAL Then
        If wb.ReadOnly Then
            Err.Raise vbObjectError + 1731, , U("5DE5,4F5C,7C3F,4E3A,53EA,8BFB,72B6,6001,FF0C,65E0,6CD5,539F,4F4D,7F6E,4FDD,5B58,3002")
        End If
    ElseIf Trim$(targetPath) = vbNullString Then
        Err.Raise vbObjectError + 1732, , U("76EE,6807,4FDD,5B58,8DEF,5F84,4E3A,7A7A,3002")
    End If

    oldDisplayAlerts = Application.DisplayAlerts
    oldScreenUpdating = Application.ScreenUpdating
    oldStatusBar = Application.StatusBar
    enableEventsSupported = TryGetApplicationBooleanProperty( _
        "EnableEvents", oldEnableEvents)
    calculateBeforeSaveSupported = TryGetApplicationBooleanProperty( _
        "CalculateBeforeSave", oldCalculateBeforeSave)
    askToUpdateLinksSupported = TryGetApplicationBooleanProperty( _
        "AskToUpdateLinks", oldAskToUpdateLinks)
    stateCaptured = True

    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    If enableEventsSupported Then
        TrySetApplicationBooleanProperty "EnableEvents", False
    End If
    If calculateBeforeSaveSupported Then
        TrySetApplicationBooleanProperty "CalculateBeforeSave", False
    End If
    If askToUpdateLinksSupported Then
        TrySetApplicationBooleanProperty "AskToUpdateLinks", False
    End If

    Select Case saveMode
        Case FAST_SAVE_NORMAL
            Application.StatusBar = U("6B63,5728,4FDD,5B58,5DE5,4F5C,7C3F,FF08,8DF3,8FC7,4FDD,5B58,524D,91CD,590D,8BA1,7B97,FF09,2026,2026")
            DoEvents
            wb.Save

            If Not wb.Saved Then
                Err.Raise vbObjectError + 1733, , _
                    U("5DE5,4F5C,7C3F,4FDD,5B58,540E,4ECD,5904,4E8E,672A,4FDD,5B58,72B6,6001,3002")
            End If

        Case FAST_SAVE_AS
            Application.StatusBar = U("6B63,5728,53E6,5B58,5DE5,4F5C,7C3F,2026,2026")
            DoEvents
            wb.SaveAs _
                Filename:=targetPath, _
                FileFormat:=targetFormat, _
                CreateBackup:=False

            If Dir$(targetPath) = vbNullString Then
                Err.Raise vbObjectError + 1734, , _
                    U("76EE,6807,6587,4EF6,672A,751F,6210,FF1A") & targetPath
            End If

        Case FAST_SAVE_COPY
            Application.StatusBar = U("6B63,5728,521B,5EFA,5DE5,4F5C,7C3F,526F,672C,2026,2026")
            DoEvents
            wb.SaveCopyAs targetPath

            If Dir$(targetPath) = vbNullString Then
                Err.Raise vbObjectError + 1735, , _
                    U("76EE,6807,6587,4EF6,672A,751F,6210,FF1A") & targetPath
            End If

        Case Else
            Err.Raise vbObjectError + 1736, , U("672A,77E5,7684,5DE5,4F5C,7C3F,4FDD,5B58,6A21,5F0F,3002")
    End Select

    ExecuteFastWorkbookSave = True

CleanExit:
    On Error Resume Next
    If stateCaptured Then
        Application.StatusBar = oldStatusBar
        If askToUpdateLinksSupported Then
            TrySetApplicationBooleanProperty _
                "AskToUpdateLinks", oldAskToUpdateLinks
        End If
        If calculateBeforeSaveSupported Then
            TrySetApplicationBooleanProperty _
                "CalculateBeforeSave", oldCalculateBeforeSave
        End If
        If enableEventsSupported Then
            TrySetApplicationBooleanProperty "EnableEvents", oldEnableEvents
        End If
        Application.DisplayAlerts = oldDisplayAlerts
        Application.ScreenUpdating = oldScreenUpdating
    End If
    On Error GoTo 0
    Exit Function

SaveFailed:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureDescription = Err.Description
    failureText = CStr(failureNumber) & " - " & failureDescription
    ExecuteFastWorkbookSave = False
    Resume CleanExit
End Function

Private Sub SaveWorkbookOrRaise(ByVal wb As Workbook)

    Dim failureText As String

    If Not SaveWorkbookAutomatically(wb, failureText) Then
        Err.Raise vbObjectError + 1737, , failureText
    End If
End Sub

Private Sub SaveWorkbookAsOrRaise( _
    ByVal wb As Workbook, _
    ByVal targetPath As String, _
    ByVal targetFormat As Long)

    Dim failureText As String

    If Not ExecuteFastWorkbookSave( _
        wb, FAST_SAVE_AS, targetPath, targetFormat, failureText) Then

        Err.Raise vbObjectError + 1738, , failureText
    End If
End Sub

Private Sub SaveWorkbookCopyOrRaise( _
    ByVal wb As Workbook, _
    ByVal targetPath As String)

    Dim failureText As String

    If Not ExecuteFastWorkbookSave( _
        wb, FAST_SAVE_COPY, targetPath, 0, failureText) Then

        Err.Raise vbObjectError + 1739, , failureText
    End If
End Sub

' 工作版副本里的报告包日志已更新后再保存一次；保存失败按出具失败处理
Private Sub PersistDeliveryWorkbookLog(ByVal wb As Workbook)

    Dim failureText As String

    If Not ExecuteFastWorkbookSave( _
        wb, FAST_SAVE_NORMAL, vbNullString, 0, failureText) Then

        Err.Raise vbObjectError + 1740, , failureText
    End If
End Sub

' 失败路径上的同一保存：不再抛错，保存不成功时工作版只缺终态行，不影响失败处理本身
Private Sub PersistDeliveryWorkbookLogQuietly(ByVal wb As Workbook)

    Dim failureText As String

    On Error Resume Next
    ExecuteFastWorkbookSave wb, FAST_SAVE_NORMAL, vbNullString, 0, failureText
    On Error GoTo 0
End Sub

Public Sub SafeSaveCurrentTemplate()

    Dim failureText As String

    If SaveWorkbookAutomatically(ThisWorkbook, failureText) Then
        MsgBox U("4FDD,5B58,5B8C,6210,3002"), vbInformation, _
               U("5B89,5168,4FDD,5B58,6A21,677F")
    Else
        MsgBox U("4FDD,5B58,5931,8D25,FF1A") & vbCrLf & failureText, _
               vbCritical, U("5B89,5168,4FDD,5B58,6A21,677F")
    End If
End Sub

Private Function SaveWorkbookAutomatically( _
    ByVal wb As Workbook, _
    ByRef failureText As String) As Boolean

    Dim savedSuccessfully As Boolean

    failureText = vbNullString
    On Error GoTo SaveFailed

    If wb.Path = vbNullString Then
        savedSuccessfully = PromptSaveCurrentWorkbookOnce(wb)
        If Not savedSuccessfully Then
            failureText = U("7528,6237,53D6,6D88,4FDD,5B58,FF0C,64CD,4F5C,5DF2,505C,6B62,3002")
            Exit Function
        End If
    Else
        savedSuccessfully = ExecuteFastWorkbookSave( _
            wb, FAST_SAVE_NORMAL, vbNullString, 0, failureText)
    End If

    SaveWorkbookAutomatically = savedSuccessfully
    Exit Function

SaveFailed:
    failureText = CStr(Err.Number) & " - " & Err.Description
End Function

Public Sub SaveExternalLinkMappings()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim actionText As String
    Dim oldSource As String
    Dim newSource As String
    Dim savedCount As Long
    Dim restoredCount As Long
    Dim missingCount As Long
    Dim details As String
    Dim messageText As String
    Dim saveFailureText As String
    Dim oldScreenUpdating As Boolean
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo ErrorHandler

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        RefreshAllExternalLinks
        If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then Exit Sub
    End If

    SynchronizeCompletedLinkMappingsWithWorkbook ThisWorkbook
    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    oldScreenUpdating = Application.ScreenUpdating
    stateCaptured = True
    Application.ScreenUpdating = False

    For rowIndex = FirstLinkMapRow() To lastRow
        oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))

        If oldSource <> vbNullString Then
            actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
            newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
            If RestoreCompletedLinkMappingAsKeep( _
                ws, rowIndex, actionText, oldSource, newSource) Then
                restoredCount = restoredCount + 1
            End If

            If actionText = U("66FF,6362") Then
                If newSource <> vbNullString Then
                    SetLinkMapHyperlinkCell ws, rowIndex, newSource
                    ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, newSource)
                    savedCount = savedCount + 1
                Else
                    ClearLinkMapHyperlinkCell ws, rowIndex
                    ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, newSource)
                    missingCount = missingCount + 1
                    AppendLog details, U("7B2C") & CStr(rowIndex) & _
                        U("884C,FF1A,5DF2,9009,62E9,201C,66FF,6362,201D,FF0C,4F46,672A,6307,5B9A,65B0,6E90,6587,4EF6,3002")
                End If
            ElseIf actionText = U("4FDD,7559") Then
                If IsCompletedLinkMappingSource(oldSource, newSource) Then
                    SetLinkMapHyperlinkCell ws, rowIndex, newSource
                Else
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                End If
                ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, vbNullString)
            Else
                ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, newSource)
            End If
        End If
    Next rowIndex

    Application.ScreenUpdating = oldScreenUpdating
    stateCaptured = False

    If savedCount = 0 And restoredCount = 0 Then
        messageText = U("6CA1,6709,53EF,4FDD,5B58,7684,5916,90E8,94FE,63A5,8BBE,7F6E,3002,8BF7,5148,9009,62E9,66FF,6362,6587,4EF6,3002")
        If missingCount > 0 And Trim$(details) <> vbNullString Then
            messageText = messageText & vbCrLf & vbCrLf & details
        End If
        MsgBox messageText, IIf(missingCount > 0, vbExclamation, vbInformation), _
               U("4FDD,5B58,94FE,63A5")
        Exit Sub
    End If

    On Error Resume Next
    If ThisWorkbook.Path = vbNullString Then
        If Not PromptSaveCurrentWorkbookOnce(ThisWorkbook) Then
            saveFailureText = U("672A,9009,62E9,4FDD,5B58,4F4D,7F6E,3002")
        End If
    Else
        If Not SaveWorkbookAutomatically(ThisWorkbook, saveFailureText) Then
            If saveFailureText = vbNullString Then _
                saveFailureText = U("4FDD,5B58,5931,8D25,3002")
        End If
    End If
    Err.Clear
    On Error GoTo ErrorHandler

    messageText = U("5DF2,4FDD,5B58,5916,90E8,94FE,63A5,8BBE,7F6E,6570,FF1A") & _
                  CStr(savedCount + restoredCount)

    If missingCount > 0 Then
        messageText = messageText & vbCrLf & _
            U("66FF,6362,4F46,672A,9009,62E9,65B0,6E90,7684,884C,6570,FF1A") & CStr(missingCount)
    End If

    If Trim$(details) <> vbNullString Then
        messageText = messageText & vbCrLf & vbCrLf & details
    End If

    If saveFailureText = vbNullString Then
        messageText = messageText & vbCrLf & vbCrLf & _
            U("5916,90E8,94FE,63A5,8BBE,7F6E,5DF2,5199,5165,5E76,4FDD,5B58,5230,5F53,524D,5DE5,4F5C,7C3F,3002")
    Else
        messageText = messageText & vbCrLf & vbCrLf & _
            U("5916,90E8,94FE,63A5,8BBE,7F6E,5DF2,5199,5165,FF0C,4F46,5F53,524D,5DE5,4F5C,7C3F,4FDD,5B58,5931,8D25,FF1A") & saveFailureText
    End If

    MsgBox messageText, IIf(missingCount > 0 Or saveFailureText <> vbNullString, vbExclamation, vbInformation), _
           U("4FDD,5B58,94FE,63A5")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    If stateCaptured Then Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0

    MsgBox U("4FDD,5B58,5916,90E8,94FE,63A5,8BBE,7F6E,5931,8D25,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText, vbCritical, _
           U("4FDD,5B58,94FE,63A5")
End Sub

Public Sub MarkSelectedLinksAsKeep()

    Dim ws As Worksheet
    Dim rowsToProcess As Object
    Dim rowIndex As Variant

    If Not GetSelectedLinkRows(ws, rowsToProcess) Then Exit Sub

    For Each rowIndex In rowsToProcess.Keys
        ws.Cells(CLng(rowIndex), "E").Value = U("4FDD,7559")
        ws.Cells(CLng(rowIndex), "F").ClearContents
        ClearLinkMapHyperlinkCell ws, CLng(rowIndex)
        ws.Cells(CLng(rowIndex), "J").Value = U("4FDD,7559")
    Next rowIndex

    MsgBox U("5DF2,5C06,9009,4E2D,94FE,63A5,8BBE,7F6E,4E3A,4FDD,7559,3002"), vbInformation
End Sub

Public Sub ClearSelectedLinkSources()

    Dim ws As Worksheet
    Dim rowsToProcess As Object
    Dim rowIndex As Variant

    If Not GetSelectedLinkRows(ws, rowsToProcess) Then Exit Sub

    For Each rowIndex In rowsToProcess.Keys
        ws.Cells(CLng(rowIndex), "E").Value = U("4FDD,7559")
        ws.Cells(CLng(rowIndex), "F").ClearContents
        ClearLinkMapHyperlinkCell ws, CLng(rowIndex)
        ws.Cells(CLng(rowIndex), "J").Value = U("4FDD,7559,65E7,6E90")
    Next rowIndex

    MsgBox U("5DF2,6E05,9664,6240,9009,94FE,63A5,7684,65B0,6E90,FF0C,5E76,6539,4E3A,4FDD,7559,65E7,6E90,3002"), vbInformation
End Sub

Private Function GetSelectedLinkRows( _
    ByRef ws As Worksheet, _
    ByRef rowsToProcess As Object) As Boolean

    Dim selectedRange As Range
    Dim area As Range
    Dim rowRange As Range
    Dim rowIndex As Long

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        MsgBox U("8BF7,5148,8FD0,884C,201C,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,201D,3002"), vbExclamation
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    If Not (ActiveSheet Is ws) Then ws.Activate

    Set selectedRange = Intersect(Selection, ws.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox U("8BF7,5148,5728,94FE,63A5,5217,8868,4E2D,9009,4E2D,9700,5904,7406,7684,94FE,63A5,884C,3002"), vbInformation
        Exit Function
    End If

    Set rowsToProcess = CreateObject("Scripting.Dictionary")

    For Each area In selectedRange.Areas
        For Each rowRange In area.Rows
            rowIndex = rowRange.Row
            If rowIndex >= FirstLinkMapRow() And _
               Trim$(CStr(ws.Cells(rowIndex, "C").Value)) <> vbNullString Then
                rowsToProcess(CStr(rowIndex)) = True
            End If
        Next rowRange
    Next area

    If rowsToProcess.Count = 0 Then
        MsgBox U("8BF7,9009,4E2D,81F3,5C11,4E00,6761,94FE,63A5,6570,6240,5728,884C,3002"), vbInformation
        Exit Function
    End If

    GetSelectedLinkRows = True
End Function

Public Sub ValidateLinkSourceMappingsUI()

    Dim validationLog As String

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        RefreshAllExternalLinks
        Exit Sub
    End If

    SynchronizeCompletedLinkMappingsWithWorkbook ThisWorkbook

    If ValidateAllLinkMappings(ThisWorkbook, validationLog) Then
        MsgBox U("6240,6709,94FE,63A5,66FF,6362,8BBE,7F6E,5DF2,901A,8FC7,6821,9A8C,3002"), vbInformation, U("6821,9A8C,901A,8FC7")
    Else
        ThisWorkbook.Worksheets(LinkMapSheetName()).Activate
        MsgBox U("94FE,63A5,66FF,6362,8BBE,7F6E,5B58,5728,95EE,9898,FF1A") & vbCrLf & vbCrLf & validationLog, _
               vbExclamation, U("6821,9A8C,901A,8FC7")
    End If
End Sub

'--------------------------------------------------------------------
' locale-safe
'--------------------------------------------------------------------
Public Sub ChooseNewSourceForSelectedLinks()

    Dim ws As Worksheet
    Dim selectedRange As Range
    Dim area As Range
    Dim rowRange As Range
    Dim newSource As String
    Dim rowIndex As Long
    Dim changedRows As Object
    Dim replacementCount As Long

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        MsgBox U("8BF7,5148,8FD0,884C,201C,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,201D,3002"), vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())

    If Not (ActiveSheet Is ws) Then
        ws.Activate
        MsgBox U("8BF7,9009,4E2D,9700,8981,8BBE,7F6E,7684,65B0,6E90,94FE,63A5,6240,5728,884C,FF0C,7136,540E,518D,6B21,8FD0,884C,672C,5B8F,3002"), vbInformation
        Exit Sub
    End If

    Set selectedRange = Intersect(Selection, ws.Rows)
    If selectedRange Is Nothing Then Exit Sub

    SynchronizeSelectedCompletedLinkMappings ThisWorkbook, ws, selectedRange

    newSource = PickOneExcelFile(U("8BF7,9009,62E9,65B0,94FE,63A5,6E90,6587,4EF6,FF1B,8BE5,6587,4EF6,5C06,5199,5165,6240,9009,884C"))
    If newSource = vbNullString Then Exit Sub

    Set changedRows = CreateObject("Scripting.Dictionary")

    For Each area In selectedRange.Areas
        For Each rowRange In area.Rows
            rowIndex = rowRange.Row

            If rowIndex >= FirstLinkMapRow() And _
               Trim$(CStr(ws.Cells(rowIndex, "C").Value)) <> vbNullString Then

                If Not changedRows.Exists(CStr(rowIndex)) Then
                    changedRows(CStr(rowIndex)) = _
                        SetLinkMappingRowSource(ws, rowIndex, newSource)
                    If changedRows(CStr(rowIndex)) Then _
                        replacementCount = replacementCount + 1
                End If
            End If
        Next rowRange
    Next area

    MsgBox U("5DF2,4E3A,0020") & replacementCount & _
           U("0020,6761,94FE,63A5,8BBE,7F6E,65B0,6E90,6587,4EF6,3002"), vbInformation
End Sub

'--------------------------------------------------------------------
' locale-safe
'--------------------------------------------------------------------
Public Sub ChooseSourcesForAllReplacementRows()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim currentFile As String
    Dim newSource As String
    Dim selectedCount As Long
    Dim keptCount As Long
    Dim userChoice As VbMsgBoxResult

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        MsgBox U("8BF7,5148,8FD0,884C,201C,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,201D,3002"), vbExclamation
        Exit Sub
    End If

    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, "C").Value)) <> vbNullString Then
            SynchronizeCompletedLinkMappingRow ThisWorkbook, ws, rowIndex
            currentFile = CStr(ws.Cells(rowIndex, "D").Value)

            userChoice = MsgBox( _
                U("662F,5426,4E3A,201C") & currentFile & U("201D,9009,62E9,65B0,6E90,6587,4EF6,FF1F") & vbCrLf & vbCrLf & _
                U("662F,FF1A,9009,62E9,65B0,6E90,6587,4EF6") & vbCrLf & _
                U("5426,FF1A,4FDD,7559,65E7,6E90") & vbCrLf & _
                U("53D6,6D88,FF1A,505C,6B62,9010,6761,9009,62E9"), _
                vbYesNoCancel + vbQuestion, _
                U("9010,6761,9009,62E9"))

            If userChoice = vbCancel Then Exit For

            If userChoice = vbNo Then
                ws.Cells(rowIndex, "E").Value = U("4FDD,7559")
                ws.Cells(rowIndex, "F").ClearContents
                ClearLinkMapHyperlinkCell ws, rowIndex
                ws.Cells(rowIndex, "J").Value = U("4FDD,7559,65E7,6E90")
                keptCount = keptCount + 1
            Else
                newSource = PickOneExcelFile( _
                    U("8BF7,9009,62E9,201C") & currentFile & U("201D,5BF9,5E94,7684,65B0,6E90,6587,4EF6"))

                If newSource <> vbNullString Then
                    If SetLinkMappingRowSource(ws, rowIndex, newSource) Then
                        selectedCount = selectedCount + 1
                    Else
                        keptCount = keptCount + 1
                    End If
                Else
                    ws.Cells(rowIndex, "E").Value = U("4FDD,7559")
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                    ws.Cells(rowIndex, "J").Value = U("4FDD,7559,65E7,6E90")
                    keptCount = keptCount + 1
                End If
            End If
        End If
    Next rowIndex

    MsgBox U("9010,6761,9009,62E9,5B8C,6210,FF0C,5171,8BBE,7F6E,0020") & selectedCount & _
           U("0020,6761,66FF,6362,94FE,63A5,FF0C,4FDD,7559,0020") & keptCount & _
           U("0020,6761,94FE,63A5,3002"), vbInformation
End Sub

'--------------------------------------------------------------------
' locale-safe
'--------------------------------------------------------------------
Public Sub MatchNewSourcesByFileNameFromFolder()

    Dim ws As Worksheet
    Dim folderPath As String
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim oldFileName As String
    Dim matchedPath As String
    Dim matchedCount As Long
    Dim unmatchedCount As Long
    Dim conflictCount As Long
    Dim scanFailureCount As Long
    Dim candidateCount As Long
    Dim candidateList As String
    Dim conflictLog As String
    Dim oldStatusBar As Variant
    Dim statusBarCaptured As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureDescription As String

    If Not WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        MsgBox U("8BF7,5148,8FD0,884C,201C,626B,63CF,5168,90E8,5916,90E8,94FE,63A5,201D,3002"), vbExclamation
        Exit Sub
    End If

    folderPath = PickFolder(U("8BF7,9009,62E9,5305,542B,65B0,6E90,6587,4EF6,7684,9879,76EE,6587,4EF6,5939"))
    If folderPath = vbNullString Then Exit Sub

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    oldStatusBar = Application.StatusBar
    statusBarCaptured = True
    Application.StatusBar = U("6B63,5728,6309,6587,4EF6,540D,5339,914D,65B0,94FE,63A5,6E90,2026,2026")

    For rowIndex = FirstLinkMapRow() To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, "E").Value)) = U("66FF,6362") Then
            oldFileName = Trim$(CStr(ws.Cells(rowIndex, "D").Value))

            If oldFileName <> vbNullString Then
                candidateCount = 0
                candidateList = vbNullString
                matchedPath = FindUniqueFileInFolderAndOneLevel( _
                    folderPath, oldFileName, candidateCount, candidateList)

                If candidateCount = 1 And matchedPath <> vbNullString Then
                    ws.Cells(rowIndex, "F").Value = matchedPath
                    SetLinkMapHyperlinkCell ws, rowIndex, matchedPath
                    ws.Cells(rowIndex, "J").Value = U("6587,4EF6,5B58,5728")
                    matchedCount = matchedCount + 1
                ElseIf candidateCount > 1 Then
                    ' A non-unique current search must never retain a stale source.
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                    ws.Cells(rowIndex, "J").Value = U("540C,540D,6587,4EF6,51B2,7A81,FF0C,8BF7,624B,5DE5,9009,62E9")
                    conflictCount = conflictCount + 1
                    AppendLog conflictLog, oldFileName & U("FF1A,53D1,73B0") & _
                        CStr(candidateCount) & U("4E2A,5019,9009,6587,4EF6") & vbCrLf & candidateList
                ElseIf candidateCount = 0 Then
                    ' No unique match in this run: clear any path left by a previous run.
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                    unmatchedCount = unmatchedCount + 1
                    ws.Cells(rowIndex, "J").Value = U("672A,627E,5230,540C,540D,6587,4EF6")
                Else
                    ' Scan failure is also non-success; never fall back to a stale path.
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                    scanFailureCount = scanFailureCount + 1
                    ws.Cells(rowIndex, "J").Value = U("6587,4EF6,5939,626B,63CF,5931,8D25,FF0C,8BF7,624B,5DE5,9009,62E9")
                End If
            End If
        End If
    Next rowIndex

    If statusBarCaptured Then Application.StatusBar = oldStatusBar

    If conflictCount > 0 Or scanFailureCount > 0 Then
        MsgBox U("6309,6587,4EF6,540D,5339,914D,5B8C,6210,3002") & vbCrLf & _
               U("6210,529F,5339,914D,FF1A") & CStr(matchedCount) & vbCrLf & _
               U("672A,627E,5230,FF1A") & CStr(unmatchedCount) & vbCrLf & _
               U("540C,540D,51B2,7A81,FF1A") & CStr(conflictCount) & vbCrLf & _
               U("626B,63CF,5931,8D25,FF1A") & CStr(scanFailureCount) & vbCrLf & vbCrLf & _
               U("5B58,5728,51B2,7A81,6216,626B,63CF,5931,8D25,65F6,4E0D,4F1A,81EA,52A8,9009,62E9,6587,4EF6,FF0C,8BF7,5728,94FE,63A5,8BBE,7F6E,4E2D,624B,5DE5,786E,8BA4,FF1A") & vbCrLf & _
               BuildLogPreview(conflictLog), _
               vbExclamation, U("94FE,63A5,6E90,5339,914D,7ED3,679C")
    Else
        MsgBox U("6309,6587,4EF6,540D,5339,914D,5B8C,6210,3002") & vbCrLf & _
               U("6210,529F,5339,914D,FF1A") & CStr(matchedCount) & vbCrLf & _
               U("672A,627E,5230,FF1A") & CStr(unmatchedCount), _
               vbInformation, U("94FE,63A5,6E90,5339,914D,7ED3,679C")
    End If
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureDescription = Err.Description

    On Error Resume Next
    If statusBarCaptured Then Application.StatusBar = oldStatusBar
    On Error GoTo 0

    Err.Raise failureNumber, failureSource, failureDescription
End Sub
Private Function FindUniqueFileInFolderAndOneLevel( _
    ByVal rootFolder As String, _
    ByVal targetFileName As String, _
    ByRef matchCount As Long, _
    ByRef candidateList As String) As String

    Dim fso As Object
    Dim rootFolderObject As Object
    Dim subFolder As Object
    Dim candidatePath As String
    Dim firstMatch As String
    Dim candidateListCount As Long

    matchCount = 0
    candidateList = vbNullString
    If Trim$(rootFolder) = vbNullString Then Exit Function
    If Trim$(targetFileName) = vbNullString Then Exit Function

    On Error GoTo SearchFailed

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(rootFolder) Then Exit Function
    Set rootFolderObject = fso.GetFolder(rootFolder)

    candidatePath = CombinePath(rootFolderObject.Path, targetFileName)
    If fso.FileExists(candidatePath) Then
        matchCount = matchCount + 1
        firstMatch = candidatePath
        AddFileMatchCandidate candidateList, candidateListCount, candidatePath
    End If

    For Each subFolder In rootFolderObject.SubFolders
        candidatePath = CombinePath(CStr(subFolder.Path), targetFileName)
        If fso.FileExists(candidatePath) Then
            matchCount = matchCount + 1
            If firstMatch = vbNullString Then firstMatch = candidatePath
            AddFileMatchCandidate candidateList, candidateListCount, candidatePath
        End If
    Next subFolder

    If matchCount = 1 Then FindUniqueFileInFolderAndOneLevel = firstMatch
    Exit Function

SearchFailed:
    ' A folder access error must not result in an arbitrary file being chosen.
    matchCount = -1
    candidateList = vbNullString
    FindUniqueFileInFolderAndOneLevel = vbNullString
End Function

Private Sub AddFileMatchCandidate( _
    ByRef candidateList As String, _
    ByRef candidateListCount As Long, _
    ByVal candidatePath As String)

    If candidateListCount >= 10 Then Exit Sub
    If candidateList <> vbNullString Then candidateList = candidateList & vbCrLf
    candidateList = candidateList & candidatePath
    candidateListCount = candidateListCount + 1
End Sub

Private Function FindFileInFolderAndOneLevel( _
    ByVal rootFolder As String, _
    ByVal targetFileName As String) As String

    ' Compatibility wrapper retained for any legacy internal call. It returns
    ' a path only when exactly one candidate exists.
    Dim matchCount As Long
    Dim candidateList As String

    FindFileInFolderAndOneLevel = FindUniqueFileInFolderAndOneLevel( _
        rootFolder, targetFileName, matchCount, candidateList)
End Function

'--------------------------------------------------------------------
' locale-safe
' locale-safe
'--------------------------------------------------------------------
Public Sub ApplyCustomLinksToCurrentWorkbook()

    Dim importLog As String
    Dim issueLog As String
    Dim refreshLog As String
    Dim residualLinkLog As String
    Dim savedSuccessfully As Boolean
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureText As String
    Dim oldDisplayAlerts As Boolean
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim enableEventsSupported As Boolean
    Dim oldAskToUpdateLinks As Boolean
    Dim askToUpdateLinksSupported As Boolean
    Dim oldCalculation As XlCalculation
    Dim autoSaveFailureText As String
    Dim stageText As String

    On Error GoTo ErrorHandler

    If MsgBox( _
        U("6B64,64CD,4F5C,5C06,76F4,63A5,4FEE,6539,5F53,524D,5DE5,4F5C,7C3F,4E2D,7684,5916,90E8,94FE,63A5,3002") & vbCrLf & _
        U("7A0B,5E8F,5C06,5728,6240,6709,94FE,63A5,66FF,6362,5B8C,6210,540E,FF0C,53EA,5F39,51FA,4E00,6B21,4FDD,5B58,5BF9,8BDD,6846,3002") & vbCrLf & _
        U("662F,5426,7EE7,7EED,FF1F"), _
        vbExclamation + vbYesNo, _
        U("786E,8BA4,66FF,6362")) = vbNo Then Exit Sub

    stageText = "SynchronizeCompletedLinkMappingsWithWorkbook"
    SynchronizeCompletedLinkMappingsWithWorkbook ThisWorkbook

    stageText = "PrepareExternalLinkMappingsForAutomaticSave"
    PrepareExternalLinkMappingsForAutomaticSave ThisWorkbook

    stageText = "SaveWorkbookAutomatically(before replacement)"
    If Not SaveWorkbookAutomatically(ThisWorkbook, autoSaveFailureText) Then
        MsgBox U("81EA,52A8,4FDD,5B58,5916,90E8,94FE,63A5,5931,8D25,FF1A") & vbCrLf & _
               autoSaveFailureText, vbExclamation, U("66FF,6362,94FE,63A5")
        Exit Sub
    End If

    If Not ValidateAllLinkMappings(ThisWorkbook, issueLog) Then
        MsgBox U("94FE,63A5,8BBE,7F6E,5B58,5728,95EE,9898,FF1A") & vbCrLf & issueLog & _
               vbCrLf & vbCrLf & U("624B,52A8,9009,62E9,7684,5916,90E8,94FE,63A5,5DF2,81EA,52A8,4FDD,5B58,3002"), _
               vbCritical
        Exit Sub
    End If

    stageText = "CaptureApplicationState"
    oldDisplayAlerts = Application.DisplayAlerts
    oldScreenUpdating = Application.ScreenUpdating
    enableEventsSupported = TryGetApplicationBooleanProperty( _
        "EnableEvents", oldEnableEvents)
    askToUpdateLinksSupported = TryGetApplicationBooleanProperty( _
        "AskToUpdateLinks", oldAskToUpdateLinks)
    oldCalculation = Application.Calculation
    stateCaptured = True

    stageText = "ApplyTemporaryApplicationState"
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    If enableEventsSupported Then
        TrySetApplicationBooleanProperty "EnableEvents", False
    End If
    If askToUpdateLinksSupported Then
        TrySetApplicationBooleanProperty "AskToUpdateLinks", False
    End If
    Application.Calculation = xlCalculationManual
    Application.StatusBar = U("6B63,5728,6279,91CF,66FF,6362,6240,6709,5DF2,9009,62E9,7684,5916,90E8,94FE,63A5,2026,2026")

    stageText = "ApplyConfiguredLinkMappings"
    ApplyConfiguredLinkMappings ThisWorkbook, importLog, issueLog

    stageText = "RefreshConfiguredLinksAndRecalculate"
    Application.StatusBar = U("6B63,5728,66F4,65B0,5DF2,66FF,6362,94FE,63A5,5E76,91CD,65B0,8BA1,7B97,2026,2026")
    RefreshConfiguredLinksAndRecalculate ThisWorkbook, refreshLog
    AppendLog issueLog, refreshLog

    stageText = "ValidateNoResidualReplacedLinks"
    Application.StatusBar = U("6B63,5728,68C0,67E5,65E7,94FE,63A5,6B8B,7559,2026,2026")
    If Not ValidateNoResidualReplacedLinks(ThisWorkbook, residualLinkLog) Then
        AppendLog issueLog, residualLinkLog
        Err.Raise vbObjectError + 1720, , _
            U("66FF,6362,540E,4ECD,68C0,6D4B,5230,65E7,94FE,63A5,6B8B,7559,FF0C,5DE5,4F5C,7C3F,672A,6267,884C,66FF,6362,540E,4FDD,5B58,3002") & vbCrLf & _
            BuildLogPreview(residualLinkLog)
    End If
    AppendLog importLog, residualLinkLog

    stageText = "RebaseValidatedLinkMappings"
    RebaseValidatedLinkMappings ThisWorkbook
    AppendLog importLog, U("8FDE,7EED,66FF,6362,57FA,7EBF,5DF2,66F4,65B0,3002")

    Application.StatusBar = False
    Application.DisplayAlerts = oldDisplayAlerts
    Application.ScreenUpdating = True
    If enableEventsSupported Then
        TrySetApplicationBooleanProperty "EnableEvents", oldEnableEvents
    End If
    If askToUpdateLinksSupported Then
        TrySetApplicationBooleanProperty "AskToUpdateLinks", oldAskToUpdateLinks
    End If
    Application.Calculation = oldCalculation

    stageText = "SaveWorkbookAutomatically(after replacement)"
    savedSuccessfully = SaveWorkbookAutomatically(ThisWorkbook, autoSaveFailureText)

    Application.ScreenUpdating = oldScreenUpdating

    MsgBox U("94FE,63A5,5904,7406,5B8C,6210,3002") & vbCrLf & _
           IIf(savedSuccessfully, U("5DF2,4FDD,5B58,5F53,524D,6307,5B9A,6587,4EF6,3002"), _
               U("672A,6267,884C,4FDD,5B58,FF0C,4F46,94FE,63A5,5DF2,66FF,6362,3002")) & _
           IIf(importLog = vbNullString, vbNullString, vbCrLf & vbCrLf & importLog) & _
           IIf(issueLog = vbNullString, vbNullString, vbCrLf & vbCrLf & issueLog) & _
           IIf(savedSuccessfully Or autoSaveFailureText = vbNullString, vbNullString, _
               vbCrLf & vbCrLf & U("81EA,52A8,4FDD,5B58,5916,90E8,94FE,63A5,5931,8D25,FF1A") & autoSaveFailureText), _
           IIf(savedSuccessfully, vbInformation, vbExclamation), U("66FF,6362,94FE,63A5")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    Application.StatusBar = False
    If stateCaptured Then
        Application.DisplayAlerts = oldDisplayAlerts
        Application.ScreenUpdating = oldScreenUpdating
        If enableEventsSupported Then
            TrySetApplicationBooleanProperty "EnableEvents", oldEnableEvents
        End If
        If askToUpdateLinksSupported Then
            TrySetApplicationBooleanProperty "AskToUpdateLinks", oldAskToUpdateLinks
        End If
        Application.Calculation = oldCalculation
    End If
    On Error GoTo 0

    MsgBox U("94FE,63A5,66FF,6362,5931,8D25,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText & _
           IIf(stageText = vbNullString, vbNullString, _
               vbCrLf & U("6267,884C,9636,6BB5,FF1A") & stageText) & _
           IIf(refreshLog = vbNullString, vbNullString, _
               vbCrLf & vbCrLf & U("5237,65B0,65E5,5FD7,FF1A") & vbCrLf & _
               BuildLogPreview(refreshLog)), _
           vbCritical, U("66FF,6362,94FE,63A5")
End Sub

Private Function PromptSaveCurrentWorkbookOnce(ByVal wb As Workbook) As Boolean

    Dim selectedPath As Variant
    Dim initialPath As String
    Dim targetPath As String
    Dim previousDisplayAlerts As Boolean
    Dim displayAlertsChanged As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    On Error GoTo SaveFailed

    If wb.Path = vbNullString Then
        initialPath = wb.Name
    Else
        initialPath = wb.FullName
    End If

    selectedPath = Application.GetSaveAsFilename( _
        InitialFileName:=initialPath, _
        FileFilter:="Excel Macro-Enabled Workbook (*.xlsm), *.xlsm", _
        Title:=U("4FDD,5B58,5DF2,66FF,6362,94FE,63A5,7684,62A5,544A"))

    If VarType(selectedPath) = vbBoolean Then
        If selectedPath = False Then Exit Function
    End If

    targetPath = Trim$(CStr(selectedPath))
    If targetPath = vbNullString Then Exit Function

    If LCase$(Right$(targetPath, 5)) <> ".xlsm" Then
        targetPath = targetPath & ".xlsm"
    End If

    If wb.Path <> vbNullString And _
       StrComp(targetPath, wb.FullName, vbTextCompare) = 0 Then

        If Not ExecuteFastWorkbookSave( _
            wb, FAST_SAVE_NORMAL, vbNullString, 0, failureText) Then

            Err.Raise vbObjectError + 1740, , failureText
        End If
    Else
        If Not ExecuteFastWorkbookSave( _
            wb, FAST_SAVE_AS, targetPath, _
            xlOpenXMLWorkbookMacroEnabled, failureText) Then

            Err.Raise vbObjectError + 1741, , failureText
        End If
    End If

    PromptSaveCurrentWorkbookOnce = True
    Exit Function

SaveFailed:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    Err.Raise failureNumber, failureSource, failureText
End Function

'====================================================================
' Per-report photo selector
'====================================================================

Public Sub OpenPhotoSelector()

    EnsureChineseHelperSheetNames
    RefreshPhotoInsertionSettings
End Sub

Public Sub RefreshPhotoSettings()
    RefreshPhotoInsertionSettings
End Sub

Public Sub ImportSelectedPhotosToCurrentWorkbook()

    Dim validationLog As String
    Dim photoLog As String
    Dim photoLinkDetails As String
    Dim autoSaveFailureText As String
    Dim savedPhotoLinkCount As Long
    Dim unresolvedPhotoLinkCount As Long
    Dim linksSavedSuccessfully As Boolean
    Dim failureText As String
    Dim oldScreenUpdating As Boolean
    Dim oldCalculation As XlCalculation
    Dim stateCaptured As Boolean

    On Error GoTo ErrorHandler

    If Not WorksheetExists(ThisWorkbook, SETTINGS_SHEET) Then
        InitializeAndScanExternalLinks
        Exit Sub
    End If

    If Not WorksheetExists(ThisWorkbook, PhotoMapSheetName()) Then
        RefreshPhotoInsertionSettings
    End If

    ' Persist manually selected paths before validation. If validation later
    ' finds a missing file or invalid target area, the user's selections are
    ' still retained in the workbook for correction on the next attempt.
    If Not SaveWorkbookAutomatically(ThisWorkbook, autoSaveFailureText) Then
        MsgBox U("81EA,52A8,4FDD,5B58,7167,7247,94FE,63A5,5931,8D25,FF1A") & vbCrLf & _
               autoSaveFailureText, vbExclamation, U("56FE,7247,5BFC,5165")
        Exit Sub
    End If

    If Not ValidateAllPhotoMappings(ThisWorkbook, validationLog) Then
        MsgBox U("7167,7247,8BBE,7F6E,5B58,5728,672A,5B8C,6210,9879,76EE,FF1A") & vbCrLf & vbCrLf & _
               validationLog & vbCrLf & vbCrLf & _
               U("624B,52A8,9009,62E9,7684,7167,7247,94FE,63A5,5DF2,81EA,52A8,4FDD,5B58,3002"), _
               vbCritical, U("56FE,7247,5BFC,5165")
        Exit Sub
    End If

    oldScreenUpdating = Application.ScreenUpdating
    oldCalculation = Application.Calculation
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = U("6B63,5728,5BFC,5165,56FE,7247,2026,2026")

    InsertConfiguredVehiclePhotos ThisWorkbook, photoLog

    ' Re-read the inserted objects so embedded pictures, manually linked
    ' pictures and one-picture layouts all write their actual source paths
    ' back to the hidden mapping columns before the workbook is saved.
    CaptureInsertedPhotoLinks ThisWorkbook, photoLinkDetails, _
        savedPhotoLinkCount, unresolvedPhotoLinkCount

    If Trim$(photoLinkDetails) <> vbNullString Then
        AppendLog photoLog, photoLinkDetails
    End If

    linksSavedSuccessfully = SaveWorkbookAutomatically( _
        ThisWorkbook, autoSaveFailureText)

    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.Calculation = oldCalculation
    stateCaptured = False

    If Trim$(photoLog) = vbNullString Then
        If linksSavedSuccessfully Then
            MsgBox U("5DF2,5C06,9009,4E2D,7684,56FE,7247,5BFC,5165,5F53,524D,62A5,544A,3002,53EF,8FD4,56DE,62A5,544A,5DE5,4F5C,8868,624B,52A8,8C03,6574,56FE,7247,4F4D,7F6E,548C,5927,5C0F,3002") & _
                   vbCrLf & U("5DF2,63D2,5165,7684,7167,7247,94FE,63A5,5DF2,81EA,52A8,4FDD,5B58,3002"), _
                   vbInformation, U("56FE,7247,5BFC,5165")
        Else
            MsgBox U("5DF2,5C06,9009,4E2D,7684,56FE,7247,5BFC,5165,5F53,524D,62A5,544A,3002") & vbCrLf & _
                   U("7167,7247,94FE,63A5,81EA,52A8,4FDD,5B58,5931,8D25,FF1A") & autoSaveFailureText, _
                   vbExclamation, U("56FE,7247,5BFC,5165")
        End If
    Else
        MsgBox U("56FE,7247,5BFC,5165,5B8C,6210,FF0C,4F46,5B58,5728,4EE5,4E0B,63D0,793A,FF1A") & vbCrLf & vbCrLf & _
               photoLog & IIf(linksSavedSuccessfully, _
               vbCrLf & vbCrLf & U("5DF2,63D2,5165,7684,7167,7247,94FE,63A5,5DF2,81EA,52A8,4FDD,5B58,3002"), _
               vbCrLf & vbCrLf & U("7167,7247,94FE,63A5,81EA,52A8,4FDD,5B58,5931,8D25,FF1A") & autoSaveFailureText), _
               vbExclamation, U("56FE,7247,5BFC,5165")
    End If
    Exit Sub

ErrorHandler:
    failureText = Err.Description
    Application.StatusBar = False

    If stateCaptured Then
        On Error Resume Next
        Application.ScreenUpdating = oldScreenUpdating
        Application.Calculation = oldCalculation
        On Error GoTo 0
    End If

    MsgBox U("56FE,7247,5BFC,5165,5931,8D25,FF1A") & vbCrLf & failureText, _
           vbCritical, U("56FE,7247,5BFC,5165")
End Sub

Public Sub InsertSelectedPhotosToCurrentWorkbook()
    ImportSelectedPhotosToCurrentWorkbook
End Sub

Public Sub SaveInsertedPhotoLinks()

    Dim details As String
    Dim messageText As String
    Dim saveFailureText As String
    Dim savedCount As Long
    Dim unresolvedCount As Long
    Dim oldScreenUpdating As Boolean
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    On Error GoTo ErrorHandler

    If Not WorksheetExists(ThisWorkbook, PhotoMapSheetName()) Then
        RefreshPhotoInsertionSettings
    End If

    ' Legacy embedded pictures can only be archived beside a saved workbook.
    ' Prompt once here so automatic recovery has a stable destination folder.
    If ThisWorkbook.Path = vbNullString Then
        If Not SaveWorkbookAutomatically(ThisWorkbook, saveFailureText) Then
            MsgBox U("4FDD,5B58,002F,5F52,6863,7167,7247,94FE,63A5,5931,8D25,FF1A") & vbCrLf & _
                   saveFailureText, vbExclamation, U("4FDD,5B58,7167,7247,94FE,63A5")
            Exit Sub
        End If
        saveFailureText = vbNullString
    End If

    oldScreenUpdating = Application.ScreenUpdating
    stateCaptured = True
    Application.ScreenUpdating = False

    CaptureInsertedPhotoLinks ThisWorkbook, details, savedCount, unresolvedCount

    Application.ScreenUpdating = oldScreenUpdating
    stateCaptured = False

    If savedCount > 0 Then
        If Not SaveWorkbookAutomatically(ThisWorkbook, saveFailureText) Then
            If saveFailureText = vbNullString Then _
                saveFailureText = U("4FDD,5B58,5931,8D25,3002")
        End If
    End If

    If savedCount = 0 And unresolvedCount = 0 Then
        MsgBox U("672A,627E,5230,53EF,4FDD,5B58,6216,5F52,6863,7684,7167,7247,3002") & vbCrLf & _
               U("5982,679C,5DE5,4F5C,8868,53D7,4FDD,62A4,3001,56FE,7247,5BF9,8C61,5F02,5E38,6216,5DE5,4F5C,7C3F,672A,4FDD,5B58,FF0C,8BF7,5904,7406,540E,91CD,8BD5,FF1B,4E5F,53EF,4EE5,91CD,65B0,9009,62E9,7167,7247,3002"), _
               vbInformation, U("4FDD,5B58,7167,7247,94FE,63A5")
        Exit Sub
    End If

    messageText = U("5DF2,4FDD,5B58,7167,7247,5916,90E8,94FE,63A5,6570,FF1A") & CStr(savedCount)

    If unresolvedCount > 0 Then
        messageText = messageText & vbCrLf & _
            U("65E0,6CD5,8BFB,53D6,5916,90E8,94FE,63A5,7684,5D4C,5165,7167,7247,6570,FF1A") & CStr(unresolvedCount)
    End If

    If Trim$(details) <> vbNullString Then
        messageText = messageText & vbCrLf & vbCrLf & details
    End If

    If saveFailureText <> vbNullString Then
        messageText = messageText & vbCrLf & vbCrLf & _
            U("94FE,63A5,5DF2,5199,5165,7167,7247,8BBE,7F6E,8868,FF0C,4F46,5F53,524D,6A21,677F,4FDD,5B58,5931,8D25,FF1A") & saveFailureText
    ElseIf savedCount > 0 Then
        messageText = messageText & vbCrLf & vbCrLf & _
            U("94FE,63A5,5DF2,5199,5165,7167,7247,8BBE,7F6E,8868,5E76,4FDD,5B58,5F53,524D,5DE5,4F5C,7C3F,3002")
    End If

    MsgBox messageText, IIf(unresolvedCount > 0 Or saveFailureText <> vbNullString, vbExclamation, vbInformation), _
           U("4FDD,5B58,7167,7247,94FE,63A5")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    If stateCaptured Then
        On Error Resume Next
        Application.ScreenUpdating = oldScreenUpdating
        On Error GoTo 0
    End If

    MsgBox U("4FDD,5B58,7167,7247,94FE,63A5,5931,8D25,FF1A") & vbCrLf & failureText, _
           vbCritical, U("4FDD,5B58,7167,7247,94FE,63A5")
End Sub

Public Sub SelectPhotosForReportRow()

    Dim ws As Worksheet
    Dim callerName As String
    Dim rowIndex As Long
    Dim selectedFiles As Collection

    If Not WorksheetExists(ThisWorkbook, PhotoMapSheetName()) Then
        RefreshPhotoInsertionSettings
    End If

    Set ws = ThisWorkbook.Worksheets(PhotoMapSheetName())
    callerName = CStr(Application.Caller)

    If Left$(callerName, Len(PHOTO_ROW_SELECT_PREFIX)) <> PHOTO_ROW_SELECT_PREFIX Then Exit Sub

    rowIndex = CLng(Mid$(callerName, Len(PHOTO_ROW_SELECT_PREFIX) + 1))
    Set selectedFiles = PickMultipleImageFiles(U("8BF7,9009,62E9,8BE5,62A5,544A,7684,8F66,8F86,7167,7247,FF0C,53EF,4E00,6B21,9009,62E9,0031,5F20,6216,0032,5F20") )

    If selectedFiles Is Nothing Then Exit Sub
    If selectedFiles.Count = 0 Then Exit Sub

    If selectedFiles.Count > 2 Then
        MsgBox U("5F53,524D,6A21,677F,6BCF,4E2A,62A5,544A,8BBE,7F6E,4E86,4E24,4E2A,7167,7247,4F4D,7F6E,FF0C,8BF7,6700,591A,9009,62E9,4E24,5F20,7167,7247,3002"), vbExclamation
        Exit Sub
    End If

    ws.Cells(rowIndex, "K").Value = CStr(selectedFiles(1))
    SetPhotoLinkCell ws, rowIndex, "F", CStr(selectedFiles(1))

    ws.Cells(rowIndex, "L").ClearContents
    ClearPhotoLinkCell ws, rowIndex, "G"

    If selectedFiles.Count >= 2 Then
        ws.Cells(rowIndex, "L").Value = CStr(selectedFiles(2))
        SetPhotoLinkCell ws, rowIndex, "G", CStr(selectedFiles(2))
    End If

    UpdatePhotoRowStatus ws, rowIndex
End Sub

Public Sub ClearPhotosForReportRow()

    Dim ws As Worksheet
    Dim callerName As String
    Dim rowIndex As Long

    If Not WorksheetExists(ThisWorkbook, PhotoMapSheetName()) Then Exit Sub

    Set ws = ThisWorkbook.Worksheets(PhotoMapSheetName())
    callerName = CStr(Application.Caller)

    If Left$(callerName, Len(PHOTO_ROW_CLEAR_PREFIX)) <> PHOTO_ROW_CLEAR_PREFIX Then Exit Sub

    rowIndex = CLng(Mid$(callerName, Len(PHOTO_ROW_CLEAR_PREFIX) + 1))
    ClearPhotoLinkCell ws, rowIndex, "F"
    ClearPhotoLinkCell ws, rowIndex, "G"
    ws.Range("K" & rowIndex & ":L" & rowIndex).ClearContents
    UpdatePhotoRowStatus ws, rowIndex
End Sub

Public Sub SelectAllReportPhotos()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim selectedFiles As Collection
    Dim reportName As String

    If Not WorksheetExists(ThisWorkbook, PhotoMapSheetName()) Then
        RefreshPhotoInsertionSettings
    End If

    Set ws = ThisWorkbook.Worksheets(PhotoMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    For rowIndex = FirstPhotoMapRow() To lastRow
        reportName = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
        If reportName <> vbNullString Then
            Set selectedFiles = PickMultipleImageFiles( _
                U("8BF7,9009,62E9,201C") & reportName & U("201D,62A5,544A,7167,7247,FF0C,53EF,9009,62E9,0031,5F20,6216,0032,5F20,FF1B,53D6,6D88,5219,8DF3,8FC7") )

            If Not selectedFiles Is Nothing Then
                If selectedFiles.Count > 0 And selectedFiles.Count <= 2 Then
                    ws.Cells(rowIndex, "K").Value = CStr(selectedFiles(1))
                    SetPhotoLinkCell ws, rowIndex, "F", CStr(selectedFiles(1))
                    ws.Cells(rowIndex, "L").ClearContents
                    ClearPhotoLinkCell ws, rowIndex, "G"

                    If selectedFiles.Count = 2 Then
                        ws.Cells(rowIndex, "L").Value = CStr(selectedFiles(2))
                        SetPhotoLinkCell ws, rowIndex, "G", CStr(selectedFiles(2))
                    End If

                    UpdatePhotoRowStatus ws, rowIndex
                ElseIf selectedFiles.Count > 2 Then
                    MsgBox U("6700,591A,9009,62E9,4E24,5F20,7167,7247,FF0C,672C,884C,672A,4FDD,5B58,3002"), vbExclamation
                End If
            End If
        End If
    Next rowIndex
End Sub

Public Sub ValidatePhotoSettings()

    Dim details As String

    If ValidateAllPhotoMappings(ThisWorkbook, details) Then
        MsgBox U("5DF2,9009,62E9,7684,7167,7247,8BBE,7F6E,5747,6709,6548,3002,672A,9009,62E9,7167,7247,7684,62A5,544A,5C06,8DF3,8FC7,63D2,56FE,3002"), vbInformation
    Else
        MsgBox U("7167,7247,8BBE,7F6E,5B58,5728,95EE,9898,FF1A" ) & vbCrLf & vbCrLf & details, vbExclamation
    End If
End Sub

Public Sub GoToLinkSourceSelector()
    OpenLinkSourceSelector
End Sub

Private Function PhotoMapSheetName() As String
    PhotoMapSheetName = PHOTO_MAP_SHEET
End Function

Private Function FirstPhotoMapRow() As Long
    FirstPhotoMapRow = 5
End Function

Private Sub RefreshPhotoInsertionSettings()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim settingsWs As Worksheet
    Dim savedMappings As Object
    Dim lastSettingsRow As Long
    Dim settingsRow As Long
    Dim outputRow As Long
    Dim reportName As String
    Dim targetReportName As String
    Dim headerCell As String
    Dim effectiveLeftArea As String
    Dim effectiveRightArea As String
    Dim savedItem As Variant
    Dim oldScreenUpdating As Boolean
    Dim oldCalculation As XlCalculation
    Dim stateChanged As Boolean
    Dim failureNumber As Long
    Dim failureSource As String
    Dim failureText As String

    Set wb = ThisWorkbook

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then
        MsgBox U("8BF7,5148,8FD0,884C,0020,0049,006E,0069,0074,0069,0061,006C,0069,007A,0065,0041,0075,0074,006F,006D,0061,0074,0069,006F,006E,0053,0065,0074,0074,0069,006E,0067,0073,0020,521B,5EFA,81EA,52A8,5316,8BBE,7F6E,3002"), vbExclamation
        Exit Sub
    End If

    Set savedMappings = CreateObject("Scripting.Dictionary")

    ' PERF: this rebuild used to run with screen updating and calculation
    ' fully live. Both are restored before the panel is activated below, so
    ' the final selection, zoom and freeze pane behaviour is unchanged.
    On Error GoTo RestoreState
    oldScreenUpdating = Application.ScreenUpdating
    oldCalculation = Application.Calculation
    stateChanged = True
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    If WorksheetExists(wb, PhotoMapSheetName()) Then
        Set ws = wb.Worksheets(PhotoMapSheetName())
        SaveExistingPhotoMappings ws, savedMappings
        DeletePhotoSelectorButtons ws
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = PhotoMapSheetName()
    End If

    Set settingsWs = wb.Worksheets(SETTINGS_SHEET)

    With ws
        .Range("A1:L1").Merge
        .Range("A1").Value = U("5404,62A5,544A,8F66,8F86,7167,7247,9009,62E9,4E0E,63D2,5165,8BBE,7F6E")
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 16
        .Range("A1").HorizontalAlignment = xlCenter

        .Range("A2:L2").Merge
        .Range("A2").Value = U("7167,7247,4E3A,53EF,9009,9879,3002,53EA,9700,4E3A,9700,8981,63D2,5165,7167,7247,7684,62A5,544A,9009,62E9,0031,5F20,6216,0032,5F20,FF1B,672A,9009,62E9,7167,7247,7684,62A5,544A,5C06,8DF3,8FC7,63D2,56FE,FF0C,4E0D,5F71,54CD,62A5,544A,751F,6210,3002") & _
            U("56FE,7247,4F4D,7F6E,5C06,6839,636E,201C,9644,5F55,0032,FF1A,68C0,6D4B,7167,7247,201D,7B49,68C0,9898,4F4D,7F6E,81EA,52A8,786E,5B9A,FF1B,627E,4E0D,5230,6709,6548,6807,9898,65F6,4E0D,63D2,5165,5E76,7ED9,51FA,8B66,544A,3002") & _
            U("4FDD,5B58,7167,7247,94FE,63A5,65F6,FF0C,65E7,7248,5D4C,5165,7167,7247,4F1A,81EA,52A8,5BFC,51FA,5230,5DE5,4F5C,7C3F,65C1,7684,201C,7167,7247,94FE,63A5,5F52,6863,201D,6587,4EF6,5939,FF0C,5E76,4FDD,5B58,65B0,7684,5916,90E8,8DEF,5F84,3002")
        .Range("A2").WrapText = False

        .Range("A4:L4").Value = Array( _
            U("5E8F,53F7"), U("62A5,544A,5DE5,4F5C,8868"), U("63D2,5165,6A21,5F0F"), U("5DE6,56FE,533A,57DF"), _
            U("53F3,56FE,533A,57DF"), U("5DE6,56FE,6587,4EF6"), U("53F3,56FE,6587,4EF6"), U("72B6,6001"), _
            U("9009,62E9,7167,7247"), U("6E05,9664"), U("5DE6,56FE,5B8C,6574,8DEF,5F84"), U("53F3,56FE,5B8C,6574,8DEF,5F84"))
    End With

    outputRow = FirstPhotoMapRow()
    lastSettingsRow = settingsWs.Cells(settingsWs.Rows.Count, "A").End(xlUp).Row

    For settingsRow = FIRST_CONFIG_ROW To lastSettingsRow
        reportName = Trim$(CStr(settingsWs.Cells(settingsRow, "A").Value))

        If reportName <> vbNullString And _
           (Trim$(CStr(settingsWs.Cells(settingsRow, "F").Value)) <> vbNullString Or _
            Trim$(CStr(settingsWs.Cells(settingsRow, "G").Value)) <> vbNullString) Then

            ws.Cells(outputRow, "A").Value = outputRow - FirstPhotoMapRow() + 1
            ws.Cells(outputRow, "B").Value = reportName
            ws.Cells(outputRow, "C").Value = settingsWs.Cells(settingsRow, "C").Value

            If ResolvePhotoTargetConfiguration( _
                wb, reportName, CStr(settingsWs.Cells(settingsRow, "F").Value), _
                CStr(settingsWs.Cells(settingsRow, "G").Value), targetReportName, _
                headerCell, effectiveLeftArea, effectiveRightArea) Then

                ws.Cells(outputRow, "D").Value = effectiveLeftArea
                ws.Cells(outputRow, "E").Value = effectiveRightArea
            Else
                ws.Cells(outputRow, "D").Value = settingsWs.Cells(settingsRow, "F").Value
                ws.Cells(outputRow, "E").Value = settingsWs.Cells(settingsRow, "G").Value
            End If

            If savedMappings.Exists(LCase$(reportName)) Then
                savedItem = savedMappings(LCase$(reportName))
                ws.Cells(outputRow, "K").Value = CStr(savedItem(0))
                ws.Cells(outputRow, "L").Value = CStr(savedItem(1))
                If CStr(savedItem(0)) <> vbNullString Then SetPhotoLinkCell ws, outputRow, "F", CStr(savedItem(0))
                If CStr(savedItem(1)) <> vbNullString Then SetPhotoLinkCell ws, outputRow, "G", CStr(savedItem(1))
            End If

            UpdatePhotoRowStatus ws, outputRow
            outputRow = outputRow + 1
        End If
    Next settingsRow

    With ws.Range("A4:L4")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(217, 225, 242)
        .Borders.LineStyle = xlContinuous
    End With

    If outputRow > FirstPhotoMapRow() Then
        With ws.Range("A" & FirstPhotoMapRow() & ":J" & outputRow - 1)
            .Borders.LineStyle = xlContinuous
            .VerticalAlignment = xlCenter
            .WrapText = False
            .RowHeight = 24
        End With
    End If

    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 17
    ws.Columns("C").ColumnWidth = 11
    ws.Columns("D:E").ColumnWidth = 15
    ws.Columns("F:G").ColumnWidth = 28
    ws.Columns("H").ColumnWidth = 14
    ws.Columns("I:J").ColumnWidth = 11
    ws.Columns("K:L").Hidden = True
    ws.Rows("1:2").RowHeight = 24
    ws.Rows("3:3").RowHeight = 28
    ws.Rows("4:4").RowHeight = 25

    CreatePhotoPanelActionButtons ws

    CreatePhotoRowButtons ws, outputRow - 1

    ' Restore the original application state before touching the window, so
    ' activation, zoom and freeze panes behave exactly as they did before.
    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    stateChanged = False

    ws.Activate
    ActiveWindow.Zoom = 90
    ActiveWindow.FreezePanes = False
    ws.Range("A5").Select
    ActiveWindow.FreezePanes = True
    Exit Sub

RestoreState:
    ' Never leave the application muted. The original error is captured first
    ' because On Error resets Err, then re raised so the caller sees exactly
    ' the same failure as before this optimisation.
    failureNumber = Err.Number
    failureSource = Err.Source
    failureText = Err.Description

    If stateChanged Then
        On Error Resume Next
        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        On Error GoTo 0
    End If

    If failureNumber <> 0 Then Err.Raise failureNumber, failureSource, failureText
End Sub

Private Sub SaveExistingPhotoMappings(ByVal ws As Worksheet, ByVal savedMappings As Object)

    Dim lastRow As Long
    Dim rowIndex As Long
    Dim reportName As String

    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    For rowIndex = FirstPhotoMapRow() To lastRow
        reportName = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
        If reportName <> vbNullString Then
            savedMappings(LCase$(reportName)) = Array( _
                Trim$(CStr(ws.Cells(rowIndex, "K").Value)), _
                Trim$(CStr(ws.Cells(rowIndex, "L").Value)))
        End If
    Next rowIndex
End Sub

Private Sub CreatePhotoRowButtons(ByVal ws As Worksheet, ByVal lastRow As Long)

    Dim rowIndex As Long
    Dim targetRange As Range
    Dim buttonObject As Object

    DeletePhotoRowButtons ws

    For rowIndex = FirstPhotoMapRow() To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, "B").Value)) <> vbNullString Then
            Set targetRange = ws.Cells(rowIndex, "I")
            Set buttonObject = ws.Buttons.Add(targetRange.Left + 2, targetRange.Top + 1, targetRange.Width - 4, targetRange.Height - 2)
            With buttonObject
                .Name = PHOTO_ROW_SELECT_PREFIX & CStr(rowIndex)
                .Caption = U("9009,62E9,7167,7247")
                .OnAction = WorkbookMacroName("SelectPhotosForReportRow")
                .Placement = xlMoveAndSize
                .Font.Size = 9
            End With

            Set targetRange = ws.Cells(rowIndex, "J")
            Set buttonObject = ws.Buttons.Add(targetRange.Left + 2, targetRange.Top + 1, targetRange.Width - 4, targetRange.Height - 2)
            With buttonObject
                .Name = PHOTO_ROW_CLEAR_PREFIX & CStr(rowIndex)
                .Caption = U("6E05,9664")
                .OnAction = WorkbookMacroName("ClearPhotosForReportRow")
                .Placement = xlMoveAndSize
                .Font.Size = 9
            End With
        End If
    Next rowIndex
End Sub

Private Sub DeletePhotoRowButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim objectName As String
    Dim allButtons As Object
    Dim oneButton As Object

    ' PERF: ws.Buttons rebuilds a collection on every reference, so it is
    ' resolved once and each item is fetched once. Same items, same order.
    On Error Resume Next
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        Set oneButton = allButtons(i)
        objectName = oneButton.Name
        If Left$(objectName, Len(PHOTO_ROW_SELECT_PREFIX)) = PHOTO_ROW_SELECT_PREFIX Or _
           Left$(objectName, Len(PHOTO_ROW_CLEAR_PREFIX)) = PHOTO_ROW_CLEAR_PREFIX Then
            oneButton.Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub DeletePhotoSelectorButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim objectName As String
    Dim allButtons As Object
    Dim oneButton As Object

    ' PERF: ws.Buttons rebuilds a collection on every reference, so it is
    ' resolved once and each item is fetched once. Same items, same order.
    On Error Resume Next
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        Set oneButton = allButtons(i)
        objectName = oneButton.Name
        If Left$(objectName, Len(PHOTO_ROW_SELECT_PREFIX)) = PHOTO_ROW_SELECT_PREFIX Or _
           Left$(objectName, Len(PHOTO_ROW_CLEAR_PREFIX)) = PHOTO_ROW_CLEAR_PREFIX Or _
           Left$(objectName, Len(PHOTO_PANEL_BUTTON_PREFIX)) = PHOTO_PANEL_BUTTON_PREFIX Then
            oneButton.Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub CreatePhotoPanelActionButtons(ByVal ws As Worksheet)

    ' V89: each workflow sheet exposes only actions for its own stage.
    ' Rebuild just the photo toolbar so existing mappings are preserved.
    DeletePhotoPanelActionButtons ws

    AddPhotoPanelButton ws, "A3:C3", PHOTO_PANEL_BUTTON_PREFIX & "REFRESH", _
        U("5237,65B0,7167,7247,5217,8868"), "RefreshPhotoSettings"
    AddPhotoPanelButton ws, "D3:E3", PHOTO_PANEL_BUTTON_PREFIX & "VALIDATE", _
        U("6821,9A8C,5DF2,9009,7167,7247"), "ValidatePhotoSettings"
    AddPhotoPanelButton ws, "F3:H3", PHOTO_PANEL_BUTTON_PREFIX & "IMPORT", _
        U("63D2,5165,56FE,7247"), "InsertSelectedPhotosToCurrentWorkbook"
    AddPhotoPanelButton ws, "I3:J3", PHOTO_PANEL_BUTTON_PREFIX & "SAVE_LINKS", _
        U("4FDD,5B58,002F,5F52,6863,94FE,63A5"), "SaveInsertedPhotoLinks"
End Sub

Private Sub DeletePhotoPanelActionButtons(ByVal ws As Worksheet)

    Dim i As Long
    Dim objectName As String
    Dim allButtons As Object
    Dim oneButton As Object

    On Error Resume Next
    Set allButtons = ws.Buttons
    For i = allButtons.Count To 1 Step -1
        Set oneButton = allButtons(i)
        objectName = oneButton.Name
        If Left$(objectName, Len(PHOTO_PANEL_BUTTON_PREFIX)) = PHOTO_PANEL_BUTTON_PREFIX Then
            oneButton.Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub AddPhotoPanelButton( _
    ByVal ws As Worksheet, _
    ByVal targetAddress As String, _
    ByVal buttonName As String, _
    ByVal buttonCaption As String, _
    ByVal macroName As String)

    Dim targetRange As Range
    Dim buttonObject As Object

    Set targetRange = ws.Range(targetAddress)
    Set buttonObject = ws.Buttons.Add( _
        targetRange.Left + 2, targetRange.Top + 2, _
        targetRange.Width - 4, targetRange.Height - 4)

    With buttonObject
        .Name = buttonName
        .Caption = buttonCaption
        .OnAction = WorkbookMacroName(macroName)
        .Placement = xlMoveAndSize
        .Font.Size = 9
    End With
End Sub

Private Function PickMultipleImageFiles(ByVal dialogTitle As String) As Collection

    Dim fd As Object
    Dim selectedFiles As New Collection
    Dim item As Variant

    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = dialogTitle
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add U("56FE,7247,6587,4EF6"), "*.jpg;*.jpeg;*.png;*.bmp"

        If .Show <> -1 Then
            Set PickMultipleImageFiles = Nothing
            Exit Function
        End If

        For Each item In .SelectedItems
            selectedFiles.Add CStr(item)
        Next item
    End With

    Set PickMultipleImageFiles = selectedFiles
End Function

Private Sub UpdatePhotoRowStatus(ByVal ws As Worksheet, ByVal rowIndex As Long)

    Dim leftPath As String
    Dim rightPath As String
    Dim statusText As String

    leftPath = Trim$(CStr(ws.Cells(rowIndex, "K").Value))
    rightPath = Trim$(CStr(ws.Cells(rowIndex, "L").Value))

    If leftPath = vbNullString And rightPath = vbNullString Then
        statusText = U("672A,9009,62E9,FF08,53EF,9009,FF09")
    ElseIf leftPath <> vbNullString And Dir(leftPath) = vbNullString Then
        statusText = U("5DE6,56FE,4E0D,5B58,5728")
    ElseIf rightPath <> vbNullString And Dir(rightPath) = vbNullString Then
        statusText = U("53F3,56FE,4E0D,5B58,5728")
    ElseIf rightPath = vbNullString Then
        statusText = U("5DF2,9009,62E9,0031,5F20")
    Else
        statusText = U("5DF2,9009,62E9,0032,5F20")
    End If

    ws.Cells(rowIndex, "H").Value = statusText
End Sub

Private Sub CaptureInsertedPhotoLinks( _
    ByVal wb As Workbook, _
    ByRef details As String, _
    ByRef savedCount As Long, _
    ByRef unresolvedCount As Long)

    Dim mapWs As Worksheet
    Dim reportWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim detailLengthBefore As Long
    Dim reportName As String
    Dim targetReportName As String
    Dim headerCell As String
    Dim leftArea As String
    Dim rightArea As String
    Dim effectiveLeftArea As String
    Dim effectiveRightArea As String
    Dim existingLeft As String
    Dim existingRight As String
    Dim onePath As String
    Dim leftPath As String
    Dim rightPath As String
    Dim leftShapeName As String
    Dim rightShapeName As String
    Dim hasUnresolvedPicture As Boolean
    Dim targetResolved As Boolean

    details = vbNullString
    savedCount = 0
    unresolvedCount = 0

    If Not WorksheetExists(wb, PhotoMapSheetName()) Then Exit Sub

    Set mapWs = wb.Worksheets(PhotoMapSheetName())
    lastRow = mapWs.Cells(mapWs.Rows.Count, "B").End(xlUp).Row

    For rowIndex = FirstPhotoMapRow() To lastRow
        detailLengthBefore = Len(details)
        reportName = Trim$(CStr(mapWs.Cells(rowIndex, "B").Value))
        leftArea = Trim$(CStr(mapWs.Cells(rowIndex, "D").Value))
        rightArea = Trim$(CStr(mapWs.Cells(rowIndex, "E").Value))
        existingLeft = Trim$(CStr(mapWs.Cells(rowIndex, "K").Value))
        existingRight = Trim$(CStr(mapWs.Cells(rowIndex, "L").Value))

        If reportName = vbNullString Then GoTo NextPhotoLinkRow

        targetResolved = ResolvePhotoTargetConfiguration( _
            wb, reportName, leftArea, rightArea, targetReportName, _
            headerCell, effectiveLeftArea, effectiveRightArea)

        If Not targetResolved Then
            ' Optional rows without a selected photo are not an error. This is
            ' common in compact workbooks where unused report sheets are deleted.
            If existingLeft <> vbNullString Or existingRight <> vbNullString Then
                AppendLog details, _
                    BuildPhotoTargetWarning(wb, reportName, targetReportName)
            End If
            GoTo NextPhotoLinkRow
        End If

        ' A logical WLTC/NEDC row that reuses the exhaust sheet should not
        ' capture the exhaust row's picture unless this logical row has its own
        ' selected source. This prevents duplicated saved links and warnings.
        If StrComp(targetReportName, reportName, vbTextCompare) <> 0 And _
           existingLeft = vbNullString And existingRight = vbNullString Then
            GoTo NextPhotoLinkRow
        End If

        Set reportWs = wb.Worksheets(targetReportName)
        onePath = FindPhotoSourceByName(reportWs, PHOTO_PREFIX & "ONE", existingLeft)
        leftPath = FindPhotoSourceByName(reportWs, PHOTO_PREFIX & "LEFT", existingLeft)
        rightPath = FindPhotoSourceByName(reportWs, PHOTO_PREFIX & "RIGHT", existingRight)

        If leftPath = vbNullString Then
            leftPath = FindPhotoSourceInArea(reportWs, effectiveLeftArea, leftShapeName)
        End If

        If rightPath = vbNullString Then
            rightPath = FindPhotoSourceInArea(reportWs, effectiveRightArea, rightShapeName)
        End If

        ' Old embedded pictures do not expose their original file path. If the
        ' same picture spans both configured areas, archive it only once.
        If onePath = vbNullString Then
            If leftShapeName <> vbNullString And _
               rightShapeName <> vbNullString And _
               StrComp(leftShapeName, rightShapeName, vbTextCompare) = 0 Then

                If leftPath <> vbNullString Then
                    onePath = leftPath
                ElseIf rightPath <> vbNullString Then
                    onePath = rightPath
                Else
                    onePath = ArchivePhotoShapeByName( _
                        wb, reportWs, leftShapeName, reportName, "ONE", details)
                End If

                leftPath = vbNullString
                rightPath = vbNullString
            Else
                If leftPath = vbNullString And leftShapeName <> vbNullString Then
                    leftPath = ArchivePhotoShapeByName( _
                        wb, reportWs, leftShapeName, reportName, "LEFT", details)
                End If

                If rightPath = vbNullString And rightShapeName <> vbNullString Then
                    rightPath = ArchivePhotoShapeByName( _
                        wb, reportWs, rightShapeName, reportName, "RIGHT", details)
                End If
            End If
        End If

        ' A manually linked single picture can span both configured areas.
        ' If both searches return the same source, store it as one picture.
        If onePath = vbNullString And leftPath <> vbNullString And rightPath <> vbNullString Then
            If StrComp(leftPath, rightPath, vbTextCompare) = 0 Then
                onePath = leftPath
                leftPath = vbNullString
                rightPath = vbNullString
            End If
        End If

        If onePath <> vbNullString Then
            WritePhotoLinkToMapRow mapWs, rowIndex, "K", "F", onePath
            mapWs.Cells(rowIndex, "L").ClearContents
            ClearPhotoLinkCell mapWs, rowIndex, "G"
            savedCount = savedCount + 1
        Else
            If leftPath <> vbNullString Then
                WritePhotoLinkToMapRow mapWs, rowIndex, "K", "F", leftPath
                savedCount = savedCount + 1
            End If

            If rightPath <> vbNullString Then
                WritePhotoLinkToMapRow mapWs, rowIndex, "L", "G", rightPath
                savedCount = savedCount + 1
            End If
        End If

        hasUnresolvedPicture = False

        If onePath = vbNullString And leftPath = vbNullString And rightPath = vbNullString Then
            hasUnresolvedPicture = _
                HasPictureInArea(reportWs, effectiveLeftArea) Or _
                HasPictureInArea(reportWs, effectiveRightArea)
        End If

        If hasUnresolvedPicture Then
            unresolvedCount = unresolvedCount + 1

            ' ArchivePhotoShapeByName records the concrete export failure. Only
            ' add the generic hint when no more specific message was produced.
            If Len(details) = detailLengthBefore Then
                AppendLog details, reportName & _
                    U("FF1A,5DF2,627E,5230,5D4C,5165,7167,7247,FF0C,4F46,81EA,52A8,5BFC,51FA,5F52,6863,5931,8D25,3002") & _
                    U("8BF7,786E,8BA4,5DE5,4F5C,7C3F,5DF2,4FDD,5B58,3001,76EE,6807,5DE5,4F5C,8868,672A,4FDD,62A4,FF0C,5E76,91CD,8BD5,201C,4FDD,5B58,002F,5F52,6863,94FE,63A5,201D,3002")
            End If
        End If

        UpdatePhotoRowStatus mapWs, rowIndex

NextPhotoLinkRow:
        Set reportWs = Nothing
        onePath = vbNullString
        leftPath = vbNullString
        rightPath = vbNullString
        leftShapeName = vbNullString
        rightShapeName = vbNullString
        targetReportName = vbNullString
        effectiveLeftArea = vbNullString
        effectiveRightArea = vbNullString
    Next rowIndex
End Sub

Private Sub WritePhotoLinkToMapRow( _
    ByVal mapWs As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal pathColumn As String, _
    ByVal nameColumn As String, _
    ByVal sourcePath As String)

    sourcePath = Trim$(sourcePath)
    If sourcePath = vbNullString Then Exit Sub

    mapWs.Cells(rowIndex, pathColumn).Value = sourcePath
    SetPhotoLinkCell mapWs, rowIndex, nameColumn, sourcePath
End Sub

Private Sub SetPhotoLinkCell( _
    ByVal mapWs As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal nameColumn As String, _
    ByVal sourcePath As String)

    Dim targetCell As Range
    Dim displayPath As String
    Dim displayName As String

    Set targetCell = mapWs.Cells(rowIndex, nameColumn)
    sourcePath = Trim$(sourcePath)

    On Error Resume Next
    targetCell.Hyperlinks.Delete
    On Error GoTo 0

    If sourcePath = vbNullString Then
        targetCell.ClearContents
        Exit Sub
    End If

    displayPath = Replace(sourcePath, "/", "\")
    displayName = GetFileName(displayPath)
    If displayName = vbNullString Then displayName = sourcePath

    mapWs.Hyperlinks.Add _
        Anchor:=targetCell, _
        Address:=sourcePath, _
        TextToDisplay:=displayName
End Sub

Private Sub ClearPhotoLinkCell( _
    ByVal mapWs As Worksheet, _
    ByVal rowIndex As Long, _
    ByVal nameColumn As String)

    Dim targetCell As Range

    Set targetCell = mapWs.Cells(rowIndex, nameColumn)

    On Error Resume Next
    targetCell.Hyperlinks.Delete
    On Error GoTo 0
    targetCell.ClearContents
End Sub

Private Function FindPhotoSourceByName( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal fallbackPath As String) As String

    Dim oneShape As Object
    Dim sourcePath As String

    On Error Resume Next
    Set oneShape = ws.Shapes(shapeName)
    On Error GoTo 0

    If oneShape Is Nothing Then Exit Function

    sourcePath = GetPhotoSourceFromShape(oneShape)

    ' Upgrade pictures inserted by an earlier version. If the mapping sheet
    ' still contains a valid path, stamp it into the embedded picture.
    If Not PhotoSourcePathIsUsable(sourcePath) Then
        sourcePath = Trim$(fallbackPath)
    End If

    If PhotoSourcePathIsUsable(sourcePath) Then
        StampPhotoSourceMetadata oneShape, sourcePath
        FindPhotoSourceByName = sourcePath
    End If
End Function

Private Function FindPhotoSourceInArea( _
    ByVal ws As Worksheet, _
    ByVal targetAddress As String, _
    ByRef foundShapeName As String) As String

    Dim targetRange As Range
    Dim oneShape As Object
    Dim sourcePath As String
    Dim bestSourcePath As String
    Dim overlapArea As Double
    Dim bestOverlapArea As Double

    foundShapeName = vbNullString
    If Trim$(targetAddress) = vbNullString Then Exit Function

    On Error Resume Next
    Set targetRange = ws.Range(targetAddress)
    On Error GoTo 0
    If targetRange Is Nothing Then Exit Function

    For Each oneShape In ws.Shapes
        If IsPhotoPictureShape(oneShape) Then
            overlapArea = ShapeOverlapArea(oneShape, targetRange)

            If overlapArea > bestOverlapArea Then
                bestOverlapArea = overlapArea
                foundShapeName = CStr(oneShape.Name)
                sourcePath = GetPhotoSourceFromShape(oneShape)

                If PhotoSourcePathIsUsable(sourcePath) Then
                    bestSourcePath = sourcePath
                    StampPhotoSourceMetadata oneShape, sourcePath
                Else
                    bestSourcePath = vbNullString
                End If
            End If
        End If
    Next oneShape

    FindPhotoSourceInArea = bestSourcePath
End Function

Private Function ArchivePhotoShapeByName( _
    ByVal wb As Workbook, _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal reportName As String, _
    ByVal slotName As String, _
    ByRef details As String) As String

    Dim oneShape As Object
    Dim sourcePath As String
    Dim archiveFolder As String
    Dim archivePath As String
    Dim failureText As String

    On Error Resume Next
    Set oneShape = ws.Shapes(shapeName)
    On Error GoTo 0

    If oneShape Is Nothing Then Exit Function
    If Not IsPhotoPictureShape(oneShape) Then Exit Function

    ' Reuse a still-valid source if one becomes available between scans.
    sourcePath = GetPhotoSourceFromShape(oneShape)
    If PhotoSourcePathIsUsable(sourcePath) Then
        StampPhotoSourceMetadata oneShape, sourcePath
        ArchivePhotoShapeByName = sourcePath
        Exit Function
    End If

    If Not EnsureLegacyPhotoArchiveFolder(wb, archiveFolder, failureText) Then
        AppendLog details, reportName & U("FF1A,7167,7247,5F52,6863,5931,8D25,FF1A") & failureText
        Exit Function
    End If

    archivePath = BuildUniquePhotoArchivePath( _
        archiveFolder, reportName, slotName, CStr(oneShape.Name))

    If ExportShapeAsPng(ws, oneShape, archivePath, failureText) Then
        StampPhotoSourceMetadata oneShape, archivePath
        ArchivePhotoShapeByName = archivePath
    Else
        AppendLog details, reportName & U("FF1A,7167,7247,5F52,6863,5931,8D25,FF1A") & _
            IIf(failureText = vbNullString, U("672A,77E5,9519,8BEF,539F,56E0,3002"), failureText)
    End If
End Function

Private Function EnsureLegacyPhotoArchiveFolder( _
    ByVal wb As Workbook, _
    ByRef archiveFolder As String, _
    ByRef failureText As String) As Boolean

    On Error GoTo FolderFailed

    failureText = vbNullString
    archiveFolder = vbNullString

    If wb.Path = vbNullString Then
        failureText = U("5DE5,4F5C,7C3F,5C1A,672A,4FDD,5B58,FF0C,65E0,6CD5,5EFA,7ACB,7167,7247,5F52,6863,76EE,5F55,3002")
        Exit Function
    End If

    archiveFolder = CombinePath(wb.Path, U("7167,7247,94FE,63A5,5F52,6863"))

    If Dir(archiveFolder, vbDirectory) = vbNullString Then
        MkDir archiveFolder
    End If

    If (GetAttr(archiveFolder) And vbDirectory) <> vbDirectory Then
        failureText = U("5F52,6863,8DEF,5F84,5DF2,5B58,5728,FF0C,4F46,4E0D,662F,6587,4EF6,5939,3002")
        Exit Function
    End If

    EnsureLegacyPhotoArchiveFolder = True
    Exit Function

FolderFailed:
    failureText = Err.Description
End Function

Private Function BuildUniquePhotoArchivePath( _
    ByVal archiveFolder As String, _
    ByVal reportName As String, _
    ByVal slotName As String, _
    ByVal shapeName As String) As String

    Dim baseName As String
    Dim timeStamp As String
    Dim candidatePath As String
    Dim sequenceNumber As Long

    baseName = CleanFileName(reportName & "_" & slotName & "_" & shapeName)
    If baseName = vbNullString Then baseName = "EmbeddedPhoto"
    If Len(baseName) > 120 Then baseName = Left$(baseName, 120)

    timeStamp = Format$(Now, "yyyymmdd_hhnnss")
    candidatePath = CombinePath(archiveFolder, baseName & "_" & timeStamp & ".png")

    sequenceNumber = 1
    Do While Dir(candidatePath) <> vbNullString
        sequenceNumber = sequenceNumber + 1
        candidatePath = CombinePath(archiveFolder, _
            baseName & "_" & timeStamp & "_" & CStr(sequenceNumber) & ".png")
    Loop

    BuildUniquePhotoArchivePath = candidatePath
End Function

Private Function ExportShapeAsPng( _
    ByVal ws As Worksheet, _
    ByVal oneShape As Object, _
    ByVal exportPath As String, _
    ByRef failureText As String) As Boolean

    Dim tempChart As Object
    Dim pastedShape As Object
    Dim chartWidth As Double
    Dim chartHeight As Double
    Dim exportSucceeded As Boolean
    Dim copyFailed As Boolean

    On Error GoTo ExportFailed

    failureText = vbNullString
    DeleteFileIfExists exportPath

    chartWidth = CDbl(oneShape.Width)
    chartHeight = CDbl(oneShape.Height)
    If chartWidth < 10# Then chartWidth = 10#
    If chartHeight < 10# Then chartHeight = 10#

    ' CopyPicture gives the visible, cropped appearance. Some Excel builds
    ' reject it for older picture objects, so normal Copy is the fallback.
    On Error Resume Next
    Err.Clear
    CallByName oneShape, "CopyPicture", VbMethod, xlScreen, xlPicture
    copyFailed = (Err.Number <> 0)

    If copyFailed Then
        Err.Clear
        CallByName oneShape, "Copy", VbMethod
        copyFailed = (Err.Number <> 0)
    End If
    On Error GoTo ExportFailed

    If copyFailed Then
        failureText = U("65E0,6CD5,590D,5236,56FE,7247,5BF9,8C61,3002")
        GoTo CleanExit
    End If

    Set tempChart = ws.ChartObjects.Add( _
        Left:=CDbl(oneShape.Left), _
        Top:=CDbl(oneShape.Top), _
        Width:=chartWidth, _
        Height:=chartHeight)

    tempChart.Activate
    tempChart.Chart.Paste
    DoEvents

    ' Fit the pasted picture to the temporary chart without changing aspect.
    On Error Resume Next
    If tempChart.Chart.Shapes.Count > 0 Then
        Set pastedShape = tempChart.Chart.Shapes(tempChart.Chart.Shapes.Count)

        If Not pastedShape Is Nothing Then
            pastedShape.LockAspectRatio = msoFalse
            pastedShape.Left = 0
            pastedShape.Top = 0
            pastedShape.Width = chartWidth
            pastedShape.Height = chartHeight
        End If
    End If
    On Error GoTo ExportFailed

    exportSucceeded = CBool(tempChart.Chart.Export(exportPath, "PNG"))

    If exportSucceeded Then
        On Error Resume Next
        exportSucceeded = (Dir(exportPath) <> vbNullString)
        If exportSucceeded Then exportSucceeded = (FileLen(exportPath) > 0)
        On Error GoTo ExportFailed
    End If

    If Not exportSucceeded Then
        failureText = U("0045,0078,0063,0065,006C,672A,80FD,5C06,5D4C,5165,56FE,7247,5BFC,51FA,4E3A,0050,004E,0047,6587,4EF6,3002")
    End If

CleanExit:
    On Error Resume Next
    If Not tempChart Is Nothing Then tempChart.Delete
    Application.CutCopyMode = False
    If Not exportSucceeded Then DeleteFileIfExists exportPath
    On Error GoTo 0

    ExportShapeAsPng = exportSucceeded
    Exit Function

ExportFailed:
    failureText = Err.Description
    Resume CleanExit
End Function

Private Function PhotoSourcePathIsUsable(ByVal sourcePath As String) As Boolean

    sourcePath = Trim$(sourcePath)
    If sourcePath = vbNullString Then Exit Function

    ' Web-backed links cannot be checked with Dir, but they are still valid
    ' external sources and should not be replaced with a local archive.
    If InStr(1, sourcePath, "://", vbTextCompare) > 0 Then
        PhotoSourcePathIsUsable = True
        Exit Function
    End If

    On Error Resume Next
    PhotoSourcePathIsUsable = (Dir(sourcePath) <> vbNullString)
    On Error GoTo 0
End Function

Private Function HasPictureInArea( _
    ByVal ws As Worksheet, _
    ByVal targetAddress As String) As Boolean

    Dim targetRange As Range
    Dim oneShape As Object

    If Trim$(targetAddress) = vbNullString Then Exit Function

    On Error Resume Next
    Set targetRange = ws.Range(targetAddress)
    On Error GoTo 0
    If targetRange Is Nothing Then Exit Function

    For Each oneShape In ws.Shapes
        If IsPhotoPictureShape(oneShape) Then
            If ShapeOverlapArea(oneShape, targetRange) > 0 Then
                HasPictureInArea = True
                Exit Function
            End If
        End If
    Next oneShape
End Function

Private Function IsPhotoPictureShape(ByVal oneShape As Object) As Boolean

    Select Case oneShape.Type
        Case msoPicture, msoLinkedPicture
            IsPhotoPictureShape = True
    End Select
End Function

Private Function GetPhotoSourceFromShape(ByVal oneShape As Object) As String

    Dim metadataText As String
    Dim sourcePath As String

    On Error Resume Next
    metadataText = Trim$(CStr(oneShape.AlternativeText))
    On Error GoTo 0

    If Left$(metadataText, Len(PHOTO_SOURCE_META_PREFIX)) = PHOTO_SOURCE_META_PREFIX Then
        sourcePath = Trim$(Mid$(metadataText, Len(PHOTO_SOURCE_META_PREFIX) + 1))
    End If

    ' Pictures inserted with "Link to File" expose their current source via
    ' LinkFormat. Embedded pictures do not, which is why metadata is stamped.
    If sourcePath = vbNullString Then
        On Error Resume Next
        sourcePath = Trim$(CStr(oneShape.LinkFormat.SourceFullName))
        On Error GoTo 0
    End If

    GetPhotoSourceFromShape = sourcePath
End Function

Private Sub StampPhotoSourceMetadata( _
    ByVal oneShape As Object, _
    ByVal sourcePath As String)

    If Trim$(sourcePath) = vbNullString Then Exit Sub

    On Error Resume Next
    oneShape.AlternativeText = PHOTO_SOURCE_META_PREFIX & Trim$(sourcePath)
    On Error GoTo 0
End Sub

Private Function ShapeOverlapArea( _
    ByVal oneShape As Object, _
    ByVal targetRange As Range) As Double

    Dim leftEdge As Double
    Dim topEdge As Double
    Dim rightEdge As Double
    Dim bottomEdge As Double
    Dim rangeRight As Double
    Dim rangeBottom As Double
    Dim shapeRight As Double
    Dim shapeBottom As Double

    rangeRight = targetRange.Left + targetRange.Width
    rangeBottom = targetRange.Top + targetRange.Height
    shapeRight = oneShape.Left + oneShape.Width
    shapeBottom = oneShape.Top + oneShape.Height

    If oneShape.Left > targetRange.Left Then
        leftEdge = oneShape.Left
    Else
        leftEdge = targetRange.Left
    End If

    If oneShape.Top > targetRange.Top Then
        topEdge = oneShape.Top
    Else
        topEdge = targetRange.Top
    End If

    If shapeRight < rangeRight Then
        rightEdge = shapeRight
    Else
        rightEdge = rangeRight
    End If

    If shapeBottom < rangeBottom Then
        bottomEdge = shapeBottom
    Else
        bottomEdge = rangeBottom
    End If

    If rightEdge > leftEdge And bottomEdge > topEdge Then
        ShapeOverlapArea = (rightEdge - leftEdge) * (bottomEdge - topEdge)
    End If
End Function

Private Function FindAutomationConfigRow(ByVal wb As Workbook, ByVal reportName As String) As Long

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    If Not WorksheetExists(wb, SETTINGS_SHEET) Then Exit Function

    Set ws = wb.Worksheets(SETTINGS_SHEET)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For rowIndex = FIRST_CONFIG_ROW To lastRow
        If StrComp(Trim$(CStr(ws.Cells(rowIndex, "A").Value)), reportName, vbTextCompare) = 0 Then
            FindAutomationConfigRow = rowIndex
            Exit Function
        End If
    Next rowIndex
End Function

Private Function ResolvePhotoTargetConfiguration( _
    ByVal wb As Workbook, _
    ByVal logicalReportName As String, _
    ByVal configuredLeftArea As String, _
    ByVal configuredRightArea As String, _
    ByRef targetReportName As String, _
    ByRef headerCell As String, _
    ByRef effectiveLeftArea As String, _
    ByRef effectiveRightArea As String) As Boolean

    Dim settingsWs As Worksheet
    Dim logicalConfigRow As Long
    Dim targetConfigRow As Long
    Dim sharedReportName As String
    Dim normalizedName As String

    targetReportName = Trim$(logicalReportName)
    headerCell = vbNullString
    effectiveLeftArea = Trim$(configuredLeftArea)
    effectiveRightArea = Trim$(configuredRightArea)

    If WorksheetExists(wb, SETTINGS_SHEET) Then
        Set settingsWs = wb.Worksheets(SETTINGS_SHEET)
        logicalConfigRow = FindAutomationConfigRow(wb, targetReportName)

        If logicalConfigRow > 0 Then
            headerCell = Trim$(CStr(settingsWs.Cells(logicalConfigRow, "E").Value))
        End If
    End If

    If Not WorksheetExists(wb, targetReportName) Then
        normalizedName = LCase$(targetReportName)

        ' WLTC and NEDC fuel-consumption reports may be removed from a compact
        ' workbook because both use the normal exhaust report/photo page.
        If InStr(1, normalizedName, "wltc", vbTextCompare) > 0 Or _
           InStr(1, normalizedName, "nedc", vbTextCompare) > 0 Then

            sharedReportName = U("6392,6C14")

            If WorksheetExists(wb, sharedReportName) Then
                targetReportName = sharedReportName

                If Not settingsWs Is Nothing Then
                    targetConfigRow = FindAutomationConfigRow(wb, sharedReportName)

                    If targetConfigRow > 0 Then
                        headerCell = Trim$(CStr(settingsWs.Cells(targetConfigRow, "E").Value))
                        effectiveLeftArea = Trim$(CStr(settingsWs.Cells(targetConfigRow, "F").Value))
                        effectiveRightArea = Trim$(CStr(settingsWs.Cells(targetConfigRow, "G").Value))
                    End If
                End If
            End If
        End If
    End If

    If Not WorksheetExists(wb, targetReportName) Then Exit Function

    ' V73: the title position is authoritative for every report. The stored
    ' coordinates are retained only for compatibility/display and are no
    ' longer used as the insertion target.
    ResolvePhotoTargetConfiguration = FindPhotoLayoutByTitle( _
        wb.Worksheets(targetReportName), headerCell, _
        effectiveLeftArea, effectiveRightArea)
End Function

Private Function FindPhotoLayoutByTitle( _
    ByVal ws As Worksheet, _
    ByRef headerCell As String, _
    ByRef leftArea As String, _
    ByRef rightArea As String) As Boolean

    Dim usedArea As Range
    Dim searchCell As Range
    Dim titleCell As Range
    Dim titleArea As Range
    Dim printAreaRange As Range
    Dim rowRange As Range
    Dim startRow As Long
    Dim endRow As Long
    Dim bottomRow As Long
    Dim leftColumn As Long
    Dim rightColumn As Long
    Dim splitColumn As Long
    Dim totalColumns As Long
    Dim rowIndex As Long
    Dim cellText As String
    Dim isExactTitle As Boolean
    Dim exactTitleCell As Range
    Dim compatibleTitleCell As Range

    headerCell = vbNullString
    leftArea = vbNullString
    rightArea = vbNullString

    Set usedArea = GetEffectiveReportOutputRange(ws)
    If usedArea Is Nothing Then Exit Function

    ' Prefer the exact heading "Appendix 2: Test Photos". To make the same
    ' rule work for every report template, also accept a heading whose section
    ' number differs, such as Appendix 4 or Chapter IV. Plain body text that
    ' merely contains "Test Photos" is deliberately rejected.
    For Each searchCell In usedArea.Cells
        If IsRangeEligibleForReportOutput(ws, searchCell) Then
            If Not IsError(searchCell.Value2) Then
                cellText = CStr(searchCell.Value2)
                isExactTitle = False

                If IsDetectedPhotoSectionTitle(cellText, isExactTitle) Then
                    If isExactTitle Then
                        Set exactTitleCell = searchCell
                    Else
                        Set compatibleTitleCell = searchCell
                    End If
                End If
            End If
        End If
    Next searchCell

    If Not exactTitleCell Is Nothing Then
        Set titleCell = exactTitleCell
    ElseIf Not compatibleTitleCell Is Nothing Then
        Set titleCell = compatibleTitleCell
    Else
        Exit Function
    End If

    If titleCell.MergeCells Then
        Set titleArea = titleCell.MergeArea
    Else
        Set titleArea = titleCell
    End If

    leftColumn = titleArea.Column
    rightColumn = titleArea.Column + titleArea.Columns.Count - 1
    totalColumns = rightColumn - leftColumn + 1
    If totalColumns < 2 Then Exit Function

    startRow = titleArea.Row + titleArea.Rows.Count

    Set printAreaRange = usedArea
    bottomRow = printAreaRange.Row + printAreaRange.Rows.Count - 1

    If bottomRow < startRow Then Exit Function
    endRow = bottomRow

    ' The first non-empty row below the title is the next section or footer.
    ' The photo area therefore ends on the preceding row.
    For rowIndex = startRow To bottomRow
        Set rowRange = ws.Range( _
            ws.Cells(rowIndex, leftColumn), ws.Cells(rowIndex, rightColumn))

        If OutputRowHasVisibleContent(ws, rowRange) Then
            endRow = rowIndex - 1
            Exit For
        End If
    Next rowIndex

    If endRow < startRow Then Exit Function

    splitColumn = leftColumn + ((totalColumns + 1) \ 2) - 1
    If splitColumn >= rightColumn Then Exit Function

    headerCell = titleCell.Address(False, False)
    leftArea = ws.Range( _
        ws.Cells(startRow, leftColumn), _
        ws.Cells(endRow, splitColumn)).Address(False, False)
    rightArea = ws.Range( _
        ws.Cells(startRow, splitColumn + 1), _
        ws.Cells(endRow, rightColumn)).Address(False, False)

    FindPhotoLayoutByTitle = True
End Function

Private Function NormalizePhotoSectionTitleText(ByVal rawText As String) As String

    Dim normalizedText As String

    normalizedText = CStr(rawText)
    normalizedText = Replace(normalizedText, vbCr, vbNullString)
    normalizedText = Replace(normalizedText, vbLf, vbNullString)
    normalizedText = Replace(normalizedText, vbTab, vbNullString)
    normalizedText = Replace(normalizedText, " ", vbNullString)
    normalizedText = Replace(normalizedText, U("3000"), vbNullString)
    normalizedText = Replace(normalizedText, Chr$(160), vbNullString)
    normalizedText = Replace(normalizedText, ":", U("FF1A"))
    normalizedText = Replace(normalizedText, U("FE55"), U("FF1A"))

    NormalizePhotoSectionTitleText = Trim$(normalizedText)
End Function

Private Function IsPhotoSectionNumberToken(ByVal tokenText As String) As Boolean

    Dim characterIndex As Long
    Dim oneCharacter As String
    Dim allowedChineseNumbers As String

    tokenText = Trim$(tokenText)
    If tokenText = vbNullString Then Exit Function
    If Len(tokenText) > 4 Then Exit Function

    allowedChineseNumbers = U("96F6,4E00,4E8C,4E09,56DB,4E94,516D,4E03,516B,4E5D,5341")

    For characterIndex = 1 To Len(tokenText)
        oneCharacter = Mid$(tokenText, characterIndex, 1)

        If oneCharacter < "0" Or oneCharacter > "9" Then
            If InStr(1, allowedChineseNumbers, oneCharacter, vbBinaryCompare) = 0 Then
                Exit Function
            End If
        End If
    Next characterIndex

    IsPhotoSectionNumberToken = True
End Function

Private Function OutputRowHasVisibleContent( _
    ByVal ws As Worksheet, _
    ByVal rowRange As Range) As Boolean

    Dim outputRange As Range
    Dim visiblePart As Range
    Dim currentCell As Range

    On Error GoTo InvalidRow

    If rowRange Is Nothing Then Exit Function
    If rowRange.EntireRow.Hidden Then Exit Function

    Set outputRange = GetEffectiveReportOutputRange(ws)
    If outputRange Is Nothing Then Exit Function
    Set visiblePart = Intersect(rowRange, outputRange)
    If visiblePart Is Nothing Then Exit Function

    For Each currentCell In visiblePart.Cells
        If Not currentCell.EntireColumn.Hidden Then
            If currentCell.HasFormula Then
                OutputRowHasVisibleContent = True
                Exit Function
            End If

            If IsError(currentCell.Value) Then
                OutputRowHasVisibleContent = True
                Exit Function
            End If

            If Len(Trim$(CStr(currentCell.Value2))) > 0 Then
                OutputRowHasVisibleContent = True
                Exit Function
            End If
        End If
    Next currentCell
    Exit Function

InvalidRow:
    OutputRowHasVisibleContent = False
End Function

Private Function IsDetectedPhotoSectionTitle( _
    ByVal rawText As String, _
    ByRef isExactTitle As Boolean) As Boolean

    Dim normalizedText As String
    Dim exactTitle As String
    Dim photoText As String
    Dim appendixText As String
    Dim prefixText As String
    Dim numberToken As String
    Dim separatorText As String

    isExactTitle = False
    normalizedText = NormalizePhotoSectionTitleText(rawText)
    exactTitle = U("9644,5F55,0032,FF1A,68C0,6D4B,7167,7247")
    photoText = U("68C0,6D4B,7167,7247")
    appendixText = U("9644,5F55")

    If StrComp(normalizedText, exactTitle, vbTextCompare) = 0 Then
        isExactTitle = True
        IsDetectedPhotoSectionTitle = True
        Exit Function
    End If

    If Len(normalizedText) <= Len(photoText) Then Exit Function
    If StrComp(Right$(normalizedText, Len(photoText)), photoText, vbTextCompare) <> 0 Then Exit Function

    prefixText = Left$(normalizedText, Len(normalizedText) - Len(photoText))

    ' Compatible appendix headings, for example Appendix 4: Test Photos.
    If Left$(prefixText, Len(appendixText)) = appendixText Then
        If Right$(prefixText, 1) = U("FF1A") Then
            numberToken = Mid$( _
                prefixText, Len(appendixText) + 1, _
                Len(prefixText) - Len(appendixText) - 1)

            If IsPhotoSectionNumberToken(numberToken) Then
                IsDetectedPhotoSectionTitle = True
                Exit Function
            End If
        End If
    End If

    ' Compatible chapter headings, for example IV. Test Photos or 4. Test Photos.
    separatorText = Right$(prefixText, 1)
    If separatorText = "." Or _
       separatorText = U("FF0E") Or _
       separatorText = U("3002") Or _
       separatorText = U("3001") Then

        numberToken = Left$(prefixText, Len(prefixText) - 1)
        If IsPhotoSectionNumberToken(numberToken) Then
            IsDetectedPhotoSectionTitle = True
        End If
    End If
End Function

Private Function BuildPhotoTargetWarning( _
    ByVal wb As Workbook, _
    ByVal logicalReportName As String, _
    ByVal targetReportName As String) As String

    Dim displayName As String

    displayName = Trim$(logicalReportName)
    If displayName = vbNullString Then displayName = Trim$(targetReportName)

    If Trim$(targetReportName) = vbNullString Or _
       Not WorksheetExists(wb, targetReportName) Then

        BuildPhotoTargetWarning = displayName & _
            U("FF1A,62A5,544A,5DE5,4F5C,8868,4E0D,5B58,5728,FF0C,5DF2,8DF3,8FC7,56FE,7247,63D2,5165,3002")
    Else
        BuildPhotoTargetWarning = displayName & _
            U("FF08,5DE5,4F5C,8868,FF1A") & targetReportName & U("FF09") & _
            U("FF1A,672A,627E,5230,6709,6548,7684,201C,9644,5F55,0032,FF1A,68C0,6D4B,7167,7247,201D,6807,9898,6216,6807,9898,4E0B,65B9,53EF,7528,56FE,7247,533A,FF0C,5DF2,8DF3,8FC7,56FE,7247,63D2,5165,3002")
    End If
End Function

Private Function PhotoTargetRangesAreValid( _
    ByVal ws As Worksheet, _
    ByVal leftArea As String, _
    ByVal rightArea As String, _
    ByRef leftRange As Range, _
    ByRef rightRange As Range) As Boolean

    Set leftRange = Nothing
    Set rightRange = Nothing

    If Trim$(leftArea) = vbNullString Or Trim$(rightArea) = vbNullString Then Exit Function

    On Error Resume Next
    Set leftRange = ws.Range(leftArea)
    Set rightRange = ws.Range(rightArea)
    On Error GoTo 0

    If leftRange Is Nothing Or rightRange Is Nothing Then Exit Function
    If Not RangeIsFullyInsideEffectiveOutput(ws, leftRange) Then Exit Function
    If Not RangeIsFullyInsideEffectiveOutput(ws, rightRange) Then Exit Function
    If RangeHasNoVisibleCells(leftRange) Then Exit Function
    If RangeHasNoVisibleCells(rightRange) Then Exit Function

    PhotoTargetRangesAreValid = True
End Function

Private Function RangeIsFullyInsideEffectiveOutput( _
    ByVal ws As Worksheet, _
    ByVal targetRange As Range) As Boolean

    Dim outputRange As Range
    Dim overlapRange As Range

    On Error GoTo InvalidRange
    Set outputRange = GetEffectiveReportOutputRange(ws)
    If outputRange Is Nothing Then Exit Function
    Set overlapRange = Intersect(targetRange, outputRange)
    If overlapRange Is Nothing Then Exit Function

    RangeIsFullyInsideEffectiveOutput = _
        (overlapRange.Cells.Count = targetRange.Cells.Count)
    Exit Function

InvalidRange:
    RangeIsFullyInsideEffectiveOutput = False
End Function

Private Function RangeHasNoVisibleCells(ByVal targetRange As Range) As Boolean

    Dim currentCell As Range

    On Error GoTo InvalidRange
    For Each currentCell In targetRange.Cells
        If Not currentCell.EntireRow.Hidden And _
           Not currentCell.EntireColumn.Hidden Then
            Exit Function
        End If
    Next currentCell

    RangeHasNoVisibleCells = True
    Exit Function

InvalidRange:
    RangeHasNoVisibleCells = True
End Function

Private Function ValidateAllPhotoMappings(ByVal wb As Workbook, ByRef details As String) As Boolean

    Dim ws As Worksheet
    Dim reportWs As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configRow As Long
    Dim reportName As String
    Dim targetReportName As String
    Dim headerCell As String
    Dim photoMode As String
    Dim leftArea As String
    Dim rightArea As String
    Dim effectiveLeftArea As String
    Dim effectiveRightArea As String
    Dim leftPath As String
    Dim rightPath As String
    Dim rowValid As Boolean
    Dim leftTestRange As Range
    Dim rightTestRange As Range

    details = vbNullString

    ' Photos are optional. If the mapping sheet does not exist, generation can continue.
    If Not WorksheetExists(wb, PhotoMapSheetName()) Then
        ValidateAllPhotoMappings = True
        Exit Function
    End If

    Set ws = wb.Worksheets(PhotoMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    For rowIndex = FirstPhotoMapRow() To lastRow
        reportName = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
        photoMode = Trim$(CStr(ws.Cells(rowIndex, "C").Value))
        leftArea = Trim$(CStr(ws.Cells(rowIndex, "D").Value))
        rightArea = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
        leftPath = Trim$(CStr(ws.Cells(rowIndex, "K").Value))
        rightPath = Trim$(CStr(ws.Cells(rowIndex, "L").Value))
        rowValid = True

        ' No photo selected: valid and silently skipped.
        If leftPath = vbNullString And rightPath = vbNullString Then
            UpdatePhotoRowStatus ws, rowIndex
            GoTo NextPhotoValidationRow
        End If

        configRow = FindAutomationConfigRow(wb, reportName)

        ' Validate only selected photos for reports that are configured for photo insertion.
        If configRow > 0 And ShouldInsertSelectedPhoto(photoMode, leftPath, rightPath) Then
            If Not ResolvePhotoTargetConfiguration( _
                wb, reportName, leftArea, rightArea, targetReportName, _
                headerCell, effectiveLeftArea, effectiveRightArea) Then

                AppendLog details, _
                    BuildPhotoTargetWarning(wb, reportName, targetReportName)
                rowValid = False
            Else
                Set reportWs = wb.Worksheets(targetReportName)

                If Not PhotoTargetRangesAreValid( _
                    reportWs, effectiveLeftArea, effectiveRightArea, _
                    leftTestRange, rightTestRange) Then

                    If leftTestRange Is Nothing Then
                        AppendLog details, reportName & U("FF1A,5DE6,56FE,533A,57DF,65E0,6548,FF1A") & effectiveLeftArea
                    End If

                    If rightTestRange Is Nothing Then
                        AppendLog details, reportName & U("FF1A,53F3,56FE,533A,57DF,65E0,6548,FF1A") & effectiveRightArea
                    End If

                    rowValid = False
                End If
            End If

            If leftPath <> vbNullString And Dir(leftPath) = vbNullString Then
                AppendLog details, reportName & U("FF1A,5DE6,56FE,6587,4EF6,4E0D,5B58,5728,FF1A") & leftPath
                rowValid = False
            End If
            If rightPath <> vbNullString And Dir(rightPath) = vbNullString Then
                AppendLog details, reportName & U("FF1A,53F3,56FE,6587,4EF6,4E0D,5B58,5728,FF1A") & rightPath
                rowValid = False
            End If
        End If

        If rowValid Then
            UpdatePhotoRowStatus ws, rowIndex
        Else
            ws.Cells(rowIndex, "H").Value = U("9700,5904,7406")
        End If

NextPhotoValidationRow:
        Set reportWs = Nothing
        Set leftTestRange = Nothing
        Set rightTestRange = Nothing
        targetReportName = vbNullString
        effectiveLeftArea = vbNullString
        effectiveRightArea = vbNullString
    Next rowIndex

    ValidateAllPhotoMappings = (details = vbNullString)
End Function

Private Sub InsertConfiguredVehiclePhotos(ByVal wb As Workbook, ByRef photoLog As String)

    Dim mapWs As Worksheet
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim configRow As Long
    Dim reportName As String
    Dim targetReportName As String
    Dim headerCell As String
    Dim photoMode As String
    Dim leftArea As String
    Dim rightArea As String
    Dim effectiveLeftArea As String
    Dim effectiveRightArea As String
    Dim leftPath As String
    Dim rightPath As String
    Dim singlePhoto As String
    Dim leftTargetRange As Range
    Dim rightTargetRange As Range

    If Not WorksheetExists(wb, PhotoMapSheetName()) Then
        Exit Sub
    End If

    Set mapWs = wb.Worksheets(PhotoMapSheetName())
    lastRow = mapWs.Cells(mapWs.Rows.Count, "B").End(xlUp).Row

    For rowIndex = FirstPhotoMapRow() To lastRow
        reportName = Trim$(CStr(mapWs.Cells(rowIndex, "B").Value))
        photoMode = Trim$(CStr(mapWs.Cells(rowIndex, "C").Value))
        leftArea = Trim$(CStr(mapWs.Cells(rowIndex, "D").Value))
        rightArea = Trim$(CStr(mapWs.Cells(rowIndex, "E").Value))
        leftPath = Trim$(CStr(mapWs.Cells(rowIndex, "K").Value))
        rightPath = Trim$(CStr(mapWs.Cells(rowIndex, "L").Value))

        configRow = FindAutomationConfigRow(wb, reportName)

        If configRow > 0 And ShouldInsertSelectedPhoto(photoMode, leftPath, rightPath) Then
            If ResolvePhotoTargetConfiguration( _
                wb, reportName, leftArea, rightArea, targetReportName, _
                headerCell, effectiveLeftArea, effectiveRightArea) Then

                Set ws = wb.Worksheets(targetReportName)

                ' V73: ranges were dynamically derived from the detected-photo title.
                If Not PhotoTargetRangesAreValid( _
                    ws, effectiveLeftArea, effectiveRightArea, _
                    leftTargetRange, rightTargetRange) Then

                    If leftTargetRange Is Nothing Then
                        AppendLog photoLog, reportName & U("FF1A,5DE6,56FE,533A,57DF,65E0,6548,FF1A") & effectiveLeftArea
                    End If

                    If rightTargetRange Is Nothing Then
                        AppendLog photoLog, reportName & U("FF1A,53F3,56FE,533A,57DF,65E0,6548,FF1A") & effectiveRightArea
                    End If

                    GoTo NextConfiguredPhoto
                End If

                If leftPath = vbNullString And rightPath = vbNullString Then
                    GoTo NextConfiguredPhoto
                Else
                    ReplaceAutoPhotosSafely ws, leftPath, rightPath, _
                        effectiveLeftArea, effectiveRightArea
                End If
            Else
                AppendLog photoLog, _
                    BuildPhotoTargetWarning(wb, reportName, targetReportName)
            End If
        End If

NextConfiguredPhoto:
        Set ws = Nothing
        Set leftTargetRange = Nothing
        Set rightTargetRange = Nothing
        targetReportName = vbNullString
        effectiveLeftArea = vbNullString
        effectiveRightArea = vbNullString
        singlePhoto = vbNullString
    Next rowIndex
End Sub

Private Sub RefreshConfiguredLinksAndRecalculate( _
    ByVal wb As Workbook, _
    ByRef refreshLog As String)

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim actionText As String
    Dim linkType As String
    Dim newSource As String
    Dim currentSource As String
    Dim excelLinkType As XlLinkType
    Dim failureText As String
    Dim linkFailureCount As Long
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim refreshAllDetail As String

    refreshLog = vbNullString

    If WorksheetExists(wb, LinkMapSheetName()) Then
        Set ws = wb.Worksheets(LinkMapSheetName())
        lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

        For rowIndex = FirstLinkMapRow() To lastRow
            actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))

            If actionText = U("66FF,6362") Then
                linkType = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
                newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))

                If linkType = U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F") Then
                    excelLinkType = xlLinkTypeExcelLinks
                ElseIf linkType = U("004F,004C,0045,94FE,63A5") Then
                    excelLinkType = xlLinkTypeOLELinks
                Else
                    AppendLog refreshLog, _
                        U("8DF3,8FC7,65E0,6CD5,8BC6,522B,7684,94FE,63A5,7C7B,578B,FF08,7B2C") & CStr(rowIndex) & _
                        U("884C,FF09,FF1A") & linkType
                    GoTo NextRefreshMapping
                End If

                currentSource = ResolveCurrentLinkSource( _
                    wb, newSource, excelLinkType)

                If currentSource = vbNullString Then
                    linkFailureCount = linkFailureCount + 1
                    AppendLog refreshLog, _
                        U("94FE,63A5,66F4,65B0,5931,8D25,FF08,7B2C") & CStr(rowIndex) & _
                        U("884C,FF09,FF1A,5DE5,4F5C,7C3F,4E2D,672A,627E,5230,65B0,94FE,63A5,6E90,0020") & newSource
                Else
                    failureText = vbNullString
                    If TryUpdateWorkbookLink( _
                        wb, currentSource, excelLinkType, failureText) Then
                        If failureText = vbNullString Then
                            AppendLog refreshLog, _
                                U("94FE,63A5,66F4,65B0,6210,529F,FF1A") & currentSource
                        Else
                            AppendLog refreshLog, _
                                U("94FE,63A5,66F4,65B0,5B8C,6210,FF08,56DE,9000,6A21,5F0F,FF09,FF1A") & _
                                currentSource & " - " & failureText
                        End If
                    Else
                        linkFailureCount = linkFailureCount + 1
                        AppendLog refreshLog, _
                            U("94FE,63A5,66F4,65B0,5931,8D25,FF1A") & currentSource & _
                            " - " & failureText
                    End If
                End If
            End If
NextRefreshMapping:
        Next rowIndex
    End If

    If linkFailureCount > 0 Then
        Err.Raise vbObjectError + 1710, , _
            U("5171,6709") & CStr(linkFailureCount) & _
            U("4E2A,5916,90E8,94FE,63A5,66F4,65B0,5931,8D25,FF0C,5DF2,505C,6B62,751F,6210,FF0C,8BE6,60C5,8BF7,67E5,770B,5904,7406,65E5,5FD7,3002")
    End If

    On Error GoTo RefreshFailed

    If RunWorkbookRefreshAll(wb, refreshAllDetail) Then
        AppendLog refreshLog, U("0052,0065,0066,0072,0065,0073,0068,0041,006C,006C,5DF2,5B8C,6210,3002")
    Else
        AppendLog refreshLog, _
            U("0052,0065,0066,0072,0065,0073,0068,0041,006C,006C,4E0D,53EF,7528,FF0C,5DF2,8DF3,8FC7,FF1A") & refreshAllDetail
    End If

    WaitForAsyncQueries
    AppendLog refreshLog, U("5F02,6B65,67E5,8BE2,7B49,5F85,5DF2,5B8C,6210,3002")

    Application.Calculation = xlCalculationManual
    RunFullRecalculation
    WaitForCalculationComplete
    AppendLog refreshLog, U("0043,0061,006C,0063,0075,006C,0061,0074,0065,0046,0075,006C,006C,0052,0065,0062,0075,0069,006C,0064,5DF2,5B8C,6210,3002")

    Application.Calculation = xlCalculationManual
    Exit Sub

RefreshFailed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    AppendLog refreshLog, _
        U("5237,65B0,6216,5B8C,6574,8BA1,7B97,5931,8D25,FF1A") & CStr(failureNumber) & _
        " - " & failureDescription
    Err.Raise failureNumber, , failureDescription
End Sub

Private Function TryUpdateWorkbookLink( _
    ByVal wb As Workbook, _
    ByVal linkSource As String, _
    ByVal linkType As XlLinkType, _
    ByRef failureText As String) As Boolean

    Dim firstFailureNumber As Long
    Dim firstFailureDescription As String
    Dim fallbackFailureNumber As Long
    Dim fallbackFailureDescription As String
    Dim sourceWb As Workbook
    Dim candidateWb As Workbook
    Dim openedByCode As Boolean
    Dim normalizedSource As String

    failureText = vbNullString

    On Error GoTo UpdateFailed

    ' Normal path: update the exact source returned by LinkSources.
    wb.UpdateLink Name:=linkSource, Type:=linkType
    TryUpdateWorkbookLink = True
    Exit Function

UpdateFailed:
    firstFailureNumber = Err.Number
    firstFailureDescription = Err.Description
    Err.Clear

    ' Excel occasionally returns 1004 after ChangeLink even though the new
    ' source is valid. Opening the source read-only and rebuilding formulas is
    ' a safer fallback than aborting the whole report generation process.
    If linkType <> xlLinkTypeExcelLinks Then GoTo FallbackUnavailable
    If Trim$(linkSource) = vbNullString Then GoTo FallbackUnavailable
    If Not FilePathExists(linkSource) Then GoTo FallbackUnavailable

    On Error GoTo FallbackFailed

    normalizedSource = NormalizeLinkText(linkSource)

    For Each candidateWb In Application.Workbooks
        If StrComp( _
            NormalizeLinkText(candidateWb.FullName), _
            normalizedSource, _
            vbTextCompare) = 0 Then

            Set sourceWb = candidateWb
            Exit For
        End If
    Next candidateWb

    If sourceWb Is Nothing Then
        Set sourceWb = modOfficeSafety.OpenWorkbookSafely( _
            linkSource, 0, True, True, False, False)
        openedByCode = True
    End If

    wb.Calculate
    RunFullRecalculation
    WaitForCalculationComplete

    If openedByCode Then sourceWb.Close SaveChanges:=False

    failureText = _
        CStr(firstFailureNumber) & " - " & firstFailureDescription & _
        U("FF1B,5DF2,91C7,7528,6253,5F00,6E90,6587,4EF6,5E76,5B8C,5168,91CD,7B97,7684,56DE,9000,65B9,5F0F,3002")
    TryUpdateWorkbookLink = True
    Exit Function

FallbackUnavailable:
    failureText = CStr(firstFailureNumber) & " - " & firstFailureDescription
    TryUpdateWorkbookLink = False
    Exit Function

FallbackFailed:
    fallbackFailureNumber = Err.Number
    fallbackFailureDescription = Err.Description

    On Error Resume Next
    If openedByCode And Not sourceWb Is Nothing Then
        sourceWb.Close SaveChanges:=False
    End If
    On Error GoTo 0

    failureText = _
        CStr(firstFailureNumber) & " - " & firstFailureDescription & _
        U("FF1B,56DE,9000,5237,65B0,5931,8D25,FF1A") & CStr(fallbackFailureNumber) & _
        " - " & fallbackFailureDescription
    TryUpdateWorkbookLink = False
End Function

Private Function BuildLogPreview( _
    ByVal logText As String, _
    Optional ByVal maxCharacters As Long = 1400) As String

    If maxCharacters < 200 Then maxCharacters = 200

    logText = Trim$(logText)
    If logText = vbNullString Then
        BuildLogPreview = U("FF08,65E0,65E5,5FD7,8BB0,5F55,FF09")
    ElseIf Len(logText) <= maxCharacters Then
        BuildLogPreview = logText
    Else
        BuildLogPreview = Left$(logText, maxCharacters) & vbCrLf & _
            U("2026,2026,65E5,5FD7,8F83,957F,FF0C,4EE5,4E0A,4E3A,524D") & CStr(maxCharacters) & U("4E2A,5B57,7B26,3002")
    End If
End Function
'--------------------------------------------------------------------
' Final report generation from the current, manually adjusted workbook.
' It does not replace links or reinsert pictures.
'--------------------------------------------------------------------
Public Sub GenerateFinalReportsFromCurrentWorkbook()

    Dim packageResult As Object

    Set packageResult = modReportPackage.ExecuteReportPackage( _
        ThisWorkbook, "BATCH")
End Sub

Public Sub ExecuteBatchReportPackageCore(ByVal packageResult As Object)

    Dim proofLog As String
    Dim exportLog As String
    Dim validationLog As String
    Dim linkResidualLog As String
    Dim proofIssueCount As Long
    Dim proofErrorCount As Long
    Dim proofMileageIssueCount As Long
    Dim formulaIssueCount As Long
    Dim pdfCount As Long
    Dim pdfOutputFolder As String
    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim officeState As Object
    Dim stateCaptured As Boolean
    Dim failureNumber As Long
    Dim failureText As String

    On Error GoTo ErrorHandler

    EnsureChineseHelperSheetNames

    If ThisWorkbook.Path = vbNullString Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "WORKBOOK_NOT_SAVED", "The workbook must be saved before report package output."
        MsgBox U("8BF7,5148,4FDD,5B58,5F53,524D,0058,004C,0053,004D,6587,4EF6,3002"), vbExclamation
        Exit Sub
    End If

    pdfOutputFolder = PickFolder(U("8BF7,9009,62E9,0050,0044,0046,62A5,544A,8F93,51FA,6587,4EF6,5939"))
    If pdfOutputFolder = vbNullString Then
        modReportPackage.MarkReportPackageCancelled packageResult, _
            "The user cancelled PDF output folder selection."
        Exit Sub
    End If

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldDisplayAlerts = Application.DisplayAlerts
    Set officeState = modOfficeSafety.CaptureExcelState()
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = U("6B63,5728,6821,5BF9,62A5,544A,5E76,51C6,5907,751F,6210,0050,0044,0046,2026,2026")

    RunFullRecalculation
    WaitForCalculationComplete

    If WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        If Not ValidateNoResidualReplacedLinks( _
            ThisWorkbook, linkResidualLog) Then

            modReportPackage.MarkReportPackageBlocked packageResult, _
                "RESIDUAL_EXTERNAL_LINK", BuildLogPreview(linkResidualLog)
            Err.Raise vbObjectError + 1821, , _
                U("62A5,544A,751F,6210,524D,68C0,53D1,73B0,65E7,94FE,63A5,6B8B,7559,FF0C,5DF2,505C,6B62,751F,6210,3002") & vbCrLf & _
                BuildLogPreview(linkResidualLog)
        End If
    End If

    formulaIssueCount = RunPreExportValidation(ThisWorkbook, validationLog)

    If Trim$(validationLog) <> vbNullString Or formulaIssueCount > 0 Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "PRE_EXPORT_VALIDATION", BuildLogPreview(validationLog)
        Err.Raise vbObjectError + 1804, , _
            U("62A5,544A,5B58,5728,5FC5,586B,9879,6216,516C,5F0F,9519,8BEF,FF0C,5DF2,505C,6B62,751F,6210,FF1A") & _
            vbCrLf & BuildLogPreview(validationLog)
    End If

    Application.Calculation = xlCalculationManual
    RunReportProofreadingIfRequired ThisWorkbook, proofLog, proofIssueCount
    Application.Calculation = xlCalculationAutomatic
    proofErrorCount = CountProofreadingErrors(ThisWorkbook)
    proofMileageIssueCount = CountMileageProofreadingIssues(ThisWorkbook)

    If proofErrorCount > 0 Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "REPORT_PROOFREADING", CStr(proofErrorCount) & " blocking proofreading issue(s)."
        Err.Raise vbObjectError + 1805, , _
            U("7B2C,4E8C,6B21,81EA,68C0,53D1,73B0") & " " & CStr(proofErrorCount) & _
            U("0020,9879,963B,65AD,9519,8BEF,3002,65E5,671F,51B2,7A81,3001,65E5,671F,91CC,7A0B,7269,7406,903B,8F91,9519,8BEF,53CA,5176,4ED6,975E,91CC,7A0B,9519,8BEF,5FC5,987B,5B8C,5168,89E3,51B3,540E,624D,53EF,751F,6210,62A5,544A,3002")
    End If

    If proofIssueCount > 0 Then
        Application.ScreenUpdating = True
        If Not ConfirmNonBlockingProofIssues( _
            proofIssueCount, proofMileageIssueCount, _
            U("751F,6210,0050,0044,0046")) Then

            modReportPackage.MarkReportPackageCancelled packageResult, _
                "The user declined to continue after non-blocking proofreading warnings."

            Application.StatusBar = False
            Application.ScreenUpdating = oldScreenUpdating
            Application.DisplayAlerts = oldDisplayAlerts
            Application.Calculation = oldCalculation
            modOfficeSafety.RestoreExcelState officeState

            If WorksheetExists(ThisWorkbook, PROOF_SHEET) Then
                ThisWorkbook.Worksheets(PROOF_SHEET).Activate
            End If
            Exit Sub
        End If
        Application.ScreenUpdating = False
    End If

    SaveWorkbookOrRaise ThisWorkbook

    Application.StatusBar = U("6B63,5728,6309,73B0,6709,683C,5F0F,5BFC,51FA,0050,0044,0046,2026,2026")
    pdfCount = ExportReportsByReportNumber( _
        ThisWorkbook, pdfOutputFolder, exportLog)

    If IsZeroPdfOutputUnexpected(ThisWorkbook, pdfCount) Then
        modReportPackage.MarkReportPackageFailed packageResult, _
            "PDF_OUTPUT_EMPTY", BuildLogPreview(exportLog)
        Err.Raise vbObjectError + 1801, , _
            U("6CA1,6709,751F,6210,4EFB,4F55,0050,0044,0046,3002") & vbCrLf & BuildLogPreview(exportLog)
    End If

    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.DisplayAlerts = oldDisplayAlerts
    Application.Calculation = oldCalculation
    modOfficeSafety.RestoreExcelState officeState

    modReportPackage.RecordReportPackageArtifact packageResult, _
        "PDF_FOLDER", pdfOutputFolder, "GENERATED"
    modReportPackage.MarkReportPackageCompleted packageResult, _
        "PDFCount=" & CStr(pdfCount) & "; OutputFolder=" & pdfOutputFolder

    MsgBox U("62A5,544A,751F,6210,5B8C,6210,3002") & vbCrLf & vbCrLf & _
           U("5F53,524D,5DE5,4F5C,7C3F,6309,73B0,6709,683C,5F0F,76F4,63A5,751F,6210,0050,0044,0046,FF0C,672A,518D,6B21,66FF,6362,94FE,63A5,6216,63D2,5165,56FE,7247,3002") & _
           vbCrLf & vbCrLf & _
           U("0050,0044,0046,6587,4EF6,5939,FF1A") & vbCrLf & pdfOutputFolder & vbCrLf & _
           U("5DF2,751F,6210,0050,0044,0046,6570,91CF,FF1A") & CStr(pdfCount) & vbCrLf & vbCrLf & _
           U("5B9E,9645,5BFC,51FA,65E5,5FD7,FF1A") & vbCrLf & BuildLogPreview(exportLog), _
           vbInformation, U("62A5,544A,751F,6210")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description

    modReportPackage.MarkReportPackageFailed packageResult, _
        "BATCH_EXECUTION_FAILURE", CStr(failureNumber) & " - " & failureText

    On Error Resume Next
    Application.StatusBar = False
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.DisplayAlerts = oldDisplayAlerts
        Application.Calculation = oldCalculation
        modOfficeSafety.RestoreExcelState officeState
    End If
    On Error GoTo 0

    MsgBox U("62A5,544A,751F,6210,5931,8D25,FF1A") & vbCrLf & _
           CStr(failureNumber) & " - " & failureText & _
           IIf(exportLog = vbNullString, vbNullString, _
               vbCrLf & vbCrLf & U("5B9E,9645,5BFC,51FA,65E5,5FD7,FF1A") & vbCrLf & _
               BuildLogPreview(exportLog)), _
           vbCritical, U("62A5,544A,751F,6210")
End Sub
'--------------------------------------------------------------------
' V36: generate one selected report only.
' The user picks a report from a numbered list of the reports that currently
' carry a report number. Everything else follows the existing full generation
' flow, and the PDF file name rule is unchanged: <report number>.pdf
'--------------------------------------------------------------------
Public Sub GenerateSingleReportFromCurrentWorkbook()

    Dim packageResult As Object

    Set packageResult = modReportPackage.ExecuteReportPackage( _
        ThisWorkbook, "SINGLE")
End Sub

Public Sub ExecuteSingleReportPackageCore(ByVal packageResult As Object)

    Dim reportItems As Collection
    Dim reportItem As Variant
    Dim promptText As String
    Dim answer As Variant
    Dim selectedIndex As Long
    Dim reportSheetName As String
    Dim reportNumber As String
    Dim cleanReportNumber As String
    Dim reportNumberReference As String
    Dim pdfOutputFolder As String
    Dim pdfPath As String
    Dim proofLog As String
    Dim proofIssueCount As Long
    Dim proofErrorCount As Long
    Dim proofMileageIssueCount As Long
    Dim formulaIssueCount As Long
    Dim validationLog As String
    Dim linkResidualLog As String
    Dim i As Long
    Dim failureNumber As Long
    Dim failureText As String
    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim officeState As Object

    On Error GoTo ErrorHandler

    EnsureChineseHelperSheetNames

    ' Captured up front so the error path can always restore the application,
    ' including failures that happen before the long running work starts.
    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldDisplayAlerts = Application.DisplayAlerts
    Set officeState = modOfficeSafety.CaptureExcelState()

    If ThisWorkbook.Path = vbNullString Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "WORKBOOK_NOT_SAVED", "The workbook must be saved before report package output."
        MsgBox U("8BF7,5148,4FDD,5B58,5F53,524D,0058,004C,0053,004D,6587,4EF6,3002"), vbExclamation
        Exit Sub
    End If

    Application.Calculation = xlCalculationAutomatic
    RunFullRecalculation
    WaitForCalculationComplete
    Application.Calculation = oldCalculation

    Set reportItems = GetConfiguredReportSheets(ThisWorkbook)

    If reportItems.Count = 0 Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "NO_NUMBERED_REPORTS", "No configured visible report has a usable report number."
        MsgBox U("5F53,524D,5DE5,4F5C,7C3F,4E2D,6CA1,6709,627E,5230,5E26,62A5,544A,7F16,53F7,7684,62A5,544A,5DE5,4F5C,8868,3002,8BF7,5148,786E,8BA4,201C,81EA,52A8,5316,8BBE,7F6E,201D,4E2D,5DF2,914D,7F6E,62A5,544A,7F16,53F7,5F15,7528,3002"), _
               vbExclamation, U("751F,6210,5355,4EFD,62A5,544A")
        Exit Sub
    End If

    For i = 1 To reportItems.Count
        reportItem = reportItems(i)
        promptText = promptText & CStr(i) & ". " & CStr(reportItem(0)) & _
                     "  [" & CStr(reportItem(1)) & "]" & vbCrLf
    Next i

    ' Application.InputBox accepts only a 255-character Prompt. Once the
    ' report list became long enough, it returned Error 2015 and the old code
    ' exited silently. VBA.InputBox supports the complete numbered list.
    Do
        answer = VBA.InputBox( _
            Prompt:=U("8BF7,8F93,5165,8981,751F,6210,7684,62A5,544A,5E8F,53F7,FF1A") & vbCrLf & vbCrLf & promptText, _
            Title:=U("751F,6210,5355,4EFD,62A5,544A"))

        If Trim$(CStr(answer)) = vbNullString Then
            modReportPackage.MarkReportPackageCancelled packageResult, _
                "The user cancelled report selection."
            Exit Sub
        End If

        selectedIndex = 0
        If IsNumeric(answer) Then
            If CDbl(answer) = Fix(CDbl(answer)) Then
                If CDbl(answer) >= 1 And CDbl(answer) <= reportItems.Count Then
                    selectedIndex = CLng(answer)
                End If
            End If
        End If

        If selectedIndex = 0 Then
            MsgBox U("5E8F,53F7,65E0,6548,FF0C,8BF7,8F93,5165,4E0A,9762,5217,8868,4E2D,5DF2,5217,51FA,7684,5E8F,53F7,3002"), _
                   vbExclamation, U("751F,6210,5355,4EFD,62A5,544A")
        End If
    Loop While selectedIndex = 0

    reportItem = reportItems(selectedIndex)
    reportSheetName = CStr(reportItem(0))
    reportNumber = CStr(reportItem(1))
    reportNumberReference = CStr(reportItem(2))

    pdfOutputFolder = PickFolder(U("8BF7,9009,62E9,8BE5,62A5,544A,7684,0020,0050,0044,0046,0020,8F93,51FA,6587,4EF6,5939"))
    If pdfOutputFolder = vbNullString Then
        modReportPackage.MarkReportPackageCancelled packageResult, _
            "The user cancelled PDF output folder selection."
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = U("6B63,5728,6821,5BF9,62A5,544A,5E76,51C6,5907,751F,6210,0050,0044,0046,2026,2026")

    RunFullRecalculation
    WaitForCalculationComplete

    If WorksheetExists(ThisWorkbook, LinkMapSheetName()) Then
        If Not ValidateNoResidualReplacedLinks( _
            ThisWorkbook, linkResidualLog) Then

            modReportPackage.MarkReportPackageBlocked packageResult, _
                "RESIDUAL_EXTERNAL_LINK", BuildLogPreview(linkResidualLog)
            Err.Raise vbObjectError + 1822, , _
                U("5355,4EFD,62A5,544A,751F,6210,524D,68C0,53D1,73B0,65E7,94FE,63A5,6B8B,7559,FF0C,5DF2,505C,6B62,751F,6210,3002") & vbCrLf & _
                BuildLogPreview(linkResidualLog)
        End If
    End If

    formulaIssueCount = RunPreExportValidation(ThisWorkbook, validationLog)

    If Trim$(validationLog) <> vbNullString Or formulaIssueCount > 0 Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "PRE_EXPORT_VALIDATION", BuildLogPreview(validationLog)
        Err.Raise vbObjectError + 1806, , _
            U("62A5,544A,5B58,5728,5FC5,586B,9879,6216,516C,5F0F,9519,8BEF,FF0C,5DF2,505C,6B62,751F,6210,FF1A") & _
            vbCrLf & BuildLogPreview(validationLog)
    End If

    reportNumber = ResolveReportNumber( _
        ThisWorkbook, reportSheetName, reportNumberReference)

    If reportNumber = vbNullString Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "REPORT_NUMBER_MISSING", "The selected report number could not be resolved."
        Err.Raise vbObjectError + 1807, , _
            U("91CD,65B0,8BA1,7B97,540E,672A,6CD5,89E3,6790,62A5,544A,7F16,53F7,FF1A") & reportSheetName
    End If

    Application.Calculation = xlCalculationManual
    RunReportProofreadingIfRequired ThisWorkbook, proofLog, proofIssueCount, reportSheetName
    Application.Calculation = xlCalculationAutomatic
    proofErrorCount = CountProofreadingErrors(ThisWorkbook)
    proofMileageIssueCount = CountMileageProofreadingIssues(ThisWorkbook)

    If proofErrorCount > 0 Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "REPORT_PROOFREADING", CStr(proofErrorCount) & " blocking proofreading issue(s)."
        Err.Raise vbObjectError + 1808, , _
            U("7B2C,4E8C,6B21,81EA,68C0,53D1,73B0") & " " & CStr(proofErrorCount) & _
            U("0020,9879,963B,65AD,9519,8BEF,3002,65E5,671F,51B2,7A81,3001,65E5,671F,91CC,7A0B,7269,7406,903B,8F91,9519,8BEF,53CA,5176,4ED6,975E,91CC,7A0B,9519,8BEF,5FC5,987B,5B8C,5168,89E3,51B3,540E,624D,53EF,751F,6210,62A5,544A,3002")
    End If

    If proofIssueCount > 0 Then
        Application.ScreenUpdating = True
        If Not ConfirmNonBlockingProofIssues( _
            proofIssueCount, proofMileageIssueCount, _
            U("751F,6210,5355,4EFD,62A5,544A")) Then

            modReportPackage.MarkReportPackageCancelled packageResult, _
                "The user declined to continue after non-blocking proofreading warnings."
            Application.StatusBar = False
            Application.ScreenUpdating = oldScreenUpdating
            Application.DisplayAlerts = oldDisplayAlerts
            Application.Calculation = oldCalculation
            modOfficeSafety.RestoreExcelState officeState

            If WorksheetExists(ThisWorkbook, PROOF_SHEET) Then
                ThisWorkbook.Worksheets(PROOF_SHEET).Activate
            End If
            Exit Sub
        End If
        Application.ScreenUpdating = False
    End If

    cleanReportNumber = CleanFileName(reportNumber)
    If cleanReportNumber = vbNullString Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "INVALID_REPORT_NUMBER", "The report number cannot form a valid PDF file name."
        Err.Raise vbObjectError + 1812, , _
            U("62A5,544A,7F16,53F7,65E0,6CD5,8F6C,6362,4E3A,6709,6548,0050,0044,0046,6587,4EF6,540D,FF1A") & reportNumber
    End If

    pdfPath = CombinePath(pdfOutputFolder, cleanReportNumber & ".pdf")

    SaveWorkbookOrRaise ThisWorkbook

    Application.StatusBar = U("6B63,5728,5BFC,51FA,6240,9009,62A5,544A,0020,0050,0044,0046,2026,2026")

    ' locale-safe
    ExportOneNumberedReportPdf ThisWorkbook, reportSheetName, pdfPath

    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.DisplayAlerts = oldDisplayAlerts
    Application.Calculation = oldCalculation
    modOfficeSafety.RestoreExcelState officeState

    modReportPackage.RecordReportPackageArtifact packageResult, _
        "PDF", pdfPath, "GENERATED"
    modReportPackage.MarkReportPackageCompleted packageResult, _
        "PDFCount=1; PDFPath=" & pdfPath

    MsgBox U("5355,4EFD,62A5,544A,751F,6210,5B8C,6210,3002") & vbCrLf & vbCrLf & _
           U("62A5,544A,5DE5,4F5C,8868,FF1A") & reportSheetName & vbCrLf & _
           U("62A5,544A,7F16,53F7,FF1A") & reportNumber & vbCrLf & _
           U("0050,0044,0046,0020,6587,4EF6,FF1A") & vbCrLf & pdfPath, _
           vbInformation, U("751F,6210,5355,4EFD,62A5,544A")
    Exit Sub

ErrorHandler:
    failureNumber = Err.Number
    failureText = Err.Description

    modReportPackage.MarkReportPackageFailed packageResult, _
        "SINGLE_EXECUTION_FAILURE", CStr(failureNumber) & " - " & failureText

    On Error Resume Next
    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.DisplayAlerts = oldDisplayAlerts
    Application.Calculation = oldCalculation
    If Not officeState Is Nothing Then modOfficeSafety.RestoreExcelState officeState
    On Error GoTo 0

    MsgBox U("5355,4EFD,62A5,544A,751F,6210,5931,8D25,FF1A") & vbCrLf & _
           failureNumber & " - " & failureText, _
           vbCritical, U("751F,6210,5355,4EFD,62A5,544A")
End Sub

'--------------------------------------------------------------------
' Legacy full workflow: creates copies, reapplies links/photos, and exports.
'--------------------------------------------------------------------
Public Sub GenerateEmissionReportCustomLinks()

    Dim packageResult As Object

    Set packageResult = modReportPackage.ExecuteReportPackage( _
        ThisWorkbook, "CUSTOM_LINKS")
End Sub

Public Sub ExecuteCustomLinksReportPackageCore(ByVal packageResult As Object)

    Dim wbTemplate As Workbook
    Dim wbReport As Workbook
    Dim outputFolder As String
    Dim tempWorkingPath As String
    Dim finalWorkingPath As String
    Dim archivePath As String
    Dim reportBaseName As String
    Dim importLog As String
    Dim issueLog As String
    Dim photoLog As String
    Dim validationLog As String
    Dim photoValidationLog As String
    Dim formulaIssueCount As Long
    Dim proofIssueCount As Long
    Dim proofErrorCount As Long
    Dim coreValidationLog As String
    Dim proofLog As String
    Dim refreshLog As String
    Dim residualLinkLog As String
    Dim pdfCount As Long
    Dim pdfExportLog As String

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim appStateChanged As Boolean
    Dim finalWorkingCreated As Boolean
    Dim archiveCreated As Boolean
    Dim officeState As Object
    Dim capturedCredentials As Variant
    Dim templateWasSaved As Boolean
    Dim credentialCleanupChanges As Boolean
    Dim credentialScrubPending As Boolean

    On Error GoTo ErrorHandler

    Set wbTemplate = ThisWorkbook

    If wbTemplate.Path = vbNullString Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "WORKBOOK_NOT_SAVED", "The workbook must be saved before report package output."
        MsgBox U("8BF7,5148,5C06,6A21,677F,4FDD,5B58,4E3A,002E,0078,006C,0073,006D,6587,4EF6,3002"), vbExclamation
        Exit Sub
    End If

    If LCase$(Right$(wbTemplate.Name, 5)) <> ".xlsm" And _
       LCase$(Right$(wbTemplate.Name, 5)) <> ".xlsb" Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "UNSUPPORTED_WORKBOOK_FORMAT", "Custom-link package requires XLSM or XLSB."
        MsgBox U("8BF7,5148,53E6,5B58,4E3A,0045,0078,0063,0065,006C,542F,7528,5B8F,7684,5DE5,4F5C,7C3F,FF08,002A,002E,0078,006C,0073,006D,FF09,3002"), vbExclamation
        Exit Sub
    End If

    If Not WorksheetExists(wbTemplate, SETTINGS_SHEET) Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "WORKFLOW_NOT_INITIALIZED", "Automation settings are required before custom-link output."
        InitializeAndScanExternalLinks
        Exit Sub
    End If

    If Not WorksheetExists(wbTemplate, LinkMapSheetName()) Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "LINK_MAPPING_NOT_INITIALIZED", "External link mappings must be initialized."
        RefreshAllExternalLinks
        MsgBox U("5DF2,8BFB,53D6,5168,90E8,5916,90E8,94FE,63A5,3002,8BF7,5148,5728,201C,94FE,63A5,66FF,6362,8BBE,7F6E,201D,4E2D,914D,7F6E,65B0,6E90,FF0C,518D,91CD,65B0,8FD0,884C,672C,5B8F,3002"), _
               vbInformation
        Exit Sub
    End If

    SynchronizeCompletedLinkMappingsWithWorkbook wbTemplate

    If Not LinkInventoryMatchesWorkbook(wbTemplate, validationLog) Then
        If MsgBox( _
            U("5F53,524D,5DE5,4F5C,7C3F,4E2D,7684,5916,90E8,94FE,63A5,4E0E,8BBE,7F6E,8868,4E0D,4E00,81F4,FF1A") & vbCrLf & _
            validationLog & vbCrLf & vbCrLf & _
            U("662F,5426,73B0,5728,91CD,65B0,626B,63CF,94FE,63A5,FF1F"), _
            vbQuestion + vbYesNo) = vbYes Then

            RefreshAllExternalLinks
        End If
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "LINK_INVENTORY_MISMATCH", validationLog
        Exit Sub
    End If

    If Not ValidateAllLinkMappings(wbTemplate, validationLog) Then
        modReportPackage.MarkReportPackageBlocked packageResult, _
            "LINK_MAPPING_INVALID", validationLog
        MsgBox U("94FE,63A5,66FF,6362,8BBE,7F6E,5C1A,672A,5B8C,6210,FF1A") & vbCrLf & vbCrLf & validationLog, _
               vbCritical, U("94FE,63A5,8BBE,7F6E")
        wbTemplate.Worksheets(LinkMapSheetName()).Activate
        Exit Sub
    End If

    ' Photos are optional. Only validate rows where a photo file was selected.
    If WorksheetExists(wbTemplate, PhotoMapSheetName()) Then
        If Not ValidateAllPhotoMappings(wbTemplate, photoValidationLog) Then
            If MsgBox(U("7167,7247,8BBE,7F6E,5B58,5728,672A,5B8C,6210,9879,76EE,FF1A" ) & vbCrLf & vbCrLf & photoValidationLog & vbCrLf & vbCrLf & _
                U("662F,5426,4ECD,7EE7,7EED,751F,6210,62A5,544A,FF1F"), vbQuestion + vbYesNo) = vbNo Then
                modReportPackage.MarkReportPackageCancelled packageResult, _
                    "The user declined to continue after photo validation warnings."
                wbTemplate.Worksheets(PhotoMapSheetName()).Activate
                Exit Sub
            End If
            AppendLog issueLog, photoValidationLog
        End If
    End If

    outputFolder = PickFolder(U("8BF7,9009,62E9,62A5,544A,8F93,51FA,6587,4EF6,5939"))
    If outputFolder = vbNullString Then
        modReportPackage.MarkReportPackageCancelled packageResult, _
            "The user cancelled output folder selection."
        Exit Sub
    End If

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    Set officeState = modOfficeSafety.CaptureExcelState()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = U("6B63,5728,521B,5EFA,62A5,544A,5DE5,4F5C,526F,672C,2026,2026")
    appStateChanged = True

    tempWorkingPath = BuildUniqueTemporaryPath( _
        outputFolder, U("007E,81EA,5B9A,4E49,94FE,63A5,62A5,544A,005F"), ".xlsm")

    ' 同上：先清后复制，临时副本从生成那一刻起就不带凭据
    templateWasSaved = wbTemplate.Saved
    capturedCredentials = CaptureQueryCredentialCells(wbTemplate)
    credentialCleanupChanges = QueryCredentialCleanupChangesWorkbook( _
        wbTemplate, capturedCredentials)
    credentialScrubPending = True
    ScrubQueryCredentialCells wbTemplate
    SaveWorkbookCopyOrRaise wbTemplate, tempWorkingPath
    RestoreQueryCredentialCellsAndSavedState wbTemplate, capturedCredentials, _
        templateWasSaved, credentialCleanupChanges
    credentialScrubPending = False

    Set wbReport = modOfficeSafety.OpenWorkbookSafely( _
        tempWorkingPath, 0, False, True, False, False)

    ' 同上：副本已经干净，这一层是兜底
    ScrubQueryCredentialCells wbReport
    VerifyNoQueryCredentialCells wbReport

    ' 报告包日志归属：副本建立后，产物登记与终态同时写入模板和副本，
    ' 交付出去的工作版才带完整批次记录；副本关闭前解除登记
    modReportPackage.AttachReportPackageDeliveryWorkbook packageResult, wbReport

    Application.StatusBar = U("6B63,5728,6309,7528,6237,8BBE,7F6E,66FF,6362,5168,90E8,5916,90E8,94FE,63A5,2026,2026")
    ApplyConfiguredLinkMappings wbReport, importLog, issueLog

    Application.StatusBar = U("6B63,5728,5237,65B0,5916,90E8,94FE,63A5,5E76,5B8C,6574,8BA1,7B97,62A5,544A,2026,2026")
    RefreshConfiguredLinksAndRecalculate wbReport, refreshLog
    AppendLog issueLog, refreshLog

    Application.StatusBar = U("6B63,5728,68C0,67E5,65E7,94FE,63A5,6B8B,7559,2026,2026")
    If Not ValidateNoResidualReplacedLinks(wbReport, residualLinkLog) Then
        AppendLog issueLog, residualLinkLog
        Err.Raise vbObjectError + 1820, , _
            U("4E34,65F6,62A5,544A,5DE5,4F5C,7C3F,4ECD,5B58,5728,65E7,94FE,63A5,6B8B,7559,FF0C,5DF2,505C,6B62,540E,7EED,751F,6210,3002") & vbCrLf & _
            BuildLogPreview(residualLinkLog)
    End If
    AppendLog importLog, residualLinkLog
    RebaseValidatedLinkMappings wbReport
    MarkReportContentChanged wbReport, Nothing

    Application.StatusBar = U("6B63,5728,68C0,67E5,516C,5F0F,548C,6838,5FC3,6570,636E,2026,2026")
    PrepareRecordFormForOutput wbReport, coreValidationLog
    CheckCoreParameters wbReport, coreValidationLog
    AppendLog issueLog, coreValidationLog
    formulaIssueCount = CheckFormulaErrors(wbReport, issueLog)

    If Trim$(coreValidationLog) <> vbNullString Or formulaIssueCount > 0 Then
        Err.Raise vbObjectError + 1809, , _
            U("62A5,544A,5B58,5728,5FC5,586B,9879,6216,516C,5F0F,9519,8BEF,FF0C,5DF2,505C,6B62,751F,6210,FF1A") & _
            vbCrLf & BuildLogPreview(issueLog)
    End If

    Application.StatusBar = U("6B63,5728,6309,5404,62A5,544A,8BBE,7F6E,63D2,5165,8F66,8F86,7167,7247,2026,2026")
    InsertConfiguredVehiclePhotos wbReport, photoLog
    AppendLog issueLog, photoLog

    Application.StatusBar = U("6B63,5728,6821,5BF9,6709,62A5,544A,7F16,53F7,9879,76EE,2026,2026")
    RunReportProofreadingIfRequired wbReport, proofLog, proofIssueCount
    AppendLog issueLog, proofLog
    proofErrorCount = CountProofreadingErrors(wbReport)

    If proofErrorCount > 0 Then
        Err.Raise vbObjectError + 1810, , _
            U("62A5,544A,6821,5BF9,53D1,73B0") & " " & CStr(proofErrorCount) & _
            U("0020,9879,9519,8BEF,FF0C,5FC5,987B,4FEE,540E,518D,751F,6210,3002")
    End If

    WriteCustomLinkCheckSheet wbReport, importLog, issueLog

    reportBaseName = BuildDefaultReportName(wbReport)

    Application.ScreenUpdating = True
    reportBaseName = InputBox( _
        Prompt:=U("8BF7,8F93,5165,62A5,544A,6587,4EF6,540D,FF08,65E0,9700,6269,5C55,540D,FF09,FF1A"), _
        Title:=U("62A5,544A,6587,4EF6,540D"), _
        Default:=reportBaseName)
    Application.ScreenUpdating = False

    reportBaseName = CleanFileName(Trim$(reportBaseName))
    If reportBaseName = vbNullString Then GoTo UserCancelled

    finalWorkingPath = CombinePath(outputFolder, reportBaseName & U("005F,5DE5,4F5C,7248,002E,0078,006C,0073,006D"))
    archivePath = CombinePath(outputFolder, reportBaseName & U("005F,5F52,6863,7248,002E,0078,006C,0073,0078"))
    If Not ConfirmOverwrite(finalWorkingPath, archivePath) Then
        GoTo UserCancelled
    End If

    If Trim$(issueLog) <> vbNullString Then
        Application.ScreenUpdating = True

        If MsgBox( _
            U("81EA,52A8,68C0,67E5,53D1,73B0,5F02,5E38,6216,5F85,786E,8BA4,9879,76EE,FF0C,8BE6,60C5,5DF2,5199,5165,201C,81EA,52A8,5316,68C0,67E5,201D,3002") & vbCrLf & _
            U("662F,5426,4ECD,7136,7EE7,7EED,751F,6210,62A5,544A,FF1F"), _
            vbQuestion + vbYesNo, _
            U("68C0,67E5,7ED3,679C")) = vbNo Then

            Application.ScreenUpdating = False
            GoTo UserCancelled
        End If

        Application.ScreenUpdating = False
    End If

    Application.StatusBar = U("6B63,5728,4FDD,5B58,5DE5,4F5C,7248,62A5,544A,2026,2026")
    SaveWorkbookAsOrRaise wbReport, finalWorkingPath, _
        xlOpenXMLWorkbookMacroEnabled
    VerifyNonEmptyFile finalWorkingPath, U("5DE5,4F5C,7248")
    finalWorkingCreated = (Dir(finalWorkingPath) <> vbNullString)
    modReportPackage.RecordReportPackageArtifact packageResult, _
        "WORKING_WORKBOOK", finalWorkingPath, "VERIFIED"
    DeleteFileIfExists tempWorkingPath

    Application.StatusBar = U("6B63,5728,751F,6210,65E0,94FE,63A5,5F52,6863,7248,2026,2026")
    CreateArchiveWithoutLinks wbReport, archivePath
    archiveCreated = (Dir(archivePath) <> vbNullString)
    modReportPackage.RecordReportPackageArtifact packageResult, _
        "ARCHIVE", archivePath, "VERIFIED"

    Application.StatusBar = U("6B63,5728,6309,62A5,544A,7F16,53F7,5BFC,51FA,0050,0044,0046,2026,2026")
    pdfCount = ExportReportsByReportNumber(wbReport, outputFolder, pdfExportLog)
    AppendLog issueLog, pdfExportLog
    If IsZeroPdfOutputUnexpected(wbReport, pdfCount) Then
        Err.Raise vbObjectError + 1803, , _
            U("672A,751F,6210,4EFB,4F55,0050,0044,0046,3002") & vbCrLf & _
            BuildLogPreview(pdfExportLog)
    End If
    modReportPackage.RecordReportPackageArtifact packageResult, _
        "PDF_FOLDER", outputFolder, "GENERATED"

    RestoreApplicationState oldCalculation, oldScreenUpdating, _
        oldEnableEvents, oldDisplayAlerts
    modOfficeSafety.RestoreExcelState officeState
    appStateChanged = False

    wbReport.Activate

    modReportPackage.MarkReportPackageCompleted packageResult, _
        "PDFCount=" & CStr(pdfCount) & "; Working=" & finalWorkingPath & _
        "; Archive=" & archivePath

    ' 终态已写入工作版副本，再保存一次，交付的工作版才带完整批次记录
    PersistDeliveryWorkbookLog wbReport
    modReportPackage.DetachReportPackageDeliveryWorkbook packageResult

    MsgBox U("62A5,544A,751F,6210,5B8C,6210,3002") & vbCrLf & vbCrLf & _
           U("5DE5,4F5C,7248,FF1A") & vbCrLf & finalWorkingPath & vbCrLf & vbCrLf & _
           U("65E0,94FE,63A5,5F52,6863,7248,FF1A") & vbCrLf & archivePath & vbCrLf & vbCrLf & _
           U("0050,0044,0046,6587,4EF6,5939,FF1A") & vbCrLf & wbTemplate.Path & vbCrLf & _
           U("5DF2,751F,6210,0050,0044,0046,6570,91CF,FF1A") & CStr(pdfCount) & vbCrLf & vbCrLf & _
           U("5B9E,9645,5BFC,51FA,65E5,5FD7,FF1A") & vbCrLf & BuildLogPreview(pdfExportLog), _
           vbInformation, U("5B8C,6210")
    Exit Sub

UserCancelled:
    On Error Resume Next
    ' 同上：取消或出错都可能落在清掉与写回之间，这里补一次写回
    If credentialScrubPending Then
        RestoreQueryCredentialCellsAndSavedState wbTemplate, capturedCredentials, _
            templateWasSaved, credentialCleanupChanges
    End If
    modReportPackage.DetachReportPackageDeliveryWorkbook packageResult
    If Not wbReport Is Nothing Then wbReport.Close SaveChanges:=False
    DeleteFileIfExists tempWorkingPath

    If appStateChanged Then
        RestoreApplicationState oldCalculation, oldScreenUpdating, _
            oldEnableEvents, oldDisplayAlerts
    End If
    If Not officeState Is Nothing Then modOfficeSafety.RestoreExcelState officeState
    On Error GoTo 0

    modReportPackage.MarkReportPackageCancelled packageResult, _
        "The user cancelled custom-link report package generation."

    MsgBox U("64CD,4F5C,5DF2,53D6,6D88,FF0C,539F,59CB,6A21,677F,672A,88AB,4FEE,6539,3002"), vbInformation
    Exit Sub

ErrorHandler:
    Dim errorText As String

    errorText = U("62A5,544A,751F,6210,5931,8D25,FF1A") & vbCrLf & Err.Number & " - " & Err.Description

    On Error Resume Next
    ' 同上：取消或出错都可能落在清掉与写回之间，这里补一次写回
    If credentialScrubPending Then
        RestoreQueryCredentialCellsAndSavedState wbTemplate, capturedCredentials, _
            templateWasSaved, credentialCleanupChanges
    End If
    ' 工作版已生成时，失败终态先写进工作版并保存，交付的工作版才带完整批次失败记录；
    ' 副本关闭前解除交付登记，避免向已关闭的工作簿写日志
    If finalWorkingCreated And Not wbReport Is Nothing Then
        modReportPackage.MarkReportPackageFailed packageResult, _
            "CUSTOM_LINK_EXECUTION_FAILURE", errorText
        PersistDeliveryWorkbookLogQuietly wbReport
    End If
    modReportPackage.DetachReportPackageDeliveryWorkbook packageResult
    If Not wbReport Is Nothing Then wbReport.Close SaveChanges:=False
    DeleteFileIfExists tempWorkingPath

    If appStateChanged Then
        RestoreApplicationState oldCalculation, oldScreenUpdating, _
            oldEnableEvents, oldDisplayAlerts
    End If
    If Not officeState Is Nothing Then modOfficeSafety.RestoreExcelState officeState
    On Error GoTo 0

    modReportPackage.MarkReportPackageFailed packageResult, _
        "CUSTOM_LINK_EXECUTION_FAILURE", errorText

    MsgBox errorText, vbCritical, U("81EA,5B9A,4E49,94FE,63A5,62A5,544A")
End Sub

'--------------------------------------------------------------------
' locale-safe
' locale-safe
'--------------------------------------------------------------------
Private Function ValidateAllLinkMappings( _
    ByVal wb As Workbook, _
    ByRef validationLog As String) As Boolean

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim actionText As String
    Dim oldSource As String
    Dim newSource As String

    validationLog = vbNullString

    If Not WorksheetExists(wb, LinkMapSheetName()) Then
        validationLog = U("7F3A,5C11,201C,94FE,63A5,66FF,6362,8BBE,7F6E,201D,5DE5,4F5C,8868,3002")
        Exit Function
    End If

    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    If lastRow < FirstLinkMapRow() Then
        validationLog = U("8BBE,7F6E,8868,4E2D,6CA1,6709,94FE,63A5,8BB0,5F55,3002")
        Exit Function
    End If

    For rowIndex = FirstLinkMapRow() To lastRow
        oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))

        If oldSource <> vbNullString Then
            actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
            newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
            RestoreCompletedLinkMappingAsKeep ws, rowIndex, actionText, oldSource, newSource

            If actionText <> U("66FF,6362") And actionText <> U("4FDD,7559") Then
                AppendLog validationLog, _
                    U("7B2C") & rowIndex & U("884C,5904,7406,65B9,5F0F,65E0,6548,FF0C,5E94,4E3A,201C,66FF,6362,201D,6216,201C,4FDD,7559,201D,3002")
            ElseIf actionText = U("66FF,6362") Then
                If newSource = vbNullString Then
                    AppendLog validationLog, _
                        U("7B2C") & rowIndex & U("884C,5C1A,672A,9009,62E9,65B0,6E90,FF1A") & _
                        LinkSourceFileName(oldSource)
                ElseIf Not FilePathExists(newSource) Then
                    AppendLog validationLog, _
                        U("7B2C") & rowIndex & U("884C,65B0,6E90,6587,4EF6,4E0D,5B58,5728,FF1A") & newSource
                End If
            End If

            If actionText = U("66FF,6362") And newSource <> vbNullString Then
                SetLinkMapHyperlinkCell ws, rowIndex, newSource
            ElseIf actionText = U("66FF,6362") Then
                ClearLinkMapHyperlinkCell ws, rowIndex
            ElseIf actionText = U("4FDD,7559") Then
                If IsCompletedLinkMappingSource(oldSource, newSource) Then
                    SetLinkMapHyperlinkCell ws, rowIndex, newSource
                Else
                    ws.Cells(rowIndex, "F").ClearContents
                    ClearLinkMapHyperlinkCell ws, rowIndex
                End If
            End If
            ws.Cells(rowIndex, "J").Value = ValidateMappingRowText(actionText, newSource)
        End If
    Next rowIndex

    ValidateAllLinkMappings = (validationLog = vbNullString)
End Function

Private Function ValidateMappingRowText( _
    ByVal actionText As String, _
    ByVal newSource As String) As String

    If actionText = U("4FDD,7559") Then
        ValidateMappingRowText = U("4FDD,7559,65E7,6E90")
    ElseIf actionText <> U("66FF,6362") Then
        ValidateMappingRowText = U("5904,7406,65B9,5F0F,65E0,6548")
    ElseIf Trim$(newSource) = vbNullString Then
        ValidateMappingRowText = U("5F85,9009,62E9,65B0,6E90")
    ElseIf FilePathExists(newSource) Then
        ValidateMappingRowText = U("6587,4EF6,5B58,5728")
    Else
        ValidateMappingRowText = U("65B0,6E90,4E0D,5B58,5728")
    End If
End Function

'--------------------------------------------------------------------
' locale-safe
' locale-safe
'--------------------------------------------------------------------
Private Sub ApplyConfiguredLinkMappings( _
    ByVal wb As Workbook, _
    ByRef importLog As String, _
    ByRef issueLog As String)

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim mappingRows As Collection
    Dim mapItem As Variant
    Dim linkType As String
    Dim oldSource As String
    Dim newSource As String
    Dim actionText As String
    Dim currentSource As String
    Dim excelLinkType As XlLinkType
    Dim changeDetail As String

    Set mappingRows = New Collection
    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        linkType = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
        oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))
        actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))
        newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))

        If oldSource <> vbNullString Then
            mappingRows.Add Array(rowIndex, linkType, oldSource, actionText, newSource)
        End If
    Next rowIndex

    For Each mapItem In mappingRows
        rowIndex = CLng(mapItem(0))
        linkType = CStr(mapItem(1))
        oldSource = CStr(mapItem(2))
        actionText = CStr(mapItem(3))
        newSource = CStr(mapItem(4))

        If linkType = U("004F,004C,0045,94FE,63A5") Then
            excelLinkType = xlLinkTypeOLELinks
        Else
            excelLinkType = xlLinkTypeExcelLinks
        End If

        If actionText = U("4FDD,7559") Then
            ws.Cells(rowIndex, "J").Value = U("5DF2,4FDD,7559,65E7,6E90")
            AppendLog importLog, U("4FDD,7559,FF1A") & oldSource
        ElseIf actionText = U("66FF,6362") Then
            currentSource = ResolveCurrentLinkSource(wb, oldSource, excelLinkType)

            If currentSource = vbNullString And _
               excelLinkType = xlLinkTypeExcelLinks Then

                currentSource = oldSource
            End If

            If currentSource = vbNullString Then
                ws.Cells(rowIndex, "J").Value = U("672A,627E,5230,65E7,6E90")
                AppendLog issueLog, U("672A,627E,5230,5F85,66FF,6362,7684,65E7,94FE,63A5,FF1A") & oldSource
            Else
                On Error GoTo ReplaceError
                changeDetail = vbNullString

                If Not TryChangeWorkbookLink( _
                    wb, currentSource, newSource, excelLinkType, changeDetail) Then

                    Err.Raise vbObjectError + 1714, , changeDetail
                End If

                ws.Cells(rowIndex, "J").Value = U("66FF,6362,6210,529F")
                AppendLog importLog, _
                    U("66FF,6362,6210,529F,FF1A") & vbCrLf & _
                    U("0020,0020,65E7,6E90,003D") & currentSource & vbCrLf & _
                    U("0020,0020,65B0,6E90,003D") & newSource

                If changeDetail <> vbNullString Then
                    AppendLog importLog, _
                        U("0020,0020,56DE,9000,65E5,5FD7,003D") & changeDetail
                End If
            End If
        End If

NextMapping:
        Err.Clear
        On Error GoTo 0
    Next mapItem

    Exit Sub

ReplaceError:
    ws.Cells(rowIndex, "J").Value = U("66FF,6362,5931,8D25")
    AppendLog issueLog, _
        U("94FE,63A5,66FF,6362,5931,8D25,FF1A") & oldSource & U("0020,2192,0020") & newSource & _
        U("FF1B,539F,56E0,FF1A") & Err.Description
    Resume NextMapping
End Sub


Private Function ValidateNoResidualReplacedLinks( _
    ByVal wb As Workbook, _
    ByRef validationLog As String) As Boolean

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim actionText As String
    Dim linkTypeText As String
    Dim oldSource As String
    Dim newSource As String
    Dim excelLinkType As XlLinkType
    Dim residualCount As Long
    Dim residualLocations As String
    Dim replacementCount As Long
    Dim totalResidualCount As Long
    Dim missingNewSourceCount As Long
    Dim currentNewSource As String

    validationLog = vbNullString

    If Not WorksheetExists(wb, LinkMapSheetName()) Then
        AppendLog validationLog, U("65E7,94FE,63A5,6B8B,7559,68C0,67E5,5931,8D25,FF1A,7F3A,5C11,201C,94FE,63A5,66FF,6362,8BBE,7F6E,201D,5DE5,4F5C,8868,3002")
        Exit Function
    End If

    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        actionText = Trim$(CStr(ws.Cells(rowIndex, "E").Value))

        If actionText = U("66FF,6362") Then
            replacementCount = replacementCount + 1
            linkTypeText = Trim$(CStr(ws.Cells(rowIndex, "B").Value))
            oldSource = Trim$(CStr(ws.Cells(rowIndex, "C").Value))
            newSource = Trim$(CStr(ws.Cells(rowIndex, "F").Value))
            excelLinkType = LinkTypeFromMappingText(linkTypeText)

            residualLocations = vbNullString
            residualCount = CountResidualOldLinkReferences( _
                wb, oldSource, newSource, excelLinkType, residualLocations)
            currentNewSource = ExactCurrentLinkSource(wb, newSource, excelLinkType)

            If residualCount > 0 Then
                totalResidualCount = totalResidualCount + residualCount
                ws.Cells(rowIndex, "J").Value = _
                    U("65E7,94FE,63A5,6B8B,7559,FF1A") & CStr(residualCount) & U("5904")
                AppendLog validationLog, _
                    U("65E7,6E90,4ECD,6709,6B8B,7559,FF1A") & oldSource & vbCrLf & _
                    U("6B8B,7559,6570,91CF,FF1A") & CStr(residualCount) & vbCrLf & _
                    U("4E3B,8981,4F4D,7F6E,FF1A") & residualLocations
            ElseIf currentNewSource = vbNullString And _
                   Not (excelLinkType = xlLinkTypeExcelLinks And _
                        WorkbookContainsExcelFormulaSource(wb, newSource)) Then
                missingNewSourceCount = missingNewSourceCount + 1
                ws.Cells(rowIndex, "J").Value = U("66FF,6362,672A,786E,8BA4,FF1A,65B0,6E90,672A,751F,6548")
                AppendLog validationLog, _
                    U("914D,7F6E,7684,65B0,6E90,672A,5728,5DE5,4F5C,7C3F,5F53,524D,94FE,63A5,4E2D,51FA,73B0,FF1A") & newSource
            Else
                ws.Cells(rowIndex, "J").Value = U("66FF,6362,6210,529F,FF0C,65E7,94FE,63A5,6B8B,7559,003D,0030,FF0C,65B0,6E90,5DF2,786E,8BA4")
            End If
        End If
    Next rowIndex

    If replacementCount = 0 Then
        AppendLog validationLog, U("65E7,94FE,63A5,6B8B,7559,68C0,67E5,FF1A,672C,6B21,6CA1,6709,8BBE,7F6E,4E3A,201C,66FF,6362,201D,7684,94FE,63A5,3002")
        ValidateNoResidualReplacedLinks = True
    ElseIf totalResidualCount = 0 And missingNewSourceCount = 0 Then
        AppendLog validationLog, _
            U("65E7,94FE,63A5,6B8B,7559,68C0,67E5,901A,8FC7,FF1A") & CStr(replacementCount) & _
            U("6761,66FF,6362,6620,5C04,7684,65E7,6E90,6B8B,7559,5747,4E3A,0030,FF0C,4E14,65B0,6E90,5DF2,786E,8BA4,3002")
        ValidateNoResidualReplacedLinks = True
    Else
        AppendLog validationLog, _
            U("65E7,94FE,63A5,6B8B,7559,68C0,67E5,672A,901A,8FC7,FF0C,6B8B,7559,603B,6570,FF1A") & CStr(totalResidualCount) & _
            U("FF0C,65B0,6E90,672A,751F,6548,6570,FF1A") & CStr(missingNewSourceCount)
    End If
End Function

Private Function CountResidualOldLinkReferences( _
    ByVal wb As Workbook, _
    ByVal oldSource As String, _
    ByVal newSource As String, _
    ByVal linkType As XlLinkType, _
    ByRef locationText As String) As Long

    Dim links As Variant
    Dim i As Long
    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim oneCell As Range
    Dim workbookName As Name
    Dim chartObject As Object
    Dim oneSeries As Object
    Dim oleObject As Object
    Dim sourceText As String
    Dim residualCount As Long
    Dim locationCount As Long

    locationText = vbNullString

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=linkType)
    On Error GoTo 0

    If Not IsEmpty(links) Then
        For i = LBound(links) To UBound(links)
            If ResidualSourceMatches( _
                CStr(links(i)), oldSource, newSource) Then

                residualCount = residualCount + 1
                AddResidualLocation locationText, locationCount, _
                    U("94FE,63A5,5E93,5B58,FF1A") & CStr(links(i))
            End If
        Next i
    End If

    If linkType = xlLinkTypeExcelLinks Then
        For Each ws In wb.Worksheets
            If StrComp(ws.Name, LinkMapSheetName(), vbTextCompare) <> 0 Then
                Set formulaCells = Nothing
                On Error Resume Next
                Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
                On Error GoTo 0

                If Not formulaCells Is Nothing Then
                    For Each oneCell In formulaCells.Cells
                        sourceText = vbNullString
                        On Error Resume Next
                        sourceText = CStr(oneCell.Formula)
                        On Error GoTo 0

                        If TextContainsResidualOldLink( _
                            sourceText, oldSource, newSource) Then

                            residualCount = residualCount + 1
                            AddResidualLocation locationText, locationCount, _
                                ws.Name & "!" & oneCell.Address(False, False)
                        End If
                    Next oneCell
                End If

                On Error Resume Next
                For Each chartObject In ws.ChartObjects
                    For Each oneSeries In chartObject.Chart.SeriesCollection
                        sourceText = CStr(oneSeries.Formula)
                        If TextContainsResidualOldLink( _
                            sourceText, oldSource, newSource) Then

                            residualCount = residualCount + 1
                            AddResidualLocation locationText, locationCount, _
                                ws.Name & U("0021,56FE,8868,FF1A") & chartObject.Name
                        End If
                    Next oneSeries
                Next chartObject
                On Error GoTo 0
            End If
        Next ws

        For Each workbookName In wb.Names
            sourceText = vbNullString
            On Error Resume Next
            sourceText = CStr(workbookName.RefersTo)
            On Error GoTo 0

            If TextContainsResidualOldLink( _
                sourceText, oldSource, newSource) Then

                residualCount = residualCount + 1
                AddResidualLocation locationText, locationCount, _
                    U("5B9A,4E49,540D,79F0,FF1A") & workbookName.Name
            End If
        Next workbookName
    ElseIf linkType = xlLinkTypeOLELinks Then
        For Each ws In wb.Worksheets
            On Error Resume Next
            For Each oleObject In ws.OLEObjects
                Err.Clear
                sourceText = CStr(CallByName( _
                    oleObject, "SourceName", VbGet))

                If Err.Number = 0 Then
                    If ResidualSourceMatches( _
                        sourceText, oldSource, newSource) Then

                        residualCount = residualCount + 1
                        AddResidualLocation locationText, locationCount, _
                            ws.Name & U("0021,004F,004C,0045,5BF9,8C61,FF1A") & oleObject.Name
                    End If
                End If
                Err.Clear
            Next oleObject
            On Error GoTo 0
        Next ws
    End If

    If residualCount > locationCount Then
        locationText = locationText & U("FF1B,53E6,6709") & _
            CStr(residualCount - locationCount) & U("5904")
    End If

    If locationText = vbNullString Then locationText = U("65E0")
    CountResidualOldLinkReferences = residualCount
End Function

Private Sub AddResidualLocation( _
    ByRef locationText As String, _
    ByRef locationCount As Long, _
    ByVal oneLocation As String)

    If locationCount >= 25 Then Exit Sub

    If locationText <> vbNullString Then locationText = locationText & U("FF1B")
    locationText = locationText & oneLocation
    locationCount = locationCount + 1
End Sub

Private Function ResidualSourceMatches( _
    ByVal candidateSource As String, _
    ByVal oldSource As String, _
    ByVal newSource As String) As Boolean

    Dim candidateNormalized As String
    Dim oldNormalized As String
    Dim newNormalized As String
    Dim oldFileName As String
    Dim newFileName As String

    candidateNormalized = NormalizeLinkText(Trim$(candidateSource))
    oldNormalized = NormalizeLinkText(Trim$(oldSource))
    newNormalized = NormalizeLinkText(Trim$(newSource))

    If oldNormalized = vbNullString Then Exit Function
    If StrComp(oldNormalized, newNormalized, vbTextCompare) = 0 Then Exit Function

    If StrComp(candidateNormalized, oldNormalized, vbTextCompare) = 0 Then
        ResidualSourceMatches = True
        Exit Function
    End If

    oldFileName = LCase$(LinkSourceFileName(oldSource))
    newFileName = LCase$(LinkSourceFileName(newSource))

    If oldFileName <> vbNullString And oldFileName <> newFileName Then
        ResidualSourceMatches = _
            (StrComp(LCase$(LinkSourceFileName(candidateSource)), _
                     oldFileName, vbTextCompare) = 0)
    End If
End Function

Private Function TextContainsResidualOldLink( _
    ByVal sourceText As String, _
    ByVal oldSource As String, _
    ByVal newSource As String) As Boolean

    Dim normalizedText As String
    Dim oldNormalized As String
    Dim newNormalized As String
    Dim oldFileName As String
    Dim newFileName As String
    Dim oldFolder As String
    Dim newFolder As String
    Dim oldBookToken As String
    Dim newBookToken As String
    Dim textWithoutNewSource As String

    If sourceText = vbNullString Then Exit Function

    normalizedText = NormalizeLinkText(Replace(sourceText, "'", vbNullString))
    oldNormalized = NormalizeLinkText(Trim$(oldSource))
    newNormalized = NormalizeLinkText(Trim$(newSource))

    If oldNormalized = vbNullString Then Exit Function
    If StrComp(oldNormalized, newNormalized, vbTextCompare) = 0 Then Exit Function

    textWithoutNewSource = normalizedText
    If newNormalized <> vbNullString Then
        textWithoutNewSource = Replace( _
            textWithoutNewSource, newNormalized, vbNullString, _
            1, -1, vbTextCompare)
    End If

    If InStr(1, textWithoutNewSource, oldNormalized, vbTextCompare) > 0 Then
        TextContainsResidualOldLink = True
        Exit Function
    End If

    oldFileName = LinkSourceFileName(oldSource)
    newFileName = LinkSourceFileName(newSource)
    oldFolder = GetLinkFolderPathSafe(oldSource)
    newFolder = GetLinkFolderPathSafe(newSource)

    If oldFolder <> vbNullString And oldFileName <> vbNullString Then
        oldBookToken = NormalizeLinkText( _
            RemoveTrailingSlash(oldFolder) & "\[" & oldFileName & "]")
        newBookToken = NormalizeLinkText( _
            RemoveTrailingSlash(newFolder) & "\[" & newFileName & "]")

        If StrComp(oldBookToken, newBookToken, vbTextCompare) <> 0 Then
            If InStr(1, normalizedText, oldBookToken, vbTextCompare) > 0 Then
                TextContainsResidualOldLink = True
                Exit Function
            End If
        End If
    End If

    If oldFileName <> vbNullString And _
       StrComp(oldFileName, newFileName, vbTextCompare) <> 0 Then

        If InStr(1, normalizedText, _
            LCase$("[" & oldFileName & "]"), vbTextCompare) > 0 Then

            TextContainsResidualOldLink = True
        End If
    End If
End Function

Private Function GetLinkFolderPathSafe(ByVal fullPath As String) As String

    Dim normalizedPath As String
    Dim separatorPosition As Long

    normalizedPath = Replace(fullPath, "/", "\")
    separatorPosition = InStrRev(normalizedPath, "\")

    If separatorPosition > 1 Then
        GetLinkFolderPathSafe = Left$(normalizedPath, separatorPosition - 1)
    End If
End Function

Private Function TryChangeWorkbookLink( _
    ByVal wb As Workbook, _
    ByVal currentSource As String, _
    ByVal newSource As String, _
    ByVal linkType As XlLinkType, _
    ByRef detailText As String) As Boolean

    Dim firstFailureNumber As Long
    Dim firstFailureDescription As String
    Dim replacedCount As Long

    detailText = vbNullString

    On Error Resume Next
    Err.Clear
    wb.ChangeLink _
        Name:=currentSource, _
        NewName:=newSource, _
        Type:=linkType
    firstFailureNumber = Err.Number
    firstFailureDescription = Err.Description
    Err.Clear
    On Error GoTo 0

    If firstFailureNumber = 0 Then
        TryChangeWorkbookLink = True
        Exit Function
    End If

    If linkType = xlLinkTypeExcelLinks Then
        replacedCount = ReplaceExcelLinkReferences( _
            wb, currentSource, newSource)
    ElseIf linkType = xlLinkTypeOLELinks Then
        replacedCount = ReplaceOleLinkSources( _
            wb, currentSource, newSource)
    End If

    If replacedCount > 0 Then
        detailText = CStr(firstFailureNumber) & " - " & _
            firstFailureDescription & U("FF1B,5DF2,542F,7528,56DE,9000,65B9,5F0F,FF0C,66FF,6362,5F15,7528,0020") & _
            CStr(replacedCount) & U("0020,5904,5F15,7528,3002")
        TryChangeWorkbookLink = True
    Else
        detailText = CStr(firstFailureNumber) & " - " & _
            firstFailureDescription & U("FF1B,672A,80FD,901A,8FC7,56DE,9000,65B9,5F0F,4FEE,6539,4EFB,4F55,94FE,63A5,5F15,7528,3002")
    End If
End Function

Private Function ReplaceExcelLinkReferences( _
    ByVal wb As Workbook, _
    ByVal oldSource As String, _
    ByVal newSource As String) As Long

    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim oneCell As Range
    Dim arrayRange As Range
    Dim processedArrays As Object
    Dim arrayKey As String
    Dim oldText As String
    Dim newText As String
    Dim workbookName As Name
    Dim chartObject As Object
    Dim oneSeries As Object
    Dim replacedCount As Long

    Set processedArrays = CreateObject("Scripting.Dictionary")

    For Each ws In wb.Worksheets
        If StrComp(ws.Name, LinkMapSheetName(), vbTextCompare) <> 0 Then
            Set formulaCells = Nothing
            On Error Resume Next
            Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0

            If Not formulaCells Is Nothing Then
                For Each oneCell In formulaCells.Cells
                    If oneCell.HasArray Then
                        Set arrayRange = oneCell.CurrentArray
                        arrayKey = ws.CodeName & "|" & arrayRange.Address

                        If Not processedArrays.Exists(arrayKey) Then
                            oldText = CStr(arrayRange.FormulaArray)
                            newText = ReplaceExcelLinkText( _
                                oldText, oldSource, newSource)

                            If StrComp(oldText, newText, vbBinaryCompare) <> 0 Then
                                arrayRange.FormulaArray = newText
                                replacedCount = replacedCount + 1
                            End If

                            processedArrays(arrayKey) = True
                        End If
                    Else
                        oldText = CStr(oneCell.Formula)
                        newText = ReplaceExcelLinkText( _
                            oldText, oldSource, newSource)

                        If StrComp(oldText, newText, vbBinaryCompare) <> 0 Then
                            oneCell.Formula = newText
                            replacedCount = replacedCount + 1
                        End If
                    End If
                Next oneCell
            End If

            On Error Resume Next
            For Each chartObject In ws.ChartObjects
                For Each oneSeries In chartObject.Chart.SeriesCollection
                    oldText = CStr(oneSeries.Formula)
                    newText = ReplaceExcelLinkText( _
                        oldText, oldSource, newSource)

                    If StrComp(oldText, newText, vbBinaryCompare) <> 0 Then
                        oneSeries.Formula = newText
                        If Err.Number = 0 Then replacedCount = replacedCount + 1
                        Err.Clear
                    End If
                Next oneSeries
            Next chartObject
            On Error GoTo 0
        End If
    Next ws

    For Each workbookName In wb.Names
        oldText = vbNullString
        On Error Resume Next
        oldText = CStr(workbookName.RefersTo)
        On Error GoTo 0

        If oldText <> vbNullString Then
            newText = ReplaceExcelLinkText(oldText, oldSource, newSource)

            If StrComp(oldText, newText, vbBinaryCompare) <> 0 Then
                On Error Resume Next
                workbookName.RefersTo = newText
                If Err.Number = 0 Then replacedCount = replacedCount + 1
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next workbookName

    ReplaceExcelLinkReferences = replacedCount
End Function

Private Function ReplaceExcelLinkText( _
    ByVal sourceText As String, _
    ByVal oldSource As String, _
    ByVal newSource As String) As String

    Dim resultText As String
    Dim oldFileName As String
    Dim newFileName As String
    Dim oldFolder As String
    Dim newFolder As String
    Dim oldBookToken As String
    Dim newBookToken As String
    Dim oldUriToken As String
    Dim newUriToken As String

    resultText = sourceText
    oldFileName = LinkSourceFileName(oldSource)
    newFileName = LinkSourceFileName(newSource)
    oldFolder = GetFolderPath(oldSource)
    newFolder = GetFolderPath(newSource)

    If oldFolder <> vbNullString And oldFileName <> vbNullString Then
        oldBookToken = RemoveTrailingSlash(oldFolder) & "\[" & oldFileName & "]"
        newBookToken = RemoveTrailingSlash(newFolder) & "\[" & newFileName & "]"
        resultText = Replace(resultText, oldBookToken, newBookToken, _
            1, -1, vbTextCompare)

        oldUriToken = Replace(oldBookToken, "\", "/")
        newUriToken = Replace(newBookToken, "\", "/")
        resultText = Replace(resultText, oldUriToken, newUriToken, _
            1, -1, vbTextCompare)
    End If

    resultText = Replace(resultText, oldSource, newSource, _
        1, -1, vbTextCompare)
    resultText = Replace(resultText, Replace(oldSource, "\", "/"), _
        Replace(newSource, "\", "/"), 1, -1, vbTextCompare)

    If oldFileName <> vbNullString And newFileName <> vbNullString Then
        resultText = Replace(resultText, "[" & oldFileName & "]", _
            "[" & newFileName & "]", 1, -1, vbTextCompare)
    End If

    ReplaceExcelLinkText = resultText
End Function

Private Function ReplaceOleLinkSources( _
    ByVal wb As Workbook, _
    ByVal oldSource As String, _
    ByVal newSource As String) As Long

    Dim ws As Worksheet
    Dim oleObject As Object
    Dim currentSource As String
    Dim replacedCount As Long

    For Each ws In wb.Worksheets
        On Error Resume Next
        For Each oleObject In ws.OLEObjects
            Err.Clear
            currentSource = CStr(CallByName( _
                oleObject, "SourceName", VbGet))

            If Err.Number = 0 Then
                If StrComp(NormalizeLinkText(currentSource), _
                    NormalizeLinkText(oldSource), vbTextCompare) = 0 Or _
                   StrComp(LinkSourceFileName(currentSource), _
                    LinkSourceFileName(oldSource), vbTextCompare) = 0 Then

                    Err.Clear
                    CallByName oleObject, "SourceName", VbLet, newSource
                    If Err.Number = 0 Then replacedCount = replacedCount + 1
                End If
            End If
            Err.Clear
        Next oleObject
        On Error GoTo 0
    Next ws

    ReplaceOleLinkSources = replacedCount
End Function

Private Function ResolveCurrentLinkSource( _
    ByVal wb As Workbook, _
    ByVal savedOldSource As String, _
    ByVal linkType As XlLinkType) As String

    Dim links As Variant
    Dim i As Long
    Dim exactNormalized As String
    Dim candidateNormalized As String

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=linkType)
    On Error GoTo 0

    If IsEmpty(links) Then Exit Function

    exactNormalized = NormalizeLinkText(savedOldSource)
    For i = LBound(links) To UBound(links)
        candidateNormalized = NormalizeLinkText(CStr(links(i)))

        If StrComp(candidateNormalized, exactNormalized, vbTextCompare) = 0 Then
            ResolveCurrentLinkSource = CStr(links(i))
            Exit Function
        End If

    Next i
End Function

'--------------------------------------------------------------------
' locale-safe
'--------------------------------------------------------------------
Private Function LinkInventoryMatchesWorkbook( _
    ByVal wb As Workbook, _
    ByRef details As String) As Boolean

    Dim expected As Object
    Dim actual As Object
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim keyItem As Variant
    Dim links As Variant
    Dim i As Long

    details = vbNullString
    Set expected = CreateObject("Scripting.Dictionary")
    Set actual = CreateObject("Scripting.Dictionary")

    Set ws = wb.Worksheets(LinkMapSheetName())
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, "C").Value)) <> vbNullString Then
            expected(LinkMappingKey( _
                CStr(ws.Cells(rowIndex, "B").Value), _
                CStr(ws.Cells(rowIndex, "C").Value))) = True
        End If
    Next rowIndex

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=xlLinkTypeExcelLinks)
    On Error GoTo 0

    If Not IsEmpty(links) Then
        For i = LBound(links) To UBound(links)
            actual(LinkMappingKey(U("0045,0078,0063,0065,006C,5DE5,4F5C,7C3F"), CStr(links(i)))) = True
        Next i
    End If

    links = Empty
    On Error Resume Next
    links = wb.LinkSources(Type:=xlLinkTypeOLELinks)
    On Error GoTo 0

    If Not IsEmpty(links) Then
        For i = LBound(links) To UBound(links)
            actual(LinkMappingKey(U("004F,004C,0045,94FE,63A5"), CStr(links(i)))) = True
        Next i
    End If

    For Each keyItem In actual.Keys
        If Not expected.Exists(CStr(keyItem)) Then
            AppendLog details, U("8BBE,7F6E,8868,7F3A,5C11,5F53,524D,94FE,63A5,FF1A") & CStr(keyItem)
        End If
    Next keyItem

    For Each keyItem In expected.Keys
        If Not actual.Exists(CStr(keyItem)) Then
            AppendLog details, U("8BBE,7F6E,8868,4E2D,5B58,5728,5DF2,5931,6548,7684,65E7,94FE,63A5,FF1A") & CStr(keyItem)
        End If
    Next keyItem

    LinkInventoryMatchesWorkbook = (details = vbNullString)
End Function

'--------------------------------------------------------------------
' locale-safe
'--------------------------------------------------------------------
Private Sub ScanExcelLinkUsage( _
    ByVal wb As Workbook, _
    ByVal links As Variant, _
    ByVal usageCounts As Object, _
    ByVal usageLocations As Object, _
    ByVal discoveredSources As Object, _
    ByVal discoveredCounts As Object, _
    ByVal discoveredLocations As Object)

    Dim i As Long
    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim oneArea As Range
    Dim arr As Variant
    Dim r As Long
    Dim c As Long
    Dim workbookName As Name
    Dim formulaText As String
    Dim tally As LinkUsageTally
    Dim sheetNameText As String

    ' PERF: decoded once instead of once per matched reference.
    tally.separatorText = U("FF1B")

    BuildLinkLookups links, tally.lookup
    ReDim tally.refCounts(tally.lookup.indexLow To tally.lookup.indexHigh)
    ReDim tally.locCounts(tally.lookup.indexLow To tally.lookup.indexHigh)
    ReDim tally.locText(tally.lookup.indexLow To tally.lookup.indexHigh)
    Set tally.discoveredSources = discoveredSources
    Set tally.discoveredCounts = discoveredCounts
    Set tally.discoveredLocations = discoveredLocations

    ' Single pass over all worksheet formulas, testing every link per cell.
    For Each ws In wb.Worksheets
        If ws.Name <> LinkMapSheetName() Then
            ' PERF: the sheet name cannot change while the sheet is scanned.
            sheetNameText = ws.Name
            Set formulaCells = Nothing

            On Error Resume Next
            Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0

            If Not formulaCells Is Nothing Then
                For Each oneArea In formulaCells.Areas
                    arr = oneArea.Formula

                    If IsArray(arr) Then
                        For r = 1 To UBound(arr, 1)
                            For c = 1 To UBound(arr, 2)
                                formulaText = CStr(arr(r, c))
                                If InStr(formulaText, "[") > 0 Then
                                    RecordFormulaLinkUsage tally, formulaText, _
                                        sheetNameText & "!" & _
                                        oneArea.Cells(r, c).Address(False, False)
                                End If
                            Next c
                        Next r
                    Else
                        formulaText = CStr(arr)
                        If InStr(formulaText, "[") > 0 Then
                            RecordFormulaLinkUsage tally, formulaText, _
                                sheetNameText & "!" & oneArea.Address(False, False)
                        End If
                    End If
                Next oneArea
            End If
        End If
    Next ws

    ' Defined names.
    For Each workbookName In wb.Names
        formulaText = vbNullString
        On Error Resume Next
        formulaText = workbookName.RefersTo
        On Error GoTo 0

        If InStr(formulaText, "[") > 0 Then
            RecordFormulaLinkUsage tally, formulaText, _
                U("540D,79F0,003A") & workbookName.Name
        End If
    Next workbookName

    ' Finalize per-link outputs to match the original formatting.
    For i = tally.lookup.indexLow To tally.lookup.indexHigh
        If tally.refCounts(i) > tally.locCounts(i) And tally.locCounts(i) >= 20 Then
            tally.locText(i) = tally.locText(i) & U("FF1B,2026,2026,53E6,6709") & _
                CStr(tally.refCounts(i) - tally.locCounts(i)) & U("5904")
        End If
        If tally.locText(i) = vbNullString Then _
            tally.locText(i) = U("672A,5728,666E,901A,516C,5F0F,4E2D,5B9A,4F4D")
        usageCounts(i) = tally.refCounts(i)
        usageLocations(i) = tally.locText(i)
    Next i
End Sub

' 每条公式只解析一次：同一份解析结果既登记新发现的来源，也计入已有链接的使用次数。
' 同一位置对同一链接只计一次。
Private Sub RecordFormulaLinkUsage( _
    ByRef tally As LinkUsageTally, _
    ByVal formulaText As String, _
    ByVal locationText As String)

    Dim sourceItems As Collection
    Dim linkIndexes As Collection
    Dim matchedIndex As Variant
    Dim i As Long

    ParseExternalWorkbookReferences formulaText, sourceItems, linkIndexes
    RecordWorkbookSourceItems sourceItems, locationText, _
        tally.discoveredSources, tally.discoveredCounts, tally.discoveredLocations

    For Each matchedIndex In MatchFormulaLinkIndexes(sourceItems, linkIndexes, tally.lookup)
        i = CLng(matchedIndex)
        tally.refCounts(i) = tally.refCounts(i) + 1
        If tally.locCounts(i) < 20 Then
            If tally.locText(i) <> vbNullString Then _
                tally.locText(i) = tally.locText(i) & tally.separatorText
            tally.locText(i) = tally.locText(i) & locationText
            tally.locCounts(i) = tally.locCounts(i) + 1
        End If
    Next matchedIndex
End Sub

' 链接查找表：pathIndex 按归一化完整路径查链接序号；nameIndex 按归一化文件名查，
' 文件名在 links 中不唯一时值为 Null，无路径的公式来源不据此归属。
' [n] 序号引用的有效范围默认取 links 的上下界。
Private Sub BuildLinkLookups( _
    ByVal links As Variant, _
    ByRef lookup As LinkLookup)

    Dim i As Long
    Dim linkSource As String
    Dim pathKey As String
    Dim nameKey As String

    Set lookup.pathIndex = CreateObject("Scripting.Dictionary")
    Set lookup.nameIndex = CreateObject("Scripting.Dictionary")
    lookup.indexLow = LBound(links)
    lookup.indexHigh = UBound(links)

    For i = LBound(links) To UBound(links)
        linkSource = CStr(links(i))
        nameKey = NormalizeLinkText(LinkSourceFileName(linkSource))
        pathKey = NormalizeLinkText(linkSource)

        If nameKey <> vbNullString And Not lookup.pathIndex.Exists(pathKey) Then
            lookup.pathIndex.Add pathKey, i
            If lookup.nameIndex.Exists(nameKey) Then
                lookup.nameIndex(nameKey) = Null
            Else
                lookup.nameIndex.Add nameKey, i
            End If
        End If
    Next i
End Sub

' 返回解析结果引用到的链接序号集合（键为序号文本）：
'   有路径的来源按归一化完整路径匹配；无路径的来源仅在文件名唯一时归属；
'   [n] 序号引用只在 lookup.indexLow..indexHigh 范围内有效。
Private Function MatchFormulaLinkIndexes( _
    ByVal sourceItems As Collection, _
    ByVal linkIndexes As Collection, _
    ByRef lookup As LinkLookup) As Collection

    Dim matchedIndexes As Collection
    Dim sourceItem As Variant
    Dim indexItem As Variant
    Dim sourceKey As String
    Dim linkIndex As Variant

    Set matchedIndexes = New Collection

    For Each sourceItem In sourceItems
        sourceKey = NormalizeLinkText(CStr(sourceItem))
        linkIndex = Empty

        If GetFolderPath(CStr(sourceItem)) <> vbNullString Then
            If lookup.pathIndex.Exists(sourceKey) Then linkIndex = lookup.pathIndex(sourceKey)
        ElseIf lookup.nameIndex.Exists(sourceKey) Then
            linkIndex = lookup.nameIndex(sourceKey)
        End If

        If Not IsEmpty(linkIndex) And Not IsNull(linkIndex) Then
            AddUniqueLinkIndex matchedIndexes, CLng(linkIndex)
        End If
    Next sourceItem

    For Each indexItem In linkIndexes
        If CLng(indexItem) >= lookup.indexLow And CLng(indexItem) <= lookup.indexHigh Then
            AddUniqueLinkIndex matchedIndexes, CLng(indexItem)
        End If
    Next indexItem

    Set MatchFormulaLinkIndexes = matchedIndexes
End Function

Private Sub AddUniqueLinkIndex( _
    ByVal linkIndexes As Collection, _
    ByVal linkIndex As Long)

    On Error Resume Next
    linkIndexes.Add linkIndex, CStr(linkIndex)
    On Error GoTo 0
End Sub

Private Function CollectionHasKey( _
    ByVal items As Collection, _
    ByVal keyText As String) As Boolean

    Dim itemValue As Variant

    On Error Resume Next
    itemValue = items(keyText)
    CollectionHasKey = (Err.Number = 0)
    On Error GoTo 0
End Function

Private Sub RecordWorkbookSourceItems( _
    ByVal sourceItems As Collection, _
    ByVal locationText As String, _
    ByVal discoveredSources As Object, _
    ByVal discoveredCounts As Object, _
    ByVal discoveredLocations As Object)

    Dim sourceItem As Variant
    Dim sourceText As String
    Dim sourceKey As String
    Dim locationCount As Long
    Dim separatorText As String

    separatorText = U("FF1B")

    For Each sourceItem In sourceItems
        sourceText = CStr(sourceItem)
        sourceKey = NormalizeLinkText(sourceText)

        If Not discoveredSources.Exists(sourceKey) Then
            discoveredSources.Add sourceKey, sourceText
            discoveredCounts.Add sourceKey, 0
            discoveredLocations.Add sourceKey, vbNullString
        End If

        discoveredCounts(sourceKey) = CLng(discoveredCounts(sourceKey)) + 1
        locationCount = CountRecordedLocations( _
            CStr(discoveredLocations(sourceKey)), separatorText)
        If locationCount < 20 Then
            If CStr(discoveredLocations(sourceKey)) <> vbNullString Then
                discoveredLocations(sourceKey) = _
                    CStr(discoveredLocations(sourceKey)) & separatorText
            End If
            discoveredLocations(sourceKey) = _
                CStr(discoveredLocations(sourceKey)) & locationText
        End If
    Next sourceItem
End Sub

' 按公式语法解析外部工作簿限定符，跳过字符串常量与结构化引用：
'   sourceItems：带路径或仅文件名的来源，按归一化文本去重；
'   linkIndexes：[n] 形式的链接序号引用，按序号去重。
Private Sub ParseExternalWorkbookReferences( _
    ByVal formulaText As String, _
    ByRef sourceItems As Collection, _
    ByRef linkIndexes As Collection)

    Dim openBracket As Long
    Dim closeBracket As Long
    Dim bracketEnd As Long
    Dim searchPosition As Long
    Dim referenceStart As Long
    Dim referenceEnd As Long
    Dim inStringLiteral As Boolean
    Dim currentCharacter As String
    Dim qualifierText As String

    Set sourceItems = New Collection
    Set linkIndexes = New Collection
    searchPosition = 1

    Do While searchPosition <= Len(formulaText)
        currentCharacter = Mid$(formulaText, searchPosition, 1)
        qualifierText = vbNullString

        If referenceStart > 0 Then
            If currentCharacter = "'" Then
                If Mid$(formulaText, searchPosition + 1, 1) = "'" Then
                    ' 引号内引用中两个单引号表示一个字符
                    searchPosition = searchPosition + 1
                Else
                    If Mid$(formulaText, searchPosition + 1, 1) = "!" Then
                        qualifierText = Replace(Mid$(formulaText, referenceStart + 1, _
                            searchPosition - referenceStart - 1), "''", "'")
                    End If
                    referenceStart = 0
                End If
            End If
        ElseIf currentCharacter = Chr$(34) Then
            ' 字符串常量中的双写引号会连续翻转两次，仍留在常量内
            inStringLiteral = Not inStringLiteral
        ElseIf Not inStringLiteral Then
            If currentCharacter = "'" Then
                referenceStart = searchPosition
            ElseIf currentCharacter = "[" Then
                openBracket = searchPosition
                closeBracket = InStr(openBracket + 1, formulaText, "]")
                referenceEnd = 0
                If closeBracket > 0 Then
                    referenceEnd = UnquotedExternalReferenceEnd(formulaText, closeBracket + 1)
                End If

                If referenceEnd > 0 Then
                    qualifierText = Mid$(formulaText, openBracket, _
                        referenceEnd - openBracket)
                    searchPosition = referenceEnd
                Else
                    ' 不构成外部引用的方括号是结构化引用（如 Table1[Qty'#]），整体跳过：
                    ' 其中的 ' 是转义符、" 是普通字符，都不能参与引号配对
                    bracketEnd = StructuredReferenceEnd(formulaText, openBracket)
                    If bracketEnd > 0 Then searchPosition = bracketEnd
                End If
            End If
        End If

        If qualifierText <> vbNullString Then
            AddExternalQualifier qualifierText, sourceItems, linkIndexes
        End If

        searchPosition = searchPosition + 1
    Loop
End Sub

' 返回与 openBracket 配对的 "]" 位置；支持嵌套方括号，' 转义其后一个字符。
' 括号不配对时返回 0。
Private Function StructuredReferenceEnd( _
    ByVal formulaText As String, _
    ByVal openBracket As Long) As Long

    Dim searchPosition As Long
    Dim depth As Long
    Dim currentCharacter As String

    searchPosition = openBracket
    Do While searchPosition <= Len(formulaText)
        currentCharacter = Mid$(formulaText, searchPosition, 1)
        If currentCharacter = "'" Then
            searchPosition = searchPosition + 1
        ElseIf currentCharacter = "[" Then
            depth = depth + 1
        ElseIf currentCharacter = "]" Then
            depth = depth - 1
            If depth = 0 Then
                StructuredReferenceEnd = searchPosition
                Exit Function
            End If
        End If
        searchPosition = searchPosition + 1
    Loop
End Function

Private Sub AddExternalQualifier( _
    ByVal qualifierText As String, _
    ByVal sourceItems As Collection, _
    ByVal linkIndexes As Collection)

    Dim linkIndex As Long
    Dim sourceText As String

    If TryParseLinkIndexQualifier(qualifierText, linkIndex) Then
        AddUniqueLinkIndex linkIndexes, linkIndex
        Exit Sub
    End If

    sourceText = ExternalWorkbookSourceFromQualifier(qualifierText)
    If sourceText = vbNullString Then Exit Sub

    On Error Resume Next
    sourceItems.Add sourceText, NormalizeLinkText(sourceText)
    On Error GoTo 0
End Sub

' 限定符以 [n] 开头（n 为正整数）时是链接序号引用，如 [1]Sheet1
Private Function TryParseLinkIndexQualifier( _
    ByVal qualifierText As String, _
    ByRef linkIndex As Long) As Boolean

    Dim closeBracket As Long
    Dim indexText As String

    If Left$(qualifierText, 1) <> "[" Then Exit Function
    closeBracket = InStr(2, qualifierText, "]")
    If closeBracket <= 2 Then Exit Function

    indexText = Mid$(qualifierText, 2, closeBracket - 2)
    If Len(indexText) > 9 Or indexText Like "*[!0-9]*" Then Exit Function

    linkIndex = CLng(indexText)
    TryParseLinkIndexQualifier = (linkIndex > 0)
End Function

Private Function UnquotedExternalReferenceEnd( _
    ByVal formulaText As String, _
    ByVal searchPosition As Long) As Long

    Dim currentCharacter As String

    Do While searchPosition <= Len(formulaText)
        currentCharacter = Mid$(formulaText, searchPosition, 1)
        If currentCharacter = "!" Then
            UnquotedExternalReferenceEnd = searchPosition
            Exit Function
        End If
        ' A later operand's exclamation mark cannot terminate this reference.
        If InStr(1, " +-*/^&=<>(),;{}[]'" & Chr$(34) & vbTab & vbCrLf, _
            currentCharacter, vbBinaryCompare) > 0 Then Exit Function
        searchPosition = searchPosition + 1
    Loop
End Function

Private Function ExternalWorkbookSourceFromQualifier(ByVal qualifierText As String) As String
    Dim openBracket As Long
    Dim closeBracket As Long
    Dim workbookFileName As String

    openBracket = InStrRev(qualifierText, "[")
    If openBracket = 0 Then Exit Function
    closeBracket = InStr(openBracket + 1, qualifierText, "]")
    If closeBracket = 0 Then Exit Function
    workbookFileName = Mid$(qualifierText, openBracket + 1, closeBracket - openBracket - 1)
    If Not IsExcelWorkbookFileName(workbookFileName) Then Exit Function

    ExternalWorkbookSourceFromQualifier = Replace( _
        Left$(qualifierText, openBracket - 1) & workbookFileName, "/", "\")
End Function

Private Function IsExcelWorkbookFileName( _
    ByVal fileName As String) As Boolean

    Dim extensionText As String
    Dim dotPosition As Long

    dotPosition = InStrRev(Trim$(fileName), ".")
    If dotPosition = 0 Then Exit Function

    extensionText = LCase$(Mid$(fileName, dotPosition + 1))
    Select Case extensionText
        Case "xls", "xlsx", "xlsm", "xlsb", "xltx", "xltm", "xla", "xlam"
            IsExcelWorkbookFileName = True
    End Select
End Function

Private Function CountRecordedLocations( _
    ByVal valueText As String, _
    ByVal separatorText As String) As Long

    If valueText <> vbNullString Then _
        CountRecordedLocations = UBound(Split(valueText, separatorText)) + 1
End Function

Private Function ExternalWorkbookSourceAlreadyKnown( _
    ByVal sourceText As String, _
    ByVal knownSources As Object) As Boolean

    Dim sourceKey As String
    Dim knownKey As Variant

    sourceKey = NormalizeLinkText(sourceText)
    If knownSources.Exists(sourceKey) Then
        ExternalWorkbookSourceAlreadyKnown = True
        Exit Function
    End If

    If GetFolderPath(sourceText) <> vbNullString Then Exit Function

    ' LinkSources 可能返回 URL 编码的文件名（如 4%23.xlsx），比较前两侧都要归一化。
    For Each knownKey In knownSources.Keys
        If StrComp(NormalizeLinkText(LinkSourceFileName(CStr(knownSources(knownKey)))), _
            NormalizeLinkText(LinkSourceFileName(sourceText)), vbTextCompare) = 0 Then

            ExternalWorkbookSourceAlreadyKnown = True
            Exit Function
        End If
    Next knownKey
End Function

Public Function ExtractFirstExcelWorkbookSourceForTest( _
    ByVal formulaText As String) As String

    Dim sourceItems As Collection
    Dim linkIndexes As Collection

    ParseExternalWorkbookReferences formulaText, sourceItems, linkIndexes
    If sourceItems.Count > 0 Then _
        ExtractFirstExcelWorkbookSourceForTest = CStr(sourceItems(1))
End Function

Public Function CountFormulaWorkbookSourcesForTest( _
    ByVal formulaText As String) As Long

    Dim sourceItems As Collection
    Dim linkIndexes As Collection
    Dim discoveredSources As Object
    Dim discoveredCounts As Object
    Dim discoveredLocations As Object

    Set discoveredSources = CreateObject("Scripting.Dictionary")
    Set discoveredCounts = CreateObject("Scripting.Dictionary")
    Set discoveredLocations = CreateObject("Scripting.Dictionary")
    ParseExternalWorkbookReferences formulaText, sourceItems, linkIndexes
    RecordWorkbookSourceItems sourceItems, "Test!A1", _
        discoveredSources, discoveredCounts, discoveredLocations
    CountFormulaWorkbookSourcesForTest = discoveredSources.Count
End Function

Public Function ExternalWorkbookSourceAlreadyKnownForTest( _
    ByVal sourceText As String, _
    ByVal knownSource As String) As Boolean

    Dim knownSources As Object

    Set knownSources = CreateObject("Scripting.Dictionary")
    knownSources(NormalizeLinkText(knownSource)) = knownSource
    ExternalWorkbookSourceAlreadyKnownForTest = _
        ExternalWorkbookSourceAlreadyKnown(sourceText, knownSources)
End Function

Private Function WorkbookContainsExcelFormulaSource( _
    ByVal wb As Workbook, _
    ByVal sourceText As String) As Boolean

    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim oneCell As Range
    Dim workbookName As Name
    Dim chartObject As Object
    Dim oneSeries As Object
    Dim formulaText As String
    Dim currentLinks As Variant
    Dim lookup As LinkLookup
    Dim targetIndex As Long

    currentLinks = Empty
    On Error Resume Next
    currentLinks = wb.LinkSources(Type:=xlLinkTypeExcelLinks)
    On Error GoTo 0
    If Not BuildSourceLinkLookups(currentLinks, sourceText, lookup, targetIndex) Then _
        Exit Function

    For Each ws In wb.Worksheets
        If StrComp(ws.Name, LinkMapSheetName(), vbTextCompare) <> 0 Then
            Set formulaCells = Nothing
            On Error Resume Next
            Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0

            If Not formulaCells Is Nothing Then
                For Each oneCell In formulaCells.Cells
                    If FormulaReferencesLink(CStr(oneCell.Formula), targetIndex, lookup) Then

                        WorkbookContainsExcelFormulaSource = True
                        Exit Function
                    End If
                Next oneCell
            End If

            On Error Resume Next
            For Each chartObject In ws.ChartObjects
                For Each oneSeries In chartObject.Chart.SeriesCollection
                    formulaText = CStr(oneSeries.Formula)
                    If FormulaReferencesLink(formulaText, targetIndex, lookup) Then

                        WorkbookContainsExcelFormulaSource = True
                        Exit Function
                    End If
                Next oneSeries
            Next chartObject
            On Error GoTo 0
        End If
    Next ws

    For Each workbookName In wb.Names
        formulaText = vbNullString
        On Error Resume Next
        formulaText = CStr(workbookName.RefersTo)
        On Error GoTo 0
        If FormulaReferencesLink(formulaText, targetIndex, lookup) Then

            WorkbookContainsExcelFormulaSource = True
            Exit Function
        End If
    Next workbookName
End Function

' 以"当前链接 + sourceText"为候选建立查找表，targetIndex 为 sourceText 在候选中的序号；
' [n] 序号引用只对应当前链接（1..当前链接数）。sourceText 没有文件名时返回 False。
Private Function BuildSourceLinkLookups( _
    ByVal currentLinks As Variant, _
    ByVal sourceText As String, _
    ByRef lookup As LinkLookup, _
    ByRef targetIndex As Long) As Boolean

    Dim candidateLinks() As String
    Dim i As Long
    Dim sourceKey As String
    Dim indexHigh As Long

    indexHigh = 0
    If Not IsEmpty(currentLinks) Then indexHigh = UBound(currentLinks) - LBound(currentLinks) + 1

    ReDim candidateLinks(1 To indexHigh + 1)
    For i = 1 To indexHigh
        candidateLinks(i) = CStr(currentLinks(LBound(currentLinks) + i - 1))
    Next i
    candidateLinks(indexHigh + 1) = sourceText

    BuildLinkLookups candidateLinks, lookup
    lookup.indexHigh = indexHigh
    sourceKey = NormalizeLinkText(sourceText)
    If Not lookup.pathIndex.Exists(sourceKey) Then Exit Function

    targetIndex = CLng(lookup.pathIndex(sourceKey))
    BuildSourceLinkLookups = True
End Function

' 公式是否引用了序号为 linkIndex 的候选链接（匹配规则见 MatchFormulaLinkIndexes）
Private Function FormulaReferencesLink( _
    ByVal formulaText As String, _
    ByVal linkIndex As Long, _
    ByRef lookup As LinkLookup) As Boolean

    Dim sourceItems As Collection
    Dim linkIndexes As Collection

    If InStr(formulaText, "[") = 0 Then Exit Function

    ParseExternalWorkbookReferences formulaText, sourceItems, linkIndexes
    FormulaReferencesLink = CollectionHasKey( _
        MatchFormulaLinkIndexes(sourceItems, linkIndexes, lookup), CStr(linkIndex))
End Function

' 测试用：返回公式在 links 中引用到的链接序号，升序、逗号分隔
Public Function MatchFormulaLinkIndexesForTest( _
    ByVal formulaText As String, _
    ByVal links As Variant) As String

    Dim lookup As LinkLookup
    Dim sourceItems As Collection
    Dim linkIndexes As Collection
    Dim matchedIndexes As Collection
    Dim i As Long
    Dim resultText As String

    BuildLinkLookups links, lookup
    ParseExternalWorkbookReferences formulaText, sourceItems, linkIndexes
    Set matchedIndexes = MatchFormulaLinkIndexes(sourceItems, linkIndexes, lookup)

    For i = LBound(links) To UBound(links)
        If CollectionHasKey(matchedIndexes, CStr(i)) Then resultText = resultText & "," & CStr(i)
    Next i
    If resultText <> vbNullString Then MatchFormulaLinkIndexesForTest = Mid$(resultText, 2)
End Function

' 测试用：按"当前链接 + sourceText"规则判断公式是否引用 sourceText
Public Function FormulaReferencesSourceForTest( _
    ByVal formulaText As String, _
    ByVal currentLinks As Variant, _
    ByVal sourceText As String) As Boolean

    Dim lookup As LinkLookup
    Dim targetIndex As Long

    If Not BuildSourceLinkLookups(currentLinks, sourceText, lookup, targetIndex) Then _
        Exit Function
    FormulaReferencesSourceForTest = FormulaReferencesLink(formulaText, targetIndex, lookup)
End Function

Private Function LinkMappingKey( _
    ByVal linkType As String, _
    ByVal oldSource As String) As String

    LinkMappingKey = LCase$(Trim$(linkType)) & "|" & _
                     NormalizeLinkText(oldSource)
End Function

Private Function LinkSourceFileName(ByVal sourcePath As String) As String

    Dim cleanedPath As String
    Dim slashPosition As Long

    cleanedPath = Replace(sourcePath, "/", "\")

    If InStr(1, cleanedPath, "file:\\\", vbTextCompare) = 1 Then
        cleanedPath = Mid$(cleanedPath, 9)
    ElseIf InStr(1, cleanedPath, "file:\", vbTextCompare) = 1 Then
        cleanedPath = Mid$(cleanedPath, 7)
    End If

    slashPosition = InStrRev(cleanedPath, "\")

    If slashPosition > 0 Then
        LinkSourceFileName = Mid$(cleanedPath, slashPosition + 1)
    Else
        LinkSourceFileName = cleanedPath
    End If
End Function

Private Function FilePathExists(ByVal filePath As String) As Boolean

    Dim fso As Object

    If Trim$(filePath) = vbNullString Then Exit Function

    If LCase$(Left$(filePath, 7)) = "http://" Or _
       LCase$(Left$(filePath, 8)) = "https://" Then
        FilePathExists = True
        Exit Function
    End If

    ' V79: do not use Dir here. Dir has one process-wide enumeration state;
    ' nested existence checks can corrupt a caller that is enumerating folders.
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then FilePathExists = fso.FileExists(filePath)
    On Error GoTo 0
End Function

'--------------------------------------------------------------------
' locale-safe
'--------------------------------------------------------------------
Private Sub WriteCustomLinkCheckSheet( _
    ByVal wb As Workbook, _
    ByVal importLog As String, _
    ByVal issueLog As String)

    Dim ws As Worksheet
    Dim mapWs As Worksheet
    Dim lastMapRow As Long
    Dim rowIndex As Long
    Dim outputRow As Long
    Dim lines As Variant
    Dim i As Long

    If WorksheetExists(wb, CHECK_SHEET) Then
        Set ws = wb.Worksheets(CHECK_SHEET)
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add( _
            After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = CHECK_SHEET
    End If

    Set mapWs = wb.Worksheets(LinkMapSheetName())

    ws.Range("A1:F1").Merge
    ws.Range("A1").Value = U("6392,653E,62A5,544A,81EA,52A8,751F,6210,68C0,67E5,8BB0,5F55,FF08,81EA,5B9A,4E49,94FE,63A5,6A21,5F0F,FF09")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 15
    ws.Range("A1").HorizontalAlignment = xlCenter

    ws.Range("A3").Value = U("751F,6210,65F6,95F4")
    ws.Range("B3").Value = Now
    ws.Range("B3").NumberFormat = "yyyy-mm-dd hh:mm:ss"

    ws.Range("A5:F5").Value = Array( _
        U("5E8F,53F7"), U("5904,7406,65B9,5F0F"), U("65E7,6E90,6587,4EF6"), U("65B0,6E90,6587,4EF6"), U("72B6,6001"), U("5B8C,6574,8DEF,5F84"))
    ws.Range("A5:F5").Font.Bold = True

    outputRow = 6
    lastMapRow = mapWs.Cells(mapWs.Rows.Count, "C").End(xlUp).Row

    For rowIndex = FirstLinkMapRow() To lastMapRow
        If Trim$(CStr(mapWs.Cells(rowIndex, "C").Value)) <> vbNullString Then
            ws.Cells(outputRow, "A").Value = mapWs.Cells(rowIndex, "A").Value
            ws.Cells(outputRow, "B").Value = mapWs.Cells(rowIndex, "E").Value
            ws.Cells(outputRow, "C").Value = mapWs.Cells(rowIndex, "D").Value
            If CStr(mapWs.Cells(rowIndex, "E").Value2) = U("66FF,6362") And _
               Not IsCompletedLinkMappingSource( _
                   CStr(mapWs.Cells(rowIndex, "C").Value2), _
                   CStr(mapWs.Cells(rowIndex, "F").Value2)) Then
                ws.Cells(outputRow, "D").Value = _
                    LinkSourceFileName(CStr(mapWs.Cells(rowIndex, "F").Value2))
                ws.Cells(outputRow, "F").Value = mapWs.Cells(rowIndex, "F").Value
            End If
            ws.Cells(outputRow, "E").Value = mapWs.Cells(rowIndex, "J").Value
            outputRow = outputRow + 1
        End If
    Next rowIndex

    outputRow = outputRow + 1
    ws.Cells(outputRow, "A").Value = U("94FE,63A5,5904,7406,8BB0,5F55")
    ws.Cells(outputRow, "A").Font.Bold = True
    outputRow = outputRow + 1

    If importLog <> vbNullString Then
        lines = Split(importLog, vbCrLf)
        For i = LBound(lines) To UBound(lines)
            If Trim$(CStr(lines(i))) <> vbNullString Then
                ws.Cells(outputRow, "B").Value = CStr(lines(i))
                outputRow = outputRow + 1
            End If
        Next i
    End If

    outputRow = outputRow + 1
    ws.Cells(outputRow, "A").Value = U("5F02,5E38,53CA,5F85,786E,8BA4,9879,76EE")
    ws.Cells(outputRow, "A").Font.Bold = True
    outputRow = outputRow + 1

    If issueLog = vbNullString Then
        ws.Cells(outputRow, "B").Value = U("672A,53D1,73B0,5F02,5E38,3002")
    Else
        lines = Split(issueLog, vbCrLf)
        For i = LBound(lines) To UBound(lines)
            If Trim$(CStr(lines(i))) <> vbNullString Then
                ws.Cells(outputRow, "B").Value = CStr(lines(i))
                outputRow = outputRow + 1
            End If
        Next i
    End If

    ws.Columns("A").ColumnWidth = 10
    ws.Columns("B:E").ColumnWidth = 28
    ws.Columns("F").ColumnWidth = 75
    ws.Columns("B:F").WrapText = True
    ws.UsedRange.Rows.AutoFit
End Sub
