# 03：锚定日期形态并统一无设备名行的可见性

Status: ready-for-agent

**What to build:** 修复本轮引入的两个误报面。其一，删除 `LooksLikeYearPrefixedDateText`
时把「日期形态必须锚定」这条约束一并删掉了，非锚定的 ISO 正则于是从标准号、设备编号里
切出一段当日期，让原本静默的单元格报出「年份超出判定窗」或「整体无法解析为日期」。
其二，`ceRejectParseFailed` 在设备名判定之前返回、`ceRejectYearOutOfWindow` 在之后返回，
同样是无设备名的行，填非法日期出提示、填越窗日期静默。

**Blocked by:** None (can start immediately).

- [x] 日期形态必须是独立词元：紧邻形态的字符不得是 ASCII 字母或数字。
- [x] 标识符前缀形态（`SN-2026-05-01` 的尾巴）同样不得获得日期语义。
- [x] 不做整串锚定：中文前缀后的真日期、连字符连接的两个日期保持既有接受结论。
- [x] `SN-2026-05-01` 这类「切出的日期落在年份窗内」的值不再被静默接受为有效期。
- [x] 无设备名的行在「解析失败」与「年份越窗」两种填写下可见性一致，同为 `NO_EQUIPMENT_NAME`。
- [x] 日期接受集合、年份窗、拒绝原因枚举、警告级别与提示文案保持不变。
- [x] 两个 Excel 门禁均满足全部 13 项期望，10 项 VBA 自测全部 PASS，退出码为 0。
- [x] 无意外对话框日志，两个结果 JSON 无内容漂移。

## Comments

2026-09-19（实施完成，仍待独立审查）：本票已实现，证据如下。

**缺陷一：日期形态没有锚定（误报面）。** 删除 `LooksLikeYearPrefixedDateText` 时，
「日期形态必须锚定」这条约束没有替代品：`ExtractDatesFromText` 的 ISO 正则非锚定，
实测 `GB18352.6-2016` 被切出 `8352.6-20`（合法日期、年份越窗）而报出「年份超出判定窗」，
`SN-2024-12-3456` 被切出 `2024-12-34`（日非法）而报出「整体无法解析为日期」——
两类在修复前都是静默的。修复前红态：

```text
FAIL: -2147218102 - A standard number must not be sliced into a date shape. Expected=NO_DATE_SEMANTIC; Actual=YEAR_OUT_OF_WINDOW
FAIL: -2147219764 - 标准号（GB18352.6-2016）不是日期值，不得产生提示行，当前结果表：警告
```

修复：新增私有 `DateShapeIsStandalone`，`ExtractDatesFromText` 的中文与 ISO 两个循环、
以及 `TryParseYearMonth` 都要求形态是独立词元。

**范围更正（与报告描述不同）**：报告提到「有效期表头右侧 8 列」。实测
`RECORD_CALIBRATION_SCAN_RIGHT_COLS` 只作用于**表头行**，而表头行的候选格恒因
`CalibrationExpiryRowHasEquipmentName`（要求候选行在表头行之下）取不到设备名，本就静默。
真正的误报面是**有效期列内、行内有设备名**的单元格。本轮仍把表头行右侧格钉成断言，
防止日后把该行改成也报。

**第三例（报告未提）**：`SN-2026-05-01` 切出的 `2026-05-01` 落在年份窗内，会被
**静默接受**为有效期并参与校准判断（修复前实测 `reason = NONE`）。这比报错更危险。

**刻意不做整串锚定**：整串锚定会把 `有效期至2026-08-19`（中文前缀 + 真日期）与
`2026-08-19-2029-08-18`（连字符连接的两个日期）一起变成静默跳过——修误报不能换来漏检。
故采用词元级锚定，并为这两种既有写法补了「保持接受」的反向断言。

**缺陷二：无设备名行的可见性不一致。** `ceRejectParseFailed` 在设备名判定之前返回，
`ceRejectYearOutOfWindow` 在之后返回。同样无设备名的行，填 `2026-13-45` 出提示、
填 `9999-08-19` 却静默。修复前红态：

```text
FAIL: A nameless row with an illegal date must be skipped for the missing name. Expected=NO_EQUIPMENT_NAME; Actual=PARSE_FAILED
FAIL: -2147219764 - 无设备名的行本就不参与校准判断，填 2026-13-45 与填 9999-08-19 必须同样静默，不得产生提示行，当前结果表：警告
```

修复：`TryGetCalibrationExpiryDateForValidation` 的顺序改为「无日期语义 → 设备名 →
解析失败/年份越窗」。依据 CONTEXT.md L22（无名称的行不参与校准判断）与 09-19 规格
第 106 行 Out of Scope（不改变无设备名称行的警告可见性）——两类都必须静默。

**门禁与静态检查**：`run-review.ps1` 与 `run-review-fix-checks.ps1` 均
`all 13 expectations satisfied`、退出码 0、各 10 项 VBA 自测 PASS、无 `dialogs.log`；
两个结果 JSON 与入库版本 blob 哈希一致；`tools/build_bridge_script_module.py --check`
一致（74963 字节，SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`）；
`git diff --check` 退出码 0；新增行均 ≤100 列；`.bas` 保持无 BOM、纯 CRLF。

**门禁 1 的一次环境性挂起（已排除与本轮改动相关）**：`run-review.ps1` 曾三次在
`ReviewCredentialModuleCopy` 一步超时。已查明该步耗时波动极大（同一脚本同一工作树实测
1.3 s / 3.9 s / 19.6 s / 不返回），且与本轮改动无关：门禁 2 完整通过（含同类
「传路径 + SaveAs」的 `FixReopenExpiry`）；仓库外等价复现探针（同模块集、同 12 项自测、
同目标路径、目标文件已存在）连续 4 次通过；插桩副本与随后重跑的真门禁均通过。

**已知遗留风险（本票未修）**：`ExtractDatesFromText` 同时服务报告日期链路
（`TryParseDateValue`、`TryGetRecordDateFromCell`、`CheckReportDateReasonableness`）。
词元级锚定让这条链路对「标识符粘连形态」也更严格，但报告日期字段仍可从标识符里
切出日期（如 `GB18352.6-2016` → `8352-06-20` 触发未来日期阻断）。该面此前未报、
本轮未修，建议单独开票。
