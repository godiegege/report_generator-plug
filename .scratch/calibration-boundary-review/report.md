# 代码审查记录：设备有效期扫描边界（calibration-table-boundary）

日期：2026-09-21。范围：工作区未提交改动（vs HEAD `6cfd64c`），共 3 个文件：
`CONTEXT.md` +6、`modDeviceExpiryRefresh.bas` +67/-13、`modEmissionReportCore.bas` +131/-13。
规格来源：`.scratch/calibration-table-boundary/spec.md`（已接受）与
`.scratch/calibration-table-boundary/issues/01-false-window-warning.md`。

## 工作簿一致性核验（结合交付文档）

附件工作簿 `19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm` 的 VBA 工程
（41 个模块）已全部解包并与仓库工作区逐一对比（`extract_raw.py` / `final_diff.py`，
产物在 `extracted-utf8/` 与 `final-diff.txt`）：

- 全部模块与工作区源码**语义一致**；差异仅为 VBE 规范化噪声
  （标识符大小写 77–906 行/模块、注释前空格 7 处、括号前空格 4 处、空行密度）。
- 两个改动模块均包含新代码：`ResolveCalibrationScanWindow`、
  `IsCalibrationExpiryScanCandidate`、`RunCalibrationScanBoundarySelfTests`。
- 结论：审查工作区 diff 即覆盖交付工作簿；工作簿内代码与本次审查对象相同。

## Standards（标准轴）

无文档化标准的硬性违规；以下均为判断性意见。

### 标准符合性
- **CONTEXT.md**：新增段落（L31-35）与代码一致——窗口按实际有效期填写范围收敛
  （`ResolveCalibrationScanWindow` 以 `lastEquipmentRow` 定界）、下一处同列有效期表头
  开新表（`IsCalibrationHeaderText`→`BoundaryFound`）、带设备名的非法日期/年份越窗
  计入待查项（`IsCalibrationExpiryScanCandidate` 接受 `ceRejectParseFailed`/
  `ceRejectYearOutOfWindow`）、无设备名/隐藏行/普通数值不告警、边界查找计入扫描预算
  且超时只阻断不推断（modDeviceExpiryRefresh.bas L2577-2580，超时后由上游登记
  `CALIBRATION_SCAN_TIMEOUT` 阻断）。
- **ADR-0001**：本次把自动更新与有效期校验两条路径各自维护的截断口径收敛到一个
  Public Sub，是向单一执行缝隙靠拢而非新增平行流程，方向正确。
- **docs/agents/domain.md**：注释与提示使用"记录单/设备名称/有效期/扫描窗口/扫描预算"，
  未使用 _避免_ 同义词。

### 判断性意见（Fowler 基线）
1. **术语混用（轻微）**：CONTEXT.md L28 规定未扫完"只登记'扫描未完成'"，而代码注释/
   命名混用"扫描超时"——常量 `CALIBRATION_SCAN_TIMEOUT`、modDeviceExpiryRefresh.bas
   L2554"只能报扫描超时"、自测消息"边界夹具不应扫描超时"。提示文案本体
   （"扫描未完成，已达到本轮预算上限"）合规；建议注释与命名向术语表词汇靠拢。
2. **Duplicated Code**：合并列起止计算在 `CollectExpiredFromHeader`（L2630-2635）与
   `ScanCalibrationDatesFromHeader`（L6741-6746）手写两份，而同模块已有
   `MergedFirstColumn`/`MergedLastColumn`（L2158/L2166，新函数内部就在用），可直接复用。
3. **Data Clumps**：`ResolveCalibrationScanWindow` 8 参中 4 个 ByRef 出参
   （`scanLastRow/scanLastCol/windowTruncated/scanTimedOut`）成组旅行，可打包为窗口
   结果对象；`ScanCalibrationDatesFromHeader` 约 19 参延续既有风格。VBA 下改造成本高，仅记录。
4. **性能（判断性）**：边界查找对每个表头遍历"表头行+1 至区段末行 × 表头列"，
   多表头记录单为 O(区段×表头数)；有预算兜底（超时→阻断，符合"扫不完只登记"），
   但更易触顶，值得留意。
5. **CONTEXT.md 新段落**为无标题游离段且句中硬换行，与全文件"**术语**：…/_避免_：…"
   单行词条风格不一致；内容横跨"记录单设备校准有效期检查"与"设备有效期自动更新"
   两个词条，可考虑并入或注明归属。

## Spec（规格轴）

### 已实现并核实（逐条对规格）
- "按设备表实际边界扫描，仅在确有未扫描设备时提示"：`windowTruncated =
  (lastEquipmentRow > headerCell.Row + 40)`，只在窗口外确有带设备名的待查项时为真；
  下一表头 `BoundaryFound` 后其设备行不再延长前表（截断计算在 GoTo 之后仍执行，
  紧贴下一表头前一行（如 R44）的设备仍会正确触发提示）。
- "自动更新与有效期校验使用同一判断"：两条路径（`CollectExpiredFromHeader` L2641、
  `ScanCalibrationDatesFromHeader` L6757）均调用同一 `ResolveCalibrationScanWindow`。
- "保留 40 行窗口和扫描时间预算"：`RECORD_CALIBRATION_SCAN_DOWN_ROWS=40` 仍定窗口，
  边界遍历内含 `IsCalibrationScanBudgetExpired`，超时置位后调用方立即 `Exit Sub`，
  上游按 `CALIBRATION_SCAN_TIMEOUT`（severity 2）登记并阻断，不产出任何
  "缺字段/已核查"结论——与 CONTEXT.md L28 的"扫描未完成"语义一致。
- "不调整用户记录单版式"：diff 无任何版式写入。
- 验收"40 行以外存在设备日期、非法日期或越窗年份时仍提示"：自测夹具 R50 三种取值
  （合法日期 / `2026-13-45` / `9999-08-19`）各断言 1 条截断警告，覆盖三种计入路径。
- 验收"第二个有效期表头后的设备交给第二个表头扫描"：夹具 R45 追加表头后断言
  0 警告、2 个日期，双表头切分正确。
- 验收"真实工作簿的虚假窗口警告消失，真实设备过期错误保留"：`workbook-results.json`
  记录 window 3→0、expiry=2 保留、timeouts=0、issues 10→7；
  `scan-boundary-before.json`（修复前 FAIL：自动更新扫描截断警告数错误：1）与
  `scan-boundary-after.json`、`scan-boundary-regression.json`（6 项自测 PASS）留档。
  本轮审查未重新执行 Excel 自测，以上为仓库内已记录的验证证据。
- CONTEXT.md 新增段落逐句与代码行为核对一致（含"打印区较宽不再触发截断警告"——
  新代码把 `scanLastCol` 静默夹到 `sectionLastCol`，右侧不再产生截断警告）。

### 缺漏 / 部分实现
1. **合并单元格验收缺显式夹具（部分）**：规格验收"空白间隔、普通数值、隐藏行与
   **合并单元格**不造成误判"——前三种在 `RunCalibrationScanBoundarySelfTests` 有
   夹具，合并单元格按首格去重只有代码实现（`MergeArea.Cells(1,1)` + `seen` 字典），
   新自测没有合并单元格用例。风险低（既有自测覆盖合并表头解析），但验收证据不完整。

### 潜在偏差（规格措辞内的边界，非违规）
2. **"同列"限定词的隐含约束**：规格说"下一处**同列**有效期表头归属新表"。若上下
   堆叠的两张设备表表头列错位（超出前表表头列带），前表的边界查找找不到同列新表头，
   会把后表设备行计入前表 `lastEquipmentRow`，可能误报截断。行为符合规格字面，
   但属于潜在误报边缘，值得在遇到错位版式记录单时复核。
3. **边界查找不复用解析缓存（性能观察）**：`IsCalibrationExpiryScanCandidate` 走
   无缓存入口（`TryGetCalibrationExpiryDateForValidation` 传 `noCache`），与后续
   校验扫描（带 `parsedExpiryCache`）各解析一遍。预算兜底，非缺陷。

### 范围蔓延
- 无有害蔓延。`RunCalibrationScanBoundarySelfTests` 放在 modEmissionReportCore 与
  既有 `RunReportProofreadingCacheSelfTests` 等内嵌自测先例一致；CONTEXT.md 段落
  是领域文档同步（docs/agents/domain.md 的约定），非规格外行为。

## 结论

- Standards：5 条判断性意见，0 硬违规；最值得做的是复用 `MergedFirstColumn`/
  `MergedLastColumn` 消除合并列计算重复。
- Spec：0 缺失需求、1 条验收证据不完整（合并单元格夹具）、2 条边缘观察；
  最值得注意的是"同列表头切分"对错位版式的潜在误报。
- 交付工作簿内 VBA 与工作区源码语义一致，审查结论同时覆盖两者。

## 复现材料

- 工作簿 VBA 解包与对比脚本：`extract_raw.py`、`final_diff.py`（本目录）
- 解包产物：`extracted-utf8/`；对比报告：`final-diff.txt`
- 规格与验证证据：`../calibration-table-boundary/`（spec.md、issues/01、
  workbook-results.json、verify-workbook.ps1）、`../scan-budget-decoupling/scan-boundary-*.json`
