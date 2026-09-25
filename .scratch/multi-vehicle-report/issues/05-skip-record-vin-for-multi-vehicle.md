# 05：多车报告跳过记录单 VIN 一致性校对

Status: resolved

**What to build:** 多车报告不做记录单与报告 VIN 一致性校对（记录单 VIN 由用户人工维护），
校对结果登记一条不阻断的提示“多车报告，记录单 VIN 由人工核对”。

**Blocked by:** 02

- [x] 多车报告不用任一槽位 VIN 与记录单比较，也不报不一致。
- [x] 提示为不阻断级别，每份多车报告只登记一次。
- [x] 单车报告照旧比较。
- [x] 每条新断言做定点变异验证；既有 VBA 自测与 Excel 门禁全部通过。

## Comments

- 2026-09-26 实现完成。跳过判定放在整轮校对的编排层（`RunReportProofreading`）：
  `CollectReportVehicleSet` 返回 `isSlotLayout` 为真时不再调用
  `modReportValidation.ValidateRecordReportConsistency`，改为登记一条
  `RecordVinManualCheckType`（「记录单与报告一致性」）检查类型的结果行——级别
  severity 1（警告，提示级、不阻断，`CountProofreadingErrors` 不计入），位置为
  报告名，当前内容「记录单 VIN」，说明文案逐字采用 CONTEXT.md
  「记录单与报告一致性校对」的规定文本「多车报告，记录单 VIN 由人工核对」。
  记录单缺失（含区段未找到）等该检查的基础设施结论随整项检查一并跳过，不另报。
  检查类型用完整术语而非截短：CONTEXT.md 设备有效期条目把「记录单一致性校对」
  列为 _避免_ 词，截短标签会与之混淆（code-review 术语漂移项的修正）。
- 出具侧行为披露（提示级别选择的依据）：severity 1 的提示行会计入出具前的
  「需要确认 X 项」非阻断确认框（`ConfirmNonBlockingProofIssues`，默认「否」），
  干净的多车报告由原先零打扰放行变为出具时需人工确认一次。这正是提示级
  「不得静默略过」的既定语义（与里程提醒、能量参数缺参提示同一通道）；
  若改用 severity 0（通过）则提示行几乎不可见，违背本票目的。
- 判定口径（解释记录）：跳过条件是"识别出样车槽位布局"（`isSlotLayout`），
  与规格「四个字段都找不到标签即为单车报告，走现有读取路径」一致——
  名单外报告与零标签的多车模板报告都走既有单车比较，不提示；部分标签的
  模板异常报告沿用既有阻断（`MULTI_VEHICLE_SLOT_LAYOUT_PARTIAL`）与
  既有读取路径，本票不另改。批内每份多车报告登记一次：单车轮恰一条
  （计数断言钉死），全轮恰每份多车报告一条（排气 + 曲轴箱 = 2，且证明名单外
  的蒸发不出提示）。
- 自测新增两步（`RunMultiVehicleReportSelfTests` 末尾）：
  - `record-vin-notice`：记录单 VIN 改为与所有槽位都不一致的合法 VIN →
    不得出现 `RECORD_REPORT_FIELD_MISMATCH`；恰一条提示行，级别「警告」、
    文案与检查类型按字面量断言（期望值钉在模块常量
    `RECORD_VIN_NOTICE_EXPECTED_CHECK_TYPE`/`RECORD_VIN_NOTICE_EXPECTED_TEXT`，
    防止变异提示文案或检查类型后断言跟着变）。
  - `record-vin-single-car`：给名单外的蒸发表补一个 VIN 不一致的记录单区段 →
    仍报一条阻断的 `RECORD_REPORT_FIELD_MISMATCH`，且不出现提示行。
- 定点变异 M31–M35（`.scratch/multi-vehicle-report/run-mutations.ps1`）全部
  CAUGHT 于各自场景标记，恢复后无残留：M31（跳过被还原成比较）、
  M32（提示级别降为「通过」）、M33（提示文案变成「由人工填写」）、
  M34（单车也跳过，红于 `record-vin-single-car`）、M35（提示行检查类型清空，
  计数断言转红）。变异覆盖口径沿用 04 票先例：本票新决策点（跳过、提示
  行数/级别/文案/检查类型、单车比较）各有着落的变异；新断言中的 `slotRows=0`
  子句是防交互回归的护栏，钉住的是 02/03 已落地并由 M1–M27 覆盖的既有规则，
  不重复造变异。
- 顺带修复一个被新分支首次暴露的接缝缺陷：`CollectReportVehicleSet` 的
  `isSlotLayout` 是 ByRef 出参，但名单外报告早退路径不写回，批内循环里
  会把上一份多车报告的 True 残留给下一份名单外报告（变异 M31 诊断时由
  蒸发出提示的转储证实）。修法：出参在函数入口统一定义为 False，
  每个退出路径都有定义；该修复同时被全轮计数断言（=2 而非 3）钉住。
- 既有自测与 Excel 门禁：`run-one.ps1 all` 12 项全部 PASS，无意外对话框日志；
  评审修正（检查类型标签、常量改名）后复跑多车自测与 M35 变异、再跑
  `run-one.ps1 all` 12 项复核。
