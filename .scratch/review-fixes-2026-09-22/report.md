# 第五轮审查修复：P1 缺失映射模块 + P2 零阻断自测假阴性

日期：2026-09-22/23。对象：第五轮静态审查（仅读码、未运行宏）报告的两条发现。
方法：逐条核实 → 修复 → 隔离 Excel COM 验证（含变异试验）。

## 结论

| 发现 | 结论 | 修复 |
| --- | --- | --- |
| P1：`modArkImageResults.bas:482` 调用不存在的 `modArkImageMapping` | **属实** | 新增 `modArkImageMapping.bas`，见议题 `../ark-image-results/issues/02-apply-image-review-results.md` |
| P2：零阻断边界自测只数警告/阻断，表头漏识时假通过 | **属实** | `AssertCalibrationScanBoundaryCase` 增加"已核查"通过行断言，见议题 `../calibration-table-boundary/issues/03-zero-blocked-false-negative.md` |

## P1 修复要点

- 新模块实现核对页确认写入：核对页定位（活动页优先，多张核对页要求激活）、
  逐行校验（确认=是、状态=待核对、原因必填、目标存在、地址合法、值非负数值、
  单位一致不换算）、写入后留痕、`MarkReportContentChanged` 登记内容变更。
- 错误族 `vbObjectError + 2812`（与 2811/2810 同族）；按钮入口捕获后以提示框
  展示，不弹 VBA 调试框。
- 设计在 09-23 被第六轮审查进一步精炼（报告编号+覆盖字段留痕、`ArkReviewColumn`
  枚举、21 列布局、先留痕后落笔），以 `../ark-image-results/issues/03-override-audit-trail.md`
  与当前源码为准。

## P2 修复要点

`AssertCalibrationScanBoundaryCase`（modEmissionReportCore.bas:6720 起）新增：
当 `expectedWarnings = 0 And expectedBlocked = 0` 时，校验路径结果行中必须存在
G="通过" 且 F 列含"已核查"（`U("5DF2,6838,67E5")`）的通过行。该文案只在表头被
识别、日期逐格核查且无过期的成功分支（:6418-6424）写出，表头漏识时必然缺失。
只对零阻断用例启用（阻断行本身已证明表头被识别；通过行仅在 `expiredCount = 0`
时写出，无条件启用会误报非零用例）。

## 验证（`run-verify.ps1` / `verify.json`，隔离 Excel COM，退出码 0）

- **A 自测**：`RunCalibrationScanBoundarySelfTests` PASS、`RunAllDeviceExpiryTests`
  七个子项全 PASS——P2 新断言在正常路径不误伤。
- **B 端到端**：核对页夹具 → `ApplyReviewedImageResults` → 目标写入、留痕齐全、
  `__ReportDataChangedAt` 修订计数递增（缓存失效同人工改动口径）。
- **C 拒绝路径**：未确认/缺原因/状态缺失/单位不一致/非法地址各行拒绝原因写回
  结果列，目标单元格未被改动。
- **D 变异试验**：在 `IsCalibrationValidityHeaderCell` 空文本守卫后插入
  `Exit Function`（表头彻底漏识）→ 边界自测立即
  `FAIL: 零阻断用例缺少"已核查有效期"通过行…`，报错直指新断言；还原后复跑 PASS。
  证明零阻断用例不再可能静默全绿。
- **E 导入冒烟**：`tools/import_modules_into_workbook.ps1` 真实导入 16 个根模块
  （含新模块），`modArkImageMapping` 在组件列表中、跨模块调用探针可解析。
- `modEmissionReportCore.bas` 编辑后完整性：CRLF 20896 行、严格 UTF-8 有效。

## 验证过程中发现并解决的环境问题

1. **`NumberFormat = "General"` 在中文版 Excel 报 1004**（VBA 与 COM 同样失败）：
   "General" 是区域相关格式名。生产代码只用区域无关的 `"@"`，不受影响；验证
   夹具去掉该设置（新工作簿默认即 General）。
2. **修订计数是递增值而非 1**：Part A 自测初始化 SheetChange 追踪器后，夹具
   建立的每个单元格写入都递增修订（实测 31）——断言改为"写入后递增"。
3. **变异语句括号失衡**：对多行 If 条件做局部改写易破坏括号配平（编译错误把
   Excel 送进调试态、RPC 断链）；改为整行插入/删除 `Exit Function`。

## 记录

- 议题：`../ark-image-results/issues/02-apply-image-review-results.md`（P1）、
  `../calibration-table-boundary/issues/03-zero-blocked-false-negative.md`（P2）。
- 工件：`run-verify.ps1`、`verify.json`、`p1-smoke.xlsm`（导入冒烟产物）、
  `dialogs.log`（弹窗记录：写入/拒绝汇总与无核对页提示均符合预期）。
- 未运行业务工作簿；生产源码仅改 `modEmissionReportCore.bas`（P2 断言）与新增
  `modArkImageMapping.bas`（P1）。
