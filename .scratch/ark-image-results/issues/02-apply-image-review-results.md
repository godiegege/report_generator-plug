# 02：图片识别核对页缺少写入执行模块，确认写入按钮调用未定义模块

Type: bug

Status: resolved

## 原因与修复

静态审查发现：`modArkImageResults.bas` 第 482 行调用
`modArkImageMapping.ApplyReviewedImageResults`，但仓库与核对页工作簿中都不存在
`modArkImageMapping` 模块。按 `tools/import_modules_into_workbook.ps1` 导入全部根
模块后，核对页"确认写入选中项"按钮（OnAction
`'workbook'!modArkImageResults.ApplyReviewedImageResults`）一触发即报
"子过程未定义"。

修复：新增根模块 `modArkImageMapping.bas`（约 270 行，与兄弟模块
`modArkImageResults.bas` 同风格：纯中文字面量、LF、无 BOM、`Option Private Module`），
实现核对页的确认写入执行：

- 仅处理带 `ER_ARK_IMAGE_REVIEW_V1` 标记的核对页；活动页不是核对页且工作簿内
  恰有一张核对页时使用它，多张时要求先激活，避免写错页。
- 逐行校验后写入：确认列（L）=是、识别状态（G）=待核对、覆盖原因（M）必填、
  目标工作表存在、目标单元格地址合法（`^[A-Z]{1,3}[1-9][0-9]{0,6}$`）、识别值
  非空且通过 `modArkImageResults.IsMeasurementNumber`（非负测量数值）、原单位（E）
  与目标单位（K）完全一致——不自动换算，与规格一致。
- 写入目标单元格置文本格式（`NumberFormat="@"`）后写值；每行在核对页留痕：
  N=处理结果、O=原内容/公式（公式加"公式: "前缀，空单元格记"(空)"）、
  P=操作时间、Q=操作人（查询账号，缺省回退本机用户名）、R=写入值。
  与 CONTEXT.md 人工覆盖留痕字段（报告编号除外，由核对页行自身定位）对应。
- 写入成功后调用 `modEmissionReportCore.MarkReportContentChanged ThisWorkbook,
  targetSheet`，与人工改动同口径登记内容变更、使下一轮校对重新执行
  （不使用 `clsReportProofreadChangeTracker`——该类只是 SheetChange 事件钩子，
  无 RecordChange API）。
- 拒绝行把原因写回 N 列（"拒绝：…"），已写入行不重复落笔；目标已写但留痕失败时
  结果列区分"已写入…留痕未完成"，不把留痕失败谎报为写入失败。
- 错误统一 `Err.Raise vbObjectError + 2812`，来源 "modArkImageMapping"
  （与 modArkImageResults 的 2811、modArkJson 的 2810 同族）；按钮入口
  `ApplyReviewedImageResults` 与同模块其他入口一致，捕获后以提示框展示，
  不弹 VBA 运行时调试框。

## 验证

2026-09-22，隔离 Excel COM 实例（`.scratch/review-fixes-2026-09-22/run-verify.ps1`，
弹窗看门狗 + 桥接注册表兜底还原，未运行业务工作簿）：

- Part B/C 端到端：按 `CreateReviewSheet` 契约构造 6 行夹具（合法写入、未确认、
  缺原因、状态缺失、单位不一致、非法地址 A0），调用
  `modArkImageResults.ApplyReviewedImageResults`：合法行写入目标且留痕五列齐全、
  `__ReportDataChangedAt` 修订计数在写入后递增（缓存失效同人工改动口径）；四类拒绝行
  原因写回 N 列、目标单元格未被改动。
- Part E 导入冒烟：`tools/import_modules_into_workbook.ps1` 真实导入全部根模块
  （含新模块）后，`modArkImageMapping` 在组件列表中、跨模块调用探针可解析。
- 全部结果见同目录 `verify.json`，退出码 0。

## Comments

2026-09-22：第五轮静态审查（仅读码、未运行宏）报告 P1：确认写入按钮调用未定义
模块，导入后必现"子过程未定义"。核实属实（全仓 grep 仅此一处调用、无模块定义），
已按上述方案修复并验证。

2026-09-23：复核发现 09-22 的验证记录与实际不符——最近一次 `verify.json` 中 Part B
失败（夹具把递增的修订计数硬编码为 `=1`，而 Part A 自测已把它推到 31），Part D 变异
语句括号失衡导致编译错误、Excel 崩溃。已修正夹具（改为断言计数递增；变异改为在
`IsCalibrationValidityHeaderCell` 空文本守卫后插入 `Exit Function`），并把写入入口
改为提示框报错。复跑 A–E 全部 PASS，退出码 0。生产代码的写入逻辑本身无缺陷。

2026-09-23：本文"原因与修复"中的列位描述（N=处理结果、O/P/Q/R 留痕）属 19 列旧
布局，已被 `03-override-audit-trail.md` 的 21 列新布局（含报告编号、覆盖字段，
列位走 `ArkReviewColumn` 枚举）取代；P1 本体结论（缺失模块已补齐、按钮可解析、
写入与留痕可用）不变。
