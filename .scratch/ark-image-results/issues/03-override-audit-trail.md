# 03：确认写入的人工覆盖留痕缺报告编号与字段名；核对页列位两处维护

Type: bug

Status: resolved

## 原因与修复

第六轮审查（P2）：`modArkImageMapping.ApplyRow` 可改写正式报告单元格，但核对页没有
报告编号列，也没有把字段名作为覆盖记录保存，不满足 CONTEXT.md「人工覆盖留痕」
（报告编号、字段名、原值、新值、操作人、操作时间、覆盖原因、确认结果）。
维护性：`CreateReviewSheet` 与 `modArkImageMapping` 各自硬编码列位。

修复：

- 列位集中到 `modArkImageResults` 的 `ArkReviewColumn` 枚举与
  `ARK_REVIEW_HEADER_ROW / ARK_REVIEW_FIRST_DATA_ROW / ARK_REVIEW_LAST_COLUMN`；
  列头由 `ReviewHeaders()` 按枚举逐列赋值。两个模块都只引用枚举，核对页识别统一走
  `modArkImageResults.IsImageReviewSheet`，删去映射模块里重复的标记常量。
- 核对页新增「报告编号」（人工填写区）和「覆盖字段」（留痕区）；列头改为与留痕要求
  一致的「确认结果」「原值/公式」「新值」。新布局：I 目标工作表、J 目标单元格、
  K 目标单位、L 报告编号、M 确认写入、N 覆盖原因、O 确认结果、P 覆盖字段、
  Q 原值/公式、R 操作时间、S 操作人、T 新值、U 车辆标识。
- 报告编号规则：必填且须多于三位（沿用 `IsReportNumberEligibleForPdf` 口径）；
  目标是「自动化设置」登记的报告页时，以新增的
  `modEmissionReportCore.GetConfiguredReportNumberForSheet` 按出具口径解析出的编号
  为准，填写不符即拒绝；记录单等未登记页（可承载多份报告）采信人工填写的编号。
  生成核对页时，对登记的报告页预填该编号。
- 覆盖字段记为「类别/指标/阶段 -> 工作表!单元格」。
- 先写留痕再改目标单元格：留痕写不进去就不落笔；目标未改动的失败会清掉
  写了一半的留痕，避免看起来像写过。

旧版核对页（19 列布局）不兼容，需重新识别生成。

## 验证

2026-09-23，隔离 Excel COM 实例（`.scratch/review-fixes-2026-09-22/run-verify.ps1`）：
A–E 全部 PASS。Part B/C 夹具的列头直接取 `ReviewHeaders()`，新增用例：报告页编号
查询（登记页返回表头编号、记录单返回空）；报告页写入留痕八项齐全；记录单配合人工编号
写入；缺报告编号、编号与报告页不符两类拒绝，且拒绝行无留痕、目标未改动。
`CreateReviewSheet` 需要真实图片与 VBA Collection，未做端到端调用，只通过编译
（同模块的 `ReviewHeaders` 已被调用）。
