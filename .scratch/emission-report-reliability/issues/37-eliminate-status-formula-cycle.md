# 37: 消除自动化设置状态公式的循环引用风险

**Type:** bug

**Status:** resolved

**Blocked by:** none

**Label:** ready-for-agent

## What to fix

Excel 在运行插件后提示循环引用。自动化设置 H/I 列目前使用易失性的 VBA 工作表函数来显示报告编号和状态；这些函数会在每次计算时读取工作簿其他区域，扩大公式计算链并可能触发循环引用警告。

## Repair options

| Priority | Option | Evidence | Risk |
| --- | --- | --- | --- |
| 1 | 刷新时将 H/I 写为静态值，保留现有解析规则 | H/I 只是信息展示；刷新入口已经在初始化与配置更新后执行 | Low |
| 2 | 保留公式但移除易失性标记 | 仍存在 VBA UDF 的隐式依赖，无法彻底消除循环风险 | Medium |
| 3 | 重构全部报告编号与状态解析逻辑 | 超出显示字段的故障范围 | High |

## Acceptance Criteria

- [x] 自动化设置 H/I 在刷新后不包含公式，并显示与既有规则一致的报告编号和状态。
- [x] 新建和已有自动化设置页都使用同一静态刷新行为。
- [x] 旧版工作簿中的 H/I UDF 公式会在下一次初始化被迁移为静态值。
- [x] 完整 VBA 自测与静态检查通过；修复版工作簿已生成且包含完整生产模块集。

## Comments

2026-09-01：用户确认按诊断建议修复循环引用风险。

## Answer

采用优先级最高的局部修复：`RefreshAutomationSettingsRunStatus` 不再写入 H/I 的 VBA UDF 公式，而是调用相同的报告编号和状态解析器并写入静态值。旧公式会在下一次插件初始化时被替换，因此迁移不需要用户手动编辑单元格。

保留旧 UDF 仅用于旧版兼容，并移除其 `Application.Volatile` 标记，避免尚未迁移的工作簿因任何单元格变更反复进入完整计算链。自测覆盖了隐藏 E7 报告的编号、状态、旧 UDF 公式迁移与公式清除行为；`RunReportPackageSeamSelfTests` 返回 `PASS`。
