# 25: 打印保留原始页面缩放

**Type:** bug

**Status:** resolved

**Blocked by:** none

**What to fix:** 打印和预览前不得重设工作表的页面设置。特别是记录单不能强制纸张、方向或边距，因为这些设置会改变原界面配置的实际缩放效果。

## Acceptance Criteria

- [x] 打印前不改写 Zoom、FitToPagesWide 或 FitToPagesTall。
- [x] 打印前不改写纸张、方向、页边距等会影响原始缩放布局的页面设置。
- [x] 记录单的数据准备仍可正常进行。
- [x] VBA 自测通过。

## Answer

- 移除了打印准备阶段对记录单 `PageSetup` 的强制设置。
- 缩放、方向与页边距均由原工作表页面布局决定。
