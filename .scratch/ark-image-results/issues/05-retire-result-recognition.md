# 05：退役结果识别功能，旧工作簿迁移清理

Type: task

Status: ready-for-human

## 需求

移除结果识别（图片/多格式识别、核对页确认写入）整套功能：删除 `modArkImageResults`、
`modArkImageMapping`、`modArkFileText`、`modArkJson`、`modArkResultTextScript` 及配套脚本和测试。
已装有旧模块的工作簿升级时要清理干净，同时不丢核对页上已有的识别结果与留痕。

## 已有决策

- 2026-09-23：**结果识别面板整页删除，不备份。** 面板（标记 `XFD1=ER_ARK_IMAGE_PANEL_V1`）上的
  模型/接入点、Base URL、自定义映射行随面板一起删除；功能已退役，这些设置不再有用途。
- 核对页（`XFD1=ER_ARK_IMAGE_REVIEW_V1`）保留：识别结果、人工覆盖留痕、标记和原始图片
  `ER_ARK_SOURCE_IMAGE` 都不动，只删除指向退役宏的按钮。
- 退役按钮按宏归属判定：本工作簿内 `modArkImageResults.*` / `modArkImageMapping.*` 的按钮一律删除；
  核对页上的同名按钮若绑定本工作簿的裸过程名（如 `ExtractResultFile`）也删除。外部工作簿的按钮、
  未标记页面上的用户按钮保留。
- 清理容错：主菜单入口遇到无法清理的页只提示、不阻断；导入脚本
  （`MigrateRetiredResultRecognition`）有任何警告即失败且不保存。
- 旧 API Key 凭据 `EmissionReport_LlmApiKey`：导入脚本另存成功后用 `cmdkey /delete` 删除，
  `-KeepRetiredApiKey` 可保留。只清理运行导入脚本的这台机器。

## 验证

- `tests/verify_legacy_workbook_migration.ps1`：导入迁移、退役模块移除、面板删除、核对页留痕与原始图片
  保留、业务模块与用户按钮保留、部分失败上报后重试、VBE 编译。
- `tests/verify_link_source_display.ps1`：回归通过。
