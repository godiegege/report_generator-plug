# 17: 按公式语法解析外链来源与链接序号

**Type:** task

**Status:** resolved

**Blocked by:** none

**What to build:** 链接替换设置的扫描、使用次数统计和新源校验共用一个按公式语法工作的外链解析器：
每条公式只解析一次，得到带路径或仅文件名的来源与 `[n]` 链接序号引用，再按统一规则归属到
当前链接。取代原先"公式文本包含 `[文件名]` 即算引用"的子串匹配。

**Out of scope:** 不改外链替换、归档脱敏流程本身；不实现
`.scratch/link-map-drum-hints/plan.md` 的结果文件侧取数位置提示（该计划仍为 needs-triage）。

## Acceptance Criteria

- [x] 引号内路径、文件名、工作表名中的转义单引号（`''`）按各自引用解码，不截断来源路径。
- [x] 字符串常量（含转义双引号）与结构化引用（含嵌套括号、转义符、数字列名）中的方括号
      不产生外链来源，也不当作链接序号。
- [x] 带路径的来源按归一化完整路径（含 URL 编码）归属；不同目录的同名文件互不混淆。
- [x] 无路径来源仅在文件名于候选链接中唯一时归属；`[n]` 只在当前链接序号范围内有效。
- [x] 新源校验：存在同名旧链接时，无路径引用不算作新源（宁可提示"替换未确认"，不误报成功）。
- [x] 已打开源工作簿的外链按归一化文件名去重，不在链接表中产生重复行。
- [x] 同一位置对同一链接只计一次使用次数。

## Test Notes

运行 `RunReportPackageSeamSelfTests`（含 `RunExternalWorkbookSourceParsingSelfTests`）与
`tests/verify_link_source_display.ps1`（真实外链 + 已打开源 + 目录名含单引号）。

## Comments

2026-09-26：补票留痕。需求起源为 `.scratch/code-review-2026-09-25/report.md` Standards
判断题 1（`ExternalWorkbookSourceAlreadyKnown` 键归一化不对称）及其后续修复；
`.scratch/code-review-2026-09-26/report.md` 指出该重构无正式票据。
同日按该审查意见把查找表与计数状态捆成 `LinkLookup` / `LinkUsageTally`，并移除纯转发的
`ExtractExternalWorkbookSources`。
2026-09-26：`run-one.ps1 all` 14 项自测全部 PASS，`tests/verify_link_source_display.ps1` PASS。
