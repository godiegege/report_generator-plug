# 01：锁定重叠扫描窗下的唯一计数

Status: ready-for-agent

**What to build:** 在现有报告校对工作流自测中，同时锁定解析失败提示的唯一计数与
唯一位置。三个唯一解析失败单元格必须稳定输出 `COUNT=3`，重叠扫描窗中的地址各出现一次。

**Blocked by:** None (can start immediately).

- [x] 通过现有完整校对入口生成结果表，不新增生产测试接口。
- [x] 复用现有结果字段读取能力取得解析失败提示的“当前内容”。
- [x] 断言三个唯一解析失败位置对应 `COUNT=3`。
- [x] 保留重叠区域内两个地址各出现一次的断言。
- [x] 断言条件和失败消息复用同一个已读取值，失败消息包含实际“当前内容”。
- [x] 临时恢复重复计数行为时，新断言能够失败；恢复后不残留变异代码。
- [x] 日期接受集合、年份窗、拒绝原因、警告级别和提示文案保持不变。
- [x] 两个 Excel 门禁均满足全部 13 项期望，10 项 VBA 自测全部 PASS，退出码为 0。
- [x] 无意外对话框日志，两个结果 JSON 无内容漂移。

## Comments

2026-09-19（实施完成，仍待独立审查）：本票已实现，证据如下。

**改动**：`modEmissionReportCore.bas` 的 `RunDeviceRefreshWorkflowSelfTests` 内新增
`parseFailCountText`，经既有通用读取器 `ProofreadingResultFieldAtLocation(..., "F")`
读取解析失败提示行的「当前内容」（F 列，本处为 `COUNT=n`），断言 `COUNT=3`；断言条件与
失败消息共用这一个已读值，失败消息打印实际内容。**生产代码未改**：diff 只在自测函数内
新增 21 行。

**定点变异红态**（只把计数递增提到去重判断之前，即「地址唯一、计数重复」的半回归，
地址去重保持不变）：

```text
RESULT: FAIL: -2147219764 - 解析失败提示的计数必须按唯一单元格计：三个唯一解析失败格（C5、C12、C13）必须数出 COUNT=3，当前内容：COUNT=5
```

同一变异下 C12、C13 的「地址只出现一次」断言仍然通过——新断言钉住的正是计数这一维，
而不是与旧断言重复；还原后复跑 `RESULT: PASS`，工作树无残留变异代码。

**门禁与静态检查**：`run-review.ps1` 与 `run-review-fix-checks.ps1` 均
`all 13 expectations satisfied`、退出码 0、各 10 项 VBA 自测 PASS、无 `dialogs.log`；
两个结果 JSON 与入库版本的 blob 哈希一致（`git hash-object --path` 对比 `HEAD:`，
无内容漂移）；`tools/build_bridge_script_module.py --check` 一致（74963 字节，
SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`）；`git diff --check` 退出码 0；
新增行均 ≤100 列；`.bas` 保持无 BOM、纯 CRLF。

**留给议题 02 的事项**：修复报告口径更正与 09-19 三份 diff 快照刷新属 02 的范围，
本票未改动 `fix-report.md` 与 `_*.diff.utf8.txt`。
