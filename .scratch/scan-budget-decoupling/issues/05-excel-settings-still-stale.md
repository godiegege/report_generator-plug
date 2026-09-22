# 05：Excel 仍读取自测残留配置，设备 45502987 查询失败

Type: bug

Status: resolved

Review: 待 Codex Review

## 现场与根因

用户提供工作簿：
`C:\Users\lyb\Desktop\19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm`。
截图为 `45502987` 的 `ROUND_TIMEOUT`。本次直接查询最初复现为约 5 秒后的
`NETWORK_ERROR`；没有复现截图中的历史错误码。

工作簿已包含批量查询和查询计时段实现，不是没有导入上一轮修复。
本机仍残留自测设置：`Script=%TEMP%\rad5C37A.vbs`、`Host=localhost`、`Port=8081`。
替身脚本现已不存在，所以脚本回退到内嵌副本，但主机仍读取 `localhost`。

关键证据：通过 PowerShell 删除三个值后，32/64 位 `reg query` 均看不到这些值，
但新建 Excel 进程内的 VBA `GetSetting` 仍返回上述三个旧值，临时诊断副本也确认
握手实际发往 `localhost:8081`。底层注册表视图差异的具体机制未进一步确认。
因此仅在 Excel 外删除并检查注册表，不能证明 Excel 已恢复生产配置。

## 处理

- 保留原三个配置值备份：`../stale-bridge-settings-20260921.json`。
- 在 Excel 内先精确匹配上述旧主机和替身路径，再通过 VBA `DeleteSetting`
  清除 Script、Host、Port，恢复内嵌脚本与默认 `192.168.133.24:8081`。
- 关闭 Excel 后新建进程再次读取，三个值均为缺失，生产默认配置持续生效。
- 原工作簿以只读方式打开，诊断模块仅在内存中注入，关闭时不保存。
- 临时阶段日志及脚本副本已删除。保留可重复运行的诊断脚本，默认仅查询；
  `-RepairSettings` 只处理精确匹配的这组残留配置。

## 实际验证

命令：`& .scratch/scan-budget-decoupling/diagnose-live-device.ps1`。

- 真实查询成功：`QUERY_SUCCESS`；不带诊断埋点的两次查询耗时 1418ms、1328ms。
- 命中出厂编号 `0045502987`，管理编号 `BZ26090009`，仪器名称“电子天平”。
- 最近校准日期 `2025-08-27`，有效期 `2026-08-26`。
- 对原工作簿 `记录单!277:367` 调用实际设备刷新入口，试验结束日按原现场
  `2026-08-29` 传入，得到 `记录单!R320`：“日期相同，未更新。仍过期，阻断。”
  不再出现 `ROUND_TIMEOUT` 或 `NETWORK_ERROR`。
- 本次没有修改生产代码，没有运行全量自测；查询成功不等于设备在试验当日有效。

## Comments

2026-09-21：补充议题 04 的现场恢复验证缺口。以后恢复配置必须以新 Excel 进程内
`GetSetting` 和真实设备查询为准，不能只以 PowerShell 注册表视图或根路径 probe 为准。
