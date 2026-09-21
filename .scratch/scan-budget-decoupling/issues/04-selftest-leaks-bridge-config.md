# 04：自测崩溃会把桥接配置留在注册表里，之后的真实校对全部 ROUND_TIMEOUT

Type: bug

Status: resolved

Blocked by: none

**What to build:** 让自测手架在任何退出路径上都还原桥接配置。

## 缺陷

`RunCalibrationBridgeProcessSelfTests` 在开头执行

```
modCalibrationBridge.ConfigureCalibrationBridge tempScript, "localhost", 8081
```

把 `HKCU\Software\VB and VBA Program Settings\EmissionReport\CalibrationBridge`
的 Script / Host / Port 改成「替身脚本 + localhost」，由该过程的 `Cleanup` 块调用
`RestoreBridgeSettings` 还原。Excel 崩溃、被强杀或自测中途编译失败时 `Cleanup` 不会跑，
配置就留在注册表里。

更糟的是这份污染会自我延续：之后每一次自测在开头用
`GetSetting(..., "__MISSING__")` 捕获「原值」，捕到的已经是被污染的值，
结束时又照样还原回去。于是它一直粘着，直到有人手工清理。

后果：此后所有真实校对都按被污染的配置走——脚本用 `%TEMP%` 里的自测替身，
主机用不存在的 `localhost:8081`（真实计量服务在 `192.168.133.24:8081`），
设备查询表现为 `ROUND_TIMEOUT`，而代码本身没有任何问题。
这个症状与「整轮查询预算不够」完全一样，极易误判成议题 02/03 的回归。

**Out of scope:** 不改自测本身改写配置的做法（它需要真实子进程路径）；
不改 `ConfigureCalibrationBridge` 的接口。

## Acceptance Criteria

- [x] 手架在启动 Excel 之前快照 Script / Host / Port 与键是否存在。
- [x] 手架在 `finally` 里无条件还原：原本没有的值删掉，原本有的写回；
      键原本不存在则整键移除。
- [x] Excel 被强杀（`Cleanup` 不跑）时注册表无残留。
- [x] 11 项 VBA 自测全部 PASS，跑完注册表无残留。

## Test Notes

确定性验证：照搬手架新增的快照/还原两段，中间人为污染并抛错，断言 `finally`
还原到运行前状态（见 Answer 的实测记录）。

## Comments

2026-09-21：2026-09-21 11:12:58 那次真实校对报设备 45502987 `ROUND_TIMEOUT`，
起初被当成议题 03 没修好。排查发现注册表被 10:10:16 那次崩溃的自测污染：
`Script=C:\Users\lyb\AppData\Local\Temp\rad5C37A.vbs`、`Host=localhost`。
判定依据：该键下只有自测写的三个值；`%LOCALAPPDATA%\EmissionReport\bridge\`
从 9-15 起一直在释放内嵌副本，而内嵌释放只在没有配置部署路径时才发生；
实测 `localhost:8081` 不通、`192.168.133.24:8081` 通。

## Answer

**`.scratch/scan-budget-decoupling/run-full-suite.ps1` 与 `run-one.ps1`**

- 启动 Excel 之前记录 `$bridgeKeyExisted` 与三个值的快照；
- `finally` 段首无条件还原：`$null` 的值用 `Remove-ItemProperty` 删掉，
  有值的用 `Set-ItemProperty` 写回；键原本不存在则 `Remove-Item -Recurse`。
  还原放在 `$book.Close` / `$excel.Quit` 之前，Excel 已死也照样执行。

**现场恢复**

- 导出存档后删除被污染的三个值，回到默认（内嵌副本 + `192.168.133.24:8081`）；
- 删除残留的替身脚本 `%TEMP%\rad5C37A.vbs`；
- 用内嵌脚本对真实服务做一次 probe：272ms 返回 `REACHABLE HTTP_404`（正常结果）。

**实测**

- 全量自测 11 项 ALL PASS，跑完注册表无残留；
- 确定性验证快照/还原两段：污染后抛错，`finally` 还原至无残留，PASS。
