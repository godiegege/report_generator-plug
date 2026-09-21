# 03：批量预算强杀丢结果、探测脱离预算、调用方不按协议容量切批

Type: bug

Status: resolved

Blocked by: none

**What to build:** 修掉议题 02 落地后暴露的三处缺陷——两处让验收条件名存实亡，
一处是调用方没有兜住桥接的协议容量。

## 缺陷

**P1 批量预算耗尽时丢掉已完成结果（确定性，不是竞态）。**
父进程把 `remainingMs` 同时用作交给子脚本的 `budget_ms` 和自己的强杀截止时间
（`modCalibrationBridge.QueryDevices` / `RunBridgeProcessOnce`），而子脚本的表在
`InitClient` 才起（cscript 启动、载入 MSXML、读标准输入之后），
`ExecuteBatch` 又是在自己的预算末尾才把整批结果一次性序列化写出。
于是"子截止 − 父截止 = 进程启动开销 + 父侧建请求开销 > 0"恒成立，
结果还没写完进程就被杀了。加之 `exitCode = BRIDGE_TIMED_OUT` 分支直接整批兜底、
根本不解析 `stdOutText`，已经查到的设备一台也带不回来——
议题 02 那条"已查到的结果照常带回"的验收条件被父进程抵消。

**P2 连接探测不再受 8 秒查询预算控制。**
`ProbeCalibrationService` 调 `StartRoundBudget` 后没有打开查询计时段，
而议题 01 之后整轮预算只累计计时段内的耗时（`GetRoundElapsedMs`），
因此 `RunBridgeProcessOnce` 里的看门狗永远看不到预算耗尽。
服务端挂死时要等 `cscript //T` 的 13 秒兜底，返回的也不是 `ROUND_TIMEOUT`
而是 `BRIDGE_FAILED`。同一原因下，`RunBridgeProcess` 里那道
"预算已耗尽就不再重试"的刹车对探测也一起失效。

**P3 调用方未兜住桥接的协议容量。**
`PrefetchDeviceQueries` 把整个区段的待查编号一次发出，全链路没有分批；
桥接超过 `MAX_BATCH_DEVICES = 256` 台或请求超过 `MAX_REQUEST_CHARS = 65536`
字符即判 `CONFIG_INVALID`，该失败对整批成立，整批设备一台也查不成。
记录单扫描一个区段能收集多少台并无上限（区段内的有效期表头数量不封顶），
架构上不设防。按 8 位编号估算每台约 41 字符，256 台约 11KB，
真正先撞到的是台数上限，不是长度上限。

**Out of scope:** 不改 30000ms 额度；不改扫描窗口；不改 `bridge.vbs`
（因此不必重新生成内嵌副本与 SHA）；不改查询 SQL 与匹配口径。

## Acceptance Criteria

- [x] 交给子脚本的业务截止时间严格早于父进程的强杀截止时间，差额留给收尾与序列化。
- [x] 整轮超时时先按响应回填，已经写出的结果照常带回；只有没写出的设备记 `ROUND_TIMEOUT`。
- [x] 回填本身出错不得把超时改判成桥接失败：已回填的留下，其余照走超时兜底。
- [x] 连接探测包在查询计时段内，挂死时由父进程的预算看门狗收手并返回 `ROUND_TIMEOUT`，
      不等脚本宿主 `//T` 的兜底超时。
- [x] 探测结束后计时段已合上，整份预算状态按探测前的快照还原。
- [x] 超过 256 台时按容量切批，每批各起一个子进程，每台设备都有结果，不出现整批失败。
- [x] 编号异常长导致请求超过 65536 字符时对半再拆；拆到只剩一台仍超长才照常发出。
- [x] 批与批之间重新看整轮预算，预算中途耗尽时剩下的批不再启动，已查完的批结果保留。
- [x] 5 项定点变异各自使对应断言转红；11 项 VBA 自测全部 PASS。

## Test Notes

`.scratch/scan-budget-decoupling/run-full-suite.ps1`；单项用
`run-one.ps1 -Tests RunCalibrationBridgeProcessSelfTests`。

## Comments

2026-09-21：由议题 02 落地后的代码复核发现，三条都在本轮修掉。

## Answer

**`modCalibrationBridge.bas`**

- 新增协议容量常量 `MAX_BATCH_DEVICES = 256` / `MAX_REQUEST_CHARS = 65536`
  （与 `bridge.vbs` 对齐）与序列化宽限 `BRIDGE_SERIALIZE_GRACE_MS = 1500`。
- `QueryDevices` 拆成"读凭据 + 按容量切批"，单批执行下沉到新的 `QueryDeviceChunk`；
  凭据按值传入，整轮只读一次。新增 `SubCollection` 供超长请求对半拆分。
- `ScriptBudgetMs` 统一"交给子脚本的业务截止时间 = 剩余预算 − 序列化宽限"的口径，
  批量与探测共用；强杀截止时间仍按剩余预算算。
- `ApplyTimedOutBatch` 统一整轮超时的结果归集：先 `MergeBatchResponse` 回填，
  再逐台兜底 `ROUND_TIMEOUT`。`ApplyBatchResponse` 拆出 `MergeBatchResponse`
  （只回填、不兜底），两条路径共用同一套解析。
- `ProbeCalibrationService` 把 `RunBridgeProcess` 包进
  `BeginQuerySegment` / `EndQuerySegment`，计时段的兜底合上仍靠 `Cleanup` 的状态还原。

**`modCalibrationBridgeSelfTest.bas`**

- 替身脚本新增：回显 `budget_ms`（`BUDGET` 设备）、`operation=probe` 时挂住不退、
  `HANG` 设备时只写出前 N−1 台再挂住、台数大于 8 时不再补填充。
- 新增 3e（业务截止时间早于强杀截止时间）、3f（强杀前已写出的结果照常带回，
  没写出的记 `ROUND_TIMEOUT`）、3g（300 台切成 2 批且每台都有结果）、
  3h（超长请求对半拆开）、3i（探测受预算控制、计时段合上、预算状态还原）。

**定点变异**

| 变异 | 转红的断言 |
| --- | --- |
| `ScriptBudgetMs` 不扣宽限 | 交给子脚本的业务截止时间必须早于父进程的强杀截止时间 |
| 超时分支不回填已写出的结果 | 强杀之前已经写出的结果必须照常带回（实测 ROUND_TIMEOUT/ROUND_TIMEOUT） |
| `MAX_BATCH_DEVICES` 放大到 100000 | 300 台设备必须按 256 台上限切成 2 批（实测启动 1 次） |
| 撤掉请求超长的对半拆分 | 超长请求必须对半拆开分别发出（实测启动 1 次） |
| 探测不开查询计时段 | 探测挂死时必须按整轮超时收手（实测 QUERY_FAILED BRIDGE_FAILED） |

**仍然成立的边界**：整轮查询预算仍是 30000ms，序列化宽限从中扣掉 1500ms；
单台设备很慢时仍可能耗尽预算，此时未查到的设备登记 `ROUND_TIMEOUT` 并保留阻断，
已查到的设备结果照常带回。
