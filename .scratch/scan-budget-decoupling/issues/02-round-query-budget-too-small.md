# 02：整轮 30s 查询预算按一台设备算都紧张

Type: task

Status: resolved

Blocked by: none

**What to build:** 整轮查询预算是 30000ms，由本轮全部设备共享；
`modCalibrationBridge.QueryDevice` 把**整轮剩余预算**全部交给单次 bridge 子进程
（`remainingMs`），因此一台慢设备可以把预算吃光，后面的设备连查都不查就登记
"整轮查询预算已耗尽"并阻断。

单台设备的耗时下界不低：`calibration_bridge/bridge.vbs` 的会话状态是"仅本进程内存"
（L64），而每台设备各起一个 cscript 进程，于是每台都要重做握手
（`/api/dssAuthentication/shake`）+ 业务认证（`/api/db_query`）+ 设备检索
（`/api/db_query`）三次 HTTP，单次上限 3s 连接 + 5s 响应，最坏 24s 再加进程启动。

用户选定方向：**让 bridge 一次进程处理多台设备、复用会话**（省掉 N-1 次登录）。

**Out of scope:** 不改 30000ms 这个额度本身；不改扫描窗口；不改查询 SQL 与匹配口径。

## Acceptance Criteria

- [x] 一次子进程可处理多台设备，握手与两层认证只做一次。
- [x] 同批中单台设备失败只归该台，其余设备继续查并各自返回结果。
- [x] 预算在批量中途耗尽时，未查到的设备逐台登记 `ROUND_TIMEOUT`，已查到的结果照常带回。
- [x] 桥接只回一条结果时：失败对整批成立；成功只认它自己那台，绝不外溢。
- [x] 响应里没有出现的设备按 `BRIDGE_FAILED` 记，不留空、不静默放行。
- [x] 单台查询与批量走同一条路径，既有单台用例（凭据缺失、预算耗尽、非 ASCII 编号、
      XML 特殊字符）结论不变。
- [x] 定点变异使新断言转红；11 项 VBA 自测全部 PASS。

## Test Notes

`.scratch/scan-budget-decoupling/run-full-suite.ps1`；单项用 `run-one.ps1 -Tests <入口>`。

## Comments

2026-09-21：从 2026-09-20 17:05 那轮的 `ROUND_TIMEOUT` 拆出。议题 01 解耦后，
该轮的第 2、3 条结果不会再出现，但第 1 条（设备查询超时并阻断）仍会照原样出现。

## Answer

**协议**（`calibration_bridge/bridge.vbs`，内嵌副本已用
`tools/build_bridge_script_module.py` 重新生成：80268 字节，SHA-1
`b92261b70c43bb59ab7e69b71d89f36796de9c8d`）

- 请求新增 `devices/device` 列表（仍按 UTF-16LE Base64 传编号），`device` 单节点保留为
  列表首项，与旧请求同形；两者都在时以列表为准，上限 `MAX_BATCH_DEVICES = 256`。
- 响应在批量时为 `<results>` 根节点，内含与请求同序的 `result` 列表；非批量与请求
  不可用（`CONFIG_INVALID`）时仍是单个 `<result>`。
- `PrepareBatchSession` 把客户端初始化、凭据校验和两层认证提到循环之外，整批只做一次；
  `ExecuteBatch` 逐台查询并各自捕获异常，单台失败只归该台。
- `RemainingBudgetMs`（不抛错）用于每台设备之前的预算判断：耗尽的设备登记
  `ROUND_TIMEOUT`，已经查到的结果照常带回。
- `ErrorCodeFor` 从 `Execute` 抽出，单台与整批共用同一张错误码映射表。
- `EnsureAuthenticatedSession` 认证成功后把 `gAuthAttempts` 归零：上限约束的是"连续失败的
  重认证次数"，不是一次运行里的认证总次数——批量查询中途会话过期仍须能重新建立。

**VBA**

- `modCalibrationBridge`：新增 `QueryDevices`（批量入口，返回
  Dictionary(编号 → 结果)）、`BuildBatchRequestXml`、`ApplyBatchResponse`、
  `FillBatchResults`、`BuildQueryResult`（原来内联在 `QueryDevice` 里的结果构造，
  改为按节点读取）、`ParseResponseXml` 与节点级 `NodeTextOf` / `OptionalNodeTextOf`。
  `QueryDevice` 改为"一台的批量"，不再另留一套请求与解析。
- `modQueryAdapter`：新增 `QueryDevicesViaAdapter`；真实模式转批量入口，受控模式逐台
  走既有单台路径（受控查询计数口径不变）。
- `modDeviceExpiryRefresh`：`ExecuteDeviceExpiryRefresh` 在逐台循环之前调用
  `PrefetchDeviceQueries`——按查询编号去重（RDE 同前缀共用一次查询）、跳过本轮缓存里
  已有的编号、预算已耗尽时不发起批量，结果预填本轮缓存；随后的逐台循环照旧从缓存取，
  预取没覆盖到的编号仍走单台路径。批量查询同样包在查询计时段内（`QueryDevicesTimed`）。

**测试**

- `RunCalibrationBridgeProcessSelfTests`：替身脚本改为批量感知（`devices` 列表按台产出
  `result`，并可按首台编号回退成单结果形状）。新增 3b（3 台设备只启动一次子进程、
  各台各得其结果、同批单台失败不影响其余）、3c（单条失败套到整批）、
  3d（单条成功不外溢，未回结果的设备记 `BRIDGE_FAILED`）。
- `RunEmbeddedBridgeScriptSelfTests`：新增 3b——把三台设备、空凭据的批量请求喂给真实
  释放出来的脚本（全程不联网），断言回 `results` 根节点、3 条 `result`、
  3 条 `BOOTSTRAP_CREDENTIAL_UNAVAILABLE`。
- 全量 11 项自测 PASS。

**定点变异**（`mutation-results-batch.json`）

| 变异 | 转红的断言 |
| --- | --- |
| `devices` 只写首台设备 | 同批内正常设备必须各自返回成功 |
| 单条成功结果套到整批 | 一台设备的成功结果不得套到同批其他设备上 |
| 桥接忽略 `devices` 列表 | 批量请求未返回 results 根节点 |

**仍然成立的边界**：整轮查询预算仍是 30000ms。批量把固定开销从 N 次登录降到 1 次，
但单台设备本身很慢时（最坏 3 次 HTTP × (3s 连接 + 5s 响应)）仍可能耗尽预算，
此时未查到的设备逐台登记 `ROUND_TIMEOUT` 并保留阻断。
