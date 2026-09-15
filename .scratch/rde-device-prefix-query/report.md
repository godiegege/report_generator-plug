# RDE 试验设备按出厂编号前缀归为同一套查询

日期：2026-09-15。

## 背景

现场校对一份 RDE 报告（记录单第 3 页）时，三台车载排放设备全部查询失败：

| 记录单"编号"列 | 仪器名称 | 更新记录 |
| --- | --- | --- |
| `VMJ9GFUB-GS/`<br>`200702CL/`<br>`8060HT2286/`<br>`8060HT2286/`<br>`AA19093838` | 车载颗粒物排放测试系统 | 查询失败：DEVICE_NUMBER_INVALID（单元格内换行符被桥接当作非法字符） |
| `VMJ9GFUB-PN` | 车载式排放PN测试仪 | 编号未在计量系统中找到 |
| `VMJ9GFUB-FA` | 车载式排放THC分析仪 | 编号未在计量系统中找到 |

三行有效期都是 2026-04-16，早于试验结束日 2026-09-01，因此都进入自动更新；
但记录单填的是"主机编号-部件代码"，计量系统里这一套 PEMS 只登记一条记录，出厂编号是主机编号。
上一轮（230894b）为了保证出厂编号精确匹配，把工作表读取里的 PEMS 后缀剥离删掉了，
并要求这类映射"作为明确的业务规则单独登记留痕"。本轮就是这条业务规则。

## 决策（用户给定）

1. 对 RDE 试验设备，出厂编号 `VMJ9GFUB-GS` 查询时用 `VMJ9GFUB`。
2. 只要"编号"列中出现相同的前缀，都认为是同一套设备。
3. 同一套设备的计量日期相同：一次查询的结果写回该套的每一行。

## 规则实现

新增 `modDeviceExpiryRefresh.ResolveDeviceQueryNumber(deviceNumber, recordFormCategory)`，
从出厂编号得出**查询编号**；出厂编号本身不改写，仍按原样进入更新记录。

```
记录单类别 = "RDE"（GetRecordFormCategory 的返回值，由校对入口逐区段传入）
  取单元格第一段（换行、"/"、全角"／"之前）
  第一段形如 <前缀>-<部件代码>，部件代码为 2–3 个英文字母  →  查询编号 = <前缀>
  其余（数字后缀、无 "-"、部件代码过长、前缀为空）      →  查询编号 = 出厂编号
其他类别区段                                              →  查询编号 = 出厂编号
```

- 同轮去重缓存改为按查询编号：`VMJ9GFUB-GS/…`、`VMJ9GFUB-PN`、`VMJ9GFUB-FA` 共用一次
  `VMJ9GFUB` 查询，三行按同一结果分别执行写回门槛与写回，因此日期相同；
  查询失败时三行同样各自保留原值并阻断。
- 桥接（`modCalibrationBridge.QueryDevice`）收到的就是查询编号，返回结果的 `device` 节点
  按查询编号核对，桥接脚本本身不做任何截取。
- 更新记录在"设备：<出厂编号>;"之后追加
  "查询编号：VMJ9GFUB（RDE 车载排放设备，按出厂编号前缀归为同一套）;"，
  只在查询编号与出厂编号不同时出现；共享记录单的本轮写回登记与其他报告重判同样带上查询编号。
- 部件代码限定 2–3 个英文字母：覆盖 GS/PN/FA 以及 EFM、GPS 一类部件缩写；
  `12100051-2`（电子天平）、`JDHM241010-4-2`、`51527065/0221` 不是部件编号，原样送查。
  现有自测夹具 `DEV-001`、`DEV-SAME-EXPIRED` 在 RDE 工作流自测里也因此不受影响。

## 代码改动

| 文件 | 改动 |
| --- | --- |
| `modDeviceExpiryRefresh.bas` | 新增 `RDE_RECORD_FORM_CATEGORY`、`ResolveDeviceQueryNumber`、`FirstDeviceNumberSegment`、`IsRdeComponentSuffix`、`BuildQueryNumberText`；`ExecuteDeviceExpiryRefresh` 增加可选参数 `recordFormCategory`，主循环按查询编号去重与查询，`deviceInfo("QueryNumber")` 进入 `ApplyDeviceRefreshResult` 结果、本轮写回登记与共享单元格重判；摘要在"设备：…;"后写明查询编号；`NormalizeDeviceNumberText` 注释改为指向新规则 |
| `modEmissionReportCore.bas` | `CheckRecordCalibrationValidityForReport` 把区段的 `category` 传给 `RefreshRecordDevicesForProofreading`（新增可选参数 `recordFormCategory`），再传入 `ExecuteDeviceExpiryRefresh` |
| `modDeviceExpiryRefreshSelfTest.bas` | 新增 `RunRefreshWithCategory` 助手；测试 H（RDE 区段五行：三行 VMJ9GFUB 部件 + 电子天平 + 轮胎气压表，断言只查 3 次、三行写回同一日期、记录同时含出厂编号与查询编号、非部件编号不出现查询编号）；测试 I（RDE 区段 `NOTFOUND-GS/…` 与 `NOTFOUND-PN`，断言只查 1 次、两处都保留原值并阻断、记录写明查询编号与失败原因）；测试 20 注释改为"非 RDE 区段"对照 |
| `CONTEXT.md` | 新增术语"RDE 试验设备前缀规则"，"设备有效期自动更新"补充例外说明 |
| `calibration_bridge/README.md` | 写回规则一节：说明 RDE 前缀规则在 VBA 侧生效、桥接不截取 |
| `.scratch/device-expiry-refresh/spec.md` | 查询契约补充 2026-09-15 的 RDE 前缀规则 |

## 验证

| 项目 | 结果 |
| --- | --- |
| `run-checks.ps1` 探针 `RdePrefixProbe`（19 条输入，含多段编号、大小写类别、非 RDE 类别、数字后缀、多段连字符、斜杠编号、前导零、空串、部件代码 1/4 个字母、"-GS"、"VMJ9GFUB-"、含空格） | PASS |
| `RunDeviceExpiryRefreshSelfTests`（含新增 H、I） | PASS |
| `RunDeviceRefreshWorkflowSelfTests`（正式校对入口，RDE 报告 + 记录单类别传递） | PASS |
| `RunReportProofreadingCacheSelfTests`、`RunAdapterControlledTests`、`RunBudgetControlledTests`、`RunReportPackageSeamSelfTests` | PASS |
| `git diff --check`、新增行宽 ≤ 100 字符 | 通过 |

证据：`results.json`（隔离 Excel 实例，导入仓库全部模块，不读真实凭据、不访问业务工作簿）。

## 与同时进行的桥接"包含匹配"改动的关系

本轮进行期间，另一个进程同时修改了 `calibration_bridge/bridge.vbs`、`modCalibrationBridge.bas`
与三个桥接回环测试（`.scratch/device-fuzzy-query/`）：设备查询条件由
`where bzyqb.ccbh = :deviceNo` 改为 `where upper(bzyqb.ccbh) like upper(:deviceNo) escape '!'`
（不区分大小写的字面包含匹配），成功结果新增 `matched_factory_number`，
并已重新生成 `modCalibrationBridgeScript.bas`。后续审查发现原提交检出后的
源脚本与内嵌副本行尾不同；现已固定两个文件为 CRLF 并重新生成，
`--check` 一致，74963 字节，SHA-1 `b4f99633c16567869d11e4f66c39d7910d2702c7`。
这些文件本轮未改动，也未纳入本报告的验证范围。

两者互不冲突：本轮只决定 VBA 侧送什么编号去查（RDE 送主机前缀 `VMJ9GFUB`），桥接怎么匹配由桥接决定。
若桥接仍是精确匹配，计量系统里这套设备的 `ccbh` 须恰为 `VMJ9GFUB`；
若桥接改成包含匹配，`ccbh` 只要含有 `VMJ9GFUB`（如带斜杠的组合编号）即可命中，
多条命中仍按 `DEVICE_MULTIPLE_MATCHES` 阻断。

## 现场预期

用截图中的记录单重跑校对，三行车载排放设备应只发一次 `VMJ9GFUB` 查询，更新记录形如：

```
设备：VMJ9GFUB-PN; 查询编号：VMJ9GFUB（RDE 车载排放设备，按出厂编号前缀归为同一套）; 管理编号：…;
仪器名称：…; 数据来源：真实适配器; 原有效期：2026-04-16; 计量系统有效期：…; 最近校准日期：…;
检测结束日期：2026-09-01; 处理：…
```

是否写回仍按既有门槛：校准日期 ≤ 检测结束日期 ≤ 有效期 才替换，否则标 EXPIRED_AT_TEST_DATE 等并阻断。

## 未做

- 未做真实计量系统联调：`VMJ9GFUB` 在计量系统里的实际 `ccbh` 只能现场确认。
- 未重新生成桌面工作簿副本：桥接匹配方式的改动仍在另一进程进行中，两项都落定后
  用 `tools/import_modules_into_workbook.ps1` 一次性导入。
- 实现完成后视为待 Codex Review，不声称已通过。
