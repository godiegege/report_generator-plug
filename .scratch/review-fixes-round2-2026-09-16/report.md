# 审查修复（2026-09-16 第二轮）

两项都确认成立，已修复并补回归用例。改动集中在 `modDeviceExpiryRefresh.bas` 的写回台账复判路径。

## 第 1 项：RDE 台账按原始出厂编号判断设备身份

**成立。** `IsLedgerEntryDeviceUnchanged` 把当前行读到的出厂编号与台账里的
`DeviceNumber` 整串比对。RDE 区段同一套 PEMS 的各部件行（`DEV-LATE-CAL-GS`、
`DEV-LATE-CAL-PN`）解析出同一主机前缀、共用一次查询和同一份校准依据，整串比对却把换部件
当成换设备，台账记录被判为不适用，应有的检测时过期阻断被跳过。

**修复**：身份改按“这一行现在会用哪个编号去查”判定——
`ResolveDeviceQueryNumber(当前编号, recordFormCategory)` 与台账记录的 `QueryNumber` 比对。
非 RDE 区段解析结果就是出厂编号本身，仍是整串比对，行为不变；RDE 区段同前缀即同一套设备。
`recordFormCategory` 由 `ExecuteDeviceExpiryRefresh` 透传进 `AppendSharedWrittenCellVerdicts`。
复判命中后把记录里的出厂编号刷新成当前行读到的那个，更新记录不再显示已被替换掉的旧编号。

## 第 2 项：同一单元格多次自动更新会丢失旧校准区间

**成立。** `RegisterRoundWrittenCell` 保留最早的 `OriginalDate`，却直接覆盖
`WrittenDate`、`SystemExpiryDate` 和 `CalibrationDate`。设备重新校准后第二次写回，
试验结束日落在第一段校准区间里的报告会被第二次的校准日期判成 `EXPIRED_AT_TEST_DATE`
（误阻断）。

**修复**：每次写回登记一段独立的校准区间（最近校准日 → 该次查到的有效期 → 那次写回的
有效期 + 发起写回的报告编号），相同区间不重复登记。复判时 `SelectIntervalForTestEnd`
按报告自身的试验结束日挑出覆盖它的那一段；都不覆盖时取最有说明力的一段作阻断依据。
区间表随台账一起持久化（载荷第 16 个字段），没有该字段的早期记录按顶层字段补出单段区间，
结论与旧版一致。更新记录写明依据的是哪一次自动更新，单元格之后又被改写过时补一句现值。

## 验证

环境：本机 Excel + COM 导入全部仓库模块，受控适配器与合成日期，不访问真实计量系统。

### 用例先红后绿

把生产逻辑分别回退到修复前（保留夹具以免编译失败），确认新增用例确实是红的：

| 回退项 | `RunDeviceExpiryRefreshSelfTests` |
| --- | --- |
| 回退第 1 项 | FAIL：RDE 换部件：同一套设备换部件编号不得让较早报告的阻断丢失 |
| 只回退第 2 项 | FAIL：多次更新：试验结束日落在第一段区间内，设备检测当日有效，不得阻断 |
| 均不回退（当前） | PASS |

### 全量自测（`run-fix-checks.ps1`）

10 个自测函数与上一轮的 3 个探针全部通过，结果同 `fix-results.json`。

### 重开探针（`run-round2-probes.ps1`）

存盘、关闭、重新打开后两项结论都保留，说明区间表在隐藏定义名称里正确往返：

- `Round2RdeComponentSwap`：换部件行后仍阻断（`blocking=2`、`expiredMark=True`），
  记录写当前编号 `DEV-LATE-CAL-PN`，`reopenedQueries=0`（走台账、未重新查询）。
- `Round2MultiInterval`：两段区间分别写回 2025-12-31 / 2028-12-31；
  试验结束日 2025-06-02 落在第一段内不阻断（`middleBlocking=0`）且记录归到 `R-FIRST`；
  落在两段空档里的 2026-01-15 仍阻断（`gapBlocking=2`）；`reopenedQueries=0`。

## 新增用例

`modDeviceExpiryRefreshSelfTest.bas`：

- 测试 E6：RDE 换部件保留阻断、换整套不沿用旧依据、非 RDE 区段仍整串比对。
- 测试 E7：多次更新后按试验结束日挑区间，覆盖的不阻断、落空档的仍阻断。

配套受控夹具 `DEV-RECAL`（先后两段区间，中间 2026-01-01 至 2026-02-28 留空档）
与 `ResetControlledRecalFixture`。

## 待办

实现完成，待 Codex Review。
