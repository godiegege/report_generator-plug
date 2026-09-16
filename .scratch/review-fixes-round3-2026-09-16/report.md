# 审查修复报告（2026-09-16 第三轮）

本轮针对复审指出的 1 个新 P1 问题与 1 个 P2 问题完成根因定位、设计与修复，新增自测及端到端探针全部通过。

## 问题定位与修复

### 1. [P1] 更换设备后沿用了旧设备的校准区间

- **现象**：设备 A 被设备 B 替换后，B 再次写回时把自己的校准区间追加到了 A 的历史区间表中；B 首次校准日为 2026-09-16，核对 2025-06-02 报告时返回 `earlyBBlocked=False`，误用了 A 的 2024 年区间。
- **根因**：`RegisterRoundWrittenCell` 仅以工作簿、工作表及单元格地址构成的键复用台账记录，未比较设备身份。
- **修复**：
  - 增加稳定设备身份比较 `IsSameDeviceIdentity`：RDE 使用查询前缀（主机编号），普通设备使用设备编号。
  - 身份改变时：
    1. 清空历史区间集合 `Intervals`；
    2. 重置 `OriginalDate` 为当前写回前单元格的日期；
    3. 覆盖/清除旧设备的管理编号、匹配出厂编号、查询编号等元数据；
    4. 工作簿隐藏定义名称台账重新生成分片并持久化覆盖。

### 2. [P2] 历史区间混用了最新查询的审计信息

- **现象**：虽然按报告试验结束日挑中了历史区间，但 `OldDate` 始终取首次写回前的原日期，第二次写回实际从 `2025-12-31 → 2028-12-31`，历史说明却显示 `2023-01-01 → 2028-12-31`；选中更早区间时也混用了最新查询的查询时间、数据源与元数据。
- **根因**：校准区间字典仅保存了日期与报告编号，`BuildSharedCellVerdict` 从顶层 `entry` 读取 `OldDate`、`QueryTime`、`DeviceName`、`AdapterSource` 等。
- **修复**：
  - 扩展 `BuildCalibrationInterval` 与 `RegisterWrittenCellInterval`，每次写回保存独立快照：`BeforeWrittenDate`（写回前日期）、`QueryTime`（查询时间戳）、`AdapterSource`（数据源）、`DeviceName`（设备名称）、`ManagementNumber`（管理编号）、`MatchedFactoryNumber`（匹配编号）。
  - `EncodeWritebackIntervals` / `DecodeWritebackIntervals` 序列化与反序列化扩展至 11 字段，向下兼容 5 字段旧记录。
  - `BuildSharedCellVerdict` 优先使用所选中区间的审计快照；`BuildSharedUpdateNote` 准确显示该区间写回前日期至写回后日期（如 `2025-12-31 → 2028-12-31`），现值不同时注明单元格现值。

### 3. [P2] 同日期换设备后台账未绑定到新设备

- **现象**：设备 A 写回未来有效期，用户仅改换编号为设备 B；B 查询结果同为该日期且校验通过不阻断；下一轮未改任何内容但仍被强制重新查询；0ms 预算下返回严重度 2“整轮查询预算耗尽”阻断。
- **根因**：`DateDiff = 0` 同日期分支直接返回，未调用台账登记，导致旧设备 A 身份保留。
- **修复**：
  - 解耦“登记已验证的设备依据”与“是否实际写入单元格”，重构出 `RegisterVerifiedDeviceLedger`。
  - 在 `DateDiff = 0` 且 `isReplacedWithOldDate = True` 时，核验检测当日有效性；通过后设置 `WS_SAME_DATE`、清空旧区间并绑定新设备身份、查询编号与校准区间至工作簿台账；无效时直接阻断且不更新台账。

---

## 验证结果

1. **第三轮专项探针（`run-round3-probes.ps1`）**：
   - `Round3DeviceReplaceProbe`: `earlyBBlocked=True`，`EXPIRED_AT_TEST_DATE` 阻断生效，设备 A 区间被彻底清空。
   - `Round3DeviceChangeWithoutExpiryResetProbe`: 未碰有效期直接核对较早报告，强制查询并阻断。
   - `Round3IntervalAuditProbe`: 第一区间 `2023-01-01 → 2025-12-31`；第二区间 `2025-12-31 → 2028-12-31`（无旧年份混入），现值说明准确。
   - `Round3ReopenProbe`: 存盘、关闭重新打开后复判依然阻断，`reopenedQueries=0`（走台账无多余网络查询）。
   - `Round3SameDateReplaceProbe`: 同日期换设备下一轮查询 0 次且不阻断；存盘重开后仍不查询不阻断。
2. **全量回归自测（`run-fix-checks.ps1`）**：
   - 10 项 VBA 自测 + 3 项基线探针全部 PASS（包含新增用例 E8、E8B、E8C、E9）。
3. **第二轮重开探针（`run-round2-probes.ps1`）**：
   - `Round2RdeComponentSwap` 与 `Round2MultiInterval` 全部 PASS。
4. **一致性检查**：
   - `python tools/build_bridge_script_module.py --check` 一致。
   - `git diff --check` 无空白或语法告警。
