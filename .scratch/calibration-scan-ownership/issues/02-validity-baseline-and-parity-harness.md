# 02: 有效期检查基线快照与一致性测试框架

**What to build:** 为“记录单设备校准有效期检查”建立行为基线：在测试中构建覆盖典型设备表形态的记录单区段夹具，经有效期检查的区段级入口运行，把登记到校对结果表的每一行（检查类型、位置、当前内容、级别、结果文本）固定为期望值。后续重构全程以此证明出具门槛不变。

同时建立一致性测试框架：同一夹具分别驱动设备有效期自动更新的区段级入口（配受控查询适配器）和有效期检查的区段级入口，比较二者考察到的有效期单元格集合。本票只纳入两条路径当前已经一致的情形；口径分叉的情形在 05 中加入。

**Blocked by:** 01

**Status:** resolved

- [x] 基线夹具至少覆盖：单张设备表、并排两张设备表、附注类“有效期见附页”文本、合并表头、隐藏行、带设备名称的非法日期与年份越窗填写、无设备名称行、窗口截断、扫描预算强制耗尽、试验结束日期缺失
- [x] 基线测试只断言校对结果表中的登记行，不断言内部数据结构
- [x] 一致性测试能对同一夹具给出两条路径各自的有效期单元格集合并比较；在当前代码上对已一致的情形通过
- [x] 测试沿用报告核心扫描边界自测的夹具构建方式，并接入现有自测入口
- [x] 查询全部走受控查询适配器，不访问计量系统
- [x] 新测试与现有全部相关自测在 Excel 中实际执行通过

## Comments

- 2026-09-26: Implemented 11 literal proofreading-row baselines and 9 parity fixtures.
  Both suites use the existing section entry points and are included in
  `RunAllDeviceExpiryTests`. Production scanning behavior is unchanged.
- Parity fixtures make accepted dates expired before running either path, so every
  accepted date has an observable per-cell result. The controlled adapter returns
  the same expiry date. Rejected dates and missing report dates remain baseline-only;
  header-rule changes belong to issue 05.
- Validation: `pwsh -NoProfile -File
  .scratch/calibration-scan-ownership/run-issue02-tests.ps1 -Mode Focused` passed both
  new suites in isolated Excel. `-Mode Mutation` detected missing headers on each
  path through the expected assertions; both restored suites passed. Runtime and
  compilation errors are rejected as mutation evidence.
- `-Mode Full` passed all 10 entries: `RunAllDeviceExpiryTests`,
  `RunMultiVehicleDeviceExpirySelfTests`, `RunMultiVehicleReportSelfTests`,
  `RunReportProofreadingCacheSelfTests`, `RunQueryCredentialSecuritySelfTests`,
  `RunEmbeddedBridgeScriptSelfTests`, `RunCalibrationBridgeProcessSelfTests`,
  `RunReportPackageSeamSelfTests`, `RunExternalWorkbookSourceParsingSelfTests`, and
  `RunOutputFormulaValidationSelfTests`. No unexpected Excel dialogs occurred.
  PowerShell parsing and `git diff --check` also passed.
- Implementation review: Standards reported one non-blocking duplication heuristic;
  explicit fixture setup is retained for readable scenario inputs. Spec reported
  no actionable findings. Implementation is complete and pending Codex Review;
  `resolved` records implementation acceptance, not final review approval.
