# 06：设备校准有效期检查与自动更新按样车试验结束日期判定

Status: resolved

**What to build:** 多车报告各车试验结束日期不同时，记录单设备校准有效期检查与设备有效期
自动更新的写回判断，对每辆车的试验结束日期分别成立才算通过。

**Blocked by:** 03

- [x] 任一辆车试验结束日期超出有效期即判不合格并阻断。
- [x] 自动更新写回须对每辆车的试验结束日期都满足“校准日期 ≤ 试验结束日期 ≤ 有效期”，
      否则不写回并阻断。
- [x] 设备有效期更新记录的检测结束日期列出参与判定的全部日期。
- [x] 全部车辆共用一段试验日期时，结果与单车口径一致。
- [x] 多报告共用记录单区段、跨轮次与重新打开工作簿的既有约束不变。
- [x] 每条新断言做定点变异验证；既有 VBA 自测与 Excel 门禁全部通过。

## Comments

- Implemented per-vehicle expiry scanning, writeback gates, update logs, and
  historical ledger verdicts across reports, rounds, and workbook reopen.
- Nine targeted mutations failed the new assertions; all source files were restored.
- An unparseable vehicle date now adds a blocking calibration result rather than
  only skipping automatic refresh. Shared-cell verdicts and writeback gates use
  the same failing-date text. `TryGetReportTestEndForCalibration` uses the latest
  parsed date when every vehicle date is valid.
- Removed the helper that read only the first vehicle. Boundary dates are now
  derived from the date collection at each consumer.
- Two targeted mutations failed the new assertions; all source files were restored.
- `run-one.ps1 all`: 14 VBA self-tests passed. The dialog watchdog is local to
  this test runner, and no dialog log was produced.
