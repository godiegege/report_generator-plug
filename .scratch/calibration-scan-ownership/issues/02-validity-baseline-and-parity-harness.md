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

- 2026-09-26：实现 11 组逐字固定的校对结果行基线与 9 组一致性夹具。两组测试都走现有区段级
  入口，并接入 `RunAllDeviceExpiryTests`；生产扫描行为未改动。
- 一致性夹具在运行两条路径前把会被接受的日期都设为已过期，使每个被接受的日期都有逐格可见的
  结果；受控适配器返回相同的有效期。被拒绝的日期与报告日期缺失只由基线覆盖；表头口径的变化
  属于议题 05。
- 验证：`pwsh -NoProfile -File .scratch/calibration-scan-ownership/run-issue02-tests.ps1
  -Mode Focused` 在隔离 Excel 中通过两组新测试。`-Mode Mutation` 在两条路径上都通过预期断言
  检出了表头缺失，两组测试还原后均通过；运行时错误与编译错误不算作变异体被杀死的证据。
- `-Mode Full` 通过全部 10 个入口：`RunAllDeviceExpiryTests`、
  `RunMultiVehicleDeviceExpirySelfTests`、`RunMultiVehicleReportSelfTests`、
  `RunReportProofreadingCacheSelfTests`、`RunQueryCredentialSecuritySelfTests`、
  `RunEmbeddedBridgeScriptSelfTests`、`RunCalibrationBridgeProcessSelfTests`、
  `RunReportPackageSeamSelfTests`、`RunExternalWorkbookSourceParsingSelfTests`、
  `RunOutputFormulaValidationSelfTests`；未出现意外的 Excel 对话框。PowerShell 解析与
  `git diff --check` 也已通过。
- 实现审查：Standards 报告一条不阻塞的重复代码提示，为保持场景输入易读保留了显式的夹具构建；
  Spec 未报告需处理的问题。实现已完成，待 Codex Review；`resolved` 只表示实现验收，不代表最终
  审查通过。
- 2026-09-27：按双轴代码审查意见修订。
  - 一致性测试改为先跑有效期检查、再跑自动更新，避免自动更新写回后改变有效期检查看到的内容；
    有效期检查侧复用 `RunBaselineValidityCheck`。
  - 基线与一致性断言的登记行数改为直接从校对结果表读取（`CountRegisteredProofRows`），删除
    断言失败后不可达的 `Exit Sub`。
  - 一致性夹具混入文本型日期（`2020-01-01`、`2020年1月1日`），让日期解析上的分叉也能表现为
    集合不同；“无有效期表头”夹具补上带设备名的过期日期，使空集合的一致性有意义。
  - 补上 spec 列出的“合并表头含隐藏列”：锚点列隐藏时两条路径一致，加入一致性测试
    （一致性 10）；只隐藏非锚点列时两条路径分叉，只在基线固定有效期检查的行为（基线 12），
    分叉已登记到议题 05。
  - 用例名、断言文案、注释与聚合入口标签改为中文；新增 `SetBaselineExpiryDate`、
    `SetBaselineExpiryText`、`BaselineExpiredRow` 收拢重复的夹具与期望行写法。
  - `run-issue02-tests.ps1`：变异匹配改用中文用例名前缀（避免 `case 1` 同时命中 case 10/11），
    `$matches` 改名 `$lineNumbers`，恢复后的判定与主循环共用 `Test-Passed`，`finally` 中先关闭
    Excel 再恢复注册表，恢复失败只记结果、不再跳过 Excel 清理。
  - 验证（Windows PowerShell 5.1，隔离 Excel）：`-Mode Focused` 两组通过；`-Mode Mutation`
    两个变异体分别在“基线 01”与“一致性 01”被杀死，还原后均通过；`-Mode Full` 10 个入口全部
    通过，未出现意外对话框。另将一致性 10 临时改为隐藏非锚点列 D，实际输出“自动更新：H13；
    有效期检查：C4,H13”，确认该分叉真实存在，已还原。
  - 未改：`AssertProofreadingCacheCondition` 的错误来源名沿用现有写法（失败文本只取错误号与
    描述，来源名不外露）；`-Mode Mutation` 保留为本票自带的验证工具。
