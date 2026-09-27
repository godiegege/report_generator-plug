# 03: 新建设备表扫描模块，接管已共享的扫描规则

**What to build:** 新增“设备表扫描”模块，把目前寄存在对方模块、被两条路径交叉调用的共享规则收归其中：扫描预算的起算、查询与耗尽判定（含强制预算耗尽的受控夹具开关）；设备表边界与扫描窗口；单元格有效期判定（日期语义、同行设备名称列、年份窗、拒绝原因、疑似日期候选）及其公共解析。设备有效期自动更新与有效期检查都改为调用扫描模块，二者之间不再互相调用校准规则。

本票是纯搬迁，外部行为完全不变。一轮校对的初始化入口保持唯一且名称不变，它同时起算扫描预算（扫描模块持有）和整轮查询预算（自动更新模块持有），两者仍各自计时。拒绝原因以稳定的 Long 常量或名称跨模块传递，不在接口上暴露跨模块 Enum 类型。

**Blocked by:** 01

**Status:** resolved

- [x] 设备有效期自动更新模块不再调用报告核心中的任何校准判定规则
- [x] 报告核心不再调用设备有效期自动更新模块中的扫描窗口与扫描预算
- [x] 扫描模块对报告核心的依赖仅限与校准无关的通用工具
- [x] 台账重开复判等其他使用有效期解析的地方改用扫描模块，不留第二份解析实现
- [x] 扫描预算额度、窗口常量数值与截断诊断文案不变
- [x] 模块导入流程能装载新模块
- [x] 设备有效期自动更新全部自测、预算受控自测、扫描边界自测、设备刷新工作流自测、多车设备有效期自测在 Excel 中实际执行通过

## Comments

- 2026-09-27: Implemented shared-rule ownership in `modEquipmentTableScan`.
  Refresh, validation, ledger reopen parsing, and existing self-tests now call the scan module.
  Rejection reasons use stable `Long` constants. The round initializer retains its name and
  starts both clocks; query time remains excluded from the scan budget.
- Preserved the current refresh/boundary header policy and merged-area visibility behavior.
  Consumer traversal and header-policy alignment remain scoped to issues 04 and 05.
  Core callbacks are limited to generic text, display-value, and date-token utilities.
- Validation: baseline/parity Excel tests passed before and after relocation. Both header
  mutants produced the expected behavioral failures, and restored tests passed. A normalized
  source comparison verified unchanged execution logic in all 32 relocated procedures.
  PowerShell syntax, dependency-direction checks, and `git diff --check` passed.
- Required Excel suites passed: `RunAllDeviceExpiryTests` (including refresh, protected writes,
  retained-date ledger, adapter/budget, workflow, scan boundaries, baseline and parity) and
  `RunMultiVehicleDeviceExpirySelfTests`. The harness uses the production source loader and
  imported all 16 modules, including the new scan module, without local credentials.
- Implementation review: Standards 0 findings; Spec 0 findings. Pending Codex Review;
  implementation acceptance does not assert final review approval.
- Full regression: Windows PowerShell ran `run-issue02-tests.ps1 -Mode Full`; all 10
  entry points passed, including report-package, bridge, credential, cache, formula-output,
  external-source, and multi-vehicle checks. No unexpected Excel dialogs were recorded.
