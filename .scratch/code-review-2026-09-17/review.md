# 代码审查报告（2026-09-17）

- 审查对象：提交 `7565b3d`「修复工作簿打开后数据丢失功能」
- 基准点：`44301c6`（HEAD~1），对比命令 `git diff 44301c6...HEAD`（三点和 merge-base 比较）
- 提交列表：`7565b3d` 一个提交
- 变更：`modDeviceExpiryRefresh.bas`、`modDeviceExpiryRefreshSelfTest.bas`（新增 E8D 自测）、`modEmissionReportCore.bas`，以及两个 `.scratch` JSON 结果刷新
- 标准来源：`CONTEXT.md`（术语表，定义具约束力）、`docs/agents/domain.md`、`docs/adr/0001-report-package-execution-seam.md`；仓库无 CODING_STANDARDS.md / CONTRIBUTING.md
- 规格来源：缺陷定义（E8D 测试注释记录的「审查 2026-09-17 P1 缺陷」）＋ 父规格 `.scratch/device-expiry-refresh/spec.md` ＋ `CONTEXT.md` 相关条目

## Standards

### 文档标准违规

1. **疑似硬违规（判断空间小）——违反 `CONTEXT.md` L22**「仅解析具有明确日期语义的有效期值……普通数字、称重次数和其他非日期值不得参与校准判断」：`modEmissionReportCore.bas` 本次新增两处 `IsDate(文本)` 分支（`CalibrationExpiryCellHasDateSemantic` ~L6338、`TryParseCalibrationExpiryValue` ~L6445）。`IsDate` 接受无年份、区域敏感串（如 "5/6"、"12-25"；`CDate` 按区域补齐并用当前年，2000–2099 年份窗拦不住），同一文本在不同区域设置下解析为不同日期，日期语义并不明确。此类值会经 `TryGetCalibrationExpiryDateForValidation`（L6291 门槛）进入记录单设备校准有效期检查；且经 `TryReadCellDateSerial` 新增的 vbString 分支（`modDeviceExpiryRefresh.bas` ~L1851）同时进入台账复判，波及面更大。若认为「含分隔符 + 2000–2099 窗」已算明确语义，可降为判断题。
2. `CONTEXT.md` L25（编号按文本）/ L28（RDE 前缀）/ L31（跨重开约束）/ L34（更新记录）与 ADR-0001：本次未触及编号与 RDE 逻辑；L31 跨重开约束正是本次修复目标，且配套 E8D 存盘重开自测，符合；无 ADR 冲突。
3. 两个 `.scratch` JSON 仅为运行结果记录更新，无标准问题。

### 基线坏味道（均为判断题）

- **重复代码（Duplicated Code）**：`IsDate → CDate → Err.Number → Year 2000–2099` 检查形状在上述两个函数中重复（同文件相距约 100 行），魔法年份窗无名；应提炼共享谓词（如 `TryParseExplicitDateInRange`）供两处调用。父代理核实：仓库已有 `PROOF_MIN_YEAR = 2000` 常量（modEmissionReportCore.bas L137，L6299 使用），新代码硬编码 `>= 2000` 与之重复，`<= 2099` 上限则与数字序列分支（2–99999 ≈ 1900–2173）及正则（任意四位年）口径不一致。
- **特征依恋（Feature Envy）**：`TryParseCalibrationExpiryValue` 为支撑跨模块调用由 Private 改 Public，`modDeviceExpiryRefresh` 借其读台账单元格日期——记录单检查的解析规则一旦变更将波及台账复判；若「明确日期语义」确属共享概念，应把年份窗等规则集中一处，而非让调用方整体复用带年月回退的检查解析器。
- **投机通用性（Speculative Generality）**：`IsDate` 已通过后 `CDate` 几乎不可能失败，两处 `On Error Resume Next`/`Err.Clear` 属冗余防御（判断题：在无外层错误处理的函数中也可视为必要护栏）。
- **轻微**：E8D 测试内「InitializeDeviceRefreshRound + BeginControlledWritebackFixture + RunRefresh」三连重复 3 次，可提炼局部辅助过程。

## Spec

### (a) 缺失 / 不完整

1. 缺陷原文要求「……**或文本输入日期**……`TryReadCellDateSerial` 须正确解析文本日期」：E8D 仅覆盖 `NumberFormat = "@"` 一种；普通格式单元格手工输入的文本日期（vbString 分支同样生效）无用例。
2. 本轮未新增修复报告或结果记录；两个 `.scratch` JSON 仅是旧探针日期（09-16 → 09-17）与耗时的机械刷新，不能证明 E8D 实际执行。

### (b) 范围蔓延

3. `modEmissionReportCore.bas` 新增 `IsDate + CDate` 分支超出缺陷所需：文本「2023-01-01」本已被既有 ISO 正则（`ExtractDatesFromText` L7925，父代理核实）解析，缺陷只需 `TryReadCellDateSerial` 转发字符串。新分支使「8:30」等时间串落到“当日”、隐含当前年份串因 2026 ∈ 2000–2099 通过校验，违背 `CONTEXT.md` L22「普通数字、称重次数和其他非日期值不得参与校准判断」、spec L94「有效期候选必须具有明确日期语义」、L98「无法解析时不纳入本功能」及验收矩阵 L200「不因本功能扩大扫描和更新范围」。
4. 年份 2000–2099 硬编码窗口无任何规格依据，且与数字序列分支（2–99999）和正则（任意四位年）口径不一致，属自造规则。
5. `TryParseCalibrationExpiryValue` 改 Public 仅为跨模块调用的机械前提，不算蔓延。

### (c) 疑似实现有误

6. `CDate` 依赖系统区域设置：「01/02/2023」在美/英机器解析为不同日期，跨机重开即与台账序列不符，缺陷要防的「误判为失效并从隐藏定义名称中删除」会在非本地区域复现；写入侧「yyyy-mm-dd」经正则解析是安全的，但读取侧新分支无此保证，E8D 单机运行也测不出该差异。
7. spec L130「日期按实际日期比较……相同日期不写回」与 "@" 写文本的交互本身正确（序列比对、不破坏格式，符合 L131「保留格式」）；但 vbString 转发后 `TryParseYearMonth` 兜底使「2025年12月」文本按月末日（2025-12-31）参与台账“人工改过”比对，超出缺陷的日期口径（该兜底为既有行为，本次经转发新暴露于台账复判路径）。

## 摘要

- **Standards 轴**：5 项发现（1 项疑似硬违规 + 4 项判断题）；最重：新增 `IsDate` 分支使区域敏感/无年份文本获得日期语义并进入台账复判，涉嫌违反 `CONTEXT.md` L22。
- **Spec 轴**：6 项发现（缺失 2、越界 2、疑误 2）；最重：读取侧 `CDate` 依赖系统区域，跨机重开可能复现本修复要防的「台账误删」P1。
