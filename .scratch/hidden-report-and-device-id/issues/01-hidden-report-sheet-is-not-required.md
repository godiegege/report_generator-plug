# 01：报告工作表隐藏即不需生成，不得报配置错误

Status: ready-for-agent

**What to build:** 自动化设置表某一行的报告工作表被人工隐藏时，这份报告按「本轮不需
生成」静默跳过：校对结果表不得再出「设置检查 / 未找到已配置的报告工作表。」这条错误，
出具预检也不得登记「报告工作表不存在」。设置表行名与工作表同名时既有逻辑已按隐藏跳过；
本票补的是行名与工作表名不同、只能按报告编号认表的那条路径。

**Blocked by:** None (can start immediately).

- [x] 设置表行按报告编号引用定位时，可见报告仍然优先，口径与修复前逐字一致。
- [x] 可见报告无命中时才认隐藏报告；认出来只为让各流程按既有可见性判断跳过。
- [x] 隐藏报告的认号支持模板常见写法：标签同格、合并区首格、标签右侧相邻格。
- [x] 认号不要求编号是带连字符的词元——正式报告编号多为连写（`QC25E71JEA952`）。
- [x] 同一编号既有可见报告又有隐藏副本时，配置行仍落到可见报告。
- [x] 可见报告同号重复（两张及以上）是歧义配置，维持未解析并阻断，不得退到隐藏兜底。
- [x] 隐藏报告仍不参与 VIN 一致性校对、设备校准有效期检查与 PDF 出具。
- [x] 报告表内取号（`FindReportNumberOnReportSheet`）对隐藏工作表仍返回空，避免
      隐藏表内编号与设置引用不一致时抛「报告编号不一致」。
- [x] 表头扫描范围单源化，认号与取号共用同一口径（输出区域顶端起 40 行）。
- [x] 定点变异（去掉隐藏兜底一趟）时新断言转红；恢复后工作树无残留变异代码。
- [x] 9 项 VBA 自测全部 PASS，退出码为 0，无弹窗日志。

## Comments

2026-09-20（实施完成，仍待独立审查）：本票已实现，证据如下。

**改动**：`modEmissionReportCore.bas`。
`FindUniqueReportWorksheetByNumber` 拆成两趟：`FindUniqueVisibleReportWorksheetByNumber`
（原逻辑，只扫可见工作表）与 `FindUniqueHiddenReportWorksheetByNumber`（只在前者无命中时
执行）。隐藏报告的认号由新的 `HiddenWorksheetHasReportNumber` 完成：在表头扫描范围里找
「报告编号」标签，标签同格含编号、合并区首格含编号、或右侧 6 格内某格文本等于编号即认定；
与报告表内取号位置口径一致，但比 `ExtractReportNumberToken` 宽——后者要求形如
`A-B-C` 的连字符词元，连写的正式报告编号根本不匹配。

为此把三处「先取输出区域、再截顶端 40 行」的前导单源化为
`GetReportHeaderSearchRangeIgnoringVisibility`，并把可见性判断从取值函数内部上移到各入口：
`GetEffectiveReportOutputRange` / `IsRangeEligibleForReportOutput` /
`WorksheetHeaderContainsReportNumber` 保留原名与原可见性门槛，内核另拆
`...IgnoringVisibility` 三个私有函数供隐藏报告识别链路调用；
`FindReportNumberOnReportSheet` 在函数入口自行判可见性，对隐藏表仍返回空。
对可见工作表，以上全部函数的行为逐字不变。

**红态与定点变异**：先只加夹具与断言，再在
`FindUniqueReportWorksheetByNumber` 里于隐藏兜底一趟前插 `Exit Function`，实测
`RunReportPackageSeamSelfTests FAIL: -2147218103 - A configured report whose only worksheet
is hidden must still be identified.`，其余 8 项自测不受影响；恢复后复跑 9/9 PASS。

**自测**：`modReportPackageSelfTest.bas` 的 `RunReportPackageSeamSelfTests` 在既有 E7 夹具
之后新增隐藏报告夹具：`E7Hidden`（A1 写「报告编号」标签、C1 写 `QC25E71JEA952`，随后隐藏），
参数表 `V13` 填同一编号并把打印区域扩到 `$V$12:$V$13`，设置表第 15 行写逻辑名 `E7H` 与
引用 `参数!V13`。三条断言：配置行认得出隐藏报告、配置项目名为 `E7H`、报告编号解析为
`QC25E71JEA952`。随后再加可见同号报告 `E7Visible`（同格写法），断言配置行改落到可见报告、
隐藏副本不再认领，锁住「可见优先」。

**范围**：未改校对结论、出具门槛、报告编号合法性判定与设置表结构；未动记录单区段、
设备刷新与查询链路；议题 02 未触碰。

**已知判断性提示**：隐藏报告的认号比可见报告宽（不要求连字符词元），这是识别口径不是
出具口径——认出来只会让该行被跳过。若同一编号有多张隐藏报告，仍按多重命中处理，配置行
无法解析，维持原有阻断。

2026-09-20（独立审查 P1 修复）：可见报告多重命中曾被错误地退到隐藏报告兜底。

**缺陷**：`FindUniqueVisibleReportWorksheetByNumber` 把"零张命中"与"两张及以上命中"
都表示成空串，调用方只看返回值是否为空，于是"两张可见同号表 + 一张隐藏同号表"会解析到
隐藏表——歧义配置不再阻断，那一行还被当成不需生成悄悄跳过，校对与 PDF 一并落空。

**改动**：可见那趟改为回传命中张数（`ByRef matchCount`，多于一张按 2 封顶），
`FindUniqueReportWorksheetByNumber` 只在 `visibleMatchCount = 0` 时才跑隐藏扫描；
命中一张即解析到它，多于一张维持未解析，保留修复前的阻断。

**红态**：`RunReportPackageSeamSelfTests` 新增"两张可见同号表 + 一张隐藏同号表"夹具
（`E7VisibleCopy` 复制 `E7Visible` 的表头同格写法），断言配置行既不落到隐藏表也不落到
任一可见表。把门槛改回只看返回值是否为空后实测
`RunReportPackageSeamSelfTests FAIL: -2147218103 - Two visible reports sharing a number
must not fall back to a hidden report.`，其余 8 项自测不受影响；恢复后复跑 9/9 PASS。
