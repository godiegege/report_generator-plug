# 凭据输入区只留用户账号

日期：2026-09-15。

## 背景

自动化设置表第 9/10 行是两套账号的输入区：第 9 行业务（用户）查询账号，
第 10 行接入（Bootstrap）账号。`.scratch/bootstrap-default-credential/report.md`
已确认接入账号是官方客户端内置、各工位相同、与操作员无关的握手凭据，
并把它内置成 `modQueryAdapter` 的最低优先级默认值，现场只需填业务账号。

第 10 行因此成了"填了也不该填"的一行：现场操作员看到两行账号，
上一轮就出现过把业务账号 PFSCXZH 填进第 10 行、握手返回 `AUTH_REJECTED` 的情况，
而表内凭据优先级最高，填错只表现为查询失败。

## 决策

工作表上只留用户（业务）账号：

- 第 9 行不变：`B9` 账号、`D9` 密码，加"账号存入凭据管理器"与"检查连接"两个按钮。
- 第 10 行取消接入账号输入区，整行改回凭据与桥接状态行（`A10` 标签 + `B10:G10` 合并），
  即恢复 `61dfab3` 之前的状态行布局。
- `modQueryAdapter` 不再把工作表作为接入账号来源：接入账号的读取链变为
  共享凭据文件 > 本地凭据模块 > `QYMIS_BOOTSTRAP` > 内置默认，共四级。
  业务账号读取链不变（本表 > 共享凭据文件 > 本地凭据模块 > 凭据管理器）。

按上一版在第 10 行填过接入账号的工作簿要平滑过渡，取两条措施：

1. `EnsureQueryCredentialUi` 打开设置界面时整行清空再合并，明文接入账号随之清掉，
   原状态文本（上一版在 `E10`）会被搬到新的 `B10` 保留。
2. 没打开过设置界面就直接出具的工作簿：副本清理继续覆盖 `D10`（上一版接入密码）
   与 `E10`（上一版状态文本），并且在上一版布局下（第 10 行没有合并）
   把 `B10` 也按接入账号残留处理，产物检查继续覆盖 `B9,D9,B10,D10`，
   残留明文仍然会让出具失败，不会随工作版和归档版发出去。
   这三格只清不写回：接入账号输入区已取消，清掉即可，不再还原。
   因为清理确实改了本工作簿内容，这一轮不再恢复“已保存”标志，
   关闭时会照常提示保存，清掉的明文不会因为漏保存又回来。

## 代码改动

| 文件 | 改动 |
| --- | --- |
| `modEmissionReportCore.bas` | 状态行常量改回 `B10` / `B10:G10`；新增 `QUERY_CRED_LEGACY_BOOTSTRAP_PASSWORD_CELL`、`QUERY_CRED_LEGACY_STATUS_CELL` 只用于清理与检查；`EnsureQueryCredentialUi` 去掉第 10 行的接入账号标签与输入格、整行清空后合并、状态文本跨布局保留（新增 `ExistingQueryCredentialStatus`）；输入格格式改用新的 `QueryCredentialInputCellsAddress`；取出与写回名单缩到"两个输入格 + 状态行"，上一版布局下 `B10` 取出为空（只清不写回）；`QueryCredentialRestoreChangesFormat` 扩成 `QueryCredentialCleanupChangesWorkbook`，残留被清掉时同样按内容已改动处理（新增 `QueryCredentialLegacyContentPending` / `QueryCredentialRawCellHasContent`，按原始单元格读，避免把正常出具误判成改动） |
| `modQueryAdapter.bas` | 删除 `CRED_SHEET_BOOTSTRAP_USER_CELL` / `CRED_SHEET_BOOTSTRAP_PASSWORD_CELL` 与 `ReadBootstrapCredentialFromSheet`，接入账号读取链去掉工作表一级；内置默认来源描述不再提"第 10 行" |
| `modCalibrationBridge.bas` | `BOOTSTRAP_CREDENTIAL_UNAVAILABLE` 的提示不再指向第 10 行，只留共享凭据文件与 `ConfigureBootstrapCredentialStore` |
| `modEmissionReportCore.bas`（自测） | `RunQueryCredentialSecuritySelfTests` 新增布局断言（第 10 行合并、无接入账号标签）、上一版布局残留被拦下与被清掉、残留被清掉时不恢复“已保存”、上一版 `B10`/`D10` 不得被写回而业务账号仍写回、打开设置界面完成迁移且业务账号与状态文本不丢；原"旧版合并状态行"用例改写为合并状态行下的取出/清理/写回 |
| `modDeviceExpiryRefreshSelfTest.bas` | `RunCredentialTests` C4c 改为断言第 10 行填了内容也不得成为接入账号来源；C4d、C4f 去掉工作表接入账号相关断言 |
| `calibration_bridge/README.md`、`credential.ini.example`、`modQueryCredentialLocal.bas.example` | 查询账号章节、来源顺序、错误码说明改为"工作表只填业务账号" |

`bridge.vbs` 与内嵌脚本模块未改动。

## 验证

`run-selftests.ps1`：新建 Excel 实例导入全部模块（不含本机 `modQueryCredentialLocal.bas`），
结果见 `selftest-results.json`：

| 测试 | 结果 |
| --- | --- |
| VerifyCompileProbe | COMPILED |
| VerifyBuiltInBootstrapProbe | source=BuiltInDefault，短标签"内置默认"，描述不含账号密码；关闭后 NOTHING / "未配置" |
| RunCredentialTests | PASS |
| RunDeviceExpiryRefreshSelfTests | PASS |
| RunDeviceRefreshWorkflowSelfTests | PASS |
| RunReportProofreadingCacheSelfTests | PASS |
| RunQueryCredentialSecuritySelfTests | PASS |
| RunAdapterControlledTests | PASS |
| RunBudgetControlledTests | PASS |
| RunAdapterInfoTests | PASS |
| RunEmbeddedBridgeScriptSelfTests | PASS |
| RunCalibrationBridgeProcessSelfTests | PASS |
| RunReportPackageSeamSelfTests | PASS |

`probe-layout.ps1`：在真实工作表上跑 `EnsureQueryCredentialUi`，
**故意不关 `DisplayAlerts`**，确认合并第 10 行不会弹"只保留左上角值"确认框：

- 全新表：`A9=计量查询账号`、`C9=密码`、`A10=凭据与桥接状态`、`B10` 合并区为
  `B10:G10` 且显示"点检查连接查看来源"，`B9`/`D9` 为文本格式，两个按钮仍在 `E9:F9` 与 `G9`。
- 上一版布局（`B10=001`、`D10=123`、`E10:G10` 为状态行）：迁移后 `B9`/`D9` 的业务账号
  原样保留，`D10`、`E10` 清空，`B10:G10` 合并并显示原状态文本。

## 复审修复（本轮）

| 级别 | 问题 | 修复 |
| --- | --- | --- |
| P2 | 旧布局清理后错误恢复已保存状态：`D10`/`E10` 只清不写回，工作簿内容确实变了，却仍按 `wasSaved` 恢复“已保存”，关闭时不提示保存，清掉的明文下次打开又回来 | `QueryCredentialCleanupChangesWorkbook` 先查第 10 行是否还留着上一版内容，有残留就按“已修改”处理；判断按原始单元格读，本版这几格在合并区内读到的是状态文本，走合并区会把每轮正常出具都误判成改动 |
| P3 | 旧接入账号仍被写回：取出名单把 `B10` 一律当状态行，上一版布局下取出的其实是接入账号，清理后又被写回，与“迁移即清掉”的说明不一致 | `CaptureQueryCredentialCells` 在第 10 行没有合并时把状态位取成空，`B10` 与 `D10`、`E10` 一样只清不写回 |
| P3 | 新增的两个 PowerShell 脚本注释用英文，与项目中文注释约定不符 | 已改为中文 |

两项代码修复都做了反向验证：分别临时撤掉修复后重跑，
`RunQueryCredentialSecuritySelfTests` 确实报出对应断言
（"上一版第 10 行有残留时必须按内容已改动处理"、"上一版第 10 行的接入账号不得被写回"），
恢复修复后重新全绿。

## 边界

1. 接入账号确需覆盖时只剩三条路：`credential.ini` 的 `BootstrapUserName` /
   `BootstrapPassword`、本地凭据模块、`modQueryAdapter.ConfigureBootstrapCredentialStore`
   写入 `QYMIS_BOOTSTRAP`。工作表不再是配置位置，现场提示与文档已同步。
2. 上一版填在第 10 行的接入账号在迁移与清理时被清掉，不做备份，也不写回：
   它不再被读取，留着只会以明文形式待在工作簿里；清掉后工作簿保持“已修改”，
   需要用户保存一次才落盘。
3. `RunQueryCredentialSecuritySelfTests` 不碰真实工作簿和凭据管理器，
   全程在临时工作簿的内存夹具里跑。
