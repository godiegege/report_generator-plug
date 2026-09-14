# 账号密码直接填在自动化设置表里

日期：2026-09-14。
来源：现场反馈"很多人都是同一个账号密码，填在表里就能用"。

## 改前状态与问题

改前工作表只读 `B9` 里的账号名，密码格 `D9` 是旧版残留，
`EnsureQueryCredentialUi` 和"保存查询账号"都会无条件 `ClearContents`，
填进去的密码下一次准备工作流就被清掉。凭据来源只有三级：
共享凭据文件 > 本地凭据模块 > Windows 凭据管理器。

接入（Bootstrap）账号在工作表上完全没有入口，只能改 `credential.ini`、
改本地凭据模块或执行 `ConfigureBootstrapCredentialStore`。
现场看到的"接入账号来源：未配置"就是这一层缺配置。

## 改后模型

自动化设置表第 9 行填业务查询账号，第 10 行填接入账号，
`B` 列账号、`D` 列密码，四格都是文本格式。读取顺序变成四级：

1. 自动化设置工作表（本次新增，优先级最高）
2. 共享凭据文件 `credential.ini`
3. 本地凭据模块 `modQueryCredentialLocal`
4. Windows 凭据管理器 `EmissionReport_DeviceQuery` / `QYMIS_BOOTSTRAP`

工作表这一级要求账号和密码同时填写才算配置。只填账号就生效的话，
"账号存入凭据管理器"清空密码格之后，残留的账号会一直挡住后面的来源，
现场只看到 `CREDENTIAL_UNAVAILABLE`，很难想到是表里剩了半组账号。

代价是密码明文留在工作簿里，已写进模块注释、README 和来源描述
（来源描述带"明文"二字，状态行短标签是"工作表(明文)"）。

## 代码改动

| 文件 | 改动 |
| --- | --- |
| `modQueryAdapter.bas` | 新增工作表来源：`CredentialSheet` / `SheetCredential` / `CellText`，业务与接入两条读取链都排在最前；新增来源短标签 `GetCredentialSourceShortText` / `GetBootstrapCredentialSourceShortText`；长描述对工作表来源标注"明文"；新增自测钩子 `OverrideCredentialSheet` |
| `modEmissionReportCore.bas` | 第 9/10 行改成两套账号的输入区，`D9` 不再被清空；状态行移到 `E10:G10` 并改用短标签；按钮标题改为"账号存入凭据管理器"；旧版 `B10:G10` 合并状态行只在检测到合并时清理一次 |
| `modCalibrationBridge.bas` | 新增脚本来源短标签 `GetCalibrationBridgeSourceShortText`；缺账号的两条提示改为先说工作表第 9/10 行 |
| `modDeviceExpiryRefreshSelfTest.bas` | 新增 C4c–C4f 四组用例与临时工作表夹具 |
| `README.md`、`credential.ini.example`、`modQueryCredentialLocal.bas.example` | 四级来源顺序、明文告警与按钮改名 |

单元格地址在 `modQueryAdapter` 和 `modEmissionReportCore` 各有一份常量，
改地址要同时改两处；C4f 用例按真实表名建表，能挡住表名或地址写错。

## 验证结果

| 检查 | 命令 | 结果 |
| --- | --- | --- |
| VBA 自测十项（含界面探针） | `.scratch/sheet-credential-input/run-selftests.ps1` | 全部 PASS |
| 两层登录协议与解码回归（29 项） | `python -m pytest .scratch/login-model-two-layer/test_login_model.py .scratch/code-review-2026-09-12/test_bridge_review.py` | 全部通过 |
| 内嵌模块与源脚本一致性 | `python tools/build_bridge_script_module.py --check` | 一致，70657 字节 |

界面探针 `VerifyCredentialPanelProbe` 直接调 `EnsureQueryCredentialUi`，
覆盖三件事：旧版 `B10:G10` 合并状态行被清掉且不留残字、
四格保持文本格式、第二次调用不清掉已经填好的四格内容
（`B9`/`D9`/`B10`/`D10` 原样保留，按钮仍是两个）。

新增用例：

- C4c 工作表来源盖过共享凭据文件，账号裁空格、密码原样、来源描述不回显账号密码
- C4d 只填账号不填密码时回退共享凭据文件
- C4e 没有输入区的工作簿照常回退
- C4f 不走覆盖钩子，按真实表名"自动化设置"定位 `B9/D9/B10/D10`

## 复审修复

`.scratch/code-review-2026-09-14/report.md` 提出两项问题，修复与验证记录见
同目录 `fixes.md`：

| 问题 | 修复 |
| --- | --- |
| P1 表内密码随工作版和归档版发出去 | 工作副本一打开就清掉四格并复查，归档路径再清一次；新增 `ScrubQueryCredentialCells` / `VerifyNoQueryCredentialCells` |
| P2 弹窗点取消也会清掉表内密码 | 改为写入凭据管理器成功后才清；失败与取消一律保留，规则落到 `ClearSheetPasswordAfterSave` |

新增常驻自测 `RunQueryCredentialSecuritySelfTests` 覆盖这两条规则。

## 遗留问题

`RunCalibrationBridgeProcessSelfTests` 间歇性失败已在
`.scratch/bridge-process-flake/report.md` 定位并修复。

原先怀疑的"读取重定向临时文件时共享冲突"不成立：实测是子进程偶发
根本没启动起来（退出码 `0xC0000142`，两路输出皆空）。已在
`RunBridgeProcess` 外层加启动失败重试，对照实验显示关闭重试 120 次失败 3 次、
打开重试 120 次零失败。复现脚本：`.scratch/sheet-credential-input/run-bridge-repeat.ps1`。
