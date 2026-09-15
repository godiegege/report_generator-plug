# 接入账号内置默认值

日期：2026-09-15。

## 背景

现场（nast-pve 工作站）点"检查连接"时弹窗显示 `REACHABLE HTTP_404`，
但"接入账号来源：未配置"。`HTTP_404` 是根路径探测的正常结果（只认 Server 头为 DIOCP）；
真正的问题是接入（Bootstrap）账号四个来源都没有配置，正式校对会在启动子进程前
返回 `BOOTSTRAP_CREDENTIAL_UNAVAILABLE`。

操作员把业务账号 PFSCXZH 同时填进第 10 行后，命令行联调返回 `AUTH_REJECTED`：
握手已到达服务端并返回 HTTP 200，`__result` 非 0，说明业务账号不是握手凭据。

随后从官方客户端抓包确认 `/api/dssAuthentication/shake` 使用的是客户端内置凭据
`{"authentication":"MDAxOjEyMw=="}`，即 `001:123`。用该凭据做 Bootstrap、
PFSCXZH 做业务账号，在 192.168.133.24:8081 上对设备 BZ20110090 联调成功，
返回 `QUERY_SUCCESS`，有效期 `2027-05-29`。

## 决策

接入账号由官方客户端内置、各工位相同、与操作员无关，因此作为**最低优先级默认值**
内置到 `modQueryAdapter`：现场只需填写业务账号，第 10 行留空即可。
工作表第 10 行、共享凭据文件、本地凭据模块、Windows 凭据管理器任一配置了
接入账号时仍然覆盖默认值，读取顺序不变。业务账号没有内置默认。

这推翻了 `.scratch/login-model-two-layer/report.md` 边界项 1 "接入账号不写进源码"。
代价：这组凭据随源码入库并推到远端仓库（`origin` 为 GitHub），
凭据本身已内置在官方客户端里、任何持有客户端的人都能抓到，但仍属内网系统凭据，
仓库可见范围需与此相称。

## 代码改动

| 文件 | 改动 |
| --- | --- |
| `modQueryAdapter.bas` | 新增 `BUILTIN_BOOTSTRAP_USER` / `BUILTIN_BOOTSTRAP_PASSWORD` 常量；`LoadBootstrapCredentialFromAnySource` 第五级回退 `BuiltInBootstrapCredential`（Source = `BuiltInDefault`）；来源短标签"内置默认"与完整描述；自测钩子 `OverrideBuiltInBootstrapDefault` 用于关闭默认值验证缺失路径 |
| `modDeviceExpiryRefreshSelfTest.bas` | `RunCredentialTests` 新增 C7：四个来源都缺失时接入账号回退内置默认、描述不回显账号密码、关闭默认后回到未配置、业务账号无默认；失败清理恢复开关 |
| `modCalibrationBridge.bas`、`modEmissionReportCore.bas` | 头部与输入区注释说明内置默认 |
| `calibration_bridge/README.md`、`credential.ini.example`、`modQueryCredentialLocal.bas.example` | 登录模型、查询账号、来源顺序、错误码表补充内置默认 |

`bridge.vbs` 与内嵌脚本模块未改动，默认值只在 VBA 侧生效并经标准输入 XML 传给子进程；
命令行 `/interactive` 联调仍按提示手工输入两套账号。

## 验证

`run-selftests.ps1`：新建 Excel 实例导入全部模块（不含本机 `modQueryCredentialLocal.bas`），
本机凭据管理器无 `QYMIS_BOOTSTRAP`，结果见 `selftest-results.json`：

| 测试 | 结果 |
| --- | --- |
| VerifyCompileProbe | COMPILED |
| VerifyBuiltInBootstrapProbe | source=BuiltInDefault，短标签"内置默认"，描述不含密码；关闭后 NOTHING / "未配置" |
| RunCredentialTests（含新增 C7） | PASS |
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

未做的验证：内网在线联调只在现场以命令行方式完成，本次改动后的 Excel 内正式校对
（第 10 行留空、状态行显示"接入：内置默认"、设备查询成功）尚待现场确认。

## 现场操作

1. 重新导入 `modQueryAdapter.bas`、`modDeviceExpiryRefreshSelfTest.bas`、
   `modCalibrationBridge.bas`、`modEmissionReportCore.bas`。
2. 自动化设置表第 10 行 B10 / D10 清空（保留或改填其他值也可，填了就以表内为准）。
3. 点"检查连接"，弹窗最后一行应为"接入账号来源：内置默认（…）"。
