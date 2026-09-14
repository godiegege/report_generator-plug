# 代码复审记录（第三轮）

日期：2026-09-14。
范围：当前工作区相对 `HEAD` 的未提交改动，共 12 个文件：两层登录模型（`bridge.vbs`
与内嵌副本）、工作表凭据来源、副本凭据清理与写回、旧版合并布局兼容、
凭据保存配对、桥接子进程启动重试及相应自测与文档。未修改生产代码。

## 结论先行

- 上两轮提出的 P1（表内密码随产物外发）、P2（取消保存清掉密码）、P2（旧版合并布局
  报 1004）、P2（保存失败留下"新账号 + 旧密码"）本轮全部用探针复跑，结果均已反转，
  确认修复。
- 本轮**没有发现新的 P1 或 P2**。下面四项 P3 里，P3-1 和 P3-3 改动很小，建议提交前
  顺手处理；P3-2 和 P3-4 可另开工单。
- 全部验证在本机回环替身与新建 Excel 实例中完成，仍未做真实内网协议联调。

## 发现

### P3-1：RunCredentialTests 在真实工作簿里必失败

位置：`modDeviceExpiryRefreshSelfTest.bas:781`（C4 段）、`:888`（C4f 段）。

本轮把工作表来源排到最前，但 C4 段仍假定共享凭据文件是最高优先级；
C4f 段又在 `ThisWorkbook` 里新建工作表并改名为"自动化设置"。两者在导入全部模块的
新建工作簿里都能过，在真正带设置表的业务工作簿里却有两种必然失败：

| 业务工作簿状态 | 实际结果 |
| --- | --- |
| 设置表第 9 行填了账号密码 | C4 段失败：`共享凭据文件的账号必须原样读出，当前=operator-user`，报的是共享文件，实际是被表内凭据盖住 |
| 设置表第 9 行为空 | C4f 段失败：`1004 - 此名称已被使用`，同名工作表已存在 |

两种情况都不会改动业务表里的内容（探针确认 `B9`/`D9` 原样保留），
但这组常驻自测在现场工作簿里等于永远是红的，而且报错指向错误的来源。

建议：C4 段进入前把工作表来源指到一张空的临时表（`OverrideCredentialSheet`），
或先断言当前来源不是工作表；C4f 段在真实设置表已存在时改为只读验证默认查找路径
能命中该表，不改名、不写入。

### P3-2：写回用 Value2 重新解析文本，输入格丢失文本格式时会改掉密码

位置：`modEmissionReportCore.bas:11848`（`RestoreQueryCredentialCells`）。

出具时"取出 → 清掉 → 复制 → 写回"这一对，写回走 `.Value2 = 字符串`。
四个输入格在设置界面准备后是文本格式，此时往返完全保真（探针 9 组样本全部一致）。
但出具入口（`GenerateEmissionReportLegacy`、`ExecuteCustomLinksReportPackageCore`）
不会重跑 `EnsureQueryCredentialUi`，操作员用"粘贴"或"选择性粘贴 → 数值"把密码
贴进去时单元格会带上来源的常规格式，此后每出具一次，写回都会让 Excel 重新解析：

```text
[=abc]      String:=abc      -> 公式 =abc（#NAME?）
[00123456]  String:00123456  -> Double:123456
[1/2]       String:1/2       -> Double:46024（日期序列）
[1E5]       String:1E5       -> Double:100000
[TRUE]      String:TRUE      -> Boolean:True
[+5]        String:+5        -> Double:5
```

改掉的是本工作簿内存里的配置，只表现为下一轮认证失败；变成公式的那一格
下次取出时是错误值，按现有逻辑当作空写回，密码格直接被清空。
操作员若随手保存工作簿，损坏就落盘。

触发条件是"常规格式 + 看起来像数字、日期、逻辑值或以 `=`/`+`/`-` 开头的密码"，
本系统业务密码是 8 字节 ASCII，纯数字或前导零密码并不罕见，因此按 P3 记录。

建议：写回时对字符串值先把目标格设为 `"@"` 再赋值（这本来就是四格的约定格式），
或者取出时同时记录 `NumberFormat` 一并还原；给 `RunQueryCredentialSecuritySelfTests`
补一组"常规格式 + `00123456`"的往返用例。

### P3-3：旧版布局下"检查连接"的状态行更新静默丢失

位置：`modEmissionReportCore.bas:11974`（`RefreshQueryCredentialStatus`）。

模块更新后、设置界面还没重跑的工作簿，第 10 行仍是 `B10:G10` 合并的旧状态行，
旧按钮仍在（宏名没变）。此时点"检查连接"会往 `E10` 写状态，`E10` 是合并区成员格，
写入不报错但值被盖住：探针得到 `B10after=[legacy-status-text]; E10after=[]`，
旧提示"点击保存查询账号，在系统弹窗中输入密码"一直留着，和新按钮文案对不上。
弹窗本身正常，因此只是误导，不影响功能。

建议：状态行写入改走 `QueryCredentialCellTarget(ws, QUERY_CRED_STATUS_CELL).Cells(1, 1)`，
或在两个按钮入口先做一次第 10 行布局迁移。

### P3-4：业务密码形状校验发生在两次网络往返之后

位置：`calibration_bridge/bridge.vbs:1661`、`:1674`（`AuthenticateBusinessUser`）。

`EncodeBusinessPassword` 对非 8 字节或含非 ASCII 的密码返回
`AUTH_ALGORITHM_UNCONFIRMED`，但这个判断在握手和业务用户查询都完成之后才做。
每个设备一个子进程、每个子进程重做两层认证，设备刷新轮次也不会因某台设备的
认证失败而停止，因此密码形状不对时，一轮里每台设备都白做一次握手加一次
`rsb` 查询才报同一个错，直到 30 秒整轮预算耗尽。

建议：在 `QueryDevice` 或 `RunOperation` 里、发起任何请求之前先调一次
`EncodeBusinessPassword(password)`，零请求即可返回 `AUTH_ALGORITHM_UNCONFIRMED`。
Python 用例"非 8 字节与非 ASCII 密码拒绝"可同时断言握手计数为 0。

## 备注（不构成缺陷）

- **出具后本工作簿变为"已修改"状态**：清掉与写回之后 `ThisWorkbook.Saved`
  由 True 变 False（探针 `savedBefore=True; savedAfter=False`），内容其实没变。
  出具流程本身不保存本工作簿，关闭时会多一次"是否保存"提示。改动前出具流程是否
  已经会弄脏本工作簿本轮未验证；如需消除，可在正常路径写回之后按取出前的
  `Saved` 状态还原，仅限正常路径。
- **启动失败重试的安全性说明过强**：`modCalibrationBridge.bas:43`、`:546` 和
  `.scratch/bridge-process-flake/report.md` 都说"两路输出为空即请求没发出去"。
  子进程在请求发出后硬崩溃（如 WinHTTP 或 MSXML 内部 0xC0000005、解码递归
  栈溢出）同样是 NTSTATUS 退出码加两路空输出，会被重发最多三次。桥接只做只读
  查询，重发无副作用，判定本身可以接受，建议把注释改成"请求即使已发出也无副作用"。
- **共享凭据文件的值不再裁剪**：`Key = value` 这种写法现在会得到带前导空格的密码。
  README 与示例已说明，且该功能尚未在内网正式部署，风险低；若已有现场文件，
  升级时需要提醒一次。
- **README 措辞**：`calibration_bridge/README.md:93` 写"出具结束立即写回"，
  实际是复制完成后立即写回（`modEmissionReportCore.bas:532`），出具过程中
  本工作簿内存里一直有凭据；建议按实际时序改写。

## 本轮实际验证

| 检查 | 结果 |
| --- | --- |
| 两层登录协议与桥接解码 pytest（`test_login_model.py` + `test_bridge_review.py`） | 29 passed，17.96 秒 |
| `python tools/build_bridge_script_module.py --check` | 一致，70657 字节 |
| `git diff --check`、改动文件末尾换行 | 通过 |
| 设备更新、工作流、校对缓存、凭据、安全清理、受控适配器、预算、内嵌脚本、进程、报告包 10 组 VBA 自测 | 全部 PASS |
| `RunCalibrationBridgeProcessSelfTests` 额外连跑 3 次 | 全部 PASS（合计 4/4） |
| 产物检查逐格残留探针（`B9`/`D9`/`B10`/`D10` 各留一格） | 四格均报错 |
| 取出/清理/写回往返，文本格式，9 组特殊样本 | 全部一致 |
| 取出/清理/写回往返，常规格式，9 组特殊样本 | 6 组被改写（见 P3-2） |
| 旧版合并布局：表内来源与状态行刷新 | 业务来源=工作表；接入来源未把状态行当账号；状态刷新丢失（见 P3-3） |
| 无链接归档版四格残留（回归） | 四格均为空，源工作簿保留 |
| 先清后复制的临时副本（回归） | 副本无凭据，源工作簿内存还原；`Saved` 由 True 变 False |
| 真实设置表存在时运行 `RunCredentialTests` | 填了账号时 C4 段失败；为空时 C4f 段 1004（见 P3-1） |

脚本：`run-review.ps1`（主探针与自测）、`verify-c4f-collision.ps1`、
`verify-c4f-collision-empty.ps1`；Excel 运行结果：`review-results.json`、
`verify-c4f-collision-results.json`、`verify-c4f-collision-empty-results.json`。
全部 Excel 检查在新建实例和内存夹具里完成，探针生成的临时 `.xlsm`/`.xlsx`
已删除，实例已退出，用户原有的 Excel 进程未触碰。
本轮没有进行真实内网协议联调，也没有运行带真实报告数据的完整出具流程。
