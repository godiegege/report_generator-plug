# 代码审查记录

日期：2026-09-14。范围：当前工作区相对 `HEAD` 的未提交改动，重点为两层登录、
工作表凭据来源及其与出具流程的集成。未修改生产代码。

## 发现

### P1：工作表密码随报告进入归档文件

位置：`modEmissionReportCore.bas:11611`，关联归档路径 `CreateArchiveWithoutLinks`。

本次允许 `D9`、`D10` 长期保存明文密码，但出具流程仍复制整本工作簿生成归档。
`RemoveArchiveExternalMetadata` 只移除外链、路径元数据等内容，不清除凭据单元格。
因此，按新增界面填写两套凭据后正常出具，最终 `.xlsx` 归档中仍有两套密码。
转换为无宏格式不会删除单元格值，README 中“不得随报告归档”的说明也不能阻止该路径。

复现：在独立 Excel 实例中导入当前模块，创建虚构凭据工作表，实际调用
`CreateArchiveWithoutLinks`，重新打开生成的 `.xlsx` 检查：

```text
businessPasswordRetained=True; bootstrapPasswordRetained=True
```

建议：在归档副本保存前清除两行凭据，并增加归档产物检查；保留源模板中的配置。

### P2：取消凭据保存也会删除当前工作表密码

位置：`modEmissionReportCore.bas:11688`–`11689`。

`SaveQueryCredentialFromSettings` 在打开系统对话框前就清空 `D9`。
过去该单元格不作为有效凭据来源，现在它可以是唯一有效的业务密码来源。
用户点击“账号存入凭据管理器”后取消，原密码已被删除，且没有保存到凭据管理器。
下一轮读取凭据时会回退到其他账号，或因缺少凭据而查询失败；写入失败分支也会清空密码。

复现：仅在临时工作簿中将 `PromptQueryCredential` 替换为返回 False 的取消替身，
其余保存逻辑使用当前源码。设置虚构的 `D9` 值后执行按钮处理函数：

```text
passwordRetainedAfterCancel=False
```

建议：只有凭据管理器写入成功后才清空 `D9`；取消或写入失败时保留原账号和密码。

## 实际验证结果

| 检查 | 结果 |
| --- | --- |
| 两层登录与桥接回归 pytest | 29 passed，18.61 秒 |
| `python tools/build_bridge_script_module.py --check` | 一致，70657 字节 |
| `git diff --check` | 通过 |
| 设备更新、工作流、校对缓存、凭据、受控适配器、预算、内嵌脚本、报告包共 8 组 VBA 自测 | 全部 PASS |
| `RunCalibrationBridgeProcessSelfTests` | FAIL：非 ASCII 设备编号往返失败，`BRIDGE_FAILED` |
| 实际归档及取消操作探针 | 上述两个问题均复现 |

进程自测失败与现有 `.scratch/sheet-credential-input/report.md` 记录的间歇性问题一致；
进程执行和临时输出读取逻辑本次未改动，因此不将其列为新增回归。
本轮未访问真实内网服务，不能据此确认生产协议联调通过。

首次归档探针使用未保存的新工作簿，扩展名与实际格式不符，探针未完成。
修正夹具为先保存成 `.xlsm` 后，重新运行两个探针，均得到以上结果。
临时 Excel 实例已退出，生成的虚构凭据工作簿已清理。

复现脚本：`run-review.ps1`；两个探针结果：`review-results.json`。
结论：建议修复上述 P1、P2 后重新审查。
