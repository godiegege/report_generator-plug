# 审查修复记录

日期：2026-09-14。对应 `report.md` 中的 P1、P2 两项发现。

## P1：工作表密码随报告进入归档文件

审查只点了归档版，实际同一份 `wbReport` 还会另存成**工作版 `.xlsm`**
并被 `RecordReportPackageArtifact` 记成报告包产物，两个产物都带明文密码，
因此清理放在工作副本刚打开的位置，归档路径再单独复查一次。

| 位置 | 改动 |
| --- | --- |
| `modEmissionReportCore.bas` `ScrubQueryCredentialCells` | 新增：清掉副本设置表的 `B9`/`D9`/`B10`/`D10` 与状态行。状态行是合并区左上角，只清单格会按"合并单元格"报 1004，按 `MergeArea` 整块清 |
| `modEmissionReportCore.bas` `VerifyNoQueryCredentialCells` | 新增产物检查：四格任一残留即 `vbObjectError + 1222` 失败，只报单元格地址，不回显账号密码 |
| `modEmissionReportCore.bas` `QueryCredentialSheet` / `QueryCredentialCellsAddress` | 新增：按中文名和旧名 `AutomationSettings` 定位设置表；四格地址集中一处，界面格式化也改用同一份 |
| 生成报告与自定义链接两条出具流程 | 工作副本 `OpenWorkbookSafely` 之后立即 `ScrubQueryCredentialCells` + `VerifyNoQueryCredentialCells`，工作版、归档版和 PDF 都从清理后的副本派生 |
| `CreateArchiveWithoutLinks` / `RemoveArchiveExternalMetadata` | 归档副本再清一次并在 `VerifyArchiveWithoutExternalReferences` 之后复查，将来新增产物路径漏清也会被挡住 |

只动副本，源工作簿配置保留（探针里 `sourceWorkbookKept=True`）。

## P2：取消凭据保存也会删除当前工作表密码

| 位置 | 改动 |
| --- | --- |
| `SaveQueryCredentialFromSettings` | 删掉弹窗之前的 `ClearContents`；改为写入凭据管理器成功后才调 `ClearSheetPasswordAfterSave` |
| `SaveFailed` 分支 | 不再清密码格：写入没成功时表里可能是唯一有效来源 |
| 账号或密码为空的分支 | 补上 `password = vbNullString`，早退路径不把密码留在局部变量里 |
| `ClearSheetPasswordAfterSave` | 新增：把"只有保存成功才清空"这条规则单独落成一个可自测的入口 |

## 验证结果

| 检查 | 命令 | 结果 |
| --- | --- | --- |
| 审查探针三项（归档、临时副本、取消） | `.scratch/code-review-2026-09-14/verify-fixes.ps1` | ALL EXPECTED |
| VBA 自测十一项（含界面探针与新增安全自测） | `.scratch/sheet-credential-input/run-selftests.ps1` | 全部 PASS |
| 两层登录与解码回归 29 项 | `python -m pytest .scratch/login-model-two-layer/test_login_model.py .scratch/code-review-2026-09-12/test_bridge_review.py` | 全部通过 |
| 内嵌模块与源脚本一致性 | `python tools/build_bridge_script_module.py --check` | 一致，70657 字节 |
| `git diff --check` | — | 通过 |

探针结果（修复后）：

```text
VerifyArchiveProbe  : businessPasswordRetained=False; bootstrapPasswordRetained=False;
                      businessUserRetained=False; bootstrapUserRetained=False; sourceWorkbookKept=True
VerifyTempCopyProbe : tempCopyHasCredentials=False; sourceRestored=True
VerifyCancelProbe   : passwordRetainedAfterCancel=True
```

新增常驻自测 `RunQueryCredentialSecuritySelfTests`（`modEmissionReportCore.bas`）：
副本清理清掉四格与状态行、清干净的副本通过检查、残留任一格必须报错、
保存未成功保留表内密码、保存成功才清空。全程只用临时工作簿，不写文件、不弹窗。

首次运行归档探针报 `1004 无法对合并单元格执行此操作`，原因是状态行 `E10:G10`
是合并区，只清左上角属于部分清理；改为按 `MergeArea` 清理后通过。

## 追加修复：临时工作副本

上一版把清理放在"打开副本之后"，临时副本 `~...xlsm` 仍会带着明文凭据
在输出目录里存在整个出具过程（几分钟），Excel 崩溃还会留下。
评估确认临时副本本身是必要的（`SaveCopyAs` 是唯一能快照内存状态又不改变
活工作簿身份的手段，`~` 临时名保证失败时不留顶着正式名的半成品），
因此改为**先清后复制**：

| 位置 | 改动 |
| --- | --- |
| `CaptureQueryCredentialCells` / `RestoreQueryCredentialCells` / `QueryCredentialCellAddresses` | 新增：把四格加状态行取出、写回；只动内存，本工作簿不保存 |
| 两条出具流程的 `SaveWorkbookCopyOrRaise` 前后 | 取出 → 清掉 → 复制 → 立即写回，临时副本从生成那一刻起就不带凭据 |
| 两条流程的取消路径与出错路径 | 各补一次写回，避免出错停在"已清空"的状态；重复写回同样的值没有副作用 |
| 副本打开后的清理与检查 | 保留为兜底，将来改了复制方式也不会把凭据带进产物 |

不增加保存次数（`SaveCopyAs` 仍然只有一次）。

## 仍然存在的问题

- `RunCalibrationBridgeProcessSelfTests` 间歇性 `BRIDGE_FAILED` 已单独定位并修复，
  见 `.scratch/bridge-process-flake/report.md`（根因是子进程偶发 `0xC0000142`
  启动失败，不是临时文件共享冲突）。
