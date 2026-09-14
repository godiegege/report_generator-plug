# 旧版合并布局与凭据保存配对（2026-09-14）

修复两个由工单指出的缺陷，均在 `modEmissionReportCore.bas`。

## 1. 旧版 B10:G10 合并布局导致出具中止

### 现象

更新模块后不打开设置界面、直接运行出具宏，在清理副本凭据这一步报错 1004，整轮出具中止。

### 根因

旧版把状态行放在第 10 行的 `B10:G10` 合并区，新版把这一行改成接入账号输入区
（`B10` 账号、`D10` 密码），状态行移到 `E10:G10`。迁移由 `EnsureQueryCredentialUi`
完成，而它只在打开设置界面时跑；先跑出具宏的工作簿仍是旧形状。

`ScrubQueryCredentialCells` 原先一次性清四格：

```vba
ws.Range(QueryCredentialCellsAddress()).ClearContents   ' "B9,D9,B10,D10"
```

`B10` 和 `D10` 此时落在 `B10:G10` 合并区里。Excel 对合并区的任何局部操作都拒绝，
连单独清左上角那一格也不行。实测（Excel 16.0）：

| 操作 | 结果 |
| --- | --- |
| `Range("B9,D9,B10,D10").ClearContents` | 1004 无法对合并单元格执行此操作 |
| `Range("D10").ClearContents`（成员格） | 1004 |
| `Range("B10").ClearContents`（左上角） | 1004 |
| `Range("D10").Value2 = x`（成员格） | 不报错，但值被合并区盖住，等于丢掉 |
| `Range("E10").MergeArea.ClearContents` | 通过 |

写回路径同样受影响：写成员格不报错，值却静默丢失。

### 改法

新增 `QueryCredentialCellTarget`，把地址落到 `MergeArea`（未合并时就是原格）。
`ScrubQueryCredentialCells` 改为逐格清各自的整块；`CaptureQueryCredentialCells` 和
`RestoreQueryCredentialCells` 统一读写 `.Cells(1, 1)`。

旧版布局下 `B10`/`D10`/`E10` 会落到同一块，取出读到同一个值、写回写同一格，
往返结果正确。

## 2. 保存失败留下"新账号 + 旧密码"

### 现象

"账号存入凭据管理器"写入失败后，表内变成弹窗里输入的新账号配上原来的旧密码。
表内凭据优先级最高（见 `modQueryAdapter.LoadCredentialFromAnySource`，账号和密码
都非空即算配置），下一轮先拿这组对不上的凭据去认证，只表现为查询失败。

### 根因

账号在弹窗返回后立刻写回，早于写入凭据管理器：

```vba
If Not modQueryAdapter.PromptQueryCredential(userName, password) Then Exit Sub
ws.Range(QUERY_CRED_USER_CELL).Value2 = userName   ' 早于 SaveQueryCredential
```

密码格只有保存成功才清（`ClearSheetPasswordAfterSave`），账号格却无条件改，两格
失去配对。空账号或空密码的提前返回分支也一样，会留下"空账号 + 旧密码"。

### 改法

去掉这一行，改为与密码格同一个 `saved` 闸门，顺序先清密码再写账号
（新增 `WriteSheetUserNameAfterSave`，与 `ClearSheetPasswordAfterSave` 对称）。

## 验证

`verify-fixes.ps1`：新建 Excel 实例，导入全部 14 个模块（跑通即等于通过编译），
在内存夹具里打桩弹窗、凭据管理器写入和来源探测，不碰业务工作簿、不写任何凭据。

| 探针 | 结果 |
| --- | --- |
| `ProbeLegacyLayoutOldImplementation`（旧实现一次性清四格） | `raised=1004` — 复现 |
| `ProbeLegacyLayoutCurrent` | `scrubbed=True; restored=True` |
| `ProbeSavePairing(saveFails)` | `user=probe-old-business; password=ProbeOld1` |
| `ProbeSavePairing(saveSucceeds)` | `user=probe-new-business; password=` |
| `RunQueryCredentialSecuritySelfTests` | `PASS` |

修复前同一组探针跑 `ProbeSavePairing(saveFails)` 得到
`user=probe-new-business; password=ProbeOld1`，即工单描述的无效组合。

自测函数 `RunQueryCredentialSecuritySelfTests` 补了三段：账号格的失败与成功分支
（第 5、7 节）、旧版 `B10:G10` 合并布局的取出/清理/写回往返（第 10 节）。
