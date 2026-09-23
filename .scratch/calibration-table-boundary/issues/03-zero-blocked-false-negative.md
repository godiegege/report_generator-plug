# 03：零阻断边界自测存在假阴性——有效期表头被漏识时仍全绿

Type: bug

Status: resolved

## 原因与修复

静态审查发现：`RunCalibrationScanBoundarySelfTests` 的 `AssertCalibrationScanBoundaryCase`
（modEmissionReportCore.bas:6716 起）只断言两件事——扫描截断警告数与阻断数。
当有效期表头被整个漏识时，校验路径走 `headerCount = 0` 分支，只写一条
severity-1 的普通警告（类型"原始记录设备有效期"，内容"未识别到校准/检定有效期
字段"），既不计入截断警告也不计入阻断，于是 `(0, 0)` 期望值的用例
（夹具第 6632、6674、6677 行三处）在"日期从未被核查"的情况下依然全部通过。

修复：`AssertCalibrationScanBoundaryCase` 增加第三条断言——当
`expectedWarnings = 0 And expectedBlocked = 0` 时，校验路径结果行中必须存在
G="通过" 且 F 列含"已核查"（`U("5DF2,6838,67E5")`）的通过行
（`checkedPassRows >= 1`）。该文案只在 `expiredCount = 0` 的成功分支
（:6418-6424）写出，前置条件是表头被识别、日期逐格核查且无过期——表头漏识时
必然缺失，断言立即失败并报
"零阻断用例缺少"已核查有效期"通过行：有效期表头可能被漏识，日期未实际参与核查。"

选型说明：

- 只对零阻断用例启用：阻断行（G="错误"）本身已证明表头被识别，重复断言无增量；
  而通过行只在 `expiredCount = 0` 时写出，非零阻断用例不写通过行，无条件启用
  会误报。
- 匹配 F 列（当前内容）而非 H 列（建议），且"已核查"在结果行文案中唯一
  （全文件仅 :6422 一处），过期设备行的 F 列是日期文本，不会误匹配。
- 断言仍只看公开行为（结果行），不触碰私有扫描过程内部计数，符合既有
  自测口径（技术设计 §14）。

## 验证

2026-09-23 复跑（09-22 那次 Part D 因变异语句括号失衡而编译失败，并未真正验证），隔离 Excel COM 实例（`.scratch/review-fixes-2026-09-22/run-verify.ps1`）：

- Part A：`RunCalibrationScanBoundarySelfTests` + `RunAllDeviceExpiryTests`
  复跑全 PASS（13 处边界用例含 3 处零阻断用例，新断言在正常路径下不误伤）。
- Part D 变异试验：在 VBE 中于 `IsCalibrationValidityHeaderCell` 空文本守卫后插入
  `Exit Function`（强/弱分支都不执行，表头彻底漏识），边界自测立即失败且报错正是
  新断言文案；删除变异行后复跑 PASS。
  证明零阻断用例不再可能"静默全绿"。
- 全部结果见同目录 `verify.json`，退出码 0。

## Comments

2026-09-22：第五轮静态审查报告 P2：零阻断边界用例的断言不足以证明"日期被实际
核查"，表头漏识路径只产生普通警告，两条既有断言均可假通过。核实属实，已按
上述方案补断言并经变异试验验证有效性。
