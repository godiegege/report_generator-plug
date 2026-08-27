# 02: 统一 Office 安全打开与状态恢复

**What to build:** 让外部 Excel 文件和 Word 模板在受控安全状态下打开，并在成功、取消和异常后恢复调用前的 Excel/Word 状态，使不可信文档不能借自动化流程执行宏或污染用户会话。

**Blocked by:** None (can start immediately).

**Status:** ready-for-agent

- [ ] 外部 Excel 与 Word 文档打开前强制禁用自动执行宏，并在结束后恢复原安全设置。
- [ ] ScreenUpdating、Calculation、DisplayAlerts、EnableEvents、StatusBar 及 Word 对应状态在所有退出路径恢复。
- [ ] 无法建立安全打开条件时返回安全失败，不能降级为警告或继续出具。
- [ ] 受控夹具验证外部文档打开失败和安全设置恢复，不依赖私有过程调用。

## Comments

2026-08-25：已实现共享 Office 安全打开和状态恢复，并将所有现有 Excel 外部打开及 Word 模板打开迁移至该接口。隔离 Excel 实例已通过状态恢复和报告包日志安全性自测；宏文件和受保护 Word 模板的真实集成夹具仍需补充。
