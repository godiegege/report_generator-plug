# 议题跟踪：本地 Markdown

本仓库的议题与规格说明以 Markdown 文件形式保存在 `.scratch/` 中。

## 约定

- 每项功能使用一个目录：`.scratch/<feature-slug>/`
- 规格说明文件为 `.scratch/<feature-slug>/spec.md`
- 每个实施议题单独保存为 `.scratch/<feature-slug>/issues/<NN>-<slug>.md`
- 议题从 `01` 开始编号，不使用单个合并议题文件
- 分诊状态记录在议题文件顶部附近的 `Status:` 行中
- 标签含义参见 `triage-labels.md`
- 议题实施完成后，将 `Status:` 设为 `resolved` 并勾选全部验收项（与 Wayfinding 的完成状态一致）
- 评论和对话历史追加到文件底部的 `## Comments` 标题下

## 技能要求“发布到议题跟踪器”时

在 `.scratch/<feature-slug>/` 下创建新文件；所需目录不存在时一并创建。

## 技能要求“获取相关议题”时

读取指定路径的文件。用户通常会直接提供文件路径或议题编号。

## Wayfinding 操作

供 `/wayfinder` 使用。每项工作使用一个映射文件，并为每个议题建立一个子文件。

- **映射文件**：`.scratch/<effort>/map.md`，保存备注、已有决策和待探索问题
- **子议题**：`.scratch/<effort>/issues/NN-<slug>.md`，从 `01` 开始编号，并在正文中记录问题
- **类型**：顶部附近的 `Type:` 行记录 `research`、`prototype`、`grilling` 或 `task`
- **状态**：顶部附近的 `Status:` 行记录 `claimed` 或 `resolved`
- **依赖阻塞**：通过 `Blocked by: NN, NN` 记录；列出的议题全部变为 `resolved` 后解除阻塞
- **任务前沿**：扫描尚未解决、未被阻塞且未被领取的议题，编号最小者优先
- **领取**：开始工作前将 `Status:` 设置为 `claimed` 并保存
- **解决**：在 `## Answer` 标题下追加答案，将状态改为 `resolved`，随后在 `map.md` 的已有决策部分追加摘要和链接
