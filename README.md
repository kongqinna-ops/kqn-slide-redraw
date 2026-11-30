# KQN 幻灯片转绘

面向 Codex 的本地技能。将 NotebookLM 等工具生成的整图 PPTX、幻灯片 PDF 和截图转绘为可编辑的 PowerPoint。保留原版式和插图，按原图位置重建标题、正文、图表标签及来源。现有的 PowerPoint 原生对象可保留。

## 安装与使用

将本仓库下载或克隆为 `kqn-slide-redraw` 文件夹，放入 Codex 的个人技能目录 `~/.codex/skills/`，确认 `SKILL.md` 位于该文件夹的第一层。然后在 Codex 中上传源文件并输入以下指令。

> 用 $kqn-slide-redraw 转绘这份 PPT。

本地脚本使用 Python、Pillow 和 python-pptx。处理 PDF 需要 PyMuPDF，修补底图需要 OpenCV 和 NumPy。基础流程在本地运行。

- [技能说明](SKILL.md)
- [脚本命令、依赖和页面规格](references/workflow.md)

默认将文字转为原生文本框。复杂插图和图表柱形可以作为原图保留。如需由数据驱动的可编辑图表，可在任务中指定原生图表重建。
