# 文献汇报 PPT Skill

用一篇论文和配套补充材料，制作适合 **10–15 分钟汇报**的可编辑 PowerPoint。技能从核心科学问题出发，指导智能体选用原始 Figure 和 panel，解释实验设计与证据，并核对每页结论能否追溯到原文。[查看完整技能](skills/paper-to-slides/SKILL.md)

## 在智能体中使用

将本仓库的 `skills/paper-to-slides/` 整体复制到智能体的技能目录。Claude Code 可使用项目内的 `.claude/skills/paper-to-slides/`。复制后，该路径下应直接包含 `SKILL.md`、`references/` 和 `scripts/`。[打开技能目录](skills/paper-to-slides)

重新打开会话，附上论文和补充材料，即可发送以下请求。

> 使用 $paper-to-slides，根据附件中的论文与补充材料，做一份 12 分钟的中文组会文献汇报。请用作者的框架图讲清研究设计，用原始 panel 支撑主要发现，最后给我可编辑的 PPTX。

没有技能加载器的 LLM 可以读取 [SKILL.md](skills/paper-to-slides/SKILL.md) 作为任务指令，并按其中的链接读取对应指南。要交付文件，运行环境需要具备生成 PPTX 的能力。

## 工作方式

| 制作环节 | 可用资源 |
| --- | --- |
| 选证据、定分镜 | [证据表与分镜指南](skills/paper-to-slides/references/evidence-storyboard.md)提供按主张回查原图、合并或拆分结果页的方法。 |
| 从 PDF 取原图 | [原图裁切工具](skills/paper-to-slides/references/figure-extraction.md)支持先预览整页，再按页码和区域导出高清 PNG。 |
| 生成可编辑文件 | [PPTX 生成器与示例](skills/paper-to-slides/references/build-deck.md)将逐页布局、文本、原图、箭头和演讲备注写入 PowerPoint。 |

两个 Python 工具均可选，各自的安装命令与用法见对应指南。
