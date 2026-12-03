# 个人 Agent Skills

这里收录四个用于 Codex 与 Agent 的实用技能，涵盖中文自然写作、专利检索归档、论文精读与检索，以及原生 PPTX 课件汇报与单文件 HTML 幻灯片制作。

| 技能 | 用途 | 来源 |
| --- | --- | --- |
| [`natural-chinese-writing`](skills/natural-chinese-writing/SKILL.md) | 多步骤任务起步时说明熟手做法，也用于润色中文报告和组内材料，按要求保留原文、术语和证据，统一 Word 正文、表格和公式格式。 | 个人工作流。外部写作参考见[来源说明](skills/natural-chinese-writing/references/external-adoption.md)。 |
| [`cnipa-patent-workflow`](skills/cnipa-patent-workflow/SKILL.md) | 编写 CNIPA 检索式，筛选题录，核验全文并分类归档。 | 个人工作流。用 `$cnipa-patent-workflow` 显式调用。 |
| [`academic-search`](skills/academic-search/SKILL.md) | 刚入门时，用一个领域实例演示专家如何判断。问题还不明确时，先读已有材料，形成具体问题，再用补充检索和 Zotero 注释推进下一轮。精读时可对照方法、代码和实验，设计最小对照。 | 基于 [ustc-ai4science/academic-search](https://github.com/ustc-ai4science/academic-search) 的本地 `1.2.4` 改版，保留[原 MIT 许可证](skills/academic-search/LICENSE)。 |
| [`frontend-slides`](skills/frontend-slides/SKILL.md) | 原生 PowerPoint（`.pptx`）高校课程讲义与科研汇报的模板对齐生成、权威原图复用、去 AI 味多版本逐页修订与高清渲染质检；同时支持固定 16:9 单文件 HTML 幻灯片创作与 PPTX 转网页。 | 融合个人原生 PPTX 生成与科研汇报修订工作流，HTML 幻灯片部分基于 [zarazhangrui/frontend-slides](https://github.com/zarazhangrui/frontend-slides) 改版并保留[原 MIT 许可证](skills/frontend-slides/LICENSE)。 |

## 在 Codex / Agent 中使用

克隆本仓库，把所需的 `skills/<名称>/` 整个目录复制到目标项目的 `.agents/skills/`，或在用户目录的 `.agents/skills/` 下跨项目使用；在 Codex 中可输入 `$<名称>` 显式调用。对于已安装的同名技能，先确认要使用的版本。`academic-search` 与 `frontend-slides` 的辅助脚本可按各自 `SKILL.md` 说明按需运行。

```bash
git clone https://github.com/luojiafish/personal-skills.git
```
