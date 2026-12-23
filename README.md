# 学术 PPT 模板与格式适配 · v5

将论文图表、起始稿和讲稿迁入指定 PowerPoint 模板，保留可编辑对象、逐页来源与修改记录。适用于无宏 PPTX 或 POTX。由 Agent 根据原文写计划，选择真实母版与版式。脚本生成可编辑稿，再检查交付物。

从 [SKILL.md](SKILL.md) 开始。环境和完整示例见[使用说明](references/usage.md)。以下命令在本目录执行，使用随包的合成材料。示例目标为两页、60 秒，第二页保留原生图表与工作簿。

```sh
python -m pip install -r requirements.txt
D=$(mktemp -d)
python -B example/demo.py "$D/in"
python -B scripts/build.py "$D/in/plan.json" "$D/out"
python -B scripts/audit.py "$D/in/plan.json" "$D/out"
python -B scripts/render.py "$D/out/presentation.pptx" "$D/out"
```

导出使用 LibreOffice Impress。已有其他 Office 工具生成的同版 PDF 时，最后一行追加 `--pdf "$D/export.pdf"`。PNG 生成需要 Poppler 或 PyMuPDF。未完成导出时保留 PPTX、错误原因和未验证项目。真实任务继续按[结果契约](references/contract.md)运行 finish。

| 要解决的问题 | 操作依据 |
| --- | --- |
| 读全论文、原稿和图号 | [材料读取](references/inputs.md) |
| 选择模板中的版式、占位符和图表 | [编排计划](references/plan.md) |
| 检查字距、页脚、样页差异及溢出 | [审计清单](references/guard.md) |
| 核对导出件、字体和预览 | [渲染复核](references/render.md) |
| 核对任务硬约束和交付文件 | [任务检查](references/checks.md) |

v5 恢复 v3 的只读审计与交付检查，取消 v4 的自动修稿。v1 生成引擎、计划字段和报告中的引擎版本 1.0.0 保持不变。本地合成验证及边界见[作品说明](SUBMISSION.md)。未获取隐藏案例或 v5 对照评分。本版仅在本地制作，保留的仓库地址来自旧版。
