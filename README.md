# 学术 PPT 模板与格式适配 · v4

将论文、图表和已有讲稿迁入给定 PowerPoint 模板。Agent 按受众、时长、科学证据和原稿保留条件编写逐页计划。脚本生成可编辑稿，检查实际继承链和内容，试改能安全处理的版式问题，再逐页核对真实导出。

[Skill 入口](SKILL.md) · [完整示例与依赖](references/usage.md) · [本地验证结果](SUBMISSION.md)

## 快速试用

在本目录使用 Python 3.9+。下面是两页、60 秒的合成示例，第二页保留原生图表和内嵌工作簿。生成器只接受常规无宏 PPTX 或 POTX。

```sh
python -m pip install -r requirements.txt
D=$(mktemp -d)
python -B example/demo.py "$D/in"
python -B scripts/build.py "$D/in/plan.json" "$D/out"
python -B scripts/audit.py "$D/in/plan.json" "$D/out"
python -B scripts/repair.py "$D/in/plan.json" "$D/out"
python -B scripts/render.py "$D/out/presentation.pptx" "$D/out"
```

导出优先使用 LibreOffice Impress。若已从同一版 PPTX 导出 PDF，最后一行追加 `--pdf "$D/export.pdf"`。预览需要 PyMuPDF 或 Poppler。缺导出工具时保留实际可用的 PPTX 和失败说明。真实任务还要按[结果契约](references/contract.md)执行 finish，使用案例自己的 case.json 和 task.md。

| 工作环节 | 要检查的材料 |
| --- | --- |
| [读材料](references/inputs.md)和[编排](references/plan.md) | 物理页、原稿对象、主题、逐页主张与讲解顺序 |
| [审计](references/guard.md)和[模板继承](references/template.md) | audit.json、template_trace.json、实际占位符与字段 |
| [科学证据](references/content.md) | 来源定位、数字和单位、面板、图号、局限和备注 |
| [试改及复跑](references/repair.md) | fixes.json、修订计划、前后度量和未决项 |
| [渲染复核](references/render.md)和[任务要求](references/checks.md) | render.json、逐页 PNG、requirements.json、preflight.json |

保留手写计划、原生模板和 v1 的输出结构。旧引擎标识 1.0.0 沿用，报告中的 audit_version 为 4。仓库地址来自旧版，本次仅在本机更新。
