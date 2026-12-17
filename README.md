# 学术 PPT 模板与格式适配 · v2.0.0

给 Agent 的入口是 [SKILL.md](SKILL.md)。包名沿用 academic-template-adapter。与 v1 相比，增加了按实际输入自动生成计划、跨页版式检查、安全重排、逐页数字定位、合同填充和按同一文件版本复核。v1 的计划与单步脚本仍可使用。当前是本地版本，GITHUB_URL.txt 沿用原有项目地址，不表示远端已经同步。

## 快速复跑

从本目录执行。Python 3.9+，建议在独立环境中从 PyPI 安装依赖。导出另需 LibreOffice Impress、可选 Windows PowerPoint 或可用的本地 Office 转换器，详见 [依赖与手工示例](references/usage.md)。

```sh
python -m pip install -r requirements.txt
python -B scripts/run.py --input ./in --work ./work --output ./out
```

in 中放 case.json、task.md、论文或材料、指定的 .pptx/.potx 与任务要求的起始稿。使用三个互不包含的目录。同一案例沿用一组目录，并保持输入只读。程序会记录自己写入的文件，检测到其他来源的同名文件或人工修改的成果，会停止覆盖。旧版本保存在 work 的独立轮次目录。

下面可生成一份**合成示例**。在无同名目录的位置运行，输入文本说明单次计数对比。demo 另附的手写 plan.json 供单步回归，自动路径从实际模板、材料和原稿规划。

```sh
python -B example/demo.py demo-in
python -c "import json,pathlib; p=pathlib.Path('demo-in'); (p/'case.json').write_text(json.dumps(dict(case_id='demo',slide_count=2,duration_seconds=60,audience='lab',output_contract=dict(required=['case_id','deck','pdf','status','slides']))),encoding='utf8'); (p/'task.md').write_text('Adapt the starting deck in English. Keep the editable chart. Include cover and results.',encoding='utf8')"
python -B scripts/run.py --input demo-in --work demo-work --output demo-out
```

示意输出为 demo-out/presentation.pptx、presentation.pdf、previews/page-001.png 和 page-002.png，以及下表的记录。第一次完成后通常是 partial，需复核证据与预览。若机器没有导出器，PDF 和图片缺口会记入报告。

| 路径 | 说明 |
|---|---|
| work/requirements.json、plan.json | 识别到的约束与可编辑页计划。以原任务为准，文件名、页数、语言、时间有冲突时先核实。 |
| work/last.json、work/本轮目录/ | 执行耗时、轮次名，轮次内含命令日志、输入索引或本轮状态、复核模板。再次复核时可由计划的 inventory 定位首次扫描。 |
| out/evidence.json、mapping.json | 输入校验和与计划、页级主张和来源。mapping 的 input/ 路径指原始输入，数字引用按 sources 从 1 起编号。 |
| out/changes.json、notes.md | 原页到新页的变更、删减理由、几何调整与逐页讲稿。 |
| out/audit.json、render.json、review.md | 继承与样板比较、版式偏差、渲染和文件摘要、验收清单与待核项。 |
| out/requirements.json、result.json | 任务清单副本及按真实 output_contract 填写的结果。使用相对输出路径。 |

## 复核与重跑

1. 看 work/last.json 中的 round。按 [初稿说明](references/planner.md) 对照原文与 [计划字段](references/plan.md)。需要改内容或版式时编辑 work/plan.json，在原命令末尾增加 `--plan work/plan.json` 重建。模板或原稿选择有误时，可在初次命令加 `--template 路径 --source 路径`。手工计划中的文件路径相对其所在目录。
2. 默认启用受限重排，改计划中的 auto_repair 或 locked 可关闭。不要直接改受管理的输出。仅重做导出用 `--resume`，可附 `--powerpoint`、`--pdf 路径` 或 `--renderer-args 路径` 之一。导出子进程超时默认 120 秒，`--budget` 默认给扫描、编译和导出合计 540 秒，给人工复核与写盘另留时间。
3. 阅读 review.md，逐页复核原件和预览。复制 **此次** work/轮次名/review-template.json 到 work/decisions.json，保留原 review_key。对照检查 ID 在 confirm 中填写确实核实的观察，未核的留空。values 只填能由真实材料证明的自定义结果。例（仅示意，键值需替换）如下。

```json
{
  "review_key": "从本轮模板复制",
  "confirm": {
    "task.1": "在第 2 页的原生图表和内嵌工作簿核对了两组读数。",
    "science": "原文第 2 节仅有一次记录。页面和备注均保留该限制。",
    "visual": "逐页检查本轮两张预览，图例、零基线和两组数值可见。"
  },
  "values": {"summary": "两台计数器各测一次，尚不能判断重复性。"}
}
```

```sh
python -B scripts/run.py --input ./in --work ./work --output ./out --finalize --decisions ./work/decisions.json
python -B scripts/finish.py ./in/case.json ./out
```

4. finalize 沿用本轮文件和已验证的来源，不重新渲染。版本不符的复核记录无效。检查清单区分 pass（自动通过）、confirmed（有复核说明）、review（待核）和 fail（实际失败）。确认不会消除 fail。若更新计划或渲染，使用新模板重新核对。完整结果看 audit.delivery_status、result.json 和 contract_issues。finish 是独立的只读预检，部分结果也可能通过字段检查。
5. 需要额外产物时仅把确实做出的文件计入交付；不支持的格式或命名、复杂公式、动画、语义判断或不明确的合同要明确说明。不存在的结果不能靠自定义字段替代。正常写出 PPTX 的 run 可返回 0，缺稿或执行失败返回非零，均需查部分结果与日志。

正式案例由平台提供。运行输出与源材料分开保存，勿将演示稿、论文、字体、缓存或测试目录混入技能目录。
