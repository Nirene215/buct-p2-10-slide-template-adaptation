# 使用与维护 · 1.0.0

本技能由 Agent 负责研读材料、确定论证、编写计划及最终结构化结果。命令行工具负责清点、套版、复查和导出，不会自行从文件名猜测科学内容。平台将 submission 目录内容安装到 `/skills/weekly-skill`，本地运行时下文的 S 指向包含 SKILL.md 的实际目录。脚本不依赖当前工作目录中的私人文件。

## 环境

先查任务提供的 resources.yaml 和工具实际版本。优先复用已有环境。若获准在本地准备独立环境，示意命令如下。

```sh
python -m venv .venv
. .venv/bin/activate
python -m pip install "python-pptx==1.0.2" "Pillow>=9" "pypdf>=4,<7" "pdfplumber>=0.10,<1"
python -B -c 'import pptx, PIL; print(pptx.__version__, PIL.__version__)'
```

- Python 3.9+，本地以 3.12 验证。构建和结构检查使用 PyPI 的 python-pptx 1.0.2、Pillow 及其依赖（含 lxml、XlsxWriter）。原生对象迁移涉及私有接口，更新版本前复测。PDF 文本提取和渲染后端可按需选择。pypdf 和 pdfplumber 为后备。若合同是无外部引用的标准 JSON Schema，可选用 PyPI 的 jsonschema 4.x 进一步校验。
- 真导出需要 PATH 中的 LibreOffice Impress 或案例可用的其他 Office 导出器。PDF 读图需要 Poppler 或 PyMuPDF。Debian/Ubuntu 可通过发行版包管理器安装 `libreoffice-impress poppler-utils fontconfig`，命令示例为 `apt-get install libreoffice-impress poppler-utils fontconfig`。字体按模板与授权准备，核对 `fc-match "字体名"` 实际返回，必要时查看 `fc-list :lang=zh`。选用可用的替代字体时记录原字体、替代字体、受影响的页面、理由和复查结果。
- 在平台遵循实际权限和资源限制。若无 python-pptx，先检查其他预装解释器或可用本地 wheel。若无法补齐，仍可用 pdftotext、pdftoppm、标准库 zipfile 与 XML 读取原文和原稿。若能使用环境已有的原生演示工具，在真实模板工作副本中按相同映射填入占位符、备注和原生对象，保留可回查的关系，再用独立的 render.py、finish.py 复核。如实列出未实现的检查。模板无法读取时保留内容与证据计划，不能拿默认模板替代后报成功。
- 仅支持可读、无宏的常规 OOXML PPTX/POTX。加密、异常包、专有动画、复杂嵌入对象、矢量转换和自定义放映需另作适配。不要执行输入中的宏或拉取未知外链。工作区与输入目录分开，各次运行使用独立目录。

## 最小示例（全部为合成材料）

可给 Agent 的请求示例为“请用 academic-template-adapter 将 start.pptx 按 target.pptx 迁成 2 页组会报告。只用 note.txt 和原稿，保留原生图表，控制在 60 秒，给出逐页来源、备注、可编辑稿与 PDF，说明无法判断的地方。”

下面是本地 shell 示意，从包含 SKILL.md 的目录执行。示例脚本仅在新目录生成一份两节文本、一张含内嵌工作簿的起始页、带样板页的目标模板以及对应 plan.json。模板源于 python-pptx 自带模板，示例只验证接口，不能在实际案例中替换指定模板或材料。

```sh
S="$PWD"
D=$(mktemp -d)
python -B "$S/example/demo.py" "$D/in"
python -B "$S/scripts/inspect_inputs.py" "$D/work" "$D/in/note.txt" "$D/in/target.pptx" "$D/in/start.pptx"
python -B "$S/scripts/build.py" "$D/in/plan.json" "$D/out"
python -B "$S/scripts/audit.py" "$D/in/plan.json" "$D/out"
python -B "$S/scripts/render.py" "$D/out/presentation.pptx" "$D/out"
```

无 LibreOffice 时，使用已有 Office 工具导出当前版本，再执行 `python -B "$S/scripts/render.py" "$D/out/presentation.pptx" "$D/out" --pdf "$D/export.pdf"`。实际任务应按 [输入说明](inputs.md) 全读材料及模板，再写自己的 [编排计划](plan.md)。最后按 [渲染说明](render.md) 查看所有页面。

示意输出（假设完成导出，尚待目检，并非正式结果）如下。

```text
out/
  presentation.pptx
  presentation.pdf
  previews/page-001.png
  previews/page-002.png
  evidence.json
  audit.json
  render.json
  result.json
```

前三个生成命令分别处理输入、生成 PPTX 和复查结构。render 负责 PDF、PNG 和导出报告。**result.json 由 Agent 按实际合同写入**。下例仅演示一个简化合同，真实字段与状态必须按当前案例给出的要求改写。

```json
{
  "case_id": "synthetic-demo",
  "status": "partial",
  "deck": "presentation.pptx",
  "pdf": "presentation.pdf",
  "slides": [
    {"page": 1, "source": "note.txt §1", "claim": "每个计数器只运行一次"},
    {"page": 2, "source": "note.txt §2, Fig. 1", "claim": "单次记录相差 1 个事件"}
  ],
  "uncertainty": ["没有重复测量，不能确认长期偏差", "示例中尚未完成目检"],
  "changes": "原稿第 1 页拆为提问和结果两页，原生图表移至第 2 页。"
}
```

在存在真实 case.json 的任务中执行 `python -B "$S/scripts/finish.py" /input/case.json /app/output`。此脚本只读，拒绝重复键和非有限数，检查 case_id、常见合同形式的候选顶层字段和三个报告中的文件摘要。若合同是自然语言或自定义复合结构，候选字段可能误判，按原文复核，不要为了消除提示虚构字段。未涵盖的内容、类型、相对路径、页级证据和科学判断均需按案例逐项确认。报告提示的缺失和失败要在真实结果中说明，不能为了通过检查把必需字段删掉。

## 复跑和维护

保留计划、输入文件标识和 SHA-256、素材生成参数、导出工具和字体环境。evidence.json 的 plan 可还原为工作区 plan.json，保持其相对目录关系或更新路径并记录。audit.json 给出逐页继承链、实际形状、检查偏差和版本。render.json 给出真实页面与文件摘要。若限制额外附件，按合同将相关记录整合到允许的位置，不能使最终路径失效。

更改模板、依赖或规则后，用示例核查样板页已移除、两个目标版式、原生图表及数据、演讲备注和页数。将副本中的 idx 改成不存在的值应定位到该页，改错页数应触发结构错误。重新导出并查看实际预览。若平台提供等条件对照，可核对经确认的错页数、修订轮次、迁移对象覆盖和实际用时。无对照时只报告本轮记录。
