# 结果契约与预检

使用本轮 case.json 中的原始 `output_contract`。保留 `case_id` 的值和类型。先让计划、审计和导出对应同一版 PPT，再收口。命令按评测目录示意，其他环境替换路径。

```sh
S=/skills/weekly-skill/scripts
W=/app/work
O=/app/output
C=/input/case.json
python -B "$S/finish.py" "$C" "$O" --task /input/task.md --prepare
# 按检查清单完成计划、生成、审计、导出
python -B "$S/finish.py" "$C" "$O" --task /input/task.md --write
python -B "$S/finish.py" "$C" "$O" --task /input/task.md --check
```

- `--prepare` 先写 requirements.json 供规划核对。每次都传同一个 task.md，避免检查时选到另一份任务说明。
- `--write` 根据实际记录写出 result.json、requirements.json、review.md 和 preflight.json。已有手写结果会先备份。省略模式时，缺结果或上次自动生成的结果未变则写入，已有手写或人工改动的结果默认只读。要沿用自定义答案和人工复核，重写时重新传入相应文件。
- `--check` 只读核验。先处理 errors，再逐项看 review 和未核实项。即使命令返回零，也要读交付状态和待复核清单。技术检查无法证明结论、版面、播放或编辑体验正确。

## 识别字段

支持直接字段表、字段名或描述符数组、`fields`、`required_fields`、`required_keys`、`required_files` 配合 `required`、嵌套对象、数组及常见 JSON Schema 字段。下例只展示结构。

```json
{
  "required_files": {"research_deck": "talk.pptx", "map_file": "mapping.json"},
  "required": ["research_deck", "pages", "figures", "assessment", "status"],
  "pages": {"type": "array", "items": {"page_number": "integer", "claim": "string"}},
  "figures": {"type": "array", "items": {"type": "path"}, "value": ["page1.png", "page2.png"]},
  "assessment": {"type": "object", "value": {"basis": "string"}},
  "status": {"type": "string", "enum": ["completed", "partial"]}
}
```

- `required_files` 检查文件本身。同名字段还出现在字段表中时，映射实际文件名。上例要交 mapping.json，但无须增加 map_file 这个结果键。也可以用 `{"type":"path","required":true,"value":"talk.pptx"}` 描述某个字段。
- 直接字段表和 `fields` 默认要求列出的字段，可用 `required: false` 标注可选项。显式必填列表限定必填范围。对象的 `properties` 中未列为必填的字段可省略。禁止额外字段时，例外另记入检查报告。
- 路径相对输出目录。预检逐个检查路径、非空、可读性和常见格式，拒绝越界、绝对路径、重复 JSON 键和非有限数。来源记录中的 file、path、locator 用于回查输入，checks 中的检查状态不当成交付文件。来源真实性仍需逐页核实。
- 页数组按成稿顺序提取。状态、检查结论、页数和已有产物取自本轮记录。不得复制示例文字当成结论。未核实的必填项会触发部分完成或检查错误。按原合同制作缺失文件，禁止用空文件或无关副本凑数。

## 补充答案与人工复核

无法从成稿推断的自定义字段，在工作目录写一份 answers.json。按原字段名和层级直接提供经核实的值，例如上例需要 `{"assessment":{"basis":"填写本轮实际证据与定位"}}`。替换说明文字后再执行。数组传完整数组。不得用此文件改写 case_id、检查结果或完成状态。

读 preflight.json 的 review。逐条查看对应页、原文或原稿，记录真实依据。需要确认时，review.json 的结构为 `{"fingerprint":"本轮 preflight.json 的 fingerprint","confirm":{"待复核项的实际 ID":"页码、依据和判断"}}`。只能确认处于 review 的项目。失败项先修复并重跑受影响步骤。版本变化后重新核对。

```sh
python -B "$S/finish.py" "$C" "$O" --task /input/task.md --answers "$W/answers.json" --review "$W/review.json"
python -B "$S/finish.py" "$C" "$O" --task /input/task.md --check
```

`--answers` 和 `--review` 均隐含写入，按需省略。重复写入后再核查逐页图、文件摘要、页数时长、枚举、数组顺序和未解决项。脚本只识别常见契约结构。复杂条件、外部 Schema 引用、自由文本及科学语义要人工对照原文，不自动访问外部引用。

### 修复与导出记录

v4 在合同允许时补入 `template_trace` 和 `fixes` 两个文件路径。模板追踪与成稿摘要、逐页记录须匹配，修复记录须与成稿及有效计划摘要相符。修改前执行的渲染不得用作最终导出。修复退回、未核实内容和缺失产物需进入例外。检查通过只覆盖证据中列出的技术项。
