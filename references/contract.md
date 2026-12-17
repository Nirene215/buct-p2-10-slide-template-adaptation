# 结果契约与独立复核

自动流程用 case.json 的原始 `output_contract` 选择字段。先把本次实际生成的文件放在输出目录，再从页级映射、检查结果和成稿补值。保留 `case_id` 原值和类型。输出路径相对结果目录，`input/` 下的来源定位用于核对原材料。

支持直接字段表、字段名数组、`required_fields`、`required_keys`、`fields`、`required_files` 配合 `required`、嵌套对象与数组及常见 JSON Schema 字段。以下为接口示例，不代表正式合同。

```json
{
  "required_files": ["talk.pptx", "mapping.json", "result.json"],
  "required": ["research_deck", "pages", "status"],
  "research_deck": {"type": "path", "value": "talk.pptx", "required": true},
  "pages": {"type": "array", "items": {"page_number": "integer", "claim": "string"}},
  "status": {"type": "string", "enum": ["completed", "partial"]}
}
```

- 描述符中的 path 指向已生成的文件。示例中 research_deck 的值是字符串 `talk.pptx`。数值和结论必须由真实材料支持，不从描述符示例复制。页数组按演示顺序投影。
- 无法推断的必需字段会留空并记录问题，不能据此宣称完成。按真实原文整理后，在复核文件的 `values` 中为自定义字段提供同名、同结构的值，重新收口。对未知文件内容先按实际要求生成并验证。不得用空文件或伪造路径消除报错。
- 独立运行 `python -B /skills/weekly-skill/scripts/finish.py /input/case.json /app/output`。先读 errors 再读 review。核对文件可读性、摘要、逐页预览和版本，逐项查看嵌套键、类型、枚举、缺文件、非有限数和绝对路径提示。校验器只读，退出 1 表示仍有错误。输出中缺失值和语义判断仍需对照原合同复核。
- 自定义自然语言、复杂条件模式和外部 Schema 引用需另查。可用环境中的 jsonschema 校验普通对象模式，不自动请求外部引用。文件结构有效不证明内容与来源相符，仍须审核完整论文和最终渲染。
