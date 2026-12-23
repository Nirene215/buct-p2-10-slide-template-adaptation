# 真实导出与逐页复核

先完成结构审计和修订。使用本轮最终 PPTX 的实际文件名，导出到同一案例的专用结果目录。已有 audit.json 才能把 PDF 文字定位到当前 PPTX 的文本框。

```sh
S=/skills/weekly-skill/scripts
W=/app/work
O=/app/output
cd "$W"
python -B "$S/render.py" "$O/deck.pptx" "$O" --timeout 120
```

## 准备渲染工具

命令优先查找 PATH 中的 `soffice`，其次为 `libreoffice`。Windows 还会查常用的 LibreOffice 程序目录。每次执行都分配独立的临时用户配置和空导出目录。先取版本，再运行 `--headless --convert-to pdf:impress_pdf_Export`。退出成功但未生成本次 PDF 也算失败。超时参数限制全部外部子进程的累计时间，Python 检查和收尾还需额外时间。

先检查 `environment/resources.yaml` 和可执行文件。可用 `soffice --version` 或 `libreoffice --version` 确认安装情况。若获准自行配置，Debian/Ubuntu 可用发行版的 libreoffice-impress、poppler-utils 和 fontconfig。在导出环境中用 `fc-match "字体名"` 查实际匹配的中西文字体。缺字时按模板授权准备字体，复核替代字形和换行。不要把未授权字体随包分发。

- PyMuPDF 1.23+ 支持读取字体、按词取框并生成长边 1600 像素的逐页 PNG。安装包名为 PyMuPDF，避免安装同名导入模块 fitz。
- 也可以用 Poppler 的 pdftotext、pdffonts、pdfimages 和 pdftoppm。缺少文字工具时，pdfplumber 0.10+ 配合 pdftoppm 可完成文字定位和栅格化。仅余 pdfinfo 和 pdftoppm 时可以计页和生成预览，仍需补查正文和字体。
- pypdf 用于回读 PDF 生成器和字体资源，包括 CID 子字体和嵌套表单。Pillow 用于回读预览并检测整页纯色。依赖详见[使用说明](usage.md)。

若有其他 Office 工具，可另用该工具将本轮 PPTX 导出为真实 PDF，再执行以下命令。保留工具版本、导出设置、操作记录和源稿与 PDF 的 SHA-256。

```sh
python -B "$S/render.py" "$O/deck.pptx" "$O" --pdf "$W/export.pdf"
```

外部 PDF 的状态至少为 `review`。PDF 自报的生成器和版本可用于追查，不能证明它来自本次成稿。使用原始导出记录和页序复核。不可用论文、过期导出件或拼版图片冒充。

## 读取 render.json

| 范围 | 字段及判断方法 |
| --- | --- |
| 版本与配对 | engine、engine_version、version_source、pdf_producer 区分命令返回的版本和外部元数据。inspector 和 inspector_version 记录 PDF 解析器。deck_sha256 必须与 evidence.json、audit.json 同版。pdf_sha256 和各页 png_sha256 对应实际文件。 |
| 页面覆盖 | slides、page_count 和 page_count_match 核对总页数，逐页对照 page、slide_part、preview、pixels 和 rasterizer。普通 PDF 中没有备注，讲稿需从 PPTX 回读。 |
| 文字与图表 | word_count 与 text_sha256 对应按抽取次序、空格拼接的 PDF 词序列。unmatched_count、unmatched 和 unmatched_chart_labels 提示未找到的段落、图题或分类标签。双栏串读优先用框内词序复核，命中记为 matched_in_box。pdfplumber 另查旋转标签，命中记为 matched_rotated。 |
| 页面边界 | outside_count 统计越出页面超过 1 磅的词。outside 最多展示十个。纵横比变化、缺字、纯色页、图片数量偏少等见 issues。 |
| 文本框边界 | 只有匹配本版摘要、页序和画布的审计文件才启用。frame_checked 是能唯一定位到完整词组的段落数。frame_unmatched 是因断句、重复或未命中而未定位的段落数。frame_overflow 为 null 时未执行。列表中的 shape 给出对象 ID，excess_pt 按左、上、右、下记录越界磅数。左右容差 2 磅，上下取 3 磅和字号的 15% 中较大者。 |
| 字体 | explicit_run_fonts 为成稿显式字体。expected_fonts 补入审计中实际用到的主题字体。fonts 为抽取到的 PDF 字体。font_fallbacks 给出预期家族未命中的页和对象线索。别名、子集前缀、变体名称及同页其他对象使用相同字体都会影响判断，无法据此断定单字替换。 |
| 嵌入 | 逐页 font_embedding、embedding_source 给出字体资源、嵌入线索与检查来源。顶层 unembedded 和 unknown_pages 位于 font_embedding 中。记录子集前缀不能单独证明已嵌入，有字体流也不能保证每个字形可用。缺失或无法确认时检查源环境及授权，再重新导出。 |

## 纠偏和收尾

逐页看预览，放大核对负号、单位、上下标、误差棒、轴刻度、图号和图例。按[审计清单](guard.md)回查叠放、裁切、页脚和文本框偏差。表格、图片内文字、重复短数字、隐藏页和双栏顺序都需单独留意。每次改稿须重跑审计和导出，再用[结果契约](contract.md)记录确认依据或未决项。

- `failed` 返回 1。缺少导出器、PDF 头尾损坏、页数不等、PNG 未生成或源稿在检查期间变化时，保留成稿和错误记录，继续运行 finish 交付部分结果。只用本次报告中可核验的文件，旧文件不算本轮产物。
- `review` 返回 0。查看顶层和每页的 issues，逐项核实。
- `ok` 返回 0。仅表示已执行的自动检查没有报警。未实际查看、播放或修改的部分如实列出。

本机验收使用已有 PowerPoint 合成稿及其同版 PDF，经过 pdfplumber、pypdf 和 pdftoppm 重新检查。未运行真实 LibreOffice 和 PyMuPDF。本地命令替身只验证可执行文件发现、隔离参数、外部进程异常及已有 PDF 的交接。
