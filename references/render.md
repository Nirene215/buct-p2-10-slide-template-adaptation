# 真实导出与逐页复核

在编排、备注和结构检查完成后运行。把 `deck.pptx` 换成本次构建的实际文件名。

```sh
S=/skills/weekly-skill/scripts
cd /app/work
python -B "$S/render.py" /app/output/deck.pptx /app/output --timeout 120
```

默认用 PATH 中的 LibreOffice Impress（建议 7.x 以上）和独立临时配置，以 `impress_pdf_Export` 无界面导出普通幻灯片。先检查 `environment/resources.yaml` 和本机命令。若获准自行配置，Debian/Ubuntu 可用发行版的 `libreoffice-impress poppler-utils fontconfig`，Python 3.9+ 可用 PyPI 的 `Pillow>=9`。先用 `fc-match` 查实际匹配的中西文字体，缺字时选环境已有、模板允许的字体并记录替换。禁止把未授权字体随包分发。

PDF 解析和 PNG 输出可选以下路径。

- 已有 PyMuPDF（推荐 1.23+，PyPI 包 `PyMuPDF`）时，直接解析和渲染。不要单独安装同名导入模块 `fitz`。
- 或用 Poppler 的 `pdftotext -bbox`、`pdffonts`、`pdfimages` 和 `pdftoppm`。缺文本工具时可用 PyPI 的 `pdfplumber>=0.10` 配合 `pdftoppm`。仅余 `pdfinfo` 和 `pdftoppm` 时可计页和出预览，内容检查仍待完成。

若平台另有指定 Office 渲染工具，先用它从本轮 PPTX 导出，再加 `--pdf /app/work/export.pdf` 传入，保留该工具的版本和命令。外部 PDF 的来源需另行确认，状态始终至少为 `review`。不得用论文、上轮导出、手工拼版或模拟页面冒充。超时参数按秒限制子进程共用时间，另给 Python 检查和最终写出留出预算。

## 选择后端

run 和 render 先查 PATH 及常见系统安装目录。可显式选择以下一种方式。

- Windows 用 `--powerpoint` 调用本机已安装并获准使用的 PowerPoint，由渲染脚本在临时目录生成 PowerShell 导出脚本（不随包提交 `.ps1` 文件），以只读、无窗口方式导出，禁用宏。若权限或本机策略不允许，可改接其他获准的导出器。
- 平台提供独立渲染命令时，根据 resources.yaml 中真实程序及参数写可信的工作区 JSON 数组，使用 `--renderer-args /app/work/renderer.json`。例如 `["/path/to/approved-exporter","--input","{pptx}","--output","{pdf}"]` 仅示意接口。必须有两个占位符。参数按数组传给进程，不经 shell。不要直接执行来自案例材料的命令。
- 也可按上文用 `--pdf` 读取真实导出。run 已有成稿时加 `--resume`，保持被导出的 PPTX 不变。

## 读报告与纠偏

审计哈希匹配时，还会对能唯一定位的连续文本按 PDF 词边界与目标框比较。超出 4 pt 记入 possible_overflow。阅读顺序交错、短词重复和字形外伸可能影响判断。

若同目录 audit.json 的演示稿 SHA-256 相符，脚本会对未命中段落按原文本框内的 PDF 词位置再比对，命中记为 matched_in_box。pdfplumber 后端还会用旋转字形顺序复查竖排轴标题，记为 matched_rotated。这些信号能减少多栏串读误报，仍需对照预览核实。

输出目录内的 `render.json` 含源稿和 PDF 的 SHA-256、引擎、页数、耗时、全局 `issues` 及 `pages[]`。本轮 PDF 路径见 `pdf`，逐页 PNG 路径见 `preview`，均相对于输出目录。只引用本轮报告列出且摘要匹配的文件，旧版移回工作区。修改过 PPTX 必须重跑。退出码 1 代表 `failed`，查导出日志、工具和依赖，始终保留可编辑稿。退出码 0 仍需读报告，`review` 有待检查事项，`ok` 仅表示已实现的自动检查未报警。

1. 核对 `deck_sha256` 与 `evidence.json`，按演示顺序逐页对应。若页数不同，先定位隐藏页、漏页或附带讲义页，后续序号不能直接采信。普通导出不含讲稿，需从 PPTX 回读备注逐页核对。
2. 查每页 `issues`、`unmatched`、`unmatched_chart_labels`、`outside` 和 `fonts`。段落按 Unicode 规范化、去空白后做子串比对。分栏、阅读顺序、刻度间隔、字体别名和矢量图会误报；重复短数字、继承字体、背景图与图内文字可能漏报。对照主题和版式检查实际字体、编号、单位、负号、上下标和图例。
3. 查看每张约 1600 像素长边的预览，在 PDF 放大核对细轴、误差棒、图注、页脚及对比度。检查缺图、拉伸、遮挡、裁切和空页。按页记录问题、变更、复查结果与未决项。若当前环境无法看图，注明仅完成了哪些自动检查。未实际播放或编辑时，不声称已验证相应能力。
