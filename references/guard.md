# 只读审计与修订

在包含 `SKILL.md` 的目录里运行下面的命令。把示意路径换成本轮[计划](plan.md)和输出目录。构建时已检查一次，第二条命令可独立重开成稿核验，刷新 `audit.json` 和 `template_trace.json`。审计不会写回模板、原稿、计划、PPTX 或 `evidence.json`。试改和重新审计见[修复流程](repair.md)。

```sh
python -B scripts/build.py /app/work/plan.json /app/output
python -B scripts/audit.py /app/work/plan.json /app/output
```

## 定位问题

1. 先比对 `deck_sha256`，读顶层及逐页的 `errors` 和 `review`。状态 `failed` 表示硬性校验失败，例如成稿摘要变化或真实母版链不符。状态 `review` 表示仍有复核项。即使状态为 `ok`，也要完成[实际导出和逐页目检](render.md)。
2. 查 `deviations[]`。每项的 `page` 从 1 开始，`shape` 是该页原生对象 ID，不是排列序号。页级或全稿问题允许相应值为空。`code` 给出类型，`evidence` 给出测量或对比，`suggestion` 给出调整方向。保留原有报告中的错误和提示，有些内容核验只在原字段中出现。
3. 用 `pages[].shapes[].id` 找到对象。`page` 指向该页的 `chain`，含实际版式、母版和主题的部件路径与摘要。`template_key` 指向 `templates` 里的目标配色、字体、装饰和样页。常用键为从 0 开始的母版号与版式号 `M:L`。实际版式路径异常时追加路径以防误用其他页的结果。核对 `ph`、`inherits_box`、`target_box` 和实际 `box`，区分占位符绑定和显式定位。
4. 读 `pages[].template_check` 查看母版图形是否可见、页脚和动态页码字段、保留区域、样页以及迁移记录。每个版式选占位符编号交集最多的一张样页作参考，并列取首张。样页本地标志和小图片只作为候选，普通示例素材可能误报。只有模板中存在页码占位符，不能证明该页必须启用页码。
5. 若出现 `audit_incomplete`、`shape_check_incomplete`、`page_check_incomplete` 或 `layout_audit_incomplete`，按证据中的范围与原因手动核对，记录未解决项。构建保存了文件也不代表这些检查成功。若未能核实要求，按案例合同写明例外与完成度。

## 处理常见偏差

| 类型 | 核验和修订 |
| --- | --- |
| `chain_mismatch`、`template_drift`、`hidden_master_graphics`、`sample_local_logo` | 对照目标模板的部件、主题、原始图像和显示设置。确认哪些标志必须保留，哪些仅属示例。不要把样页整张铺成背景。 |
| `check_transfer`、`unplanned_object` | 依据 `transfers` 回查原稿页码、对象 ID、名称和授权依据。遇到校徽、签名、装饰或来源不明对象，查明授权或从计划移除后重建。 |
| `cross_page_drift`、`sample_difference`、`field_gap`、`static_page_number` | 对照参考页核查标题、正文、图注和字段。核实中英文字体、字号范围、加粗、颜色、对齐、行段距、边距与位置。统一可比位置，保留有依据的封面例外，并在导出稿核对动态页码。 |
| `small_text`、`estimated_overflow`、`cell_overflow`、`overlap`、`reserved_overlap`、`out_of_bounds` | 对照 `fit.required_pt` 和 `available_pt`，按行列定位表格。精简冗词，次要解释移至备注，保留数据、单位、限定条件和引用。重分空间，或切换同主题适配版式。禁止持续缩字绕过下限。 |
| `aspect_drift`、`picture_distortion`、`picture_crop`、`low_resolution`、`screenshot_candidate` | 查看 `media` 的来源比例、可见比例、裁切量和有效 PPI。对照原图核实面板、刻度、误差棒、图例与单位。按原比例放置，换用更清晰的可用原件。核实正文、表格和图表是否仍可编辑。 |

更改经确认的计划条目，在新目录重建，再次审计和导出。逐页记录问题、变更、复核结果和有依据的例外。不要直接改报告或覆盖输入。

## 解释数值和范围

- `box` 为左、上、宽、高，单位英寸。图像 `crop_ltrb` 和文本 `margins_pt` 均按左、上、右、下排列，前者为比例，后者为磅。版面比较按同版式、角色和占位符编号分组，手动位置按同角色出现顺序分组。页脚与页码跨版式比对。位置差超过 0.04 英寸、两个轴向交叠均超过 0.025 英寸时提示。旋转、组合、透明叠放和特殊图形需要目检。
- 字号参考下限为标题 22、正文 16、图注和表格 12、图表 11、页脚和页码 9 磅。计划可按任务依据用顶层 `"min_pt": {"body": 18}` 指定角色下限。可在顶层或单页补充 `"reserved_boxes": [[0, 7, 10, 0.5]]`。原稿 `copy` 块可用布尔值 `authorized` 记录已核实的许可。此字段只记录判断，不能自行赋予权限。这些信息也用于约束候选修复。实际修复下限见[安全规则](repair.md)。
- `style` 按首段、占位符与母版一级样式估算，另记显式字号范围。表格的单元格容纳量按显式字号估计，合并格和缺字号的单元格需人工查看。可用 `fc-match` 时通过 Pillow 估算字体宽度，匹配不同字体时提示候选回退。缺少工具或字体时 `fit.metric` 为 `approximate`，按字符宽度近似。首段样式、缺字、字体别名、自动适应和多级列表可能导致误差，核对实际导出的字体及字形。
- 图片覆盖画布至少 84% 时提示检查整页截图，有效清晰度低于 120 PPI 时提示复核。迁移对象长宽比变化超过 1%、可见图片比例偏差超过 1.5% 时提示。位图仅计算裁切后有效像素，矢量对象和无法读取的图像应在导出稿放大检查。上述阈值用于筛查，任务明文要求优先。
