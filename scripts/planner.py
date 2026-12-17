"""Construct a reviewable, extractive first draft from an indexed input directory."""
import json
import math
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


ROLES = {
    "cover": ("封面", "Title", r"封面|\b(?:cover|title slide)\b"),
    "question": ("研究问题", "Research question", r"背景|研究目的|研究问题|目的|假设|\b(?:background|motivation|introduction|objective[s]?|research question|aims?)\b"),
    "methods": ("研究方法", "Methods", r"方法|实验设计|研究设计|材料与方法|技术路线|\b(?:methods?|methodology|design|procedure|protocol)\b"),
    "results": ("主要结果", "Results", r"结果|发现|数据分析|\b(?:results?|findings?|observations?)\b"),
    "limitations": ("研究局限", "Limitations", r"局限|限制|不确定性|不足|未重复|无法|不能推断|\b(?:limitations?|uncertainty|caveats?|no replicat\w*|cannot|not sufficient|insufficient)\b"),
    "conclusion": ("结论", "Conclusion", r"结论|小结|总结|展望|\b(?:conclusions?|summary|outlook|takeaways?)\b")
}
TEMPLATE = r"template|\.potx$|target|模[板版]|母[版板]|目标"
SOURCE = r"original|starting|start|initial|editable|source|old|draft|baseline|existing|原稿|起始|初稿|原始|旧稿|待改"
FILE = r"(?:/app/output/)?(?:[\w.\-]+/)*[\w.\-]+\.(?:pptx|pdf|json|png|md|txt|csv|tsv|xlsx|html)(?![a-z])"


def _json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def _walk(tree):
    if isinstance(tree, dict):
        for key, value in tree.items():
            if key in ("output_contract", "rubric", "scoring"):
                continue
            yield str(key).lower().replace("-", "_"), value
            yield from _walk(value)
    elif isinstance(tree, list):
        for v in tree:
            yield from _walk(v)


def _value(case, *keys):
    values = {}
    for k, v in _walk(case):
        if k in keys and v not in (None, "", [], {}):
            values.setdefault(k, v)
    return next((values[k] for k in keys if k in values), None)


def _match(pattern, text):
    found = re.search(pattern, text, re.I)
    return found.group(1).strip() if found else None


def _number(value):
    if isinstance(value, dict):
        value = next((value[k] for k in ("exact", "value", "max", "target") if k in value), "")
    if isinstance(value, list):
        return None
    hit = _match(r"(?<![-\d.])(\d{1,5}(?:\.\d+)?)", str(value))
    return float(hit) if hit else None


def _bool(value):
    return str(value).strip().lower() not in ("0", "false", "no", "否", "无", "不需要")


def _chinese_number(raw):
    digits = "零一二三四五六七八九"
    raw = raw.replace("两", "二")
    if "十" in raw:
        left, _, right = raw.partition("十")
        if len(left) <= 1 and len(right) <= 1:
            return (digits.index(left) if left else 1)*10 + (digits.index(right) if right else 0)
    return digits.index(raw) if len(raw) == 1 else None


def _role(text):
    return next((k for k, v in ROLES.items() if re.search(v[2], text, re.I)), None)


def _tags(text):
    return [k for k, v in ROLES.items() if re.search(v[2], text, re.I)]


def extract_requirements(case, task):
    """Prefer explicit structured input. Keep prose constraints for independent review."""
    embedded = [v for k, v in _walk(case) if k in ("task", "instructions", "task_description",
                "user_request", "requirements", "constraints", "prompt") and isinstance(v, str)]
    text = "\n".join([task] + embedded).replace("**", "")
    fixed = _value(case, "slide_count", "num_slides", "target_slides", "n_slides", "page_count", "number_of_slides",
                   "required_slide_count", "slides_count", "slides", "max_slides")
    count = _number(fixed) or _number(_match(
        r"(?<![\d第])(\d{1,3})\s*[- ]?\s*(?:slides?\b|张幻灯片|页(?:幻灯片|PPT)?|张PPT)", text))
    if not count:
        count = _number(_match(r"(?:页数|幻灯片数量|slide count|slides)\s*[：:=]\s*(\d+)", text))
    if not count:
        value = _match(r"(?<!第)([一二两三四五六七八九十]{1,3})\s*(?:页|张幻灯片)", text)
        count = _chinese_number(value) if value else None
    seconds = _number(_value(case, "duration_seconds", "total_seconds", "time_seconds", "max_seconds",
                             "time_limit_seconds", "talk_seconds", "time_budget_seconds"))
    minutes = _number(_value(case, "duration_minutes", "time_minutes", "talk_minutes",
                             "time_limit_minutes", "max_minutes", "duration_min"))
    timing = str(_value(case, "duration", "time_limit", "talk_time", "time_budget") or "") + "\n" + text
    if not seconds and not minutes:
        minutes = _number(_match(r"(\d+(?:\.\d+)?)\s*[- ]?\s*(?:分钟|min(?:ute)?s?\b)", timing))
        if not minutes:
            value = _match(r"([一二两三四五六七八九十]{1,3})\s*分钟", timing)
            minutes = _chinese_number(value) if value else None
        seconds = _number(_match(r"(\d+)\s*[- ]?\s*(?:秒|sec(?:ond)?s?\b)", timing)) if not minutes else None
        compound = re.search(r"(\d+)\s*(?:分(?:钟)?|min(?:ute)?s?)\s*(\d+)\s*(?:秒|s(?:ec(?:ond)?s?)?\b)", timing, re.I)
        if compound:
            seconds = 60 * int(compound[1]) + int(compound[2])
    duration = int(seconds or (minutes or 0)*60) or None
    audience = _value(case, "target_audience", "audience", "listeners") or _match(
        r"(?:受众|听众|面向|audience)\s*[:：]?\s*([^,，;；。\n.]{1,90})", text)
    language = str(_value(case, "output_language", "presentation_language", "slide_language",
                          "language", "lang") or text)
    lang = _match(r"(\bzh(?:[-_]cn)?\b|\ben(?:[-_]us)?\b|中文|汉语|英文|英语|chinese|english)", language)
    lang = ("zh" if re.search(r"zh|中文|汉语|chinese", lang, re.I) else "en") if lang else None
    tpl = _value(case, "template_required", "require_template")
    start = _value(case, "source_required", "starting_deck_required", "require_starting_deck")
    no_tpl = re.search(r"无(?:需|指定|目标)?模板|不(?:指定|需要?|使用)模板|自行设计|no template|without (?:a )?template|from scratch|pure creation|自由模板", text, re.I)
    adapt = re.search(r"起始稿|原稿|旧稿|原始演示|保留原有|改版|原有[ ]*PPT|\b(?:starting|source|original|existing|initial) (?:slides|presentation|deck|pptx)|\b(?:adapt|edit|migrate)\s+(?:the |an? )?(?:deck|slides|presentation|pptx)\b", text, re.I)
    no_start = re.search(r"无(?:需)?(?:原稿|起始稿)|without (?:a )?(?:starting|source) deck|from scratch|no starting deck", text, re.I)
    roles = _value(case, "required_roles", "required_sections", "required_slide_types", "must_include", "slide_order") or []
    required = _tags(str(roles).replace("_", " "))
    order = _value(case, "slide_order", "fixed_slide_order", "required_order")
    if not isinstance(order, list):
        order = []
    ordered = [_role(str(s).replace("_", " ")) for s in order]
    constraints, filenames = [], []
    patterns = {
        "protected": r"禁止|禁改|不得|保留|不变|不改|原样|不要|preserve|unchanged|must not|do not|keep|retain|locked",
        "order": r"页序|第.{1,3}页|顺序|slide\s*#?\d|order|sequence",
        "exception": r"例外|除非|允许|可以|if unavailable|exception|unless|may\b",
        "evidence": r"图表|引用|坐标轴|单位|样本|精度|小数|证据|chart|axis|axes|units?|sample|decimals?|precision|evidence|fig(?:ure)?\.?\s*\d",
        "style": r"字号|字体|占位符|母版|版式|页码|页脚|标志|logo|footer|font|master|placeholder|margin",
        "inclusion": r"必含|必须|包含|包括|应有|需含|must|require|include|cover\s+slide",
    }
    for k, v in _walk(case):
        if k in ("constraints", "requirements", "must_preserve", "required_elements", "protected",
                 "fixed_order", "forbidden", "exceptions") and isinstance(v, (list, dict)):
            for item in (v if isinstance(v, list) else [f"{a}: {b}" for a, b in v.items()]):
                text += "\n" + str(item)
    output_pat = r"交付|导出|输出|保存为|另存|生成|命名为|文件名|deliver|submit|output|save as|export|write to|named"
    output_section = False
    for raw in text.splitlines():
        line = raw.strip(" \t*-#")
        if not line:
            continue
        if raw.lstrip().startswith("#") or re.match(r"^(?:inputs?|输入|materials?|材料)\b", line, re.I):
            output_section = False
        if re.search(output_pat, line, re.I):
            output_section = bool(re.search(r"[：:]$|^(?:outputs?|deliverables?|交付物|输出文件)$",line,re.I))
            line_tail = re.split(output_pat, line, maxsplit=1, flags=re.I)[-1]
            # Preserve subdirectories after absolute /app/output prefixes.
            if "/app/output/" in line:
                line_tail = line.replace("/app/output/", " ")
            filenames.extend(re.findall(FILE, line_tail, re.I))
        elif output_section:
            filenames.extend(re.findall(FILE, line, re.I))
    clauses = re.split(r"[\n；;。]+|(?<=\.)\s+(?=[A-Z])", text)
    for line in dict.fromkeys(x.strip(" \t*-#") for x in clauses if x.strip()):
        if re.search(r"必含|必须包括|包含|包括|应有|需含|include|must have|required (?:sections|slides)|依次", line, re.I):
            required.extend(_tags(line))
        kind = next((k for k, pat in patterns.items() if re.search(pat, line, re.I)), None)
        if kind:
            constraints.append(dict(kind=kind, text=line))
    return dict(slide_count=int(count) if count else None, duration_seconds=duration,
                audience=str(audience) if audience else None, language=lang,
                template_required=_bool(tpl) if tpl is not None else not no_tpl,
                source_required=_bool(start) if start is not None else bool(adapt and not no_start),
                required_files=list(dict.fromkeys(f.removeprefix("/app/output/") for f in filenames)),
                required_roles=list(dict.fromkeys(required)), role_order=ordered,
                constraints=constraints)


def _reference(case, keys):
    hint = _value(case, *keys)
    if isinstance(hint, dict):
        hint = hint.get("path") or hint.get("file") or hint.get("filename")
    if isinstance(hint, str) and hint.lower().endswith((".pptx", ".potx")):
        return hint
    for _, row in _walk(case):
        if isinstance(row, dict):
            role = str(row.get("role", row.get("kind", ""))).lower()
            path = row.get("path", row.get("file"))
            if role in keys and isinstance(path, str) and path.lower().endswith((".pptx", ".potx")):
                return path
    return None


def _decks(case, task, files, root, req, template, source, issues):
    candidates = [p for p in files if p.suffix.lower() in (".pptx", ".potx")]
    template = template or _reference(case, ("template", "target_template", "template_path",
                        "template_file", "template_pptx", "target_deck", "target_pptx"))
    source = source or _reference(case, ("source_deck", "source", "start", "starting_deck",
                         "starting_pptx", "input_pptx", "source_pptx", "original_deck", "draft"))
    if template:
        req["template_required"] = True
    if source:
        req["source_required"] = True

    def find(hint, tag, pattern):
        if hint:
            ref = (root / hint).resolve()
            if ref in candidates:
                return ref
            by_name = [p for p in candidates if p.name.casefold() == ref.name.casefold()]
            if len(by_name) == 1 and not Path(hint).is_absolute() and Path(hint).parent == Path("."):
                return by_name[0]
            issues.append(f"Missing or unindexed {tag}: {ref.name}")
            return None
        matched = [p for p in candidates if re.search(pattern, p.name, re.I)]
        if len(matched) == 1:
            return matched[0]
        if len(matched) > 1:
            issues.append(f"Ambiguous {tag}; specify a file")
        return None

    t = find(template, "template", TEMPLATE)
    s = find(source, "source deck", SOURCE)
    if t is not None and t == s and not (template and source):
        if source:
            t = None
        else:
            s = None
    remaining = [p for p in candidates if p not in (t, s)]
    if len(remaining) == 1:
        if not t and not template and req["template_required"] and (s or not req["source_required"]):
            t = remaining[0]
        elif not s and not source and (t or not req["template_required"]):
            s = remaining[0]
    return t, s


def _segments(path, entry, scan):
    """Yield indexed text, page, location. No OCR guesses or inferred values."""
    kind = path.suffix.lower()
    if kind == ".pdf":
        text = (scan / entry["dir"] / entry["text"]).read_text("utf-8")
        sections = re.split(r"^===== PDF p\.(\d+) =====\s*$", text, flags=re.M)
        for n, page in zip(sections[1::2], sections[2::2]):
            for para in re.split(r"\n\s*\n", page):
                yield " ".join(para.split()), int(n), f"PDF p.{n}"
    elif kind == ".docx":
        with zipfile.ZipFile(path) as z:
            doc = ET.fromstring(z.read("word/document.xml"))
            for n, para in enumerate(doc.findall(".//{*}p"), 1):
                yield "".join(node.text or "" for node in para.iterfind(".//{*}t")), None, f"¶{n}"
    elif kind in (".txt", ".md", ".csv", ".tsv"):
        for n, line in enumerate(path.read_text("utf-8-sig").splitlines(), 1):
            yield line.strip(" #*\t"), None, f"L{n}"


def _extract(files, scan, issues):
    records, seen = [], set()
    for path, row in files.items():
        if path.suffix.lower() not in (".txt", ".md", ".csv", ".tsv", ".pdf", ".docx"):
            continue
        if path.name.lower() in ("task.md", "task.txt", "readme.md", "requirements.txt", "instructions.md"):
            continue
        section = None
        current = len(records)
        try:
            for raw, page, tag in _segments(path, row, scan):
                if not raw or len(raw) < 2 or "\ufffd" in raw or "\x00" in raw:
                    continue
                if re.match(r"^(?:\d+\.?\s*)?(?:references|bibliography|参考文献)\s*$", raw, re.I):
                    break
                parts = re.split(r"(?<=[。！？])|(?<=[.?!])\s+(?=[A-Z\u4e00-\u9fff])", raw)
                for text in parts:
                    text = text.strip()
                    if not text or text in seen or len(text) < 2 or not re.search(r"[^\W\d_]", text):
                        continue
                    heading = _role(text[:35])
                    if not heading and text.endswith(("?", "？")):
                        heading = "question"
                    if not heading and re.search(r"^(?:fig(?:ure)?\.?|table|图|表)\s*[A-Z\d]",text,re.I):
                        heading = "results"
                    if heading and len(text) < 55:
                        section = heading
                        if re.fullmatch(r"[\d.\s]*(" + ROLES[heading][2] + r")\s*[:：]?", text, re.I):
                            continue
                    if len(text) > 430 or text.startswith(("http", "doi:")):
                        continue
                    seen.add(text)
                    source = dict(file=str(path), locator=tag, evidence=text)
                    if path.suffix.lower() in (".md", ".txt", ".pdf"):
                        source["quote"] = text[:120]
                    if page:
                        source["pdf_page"] = page
                    records.append((heading or section or _role(text), text, source))
        except (OSError, KeyError, ValueError, ET.ParseError, zipfile.BadZipFile) as exc:
            issues.append(f"Cannot extract {path.name}: {type(exc).__name__}")
        if current == len(records):
            issues.append(f"No usable draft excerpts in {path.name}; inspect full material")
    return records


def _series(chart):
    """Only reconstruct pairs from the same cached point index, never across gaps."""
    for series in chart.get("series", []):
        cats = series.get("cat", {}).get("cache")
        vals = series.get("val", {}).get("cache")
        if not isinstance(cats, dict) or not isinstance(vals, dict):
            continue
        tx = series.get("tx", {})
        names = tx.get("cache")
        name = tx.get("literal") or (names.get("0") if isinstance(names, dict) else "") or ""
        pairs = [[cat, vals[i]] for i, cat in cats.items() if cat and vals.get(i)]
        if pairs:
            yield [name, pairs]


def _findings(group, records, issues):
    """Find literal category/value pairs and a nearby limitation without inferring trends."""
    sources, lines, notes, caveats = [], [], [], []
    for old in group:
        for name, pairs in old["series"]:
            if len(pairs) > 20:
                continue
            summary = (name + " — " if name else "") + ", ".join(f"{k} = {v}" for k, v in pairs)
            if len(summary) < 160:
                notes.append(summary)
            if len(pairs) < 2:
                continue
            matches, conflicts = [], []
            patterns = [(re.compile(r"(?<![a-zA-Z0-9])" + re.escape(label) +
                         r"\s*(?:[=:：]|为|是|was|had|recorded|measured)?\s*([+\-−]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?)(?![\d%％]|\.\d)"), value)
                        for label, value in pairs]
            for i, (_, excerpt, _) in enumerate(records):
                found = [(pat.search(excerpt), v) for pat, v in patterns]
                exact = sum(bool(m and m[1].replace("−", "-") == v) for m, v in found)
                if exact >= 2 and exact == sum(m is not None for m, _ in found):
                    matches.append(i)
                elif exact and sum(m is not None for m, _ in found) > exact:
                    conflicts.append(i)
            if conflicts:
                issues.append(f"Source {old['page']}: potential mismatch between cached values and material")
            if len(matches) == 1 and not conflicts:
                i = matches[0]
                _, excerpt, link = records[i]
                sources.append(link)
                if len(excerpt) < 160:
                    lines.append(excerpt)
                else:
                    notes.append(excerpt)
                for section, text, src in records[i+1:i+3]:
                    if src["file"] != link["file"] or src["locator"] != link["locator"]:
                        break
                    if section == "limitations" and _role(text) == "limitations":
                        sources.append(src)
                        caveats.append(text)
                        if len(text) < 86:
                            lines.append(text)
                        break
            elif not conflicts and len(summary) < 120:
                lines.append(summary)
    return sources, list(dict.fromkeys(lines)), list(dict.fromkeys(notes)), list(dict.fromkeys(caveats))


def _material(slides, path, issues):
    """Capture origin ids, original notes, visible text and native visual objects."""
    results = []
    if not slides:
        return results
    for row in slides:
        n = row["page"]
        item = dict(page=n, title="", lines=[], media=[], notes=row.get("notes") or "", sources=[], series=[])
        if row.get("hidden") or row.get("error"):
            issues.append(f"Inspect hidden or unreadable source slide {n}")
        for obj in row.get("shapes", []):
            ph = obj.get("ph", "")
            if ph in ("FOOTER", "HEADER", "DATE", "SLIDE_NUMBER"):
                continue
            kind = ("chart" if obj.get("chart") else "table" if obj.get("table") else
                    "image" if obj.get("images") and obj["type"] in ("PICTURE", "PLACEHOLDER") else None)
            text = obj.get("text", "").strip()
            if obj.get("error") or obj.get("children") or any(i.get("external") for i in obj.get("images", [])):
                issues.append(f"Inspect unsupported source object {n}/{obj.get('id')}")
                continue
            if kind:
                media = dict(copy=[n, obj["id"]], role=kind)
                if kind == "chart":
                    item["series"].extend(_series(obj["chart"]))
                if obj.get("alt"):
                    media["alt"] = obj["alt"]
                item["media"].append(media)
            elif text:
                if ph in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE") and not item["title"]:
                    item["title"] = text
                else:
                    item["lines"].extend(t.strip() for t in text.splitlines() if t.strip())
            else:
                if obj.get("type") not in ("PLACEHOLDER", "LINE"):
                    issues.append(f"Review excluded decoration or special object {n}/{obj.get('id')}")
                continue
            src = dict(file=str(path), locator=f"slide {n} #{obj['id']}",
                       evidence=text or obj.get("alt") or obj.get("name") or kind)
            if kind == "chart":
                src["chart_series"] = list(_series(obj["chart"]))
            item["sources"].append(src)
        if item["notes"]:
            item["sources"].append(dict(file=str(path), locator=f"slide {n} notes",
                                        evidence=item["notes"][:180]))
        if not item["title"] and item["lines"] and len(item["lines"][0]) <= 75:
            item["title"] = item["lines"].pop(0)
        if not item["sources"]:
            issues.append(f"Source slide {n} contains no supported content")
        results.append(item)
    return results


def _area(o):
    b = o.get("box")
    if not b or len(b) != 4 or None in b or min(b[2:]) <= 0:
        return 0
    return b[2]*b[3]


def _slots(row, kinds):
    return [s for s in row["shapes"] if s.get("ph") in kinds and _area(s)]


def _fit(layouts, size, role, title, lines, media, issues, n):
    cover = role == "cover" and not media
    texts = {"OBJECT", "BODY", "SUBTITLE", "VERTICAL_BODY", "VERTICAL_OBJECT"}
    kinds = {"image": {"PICTURE", "BITMAP", "OBJECT"}, "chart": {"CHART", "OBJECT"},
             "table": {"TABLE", "OBJECT"}}
    desired = [m["role"] for m in media] + (["text"] if lines else [])

    def solve(layout):
        t = _slots(layout, {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"})
        score = 60 if t else 0
        if t and t[0]["box"][2] < .55 * size[0]:
            score -= 18
        if cover and _slots(layout, {"CENTER_TITLE"}):
            score += 50
        if not cover and _slots(layout, {"CENTER_TITLE"}):
            score -= 10
        available = _slots(layout, texts | {"PICTURE", "BITMAP", "CHART", "TABLE"})
        picked = []
        for kind in desired:
            possible = [s for s in available if s["ph"] in (texts if kind == "text" else kinds[kind])]
            if not possible:
                break
            ph = max(possible, key=lambda s: _area(s) + (1 if s["ph"] != "OBJECT" else 0))
            available.remove(ph)
            picked.append(ph)
        score += 70 * len(picked) - len(available)*3 + sum(_area(s) for s in picked)
        if not cover and any(s["ph"] == "SUBTITLE" for s in picked):
            score -= 30
        return score, layout, t, picked

    _, layout, t, picked = max((solve(l) for l in layouts), key=lambda x: x[0])
    w, h = size
    if t:
        target = {"ph": t[0]["idx"]}
    else:
        target = {"box": [w*.06, h*.04, w*.88, h*.13]}
        issues.append(f"Slide {n}: no title placeholder, check fallback bounds")
    blocks = list(media)
    if lines:
        blocks.append({"text": lines, "role": "body"})
    if len(picked) == len(desired):
        for obj, slot in zip(blocks, picked):
            obj["ph"] = slot["idx"]
    elif blocks:
        # Split the largest real slot; consume each placeholder id only once.
        slots = _slots(layout, texts | {"PICTURE", "BITMAP", "TABLE", "CHART"})
        slot = max(slots, key=_area) if slots else None
        cols = min(2, len(blocks))
        rows = math.ceil(len(blocks) / cols)
        consumed = False
        for j, (obj, kind) in enumerate(zip(blocks, desired)):
            cols_here = min(cols, len(blocks) - (j//cols)*cols)
            x, y = (j % cols)/cols_here, (j//cols)/rows
            width, height = 1/cols_here - (.025 if cols_here > 1 else 0), 1/rows - (.025 if rows > 1 else 0)
            if slot:
                bind = not consumed and slot["ph"] in (texts if kind == "text" else kinds[kind])
                obj["ph" if bind else "anchor"] = slot["idx"]
                obj["fraction"] = [x, y, width, height]
                consumed |= bind
            else:
                obj["box"] = [w*(.06+x*.88), h*(.22+y*.67), w*.88*width, h*.67*height]
        if not slot:
            issues.append(f"Slide {n}: fallback content area, check master decorations")
    return layout, dict(target, text=title), blocks


def _role_sequence(count, required):
    order = list(ROLES)
    core = {1: ["results"], 2: ["cover", "results"], 3: ["cover", "results", "conclusion"],
            4: ["cover", "methods", "results", "conclusion"],
            5: ["cover", "question", "methods", "results", "conclusion"]}
    items = list(dict.fromkeys(required + core.get(count, order)))[:count]
    items.sort(key=order.index)
    while len(items) < count:
        items.insert(items.index("results") if "results" in items else -1, "results")
    return items


def _select(records, role, used, context, take):
    # Use lexical overlap as a retrieval hint only. Every attached excerpt is literal.
    terms = lambda s: set(re.findall(r"[a-z]{4,}|\d+(?:\.\d+)?|[\u4e00-\u9fff]{2}", s.lower()))
    tokens = terms(context)
    choices = []
    for i, (section, text, _) in enumerate(records):
        if i in used:
            continue
        hits = len(tokens & terms(text))
        if context and not hits and section != role:
            continue
        score = (6 if section == role else 0) + min(7, hits)
        if role == "cover":
            if i == 0:
                score += 10
            if section == "question" and text.endswith(("?", "？")) and i < 4:
                score += 16
        if section and section != role:
            score -= 4
        if len(text) > 210:
            score -= 3
        choices.append((score, -i))
    selected = []
    for _, neg in sorted(choices, reverse=True)[:take]:
        i = -neg
        used.add(i)
        selected.append(records[i])
    return selected


def _pages(data, origin, records, req, count, task, issues):
    layouts = [l for m in data["masters"] for l in m["layouts"]]
    if not layouts:
        issues.append("Template has no usable layouts")
        return []
    zh = req["language"] == "zh" or (not req["language"] and bool(re.search(r"[\u4e00-\u9fff]", task)))
    roles = _role_sequence(count, req["required_roles"])
    if len(req["role_order"]) == count:
        roles = [specified or fallback for specified, fallback in zip(req["role_order"], roles)]
    groups = [[] for _ in range(count)]
    for j, old in enumerate(origin):
        if len(origin) >= count:
            dest = j * count // len(origin)
        elif len(origin) == 1 and old["media"] and "results" in roles:
            dest = roles.index("results")
        elif j == 0 and _role(old["title"]) is None:
            dest = 0
        else:
            dest = round(j * (count-1) / max(1, len(origin)-1))
        groups[dest].append(old)
    pages, used = [], set()
    for i, (role, group) in enumerate(zip(roles, groups)):
        lines, media, sources, notes, uncertainty = [], [], [], [], []
        title = ""
        for old in group:
            if not title:
                title = old["title"]
            elif old["title"]:
                lines.append(old["title"])
            lines.extend(old["lines"])
            media.extend(old["media"])
            sources.extend(old["sources"])
            if old["notes"]:
                notes.append(old["notes"])
        if group:
            role = _role(title) or ("results" if media and role == "cover" else role)
        context = " ".join([title] + lines)
        findings, detail, chart_notes, limits = _findings(group, records, issues)
        sources.extend(findings)
        if not lines and detail:
            lines.extend(detail[:2])
        if not notes and chart_notes:
            notes.extend(chart_notes)
        if limits:
            uncertainty.extend(limits)
            if not any(s["notes"] for s in group):
                notes.extend(limits)
        remaining = sum(not others for others in groups[i+1:])
        take = min(0 if findings else 1 if group else 2,
                   max(int(not sources), len(records) - len(used) - remaining))
        chosen = _select(records, role, used, context, take)
        for section, excerpt, evidence in chosen:
            sources.append(evidence)
            if group:
                uncertainty.append("核对原稿与候选原文的关联" if zh else "Verify proposed link to the paper")
                if not any(s["notes"] for s in group) and excerpt not in lines:
                    notes.append(("原文候选摘录：" if zh else "Candidate source excerpt — ") + excerpt)
                continue
            if section and section != role and role != "cover":
                role = section if not lines else role
            if role == "cover" and not title and len(excerpt) <= (34 if zh else 78):
                title = excerpt
            else:
                lines.append(excerpt)
        if not sources:
            issues.append(f"No independent source material for requested page {i+1}; complete in plan")
            continue
        display_role = ROLES[role][0 if zh else 1]
        claim = (title if role == "cover" else None) or next((x for x in lines if x), None) or title or sources[0]["evidence"]
        if not title:
            title = display_role
        if not notes:
            notes.append("\n".join(lines) or claim)
            if role == "cover" and not group and chosen:
                first = chosen[0][2]
                for j, (_, excerpt, link) in enumerate(records):
                    if j not in used and link["file"] == first["file"] and link["locator"] == first["locator"]:
                        notes.append(excerpt)
                        sources.append(link)
                        break
        if len(lines) > 1 and not group:
            # Do not silently change the text of an existing deck or truncate a finding.
            while len(lines) > 1 and sum(len(x) for x in lines) > (140 if zh else 350):
                lines.pop()
        layout, head, blocks = _fit(layouts, data["size_inches"], role, title, lines, media, issues, i+1)
        page = dict(role=role, layout=layout["layout"], title=head, blocks=blocks, claim=claim,
                    notes="\n".join(notes), sources=sources, from_slides=[s["page"] for s in group],
                    changes=("Reflowed source objects in destination layout" if group else
                             "New page based on indexed excerpts"),
                    uncertainty=list(dict.fromkeys(uncertainty)))
        if _slots(layout, {"SLIDE_NUMBER"}) and role != "cover":
            sample_numbers = any(o.get("ph") == "SLIDE_NUMBER" for s in data["slides"] for o in s.get("shapes", []))
            if (sample_numbers or re.search(r"页码|slide numbers?|page numbers?", task, re.I)) and not re.search(
                    r"(?:不加|不显示|不保留|禁止|省略|删除).{0,3}页码|no (?:page|slide) numbers?", task, re.I):
                page["number"] = True
        if role != "cover" and re.search(r"页脚|footer", task, re.I) and not re.search(
                r"(?:不加|不显示|不保留|禁止|省略|删除).{0,3}页脚|no footer", task, re.I):
            footers = {o["text"].strip() for s in data["slides"] for o in s.get("shapes", [])
                       if o.get("ph") == "FOOTER" and o.get("text", "").strip()}
            explicit = _match(r"""(?:页脚|footer)\s*(?:为|设为|文字为|is|text)?\s*[:：]?\s*[“"‘']([^”"’'\n]+)[”"’']""", task)
            if _slots(layout, {"FOOTER"}) and (explicit or len(footers)==1):
                page["footer"] = explicit or next(iter(footers))
            else:
                issues.append(f"Slide {i+1}: verify requested footer against the template")
        pages.append(page)
    weights = [1 if page["role"] == "cover" else 3 if page["role"] == "results" else 2 for page in pages]
    total = sum(weights)
    budget = req["duration_seconds"] or 45 * len(pages)
    elapsed = parts = 0
    for page, weight in zip(pages, weights):
        parts += weight
        edge = round(budget * parts / total)
        page["seconds"] = edge - elapsed
        elapsed = edge
    return pages


def make_plan(case, task, input_dir, work, template=None, source=None):
    """Return (plan or None, requirements, issues). The caller owns writes and review."""
    issues = []
    root = Path(input_dir).resolve()
    scan = Path(work).resolve() / "scan"
    req = extract_requirements(case, task)
    index = scan / "inventory.json"
    if not index.is_file():
        return None, req, ["Missing input inventory"]
    files = {Path(e["input"]).resolve(): e for e in _json(index)["files"] if e.get("input")}
    target, start = _decks(case, task, files, root, req, template, source, issues)
    req["required_files"] = [f for f in req["required_files"] if Path(f).name not in {p.name for p in files}]
    req["template"] = target.name if target else None
    req["source_deck"] = start.name if start else None
    generated = False
    if not target and not req["template_required"]:
        try:
            from pptx import Presentation
            from inspect_inputs import inspect_deck
            target = scan.parent / "starter.pptx"
            Presentation().save(str(target))
            folder = scan / "generated"
            folder.mkdir(exist_ok=True)
            row = {"dir": folder.name, "issues": []}
            inspect_deck(target, folder, row)
            files[target] = row
            generated = True
        except Exception as exc:
            issues.append(f"Cannot create a new deck: {type(exc).__name__}")
            target = None
    if not target or not files[target].get("structure"):
        return None, req, issues + ["Missing, ambiguous or unreadable target template"]
    if start and not files[start].get("structure"):
        issues.append("Source presentation unreadable")
        start = None
    if req["source_required"] and not start:
        issues.append("Required starting deck unavailable; migration unverified")
    data = _json(scan / files[target]["dir"] / files[target]["structure"])
    old = _json(scan / files[start]["dir"] / files[start]["structure"])["slides"] if start else []
    origin = _material(old, start, issues)
    records = _extract(files, scan, issues)
    if not origin and not records:
        return None, req, issues + ["No readable evidence for slide content"]
    count = req["slide_count"] or len(origin) or min(6, len(records))
    if count > 250:
        return None, req, issues + ["Check unusually high slide count manually"]
    pages = _pages(data, origin, records, req, count, task, issues)
    if not pages:
        return None, req, issues + ["No usable slides produced"]
    files_needed = {e["file"] for p in pages for e in p["sources"]}
    p = dict(case_id=case.get("case_id"), template=str(target), draft=True,
             template_origin="generated" if generated else "provided",
             inventory=str(index), audience=req["audience"], duration_seconds=req["duration_seconds"],
             slide_count=count, slides=pages, title=pages[0]["title"]["text"],
             materials=sorted(files_needed - {str(start), str(target)}))
    if start:
        p["source_deck"] = str(start)
    deck = next((f for f in req["required_files"] if f.lower().endswith(".pptx")), None)
    if deck:
        p["deck"] = Path(deck).name
    return p, req, list(dict.fromkeys(issues))
