"""Read-only checklist for case and task directives. Never plan or rewrite slides."""
import re
from collections import defaultdict
from pathlib import Path

from contract import file_requests, inspect_file, norm, path_hint


# Match only statements about the target delivery, never enumerate input paths.
EXT = r"\.(?:pptx|potx|pdf|png|jpe?g|jsonl?|csv|tsv|txt|md|xlsx|zip|html|docx)(?![a-z\d])"
FILE = re.compile(r'["\x60“]([^"\x60”\n]+?' + EXT + r')["\x60”]|([/\w.\\-]+' + EXT + r')', re.I)
OUTPUT = (r"交付物?|输出(?:文件|为)?|导出(?:为)?|另存为|保存为|命名为|生成|提交|文件名|"
          r"\b(?:deliverables?|deliver|outputs?|submit|export|save as|write to|named|filename)\b")
INPUT = (r"输入|原稿|起始稿|模板|材料|论文|参考|读取|使用|依据|基于|来自|"
         r"\b(?:inputs?|template|sources?|paper|using|from|read|based on|optional)\b")
NEG = r"不得|禁止|不应|不要|严禁|不能|禁改|must not|do not|never\b|forbidden|prohibit"
KEEP = r"保留|不得删除|保持|不变|原样|preserve|unchanged|keep\b|retain|locked"
START = r"起始稿|源稿|原稿|旧稿|初稿|(?:原有|原始|源)\s*(?:演示|PPT)|(?:source|original|starting|existing|initial) (?:deck|presentation|slides?|pptx)"
ROLES = {
    "cover": r"封面|标题页|\b(?:cover|title(?: slide| page)?)\b",
    "agenda": r"目录|议程|提纲|\b(?:agenda|outline|contents)\b",
    "background": r"背景|引言|绪论|\b(?:background|introduction|motivation)\b",
    "question": r"问题|目的|假设|\b(?:questions?|objectives?|aims?|hypotheses|hypothesis)\b",
    "methods": r"方法|技术路线|实验设计|\b(?:methods?|methodology|design|protocol)\b",
    "results": r"结果|发现|\b(?:results?|findings?)\b",
    "discussion": r"讨论|\bdiscussion\b",
    "limitations": r"局限|不足|限制|\b(?:limits?|limitations?|caveats?)\b",
    "conclusion": r"结论|总结|小结|\b(?:conclusions?|summary|takeaways?)\b",
    "outlook": r"展望|下一步|\b(?:outlook|future work|next steps)\b",
    "references": r"参考文献|引用页|\b(?:references|bibliography)\b",
    "thanks": r"致谢|鸣谢|\b(?:acknowledgements?|acknowledgments?|thanks)\b",
    "qa": r"答疑|问答|\bq\s*&?\s*a\b",
    "appendix": r"附录|备份页|\b(?:appendix|backup)\b",
}
NUM = r"(?:\d{1,5}(?:\.\d+)?|[一二两三四五六七八九十]{1,3})"
PAIR = rf"(?<![\d.第])({NUM})(?:\s*(?:[-~～—–至到]|\bto\b)\s*({NUM}))?"
COUNT = re.compile(PAIR + r"\s*-?\s*(?:张幻灯片|页(?:幻灯片|PPT)?|张PPT|slides?\b)", re.I)
TIME = re.compile(PAIR + r"\s*-?\s*(分钟?|minutes?\b|mins?\b|秒|seconds?\b|secs?\b)"
                  rf"(?:\s*(?:and\s+)?({NUM})\s*(?:秒|s(?:ec(?:ond)?s?)?\b))?", re.I)
MIN = r"至少|不少于|不低于|最少|下限|≥|>=|at least|no fewer than|minimum|min\b"
MAX = r"最多|不(?:得|能|可)?超过|至多|上限|≤|<=|at most|no more than|not exceed|up to|maximum|max\b|within|limit"
EXACT = r"恰好|正好|严格|必须为|精确|固定|exact(?:ly)?|fixed"


def hit(pattern, text):
    return re.search(pattern, text, re.I)


def number(raw):
    raw = str(raw).replace("两", "二")
    if raw[0].isdigit():
        return float(raw) if "." in raw else int(raw)
    digits = "零一二三四五六七八九"
    a, sep, b = raw.partition("十")
    if not sep:
        return int("".join(str(digits.index(x)) for x in raw))
    return (digits.find(a) if a else 1) * 10 + max(0, digits.find(b))


def bounds(a, b=None, before="", after="", default="exact"):
    if b is not None:
        return {"min": a, "max": b}
    if hit(MIN, before) or hit(r"^\s*(?:以上|起|or more)", after):
        return {"min": a}
    if hit(MAX, before) or hit(r"^\s*(?:以内|之内|以下|or fewer|or less|maximum|max\b)", after):
        return {"max": a}
    if default == "max" and not hit(EXACT, before):
        return {"max": a}
    return {"min": a, "max": a}


def language(text):
    zh = hit(r"中文|汉语|\b(?:chinese|zh|zh[_-]cn)\b", text)
    en = hit(r"英文|英语|\b(?:english|en|en[_-]us)\b", text)
    if hit(r"中英|双语|bilingual", text) or (zh and en):
        return "bilingual"
    return "zh" if zh else "en" if en else None


def tags(text):
    normalized = text.replace("_", " ")
    found = [(m.start(), role) for role, pat in ROLES.items()
             for m in re.finditer(pat, normalized, re.I)]
    return [role for _, role in sorted(found)]


def roles(text):
    # Keep repeated ordered roles and custom page names.
    parts = re.split(r"\s*(?:->|→|、|,|，|/|及|以及|和|\band\b|\bthen\b)\s*", text, flags=re.I)
    names = []
    for p in parts:
        if hit(r"^(?:时长|报告不|受众|听众|页数|语言|输出|交付|禁止|不得|必须|duration|audience|deliver|output)", p):
            break
        if p.strip():
            names.extend(tags(p) or [p.strip()])
    return names


def extract(case: dict, task: str) -> dict:
    """Collect independent requirements with provenance. Do not silently resolve conflicts."""
    files, rules, prose = [], [], [("task.md", task or "")]

    def add(kind, value, source):
        row = dict(kind=kind, value=value, source=source)
        if row not in rules:
            rules.append(row)

    def walk(tree, prefix):
        if isinstance(tree, list):
            for i, item in enumerate(tree):
                walk(item, f"{prefix}[{i}]")
            return
        if not isinstance(tree, dict):
            if isinstance(tree, str):
                prose.append((prefix, tree))
            return
        for key, v in tree.items():
            k, loc = norm(key), f"{prefix}.{key}"
            if v in (None, "", False, [], {}):
                continue
            if k in ("task", "task_description", "user_request", "prompt", "instructions",
                     "requirements", "constraints", "hard_constraints", "presentation", "delivery", "output"):
                walk(v, loc)
            elif k in ("required_files", "output_files", "output_filename", "deck_filename"):
                files.extend(file_requests({"required_files": v}))
            elif k in ("language", "output_language", "presentation_language", "slide_language", "lang", "语言"):
                add("language", language(str(v)) or str(v), loc)
            elif k in ("target_audience", "audience", "listeners", "受众", "听众"):
                add("audience", str(v), loc)
            elif k in ("template_required", "require_template", "target_template", "template", "template_file",
                       "source_required", "source_deck", "starting_deck", "starting_deck_required", "require_starting_deck"):
                if isinstance(v, dict):
                    if v.get("required") is False:
                        continue
                    v = v.get("file", v.get("path", True))
                if str(v).lower() not in ("false", "no", "0", "否", "无"):
                    add("template" if "template" in k else "source_deck",
                        str(v) if hit(r"\.p[op]tx$", str(v)) else True, loc)
            elif k in ("preserve_all_slides", "keep_all_slides", "preserve_source_order", "keep_original_order"):
                add("source_order" if "order" in k else "source_coverage", True, loc)
            elif k in ("required_roles", "required_sections", "required_slide_types", "required_slides",
                       "must_include", "slide_order", "required_order", "fixed_slide_order", "fixed_order"):
                if isinstance(v, dict):
                    for i, item in v.items():
                        if str(i).isdigit():
                            add("position", [int(i), roles(str(item))], loc)
                        else:
                            add("manual", {i: item}, loc)
                elif isinstance(v, bool):
                    add("source_order" if "order" in k else "manual", v, loc)
                elif k == "required_slides" and str(v).isdigit():
                    add("slide_count", bounds(int(v)), loc)
                else:
                    names = [r for name in (v if isinstance(v, list) else [v]) for r in roles(str(name))]
                    if "order" in k:
                        add("order", names, loc)
                    else:
                        for role in names:
                            add("role", role, loc)
            elif k in ("forbidden", "must_not", "protected", "must_preserve", "required_elements", "do_not_change"):
                for item in (v if isinstance(v, list) else [v]):
                    add("manual", item, loc)
            else:
                count = re.fullmatch(r"(?:(?:min|max|exact|total|target|num|n|required|number_of)_)?"
                                     r"(?:slides?|slide_count|slides_count|page_count|pages|页数)(?:_range|_limit)?", k)
                timed = re.fullmatch(r"(?:(?:min|max|exact|total|target|talk|duration|time|time_limit|time_budget|"
                                     r"max_duration|min_duration|talk_time)_)?(?:seconds|minutes|min)|duration|time_limit|talk_time|time_budget", k)
                if not (count or timed) or isinstance(v, bool):
                    continue
                kind = "slide_count" if count else "duration_seconds"
                factor = 60 if timed and k.endswith(("minutes", "_min")) else 1
                unit = ""
                if isinstance(v, dict):
                    unit = str(v.get("unit", ""))
                    if timed and hit("min|分", unit):
                        factor = 60
                    v = {a: b for a, b in v.items() if a in ("min", "max", "exact", "target", "value")}
                    if not v:
                        add("manual", tree[key], loc)
                        continue
                elif isinstance(v, list):
                    if len(v) != 2 or not all(str(x).isdigit() for x in v):
                        continue
                    v = {"min": v[0], "max": v[1]}
                else:
                    v = {k: v}
                for mode, raw in v.items():
                    pair = re.fullmatch(PAIR, str(raw).strip(), re.I)
                    if pair and (count or k.endswith(("minutes", "seconds", "_min")) or hit("秒|分|min|sec", unit)):
                        a, b = pair.groups()
                        mode = "max" if mode == "duration_min" else mode.replace("_", " ")
                        add(kind, bounds(number(a)*factor, number(b)*factor if b else None,
                                         mode, default="max" if timed else "exact"), loc)
                    elif (TIME if timed else COUNT).search(str(raw)):
                        prose.append((loc, str(raw)))
                    else:
                        add("manual", raw, loc)
    walk(case, "case.json")

    for label, text in prose:
        section = ""
        for n, raw in enumerate(text.replace("**", "").splitlines(), 1):
            line = raw.strip(" \t*-#")
            if not line:
                continue
            heading = raw.lstrip().startswith("#")
            if heading or re.fullmatch(r"[^:：]{1,30}[:：]", line):
                section = ""
            if not FILE.search(line) and (heading or line.endswith((":", "：")) or len(line) < 24):
                if re.fullmatch(r"(?:\d+[.)、]\s*)?(?:(?:required|expected)\s+)?(?:" + OUTPUT + r"|files)(?:文件|清单|物|s|\s+files?)?[:：]?", line, re.I):
                    section = "files"
                    continue
                if re.fullmatch(r"必含页(?:面)?|required (?:slides|sections)|必含内容", line.rstrip(":："), re.I):
                    section = "roles"
                    continue
            line = re.sub(r"(?:必含页|必含内容|required (?:slides|sections))\s*[:：][^。.\n]*",
                          lambda m: re.sub(r"[；;]", "、", m[0]), line, flags=re.I)
            for sentence in re.split(r"[。；;]|(?<!\d)\.(?=\s|$)", line):
                sentence = sentence.strip()
                if not sentence:
                    continue
                origin = f"{label}:{n} {sentence}"
                if hit(r"^(?:标题|题目|主题|题名|title|topic)\s*[:：]", sentence):
                    continue
                # Switch from reading inputs to writing outputs at explicit verbs.
                deliver, last, named_inputs = section == "files", 0, {}
                for f in FILE.finditer(sentence):
                    name = f[1] or f[2]
                    context = sentence[last:f.start()]
                    if not f[1]:
                        # Chinese verbs are adjacent to unquoted names, e.g. 输出成稿.pptx.
                        m = hit(r"^.*?(?:(?:" + OUTPUT + r"|" + INPUT + r"))+(?=[\w/])", name)
                        if m and not name.startswith(("/", ".")):
                            context += m[0]
                            name = name[m.end():]
                    last = f.end()
                    for signal in re.finditer(OUTPUT + "|" + INPUT, context, re.I):
                        deliver = bool(re.fullmatch(OUTPUT, signal[0], re.I))
                    if name.startswith("/app/output/"):
                        deliver = True
                    elif not deliver and name.lower().endswith((".pptx", ".potx")):
                        local = re.split("[，,]", context)[-1] + re.split(
                            "[，,]", sentence[f.end():])[0][:28]
                        if hit(r"模板|模版|母版|template", local + " " + name) and not hit(START, local):
                            named_inputs["template"] = name
                        elif hit(START, local) and not hit(r"模板|模版|template", local):
                            named_inputs["source_deck"] = name
                    if deliver and not hit(r"可选|示例|例如|optional|example|e\.g\.|" + NEG, context):
                        safe = path_hint(name, True)
                        if safe:
                            files.append(safe)
                        else:
                            add("manual", name, origin)

                # Keep relational lists intact. Only scan complete phrases for totals.
                manual = hit(NEG + "|" + KEEP, sentence)
                if manual and not hit(r"^(?:不得超过|不能超过|must not exceed|do not exceed)", sentence):
                    add("manual", sentence, origin)
                if hit(START, sentence) and not hit(r"无(?:需)?(?:原稿|起始稿)|无需|可选|without|optional|no (?:source|starting)", sentence):
                    add("source_deck", named_inputs.get("source_deck", True), origin)
                    if hit(r"所有页|全部(?:页面|幻灯片)?|每一?页|逐页保留|不得删页|all (?:\w+ ){0,3}slides|every slide|no deletions", sentence):
                        add("source_coverage", True, origin)
                    if hit(r"页序|顺序|order|sequence|reorder", sentence) and manual:
                        add("source_order", True, origin)
                if hit(r"模板|模版|母版|\btemplate\b", sentence) and hit(
                        r"使用|套用|套版|指定|沿用|目标|保留|迁入|适配|遵循|(?:模板|模版|母版|template)\s*[:：=]|\b(?:use|apply|target|provided|follow|retain)\b", sentence
                ) and not hit(r"无需|不使用|无指定|可选|optional|without|no template|do not use", sentence):
                    add("template", named_inputs.get("template", True), origin)
                audience = hit(r"(?:受众|听众|面向|(?:target )?audience)\s*(?:为|是|is\b|[:：=])?\s*([^,，:：]{1,90})", sentence)
                if audience:
                    add("audience", audience[1].strip(), origin)
                ordered = hit(r"(?:固定)?(?:页序|顺序|依次|按以下顺序|(?:slide )?order|sequence)"
                              r"\s*(?:为|是|包括|包含|is\b)?\s*[:：=]?\s*(.+)", sentence)
                included = hit(r"必含(?:页(?:面)?|内容)?|必须(?:有|包含|包括|含有)|应包含|需包含|须包括|至少包含|"
                               r"required (?:slides|sections)|\b(?:must )?(?:include|including)\b", sentence)
                positional = hit(rf"(?:第\s*({NUM})\s*页|\bslide\s*#?(\d+))\s*(?:[:：=]|(?:必须|应|须)?(?:为|是|展示|包含|呈现)|(?:must be|is)\b)\s*(.+)", sentence)
                if positional and not hit(START + r"|论文|文献|原文|材料|PDF", sentence[:positional.start()]):
                    add("position", [number(positional[1] or positional[2]), roles(positional[3])], origin)
                elif ordered and not hit(r"可以|自定|不限|可调|optional|flexible", sentence):
                    names = roles(ordered[1])
                    if len(names) >= 2:
                        add("order", names, origin)
                elif (included or section == "roles") and not (
                        manual and (not included or manual.start() < included.start())):
                    tail = sentence[included.end():] if included else sentence
                    tail = re.sub(r"^\s*(?:[:：]|\d+[.)、])\s*", "", tail)
                    for role in roles(tail):
                        if role in ROLES or section == "roles" or (included and not FILE.search(tail)):
                            add("role", role, origin)
                for clause in re.split("[，,]", sentence):
                    lang = language(clause)
                    if lang and not hit(r"论文|原文|材料|标题|文献|备注|讲稿|摘要|title|notes|abstract|paper|source", clause):
                        if hit(r"语言|正文|页面|汇报|幻灯|演示|报告|使用|采用|全程|全篇|全套|用|输出|制作|PPT|"
                               r"language|slides?|presentation|deck|write|present|deliver|in (?:english|chinese)", clause
                               ) or re.fullmatch("英文|中文|双语|english|chinese|bilingual", clause.strip(), re.I):
                            add("language", lang, origin)
                    for pattern, kind in ((COUNT, "slide_count"), (TIME, "duration_seconds")):
                        part = clause
                        if pattern is COUNT:
                            if hit(r"(页数|幻灯片数量|slide count|slides)\s*[:：=]\s*(?:" + MAX + "|" + MIN + "|" + EXACT + r")?\s*" + PAIR + r"\s*$", part):
                                part += "页"
                        prev = 0
                        for found in pattern.finditer(part):
                            before, after = part[prev:found.start()], part[found.end():]
                            prev = found.end()
                            if hit(r"(?:第|这|上|下|前|后|每|各|另)\s*$|(?:slide|page)\s*#?\s*$", before):
                                continue
                            if pattern is COUNT and (
                                    hit(r"封面|方法|结论|背景|结果|讨论|局限|致谢|附录|目录|参考文献|标题页", before)
                                    and not hit(r"总共|共计|总页数|共|合计|全部|" + MAX + "|" + MIN + "|" + EXACT, before)):
                                continue
                            context = re.split(r"生成|改为|改编为|压缩至|整理成|输出|制作|改成|汇报|交付|produce|create|into|deliver", part[:found.start()], flags=re.I)[-1]
                            if hit(r"原稿|原始|起始|旧稿|模板|来源|论文|材料|文献|物理|原文|PDF|"
                                   r"\b(?:paper|document|source|original|existing|input|starting|template)\b", context):
                                continue
                            if hit(r"每页|单页|各页|每张|图表|第.{0,3}页|per slide|each slide", before) or hit(
                                    r"^\s*(?:per slide|each|/页|/slide|的?(?:论文|材料|原稿|模板|文献|PDF)|(?:paper|source|template|document)\b)", after):
                                continue
                            if pattern is TIME and hit(r"答疑|提问|问答|Q\s*&\s*A|discussion", part):
                                add("manual", clause.strip(), origin)
                                continue
                            if hit(r"约|左右|建议|例如|参考|可选|大约|about|around|approx|roughly|optional|example|excluding|不含|不计", part):
                                add("manual", clause.strip(), origin)
                                continue
                            a, b = found[1], found[2]
                            unit = 60 if pattern is TIME and hit("分|min", found[3]) else 1
                            extra = number(found[4]) if pattern is TIME and found[4] else 0
                            add(kind, bounds(number(a)*unit + extra, number(b)*unit if b else None,
                                             before, after, "max" if pattern is TIME else "exact"), origin)
    return {"required_files": list(dict.fromkeys(files)), "constraints": rules}


def assess(req: dict, plan: dict, audit: dict, out: Path) -> list:
    """Check the audited deck against each requirement, without modifying the output."""
    rows, counts = [], defaultdict(int)

    def report(kind, expected, observed, passed=None):
        counts[kind] += 1
        rows.append(dict(id=f"{kind}:{counts[kind]}", expected=expected, observed=observed,
                         status="review" if passed is None else "pass" if passed else "fail"))

    for name in dict.fromkeys(req.get("required_files", [])):
        if path_hint(name, True) != "result.json":
            problem = inspect_file(out, name)
            report("file", name, problem or "ok", not problem)

    steps, pages = plan.get("slides", []), audit.get("pages", [])
    source_pages, mapped = audit.get("source_pages", 0), audit.get("mapped", [])
    full = bool(pages) and len(pages) == len(steps) == audit.get("slides")
    labels, visible = [], []
    for step, page in zip(steps, pages):
        title = step.get("title", "")
        if isinstance(title, dict):
            title = title.get("text", "")
        label = str(step.get("role", "")) + " " + str(title)
        for shape in page.get("shapes", []):
            if shape.get("type") == "CENTER_TITLE":
                label += " cover"
            if shape.get("type") not in ("SLIDE_NUMBER", "DATE", "FOOTER"):
                visible.append(str(shape.get("text", "")))
        labels.append(label.strip())

    def locate(role):
        return [i for i, line in enumerate(labels, 1) if
                (role in tags(line) if role in ROLES else role.casefold() in line.casefold())]

    for row in req.get("constraints", []):
        kind, value = row["kind"], row["value"]
        observed, passed = None, None
        if kind in ("slide_count", "duration_seconds"):
            observed = audit.get("slides" if kind == "slide_count" else "seconds")
            if isinstance(observed, (float, int)) and observed > 0:
                passed = value.get("min", 0) <= observed <= value.get("max", float("inf"))
                if passed and kind == "duration_seconds" and (
                        not steps or any(not step.get("seconds") for step in steps)):
                    passed = None
        elif kind == "audience":
            observed = plan.get("audience")
            if observed and str(observed).strip().casefold() == value.strip().casefold():
                passed = True
        elif kind == "language":
            text = " ".join(visible)
            zh = len(re.findall(r"[\u3400-\u9fff]", text))
            en = len(re.findall(r"\b[A-Za-z]{2,}\b", text))
            observed = {"han_chars": zh, "latin_words": en}
            if full and (zh >= 5 or en >= 4):
                if value == "zh":
                    passed = True if zh > en else False if not zh else None
                if value == "en":
                    passed = True if en > zh else False if not en else None
                if value == "bilingual" and not (zh and en):
                    passed = False
        elif kind in ("template", "source_deck"):
            name = str(plan.get(kind) or "").replace("\\", "/").rsplit("/", 1)[-1]
            observed = {"name": name}
            if not name or (value is not True and name != value.replace("\\", "/").rsplit("/", 1)[-1]):
                passed = False
            elif kind == "source_deck":
                observed.update(source_pages=source_pages, mapped=mapped)
                passed = bool(source_pages and mapped)
            else:
                broken = [p.get("page") for p in pages if any(
                    not p.get("chain", {}).get(k, {}).get("sha256") for k in ("master", "layout", "theme"))
                    or any("differs from template" in e for e in p.get("errors", []))]
                observed["broken_chain_pages"] = broken
                passed = not broken if full else None
        elif kind == "source_coverage":
            observed = {"source_pages": source_pages, "mapped": mapped}
            passed = bool(source_pages) and set(mapped) == set(range(1, source_pages + 1))
        elif kind == "source_order":
            observed = [s for step in steps for s in step.get("from_slides", [])]
            if observed and set(mapped) == set(observed):
                passed = observed == sorted(observed)
        elif kind in ("role", "order", "position"):
            names = [value] if kind == "role" else value[1] if kind == "position" else value
            observed = [locate(role) for role in names]
            if full and names:
                if not all(observed):
                    # Free-form roles and titles may express the concept without a lexical match.
                    passed = None
                elif kind == "position":
                    passed = all(value[0] in indices for indices in observed)
                else:
                    cursor = 0
                    for indices in observed:
                        cursor = next((i for i in indices if i > cursor), len(labels) + 1)
                    passed = cursor <= len(labels)
                if kind == "position" and not 1 <= value[0] <= len(labels):
                    passed = False
        report(kind, value, observed, passed)
    return rows
