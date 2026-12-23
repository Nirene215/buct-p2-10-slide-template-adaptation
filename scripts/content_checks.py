"""Read-only claim, source and speaker-note checks. Evidence comes from cited inputs only."""
import re
import unicodedata
from collections import defaultdict
from decimal import Decimal, DecimalException
from pathlib import Path

from common import digest, open_deck


FIG = re.compile(r"(?i)(?<![A-Za-z])(fig(?:ure)?s?\.?|tables?|tab\.?|图|表)\s*"
                 r"(s?\d+)(?:\s*[(]([a-z])[)]|([a-z])(?![a-z]))?")
NUM = r"[+\-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)(?:[eE][+\-]?\d+)?"
UNIT = (r"(?:[%‰]|°[CF]|℃|(?:[kMGTcmnμuphd]?)(?:mol|m|g|L|l|s|K|Hz|Pa|J|W|V|A|N|Da|M|Bq|Gy|Ω)"
        r"(?:[23])?|mmHg|rpm|bpm|ppm|ppb|min|minutes?|hours?|sec(?:onds?)?|days?|h|"
        r"毫克|微克|千克|克|毫升|升|毫秒|秒|分钟|小时|天|摄氏度)")
MEASURE = re.compile(r"(?<![a-zA-Z0-9_.])(" + NUM + r")(?:[ \t]*(" + UNIT +
                     r"(?:\s*/\s*" + UNIT + r")?)(?![A-Za-z]))?")
EQUATION = re.compile(r"(?<!\w)(" + NUM + r")\s*([+\-×*÷/])\s*(" + NUM + r")\s*=\s*(" + NUM + r")")
PENDING = re.compile(r"待查|待核|待确认|来源不详|数字冲突|未核实|未验证|不确定来源|"
                     r"\b(?:todo|tbd|unverified|unconfirmed|source unknown|needs? verification)\b", re.I)
UNITS = {"分钟": "min", "minutes": "min", "minute": "min", "毫克": "mg", "克": "g", "千克": "kg",
         "微克": "μg", "ug": "μg", "μl": "μL", "ul": "μL", "ml": "mL", "毫升": "mL", "升": "L",
         "秒": "s", "毫秒": "ms", "小时": "h", "sec": "s", "second": "s", "seconds": "s",
         "hours": "h", "hour": "h", "天": "day", "days": "day", "摄氏度": "°C"}


def norm(text):
    return unicodedata.normalize("NFKC", str(text)).replace("−", "-").replace("\u00ad", "")


def compact(text):
    return "".join(norm(text).split())


def prose(text):
    return re.sub(r"[\s,，、。.!?;:；：？！·•–—…]+", "", norm(text)).casefold()


def as_lines(value):
    if isinstance(value, (tuple, list)):
        return "\n".join(map(str, value))
    return str(value or "")


def repeated(notes, screen):
    """Only an entire note repeated on screen counts. Partial quotation is normal."""
    parts = [prose(s) for s in re.split(r"[\n。！？!?]|(?<!\d)\.(?:\s+|$)", notes) if prose(s)]
    return bool(parts) and all(s in prose(screen) for s in parts)


def revise_notes(step, visible_text):
    """Suggest only existing plan sentences. Accept changes only after re-audit."""
    screen = as_lines(visible_text)
    if step.get("notes_locked") or not repeated(as_lines(step.get("notes")), screen):
        return None
    lines = []
    for item in (step.get("claim"), as_lines(step.get("uncertainty"))):
        for text in as_lines(item).splitlines():
            text = text.strip()
            if (text and not PENDING.search(text) and not repeated(text, screen)
                    and prose(text) not in prose("\n".join(lines))):
                lines.append(text)
    return "\n".join(lines) or None


def labels(text):
    found = []
    for m in FIG.finditer(norm(text)):
        category = "table" if m[1].lower().startswith(("tab", "表")) else "fig"
        found.append(category + ":" + (m[2] + (m[3] or m[4] or "")).lower())
    return found


def number(s):
    return Decimal(s.replace(",", ""))


def unit(raw):
    return "/".join(UNITS.get(x, x) for x in compact(raw or "").split("/"))


def measures(text):
    # A figure number and a section marker are identifiers, not measurements.
    clean = re.sub(r"§\s*[\d.]+", "", FIG.sub(" ", norm(text)))
    clean = re.sub(r"(?<=\d)[–—-](?=\d)", " ", clean)
    return [(number(m[1]), unit(m[2]), m[0]) for m in MEASURE.finditer(clean)]


def labeled_unit(text):
    value = norm(text).strip()
    m = re.search(r"(?:^|[\[(]\s*)(" + UNIT + r"(?:\s*/\s*" + UNIT + r")?)\s*[\])]?$", value)
    return unit(m[1]) if m else ""


def shape_text(shape):
    """Return text and category/value pairs from the reopened native object."""
    if shape.has_table:
        data = [[c.text for c in row.cells] for row in shape.table.rows]
        # A unit in a table header is attached to the corresponding numeric cells.
        for c, header in enumerate(data[0]):
            u = labeled_unit(header)
            if u:
                for row in data[1:]:
                    if re.fullmatch(NUM, norm(row[c]).strip()):
                        row[c] += " " + u
        return "\n".join("\t".join(row) for row in data), []
    if shape.has_chart:
        chart = shape.chart
        lines, pairs = [], []
        if chart.has_title and chart.chart_title.has_text_frame:
            lines.append(chart.chart_title.text_frame.text)
        axes = chart._chartSpace.xpath(".//c:valAx/c:title//a:t")
        u = labeled_unit("".join(t.text or "" for t in axes))
        for plot in chart.plots:
            cats = [str(c.label) for c in plot.categories]
            for series in plot.series:
                lines.append(str(series.name or ""))
                for i, val in enumerate(series.values):
                    key = cats[i] if i < len(cats) else ""
                    lines.append(f"{key} = {val if val is not None else ''} {u}".rstrip())
                    if key and isinstance(val, (float, int)):
                        pairs.append((key, Decimal(str(val))))
        return "\n".join(lines), pairs
    if shape.has_text_frame and shape._element.xpath("./p:txBody"):
        return shape.text, []
    return "", []


def section(text, source):
    """Resolve line ranges, numbered sections and exact quotes without broad source fallback."""
    loc = str(source.get("locator", ""))
    line = re.search(r"(?i)(?:\bL(?:ines?)?\.?\s*|第\s*)(\d+)(?:\s*[-–至]\s*L?(\d+))?(?:\s*行|\b)", loc)
    label = re.search(r"§\s*(\d+(?:\.\d+)*)", loc)
    if line:
        a, b = int(line[1]), int(line[2] or line[1])
        data = text.splitlines()
        if not 1 <= a <= b <= len(data):
            raise ValueError("line range outside material")
        return "\n".join(data[a-1:b]), "lines"
    if label:
        parts = re.split(r"(?m)^\s*§\s*(\d+(?:\.\d+)*)", text)
        for k, chunk in zip(parts[1::2], parts[2::2]):
            if k == label[1]:
                return chunk, "section"
        if len(parts) > 1:
            raise ValueError("section not found")
    quote = source.get("quote")
    if quote:
        lines = [x for x in text.splitlines() if compact(quote) in compact(x)]
        if len(lines) == 1:
            return lines[0], "quote line"
        if compact(quote) in compact(text):
            return str(quote), "quote only"
    raise ValueError("supply a line, section or verifiable quote")


class Materials:
    """Cache only within a single audit. Never open arbitrary paths from locator strings."""
    def __init__(self, plan, files, evidence, start):
        self.plan, self.files, self.evidence = plan, files, evidence
        self.readers, self.verified = {}, {}
        if start is not None:
            self.readers[plan["source_deck"]] = start

    def resolve(self, src):
        key, loc = src.get("file"), str(src.get("locator") or "")
        if not loc.strip() or not src.get("evidence") or key not in self.files:
            raise ValueError("missing file, locator or evidence")
        path = Path(self.files[key])
        if key not in self.verified:
            self.verified[key] = digest(path)
        if self.verified[key] != self.evidence.get("inputs", {}).get(key, {}).get("sha256"):
            raise ValueError("input differs from build")
        ext = path.suffix.lower()
        if ext in (".txt", ".md", ".csv", ".tsv", ".json", ".jsonl"):
            if key not in self.readers:
                self.readers[key] = path.read_text(encoding="utf-8-sig")
            text, mode = section(self.readers[key], src)
        elif ext == ".pdf":
            from pypdf import PdfReader
            page = src.get("pdf_page")
            if type(page) is not int or page < 1:
                raise ValueError("missing physical PDF page")
            if key not in self.readers:
                self.readers[key] = PdfReader(str(path))
            if (key, page) not in self.readers:
                self.readers[key, page] = self.readers[key].pages[page-1].extract_text()
            text, mode = self.readers[key, page], "PDF page"
        elif ext in (".pptx", ".potx"):
            if key not in self.readers:
                self.readers[key] = open_deck(path)
            slide = re.search(r"(?i)(?:slide\s*|第\s*)(\d+)", loc)
            obj = re.search(r"(?i)(?:#|shape\s*|对象\s*)(\d+)", loc)
            if not slide or not 1 <= int(slide[1]) <= len(self.readers[key].slides):
                raise ValueError("missing or invalid slide locator")
            shapes = self.readers[key].slides[int(slide[1])-1].shapes
            text = "\n".join(shape_text(s)[0] for s in shapes if not obj or s.shape_id == int(obj[1]))
            mode = "source shape" if obj else "source slide"
        elif ext in (".png", ".jpg", ".jpeg", ".tiff", ".svg", ".webp"):
            return "", "image only", self.verified[key]
        else:
            raise ValueError("unreadable source type")
        if not text.strip():
            raise ValueError("source text unavailable")
        if src.get("quote") and compact(src["quote"]) not in compact(text):
            raise ValueError("quote absent at stated locator")
        return text, mode, self.verified[key]


def derived(text, values):
    """Only exact single-operation equations whose operands occur in cited material."""
    known = set()
    for m in EQUATION.finditer(norm(text)):
        try:
            a, b, expected = (number(m[k]) for k in (1, 3, 4))
            if a not in values or b not in values:
                continue
            if max(abs(x.adjusted()) for x in (a, b, expected)) > 1000:
                continue
            if m[2] == "+":
                actual = a + b
            elif m[2] == "-":
                actual = a - b
            elif m[2] in ("*", "×"):
                actual = a * b
            else:
                actual = a / b
            known.add((m[0], actual == expected, expected))
        except DecimalException:
            continue
    return sorted(known)


def page_check(n, step, slide, rec, blocks, materials, findings):
    def warn(code, detail, advice, sid=None):
        findings.append(dict(page=n, shape=sid, code=code, evidence=detail, suggestion=advice))

    refs, source_texts, figures = [], [], set()
    sourced = defaultdict(list)
    for i, src in enumerate(step.get("sources") or [], 1):
        ref = {"index": i, "verified": False}
        refs.append(ref)
        try:
            ref.update(file=Path(str(src.get("file"))).name, locator=src.get("locator"))
            text, mode, sha = materials.resolve(src)
            ref.update(mode=mode, sha256=sha, verified=bool(text))
            if text:
                source_texts.append(text)
                ids = set(labels(text))
                figures.update(ids)
                absent = set(labels(ref["locator"])) - ids
                if absent:
                    warn("source_figure_mismatch", {"source": i, "missing": sorted(absent)},
                         "Check the figure, table and panel designation in the cited source.")
                for val, u, _ in measures(text):
                    if i not in sourced[val, u]:
                        sourced[val, u].append(i)
        except Exception as exc:
            reason = str(exc) if type(exc) is ValueError else type(exc).__name__
            ref.update(reason=reason)
            warn("source_unverified", {"source": i, "reason": reason},
                 "Reopen the cited input and provide the exact passage, physical page or shape.")
    if not refs:
        warn("source_missing", {"role": step.get("role")}, "Supply a locator and a supporting excerpt for this slide.")
    elif not source_texts:
        warn("source_no_text", {"sources": len(refs)},
             "Check the original visually. Do not infer exact data from image pixels or the plan.")
    claim, caveats = as_lines(step.get("claim")), as_lines(step.get("uncertainty"))
    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    notes = frame.text if frame is not None else ""
    if not claim.strip() or not notes.strip():
        warn("claim_notes_gap", {"claim_present": bool(claim.strip()), "notes_present": bool(notes.strip())},
             "State a claim, its supporting source and an explanation for the audience.")
    if PENDING.search("\n".join([claim, caveats, notes])) or "uncertainty" not in step:
        warn("uncertainty_open", {"record": caveats[:300] or "not assessed"},
             "Record what was checked, what remains unresolved and its effect on the conclusion.")

    slots, captions, paired = {}, set(), {}
    for block, obj in zip(blocks, rec.get("objects", [])):
        slots[obj["id"]] = block
        if obj.get("caption_id"):
            captions.add(obj["caption_id"])
            paired[obj["id"]] = obj["caption_id"]
    shapes = {s.shape_id: s for s in slide.shapes}
    chunks = [("claim", None, claim), ("notes", None, notes)]
    visible, caption_tags, other_tags = [], set(), set()
    named = defaultdict(set)
    for text in source_texts:
        for m in re.finditer(r"(?<!\w)([A-Za-z][A-Za-z0-9_.-]{0,24})\s*[:=]\s*(" + NUM + r")", norm(text)):
            named[m[1]].add(number(m[2]))
    visual_ids = []
    for shape in slide.shapes:
        sid = shape.shape_id
        spec = slots.get(sid, {})
        if spec.get("role") in ("footer", "number"):
            continue
        try:
            text, pairs = shape_text(shape)
        except Exception as exc:
            warn("native_data_unreadable", {"reason": type(exc).__name__},
                 "Inspect this native object, especially its category axis, numbers and units.", sid)
            continue
        if text.strip():
            visible.append(text)
            chunks.append(("caption" if sid in captions else "screen", sid, text))
            if sid in captions:
                caption_tags.update(labels(text))
        if shape.has_table and spec.get("excerpt_applied") is True:
            caption = shapes.get(paired.get(sid))
            marker = caption.text if caption is not None and caption.has_text_frame else ""
            if not re.search(r"节选|摘录|摘选|excerpt|selected (?:rows|columns)", str(marker), re.I):
                warn("excerpt_unlabeled", {"excerpt": spec.get("excerpt", True)},
                     "Label the excerpt visibly and record omitted rows, columns and selection rationale.", sid)
        if shape.has_chart:
            swapped = [{"category": k, "value": str(v)} for k, v in pairs if k in named and v not in named[k]]
            if swapped:
                warn("chart_category_mismatch", {"pairs": swapped},
                     "Recheck which series values belong to each category in the data source.", sid)
        if shape._element.tag.endswith("}pic"):
            visual_ids.append(sid)
            if not source_texts and not spec.get("decorative"):
                warn("blind_image", {"has_caption": bool(spec.get("caption"))},
                     "Provide traceable data or identify the image as qualitative only. Never infer numbers from it.", sid)

    screen = "\n".join(visible)
    echo = repeated(notes, screen)
    if echo:
        warn("notes_echo", {"notes": notes[:180]},
             "Explain the comparison or inference limit using evidence already in the plan.")
    matches = []
    values = {v for v, u in sourced}
    by_value = defaultdict(set)
    for (value, _), indices in sourced.items():
        by_value[value].update(indices)
    for field, sid, text in chunks:
        for label in labels(text):
            if field != "caption":
                other_tags.add(label)
            if label not in figures:
                warn("figure_unverified", {"field": field, "reference": label, "cited_labels": sorted(figures)},
                     "Match the figure/table ID and panel in the caption, body, notes and source.", sid)
        equations = derived(text, values)
        calculated = {v for expr, ok, v in equations if ok}
        for expr, ok, _ in equations:
            if not ok:
                warn("calculation_mismatch", {"field": field, "expression": expr},
                     "Recompute from the cited values. Check signs, scale, units and rounding.", sid)
        missing, wrong_units = [], []
        for val, u, raw in measures(text):
            source_ids = sorted(sourced.get((val, u), ()) if u else by_value.get(val, ()))
            state = "located" if source_ids else "unverified"
            if not source_ids:
                if val in calculated and not u:
                    state = "calculated"
                elif val in values and u:
                    wrong_units.append({"value": raw, "source_units": sorted(y for x, y in sourced if x == val)})
                else:
                    missing.append(raw)
            matches.append(dict(field=field, shape=sid, token=raw, state=state, sources=source_ids))
        if missing:
            warn("number_unverified", {"field": field, "tokens": sorted(set(missing))},
                 "Supply the exact data row or a traceable calculation. Check signs, decimal scale and denominator.", sid)
        if wrong_units:
            warn("unit_unverified", {"field": field, "tokens": wrong_units},
                 "Verify the unit attached to each value and document any conversion.", sid)
    if caption_tags and other_tags and caption_tags.isdisjoint(other_tags):
        warn("caption_reference_mismatch", {"captions": sorted(caption_tags), "references": sorted(other_tags)},
             "Check which caption and panel the text and speaker notes refer to.")
    page_issues = [f["code"] for f in findings if f["page"] == n]
    suggestion = revise_notes(step, screen) if page_issues == ["notes_echo"] and notes == step.get("notes") else None
    return dict(page=n, claim=claim, sources=refs, notes=notes, uncertainty=step.get("uncertainty"),
                numeric_matches=matches, figure_labels=sorted(figures), visuals=visual_ids, notes_echo=echo,
                notes_candidate=suggestion, issues=page_issues,
                linked=bool(source_texts and claim.strip() and notes.strip()))


def analyze(plan, files, prs, pages, evidence, start):
    """Check each slide against actual, localized material, independently of marker text."""
    from build import blocks
    materials = Materials(plan, files, evidence, start)
    rows, findings = [], []
    for n, step in enumerate(plan["slides"], 1):
        try:
            rows.append(page_check(n, step, prs.slides[n-1], evidence["pages"][n-1],
                                   blocks(plan, step, n), materials, findings))
        except Exception as exc:
            findings.append(dict(page=n, shape=None, code="content_unverified",
                                 evidence={"reason": type(exc).__name__},
                                 suggestion="Inspect the slide, original sources and notes manually."))
            rows.append(dict(page=n, linked=False, issues=["content_unverified"], notes_candidate=None))
    return dict(pages=rows, findings=findings, linked_pages=sum(int(r["linked"]) for r in rows),
                scope="Text, figure identifiers and numeric tokens at cited locations. Scientific meaning requires review.")
