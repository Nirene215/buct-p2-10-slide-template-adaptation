"""Trace effective slide formatting; make bounded geometry-only repairs before saving."""
import hashlib
import io
import math
import re
import shutil
import subprocess
from collections import defaultdict
from functools import lru_cache

from PIL import Image, ImageFont
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.oxml.ns import qn
from pptx.util import Inches

from compose import DEFAULT, TITLES, em_width, geometry, idx, inches, position, tag
from inspect_inputs import theme

LIMITS = dict(title=22, body=16, table=12, chart=11, number=9, footer=9, caption=12)
RESERVED = {PH.FOOTER: "footer", PH.SLIDE_NUMBER: "number", PH.HEADER: "header", PH.DATE: "date"}
EA = re.compile(r"[\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]")
HINT = "Use a larger same-theme slot, redistribute space or move supporting detail to notes after review."


def rect(s):
    if s is None:
        return None
    try:
        coords = geometry(s)
        if None not in coords:
            return inches(coords)
    except (KeyError, AttributeError, TypeError):
        pass
    return None


def intersects(a, b, tolerance=.011):
    return all(min(a[i]+a[i+2], b[i]+b[i+2]) - max(a[i], b[i]) > tolerance for i in (0, 1))


def contains(a, b):
    return all(a[i]-.008 <= b[i] and b[i]+b[i+2] <= a[i]+a[i+2]+.008 for i in (0, 1))


def displacement(a, b):
    return max(abs(x - y) for x, y in zip(a, b))


def matching(s, layout):
    return layout.placeholders.get(idx=idx(s)) if s.is_placeholder else None


def colors_fonts(layout):
    data = theme(layout.slide_master)
    for label, fonts in data["fonts"].items():
        data["fonts"][label] = {k: v for k, v in fonts.items()
                               if k in ("latin", "ea", "Hans", "Hant", "Jpan", "Hang")}
    return data


def typography(s, layout, role, palette):
    """Representative first paragraph; collect explicit run ranges separately."""
    master = layout.slide_master
    lp = matching(s, layout)
    linked = [s]
    if lp is not None:
        linked.append(lp)
        try:
            base = lp._base_placeholder
        except (AttributeError, KeyError):
            base = None
        if base is not None:
            linked.append(base)
    section = "titleStyle" if lp is not None and tag(lp) in TITLES else (
        "bodyStyle" if lp is not None and tag(lp) not in RESERVED else "otherStyle")
    el = s._element
    refs = el.xpath("./p:txBody/a:p[1]/a:pPr")
    for shape in linked:
        refs.extend(shape._element.xpath("./p:txBody/a:lstStyle/a:lvl1pPr"))
    refs.extend(master._element.xpath(f"./p:txStyles/p:{section}/a:lvl1pPr"))
    rp = el.xpath("./p:txBody/a:p[1]/*/a:rPr")
    for ref in refs:
        rp.extend(ref.findall(qn("a:defRPr")))
    frames = [n for shape in linked for n in shape._element.xpath("./p:txBody/a:bodyPr")]
    def attribute(nodes, key, fallback=None):
        return next((x.get(key) for x in nodes if x.get(key) is not None), fallback)
    def nested(nodes, key, child, fallback=None):
        for x in nodes:
            item = x.find(qn(key))
            if item is not None and item.get(child):
                return item.get(child)
        return fallback
    size = attribute(rp, "sz")
    pt = int(size)/100 if size else DEFAULT.get(role, 18)
    explicit = [int(v)/100 for v in el.xpath(".//a:rPr/@sz")]
    def face(name):
        value = nested(rp, "a:"+name, "typeface", "+mj" if section == "titleStyle" else "+mn")
        if not value.startswith("+"):
            return value
        source = palette["fonts"]["majorFont" if value.startswith("+mj") else "minorFont"]
        return source.get(name) or source.get("Hans" if name == "ea" else "latin")
    color = None
    for node in rp:
        fill = node.find(qn("a:solidFill"))
        if fill is not None and len(fill):
            color = fill[0].tag.split("}")[-1] + "/" + str(fill[0].get("val"))
            break
    def space(name):
        for ref in refs:
            group = ref.find(qn("a:"+name))
            if group is not None and len(group):
                unit = group[0].tag.endswith("}spcPct")
                return {"unit": "multiplier" if unit else "pt",
                        "value": int(group[0].get("val")) / (100000 if unit else 100)}
        return None
    margins = [round(int(attribute(frames, k+"Ins", 91440 if k in "lr" else 45720))/12700, 2)
               for k in "ltrb"]
    explicit_font = el.xpath(".//a:rPr/a:latin/@typeface|.//a:rPr/a:ea/@typeface")
    return dict(pt=pt, pt_source="estimate" if not size else "local" if explicit else "inherited",
                pt_range=[min([pt]+explicit), max([pt]+explicit)], latin=face("latin"), ea=face("ea"),
                explicit_fonts=sorted(set(explicit_font)), color=color, bold=attribute(rp, "b"),
                alignment=attribute(refs, "algn"), margins_pt=margins,
                indent_pt=round(int(attribute(refs, "marL", 0))/12700, 2),
                spacing=space("lnSpc"), before=space("spcBef"), after=space("spcAft"),
                wrap=attribute(frames, "wrap", "square"))


@lru_cache(maxsize=96)
def measure_font(face, bold):
    if not face or not shutil.which("fc-match") or len(face) > 120 or face.startswith("-"):
        return None, None
    try:
        raw = subprocess.run(["fc-match", "-f", "%{family}|%{file}|%{index}",
                              face + (":weight=bold" if bold else "")],
                             timeout=2, check=True, capture_output=True)
        family, path, index = raw.stdout.decode("utf-8").split("|")
        font = ImageFont.truetype(path, 64, index=int(index or 0))
        return font, family
    except (ValueError, OSError, subprocess.SubprocessError, OverflowError):
        return None, None


@lru_cache(maxsize=8192)
def advance(face, bold, token):
    font, family = measure_font(face, bold)
    if font is not None:
        try:
            width = font.getlength(token) / 64
            return max(width, em_width(token)) if EA.search(token) else width
        except (ValueError, AttributeError, OSError):
            pass
    return em_width(token)


def fit(text, style, box):
    size = style["pt_range"][1]
    bold = style["bold"] in ("true", "1")
    l, t, r, b = style["margins_pt"]
    usable = max(1, box[2]*72 - l - r - style["indent_pt"])
    matched, rows, widest = {}, 0, 0
    for line in text.split("\n"):
        run = 0
        rows += 1
        for token in re.findall(r"[a-zA-Z0-9.,'@%:+/_-]+|.", line):
            key = "ea" if EA.search(token) else "latin"
            face = style[key]
            if not token.isspace() and key not in matched:
                matched[key] = measure_font(face, bold)[1]
            delta = size * advance(face, bold, token)
            widest = max(widest, delta)
            if run and run+delta > usable and style["wrap"] != "none":
                rows += 1
                run = 0
                if token.isspace():
                    continue
            if delta > usable and style["wrap"] != "none":
                rows += max(0, math.ceil(delta/usable)-1)
                run = delta % usable
            else:
                run += delta
            if style["wrap"] == "none":
                widest = max(run, widest)
    def pt(name, default=0):
        v = style[name]
        if v is None:
            return default
        return v["value"] * (size*1.16 if v["unit"] == "multiplier" else 1)
    needed = rows*pt("spacing", size*1.16)+text.count("\n")*(pt("before")+pt("after"))+t+b
    return dict(lines=rows, required_pt=round(needed, 2), available_pt=round(box[3]*72, 2),
                overflow=needed > box[3]*72+1.0 or widest > usable+1.0,
                wide_token=widest > usable+1.0, fonts=matched,
                metric="fontconfig/Pillow" if matched and all(matched.values()) else "approximate")


def picture_id(s):
    refs = s._element.xpath(".//*[@r:embed]")
    if not refs:
        return None
    try:
        image = s.part.related_part(refs[0].get(qn("r:embed")))
        return hashlib.sha256(image.blob).hexdigest()
    except KeyError:
        return None


def inspect_layer(layer, scope, canvas):
    out = []
    for s in layer.shapes:
        role = RESERVED.get(tag(s)) if s.is_placeholder else None
        if s.is_placeholder and not role:
            continue
        box = rect(s)
        picture = s._element.tag == qn("p:pic")
        background = box and box[2]*box[3] > .7*canvas[0]*canvas[1]
        logo = bool(re.search(r"logo|标志|校徽|徽标|标识", s.name, re.I))
        kind = role or ("logo_candidate" if logo or picture and not background and box and
                        box[2]*box[3] < canvas[0]*canvas[1]*.07 else "decoration")
        out.append(dict(layer=scope, id=s.shape_id, name=s.name, kind=kind, box=box,
                        element=s._element.tag.split("}")[-1], image_sha256=picture_id(s)))
    return out


def zones(slide, plan, step, canvas):
    layout = slide.slide_layout
    result = []
    for layer, scope in ((layout.slide_master, "master"), (layout, "layout")):
        for d in inspect_layer(layer, scope, canvas):
            if d["kind"] != "decoration" and d["box"] and not (
                    scope == "master" and d["kind"] in RESERVED.values()):
                result.append(d)
    for obj in [*plan.get("reserved_boxes", []), *step.get("reserved_boxes", [])]:
        box = obj.get("box") if isinstance(obj, dict) else obj
        if len(box) != 4 or min(box[2:]) <= 0:
            raise ValueError("Expected reserved_boxes as [left,top,width,height] in inches")
        result.append(dict(layer="plan", kind="reserved", box=box))
    return result


def choose_rect(old, area, obstacles, text, style):
    """Fit without reducing width, changing text, or crossing the allowed region."""
    ax, ay, aw, ah = area
    gap = .035
    widths = [old[2], aw]
    widths.extend(o[0]-gap-old[0] for o in obstacles if o[0] > old[0])
    candidates = []
    for width in sorted(set(widths)):
        if width < old[2] or width > aw + .001:
            continue
        probe = fit(text, style, [0, 0, width, old[3]])
        if probe["wide_token"]:
            continue
        height = max(old[3], (probe["required_pt"]+3)/72)
        if height > ah:
            continue
        x = min(max(old[0], ax), ax+aw-width)
        ys = [old[1], ay, ay+ah-height]
        ys.extend(o[1]+o[3]+gap for o in obstacles)
        ys.extend(o[1]-height-gap for o in obstacles)
        for top in ys:
            new = [round(v, 4) for v in (x, top, width, height)]
            if contains(area, new) and not any(intersects(new, ob, .001) for ob in obstacles):
                cost = sum(abs(old[i]-new[i]) * (5 if i < 2 else 1) for i in range(4))
                candidates.append((cost, new))
    return min(candidates)[1] if candidates else None


def repair(slide, plan, step, canvas, entries, blocks, issues):
    if not plan.get("auto_repair") or step.get("locked"):
        return []
    layout = slide.slide_layout
    palette = colors_fonts(layout)
    cache = {s.shape_id: s for s in slide.shapes}
    boxes = {k: rect(v) for k, v in cache.items()}
    protected = [d["box"] for d in zones(slide, plan, step, canvas)]
    # Treat small stationery and fixed labels as obstacles, even if they are
    # not classified as logos. Larger full-bleed decorations require review.
    for layer in (layout.slide_master, layout):
        for s in layer.shapes:
            b = rect(s)
            if not s.is_placeholder and b and b[2]*b[3] < .25*canvas[0]*canvas[1]:
                protected.append(b)
    repairs = []
    for entry, block in zip(entries, blocks):
        sid, role = entry["id"], entry["role"]
        if (entry["kind"] != "text" or role in ("footer", "number", "date", "header")
                or block.get("locked") or entry.get("caption_id")):
            continue
        s, box = cache[sid], boxes[sid]
        if not box or s.rotation or not s.text:
            continue
        bounds = rect(matching(s, layout))
        if block.get("anchor") is not None:
            bounds = rect(layout.placeholders.get(idx=block["anchor"]))
        safe = step.get("safe_box") or plan.get("safe_box")
        area = bounds or safe
        if bounds and safe:
            start = [max(bounds[i], safe[i]) for i in (0, 1)]
            extent = [min(bounds[i]+bounds[i+2], safe[i]+safe[i+2])-start[i] for i in (0, 1)]
            if min(extent) <= 0:
                continue
            area = start + extent
        if not area:
            # Manual boxes without a declared safe region: only use a containing content placeholder.
            pool = [rect(ph) for ph in layout.placeholders if tag(ph) not in RESERVED]
            options = [b for b in pool if b and contains(b, box)]
            area = min(options, key=lambda q: q[2]*q[3]) if options else None
        if not area or not contains([0, 0, *canvas], area):
            continue
        style = typography(s, layout, role, palette)
        check = fit(s.text, style, box)
        obstacles = protected+[v for k, v in boxes.items() if v and k != sid]
        reasons = []
        if check["overflow"]:
            reasons.append("estimated_overflow")
        if any(intersects(box, ob) for ob in obstacles):
            reasons.append("overlap")
        if not contains([0, 0, *canvas], box):
            reasons.append("off_canvas")
        if not reasons:
            continue
        new = choose_rect(box, area, obstacles, s.text, style)
        if not new or new == box:
            continue
        position(s, tuple(Inches(v) for v in new))
        boxes[sid] = entry["box"] = rect(s)
        repairs.append(dict(shape=sid, role=role, before=box, after=entry["box"], reason=reasons,
                            before_fit=check, after_fit=fit(s.text, style, new), font_pt=style["pt"],
                            method="reposition/expand inside allowed region; text and font unchanged"))
        issues[:] = [w for w in issues if not (w.startswith("Possible overflow,") and w.endswith(f"shape {sid}"))]
    return repairs

def media_check(s, block, canvas, start, warn):
    box = rect(s)
    data = {"aspect": round(box[2]/box[3], 4)}
    if "copy" in block and start is not None:
        sn, sid = block["copy"]
        original = next((a for a in start.slides[sn-1].shapes if a.shape_id == sid), None)
        source_box = rect(original)
        data.update(source_page=sn, source_id=sid, source_box=source_box)
        if source_box and min(source_box[2:]) > 0:
            ratio = source_box[2]/source_box[3]
            data["source_aspect"] = round(ratio, 4)
            if abs(data["aspect"]/ratio - 1) > .01:
                warn("aspect_drift", data.copy(), "Restore the source ratio, then inspect its plot area.")
    if s.has_chart:
        graph = s.chart.part._element
        pts = [int(v)/100 for v in graph.xpath(".//a:rPr/@sz|.//a:defRPr/@sz")]
        data.update(chart_font_pt=sorted(set(pts)), plot_count=len(s.chart.plots))
        if box[2] < 2 or box[3] < 1.2:
            warn("small_chart", box, "Increase chart space. Check axis labels, intervals and legend in PDF.")
    if s._element.tag != qn("p:pic"):
        return data
    data["image_sha256"] = picture_id(s)
    data["slide_coverage"] = round(box[2]*box[3]/(canvas[0]*canvas[1]), 3)
    if data["slide_coverage"] >= .84:
        warn("screenshot_candidate", data["slide_coverage"],
             "Rule out a flattened slide. Keep narrative text and data objects editable.")
    crop = s._element.xpath(".//a:srcRect")
    def portion(v):
        return float(v[:-1])/100 if v.endswith("%") else float(v)/100000
    values = [portion(crop[0].get(k, "0")) if crop else 0 for k in "ltrb"]
    data.update(crop_ltrb=values)
    if any(values):
        warn("picture_crop", values, "Verify that no panel, scale, axis, unit or legend is clipped.")
    try:
        rid = s._element.xpath("./p:blipFill/a:blip/@r:embed")[0]
        part = s.part.related_part(rid)
        with Image.open(io.BytesIO(part.blob)) as image:
            w, h = image.size
        w2 = w*(1-values[0]-values[2])
        h2 = h*(1-values[1]-values[3])
        if w2 <= 0 or h2 <= 0:
            raise ValueError("Invalid crop")
        data.update(pixels=[w,h], effective_ppi=round(min(w2/box[2], h2/box[3]), 1),
                    visible_aspect=round(w2/h2, 4))
        if abs(box[2]/box[3]/(w2/h2)-1) > .015:
            warn("picture_distortion", data.copy(), "Fit the full visible rectangle without stretching.")
        if data["effective_ppi"] < 120:
            warn("low_resolution", data["effective_ppi"], "Recover a better source or a higher-resolution crop.")
    except (IndexError, KeyError, OSError, ValueError, Image.DecompressionBombError):
        data["pixels"] = None
        warn("picture_unmeasured", s.name, "Inspect vector fallback or unreadable picture in exported PDF.")
    return data


def table_check(s, floor, warn):
    table = s.table
    points = [int(v)/100 for v in s._element.xpath(".//a:rPr/@sz|.//a:defRPr/@sz")]
    if points and min(points) < floor:
        warn("small_table_type", min(points), "Allocate more space or move secondary columns to notes.")
    risks = []
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            if not cell.text or cell.is_spanned or cell.is_merge_origin:
                continue
            sizes = [x.font.size.pt for p in cell.text_frame.paragraphs
                     for x in p.runs if x.font.size is not None]
            if not sizes:
                continue
            pt = max(sizes)
            width = max(1, (table.columns[c].width - cell.margin_left - cell.margin_right)/12700)
            height = (row.height - cell.margin_top - cell.margin_bottom)/12700
            lines = sum(max(1, math.ceil(em_width(line)*pt/width)) for line in cell.text.split("\n"))
            if lines*pt*1.12 > height+1:
                risks.append([r+1,c+1])
    if risks:
        warn("cell_overflow", risks[:24], "Check the reported row/column pairs and adjust row or column space.")
    return dict(rows=len(table.rows), columns=len(table.columns), font_pt=sorted(set(points)),
                overflow_cells=risks[:24], overflow_count=len(risks))


def sample_record(page, n, palette, canvas):
    ph = {}
    for s in page.placeholders:
        role = RESERVED.get(tag(s), "title" if tag(s) in TITLES else "body")
        rec = dict(box=rect(s), role=role, kind=tag(s).name)
        if s.has_text_frame and s.text.strip():
            rec["style"] = typography(s, page.slide_layout, role, palette)
        ph[str(idx(s))] = rec
    shapes = inspect_layer(page, f"sample {n}", canvas)
    return dict(page=n, placeholders=ph, local=[s for s in shapes if s["kind"] not in RESERVED.values()])


def snapshot(target, actual, template, canvas):
    def layers(layout):
        return (inspect_layer(layout.slide_master, "master", canvas)
                + inspect_layer(layout, "layout", canvas))
    palette = colors_fonts(target)
    samples = [sample_record(slide, n, palette, canvas)
               for n, slide in enumerate(template.slides, 1)
               if slide.slide_layout.part.partname == target.part.partname]
    expected, inherited = layers(target), layers(actual)
    same = colors_fonts(actual) == palette
    return dict(name=target.name, target_theme=palette, output_theme=colors_fonts(actual),
                theme_match=same, target_layers=expected, layer_match=expected == inherited,
                actual_differences=[] if expected == inherited else inherited, samples=samples)


def mismatch(style, baseline, keys):
    return {key: {"expected": baseline[key], "observed": style[key]}
            for key in keys if baseline[key] != style[key]}


def font_substitutions(check, style):
    for key, name in check["fonts"].items():
        requested = style.get(key)
        if not requested or not name:
            continue
        if requested.casefold() not in [f.strip().casefold() for f in name.split(",")]:
            yield {"script": key, "requested": requested, "fontconfig": name}


def analyze_layouts(plan, template, prs, pages, evidence, start, canvas, blocks):
    """Attach per-shape measurements and actionable deviations to the ordinary audit."""
    templates, deviations, repairs, cross = {}, [], [], {}
    floors = {**LIMITS, **plan.get("min_pt", {})} if isinstance(plan.get("min_pt", {}), dict) else LIMITS
    for row, step, slide, rec in zip(pages, plan["slides"], prs.slides, evidence["pages"]):
        n, key = row["page"], row["layout"]
        row["repairs"] = rec.get("repairs", [])
        repairs.extend(dict(page=n, **item) for item in row["repairs"])
        layout = slide.slide_layout
        mid, lid = map(int, key.split(":"))
        target = template.slide_masters[mid].slide_layouts[lid]
        def issue(code, detail, advice, sid=None):
            deviations.append(dict(page=n, shape=sid, code=code, evidence=detail, suggestion=advice))
            row["review"].append(f"{code} #{sid}" if sid is not None else code)
        if key not in templates:
            templates[key] = snapshot(target, layout, template, canvas)
        config = templates[key]
        visible = all(q._element.get("showMasterSp", "1") not in ("false", "0") for q in (slide, layout))
        used = {str(idx(s)) for s in slide.placeholders}
        sample = max(config["samples"], key=lambda a: len(used.intersection(a["placeholders"])), default=None)
        page_images = {picture_id(s) for s in slide.shapes}
        flags = dict(template_key=key, theme_match=config["theme_match"],
                     layer_match=config["layer_match"], master_shapes_visible=visible,
                     sample=sample["page"] if sample else None,
                     reserved=zones(slide, plan, step, canvas),
                     bound_indices=sorted(map(int, used)), sample_local=[], transfers=[])
        row["template_check"] = flags
        if not config["layer_match"] or not config["theme_match"]:
            row["errors"].append("Template decorations, theme colors or font references changed")
        if not visible and any(x["layer"] == "master" and x["kind"] in ("logo_candidate", "decoration")
                               for x in config["target_layers"]):
            issue("hidden_master_graphics", key, "Check showMasterSp settings and template branding.")
        if sample:
            for d in sample["local"]:
                shared = bool(d["image_sha256"] and d["image_sha256"] in page_images)
                flags["sample_local"].append(dict(id=d["id"], kind=d["kind"],
                    disposition="matching image found" if shared else "sample-local only; no automatic transfer"))
                if d["kind"] == "logo_candidate" and not shared:
                    issue("sample_local_logo", d["name"], "Review permission and migrate only confirmed branding.")
            for i, info in sample["placeholders"].items():
                if info["role"] in ("footer", "number") and i not in used:
                    issue("missing_sample_field", {"idx": i, "role": info["role"]},
                          "Check whether sample footers and page fields are mandatory on this page.")
        row["template_check"]["footer_shapes"] = [s.shape_id for s in slide.shapes
                                                   if s.is_placeholder and tag(s) == PH.FOOTER]
        row["template_check"]["number_fields"] = [s.shape_id for s in slide.shapes
                                   if s._element.xpath(".//a:fld[@type='slidenum']")]
        by_id = {}
        for entry, raw in zip(rec["objects"], blocks(plan, step, n)):
            by_id[entry["id"]] = (entry["role"], raw)
            if "caption_id" in entry:
                by_id[entry["caption_id"]] = ("caption", {})
        ordinal = defaultdict(int)
        shape_by_id = {s.shape_id: s for s in slide.shapes}
        for obj in row["shapes"]:
            sid = obj["id"]
            s = shape_by_id[sid]
            role, block = by_id.get(sid, ("unknown", {}))
            box = obj.get("box")
            obj.update(role=role, template_key=key)
            if not box or min(box[2:]) <= 0:
                continue
            def warn(code, detail, advice):
                issue(code, detail, advice, sid)
            if not contains([0,0,*canvas], box):
                warn("out_of_bounds", box, "Place the full object within the visible canvas.")
            for d in flags["reserved"]:
                if d["kind"] != role and intersects(box, d["box"]):
                    warn("reserved_overlap", d, "Move content outside the reserved region.")
            if "copy" in block:
                suspect = (role in ("logo","decoration","special") or re.search(
                    r"logo|标志|校徽|徽标", s.name, re.I) or not (s.has_chart or s.has_table or
                    s._element.tag.endswith("}pic") or (s.has_text_frame and s.text.strip())))
                allowed = bool(block.get("authorized"))
                flags["transfers"].append(dict(shape=sid, source=block["copy"],
                    special_candidate=bool(suspect), authorization=block.get("authorized")))
                if suspect and not allowed:
                    warn("check_transfer", block["copy"], "Confirm authorization or remove this special object.")
            sample_ph = sample["placeholders"].get(str(obj.get("ph"))) if sample else None
            if s.is_placeholder:
                base_box = rect(matching(s, target))
                obj["target_box"] = base_box
                obj["sample_box"] = sample_ph.get("box") if sample_ph else None
                if not base_box:
                    warn("unresolved_placeholder", obj["ph"], "Verify layout geometry and anchor bounds.")
                elif not contains(base_box, box):
                    warn("outside_placeholder", base_box, "Check whether the explicit geometry was approved.")
            if s.has_table:
                obj["table"] = table_check(s, floors.get("table", 12), warn)
            if s.has_chart or s.has_table or s._element.tag == qn("p:pic"):
                media = obj["media"] = media_check(s, block, canvas, start, warn)
                if media.get("chart_font_pt") and min(media["chart_font_pt"]) < floors.get("chart", 11):
                    warn("small_chart_type", media["chart_font_pt"], "Inspect legend, axis labels and units.")
            if not s.has_text_frame or not s.text.strip():
                continue
            style = obj["style"] = typography(s, layout, role, config["output_theme"])
            check = obj["fit"] = fit(s.text, style, box)
            if check["overflow"]:
                warn("estimated_overflow", check, HINT)
            if style["pt_range"][0] < floors.get(role, floors["body"]):
                warn("small_text", {"range": style["pt_range"], "minimum": floors.get(role, floors["body"])},
                     "Increase type size and reflow within the approved master.")
            substitutions = list(font_substitutions(check, style))
            if substitutions:
                warn("font_fallback_candidate", substitutions, "Compare PDF fonts and glyphs; aliases may be equivalent.")
            if role == "number" and sid not in flags["number_fields"]:
                warn("static_page_number", s.text, "Restore a slidenum field and confirm the exported number.")
            if sample_ph:
                changes = {}
                if sample_ph.get("box") and displacement(box, sample_ph["box"]) > .04:
                    changes["sample_box"] = sample_ph["box"]
                if sample_ph.get("style"):
                    changes.update(mismatch(style, sample_ph["style"], ("pt","latin","ea","color","alignment")))
                if changes:
                    obj["sample_differences"] = changes
                    warn("sample_difference", changes, "Confirm local overrides against the target sample.")
            slot = obj.get("ph")
            if slot is None:
                ordinal[role] += 1
                slot = f"manual-{ordinal[role]}"
            group = (key, role, slot) if role not in ("footer", "number") else ("deck", role)
            ref_n, ref_box, ref_style = cross.setdefault(group, (n, box, style))
            delta = mismatch(style, ref_style, ("pt_range","latin","ea","bold","alignment","color","spacing",
                                                "before","after","margins_pt","indent_pt"))
            if displacement(box, ref_box) > .04:
                delta["box"] = dict(expected=ref_box, observed=box)
            if delta:
                warn("cross_page_drift", dict(reference_page=ref_n, role=role, changes=delta),
                     "Align comparable slots or document the layout-specific exception.")
    for field in ("footer_shapes", "number_fields"):
        marked = [p["page"] for p in pages[1:] if p["template_check"][field]]
        if not marked:
            continue
        for page, step in zip(pages[1:], plan["slides"][1:]):
            role = "footer" if field == "footer_shapes" else "number"
            if page["page"] not in marked and step.get(role) is not False:
                page["review"].append(f"Check omitted {role} relative to other pages")
                deviations.append(dict(page=page["page"], shape=None, code="field_gap",
                    evidence={"role":role,"present_on":marked},
                    suggestion="Apply the same field or explicitly mark this page as exempt."))
    for page, slide in zip(pages, prs.slides):
        pairs = [(s.shape_id, rect(s)) for s in slide.shapes if rect(s)]
        for i, (sid, a) in enumerate(pairs):
            for oid, b in pairs[i+1:]:
                if intersects(a, b, .025):
                    deviations.append(dict(page=page["page"], shape=sid, code="overlap", evidence={"other": oid},
                                           suggestion="Rebalance the two regions. " + HINT))
    return dict(templates=templates, repairs=repairs, deviations=deviations, minimum_points=floors)
