"""Read-only measurements of saved slides against the template and source deck."""
import hashlib
import io
import math
import re
import shutil
import subprocess
from collections import defaultdict
from functools import lru_cache
from itertools import combinations

from PIL import Image, ImageFont
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.oxml.ns import qn

from compose import DEFAULT, TITLES, em_width, geometry, idx, inches, tag
from inspect_inputs import theme

LIMITS = dict(title=22, body=16, table=12, chart=11, number=9, footer=9, caption=12)
RESERVED = {PH.FOOTER: "footer", PH.SLIDE_NUMBER: "number", PH.HEADER: "header", PH.DATE: "date"}
EA = re.compile(r"[\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]")
HINT = ("Remove redundant wording, move secondary detail to notes, or use a larger slot "
        "on the same theme. Preserve evidence, units and minimum point sizes.")
MARK = re.compile(r"logo|标志|校徽|徽标|标识|watermark|水印|印章|signature|签名", re.I)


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
    for line in text.replace("\v", "\n").split("\n"):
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


def has_text(s):
    return s.has_text_frame and bool(s._element.xpath("./p:txBody")) and bool(s.text.strip())


def picture_id(s):
    refs = s._element.xpath(".//a:blip[@r:embed]")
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
        logo = bool(MARK.search(s.name or ""))
        kind = role or ("logo_candidate" if logo or picture and not background and box and
                        box[2]*box[3] < canvas[0]*canvas[1]*.07 else "decoration")
        out.append(dict(layer=scope, id=s.shape_id, name=s.name, kind=kind, box=box,
                        element=s._element.tag.split("}")[-1], image_sha256=picture_id(s),
                        placeholder=idx(s) if s.is_placeholder else None))
    return out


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
            if abs(data["aspect"]/ratio - 1) > .01 and not (
                    block.get("contain_visible") and s._element.tag == qn("p:pic")):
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
            sizes = [int(v)/100 for v in cell._tc.xpath(".//a:rPr/@sz|.//a:defRPr/@sz")]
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
        if has_text(s):
            rec["style"] = typography(s, page.slide_layout, role, palette)
        ph[str(idx(s))] = rec
    shapes = inspect_layer(page, f"sample {n}", canvas)
    return dict(page=n, placeholders=ph, local=[s for s in shapes if s["kind"] not in RESERVED.values()],
                master_shapes_visible=master_visible(page))


def snapshot(target, actual, template, canvas):
    def layers(layout):
        return (inspect_layer(layout.slide_master, "master", canvas)
                + inspect_layer(layout, "layout", canvas))
    palette = colors_fonts(target)
    samples = [sample_record(slide, n, palette, canvas)
               for n, slide in enumerate(template.slides, 1)
               if slide.slide_layout.part.partname == target.part.partname]
    expected, inherited = layers(target), layers(actual)
    output = colors_fonts(actual)
    return dict(name=target.name, target_theme=palette, output_theme=output,
                theme_match=output == palette, target_layers=expected, layer_match=expected == inherited,
                actual_differences=[] if expected == inherited else inherited, samples=samples)


def mismatch(style, baseline, keys):
    return {key: {"expected": baseline[key], "observed": style[key]}
            for key in keys if baseline[key] != style[key]}


def font_substitutions(check, style):
    for key, name in check["fonts"].items():
        requested = style.get(key)
        if not requested:
            yield {"script": key, "requested": None, "reason": "no resolved theme face"}
            continue
        if not name:
            continue
        if requested.casefold() not in [f.strip().casefold() for f in name.split(",")]:
            yield {"script": key, "requested": requested, "fontconfig": name}


def master_visible(slide):
    return all(layer._element.get("showMasterSp", "1").lower() not in ("false", "0")
               for layer in (slide, slide.slide_layout))


def reserved_zones(layers, plan, step, issue):
    # A layout placeholder supersedes its master counterpart. Avoid blocking both boxes.
    kinds = {d["kind"] for d in layers if d["layer"] == "layout" and d["box"]}
    result = [d for d in layers if d["kind"] != "decoration" and d["box"]
              and not (d["layer"] == "master" and d["kind"] in RESERVED.values()
                       and d["kind"] in kinds)]
    for scope, record in (("plan", plan), ("slide", step)):
        regions = record.get("reserved_boxes", [])
        for obj in regions if isinstance(regions, list) else [regions]:
            box = obj.get("box") if isinstance(obj, dict) else obj
            if (isinstance(box, list) and len(box) == 4 and
                    all(type(v) in (int, float) and math.isfinite(v) for v in box) and min(box[2:]) > 0):
                result.append(dict(layer=scope, kind="reserved", box=box))
            else:
                issue("invalid_reserved_box", {"scope": scope, "value": obj},
                      "Supply four inch values [left, top, width, height] with positive dimensions.")
    return result


def compare_template(slide, row, config, flags, issue):
    if not flags["theme_match"] or not flags["layer_match"]:
        # Media bytes can change while the original layout XML and relationship ids stay intact.
        row["errors"].append("Template decorations, theme colors or font references changed")
        issue("template_drift", {"layout": row["layout"], "layers": flags["layer_match"],
                                 "theme": flags["theme_match"]},
              "Restore approved master graphics, fonts, colors and their linked assets.")
    substitutions = slide._element.xpath("./p:clrMapOvr/a:overrideClrMapping")
    if substitutions:
        flags["slide_color_map"] = dict(substitutions[0].attrib)
        if flags["slide_color_map"] != config["target_theme"].get("color_map"):
            issue("local_color_map", flags["slide_color_map"],
                  "Compare the slide's color override with the approved template.")
    used = {str(i) for i in flags["bound_indices"]}
    sample = max(config["samples"], key=lambda a: len(used.intersection(a["placeholders"])), default=None)
    visible = flags["master_shapes_visible"]
    flags["sample"] = sample["page"] if sample else None
    if sample and visible != sample["master_shapes_visible"]:
        issue("sample_master_visibility", {"sample": flags["sample"], "observed": visible},
              "Check which master graphics the sample intentionally shows or hides.")
    if not visible and any(x["layer"] == "master" and x["kind"] in ("logo_candidate", "decoration")
                           for x in config["target_layers"]):
        issue("hidden_master_graphics", row["layout"], "Check showMasterSp and the template's branding.")
    if not sample:
        return {}
    page_images = {picture_id(s) for s in slide.shapes}
    for d in sample["local"]:
        shared = bool(d["image_sha256"] and d["image_sha256"] in page_images)
        flags["sample_local"].append(dict(id=d["id"], kind=d["kind"],
            disposition="matching image found" if shared else "sample-local only"))
        if d["kind"] == "logo_candidate" and not shared:
            issue("sample_local_logo", {"sample": flags["sample"], "id": d["id"], "name": d["name"]},
                  "Confirm whether this sample-local mark is required and authorized.")
    for i, info in sample["placeholders"].items():
        if info["role"] in ("footer", "number") and i not in used:
            issue("missing_sample_field", {"sample": flags["sample"], "idx": i, "role": info["role"]},
                  "Check whether this sample field is required on this page.")
    return sample["placeholders"]


def check_transfer(s, role, block, flags, start, warn):
    sn, sid = block["copy"]
    original = next((x for x in start.slides[sn-1].shapes if x.shape_id == sid), None) if start else None
    src_role = RESERVED.get(tag(original)) if original is not None and original.is_placeholder else None
    suspect = (src_role is not None or role in ("logo", "decoration", "special", "footer", "number")
               or MARK.search(s.name or "") or bool(s._element.xpath(".//a:fld"))
               or not (s.has_chart or s.has_table or s._element.tag == qn("p:pic") or has_text(s)))
    item = dict(shape=s.shape_id, source=block["copy"], name=s.name, source_field=src_role,
                special_candidate=bool(suspect), authorization=block.get("authorized"))
    flags["transfers"].append(item)
    if block.get("authorized") is False or (suspect and block.get("authorized") is not True):
        warn("check_transfer", item, "Confirm permission for this source object or omit it and rebuild.")


STYLE_KEYS = ("pt_range", "latin", "ea", "bold", "alignment", "color", "spacing",
              "before", "after", "margins_pt", "indent_pt", "wrap")


def compare_style(obj, style, sample_ph, group, cross, n, warn):
    box = obj["box"]
    if sample_ph:
        changes = {}
        if sample_ph.get("box") and displacement(box, sample_ph["box"]) > .04:
            changes["box"] = dict(expected=sample_ph["box"], observed=box)
        if sample_ph.get("style"):
            changes.update(mismatch(style, sample_ph["style"], STYLE_KEYS))
        if changes:
            obj["sample_differences"] = changes
            warn("sample_difference", changes, "Check local overrides against the selected template sample.")
    ref_n, ref_box, ref_style = cross.setdefault(group, (n, box, style))
    delta = mismatch(style, ref_style, STYLE_KEYS)
    if displacement(box, ref_box) > .04:
        delta["box"] = dict(expected=ref_box, observed=box)
    if delta:
        warn("cross_page_drift", dict(reference_page=ref_n, role=obj["role"], changes=delta),
             "Align comparable slots or document why this page is different.")


def inspect_shape(s, obj, block, flags, target, config, sample_ph, canvas, start, floors, warn):
    role = obj["role"]
    if "copy" in block:
        check_transfer(s, role, block, flags, start, warn)
    if role == "number" and obj["id"] not in flags["number_fields"]:
        warn("static_page_number", obj.get("text"), "Restore a slidenum field and confirm the exported number.")
    box = obj.get("box")
    if not box or min(box[2:]) <= 0:
        warn("unresolved_box", {"box": box}, "Check the frame and inherited dimensions in the exported page.")
        return
    if not contains([0, 0, *canvas], box):
        warn("out_of_bounds", box, "Place the full object within the visible canvas.")
    for d in flags["reserved"]:
        if d["kind"] != role and intersects(box, d["box"]):
            warn("reserved_overlap", d, "Move content outside the reserved region.")
    if s.is_placeholder:
        base_box = rect(matching(s, target))
        obj["target_box"] = base_box
        obj["sample_box"] = sample_ph.get("box") if sample_ph else None
        if not base_box:
            warn("unresolved_placeholder", obj.get("ph"), "Verify layout geometry and anchor bounds.")
        elif not contains(base_box, box):
            warn("outside_placeholder", {"expected": base_box, "observed": box},
                 "Check whether the explicit geometry was approved.")
    elif role in ("number", "footer"):
        warn("manual_field", role, "Verify the manual field against the corresponding layout placeholder.")
    if s.has_table:
        obj["table"] = table_check(s, floors["table"], warn)
    if s.has_chart or s.has_table or s._element.tag == qn("p:pic"):
        media = obj["media"] = media_check(s, block, canvas, start, warn)
        if media.get("chart_font_pt") and min(media["chart_font_pt"]) < floors["chart"]:
            warn("small_chart_type", media["chart_font_pt"], "Inspect legend, axis labels and units.")
    if not has_text(s):
        return
    style = obj["style"] = typography(s, s.part.slide.slide_layout, role, config["output_theme"])
    check = obj["fit"] = fit(s.text, style, box)
    if check["overflow"]:
        warn("estimated_overflow", check, HINT)
    floor = floors.get(role, floors["body"])
    if style["pt_range"][0] < floor:
        warn("small_text", {"range": style["pt_range"], "minimum": floor},
             "Increase type size and reflow within the approved master.")
    substitutions = list(font_substitutions(check, style))
    if substitutions:
        warn("font_fallback_candidate", substitutions,
             "Compare PDF fonts and glyphs. Font aliases may be equivalent.")


def analyze_page(plan, row, step, rec, template, slide, canvas, start, blocks,
                 templates, floors, cross, issue):
    n, key = row["page"], row["layout"]
    mid, lid = map(int, key.split(":"))
    layout = slide.slide_layout
    target = template.slide_masters[mid].slide_layouts[lid]
    # A tampered page can use a different actual layout under the same declared key.
    cache_key = key if layout.part.partname == target.part.partname else f"{key}@{layout.part.partname}"
    if cache_key not in templates:
        templates[cache_key] = snapshot(target, layout, template, canvas)
    config = templates[cache_key]
    flags = row["template_check"] = dict(
        template_key=cache_key, theme_match=config["theme_match"], layer_match=config["layer_match"],
        master_shapes_visible=master_visible(slide), reserved=reserved_zones(
            config["target_layers"], plan, step, issue),
        bound_indices=sorted(idx(s) for s in slide.placeholders), sample_local=[], transfers=[],
        footer_shapes=[], number_fields=[], sample=None)
    samples = compare_template(slide, row, config, flags, issue)
    by_id = {}
    for entry, raw in zip(rec["objects"], blocks(plan, step, n)):
        by_id[entry["id"]] = (entry["role"], raw)
        if "caption_id" in entry:
            by_id[entry["caption_id"]] = ("caption", {})
    ordinal = defaultdict(int)
    shape_by_id = {s.shape_id: s for s in slide.shapes}
    for obj in row["shapes"]:
        sid = obj["id"]
        role, block = by_id.get(sid, ("unknown", {}))
        obj.update(role=role, template_key=cache_key, page=n)
        def warn(code, detail, advice):
            issue(code, detail, advice, sid)
        try:
            s = shape_by_id[sid]
            if s._element.xpath(".//a:fld[@type='slidenum']"):
                flags["number_fields"].append(sid)
            if role == "footer" or (s.is_placeholder and tag(s) == PH.FOOTER):
                flags["footer_shapes"].append(sid)
            if sid not in by_id:
                warn("unplanned_object", {"name": s.name, "kind": obj["native"]},
                     "Verify the origin and approval of this object missing from the build record.")
            slot = obj.get("ph")
            sample_ph = samples.get(str(slot))
            if slot is None:
                ordinal[role] += 1
                slot = f"manual-{ordinal[role]}"
            inspect_shape(s, obj, block, flags, target, config, sample_ph, canvas, start, floors, warn)
            if "style" in obj:
                group = (key, role, slot) if role not in ("footer", "number") else ("deck", role)
                compare_style(obj, obj["style"], sample_ph, group, cross, n, warn)
        except Exception as exc:
            warn("shape_check_incomplete", {"kind": obj["native"], "reason": f"{type(exc).__name__}: {exc}"},
                 "Inspect this object and its source manually. Other objects are checked separately.")
    for a, b in combinations([obj for obj in row["shapes"] if obj.get("box")], 2):
        if intersects(a["box"], b["box"], .025):
            # v1 already adds the overlap to review. Keep the structured finding as well.
            issue("overlap", {"other": b["id"], "boxes": [a["box"], b["box"]]},
                  "Rebalance the two regions. " + HINT, a["id"])


def finding(row, deviations, code, detail, advice, sid=None):
    deviations.append(dict(page=row["page"], shape=sid, code=code, evidence=detail, suggestion=advice))
    if code != "overlap":
        row["review"].append(f"{code} #{sid}" if sid is not None else code)


def analyze_layouts(plan, template, prs, pages, evidence, start, canvas, blocks, deviations):
    """Annotate the audit only. Report unsupported values without changing the saved deck."""
    templates, cross = {}, {}
    floors = LIMITS.copy()
    overrides = plan.get("min_pt")
    if isinstance(overrides, dict):
        floors.update({k: v for k, v in overrides.items() if type(v) in (int, float)
                       and v > 0 and math.isfinite(v)})
    for role, minimum in {"title": 20, "body": 12, "caption": 10, "table": 12}.items():
        floors[role] = max(minimum, floors[role])
    for row, step, slide, rec in zip(pages, plan["slides"], prs.slides, evidence["pages"]):
        def issue(code, detail, advice, sid=None):
            finding(row, deviations, code, detail, advice, sid)
        try:
            analyze_page(plan, row, step, rec, template, slide, canvas, start, blocks,
                         templates, floors, cross, issue)
        except Exception as exc:
            row.setdefault("template_check", {})["incomplete"] = True
            issue("page_check_incomplete", {"layout": row["layout"], "reason": f"{type(exc).__name__}: {exc}"},
                  "Review the source layout, theme and exported page manually.")
    for field, role in (("footer_shapes", "footer"), ("number_fields", "number")):
        marked = [p["page"] for p in pages[1:] if p["template_check"].get(field)]
        if marked:
            for row, step in zip(pages[1:], plan["slides"][1:]):
                if row["page"] not in marked and step.get(role) is not False:
                    finding(row, deviations, "field_gap", {"role": role, "present_on": marked},
                            "Apply the same field or explicitly mark this page as exempt.")
    return dict(templates=templates, minimum_points=floors)


