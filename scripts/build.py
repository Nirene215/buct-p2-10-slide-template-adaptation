"""Compile a case-specific, evidence-backed plan into the actual target package."""
import argparse
import datetime as dt
import os
import sys
import tempfile
import uuid
from pathlib import Path

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Pt

from common import VERSION, digest, load, open_deck, save_json
from compose import (bind, check_text, drop, geometry, idx, inches,
                     put_text, slots, style_for, text_shape)
from native import transplant


def remove_examples(prs):
    refs = prs.slides._sldIdLst
    # Custom shows and sections can retain sample slide IDs, even with an empty slide list.
    stale = prs._element.xpath('./p:custShowLst|./p:extLst/p:ext[*[local-name()="sectionLst"]]')
    for node in stale:
        node.getparent().remove(node)
    old = list(refs)
    for node in old:
        rid = node.rId
        refs.remove(node)
        prs.part.drop_rel(rid)
    return len(old)


def refresh_metadata(prs):
    """Do not ship the template's example thumbnail, titles or stale page counts."""
    rels = prs.part.package._rels
    for r in list(rels.values()):
        if r.reltype == RT.THUMBNAIL:
            rels.pop(r.rId)
        elif r.reltype == RT.EXTENDED_PROPERTIES and not r.is_external:
            part = r.target_part
            root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False))
            counts = {"Slides": len(prs.slides), "HiddenSlides": 0,
                      "Notes": sum(s.has_notes_slide for s in prs.slides)}
            for node in list(root):
                if not isinstance(node.tag, str):
                    continue
                key = etree.QName(node).localname
                if key in counts:
                    node.text = str(counts[key])
                elif key in ("TitlesOfParts", "HeadingPairs", "Words", "Paragraphs", "TotalTime"):
                    root.remove(node)
            part.blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def put_table(slide, box, b, style, warnings):
    data = b["table"]
    if not data or not data[0] or any(not isinstance(r, list) or len(r) != len(data[0]) for r in data):
        raise ValueError("table requires rectangular rows with a header")
    nr, nc = len(data), len(data[0])
    shape = slide.shapes.add_table(nr, nc, *box)
    table = shape.table
    if "widths" in b:
        weights = b["widths"]
        if len(weights) != nc or min(weights) <= 0:
            raise ValueError("One positive width weight per column")
        for c, w in enumerate(weights):
            table.columns[c].width = round(box[2] * w / sum(weights))
    for r, row in enumerate(data):
        for c, value in enumerate(row):
            cell = table.cell(r, c)
            cell.margin_left = cell.margin_right = Pt(5)
            cell.margin_top = cell.margin_bottom = Pt(2)
            if value is None or value == "":
                cell.text = ""
                continue
            cell_style = {**style, **({"bold": True} if r == 0 else {})}
            lines = put_text(cell.text_frame, str(value), cell_style, True)
            if check_text(lines, cell_style["pt"], table.columns[c].width, table.rows[r].height):
                warnings.append(f"Check table fit in row {r+1}, column {c+1}")
    return shape


def put_chart(slide, box, spec, style):
    kind = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS}[spec["type"]]
    data = CategoryChartData()
    data.categories = spec["categories"]
    for name, values in spec["series"].items():
        if len(values) != len(spec["categories"]) or any(
                v is not None and type(v) not in (int, float) for v in values):
            raise ValueError("Each category requires one number or null in every series")
        data.add_series(name, values, number_format=spec.get("format", "General"))
    shape = slide.shapes.add_chart(kind, *box, data)
    chart = shape.chart
    chart.font.size = Pt(style["pt"])
    chart.has_legend = spec.get("legend", len(spec["series"]) > 1)
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    axis = chart.value_axis
    values = [v for series in spec["series"].values() for v in series if v is not None]
    if not values:
        raise ValueError("Cannot draw a chart without observations")
    if spec["type"] in ("bar", "column"):
        if min(values) >= 0:
            axis.minimum_scale = 0
        elif max(values) <= 0:
            axis.maximum_scale = 0
    if spec.get("unit"):
        axis.has_title = True
        axis.axis_title.text_frame.text = spec["unit"]
    if "format" in spec:
        axis.tick_labels.number_format = spec["format"]
    for key in ("minimum", "maximum"):
        if key in spec:
            setattr(axis, key + "_scale", spec[key])
    return shape


def picture(slide, box, path, warnings):
    from PIL import Image
    with Image.open(path) as im:
        w, h = im.size
        if im.getexif().get(274, 1) != 1:
            raise ValueError("Normalize EXIF orientation before placement")
    x, y, width, height = box
    scale = min(width / w, height / h)
    if 914400 / scale < 120:
        warnings.append(f"Check labels in {path.name} at {914400 / scale:.0f} effective ppi")
    w, h = round(w * scale), round(h * scale)
    return slide.shapes.add_picture(str(path), x + (width - w)//2, y + (height - h)//2, w, h)


def number_field(shape):
    r = shape._element.xpath(".//a:r")[0]
    r.tag = r.tag.replace("}r", "}fld")
    r.set("type", "slidenum")
    r.set("id", "{" + str(uuid.uuid4()).upper() + "}")


def blocks(plan, page, n):
    for role in ("title", "body"):
        if role in page:
            x = page[role]
            yield {"role": role, **(x if isinstance(x, dict) else {"text": x})}
    yield from page.get("blocks", [])
    for role in ("footer", "number"):
        val = page.get(role, plan.get(role))
        if val:
            args = val if isinstance(val, dict) else {"text": val}
            if role == "number":
                args = {**args, "text": str(n)}
            yield {"role": role, **args}


def place(slide, b, used, plan, paths, source, warnings):
    keys = [k for k in ("text", "image", "table", "chart", "copy") if k in b]
    if len(keys) != 1:
        raise ValueError("Each block must contain exactly one text/image/table/chart/copy")
    kind = keys[0]
    target_kind = kind
    if kind == "copy":
        sn, sid = b["copy"]
        if source is None or not 1 <= sn <= len(source.slides):
            raise ValueError(f"Invalid source_deck page {sn}")
        src = source.slides[sn-1]
        origin = next((s for s in src.shapes if s.shape_id == sid), None)
        if origin is None:
            raise ValueError(f"No shape {sid} on source page {sn}")
        target_kind = ("chart" if origin.has_chart else "table" if origin.has_table
                       else "text" if origin.has_text_frame else "image")
    role = b.get("role", "body" if kind == "text" else target_kind)
    ph, box = slots(slide, b, used, role, target_kind)
    ph_id = idx(ph) if ph is not None else None
    style = style_for(plan, b, role, ph is not None and kind == "text")
    caption = b.get("caption")
    if caption:
        cap = caption if isinstance(caption, dict) else {"text": caption}
        gap = Pt(4)
        height = Pt(cap.get("height_pt", 30))
        if height + gap >= box[3]:
            raise ValueError("Caption consumes entire slot")
        below = box[0], box[1]+box[3]-height, box[2], height
        box = (*box[:3], box[3]-height-gap)
        b = {**b, "box": inches(box)}
    if kind == "text":
        shape = text_shape(slide, ph, box, b, style, warnings)
        if role == "number":
            number_field(shape)
    else:
        if kind == "image":
            shape = picture(slide, box, paths[b[kind]], warnings)
        elif kind == "table":
            shape = put_table(slide, box, b, style, warnings)
        elif kind == "chart":
            shape = put_chart(slide, box, b[kind], style)
        else:
            shape = transplant(src, sid, slide, box)
            if b.get("contain_visible") and shape._element.tag.endswith("}pic"):
                # An opt-in repair for already-distorted source frames. Preserve crop and bytes.
                from pptx.oxml.ns import qn
                from PIL import Image
                from io import BytesIO
                rid = shape._element.xpath("./p:blipFill/a:blip")[0].get(qn("r:embed"))
                with Image.open(BytesIO(slide.part.related_part(rid).blob)) as im:
                    w, h = im.size
                w *= 1 - shape.crop_left - shape.crop_right
                h *= 1 - shape.crop_top - shape.crop_bottom
                if min(w, h) <= 0 or shape.rotation:
                    raise ValueError("Cannot safely contain rotated or invalid crop")
                scale = min(box[2]/w, box[3]/h)
                shape.width, shape.height = round(scale*w), round(scale*h)
                shape.left = box[0] + (box[2]-shape.width)//2
                shape.top = box[1] + (box[3]-shape.height)//2
        bind(shape, ph)
    if b.get("alt"):
        shape._element.xpath("./*/p:cNvPr")[0].set("descr", b["alt"])
    entry = dict(id=shape.shape_id, kind=kind, role=role, ph=ph_id, box=inches(geometry(shape)),
                 placement="anchor" if "anchor" in b else "manual" if ph is None else "placeholder")
    if kind == "text":
        entry["pt"] = style.get("pt", "inherited")
    if caption:
        style = style_for(plan, cap, "caption", False)
        caption_shape = text_shape(slide, None, below, cap, style, warnings)
        entry["caption_id"] = caption_shape.shape_id
    return entry


def compose(plan, paths):
    prs = open_deck(paths[plan["template"]])
    source = open_deck(paths[plan["source_deck"]]) if plan.get("source_deck") else None
    removed = remove_examples(prs)
    prs.core_properties.author = plan.get("author", "")
    prs.core_properties.last_modified_by = plan.get("author", "")
    prs.core_properties.title = plan.get("title", "")
    prs.core_properties.modified = dt.datetime.now(dt.timezone.utc)
    prs._element.set("firstSlideNum", "1")
    records = []
    for n, page in enumerate(plan["slides"], 1):
        try:
            m, l = map(int, str(page["layout"]).split(":"))
            if min(m, l) < 0:
                raise ValueError("Negative layout index")
            layout = prs.slide_masters[m].slide_layouts[l]
            slide = prs.slides.add_slide(layout)
            used, issues, objects = set(), [], []
            for b in blocks(plan, page, n):
                objects.append(place(slide, b, used, plan, paths, source, issues))
            for ph in list(slide.placeholders):
                if idx(ph) not in used:
                    drop(ph)
            if page.get("notes"):
                frame = slide.notes_slide.notes_text_frame
                if frame is None:
                    raise ValueError("Template has no usable notes body")
                frame.text = page["notes"]
            records.append(dict(page=n, layout_name=layout.name, objects=objects, warnings=issues))
        except Exception as exc:
            raise ValueError(f"Slide {n} ({page.get('layout')}): {exc}") from exc
    refresh_metadata(prs)
    return prs, removed, records


def build(plan_path, outdir):
    from audit import audit, save_report
    plan, files, dest = load(plan_path, outdir)
    dest.parent.mkdir(exist_ok=True, parents=True)
    inputs = {k: {"path": str(p), "sha256": digest(p)} for k, p in files.items()}
    prs, removed, records = compose(plan, files)
    evidence = dict(version=VERSION, case_id=plan.get("case_id"), inputs=inputs,
                    plan_sha256=digest(plan_path), plan=plan, removed_template_slides=removed,
                    pages=records, generated_utc=dt.datetime.now(dt.timezone.utc).isoformat())
    with tempfile.TemporaryDirectory(dir=dest.parent) as scratch:
        temp = Path(scratch) / dest.name
        prs.save(str(temp))
        evidence["deck_sha256"] = digest(temp)
        report = audit(plan, files, temp, evidence)
        os.replace(temp, dest)
    save_json(dest.parent / "evidence.json", evidence)
    save_report(dest.parent, report)
    print(f"{dest}  {len(records)} slides  {report['status']}. Check audit.json before rendering.")
    return 1 if report["status"] == "failed" else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("plan")
    parser.add_argument("output")
    args = parser.parse_args()
    try:
        sys.exit(build(args.plan, args.output))
    except Exception as exc:
        sys.exit(f"Build failed: {type(exc).__name__}: {exc}. Existing output may be stale.")
