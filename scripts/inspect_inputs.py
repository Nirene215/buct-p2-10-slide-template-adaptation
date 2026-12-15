#!/usr/bin/env python3
"""Read actual inputs, leaving an ordered, hash-addressed evidence index."""
import argparse
import hashlib
import json
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET


def write_json(path, obj):
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2, allow_nan=False) + "\n",
                    encoding="utf-8")


def sha256(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def inspect_pdf(path, folder, entry):
    issues = entry["issues"]
    pages = []
    failures = []
    if shutil.which("pdftotext"):
        try:
            run = subprocess.run(["pdftotext", "-enc", "UTF-8", "-layout", str(path), "-"],
                                 capture_output=True, timeout=85, check=True)
            pages = run.stdout.decode("utf-8").split("\f")
            if not pages[-1].strip():
                pages.pop()
            if run.stderr:
                issues.append(run.stderr.decode("utf-8", "replace")[:400])
            entry["tool"] = "pdftotext -layout"
            version = subprocess.run(["pdftotext", "-v"], capture_output=True, timeout=5)
            version_text = (version.stdout + version.stderr).decode("utf-8", "replace").strip()
            if version_text:
                entry["version"] = version_text.splitlines()[0]
        except subprocess.CalledProcessError as exc:
            failures.append(exc.stderr.decode("utf-8", "replace")[:400])
        except Exception as exc:
            failures.append(str(exc))
    if not pages:
        try:
            import fitz
            with fitz.open(str(path)) as doc:
                pages = [p.get_text("text", sort=True) for p in doc]
            entry["tool"] = f"PyMuPDF {fitz.VersionBind}"
        except Exception as exc:
            failures.append(str(exc))
    if not pages:
        try:
            import pypdf
            reader = pypdf.PdfReader(str(path))
            for i, page in enumerate(reader.pages, 1):
                try:
                    pages.append(page.extract_text() or "")
                except Exception as exc:
                    issues.append(f"p.{i}: {exc}")
                    pages.append("")
            entry["tool"] = f"pypdf {pypdf.__version__}"
        except Exception as exc:
            issues.append(str(exc))
    if failures:
        entry["fallback_reasons"] = failures
    if not pages:
        raise RuntimeError("No pages extracted. Check PDF, permissions and installed PDF readers.")
    sparse = []
    with (folder / "pages.txt").open("w", encoding="utf-8") as out:
        for i, page in enumerate(pages, 1):
            out.write(f"\n===== PDF p.{i} =====\n{page.rstrip()}\n")
            if sum(c.isalnum() for c in page) < 30 or "\ufffd" in page or "\x00" in page:
                sparse.append(i)
    entry.update(pages=len(pages), text="pages.txt", review_pages=sparse)
    if sparse:
        issues.append("Sparse or undecodable text on review_pages. Render and inspect, OCR if necessary.")


NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


def local(tag):
    return tag.split("}")[-1]


def inches(value):
    return round(value / 914400, 4) if value is not None else None


def theme(master):
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    part = master.part.part_related_by(RT.THEME)
    xml = ET.fromstring(part.blob)
    data = {"part": str(part.partname), "name": xml.get("name"), "colors": {}, "fonts": {}}
    for item in xml.findall("a:themeElements/a:clrScheme/*", NS):
        if len(item):
            data["colors"][local(item.tag)] = item[0].get("lastClr") or item[0].get("val")
    for family in ("majorFont", "minorFont"):
        font = xml.findall(f"a:themeElements/a:fontScheme/a:{family}/*", NS)
        data["fonts"][family] = {x.get("script", local(x.tag)): x.get("typeface")
                                 for x in font if x.get("typeface")}
    mapping = master._element.find("p:clrMap", NS)
    data["color_map"] = dict(mapping.attrib) if mapping is not None else {}
    data["level1_pt"] = {}
    for style in master._element.findall("p:txStyles/*", NS):
        node = style.find("a:lvl1pPr/a:defRPr", NS)
        if node is not None and node.get("sz"):
            data["level1_pt"][local(style.tag)] = int(node.get("sz")) / 100
    return data


def chart_data(chart):
    # Keep indices and blanks. Unordered sparse caches cannot be zipped safely.
    xml = ET.fromstring(chart.part.blob)
    items = []
    for series in xml.findall(".//c:ser", NS):
        series_data = {}
        for child in series:
            role = local(child.tag)
            if role in {"tx", "cat", "val", "xVal", "yVal", "bubbleSize"}:
                def indexed(el):
                    return {pt.get("idx"): pt.findtext("c:v", None, NS)
                            for pt in el.findall(".//c:pt", NS)}
                levels = child.findall(".//c:lvl", NS)
                points = [indexed(level) for level in levels] if levels else indexed(child)
                series_data[role] = {"formula": child.findtext(".//c:f", None, NS),
                                     "literal": child.findtext("c:v", None, NS), "cache": points}
        items.append(series_data)
    title = "".join(t.text or "" for t in xml.findall("c:chart/c:title//a:t", NS))
    return {"part": str(chart.part.partname), "title": title, "series": items}


def image_links(shape, folder, issues):
    refs = []
    for node in shape._element.iter():
        if local(node.tag) not in ("blip", "svgBlip"):
            continue
        for attr in ("embed", "link"):
            rid = node.get("{" + NS["r"] + "}" + attr)
            if not rid:
                continue
            rel = shape.part.rels[rid]
            if rel.is_external:
                refs.append({"relationship": rid, "external": True})
                issues.append(f"{shape.part.partname} #{shape.shape_id}: external image {rid}, not fetched")
                continue
            part = rel.target_part
            if not part.content_type.startswith("image/"):
                continue
            blob = part.blob
            digest = hashlib.sha256(blob).hexdigest()
            suffix = Path(str(part.partname)).suffix.lower()
            if suffix not in {".jpg", ".jpeg", ".png", ".gif", ".tiff", ".tif", ".bmp",
                              ".webp", ".svg", ".emf", ".wmf"}:
                suffix = ".bin"
            media = f"media/{digest}{suffix}"
            (folder / "media").mkdir(exist_ok=True)
            (folder / media).write_bytes(blob)
            refs.append({"relationship": rid, "part": str(part.partname), "path": media,
                         "sha256": digest})
    return refs


def shapes(container, folder, issues):
    records = []
    for shape in container.shapes:
        record = {}
        records.append(record)
        try:
            record.update(id=shape.shape_id, name=shape.name,
                          type=str(shape.shape_type).split(" (")[0])
            if shape.is_placeholder:
                ph = shape.placeholder_format
                record.update(idx=ph.idx, ph=str(ph.type).split(" (")[0])
            try:
                record["box"] = [inches(x) for x in (shape.left, shape.top, shape.width, shape.height)]
            except Exception as exc:
                record["geometry_warning"] = str(exc)
                issues.append(f"{shape.part.partname} #{shape.shape_id}: geometry unresolved")
            if hasattr(shape, "shapes"):
                record["children"] = shapes(shape, folder, issues)
                continue
            if shape.has_text_frame:
                record["text"] = shape.text
            if shape.has_table:
                record["table"] = [[cell.text for cell in row.cells] for row in shape.table.rows]
            if shape.has_chart:
                record["chart"] = chart_data(shape.chart)
            refs = image_links(shape, folder, issues)
            if refs:
                record["images"] = refs
                crop = shape._element.find(".//a:srcRect", NS)
                if crop is not None:
                    record["crop_xml"] = dict(crop.attrib)
            alt = shape._element.find("./*/p:cNvPr", NS)
            if alt is not None and alt.get("descr"):
                record["alt"] = alt.get("descr")
        except Exception as exc:
            record["error"] = str(exc)
            issues.append(f"{container.part.partname} #{record.get('id')}: {exc}")
    return records


def dump_shapes(items, out, layout=False, pad=""):
    for s in items:
        tag = f"idx={s['idx']} {s['ph']}" if "idx" in s else s.get("type", "?")
        out.write(f"{pad}#{s.get('id')} {tag} {s.get('box')} {s.get('name', '')}")
        if s.get("text") and (not layout or "idx" not in s):
            out.write(" | " + s["text"])
        out.write("\n")
        for key in ("images", "table", "chart", "alt", "error"):
            if key in s:
                out.write(f"{pad}  {key} " + json.dumps(s[key], ensure_ascii=False) + "\n")
        dump_shapes(s.get("children", []), out, layout, pad + "  ")


def inspect_deck(path, folder, entry):
    import collections.abc
    import pptx
    from pptx.package import Package
    issues = entry["issues"]
    pres = Package.open(str(path)).main_document_part.presentation
    size = [inches(pres.slide_width), inches(pres.slide_height)]
    deck = {"size_inches": size, "masters": [], "slides": []}
    keys = {}
    with (folder / "layouts.txt").open("w", encoding="utf-8") as out:
        out.write(f"Size {size} in. Boxes [x,y,w,h] in. M:L zero-based. #shapeId, idx=placeholder.\n")
        for mi, master in enumerate(pres.slide_masters):
            m = {"master": mi, "name": master.name, "part": str(master.part.partname),
                 "shapes": shapes(master, folder, issues), "layouts": []}
            deck["masters"].append(m)
            out.write(f"\nMASTER {mi} {master.name} {m['part']}\n")
            try:
                t = m["theme"] = theme(master)
                out.write(f"{t['name']} {t['colors']} {t['color_map']} {t['level1_pt']}\n")
                for family, fonts in t["fonts"].items():
                    hints = {k: v for k, v in fonts.items() if k in {"latin", "ea", "Hans", "Hant"}}
                    out.write(f"{family} {hints}\n")
            except Exception as exc:
                issues.append(f"master {mi} theme: {exc}")
            dump_shapes(m["shapes"], out, layout=True)
            for li, layout in enumerate(master.slide_layouts):
                key = f"{mi}:{li}"
                part = str(layout.part.partname)
                keys[part] = key
                info = {"layout": key, "name": layout.name, "part": part,
                        "shapes": shapes(layout, folder, issues)}
                m["layouts"].append(info)
                out.write(f"\nLAYOUT {key} {layout.name} {part}\n")
                dump_shapes(info["shapes"], out, layout=True)
    # Accessing pres.slides renumbers part names in memory. Read actual package identities first.
    slide_ids = pres._element.find("p:sldIdLst", NS)
    with (folder / "slides.txt").open("w", encoding="utf-8") as out:
        for i, sid in enumerate([] if slide_ids is None else slide_ids.findall("p:sldId", NS), 1):
            row = {"page": i, "slide_id": int(sid.get("id"))}
            deck["slides"].append(row)
            try:
                slide = pres.part.related_part(sid.get("{" + NS["r"] + "}id")).slide
                row.update(part=str(slide.part.partname),
                           hidden=slide._element.get("show") in ("0", "false"),
                           shapes=shapes(slide, folder, issues))
                if slide.has_notes_slide:
                    frame = slide.notes_slide.notes_text_frame
                    row["notes"] = frame.text if frame is not None else None
                row["layout_part"] = str(slide.slide_layout.part.partname)
                row["layout"] = keys.get(row["layout_part"])
                if row["layout"] is None:
                    issues.append(f"slide {i}: layout is not listed by a master")
            except Exception as exc:
                row["error"] = str(exc)
                issues.append(f"slide {i}: {exc}")
            out.write(f"\n===== SLIDE {i}  id={row['slide_id']} layout={row.get('layout')} "
                      f"hidden={row.get('hidden')} =====\n")
            dump_shapes(row.get("shapes", []), out)
            if row.get("notes"):
                out.write("NOTES\n" + row["notes"] + "\n")
    if not keys:
        issues.append("No usable layout found")
    write_json(folder / "deck.json", deck)
    entry.update(tool=f"python-pptx {pptx.__version__}", size_inches=size, masters=len(deck["masters"]),
                 layouts=len(keys), slides=len(deck["slides"]), structure="deck.json",
                 layout_text="layouts.txt", slide_text="slides.txt")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workdir", type=Path)
    parser.add_argument("files", type=Path, nargs="+")
    args = parser.parse_args()
    work = args.workdir.resolve()
    reserved = {work / f"f{i:02d}" for i in range(1, len(args.files) + 1)}
    for path in map(Path.resolve, args.files):
        if path == work / "inventory.json" or reserved.intersection(path.parents):
            parser.error("An input overlaps the inspection output. Use a separate work directory.")
    work.mkdir(parents=True, exist_ok=True)
    index = {"python": platform.python_version(), "files": []}
    for i, src in enumerate(args.files, 1):
        path = src.resolve()
        folder = work / f"f{i:02d}"
        ext = path.suffix.lower()
        item = {"input": str(path), "dir": folder.name, "kind": ext, "issues": []}
        index["files"].append(item)
        try:
            item.update(bytes=path.stat().st_size, sha256=sha256(path))
            folder.mkdir(exist_ok=True)
            if ext == ".pdf":
                inspect_pdf(path, folder, item)
            elif ext in (".pptx", ".potx"):
                inspect_deck(path, folder, item)
            else:
                item["status"] = "indexed_only"
            item.setdefault("status", "review" if item["issues"] else "ok")
        except Exception as exc:
            item["status"] = "missing" if not path.is_file() else "failed"
            item["issues"].append(f"{type(exc).__name__}: {exc}")
        print(f"{folder.name} {item['status']} {src.name}")
        write_json(work / "inventory.json", index)
    return int(any(f["status"] in {"missing", "failed"} for f in index["files"]))


if __name__ == "__main__":
    sys.exit(main())
