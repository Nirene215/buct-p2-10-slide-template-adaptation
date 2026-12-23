"""Reopen saved output, trace template relationships, and check the page ledger."""
import argparse
import hashlib
import json
import platform
import posixpath
import re
import sys
import unicodedata
import zipfile
from copy import deepcopy
from itertools import combinations
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

import pptx
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

from common import VERSION, digest, load, open_deck, read_json, save_json
from compose import geometry, idx, inches, tag


def package_check(path, errors, review):
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if len(names) != len(z.namelist()):
            errors.append("Duplicate part names")
        if z.testzip():
            errors.append("ZIP CRC failure")
        for rel in sorted(n for n in names if n.endswith(".rels")):
            root = ET.fromstring(z.read(rel))
            folder = posixpath.dirname(posixpath.dirname(rel))
            for e in root:
                if e.get("TargetMode") == "External":
                    review.append(f"External reference {rel} {e.get('Id')} (not followed)")
                    continue
                raw = e.get("Target").split("#")[0]
                path = posixpath.normpath(posixpath.join(folder, raw)).lstrip("/")
                if path not in names and unquote(path) not in names:
                    errors.append(f"Missing {path} from {rel}")


def chain(layout):
    master = layout.slide_master
    def record(part):
        return {"part": str(part.partname), "sha256": hashlib.sha256(part.blob).hexdigest()}
    return {"layout": record(layout.part), "master": record(master.part),
            "theme": record(master.part.part_related_by(RT.THEME))}


def equal_text(a, b):
    return str(a).replace("\r\n", "\n").strip() == str(b).strip()


def migration_check(original, shape, errors, review):
    def fingerprint(s):
        if s.has_table:
            return ("table", [[c.text for c in r.cells] for r in s.table.rows])
        if s.has_chart:
            chart = s.chart.part
            return ("chart", chart.blob, sorted(r.target_part.blob for r in chart.rels.values()
                                               if not r.is_external and r.reltype == RT.PACKAGE))
        if s._element.tag.endswith("}pic"):
            from pptx.oxml.ns import qn
            refs = s._element.xpath(".//*[@r:embed]")
            return ("picture", [s.part.related_part(x.get(qn("r:embed"))).blob for x in refs])
        if s.has_text_frame:
            return ("text", s.text)
        return None
    before = fingerprint(original)
    if before is None:
        review.append(f"Review source object {original.shape_id} manually")
    elif before != fingerprint(shape):
        errors.append(f"Migrated {before[0]} differs from source in shape {shape.shape_id}")


def check_content(shape, block, errors, review, start):
    ident = shape.shape_id
    if "text" in block:
        val = block["text"]
        text = "\n".join(map(str, val)) if isinstance(val, list) else val
        if not shape.has_text_frame or not equal_text(shape.text, text):
            errors.append(f"Text differs for shape {ident}")
    elif "table" in block:
        rows = [["" if v is None else str(v) for v in row] for row in block["table"]]
        if not shape.has_table or [[c.text for c in r.cells] for r in shape.table.rows] != rows:
            errors.append(f"Table differs for shape {ident}")
    elif "chart" in block:
        data = block["chart"]
        if not shape.has_chart:
            errors.append(f"Missing native chart {ident}")
            return
        series = [(s.name, list(s.values)) for s in shape.chart.series]
        cats = [str(c.label) for c in shape.chart.plots[0].categories]
        if series != list(data["series"].items()) or cats != list(map(str, data["categories"])):
            errors.append(f"Chart values/labels differ for shape {ident}")
    elif "copy" in block:
        sn, sid = block["copy"]
        src = next((s for s in start.slides[sn-1].shapes if s.shape_id == sid), None)
        if src is None:
            errors.append(f"Source shape {sn}/{sid} not found")
        else:
            migration_check(src, shape, errors, review)
    elif "image" in block and shape._element.tag.split("}")[-1] != "pic":
        errors.append(f"Expected image {ident}")
    if shape.has_chart:
        chart = shape.chart.part
        workbooks = [r.target_part for r in chart.rels.values() if not r.is_external and r.reltype == RT.PACKAGE]
        if not workbooks:
            review.append(f"Chart {ident} lacks an embedded workbook")


def shape_check(slide, rec, page_blocks, canvas, errors, review, start, incomplete):
    res, boxes, seen = [], [], set()
    lookup = {s.shape_id: s for s in slide.shapes}
    if len(lookup) != len(slide.shapes):
        errors.append("Duplicate shape id")
    if len(rec["objects"]) != len(page_blocks):
        errors.append("Block count differs")
    for block, item in zip(page_blocks, rec["objects"]):
        sid = item["id"]
        if sid not in lookup:
            errors.append(f"Missing shape {sid}")
            continue
        s = lookup[sid]
        try:
            if item["ph"] != (idx(s) if s.is_placeholder else None):
                errors.append(f"Placeholder link changed for shape {sid}")
            check_content(s, block, errors, review, start)
            if item.get("caption_id"):
                cap = lookup.get(item["caption_id"])
                label = block.get("caption", "")
                text = label["text"] if isinstance(label, dict) else label
                if cap is None or not equal_text(cap.text, text):
                    errors.append(f"Caption differs for shape {sid}")
        except Exception as exc:
            incomplete("content", exc, sid)
    for s in slide.shapes:
        entry = {"id": s.shape_id, "native": s._element.tag.split("}")[-1]}
        res.append(entry)
        try:
            if s.has_chart or s.has_table:
                entry["native"] = "chart" if s.has_chart else "table"
            if s.is_placeholder:
                p = slide.slide_layout.placeholders.get(idx=idx(s))
                if p is None or tag(p) != tag(s) or idx(s) in seen:
                    errors.append(f"Broken/duplicate placeholder binding {idx(s)}")
                seen.add(idx(s))
                entry.update(ph=idx(s), type=tag(s).name,
                             inherits_box=not bool(s._element.xpath("./p:spPr/a:xfrm|./p:xfrm")))
            if s.has_text_frame:
                entry["text"] = s.text if s._element.xpath("./p:txBody") else ""
        except Exception as exc:
            incomplete("shape metadata", exc, s.shape_id)
        try:
            coords = geometry(s)
        except Exception as exc:
            incomplete("geometry", exc, s.shape_id)
            continue
        if None in coords:
            review.append(f"Cannot resolve box of shape {s.shape_id}")
            continue
        box = entry["box"] = inches(coords)
        x, y, w, h = box
        if min(x, y) < -.01 or x+w > canvas[0]+.01 or y+h > canvas[1]+.01 or min(w, h) <= 0:
            review.append(f"Outside canvas or empty shape {s.shape_id}")
        boxes.append((s.shape_id, x, y, x+w, y+h))
    for a, b in combinations(boxes, 2):
        if min(a[3], b[3])-max(a[1], b[1]) > .025 and min(a[4], b[4])-max(a[2], b[2]) > .025:
            review.append(f"Inspect overlap between shapes {a[0]} and {b[0]}")
    return res


def pdf_index(plan, files, inputs, review):
    """Use only extracts of the exact PDF whose checksum was recorded at build time."""
    if not plan.get("inventory"):
        return {}
    inventory = files[plan["inventory"]]
    indexed = {}
    for item in read_json(inventory)["files"]:
        if item.get("kind") != ".pdf" or not item.get("text"):
            continue
        scan = (inventory.parent / item["dir"] / item["text"]).resolve()
        if not scan.is_relative_to(inventory.parent) or not scan.is_file():
            review.append(f"PDF extract unavailable: {item['input']}")
            continue
        keys = [k for k, p in files.items() if p == Path(item["input"]).resolve()
                and inputs.get(k, {}).get("sha256") == item.get("sha256")]
        if not keys:
            continue
        segments = re.split(r"^===== PDF p\.(\d+) =====\r?$", scan.read_text(encoding="utf-8"), flags=re.M)
        pages = {int(n): text for n, text in zip(segments[1::2], segments[2::2])}
        for key in keys:
            indexed[key] = pages
    return indexed


def compact(text):
    return "".join(unicodedata.normalize("NFKC", text).split())


def audit(plan, files, path, evidence):
    from build import blocks
    errors, review, pages, deviations = [], [], [], []
    package_check(path, errors, review)
    template = open_deck(files[plan["template"]])
    prs = open_deck(path)
    sha = digest(path)
    if sha != evidence["deck_sha256"]:
        errors.append("Output differs from recorded build")
    if evidence["plan"] != plan:
        errors.append("Plan differs from recorded build")
    for key, f in files.items():
        if digest(f) != evidence["inputs"].get(key, {}).get("sha256"):
            errors.append(f"Input changed: {key}")
    count = len(prs.slides)
    if count != len(plan["slides"]) or count != len(evidence["pages"]):
        errors.append("Plan, evidence and deck differ in length")
    if plan.get("slide_count") is not None and count != plan["slide_count"]:
        errors.append("Wrong slide count for declared constraint")
    if not plan.get("audience") or "case_id" not in plan:
        review.append("Missing audience or case_id")
    dims = inches((prs.slide_width, prs.slide_height))
    if dims != inches((template.slide_width, template.slide_height)):
        errors.append("Page size changed")
    total = 0
    start = open_deck(files[plan["source_deck"]]) if plan.get("source_deck") else None
    start_count = len(start.slides) if start is not None else 0
    pdfs = pdf_index(plan, files, evidence["inputs"], review)
    covered, titles = set(), {}
    for n, (slide, step, rec) in enumerate(zip(prs.slides, plan["slides"], evidence["pages"]), 1):
        ee, rr = [], list(rec.get("warnings", []))
        def incomplete(stage, exc, sid=None):
            rr.append(f"Cannot verify {stage} for shape {sid}" if sid is not None else f"Cannot verify {stage}")
            deviations.append(dict(page=n, shape=sid, code="audit_incomplete",
                evidence={"stage": stage, "reason": f"{type(exc).__name__}: {exc}"},
                suggestion="Check the unverified content against the source and rendered page."))
        for key in ("role", "claim", "notes", "sources"):
            if not step.get(key):
                rr.append(f"Missing {key}")
        if "uncertainty" not in step:
            rr.append("Uncertainty not assessed")
        checked = []
        for source in step.get("sources", []):
            if not isinstance(source, dict) or source.get("file") not in files or not all(
                    source.get(k) for k in ("locator", "evidence")):
                rr.append(f"Unresolved source {source}")
            elif source.get("quote") and files[source["file"]].suffix.lower() in (".txt", ".md"):
                text = files[source["file"]].read_text(encoding="utf-8-sig")
                if source["quote"] not in text:
                    rr.append(f"Quote not found at {source['locator']}")
                else:
                    checked.append(source["locator"])
            elif files[source["file"]].suffix.lower() == ".pdf" and source.get("quote"):
                excerpt = pdfs.get(source["file"], {}).get(source.get("pdf_page"))
                if not excerpt:
                    rr.append(f"Cannot verify PDF quote at {source['locator']}; check page and inventory")
                elif compact(source["quote"]) not in compact(excerpt):
                    rr.append(f"PDF quote not found at {source['locator']}")
                else:
                    checked.append(source["locator"])
        if start_count and not step.get("changes"):
            rr.append("Missing adaptation record")
        for sid in step.get("from_slides", []):
            if not 1 <= sid <= start_count:
                ee.append(f"Invalid source slide {sid}")
            covered.add(sid)
        for b in step.get("blocks", []):
            if "copy" in b:
                covered.add(b["copy"][0])
        seconds = step.get("seconds", 0)
        if not isinstance(seconds, (int, float)) or seconds < 0:
            ee.append("Invalid seconds")
        else:
            total += seconds
        if step.get("notes"):
            frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
            if frame is None or not equal_text(frame.text, step["notes"]):
                ee.append("Speaker notes absent or changed")
        m, l = map(int, step["layout"].split(":"))
        actual = {}
        try:
            actual = chain(slide.slide_layout)
            expected = chain(template.slide_masters[m].slide_layouts[l])
            if expected != actual:
                ee.append("Layout, master or theme differs from template")
                deviations.append(dict(page=n, shape=None, code="chain_mismatch",
                    evidence={"expected": expected, "observed": actual},
                    suggestion="Restore the declared layout, master and theme from the target template."))
        except Exception as exc:
            incomplete("layout, master and theme", exc)
        try:
            shapes = shape_check(slide, rec, list(blocks(plan, step, n)), dims, ee, rr, start, incomplete)
        except Exception as exc:
            incomplete("shape inventory", exc)
            shapes = []
        for obj in rec["objects"]:
            if obj["role"] == "title":
                signature = (obj["box"], obj.get("pt"))
                if titles.setdefault(step["layout"], signature) != signature:
                    rr.append("Title placement/size differs on same layout")
        if not any("ph" in s for s in shapes):
            rr.append("No used placeholder; justify manual placement")
        pages.append(dict(page=n, layout=step["layout"], chain=actual, shapes=shapes,
                          matched_quotes=checked, errors=ee, review=rr))
    if plan.get("duration_seconds") is not None and total > plan["duration_seconds"]:
        errors.append("Planned duration exceeds limit")
    if plan.get("duration_seconds") and any(not s.get("seconds") for s in plan["slides"]):
        review.append("Missing or zero talk time; verify silent/backup pages")
    omitted = set(range(1, start_count+1)) - covered
    explained = {int(k) for k, v in plan.get("omissions", {}).items() if v}
    if omitted - explained:
        review.append(f"Unmapped source pages {sorted(omitted - explained)}")
    if explained - omitted:
        review.append(f"Recheck omission records {sorted(explained - omitted)}")
    extra = dict(templates={}, minimum_points={})
    try:
        from layout_guard import analyze_layouts
        candidate_pages, candidate_findings = deepcopy(pages), list(deviations)
        result = analyze_layouts(plan, template, prs, candidate_pages, evidence, start, dims,
                                 blocks, candidate_findings)
        # Reject unrepresentable extension values before committing any annotations.
        json.dumps([result, candidate_pages, candidate_findings], allow_nan=False)
        extra, pages, deviations = result, candidate_pages, candidate_findings
    except Exception as exc:
        review.append(f"Layout audit incomplete: {type(exc).__name__}: {exc}")
        deviations.append(dict(page=None, shape=None, code="layout_audit_incomplete",
            evidence=review[-1], suggestion="Review template inheritance and page geometry manually."))
    # Keep the v3 report even when a supplemental inspector cannot measure a page.
    if extra["templates"]:
        for module, name in (("template_checks", "template_trace"), ("content_checks", "content")):
            try:
                data = __import__(module).analyze(plan, files, prs, pages, evidence, start)
                json.dumps(data, allow_nan=False)
                extra[name] = data
                for d in data["findings"]:
                    n = d["page"]
                    dest = pages[n-1]["review"] if n and 1 <= n <= len(pages) else review
                    dest.append(d["code"] + (f" #{d['shape']}" if d.get("shape") else ""))
                    deviations.append(d)
            except Exception as exc:
                reason = f"{name} incomplete: {type(exc).__name__}: {exc}"
                review.append(reason)
                deviations.append(dict(page=None, shape=None, code=name+"_incomplete", evidence=reason,
                                       suggestion="Resolve the inspector failure before delivery."))
    status = ("failed" if errors or any(p["errors"] for p in pages) else
              "review" if review or any(p["review"] for p in pages) else "ok")
    return dict(status=status, scope="OOXML, plan and local source checks", version=VERSION, audit_version=4,
                python=platform.python_version(), python_pptx=pptx.__version__, case_id=plan.get("case_id"),
                deck_sha256=sha, canvas_inches=dims, slides=count, seconds=total, source_pages=start_count,
                mapped=sorted(covered), errors=errors, review=review, pages=pages,
                deviations=deviations, **extra)


def save_report(out, report):
    trace = dict(report.get("template_trace") or {"pages": [], "incomplete": True})
    trace.update(deck_sha256=report["deck_sha256"], case_id=report["case_id"],
                 chains=[{"page": p["page"], "layout": p["layout"], **p["chain"]} for p in report["pages"]])
    save_json(out / "template_trace.json", trace)
    save_json(out / "audit.json", report)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("plan")
    parser.add_argument("output")
    args = parser.parse_args()
    plan, paths, deck = load(args.plan, args.output)
    report = audit(plan, paths, deck, read_json(deck.parent / "evidence.json"))
    save_report(deck.parent, report)
    for p in [report, *report["pages"]]:
        for k in ("errors", "review"):
            for item in p[k]:
                print(p.get("page", "deck"), k, item)
    print(report["status"])
    sys.exit(int(report["status"] == "failed"))
