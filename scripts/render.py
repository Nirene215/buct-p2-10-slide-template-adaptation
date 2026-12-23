"""Render a finished presentation and compare the resulting pages to its OOXML."""
import argparse
import hashlib
from importlib import metadata
import json
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
import tempfile
import time
import unicodedata
import xml.etree.ElementTree as ET
from zipfile import ZipFile


def sha(path):
    with path.open("rb") as src:
        digest = hashlib.sha256()
        for block in iter(lambda: src.read(1024 * 1024), b""):
            digest.update(block)
        return digest.hexdigest()


def resolve_part(z, part, relationship_id):
    folder, filename = posixpath.split(part)
    rel = posixpath.join(folder, "_rels", filename + ".rels")
    for element in ET.fromstring(z.read(rel)):
        if element.get("Id") == relationship_id and element.get("TargetMode") != "External":
            return posixpath.normpath(posixpath.join(folder, element.get("Target"))).lstrip("/")
    raise ValueError(f"Unresolved internal relationship {part} {relationship_id}")


def read_slides(deck):
    ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
          "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
    with ZipFile(deck) as z:
        root = ET.fromstring(z.read("ppt/presentation.xml"))
        size = root.find("p:sldSz", ns)
        ratio = int(size.get("cx")) / int(size.get("cy"))
        slides = []
        for item in root.findall("./p:sldIdLst/p:sldId", ns):
            part = resolve_part(z, "ppt/presentation.xml", item.get("{%s}id" % ns["r"]))
            slide = ET.fromstring(z.read(part))
            paragraphs = ["".join(t.text or "" for t in p.findall(".//a:t", ns))
                          for p in slide.findall(".//a:p", ns)]
            chart_labels = set()
            for ref in slide.findall(".//c:chart", ns):
                chart = ET.fromstring(z.read(resolve_part(z, part, ref.get("{%s}id" % ns["r"]))))
                for path in [".//c:cat//c:strCache/c:pt/c:v", ".//c:cat/c:strLit/c:pt/c:v",
                             ".//c:title//a:t"]:
                    chart_labels.update(t.text for t in chart.findall(path, ns) if t.text)
            faces = set()
            for run in slide.findall(".//a:r", ns):
                text = run.findtext("a:t", "", ns)
                for tag, pattern in [("latin", r"[a-zA-Z0-9]"), ("ea", r"[\u3000-\u9fff\uac00-\ud7af]")]:
                    el = run.find("a:rPr/a:" + tag, ns)
                    face = el.get("typeface", "") if el is not None else ""
                    if face and not face.startswith("+") and re.search(pattern, text):
                        faces.add(face)
            slides.append({"part": part, "paragraphs": paragraphs, "faces": sorted(faces),
                           "chart_labels": sorted(chart_labels),
                           "pictures": len(slide.findall(".//p:pic", ns)),
                           "hidden": slide.get("show") in ("0", "false")})
    if not slides:
        raise ValueError("No slides in the presentation order")
    return ratio, slides


def normalize(text):
    return re.sub(r"[\s\u00ad\u200b\ufeff]", "", unicodedata.normalize("NFKC", text))


def font_key(name):
    return re.sub(r"[\W_]", "", re.sub(r"^[A-Z]{6}\+", "", name)).casefold()


def page_data(w, h, words, fonts=None, images=None):
    if min(w, h) <= 0:
        raise ValueError("Invalid PDF page dimensions")
    outside = [s for x, y, x1, y1, s in words if min(x, y, w - x1, h - y1) < -1]
    text = " ".join(t[4] for t in words)
    return {"points": [round(w, 2), round(h, 2)], "outside": outside[:10], "outside_count": len(outside),
            "text": text, "images": images, "_words": words, "word_count": len(words),
            "text_sha256": hashlib.sha256(text.encode("utf-8")).hexdigest(),
            "fonts": sorted(set(fonts)) if fonts is not None else None}


def font_record(name, embedded, subset=None):
    if subset is None:
        subset = bool(re.match(r"^[A-Z]{6}\+", name))
    return dict(name=name, embedded=embedded, subset=subset)


def font_resources(page):
    """Follow embedded font descriptors, including CID descendants and Form XObjects."""
    found, seen = [], set()

    def deref(obj):
        return obj.get_object() if hasattr(obj, "get_object") else obj

    def visit(resources):
        resources = deref(resources)
        if not isinstance(resources, dict) or id(resources) in seen:
            return
        seen.add(id(resources))
        for key, ref in deref(resources.get("/Font", {})).items():
            item = deref(ref)
            faces = deref(item.get("/DescendantFonts")) or [item]
            for face in faces:
                face = deref(face)
                name = str(face.get("/BaseFont") or item.get("/BaseFont") or key).lstrip("/")
                desc = deref(face.get("/FontDescriptor")) or {}
                stream_keys = ("/FontFile", "/FontFile2", "/FontFile3")
                # Presence of a font stream is structural evidence, not proof that every glyph exists.
                embedded = any(k in desc and hasattr(deref(desc[k]), "get_data") for k in stream_keys)
                if face.get("/Subtype") == "/Type3":
                    embedded = bool(deref(face.get("/CharProcs")))
                found.append(font_record(name, embedded))
        for ref in deref(resources.get("/XObject", {})).values():
            obj = deref(ref)
            if obj.get("/Subtype") == "/Form":
                visit(obj.get("/Resources"))

    visit(page.get("/Resources"))
    return found


def document_info(pdf, rows, report, doc, backend):
    """Gather producer metadata and page font resources, including subsets, when available."""
    try:
        report["inspector_version"] = metadata.version(backend)
    except metadata.PackageNotFoundError:
        report["inspector_version"] = None
    producer = (doc.metadata or {}).get("producer") if doc is not None else None
    try:
        from pypdf import PdfReader
        with pdf.open("rb") as stream:
            reader = PdfReader(stream)
            if reader.metadata:
                producer = reader.metadata.producer or producer
            if len(reader.pages) != len(rows):
                report["issues"].append("PDF readers disagree on the number of pages")
            else:
                for page, row in zip(reader.pages, rows):
                    records = font_resources(page)
                    if records:
                        row.update(font_embedding=records, embedding_source="pypdf")
    except ImportError:
        pass
    except Exception as exc:
        report["issues"].append("Font descriptor check incomplete: " + type(exc).__name__)
    report["pdf_producer"] = str(producer)[:200] if producer else None
    if report["engine"] == "supplied PDF" and producer:
        # Producer strings may identify only the last converter. Keep this unverified.
        report.update(engine_version=report["pdf_producer"], version_source="unverified PDF metadata")
    unknown, missing = [], []
    for i, row in enumerate(rows, 1):
        inventory = row.setdefault("font_embedding", [])
        if inventory and row.get("fonts") is None:
            row["fonts"] = sorted({f["name"] for f in inventory})
        if (not inventory and (row.get("word_count") or row.get("fonts"))) or any(
                f["embedded"] is None for f in inventory):
            unknown.append(i)
        missing.extend(dict(page=i, name=f["name"]) for f in inventory if f["embedded"] is False)
    report["font_embedding"] = dict(unknown_pages=unknown, unembedded=missing)
    if unknown:
        report["issues"].append(f"Font embedding not fully checked on pages {unknown}")


def inspect_pdf(pdf, run, messages):
    """Return per-page measurements and the optional open MuPDF document."""
    doc = None
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        doc = fitz.open(str(pdf))
        data = []
        for page in doc:
            words = [w[:5] for w in page.get_text("words", clip=fitz.INFINITE_RECT())]
            if page.rotation:
                words = [(*tuple(fitz.Rect(*w[:4]) * page.rotation_matrix), w[4]) for w in words]
            fonts = page.get_fonts()
            row = page_data(page.rect.width, page.rect.height, words,
                            [f[3] for f in fonts], len(page.get_image_info()))
            row["font_embedding"] = [font_record(f[3], True if f[1] and f[1] != "n/a" else None)
                                     for f in fonts]
            row["embedding_source"] = "PyMuPDF"
            data.append(row)
        return data, doc, "PyMuPDF"
    except ImportError:
        pass
    except Exception as exc:
        if doc is not None:
            doc.close()
        messages.append("PyMuPDF read failed: " + str(exc)[:300])

    if shutil.which("pdftotext"):
        try:
            xml = run(["pdftotext", "-bbox", "-enc", "UTF-8", pdf, "-"])
            pages = ET.fromstring(xml).findall(".//{*}page")
            data = []
            for p in pages:
                words = [(*[float(word.get(k)) for k in ("xMin", "yMin", "xMax", "yMax")],
                          word.text or "") for word in p.findall(".//{*}word")]
                data.append(page_data(float(p.get("width")), float(p.get("height")), words))
            if not data:
                raise ValueError("No pages from pdftotext")
            if shutil.which("pdfimages"):
                try:
                    lines = run(["pdfimages", "-list", pdf]).splitlines()
                    for row in data:
                        row["images"] = 0
                    for line in lines:
                        match = re.match(r"\s*(\d+)\s+\d+\s+image\s", line)
                        if match:
                            data[int(match[1]) - 1]["images"] += 1
                except Exception as exc:
                    messages.append("Image inventory failed: " + str(exc)[:300])
            if shutil.which("pdffonts"):
                for i, row in enumerate(data, 1):
                    try:
                        lines = run(["pdffonts", "-f", i, "-l", i, pdf]).splitlines()
                        row["fonts"] = sorted({s.split()[0] for s in lines[2:] if s.strip()})
                        records = []
                        for line in lines[2:]:
                            match = re.search(r"\s(yes|no)\s+(yes|no)\s+(?:yes|no)\s+\d+\s+\d+\s*$", line)
                            if match:
                                records.append(font_record(line.split()[0], match[1] == "yes", match[2] == "yes"))
                        if len(records) == len(lines[2:]):
                            row.update(font_embedding=records, embedding_source="pdffonts")
                    except Exception as exc:
                        messages.append("Font inventory failed: " + str(exc)[:300])
                        break
            return data, None, "Poppler"
        except Exception as exc:
            messages.append("Poppler text extraction failed: " + str(exc)[:300])
    try:
        import pdfplumber
        with pdfplumber.open(str(pdf)) as doc:
            data = []
            for p in doc.pages:
                words = [(a["x0"], a["top"], a["x1"], a["bottom"], a["text"])
                         for a in p.extract_words()]
                row = page_data(float(p.width), float(p.height), words,
                                [a["fontname"] for a in p.chars], len(p.images))
                # At 90 degrees some producers emit a tiny nonzero cosine. Baseline
                # order in the PDF stream can recover labels split into single letters.
                row["_vertical"] = "".join(c["text"] for c in p.chars
                                          if c.get("matrix") and abs(c["matrix"][1]) >
                                          abs(c["matrix"][0]))
                data.append(row)
            return data, None, "pdfplumber"
    except ImportError:
        pass
    except Exception as exc:
        messages.append("pdfplumber read failed: " + str(exc)[:300])
    info = run(["pdfinfo", pdf])
    count = int(re.search(r"^Pages:\s+(\d+)", info, re.M)[1])
    messages.append("No PDF content inspection; page count only")
    return [{} for _ in range(count)], None, "pdfinfo"


def check_columns(missing, row, canvas, shapes):
    """Recover words interleaved by PDF reading order using audited text-frame bounds."""
    w, h = row["points"]
    left = list(missing)
    for s in shapes:
        if not s.get("text") or not s.get("box"):
            continue
        lines = {normalize(t) for t in s["text"].splitlines()}
        x, y, dx, dy = s["box"]
        inside = normalize(" ".join(t for x0, y0, x1, y1, t in row["_words"]
                           if x <= (x0+x1)/2/w*canvas[0] <= x+dx
                           and y <= (y0+y1)/2/h*canvas[1] <= y+dy))
        for p in list(left):
            if normalize(p) in lines and normalize(p) in inside:
                row.setdefault("matched_in_box", []).append({"shape": s["id"], "text": p[:180]})
                left.remove(p)
    return left


def frame_check(row, canvas, shapes):
    """Measure only unambiguous, whole-word runs against audited frames in PDF points."""
    w, h = row["points"]
    words = [t for t in row["_words"] if normalize(t[4])]
    pieces = [normalize(t[4]) for t in words]
    offsets, cursor = {0: 0}, 0
    for i, token in enumerate(pieces, 1):
        cursor += len(token)
        offsets[cursor] = i
    text = "".join(pieces)
    hits, omitted, overflow = [], [], []
    for shape in shapes:
        if not shape.get("text") or not shape.get("box"):
            continue
        x, y, dx, dy = shape["box"]
        frame = [x*w/canvas[0], y*h/canvas[1], (x+dx)*w/canvas[0], (y+dy)*h/canvas[1]]
        for line in shape["text"].splitlines():
            label = normalize(line)
            if not label:
                continue
            first = text.find(label)
            end = first + len(label)
            if first not in offsets or end not in offsets or text.find(label, first+1) >= 0:
                omitted.append(shape["id"])
                continue
            group = words[offsets[first]:offsets[end]]
            box = [f(t[j] for t in group) for j, f in enumerate((min, min, max, max))]
            hits.append(shape["id"])
            shift = [round((p - q) * sign, 2) for p, q, sign in zip(box, frame, [-1, -1, 1, 1])]
            # PDF word bounds include ascenders/descenders and may extend past tight leading.
            vertical = max(3, .15 * ((shape.get("style") or {}).get("pt") or 0))
            if any(a > b for a, b in zip(shift, [2, vertical, 2, vertical])):
                overflow.append(dict(shape=shape["id"], text=line[:120],
                                     excess_pt=[max(0, n) for n in shift]))
    row.update(frame_overflow=overflow, frame_checked=len(hits), frame_unmatched=len(omitted))
    if overflow:
        row["issues"].append("Rendered text may cross its audited shape frame")


def check_fonts(row, slide, shapes):
    requested = {face: [] for face in slide["faces"]}
    for shape in shapes:
        style, text = shape.get("style") or {}, shape.get("text") or ""
        for key, pattern in [("latin", r"[a-zA-Z]"), ("ea", r"[\u3040-\u9fff\uac00-\ud7af]")]:
            face = style.get(key)
            if face and not face.startswith("+") and re.search(pattern, text):
                requested.setdefault(face, []).append(shape["id"])
    row["expected_fonts"] = sorted(requested)
    row["font_fallbacks"] = []
    if row["fonts"] is None:
        row["issues"].append("PDF fonts unknown")
        return
    observed = [font_key(s) for s in row["fonts"]]
    aliases = {"宋体": "simsun", "微软雅黑": "microsoftyahei", "黑体": "simhei", "楷体": "kaiti"}
    for face, ids in requested.items():
        key = font_key(face)
        if key and not any(key in actual or aliases.get(key, key) in actual for actual in observed):
            row["font_fallbacks"].append(dict(requested=face, shapes=ids, observed=row["fonts"],
                                              reason="family absent or alternative PostScript name"))
    if row["font_fallbacks"]:
        row["issues"].append("Possible font substitution or alias: " +
                             ", ".join(f["requested"] for f in row["font_fallbacks"]))
    missing = [f["name"] for f in row.get("font_embedding", []) if f["embedded"] is False]
    if missing:
        row["issues"].append("PDF fonts without embedded streams: " + ", ".join(missing))


def compare(row, slide, ratio, audit):
    issues = row["issues"]
    if not slide:
        issues.append("No matching slide")
        return
    row["slide_part"] = slide["part"]
    row["pptx_pictures"] = slide["pictures"]
    row["explicit_run_fonts"] = slide["faces"]
    row["frame_overflow"] = None
    if slide["hidden"]:
        issues.append("Hidden slide; verify all following page numbers")
    if not row.get("points"):
        issues.append("Page content unchecked")
        return
    w, h = row["points"]
    if abs(w / h / ratio - 1) > .005:
        issues.append("Aspect ratio changed")
    if row["outside"]:
        issues.append("Extracted word bounds cross the page edge")
    text = normalize(row["text"])
    if "\ufffd" in text or "\u25a1" in text:
        issues.append("Possible replacement glyph")
    missing = [s for s in slide["paragraphs"] if normalize(s) not in text]
    if missing and audit:
        missing = check_columns(missing, row, audit["canvas_inches"],
                                audit["pages"][row["page"] - 1]["shapes"])
    row["unmatched"] = [s[:180] for s in missing[:10]]
    row["unmatched_count"] = len(missing)
    if missing:
        issues.append("Paragraphs not found verbatim; check clipping, omissions and reading order")
    if slide["chart_labels"]:
        absent = [s for s in slide["chart_labels"] if normalize(s) not in text]
        vertical = normalize(row.get("_vertical", ""))
        if vertical and absent:
            row["matched_rotated"] = [s for s in absent if normalize(s) in vertical]
            absent = [s for s in absent if s not in row["matched_rotated"]]
        row["unmatched_chart_labels"] = absent[:10]
        if absent:
            issues.append("Some chart titles or text categories not found; check axis label interval")
    shapes = audit["pages"][row["page"] - 1]["shapes"] if audit else []
    if audit:
        frame_check(row, audit["canvas_inches"], shapes)
    check_fonts(row, slide, shapes)
    if slide["pictures"]:
        if row["images"] is None:
            issues.append("PDF image inventory unavailable")
        elif row["images"] < slide["pictures"]:
            issues.append("Fewer raster images than picture shapes; inspect vectors and missing images")


def soffice_binary():
    for command in ("soffice", "libreoffice"):
        exe = shutil.which(command)
        if exe:
            return exe
    if os.name == "nt":
        for key in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            prefix = os.environ.get(key)
            if prefix:
                path = Path(prefix) / "LibreOffice" / "program" / "soffice.exe"
                if path.is_file():
                    return str(path)
    return None


def render(args, report, temp):
    src, out = args.deck.resolve(), args.out.resolve()
    started = time.monotonic()

    def run(cmd):
        remaining = args.timeout - (time.monotonic() - started)
        if remaining <= 0:
            raise TimeoutError("Render subprocess budget exhausted")
        proc = subprocess.run([str(x) for x in cmd], cwd=temp, timeout=remaining,
                              capture_output=True, env=dict(os.environ, LC_ALL="C.UTF-8"))
        if proc.returncode:
            raise RuntimeError(f"{cmd[0]} exit {proc.returncode}: " +
                               (proc.stderr or proc.stdout).decode("utf-8", "replace")[:500])
        output = proc.stdout or (proc.stderr if cmd[-1] in ("--version", "-v") else b"")
        return output.decode("utf-8", "replace")

    report.update(deck=src.name, deck_sha256=sha(src), engine_version=None, version_source=None)
    ratio, slides = read_slides(src)
    report["slides"] = len(slides)
    messages = report["issues"]
    pdf = temp / (src.stem + ".pdf")
    if args.pdf:
        report["engine"] = "supplied PDF"
        messages.append("External PDF; verify its provenance and version against deck hash")
        shutil.copyfile(args.pdf.resolve(), pdf)
    else:
        exe = soffice_binary()
        if not exe:
            raise FileNotFoundError("LibreOffice/soffice not found; provide a real export via --pdf")
        profile = "-env:UserInstallation=" + (temp / "lo-profile").as_uri()
        version = run([exe, profile, "--headless", "--version"]).strip()
        report.update(engine=version or Path(exe).name, executable=Path(exe).name,
                      engine_version=version or None, version_source="--version")
        if not version:
            messages.append("Office version unavailable")
        report["export_log"] = run([exe, profile, "--headless", "--nologo", "--norestore",
                                    "--nodefault", "--nofirststartwizard", "--convert-to",
                                    "pdf:impress_pdf_Export", "--outdir", temp, src])[:1000]
    with pdf.open("rb") as stream:
        if not stream.read(1024).lstrip().startswith(b"%PDF-"):
            raise ValueError("No new PDF header from this run")
        stream.seek(max(0, pdf.stat().st_size - 4096))
        if b"%%EOF" not in stream.read():
            raise ValueError("Truncated PDF: no closing marker")
    if sha(src) != report["deck_sha256"]:
        raise ValueError("Deck changed during export; rerun")
    destination = out / pdf.name
    data, doc, backend = inspect_pdf(pdf, run, messages)
    report.update(inspector=backend, page_count=len(data), page_count_match=len(data) == len(slides))
    try:
        if not args.pdf or destination != args.pdf.resolve():
            shutil.copyfile(pdf, destination)
        report.update(pdf=pdf.name, pdf_sha256=sha(pdf))
        document_info(pdf, data, report, doc, backend)
        if backend in ("Poppler", "pdfinfo"):
            try:
                report["inspector_version"] = run(["pdftotext" if backend == "Poppler" else "pdfinfo",
                                                   "-v"]).splitlines()[0]
            except (OSError, RuntimeError, IndexError, subprocess.SubprocessError):
                pass
        render_pages(report, data, doc, messages, slides, ratio, out, temp, pdf, run)
    finally:
        if doc is not None:
            doc.close()
    if sha(src) != report["deck_sha256"] or sha(destination) != report["pdf_sha256"]:
        report["status"] = "failed"
        raise ValueError("Deck or PDF changed during inspection; rerun")


def render_pages(report, data, doc, messages, slides, ratio, out, temp, pdf, run):
    if not data:
        raise ValueError("PDF has no readable pages")
    if len(data) != len(slides):
        messages.append("PDF page count differs from the presentation; inspect hidden or omitted slides")
    try:
        from PIL import Image
    except ImportError:
        Image = None
        messages.append("Pillow unavailable; blank page check skipped")
    previews = out / "previews"
    previews.mkdir(exist_ok=True)
    audit = None
    if (out / "audit.json").is_file():
        try:
            candidate = json.loads((out / "audit.json").read_text(encoding="utf-8"))
            if (candidate["deck_sha256"] == report["deck_sha256"] and
                    [p["page"] for p in candidate["pages"]] == list(range(1, len(slides) + 1))
                    and min(candidate["canvas_inches"]) > 0):
                audit = candidate
            else:
                messages.append("Structural audit does not match this version; skipped box matching")
        except (OSError, ValueError, KeyError, TypeError):
            messages.append("Unreadable structural audit; skipped box matching")
    for i, row in enumerate(data, 1):
        row.update(page=i, issues=[], preview=None)
        report["pages"].append(row)
        compare(row, slides[i - 1] if i <= len(slides) else None, ratio, audit)
        row.pop("text", None)
        row.pop("_words", None)
        row.pop("_vertical", None)
        img = temp / f"page-{i:03d}.png"
        try:
            if doc is not None:
                try:
                    import pymupdf as fitz
                except ImportError:
                    import fitz
                page = doc[i - 1]
                scale = 1600 / max(page.rect.width, page.rect.height)
                page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False).save(str(img))
                row["rasterizer"] = "PyMuPDF"
            else:
                run(["pdftoppm", "-png", "-scale-to", "1600", "-f", i, "-l", i,
                     "-singlefile", pdf, img.with_suffix("")])
                row["rasterizer"] = "pdftoppm"
            with img.open("rb") as f:
                header = f.read(24)
            if len(header) != 24 or not header.startswith(b"\x89PNG\r\n\x1a\n") or header[12:16] != b"IHDR":
                raise ValueError("No valid PNG header from rasterizer")
            row["pixels"] = [int.from_bytes(header[i:i+4], "big") for i in (16, 20)]
            if abs(max(row["pixels"]) - 1600) > 1:
                row["issues"].append("Unexpected preview resolution")
            if Image:
                with Image.open(img) as im:
                    if all(a == b for a, b in im.convert("RGB").getextrema()):
                        row["issues"].append("Uniform raster; possible blank page")
            dest = previews / img.name
            shutil.copyfile(img, dest)
            row.update(preview=dest.relative_to(out).as_posix(), png_sha256=sha(img))
        except Exception as exc:
            row["issues"].append("Preview failed: " + str(exc)[:300])
    for i in range(len(data) + 1, len(slides) + 1):
        report["pages"].append(dict(page=i, preview=None, slide_part=slides[i - 1]["part"],
                                    issues=["No corresponding PDF page by ordinal"]))
    if not report["page_count_match"] or any(not p.get("preview") for p in report["pages"]):
        report["status"] = "failed"
        if any(not p.get("preview") for p in report["pages"]):
            messages.append("Missing or unreadable PNG preview; inspect per-page issues")
    else:
        report["status"] = "review" if messages or any(p["issues"] for p in report["pages"]) else "ok"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--pdf", type=Path, help="existing genuine export instead of LibreOffice")
    parser.add_argument("--timeout", type=int, default=120, help="overall subprocess budget in seconds")
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    report = {"status": "failed", "pdf": None, "pages": [], "issues": []}
    start = time.monotonic()
    path = args.out / "render.json"
    path.write_text(json.dumps(dict(report, issues=["Render did not finish"])) + "\n",
                    encoding="utf-8")
    work = Path("/app/work")
    try:
        with tempfile.TemporaryDirectory(dir=work if work.is_dir() else args.out.resolve()) as folder:
            render(args, report, Path(folder).resolve())
    except Exception as exc:
        report["status"] = "failed"
        report["issues"].append(type(exc).__name__ + ": " + str(exc)[:600])
    report["seconds"] = round(time.monotonic() - start, 2)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(path, report["status"], "pages", report.get("page_count"), "issues", report["issues"])
    return 1 if report["status"] == "failed" else 0


if __name__ == "__main__":
    raise SystemExit(main())
