"""Render a finished presentation and compare the resulting pages to its OOXML."""
import argparse
import hashlib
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


POWERSHELL_EXPORT = r'''# Explicitly selected Windows export. No profile, no macros, no edits to the source.
param([Parameter(Mandatory=$true)][string]$Deck, [Parameter(Mandatory=$true)][string]$Pdf)
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $Pdf) { throw 'Export needs a fresh target' }
$app = New-Object -ComObject PowerPoint.Application
$pres = $null
$prior = $app.AutomationSecurity
try {
    $app.AutomationSecurity = 3
    $pres = $app.Presentations.Open((Resolve-Path -LiteralPath $Deck).Path, -1, 0, 0)
    Write-Output ("PowerPoint " + $app.Version)
    $pres.SaveAs($Pdf, 32)
} finally {
    $app.AutomationSecurity = $prior
    if ($null -ne $pres) {
        $pres.Close()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres)
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
'''


def find_office():
    paths = [shutil.which(n) for n in ("soffice", "libreoffice")]
    paths += ["/usr/lib/libreoffice/program/soffice", "/usr/local/bin/soffice",
              "/usr/local/lib/libreoffice/program/soffice", "/snap/bin/libreoffice",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    paths.extend(sorted(map(str, Path("/opt").glob("libreoffice*/program/soffice"))))
    for key in ("ProgramFiles", "ProgramFiles(x86)"):
        if os.environ.get(key):
            paths.append(str(Path(os.environ[key]) / "LibreOffice/program/soffice.exe"))
    return next((x for x in paths if x and Path(x).is_file() and os.access(x, os.X_OK)), None)


def custom_export(argv, src, pdf, run):
    if not isinstance(argv, list) or not argv or not all(isinstance(a, str) for a in argv):
        raise ValueError("Expected renderer argument list")
    if not all(any(token in a for a in argv) for token in ("{pptx}", "{pdf}")):
        raise ValueError("Include {pptx} and {pdf} paths in renderer-args")
    return run([a.replace("{pptx}", str(src)).replace("{pdf}", str(pdf)) for a in argv])[:1000]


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
    outside = [s for x, y, x1, y1, s in words if min(x, y, w - x1, h - y1) < -1]
    return {"points": [round(w, 2), round(h, 2)], "outside": outside[:10],
            "text": " ".join(t[4] for t in words), "images": images, "_words": words,
            "fonts": sorted(set(fonts)) if fonts is not None else None}


def inspect_pdf(pdf, run, messages):
    """Return per-page measurements and the optional open MuPDF document."""
    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        doc = fitz.open(str(pdf))
        data = []
        for page in doc:
            words = [w[:5] for w in page.get_text("words")]
            fonts = [f[3] for f in page.get_fonts()]
            data.append(page_data(page.rect.width, page.rect.height, words,
                                  fonts, len(page.get_image_info())))
        return data, doc, "PyMuPDF"
    except ImportError:
        pass
    except Exception as exc:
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


def text_bounds(row, audit):
    """Only localize unique contiguous word runs; interleaved columns remain for review."""
    w, h = row["points"]
    sw, sh = audit["canvas_inches"]
    words = row["_words"]
    tokens = [normalize(t[-1]) for t in words]
    joined = "".join(tokens)
    offsets = [0]
    for token in tokens:
        offsets.append(offsets[-1]+len(token))
    checked, suspects = [], []
    for s in audit["pages"][row["page"]-1]["shapes"]:
        if not s.get("text") or not s.get("box"):
            continue
        x, y, dx, dy = s["box"]
        for line in s["text"].splitlines():
            line = normalize(line)
            if len(line) < 5 or joined.count(line) != 1:
                continue
            a = joined.index(line)
            b = a + len(line)
            if a not in offsets or b not in offsets:
                continue
            segment = words[offsets.index(a):offsets.index(b)]
            outside = max(x* w/sw-min(v[0] for v in segment), y*h/sh-min(v[1] for v in segment),
                          max(v[2] for v in segment)-(x+dx)*w/sw,
                          max(v[3] for v in segment)-(y+dy)*h/sh)
            checked.append(s["id"])
            if outside > 4:
                suspects.append({"shape": s["id"], "outside_pt": round(outside, 2), "line": line[:72]})
    row["localized_text_shapes"] = sorted(set(checked))
    if suspects:
        row["possible_overflow"] = suspects
        row["issues"].append("PDF text exceeds expected shape by over 4 pt; verify clipping or alignment")


def compare(row, slide, ratio, audit):
    issues = row["issues"]
    if not slide:
        issues.append("No matching slide")
        return
    row["slide_part"] = slide["part"]
    row["pptx_pictures"] = slide["pictures"]
    row["explicit_run_fonts"] = slide["faces"]
    if slide["hidden"]:
        issues.append("Hidden slide; verify all following page numbers")
    if not row.get("points"):
        issues.append("Page content unchecked")
        return
    w, h = row["points"]
    if audit:
        text_bounds(row, audit)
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
    if row["fonts"] is None:
        issues.append("PDF fonts unknown")
    else:
        keys = [font_key(s) for s in row["fonts"]]
        absent = [f for f in slide["faces"] if not any(font_key(f) in key for key in keys)]
        if absent:
            issues.append("Possible font substitution or alias: " + ", ".join(absent))
    if slide["pictures"]:
        if row["images"] is None:
            issues.append("PDF image inventory unavailable")
        elif row["images"] < slide["pictures"]:
            issues.append("Fewer raster images than picture shapes; inspect vectors and missing images")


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
        return proc.stdout.decode("utf-8", "replace")

    report.update(deck=src.name, deck_sha256=sha(src))
    ratio, slides = read_slides(src)
    report["slides"] = len(slides)
    messages = report["issues"]
    pdf = temp / (src.stem + ".pdf")
    if args.pdf:
        report["engine"] = "supplied PDF"
        messages.append("External PDF; verify its provenance and version against deck hash")
        shutil.copyfile(args.pdf.resolve(), pdf)
    elif getattr(args, "powerpoint", False):
        shell = shutil.which("pwsh.exe") or shutil.which("powershell.exe")
        if os.name != "nt" or not shell:
            raise OSError("PowerPoint export requires Windows PowerShell with Office installed")
        script = temp / "export-windowless.ps1"
        script.write_text(POWERSHELL_EXPORT, encoding="utf-8-sig")
        report["engine"] = run([shell, "-NoProfile", "-NonInteractive", "-WindowStyle",
                              "Hidden", "-File", script, str(src), str(pdf)]).strip()
    elif getattr(args, "renderer_args", None):
        argv = json.loads(Path(args.renderer_args).read_text(encoding="utf-8-sig"))
        report["engine"] = "configured office exporter"
        report["export_log"] = custom_export(argv, src, pdf, run)
    else:
        exe = find_office()
        if not exe:
            raise FileNotFoundError("LibreOffice/soffice not found; provide a real export via --pdf")
        profile = "-env:UserInstallation=" + (temp / "lo-profile").as_uri()
        try:
            report["engine"] = run([exe, profile, "--headless", "--version"]).strip() or Path(exe).name
        except (RuntimeError, OSError):
            report["engine"] = Path(exe).name
            messages.append("Office version unknown")
        report["export_log"] = run([exe, profile, "--headless", "--nologo", "--norestore",
                                    "--nodefault", "--nofirststartwizard", "--convert-to",
                                    "pdf:impress_pdf_Export", "--outdir", temp, src])[:1000]
    with pdf.open("rb") as stream:
        if not stream.read(1024).lstrip().startswith(b"%PDF-"):
            raise ValueError("No new PDF header from this run")
    if sha(src) != report["deck_sha256"]:
        raise ValueError("Deck changed during export; rerun")
    destination = out / pdf.name
    if not args.pdf or destination != args.pdf.resolve():
        shutil.copyfile(pdf, destination)
    report.update(pdf=pdf.name, pdf_sha256=sha(pdf))
    data, doc, backend = inspect_pdf(pdf, run, messages)
    report.update(inspector=backend, page_count=len(data))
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
                    len(candidate["pages"]) == len(slides) and candidate["canvas_inches"]):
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
                page = doc[i - 1]
                scale = 1600 / max(page.rect.width, page.rect.height)
                page.get_pixmap(dpi=max(1, round(72 * scale)), alpha=False).save(str(img))
            else:
                run(["pdftoppm", "-png", "-scale-to", "1600", "-f", i, "-l", i,
                     "-singlefile", pdf, img.with_suffix("")])
            if Image:
                with Image.open(img) as im:
                    row["pixels"] = list(im.size)
                    if all(a == b for a, b in im.convert("RGB").getextrema()):
                        row["issues"].append("Uniform raster; possible blank page")
            dest = previews / img.name
            shutil.copyfile(img, dest)
            row.update(preview=dest.relative_to(out).as_posix(), png_sha256=sha(img))
        except Exception as exc:
            row["issues"].append("Preview failed: " + str(exc)[:300])
    if doc is not None:
        doc.close()
    for i in range(len(data) + 1, len(slides) + 1):
        report["pages"].append(dict(page=i, preview=None, slide_part=slides[i - 1]["part"],
                                    issues=["No corresponding PDF page by ordinal"]))
    report["status"] = "review" if messages or any(p["issues"] for p in report["pages"]) else "ok"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("out", type=Path)
    engine = parser.add_mutually_exclusive_group()
    engine.add_argument("--pdf", type=Path, help="existing genuine export instead of LibreOffice")
    engine.add_argument("--powerpoint", action="store_true", help="Windows desktop Office, read-only")
    engine.add_argument("--renderer-args", type=Path, help="trusted JSON argv for another Office renderer")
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
        report["issues"].append(type(exc).__name__ + ": " + str(exc)[:600])
    report["seconds"] = round(time.monotonic() - start, 2)
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(path, report["status"], "pages", report.get("page_count"), "issues", report["issues"])
    return 1 if report["status"] == "failed" else 0


if __name__ == "__main__":
    raise SystemExit(main())
