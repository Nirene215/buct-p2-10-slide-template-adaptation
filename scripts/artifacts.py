"""Produce slide records and genuine filename aliases. Never edit the source presentation."""
from hashlib import sha256
from pathlib import Path, PurePosixPath
import json
import csv
import io
import re
import shutil
import tempfile

from contract import inspect_file, strict


def digest(path):
    h = sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def safe(out, name):
    p = PurePosixPath(str(name).replace("\\", "/"))
    if not p.name or p.is_absolute() or ".." in p.parts or re.search(r'[\x00-\x1f:*?"<>|]', str(p)):
        raise ValueError(f"Invalid output name {name!r}")
    path = out / str(p)
    if not path.resolve().is_relative_to(out) or path.is_symlink():
        raise ValueError(f"Output escapes working folder: {name}")
    return path


def encoded(obj):
    text = obj if isinstance(obj, str) else json.dumps(obj, ensure_ascii=False, indent=2, allow_nan=False)
    return text.rstrip() + "\n"


def store(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile("w", dir=path.parent, encoding="utf8", delete=False) as f:
        f.write(encoded(obj))
    Path(f.name).replace(path)


def record(out, case):
    """Cross-check the three independent reports before offering output paths."""
    reports, failures, pending, catalog = {}, [], {}, {}
    for key in ("evidence", "audit", "render"):
        name = key + ".json"
        problem = inspect_file(out, name)
        if problem:
            failures.append(f"{name}: {problem}")
            reports[key] = {}
            continue
        data = strict(out / name)
        if not isinstance(data, dict):
            failures.append(f"{name}: expected object")
            reports[key] = {}
            continue
        reports[key] = data
        catalog[key] = name
        if key != "render" and (data.get("case_id") != case.get("case_id") or
                               type(data.get("case_id")) is not type(case.get("case_id"))):
            failures.append(f"{key}: case_id mismatch")
        if key == "evidence":
            continue
        if data.get("status") not in ("ok", "review", "failed"):
            failures.append(f"{key}: invalid status")
        for row in [data] + data.get("pages", []):
            name = key + (":" + str(row["page"]) if "page" in row else "")
            failures.extend(f"{name}: {e}" for e in row.get("errors", []))
            warnings = row.get("review", []) + row.get("issues", [])
            if warnings:
                pending[name] = warnings
        if data.get("status") == "failed":
            failures.append(f"{key} failed: " + " | ".join(pending.pop(key, []) or ["see report"]))
        elif data.get("status") == "review" and not any(k.startswith(key) for k in pending):
            pending[key] = ["Check report"]
    ev, audit, render = [reports[k] for k in ("evidence", "audit", "render")]
    for key in ("template_trace", "fixes"):
        name = key + ".json"
        if not (out / name).exists() and not (key == "template_trace" and audit.get("audit_version") == 4):
            continue
        issue = inspect_file(out, name)
        data = {} if issue else strict(out / name)
        if (issue or not isinstance(data, dict) or data.get("deck_sha256") != ev.get("deck_sha256")
                or data.get("case_id") != case.get("case_id")):
            failures.append(f"{name}: {issue or 'report version mismatch'}")
            continue
        if key == "template_trace" and (data.get("incomplete") or
                data.get("pages") != audit.get("template_trace", {}).get("pages")):
            failures.append("Incomplete or inconsistent template trace")
        if key == "fixes" and data.get("plan_sha256") != ev.get("plan_sha256"):
            failures.append("Repair log does not match final plan")
        if key == "fixes" and data.get("rejected"):
            pending["repair"] = data["rejected"]
        catalog[key] = name
        reports[key] = data

    def matches(name, expected):
        problem = inspect_file(out, name)
        if not problem and digest(safe(out, name)) == expected:
            return True
        failures.append(f"{name}: {problem or 'wrong or missing SHA-256'}")
        return False

    plan = ev.get("plan") or {}
    deck = plan.get("deck", "presentation.pptx")
    count = len(plan.get("slides", []))
    if ev and matches(deck, ev.get("deck_sha256")):
        catalog["deck"] = deck
    expected_pages = list(range(1, count + 1))
    if ev and (not count or [p.get("page") for p in ev.get("pages", [])] != expected_pages):
        failures.append("Incomplete evidence or slide plan")
    if audit and (audit.get("deck_sha256") != ev.get("deck_sha256") or
                  count != audit.get("slides") or
                  [p.get("page") for p in audit.get("pages", [])] != expected_pages or
                  [p.get("layout") for p in audit.get("pages", [])] !=
                  [s.get("layout") for s in plan.get("slides", [])]):
        failures.append("Audit does not cover this presentation")
    if render and render.get("status") in ("ok", "review"):
        rows = render.get("pages", [])
        if ("deck" not in catalog or render.get("deck_sha256") != ev.get("deck_sha256")
                or count != render.get("slides") or count != render.get("page_count")
                or [r.get("page") for r in rows] != list(range(1, count + 1))):
            failures.append("Render version, page order or count differs from deck")
        elif matches(render.get("pdf"), render.get("pdf_sha256")):
            catalog["pdf"] = render["pdf"]
            png = [r["preview"] for r in rows if matches(r.get("preview"), r.get("png_sha256"))]
            if len(png) == count and len(set(png)) == count:
                catalog["previews"] = png
            else:
                failures.append("Expected one distinct PNG per slide")
    return reports, catalog, list(dict.fromkeys(failures)), pending


def project_pages(reports, files):
    ev, audit = reports["evidence"], reports["audit"]
    plan = ev.get("plan", {})
    pages = []
    for n, p in enumerate(plan.get("slides", []), 1):
        s = {k: p.get(k) for k in ("role", "title", "layout", "claim", "seconds", "notes", "changes")}
        if isinstance(s["title"], dict):
            s["title"] = s["title"].get("text")
        seen = list(p.get("from_slides", []))
        seen.extend(b["copy"][0] for b in p.get("blocks", []) if "copy" in b)
        sources = []
        for src in p.get("sources", []):
            if not isinstance(src, dict):
                continue
            row = dict(src)
            if "file" in row:
                label = str(row["file"]).replace("\\", "/")
                if re.match(r"^(?:[A-Za-z]:/|/|\.\./)", label):
                    row["file"] = "input/" + label.rsplit("/", 1)[-1]
                check = ev.get("inputs", {}).get(src["file"], {}).get("sha256")
                if check:
                    row["sha256"] = check
            sources.append(row)
        s.update(page=n, sources=sources, from_slides=list(dict.fromkeys(seen)),
                 uncertainty=p.get("uncertainty") or [],
                 objects=next((q["objects"] for q in ev.get("pages", []) if q["page"] == n), []),
                 matched_quotes=next((q.get("matched_quotes") for q in audit.get("pages", []) if q["page"] == n), []))
        if files.get("previews"):
            s["preview"] = files["previews"][n - 1]
        pages.append(s)
    return pages


def sidecars(out, reports, files, previous, errors):
    def save(key, name, obj):
        path = safe(out, name)
        if path.exists() and (not path.is_file() or digest(path) != previous.get(name)):
            if not path.is_file() or path.read_bytes().replace(b"\r\n", b"\n") != encoded(obj).encode():
                errors.append(f"{name}: preserving independently edited file; reconcile with plan")
                return
        store(path, obj)
        files[key] = name

    pages = project_pages(reports, files)
    if pages:
        changes = [{k: p[k] for k in ("page", "from_slides", "changes")} for p in pages]
        save("mapping", "mapping.json", pages)
        save("changes", "changes.json", dict(changes=changes,
              omissions=reports["evidence"]["plan"].get("omissions", {})))
        if any(p["notes"] for p in pages):
            save("notes", "notes.md", "\n\n".join(
                f"## {p['page']} · {p['title'] or p['role']}\n\n{p['notes'] or ''}" for p in pages))
    return pages


def aliases(out, names, files, previous, pages):
    """Only unambiguous aliases of this deck/export. Unknown files require real work."""
    errors, made = [], {}
    for name in names:
        try:
            dest = safe(out, name)
        except ValueError as e:
            errors.append(str(e))
            continue
        ext = dest.suffix.lower()
        stem = dest.stem.lower()
        if pages and ext in (".csv", ".tsv") and re.search(
                r"map|change|source|evidence|映射|变更|修改|来源|证据", stem):
            cols = ["page", "title", "claim", "layout", "from_slides", "sources", "changes", "uncertainty"]
            buf = io.StringIO(newline="")
            writer = csv.writer(buf, delimiter="\t" if ext == ".tsv" else ",", lineterminator="\n")
            writer.writerow(cols)
            for page in pages:
                row = []
                for k in cols:
                    v = page[k]
                    if isinstance(v, (list, dict)):
                        v = json.dumps(v, ensure_ascii=False)
                    if isinstance(v, str) and v.lstrip().startswith(("=", "+", "-", "@")):
                        v = "'" + v
                    row.append(v)
                writer.writerow(row)
            if dest.exists() and (not dest.is_file() or (digest(dest) != previous.get(name)
                    and dest.read_text(encoding="utf-8-sig") != buf.getvalue())):
                errors.append(f"{name}: existing mapping differs; check manually")
                continue
            store(dest, buf.getvalue())
            made[name] = digest(dest)
            continue
        kind = {".pptx": "deck", ".pdf": "pdf", ".png": "preview"}.get(ext)
        if ext in (".txt", ".md") and re.search(r"note|script|讲稿|备注", dest.stem, re.I):
            kind = "notes"
        if not kind:
            continue
        source = files.get(kind)
        if kind == "preview":
            match = re.search(r"(\d+)$", dest.stem)
            items = files.get("previews", [])
            n = int(match[1]) if match else 1 if len(items) == 1 else 0
            source = items[n-1] if 0 < n <= len(items) else None
        if not source:
            if dest.exists():
                errors.append(f"{name}: no matching current export")
            continue
        src = safe(out, source)
        if src == dest:
            continue
        if dest.exists():
            if not dest.is_file() or digest(dest) not in (digest(src), previous.get(name)):
                errors.append(f"{name}: existing file differs; check manually")
                continue
        if kind in ("deck", "pdf") and sum(Path(x).suffix.lower() == ext for x in names) > 1:
            if not dest.is_file() or digest(dest) != digest(src):
                errors.append(f"{name}: multiple distinct {ext} outputs; supply each explicitly")
            continue
        dest.parent.mkdir(parents=True, exist_ok=True)
        if not dest.exists() or digest(dest) != digest(src):
            shutil.copyfile(src, dest)
        made[name] = digest(dest)
        if kind != "preview":
            files[kind] = name
    return made, errors
