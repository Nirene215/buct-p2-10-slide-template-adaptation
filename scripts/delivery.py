"""Materialize deliverables and reconcile task constraints against observed artifacts."""
from pathlib import Path, PurePosixPath
import csv
import hashlib
import json
import re
import shutil
import zipfile

from common import digest, read_json, save_json


def relative(name):
    s = str(name).replace("\\", "/")
    p = PurePosixPath(s)
    if (not s.strip() or p.is_absolute() or ".." in p.parts or ":" in s or
            any(c in s for c in "\r\n\0*?<>|") or not p.name):
        raise ValueError(f"Unsafe or nonliteral output name {s!r}")
    return str(p)


def redact_paths(data, roots):
    pairs = sorted(((str(p.resolve()), prefix) for p, prefix in roots), key=lambda a: -len(a[0]))
    def walk(obj):
        if isinstance(obj, dict):
            return {walk(k): walk(v) for k, v in obj.items()}
        if isinstance(obj, list):
            return [walk(v) for v in obj]
        if not isinstance(obj, str):
            return obj
        for key, prefix in pairs:
            for sep in ("/", "\\"):
                obj = obj.replace(key.replace("\\", sep) + sep, prefix)
                obj = obj.replace(key.replace("/", sep) + sep, prefix)
        if re.match(r"^(?:[A-Za-z]:[/\\]|/|\\\\)", obj):
            return obj.replace("\\", "/").rsplit("/", 1)[-1]
        return obj.replace("\\", "/") if obj.startswith(("input/", "work/")) else obj
    return walk(data)


def artifacts(plan, ev, audit, render, out, roots):
    slides, changes = [], []
    for i, p in enumerate(plan.get("slides", []), 1):
        a = next((r for r in audit.get("pages", []) if r["page"] == i), {})
        r = next((r for r in render.get("pages", []) if r["page"] == i), {})
        links = list(p.get("from_slides", []))
        links.extend(b["copy"][0] for b in p.get("blocks", []) if "copy" in b)
        boxes = next((x["objects"] for x in ev.get("pages", []) if x["page"] == i), [])
        title = p.get("title", "")
        slide = dict(page=i, role=p.get("role"), title=title.get("text") if isinstance(title, dict) else title,
                     claim=p.get("claim"), layout=p.get("layout"), seconds=p.get("seconds"),
                     notes=p.get("notes"), sources=p.get("sources", []), uncertainty=p.get("uncertainty", []),
                     from_slides=sorted(set(links)), changes=p.get("changes"), objects=boxes,
                     preview=r.get("preview"), matched_quotes=a.get("matched_quotes", []),
                     numeric_evidence=a.get("numeric_evidence",{}),
                     issues=a.get("errors", [])+a.get("review", [])+r.get("issues", []))
        if not slide["uncertainty"]:
            evidence = str(p.get("claim") or "")
            if p.get("role") == "limitations" or re.search(
                    r"仍需|尚不|无法判断|不足以|不能确定|单次观测|不确定|cannot establish|does not establish|no replicat|uncertain",
                    evidence,re.I):
                slide["uncertainty"] = [evidence]
        slides.append(slide)
        changes.append({k: slide[k] for k in ("page", "from_slides", "changes")})
    slides = redact_paths(slides, roots)
    save_json(out/"mapping.json", slides)
    save_json(out/"changes.json", redact_paths(dict(changes=changes, omissions=plan.get("omissions", {}),
              repairs=audit.get("repairs", []), history=plan.get("history", [])), roots))
    if slides:
        (out/"notes.md").write_text("\n\n".join(
            f"## {p['page']} · {p['title'] or p['role']}\n\n{p['notes'] or ''}" for p in slides)+"\n",
            encoding="utf-8")
    return slides


def integrity(path):
    if not path.is_file() or not path.stat().st_size:
        return False
    try:
        suffix = path.suffix.lower()
        if suffix == ".pptx":
            with zipfile.ZipFile(path) as z:
                return "ppt/presentation.xml" in z.namelist() and z.testzip() is None
        if suffix == ".pdf":
            with path.open("rb") as f:
                if not f.read(1024).lstrip().startswith(b"%PDF-"):
                    return False
                f.seek(max(path.stat().st_size-4096, 0))
                return b"%%EOF" in f.read()
        if suffix == ".png":
            with path.open("rb") as f:
                if f.read(8) != b"\x89PNG\r\n\x1a\n":
                    return False
            try:
                from PIL import Image
                with Image.open(path) as im:
                    im.verify()
            except ImportError:
                pass
        elif suffix == ".json":
            read_json(path)
        else:
            path.read_text(encoding="utf-8-sig")
        return True
    except Exception:
        return False


def classify(name):
    fn = Path(name)
    ext = fn.suffix.lower()
    key = fn.stem.lower()
    if ext == ".pptx":
        return "deck"
    if ext == ".pdf":
        return "pdf"
    if ext == ".png":
        return "preview"
    for kind, pattern in (
            ("changes",r"change|revision|diff|修改|变更"),
            ("mapping",r"mapping|source_map|evidence_map|slide_map|page_map|映射|对照"),
            ("notes",r"notes?|script|speaker|讲稿|备注"),
            ("evidence",r"evidence|citation|source|证据"),
            ("audit",r"audit|check|validation|审计|检查"),
            ("requirements",r"requirements?|constraints?|约束"),
            ("render",r"render|渲染"), ("review",r"review|report|报告|复核")):
        if re.search(pattern, key):
            return kind
    return None


def materialize(out, requested, existing, slides):
    """Never turn an unknown filename into a fake deliverable."""
    aliases = {}
    for name in requested:
        kind = classify(name)
        dest = out / name
        if name == "result.json" or not kind:
            continue
        if dest.is_file():
            if existing.get(kind) == name:
                aliases.setdefault(kind, name)
            continue
        source = existing.get(kind)
        ext = dest.suffix.lower()
        if kind == "preview":
            number = re.search(r"(\d+)$", dest.stem)
            i = int(number[1]) if number else 1 if len(slides) == 1 else 0
            source = slides[i-1].get("preview") if 1 <= i <= len(slides) else None
        if not source or not (out/source).is_file():
            continue
        dest.parent.mkdir(exist_ok=True, parents=True)
        if Path(source).suffix.lower() == ext or (ext == ".txt" and source.endswith(".md")):
            shutil.copyfile(out/source, dest)
        elif kind == "notes" and ext == ".json":
            save_json(dest, [{"page":s["page"], "notes":s["notes"]} for s in slides])
        elif kind in ("mapping", "changes", "evidence") and ext in (".tsv", ".csv", ".md", ".txt"):
            cols = ["page","title","claim","sources","from_slides","changes","uncertainty"]
            if ext in (".tsv", ".csv"):
                with dest.open("w", encoding="utf-8", newline="") as f:
                    writer = csv.writer(f, delimiter="\t" if ext == ".tsv" else ",")
                    writer.writerow(cols)
                    for row in slides:
                        writer.writerow([json.dumps(row[k], ensure_ascii=False) if isinstance(row[k], (dict,list))
                                         else row[k] for k in cols])
            else:
                dest.write_text("\n\n".join("\n".join(f"- {k} · {json.dumps(row[k], ensure_ascii=False)}"
                               for k in cols) for row in slides)+"\n", encoding="utf-8")
        else:
            continue
        aliases.setdefault(kind, name)
    return aliases


def assess(req, plan, audit, render, out, existing, slides, issues, decisions):
    checks = []
    confirmations = decisions.get("confirm", {})
    def add(key, expected, actual, passed=None):
        status = "review" if passed is None else "pass" if passed else "fail"
        entry = dict(id=key, expected=expected, observed=actual, status=status)
        note = confirmations.get(key) if isinstance(confirmations, dict) else None
        if status == "review" and isinstance(note, str) and note.strip():
            entry.update(status="confirmed", verification=note)
        checks.append(entry)
    for i, msg in enumerate(issues, 1):
        add("issue."+str(i), "investigate", msg)
    for name in req["required_files"]:
        if name != "result.json":
            add("file."+name, "nonempty readable file", name, integrity(out/name))
    for kind in ("deck","pdf"):
        path = existing.get(kind)
        seen = digest(out/path) if path and integrity(out/path) else None
        expected = render.get(kind+"_sha256")
        if kind == "deck":
            expected = audit.get("deck_sha256")
        add(kind, "readable file matching audited hash", path, bool(seen and seen == expected))
    count = audit.get("slides", 0)
    if req.get("slide_count") is not None:
        add("slide_count", req["slide_count"], count, req["slide_count"] == count)
    limit = req.get("duration_seconds")
    if limit:
        sec = audit.get("seconds")
        add("duration_seconds", limit, sec, sec is not None and 0 < sec <= limit)
    if req.get("audience"):
        add("audience",req["audience"],plan.get("audience"),
            True if req["audience"] == plan.get("audience") else None)
    add("structure", "template package, notes, content and master chain", audit.get("status"),
        bool(count and audit.get("status") in ("ok","review")))
    if req.get("template_required"):
        ok = plan.get("template") and plan.get("template_origin") != "generated"
        add("template", "provided master and layouts", Path(plan.get("template") or "").name,
            bool(ok and count and all(p.get("chain") for p in audit.get("pages", []))))
    for field in ("template", "source_deck"):
        if req.get(field):
            selected = Path(plan.get(field) or "").name
            add("identity."+field,req[field],selected,selected == req[field])
    if req.get("source_required") or plan.get("source_deck"):
        total = audit.get("source_pages", 0)
        missing = sorted(set(range(1,total+1))-set(audit.get("mapped",[])))
        add("source_deck", "read starting deck", total, bool(total))
        add("source_coverage", "all original pages accounted for", {"unmapped": missing},
            True if total and not missing else None)
    add("versions", "same reviewed deck", render.get("deck_sha256"), bool(
        audit.get("deck_sha256") and audit["deck_sha256"] == render.get("deck_sha256")))
    previews = [r for r in render.get("pages", []) if r.get("preview") and
                integrity(out/r["preview"]) and digest(out/r["preview"]) == r.get("png_sha256")]
    add("render_pages", count, [render.get("page_count"), len(previews)],
        bool(count and len(previews) == count == render.get("page_count")))
    if render.get("issues"):
        add("render_notices","verify export",render["issues"],False if render.get("status")=="failed" else None)
    if audit.get("review"):
        add("structure_notices","check structure",audit["review"])
    for role in req.get("required_roles", []):
        matches = [s["page"] for s in slides if role.lower() in str(s.get("role") or "").lower()]
        add("role."+role,role,matches,True if matches else None)
    if req.get("role_order"):
        order = [s.get("role") for s in slides]
        target = req["role_order"]
        add("role_order",target,order,None if not all(target) else target == order)
    lang = req.get("language")
    if lang:
        text = " ".join(s.get("text","") for page in audit.get("pages", []) for s in page.get("shapes", []))
        han, en = len(re.findall(r"[\u3400-\u9fff]",text)),len(re.findall(r"[A-Za-z]{2,}",text))
        good = (lang=="zh" and han>0 and han>=en) or (lang=="en" and en>0 and en>=han)
        add("language",lang,dict(han_characters=han,latin_words=en),True if good else None)
    for i, c in enumerate(req.get("constraints", []),1):
        add("task."+str(i),c.get("text",str(c)) if isinstance(c,dict) else str(c),
            c.get("kind","task") if isinstance(c,dict) else "task")
    for p in slides:
        if not p["sources"] or not p["claim"] or not p["notes"]:
            add(f"evidence.{p['page']}", "claim + sources + notes", "incomplete")
        if p["issues"]:
            add(f"page.{p['page']}","verify flagged objects",p["issues"])
    add("science","source coverage, numbers, figures, limitations, speaker notes and audience",
        "verify against the original materials")
    add("visual","check all rendered pages, typography and reserved regions",len(previews))
    return checks
