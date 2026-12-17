"""Offline contract projection and preflight. Only actual artifacts may supply output paths."""
import json
import math
from pathlib import Path
import re
import zipfile
from xml.etree import ElementTree as ET


MISSING = object()
TYPES = {"str": "string", "list": "array", "dict": "object", "int": "integer",
         "float": "number", "bool": "boolean", "file": "path", "filepath": "path",
         "file_path": "path", "artifact": "path", "directory": "dir"}
EXT = re.compile(r"\.(pptx|pdf|png|jpe?g|jsonl?|csv|tsv|txt|md|xlsx|zip|html|docx)$", re.I)
GROUPS = {
    "deck": "pptx slides_pptx deck_pptx presentation presentation_pptx editable_pptx "
            "editable_deck editable_presentation output_pptx ppt final_deck powerpoint 演示稿",
    "pdf": "presentation_pdf deck_pdf exported_pdf export_pdf preview_pdf rendered_pdf slides_pdf "
           "render_pdf pdf_export 导出件",
    "previews": "pngs preview_images png_previews slide_previews rendered_pages preview_pngs "
                "page_images preview_files thumbnails rendered_pngs preview_paths png_paths",
    "slides": "pages page_map slide_map slide_details slide_plan slide_manifest page_evidence "
              "slide_evidence slide_sources per_slide slide_mapping evidence_map",
    "sources": "citations references source_locations source_refs provenance_records",
    "slide_count": "page_count num_slides n_slides total_slides",
    "status": "run_status execution_status completion_status",
    "uncertainty": "uncertainties limitations caveats unknowns",
    "exceptions": "gaps warnings unresolved_issues missing_items",
    "mapping": "source_map source_mapping evidence_mapping slide_evidence_map page_mapping",
    "changes": "changelog change_log change_records revision_log edits",
    "evidence": "evidence_json evidence_manifest evidence_report",
    "audit": "audit_json qa_report validation_report audit_report",
    "review": "review_report review_md",
    "render": "render_report render_json rendering_report",
    "checks": "validation_checks quality_checks qa_checks",
    "notes": "speaker_notes script talk_track narration",
    "page": "slide_number slide_no page_number page_no slide_index slide slide_id page_index",
    "locator": "location source_locator citation_locator",
    "claim": "assertion key_claim takeaway",
    "seconds": "talk_seconds speaking_seconds",
}
ALIASES = {alias: k for k, names in GROUPS.items() for alias in names.split()}
FILES = {"deck", "pdf", "mapping", "changes", "evidence", "audit", "render", "review", "requirements"}
META = {"required", "required_files", "required_keys", "required_fields", "fields", "properties",
        "additionalProperties", "description", "title", "$schema", "$defs", "type", "items",
        "optional", "optional_fields", "version", "format", "notes", "instructions"}


def norm(k):
    return re.sub(r"[\s.-]+", "_", re.sub("([a-z])([A-Z])", r"\1_\2", str(k))).lower()


def canonical(key):
    k = norm(key)
    if k in ALIASES:
        return ALIASES[k]
    short = re.sub(r"_(?:file_)?paths?$|_files?$|_url$", "", k)
    return ALIASES.get(short, short)


def kind(spec):
    t = spec.get("type", "")
    if isinstance(t, list):
        t = next((x for x in t if x != "null"), "null")
    t = str(t).lower()
    if spec.get("format") in ("path", "file-path", "file_path"):
        return "path"
    return TYPES.get(t, t)


def path_hint(value, force=False):
    if not isinstance(value, str):
        return None
    s = value.strip().replace("\\", "/")
    for prefix in ("/app/output/", "./"):
        if s.startswith(prefix):
            s = s[len(prefix):]
    if (not s or s.startswith("/") or ":" in s or ".." in s.split("/") or
            any(c in s for c in "\n\r\0*?<>|{}") or len(s) > 512):
        return None
    if force or (EXT.search(s) and not re.search(r"\s", s)):
        return s
    return None


def shape(spec):
    if isinstance(spec, str):
        path = path_hint(spec)
        return {"type": "path", "value": path} if path else {"type": spec.lower()}
    if isinstance(spec, list):
        return {"type": "array", "items": spec[0] if spec else {}}
    return spec if isinstance(spec, dict) else {}


def expected(spec):
    for key in ("value", "path", "filename", "file_name", "const"):
        p = path_hint(spec.get(key), kind(spec) in {"path", "dir"} or key in ("path", "filename", "file_name"))
        if p:
            return p
    return None


def named(items):
    if isinstance(items, dict):
        return items
    if isinstance(items, str):
        items = [items]
    result = {}
    if isinstance(items, list):
        for item in items:
            if isinstance(item, str) and not path_hint(item):
                result[item] = {}
            if isinstance(item, dict):
                name = item.get("name") or item.get("key") or item.get("field")
                if isinstance(name, str):
                    result[name] = {k: v for k, v in item.items() if k not in ("name", "key", "field")}
    return result


def members(spec):
    """Unify direct maps, descriptor lists, required_fields and object schemas."""
    if not isinstance(spec, dict) or any(k in spec for k in ("enum", "const", "minItems",
                                                             "oneOf", "anyOf", "$ref")) and not (
            "properties" in spec or "fields" in spec):
        return {}, set()
    props = named(spec.get("properties")).copy()
    required = set()
    if "properties" not in spec and "fields" not in spec:
        if kind(spec) == "object" and isinstance(spec.get("value"), dict):
            props.update(spec["value"])
        elif not isinstance(spec.get("type"), (str, list)):
            reserved = META if any(k in spec for k in ("required", "required_files", "required_keys",
                                                        "required_fields", "$schema")) else set()
            props.update((k, v) for k, v in spec.items() if k not in reserved or
                         (k in ("title", "notes", "version") and isinstance(v, dict)))
            required.update(props)
    for key in ("fields", "required_fields", "required_keys", "required"):
        for k, v in named(spec.get(key)).items():
            if v or k not in props:
                props[k] = v
            if key != "fields" or "required" not in spec:
                required.add(k)
    for k, v in props.items():
        if isinstance(v, dict) and isinstance(v.get("required"), bool):
            if v["required"]:
                required.add(k)
            elif k not in named(spec.get("required")):
                required.discard(k)
    registry = spec.get("required_files")
    if isinstance(registry, dict):
        for k, specifier in registry.items():
            p = expected(shape(specifier))
            if k in props and p and not expected(shape(props[k])):
                desc = shape(props[k])
                props[k] = dict(desc, type=desc.get("type", "path"), value=p)
    return props, required


def root_spec(contract):
    if isinstance(contract, list):
        return {"fields": contract}
    return contract if isinstance(contract, dict) else {}


def file_requests(contract):
    """Return safe artifact filenames in declaration order; never materialize placeholders."""
    files = []

    def declared(node):
        if isinstance(node, str):
            p = path_hint(node, True)
            if p and EXT.search(p):
                files.append(p)
        elif isinstance(node, list):
            for child in node:
                declared(child)
        elif isinstance(node, dict) and node.get("required") is not False:
            for k, child in node.items():
                if path_hint(k):
                    declared(k)
                if k not in ("description", "title", "examples", "default", "enum", "optional"):
                    declared(child)

    def visit(spec):
        p = expected(spec)
        if p and kind(spec) != "dir":
            files.append(p)
        declared(spec.get("required_files"))
        for k in ("required", "required_fields", "required_keys"):
            vals = spec.get(k)
            if isinstance(vals, list):
                declared([x for x in vals if isinstance(x, str)])
        children, needs = members(spec)
        for k, child in children.items():
            if k in needs:
                visit(shape(child))
        if kind(spec) == "array":
            if spec.get("items"):
                visit(shape(spec["items"]))
            if isinstance(spec.get("value"), list):
                declared(spec["value"])
    visit(root_spec(contract))
    if isinstance(contract, list):
        declared([x for x in contract if isinstance(x, str)])
    return list(dict.fromkeys(files))


def strict(path):
    def unique(pairs):
        d = {}
        for k, v in pairs:
            if k in d:
                raise ValueError(f"Duplicate JSON key {k}")
            d[k] = v
        return d

    def reject(s):
        raise ValueError(f"Nonfinite JSON number {s}")

    def number(s):
        n = float(s)
        return n if math.isfinite(n) else reject(s)
    return json.loads(Path(path).read_text(encoding="utf-8-sig"), object_pairs_hook=unique,
                      parse_constant=reject, parse_float=number)


def inspect_file(out, name, directory=False):
    """Test a relative output without following links outside the output tree."""
    if not isinstance(name, str) or not path_hint(name, True) or name.startswith(("/", "\\")):
        return "invalid relative path"
    try:
        root = Path(out).resolve()
        f = (root / name.replace("\\", "/")).resolve()
        if not f.is_relative_to(root) or f == root:
            return "path escapes output"
        if directory:
            return None if f.is_dir() and any(f.iterdir()) else "missing or empty directory"
        if not f.is_file() or f.stat().st_size <= 0:
            return "missing or empty file"
        ext = f.suffix.lower()
        if ext == ".json":
            strict(f)
        elif ext in (".pptx", ".xlsx", ".docx", ".zip"):
            with zipfile.ZipFile(f) as z:
                if z.testzip():
                    return "bad archive checksum"
                if ext != ".zip":
                    part = {".pptx": "ppt/presentation.xml", ".xlsx": "xl/workbook.xml",
                            ".docx": "word/document.xml"}[ext]
                    doc = ET.fromstring(z.read(part))
                    if ext == ".pptx" and not doc.findall("./{*}sldIdLst/{*}sldId"):
                        return "presentation has no slides"
        elif ext == ".pdf":
            with f.open("rb") as stream:
                if b"%PDF-" not in stream.read(1024):
                    return "invalid PDF header"
                stream.seek(max(0, f.stat().st_size - 2048))
                if b"%%EOF" not in stream.read():
                    return "truncated PDF"
            try:
                from pypdf import PdfReader
                with f.open("rb") as stream:
                    if not len(PdfReader(stream).pages):
                        return "empty PDF"
            except ImportError:
                pass
        elif ext in (".png", ".jpg", ".jpeg"):
            try:
                from PIL import Image
                with Image.open(f) as im:
                    im.verify()
            except ImportError:
                with f.open("rb") as stream:
                    if not stream.read(8).startswith((b"\x89PNG\r\n\x1a\n", b"\xff\xd8")):
                        return "invalid image"
        elif ext in (".md", ".txt", ".csv", ".jsonl", ".tsv"):
            if not f.read_text(encoding="utf-8-sig").strip():
                return "empty text"
    except Exception as exc:
        return f"cannot open ({type(exc).__name__})"
    return None


def is_path(name, spec, at, data):
    if re.search(r"\.(?:checks|validation_checks|qa_checks|quality_checks)(?:\.|\[)", at):
        return False
    if isinstance(data, str) and data.replace("\\", "/").startswith("input/") and (
            re.search(r"\.(?:sources?|citations?|references?|inputs?)(?:\.|\[|$)", at)
            or norm(name) in ("source_path", "source_file", "input_path", "input_file")):
        return False
    n = norm(name)
    if kind(spec) in ("path", "dir") or expected(spec) is not None:
        return True
    if "." in at[2:] and not spec and data is None:
        return False
    return (
            n.endswith(("_path", "_paths", "_filename")) or
            n in ("deck", "pptx", "pdf", "previews", "preview", "presentation_pptx", "preview_png",
                  "preview_files", "required_files", "path") or
            (canonical(name) in FILES and isinstance(data, str) and bool(EXT.search(data))))


def lookup(key, context):
    if not isinstance(context, dict):
        return MISSING
    for k in (key, norm(key), canonical(key)):
        if k in context:
            return context[k]
    for k, v in context.items():
        if norm(k) == norm(key):
            return v
    return MISSING


def remap_status(v, spec):
    choices = spec.get("enum", [])
    if not isinstance(choices, list) or not choices or v in choices:
        return v
    groups = {"completed": {"ok", "pass", "success", "done", "complete", "completed", "通过", "完成"},
              "partial": {"partial", "incomplete", "needs_review", "review", "部分完成", "待核查"}}
    return next((x for x in choices if str(x).lower() in groups.get(v, set())), v)


def complete(case, out, values, overrides=None):
    """Build a result in memory. No case data or file is modified."""
    root = root_spec(case.get("output_contract"))
    issues = []
    values = dict(values, case_id=case.get("case_id"))
    values.setdefault("slide_count", len(values.get("slides") or []))
    overrides = overrides or {}
    props, required = members(root)
    if not props and case.get("output_contract") and not root.get("required_files"):
        issues.append("Review unsupported output_contract structure")
    if not root.get("additionalProperties") is False:
        for k in ("status", "deck", "pdf", "previews", "sources", "uncertainty", "changes",
                  "evidence", "exceptions", "checks"):
            if k in values and values[k] is not None:
                props.setdefault(k, {})
    if "case_id" not in props:
        props["case_id"] = {}
    required.add("case_id")
    for k in overrides:
        if k in props or root.get("additionalProperties") is not False:
            props.setdefault(k, {})

    def project(key, raw, local, user, at, mandatory, item=False):
        spec = shape(raw)
        t = kind(spec)
        data = local if item else lookup(key, local)
        if data is MISSING and not item and local is not values and key in values:
            data = values[key]
        if user is not MISSING and not isinstance(user, dict):
            data = user
        fixed = expected(spec)
        if fixed:
            data = fixed
        if key == "case_id" and at == "$.case_id":
            data = case.get("case_id")
        if canonical(key) == "status" and not item:
            data = remap_status(values.get("status", "partial"), spec)
        if key == "required_files" and data is MISSING:
            data = [p for p in file_requests(root) if p != "result.json"]
        if data is MISSING and canonical(key) in ("outputs", "files", "artifacts", "deliverables"):
            catalog = {k: values[k] for k in sorted(FILES | {"previews"}) if values.get(k)}
            data = ([x for v in catalog.values() for x in (v if isinstance(v, list) else [v])
                     if isinstance(x, str)] if t == "array" else catalog)
        if t == "array" and not isinstance(data, list):
            if canonical(key) in ("mapping", "evidence", "slides") and values.get("slides"):
                data = values["slides"]
            elif canonical(key) == "notes" and values.get("slides"):
                data = [s["notes"] for s in values["slides"] if s.get("notes")]
            elif isinstance(data, str):
                data = [data]
            elif isinstance(spec.get("value"), list) and all(path_hint(x) for x in spec["value"]):
                data = spec["value"]
        children, needs = members(spec)
        if children or t == "object":
            obj = dict(data) if isinstance(data, dict) else {}
            if isinstance(user, dict):
                obj.update(user)
            if children:
                if not mandatory and data is MISSING and user is MISSING and not any(
                        lookup(k, values) is not MISSING or expected(shape(s)) for k, s in children.items()):
                    return MISSING
                result = {}
                for k, s in children.items():
                    source = obj if item or lookup(k, obj) is not MISSING else values
                    v = project(k, s, source, user.get(k, MISSING) if isinstance(user, dict)
                                else MISSING, f"{at}.{k}", k in needs)
                    if v is not MISSING:
                        result[k] = v
                return result
            if obj or isinstance(data, dict):
                return obj
        if isinstance(data, list) and t == "array":
            sub = spec.get("items", {})
            if not sub and isinstance(spec.get("value"), list) and spec["value"] and isinstance(spec["value"][0], dict):
                sub = spec["value"][0]
            return [project(key, sub, v, MISSING, f"{at}[{i}]", True, True) for i, v in enumerate(data)]
        if data is MISSING or data is None:
            if mandatory:
                issues.append(f"{at}: no verified value; supply evidence or override")
                return None
            return MISSING
        if isinstance(data, str) and is_path(key, spec, at, data):
            msg = inspect_file(out, data, t == "dir")
            if msg:
                if not mandatory:
                    return MISSING
                issues.append(f"{at}: {msg}")
                return None
        return data

    result = {}
    for key, raw in props.items():
        v = project(key, raw, values, overrides.get(key, MISSING), f"$.{key}", key in required)
        if v is not MISSING:
            result[key] = v

    def sanitize(data, at):
        if isinstance(data, dict):
            return {k: sanitize(v, f"{at}.{k}") for k, v in data.items()}
        if isinstance(data, list):
            return [sanitize(v, f"{at}[{i}]") for i, v in enumerate(data)]
        if absolute(data) or (isinstance(data, float) and not math.isfinite(data)):
            issues.append(f"{at}: absolute path or non-finite value removed")
            return None
        return data

    result = sanitize(result, "$")
    issues.extend(validate(case, out, result))
    issues = list(dict.fromkeys(issues))
    if issues:
        for key in result:
            if canonical(key) == "status":
                result[key] = remap_status("partial", shape(props.get(key, {})))
        if root.get("additionalProperties") is not False or "exceptions" in result:
            if isinstance(result.get("exceptions", []), list):
                result["exceptions"] = list(dict.fromkeys([*result.get("exceptions", []), *issues])) if all(
                    isinstance(x, str) for x in result.get("exceptions", [])) else result["exceptions"]
    return result, issues


def absolute(x):
    return isinstance(x, str) and (x.startswith(("/", "\\")) or bool(re.match(r"^[a-zA-Z]:[/\\]", x)))


def validate(case, out, result):
    errors = []
    root = root_spec(case.get("output_contract"))
    if not isinstance(result, dict):
        return ["Result must be an object"]
    if ("case_id" not in case or "case_id" not in result or type(case["case_id"]) is not type(result["case_id"])
            or case["case_id"] != result["case_id"]):
        errors.append("Check case_id against case.json")
    checked = {}

    def check_file(path, at, folder=False):
        if not isinstance(path, str):
            errors.append(f"{at}: expected relative path")
            return
        if (path, folder) not in checked:
            checked[path, folder] = inspect_file(out, path, folder)
        msg = checked[path, folder]
        if msg:
            errors.append(f"{at}: {msg}")

    def check(data, spec, name, at):
        t = kind(spec)
        if absolute(data):
            errors.append(f"{at}: absolute path prohibited")
        if isinstance(data, float) and not math.isfinite(data):
            errors.append(f"{at}: nonfinite number")
        if ("const" in spec and data != spec["const"]) or ("enum" in spec and data not in spec["enum"]):
            errors.append(f"{at}: value outside contract")
        types = {"object": isinstance(data, dict), "array": isinstance(data, list),
                 "integer": type(data) is int, "number": type(data) in (int, float),
                 "boolean": type(data) is bool, "string": isinstance(data, str), "null": data is None}
        accepted = spec["type"] if isinstance(spec.get("type"), list) else [t]
        if not any(types.get(x, True) for x in accepted):
            errors.append(f"{at}: expected {accepted}")
        if data is None and "null" in accepted:
            return
        if isinstance(data, dict):
            children, needs = members(spec)
            for key in sorted(needs - data.keys()):
                errors.append(f"{at}.{key}: required field missing")
            for k, v in data.items():
                if spec.get("additionalProperties") is False and k not in children and not (
                        at == "$" and k == "case_id"):
                    errors.append(f"{at}.{k}: unexpected field")
                check(v, shape(children.get(k, {})), k, f"{at}.{k}")
        elif isinstance(data, list):
            if len(data) < spec.get("minItems", 0) or len(data) > spec.get("maxItems", len(data)):
                errors.append(f"{at}: array length outside contract")
            for i, v in enumerate(data):
                check(v, shape(spec.get("items", {})), name, f"{at}[{i}]")
        elif is_path(name, spec, at, data):
            if expected(spec) and data != expected(spec):
                errors.append(f"{at}: different filename from contract")
            check_file(data, at, t == "dir")
        elif isinstance(data, str) and len(data) < spec.get("minLength", 0):
            errors.append(f"{at}: string too short")
        elif type(data) in (int, float) and not spec.get("minimum", data) <= data <= spec.get("maximum", data):
            errors.append(f"{at}: number outside limits")
    check(result, root, "", "$")
    for path in file_requests(case.get("output_contract")):
        if path != "result.json":
            check_file(path, f"required file {path}")
    return list(dict.fromkeys(errors))
