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
         "file_path": "path", "artifact": "path", "directory": "dir", "folder": "dir",
         "paths": "array", "path[]": "array", "list[path]": "array", "array[path]": "array"}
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
    "duration_seconds": "total_seconds duration_sec talk_duration_seconds",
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
    "notes": "speaker_notes notes_md speaker_notes_md script talk_track narration",
    "page": "slide_number slide_no page_number page_no slide_index slide slide_id page_index",
    "locator": "location source_locator citation_locator",
    "claim": "assertion key_claim takeaway",
    "seconds": "talk_seconds speaking_seconds",
}
ALIASES = {alias: k for k, names in GROUPS.items() for alias in names.split()}
FILES = {"deck", "pdf", "mapping", "changes", "evidence", "audit", "render", "review", "requirements", "notes",
         "fixes", "template_trace"}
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
    t = TYPES.get(str(t).lower(), str(t).lower())
    if t != "array" and spec.get("format") in ("path", "file-path", "file_path", "filepath"):
        return "path"
    if not t and "items" in spec:
        return "array"
    return t


def path_hint(value, force=False):
    if not isinstance(value, str):
        return None
    s = value.strip().replace("\\", "/")
    for prefix in ("/app/output/", "./"):
        if s.startswith(prefix):
            s = s[len(prefix):]
    if (not s or s.startswith("/") or ":" in s or ".." in s.split("/") or
            any(c in s for c in '\n\r\0*?<>|{}"') or any(ord(c) < 32 for c in s) or len(s) > 512):
        return None
    if force or (EXT.search(s) and not re.search(r"\s", s)):
        return s
    return None


def shape(spec):
    if isinstance(spec, str):
        path = path_hint(spec)
        return {"type": "path", "value": path} if path else {"type": spec.lower()}
    if isinstance(spec, list):
        if spec and all(path_hint(v) or (isinstance(v, dict) and expected(v)) for v in spec):
            return {"type": "array", "items": "path", "value": spec}
        return {"type": "array", "items": spec[0] if spec else {}}
    return spec if isinstance(spec, dict) else {}


def path_literal(spec):
    """A fixed output name is a constraint, never a fallback for arbitrary content."""
    if kind(spec) in ("array", "object") or "fields" in spec or "properties" in spec:
        return None
    for key in ("path", "filename", "file_name", "value", "const"):
        val = spec.get(key)
        if not isinstance(val, str):
            continue
        if kind(spec) in ("path", "dir") or (key in ("path", "filename", "file_name") and EXT.search(val)):
            return val
        if key in ("value", "const") and EXT.search(val) and not re.search(r"\s", val):
            return val
    return None


def expected(spec):
    return path_hint(path_literal(spec), True)


def item_spec(spec):
    if str(spec.get("type")).lower() in ("paths", "path[]", "list[path]", "array[path]"):
        return {"type": "path"}
    if "items" in spec:
        return shape(spec["items"])
    seq = spec.get("value")
    if isinstance(seq, list) and seq and isinstance(seq[0], dict):
        return shape(seq[0])
    return {}


def path_list(spec):
    seq = spec.get("value")
    if kind(spec) == "array" and isinstance(seq, list) and seq:
        names = [path_literal(v) if isinstance(v, dict) else v for v in seq]
        if all(isinstance(v, str) and (kind(item_spec(spec)) == "path" or EXT.search(v)) for v in names):
            return names
    return []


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


def file_entries(registry, label=None):
    """Iterate explicit required_files entries, ignoring prose and sample values."""
    if isinstance(registry, str):
        yield label, registry
    elif isinstance(registry, list):
        for child in registry:
            yield from file_entries(child, label)
    elif isinstance(registry, dict) and registry.get("required") is not False:
        name = registry.get("name") or registry.get("key") or registry.get("field")
        if isinstance(name, str):
            if EXT.search(name):
                yield label, name
                return
            label = name
        for attr in ("path", "filename", "file_name", "file", "value"):
            if isinstance(registry.get(attr), (str, list)):
                yield from file_entries(registry[attr], label)
                return
        for key, child in registry.items():
            if child is False or (isinstance(child, dict) and child.get("required") is False):
                continue
            if EXT.search(key):
                yield label, key
            elif key not in {"name", "field", "key", "type", "required", "description",
                              "examples", "default", "enum", "example", "optional"}:
                yield from file_entries(child, key)


def members(spec):
    """Return recognized object fields and the subset declared mandatory."""
    if not isinstance(spec, dict):
        return {}, set()
    props = named(spec.get("properties")).copy()
    required = set()
    explicit = any(isinstance(spec.get(k), (str, list, dict))
                   for k in ("required", "required_keys", "required_fields"))
    direct = (not isinstance(spec.get("type"), (str, list)) and not path_literal(spec) and not kind(spec)
              and not any(k in spec for k in ("enum", "const", "items", "oneOf", "anyOf", "$ref",
                                                "minimum", "maximum", "minLength", "maxLength", "pattern")))
    if "properties" not in spec and "fields" not in spec:
        if kind(spec) == "object" and isinstance(spec.get("value"), dict):
            props.update(spec["value"])
        elif direct:
            reserved = META if set(spec) & {"required", "required_files", "required_keys",
                       "required_fields", "optional_fields", "$schema", "additionalProperties"} else {"description", "examples", "example"}
            props.update((k, v) for k, v in spec.items() if k not in reserved or
                         (k in ("title", "notes", "version") and (isinstance(v, dict)
                          or v in ("string", "path", "array", "integer"))))
        if not explicit:
            required.update(props)
    for key in ("fields", "required_fields", "required_keys", "required", "optional_fields"):
        for k, v in named(spec.get(key)).items():
            if v or k not in props:
                props[k] = v
            if key not in ("fields", "optional_fields") or (key == "fields" and not explicit):
                required.add(k)
    for k, v in props.items():
        if isinstance(v, dict) and isinstance(v.get("required"), bool):
            if v["required"]:
                required.add(k)
            elif not explicit:
                required.discard(k)
    registry = {}
    for key, raw in file_entries(spec.get("required_files")):
        if key in props and path_hint(raw, True):
            registry.setdefault(key, []).append(path_hint(raw, True))
    for k, paths in registry.items():
        desc = shape(props[k])
        if not expected(desc) and not path_list(desc):
            if len(paths) > 1 or kind(desc) == "array":
                props[k] = dict(desc, type="array", items="path", value=paths)
            elif not kind(desc) or kind(desc) in ("string", "path"):
                props[k] = dict(desc, type="path", value=paths[0])
    return props, required


def root_spec(contract):
    if isinstance(contract, list):
        return {"fields": contract}
    if isinstance(contract, dict):
        label = contract.get("name") or contract.get("field") or contract.get("key")
        if isinstance(label, str) and isinstance(contract.get("type"), str):
            return {"fields": [contract]}
        return contract
    return {}


def reference(at):
    parts = [canonical(k) for k in re.findall(r"\.([^.[\]]+)", at)]
    return any(k in {"sources", "source", "citation", "inputs", "input", "reference", "checks",
                     "template", "starter"} for k in parts)


def file_requests(contract, issues=None):
    """Return only safe, mandatory output filenames in declaration order."""
    files = []

    def add(raw, at):
        p = path_hint(raw, True)
        if p:
            files.append(p)
        elif issues is not None:
            issues.append(f"{at}: invalid required file path")

    def visit(spec, at):
        if reference(at):
            return
        if kind(spec) != "dir" and path_literal(spec) is not None:
            add(path_literal(spec), at)
        for _, raw in file_entries(spec.get("required_files")):
            add(raw, at + ".required_files")
        for k in ("required", "required_fields", "required_keys", "fields"):
            seq = spec.get(k)
            if isinstance(seq, list):
                for x in seq:
                    if isinstance(x, str) and EXT.search(x):
                        add(x, at + "." + k)
        children, needs = members(spec)
        for k, child in children.items():
            if k in needs:
                visit(shape(child), f"{at}.{k}")
        if kind(spec) == "array":
            if path_list(spec):
                for v in path_list(spec):
                    add(v, at)
            elif spec.get("items"):
                visit(item_spec(spec), at + "[]")
    visit(root_spec(contract), "$")
    return list(dict.fromkeys(files))


def strict(path):
    return strict_json(Path(path).read_text(encoding="utf-8-sig"))


def strict_json(text):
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
    return json.loads(text, object_pairs_hook=unique,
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
        with f.open("rb") as stream:
            stream.read(1)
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
            if ext == ".pptx":
                try:
                    from pptx import Presentation
                    for slide in Presentation(str(f)).slides:
                        _ = slide.slide_layout.slide_master
                except ImportError:
                    pass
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
                with Image.open(f) as im:
                    im.load()
            except ImportError:
                with f.open("rb") as stream:
                    if not stream.read(8).startswith((b"\x89PNG\r\n\x1a\n", b"\xff\xd8")):
                        return "invalid image"
        elif ext in (".md", ".txt", ".csv", ".jsonl", ".tsv", ".html"):
            text = f.read_text(encoding="utf-8-sig").strip()
            if not text:
                return "empty text"
            if ext == ".jsonl":
                for line in text.splitlines():
                    if line.strip():
                        strict_json(line)
    except Exception as exc:
        return f"cannot open ({type(exc).__name__})"
    return None


def is_path(name, spec, at, data):
    if reference(at):
        return False
    n = norm(name)
    if kind(spec) in ("path", "dir") or path_literal(spec) is not None:
        return True
    if "." in at[2:] and not spec and data is None:
        return False
    return (n.endswith(("_path", "_paths", "_filename", "_filenames")) or
            n in ("deck", "pptx", "pdf", "previews", "preview", "presentation_pptx", "preview_png",
                  "preview_files", "required_files", "path", "paths", "filename") or
            (canonical(name) in FILES | {"previews", "files", "outputs", "artifacts", "deliverables"}
             and isinstance(data, str) and bool(EXT.search(data))))


def lookup(key, context):
    if not isinstance(context, dict):
        return MISSING
    for k in (key, norm(key), canonical(key)):
        if k in context:
            return context[k]
    if norm(key) in ("file", "path", "file_path", "source_file", "source_path"):
        for k in ("file", "path", "source_file", "source_path"):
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
    # finish supplies an authoritative export catalog. A valid but obsolete PDF or
    # preview left over in the directory must not become the current deliverable.
    aliases = values.pop("_verified_exports", None)
    verified = None if aliases is None else set(aliases) | {
        values.get("deck"), values.get("pdf"), *(values.get("previews") or [])}
    if isinstance(values.get("slides"), list):
        values.setdefault("slide_count", len(values["slides"]))
    props, required = members(root)
    if not props and case.get("output_contract") and not root.get("required_files") and not file_requests(root):
        issues.append("Review unsupported output_contract structure")
    open_root = root.get("additionalProperties", True) is True
    if open_root:
        for k in ("status", "deck", "pdf", "previews", "sources", "uncertainty", "changes",
                  "evidence", "exceptions", "checks", "fixes", "template_trace"):
            if k in values and values[k] is not None and not any(canonical(x) == k for x in props):
                props.setdefault(k, {})
    props.setdefault("case_id", {})
    required.add("case_id")
    if overrides is not None and not isinstance(overrides, dict):
        issues.append("Custom answers must be an object")
        overrides = {}
    overrides = overrides or {}
    for k in overrides:
        if k in props or open_root:
            props.setdefault(k, {})
        else:
            issues.append(f"$.{k}: unknown answer field")

    checked = {}

    def inspect(name, folder):
        if (verified is not None and not folder and name.lower().endswith((".pptx", ".pdf", ".png"))
                and path_hint(name, True) not in verified):
            return "no verified export for this version"
        if (name, folder) not in checked:
            checked[name, folder] = inspect_file(out, name, folder)
        return checked[name, folder]

    def project(key, raw, local, user, at, mandatory, item=False):
        spec = shape(raw)
        t = kind(spec)
        data = local if item else lookup(key, local)
        # Verified fields always win. Answers can fill an unknown child of a custom object.
        protected = (key == "case_id" or canonical(key) in
                     FILES | {"status", "checks", "previews", "slides", "sources", "slide_count",
                              "uncertainty", "exceptions", "duration_seconds", "required_files"})
        if protected or (data is not MISSING and data is not None):
            user = MISSING
        if user is not MISSING:
            data = user
        if not reference(at):
            if expected(spec):
                data = expected(spec)
            if path_list(spec):
                data = [path_hint(x, True) for x in path_list(spec)]
        if key == "case_id" and at == "$.case_id":
            data = case.get("case_id")
        if canonical(key) == "status" and not item and not reference(at) and "[" not in at:
            data = remap_status(values.get("status", "partial"), spec)
        if key == "required_files" and data is MISSING:
            data = [p for p in file_requests(root) if p != "result.json"]
        if data is MISSING and canonical(key) in ("outputs", "files", "artifacts", "deliverables"):
            catalog = {k: values[k] for k in sorted(FILES | {"previews"}) if values.get(k)}
            data = ([x for v in catalog.values() for x in (v if isinstance(v, list) else [v])
                     if isinstance(x, str)] if t == "array" else catalog)
        if t == "array" and isinstance(data, list) and canonical(key) == "sources" and (
                kind(item_spec(spec)) in ("string", "path")):
            data = [lookup("file", x) if isinstance(x, dict) else x for x in data]
        if t == "array" and not isinstance(data, list) and not item:
            if (canonical(key) in ("mapping", "evidence", "slides") and values.get("slides")
                    and kind(item_spec(spec)) != "path"):
                data = values["slides"]
            elif canonical(key) == "notes" and values.get("slides") and kind(item_spec(spec)) != "path":
                data = [s.get("notes") for s in values["slides"]]
            elif isinstance(data, str):
                data = [data]
        children, needs = members(spec)
        if children:
            if not mandatory and data is MISSING:
                return MISSING
            obj = data if isinstance(data, dict) else {}
            if isinstance(data, str) and not reference(at) and is_path(key, {}, at, data):
                obj = {"path": data, "filename": data}
            # A nested deliverables object may use aliases from the global artifact catalog.
            # A per-slide row or citation must use its own attributes only.
            row = "[" in at or reference(at)
            result = {}
            for k, s in children.items():
                nested = user.get(k, MISSING) if isinstance(user, dict) else MISSING
                local_data = obj if row or lookup(k, obj) is not MISSING else values
                if user is not MISSING and not row:
                    local_data = values
                v = project(k, s, local_data, nested, f"{at}.{k}", k in needs)
                if v is not MISSING:
                    result[k] = v
            if isinstance(user, dict) and spec.get("additionalProperties", True) is not False:
                result.update((k, v) for k, v in user.items() if k not in children)
            return result
        if isinstance(data, list) and t == "array":
            sub = item_spec(spec)
            if path_list(spec) and not reference(at):
                sub = {"type": "path"}
            return [project(key, sub, v, MISSING, f"{at}[{i}]", True, True) for i, v in enumerate(data)]
        if data is None and (t == "null" or isinstance(spec.get("type"), list) and "null" in spec["type"]):
            return None
        if data is MISSING or data is None:
            if mandatory:
                issues.append(f"{at}: no verified value; supply evidence or override")
                return None
            return MISSING
        if isinstance(data, str) and is_path(key, spec, at, data):
            msg = inspect(data, t == "dir")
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

    def sanitize(data, at, name, spec):
        if isinstance(data, dict):
            children, _ = members(spec)
            return {k: sanitize(v, f"{at}.{k}", k, shape(children.get(k))) for k, v in data.items()}
        if isinstance(data, list):
            return [sanitize(v, f"{at}[{i}]", name, item_spec(spec)) for i, v in enumerate(data)]
        if absolute(data) or (isinstance(data, float) and not math.isfinite(data)):
            issues.append(f"{at}: absolute path or non-finite value removed")
            return None
        if isinstance(data, str) and is_path(name, spec, at, data):
            msg = inspect(data, kind(spec) == "dir")
            if msg:
                issues.append(f"{at}: {msg}")
                return None
        return data

    result = sanitize(result, "$", "", root)
    if verified is not None:
        for path in file_requests(root):
            if path.lower().endswith((".pptx", ".pdf", ".png")) and path not in verified:
                issues.append(f"required file {path}: no verified export for this version")
    issues.extend(validate(case, out, result))
    issues = list(dict.fromkeys(issues))
    if issues:
        def partial(obj, fields, at):
            for key, value in obj.items():
                spec = shape(fields.get(key))
                if canonical(key) == "status":
                    obj[key] = remap_status("partial", spec)
                elif isinstance(value, dict) and not reference(f"{at}.{key}"):
                    partial(value, members(spec)[0], f"{at}.{key}")
        partial(result, props, "$")
        key = next((k for k in result if canonical(k) == "exceptions"), "exceptions")
        if open_root or key in result:
            prev = result.get(key, [])
            if isinstance(prev, list) and all(isinstance(x, str) for x in prev):
                result[key] = list(dict.fromkeys([*prev, *issues]))
    return result, issues


def absolute(x):
    if not isinstance(x, str):
        return False
    s = x.strip().replace("\\", "/")
    return s.startswith("/") or bool(re.match(r"^(?:[a-z]:/|file:/)", s, re.I))


def validate(case, out, result, current_export=None):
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
        elif current_export and not folder and path.lower().endswith((".pptx", ".pdf", ".png")):
            if not current_export(path):
                errors.append(f"{at}: not an export of this deck version")

    def check(data, spec, name, at):
        t = kind(spec)
        if any(k in spec for k in ("$ref", "$dynamicRef", "$recursiveRef", "oneOf", "anyOf", "allOf", "if")):
            errors.append(f"{at}: review complex schema constraints locally")
        if absolute(data):
            errors.append(f"{at}: absolute path prohibited")
        if isinstance(data, float) and not math.isfinite(data):
            errors.append(f"{at}: nonfinite number")

        def matches(v):
            return data == v and isinstance(data, bool) == isinstance(v, bool)

        if (("const" in spec and not matches(spec["const"])) or
                ("enum" in spec and (not isinstance(spec["enum"], list)
                                     or not any(matches(v) for v in spec["enum"])))):
            errors.append(f"{at}: value outside contract")
        types = {"object": isinstance(data, dict), "array": isinstance(data, list),
                 "integer": type(data) is int, "number": type(data) in (int, float),
                 "boolean": type(data) is bool, "string": isinstance(data, str), "null": data is None,
                 "path": isinstance(data, str), "dir": isinstance(data, str)}
        accepted = ([kind({"type": t0}) for t0 in spec["type"]]
                    if isinstance(spec.get("type"), list) else [t])
        children, needs = members(spec)
        if not t and (children or "properties" in spec or "fields" in spec):
            accepted = ["object"]
        if not any(types.get(x, True) for x in accepted):
            errors.append(f"{at}: expected {accepted}")
        if data is None and "null" in accepted:
            return
        if isinstance(data, dict):
            for key in sorted(needs - data.keys()):
                errors.append(f"{at}.{key}: required field missing")
            for k, v in data.items():
                if spec.get("additionalProperties") is False and k not in children and not (
                        at == "$" and k == "case_id"):
                    errors.append(f"{at}.{k}: unexpected field")
                extra = spec.get("additionalProperties")
                sub = shape(children.get(k, extra if isinstance(extra, dict) else {}))
                if k in needs and v is None and "null" not in (
                        sub.get("type") if isinstance(sub.get("type"), list) else [kind(sub)]):
                    errors.append(f"{at}.{k}: null required value")
                check(v, sub, k, f"{at}.{k}")
        elif isinstance(data, list):
            if len(data) < spec.get("minItems", 0) or len(data) > spec.get("maxItems", len(data)):
                errors.append(f"{at}: array length outside contract")
            sub = item_spec(spec)
            if path_list(spec) and not reference(at):
                if data != [path_hint(v, True) for v in path_list(spec)]:
                    errors.append(f"{at}: paths differ from contract")
                sub = {"type": "path"}
            for i, v in enumerate(data):
                check(v, sub, name, f"{at}[{i}]")
        elif is_path(name, spec, at, data):
            if expected(spec) and data != expected(spec):
                errors.append(f"{at}: different filename from contract")
            check_file(data, at, t == "dir")
        elif isinstance(data, str) and not spec.get("minLength", 0) <= len(data) <= spec.get("maxLength", len(data)):
            errors.append(f"{at}: string length outside contract")
        elif type(data) in (int, float) and not spec.get("minimum", data) <= data <= spec.get("maximum", data):
            errors.append(f"{at}: number outside limits")
    check(result, root, "", "$")
    for path in file_requests(case.get("output_contract"), errors):
        if path != "result.json":
            check_file(path, f"required file {path}")
    return list(dict.fromkeys(errors))
