"""File discipline shared by the compiler and the independent re-open check."""
from pathlib import Path
import hashlib
import json
import os
import tempfile
import zipfile

VERSION = "2.0.0"


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def save_json(path, data):
    text = json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n"
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=path.parent, delete=False) as f:
        f.write(text)
    os.replace(f.name, path)


def digest(path):
    h = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def open_deck(path):
    from pptx.opc.constants import CONTENT_TYPE as CT
    from pptx.package import Package
    with zipfile.ZipFile(path) as z:
        if any(n.lower().endswith("vbaproject.bin") for n in z.namelist()):
            raise ValueError("Macro-enabled input is unsupported")
    part = Package.open(str(path)).main_document_part
    if part.content_type == CT.PML_TEMPLATE_MAIN:
        part._content_type = CT.PML_PRESENTATION_MAIN
        part.__dict__.pop("content_type", None)
    if part.content_type != CT.PML_PRESENTATION_MAIN:
        raise ValueError(f"Expected a PPTX/POTX file: {path}")
    return part.presentation


def load(plan_path, output):
    plan_path = Path(plan_path).resolve()
    out = Path(output).resolve()
    plan = read_json(plan_path)
    base = plan_path.parent
    name = plan.get("deck", "presentation.pptx")
    if not name.lower().endswith(".pptx") or "/" in name or "\\" in name or ":" in name:
        raise ValueError("deck must be a simple .pptx filename")
    if not isinstance(plan.get("slides"), list) or not plan["slides"]:
        raise ValueError("slides must be a nonempty list")
    files = [plan["template"], *plan.get("materials", [])]
    if plan.get("source_deck"):
        files.append(plan["source_deck"])
    if plan.get("inventory"):
        files.append(plan["inventory"])
    for s in plan["slides"]:
        files.extend(b["image"] for b in s.get("blocks", []) if "image" in b)
    files = {f: (base / f).resolve() for f in files}
    outputs = {(out / n).resolve() for n in (name, "evidence.json", "audit.json")}
    if (set(files.values()) | {plan_path}) & outputs:
        raise ValueError("Use a separate output directory; an input would be overwritten")
    for path in files.values():
        if not path.is_file():
            raise FileNotFoundError(path)
    return plan, files, out / name
