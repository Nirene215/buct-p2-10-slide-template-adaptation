"""Screen numeric tokens against located source passages. Never infer agreement of meanings."""
from pathlib import Path
import re
import unicodedata
from common import read_json, digest


def numbers(text):
    normalized = unicodedata.normalize("NFKC", str(text)).replace("−","-")
    return set(re.findall(r"(?<![.\d])[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?[%‰]?",normalized))


def source_content(obj):
    parts = [obj.get("text","")]
    if obj.get("table"):
        parts.extend(str(cell) for row in obj["table"] for cell in row)
    for series in obj.get("chart",{}).get("series",[]):
        for entry in series.values():
            cache = entry["cache"]
            for layer in cache if isinstance(cache,list) else [cache]:
                parts.extend(str(v) for v in layer.values())
    return " ".join(parts)


def read_passage(file, locator, source, catalog, cache):
    path = Path(file)
    if file not in cache:
        row = catalog.get(file)
        if row and row[0].get("sha256") != digest(path):
            return None
        if path.suffix.lower() in (".txt",".md",".tsv",".csv"):
            cache[file] = path.read_text("utf-8-sig").splitlines()
        elif row and row[0].get("text") and path.suffix.lower()==".pdf":
            parts = re.split(r"^===== PDF p\.(\d+) =====\s*$",
                             (row[1]/row[0]["text"]).read_text("utf-8"),flags=re.M)
            cache[file] = {int(k):v for k,v in zip(parts[1::2],parts[2::2])}
        elif row and row[0].get("structure"):
            cache[file] = read_json(row[1]/row[0]["structure"])["slides"]
        else:
            return None
    data = cache[file]
    if isinstance(data,dict):
        return data.get(source.get("pdf_page"))
    if data and isinstance(data[0],str):
        match = re.fullmatch(r"L(\d+)(?:-L?(\d+))?",locator,re.I)
        if match:
            first,last=int(match[1]),int(match[2] or match[1])
            if 1<=first<=last<=len(data):
                return "\n".join(data[first-1:last])
        if source.get("quote") and source["quote"] in "\n".join(data):
            matches = [v for v in data if source["quote"] in v]
            return matches[0] if len(matches)==1 else source["quote"]
    if data and isinstance(data[0],dict):
        match = re.fullmatch(r"slide (\d+) (?:#(\d+)|(notes))",locator,re.I)
        if match and 0 < int(match[1]) <= len(data):
            slide = data[int(match[1])-1]
            if match[3]:
                return slide.get("notes")
            shape = next((s for s in slide["shapes"] if s.get("id")==int(match[2])),None)
            if shape:
                return source_content(shape)
    return None


def screen(plan, audit):
    catalog, cache = {},{}
    if plan.get("inventory"):
        inventory = Path(plan["inventory"])
        for e in read_json(inventory)["files"]:
            base = (inventory.parent/e["dir"]).resolve()
            if base.is_relative_to(inventory.parent):
                catalog[str(Path(e["input"]).resolve())] = (e,base)
    declared = set(plan.get("materials",[])) | {plan.get("source_deck"),plan.get("template")}
    for page,record in zip(plan.get("slides",[]),audit.get("pages",[])):
        strings = [s.get("text","") for s in record["shapes"] if s.get("role") not in ("footer","number")]
        strings.extend([page.get("claim",""),page.get("notes","")])
        for block in page.get("blocks",[]):
            if "table" in block:
                strings.extend(str(v) for r in block["table"] for v in r)
            if "chart" in block:
                strings.extend(str(v) for r in block["chart"]["series"].values() for v in r)
        tokens = numbers(" ".join(str(s) for s in strings))
        coverage = {k:[] for k in sorted(tokens)}
        located = []
        for i,s in enumerate(page.get("sources",[]),1):
            if not isinstance(s,dict) or not s.get("file") or s["file"] not in declared:
                continue
            try:
                passage = read_passage(s["file"],str(s.get("locator","")),s,catalog,cache)
            except (OSError,ValueError,TypeError,KeyError):
                passage = None
            if not passage:
                continue
            located.append(i)
            for token in numbers(passage) & tokens:
                coverage[token].append(i)
        missing = [v for v,refs in coverage.items() if not refs]
        record["numeric_evidence"] = dict(source_indices=located,token_sources=coverage,
                                          unlocated=missing,scope="literal token overlap only")
        if missing:
            record["review"].append("Check unmatched numbers, units, rounding and derivations: "+", ".join(missing))
        if page.get("sources") and not located:
            record["review"].append("No machine-readable locator; verify original passage or figure")
        if record["review"] and audit.get("status")=="ok":
            audit["status"]="review"
