"""Read-only checks against the actual contract, manifest versions and exported files."""
import argparse
import hashlib
import json
from pathlib import Path
import sys


def unique(items):
    obj = {}
    for k, v in items:
        if k in obj:
            raise ValueError(f"Duplicate JSON key {k}")
        obj[k] = v
    return obj


def strict(path):
    def reject(s):
        raise ValueError(f"Nonfinite JSON number {s}")
    return json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique,
                      parse_constant=reject)


def names(spec):
    if isinstance(spec, dict):
        return list(spec)
    if isinstance(spec, list):
        return [s if isinstance(s, str) else s.get("name", s.get("key"))
                for s in spec if isinstance(s, (dict, str))]
    return []


def fields(contract):
    if isinstance(contract, list):
        return names(contract)
    if not isinstance(contract, dict):
        return []
    if isinstance(contract.get("properties"), dict):
        return names(contract.get("required", [])) if contract.get("type") == "object" or (
            "required" in contract) else list(contract["properties"])
    if any(k in contract for k in ("required_fields", "fields", "required_keys")):
        return [k for key in ("required_fields", "fields", "required_keys")
                for k in names(contract.get(key, []))]
    if isinstance(contract.get("required"), list):
        return names(contract["required"])
    return list(contract)


def match(root, rel, expected, errors):
    p = (root / rel).resolve()
    if not p.is_relative_to(root) or not p.is_file() or not expected:
        errors.append(f"Missing file or recorded hash: {rel}")
        return
    h = hashlib.sha256()
    with p.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1048576), b""):
            h.update(chunk)
    if h.hexdigest() != expected:
        errors.append(f"File changed since inspection: {rel}")


def verify(casefile, root):
    case, result = strict(casefile), strict(root / "result.json")
    errors, review = [], []
    if ("case_id" not in case or "case_id" not in result or result["case_id"] != case["case_id"]
            or type(result["case_id"]) is not type(case["case_id"])):
        errors.append("Check case_id against case.json")
    contract = case.get("output_contract")
    keys = list(dict.fromkeys(fields(contract)))
    if not keys or not all(isinstance(k, str) for k in keys):
        review.append("Check original output_contract manually; fields not fully recognized")
    for k in keys:
        if k and k not in result:
            errors.append(f"Missing potential output field {k!r}; verify against original contract")
        elif k and result[k] in ("", None, [], {}):
            review.append(f"Confirm empty value and explanation for {k}")
    if isinstance(contract, dict) and contract.get("type") == "object" and "properties" in contract:
        omitted = set(contract["properties"]) - set(keys) - set(result)
        if omitted:
            review.append(f"Review optional fields against task instructions: {sorted(omitted)}")
        try:
            import jsonschema
            # Never resolve references outside the supplied schema.
            if any(name in json.dumps(contract) for name in ('"$ref"', '"$dynamicRef"', '"$recursiveRef"')):
                review.append("Schema has references; check separately with local resources")
            else:
                jsonschema.validate(result, contract)
        except ImportError:
            review.append("jsonschema unavailable; only top-level fields checked")
        except Exception as exc:
            errors.append(str(exc)[:500])
    reports = {}
    for key in ("evidence", "audit", "render"):
        path = root / (key + ".json")
        if not path.is_file():
            review.append(f"No {path.name}; inspect alternative records or mark partial")
            continue
        r = reports[key] = strict(path)
        if key != "render" and r.get("case_id") != case.get("case_id"):
            errors.append(f"Case mismatch in {key}")
        if r.get("status") == "failed":
            errors.append(f"{key} failed")
        elif r.get("status") == "review":
            review.append(f"Resolve and record {key} warnings")
    hashes = {r["deck_sha256"] for r in reports.values() if "deck_sha256" in r}
    if len(hashes) > 1:
        errors.append("Deck versions differ across reports")
    if "evidence" in reports:
        e = reports["evidence"]
        match(root, e["plan"].get("deck", "presentation.pptx"), e["deck_sha256"], errors)
    if "render" in reports and (reports["render"].get("status") != "failed" or reports["render"].get("pdf")):
        r = reports["render"]
        if r.get("pdf"):
            match(root, r["pdf"], r.get("pdf_sha256"), errors)
        else:
            errors.append("Missing export PDF")
        if r.get("status") != "failed" and (
                not r.get("slides") or len(r["pages"]) != r["slides"] or r["slides"] != r.get("page_count")):
            errors.append("PDF/preview count differs from slides")
        for i, page in enumerate(r["pages"], 1):
            if page["page"] != i:
                errors.append(f"Incorrect preview order at {i}")
            if page.get("preview"):
                match(root, page["preview"], page.get("png_sha256"), errors)
            else:
                errors.append(f"Missing PNG preview on page {i}")
    print(json.dumps(dict(candidate_fields=keys, errors=errors, review=review,
                          scope="Field and file checks only. Verify actual contract and science separately."),
                     indent=2, ensure_ascii=False))
    return int(bool(errors))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("case", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    try:
        sys.exit(verify(args.case, args.output.resolve()))
    except (ValueError, KeyError, TypeError, OSError) as exc:
        sys.exit(f"Check failed: {exc}")
