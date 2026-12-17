"""Read-only checks against the actual contract, manifest versions and exported files."""
import argparse
import hashlib
import json
from pathlib import Path
import sys

from contract import inspect_file, members, root_spec, strict, validate


def fields(contract):
    props, required = members(root_spec(contract))
    return [k for k in props if k in required]


def match(root, rel, expected, errors):
    p = (root / rel).resolve()
    if not p.is_relative_to(root) or not expected or inspect_file(root, rel):
        errors.append(f"Missing file or recorded hash: {rel}")
        return
    h = hashlib.sha256()
    with p.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1048576), b""):
            h.update(chunk)
    if h.hexdigest() != expected:
        errors.append(f"File changed since inspection: {rel}")


def verify(casefile, root):
    root = Path(root).resolve()
    case, result = strict(casefile), strict(root / "result.json")
    errors, review = validate(case, root, result), []
    contract = case.get("output_contract")
    keys = fields(contract)
    if not keys and not (isinstance(contract, dict) and (
            "required_files" in contract or "properties" in contract)):
        review.append("No structured fields recognized; check original contract manually")
    if isinstance(result, dict):
        for k in keys:
            if k in result and result[k] in ("", None, [], {}):
                review.append(f"Confirm empty value and explanation for {k}")
    if isinstance(contract, dict) and contract.get("type") == "object" and "properties" in contract:
        try:
            import jsonschema
            # No automatic resolution of schema references or nonstandard path types.
            encoded = json.dumps(contract)
            if any(x in encoded for x in ('"$ref"', '"$dynamicRef"', '"$recursiveRef"')):
                review.append("Schema includes references; verify them using local resources")
            elif not any(x in encoded for x in ('"type": "path"', '"type": "file"', '"type": "dir"')):
                jsonschema.validate(result, contract)
        except ImportError:
            review.append("Used built-in recursive checks; jsonschema unavailable")
        except Exception as exc:
            if type(exc).__name__ == "SchemaError":
                review.append("Nonstandard schema; used built-in recursive checks")
            else:
                errors.append(str(exc)[:500])
    reports = {}
    for key in ("evidence", "audit", "render"):
        path = root / (key + ".json")
        if not path.is_file():
            review.append(f"No {path.name}; inspect alternative records or mark partial")
            continue
        r = reports[key] = strict(path)
        if key == "audit" and r.get("contract_check", {}).get("sha256"):
            match(root, "result.json", r["contract_check"]["sha256"], errors)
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
        if e.get("deck_sha256"):
            match(root, e.get("plan", {}).get("deck", "presentation.pptx"), e["deck_sha256"], errors)
        else:
            review.append("No editable deck hash recorded in evidence")
    if "render" in reports and (reports["render"].get("status") != "failed" or reports["render"].get("pdf")):
        r = reports["render"]
        if r.get("pdf"):
            match(root, r["pdf"], r.get("pdf_sha256"), errors)
        else:
            errors.append("Missing export PDF")
        if r.get("status") != "failed" and (
                not r.get("slides") or len(r["pages"]) != r["slides"] or r["slides"] != r.get("page_count")):
            errors.append("PDF/preview count differs from slides")
        for i, page in enumerate(r.get("pages", []), 1):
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
