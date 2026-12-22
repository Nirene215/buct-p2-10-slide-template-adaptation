"""Close a manual slide plan against the actual case. Never rebuild, reflow or edit slides."""
import argparse
import hashlib
import json
from pathlib import Path
import sys

from artifacts import aliases, digest, record, safe, sidecars, store
from contract import (canonical, complete, file_requests, inspect_file, item_spec, members,
                      reference, remap_status, root_spec, shape, strict, validate)
from task_checks import assess, extract


def instructions(casefile, task_path):
    case = strict(casefile)
    if not isinstance(case, dict) or "case_id" not in case:
        raise ValueError("Expected an object with case_id")
    if task_path is None:
        task_path = next((p for p in [casefile.with_name("task.md"), Path("task.md")] if p.is_file()), None)
    task = task_path.read_text(encoding="utf-8-sig") if task_path else ""
    req = extract(case, task)
    req["required_files"] = list(dict.fromkeys(
        req["required_files"] + file_requests(case.get("output_contract"))))
    req.update(case_id=case["case_id"], case_sha256=digest(casefile),
               task_sha256=digest(task_path) if task_path else None)
    return case, req


def fingerprint(req, reports):
    data = [req["case_sha256"], req["task_sha256"], reports]
    return hashlib.sha256(json.dumps(data, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def previous(out):
    path = safe(out, "preflight.json")
    return strict(path) if path.is_file() else {}


def print_report(status, errors, pending, **info):
    print(json.dumps(dict(status=status, errors=errors, review=pending, **info),
                     ensure_ascii=False, indent=2))
    return int(bool(errors))


def completed(value, spec, at="$"):
    if isinstance(value, list):
        return any(completed(x, item_spec(spec), at + "[]") for x in value)
    if not isinstance(value, dict) or reference(at):
        return False
    props = members(spec)[0]
    for k, child in value.items():
        field = shape(props.get(k))
        if canonical(k) == "status" and isinstance(child, str) and (
                child == remap_status("completed", field) or
                child.lower() in ("completed", "complete", "success", "ok", "pass", "done", "通过", "完成")):
            return True
        if completed(child, field, at + "." + k):
            return True
    return False


def verify(casefile, root, task=None):
    """Read-only compatibility entry point, including for a manually written v1 result."""
    out = Path(root).resolve()
    case, req = instructions(Path(casefile), task)
    result = strict(safe(out, "result.json"))
    reports, files, failures, pending = record(out, case)
    actual = [files[k] for k in ("pdf", "deck") if files.get(k)] + files.get("previews", [])
    known = {digest(safe(out, p)) for p in actual}
    errors = validate(case, out, result, lambda p: digest(safe(out, p)) in known)
    old = previous(out)
    checks = assess(req, reports["evidence"].get("plan") or {}, reports["audit"], out)
    unverifiable = []
    for message in failures:
        if not old and any(message.startswith(k + ".json: missing") for k in ("render", "audit", "evidence")):
            unverifiable.append(message)
        else:
            errors.append(message)
    if old:
        if old.get("fingerprint") != fingerprint(req, reports):
            errors.append("Case, task or reports changed since preflight")
        for name, sha in old.get("hashes", {}).items():
            if inspect_file(out, name) or digest(safe(out, name)) != sha:
                errors.append(f"Output changed since preflight: {name}")
        errors.extend(old.get("errors", []))
        pending.update(old.get("review", {}))
        for key in old.get("confirmed", {}):
            pending.pop(key, None)
    for row in checks:
        if row["status"] == "fail":
            errors.append(f"{row['id']} failed: {row['expected']}")
        elif row["status"] == "review" and row["id"] not in old.get("confirmed", {}):
            pending[row["id"]] = row["expected"]
    if completed(result, root_spec(case.get("output_contract"))):
        if errors or pending or unverifiable or (old and old.get("status") != "completed"):
            errors.append("Completion is inconsistent with current checks")
    return print_report("checked", list(dict.fromkeys(errors)), pending, unverified=unverifiable)


def review_rows(rows, proof, key, errors):
    ids = {r["id"] for r in rows if r["status"] == "review"}
    confirm = {}
    if proof is not None:
        if not isinstance(proof, dict) or proof.get("fingerprint") != key:
            errors.append("Review is for another version; recheck current artifacts")
        elif not isinstance(proof.get("confirm"), dict):
            errors.append("Review requires a confirm object")
        else:
            for name, evidence in proof["confirm"].items():
                if name not in ids or not isinstance(evidence, str) or not evidence.strip():
                    errors.append(f"Invalid or non-reviewable confirmation: {name}")
                else:
                    confirm[name] = evidence.strip()
    for row in rows:
        if row["id"] in confirm:
            row.update(status="pass", method="review", basis=confirm[row["id"]])
    return confirm


def close(case, req, out, answers, proof, old):
    reports, files, errors, pending = record(out, case)
    plan = reports["evidence"].get("plan") or {}
    audit = reports["audit"]
    pages = sidecars(out, reports, files, old.get("generated", {}), errors)
    generated = {files[k]: digest(out / files[k]) for k in ("mapping", "changes", "notes") if k in files}
    files.update(requirements="requirements.json", review="review.md")
    # Some contracts name these reports explicitly. Make real drafts available for the file checks.
    store(safe(out, "requirements.json"), req)
    store(safe(out, "review.md"), "# 交付检查\n\n正在核对本轮文件。")
    originals = [files[k] for k in ("deck", "pdf") if files.get(k)]
    made, problems = aliases(out, req["required_files"], files, old.get("aliases", {}), pages)
    errors.extend(problems)
    rows = assess(req, plan, audit, out)
    for name, messages in pending.items():
        rows.append(dict(id=name, status="review", expected="Check original report", observed=messages))
    if not req.get("task_sha256"):
        rows.append(dict(id="task", status="review", expected="Read all task instructions",
                         observed="No task.md found; check whether case.json is self-contained"))
    if not case.get("output_contract"):
        rows.append(dict(id="contract", status="review", expected="Original output contract",
                         observed="Missing or empty contract"))
    key = fingerprint(req, reports)
    confirmed = review_rows(rows, proof, key, errors)
    for row in rows:
        if row["status"] == "fail":
            errors.append(f"{row['id']}: expected {row['expected']}, observed {row['observed']}")
    review = {r["id"]: r["observed"] if r["observed"] is not None else r["expected"]
              for r in rows if r["status"] == "review"}
    exceptions = list(dict.fromkeys(errors + [f"{k}: {v}" for k, v in review.items()]))
    req.update(checks=rows, exceptions=exceptions)
    store(out / "requirements.json", req)
    sources = [dict(s, page=p["page"]) for p in pages for s in p["sources"]]
    limits = [str(x) for p in pages for x in (p["uncertainty"] if isinstance(p["uncertainty"], list)
                                             else [p["uncertainty"]])]
    values = dict(files, slides=pages, sources=sources, uncertainty=list(dict.fromkeys(limits)),
                  _verified_exports=originals + list(made),
                  title=plan.get("title"), audience=plan.get("audience"),
                  slide_count=audit.get("slides"), duration_seconds=audit.get("seconds"),
                  checks={r["id"]: r["status"] for r in rows}, exceptions=exceptions,
                  status="partial" if exceptions else "completed")
    result, issues = complete(case, out, values, answers)
    if issues:
        values.update(status="partial", exceptions=list(dict.fromkeys(exceptions + issues)))
        result, more = complete(case, out, values, answers)
        errors.extend(issues + more)
    status = values["status"]
    # Reopen the written document, including contracts whose required_files contains result.json.
    store(safe(out, "result.json"), result)
    reopened = validate(case, out, strict(out / "result.json"))
    if reopened and status != "partial":
        values.update(status="partial", exceptions=list(dict.fromkeys(exceptions + reopened)))
        result, more = complete(case, out, values, answers)
        store(out / "result.json", result)
        errors.extend(more)
        status = "partial"
    errors.extend(reopened)
    issues = list(dict.fromkeys(issues + reopened))
    errors = list(dict.fromkeys(errors))
    req["exceptions"] = list(dict.fromkeys(exceptions + errors))
    req["checks"].append(dict(id="result", status="fail" if issues else "pass",
                              expected="Readable result.json matching output_contract",
                              observed=issues or "ok"))
    store(out / "requirements.json", req)
    lines = ["# 交付检查", "", f"**{status}**", "", "## 待处理", ""]
    lines += ["- " + e for e in req["exceptions"]] or ["本轮技术检查无待处理项。"]
    lines += ["", "## 复核依据", ""]
    lines += [f"- {k} · {v}" for k, v in confirmed.items()] or ["未录入人工复核依据。"]
    lines += ["", "逐项结果见 requirements.json。科学结论和实际播放效果需单独核实。"]
    store(out / "review.md", "\n".join(lines))
    tracked = {"result.json", *made, *req["required_files"]}
    for name in files.values():
        tracked.update(name if isinstance(name, list) else [name])
    hashes = {n: digest(safe(out, n)) for n in sorted(tracked)
              if n != "preflight.json" and not inspect_file(out, n)}
    summary = dict(status=status, case_id=case["case_id"], fingerprint=key, confirmed=confirmed, generated=generated,
                   review=review, exceptions=req["exceptions"], errors=errors, aliases=made, hashes=hashes)
    store(safe(out, "preflight.json"), summary)
    return print_report(status, errors, review, fingerprint=key, report="preflight.json")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("case", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--task", type=Path)
    parser.add_argument("--answers", type=Path, help="verified values for custom fields")
    parser.add_argument("--review", type=Path, help="version-bound confirmations with evidence")
    group = parser.add_mutually_exclusive_group()
    for mode in ("check", "write", "prepare"):
        group.add_argument("--" + mode, action="store_true")
    args = parser.parse_args()
    out = args.output.resolve()
    if (args.check or args.prepare) and (args.answers or args.review):
        parser.error("--answers and --review require write mode")
    if args.check:
        return verify(args.case, out, args.task)
    case, req = instructions(args.case, args.task)
    out.mkdir(parents=True, exist_ok=True)
    if args.prepare:
        store(safe(out, "requirements.json"), req)
        print("requirements.json", len(req["constraints"]), "constraints", req["required_files"])
        return 0
    old = previous(out)
    path = safe(out, "result.json")
    handmade = path.is_file() and old.get("hashes", {}).get("result.json") != digest(path)
    if handmade:
        if not (args.write or args.answers or args.review):
            return verify(args.case, out, args.task)
        backup = safe(out, "result.before-" + digest(path)[:12] + ".json")
        if not backup.exists():
            backup.write_bytes(path.read_bytes())
    return close(case, req, out, strict(args.answers) if args.answers else None,
                 strict(args.review) if args.review else None, old)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ValueError, KeyError, TypeError, OSError, AttributeError) as exc:
        sys.exit(f"Check failed: {exc}")
