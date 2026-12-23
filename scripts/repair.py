"""Rebuild conservative revisions in a staging directory, re-audit, then publish only validated changes."""
from collections import Counter
from copy import deepcopy
import argparse
import datetime as dt
import os
from pathlib import Path
import tempfile

from audit import audit, save_report
from build import compose
from common import digest, load, save_json
from contract import strict
from repair_rules import apply
from template_checks import propose


def measure(report, page, sid):
    row = report["pages"][page-1]
    obj = next((x for x in row["shapes"] if x["id"] == sid), {})
    metric = dict(layout=row["layout"], box=obj.get("box"), pt=obj.get("style", {}).get("pt_range"),
                  fit=obj.get("fit"), table=obj.get("table"), media=obj.get("media"),
                  findings=[d["code"] for d in report["deviations"] if d["page"] == page and
                            (sid is None or d["shape"] in (None, sid))])
    return {k: v for k, v in metric.items() if v is not None}


def issues(report):
    return [{"page": r.get("page"), "message": m} for r in [report, *report["pages"]]
            for m in r["errors"] + r["review"]]


def blocking(report):
    # Style comparisons depend on the first similar page. Keep them in the log for review.
    softer = {"cross_page_drift", "sample_difference", "font_fallback_candidate"}
    rows = Counter((d["page"], d["code"], d.get("shape")) for d in report["deviations"]
                   if d["code"] not in softer)
    for p in [report, *report["pages"]]:
        rows.update((p.get("page"), m, None) for m in p["errors"] + p["review"] if
                    m in p["errors"] or m.startswith(("Possible overflow", "Check table fit", "Missing ")))
    return rows


def check_inputs(files, evidence):
    if any(digest(path) != evidence["inputs"][name]["sha256"] for name, path in files.items()):
        raise ValueError("Input changed during repair. Rebuild from the approved sources.")


def stage(plan, paths, directory, evidence, name):
    draft = directory / "plan.json"
    save_json(draft, plan)
    prs, removed, pages = compose(plan, paths)
    candidate = directory / name
    prs.save(str(candidate))
    ev = dict(evidence, plan=plan, pages=pages, plan_sha256=digest(draft), deck_sha256=digest(candidate),
              removed_template_slides=removed, generated_utc=dt.datetime.now(dt.timezone.utc).isoformat())
    report = audit(plan, paths, candidate, ev)
    return ev, report


def check_candidate(current, candidate):
    if candidate["slides"] != current["slides"] or candidate["seconds"] != current["seconds"]:
        return {None}
    bad = {p for p, code, sid in blocking(candidate) - blocking(current)}
    for a, b in zip(current["pages"], candidate["pages"]):
        if (not b.get("template_check", {}).get("theme_match") or b["errors"] or
                not b.get("template_check", {}).get("layer_match") or
                a["chain"]["master"] != b["chain"]["master"] or a["chain"]["theme"] != b["chain"]["theme"]):
            bad.add(b["page"])
    if candidate["errors"] or not candidate.get("content") or not candidate.get("template_trace"):
        bad.add(None)
    return bad


def attempt(phase, current, files, report, ev, work, name, rejected):
    try:
        if phase == "template":
            new, edits = propose(current, report)
        else:
            new, edits = apply(current, report, ev)
    except (KeyError, TypeError, IndexError, ValueError, ArithmeticError) as exc:
        rejected.append(dict(phase=phase, reason=f"Cannot safely plan edit: {type(exc).__name__}: {exc}"))
        return current, report, ev, [], None
    if not edits:
        return current, report, ev, [], None
    # A bad page cannot justify applying risky changes to other pages. Rebuild the safe subset.
    for trial in range(2):
        folder = work / (phase + str(trial))
        folder.mkdir()
        try:
            new_ev, assessed = stage(new, files, folder, ev, name)
            bad = check_candidate(report, assessed)
        except Exception as exc:
            rejected.append(dict(phase=phase, reason=f"Candidate build failed: {type(exc).__name__}: {exc}",
                                 proposals=edits))
            break
        if not bad:
            for edit in edits:
                n, sid = edit["page"], edit["shape"]
                edit.update(phase=phase, measured_before=measure(report, n, sid),
                            measured_after=measure(assessed, n, sid))
            return new, assessed, new_ev, edits, folder
        touched = {e["page"] for e in edits}
        if None in bad or not bad.issubset(touched) or trial:
            bad = touched
        rejected.append(dict(phase=phase, pages=sorted(bad), reason="Regression on re-audit; kept original",
                             proposals=[e for e in edits if e["page"] in bad], observations=issues(assessed)))
        for n in bad:
            new["slides"][n-1] = deepcopy(current["slides"][n-1])
        edits = [e for e in edits if e["page"] not in bad]
        if not edits:
            break
    return current, report, ev, [], None


def repair(plan_path, out, *, replay=None, plan_out=None):
    source, out = Path(plan_path).resolve(), Path(out).resolve()
    plan, files, deck = load(source, out)
    if strict(source) != plan or deck.parent != out:
        raise ValueError("Invalid plan or deck path")
    ev = strict(out / "evidence.json")
    original = digest(source)
    log = out / "fixes.json"
    revised = Path(plan_out).absolute() if plan_out else source.with_suffix(".repaired.json")
    if (revised.parent.resolve() != source.parent or revised.suffix.lower() != ".json" or
            revised.is_symlink() or revised.resolve() in {source, *files.values()} or
            (revised.parent.resolve() == out and revised.name in
             ("evidence.json", "audit.json", "fixes.json", "result.json", "render.json", "template_trace.json"))):
        raise ValueError("Use a distinct JSON filename beside the original plan to preserve relative inputs")
    for p in (deck, log, out/"audit.json", out/"evidence.json", out/"template_trace.json"):
        if p.is_symlink() or p.resolve() in {source, *files.values()}:
            raise ValueError("Output aliases an input")
    old = strict(log) if log.exists() else {}
    check_inputs(files, ev)
    if (old and not replay and old.get("deck_sha256") == digest(deck) == ev.get("deck_sha256")
            and old.get("plan_sha256") == ev.get("plan_sha256")
            and original in (old.get("source_plan_sha256"), ev["plan_sha256"])):
        current_path = source if original == ev["plan_sha256"] else revised
        if (current_path.is_file() and digest(current_path) == ev["plan_sha256"]
                and strict(current_path) == ev["plan"]):
            latest = audit(ev["plan"], files, deck, ev)
            if latest["status"] != "failed":
                save_report(out, latest)
                if issues(latest) != old.get("exceptions"):
                    old["exceptions"] = issues(latest)
                    old["after_codes"] = dict(Counter(d["code"] for d in latest["deviations"]))
                    save_json(log, old)
                return old
    if ev.get("plan_sha256") != original or ev.get("plan") != plan:
        raise ValueError("Plan differs from the build. Rebuild or use the matching input plan.")
    before = audit(plan, files, deck, ev)
    if before["status"] == "failed" or not before.get("template_trace") or not before.get("content"):
        save_report(out, before)
        raise ValueError("Cannot safely repair a failed or incomplete audit. See audit.json.")
    proof = strict(Path(replay)) if replay else None
    inputs = {k: v["sha256"] for k, v in ev["inputs"].items()}
    if proof is not None and (proof["source_plan_sha256"] != original or proof["inputs"] != inputs):
        raise ValueError("Replay input hashes differ")
    start_sha = digest(deck)
    applied, rejected, history = [], [], []
    report, selected = before, None
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        for phase in ("template", "layout"):
            plan, report, ev, edits, folder = attempt(phase, plan, files, report, ev, Path(tmp), deck.name, rejected)
            if folder:
                selected = folder
                applied.extend(edits)
                history.append(dict(phase=phase, warnings=issues(report), deck_sha256=ev["deck_sha256"]))
        check_inputs(files, ev)
        if digest(deck) != start_sha or digest(source) != original:
            raise ValueError("Plan or deck changed during repair. No candidate published.")
        if proof is not None and (proof["plan_sha256"] != ev["plan_sha256"] or
                                  proof["fixes"] != applied or proof["exceptions"] != issues(report)):
            raise ValueError("Measured replay differs. Inspect environment and rules before publishing.")
        if selected:
            if revised.exists() and digest(revised) not in (ev["plan_sha256"], old.get("plan_sha256")):
                raise ValueError("Existing revised plan differs. Use --plan-out with a fresh sibling filename.")
            save_json(revised, plan)
            if digest(revised) != ev["plan_sha256"]:
                raise ValueError("Plan serialization changed")
            os.replace(selected / deck.name, deck)
            save_json(out/"evidence.json", ev)
        save_report(out, report)
        result = dict(version=4, case_id=plan["case_id"], source_plan_sha256=original,
                      plan_sha256=ev["plan_sha256"], inputs=inputs, source_deck_sha256=start_sha,
                      deck_sha256=digest(deck), plan_file=(revised if selected else source).name,
                      template_sha256=inputs[plan["template"]], fixes=applied, rejected=rejected,
                      before=issues(before), rounds=history, exceptions=issues(report),
                      before_codes=dict(Counter(d["code"] for d in before["deviations"])),
                      after_codes=dict(Counter(d["code"] for d in report["deviations"])))
        save_json(log, result)
        return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("plan", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--plan-out", type=Path)
    parser.add_argument("--replay", type=Path, help="Compare measurements with an earlier fixes.json")
    args = parser.parse_args()
    try:
        result = repair(args.plan, args.out, plan_out=args.plan_out, replay=args.replay)
        print("Accepted edits", len(result["fixes"]), "remaining warnings", len(result["exceptions"]),
              "rejected batches", len(result["rejected"]), "effective plan", result["plan_file"])
    except (OSError, ValueError, KeyError, TypeError, IndexError) as exc:
        parser.exit(1, f"Repair stopped: {exc}\n")
