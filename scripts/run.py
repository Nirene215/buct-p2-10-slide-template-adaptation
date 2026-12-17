"""Offline case runner. Always leave a readable progress record; retain older rounds in work."""
import argparse
import datetime as dt
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time

from common import VERSION, digest, save_json
from contract import complete, file_requests, strict, validate
from delivery import artifacts, assess, classify, integrity, materialize, redact_paths, relative
from planner import make_plan, extract_requirements, _reference

HERE = Path(__file__).resolve().parent


def stamp():
    return dt.datetime.now(dt.timezone.utc).isoformat()


def paths(root):
    return {x.relative_to(root).as_posix(): digest(x) for x in root.rglob("*") if x.is_file()}


def atomic_copy(src, dest):
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=dest.parent, delete=False) as tmp:
        with src.open("rb") as f:
            shutil.copyfileobj(f, tmp)
    os.replace(tmp.name, dest)


def publish(stage, output, ledger, round_id):
    previous = strict(ledger) if ledger.exists() else {}
    last = previous.get("files", {}) if previous.get("output") == str(output) else {}
    current = paths(stage)
    for name in set(last) | set(current):
        target = output / relative(name)
        if not target.resolve().is_relative_to(output):
            raise ValueError("Output link escapes root")
        if target.exists() and (target.is_symlink() or not target.is_file() or
                                digest(target) not in (last.get(name),current.get(name))):
            raise FileExistsError(f"Unmanaged or changed output {name}. Use a new --output directory")
    # Old versions are retained in the previous work/runs directory.
    for name in sorted(current, key=lambda n: n == "result.json"):
        if last.get(name) != current[name] or not (output/name).exists():
            atomic_copy(stage/name, output/name)
    for name in set(last) - set(current):
        old = output / name
        if old.is_file() and digest(old) == last[name]:
            archive = stage.parent/"superseded"/name
            archive.parent.mkdir(exist_ok=True, parents=True)
            shutil.move(str(old),str(archive))
    save_json(ledger, dict(output=str(output), round=round_id, files=current))


def invoke(cmd, timeout, log):
    t0 = time.monotonic()
    item = {"script": str(cmd[0]),"started": stamp()}
    try:
        flags = ["-S"] if sys.flags.no_site else []
        sub = subprocess.run([sys.executable, *flags, "-B", "-X", "utf8", str(HERE/cmd[0]), *map(str,cmd[1:])],
                             capture_output=True, encoding="utf-8", errors="replace", timeout=timeout)
        item.update(code=sub.returncode, message=(sub.stdout+sub.stderr)[-1600:])
    except subprocess.TimeoutExpired:
        item.update(code=124, message="timeout")
    item["seconds"] = round(time.monotonic()-t0, 2)
    log.append(item)
    return item


def normalize_plan(plan, base):
    def locate(name):
        return str((base/name).resolve())
    def fix(obj, key):
        if obj.get(key):
            obj[key] = locate(obj[key])
    for k in ("template","source_deck","inventory"):
        fix(plan,k)
    plan["materials"] = [locate(x) for x in plan.get("materials",[])]
    for s in plan.get("slides",[]):
        for b in s.get("blocks",[]):
            fix(b,"image")
        for e in s.get("sources",[]):
            fix(e,"file")
    return plan


def prepare(args, case, task, work, round_dir, stage, log, issues, budget):
    req, plan = extract_requirements(case,task), {}
    try:
        files = [p for p in sorted(args.input.rglob("*")) if p.is_file() and
                 not p.is_symlink() and p.resolve().is_relative_to(args.input) and
                 p.name not in ("case.json","task.md","resources.yaml") and
                 not any(s.startswith(".") for s in p.relative_to(args.input).parts)]
        for p in (args.template, args.source):
            if p and p not in files:
                files.append(p)
        if files:
            scan = round_dir/"scan"
            rec = invoke(["inspect_inputs.py",scan,*files], budget(150),log)
            if rec["code"]:
                issues.append("Input inspection incomplete. See scan/inventory.json and commands.json")
            if (scan/"inventory.json").is_file():
                for e in strict(scan/"inventory.json")["files"]:
                    if e.get("issues"):
                        issues.append(Path(e["input"]).name + " · " + " / ".join(e["issues"])[:320])
        if args.plan:
            plan = normalize_plan(strict(args.plan),args.plan.parent)
            if plan.get("case_id") != case.get("case_id"):
                plan = {}
                raise ValueError("Plan case_id mismatch")
            for name, keys, flag in (
                    ("template", ("template","target_template","template_path","template_pptx"), "template_required"),
                    ("source_deck", ("starting_deck","source_deck","starting_pptx","input_pptx"),"source_required")):
                expected = _reference(case, keys)
                if expected:
                    req[name] = Path(expected).name
                    req[flag] = True
        else:
            plan, req, warnings = make_plan(case,task,args.input,round_dir,args.template,args.source)
            issues.extend(warnings)
        if plan:
            plan.setdefault("auto_repair",True)
            names = [*file_requests(case.get("output_contract")),*req.get("required_files",[])]
            deck = next((x for x in names if classify(x)=="deck"),None)
            if deck:
                plan["deck"] = Path(relative(deck)).name
            save_json(round_dir/"plan.json",plan)
            if not args.plan or args.plan.resolve() != (work/"plan.json").resolve():
                save_json(work/"plan.json",plan)
            rec = invoke(["build.py",round_dir/"plan.json",stage],budget(180),log)
            if rec["code"]:
                issues.append("Build or structural validation failed · " + rec["message"][-420:])
    except Exception as exc:
        issues.append(f"Preparation failed · {type(exc).__name__} · {exc}")
    return plan or {},req


def export(args, stage, deck, log, issues, budget):
    cmd = ["render.py",stage/deck,stage]
    if args.pdf:
        cmd.extend(["--pdf",args.pdf])
    if args.powerpoint:
        cmd.append("--powerpoint")
    if args.renderer_args:
        cmd.extend(["--renderer-args",args.renderer_args])
    limit = budget(args.timeout)
    cmd.extend(["--timeout",max(1,int(limit)-2)])
    result = invoke(cmd,limit+2,log)
    if result["code"] and not (stage/"render.json").exists():
        issues.append("Render failed · "+result["message"][-300:])


def report(stage, key, checks, contract_issues, accepted, state):
    lines = [f"# {state}", "", f"review_key = {key}", "",
             "## Requirements and page checks", ""]
    for x in checks:
        lines.append(f"- [{x['status']}] {x['id']} · {x['expected']} · {x['observed']}")
        if x.get("verification"):
            lines.append("  - "+x["verification"])
    lines += ["","## Contract",""] + ["- "+s for s in contract_issues]
    if not contract_issues:
        lines.append("No errors in the implemented contract checks.")
    if accepted:
        lines.extend(["","Review evidence was supplied for this artifact version."])
    (stage/"review.md").write_text("\n".join(lines)+"\n",encoding="utf-8")


def settle(case, req, plan, stage, work, round_dir, issues, roots, raw_decisions, task_hash):
    def read(name, fallback):
        return strict(stage/name) if (stage/name).is_file() else fallback
    ev = read("evidence.json",{"plan":plan,"pages":[],"case_id":case.get("case_id"),
                               "status":"partial","issues":issues})
    if not (stage/"evidence.json").exists():
        save_json(stage/"evidence.json",ev)
    plan = ev.get("plan",plan)
    audit = read("audit.json",dict(status="failed",pages=[],errors=["No compiled deck"],
                                   case_id=case.get("case_id")))
    render = read("render.json",dict(status="failed",pdf=None,pages=[],issues=["No render available"]))
    if not (stage/"render.json").exists():
        save_json(stage/"render.json",render)
    req = dict(req)
    names = []
    for file in [*file_requests(case.get("output_contract")),*req.get("required_files",[])]:
        try:
            names.append(relative(file))
        except ValueError:
            issues.append(f"Review invalid output name {file}")
    req["required_files"] = list(dict.fromkeys(names))
    req["case_id"] = case.get("case_id")
    save_json(work/"requirements.json",req)
    save_json(stage/"requirements.json",redact_paths(req,roots))
    slides = artifacts(plan,ev,audit,render,stage,roots)
    existing = {k:k+".json" for k in ("audit","evidence","mapping","changes","render","requirements")}
    existing["review"] = "review.md"
    if (stage/"notes.md").is_file():
        existing["notes"]="notes.md"
    deck = relative(plan.get("deck","presentation.pptx"))
    if integrity(stage/deck):
        existing["deck"]=deck
    if render.get("pdf") and integrity(stage/relative(render["pdf"])):
        existing["pdf"]=render["pdf"]
    previews = [p["preview"] for p in render.get("pages",[]) if p.get("preview") and
                integrity(stage/relative(p["preview"]))]
    version = dict(task=task_hash,deck=audit.get("deck_sha256"),pdf=render.get("pdf_sha256"),
                   pages=[p.get("png_sha256") for p in render.get("pages",[])],
                   plan=ev.get("plan_sha256"), case=case, req=req, issues=issues,
                   reports=[digest(stage/x) for x in ("evidence.json","render.json")],
                   audit=audit)
    key = hashlib.sha256(json.dumps(version,sort_keys=True,ensure_ascii=False).encode()).hexdigest()
    decisions = raw_decisions if raw_decisions.get("review_key") == key else {}
    if raw_decisions and not decisions:
        issues.append("Stale review_key. No confirmations or overrides were applied")
    save_json(stage/"audit.json",audit)
    report(stage,key,[],[],False,"partial")
    aliases = materialize(stage,names,existing,slides)
    checks = assess(req,plan,audit,render,stage,existing,slides,issues,decisions)
    checks = redact_paths(checks,roots)
    pending = [f"{c['id']} · {c['observed']}" for c in checks if c["status"] not in ("pass","confirmed")]
    values = dict(existing)
    values.update(aliases)
    values.update(status="partial" if pending else "completed",slides=slides,previews=previews,
                  slide_count=audit.get("slides",0),duration_seconds=audit.get("seconds"),
                  audience=plan.get("audience"),title=plan.get("title"),
                  sources=[s for p in slides for s in p["sources"]], exceptions=pending,
                  uncertainty=[u for p in slides for u in (p["uncertainty"] if isinstance(
                      p["uncertainty"],list) else [p["uncertainty"]])] + pending,
                  checks={x["id"]: x["status"] for x in checks},
                  notes_text=[p.get("notes") for p in slides])
    overrides=decisions.get("values",{})
    for field in ("status","case_id","checks","exceptions","run_status"):
        overrides.pop(field,None)
    result, problems = complete(case,stage,values,overrides)
    state = "partial" if pending or problems else "completed"
    audit.update(requirements=checks,contract_issues=problems,review_key=key,delivery_status=state)
    save_json(stage/"audit.json",audit)
    report(stage,key,checks,problems,bool(decisions),state)
    for name in set(names):
        kind = classify(name)
        if kind in ("review","audit") and name != existing[kind] and (stage/name).is_file():
            shutil.copyfile(stage/existing[kind],stage/name)
    save_json(stage/"result.json",result)
    problems = list(dict.fromkeys(problems+validate(case,stage,strict(stage/"result.json"))))
    audit["contract_check"] = dict(file="result.json",status="fail" if problems else "pass",
                                   sha256=digest(stage/"result.json"))
    audit["contract_issues"] = problems
    if problems:
        state = audit["delivery_status"] = "partial"
    save_json(stage/"audit.json",audit)
    for name in set(names):
        if classify(name) == "audit" and name != "audit.json" and (stage/name).is_file():
            shutil.copyfile(stage/"audit.json",stage/name)
    save_json(round_dir/"review-template.json",dict(review_key=key,
              confirm={c["id"]:"" for c in checks if c["status"]=="review"},values={}))
    return dict(status=state,review_key=key,checks=len(checks),pending=len(pending),contract_issues=problems)


def main(args):
    start = time.monotonic()
    def budget(wanted):
        return max(1,min(wanted,args.budget-(time.monotonic()-start)))
    work,out,source = args.work,args.output,args.input
    if any(x.is_relative_to(y) or y.is_relative_to(x) for x,y in
           [(work,out),(source,work),(source,out)]):
        raise ValueError("Input, work and output must be separate directories")
    work.mkdir(parents=True,exist_ok=True)
    out.mkdir(parents=True,exist_ok=True)
    round_dir=Path(tempfile.mkdtemp(prefix="round-",dir=work))
    stage=round_dir/"deliverables"
    stage.mkdir()
    ledger=work/"published.json"
    case_path=source/"case.json"
    task_path=args.task or source/"task.md"
    if not args.task and not task_path.exists() and Path("task.md").is_file():
        task_path=Path("task.md").resolve()
    issues,log=[],[]
    try:
        case=strict(case_path)
        if not isinstance(case,dict):
            raise ValueError("expected case object")
    except Exception as exc:
        case={}
        issues.append(f"Cannot read case.json · {exc}")
    try:
        task=task_path.read_text(encoding="utf-8-sig")
    except (OSError,UnicodeError) as exc:
        task=""
        issues.append(f"Cannot read task.md · {exc}")
    task_hash=hashlib.sha256(task.encode()).hexdigest()
    roots=[(source,"input/"),(work,"work/"),(out,"")]
    if args.finalize or args.resume:
        last=strict(ledger)
        prior=work/relative(last["round"])
        data=strict(prior/"state.json")
        if last["output"] != str(out) or data["case"]!=case or data["task_hash"]!=task_hash:
            raise ValueError("Inputs or output changed. Rebuild with --plan or run a new draft")
        plan,req,issues=data["plan"],data["requirements"],data["issues"]
        for name,sha in last["files"].items():
            if digest(out/relative(name))!=sha:
                raise ValueError(f"Changed artifact {name}. Rebuild from plan")
        for name in ["evidence.json","audit.json",plan.get("deck","presentation.pptx")]:
            if name in last["files"]:
                atomic_copy(out/name,stage/name)
        if (stage/"audit.json").exists():
            audit=strict(stage/"audit.json")
            for k in ("requirements","contract_issues","contract_check","review_key","delivery_status"):
                audit.pop(k,None)
            save_json(stage/"audit.json",audit)
        if (stage/"evidence.json").is_file():
            for row in strict(stage/"evidence.json").get("inputs",{}).values():
                if digest(row["path"])!=row["sha256"]:
                    raise ValueError("Source material changed. Rebuild from plan")
        if args.finalize:
            for name in last["files"]:
                if name=="render.json" or name.endswith((".pdf",".png")):
                    atomic_copy(out/name,stage/name)
    else:
        # Publish a truthful checkpoint even when the process is interrupted during conversion.
        save_json(stage/"result.json",{"case_id":case.get("case_id"),"status":"partial",
                  "exceptions":["Inspection and generation in progress"]})
        publish(stage,out,ledger,round_dir.name)
        plan,req=prepare(args,case,task,work,round_dir,stage,log,issues,budget)
        save_json(work/"requirements.json",req)
        save_json(round_dir/"commands.json",log)
        publish(stage,out,ledger,round_dir.name)
    deck=relative(plan.get("deck","presentation.pptx"))
    if not args.finalize and (stage/deck).is_file():
        export(args,stage,deck,log,issues,budget)
    save_json(round_dir/"commands.json",log)
    save_json(round_dir/"state.json",dict(case=case,task_hash=task_hash,issues=issues,plan=plan,requirements=req))
    decisions = strict(args.decisions) if args.decisions else {}
    try:
        summary=settle(case,req,plan,stage,work,round_dir,issues,roots,decisions,task_hash)
    except Exception as exc:
        failure = f"Delivery processing failed · {type(exc).__name__} · {exc}"
        summary=dict(status="partial",error=failure)
        save_json(stage/"result.json",dict(case_id=case.get("case_id"),status="partial",
                  exceptions=redact_paths(issues+[failure],roots)))
        (stage/"review.md").write_text(failure,encoding="utf-8")
    publish(stage,out,ledger,round_dir.name)
    summary.update(version=VERSION,seconds=round(time.monotonic()-start,2),round=round_dir.name)
    save_json(work/"last.json",summary)
    print(json.dumps(summary,ensure_ascii=False))
    return 1 if "error" in summary or not (stage/deck).exists() else 0


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    def absolute(value):
        return Path(value).resolve()
    parser.add_argument("--input",type=absolute,default="/input")
    parser.add_argument("--work",type=absolute,default="/app/work")
    parser.add_argument("--output",type=absolute,default="/app/output")
    for flag in ("task","template","source","decisions"):
        parser.add_argument("--"+flag,type=absolute)
    mode=parser.add_mutually_exclusive_group()
    mode.add_argument("--plan",type=absolute)
    mode.add_argument("--resume",action="store_true",help="render again without rebuilding")
    mode.add_argument("--finalize",action="store_true",help="recheck without regenerating artifacts")
    engine=parser.add_mutually_exclusive_group()
    engine.add_argument("--pdf",type=absolute)
    engine.add_argument("--powerpoint",action="store_true")
    engine.add_argument("--renderer-args",type=absolute)
    parser.add_argument("--timeout",type=int,default=120)
    parser.add_argument("--budget",type=int,default=540)
    opts=parser.parse_args()
    if opts.finalize and (opts.pdf or opts.powerpoint or opts.renderer_args):
        parser.error("Use --resume to change the renderer")
    try:
        sys.exit(main(opts))
    except (OSError,ValueError,KeyError) as exc:
        sys.exit(f"Cannot continue safely · {exc}")
