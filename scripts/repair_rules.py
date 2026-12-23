"""Conservative plan edits. All edits are provisional until the saved candidate passes audit."""
from copy import deepcopy
from collections import Counter
import math
import re

from compose import check_text, em_width
from layout_guard import contains, displacement, fit, intersects

STEPS = (48, 44, 40, 36, 34, 32, 30, 28, 26, 24, 22, 20, 18, 16, 14, 12, 11, 10)
HARD = dict(title=20, body=12, caption=10, table=12, chart=11)


def protected(*items):
    return any(isinstance(x, dict) and (x.get("locked") or x.get("repair") is False)
               for x in items)


def ladder(start, floor):
    return sorted({max(start, floor), floor, *(s for s in STEPS if floor <= s <= start)}, reverse=True)


def usable(box, area, others):
    return min(box[2:]) > 0 and contains(area, box) and not any(intersects(box, b, .004) for b in others)


def move(box, area, others, earlier=()):
    """Nearest legal grid edge or obstacle edge. Avoid searching an unbounded 2D grid."""
    def axis(i):
        first = area[i]
        last = area[i] + area[i+2] - box[i+2]
        stops = {box[i], first, last}
        for b in others:
            stops.update([math.ceil((b[i]+b[i+2]+.04)*8)/8, math.floor((b[i]-box[i+2]-.04)*8)/8])
        return sorted([x for x in stops if first-.001 <= x <= last+.001],
                      key=lambda x: (abs(x-box[i]), x))[:24]
    candidates = ([x, y, *box[2:]] for x in axis(0) for y in axis(1)
                  if all(y >= b[1]+b[3]-.001 or
                         (x >= b[0]+b[2]-.001 and y >= b[1]-.001) for b in earlier))
    return min((b for b in candidates if usable(b, area, others)),
               key=lambda b: (math.dist(b[:2], box[:2]), abs(b[0]-box[0]), b[1]), default=None)


def grow(box, area, others):
    """Prefer the real layout slot. Otherwise enlarge only into adjacent clear space."""
    if usable(area, area, others):
        return area
    if not usable(box, area, others):
        return box
    x, y, w, h = box
    right, bottom = area[0]+area[2], area[1]+area[3]
    for b in others:
        if b[0] >= x+w-.001 and b[1] < y+h and b[1]+b[3] > y:
            right = min(right, b[0]-.06)
    width = max(w, right-x)
    for b in others:
        if b[1] >= y+h-.001 and b[0] < x+width and b[0]+b[2] > x:
            bottom = min(bottom, b[1]-.06)
    expanded = [x, y, width, max(h, bottom-y)]
    return expanded if usable(expanded, area, others) else box


def assign(b, obj, new, area):
    """Retain placeholder indices and relative anchors, including automatically bound slots."""
    if "anchor" in b:
        b["fraction"] = [max(0, (new[j]-area[j])/area[j+2]) for j in (0, 1)]
        b["fraction"] += [min(1-b["fraction"][j], new[j+2]/area[j+2]) for j in (0, 1)]
        return
    b.pop("fraction", None)
    if obj.get("ph") is not None:
        b["ph"] = obj["ph"]
    if obj.get("target_box") and displacement(new, obj["target_box"]) < .001:
        b.pop("box", None)
    else:
        b["box"] = [round(x, 5) for x in new]


def text_fits(text, style, size, box):
    lines = [str(t) for t in text] if isinstance(text, list) else str(text).split("\n")
    data = fit("\n".join(lines), dict(style, pt=size, pt_range=[size, size]), box)
    return (not data["overflow"] and
            not check_text(lines, size, box[2]*914400, box[3]*914400))


def shortened(b):
    """Only exact duplicate removal and plan-authorized extraction. Never paraphrase a datum."""
    src = b["text"]
    if isinstance(src, str) and isinstance(b.get("short_text"), str):
        short = b["short_text"].strip()
        # Only retain a complete leading sentence or a title with a removable subtitle.
        if short and src.startswith(short) and re.match(r"^(?:\s*[:：—]|\n|\s+[-–]\s)", src[len(short):]):
            return short
    if isinstance(src, list) and len(src) > 1:
        allowed = b.get("move_to_notes", [])
        if isinstance(allowed, list) and all(type(i) is int and 1 <= i <= len(src) for i in allowed):
            keep = [s for i, s in enumerate(src, 1) if i not in allowed]
            if all(isinstance(s, str) for s in keep):
                keep = list(dict.fromkeys(keep))
            if keep and len(keep) < len(src):
                return keep
    return None


def repair_text(b, obj, page, floor, box, area, others, preferred=None):
    style = obj.get("style")
    if not style or "text" not in b:
        return None
    actual = style["pt_range"][1]
    start = max(floor, preferred or floor) if actual < floor else actual
    extended = grow(box, area, others)
    if not obj.get("target_box") and "anchor" not in b:
        # A freestanding text box may use adjacent free space, without moving its top-left anchor.
        extended = grow(box, [*box[:2], area[0]+area[2]-box[0], area[1]+area[3]-box[1]], others)
    for compact in (False, True):
        if compact and (page.get("notes_locked") or not page.get("notes")):
            break
        text = shortened(b) if compact else b["text"]
        if not text:
            break
        for frame in (box, extended):
            if not usable(frame, area, others):
                continue
            for size in ladder(start, floor):
                if not text_fits(text, style, size, frame):
                    continue
                if compact:
                    original = b["text"]
                    page["notes"] += "\n\n" + ("\n".join(map(str, original)) if isinstance(original, list) else original)
                    b["text"] = text
                    b.pop("move_to_notes", None)
                if size != actual:
                    b["pt"] = size
                if frame != box:
                    assign(b, obj, frame, area)
                rule = "text_to_notes" if compact else "expand_slot" if frame != box else "type_ladder"
                return rule, frame
    return None


def select_table(b):
    spec = b.get("excerpt")
    if not isinstance(spec, dict) or not str(spec.get("reason", "")).strip() or b.get("excerpt_applied"):
        return None
    data = b["table"]
    take = []
    for key, count in (("rows", len(data)), ("columns", len(data[0]))):
        ids = spec.get(key, list(range(1, count+1)))
        if not isinstance(ids, list) or not ids or not all(type(i) is int and 1 <= i <= count for i in ids):
            return None
        take.append(sorted({0, *(i-1 for i in ids)}))
    rows, cols = take
    if min(len(rows), len(cols)) < 2 or (len(rows) == len(data) and len(cols) == len(data[0])):
        return None
    part = deepcopy(b)
    part.update(table=[[data[r][c] for c in cols] for r in rows], excerpt_applied=True)
    if "widths" in part:
        part["widths"] = [b["widths"][c] for c in cols]
    cap = part.get("caption", "")
    cap = dict(cap) if isinstance(cap, dict) else {"text": cap}
    if protected(cap) or not isinstance(cap.get("text"), str):
        return None
    label = "（节选）" if re.search(r"[\u4e00-\u9fff]", str(data)+cap["text"]) else "(excerpt)"
    cap["text"] = (cap["text"]+" "+label).strip()
    part["caption"] = cap
    return part


def table_fits(b, size, frame, widths):
    data = b["table"]
    cap = b.get("caption")
    gap = (cap.get("height_pt", 30) if isinstance(cap, dict) else 30) + 4 if cap else 0
    height = (frame[3]*72-gap)/len(data)
    if height < size*1.16+4:
        return False
    for row in data:
        for value, weight in zip(row, widths):
            width = frame[2]*72*weight/sum(widths)
            if width <= 12 or check_text(str(value).splitlines(), size, width*12700, height*12700):
                return False
    return True


def repair_table(b, obj, floor, box, area, others):
    start = max(obj.get("table", {}).get("font_pt") or [b.get("pt", 16)])
    if start < floor:
        start = max(floor, 16)
    for source in (b, select_table(b)):
        if not source:
            continue
        data = source["table"]
        weights = [max(2, max(em_width(str(v)) for v in col)) for col in zip(*data)]
        old = source.get("widths", [1]*len(weights))
        for frame in (box, grow(box, area, others)):
            if not usable(frame, area, others):
                continue
            for size in ladder(start, floor):
                for widths in (old, weights):
                    if table_fits(source, size, frame, widths):
                        b.update(source, pt=size)
                        if widths != old:
                            b["widths"] = widths
                        if frame != box:
                            assign(b, obj, frame, area)
                        return ("table_excerpt" if b.get("excerpt_applied") else "table_fit"), frame
    return None


def blocks(page):
    for key in ("title", "body"):
        if key in page:
            yield page, key
    for i in range(len(page.get("blocks", []))):
        yield page["blocks"], i


def apply(plan, report, evidence):
    updated, edits = deepcopy(plan), []
    if protected(plan):
        return updated, edits
    canvas = report["canvas_inches"]
    interior = [.25, .25, canvas[0]-.5, canvas[1]-.5]
    floors = report.get("minimum_points", {})
    # A subminimum title should rejoin its peers if that size fits the real box.
    peer_sizes = {}
    for r in report["pages"]:
        for shape in r["shapes"]:
            if shape.get("fit") and "style" in shape and "ph" in shape and not shape["fit"]["overflow"]:
                size = shape["style"]["pt_range"][0]
                k = r["layout"], shape["ph"], shape["role"]
                if size >= floors.get(shape["role"], 12):
                    peer_sizes.setdefault(k, Counter())[size] += 1
    notes = {p["page"]: p.get("notes_candidate") for p in report.get("content", {}).get("pages", [])}
    for row, step, ledger in zip(report["pages"], updated["slides"], evidence["pages"]):
        if protected(step) or row["errors"] or not row.get("template_check"):
            continue
        n = row["page"]
        objects = {x["id"]: x for x in row["shapes"]}
        boxes = {k: v["box"] for k, v in objects.items() if v.get("box")}
        reserved = [x["box"] for x in row["template_check"]["reserved"] if x.get("box")]
        slots = {x["idx"]: x.get("box") for x in report["template_trace"]["pages"][n-1]["slots"]}
        problems = [d for d in report["deviations"] if d["page"] == n]
        sequence = [i for item in ledger["objects"] for i in (item["id"], item.get("caption_id")) if i]
        if notes.get(n) and not step.get("notes_locked") and not plan.get("notes_locked"):
            edits.append(dict(rule="explain_evidence", page=n, shape=None,
                              before={"notes": step["notes"]}, after={"notes": notes[n]}))
            step["notes"] = notes[n]
        for (parent, key), entry in zip(blocks(step), ledger["objects"]):
            sid, role = entry["id"], entry["role"]
            raw = parent[key]
            obj = objects.get(sid, {})
            if (sid not in boxes or protected(raw, plan.get("styles", {}).get(role)) or
                    role in ("footer", "number", "logo", "decoration")):
                continue
            b = deepcopy(raw) if isinstance(raw, dict) else {"text": raw}
            if b.get("authorized") is False:
                continue
            codes = {d["code"] for d in problems if d["shape"] == sid}
            if codes & {"check_transfer", "blind_image", "shape_check_incomplete", "unresolved_box"}:
                continue
            others = reserved + [v for k, v in boxes.items() if k not in (sid, entry.get("caption_id"))]
            box = boxes[sid]
            target = obj.get("target_box") or slots.get(b.get("anchor"))
            area = target or interior
            floor = max(floors.get(role, floors.get("body", 12)), HARD.get(role, 12))
            rules = []
            capid = entry.get("caption_id")
            if capid:
                cap = objects.get(capid, {})
                style = cap.get("style")
                if style and not protected(b["caption"]) and (
                        cap.get("fit", {}).get("overflow") or style["pt_range"][0] < floors["caption"]):
                    for pt in ladder(style["pt"], floors["caption"]):
                        if text_fits(cap["text"], style, pt, cap["box"]):
                            arg = b["caption"]
                            b["caption"] = dict(arg, pt=pt) if isinstance(arg, dict) else dict(text=arg, pt=pt)
                            rules.append("caption_ladder")
                            break
            prior = [boxes[k] for k in sequence[:sequence.index(sid)] if k in boxes and intersects(box, boxes[k])]
            if (not capid and role != "title" and
                    (prior or not usable(box, area, reserved))):
                new = move(box, area, others, prior)
                if new and displacement(box, new) > .001:
                    assign(b, obj, new, area)
                    box = new
                    rules.append("grid_move")
            change = None
            if "text" in b and not capid and (codes & {"estimated_overflow", "small_text"} or
                    any(str(x).endswith(f"lines in shape {sid}") for x in row["review"])):
                peers = peer_sizes.get((row["layout"], obj.get("ph"), role), Counter()).most_common(2)
                preferred = plan.get("styles", {}).get(role, {}).get("pt")
                if peers and (len(peers) == 1 or peers[0][1] > peers[1][1]):
                    preferred = peers[0][0]
                recipient = dict(step, notes_locked=True) if plan.get("notes_locked") or b.get("notes_locked") else step
                change = repair_text(b, obj, recipient, floor, box, area, others, preferred)
            elif "table" in b and (codes & {"small_table_type", "cell_overflow"} or
                    any("Check table fit" in x for x in row["review"])):
                frame = box
                if capid and capid in boxes:
                    frame = [*box[:3], boxes[capid][1] + boxes[capid][3] - box[1]]
                change = repair_table(b, obj, floor, frame, area, others)
            elif obj.get("media"):
                media = obj["media"]
                if "picture_distortion" in codes and "copy" in b and media.get("visible_aspect"):
                    b["contain_visible"] = True
                    rules.append("contain_visible")
                if ("low_resolution" in codes and ("image" in b or "copy" in b) and not capid and
                        "screenshot_candidate" not in codes):
                    l, t, r, bottom = media["crop_ltrb"]
                    ratio = media["visible_aspect"] if b.get("contain_visible") else box[2]/box[3]
                    w = min(box[2], box[3]*ratio, media["pixels"][0]*(1-l-r)/121,
                            media["pixels"][1]*(1-t-bottom)*ratio/121)
                    h = w/ratio
                    smaller = [box[0]+(box[2]-w)/2, box[1]+(box[3]-h)/2, w, h]
                    if w >= 2 and h >= 1.2 and usable(smaller, area, others):
                        assign(b, obj, smaller, area)
                        change = "contain_ppi", smaller
                if "small_chart" in codes and target and not capid and usable(target, area, others):
                    if "copy" in b:
                        assign(b, obj, target, area)
                        change = "contain_chart", target
            if change:
                rules.append(change[0])
                box = change[1]
            orig = raw if isinstance(raw, dict) else {"text": raw}
            if rules and b != orig:
                parent[key] = b
                boxes[sid] = box
                edits.append(dict(page=n, shape=sid, rule="+".join(rules), before=orig, after=deepcopy(b)))
    return updated, edits
