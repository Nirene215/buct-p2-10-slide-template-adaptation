"""Compare real PowerPoint inheritance and propose narrow, reversible plan changes."""
import re
from copy import deepcopy

from pptx.enum.shapes import PP_PLACEHOLDER as PH

from common import digest, open_deck
from compose import BODY, TITLES, idx, inches, tag
from layout_guard import (MARK, colors_fonts, contains, displacement, inspect_layer,
                          intersects, master_visible, picture_id, rect)

SPECIAL = {
    "cover": r"封面|首页|扉页|标题页|\b(?:cover|title slide|front page|opening)\b",
    "section": r"章节页|章节标题|^章节$|分节|过渡页|分隔页|\b(?:section|divider|chapter)(?: header)?\b",
    "closing": r"封底|尾页|结尾|结束页|致谢|答疑|谢幕|谢谢|\b(?:closing|ending|end slide|thanks?|thank you|q\s*&\s*a)\b",
}
FIELDS = {"footer": PH.FOOTER, "number": PH.SLIDE_NUMBER}
TRACKED = ("title", "footer", "number")


def protected(*records):
    return any(isinstance(r, dict) and (r.get("locked") is True or r.get("repair") is False or
               r.get("authorized") is True) for r in records)


def special_role(name):
    kinds = [k for k, pattern in SPECIAL.items() if re.search(pattern, str(name), re.I)]
    return kinds[0] if len(kinds) == 1 else None


def classify(layout):
    return special_role(layout.name) or {"title": "cover", "secHead": "section"}.get(layout._element.get("type"))


def slot_role(ph):
    t = tag(ph)
    if t in TITLES:
        return "title"
    if t in BODY:
        return "body"
    return next((k for k, v in FIELDS.items() if t == v), t.name.lower())


def slots(layout):
    return [dict(idx=idx(p), type=tag(p).name, role=slot_role(p), box=rect(p)) for p in layout.placeholders]


def lone(items, role):
    matches = [s for s in items if s["role"] == role and s.get("box") and min(s["box"][2:]) > 0]
    return matches[0] if len(matches) == 1 else None


def explicit(s):
    """Observe typed runs, including number fields and native table cells."""
    fonts, colors = {}, set()
    for r in s._element.xpath(".//a:rPr|.//a:defRPr"):
        for child in r:
            name = child.tag.rsplit("}", 1)[-1]
            if name in ("latin", "ea", "cs") and child.get("typeface"):
                value = child.get("typeface")
                if not value.startswith(("+mj-", "+mn-")):
                    fonts.setdefault(name, set()).add(value)
            if name == "solidFill":
                for col in child:
                    colors.add(col.tag.rsplit("}", 1)[-1] + "/" + str(col.get("val")))
    out = {name: sorted(values) for name, values in fonts.items()}
    if colors:
        out["color"] = sorted(colors)
    return out


def origins(plan, step):
    """Yield the exact location and merged block for each entry produced by build.blocks."""
    from build import blocks
    paths = [[k] for k in ("title", "body") if k in step]
    paths.extend(["blocks", i] for i in range(len(step.get("blocks", []))))
    paths.extend([k] for k in FIELDS if step.get(k, plan.get(k)))
    return list(zip(paths, blocks(plan, step, 1)))


def hidden_field(layout, key):
    attr = "ftr" if key == "footer" else "sldNum"
    for layer in (layout, layout.slide_master):
        for element in layer._element.xpath("./p:hf"):
            if attr in element.attrib:
                return element.get(attr).lower() in ("false", "0")
    return False


def signature(obj, role):
    style = obj["style"]
    return dict(idx=obj["idx"], box=obj["box"], text=obj.get("text") if role == "footer" else None,
                dynamic=obj.get("dynamic") if role == "number" else None,
                face=[style.get(k) for k in ("latin", "ea", "color", "pt_range")])


def compatible_layout(step, plan, candidate):
    """Only reflow simple text that has not pinned its exact position or style."""
    if step.get("blocks") or "title" not in step:
        return False
    for role in ("title", "body", "footer", "number"):
        v = step.get(role, plan.get(role) if role in FIELDS else None)
        if not v:
            continue
        if (protected(v, plan.get("styles", {}).get(role)) or not lone(candidate["slots"], role)
                or role in candidate["disabled"]):
            return False
        if isinstance(v, dict) and (set(v) & {"box", "fraction", "anchor", "ph", "copy", "caption"}
                                    or v.get("role", role) != role):
            return False
    return True


def analyze(plan, files, prs, pages, evidence, start):
    """Retain counterpart hashes, local exceptions and ambiguous role choices as evidence."""
    from audit import chain
    source = files[plan["template"]]
    target = open_deck(source)
    canvas = inches((prs.slide_width, prs.slide_height))
    findings, records, layouts = [], [], {}
    first = int(prs._element.get("firstSlideNum", "1"))
    role_index = {}
    for mid, master in enumerate(target.slide_masters):
        for lid, layout in enumerate(master.slide_layouts):
            key = f"{mid}:{lid}"
            kind = classify(layout)
            spec = dict(layout=key, name=layout.name, role=kind, slots=slots(layout),
                        disabled=[k for k in FIELDS if hidden_field(layout, k)])
            layouts[key] = spec
            if kind:
                role_index.setdefault((mid, kind), []).append(key)
    refs = {}
    chain_cache = {}

    for row, step, slide, ledger in zip(pages, plan["slides"], prs.slides, evidence["pages"]):
        n, key = row["page"], step["layout"]
        mid, lid = map(int, key.split(":"))
        expected = target.slide_masters[mid].slide_layouts[lid]
        declared = layouts[f"{mid}:{lid}"]
        role = special_role(step.get("role"))
        choices = role_index.get((mid, role), [])
        wanted = declared["slots"]
        if key not in chain_cache:
            chain_cache[key] = chain(expected)
        observed = row.get("chain", {})
        match = {k: observed.get(k) == v for k, v in chain_cache[key].items()}
        flags = row.get("template_check", {})
        visible = master_visible(slide)
        logos = []
        for layer, label in ((expected.slide_master, "master"), (expected, "layout")):
            for mark in inspect_layer(layer, label, canvas):
                if mark["kind"] == "logo_candidate":
                    logos.append(dict(layer=label, id=mark["id"], sha256=mark["image_sha256"],
                                      visible_by_layer=label == "layout" or visible,
                                      same_layer=flags.get("layer_match")))
        page = dict(page=n, layout=key, layout_name=expected.name, role=role,
                    role_layouts=choices, slots=wanted, chain=observed,
                    expected_chain=chain_cache[key], chain_match=all(match.values()), match=match,
                    theme_match=flags.get("theme_match"), layer_match=flags.get("layer_match"),
                    master_shapes_visible=visible, logos=logos, objects=[], consistency={},
                    sample=flags.get("sample"), sample_local=flags.get("sample_local", []))
        records.append(page)

        def warn(code, info, suggestion, sid=None):
            findings.append(dict(page=n, shape=sid, code=code, evidence=info, suggestion=suggestion))

        if role and choices and key not in choices:
            warn("role_layout", {"role": role, "used": key, "candidates": choices},
                 "Use a matching native layout on this master. Check title, body and footer positions.")
        elif role and not choices:
            page["role_note"] = "No named dedicated layout on this master; inspect the selected template layout."
        by_id = {r["id"]: (path, raw, r) for r, (path, raw) in
                 zip(ledger["objects"], origins(plan, step))}
        shapes = {s.shape_id: s for s in slide.shapes}
        bound = []
        for obj in row["shapes"]:
            sid = obj["id"]
            if sid not in shapes:
                continue
            s = shapes[sid]
            path, block, original = by_id.get(sid, (None, {}, {}))
            typ = original.get("role", obj.get("role", "unknown"))
            linked = idx(s) if s.is_placeholder else None
            template_slot = next((p for p in wanted if p["idx"] == linked), None)
            valid = bool(template_slot and template_slot["type"] == tag(s).name)
            if valid and template_slot["role"] not in ("footer", "number", "date", "header"):
                bound.append(linked)
            overrides = explicit(s)
            style = {k: obj["style"][k] for k in ("latin", "ea", "pt_range", "color")
                     if k in obj.get("style", {})}
            item = dict(shape=sid, path=path, kind=original.get("kind"), role=typ,
                        idx=linked, valid_link=valid, box=obj.get("box"), style=style,
                        inherits_box=obj.get("inherits_box"), direct=overrides,
                        anchor=block.get("anchor"))
            page["objects"].append(item)
            if typ in TRACKED:
                item["text"] = obj.get("text")
            if typ == "number":
                dynamic = s._element.xpath(".//a:fld[@type='slidenum']")
                item.update(dynamic=len(dynamic) == 1, expected_number=first+n-1)
                if len(dynamic) != 1 or str(item["text"]).strip() != str(first+n-1):
                    warn("page_field_value", {"expected": first+n-1, "text": item["text"],
                         "dynamic_fields": len(dynamic)}, "Confirm starting number and rebuild dynamic fields.", sid)
            if typ in TRACKED and (not valid or template_slot["role"] != typ):
                warn("field_binding", {"role": typ, "idx": linked, "target": lone(wanted, typ)},
                     "Bind the title or field to the matching template placeholder.", sid)
            elif linked is not None and (not valid or template_slot["role"] in TRACKED and typ != template_slot["role"]):
                warn("placeholder_role", {"role": typ, "idx": linked, "target": template_slot},
                     "Check the placeholder kind and role against the actual layout.", sid)
            if overrides:
                warn("theme_override", {"direct": overrides, "role": typ, "style": style},
                     "Restore inherited template fonts and colors unless the local style is required.", sid)
            if typ == "logo" or MARK.search(s.name or ""):
                image_id = picture_id(s)
                same = bool(image_id and any(x["sha256"] == image_id and x["layer"] in ("master", "layout")
                                             for x in logos))
                logos.append(dict(layer="slide", id=sid, sha256=image_id, matches_template=same))
                if not same and not block.get("authorized"):
                    warn("local_mark", {"id": sid, "hash": image_id, "matches_template": same},
                         "Check the original brand asset and authorization; do not invent a logo.", sid)
        page["content_indices"] = bound
        if not bound:
            warn("missing_content_link", {"layout": key, "reserved_only": bool(flags.get("bound_indices"))},
                 "Bind at least one substantive object to this layout. Footer fields alone do not suffice.")
        for field in TRACKED:
            group = [x for x in page["objects"] if x["role"] == field]
            state = page["consistency"][field] = {"count": len(group)}
            if field in FIELDS:
                state["disabled_by_template"] = field in declared["disabled"]
            if len(group) != 1:
                state["status"] = "absent" if not group else "duplicate"
                if group or (field in FIELDS and step.get(field, plan.get(field))):
                    warn("field_count", {"role": field, "count": len(group)},
                         "Check the expected title or reserved field and remove unintended duplicates.")
                continue
            obj = group[0]
            sig = signature(obj, field)
            refn, before = refs.setdefault((key, field), (n, sig))
            changed = {k: {"before": before[k], "observed": value} for k, value in sig.items()
                       if before[k] != value and (k != "box" or not before[k] or not value
                                                 or displacement(before[k], value) > .04)}
            state.update(status="different" if changed else "consistent",
                         reference_page=refn, observed=sig, differences=changed)
            if "text" in changed or "dynamic" in changed:
                warn("field_series", {"role": field, "reference_page": refn, "differences": changed},
                     "Check whether changing footer text or page-number behavior is intentional.", obj["shape"])
            if state.get("disabled_by_template"):
                warn("suppressed_field", {"role": field, "layout": key},
                     "The template disables this field. Check the case rules before changing its visibility.",
                     obj["shape"])
    for i, page in enumerate(records):
        page["recoverable"] = {}
        if i == 0 or i == len(records)-1 or page["role"]:
            continue
        left, right = records[i-1], records[i+1]
        if left["layout"] != page["layout"] or right["layout"] != page["layout"]:
            continue
        step = plan["slides"][i]
        for field in FIELDS:
            state = page["consistency"][field]
            if (state["count"] or state["disabled_by_template"] or field in step or field in plan
                    or not lone(page["slots"], field)):
                continue
            a, b = [r["consistency"][field].get("observed") for r in (left, right)]
            if not a or a != b or a["idx"] != lone(page["slots"], field)["idx"]:
                continue
            if (field == "footer" and not a.get("text")) or (field == "number" and not a.get("dynamic")):
                continue
            page["recoverable"][field] = [i, i+2]
            state["status"] = "gap"
            findings.append(dict(page=i+1, shape=None, code="field_consensus_gap",
                evidence={"role": field, "neighbors": [i, i+2]},
                suggestion="Use verified neighboring fields only if this page is not exempt."))
    return dict(case_id=plan.get("case_id"), template_sha256=digest(source),
                deck_sha256=evidence["deck_sha256"], layouts=layouts, pages=records, findings=findings,
                themes={str(i): colors_fonts(m.slide_layouts[0]) for i, m in enumerate(target.slide_masters)
                        if len(m.slide_layouts)})


def available(target, page, sid, reserved):
    if not target:
        return False
    for x in page["objects"]:
        if x["shape"] != sid and (x["idx"] == target["idx"] or
                                 x.get("box") and intersects(target["box"], x["box"], .025)):
            return False
    return not any(d["kind"] != target["role"] and d.get("box") and intersects(target["box"], d["box"])
                   for d in reserved)


def propose(plan, report):
    """Only propose edits. The repair driver must rebuild and reject regressions."""
    updated, changes = deepcopy(plan), []
    trace = report.get("template_trace", {})
    if protected(plan) or report.get("errors") or len(trace.get("pages", [])) != len(plan["slides"]):
        return updated, changes
    for page, step, row in zip(trace["pages"], updated["slides"], report["pages"]):
        n = page["page"]
        if (protected(step) or row.get("errors") or page["layout"] != step["layout"]
                or not all(page.get(k) for k in ("chain_match", "theme_match", "layer_match"))):
            continue
        reserved = row.get("template_check", {}).get("reserved", [])
        styles = plan.get("styles", {})

        def log(rule, sid, before, after):
            changes.append(dict(rule=rule, page=n, shape=sid, before=before, after=after))

        others = page["role_layouts"]
        if len(others) == 1 and step["layout"] != others[0] and not step.get("locked_layout"):
            candidate = trace["layouts"][others[0]]
            if compatible_layout(step, plan, candidate):
                original = step["layout"]
                step["layout"] = candidate["layout"]
                log("role_layout", None, {"layout": original}, {"layout": step["layout"]})

        for obj in page["objects"]:
            path, role, sid = obj["path"], obj["role"], obj["shape"]
            if not path or obj["kind"] != "text":
                continue
            if path[0] == "blocks":
                parent, key = step["blocks"], path[1]
                raw = parent[key]
            else:
                parent, key = step, path[0]
                raw = step.get(key, plan.get(key))
            spec = styles.get(role, {})
            if protected(raw, spec):
                continue
            block = deepcopy(raw) if isinstance(raw, dict) else ({} if role == "number" else {"text": raw})
            changed = False
            if obj["direct"] and role in ("title", "body", "footer", "number", "caption"):
                drop = {}
                for prop, source in (("font", "latin"), ("ea", "ea"), ("color", "color")):
                    value = block.get(prop, spec.get(prop))
                    if value and source in obj["direct"]:
                        drop[prop] = value
                        if spec.get(prop):
                            block[prop] = None
                        else:
                            block.pop(prop, None)
                if drop:
                    log("inherit_theme", sid, drop, {k: "inherited" for k in drop})
                    changed = True
            if (step["layout"] == page["layout"] and role in (*TRACKED, "body") and obj["idx"] is None
                    and "box" in block and not block.get("caption") and block.get("ph") is None
                    and sum(x["role"] == role for x in page["objects"]) == 1):
                target = lone(page["slots"], role)
                if (not page["consistency"].get(role, {}).get("disabled_by_template")
                        and (role != "body" or target and contains(target["box"], block["box"])
                             and displacement(target["box"], block["box"]) <= .04)
                        and available(target, page, sid, reserved)):
                    original = block.pop("box")
                    block["ph"] = target["idx"]
                    log("bind_" + role, sid, {"idx": None, "box": original},
                        {"idx": target["idx"], "box": target["box"]})
                    changed = True
            if changed:
                parent[key] = True if role == "number" and not block else block
        if step["layout"] != page["layout"]:
            continue
        for field, neighbors in page["recoverable"].items():
            header = lone(page["slots"], field)
            if (field in plan or field in step or protected(styles.get(field))
                    or not available(header, page, None, reserved)):
                continue
            left, right = [plan["slides"][i-1].get(field) for i in neighbors]
            if protected(left, right) or not left or left != right:
                continue
            if isinstance(left, dict) and any(k in left for k in ("box", "fraction", "anchor", "caption")):
                continue
            if field == "number" and left is not True:
                continue
            if field == "footer" and not isinstance(left, str):
                continue
            step[field] = left
            log("restore_" + field, None, {"count": 0},
                {"count": 1, "idx": header["idx"], "neighbor_pages": neighbors, "value": left})
    return updated, changes
