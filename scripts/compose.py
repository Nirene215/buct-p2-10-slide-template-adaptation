"""Resolve real placeholder geometry and apply small, explicit layout overrides."""
import math
import unicodedata
from copy import deepcopy

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

TITLES = (PH.TITLE, PH.CENTER_TITLE, PH.VERTICAL_TITLE)
BODY = (PH.BODY, PH.OBJECT, PH.SUBTITLE, PH.VERTICAL_BODY, PH.VERTICAL_OBJECT)
MEDIA = {"image": (PH.PICTURE, PH.BITMAP), "table": (PH.TABLE,), "chart": (PH.CHART,)}
DEFAULT = {"title": 30, "body": 20, "caption": 14, "table": 16, "chart": 14,
           "footer": 11, "number": 11}


def inches(box):
    return [round(float(n) / 914400, 4) for n in box]


def geometry(shape):
    return tuple(getattr(shape, n) for n in ("left", "top", "width", "height"))


def drop(shape):
    el = shape._element
    el.getparent().remove(el)


def position(shape, box):
    shape.left, shape.top, shape.width, shape.height = box


def bind(shape, ph):
    if ph is None:
        return
    node = shape._element.xpath("./*/p:nvPr")[0]
    node.insert(0, deepcopy(ph._element.ph))
    drop(ph)


def tag(ph):
    return ph.placeholder_format.type


def idx(ph):
    return ph.placeholder_format.idx


def auto_ph(slide, role, kind, used):
    if role == "title":
        types = TITLES
    elif role in ("number", "footer"):
        types = (PH.SLIDE_NUMBER if role == "number" else PH.FOOTER,)
    elif kind == "text":
        types = BODY
    else:
        types = MEDIA.get(kind, ()) + (PH.OBJECT,)
    candidates = [p for p in slide.slide_layout.placeholders if tag(p) in types and idx(p) not in used]
    if not candidates:
        return None
    return min(candidates, key=lambda p: (types.index(tag(p)), idx(p)))


def slots(slide, b, used, role, kind):
    layout = slide.slide_layout
    target = b.get("ph")
    if "anchor" in b and target is not None:
        raise ValueError("Use either ph (consume) or anchor (measure)")
    if "anchor" in b:
        target = b["anchor"]
    if target is None and "box" not in b:
        hint = auto_ph(slide, role, kind, used)
        if hint is None:
            raise ValueError(f"No available {role}/{kind} placeholder; supply an explicit box")
        target = idx(hint)
    ph = None
    if target is not None:
        lp = layout.placeholders.get(idx=target)
        if lp is None:
            raise ValueError(f"No such layout placeholder {target}")
        if "anchor" not in b:
            if target in used:
                raise ValueError(f"Reused placeholder {target}; use anchor with a distinct fraction")
            used.add(target)
            if target not in [idx(p) for p in slide.placeholders]:
                slide.shapes.clone_placeholder(lp)
            ph = slide.placeholders[target]
            if kind != "text" and tag(ph) not in MEDIA.get(kind, ()) + (PH.OBJECT,):
                raise ValueError(f"Cannot bind {kind} to {tag(ph)}; use an anchor instead")
            if kind == "text" and tag(ph) not in TITLES + BODY + (PH.FOOTER, PH.SLIDE_NUMBER, PH.DATE, PH.HEADER):
                raise ValueError(f"Incompatible text placeholder {tag(ph)}")
    if "box" in b:
        if "fraction" in b or "anchor" in b:
            raise ValueError("box is absolute; use fraction with ph or anchor separately")
        box = tuple(Inches(x) for x in b["box"])
    else:
        box = geometry(lp)
        if None in box:
            raise ValueError(f"Unresolved geometry for idx={target}; supply box")
        if "fraction" in b:
            x, y, w, h = b["fraction"]
            if min(x, y, w, h) < 0 or x + w > 1.000001 or y + h > 1.000001:
                raise ValueError("fraction must stay within its anchor")
            l, t, a, c = box
            box = tuple(round(n) for n in (l + x*a, t + y*c, w*a, h*c))
    if len(box) != 4 or min(box[2:]) <= 0:
        raise ValueError(f"Invalid placement {box}")
    return ph, box


def em_width(text):
    # Advisory, deliberately does not mutate text or shrink the font.
    return sum(1.0 if unicodedata.east_asian_width(ch) in ("W", "F") else
               .29 if ch in " i.,'l|!" else .81 if ch in "WwMm@%" else .54 for ch in text)


def check_text(lines, size, width, height):
    if not size:
        return None
    available = max(1, width / 12700 - 12)
    rows = sum(max(1, math.ceil(size * em_width(line) / available)) for line in lines)
    return rows if rows * size * 1.14 > height / 12700 - 4 else None


def set_color(font, color):
    if color.startswith("#") and len(color) == 7:
        font.color.rgb = RGBColor.from_string(color[1:].upper())
    else:
        font.color.theme_color = MSO_THEME_COLOR[color.upper()]


def font_style(run, s):
    font = run.font
    if s.get("pt"):
        font.size = Pt(s["pt"])
    if "bold" in s:
        font.bold = s["bold"]
    if s.get("color"):
        set_color(font, s["color"])
    if s.get("font"):
        font.name = s["font"]
    if s.get("ea"):
        rp = run._r.get_or_add_rPr()
        ea = OxmlElement("a:ea")
        ea.set("typeface", s["ea"])
        rp.insert_element_before(ea, "a:cs", "a:sym", "a:hlinkClick", "a:extLst")


def style_for(plan, b, role, linked):
    style = {**plan.get("styles", {}).get(role, {}), **b}
    if not linked:
        style.setdefault("pt", DEFAULT.get(role, 18))
    return style


def put_text(frame, text, s, plain=False):
    if isinstance(text, list):
        lines = [str(x) for x in text]
    else:
        lines = str(text).split("\n")
    if not lines or not any(x.strip() for x in lines):
        raise ValueError("Blank text block")
    frame.clear()
    if plain:
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
    if s.get("pt") is not None:
        frame.auto_size = MSO_AUTO_SIZE.NONE
    for n, line in enumerate(lines):
        p = frame.add_paragraph() if n else frame.paragraphs[0]
        if "align" in s:
            p.alignment = PP_ALIGN[s["align"].upper()]
        if "gap" in s:
            p.space_after = Pt(s["gap"])
        if "spacing" in s:
            p.line_spacing = float(s["spacing"])
        if plain or s.get("no_bullets"):
            pp = p._p.get_or_add_pPr()
            pp.set("marL", "0")
            pp.set("indent", "0")
            pp.append(OxmlElement("a:buNone"))
        r = p.add_run()
        r.text = line
        font_style(r, s)
    return lines


def text_shape(slide, ph, box, b, style, warnings):
    shape = ph if ph is not None else slide.shapes.add_textbox(*box)
    if ph is not None and ("box" in b or "fraction" in b):
        position(shape, box)
    lines = put_text(shape.text_frame, b["text"], style, ph is None)
    n = check_text(lines, style.get("pt"), *box[2:])
    if n:
        warnings.append(f"Possible overflow, estimated {n} lines in shape {shape.shape_id}")
    return shape
