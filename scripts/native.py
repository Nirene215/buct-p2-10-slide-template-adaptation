"""Move one editable object between slides. Requires python-pptx 1.0.2."""

from copy import deepcopy
from math import cos, radians, sin
from pathlib import PurePosixPath
import re

from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.opc.oxml import CT_Relationships
from pptx.opc.package import PartFactory
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn


_R = qn("r:id")[:-2]
_CHART_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
_CHILDREN = {RT.IMAGE, RT.PACKAGE, RT.CHART_COLOR_STYLE, _CHART_STYLE,
             RT.CHART_USER_SHAPES, RT.THEME_OVERRIDE}


def _refs(xml, part):
    """Also detect references silently dropped when a source target is missing."""
    for node in xml.iter():
        if node.tag in (qn("a:hlinkClick"), qn("a:hlinkHover")) or "action" in node.attrib:
            raise ValueError("remove actions/hyperlinks explicitly before migration")
        for key, rid in node.attrib.items():
            if key.startswith(_R):
                if rid not in part.rels:
                    raise ValueError(f"missing {part.partname} relationship {rid}")
                yield node, key, part.rels[rid]


def _copy_parts(refs, package):
    """Clone into a detached graph, keeping internal rIds (including implicit styles)."""
    used = {p.partname.lower() for p in package.iter_parts()}
    copies = {}

    def clone(rel, allowed):
        if rel.is_external or rel.reltype not in allowed:
            raise ValueError(f"unsupported or external relationship {rel.reltype}")
        old = rel.target_part
        if rel.reltype == RT.PACKAGE and old.content_type != CT.SML_SHEET:
            raise ValueError("only embedded XLSX chart data supported")
        if old in copies:
            return copies[old]
        path = PurePosixPath(old.partname)
        prefix = re.sub(r"\d+$", "", path.stem)
        i = 1
        while True:
            name = PackURI(str(path.with_name(f"{prefix}{i}{path.suffix}")))
            if name.lower() not in used:
                break
            i += 1
        used.add(name.lower())
        new = PartFactory(name, old.content_type, package, old.blob)
        copies[old] = new
        if hasattr(old, "_element"):
            list(_refs(old._element, old))
        rels, targets = CT_Relationships.new(), {}
        for sub in old.rels.values():
            child = clone(sub, _CHILDREN)
            targets[child.partname] = child
            rels.add_rel(sub.rId, sub.reltype, child.partname.relative_ref(name.baseURI))
        new.load_rels_from_xml(rels, targets)
        return new

    return [(node, attr, rel.reltype, clone(rel, {RT.CHART, RT.IMAGE}))
            for node, attr, rel in refs]


def _grid(items, attr, total):
    """Table cells use their own dimensions, independent of the frame transform."""
    sizes = [int(e.get(attr)) for e in items]
    original = sum(sizes)
    if original <= 0:
        raise ValueError("invalid source table grid")
    cumulative = previous = 0
    for item, size in zip(items, sizes):
        cumulative += size
        edge = round(total * cumulative / original)
        item.set(attr, str(edge - previous))
        previous = edge


def transplant(src_slide, shape_id, dest_slide, box):
    """Copy a top-level shape into (x, y, w, h) EMU. Does not reduce text size."""
    matches = [s for s in src_slide.shapes if s.shape_id == int(shape_id)]
    if len(matches) != 1:
        raise ValueError(f"expected one top-level shape with id {shape_id}")
    source = matches[0]
    xml = deepcopy(source._element)
    if xml.tag not in (qn("p:sp"), qn("p:pic")) and not (source.has_chart or source.has_table):
        raise ValueError("only native charts, tables, still pictures and simple shapes supported")
    x, y, w, h = map(round, box)
    sw, sh = source.width, source.height
    if not sw or not sh or min(w, h, sw, sh) <= 0:
        raise ValueError("unresolved or invalid source/destination geometry")
    angle = radians(source.rotation)
    c, s = abs(cos(angle)), abs(sin(angle))
    scale = min(w / (sw*c + sh*s), h / (sw*s + sh*c))
    cw, ch = round(sw*scale), round(sh*scale)
    if xml.ph is not None:
        xml.ph.getparent().remove(xml.ph)
        if xml.tag == qn("p:sp") and not xml.is_autoshape and not xml.has_custom_geometry:
            xml.nvSpPr.cNvSpPr.txBox = True
    nv = xml.xpath("./*[1]/p:cNvPr")[0]
    for uid in nv.xpath(".//*[local-name()='creationId']"):
        uid.getparent().remove(uid)
    if source.has_table:
        _grid(xml.xpath(".//a:tblGrid/a:gridCol"), "w", cw)
        _grid(xml.xpath(".//a:tbl/a:tr"), "h", ch)
    xml.x, xml.y, xml.cx, xml.cy = x + (w-cw)//2, y + (h-ch)//2, cw, ch
    refs = list(_refs(xml, src_slide.part))
    if source.has_chart and not any(r.reltype == RT.CHART for _, _, r in refs):
        raise ValueError("missing native chart data")
    if xml.tag == qn("p:pic") and not any(r.reltype == RT.IMAGE for _, _, r in refs):
        raise ValueError("missing embedded image")
    links = _copy_parts(refs, dest_slide.part.package)
    shapes = dest_slide.shapes
    nv.set("id", str(shapes._next_shape_id))
    for node, key, reltype, child in links:
        node.set(key, dest_slide.part.relate_to(child, reltype))
    shapes._spTree.insert_element_before(xml, "p:extLst")
    return shapes._shape_factory(xml)
