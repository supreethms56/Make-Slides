#!/usr/bin/env python3
"""Move the slides of existing .pptx files onto a template.

    pip install python-pptx
    python apply_template.py Basic_Template.pptx deck.pptx [more.pptx ...] [-o OUTDIR]

Writes <name>_templated.pptx; originals are not modified.
The first slide of the template supplies the background and corner decorations.
"""
import argparse, copy, io, itertools, re
from pathlib import Path
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn

# Fractions of the template slide, chosen to stay clear of the decorations.
TITLE_BOX = (0.07, 0.03, 0.85, 0.14)   # left, top, width, height
BODY_BOX = (0.07, 0.20, 0.86, 0.66)
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_ids = itertools.count(1000)


def box(prs, frac):
    w, h = prs.slide_width, prs.slide_height
    return int(frac[0] * w), int(frac[1] * h), int(frac[2] * w), int(frac[3] * h)


def rename_parts(part, seen):
    """Give copied chart/diagram/media parts unique names to avoid clashes."""
    if part in seen:
        return
    seen.add(part)
    name = str(part.partname)
    stem, ext = name.rsplit(".", 1)
    part.partname = PackURI(f"{re.sub(r'[0-9]+$', '', stem)}{next(_ids)}.{ext}")
    for rel in part.rels.values():
        if not rel.is_external:
            rename_parts(rel.target_part, seen)


def copy_rels(element, src_part, dst_part, seen):
    """Re-create every relationship (image, link, chart...) the XML points to."""
    for node in element.iter():
        for attr, rid in list(node.attrib.items()):
            if not attr.startswith("{%s}" % R_NS) or rid not in src_part.rels:
                continue
            rel = src_part.rels[rid]
            if rel.is_external:
                new = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            elif rel.reltype == RT.IMAGE and hasattr(rel.target_part, "blob"):
                _, new = dst_part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
            elif rel.reltype == RT.SLIDE:      # jump-to-slide links are dropped
                node.getparent().remove(node)
                break
            else:
                rename_parts(rel.target_part, seen)
                new = dst_part.relate_to(rel.target_part, rel.reltype)
            node.set(attr, new)


def restyle(element, scale, default_pt, keep):
    """Scale font sizes; unless keep, let the template's fonts apply."""
    for tag in ("a:rPr", "a:defRPr", "a:endParaRPr"):
        for rpr in element.iter(qn(tag)):
            if rpr.get("sz"):
                rpr.set("sz", str(max(100, int(int(rpr.get("sz")) * scale))))
            if not keep:
                for child in list(rpr):
                    if child.tag in (qn("a:latin"), qn("a:ea"), qn("a:cs")):
                        rpr.remove(child)
    if default_pt:
        for run in element.iter(qn("a:r")):
            rpr = run.find(qn("a:rPr"))
            if rpr is None:
                rpr = run.makeelement(qn("a:rPr"), {})
                run.insert(0, rpr)
            if not rpr.get("sz"):
                level = run.getparent().find(qn("a:pPr"))
                lvl = int(level.get("lvl", 0)) if level is not None else 0
                rpr.set("sz", str(int(max(default_pt - 2 * lvl, 10) * scale * 100)))


def geometry(shape):
    vals = (shape.left, shape.top, shape.width, shape.height)
    return None if any(v is None for v in vals) else vals


def set_geometry(el, left, top, width, height):
    """Write position/size on any shape element, creating <xfrm> if inherited."""
    if el.tag == qn("p:graphicFrame"):
        xfrm = el.find(qn("p:xfrm"))
    else:
        pr = el.find(qn("p:grpSpPr")) if el.tag == qn("p:grpSp") else el.find(qn("p:spPr"))
        xfrm = pr.find(qn("a:xfrm"))
        if xfrm is None:
            xfrm = pr.makeelement(qn("a:xfrm"), {})
            pr.insert(0, xfrm)
    for tag, keys, vals in (("a:off", ("x", "y"), (left, top)),
                            ("a:ext", ("cx", "cy"), (width, height))):
        node = xfrm.find(qn(tag))
        if node is None:
            node = xfrm.makeelement(qn(tag), {})
            xfrm.append(node)
        for k, v in zip(keys, vals):
            node.set(k, str(int(v)))


def convert(template, source, out, keep):
    prs, src = Presentation(template), Presentation(source)
    sample = prs.slides[0]
    bg = sample._element.cSld.find(qn("p:bg"))
    decor = [s._element for s in sample.shapes if not s.is_placeholder]
    layout = next(l for l in prs.slide_layouts if l.name == "Title Only")
    font_scale = prs.slide_width / src.slide_width
    seen, warnings = set(), []

    for number, old in enumerate(src.slides, 1):
        new = prs.slides.add_slide(layout)
        tree = new.shapes._spTree
        title_ph = new.shapes.title
        for ph in list(new.placeholders):
            if ph.placeholder_format.idx != 0:
                ph._element.getparent().remove(ph._element)
        if bg is not None:
            new._element.cSld.insert(0, copy.deepcopy(bg))
        for el in decor:
            clone = copy.deepcopy(el)
            copy_rels(clone, sample.part, new.part, seen)
            tree.append(clone)

        old_title = old.shapes.title
        content = [s for s in old.shapes
                   if (old_title is None or s.shape_id != old_title.shape_id)
                   and not (s.is_placeholder and s.placeholder_format.type is not None
                            and int(s.placeholder_format.type) in (13, 15, 16))]

        # Fit the area the old content occupied into the template's body box.
        geos = [g for g in map(geometry, content) if g]
        bx, by, bw, bh = box(prs, BODY_BOX)
        has_title = bool(old_title is not None and old_title.has_text_frame
                         and old_title.text.strip())
        if not has_title:      # no title to make room for: use the title area too
            top = box(prs, TITLE_BOX)[1] + int(0.05 * prs.slide_height)
            by, bh = top, by + bh - top
        scale = font_scale
        if geos:
            x0 = min(g[0] for g in geos)
            y0 = min(g[1] for g in geos)
            cw = max(g[0] + g[2] for g in geos) - x0
            ch = max(g[1] + g[3] for g in geos) - y0
            scale = min(bw / max(cw, 1), bh / max(ch, 1), font_scale)
            dx, dy = bx + (bw - cw * scale) / 2 - x0 * scale, by - y0 * scale

        if has_title:
            title_ph.left, title_ph.top, title_ph.width, title_ph.height = box(prs, TITLE_BOX)
            title_ph.text = old_title.text_frame.text
            restyle(title_ph._element, 1, 30 * font_scale, keep)
        else:
            title_ph._element.getparent().remove(title_ph._element)

        for shape in content:
            el = copy.deepcopy(shape._element)
            copy_rels(el, old.part, new.part, seen)
            is_text_ph = shape.is_placeholder and shape.has_text_frame
            nv = el.find(".//" + qn("p:ph"))
            if nv is not None:
                if is_text_ph:            # bind to the template's body style
                    nv.set("type", "body")
                    nv.set("idx", str(next(_ids)))
                else:                     # filled picture/table/chart holder
                    nv.getparent().remove(nv)
            g = geometry(shape)
            if g:
                set_geometry(el, g[0] * scale + dx, g[1] * scale + dy,
                             g[2] * scale, g[3] * scale)
            else:
                warnings.append(f"slide {number}: '{shape.name}' has no position")
            for col in el.iter(qn("a:gridCol")):
                col.set("w", str(int(int(col.get("w")) * scale)))
            for row in el.iter(qn("a:tr")):
                row.set("h", str(int(int(row.get("h")) * scale)))
            is_table = el.find(".//" + qn("a:tbl")) is not None
            # Text must grow or shrink by the same factor as its box.
            has_text = el.find(".//" + qn("a:r")) is not None
            restyle(el, scale, 18 if has_text else None, keep)
            for spacing in el.iter(qn("a:spcPts")):
                spacing.set("val", str(int(int(spacing.get("val")) * scale)))
            if is_text_ph and shape.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
                for para in el.iter(qn("a:p")):          # no bullets on subtitles
                    pr = para.get_or_add_pPr()
                    pr.set("algn", "ctr")
                    pr.set("indent", "0")
                    pr.set("marL", "0")
                    if pr.find(qn("a:buNone")) is None:
                        pr.insert_element_before(pr.makeelement(qn("a:buNone"), {}),
                                                 "a:tabLst", "a:defRPr", "a:extLst")
            tree.append(el)

        # Shape ids must be unique within a slide.
        for i, node in enumerate(tree.iter(qn("p:cNvPr")), 2):
            node.set("id", str(i))
        if old.has_notes_slide and old.notes_slide.notes_text_frame is not None:
            new.notes_slide.notes_text_frame.text = old.notes_slide.notes_text_frame.text

    first = prs.slides._sldIdLst[0]       # remove the template's sample slide
    prs.part.drop_rel(first.rId)
    prs.slides._sldIdLst.remove(first)
    prs.save(out)
    return len(src.slides), warnings


def main():
    ap = argparse.ArgumentParser(description="Apply a template to existing decks.")
    ap.add_argument("template")
    ap.add_argument("sources", nargs="+")
    ap.add_argument("-o", "--outdir", help="default: next to each source file")
    ap.add_argument("--keep-fonts", action="store_true", help="keep original font faces")
    args = ap.parse_args()
    for source in map(Path, args.sources):
        outdir = Path(args.outdir) if args.outdir else source.parent
        outdir.mkdir(parents=True, exist_ok=True)
        out = outdir / f"{source.stem}_templated.pptx"
        count, warnings = convert(args.template, source, out, args.keep_fonts)
        print(f"{source.name}: {count} slides -> {out}")
        for w in warnings:
            print("  check", w)


if __name__ == "__main__":
    main()