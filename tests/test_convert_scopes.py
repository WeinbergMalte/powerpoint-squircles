"""Coverage for the shape scopes squircle_ify used to skip silently.

python-pptx's ``slide.shapes`` does not descend into ``<p:grpSp>``, and
``prs.slides`` never sees layouts or masters. A corporate deck that keeps its
rounded rectangles in a layout used to report "converted 0 shape(s)" while
looking, to the user, like a deck full of them.
"""

from __future__ import annotations

import copy

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from powerpoint_squircles import count_candidates, squircle_ify, squircle_ify_report
from powerpoint_squircles.geometry import NS as NS_A

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def a(tag: str) -> str:
    return f"{{{NS_A}}}{tag}"


def p(tag: str) -> str:
    return f"{{{NS_P}}}{tag}"


PRST, CUST = a("prstGeom"), a("custGeom")


def _blank():
    prs = Presentation()
    return prs, prs.slides.add_slide(prs.slide_layouts[6])


def _add_roundrect(slide, i=0, adj=0.25):
    sp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1 + i), Inches(1), Inches(2), Inches(1)
    )
    sp.adjustments[0] = adj
    return sp


def _group_last_two(slide, gid=900):
    """Move the slide's last two <p:sp> elements into a new <p:grpSp>."""
    sp_tree = slide.shapes._spTree
    sps = sp_tree.findall(p("sp"))[-2:]

    grp = etree.SubElement(sp_tree, p("grpSp"))
    nv = etree.SubElement(grp, p("nvGrpSpPr"))
    etree.SubElement(nv, p("cNvPr"), id=str(gid), name=f"group{gid}")
    etree.SubElement(nv, p("cNvGrpSpPr"))
    etree.SubElement(nv, p("nvPr"))
    etree.SubElement(grp, p("grpSpPr"))
    for sp in sps:
        grp.append(sp)  # append moves the element out of spTree
    return grp


def _graft_roundrect(prs, target_sp_tree, adj=0.3):
    """Copy a rounded rectangle onto a layout/master, which python-pptx's
    LayoutShapes / MasterShapes cannot create directly."""
    scratch = prs.slides.add_slide(prs.slide_layouts[6])
    sp = _add_roundrect(scratch, adj=adj)
    target_sp_tree.append(copy.deepcopy(sp._element))
    scratch.shapes._spTree.remove(sp._element)  # leave the scratch slide empty
    return target_sp_tree


def _count(tree, tag):
    return sum(1 for _ in tree.iter(tag))


def _adj_values(tree):
    return {gd.get("fmla") for gd in tree.iter(a("gd")) if gd.get("name") == "adj"}


# ---------------------------------------------------------------- groups ---


def test_converts_shapes_nested_in_a_group():
    prs, slide = _blank()
    for i in range(4):
        _add_roundrect(slide, i)
    _group_last_two(slide)

    # python-pptx's shape collection stops at the group boundary: it reports
    # two loose shapes plus one group, while the XML holds four presets.
    assert len(slide.shapes) == 3
    assert _count(slide.shapes._spTree, PRST) == 4

    assert squircle_ify(prs) == 4
    assert _count(slide.shapes._spTree, PRST) == 0
    assert _count(slide.shapes._spTree, CUST) == 4


def test_converts_shapes_nested_two_groups_deep():
    prs, slide = _blank()
    for i in range(4):
        _add_roundrect(slide, i)
    inner = _group_last_two(slide, gid=900)
    outer = _group_last_two(slide, gid=901)
    outer.append(inner)

    assert squircle_ify(prs) == 4
    assert _count(slide.shapes._spTree, CUST) == 4


def test_grouped_shapes_keep_their_own_radius():
    prs, slide = _blank()
    _add_roundrect(slide, 0, adj=0.10)
    _add_roundrect(slide, 1, adj=0.40)
    _group_last_two(slide)

    squircle_ify(prs)
    assert _adj_values(slide.shapes._spTree) == {"val 10000", "val 40000"}


# ------------------------------------------------------ layouts / masters ---


def test_layouts_are_skipped_by_default_but_reported():
    prs, _ = _blank()
    layout_tree = _graft_roundrect(prs, prs.slide_masters[0].slide_layouts[6].shapes._spTree)

    assert squircle_ify(prs) == 0
    assert _count(layout_tree, PRST) == 1  # untouched
    assert count_candidates(prs)["layouts"] == 1  # but discoverable


def test_layouts_convert_when_asked():
    prs, _ = _blank()
    layout_tree = _graft_roundrect(prs, prs.slide_masters[0].slide_layouts[6].shapes._spTree)

    report = squircle_ify_report(prs, layouts=True)
    assert report["layouts"] == 1
    assert _count(layout_tree, CUST) == 1


def test_masters_convert_when_asked():
    prs, _ = _blank()
    master_tree = _graft_roundrect(prs, prs.slide_masters[0].shapes._spTree, adj=0.2)

    report = squircle_ify_report(prs, masters=True)
    assert report["masters"] == 1
    assert _count(master_tree, CUST) == 1


def test_default_template_masters_are_not_mangled_by_all_rects():
    """The stock master carries plain `rect` placeholders; rewriting those
    without being asked would change the template under the user."""
    prs, _ = _blank()
    master_tree = prs.slide_masters[0].shapes._spTree
    before = _count(master_tree, PRST)
    assert before > 0

    squircle_ify(prs, only_roundrect=False)
    assert _count(master_tree, PRST) == before


# ------------------------------------------------------------ behaviour ---


def test_conversion_is_idempotent():
    prs, slide = _blank()
    _add_roundrect(slide)
    assert squircle_ify(prs) == 1
    assert squircle_ify(prs) == 0  # already custGeom, nothing left to match


def test_geometry_lands_in_schema_order_inside_sppr():
    prs, slide = _blank()
    sp = _add_roundrect(slide)
    squircle_ify(prs)
    kids = [etree.QName(c).localname for c in sp._element.spPr]
    assert kids.index("custGeom") == kids.index("xfrm") + 1


def test_converts_a_picture_cropped_to_a_rounded_rectangle():
    """A <p:pic> carries geometry in its own spPr; it clips the image."""
    prs, slide = _blank()
    sp = _add_roundrect(slide)

    pic = etree.SubElement(slide.shapes._spTree, p("pic"))
    pic_sp_pr = etree.SubElement(pic, p("spPr"))
    pic_sp_pr.append(copy.deepcopy(sp._element.spPr.find(PRST)))

    assert squircle_ify(prs) == 2
    assert pic_sp_pr.find(CUST) is not None


def test_single_slide_scope_still_works():
    prs, slide = _blank()
    _add_roundrect(slide)
    assert squircle_ify(slide) == 1
