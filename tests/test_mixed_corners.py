"""The squircles that keep some corners hard, and the converter's choice of them.

Each kind stands in for one PowerPoint preset. Converting a shape must change
the curve of its rounded corners and nothing else, so these tests evaluate the
guide formulas the way PowerPoint does and compare the results with the
preset's published definition (ECMA-376, presetShapeDefinitions.xml).
"""

from __future__ import annotations

import math

import pytest
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches

from powerpoint_squircles import KINDS, custgeom, set_squircle, squircle_ify
from powerpoint_squircles.cli import main
from powerpoint_squircles.geometry import LOOKALIKE, NS, PRESET_DEFAULTS, lookalike

A = f"{{{NS}}}"
INSET = 0.29289

SHAPES = {
    "roundRect": MSO_SHAPE.ROUNDED_RECTANGLE,
    "round1Rect": MSO_SHAPE.ROUND_1_RECTANGLE,
    "round2SameRect": MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
    "round2DiagRect": MSO_SHAPE.ROUND_2_DIAG_RECTANGLE,
    "snipRoundRect": MSO_SHAPE.SNIP_ROUND_RECTANGLE,
}
MIXED = [k for k in KINDS if k != "roundRect"]
TWO_SIZES = [k for k in MIXED if k != "round1Rect"]


# ------------------------------------------------- a small guide evaluator ---


def _guides(root, w, h):
    env = {"l": 0, "t": 0, "r": w, "b": h, "hc": w / 2, "vc": h / 2, "ss": min(w, h)}
    ops = {
        "val": lambda x: x,
        "pin": lambda lo, x, hi: max(lo, min(x, hi)),
        "*/": lambda x, y, z: x * y / z,
        "+-": lambda x, y, z: x + y - z,
        "+/": lambda x, y, z: (x + y) / z,
        "?:": lambda x, y, z: y if x > 0 else z,
    }
    for gd in [*root.find(f"{A}avLst"), *root.find(f"{A}gdLst")]:
        assert gd.get("name") not in env, f"guide {gd.get('name')} is defined twice"
        op, *args = gd.get("fmla").split()
        env[gd.get("name")] = ops[op](*(env[a] if a in env else float(a) for a in args))
    return env


def _points(root, env):
    """-> [(command, [(x, y), ...]), ...]"""
    return [
        (etree.QName(cmd).localname, [(env[p.get("x")], env[p.get("y")]) for p in cmd])
        for cmd in root.find(f"{A}pathLst/{A}path")
    ]


def _expected(kind, w, h, r1, r2):
    """Corner sizes (tl, tr, br, bl), text box and handles of the preset itself."""
    i1, i2, i = r1 * INSET, r2 * INSET, max(r1, r2) * INSET
    return {
        "roundRect": ((r1, r1, r1, r1), (i1, i1, w - i1, h - i1), [(r1, 0)]),
        "round1Rect": ((0, r1, 0, 0), (0, 0, w - i1, h), [(w - r1, 0)]),
        "round2SameRect": ((r1, r1, r2, r2), (i, i1, w - i, h - i2), [(w - r1, 0), (r2, h)]),
        "round2DiagRect": ((r1, r2, r1, r2), (i, i, w - i, h - i), [(r1, 0), (w - r2, 0)]),
        "snipRoundRect": ((r1, r2, 0, 0), (i1, i1, w - r2 / 2, h), [(r1, 0), (w - r2, 0)]),
    }[kind]


@pytest.mark.parametrize("size", [(300, 200), (200, 300), (250, 250)])
@pytest.mark.parametrize("adjs", [(16667, 0), (40000, 10000), (0, 30000), (50000, 50000)])
@pytest.mark.parametrize("kind", KINDS)
def test_only_the_curve_differs_from_the_preset(kind, adjs, size):
    w, h = size
    a1, a2 = adjs
    root = etree.fromstring(custgeom(a1, kind, a2 if kind in TWO_SIZES else None))
    env = _guides(root, w, h)
    r1, r2 = (min(w, h) * a / 100000 for a in adjs)
    corners, text, handles = _expected(kind, w, h, r1, r2)

    box = root.find(f"{A}rect")
    assert [env[box.get(k)] for k in "ltrb"] == pytest.approx(text)
    pos = [(env[p.get("x")], env[p.get("y")]) for p in root.iterfind(f".//{A}ahXY/{A}pos")]
    assert [c for p in pos for c in p] == pytest.approx([c for p in handles for c in p])

    # every corner starts and ends on the edges, at the preset's own distance
    ends = [pts[-1] for _, pts in _points(root, env) if pts]
    tl, tr, br, bl = corners
    for want in [
        (tl, 0), (w - tr, 0), (w, tr), (w, h - br), (w - br, h), (bl, h), (0, h - bl), (0, tl),
    ]:  # fmt: skip
        assert any(math.dist(want, e) < 1e-6 for e in ends), f"no vertex at {want}"

    xs, ys = zip(*(p for _, pts in _points(root, env) for p in pts))
    assert min(xs) >= 0 and max(xs) <= w and min(ys) >= 0 and max(ys) <= h


@pytest.mark.parametrize(
    ("kind", "curves"),
    [("round1Rect", 2), ("round2SameRect", 8), ("round2DiagRect", 8), ("snipRoundRect", 2)],
)
def test_fixed_hard_corners_have_no_curve_at_all(kind, curves):
    root = etree.fromstring(custgeom(40000, kind))
    assert len(root.findall(f".//{A}cubicBezTo")) == curves


def test_every_rounded_corner_is_the_same_curve():
    """A mixed shape's corner is the squircle's own corner, control points included."""

    def curves(kind, adj2=None):
        root = etree.fromstring(custgeom(40000, kind, adj2))
        pts = _points(root, _guides(root, 300, 200))
        return {str(p) for name, p in pts if name == "cubicBezTo"}

    full = curves("roundRect")
    assert len(full) == 8
    assert curves("round1Rect") < full
    assert curves("snipRoundRect") < full
    assert curves("round2SameRect", 40000) == full
    assert curves("round2DiagRect", 40000) == full


def test_custgeom_rejects_nonsense():
    with pytest.raises(ValueError, match="unknown kind"):
        custgeom(40000, "hexagon")
    with pytest.raises(ValueError, match="only one corner size"):
        custgeom(40000, "round1Rect", 10000)


# --------------------------------------------------------------- converter ---


def _slide():
    prs = Presentation()
    return prs, prs.slides.add_slide(prs.slide_layouts[6])


def _add(slide, kind, *adjs):
    box = (Inches(1), Inches(1), Inches(3), Inches(2))
    sp = slide.shapes.add_shape(SHAPES[kind], *box)
    for i, a in enumerate(adjs):
        sp.adjustments[i] = a
    return sp


def _geometry(sp):
    cg = sp._element.spPr.find(f"{A}custGeom")
    assert cg is not None, "not converted"
    return etree.tostring(cg, method="c14n", exclusive=True)


def _same(xml):
    return etree.tostring(etree.fromstring(xml), method="c14n", exclusive=True)


@pytest.mark.parametrize("kind", TWO_SIZES)
def test_each_preset_becomes_its_own_counterpart(kind):
    prs, slide = _slide()
    sp = _add(slide, kind, 0.3, 0.1)
    assert squircle_ify(prs) == 1
    assert _geometry(sp) == _same(lookalike(kind, [30000, 10000]))


@pytest.mark.parametrize("kind", KINDS)
def test_an_untouched_shape_keeps_its_presets_default_sizes(kind):
    prs, slide = _slide()
    sp = _add(slide, kind)
    av = sp._element.spPr.find(f"{A}prstGeom/{A}avLst")
    for gd in list(av):
        av.remove(gd)
    squircle_ify(prs)
    assert _geometry(sp) == _same(lookalike(kind, list(PRESET_DEFAULTS[kind])))


def test_a_flipped_and_rotated_shape_keeps_its_transform():
    prs, slide = _slide()
    sp = _add(slide, "round1Rect", 0.3)
    sp.rotation = 90
    sp._element.spPr.xfrm.set("flipH", "1")
    before = etree.tostring(sp._element.spPr.xfrm)
    squircle_ify(prs)
    assert etree.tostring(sp._element.spPr.xfrm) == before
    assert _geometry(sp) == _same(lookalike("round1Rect", [30000]))


def test_one_size_for_all_leaves_hard_corners_and_snips_alone():
    prs, slide = _slide()
    bottom = _add(slide, "round2SameRect", 0, 0.2)
    snip = _add(slide, "snipRoundRect", 0.1, 0.15)
    squircle_ify(prs, adj=42000)
    assert _geometry(bottom) == _same(custgeom(0, "round2SameRect", 42000))
    assert _geometry(snip) == _same(custgeom(42000, "snipRoundRect", 15000))


def test_the_flowchart_box_becomes_a_squircle_of_the_same_size():
    prs, slide = _slide()
    sp = slide.shapes.add_shape(
        MSO_SHAPE.FLOWCHART_ALTERNATE_PROCESS, Inches(1), Inches(1), Inches(3), Inches(2)
    )
    assert squircle_ify(prs) == 1
    assert _geometry(sp) == _same(lookalike("roundRect", [16667]))


def test_set_squircle_follows_the_shape_unless_told_otherwise():
    _, slide = _slide()
    kept = set_squircle(_add(slide, "round2SameRect", 0.1, 0.2), 42000)
    assert _geometry(kept) == _same(custgeom(42000, "round2SameRect", 35714))
    told = set_squircle(_add(slide, "round2SameRect", 0.1, 0.2), 42000, "roundRect")
    assert _geometry(told) == _same(custgeom(42000))


@pytest.mark.parametrize("kind", MIXED)
def test_set_squircle_keeps_the_hard_corners_of_a_squircle(kind):
    """A second call used to round every corner."""
    _, slide = _slide()
    sp = set_squircle(_add(slide, kind), 40000, kind, 12000 if kind in TWO_SIZES else None)
    set_squircle(sp, 30000)
    assert _geometry(sp) == _same(custgeom(30000, kind, 12000 if kind in TWO_SIZES else None))


@pytest.mark.parametrize("size", [(300, 200), (200, 300)])
@pytest.mark.parametrize("sizes", [(16667, 0), (10000, 25000), (44000, 30000), (30000, 44000)])
@pytest.mark.parametrize("kind", KINDS)
def test_conversion_leaves_the_text_box_where_it_was(kind, sizes, size):
    """Also where the corner would have to exceed 50% to look the same."""
    w, h = size
    sizes = list(sizes[: len(PRESET_DEFAULTS[kind])])
    root = etree.fromstring(lookalike(kind, sizes))
    env = _guides(root, w, h)
    r1, r2 = (min(w, h) * a / 100000 for a in (sizes * 2)[:2])
    box = root.find(f"{A}rect")
    want = _expected(kind, w, h, r1, r2)[1]
    assert [env[box.get(k)] for k in "ltrb"] == pytest.approx(want, abs=0.01)
    assert env["R"] == pytest.approx(min(r1 / LOOKALIKE, min(w, h) / 2), abs=0.01)
    if kind == "snipRoundRect":
        assert env["RB"] == pytest.approx(r2)


# order of each preset's connection sites; a connector stores only the index
CLOCKWISE_FROM_RIGHT = [("r", "vc"), ("hc", "b"), ("l", "vc"), ("hc", "t")]
FROM_TOP = [("hc", "t"), ("l", "vc"), ("hc", "b"), ("r", "vc")]


@pytest.mark.parametrize("kind", KINDS)
def test_connection_sites_match_the_presets_order(kind):
    """0.1.0 shipped no sites, so a converted box had nothing to glue to."""
    sites = etree.fromstring(custgeom(40000, kind)).findall(f"{A}cxnLst/{A}cxn/{A}pos")
    want = CLOCKWISE_FROM_RIGHT if kind in TWO_SIZES else FROM_TOP
    assert [(p.get("x"), p.get("y")) for p in sites] == want


def test_cli_converts_a_deck_with_connectors(tmp_path, capsys):
    prs, slide = _slide()
    boxes = [_add(slide, k) for k in KINDS]
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 1, 1)
    line.begin_connect(boxes[0], 3)
    line.end_connect(boxes[1], 1)
    prs.save(str(tmp_path / "in.pptx"))

    assert main([str(tmp_path / "in.pptx")]) == 0
    assert "converted 5 shape(s)" in capsys.readouterr().out
    out = Presentation(str(tmp_path / "in_squircle.pptx")).slides[0].shapes
    glue = [e.get("idx") for e in out[5]._element.iter(f"{A}stCxn", f"{A}endCxn")]
    assert glue == ["3", "1"]
