"""Apply squircle geometry to python-pptx shapes and whole decks."""

from __future__ import annotations

from lxml import etree

from .geometry import DEFAULT_ADJ, MAX_ADJ, NS, custgeom

_PRST = f"{{{NS}}}prstGeom"
_CUST = f"{{{NS}}}custGeom"
_XFRM = f"{{{NS}}}xfrm"
_AVLST_GD = f"{{{NS}}}avLst/{{{NS}}}gd"

#: Preset geometries this package knows how to reproduce as a squircle.
ROUNDRECT_ONLY = frozenset({"roundRect"})
ROUNDRECT_AND_RECT = frozenset({"roundRect", "rect"})

#: What PowerPoint draws when a preset's ``avLst`` is empty, which is how it
#: saves an untouched shape. ``rect`` has no adjustment; it gets ours.
_PRESET_DEFAULT_ADJ = {"roundRect": 16667}


def _adj_of(prst) -> int:
    """Read a preset's own corner adjustment, clamped; the preset's default when absent."""
    default = _PRESET_DEFAULT_ADJ.get(prst.get("prst"), DEFAULT_ADJ)
    gd = prst.find(_AVLST_GD)
    if gd is None:
        return default
    try:
        return max(0, min(int(gd.get("fmla", "").split()[-1]), MAX_ADJ))
    except (AttributeError, IndexError, ValueError):
        return default


def _swap_prstgeom(prst, adj: int):
    """Replace an ``<a:prstGeom>`` with the squircle ``<a:custGeom>``, in place.

    Replacing rather than remove-then-insert keeps the new element at exactly
    the position the old one held, which is what guarantees DrawingML's
    required child order inside ``spPr`` without having to reason about it.
    """
    prst.getparent().replace(prst, etree.fromstring(custgeom(adj)))


def set_squircle(shape, adj: int = DEFAULT_ADJ):
    """Replace a python-pptx autoshape's geometry with the squircle (in place)."""
    spPr = shape._element.spPr
    prst = spPr.find(_PRST)
    if prst is not None:
        _swap_prstgeom(prst, adj)
        return shape

    old = spPr.find(_CUST)
    if old is not None:
        spPr.remove(old)
    cg = etree.fromstring(custgeom(adj))
    xfrm = spPr.find(_XFRM)
    if xfrm is not None:
        xfrm.addnext(cg)  # geometry belongs right after the transform
    else:
        spPr.insert(0, cg)
    return shape


def _convert_tree(sp_tree, wanted: frozenset, adj: int | None) -> int:
    """Convert every matching preset shape anywhere under ``sp_tree``.

    Uses ``iter()`` rather than python-pptx's shape collections, which do not
    descend into ``<p:grpSp>`` -- grouped shapes were previously skipped
    silently. This also picks up pictures whose ``spPr`` carries a preset
    geometry, i.e. images cropped to a rounded rectangle.
    """
    n = 0
    for prst in list(sp_tree.iter(_PRST)):  # snapshot: we mutate while walking
        if prst.get("prst") not in wanted:
            continue
        _swap_prstgeom(prst, adj if adj is not None else _adj_of(prst))
        n += 1
    return n


def _count_tree(sp_tree, wanted: frozenset) -> int:
    return sum(1 for p in sp_tree.iter(_PRST) if p.get("prst") in wanted)


def _sp_trees(prs_or_slide, layouts: bool, masters: bool):
    """-> list of (scope_name, [spTree, ...]) for the requested scopes."""
    from pptx.presentation import Presentation as _Presentation

    if not isinstance(prs_or_slide, _Presentation):
        return [("slides", [prs_or_slide.shapes._spTree])]

    prs = prs_or_slide
    out = [("slides", [s.shapes._spTree for s in prs.slides])]
    if layouts:
        out.append(
            (
                "layouts",
                [lay.shapes._spTree for m in prs.slide_masters for lay in m.slide_layouts],
            )
        )
    if masters:
        out.append(("masters", [m.shapes._spTree for m in prs.slide_masters]))
    return out


def squircle_ify_report(
    prs_or_slide,
    only_roundrect: bool = True,
    adj: int | None = None,
    layouts: bool = False,
    masters: bool = False,
) -> dict[str, int]:
    """Convert shapes and return a per-scope breakdown of how many changed.

    Keys are ``"slides"`` and, when requested, ``"layouts"`` / ``"masters"``.
    """
    wanted = ROUNDRECT_ONLY if only_roundrect else ROUNDRECT_AND_RECT
    return {
        scope: sum(_convert_tree(t, wanted, adj) for t in trees)
        for scope, trees in _sp_trees(prs_or_slide, layouts, masters)
    }


def squircle_ify(
    prs_or_slide,
    only_roundrect: bool = True,
    adj: int | None = None,
    layouts: bool = False,
    masters: bool = False,
) -> int:
    """Convert shapes in a Presentation or a single slide to squircles.

    only_roundrect:
        True (default) converts just ``roundRect`` autoshapes, preserving each
        shape's own corner-adjustment value unless ``adj`` overrides it.
        False also converts plain rectangles (``rect``), using ``adj`` or the
        default corner size.
    layouts / masters:
        Also convert shapes on slide layouts and slide masters. Both default to
        False: a master's placeholder frames are usually plain ``rect``, and
        rewriting them under ``only_roundrect=False`` would mangle the
        template. Use :func:`count_candidates` to find out what is there first.

    Grouped shapes are always included, at any nesting depth.

    Returns the number of shapes converted.
    """
    return sum(squircle_ify_report(prs_or_slide, only_roundrect, adj, layouts, masters).values())


def count_candidates(prs_or_slide, only_roundrect: bool = True) -> dict[str, int]:
    """Count convertible shapes per scope without changing anything.

    Lets a caller tell the difference between "this deck has no rounded
    rectangles" and "they are all in the layouts", which is the common case in
    corporate templates and previously looked identical from the outside.
    """
    wanted = ROUNDRECT_ONLY if only_roundrect else ROUNDRECT_AND_RECT
    return {
        scope: sum(_count_tree(t, wanted) for t in trees)
        for scope, trees in _sp_trees(prs_or_slide, layouts=True, masters=True)
    }
