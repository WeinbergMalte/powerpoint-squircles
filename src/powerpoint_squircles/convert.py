"""Apply squircle geometry to python-pptx shapes and whole decks."""

from __future__ import annotations

from lxml import etree

from .geometry import DEFAULT_ADJ, KINDS, MAX_ADJ, NS, PRESET_DEFAULTS, custgeom

_PRST = f"{{{NS}}}prstGeom"
_CUST = f"{{{NS}}}custGeom"
_XFRM = f"{{{NS}}}xfrm"
_AVLST_GD = f"{{{NS}}}avLst/{{{NS}}}gd"

#: The squircle that replaces each preset: the same corners stay hard. The
#: flowchart box is a rounded rectangle with a fixed radius of a sixth of the
#: shorter side, which is roundRect's default.
_COUNTERPART = {**{k: k for k in KINDS}, "flowChartAlternateProcess": "roundRect"}

#: Preset geometries this package knows how to reproduce as a squircle.
ROUNDED = frozenset(_COUNTERPART)
ROUNDED_AND_RECT = ROUNDED | {"rect"}


def _adjs_of(prst) -> list[int]:
    """A preset's own adjustments, clamped; its defaults where absent.

    ``rect`` has no adjustment; it gets ours.
    """
    preset = prst.get("prst")
    if preset not in _COUNTERPART:
        return [DEFAULT_ADJ]
    values = list(PRESET_DEFAULTS[_COUNTERPART[preset]])
    names = ["adj"] if len(values) == 1 else ["adj1", "adj2"]
    for gd in prst.findall(_AVLST_GD):
        try:
            values[names.index(gd.get("name"))] = max(
                0, min(int(gd.get("fmla", "").split()[-1]), MAX_ADJ)
            )
        except (IndexError, ValueError):
            continue
    return values


def _with_corner(kind: str, own: list[int], adj: int) -> list[int]:
    """Apply one corner size to a shape without rounding its hard corners.

    In the presets that mix corners, 0 is how a corner says it is hard. A snip
    is not a rounded corner, so it keeps its size too.
    """
    if kind == "roundRect":
        return [adj]
    rounded = own[:1] if kind == "snipRoundRect" else own
    return [adj if v else 0 for v in rounded] + own[len(rounded) :]


def _swap_prstgeom(prst, geometry: str):
    """Replace an ``<a:prstGeom>`` with the squircle ``<a:custGeom>``, in place.

    Replacing rather than remove-then-insert keeps the new element at exactly
    the position the old one held, which is what guarantees DrawingML's
    required child order inside ``spPr`` without having to reason about it.
    """
    prst.getparent().replace(prst, etree.fromstring(geometry))


def set_squircle(shape, adj: int = DEFAULT_ADJ, kind: str | None = None, adj2: int | None = None):
    """Replace a python-pptx autoshape's geometry with the squircle (in place).

    Without ``kind``, a shape that has hard corners among its rounded ones keeps
    them, along with its own second corner size; anything else gets four rounded
    corners. ``adj``, ``kind`` and ``adj2`` are those of :func:`custgeom`.
    """
    spPr = shape._element.spPr
    prst = spPr.find(_PRST)
    if kind is None:
        kind = "roundRect" if prst is None else _COUNTERPART.get(prst.get("prst"), "roundRect")
        if adj2 is None and len(PRESET_DEFAULTS[kind]) == 2:
            adj2 = _adjs_of(prst)[1]
    geometry = custgeom(adj, kind, adj2)
    if prst is not None:
        _swap_prstgeom(prst, geometry)
        return shape

    old = spPr.find(_CUST)
    if old is not None:
        spPr.remove(old)
    cg = etree.fromstring(geometry)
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
        kind = _COUNTERPART.get(prst.get("prst"), "roundRect")
        adjs = _adjs_of(prst)
        if adj is not None:
            adjs = _with_corner(kind, adjs, adj)
        _swap_prstgeom(prst, custgeom(adjs[0], kind, *adjs[1:]))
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
    wanted = ROUNDED if only_roundrect else ROUNDED_AND_RECT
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
        True (default) converts the rounded presets: ``roundRect``, its
        flowchart twin, and the ones that mix rounded with hard or snipped
        corners, each to the squircle with the same corners. Every shape keeps
        its own corner sizes unless ``adj`` overrides them; hard corners stay
        hard either way. False also converts plain rectangles (``rect``), using
        ``adj`` or the default corner size.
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
    wanted = ROUNDED if only_roundrect else ROUNDED_AND_RECT
    return {
        scope: sum(_count_tree(t, wanted) for t in trees)
        for scope, trees in _sp_trees(prs_or_slide, layouts=True, masters=True)
    }
