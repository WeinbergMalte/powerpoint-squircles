"""Apply squircle geometry to python-pptx shapes and whole decks."""

from __future__ import annotations

from lxml import etree

from .geometry import (
    DEFAULT_ADJ,
    KINDS,
    LOOKALIKE,
    MAX_ADJ,
    NS,
    PRESET_DEFAULTS,
    custgeom,
    lookalike,
)

_PRST = f"{{{NS}}}prstGeom"
_CUST = f"{{{NS}}}custGeom"
_XFRM = f"{{{NS}}}xfrm"
_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
_AVLST_GD = f"{{{NS}}}avLst/{{{NS}}}gd"

#: The squircle that replaces each preset: the same corners stay hard. The
#: flowchart box is a rounded rectangle with a fixed radius of a sixth of the
#: shorter side, which is roundRect's default.
_COUNTERPART = {**{k: k for k in KINDS}, "flowChartAlternateProcess": "roundRect"}

#: Preset geometries this package knows how to reproduce as a squircle.
ROUNDED = frozenset(_COUNTERPART)
ROUNDED_AND_RECT = ROUNDED | {"rect"}

#: From this corner size on, a shape is a pill (or a circle, if it is square).
#: The roundest squircle looks like a 28% corner, so converting one would turn
#: it into a box. Such shapes are left alone unless a corner size is asked for.
PILL = 45000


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


def _rounded(kind: str, sizes: list[int]) -> list[int]:
    """The sizes that belong to rounded corners; a snip is not one."""
    return sizes[:1] if kind == "snipRoundRect" else sizes


def _with_corner(kind: str, own: list[int], adj: int) -> list[int]:
    """Apply one corner size to a shape without rounding its hard corners.

    In the presets that mix corners, 0 is how a corner says it is hard. A snip
    is not a rounded corner, so it keeps its size too.
    """
    if kind == "roundRect":
        return [adj]
    rounded = _rounded(kind, own)
    return [adj if v else 0 for v in rounded] + own[len(rounded) :]


def _path_points(geometry) -> list[tuple[str, str]]:
    """The outline as guide names, which say which corners are rounded."""
    return [(p.get("x"), p.get("y")) for p in geometry.iterfind(f"{{{NS}}}pathLst//{{{NS}}}pt")]


def _kind_and_second_size(spPr) -> tuple[str, int | None]:
    """What a shape is already: its kind, and its second corner size as a squircle's."""
    prst = spPr.find(_PRST)
    if prst is not None:
        kind = _COUNTERPART.get(prst.get("prst"), "roundRect")
        if len(PRESET_DEFAULTS[kind]) == 1:
            return kind, None
        second = _adjs_of(prst)[1]
        if kind != "snipRoundRect":
            second = min(round(second / LOOKALIKE), MAX_ADJ)
        return kind, second

    cust = spPr.find(_CUST)
    if cust is not None:
        points = _path_points(cust)
        for kind in KINDS:
            if points == _path_points(etree.fromstring(custgeom(kind=kind))):
                sizes = [int(gd.get("fmla").split()[-1]) for gd in cust.iterfind(_AVLST_GD)]
                return kind, sizes[1] if len(sizes) == 2 else None
    return "roundRect", None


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
    them, along with its own second corner size, whether it is still a preset or
    already a squircle; anything else gets four rounded corners. ``adj``,
    ``kind`` and ``adj2`` are those of :func:`custgeom`.
    """
    spPr = shape._element.spPr
    prst = spPr.find(_PRST)
    if kind is None:
        kind, second = _kind_and_second_size(spPr)
        adj2 = second if adj2 is None else adj2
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


def _is_drawn_rect(prst) -> bool:
    """Whether a ``rect`` preset is a rectangle someone drew.

    Text boxes, placeholders and pictures have the same preset. Nobody thinks of
    those as rectangles, and rounding them moves their text or crops the image.
    """
    sp = prst.getparent().getparent()
    return (
        sp.tag == f"{_P}sp"
        and sp.find(f"{_P}nvSpPr/{_P}cNvSpPr[@txBox='1']") is None
        and sp.find(f"{_P}nvSpPr/{_P}cNvSpPr[@txBox='true']") is None
        and sp.find(f"{_P}nvSpPr/{_P}nvPr/{_P}ph") is None
    )


def _is_pill(prst) -> bool:
    """Whether a corner is too round for any squircle to look like it."""
    kind = _COUNTERPART.get(prst.get("prst"))
    return kind is not None and max(_rounded(kind, _adjs_of(prst))) >= PILL


def _candidates(sp_tree, wanted: frozenset, adj: int | None) -> list:
    """Every preset shape anywhere under ``sp_tree`` that would be converted.

    Uses ``iter()`` rather than python-pptx's shape collections, which do not
    descend into ``<p:grpSp>`` -- grouped shapes were previously skipped
    silently. This also picks up pictures whose ``spPr`` carries a rounded
    preset, i.e. images cropped to a rounded rectangle.
    """
    return [
        prst
        for prst in sp_tree.iter(_PRST)
        if prst.get("prst") in wanted
        and (prst.get("prst") != "rect" or _is_drawn_rect(prst))
        and (adj is not None or not _is_pill(prst))
    ]


def _convert_tree(sp_tree, wanted: frozenset, adj: int | None) -> int:
    """Convert the candidates under ``sp_tree``; -> how many there were."""
    found = _candidates(sp_tree, wanted, adj)
    for prst in found:
        kind = _COUNTERPART.get(prst.get("prst"), "roundRect")
        own = _adjs_of(prst)
        if adj is not None:
            first, *second = _with_corner(kind, own, adj)
            geometry = custgeom(first, kind, *second)
        elif prst.get("prst") == "rect":
            geometry = custgeom(DEFAULT_ADJ)
        else:
            geometry = lookalike(kind, own)
        _swap_prstgeom(prst, geometry)
    return len(found)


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
        corners, each to the squircle with the same corners. False also converts
        plain rectangles, but not text boxes, placeholders or pictures.
    adj:
        One corner size for every shape; hard corners stay hard. Without it, a
        rounded shape gets the corner size that looks as round as its own, pills
        are left alone because no squircle looks like one, and plain rectangles
        get the default size.
    layouts / masters:
        Also convert shapes on slide layouts and slide masters. Both default to
        False: a master's placeholder frames are usually plain ``rect``, and
        rewriting them under ``only_roundrect=False`` would mangle the
        template. Use :func:`count_candidates` to find out what is there first.

    Grouped shapes are always included, at any nesting depth.

    Returns the number of shapes converted.
    """
    return sum(squircle_ify_report(prs_or_slide, only_roundrect, adj, layouts, masters).values())


def count_candidates(
    prs_or_slide, only_roundrect: bool = True, adj: int | None = None
) -> dict[str, int]:
    """Count what :func:`squircle_ify` would convert, per scope, changing nothing.

    Lets a caller tell the difference between "this deck has no rounded
    rectangles" and "they are all in the layouts", which is the common case in
    corporate templates and previously looked identical from the outside.
    """
    wanted = ROUNDED if only_roundrect else ROUNDED_AND_RECT
    return {
        scope: sum(len(_candidates(t, wanted, adj)) for t in trees)
        for scope, trees in _sp_trees(prs_or_slide, layouts=True, masters=True)
    }
