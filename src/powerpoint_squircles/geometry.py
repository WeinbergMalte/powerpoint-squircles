"""Core squircle geometry for PowerPoint DrawingML.

Each corner is two cubic Beziers fit to a true n=4 superellipse
(|x|^4 + |y|^4 = 1), joining the straight edges at ZERO curvature (G2) --
unlike PowerPoint's roundRect, whose circular arcs join with a curvature
jump (G1). Corner size is expressed through guide formulas relative to
``ss`` (the shorter side), so the shape stays squircular under
non-uniform resize and carries a draggable adjustment handle.

Fit quality: max deviation from the analytic superellipse is 0.00085*R.
"""

from __future__ import annotations

NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

# Bezier control offsets as fractions of the corner radius R (x100000),
# least-squares fit to the n=4 superellipse with zero-curvature edge joins.
_A1, _A2, _AM = 43593, 68179, 84090

# Text-rect inset, same units. This is roundRect's own constant, 1-cos(pi/4):
# matching it exactly means converting a rounded rectangle never reflows the
# text inside it. It also sits clear of the curve, since the squircle's 45 deg
# point is nearer the corner (0.15910*R) than the circle's.
_ATR = 29289

#: A circle of radius 0.56*R is the one closest to a squircle corner of size R,
#: so this is the ratio at which the two look equally round.
LOOKALIKE = 0.56

DEFAULT_ADJ = 40000  # corner size: 1/1000 % of the shorter side (40%)
MAX_ADJ = 50000

# Corner treatments, clockwise from top left: "1" and "2" are rounded by the
# first and second adjustment, "h" is a hard corner, "s" is snipped by the
# second. Each kind is named after the PowerPoint preset it stands in for and
# keeps that preset's adjustments, handles, text box and connection sites.
_CORNERS = {
    "roundRect": "1111",
    "round1Rect": "h1hh",
    "round2SameRect": "1122",
    "round2DiagRect": "1212",
    "snipRoundRect": "1shh",
}

#: The squircle counterparts, by the name of the preset each one replaces.
KINDS = tuple(_CORNERS)

#: What PowerPoint draws when a preset's ``avLst`` is empty, which is how it
#: saves an untouched shape.
PRESET_DEFAULTS = {
    "roundRect": (16667,),
    "round1Rect": (16667,),
    "round2SameRect": (16667, 0),
    "round2DiagRect": (16667, 0),
    "snipRoundRect": (16667, 16667),
}

# Where each adjustment's yellow handle sits.
_HANDLES = {
    "roundRect": (("R", "t"),),
    "round1Rect": (("xR", "t"),),
    "round2SameRect": (("xR", "t"), ("RB", "b")),
    "round2DiagRect": (("R", "t"), ("xRB", "t")),
    "snipRoundRect": (("R", "t"), ("xRB", "t")),
}

# Text box: the guides that follow ``il`` (the first radius's inset), then the
# box as (l, t, r, b). The boxes are the presets' own.
# ``ilB`` is the second radius's inset.
_WIDER = [("d", "+- il 0 ilB"), ("ix", "?: d il ilB")]
_TEXT = {
    "roundRect": ([("ir", "+- r 0 il"), ("ib", "+- b 0 il")], ("il", "il", "ir", "ib")),
    "round1Rect": ([("ir", "+- r 0 il")], ("l", "t", "ir", "b")),
    "round2SameRect": (
        [*_WIDER, ("ir", "+- r 0 ix"), ("ib", "+- b 0 ilB")],
        ("ix", "il", "ir", "ib"),
    ),
    "round2DiagRect": (
        [*_WIDER, ("ir", "+- r 0 ix"), ("ib", "+- b 0 ix")],
        ("ix", "ix", "ir", "ib"),
    ),
    "snipRoundRect": ([("ir", "+/ xRB r 2")], ("il", "il", "ir", "b")),
}

# Connection sites (angle, x, y). A connector stores the *index* of the site it
# is glued to, and the presets do not all count in the same direction.
_SITES = (("3cd4", "hc", "t"), ("cd2", "l", "vc"), ("cd4", "hc", "b"), ("0", "r", "vc"))


def _pt(x: str, y: str) -> str:
    return f'<a:pt x="{x}" y="{y}"/>'


def _line(x: str, y: str) -> str:
    return f"<a:lnTo>{_pt(x, y)}</a:lnTo>"


def _cubic(*pts: tuple[str, str]) -> str:
    return f"<a:cubicBezTo>{''.join(_pt(*p) for p in pts)}</a:cubicBezTo>"


def _radius_guides(adj: str, s: str) -> list[tuple[str, str]]:
    """Every coordinate one corner radius needs; ``s`` suffixes the names."""
    return [
        (f"a{s}", f"pin 0 {adj} {MAX_ADJ}"),
        (f"R{s}", f"*/ ss a{s} 100000"),
        (f"c1{s}", f"*/ R{s} {_A1} 100000"),
        (f"c2{s}", f"*/ R{s} {_A2} 100000"),
        (f"cM{s}", f"*/ R{s} {_AM} 100000"),
        (f"xR{s}", f"+- r 0 R{s}"),
        *((f"xR{c}{s}", f"+- xR{s} {c}{s} 0") for c in ("c1", "c2", "cM")),
        *((f"xL{c}{s}", f"+- R{s} 0 {c}{s}") for c in ("c1", "c2", "cM")),
        *((f"yT{c}{s}", f"+- R{s} 0 {c}{s}") for c in ("c1", "c2", "cM")),
        (f"yB{s}", f"+- b 0 R{s}"),
        *((f"yB{c}{s}", f"+- yB{s} {c}{s} 0") for c in ("c1", "c2", "cM")),
    ]


def _path(corners: str) -> str:
    """The outline, clockwise, starting where the top left corner ends."""
    tl, tr, br, bl = ({"1": "", "2": "B", "s": "B"}.get(c) for c in corners)
    P = [f"<a:moveTo>{_pt('l' if tl is None else f'R{tl}', 't')}</a:moveTo>"]

    if tr is None:
        P.append(_line("r", "t"))
    elif corners[1] == "s":
        P += [_line(f"xR{tr}", "t"), _line("r", f"R{tr}")]
    else:
        P += [
            _line(f"xR{tr}", "t"),
            _cubic((f"xRc1{tr}", "t"), (f"xRc2{tr}", "t"), (f"xRcM{tr}", f"yTcM{tr}")),
            _cubic(("r", f"yTc2{tr}"), ("r", f"yTc1{tr}"), ("r", f"R{tr}")),
        ]

    if br is None:
        P.append(_line("r", "b"))
    else:
        P += [
            _line("r", f"yB{br}"),
            _cubic(("r", f"yBc1{br}"), ("r", f"yBc2{br}"), (f"xRcM{br}", f"yBcM{br}")),
            _cubic((f"xRc2{br}", "b"), (f"xRc1{br}", "b"), (f"xR{br}", "b")),
        ]

    if bl is None:
        P.append(_line("l", "b"))
    else:
        P += [
            _line(f"R{bl}", "b"),
            _cubic((f"xLc1{bl}", "b"), (f"xLc2{bl}", "b"), (f"xLcM{bl}", f"yBcM{bl}")),
            _cubic(("l", f"yBc2{bl}"), ("l", f"yBc1{bl}"), ("l", f"yB{bl}")),
        ]

    if tl is not None:  # a hard top left corner is the starting point: just close
        P += [
            _line("l", f"R{tl}"),
            _cubic(("l", f"yTc1{tl}"), ("l", f"yTc2{tl}"), (f"xLcM{tl}", f"yTcM{tl}")),
            _cubic((f"xLc2{tl}", "t"), (f"xLc1{tl}", "t"), (f"R{tl}", "t")),
        ]
    return "".join(P) + "<a:close/>"


def custgeom(adj: int = DEFAULT_ADJ, kind: str = "roundRect", adj2: int | None = None) -> str:
    """Return the ``<a:custGeom>`` XML for a squircle.

    Parameters
    ----------
    adj:
        Corner size as 1/1000 of a percent of the shorter side, in
        ``0..50000`` (PowerPoint's own adjustment-value convention;
        ``40000`` = corners spanning 40% of the short side).
    kind:
        Which corners are rounded, by the name of the PowerPoint preset the
        shape stands in for; one of :data:`KINDS`.
    adj2:
        The second corner size, for the presets that have one: the bottom
        corners of ``round2SameRect``, the other diagonal of
        ``round2DiagRect``, the snip of ``snipRoundRect``. Defaults to the
        preset's own default (0, 0 and 16667).
    """
    if kind not in _CORNERS:
        raise ValueError(f"unknown kind {kind!r}; expected one of {', '.join(KINDS)}")
    defaults = PRESET_DEFAULTS[kind]
    values = [adj]
    if len(defaults) == 2:
        values.append(defaults[1] if adj2 is None else adj2)
    elif adj2 is not None:
        raise ValueError(f"{kind} has only one corner size")
    return _render(kind, [max(0, min(int(v), MAX_ADJ)) for v in values])


def lookalike(kind: str, sizes: list[int]) -> str:
    """The squircle that looks as round as the preset with these corner sizes.

    A squircle corner reaches further into the corner than a circle of the same
    size, so each rounded one grows by ``1 / LOOKALIKE``, up to the maximum. The
    text inset shrinks by the same factor, which leaves the text box exactly
    where the preset had it. It still clears the curve: the smallest inset this
    can give, 0.56 * 0.29289 = 0.16402, is more than the squircle's 0.15910.
    """
    values, insets = [], []
    for i, size in enumerate(sizes):
        snip = kind == "snipRoundRect" and i == 1
        value = size if snip else min(round(size / LOOKALIKE), MAX_ADJ)
        values.append(value)
        insets.append(round(_ATR * size / value) if value else _ATR)
    return _render(kind, values, insets)


def _render(kind: str, values: list[int], insets: list[int] | None = None) -> str:
    """The XML for corner sizes already in range; ``insets`` are per corner size."""
    insets = insets or [_ATR] * len(values)
    names = ["adj"] if len(values) == 1 else ["adj1", "adj2"]

    guides = [g for name, s in zip(names, ("", "B")) for g in _radius_guides(name, s)]
    text_guides, (left, top, right, bottom) = _TEXT[kind]
    guides.append(("il", f"*/ R {insets[0]} 100000"))
    if text_guides[0] == _WIDER[0]:
        guides.append(("ilB", f"*/ RB {insets[1]} 100000"))
    guides += text_guides
    sites = _SITES if len(values) == 1 else _SITES[::-1]

    def gds(pairs):
        return "".join(f'<a:gd name="{n}" fmla="{f}"/>' for n, f in pairs)

    handles = "".join(
        f'<a:ahXY gdRefX="{name}" minX="0" maxX="{MAX_ADJ}"><a:pos x="{x}" y="{y}"/></a:ahXY>'
        for name, (x, y) in zip(names, _HANDLES[kind])
    )
    connections = "".join(
        f'<a:cxn ang="{ang}"><a:pos x="{x}" y="{y}"/></a:cxn>' for ang, x, y in sites
    )
    return (
        f'<a:custGeom xmlns:a="{NS}">'
        f"<a:avLst>{gds((n, f'val {v}') for n, v in zip(names, values))}</a:avLst>"
        f"<a:gdLst>{gds(guides)}</a:gdLst>"
        f"<a:ahLst>{handles}</a:ahLst>"
        f"<a:cxnLst>{connections}</a:cxnLst>"
        f'<a:rect l="{left}" t="{top}" r="{right}" b="{bottom}"/>'
        f"<a:pathLst><a:path>{_path(_CORNERS[kind])}</a:path></a:pathLst>"
        f"</a:custGeom>"
    )
