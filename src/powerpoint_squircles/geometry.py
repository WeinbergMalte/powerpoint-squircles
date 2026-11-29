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

DEFAULT_ADJ = 40000  # corner size: 1/1000 % of the shorter side (40%)
MAX_ADJ = 50000


def custgeom(adj: int = DEFAULT_ADJ) -> str:
    """Return the ``<a:custGeom>`` XML for a squircle.

    Parameters
    ----------
    adj:
        Corner size as 1/1000 of a percent of the shorter side, in
        ``0..50000`` (PowerPoint's own adjustment-value convention;
        ``40000`` = corners spanning 40% of the short side).
    """
    adj = max(0, min(int(adj), MAX_ADJ))
    G: list[tuple[str, str]] = []

    def gd(n, f):
        G.append((n, f))

    gd("a", "pin 0 adj 50000")
    gd("R", "*/ ss a 100000")
    gd("c1", f"*/ R {_A1} 100000")
    gd("c2", f"*/ R {_A2} 100000")
    gd("cM", f"*/ R {_AM} 100000")
    gd("xR", "+- r 0 R")
    gd("xRc1", "+- xR c1 0")
    gd("xRc2", "+- xR c2 0")
    gd("xRcM", "+- xR cM 0")
    gd("xLc1", "+- R 0 c1")
    gd("xLc2", "+- R 0 c2")
    gd("xLcM", "+- R 0 cM")
    gd("yTc1", "+- R 0 c1")
    gd("yTc2", "+- R 0 c2")
    gd("yTcM", "+- R 0 cM")
    gd("yB", "+- b 0 R")
    gd("yBc1", "+- yB c1 0")
    gd("yBc2", "+- yB c2 0")
    gd("yBcM", "+- yB cM 0")
    gd("il", f"*/ R {_ATR} 100000")
    gd("ir", "+- r 0 il")
    gd("ib", "+- b 0 il")

    def pt(x, y):
        return f'<a:pt x="{x}" y="{y}"/>'

    def cub(a, b, c):
        return f"<a:cubicBezTo>{pt(*a)}{pt(*b)}{pt(*c)}</a:cubicBezTo>"

    P = [
        f"<a:moveTo>{pt('R', 't')}</a:moveTo>",
        f"<a:lnTo>{pt('xR', 't')}</a:lnTo>",
        cub(("xRc1", "t"), ("xRc2", "t"), ("xRcM", "yTcM")),
        cub(("r", "yTc2"), ("r", "yTc1"), ("r", "R")),
        f"<a:lnTo>{pt('r', 'yB')}</a:lnTo>",
        cub(("r", "yBc1"), ("r", "yBc2"), ("xRcM", "yBcM")),
        cub(("xRc2", "b"), ("xRc1", "b"), ("xR", "b")),
        f"<a:lnTo>{pt('R', 'b')}</a:lnTo>",
        cub(("xLc1", "b"), ("xLc2", "b"), ("xLcM", "yBcM")),
        cub(("l", "yBc2"), ("l", "yBc1"), ("l", "yB")),
        f"<a:lnTo>{pt('l', 'R')}</a:lnTo>",
        cub(("l", "yTc1"), ("l", "yTc2"), ("xLcM", "yTcM")),
        cub(("xLc2", "t"), ("xLc1", "t"), ("R", "t")),
        "<a:close/>",
    ]
    gdxml = "".join(f'<a:gd name="{n}" fmla="{f}"/>' for n, f in G)
    return (
        f'<a:custGeom xmlns:a="{NS}">'
        f'<a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst>'
        f"<a:gdLst>{gdxml}</a:gdLst>"
        f'<a:ahLst><a:ahXY gdRefX="adj" minX="0" maxX="50000">'
        f'<a:pos x="R" y="t"/></a:ahXY></a:ahLst>'
        f'<a:rect l="il" t="il" r="ir" b="ib"/>'
        f"<a:pathLst><a:path>{''.join(P)}</a:path></a:pathLst>"
        f"</a:custGeom>"
    )
