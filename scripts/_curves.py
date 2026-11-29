"""Corner-curve constructions and exact curvature, shared by the plot scripts.

Every corner here is generated in the same local frame so the families are
directly comparable: the curve runs from ``(0, E)`` on the top edge to
``(E, 0)`` on the right edge, where ``E`` is the *edge extent* -- how far the
corner reaches along each straight side. The notional sharp corner sits at
``(E, E)``; the box interior lies toward -x/-y.

Normalising on edge extent (rather than on nominal radius) is the comparison
the eye makes: "given that this much of my edge is corner, what shape is it?".
It is not the only fair one -- see :func:`best_fit_arc_radius`, whose radius is
deliberately *smaller* than its reach along the edge.

Curvature is computed analytically per segment -- exact for Beziers, exactly
``1/r`` on circular arcs -- so the combs show real geometry rather than
finite-difference ripple.
"""

from __future__ import annotations

import numpy as np

# Bezier control offsets as fractions of the corner radius R, from
# powerpoint_squircles.geometry (kept in sync by tests/test_squircle.py).
try:  # importable when the package is installed (editable or otherwise)
    from powerpoint_squircles.geometry import _A1, _A2, _AM

    C1, C2, CM = _A1 / 1e5, _A2 / 1e5, _AM / 1e5
except ImportError:  # pragma: no cover - plotting fallback
    C1, C2, CM = 0.43593, 0.68179, 0.84090


# --------------------------------------------------------------------------
# cubic Bezier: position, derivatives, exact curvature
# --------------------------------------------------------------------------


def bezier(P, t: np.ndarray) -> np.ndarray:
    """Evaluate a cubic Bezier at parameters ``t`` -> (n, 2)."""
    P = np.asarray(P, float)
    t = np.asarray(t, float)[:, None]
    mt = 1.0 - t
    return mt**3 * P[0] + 3 * mt**2 * t * P[1] + 3 * mt * t**2 * P[2] + t**3 * P[3]


def _bezier_d1(P, t: np.ndarray) -> np.ndarray:
    P = np.asarray(P, float)
    t = np.asarray(t, float)[:, None]
    mt = 1.0 - t
    return 3 * mt**2 * (P[1] - P[0]) + 6 * mt * t * (P[2] - P[1]) + 3 * t**2 * (P[3] - P[2])


def _bezier_d2(P, t: np.ndarray) -> np.ndarray:
    P = np.asarray(P, float)
    t = np.asarray(t, float)[:, None]
    mt = 1.0 - t
    return 6 * mt * (P[2] - 2 * P[1] + P[0]) + 6 * t * (P[3] - 2 * P[2] + P[1])


def bezier_curvature(P, t: np.ndarray) -> np.ndarray:
    """Exact unsigned curvature of a cubic Bezier at parameters ``t``."""
    d1, d2 = _bezier_d1(P, t), _bezier_d2(P, t)
    num = np.abs(d1[:, 0] * d2[:, 1] - d1[:, 1] * d2[:, 0])
    den = np.power(d1[:, 0] ** 2 + d1[:, 1] ** 2, 1.5)
    out = np.zeros_like(num)
    m = den > 1e-15
    out[m] = num[m] / den[m]
    return out


def _sample_bezier(P, n: int):
    """-> (pts, curvature) for a cubic Bezier, sampled uniformly in t."""
    t = np.linspace(0.0, 1.0, n)
    return bezier(P, t), bezier_curvature(P, t)


def _sample_arc(cx: float, cy: float, r: float, a0: float, a1: float, n: int):
    """-> (pts, curvature) for a circular arc, angles in radians."""
    a = np.linspace(a0, a1, n)
    pts = np.column_stack([cx + r * np.cos(a), cy + r * np.sin(a)])
    return pts, np.full(n, 1.0 / r)


def _join(*parts):
    """Concatenate (pts, k) segments, dropping duplicated seam points."""
    pts = [parts[0][0]]
    ks = [parts[0][1]]
    for p, k in parts[1:]:
        pts.append(p[1:])
        ks.append(k[1:])
    return np.vstack(pts), np.concatenate(ks)


# --------------------------------------------------------------------------
# the corner families
# --------------------------------------------------------------------------


def arc_corner(E: float = 1.0, n: int = 400, r: float | None = None):
    """Quarter-circle corner -- PowerPoint's ``roundRect``.

    ``r`` defaults to ``E``, the arc that consumes exactly the edge extent --
    what PowerPoint draws at the same adjustment value as the squircle. A
    smaller ``r`` is still tangent to both edges, it just starts its turn
    later; see :func:`best_fit_arc_radius`.
    """
    r = E if r is None else r
    return _sample_arc(E - r, E - r, r, np.pi / 2, 0.0, 2 * n)


def _arc_graph(x: np.ndarray, r: float, E: float) -> np.ndarray:
    """The circular corner's outline as a height over ``x`` in ``[0, E]``."""
    return np.where(x <= E - r, E, (E - r) + np.sqrt(np.maximum(r * r - (x - (E - r)) ** 2, 0.0)))


def best_fit_arc_radius(E: float = 1.0) -> float:
    """The circular corner radius that differs least from the superellipse.

    Minimises the area of the symmetric difference between the two outlines --
    "as close as a quarter circle can get" -- instead of matching edge extent,
    which is the comparison that flatters the superellipse. Both outlines are
    graphs over x, so that area is just the integral of the gap between them.
    """
    x = np.linspace(0.0, E, 20001)
    sup = np.maximum(E**4 - x**4, 0.0) ** 0.25
    rs = np.linspace(0.3 * E, E, 701)  # 0.001*E resolution, well past what we quote
    gap = [np.abs(_arc_graph(x, r, E) - sup).mean() for r in rs]  # uniform grid: mean ~ integral
    return float(rs[int(np.argmin(gap))])


def superellipse_corner(E: float = 1.0, n: int = 800):
    """Analytic n=4 superellipse quadrant, x^4 + y^4 = E^4.

    Curvature is computed in closed form from the parametrisation
    ``x = E cos(t)^(1/2), y = E sin(t)^(1/2)``.
    """
    t = np.linspace(0.0, np.pi / 2, n)
    ct, st = np.cos(t), np.sin(t)
    # guard the endpoints where the half-power derivative blows up
    eps = 1e-9
    ct = np.clip(ct, eps, None)
    st = np.clip(st, eps, None)
    x, y = E * ct**0.5, E * st**0.5
    # dx/dt = -E/2 * sin t * cos^(-1/2) t ; dy/dt = E/2 * cos t * sin^(-1/2) t
    dx = -0.5 * E * st * ct**-0.5
    dy = 0.5 * E * ct * st**-0.5
    ddx = -0.5 * E * (ct * ct**-0.5 + 0.5 * st**2 * ct**-1.5)
    ddy = -0.5 * E * (st * st**-0.5 + 0.5 * ct**2 * st**-1.5)
    num = np.abs(dx * ddy - dy * ddx)
    den = np.power(dx**2 + dy**2, 1.5)
    k = np.where(den > 1e-15, num / np.maximum(den, 1e-300), 0.0)
    # run top edge -> right edge, matching every other corner here
    return np.column_stack([x, y])[::-1], k[::-1]


def squircle_corner(E: float = 1.0, n: int = 400):
    """This repo's corner: two cubic Beziers fit to the n=4 superellipse.

    Control points are collinear along each straight edge, so curvature is
    exactly zero at both edge joins.
    """
    b1 = [(0, E), (C1 * E, E), (C2 * E, E), (CM * E, CM * E)]
    b2 = [(CM * E, CM * E), (E, C2 * E), (E, C1 * E), (E, 0)]
    return _join(_sample_bezier(b1, n), _sample_bezier(b2, n))


# --------------------------------------------------------------------------
# helpers for plotting
# --------------------------------------------------------------------------


def arclength(pts: np.ndarray) -> np.ndarray:
    """Cumulative arc length along a polyline."""
    seg = np.hypot(np.diff(pts[:, 0]), np.diff(pts[:, 1]))
    return np.concatenate([[0.0], np.cumsum(seg)])


def with_edges(pts: np.ndarray, k: np.ndarray, stub: float, ne: int = 120):
    """Prepend/append straight edge stubs (curvature 0) to a corner curve."""
    start, end = pts[0], pts[-1]
    top = np.column_stack([np.linspace(start[0] - stub, start[0], ne), np.full(ne, start[1])])
    right = np.column_stack([np.full(ne, end[0]), np.linspace(end[1], end[1] - stub, ne)])
    allpts = np.vstack([top[:-1], pts, right[1:]])
    allk = np.concatenate([np.zeros(ne - 1), k, np.zeros(ne - 1)])
    return allpts, allk


def resample(pts: np.ndarray, k: np.ndarray, n: int):
    """Resample a (pts, curvature) pair uniformly by arc length."""
    s = arclength(pts)
    sn = np.linspace(0.0, s[-1], n)
    out = np.column_stack([np.interp(sn, s, pts[:, 0]), np.interp(sn, s, pts[:, 1])])
    return out, np.interp(sn, s, k)


def max_deviation_from_superellipse(pts: np.ndarray, E: float = 1.0) -> float:
    """Max distance from ``pts`` to the curve x^4 + y^4 = E^4.

    Uses the first-order implicit distance ``|f| / |grad f|`` rather than a
    nearest-neighbour search against a sampled superellipse: the natural
    parametrisation clusters samples near the axes, and the resulting
    arc-length gaps are larger than the deviation being measured, which
    inflates the answer by several times.
    """
    x, y = pts[:, 0] / E, pts[:, 1] / E
    f = x**4 + y**4 - 1.0
    grad = 4.0 * np.sqrt(x**6 + y**6)
    return float(np.max(np.abs(f) / np.maximum(grad, 1e-300)) * E)


def outward_normals(pts: np.ndarray) -> np.ndarray:
    """Unit outward normals along a corner path running top edge -> right edge."""
    tan = np.gradient(pts, axis=0)
    tan /= np.maximum(np.hypot(tan[:, 0], tan[:, 1]), 1e-15)[:, None]
    return np.column_stack([-tan[:, 1], tan[:, 0]])
