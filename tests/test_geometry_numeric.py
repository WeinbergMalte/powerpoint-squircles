"""Numeric guards on the corner geometry.

These pin the claims the README makes. They exist because three different
figures for the fit's max deviation (0.003, 0.004, 0.0025) once coexisted in
the repo, all of them artefacts of a sampling bug in the measurement rather
than of the geometry.

Skipped when numpy is absent -- it lives in the optional ``plot`` group.
"""

from __future__ import annotations

import math

import pytest

np = pytest.importorskip("numpy")

from _curves import (  # noqa: E402
    arc_corner,
    best_fit_arc_radius,
    max_deviation_from_superellipse,
    squircle_corner,
    superellipse_corner,
    with_edges,
)

from powerpoint_squircles.geometry import _A2, _AM, _ATR, LOOKALIKE  # noqa: E402

CM = _AM / 1e5
C2 = _A2 / 1e5
TR = _ATR / 1e5

# the constants are stored as integers in units of 1e-5, so the most either can
# differ from its analytic value is half a quantisation step
QUANT = 5e-6

EXACT_CM = math.cos(math.pi / 4) ** 0.5
EXACT_C2 = 2 * EXACT_CM - 1


def test_seam_point_is_the_exact_45_degree_point():
    """CM is the 45 deg point of x^4 + y^4 = 1, not a fitted value."""
    assert CM == pytest.approx(EXACT_CM, abs=QUANT)
    assert CM**4 + CM**4 == pytest.approx(1.0, abs=1e-4)


def test_second_control_is_forced_not_fitted():
    """C2 is the only value putting the seam tangent along (1, -1).

    Compared against the analytic expression, not against the *rounded* CM:
    2*CM - 1 doubles CM's quantisation error, and C2 is correctly rounded from
    the exact value.
    """
    assert C2 == pytest.approx(EXACT_C2, abs=QUANT)


def test_curvature_is_zero_at_both_edge_joins():
    _, k = squircle_corner(1.0, 2000)
    assert k[0] == pytest.approx(0.0, abs=1e-9)
    assert k[-1] == pytest.approx(0.0, abs=1e-9)


def test_curvature_is_continuous_across_the_45_degree_seam():
    _, k = squircle_corner(1.0, 4000)
    mid = len(k) // 2
    # no step: the seam is a smooth local minimum, symmetric about the joint
    assert k[mid - 1] == pytest.approx(k[mid + 1], rel=1e-9)
    assert abs(k[mid] - k[mid - 1]) < 1e-3 * k.max()


def test_seam_dip_matches_the_documented_figure():
    """README documents a 4.7% curvature dip at the seam."""
    _, k = squircle_corner(1.0, 6000)
    dip = (k[len(k) // 2] - k.max()) / k.max()
    assert dip == pytest.approx(-0.047, abs=0.003)


def test_max_deviation_matches_the_documented_figure():
    """README and geometry.py both claim 0.00085*R."""
    pts, _ = squircle_corner(1.0, 8000)
    assert max_deviation_from_superellipse(pts) == pytest.approx(0.00085, abs=2e-5)


def test_best_circular_arc_is_still_an_order_of_magnitude_off():
    """The fair comparison drawn in corner-overlay.png.

    Matching edge extent flatters the superellipse, so the figure also shows
    the circular arc chosen to differ least in area. It is a much smaller
    radius, it tracks the shape well -- and it is still ~15x further off than
    the two-Bezier fit, quite apart from the curvature step it cannot avoid.
    """
    r = best_fit_arc_radius(1.0)
    assert r == pytest.approx(0.562, abs=0.005)
    assert r == pytest.approx(LOOKALIKE, abs=0.005)  # what the converter scales by

    pts = with_edges(*arc_corner(1.0, 3000, r), 1.0 - r, ne=400)[0]
    ratio = max_deviation_from_superellipse(pts) / max_deviation_from_superellipse(
        squircle_corner(1.0, 8000)[0]
    )
    assert 12 < ratio < 18


def test_text_rect_inset_matches_roundrect_and_clears_the_curve():
    """The inset is roundRect's, so converting a shape never reflows its text.

    Borrowing the circle's constant is only safe because the squircle bulges
    further into the corner than the arc does: its own 45 deg point sits at
    (1-CM)*R, nearer the corner, so roundRect's inset stays strictly inside.
    """
    assert TR == pytest.approx(1 - math.cos(math.pi / 4), abs=QUANT)
    assert 1 - CM < TR  # the corner of the text box is inside the outline

    # and the inset corner really is inside the superellipse, not just inside
    # its 45 deg point: x^4 + y^4 < 1 in corner-local coordinates
    x = y = 1 - TR
    assert x**4 + y**4 < 1


def test_the_converters_smaller_inset_still_clears_the_curve():
    """A lookalike corner is larger, so its inset is a smaller share of it."""
    x = y = 1 - LOOKALIKE * TR
    assert x**4 + y**4 < 1


def test_fit_stays_inside_a_sane_band_of_the_superellipse():
    pts, _ = squircle_corner(1.0, 4000)
    sup_k = superellipse_corner(1.0, 20000)[1]
    fit_k = squircle_corner(1.0, 4000)[1]
    # peak curvature is a second derivative, so it amplifies the positional
    # error: ~5% low is expected and documented.
    assert abs(fit_k.max() - sup_k.max()) / sup_k.max() < 0.06
    assert max_deviation_from_superellipse(pts) < 1e-3
