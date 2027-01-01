"""Regenerate everything in ``assets/``.

``curvature.png`` -- PowerPoint's corner against this one. Top row: curvature
combs, drawn separately so they stay readable. Bottom: curvature against arc
length, overlaid, which is where the argument lives.

``corner-overlay.png`` -- the same corners drawn on top of each other, so the
difference in *shape* (not just curvature) is visible.

Both are written twice, ``*.png`` and ``*-dark.png``, on transparent
backgrounds; ``README.md`` picks between them with ``<picture>``.

``social.png`` -- the preview image for links to the web page.

``squircle_library.pptx`` -- the copy-paste deck. Only its geometry is
rewritten, from ``custgeom()``; the hand-made layout and formatting survive.

Every corner is normalised on *edge extent* -- each consumes the same length of
straight edge -- so the comparison is the one the eye makes.

Run with:  uv run --group plot python scripts/make_figures.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parent))

from _curves import (  # noqa: E402
    arc_corner,
    arclength,
    best_fit_arc_radius,
    max_deviation_from_superellipse,
    outward_normals,
    resample,
    squircle_corner,
    superellipse_corner,
    with_edges,
)

from powerpoint_squircles.geometry import LOOKALIKE  # noqa: E402

# palette: (arc/roundRect, this repo's fit, superellipse, ink, muted, area tint)
LIGHT = ("#d62728", "#1f77b4", "#C08A1E", "#333333", "#8a8a8a", 0.10)
DARK = ("#f85149", "#58a6ff", "#e3b341", "#e6edf3", "#8b949e", 0.06)  # GitHub's dark palette
ARC, FIT, SUPER, INK, MUTED, TINT = LIGHT


def use_palette(palette):
    """Swap the drawing colours -- both figures read them as module globals.

    rcParams carries the ones that are never passed explicitly (axis labels,
    ticks, legend text). Backgrounds stay transparent, so each PNG blends into
    whatever canvas is behind it and only the ink has to change.
    """
    global ARC, FIT, SUPER, INK, MUTED, TINT
    ARC, FIT, SUPER, INK, MUTED, TINT = palette
    plt.rcParams.update(
        {"text.color": INK, "axes.labelcolor": INK, "xtick.color": MUTED, "ytick.color": MUTED}
    )


STUB = 0.62
COMB_SCALE = 0.30  # curvature 1.0 is drawn as a spike of this length


def comb_panel(ax, pts, k, color, title, note, target, text_xy):
    pts, k = resample(pts, k, 1500)
    nrm = outward_normals(pts)
    tips = pts + nrm * (k * COMB_SCALE)[:, None]

    for i in range(0, len(pts), 17):
        ax.plot(
            [pts[i, 0], tips[i, 0]],
            [pts[i, 1], tips[i, 1]],
            color=color,
            lw=0.6,
            alpha=0.28,
            solid_capstyle="round",
        )
    ax.plot(tips[:, 0], tips[:, 1], color=color, lw=1.9, solid_capstyle="round")
    ax.plot(pts[:, 0], pts[:, 1], color=INK, lw=2.2, solid_capstyle="round")

    ax.annotate(
        note,
        xy=target,
        xytext=text_xy,
        fontsize=8.6,
        color=color,
        ha="left",
        va="top",
        linespacing=1.45,
        arrowprops=dict(
            arrowstyle="->",
            color=color,
            lw=1.0,
            shrinkA=2,
            shrinkB=3,
            connectionstyle="arc3,rad=0.18",
        ),
    )
    ax.set_title(title, fontsize=10.5, color=INK, pad=12, linespacing=1.4)
    ax.set_aspect("equal")
    ax.set_xlim(-STUB - 0.10, 1.66)
    ax.set_ylim(-STUB - 0.10, 1.66)
    ax.axis("off")


def overlay_figure(out: Path):
    """The corners superimposed -- difference in shape, not curvature."""
    fig, ax = plt.subplots(figsize=(6.4, 5.6))

    sup = superellipse_corner(1.0, 1200)[0]
    fit = squircle_corner(1.0, 600)[0]
    arc = arc_corner(1.0, 600)[0]
    r_best = best_fit_arc_radius()
    best = arc_corner(1.0, 600, r_best)[0]

    ax.plot([-0.34, 0], [1, 1], color=INK, lw=2.4, solid_capstyle="round")
    ax.plot([1, 1], [0, -0.34], color=INK, lw=2.4, solid_capstyle="round")

    ax.fill(
        np.concatenate([sup[:, 0], [1, 0]]),
        np.concatenate([sup[:, 1], [1, 1]]),
        color=SUPER,
        alpha=TINT,
        zorder=0,
        lw=0,
    )
    ax.plot(
        sup[:, 0], sup[:, 1], color=SUPER, lw=6.5, alpha=0.9, label="n=4 superellipse", zorder=1
    )
    ax.plot(
        arc[:, 0],
        arc[:, 1],
        color=MUTED,
        lw=1.4,
        ls=(0, (2, 3)),
        label="circular arc, same corner size",
        zorder=2,
    )
    # a smaller radius starts its turn later, so the roundRect is still running
    # straight where the others have begun to curve -- draw that, or the eye
    # compares an arc against whole corners
    ax.plot([0, 1 - r_best], [1, 1], color=ARC, lw=1.9, ls=(0, (5, 3)), zorder=3)
    ax.plot([1, 1], [1 - r_best, 0], color=ARC, lw=1.9, ls=(0, (5, 3)), zorder=3)
    ax.plot(
        best[:, 0],
        best[:, 1],
        color=ARC,
        lw=1.9,
        ls=(0, (5, 3)),
        label=f"closest circular arc (r = {r_best:.2f}·R)",
        zorder=3,
    )
    ax.plot(fit[:, 0], fit[:, 1], color=FIT, lw=2.2, label="this repo's two-Bézier fit", zorder=4)

    for px, py in [(0, 1), (1, 0)]:
        ax.plot(px, py, "o", color=INK, ms=5, zorder=5)

    dev = max_deviation_from_superellipse(squircle_corner(1.0, 4000)[0])
    ax.annotate(
        f"the fit and the superellipse are\nindistinguishable here\n(max deviation {dev:.5f}·R)",
        xy=(0.94, 0.60),
        xytext=(0.14, 0.24),
        fontsize=8.4,
        color=INK,
        linespacing=1.4,
        arrowprops=dict(arrowstyle="->", color=INK, lw=0.8),
    )

    dev_arc = max_deviation_from_superellipse(
        with_edges(*arc_corner(1.0, 3000, r_best), 1.0 - r_best, ne=400)[0]
    )
    ax.annotate(
        f"the closest a circular arc gets:\nstill ~{dev_arc / dev:.0f}× further off than the fit,\n"
        f"and its curvature still steps at the join",
        xy=(0.52, 0.994),
        xytext=(0.02, 0.60),
        fontsize=8.4,
        color=ARC,
        linespacing=1.4,
        arrowprops=dict(arrowstyle="->", color=ARC, lw=0.8),
    )

    ax.set_title("The same corner, four ways", fontsize=11.5, color=INK, pad=10)
    ax.set_aspect("equal")
    ax.set_xlim(-0.38, 1.14)
    ax.set_ylim(-0.38, 1.14)
    ax.axis("off")
    ax.legend(loc="lower left", fontsize=8.6, frameon=False)
    fig.tight_layout(pad=1.0)
    fig.savefig(out, dpi=190, transparent=True)
    plt.close(fig)
    print(f"wrote {out}")


def refresh_library(path: Path) -> None:
    """Re-stamp the library deck's shapes from the canonical geometry.

    The deck is hand-laid-out, so it is edited in place rather than rebuilt:
    every custGeom keeps its own adjustment value and its formatting, and only
    the path is regenerated. Without this the file is a frozen copy of the
    constants that no test can regenerate.

    A shape with hard corners says which preset it stands in for in its name,
    as in ``Squircle (round2SameRect)``.
    """
    import re

    from pptx import Presentation

    from powerpoint_squircles import set_squircle
    from powerpoint_squircles.geometry import NS

    prs = Presentation(str(path))
    n = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            gds = shape._element.spPr.findall(f"{{{NS}}}custGeom/{{{NS}}}avLst/{{{NS}}}gd")
            if not gds:
                continue
            kind = re.fullmatch(r"Squircle \((\w+)\)", shape.name)
            adj, *adj2 = (int(gd.get("fmla").split()[-1]) for gd in gds)
            set_squircle(shape, adj, kind[1] if kind else "roundRect", *adj2)
            n += 1
    prs.save(str(path))
    print(f"wrote {path} ({n} shapes)")


def curvature_figure(out: Path):
    """The combs and the curvature-vs-arc-length plot. -> (seam dip %, deviation)."""
    arc_p, arc_k = with_edges(*arc_corner(1.0, 500), STUB)
    sq_p, sq_k = with_edges(*squircle_corner(1.0, 500), STUB)
    su_p, su_k = with_edges(*superellipse_corner(1.0, 1500), STUB)

    sq_only_k = squircle_corner(1.0, 6000)[1]
    seam_dip = 100 * (sq_only_k[len(sq_only_k) // 2] - sq_only_k.max()) / sq_only_k.max()
    dev = max_deviation_from_superellipse(squircle_corner(1.0, 4000)[0])

    fig = plt.figure(figsize=(8.4, 7.6), constrained_layout=False)
    gs = fig.add_gridspec(
        2,
        2,
        height_ratios=[0.92, 1.0],
        hspace=0.22,
        wspace=0.04,
        left=0.08,
        right=0.975,
        top=0.93,
        bottom=0.075,
    )

    comb_panel(
        fig.add_subplot(gs[0, 0]),
        arc_p,
        arc_k,
        ARC,
        "PowerPoint roundRect\ncircular arc",
        "curvature switches on\ninstantly:  0 → 1/R",
        (0.00, 1.28),
        (-0.30, 0.62),
    )
    comb_panel(
        fig.add_subplot(gs[0, 1]),
        sq_p,
        sq_k,
        FIT,
        "This repo\nn=4 superellipse, two Béziers",
        "ramps up from zero and\nback down, no steps\nanywhere",
        (0.62, 1.36),
        (-0.30, 0.66),
    )

    # ---- curvature vs arc length -----------------------------------------
    ax = fig.add_subplot(gs[1, :])
    series = [
        (su_p, su_k, SUPER, "true n=4 superellipse", 5.5, "-", 1),
        (arc_p, arc_k, ARC, "circular arc (roundRect), steps at the edge", 2.1, "-", 3),
        (sq_p, sq_k, FIT, "this repo's two-Bézier fit, continuous throughout", 2.1, "--", 4),
    ]
    for pts, k, color, label, lw, ls, z in series:
        s = arclength(pts)
        ax.plot(s - s[len(s) // 2], k, color=color, lw=lw, ls=ls, label=label, zorder=z, alpha=0.95)

    ax.axhline(0, color=MUTED, lw=0.8, ls=":", zorder=0)
    ax.set_xlabel(
        "arc length along  edge → corner → edge   (units of corner extent)",
        fontsize=9.5,
        labelpad=6,
    )
    ax.set_ylabel("curvature  κ", fontsize=9.5)
    ax.set_title(
        "Curvature through one corner: every curve consumes the same length of edge",
        fontsize=11.5,
        color=INK,
        pad=10,
    )
    ax.set_xlim(-1.12, 1.12)
    ax.set_ylim(-0.22, 3.45)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(MUTED)
    ax.tick_params(colors=MUTED, labelsize=8.5)
    ax.legend(loc="upper left", fontsize=8.7, frameon=False)

    ax.annotate(
        f"the fit dips {abs(seam_dip):.0f}% at the 45° seam,\n"
        f"but stays continuous, and tracks the\n"
        f"superellipse to {dev:.5f}·R in position",
        xy=(0.03, 2.30),
        xytext=(0.46, 2.42),
        fontsize=8.4,
        color=INK,
        ha="left",
        linespacing=1.4,
        arrowprops=dict(arrowstyle="->", color=INK, lw=0.8),
    )

    fig.savefig(out, dpi=190, transparent=True)
    plt.close(fig)
    print(f"wrote {out}")
    return seam_dip, dev


def social_figure(out: Path):
    """The picture a link to the web page unfolds into: 1200 x 630, opaque.

    Both shapes look equally round, as on the page itself.
    """
    w, h, size = 4.6, 2.9, 1.45
    fig = plt.figure(figsize=(12, 6.3), facecolor="white")
    ax = fig.add_axes((0, 0, 1, 1))
    ax.set(xlim=(0, 12), ylim=(0, 6.3))
    ax.axis("off")
    ax.text(
        6, 5.3, "Squircles for PowerPoint", ha="center", va="center", fontsize=40, weight="bold"
    )
    for x, color, label, r, corner in (
        (1.1, "#b9c0cb", "rounded rectangle", LOOKALIKE * size, arc_corner),
        (6.3, "#1f6feb", "squircle", size, squircle_corner),
    ):
        # one corner, mirrored into all four
        c = corner(r, 200)[0] + [w / 2 - r, h / 2 - r]
        flip = c[::-1]
        outline = np.vstack([c, flip * [1, -1], c * [-1, -1], flip * [-1, 1]])
        ax.fill(outline[:, 0] + x + w / 2, outline[:, 1] + 2.95, color=color, lw=0)
        ax.text(x + w / 2, 0.85, label, ha="center", va="center", fontsize=22, color="#4b5563")
    fig.savefig(out, dpi=100)
    plt.close(fig)
    print(f"wrote {out}")


def main():
    plt.rcParams["font.family"] = "DejaVu Sans"
    assets = Path(__file__).resolve().parents[1] / "assets"
    refresh_library(assets / "squircle_library.pptx")

    # one PNG per palette; README.md picks between them with <picture>
    for suffix, palette in (("", LIGHT), ("-dark", DARK)):
        use_palette(palette)
        seam_dip, dev = curvature_figure(assets / f"curvature{suffix}.png")
        overlay_figure(assets / f"corner-overlay{suffix}.png")

    use_palette(LIGHT)
    social_figure(assets / "social.png")

    print(f"  two-Bezier seam dip             : {seam_dip:+.1f}%  (continuous)")
    print(f"  two-Bezier max deviation        : {dev:.6f}*R")


if __name__ == "__main__":
    main()
