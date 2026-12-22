"""``squircle-ify``: convert the rounded shapes in a .pptx into G2 squircles."""

from __future__ import annotations

import argparse
import os
import pathlib
import sys

from . import __version__
from .geometry import MAX_ADJ

MAX_PERCENT = MAX_ADJ / 1000


def _corner(text: str) -> int:
    """Percent of the shorter side -> DrawingML's 1/1000-of-a-percent value.

    The flag takes a percentage because that is the only unit a human types.
    ``adj=`` in the library keeps PowerPoint's own convention, where the same
    corner is ``40000`` -- a number nobody guesses from "40%".
    """
    try:
        pct = float(text.rstrip("%"))
    except ValueError:
        raise argparse.ArgumentTypeError(f"{text!r} is not a number") from None
    if not 0 <= pct <= MAX_PERCENT:
        raise argparse.ArgumentTypeError(
            f"{pct:g}% is outside 0-{MAX_PERCENT:g}%: a corner cannot exceed half the shorter side"
        )
    return round(pct * 1000)


def _save_atomically(prs, out: pathlib.Path) -> None:
    """A crash mid-save must not leave a truncated deck where a good one was.

    Matters most under ``--in-place``, where the half-written file would be the
    user's only copy.
    """
    tmp = out.with_name(out.name + ".tmp")
    try:
        prs.save(str(tmp))
        os.replace(tmp, out)
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        prog="squircle-ify",
        description="Convert the rounded shapes in a PowerPoint deck into "
        "curvature-continuous (G2) squircles. Hard and snipped corners stay as they are.",
    )
    p.add_argument("input", type=pathlib.Path, help="input .pptx file")
    p.add_argument(
        "-o",
        "--output",
        type=pathlib.Path,
        default=None,
        help="output path (default: <input>_squircle.pptx)",
    )
    p.add_argument(
        "--corner",
        type=_corner,
        default=None,
        metavar="PERCENT",
        help=f"corner size as a percent of the shorter side, 0-{MAX_PERCENT:g} "
        "(default: preserve each shape's own radius)",
    )
    p.add_argument(
        "--all-rects",
        action="store_true",
        help="also convert sharp rectangles, not just rounded ones",
    )
    p.add_argument(
        "--layouts",
        action="store_true",
        help="also convert shapes on slide layouts",
    )
    p.add_argument(
        "--masters",
        action="store_true",
        help="also convert shapes on slide masters",
    )
    p.add_argument("--in-place", action="store_true", help="overwrite the input file")
    p.add_argument(
        "-n",
        "--dry-run",
        action="store_true",
        help="report what would change and write nothing",
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = p.parse_args(argv)

    if not args.input.exists():
        p.error(f"no such file: {args.input}")
    if args.in_place and args.output is not None:
        p.error("--in-place and --output are mutually exclusive")
    out = (
        args.input
        if args.in_place
        else (args.output or args.input.with_stem(args.input.stem + "_squircle"))
    )

    from pptx import Presentation

    from .convert import count_candidates, squircle_ify_report

    prs = Presentation(str(args.input))
    only_roundrect = not args.all_rects
    available = count_candidates(prs, only_roundrect=only_roundrect)
    report = squircle_ify_report(
        prs,
        only_roundrect=only_roundrect,
        adj=args.corner,
        layouts=args.layouts,
        masters=args.masters,
    )

    # Save before announcing success, so a failure here can't be preceded by a
    # line telling the user it worked.
    if not args.dry_run:
        _save_atomically(prs, out)

    n = sum(report.values())
    detail = ", ".join(f"{v} in {k}" for k, v in report.items() if v)
    print(
        f"{'would convert' if args.dry_run else 'converted'} {n} shape(s)"
        f"{' (' + detail + ')' if detail else ''}"
        f"{'' if args.dry_run else f' -> {out}'}"
    )

    # "0 converted" on a deck full of rounded rectangles almost always means
    # they live on the layouts or the master; say so instead of looking broken.
    skipped = {
        scope: available[scope]
        for scope, enabled in (("layouts", args.layouts), ("masters", args.masters))
        if not enabled and available.get(scope)
    }
    if skipped:
        where = " and ".join(f"{v} in {k}" for k, v in skipped.items())
        flags = " ".join(f"--{k}" for k in skipped)
        print(f"note: {where} left untouched; re-run with {flags} to include them")

    return 0


if __name__ == "__main__":
    sys.exit(main())
