# Changelog

All notable changes to this project. The geometry constants are part of the
public interface: a change to them changes every shape drawn from a new version,
so they get their own heading.

The format is [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this
project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.2.0] - unreleased

### Added

- Squircle counterparts of PowerPoint's presets that round only some of their
  corners: one corner, two on the same side, two on the diagonal, and one
  rounded with one snipped. They are on a new slide in the generator's deck and
  in the library deck, each with its mirror image, and in Python as
  `custgeom(adj, kind, adj2)` and `set_squircle(shape, adj, kind, adj2)`.
- `squircle-ify` accepts templates and shows (`.potx`, `.ppsx`, and their macro
  variants), not just decks.
- A preview image for links to the web page.

### Changed

- `squircle-ify` makes each squircle look as round as the corner it replaces. It
  used to copy the number, and at the same number a squircle looks tighter. Text
  stays exactly where it was.
- `squircle-ify` leaves pills alone (corners of 45% or more), because no squircle
  is that round. `--corner` still converts them.
- `--all-rects` converts only rectangles that were drawn as such. It used to
  include text boxes, placeholders and pictures, which moved their text.
- The web page and its deck compare the two shapes at equal roundness instead of
  equal corner size.
- `squircle-ify` converts those presets too, each to the squircle with the same
  corners, sizes, flips and rotation. It used to leave them alone. The
  flowchart's *Alternate Process* box becomes a squircle as well.
- `set_squircle` keeps the hard corners of such a preset. Pass
  `kind="roundRect"` for four rounded corners, which is what it did before.
- The source distribution no longer contains the tests. They check files that
  were never part of it, so they could not pass there.

### Fixed

- `set_squircle` rounded every corner of a shape that was already a squircle with
  hard corners. It now keeps them.
- Unreadable files, missing folders and failed saves end in an error message
  instead of a traceback.
- Squircles have connection sites, in the order of the preset they replace.
  Without them a connector had nothing on a converted shape to attach to.
- The shape labelled 25% in the library deck was at 28.1%.

### Geometry

- The curve and its constants are unchanged.

## [0.1.0] - 2026-11-29

First public release: the geometry, the web generator, the library deck, and the
converter.

### Geometry

- The `custGeom` carries a text rect inset at the corners by `0.29289·R`,
  `roundRect`'s own `1 − cos 45°`, rather than using the full bounding box.
  Replacing a rounded rectangle therefore does not reflow the text inside it,
  and text cannot run into the curve at large corner sizes. The inset stays
  clear of the outline, since the squircle's 45° point sits nearer the corner
  (`0.15910·R`) than the circle's.

### Notes

- `squircle-ify --corner` takes a percentage of the shorter side (`--corner
  40`), not DrawingML's 1/1000-of-a-percent value. The library's `adj=` keeps
  PowerPoint's convention (`adj=40000`).
- Writes go through a temporary file and an atomic rename, so an interrupted
  save cannot leave a truncated deck, which matters most under `--in-place`,
  where the input is the user's only copy.
- Requires Python 3.10 or newer.

[0.2.0]: https://github.com/WeinbergMalte/powerpoint-squircles/releases/tag/v0.2.0
[0.1.0]: https://github.com/WeinbergMalte/powerpoint-squircles/releases/tag/v0.1.0
