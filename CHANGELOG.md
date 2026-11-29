# Changelog

All notable changes to this project. The geometry constants are part of the
public interface: a change to them changes every shape drawn from a new version,
so they get their own heading.

The format is [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this
project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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

[0.1.0]: https://github.com/WeinbergMalte/powerpoint-squircles/releases/tag/v0.1.0
