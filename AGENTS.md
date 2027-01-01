# AGENTS.md

Instructions for AI coding agents working in this repository.

`CLAUDE.md` and `.github/copilot-instructions.md` are symlinks to this file;
edit this one.

---

## This repo

A curvature-continuous (G2) squircle for PowerPoint, shipped as DrawingML
`custGeom` geometry, plus the two routes for getting it into a deck: a static
web generator (`index.html`, deployed to Pages) and a Python package.

### Commands

Always run Python through `uv`, never `.venv/bin/...` directly.

```bash
task check      # lint + tests (what CI runs)
task figures    # regenerate everything in assets/
uv run pytest   # tests only
```

### Releasing

Bump `__version__` in `src/powerpoint_squircles/__init__.py`, date the entry in
`CHANGELOG.md`, then `git tag vX.Y.Z && git push origin vX.Y.Z`.
`.github/workflows/release.yml` checks the tag against `__version__`, re-runs
the suite, builds, publishes to PyPI and cuts a GitHub release. Authentication
is PyPI Trusted Publishing (workflow `release.yml`, environment `pypi`), so
there is no API token in this repo and there should never be one.

### The geometry is duplicated on purpose: keep it in sync

`src/powerpoint_squircles/geometry.py` is canonical. The same three control
offsets, plus the text-rect inset `_ATR`, are reimplemented in:

| where | why |
|---|---|
| `index.html` (JS, plus `LOOKALIKE`) | the page must run with no build step and no dependencies |
| `assets/squircle_custgeom.xml` | the copy-pasteable primitive |
| `assets/squircle_library.pptx` | a shipped deck bakes the path into its shapes |

**Change one, change all.** Every copy is pinned against `geometry.py`:
`test_web_generator.py` runs the page's own script in Node and diffs the output,
and `test_squircle.py` canonicalises both the XML asset and each shape in the
library deck. If a test fails after you touch a constant, the test is right:
regenerate the deck with `task figures`, which re-stamps its geometry in place
and leaves the hand-made layout alone.

There is no route here that can't be checked. Office.js (`scriptlab/`, `addin/`)
and VBA were both removed in 2026-08 precisely because they couldn't be: the
first two shipped a frozen base64 `.pptx` no test could read, and the VBA macro
emitted a baked freeform with no adjustment handle and no resize adaptivity: a
shape missing two of the four features the README leads with. Don't
reintroduce a route whose output the test suite can't see.

### Invariants that look like magic numbers but aren't

- `CM = 0.84090` and `C2 = 0.68179` are **forced** by the construction
  (`cos(π/4)^½` and `2·cos(π/4)^½ − 1`), not tuned. Only `C1 = 0.43593` is
  fitted, and the fit is insensitive to it. Don't "optimise" the first two.
- `_ATR = 29289` is `roundRect`'s own text-rect inset, `1 − cos(π/4)`. It is
  borrowed deliberately: matching it exactly is what stops a converted deck
  reflowing its text. Don't "correct" it to the squircle's own 45° point
  (`0.15910`), which would be geometrically tidier and behaviourally worse.
- Corner size derives from `ss` (the shorter side) so the shape survives a
  non-uniform resize. That property is the headline feature: don't replace the
  guide formulas with baked coordinates.
- **The converter matches looks, not numbers.** A squircle corner of size R looks
  as round as a circle of `0.56·R` (`LOOKALIKE`, the best-fitting arc), so
  `lookalike()` enlarges each corner by that factor and shrinks its text inset by
  the same one, which keeps the text box exactly where it was. The inset guide of
  a converted shape therefore differs from `_ATR`. Corners of 45% or more
  (`PILL`) are skipped unless `--corner` is given: no squircle looks like a pill.
  The web page and its deck draw their rounded rectangles at `0.56·R` too.
- **One knob**: corner size. Exponent `n` and aspect ratio were both considered
  and deliberately rejected. Don't add parameters. The kinds with hard corners
  have a second corner size only where the PowerPoint preset they replace has one.
- **Each kind mirrors one preset** (`KINDS` in `geometry.py`): same adjustments,
  handles, text box and connection sites, so converting a shape changes only its
  curve. The order of the `cxnLst` entries matters: a connector stores the
  *index* of its site, and `round2SameRect`, `round2DiagRect` and
  `snipRoundRect` count the other way round from `roundRect`.
- Shapes with hard corners in the library deck carry their kind in their name,
  `Squircle (round1Rect)`. `task figures` and the tests read it from there.

### Two traps with a history

- **Measuring deviation from the superellipse.** Never do a nearest-neighbour
  search against a sampled superellipse: the `(cos^½, sin^½)` parametrisation
  clusters points near the axes and the arc-length gaps exceed the deviation
  being measured, which once inflated the published figure ~3.5×. Use
  `scripts/_curves.py::max_deviation_from_superellipse` (implicit distance).
- **`index.html` must stay self-contained.** No CDN, no external stylesheet, no
  zip library: an OPC package may store entries uncompressed, which is why the
  page needs no dependency. `test_web_generator.py::test_page_is_self_contained`
  enforces this. Adding a dependency breaks a claim the README makes.

### Other things worth knowing

- `squircle_ify` walks the XML rather than python-pptx's shape collections,
  because those never descend into `<p:grpSp>` and never see layouts or
  masters. Keep it that way.
- `task figures` generates the plots from scratch and re-stamps
  `squircle_library.pptx` in place. Don't hand-edit either. `hero.png` is the
  exception: a real PowerPoint screenshot, which is the point of it.
- Each plot is written twice, `*.png` and `*-dark.png`, on transparent
  backgrounds, and `README.md` pairs them in a `<picture>`. Only the palette
  differs: add a colour and it needs an entry in both `LIGHT` and `DARK`.
- Numbers quoted in `README.md` are pinned by `tests/test_geometry_numeric.py`.
  If you change the geometry, update the prose too.
- The `figma-squircle` comparison (a Bezier-arc-Bezier corner with a 47%
  curvature step at the arc join) was built and measured here, then deleted on
  2026-08-20: it served no figure and no shipped claim. A PowerPoint user is
  choosing between `roundRect` and this, not between this and a Figma plugin,
  and critiquing a third party in your front door is a claim you then have to
  defend, and that attribution needed correcting twice before it was right. Don't
  bring it back.
