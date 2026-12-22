# powerpoint-squircles

A squircle for PowerPoint, as a native shape you can edit like any other.

<p align="center"><img src="assets/hero.png" height="300" alt="PowerPoint's rounded rectangle next to a squircle, both drawn by PowerPoint"></p>

PowerPoint's rounded rectangle has quarter circles for corners. A circle turns
at a constant rate and a straight edge doesn't turn at all, so where the two
meet the outline goes from no turning to full turning with nothing in between.
Few people notice this consciously. Put the two shapes side by side, though,
and the rounded rectangle looks slightly as if its corners had been attached
afterwards.

A **superellipse** corner (|x|⁴ + |y|⁴ = 1) begins to turn gradually and stops
gradually. This repo ships that corner as geometry which PowerPoint computes
itself, and that has a few practical consequences:

- **It is an ordinary shape.** Plain OOXML `custGeom`. No macro, no add-in, no
  security prompt, and nothing the recipient of your deck has to install.
- **The yellow handle works.** It sets the corner size from 0 to 50% of the
  shorter side, as it does on a rounded rectangle.
- **It can be stretched.** The corner size is a formula over the shorter side,
  so a wide box keeps properly shaped corners instead of smeared ones.
- **There are no arcs in it.** Each corner is two cubic Béziers fitted to a
  true superellipse (maximum deviation 0.00085·R), and they meet the straight
  edges at exactly zero curvature.

PowerPoint has no squircle among its presets and offers no way of adding one:
the list of preset shapes is fixed, both in the file format and in the
application. Custom geometry is the one route left. That is less of a
compromise than it sounds, because custom geometry is written in the same
formula language as the built-in presets, and PowerPoint re-evaluates it at
every size.

## Get it

### Web generator: one shape to copy

**[weinbergmalte.github.io/powerpoint-squircles](https://weinbergmalte.github.io/powerpoint-squircles)**

Pick a corner size and download a `.pptx`. The file holds a comparison slide:
each squircle sits next to PowerPoint's own `roundRect` at the *same*
adjustment value, at two aspect ratios, with a short explanation on the slide.
Both are drawn by your copy of PowerPoint, so you don't have to take a
screenshot's word for the difference. Copy a squircle into your own deck and
the handle comes along.

A second slide has the shapes that round only some of their corners, as
PowerPoint's own presets do: one corner, two on the same side, two on the
diagonal, and one rounded next to one snipped, each with its mirror image.

There is also a **Copy as SVG** button, in case you would rather not open a
downloaded file. It has a cost: PowerPoint's *Convert to Shape* turns an SVG
into a fixed freeform. The curve is the same, but the handle is gone and the
corners distort when you resize.

The page is a single static HTML file with no dependencies and no build step.
It doesn't even need a zip library, because an OPC package may store its
entries uncompressed. View source if you are curious.

A similar deck, with the same shapes at a few corner sizes, is checked in as
[`assets/squircle_library.pptx`](assets/squircle_library.pptx), for offline use
or for keeping in a template.

### Python converter: decks you already have

To run it once, without installing anything:

```bash
uvx --from powerpoint-squircles squircle-ify deck.pptx
```

To install `squircle-ify` and use the other flags:

```bash
uv tool install powerpoint-squircles
squircle-ify deck.pptx                            # every rounded shape -> squircle (radius preserved)
squircle-ify deck.pptx --corner 42 --all-rects   # everything, uniform 42% corners
squircle-ify deck.pptx --layouts --masters        # reach into layouts and masters too
```

Each shape becomes the squircle with the same corners:

| PowerPoint's preset | what it becomes |
|---|---|
| Rounded, and the flowchart's *Alternate Process* | four squircle corners |
| Round Single Corner | one, three stay hard |
| Round Same Side Corner | two on one side, each side keeps its own size |
| Round Diagonal Corner | two on the diagonal, each pair keeps its own size |
| Snip and Round Single Corner | one, the snip and the hard corners stay |

Rotation, flips and text boxes are untouched, connectors stay attached, and
`--corner` leaves hard corners hard. Speech bubbles are not converted.

Shapes inside groups are converted at any depth. Layouts and masters are only
touched on request, since the placeholder frames on a master are usually plain
rectangles that should stay that way. They are always counted in the report,
though: when a conversion seems to have done nothing, the rounded rectangles
are usually sitting in the layouts.

One thing to expect: a converted corner looks a little tighter than the one it
replaces. At the same corner size a superellipse reaches further into the
corner than a circle does (the overlay further down shows by how much). The
converter keeps each shape's value and doesn't try to compensate. Pass
`--corner` if you want them rounder.

As a library (`uv add powerpoint-squircles`, or `pip install powerpoint-squircles`)
it works on top of [python-pptx](https://github.com/scanny/python-pptx):

```python
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE
from powerpoint_squircles import set_squircle, squircle_ify

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(3), Inches(2))
set_squircle(box, adj=42000)      # one shape...
squircle_ify(prs)                 # ...or every rounded shape in the deck
prs.save("out.pptx")
```

## Why the corner looks different

Curvature measures how sharply a curve is turning: zero on a straight edge,
1/r everywhere on a circle of radius r. A quarter-circle corner therefore has
to jump from zero to 1/r at the join. Edge and arc agree on direction there,
but not on the rate of turning. In the jargon that is a **G1** join.

A superellipse has zero curvature where it crosses the axes, so it joins the
straight edge without a step: **G2**. The curvature rises, peaks in the middle
of the corner and falls again.

<p align="center"><picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/curvature-dark.png">
  <img src="assets/curvature.png" width="820" alt="Curvature combs: PowerPoint's circular arc vs an n=4 superellipse">
</picture></p>

*Curvature combs for both corners, each taking up the same length of straight
edge. **Left:** the circular arc. The teeth are at full length from the first
point of the corner. **Right:** the superellipse. The teeth grow from nothing
and shrink back. The bottom panel shows the same thing as a graph of curvature
against arc length. Regenerate with* `task figures`.

How much this matters depends on the corner. On a box with slightly softened
corners you will struggle to see it. On large, deliberately round shapes such
as cards, callouts and buttons it is visible, and that is where the shape is
worth using.

## The geometry

A quadrant of `x⁴ + y⁴ = 1` is approximated by two cubic Béziers that meet at
the 45° point. The constraints settle nearly everything. The curve has to pass
through the endpoints and the 45° point, leave the edges in exactly the edge
direction, have **zero curvature at the edge joins** (done by placing each
cubic's first three control points on the edge line), and have matching
tangents at the seam, which follows from symmetry. That leaves one free
parameter, fitted by least squares against the algebraic residual
`x⁴ + y⁴ − 1`.

Of the three control offsets, then, only the first is a fitted number, and the
result is not sensitive to it. The other two follow from the construction:

| offset | value | how it's determined |
|---|---|---|
| first control | 0.43593 | the single free parameter, least-squares fit |
| second control | 0.68179 | **forced**: 2·cos(π/4)^½ − 1, the only value putting the seam tangent on (1,−1) |
| 45° seam point | 0.84090 | **forced**: cos(π/4)^½, the exact 45° point of x⁴+y⁴=1 |

<p align="center"><picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/corner-overlay-dark.png">
  <img src="assets/corner-overlay.png" width="440" alt="The same corner drawn four ways">
</picture></p>

*Could a circle have done the job? At the same corner size (grey) it is clearly
a different shape. A fairer comparison is the circle whose outline differs
least from the superellipse, `r = 0.56·R` (red), and that one follows the curve
closely. It still cannot reach the straight edge without a step in curvature.*

In DrawingML these become guide formulas over `ss`, the shorter side, so the
construction is re-evaluated by PowerPoint at every size. See
[`assets/squircle_custgeom.xml`](assets/squircle_custgeom.xml), the primitive
that everything else here wraps.

A caveat: the fit is G2 but not G3. At the 45° seam the curvature has a shallow
local minimum, 4.7% below its peak, where the true superellipse has a single
maximum. The curvature stays continuous, so there is no step, but a curvature
comb will show the dip, and I would rather mention it here than have someone
else find it.

## Working on it

```bash
task check      # lint + tests, the same thing CI runs
task figures    # regenerate everything in assets/
```

The geometry exists in four places on purpose: Python, the JS in `index.html`,
the XML asset and the library deck. A test pins each copy, and the numbers
quoted above, against `src/powerpoint_squircles/geometry.py`, so changing a
constant in one place fails the suite until the others follow. Details in
[`AGENTS.md`](AGENTS.md).

### Publishing

Releases go out on a tag (`git tag v0.1.0 && git push origin v0.1.0`) via
[`.github/workflows/release.yml`](.github/workflows/release.yml), which checks
the tag against `__version__`, re-runs the suite, builds, publishes, and cuts a
GitHub release. Authentication is PyPI Trusted Publishing, so there is no API
token in this repo; it needs a publisher registered on PyPI once, under
*Your projects → Publishing*, with these values:

| field | value |
|---|---|
| PyPI project name | `powerpoint-squircles` |
| owner | `WeinbergMalte` |
| repository | `powerpoint-squircles` |
| workflow | `release.yml` |
| environment | `pypi` |

## Roadmap

- [x] Publish to PyPI (`pip install powerpoint-squircles`)
- [ ] SVG/Figma export of the identical geometry, for cross-tool consistency

## License

MIT. The constants and the XML are small enough to embed in your own project.
Please do. A credit is appreciated.
