"""End-to-end guard on the single-page generator in ``index.html``.

The page reimplements the geometry in JavaScript so it can run with no build
step and no dependencies. That duplication is the risk: the two copies can
drift silently. These tests execute the page's *actual* script in Node, then
validate what it produces with python-pptx -- so a change to either side that
breaks the correspondence fails the build.

Skipped when Node is unavailable.
"""

from __future__ import annotations

import json
import pathlib
import re
import shutil
import subprocess
import zipfile

import pytest
from lxml import etree

from powerpoint_squircles.geometry import DEFAULT_ADJ, KINDS, LOOKALIKE, PRESET_DEFAULTS, custgeom

REPO = pathlib.Path(__file__).resolve().parents[1]
INDEX = REPO / "index.html"

pytestmark = pytest.mark.skipif(shutil.which("node") is None, reason="node not installed")

# Just enough DOM for the page's load-time render() and event wiring to run.
# Elements are memoised per id and record setAttribute, so tests can read back
# what the page actually drew.
DOM_SHIM = """
const _store = {};
const _el = (id) => (_store[id] ??= {
  attrs: {},
  setAttribute(k, v) { this.attrs[k] = String(v); },
  addEventListener() {}, click() {}, remove() {},
  textContent: "", value: "40", style: {},
});
globalThis.__els = _store;
globalThis.document = {
  getElementById: _el, createElement: _el,
  querySelectorAll: () => [],
  documentElement: { setAttribute() {}, removeAttribute() {} },
  body: { appendChild() {} },
};
globalThis.localStorage = { getItem: () => null, setItem() {}, removeItem() {} };
// node >= 21 exposes `navigator` as a getter-only global
Object.defineProperty(globalThis, "navigator", {
  value: { clipboard: { writeText: async () => {} } },
  configurable: true, writable: true,
});
globalThis.URL.createObjectURL = () => "blob:stub";
globalThis.URL.revokeObjectURL = () => {};
"""


def _page_script() -> str:
    """Every inline script on the page, in document order.

    The page carries two: an early one in <head> that applies the stored theme
    before first paint, and the main one at the end of <body>.
    """
    html = INDEX.read_text(encoding="utf-8")
    blocks = re.findall(r"<script>(.*?)</script>", html, re.S)
    assert blocks, "no inline script found in index.html"
    return "\n".join(blocks)


def _run_node(tail: str, tmp_path: pathlib.Path) -> str:
    js = tmp_path / "page.mjs"
    js.write_text(DOM_SHIM + _page_script() + tail, encoding="utf-8")
    out = subprocess.run(
        ["node", str(js)], capture_output=True, text=True, timeout=60, cwd=tmp_path
    )
    assert out.returncode == 0, f"node failed:\n{out.stderr}"
    return out.stdout


def _norm(xml: str) -> str:
    """Compare geometry ignoring namespace-declaration placement."""
    xml = re.sub(r'\sxmlns:\w+="[^"]*"', "", xml)
    return re.sub(r"\s+", " ", xml).strip()


@pytest.mark.parametrize("adj", [0, 16667, DEFAULT_ADJ, 42000, 50000])
def test_js_custgeom_matches_python(adj, tmp_path):
    out = _run_node(f"\nconsole.log(JSON.stringify(custGeom({adj}, true)));", tmp_path)
    assert _norm(json.loads(out)) == _norm(custgeom(adj))


@pytest.mark.parametrize("adjs", [(0, 25000), (40000, 0), (99999, 16667)])
@pytest.mark.parametrize("kind", [k for k in KINDS if len(PRESET_DEFAULTS[k]) == 2])
def test_js_custgeom_matches_python_for_two_corner_sizes(kind, adjs, tmp_path):
    a1, a2 = adjs
    out = _run_node(
        f'\nconsole.log(JSON.stringify(custGeom({a1}, true, "{kind}", {a2})));', tmp_path
    )
    assert _norm(json.loads(out)) == _norm(custgeom(a1, kind, a2))


def test_js_custgeom_matches_python_for_one_rounded_corner(tmp_path):
    out = _run_node('\nconsole.log(JSON.stringify(custGeom(40000, true, "round1Rect")));', tmp_path)
    assert _norm(json.loads(out)) == _norm(custgeom(40000, "round1Rect"))


def test_second_slide_has_every_mixed_shape_and_its_mirror(tmp_path):
    pptx = pytest.importorskip("pptx")
    from powerpoint_squircles.geometry import NS

    _run_node(
        """
const fs = await import("node:fs");
fs.writeFileSync("out.pptx", Buffer.from(await zipStored(pptxParts(42000)).arrayBuffer()));
""",
        tmp_path,
    )
    found = [
        (s.name, _norm(etree.tostring(cg).decode()), s._element.spPr.find(f"{{{NS}}}xfrm"))
        for s in pptx.Presentation(str(tmp_path / "out.pptx")).slides[1].shapes
        if (cg := s._element.spPr.find(f"{{{NS}}}custGeom")) is not None
    ]
    want = [
        ("round1Rect", 42000, None, None),
        ("round2SameRect", 42000, 0, None),
        ("round2DiagRect", 42000, 0, None),
        ("snipRoundRect", 42000, 16667, None),
        ("round1Rect", 42000, None, "1"),
        ("round2SameRect", 0, 42000, None),
        ("round2DiagRect", 0, 42000, None),
        ("snipRoundRect", 42000, 16667, "1"),
    ]
    assert [(name, xml, xfrm.get("flipH")) for name, xml, xfrm in found] == [
        (f"Squircle ({k})", _norm(custgeom(a1, k, a2)), flip) for k, a1, a2, flip in want
    ]


def test_js_clamps_adj_like_python(tmp_path):
    out = _run_node(
        "\nconsole.log(JSON.stringify([custGeom(-5, true), custGeom(99999, true)]));", tmp_path
    )
    low, high = json.loads(out)
    assert _norm(low) == _norm(custgeom(0))
    assert _norm(high) == _norm(custgeom(50000))


def test_generated_pptx_is_a_valid_package(tmp_path):
    _run_node(
        """
const fs = await import("node:fs");
const buf = Buffer.from(await zipStored(pptxParts(40000)).arrayBuffer());
fs.writeFileSync("out.pptx", buf);
console.log(buf.length);
""",
        tmp_path,
    )
    path = tmp_path / "out.pptx"
    assert path.exists()

    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None, "zip is corrupt"
        assert all(i.compress_type == zipfile.ZIP_STORED for i in z.infolist())
        names = set(z.namelist())
        for part in z.namelist():
            if part.endswith((".xml", ".rels")):
                etree.fromstring(z.read(part))  # raises if malformed

    assert "[Content_Types].xml" in names
    assert "ppt/slides/slide1.xml" in names
    assert "ppt/theme/theme1.xml" in names


def test_generated_pptx_opens_with_python_pptx(tmp_path):
    """The decisive check: an independent OOXML reader accepts the output."""
    pptx = pytest.importorskip("pptx")

    _run_node(
        """
const fs = await import("node:fs");
fs.writeFileSync("out.pptx", Buffer.from(await zipStored(pptxParts(42000)).arrayBuffer()));
""",
        tmp_path,
    )

    prs = pptx.Presentation(str(tmp_path / "out.pptx"))
    assert len(prs.slides) == 2
    shapes = prs.slides[0].shapes

    from powerpoint_squircles.geometry import NS

    custgeoms = [
        cg for s in shapes if (cg := s._element.spPr.find(f"{{{NS}}}custGeom")) is not None
    ]
    assert len(custgeoms) == 2, "expected two squircles on the comparison slide"

    for cg in custgeoms:
        assert len(cg.findall(f".//{{{NS}}}cubicBezTo")) == 8
        assert len(cg.findall(f".//{{{NS}}}lnTo")) == 4
        assert len(cg.findall(f".//{{{NS}}}ahXY")) == 1, "adjustment handle missing"
        assert _norm(etree.tostring(cg).decode()) == _norm(custgeom(42000))


def test_comparison_slide_pairs_each_squircle_with_powerpoints_own_roundrect(tmp_path):
    """The slide's whole point is PowerPoint drawing both shapes itself.

    The grey shapes must be the `roundRect` *preset* -- not geometry we
    supply -- at the size that looks as round as the squircle. At equal values
    the squircle just looks like a smaller corner, and the curve goes unnoticed.
    """
    pptx = pytest.importorskip("pptx")
    from powerpoint_squircles.geometry import NS

    _run_node(
        """
const fs = await import("node:fs");
fs.writeFileSync("out.pptx", Buffer.from(await zipStored(pptxParts(31000)).arrayBuffer()));
""",
        tmp_path,
    )

    shapes = pptx.Presentation(str(tmp_path / "out.pptx")).slides[0].shapes
    squircles, roundrects = [], []
    for s in shapes:
        sp_pr = s._element.spPr
        if sp_pr.find(f"{{{NS}}}custGeom") is not None:
            squircles.append(s)
        prst = sp_pr.find(f"{{{NS}}}prstGeom")
        if prst is not None and prst.get("prst") == "roundRect":
            roundrects.append(prst)

    assert len(squircles) == 2
    assert len(roundrects) == 2, "grey shapes must be PowerPoint's own roundRect preset"

    for prst in roundrects:
        gd = prst.find(f"{{{NS}}}avLst/{{{NS}}}gd")
        assert gd is not None and gd.get("fmla") == f"val {31000 * LOOKALIKE:.0f}"

    # each squircle is paired with a roundRect of the same box size
    sizes = lambda els: sorted(  # noqa: E731
        (int(e.find(f"{{{NS}}}ext").get("cx")), int(e.find(f"{{{NS}}}ext").get("cy"))) for e in els
    )
    sq_boxes = sizes([s._element.spPr.find(f"{{{NS}}}xfrm") for s in squircles])
    rr_boxes = sizes([p.getparent().find(f"{{{NS}}}xfrm") for p in roundrects])
    assert sq_boxes == rr_boxes


def test_comparison_slide_explains_itself(tmp_path):
    """A downloaded deck should make sense without the web page."""
    pptx = pytest.importorskip("pptx")

    _run_node(
        """
const fs = await import("node:fs");
fs.writeFileSync("out.pptx", Buffer.from(await zipStored(pptxParts(40000)).arrayBuffer()));
""",
        tmp_path,
    )

    text = " ".join(
        s.text_frame.text
        for s in pptx.Presentation(str(tmp_path / "out.pptx")).slides[0].shapes
        if s.has_text_frame
    )
    assert "squircle" in text.lower()
    assert "rounded rectangle" in text.lower()
    assert "40%" in text, "the slide should state the corner size it was generated at"
    assert "yellow diamond" in text, "should explain the adjustment handle"
    assert "github.com/WeinbergMalte/powerpoint-squircles" in text


def test_zip_central_directory_is_self_consistent(tmp_path):
    """Regression: cd_size was once computed after the EOCD had advanced the
    write cursor, overstating it by 12 bytes and corrupting the archive."""
    out = _run_node(
        """
const b = new Uint8Array(await zipStored(pptxParts(40000)).arrayBuffer());
const dv = new DataView(b.buffer);
let eocd = -1;
for (let i = b.length - 22; i >= 0; i--) {
  if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
}
console.log(JSON.stringify({
  eocd, cdSize: dv.getUint32(eocd + 12, true), cdOff: dv.getUint32(eocd + 16, true),
  total: b.length,
}));
""",
        tmp_path,
    )
    z = json.loads(out)
    assert z["cdOff"] + z["cdSize"] == z["eocd"]
    assert z["eocd"] + 22 == z["total"]


def test_svg_path_is_closed_and_within_bounds(tmp_path):
    out = _run_node("\nconsole.log(JSON.stringify(svgPath(300, 200, 40000)));", tmp_path)
    d = json.loads(out)
    assert d.startswith("M") and d.rstrip().endswith("Z")
    coords = [float(v) for v in re.findall(r"-?\d+\.?\d*", d)]
    assert min(coords) >= -0.001
    assert max(coords) <= 300.001


@pytest.mark.parametrize("pct,expect", [(0, 0.0), (16.5, 21.78), (40, 52.8), (50, 66.0)])
def test_preview_pairs_look_equally_round(pct, expect, tmp_path):
    """The grey preview is the circle closest to the squircle beside it."""
    out = _run_node(
        f"""
document.getElementById("adj").value = "{pct}";
render();
const rect = globalThis.__els["rect-wide"].attrs;
const d = globalThis.__els["path-wide"].attrs.d;
console.log(JSON.stringify({{
  rx: parseFloat(rect.rx), ry: parseFloat(rect.ry),
  pathR: parseFloat(d.match(/^M([0-9.]+),/)[1]),
}}));
""",
        tmp_path,
    )
    got = json.loads(out)
    # the wide preview is 210x132, so the shorter side is 132
    assert got["pathR"] == pytest.approx(expect, abs=0.002)
    assert got["rx"] == pytest.approx(got["pathR"] * LOOKALIKE, abs=0.002)
    assert got["ry"] == got["rx"]


def test_link_preview_image_exists():
    """Crawlers need an absolute URL, so a wrong path would go unnoticed here."""
    html = INDEX.read_text(encoding="utf-8")
    base = re.search(r'property="og:url" content="([^"]+)"', html)[1]
    image = re.search(r'property="og:image" content="([^"]+)"', html)[1]
    assert image.startswith(base)
    assert (REPO / image.removeprefix(base)).is_file()


def test_page_is_self_contained():
    """No CDN, no external stylesheet, no remote image: the page must work
    from file:// and from GitHub Pages without fetching anything.

    Ordinary <a href> links to the repo are fine -- those are navigation, not
    resources the page loads.
    """
    html = INDEX.read_text(encoding="utf-8")

    assert "<script src=" not in html, "external script"
    assert "<link " not in html, "external <link> (stylesheet, preload, icon)"
    assert "@import" not in html, "CSS @import"

    for m in re.finditer(r'src="(https?:)?//[^"]*"', html):
        pytest.fail(f"remote resource: {m.group(0)}")
    for m in re.finditer(r"url\(\s*['\"]?https?:", html):
        pytest.fail(f"remote CSS url(): {m.group(0)}")

    # the only external references may be anchor hrefs
    for m in re.finditer(r'href="https?://[^"]*"', html):
        span = html[max(0, m.start() - 200) : m.start()]
        assert span.rfind("<a") > span.rfind(">"), f"non-anchor external href: {m.group(0)}"
