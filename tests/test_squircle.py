import copy
import io
import pathlib
import re
import sys

import pytest
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from powerpoint_squircles import KINDS, custgeom, set_squircle, squircle_ify
from powerpoint_squircles.geometry import NS

REPO = pathlib.Path(__file__).resolve().parents[1]


def _deck(shape_type, n=3, adj=None):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    for i in range(n):
        sp = s.shapes.add_shape(shape_type, Inches(1 + i * 3), Inches(2), Inches(2.5), Inches(1.5))
        if adj is not None and shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
            sp.adjustments[0] = adj
    return prs


def test_custgeom_well_formed_and_complete():
    root = etree.fromstring(custgeom())
    assert root.tag == f"{{{NS}}}custGeom"
    # 8 Bezier segments (2 per corner), 4 straight edges, 1 path, 1 handle
    assert len(root.findall(f".//{{{NS}}}cubicBezTo")) == 8
    assert len(root.findall(f".//{{{NS}}}lnTo")) == 4
    assert len(root.findall(f".//{{{NS}}}ahXY")) == 1
    assert root.find(f".//{{{NS}}}path").find(f"{{{NS}}}close") is not None


def test_adj_clamped():
    for raw, want in [(-5, 0), (0, 0), (40000, 40000), (99999, 50000)]:
        gd = etree.fromstring(custgeom(raw)).find(f".//{{{NS}}}avLst/{{{NS}}}gd")
        assert gd.get("fmla") == f"val {want}"


def test_set_squircle_replaces_geometry():
    prs = _deck(MSO_SHAPE.RECTANGLE, n=1)
    sp = prs.slides[0].shapes[0]
    set_squircle(sp, 42000)
    spPr = sp._element.spPr
    assert spPr.find(f"{{{NS}}}prstGeom") is None
    assert spPr.find(f"{{{NS}}}custGeom") is not None
    # geometry sits right after xfrm (schema order)
    kids = [etree.QName(c).localname for c in spPr]
    assert kids.index("custGeom") == kids.index("xfrm") + 1


def test_squircle_ify_converts_roundrects_to_the_size_that_looks_the_same():
    prs = _deck(MSO_SHAPE.ROUNDED_RECTANGLE, n=3, adj=0.25)
    assert squircle_ify(prs) == 3
    for sp in prs.slides[0].shapes:
        gd = sp._element.spPr.find(f"{{{NS}}}custGeom/{{{NS}}}avLst/{{{NS}}}gd")
        assert gd.get("fmla") == "val 44643"  # 25% / 0.56


def test_squircle_ify_skips_plain_rects_by_default():
    prs = _deck(MSO_SHAPE.RECTANGLE, n=2)
    assert squircle_ify(prs) == 0
    assert squircle_ify(prs, only_roundrect=False) == 2


def test_roundtrip_saves_and_reopens():
    prs = _deck(MSO_SHAPE.ROUNDED_RECTANGLE, n=2, adj=0.3)
    squircle_ify(prs)
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    prs2 = Presentation(buf)
    n_custom = sum(
        1 for sp in prs2.slides[0].shapes if sp._element.spPr.find(f"{{{NS}}}custGeom") is not None
    )
    assert n_custom == 2


def _canonical(xml: bytes) -> bytes:
    parser = etree.XMLParser(remove_blank_text=True, remove_comments=True)
    return etree.tostring(etree.fromstring(xml, parser), method="c14n")


def test_asset_xml_matches_generated_geometry():
    """assets/squircle_custgeom.xml must stay in sync with custgeom(40000)."""
    asset = (REPO / "assets" / "squircle_custgeom.xml").read_bytes()
    assert _canonical(asset) == _canonical(custgeom(40000).encode())


def test_library_deck_matches_generated_geometry():
    """assets/squircle_library.pptx must stay in sync with custgeom().

    It is a shipped, hand-laid-out deck, so its geometry is a copy of the
    constants like any other. Regenerate it with ``task figures``.
    """
    prs = Presentation(str(REPO / "assets" / "squircle_library.pptx"))
    shapes = [
        sp
        for slide in prs.slides
        for sp in slide.shapes
        if sp._element.spPr.find(f"{{{NS}}}custGeom") is not None
    ]
    kinds = set()
    for sp in shapes:
        cg = copy.deepcopy(sp._element.spPr.find(f"{{{NS}}}custGeom"))
        # the deck's root declares p:/r:, which stay in scope on the subtree
        etree.cleanup_namespaces(cg)
        adj, *adj2 = (
            int(gd.get("fmla").split()[-1]) for gd in cg.findall(f"{{{NS}}}avLst/{{{NS}}}gd")
        )
        # a shape with hard corners names its kind, e.g. "Squircle (round1Rect)"
        named = re.fullmatch(r"Squircle \((\w+)\)", sp.name)
        kind = named[1] if named else "roundRect"
        kinds.add(kind)
        assert _canonical(etree.tostring(cg)) == _canonical(custgeom(adj, kind, *adj2).encode())
    assert kinds == set(KINDS), "the library deck is missing a shape"


def test_readme_images_exist():
    """Relative paths, deliberately: they render on GitHub regardless of the

    repo's name or visibility, which absolute ``raw.githubusercontent.com``
    URLs do not for a private repo. PyPI renders the README standalone and
    needs absolute URLs; ``pyproject.toml`` rewrites them at build time, see
    ``test_pypi_readme_has_no_relative_links``.

    Includes the ``-dark`` halves of the ``<picture>`` pairs: a typo in a
    ``srcset`` is invisible until someone reads the README in the other
    colour scheme, which is exactly when nobody is looking.
    """
    readme = (REPO / "README.md").read_text()
    refs = re.findall(r'(?:src|srcset)="([^"]+)"', readme)
    assert refs, "no images in README.md"
    assert [r for r in refs if r.endswith("-dark.png")], "the dark variants went missing"

    off_repo = [r for r in refs if r.startswith("http")]
    assert off_repo == [], f"these are absolute -- swap back to relative for GitHub: {off_repo}"

    missing = [r for r in refs if not (REPO / r).exists()]
    assert missing == [], missing

    for block in re.findall(r"<picture>(.*?)</picture>", readme, re.S):
        assert "<img src=" in block, "a <picture> with no <img> fallback is blank on PyPI"


@pytest.mark.skipif(sys.platform == "win32", reason="git checkouts may not honour symlinks")
@pytest.mark.parametrize("link", ["CLAUDE.md", ".github/copilot-instructions.md"])
def test_agent_instruction_files_are_symlinks(link):
    """CLAUDE.md and copilot-instructions.md must stay links to AGENTS.md.

    If a checkout materialises them as real files, the three copies drift and
    each agent reads different instructions.
    """
    path = REPO / link
    assert path.is_symlink(), f"{link} is a real file, not a symlink to AGENTS.md"
    assert path.resolve() == (REPO / "AGENTS.md").resolve()


def test_squircle_ify_keeps_an_untouched_roundrects_default_radius():
    """PowerPoint saves a default rounded rectangle with an empty ``avLst``.

    Its radius is then roundRect's own default, 16667 -- not ours. Falling back
    to 40000 once turned every untouched rounded rectangle into a far rounder
    shape while the CLI promised to preserve each shape's look.
    """
    prs = _deck(MSO_SHAPE.ROUNDED_RECTANGLE, n=1)
    assert squircle_ify(prs) == 1
    gd = prs.slides[0].shapes[0]._element.spPr.find(f"{{{NS}}}custGeom/{{{NS}}}avLst/{{{NS}}}gd")
    assert gd.get("fmla") == "val 29762"  # 16.667% / 0.56


def test_pypi_readme_has_no_relative_links():
    """PyPI shows the README on its own, so a relative path there is a dead link.

    ``pyproject.toml`` rewrites them to absolute URLs when the package is built.
    This applies the same substitutions and checks that nothing relative is
    left, so a new image or link in the README cannot slip past them.
    """
    try:
        import tomllib
    except ModuleNotFoundError:  # Python 3.10
        import tomli as tomllib

    hook = tomllib.loads((REPO / "pyproject.toml").read_text())["tool"]["hatch"]["metadata"][
        "hooks"
    ]["fancy-pypi-readme"]
    text = (REPO / "README.md").read_text()
    for sub in hook["substitutions"]:
        text = re.sub(sub["pattern"], sub["replacement"], text)

    refs = re.findall(r'(?:src|srcset)="([^"]+)"', text) + re.findall(r"\]\(([^)]+)\)", text)
    assert refs
    relative = [r for r in refs if not r.startswith(("http://", "https://", "#"))]
    assert relative == [], relative
