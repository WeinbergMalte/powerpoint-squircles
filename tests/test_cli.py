"""The CLI is the package's front door and was its least-covered part.

Everything here is about what the user sees and what lands on disk: the unit
of ``--corner`` (the one flag people get wrong), the ordering of the success
message against the actual write, and the guarantee that a failed save leaves
the input alone.
"""

from __future__ import annotations

import copy
import pathlib
import re
import zipfile

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.presentation import Presentation as PresentationCls
from pptx.util import Inches

from powerpoint_squircles.cli import main
from powerpoint_squircles.geometry import NS

A = f"{{{NS}}}"


def _deck(path, shape=MSO_SHAPE.ROUNDED_RECTANGLE, n=1, adj=0.3):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for i in range(n):
        sp = slide.shapes.add_shape(shape, Inches(1 + i), Inches(1), Inches(3), Inches(2))
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            sp.adjustments[0] = adj
    prs.save(str(path))
    return path


def _adjs(path):
    prs = Presentation(str(path))
    return [
        gd.get("fmla")
        for sp in prs.slides[0].shapes
        if (gd := sp._element.spPr.find(f"{A}custGeom/{A}avLst/{A}gd")) is not None
    ]


def test_default_output_name_and_success_message(tmp_path, capsys):
    src = _deck(tmp_path / "in.pptx")
    assert main([str(src)]) == 0
    out = tmp_path / "in_squircle.pptx"
    assert out.exists()
    assert "converted 1 shape(s)" in capsys.readouterr().out


# ------------------------------------------------------------- --corner ---


@pytest.mark.parametrize(
    ("text", "want"),
    [("40", "val 40000"), ("40%", "val 40000"), ("12.5", "val 12500"), ("0", "val 0")],
)
def test_corner_percent_maps_to_the_drawingml_value(tmp_path, text, want):
    """The old ``--adj 40`` silently meant 0.04% and produced square corners.

    A percentage is the only unit anyone types, so it is the unit the flag
    takes; the 1/1000-% convention stays in the library's ``adj=``.
    """
    src = _deck(tmp_path / "in.pptx")
    assert main([str(src), "--corner", text]) == 0
    assert _adjs(tmp_path / "in_squircle.pptx") == [want]


@pytest.mark.parametrize("bad", ["-1", "51", "40000", "wide", ""])
def test_corner_rejects_nonsense_instead_of_clamping(tmp_path, bad, capsys):
    """``--corner 40000`` is the old unit; it must fail loudly, not clamp."""
    src = _deck(tmp_path / "in.pptx")
    with pytest.raises(SystemExit) as e:
        main([str(src), "--corner", bad])
    assert e.value.code == 2
    assert not (tmp_path / "in_squircle.pptx").exists()


def test_corner_absent_keeps_each_shape_as_round_as_it_looks(tmp_path):
    src = _deck(tmp_path / "in.pptx", n=2, adj=0.14)
    main([str(src)])
    assert _adjs(tmp_path / "in_squircle.pptx") == ["val 25000", "val 25000"]


def test_pills_are_left_alone_unless_a_size_is_asked_for(tmp_path, capsys):
    """The roundest squircle looks like a 28% corner: a pill would become a box."""
    src = _deck(tmp_path / "in.pptx", n=2, adj=0.5)
    main([str(src)])
    out = capsys.readouterr().out
    assert "converted 0 shape(s)" in out
    assert "2 pill(s) left alone" in out
    assert _adjs(tmp_path / "in_squircle.pptx") == []

    main([str(src), "--corner", "50"])
    assert "left alone" not in capsys.readouterr().out
    assert _adjs(tmp_path / "in_squircle.pptx") == ["val 50000", "val 50000"]


# ------------------------------------------------------------ --dry-run ---


def test_dry_run_writes_nothing_and_says_so(tmp_path, capsys):
    src = _deck(tmp_path / "in.pptx")
    before = src.read_bytes()
    assert main([str(src), "--dry-run"]) == 0

    out = capsys.readouterr().out
    assert "would convert 1 shape(s)" in out
    assert "->" not in out
    assert src.read_bytes() == before
    assert list(tmp_path.iterdir()) == [src]


# ------------------------------------------------------- writing safely ---


def test_in_place_overwrites_the_input(tmp_path):
    src = _deck(tmp_path / "in.pptx")
    assert main([str(src), "--in-place"]) == 0
    assert list(tmp_path.iterdir()) == [src]
    assert _adjs(src) == ["val 50000"]


def test_in_place_and_output_are_mutually_exclusive(tmp_path):
    src = _deck(tmp_path / "in.pptx")
    with pytest.raises(SystemExit) as e:
        main([str(src), "--in-place", "-o", str(tmp_path / "x.pptx")])
    assert e.value.code == 2


def test_missing_input_errors(tmp_path):
    with pytest.raises(SystemExit) as e:
        main([str(tmp_path / "nope.pptx")])
    assert e.value.code == 2


def test_a_failed_save_leaves_the_original_deck_intact(tmp_path, monkeypatch, capsys):
    """The reason the write goes through a temp file.

    Under ``--in-place`` the input is the user's only copy, so a save that
    dies part-way must not be what they are left holding.
    """
    src = _deck(tmp_path / "in.pptx")
    before = src.read_bytes()

    def half_write_then_die(self, path):
        pathlib.Path(path).write_bytes(b"truncated")
        raise OSError("disk full")

    monkeypatch.setattr(PresentationCls, "save", half_write_then_die)
    with pytest.raises(SystemExit) as e:
        main([str(src), "--in-place"])
    assert e.value.code == 2
    assert "disk full" in capsys.readouterr().err

    assert src.read_bytes() == before
    assert list(tmp_path.iterdir()) == [src], "the temp file was left behind"


def test_unreadable_input_is_an_error_message_not_a_traceback(tmp_path, capsys):
    (tmp_path / "text.pptx").write_text("not a zip")
    with zipfile.ZipFile(tmp_path / "empty.pptx", "w") as z:
        z.writestr("hello.txt", "no content types")
    for bad in ("text.pptx", "empty.pptx"):
        with pytest.raises(SystemExit) as e:
            main([str(tmp_path / bad)])
        assert e.value.code == 2
        assert "cannot read" in capsys.readouterr().err


def test_missing_output_folder_is_an_error_message(tmp_path, capsys):
    src = _deck(tmp_path / "in.pptx")
    with pytest.raises(SystemExit):
        main([str(src), "-o", str(tmp_path / "nope" / "out.pptx")])
    assert "no such folder" in capsys.readouterr().err


def _main_type(path):
    """The content type of the presentation part, which PowerPoint checks."""
    with zipfile.ZipFile(path) as z:
        types = z.read("[Content_Types].xml").decode()
    override = next(o for o in re.findall(r"<Override [^>]*>", types) if "/presentation.xml" in o)
    return re.search(r'ContentType="([^"]+)"', override)[1]


def test_templates_convert_and_stay_templates(tmp_path):
    """python-pptx refuses a .potx, the very file --layouts is for."""
    deck = _deck_with_roundrect_on_layout(tmp_path / "in.pptx")
    template = tmp_path / "in.potx"
    with zipfile.ZipFile(deck) as src, zipfile.ZipFile(template, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "[Content_Types].xml":
                data = data.replace(b"presentation.main+xml", b"template.main+xml")
            dst.writestr(name, data)
    assert _main_type(template).endswith("template.main+xml")

    main([str(template), "--layouts"])
    assert _main_type(tmp_path / "in_squircle.potx").endswith("template.main+xml")

    main([str(template), "--layouts", "-o", str(tmp_path / "out.pptx")])
    layout = Presentation(str(tmp_path / "out.pptx")).slide_masters[0].slide_layouts[6]
    assert list(layout.shapes._spTree.iter(f"{A}custGeom"))


def test_a_deck_with_macros_keeps_its_extension(tmp_path, capsys):
    src = _deck(tmp_path / "in.pptx")
    with pytest.raises(SystemExit):
        main([str(src), "-o", str(tmp_path / "out.pptm")])
    assert "macros" in capsys.readouterr().err


def test_success_is_not_announced_before_the_file_exists(tmp_path, capsys, monkeypatch):
    src = _deck(tmp_path / "in.pptx")
    monkeypatch.setattr(PresentationCls, "save", lambda self, path: (_ for _ in ()).throw(OSError))
    with pytest.raises(SystemExit):
        main([str(src)])
    assert capsys.readouterr().out == ""


# ---------------------------------------------------------------- scopes ---


def test_all_rects_flag(tmp_path):
    src = _deck(tmp_path / "in.pptx", shape=MSO_SHAPE.RECTANGLE, n=2)
    main([str(src)])
    assert _adjs(tmp_path / "in_squircle.pptx") == []
    main([str(src), "--all-rects", "-o", str(tmp_path / "all.pptx")])
    assert len(_adjs(tmp_path / "all.pptx")) == 2


def test_all_rects_leaves_text_boxes_placeholders_and_pictures_alone(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # has a title placeholder
    box = (Inches(1), Inches(1), Inches(2), Inches(1))
    slide.shapes.add_textbox(*box)
    hero = pathlib.Path(__file__).resolve().parents[1] / "assets" / "hero.png"
    slide.shapes.add_picture(str(hero), *box)
    title = slide.shapes.title
    title.left, title.top, title.width, title.height = box
    title._element.spPr.append(title._element.spPr.makeelement(f"{A}prstGeom", {"prst": "rect"}))
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *box)
    rect.name = "drawn"
    prs.save(str(tmp_path / "in.pptx"))

    main([str(tmp_path / "in.pptx"), "--all-rects", "--in-place"])
    shapes = Presentation(str(tmp_path / "in.pptx")).slides[0].shapes
    converted = [s.name for s in shapes if s._element.spPr.find(f"{A}custGeom") is not None]
    assert converted == ["drawn"]


def _deck_with_roundrect_on_layout(path):
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    scratch = prs.slides.add_slide(prs.slide_layouts[6])
    sp = scratch.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1)
    )
    layout = prs.slide_masters[0].slide_layouts[6]
    layout.shapes._spTree.append(copy.deepcopy(sp._element))
    scratch.shapes._spTree.remove(sp._element)
    prs.save(str(path))
    return path


def test_shapes_hiding_in_layouts_are_reported_not_silently_skipped(tmp_path, capsys):
    src = _deck_with_roundrect_on_layout(tmp_path / "in.pptx")
    main([str(src)])
    out = capsys.readouterr().out
    assert "converted 0 shape(s)" in out
    assert "1 in layouts left untouched" in out
    assert "--layouts" in out


def test_layouts_flag_converts_them(tmp_path, capsys):
    src = _deck_with_roundrect_on_layout(tmp_path / "in.pptx")
    main([str(src), "--layouts"])
    out = capsys.readouterr().out
    assert "converted 1 shape(s) (1 in layouts)" in out
    assert "left untouched" not in out


def test_version_flag(capsys):
    from powerpoint_squircles import __version__

    with pytest.raises(SystemExit) as e:
        main(["--version"])
    assert e.value.code == 0
    assert __version__ in capsys.readouterr().out
