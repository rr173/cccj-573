"""Tests for `pptx.assembly`.

These are end-to-end tests: small ``.pptx`` packages are built on disk, assembled, and the
result is reopened with python-pptx (and inspected at the ZIP level) to confirm the contract
described by the module.
"""

from __future__ import annotations

import io
import os
import shutil
import zipfile

import pytest
from lxml import etree
from PIL import Image

from pptx import Presentation
from pptx.assembly import AssemblyReport, LinkFailure, assemble, assemble_presentation
from pptx.util import Emu, Inches

# -- relationship attributes that name a package target --
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_VML_NS = "urn:schemas-microsoft-com:office:office"
_REL_ATTRS = {f"{{{_REL_NS}}}{n}" for n in ("id", "embed", "link", "pict", "href")}
_REL_ATTRS.add(f"{{{_VML_NS}}}relid")


# ---------------------------------------------------------------------------
# fixture builders
# ---------------------------------------------------------------------------


def _png(color: str, size=(24, 24)) -> bytes:
    stream = io.BytesIO()
    Image.new("RGB", size, color).save(stream, format="PNG")
    return stream.getvalue()


def _agenda_deck(path, picture_kind="png", agenda=True, extra_page=True):
    """Build a four-page deck whose first page has click-buttons.

    page 1: agenda with two buttons (-> page 2, page 3)
    page 2: title-only page carrying a picture
    page 3: title page
    page 4: plain text page with a "back" button (-> page 1)
    """
    prs = Presentation()
    agenda_slide = prs.slides.add_slide(prs.slide_layouts[6])
    buttons = []
    for index in range(2):
        button = agenda_slide.shapes.add_shape(
            1, Inches(0.5 + index * 2), Inches(0.5), Inches(1.5), Inches(0.7)
        )
        button.text_frame.text = f"button {index + 1}"
        buttons.append(button)

    picture_slide = prs.slides.add_slide(prs.slide_layouts[5])
    picture_slide.shapes.title.text = "picture page"
    if picture_kind is not None:
        picture_slide.shapes.add_picture(
            io.BytesIO(_png("red")), Inches(1), Inches(2), Inches(1), Inches(1)
        )

    third_slide = prs.slides.add_slide(prs.slide_layouts[0])
    third_slide.shapes.title.text = "third page"

    if extra_page:
        fourth_slide = prs.slides.add_slide(prs.slide_layouts[6])
        textbox = fourth_slide.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
        textbox.text_frame.text = "fourth page"
        back = fourth_slide.shapes.add_shape(1, Inches(5), Inches(5), Inches(1), Inches(1))
        back.text_frame.text = "back"
        back.click_action.target_slide = agenda_slide

    if agenda:
        buttons[0].click_action.target_slide = picture_slide
        buttons[1].click_action.target_slide = third_slide

    prs.save(path)
    return path


def _theme_deck(path, accent: str, picture_color: str, title: str):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = title
    slide.shapes.add_picture(
        io.BytesIO(_png(picture_color)), Inches(1), Inches(2), Inches(1), Inches(1)
    )
    prs.save(path)
    _recolor_theme(path, accent)
    return path


def _recolor_theme(path, accent):
    """Rewrite ``theme1.xml`` in `path` so accent-1 has the given ``srgbClr``."""
    temp = path + ".tmp"
    import re

    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(
        temp, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/theme/theme1.xml":
                text = data.decode()
                text = re.sub(
                    r'(<a:accent1>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}',
                    r"\g<1>" + accent,
                    text,
                    count=1,
                )
                data = text.encode()
            zout.writestr(info, data)
    shutil.move(temp, path)


def _corrupt(path, member, mode):
    """Rewrite the ZIP at `path` with `member` damaged according to `mode`."""
    temp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(
        temp, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == member:
                if mode == "truncate":
                    data = data[: max(1, len(data) // 2)]
                elif mode == "crc":
                    buffer = bytearray(data)
                    buffer[len(buffer) // 2] ^= 0xFF
                    data = bytes(buffer)
                elif mode == "xml":
                    data = b"<broken><not-closed>"
                else:  # pragma: no cover
                    raise ValueError(mode)
            zout.writestr(info, data)
    shutil.move(temp, path)


def _truncate_zip(path, fraction=3):
    with open(path, "rb") as f:
        data = f.read()
    with open(path, "wb") as f:
        f.write(data[: len(data) // fraction])


def _slide_partname_for_page(path, page):
    with zipfile.ZipFile(path) as z:
        pres = etree.fromstring(z.read("ppt/presentation.xml"))
        rels = etree.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    rel_target_by_id = {}
    for rel in rels:
        rel_target_by_id[rel.get("Id")] = rel.get("Target")
    ids = pres.findall(
        "{http://schemas.openxmlformats.org/presentationml/2006/main}sldIdLst/"
        "{http://schemas.openxmlformats.org/presentationml/2006/main}sldId"
    )
    target = rel_target_by_id[ids[page - 1].get(f"{{{_REL_NS}}}id")]
    return "ppt/" + target


def _out(path):
    if os.path.exists(path):
        os.remove(path)
    return path


def _dump_report(report: AssemblyReport):
    return report.to_dict()


def _audit(path):
    """Return a list of structural problems in the assembled package."""
    problems = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        for name in sorted(names):
            if not name.endswith(".rels"):
                continue
            base = name.replace("_rels/", "").rsplit(".rels", 1)[0]
            base_dir = base.rsplit("/", 1)[0] if "/" in base else ""
            root = etree.fromstring(z.read(name))
            for rel in root:
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                resolved = os.path.normpath(os.path.join(base_dir, target)).replace("\\", "/")
                if resolved.startswith("/"):
                    resolved = resolved[1:]
                if resolved not in names:
                    problems.append(f"{name}: missing target {target}")
        for name in sorted(names):
            if not name.endswith(".xml"):
                continue
            try:
                root = etree.fromstring(z.read(name))
            except etree.XMLSyntaxError as e:  # pragma: no cover - failure detail
                problems.append(f"{name}: {e}")
                continue
            refs = set()
            for node in root.iter():
                for attr in _REL_ATTRS:
                    if node.get(attr):
                        refs.add(node.get(attr))
            if not refs:
                continue
            rels_name = (
                f"{name.rsplit('/', 1)[0]}/_rels/{name.rsplit('/', 1)[1]}.rels"
                if "/" in name
                else f"_rels/{name}.rels"
            )
            if rels_name not in names:
                problems.append(f"{name}: has references but no rels part")
                continue
            ids = {rel.get("Id") for rel in etree.fromstring(z.read(rels_name))}
            for ref in sorted(refs - ids):
                problems.append(f"{name}: dangling {ref}")
    return problems


def _jump_targets(prs, slide):
    """Return `[(shape_name, output_slide_number), ...]` for internal jumps on `slide`."""
    result = []
    for shape in slide.shapes:
        target = shape.click_action.target_slide
        if target is None:
            continue
        result.append((shape.name, prs.slides.index(target) + 1))
    return result


# ---------------------------------------------------------------------------
# tests
# ---------------------------------------------------------------------------


class DescribeAssemblePresentation:
    def it_assembles_selected_pages_in_selection_order(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"src": src}, [("src", 3), ("src", 1), ("src", 4)], out
        )

        assert report.written is True
        assert [(p.source, p.page) for p in report.delivered] == [
            ("src", 3),
            ("src", 1),
            ("src", 4),
        ]
        prs = Presentation(out)
        assert len(prs.slides) == 3
        assert prs.slides[0].shapes.title.text == "third page"
        assert prs.slides[1].shapes[0].text_frame.text == "button 1"
        assert "fourth page" in [
            shape.text_frame.text for shape in prs.slides[2].shapes if shape.has_text_frame
        ]

    def it_keeps_text_shapes_pictures_and_editable_content(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        assemble_presentation({"src": src}, [("src", 1), ("src", 2)], out)

        prs = Presentation(out)
        picture_slide = prs.slides[1]
        picture = next(shape for shape in picture_slide.shapes if shape.shape_type == 13)
        assert picture.image.size == (24, 24)
        assert picture.image.content_type == "image/png"
        # -- the page is fully editable: the title text-frame still works --
        picture_slide.shapes.title.text = "edited"
        assert picture_slide.shapes.title.text == "edited"

    def it_carries_layout_master_and_theme_effects(self, tmp_path):
        src = _theme_deck(str(tmp_path / "src.pptx"), "FF0000", "red", "theme page")
        out = _out(str(tmp_path / "out.pptx"))

        assemble_presentation({"src": src}, [("src", 1)], out)

        prs = Presentation(out)
        slide = prs.slides[0]
        assert slide.shapes.title.text == "theme page"
        # -- inherited placeholder position from the layout --
        assert slide.shapes.title.left == Emu(457200)
        assert slide.shapes.title.width == Emu(8229600)
        with zipfile.ZipFile(out) as z:
            theme_name = next(n for n in z.namelist() if n.startswith("ppt/theme/"))
            theme_xml = z.read(theme_name).decode()
        assert 'accent1><a:srgbClr val="FF0000"' in theme_xml.replace("\n", "")

    def it_keeps_each_sources_theme_and_picture_distinct(self, tmp_path):
        src_a = _theme_deck(str(tmp_path / "a.pptx"), "FF0000", "red", "A")
        src_b = _theme_deck(str(tmp_path / "b.pptx"), "00FF00", "green", "B")
        out = _out(str(tmp_path / "out.pptx"))

        assemble_presentation({"A": src_a, "B": src_b}, [("A", 1), ("B", 1)], out)

        prs = Presentation(out)
        assert [slide.shapes.title.text for slide in prs.slides] == ["A", "B"]
        images = [
            shape.image.blob
            for slide in prs.slides
            for shape in slide.shapes
            if shape.shape_type == 13
        ]
        assert images[0] != images[1]
        with zipfile.ZipFile(out) as z:
            themes = sorted(n for n in z.namelist() if n.startswith("ppt/theme/"))
            assert len(themes) == 2
            accents = {
                n: z.read(n).decode().replace("\n", "").split("<a:accent1>")[1][:40]
                for n in themes
            }
        assert any("FF0000" in value for value in accents.values())
        assert any("00FF00" in value for value in accents.values())

    def it_points_jumps_at_the_target_pages_output_position(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        assemble_presentation({"src": src}, [("src", 3), ("src", 1), ("src", 2)], out)

        prs = Presentation(out)
        # -- output page 2 is source page 1 (the agenda); its buttons must reach output
        # -- pages 3 (source page 2) and 1 (source page 3), in selection order.
        assert _jump_targets(prs, prs.slides[1]) == [
            ("Rectangle 1", 3),
            ("Rectangle 2", 1),
        ]

    def it_keeps_a_valid_jump_when_a_sibling_target_is_rejected(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        _corrupt(src, "ppt/media/image1.png", "truncate")
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"src": src}, [("src", 1), ("src", 2), ("src", 3)], out
        )

        assert [(p.source, p.page) for p in report.delivered] == [
            ("src", 1),
            ("src", 3),
        ]
        rejected = report.rejected[0]
        assert (rejected.source, rejected.page) == ("src", 2)
        assert rejected.member == "/ppt/media/image1.png"
        assert "truncated" in rejected.reason or "decoded" in rejected.reason

        prs = Presentation(out)
        assert _jump_targets(prs, prs.slides[0]) == [("Rectangle 2", 2)]
        failures = report.link_failures
        assert len(failures) == 1
        failure = failures[0]
        assert (failure.source, failure.page) == ("src", 1)
        assert failure.shape == "Rectangle 1"
        assert failure.target == "page 2"

    def it_reports_a_jump_to_a_page_that_was_rejected(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        slide_member = _slide_partname_for_page(src, 2)
        _corrupt(src, slide_member, "xml")
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"src": src}, [("src", 1), ("src", 2), ("src", 3)], out
        )

        assert [p.page for p in report.delivered] == [1, 3]
        assert [(f.page, f.shape, f.target) for f in report.link_failures] == [
            (1, "Rectangle 1", "page 2")
        ]
        prs = Presentation(out)
        assert _jump_targets(prs, prs.slides[0]) == [("Rectangle 2", 2)]

    def it_reports_a_jump_to_an_unselected_page(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"src": src}, [("src", 1)], out)

        assert report.written is True
        assert [(f.source, f.page, f.shape, f.target) for f in report.link_failures] == [
            ("src", 1, "Rectangle 1", "page 2"),
            ("src", 1, "Rectangle 2", "page 3"),
        ]
        prs = Presentation(out)
        assert _jump_targets(prs, prs.slides[0]) == []

    def it_rejects_only_the_pages_that_depend_on_a_corrupt_member(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        _corrupt(src, "ppt/media/image1.png", "crc")
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"src": src}, [("src", 1), ("src", 3), ("src", 2)], out
        )

        assert [p.page for p in report.delivered] == [1, 3]
        assert [p.page for p in report.rejected] == [2]
        assert report.rejected[0].reference == "/ppt/media/image1.png"

    def it_rejects_a_page_whose_slide_xml_does_not_parse(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        slide_member = _slide_partname_for_page(src, 2)
        _corrupt(src, slide_member, "xml")
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"src": src}, [("src", 2), ("src", 3)], out)

        assert [p.page for p in report.delivered] == [3]
        rejected = report.rejected[0]
        assert rejected.page == 2
        assert rejected.member == "/" + slide_member
        assert "parse" in rejected.reason.lower()

    def it_rejects_a_page_whose_layout_is_truncated(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        _corrupt(src, "ppt/slideLayouts/slideLayout7.xml", "truncate")
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"src": src}, [("src", 1), ("src", 3)], out)

        assert [p.page for p in report.delivered] == [3]
        rejected = report.rejected[0]
        assert rejected.page == 1
        assert rejected.member == "/ppt/slideLayouts/slideLayout7.xml"
        assert "parse" in rejected.reason.lower()

    def it_reports_a_source_whose_zip_directory_is_unreadable(self, tmp_path):
        good = _agenda_deck(str(tmp_path / "good.pptx"))
        bad = str(tmp_path / "bad.pptx")
        shutil.copyfile(good, bad)
        _truncate_zip(bad)
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"good": good, "bad": bad}, [("bad", 1), ("good", 3)], out
        )

        assert [(p.source, p.page) for p in report.delivered] == [("good", 3)]
        problem = report.source_problems[0]
        assert problem.source == "bad"
        assert "ZIP" in problem.reason
        assert report.written is True

    def it_returns_only_a_report_when_nothing_can_be_delivered(self, tmp_path):
        bad = _agenda_deck(str(tmp_path / "bad.pptx"))
        _truncate_zip(bad)
        out = str(tmp_path / "never_written.pptx")

        report = assemble_presentation({"bad": bad}, [("bad", 1), ("bad", 2)], out)

        assert report.written is False
        assert report.delivered == []
        assert [p.source for p in report.source_problems] == ["bad", "bad"] or [
            p.source for p in report.source_problems
        ] == ["bad"]
        assert not os.path.exists(out)

    def it_leaves_the_source_untouched_and_stays_usable(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        with open(src, "rb") as f:
            before = f.read()

        out1 = _out(str(tmp_path / "out1.pptx"))
        assemble_presentation({"src": src}, [("src", 1), ("src", 3)], out1)
        with open(src, "rb") as f:
            assert f.read() == before

        bad = str(tmp_path / "bad.pptx")
        shutil.copyfile(_agenda_deck(str(tmp_path / "x.pptx")), bad)
        _truncate_zip(bad)
        bad_out = str(tmp_path / "bad_out.pptx")
        assemble_presentation({"bad": bad}, [("bad", 1)], bad_out)

        out2 = _out(str(tmp_path / "out2.pptx"))
        report = assemble_presentation({"src": src}, [("src", 4)], out2)
        assert report.written is True
        assert [p.page for p in report.delivered] == [4]

    def it_rejects_a_macro_enabled_source(self, tmp_path):
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        path = str(tmp_path / "macro.pptm")
        prs.save(path)
        _swap_main_content_type(path)
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"m": path}, [("m", 1)], out)

        assert report.written is False
        assert "macro" in report.source_problems[0].reason
        assert not os.path.exists(out)

    def it_rejects_sources_with_different_canvas_sizes(self, tmp_path):
        src_a = _agenda_deck(str(tmp_path / "a.pptx"))
        src_b = _agenda_deck(str(tmp_path / "b.pptx"))
        _resize_canvas(src_b, Emu(12192000), Emu(6858000))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"A": src_a, "B": src_b}, [("A", 1), ("B", 1)], out
        )

        assert [p.source for p in report.delivered] == ["A"]
        assert report.rejected[0].source == "B"
        assert "canvas" in report.rejected[0].reason
        prs = Presentation(out)
        assert (prs.slide_width, prs.slide_height) == (9144000, 6858000)

    def it_requires_the_output_path_not_to_exist(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = str(tmp_path / "out.pptx")
        open(out, "wb").close()

        with pytest.raises(FileExistsError):
            assemble_presentation({"src": src}, [("src", 1)], out)

    def it_rejects_selecting_the_same_source_page_twice(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = str(tmp_path / "out.pptx")

        with pytest.raises(ValueError):
            assemble_presentation({"src": src}, [("src", 1), ("src", 1)], out)

    def it_accepts_a_sequence_of_name_path_pairs_and_mapping_selections(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            [("src", src)], [{"source": "src", "page": 3}], out
        )

        assert [p.page for p in report.delivered] == [3]

    def it_reports_a_selection_naming_an_unknown_source(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"src": src}, [("nope", 1), ("src", 3)], out)

        assert [p.source for p in report.delivered] == ["src"]
        assert report.source_problems[0].source == "nope"

    def it_offers_a_short_alias(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble({"src": src}, [("src", 3)], out)

        assert report.written is True
        assert len(Presentation(out).slides) == 1

    def it_returns_a_report_object_with_convenience_fields(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"src": src}, [("src", 1), ("src", 2)], out)

        assert isinstance(report, AssemblyReport)
        assert report.ok is False  # -- page 2's jump to unselected page 3 is reported --
        assert report.rejected == []
        assert report.delivered[0].output_page == 1
        assert report["output_path"] == out

    def it_reports_a_link_failure_as_a_value_object(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"src": src}, [("src", 1)], out)

        failure = report.link_failures[0]
        assert isinstance(failure, LinkFailure)
        assert failure.shape_id == 2
        assert failure.member == "/ppt/slides/slide1.xml"

    def it_keeps_a_jump_between_two_sources_out_of_the_output(self, tmp_path):
        src_a = _agenda_deck(str(tmp_path / "a.pptx"))
        src_b = _agenda_deck(str(tmp_path / "b.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"A": src_a, "B": src_b}, [("A", 1), ("B", 2), ("B", 3)], out
        )

        # -- the A agenda's targets are A pages, none of which were selected --
        assert [p.source for p in report.delivered] == ["A", "B", "B"]
        assert len(report.link_failures) == 2
        prs = Presentation(out)
        assert _jump_targets(prs, prs.slides[0]) == []

    def it_copies_tables_and_grouped_pictures(self, tmp_path):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = "complex"
        table = slide.shapes.add_table(
            2, 2, Inches(1), Inches(3), Inches(3), Inches(1)
        ).table
        table.cell(0, 0).text = "top-left"
        table.cell(1, 1).text = "bottom-right"
        group = slide.shapes.add_group_shape()
        group.shapes.add_picture(
            io.BytesIO(_png("orange")), Inches(4), Inches(1), Inches(1), Inches(1)
        )
        textbox = group.shapes.add_textbox(Inches(5), Inches(2), Inches(2), Inches(1))
        textbox.text_frame.text = "in group"
        src = str(tmp_path / "complex.pptx")
        prs.save(src)
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation({"c": src}, [("c", 1)], out)

        assert report.rejected == []
        out_slide = Presentation(out).slides[0]
        out_table = next(s for s in out_slide.shapes if s.has_table).table
        assert out_table.cell(1, 1).text == "bottom-right"
        out_group = next(s for s in out_slide.shapes if s.shape_type == 6)
        assert [child.shape_type for child in out_group.shapes] == [13, 17]
        assert _audit(out) == []

    def it_does_not_copy_notes_slides_from_the_source(self, tmp_path):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = "with notes"
        slide.notes_slide.notes_text_frame.text = "speaker note"
        src = str(tmp_path / "notes.pptx")
        prs.save(src)
        out = _out(str(tmp_path / "out.pptx"))

        assemble_presentation({"n": src}, [("n", 1)], out)

        with zipfile.ZipFile(out) as z:
            assert not [n for n in z.namelist() if "notesSlide" in n]
        assert _audit(out) == []

    def it_does_not_report_failures_from_pages_that_were_rejected(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        _corrupt(src, "ppt/slideLayouts/slideLayout7.xml", "truncate")
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"src": src}, [("src", 4), ("src", 1), ("src", 3)], out
        )

        assert [p.page for p in report.delivered] == [3]
        assert [p.page for p in report.rejected] == [4, 1]
        assert report.link_failures == []

    def it_resolves_jumps_when_one_file_is_named_twice(self, tmp_path):
        src = _agenda_deck(str(tmp_path / "src.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        report = assemble_presentation(
            {"a": src, "b": src}, [("a", 1), ("b", 3), ("a", 2)], out
        )

        assert report.link_failures == []
        prs = Presentation(out)
        assert _jump_targets(prs, prs.slides[0]) == [
            ("Rectangle 1", 3),
            ("Rectangle 2", 2),
        ]

    def it_produces_a_structurally_sound_package(self, tmp_path):
        src_a = _theme_deck(str(tmp_path / "a.pptx"), "FF0000", "red", "A")
        src_b = _agenda_deck(str(tmp_path / "b.pptx"))
        out = _out(str(tmp_path / "out.pptx"))

        assemble_presentation(
            {"A": src_a, "B": src_b}, [("A", 1), ("B", 1), ("B", 3)], out
        )

        assert _audit(out) == []


# ---------------------------------------------------------------------------
# package-rewriting helpers for the fixtures
# ---------------------------------------------------------------------------


def _swap_main_content_type(path):
    """Turn ``path`` into a macro-enabled-looking package."""
    temp = path + ".tmp"
    ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(
        temp, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                root = etree.fromstring(data)
                for override in root.findall("{%s}Override" % ns):
                    if override.get("PartName") == "/ppt/presentation.xml":
                        override.set(
                            "ContentType",
                            "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
                        )
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
            elif info.filename == "ppt/presentation.xml":
                pass
            zout.writestr(info, data)
    shutil.move(temp, path)


def _resize_canvas(path, cx, cy):
    temp = path + ".tmp"
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(
        temp, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "ppt/presentation.xml":
                root = etree.fromstring(data)
                sld_sz = root.find("{%s}sldSz" % p_ns)
                sld_sz.set("cx", str(cx))
                sld_sz.set("cy", str(cy))
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
            zout.writestr(info, data)
    shutil.move(temp, path)
