"""Tests for the option keys of images, textboxes, comments, hyperlinks and sparklines.

Each key is checked twice: once that the written XML part carries the setting,
read back from the package, and once that a bad value is refused with the
option and the cell named in the message.
"""

from __future__ import annotations

import base64
import re
import struct
import zipfile
import zlib
from pathlib import Path
from typing import Any

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import TINY_PNG_B64, active_ws, load_workbook

PNG = base64.b64decode(TINY_PNG_B64)
# A drawing measures in EMU; one pixel at 96 dpi is 9525 EMU.
EMU_PER_PX = 9525
DRAWING = "xl/drawings/drawing1.xml"
DRAWING_RELS = "xl/drawings/_rels/drawing1.xml.rels"
SHEET = "xl/worksheets/sheet1.xml"
SHEET_RELS = "xl/worksheets/_rels/sheet1.xml.rels"


def _png(width: int, height: int, dpi: int | None = None) -> bytes:
    """Build an RGB PNG of the given size, with a pHYs chunk when ``dpi`` is given.

    Args:
        width: Image width in pixels.
        height: Image height in pixels.
        dpi: Resolution to record, or None for no resolution chunk.

    Returns:
        The PNG file contents.
    """

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    rows = b"".join(b"\x00" + b"\xff\x00\x00" * width for _ in range(height))
    parts = [b"\x89PNG\r\n\x1a\n", chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))]
    if dpi is not None:
        per_metre = round(dpi / 0.0254)
        parts.append(chunk(b"pHYs", struct.pack(">IIB", per_metre, per_metre, 1)))
    parts += [chunk(b"IDAT", zlib.compress(rows)), chunk(b"IEND", b"")]
    return b"".join(parts)


def _write(path: Path, **options: Any) -> Path:
    """Write a two-row frame to ``path`` with ``options`` and return the path.

    Args:
        path: Output file.
        **options: Keyword options passed to ``df_to_xlsx``.

    Returns:
        ``path``.
    """
    xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1, 2]}), path, **options)
    return path


def _part(path: Path, member: str) -> str:
    """Return one package part of a written workbook as text.

    Args:
        path: The workbook.
        member: The part name inside the zip.

    Returns:
        The part's XML.
    """
    with zipfile.ZipFile(path) as zf:
        return zf.read(member).decode()


def _extent_px(drawing: str) -> tuple[float, float]:
    """Width and height of the first picture or shape of a drawing, in pixels.

    Args:
        drawing: The drawing part's XML.

    Returns:
        ``(width, height)``.
    """
    match = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"/>', drawing)
    assert match is not None, "the drawing has no a:ext"
    return int(match.group(1)) / EMU_PER_PX, int(match.group(2)) / EMU_PER_PX


def _refused(tmp_path: Path, match: str, **options: Any) -> None:
    """Assert that ``options`` are refused with a message matching ``match``.

    Args:
        tmp_path: Directory for the output file.
        match: Regular expression the message must contain.
        **options: Keyword options passed to ``df_to_xlsx``.
    """
    with pytest.raises(xlsxturbo.XlsxTurboError, match=match):
        _write(tmp_path / "bad.xlsx", **options)


def _image(tmp_path: Path, **image: Any) -> str:
    """Write the one-pixel PNG at C2 as bytes with these options and return the drawing.

    Args:
        tmp_path: Directory for the output file.
        **image: Image options besides ``data``.

    Returns:
        The drawing part.
    """
    return _part(_write(tmp_path / "o.xlsx", images={"C2": {"data": PNG, **image}}), DRAWING)


def _image_refused(tmp_path: Path, match: str, **image: Any) -> None:
    """Assert the one-pixel PNG at C2 with these options is refused.

    Args:
        tmp_path: Directory for the output file.
        match: Expected message, after the image context.
        **image: Image options besides ``data``.
    """
    _refused(tmp_path, r"images\['C2'\]: " + match, images={"C2": {"data": PNG, **image}})


class TestImageOptions:
    """The image keys beyond path, scale_width, scale_height and alt_text."""

    def test_data_embeds_the_bytes(self, tmp_path: Path) -> None:
        """An image given as bytes lands in the package byte for byte, also from a bytearray."""
        for data in (PNG, bytearray(PNG)):
            out = _write(tmp_path / "o.xlsx", images={"C2": {"data": data}})
            with zipfile.ZipFile(out) as zf:
                assert zf.read("xl/media/image1.png") == PNG
            assert "<xdr:pic>" in _part(out, DRAWING)

    @pytest.mark.parametrize(
        ("image", "match"),
        [
            ({"data": "not bytes"}, r"images\['C2'\]: 'data' must be bytes, got str"),
            ({"data": b"not an image"}, r"images\['C2'\]: Failed to load image from 'data'"),
            ({"data": PNG, "path": "x.png"}, r"images\['C2'\]: give either 'path' or 'data', not both"),
            ({"alt_text": "x"}, r"Image at 'C2' missing 'path' key \(or 'data'"),
            ({"data": PNG, "scale": 2}, r"images\['C2'\]: unknown option 'scale'"),
        ],
    )
    def test_data_is_validated(self, tmp_path: Path, image: dict[str, Any], match: str) -> None:
        """Wrong bytes, both sources, no source and a typo are each refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            image: The image options.
            match: Expected message.
        """
        _refused(tmp_path, match, images={"C2": image})

    def test_a_path_image_and_its_bytes_write_the_same_drawing(self, tmp_path: Path) -> None:
        """A path image and the same bytes given as data write identical drawings."""
        png = tmp_path / "i.png"
        png.write_bytes(PNG)
        by_path = _write(tmp_path / "a.xlsx", images={"C2": {"path": str(png), "scale_width": 2.0}})
        by_data = _write(tmp_path / "b.xlsx", images={"C2": {"data": PNG, "scale_width": 2.0}})
        assert _part(by_path, DRAWING) == _part(by_data, DRAWING)

    def test_offsets_move_the_anchor(self, tmp_path: Path) -> None:
        """Keys x_offset and y_offset become the anchor's column and row offsets."""
        drawing = _image(tmp_path, x_offset=7, y_offset=5)
        assert f"<xdr:colOff>{7 * EMU_PER_PX}</xdr:colOff>" in drawing
        assert f"<xdr:rowOff>{5 * EMU_PER_PX}</xdr:rowOff>" in drawing
        _image_refused(tmp_path, r"'x_offset' must be a non-negative integer", x_offset=-1)

    def test_width_and_height_are_pixels(self, tmp_path: Path) -> None:
        """Keys width and height set the displayed size; each may be given alone."""
        assert _extent_px(_image(tmp_path, width=50, height=30)) == (50, 30)
        assert _extent_px(_image(tmp_path, width=40)) == (40, 1)

    def test_width_accounts_for_the_image_resolution(self, tmp_path: Path) -> None:
        """A 72 dpi image asked for 50 pixels is drawn 50 pixels wide.

        rust_xlsxwriter's ``Image::set_width`` ignores the resolution and would
        draw it 50 * 96 / 72, about 67 pixels; the same image without the key is
        the control, drawn at 10 * 96 / 72.
        """
        data = _png(10, 10, dpi=72)
        width, _ = _extent_px(_part(_write(tmp_path / "o.xlsx", images={"C2": {"data": data}}), DRAWING))
        assert width == pytest.approx(10 * 96 / 72, abs=1)
        out = _write(tmp_path / "o.xlsx", images={"C2": {"data": data, "width": 50}})
        width, height = _extent_px(_part(out, DRAWING))
        assert width == pytest.approx(50, abs=0.01)
        assert height == pytest.approx(10 * 96 / 72, abs=1)

    def test_keep_aspect_ratio_fits_the_box(self, tmp_path: Path) -> None:
        """With keep_aspect_ratio a 2:1 image fits a square box at full width; without, it fills it."""
        box = {"data": _png(20, 10), "width": 100, "height": 100}
        kept = _write(tmp_path / "o.xlsx", images={"C2": {**box, "keep_aspect_ratio": True}})
        assert _extent_px(_part(kept, DRAWING)) == (100, 50)
        stretched = _write(tmp_path / "o.xlsx", images={"C2": box})
        assert _extent_px(_part(stretched, DRAWING)) == (100, 100)

    @pytest.mark.parametrize(
        ("image", "match"),
        [
            ({"width": 0}, r"'width' must be at least 1, got 0"),
            ({"height": True}, r"'height' must be a non-negative integer, got bool"),
            ({"width": 5, "scale_width": 2.0}, r"'width' cannot be combined with 'scale_width'"),
            ({"height": 5, "scale_height": 2.0}, r"'height' cannot be combined with 'scale_height'"),
            ({"width": 5, "keep_aspect_ratio": True}, r"'keep_aspect_ratio' needs both 'width' and 'height'"),
            ({"width": 5, "height": 5, "keep_aspect_ratio": "yes"}, r"'keep_aspect_ratio' must be a bool"),
        ],
    )
    def test_size_is_validated(self, tmp_path: Path, image: dict[str, Any], match: str) -> None:
        """A zero, non-integer or conflicting size is refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            image: The image options, without data.
            match: Expected message.
        """
        _image_refused(tmp_path, match, **image)

    def test_fit_to_cell_scales_to_the_cell(self, tmp_path: Path) -> None:
        """Mode 'stretch' fills a default cell (64 x 20 pixels); 'keep_aspect_ratio' keeps the square."""
        assert _extent_px(_image(tmp_path, fit_to_cell="stretch")) == (64, 20)
        assert _extent_px(_image(tmp_path, fit_to_cell="keep_aspect_ratio")) == (20, 20)

    def test_centered_image_offsets(self, tmp_path: Path) -> None:
        """A square is centred horizontally, a wide picture vertically."""
        square = _image(tmp_path, fit_to_cell="centered")
        assert _extent_px(square) == (20, 20)
        assert f"<xdr:colOff>{22 * EMU_PER_PX}</xdr:colOff>" in square.split("</xdr:from>")[0]
        wide = _image(tmp_path, data=_png(8, 1), fit_to_cell="centered")
        assert _extent_px(wide) == (64, 8)
        assert f"<xdr:rowOff>{6 * EMU_PER_PX}</xdr:rowOff>" in wide.split("</xdr:from>")[0]

    def test_centered_image_hidden_row(self, tmp_path: Path) -> None:
        """A zero-height anchor must not shift the image millions of rows down."""
        image = {"data": PNG, "fit_to_cell": "centered"}
        out = _write(tmp_path / "hidden.xlsx", row_heights={1: 0}, images={"C2": image})
        rows = re.findall(r"<xdr:row>([0-9]+)</xdr:row>", _part(out, DRAWING))
        assert len(rows) == 2
        assert all(1 <= int(row) <= 2 for row in rows)

    def test_fit_to_cell_sees_the_column_width(self, tmp_path: Path) -> None:
        """The fit uses the width column_widths gave the column (30 characters, 215 pixels)."""
        image = {"data": PNG, "fit_to_cell": "stretch"}
        out = _write(tmp_path / "o.xlsx", column_widths={2: 30}, images={"C2": image})
        assert _extent_px(_part(out, DRAWING)) == (215, 20)

    @pytest.mark.parametrize(
        ("image", "match"),
        [
            ({"fit_to_cell": "center"}, r"unknown 'fit_to_cell' value 'center'\. Valid: stretch, keep_aspect_ratio"),
            ({"fit_to_cell": True}, r"'fit_to_cell' must be a string"),
            ({"fit_to_cell": "stretch", "x_offset": 3}, r"'fit_to_cell' cannot be combined with 'x_offset'"),
            ({"fit_to_cell": "stretch", "width": 3}, r"'fit_to_cell' cannot be combined with 'width'"),
            ({"fit_to_cell": "stretch", "scale_height": 3.0}, r"'fit_to_cell' cannot be combined with 'scale_height'"),
        ],
    )
    def test_fit_to_cell_is_validated(self, tmp_path: Path, image: dict[str, Any], match: str) -> None:
        """An unknown mode, a non-string and a key the fit would override are refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            image: The image options, without data.
            match: Expected message.
        """
        _image_refused(tmp_path, match, **image)

    def test_url_and_tip_link_the_picture(self, tmp_path: Path) -> None:
        """Key url becomes a click link with the tip as its tooltip, the target in the drawing's rels."""
        image = {"data": PNG, "url": "https://example.com/x", "tip": "Open it"}
        out = _write(tmp_path / "o.xlsx", images={"C2": image})
        assert re.search(r'<a:hlinkClick [^>]*r:id="rId1" tooltip="Open it"/>', _part(out, DRAWING))
        assert 'Target="https://example.com/x" TargetMode="External"' in _part(out, DRAWING_RELS)

    @pytest.mark.parametrize(
        ("image", "match"),
        [
            ({"tip": "x"}, r"'tip' needs 'url'"),
            ({"url": "https://example.com", "tip": "t" * 256}, r"'url': .*tool tip"),
            ({"url": 5}, r"'url' must be a string"),
        ],
    )
    def test_url_is_validated(self, tmp_path: Path, image: dict[str, Any], match: str) -> None:
        """A tip without a link, a tip over Excel's 255 characters and a non-string are refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            image: The image options, without data.
            match: Expected message.
        """
        _image_refused(tmp_path, match, **image)

    def test_decorative_marks_the_picture(self, tmp_path: Path) -> None:
        """Key decorative writes the Office decorative extension; the default does not."""
        assert "adec:decorative" not in _image(tmp_path)
        assert re.search(r'<adec:decorative [^>]*val="1"/>', _image(tmp_path, decorative=True))
        _image_refused(tmp_path, r"'decorative' must be a bool", decorative=1)

    @pytest.mark.parametrize(
        ("movement", "anchor"),
        [
            (None, '<xdr:twoCellAnchor editAs="oneCell">'),
            ("move_and_size", "<xdr:twoCellAnchor>"),
            ("move_but_dont_size", '<xdr:twoCellAnchor editAs="oneCell">'),
            ("dont_move_or_size", '<xdr:twoCellAnchor editAs="absolute">'),
        ],
    )
    def test_object_movement_sets_the_anchor(self, tmp_path: Path, movement: str | None, anchor: str) -> None:
        """Each movement is the matching editAs of the anchor; no key keeps Excel's image default.

        Args:
            tmp_path: pytest's per-test temporary directory.
            movement: The object_movement value, or None to leave it out.
            anchor: The anchor start tag expected.
        """
        options = {} if movement is None else {"object_movement": movement}
        assert anchor in _image(tmp_path, **options)

    def test_object_movement_is_validated(self, tmp_path: Path) -> None:
        """An unknown movement is refused, with the valid names listed."""
        _image_refused(
            tmp_path,
            r"'object_movement': Unknown object movement 'fixed'\. Valid: move_and_size, move_but_dont_size, "
            r"dont_move_or_size, move_and_size_after$",
            object_movement="fixed",
        )


    @pytest.mark.parametrize("key", ["x_offset", "y_offset", "width", "height"])
    @pytest.mark.parametrize("value", [100_001, 4_000_000_000])
    def test_pixel_keys_are_capped(self, tmp_path: Path, key: str, value: int) -> None:
        """A pixel value above 100,000 is refused; the writer would anchor it past column XFD.

        Args:
            tmp_path: pytest's per-test temporary directory.
            key: The pixel key.
            value: A value above the limit.
        """
        _image_refused(tmp_path, rf"'{key}' must be at most 100000 pixels, got {value}$", **{key: value})

    def test_pixel_keys_at_the_limit_are_written(self, tmp_path: Path) -> None:
        """100,000 px is accepted: the offset and the size reach the drawing."""
        drawing = _image(tmp_path, x_offset=100_000, y_offset=100_000, width=100_000, height=100_000)
        assert _extent_px(drawing) == (100_000, 100_000)
        # From C2, 100,000 px at 64 px per column and 20 px per row.
        assert f"<xdr:from><xdr:col>{2 + 100_000 // 64}</xdr:col>" in drawing
        assert f"<xdr:row>{1 + 100_000 // 20}</xdr:row>" in drawing

    def test_move_and_size_after_differs_only_over_a_hidden_column(self, tmp_path: Path) -> None:
        """move_and_size_after writes move_and_size's anchor tag; over hidden column B it ends one column earlier.

        The writer counts a hidden column as zero pixels for move_and_size and
        at its full width for move_and_size_after.
        """
        drawings = {}
        for movement in ("move_and_size", "move_and_size_after"):
            out = _write(
                tmp_path / f"{movement}.xlsx",
                column_widths={1: 0},
                images={"A5": {"data": PNG, "width": 200, "height": 20, "object_movement": movement}},
            )
            drawings[movement] = _part(out, DRAWING)
        for drawing in drawings.values():
            assert "<xdr:twoCellAnchor>" in drawing
        assert "<xdr:to><xdr:col>4</xdr:col><xdr:colOff>76200</xdr:colOff>" in drawings["move_and_size"]
        assert "<xdr:to><xdr:col>3</xdr:col><xdr:colOff>76200</xdr:colOff>" in drawings["move_and_size_after"]


class TestTextboxOptions:
    """The textbox keys beyond size, offsets, font, fill_color, line_color and alt_text."""

    def _drawing(self, tmp_path: Path, **textbox: Any) -> str:
        """Write one textbox at C2 and return the drawing XML.

        Args:
            tmp_path: Directory for the output file.
            **textbox: The textbox options besides text.

        Returns:
            The drawing part.
        """
        return _part(_write(tmp_path / "o.xlsx", textboxes={"C2": {"text": "hi", **textbox}}), DRAWING)

    def _refused(self, tmp_path: Path, match: str, **textbox: Any) -> None:
        """Assert one textbox at C2 with these options is refused.

        Args:
            tmp_path: Directory for the output file.
            match: Expected message, after the textbox context.
            **textbox: The textbox options besides text.
        """
        _refused(tmp_path, r"textboxes\['C2'\]: " + match, textboxes={"C2": {"text": "hi", **textbox}})

    def test_alignment_and_direction(self, tmp_path: Path) -> None:
        """The alignments reach the paragraph and the body, the direction the body."""
        drawing = self._drawing(
            tmp_path, align_horizontal="right", align_vertical="bottom_centered", text_direction="stacked"
        )
        assert '<a:pPr algn="r"/>' in drawing
        assert re.search(r'<a:bodyPr vert="wordArtVert" [^>]*anchor="b" anchorCtr="1"/>', drawing)
        plain = self._drawing(tmp_path)
        assert "algn=" not in plain
        assert 'anchor="t"' in plain
        assert "vert=" not in plain

    @pytest.mark.parametrize(
        ("key", "value"),
        [("align_horizontal", "justify"), ("align_vertical", "centre"), ("text_direction", "rotate_180")],
    )
    def test_alignment_is_validated(self, tmp_path: Path, key: str, value: str) -> None:
        """An unknown alignment or direction is refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            key: The option.
            value: An unknown value.
        """
        self._refused(tmp_path, f"unknown '{key}' value '{value}'", **{key: value})

    def test_line_width_dash_and_transparency(self, tmp_path: Path) -> None:
        """Width (points, in EMU), dash style and transparency (as alpha) reach the outline."""
        drawing = self._drawing(
            tmp_path, line_color="#00FF00", line_width=2.5, line_dash_type="long_dash_dot", line_transparency=40
        )
        assert '<a:ln w="31750" cmpd="sng">' in drawing
        assert '<a:prstDash val="lgDashDot"/>' in drawing
        assert '<a:srgbClr val="00FF00"><a:alpha val="60000"/></a:srgbClr>' in drawing

    @pytest.mark.parametrize(
        ("options", "match"),
        [
            ({"line_width": 1585}, r"'line_width' must be at most 1584 points, got 1585"),
            ({"line_width": -1}, r"'line_width' must not be negative"),
            ({"line_width": float("nan")}, r"'line_width' must be a finite number"),
            ({"line_dash_type": "dotted"}, r"unknown 'line_dash_type' value 'dotted'"),
            ({"line_color": "#000000", "line_transparency": 101}, r"'line_transparency' must be in the range 0-100"),
            ({"line_transparency": 50}, r"'line_transparency' needs 'line_color'"),
            ({"show_line": False, "line_width": 2}, r"'show_line' cannot be combined with 'line_width'"),
            ({"show_line": "no"}, r"'show_line' must be a bool"),
        ],
    )
    def test_line_is_validated(self, tmp_path: Path, options: dict[str, Any], match: str) -> None:
        """Out-of-range, unknown, orphaned and conflicting outline keys are refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            options: The textbox options.
            match: Expected message.
        """
        self._refused(tmp_path, match, **options)

    def test_show_line_false_removes_the_outline(self, tmp_path: Path) -> None:
        """Setting show_line=False writes an outline with no fill; the default outline is filled."""
        no_line = '<a:ln w="9525" cmpd="sng"><a:noFill/></a:ln>'
        assert no_line in self._drawing(tmp_path, show_line=False)
        assert no_line not in self._drawing(tmp_path)

    def test_fill_transparency_and_show_fill(self, tmp_path: Path) -> None:
        """Key fill_transparency becomes the fill's alpha; show_fill=False leaves the box unfilled."""
        drawing = self._drawing(tmp_path, fill_color="#0000FF", fill_transparency=30)
        assert '<a:solidFill><a:srgbClr val="0000FF"><a:alpha val="70000"/></a:srgbClr></a:solidFill>' in drawing
        assert '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>' in self._drawing(tmp_path, show_fill=False)

    @pytest.mark.parametrize(
        ("options", "match"),
        [
            ({"fill_transparency": 20}, r"'fill_transparency' needs 'fill_color'"),
            ({"fill_color": "#FFFFFF", "fill_transparency": -1}, r"'fill_transparency' must be in the range 0-100"),
            ({"show_fill": False, "fill_color": "#FFFFFF"}, r"'show_fill' cannot be combined with 'fill_color'"),
            (
                {"fill_color": "#FFFFFF", "fill_pattern": {"pattern": "plaid"}},
                r"'fill_color' cannot be combined with 'fill_pattern'",
            ),
            (
                {"fill_pattern": {"pattern": "plaid"}, "fill_gradient": {"colors": ["red", "blue"]}},
                r"'fill_pattern' cannot be combined with 'fill_gradient'",
            ),
        ],
    )
    def test_fill_is_validated(self, tmp_path: Path, options: dict[str, Any], match: str) -> None:
        """An orphaned transparency and two fills at once are refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            options: The textbox options.
            match: Expected message.
        """
        self._refused(tmp_path, match, **options)

    def test_fill_pattern(self, tmp_path: Path) -> None:
        """The pattern name maps to Excel's preset; the colors to fgClr and bgClr."""
        pattern = {"pattern": "dashed_downward_diagonal", "fg_color": "#FF0000", "bg_color": "#00FF00"}
        assert (
            '<a:pattFill prst="dashDnDiag"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>'
            '<a:bgClr><a:srgbClr val="00FF00"/></a:bgClr></a:pattFill>'
        ) in self._drawing(tmp_path, fill_pattern=pattern)

    @pytest.mark.parametrize(
        ("pattern", "match"),
        [
            ({}, r"missing 'pattern' key"),
            ({"pattern": "polka"}, r"unknown 'pattern' value 'polka'"),
            ({"pattern": "plaid", "fg_color": "nope"}, r"'fg_color': "),
            ({"pattern": "plaid", "color": "red"}, r"unknown option 'color'"),
        ],
    )
    def test_fill_pattern_is_validated(self, tmp_path: Path, pattern: dict[str, Any], match: str) -> None:
        """A missing or unknown pattern, a bad color and a typo are refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            pattern: The fill_pattern dict.
            match: Expected message.
        """
        self._refused(tmp_path, "'fill_pattern': " + match, fill_pattern=pattern)

    def test_fill_gradient(self, tmp_path: Path) -> None:
        """Stops get the default positions, the angle is in 60000ths of a degree; a radial one gets a path."""
        drawing = self._drawing(tmp_path, fill_gradient={"colors": ["#FF0000", "#00FF00", "#0000FF"], "angle": 45})
        assert (
            '<a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>'
            '<a:gs pos="50000"><a:srgbClr val="00FF00"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="0"/>'
        ) in drawing
        radial = {"colors": ["red", "blue"], "positions": [10, 90], "type": "radial"}
        drawing = self._drawing(tmp_path, fill_gradient=radial)
        assert '<a:gs pos="10000">' in drawing
        assert '<a:path path="circle">' in drawing

    @pytest.mark.parametrize(
        ("gradient", "match"),
        [
            ({}, r"missing 'colors' key"),
            ({"colors": ["red"]}, r"'colors' must hold 2 to 10 colors, got 1"),
            ({"colors": ["red"] * 11, "positions": list(range(11))}, r"'colors' must hold 2 to 10 colors, got 11"),
            ({"colors": "red"}, r"'colors' must be a list, got str"),
            ({"colors": ["red", 5]}, r"'colors'\[1\] must be a string, got int"),
            ({"colors": ["red", "blue"], "positions": [0, 101]}, r"'positions'\[1\] must be in the range 0-100"),
            ({"colors": ["red", "blue"], "positions": [0]}, r"'positions' must have one entry per color"),
            ({"colors": ["red", "blue"], "positions": [60, 40]}, r"'positions' must be in ascending order"),
            ({"colors": ["red"] * 5}, r"'positions' is required with more than 4 colors"),
            ({"colors": ["red", "blue"], "angle": 360}, r"'angle' must be in the range 0-359, got 360"),
            ({"colors": ["red", "blue"], "type": "path", "angle": 10}, r"'angle' applies only to a 'linear' gradient"),
            ({"colors": ["red", "blue"], "type": "conic"}, r"unknown 'type' value 'conic'"),
        ],
    )
    def test_fill_gradient_is_validated(self, tmp_path: Path, gradient: dict[str, Any], match: str) -> None:
        """Every limit rust_xlsxwriter only warns about on stderr is refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            gradient: The fill_gradient dict.
            match: Expected message.
        """
        self._refused(tmp_path, "'fill_gradient': " + match, fill_gradient=gradient)

    def test_url_and_tip(self, tmp_path: Path) -> None:
        """Keys url and tip become the shape's click link."""
        out = _write(tmp_path / "o.xlsx", textboxes={"C2": {"text": "hi", "url": "https://example.com", "tip": "Go"}})
        assert re.search(r'<a:hlinkClick [^>]*r:id="rId1" tooltip="Go"/>', _part(out, DRAWING))
        assert 'Target="https://example.com"' in _part(out, DRAWING_RELS)
        self._refused(tmp_path, r"'tip' needs 'url'", tip="Go")

    def test_text_link(self, tmp_path: Path) -> None:
        """Key text_link is the shape's textlink formula, without the leading '='."""
        assert '<xdr:sp macro="" textlink="Sheet1!$A$2">' in self._drawing(tmp_path, text_link="=Sheet1!$A$2")
        assert '<xdr:sp macro="" textlink="A2">' in self._drawing(tmp_path, text_link="A2")
        assert 'textlink="Sheet1!$XFD$1048576"' in self._drawing(tmp_path, text_link="Sheet1!$XFD$1048576")
        assert '<xdr:sp macro="" textlink="">' in self._drawing(tmp_path)

    @pytest.mark.parametrize("link", [
        "A0", "Sheet1!", "!A1", "A1:B2", "$$A1", "A$$1", "hello", "Sheet1!$A$1048577", "A+2",
    ])
    def test_text_link_is_validated(self, tmp_path: Path, link: str) -> None:
        """Anything but one cell reference is refused.

        Args:
            tmp_path: pytest's per-test temporary directory.
            link: A text_link that is not a cell reference.
        """
        self._refused(tmp_path, r"'text_link' must be a cell reference", text_link=link)

    def test_object_movement(self, tmp_path: Path) -> None:
        """A textbox moves and sizes with cells by default; dont_move_or_size is absolute."""
        assert "<xdr:twoCellAnchor>" in self._drawing(tmp_path)
        absolute = self._drawing(tmp_path, object_movement="dont_move_or_size")
        assert '<xdr:twoCellAnchor editAs="absolute">' in absolute
        self._refused(
            tmp_path,
            r"'object_movement': Unknown object movement 'x'\. Valid: move_and_size, move_but_dont_size, "
            r"dont_move_or_size, move_and_size_after$",
            object_movement="x",
        )

    def test_move_and_size_after_differs_only_over_a_hidden_column(self, tmp_path: Path) -> None:
        """move_and_size_after writes move_and_size's anchor tag; over hidden column B it ends one column earlier.

        The writer counts a hidden column as zero pixels for move_and_size and
        at its full width for move_and_size_after.
        """
        drawings = {}
        for movement in ("move_and_size", "move_and_size_after"):
            out = _write(
                tmp_path / f"{movement}.xlsx",
                column_widths={1: 0},
                textboxes={"A5": {"text": "hi", "object_movement": movement}},
            )
            drawings[movement] = _part(out, DRAWING)
        for drawing in drawings.values():
            assert "<xdr:twoCellAnchor>" in drawing
        # 192 px wide from A5.
        assert "<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff>" in drawings["move_and_size"]
        assert "<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>" in drawings["move_and_size_after"]

    def test_font_strikethrough(self, tmp_path: Path) -> None:
        """Font key strikethrough writes sngStrike on the run."""
        assert 'strike="sngStrike"' in self._drawing(tmp_path, font={"strikethrough": True})
        assert "strike=" not in self._drawing(tmp_path, font={"strikethrough": False})
        self._refused(tmp_path, r"'font': 'strikethrough' must be a bool", font={"strikethrough": "yes"})

    def test_existing_keys_write_what_they_wrote(self, tmp_path: Path) -> None:
        """Keys fill_color and line_color alone still write a plain solid fill and outline."""
        assert (
            '<a:solidFill><a:srgbClr val="ECF0F1"/></a:solidFill>'
            '<a:ln w="9525" cmpd="sng"><a:solidFill><a:srgbClr val="34495E"/></a:solidFill></a:ln>'
        ) in self._drawing(tmp_path, fill_color="#ECF0F1", line_color="#34495E")


class TestCommentOptions:
    """The comment keys beyond text and author."""

    VML = "xl/drawings/vmlDrawing1.vml"
    COMMENTS = "xl/comments1.xml"

    def _write(self, tmp_path: Path, **comment: Any) -> Path:
        """Write one comment at A1 with these options.

        Args:
            tmp_path: Directory for the output file.
            **comment: The comment options besides text.

        Returns:
            The workbook path.
        """
        return _write(tmp_path / "o.xlsx", comments={"A1": {"text": "hello", **comment}})

    def test_visible(self, tmp_path: Path) -> None:
        """Key visible shows the note and marks it visible; the default hides it."""
        vml = _part(self._write(tmp_path, visible=True), self.VML)
        assert "visibility:visible" in vml
        assert "<x:Visible/>" in vml
        assert "visibility:hidden" in _part(self._write(tmp_path), self.VML)

    def test_size(self, tmp_path: Path) -> None:
        """Keys width and height in pixels become the note's size in points."""
        assert "width:150pt;height:75pt" in _part(self._write(tmp_path, width=200, height=100), self.VML)
        assert "width:96pt;height:55.5pt" in _part(self._write(tmp_path), self.VML)

    def test_font(self, tmp_path: Path) -> None:
        """Keys font_name and font_size reach the comment's runs."""
        comments = _part(self._write(tmp_path, font_name="Arial", font_size=12.5), self.COMMENTS)
        assert '<sz val="12.5"/>' in comments
        assert '<rFont val="Arial"/>' in comments

    def test_bg_color(self, tmp_path: Path) -> None:
        """Key bg_color is the note's fill color."""
        assert 'fillcolor="#ff0000"' in _part(self._write(tmp_path, bg_color="#FF0000"), self.VML)
        assert 'fillcolor="#ffffe1"' in _part(self._write(tmp_path), self.VML)

    def test_show_author_prefix(self, tmp_path: Path) -> None:
        """Setting show_author_prefix=False drops the bold 'author:' run the default adds."""
        assert "<t>Bob:</t>" in _part(self._write(tmp_path, author="Bob"), self.COMMENTS)
        comments = _part(self._write(tmp_path, author="Bob", show_author_prefix=False), self.COMMENTS)
        assert "Bob:" not in comments
        assert "<t>hello</t>" in comments

    def test_alt_text(self, tmp_path: Path) -> None:
        """Key alt_text becomes the note shape's alt attribute."""
        assert 'alt="Read me"' in _part(self._write(tmp_path, alt_text="Read me"), self.VML)

    def test_alt_text_is_at_most_255_utf16_units(self, tmp_path: Path) -> None:
        """255 UTF-16 units are written; 256 are refused, where the writer would drop them on stderr."""
        assert f'alt="{"a" * 255}"' in _part(self._write(tmp_path, alt_text="a" * 255), self.VML)
        # An emoji is two UTF-16 units, so 128 of them are 256.
        _refused(
            tmp_path,
            r"comments\['A1'\]: 'alt_text' must be at most 255 characters, got 256$",
            comments={"A1": {"text": "hello", "alt_text": "\U0001f600" * 128}},
        )

    def test_size_is_capped(self, tmp_path: Path) -> None:
        """A note width or height up to 100,000 px is written; one above is refused."""
        assert "width:75000pt;height:75000pt" in _part(self._write(tmp_path, width=100_000, height=100_000), self.VML)
        for key in ("width", "height"):
            _refused(
                tmp_path,
                rf"comments\['A1'\]: '{key}' must be at most 100000 pixels, got 4000000000$",
                comments={"A1": {"text": "hello", key: 4_000_000_000}},
            )

    @pytest.mark.parametrize(
        ("options", "match"),
        [
            ({"visible": "yes"}, r"'visible' must be a bool"),
            ({"width": 0}, r"'width' must be at least 1, got 0"),
            ({"height": -3}, r"'height' must be a non-negative integer"),
            ({"font_name": ""}, r"'font_name' must not be empty"),
            ({"font_size": 0}, r"'font_size' must be greater than 0, got 0"),
            ({"font_size": float("inf")}, r"'font_size' must be a finite number"),
            ({"bg_color": "nope"}, r"'bg_color': "),
            ({"show_author_prefix": 1}, r"'show_author_prefix' must be a bool"),
            ({"alt_text": 3}, r"'alt_text' must be a string"),
            ({"object_movement": "move_and_size"}, r"unknown option 'object_movement'"),
        ],
    )
    def test_options_are_validated(self, tmp_path: Path, options: dict[str, Any], match: str) -> None:
        """Each new key refuses a wrong type or value with the comment's cell named.

        Args:
            tmp_path: pytest's per-test temporary directory.
            options: The comment options.
            match: Expected message.
        """
        _refused(tmp_path, r"comments\['A1'\]: " + match, comments={"A1": {"text": "hello", **options}})

    def test_a_default_valued_key_changes_nothing(self, tmp_path: Path) -> None:
        """A comment with visible=False writes the same parts as one with only text and author."""
        one = _write(tmp_path / "a.xlsx", comments={"A1": {"text": "hello", "author": "Bob"}})
        two = _write(tmp_path / "b.xlsx", comments={"A1": {"text": "hello", "author": "Bob", "visible": False}})
        assert _part(one, self.COMMENTS) == _part(two, self.COMMENTS)
        assert _part(one, self.VML) == _part(two, self.VML)


class TestHyperlinkDicts:
    """The dict form of a hyperlink, next to the (cell, url[, text]) tuple."""

    def test_a_dict_writes_what_the_tuple_writes(self, tmp_path: Path) -> None:
        """The same links as dicts and as tuples produce identical sheet XML and relationships."""
        tuples = [("C2", "https://example.com", "Ex"), ("C3", "https://a.example")]
        as_tuple = _write(tmp_path / "a.xlsx", hyperlinks=tuples)
        links: list[Any] = [
            {"cell": "C2", "url": "https://example.com", "text": "Ex"},
            {"cell": "C3", "url": "https://a.example"},
        ]
        as_dict = _write(tmp_path / "b.xlsx", hyperlinks=links)
        assert _part(as_tuple, SHEET) == _part(as_dict, SHEET)
        assert _part(as_tuple, SHEET_RELS) == _part(as_dict, SHEET_RELS)

    def test_tip(self, tmp_path: Path) -> None:
        """Key tip becomes the hyperlink's tooltip."""
        links: list[Any] = [{"cell": "C2", "url": "https://example.com", "tip": "Visit"}]
        sheet = _part(_write(tmp_path / "o.xlsx", hyperlinks=links), SHEET)
        assert '<hyperlink ref="C2" r:id="rId1" tooltip="Visit"/>' in sheet

    def test_format_replaces_the_hyperlink_style(self, tmp_path: Path) -> None:
        """Key format is the cell's format; the default link is blue and underlined."""
        links: list[Any] = [
            {"cell": "C2", "url": "https://example.com", "format": {"bold": True, "font_color": "#FF0000"}},
            {"cell": "C3", "url": "https://example.com"},
        ]
        ws = active_ws(load_workbook(_write(tmp_path / "o.xlsx", hyperlinks=links)))
        assert ws["C2"].font.bold is True
        assert ws["C2"].font.color.rgb == "FFFF0000"
        assert ws["C2"].hyperlink.target == "https://example.com"
        assert ws["C3"].font.underline == "single"

    def test_internal_and_mailto_links(self, tmp_path: Path) -> None:
        """An internal link is a location in the workbook; a mailto link an external target."""
        links: list[Any] = [
            {"cell": "C2", "url": "internal:Sheet1!A1", "tip": "Top"},
            {"cell": "C3", "url": "mailto:team@example.com"},
        ]
        out = _write(tmp_path / "o.xlsx", hyperlinks=links)
        assert '<hyperlink ref="C2" location="Sheet1!A1" tooltip="Top" display="Sheet1!A1"/>' in _part(out, SHEET)
        assert 'Target="mailto:team@example.com" TargetMode="External"' in _part(out, SHEET_RELS)
        assert active_ws(load_workbook(out))["C3"].value == "team@example.com"

    def test_dicts_and_tuples_mix_and_work_per_sheet(self, tmp_path: Path) -> None:
        """A dict sits next to tuples in one list, also in a dfs_to_xlsx sheet's options."""
        links: list[Any] = [("C2", "https://a.example"), {"cell": "C3", "url": "https://b.example", "tip": "B"}]
        out = tmp_path / "o.xlsx"
        xlsxturbo.dfs_to_xlsx([(pd.DataFrame({"a": [1]}), "S", {"hyperlinks": links})], out)
        sheet = _part(out, SHEET)
        assert '<hyperlink ref="C2" r:id="rId1"/>' in sheet
        assert '<hyperlink ref="C3" r:id="rId2" tooltip="B"/>' in sheet

    def test_a_dict_link_feeds_the_table_header(self, tmp_path: Path) -> None:
        """A dict link's text over a table header renames the column, as a tuple's does."""
        links: list[Any] = [{"cell": "A1", "url": "https://example.com", "text": "Site"}]
        out = _write(tmp_path / "o.xlsx", table_style="Medium2", hyperlinks=links)
        assert 'name="Site"' in _part(out, "xl/tables/table1.xml")

    @pytest.mark.parametrize(
        ("link", "error", "match"),
        [
            ({}, xlsxturbo.ConfigurationTypeError, r"hyperlinks\[0\]: missing 'cell' key"),
            ({"url": "https://x"}, xlsxturbo.ConfigurationTypeError, r"hyperlinks\[0\]: missing 'cell' key"),
            ({"cell": "C2"}, xlsxturbo.ConfigurationTypeError, r"hyperlinks\[0\]: missing 'url' key"),
            # A missing key outranks an unknown one: the dict is not an entry at all.
            ({"cell": "C2", "tooltip": "t"}, xlsxturbo.ConfigurationTypeError, r"hyperlinks\[0\]: missing 'url' key"),
            (
                {"cell": 3, "url": "https://x"},
                xlsxturbo.ConfigurationTypeError,
                r"hyperlinks\[0\]\['cell'\]: expected a string",
            ),
            (
                {"cell": "C2", "url": 3},
                xlsxturbo.ConfigurationTypeError,
                r"hyperlinks\['C2'\]\['url'\]: expected a string URL",
            ),
            (
                {"cell": "C2", "url": "https://x", "text": 3},
                xlsxturbo.ConfigurationTypeError,
                r"hyperlinks\['C2'\]\['text'\]",
            ),
            (
                {"cell": "C2", "url": "https://x", "tooltip": "t"},
                xlsxturbo.ConfigurationError,
                r"hyperlinks\[0\]: unknown option 'tooltip'",
            ),
            (
                {"cell": "C2", "url": "https://x", "tip": 3},
                xlsxturbo.ConfigurationError,
                r"hyperlinks\['C2'\]: 'tip' must be a string",
            ),
            (
                {"cell": "C2", "url": "https://x", "tip": "t" * 256},
                xlsxturbo.ConfigurationError,
                r"Failed to write hyperlink at 'C2'",
            ),
            (
                {"cell": "C2", "url": "https://x", "format": "bold"},
                xlsxturbo.ConfigurationError,
                r"hyperlinks\['C2'\]: 'format' must be a dict",
            ),
            (
                {"cell": "C2", "url": "https://x", "format": {"bolt": True}},
                xlsxturbo.ConfigurationError,
                r"hyperlinks\['C2'\]: 'format'.*unknown",
            ),
            ({"cell": "ZZZ0", "url": "https://x"}, xlsxturbo.ConfigurationError, r"hyperlinks\['ZZZ0'\]"),
        ],
    )
    def test_dict_is_validated(self, tmp_path: Path, link: dict[str, Any], error: type[Exception], match: str) -> None:
        """Missing, mistyped and unknown keys are refused with the link named.

        Args:
            tmp_path: pytest's per-test temporary directory.
            link: The hyperlink dict.
            error: The exception class expected.
            match: Expected message.
        """
        links: list[Any] = [link]
        with pytest.raises(error, match=match):
            _write(tmp_path / "o.xlsx", hyperlinks=links)

    def test_a_wrong_item_names_both_forms(self, tmp_path: Path) -> None:
        """An item that is neither a tuple nor a dict is refused with both shapes named."""
        links: list[Any] = ["C2"]
        expected = r"hyperlinks\[0\]: expected a \(cell_ref, url\[, display_text\]\) tuple or a dict"
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=expected):
            _write(tmp_path / "o.xlsx", hyperlinks=links)


class TestSparklineShowEmptyCellsAs:
    """The show_empty_cells_as key of a sparkline, with the chart key's value names."""

    @pytest.mark.parametrize(
        ("value", "attribute"),
        [
            (None, 'displayEmptyCellsAs="gap"'),
            ("gaps", 'displayEmptyCellsAs="gap"'),
            ("connected", 'displayEmptyCellsAs="span"'),
        ],
    )
    def test_show_empty_cells_as(self, tmp_path: Path, value: str | None, attribute: str) -> None:
        """Gaps (the default) and connected are written; Excel reads a missing attribute as zero.

        Args:
            tmp_path: pytest's per-test temporary directory.
            value: The show_empty_cells_as value, or None to leave it out.
            attribute: The sparkline group attribute expected.
        """
        options: dict[str, Any] = {"range": "Sheet1!A2:A3"}
        if value is not None:
            options["show_empty_cells_as"] = value
        assert attribute in _part(_write(tmp_path / "o.xlsx", sparklines={"C2": options}), SHEET)

    def test_zero_leaves_the_attribute_out(self, tmp_path: Path) -> None:
        """Value 'zero' is Excel's own default, so the attribute is absent."""
        options = {"range": "Sheet1!A2:A3", "show_empty_cells_as": "zero"}
        sheet = _part(_write(tmp_path / "o.xlsx", sparklines={"C2": options}), SHEET)
        assert "<x14:sparklineGroup" in sheet
        assert "displayEmptyCellsAs" not in sheet

    def test_show_empty_cells_as_is_validated(self, tmp_path: Path) -> None:
        """An unknown value is refused with the sparkline named."""
        _refused(
            tmp_path,
            r"sparklines\['C2'\]: unknown 'show_empty_cells_as' value 'connect'\. Valid: gaps, zero, connected$",
            sparklines={"C2": {"range": "Sheet1!A2:A3", "show_empty_cells_as": "connect"}},
        )
