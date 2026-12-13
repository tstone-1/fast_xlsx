"""Tests for ``page_setup``: how a sheet prints.

Every accepted key is checked in the written XML, against a control written by
the same call without ``page_setup``, which must not carry the fragment. The
print area and the repeated rows and columns are workbook-level defined names,
so they are read from ``xl/workbook.xml``. Print images also use VML and media parts.
"""

from __future__ import annotations

import base64
import math
import re
import warnings
import zipfile
from pathlib import Path
from types import MappingProxyType
from typing import Any

import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo import ExportOptions
from xlsxturbo.types import PageSetupOptions

from tests.helpers import TINY_PNG_B64

PNG = base64.b64decode(TINY_PNG_B64)
SHEET = "xl/worksheets/sheet1.xml"
WORKBOOK = "xl/workbook.xml"


def _frame() -> pd.DataFrame:
    """Two columns, five rows."""
    return pd.DataFrame({"Name": list("abcde"), "Score": [1, 2, 3, 4, 5]})


def _part(path: str | Path, part: str) -> str:
    """One part of the written package, as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(part).decode("utf-8")


# (key, value, part, fragment that the key must write)
ACCEPTED: list[tuple[str, Any, str, str]] = [
    ("orientation", "landscape", SHEET, 'orientation="landscape"'),
    ("orientation", "portrait", SHEET, '<pageSetup orientation="portrait"'),
    *(("paper_size", n, SHEET, f'paperSize="{n}"') for n in range(42, 119) if n not in (48, 49)),
    ("first_page_number", 1, SHEET, 'useFirstPageNumber="1"'),
    ("first_page_number", 37, SHEET, 'firstPageNumber="37"'),
    ("first_page_number", 65535, SHEET, 'firstPageNumber="65535"'),
    ("paper_size", 9, SHEET, 'paperSize="9"'),
    ("paper_size", "letter", SHEET, 'paperSize="1"'),
    ("paper_size", "a3", SHEET, 'paperSize="8"'),
    ("margins", {"left": 0.25, "top": 1.5}, SHEET, 'left="0.25" right="0.7" top="1.5" bottom="0.75"'),
    ("margins", {"header": 0, "footer": 0.1}, SHEET, 'header="0" footer="0.1"'),
    ("margins", {"left": 50}, SHEET, '<pageMargins left="50" right="0.7"'),
    ("print_area", "A1:B3", WORKBOOK, '"_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$3<'),
    ("print_area", "B2", WORKBOOK, '"_xlnm.Print_Area" localSheetId="0">Sheet1!$B$2<'),
    ("print_area", "b:AA", WORKBOOK, '"_xlnm.Print_Area" localSheetId="0">Sheet1!$B:$AA<'),
    ("repeat_columns", "z:XFD", WORKBOOK, '"_xlnm.Print_Titles" localSheetId="0">Sheet1!$Z:$XFD<'),
    ("repeat_columns", "C:C", WORKBOOK, ">Sheet1!$C:$C<"),
    ("repeat_rows", 0, WORKBOOK, '"_xlnm.Print_Titles" localSheetId="0">Sheet1!$1:$1<'),
    ("repeat_rows", (1, 2), WORKBOOK, ">Sheet1!$2:$3<"),
    ("repeat_rows", [1, 2], WORKBOOK, ">Sheet1!$2:$3<"),
    ("repeat_columns", [0, 1], WORKBOOK, ">Sheet1!$A:$B<"),
    ("repeat_columns", range(1, 3), WORKBOOK, ">Sheet1!$B:$C<"),
    ("fit_to_pages", (1, 0), SHEET, 'fitToHeight="0"'),
    ("fit_to_pages", (2, 3), SHEET, 'fitToWidth="2" fitToHeight="3"'),
    ("fit_to_pages", [3, 2], SHEET, 'fitToWidth="3" fitToHeight="2"'),
    ("scale", 55, SHEET, 'scale="55"'),
    ("print_gridlines", True, SHEET, 'gridLines="1"'),
    ("print_headings", True, SHEET, 'headings="1"'),
    ("black_and_white", True, SHEET, 'blackAndWhite="1"'),
    ("draft", True, SHEET, 'draft="1"'),
    ("center_horizontally", True, SHEET, 'horizontalCentered="1"'),
    ("center_vertically", True, SHEET, 'verticalCentered="1"'),
    ("page_order", "over_then_down", SHEET, 'pageOrder="overThenDown"'),
    (
        "row_breaks",
        [3, 2, 3],
        SHEET,
        '<rowBreaks count="2" manualBreakCount="2"><brk id="2" max="16383" man="1"/><brk id="3"',
    ),
    ("column_breaks", (1,), SHEET, '<colBreaks count="1" manualBreakCount="1"><brk id="1" max="1048575"'),
    ("header", "&CPage &[Page] of &N", SHEET, "<oddHeader>&amp;CPage &amp;P of &amp;N</oddHeader>"),
    ("footer", "&LCuriouser && Curiouser", SHEET, "<oddFooter>&amp;LCuriouser &amp;&amp; Curiouser</oddFooter>"),
    ("header", "&C&&[Page]", SHEET, "<oddHeader>&amp;C&amp;&amp;[Page]</oddHeader>"),
    ("footer", "&L&&[Picture]", SHEET, "<oddFooter>&amp;L&amp;&amp;[Picture]</oddFooter>"),
    # An escaped ampersand, then a real code: '&&' and '&P'.
    ("footer", "&L&&&[Page]", SHEET, "<oddFooter>&amp;L&amp;&amp;&amp;P</oddFooter>"),
    ("header", "&C&&[Pag]&&[page]", SHEET, "<oddHeader>&amp;C&amp;&amp;[Pag]&amp;&amp;[page]</oddHeader>"),
    ("header_images", {"left": PNG}, SHEET, "<oddHeader>&amp;L&amp;G</oddHeader>"),
    ("footer_images", {"right": PNG}, SHEET, "<oddFooter>&amp;R&amp;G</oddFooter>"),
    ("header_footer_scale_with_doc", False, SHEET, 'scaleWithDoc="0"'),
    ("header_footer_align_with_margins", False, SHEET, 'alignWithMargins="0"'),
]


class TestEachKey:
    """Each key reaches the XML, and the control without it does not."""

    @pytest.mark.parametrize(
        ("key", "value", "part", "fragment"),
        ACCEPTED,
        ids=[f"{key}-{i}" for i, (key, *_rest) in enumerate(ACCEPTED)],
    )
    def test_key_is_written(self, key: str, value: Any, part: str, fragment: str, tmp_path: Path) -> None:
        """The key's fragment is in the part, and absent without page_setup."""
        with_key = tmp_path / "with.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), with_key, page_setup={key: value})  # type: ignore[misc]
        xlsxturbo.df_to_xlsx(_frame(), control)
        assert fragment in _part(with_key, part)
        assert fragment not in _part(control, part)

    def test_page_number_enables_explicit_numbering(self, tmp_path: Path) -> None:
        """The page number and the flag that enables it are separate attributes."""
        path = tmp_path / "pages.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "Print", {"page_setup": {"first_page_number": 37}})],
                              path, constant_memory=True)
        xml = _part(path, SHEET)
        assert 'firstPageNumber="37"' in xml
        assert 'useFirstPageNumber="1"' in xml

    def test_every_key_is_covered(self) -> None:
        """ACCEPTED names every key of PageSetupOptions."""
        keys = set(PageSetupOptions.__annotations__)
        assert keys == {key for key, *_rest in ACCEPTED}

    def test_a_partial_margins_dict_keeps_excels_defaults(self, tmp_path: Path) -> None:
        """The margins left out are Excel's defaults, not zero."""
        path = tmp_path / "m.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup={"margins": {"bottom": 2}})
        expected = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="2" header="0.3" footer="0.3"/>'
        assert expected in _part(path, SHEET)

    def test_false_and_none_write_nothing(self, tmp_path: Path) -> None:
        """A flag set to False and a key set to None leave the sheet as Excel's default."""
        path = tmp_path / "off.xlsx"
        control = tmp_path / "control.xlsx"
        setup: Any = {
            "print_gridlines": False,
            "draft": False,
            "orientation": None,
            "header_footer_scale_with_doc": True,
        }
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup=setup)
        xlsxturbo.df_to_xlsx(_frame(), control)
        assert _part(path, SHEET) == _part(control, SHEET)

    def test_repeat_rows_and_columns_share_one_name(self, tmp_path: Path) -> None:
        """Both repeats are one Print_Titles name, as Excel stores them."""
        path = tmp_path / "titles.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup={"repeat_rows": 0, "repeat_columns": 0})
        assert ">Sheet1!$A:$A,Sheet1!$1:$1<" in _part(path, WORKBOOK)

    def test_a_header_of_exactly_255_characters_is_written(self, tmp_path: Path) -> None:
        """The limit counts the codes shortened: '&[Page]' is two characters."""
        text = "x" * 253 + "&[Page]"
        path = tmp_path / "h.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup={"header": text})
        assert "x" * 253 + "&amp;P</oddHeader>" in _part(path, SHEET)

    def test_an_escaped_ampersand_before_g_is_not_a_picture(self, tmp_path: Path) -> None:
        """'&&G' is a literal ampersand and the letter G."""
        path = tmp_path / "g.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup={"footer": "&LR&&G"})
        assert "<oddFooter>&amp;LR&amp;&amp;G</oddFooter>" in _part(path, SHEET)

    def test_negative_zero_margin_is_written_as_zero(self, tmp_path: Path) -> None:
        """-0.0 is a margin of 0, not 'left="-0"'."""
        path = tmp_path / "z.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup={"margins": {"left": -0.0, "top": -0}})
        xml = _part(path, SHEET)
        assert '<pageMargins left="0" right="0.7" top="0" bottom="0.75"' in xml
        assert '"-0"' not in xml

    def test_lists_type_check_as_pairs(self, tmp_path: Path) -> None:
        """A list is a pair for the type checker too; no ignore comment is needed here."""
        setup: PageSetupOptions = {"repeat_rows": [0, 1], "repeat_columns": [0, 0], "fit_to_pages": [1, 0]}
        path = tmp_path / "l.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup=setup)
        assert ">Sheet1!$A:$A,Sheet1!$1:$2<" in _part(path, WORKBOOK)
        assert 'fitToHeight="0"' in _part(path, SHEET)

    def test_any_mapping_is_accepted(self, tmp_path: Path) -> None:
        """The option is annotated as a TypedDict; a read-only mapping works too."""
        path = tmp_path / "map.xlsx"
        setup = MappingProxyType({"orientation": "landscape", "margins": MappingProxyType({"left": 1})})
        xlsxturbo.df_to_xlsx(_frame(), path, page_setup=setup)  # type: ignore[arg-type]
        xml = _part(path, SHEET)
        assert 'orientation="landscape"' in xml
        assert 'left="1"' in xml


# (page_setup, exception class, regex the message must match)
REFUSED: list[tuple[Any, type[Exception], str]] = [
    ({"zoom": 100}, xlsxturbo.ConfigurationError, r"unknown option 'zoom'\. Valid: orientation, paper_size"),
    ({"orientation": "sideways"}, xlsxturbo.ConfigurationError, r"'orientation' must be 'portrait' or 'landscape'"),
    ({"orientation": 1}, xlsxturbo.ConfigurationTypeError, r"'orientation' must be a string, got int"),
    ({"first_page_number": True}, xlsxturbo.ConfigurationTypeError, r"'first_page_number' must be an integer"),
    ({"first_page_number": 0}, xlsxturbo.ConfigurationError, r"'first_page_number' must be between 1 and 65535"),
    ({"first_page_number": 65536}, xlsxturbo.ConfigurationError, r"'first_page_number' must be between 1 and 65535"),
    ({"paper_size": 119}, xlsxturbo.ConfigurationError, r"'paper_size' must be between 0 and 118, got 119"),
    ({"paper_size": -1}, xlsxturbo.ConfigurationError, r"'paper_size' must be between 0 and 118"),
    ({"paper_size": 48}, xlsxturbo.ConfigurationError, r"'paper_size' 48 is reserved"),
    ({"paper_size": 49}, xlsxturbo.ConfigurationError, r"'paper_size' 49 is reserved"),
    ({"paper_size": "a6"}, xlsxturbo.ConfigurationError, r"unknown 'paper_size' 'a6'\. Valid names: letter"),
    ({"paper_size": "A4"}, xlsxturbo.ConfigurationError, r"unknown 'paper_size' 'A4'\. Valid names: letter"),
    ({"paper_size": "Letter"}, xlsxturbo.ConfigurationError, r"unknown 'paper_size' 'Letter'"),
    ({"paper_size": True}, xlsxturbo.ConfigurationTypeError, r"'paper_size' must be an integer, got bool"),
    ({"paper_size": 9.0}, xlsxturbo.ConfigurationTypeError, r"'paper_size' must be an integer, got float"),
    ({"margins": 1}, xlsxturbo.ConfigurationTypeError, r"'margins' must be a dict, got int"),
    ({"margins": {"gutter": 1}}, xlsxturbo.ConfigurationError, r"\['margins'\]: unknown option 'gutter'"),
    (
        {"margins": {"left": -0.1}},
        xlsxturbo.ConfigurationError,
        r"\['margins'\]: 'left' must be a finite number of inches from 0 to 50, got -0\.1$",
    ),
    ({"margins": {"top": math.nan}}, xlsxturbo.ConfigurationError, r"\['margins'\]: 'top' must be a finite number"),
    ({"margins": {"top": math.inf}}, xlsxturbo.ConfigurationError, r"\['margins'\]: 'top' must be a finite number"),
    (
        {"margins": {"left": True}},
        xlsxturbo.ConfigurationTypeError,
        r"\['margins'\]: 'left' must be a number, got bool",
    ),
    ({"margins": {"left": "1"}}, xlsxturbo.ConfigurationTypeError, r"\['margins'\]: 'left' must be a number, got str"),
    (
        {"margins": {"right": 50.5}},
        xlsxturbo.ConfigurationError,
        r"\['margins'\]: 'right' must be a finite number of inches from 0 to 50, got 50\.5$",
    ),
    (
        {"margins": {"left": 1e300}},
        xlsxturbo.ConfigurationError,
        r"\['margins'\]: 'left' must be a finite number of inches from 0 to 50, got 1e300$",
    ),
    (
        {"margins": {"left": 10**400}},
        xlsxturbo.ConfigurationError,
        r"\['margins'\]: 'left' must be a finite number of inches from 0 to 50, got an integer far outside",
    ),
    ({"print_area": "A1048577"}, xlsxturbo.ConfigurationError, r"'print_area'.*last row"),
    ({"print_area": "A:XFD"}, xlsxturbo.ConfigurationError, r"'print_area'.*whole sheet"),
    ({"print_area": "B:A"}, xlsxturbo.ConfigurationError, r"'print_area'.*first column"),
    ({"print_area": "A:XFE"}, xlsxturbo.ConfigurationError, r"'print_area'.*XFD"),
    ({"print_area": "A:B2"}, xlsxturbo.ConfigurationError, r"'print_area'.*no row number"),
    *[({"repeat_columns": value}, xlsxturbo.ConfigurationTypeError, r"'repeat_columns'.*A:B")
      for value in ("A", "B:A", "A:XFE", "A1:B2", "A:B:C", "A:", ":B", "ß:C")],
    ({"print_area": "B2:A1"}, xlsxturbo.ConfigurationError, r"'print_area': Invalid cell range 'B2:A1'"),
    ({"print_area": "A1:XFD1048576"}, xlsxturbo.ConfigurationError, r"'print_area' 'A1:XFD1048576' is the whole sheet"),
    (
        {"print_area": "A1:A1048577"},
        xlsxturbo.ConfigurationError,
        r"'print_area' 'A1:A1048577' goes past Excel's last row",
    ),
    ({"print_area": 5}, xlsxturbo.ConfigurationTypeError, r"'print_area' must be a string, got int"),
    (
        {"repeat_rows": (2, 1)},
        xlsxturbo.ConfigurationError,
        r"'repeat_rows' first must not be after last, got \(2, 1\)",
    ),
    (
        {"repeat_rows": (0, 1, 2)},
        xlsxturbo.ConfigurationError,
        r"'repeat_rows' must be an index or a \(first, last\) pair, got 3 elements",
    ),
    ({"repeat_rows": -1}, xlsxturbo.ConfigurationError, r"'repeat_rows' must be between 0 and 1048575, got -1"),
    ({"repeat_rows": 1048576}, xlsxturbo.ConfigurationError, r"'repeat_rows' must be between 0 and 1048575"),
    (
        {"repeat_rows": "1:2"},
        xlsxturbo.ConfigurationTypeError,
        r"'repeat_rows' must be an index or a \(first, last\) pair, got str",
    ),
    (
        {"repeat_rows": True},
        xlsxturbo.ConfigurationTypeError,
        r"'repeat_rows' must be an index or a \(first, last\) pair, got bool",
    ),
    ({"repeat_rows": (0, True)}, xlsxturbo.ConfigurationTypeError, r"'repeat_rows' last must be an integer, got bool"),
    ({"repeat_columns": 16384}, xlsxturbo.ConfigurationError, r"'repeat_columns' must be between 0 and 16383"),
    (
        {"repeat_columns": [3, 1]},
        xlsxturbo.ConfigurationError,
        r"'repeat_columns' first must not be after last, got \(3, 1\)",
    ),
    (
        {"repeat_columns": False},
        xlsxturbo.ConfigurationTypeError,
        r"'repeat_columns' must be an index or a \(first, last\) pair, got bool",
    ),
    (
        {"repeat_rows": [0, 1, 2]},
        xlsxturbo.ConfigurationError,
        r"'repeat_rows' must be an index or a \(first, last\) pair, got 3 elements",
    ),
    (
        {"repeat_rows": b"ab"},
        xlsxturbo.ConfigurationTypeError,
        r"'repeat_rows' must be an index or a \(first, last\) pair, got bytes",
    ),
    (
        {"repeat_rows": 10**30},
        xlsxturbo.ConfigurationError,
        r"'repeat_rows' must be between 0 and 1048575, got an integer far outside that range",
    ),
    (
        {"fit_to_pages": "12"},
        xlsxturbo.ConfigurationTypeError,
        r"'fit_to_pages' must be a \(width, height\) pair, got str",
    ),
    ({"fit_to_pages": (0, 0)}, xlsxturbo.ConfigurationError, r"'fit_to_pages' is \(0, 0\)"),
    (
        {"fit_to_pages": 1},
        xlsxturbo.ConfigurationTypeError,
        r"'fit_to_pages' must be a \(width, height\) pair, got int",
    ),
    (
        {"fit_to_pages": (1,)},
        xlsxturbo.ConfigurationError,
        r"'fit_to_pages' must be a \(width, height\) pair, got 1 elements",
    ),
    ({"fit_to_pages": (1, 40000)}, xlsxturbo.ConfigurationError, r"'fit_to_pages' height must be between 0 and 32767"),
    ({"fit_to_pages": (-1, 1)}, xlsxturbo.ConfigurationError, r"'fit_to_pages' width must be between 0 and 32767"),
    ({"scale": 9}, xlsxturbo.ConfigurationError, r"'scale' must be between 10 and 400, got 9"),
    ({"scale": 401}, xlsxturbo.ConfigurationError, r"'scale' must be between 10 and 400, got 401"),
    ({"scale": 50.0}, xlsxturbo.ConfigurationTypeError, r"'scale' must be an integer, got float"),
    ({"scale": True}, xlsxturbo.ConfigurationTypeError, r"'scale' must be an integer, got bool"),
    (
        {"scale": 10**30},
        xlsxturbo.ConfigurationError,
        r"'scale' must be between 10 and 400, got an integer far outside that range",
    ),
    ({"print_gridlines": 1}, xlsxturbo.ConfigurationTypeError, r"'print_gridlines' must be a bool, got int"),
    ({"print_headings": "yes"}, xlsxturbo.ConfigurationTypeError, r"'print_headings' must be a bool, got str"),
    ({"black_and_white": 1}, xlsxturbo.ConfigurationTypeError, r"'black_and_white' must be a bool"),
    ({"draft": 1}, xlsxturbo.ConfigurationTypeError, r"'draft' must be a bool"),
    ({"center_horizontally": 1}, xlsxturbo.ConfigurationTypeError, r"'center_horizontally' must be a bool"),
    ({"center_vertically": 1}, xlsxturbo.ConfigurationTypeError, r"'center_vertically' must be a bool"),
    (
        {"header_footer_scale_with_doc": 0},
        xlsxturbo.ConfigurationTypeError,
        r"'header_footer_scale_with_doc' must be a bool",
    ),
    (
        {"header_footer_align_with_margins": 0},
        xlsxturbo.ConfigurationTypeError,
        r"'header_footer_align_with_margins' must be a bool",
    ),
    (
        {"page_order": "across"},
        xlsxturbo.ConfigurationError,
        r"'page_order' must be 'down_then_over' or 'over_then_down', got 'across'",
    ),
    ({"page_order": 1}, xlsxturbo.ConfigurationTypeError, r"'page_order' must be a string, got int"),
    ({"row_breaks": [0]}, xlsxturbo.ConfigurationError, r"'row_breaks'\[0\] is 0"),
    ({"row_breaks": [5, 1048576]}, xlsxturbo.ConfigurationError, r"'row_breaks'\[1\] must be between 0 and 1048575"),
    ({"row_breaks": "12"}, xlsxturbo.ConfigurationTypeError, r"'row_breaks' must be a list of integers, got str"),
    ({"row_breaks": 12}, xlsxturbo.ConfigurationTypeError, r"'row_breaks' must be a list of integers, got int"),
    ({"row_breaks": [1.5]}, xlsxturbo.ConfigurationTypeError, r"'row_breaks'\[0\] must be an integer, got float"),
    (
        {"row_breaks": list(range(1, 1025))},
        xlsxturbo.ConfigurationError,
        r"'row_breaks' has 1024 breaks, and Excel keeps at most 1023",
    ),
    ({"column_breaks": [0]}, xlsxturbo.ConfigurationError, r"'column_breaks'\[0\] is 0"),
    ({"column_breaks": [16384]}, xlsxturbo.ConfigurationError, r"'column_breaks'\[0\] must be between 0 and 16383"),
    ({"header": "x" * 256}, xlsxturbo.ConfigurationError, r"'header' is 256 characters long"),
    (
        {"footer": "x" * 254 + "&[Pages]"},
        xlsxturbo.ConfigurationError,
        r"'footer' is 256 characters long with the codes shortened",
    ),
    ({"header": "&L&G"}, xlsxturbo.ConfigurationError, r"'header' contains a picture code"),
    ({"footer": "&C&[Picture]"}, xlsxturbo.ConfigurationError, r"'footer' contains a picture code"),
    ({"header_images": []}, xlsxturbo.ConfigurationTypeError, "header_images.*mapping"),
    ({"footer_images": {"top": PNG}}, xlsxturbo.ConfigurationError, "footer_images.*top"),
    ({"header_images": {"center": 4}}, xlsxturbo.ConfigurationTypeError, "header_images.*center.*bytes"),
    ({"header": "&L&&L&G", "header_images": {"left": PNG}}, xlsxturbo.ConfigurationError, "escaped section"),
    ({"header": "&G", "header_images": {"center": PNG}}, xlsxturbo.ConfigurationError, "picture code without"),
    ({"footer": "&L&G&G", "footer_images": {"left": PNG}}, xlsxturbo.ConfigurationError, "two picture codes"),
    ({"header": "&L&&G", "header_images": {"left": PNG}}, xlsxturbo.ConfigurationError, "needs a picture code"),
    ({"footer": "&R&G", "footer_images": {"left": PNG}}, xlsxturbo.ConfigurationError, "left"),
    ({"header": 5}, xlsxturbo.ConfigurationTypeError, r"'header' must be a string, got int"),
    ({"footer": 5.0}, xlsxturbo.ConfigurationTypeError, r"'footer' must be a string, got float"),
    ({"header": "x" * 248 + "&&[Page]"}, xlsxturbo.ConfigurationError, r"'header' is 256 characters long"),
    ({"scale": 50, "fit_to_pages": (1, 0)}, xlsxturbo.ConfigurationError, r"'scale' and 'fit_to_pages' are both set"),
    (
        {"fit_to_pages": (1, 0), "row_breaks": [3]},
        xlsxturbo.ConfigurationError,
        r"'fit_to_pages' and 'row_breaks' are both set",
    ),
    (
        {"fit_to_pages": (1, 0), "column_breaks": [1]},
        xlsxturbo.ConfigurationError,
        r"'fit_to_pages' and 'column_breaks' are both set",
    ),
    ({1: True}, xlsxturbo.ConfigurationTypeError, r"page_setup: keys must be strings, got int"),
]


class TestRefused:
    """Every bad value is refused before the workbook is written, with its context."""

    @pytest.mark.parametrize(
        ("setup", "error", "pattern"),
        REFUSED,
        ids=[f"refused-{i}" for i in range(len(REFUSED))],
    )
    def test_df_to_xlsx_names_the_sheet_option_and_key(
        self, setup: Any, error: type[Exception], pattern: str, tmp_path: Path
    ) -> None:
        """The message starts with the sheet and the option."""
        path = tmp_path / "bad.xlsx"
        with pytest.raises(error, match=pattern) as caught:
            xlsxturbo.df_to_xlsx(_frame(), path, sheet_name="Report", page_setup=setup)
        assert str(caught.value).startswith("sheet 'Report': page_setup")
        assert not path.exists()

    @pytest.mark.parametrize(("setup", "error", "pattern"), REFUSED[:6])
    def test_a_per_sheet_dict_names_the_entry(
        self, setup: Any, error: type[Exception], pattern: str, tmp_path: Path
    ) -> None:
        """A per-sheet failure names the entry's index and sheet."""
        with pytest.raises(error, match=pattern) as caught:
            xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B", {"page_setup": setup})], tmp_path / "bad.xlsx")
        assert str(caught.value).startswith("sheets[1] ('B'): page_setup")

    def test_a_workbook_wide_failure_names_the_option(self, tmp_path: Path) -> None:
        """The keyword of dfs_to_xlsx belongs to no single sheet."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.dfs_to_xlsx([(_frame(), "A")], tmp_path / "bad.xlsx", page_setup={"scale": 5})
        assert str(caught.value).startswith("page_setup: 'scale'")

    def test_a_non_dict_is_refused(self, tmp_path: Path) -> None:
        """page_setup itself must be a dict."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="expected dict for 'page_setup', got str"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", page_setup="landscape")  # type: ignore[arg-type]
        pattern = r"sheets\[0\] \('A'\): page_setup must be a dict, got str"
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=pattern):
            xlsxturbo.dfs_to_xlsx([(_frame(), "A", {"page_setup": "landscape"})], tmp_path / "bad.xlsx")  # type: ignore[typeddict-item]

    def test_no_message_reaches_stderr(self, tmp_path: Path, capfd: pytest.CaptureFixture[str]) -> None:
        """The values the crate would only warn about never reach it."""
        for setup in ({"scale": 5}, {"header": "x" * 300}):
            with pytest.raises(xlsxturbo.ConfigurationError):
                xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", page_setup=setup)  # type: ignore[arg-type]
        assert capfd.readouterr().err == ""


class TestPrintNameCollisions:
    """A defined name may not duplicate the print name page_setup defines."""

    @pytest.mark.parametrize(
        ("name", "setup"),
        [
            ("Sheet1!Print_Area", {"print_area": "A1:B2"}),
            ("Sheet1!print_area", {"print_area": "A1:B2"}),
            ("Sheet1!PRINT_TITLES", {"repeat_rows": 0}),
            ("Sheet1!Print_Titles", {"repeat_rows": 0}),
            ("Sheet1!Print_Titles", {"repeat_columns": 0}),
        ],
    )
    def test_the_same_name_on_the_same_sheet_is_refused(self, name: str, setup: Any, tmp_path: Path) -> None:
        """Two definitions of one print name on one sheet."""
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=re.escape(f"defined_names['{name}'] collides")):
            xlsxturbo.df_to_xlsx(
                _frame(), tmp_path / "bad.xlsx", page_setup=setup, defined_names={name: "=Sheet1!$A$1"}
            )

    def test_the_workbook_wide_keyword_is_checked(self, tmp_path: Path) -> None:
        """dfs_to_xlsx's keyword claims the print name on every sheet that takes it."""
        pattern = re.escape("defined_names['B!Print_Area'] collides")
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=pattern):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A"), (_frame(), "B")],
                tmp_path / "bad.xlsx",
                page_setup={"print_area": "A1:B2"},
                defined_names={"B!Print_Area": "=B!$A$1"},
            )

    def test_an_empty_per_sheet_dict_lets_the_defined_name_through(self, tmp_path: Path) -> None:
        """'{}' turns the keyword off for that sheet, so its own Print_Area is the only one."""
        path = tmp_path / "ok.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "A", {"page_setup": {}}), (_frame(), "B")],
            path,
            page_setup={"print_area": "A1:B2"},
            defined_names={"A!Print_Area": "=A!$A$1:$B$3"},
        )
        xml = _part(path, WORKBOOK)
        assert '<definedName name="Print_Area" localSheetId="0">A!$A$1:$B$3</definedName>' in xml
        assert '<definedName name="_xlnm.Print_Area" localSheetId="1">B!$A$1:$B$2</definedName>' in xml
        assert 'name="_xlnm.Print_Area" localSheetId="0"' not in xml

    @pytest.mark.parametrize("entry_point", ["df_to_xlsx", "dfs_to_xlsx"])
    def test_control_a_print_area_defined_name_without_page_setup_is_written(
        self, entry_point: str, tmp_path: Path
    ) -> None:
        """The check only runs beside page_setup; on its own the name is written as given."""
        path = tmp_path / "ok.xlsx"
        names = {"Sheet1!Print_Area": "=Sheet1!$A$1:$B$2"}
        if entry_point == "df_to_xlsx":
            xlsxturbo.df_to_xlsx(_frame(), path, defined_names=names)
        else:
            xlsxturbo.dfs_to_xlsx([(_frame(), "Sheet1")], path, defined_names=names)
        assert '<definedName name="Print_Area" localSheetId="0">Sheet1!$A$1:$B$2</definedName>' in _part(
            path, WORKBOOK
        )

    def test_the_sheet_qualifier_is_compared_exactly(self, tmp_path: Path) -> None:
        """'sheet1!' names no sheet of the workbook; the save says so, not the collision check.

        The writer looks the sheet up by its exact name, so a folded comparison
        would report a collision that removing print_area does not cure.
        """
        names = {"sheet1!Print_Area": "=Sheet1!$A$1"}
        with pytest.raises(xlsxturbo.XlsxTurboError) as with_setup:
            xlsxturbo.df_to_xlsx(
                _frame(), tmp_path / "a.xlsx", page_setup={"print_area": "A1:B2"}, defined_names=names
            )
        with pytest.raises(xlsxturbo.XlsxTurboError) as without_setup:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "a.xlsx", defined_names=names)
        assert "collides" not in str(with_setup.value)
        assert "Unknown worksheet name 'sheet1'" in str(with_setup.value)
        assert type(with_setup.value) is type(without_setup.value)
        assert str(with_setup.value) == str(without_setup.value)

    def test_quoted_sheet_names_are_matched(self, tmp_path: Path) -> None:
        """The sheet qualifier is compared unquoted."""
        with pytest.raises(xlsxturbo.WorkbookValidationError, match="on sheet 'My Sheet'"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "My Sheet", {"page_setup": {"print_area": "A1:B2"}})],
                tmp_path / "bad.xlsx",
                defined_names={"'My Sheet'!Print_Area": "='My Sheet'!$A$1"},
            )

    def test_controls_another_sheet_or_another_name_are_accepted(self, tmp_path: Path) -> None:
        """Another sheet's name, a workbook-wide name or an unset print area do not collide."""
        path = tmp_path / "ok.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "A", {"page_setup": {"print_area": "A1:B2"}}), (_frame(), "B")],
            path,
            defined_names={"B!Print_Area": "=B!$A$1", "Print_Area": "=A!$A$1"},
        )
        xlsxturbo.df_to_xlsx(
            _frame(), path, page_setup={"repeat_rows": 0}, defined_names={"Sheet1!Print_Area": "=Sheet1!$A$1"}
        )
        assert "_xlnm.Print_Titles" in _part(path, WORKBOOK)


class TestEntryPoints:
    """dfs_to_xlsx takes it workbook-wide and per sheet; constant_memory keeps it."""

    def test_the_keyword_applies_to_every_sheet(self, tmp_path: Path) -> None:
        """The workbook-wide default reaches each sheet."""
        path = tmp_path / "wb.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], path, page_setup={"orientation": "landscape"})
        for n in (1, 2):
            assert 'orientation="landscape"' in _part(path, f"xl/worksheets/sheet{n}.xml")

    def test_a_per_sheet_dict_replaces_the_keyword(self, tmp_path: Path) -> None:
        """Override, empty-dict off switch, and None inheriting, side by side."""
        path = tmp_path / "wb.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [
                (_frame(), "Over", {"page_setup": {"scale": 80}}),
                (_frame(), "Off", {"page_setup": {}}),
                (_frame(), "Inherit", {"page_setup": None}),
            ],
            path,
            page_setup={"orientation": "landscape"},
        )
        over, off, inherit = (_part(path, f"xl/worksheets/sheet{n}.xml") for n in (1, 2, 3))
        assert 'scale="80"' in over
        assert 'orientation="portrait"' in over
        assert "<pageSetup" not in off
        assert 'orientation="landscape"' in inherit

    def test_constant_memory_writes_it_without_a_warning(self, tmp_path: Path) -> None:
        """Set after the rows, the crate still writes every page setting of a streamed sheet."""
        setup: Any = {
            "orientation": "landscape",
            "fit_to_pages": (1, 0),
            "print_area": "A1:B6",
            "repeat_rows": 0,
            "header": "&CTitle",
            "print_gridlines": True,
            "margins": {"left": 0.2},
        }
        path = tmp_path / "cm.xlsx"
        control = tmp_path / "plain.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.df_to_xlsx(_frame(), path, page_setup=setup, constant_memory=True)
        xlsxturbo.df_to_xlsx(_frame(), control, page_setup=setup)
        streamed = _part(path, SHEET)
        for fragment in ('orientation="landscape"', 'fitToPage="1"', "<oddHeader>", 'gridLines="1"', 'left="0.2"'):
            assert fragment in streamed
        assert _part(path, WORKBOOK) == _part(control, WORKBOOK)
        assert "_xlnm.Print_Area" in _part(path, WORKBOOK)
        tail = streamed[streamed.index("</sheetData>") :]
        assert tail == _part(control, SHEET)[_part(control, SHEET).index("</sheetData>") :]

    def test_dfs_constant_memory_per_sheet(self, tmp_path: Path) -> None:
        """The per-sheet dict reaches a streamed sheet too."""
        path = tmp_path / "cm.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A", {"page_setup": {"paper_size": "a4"}})], path, constant_memory=True
            )
        assert 'paperSize="9"' in _part(path, SHEET)


class TestSeveralFrames:
    """On a sheet with several frames page_setup describes the sheet: the first entry decides."""

    # A later entry that does not set page_setup still inherits the workbook-wide
    # keyword, which is where "the first entry decides" can go wrong: applying
    # the later entry's setup too would add the keyword's settings to the sheet.

    def test_the_first_entrys_dict_wins_over_the_keyword_a_later_entry_inherits(self, tmp_path: Path) -> None:
        """Only the first entry's setup reaches the sheet."""
        path = tmp_path / "s.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "S", {"page_setup": {"row_breaks": [3]}}), (_frame(), "S", {"startrow": 8})],
            path,
            page_setup={"orientation": "landscape", "print_area": "A1:B15"},
        )
        xml = _part(path, SHEET)
        assert '<brk id="3"' in xml
        assert 'orientation="landscape"' not in xml
        assert "_xlnm.Print_Area" not in _part(path, WORKBOOK)

    def test_an_empty_first_dict_keeps_the_keyword_off_the_shared_sheet(self, tmp_path: Path) -> None:
        """'{}' on the first entry turns the keyword off for the sheet, later frames included."""
        path = tmp_path / "s.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "S", {"page_setup": {}}), (_frame(), "S", {"startrow": 8})],
            path,
            page_setup={"print_area": "A1:B15"},
            defined_names={"S!Print_Area": "=S!$A$1"},
        )
        xml = _part(path, WORKBOOK)
        assert "_xlnm.Print_Area" not in xml
        assert '<definedName name="Print_Area" localSheetId="0">S!$A$1</definedName>' in xml
        assert "<pageSetup" not in _part(path, SHEET)

    def test_a_later_entry_may_not_set_it(self, tmp_path: Path) -> None:
        """Refused by name, like every whole-sheet option."""
        pattern = r"sheets\[1\] \('S'\): 'page_setup' describes the whole sheet"
        with pytest.raises(xlsxturbo.ConfigurationError, match=pattern):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "S"), (_frame(), "S", {"startrow": 8, "page_setup": {"scale": 50}})],
                tmp_path / "s.xlsx",
            )


class TestExportOptions:
    """The bundle carries page_setup to both lowerings."""

    def test_both_lowerings_carry_it(self, tmp_path: Path) -> None:
        """As a keyword and as a per-sheet option."""
        bundle = ExportOptions(page_setup={"orientation": "landscape"})
        a = tmp_path / "a.xlsx"
        b = tmp_path / "b.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), a, **bundle.as_kwargs())
        xlsxturbo.dfs_to_xlsx([(_frame(), "Sheet1", bundle.as_sheet_options())], b)
        assert 'orientation="landscape"' in _part(a, SHEET)
        assert 'orientation="landscape"' in _part(b, SHEET)


class TestPrintImages:
    """Check all six print slots, their image relationships and the embedded bytes."""

    @pytest.mark.parametrize("stream", [False, True])
    def test_positions(self, tmp_path: Path, stream: bool) -> None:
        """Escaped picture markers stay literal and shared image data is reused."""
        from tests.test_media_options import _png

        logo = tmp_path / "logo.png"
        logo.write_bytes(_png(8, 3))
        path = tmp_path / "print.xlsx"
        setup: PageSetupOptions = {
            "header": "&L&&G&G&C&[Picture]&R&G",
            "header_images": MappingProxyType({"right": PNG, "left": str(logo), "center": PNG}),
            "footer_images": {"left": PNG, "center": str(logo), "right": PNG},
        }
        xlsxturbo.dfs_to_xlsx([(_frame(), "Print", {"page_setup": setup}), (_frame(), "Plain")],
                              path, constant_memory=stream)
        xml = _part(path, SHEET)
        assert "<oddHeader>&amp;L&amp;&amp;G&amp;G&amp;C&amp;G&amp;R&amp;G</oddHeader>" in xml
        assert "<oddFooter>&amp;L&amp;G&amp;C&amp;G&amp;R&amp;G</oddFooter>" in xml
        assert '<legacyDrawingHF r:id="rId1"/>' in xml
        assert "legacyDrawingHF" not in _part(path, "xl/worksheets/sheet2.xml")
        assert 'Target="../drawings/vmlDrawing1.vml"' in _part(path, "xl/worksheets/_rels/sheet1.xml.rels")
        vml = _part(path, "xl/drawings/vmlDrawing1.vml")
        rels = _part(path, "xl/drawings/_rels/vmlDrawing1.vml.rels")
        targets = dict(re.findall(r'Id="(rId\d+)" [^>]*Target="\.\./(media/[^"]+)"', rels))
        slots = re.findall(r'<v:shape id="([LCR][HF])" [^>]*><v:imagedata o:relid="(rId\d+)"', vml)
        assert sorted(slot for slot, _ in slots) == ["CF", "CH", "LF", "LH", "RF", "RH"]
        with zipfile.ZipFile(path) as book:
            for slot, rel in slots:
                assert book.read("xl/" + targets[rel]) == (logo.read_bytes() if slot in ("LH", "CF") else PNG)

    @pytest.mark.parametrize("bad", [b"invalid image", "missing-image.png"])
    def test_bad_image(self, tmp_path: Path, bad: bytes | str) -> None:
        """Image loading failures name the option and section, leaving no file."""
        path = tmp_path / "broken.xlsx"
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"footer_images.*right"):
            xlsxturbo.df_to_xlsx(_frame(), path, page_setup={"footer_images": {"right": bad}})
        assert not path.exists()
