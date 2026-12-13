"""Tests for ``properties``: the document properties of the workbook.

Every accepted key is checked in the written XML part, against a control written
by the same call without ``properties``, which must not carry the fragment. The
summary keys are in ``docProps/core.xml`` and ``docProps/app.xml``; custom
properties are in ``docProps/custom.xml``, which a workbook without them does
not have.
"""

from __future__ import annotations

import time
import warnings
import zipfile
from datetime import UTC, date, datetime, timedelta, timezone, tzinfo
from pathlib import Path
from types import MappingProxyType
from typing import Any

import numpy as np
import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo import ExportOptions
from xlsxturbo.types import DocumentProperties

CORE = "docProps/core.xml"
APP = "docProps/app.xml"
CUSTOM = "docProps/custom.xml"


def _untyped(value: Any) -> Any:
    """A deliberately ill-typed argument, passed past the type checker."""
    return value


def _frame() -> pd.DataFrame:
    """Two columns, three rows."""
    return pd.DataFrame({"Name": ["a", "b", "c"], "Score": [1, 2, 3]})


def _part(path: str | Path, part: str) -> str:
    """One part of the written package, as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(part).decode("utf-8")


def _members(path: str | Path) -> dict[str, bytes]:
    """Every member of the written package."""
    with zipfile.ZipFile(path) as package:
        return {name: package.read(name) for name in package.namelist()}


def _without_timestamps(xml: str) -> str:
    """``docProps/core.xml`` with the two timestamps blanked."""
    import re

    return re.sub(r"(<dcterms:(created|modified)[^>]*>)[^<]*", r"\1", xml)


# (key, value, part, fragment the key must write)
ACCEPTED: list[tuple[str, Any, str, str]] = [
    ("title", "Sales & <costs>", CORE, "<dc:title>Sales &amp; &lt;costs&gt;</dc:title>"),
    ("subject", "Quarterly", CORE, "<dc:subject>Quarterly</dc:subject>"),
    ("author", "J. Doe", CORE, "<dc:creator>J. Doe</dc:creator>"),
    ("author", "J. Doe", CORE, "<cp:lastModifiedBy>J. Doe</cp:lastModifiedBy>"),
    ("manager", "M. Boss", APP, "<Manager>M. Boss</Manager>"),
    ("company", "ACME Ltd", APP, "<Company>ACME Ltd</Company>"),
    ("category", "Reports", CORE, "<cp:category>Reports</cp:category>"),
    ("keywords", "sales, q3", CORE, "<cp:keywords>sales, q3</cp:keywords>"),
    ("comments", "Line one\nline two", CORE, "<dc:description>Line one\nline two</dc:description>"),
    ("status", "Draft", CORE, "<cp:contentStatus>Draft</cp:contentStatus>"),
    ("hyperlink_base", "https://example.com/docs/", APP, "<HyperlinkBase>https://example.com/docs/</HyperlinkBase>"),
    # Non-ASCII is written as it is.
    ("title", "Übersicht für Größen", CORE, "<dc:title>Übersicht für Größen</dc:title>"),
    ("title", "数据", CORE, "<dc:title>数据</dc:title>"),
    (
        "created",
        datetime(2024, 5, 1, 9, 30, 5, tzinfo=UTC),
        CORE,
        '<dcterms:created xsi:type="dcterms:W3CDTF">2024-05-01T09:30:05Z</dcterms:created>',
    ),
    (
        "created",
        datetime(2024, 5, 1, 9, 30, 5, tzinfo=UTC),
        CORE,
        '<dcterms:modified xsi:type="dcterms:W3CDTF">2024-05-01T09:30:05Z</dcterms:modified>',
    ),
    # Converted to UTC, and cut to the second.
    (
        "created",
        datetime(2024, 5, 1, 0, 30, 5, 999999, tzinfo=timezone(timedelta(hours=2))),
        CORE,
        ">2024-04-30T22:30:05Z<",
    ),
    ("created", datetime(1900, 1, 1, tzinfo=UTC), CORE, ">1900-01-01T00:00:00Z<"),
    ("created", datetime(9999, 12, 31, 23, 59, 59, tzinfo=UTC), CORE, ">9999-12-31T23:59:59Z<"),
    ("created", pd.Timestamp("2024-03-04 05:06:07", tz="Europe/Berlin"), CORE, ">2024-03-04T04:06:07Z<"),
]


class TestEachKey:
    """Each key reaches its XML part, and the control without it does not."""

    @pytest.mark.parametrize(
        ("key", "value", "part", "fragment"),
        ACCEPTED,
        ids=[f"{key}-{i}" for i, (key, *_rest) in enumerate(ACCEPTED)],
    )
    def test_key_is_written(self, key: str, value: Any, part: str, fragment: str, tmp_path: Path) -> None:
        """The key's fragment is in its part, and absent without properties."""
        with_key = tmp_path / "with.xlsx"
        control = tmp_path / "control.xlsx"
        props: Any = {key: value}
        xlsxturbo.df_to_xlsx(_frame(), with_key, properties=props)
        xlsxturbo.df_to_xlsx(_frame(), control)
        assert fragment in _part(with_key, part)
        assert fragment not in _part(control, part)

    def test_every_key_is_covered(self) -> None:
        """Every key of DocumentProperties has a test that it is written."""
        elsewhere = {"custom"}  # TestCustom
        keys = set(DocumentProperties.__annotations__)
        assert keys == {key for key, *_rest in ACCEPTED} | elsewhere

    def test_all_keys_together(self, tmp_path: Path) -> None:
        """Every summary key in one call lands in its place."""
        path = tmp_path / "all.xlsx"
        props: DocumentProperties = {
            "title": "T",
            "subject": "S",
            "author": "A",
            "manager": "M",
            "company": "C",
            "category": "Cat",
            "keywords": "K",
            "comments": "Com",
            "status": "St",
            "hyperlink_base": "H",
            "created": datetime(2020, 2, 29, 12, 0, tzinfo=UTC),
        }
        xlsxturbo.df_to_xlsx(_frame(), path, properties=props)
        core = _part(path, CORE)
        app = _part(path, APP)
        for fragment in (
            "<dc:title>T</dc:title>",
            "<dc:subject>S</dc:subject>",
            "<dc:creator>A</dc:creator>",
            "<cp:keywords>K</cp:keywords>",
            "<dc:description>Com</dc:description>",
            "<cp:category>Cat</cp:category>",
            "<cp:contentStatus>St</cp:contentStatus>",
            ">2020-02-29T12:00:00Z<",
        ):
            assert fragment in core
        for fragment in ("<Manager>M</Manager>", "<Company>C</Company>", "<HyperlinkBase>H</HyperlinkBase>"):
            assert fragment in app

    def test_longest_accepted_value(self, tmp_path: Path) -> None:
        """255 characters are accepted, and an astral character counts as two, as in Excel."""
        path = tmp_path / "long.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"title": "x" * 255, "subject": "\U0001f600" * 127 + "x"})
        assert "x" * 255 in _part(path, CORE)
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"'subject' is 256 characters long"):
            xlsxturbo.df_to_xlsx(_frame(), path, properties={"subject": "\U0001f600" * 128})

    def test_tab_is_kept(self, tmp_path: Path) -> None:
        """A tab is allowed in a value."""
        path = tmp_path / "tab.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"keywords": "a\tb"})
        assert "<cp:keywords>a\tb</cp:keywords>" in _part(path, CORE)


class TestNothingSet:
    """``None``, ``{}`` and keys set to ``None`` leave the workbook as it was."""

    @pytest.mark.parametrize(
        "props",
        [None, {}, {"title": None, "custom": None}, {"custom": {}}],
        ids=["none", "empty", "none-keys", "empty-custom"],
    )
    def test_same_file_as_without(self, props: Any, tmp_path: Path) -> None:
        """Every member is identical to the control's; core.xml up to its timestamps."""
        path = tmp_path / "with.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties=props)
        xlsxturbo.df_to_xlsx(_frame(), control)
        written, expected = _members(path), _members(control)
        assert list(written) == list(expected)
        for name in written:
            if name == CORE:
                assert _without_timestamps(written[name].decode()) == _without_timestamps(expected[name].decode())
            else:
                assert written[name] == expected[name], name

    def test_empty_string_writes_nothing(self, tmp_path: Path) -> None:
        """An empty title is not written, as the writer leaves out an empty field."""
        path = tmp_path / "empty.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"title": ""})
        assert "<dc:title>" not in _part(path, CORE)


class TestCreated:
    """A fixed ``created`` makes two exports byte-identical."""

    def test_two_exports_are_byte_identical(self, tmp_path: Path) -> None:
        """Every member, docProps/core.xml included, is identical across a clock second."""
        props: DocumentProperties = {
            "created": datetime(2024, 1, 1, tzinfo=UTC),
            "title": "Fixed",
            "custom": {"When": datetime(2024, 1, 2, tzinfo=UTC), "N": 1},
        }
        first = tmp_path / "first.xlsx"
        second = tmp_path / "second.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), first, table_style="Medium9", autofit=True, properties=props)
        # The timestamp has one-second resolution: without the wait the files
        # would be identical for a reason unrelated to `created`.
        time.sleep(1.1)
        xlsxturbo.df_to_xlsx(_frame(), second, table_style="Medium9", autofit=True, properties=props)
        a, b = _members(first), _members(second)
        assert list(a) == list(b)
        assert {name for name in a if a[name] != b[name]} == set()
        assert first.read_bytes() == second.read_bytes()

    def test_scoped_names_with_equal_formulas_are_reproducible(self, tmp_path: Path) -> None:
        """Local names can share both the name and formula across scopes."""
        from xml.etree import ElementTree

        frames = [(_frame(), f"Sheet{i}") for i in range(8)]
        names = {f"{sheet}!Rate": "=Sheet0!$A$2" for _, sheet in frames}
        props: DocumentProperties = {"created": datetime(2024, 1, 1, tzinfo=UTC)}
        first = tmp_path / "first.xlsx"
        second = tmp_path / "second.xlsx"
        xlsxturbo.dfs_to_xlsx(frames, first, defined_names=names, properties=props)
        xlsxturbo.dfs_to_xlsx(frames, second, defined_names=dict(reversed(names.items())), properties=props)
        workbook = ElementTree.fromstring(_part(first, "xl/workbook.xml"))  # noqa: S314 - our own output
        scoped = workbook.findall(".//{*}definedName")
        assert [(n.get("name"), n.get("localSheetId"), n.text) for n in scoped] == [
            ("Rate", str(i), "Sheet0!$A$2") for i in range(len(frames))
        ]
        assert first.read_bytes() == second.read_bytes()

    def test_control_differs_without_created(self, tmp_path: Path) -> None:
        """Without created, core.xml differs across a clock second: the test above can fail."""
        first = tmp_path / "first.xlsx"
        second = tmp_path / "second.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), first, properties={"title": "Fixed"})
        time.sleep(1.1)
        xlsxturbo.df_to_xlsx(_frame(), second, properties={"title": "Fixed"})
        assert _part(first, CORE) != _part(second, CORE)

    @pytest.mark.parametrize(
        ("value", "error", "message"),
        [
            (datetime(2024, 1, 1), xlsxturbo.ConfigurationError, r"properties: 'created' is a naive datetime"),
            (
                date(2024, 1, 1),
                xlsxturbo.ConfigurationTypeError,
                r"properties: 'created' must be a timezone-aware datetime, got date",
            ),
            (
                "2024-01-01",
                xlsxturbo.ConfigurationTypeError,
                r"properties: 'created' must be a timezone-aware datetime, got str",
            ),
            (
                1704067200,
                xlsxturbo.ConfigurationTypeError,
                r"properties: 'created' must be a timezone-aware datetime, got int",
            ),
            (
                True,
                xlsxturbo.ConfigurationTypeError,
                r"properties: 'created' must be a timezone-aware datetime, got bool",
            ),
            (
                datetime(1899, 12, 31, 23, 59, tzinfo=UTC),
                xlsxturbo.ConfigurationError,
                r"Excel's date range, the years 1900 to 9999",
            ),
            (
                datetime(1900, 1, 1, 0, 30, tzinfo=timezone(timedelta(hours=1))),
                xlsxturbo.ConfigurationError,
                r"the years 1900 to 9999",
            ),
            (
                datetime(9999, 12, 31, 23, 0, tzinfo=timezone(timedelta(hours=-2))),
                xlsxturbo.ConfigurationError,
                r"the years 1900 to 9999",
            ),
            (pd.NaT, xlsxturbo.ConfigurationError, r"properties: 'created' is NaT, pandas' missing time"),
        ],
        ids=["naive", "date", "str", "int", "bool", "before-1900", "before-1900-in-utc", "after-9999-in-utc", "nat"],
    )
    def test_bad_created_is_refused(
        self, value: Any, error: type[xlsxturbo.OptionError], message: str, tmp_path: Path
    ) -> None:
        """A wrong type is a ConfigurationTypeError, a datetime that cannot be stored a ConfigurationError."""
        with pytest.raises(xlsxturbo.OptionError, match=message) as info:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", properties={"created": value})
        assert type(info.value) is error

    @pytest.mark.parametrize("key", ["created", "custom"])
    def test_exception_of_the_tzinfo_propagates(self, key: str, tmp_path: Path) -> None:
        """An exception raised by the caller's own tzinfo reaches the caller unchanged."""

        class Broken(tzinfo):
            def utcoffset(self, dt: datetime | None) -> timedelta:
                raise LookupError("zone database unavailable")

        value = datetime(2024, 1, 1, tzinfo=Broken())
        props: Any = {"created": value} if key == "created" else {"custom": {"When": value}}
        with pytest.raises(LookupError, match=r"^zone database unavailable$"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", properties=props)


class TestCustom:
    """Custom properties: each value type, in the caller's order."""

    @pytest.mark.parametrize(
        ("value", "element"),
        [
            ("Finance", "<vt:lpwstr>Finance</vt:lpwstr>"),
            ("a & b", "<vt:lpwstr>a &amp; b</vt:lpwstr>"),
            ("Größe", "<vt:lpwstr>Größe</vt:lpwstr>"),
            (55301, "<vt:i4>55301</vt:i4>"),
            (-(2**31), "<vt:i4>-2147483648</vt:i4>"),
            (2**31 - 1, "<vt:i4>2147483647</vt:i4>"),
            (1.5, "<vt:r8>1.5</vt:r8>"),
            (-0.25, "<vt:r8>-0.25</vt:r8>"),
            (-0.0, "<vt:r8>0</vt:r8>"),
            # Written as the writer writes it, without an exponent: at most 22
            # characters, the longest Excel opens (MAX_PROPERTY_REAL_TEXT).
            (1e21, "<vt:r8>1000000000000000000000</vt:r8>"),
            (-1e20, "<vt:r8>-100000000000000000000</vt:r8>"),
            (-1.2345678901234568e20, "<vt:r8>-123456789012345680000</vt:r8>"),
            (1e-20, "<vt:r8>0.00000000000000000001</vt:r8>"),
            (0.00012345678901234567, "<vt:r8>0.00012345678901234567</vt:r8>"),
            (-0.0012345678901234567, "<vt:r8>-0.0012345678901234567</vt:r8>"),
            (0.12345678901234568, "<vt:r8>0.12345678901234568</vt:r8>"),
            (True, "<vt:bool>true</vt:bool>"),
            (False, "<vt:bool>false</vt:bool>"),
            (datetime(2024, 5, 1, 9, 30, tzinfo=UTC), "<vt:filetime>2024-05-01T09:30:00Z</vt:filetime>"),
            (
                datetime(2024, 5, 1, 1, 0, tzinfo=timezone(timedelta(hours=3))),
                "<vt:filetime>2024-04-30T22:00:00Z</vt:filetime>",
            ),
        ],
        ids=lambda v: repr(v)[:40],
    )
    def test_value_type_is_written(self, value: Any, element: str, tmp_path: Path) -> None:
        """The value is written as its own vt type, under the given name."""
        path = tmp_path / "custom.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"custom": {"My prop": value}})
        xlsxturbo.df_to_xlsx(_frame(), control)
        xml = _part(path, CUSTOM)
        assert 'name="My prop">' + element.split(">")[0] in xml
        assert element in xml
        assert CUSTOM not in _members(control)

    @pytest.mark.parametrize(
        ("value", "element"),
        [
            (np.int64(55301), "<vt:i4>55301</vt:i4>"),
            (np.int32(-(2**31)), "<vt:i4>-2147483648</vt:i4>"),
            (np.uint8(7), "<vt:i4>7</vt:i4>"),
            (np.bool_(True), "<vt:bool>true</vt:bool>"),
            (np.bool_(False), "<vt:bool>false</vt:bool>"),
            (np.float64(1.5), "<vt:r8>1.5</vt:r8>"),
            (np.float32(0.25), "<vt:r8>0.25</vt:r8>"),
            (np.float16(-2.5), "<vt:r8>-2.5</vt:r8>"),
        ],
        ids=lambda v: f"{type(v).__name__}-{v}",
    )
    def test_numpy_scalars(self, value: Any, element: str, tmp_path: Path) -> None:
        """Scalars of numpy are taken as the other options take them, with the same bounds."""
        path = tmp_path / "numpy.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"custom": {"N": value}})
        assert element in _part(path, CUSTOM)

    def test_order_and_names(self, tmp_path: Path) -> None:
        """Properties are written in the caller's order, numbered from pid 2."""
        path = tmp_path / "order.xlsx"
        xlsxturbo.df_to_xlsx(
            _frame(), path, properties={"custom": {"Zeta": 1, "Alpha": "x", "Mid & <name>": True}}
        )
        xml = _part(path, CUSTOM)
        assert xml.index('name="Zeta"') < xml.index('name="Alpha"') < xml.index('name="Mid &amp; &lt;name&gt;"')
        assert 'pid="2" name="Zeta"' in xml
        assert 'pid="4" name="Mid &amp; &lt;name&gt;"' in xml

    def test_custom_package_parts(self, tmp_path: Path) -> None:
        """custom.xml is registered in the content types and the package relationships."""
        path = tmp_path / "parts.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"custom": {"N": 1}})
        assert 'PartName="/docProps/custom.xml"' in _part(path, "[Content_Types].xml")
        assert 'Target="docProps/custom.xml"' in _part(path, "_rels/.rels")

    def test_any_mapping(self, tmp_path: Path) -> None:
        """Both properties and custom take any mapping, not only a dict."""
        path = tmp_path / "proxy.xlsx"
        props: Any = MappingProxyType({"title": "P", "custom": MappingProxyType({"N": 2})})
        xlsxturbo.df_to_xlsx(_frame(), path, properties=props)
        assert "<dc:title>P</dc:title>" in _part(path, CORE)
        assert "<vt:i4>2</vt:i4>" in _part(path, CUSTOM)

    def test_narrow_mapping_type_checks(self, tmp_path: Path) -> None:
        """A ``dict[str, int]`` is accepted where the values may be of five types.

        Checked by pyright, which runs over this module: `custom` is a
        ``Mapping``, so the narrower dict type is not refused.
        """
        revisions: dict[str, int] = {"Revision": 3}
        props: DocumentProperties = {"custom": revisions}
        path = tmp_path / "narrow.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties=props)
        assert "<vt:i4>3</vt:i4>" in _part(path, CUSTOM)

    @pytest.mark.parametrize(
        ("custom", "error", "message"),
        [
            ({"N": 2**31}, xlsxturbo.ConfigurationError, r"custom\['N'\] must be between -2147483648 and 2147483647"),
            ({"N": -(2**31) - 1}, xlsxturbo.ConfigurationError, r"must be between -2147483648 and 2147483647"),
            ({"N": 10**30}, xlsxturbo.ConfigurationError, r"must be between -2147483648 and 2147483647"),
            ({"N": float("nan")}, xlsxturbo.ConfigurationError, r"custom\['N'\] must be a finite number, got NaN"),
            ({"N": float("inf")}, xlsxturbo.ConfigurationError, r"must be a finite number, got inf"),
            ({"N": -float("inf")}, xlsxturbo.ConfigurationError, r"must be a finite number, got -inf"),
            # One character past the 22 Excel opens, each way a number grows.
            (
                {"N": 1e22},
                xlsxturbo.ConfigurationError,
                r"custom\['N'\] would be written with 23 characters, since a number property is written in "
                r"full without an exponent, and Excel does not open a workbook in which this number is "
                r"written with more than 22 characters: round it, or pass it as a str$",
            ),
            ({"N": -1e21}, xlsxturbo.ConfigurationError, r"written with 23 characters"),
            ({"N": 1e-21}, xlsxturbo.ConfigurationError, r"written with 23 characters"),
            ({"N": 0.000012345678901234567}, xlsxturbo.ConfigurationError, r"written with 23 characters"),
            ({"N": -0.00012345678901234567}, xlsxturbo.ConfigurationError, r"written with 23 characters"),
            ({"N": 1.2345678901234567e-7}, xlsxturbo.ConfigurationError, r"written with 25 characters"),
            ({"N": 1e300}, xlsxturbo.ConfigurationError, r"written with 301 characters"),
            ({"N": -1e308}, xlsxturbo.ConfigurationError, r"written with 310 characters"),
            ({"N": np.float32(1e30)}, xlsxturbo.ConfigurationError, r"written with \d+ characters"),
            ({"N": np.int64(2**31)}, xlsxturbo.ConfigurationError, r"must be between -2147483648 and 2147483647"),
            ({"N": np.uint64(2**64 - 1)}, xlsxturbo.ConfigurationError, r"must be between -2147483648 and 2147483647"),
            ({"N": np.complex128(1)}, xlsxturbo.ConfigurationTypeError, r"must be a str, int, float, bool"),
            ({"N": "a\ud800"}, xlsxturbo.ConfigurationError, r"custom\['N'\] holds a lone surrogate"),
            ({"N\ud800": 1}, xlsxturbo.ConfigurationError, r"'custom' has a name that holds a lone surrogate"),
            ({"N": "a￾"}, xlsxturbo.ConfigurationError, r"U\+FFFE, a character XML does not allow"),
            ({"N": pd.NaT}, xlsxturbo.ConfigurationError, r"custom\['N'\] is NaT"),
            ({"N": ""}, xlsxturbo.ConfigurationError, r"custom\['N'\] is an empty string"),
            ({"N": "x" * 256}, xlsxturbo.ConfigurationError, r"custom\['N'\] is 256 characters long"),
            ({"N": "a\x01"}, xlsxturbo.ConfigurationError, r"custom\['N'\] contains the control character U\+0001"),
            ({"N": datetime(2024, 1, 1)}, xlsxturbo.ConfigurationError, r"custom\['N'\] is a naive datetime"),
            ({"N": date(2024, 1, 1)}, xlsxturbo.ConfigurationTypeError, r"custom\['N'\] is a date without a time"),
            ({"N": [1]}, xlsxturbo.ConfigurationTypeError, r"custom\['N'\] must be a str, int, float, bool"),
            ({"N": None}, xlsxturbo.ConfigurationTypeError, r"custom\['N'\] must be a str, int, float, bool"),
            ({1: "x"}, xlsxturbo.ConfigurationTypeError, r"'custom' names must be strings, got int"),
            ({"": "x"}, xlsxturbo.ConfigurationError, r"'custom' has an empty name"),
            ({"  ": "x"}, xlsxturbo.ConfigurationError, r"'custom' has an empty name"),
            (
                {"a\nb": "x"},
                xlsxturbo.ConfigurationError,
                r"the name custom\['a\nb'\] contains the control character U\+000A",
            ),
            ({"n" * 256: "x"}, xlsxturbo.ConfigurationError, r"the name custom\['n+'\] is 256 characters long"),
            ({"Dept": "x", "dept": "y"}, xlsxturbo.ConfigurationError, r"'Dept' and 'dept' differ only in case"),
            ({"Größe": 1, "GRÖSSE": 2, "größe": 3}, xlsxturbo.ConfigurationError, r"'Größe' and 'größe' differ only"),
        ],
        ids=lambda v: repr(v)[:30],
    )
    def test_bad_custom_is_refused(self, custom: Any, error: type[Exception], message: str, tmp_path: Path) -> None:
        """Each bad custom name or value is refused before the workbook is written."""
        target = tmp_path / "x.xlsx"
        with pytest.raises(error, match=message):
            xlsxturbo.df_to_xlsx(_frame(), target, properties={"custom": custom})
        assert not target.exists()

    def test_custom_must_be_a_mapping(self, tmp_path: Path) -> None:
        """A list of pairs is not a mapping."""
        bad: Any = {"custom": [("N", 1)]}
        message = r"'custom' must be a dict of name to value, got list"
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=message):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", properties=bad)


class TestRefused:
    """Bad summary values are refused with the option and the key named."""

    @pytest.mark.parametrize(
        ("props", "error", "message"),
        [
            (
                {"titel": "x"},
                xlsxturbo.ConfigurationError,
                r"properties: unknown option 'titel'\. Valid: title, subject, ",
            ),
            ({"comment": "x"}, xlsxturbo.ConfigurationError, r"unknown option 'comment'"),
            ({1: "x"}, xlsxturbo.ConfigurationTypeError, r"properties: keys must be strings, got int"),
            ({"title": 5}, xlsxturbo.ConfigurationTypeError, r"properties: 'title' must be a string, got int"),
            ({"author": b"x"}, xlsxturbo.ConfigurationTypeError, r"properties: 'author' must be a string, got bytes"),
            (
                {"title": "x" * 256},
                xlsxturbo.ConfigurationError,
                r"properties: 'title' is 256 characters long, and a document property holds at most 255",
            ),
            (
                {"company": "a\x00b"},
                xlsxturbo.ConfigurationError,
                r"properties: 'company' contains the control character U\+0000",
            ),
            ({"status": "a\rb"}, xlsxturbo.ConfigurationError, r"'status' contains the control character U\+000D"),
            ({"title": "a\x1fb"}, xlsxturbo.ConfigurationError, r"U\+001F"),
            (
                {"title": "a￾b"},
                xlsxturbo.ConfigurationError,
                r"^properties: 'title' contains U\+FFFE, a character XML does not allow, which a document "
                r"property cannot hold",
            ),
            ({"title": "a￿b"}, xlsxturbo.ConfigurationError, r"U\+FFFF, a character XML does not allow"),
            (
                {"title": "\ud800"},
                xlsxturbo.ConfigurationError,
                r"^properties: 'title' holds a lone surrogate, one half of a UTF-16 pair on its own, which is a "
                r"character that cannot be encoded$",
            ),
            ({"author": "x\udfff"}, xlsxturbo.ConfigurationError, r"'author' holds a lone surrogate"),
            (
                {"hyperlink_base": "https://example.com/_x0041_/"},
                xlsxturbo.ConfigurationError,
                r"^properties: 'hyperlink_base' holds '_x' with four hex digits and '_', such as '_x0041_', "
                r"which Excel would read as the character with that code",
            ),
            ({"hyperlink_base": "_xbeef_"}, xlsxturbo.ConfigurationError, r"'hyperlink_base' holds '_x'"),
        ],
        ids=lambda v: repr(v)[:30],
    )
    def test_bad_value_is_refused(self, props: Any, error: type[Exception], message: str, tmp_path: Path) -> None:
        """Refused before the workbook is written."""
        target = tmp_path / "x.xlsx"
        with pytest.raises(error, match=message):
            xlsxturbo.df_to_xlsx(_frame(), target, properties=props)
        assert not target.exists()

    @pytest.mark.parametrize(
        "base",
        ["https://example.com/_x004_/", "_xGGGG_", "_X0041_", "_x0041", "x0041_", "https://example.com/a_x/"],
    )
    def test_hyperlink_base_near_an_escape(self, base: str, tmp_path: Path) -> None:
        """Only '_x', four hex digits and '_' are refused; text close to it is written as given."""
        path = tmp_path / "base.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"hyperlink_base": base})
        assert f"<HyperlinkBase>{base}</HyperlinkBase>" in _part(path, APP)

    def test_other_keys_escape_it(self, tmp_path: Path) -> None:
        """The writer escapes '_x0041_' in the title, which is why only hyperlink_base refuses it."""
        path = tmp_path / "title.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, properties={"title": "_x0041_"})
        assert "<dc:title>_x005f_x0041_</dc:title>" in _part(path, CORE)

    def test_unknown_key_lists_every_key(self, tmp_path: Path) -> None:
        """The message lists the valid keys in full."""
        with pytest.raises(xlsxturbo.ConfigurationError) as info:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", properties=_untyped({"nope": 1}))
        assert str(info.value).endswith(", ".join(DocumentProperties.__annotations__))

    @pytest.mark.parametrize("value", ["title", ["title"], 5, True])
    def test_not_a_dict(self, value: Any, tmp_path: Path) -> None:
        """The option itself must be a mapping."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"expected dict for 'properties'"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "x.xlsx", properties=value)


class TestEntryPoints:
    """A workbook-level option: a keyword of both functions, not a sheet option."""

    def test_dfs_to_xlsx_keyword(self, tmp_path: Path) -> None:
        """dfs_to_xlsx writes the properties once, for the workbook."""
        path = tmp_path / "multi.xlsx"
        control = tmp_path / "control.xlsx"
        frames = [(_frame(), "A"), (_frame(), "B")]
        xlsxturbo.dfs_to_xlsx(frames, path, properties={"title": "Book", "custom": {"N": 1}})
        xlsxturbo.dfs_to_xlsx(frames, control)
        assert "<dc:title>Book</dc:title>" in _part(path, CORE)
        assert "<vt:i4>1</vt:i4>" in _part(path, CUSTOM)
        assert "<dc:title>" not in _part(control, CORE)
        assert CUSTOM not in _members(control)

    def test_dfs_to_xlsx_refuses_bad_value(self, tmp_path: Path) -> None:
        """The dfs_to_xlsx keyword is validated the same way."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=r"^properties: 'title' must be a string"):
            xlsxturbo.dfs_to_xlsx([(_frame(), "A")], tmp_path / "x.xlsx", properties=_untyped({"title": 1}))

    def test_not_a_sheet_option(self, tmp_path: Path) -> None:
        """A per-sheet dict refuses properties, as it refuses defined_names."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"Unknown sheet option 'properties'"):
            xlsxturbo.dfs_to_xlsx(_untyped([(_frame(), "A", {"properties": {"title": "x"}})]), tmp_path / "x.xlsx")

    def test_constant_memory(self, tmp_path: Path) -> None:
        """The properties are written with constant_memory=True, and nothing is warned about."""
        path = tmp_path / "cm.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.df_to_xlsx(
                _frame(), path, constant_memory=True, properties={"title": "CM", "custom": {"N": 1}}
            )
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A")], tmp_path / "cm2.xlsx", constant_memory=True, properties={"title": "CM2"}
            )
        assert "<dc:title>CM</dc:title>" in _part(path, CORE)
        assert "<vt:i4>1</vt:i4>" in _part(path, CUSTOM)
        assert "<dc:title>CM2</dc:title>" in _part(tmp_path / "cm2.xlsx", CORE)

    def test_export_options(self, tmp_path: Path) -> None:
        """ExportOptions passes properties as a keyword and drops it from a per-sheet dict."""
        bundle = ExportOptions(properties={"title": "Bundle"})
        assert bundle.as_kwargs() == {"properties": {"title": "Bundle"}}
        assert "properties" not in bundle.as_sheet_options()
        path = tmp_path / "bundle.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, **bundle.as_kwargs())
        assert "<dc:title>Bundle</dc:title>" in _part(path, CORE)
        multi = tmp_path / "bundle-multi.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A", bundle.as_sheet_options())], multi, **bundle.as_kwargs())
        assert "<dc:title>Bundle</dc:title>" in _part(multi, CORE)

    def test_file_object(self, tmp_path: Path) -> None:
        """Written into a file object as into a path."""
        import io

        buffer = io.BytesIO()
        xlsxturbo.df_to_xlsx(_frame(), buffer, properties={"title": "Buffered"})
        path = tmp_path / "buffer.xlsx"
        path.write_bytes(buffer.getvalue())
        assert "<dc:title>Buffered</dc:title>" in _part(path, CORE)


class TestReadOnlyRecommended:
    """The read-only prompt belongs to the workbook and is opt-in."""

    @pytest.mark.parametrize("multi", [False, True])
    @pytest.mark.parametrize("enabled", [None, False, True])
    def test_workbook_prompt(self, tmp_path: Path, multi: bool, enabled: bool | None) -> None:
        """Check both XML flags with explicit and omitted settings on each entry point."""
        path = tmp_path / "prompt.xlsx"
        options = ExportOptions(constant_memory=True)
        if enabled is not None:
            options = ExportOptions(constant_memory=True, read_only_recommended=enabled)
        if multi:
            xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], path, **options.as_kwargs())
        else:
            xlsxturbo.df_to_xlsx(_frame(), path, **options.as_kwargs())
        workbook = _part(path, "xl/workbook.xml")
        if enabled:
            assert workbook.count('<fileSharing readOnlyRecommended="1"/>') == 1
        else:
            assert "<fileSharing" not in workbook
        assert f"<DocSecurity>{2 if enabled else 0}</DocSecurity>" in _part(path, APP)

    def test_not_per_sheet(self, tmp_path: Path) -> None:
        """A sheet cannot set the workbook prompt."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="read_only_recommended"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A", _untyped({"read_only_recommended": True}))], tmp_path / "bad.xlsx"
            )

    def test_requires_bool(self, tmp_path: Path) -> None:
        """A truthy string must fail Boolean conversion."""
        with pytest.raises(TypeError, match="bool"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", read_only_recommended=_untyped("no"))
