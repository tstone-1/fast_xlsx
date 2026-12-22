"""A structured, reusable bundle of export options.

``df_to_xlsx`` takes a parameter for every option. That is the whole problem this module exists
to solve: the options are discoverable only by reading a long signature, they
cannot be built up in pieces, and a set of them cannot be named, stored, or
passed around::

    from xlsxturbo.options import ExportOptions

    REPORT = ExportOptions(
        freeze_panes=True,
        autofit=True,
        header_format={"bold": True, "bg_color": "#DDDDDD"},
    )

    xlsxturbo.df_to_xlsx(df, "out.xlsx", **REPORT.as_kwargs())

The same bundle lowers to a per-sheet dict for the multi-sheet entry point::

    xlsxturbo.dfs_to_xlsx(
        [(q1, "Q1", REPORT.as_sheet_options()), (q2, "Q2", REPORT.as_sheet_options())],
        "out.xlsx",
    )

Three design decisions are worth knowing, because each had a plausible
alternative.

**It lowers to keyword arguments; it does not wrap the entry points.** The
obvious spelling is ``df_to_xlsx(df, path, options=REPORT)``, which needs a
Python wrapper around the compiled function. That wrapper would have to either
repeat every parameter -- a hand-maintained duplicate, and duplicated lists
are what this repository keeps getting caught by -- or collapse them to
``**kwargs``, which would replace an explicit, fully typed signature with an
opaque one. An IDE showing every parameter by name today would show ``**kwargs``
instead. That is the opposite of the goal, so the compiled functions are left
exactly as they are and every existing call keeps working untouched.

**It is flat, not a tree of grouped objects.** ``LayoutOptions``,
``TableOptions`` and friends were considered and dropped: the natural groups are
two to five fields each, none of them earns a public class, and nesting would
add five names and a level of indirection for no capability. Flat also keeps the
mapping to keyword arguments one-to-one, which is what makes the coverage guard
in ``tests/test_options.py`` trivial enough to trust.

**Unset is not the same as ``None``.** Passing ``table_style=None`` in a
per-sheet dict means "no table on this sheet", deliberately shadowing a workbook
default -- verified behaviour, not a guess. So an option nobody touched has to be
distinguishable from one explicitly set to ``None``, and both lowerings omit only
the former. What ``None`` means is the option's own: for ``freeze_panes`` and
``startrow`` it is the default (no freeze, row 0) as a keyword argument, but in a
per-sheet dict it takes the workbook-wide value, so ``False`` and ``0`` are the
values that switch them off for one sheet.

Every option remains available as a plain keyword argument, indefinitely. This is
an addition, not a replacement, and nothing here is deprecated.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass, fields
from datetime import date, datetime
from enum import Enum
from typing import Any, cast

from xlsxturbo.types import (
    ArrayFormulaOptions,
    CellValueOptions,
    ChartOptions,
    CheckboxOptions,
    ColumnFormat,
    ColumnGroup,
    CommentOptions,
    ConditionalFormat,
    DocumentProperties,
    HeaderFormat,
    HyperlinkOptions,
    IgnoreError,
    ImageDataOptions,
    ImageOptions,
    PageSetupOptions,
    PivotTableOptions,
    ProtectionOptions,
    RichTextFormat,
    RowGroup,
    SheetOptions,
    SheetViewOptions,
    SparklineOptions,
    TableOptions,
    TextboxOptions,
    ValidationOptions,
)

__all__ = ["ExportOptions"]

# Sentinel for "this option was never set", distinct from an explicit `None`.
#
# Typed `Any` so each field can declare its real type while defaulting to this.
# The alternative -- widening every annotation to include a sentinel type --
# would put an implementation detail into the signature users read, which is the
# one thing this module exists to keep clean.
class _Unset(Enum):
    """Keep omitted fields omitted when a bundle is copied or pickled."""

    TOKEN = 0


_UNSET: Any = _Unset.TOKEN

# Options the workbook accepts but a per-sheet dict does not. Kept as the
# difference from the field list rather than as a second copy of it, so
# `as_sheet_options` cannot drift from the dataclass.
_WORKBOOK_ONLY = frozenset(
    {"constant_memory", "defined_names", "compression_level", "properties", "read_only_recommended"}
)


# What the repr shows in place of a password.
_MASK = "***"


def _without_password(entry: object) -> object:
    """A copy of a mapping with its ``password`` shown as ``'***'``; anything else as it is."""
    if not isinstance(entry, Mapping):
        return entry
    mapping = cast("Mapping[object, object]", entry)
    if mapping.get("password") is None:
        return mapping
    return {**mapping, "password": _MASK}


def _masked(protection: object) -> str:
    """The repr of a ``protection`` value, its sheet and range passwords shown as ``'***'``.

    A value without a password is shown exactly as ``repr`` shows it. With one,
    the mapping and affected range sequence are shown as masked copies.
    """
    if not isinstance(protection, Mapping):
        return repr(protection)
    mapping = cast("Mapping[object, object]", protection)
    shown: dict[object, object] = dict(mapping)
    changed = False
    ranges = shown.get("unprotected_ranges")
    if isinstance(ranges, Sequence) and not isinstance(ranges, (str, bytes)):
        entries: list[object] = []
        for entry in cast("Sequence[object]", ranges):
            masked = _without_password(entry)
            entries.append(masked)
            if masked is not entry:
                changed = True
        if changed:
            shown["unprotected_ranges"] = tuple(entries) if isinstance(ranges, tuple) else entries
    if shown.get("password") is not None:
        shown["password"] = _MASK
        changed = True
    return repr(shown) if changed else repr(mapping)


@dataclass(frozen=True)
class ExportOptions:
    """A reusable bundle of export options, lowered to keyword arguments.

    Field names and meanings are identical to the keyword arguments of
    :func:`xlsxturbo.df_to_xlsx`; see the API reference for what each one does.
    Any field left unset is omitted when lowering, so the library's own defaults
    apply.

    Frozen prevents field reassignment; nested dictionaries and lists remain
    mutable and are shared by the lowerings and derived variants. Use
    :func:`copy.deepcopy` when independent nested values are needed. Use :func:`dataclasses.replace` to derive a
    variant::

        from dataclasses import replace

        DRAFT = replace(REPORT, freeze_panes=False)
    """

    # Layout
    header: bool = _UNSET
    autofit: bool = _UNSET
    freeze_panes: bool | tuple[int, int] | None = _UNSET
    autofilter: bool = _UNSET
    tab_color: str | None = _UNSET
    column_widths: Mapping[int, float] | Mapping[str, float] | Mapping[int | str, float] | None = _UNSET
    row_heights: Mapping[int, int | float] | None = _UNSET
    row_groups: Sequence[str | RowGroup] | None = _UNSET
    column_groups: Sequence[str | ColumnGroup] | None = _UNSET
    ignore_errors: Mapping[str, IgnoreError] | None = _UNSET

    # Excel table
    table_style: str | None = _UNSET
    table_name: str | None = _UNSET
    table_options: TableOptions | None = _UNSET

    # Formatting
    header_format: HeaderFormat | None = _UNSET
    header_formats: Mapping[str, HeaderFormat] | None = _UNSET
    column_formats: Mapping[str, ColumnFormat] | None = _UNSET
    conditional_formats: Mapping[str, ConditionalFormat | Sequence[ConditionalFormat]] | None = _UNSET

    # Content
    cells: Mapping[str, str | int | float | bool | date | datetime | CellValueOptions | None] | None = _UNSET
    formula_columns: Mapping[str, str] | None = _UNSET
    array_formulas: Mapping[str, str | ArrayFormulaOptions] | None = _UNSET
    merged_ranges: Sequence[tuple[str, str] | tuple[str, str, HeaderFormat]] | None = _UNSET
    hyperlinks: Sequence[tuple[str, str] | tuple[str, str, str] | HyperlinkOptions] | None = _UNSET
    comments: Mapping[str, str | CommentOptions] | None = _UNSET
    rich_text: Mapping[str, Sequence[tuple[str, RichTextFormat] | str]] | None = _UNSET
    validations: Mapping[str, ValidationOptions] | None = _UNSET

    # Media and charts
    images: Mapping[str, str | ImageOptions | ImageDataOptions] | None = _UNSET
    checkboxes: Mapping[str, bool | CheckboxOptions] | None = _UNSET
    textboxes: Mapping[str, str | TextboxOptions] | None = _UNSET
    charts: Mapping[str, ChartOptions] | None = _UNSET
    sparklines: Mapping[str, SparklineOptions] | None = _UNSET
    pivot_tables: Mapping[str, PivotTableOptions] | None = _UNSET

    # Placement
    startrow: int | None = _UNSET

    # Printing
    page_setup: PageSetupOptions | None = _UNSET

    # Display
    sheet_view: SheetViewOptions | None = _UNSET

    # Protection
    protection: ProtectionOptions | bool | None = _UNSET

    # Workbook-level: accepted by the entry points, not by a per-sheet dict.
    constant_memory: bool = _UNSET
    defined_names: Mapping[str, str] | None = _UNSET
    compression_level: int | None = _UNSET
    properties: DocumentProperties | None = _UNSET
    read_only_recommended: bool = _UNSET

    def __repr__(self) -> str:
        """The dataclass repr, with the passwords inside ``protection`` shown as ``'***'``.

        Written out because a repr lands in logs and tracebacks. ``@dataclass``
        keeps a ``__repr__`` the class defines, and this one prints what the
        generated one prints, field by field, except for those passwords.
        """
        shown = ", ".join(
            f"{f.name}={_masked(self.protection) if f.name == 'protection' else repr(getattr(self, f.name))}"
            for f in fields(self)
            if f.repr
        )
        return f"{type(self).__qualname__}({shown})"

    def as_kwargs(self) -> dict[str, Any]:
        """Return the set options as keyword arguments for the entry points.

        Returns:
            A mapping of option name to value, containing only options that were
            actually set. Splat it into :func:`xlsxturbo.df_to_xlsx`,
            :func:`xlsxturbo.dfs_to_xlsx`, or any call accepting those keywords.
        """
        return {
            f.name: getattr(self, f.name)
            for f in fields(self)
            if getattr(self, f.name) is not _UNSET
        }

    def as_sheet_options(self) -> SheetOptions:
        """Return the set options as a per-sheet dict for ``dfs_to_xlsx``.

        Drops the workbook-level options, which a per-sheet dict rejects as
        unknown keys. Dropping them silently is the right call here: it lets one
        bundle serve both call shapes, which is the point of the type.

        Returns:
            A :class:`~xlsxturbo.types.SheetOptions` mapping, containing only
            options that were set and are valid per sheet.
        """
        kwargs = self.as_kwargs()
        sheet: Any = {k: v for k, v in kwargs.items() if k not in _WORKBOOK_ONLY}
        return sheet

    def merged_with(self, other: ExportOptions) -> ExportOptions:
        """Return a copy with ``other``'s set options layered on top of this one.

        Only options ``other`` actually set are taken, so a sparse override does
        not reset everything else to a default -- which is what makes a shared
        base bundle useful::

            SHEET = BASE.merged_with(ExportOptions(table_style="Medium2"))

        Args:
            other: The bundle whose set options win.

        Returns:
            A new bundle; neither input is modified.
        """
        return ExportOptions(**{**self.as_kwargs(), **other.as_kwargs()})
