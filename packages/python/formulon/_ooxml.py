"""The :class:`WorkbookOoxml` handle layer: the OOXML-level operations of a workbook, :attr:`Workbook.ooxml`.

A handle module: ``_workbook`` imports it in its tail block, and it reads ``Workbook`` back through its own tail
import, as the other handle modules do. ``_workbook`` re-exports ``WorkbookOoxml``.
"""

from __future__ import annotations

from typing import List, Optional, Union

from . import _structs as S
from ._c import LIB, _NoCopy, _require_record, _uint
from ._locking import _install_workbook_locks
from ._marshal import _ArgScope, _check, _opt_cstr, _read_count, _read_optional_cstr_out
from ._style_codec import (
    _cell_xf_fields,
    _decode_border_record,
    _decode_fill,
    _decode_font,
    _pack_border_record,
    _pack_dxf,
    _pack_fill,
    _pack_font,
    _unpack_alignment_fields,
    _unpack_protection_fields,
)
from ._style_records import Border, CellXf, CellXfInput, Dxf, DxfInput, Fill, Font, NumberFormat


# <ooxml-namespace>
class WorkbookOoxml(_NoCopy):
    """The OOXML-level layer of a workbook, :attr:`Workbook.ooxml`.

    The style tables a cell XF indexes (fonts, fills, borders, number
    formats, ``<cellXfs>``, ``<cellStyleXfs>``, DXFs) and the passthrough
    parts. Most code uses :meth:`Sheet.update_cell_format` and
    :meth:`Sheet.get_cell_format` instead.
    """

    __slots__ = ("_workbook",)

    def __init__(self, *args: object, **kwargs: object) -> None:
        raise TypeError("obtain the OOXML layer from Workbook.ooxml")

    @classmethod
    def _new(cls, workbook: Workbook) -> "WorkbookOoxml":
        layer = object.__new__(cls)
        layer._workbook = workbook
        return layer

    def __repr__(self) -> str:
        return f"{self._workbook!r}.ooxml"

    def list_passthroughs(self) -> List[str]:
        """Return the paths of the parts the reader keeps as stored without modelling them.

        The original of a modelled part (an ``.xlsb`` styles part, or the parts of a PivotTable read
        into the model) is not listed.
        """
        h = self._workbook._require()
        n = _read_count(LIB.fm_workbook_get_passthrough_count, h)
        # Scratch hoisted out of the loop; see list_defined_names.
        with _ArgScope() as scope:
            path_ptr = scope.out_ptr()
            out: List[str] = []
            for i in range(n):
                status = LIB.fm_workbook_get_passthrough_at(h, _uint(i, "idx", role="position"), path_ptr)
                _check(status)
                out.append(LIB.read_cstr(LIB.read_u32(path_ptr)))
        return out

    def has_passthrough(self, path: str) -> bool:
        """Whether an unmodelled part sits at ``path`` (no leading ``/``), as :meth:`list_passthroughs` lists it."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            path_ptr = scope.cstr(path, path="path")
            present = scope.out_ptr()
            _check(LIB.fm_workbook_has_passthrough(h, path_ptr, present))
            return LIB.read_u32(present) != 0

    def get_cell_xf(self, xf_index: int) -> CellXf:
        """Return the resolved ``<xf>`` record at ``xf_index``."""
        return self._workbook._get_style_record(
            LIB.fm_workbook_get_cell_xf_at,
            S.CELL_XF,
            xf_index,
            "xf_index",
            self._workbook._decode_cell_xf,
        )

    def get_font(self, font_index: int) -> Font:
        """Return the font record at ``font_index``."""
        return self._workbook._get_style_record(
            LIB.fm_workbook_get_font_at, S.FONT_RECORD, font_index, "font_index", _decode_font
        )

    def get_fill(self, fill_index: int) -> Fill:
        """Return the fill record at ``fill_index``."""
        return self._workbook._get_style_record(
            LIB.fm_workbook_get_fill_at, S.FILL_RECORD, fill_index, "fill_index", _decode_fill
        )

    def get_border(self, border_index: int) -> Border:
        """Return the border record at ``border_index``."""
        return self._workbook._get_style_record(
            LIB.fm_workbook_get_border_at,
            S.BORDER_RECORD,
            border_index,
            "border_index",
            _decode_border_record,
        )

    def get_dxf(self, dxf_index: int) -> Dxf:
        """Read one differential format by its index (a conditional format's ``dxf_index``)."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.DXF_RECORD)
            _check(LIB.fm_workbook_get_dxf_at(h, _uint(dxf_index, "dxf_index", role="position"), ptr))
            d = S.DXF_RECORD.unpack(LIB, ptr)
            offsets = S.DXF_RECORD.offsets
            font = _decode_font(ptr + offsets["font"][1]) if d["has_font"] else None
            fill = _decode_fill(ptr + offsets["fill"][1]) if d["has_fill"] else None
            return Dxf(
                font=font,
                fill=fill,
                border=_decode_border_record(ptr + offsets["border"][1]) if d["has_border"] else None,
                number_format=_opt_cstr(d["number_format"]),
                alignment=_unpack_alignment_fields(d["alignment"]) if d["has_alignment"] else None,
                protection=_unpack_protection_fields(d["protection"]) if d["has_protection"] else None,
            )

    def get_number_format(self, num_fmt_id: int) -> Optional[str]:
        """Return the number format code for ``num_fmt_id`` as a cell's number format reads back.

        ``None`` when no format maps to the id. A built-in id with no record reads as Excel's NumberFormat reads it
        under the workbook profile, not as the profile renders it: id 14 reads ``m/d/yy`` under en-US and ja-JP alike
        and renders as ``yyyy/m/d`` under ja-JP. A code entered through the API reads back as entered for the life of
        the workbook, also where entry changes what renders and saves: a bare ``$`` or a quoted ``"$"`` is the locale
        currency, so ``$0`` entered under ja-JP reads ``$0`` while it renders and saves as ``"¥"0``. An entered code
        that takes a built-in id reads as that id's code. A code a file holds reads as the file stores it, with its
        literals escaped as Excel writes them (``d,`` is ``d\\,``, ``$0`` is ``"¥"0`` under ja-JP), except a record on a
        built-in id whose code is the one the profile's locale renders that id with, which reads as the id's code, as
        Excel reads it (a file saved by Excel under ja-JP with id 5 holding the locale's code reads
        ``$#,##0_);($#,##0)``). The code a built-in id reads as renders through :meth:`Workbook.format_value` as a cell
        on that id shows.
        """
        h = self._workbook._require()
        return _read_optional_cstr_out(
            LIB.fm_workbook_get_number_format,
            h,
            _uint(num_fmt_id, "num_fmt_id"),
        )

    def list_number_formats(self) -> List[NumberFormat]:
        """Every declared number format in ascending ``num_fmt_id`` order: custom ids and stored overrides of
        built-in ids. Built-in ids without a stored code are not listed."""
        wb = self._workbook
        h = wb._require()
        n = wb._style_count(LIB.fm_workbook_get_number_format_count)
        with _ArgScope() as scope:
            ptr = scope.struct(S.NUMBER_FORMAT_INFO)
            out: List[NumberFormat] = []
            for i in range(n):
                S.zero_struct(LIB, S.NUMBER_FORMAT_INFO, ptr)
                _check(LIB.fm_workbook_get_number_format_at(h, _uint(i, "index", role="position"), ptr))
                d = S.NUMBER_FORMAT_INFO.unpack(LIB, ptr)
                out.append(NumberFormat(num_fmt_id=d["num_fmt_id"], number_format=LIB.read_cstr(d["number_format"])))
        return out

    def list_fonts(self) -> List[Font]:
        """Every font record, in index order."""
        return [self.get_font(i) for i in range(self._workbook._style_count(LIB.fm_workbook_get_font_count))]

    def list_fills(self) -> List[Fill]:
        """Every fill record, in index order."""
        return [self.get_fill(i) for i in range(self._workbook._style_count(LIB.fm_workbook_get_fill_count))]

    def list_borders(self) -> List[Border]:
        """Every border record, in index order."""
        return [self.get_border(i) for i in range(self._workbook._style_count(LIB.fm_workbook_get_border_count))]

    def list_cell_xfs(self) -> List[CellXf]:
        """Every ``<xf>`` record of ``<cellXfs>``, in index order."""
        return [self.get_cell_xf(i) for i in range(self._workbook._style_count(LIB.fm_workbook_get_cell_xf_count))]

    def list_cell_style_xfs(self) -> List[CellXf]:
        """Every ``<cellStyleXfs>`` record, in index order."""
        count = self._workbook._style_count(LIB.fm_workbook_get_cell_style_xf_count)
        return [self.get_cell_style_xf(i) for i in range(count)]

    def list_dxfs(self) -> List[Dxf]:
        """Every differential format, in index order."""
        return [self.get_dxf(i) for i in range(self._workbook._style_count(LIB.fm_workbook_get_dxf_count))]

    def add_font(self, record: Font) -> int:
        """Add (dedup) a font record; return its index.

        Raises:
          TypeError: when ``record`` is not a :class:`Font`.
        """
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.FONT_RECORD)
            out = scope.out_ptr()
            _pack_font(ptr, record, scope, "record")
            _check(LIB.fm_workbook_add_font(h, ptr, out))
            return LIB.read_u32(out)

    def set_font(self, font_index: int, record: Font) -> None:
        """Overwrite an existing font slot in place.

        Every ``<xf>`` naming ``font_index`` restyles at once, so this is a
        bulk change rather than a local edit; :meth:`add_font` is the way to
        introduce a new appearance. The index must already exist.

        Raises:
          TypeError: when ``record`` is not a :class:`Font`.
        """
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.FONT_RECORD)
            _pack_font(ptr, record, scope, "record")
            _check(LIB.fm_workbook_set_font(h, _uint(font_index, "font_index", role="position"), ptr))

    def set_fill(self, fill_index: int, record: Fill) -> None:
        """Overwrite an existing fill slot in place, as :meth:`set_font` does for a font.

        Raises:
          TypeError: when ``record`` is not a :class:`Fill`, or a gradient stop is not a :class:`GradientStop`.
          SecurityError: when the fill has more than 1024 gradient stops.
        """
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.FILL_RECORD)
            _pack_fill(ptr, record, scope, "record")
            _check(LIB.fm_workbook_set_fill(h, _uint(fill_index, "fill_index", role="position"), ptr))

    def add_fill(self, record: Fill) -> int:
        """Add (dedup) a fill record; return its index.

        Raises:
          TypeError: when ``record`` is not a :class:`Fill`, or a gradient stop is not a :class:`GradientStop`.
          SecurityError: when the fill has more than 1024 gradient stops.
        """
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.FILL_RECORD)
            out = scope.out_ptr()
            _pack_fill(ptr, record, scope, "record")
            _check(LIB.fm_workbook_add_fill(h, ptr, out))
            return LIB.read_u32(out)

    def set_border(self, border_index: int, record: Border) -> None:
        """Overwrite an existing border slot in place, as :meth:`set_font` does for a font."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.BORDER_RECORD)
            _pack_border_record(ptr, record, "record")
            _check(LIB.fm_workbook_set_border(h, _uint(border_index, "border_index", role="position"), ptr))

    def add_border(self, record: Border) -> int:
        """Add (dedup) a border record; return its index."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.BORDER_RECORD)
            out = scope.out_ptr()
            _pack_border_record(ptr, record, "record")
            _check(LIB.fm_workbook_add_border(h, ptr, out))
            return LIB.read_u32(out)

    def add_number_format(self, number_format: str) -> int:
        """Add (dedup) a number-format code; return its resolved id.

        The code is read as Excel reads one typed in the workbook's locale: each bare literal Excel narrows there
        becomes its ASCII or half-width form (under ja-JP ``0、`` reads as ``0,``, ``0％`` as id 9, and ``￥`` as ``\\``),
        and a bare ``$`` or ``＄``, or a quoted ``"$"`` or ``"＄"``, is the locale currency, which reads back as a bare
        ``$`` and renders and saves as the quoted locale symbol (``"¥"0`` under ja-JP). A built-in id with no record
        that Excel reads as that code (lowest id first) wins: the en-US code for ids 0-22 and 37-49 in every locale, and
        the locale's own codes for its ids. A locale's rendering of an id never selects it: ``m/d/yy`` is 14 in every
        locale, and under ja-JP ``yyyy/m/d`` becomes a custom format, as does the ECMA-376 spelling ``mm-dd-yy``
        everywhere. A code whose read-back and rendered forms each equal, or save alike with, a held record's resolves
        to that record, which reads as it stands (under ja-JP ``$0``, a held ``"¥"0`` and a held ``\\$0`` are three
        ids). ``get_number_format(add_number_format(x))`` returns ``x`` for a code with no narrowed character and no
        quoted or full-width currency sign, unless it takes a built-in id, which reads as that id's code, or resolves to
        a held record as above. The id is valid for the life of the workbook; a save may renumber the custom formats a
        file supplied, and every record using one follows. A code a file holds is kept, even one this method refuses as
        new; Excel itself asks to repair a workbook that holds such a code when it opens it.

        Raises:
          InvalidArgumentError: when the code, as read, is new and Excel does not accept it typed into a cell in the
            workbook's profile, such as a section mixing a date or time token with a number token; under ja-JP a typed
            ``0￥`` reads as ``0\\`` and is refused even where the workbook holds a file-written ``0￥``.
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` when the workbook already holds 206 custom
            formats, as many as Excel takes, and the code is neither built-in nor registered.
        """
        h = self._workbook._require()
        with _ArgScope() as scope:
            code_ptr = scope.cstr(number_format, path="number_format")
            out = scope.out_ptr()
            _check(LIB.fm_workbook_add_number_format(h, code_ptr, out))
            return LIB.read_u32(out)

    def add_cell_xf(self, record: Union[CellXfInput, CellXf]) -> int:
        """Add (dedup) an ``<xf>`` record; return its index.

        Out-of-range font, fill or border indices raise :class:`IndexOutOfRangeError`
        and an unregistered ``num_fmt_id`` :class:`InvalidArgumentError` rather than
        growing the style tables.
        """
        return self._add_xf(record, LIB.fm_workbook_add_cell_xf)

    def set_cell_xf(self, xf_index: int, record: Union[CellXfInput, CellXf]) -> None:
        """Overwrite an existing ``<cellXfs>`` slot in place, as :meth:`set_font` does for a font: every cell
        naming ``xf_index`` restyles at once. The index must already exist. A ``text_rotation`` of 181 to 254,
        which a file can store, is taken when it equals the replaced record's."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.CELL_XF)
            S.CELL_XF.pack(LIB, ptr, _cell_xf_fields(record))
            _check(LIB.fm_workbook_set_cell_xf(h, _uint(xf_index, "xf_index", role="position"), ptr))

    def set_cell_style_xf(self, cell_style_xf_index: int, record: Union[CellXfInput, CellXf]) -> None:
        """Overwrite an existing ``<cellStyleXfs>`` slot in place, as :meth:`set_cell_xf` does for a cell xf.

        Every named style naming ``cell_style_xf_index`` takes the record, and when
        the record changes the slot each built-in style naming it gets
        ``custom_builtin``. The index must already exist. A ``text_rotation`` of
        181 to 254, which a file can store, is taken when it equals the replaced
        record's.

        Raises:
          IndexOutOfRangeError: past the named-style xf count, or for a font, fill or border index past its table.
          InvalidArgumentError: for an unregistered ``num_fmt_id`` or an alignment value outside its range.
        """
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.CELL_XF)
            S.CELL_XF.pack(LIB, ptr, _cell_xf_fields(record))
            _check(
                LIB.fm_workbook_set_cell_style_xf(
                    h, _uint(cell_style_xf_index, "cell_style_xf_index", role="position"), ptr
                )
            )

    def add_cell_style_xf(self, record: Union[CellXfInput, CellXf]) -> int:
        """Add (dedup) a named-style ``<xf>``; return its ``<cellStyleXfs>`` id.

        The counterpart of :meth:`get_cell_style_xf`. Named-style xfs are
        the records a ``<cellStyle>`` points at; :meth:`add_cell_xf` writes
        the per-cell ``<cellXfs>`` pool instead.
        """
        return self._add_xf(record, LIB.fm_workbook_add_cell_style_xf)

    def _add_xf(self, record: Union[CellXfInput, CellXf], fn) -> int:
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.CELL_XF)
            out = scope.out_ptr()
            S.CELL_XF.pack(LIB, ptr, _cell_xf_fields(record))
            _check(fn(h, ptr, out))
            return LIB.read_u32(out)

    def add_dxf(self, input: Union[DxfInput, Dxf]) -> int:  # noqa: A002 -- named after the declaration
        """Add (dedup) a differential format and return its index.

        Accepts a :class:`DxfInput` or the :class:`Dxf` :meth:`get_dxf` returns.
        A ``number_format`` is registered as :meth:`add_number_format` does; a code a file holds with a character
        Excel narrows on entry but keeps on open reads back as stored, and is narrowed when passed back. A
        differential format no reference uses is not saved; indices are stable only within the live workbook.

        Raises:
          SecurityError: when its fill has more than 1024 gradient stops.
          InvalidArgumentError: for a new ``number_format`` Excel does not accept (see :meth:`add_number_format`).
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` for a ``number_format``
            :meth:`add_number_format` refuses at a full table.
        """
        _require_record(input, (DxfInput, Dxf), "input", "DxfInput")
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.DXF_RECORD)
            out = scope.out_ptr()
            _pack_dxf(ptr, input, scope, "input")
            _check(LIB.fm_workbook_add_dxf(h, ptr, out))
            return LIB.read_u32(out)

    def set_dxf(self, dxf_index: int, input: Union[DxfInput, Dxf]) -> None:  # noqa: A002 -- named after the declaration
        """Overwrite an existing differential format in place, as :meth:`set_font` does for a font: every
        conditional format naming ``dxf_index`` restyles at once. Accepts what :meth:`add_dxf` accepts, and
        raises ``SecurityError`` for a fill with more than 1024 gradient stops.

        Raises:
          InvalidArgumentError: for a new ``number_format`` Excel does not accept (see :meth:`add_number_format`).
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` for a ``number_format``
            :meth:`add_number_format` refuses at a full table.
        """
        _require_record(input, (DxfInput, Dxf), "input", "DxfInput")
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.DXF_RECORD)
            _pack_dxf(ptr, input, scope, "input")
            _check(LIB.fm_workbook_set_dxf(h, _uint(dxf_index, "dxf_index", role="position"), ptr))

    def get_cell_style_xf(self, cell_style_xf_index: int) -> CellXf:
        """Return the named-style xf record at ``cell_style_xf_index``."""
        h = self._workbook._require()
        with _ArgScope() as scope:
            ptr = scope.struct(S.CELL_XF)
            _check(
                LIB.fm_workbook_get_cell_style_xf_at(
                    h, _uint(cell_style_xf_index, "cell_style_xf_index", role="position"), ptr
                )
            )
            return self._workbook._decode_cell_xf(ptr)


_install_workbook_locks(WorkbookOoxml)
# </ooxml-namespace>


# Bound last so `typing.get_type_hints` resolves the `Workbook` annotation above; `_workbook` imports this module.
from ._workbook import Workbook  # noqa: E402
