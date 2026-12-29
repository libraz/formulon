"""Chart codecs: titles, areas, markers, labels, series, plots, axes and chart data read from the engine, and the
chart patch encoders with their specs.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import numbers
import struct
from typing import Dict, List, Mapping, Optional, Sequence, Union

from . import _structs as S
from ._c import (
    LIB,
    _argument_message,
    _require_bool,
    _require_number,
    _require_record,
    _require_sequence,
    _sint,
    _uint,
)
from ._chart_records import (
    ChartAreaPaint,
    ChartAxis,
    ChartAxisTitleText,
    ChartCategories,
    ChartData,
    ChartDataSeries,
    ChartDataSource,
    ChartDataSourceFieldsInput,
    ChartLabels,
    ChartMarker,
    ChartPlot,
    ChartPoint,
    ChartSeries,
    ChartSeriesRanges,
    ChartTitle,
    ChartUnresolved,
)
from ._coordinates import SheetRect
from ._drawing_codec import _shape_paint_patch
from ._enums import (
    ChartAxisCrosses,
    ChartAxisKind,
    ChartAxisPosition,
    ChartBarDirection,
    ChartDomain,
    ChartExtendedLayout,
    ChartGrouping,
    ChartLabelPosition,
    ChartMarkerSymbol,
    ChartPlotType,
    ChartPointState,
    ChartRole,
    ChartSourceKind,
    ChartTickLabelPosition,
    ChartTitleKind,
    _enum,
    _enum_or_none,
)
from ._marshal import _ArgScope, _cell_rect_from, _check, _opt_cstr, _read_count, _read_struct, _tri
from ._paint_codec import _read_chart_fill, _read_chart_line, _shape_paint_read
from ._patch_codec import _PATCH_CLEAR, _PATCH_SET, _encode_clearable_patch, _encode_optional_patch, _encode_patch
from ._style_codec import _optional_color_from

# The C "no title" / "no legend" members; the binding reports them as a ``None`` record.
_CHART_TITLE_NONE = 0
_CHART_LEGEND_NONE = -1
# The series roles of `fm_chart_role_t` in order, which is also the order of `fm_chart_data_series_info_t.range_count`.
_CHART_ROLES = ("name", "categories", "values", "x", "y", "size")


# (patch key, C field, scalar kind) per patch struct.
_MARKER_PATCH_SPEC = (("symbol", "symbol", "i32"), ("size_pt", "size_pt", "f64"))
_MARKER_PATCH_CLEARABLE = ("size_pt", "fill", "line")
# The marker keys the paint encoders write, so the field spec does not list them.
_MARKER_PATCH_PAINT = ("fill", "line")
_LABELS_PATCH_SPEC = (
    ("show_value", "show_value", "bool"),
    ("show_category", "show_category", "bool"),
    ("show_series", "show_series", "bool"),
    ("show_percent", "show_percent", "bool"),
    ("show_legend_key", "show_legend_key", "bool"),
    ("separator", "separator", "str"),
    ("position", "position", "i32"),
    ("number_format", "number_format", "str"),
    ("font_color", "font_color", "color"),
    ("font_size_pt", "font_size_pt", "f64"),
    ("source_linked", "source_linked", "bool"),
    ("deleted", "deleted", "bool"),
)
_LABELS_PATCH_CLEARABLE = ("separator", "position", "number_format", "font_color", "font_size_pt")
_PLOT_PATCH_SPEC = (
    ("gap_width_pct", "gap_width_pct", "u32"),
    ("overlap_pct", "overlap_pct", "i32"),
    ("first_slice_angle_deg", "first_slice_angle_deg", "u32"),
    ("vary_colors", "vary_colors", "bool"),
    ("hole_size_pct", "hole_size_pct", "u32"),
)
_AXIS_PATCH_SPEC = (
    ("visible", "visible", "bool"),
    ("title", "title", "title"),
    ("min", "min", "f64"),
    ("max", "max", "f64"),
    ("major_unit", "major_unit", "f64"),
    ("number_format", "number_format", "str"),
    ("major_gridlines", "major_gridlines", "bool"),
    ("reversed", "reversed", "bool"),
    ("log_base", "log_base", "f64"),
    ("crosses", "crosses", "i32"),
    ("tick_label_position", "tick_label_position", "i32"),
    ("minor_unit", "minor_unit", "f64"),
    ("minor_gridlines", "minor_gridlines", "bool"),
    ("position", "position", "i32"),
    ("source_linked", "source_linked", "bool"),
)
_PREVIEW_OVERRIDE_SPEC = (
    ("direction", "direction", "i32"),
    ("header_row", "header_row", "bool"),
    ("header_column", "header_column", "bool"),
    ("blanks_as", "blanks_as", "i32"),
    ("plot_visible_only", "plot_visible_only", "bool"),
    ("na_as_blank", "na_as_blank", "bool"),
)
_DISPLAY_PATCH_SPEC = (
    ("blanks_as", "blanks_as", "i32"),
    ("plot_visible_only", "plot_visible_only", "bool"),
    ("na_as_blank", "na_as_blank", "bool"),
    ("style", "style", "i32"),
)
_DISPLAY_AREA_KEYS = ("chart_area", "plot_area")
_SERIES_REF_KEYS = ("name", "categories", "values", "x", "y", "size")


def _read_chart_title(d: Dict[str, object]) -> Optional[ChartTitle]:
    if d["kind"] == _CHART_TITLE_NONE:
        return None
    return ChartTitle(
        kind=_enum(ChartTitleKind, d["kind"]),
        text=LIB.read_optional_cstr(d["text"]),
        formula=LIB.read_optional_cstr(d["formula"]),
    )


def _read_chart_area(d: Dict[str, object]) -> ChartAreaPaint:
    return ChartAreaPaint(
        fill=_shape_paint_read(_read_chart_fill(d["fill"])), line=_shape_paint_read(_read_chart_line(d["line"]))
    )


def _read_chart_marker(d: Dict[str, object]) -> ChartMarker:
    return ChartMarker(
        symbol=_enum(ChartMarkerSymbol, d["symbol"]),
        size_pt=d["size_pt"] if d["has_size_pt"] else None,
        fill=_shape_paint_read(_read_chart_fill(d["fill"])),
        line=_shape_paint_read(_read_chart_line(d["line"])),
    )


def _read_chart_labels(d: Dict[str, object]) -> ChartLabels:
    return ChartLabels(
        show_value=bool(d["show_value"]),
        show_category=bool(d["show_category"]),
        show_series=bool(d["show_series"]),
        show_percent=bool(d["show_percent"]),
        show_legend_key=bool(d["show_legend_key"]),
        separator=_opt_cstr(d["separator"]),
        position=_enum(ChartLabelPosition, d["position"]) if d["has_position"] else None,
        number_format=_opt_cstr(d["number_format"]),
        source_linked=bool(d["source_linked"]),
        font_color=_optional_color_from(d["font_color"]),
        font_size_pt=d["font_size_pt"] if d["has_font_size_pt"] else None,
        deleted=bool(d["deleted"]),
    )


def _read_chart_data_source(chart: int, plot: int, series: int, role: int, d: Dict[str, object]) -> ChartDataSource:
    kind = _enum(ChartSourceKind, d["kind"])
    literal: List[Union[float, str]] = []
    if kind == ChartSourceKind.LITERAL:
        for i in range(d["literal_count"]):
            point = _read_struct(LIB.fm_chart_get_series_literal_at, S.CHART_LITERAL, chart, plot, series, role, i)
            literal.append(LIB.read_cstr(point["text"]) if point["is_text"] else point["number"])
    return ChartDataSource(kind=kind, formula=LIB.read_cstr(d["formula"]), literal=literal)


def _read_chart_series(chart: int, plot: int, series: int) -> ChartSeries:
    d = _read_struct(LIB.fm_chart_get_series_at, S.CHART_SERIES, chart, plot, series)
    sources = {key: _read_chart_data_source(chart, plot, series, role, d[key]) for role, key in enumerate(_CHART_ROLES)}
    points: List[ChartPoint] = []
    for i in range(d["point_count"]):
        p = _read_struct(LIB.fm_chart_get_series_point_at, S.CHART_POINT, chart, plot, series, i)
        points.append(
            ChartPoint(
                index=p["idx"],
                fill=_shape_paint_read(_read_chart_fill(p["fill"])),
                line=_shape_paint_read(_read_chart_line(p["line"])),
                marker=_read_chart_marker(p["marker"]) if p["has_marker"] else None,
            )
        )
    return ChartSeries(
        series_id=d["series_id"],
        order=d["order"],
        filtered=bool(d["filtered"]),
        fill=_shape_paint_read(_read_chart_fill(d["fill"])),
        line=_shape_paint_read(_read_chart_line(d["line"])),
        marker=_read_chart_marker(d["marker"]) if d["has_marker"] else None,
        smooth=_tri(d["smooth"]),
        points=points,
        labels=_read_chart_labels(d["labels"]) if d["has_labels"] else None,
        **sources,
    )


def _read_chart_plot(chart: int, plot: int) -> ChartPlot:
    d = _read_struct(LIB.fm_chart_get_plot_at, S.CHART_PLOT, chart, plot)
    return ChartPlot(
        type=_enum(ChartPlotType, d["type"]),
        extended_layout=_enum_or_none(ChartExtendedLayout, d["extended_layout"]),
        bar_direction=_enum_or_none(ChartBarDirection, d["bar_direction"]),
        grouping=_enum(ChartGrouping, d["grouping"]) if d["has_grouping"] else None,
        vary_colors=_tri(d["vary_colors"]) is True,
        gap_width_pct=d["gap_width_pct"] if d["has_gap_width_pct"] else None,
        overlap_pct=d["overlap_pct"] if d["has_overlap_pct"] else None,
        hole_size_pct=d["hole_size_pct"] if d["has_hole_size_pct"] else None,
        first_slice_angle_deg=d["first_slice_angle_deg"] if d["has_first_slice_angle_deg"] else None,
        axis_ids=[
            _read_count(LIB.fm_chart_get_plot_axis_id_at, chart, _uint(plot, "plot"), _uint(i, "idx", role="position"))
            for i in range(d["axis_id_count"])
        ],
        series=[_read_chart_series(chart, plot, i) for i in range(d["series_count"])],
    )


def _read_chart_axis(chart: int, idx: int) -> ChartAxis:
    d = _read_struct(LIB.fm_chart_get_axis_at, S.CHART_AXIS, chart, idx)
    return ChartAxis(
        id=d["id"],
        kind=_enum(ChartAxisKind, d["kind"]),
        position=_enum(ChartAxisPosition, d["position"]),
        visible=bool(d["visible"]),
        cross_axis=d["cross_axis"],
        crosses=_enum_or_none(ChartAxisCrosses, d["crosses"]),
        crosses_at=d["crosses_at"] if d["has_crosses_at"] else None,
        min=d["min"] if d["has_min"] else None,
        max=d["max"] if d["has_max"] else None,
        major_unit=d["major_unit"] if d["has_major_unit"] else None,
        minor_unit=d["minor_unit"] if d["has_minor_unit"] else None,
        log_base=d["log_base"] if d["has_log_base"] else None,
        reversed=bool(d["reversed"]),
        number_format=_opt_cstr(d["number_format"]),
        source_linked=bool(d["source_linked"]),
        title=_read_chart_title(d["title"]),
        major_gridlines=bool(d["major_gridlines"]),
        minor_gridlines=bool(d["minor_gridlines"]),
        tick_label_position=_enum_or_none(ChartTickLabelPosition, d["tick_label_position"]),
    )


def _read_chart_data_array(ptr: int, count: int, fmt: str, width: int) -> Optional[List]:
    """Copy ``count`` values of struct format ``fmt`` out of a handle-owned array; ``None`` when there is no array."""
    if not ptr:
        return None
    if count == 0:
        return []
    return list(struct.unpack(f"<{count}{fmt}", LIB.read_bytes(ptr, count * width)))


def _read_chart_data(data: int) -> ChartData:
    """Decode an open chart-data handle."""
    info = _read_struct(LIB.fm_chart_data_get_info, S.CHART_DATA_INFO, data)
    labels: List[str] = []
    values: List[Optional[float]] = []
    with _ArgScope() as scope:
        label_out = scope.out_ptr()
        has_value_out = scope.out_ptr()
        value_out = scope.alloc(8)
        for i in range(info["category_label_count"]):
            _check(
                LIB.fm_chart_data_get_category_at(
                    data, _uint(i, "idx", role="position"), label_out, has_value_out, value_out
                )
            )
            labels.append(LIB.read_cstr(LIB.read_u32(label_out)))
            values.append(LIB.read_f64(value_out) if LIB.read_i32(has_value_out) else None)
        levels: List[List[str]] = []
        for level in range(info["category_level_count"]):
            size = _read_count(LIB.fm_chart_data_get_category_level_count, data, _uint(level, "level"))
            names: List[str] = []
            for i in range(size):
                _check(
                    LIB.fm_chart_data_get_category_level_at(
                        data, _uint(level, "level"), _uint(i, "idx", role="position"), label_out
                    )
                )
                names.append(LIB.read_cstr(LIB.read_u32(label_out)))
            levels.append(names)

    series: List[ChartDataSeries] = []
    for i in range(info["series_count"]):
        s = _read_struct(LIB.fm_chart_data_get_series_at, S.CHART_DATA_SERIES, data, i)
        points = _read_struct(LIB.fm_chart_data_get_series_points, S.CHART_DATA_POINTS, data, i)
        n = points["count"]
        ranges = ChartSeriesRanges()
        for role, key in enumerate(_CHART_ROLES):
            for j in range(s["range_count"][role]):
                r = _read_struct(LIB.fm_chart_data_get_range_at, S.SHEET_RECT, data, i, role, j)
                getattr(ranges, key).append(SheetRect(sheet=r["sheet_index"], rect=_cell_rect_from(r["rect"])))
        series.append(
            ChartDataSeries(
                plot_index=s["plot_index"],
                series_id=s["series_id"],
                name=_opt_cstr(s["name"]),
                number_format=LIB.read_cstr(s["number_format"]),
                x_number_format=LIB.read_optional_cstr(s["x_number_format"]),
                filtered=bool(s["filtered"]),
                values=_read_chart_data_array(points["values"], n, "d", 8) or [],
                states=[_enum(ChartPointState, st) for st in _read_chart_data_array(points["states"], n, "B", 1) or []],
                x=_read_chart_data_array(points["x"], n, "d", 8),
                sizes=_read_chart_data_array(points["sizes"], n, "d", 8) if s["has_sizes"] else None,
                ranges=ranges,
            )
        )
    return ChartData(
        domain=ChartDomain.XY if info["is_xy"] else ChartDomain.CATEGORY,
        point_count=info["point_count"],
        categories=ChartCategories(
            labels=labels,
            levels=levels,
            values=values if info["category_value_count"] else None,
            number_format=LIB.read_optional_cstr(info["category_number_format"]),
            generated=bool(info["categories_generated"]),
        ),
        series=series,
        title_text=_opt_cstr(info["title_text"]),
        axis_title_texts=[
            ChartAxisTitleText(axis_id=t["axis_id"], text=LIB.read_cstr(t["text"]))
            for t in (
                _read_struct(LIB.fm_chart_data_get_axis_title_at, S.CHART_AXIS_TITLE_TEXT, data, i)
                for i in range(info["axis_title_count"])
            )
        ],
        unresolved=[
            ChartUnresolved(series_id=u["series_id"], role=_enum(ChartRole, u["role"]), axis_id=u["axis_id"])
            for u in (
                _read_struct(LIB.fm_chart_data_get_unresolved_at, S.CHART_UNRESOLVED, data, i)
                for i in range(info["unresolved_count"])
            )
        ],
    )


def _encode_paint_patches(out: Dict[str, object], patch: Mapping, scope: _ArgScope, path: str = "") -> None:
    """Encode the nested ``fill`` / ``line`` of ``patch``: an absent key keeps the paint, ``None`` removes it,
    and a record or patch mapping applies as in :func:`_shape_paint_patch`."""
    for name in ("fill", "line"):
        out[name] = _shape_paint_patch(
            name, patch.get(name), scope, clear=name in patch and patch[name] is None, path=path
        )


def _encode_display_patch(patch: Mapping, scope: _ArgScope) -> Dict[str, object]:
    """Encode a :class:`ChartDisplayPatch`: the flat members, then the nested ``chart_area`` / ``plot_area`` paints.

    The area keys cannot be removed, so ``None`` on one is a ``TypeError``.
    """
    out = _encode_patch(_DISPLAY_PATCH_SPEC, patch, _DISPLAY_AREA_KEYS, scope)
    for area in _DISPLAY_AREA_KEYS:
        if area not in patch:
            continue
        value = patch[area]
        if not isinstance(value, Mapping):
            raise TypeError(_argument_message(area, "must be a ChartAreaPaintPatch"))
        unknown = set(value) - {"fill", "line"}
        if unknown:
            field = sorted(unknown)[0]
            raise TypeError(_argument_message(area, f"has no field {field}"))
        nested: Dict[str, object] = {}
        _encode_paint_patches(nested, value, scope, area)
        out[area] = nested
    return out


def _record_patch(value: object, record_type: type, keys: Sequence[str], path: str) -> Mapping:
    """``value`` as a patch mapping: a read ``record_type`` carries every one of ``keys``, so a ``None`` field clears
    that property; a mapping is used as is."""
    if isinstance(value, record_type):
        return {key: getattr(value, key) for key in keys}
    if not isinstance(value, Mapping):
        raise TypeError(_argument_message(path, f"must be a {record_type.__name__}, a patch or None"))
    return value


def _encode_marker_patch(value: object, scope: _ArgScope, path: str = "marker") -> Dict[str, object]:
    keys = [key for key, _, _ in _MARKER_PATCH_SPEC] + list(_MARKER_PATCH_PAINT)
    patch = _record_patch(value, ChartMarker, keys, path)
    out = _encode_clearable_patch(_MARKER_PATCH_SPEC, _MARKER_PATCH_CLEARABLE, patch, path, scope, _MARKER_PATCH_PAINT)
    _encode_paint_patches(out, patch, scope, path)
    return out


def _encode_labels_patch(value: object, scope: _ArgScope, path: str = "labels") -> Dict[str, object]:
    patch = _record_patch(value, ChartLabels, [key for key, _, _ in _LABELS_PATCH_SPEC], path)
    return _encode_clearable_patch(_LABELS_PATCH_SPEC, _LABELS_PATCH_CLEARABLE, patch, path, scope)


def _data_source_spec(value: object, key: str, scope: _ArgScope) -> Dict[str, object]:
    """Encode a series input as an ``fm_chart_data_source_spec_t``.

    The input is reference text, a :class:`ChartDataSourceFieldsInput` or a :class:`ChartDataSource`; a ``REF``
    source needs its ``formula`` and a ``LITERAL`` source its ``literal``, and a field the kind does not use is
    not read.
    """
    if isinstance(value, str):
        return {"kind": ChartSourceKind.REF, "formula": scope.cstr(value, path=key)}
    _require_record(
        value,
        (ChartDataSourceFieldsInput, ChartDataSource),
        key,
        "str, a ChartDataSourceFieldsInput, a ChartDataSource or None",
    )
    kind = _enum(ChartSourceKind, _sint(value.kind, f"{key}.kind"))
    if kind == ChartSourceKind.NONE:
        return {"kind": int(kind)}
    if kind == ChartSourceKind.REF:
        if value.formula is None:
            raise TypeError(_argument_message(f"{key}.formula", "is required"))
        if not isinstance(value.formula, str):
            raise TypeError(_argument_message(f"{key}.formula", "must be a string"))
        return {"kind": int(kind), "formula": scope.cstr(value.formula, path=f"{key}.formula")}
    # An unknown kind is the engine's refusal.
    if kind != ChartSourceKind.LITERAL:
        return {"kind": kind}
    if value.literal is None:
        raise TypeError(_argument_message(f"{key}.literal", "is required"))
    _require_sequence(value.literal, f"{key}.literal")
    points = list(value.literal)
    array = scope.struct_array(S.CHART_LITERAL, len(points))
    for i, point in enumerate(points):
        is_text = isinstance(point, str)
        if not is_text and (isinstance(point, bool) or not isinstance(point, numbers.Real)):
            raise TypeError(_argument_message(f"{key}.literal[{i}]", "must be a number or a string"))
        S.CHART_LITERAL.pack(
            LIB,
            array + i * S.CHART_LITERAL.size,
            {
                "idx": _uint(i, "idx", role="position"),
                "is_text": 1 if is_text else 0,
                "number": 0.0 if is_text else float(point),
                "text": scope.cstr(point, path=f"{key}.literal[{i}]") if is_text else 0,
            },
        )
    return {"kind": int(kind), "literal": array, "literal_count": len(points)}


def _encode_series_patch(patch: Mapping, scope: _ArgScope, path: str = "") -> Dict[str, object]:
    """Encode a series patch; ``path`` names the record it came from, empty for keyword arguments."""
    prefix = f"{path}." if path else ""
    unknown = set(patch) - set(_SERIES_REF_KEYS) - {"fill", "line", "marker", "smooth", "labels"}
    if unknown:
        assert path
        field = sorted(unknown)[0]
        raise TypeError(_argument_message(path, f"has no field {field}"))
    out: Dict[str, object] = {}
    for key in _SERIES_REF_KEYS:
        if key not in patch:
            continue
        if patch[key] is None:
            out[key + "_op"] = _PATCH_CLEAR
        else:
            out[key + "_op"] = _PATCH_SET
            out[key] = _data_source_spec(patch[key], prefix + key, scope)
    _encode_paint_patches(out, patch, scope, path)
    _encode_optional_patch(out, "marker", patch, _encode_marker_patch, scope, path)
    _encode_optional_patch(out, "labels", patch, _encode_labels_patch, scope, path)
    if "smooth" in patch:
        out["smooth_op"] = _PATCH_CLEAR if patch["smooth"] is None else _PATCH_SET
        out["smooth"] = 0 if patch["smooth"] is None else _require_bool(patch["smooth"], prefix + "smooth")
    return out


def _encode_point_patch(patch: Optional[Mapping], scope: _ArgScope, path: str = "") -> Dict[str, object]:
    """Encode a data-point patch; an empty patch keeps everything and ``None`` clears every member.
    ``path`` names the record the patch came from, empty for keyword arguments.

    A point whose override ends empty loses its ``c:dPt``, so ``None`` is how a point override is removed.
    """
    if patch is None:
        patch = {"fill": None, "line": None, "marker": None}
    out: Dict[str, object] = {}
    _encode_paint_patches(out, patch, scope, path)
    _encode_optional_patch(out, "marker", patch, _encode_marker_patch, scope, path)
    return out


def _encode_axis_patch(patch: Mapping, scope: _ArgScope) -> Dict[str, object]:
    out = _encode_patch(_AXIS_PATCH_SPEC, patch, ("crosses_at",), scope)
    if "crosses_at" in patch:
        out["crosses_at_op"] = _PATCH_SET
        out["crosses_at"] = _require_number(patch["crosses_at"], "crosses_at", finite=False)
    return out
