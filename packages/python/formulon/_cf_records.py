"""The conditional-format records: rules as read, their colour-scale, data-bar and icon-set parts and patches, the
per-type rule inputs, and the per-cell match reads.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, TypedDict, Union

from ._coordinates import CellRect
from ._enums import (
    CfDataBarAxisPosition,
    CfDataBarDirection,
    CfMatchKind,
    CfRuleType,
    CfValueObjectType,
    ComparisonOperator,
    DatePeriod,
    IconSetName,
    _enum,
)
from ._style_records import Color, ColorInput, Dxf, DxfInput, _no_color


@dataclass(frozen=True)
class CfMatchBar:
    """The data bar of a data-bar :class:`CfMatch`."""

    #: Length of the bar as a percentage (0 to 100) of the bar area, which is the cell width less a fixed padding.
    length_pct: float
    #: Position of the axis as a percentage of the cell width, measured from the left edge: 0 for an axis at the left
    #: edge, 50 for a centred axis.
    axis_position_pct: float
    #: ``True`` when the bar draws in the negative direction.
    is_negative: bool
    #: The fill colour of the bar, resolved to RGB.
    fill: Color
    #: The border colour, resolved to RGB; ``None`` when the bar draws no border.
    border: Optional[Color]
    #: ``True`` when the bar is filled with a gradient.
    gradient: bool
    #: The direction of the rule; the geometry is stated from the left edge and a host mirrors a right-to-left bar.
    direction: CfDataBarDirection = CfDataBarDirection.CONTEXT


@dataclass(frozen=True)
class CfMatchIcon:
    """The icon of an icon-set :class:`CfMatch`: its set and the 0-based icon index within it."""

    #: The icon set the icon comes from, ``THREE_ARROWS`` .. ``FIVE_BOXES``.
    icon_set: IconSetName
    #: The 0-based index of the icon within the set, after the rule's reverse setting has been applied.
    icon_index: int

    def __post_init__(self) -> None:
        object.__setattr__(self, "icon_set", _enum(IconSetName, self.icon_set))


@dataclass(frozen=True)
class CfMatch:
    """A resolved conditional-format match for one cell."""

    #: The kind of match; selects which of the other members carry data.
    kind: CfMatchKind
    #: The workbook-global priority of the matching rule; a smaller number ranks higher, and matches of a cell come in
    #: ascending order.
    priority: int
    #: The 0-based index of the differential format the rule applies; ``None`` when the rule applies no format. Set for
    #: a differential-format match.
    dxf_index: Optional[int] = None
    #: The interpolated fill colour of a colour-scale match, resolved to RGB; ``None`` for other kinds.
    color: Optional[Color] = None
    #: The data bar of a data-bar match; ``None`` for other kinds.
    bar: Optional[CfMatchBar] = None
    #: The icon of an icon-set match; ``None`` for other kinds.
    icon: Optional[CfMatchIcon] = None


@dataclass(frozen=True)
class CfCell:
    """One cell's CF matches inside a viewport-range evaluation."""

    #: The 0-based row of the cell.
    row: int
    #: The 0-based column of the cell.
    col: int
    #: The rules that match the cell, in ascending priority order, so the first entry is the highest priority.
    matches: List[CfMatch]


@dataclass(frozen=True)
class CfValueObject:
    """One conditional-format threshold."""

    #: The kind of threshold, which decides how ``value`` is read (a number, a percentage, a percentile, a formula, or
    #: the minimum or maximum of the data).
    type: CfValueObjectType
    #: The number, percentage or formula the ``type`` reads, with a leading ``=`` on a formula; ``None`` for a type that
    #: reads none (minimum, maximum). An empty string is ``InvalidArgumentError``.
    value: Optional[str] = None
    #: Whether the threshold is inclusive: ``True`` compares with ``>=``, ``False`` with ``>``.
    gte: bool = True

    def __post_init__(self) -> None:
        object.__setattr__(self, "type", _enum(CfValueObjectType, self.type))


@dataclass(frozen=True)
class CfColorScale:
    """``<colorScale>`` payload of a conditional-format rule as read: one colour per threshold."""

    #: The two or three thresholds of the scale, from lowest to highest.
    thresholds: List[CfValueObject]
    #: The colour at each threshold, in the same order and count as ``thresholds``.
    colors: List[Color]


@dataclass
class CfColorScaleInput:
    """``<colorScale>`` payload of a rule to add: two or three thresholds with as many colours."""

    #: The two or three thresholds of the scale, from lowest to highest. ``AUTO_MIN`` / ``AUTO_MAX`` are data-bar
    #: types; a threshold carrying one is ``InvalidArgumentError``.
    thresholds: List[CfValueObject]
    #: The colour at each threshold, in the same order and count as ``thresholds``.
    colors: List[ColorInput]


@dataclass(frozen=True)
class CfDataBar:
    """``<dataBar>`` payload of a conditional-format rule as read.

    The fields after ``max_length_pct`` live in the ``x14`` extension rather than the legacy element;
    ``None`` marks a negative fill or a border the rule does not state. In a loaded bar, the extension's
    border, negative fill, negative border and axis colours go in file order to those it asks for (a negative
    border only on a bar with a border); one left without a colour reads the automatic colour.
    """

    #: The threshold at which the bar is shortest.
    min: CfValueObject
    #: The threshold at which the bar is longest.
    max: CfValueObject
    #: The fill colour of the bar.
    fill: Color
    #: ``True`` (the default) shows the cell value beside the bar; ``False`` hides it.
    show_value: bool = True
    #: The shortest bar length as a percentage of the bar area; defaults to 10.
    min_length_pct: int = 10
    #: The longest bar length as a percentage of the bar area; defaults to 90.
    max_length_pct: int = 90
    #: ``True`` (the default) fills the bar with a gradient, ``False`` with a solid colour.
    gradient: bool = True
    #: Where the axis between negative and positive bars sits; automatic by default.
    axis_position: CfDataBarAxisPosition = CfDataBarAxisPosition.AUTOMATIC
    #: The fill colour of negative bars; ``None`` when the rule states none, which means they use ``fill``. A stated
    #: colour reads as itself, even when it equals ``fill``.
    negative_fill: Optional[Color] = None
    #: The border colour of positive bars; ``None`` when the rule states none, which means no border.
    border: Optional[Color] = None
    #: The border colour of negative bars; ``None`` when the rule states none, which means no negative border.
    negative_border: Optional[Color] = None
    #: The colour of the axis line; opaque black when the rule states none. A loaded bar whose extension has an axis
    #: but no colour left for it reads the automatic colour.
    axis_color: Color = field(default_factory=_no_color)
    #: The edge the bar grows from.
    direction: CfDataBarDirection = CfDataBarDirection.CONTEXT


@dataclass
class CfDataBarInput:
    """``<dataBar>`` payload of a rule to add."""

    #: The threshold at which the bar is shortest.
    min: CfValueObject
    #: The threshold at which the bar is longest.
    max: CfValueObject
    #: The fill colour of the bar.
    fill: ColorInput
    #: ``True`` shows the cell value beside the bar, ``False`` hides it; omitted or ``None`` keeps the default, shown.
    show_value: Optional[bool] = None
    #: The shortest bar length as a percentage of the bar area, 0 to 100; omitted or ``None`` keeps the default, 10.
    min_length_pct: Optional[int] = None
    #: The longest bar length as a percentage of the bar area, 0 to 100; omitted or ``None`` keeps the default, 90.
    max_length_pct: Optional[int] = None
    #: ``True`` fills the bar with a gradient, ``False`` with a solid colour; omitted or ``None`` keeps the default, a
    #: gradient.
    gradient: Optional[bool] = None
    #: Where the axis between negative and positive bars sits; omitted or ``None`` keeps the default, automatic.
    axis_position: Optional[CfDataBarAxisPosition] = None
    #: The fill colour of negative bars; omitted or ``None`` states none, and they use ``fill``. A stated colour is kept
    #: when ``fill`` changes, even one equal to it.
    negative_fill: Optional[ColorInput] = None
    #: The border colour of positive bars; omitted or ``None`` keeps the default, no border.
    border: Optional[ColorInput] = None
    #: The border colour of negative bars; omitted or ``None`` keeps the default, no negative border. A bar with no
    #: border of its own saves no negative border.
    negative_border: Optional[ColorInput] = None
    #: The colour of the axis line; omitted or ``None`` keeps the default, black.
    axis_color: Optional[ColorInput] = None
    #: The edge the bar grows from; omitted or ``None`` keeps the default, the context direction (the sheet's reading
    #: direction).
    direction: Optional[CfDataBarDirection] = None


@dataclass(frozen=True)
class CfIconSet:
    """``<iconSet>`` payload of a conditional-format rule as read."""

    #: The icon set the rule draws from, ``THREE_ARROWS`` .. ``FIVE_BOXES``.
    name: IconSetName
    #: The thresholds between the icons: N-1 for an icon set of N icons; the lowest bound is ``floor``, not a threshold.
    #: A formula value carries its leading ``=`` on read.
    thresholds: List[CfValueObject]
    #: ``True`` draws the icons in reverse order; defaults to ``False``.
    reverse: bool = False
    #: ``True`` (the default) shows the cell value beside the icon; ``False`` hides it.
    show_value: bool = True
    #: Round-trip only: preserved across load and save but never consulted during evaluation, since each threshold's own
    #: type decides how it is read. Defaults to ``True``.
    percent: bool = True
    #: The lower bound of the lowest icon's bucket; a cell below it gets no icon. ``None`` when the rule states none.
    floor: Optional[CfValueObject] = None
    #: For a custom icon set, the icon drawn for each level; ``None`` when the set draws its own icons.
    icons: Optional[List["CfIcon"]] = None

    def __post_init__(self) -> None:
        object.__setattr__(self, "name", _enum(IconSetName, self.name))


@dataclass
class CfIconSetInput:
    """``<iconSet>`` payload of a rule to add. ``None`` on ``reverse`` takes its default."""

    #: The icon set the rule draws from, ``THREE_ARROWS`` .. ``FIVE_BOXES``; ``NO_ICONS`` raises :class:`InvalidArgumentError`.
    name: IconSetName
    #: The thresholds between the icons: exactly N-1 for an icon set of N icons (the lowest bound is ``floor``, not a
    #: threshold); any other count is rejected as an invalid argument. A formula value takes a leading ``=`` with or
    #: without it. ``AUTO_MIN`` / ``AUTO_MAX`` are data-bar types; a threshold carrying one is ``InvalidArgumentError``.
    thresholds: List[CfValueObject]
    #: ``True`` draws the icons in reverse order; defaults to ``False``.
    reverse: bool = False
    #: ``True`` shows the cell value beside the icon, ``False`` hides it; omitted or ``None`` keeps the default, shown.
    show_value: Optional[bool] = None
    #: Round-trip only: preserved across load and save but never consulted during evaluation, since each threshold's own
    #: type decides how it is read. Omitted or ``None`` keeps the default, ``True``.
    percent: Optional[bool] = None
    #: The lower bound of the lowest icon's bucket; a cell below it gets no icon. Omitted or ``None`` keeps Excel's
    #: default, a percent threshold of 0. An ``AUTO_MIN`` / ``AUTO_MAX`` floor is ``InvalidArgumentError``.
    floor: Optional[CfValueObject] = None
    #: For a custom icon set, one icon per level (the set's icon count); omitted, empty or ``None`` uses the set's own
    #: icons. Evaluation still buckets against ``name``.
    icons: Optional[List["CfIcon"]] = None

    def __post_init__(self) -> None:
        self.name = _enum(IconSetName, self.name)


@dataclass(frozen=True)
class CfIcon:
    """One level of a custom icon set."""

    #: The icon set the icon comes from; the no-icons member for a level that draws nothing. ``None`` is a level that
    #: names no icon of a known set (a read gives it, with index 0, for such a file spelling); given back, it is stored
    #: as the no-icons level and takes index 0 only. Required.
    icon_set: Optional[IconSetName]
    #: The 0-based index of the icon within ``icon_set``. Required.
    icon_index: int

    def __post_init__(self) -> None:
        if self.icon_set is not None:
            object.__setattr__(self, "icon_set", _enum(IconSetName, self.icon_set))


class CfColorScalePatch(TypedDict, total=False):
    """The ``color_scale`` of :meth:`Sheet.update_cf_rule`, a partial :class:`CfColorScaleInput`.

    An omitted key keeps the stored value. A :class:`CfColorScale` read back is accepted in its place.
    """

    #: The two or three thresholds of the scale, from lowest to highest. Omitted keeps them.
    thresholds: List[CfValueObject]
    #: The colour at each threshold, in the same order and count as ``thresholds``. Omitted keeps them.
    colors: List[ColorInput]


class CfDataBarPatch(TypedDict, total=False):
    """The ``data_bar`` of :meth:`Sheet.update_cf_rule`, a partial :class:`CfDataBarInput`.

    An omitted key keeps the stored value and ``None`` on a key that has a default restores it. A
    :class:`CfDataBar` read back is accepted in its place.
    """

    #: The threshold at which the bar is shortest. Omitted keeps it.
    min: CfValueObject
    #: The threshold at which the bar is longest. Omitted keeps it.
    max: CfValueObject
    #: The fill colour of the bar. Omitted keeps it.
    fill: ColorInput
    #: ``True`` shows the cell value beside the bar, ``False`` hides it. Omitted keeps it, ``None`` restores the
    #: default, shown.
    show_value: Optional[bool]
    #: The shortest bar length as a percentage of the bar area, 0 to 100. Omitted keeps it, ``None`` restores the
    #: default, 10.
    min_length_pct: Optional[int]
    #: The longest bar length as a percentage of the bar area, 0 to 100. Omitted keeps it, ``None`` restores the
    #: default, 90.
    max_length_pct: Optional[int]
    #: ``True`` fills the bar with a gradient, ``False`` with a solid colour. Omitted keeps it, ``None`` restores the
    #: default, a gradient.
    gradient: Optional[bool]
    #: Where the axis between negative and positive bars sits. Omitted keeps it, ``None`` restores the default,
    #: automatic.
    axis_position: Optional[CfDataBarAxisPosition]
    #: The fill colour of negative bars. Omitted keeps it, ``None`` restores the default, the bar's ``fill``.
    negative_fill: Optional[ColorInput]
    #: The border colour of positive bars. Omitted keeps it, ``None`` restores the default, no border.
    border: Optional[ColorInput]
    #: The border colour of negative bars. Omitted keeps it, ``None`` restores the default, no negative border.
    negative_border: Optional[ColorInput]
    #: The colour of the axis line. Omitted keeps it, ``None`` restores the default, black.
    axis_color: Optional[ColorInput]
    #: The edge the bar grows from. Omitted keeps it, ``None`` restores the default, the context direction.
    direction: Optional[CfDataBarDirection]


class CfIconSetPatch(TypedDict, total=False):
    """The ``icon_set`` of :meth:`Sheet.update_cf_rule`, a partial :class:`CfIconSetInput`.

    An omitted key keeps the stored value and ``None`` on a key that has a default restores it. A
    :class:`CfIconSet` read back is accepted in its place.
    """

    #: The icon set the rule draws from, ``THREE_ARROWS`` .. ``FIVE_BOXES``; ``NO_ICONS`` raises
    #: :class:`InvalidArgumentError`. Omitted keeps it.
    name: IconSetName
    #: The thresholds between the icons: exactly N-1 for an icon set of N icons. Omitted keeps them.
    thresholds: List[CfValueObject]
    #: ``True`` draws the icons in reverse order. Omitted keeps it.
    reverse: bool
    #: ``True`` shows the cell value beside the icon, ``False`` hides it. Omitted keeps it, ``None`` restores the
    #: default, shown.
    show_value: Optional[bool]
    #: Round-trip only: preserved across load and save but never consulted during evaluation. Omitted keeps it,
    #: ``None`` restores the default, ``True``.
    percent: Optional[bool]
    #: The lower bound of the lowest icon's bucket; a cell below it gets no icon. Omitted keeps it, ``None`` restores
    #: Excel's default, a percent threshold of 0.
    floor: Optional[CfValueObject]
    #: For a custom icon set, one icon per level. Omitted keeps them; ``None`` or an empty list restores the set's own
    #: icons.
    icons: Optional[List["CfIcon"]]


@dataclass(frozen=True)
class ConditionalFormat:
    """A conditional-format rule (getter result, in :meth:`Sheet.list_cf_rules` order)."""

    #: The rule's identifier, unique on its sheet, except that a loaded file can give two rules one id, a state
    #: Excel saves: a call taking an id then acts on the first of the two in list order. A loaded id reads upper
    #: case, unless it matches a rule's x14 link, ignoring case, and then keeps the case the file gave it. A rule
    #: whose file gives it no id reads a session id: stable while the workbook is open across edits of the rule or
    #: of other rules, row and column edits and sheet insert, remove or reorder, and never reused within the
    #: session; assigned again on load or sheet copy and never saved. A row or column edit that splits a rule's
    #: ranges into several rules keeps the id on one of them; the others read new ids.
    id: str
    #: The kind of rule; selects which of the other members apply.
    type: CfRuleType
    #: The workbook-global priority of the rule; a smaller number ranks higher.
    priority: int
    #: ``True`` when lower-priority rules are not applied to a cell this rule matches.
    stop_if_true: bool
    #: The cell ranges the rule applies to.
    ranges: List[CellRect]
    #: The 0-based index of the differential format the rule applies; ``None`` when the rule applies no format.
    dxf_index: Optional[int]
    #: The first formula of the rule, leading ``=`` included; ``None`` when the rule has none. Used by expression and
    #: cell-is rules, and stored by the text and blank/error/duplicate kinds.
    formula1: Optional[str]
    #: The second formula of the rule, leading ``=`` included, for the between and not-between operators; ``None``
    #: otherwise.
    formula2: Optional[str]
    #: The comparison operator; ``None`` unless the rule is a cell-is rule.
    operator: Optional[ComparisonOperator]
    #: The number of values (or percent of values with ``percent``) a top/bottom rule selects; ``None`` unless the rule
    #: is a top/bottom rule.
    rank: Optional[int]
    #: ``True`` when ``rank`` is a percentage of the values rather than a count; ``None`` unless the rule is a
    #: top/bottom rule.
    percent: Optional[bool]
    #: ``True`` when a top/bottom rule selects the lowest values; ``None`` unless the rule is a top/bottom rule.
    bottom: Optional[bool]
    #: ``True`` for values above the average, ``False`` for below; ``None`` unless the rule is an above-average rule.
    above_average: Optional[bool]
    #: ``True`` when values equal to the average also match; ``None`` unless the rule is an above-average rule.
    equal_average: Optional[bool]
    #: The number of standard deviations from the average the rule requires; ``None`` for a plain comparison with the
    #: average, and unless the rule is an above-average rule.
    std_dev: Optional[float]
    #: The text a text rule tests for; ``None`` unless the rule is a contains, not-contains, begins-with or ends-with
    #: rule.
    text: Optional[str]
    #: The date period a time-period rule matches; ``None`` unless the rule is a time-period rule.
    time_period: Optional[DatePeriod]
    #: The colour-scale payload; ``None`` unless the rule is a colour-scale rule.
    color_scale: Optional[CfColorScale]
    #: The data-bar payload; ``None`` unless the rule is a data-bar rule.
    data_bar: Optional[CfDataBar]
    #: The icon-set payload; ``None`` unless the rule is an icon-set rule.
    icon_set: Optional[CfIconSet]

    def __post_init__(self) -> None:
        object.__setattr__(self, "type", _enum(CfRuleType, self.type))
        if self.operator is not None:
            object.__setattr__(self, "operator", _enum(ComparisonOperator, self.operator))
        if self.time_period is not None:
            object.__setattr__(self, "time_period", _enum(DatePeriod, self.time_period))


@dataclass(kw_only=True)
class _CfRuleInput:
    """The members every rule input shares. ``None`` on ``priority`` or ``stop_if_true`` takes its default."""

    #: Rectangles, unqualified A1 ranges, or one A1 string.
    ranges: Union[List[Union[CellRect, str]], str]
    #: The rule's priority; zero or less is one past the highest priority already on the sheet.
    priority: int = 0
    #: ``True`` stops the evaluation of lower-priority rules on a cell once this rule matches; defaults to ``False``.
    stop_if_true: bool = False
    #: A GUID in braces, hex digits in either case, unique on the sheet; stored upper case. ``None``, the engine
    #: generates one. An id already used on the sheet is ``AlreadyExistsError``; an empty string, or anything that is
    #: not a GUID, is ``InvalidArgumentError``.
    id: Optional[str] = None


@dataclass(kw_only=True)
class _CfFormatRuleInput(_CfRuleInput):
    """A rule that applies a differential format, given by ``format`` or ``dxf_index``. Giving both is ``TypeError``;
    giving neither applies no formatting."""

    #: A format added to the workbook's differential formats with the rule, which applies it; an identical stored format
    #: is reused. A refused rule adds none.
    format: Optional[Union[DxfInput, Dxf]] = None
    #: The index into the workbook's differential formats of the format to apply; ``None`` applies no format.
    dxf_index: Optional[int] = None


@dataclass(kw_only=True)
class CfExpressionRuleInput(_CfFormatRuleInput):
    """``EXPRESSION``: formats a cell where ``formula1`` (leading ``=`` optional) is true."""

    #: The formula that decides whether the cell is formatted; a leading ``=`` is optional. An empty string is
    #: ``InvalidArgumentError``.
    formula1: str
    #: Discriminant: always the expression rule kind.
    type: CfRuleType = field(default=CfRuleType.EXPRESSION, init=False)


@dataclass(kw_only=True)
class CfCellIsRuleInput(_CfFormatRuleInput):
    """``CELL_IS``: compares the cell with ``formula1``, and ``formula2`` for ``BETWEEN`` / ``NOT_BETWEEN``."""

    #: How the cell is compared with ``formula1`` (and ``formula2`` for between and not-between).
    operator: ComparisonOperator
    #: The value or formula the cell is compared with; a leading ``=`` is optional. An empty string is
    #: ``InvalidArgumentError``.
    formula1: str
    #: The upper bound for the between and not-between operators; a leading ``=`` is optional. Omitted for other
    #: operators; an empty string is ``InvalidArgumentError``.
    formula2: Optional[str] = None
    #: Discriminant: always the cell-is rule kind.
    type: CfRuleType = field(default=CfRuleType.CELL_IS, init=False)


@dataclass(kw_only=True)
class CfColorScaleRuleInput(_CfRuleInput):
    """``COLOR_SCALE``: two or three thresholds with as many colours."""

    #: The colour-scale payload.
    color_scale: CfColorScaleInput
    #: Discriminant: always the colour-scale rule kind.
    type: CfRuleType = field(default=CfRuleType.COLOR_SCALE, init=False)


@dataclass(kw_only=True)
class CfDataBarRuleInput(_CfRuleInput):
    """``DATA_BAR``."""

    #: The data-bar payload.
    data_bar: CfDataBarInput
    #: Discriminant: always the data-bar rule kind.
    type: CfRuleType = field(default=CfRuleType.DATA_BAR, init=False)


@dataclass(kw_only=True)
class CfIconSetRuleInput(_CfRuleInput):
    """``ICON_SET``: the cell's bucket among the thresholds picks an icon of the set."""

    #: The icon-set payload.
    icon_set: CfIconSetInput
    #: Discriminant: always the icon-set rule kind.
    type: CfRuleType = field(default=CfRuleType.ICON_SET, init=False)


@dataclass(kw_only=True)
class CfTop10RuleInput(_CfFormatRuleInput):
    """``TOP10``: the top (or with ``bottom``, the bottom) ``rank`` values, or ``rank`` percent with ``percent``."""

    #: The number of values to select, or the percentage of values when ``percent`` is set.
    rank: Optional[int] = None
    #: ``True`` reads ``rank`` as a percentage of the values rather than a count; defaults to ``False``.
    percent: bool = False
    #: ``True`` selects the lowest values instead of the highest; defaults to ``False``.
    bottom: bool = False
    #: Discriminant: always the top/bottom rule kind.
    type: CfRuleType = field(default=CfRuleType.TOP10, init=False)


@dataclass(kw_only=True)
class CfAboveAverageRuleInput(_CfFormatRuleInput):
    """``ABOVE_AVERAGE``: values above (or with ``above_average=False``, below) the mean."""

    #: ``True`` matches values above the average, ``False`` values below it; omitted or ``None`` keeps the default,
    #: above.
    above_average: Optional[bool] = None
    #: ``True`` also matches values equal to the average; defaults to ``False``.
    equal_average: bool = False
    #: The number of standard deviations from the average a value must differ by; omitted compares with the average
    #: itself. Must be finite; writing NaN or infinity raises ``InvalidArgumentError``.
    std_dev: Optional[float] = None
    #: Discriminant: always the above-average rule kind.
    type: CfRuleType = field(default=CfRuleType.ABOVE_AVERAGE, init=False)


@dataclass(kw_only=True)
class CfTextRuleInput(_CfFormatRuleInput):
    """``CONTAINS_TEXT`` / ``NOT_CONTAINS_TEXT`` / ``BEGINS_WITH`` / ``ENDS_WITH``: a text test."""

    #: The text test: contains, not-contains, begins-with or ends-with.
    type: CfRuleType
    #: The text the cell is tested against. An empty string is a value, as Excel stores it: it is kept and read back
    #: as ``""``, and the rule matches every cell that is not an error.
    text: str
    #: The stored test formula Excel writes beside the rule; omitted or ``None`` derives it, an empty string is
    #: ``InvalidArgumentError``.
    formula1: Optional[str] = None


@dataclass(kw_only=True)
class CfTimePeriodRuleInput(_CfFormatRuleInput):
    """``TIME_PERIOD``: a date in ``time_period`` relative to today."""

    #: The date period, relative to today, that a cell's date must fall in.
    time_period: DatePeriod
    #: The stored test formula Excel writes beside the rule; omitted or ``None`` derives it.
    formula1: Optional[str] = None
    #: Discriminant: always the time-period rule kind.
    type: CfRuleType = field(default=CfRuleType.TIME_PERIOD, init=False)


@dataclass(kw_only=True)
class CfPlainRuleInput(_CfFormatRuleInput):
    """``CONTAINS_BLANKS`` / ``NOT_CONTAINS_BLANKS`` / ``CONTAINS_ERRORS`` / ``NOT_CONTAINS_ERRORS`` /
    ``DUPLICATE_VALUES`` / ``UNIQUE_VALUES``: a test with no operand.
    """

    #: The test: blanks, errors, duplicate values or unique values, or the negation of blanks or errors.
    type: CfRuleType
    #: The stored test formula; omitted or ``None`` derives it.
    formula1: Optional[str] = None


#: The argument of :meth:`Sheet.add_cf_rule`: one dataclass per rule type, each carrying the fields its kind uses.
ConditionalFormatInput = Union[
    CfExpressionRuleInput,
    CfCellIsRuleInput,
    CfColorScaleRuleInput,
    CfDataBarRuleInput,
    CfIconSetRuleInput,
    CfTop10RuleInput,
    CfAboveAverageRuleInput,
    CfTextRuleInput,
    CfTimePeriodRuleInput,
    CfPlainRuleInput,
]
