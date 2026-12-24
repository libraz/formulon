"""The package's integer enums, the ``PaperSize`` code set, and the helpers that wrap a raw C value in an enum.

Every enum the package exports lives here except ``ErrorCode``, which lives in ``_value_records`` beside its generated
display-name table. ``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

import enum
from enum import IntEnum, IntFlag
from typing import Optional

from ._c import _argument_message


class TableTotalsRowFunction(IntEnum):
    """The totals-row function of a table column, in ``ST_TotalsRowFunction`` order."""

    NONE = 0
    SUM = 1
    MIN = 2
    MAX = 3
    AVERAGE = 4
    COUNT = 5
    COUNT_NUMBERS = 6
    STD_DEV = 7
    VAR = 8
    CUSTOM = 9


class TableStyleElementType(IntEnum):
    """The region a :class:`TableStyleElement` formats, in ``ST_TableStyleType`` order."""

    WHOLE_TABLE = 0
    HEADER_ROW = 1
    TOTAL_ROW = 2
    FIRST_COLUMN = 3
    LAST_COLUMN = 4
    FIRST_ROW_STRIPE = 5
    SECOND_ROW_STRIPE = 6
    FIRST_COLUMN_STRIPE = 7
    SECOND_COLUMN_STRIPE = 8
    FIRST_HEADER_CELL = 9
    LAST_HEADER_CELL = 10
    FIRST_TOTAL_CELL = 11
    LAST_TOTAL_CELL = 12
    FIRST_SUBTOTAL_COLUMN = 13
    SECOND_SUBTOTAL_COLUMN = 14
    THIRD_SUBTOTAL_COLUMN = 15
    FIRST_SUBTOTAL_ROW = 16
    SECOND_SUBTOTAL_ROW = 17
    THIRD_SUBTOTAL_ROW = 18
    BLANK_ROW = 19
    FIRST_COLUMN_SUBHEADING = 20
    SECOND_COLUMN_SUBHEADING = 21
    THIRD_COLUMN_SUBHEADING = 22
    FIRST_ROW_SUBHEADING = 23
    SECOND_ROW_SUBHEADING = 24
    THIRD_ROW_SUBHEADING = 25
    PAGE_FIELD_LABELS = 26
    PAGE_FIELD_VALUES = 27


class PhoneticType(IntEnum):
    """Kana form a phonetic guide generates readings in (``<phoneticPr type>``).

    Zero is the state of an absent ``<phoneticPr>``, not the schema default.
    """

    HALFWIDTH_KATAKANA = 0
    FULLWIDTH_KATAKANA = 1
    HIRAGANA = 2
    NO_CONVERSION = 3


class PhoneticAlignment(IntEnum):
    """How a phonetic guide's kana is distributed over the characters it covers (``<phoneticPr alignment>``).

    Zero is the state of an absent ``<phoneticPr>``, not the schema default.
    """

    NO_CONTROL = 0
    LEFT = 1
    CENTER = 2
    DISTRIBUTED = 3


class PageOrder(IntEnum):
    """The order a worksheet's pages are numbered in (``ST_PageOrder``)."""

    DOWN_THEN_OVER = 0
    OVER_THEN_DOWN = 1


class PaperSize:
    """Named OOXML ``paperSize`` codes the engine knows.

    Not an enum: the code set is open, so ``PageSetup.paper_size`` stays an
    ``int`` and an unknown code reads back unchanged.
    """

    LETTER = 1
    LEGAL = 5
    A3 = 8
    A4 = 9
    A5 = 11
    B4 = 12
    B5 = 13
    A6 = 70


class ChartTickLabelPosition(IntEnum):
    """Where an axis draws its tick labels (``ST_TickLblPos``); ``NONE`` draws no labels.

    An axis without the element reads ``None``.
    """

    NEXT_TO = 0
    HIGH = 1
    LOW = 2
    NONE = 3


class ChartDomain(IntEnum):
    """What a chart's category axis carries: category labels or X values."""

    CATEGORY = 0
    XY = 1


class WidthPlatform(IntEnum):
    """The platform whose metrics a :class:`WidthModel` uses."""

    WIN = 0
    MAC = 1


class GeometryMode(IntEnum):
    """Which figure a geometry call uses for column widths and the default row height.

    ``DISPLAY`` is the screen figure of the workbook profile's host: Windows ``Range.Width`` at 96 DPI, or Mac Excel's
    whole-point layout. ``PRINT`` is the DPI-stable Windows figure pagination breaks on, on every host. A sheet that
    declares no default row height lays rows out at the Normal font's row height in ``DISPLAY`` and at 102/7 pt in
    ``PRINT``.
    """

    DISPLAY = 0
    PRINT = 1


class CollationStrength(IntEnum):
    """Text fold selected for a collation call.

    The strength selects the text fold only; type boundaries never depend on it.
    """

    #: The fold of ``=``, criteria, SEARCH and approximate lookup.
    COMPARE = 0
    #: The fold of SORT, UNIQUE, XLOOKUP, GROUPBY and pivots.
    DYNAMIC = 1
    #: The fold of MATCH 0 and VLOOKUP FALSE.
    CLASSIC_EXACT = 2


class DisplayStatus(IntEnum):
    """Outcome of a display-text rendering."""

    OK = 0
    OVERFLOW = 1
    INVALID_FORMAT = 2


class FilterKind(IntEnum):
    """Criterion of an AutoFilter column."""

    NONE = 0
    VALUES = 1
    CUSTOM = 2
    TOP10 = 3
    DYNAMIC = 4
    COLOR = 5
    ICON = 6


class ComparisonOperator(IntEnum):
    """Comparison of a ``CELL_IS`` conditional-format rule, a data-validation rule or an AutoFilter condition.

    The order is that of the ``ST_DataValidationOperator`` schema type. An
    AutoFilter condition takes only the six non-range members.
    """

    BETWEEN = 0
    NOT_BETWEEN = 1
    EQUAL = 2
    NOT_EQUAL = 3
    LESS_THAN = 4
    LESS_THAN_OR_EQUAL = 5
    GREATER_THAN = 6
    GREATER_THAN_OR_EQUAL = 7


class DynamicFilterType(IntEnum):
    """Dynamic AutoFilter type, in `ST_DynamicFilterType` schema order."""

    NULL = 0
    ABOVE_AVERAGE = 1
    BELOW_AVERAGE = 2
    TOMORROW = 3
    TODAY = 4
    YESTERDAY = 5
    NEXT_WEEK = 6
    THIS_WEEK = 7
    LAST_WEEK = 8
    NEXT_MONTH = 9
    THIS_MONTH = 10
    LAST_MONTH = 11
    NEXT_QUARTER = 12
    THIS_QUARTER = 13
    LAST_QUARTER = 14
    NEXT_YEAR = 15
    THIS_YEAR = 16
    LAST_YEAR = 17
    YEAR_TO_DATE = 18
    Q1 = 19
    Q2 = 20
    Q3 = 21
    Q4 = 22
    M1 = 23
    M2 = 24
    M3 = 25
    M4 = 26
    M5 = 27
    M6 = 28
    M7 = 29
    M8 = 30
    M9 = 31
    M10 = 32
    M11 = 33
    M12 = 34


class SortBy(IntEnum):
    """What a sort condition sorts by."""

    VALUE = 0
    CELL_COLOR = 1
    FONT_COLOR = 2
    ICON = 3


class SortMethod(IntEnum):
    """Sort method of an AutoFilter sort state."""

    NONE = 0
    PIN_YIN = 1
    STROKE = 2


class DateTimeGrouping(IntEnum):
    """Granularity of an AutoFilter date-group item."""

    YEAR = 0
    MONTH = 1
    DAY = 2
    HOUR = 3
    MINUTE = 4
    SECOND = 5


class ValidationErrorStyle(IntEnum):
    """Data-validation error style."""

    STOP = 0
    WARNING = 1
    INFORMATION = 2


class ValidationType(IntEnum):
    """What a data-validation rule checks."""

    NONE = 0
    WHOLE = 1
    DECIMAL = 2
    LIST = 3
    DATE = 4
    TIME = 5
    TEXT_LENGTH = 6
    CUSTOM = 7


class CfRuleType(IntEnum):
    """The kind of a conditional-format rule."""

    EXPRESSION = 0
    CELL_IS = 1
    COLOR_SCALE = 2
    DATA_BAR = 3
    ICON_SET = 4
    TOP10 = 5
    ABOVE_AVERAGE = 6
    CONTAINS_TEXT = 7
    NOT_CONTAINS_TEXT = 8
    BEGINS_WITH = 9
    ENDS_WITH = 10
    CONTAINS_BLANKS = 11
    NOT_CONTAINS_BLANKS = 12
    CONTAINS_ERRORS = 13
    NOT_CONTAINS_ERRORS = 14
    TIME_PERIOD = 15
    DUPLICATE_VALUES = 16
    UNIQUE_VALUES = 17


class DatePeriod(IntEnum):
    """The period of a ``TIME_PERIOD`` conditional-format rule, in ``ST_TimePeriod`` schema order."""

    TODAY = 0
    YESTERDAY = 1
    TOMORROW = 2
    LAST_7_DAYS = 3
    THIS_MONTH = 4
    LAST_MONTH = 5
    NEXT_MONTH = 6
    THIS_WEEK = 7
    LAST_WEEK = 8
    NEXT_WEEK = 9


class CfValueObjectType(IntEnum):
    """How a conditional-format threshold reads its value.

    ``AUTO_MIN`` / ``AUTO_MAX`` are data-bar types; a colour-scale threshold carrying one is
    ``InvalidArgumentError``.
    """

    NUMBER = 0
    PERCENT = 1
    PERCENTILE = 2
    MIN = 3
    MAX = 4
    FORMULA = 5
    AUTO_MIN = 6
    AUTO_MAX = 7


class IconSetName(IntEnum):
    """An icon set; the digit is the level count."""

    THREE_ARROWS = 0
    THREE_ARROWS_GRAY = 1
    THREE_FLAGS = 2
    THREE_TRAFFIC_LIGHTS_1 = 3
    THREE_TRAFFIC_LIGHTS_2 = 4
    THREE_SIGNS = 5
    THREE_SYMBOLS = 6
    THREE_SYMBOLS_2 = 7
    FOUR_ARROWS = 8
    FOUR_ARROWS_GRAY = 9
    FOUR_RED_TO_BLACK = 10
    FOUR_RATING = 11
    FOUR_TRAFFIC_LIGHTS = 12
    FIVE_ARROWS = 13
    FIVE_ARROWS_GRAY = 14
    FIVE_RATING = 15
    FIVE_QUARTERS = 16
    #: The three sets below exist only as x14 sets; ``NO_ICONS`` is only a level of a custom icon set (:class:`CfIcon`).
    THREE_STARS = 17
    THREE_TRIANGLES = 18
    FIVE_BOXES = 19
    NO_ICONS = 20


def enum_name(enum_type: "type[enum.Enum]", value: int) -> Optional[str]:
    """The member name ``value`` has in ``enum_type``, or ``None`` when no member has it.

    Example::

        enum_name(CfRuleType, 3)  # "DATA_BAR"
    """
    if not (isinstance(enum_type, type) and issubclass(enum_type, enum.Enum)):
        raise TypeError(_argument_message("enum_type", "must be an enum class"))
    try:
        return enum_type(value).name
    except ValueError:
        return None


class ColorContext(IntEnum):
    """Where a colour is used; decides what auto means."""

    FONT = 0
    FILL_FOREGROUND = 1
    FILL_BACKGROUND = 2
    BORDER = 3


class ImageFormat(IntEnum):
    """Raster format of an image."""

    UNKNOWN = 0
    PNG = 1
    JPEG = 2
    GIF = 3
    BMP = 4


class DrawingObjectKind(IntEnum):
    """What a drawing anchor holds."""

    PICTURE = 0
    SHAPE = 1
    CHART = 2
    GROUP = 3
    CONNECTOR = 4
    GRAPHIC_FRAME = 5
    OTHER = 6


class AnchorKind(IntEnum):
    """Anchor element type of a drawing object.

    ``DEFAULT`` is input only and asks for the operation's default: one-cell for a picture, two-cell for a
    chart, shape or slicer. A read never returns it.
    """

    DEFAULT = 0
    ONE_CELL = 1
    TWO_CELL = 2
    ABSOLUTE = 3


class AnchorEditAs(IntEnum):
    """How a drawing object follows row and column edits.

    ``DEFAULT`` is input only and asks for the anchor's own kind; a read reports the stored value.
    """

    DEFAULT = 0
    ONE_CELL = 1
    TWO_CELL = 2
    ABSOLUTE = 3


class SlicerSortOrder(IntEnum):
    """Item sort order of a table slicer."""

    ASCENDING = 0
    DESCENDING = 1


class SlicerCrossFilter(IntEnum):
    """How a table slicer shows items the other filters exclude."""

    SHOW_ITEMS_WITH_DATA_AT_TOP = 0
    SHOW_ITEMS_WITH_NO_DATA = 1
    NONE = 2


class SparklineType(IntEnum):
    """Sparkline group type."""

    LINE = 0
    COLUMN = 1
    STACKED = 2


class SparklineAxisType(IntEnum):
    """Sparkline axis scaling."""

    INDIVIDUAL = 0
    GROUP = 1
    CUSTOM = 2


class ColorResolution(IntEnum):
    """How a colour was resolved."""

    EXACT = 0
    DEFAULT_THEME = 1
    INDEX_OUT_OF_RANGE = 2
    THEME_UNPARSEABLE = 3
    AUTO_CONTEXT = 4


class ThemeSource(IntEnum):
    """Where the reported theme colours came from."""

    PART = 0
    DEFAULT = 1
    UNPARSEABLE = 2


class EffectiveStyleSource(IntEnum):
    """Which level supplied a cell's effective xf."""

    CELL = 0
    ROW = 1
    COLUMN = 2
    DEFAULT = 3


class CalcMode(IntEnum):
    """Workbook-level calc mode (``<calcPr calcMode>``).

    - ``AUTO`` (the default): a value read and a save first calculate the
      dirty cells.
    - ``MANUAL``: an entered formula is evaluated once, from the values its
      precedents hold; nothing else is calculated until :meth:`Workbook.recalc`.
    - ``AUTO_NO_TABLE``: as ``AUTO``, but the What-If data tables wait for
      :meth:`Workbook.recalc_data_tables`.

    A volatile function (``NOW()``, ``RAND()``) is evaluated again when a change
    or :meth:`Workbook.recalc` recalculates it, not on every read.
    """

    AUTO = 0
    MANUAL = 1
    AUTO_NO_TABLE = 2


class CompatibilityVersion(IntEnum):
    """Excel's Compatibility Version of a workbook.

    - ``VERSION_1``: LEN, MID, FIND, SEARCH and REPLACE count UTF-16 units.
    - ``VERSION_2``: those functions count code points (a supplementary-plane
      character is one position).
    - ``VERSION_3``: adds nested arrays, which Formulon does not implement.

    The ordinals are the values stored in the file, so they start at 1. Any
    other stored number is also accepted as a value, but
    :meth:`Workbook.set_compatibility_version` accepts only the three members.
    """

    VERSION_1 = 1
    VERSION_2 = 2
    VERSION_3 = 3

    @classmethod
    def _missing_(cls, value: object) -> Optional["CompatibilityVersion"]:
        # A stamp a later Excel writes (4 and up) reads back as a pseudo-member with that number.
        if not isinstance(value, int) or isinstance(value, bool) or value < 0:
            return None
        member = int.__new__(cls, value)
        member._name_ = f"VERSION_{value}"
        member._value_ = value
        return cls._value2member_map_.setdefault(value, member)


class RefMode(IntEnum):
    """Reference notation formulas are shown in (``<calcPr refMode>``)."""

    A1 = 0
    R1C1 = 1


class SheetViewMode(IntEnum):
    """The sheet's view: normal, page break preview or page layout."""

    NORMAL = 0
    PAGE_BREAK_PREVIEW = 1
    PAGE_LAYOUT = 2


class PageOrientation(IntEnum):
    """The printed page's orientation."""

    PORTRAIT = 0
    LANDSCAPE = 1


class SheetVisibility(IntEnum):
    """Sheet tab visibility, mirroring OOXML ``<sheet state>``.

    ``VERY_HIDDEN`` differs from ``HIDDEN`` in that Excel leaves such a
    sheet out of its "Unhide" dialog, which is how a workbook keeps a
    settings or lookup sheet out of a user's reach.
    """

    VISIBLE = 0
    HIDDEN = 1
    VERY_HIDDEN = 2


class SheetKind(IntEnum):
    """The type of a sheet: the part its workbook entry points at.

    Only a ``WORKSHEET`` has cells; any other kind keeps its tab, name and
    visibility and carries its part through a save.
    """

    WORKSHEET = 0
    CHARTSHEET = 1
    DIALOGSHEET = 2
    MACROSHEET = 3
    OTHER = 4


class LogLevel(IntEnum):
    """Minimum severity for the engine's structured log stream.

    ``OFF`` discards every record and is the default: an embedded library
    must not write to the host's stderr unless the host asks it to.
    """

    DEBUG = 0
    INFO = 1
    WARN = 2
    ERROR = 3
    OFF = 4


class LocaleDateOrder(IntEnum):
    """The order a locale reads the day, month and year of a date in."""

    MDY = 0
    YMD = 1
    DMY = 2


class FunctionAvailability(IntEnum):
    """How far a registered function is implemented."""

    IMPLEMENTED = 0
    IMPLEMENTED_UNVERIFIED = 1
    ENVIRONMENT_BOUND = 2
    UNAVAILABLE_STUB = 3


class ColorKind(IntEnum):
    """How an OOXML ``<color>`` states its value; ``NONE`` has no selector and is written as ``rgb``."""

    NONE = 0
    RGB = 1
    THEME = 2
    INDEXED = 3
    AUTO = 4


class HorizontalAlign(IntEnum):
    """OOXML ``<alignment horizontal>`` of a cell format."""

    GENERAL = 0
    LEFT = 1
    CENTER = 2
    RIGHT = 3
    FILL = 4
    JUSTIFY = 5
    CENTER_CONTINUOUS = 6
    DISTRIBUTED = 7


class VerticalAlign(IntEnum):
    """OOXML ``<alignment vertical>`` of a cell format; ``BOTTOM`` is the default."""

    TOP = 0
    CENTER = 1
    BOTTOM = 2
    JUSTIFY = 3
    DISTRIBUTED = 4


class ReadingOrder(IntEnum):
    """OOXML ``<alignment readingOrder>``: the text direction of a cell."""

    CONTEXT = 0
    LEFT_TO_RIGHT = 1
    RIGHT_TO_LEFT = 2


class UnderlineStyle(IntEnum):
    """OOXML ``<u>`` of a font."""

    NONE = 0
    SINGLE = 1
    DOUBLE = 2
    SINGLE_ACCOUNTING = 3
    DOUBLE_ACCOUNTING = 4


class FontVerticalAlign(IntEnum):
    """OOXML ``<vertAlign>`` of a font."""

    BASELINE = 0
    SUPERSCRIPT = 1
    SUBSCRIPT = 2


class FontScheme(IntEnum):
    """OOXML ``<scheme>`` of a font: its link to the theme fonts; ``NONE`` when absent."""

    NONE = 0
    MAJOR = 1
    MINOR = 2


class FontFamily(IntEnum):
    """OOXML ``<family>`` font-family class."""

    #: The absent value: a font stating it has no ``<family>`` element.
    NOT_APPLICABLE = 0
    ROMAN = 1
    SWISS = 2
    MODERN = 3
    SCRIPT = 4
    DECORATIVE = 5


class FillPattern(IntEnum):
    """OOXML ``<patternFill patternType>``."""

    NONE = 0
    SOLID = 1
    MEDIUM_GRAY = 2
    DARK_GRAY = 3
    LIGHT_GRAY = 4
    DARK_HORIZONTAL = 5
    DARK_VERTICAL = 6
    DARK_DOWN = 7
    DARK_UP = 8
    DARK_GRID = 9
    DARK_TRELLIS = 10
    LIGHT_HORIZONTAL = 11
    LIGHT_VERTICAL = 12
    LIGHT_DOWN = 13
    LIGHT_UP = 14
    LIGHT_GRID = 15
    LIGHT_TRELLIS = 16
    GRAY125 = 17
    GRAY0625 = 18


class GradientType(IntEnum):
    """OOXML ``<gradientFill type>``."""

    LINEAR = 0
    PATH = 1


class BorderStyle(IntEnum):
    """OOXML ``style`` of a border side."""

    NONE = 0
    THIN = 1
    MEDIUM = 2
    DASHED = 3
    DOTTED = 4
    THICK = 5
    DOUBLE = 6
    HAIR = 7
    MEDIUM_DASHED = 8
    DASH_DOT = 9
    MEDIUM_DASH_DOT = 10
    DASH_DOT_DOT = 11
    MEDIUM_DASH_DOT_DOT = 12
    SLANT_DASH_DOT = 13


class CfMatchKind(IntEnum):
    """Which kind of conditional-format rule a :class:`CfMatch` reports."""

    DIFFERENTIAL_FORMAT = 0
    COLOR_SCALE = 1
    DATA_BAR = 2
    ICON_SET = 3


class CfDataBarDirection(IntEnum):
    """The direction a data bar grows in."""

    CONTEXT = 0
    LEFT_TO_RIGHT = 1
    RIGHT_TO_LEFT = 2


class CfDataBarAxisPosition(IntEnum):
    """Where a data bar's axis sits."""

    AUTOMATIC = 0
    MIDDLE = 1
    NONE = 2


class ExternalLinkKind(IntEnum):
    """External-link kind carried by :attr:`ExternalLink.kind`."""

    UNKNOWN = 0
    EXTERNAL_BOOK = 1
    OLE = 2
    DDE = 3


class PivotAxis(IntEnum):
    """PivotTable axis for a field."""

    ROW = 0
    COLUMN = 1
    VALUE = 2
    PAGE = 3


class CellShift(IntEnum):
    """The direction :meth:`Sheet.insert_cells` / :meth:`Sheet.delete_cells` move the cells of the band."""

    DOWN = 0
    RIGHT = 1
    UP = 2
    LEFT = 3


class SpillCause(IntEnum):
    """What keeps a spill or a PivotTable report from being drawn, a :class:`Spill`'s ``cause``.

    ``OCCUPIED`` covers every obstruction other than a merge. A range running past the sheet edge is
    ``BEYOND_EDGE`` whatever lies inside the grid; otherwise the first obstruction in row-major order decides.
    """

    OCCUPIED = 0
    MERGED = 1
    BEYOND_EDGE = 2


class WorkbookFormat(IntEnum):
    """Container format selector for :meth:`Workbook.save`."""

    XLSX = 0
    XLSB = 1


class PivotAggregation(IntEnum):
    """Aggregation function for a value-axis field."""

    SUM = 0
    COUNT = 1
    AVERAGE = 2
    MAX = 3
    MIN = 4
    PRODUCT = 5
    COUNT_NUMBERS = 6
    STDDEV = 7
    STDDEVP = 8
    VAR = 9
    VARP = 10


class PivotShowValuesAs(IntEnum):
    """Show-values-as derivation applied to a data-field aggregate."""

    NORMAL = 0
    PERCENT_OF_ROW = 1
    PERCENT_OF_COLUMN = 2
    PERCENT_OF_TOTAL = 3
    RUNNING_TOTAL_IN_ROW = 4
    RUNNING_TOTAL_IN_COLUMN = 5
    INDEX = 6
    DIFFERENCE_FROM = 7
    PERCENT_DIFFERENCE_FROM = 8
    PERCENT_OF_PARENT_ROW = 9
    PERCENT_OF_PARENT_COLUMN = 10
    PERCENT_OF_PARENT = 11
    PERCENT_OF = 12
    PERCENT_OF_RUNNING_TOTAL = 13
    RANK_ASCENDING = 14
    RANK_DESCENDING = 15


class PivotFilterKind(IntEnum):
    """The type of a pivot label, value or date filter (:meth:`Pivot.add_filter`): every OOXML pivot filter type.

    The values are the C ABI's filter-type ordinals.
    """

    #: The top / bottom N filter (``count``, ``percent`` or ``sum`` by the operand).
    VALUE_TOP_COUNT = 0
    VALUE_GREATER_THAN = 1
    VALUE_BETWEEN = 2
    LABEL_CONTAINS = 3
    LABEL_BEGINS_WITH = 4
    #: Dates between two dates (``dateBetween``).
    DATE_BETWEEN = 5
    VALUE_EQUAL = 6
    VALUE_NOT_EQUAL = 7
    VALUE_GREATER_THAN_OR_EQUAL = 8
    VALUE_LESS_THAN = 9
    VALUE_LESS_THAN_OR_EQUAL = 10
    VALUE_NOT_BETWEEN = 11
    LABEL_EQUAL = 12
    LABEL_NOT_EQUAL = 13
    LABEL_NOT_BEGINS_WITH = 14
    LABEL_ENDS_WITH = 15
    LABEL_NOT_ENDS_WITH = 16
    LABEL_NOT_CONTAINS = 17
    LABEL_GREATER_THAN = 18
    LABEL_GREATER_THAN_OR_EQUAL = 19
    LABEL_LESS_THAN = 20
    LABEL_LESS_THAN_OR_EQUAL = 21
    LABEL_BETWEEN = 22
    LABEL_NOT_BETWEEN = 23
    VALUE_BOTTOM_COUNT = 24
    VALUE_TOP_PERCENT = 25
    VALUE_BOTTOM_PERCENT = 26
    VALUE_TOP_SUM = 27
    VALUE_BOTTOM_SUM = 28
    DATE_EQUAL = 29
    DATE_NOT_EQUAL = 30
    DATE_OLDER_THAN = 31
    DATE_OLDER_THAN_OR_EQUAL = 32
    DATE_NEWER_THAN = 33
    DATE_NEWER_THAN_OR_EQUAL = 34
    DATE_NOT_BETWEEN = 35
    TOMORROW = 36
    TODAY = 37
    YESTERDAY = 38
    NEXT_WEEK = 39
    THIS_WEEK = 40
    LAST_WEEK = 41
    NEXT_MONTH = 42
    THIS_MONTH = 43
    LAST_MONTH = 44
    NEXT_QUARTER = 45
    THIS_QUARTER = 46
    LAST_QUARTER = 47
    NEXT_YEAR = 48
    THIS_YEAR = 49
    LAST_YEAR = 50
    YEAR_TO_DATE = 51
    Q1 = 52
    Q2 = 53
    Q3 = 54
    Q4 = 55
    M1 = 56
    M2 = 57
    M3 = 58
    M4 = 59
    M5 = 60
    M6 = 61
    M7 = 62
    M8 = 63
    M9 = 64
    M10 = 65
    M11 = 66
    M12 = 67


class PivotDatePeriod(IntFlag):
    """Calendar periods of a pivot date group, combined into the ``periods``
    mask of :meth:`Pivot.set_field_date_group`."""

    SECONDS = 1
    MINUTES = 2
    HOURS = 4
    DAYS = 8
    MONTHS = 16
    QUARTERS = 32
    YEARS = 64


class PivotCalendar(IntEnum):
    """Calendar a pivot date group's years follow."""

    GREGORIAN = 0
    JAPANESE = 1


class PivotCellKind(IntEnum):
    """Discriminator for a projected PivotTable layout cell."""

    HEADER = 0
    ROW_LABEL = 1
    COLUMN_LABEL = 2
    DATA = 3
    ROW_SUBTOTAL = 4
    COLUMN_SUBTOTAL = 5
    GRAND_TOTAL = 6
    BLANK = 7


class PivotCellExpansion(IntEnum):
    """Expand / collapse button state of a PivotTable label cell."""

    EXPANDED = 0
    COLLAPSED = 1


class PivotReportLayout(IntEnum):
    """Pivot report layout setting (distinct from :class:`PivotLayout`)."""

    COMPACT = 0
    TABULAR = 1
    OUTLINE = 2


class PivotSortOrder(IntEnum):
    """Sibling item order of a pivot field.

    ``MANUAL`` keeps items in the order added with
    :meth:`Pivot.add_field_item` and takes no ``by_field`` key.
    """

    MANUAL = 0
    ASCENDING = 1
    DESCENDING = 2


class PivotShowAsBase(IntEnum):
    """Special values of ``PivotDataFieldInput.show_as_base_item``: the "(previous)" / "(next)" base items."""

    PREVIOUS = 1048828
    NEXT = 1048829


class BlanksAs(IntEnum):
    """How blank cells plot (a chart or a sparkline group); a chart without the element reads ``None``."""

    ZERO = 0
    GAP = 1
    SPAN = 2


class ChartPlotType(IntEnum):
    """Plot group kind."""

    BAR = 0
    BAR_3D = 1
    LINE = 2
    LINE_3D = 3
    AREA = 4
    AREA_3D = 5
    PIE = 6
    PIE_3D = 7
    DOUGHNUT = 8
    OF_PIE = 9
    SCATTER = 10
    BUBBLE = 11
    RADAR = 12
    STOCK = 13
    SURFACE = 14
    SURFACE_3D = 15
    #: An extended (``cx:``) chart; :attr:`ChartPlot.extended_layout` names its layout.
    EXTENDED = 16


class ChartExtendedLayout(IntEnum):
    """Layout of an extended chart's plot (``cx:series/@layoutId``)."""

    BOX_WHISKER = 0
    CLUSTERED_COLUMN = 1
    FUNNEL = 2
    PARETO_LINE = 3
    REGION_MAP = 4
    SUNBURST = 5
    TREEMAP = 6
    WATERFALL = 7


class ChartGrouping(IntEnum):
    """Series grouping of a bar, line or area plot."""

    CLUSTERED = 0
    STACKED = 1
    PERCENT_STACKED = 2
    STANDARD = 3


class ChartPointState(IntEnum):
    """State of a resolved data point."""

    VALUE = 0
    GAP = 1
    CONNECT = 2


class ChartAxisKind(IntEnum):
    """Axis element type."""

    CATEGORY = 0
    VALUE = 1
    DATE = 2
    SERIES = 3


class ChartAxisCrosses(IntEnum):
    """Where an axis crosses its partner; an axis without the element reads ``None``."""

    AUTO_ZERO = 0
    MIN = 1
    MAX = 2
    AT = 3


class ChartTitleKind(IntEnum):
    """What a chart or axis title holds; a chart or axis without a title reads ``None``."""

    TEXT = 1
    REF = 2
    AUTO = 3


class ChartSeriesDirection(IntEnum):
    """Direction series are split from a source range."""

    AUTO = 0
    COLUMNS = 1
    ROWS = 2


class ChartLegendPosition(IntEnum):
    """Legend placement; a chart without a legend reads ``None``."""

    RIGHT = 0
    BOTTOM = 1
    TOP_RIGHT = 2
    LEFT = 3
    TOP = 4


class ChartAxisPosition(IntEnum):
    """The side of the plot area an axis sits on."""

    BOTTOM = 0
    TOP = 1
    LEFT = 2
    RIGHT = 3


class ChartBarDirection(IntEnum):
    """Whether a bar-family plot draws vertical columns or horizontal bars."""

    COLUMN = 0
    BAR = 1


class ChartLineDash(IntEnum):
    """Outline dash style; ``OTHER`` is a custom dash or a token the record cannot hold."""

    SOLID = 0
    DASH = 1
    DOT = 2
    DASH_DOT = 3
    OTHER = 4
    SYS_DOT = 5
    SYS_DASH = 6
    LG_DASH = 7
    LG_DASH_DOT = 8
    LG_DASH_DOT_DOT = 9
    SYS_DASH_DOT = 10
    SYS_DASH_DOT_DOT = 11


class ChartLineEndType(IntEnum):
    """Decoration at one end of a line."""

    NONE = 0
    TRIANGLE = 1
    STEALTH = 2
    DIAMOND = 3
    OVAL = 4
    ARROW = 5


class ChartLineEndSize(IntEnum):
    """Width or length of a line end; ``MEDIUM`` is the default."""

    MEDIUM = 0
    SMALL = 1
    LARGE = 2


class ShapeTextVert(IntEnum):
    """Text direction of a shape; a shape that states none draws ``HORZ``."""

    HORZ = 0
    VERT = 1
    VERT270 = 2
    EA_VERT = 3
    WORD_ART_VERT = 4
    WORD_ART_VERT_RTL = 5
    MONGOLIAN_VERT = 6


class ShapeTextAnchor(IntEnum):
    """Vertical position of a shape's text in its frame; a shape that states none draws ``TOP``."""

    TOP = 0
    CENTER = 1
    BOTTOM = 2
    JUSTIFY = 3
    DISTRIBUTED = 4


class ShapeTextAlign(IntEnum):
    """Horizontal alignment of a shape's paragraphs; a paragraph that states none draws ``LEFT``."""

    LEFT = 0
    CENTER = 1
    RIGHT = 2
    JUSTIFY = 3
    DISTRIBUTED = 4
    JUSTIFY_LOW = 5
    THAI_DISTRIBUTED = 6


class ChartMarkerSymbol(IntEnum):
    """Series marker symbol; ``PICTURE`` is read-only and a patch carrying it is rejected."""

    NONE = 0
    AUTO = 1
    CIRCLE = 2
    SQUARE = 3
    DIAMOND = 4
    TRIANGLE = 5
    X = 6
    STAR = 7
    PLUS = 8
    DOT = 9
    DASH = 10
    PICTURE = 11


class ChartLabelPosition(IntEnum):
    """Data label placement."""

    BEST_FIT = 0
    CENTER = 1
    INSIDE_BASE = 2
    INSIDE_END = 3
    OUTSIDE_END = 4
    ABOVE = 5
    BELOW = 6
    LEFT = 7
    RIGHT = 8


class ChartRole(IntEnum):
    """A chart input: the six series roles, the chart title and an axis title.

    The six series roles also index the per-series inputs (:class:`ChartSeriesRanges`).
    """

    NAME = 0
    CATEGORIES = 1
    VALUES = 2
    X = 3
    Y = 4
    SIZE = 5
    TITLE = 6
    AXIS_TITLE = 7


class ChartSourceKind(IntEnum):
    """What a chart series input holds."""

    NONE = 0
    REF = 1
    LITERAL = 2


def _enum(cls, value: int):
    """Wrap ``value`` in ``cls``, keeping the raw integer for a member the binding does not know."""
    try:
        return cls(value)
    except ValueError:
        return value


def _enum_or_none(cls, value: int):
    """``None`` for the C ``-1`` "absent" member, else :func:`_enum`."""
    return None if value == -1 else _enum(cls, value)
