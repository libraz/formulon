"""The records of a data-validation rule, the input that adds one, and the outcome of validating a value.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Optional, Union

from ._coordinates import CellRect
from ._enums import ComparisonOperator, ValidationErrorStyle, ValidationType, _enum


@dataclass(frozen=True)
class DataValidation:
    """A sheet ``<dataValidation>`` rule (getter result); a text the rule does not state is ``None``."""

    #: The rule's id: stable while the workbook is open, across structural edits; assigned again on load and not saved.
    #: A session handle valid only in its workbook, it is ignored on add.
    id: str
    #: The cell ranges the rule applies to.
    ranges: List[CellRect]
    #: The kind of value the rule allows.
    type: ValidationType
    #: The comparison the rule applies between the entered value and its formulas.
    operator: ComparisonOperator
    #: How an invalid entry is reported: stop, warning or information.
    error_style: ValidationErrorStyle
    #: A blank cell passes the rule.
    allow_blank: bool
    #: The prompt (``prompt_title`` and ``prompt_message``) shows when the cell is selected.
    show_input_message: bool
    #: The error alert (``error_title`` and ``error_message``) shows on an invalid entry.
    show_error_message: bool
    #: The in-cell dropdown arrow is shown (``list`` rules only).
    show_in_cell_dropdown: bool
    #: The first formula or value of the rule, leading ``=`` included; ``None`` when the rule states none.
    formula1: Optional[str]
    #: The second formula or value of the rule (the upper bound of a between rule), leading ``=`` included; ``None``
    #: when the rule states none.
    formula2: Optional[str]
    #: The title of the error alert; ``None`` when the rule has none.
    error_title: Optional[str]
    #: The text of the error alert; ``None`` when the rule has none.
    error_message: Optional[str]
    #: The title of the input prompt; ``None`` when the rule has none.
    prompt_title: Optional[str]
    #: The text of the input prompt; ``None`` when the rule has none.
    prompt_message: Optional[str]

    def __post_init__(self) -> None:
        object.__setattr__(self, "type", _enum(ValidationType, self.type))
        object.__setattr__(self, "operator", _enum(ComparisonOperator, self.operator))
        object.__setattr__(self, "error_style", _enum(ValidationErrorStyle, self.error_style))


@dataclass
class DataValidationInput:
    """Argument shape for :meth:`Sheet.add_validation`.

    Every field except ``type`` and ``ranges`` has a default; the texts default to empty. A field given
    as ``None`` takes its default. A read record's ``id``, a session handle valid only in its workbook, is ignored on add.
    """

    #: The kind of value the rule allows.
    type: ValidationType
    #: The cell ranges the rule applies to: rectangles, unqualified A1 ranges, or one A1 string; at least one is
    #: required.
    ranges: Union[List[Union[CellRect, str]], str]
    #: The comparison the rule applies between the entered value and its formulas; default is between.
    operator: ComparisonOperator = ComparisonOperator.BETWEEN
    #: How an invalid entry is reported; default is stop.
    error_style: ValidationErrorStyle = ValidationErrorStyle.STOP
    #: A blank cell passes the rule; default ``True``.
    allow_blank: bool = True
    #: Show the prompt when the cell is selected; default ``True``.
    show_input_message: bool = True
    #: Show the error alert on an invalid entry; default ``True``.
    show_error_message: bool = True
    #: Show the in-cell dropdown arrow (``list`` rules only); default ``True``.
    show_in_cell_dropdown: bool = True
    #: The first formula or value of the rule; the leading ``=`` is optional, ``None`` is none and ``""`` is refused.
    formula1: Optional[str] = None
    #: The second formula or value of the rule (the upper bound of a between rule); the leading ``=`` is optional,
    #: ``None`` is none and ``""`` is refused.
    formula2: Optional[str] = None
    #: The title of the error alert; an empty string is none.
    error_title: str = ""
    #: The text of the error alert; an empty string is none.
    error_message: str = ""
    #: The title of the input prompt; an empty string is none.
    prompt_title: str = ""
    #: The text of the input prompt; an empty string is none.
    prompt_message: str = ""


@dataclass(frozen=True)
class ValidationOutcome:
    """Result of :meth:`Sheet.validate_value`."""

    #: ``True`` when the value passes the rule, or when no rule covers the cell.
    valid: bool
    #: The id of the rule that was applied; ``None`` when no rule covers the cell.
    rule_id: Optional[str]
    #: The applied rule's error style; ``None`` when no rule covers the cell.
    error_style: Optional[ValidationErrorStyle]
