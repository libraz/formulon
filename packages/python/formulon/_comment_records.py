"""The records of cell notes, threaded comments, their mentions, and the workbook's person list they cite.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

import datetime
from dataclasses import dataclass, field
from typing import List, Optional, Sequence, Union

from ._coordinates import CellAddress


@dataclass
class CommentInput:
    """The note :meth:`Sheet.set_comment` writes.

    A :class:`Comment` read back is accepted in its place.
    """

    #: The comment's text.
    text: str
    #: The comment's author; omitted, ``None`` or an empty string means none. An empty ``text`` writes a note with no
    #: text (api-conventions §5 rule 30); ``Sheet.set_comment(..., None)`` removes the note.
    author: Optional[str] = None


@dataclass(frozen=True)
class Comment:
    """A cell comment; an omitted ``author`` means none."""

    #: The comment's text.
    text: str
    #: The comment's author; ``None`` when none.
    author: Optional[str] = field(default=None, kw_only=True)


@dataclass(frozen=True)
class SheetComment:
    """One enumerated sheet comment, including its anchor cell."""

    #: The cell the comment is anchored to.
    cell: CellAddress
    #: The comment's author; ``None`` when none.
    author: Optional[str]
    #: The comment's text.
    text: str


@dataclass(frozen=True)
class Mention:
    """One ``@person`` mention covering the half-open span ``[start, end)`` of the text, in code points."""

    #: The id of the mentioned person.
    person_id: str
    #: The mention's own id, a brace-wrapped GUID.
    mention_id: str
    #: The start of the mentioned span in the comment text, as a code point offset (inclusive).
    start: int
    #: The end of the mentioned span in the comment text, as a code point offset (exclusive).
    end: int


@dataclass
class MentionInput:
    """A mention of a new or updated threaded comment. A :class:`Mention` read back is accepted in its
    place.
    """

    #: The id of the mentioned person.
    person_id: str
    #: The start of the mentioned span in the comment text, as a code point offset (inclusive).
    start: int
    #: The end of the mentioned span in the comment text, as a code point offset (exclusive); it must not be less than
    #: ``start``.
    end: int
    #: The mention's own id, a brace-wrapped GUID; omitted, one is generated, and an empty string is rejected.
    mention_id: Optional[str] = None


@dataclass(frozen=True)
class ThreadedComment:
    """A threaded comment: a thread opener, or a reply to the thread ``parent_id`` names."""

    #: The comment's id, a brace-wrapped GUID stored in upper case.
    id: str
    #: The cell the thread is anchored to.
    cell: CellAddress
    #: The id of the person who wrote the comment.
    person_id: str
    #: The creation time as a naive UTC ``datetime``, in whole seconds; ``None`` when the comment states none.
    created: Optional[datetime.datetime]
    #: The comment's text.
    text: str
    #: The id of the thread's opening comment this comment replies to; ``None`` for an opening comment.
    parent_id: Optional[str]
    #: ``True`` when the thread is resolved; meaningful on an opening comment only.
    done: bool
    #: The people mentioned in the text.
    mentions: List[Mention]


@dataclass
class ThreadedCommentInput:
    """A threaded comment :meth:`Sheet.add_threaded_comment` adds.

    A reply takes the anchor of the thread it answers.
    """

    #: The id of the person who wrote the comment.
    person_id: str
    #: The comment's text.
    text: str
    #: The comment's id, a brace-wrapped GUID; omitted, one is generated, and an empty string is rejected.
    id: Optional[str] = None
    #: The cell a new thread is anchored to, a ``CellAddress`` or an A1 cell; omitted is A1. Ignored on a reply.
    cell: Union[CellAddress, str, None] = None
    #: The creation time, in UTC: a naive ``datetime`` is read as UTC, an aware one is converted to UTC and a ``date``
    #: is midnight UTC; fractions of a second are dropped. Stored as ``YYYY-MM-DDTHH:MM:SS.00`` without a zone
    #: designator. Omitted is the current UTC time, or, with the clock pinned by :meth:`Workbook.set_pinned_now`, the
    #: pinned time written as-is (the pin is a local wall clock and is not converted).
    created: Optional[Union[datetime.datetime, datetime.date]] = None
    #: The id of the thread's opening comment to reply to; omitted or ``None`` opens a new thread, and an empty string
    #: is rejected.
    parent_id: Optional[str] = None
    #: ``True`` marks a new thread as resolved; omitted or ``None`` is ``False``. Ignored on a reply.
    done: bool = False
    #: The people mentioned in the text; omitted or ``None`` is none.
    mentions: Sequence[Union[MentionInput, Mention]] = ()


@dataclass(frozen=True)
class Person:
    """One entry of the workbook's person list."""

    #: The person's id.
    id: str
    #: The person's display name.
    display_name: str
    #: The user id; ``None`` when the person has none.
    user_id: Optional[str] = None
    #: The identity provider id; ``None`` when the person has none.
    provider_id: Optional[str] = None


@dataclass
class PersonInput:
    """A person :meth:`Workbook.add_person` appends. A :class:`Person` read back is accepted in its
    place.
    """

    #: The person's display name.
    display_name: str
    #: The id; omitted generates a brace-wrapped GUID, and an empty string is rejected.
    id: Optional[str] = None
    #: The user id; omitted, ``None`` or an empty string means none.
    user_id: Optional[str] = None
    #: The identity provider id; omitted or ``None`` means none, and an empty string is rejected.
    provider_id: Optional[str] = None
