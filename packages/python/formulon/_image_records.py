"""The records of an image: its format and pixel size, its bytes, a drawing picture's transform, and a picture placed
in a cell.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, Union

from ._enums import ImageFormat


@dataclass(frozen=True)
class ImageInfo:
    """Format and pixel size of an image."""

    #: The image's file format.
    format: ImageFormat
    #: Image width in pixels.
    width_px: int
    #: Image height in pixels.
    height_px: int


@dataclass(frozen=True)
class ImageProperties(ImageInfo):
    """An image's :class:`ImageInfo` and a copy of its media bytes."""

    #: A copy of the image's media bytes.
    bytes: bytes


@dataclass(frozen=True)
class PictureProperties(ImageProperties):
    """A picture's :class:`ImageProperties` and its transform (:meth:`Picture.get_properties`)."""

    #: Clockwise rotation in degrees, as stored: 360 reads 360 and -90 reads -90.
    rotation_deg: float
    #: ``True`` when the picture is flipped horizontally.
    #: Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
    flip_h: bool
    #: ``True`` when the picture is flipped vertically.
    #: Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
    flip_v: bool


@dataclass(frozen=True)
class CellPicture(ImageProperties):
    """A picture placed in a cell (:meth:`Sheet.get_cell_picture`): the image file as stored (PNG or JPEG), its
    format and pixel size, and its alt text."""

    #: The picture's alt text; ``None`` when it has none.
    alt_text: Optional[str]


@dataclass
class CellPictureInput:
    """The picture :meth:`Sheet.set_cell_picture` places in a cell.

    A :class:`CellPicture` read back is accepted in its place; its ``format``, ``width_px`` and ``height_px`` are
    ignored, as they are read from ``bytes``.
    """

    #: The image file, PNG or JPEG; it is stored as given.
    bytes: Union[bytes, bytearray, memoryview]
    #: The picture's alt text, stored as given (spaces included); omitted, ``None`` and ``""`` all mean none
    #: (api-conventions §5 rule 30).
    alt_text: Optional[str] = None
