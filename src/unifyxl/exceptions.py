"""Define errors for unsupported files and features, merged writes, and limits.

``ValueError``, ``TypeError``, ``KeyError``, and backend-specific errors may
also propagate from the public API when appropriate. ``FormatLimitError``
and ``UnsupportedFormatError`` are also subclasses of ``ValueError``.
"""

__all__ = [
    "FormatLimitError",
    "MergedCellError",
    "ShapeLossWarning",
    "UnifyXLError",
    "UnsupportedFeatureError",
    "UnsupportedFormatError",
]


class UnifyXLError(Exception):
    """Base exception for errors defined by unifyxl.

    Catch this class to handle ``MergedCellError``, ``FormatLimitError``,
    ``UnsupportedFeatureError``, and ``UnsupportedFormatError`` together. Ordinary validation and backend errors
    are not wrapped in this class.
    """


class MergedCellError(UnifyXLError):
    """A value was assigned to a non-anchor cell of a merged range.

    Only the top-left cell may hold a value. Assigning ``None`` to any other
    cell of the range raises this error too; use ``unmerge_cells`` before
    writing separate values.
    """


class FormatLimitError(UnifyXLError, ValueError):
    """Data exceeds a supported Excel format limit.

    Both formats reject assigned strings longer than 32,767 characters.
    Xls also rejects writes beyond 65,536 rows or 256 columns, and saving more
    than 4,000 distinct output cell formats. The style count is evaluated after
    palette mapping and other xls output normalization. Xls palette overflow
    uses nearest-color approximation with a warning rather than this error.

    This exception also inherits from ``ValueError``.
    """


class UnsupportedFormatError(UnifyXLError, ValueError):
    """The input signature is neither an xlsx ZIP nor an xls OLE2 container.

    Raised during format detection, regardless of the filename extension.
    A recognized signature does not guarantee a valid workbook; parsing failures
    are reported by the underlying backend. This exception also inherits from
    ``ValueError``.
    """


class UnsupportedFeatureError(UnifyXLError, NotImplementedError):
    """The workbook's format does not support the requested feature.

    Raised by ``Worksheet.shapes`` of xls workbooks, whose drawings cannot be
    read. This exception also inherits from ``NotImplementedError``.
    """


class ShapeLossWarning(UserWarning):
    """Shapes of the workbook are missing from the file or workbook written.

    Turn it into an error with
    ``warnings.simplefilter("error", unifyxl.ShapeLossWarning)`` to stop before
    anything is written.
    """
