"""Exceptions raised by unifyxl."""

__all__ = ["FormatLimitError", "MergedCellError", "UnifyXLError", "UnsupportedFormatError"]


class UnifyXLError(Exception):
    """Base class for unifyxl errors."""


class MergedCellError(UnifyXLError):
    """Raised when writing a value into a non-anchor cell of a merged range."""


class FormatLimitError(UnifyXLError, ValueError):
    """Raised when data exceeds a limit of the file format (e.g. xls 65536 rows)."""


class UnsupportedFormatError(UnifyXLError, ValueError):
    """Raised when a file is neither xlsx nor xls."""
