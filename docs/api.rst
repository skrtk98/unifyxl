API reference
=============

.. currentmodule:: unifyxl

Everything below is importable from the top-level ``unifyxl`` package.

Opening and creating workbooks
------------------------------

.. autofunction:: load_workbook

.. autofunction:: new_workbook

.. autofunction:: detect_format

Workbooks, worksheets and cells
-------------------------------

.. autoclass:: Workbook

.. autoclass:: Worksheet

.. autoclass:: Cell

Styles
------

.. autoclass:: CellStyle

.. autoclass:: Font

.. autoclass:: Fill

.. autoclass:: Border

.. autoclass:: Side

.. autoclass:: Alignment

Style names
~~~~~~~~~~~

Type aliases for the allowed style names.  They are :data:`typing.Literal`
types, so type checkers and editors check and complete the names; at runtime
the values are plain strings.

.. autodata:: FillPattern
   :no-value:

.. autodata:: BorderStyle
   :no-value:

.. autodata:: HorizontalAlignment
   :no-value:

.. autodata:: VerticalAlignment
   :no-value:

.. autodata:: UnderlineStyle
   :no-value:

.. autodata:: VertAlign
   :no-value:

Colors
------

.. autoclass:: Color

.. autodata:: ColorLike
   :no-value:

.. autodata:: THEME_COLOR_NAMES

.. autofunction:: normalize_color

Ranges and coordinates
----------------------

.. autoclass:: CellRange

.. autofunction:: column_letter

.. autofunction:: column_index

.. autofunction:: coordinate

.. autofunction:: parse_coordinate

Exceptions
----------

.. autoexception:: UnifyXLError
   :show-inheritance:

.. autoexception:: MergedCellError
   :show-inheritance:

.. autoexception:: FormatLimitError
   :show-inheritance:

.. autoexception:: UnsupportedFormatError
   :show-inheritance:

Format-specific classes
-----------------------

:func:`load_workbook` and :func:`new_workbook` return one of these.  They
implement :class:`Workbook` and :class:`Worksheet`; the xlsx classes also give
access to the wrapped openpyxl objects.

.. autoclass:: unifyxl._xlsx.XlsxWorkbook
   :members: openpyxl_workbook
   :no-index:

.. autoclass:: unifyxl._xlsx.XlsxWorksheet
   :members: openpyxl_worksheet
   :exclude-members: merged_ranges, get_column_width, get_row_height, set_column_width, set_row_height
   :no-index:

.. autoclass:: unifyxl._xls.XlsWorkbook
   :members: format
   :no-index:

.. autoclass:: unifyxl._xls.XlsWorksheet
   :members: workbook
   :exclude-members: merged_ranges, get_column_width, get_row_height, set_column_width, set_row_height
   :no-index:

Constants
---------

.. autodata:: unifyxl.styles.FILL_PATTERNS

.. autodata:: unifyxl.styles.BORDER_STYLES

.. autodata:: unifyxl.styles.HORIZONTAL_ALIGNMENTS

.. autodata:: unifyxl.styles.VERTICAL_ALIGNMENTS

.. autodata:: unifyxl.styles.UNDERLINE_STYLES

.. autodata:: unifyxl.styles.VERT_ALIGN_STYLES

.. autodata:: unifyxl.styles.DEFAULT_THEME_COLORS

.. autodata:: unifyxl.utils.MAX_ROW

.. autodata:: unifyxl.utils.MAX_COLUMN

.. autofunction:: unifyxl.styles.apply_tint
