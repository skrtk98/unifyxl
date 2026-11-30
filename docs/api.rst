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

Style names are :class:`~enum.StrEnum` members whose values are the OOXML /
openpyxl names, so ``BorderStyle.THIN == "thin"``.  Style constructors also
accept the plain strings and convert them; values read from cells are always
members.  Type checkers accept only the members.

.. autoclass:: FillPattern
   :members:
   :undoc-members:

.. autoclass:: BorderStyle
   :members:
   :undoc-members:

.. autoclass:: HorizontalAlignment
   :members:
   :undoc-members:

.. autoclass:: VerticalAlignment
   :members:
   :undoc-members:

.. autoclass:: UnderlineStyle
   :members:
   :undoc-members:

.. autoclass:: VertAlign
   :members:
   :undoc-members:

Colors
------

.. autoclass:: Color

.. autoclass:: ThemeColor
   :members:
   :undoc-members:

.. autodata:: ColorLike
   :no-value:

.. autodata:: THEME_COLOR_NAMES

.. autofunction:: normalize_color

Shapes
------

Shapes of xlsx files are available from :attr:`Worksheet.shapes`.

.. autoclass:: Shape

.. autoclass:: TwoCellAnchor

.. autoclass:: OneCellAnchor

.. autoclass:: AbsoluteAnchor

.. autoclass:: AnchorPoint

.. autodata:: ShapeAnchor
   :no-value:

.. autoclass:: ShapeBounds

.. autoclass:: ShapeFill

.. autoclass:: ShapeLine

.. autoclass:: TextParagraph

.. autoclass:: TextRun

.. autoclass:: ShapeKind
   :members:
   :undoc-members:

.. autoclass:: FillKind
   :members:
   :undoc-members:

.. autoclass:: LineDash
   :members:
   :undoc-members:

.. autoclass:: Placement
   :members:
   :undoc-members:

.. autoclass:: TextAlignment
   :members:
   :undoc-members:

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

.. autoexception:: UnsupportedFeatureError
   :show-inheritance:

.. autoexception:: ShapeLossWarning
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

.. autodata:: unifyxl.styles.DEFAULT_THEME_COLORS

.. autodata:: unifyxl.utils.MAX_ROW

.. autodata:: unifyxl.utils.MAX_COLUMN

.. autofunction:: unifyxl.styles.apply_tint
