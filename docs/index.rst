unifyxl
=======

unifyxl handles xlsx (via `openpyxl <https://openpyxl.readthedocs.io/>`_) and
xls (via `xlrd <https://xlrd.readthedocs.io/>`_ and
`xlwt <https://xlwt.readthedocs.io/>`_) through the same API.  Unlike pandas,
it reads and writes more than just values:

- Formatting: fonts, background colors (fills), borders, alignment, number formats
- Merged cells
- Column widths, row heights, freeze panes
- Theme colors (kept as theme references in xlsx)

Installation
------------

Install it from PyPI (Python 3.14 or later):

.. code-block:: sh

   uv add unifyxl
   # or
   pip install unifyxl

To try the latest development version, install from GitHub instead:
``uv add git+https://github.com/skrtk98/unifyxl``.

Quick start
-----------

.. code-block:: python

   import unifyxl
   from unifyxl import Border, Font

   # The format is detected from the file contents, not the extension.
   wb = unifyxl.load_workbook("input.xls")
   ws = wb.active

   cell = ws["B2"]
   print(cell.value, cell.bg_color, cell.font.bold, ws.merged_ranges)

   ws["A1"] = "Header"
   ws["A1"].font = Font(bold=True, color="FFFFFF")
   ws["A1"].bg_color = "4472C4"
   ws["A1"].border = Border.all("thin", "000000")
   ws.merge_cells("A1:D1")

   wb.save("output.xlsx")   # a different extension converts on save

Rows and columns are 1-based everywhere.  Style objects such as
:class:`~unifyxl.Font` are immutable; use ``replace()`` to derive a modified
copy and assign it back to the cell.

More documentation
------------------

- `README <https://github.com/skrtk98/unifyxl#readme>`_: overview and
  per-format limitations.
- `Wiki (Japanese) <https://github.com/skrtk98/unifyxl/wiki>`_: detailed
  usage guide.

.. toctree::
   :maxdepth: 2
   :caption: Reference

   api
