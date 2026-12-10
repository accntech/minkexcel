These synthetic workbooks were generated independently with ExcelJS 4.4.0.
Both contain a Customers sheet with a header, a blank row, a leading-zero TIN,
rich text, a cached formula, a boolean, an external hyperlink with displayed
text, and a date (2026-10-08 12:30 UTC). One uses the 1900 date system and the
other the 1904 date system. No real customer data is included.

The committed files let the package's tests run without installing ExcelJS.

`xlwt-1904.xls` was generated with xlwt 1.3.0. It exercises the BIFF8
1904 date system, Unicode worksheet names and shared strings, a string that
spans Continue records, compact numeric cells, and repeated strings.

`libreoffice-formulas.xls` was saved by LibreOffice Calc using the Excel 97
filter. It contains the Customers values from `exceljs-1900.xlsx`, plus a
sheet with formulas returning text, a Boolean, an error, and an empty string.
The workbook stream resides in the compound file's mini stream.
