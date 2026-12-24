Results of Excel
================

These files hold formulas and the results that Microsoft Excel 16.118 for Mac
gave for them, with the region set to the United Kingdom. The tests in
`crates/sheetkit-core/tests` read them with `support/excel.rs` and compare the
results with SheetKit's. The test file of a family names the section, the
allowed difference between numbers, and the reasons for accepted differences.

Never edit a result by hand, also not to make a test pass. When a result is in
doubt, measure the formula again in Excel and replace the row. Only the last
columns, `known` and `kept`, describe SheetKit; they change when SheetKit does.


Format
------

A file is UTF-8 text with one row per line and a tab between columns. Empty
lines and lines that begin with `#` have no meaning. A line such as `[cases]`
begins a section. A section lists its workbook first and then its formulas. A
section that lists no workbook uses that of the section before it.

~~~~ text
[cases]
D	A1	1
D	A2	'text
D	A3	=1/0
o	2	1x1	SUM(D!A1:A2)	1
a	2	3x1	D!A1:A3*2	2 ; #VALUE! ; #DIV/0!
o	2	1x1	BESSELK(2,2)	0.25375976	known	0.2537597545660559
a	2	1x1	SUM(OFFSET(D!A1,D!J1:J2,0))	1	kept
~~~~

Rows of the workbook:

 -  `S`, sheet: the sheets in their order. Without these rows the workbook has
    the sheet D.
 -  `D`, cell, value: a cell of the sheet D, or of the sheet that stands before
    the cell, as in `Jan!A1`.
 -  `H`, sheet, row: a hidden row.
 -  `NM`, name, text, sheet: a defined name and what it refers to. The sheet is
    there only if the name belongs to one.
 -  `T`, name, range, columns, `totals`: a table with the names of its columns,
    separated by semicolons. `totals` is there only if the last row holds
    totals.

Rows of formulas, which are on the sheet C:

1.  The kind of formula: `o` for an ordinary one, `a` for an array formula. In
    rows with `t` the result is the text that FORMULATEXT gives for the formula.
2.  The row of the formula. If the column matters too, this is the cell.
3.  The rows and columns that the formula fills, as in `3x1`.
4.  The formula as a file stores it, without the equals sign.
5.  The result of Excel. For several cells, ` , ` separates columns and ` ; `
    separates rows.
6.  Nothing if SheetKit gives the same result. `known` if another result is
    accepted, which follows in column 7. `kept` if SheetKit does not calculate
    the formula and keeps the result that the file stored.

Values are written like this:

 -  Numbers have the digits that Excel writes to a file.
 -  Text begins with an apostrophe, and `EMPTY` is a result without characters.
 -  `TRUE`, `FALSE`, and error values such as `#N/A` stand for themselves.
 -  In a cell, a formula begins with an equals sign.
 -  In `reference_info.tsv`, a value that begins with `<c ` is the XML of the
    whole cell.

`spill.tsv` holds dynamic arrays, whose cells depend on the size of the result.
Its rows of the kind `d` are dynamic arrays that the file stores with one cell;
`-` is a cell that stays blank. The other sections compare whole sheets and have
these rows as well:

 -  `Y`, cell, range, formula, number: a dynamic array that the file stores with
    this range. The number, which can be missing, is its stored result.
 -  `L`, cell, range, formula: an array formula entered with Ctrl+Shift+Enter.
 -  `M`, sheet, range: a merged range.
 -  `E`, cell, value: a value that is written after the first calculation. `-`
    clears the cell.
 -  `P`, range: cells that are compared. All that have no `R` row are blank.
 -  `R`, cell, range, value: what Excel stores for a cell: the range of its
    dynamic array, or `-` when it has none, and its value.

`\u{9}` stands for the character with the hexadecimal code 9, a tab.
Backslashes, control characters, line breaks, invisible characters, and a space
at the end of a column are always written this way. There are no other escapes.

`text_order.tsv` has sections without formulas. The cells of such a section are
texts in the order in which Excel sorted them, except in `keys`, which holds
the texts to look for.

The rows for the array calculation are in `src/formula/value/measured.tsv`,
next to the unit test that needs them. They have the same format.
