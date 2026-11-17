# Excel chart fixtures

`column-chart.xml` is `xl/charts/chart1.xml` from a workbook that
Microsoft Excel 16.115 for Mac wrote, unmodified. The workbook holds a
clustered column chart over `Sheet1!A1:B5`: the series name is `B1`, the
categories `A2:A5`, and the values `B2:B5`. The part keeps Excel's
`c:` prefixes, markup-compatibility block, series and chart extension lists,
and print settings, so tests can check that structural edits change only the
series formula texts.

SHA-256 checksum:

```text
f3441b633ec17a3fdb8f7f9a12bbe41029608bee768d5e5188ae9e2fbf68213a  column-chart.xml
```
