@sheetkit/node
==============

SheetKit bindings for Node.js to read and write Excel `.xlsx` files.
Requires Node.js 24 or later and is published as an ESM-only package.


Install
-------

Install the package with npm:

~~~~ bash
npm install @sheetkit/node
~~~~


Quick start
-----------

Create a workbook, write a cell value, and save it to disk:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const workbook = new Workbook();
workbook.setCellValue('Sheet1', 'A1', 'Hello');
await workbook.save('output.xlsx');
~~~~


Documentation
-------------

Read the guides, API reference, and source code at the links below:

 -  [Documentation]
 -  [1.0 migration guide]
 -  [1.1 migration guide]
 -  [1.3 migration guide]
 -  [Repository]

SheetKit is licensed under MIT or Apache-2.0.

[Documentation]: https://sheetkit.dev/
[1.0 migration guide]: https://sheetkit.dev/guide/migration-v1
[1.1 migration guide]: https://sheetkit.dev/guide/migration-v1-1
[1.3 migration guide]: https://sheetkit.dev/guide/migration-v1-3
[Repository]: https://github.com/Nebu1eto/sheetkit
