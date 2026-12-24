# sheet-styled

Read and write Excel files, **with cell styles**. A fork of
[SheetJS Community Edition](https://git.sheetjs.com/sheetjs/sheetjs) 0.20.3 whose XLSX writer
also saves fills, fonts, borders, alignment and frozen panes.

```
npm install sheet-styled
```

```js
import * as XLSX from "sheet-styled";

const ws = XLSX.utils.aoa_to_sheet([["Student", "Fee"], ["Student 01", 2000]]);
ws["A1"].s = { font: { bold: true }, fill: { fgColor: { rgb: "FFEB9C" } } };
ws["!freeze"] = { ySplit: 1 };
```

## Why this fork

- **SheetJS CE** reads almost every spreadsheet format, but it does not write cell styles.
- **`xlsx-js-style`** writes styles, but it is built on SheetJS 0.18.5, which has two known
  vulnerabilities when reading files (CVE-2023-30533, fixed upstream in 0.19.3, and
  CVE-2024-22363, fixed in 0.20.2).
- **sheet-styled** is SheetJS CE 0.20.3 (both fixes included) plus style writing. Everything
  else is untouched: same API, same formats, including reading legacy `.xls`.

A workbook that uses no styles is written byte-for-byte as SheetJS CE 0.20.3 writes it, so
switching from `xlsx` does not change your existing output.

### Coming from `xlsx` or `xlsx-js-style`

Change the import, nothing else:

```diff
- import * as XLSX from "xlsx";            // or "xlsx-js-style"
+ import * as XLSX from "sheet-styled";
```

`cell.s` uses the same shape as `xlsx-js-style`. Check [Limitations](#limitations) for what is
not covered (theme colours and rich text, mainly).

> This fork is **not affiliated with, endorsed by, or sponsored by SheetJS LLC**. "SheetJS" is a
> trademark of SheetJS LLC. The original LICENSE (Apache-2.0) is kept unchanged. The original
> SheetJS README follows the sheet-styled sections.
>
> **Versions:** `1.0.0` = SheetJS CE 0.20.3 with no code changes (only the package name and metadata).
> `1.1.0` adds cell styles and frozen panes to the XLSX writer.

## Cell styles (sheet-styled)

```js
import * as XLSX from "sheet-styled";

const ws = XLSX.utils.aoa_to_sheet([
  ["Student", "Fee"],
  ["Student 01", 2000],
]);

// header: bold white text on blue, centered
ws["A1"].s = ws["B1"].s = {
  font: { bold: true, color: { rgb: "FFFFFF" } },
  fill: { fgColor: { rgb: "1F4E79" } },
  alignment: { horizontal: "center" },
};

// amber cell with a number format and a comment
ws["B2"].s = { fill: { fgColor: { rgb: "FFEB9C" } } };
ws["B2"].z = '"$"#,##0';
ws["B2"].c = [{ a: "Treasurer", t: "Paid $2000 of $5000" }];
ws["B2"].c.hidden = true; // show only on hover

// keep the first row and the first column in place while scrolling
ws["!freeze"] = { xSplit: 1, ySplit: 1 };

const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
XLSX.writeFile(wb, "styled.xlsx");
```

### `cell.s`

The shape follows [`xlsx-js-style`](https://github.com/gitbrent/xlsx-js-style). Every key is optional.

| Key | Properties |
|---|---|
| `font` | `bold`, `italic`, `underline` (`true`, or `"double"`), `strike`, `sz` (points, default 12), `name` (default Calibri), `color: { rgb }` |
| `fill` | `fgColor: { rgb }` is the background colour. `patternType` defaults to `"solid"`; other ECMA-376 pattern names are accepted, with `bgColor: { rgb }` as the second colour |
| `border` | `top`, `bottom`, `left`, `right`: `{ style, color?: { rgb } }`. Styles: `thin`, `medium`, `thick`, `dashed`, `dotted`, `double`, `hair` (plus `mediumDashed`, `dashDot`, `mediumDashDot`, `dashDotDot`, `mediumDashDotDot`, `slantDashDot`) |
| `alignment` | `horizontal` (`left`, `center`, `right`, ...), `vertical` (`top`, `center`, `bottom`), `wrapText`, `indent`, `textRotation` |
| `numFmt` | Number format string, e.g. `"0.00%"`. Same as setting `cell.z`; if both are set, `cell.z` wins |

Colours are RGB hex strings: `"C6EFCE"`, `"#C6EFCE"`, or 8-digit ARGB (`"FFC6EFCE"`).
Invalid values (unknown border style, malformed colour, ...) are ignored, never thrown.

Identical styles are deduplicated, so setting the same style on thousands of cells adds a
single record to `styles.xml`. A cell with a style and no value (`{ t: "z", s: {...} }`) is
written, which is how an empty cell gets a background or a border.

### `ws["!freeze"]`

`{ xSplit?: number, ySplit?: number }`: number of columns frozen on the left and rows frozen
at the top. `{ ySplit: 1 }` freezes the header row.

### Comments

Comments are unchanged from SheetJS CE and work together with styles and frozen panes:
`cell.c = [{ a: "Author", t: "Text" }]`. Set `cell.c.hidden = true` to show the comment only
when the pointer is over the cell; without it the comment box is always visible.

### Limitations

- **Write only, XLSX and XLSM only.** Other formats (`xlsb`, `xls`, `ods`, `csv`, `html`, ...)
  silently ignore `cell.s` and `!freeze`.
- Reading is unchanged from SheetJS CE: with `cellStyles: true`, `cell.s` holds the raw fill
  record (`{ patternType, fgColor, bgColor }`), not the object described above. That raw
  record is ignored when writing, so styles do not round-trip through read + write, and
  `!freeze` is not populated when reading.
- Not supported: theme/indexed colours, gradient fills, diagonal borders, rich text runs,
  cell protection, named cell styles, conditional formatting.
- A workbook that uses neither `cell.s` nor `!freeze` is written byte-for-byte as SheetJS CE
  0.20.3 writes it.

The style code lives in [`bits/47a_stywrite.js`](bits/47a_stywrite.js); upstream files only
call into it at lines marked `// sheet-styled:`. `golden/` holds sample workbooks (regenerate
with `node golden/make_golden.js`).

# [SheetJS](https://sheetjs.com)

The SheetJS Community Edition offers battle-tested open-source solutions for
extracting useful data from almost any complex spreadsheet and generating new
spreadsheets that will work with legacy and modern software alike.

[SheetJS Pro](https://sheetjs.com/pro) offers solutions beyond data processing:
Edit complex templates with ease; let out your inner Picasso with styling; make
custom sheets with images/graphs/PivotTables; evaluate formula expressions and
port calculations to web apps; automate common spreadsheet tasks, and much more!

## Documentation

- [API and Usage Documentation](https://docs.sheetjs.com)

- [Downloadable Scripts and Modules](https://cdn.sheetjs.com)

## Constellation

- <https://oss.sheetjs.com/notes/>: File Format Notes

- [`ssf`](packages/ssf): Format data using ECMA-376 spreadsheet format codes

- [`xlsx-cli`](packages/xlsx-cli): NodeJS command-line tool for processing files

- [`cfb`](https://git.sheetjs.com/SheetJS/js-cfb): Container (OLE/ZIP) file
processing library

- [`codepage`](https://git.sheetjs.com/SheetJS/js-codepage): Legacy text
encodings for XLS and other legacy spreadsheet formats

- [`dta`](packages/dta): Stata DTA file processor

- [`test_files`](https://github.com/sheetjs/test_files): Test files and various
plaintext baselines.

## License

Please consult the attached LICENSE file for details.  All rights not explicitly
granted by the Apache 2.0 License are reserved by the Original Author.

