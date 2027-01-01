# xlsx2png

[![npm](https://img.shields.io/npm/v/xlsx2png)](https://www.npmjs.com/package/xlsx2png) [![CI](https://github.com/morimori00/xlsx2png/actions/workflows/ci.yml/badge.svg)](https://github.com/morimori00/xlsx2png/actions/workflows/ci.yml)

Render Excel (`.xlsx`) sheets to PNG or base64, in Node and in the browser. No LibreOffice, no headless browser, no uploads: the file never leaves your process. [日本語](https://github.com/morimori00/xlsx2png/blob/main/README.ja.md)

[Charts](#charts) · [Conditional formatting](#conditional-formatting) · [Tables](#tables) · [Shapes, groups and pictures](#shapes-groups-and-pictures) · [Cells](#cells) · [Japanese documents](#japanese-documents) · [Limits](#limits)

![A schedule drawn with conditional formats, rendered by xlsx2png](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/gantt.png)

## Install

```sh
npm install xlsx2png @napi-rs/canvas   # Node 21.2 or later
npm install xlsx2png                   # browser only: no dependencies
```

## Use

```js
import { readFile, writeFile } from 'node:fs/promises'
import { sheetNames, sheetToPng, sheetToBase64 } from 'xlsx2png'

const file = await readFile('book.xlsx')
console.log(await sheetNames(file)) // ['Summary', 'Data']
await writeFile('out.png', await sheetToPng(file, { sheet: 'Summary', scale: 2 }))

// Browser: pass the File from an <input> as it is
img.src = 'data:image/png;base64,' + await sheetToBase64(input.files[0])
```

| Function | Returns |
|---|---|
| `sheetNames(data)` | `Promise<string[]>` |
| `sheetToPng(data, options?)` | `Promise<Uint8Array>`, the PNG file |
| `sheetToBase64(data, options?)` | `Promise<string>`, without a `data:` prefix |

- `data`: `ArrayBuffer`, `Uint8Array` (so also `Buffer`) or `Blob` (so also `File`)
- `options.sheet`: sheet name or 0-based index, default `0`
- `options.scale`: pixel ratio, default `2`
- `options.headings`: `true` draws the column letters (A, B, C) and row numbers (1, 2, 3) around the cells, as in Excel's window; default `false`

Browsers need `OffscreenCanvas` and `DecompressionStream('deflate-raw')`.

## Gallery

Every picture below is the unedited output of xlsx2png for the workbook linked next to it (rendered on macOS with the Office fonts). Download one, open it in Excel and compare.

### Charts

Column, bar, line, area, pie, doughnut, scatter, bubble, radar and stock charts; stacked and 100% variants; waterfall, histogram, Pareto, funnel, treemap, sunburst, box and surface charts; pie of pie and bar of pie; 3-D charts; a second axis; data labels, data tables, legends, error bars, every type of trendline, date, logarithmic and multi-level axes, minor gridlines. [charts.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/charts.xlsx)

![Twelve kinds of charts](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/charts.png)

### Conditional formatting

Comparisons, duplicates, top/bottom, averages, text, dates, colour scales, data bars, icon sets and formulas. [conditional.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/conditional.xlsx)

![Conditional formats: highlights, colour scales, data bars, icon sets](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/conditional.png)

Formulas can look at other cells and other sheets. In this schedule the bars, the weekends and the holidays (listed on a second sheet) are all conditional formats. [gantt.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/gantt.xlsx)

![Gantt chart made with conditional formats](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/gantt.png)

### Tables

All 60 built-in table styles and custom ones, with header and total rows, banded rows and columns, and highlighted first and last columns. Pivot table styles, filter buttons and slicers. [tables.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/tables.xlsx)

![Six tables in different styles](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/tables.png)

### Shapes, groups and pictures

All preset and freeform shapes of Excel (rectangles, block arrows, flowchart symbols, stars, callouts, ...), lines, connectors, arrows and text boxes with their fills, gradients, outlines, dashes and shadows; SmartArt and form controls; groups, also nested, turned, flipped and scaled; PNG, JPEG and GIF pictures, also recoloured or transparent, and pictures in cells. Text in shapes breaks into lines where Excel breaks it, Japanese punctuation rules included, and keeps its bullets, numbering, indents, line and letter spacing and its size when shrunk to fit. [shapes.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/shapes.xlsx)

![Shapes, grouped shapes and pictures](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/shapes.png)

### Cells

Number and date formats, fonts, fills, borders (diagonal ones too), alignment, indents, text at any angle or stacked, several fonts in one cell, right-to-left sheets, sparklines, notes and comments, background pictures, merged cells, wrapping, shrink to fit, column widths and row heights, hidden rows and columns, gridlines, theme colours. [cells.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/cells.xlsx)

![Number formats, fonts, borders, fills and merged cells](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/cells.png)

### Japanese documents

Japanese fonts, era dates (令和), weekdays, kanji and full-width numerals (百二十三, 壱百, １２３), ▲ for negative numbers, and line breaking that keeps punctuation in place. [japanese.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/japanese.xlsx)

![Japanese quotation](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/japanese.png)

## Limits

- Not drawn: map charts, the data tables of 3-D charts, SmartArt without a stored drawing.
- Simplified: spreading out the lines of justified text with several fonts and stacked text with several fonts.
- The newer features were compared with Excel for Mac 16.94, not with Excel on Windows.
- Formulas are not recalculated. Cells show the result stored in the file, and are empty without one.
- Conditional formats know about 110 functions. `TODAY()` is the day you render.
- Chart types and conditions that cannot be handled are skipped with a `console.warn('xlsx2png: ...')`.
- A side of the image can be at most 16384 px; larger sheets throw, so lower `scale`.
- `.xls`, `.xlsb` and password-protected files are not supported.

## Fonts

Column widths, row heights and typefaces follow Excel on Windows. No fonts are bundled:

| Where | Fonts used |
|---|---|
| macOS + Node | The Windows fonts inside Office for Mac, loaded automatically if it is installed |
| Windows | Fonts of the system and Office |
| Linux, macOS without Office | Installed fonts, or a substitute |
| Browser | Fonts on the visitor's computer |

A minimal Linux container has no fonts at all, and text would be missing. Install some, for example:

```sh
apt-get install -y fonts-crosextra-carlito fonts-liberation fonts-noto-cjk
```

or load your own before rendering:

```js
import { GlobalFonts } from '@napi-rs/canvas'
GlobalFonts.loadFontsFromDir('/path/to/fonts')
```

Glyph smoothing (ClearType) is not imitated, so the result is not pixel-identical to a screenshot of Excel.

## License

[MIT](LICENSE)
