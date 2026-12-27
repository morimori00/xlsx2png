# xlsx2png

[![npm](https://img.shields.io/npm/v/xlsx2png)](https://www.npmjs.com/package/xlsx2png) [![CI](https://github.com/morimori00/xlsx2png/actions/workflows/ci.yml/badge.svg)](https://github.com/morimori00/xlsx2png/actions/workflows/ci.yml)

Render Excel (`.xlsx`) sheets to PNG or base64, in Node and in the browser. No LibreOffice, no headless browser, no uploads: the file never leaves your process. [日本語](https://github.com/morimori00/xlsx2png/blob/main/README.ja.md)

![Charts rendered by xlsx2png](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/charts.png)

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

Browsers need `OffscreenCanvas` and `DecompressionStream('deflate-raw')`.

## What is drawn

- **Cells**: number and date formats (Japanese eras included), fonts, fills, theme colours, borders, merged cells, wrapping, column widths, row heights, hidden rows and columns, gridlines
- **Charts**: column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock, and combinations with a second axis
- **Conditional formatting**: values, formulas, text, dates, duplicates, top/bottom, averages, colour scales, data bars, icon sets
- **Shapes and pictures**: rectangles, rounded rectangles, ellipses, lines, arrows, text boxes, groups; PNG, JPEG and GIF

## Limits

- Not drawn: waterfall, treemap and the other chart types added in Excel 2016, surface charts, error bars, chart data tables, non-linear trendlines, EMF/WMF pictures, table styles, rotated cell text, shadows.
- Simplified: 3-D charts are flat, pie-of-pie is a plain pie, other shapes become their bounding rectangle, curved connectors are straight.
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
