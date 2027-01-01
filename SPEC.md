# xlsx2png spec

Render one worksheet of an `.xlsx` file to a PNG (bytes or base64). Plain ES modules, no build step.
Runs in browsers and Node >= 21.2. **No runtime dependencies**: unzip with
`DecompressionStream('deflate-raw')`, draw with Canvas 2D. In Node the canvas comes from the optional peer
`@napi-rs/canvas`, loaded with a dynamic import only when no browser canvas exists.
Keep it small: no classes, no plugin system, no options beyond those listed.

## Public API: `src/index.js`

```js
sheetNames(data)              // -> Promise<string[]>, workbook order
sheetToPng(data, options?)    // -> Promise<Uint8Array>, PNG bytes
sheetToBase64(data, options?) // -> Promise<string>, raw base64, no `data:` prefix
```

- Browsers draw on `OffscreenCanvas`; both it and `@napi-rs/canvas` encode through `convertToBlob`.
- `data`: `ArrayBuffer | Uint8Array (incl. Buffer, respect byteOffset) | Blob/File`
- `options.sheet`: name or 0-based index, default `0`. Unknown sheet throws an Error listing the names.
- `options.scale`: pixel ratio, default `2`. Must be a finite number > 0.
- `options.headings`: draw the column letters and row numbers, default `false`. `showRowColHeaders` of the file is not read.
- A canvas side over 16384 px or an area over 268435456 px throws a clear Error suggesting a smaller scale.

## `src/xlsx.js`

`readWorkbook(data)` -> `Promise<{ names: string[], sheet(nameOrIndex): Promise<Sheet> }>`

```js
Sheet = {
  cols: number[],      // width in CSS px per column, 0 = hidden. Length = used range
  rows: number[],      // height in CSS px per row, 0 = hidden. Length = used range
  autoRows: boolean[], // true if the file gives no explicit height (renderer may grow it for wrapped text)
  cells: { r, c, text, type, style, value? }[],  // 0-based; type: 'n' | 's' | 'b' | 'e'; text is already formatted
                       // value: the number, only for General cells, so the renderer can round it to the column
  merges: { r, c, r2, c2 }[],            // 0-based, inclusive
  blockers: { r, c }[],  // formulas giving "": they look empty but stop text overflow
  shapes: Shape[],     // back to front; see readDrawing
  fonts: Set<string>,  // every font name the sheet uses
  defaultCol: number,  // px width of columns past the used range, added when text runs past it
  showGrid: boolean,
  plain: style         // the default style of the workbook; its font is that of the headings
}
style = {
  font: { name, size /* pt */, bold, italic, underline, strike, color /* '#rrggbb' */ },
  fill: '#rrggbb' | null,
  border: { left, right, top, bottom, up?, down? },  // each { style, color } | null; style = the OOXML name; up, down: diagonals
  align: { h, v, wrap, indent, rotation?, shrink? } // OOXML names; h defaults to 'general', v to 'bottom'; rotation: textRotation, if not 0; shrink: true for shrinkToFit where it applies
}
```

- Used range = from A1 to the last cell with text, fill or border, extended by merges that touch it and by shapes. An empty
  sheet gives 1x1. Styled `<row>`/`<col>` defaults must not blow the range up to 16384 columns or 1M rows.
- ZIP: read the central directory; stored + deflate. Tolerate directory entries and data descriptors.
- Resolve parts through `_rels` (never assume `sheet1.xml`); accept absolute and relative targets, and
  namespace prefixes such as `<x:row>`. Decode XML entities, including numeric and `_x000D_`-style escapes.
- Shared strings (rich text joined, phonetic `<rPh>` runs skipped), inline strings, `str` formula results,
  booleans, errors, and cached formula values. Cells or rows without an `r` attribute follow the previous one.
- Colours: rgb, indexed (default palette + custom), theme + tint (theme index order lt1, dk1, lt2, dk2, ...).
- Column px: `trunc((256*w + trunc(128/d)) / 256 * d)`, d = digit width of the default font (Calibri 11 -> 7,
  Yu Gothic / MS PGothic 11 -> 8). Default column: 64 px for d = 7, 72 px for d = 8. Row px: pt * 96/72,
  default from `sheetFormatPr`, else 20 px.
- Not a ZIP -> a clear Error. A legacy `.xls` or password-protected file (CFB magic `D0CF11E0`) -> an Error
  that says so. Chartsheets are omitted from `names`.

## `src/format.js`

`formatValue(value: number | string, code: string, date1904 = false)` -> string

General (max 11 significant characters, as Excel shows it), 0/#/? digits, thousands and scaling commas, percent,
scientific, simple fractions, quoted/escaped literals, `_x` and `*x`, `[Red]`-type tags ignored, `[$¥-411]`
currency, up to 4 sections, `@`, dates and times (incl. `m` as minutes, AM/PM, `[h]`, fractional seconds, Japanese
`ggge` eras and `aaa` weekdays), the 1900 leap-year bug and 1904 mode. `builtinFormats` maps numFmtId -> code,
including the Japanese ids 27-36 and 50-58. An unsupported code falls back to General, never throws.

## `src/render.js`

`renderSheet(sheet: Sheet, createCanvas: (w, h) => canvas, scale, headings = false)` -> canvas

- White background, then fills, gridlines (`#d4d4d4`, only where `showGrid` and the cell has no fill), text, borders.
- `general` alignment: numbers right, booleans/errors centre, text left. Vertical top/center/bottom.
- Unwrapped text overflows into empty neighbours as in Excel and is clipped by non-empty ones; numbers that do
  not fit are rounded (General), squeezed a little (substitute fonts are often wider), then become `###`. Wrapped text breaks on spaces, between CJK characters and on `\n`; auto-height rows grow.
- `shrink`: a single line too wide for its cell or merge gets a smaller font instead of overflowing or `###`. General numbers are
  still rounded. Ignored for wrapped or turned text, and for the alignments fill, justify, distributed and centerContinuous.
- Text turned by 90 degrees (`textRotation` 90, 180) or stacked (255) stays in its cell; its auto-height rows grow. Other angles are drawn level.
- Merges are drawn as one box, with the border taken from the outer cells.
- Borders: hair/thin 1px, medium 2px, thick 3px, double, dashed and dotted variants. Diagonal ones cross the whole merge.
- Append sensible CJK-capable fallbacks to the font family; quote and escape the font name.

- Shapes are drawn last: rect, roundRect, ellipse, the other preset shapes, straight lines with triangle arrowheads, and their text (runs,
  wrapping, insets, alignment). Freeform ones become their bounding box, bent connectors a straight line. Colours
  and line widths fall back to the shape style and the theme. Members of a group are placed as fractions of its box.

- Pictures (PNG, JPEG, GIF; cropped and flipped as stored) are drawn like shapes. Over 100 Mpx, broken or in another
  format: left out.

- `headings` adds the strips of `src/headings.js` outside of the cells: as high as a line of the default font, and as wide as the
  highest row number, at least three digits. Row numbers are at the right of a right-to-left sheet. The image grows by their
  size, the letters and numbers of hidden rows and columns are skipped, and nothing of the sheet is drawn over them.

## `src/formula.js`, `src/conditional.js`

- `compile(text, base)` -> function; `evaluate(f, book, sheet, r, c)` -> value or `CellError`. Only for conditional
  formats: cells give their stored values, nothing is recalculated. An unsupported formula throws an Error.
- `readRules` reads the 2007 rules and the 2010 ones in `<extLst>`; `applyRules` works them into the cells: the first
  rule to set a property wins, `stopIfTrue` is respected. Work is limited by a budget of cells looked at.
- What is skipped is reported once per sheet with `console.warn('xlsx2png: ...')`.

## `src/drawing.js`, `src/chart.js`

- `readDrawing(root, theme)` -> shapes, pictures, groups (`kids`, each with `box` fractions) and chart frames.
- `outline(kind, adjust, w, h)` in `src/outline.js` -> `{ box, paths }` of a preset shape, or null. It calculates the guides of
  `src/presets.js`, the data of `presetShapeDefinitions.xml` (ECMA-376 Part 1) in a compact form. Rectangles, rounded
  rectangles and ellipses are drawn directly.
- `readChart(root, theme, lookup, warn)` -> model, `drawChart(ctx, model, w, h)`. Cached values are used; without a cache
  `lookup` reads the cells. Elements left out mean "off" in files of Excel 2007 and "on" in later ones.
- Axis limits follow Excel's rules: from zero unless the data spans less than 1/6 of its maximum, 5% headroom, steps
  of 1, 2 or 5. Minor gridlines of a value axis come every `minorUnit`, or every fifth of the major unit.

- `layoutText` breaks the text of shapes and charts. Its rules (`UNITS` in `src/text.js`, hanging `、。，．,.`, line
  heights in `src/fonts.js`) come from measurements in Excel for Mac 16.94, read with AppleScript.

## `src/table.js`

- `builtinStyle(name, color)` builds one of the 60 styles that files only name; `customStyles` reads those in `styles.xml`.
- `paintTable` merges the elements for every cell. The formatting of a cell itself wins where it differs from the
  default font, fill or border. Hidden rows do not count as stripes.

Helpers: `src/xml.js` (parser), `src/color.js` (theme colours), `src/text.js` (CSS font, line breaking).

## `src/fonts.js`

Target look: Excel on Windows 11. Fonts are never bundled (licence).

- `resolveFont(name)`: localized -> English family, and Light/Medium/... suffix -> weight.
- `digitWidth(font)`, `lineHeight(font)`: Windows metrics at 96 dpi, independent of the fonts installed.
- `loadOfficeFonts(GlobalFonts, names)`: Node on macOS only; loads the fonts inside Office for Mac, including
  the inner faces of `.ttc` files, each registered under `weightName(family, weight)`.

## Out of scope for 0.1

Surface and chartex charts, error bars, EMF/WMF pictures, shadows, pivot table styles, filter buttons, cell text at other angles than 90 degrees, pattern/gradient fills (use the solid colour), `.xls`.

## Working rules

- Edit only the files your task names. Do not change this contract; if it is wrong, say so in the completion report.
- Do not add packages. Smallest implementation that meets the spec; no speculative abstractions or config.
- Tests use `node:test` + `node:assert` only. `test/fixture.xlsx` is the shared acceptance file; do not regenerate it.
- Files read are untrusted input: bad data ends in an Error or a sane default, never an endless loop, and never
  unbounded memory use (cap decompressed parts at 256 MiB).
- `git push` only as the Gas Town workflow requires (origin is a local bare repo). Send nothing to outside services.
