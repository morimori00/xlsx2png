# sheetshot spec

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

- `data`: `ArrayBuffer | Uint8Array (incl. Buffer, respect byteOffset) | Blob/File`
- `options.sheet`: name or 0-based index, default `0`. Unknown sheet throws an Error listing the names.
- `options.scale`: pixel ratio, default `2`. Must be a finite number > 0.
- A canvas side over 16384 px or an area over 268435456 px throws a clear Error suggesting a smaller scale.

## `src/xlsx.js`

`readWorkbook(data)` -> `Promise<{ names: string[], sheet(nameOrIndex): Promise<Sheet> }>`

```js
Sheet = {
  cols: number[],      // width in CSS px per column, 0 = hidden. Length = used range
  rows: number[],      // height in CSS px per row, 0 = hidden. Length = used range
  autoRows: boolean[], // true if the file gives no explicit height (renderer may grow it for wrapped text)
  cells: { r, c, text, type, style }[],  // 0-based; type: 'n' | 's' | 'b' | 'e'; text is already formatted
  merges: { r, c, r2, c2 }[],            // 0-based, inclusive
  showGrid: boolean
}
style = {
  font: { name, size /* pt */, bold, italic, underline, strike, color /* '#rrggbb' */ },
  fill: '#rrggbb' | null,
  border: { left, right, top, bottom },  // each { style, color } | null; style = the OOXML name
  align: { h, v, wrap, indent }          // OOXML names; h defaults to 'general', v to 'bottom'
}
```

- Used range = from A1 to the last cell with text, fill or border, extended by merges that touch it. An empty
  sheet gives 1x1. Styled `<row>`/`<col>` defaults must not blow the range up to 16384 columns or 1M rows.
- ZIP: read the central directory; stored + deflate. Tolerate directory entries and data descriptors.
- Resolve parts through `_rels` (never assume `sheet1.xml`); accept absolute and relative targets, and
  namespace prefixes such as `<x:row>`. Decode XML entities, including numeric and `_x000D_`-style escapes.
- Shared strings (rich text joined, phonetic `<rPh>` runs skipped), inline strings, `str` formula results,
  booleans, errors, and cached formula values. Cells or rows without an `r` attribute follow the previous one.
- Colours: rgb, indexed (default palette + custom), theme + tint (theme index order lt1, dk1, lt2, dk2, ...).
- Column px: `trunc((256*w + trunc(128/7)) / 256 * 7)`; default width 8.43 chars -> 64 px. Row px: pt * 96/72,
  default from `sheetFormatPr`, else 20 px.
- Not a ZIP -> a clear Error. A legacy `.xls` or password-protected file (CFB magic `D0CF11E0`) -> an Error
  that says so. Chartsheets are omitted from `names`.

## `src/format.js`

`formatValue(value: number, code: string, date1904 = false)` -> string

General (max 11 significant characters, as Excel shows it), 0/#/? digits, thousands and scaling commas, percent,
scientific, simple fractions, quoted/escaped literals, `_x` and `*x`, `[Red]`-type tags ignored, `[$¥-411]`
currency, up to 4 sections, `@`, dates and times (incl. `m` as minutes, AM/PM, `[h]`, fractional seconds, Japanese
`ggge` eras and `aaa` weekdays), the 1900 leap-year bug and 1904 mode. `builtinFormats` maps numFmtId -> code,
including the Japanese ids 27-36 and 50-58. An unsupported code falls back to General, never throws.

## `src/render.js`

`renderSheet(sheet: Sheet, createCanvas: (w, h) => canvas, scale)` -> canvas

- White background, then fills, gridlines (`#d4d4d4`, only where `showGrid` and the cell has no fill), text, borders.
- `general` alignment: numbers right, booleans/errors centre, text left. Vertical top/center/bottom.
- Unwrapped text overflows into empty neighbours as in Excel and is clipped by non-empty ones; numbers that do
  not fit become `###`. Wrapped text breaks on spaces, between CJK characters and on `\n`; auto-height rows grow.
- Merges are drawn as one box, with the border taken from the outer cells.
- Borders: hair/thin 1px, medium 2px, thick 3px, double, dashed and dotted variants.
- Append sensible CJK-capable fallbacks to the font family; quote and escape the font name.

## Out of scope for 0.1

Charts, images, shapes, conditional formatting, rotated text, pattern/gradient fills (use the solid colour), `.xls`.

## Working rules

- Edit only the files your task names. Do not change this contract; if it is wrong, say so in the completion report.
- Do not add packages. Smallest implementation that meets the spec; no speculative abstractions or config.
- Tests use `node:test` + `node:assert` only. `test/fixture.xlsx` is the shared acceptance file; do not regenerate it.
- Files read are untrusted input: bad data ends in an Error or a sane default, never an endless loop, and never
  unbounded memory use (cap decompressed parts at 256 MiB).
- `git push` only as the Gas Town workflow requires (origin is a local bare repo). Send nothing to outside services.
