/** Contents of an .xlsx file. A `File` is a `Blob`; a Node `Buffer` is a `Uint8Array`. */
export type XlsxData = ArrayBuffer | Uint8Array | Blob

export interface RenderOptions {
  /** Sheet name or 0-based index. Default: 0. */
  sheet?: string | number
  /** Pixel ratio. Default: 2. */
  scale?: number
  /** Draw the column letters and row numbers around the cells, as in Excel's window. Default: false. */
  headings?: boolean
}

/** Worksheet names in workbook order. */
export function sheetNames(data: XlsxData): Promise<string[]>

/** Renders one sheet to PNG bytes. */
export function sheetToPng(data: XlsxData, options?: RenderOptions): Promise<Uint8Array<ArrayBuffer>>

/** Renders one sheet to a base64 PNG, without a `data:` prefix. */
export function sheetToBase64(data: XlsxData, options?: RenderOptions): Promise<string>
