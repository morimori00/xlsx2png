import { readWorkbook } from './xlsx.js'
import { renderSheet } from './render.js'
import { allShapes, imageSize } from './drawing.js'
import { loadOfficeFonts } from './fonts.js'
import { metafileBudget, readMetafile } from './metafile.js'
import { recolor } from './recolor.js'

const MAX_PICTURE = 1e8 // decoded pixels
const MAX_RECOLORED = 5e7 // pixels of all pictures of a sheet; further ones keep their colours

/** Decodes the pictures of a sheet in place, and collects the fonts of its metafiles. Unknown formats and broken files are left out. */
async function loadPictures({ shapes, pictures, fonts }, decode, createCanvas) {
  const images = new Map(), budget = metafileBudget(), fills = new Set(pictures) // these need a bitmap
  const recolored = new Map()
  let left = MAX_RECOLORED
  for (const s of [...allShapes(shapes), ...pictures]) {
    const [w, h] = s.picture && imageSize(s.picture) || [0, 0]
    if (w * h > 0 && w * h <= MAX_PICTURE && !images.has(s.picture)) images.set(s.picture, await decode(s.picture).catch(() => null))
    if (s.picture && !images.has(s.picture) && !fills.has(s)) images.set(s.picture, readMetafile(s.picture, createCanvas, budget))
    s.image = images.get(s.picture)
    if (s.image?.play && fills.has(s)) s.image = null
    // ponytail: metafiles only take the transparency; their colours would have to change command by command
    if (s.image && !s.image.play && s.effects?.length) {
      if (!recolored.has(s.image)) recolored.set(s.image, new Map())
      const made = recolored.get(s.image), key = JSON.stringify(s.effects), size = s.image.width * s.image.height
      if (!made.has(key) && size <= left) { left -= size; made.set(key, recolor(s.image, s.effects, createCanvas)) }
      s.image = made.get(key) ?? s.image
    }
    for (const name of s.image?.fonts ?? []) fonts.add(name)
  }
}

async function canvasFactory(model) {
  if (typeof OffscreenCanvas !== 'undefined') {
    const create = (w, h) => new OffscreenCanvas(w, h)
    await loadPictures(model, bytes => createImageBitmap(new Blob([bytes])), create)
    return create
  }
  const peer = '@napi-rs/canvas' // a variable, so that browser bundlers do not try to resolve it
  let napi
  try {
    napi = await import(/* webpackIgnore: true */ /* @vite-ignore */ peer)
  } catch (cause) {
    throw new Error('No canvas available. In Node, run: npm install @napi-rs/canvas', { cause })
  }
  await loadPictures(model, bytes => napi.loadImage(bytes), napi.createCanvas)
  await loadOfficeFonts(napi.GlobalFonts, [...model.fonts])
  return napi.createCanvas
}

/**
 * Worksheet names in workbook order.
 * @param {ArrayBuffer | Uint8Array | Blob} data contents of an .xlsx file
 * @returns {Promise<string[]>}
 */
export async function sheetNames(data) {
  return (await readWorkbook(data)).names
}

/**
 * Renders one sheet to PNG bytes.
 * @param {ArrayBuffer | Uint8Array | Blob} data contents of an .xlsx file
 * @param {{ sheet?: string | number, scale?: number, headings?: boolean }} [options] sheet: name or 0-based index (default 0); scale: pixel ratio (default 2);
 *   headings: draw the column letters and row numbers of Excel's window (default false)
 * @returns {Promise<Uint8Array>}
 */
export async function sheetToPng(data, { sheet = 0, scale = 2, headings = false } = {}) {
  if (!Number.isFinite(scale) || scale <= 0) throw new Error('scale must be a number greater than 0')
  const model = await (await readWorkbook(data)).sheet(sheet)
  if (headings) model.fonts.add(model.plain.font.name)
  const canvas = renderSheet(model, await canvasFactory(model), scale, headings)
  const blob = await canvas.convertToBlob({ type: 'image/png' })
  return new Uint8Array(await blob.arrayBuffer())
}

/**
 * Renders one sheet to a base64 PNG, without a `data:` prefix. Same arguments as sheetToPng.
 * @param {ArrayBuffer | Uint8Array | Blob} data
 * @param {{ sheet?: string | number, scale?: number, headings?: boolean }} [options]
 * @returns {Promise<string>}
 */
export async function sheetToBase64(data, options) {
  const bytes = await sheetToPng(data, options)
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(binary)
}
