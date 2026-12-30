// Pictures in cells ("Place in Cell", IMAGE()): rich values behind an error value, [MS-XLSX] 2.3.10, xl/richData.
import { kid, kids, number, parseXml } from './xml.js'

/**
 * Finds the pictures among the values that cells name with their `vm` attribute: number -> { path, sizing, width, height }.
 * `sizing` as in IMAGE(): 0 fits into the cell, 1 fills it, 2 has its own size, 3 the given one in px.
 */
export async function readCellPictures(parts, { read, relations }) {
  const find = type => parts.find(p => p.type === type)?.path, root = async type => { const xml = find(type) && await read(find(type)); return xml ? parseXml(xml) : null }
  const [metadata, values, structures, local, web] = await Promise.all(['sheetMetadata', 'rdRichValue', 'rdRichValueStructure', 'richValueRel', 'rdRichValueWebImage'].map(root))
  const type = kids(kid(metadata, 'metadataTypes'), 'metadataType').findIndex(t => t.attrs.name === 'XLRICHVALUE') + 1
  const blocks = kids(metadata?.kids.find(k => k.name === 'futureMetadata' && k.attrs.name === 'XLRICHVALUE'), 'bk'), all = kids(values, 'rv')
  const names = kids(structures, 's').map(s => kids(s, 'k').map(k => k.attrs.n))
  const targets = async type => new Map((find(type) ? await relations(read, find(type)) : []).map(r => [r.id, r.path]))
  const localPaths = await targets('richValueRel'), webPaths = await targets('rdRichValueWebImage')
  const locals = kids(local, 'rel').map(r => localPaths.get(r.attrs.id)), webs = kids(web, 'webImageSrd').map(w => webPaths.get(kid(w, 'blip')?.attrs.id))
  const found = new Map()
  for (const [i, block] of kids(kid(metadata, 'valueMetadata'), 'bk').entries()) {
    const at = kids(block, 'rc').find(rc => +rc.attrs.t === type)?.attrs.v, value = all[kid(kid(kid(blocks[at], 'extLst'), 'ext'), 'rvb')?.attrs.i]
    const texts = kids(value, 'v'), keys = names[value?.attrs.s] ?? [], get = name => texts[keys.indexOf(name)]?.text
    const path = locals[get('_rvRel:LocalImageIdentifier')] ?? webs[get('WebImageIdentifier')]
    if (path) found.set(String(i + 1), { path, sizing: number(get('ImageSizing'), 0), width: number(get('ImageWidth')), height: number(get('ImageHeight')) })
  }
  return found
}

/** Draws the picture of a cell in its box of w x h px, inside of the lines around it. Measured in Excel for Mac 16.94. */
export function drawCellPicture(ctx, { source: { image }, sizing, width, height }, { x, y, w, h, style: { align } }) {
  if (!image || !(w > 1 && h > 1)) return
  x += 1; y += 1; w -= 1; h -= 1
  const own = [image.width, image.height]
  let [pw, ph] = own
  if (sizing === 1) [pw, ph] = [w, h]
  else if (sizing === 3 && (width > 0 || height > 0)) [pw, ph] = [width > 0 ? width : own[0] * height / own[1], height > 0 ? height : own[1] * width / own[0]]
  else if (sizing !== 2) { const times = Math.min(w / pw, h / ph); pw *= times; ph *= times }
  // One that is too large for its cell shows its lower left part, however it is aligned.
  const left = pw >= w ? 0 : { center: 0.5, right: 1 }[align.h] ?? 0, top = ph >= h ? 1 : { top: 0, center: 0.5 }[align.v] ?? 1
  ctx.save()
  ctx.beginPath()
  ctx.rect(x, y, w, h)
  ctx.clip()
  ctx.drawImage(image, x + (w - pw) * left, y + (h - ph) * top, pw, ph)
  ctx.restore()
}
