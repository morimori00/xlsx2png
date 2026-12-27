// Redraws the pictures of the README from docs/samples/*.xlsx: node docs/render.mjs
import { readdir, readFile, writeFile } from 'node:fs/promises'
import { sheetToPng } from 'xlsx2png'

const dir = new URL('samples/', import.meta.url)
for (const name of await readdir(dir)) {
  if (name.endsWith('.xlsx')) await writeFile(new URL(name.replace('.xlsx', '.png'), dir), await sheetToPng(await readFile(new URL(name, dir)), { scale: 1.5 }))
}
