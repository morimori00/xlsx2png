import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { loadImage } from '@napi-rs/canvas'
import { sheetNames, sheetToBase64, sheetToPng } from 'sheetshot'

const file = await readFile(new URL('fixture.xlsx', import.meta.url))

test('names, PNG and base64', async () => {
  assert.deepEqual(await sheetNames(file), ['見積書', 'Second', 'Empty'])
  const png = await sheetToPng(file, { sheet: '見積書', scale: 1 })
  assert.deepEqual([...png.subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10])
  assert.equal((await loadImage(Buffer.from(png))).width, 42 + 196 + 70 + 84 + 98 + 140 + 3)
  const base64 = await sheetToBase64(file, { sheet: '見積書', scale: 1 })
  assert.ok(Buffer.from(base64, 'base64').equals(Buffer.from(png)))
})

test('bad options', async () => {
  await assert.rejects(sheetToPng(file, { sheet: 3 }), /Sheet 3 not found/)
  for (const scale of [0, -1, NaN, '2']) await assert.rejects(sheetToPng(file, { scale }), /scale/)
  await assert.rejects(sheetToPng(file, { scale: 50 }), /smaller scale/)
})
