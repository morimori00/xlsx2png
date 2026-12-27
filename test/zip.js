import { deflateRawSync } from 'node:zlib'

/** Minimal ZIP writer (no CRC: the reader does not check it). */
export function zip(parts, deflate = false) {
  const local = [], central = []
  let offset = 0
  for (const [name, text] of Object.entries(parts)) {
    const n = Buffer.from(name), raw = Buffer.from(text), body = deflate ? deflateRawSync(raw) : raw
    const l = Buffer.alloc(30), c = Buffer.alloc(46)
    l.writeUInt32LE(0x04034b50); l.writeUInt16LE(n.length, 26)
    c.writeUInt32LE(0x02014b50); c.writeUInt16LE(deflate ? 8 : 0, 10); c.writeUInt32LE(body.length, 20); c.writeUInt16LE(n.length, 28); c.writeUInt32LE(offset, 42)
    local.push(l, n, body); central.push(c, n); offset += 30 + n.length + body.length
  }
  const dir = Buffer.concat(central), end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50); end.writeUInt16LE(Object.keys(parts).length, 10); end.writeUInt32LE(dir.length, 12); end.writeUInt32LE(offset, 16)
  return Buffer.concat([...local, dir, end])
}
