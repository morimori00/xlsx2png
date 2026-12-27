const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }
const decode = s => s.includes('&') ? s.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi, (all, hex, dec, name) => {
  if (name) return ENTITIES[name] ?? all
  const code = hex ? parseInt(hex, 16) : +dec
  return code <= 0x10ffff ? String.fromCodePoint(code) : '\ufffd'
}) : s

const localName = s => s.slice(s.indexOf(':') + 1)

/**
 * Small XML reader -> { name, attrs, kids, text }, without namespace prefixes. Elements called `streamed` go to
 * onElement and are then dropped, so that big sheets are never held as a tree.
 */
export function parseXml(xml, streamed, onElement) {
  const root = { name: '', attrs: {}, kids: [], text: '' }, stack = [root]
  const until = (mark, from) => {
    const j = xml.indexOf(mark, from)
    if (j < 0) throw new Error('Corrupt .xlsx file (malformed XML)')
    return j
  }
  const close = () => {
    const node = stack.pop()
    if (!stack.length) throw new Error('Corrupt .xlsx file (malformed XML)')
    if (node.name === streamed) onElement(node)
    else stack.at(-1).kids.push(node)
  }
  for (let i = 0; i < xml.length;) {
    if (xml[i] !== '<') {
      const j = xml.indexOf('<', i), stop = j < 0 ? xml.length : j
      stack.at(-1).text += decode(xml.slice(i, stop))
      i = stop
    } else if (xml.startsWith('<!--', i)) i = until('-->', i + 4) + 3
    else if (xml.startsWith('<![CDATA[', i)) {
      const j = until(']]>', i)
      stack.at(-1).text += xml.slice(i + 9, j)
      i = j + 3
    } else if (xml[i + 1] === '?') i = until('?>', i) + 2
    else if (xml[i + 1] === '!') throw new Error('Corrupt .xlsx file (DTDs are not allowed)')
    else if (xml[i + 1] === '/') {
      close()
      i = until('>', i) + 1
    } else {
      let j = i + 1
      while (j < xml.length && xml[j] !== '>') j = xml[j] === '"' || xml[j] === "'" ? until(xml[j], j + 1) + 1 : j + 1
      if (j >= xml.length) until('>', j)
      const empty = xml[j - 1] === '/', tag = xml.slice(i + 1, empty ? j - 1 : j), name = /^[^\s]*/.exec(tag)[0], attrs = {}
      for (const [, key, a, b] of tag.slice(name.length).matchAll(/\s([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
        attrs[localName(key)] = decode(a ?? b)
      }
      stack.push({ name: localName(name), attrs, kids: [], text: '' })
      if (empty) close()
      i = j + 1
    }
  }
  if (stack.length > 1) throw new Error('Corrupt .xlsx file (truncated XML)')
  return root.kids[0] ?? root
}

export const kid = (node, name) => node?.kids.find(k => k.name === name)
export const kids = (node, name) => node?.kids.filter(k => k.name === name) ?? []
export const isOn = v => v !== undefined && v !== '0' && v !== 'false'
/** <b/> and <b val="1"/> are on, <b val="0"/> is off. */
export const flag = (node, name) => { const k = kid(node, name); return !!k && isOn(k.attrs.val ?? '1') }
export const number = (v, fallback) => v !== undefined && Number.isFinite(+v) ? +v : fallback
