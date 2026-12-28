import {isLocked} from './protection.js'
import CFB from '../../vendor/cfb.mjs'
import {traverse} from '../../packages/kit-io/container.js'
const fail = message => {
  throw Error(message)
}
function check(ok) {
  if (!ok) fail('Invalid container or VBA record')
}
const decode = (bytes, encoding = 'utf-8') => new TextDecoder(encoding, {fatal: true}).decode(bytes)
const cfb = b => [208, 207, 17, 224, 161, 177, 26, 225].every((x, i) => b[i] === x)
export function inflate(b) {
  check(b[0] === 1)
  let p = 1,
    n = 0
  const out = new Uint8Array(2 ** 21),
    word = () => b[p++] | (b[p++] << 8)
  while (p < b.length) {
    const h = word(),
      end = p + (h & 4095) + 1,
      start = n
    check(end <= b.length && (h & 28672) === 12288 && n + 4096 <= out.length)
    if (!(h & 32768)) {
      check(end - p === 4096)
      out.set(b.subarray(p, end), n)
      n += 4096
      p = end
      continue
    }
    while (p < end) {
      const flags = b[p++]
      for (let i = 0; i < 8 && p < end; i++) {
        if ((flags >> i) & 1) {
          const token = word(),
            shift = 16 - Math.max(4, Math.ceil(Math.log2(n - start))),
            dist = (token >> shift) + 1,
            len = (token & ((1 << shift) - 1)) + 3
          check(p <= end && dist <= n - start && n + len <= start + 4096)
          for (let k = 0; k < len; k++) {
            out[n] = out[n - dist]
            n++
          }
        } else {
          check(n - start < 4096)
          out[n++] = b[p++]
        }
      }
    }
  }
  return out.slice(0, n)
}
export function source(path, bytes, encoding, kind, name, offset = 0) {
  if (!encoding) {
    encoding =
      bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le' : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8'
    if (
      encoding === 'utf-8' &&
      bytes.some(x => x >= 128) &&
      !(bytes[0] === 239 && bytes[1] === 187 && bytes[2] === 191)
    )
      fail('Unsupported ambiguous encoding. Choose an explicit encoding in Open file.')
  }
  let raw
  try {
    raw = decode(bytes, encoding)
  } catch {
    fail('Unsupported or invalid encoding: ' + encoding)
  }
  check(raw.length <= 1048576 && !/[\x00-\x08\x0e-\x1f]/.test(raw))
  const lines = raw.split(/\r\n|\r|\n/),
    visible = [],
    map = [],
    eols = [...new Set(raw.match(/\r\n|\r|\n/g))]
  check(lines.length <= 30000 && lines.every(s => s.length <= 4096))
  const attr = lines.findIndex(l => /^\s*Attribute VB_Name\s*=/i.test(l)),
    header = /^VERSION /i.test(lines[0]) && attr > 0
  lines.forEach((l, i) => map.push((header && i < attr) || /^\s*Attribute\s/i.test(l) ? null : visible.push(l)))
  name = name || raw.match(/^\s*Attribute VB_Name\s*=\s*"([^"]+)"/im)?.[1] || path.replace(/\.\w+$/, '')
  return {path, name, kind, encoding, offset, bytes, raw, map, eols, visible}
}
function compound(b) {
  check(cfb(b))
  const file = CFB.read(b, {type: 'array'}),
    streams = new Map()
  file.FullPaths.forEach((path, i) => {
    if (file.FileIndex[i].type === 2) {
      const key = path.slice(path.indexOf('/') + 1).toLowerCase()
      check(!streams.has(key))
      streams.set(key, file.FileIndex[i].content)
    }
  })
  if (streams.has('encryptedpackage') || streams.has('encryptioninfo'))
    fail('Encrypted workbook — supply an authorized unencrypted export.')
  const get = k => {
    let data = streams.get(k.toLowerCase())
    check(data)
    return new Uint8Array(data)
  }
  const meta = decode(get('PROJECT'), 'windows-1252')
  if (meta.includes('\0') || isLocked(meta))
    fail('Locked or unverified protection — provide an authorized unlocked .bas, .cls or .frm export.')
  check(/^ID=/im.test(meta) && /^(Module|Class|Document|BaseClass)=/im.test(meta))
  const d = inflate(get('VBA/dir')),
    view = new DataView(d.buffer),
    u = p => view.getUint16(p, true),
    l = p => view.getUint32(p, true)
  let p = 0,
    encoding,
    refs = [],
    modules = [],
    total = 0
  function record() {
    const id = u(p),
      size = l(p + 2)
    p += 6
    const v = d.subarray(p, p + size)
    p += size
    check(p <= d.length)
    return {id, v}
  }
  while (p < d.length && u(p) !== 15) {
    if (u(p) === 9) {
      p += 12
      continue
    }
    const {id, v} = record()
    if (id === 3) {
      let cp = v[0] + 256 * v[1]
      encoding = {65001: 'utf-8', 932: 'shift_jis', 936: 'gbk', 950: 'big5', 949: 'euc-kr'}[cp] || 'windows-' + cp
    }
    if (id === 22) refs.push(decode(v, encoding))
    if (id === 47) fail('Unsupported control reference layout')
  }
  check(encoding && u(p) === 15)
  const count = u(p + 6)
  check(count <= 128)
  p += 8
  check(record().id === 19)
  for (let i = 0; i < count; i++) {
    let name,
      path,
      offset,
      kind = 'Class'
    for (;;) {
      const pos = p,
        {id, v} = record()
      if (id === 43) break
      if (id === 25) name = decode(v, encoding)
      if (id === 26) path = 'VBA/' + decode(v, encoding)
      if (id === 49) offset = l(pos + 6)
      if (id === 33) kind = 'Standard'
    }
    check(name && path && offset != null)
    const bytes = inflate(get(path).subarray(offset))
    check((total += bytes.length) <= 2097152)
    if (meta.includes('Document=' + name + '/')) kind = 'Document'
    if (meta.includes('BaseClass=' + name + '\r')) kind = 'Form'
    modules.push(source(path, bytes, encoding, kind, name, offset))
  }
  return {modules, refs}
}
export async function extract(files, encoding) {
  check(files.length && files.length <= 64 && files.reduce((n, f) => n + f.size, 0) <= 8388608)
  const modules = []
  for (const f of files) {
    const b = new Uint8Array(await f.arrayBuffer())
    if (cfb(b)) {
      const s = CFB.read(b, {type: 'array'})
      if (s.FileIndex.some(x => /^(EncryptedPackage|EncryptionInfo)$/i.test(x.name)))
        fail('Encrypted workbook — supply an authorized unencrypted export.')
      fail('Unsupported standalone compound file. Supply unlocked source exports.')
    }
    if (b[0] === 80 && b[1] === 75) {
      check(files.length === 1)
      if (b[6] & 1) fail('Encrypted ZIP')
      const zip = await traverse(f),
        text = k => {
          check(zip.has(k))
          return decode(zip.get(k))
        }
      const book = ['xl/workbook.xml', 'xl/workbook.bin'].find(k => zip.has(k))
      if (!book) fail('Unsupported package: workbook missing')
      const root = text('_rels/.rels')
      check(
        (root.match(/<Relationship\s[^>]*>/g) || []).some(
          tag =>
            !tag.includes('External') &&
            /\/officeDocument["']/.test(tag) &&
            tag.match(/Target=["']\/?([^"']+)["']/)?.[1] === book
        )
      )
      const relPath = 'xl/_rels/' + book.slice(3) + '.rels',
        rel = zip.has(relPath) ? text(relPath) : ''
      const parts = (rel.match(/<Relationship\s[^>]*>/g) || []).filter(s =>
        /Type=["']http:\/\/schemas.microsoft.com\/office\/2006\/relationships\/vbaProject["']/.test(s)
      )
      if (!parts.length) {
        if (rel.includes('vbaProject') || [...zip.keys()].some(k => /vbaProject\.bin$/i.test(k)))
          fail('Invalid VBA relationship')
        fail('No project — no VBA part linked.')
      }
      check(parts.length === 1 && !/External/i.test(parts[0]))
      let target = parts[0].match(/Target=["']([^"']+)["']/)?.[1]
      check(target && !target.includes('..'))
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target
      check(zip.has(path) && text('[Content_Types].xml').includes('vbaProject'))
      const project = compound(zip.get(path))
      return {
        ...project,
        path,
        xml: book.endsWith('xml')
          ? new Map(
              [...zip].filter(([k]) =>
                /^xl\/((workbook|sharedStrings)\.xml|_rels\/workbook.xml.rels|worksheets\/sheet\d+\.xml|worksheets\/_rels\/sheet\d+\.xml\.rels|tables\/table\d+\.xml)$/.test(
                  k
                )
              )
            )
          : null
      }
    }
    const kind = {bas: 'Standard', frm: 'Form', cls: 'Class'}[f.name.split('.').pop().toLowerCase()]
    if (typeof kind !== 'string') fail('Unsupported file type')
    modules.push(source(f.name, b, encoding, kind))
  }
  return {modules, refs: []}
}
