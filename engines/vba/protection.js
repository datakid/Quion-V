function reveal(hex) {
  if (hex.length % 2 || /[^0-9a-f]/i.test(hex) || hex.length < 16) return null
  const bytes = hex.match(/../g).map(pair => parseInt(pair, 16))
  const [seed, versionEncrypted, keyEncrypted] = bytes
  if ((seed ^ versionEncrypted) !== 2) return null
  let plain = seed ^ keyEncrypted
  let last = keyEncrypted
  let previous = versionEncrypted
  const decoded = bytes.slice(3).map(byte => {
    plain = byte ^ ((previous + plain) & 255)
    previous = last
    last = byte
    return plain
  })
  const skip = (seed & 6) / 2
  const header = decoded.slice(skip, skip + 4)
  if (header.length !== 4) return null
  const length = header.reduce((total, byte, i) => total + byte * 256 ** i, 0)
  const data = decoded.slice(skip + 4)
  return data.length === length ? data : null
}
export function isLocked(project) {
  const found = [...project.matchAll(/(?:^|[\r\n])[ \t]*(CMG|DPB|GC)[ \t]*=[ \t]*([^\r\n]*)/gi)]
  if (!found.length) return false
  if (found.length !== 3) return true
  const values = new Map(found.map(([, key, value]) => [key.toUpperCase(), reveal(value.trim().replace(/^"|"$/g, ''))]))
  const state = values.get('CMG')
  const password = values.get('DPB')
  const visibility = values.get('GC')
  if (!state || !password || !visibility) return true
  const open = state.length === 4 && state.every(byte => byte === 0)
  const noPassword = password.length === 1 && password[0] === 0
  const visible = visibility.length === 1 && visibility[0] === 255
  return !(open && noPassword && visible)
}
