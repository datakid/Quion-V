export function literalToken(x) {
  return (
    /^\d/.test(x.k) ||
    x.text.startsWith('"') ||
    ['true', 'false', 'rgb', '(', ')', ',', '-', '+'].includes(x.k) ||
    /^(vb|xl)[a-z]+$/.test(x.k)
  )
}
export function actionsRules(context) {
  const {
    t,
    r,
    bad,
    emit,
    slots,
    cursor,
    need,
    take,
    peek,
    next,
    expr,
    modules,
    code,
    host,
    a,
    literal,
    cell,
    withs,
    isCell
  } = context
  function formatting() {
    if (t.length === 3 && ['thisworkbook', 'activeworkbook'].includes(t[0].k) && t[1].k === '.' && t[2].k === 'save')
      return true
    if (t[0].k === 'activewindow' && t[1]?.k === '.')
      return !t.some(x => ['sub', 'function'].includes(a.defs[x.def]?.kind))
    const code = modules.some(m => m.kind === 'Document' && m.name.toLowerCase() === t[0].k)
    const hosted = host.includes(t[0].k) || code || slots.get(t[0].k)?.kind === 'sheet'
    const outside = [
      'autofilter',
      'autofiltermode',
      'showalldata',
      'validation',
      'formatconditions',
      'protect',
      'unprotect',
      'printout',
      'printpreview',
      'exportasfixedformat',
      'saveas',
      'savecopyas',
      'pagesetup'
    ]
    if (hosted && t.some((x, j) => x.k === '.' && outside.includes(t[j + 1]?.k))) return true
    const hides = t.findIndex((x, j) => x.k === 'hidden' && t[j - 1]?.k === '.' && t[j + 1]?.k === '=')
    if ((hosted || ['rows', 'columns'].includes(t[0].k)) && hides > 0)
      return !t.some(x => ['sub', 'function'].includes(a.defs[x.def]?.kind))
    if (![...host, 'columns', 'rows'].includes(t[0].k) && slots.get(t[0].k)?.kind !== 'range') return false
    let depth = 0,
      equals = -1,
      property = false
    for (const [j, x] of t.entries()) {
      if (x.k === '(') depth++
      else if (x.k === ')') depth--
      else if (!depth && x.k === '=' && equals < 0) equals = j
      else if (
        !depth &&
        x.k === '.' &&
        equals < 0 &&
        [
          'font',
          'interior',
          'borders',
          'numberformat',
          'columnwidth',
          'rowheight',
          'horizontalalignment',
          'verticalalignment',
          'wraptext'
        ].includes(t[j + 1]?.k)
      )
        property = true
    }
    const target = equals < 0 ? t : t.slice(0, equals)
    if (target.some(x => ['sub', 'function'].includes(a.defs[x.def]?.kind))) return false
    if (equals >= 0) return property && equals + 1 < t.length && t.slice(equals + 1).every(literalToken)
    return t.at(-2)?.k === '.' && ['autofit', 'clearformats'].includes(t.at(-1).k)
  }
  const method = (() => {
    let depth = 0
    for (const [j, x] of t.entries()) {
      if (x.k === '(') depth++
      else if (x.k === ')') depth--
      else if (
        !depth &&
        x.k === '.' &&
        ['copy', 'delete', 'insert', 'sort', 'find', 'select', 'activate', 'pastespecial'].includes(t[j + 1]?.k)
      )
        return t[j + 1].k
    }
    return null
  })()
  function withTarget() {
    const book = take('thisworkbook') || take('activeworkbook')
    if (book) need('.')
    let sheet = false
    if (take('worksheets') || take('sheets')) {
      need('(')
      literal()
      need(')')
      sheet = true
    } else if (book) bad(r, t[0])
    else if (take('activesheet')) sheet = true
    else if (slots.get(peek())?.kind === 'sheet') {
      cursor.i++
      sheet = true
    }
    if (sheet && !peek()) return t.slice(1)
    cursor.i = 1
    if (!isCell()) bad(r, t[1] ?? t[0])
    const range = cell(true)
    let tail = []
    if (peek() === '.') {
      if (!['font', 'interior'].includes(t[cursor.i + 1]?.k)) bad(r, t[cursor.i])
      tail = t.slice(cursor.i)
      cursor.i = t.length
    }
    const name = '__with' + code.length
    slots.set(name, {kind: 'range', lo: 0, values: [null]})
    emit('setrange', {name, range})
    return [{...t[1], k: name, text: name, type: 'id', def: undefined}, ...tail]
  }
  function sheetOnly() {
    const at = t.findIndex((x, j) => x.k === 'copy' && t[j - 1]?.k === '.') - 1
    if (at < 1) return false
    const first = t[0].k
    if (at === 1)
      return (
        first === 'activesheet' ||
        slots.get(first)?.kind === 'sheet' ||
        modules.some(m => m.kind === 'Document' && m.name.toLowerCase() === first)
      )
    if (!['worksheets', 'sheets'].includes(first) || t[1]?.k !== '(' || t[at - 1].k !== ')') return false
    let depth = 0
    return t.slice(1, at).every((x, j, all) => {
      depth += x.k === '(' ? 1 : x.k === ')' ? -1 : 0
      return depth > 0 || j === all.length - 1
    })
  }
  function sheetReference() {
    if (take('activesheet')) return {op: 'sheetname'}
    if (take('worksheets') || take('sheets')) {
      need('(')
      const key = expr()
      need(')')
      return key
    }
    if (slots.get(peek())?.kind === 'sheet') return {op: 'sheetname', sheet: next().k}
    const code = modules.find(m => m.kind === 'Document' && m.name.toLowerCase() === peek())
    if (!code) bad(r, t[cursor.i] ?? t[0])
    cursor.i++
    return {op: 'codesheet', name: code.name}
  }
  return [
    {
      name: 'with',
      when: () => t[0].k === 'with',
      run: () => {
        cursor.i = 1
        const target = withTarget()
        if (cursor.i !== t.length) bad(r, t[cursor.i])
        withs.push(target)
      }
    },
    {
      name: 'formatting',
      when: () => formatting(),
      run: () => {
        cursor.i = t.length
        emit('skip', {})
      }
    },
    {
      name: 'sheet-copy',
      when: () => method === 'copy' && sheetOnly(),
      run: () => {
        const source = sheetReference()
        need('.')
        need('copy')
        const side = next()?.k
        if (side !== 'after' && side !== 'before') bad(r, t[0])
        need(':')
        need('=')
        emit('copysheet', {source, target: sheetReference(), after: side === 'after'})
      }
    },
    {
      name: 'paste-values',
      when: () => method === 'pastespecial',
      run: () => {
        if (!isCell()) bad(r, t[0])
        const target = cell(true)
        need('.')
        need('pastespecial')
        if (take('paste')) {
          need(':')
          need('=')
        }
        need('xlpastevalues')
        emit('pastevalues', {target})
      }
    },
    {
      name: 'range-copy',
      when: () => method === 'copy',
      run: () => {
        if (!isCell()) bad(r, t[0])
        const source = cell(true)
        need('.')
        need('copy')
        if (!peek()) return emit('clip', {source})
        if (take('destination')) {
          need(':')
          need('=')
        }
        if (!isCell()) bad(r, t[0])
        emit('copy', {source, target: cell(true)})
      }
    },
    {
      name: 'select',
      when: () => method === 'select' || method === 'activate',
      run: () => {
        if (take('thisworkbook') || take('activeworkbook')) need('.')
        const start = cursor.i
        if (take('worksheets') || take('sheets')) {
          need('(')
          const sheet = expr()
          need(')')
          if (t.length === cursor.i + 2) {
            need('.')
            need(method)
            return emit('activate', {sheet})
          }
        } else if (slots.get(peek())?.kind === 'sheet' && t.length === cursor.i + 3) {
          const name = next().k
          need('.')
          need(method)
          return emit('activate', {sheet: {op: 'sheetname', sheet: name}})
        }
        cursor.i = start
        if (method !== 'select' || !isCell()) bad(r, t[cursor.i])
        const range = cell(true)
        need('.')
        need('select')
        emit('pick', {range})
      }
    },
    {
      name: 'range-find',
      when: () => method === 'find',
      run: () => {
        if (!take('set')) bad(r, t[0])
        const target = next()
        const slot = slots.get(target?.k)
        if (slot?.kind !== 'range' || slot.id !== target.def) bad(r, t[0])
        need('=')
        if (!isCell()) bad(r, t[0])
        const range = cell(true)
        need('.')
        need('find')
        need('(')
        if (peek() === 'what' && t[cursor.i + 1]?.k === ':') cursor.i += 3
        const options = {name: target.k, range, what: expr()}
        while (take(',')) {
          const option = t[cursor.i++]?.k
          need(':')
          need('=')
          if (option === 'lookat' && ['xlwhole', 'xlpart'].includes(peek())) options.part = t[cursor.i++].k === 'xlpart'
          else if (option === 'lookin' && peek() === 'xlvalues') cursor.i++
          else if (option === 'matchcase' && ['true', 'false'].includes(peek()))
            options.matchCase = t[cursor.i++].k === 'true'
          else bad(r, t[cursor.i - 1])
        }
        need(')')
        if (options.part === undefined) bad(r, t[0])
        emit('find', options)
      }
    },
    {
      name: 'range-sort',
      when: () => method === 'sort',
      run: () => {
        if (!isCell()) bad(r, t[0])
        const range = cell(true)
        need('.')
        need('sort')
        const options = {}
        do {
          const option = t[cursor.i++]?.k
          need(':')
          need('=')
          if (option === 'key1' && isCell()) options.key = cell(true)
          else if (option === 'order1' && ['xlascending', 'xldescending'].includes(peek()))
            options.descending = t[cursor.i++].k === 'xldescending'
          else if (option === 'header' && ['xlyes', 'xlno'].includes(peek()))
            options.header = t[cursor.i++].k === 'xlyes'
          else bad(r, t[cursor.i - 1])
        } while (take(','))
        if (!options.key || options.header === undefined) bad(r, t[0])
        emit('sort', {range, ...options})
      }
    },
    {
      name: 'row-delete',
      when: () => method === 'delete' || method === 'insert',
      run: () => {
        const at = t.findIndex((x, j) => x.k === 'rows' && t[j + 1]?.k === '(')
        if (at >= 0 && at <= 2) {
          const sheetVar = at === 2 && slots.get(t[0].k)?.kind === 'sheet' ? t[0].k : undefined
          if (at && !sheetVar) bad(r, t[0])
          cursor.i = at + 1
          need('(')
          const row = expr()
          need(')')
          need('.')
          need(method)
          emit('rowdelete', {sheetVar, row, insert: method === 'insert'})
        } else {
          if (!isCell()) bad(r, t[0])
          const range = cell(true)
          need('.')
          need('entirerow')
          need('.')
          need(method)
          emit('rowdelete', {range, insert: method === 'insert'})
        }
      }
    }
  ]
}
