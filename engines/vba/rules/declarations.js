import {defaults, num} from '../values.js'
export function declarationsRules(context) {
  const {
    p,
    modules,
    userType,
    t,
    r,
    cursor,
    slots,
    take,
    need,
    literal,
    bad,
    peek,
    cell,
    withs,
    emit,
    isCell,
    expr,
    next,
    sheetSource,
    fieldsFor,
    budget
  } = context

  return [
    {
      name: 'object-dim',
      when: () =>
        peek() === 'dim' &&
        t[2]?.k === 'as' &&
        ['range', 'worksheet', 'object', 'listobject'].includes(t[3]?.k) &&
        t.length === 4,
      run: () => {
        if (slots.has(t[1].k)) bad(r, t[1])
        slots.set(t[1].k, {
          id: t[1].def,
          global: r.global,
          kind: {range: 'range', worksheet: 'sheet', object: 'dict', listobject: 'table'}[t[3].k],
          lo: 0,
          values: [null]
        })
        cursor.i = 4
      }
    },
    {
      name: 'set',
      when: () => take('set'),
      run: () => {
        const x = next(),
          slot = slots.get(x?.k)
        if (withs.length || !slot || slot.id !== x.def || !['range', 'sheet', 'dict', 'table'].includes(slot.kind))
          bad(r, t[0])
        need('=')
        if (slot.kind === 'table') {
          if (take('nothing')) return emit('setnothing', {name: x.k})
          const module = modules[p.mi]
          let own = module.kind === 'Document' && module.name.toLowerCase() !== 'thisworkbook' ? module.name : undefined
          let sheet
          const code = modules.find(m => m.kind === 'Document' && m.name.toLowerCase() === peek())
          if (take('activesheet')) {
            own = undefined
            need('.')
          } else if (take('worksheets') || take('sheets')) {
            own = undefined
            need('(')
            sheet = expr()
            need(')')
            need('.')
          } else if (slots.get(peek())?.kind === 'sheet') {
            sheet = {op: 'sheetname', sheet: next().k}
            own = undefined
            need('.')
          } else if (peek() === 'me' || code) {
            own = code?.name ?? own
            cursor.i++
            need('.')
          }
          need('listobjects')
          need('(')
          const table = expr()
          need(')')
          return emit('settable', {name: x.k, own, sheet, table})
        }
        if (slot.kind === 'dict') {
          need('createobject')
          need('(')
          if (literal().toLowerCase() !== 'scripting.dictionary') bad(r, t[0])
          need(')')
          emit('newdict', {name: x.k})
        } else if (slot.kind === 'sheet' && ['worksheets', 'sheets'].includes(peek()) && t[cursor.i + 2]?.k === 'add') {
          cursor.i += 3
          emit('addsheet', {name: x.k})
        } else if (slot.kind === 'range') {
          if (take('nothing')) return emit('setnothing', {name: x.k})
          if (!isCell()) bad(r, t[cursor.i])
          emit('setrange', {name: x.k, range: cell(true)})
        } else emit('setsheet', {name: x.k, sheet: sheetSource()})
      }
    },
    {
      name: 'dim',
      when: () => take('dim'),
      run: () => {
        const x = next()
        if (
          x.type !== 'id' ||
          slots.has(x.k) ||
          x.def == null ||
          ['range', 'cells', 'worksheets', 'err', 'debug', 'cverr'].includes(x.k)
        )
          bad(r, x)
        let dynamic = false,
          array = false,
          lo = 0,
          hi = 0,
          kind = 'variant',
          collection = false,
          fields
        if (take('(')) {
          array = true
          if (take(')')) {
            dynamic = true
            hi = -1
          } else {
            hi = +next().k
            if (take('to')) {
              lo = hi
              hi = +next().k
            }
            need(')')
            if (!Number.isInteger(lo) || !Number.isInteger(hi) || lo > hi || hi > 4096) bad(r, x)
          }
        }
        if (take('as')) {
          if (take('new')) {
            if (array) bad(r, x)
            if (take('collection')) collection = true
            else fields = fieldsFor(next(), r)
          } else if (userType(peek())) {
            if (array) bad(r, x)
            fields = fieldsFor(next(), r)
          } else kind = next().k
        }
        if (!defaults.has(kind) || (budget.units += hi - lo + 1) > 8192) bad(r, x)
        slots.set(x.k, {
          id: x.def,
          global: r.global,
          kind,
          array,
          dynamic,
          lo,
          collection,
          fields,
          values: collection ? [] : Array(hi - lo + 1).fill(defaults.get(kind))
        })
        emit('dim')
      }
    },
    {
      name: 'erase',
      when: () => peek() === 'erase' && slots.get(t[cursor.i + 1]?.k)?.array,
      run: () => {
        cursor.i++
        emit('erase', {name: next().k})
      }
    },
    {
      name: 'redim',
      when: () => take('redim'),
      run: () => {
        const preserve = take('preserve'),
          x = next(),
          slot = slots.get(x?.k)
        if (!slot?.dynamic || slot.id !== x.def) bad(r, t[0])
        need('(')
        let lo = num(0),
          hi = expr()
        if (take('to')) {
          lo = hi
          hi = expr()
        }
        if (take(',')) {
          if (preserve || lo.value !== 1) bad(r, t[0])
          const first = hi
          const low = expr()
          need('to')
          const second = expr()
          need(')')
          if (low.value !== 1) bad(r, t[0])
          slot.matrix = true
          return emit('redim2', {name: x.k, first, second})
        }
        need(')')
        emit('redim', {name: x.k, lo, hi, preserve})
      }
    },
    {
      name: 'const',
      when: () => take('const'),
      run: () => {
        do {
          const name = next()
          if (name?.type !== 'id' || slots.has(name.k)) bad(r, name)
          const kind = take('as') ? next().k : 'variant'
          if (!defaults.has(kind)) bad(r, name)
          need('=')
          const value = expr()
          if (!value.type) bad(r, name)
          slots.set(name.k, {id: name.def, kind, lo: 0, values: [defaults.get(kind)], const: true})
          emit('assign', {dest: {op: 'local', name: name.k}, value})
        } while (take(','))
      }
    }
  ]
}
