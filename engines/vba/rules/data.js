import {str} from '../values.js'
import {literalToken} from './actions.js'
export function dataRules(context) {
  const {
    isMatrix,
    element,
    t,
    r,
    cursor,
    slots,
    take,
    need,
    bad,
    peek,
    cell,
    emit,
    isCell,
    expr,
    next,
    isDict,
    entry,
    isMember,
    member,
    location
  } = context

  function loadsRange() {
    const slot = slots.get(peek())
    if (slot?.kind !== 'variant' || t[cursor.i + 1]?.k !== '=') return false
    const save = cursor.i
    const multi = cursor.multi
    cursor.i += 2
    let loads = false
    if (isCell()) {
      const node = cell()
      loads = cursor.i === t.length && Boolean(node.refs || node.dyn || node.end || node.resize || node.region)
    }
    cursor.i = save
    cursor.multi = multi
    return loads
  }
  return [
    {
      name: 'sheet-add-named',
      when: () => ['worksheets', 'sheets'].includes(peek()) && t[cursor.i + 2]?.k === 'add',
      run: () => {
        cursor.i += 3
        need('.')
        need('name')
        need('=')
        emit('addsheet', {})
        emit('rename', {value: expr()})
      }
    },
    {
      name: 'sheet-rename',
      when: () =>
        (peek() === 'activesheet' || slots.get(peek())?.kind === 'sheet') &&
        t[cursor.i + 2]?.k === 'name' &&
        t[cursor.i + 3]?.k === '=',
      run: () => {
        const name = peek() === 'activesheet' ? undefined : peek()
        cursor.i += 4
        emit('rename', {name, value: expr()})
      }
    },
    {
      name: 'array-function',
      when: () => slots.get(peek())?.kind === 'variant' && t[cursor.i + 2]?.k === 'array' && t[cursor.i + 3]?.k === '(',
      run: () => {
        const name = next().k
        need('=')
        next()
        need('(')
        const items = []
        if (!take(')')) {
          do items.push(expr())
          while (take(','))
          need(')')
        }
        slots.get(name).array = true
        emit('array', {name, items})
      }
    },
    {
      name: 'transpose-write',
      when: () => isCell() && t.at(-4)?.k === 'transpose' && Boolean(slots.get(t.at(-2).k)?.array),
      run: () => {
        const dest = cell()
        need('=')
        if (take('application')) need('.')
        if (take('worksheetfunction')) need('.')
        need('transpose')
        need('(')
        const name = next().k
        need(')')
        emit('dump', {dest, name, transpose: true})
      }
    },
    {
      name: 'range-load',
      when: () => loadsRange(),
      run: () => {
        const name = next().k
        need('=')
        slots.get(name).matrix = true
        emit('load', {name, value: cell()})
      }
    },
    {
      name: 'range-dump',
      when: () =>
        isCell() && t.at(-2)?.k === '=' && Boolean(slots.get(t.at(-1).k)?.matrix || slots.get(t.at(-1).k)?.array),
      run: () => {
        const dest = cell()
        need('=')
        emit('dump', {dest, name: next().k})
      }
    },
    {
      name: 'debug-print',
      when: () => take('debug'),
      run: () => {
        need('.')
        need('print')
        const items = [peek() ? expr() : str('')],
          seps = []
        while (peek() === ';' || peek() === ',') {
          seps.push(next().k)
          if (!peek()) bad(r, t[0])
          items.push(expr())
        }
        emit('print', {value: seps.length ? {op: 'printline', items, seps} : items[0]})
      }
    },
    {
      name: 'msgbox',
      when: () => peek() === 'msgbox' && t[0].def == null && !slots.has('msgbox'),
      run: () => {
        cursor.i++
        emit('print', {value: expr()})
        if (take(',')) while (cursor.i < t.length && literalToken(t[cursor.i])) cursor.i++
      }
    },
    {
      name: 'collection-add',
      when: () => slots.get(peek())?.collection,
      run: () => {
        const dest = location()
        need('.')
        if (take('remove')) return emit('removeitem', {dest, position: expr()})
        need('add')
        emit('add', {dest, value: expr()})
      }
    },
    {
      name: 'assignment',
      when: () => true,
      run: () => {
        const dest = isMatrix()
          ? element()
          : isDict()
            ? entry()
            : isCell()
              ? cell()
              : isMember()
                ? member()
                : location()
        if (dest.clear) {
          if (cursor.multi !== (dest.refs ? 1 : 0)) bad(r)
          emit('clear', {dest})
        } else {
          if (
            slots.get(dest.name)?.const ||
            dest.op === 'lastrow' ||
            dest.op === 'meta' ||
            dest.op === 'extent' ||
            dest.op === 'exists' ||
            dest.op === 'dictcount'
          )
            bad(r, t[0])
          need('=')
          const value = expr()
          if (
            cursor.multi !== (dest.refs ? 1 : 0) + (dest.refs && value.refs ? 1 : 0) ||
            value.clear ||
            (value.refs && value.shape !== dest.shape)
          )
            bad(r, t[0])
          emit('assign', {dest, value})
        }
      }
    }
  ]
}
