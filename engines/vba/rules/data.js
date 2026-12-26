import {literalToken} from './actions.js'
export function dataRules(context) {
  const {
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

  return [
    {
      name: 'debug-print',
      when: () => take('debug'),
      run: () => {
        need('.')
        need('print')
        const items = [expr()],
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
        need('add')
        emit('add', {dest, value: expr()})
      }
    },
    {
      name: 'assignment',
      when: () => true,
      run: () => {
        const dest = isDict() ? entry() : isCell() ? cell() : isMember() ? member() : location()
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
