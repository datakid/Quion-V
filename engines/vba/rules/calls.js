export function callsRules(context) {
  const {t, r, cursor, slots, take, need, bad, peek, emit, expr, next, qualified, call, isDict, proc} = context

  return [
    {
      name: 'err-method',
      when: () => peek() === 'err' && ['raise', 'clear'].includes(t[cursor.i + 2]?.k),
      run: () => {
        cursor.i += 2
        if (next().k === 'clear') return emit('errclear', {})
        const number = expr()
        const rest = []
        while (take(',')) rest.push(peek() === ',' ? null : expr())
        emit('raise', {number, description: rest[1]})
      }
    },
    {
      name: 'table-add-row',
      when: () =>
        slots.get(peek())?.kind === 'table' && t[cursor.i + 2]?.k === 'listrows' && t[cursor.i + 4]?.k === 'add',
      run: () => {
        const name = next().k
        cursor.i += 4
        emit('addrow', {name})
      }
    },
    {
      name: 'split',
      when: () => {
        const slot = slots.get(peek())
        const target = slot?.dynamic || (slot?.kind === 'variant' && !slot.matrix)
        return target && t[cursor.i + 1]?.k === '=' && t[cursor.i + 2]?.k === 'split'
      },
      run: () => {
        const x = next()
        cursor.i += 2
        slots.get(x.k).array = true
        if (!['string', 'variant'].includes(slots.get(x.k).kind)) bad(r, x)
        need('(')
        const text = expr()
        need(',')
        const sep = expr()
        need(')')
        emit('split', {name: x.k, text, sep})
      }
    },
    {
      name: 'qualified-call',
      when: () => qualified(),
      run: () => {
        const d = qualified()
        cursor.i += 3
        emit('call', {value: call(d, true)})
      }
    },
    {
      name: 'dictionary',
      when: () => isDict() && t[1]?.k === '.' && ['add', 'remove', 'removeall'].includes(t[2]?.k),
      run: () => {
        const name = next().k
        cursor.i++
        const what = next().k
        let key, value
        if (what !== 'removeall') key = expr()
        if (what === 'add') {
          need(',')
          value = expr()
        }
        emit('dictop', {name, what, key, value})
      }
    },
    {
      name: 'call',
      when: () => take('call'),
      run: () => {
        let d = qualified()
        if (d) cursor.i += 3
        else d = proc(next())
        if (!d) bad(r, t[1])
        emit('call', {value: call(d)})
      }
    },
    {
      name: 'bare-call',
      when: () => proc(t[0]) && t[1]?.k !== '=',
      run: () => {
        const d = proc(next())
        emit('call', {value: call(d, true)})
      }
    }
  ]
}
