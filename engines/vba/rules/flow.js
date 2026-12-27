import {num} from '../values.js'
export function flowRules(context) {
  const {t, r, cursor, slots, take, need, bad, peek, cell, emit, isCell, expr, next, stack, code, p, location} = context

  return [
    {
      name: 'for-each',
      when: () => peek() === 'for' && t[1]?.k === 'each',
      run: () => {
        cursor.i += 2
        const name = next().k,
          slot = slots.get(name)
        need('in')
        let source
        if (slot?.kind === 'sheet' && ['worksheets', 'sheets'].includes(peek()) && cursor.i + 1 === t.length) {
          cursor.i++
          source = {all: true}
        } else if (slot?.kind === 'range' && isCell()) {
          source = {range: cell(true)}
          if (take('.')) {
            need('rows')
            source.rows = true
          }
        } else if (slots.get(peek())?.kind === 'dict' && t[cursor.i + 2]?.k === 'keys') {
          if (slot?.kind !== 'variant' || slot.array) bad(r, t[0])
          source = {dict: next().k}
          cursor.i += 2
        } else {
          const array = next()?.k
          if (
            slot?.kind !== 'variant' ||
            slot.array ||
            !(slots.get(array)?.array || slots.get(array)?.matrix || slots.get(array)?.collection)
          )
            bad(r, t[0])
          source = {array}
        }
        stack.push(code.length)
        emit('each', {dest: {op: 'local', name}, ...source})
      }
    },
    {
      name: 'exit',
      when: () => take('exit'),
      run: () => {
        const word = peek()
        if (word === 'for' || word === 'do') {
          cursor.i++
          const loop = stack.findLast(x => (word === 'for' ? typeof x === 'number' : x.loop === 'do'))
          if (loop == null) bad(r, t[0])
          emit('jump')
          ;(word === 'for' ? (code[loop].exits ??= []) : loop.exits).push(code.length - 1)
        } else {
          need(p.kind)
          emit('exit')
        }
      }
    },
    {
      name: 'do',
      when: () => peek() === 'do' || peek() === 'while',
      run: () => {
        const word = next().k,
          block = {loop: word, start: code.length, test: null, exits: []}
        const mode = word === 'while' ? 'while' : take('while') ? 'while' : take('until') ? 'until' : null
        if (mode) {
          emit('if', {value: expr(), until: mode === 'until'})
          block.test = code.length - 1
        }
        stack.push(block)
      }
    },
    {
      name: 'loop',
      when: () => peek() === 'loop' || peek() === 'wend',
      run: () => {
        const word = next().k,
          block = stack.pop()
        if (block?.loop !== (word === 'wend' ? 'while' : 'do')) bad(r, t[0])
        const mode = word === 'loop' ? (take('while') ? 'while' : take('until') ? 'until' : null) : null
        if (mode) {
          if (block.test != null) bad(r, t[0])
          emit('if', {value: expr(), until: mode === 'while', else: block.start})
        } else emit('jump', {to: block.start})
        if (block.test != null) code[block.test].else = code.length
        for (const j of block.exits) code[j].to = code.length
      }
    },
    {
      name: 'on-error',
      when: () => take('on'),
      run: () => {
        need('error')
        const resume = take('resume')
        let label
        if (resume) need('next')
        else {
          need('goto')
          if (!take('0')) label = next()?.k ?? bad(r, t[0])
        }
        emit('handler', {resume, label})
      }
    },
    {
      name: 'goto',
      when: () => take('goto'),
      run: () => {
        emit('jump', {label: next()?.k ?? bad(r, t[0])})
      }
    },
    {
      name: 'resume',
      when: () => take('resume'),
      run: () => {
        const word = peek() ? next().k : null
        emit('resume', {next: word === 'next', label: word === 'next' ? undefined : (word ?? undefined)})
      }
    },
    {
      name: 'for',
      when: () => take('for'),
      run: () => {
        const dest = location()
        if (dest.index || !['integer', 'long'].includes(slots.get(dest.name).kind)) bad(r)
        need('=')
        const start = expr()
        if (slots.get(dest.name)?.const || ['range', 'sheet'].includes(slots.get(dest.name)?.kind)) bad(r, t[0])
        need('to')
        const limit = expr(),
          step = take('step') ? expr() : num(1)
        stack.push(code.length)
        emit('for', {dest, start, limit, step})
      }
    },
    {
      name: 'next',
      when: () => take('next'),
      run: () => {
        const begin = stack.pop()
        if (typeof begin !== 'number') bad(r)
        if (peek()) need(code[begin].dest.name)
        code[begin].end = code.length
        emit('next', {begin})
        for (const j of code[begin].exits ?? []) code[j].to = code.length
      }
    },
    {
      name: 'select-case',
      when: () => take('select'),
      run: () => {
        need('case')
        const value = expr()
        emit('select', {value})
        stack.push({loop: 'select', at: code.length - 1, test: null, exits: [], seen: false})
      }
    },
    {
      name: 'case',
      when: () => take('case'),
      run: () => {
        const block = stack.at(-1)
        if (block?.loop !== 'select' || block.other) bad(r, t[0])
        if (block.seen) {
          emit('jump')
          block.exits.push(code.length - 1)
          code[block.test].else = code.length
        }
        block.seen = true
        if (take('else')) {
          block.other = true
          block.test = null
        } else {
          const sel = {op: 'selected', at: block.at},
            test = (op, right) => ({op, left: sel, right})
          let value = null
          do {
            let one
            if (take('is')) {
              const op = next().k
              if (!['=', '<>', '<', '>', '<=', '>='].includes(op)) bad(r, t[cursor.i - 1])
              one = test(op, expr())
            } else {
              const low = expr()
              one = take('to') ? {op: 'and', left: test('>=', low), right: test('<=', expr())} : test('=', low)
            }
            value = value ? {op: 'or', left: value, right: one} : one
          } while (take(','))
          emit('if', {value})
          block.test = code.length - 1
        }
      }
    },
    {
      name: 'end-select',
      when: () => peek() === 'end' && t[1]?.k === 'select',
      run: () => {
        cursor.i += 2
        const block = stack.pop()
        if (block?.loop !== 'select') bad(r, t[0])
        if (block.test != null) code[block.test].else = code.length
        for (const j of block.exits) code[j].to = code.length
      }
    },
    {
      name: 'if',
      when: () => take('if'),
      run: () => {
        const value = expr()
        need('then')
        emit('if', {value})
        stack.push({test: code.length - 1, exits: []})
      }
    },
    {
      name: 'else',
      when: () => peek() === 'elseif' || peek() === 'else',
      run: () => {
        const block = stack.at(-1),
          word = next().k
        if (typeof block !== 'object' || block.loop || block.test == null) bad(r, t[0])
        emit('jump')
        block.exits.push(code.length - 1)
        code[block.test].else = code.length
        if (word === 'else') block.test = null
        else {
          const value = expr()
          need('then')
          emit('if', {value})
          block.test = code.length - 1
        }
      }
    },
    {
      name: 'end-if',
      when: () => peek() === 'end' && t[1]?.k === 'if',
      run: () => {
        cursor.i += 2
        const block = stack.pop()
        if (typeof block !== 'object' || block.loop) bad(r, t[0])
        if (block.test != null) code[block.test].else = code.length
        for (const j of block.exits) code[j].to = code.length
      }
    }
  ]
}
