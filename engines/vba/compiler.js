import {analyze} from './analyze.js'

import {val, defaults, num, str} from './values.js'

import {logicalLines} from './logical.js'
import {addModuleScope} from './scope.js'
import {createParser} from './parser.js'
import {statementRules} from './statements.js'
export function compile(modules, id, a = analyze(modules), graph = new Map()) {
  if (graph.has(id)) return graph.get(id)
  const p = a.procs.find(d => d.id === id)
  if (!p) throw Error('Select a procedure')
  const m = modules[p.mi],
    rows = a.rows[p.mi],
    code = [],
    slots = new Map(),
    stack = []
  const budget = {units: 0}
  const bad = (r, x) => {
    throw Error(
      `Unsupported ${x?.text || m.visible[r.line].trim() || 'syntax'} at ${modules[r.mi].name}:${r.line + 1}:${(x?.col || 0) + 1}–${(x?.col || 0) + (x?.text.length || m.visible[r.line].length)}`
    )
  }
  const h = rows[p.line].t,
    params = []
  let j = ['public', 'private'].includes(h[0]?.k) ? 1 : 0,
    ret = 'variant'
  const eat = k => h[j]?.k === k && !!++j,
    want = k => {
      if (!eat(k)) bad(rows[p.line])
    },
    type = () => {
      const k = h[j++]?.k
      if (!defaults.has(k)) bad(rows[p.line])
      return k
    }
  if (
    (m.kind !== 'Standard' && m.name.toLowerCase() !== 'thisworkbook') ||
    !p.end ||
    !['sub', 'function'].includes(p.kind)
  )
    bad(rows[p.line])
  want(p.kind)
  j++
  if (eat('('))
    if (!eat(')')) {
      do {
        const optional = eat('optional'),
          byRef = !eat('byval')
        if (byRef) eat('byref')
        const x = h[j++]
        if (x?.type !== 'id' || x.def == null || slots.has(x.k)) bad(rows[p.line])
        const array = eat('(')
        if (array) {
          want(')')
          if (!byRef || optional) bad(rows[p.line])
        }
        let kind = 'variant'
        if (eat('as')) {
          const object = {worksheet: 'sheet', range: 'range'}[h[j]?.k]
          if (object) {
            if (array || optional) bad(rows[p.line])
            kind = object
            j++
          } else kind = type()
        }
        let fallback = null
        if (optional) {
          if (eat('=')) {
            const d = h[j++]
            fallback =
              d?.k === 'true' || d?.k === 'false'
                ? val('Boolean', d.k === 'true')
                : /^\d+(\.\d+)?$/.test(d?.text)
                  ? num(+d.text)
                  : d?.text?.startsWith('"')
                    ? str(d.text.slice(1, -1).replaceAll('""', '"'))
                    : bad(rows[p.line])
          } else if (kind !== 'variant') fallback = defaults.get(kind)
          else bad(rows[p.line])
        }
        params.push({name: x.k, byRef, kind, fallback, array})
        slots.set(x.k, {id: x.def, kind, array, dynamic: array, lo: 0, values: array ? [] : [defaults.get(kind)]})
      } while (eat(','))
      want(')')
    }
  if (p.kind === 'function') {
    if (eat('as')) ret = type()
    if (slots.has(p.k)) bad(rows[p.line])
    slots.set(p.k, {id: p.id, kind: ret, lo: 0, values: [defaults.get(ret)]})
  }
  if (j !== h.length || (!graph.size && (p.kind !== 'sub' || params.length))) bad(rows[p.line])
  if (rows[p.end].t.map(x => x.k).join(' ') !== 'end ' + p.kind) bad(rows[p.end])
  const unit = {p, code, slots, params}
  graph.set(id, unit)
  for (const r of rows)
    if (r.t[0]?.k === '#' || r.t.some(x => x.k === 'declare') || (r.t[0]?.k === 'option' && r.t[1]?.k !== 'explicit'))
      bad(r)
  function userType(name) {
    for (const [i, module] of modules.entries()) {
      if (module.kind !== 'Standard') continue
      const rows = a.rows[i]
      const at = rows.findIndex(
        row => /^((public|private) )?type /.test(row.t.map(x => x.k).join(' ') + ' ') && row.t.at(-1)?.k === name
      )
      if (at < 0) continue
      const end = rows.findIndex((row, j) => j > at && row.t[0]?.k === 'end' && row.t[1]?.k === 'type')
      if (end > at) return rows.slice(at + 1, end)
    }
    return null
  }
  function fieldsFor(type, r) {
    const matches = modules
      .map((m, i) => (m.kind === 'Class' && m.name.toLowerCase() === type.k ? i : -1))
      .filter(i => i >= 0)
    const declared = matches.length ? null : userType(type.k)
    if (matches.length !== 1 && !declared) bad(r, type)
    const fields = new Map()
    for (const row of declared ?? a.rows[matches[0]]) {
      const t = declared && row.t.length ? [{k: 'public'}, ...row.t] : row.t
      if (!t.length || t.map(x => x.k).join(' ') === 'option explicit') continue
      if (
        t.length !== 4 ||
        t[0].k !== 'public' ||
        t[1].type !== 'id' ||
        t[2].k !== 'as' ||
        !defaults.has(t[3].k) ||
        fields.has(t[1].k) ||
        ++budget.units > 8192
      )
        bad(row, t[0])
      fields.set(t[1].k, {kind: t[3].k, values: [defaults.get(t[3].k)]})
    }
    return fields
  }
  const statements = logicalLines(p, m, rows, bad)
  const withs = [],
    host = [
      'selection',
      'activecell',
      'worksheets',
      'sheets',
      'activesheet',
      'thisworkbook',
      'activeworkbook',
      'range',
      'cells',
      'font',
      'interior'
    ]
  addModuleScope({a, p, rows, statements, slots, bad})
  const labels = new Map()
  for (const r of statements) {
    try {
      if (r.t[0].k === 'label') {
        if (stack.length || labels.has(r.t[0].name)) bad(r, r.t[0])
        labels.set(r.t[0].name, code.length)
        continue
      }
      const t = r.t.flatMap((x, j) => {
        const y = r.t[j - 1]
        return x.k === '.' && (!y || y.line !== x.line || y.col + y.text.length < x.col || y.k === '(')
          ? [...(withs.at(-1) ?? bad(r, x)).map(z => ({...z, col: x.col, line: x.line})), x]
          : [x]
      })
      const cursor = {i: 0, multi: 0}
      const {
        isMatrix,
        element,
        peek,
        proc,
        qualified,
        sheetSource,
        call,
        isDict,
        entry,
        isMember,
        member,
        location,
        cell,
        isCell,
        expr,
        take,
        need,
        next,
        literal,
        emit
      } = createParser({a, modules, p, r, t, slots, code, graph, bad, compile, cursor})
      if (
        t[0].k === 'application' &&
        t[1]?.k === '.' &&
        ['screenupdating', 'enableevents', 'displayalerts', 'calculation', 'statusbar', 'cutcopymode'].includes(
          t[2]?.k
        ) &&
        t[3]?.k === '=' &&
        t.length === 5 &&
        (['true', 'false'].includes(t[4].k) || /^xl[a-z]+$/.test(t[4].k) || t[4].text.startsWith('"'))
      )
        continue
      if (t.length === 1 && t[0].k === 'doevents') continue
      if (t[0].k === 'with') {
        const prefix = t.slice(1)
        if (
          (!host.includes(prefix[0]?.k) && !['sheet', 'range'].includes(slots.get(prefix[0]?.k)?.kind)) ||
          prefix.some(z => z.type === 'id' && !host.includes(z.k) && !['sheet', 'range'].includes(slots.get(z.k)?.kind))
        )
          bad(r, t[0])
      }
      if (t[0].k === 'end' && t[1]?.k === 'with' && t.length === 2) {
        if (!withs.pop()) bad(r, t[0])
        continue
      }
      const rules = statementRules({
        isMatrix,
        element,
        userType,
        t,
        r,
        cursor,
        host,
        slots,
        a,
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
        stack,
        code,
        sheetSource,
        qualified,
        call,
        isDict,
        proc,
        p,
        fieldsFor,
        budget,
        entry,
        isMember,
        member,
        location
      })
      rules.find(rule => rule.when()).run()
      if (cursor.i !== t.length) bad(r, t[cursor.i])
      if (stack.at(-1)?.loop === 'select' && !stack.at(-1).seen && t[0].k !== 'select') bad(r, t[0])
      if (cursor.multi && !['assign', 'clear', 'load', 'dump'].includes(code.at(-1)?.op)) bad(r, t[0])
    } catch (error) {
      if (!graph.problems) throw error
      const followOn = ['end', 'next', 'loop', 'else', 'elseif', 'case', 'wend'].includes(r.t[0].k)
      ;(followOn ? graph.followOns : graph.problems).push(error.message)
    }
  }
  if (stack.length || withs.length) bad(rows[p.end])
  for (const c of code)
    if (c.label != null) {
      if (!labels.has(c.label)) bad(rows[p.end])
      c.to = labels.get(c.label)
    }
  return unit
}
