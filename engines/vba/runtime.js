import {empty, VirtualBook} from './workbook.js'
import {copy} from './values.js'

import {compile} from './compiler.js'
import {createEvaluator} from './evaluator.js'
import {createOperations} from './operations.js'
const controls = ['for', 'next', 'if', 'select']
function recover(error, c, flow, run, procedure) {
  if (error.pause) throw error
  run.raised = error.text ? {number: error.number, text: error.text} : null
  if (flow.handler != null && !flow.active && error.number) {
    run.err = error.number
    flow.active = true
    flow.failed = flow.pc
    flow.pc = flow.handler
    return
  }
  const control = controls.includes(c.op)
  if (flow.resume && error.number && !control) run.err = error.number
  else {
    if (!error.at) {
      error.message += ` at ${procedure.label}:${c.span.line}:${c.span.col}–${c.span.end}`
      error.at = true
    }
    if (flow.resume && control) error.number = undefined
    throw error
  }
  flow.pc++
}
function createRun(snapshot) {
  const run = {
    book: new VirtualBook(snapshot),
    output: [],
    skipped: [],
    approximated: [],
    globals: new Map(),
    added: new Set(),
    steps: 0,
    used: 0,
    err: 0,
    current: undefined,
    account(value) {
      run.used += 32 + (typeof value.value === 'string' ? value.value.length * 2 : 0)
      if (run.used > 16777216) throw Error('Memory budget')
      return value
    }
  }
  return run
}
function createFrame(slots, bound, globals) {
  const frame = new Map(
    [...slots].map(([name, slot]) => {
      if (!slot.global) return [name, copy(slot)]
      if (!globals.has(slot.id)) globals.set(slot.id, copy(slot))
      return [name, globals.get(slot.id)]
    })
  )
  for (const [name, slot] of bound) frame.set(name, slot)
  return frame
}
function paused(run, c, procedure, frame) {
  const locals = [...frame].map(([name, slot]) => [name, slot.fields ? Object.fromEntries(slot.fields) : slot])
  return {
    status: 'Paused',
    span: c.span,
    frame: procedure.label,
    steps: run.steps,
    locals: Object.fromEntries(locals),
    err: run.err,
    output: run.output
  }
}
export function simulate({modules, id, snapshot, pauseAt, breakAt, after = -1, answers = [], today = ''}) {
  const root = compile(modules, id)
  const run = createRun(snapshot)
  run.answers = [...answers]
  run.tables = structuredClone(snapshot.tables ?? [])
  run.codeNames = snapshot.codeNames ?? new Map()
  run.today = today
  function invoke({p, code, slots}, bound, depth) {
    if (depth > 64) throw Error('Stack limit')
    const frame = createFrame(slots, bound, run.globals)
    const limits = []
    const flow = {pc: 0, resume: false, handler: null, active: false, failed: 0}
    const evaluator = createEvaluator({run, frame, limits, depth, invoke})
    const execute = createOperations({run, frame, limits, code, flow, evaluator})
    while (flow.pc < code.length) {
      const c = code[flow.pc]
      run.current = c.span
      const atBreak = run.steps > after && breakAt?.some(at => c.span.mi === at.mi && c.span.line === at.line)
      if (run.steps === pauseAt || atBreak) throw {pause: paused(run, c, p, frame)}
      try {
        if (++run.steps > 100000) throw Error('Step budget')
        if (execute(c) === 'exit') break
        flow.pc++
      } catch (error) {
        recover(error, c, flow, run, p)
      }
    }
    return p.kind === 'function' ? frame.get(p.k).values[0] : empty
  }
  try {
    invoke(root, [], 0)
  } catch (error) {
    if (error.pause) return error.pause
    throw error
  }
  const {approximated, skipped, steps, output, err, book} = run
  return {status: 'Complete', approximated, skipped, steps, output, err, diff: book.diff(), history: book.history}
}
