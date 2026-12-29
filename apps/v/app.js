import {enhance} from './choices.js'
import {Runtime} from '../../packages/kit-runtime/index.js'
import {zipFiles} from '../../packages/kit-io/index.js'
import {sample} from './sample.js'
import {blank} from '../../engines/vba/workbook.js'
import {snapshot} from './snapshot.js'
import {drawGrid} from './grid.js'
import {hash, observe, makeTest, readTest, mismatches, withInputs} from '../../engines/vba/bench.js'
import {rename, lex} from '../../engines/vba/analyze.js'
const $ = id => document.getElementById(id),
  esc = s =>
    String(s).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;')
const icon = n => `<i data-lucide="${n}"></i>`,
  icons = () => window.lucide?.createIcons(),
  btn = (id, ic, label = '', title = label) =>
    `<button id="${id}" title="${title}" aria-label="${title}">${icon(ic)}${label}</button>`
const rt = new Runtime(new URL('../../engines/vba/worker.js', import.meta.url)),
  dialog = $('dialog'),
  view = $('view'),
  tools = $('tools')
let project,
  a,
  mi = 0,
  line = 0,
  page = 'Inspector',
  mode = 'Source',
  rev = 0,
  toast,
  entry,
  paused,
  closed = new Set(),
  analysisTab = 'Findings'
const current = () => project.modules[mi],
  request = (operation, payload) => rt.request('v', rev, payload, {engine: 'vba', operation})
function modal(title, html) {
  $('heading').textContent = title
  $('content').innerHTML = html
  enhance(dialog)
  if (!dialog.open) dialog.showModal()
  icons()
}
function notice(s) {
  clearTimeout(toast)
  $('message').textContent = s
  $('message').hidden = false
  toast = setTimeout(() => ($('message').hidden = true), 3000)
}
$('close').onclick = () => dialog.close()
$('theme').value = document.documentElement.dataset.theme
enhance(document.querySelector('header'))
document.querySelector('kbd').textContent = /Mac|iPhone|iPad/.test(navigator.platform) ? '⌘ K' : 'Ctrl K'
$('help').onclick = () =>
  modal(
    'Quoin V',
    `<p>VBA inspector and sandbox · Independent software, not affiliated with Microsoft.</p><p>Files stay in this tab. Source analysis is partial. No clean report guarantees safety. Workbook macros never run. Only a small language subset is simulated on request for sample or standalone code.</p><p>Standard Office protection fields are refused even on many unlocked workbooks. Use authorized unlocked exports. No forms, system access, formula recalculation or workbook write-back.</p><p>Ctrl / ⌘ K · Search project<br>Click a bound name to see definitions and references.</p>`
  )
$('explore').onclick = () => document.body.classList.toggle('show')
$('open').onclick = () => {
  modal(
    'Open file',
    `<p>Select one workbook (.xlsm, .xlam, .xlsb) or one or more authorized source exports (.bas, .cls, .frm). Maximum 8 MiB.</p><p>Do not submit protected projects. If lock status cannot be verified, use unlocked exports.</p><h3>Source encoding</h3><select id="enc" aria-label="Source encoding"><option value="">Auto · ASCII or BOM</option><option>utf-8</option><option value="windows-1256">windows-1256 · Arabic</option><option>windows-1252</option><option>shift_jis</option><option>utf-16le</option></select><input aria-label="Select workbook or source files" id="files" type="file" multiple accept=".xlsm,.xlam,.xlsb,.bas,.cls,.frm"><button class="primary" id="load">Inspect files</button><button id="reset">Open sample project</button>`
  )
  $('load').onclick = () => {
    const files = [...$('files').files]
    if (files.length) load({files, encoding: $('enc').value})
  }
  $('reset').onclick = () => load({sample: sample()})
}
async function load(payload) {
  dialog.close()
  const version = ++rev
  notice('Reading project…')
  try {
    const result = await request('inspect', payload)
    if (rev !== version) return
    if (result.xml)
      try {
        result.book = snapshot(result.xml)
      } catch {
        result.snapshotWarning = 'Snapshot unavailable: unsupported worksheet XML.'
      }
    if (result.path && !result.xml) result.snapshotWarning = 'XLSB worksheet snapshots are not supported.'
    delete result.xml
    project = result
    a = result.a
    project.title = result.sample
      ? 'SalesReport.xlsm'
      : payload.files.length === 1
        ? payload.files[0].name
        : 'Source exports'
    project.book ??= blank()
    closed.clear()
    $('search').value = ''
    mi = line = 0
    entry = a.procs[0]?.id
    paused = null
    page = 'Inspector'
    mode = 'Source'
    analysisTab = 'Findings'
    render()
  } catch (e) {
    if (rev === version) modal('Inspection stopped', `<p>${esc(e.message || e)}</p><p>No changes applied.</p>`)
  } finally {
    if (rev === version) $('message').hidden = true
  }
}
function link(loc, label, ic = 'arrow-up-right', suffix = true) {
  return `<button class="row" data-go="${loc.mi}:${loc.line}">${icon(ic)}<span>${esc(label)}</span>${suffix ? `<small>L${loc.line + 1}</small>` : ''}</button>`
}
const kinds = {
  Standard: ['Modules', 'file-code-2'],
  Class: ['Class modules', 'box'],
  Document: ['Documents', 'sheet'],
  Form: ['Forms', 'panels-top-left']
}
function tree() {
  const q = $('search').value.trim().toLowerCase()
  let html = ''
  if (q) {
    let hits = []
    project.modules.forEach((m, i) => {
      m.raw.split(/\r\n|\r|\n/).forEach((s, j) => {
        if (s.toLowerCase().includes(q) && hits.length < 150)
          hits.push(
            `<button class="row" data-raw="${i}:${j}"><span>${esc(m.name + ' · ' + s.trim())}</span><small>R${j + 1}</small></button>`
          )
      })
    })
    html = `<h3>Raw matches · ${hits.length}${hits.length === 150 ? '+' : ''}</h3>` + hits.join('')
  } else {
    html = `<div class="file">${icon('file-spreadsheet')}<span>${esc(project.title)}</span>${project.sample ? '<small>Sample</small>' : ''}</div>`
    for (const [kind, [label, ic]] of Object.entries(kinds)) {
      const items = project.modules
        .map((m, i) =>
          m.kind === kind
            ? `<button class="row module ${mi === i ? 'chosen' : ''}" data-go="${i}:0">${icon(ic)}<span>${esc(m.name)}</span></button>`
            : ''
        )
        .filter(Boolean)
      if (items.length)
        html +=
          `<button class="group" data-kind="${kind}" aria-expanded="${!closed.has(kind)}">${icon(closed.has(kind) ? 'chevron-right' : 'chevron-down')}${icon('folder')}${label}<small>${items.length}</small></button>` +
          (closed.has(kind) ? '' : items.join(''))
    }
  }
  $('tree').innerHTML = html
  $('outline').innerHTML =
    `<h3>Procedure outline</h3>` +
    (a.procs
      .filter(d => d.mi === mi)
      .map(d => link(d, d.label, 'square-function'))
      .join('') || '<p>No procedures identified</p>')
  icons()
}
$('search').oninput = () => project && tree()
window.addEventListener('keydown', e => {
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k' && !dialog.open) {
    e.preventDefault()
    document.body.classList.add('show')
    $('search').focus()
  }
  if (e.key === 'Escape') document.body.classList.remove('show')
})
function finding(d) {
  return `<button class="finding" data-go="${d.mi}:${d.line}">${icon({'Object creation': 'box', 'Auto-run': 'zap', 'File access': 'file', Registry: 'database', Network: 'globe'}[d.label] || 'terminal')}<div><strong>${esc(d.label)}</strong><code>${esc(d.text)}</code><small>${esc(d.module)} · Ln ${d.line + 1}</small></div></button>`
}
function right() {
  $('right').innerHTML =
    `<h2>${icon('shield-alert')}Static findings <span class="count">${a.findings.length}</span></h2><p>Potential effects only. A clean report does not guarantee safety.</p>${a.findings.slice(0, 5).map(finding).join('')}<button class="review" id="review">Review analysis ${icon('arrow-right')}</button><section id="refs"><h2>${icon('library')}References <span class="count">${project.refs.length}</span></h2>${
      project.refs
        .slice(0, 20)
        .map(s => `<div class="row">${icon('book-open')}${esc(s)}</div>`)
        .join('') || '<p>No reference metadata available.</p>'
    }</section>`
  $('review').onclick = () => {
    analysisTab = 'Findings'
    switchPage('Analysis')
  }
}
function status() {
  const m = current(),
    eols = m.eols.map(x => (x === '\r\n' ? 'CRLF' : x === '\r' ? 'CR' : 'LF')).join('/')
  $('counts').textContent =
    `${project.modules.length} modules  ·  ${a.procs.length} procedures  ·  ${a.findings.length} findings`
  $('position').textContent = [page === 'Inspector' ? 'Ln ' + (line + 1) : page, m.encoding.toUpperCase(), eols]
    .filter(Boolean)
    .join('   ·   ')
}
function mark(n) {
  view.querySelector('.current')?.classList.remove('current')
  line = n
  $('l' + n)?.classList.add('current')
  status()
}
function inspect() {
  const m = current(),
    raw = mode === 'Raw',
    formatted = mode === 'Format',
    rows = a.rows[mi]
  tools.innerHTML = `<div class="title">${icon(kinds[m.kind][1])}<strong>${esc(m.name)}</strong><span>${m.kind}</span></div><div class="controls"><button id="source">Source</button><button id="raw">Raw</button><hr>${btn('format', 'align-left', '', 'Indent preview')}${btn('rename', 'text-cursor-input', '', 'Rename local')}${btn('copy', 'copy', '', 'Copy view')}</div>`
  const lines = raw ? m.raw.split(/\r\n|\r|\n/) : formatted ? rows.map(r => r.formatted) : m.visible
  view.innerHTML =
    '<div id="code">' +
    lines
      .map((s, n) => {
        let out = '',
          pos = 0
        for (const t of mode === 'Source' ? rows[n].tokens : lex(s)) {
          out +=
            esc(s.slice(pos, t.col)) +
            `<span class="${t.type}"${t.def != null ? ` data-def="${t.def}"` : ''}>${esc(t.text)}</span>`
          pos = t.col + t.text.length
        }
        return `<div class="codeLine" id="l${n}" data-line="${n}"><span class="ln">${n + 1}</span>${out + esc(s.slice(pos))}</div>`
      })
      .join('') +
    '</div>'
  $(mode.toLowerCase()).classList.add('active')
  mark(line)
  view.scrollTop = Math.max(0, ($('l' + line)?.offsetTop || 0) - 120)
  for (const next of ['Source', 'Raw', 'Format'])
    $(next.toLowerCase()).onclick = () => {
      if ((next === 'Raw') !== raw) line = raw ? (m.map[line] || 1) - 1 : Math.max(0, m.map.indexOf(line + 1))
      mode = next
      inspect()
      icons()
      if (formatted !== (mode === 'Format') && mode === 'Format') notice('Indent preview only · originals unchanged')
    }
  $('copy').onclick = async () => {
    try {
      await navigator.clipboard.writeText(raw ? m.raw : lines.join(m.eols[0] || '\n'))
      notice('Copied view')
    } catch {
      notice('Clipboard unavailable · select text to copy')
    }
  }
  $('rename').onclick = () => {
    const choices = a.defs.filter(x => x.kind === 'variable' && x.scope != null && x.mi === mi)
    if (!choices.length) return notice('No local variables identified')
    modal(
      'Rename local',
      `<p>Only simple scalar procedures. Rewrites a separate UTF-8 copy, never the input.</p><select id="symbol" aria-label="Local variable">${choices.map(x => `<option value="${x.id}">${esc(a.defs[x.scope].label + ' · ' + x.label)}</option>`).join('')}</select><input aria-label="New name" id="newname" placeholder="vNewName"><button id="preview" class="primary">Check and preview</button><div id="patch"></div>`
    )
    $('preview').onclick = () => {
      try {
        const changed = rename(a, m, a.defs[+$('symbol').value], $('newname').value)
        const text = m.raw
          .split(/(\r\n|\r|\n)/)
          .map((s, i) => (i % 2 ? s : m.map[i / 2] ? changed[m.map[i / 2] - 1] : s))
          .join('')
        $('patch').innerHTML = `<pre>${esc(text)}</pre><button id="savecopy">Download preview</button>`
        $('savecopy').onclick = () => save(new Blob(['\ufeff', text]), 'renamed.' + ext(m))
      } catch (e) {
        $('patch').textContent = e.message
      }
    }
  }
}
function analysis() {
  const tabs = {Findings: a.findings, Diagnostics: a.lint, Symbols: a.defs, Calls: a.calls, References: project.refs}
  tools.innerHTML = Object.entries(tabs)
    .map(([k, v]) => `<button data-tab="${k}" class="${k === analysisTab ? 'active' : ''}">${k} ${v.length}</button>`)
    .join('')
  const data = tabs[analysisTab]
  view.innerHTML =
    `<div class="panel"><h2>${analysisTab}</h2><p>Partial static review · unresolved members are not confirmed targets. No safety guarantee.</p>` +
    (data
      .slice(0, 500)
      .map(d =>
        typeof d === 'string'
          ? `<p>${esc(d)}</p>`
          : d.id != null && analysisTab === 'Symbols'
            ? `<button data-def="${d.id}" class="row">${esc(d.label + ' · ' + d.kind + ' · ' + d.access)}<small>${d.refs.length} refs</small></button>`
            : link(
                d,
                project.modules[d.mi].name + ':' + (d.col + 1 || 1) + ' · ' + d.label + (d.text ? ' · ' + d.text : '')
              )
      )
      .join('') || '<p>No entries identified.</p>') +
    (data.length > 500 ? '<p>First 500 shown.</p>' : '') +
    '</div>'
}
function sandbox() {
  tools.innerHTML = `<div class="title">${icon('box')}Virtual workbook</div>`
  const book = project.book
  view.innerHTML = `<div class="panel"><p>${project.path ? 'A virtual copy of your workbook. The file is never changed.' : project.sample ? 'Synthetic fixture.' : 'Standalone source · blank virtual workbook.'} Explicit simulation only. No host access or recalculation. Every run starts with a fresh copy.</p><div class="line2"><select id="entry" aria-label="Procedure">${a.procs.map(d => `<option value="${d.id}" ${entry === d.id ? 'selected' : ''}>${esc(project.modules[d.mi].name + '.' + d.label)}</option>`).join('')}</select>${btn('check', 'list-checks', 'Preflight')}<button class="primary" id="simulate">${icon('play')}Simulate</button>${btn('step', 'step-forward', 'Step')}${btn('stop', 'square', 'Stop')}</div><div id="result" aria-live="polite"></div><h2>Snapshot${project.snapshotWarning ? ' unavailable' : ' · ' + esc(book.active) + ' (active)'}</h2><p>${esc(project.snapshotWarning || 'Sparse addresses · absent coordinates are blank. First 100 stored cells per sheet.')}</p><div id="grid"></div></div>`
  enhance(view)
  let chosen
  const workbook = () => withInputs({...book, active: chosen ?? book.active}, $('inputs')?.value ?? '')
  const pick = name => {
    chosen = name
    paused = last = null
    drawGrid($('grid'), {...book, active: name}, [], pick)
  }
  if (!project.snapshotWarning) drawGrid($('grid'), book, [], pick)
  view
    .querySelector('.line2')
    .insertAdjacentHTML(
      'beforeend',
      btn('savetest', 'save', 'Save test') +
        btn('loadtest', 'flask-conical', 'Run test') +
        '<input type="file" id="testfile" accept=".json" hidden><textarea id="inputs" class="cells" rows="3" spellcheck="false" aria-label="Input cells" placeholder="Input cells, one per line: A1=5 or Sheet1!B2=text"></textarea><input id="breakline" class="cells" aria-label="Pause at line" placeholder="Pause at lines, e.g. 12, Utilities:4"><input id="answers" class="cells" aria-label="Dialog answers" placeholder="Answers for InputBox and MsgBox in order, separated by |"><input id="today" class="cells" aria-label="Today’s date" placeholder="Today’s date for Date and Now, yyyy-mm-dd">'
    )
  function dialogAnswers() {
    return $('answers').value ? $('answers').value.split('|') : []
  }
  function breakpoints() {
    return $('breakline')
      .value.split(',')
      .map(part => /^(?:(.+):)?(\d+)$/.exec(part.trim()))
      .filter(Boolean)
      .map(([, name, line]) => ({
        mi: name ? project.modules.findIndex(x => x.name === name.trim()) : a.defs[entry].mi,
        line: +line
      }))
  }
  let ticket = 0,
    last = null
  const where = message => {
    const m = / at ([^:]+):(\d+):\d+/.exec(message || ''),
      mi = m ? project.modules.findIndex(x => x.name === m[1]) : -1
    return mi < 0 ? '' : link({mi, line: +m[2] - 1}, 'Open ' + m[1])
  }
  const cell = v =>
    `<span class="typed">${esc(v.type)}</span> ${esc(typeof v.value === 'boolean' ? (v.value ? 'True' : 'False') : (v.value ?? ''))}${v.formula != null ? ' · =' + esc(v.formula) : ''}`
  const table = rows =>
    `<div class="scroll"><table><thead><tr><th>Cell</th><th>Before</th><th>After</th><th>Line</th></tr></thead><tbody>${rows
      .slice(0, 150)
      .map(
        x =>
          `<tr><td>${esc(x.name + '!' + x.ref)}</td><td>${cell(x.before)}</td><td>${cell(x.after)}</td><td><button data-go="${x.span.mi}:${x.span.line - 1}">L${x.span.line}</button></td></tr>`
      )
      .join('')}</tbody></table></div>${rows.length > 150 ? '<p>First 150 shown. Full list in run data.</p>' : ''}`
  function busy(value) {
    $('check').disabled =
      $('simulate').disabled =
      $('step').disabled =
        value || !!project.snapshotWarning || entry == null
    $('stop').disabled = !value && !paused
    $('loadtest').disabled = value || !!project.snapshotWarning
    $('savetest').disabled = value || !last
  }
  $('check').onclick = async () => {
    const active = ++ticket,
      target = $('result')
    paused = null
    busy(true)
    target.textContent = 'Checking procedure…'
    try {
      const report = await request('preflight', {modules: project.modules, id: entry})
      if (active !== ticket || !target.isConnected) return
      target.innerHTML =
        `<h2>Preflight · ${report.refusal ? 'Refused' : 'Accepted'}</h2><p>${esc(report.entry)} · No statements executed.</p><p>${esc(report.refusal || 'Accepted by the subset compiler. Runtime values and limits still apply.')}</p>${where(report.refusal)}${(
          report.refusals ?? []
        )
          .slice(1)
          .map(x => `<p>${esc(x)}</p>${where(x)}`)
          .join(
            ''
          )}<h3>Member candidates · ${report.members.length}</h3><p>Selected procedure only. Signature hints are not binding guarantees.</p>` +
        report.members
          .slice(0, 150)
          .map(x => link(x, x.label + ' · ' + x.signature + ' · ' + x.source))
          .join('') +
        (report.members.length > 150 ? '<p>First 150 shown.</p>' : '')
      icons()
    } catch (e) {
      if (active === ticket) target.textContent = e.message
    } finally {
      if (active === ticket && target.isConnected) busy(false)
    }
  }
  $('entry').onchange = () => {
    ticket++
    rt.cancel()
    entry = +$('entry').value
    paused = last = null
    busy(false)
    $('result').replaceChildren()
  }
  busy(false)
  $('stop').onclick = () => {
    ticket++
    rt.cancel()
    paused = null
    busy(false)
    $('result').textContent = 'Cancelled · zero committed changes'
  }
  async function run(step) {
    const active = ++ticket,
      target = $('result')
    busy(true)
    target.textContent = 'Checking supported nodes…'
    try {
      const result = await request('simulate', {
        modules: project.modules,
        id: entry,
        answers: dialogAnswers(),
        today: $('today').value.trim(),
        snapshot: workbook(),
        breakAt: step ? null : breakpoints(),
        after: paused?.steps ?? -1,
        pauseAt: step ? (paused?.steps ?? -1) + 1 : null
      })
      if (active !== ticket || !target.isConnected) return
      if (!project.snapshotWarning) drawGrid($('grid'), workbook(), result.diff, pick)
      paused = result.status === 'Paused' ? result : null
      last = paused ? null : {result}
      const summary = paused
        ? 'Paused before line ' + result.span.line
        : `Complete · ${result.diff.length} net changes · ${result.history.length} writes`
      target.innerHTML = `<h2>${summary}</h2>${paused ? link({...result.span, line: result.span.line - 1}, result.frame + ' · Open source') + '<h3>Locals</h3><pre>' + esc(JSON.stringify(result.locals, null, 2)) + '</pre>' : (result.diff.length ? table(result.diff) : '<p>No net cell changes.</p>') + (result.history.length ? `<details><summary>Write journal · ${result.history.length}</summary>${table(result.history)}</details>` : '')}${
        result.output.length
          ? '<h3>Debug output</h3>' +
            result.output
              .slice(0, 100)
              .map(x => `<p>${cell(x)}</p>`)
              .join('')
          : ''
      }<details><summary>Run data · ${result.steps} steps</summary><pre>${esc(JSON.stringify(result, null, 2))}</pre></details>`
      icons()
    } catch (e) {
      if (active !== ticket || !target.isConnected) return
      paused = null
      last = {error: String(e.message || e)}
      target.innerHTML = `<p>${esc(last.error)} · zero committed changes</p>${where(last.error)}`
      if (/^No answer left for msgbox/.test(last.error)) {
        target.insertAdjacentHTML(
          'beforeend',
          ['Yes', 'No'].map(x => `<button class="row" data-answer="${x}">Answer ${x} and run</button>`).join('')
        )
        for (const button of target.querySelectorAll('[data-answer]'))
          button.onclick = () => {
            $('answers').value = [$('answers').value, button.dataset.answer].filter(Boolean).join('|')
            run(false)
          }
      }
      icons()
    } finally {
      if (active === ticket && target.isConnected) {
        busy(false)
        const lines = [...new Set(last?.result?.skipped?.map(x => x.line))]
        const used = [...new Set(last?.result?.approximated?.map(x => x.line))]
        if (used.length)
          target.insertAdjacentHTML(
            'afterbegin',
            `<p>UsedRange was estimated from filled cells; Excel also counts formatted ones · lines ${used.join(', ')}</p>`
          )
        if (lines.length)
          target.insertAdjacentHTML(
            'afterbegin',
            `<p>Skipped (formatting, printing or saving; no effect on cell values) · lines ${lines.join(', ')}</p>`
          )
      }
    }
  }
  $('savetest').onclick = async () => {
    const d = a.defs[entry],
      name = project.modules[d.mi].name,
      test = await makeTest(project.modules, name, d.label, workbook(), last)
    test.answers = dialogAnswers()
    test.today = $('today').value.trim()
    save(new Blob([JSON.stringify(test, null, 2)], {type: 'application/json'}), name + '.' + d.label + '.test.json')
    notice('Test includes the input cell values')
  }
  $('loadtest').onclick = () => $('testfile').click()
  $('testfile').onchange = async () => {
    const file = $('testfile').files[0],
      active = ++ticket,
      target = $('result')
    $('testfile').value = ''
    if (!file) return
    paused = null
    busy(true)
    try {
      const test = readTest(await file.text()),
        d = a.procs.find(x => x.label === test.procedure && project.modules[x.mi].name === test.module)
      if (!d) throw Error('No procedure ' + test.module + '.' + test.procedure + ' in this project')
      let outcome
      try {
        outcome = {
          result: await request('simulate', {
            modules: project.modules,
            id: d.id,
            snapshot: test.book,
            answers: test.answers ?? [],
            today: test.today ?? ''
          })
        }
      } catch (e) {
        outcome = {error: String(e.message || e)}
      }
      const failed = mismatches(test.expected, observe(outcome)),
        changed = test.source !== (await hash(project.modules))
      if (active === ticket && target.isConnected)
        target.innerHTML =
          `<h2>Test ${failed.length ? 'Failed' : 'Passed'}</h2><p>${esc(test.module + '.' + test.procedure)}${changed ? ' · source changed since the test was saved' : ''}</p>` +
          failed.map(x => `<pre>${esc(x)}</pre>`).join('')
    } catch (e) {
      if (active === ticket) target.textContent = e.message
    } finally {
      if (active === ticket && target.isConnected) busy(false)
    }
  }
  $('simulate').onclick = () => run(false)
  $('step').onclick = () => run(true)
}
function render() {
  tree()
  right()
  document.querySelectorAll('[data-page]').forEach(b => b.setAttribute('aria-current', b.dataset.page === page))
  view.scrollTop = view.scrollLeft = 0
  if (page === 'Inspector') inspect()
  else if (page === 'Analysis') analysis()
  else sandbox()
  status()
  icons()
}
function switchPage(next) {
  if (!project) return
  rt.cancel()
  paused = null
  page = next
  document.body.classList.remove('show')
  render()
}
document.addEventListener('click', e => {
  const el = e.target.closest('[data-go],[data-raw],[data-kind],[data-page],[data-tab],[data-def],[data-line]')
  if (!el || !project) return
  const d = el.dataset
  if (d.page) switchPage(d.page)
  if (d.kind) {
    closed.has(d.kind) ? closed.delete(d.kind) : closed.add(d.kind)
    tree()
  }
  if (d.go || d.raw) {
    dialog.close()
    ;[mi, line] = (d.go || d.raw).split(':').map(Number)
    mode = d.raw ? 'Raw' : 'Source'
    $('search').value = ''
    closed.delete(current().kind)
    switchPage('Inspector')
  }
  if (d.line) mark(+d.line)
  if (d.tab) {
    analysisTab = d.tab
    analysis()
    icons()
  }
  if (d.def) {
    const x = a.defs[+d.def]
    modal(
      x.label,
      link(x, `Definition · ${project.modules[x.mi].name}`) +
        `<p>${x.refs.length} bound references</p>` +
        x.refs
          .slice(0, 200)
          .map(r => link(r, project.modules[r.mi].name + ' · col ' + (r.col + 1)))
          .join('')
    )
  }
})
$('info').onclick = () => {
  if (project) {
    const m = current()
    modal(
      'Project details',
      `<p>${esc(project.title)} · ${project.sample ? 'Synthetic sample' : esc(project.path || 'Standalone exports')}</p><p>${esc(m.path)} · ${m.bytes.length} bytes · offset ${m.offset} · ${esc(m.encoding)}</p><p>${m.map.length} raw lines · ${m.visible.length} visible. The ZIP manifest includes raw-to-visible mapping. R = raw line, L = visible line.</p>`
    )
  }
}
function save(blob, name) {
  const el = document.createElement('a')
  el.href = URL.createObjectURL(blob)
  el.download = name
  el.click()
  setTimeout(() => URL.revokeObjectURL(el.href), 30000)
}
function ext(m) {
  return m.kind === 'Standard' ? 'bas' : m.kind === 'Form' ? 'frm' : 'cls'
}
$('export').onclick = () => {
  if (!project) return
  try {
    const files = new Map(),
      modules = project.modules.map(({bytes, raw, visible, ...m}, i) => {
        const file = `${i + 1}_${m.name.replace(/[^\w-]/g, '_').slice(0, 80)}.${ext(m)}`
        files.set(file, bytes)
        return {...m, file}
      })
    files.set(
      'manifest.json',
      JSON.stringify(
        {project: project.title, part: project.path, sample: !!project.sample, modules, refs: project.refs},
        null,
        2
      )
    )
    save(zipFiles(files, 16777216), 'quoin-v-modules.zip')
  } catch (e) {
    notice(e.message)
  }
}
icons()
load({sample: sample()})
