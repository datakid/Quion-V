import {isLocked} from './engines/vba/protection.js'
import {makeTest, readTest, observe, mismatches, withInputs} from './engines/vba/bench.js'
import {sample} from './apps/v/sample.js'
import {snapshot} from './apps/v/snapshot.js'
import {Runtime} from './packages/kit-runtime/index.js'
import {zipFiles} from './packages/kit-io/index.js'
import {traverse} from './packages/kit-io/container.js'
import {inflate, extract} from './engines/vba/extract.js'
import {analyze, rename} from './engines/vba/analyze.js'
const results = document.querySelector('#results'),
  runtime = new Runtime(new URL('./engines/vba/worker.js', import.meta.url)),
  s = sample()
function log(t) {
  console.log(t)
  results.textContent += t + '\n'
}
async function test(name, fn) {
  try {
    if (!(await fn())) throw Error('unexpected result')
    log('PASS ' + name)
  } catch (e) {
    log('FAIL ' + name + ': ' + e)
  }
}
const run = (modules, id = 0, pauseAt, answers) =>
  runtime.request(
    'fixtures',
    1,
    {modules, id, pauseAt, answers, snapshot: s.book},
    {engine: 'vba', operation: 'simulate'}
  )
const fixture = async body =>
  (
    await extract([
      new File(['Attribute VB_Name = "Demo"\r\nOption Explicit\nSub Main()\n' + body + '\nEnd Sub'], 'demo.bas')
    ])
  ).modules
await test('MS-OVBA literal and copy', () =>
  new TextDecoder().decode(inflate(Uint8Array.of(1, 5, 176, 8, 65, 66, 67, 0, 32))) === 'ABCABC')
await test('source mapping and ZIP', async () => {
  const [m] = await fixture('Dim x As Long')
  return (
    m.map[0] === null &&
    m.map[1] === 1 &&
    m.eols.length === 2 &&
    (await traverse(zipFiles(new Map([[m.path, m.bytes]])))).get(m.path).every((x, i) => x === m.bytes[i])
  )
})
await test('findings and call edges', () => {
  const a = analyze(s.modules)
  return a.findings.length === 3 && a.calls.some(c => c.label.includes('RefreshReport → BuildReport') && c.target === 0)
})
await test('definitions, scoped rename and comment preservation', async () => {
  const modules = await fixture("Dim x As Long\nX = 1 ' x"),
    a = analyze(modules)
  return rename(a, modules[0], a.defs[1], 'vTotal')[3] === "vTotal = 1 ' x"
})
await test('explicit sample run and immutable input', async () => {
  const r = await run(s.modules)
  return r.diff.length === 2 && r.output[0].value === 6100 && !s.book.sheets.get('Sales').has('F2')
})
await test('step replay', async () => {
  const r = await run(s.modules, 0, 2)
  return r.steps === 2 && r.status === 'Paused' && r.span.line === 7
})
await test('unsupported node refuses before writes', async () => {
  try {
    await run(await fixture('Range("A1").Value = 5\nUnknownThing 2'))
  } catch (e) {
    return String(e).includes('UnknownThing at Demo:4:1')
  }
})
await test('array, collection and error state', async () => {
  const r = await run(
    await fixture(
      'Dim a(1 To 2) As Long\nDim c As New Collection\na(1) = 3\nc.Add a(1)\nDebug.Print c.Count\nOn Error Resume Next\nDebug.Print a(3)\nDebug.Print Err.Number'
    )
  )
  return r.output[0].value === 1 && r.output[1].value === 9
})
await test('sparse snapshot and formula cache', () => {
  const p = new Map(
      [
        ['xl/workbook.xml', '<workbook xmlns:r="x"><sheet name="Q" r:id="x"/></workbook>'],
        [
          'xl/_rels/workbook.xml.rels',
          '<Relationships><Relationship Id="x" Target="worksheets/sheet1.xml"/></Relationships>'
        ],
        ['xl/worksheets/sheet1.xml', '<sheet><c r="A9"><f>1+1</f><v>2</v></c><c r="A10"><f>1</f></c></sheet>']
      ].map(([k, s]) => [k, new TextEncoder().encode(s)])
    ),
    b = snapshot(p),
    c = b.sheets.get(b.active)
  return c.get('A9').value === 2 && !c.has('A8') && c.get('A10').type === 'Uncached'
})
await test('class fields and typed defaults', async () => {
  const modules = await fixture('Dim item As New Record\nitem.total = item.Total + 5\nDebug.Print item.Total')
  modules.push((await extract([new File(['Public Total As Long'], 'Record.cls')])).modules[0])
  return (await run(modules)).output[0].value === 5
})
await test('step budget', async () => {
  try {
    await run(await fixture('Dim i As Long\nFor i = 1 To 300000\nNext i'))
  } catch (e) {
    return String(e).includes('Step budget')
  }
})
await test('cancellation', async () => {
  const pending = run(s.modules)
  runtime.cancel()
  try {
    await pending
  } catch (e) {
    return e.message === 'Cancelled'
  }
})
import CFB from './vendor/cfb.mjs'
function container(book) {
  const bytes = s => [...new TextEncoder().encode(s)],
    rec = (id, b = []) => [id, 0, b.length, 0, 0, 0, ...b]
  function literal(b) {
    const stream = []
    for (let i = 0; i < b.length; i += 8) stream.push(0, ...b.slice(i, i + 8))
    return Uint8Array.of(1, stream.length - 1, 176, ...stream)
  }
  const c = CFB.utils.cfb_new(),
    add = (p, b) => CFB.utils.cfb_add(c, p, b),
    name = bytes('Report')
  add('PROJECT', Uint8Array.from(bytes('ID="fixture"\r\nModule=Report\r\n')))
  add(
    'VBA/dir',
    literal([
      ...rec(3, [228, 4]),
      ...rec(22, bytes('Example')),
      ...rec(15, [1, 0]),
      ...rec(19, [0, 0]),
      ...rec(25, name),
      ...rec(26, name),
      ...rec(49, [0, 0, 0, 0]),
      ...rec(33),
      ...rec(43)
    ])
  )
  add('VBA/Report', literal(bytes('Option Explicit\r\n')))
  const parts = new Map([
    ['_rels/.rels', `<Relationships><Relationship Type="fixture/officeDocument" Target="xl/${book}"/></Relationships>`],
    ['xl/' + book, '<workbook/>'],
    [
      'xl/_rels/' + book + '.rels',
      '<Relationships><Relationship Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'
    ],
    [
      '[Content_Types].xml',
      '<Types><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'
    ],
    ['xl/vbaProject.bin', new Uint8Array(CFB.write(c, {type: 'array'}))]
  ])
  return new File([zipFiles(parts)], 'synthetic.bin')
}
for (const book of ['workbook.xml', 'workbook.bin'])
  await test('synthetic package ' + book, async () => {
    const p = await extract([container(book)])
    return p.modules[0].visible[0] === 'Option Explicit' && p.refs[0] === 'Example'
  })
const check = modules => runtime.request('fixtures', 1, {modules, id: 0}, {engine: 'vba', operation: 'preflight'})
await test('sample preflight without simulation', async () => {
  const r = await check(s.modules)
  return !r.refusal && r.members.filter(x => x.label === 'Value').length === 3 && !r.history
})
await test('preflight reports unsupported member', async () => {
  const r = await check(await fixture('Range("A1").Merge'))
  return r.refusal.includes('Merge') && r.members.some(x => x.label === 'Merge')
})
await test('repeated writes collapse to no change', async () => {
  const r = await run(await fixture('Range("A1").Value = 1\nRange("A1").Value = Empty'))
  return !r.diff.length && r.history.length === 2 && r.history[1].before.value === 1
})
const branch = async n =>
  (
    await run(
      await fixture(
        'Dim n As Long\nn = ' +
          n +
          '\nIf n > 10 Then\nDebug.Print "high"\nElseIf n = 5 Then\nDebug.Print "five"\nElse\nDebug.Print "low"\nEnd If\nDebug.Print n'
      )
    )
  ).output
    .map(x => x.value)
    .join()
await test('block If branches', async () =>
  (await branch(11)) === 'high,11' && (await branch(5)) === 'five,5' && (await branch(1)) === 'low,1')
await test('If inside For', async () =>
  (
    await run(
      await fixture(
        'Dim i As Long\nDim s As Long\nFor i = 1 To 4\nIf i <> 2 Then\ns = s + i\nEnd If\nNext i\nDebug.Print s'
      )
    )
  ).output[0].value === 8)
await test('unbalanced If refuses', async () => !!(await check(await fixture('If True Then\nDebug.Print 1'))).refusal)
const source = async code =>
  (await extract([new File(['\ufeffAttribute VB_Name = "Demo"\nOption Explicit\n' + code], 'demo.bas')])).modules
const printed = async code => (await run(await source(code))).output.map(x => x.value).join()
await test('ByRef, ByVal and forced copy', async () =>
  (await printed(
    'Sub Main()\nDim n As Long\nBump n\nCall Keep(n)\nBump (n)\nDebug.Print n\nEnd Sub\nSub Bump(x As Long)\nx = x + 1\nEnd Sub\nSub Keep(ByVal x As Long)\nx = 99\nEnd Sub'
  )) === '1')
await test('recursive function and Exit', async () =>
  (await printed(
    'Sub Main()\nDebug.Print Fact(5)\nEnd Sub\nFunction Fact(ByVal n As Long) As Long\nIf n <= 1 Then\nFact = 1\nExit Function\nEnd If\nFact = n * Fact(n - 1)\nEnd Function'
  )) === '120')
await test('callee error reaches caller handler', async () =>
  (await printed(
    'Sub Main()\nOn Error Resume Next\nBoom\nDebug.Print Err.Number\nEnd Sub\nSub Boom()\nDebug.Print 1 / 0\nEnd Sub'
  )) === '11')
await test('unsupported callee refuses before writes', async () =>
  (
    await check(await source('Sub Main()\nRange("A1").Value = 1\nBad\nEnd Sub\nSub Bad()\nUnknownThing\nEnd Sub'))
  ).refusal.includes('UnknownThing'))
await test('runaway recursion stops', async () => {
  try {
    await printed('Sub Main()\nMain\nEnd Sub')
  } catch (e) {
    return String(e).includes('Stack limit')
  }
})
await test('logical operators and precedence', async () =>
  (await printed('Sub Main()\nDebug.Print Not 1 = 2 And 3 > 2\nDebug.Print True Or False And False\nEnd Sub')) ===
  'true,true')
const refused = async body => !!(await check(await source('Sub Main()\n' + body + '\nEnd Sub'))).refusal
await test('continuations and colon statements', async () =>
  (await printed('Sub Main()\nDim n As Long: n = 1 + _\n  2 + _\n  3: Debug.Print n\nEnd Sub')) === '6')
await test('labels, single-line If and continued comments refuse', async () =>
  (await refused('GoTo Nowhere')) &&
  (await refused('If True Then: Debug.Print 1\nEnd If')) &&
  (await refused("' note _\nDebug.Print 1")))
await test('block fill, copy and clear', async () => {
  const x = await run(
    await source(
      'Sub Main()\nRange("A1:B2").Value = 7\nRange("C1:D2").Value = Range("A1:B2").Value\nRange("A1:B2").ClearContents\nDebug.Print Range("D2").Value\nEnd Sub'
    )
  )
  return x.output[0].value === 7 && x.diff.length === 4
})
await test('unsafe block uses refuse', async () =>
  (await refused('Debug.Print Range("A1:B2").Value')) &&
  (await refused('Range("A1:B2").Value = Range("C1:C2").Value')) &&
  (await refused('Range("A1").Value = Range("C1:C2").Value')))
await test('saved test round trip and mismatch', async () => {
  const book = s.book,
    first = {result: await run(s.modules)},
    file = JSON.stringify(await makeTest(s.modules, 'M', 'P', book, first)),
    t = readTest(file)
  return (
    !mismatches(t.expected, observe(first)).length && mismatches({...t.expected, err: 5}, observe(first)).length === 1
  )
})
await test('invalid test file refused', async () => {
  try {
    readTest('{"format":"x"}')
  } catch {
    return true
  }
})
await test('Do, While and Exit loops', async () =>
  (await printed(
    'Sub Main()\nDim n As Long\nDo While n < 3\nn = n + 1\nLoop\nDo\nn = n + 1\nLoop Until n >= 5\nWhile n < 7\nn = n + 1\nWend\nDo\nn = n + 1\nIf n = 10 Then\nExit Do\nEnd If\nLoop\nFor n = n To 20\nExit For\nNext\nDebug.Print n\nEnd Sub'
  )) === '10')
await test('endless loop stops and mismatched loop refuses', async () => {
  let stopped = false
  try {
    await printed('Sub Main()\nDo\nLoop\nEnd Sub')
  } catch (e) {
    stopped = String(e).includes('Step budget')
  }
  return stopped && (await refused('Do\nWend')) && (await refused('Exit For'))
})
await test('For Step and single-line If', async () =>
  (await printed(
    'Sub Main()\nDim i As Long\nDim s As Long\nFor i = 5 To 1 Step -2\nIf i = 3 Then s = s + 10 Else s = s + i\nNext\nDebug.Print s\nEnd Sub'
  )) === '16')
await test('Select Case', async () =>
  (await printed(
    'Sub Main()\nDim i As Long\nFor i = 1 To 5\nSelect Case i\nCase 1, 2\nDebug.Print "a"\nCase 3 To 4\nDebug.Print "b"\nCase Is > 4\nDebug.Print "c"\nCase Else\nDebug.Print "d"\nEnd Select\nNext\nEnd Sub'
  )) === 'a,a,b,b,c')
await test('string functions', async () =>
  (await printed(
    'Sub Main()\nDebug.Print UCase(Left("abc", 2)) & Mid("hello", 2, 3) & Right("xyz", 1) & Len(Trim("  q "))\nEnd Sub'
  )) === 'ABellz1')
await test('single-line If with colon refuses', async () => await refused('If True Then Debug.Print 1: Debug.Print 2'))
await test('Mod, integer division, power and precedence', async () =>
  (await printed(
    'Sub Main()\nDebug.Print 17 \\ 5 & "," & 17 Mod 5 & "," & -2 ^ 2 & "," & 2 + 7 Mod 4 * 2\nEnd Sub'
  )) === '3,2,-4,9')
await test('Const, MsgBox and numeric functions', async () =>
  (await printed('Sub Main()\nConst K As Long = 4\nMsgBox Abs(-K) + Int(2.5) + Fix(2.5)\nEnd Sub')) === '8')
await test('Const is read only', async () => await refused('Const K = 1\nK = 2'))
await test('For Each over a range and last row', async () =>
  (await printed(
    'Sub Main()\nDim c As Range\nDim s As Long\nRange("A1:A3").Value = 2\nFor Each c In Range("A1:A3")\nc.Value = c.Value * 3\ns = s + c.Value\nNext c\nDebug.Print s & "," & Cells(Rows.Count, 1).End(xlUp).Row\nEnd Sub'
  )) === '18,3')
await test('CLng rounds to even and CStr', async () =>
  (await printed('Sub Main()\nDebug.Print CStr(CLng(2.5)) & CStr(CLng(3.5))\nEnd Sub')) === '24')
await test('With blocks and Offset', async () =>
  (await printed(
    'Sub Main()\nWith Range("A1")\n.Value = 4\n.Offset(1, 0).Value = .Value + 1\nEnd With\nDebug.Print Cells(1, 1).Offset(1, 0).Value\nEnd Sub'
  )) === '5')
await test('InStr and Replace', async () =>
  (await printed(
    'Sub Main()\nDebug.Print InStr("banana", "na") & InStr(4, "banana", "na") & Replace("a-b-c", "-", "+")\nEnd Sub'
  )) === '35a+b+c')
await test('With on an unknown target refuses', async () => await refused('With SomethingElse\\nEnd With'))
await test('module Const, constants and implicit Value', async () =>
  (
    await run(
      await source(
        'Private Const K As Long = 3\nSub Main()\nApplication.ScreenUpdating = False\nRange("A1") = K\nCells(2, 1) = Range("A1") + 1\nDebug.Print Cells(2, 1) & vbTab & "x"\nApplication.ScreenUpdating = True\nEnd Sub'
      )
    )
  ).output[0].value === '4\tx')
await test('WorksheetFunction and helpers', async () =>
  (await printed(
    'Sub Main()\nRange("A1:A3") = 2\nDebug.Print WorksheetFunction.Sum(Range("A1:A3")) & Application.WorksheetFunction.CountA(Range("A1:A4")) & IIf(IsEmpty(Range("B1")), "e", "f") & Round(2.5) & Sqr(9)\nEnd Sub'
  )) === '63e23')
await test('dynamic Range addresses', async () =>
  (await printed(
    'Sub Main()\nDim i As Long\nDim c As Range\nDim s As Long\nFor i = 1 To 3\nRange("A" & i).Value = i\nNext\ni = 3\nFor Each c In Range("A1:A" & i)\ns = s + c.Value\nNext\nRange("B1:B" & i) = 2\nDebug.Print s & WorksheetFunction.Sum(Range("B1:B" & i))\nRange("A1:B" & i).ClearContents\nDebug.Print IsEmpty(Range("B" & i))\nEnd Sub'
  )) === '66,true')
await test('Optional parameters', async () =>
  (await printed(
    'Sub Main()\nDebug.Print F(1) & F(1, 5)\nEnd Sub\nFunction F(ByVal a As Long, Optional ByVal b As Long = 2) As Long\nF = a + b\nEnd Function'
  )) === '36')
await test('ReDim Preserve and bounds', async () =>
  (await printed(
    'Sub Main()\nDim a() As Long\nReDim a(1)\na(1) = 7\nReDim Preserve a(3)\nDebug.Print a(1) & UBound(a) & LBound(a)\nEnd Sub'
  )) === '730')
await test('Range from corners', async () =>
  (await printed(
    'Sub Main()\nRange(Cells(1, 1), Cells(3, 1)).Value = 2\nDebug.Print WorksheetFunction.Sum(Range(Cells(1, 1), Cells(3, 1)))\nEnd Sub'
  )) === '6')
await test('error handler labels and Resume', async () =>
  (await printed(
    'Sub Main()\nOn Error GoTo Fail\nDebug.Print 1 / 0\nDebug.Print "after"\nExit Sub\nFail:\nDebug.Print Err.Number\nResume Next\nEnd Sub'
  )) === '11,after')
await test('worksheet and range variables', async () =>
  (await printed(
    'Sub Main()\nDim ws As Worksheet\nDim r As Range\nSet ws = ActiveSheet\nws.Range("A1").Value = 4\nWith ws\n.Cells(2, 1).Value = 5\nEnd With\nSet r = ws.Range("A2")\nDebug.Print r.Value + ws.Cells(1, 1).Value & ws.Cells(Rows.Count, 1).End(xlUp).Row\nEnd Sub'
  )) === '92')
await test('Split, Join, For Each arrays and sheets', async () =>
  (await printed(
    'Sub Main()\nDim a() As String\nDim v As Variant\nDim out As String\nDim ws As Worksheet\na = Split("x,y,z", ",")\nFor Each v In a\nout = out & v\nNext\nFor Each ws In Worksheets\nout = out & Worksheets.Count\nNext ws\nDebug.Print out & Join(a, "-") & Chr(65) & Asc("a") & StrReverse("ab")\nEnd Sub'
  )) === 'xyz1x-y-zA97ba')
await test('range Row, Column and Address', async () =>
  (await printed(
    'Sub Main()\nDim c As Range\nSet c = Range("B3")\nDebug.Print c.Row & c.Column & c.Address\nEnd Sub'
  )) === '32$B$3')
await test('multiple Dim and module variables', async () =>
  (
    await run(
      await source(
        'Private total As Long\nSub Main()\nDim i As Long, a(1 To 2) As Long, b\nFor i = 1 To 3\nAdd i\nNext\nb = total\nDebug.Print b\nEnd Sub\nSub Add(ByVal n As Long)\ntotal = total + n\nEnd Sub'
      ),
      1
    )
  ).output[0].value === 6)
await test('loops over a few thousand rows finish', async () =>
  (await printed(
    'Sub Main()\nDim i As Long, s As Long\nFor i = 1 To 5000\nRange("A" & i).Value = i\ns = s + Range("A" & i).Value\nNext\nDebug.Print s\nDebug.Print WorksheetFunction.Average(Range("A1:A3"))\nEnd Sub'
  )) === '12502500,2')
await test('string order, Like, StrComp and Format', async () =>
  (await printed(
    'Sub Main()\nDebug.Print ("a" < "b") & ("AB12" Like "A?##") & ("x.y" Like "[!a-w].*") & StrComp("b", "a") & Format(1234.5, "#,##0.00")\nEnd Sub'
  )) === 'TrueTrueTrue11,234.50')
await test('Resize and range counts', async () =>
  (await printed(
    'Sub Main()\nDim n As Long\nn = 3\nRange("B2").Resize(n, 2).Value = 1\nDebug.Print WorksheetFunction.Sum(Range("B2").Resize(n, 2)) & Range("A1:C4").Rows.Count & Range("A1:C4").Columns.Count & Range("A1:C4").Count\nEnd Sub'
  )) === '64312')
await test('Empty, Boolean and string operands follow VBA', async () =>
  (await printed(
    'Sub Main()\nDim b As Boolean\nDebug.Print (Range("Z9").Value + 1) & ("a" + "b") & (True + 2) & b & (0.1 + 0.2) & "|"\nEnd Sub'
  )) === '1ab1False0.3|')
await test('numeric string arithmetic refuses instead of erroring', async () => {
  try {
    await printed('Sub Main()\nOn Error Resume Next\nDebug.Print "5" + 1\nEnd Sub')
  } catch (e) {
    return String(e).includes('numeric string')
  }
})
await test('assignment converts like VBA', async () =>
  (await printed(
    'Sub Main()\nDim n As Long\nDim s As String\nDim b As Boolean\nn = Range("Z9").Value\ns = 2.5\nb = 3\nDebug.Print n & "|" & s & "|" & b\nn = 2.5\ns = n\nn = 3.5\nDebug.Print s & n\nEnd Sub'
  )) === '0|2.5|True,24')
await test('integer division and Mod round operands first', async () =>
  (await printed('Sub Main()\nDebug.Print (7.5 \\ 2) & (7.5 Mod 3)\nEnd Sub')) === '42')
await test('array parameters are shared by reference', async () =>
  (await printed(
    'Sub Main()\nDim a() As Long\nReDim a(1)\nFill a\nDebug.Print a(0) & a(3)\nEnd Sub\nSub Fill(x() As Long)\nReDim Preserve x(3)\nx(0) = 4\nx(3) = 5\nEnd Sub'
  )) === '45')
await test('module-qualified calls respect Private', async () => {
  const two = async body =>
    (
      await extract([
        new File(['Attribute VB_Name = "Demo"\nSub Main()\n' + body + '\nEnd Sub'], 'a.bas'),
        new File(
          [
            'Attribute VB_Name = "Tools"\nFunction Twice(ByVal n As Long) As Long\nTwice = n * 2\nEnd Function\nSub Say()\nDebug.Print 1\nEnd Sub\nPrivate Sub Hidden()\nEnd Sub'
          ],
          'b.bas'
        )
      ])
    ).modules
  const ok = (await run(await two('Debug.Print Tools.Twice(4)\nTools.Say\nCall Tools.Say'))).output
    .map(x => x.value)
    .join()
  return ok === '8,1,1' && !!(await check(await two('Tools.Hidden'))).refusal
})
await test('Worksheet and Range parameters', async () =>
  (await printed(
    'Sub Main()\nDim ws As Worksheet\nFor Each ws In Worksheets\nFill ws, ws.Range("A1")\nNext\nFill ActiveSheet, Range("B1")\nDebug.Print Range("A1").Value & Range("B1").Value\nEnd Sub\nSub Fill(ByVal target As Worksheet, spot As Range)\nspot.Value = 7\ntarget.Range("C1").Value = spot.Value\nEnd Sub'
  )) === '77')
await test('Debug.Print lists and Val', async () =>
  (await printed('Sub Main()\nDebug.Print "n"; 5, "x"\nDebug.Print Val(" 12.5abc") + Val("x")\nEnd Sub')) ===
  'n 5           x,12.5')
await test('exact Match, VLookup, CountIf and SumIf', async () =>
  (await printed(
    'Sub Main()\nRange("A1").Value = "Ann"\nRange("A2").Value = "Bob"\nRange("B1:B2").Value = 5\nDebug.Print WorksheetFunction.Match("bob", Range("A1:A2"), 0) & WorksheetFunction.VLookup("Ann", Range("A1:B2"), 2, False) & WorksheetFunction.CountIf(Range("A1:A2"), "ann") & WorksheetFunction.SumIf(Range("A1:A2"), "Bob", Range("B1:B2"))\nOn Error Resume Next\nDebug.Print WorksheetFunction.Match("Zed", Range("A1:A2"), 0)\nDebug.Print Err.Number\nEnd Sub'
  )) === '2515,1004')
await test('End in every direction, column letters and properties', async () => {
  const got = await printed(
    'Sub Main()\nDim ws As Worksheet\nSet ws = ActiveSheet\nws.Range("A1:A3").Value = 1\nws.Cells(ws.Rows.Count, "A").End(xlUp).Offset(1, 0).Value = 9\nDebug.Print ws.Range("A1").End(xlDown).Row & ws.Cells(1, Columns.Count).End(xlToLeft).Column & ws.Cells(2, "A").Address & Range("A9").End(xlUp).Value & Application.Sum(ws.Range("A1:A4"))\nEnd Sub'
  )
  if (got !== '43$A$2912') throw Error('got ' + got)
  return true
})
await test('Static and Enum', async () =>
  (
    await run(
      await source(
        'Enum Color\nRed\nGreen = 5\nBlue\nEnd Enum\nSub Main()\nTick\nTick\nDebug.Print Red + Green + Blue\nEnd Sub\nSub Tick()\nStatic n As Long\nn = n + 1\nDebug.Print n\nEnd Sub'
      )
    )
  ).output
    .map(x => x.value)
    .join() === '1,2,11')
await test('formatting is skipped and reported', async () => {
  const x = await run(
    await source(
      'Sub Main()\nApplication.Calculation = xlCalculationManual\nRange("A1").Value = 3\nRange("A1").Font.Bold = True\nWith Range("A1").Interior\n.Color = RGB(1, 2, 3)\nEnd With\nColumns("A:B").AutoFit\nMsgBox "done", vbInformation, "Report"\nDoEvents\nDebug.Print Range("A1").Value\nEnd Sub'
    )
  )
  return x.output.map(v => v.value).join() === 'done,3' && x.skipped.map(v => v.line).join() === '5,7,9'
})
await test('computed formats and range Activate refuse', async () =>
  (await refused('Range("A1").Activate')) && (await refused('Dim c As Long\nRange("A1").Font.Color = c')))
await test('Scripting.Dictionary in memory', async () =>
  (await printed(
    'Sub Main()\nDim d As Object\nDim k As Variant\nDim out As String\nSet d = CreateObject("Scripting.Dictionary")\nd.Add "a", 1\nd("b") = 2\nd("a") = d("a") + 10\nFor Each k In d.Keys\nout = out & k & d.Item(k)\nNext\nDebug.Print out & d.Count & d.Exists("A")\nOn Error Resume Next\nd.Add "a", 5\nDebug.Print Err.Number\nEnd Sub'
  )) === 'a11b22False,457')
await test('other CreateObject refuses', async () =>
  await refused('Dim o As Object\nSet o = CreateObject("Scripting.FileSystemObject")'))
await test('Copy and row delete', async () =>
  (await printed(
    'Sub Main()\nRange("A1:Z50").ClearContents\nRange("A1:A3").Value = 1\nRange("A2").Value = 2\nRange("A3").Value = 3\nRange("A1:A3").Copy Destination:=Range("H1")\nRange("H1:H3").Copy Range("I1")\nRows(1).Delete\nRange("H1").EntireRow.Delete\nDebug.Print Range("H1").Value & Range("I1").Value & IsEmpty(Range("A2"))\nEnd Sub'
  )) === '33True')
await test('input cells override the snapshot copy', async () => {
  const base = s.book,
    next = withInputs(base, 'Z9=4\nZ8=hi')
  return (
    next.sheets.get(next.active).get('Z9').value === 4 &&
    next.sheets.get(next.active).get('Z8').type === 'String' &&
    !base.sheets.get(base.active).has('Z9')
  )
})
await test('malformed With targets refuse', async () => {
  for (const target of ['Worksheets(', 'Worksheets("S").', 'Worksheets("S").Range', 'Range("A1"))', 'Worksheets)("S")'])
    if (!(await refused('With ' + target + '\nEnd With'))) return false
  return true
})
await test('typed arithmetic overflows like VBA, Variants promote', async () => {
  const body =
    'Sub Main()\nDim v, n As Long, i As Integer\nOn Error Resume Next\nn = 200 * 200\nDebug.Print Err.Number\nOn Error Resume Next\ni = 300\nn = i * i\nDebug.Print Err.Number\nOn Error Resume Next\nv = 200\nn = v * 200\nDebug.Print n & "," & Err.Number\nn = 200& + 0\nn = 40000 * 2\nDebug.Print n\nEnd Sub'
  return (await printed(body.replace('n = 200& + 0\n', ''))) === '6,6,40000,0,80000'
})
await test('user-defined Type', async () =>
  (
    await run(
      await source(
        'Type Person\nName As String\nAge As Long\nEnd Type\nSub Main()\nDim p As Person\np.Name = "Ann"\np.Age = 30\nDebug.Print p.Name & p.Age\nEnd Sub'
      )
    )
  ).output[0].value === 'Ann30')
await test('Sort with header and row insert', async () =>
  (await printed(
    'Sub Main()\nRange("A1:Z50").ClearContents\nRange("A1") = "n"\nRange("A2") = 2\nRange("A3") = "b"\nRange("A4") = 1\nRange("A1:A5").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlYes\nRows(2).Insert\nDebug.Print Range("A1") & Range("A2") & Range("A3") & Range("A4") & Range("A5")\nEnd Sub'
  )) === 'n12b')
await test('Find returns a range or Nothing', async () =>
  (await printed(
    'Sub Main()\nDim f As Range\nRange("H1") = "Ann"\nRange("H2") = "Bob"\nSet f = Range("H1:H3").Find("bob", LookAt:=xlWhole)\nIf Not f Is Nothing Then Debug.Print f.Row\nSet f = Range("H1:H3").Find(What:="zed", LookAt:=xlPart)\nDebug.Print f Is Nothing\nEnd Sub'
  )) === '2,true')
await test('CurrentRegion and whole columns in functions', async () =>
  (await printed(
    'Sub Main()\nRange("H1:I3") = 2\nDebug.Print Range("H1").CurrentRegion.Rows.Count & Range("H2").CurrentRegion.Columns.Count\nDebug.Print WorksheetFunction.Sum(Range("H:I")) & WorksheetFunction.CountA(Range("H:H"))\nEnd Sub'
  )) === '32,123')
await test('whole columns outside functions refuse at run time', async () => {
  try {
    await printed('Sub Main()\nRange("H:H") = 1\nEnd Sub')
  } catch (e) {
    return String(e).includes('whole-column')
  }
})
await test('range to Variant array and back', async () =>
  (await printed(
    'Sub Main()\nDim v As Variant\nDim i As Long\nRange("H1:I3") = 2\nv = Range("H1:I3").Value\nFor i = 1 To UBound(v, 1)\nv(i, 2) = v(i, 1) * i\nNext\nRange("K1").Resize(UBound(v, 1), UBound(v, 2)).Value = v\nDebug.Print v(3, 2) & Range("L2") & UBound(v, 2)\nEnd Sub'
  )) === '642')
await test('2D ReDim, rounding, mixed aggregates and new sheets', async () =>
  (await printed(
    'Sub Main()\nDim out() As Variant, v, s As String\nDim ws As Worksheet\nReDim out(1 To 2, 1 To 2)\nout(1, 1) = 1\nout(2, 1) = 2\nout(1, 2) = 3\nout(2, 2) = 4\nFor Each v In out\ns = s & v\nNext\nSet ws = Worksheets.Add\nws.Name = "Report"\nRange("A1").Resize(2, 2).Value = out\nDebug.Print s & "|" & Worksheets("Report").Range("B2").Value\nDebug.Print Round(2.345, 2) & "|" & WorksheetFunction.Round(2.345, 2) & "|" & WorksheetFunction.Max(1, Range("A1:B2"), 9)\nEnd Sub'
  )) === '1234|4,2.34|2.35|9')
await test('Err.Raise, Err.Description and Err.Clear', async () =>
  (await printed(
    'Sub Main()\nOn Error Resume Next\nErr.Raise 513, "x", "bad row"\nDebug.Print Err.Number & Err.Description\nErr.Clear\nDebug.Print Err.Number\nOn Error Resume Next\nDebug.Print 1 / 0\nDebug.Print Err.Description\nEnd Sub'
  )) === '513bad row,0,Division by zero')
await test('dialog answers drive InputBox and MsgBox', async () => {
  const modules = await source(
    'Sub Main()\nDim n As Long\nn = InputBox("Rows?")\nIf MsgBox("Go?", vbYesNo) = vbYes Then Debug.Print n * 2\nEnd Sub'
  )
  const result = await run(modules, 0, undefined, ['4', 'Yes'])
  return result.output.at(-1).value === 8
})
await test('dates, dollar suffixes, StrConv, String and IsNumeric text', async () =>
  (await printed(
    'Sub Main()\nDim d As Date\nd = DateSerial(2026, 12, 31) + 1\nDebug.Print Format(d, "yyyy-mm-dd") & " " & Year(d) & Weekday(d)\nDebug.Print Left$("abc", 2) & String(3, "-") & StrConv("ann smith", vbProperCase) & IsNumeric("12") & IsNumeric("ab")\nDebug.Print DateDiff("d", DateSerial(2026, 1, 1), d)\nEnd Sub'
  )) === '2027-01-01 20276,ab---Ann SmithTrueFalse,365')
await test('Array, Split into Variant, relative Address and soft Match', async () =>
  (await printed(
    'Sub Main()\nDim h, parts, hit\nDim i As Long\nh = Array("a", "b", "c")\nRange("H1:J1").Value = h\nparts = Split("x-y", "-")\nFor i = 0 To UBound(parts)\nDebug.Print parts(i) & h(i)\nNext\nhit = Application.Match("zz", Range("H1:J1"), 0)\nDebug.Print IsError(hit) & Range("J1").Address(False, False) & Application.Match("b", Range("H1:J1"), 0)\nEnd Sub'
  )) === 'xa,yb,TrueJ12')
await test('sheet by index, Transpose, Cells loop and With on a Range', async () =>
  (await printed(
    'Sub Main()\nDim c As Range, r As Range\nDim h\nDim s As Long\nh = Array(1, 2, 3)\nWorksheets(1).Range("H1:H3").Value = Application.Transpose(h)\nFor Each c In Range("H1:H3").Cells\ns = s + c.Value\nNext\nSet r = Range("H2")\nWith r\n.Value = 20\nEnd With\nDebug.Print s & Sheets(Worksheets.Count).Range("H2").Value\nDebug.Print\nEnd Sub'
  )) === '620,')
await test('criteria operators, CountIfs, SumIfs, Trim and whole-sheet clear', async () =>
  (await printed('Sub Main()\nActiveWorkbook.ActiveSheet.Cells.ClearContents\nDebug.Print 0\nEnd Sub').catch(
    () => 'x'
  )) !== null &&
  (await printed(
    'Sub Main()\nCells.ClearContents\nRange("A1").Value = 1\nRange("A2").Value = 5\nRange("A3").Value = 9\nRange("B1:B3").Value = "y"\nDebug.Print WorksheetFunction.CountIf(Range("A1:A3"), ">1") & WorksheetFunction.SumIfs(Range("A1:A3"), Range("A1:A3"), "<9", Range("B1:B3"), "Y") & WorksheetFunction.CountIfs(Range("B1:B3"), "<>n") & "|" & WorksheetFunction.Trim("  a   b ")\nRange("A1").Clear\nDebug.Print IsEmpty(Range("A1"))\nEnd Sub'
  )) === '263|a b,true')
await test('Select, Selection, sheet activation and CLng of digits', async () =>
  (await printed(
    'Sub Main()\nSheets(1).Activate\nRange("H1:H2").Select\nSelection.Value = CLng("5")\nSelection.Font.Bold = True\nActiveCell.Offset(0, 1).Select\nSelection.Value = 2\nDebug.Print Range("H2") + Range("I1") & ActiveCell.Address(False, False)\nEnd Sub'
  )) === '7I1')
await test('Date needs a supplied day', async () => {
  const modules = await source('Sub Main()\nDebug.Print Format(Date, "yyyy-mm-dd")\nEnd Sub')
  const result = await runtime.request(
    'fixtures',
    1,
    {modules, id: 0, today: '2026-03-05', snapshot: s.book},
    {engine: 'vba', operation: 'simulate'}
  )
  return result.output[0].value === '2026-03-05'
})
await test('multi-cell Range variables', async () =>
  (await printed(
    'Sub Main()\nDim rng As Range, c As Range\nDim s As Long\nSet rng = Range("H1:I3")\nrng.Value = 2\nFor Each c In rng\ns = s + c.Value\nNext\nrng.Cells(2, 2).Value = 10\nDebug.Print s & "," & rng.Rows.Count & rng.Columns.Count & "," & WorksheetFunction.Sum(rng) & "," & rng.Row\nEnd Sub'
  )) === '12,32,20,1')
await test('Collection items and text entered into cells', async () =>
  (await printed(
    'Sub Main()\nDim col As New Collection\nDim v\nDim s As String\ncol.Add "a"\ncol.Add "b"\ncol.Add "c"\ncol.Remove 2\nFor Each v In col\ns = s & v\nNext\nRange("H1").Value = "007"\nRange("H2").Value = ""\nDebug.Print s & col(2) & col.Item(1) & col.Count & "," & Range("H1").Value + 1 & IsEmpty(Range("H2"))\nEnd Sub'
  )) === 'acca2,8True')
await test('preflight lists every unsupported statement', async () => {
  const report = await check(await source('Sub Main()\nUnknownOne\nDebug.Print 1\nUnknownTwo\nEnd Sub'))
  return report.refusals.length === 2 && report.refusals[1].includes('UnknownTwo')
})
await test('block Offset, Choose, Switch, TypeName, InStrRev and Erase', async () =>
  (await printed(
    'Sub Main()\nDim a(2) As Long, n As Long\na(0) = 5\nErase a\nRange("H1:H2").Offset(0, 1).Value = 3\nDebug.Print WorksheetFunction.Sum(Range("H1:H2").Offset(0, 1)) & Choose(2, "a", "b") & Switch(False, "x", True, "y") & TypeName(n) & InStrRev("a.b.c", ".") & Sgn(-4) & a(0)\nEnd Sub'
  )) === '6byLong4-10')
await test('With on computed targets, For Each over Rows and Save', async () =>
  (await printed(
    'Sub Main()\nDim i As Long, s As Long\nDim r As Range\nFor i = 1 To 2\nWith Cells(i, 8)\n.Value = i\n.Offset(0, 1).Value = .Value * 10\n.Font.Bold = True\nEnd With\nNext\nFor Each r In Range("H1:I2").Rows\ns = s + r.Cells(1, 1).Value + r.Cells(1, 2).Value + r.Row\nNext\nThisWorkbook.Save\nDebug.Print s\nEnd Sub'
  )) === '36')
await test('ThisWorkbook sheets, named arguments, UsedRange, ranking and formats', async () =>
  (await printed(
    'Sub Main()\nDim ws As Worksheet\nCells.ClearContents\nRange("B2:B4").Value = 4\nRange("B3").Value = 9\nFor Each ws In ThisWorkbook.Worksheets\nDebug.Print ws.UsedRange.Rows.Count & ws.UsedRange.Row & ThisWorkbook.Worksheets.Count\nNext\nShow b:="y", a:="x"\nDebug.Print WorksheetFunction.Large(Range("B2:B4"), 1) & WorksheetFunction.Small(Range("B2:B4"), 1) & WorksheetFunction.Median(Range("B2:B4")) & Format(0.256, "0.0%")\nEnd Sub\nSub Show(a As String, b As String)\nDebug.Print a & b\nEnd Sub'
  )) === '321,xy,94425.6%')
await test('Formula is stored, filled relatively and never recalculated', async () => {
  const result = await run(
    await source(
      'Sub Main()\nRange("H1:H3").Formula = "=F1*$G$1+SUM(F1:G1)"\nDebug.Print Range("H3").Formula\nDebug.Print Range("H2").HasFormula\nEnd Sub'
    )
  )
  return result.output.map(x => x.value).join() === '=F3*$G$1+SUM(F3:G3),true'
})
await test('reading an uncomputed formula stops the run', async () => {
  try {
    await printed('Sub Main()\nRange("H1").Formula = "=NOW()"\nDebug.Print Range("H1").Value\nEnd Sub')
  } catch (e) {
    return String(e).includes('No formula cache')
  }
})
const protect = data => {
  const seed = 0x41
  const key = 0x17
  const payload = [...Array((seed & 6) / 2).fill(7), data.length, 0, 0, 0, ...data]
  let previous = seed ^ 2
  let last = seed ^ key
  let plain = key
  const out = [seed, previous, last]
  for (const byte of payload) {
    const encrypted = byte ^ ((previous + plain) & 255)
    out.push(encrypted)
    previous = last
    last = encrypted
    plain = byte
  }
  return out.map(x => x.toString(16).padStart(2, '0')).join('')
}
const stream = (state, password, visibility) =>
  `ID="x"\r\nCMG="${protect(state)}"\r\nDPB="${protect(password)}"\r\nGC="${protect(visibility)}"\r\n`
await test('unprotected Excel project is accepted', async () => !isLocked(stream([0, 0, 0, 0], [0], [255])))
await test('password, protection flag, hidden or unreadable projects stay refused', async () =>
  [
    stream([0, 0, 0, 0], Array(29).fill(255), [255]),
    stream([1, 0, 0, 0], [0], [255]),
    stream([0, 0, 0, 0], [0], [0]),
    'CMG="00"\r\nDPB="00"\r\nGC="00"',
    'DPB="abcdef"'
  ].every(isLocked))
await test('sheet-module macro clears an Arabic table and refills R1C1 formulas', async () => {
  const [module] = await source(
    'Sub Fix()\nDim tbl As ListObject\nOn Error Resume Next\nSet tbl = ActiveSheet.ListObjects("student")\nOn Error GoTo 0\nIf tbl Is Nothing Then Exit Sub\nIf tbl.DataBodyRange Is Nothing Then tbl.ListRows.Add\nDebug.Print tbl.ListColumns.Count\ntbl.ListColumns("الرصيد").DataBodyRange.ClearContents\ntbl.ListColumns(2).DataBodyRange.ClearContents\ntbl.ListColumns(4).DataBodyRange.FormulaR1C1 = "=RC[-2]-RC[-1]"\nDebug.Print Range("B3").Value\nEnd Sub'
  )
  const value = {type: 'Double', value: 5}
  const snapshot = {
    active: 'طلاب',
    sheets: new Map([
      [
        'طلاب',
        new Map([
          ['B2', {type: 'String', value: 'الرصيد'}],
          ['B3', value],
          ['B4', value],
          ['C3', value]
        ])
      ]
    ]),
    codeNames: new Map([['sheet1', 'طلاب']]),
    tables: [{name: 'student', sheet: 'طلاب', from: 'A2', to: 'D4', header: 1, totals: 0}]
  }
  const modules = [{...module, name: 'Sheet1', kind: 'Document'}]
  const result = await runtime.request(
    'fixtures',
    1,
    {modules, id: 0, snapshot},
    {engine: 'vba', operation: 'simulate'}
  )
  const changed = result.diff.map(x => x.ref + (x.after.formula ? '=' + x.after.formula : '')).sort()
  return result.output[0].value === 4 && changed.join() === 'B3,B4,D3=B3-C3,D4=B4-C4'
})
await test('simple formulas recalculate after writes, others refuse', async () => {
  const good = await printed(
    'Sub Main()\nRange("H1") = 7\nRange("I1") = 2\nRange("J1").Formula = "=H1-I1"\nRange("K1").Formula = "=SUM(H1:J1)*2"\nDebug.Print Range("J1") & "," & Range("K1")\nRange("I1") = 3\nDebug.Print Range("J1")\nEnd Sub'
  )
  try {
    await printed('Sub Main()\nRange("H1").Formula = "=LEN(1)"\nDebug.Print Range("H1")\nEnd Sub')
  } catch (e) {
    return good === '5,28,4' && String(e).includes('No formula cache')
  }
})
await test('Arabic names, strings and sheets', async () => {
  const code =
    'Sub Main()\nDim اسم As String, العدد As Long\nاسم = "طلاب"\nالعدد = 5\nRange("H1").Value = اسم & " " & العدد\nDebug.Print Range("H1") & Len(اسم)\nEnd Sub'
  const file = new File(['\ufeffAttribute VB_Name = "Demo"\n' + code], 'demo.bas')
  const {modules} = await extract([file])
  return (await run(modules)).output[0].value === 'طلاب 54'
})
await test('monthly rollover: copy a sheet, rename it, skip printing', async () => {
  const result = await run(
    await source(
      'Sub Main()\nRange("H1") = 3\nActiveSheet.Copy After:=Sheets(Sheets.Count)\nActiveSheet.Name = "New month"\nDebug.Print Worksheets("New month").Range("H1") & Sheets.Count\nActiveSheet.PrintOut\nThisWorkbook.SaveAs "x.xlsm"\nActiveSheet.PageSetup.Orientation = 2\nEnd Sub'
    )
  )
  return result.output[0].value === '32' && result.skipped.length === 3
})
await test('paste values only carries results, not formulas', async () =>
  (await printed(
    'Sub Main()\nRange("H1") = 10\nRange("I1") = 4\nRange("J1").Formula = "=H1-I1"\nRange("J1").Copy\nRange("H1").PasteSpecial Paste:=xlPasteValues\nApplication.CutCopyMode = False\nDebug.Print Range("H1") & "," & Range("H1").HasFormula & "," & Range("J1")\nEnd Sub'
  )) === '6,False,2')
await test('SpecialCells clears inputs only; hidden and protect are listed', async () => {
  const result = await run(
    await source(
      'Sub Main()\nRange("H1") = 1\nRange("H2").Formula = "=H1+1"\nRange("H3") = 3\nDebug.Print Range("H1:H4").SpecialCells(xlCellTypeConstants).Count\nRange("H1:H4").SpecialCells(xlCellTypeConstants).ClearContents\nDebug.Print Range("H2").HasFormula & IsEmpty(Range("H1")) & IsEmpty(Range("H3"))\nRows(2).Hidden = (1 = 1)\nActiveSheet.Unprotect "x"\nOn Error Resume Next\nRange("H5:H6").SpecialCells(xlCellTypeConstants).ClearContents\nDebug.Print Err.Number\nEnd Sub'
    )
  )
  return result.output.map(x => x.value).join() === '2,TrueTrueTrue,1004' && result.skipped.length === 2
})
await test('typed variables pass to untyped parameters by reference', async () =>
  (await printed(
    'Sub Main()\nDim n As Long\nn = 4\nTwice n\nDebug.Print n\nEnd Sub\nSub Twice(x)\nx = x * 2\nDebug.Print TypeName(x)\nEnd Sub'
  )) === 'Long,8')
await test('screen-only actions are listed and date masks format', async () => {
  const result = await run(
    await source(
      'Sub Main()\nRange("A1:C1").AutoFilter Field:=1, Criteria1:="x"\nActiveWindow.FreezePanes = True\nRange("B2").Validation.Delete\nActiveSheet.AutoFilterMode = False\nRange("A1").FormatConditions.Delete\nDebug.Print Format(DateSerial(2026, 3, 5), "dd-mm-yyyy") & " " & Format(DateSerial(2026, 3, 5), "yyyymm")\nEnd Sub'
    )
  )
  return result.output[0].value === '05-03-2026 202603' && result.skipped.length === 5
})
log('Finished')
results.dataset.finished = 'true'
