import {createServer} from 'node:http'
import {readFile} from 'node:fs/promises'
import {extname, join, normalize} from 'node:path'
import {chromium} from 'playwright'
const types = {
  '.html': 'text/html',
  '.js': 'text/javascript',
  '.mjs': 'text/javascript',
  '.css': 'text/css',
  '.svg': 'image/svg+xml',
  '.woff2': 'font/woff2'
}
const server = createServer(async (q, r) => {
  try {
    const p = join(process.cwd(), normalize(new URL(q.url, 'http://x').pathname)),
      body = await readFile(p)
    r.writeHead(200, {'content-type': types[extname(p)] || 'application/octet-stream'})
    r.end(body)
  } catch {
    r.writeHead(404)
    r.end()
  }
}).listen(0)
const browser = await chromium.launch({executablePath: process.env.CHROMIUM_PATH || undefined}),
  page = await browser.newPage(),
  errors = [],
  base = 'http://localhost:' + server.address().port
page.on('pageerror', e => errors.push(e.message))
try {
  await page.goto(base + '/tests.html')
  await page.waitForSelector('#results[data-finished]', {timeout: 60000})
  const out = await page.textContent('#results')
  console.log(out)
  await page.goto(base + '/index.html')
  await page.waitForSelector('#code .codeLine')
  await page.click('[data-page="Sandbox"]')
  await page.click('#simulate')
  await page.waitForSelector('#grid td.hit')
  const [download] = await Promise.all([page.waitForEvent('download'), page.click('#savetest:not([disabled])')])
  await page.setInputFiles('#testfile', await download.path())
  await page.waitForSelector('#result h2:has-text("Test Passed")')
  await page.fill('#breakline', '18')
  await page.click('#simulate')
  await page.waitForSelector('#result >> text=Paused before line 18')
  await page.fill('#breakline', '')
  await page.click('#open')
  await page.waitForSelector('.filepick')
  const native = await page.evaluate(
    () => document.querySelectorAll('select:not([hidden]),input[type=file]:not([hidden])').length
  )
  if (native) throw Error('Native controls visible: ' + native)
  await page.keyboard.press('Escape')
  await page.hover('#info')
  await page.waitForSelector('.tip:popover-open')
  const found = []
  const audit = async where =>
    found.push(
      ...(await page.evaluate(
        where =>
          [...document.querySelectorAll('button,input,textarea,select,summary,a')]
            .filter(e => e.getClientRects().length)
            .filter(e => {
              const c = getComputedStyle(e)
              return (
                /outset|inset/.test(c.borderTopStyle) ||
                !/Plex|Brico|mono/i.test(c.fontFamily) ||
                c.color === 'rgb(0, 0, 238)'
              )
            })
            .map(
              e => where + ': ' + e.tagName + '#' + e.id + '.' + e.className + ' ' + e.textContent.trim().slice(0, 25)
            ),
        where
      ))
    )
  await page.keyboard.press('Escape')
  for (const name of ['Inspector', 'Analysis', 'Sandbox']) {
    await page.click('[data-page="' + name + '"]')
    await audit(name)
  }
  for (const id of ['#open', '#help', '#info']) {
    await page.click(id)
    await audit(id)
    await page.keyboard.press('Escape')
  }
  await page.click('#open')
  await page.setInputFiles('#files', {
    name: 'demo.bas',
    mimeType: 'text/plain',
    buffer: Buffer.from('Attribute VB_Name = "Demo"\nSub Main()\nUnknownThing\nEnd Sub\n')
  })
  await page.click('#load')
  await page.waitForSelector('text=demo.bas >> nth=0')
  await page.click('[data-page="Sandbox"]')
  for (const id of ['#check', '#simulate']) {
    await page.click(id)
    await page.waitForSelector('#result [data-go="0:1"]')
  }
  await page.click('#result [data-go]')
  await page.waitForSelector('#code .codeLine')
  await page.click('[data-page="Sandbox"]')
  await page.fill('#inputs', 'bad line')
  await page.click('#simulate')
  await page.waitForSelector('#result >> text=Input cell must look like')
  await page.click('[data-page="Inspector"]')
  await page.reload()
  await page.waitForSelector('#code .codeLine')
  await page.click('[data-page="Sandbox"]')
  await page.click('#simulate')
  await page.waitForSelector('#grid td.hit')
  const [csv] = await Promise.all([page.waitForEvent('download'), page.click('.gridSave')])
  const content = await readFile(await csv.path(), 'utf8')
  if (content.charCodeAt(0) !== 0xfeff || !content.includes('Total sales,6100'))
    throw Error('Unexpected CSV ' + content.slice(0, 80))
  if (found.length) throw Error('Default browser styling:\n' + [...new Set(found)].join('\n'))
  if (out.includes('FAIL ') || errors.length) throw Error(errors.join('\n') || 'Tests failed')
} finally {
  await browser.close()
  server.close()
}
