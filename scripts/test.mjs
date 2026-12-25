import {createServer} from 'node:http'
import {readFile} from 'node:fs/promises'
import {extname,join,normalize} from 'node:path'
import {chromium} from 'playwright'
const types={'.html':'text/html','.js':'text/javascript','.mjs':'text/javascript','.css':'text/css','.svg':'image/svg+xml','.woff2':'font/woff2'}
const server=createServer(async(q,r)=>{try{const p=join(process.cwd(),normalize(new URL(q.url,'http://x').pathname)),body=await readFile(p);r.writeHead(200,{'content-type':types[extname(p)]||'application/octet-stream'});r.end(body)}catch{r.writeHead(404);r.end()}}).listen(0)
const browser=await chromium.launch({executablePath:process.env.CHROMIUM_PATH||undefined}),page=await browser.newPage(),errors=[],base='http://localhost:'+server.address().port
page.on('pageerror',e=>errors.push(e.message))
try{
 await page.goto(base+'/tests.html')
 await page.waitForSelector('#results[data-finished]',{timeout:60000})
 const out=await page.textContent('#results')
 console.log(out)
 await page.goto(base+'/index.html')
 await page.waitForSelector('#code .codeLine')
 await page.click('[data-page="Sandbox"]')
 await page.click('#simulate')
 const [download]=await Promise.all([page.waitForEvent('download'),page.click('#savetest:not([disabled])')])
 await page.setInputFiles('#testfile',await download.path())
 await page.waitForSelector('#result h2:has-text("Test Passed")')
 await page.click('#open')
 await page.waitForSelector('.filepick')
 const native=await page.evaluate(()=>document.querySelectorAll('select:not([hidden]),input[type=file]:not([hidden])').length)
 if(native)throw Error('Native controls visible: '+native)
 await page.keyboard.press('Escape')
 await page.hover('#info')
 await page.waitForSelector('.tip:popover-open')
 if(out.includes('FAIL ')||errors.length)throw Error(errors.join('\n')||'Tests failed')
}finally{await browser.close();server.close()}
