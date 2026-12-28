// Real Chromium UI → real worker with an isolated local workspace, no Office, Python or Agent.
import assert from 'node:assert/strict'
import path from 'node:path'
import { mkdtemp, readFile, readdir, mkdir, copyFile, rm, writeFile, unlink } from 'node:fs/promises'
import { pathToFileURL } from 'node:url'
import { chromium } from 'playwright-core'

const tmp = await mkdtemp(path.resolve('.test/portable-'))
const workspace = { id: 'sample', path: path.join(tmp, 'workspace') }
const plugin = path.join(tmp, 'plugin')
const windows = process.platform === 'win32'
if (windows) process.env.LOCALAPPDATA = tmp
else {
  delete process.env.LOCALAPPDATA
  process.env.HOME = tmp
  process.env.XDG_DATA_HOME = path.join(tmp, 'data')
}
const system = process.env.SystemRoot
process.env.SystemRoot = tmp
process.env.ORCA_CLI_COMMAND = path.join(tmp, 'no-cli')
let browser
try {
  await mkdir(plugin)
  await mkdir(workspace.path)
  for (const f of ['requirements.txt', 'plugin/local.mjs', 'plugin/worker.mjs', 'plugin/storage.mjs'])
    await copyFile(f, path.join(tmp, f))
  for (const f of ['中文 示例.docx', '原生图表测试.pptx'])
    await copyFile(path.resolve('.test', f), path.join(workspace.path, f))
  const stress = process.argv.includes('--stress')
  if (stress)
    for (const ext of ['docx', 'pptx']) {
      const file = '压力测试.' + ext
      await copyFile(path.resolve('.test', file), path.join(workspace.path, file))
    }
  const office = process.argv.includes('--office')
  const failure = process.argv.includes('--failure')
  if (!windows && (office || failure)) throw Error('Office tests require Windows')
  const missing = path.join(tmp, '.venv/Scripts/python.exe')
  if (failure) {
    // Simulate removal of the interpreter after the worker has detected a runtime.
    await mkdir(path.dirname(missing), { recursive: true })
    await writeFile(missing, '')
  }
  const { default: activate } = await import(
    office ? '../plugin/worker.mjs' : pathToFileURL(path.join(plugin, 'worker.mjs'))
  )
  if (failure) await unlink(missing)
  if (system) process.env.SystemRoot = system
  else delete process.env.SystemRoot
  const handlers = {}
  function start() {
    activate({
      host: {
        call: async (method) =>
          method === 'workspace.list' ? { workspaces: [workspace] } : { workspaceId: workspace.id },
      },
      panels: { handle: (name, fn) => (handlers[name] = fn), post: async () => {} },
    })
  }
  start()
  const channel = process.env.TEST_BROWSER || (windows ? 'msedge' : 'chrome')
  browser = await chromium.launch({ channel, headless: true })
  console.log(process.platform, process.arch, channel, browser.version())
  const page = await browser.newPage({ viewport: { width: 1200, height: 850 } })
  page.setDefaultTimeout(office ? 35000 : 12000)
  const errors = [],
    calls = []
  let staged, result, draft
  page.on('pageerror', (e) => errors.push(e.message))
  await page.route('**/*', async (route) => {
    const url = new URL(route.request().url())
    if (url.origin !== 'https://review.test' || !/^\/[a-z]+\.(mjs|html|css)$/.test(url.pathname)) {
      errors.push('Unexpected network request')
      return route.abort()
    }
    const type = url.pathname.endsWith('.mjs') ? 'javascript' : url.pathname.split('.').pop()
    await route.fulfill({ contentType: 'text/' + type, body: await readFile('plugin' + url.pathname) })
  })
  await page.exposeFunction('request', async (name, input) => {
    calls.push(name)
    assert.ok(!['installPreview', 'submit', 'dock'].includes(name))
    const value = await handlers[name](input, { panel: { id: 'review-side' } })
    if (name === 'planCrops') staged = value
    if (name === 'prefill') result = value
    if (name === 'draft') draft = input.notes
    return value
  })
  await page.exposeFunction('wordData', () => readFile('.test/中文 示例.docx', 'base64'))
  await page.addInitScript(() => {
    window.orca = { on() {}, plugin: { on() {}, request: window.request } }
    document.addEventListener('click', (e) => {
      if (!e.target.closest('.file-row')) return
      const start = performance.now()
      window.firstPaint = new Promise((resolve) => {
        const observer = new MutationObserver(() => {
          if (!document.getElementById('quickPreview')) return
          observer.disconnect()
          requestAnimationFrame(() => requestAnimationFrame(() => resolve(performance.now() - start)))
        })
        observer.observe(document.querySelector('main'), { childList: true })
        setTimeout(() => observer.disconnect(), 10000)
      })
    }, true)
  })
  await page.goto('https://review.test/panel.html')
  const ready = async (n, mode = '内置') => {
    await page.waitForSelector('#renderer:enabled', { state: 'attached' })
    await page.waitForSelector('.page[data-page="' + n + '"] .marks')
    assert.equal(await page.isVisible('#renderer'), windows)
    assert.equal(await page.textContent('#renderer'), mode)
  }
  const annotate = async (comment) => {
    await page.click('#ask')
    await page.fill('#comment', comment)
    await page.click('#save')
  }
  const checkLens = async (x, y, click = true) => {
    await page.mouse.move(x, y)
    const lens = await page.locator('.lens').boundingBox({ timeout: 2000 })
    const view = await page.locator('#viewport').boundingBox()
    assert.ok(lens && lens.x >= view.x && lens.y >= view.y)
    assert.ok(lens.x + lens.width <= view.x + view.width && lens.y + lens.height <= view.y + view.height)
    const outside = (b) =>
      !b ||
      b.x + b.width <= lens.x ||
      b.x >= lens.x + lens.width ||
      b.y + b.height <= lens.y ||
      b.y >= lens.y + lens.height
    assert.ok(outside({ x, y, width: 0, height: 0 }))
    assert.ok(outside(await page.locator('#ask').boundingBox()))
    assert.ok(outside(await page.locator('#delivery').boundingBox()))
    if (!click) return
    await page.mouse.click(x, y)
    assert.equal(await page.locator('.lens').count(), 0)
  }
  async function checkQuickPreview(start, type) {
    const preview = await page.waitForSelector('#quickPreview')
    const first = Math.round(await page.evaluate(() => window.firstPaint))
    assert.match(await page.textContent('#notice'), /只读预览/)
    const pixels = await preview.screenshot()
    assert.ok(await page.evaluate(async (png) => {
      const image = await createImageBitmap(new Blob([Uint8Array.fromBase64(png)]))
      const ctx = new OffscreenCanvas(image.width, image.height).getContext('2d')
      ctx.drawImage(image, 0, 0)
      const data = ctx.getImageData(0, 0, image.width, image.height).data
      return data.some((c, i) => i % 4 === 0 && c < 160 && data[i + 3] === 255)
    }, pixels.toString('base64')))
    await preview.click({ force: true })
    assert.equal(await page.isVisible('#ask'), false)
    await preview.waitForElementState('hidden')
    await ready(1, 'Office')
    console.log(type, 'first visible', first, 'ms, Office ready', Date.now() - start, 'ms')
  }
  const deckStart = Date.now()
  await page.getByText('原生图表测试.pptx').click()
  const switchMode = async (label, display, n) => {
    const before = await page
      .locator('.page')
      .nth(n - 1)
      .elementHandle()
    await page.click('#renderer')
    assert.deepEqual(await page.locator('#options button').allTextContents(), [
      'Office 高保真',
      '内置预览',
    ])
    await page.locator('#options').getByRole('button', { name: label, exact: true }).click()
    await page.waitForFunction((el) => !el.isConnected, before)
    await ready(n, display)
  }
  const narrowPreview = async () => {
    await page.setViewportSize({ width: 460, height: 640 })
    await page.waitForFunction(() => document.querySelector('.page').clientWidth < 460)
    const box = await page.locator('.page').first().boundingBox()
    const at = (x, y) => [box.x + box.width * x, box.y + box.height * y]
    // Cell padding, a small chart column and the whole chart at the same zoom.
    await checkLens(...at(0.91, 0.565), false)
    await checkLens(...at(0.185, 0.7), false)
    await page.keyboard.down('Shift')
    await page.mouse.move(...at(0.185, 0.71))
    assert.equal(await page.locator('.lens').count(), 0)
    await page.keyboard.up('Shift')
    await page.mouse.move(...at(0.98, 0.98))
    assert.equal(await page.locator('.lens').count(), 0)
    await page.click('#area')
    await page.mouse.move(...at(0.03, 0.04))
    await page.mouse.down()
    await page.mouse.move(...at(0.09, 0.11))
    await page.waitForSelector('.lens')
    await page.mouse.move(...at(0.85, 0.85))
    await page.waitForSelector('.lens', { state: 'detached' })
    await page.mouse.up()
    const grip = page.locator('.grip').last()
    const corner = await grip.boundingBox({ timeout: 2000 })
    await page.mouse.move(corner.x + 5, corner.y + 5)
    await page.mouse.down()
    await page.mouse.move(...at(0.6, 0.65))
    await page.mouse.up()
    assert.ok((await page.locator('.selection .mark').boundingBox()).width < 0.62 * box.width)
    await page.click('#text')
    await page.setViewportSize({ width: 1200, height: 850 })
    await page.waitForFunction(() => document.querySelector('.page').clientWidth > 900)
  }
  if (office) {
    await checkQuickPreview(deckStart, 'PPTX')
    await narrowPreview()
    await switchMode('内置预览', '内置', 1)
    await switchMode('Office 高保真', 'Office', 1)
    await switchMode('内置预览', '内置', 1)
    await page.reload()
    await ready(1)
  }
  await ready(1)
  if (failure) assert.match(await page.textContent('#notice'), /Office 暂不可用/)
  assert.equal(await page.locator('#slides button').count(), 2)
  await narrowPreview()
  const box = await page.locator('.page').first().boundingBox()
  const at = (x, y) => [box.x + box.width * x, box.y + box.height * y]
  await page.mouse.move(...at(0.91, 0.565))
  assert.equal(await page.locator('.lens').count(), 0)
  await page.mouse.click(...at(0.185, 0.7))
  await annotate('改成红色')
  await page.click('#direct')
  await page.click('#insert')
  await page.waitForSelector('#options textarea')
  assert.match(result.message, /一月/)
  assert.deepEqual(draft[0].bar, [0, 4])
  await page.click('#dismiss')
  await page.click('#discard')
  await page.getByText('确认删除副本').click()
  await page.waitForSelector('#reviewBar', { state: 'hidden' })
  await assert.rejects(readFile(result.revision.file), { code: 'ENOENT' })
  await page.click('.pin')
  await page.click('#deleteNote')
  await page.waitForFunction(() => document.querySelector('#count').textContent === '0')
  await checkLens(...at(0.835, 0.493))
  await annotate('改为 60')
  await page.waitForFunction(() => document.querySelector('#count').textContent === '1')
  await page.click('#next')
  await ready(2)
  await checkLens(...at(0.222, 0.835))
  await annotate('把这一列改成红色')
  await page.waitForFunction(() => document.querySelector('#count').textContent === '2')
  await page.click('#direct')
  await page.click('#insert')
  await page.waitForSelector('#options textarea')
  assert.equal(draft[0].quote, '42')
  assert.ok(draft[1].picture && draft[1].parentRect && draft[1].rect[2] < 0.15)
  assert.equal(result.status, 'unavailable')
  const manifest = result.message.match(/清单「([^」]+)」/)[1]
  if (!windows) {
    const base = process.platform === 'darwin' ? 'Library/Application Support' : 'data'
    assert.equal(
      path.dirname(path.dirname(manifest)),
      path.join(tmp, base, 'OrcaDocumentReview/requests'),
    )
  }
  const review = JSON.parse(await readFile(manifest, 'utf8'))
  assert.deepEqual(
    review.notes.map((n) => n.page),
    [1, 2],
  )
  assert.ok(!review.notes[0].screenshot)
  assert.equal(review.notes[0].anchor.row, 2)
  assert.equal(review.notes[0].anchor.col, 2)
  assert.match(review.notes[1].anchor.media, /ppt\/media\//)
  assert.equal(review.notes[1].anchor.inShape.length, 4)
  for (let i = 1; i <= staged.length; i++) {
    const image = await readFile(path.resolve(path.dirname(manifest), i + '.png'))
    assert.equal(image.toString('ascii', 1, 4), 'PNG')
    assert.ok(image.readUInt32BE(16) > 20 && image.readUInt32BE(20) > 20)
  }
  assert.deepEqual(await readFile(result.revision.file), await readFile('.test/原生图表测试.pptx'))
  const prepared = result.revision.file
  await page.click('#dismiss')
  await page.click('#direct')
  await page.click('#insert')
  await page.waitForSelector('#options textarea')
  assert.equal(result.revision.file, prepared)
  await page.click('#dismiss')
  const previous = await page.locator('.page').last().elementHandle()
  await page.click('#reload')
  await previous.waitForElementState('hidden')
  await ready(2)
  assert.equal(await page.textContent('#count'), '2')
  if (office) {
    // An older auto setting should prefer Office even with an existing built-in draft.
    const { locations } = await import('../plugin/local.mjs')
    const { dir } = locations(path.join(workspace.path, '原生图表测试.pptx'), '')
    await writeFile(path.join(dir, 'renderer'), 'auto')
    const oldPage = await page.locator('.page').last().elementHandle()
    await page.click('#reload')
    await page.waitForFunction((el) => !el.isConnected, oldPage)
    await ready(2, 'Office')
    assert.equal(await page.textContent('#count'), '0')
    await switchMode('内置预览', '内置', 2)
    assert.equal(await page.textContent('#count'), '2')
  }
  await copyFile('.test/演示 示例.pptx', result.revision.file)
  const sourceToken = (
    await handlers.choose(
      { file: path.join(workspace.path, '原生图表测试.pptx') },
      { panel: { id: 'review-side' } },
    )
  ).token
  const sourceCall = (name, input) =>
    handlers[name]({ ...input, token: sourceToken }, { panel: { id: 'review-side' } })
  await sourceCall('open', { file: path.join(workspace.path, '原生图表测试.pptx'), mode: 'portable' })
  await assert.rejects(sourceCall('discardDraft', { id: prepared }), /已保留文件/)
  assert.deepEqual(await readFile(prepared), await readFile('.test/演示 示例.pptx'))
  await page.waitForFunction(() => document.querySelector('#filename').textContent.includes('修订 1'))
  await ready(2)
  assert.equal(await page.textContent('#count'), '0')
  assert.equal(await page.textContent('#position'), '2 / 2')
  await page.waitForSelector('#compare')
  // The first review is text on slide 1. The revision has different content
  // at those coordinates, even when the page number stays the same.
  await page.click('#prev')
  await ready(1)
  assert.equal(await page.locator('.reviewed').count(), 0, 'revision must not reuse original text marks')
  await page.click('#before')
  await page.waitForSelector('#before[aria-pressed=true]')
  await page.waitForSelector('.page[data-page="1"] .reviewed.text')
  await page.click('#nextNote')
  assert.equal(await page.textContent('#reviewIndex'), '2 / 2')
  await page.waitForSelector('.page[data-page="2"] .reviewed.area')
  await page.click('#after')
  await page.waitForSelector('#after[aria-pressed=true]')
  await ready(2)
  assert.equal(await page.locator('.reviewed').count(), 0, 'revision must not reuse original area marks')
  assert.equal(await page.textContent('#position'), '2 / 2')
  await page.click('#reviewIndex')
  await page.getByText('继续修改此处').click()
  await page.waitForSelector('#comment')
  await page.click('#cancel')
  assert.equal(await page.locator('.reviewed').count(), 0)
  assert.deepEqual(await readFile(prepared), await readFile('.test/演示 示例.pptx'))
  await page.click('#finish')
  await page.waitForSelector('#reviewBar', { state: 'hidden' })
  await page.click('#choose')
  const wordStart = Date.now()
  await page.locator('#options').getByText('中文 示例.docx').click()
  if (office) {
    await checkQuickPreview(wordStart, 'DOCX')
    await switchMode('内置预览', '内置', 1)
  }
  await ready(1)
  await page.locator('.page').last().scrollIntoViewIfNeeded()
  await ready(2)
  assert.equal(await page.locator('.page').count(), 2)
  // Inspect a real fraction in the text layer, then verify its screenshot.
  const { symbol, glyph, cell } = await page.evaluate(async () => {
    const { portableView } = await import('./portable.mjs')
    const raw = await window.wordData()
    const view = await portableView(new Blob([Uint8Array.fromBase64(raw)]), false)
    const { locateNotes } = await import('./anchors.mjs')
    const [paragraph, cellNote] = await locateNotes(new Blob([Uint8Array.fromBase64(raw)]), false, [
      { quote: 'Conclusion' },
      { quote: '75%' },
    ])
    if (!paragraph.anchor?.paragraph || cellNote.anchor?.row !== 2 || cellNote.anchor.col !== 2)
      throw Error('Word anchor mismatch')
    const cell = (await view.page(1)).chars.find(([c]) => c === '7').slice(1)
    const { formulas, chars } = await view.page(2)
    view.close()
    if (
      !chars
        .map((c) => c[0])
        .join('')
        .includes('实验记录')
    )
      throw Error('Missing Word text')
    return { cell, symbol: formulas[0].symbols[0], glyph: chars.find(([c]) => c === '结').slice(1) }
  })
  const word = page.locator('.page').last()
  const center = async ([x, y, w, h]) => {
    await word.evaluate((el) => el.scrollIntoView({ block: 'start' }))
    const b = await word.boundingBox()
    return [b.x + b.width * (x + w / 2), b.y + b.height * (y + h / 2)]
  }
  await page.click('#minus')
  await page.click('#minus')
  await page.click('#minus')
  await page.locator('#viewport').evaluate((el) => {
    el.scrollTop = 0
  })
  const first = await page.locator('.page').first().boundingBox()
  const second = await word.boundingBox()
  await page.mouse.move(
    first.x + (cell[0] + cell[2] / 2) * first.width,
    first.y + (cell[1] + cell[3] / 2) * first.height,
  )
  await page.mouse.down()
  await page.mouse.move(
    second.x + (glyph[0] + glyph[2] / 2) * second.width,
    second.y + (glyph[1] + glyph[3] / 2) * second.height,
    { steps: 5 },
  )
  await page.mouse.up()
  assert.equal(await page.locator('.selection').count(), 2)
  await page.click('#ask')
  assert.match(await page.textContent('#quote'), /75%[\s\S]*实验记录/)
  await page.click('#cancel')
  await checkLens(...(await center(glyph)), false)
  await page.click('#fit')
  await page.mouse.move(...(await center(glyph)))
  assert.equal(await page.locator('.lens').count(), 0)
  await page.keyboard.press('Control+f')
  await page.fill('#findText', '实验记录')
  await page.waitForSelector('.found.chosen')
  await page.fill('#goto', '1')
  await page.press('#goto', 'Enter')
  await page.waitForFunction(() => document.getElementById('position').textContent === '1 / 2')
  await page.click('#findNext')
  await page.waitForFunction(() => document.getElementById('position').textContent === '2 / 2')
  await page.click('#findClose')
  await page.mouse.dblclick(...(await center(glyph)))
  await page.waitForSelector('#ask')
  await page.keyboard.press('Escape')
  await checkLens(...(await center(symbol)))
  await annotate('把分子改成 3')
  await page.click('#direct')
  await page.click('#insert')
  await page.waitForSelector('#options textarea')
  assert.match(result.message, /expression/)
  assert.ok(draft[0].math)
  assert.equal(draft[0].quote, '1')
  assert.doesNotMatch(result.message, /review\.json/)
  const shot = result.message.match(/蓝框定位图 (.+?\/1\.png)/)[1]
  assert.equal((await readFile(shot)).toString('ascii', 1, 4), 'PNG')
  await page.click('#dismiss')
  start()
  await page.click('#history')
  await page.waitForSelector('#dialog[open]')
  await page.getByText('本机存储与清理').click()
  await page.waitForSelector('[aria-label="自动清理期限"]')
  await page.click('#dismiss')
  await page.click('#recover')
  await page.waitForFunction(() => document.querySelector('#notice').textContent.includes('取回'))
  assert.equal(await page.textContent('#count'), '1')
  await page.click('#finish')
  await page.waitForSelector('#reviewBar', { state: 'hidden' })
  // Persist a batch larger than a panel message across a real worker restart.
  const file = path.join(workspace.path, '中文 示例.docx')
  const call = (name, input) => handlers[name](input, { panel: { id: 'review-side' } })
  const { token } = await call('choose', { file })
  await call('open', { token, file, mode: 'portable' })
  const long = JSON.stringify([{ ...draft[0], quote: '中英🎉'.repeat(16000) + '终' }])
  for (let offset = 0; offset < long.length; offset += 12000)
    await call('notesPart', { token, id: 'large', offset, chunk: long.slice(offset, offset + 12000) })
  await call('draft', { token, notesRef: 'large' })
  start()
  const reopened = await call('choose', { file })
  assert.ok((await call('open', { ...reopened, file, mode: 'portable' })).segmented)
  let raw = ''
  for (;;) {
    const part = await call('readPart', { ...reopened, offset: raw.length })
    raw += part.text
    if (!part.more) break
  }
  assert.deepEqual(JSON.parse(raw).notes, JSON.parse(long))
  if (stress && office) {
    const { hash, locations } = await import('../plugin/local.mjs')
    for (const ext of ['pptx', 'docx']) {
      const title = '压力测试.' + ext
      const file = path.join(workspace.path, title)
      const { cache } = locations(file, hash(await readFile(file)))
      const rendered = async () => (await readdir(cache)).filter((s) => s.endsWith('.png')).sort()
      await page.click('#choose')
      const start = Date.now()
      await page.locator('#options').getByText(title).click()
      await checkQuickPreview(start, title)
      assert.equal(await page.locator('.page').count(), 100)
      assert.deepEqual(await rendered(), ['1.png'])
      await page.evaluate(() => {
        const nav = document.getElementById('slides')
        if (nav.hidden) document.querySelectorAll('.page')[72].scrollIntoView({ block: 'center' })
        else nav.children[72].click()
      })
      await ready(73, 'Office')
      assert.deepEqual(await rendered(), ['1.png', '73.png'])
      const layout = ext === 'pptx' ? '73.slide-v8.json' : '73.layout-v4.json'
      const { chars } = JSON.parse(await readFile(path.join(cache, layout), 'utf8'))
      assert.match(chars.map(([c]) => c).join(''), /073/)
    }
  } else if (stress) await (await import('./scale.mjs')).runScale(page)
  assert.deepEqual(errors, [])
  if (!office) assert.ok(!calls.some((n) => ['page', 'thumbs', 'installPreview', 'submit'].includes(n)))
  console.log(
    office ? 'Office switch' : failure ? 'Fallback' : 'Clean install',
    'Offline DOCX/PPTX, magnifier, table text, picture bar, two-page notes, crops, copy, draft and resume passed.',
  )
} catch (error) {
  if (browser) {
    const page = browser.contexts()[0]?.pages()[0]
    if (page) {
      console.error(
        await page
          .locator('body')
          .innerText()
          .catch(() => ''),
      )
      await page.screenshot({ path: '.test/portable-failure.png' })
    }
  }
  throw error
} finally {
  await browser?.close()
  await rm(tmp, { recursive: true, force: true })
}
