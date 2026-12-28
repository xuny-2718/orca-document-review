import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { JSDOM } from 'jsdom'

async function setup(entry) {
  const html = await readFile(new URL('../plugin/' + entry, import.meta.url), 'utf8')
  const { window } = new JSDOM(html)
  const { document, HTMLElement, HTMLImageElement, HTMLDialogElement } = window
  const $ = (id) => document.getElementById(id)
  Object.assign(globalThis, { document, innerWidth: 1200, Image: window.Image, Option: window.Option })
  HTMLDialogElement.prototype.close = function () {
    this.open = false
  }
  HTMLDialogElement.prototype.showModal = function () {
    this.open = true
  }
  HTMLImageElement.prototype.decode = async () => {}
  HTMLElement.prototype.setPointerCapture = HTMLElement.prototype.scrollIntoView = () => {}
  HTMLElement.prototype.getBoundingClientRect = function () {
    const top = this.dataset.page ? (this.dataset.page - 1) * 1000 - $('viewport').scrollTop : 0
    return { top, bottom: top + 1000, left: 0, width: 1000, height: 1000 }
  }
  for (const prop of ['clientWidth', 'clientHeight'])
    Object.defineProperty(HTMLElement.prototype, prop, { value: 1000 })
  globalThis.requestAnimationFrame = (fn) => setImmediate(fn)
  globalThis.cancelAnimationFrame = clearImmediate
  globalThis.ResizeObserver = class {
    observe() {}
  }
  globalThis.IntersectionObserver = class {
    constructor(fn) {
      this.fn = fn
    }
    observe(target) {
      const enter = () => this.fn([{ target, isIntersecting: true }])
      if (!target.hidden) return enter()
      const observer = new window.MutationObserver(() => {
        if (target.hidden) return
        observer.disconnect()
        enter()
      })
      observer.observe(target, { attributeFilter: ['hidden'] })
    }
    unobserve() {}
    disconnect() {}
  }

  return { window, document, $ }
}

test('omit unresolved Word anchors and keep unique matches', async (t) => {
  const xml = '<body><p><t>Title</t></p><p><t>Title</t></p><p><t>Unique</t></p></body>'
  const { window } = new JSDOM(xml, { contentType: 'application/xml' })
  const previous = globalThis.DOMParser
  globalThis.DOMParser = window.DOMParser
  t.after(() => {
    if (previous === undefined) delete globalThis.DOMParser
    else globalThis.DOMParser = previous
    window.close()
  })
  const { Package } = await import('../plugin/ooxml.mjs')
  const { locateNotes } = await import('../plugin/anchors.mjs')
  t.mock.method(Package, 'open', async () => ({ xml: async () => window.document, close() {} }))
  const notes = [
    { kind: 'text', quote: 'Missing' },
    { kind: 'area', quote: '' },
    { kind: 'text', quote: 'Title' },
    { kind: 'text', quote: 'Unique' },
  ]
  const result = await locateNotes(new Blob(), false, notes)
  for (const note of result.slice(0, 3)) assert.equal(Object.hasOwn(note, 'anchor'), false)
  assert.deepEqual(result[3].anchor, { paragraph: 3, nonspaceOffset: 0 })
})

test('send JSON-only requests for inline and chunked notes', async () => {
  const { $ } = await setup('index.html')
  const parts = []
  const submissions = []
  let change, notes
  globalThis.orca = {
    document: { onDidChange: (fn) => (change = fn) },
    plugin: {
      on() {},
      async request(name, input) {
        if (name === 'find') return { token: 'sample', matches: ['sample.docx'] }
        if (name === 'open') return { sizes: [[600, 600]], notes }
        if (name === 'page') return { data: '{"chars":[],"objects":[],"image":"AA=="}' }
        if (name === 'notesPart') parts.push(input)
        if (name === 'submit') submissions.push(input)
        return true
      },
    },
  }
  await import('../plugin/editor.mjs?json')
  for (const size of [1, 50000]) {
    const note = { id: 'sample', page: 1, rect: [0, 0, 0.1, 0.1], kind: 'text', quote: 'Sample' }
    notes = [{ ...note, comment: 'x'.repeat(size), anchor: { formula: 1, expression: undefined } }]
    await change({ fileType: 'docx', content: { bytes: new Uint32Array([size]).buffer } })
    await $('current').onclick()
  }
  assert.equal(submissions.length, 2)
  for (const input of [...parts, ...submissions])
    assert.deepEqual(input, JSON.parse(JSON.stringify(input)))
  assert.deepEqual(submissions[0].notes[0].anchor, { formula: 1 })
  assert.equal(Object.hasOwn(submissions[1], 'notes'), false)
  assert.ok(parts.length > 1 && parts.every((part) => part.id === submissions[1].notesRef))
  assert.equal(parts.map((part) => part.chunk).join(''), JSON.stringify(notes))
})

test('editor drag, cross-page draft, edit, delete, delivery error and auto-refresh', async (t) => {
  const { window, document, $ } = await setup('index.html')
  let change,
    submitted,
    drafts = [],
    accept = false,
    sends = 0,
    docks = 0,
    currentSends = 0,
    currentStatus = 'unknown',
    matches = ['D:/fake.docx'],
    opened,
    version = 0
  const bytes = () => ({ fileType: 'docx', content: { bytes: new Uint8Array([version]).buffer } })
  globalThis.orca = {
    document: {
      onDidChange: (fn) => {
        change = fn
      },
      get: async () => bytes(),
    },
    plugin: {
      on() {},
      request: async (name, input) => {
        assert.deepEqual(input, JSON.parse(JSON.stringify(input)))
        switch (name) {
          case 'dock':
            docks++
            return true
          case 'find':
            return { token: 't' + version, matches, root: 'D:/' }
          case 'open':
            opened = input.file
            return {
              sizes: [
                [600, 600],
                [600, 600],
              ],
              notes: drafts,
            }
          case 'page':
            return {
              data: JSON.stringify({
                chars: [
                  ['中', 0.1, 0.1, 0.1, 0.1],
                  ['A', 0.2, 0.1, 0.1, 0.1],
                ],
                objects: [[0.1, 0.4, 0.7, 0.3]],
                image: 'AA==',
              }),
            }
          case 'chats':
            return [
              { id: 'new:third', agent: 'third', provider: 'Third Agent', create: true },
              {
                id: 'new:dsh:api',
                provider: 'DeepSeek',
                title: 'DeepSeek-V4.1-Flash · API',
                create: true,
              },
              { id: 'chat', provider: 'Codex', title: '测试', state: 'done' },
              { id: 'pending', provider: 'DeepSeek', title: '审批', state: 'blocked' },
            ]
          case 'draft':
            drafts = input.notes
            return true
          case 'prefill':
            assert.ok(!input.send)
            assert.equal(input.notes.length, 2)
            return accept ? { status: 'occupied', message: '保留已有内容' } : { status: 'inserted' }
          case 'submit':
            if (input.current) {
              currentSends++
              if (!accept) throw Error(currentStatus)
              return { receipt: 'accepted' }
            }
            sends++
            submitted = input
            if (!accept) throw Error('未发送')
            return { receipt: 'ticket-001' }
          default:
            throw Error(name)
        }
      },
    },
  }
  await import('../plugin/editor.mjs')
  const flush = () => new Promise((r) => setImmediate(r))
  await change(bytes())
  await flush()
  assert.equal(docks, 0, 'chat file link uses only the host editor')
  assert.equal($('filename').textContent, 'fake.docx')
  assert.equal($('filename').parentElement.tagName, 'HEADER')
  assert.equal($('filename').title, 'D:/fake.docx')
  await change(bytes())
  await $('reload').onclick()
  assert.equal(docks, 0)
  await Promise.all([$('dock').onclick(), $('dock').onclick()])
  assert.equal(docks, 1, 'only explicit requests open the right panel, once per click burst')
  assert.equal($('dock').disabled, false)
  const drag = (n, comment) => {
    $('viewport').scrollTop = (n - 1) * 1000
    const page = $('pages').children[n - 1]
    page.onpointerdown({ target: page, button: 0, clientX: 110, clientY: 110, pointerId: 1 })
    page.onpointermove({ clientX: 290, clientY: 180 })
    page.onpointerup({ clientX: 290, clientY: 180 })
    assert.equal($('ask').hidden, false)
    assert.equal($('editor').hidden, true)
    $('ask').click()
    assert.equal($('quote').textContent, '中A')
    assert.equal(document.activeElement, $('comment'))
    assert.equal(document.querySelector('aside').hidden, true)
    assert.equal($('deleteNote').hidden, true)
    $('comment').value = comment
    $('save').click()
  }
  $('viewport').scrollTop = 0
  const wheel = new window.WheelEvent('wheel', {
    ctrlKey: true,
    deltaY: -100,
    clientX: 350,
    clientY: 250,
    cancelable: true,
  })
  const initialWidth = parseFloat($('pages').style.width)
  assert.equal($('viewport').dispatchEvent(wheel), false)
  assert.ok(parseFloat($('pages').style.width) > initialWidth)
  $('fit').click()
  assert.equal(parseFloat($('pages').style.width), initialWidth)
  $('plus').click()
  assert.equal($('viewport').scrollTop, 0)
  $('fit').click()
  const page = $('pages').firstElementChild
  const pointer = { button: 0, pointerId: 2, target: page, clientX: 95, clientY: 500 }
  page.onpointermove(pointer)
  assert.equal(page.querySelector('.hover').hidden, false)
  page.onpointerleave()
  assert.equal(page.querySelector('.hover').hidden, true)
  page.onpointerdown(pointer)
  page.onpointerup(pointer)
  assert.equal($('ask').hidden, false)
  document.dispatchEvent(
    new window.KeyboardEvent('keydown', { key: 'X', ctrlKey: true, shiftKey: true }),
  )
  assert.equal($('editor').hidden, false)
  assert.equal(document.querySelector('aside').hidden, true)
  assert.equal(document.activeElement, $('comment'))
  assert.ok($('editor').style.left)
  assert.equal(page.querySelector('.mark').style.width, '70%')
  $('comment').value = '图片'
  $('comment').dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', isComposing: true }))
  assert.equal($('editor').hidden, false)
  $('cancel').click()
  assert.equal($('editor').hidden, true)
  drag(1, '文字')
  $('area').click()
  drag(2, '区域')
  await flush()
  assert.equal(sends, 0)
  assert.equal(drafts.length, 2)
  assert.equal(document.querySelectorAll('.pin').length, 2)
  t.mock.timers.enable({ apis: ['setTimeout'] })
  const original = structuredClone(drafts)
  const pin = page.querySelector('.pin')
  $('viewport').scrollTop = 0
  page.onpointerdown(pointer)
  page.onpointermove({ ...pointer, clientX: 215, clientY: 645 })
  page.onpointermove({ ...pointer, clientX: 395, clientY: 690 })
  await flush()
  assert.equal(Math.round(parseFloat(page.querySelector('.selection .mark').style.width)), 30)
  assert.equal(page.querySelector('.pin'), pin)
  document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape' }))
  page.onpointerup({ ...pointer, clientX: 395, clientY: 690 })
  assert.equal(page.querySelector('.selection'), null)
  assert.equal($('ask').hidden, true)
  assert.equal(page.querySelector('.pin'), pin)
  page.onpointerdown(pointer)
  page.onpointermove({ ...pointer, clientX: 395, clientY: 690 })
  page.onlostpointercapture()
  await flush()
  assert.equal(page.querySelector('.selection'), null)
  assert.deepEqual(drafts, original)
  const undoKey = () =>
    new window.KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true })
  assert.equal(page.querySelectorAll('.marks button').length, 1)
  page.querySelector('.pin').click()
  assert.equal($('deleteNote').hidden, false)
  $('deleteNote').click()
  assert.equal($('undoBar').hidden, false)
  assert.equal($('count').textContent, '1')
  assert.equal(document.querySelector('.pin').textContent, '1')
  assert.equal(document.querySelector('.pin').title, '区域')
  document.querySelector('.pin').click()
  assert.equal($('deleteNote').hidden, false)
  assert.equal($('undoBar').hidden, true)
  assert.equal($('comment').dispatchEvent(undoKey()), true)
  $('deleteNote').click()
  await flush()
  assert.deepEqual(drafts, [])
  assert.equal($('editor').hidden, true)
  assert.equal($('delivery').hidden, true)
  assert.equal(document.querySelector('.mark'), null)
  assert.match($('removed').textContent, /第 2 页/)
  $('undo').click()
  await flush()
  assert.deepEqual(drafts, [original[1]])
  assert.match($('removed').textContent, /第 1 页/)
  assert.equal(document.dispatchEvent(undoKey()), false)
  await flush()
  assert.deepEqual(drafts, original)
  assert.equal($('undoBar').hidden, true)
  assert.equal($('total').textContent, '2 条批注')
  const click = (label) =>
    [...$('list').querySelectorAll('button')].find((b) => b.textContent === label).click()
  click('编辑')
  $('comment').value = '修正'
  $('save').click()
  assert.match($('list').textContent, /修正/)
  click('删除')
  await flush()
  assert.equal(drafts.length, 1)
  assert.equal($('undoBar').hidden, false)
  t.mock.timers.tick(8000)
  assert.equal($('undoBar').hidden, true)
  assert.equal(document.dispatchEvent(undoKey()), true)
  $('text').click()
  drag(1, '标题')
  assert.equal($('undoBar').hidden, true)
  await flush()
  assert.equal($('send').disabled, true)
  assert.equal($('chats').options.length, 0)
  $('direct').click()
  await flush()
  assert.match($('chats').options[2].text, /V4\.1-Flash · API/)
  $('direct').click()
  $('chats').value = 'new:third'
  $('chats').onchange()
  assert.match($('send').textContent, /Third Agent/)
  assert.equal($('send').disabled, false)
  $('chats').value = 'pending'
  $('chats').onchange()
  assert.equal($('send').disabled, true)
  $('chats').value = 'new:dsh:api'
  $('chats').onchange()
  assert.match($('send').textContent, /DeepSeek/)
  assert.equal($('send').disabled, false)
  await $('discover').onclick()
  assert.equal($('chats').value, 'new:dsh:api')
  assert.equal($('destination').hidden, true)
  assert.equal($('total').textContent, '2 条批注')
  $('reviewNotes').click()
  assert.equal(document.querySelector('aside').hidden, false)
  $('close').click()
  $('direct').click()
  assert.equal($('direct').getAttribute('aria-expanded'), 'true')
  document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape' }))
  assert.equal($('destination').hidden, true)
  $('direct').click()
  $('pages').dispatchEvent(new window.Event('pointerdown', { bubbles: true }))
  assert.equal($('destination').hidden, true)
  for (const [status, expected] of [
    ['无法唯一识别当前聊天', /唯一识别/],
    ['当前聊天正在回复', /正在回复/],
    ['未取得接收回执', /回执/],
  ]) {
    currentStatus = status
    await $('current').onclick()
    assert.match($('notice').textContent, expected)
    assert.equal(drafts.length, 2)
  }
  await $('insert').onclick()
  assert.match($('notice').textContent, /尚未发送/)
  assert.equal(sends, 0)
  assert.equal(drafts.length, 2)
  accept = true
  await $('insert').onclick()
  assert.equal($('dialog').open, true)
  assert.equal($('options').querySelector('textarea').value, '保留已有内容')
  $('dismiss').click()
  accept = false
  $('direct').click()
  assert.equal($('destination').hidden, false)
  await $('send').onclick()
  assert.equal(submitted.id, 'new:dsh:api')
  assert.equal($('notice').textContent, '未发送')
  $('chats').value = 'chat'
  $('chats').onchange()
  assert.match($('send').textContent, /Codex/)
  assert.equal(drafts.length, 2)
  accept = true
  await Promise.all([$('send').onclick(), $('send').onclick()])
  await flush()
  assert.equal(sends, 2)
  assert.equal(submitted.id, 'chat')
  assert.deepEqual(
    submitted.notes.map((n) => [n.page, n.kind]),
    [
      [1, 'text'],
      [2, 'area'],
    ],
  )
  assert.equal(drafts.length, 0)
  drag(1, '发送到当前聊天')
  await Promise.all([$('current').onclick(), $('current').onclick()])
  await flush()
  assert.equal(currentSends, 4)
  assert.equal(drafts.length, 0)
  assert.match($('notice').textContent, /已发送到当前聊天/)
  $('viewport').scrollTop = 1020
  version++
  await change(bytes())
  assert.equal($('viewport').scrollTop, 1020)
  assert.match($('notice').textContent, /文件已更新/)
  assert.equal(docks, 1)
  matches = ['D:/甲/相同.docx', 'D:/乙/相同.docx']
  version++
  await change(bytes())
  assert.equal($('dialog').open, true)
  assert.equal($('notice').hidden, true)
  assert.equal($('options').lastChild.querySelector('small').textContent, '乙')
  assert.equal(opened, 'D:/fake.docx')
  $('options').lastChild.click()
  await flush()
  assert.equal($('dialog').open, false)
  assert.equal(opened, matches[1])
  assert.equal(docks, 1)
  window.close()
})

test('right panel keeps chat separate, tracks files and ignores terminal-only changes', async (t) => {
  const { window, document, $ } = await setup('panel.html')
  t.after(() => window.close())
  assert.equal(document.hidden, true)
  const handlers = {}
  let poll
  const nativeInterval = globalThis.setInterval
  t.after(() => {
    globalThis.setInterval = nativeInterval
  })
  globalThis.setInterval = (fn) => {
    poll = fn
  }
  let releasePage
  const slowPage = new Promise((resolve) => {
    releasePage = resolve
  })
  let installs = 0
  let failOnce = true
  let ws = 'here',
    version = 'one',
    selected
  const files = ['D:/docs/中文.docx', 'D:/docs/双语.pptx']
  const subscribe = (name, handler) => (handlers[name] = handler)
  const flush = () => new Promise((resolve) => setImmediate(resolve))
  globalThis.orca = {
    on: subscribe,
    plugin: {
      on: subscribe,
      request: async (name, input) => {
        switch (name) {
          case 'catalog':
            return { root: 'D:/docs', workspaceId: ws, files }
          case 'context':
            return ws
          case 'choose':
            selected = input.file
            return { digest: version, token: 'token-' + version }
          case 'installPreview':
            if (++installs === 1) throw Error('离线')
            return true
          case 'open':
            return {
              sizes:
                selected === files[1]
                  ? [
                      [864, 486],
                      [864, 486],
                    ]
                  : [[612, 792]],
              notes: [],
              stamp: version,
            }
          case 'draft':
            return true
          case 'thumbs':
            assert.equal(input.single, true)
            return [input.start === 1 ? 'AA==' : 'AQ==']
          case 'version':
            return version
          case 'chats':
            return []
          case 'page':
            if (input.page === 2 && failOnce) {
              failOnce = false
              await slowPage
              throw Error('模拟页面加载失败')
            }
            return {
              data: JSON.stringify({
                image: 'AA==',
                native: true,
                chars: [
                  ['中', 0.2, 0.1, 0.1, 0.1],
                  ['A', 0.3, 0.1, 0.1, 0.1],
                  '\n',
                  ['阶', 0.7, 0.32, 0.02, 0.037],
                  ['段', 0.72, 0.32, 0.02, 0.037],
                  [' ', 0.74, 0.32, 0.006, 0.037],
                  ['数', 0.825, 0.32, 0.02, 0.037],
                  ['量', 0.845, 0.32, 0.02, 0.037],
                  '\n',
                  ['初', 0.7, 0.47, 0.02, 0.037],
                  ['期', 0.72, 0.47, 0.02, 0.037],
                  ['4', 0.825, 0.464, 0.01, 0.05],
                  ['2', 0.835, 0.464, 0.01, 0.05],
                ],
                objects: [
                  [0.05, 0.05, 0.8, 0.25],
                  [0.69, 0.31, 0.25, 0.3],
                ],
                parts: [
                  [[0.4, 0.1, 0.15, 0.1]],
                  [
                    [0.69, 0.31, 0.125, 0.15],
                    [0.815, 0.31, 0.125, 0.15],
                    [0.69, 0.46, 0.125, 0.15],
                    [0.815, 0.46, 0.125, 0.15],
                  ],
                ],
              }),
            }
          default:
            throw Error('unexpected request ' + name)
        }
      },
    },
  }
  await import('../plugin/editor.mjs?side')
  await flush()
  assert.equal($('dock').hidden, true)
  assert.equal($('choose').hidden, false)
  assert.equal($('dialog').open, false)
  assert.equal($('library').hidden, false)
  assert.equal($('files').children.length, 2)
  $('filter').value = '中文'
  $('filter').oninput()
  assert.equal($('files').children.length, 1)
  $('files').firstChild.click()
  await flush()
  assert.equal(selected, files[0])
  assert.equal(installs, 0, 'opening a document must not install packages')
  $('renderer').click()
  assert.match($('options').textContent, /PyPI/)
  assert.deepEqual(Array.from($('options').querySelectorAll('button'), b => b.textContent), [
    '安装 Office 预览组件', '内置预览',
  ])
  const install = $('options').querySelector('button')
  install.click()
  install.click()
  await flush()
  assert.equal(installs, 1)
  assert.match($('options').textContent, /离线/)
  install.click()
  await flush()
  assert.equal(installs, 2)
  assert.equal($('dialog').open, false)
  assert.equal($('pages').children.length, 1)
  await handlers['review.open']({ file: files[1] })
  assert.equal($('filename').textContent, '双语.pptx')
  assert.equal($('filename').parentElement, $('choose'))
  await flush()
  assert.equal($('slides').children.length, 2)
  assert.match($('slides').lastChild.lastChild.src, /jpeg;base64,AQ==/)
  assert.equal($('pages').lastChild.hidden, true)
  const second = $('pages').lastChild
  assert.match(second.firstChild.src, /jpeg;base64,AQ==/)
  assert.ok(failOnce, 'hidden slide must not request a full render')
  $('next').click()
  await flush()
  assert.equal(second.getAttribute('aria-busy'), 'true')
  releasePage()
  await flush()
  const retry = second.querySelector('button')
  assert.match(retry.textContent, /重新加载第 2 页/)
  retry.click()
  await flush()
  assert.equal(second.hasAttribute('aria-busy'), false)
  assert.match(second.firstChild.src, /png;base64,AA==/)
  assert.ok(second.querySelector('.marks'))
  $('prev').click()
  const title = $('pages').firstChild
  const point = { button: 0, pointerId: 1, target: title, clientX: 230, clientY: 150 }
  const detail = { ...point, clientX: 460 }
  title.onpointermove(detail)
  assert.equal(title.querySelector('.hover').style.width, '15%')
  assert.match($('ask').title, /Shift .*选整体/)
  title.onpointermove({ ...detail, shiftKey: true })
  assert.equal(title.querySelector('.hover').style.width, '80%')
  title.onpointerdown(detail)
  title.onpointerup(detail)
  $('ask').click()
  assert.equal(title.querySelector('.mark').style.width, '15%')
  $('cancel').click()
  title.onpointermove(point)
  assert.equal(title.querySelector('.hover').style.width, '80%')
  title.onpointerdown(point)
  title.onpointerup(point)
  $('ask').click()
  assert.equal($('target').textContent, '第 1 页 · 区域')
  assert.equal($('quote').textContent, '中A')
  $('comment').value = '编辑中'
  $('next').click()
  assert.equal($('pages').firstChild.hidden, false)
  $('cancel').click()
  title.onpointerdown(point)
  title.onpointerup({ ...point, clientX: 283 })
  $('ask').click()
  assert.equal($('target').textContent, '第 1 页 · 文字')
  assert.equal($('quote').textContent, '中')
  $('cancel').click()
  for (const [x, y, end, quote] of [
    [708, 340, 708, '阶段'],
    [742, 340, 704, '阶段'],
    [855, 342, 855, '数量'],
    [726, 483, 737, '期'],
    [708, 480, 870, '初期'],
    [829, 480, 829, '42'],
    [846, 480, 826, '42'],
    [838, 482, 844, '2'],
  ]) {
    const start = { ...point, clientX: x, clientY: y }
    title.onpointermove(start)
    assert.equal(title.querySelector('.hover').hidden, true)
    assert.equal($('ask').hidden, true)
    title.onpointerdown(start)
    title.onpointerup({ ...start, clientX: end })
    assert.equal($('ask').hidden, false)
    const copy = new window.Event('copy', { cancelable: true })
    let copied
    Object.defineProperty(copy, 'clipboardData', {
      value: {
        setData: (type, value) => {
          copied = value
        },
      },
    })
    document.dispatchEvent(copy)
    assert.equal(copied, quote)
    $('ask').click()
    assert.equal($('target').textContent, '第 1 页 · 文字')
    assert.equal($('quote').textContent, quote)
    $('cancel').click()
  }
  const padding = { ...point, clientX: 900, clientY: 545 }
  title.onpointermove(padding)
  assert.equal(title.querySelector('.hover').hidden, false)
  assert.equal($('ask').hidden, true)
  for (const shiftKey of [false, true]) {
    title.onpointerdown({ ...padding, shiftKey })
    title.onpointerup({ ...padding, shiftKey })
    $('ask').click()
    assert.equal($('target').textContent, '第 1 页 · 区域')
    assert.equal(title.querySelector('.mark').style.width, shiftKey ? '25%' : '12.5%')
    $('cancel').click()
  }
  const syncEmpty = () =>
    handlers['review.drafts']({ file: files[1], digest: version, token: 'other', notes: [] })
  title.onpointerdown(padding)
  title.onpointerup(padding)
  $('ask').click()
  $('comment').value = '检查数量'
  $('save').click()
  title.querySelector('.pin').click()
  $('comment').value = '更正数字'
  syncEmpty()
  assert.equal($('deleteNote').hidden, true)
  assert.equal($('comment').value, '更正数字')
  $('save').click()
  title.querySelector('.pin').click()
  $('deleteNote').click()
  assert.equal($('undoBar').hidden, false)
  syncEmpty()
  assert.equal($('undoBar').hidden, true)
  $('undo').click()
  assert.equal(title.querySelector('.pin'), null)
  title.onpointerdown(padding)
  title.onpointerup(padding)
  $('ask').click()
  $('comment').value = '更正数字'
  $('save').click()
  title.querySelector('.pin').click()
  $('deleteNote').click()
  assert.equal($('undoBar').hidden, false)
  $('slides').lastChild.click()
  assert.equal($('pages').firstChild.hidden, true)
  assert.equal($('pages').lastChild.hidden, false)
  $('plus').click()
  assert.equal($('position').textContent, '2 / 2')
  await handlers['workspace.changed']()
  assert.equal($('dialog').open, false)
  $('viewport').scrollLeft = 30
  version = 'two'
  await poll()
  assert.equal($('undoBar').hidden, true)
  $('undo').click()
  assert.equal($('count').textContent, '0')
  assert.match($('notice').textContent, /文件已更新/)
  assert.equal($('position').textContent, '2 / 2')
  assert.equal($('viewport').scrollLeft, 30)
  assert.equal($('slides').lastChild.getAttribute('aria-current'), 'page')
  document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowLeft' }))
  assert.equal($('position').textContent, '1 / 2')
  await flush()
  const many = Array.from({ length: 50 }, (_, i) => {
    const rect = [0.08 * (i % 10), 0.1 * Math.floor(i / 10), 0.04, 0.05]
    return { id: 'n' + i, kind: 'area', comment: '第 ' + i + ' 条', rect, lines: [rect], page: 1 }
  })
  handlers['review.drafts']({ file: files[1], digest: version, token: 'other', notes: many })
  const current = $('pages').firstChild
  const pins = [...current.querySelectorAll('.pin')]
  assert.equal(pins.length, 50)
  $('area').click()
  current.onpointerdown({ ...point, target: current })
  for (let x = 240; x < 900; x += 10) current.onpointermove({ clientX: x, clientY: 520 })
  await flush()
  assert.ok(current.querySelector('.selection'))
  current.onpointerup({ clientX: 900, clientY: 520 })
  assert.equal($('ask').hidden, false)
  assert.ok(pins.every((pin) => pin.isConnected))
  document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape' }))
  assert.equal(current.querySelector('.selection'), null)
  assert.ok(pins.every((pin) => pin.isConnected))
  ws = 'there'
  await handlers['workspace.changed']()
  await flush()
  assert.equal($('pages').children.length, 0)
  assert.equal($('dialog').open, false)
  assert.equal($('library').hidden, false)
  assert.equal($('filter').value, '')
})

test('automatic revision follow waits for a stable change, keeps the page and switches back', async (t) => {
  const { window, $ } = await setup('index.html')
  const original = 'D:/项目/图表.pptx',
    copy = 'D:/项目/图表 - 修订 1.pptx'
  const native = globalThis.setInterval
  let poll,
    load,
    showing,
    stamp = 'initial',
    sent = false
  globalThis.setInterval = (fn) => {
    poll = fn
  }
  t.after(() => {
    globalThis.setInterval = native
    window.close()
  })
  const flush = () => new Promise((resolve) => setImmediate(resolve))
  Object.defineProperty(window.HTMLImageElement.prototype, 'naturalWidth', { value: 1920 })
  window.HTMLCanvasElement.prototype.getContext = () => ({
    drawImage() {},
    getImageData() {
      return { data: new Uint8ClampedArray([32, 124, 200, 255]) }
    },
  })
  const note = {
    id: 'a',
    kind: 'area',
    picture: true,
    quote: '',
    page: 2,
    comment: '改成红色',
    rect: [0, 0, 0.2, 0.2],
    lines: [[0, 0, 0.2, 0.2]],
  }
  globalThis.orca = {
    document: {
      onDidChange: (fn) => {
        load = fn
      },
    },
    plugin: {
      on() {},
      request: async (name, input) => {
        switch (name) {
          case 'find':
            return { token: 'orig', matches: [original] }
          case 'choose':
            return { token: input.file, digest: input.file }
          case 'open':
            showing = input.file
            return {
              notes: sent ? [] : [note],
              sizes: [
                [600, 300],
                [600, 300],
              ],
              stamp,
            }
          case 'page':
            return { data: JSON.stringify({ image: 'AA==', chars: [] }) }
          case 'thumbs':
            return ['AA==', 'AA==']
          case 'submit':
            assert.equal(input.current, true)
            sent = true
            return { receipt: 'a', revision: { file: copy, stamp } }
          case 'history':
            return { files: [original, copy], backups: [] }
          case 'revision':
            assert.equal(input.file, copy)
            return stamp
          case 'version':
            return stamp
          case 'draft':
            return true
          default:
            throw Error('unexpected ' + name)
        }
      },
    },
  }
  await import('../plugin/editor.mjs?versions')
  const bytes = { fileType: 'pptx', content: { bytes: new Uint8Array([1]).buffer } }
  await load(bytes)
  await flush()
  $('slides').lastChild.click()
  await $('current').onclick()
  await poll()
  stamp = 'writing'
  await poll()
  stamp = 'saved'
  await poll()
  assert.equal(showing, original)
  await poll()
  assert.equal(showing, copy)
  await flush()
  assert.match($('notice').textContent, /图片选区看起来没有变化/)
  assert.equal($('pages').lastChild.hidden, false)
  assert.equal($('filename').textContent, '图表 - 修订 1.pptx')
  assert.equal($('filename').lastChild.textContent, ' - 修订 1.pptx')
  assert.ok(!$('previous') && !$('versionName'))
  await load(bytes)
  assert.equal(showing, copy)
  await $('history').onclick()
  assert.equal($('title').textContent, '版本历史')
  const rows = $('options').querySelectorAll('.version-row')
  assert.equal(rows.length, 2)
  assert.equal(rows[0].getAttribute('aria-current'), 'true')
  assert.equal(rows[0].disabled, true)
  assert.equal(rows[1].querySelector('small').textContent, '上一版')
  assert.equal(rows[1].title, original)
  rows[1].click()
  await flush()
  assert.equal($('filename').textContent, '图表.pptx')
  assert.equal(showing, original)
  assert.equal($('pages').lastChild.hidden, false)
  await $('history').onclick()
  assert.doesNotMatch($('options').textContent, /上一版/)
  $('options').querySelector('.version-row:not(:disabled)').click()
  await flush()
  assert.equal(showing, copy)
})
