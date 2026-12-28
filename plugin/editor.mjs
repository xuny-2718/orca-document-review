import { pageSpan, select, clamp } from './selection.mjs'
import { setupSearch } from './search.mjs'
import { bindPage, popoverPosition } from './interaction.mjs'
import { markup } from './shell.mjs'
document.body.innerHTML = markup
const inPanel = document.body.dataset.panel === 'right'
let reviewIndex = 0,
  comparing = false
let sourceBlob,
  review,
  portable,
  officeReady,
  windows = true
let stamp,
  openingPath,
  revision,
  watching = false,
  checking = false,
  comparisons = [],
  revisionSource,
  editorSource,
  docking = false,
  workspaceId,
  candidate,
  hoverTimer,
  dragPage,
  naturalWidth = 816

const $ = (id) => document.getElementById(id)
const viewport = $('viewport'),
  pages = $('pages'),
  aside = document.querySelector('aside')
const icons = {
  insert: 'M5 19L19 5M6 5H19V18',
  prev: 'M15 5L8 12L15 19',
  next: 'M9 5L16 12L9 19',
  minus: 'M5 12H19',
  plus: 'M5 12H19 M12 5V19',
  down: 'M6 9L12 15L18 9',
  chevron: 'M6 15L12 9L18 15',
  paper: 'M5 3H14L19 8V21H5Z M14 3V8H19 M8 12H16 M8 16H14',
  search: 'M17 10A7 7 0 1 1 3 10A7 7 0 1 1 17 10 M15 15L21 21',
  dock: 'M3 4H21V20H3Z M14 4V20',
  trash: 'M3 6H21 M9 6V3H15V6 M5 6L6 21H18L19 6 M10 10V17 M14 10V17',
  check: 'M5 12L10 17L19 7',
  type: 'M4 7V4H20V7 M12 4V20 M8 20H16',
  area: 'M8 4H4V8 M16 4H20V8 M20 16V20H16 M8 20H4V16 M4 12H4.1 M20 12H20.1 M12 4H12.1 M12 20H12.1',
  clock: 'M3 10A9 9 0 1 1 5 18 M3 4V10H9 M12 7V12L15 14',
  refresh: 'M4 10A8 8 0 0 1 18 6L20 9 M20 4V9H15 M20 14A8 8 0 0 1 6 18L4 15 M4 20V15H9',
  note: 'M4 4H20V16H10L4 21Z M8 8H16 M8 12H13',
}
for (const el of document.querySelectorAll('i')) {
  el.innerHTML =
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="' +
    icons[el.dataset.i] +
    '"/></svg>'
}

let token,
  file,
  digest,
  generation = 0,
  ready = false,
  busy = false
let notes = [],
  pending,
  active,
  mode = 'text',
  zoom = 1,
  saveQueue = Promise.resolve()
let observer,
  thumbObserver,
  slide = 0,
  aspect = 1
const slides = $('slides')
async function rpc(name, args = {}, key = token) {
  if (args.notes) {
    const data = JSON.stringify(args.notes)
    if (new TextEncoder().encode(data).length > 48000) {
      const id = crypto.randomUUID()
      for (let offset = 0; offset < data.length; offset += 12000)
        await rpc('notesPart', { id, offset, chunk: data.slice(offset, offset + 12000) }, key)
      args = { ...args, notesRef: id }
      delete args.notes
    }
  }
  const input = { ...args, token: key ?? null }
  if (file && key === token && name !== 'find' && name !== 'open')
    input.resume = { file, digest, ...(portable ? { pages: portable.sizes.length } : {}) }
  // The host accepts JSON values only, including inside optional anchor metadata.
  return orca.plugin.request(name, JSON.parse(JSON.stringify(input)), { timeoutMs: 115000 })
}
const element = (tag, text, cls) => {
  const el = document.createElement(tag)
  if (text != null) el.textContent = text
  if (cls) el.className = cls
  return el
}
function notice(message = '', error = false) {
  $('notice').textContent = message
  $('notice').hidden = !message
  $('notice').classList.toggle('error', error)
}
const fail = (e) => notice(e.message || String(e), true)
function button(text, fn, cls) {
  const el = element('button', text, cls)
  el.onclick = (e) => {
    e.stopPropagation()
    Promise.resolve(fn()).catch(fail)
  }
  return el
}
function dialog(title, ...options) {
  $('title').textContent = title
  $('options').replaceChildren(...options)
  if (!$('dialog').open) $('dialog').showModal()
}
$('dismiss').onclick = () => $('dialog').close()
function sidebar(show) {
  if (show) {
    clearCandidate()
    destination(false)
  }
  aside.hidden = !show
  $('toggle').classList.toggle('active', show)
}
sidebar(false)
if (inPanel) $('choose').prepend($('filename'))
$('choose').hidden = !inPanel
document.body.classList.toggle('browsing', inPanel)
$('library').hidden = !inPanel
$('dock').hidden = inPanel
$('reviewNotes').onclick = $('toggle').onclick = () => sidebar(aside.hidden)
$('close').onclick = () => sidebar(false)

// Two foreground slots. Background work never occupies both of them.
const pageText = new WeakMap()
const queue = []
let running = 0
function schedule(work, priority = 0, key = token) {
  return new Promise((resolve, reject) => {
    queue.push({ work, priority, key, resolve, reject })
    queue.sort((a, b) => b.priority - a.priority)
    drain()
  })
}
function drain() {
  while (queue.length && running < 2) {
    if (queue[0].priority < 0 && running) return
    const { work, key, resolve, reject } = queue.shift()
    if (key !== token) {
      resolve(null)
      continue
    }
    running++
    Promise.resolve(work())
      .then(resolve, reject)
      .finally(() => {
        running--
        drain()
      })
  }
}
function releaseDistantPages() {
  if (!ready || dragPage) return
  const loaded = Array.from(pages.querySelectorAll('.page .marks'), (node) => node.parentElement)
  if (loaded.length <= 8) return
  const current = slide || position()[0]
  loaded.sort((a, b) => Math.abs(a.dataset.page - current) - Math.abs(b.dataset.page - current))
  const view = viewport.getBoundingClientRect()
  for (const el of loaded.slice(8)) {
    const bounds = el.getBoundingClientRect()
    if (!el.hidden && bounds.bottom > view.top && bounds.top < view.bottom) continue
    if (
      el === selectionLayer.parentNode ||
      el.dataset.page == pending?.page ||
      el.getAttribute('aria-busy') === 'true'
    )
      continue
    const next = el.cloneNode(false)
    next.classList.remove('over-object')
    next.removeAttribute('aria-busy')
    next.textContent = '正在加载第 ' + el.dataset.page + ' 页…'
    el.replaceWith(next)
    observer.observe(next)
  }
}

const search = setupSearch({
  $,
  pages,
  jump,
  paint,
  viewport,
  fail,
  async read(n) {
    const cached = pageText.get(pages.children[n - 1])
    if (cached) return cached
    const key = token
    return schedule(
      async () => (portable ? portable.text(n) : (await officePage(n, key)).chars),
      -1,
      key,
    )
  },
})
function setupSlides(count, ratio, key) {
  thumbObserver?.disconnect()
  delete slides.dataset.observed
  slides.replaceChildren()
  slide = 0
  aspect = ratio
  document.body.classList.toggle('deck', !!count)
  slides.hidden = $('prev').hidden = $('next').hidden = !count
  if (!count) return
  const requested = new Set()
  thumbObserver = new IntersectionObserver(
    (entries) => {
      if (token !== key) return
      for (const { target, isIntersecting } of entries) {
        if (!isIntersecting) continue
        const start = Number(target.dataset.start)
        thumbObserver.unobserve(target)
        if (requested.has(start)) continue
        requested.add(start)
        const load = schedule(
          () =>
            portable
              ? portable.page(start, true).then(({ image }) => [image])
              : rpc('thumbs', { start, single: true }, key),
          -1,
          key,
        )
        load
          .then((images) => {
            if (key !== token) return
            images.forEach((image, i) => {
              const index = start + i - 1
              const thumb = slides.children[index].lastChild
              thumb.src = 'data:image/jpeg;base64,' + image
              // Reuse the thumbnail while waiting for the full page and text geometry.
              const page = pages.children[index]
              if (page && !page.firstElementChild) page.replaceChildren(thumb.cloneNode())
            })
          })
          .catch(() => {
            // Numbered buttons remain usable if thumbnail generation fails.
          })
      }
    },
    { root: slides },
  )
  for (let i = 1; i <= count; i++) {
    const b = button(i, () => turn(i))
    b.title = '第 ' + i + ' 张'
    const img = new Image()
    img.alt = ''
    img.style.aspectRatio = ratio
    b.append(img)
    slides.append(b)
    b.dataset.start = i
  }
}
function turn(n) {
  if (!ready || !slide || !pages.children[n - 1] || n === slide) return
  if (pending && $('comment').value.trim()) return $('comment').focus()
  if (pending) cancel()
  jump([n, 0])
}
$('prev').onclick = () => turn(slide - 1)
$('next').onclick = () => turn(slide + 1)
let wheelUntil = 0
viewport.addEventListener(
  'wheel',
  (e) => {
    if (!e.deltaY || !ready) return
    if (e.ctrlKey) {
      e.preventDefault()
      const delta = e.deltaMode ? Math.sign(e.deltaY) * 100 : e.deltaY
      resize(zoom * Math.exp(-Math.max(-200, Math.min(200, delta)) * 0.002), e)
      return
    }
    if (!slide || zoom > 1 || e.shiftKey || Math.abs(e.deltaX) > Math.abs(e.deltaY)) return
    e.preventDefault()
    if (e.timeStamp > wheelUntil) turn(slide + Math.sign(e.deltaY))
    wheelUntil = e.timeStamp + 180
  },
  { passive: false },
)

// Word pages are stacked in reading order, including unloaded placeholders.
function pageAt(y) {
  if (slide) return pages.children[slide - 1]
  let lo = 0,
    hi = pages.childElementCount - 1
  while (lo < hi) {
    const mid = (lo + hi) >>> 1
    if (pages.children[mid].getBoundingClientRect().bottom < y) lo = mid + 1
    else hi = mid
  }
  return pages.children[lo]
}
function position() {
  if (slide) return [slide, 0, viewport.scrollLeft, viewport.scrollTop]
  const atTop = viewport.scrollTop <= 1
  const y = viewport.getBoundingClientRect().top + (atTop ? 0 : viewport.clientHeight * 0.35)
  const page = pageAt(y)
  if (!page) return [1, 0]
  const box = page.getBoundingClientRect()
  const label = page.dataset.page + ' / ' + pages.childElementCount
  if ($('position').textContent !== label) $('position').textContent = label
  return atTop || !box.height ? [1, 0] : [+page.dataset.page, (y - box.top) / box.height]
}
function jump([n, ratio]) {
  const page = pages.children[n - 1] || pages.lastElementChild
  if (!page) return
  if (!slides.hidden) {
    clearCandidate()
    if (slide) {
      pages.children[slide - 1].hidden = true
      slides.children[slide - 1].removeAttribute('aria-current')
    }
    slide = Number(page.dataset.page)
    page.hidden = false
    const item = slides.children[slide - 1]
    item.setAttribute('aria-current', 'page')
    item.scrollIntoView({ block: 'nearest' })
    $('position').textContent = slide + ' / ' + pages.childElementCount
    $('prev').disabled = slide === 1
    $('next').disabled = slide === pages.childElementCount
    viewport.scrollLeft = viewport.scrollTop = 0
    return
  }
  const box = page.getBoundingClientRect()
  viewport.scrollTop +=
    box.top - viewport.getBoundingClientRect().top + ratio * box.height - viewport.clientHeight * 0.35
  position()
}
function clearCandidate() {
  dragPage?.onpointercancel()
  clearTimeout(hoverTimer)
  if (!candidate) return
  candidate = null
  $('ask').hidden = true
  preview(null, null)
}
function offer(n, hover = false) {
  clearTimeout(hoverTimer)
  if (!n) {
    if (candidate?.hover) hoverTimer = setTimeout(clearCandidate, 135)
    return
  }
  if (pending || busy || !ready || (hover && candidate && !candidate.hover)) return
  candidate = { ...n, hover }
  if (n.parentRect && n.kind === 'area') $('ask').title = '按住 Shift 单击可选整体'
  else $('ask').title = ''
  $('ask').hidden = false
  placeEditor()
  if (!hover) preview(pages.children[n.page - 1], n)
}
$('ask').onpointerenter = () => clearTimeout(hoverTimer)
$('ask').onpointerleave = () => offer(null)
$('ask').onclick = () => {
  if (!candidate) return
  const { hover, ...n } = candidate
  edit(n)
}
function placeEditor() {
  let target = pending || candidate
  if (target?.segments) {
    const end = target.segments.at(-1)
    const last = pages.children[end.page - 1]?.getBoundingClientRect()
    if (last && last.top + end.rect[1] * last.height < viewport.getBoundingClientRect().bottom)
      target = { ...target, ...end }
    else target = { ...target, lines: [target.lines[0]] }
  }
  if (!target) return
  const page = pages.children[target.page - 1]
  if (!page) return
  const b = page.getBoundingClientRect()
  const v = viewport.getBoundingClientRect()
  const [x, y, w, h] = target.kind === 'text' ? target.lines.at(-1) : target.rect
  const anchor = {
    right: b.left + (x + w) * b.width,
    top: b.top + y * b.height,
    bottom: b.top + (y + h) * b.height,
  }
  if (slide && !candidate?.hover && b.width < 500 && (v.bottom - b.bottom > 70 || b.top - v.top > 70)) {
    anchor.top = b.top
    anchor.bottom = b.bottom
  } else if (target.parentRect && (target.math || target.kind === 'text' || target.quote)) {
    const [, top, , height] = target.parentRect
    // On small slides keep the button clear of both the table and the slide title.
    const smallSlide = slide && b.width < 500
    const outerTop = smallSlide ? b.top : b.top + top * b.height
    const outerBottom = smallSlide ? b.bottom : b.top + (top + height) * b.height
    if (outerTop > v.top + 40 || outerBottom < v.bottom - 40) {
      anchor.top = outerTop
      anchor.bottom = outerBottom
    }
  }
  if (candidate) {
    const ask = $('ask')
    ask.hidden = anchor.bottom < v.top || anchor.top > v.bottom
    if (ask.hidden) return
    const { width, height } = ask.getBoundingClientRect()
    const above = anchor.top - height - 4
    const below = anchor.bottom + 4
    const top =
      ((slide || target.kind === 'text') && above > v.top) || below + height > v.bottom ? above : below
    const left = slide ? anchor.right - (w * b.width + width) / 2 : anchor.right - width
    ask.style.left = Math.max(v.left + 4, Math.min(v.left + v.width - width - 4, left)) + 'px'
    ask.style.top = Math.max(v.top + 3, Math.min(v.bottom - height - 3, top)) + 'px'
    return
  }
  const [left, top] = popoverPosition(anchor, $('editor').getBoundingClientRect(), v)
  Object.assign($('editor').style, { left: left + 'px', top: top + 'px' })
}
function dismissLens() {
  const page = pages.querySelector('.lens')?.parentElement
  page?.onpointerleave()
}
viewport.onscroll = () => {
  dismissLens()
  position()
  if (candidate?.hover) clearCandidate()
  placeEditor()
}
new ResizeObserver(placeEditor).observe($('editor'))
function resize(value = zoom, pointer) {
  dismissLens()
  const view = viewport.getBoundingClientRect()
  const x = pointer?.clientX ?? view.left + viewport.clientWidth / 2
  const y = pointer?.clientY ?? view.top + viewport.clientHeight * (slide ? 0.5 : 0.35)
  const page = pageAt(y)
  const before = page?.getBoundingClientRect()
  const keepTop = !slide && !pointer && viewport.scrollTop <= 1
  zoom = Math.abs(value - 1) < 0.0001 ? 1 : Math.max(0.5, Math.min(3, value))
  const available = viewport.clientWidth - 36
  const fit = slides.hidden
    ? Math.min(naturalWidth, available)
    : Math.min(available, (viewport.clientHeight - 80) * aspect)
  pages.style.width = Math.round(Math.max(120, fit) * zoom) + 'px'
  $('fit').textContent = Math.round((100 * parseFloat(pages.style.width)) / naturalWidth) + '%'
  $('minus').disabled = zoom === 0.5
  $('plus').disabled = zoom === 3
  if (before?.width && before.height) {
    const after = page.getBoundingClientRect()
    // Keep the same document point under the pointer as the page scales.
    viewport.scrollLeft += after.left - x + ((x - before.left) / before.width) * after.width
    if (keepTop) viewport.scrollTop = 0
    else viewport.scrollTop += after.top - y + ((y - before.top) / before.height) * after.height
  }
  placeEditor()
}
new ResizeObserver(() => requestAnimationFrame(() => resize())).observe(viewport)
$('fit').onclick = () => resize(1)
$('minus').onclick = () => resize(zoom - 0.2)
$('plus').onclick = () => resize(zoom + 0.2)
for (const kind of ['text', 'area'])
  $(kind).onclick = () => {
    clearCandidate()
    mode = kind
    for (const id of ['text', 'area']) $(id).setAttribute('aria-pressed', String(id === mode))
    pages.classList.toggle('area', mode === 'area')
  }
function box(el, [x, y, w, h]) {
  Object.assign(el.style, {
    left: x * 100 + '%',
    top: y * 100 + '%',
    width: w * 100 + '%',
    height: h * 100 + '%',
  })
}
function highlight(layer, n, cls) {
  for (const rect of n.lines) {
    const mark = element('div', null, 'mark ' + n.kind + cls)
    if (n.parentRect) mark.classList.add('detail')
    box(mark, rect)
    layer.append(mark)
  }
}
// Keep saved annotations and focused buttons intact while the selection changes.
const selectionLayer = element('div', null, 'selection')
function preview(page, note) {
  for (const layer of pages.querySelectorAll('.selection.extra')) layer.remove()
  if (!note) return selectionLayer.remove()
  selectionLayer.replaceChildren()
  for (const [i, part] of (note.segments || [note]).entries()) {
    const layer = i ? element('div', null, 'selection extra') : selectionLayer
    const target = part.page ? pages.children[part.page - 1] : page
    highlight(layer, { ...part, kind: note.kind }, ' selected')
    if (layer.parentNode !== target) target?.append(layer)
  }
  if (!candidate || note.object || note.math || note.kind !== 'area') return
  const [x, y, w, h] = note.rect
  for (const [u, v] of [
    [0, 0],
    [0, 1],
    [1, 0],
    [1, 1],
  ]) {
    const handle = element('button', null, 'grip')
    handle.title = '拖动调整选区'
    handle.style.left = (x + u * w) * 100 + '%'
    handle.style.top = (y + v * h) * 100 + '%'
    handle.style.cursor = u === v ? 'nwse-resize' : 'nesw-resize'
    handle.onpointerdown = (e) => {
      e.stopPropagation()
      e.preventDefault()
      const corner = [x + (1 - u) * w, y + (1 - v) * h],
        old = candidate
      handle.setPointerCapture(e.pointerId)
      $('ask').hidden = true
      handle.onpointermove = (move) => {
        const b = page.getBoundingClientRect()
        const end = [clamp((move.clientX - b.left) / b.width), clamp((move.clientY - b.top) / b.height)]
        const result = select(pageText.get(page) || [], 'area', corner, end)
        if (!result) return
        candidate = { ...result, page: note.page }
        box(selectionLayer.firstElementChild, result.rect)
        handle.style.left = end[0] * 100 + '%'
        handle.style.top = end[1] * 100 + '%'
      }
      handle.onpointercancel = () => offer(old)
      handle.onpointerup = () => {
        if (candidate) offer(candidate)
      }
    }
    selectionLayer.append(handle)
  }
}
function paint(onlyPage) {
  const layers = (onlyPage || pages).querySelectorAll('.marks')
  for (const layer of layers) {
    layer.replaceChildren()
    search.marks(layer, highlight)
  }
  // Review coordinates belong to the original layout. A revision may have
  // different text or objects at exactly the same position.
  const region =
    review?.state === 'review' &&
    file === review.source &&
    digest === review.digest &&
    !!portable === review.portable &&
    review.notes[reviewIndex]
  if (region && !pending)
    for (const part of region.segments || [region]) {
      const layer = pages.children[part.page - 1]?.querySelector('.marks')
      if (layer && (!onlyPage || layer.parentElement === onlyPage))
        highlight(layer, { ...part, kind: region.kind }, ' reviewed')
    }
  const shown = notes.filter((n) => n.id !== pending?.id)
  if (pending) shown.push(pending)
  for (const n of shown) {
    for (const part of n.segments?.slice(1) || []) {
      const target = pages.children[part.page - 1]
      const marks = target?.querySelector('.marks')
      if (marks && (!onlyPage || target === onlyPage))
        highlight(marks, { ...part, kind: 'text' }, n === pending ? ' selected' : '')
    }
    const page = pages.children[n.page - 1]
    if (onlyPage && page !== onlyPage) continue
    const layer = page?.querySelector('.marks')
    if (!layer) continue
    const cls = n === pending || n.id === active ? ' selected' : ''
    highlight(layer, n, cls + (pending === n ? ' editing' : ''))
    if (n === pending) continue
    const pin = button(
      notes.indexOf(n) + 1,
      () => {
        if (!pending) edit(n)
      },
      'pin' + cls,
    )
    pin.title = n.comment
    pin.setAttribute('aria-label', '编辑批注 ' + pin.textContent + '，' + n.comment)
    pin.style.left = Math.min(98, (n.rect[0] + n.rect[2]) * 100) + '%'
    pin.style.top = Math.max(2, n.rect[1] * 100) + '%'
    if (n.math && n.parentRect) {
      const [x, , w] = n.parentRect
      pin.style.left = (x + w < 0.94 ? x + w + 0.015 : x - 0.015) * 100 + '%'
      pin.style.top = (n.rect[1] + n.rect[3] / 2) * 100 + '%'
    }
    if (n.kind === 'text') pin.classList.add('text-pin')
    layer.append(pin)
  }
}
function focusNote(n) {
  active = n.id
  jump([n.page, n.rect[1]])
  const page = pages.children[n.page - 1]?.getBoundingClientRect()
  if (page && zoom > 1) {
    const view = viewport.getBoundingClientRect()
    const [x, y, w, h] = n.rect
    viewport.scrollLeft += page.left - view.left + (x + w / 2) * page.width - viewport.clientWidth / 2
    if (slide)
      viewport.scrollTop += page.top - view.top + (y + h / 2) * page.height - viewport.clientHeight / 2
  }
  sidebar(false)
  list()
}
function edit(n) {
  if (busy || !ready) return
  clearCandidate()
  pending = n
  active = n.id
  sidebar(false)
  $('target').textContent =
    '第 ' + n.page + ' 页 · ' + (n.math ? '公式' : n.kind === 'text' ? '文字' : '区域')
  $('quote').textContent = n.quote || (n.math ? '已标出公式中的选区' : '已选取局部截图')
  $('comment').placeholder =
    n.kind === 'area' && n.parentRect ? '描述这个局部的修改' : '描述你希望进行的修改'
  $('comment').value = n.comment || ''
  $('deleteNote').hidden = !n.id
  $('save').setAttribute('aria-label', n.id ? '保存修改' : '添加批注')
  $('save').title = n.id ? '保存修改 (Enter)' : '添加到批注 (Enter)'
  $('editor').hidden = false
  $('delivery').hidden = true
  list()
  fitComment()
  $('comment').focus({ preventScroll: true })
}
function cancel() {
  clearCandidate()
  pending = null
  $('editor').hidden = true
  list()
}
function fitComment() {
  const field = $('comment')
  field.style.height = 'auto'
  field.style.height = Math.max(31, field.scrollHeight) + 'px'
  placeEditor()
}
$('comment').oninput = fitComment
$('cancel').onclick = cancel
$('deleteNote').onclick = () => removeNote(pending)
document.addEventListener('keydown', (e) => {
  if (e.isComposing || $('dialog').open) return
  if ((e.ctrlKey || e.metaKey) && ['f', 'g'].includes(e.key.toLowerCase()) && ready && !pending) {
    e.preventDefault()
    search.open(e.key.toLowerCase() === 'g')
    return
  }
  if (!$('findBar').hidden && e.key === 'Escape') {
    search.close()
    return
  }
  if (e.target.closest?.('input,textarea') && e.key !== 'Escape') return
  if (
    !$('undoBar').hidden &&
    (e.ctrlKey || e.metaKey) &&
    !e.altKey &&
    !e.shiftKey &&
    e.key.toLowerCase() === 'z' &&
    !e.target.closest?.('textarea,input,select,[contenteditable]')
  ) {
    e.preventDefault()
    $('undo').click()
    return
  }
  if (slide && !pending && !e.ctrlKey && !e.altKey && !e.metaKey && e.target !== $('chats')) {
    const step = { ArrowRight: 1, ArrowDown: 1, PageDown: 1, ArrowLeft: -1, ArrowUp: -1, PageUp: -1 }[
      e.key
    ]
    if (step) {
      e.preventDefault()
      turn(slide + step)
      return
    }
  }
  if (candidate && (e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'x') {
    e.preventDefault()
    $('ask').click()
    return
  }
  if (e.key !== 'Escape') return
  if (!$('destination').hidden) {
    destination(false)
    $('direct').focus()
    return
  }
  clearCandidate()
  if (pending) cancel()
  else sidebar(false)
})
document.addEventListener('copy', (e) => {
  if (candidate?.kind !== 'text' || pending || $('dialog').open || !e.clipboardData) return
  e.clipboardData.setData('text/plain', candidate.quote)
  e.preventDefault()
})
$('comment').onkeydown = (e) => {
  if (e.isComposing) return
  if (!e.shiftKey && e.key === 'Enter' && e.keyCode !== 229) {
    e.preventDefault()
    $('editor').requestSubmit()
  }
}
const deletions = []
let undoTimer
function clearUndo() {
  clearTimeout(undoTimer)
  deletions.length = 0
  $('undoBar').hidden = true
}
function updateUndo() {
  clearTimeout(undoTimer)
  const last = deletions.at(-1)
  $('undoBar').hidden = !last
  if (!last) return
  $('removed').textContent = '已删除第 ' + last.note.page + ' 页的批注'
  undoTimer = setTimeout(clearUndo, 8000)
}
function removeNote(note) {
  const index = notes.findIndex((n) => n.id === note?.id)
  if (index < 0 || !ready || busy || (pending && pending !== note)) return
  const saved = notes[index]
  if (pending) cancel()
  else clearCandidate()
  if (active === note.id) active = null
  if (persist(notes.toSpliced(index, 1))) {
    deletions.push({ note: saved, index })
    updateUndo()
  }
}
$('undo').onclick = () => {
  if (!ready || busy || pending || !deletions.length) return
  const { note, index } = deletions.at(-1)
  if (persist(notes.toSpliced(index, 0, note))) {
    deletions.pop()
    updateUndo()
  }
}
function persist(next) {
  if (new TextEncoder().encode(JSON.stringify(next)).length > 4000000 || next.length > 50) {
    notice('批注过多，请缩短选区或分批提交', true)
    return false
  }
  notes = next
  const key = token
  saveQueue = saveQueue.then(() => rpc('draft', { notes: next }, key)).catch(fail)
  list()
  return true
}
$('editor').onsubmit = (e) => {
  e.preventDefault()
  const comment = $('comment').value.trim()
  if (!comment || !pending || !ready || busy) return
  const n = { ...pending, id: pending.id || crypto.randomUUID(), comment }
  const next = notes
    .filter((old) => old.id !== n.id)
    .concat(n)
    .sort((a, b) => a.page - b.page || a.rect[1] - b.rect[1])
  if (persist(next)) {
    clearUndo()
    active = n.id
    cancel()
    $(n.id)?.scrollIntoView({ block: 'nearest' })
  }
}
function list() {
  renderReview()
  if (!ready || busy) clearUndo()
  $('undoBar').hidden = !!pending || !deletions.length
  $('listCount').textContent = $('count').textContent = notes.length
  $('total').textContent = notes.length + ' 条批注'
  $('delivery').hidden = !!pending || !notes.length
  $('current').disabled = $('insert').disabled = $('direct').disabled = busy || !ready
  if (!notes.length || pending) destination(false)
  pages.classList.toggle('has-notes', !!notes.length)
  $('toggle').disabled = !!pending
  $('dock').disabled = !ready || busy || !!pending || docking
  $('choose').disabled = busy || !!pending || (!!openingPath && !ready)
  $('list').replaceChildren()
  if (!notes.length) {
    const hint = element('div', '拖选文字或框选区域，写下修改意见。可跨页添加，一次提交。', 'empty')
    hint.prepend($('toggle').firstElementChild.cloneNode(true))
    $('list').append(hint)
  }
  notes.forEach((n, i) => {
    const card = element('article', null, n.id === active ? 'selected' : '')
    card.id = n.id
    const row = element('div', null, 'row')
    row.append(
      element('strong', '#' + (i + 1)),
      button('第 ' + n.page + ' 页', () => focusNote(n)),
    )
    if (ready && !busy && !pending)
      row.append(
        button('编辑', () => {
          focusNote(n)
          edit(n)
        }),
        button('删除', () => removeNote(n), 'remove'),
      )
    card.append(
      row,
      element(
        'blockquote',
        n.quote || (n.math ? '公式局部' : n.parentRect ? '局部图形' : n.object ? '图形' : '区域截图'),
      ),
      element('p', n.comment),
    )
    card.onclick = () => focusNote(n)
    $('list').append(card)
  })
  const target = $('chats').selectedOptions[0]
  $('send').disabled = !ready || !notes.length || !target?.value || target.disabled || busy
  $('send').textContent = busy
    ? '正在处理…'
    : target?.dataset.provider
      ? '发送给 ' + target.dataset.provider + ' · ' + notes.length
      : '发送批注'
  $('position').disabled = $('find').disabled = $('renderer').disabled = !ready || busy || !!pending
  $('history').disabled = !ready || busy || !!pending
  $('reload').disabled = busy || !!pending
  $('discover').disabled = busy
  $('chats').disabled = busy
  paint()
}

async function showPage(el, key) {
  if (key !== token || el.parentNode !== pages) return
  el.setAttribute('aria-busy', 'true')
  try {
    await loadPage(el, key)
  } catch (error) {
    if (key !== token || el.parentNode !== pages) return
    const retry = button('重新加载第 ' + el.dataset.page + ' 页', () => {
      retry.disabled = true
      return showPage(el, key)
    })
    retry.title = error?.message || String(error)
    el.replaceChildren(retry)
  } finally {
    el.removeAttribute('aria-busy')
    if (key === token && !slides.hidden && !slides.hasAttribute('data-observed')) {
      slides.dataset.observed = ''
      for (const item of slides.children) thumbObserver.observe(item)
    }
  }
}
async function officePage(page, key) {
  let raw = ''
  for (let part = 0; ; part++) {
    const result = await rpc('page', { page, part }, key)
    if (key !== token) return
    raw += result.data
    if (!result.more) break
  }
  return JSON.parse(raw)
}

async function loadPage(el, key) {
  const page = Number(el.dataset.page)
  const result = await (portable ? portable.page(page) : officePage(page, key))
  if (key !== token) return
  const { image, chars, objects = [], native, parts, formulas, kinds } = result
  const img = new Image()
  img.alt = '第 ' + page + ' 页'
  img.src = 'data:image/png;base64,' + image
  await img.decode()
  if (key !== token || el.parentNode !== pages) return
  if (result.size) el.style.aspectRatio = result.size.join('/')
  el.replaceChildren(img, element('div', null, 'marks'))
  pageText.set(el, chars)
  comparePictures(img, page)
  bindPage(el, chars, objects, {
    native,
    parts,
    kinds,
    formulas,
    box,
    scrollText(e) {
      if (slide) return false
      const b = viewport.getBoundingClientRect()
      const direction = e.clientY < b.top + 18 ? -1 : e.clientY > b.bottom - 18 ? 1 : 0
      const top = viewport.scrollTop
      if (direction) viewport.scrollTop += direction * 10
      return top !== viewport.scrollTop
    },
    allowText: () => mode === 'text' && ready && !busy && !pending,
    span: (start, event) => {
      if (slide) return
      const target = pageAt(event.clientY)
      if (!target || target === el) return
      const b = target.getBoundingClientRect()
      const end = [clamp((event.clientX - b.left) / b.width), clamp((event.clientY - b.top) / b.height)]
      return pageSpan(
        page,
        +target.dataset.page,
        start,
        end,
        (n) => pageText.get(pages.children[n - 1]),
        b.width / b.height,
      )
    },
    automatic: () =>
      mode === 'text' && !pending && ready && !busy && aside.hidden && (!candidate || candidate.hover),
    hover: (n) => offer(n ? { ...n, page } : null, true),
    begin() {
      if (!ready || busy) return false
      if (pending && $('comment').value.trim()) {
        $('comment').focus()
        return false
      }
      if (pending) cancel()
      clearCandidate()
      sidebar(false)
      dragPage = el
      return true
    },
    end() {
      dragPage = null
    },
    preview: (n) => preview(el, n),
    edit: (n) => offer({ page, ...n }),
  })
  paint(el)
}
async function discover() {
  const key = token
  const menu = $('chats')
  const loading = new Option('正在读取会话…', '')
  const previous = menu.value
  menu.replaceChildren(loading)
  list()
  let targets
  try {
    targets = await rpc('chats')
  } catch (err) {
    if (menu.contains(loading)) {
      loading.textContent = '读取失败，请点击刷新'
      throw err
    }
    return
  }
  if (key !== token || !menu.contains(loading)) return
  const options = targets.map((a) => {
    const state = a.state === 'working' ? '（排队）' : a.state === 'blocked' ? '（待处理）' : ''
    const label = a.create
      ? '新建 ' + (a.title || a.provider) + ' 聊天'
      : a.provider + state + ' · ' + (a.title || '未命名聊天') + ' · ' + a.id.slice(-6)
    const option = new Option(label, a.id)
    option.dataset.provider = a.provider
    option.disabled = a.state === 'blocked'
    return option
  })
  menu.replaceChildren(new Option(targets.length ? '请选择目标聊天' : '没有可用的聊天', ''), ...options)
  // Keep explicit choices. Never substitute a different agent when a session disappears.
  if (previous) menu.value = targets.some((a) => a.id === previous) ? previous : ''
  else if (targets.length === 1) menu.value = targets[0].id
  else if (
    targets.length === 2 &&
    targets[0].create &&
    !targets[1].create &&
    targets[0].agent === targets[1].agent
  )
    menu.value = targets[1].id
  list()
}
$('chats').onchange = list
$('discover').onclick = () => discover().catch(fail)

function showFilename(path) {
  const name = path.split(/[\\/]/).at(-1)
  // Leave the revision number and extension visible when the title is long.
  const suffix = name.match(/(?: - 修订 \d+)?\.(?:docx|pptx)$/i)?.[0] || ''
  $('filename').replaceChildren(element('span', name.slice(0, name.length - suffix.length)), suffix)
  $('filename').title = path
}

// Office can spend several seconds just starting. Never bind selections or
// restore notes on the temporary page: pagination may differ from Office.
async function openLayout(path, gen, page, bytes, mode, size) {
  const key = token
  let waiting = true,
    temporary
  const current = () => waiting && gen === generation && key === token
  async function preview() {
    const { portableView } = await import('./portable.mjs')
    if (!current()) return
    const blob = bytes ? new Blob([bytes]) : await getSource(key, current)
    if (!current()) return
    const view = await portableView(blob, /\.pptx$/i.test(path))
    try {
      if (!current() || !view.sizes[page - 1]) return
      const { host, close } = await view.preview(page)
      if (!current()) return close()
      temporary = () => {
        host.remove()
        close()
        view.close()
      }
      host.id = 'quickPreview'
      viewport.parentElement.append(host)
      notice('只读预览 · Office 正在排版，完成后即可批注')
    } finally {
      if (!temporary) view.close()
    }
  }
  const opening = rpc('open', { file: path, mode, hasSource: !!bytes, page })
  // Let cached layouts win without introducing a fixed delay on cold opens.
  if (mode !== 'portable' && path !== file && (bytes || size <= 16 * 1024 * 1024))
    requestAnimationFrame(() => {
      if (current()) preview().catch(() => {})
    })
  try {
    return await opening
  } finally {
    waiting = false
    temporary?.()
  }
}

async function openFile(path, gen, pos, changed, bytes, renderer = null, size = bytes?.byteLength) {
  if (gen !== generation) return
  $('dialog').close()
  showFilename(path)
  notice('正在排版…')
  $('quickPreview')?.remove()
  const data = await openLayout(path, gen, pos[0], bytes, renderer, size)
  if (gen !== generation) return
  if (data.segmented) {
    let raw = ''
    for (;;) {
      const { text, more } = await rpc('readPart', { offset: raw.length })
      if (gen !== generation) return
      raw += text
      if (!more) break
    }
    Object.assign(data, JSON.parse(raw))
  }
  let next,
    blob = bytes ? new Blob([bytes]) : null
  if (data.portable) {
    blob ||= await getSource(token)
    const { portableView } = await import('./portable.mjs')
    if (gen !== generation) return
    next = await portableView(blob, /\.pptx$/i.test(path))
    if (gen !== generation) return next.close()
    data.sizes = next.sizes
    try {
      await rpc('layout', { count: data.sizes.length })
    } catch (e) {
      next.close()
      throw e
    }
    if (gen !== generation) return next.close()
  }
  search.close()
  portable?.close()
  portable = next
  sourceBlob = blob
  windows = data.windows !== false
  officeReady = data.officeReady
  $('renderer').hidden = !windows
  $('renderer').textContent = portable ? '内置' : 'Office'
  $('insert').textContent = windows ? '仅加入聊天草稿' : '生成可复制的批注'
  $('current').title = windows ? '发送到当前聊天并生成修订版' : '选择目标聊天'
  if (file !== path) revisionSource = revision?.file === path ? revision.source : null
  file = path
  if (!inPanel && !openingPath) editorSource = file
  $('library').hidden = true
  document.body.classList.remove('browsing')
  stamp = data.stamp
  naturalWidth = Math.round((data.sizes[0][0] * 96) / 72)
  notes = data.notes
  observer?.disconnect()
  const key = token
  const visible = new Set()
  observer = new IntersectionObserver(
    (entries) => {
      for (const { target, isIntersecting } of entries) {
        if (!isIntersecting) {
          visible.delete(target)
          continue
        }
        visible.add(target)
        schedule(
          async () => {
            // A queued page may have scrolled out of view before its turn.
            if (target.parentNode !== pages || !visible.delete(target)) return
            observer.unobserve(target)
            await showPage(target, key)
            if (token === key) releaseDistantPages()
          },
          +target.dataset.page === slide ? 2 : 1,
          key,
        )
      }
    },
    { root: viewport },
  )
  pages.replaceChildren()
  const [w, h] = data.sizes[0]
  setupSlides(/\.pptx$/i.test(file) ? data.sizes.length : 0, w / h, key)
  data.sizes.forEach(([w, h], i) => {
    const page = element('div', '正在加载第 ' + (i + 1) + ' 页…', 'page')
    page.style.aspectRatio = w + '/' + h
    page.dataset.page = i + 1
    page.hidden = !slides.hidden
    pages.append(page)
    observer.observe(page)
  })
  if (!slides.hidden) jump(pos)
  resize()
  if (slides.hidden) jump(pos)
  else if (pos.length === 4) {
    viewport.scrollLeft = pos[2]
    viewport.scrollTop = pos[3]
  }
  ready = true
  cancel()
  if (review?.file !== data.review?.file) reviewIndex = 0
  review = data.review
  if (review?.state === 'review' && review.file === file) revisionSource = review.source
  if (review?.state === 'review') revision = null
  if (review && review.source === file && ['sent', 'unknown', 'draft'].includes(review.state))
    follow(review, review.notes)
  renderReview()
  if (data.fallback) notice('Office 暂不可用，已切换到内置预览。')
  else notice(changed ? '文件已更新，已恢复阅读位置。旧版草稿仅保留在旧版本中。' : '')
  $('chats').replaceChildren()
  destination(false)
}
async function load(doc, force = false) {
  if (editorSource && file !== editorSource) return
  const gen = ++generation
  const bytes = doc.content.bytes
  const hex = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)), (n) =>
    n.toString(16).padStart(2, '0'),
  ).join('')
  if (gen !== generation || (!force && ready && digest === hex)) return
  const pos = position(),
    changed = !!digest && digest !== hex
  const oldDraft = pending && $('comment').value.trim()
  if (changed && oldDraft && ready && !busy) {
    const draft = { ...pending, id: pending.id || crypto.randomUUID(), comment: oldDraft }
    persist(notes.filter((n) => n.id !== draft.id).concat(draft))
  }
  $('dialog').close()
  ready = false
  list()
  notice('正在匹配工作区中的原文件…')
  await saveQueue
  const found = await rpc('find', {
    type: doc.fileType.replace(/^\./, '').toLowerCase(),
    digest: hex,
    size: bytes.byteLength,
  })
  if (gen !== generation) return
  token = found.token
  digest = hex
  if (!found.matches.length) throw Error('未找到对应原件。请确认文件在当前本地工作区，保存后刷新。')
  const open = (path) => openFile(path, gen, pos, changed, bytes)
  if (editorSource && found.matches.includes(editorSource)) return open(editorSource)
  if (found.matches.length === 1) return open(found.matches[0])
  notice()
  dialog(
    '有多份相同文档，请选择要修改的文件',
    ...found.matches.map((p) => fileRow(p, found.root, () => open(p))),
  )
}
$('renderer').onclick = () => {
  if (!ready || pending || busy) return
  const key = token
  const info = element(
    'p',
    '优先使用 Office，不可用时使用内置预览。当前文档和修订版会记住选择，两种模式的批注分别保存。',
  )
  const choose = async (mode) => {
    if (key !== token || busy) return
    $('dialog').close()
    await openSide(file, true, true, mode)
  }
  const office = button(officeReady ? 'Office 高保真' : '安装 Office 预览组件', async () => {
    if (!officeReady) {
      office.disabled = true
      office.textContent = '正在安装…'
      try {
        await rpc('installPreview')
        officeReady = true
      } catch (error) {
        info.textContent = error.message
        office.disabled = false
        office.textContent = '重试安装'
        return
      }
      if (!$('dialog').open || !office.isConnected) return
    }
    await choose('office')
  })
  if (!officeReady) info.textContent += ' 启用 Office 需要 Python，将从 PyPI 下载独立的预览组件。'
  const builtIn = button('内置预览', () => choose('portable'))
  builtIn.disabled = !!portable
  office.disabled = !portable && officeReady
  dialog('预览模式', info, office, builtIn)
}
$('reload').onclick = () =>
  (inPanel || (editorSource && file !== editorSource)
    ? file
      ? openSide(file, true)
      : catalog()
    : orca.document.get().then((d) => load(d, true))
  ).catch(fail)
// A file link in chat already opens an editor beside the conversation.
$('dock').onclick = async () => {
  if (inPanel || $('dock').disabled) return
  const key = token
  docking = $('dock').disabled = true
  try {
    await saveQueue
    if (key === token) await rpc('dock')
  } catch (e) {
    if (key === token) fail(e)
  } finally {
    docking = false
    $('dock').disabled = !ready || busy || !!pending
  }
}
async function cacheDialog(action = 'report', days) {
  const key = token
  const usage = await rpc('storage', { action, days })
  if (key !== token) return
  const size = (bytes) =>
    bytes >= 1048576 ? (bytes / 1048576).toFixed(1) + ' MB' : Math.ceil(bytes / 1024) + ' KB'
  const select = element('select')
  select.setAttribute('aria-label', '自动清理期限')
  for (const n of [0, 7, 30, 90])
    select.append(new Option(n ? n + ' 天后清理' : '从不自动清理', String(n)))
  select.value = String(usage.days)
  select.onchange = () => cacheDialog('report', Number(select.value)).catch(fail)
  function clean(key, label) {
    const item = button(label + ' · ' + size(usage[key]), () => {
      dialog(
        '确认清理' + label + '？',
        element(
          'p',
          key === 'preview'
            ? '再次打开文档时将重新生成预览。'
            : '历史聊天中的截图和选文附件可能失效。请确认旧会话已结束。',
        ),
        button('取消', () => cacheDialog()),
        button('清理', () => cacheDialog(key), 'remove'),
      )
    })
    item.disabled = !usage[key]
    return item
  }
  dialog(
    '本机存储',
    element(
      'p',
      '所有工作区 · 已保护 ' + size(usage.protected) + '（打开的预览、备份、草稿和待核对记录）',
    ),
    clean('preview', '预览缓存'),
    clean('attachments', '历史附件'),
    select,
    element(
      'p',
      '自动清理仅处理过期预览和已确认完成的附件。' +
        (usage.removed ? '已释放 ' + size(usage.removed) + '。' : ''),
    ),
  )
}
$('history').onclick = async () => {
  try {
    const key = token
    const { files, backups } = await rpc('history')
    if (key !== token) return
    const previous = files.includes(revisionSource) ? revisionSource : files[files.indexOf(file) - 1]
    const others = files.filter((path) => path !== file && path !== previous).reverse()
    const ordered = [file, previous, ...others].filter(Boolean)
    dialog(
      '版本历史',
      ...ordered.map((path) => {
        const row = button('', () => switchVersion(path), 'version-row')
        row.title = path
        row.disabled = path === file
        row.append(element('span', path.split(/[\\/]/).at(-1)))
        if (path === file) {
          row.setAttribute('aria-current', 'true')
          row.append(element('small', '当前版本'))
        } else if (path === previous) {
          row.append(element('small', '上一版'))
        }
        return row
      }),
      button('本机存储与清理', () => cacheDialog()),
      button('备份当前版本', async () => {
        await rpc('backup', {}, key)
        $('dialog').close()
        notice('已在本机备份')
      }),
      ...backups.map((name) => {
        const date = new Date(+name.slice(0, 13)).toLocaleString()
        return button('备份 · ' + date, () => {
          dialog(
            '打开 ' + date + ' 的备份？',
            element('p', '将备份另存为修订版，当前文件保持不变。'),
            button(
              '另存并打开',
              async () => {
                $('dialog').close()
                const path = await rpc('restore', { name }, key)
                if (key === token) await switchVersion(path)
              },
              'primary',
            ),
          )
        })
      }),
    )
  } catch (e) {
    fail(e)
  }
}

// Sample only rendered picture regions, never the full slide or a thumbnail.
function sample(img, [x, y, w, h]) {
  if (!img?.naturalWidth || !img.src.startsWith('data:image/png')) return
  const canvas = element('canvas')
  canvas.width = canvas.height = 24
  const ctx = canvas.getContext('2d')
  if (!ctx) return
  const { naturalWidth: width, naturalHeight: height } = img
  ctx.drawImage(img, x * width, y * height, w * width, h * height, 0, 0, 24, 24)
  return ctx.getImageData(0, 0, 24, 24).data
}

async function compareVersion(target) {
  if (!review || comparing || pending || busy) return
  const job = review
  comparing = true
  try {
    await openSide(target, true, true, job.portable ? 'portable' : 'office')
    if (file !== target) return
    if (target === job.source && digest !== job.digest) {
      notice('原件已被更改，无法按原位置对比。', true)
      return
    }
    review = job
    revision = null
    list()
  } finally {
    comparing = false
  }
}
function moveReview(delta) {
  if (!review || pending || busy) return
  reviewIndex = (reviewIndex + delta + review.notes.length) % review.notes.length
  const n = review.notes[reviewIndex]
  if (!pages.children[n.page - 1]) return notice('修订版页数已变化，请查找原文。', true)
  focusNote(n)
  notice('第 ' + n.page + ' 页 · ' + n.comment.slice(0, 160))
}
$('before').onclick = () => compareVersion(review.source).catch(fail)
$('after').onclick = () => compareVersion(review.file).catch(fail)
$('backNote').onclick = () => moveReview(-1)
$('nextNote').onclick = () => moveReview(1)
$('reviewIndex').onclick = () => {
  moveReview(0)
  const n = review.notes[reviewIndex]
  dialog(
    '第 ' + n.page + ' 页 · 修改要求',
    element('p', n.comment, 'requirement'),
    button(
      '继续修改此处',
      () => {
        $('dialog').close()
        const { id, anchor, ...original } = n
        const page = pages.children[n.page - 1]
        if (!page) return
        if (file === review.file) {
          const chars = pageText.get(page)
          if (!chars) return notice('请等页面加载后继续修改。')
          // The previous text may have disappeared. Use the visible region
          // rather than sending stale text from the original as the target.
          const [x, y, w, h] = n.rect
          const current = select(chars, 'area', [x, y], [x + w, y + h])
          if (n.kind === 'text') {
            if (n.segments) return notice('跨页原文可能已重排，请在修订版重新划选。')
            return edit({
              ...current,
              kind: 'area',
              page: n.page,
              rect: n.rect,
              lines: n.lines,
              quote: current?.quote || '',
              comment: '',
            })
          }
          original.quote = current?.quote || ''
        }
        edit({ ...original, comment: '' })
      },
      'primary',
    ),
  )
}
$('discard').onclick = () => {
  const job = review
  dialog(
    '清理未修改的副本？',
    element(
      'p',
      '仅在尚未手动发送批注时使用。此操作会删除 ' +
        job.file.split(/[\\/]/).at(-1) +
        '，该副本的聊天链接将失效。',
    ),
    button('保留', () => $('dialog').close()),
    button(
      '确认删除副本',
      async () => {
        $('dialog').close()
        if (review !== job || busy || job.source !== file) return
        await rpc('discardDraft', { id: job.file })
        if (review === job) {
          review = null
          revision = null
          list()
          notice('已清理副本，原件和批注已保留。')
        }
      },
      'remove',
    ),
  )
}
function renderReview() {
  $('reviewBar').hidden = !review || review.state === 'done'
  if (!review) return
  const changed = review.state === 'review'
  $('compare').hidden = !changed
  $('discard').hidden = review.state !== 'draft' || file !== review.source
  $('before').setAttribute('aria-pressed', String(file === review.source))
  $('after').setAttribute('aria-pressed', String(file === review.file))
  $('reviewIndex').textContent = reviewIndex + 1 + ' / ' + review.notes.length
  $('reviewIndex').title = review.notes[reviewIndex]?.comment || ''
  for (const id of ['backNote', 'nextNote']) $(id).hidden = review.notes.length === 1
  const label = changed
    ? '待核对'
    : {
        draft: '未确认发送',
        sent: '已发送 · 等待修改',
        unknown: '请核对发送状态',
        failed: '已取回',
        review: '待核对',
      }[review.state]
  $('reviewStatus').textContent = label + ' · ' + review.notes.length + ' 条'
  $('reviewStatus').title = review.file
  $('recover').disabled = $('finish').disabled = busy || !!pending || !ready
  $('recover').hidden = review.state === 'failed'
  $('finish').textContent = changed ? '确认完成' : '结束跟踪'
}
function startReview(target, batch, state) {
  reviewIndex = 0
  if (target) review = { ...target, notes: batch, source: file, digest, portable: !!portable, state }
  follow(target, batch)
  renderReview()
}
async function setState(state) {
  const job = review
  if (!job) return
  await rpc('reviewState', { id: job.file, state })
  if (job !== review) return
  job.state = state
  revision = null
  list()
}
$('finish').onclick = () => setState('done').catch(fail)
$('recover').onclick = async () => {
  const job = review
  if (!job || pending || busy) return
  try {
    if (file !== job.source || !!portable !== job.portable)
      await openSide(job.source, true, true, job.portable ? 'portable' : 'office')
    if (file !== job.source || digest !== job.digest || !!portable !== job.portable)
      return notice('原件或预览模式发生变化，请先核对版本。', true)
    const saved = new Set(notes.map((n) => n.id))
    if (!persist([...notes, ...job.notes.filter((n) => !saved.has(n.id))])) return
    await saveQueue
    if (review?.file === job.file) await setState('failed')
    sidebar(true)
    notice('已取回批注。请先核对原会话，再决定是否重新发送。')
  } catch (e) {
    fail(e)
  }
}
function follow(target, batch) {
  revision = target && { ...target, source: file }
  if (!target) return
  startWatching()
  comparisons = []
  for (const { picture, page, rect } of batch) {
    const before = sample(pages.children[page - 1]?.querySelector('img'), rect)
    if (before) comparisons.push({ file: target.file, page, rect, before, picture })
  }
}

function comparePictures(img, page) {
  for (const item of comparisons) {
    if (item.file !== file || item.page !== page) continue
    const after = sample(img, item.rect)
    if (after && after.every((value, i) => Math.abs(value - item.before[i]) <= 3)) {
      notice(
        '第 ' + page + ' 页有' + (item.picture ? '图片' : '') + '选区看起来没有变化，请核对修订版。',
        true,
      )
      break
    }
  }
  comparisons = comparisons.filter((item) => item.file !== file || item.page !== page)
}

async function switchVersion(path) {
  if (busy || pending || !path) return
  await openSide(path, true, true)
}

function destination(open) {
  $('destination').hidden = !open
  $('direct').setAttribute('aria-expanded', String(open))
  if (open) {
    clearCandidate()
    if (!$('chats').options.length) discover().catch(fail)
  }
}
$('direct').onclick = () => destination($('destination').hidden)
document.addEventListener('pointerdown', (e) => {
  if (
    !$('destination').hidden &&
    !$('destination').contains(e.target) &&
    !$('direct').contains(e.target)
  )
    destination(false)
})
function decodeSource(data) {
  return Uint8Array.fromBase64
    ? Uint8Array.fromBase64(data)
    : Uint8Array.from(atob(data), (c) => c.charCodeAt(0))
}
async function getSource(key, current = () => true) {
  const chunks = []
  for (let part = 0; ; part++) {
    const result = await rpc('source', { part }, key)
    if (token !== key || !current()) throw Error('文档已切换')
    chunks.push(decodeSource(result.data))
    if (!result.more) return new Blob(chunks)
  }
}
async function enriched(batch, key) {
  try {
    if (!sourceBlob) {
      const blob = await getSource(key)
      if (token !== key) return batch
      sourceBlob = blob
    }
    const { locateNotes } = await import('./anchors.mjs')
    return await locateNotes(sourceBlob, !!slide, batch)
  } catch {
    return batch
  } // A missing or ambiguous XML part never blocks a visual selection.
}
async function stageCrops(batch, key) {
  if (
    !portable ||
    batch.every((n) => n.kind === 'text' && (!n.parentRect || (n.anchor?.row && n.anchor?.col)))
  )
    return
  const { crop } = await import('./portable.mjs')
  const targets = await rpc('planCrops', { notes: batch }, key)
  for (const { page, rect, mark } of targets) {
    if (key !== token) throw Error('文档已切换')
    let img = pages.children[page - 1]?.querySelector('img')
    if (!img?.src.startsWith('data:image/png') || !img.naturalWidth) {
      img = new Image()
      img.src = 'data:image/png;base64,' + (await portable.page(page)).image
      await img.decode()
    }
    const data = crop(
      img,
      rect.map((v) => v / 10000),
      mark?.map((v) => v / 10000),
    )
    for (let offset = 0; offset < data.length; offset += 48000) {
      const chunk = data.slice(offset, offset + 48000)
      await rpc('crop', { chunk, offset, last: offset + chunk.length === data.length }, key)
    }
  }
}

$('insert').onclick = async () => {
  if (busy || !ready || pending || !notes.length) return
  busy = true
  const key = token
  list()
  destination(false)
  notice('正在准备批注…')
  try {
    await saveQueue
    if (key !== token) return
    const batch = await enriched(notes, key)
    await stageCrops(batch, key)
    if (key !== token) return
    const { status, message, revision } = await rpc('prefill', { notes: batch }, key)
    if (key !== token) return
    startReview(revision, batch, 'draft')
    if (status === 'inserted') {
      notice('批注已放入当前聊天，尚未发送。可在输入框补充要求。')
      return
    }
    notice()
    const field = element('textarea')
    field.readOnly = true
    field.value = message
    field.setAttribute('aria-label', '批注内容')
    const reason = !windows
      ? '复制批注到目标聊天'
      : status === 'occupied'
        ? '已保留原有草稿'
        : status === 'check'
          ? '请核对聊天输入框'
          : '未找到可写的聊天输入框'
    dialog(reason, element('p', '复制以下内容，再粘贴到目标聊天。'), field)
    field.select()
  } catch (e) {
    if (key === token) fail(e)
  } finally {
    busy = false
    list()
  }
}
$('current').onclick = () => (windows ? deliver(true) : destination(true))
$('send').onclick = () => deliver(false)
async function deliver(current) {
  if (busy || !ready || !notes.length || pending || (!current && $('send').disabled)) return
  const key = token
  const id = $('chats').value
  const provider = current ? '当前' : $('chats').selectedOptions[0].dataset.provider
  const original = notes
  busy = true
  list()
  destination(false)
  notice('正在创建修订版并发送批注…')
  try {
    await saveQueue
    if (key !== token) return
    const batch = await enriched(original, key)
    await stageCrops(batch, key)
    if (key !== token) return
    const result = await rpc('submit', current ? { current, notes: batch } : { id, notes: batch }, key)
    if (token === key) {
      persist([])
      startReview(result.revision, batch, 'sent')
      notice('已发送到' + provider + '聊天，修改后自动打开修订版。原件已保留。')
    }
  } catch (e) {
    fail(e)
  } finally {
    busy = false
    list()
  }
}
list()
orca.plugin.on?.('review.drafts', (data) => {
  if (
    data.file === file &&
    data.digest === digest &&
    data.token !== token &&
    !!data.portable === !!portable &&
    !busy
  ) {
    clearUndo()
    if (data.reload) {
      if (!pending) openSide(file, true, true).catch(fail)
      return
    }
    notes = data.notes
    if (pending?.id && !notes.some((n) => n.id === pending.id)) {
      const text = $('comment').value
      if (!text.trim() || text === pending.comment) return cancel()
      // A second view deleted the note. Keep any unsaved edits as a new draft.
      const { id, ...draft } = pending
      edit({ ...draft, comment: text })
    } else list()
  }
})

async function openSide(path, force = false, keepPosition = false, renderer = null) {
  if (!force && (openingPath === path || (ready && file === path))) return
  if (busy) return
  const gen = ++generation
  const same = file === path
  const old = { file, token, digest, ready, zoom }
  const pos = same || keepPosition ? position() : [1, 0]
  if (pending && $('comment').value.trim()) {
    const draft = {
      ...pending,
      id: pending.id || crypto.randomUUID(),
      comment: $('comment').value.trim(),
    }
    if (!persist(notes.filter((n) => n.id !== draft.id).concat(draft))) return
  }
  openingPath = path
  $('dialog').close()
  $('library').hidden = true
  document.body.classList.remove('browsing')
  ready = false
  cancel()
  try {
    await saveQueue
    const found = await rpc('choose', { file: path, includeSource: true })
    if (gen !== generation) return
    const changed = same && digest !== found.digest
    token = found.token
    digest = found.digest
    if (!same && !keepPosition) zoom = 1
    const bytes = found.source ? decodeSource(found.source) : null
    await openFile(path, gen, pos, changed, bytes, renderer, found.size)
    if (gen === generation && !same) {
      if (review?.source !== file) revision = null
      comparisons = comparisons.filter((item) => item.file === file)
      if (!inPanel && file !== editorSource) startWatching()
    }
  } catch (e) {
    if (gen === generation && old.ready && file === old.file) {
      token = old.token
      digest = old.digest
      zoom = old.zoom
      ready = true
      showFilename(file)
      list()
    }
    if (gen === generation && !file) {
      $('library').hidden = false
      document.body.classList.add('browsing')
    }
    throw e
  } finally {
    if (gen === generation) {
      openingPath = null
      $('choose').disabled = busy || !!pending
    }
  }
}

function fileRow(path, root, choose = () => openSide(path, true)) {
  const parts = path.slice(root.length).split(/[\\/]/).filter(Boolean)
  const name = parts.pop()
  const ppt = /\.pptx$/i.test(name)
  const row = button('', choose, 'file-row')
  const caption = element('span', null, 'caption')
  caption.append(element('strong', name), element('small', parts.join(' / ') || '工作区根目录'))
  row.title = path
  row.append(element('span', ppt ? 'P' : 'W', ppt ? 'ppt' : 'word'), caption)
  return row
}
async function catalog(auto = false) {
  const gen = generation
  const data = await rpc('catalog')
  if (gen !== generation || openingPath) return
  workspaceId = data.workspaceId
  if (auto && data.last) return openSide(data.last)
  const { files, root } = data
  const empty = '工作区中还没有 Word 或 PowerPoint 文件'
  if (file) {
    dialog(
      '切换文档',
      ...(files.length ? files.map((path) => fileRow(path, root)) : [element('p', empty)]),
    )
    return
  }
  notice()
  const filter = $('filter')
  filter.hidden = !files.length
  filter.parentElement.hidden = filter.hidden
  if (auto) filter.value = ''
  filter.oninput = () => {
    const query = filter.value.trim().toLowerCase()
    const matches = files.filter((path) => path.slice(root.length).toLowerCase().includes(query))
    $('files').replaceChildren(...matches.map((path) => fileRow(path, root)))
    if (!matches.length)
      $('files').append(element('div', files.length ? '没有匹配的文件' : empty, 'empty'))
  }
  filter.oninput()
}

if (!inPanel) orca.document.onDidChange((doc) => load(doc).catch(fail))
else {
  $('rescan').onclick = $('choose').onclick = () => catalog().catch(fail)
  $('filter').onkeydown = (e) => {
    if (e.key === 'Enter' && !e.isComposing) $('files').querySelector('button')?.click()
  }
  orca.plugin.on('review.open', ({ file }) => openSide(file).catch(fail))
  orca.on('workspace.changed', async () => {
    const current = await rpc('context').catch(() => null)
    if (current === workspaceId) return
    if (workspaceId === undefined && current) {
      workspaceId = current
      return
    }
    workspaceId = current
    generation++
    $('quickPreview')?.remove()
    openingPath = null
    portable?.close()
    portable = null
    $('renderer').hidden = true
    file = digest = token = revision = review = sourceBlob = null
    search.close()
    comparisons = []
    revisionSource = null
    $('chats').replaceChildren()
    ready = false
    notes = []
    pages.replaceChildren()
    setupSlides(0, 1)
    $('files').replaceChildren()
    $('filter').oninput = null
    $('filter').value = ''
    $('library').hidden = false
    document.body.classList.add('browsing')
    notice()
    sidebar(false)
    $('filename').textContent = '打开文档'
    $('filename').title = ''
    $('position').textContent = ''
    $('dialog').close()
    cancel()
    if (current) catalog(true).catch(fail)
  })
  catalog(true).catch(fail)
  startWatching()
}

// Orca only reports edits to the original editor tab. Watch copies locally,
// and wait for a stable write before opening the new version at the same page.
function startWatching() {
  if (watching) return
  watching = true
  setInterval(checkVersion, 2500)
  document.addEventListener('visibilitychange', checkVersion)
  document.addEventListener('focusin', checkVersion)
}
async function checkVersion() {
  if (!ready || busy || checking || !file || openingPath || comparing) return
  const key = token
  checking = true
  try {
    const next = revision
    if (next && !pending && !dragPage && !$('dialog').open) {
      const current = await rpc('revision', { file: next.file })
      if (key !== token || revision !== next || busy || !ready || openingPath) return
      if (current !== next.stamp && current === next.seen && !$('dialog').open) {
        await switchVersion(next.file)
        return
      }
      next.seen = current
    }
    if (!inPanel && file === editorSource) return
    const current = await rpc('version')
    if (key === token && current !== stamp) await openSide(file, true)
  } catch (e) {
    if (key === token && ready && !revision) await openSide(file, true).catch(fail)
    else if (key === token) fail(e)
  } finally {
    checking = false
  }
}
