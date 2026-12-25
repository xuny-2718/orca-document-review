import { layoutDocx, loadPresentation, css } from './ooxml.mjs'
import { clamp } from './selection.mjs'

// Match the native cropper: detect solid bars on a flat background, never infer text from pictures.
function pictureParts(source, [x, y, w, h]) {
  const tile = document.createElement('canvas')
  const scale = Math.min(1, 320 / Math.max(w * source.width, h * source.height))
  const width = (tile.width = Math.round(w * source.width * scale))
  const height = (tile.height = Math.round(h * source.height * scale))
  if (Math.min(width, height) < 25) return []
  const ctx = tile.getContext('2d')
  ctx.drawImage(
    source,
    x * source.width,
    y * source.height,
    w * source.width,
    h * source.height,
    0,
    0,
    width,
    height,
  )
  const pixels = ctx.getImageData(0, 0, width, height).data
  const bg = (width * 2 + 2) * 4
  const mask = new Uint8Array(width * height)
  let count = 0
  for (let i = 0; i < mask.length; i++) {
    for (let c = 0; c < 3; c++) {
      if (Math.abs(pixels[i * 4 + c] - pixels[bg + c]) <= 50) continue
      mask[i] = 1
      count++
      break
    }
  }
  if (count > mask.length * 0.52) return []
  const boxes = [],
    stack = []
  function visit(i) {
    if (!mask[i]) return
    mask[i] = 0
    stack.push(i)
  }
  for (let i = 0; i < mask.length; i++) {
    if (!mask[i]) continue
    let left = i % width,
      right = left,
      top = Math.floor(i / width),
      bottom = top,
      area = 0
    visit(i)
    while (stack.length) {
      const n = stack.pop(),
        col = n % width
      left = Math.min(left, col)
      right = Math.max(right, col)
      bottom = Math.max(bottom, Math.floor(n / width))
      area++
      if (col) visit(n - 1)
      if (col < width - 1) visit(n + 1)
      visit(n - width)
      visit(n + width)
    }
    const rw = right - left + 1,
      rh = bottom - top + 1
    if (Math.min(rw, rh) >= 6 && area > 0.78 * rw * rh)
      boxes.push([x + (w * left) / width, y + (h * top) / height, (w * rw) / width, (h * rh) / height])
  }
  return boxes.length >= 2 && boxes.length <= 60 ? boxes : []
}

// Measure and rasterize the same isolated page. Host styles must never affect the layout.
function geometry(page) {
  const origin = page.getBoundingClientRect()
  const chars = [],
    objects = [],
    parts = [],
    kinds = [],
    formulas = new Map()
  function box(node) {
    const b = node.getBoundingClientRect()
    const left = clamp((b.left - origin.left) / origin.width)
    const top = clamp((b.top - origin.top) / origin.height)
    const width = clamp((b.right - origin.left) / origin.width) - left
    const height = clamp((b.bottom - origin.top) / origin.height) - top
    if (width > 0 && height > 0) return [left, top, width, height]
  }
  const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
  const range = document.createRange()
  let prev
  for (let node; (node = walker.nextNode()); ) {
    const el = node.parentElement
    if (el.closest('defs, title, desc, style, script, annotation')) continue
    const math = el.closest('math')
    let offset = 0
    for (const c of node.data) {
      range.setStart(node, offset)
      offset += c.length
      range.setEnd(node, offset)
      const r = box(range)
      if (!r) continue
      if (prev && Math.abs(prev[1] - r[1]) > Math.max(prev[3], r[3]) * 0.65) chars.push('\n')
      chars.push([c, ...r])
      prev = r
      if (math && c.trim()) {
        if (!formulas.has(math)) formulas.set(math, { rect: box(math), symbols: [] })
        formulas.get(math).symbols.push(r)
      }
    }
  }
  for (const el of page.querySelectorAll(
    '.pptx-sp,.pptx-pic,.pptx-chart,.pptx-table,.docx-chart,.docx-vml,.docx-fill,.docx-group',
  )) {
    const r = box(el)
    if (!r || r[2] * r[3] > 0.97 || r[2] < 0.003 || r[3] < 0.003) continue
    const picture = el.matches('.pptx-pic,.docx-vml') && !!el.querySelector('img')
    if (el.matches('.pptx-sp') && !el.querySelector('.pptx-geom')) continue
    objects.push(r)
    kinds.push(picture ? 'picture' : 'object')
    const children = el.matches('.pptx-table')
      ? 'td'
      : el.matches('.pptx-chart,.docx-chart')
        ? 'rect,path,circle,polygon'
        : null
    parts.push(
      children
        ? Array.from(el.querySelectorAll(children), box).filter(
            (b) => b && b[2] > 0.002 && b[3] > 0.002 && b[2] * b[3] < r[2] * r[3] * 0.85,
          )
        : [],
    )
  }
  return {
    chars,
    objects,
    parts,
    kinds,
    native: true,
    formulas: [...formulas.values()].filter((f) => f.rect),
  }
}

async function draw(doc, index, size, mode) {
  const thumb = mode === 'thumb'
  const preview = mode === 'preview'
  const host = document.createElement('div')
  host.style.cssText =
    'all:initial;position:fixed;top:0;left:0;opacity:0;pointer-events:none;contain:strict'
  const shadow = host.attachShadow({ mode: 'closed' })
  const style = document.createElement('style')
  style.textContent = css
  const page = document.createElement('div')
  shadow.append(style, page)
  document.body.append(host)
  try {
    if (doc.slides) await doc.renderSlide(index, page)
    else await doc.renderPage(index, page)
    // A standalone equation in a slide uses display-size fractions.
    for (const math of page.querySelectorAll('.pptx-p math')) {
      if (math.closest('.pptx-p').textContent.trim() === math.textContent.trim())
        math.style.mathStyle = 'normal'
    }
    const { width, height } = size
    if (preview) {
      // Show the isolated page itself. No character measurement, SVG copy,
      // second image decode or canvas encoding on the first-paint path.
      host.style.cssText = ''
      host.inert = true
      const fit = new ResizeObserver(([{ contentRect: rect }]) => {
        const scale = Math.min(rect.width / width, rect.height / height)
        page.style.transform = 'scale(' + scale + ')'
      })
      fit.observe(host)
      return { host, close: () => fit.disconnect() }
    }
    await document.fonts.ready
    const detail = thumb ? {} : geometry(page)
    if (mode === 'text') return detail.chars
    const scale = thumb ? Math.min(256 / width, 240 / height) : Math.min(2, 4096 / width, 4096 / height)
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(width * scale))
    canvas.height = Math.max(1, Math.round(height * scale))
    // Only serialize the renderer's output, never the original document XML.
    const xml = new XMLSerializer().serializeToString(page)
    const svg =
      '<svg xmlns="http://www.w3.org/2000/svg" width="' +
      canvas.width +
      '" height="' +
      canvas.height +
      '" viewBox="0 0 ' +
      width +
      ' ' +
      height +
      '"><style>' +
      css +
      '</style><foreignObject width="100%" height="100%">' +
      xml +
      '</foreignObject></svg>'
    const img = new Image()
    img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
    await img.decode()
    canvas.getContext('2d').drawImage(img, 0, 0)
    if (!thumb)
      detail.kinds.forEach((kind, i) => {
        if (kind === 'picture') detail.parts[i] = pictureParts(canvas, detail.objects[i])
      })
    return { ...detail, image: canvas.toDataURL(thumb ? 'image/jpeg' : 'image/png', 0.84).split(',')[1] }
  } finally {
    host.remove()
  }
}

export async function portableView(blob, deck) {
  const doc = await (deck ? loadPresentation(blob) : layoutDocx(blob))
  const pages = deck ? doc.slides.map(() => doc) : doc.pages
  if (!pages.length || pages.some((p) => !(p.width > 0 && p.height > 0))) {
    doc.close()
    throw Error('文档没有可预览的页面')
  }
  return {
    sizes: pages.map((p) => [p.width * 0.75, p.height * 0.75]),
    preview: (n) => draw(doc, n - 1, pages[n - 1], 'preview'),
    text: (n) => draw(doc, n - 1, pages[n - 1], 'text'),
    page: (n, thumb = false) => draw(doc, n - 1, pages[n - 1], thumb ? 'thumb' : 'page'),
    close: () => doc.close(),
  }
}

export function crop(img, rect, mark) {
  const { naturalWidth: w, naturalHeight: h } = img
  const [x, y, width, height] = rect
  const l = Math.max(0, Math.floor(w * x) - 16),
    t = Math.max(0, Math.floor(h * y) - 16)
  const canvas = document.createElement('canvas')
  canvas.width = Math.min(w, Math.ceil(w * (x + width)) + 16) - l
  canvas.height = Math.min(h, Math.ceil(h * (y + height)) + 16) - t
  const ctx = canvas.getContext('2d')
  ctx.drawImage(img, -l, -t)
  if (mark) {
    ctx.strokeStyle = '#147df5'
    ctx.lineWidth = 3
    ctx.strokeRect(w * mark[0] - l - 2, h * mark[1] - t - 2, w * mark[2] + 4, h * mark[3] + 4)
  }
  return canvas.toDataURL().split(',')[1]
}
