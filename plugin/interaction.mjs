import { clamp, select, selectionFrom } from './selection.mjs'

// Prioritize glyphs over the fill behind a text box. Hit tolerance is in screen pixels.
export function graphicAt(objects, chars, [px, py], width, height, tolerance = 8) {
  if (chars.some(([c, x, y, w, h]) => c.trim() && px >= x && px <= x + w && py >= y && py <= y + h))
    return null
  let best = null,
    distance = tolerance
  for (const rect of objects) {
    const [x, y, w, h] = rect
    const d = Math.hypot(
      Math.max(0, x - px, px - x - w) * width,
      Math.max(0, y - py, py - y - h) * height,
    )
    if (d < distance || (d === distance && best && w * h < best[2] * best[3])) {
      best = rect
      distance = d
    }
  }
  return best
}

export function popoverPosition(anchor, size, viewport) {
  const gap = 8
  const fit = (n, lo, hi) => Math.max(lo, Math.min(hi, n))
  const right = viewport.right ?? viewport.width
  const minLeft = viewport.width >= size.width + gap * 2 ? (viewport.left ?? 0) + gap : gap
  const left = fit(anchor.right - size.width, minLeft, right - size.width - gap)
  const below = anchor.bottom + gap
  const above = anchor.top - size.height - gap
  const top =
    below + size.height <= viewport.bottom - gap
      ? below
      : above >= viewport.top + gap
        ? above
        : anchor.right + gap + size.width <= right
          ? anchor.top
          : below
  const side =
    top === anchor.top && below + size.height > viewport.bottom - gap && above < viewport.top + gap
  return [
    side ? Math.max(minLeft, anchor.right + gap) : left,
    fit(top, viewport.top + gap, viewport.bottom - size.height - gap),
  ]
}

// Math variables may be visible only in the rendered image. Use ink bounds for
// the exact selection and keep a second crop of the equation for context.
function showLens(el, hover, rect, equation) {
  const img = el.querySelector('img')
  if (!img?.naturalWidth) return
  const lens = document.createElement('canvas')
  lens.className = 'math-lens'
  lens.width = 320
  lens.height = 160
  const [x, y, w, h] = rect
  const cx = (x + w / 2) * img.naturalWidth,
    cy = (y + h / 2) * img.naturalHeight
  const scale = Math.min(2.5, 86 / (h * img.naturalHeight), 245 / (w * img.naturalWidth))
  const ctx = lens.getContext('2d')
  ctx.translate(160, 80)
  ctx.scale(scale, scale)
  ctx.drawImage(img, -cx, -cy)
  ctx.strokeStyle = '#147df5'
  ctx.lineWidth = 3 / scale
  ctx.strokeRect(
    (-w * img.naturalWidth) / 2 - 1,
    (-h * img.naturalHeight) / 2 - 1,
    w * img.naturalWidth + 2,
    h * img.naturalHeight + 2,
  )
  const b = el.getBoundingClientRect()
  const left = b.left + x * b.width
  lens.style.left = Math.max(5 - left, Math.min(innerWidth - left - 165, (w * b.width) / 2 - 80)) + 'px'
  const above = (y - equation[1]) * b.height + 8
  if (b.top + y * b.height - above < 126)
    lens.style.top = (equation[1] + equation[3] - y) * b.height + 8 + 'px'
  else lens.style.bottom = 'calc(100% + ' + above + 'px)'
  hover.append(lens)
}

export function bindPage(el, chars, objects, controller) {
  let start, graphic, kind, over, localText, frame, latest
  const parents = new Map()
  controller.parts?.forEach((children, i) => children.forEach((rect) => parents.set(rect, objects[i])))
  const symbols = []
  const equations = new Set()
  for (const { rect, symbols: glyphs } of controller.formulas || []) {
    equations.add(rect)
    for (const symbol of glyphs) {
      parents.set(symbol, rect)
      symbols.push(symbol)
    }
  }
  const isSymbol = (rect) => equations.has(parents.get(rect))
  const textByPart = new Map()
  function partText(rect) {
    if (!parents.has(rect) || isSymbol(rect)) return null
    if (!textByPart.has(rect)) {
      const [l, t, w, h] = rect
      const content = chars.filter(
        ([c, x, y, cw, ch]) =>
          c === '\n' || (x + cw / 2 >= l && x + cw / 2 < l + w && y + ch / 2 >= t && y + ch / 2 < t + h),
      )
      const first = content.findIndex(([c]) => c.trim())
      const last = content.findLastIndex(([c]) => c.trim())
      textByPart.set(rect, first < 0 ? null : content.slice(first, last + 1))
    }
    return textByPart.get(rect)
  }
  function onText(content, [px, py]) {
    const dx = 5 / el.clientWidth,
      dy = 3 / el.clientHeight
    return content?.some(
      ([c, x, y, w, h]) =>
        c.trim() && px >= x - dx && px <= x + w + dx && py >= y - dy && py <= y + h + dy,
    )
  }
  const hover = document.createElement('div')
  hover.className = 'hover'
  hover.hidden = true
  el.append(hover)
  function point(e) {
    const b = el.getBoundingClientRect()
    return [clamp((e.clientX - b.left) / b.width), clamp((e.clientY - b.top) / b.height)]
  }
  function hit(p, whole) {
    if (symbols.length) {
      const symbol = graphicAt(symbols, [], p, el.clientWidth, el.clientHeight, 4)
      if (symbol) return whole ? parents.get(symbol) : symbol
    }
    const parent = graphicAt(objects, controller.native ? [] : chars, p, el.clientWidth, el.clientHeight)
    if (!parent || whole) return parent
    const children = controller.parts?.[objects.indexOf(parent)]
    if (!children?.length) return parent
    // Bridge the four-pixel gap between a detail and its hover button.
    return graphicAt(children, [], p, el.clientWidth, el.clientHeight, 5) || parent
  }
  function clear() {
    if (over) controller.hover(null)
    over = null
    hover.hidden = true
    el.classList.remove('over-object')
  }
  function objectNote(rect) {
    const [x, y, w, h] = rect
    if (isSymbol(rect)) {
      const source = chars.find(
        (c) => c.length === 5 && c[1] === x && c[2] === y && c[3] === w && c[4] === h,
      )
      return {
        kind: 'area',
        rect,
        lines: [rect],
        quote: source?.[0] || '',
        math: true,
        parentRect: parents.get(rect),
        object: true,
      }
    }
    const note = select(chars, 'area', [x, y], [clamp(x + w), clamp(y + h)])
    if (!note) return null
    if (parents.has(rect)) note.parentRect = parents.get(rect)
    if (controller.kinds?.[objects.indexOf(note.parentRect || rect)] === 'picture') note.picture = true
    return { ...note, object: true }
  }
  function pick(e) {
    const end = point(e)
    const movement = Math.hypot(
      (end[0] - start[0]) * el.clientWidth,
      (end[1] - start[1]) * el.clientHeight,
    )
    if (localText) {
      const note =
        movement < 3
          ? selectionFrom(localText)
          : select(
              localText,
              'text',
              start,
              end,
              el.clientWidth / el.clientHeight,
              Math.max(0.025, 8 / el.clientHeight),
            )
      return note && { ...note, parentRect: parents.get(graphic) }
    }
    if (movement < 3) {
      if (!graphic) return null
      return objectNote(graphic)
    }
    if (isSymbol(graphic)) {
      const parentRect = parents.get(graphic)
      const last = graphicAt(symbols, [], end, el.clientWidth, el.clientHeight, 5)
      const [x, y, w, h] = graphic
      const [ex, ey, ew, eh] = last && parents.get(last) === parentRect ? last : [...end, 0, 0]
      const a = [Math.min(x, ex), Math.min(y, ey)]
      const b = [Math.max(x + w, ex + ew), Math.max(y + h, ey + eh)]
      const note = select(chars, 'area', a, b)
      if (!note) return objectNote(graphic)
      const [l, t, width, height] = parentRect
      if (a[0] < l || a[1] < t || b[0] > l + width || b[1] > t + height) return note
      return { ...note, quote: '', math: true, parentRect }
    }
    return select(chars, kind, start, end, el.clientWidth / el.clientHeight)
  }
  el.onpointerleave = clear
  el.onpointermove = (e) => {
    if (start) {
      latest = e
      if (!frame)
        frame = requestAnimationFrame(() => {
          frame = null
          controller.preview(pick(latest))
        })
      return
    }
    if (e.buttons) return
    const p = point(e)
    const rect = controller.automatic() && !e.target?.closest('button') && hit(p, e.shiftKey)
    const content = partText(rect)
    if (!rect || onText(content, p)) return clear()
    if (over === rect) return
    over = rect
    const note = objectNote(rect)
    if (!note) return clear()
    hover.classList.toggle('detail', !!note.parentRect)
    // Avoid placing a floating button across another row of text.
    hover.replaceChildren()
    if (isSymbol(rect)) showLens(el, hover, rect, parents.get(rect))
    controller.hover(content || isSymbol(rect) ? null : note)
    controller.box(hover, rect)
    hover.hidden = false
    el.classList.add('over-object')
  }
  el.onpointerdown = (e) => {
    if (e.button !== 0 || e.isPrimary === false || e.target.closest('button') || !controller.begin())
      return
    clear()
    start = point(e)
    graphic = controller.automatic() && hit(start, e.shiftKey)
    const content = partText(graphic)
    localText = onText(content, start) ? content : null
    kind =
      controller.automatic() &&
      !content &&
      !isSymbol(graphic) &&
      !e.shiftKey &&
      (!graphic || controller.native) &&
      select(chars, 'text', start, start, el.clientWidth / el.clientHeight)
        ? 'text'
        : 'area'
    el.setPointerCapture(e.pointerId)
  }
  el.onlostpointercapture = el.onpointercancel = () => {
    if (!start) return
    if (frame) cancelAnimationFrame(frame)
    frame = latest = start = null
    clear()
    controller.preview(null)
    controller.end?.()
  }
  el.onpointerup = (e) => {
    if (!start) return
    const note = pick(e)
    el.onpointercancel()
    if (note?.rect) controller.edit(note)
  }
}
