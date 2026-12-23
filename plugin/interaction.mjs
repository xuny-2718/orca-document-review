import { clamp, select, selectionFrom, textUnit } from './selection.mjs'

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

// Use display pixels for both the threshold and zoom. Office and the built-in
// renderer export different image resolutions for the same page.
function showLens(el, rect, equation) {
  const img = el.querySelector('img')
  const lens = el.querySelector('.lens')
  if (!rect || !img?.naturalWidth) return lens?.remove()
  const [x, y, w, h] = rect
  const page = el.getBoundingClientRect()
  const width = w * page.width,
    height = h * page.height
  const longest = Math.max(width, height)
  // Include slim chart bars and table cells without enlarging big blocks.
  if (!equation && longest > 84 && Math.min(width, height) > 68) return lens?.remove()

  const view = el.closest('#viewport').getBoundingClientRect()
  const scale = Math.min(3.5, Math.max(2, 80 / longest), (view.width - 44) / width, 180 / longest)
  if (scale < 1.3) return lens?.remove()
  const sw = width * scale,
    sh = height * scale
  const lw = Math.min(view.width - 20, Math.max(160, Math.ceil(sw + 24)))
  const lh = Math.max(80, Math.ceil(sh + 24))
  const cx = page.left + (x + w / 2) * page.width
  const cy = page.top + (y + h / 2) * page.height
  const top = page.top + (equation?.[1] ?? y) * page.height
  const bottom = top + (equation?.[3] ?? h) * page.height
  const left = Math.max(view.left + 10, Math.min(view.right - lw - 10, cx - lw / 2))
  const side = Math.max(view.top + 10, Math.min(view.bottom - lh - 10, cy - lh / 2))
  const ask = document.querySelector('#ask:not([hidden])')?.getBoundingClientRect()
  const delivery = document.querySelector('#delivery:not([hidden])')?.getBoundingClientRect()
  const position = [
    [left, (ask && ask.bottom <= top ? ask.top : top) - lh - 12],
    [left, (ask && ask.top >= bottom ? ask.bottom : bottom) + 12],
    [cx + width / 2 + 12, side],
    [cx - width / 2 - lw - 12, side],
  ].find(
    ([l, t]) =>
      l >= view.left + 6 &&
      l + lw <= view.right - 6 &&
      t >= view.top + 6 &&
      t + lh <= view.bottom - 6 &&
      [ask, delivery].every(
        (b) =>
          !b || l + lw + 6 <= b.left || l >= b.right + 6 || t + lh + 6 <= b.top || t >= b.bottom + 6,
      ),
  )
  if (!position) return lens?.remove()

  const canvas = lens || document.createElement('canvas')
  canvas.className = 'lens'
  if (canvas.width !== lw * 2) canvas.width = lw * 2
  if (canvas.height !== lh * 2) canvas.height = lh * 2
  const ctx = canvas.getContext('2d')
  ctx.setTransform(2, 0, 0, 2, 0, 0)
  ctx.clearRect(0, 0, lw, lh)
  ctx.translate(lw / 2, lh / 2)
  ctx.drawImage(
    img,
    -(x + w / 2) * page.width * scale,
    -(y + h / 2) * page.height * scale,
    page.width * scale,
    page.height * scale,
  )
  ctx.strokeStyle = '#147df5'
  ctx.lineWidth = 1.5
  ctx.strokeRect(-sw / 2 - 2, -sh / 2 - 2, sw + 4, sh + 4)
  Object.assign(canvas.style, {
    width: lw + 'px',
    height: lh + 'px',
    left: position[0] - page.left + 'px',
    top: position[1] - page.top + 'px',
  })
  if (!lens) el.append(canvas)
}

export function bindPage(el, chars, objects, controller) {
  let start, graphic, kind, over, localText, frame, latest
  let lensTimer,
    cycle = -1,
    previousPoint
  function delayedLens(rect, equation) {
    clearTimeout(lensTimer)
    el.querySelector('.lens')?.remove()
    if (rect)
      lensTimer = setTimeout(() => {
        if (el.isConnected) showLens(el, rect, equation)
      }, 120)
  }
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
  // Rebuild the small-print hit list only when the page scale changes.
  let textHeight, smallPrint
  function smallGlyph([px, py]) {
    if (el.clientHeight !== textHeight) {
      textHeight = el.clientHeight
      smallPrint = chars.filter(([c, , , , h]) => h * textHeight <= 12 && c.trim())
    }
    return smallPrint.find(([, x, y, w, h]) => px >= x && px <= x + w && py >= y && py <= y + h)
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
    clearTimeout(lensTimer)
    if (!hover.hidden) controller.hover(null)
    over = null
    hover.hidden = true
    el.querySelector('.lens')?.remove()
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
    // Recognized details can be narrower than the minimum manual drag.
    const note =
      select(chars, 'area', [x, y], [clamp(x + w), clamp(y + h)]) || selectionFrom([], 'area', rect)
    if (parents.has(rect)) note.parentRect = parents.get(rect)
    if (controller.kinds?.[objects.indexOf(note.parentRect || rect)] === 'picture') note.picture = true
    if (note.parentRect && !note.picture) {
      const parts = controller.parts?.[objects.indexOf(note.parentRect)] || []
      const bars = parts
        .filter((r) => Math.abs(r[2] - w) < 0.003 && Math.abs(r[1] + r[3] - y - h) < 0.005)
        .sort((a, b) => a[0] - b[0])
      if (bars.length > 1 && bars.includes(rect)) note.bar = [bars.indexOf(rect), bars.length]
    }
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
    if (kind === 'text' && controller.span && (end[1] === 0 || end[1] === 1)) {
      const across = controller.span(start, e)
      if (across !== undefined) return across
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
          const note = pick(latest)
          controller.preview(note)
          showLens(el, note?.segments ? null : note?.rect, note?.math ? note.parentRect : null)
          if (kind === 'text' && controller.scrollText?.(latest)) el.onpointermove(latest)
        })
      return
    }
    if (e.buttons) return
    const p = point(e)
    if (!controller.automatic() || e.target?.closest('button')) return clear()
    const rect = hit(p, e.shiftKey)
    const content = partText(rect)
    const cellText = onText(content, p)
    if (!isSymbol(rect) && !e.shiftKey) {
      // Keep small print readable without turning it into a clickable object.
      const text = cellText ? content : smallGlyph(p)
      if (text) {
        if (over === text) return
        if (!hover.hidden) clear()
        over = text
        const bounds = cellText ? selectionFrom(content).rect : text.slice(1)
        delayedLens(bounds[3] * el.clientHeight <= 26 ? bounds : null)
        return
      }
    }
    if (!rect) return clear()
    if (over === rect) return
    over = rect
    const note = objectNote(rect)
    hover.classList.toggle('detail', !!note.parentRect)
    // Avoid placing a floating button across another row of text.
    controller.hover(content || isSymbol(rect) ? null : note)
    controller.box(hover, rect)
    hover.hidden = false
    el.classList.add('over-object')
    delayedLens(rect, isSymbol(rect) ? parents.get(rect) : null)
  }
  el.onclick = (e) => {
    if (
      ![2, 3].includes(e.detail) ||
      e.target.closest('button') ||
      e.altKey ||
      e.shiftKey ||
      !controller.allowText?.()
    )
      return
    const n = textUnit(chars, point(e), el.clientWidth / el.clientHeight, e.detail === 3)
    if (n) controller.edit(n)
  }
  el.onpointerdown = (e) => {
    if (e.button !== 0 || e.isPrimary === false || e.target.closest('button') || !controller.begin())
      return
    clear()
    start = point(e)
    graphic = controller.automatic() && hit(start, e.shiftKey)
    if (e.altKey && controller.automatic()) {
      const candidates = [...symbols, ...(controller.parts || []).flat(), ...objects]
        .filter((r) => graphicAt([r], [], start, el.clientWidth, el.clientHeight, 2))
        .sort((a, b) => a[2] * a[3] - b[2] * b[3])
      if (candidates.length) {
        const same =
          previousPoint && Math.hypot(previousPoint[0] - e.clientX, previousPoint[1] - e.clientY) < 5
        cycle = same ? (cycle + 1) % candidates.length : 0
        previousPoint = [e.clientX, e.clientY]
        graphic = candidates[cycle]
      }
    } else previousPoint = null
    const content = partText(graphic)
    localText = !e.altKey && onText(content, start) ? content : null
    kind =
      controller.automatic() &&
      !content &&
      !isSymbol(graphic) &&
      !e.shiftKey &&
      !e.altKey &&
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
