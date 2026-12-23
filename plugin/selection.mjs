export const clamp = (n) => Math.max(0, Math.min(1, n))
function bounds(a, b) {
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.abs(b[0] - a[0]), Math.abs(b[1] - a[1])]
}
function nearest(chars, [px, py], aspect, maxDistance = Infinity) {
  let best = Infinity,
    at = -1
  chars.forEach(([c, x, y, w, h], i) => {
    if (c === '\n') return
    const dx = Math.max(x - px, 0, px - x - w) * aspect
    const dy = Math.max(y - py, 0, py - y - h)
    const distance = dx * dx + 4 * dy * dy
    if (distance < best) {
      best = distance
      at = i
    }
  })
  return best <= maxDistance ** 2 ? at : -1
}
export function select(chars, kind, start, end, aspect = 1, tolerance = 0.025) {
  let rect = bounds(start, end)
  let picked
  if (kind === 'area') {
    const [l, t, w, h] = rect
    if (w < 0.004 || h < 0.004) return null
    picked = chars.filter(
      ([c, x, y, cw, ch]) => c === '\n' || (x < l + w && x + cw > l && y < t + h && y + ch > t),
    )
  } else {
    const a = nearest(chars, start, aspect, tolerance),
      b = nearest(chars, end, aspect)
    if (a < 0) return null
    picked = chars.slice(Math.min(a, b), Math.max(a, b) + 1)
  }
  return selectionFrom(picked, kind, rect)
}

export function selectionFrom(picked, kind = 'text', rect) {
  const quote = picked
    .map((c) => c[0])
    .join('')
    .replace(/\n+/g, '\n')
    .trim()
    .slice(0, 3000)
  if (kind === 'area') return { kind, rect, quote, lines: [rect] }
  if (!quote) return null
  const lines = []
  let line
  for (const [c, x, y, w, h] of picked) {
    if (c === '\n') {
      line = undefined
      continue
    }
    if (!line || x < line[0] || x > line[2] + 0.02 || y > line[3] || y + h < line[1]) {
      line = [x, y, x + w, y + h]
      lines.push(line)
    } else {
      line[1] = Math.min(line[1], y)
      line[2] = Math.max(line[2], x + w)
      line[3] = Math.max(line[3], y + h)
    }
  }
  function box([l, t, r, b]) {
    return bounds([clamp(l), clamp(t)], [clamp(r), clamp(b)])
  }
  const extents = lines.reduce(([l, t, r, b], [x, y, u, v]) => [
    Math.min(l, x),
    Math.min(t, y),
    Math.max(r, u),
    Math.max(b, v),
  ])
  return { kind, rect: box(extents), quote, lines: lines.map(box) }
}
