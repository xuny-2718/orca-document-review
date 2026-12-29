// Only read package parts for the submitted pages. Never resolve external relationships.
const all = (node, tag) => Array.from(node?.getElementsByTagNameNS('*', tag) || [])
const first = (node, tag) => node?.getElementsByTagNameNS('*', tag)[0]
const attr = (node, key) => Array.from(node?.attributes || []).find((a) => a.localName === key)?.value
const children = (node, tag) => Array.from(node?.children || []).filter((el) => el.localName === tag)
const text = (node) =>
  all(node, 't')
    .map((el) => el.textContent)
    .join('')
const compact = (s) => s.replace(/\s+/gu, '')
const one = (items) => (items.length === 1 ? items[0] : null)
const mid = ([x, y, w, h]) => [x + w / 2, y + h / 2]
const contains = ([x, y, w, h], [a, b]) => a >= x && b >= y && a <= x + w && b <= y + h
const relative = (rect, box) =>
  rect.map((v, i) => Math.round((10000 * (v - (i < 2 ? box[i] : 0))) / box[2 + (i % 2)]))

function expression(el) {
  const args = Array.from(el.children, expression)
  if (el.localName === 't') return el.textContent
  const values = args.filter(Boolean)
  const last = values.at(-1)
  switch (el.localName) {
    case 'f':
      return '(' + values[0] + ')/(' + last + ')'
    case 'rad':
      return '√(' + last + ')'
    case 'sSub':
      return values[0] + '_' + last
    case 'sSup':
      return values[0] + '^' + last
    default:
      return args.join('')
  }
}
function formula(scope, n) {
  const eqs = all(scope, 'oMath')
  const q = compact(n.quote)
  const eq = one(eqs) || (q && one(eqs.filter((e) => compact(text(e)).includes(q))))
  if (!eq) return
  const value = expression(eq)
  return { formula: eqs.indexOf(eq) + 1, expression: value.length <= 100 ? value : undefined }
}

function wordIndex(doc) {
  const paras = all(first(doc, 'body'), 'p').filter((p) => p.prefix !== 'a')
  const rows = paras.map((p) => compact(text(p)))
  const tables = all(doc, 'tbl')
  return (n) => {
    if (n.math) return formula(doc, n)
    const quote = compact(n.quote)
    if (!quote) return
    const matches = []
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i]
      const offset = row.indexOf(quote)
      if (offset >= 0) matches.push({ i, offset })
    }
    const found = one(matches)
    if (!found) return
    const { i, offset } = found
    const anchor = { paragraph: i + 1 }
    if (rows[i].lastIndexOf(quote) === offset) anchor.nonspaceOffset = offset
    let tc = paras[i].parentElement
    while (tc && tc.localName !== 'tc') tc = tc.parentElement
    if (tc) {
      const tr = tc.parentElement,
        table = tr.parentElement
      const cells = children(tr, 'tc')
      const col = cells
        .slice(0, cells.indexOf(tc))
        .reduce((x, c) => x + Number(attr(first(c, 'gridSpan'), 'val') || 1), 1)
      if (tables.includes(table))
        Object.assign(anchor, {
          table: tables.indexOf(table) + 1,
          row: children(table, 'tr').indexOf(tr) + 1,
          col,
        })
    }
    return anchor
  }
}

function shapes(tree, scale, ids = []) {
  const result = []
  for (const el of tree?.children || []) {
    if (!['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(el.localName)) continue
    const transform = first(el, 'xfrm')
    const off = first(transform, 'off'),
      ext = first(transform, 'ext')
    const id = Number(attr(first(el, 'cNvPr'), 'id'))
    if (
      !id ||
      !off ||
      !ext ||
      +attr(transform, 'rot') ||
      +attr(transform, 'flipH') ||
      +attr(transform, 'flipV')
    )
      continue
    const [a, b, sx, sy] = scale
    const x = a + sx * +attr(off, 'x'),
      y = b + sy * +attr(off, 'y'),
      w = sx * +attr(ext, 'cx'),
      h = sy * +attr(ext, 'cy')
    if (!(w > 0 && h > 0)) continue
    const path = [...ids, id]
    if (el.localName === 'grpSp') {
      const origin = first(transform, 'chOff'),
        size = first(transform, 'chExt')
      const dx = w / +attr(size, 'cx'),
        dy = h / +attr(size, 'cy')
      if (Number.isFinite(dx + dy))
        result.push(
          ...shapes(el, [x - dx * +attr(origin, 'x'), y - dy * +attr(origin, 'y'), dx, dy], path),
        )
    }
    result.push({ el, rect: [x, y, w, h], path })
  }
  return result
}

function tableCell(table, [x, y]) {
  const index = (items, key, v) => {
    const sizes = items.map((el) => +attr(el, key))
    let pos = v * sizes.reduce((a, b) => a + b, 0)
    return sizes.findIndex((size) => (pos -= size) < 0)
  }
  const rows = children(table, 'tr')
  const i = index(rows, 'h', y),
    j = index(all(table, 'gridCol'), 'w', x)
  if (i < 0 || j < 0) return
  for (let r = i; r >= 0; r--) {
    const cells = children(rows[r], 'tc')
    for (let c = j; c >= 0; c--) {
      const cell = cells[c]
      if (!cell || attr(cell, 'vMerge') || attr(cell, 'hMerge')) continue
      if (r + Number(attr(cell, 'rowSpan') || 1) > i && c + Number(attr(cell, 'gridSpan') || 1) > j)
        return { row: r + 1, col: c + 1 }
    }
  }
}

function chartPoint(doc, n) {
  const chart = one(all(doc, 'barChart'))
  const series = one(all(chart, 'ser'))
  if (
    !series ||
    !n.bar ||
    attr(first(chart, 'barDir'), 'val') !== 'col' ||
    all(doc, 'orientation').some((el) => attr(el, 'val') === 'maxMin')
  )
    return
  const [i, count] = n.bar
  const points = all(first(series, 'val'), 'pt')
  if (points.length !== count || points.some((p, k) => +attr(p, 'idx') !== k)) return
  const label = all(first(series, 'cat'), 'pt').find((p) => +attr(p, 'idx') === i)
  return {
    series: 1,
    point: i + 1,
    category: first(label, 'v')?.textContent.slice(0, 48),
    value: first(points[i], 'v')?.textContent.slice(0, 32),
  }
}

async function slideIndex(pkg) {
  const base = 'ppt/presentation.xml'
  const pres = await pkg.xml(base),
    links = await pkg.rels(base)
  const size = first(pres, 'sldSz')
  const pages = all(pres, 'sldId')
  const index = new Map()
  return async (n) => {
    const id = Array.from(pages[n.page - 1]?.attributes || []).find(
      (a) => a.localName === 'id' && a.namespaceURI,
    )?.value
    const link = links.get(id)
    if (!link || link.external) return
    const part = link.target
    if (!index.has(part))
      index.set(
        part,
        shapes(first(await pkg.xml(part), 'spTree'), [
          0,
          0,
          1 / +attr(size, 'cx'),
          1 / +attr(size, 'cy'),
        ]),
      )
    const candidates = index.get(part).filter((o) => contains(o.rect, mid(n.rect)))
    const target = n.parentRect || n.rect
    const match =
      one(candidates.filter((o) => o.rect.every((v, i) => Math.abs(v - target[i]) < 0.008))) ||
      one(
        candidates.filter((o) =>
          n.math
            ? first(o.el, 'oMath')
            : n.picture
              ? o.el.localName === 'pic'
              : n.quote && compact(text(o.el)).includes(compact(n.quote)),
        ),
      ) ||
      one(candidates)
    if (!match) return
    const { el, rect, path } = match
    const hint = { slide: part.split('/').at(-1), shapeId: path.at(-1) }
    if (path.length > 1) hint.groups = path.slice(0, -1)
    if (n.math) Object.assign(hint, formula(el, n))
    const table = first(el, 'tbl')
    const [x, y, w, h] = rect
    const [cx, cy] = mid(n.rect)
    if (table) Object.assign(hint, tableCell(table, [(cx - x) / w, (cy - y) / h]))
    const rel = await pkg.rels(part)
    const pic = rel.get(attr(first(el, 'blip'), 'embed'))
    if (pic && !pic.external) {
      hint.media = pic.target
      hint.inShape = relative(n.rect, rect)
    }
    const chart = rel.get(attr(first(el, 'chart'), 'id'))
    if (chart && !chart.external) {
      hint.chart = chart.target
      Object.assign(hint, chartPoint(await pkg.xml(chart.target), n))
    }
    return hint
  }
}

export async function locateNotes(blob, deck, notes) {
  const { Package } = await import('./ooxml.mjs')
  const pkg = await Package.open(blob)
  try {
    const locate = deck ? await slideIndex(pkg) : wordIndex(await pkg.xml('word/document.xml'))
    return await Promise.all(
      notes.map(async (n) => {
        const anchor = await locate(n)
        return anchor === undefined ? n : { ...n, anchor }
      }),
    )
  } finally {
    pkg.close()
  }
}
