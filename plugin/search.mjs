import { selectionFrom } from './selection.mjs'

export function findText(chars, query) {
  const needle = query.toLowerCase().replace(/\s+/g, '')
  if (!needle) return []
  const offsets = []
  let text = ''
  chars.forEach(([c], i) => {
    if (!c.trim()) return
    const value = c.toLowerCase()
    text += value
    for (let j = 0; j < value.length; j++) offsets.push(i)
  })
  const result = []
  for (let i = text.indexOf(needle); i >= 0; i = text.indexOf(needle, i + needle.length)) {
    result.push(selectionFrom(chars.slice(offsets[i], offsets[i + needle.length - 1] + 1)))
  }
  return result
}

export function setupSearch({ $, pages, jump, read, paint, fail, viewport }) {
  let results = [],
    index = -1,
    run = 0,
    timer
  const field = $('findText'),
    bar = $('findBar')
  function close() {
    run++
    clearTimeout(timer)
    results = []
    index = -1
    bar.hidden = true
    field.value = ''
    paint()
  }
  function move(step) {
    if (!results.length) return
    index = (index + step + results.length) % results.length
    const note = results[index]
    jump([note.page, note.rect[1]])
    const page = pages.children[note.page - 1]
    const box = page.getBoundingClientRect()
    if (box.width > viewport.clientWidth)
      viewport.scrollLeft +=
        box.left + note.rect[0] * box.width - viewport.getBoundingClientRect().left - 40
    paint()
    count()
  }
  function count(progress = '') {
    $('findCount').textContent = results.length
      ? index + 1 + ' / ' + results.length + progress
      : progress || '无结果'
  }
  async function search(id, q) {
    for (let i = 0; i < pages.childElementCount; i++) {
      if (id !== run) return
      const chars = await read(i + 1)
      if (id !== run) return
      for (const match of findText(chars, q)) results.push({ ...match, page: i + 1 })
      if (index < 0 && results.length) move(1)
      count(' …')
    }
    count()
    paint()
  }
  field.oninput = () => {
    const id = ++run
    clearTimeout(timer)
    results = []
    index = -1
    paint()
    const q = field.value.trim()
    $('findCount').textContent = q ? '查找中' : ''
    if (q)
      timer = setTimeout(
        () =>
          search(id, q).catch((e) => {
            if (run === id) {
              count()
              fail(e)
            }
          }),
        180,
      )
  }
  field.onkeydown = (e) => {
    if (e.key === 'Enter' && !e.isComposing) {
      e.preventDefault()
      move(e.shiftKey ? -1 : 1)
    }
  }
  $('findPrev').onclick = () => move(-1)
  $('findNext').onclick = () => move(1)
  $('findClose').onclick = close
  $('goto').onkeydown = (e) => {
    if (e.key !== 'Enter' || e.isComposing) return
    const n = Number(e.target.value)
    if (Number.isInteger(n) && pages.children[n - 1]) jump([n, 0])
    else e.target.select()
  }
  function open(number) {
    bar.hidden = false
    $('goto').max = pages.childElementCount
    $('goto').value = $('position').textContent.split(' / ')[0]
    const input = number ? $('goto') : field
    input.focus()
    input.select()
  }
  $('position').onclick = () => open(true)
  $('find').onclick = () => (bar.hidden ? open(false) : close())
  return {
    open,
    close,
    marks(layer, highlight) {
      if (bar.hidden) return
      const page = +layer.parentElement.dataset.page
      results.forEach((match, i) => {
        if (match.page === page) highlight(layer, match, i === index ? ' found chosen' : ' found')
      })
    },
  }
}
