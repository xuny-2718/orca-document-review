import test from 'node:test'
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { bindPage, graphicAt, popoverPosition } from '../plugin/interaction.mjs'

test('hover uses screen pixels, smallest overlapping graphic and foreground glyphs', () => {
  const layer = [0.1, 0.1, 0.7, 0.7],
    icon = [0.3, 0.3, 0.25, 0.25]
  assert.equal(graphicAt([layer, icon], [], [0.38, 0.42], 1000, 1000), icon)
  assert.equal(graphicAt([layer], [], [0.09, 0.42], 600, 600), layer)
  assert.equal(graphicAt([layer], [], [0.09, 0.42], 1200, 1200), null)
  assert.equal(graphicAt([layer, icon], [['文', 0.36, 0.4, 0.08, 0.08]], [0.38, 0.42], 1000, 1000), null)
})
test('composer stays within narrow viewport, flips above bottom selection and follows zoom', () => {
  const v = { width: 300, top: 38, bottom: 642 }
  const s = { width: 270, height: 82 }
  const withRail = { ...v, left: 150, width: 530, right: 680 }
  assert.deepEqual(popoverPosition({ top: 120, bottom: 190, right: 205 }, s, withRail), [158, 198])
  assert.deepEqual(popoverPosition({ top: 100, bottom: 124, right: 136 }, s, v), [8, 132])
  assert.deepEqual(popoverPosition({ top: 550, bottom: 610, right: 302 }, s, v), [22, 460])
  assert.deepEqual(
    popoverPosition({ top: 30, bottom: 610, right: 122 }, s, { ...v, width: 850 }),
    [130, 46],
  )
})

test('formula ink targets support a missing italic glyph, scripts, drag and Shift', (t) => {
  const dom = new JSDOM('<div></div>')
  t.after(() => dom.window.close())
  const el = dom.window.document.querySelector('div')
  globalThis.document = dom.window.document
  el.setPointerCapture = () => {}
  const whole = [0.1, 0.1, 0.32, 0.3]
  const digit = [0.21, 0.28, 0.014, 0.032],
    n = [0.225, 0.28, 0.016, 0.032],
    power = [0.22, 0.17, 0.008, 0.012]
  const formula = { rect: whole, symbols: [digit, n, power] }
  let selection, box
  bindPage(
    el,
    [
      ['6', ...digit],
      ['2', ...power],
    ],
    [[0.04, 0.06, 0.43, 0.39]],
    {
      native: true,
      formulas: [formula],
      automatic: () => true,
      begin: () => true,
      hover() {},
      preview() {},
      edit: (note) => (selection = note),
      box: (_, r) => (box = r),
    },
  )
  for (const size of [340, 800, 1200]) {
    Object.defineProperties(el, {
      clientWidth: { configurable: true, value: size },
      clientHeight: { configurable: true, value: size },
    })
    el.getBoundingClientRect = () => ({ left: 0, top: 0, width: size, height: size })
    const event = ([x, y, w, h], shiftKey = false) => ({
      target: el,
      button: 0,
      clientX: (x + w / 2) * size,
      clientY: (y + h / 2) * size,
      shiftKey,
    })
    el.onpointermove(event(n))
    assert.deepEqual(box, n)
    const click = (a, b = a, shift = false) => {
      el.onpointerdown(event(a, shift))
      el.onpointerup(event(b, shift))
    }
    click(n)
    assert.deepEqual(selection.rect, n)
    assert.equal(selection.quote, '')
    assert.deepEqual(selection.parentRect, whole)
    click(power)
    assert.equal(selection.quote, '2')
    click(digit, n)
    assert.ok(Math.abs(selection.rect[2] - 0.031) < 1e-6)
    click(n, n, true)
    assert.ok(Math.abs(selection.rect[2] - whole[2]) < 1e-6)
    assert.equal(selection.parentRect, undefined)
  }
})

import { pageSpan, textUnit } from '../plugin/selection.mjs'
import { findText } from '../plugin/search.mjs'
test('cross-page selection, Chinese and English word boundaries, multi-line search', () => {
  const page = (s) => [...s].map((c, i) => [c, i * 0.05, 0.15, 0.04, 0.05])
  const pages = [page('中文 Hello'), page('New Page')]
  const span = pageSpan(2, 1, [0.11, 0.17], [0.16, 0.17], (n) => pages[n - 1], 1)
  assert.equal(span.quote, 'Hello\nNew')
  assert.equal(span.segments.length, 2)
  assert.equal(textUnit(pages[0], [0.2, 0.16], 1, false).quote, 'Hello')
  assert.equal(textUnit(pages[0], [0.2, 0.16], 1, true).quote, '中文 Hello')
  assert.equal(findText([...pages[0], '\n', ...pages[1]], 'hello new').length, 1)
})
