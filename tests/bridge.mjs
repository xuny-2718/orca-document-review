import { unlinkSync, rmdirSync } from 'node:fs'
import { mkdtemp, readFile, readdir, writeFile } from 'node:fs/promises'
import { hash, orca, locations, submit } from '../plugin/local.mjs'
import path from 'node:path'
import assert from 'node:assert/strict'
import { select } from '../plugin/selection.mjs'
import { graphicAt } from '../plugin/interaction.mjs'
// The plugin excludes .test from the workspace. Expose just this synthetic
// fixture while testing the real editor bridge, never the benchmark backups.
const fixture = process.argv[2] || '中文 示例.docx'
assert.ok(['中文 示例.docx', '演示 示例.pptx', '原生图表测试.pptx'].includes(fixture))
const source = path.resolve('.test', fixture)
const bytes = await readFile(source)
const dir = await mkdtemp(path.resolve('review-fixture-'))
const file = path.join(dir, path.basename(source))
await writeFile(file, bytes, { flag: 'wx' })
const copies = []
process.on('exit', () => {
  for (const copy of copies) unlinkSync(copy)
  unlinkSync(file)
  rmdirSync(dir)
})
let token
async function request(name, args = {}) {
  const { result } = await orca(
    'plugin',
    'dev',
    'request',
    'local.document-review',
    name,
    '--data',
    JSON.stringify({ token, ...args }),
    '--timeout-ms',
    '60000',
  )
  return result
}
const found = await request('find', {
  type: path.extname(file).slice(1),
  size: bytes.length,
  digest: hash(bytes),
})
assert.ok(found.matches.length === 1 && found.matches[0] === file, 'Expected only the synthetic fixture')
token = found.token
const { sizes } = await request('open', { file })
assert.equal(sizes.length, 2)
if (file.endsWith('.pptx')) {
  const thumbs = await request('thumbs', { start: 1 })
  assert.equal(thumbs.length, 2)
  for (const image of thumbs) assert.ok(image.startsWith('/9j/'))
}
const notes = []
const targets = await request('chats')
assert.equal(new Set(targets.map((c) => c.id)).size, targets.length)
for (const target of targets) {
  assert.ok(target.id && target.agent && target.provider)
  if (target.id.startsWith('new:dsh:')) assert.match(target.title, /^DeepSeek-V4\.1-Flash/)
}
for (let page of [1, 2]) {
  let raw = ''
  for (let part = 0; ; part++) {
    const chunk = await request('page', { page, part })
    raw += chunk.data
    if (!chunk.more) break
  }
  const { chars, image, objects, native, parts } = JSON.parse(raw)
  const text = chars.map((c) => c[0]).join('')
  assert.match(text, /[一-龥]/)
  assert.match(text, /[a-z]/i)
  assert.ok(image.startsWith('iVBOR'))
  if (page === 1)
    assert.ok(
      objects.some(([, , w, h]) => w > 0.5 && h > 0.05),
      'large picture detected',
    )
  if (path.basename(file) === '原生图表测试.pptx') {
    assert.equal(native, true)
    assert.equal(objects.length, 3)
    const hit = (x, y) => graphicAt(objects, [], [x, y], ...sizes[page - 1])
    const detail = (x, y) =>
      graphicAt(parts[objects.indexOf(hit(x, y))], [], [x, y], ...sizes[page - 1], 0.01)
    if (page === 1) {
      assert.ok(detail(0.18, 0.7)[2] < 0.06)
      assert.ok(detail(0.59, 0.41)[0] > 0.55)
      assert.notEqual(detail(0.18, 0.7), detail(0.59, 0.41))
      assert.equal(detail(0.25, 0.6), null)
      assert.equal(detail(0.81, 0.5)[2], 0.125)
      assert.notEqual(detail(0.81, 0.5), detail(0.85, 0.5))
      assert.equal(hit(0.18, 0.7), hit(0.59, 0.41))
      assert.deepEqual(hit(0.18, 0.7), [0.083333, 0.266667, 0.583333, 0.592593])
      assert.deepEqual(hit(0.81, 0.5), [0.691667, 0.311111, 0.25, 0.296296])
    } else {
      assert.equal(detail(0.15, 0.41)[2], 0.25)
      assert.notEqual(detail(0.15, 0.41), detail(0.78, 0.41))
      assert.equal(parts[2].length, 7)
      assert.equal(hit(0.15, 0.41), hit(0.78, 0.41))
      assert.deepEqual(hit(0.15, 0.41), [0.083333, 0.296296, 0.833333, 0.237037])
    }
  }
  if (path.basename(file) === '演示 示例.pptx') assert.equal(parts[1].length, 7)
  if (file.endsWith('.pptx')) {
    const region =
      page === 1
        ? select(chars, 'text', [0.22, 0.12], [0.76, 0.12])
        : select(chars, 'area', [0.09, 0.25], [0.91, 0.55])
    notes.push({
      ...region,
      page,
      id: 'demo' + page,
      comment:
        page === 1 ? '把英文标题改成 Quarterly Overview。' : '用深蓝色突出最高的一列，保留其余配色。',
    })
  }
}
if (process.argv.includes('--crops') && path.basename(file) === '演示 示例.pptx') {
  const digest = hash(bytes)
  const doc = { root: process.cwd(), file, digest, sizes, ...locations(file, digest) }
  // Exercise the real backup, review manifest and image crops. Never invoke an agent.
  const fakeSend = async (command, action, address, prompt) => {
    assert.deepEqual([command, action, address], ['agent', 'send', 'orca_session_id:offline'])
    const [, href, title] = prompt.match(/^\[2 条批注\]\(<([^>]+)> (".*")\)$/)
    const revision = path.resolve(decodeURIComponent(href))
    assert.equal(revision, file.replace('.pptx', ' - 修订 1.pptx'))
    copies.push(revision)
    assert.deepEqual(await readFile(revision), bytes)
    const manifest = JSON.parse(title).match(/清单「(.+?\/review\.json)」/)[1]
    const batch = JSON.parse(await readFile(manifest, 'utf8'))
    assert.ok(!('file' in batch))
    assert.ok(!('sha256' in batch))
    assert.doesNotMatch(prompt, /sha-?256/i)
    assert.deepEqual(
      batch.notes.map((n) => n.page),
      [1, 2],
    )
    assert.match(batch.notes[0].quote, /Overview/)
    assert.ok(!batch.notes[0].screenshot)
    for (const n of batch.notes.filter(n=>n.screenshot)) {
      const png = await readFile(path.join(path.dirname(manifest), n.screenshot))
      assert.equal(png.toString('ascii', 1, 4), 'PNG')
      assert.ok(png.readUInt32BE(16) > 100 && png.readUInt32BE(20) > 20)
    }
    return { status: 'accepted', receipt: { requestId: 'local-only' } }
  }
  assert.equal((await submit(doc, 'offline', notes, fakeSend)).receipt, 'local-only')
  await submit(doc, 'offline', [notes[1]], async (_, action, id, prompt) => {
    assert.equal(action, 'send')
    assert.equal(id, 'orca_session_id:offline')
    assert.doesNotMatch(prompt, /review\.json/)
    const [, target, title] = prompt.match(/^\[1 条批注\]\(<([^>]+)> (".*")\)$/)
    assert.equal(path.resolve(decodeURIComponent(target)), file.replace('.pptx', ' - 修订 2.pptx'))
    copies.push(path.resolve(decodeURIComponent(target)))
    const message = JSON.parse(title)
    assert.ok(message.includes(notes[1].comment))
    const png = message.match(/局部图 (.+?\/1\.png)/)[1]
    assert.deepEqual(await readdir(path.dirname(png)), ['1.png'])
    assert.equal((await readFile(png)).toString('ascii', 1, 4), 'PNG')
    return { status: 'accepted', receipt: { requestId: 'single' } }
  })
  console.log('Single image and two-note batch verified offline.')
}
console.log('Preview and selection checks passed.')
