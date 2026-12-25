import test from 'node:test'
import assert from 'node:assert/strict'
import path from 'node:path'
import { tmpdir } from 'node:os'
import { mkdtemp, mkdir, readFile, rm, writeFile, utimes, symlink } from 'node:fs/promises'
import { storage, retention } from '../plugin/storage.mjs'
import { buildReview, locations } from '../plugin/local.mjs'

test('retention protects backup, active and linked data, drafts and unconfirmed attachments', async (t) => {
  const root = await mkdtemp(path.join(tmpdir(), 'review-storage-'))
  t.after(() => rm(root, { recursive: true, force: true }))
  const doc = locations('file', 'a'.repeat(64), root)
  const fresh = locations('file', 'b'.repeat(64), root)
  const second = locations('second', 'b'.repeat(64), root)
  const requests = path.join(root, 'requests')
  const sent = path.join(requests, 'a'.repeat(16))
  const done = path.join(requests, 'b'.repeat(16))
  const old = async (dir, name, content = 'safe') => {
    await mkdir(dir, { recursive: true })
    const file = path.join(dir, name)
    await writeFile(file, content)
    await utimes(file, new Date(0), new Date(0))
    return file
  }
  const backup = await old(doc.backups, '1234567890123-' + 'a'.repeat(64) + '.docx')
  const draft = await old(doc.cache, 'universal-draft.json')
  const active = await old(fresh.cache, '1.png')
  const stale = await old(doc.cache, 'document.pdf')
  const index = await old(doc.cache, 'pages-v1.json')
  const thumb = await old(doc.cache, '73.jpg')
  const user = await old(doc.cache, 'my-image.png')
  const pending = await old(sent, '1.png')
  const complete = await old(done, '1.png')
  await old(doc.dir, 'review-state.json', JSON.stringify({ batch: sent, state: 'sent' }))
  await old(second.dir, 'review-state.json', JSON.stringify({ batch: done, state: 'done' }))
  const unrelated = await old(path.join(root, 'unrelated'), '1.png')
  await symlink(path.dirname(unrelated), path.join(requests, 'c'.repeat(16)), 'junction')
  assert.equal(await retention(root), 0)
  assert.equal(await retention(root, 30), 30)
  await assert.rejects(retention(root, 1))
  const keep = new Set([fresh.cache])
  assert.equal((await storage(root, keep, 'expired', 30)).removed, 16)
  for (const file of [stale, index, thumb, complete]) await assert.rejects(readFile(file), { code: 'ENOENT' })
  await storage(root, keep, 'attachments')
  await storage(root, keep, 'preview')
  for (const file of [backup, draft, active, user, pending, unrelated])
    assert.equal(await readFile(file, 'utf8'), 'safe')
})
test('plain text and unambiguous table cells do not produce screenshot references', () => {
  const text = { kind: 'text', page: 1, quote: '文本', comment: '改写', rect: [0, 0, 0.2, 0.2] }
  const table = { ...text, parentRect: [0, 0, 0.5, 0.5], anchor: { row: 2, col: 1 } }
  const { review } = buildReview([...Array(10).fill(text), table])
  assert.doesNotMatch(JSON.stringify(review), /\.png/)
  assert.match(JSON.stringify(buildReview([{ ...table, anchor: undefined }]).review), /\.png/)
})
