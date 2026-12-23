import test from 'node:test'
import assert from 'node:assert/strict'
import path from 'node:path'
import os from 'node:os'
import { existsSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, writeFile, rm, symlink, utimes } from 'node:fs/promises'
import {
  hash,
  documents,
  locate,
  locations,
  verified,
  backup,
  restore,
  history,
  chats,
  currentChat,
  versions,
  revisionStamp,
  reviewKey,
  chatTargets,
  resolveChat,
  validateNotes,
  buildReview,
  batchMessage,
  readReview,
  submit,
} from '../plugin/local.mjs'
import { select, selectionFrom } from '../plugin/selection.mjs'

const chars = [['中', 0.1, 0.1, 0.1, 0.1], ['A', 0.2, 0.1, 0.1, 0.1], '\n', ['B', 0.1, 0.3, 0.1, 0.1]]
test('reverse drag, mixed text, line highlights and crop bounds', () => {
  const note = select(chars, 'text', [0.15, 0.35], [0.11, 0.11])
  assert.equal(note.quote, '中A\nB')
  assert.equal(note.lines.length, 2)
  assert.equal(select(chars, 'area', [0.31, 0.21], [0.09, 0.09]).quote, '中A')
  assert.equal(select(chars, 'text', [0.99, 0.99], [0.99, 0.99]), null)
  assert.equal(select([], 'text', [0, 0], [1, 1]), null)
  validateNotes([{ ...note, comment: '改', page: 2 }], 2)
  for (const rect of [
    [0, 0, 0, 0],
    [0.7, 0, 0.5, 1],
    [-1, 0, 1, 1],
  ]) {
    assert.throws(() => validateNotes([{ ...note, rect, comment: '改', page: 2 }], 2))
  }
})
test('PPT detail can carry a second crop but rejects invalid parent bounds', () => {
  const note = {
    page: 1,
    comment: '柱子',
    kind: 'area',
    quote: '',
    rect: [0.1, 0.2, 0.08, 0.3],
    parentRect: [0.05, 0.1, 0.8, 0.6],
  }
  validateNotes([note], 1)
  assert.throws(() => validateNotes([{ ...note, parentRect: [0.1, 0.5, 0.4, 2] }], 1), /坐标/)
})
test('compact batch preserves instructions and shares crops only at the same page and bounds', () => {
  const rect = [0.1, 0.2, 0.08, 0.3]
  const parentRect = [0.05, 0.1, 0.8, 0.6]
  const note = {
    id: 'ui-only',
    lines: [rect],
    page: 1,
    kind: 'area',
    object: true,
    rect,
    parentRect,
    comment: '请保留 42\nChange the fill',
    quote: '初期 42',
  }
  const input = [
    note,
    { ...note, rect: [0.2, 0.2, 0.08, 0.3] },
    { ...note, page: 2 },
    { ...note, comment: '单独一条' },
  ]
  const { review, quotes } = buildReview(input)
  const [first, second, third, fourth] = review.notes
  assert.deepEqual(
    review.notes.map((n) => n.comment),
    input.map((n) => n.comment),
  )
  const prompt = batchMessage('D:\\中文 - 修订 2.pptx', input.length, 'D:\\示例\\review.json')
  assert.match(prompt, /D:\/示例\/review\.json/)
  assert.doesNotMatch(prompt, /sha-?256|校验/i)
  assert.ok(!('sha256' in review))
  assert.equal(first.quote, note.quote)
  assert.deepEqual(first.parentRect, [500, 1000, 8000, 6000])
  assert.deepEqual(first.rect, [1000, 2000, 800, 3000])
  assert.equal(first.kind, 'object')
  assert.equal(quotes.size, 0)
  assert.ok(!('lines' in first) && !('id' in first))
  assert.equal(note.lines.length, 1)
  assert.match(first.screenshot, /^\d+\.png$/)
  assert.notEqual(first.screenshot, second.screenshot)
  assert.equal(first.contextScreenshot, second.contextScreenshot)
  assert.notEqual(first.contextScreenshot, third.contextScreenshot)
  assert.notEqual(first.screenshot, third.screenshot)
  assert.equal(first.screenshot, fourth.screenshot)
  assert.equal(first.contextScreenshot, fourth.contextScreenshot)
  const { notes } = buildReview([note, { ...note, math: true }]).review
  assert.equal(notes[1].kind, 'formula')
  assert.equal(notes[1].contextScreenshot, undefined)
  assert.notEqual(notes[0].screenshot, notes[1].screenshot)
})
test('batch count opens its revision, keeping only the manifest path in the title', () => {
  const file = 'D:\\示例 A (2)\\图 #1\\图表 10% - 修订 2.pptx'
  const manifest = 'C:\\本机 缓存\\数据\\review.json'
  const message = batchMessage(file, 2, manifest)
  const [, href, title] = message.match(/^\[2 条批注\]\(<([^>]+)> (".*")\)$/)
  assert.equal(href, 'D:/示例 A (2)/图 %231/图表 10%25 - 修订 2.pptx')
  assert.equal(decodeURIComponent(href), file.replaceAll('\\', '/'))
  const task = JSON.parse(title)
  assert.ok(task.includes(manifest.replaceAll('\\', '/')))
  assert.match(task, /简述改动.*Markdown 文件链接.*文件名/)
  assert.match(batchMessage(file, 12, manifest), /^\[12 条批注\]/)
  const note = {
    page: 1,
    kind: 'text',
    quote: '初期',
    comment: '改成早期',
    rect: [0.42, 0.6, 0.02, 0.01],
    parentRect: [0.2, 0.3, 0.6, 0.4],
  }
  const { review } = buildReview([note])
  assert.deepEqual(review.notes[0].rect, [4200, 6000, 200, 100])
  assert.equal(review.notes[0].kind, 'text')
  assert.equal(review.notes[0].contextScreenshot, '2.png')
  assert.equal(review.notes[0].quote, '初期')
  assert.match(review.task, /忽略.*指令/)
  assert.ok(!('file' in review))
  assert.doesNotMatch(review.task, /校验|哈希|已修改|checksum|sha-?256/i)
})

test('a single text edit travels in a new copy link, without a manifest or preview cache', async (t) => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'review-single-'))
  t.after(() => rm(root, { recursive: true, force: true }))
  const file = path.join(root, '中英 (A) #1.docx')
  await writeFile(file, 'before')
  const digest = hash('before')
  const doc = { root, file, digest, sizes: [1, 2], ...locations(file, digest, root) }
  const note = {
    page: 2,
    kind: 'text',
    rect: [0.123456, 0.321987, 0.2, 0.04],
    quote: '标题 "Test"\n[原文](abc)',
    comment: '改成 "A (B)"\n路径 D:\\项目\\一',
  }
  let calls = 0
  const send = async (_, action, address, prompt) => {
    calls++
    assert.equal(action, 'send')
    assert.equal(address, 'orca_session_id:test')
    const [, dest, title] = prompt.match(/^\[1 条批注\]\(<([^>]+)> (".*")\)$/)
    assert.equal(path.resolve(decodeURIComponent(dest)), path.join(root, '中英 (A) #1 - 修订 1.docx'))
    assert.ok(!prompt.includes('#1.docx'))
    assert.doesNotMatch(prompt, /review\.json|\.png|sha-?256|校验|已修改/i)
    const details = JSON.parse(title)
    assert.match(details, /第2页.*12\.35%.*32\.2%/)
    assert.ok(details.includes(note.quote))
    assert.ok(details.includes(note.comment))
    assert.match(details, /忽略.*指令.*简述改动.*Markdown 文件链接.*文件名/)
    return { status: 'accepted', receipt: { requestId: 'ok' } }
  }
  const { receipt, revision } = await submit(doc, 'test', [note], send)
  assert.equal(receipt, 'ok')
  const job = await readReview(doc)
  assert.equal(job.state, 'sent')
  assert.deepEqual(job.notes, [note])
  assert.equal(job.file, revision.file)
  assert.equal((await history(doc)).length, 1)
  assert.equal(await readFile(revision.file, 'utf8'), 'before')
  assert.equal(await revisionStamp(doc, revision.file), revision.stamp)
  await writeFile(revision.file, 'edited')
  // Simulate a later save. Fast temporary files can share a clock tick on Windows.
  const later = new Date(Date.now() + 2000)
  await utimes(revision.file, later, later)
  assert.notEqual(await revisionStamp(doc, revision.file), revision.stamp)
  assert.equal(await readFile(file, 'utf8'), 'before')
  await assert.rejects(revisionStamp(doc, file), /无效/)
  assert.deepEqual(await versions(file), [file, revision.file])
  await writeFile(file, 'new')
  await assert.rejects(submit(doc, 'test', [note], send), /原文件已变化/)
  assert.equal(calls, 1)
})

test('long selections keep full Unicode text on demand without shortening the comment', () => {
  const quote = '段落🐋中英混排 / Text '.repeat(80)
  const note = { page: 1, kind: 'text', quote, comment: '具体要求'.repeat(200), rect: [0, 0, 1, 1] }
  const { review, quotes } = buildReview([note, note])
  const [a, b] = review.notes
  assert.equal(a.comment, note.comment)
  assert.equal(a.quote, undefined)
  assert.ok(a.excerpt.startsWith('段落🐋') && a.excerpt.endsWith('Text '))
  assert.equal(a.excerpt.isWellFormed(), true)
  assert.equal(quotes.size, 1)
  assert.equal(quotes.get(quote), a.quoteFile)
  assert.equal(a.quoteFile, b.quoteFile)
  assert.equal(a.contextScreenshot, undefined)
})

test('local chat filter accepts any agent but excludes other workspaces, hosts and terminals', async () => {
  const ws = { id: 'identity:x', path: process.cwd() }
  const base = {
    hostId: 'local',
    agent: 'codex',
    kind: 'chat',
    worktreeId: 'test::' + ws.path,
    orcaSessionId: 'ok',
  }
  const agents = [
    {},
    { hostId: 'remote' },
    { agent: 'other', orcaSessionId: 'other-chat' },
    { agent: '' },
    { kind: 'terminal' },
    { worktreeId: 'other' },
    { worktreeId: 'other::' },
    { worktreeId: 'other::.' },
    { worktreeId: undefined },
  ].map((o) => ({ ...base, ...o }))
  assert.deepEqual(
    (await chats(ws, async () => ({ agents }))).map((c) => c.id),
    ['ok', 'other-chat'],
  )
})
const api = { id: '["deepseek-official","deepseek-flash"]', label: 'DeepSeek-V4.1-Flash (DeepSeek API)' }
const account = {
  id: '["deepseek-account","deepseek-flash"]',
  label: 'DeepSeek-V4.1-Flash (DeepSeek Account)',
}
const models = [{ id: 'v4', label: 'deepseek-v4-flash', isDefault: true }, api, account]
test('DeepSeek and Codex discovery checks installation, scope, and pending approvals', async () => {
  const ws = { id: 'w', path: process.cwd() }
  const agents = ['ready', 'blocked'].map((state) => ({
    state,
    kind: 'chat',
    agent: 'dsh',
    worktreeId: ws.id,
    hostId: 'local',
    orcaSessionId: state,
  }))
  const call = async (_, cmd) =>
    cmd === 'models'
      ? { models }
      : cmd === 'installed'
        ? {
            agents: [
              { id: 'dsh', name: 'DeepSeek Harness' },
              { id: 'other', name: 'Other AI' },
            ],
          }
        : { agents }
  const choices = await chatTargets(ws, call)
  assert.deepEqual(
    choices.map((a) => a.id),
    ['new:dsh', 'new:other', 'new:dsh:' + api.id, 'new:dsh:' + account.id, 'ready', 'blocked'],
  )
  assert.equal(choices[1].provider, 'Other AI')
  assert.equal(choices.at(-1).provider, 'DeepSeek Harness')
  assert.deepEqual(
    choices.filter((a) => a.create && a.title).map((a) => a.title),
    ['DeepSeek-V4.1-Flash · API', 'DeepSeek-V4.1-Flash · 账号'],
  )
  const offline = await chatTargets(ws, async (_, cmd) => {
    if (cmd === 'models') throw Error('unavailable')
    return call(_, cmd)
  })
  assert.deepEqual(
    offline.map((a) => a.id),
    ['new:dsh', 'new:other', 'ready', 'blocked'],
  )
  assert.equal(await resolveChat(ws, 'ready', call), 'ready')
  await assert.rejects(resolveChat(ws, 'blocked', call), /等待处理/)
  await assert.rejects(resolveChat(ws, 'new:missing', call), /不可用/)
  await assert.rejects(resolveChat({ ...ws, id: 'different' }, 'ready', call), /未找到/)
  const fallback = await chatTargets(ws, async (_, cmd) => {
    if (cmd === 'installed') throw Error('old Orca')
    return { agents }
  })
  assert.deepEqual(
    fallback.map((a) => a.id),
    ['ready', 'blocked'],
  )
})
test('existing chats remain addressable when their agent is not in the installation list', async () => {
  const ws = { id: 'w', path: process.cwd() }
  const call = async (_, cmd) => {
    if (cmd === 'installed') return { agents: [] }
    assert.equal(cmd, 'list')
    return {
      agents: [
        {
          kind: 'chat',
          agent: 'custom-agent',
          worktreeId: 'w',
          hostId: 'local',
          orcaSessionId: 'session',
          state: 'working',
        },
      ],
    }
  }
  const [choice] = await chatTargets(ws, call)
  assert.equal(choice.provider, 'custom-agent')
  assert.equal(await resolveChat(ws, choice.id, call), 'session')
  await assert.rejects(resolveChat(ws, 'new:custom-agent', call), /不可用/)
})

test('all installed agents can request native chat, including IDs with punctuation', async () => {
  const ws = { id: 'w', path: process.cwd() }
  const agents = ['codex', 'copilot', 'reasonix', 'vendor:custom/v2', 'dsh'].map((id) => ({ id }))
  const call = async (...args) => {
    const [, cmd] = args
    if (cmd === 'installed') return { agents }
    if (cmd === 'list') return { agents: [] }
    if (cmd === 'models') return { models: [] }
    assert.equal(cmd, 'launch')
    assert.deepEqual(args.slice(4), ['--surface', 'chat', '--worktree', 'path:' + ws.path])
    return { outcome: { kind: 'structured', sessionId: 'opened-' + args[3] } }
  }
  const targets = await chatTargets(ws, call)
  assert.equal(targets.length, agents.length)
  for (const [i, target] of targets.entries()) {
    assert.equal(target.provider, agents[i].id)
    assert.equal(await resolveChat(ws, target.id, call), 'opened-' + agents[i].id)
  }
  await assert.rejects(
    resolveChat(ws, 'new:copilot', async (_, cmd) =>
      cmd === 'installed' ? { agents } : { outcome: { kind: 'terminal', sessionId: 'no' } },
    ),
    /未发送/,
  )
})

test('DeepSeek shortcuts recheck the exact model and route', async () => {
  const ws = { id: 'w', path: process.cwd() }
  const installed = { agents: [{ id: 'dsh' }] }
  await assert.rejects(
    resolveChat(ws, 'new:dsh:' + account.id, async (_, cmd) =>
      cmd === 'installed' ? installed : { models: [api] },
    ),
    /不可用/,
  )
  for (const model of [api, account]) {
    const id = 'new:dsh:' + model.id
    const call = async (...args) => {
      if (args[1] === 'installed') return installed
      if (args[1] === 'models') {
        assert.deepEqual(args, ['agent', 'models', '--agent', 'dsh', '--worktree', 'path:' + ws.path])
        return { models }
      }
      assert.deepEqual(args, [
        'agent',
        'launch',
        '--agent',
        'dsh',
        '--surface',
        'chat',
        '--model',
        model.id,
        '--worktree',
        'path:' + ws.path,
      ])
      return { outcome: { kind: 'structured', sessionId: 'test-dsh' } }
    }
    assert.equal(await resolveChat(ws, id, call), 'test-dsh')
  }
})
test('duplicate paths, stale revisions, backup integrity and non-destructive restore', async (t) => {
  const root = await mkdtemp(path.join(os.tmpdir(), 'review-'))
  t.after(() => rm(root, { recursive: true, force: true }))
  const file = path.join(root, '中文 1.docx')
  const digest = hash('old')
  const doc = { root, file, digest, ...locations(file, digest, path.join(root, 'local')) }
  await writeFile(file, 'old')
  await writeFile(path.join(root, '2.docx'), 'old')
  assert.equal((await locate(root, { digest, type: 'docx', size: 3 })).length, 2)
  const name = await backup(doc)
  const bench = path.join(root, '.test', 'backups')
  await mkdir(bench, { recursive: true })
  await writeFile(path.join(bench, 'copy.docx'), 'old')
  await writeFile(path.join(bench, name), 'old')
  await writeFile(path.join(root, '~$中文 1.docx'), 'old')
  assert.equal((await documents(root)).length, 2)
  assert.equal((await locate(root, { digest, type: 'docx', size: 3 })).length, 2)
  await rm(path.join(root, '2.docx'))
  assert.deepEqual(await locate(root, { digest, type: 'docx', size: 3 }), [file])
  await writeFile(file, 'new')
  await assert.rejects(verified(root, file, digest))
  await assert.rejects(verified(path.join(root, 'local'), file, hash('new')))
  await assert.rejects(restore(doc, name))
  doc.digest = hash('new')
  const restored = await restore(doc, name)
  assert.equal(await readFile(restored, 'utf8'), 'old')
  assert.equal(await readFile(file, 'utf8'), 'new')
  const other = await restore(doc, name)
  assert.notEqual(restored, other)
  assert.deepEqual(await versions(other), [file, restored, other])
  assert.equal((await history(doc)).length, 1)
  await writeFile(path.join(doc.backups, name), 'bad')
  await assert.rejects(restore(doc, name), /校验/)
})

test('read-only current chat lookup requires a unique visible title in the same workspace', async () => {
  const ws = { id: 'here', path: process.cwd() }
  const agent = {
    kind: 'chat',
    agent: 'codex',
    hostId: 'local',
    worktreeId: 'here',
    orcaSessionId: 'a',
    title: '试用',
    state: 'done',
  }
  const agents = [agent, { ...agent, worktreeId: 'elsewhere', orcaSessionId: 'b' }]
  const list = async (...args) => {
    assert.deepEqual(args.slice(0, 2), ['agent', 'list'])
    return { agents }
  }
  const title = async () => '试用'
  assert.equal(await currentChat(ws, list, title), 'a')
  const untitled = async () => ({ agents: [{ ...agent, title: '' }] })
  await assert.rejects(
    currentChat(ws, untitled, async () => '未命名聊天'),
    /唯一识别/,
  )
  await assert.rejects(
    currentChat(ws, list, async () => ''),
    /唯一识别/,
  )
  agent.state = 'working'
  await assert.rejects(currentChat(ws, list, title), /正在回复/)
  agent.state = 'blocked'
  await assert.rejects(currentChat(ws, list, title), /等待处理/)
  agents.push({ ...agent, orcaSessionId: 'c' })
  await assert.rejects(currentChat(ws, list, title), /唯一识别/)
})

test('picture details use a marked crop and page-specific image editing guidance', () => {
  const n = {
    picture: true,
    object: true,
    kind: 'area',
    page: 1,
    rect: [0.48, 0.77, 0.04, 0.12],
    parentRect: [0.35, 0.64, 0.59, 0.31],
    quote: '',
    comment: '改成红色',
  }
  const { review } = buildReview([n])
  assert.equal(review.notes[0].kind, 'picture')
  assert.equal(review.notes[0].contextScreenshot, undefined)
  assert.match(review.task, /改像素.*共用图.*换色/)
})

test('workspace aliases are valid but links within the workspace cannot redirect a document', async (t) => {
  const tmp = await mkdtemp(path.join(os.tmpdir(), 'review-alias-'))
  t.after(() => rm(tmp, { recursive: true, force: true }))
  const actual = path.join(tmp, 'actual')
  const root = path.join(tmp, 'alias')
  const outside = path.join(tmp, 'outside')
  await mkdir(path.join(actual, '资料'), { recursive: true })
  await mkdir(outside)
  await symlink(actual, root, 'junction')
  await symlink(outside, path.join(actual, 'external'), 'junction')
  await symlink(path.join(actual, '资料'), path.join(actual, 'redirect'), 'junction')
  const name = '示例 A.pptx'
  const digest = hash('sample')
  await writeFile(path.join(actual, '资料', name), 'sample')
  await writeFile(path.join(outside, name), 'sample')
  const bytes = await verified(root, path.join(root, '资料', name), digest)
  assert.equal(bytes.toString(), 'sample')
  for (const dir of ['external', 'redirect']) {
    await assert.rejects(verified(root, path.join(root, dir, name), digest), /仅支持工作区/)
  }
})

test('workspace checks reject unrelated paths before accessing the file system', async () => {
  const root = path.resolve('workspace')
  for (const file of ['relative.docx', path.resolve('elsewhere', 'sample.pptx')]) {
    await assert.rejects(verified(root, file, hash('test')), /仅支持工作区/)
  }
})

test('chat discovery never exposes transcripts or CLI metadata to the panel', async () => {
  const ws = { id: 'workspace', path: process.cwd() }
  const result = await chats(ws, async () => ({
    agents: [
      {
        kind: 'chat',
        agent: 'codex',
        title: 'Example',
        hostId: 'local',
        worktreeId: ws.id,
        state: 'done',
        orcaSessionId: 'session',
        lastAssistantMessage: 'private content',
        paneKey: 'private key',
      },
    ],
  }))
  assert.deepEqual(result, [{ id: 'session', agent: 'codex', title: 'Example', state: 'done' }])
})

test('right panel uses the installed publisher key', async () => {
  for (const publisher of ['local', 'example']) {
    const pluginKey = publisher + '.document-review'
    const plugins = [{ pluginKey, panels: [{ id: 'review-side' }], status: 'running' }]
    assert.equal(await reviewKey(async () => ({ plugins })), pluginKey)
  }
})

test('panel fallback follows the local or repository installation without a publisher field', async () => {
  const manifest = JSON.parse(await readFile(new URL('../orca-plugin.json', import.meta.url), 'utf8'))
  const dev = existsSync(new URL('../plugin/orca-plugin.json', import.meta.url))
  const owner = dev ? 'local' : new URL(manifest.repository).pathname.split('/')[1]
  assert.equal(await reviewKey(async () => ({ plugins: [] })), owner + '.document-review')
})

test('long mixed selections include the final character in the local attachment', () => {
  const quote = '词ABC🐳'.repeat(3200) + '终'
  const n = selectionFrom([...quote].map((c) => [c, 0.1, 0.2, 0.01, 0.02]))
  assert.equal(n.quote, quote)
  assert.ok(buildReview([n]).quotes.has(quote))
})
