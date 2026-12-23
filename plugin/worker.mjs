import { mkdir, readFile, writeFile, rename, stat } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import path from 'node:path'
import {
  locate,
  documents,
  hash,
  orca as cli,
  verified,
  locations,
  office,
  previewReady,
  installPreview,
  reviewKey,
  chatTargets,
  history,
  restore,
  backup,
  submit,
  prefill,
  resolveChat,
  currentChat,
  revisionStamp,
  versions,
} from './local.mjs'

const jobs = new Map()
// Keep Office automation serial. PowerPoint can share one application across exports.
let exportsDone = Promise.resolve()
function exportOffice(file, cache) {
  const run = exportsDone.then(() => office('export', file, cache))
  exportsDone = run.catch(() => {})
  return run
}
function once(key, work) {
  if (!jobs.has(key))
    jobs.set(
      key,
      work().finally(() => jobs.delete(key)),
    )
  return jobs.get(key)
}

async function active(orca) {
  const ctx = await orca.host.call('workspace.readContext')
  const { workspaces } = await orca.host.call('workspace.list')
  const ws = workspaces.find((w) => w.id === ctx?.workspaceId)
  if (!ws || (ws.hostId && ws.hostId !== 'local') || !/^[a-z]:[\\/]/i.test(ws.path))
    throw Error('请在本机 Windows 工作区打开文档')
  return ws
}

const isDeck = (doc) => /\.pptx$/i.test(doc.file)

async function prepare(doc) {
  const { cache, root, file, digest } = doc
  await verified(root, file, digest)
  await mkdir(cache, { recursive: true })
  doc.sizes = await once(cache, async () => {
    const meta = path.join(cache, isDeck(doc) ? 'deck-v5.json' : 'sizes.json')
    try {
      await stat(path.join(cache, 'document.pdf'))
      return JSON.parse(await readFile(meta, 'utf8'))
    } catch {
      const sizes = await exportOffice(file, cache)
      await verified(root, file, digest)
      await writeFile(meta, JSON.stringify(sizes))
      return sizes
    }
  })
  return doc.sizes
}

async function pageData(doc, page) {
  if (!Number.isInteger(page) || page < 1 || page > doc.sizes.length) throw Error('页码超出范围')
  const base = path.join(doc.cache, String(page))
  const layout = base + (isDeck(doc) ? '.slide-v8.json' : '.layout-v4.json')
  return once(base, async () => {
    let geometry
    try {
      geometry = await readFile(layout, 'utf8')
      await stat(base + '.png')
    } catch {
      geometry = JSON.stringify(await office('page', doc.cache, page))
      await writeFile(layout, geometry)
    }
    const image = await readFile(base + '.png', 'base64')
    return JSON.stringify({ image, ...JSON.parse(geometry) })
  })
}

export default function activate(orca) {
  const opened = new Map()
  function remember(token, doc) {
    if (opened.size >= 64) opened.delete(opened.keys().next().value)
    opened.set(token, doc)
  }
  const sending = new Set()
  const pinned = new Map()
  orca.panels.handle('context', async () => (await active(orca)).id)
  orca.panels.handle('catalog', async () => {
    const workspace = await active(orca)
    const files = await documents(workspace.path)
    const last = pinned.get(workspace.id)
    return {
      files,
      workspaceId: workspace.id,
      root: workspace.path,
      last: files.includes(last) ? last : null,
    }
  })
  orca.panels.handle('choose', async ({ file }, { panel }) => {
    const workspace = await active(orca)
    const root = workspace.path
    if (!(await documents(root)).includes(file)) throw Error('请选择当前工作区内的文档')
    const digest = hash(await readFile(file))
    const token = randomUUID()
    remember(token, { panel: panel.id, workspace, root, matches: [file], digest })
    if (panel.id === 'review-side') pinned.set(workspace.id, file)
    return { token, digest }
  })
  function handle(name, handler) {
    orca.panels.handle(name, async (input, { panel }) => {
      let doc = opened.get(input.token)
      if (name !== 'find' && !doc && input.resume) {
        // Orca may stop an idle worker while the editor stays open.
        const { file, digest } = input.resume
        const workspace = await active(orca)
        const root = workspace.path
        await verified(root, file, digest)
        doc = { file, digest, workspace, root, panel: panel.id, ...locations(file, digest) }
        await prepare(doc)
        remember(input.token, doc)
      }
      if (name !== 'find' && doc?.panel !== panel.id) throw Error('连接已重置，请刷新预览')
      return handler(input, doc, panel.id)
    })
  }
  handle('find', async (info, _, panel) => {
    const workspace = await active(orca)
    const root = workspace.path
    const matches = await locate(root, info)
    const token = randomUUID()
    remember(token, { panel, workspace, root, matches, digest: info.digest })
    return { token, matches, root }
  })
  handle('dock', async (_, doc) => {
    if ((await active(orca)).id !== doc.workspace.id) throw Error('请切回原工作区')
    pinned.set(doc.workspace.id, doc.file)
    await cli('plugin', 'open', await reviewKey(), '--panel', 'review-side')
    await orca.panels.post('review.open', { file: doc.file })
    return true
  })
  handle('version', async (_, doc) => {
    const s = await stat(doc.file)
    return [s.mtimeMs, s.size].join('/')
  })
  handle('revision', ({ file }, doc) => revisionStamp(doc, file))
  handle('installPreview', async (_, doc) => {
    if ((await active(orca)).id !== doc.workspace.id) throw Error('请切回原工作区')
    return once('installPreview', installPreview)
  })
  handle('open', async ({ file }, doc) => {
    if (!doc.matches?.includes(file)) throw Error('文件与打开的内容不匹配')
    if (!previewReady()) return { needsSetup: true }
    Object.assign(doc, { file, ...locations(file, doc.digest) })
    const sizes = await prepare(doc)
    const draft = await readFile(path.join(doc.cache, 'draft.json'), 'utf8').catch(() => '[]')
    const s = await stat(file)
    return {
      sizes,
      notes: JSON.parse(draft),
      stamp: [s.mtimeMs, s.size].join('/'),
    }
  })
  handle('thumbs', ({ start }, doc) => {
    if (!isDeck(doc) || !Number.isInteger(start) || start < 1 || start > doc.sizes.length)
      throw Error('幻灯片页码无效')
    return once(doc.cache + '/thumbs/' + start, () => office('thumbs', doc.cache, start))
  })
  handle('page', async ({ page, part }, doc) => {
    const data = await pageData(doc, page)
    const chunk = 450000
    return { data: data.slice(part * chunk, (part + 1) * chunk), more: data.length > (part + 1) * chunk }
  })
  handle('draft', async ({ notes, token }, doc) => {
    const dest = path.join(doc.cache, 'draft.json')
    const tmp = dest + '.' + randomUUID()
    await writeFile(tmp, JSON.stringify(notes))
    await rename(tmp, dest)
    await orca.panels.post('review.drafts', { file: doc.file, digest: doc.digest, token: token, notes })
    return true
  })
  handle('chats', (_, doc) => chatTargets(doc.workspace))
  handle('history', async (_, doc) => {
    const seen = new Set([doc.digest])
    const backups = (await history(doc)).filter((name) => {
      const digest = name.slice(14, 78)
      if (seen.has(digest)) return false
      seen.add(digest)
      return true
    })
    return { backups, files: await versions(doc.file) }
  })
  async function checkWorkspace(doc) {
    if ((await active(orca)).id !== doc.workspace.id) throw Error('请切回原工作区')
  }
  for (const [name, run] of Object.entries({
    backup,
    prefill: (doc, input) => prefill(doc, input.notes, () => checkWorkspace(doc)),
    restore: (doc, input) => restore(doc, input.name),
    submit: async (doc, input) => {
      const session =
        input.current === true
          ? await currentChat(doc.workspace)
          : await resolveChat(doc.workspace, input.id)
      const receipt = await submit(doc, session, input.notes, cli, () => checkWorkspace(doc))
      if (input.id?.startsWith('new:')) {
        // Orca's default tab title includes the Markdown destination of the first message.
        // A cosmetic rename must never turn an accepted submission into a retry.
        cli(
          'chat',
          'rename',
          '--session',
          session,
          '--name',
          path.basename(receipt.revision.file),
        ).catch(() => {})
      }
      return receipt
    },
  })) {
    handle(name, async (input, doc) => {
      if ((await active(orca)).id !== doc.workspace.id) throw Error('请切回原工作区')
      if (sending.has(doc.file)) throw Error('当前文档正在处理')
      sending.add(doc.file)
      try {
        // Backup and delivery verify the file as they read it. Check before launching a new session.
        if (name === 'submit' && input.id?.startsWith('new:'))
          await verified(doc.root, doc.file, doc.digest)
        return await run(doc, input)
      } finally {
        sending.delete(doc.file)
      }
    })
  }
}
