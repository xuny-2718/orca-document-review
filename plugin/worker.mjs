import { storage, retention } from './storage.mjs'
import { mkdir, readFile, writeFile, rename, stat, unlink } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import path from 'node:path'
import {
  store,
  unchangedDraft,
  readReview,
  saveReview,
  locate,
  documents,
  hash,
  orca as cli,
  verified,
  workspaceFile,
  locations,
  office,
  officePage,
  windows,
  planCrops,
  saveCrop,
  previewReady,
  rendererMode,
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
  if (!ws || (ws.hostId && ws.hostId !== 'local') || !path.isAbsolute(ws.path))
    throw Error('请在本机工作区打开文档')
  return ws
}

const isDeck = (doc) => /\.pptx$/i.test(doc.file)

function portableLayout(doc, count) {
  if (!Number.isInteger(count) || count < 1 || count > 100000) throw Error('文档页数无效')
  doc.portable = true
  doc.sizes = { length: count }
  return true
}

function draftPath(doc) {
  return path.join(doc.cache, doc.portable ? 'universal-draft.json' : 'draft.json')
}

function layoutPath(doc, page) {
  return path.join(doc.cache, page + (isDeck(doc) ? '.slide-v8.json' : '.layout-v4.json'))
}

async function prepare(doc, page = 1) {
  const { cache, root, file, digest } = doc
  await verified(root, file, digest)
  await mkdir(cache, { recursive: true })
  const { sizes, partial } = await once(cache, async () => {
    const index = path.join(cache, 'pages-v1.json')
    try {
      return { sizes: JSON.parse(await readFile(index, 'utf8')), partial: true }
    } catch { /* Try a previously exported full PDF before starting Office. */ }
    const meta = path.join(cache, isDeck(doc) ? 'deck-v5.json' : 'sizes.json')
    try {
      await stat(path.join(cache, 'document.pdf'))
      return { sizes: JSON.parse(await readFile(meta, 'utf8')), partial: false }
    } catch {
      const first = await officePage(doc, page)
      await verified(root, file, digest)
      await writeFile(layoutPath(doc, first.page), JSON.stringify(first.geometry))
      const sizes = Array(first.count).fill(first.geometry.size)
      await writeFile(index, JSON.stringify(sizes))
      return { sizes, partial: true }
    }
  })
  Object.assign(doc, { sizes, partial })
  return sizes
}

async function pageData(doc, page) {
  if (!Number.isInteger(page) || page < 1 || page > doc.sizes.length) throw Error('页码超出范围')
  const base = path.join(doc.cache, String(page))
  const layout = layoutPath(doc, page)
  return once(base, async () => {
    let geometry
    try {
      geometry = await readFile(layout, 'utf8')
      await stat(base + '.png')
    } catch {
      const data = doc.partial
        ? (await officePage(doc, page)).geometry
        : await office('page', doc.cache, page)
      geometry = JSON.stringify(data)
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
  let lastClean = 0,
    cleaning
  async function manage(action, days) {
    const keep = new Set()
    for (const doc of opened.values()) {
      if (doc.cache) keep.add(doc.cache)
      if (doc.staged?.dir) keep.add(doc.staged.dir)
    }
    return storage(store, keep, action, days)
  }
  async function expire() {
    if (Date.now() - lastClean < 86400000) return
    lastClean = Date.now()
    const days = await retention(store)
    if (days && !cleaning) {
      cleaning = manage('expired', days).finally(() => {
        cleaning = null
      })
      await cleaning
    }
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
  orca.panels.handle('choose', async ({ file, includeSource }, { panel }) => {
    const workspace = await active(orca)
    const root = workspace.path
    const bytes = await readFile(await workspaceFile(root, file))
    const digest = hash(bytes)
    const token = randomUUID()
    remember(token, { panel: panel.id, workspace, root, matches: [file], digest })
    if (panel.id === 'review-side') pinned.set(workspace.id, file)
    const source = includeSource && bytes.length <= 330000 ? bytes.toString('base64') : null
    return { token, digest, size: bytes.length, source }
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
        if (input.resume.pages) portableLayout(doc, input.resume.pages)
        else await prepare(doc)
        remember(input.token, doc)
      }
      if (name !== 'find' && doc?.panel !== panel.id) throw Error('连接已重置，请刷新预览')
      if (input.notesRef) {
        const transfer = doc.incoming
        if (!transfer || transfer.id !== input.notesRef) throw Error('批注传输中断，请重试')
        delete doc.incoming
        input = { ...input, notes: JSON.parse(transfer.text) }
      }
      return handler(input, doc, panel.id)
    })
  }
  // Keep large selections out of individual panel messages.
  handle('notesPart', ({ id, offset, chunk }, doc) => {
    if (typeof chunk !== 'string' || chunk.length > 12000 || offset > 4000000)
      throw Error('批注分段无效')
    if (!offset) doc.incoming = { id, text: '' }
    if (doc.incoming?.id !== id || doc.incoming.text.length !== offset) throw Error('批注传输中断')
    doc.incoming.text += chunk
    return true
  })
  handle('readPart', ({ offset }, doc) => {
    if (!doc.outgoing || !Number.isSafeInteger(offset) || offset < 0) throw Error('请刷新批注')
    const text = doc.outgoing.slice(offset, offset + 12000)
    const more = offset + text.length < doc.outgoing.length
    if (!more) delete doc.outgoing
    return { text, more }
  })
  handle('storage', async ({ action = 'report', days }) => {
    if (cleaning) await cleaning
    if (!['preview', 'attachments', 'report'].includes(action)) throw Error('清理选项无效')
    const keep = await retention(store, days)
    cleaning = manage(action, 0).finally(() => {
      cleaning = null
    })
    return { ...(await cleaning), days: keep }
  })
  handle('discardDraft', async ({ id }, doc) => {
    if (sending.has(doc.file) || (await active(orca)).id !== doc.workspace.id) throw Error('请稍后重试')
    sending.add(doc.file)
    try {
      await verified(doc.root, doc.file, doc.digest)
      const job = await unchangedDraft(doc)
      if (job?.file !== id || !job || (await revisionStamp(doc, id)) !== job.stamp)
        throw Error('副本已提交或发生变化，已保留文件。')
      await unlink(job.file)
      await saveReview({ ...job, state: 'done' })
      return true
    } finally {
      sending.delete(doc.file)
    }
  })
  handle('reviewState', async ({ id, state }, doc) => {
    const job = await readReview(doc, id === doc.file)
    if (!job || job.file !== id || !['done', 'failed', 'review'].includes(state))
      throw Error('批注记录已更新，请刷新')
    await saveReview({ ...job, state })
    return true
  })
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
  handle('open', async ({ file, mode, hasSource, page }, doc) => {
    if (!doc.matches?.includes(file)) throw Error('文件与打开的内容不匹配')
    Object.assign(doc, { file, ...locations(file, doc.digest) })
    mode = await rendererMode(file, mode)
    let fallback = false
    const officeReady = previewReady()
    doc.portable = mode === 'portable' || !officeReady
    if (!doc.portable) {
      try {
        await prepare(doc, Number.isSafeInteger(page) && page > 0 ? page : 1)
      } catch {
        fallback = true
        doc.portable = true
      }
    }
    if (doc.portable) {
      const data = await verified(doc.root, file, doc.digest)
      await mkdir(doc.cache, { recursive: true })
      if (!hasSource) {
        doc.bytes = data
        // Cancelled transfers must not pin entire presentations in idle sessions.
        setTimeout(() => {
          delete doc.bytes
        }, 30000).unref()
      }
    }
    const notes = await readFile(draftPath(doc), 'utf8')
      .then(JSON.parse)
      .catch(() => [])
    expire().catch(() => {})
    const outgoing = await readReview(doc)
    const incoming = await readReview(doc, true)
    const review = outgoing && outgoing.state !== 'done' ? outgoing : incoming || outgoing
    if (
      review &&
      review.file === doc.file &&
      ['sent', 'unknown', 'draft'].includes(review.state) &&
      review.digest !== doc.digest
    ) {
      review.state = 'review'
      await saveReview(review)
    }
    const payload = { notes, review }
    const data = JSON.stringify(payload)
    if (Buffer.byteLength(data) > 48000) doc.outgoing = data
    else delete doc.outgoing
    const s = await stat(file)
    return {
      portable: doc.portable,
      windows,
      fallback,
      officeReady,
      sizes: doc.portable ? null : doc.sizes,
      ...(doc.outgoing ? { segmented: true } : payload),
      stamp: [s.mtimeMs, s.size].join('/'),
    }
  })
  handle('source', async ({ part }, doc) => {
    if (!Number.isSafeInteger(part) || part < 0) throw Error('预览请求无效')
    const bytes = doc.bytes || (await verified(doc.root, doc.file, doc.digest))
    if (!doc.bytes && !part) {
      doc.bytes = bytes
      setTimeout(() => {
        if (doc.bytes === bytes) delete doc.bytes
      }, 30000).unref()
    }
    const start = part * 330000
    const more = start + 330000 < bytes.length
    if (!more) delete doc.bytes
    return { data: bytes.subarray(start, start + 330000).toString('base64'), more }
  })
  handle('layout', ({ count }, doc) => {
    if (!doc.portable) throw Error('预览模式已变化')
    return portableLayout(doc, count)
  })
  handle('planCrops', ({ notes }, doc) => {
    if (!doc.portable) throw Error('预览模式已变化')
    return planCrops(doc, notes)
  })
  handle('crop', (input, doc) => saveCrop(doc, input))
  handle('thumbs', async ({ start, single }, doc) => {
    if (
      doc.portable ||
      !isDeck(doc) ||
      !Number.isInteger(start) ||
      start < 1 ||
      start > doc.sizes.length
    )
      throw Error('幻灯片页码无效')
    if (!doc.partial)
      return once(doc.cache + '/thumbs/' + start + '/' + !!single, () =>
        office('thumbs', doc.cache, start, single ? 1 : 12),
      )
    const images = []
    for (let n = start; n <= Math.min(doc.sizes.length, single ? start : start + 11); n++) {
      const file = path.join(doc.cache, n + '.jpg')
      images.push(await once(file, async () => {
        try {
          return await readFile(file, 'base64')
        } catch {
          await officePage(doc, n, true)
          return readFile(file, 'base64')
        }
      }))
    }
    return images
  })
  handle('page', async ({ page, part }, doc) => {
    if (doc.portable) throw Error('预览模式已变化')
    if (!Number.isSafeInteger(part) || part < 0) throw Error('分页参数无效')
    const data = doc.transfers?.get(page) || (await pageData(doc, page))
    const chunk = 450000
    const more = data.length > (part + 1) * chunk
    if (more) {
      doc.transfers ||= new Map()
      doc.transfers.set(page, data)
      if (!part) setTimeout(() => doc.transfers?.delete(page), 30000).unref()
    } else doc.transfers?.delete(page)
    return { data: data.slice(part * chunk, (part + 1) * chunk), more }
  })
  handle('draft', async ({ notes, token }, doc) => {
    const dest = draftPath(doc)
    const tmp = dest + '.' + randomUUID()
    await writeFile(tmp, JSON.stringify(notes))
    await rename(tmp, dest)
    await orca.panels.post('review.drafts', {
      file: doc.file,
      digest: doc.digest,
      token,
      ...(Buffer.byteLength(JSON.stringify(notes)) > 48000 ? { reload: true } : { notes }),
      portable: doc.portable,
    })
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
