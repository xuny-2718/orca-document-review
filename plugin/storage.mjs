import path from 'node:path'
import { readdir, lstat, readFile, writeFile, unlink, mkdir, rmdir, realpath } from 'node:fs/promises'

const hashName = /^[0-9a-f]{64}$/
const preview =
  /^(document\.pdf|sizes\.json|(?:deck|shapes|pages)-v\d+\.json|\d+\.(?:png|jpg|(?:slide|layout)-v\d+\.json))$/
const attachment = /^(review\.json|\d+\.(?:txt|png))$/
const days = [0, 7, 30, 90]
const day = 86400000

async function entries(dir) {
  try {
    const info = await lstat(dir)
    return info.isDirectory() && !info.isSymbolicLink()
      ? await readdir(dir, { withFileTypes: true })
      : []
  } catch (e) {
    if (e.code !== 'ENOENT') throw e
    return []
  }
}
export async function retention(root, value) {
  const dest = path.join(root, 'retention-days')
  if (value !== undefined) {
    if (!days.includes(value)) throw Error('保留期限无效')
    await mkdir(root, { recursive: true })
    await writeFile(dest, String(value))
    return value
  }
  const saved = Number(await readFile(dest, 'utf8').catch(() => '0'))
  return days.includes(saved) ? saved : 0
}

// Never remove a directory tree. Only delete known regenerable files,
// excluding open previews, drafts, backups and outstanding requests.
export async function storage(root, protectedPaths = new Set(), action = 'report', age = 0) {
  if (!['report', 'preview', 'attachments', 'expired'].includes(action)) throw Error('清理选项无效')
  if (action === 'expired' && (!days.includes(age) || !age)) throw Error('保留期限无效')
  const totals = { preview: 0, attachments: 0, protected: 0, removed: 0 }
  const active = new Set(protectedPaths)
  const completed = new Set()
  const cutoff = Date.now() - age * day
  const base = await realpath(root).catch(() => null)
  if (!base) return totals
  const directories = (await entries(root)).filter((e) => e.isDirectory() && hashName.test(e.name))
  async function visit(dir, category, pattern) {
    const files = (await entries(dir)).filter((e) => e.isFile() && pattern.test(e.name))
    if (!files.length) return
    const listing = []
    let newest = 0
    for (const f of files) {
      const file = path.join(dir, f.name)
      const info = await lstat(file).catch(() => null)
      if (!info?.isFile()) continue
      newest = Math.max(newest, info.mtimeMs)
      listing.push({ file, info })
    }
    const locked =
      active.has(dir) ||
      category === 'protected' ||
      (category === 'attachments' && !completed.has(dir) && newest > Date.now() - day)
    const clean =
      !locked &&
      (category === action ||
        (action === 'expired' && newest < cutoff && (category !== 'attachments' || completed.has(dir))))
    for (const { file, info } of listing) {
      if (clean && !protectedPaths.has(dir)) {
        const target = await realpath(file).catch(() => null)
        const check = await lstat(file).catch(() => null)
        if (
          target === path.join(base, path.relative(root, file)) &&
          check?.isFile() &&
          check.ino === info.ino &&
          check.ctimeMs === info.ctimeMs
        ) {
          await unlink(file)
          totals.removed += info.size
          continue
        }
      }
      totals[locked ? 'protected' : category] += info.size
    }
    if (clean) await rmdir(dir).catch(() => {})
  }
  for (const item of directories) {
    const dir = path.join(root, item.name)
    const job = await readFile(path.join(dir, 'review-state.json'), 'utf8')
      .then(JSON.parse)
      .catch(() => null)
    if (job?.batch) (job.state === 'done' ? completed : active).add(job.batch)
    const parent = path.join(dir, 'preview-v2')
    for (const digest of await entries(parent)) {
      if (!digest.isDirectory() || !hashName.test(digest.name)) continue
      const folder = path.join(parent, digest.name)
      await visit(folder, 'preview', preview)
      await visit(folder, 'protected', /^(?:universal-)?draft\.json$/)
    }
    await visit(path.join(dir, 'backups'), 'protected', /^\d+-[0-9a-f]{64}\.(docx|pptx)$/i)
    await visit(dir, 'protected', /^review-state\.json$/)
  }
  const requests = path.join(root, 'requests')
  for (const item of await entries(requests)) {
    if (item.isDirectory() && /^[A-Za-z0-9_-]{16}$/.test(item.name))
      await visit(path.join(requests, item.name), 'attachments', attachment)
  }
  return totals
}
