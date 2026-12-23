import assert from 'node:assert/strict'

export async function runScale(page, baseline = false) {
  const session = await page.context().newCDPSession(page)
  for (const ext of ['pptx', 'docx']) {
    const title = '压力测试.' + ext
    await page.click('#choose')
    const item = page.locator('#options').getByText(title)
    const old = await page.locator('.page').first().elementHandle()
    const start = Date.now()
    await item.click()
    await page.waitForFunction((el) => !el.isConnected, old)
    await page.waitForFunction(
      (name) =>
        document.getElementById('filename').textContent === name &&
        document.querySelector('.page .marks'),
      title,
      { timeout: 60000 },
    )
    const first = Date.now() - start
    const count = await page.locator('.page').count()
    assert.equal(count, 100)
    const load = []
    for (let n = 2; n <= count; n++) {
      const before = Date.now()
      await page.evaluate((n) => {
        const nav = document.getElementById('slides')
        if (nav.hidden) document.querySelectorAll('.page')[n - 1].scrollIntoView({ block: 'center' })
        else nav.children[n - 1].click()
      }, n)
      await page.waitForFunction(
        (n) => document.querySelectorAll('.page')[n - 1].querySelector('.marks') !== null,
        n,
      )
      load.push(Date.now() - before)
    }
    const pages = await page.locator('.page .marks').count()
    await session.send('HeapProfiler.collectGarbage')
    const heap = Math.round((await session.send('Runtime.getHeapUsage')).usedSize / 1048576)
    console.log({
      ext,
      count,
      firstMs: first,
      medianMs: load.sort((a, b) => a - b)[49],
      p95Ms: load[94],
      pages,
      heapMB: heap,
    })
    if (!baseline) assert.ok(pages <= 10)
  }
}
