import assert from 'node:assert/strict'

// Stub only the account/model boundary. All document changes use the live collaboration server.
export async function checkAgent(open) {
  async function task(page, id, steps) {
    const profile = {
      bot: 'demo',
      name: '测试助手',
      source: 'personal',
      hasKey: true,
      memories: [],
      version: 1,
      site: { version: 0 },
      provider: 'local',
      model: 'fixture',
    }
    let calls = 0
    await page.route('**/api/account/me', (r) => r.fulfill({ json: { user: { id }, csrf: 'test' } }))
    await page.route('**/api/account/bot', (r) => r.fulfill({ json: profile }))
    await page.route('**/api/account/bot/ask', (r) => {
      const body = r.request().postDataJSON()
      assert(body.shared && body.agent && body.excerpt)
      const answer = JSON.stringify(++calls === 1 ? { read: 0 } : { summary: '方案', steps })
      return r.fulfill({ json: { answer, profile } })
    })
    await page.getByTitle('AI 助手', { exact: true }).click()
    const pane = page.locator('.account-assistant')
    await pane.getByLabel('问题', { exact: true }).fill('测试任务')
    await pane.getByText('读取文档并生成方案').click()
    await pane.getByText(/修改预览/).waitFor()
    assert.equal(calls, 2)
    return pane
  }
  async function apply(pane) {
    await pane.getByText('应用全部修改').click()
    await pane.getByText('已保存到协作文档').waitFor()
  }
  const owner = await open('docx')
  const other = await open('docx', 'edit')
  const viewer = await open('docx', 'view', 390)
  const steps = [
    {
      tool: 'table',
      after: 1,
      rows: [
        ['阶段', '月份'],
        ['练习', '十月'],
      ],
    },
    { tool: 'page', set: { footer: '培训安排' } },
    { tool: 'equation', after: 1, text: 'x^2' },
    { tool: 'note', from: 1, text: '示例说明' },
    { tool: 'toc', after: 0 },
  ]
  const preview = await task(viewer, 'view', steps)
  assert.equal(await preview.getByText('应用全部修改').count(), 0)
  const pane = await task(owner, 'owner', steps)
  await other.locator('.ProseMirror').click()
  await other.keyboard.insertText('并行编辑')
  await pane.getByText(/版本变化或未同步/).waitFor()
  assert.equal(await pane.getByText('应用全部修改').count(), 0)
  await pane.getByText('读取文档并生成方案').click()
  await apply(pane)
  const table = viewer.locator('.ProseMirror').getByText('阶段', { exact: true }).first()
  await table.waitFor()
  await viewer.reload()
  await table.waitFor()
  await pane.getByText('撤销本次操作').click()
  await table.waitFor({ state: 'hidden' })
  await viewer
    .locator('.ProseMirror')
    .getByText(/并行编辑/)
    .first()
    .waitFor()
  const sheet = await open('xlsx', 'owner', 390)
  await apply(
    await task(sheet, 'owner', [
      { tool: 'write', values: { A1: '12', A2: '20', A3: '=SUM(A1:A2)' } },
      { tool: 'format', range: 'A1:A3', set: { bold: '1' } },
      { tool: 'freeze', rows: 1, cols: 0 },
      { tool: 'chart', type: 'bar', range: 'A1:A3', title: '合计' },
    ]),
  )
  await sheet.reload()
  await sheet.locator('#A3').getByText('32').waitFor()
  await sheet.locator('.grid[data-freeze-rows="1"]').waitFor()
  const slides = await open('pptx')
  await apply(
    await task(slides, 'owner', [
      { tool: 'master', set: { titleColor: '#336699' } },
      { tool: 'slide', id: 1, set: { title: '阶段一' } },
      { tool: 'addSlide', set: { title: '阶段二' } },
    ]),
  )
  await slides.reload()
  await slides.getByText('阶段二', { exact: true }).first().waitFor()
  console.log('PASS agent lookup, preview, stale plan, viewer, undo and three-format persistence')
}
