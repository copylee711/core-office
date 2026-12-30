import { chromium } from 'playwright'
import { spawn } from 'node:child_process'
import { mkdir, mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import assert from 'node:assert/strict'
import { once } from 'node:events'
import { createInterface } from 'node:readline'
const dir = await mkdtemp(join(tmpdir(), 'core-office-'))
const python = process.platform === 'win32' ? '.venv/Scripts/python.exe' : '.venv/bin/python'
const server = spawn(
  resolve(python),
  [
    '-c',
    `import socket,uvicorn,sys
from office.demo import create
sock=socket.socket()
sock.bind(('127.0.0.1',0))
app=create(sys.argv[1])
print(sock.getsockname()[1], flush=True)
uvicorn.Server(uvicorn.Config(app,log_level='error')).run(sockets=[sock])`,
    join(dir, 'accept.db'),
  ],
  { stdio: ['ignore', 'pipe', 'inherit'] },
)
let browser
const errors = []
try {
  const port = (await once(createInterface({ input: server.stdout }), 'line'))[0]
  const base = 'http://127.0.0.1:' + port + '/office/'
  await mkdir('output/playwright', { recursive: true })
  browser = await chromium.launch({ channel: process.env.BROWSER_CHANNEL || 'chrome' })
  async function open(fmt, role = 'owner', width = 1280) {
    const p = await browser.newPage({ viewport: { width, height: width === 390 ? 844 : 630 } })
    p.setDefaultTimeout(6000)
    p.on('pageerror', (e) => errors.push(String(e)))
    await p.goto(base + fmt + '?as=' + role)
    await p.getByText('已保存', { exact: true }).waitFor()
    return p
  }
  const shot = (p, name) => p.screenshot({ path: 'output/playwright/' + name + '.png' })
  async function value(p, sel, v) {
    await p.waitForFunction(([s, x]) => document.querySelector(s)?.value === x, [sel, v])
  }
  const a = await open('docx')
  await shot(a, 'docx')
  const b = await open('docx', 'edit'),
    v = await open('docx', 'view')
  assert(await v.locator('.paper textarea').evaluate((e) => e.readOnly))
  const doc = '.paper textarea'
  await a.fill(doc, '设备预算 3500')
  await value(b, doc, '设备预算 3500')
  await value(v, doc, '设备预算 3500')
  await b.locator(doc).evaluate((el) => {
    el.focus()
    el.setSelectionRange(5, 9)
  })
  await a.locator('.cursor-layer b').getByText('陈悦').waitFor()
  await b.getByTitle('讨论', { exact: true }).click()
  await b.locator('.compose textarea').fill('报价含税吗？')
  await b.getByText('发送', { exact: true }).click()
  await a.getByTitle('讨论', { exact: true }).click()
  await a.getByText('报价含税吗？', { exact: true }).waitFor()
  await a.getByText('引用 · 3500').waitFor()
  await b.locator('.mode select').selectOption('建议')
  await b.fill(doc, '设备预算 3710（含税）')
  await a.getByTitle('修订', { exact: true }).click()
  await a.getByText('采纳', { exact: true }).click()
  await value(v, doc, '设备预算 3710（含税）')
  await a.getByTitle('历史', { exact: true }).click()
  await a.getByText('提议人 · 陈悦').waitFor()
  await shot(a, 'history')
  await a.reload()
  await value(a, doc, '设备预算 3710（含税）')
  await a.getByTitle('AI 助手', { exact: true }).click()
  await a.getByText('AI 协作 · 尚未接入').waitFor()
  console.log('PASS docx: viewer, comments, suggestion attribution, persistence, assistant')
  const x = await open('xlsx')
  await shot(x, 'xlsx')
  const y = await open('xlsx', 'edit')
  await x.locator('.formula input').last().fill('27')
  await y.locator('#A2').click()
  await y.locator('.formula input').last().fill('15')
  await x.locator('#A2').getByText('15').waitFor()
  await y.locator('#A1').getByText('27').waitFor()
  await x.locator('#A3').click()
  await x.getByTitle('自动求和').click()
  await y.locator('#A3').getByText('42').waitFor()
  await x.locator('#B1').click()
  await y.locator('#B1').click()
  await Promise.all([
    x.locator('.formula input').last().fill('冲突甲'),
    y.locator('.formula input').last().fill('冲突乙'),
  ])
  const conflict = await Promise.any(
    [x, y].map(async (page) => {
      await page.getByText('采用团队版本').waitFor()
      return page
    }),
  )
  await conflict.getByText('采用团队版本').click()
  await x.waitForFunction(() => document.querySelector('#B1 span').textContent.startsWith('冲突'))
  assert.equal(await x.locator('#B1 span').innerText(), await y.locator('#B1 span').innerText())
  console.log('PASS xlsx: concurrent cells, same-cell conflict and SUM')
  const offline = await browser.newPage()
  offline.setDefaultTimeout(8000)
  let intercept = true,
    interrupted = false
  await offline.routeWebSocket('**/api/office/ws/**', (ws) => {
    const upstream = ws.connectToServer()
    upstream.onMessage((message) => {
      if (intercept && JSON.parse(message.toString()).type === 'ack') {
        intercept = false
        interrupted = true
        ws.close({ code: 1012, reason: 'reconnect test' })
      } else ws.send(message)
    })
  })
  await offline.goto(base + 'xlsx?as=edit')
  await offline.getByText('已保存', { exact: true }).waitFor()
  await offline.locator('#D3').click()
  await offline.locator('.formula input').last().fill('重连测试')
  await x.locator('#D3').getByText('重连测试').waitFor()
  await offline.getByText('已保存', { exact: true }).waitFor()
  assert(interrupted)
  await offline.getByTitle('历史', { exact: true }).click()
  assert.equal(await offline.locator('ins').getByText('重连测试').count(), 1)
  console.log('PASS reconnect after lost ACK: exactly one event')
  const p = await open('pptx')
  await shot(p, 'pptx')
  const q = await open('pptx', 'edit')
  await p.locator('.slide .title').fill('项目进度')
  await value(q, '.slide .title', '项目进度')
  await p.getByText('添加幻灯片', { exact: true }).click()
  await q.locator('.thumbs button').nth(1).click()
  await p.locator('.notes').fill('第二页备注')
  await value(q, '.notes', '第二页备注')
  console.log('PASS pptx: new slide, title and notes')
  const m = await open('docx', 'edit', 390)
  await shot(m, 'mobile')
  assert(await m.evaluate(() => document.documentElement.scrollWidth <= innerWidth))
  assert.deepEqual(errors, [])
  console.log('PASS mobile and runtime checks')
} finally {
  await browser?.close()
  if (server.exitCode === null) {
    const exited = once(server, 'exit')
    server.kill()
    await exited
  }
  await rm(dir, { recursive: true, force: true })
}
