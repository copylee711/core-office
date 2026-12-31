import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkSectionCases(open, shot, python) {
  const v = await open('docx', 'view')
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (name) => a.getByText(name, { exact: true }).filter({ visible: true }).first()
    const openTab = async (name) => {
      if (!(await tab(name).isVisible())) await a.getByTitle('更多选项卡').click()
      await tab(name).click()
    }
    const waitSaved = () => a.getByText('已保存', { exact: true }).waitFor()

    // Seed Section 1 content
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('第一节前言：采用小写罗马页码与第一节页眉。')
    await waitSaved()

    // Configure Section 1 header + lowerRoman page numbers
    await openTab('布局')
    await a.getByRole('button', { name: '页面设置' }).click()
    const setupDlg = a.getByRole('dialog', { name: '页面设置' })
    await setupDlg.waitFor()
    await setupDlg.getByPlaceholder('例如：项目计划书').fill('第一节页眉')
    await setupDlg.getByLabel('页码位置').selectOption('bottom-center')
    await setupDlg.getByRole('button', { name: '确定', exact: true }).click()
    await setupDlg.waitFor({ state: 'detached' })
    await waitSaved()

    await openTab('插入')
    await a.getByTitle('页码', { exact: true }).click()
    await a.locator('.page-number-menu').getByRole('button', { name: '管理页码' }).click()
    const numDlg = a.getByRole('dialog', { name: '管理页码' })
    await numDlg.getByLabel('编号格式').selectOption('lowerRoman')
    await numDlg.getByRole('button', { name: '确定', exact: true }).click()
    await numDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    // L08: Insert Next-Page Section Break -> Section 2
    await a.locator('.ProseMirror p').first().click()
    await a.keyboard.press('End')
    await openTab('布局')
    await a.getByRole('button', { name: '分隔符' }).click()
    await a.locator('.pop').getByRole('button', { name: '分节符（下一页）' }).click()
    await a.keyboard.type('第二节正文：独立页眉且页码重启为阿拉伯数字 1。')
    await waitSaved()

    // L08: Insert Continuous Section Break -> Section 3 (linked header)
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '分隔符' }).click()
    await a.locator('.pop').getByRole('button', { name: '分节符（连续）' }).click()
    await a.keyboard.type('第三节连续分节内容：保持链接上一节页眉。')
    await waitSaved()

    await v.locator('.ProseMirror p.sec-break-nextPage').waitFor()
    await v.locator('.ProseMirror p.sec-break-continuous').waitFor()

    // B03 & N12: Configure Section 2 (unlink header, set independent header, decimal format start=1, landscape + 2 cols)
    await a.locator('.ProseMirror p.sec-break-nextPage').click()
    await a.getByRole('button', { name: '页面设置' }).click()
    await setupDlg.waitFor()
    await setupDlg.getByText('第 2 节 / 共 3 节').waitFor()
    await setupDlg.getByLabel('链接到上一节').uncheck()
    await setupDlg.getByPlaceholder('例如：项目计划书').fill('第二节独立页眉')
    await setupDlg.getByLabel('本节页码格式').selectOption('decimal')
    await setupDlg.getByLabel('本节起始页码').fill('1')
    await setupDlg.getByLabel('弹窗分栏').selectOption('2')
    await shot(a, 'section-setup-' + width)
    await setupDlg.getByRole('button', { name: '确定', exact: true }).click()
    await setupDlg.waitFor({ state: 'detached' })
    await waitSaved()

    // Verify Page 1 has Section 1 header + lowerRoman 'i', Page 2 has Section 2 header + restarted '1'
    await v.waitForFunction(() => {
      const furn = [...document.querySelectorAll('.page-furniture')]
      if (furn.length < 2) return false
      const h1 = furn[0].querySelector('.page-header-strip')?.textContent || ''
      const f1 = furn[0].querySelector('.page-folio')?.textContent?.trim() || ''
      const h2 = furn[1].querySelector('.page-header-strip')?.textContent || ''
      const f2 = furn[1].querySelector('.page-folio')?.textContent?.trim() || ''
      return h1.includes('第一节页眉') && f1 === 'i' && h2.includes('第二节独立页眉') && f2 === '1'
    })
    await shot(a, 'section-canvas-' + width)

    // Export DOCX on desktop & verify multi-section OOXML roundtrip
    if (width === 1440) {
      await openTab('文件')
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/section-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`import json
from pathlib import Path
from zipfile import ZipFile
from office.docx_io import read_docx
raw = Path('output/playwright/section-edited.docx').read_bytes()
with ZipFile('output/playwright/section-edited.docx') as zf:
    dxml = zf.read('word/document.xml').decode()
assert 'w:sectPr' in dxml and 'w:val="continuous"' in dxml
m, w = read_docx(raw)
assert all('统一使用第一节' not in x for x in w)
secs = json.loads(m['page']['sections'])
assert len(secs) == 2
assert secs[0]['linkHeader'] == '0' and secs[0]['header'] == '第二节独立页眉'
assert secs[0]['pageFormat'] == 'decimal' and secs[0]['pageStart'] == '1'
assert secs[1]['linkHeader'] == '1'`,
      ])
    }

    // Reload persistence & zero horizontal overflow
    await a.reload()
    await a.locator('.ProseMirror p.sec-break-nextPage').waitFor()
    await a.locator('.ProseMirror p.sec-break-continuous').waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS section', width)
    await a.close()
  }
  await v.close()
}
