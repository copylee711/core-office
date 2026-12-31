import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { join } from 'node:path'
import { tmpdir } from 'node:os'

export async function checkAdvancedEditCases(open, shot, python) {
  const pngPath = join(tmpdir(), 'core-office-i12-test.png')
  execFileSync(python, [
    '-c',
    'import sys; from PIL import Image; Image.new("RGB", (80, 50), "#446995").save(sys.argv[1], "PNG")',
    pngPath,
  ])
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

    // Seed document with a heading + paragraphs containing numbers/words for H28 + a tall table for T15/T16
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('# 第一章 测试总览')
    await a.keyboard.press('Enter')
    await a.keyboard.type('选区范围：alpha 12 与 beta 34；外部范围：alpha 56。')
    await a.keyboard.press('Enter')
    await a.keyboard.type('图片占位段')
    await waitSaved()

    // H28: Special char search (^#) + regex + selection-only replace + GoTo
    await a.keyboard.press('Control+f')
    const findPanel = a.locator('.find-panel')
    await findPanel.waitFor()
    await findPanel.getByPlaceholder('查找内容（支持 ^p ^t ^#）').fill('^#^#')
    await findPanel.locator('.search-context').nth(2).waitFor()
    assert.equal(await findPanel.locator('.search-context').count(), 3)

    // Test regex mode: match beta \d+
    await findPanel.getByLabel('正则表达式').check()
    await findPanel.getByPlaceholder('查找内容（支持 ^p ^t ^#）').fill('beta \\d+')
    await findPanel.locator('.search-context').first().waitFor()
    assert.equal(await findPanel.locator('.search-context').count(), 1)
    await findPanel.getByLabel('正则表达式').uncheck()

    // Test selection-only replace: select first half containing "alpha 12", replace "alpha" -> "OMEGA"
    await a.evaluate(() => {
      const root = document.querySelector('.ProseMirror')
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      let node
      while ((node = walker.nextNode())) {
        const idx = node.textContent.indexOf('选区范围：alpha 12')
        if (idx >= 0) {
          const r = document.createRange()
          r.setStart(node, idx)
          r.setEnd(node, idx + '选区范围：alpha 12'.length)
          const sel = window.getSelection()
          sel.removeAllRanges()
          sel.addRange(r)
          root.focus()
          document.dispatchEvent(new Event('selectionchange'))
          return
        }
      }
      throw new Error('selection text not found')
    })
    await a.waitForTimeout(150)
    await findPanel.getByLabel('仅所选内容').check()
    await findPanel.getByPlaceholder('查找内容（支持 ^p ^t ^#）').fill('alpha')
    await findPanel.getByPlaceholder('替换为').fill('OMEGA')
    await findPanel.getByRole('button', { name: '全部替换', exact: true }).click()
    await waitSaved()
    const bodyAfterSelReplace = await v.locator('.ProseMirror').textContent()
    assert.ok(bodyAfterSelReplace.includes('OMEGA 12') && bodyAfterSelReplace.includes('alpha 56'))
    await findPanel.getByLabel('仅所选内容').uncheck()
    await findPanel.getByPlaceholder('查找内容（支持 ^p ^t ^#）').fill('')

    // Close nav panel on narrow screen before ribbon work
    await findPanel.getByRole('tab', { name: '定位' }).click()
    await findPanel.getByLabel('定位目标').selectOption('heading')
    await findPanel.getByLabel('定位值').fill('1')
    await shot(a, 'advanced-goto-' + width)
    await findPanel.getByRole('button', { name: '转到', exact: true }).click()
    await a.locator('aside.word-navigation header button').last().click()
    await a.locator('aside.word-navigation').waitFor({ state: 'hidden' })

    // I12: Insert picture, switch to fixed-on-page anchor, insert paragraphs above & verify pinned Y coordinate
    await a.locator('.ProseMirror p', { hasText: '图片占位段' }).click()
    await a.keyboard.press('End')
    await a.locator('.document input[accept="image/png,image/jpeg"]').setInputFiles(pngPath)
    await a.locator('.ProseMirror img').first().waitFor()
    await waitSaved()
    await a.locator('.ProseMirror img').first().click()
    await openTab('图片')
    await a.getByRole('button', { name: '160px', exact: true }).click()
    await a.getByRole('button', { name: '随文字移动' }).click()
    await v.locator('.ProseMirror img.pic-fixed-page').waitFor()
    await waitSaved()
    const imgTopBefore = await a.locator('.ProseMirror img.pic-fixed-page').evaluate((el) => {
      const pr = document.querySelector('.paper').getBoundingClientRect()
      return Math.round(el.getBoundingClientRect().top - pr.top)
    })
    await a.locator('.ProseMirror p').first().click()
    await a.keyboard.press('Home')
    for (let k = 0; k < 4; k++) {
      await a.keyboard.type('前插新段落测试图片页面固定坐标')
      await a.keyboard.press('Enter')
    }
    await waitSaved()
    const imgTopAfter = await a.locator('.ProseMirror img.pic-fixed-page').evaluate((el) => {
      const pr = document.querySelector('.paper').getBoundingClientRect()
      return Math.round(el.getBoundingClientRect().top - pr.top)
    })
    assert.ok(
      Math.abs(imgTopAfter - imgTopBefore) <= 4,
      `expected pinned image top ${imgTopBefore}, got ${imgTopAfter}`,
    )

    // T15 & T16: Insert a 12-row x 2-col table below the pinned image, set Repeat Header Row on row 1, tall row height so it splits across pages,
    // verify .repeated-table-header appears on page 2 without duplicating document text, and test AutoFit modes
    await a.locator('.ProseMirror p').last().click()
    await a.keyboard.press('End')
    for (let k = 0; k < 4; k++) await a.keyboard.press('Enter')
    await openTab('插入')
    await a.getByRole('button', { name: '表格', exact: true }).click()
    await a.locator('.table-grid-picker').getByRole('button', { name: '选择行和列' }).click()
    const tblDlg = a.locator('.table-custom')
    await tblDlg.getByLabel('列数 (1–16)').fill('2')
    await tblDlg.getByLabel('行数 (1–20)').fill('12')
    await tblDlg.getByRole('button', { name: '插入', exact: true }).click()
    await waitSaved()

    await a.locator('.table-row').first().locator('.table-cell').first().click()
    await a.keyboard.type('表头列甲')
    await a.keyboard.press('Tab')
    await a.keyboard.type('表头说明SuperLongWordTest12345')
    await waitSaved()

    await openTab('表格')
    await a.getByRole('button', { name: '重复标题行' }).click()
    await v.locator('.table-row[data-tblheader="1"]').waitFor()
    await waitSaved()

    // Test T15 AutoFit Content -> Fixed
    await a.getByRole('button', { name: '自动调整' }).click()
    await a.locator('.pop').getByRole('button', { name: '根据内容自动调整表格' }).click()
    await v.locator('.table-row[data-tblfit="content"]').waitFor()
    await waitSaved()

    await a.getByRole('button', { name: '自动调整' }).click()
    await a.locator('.pop').getByRole('button', { name: '固定列宽' }).click()
    await v.locator('.table-row[data-tblfit="fixed"]').waitFor()
    await waitSaved()

    // Increase row heights on several rows so the 12-row table crosses onto page 2
    for (let r = 1; r <= 7; r++) {
      await a.locator('.table-row').nth(r).locator('.table-cell').first().click()
      await a.getByLabel('表格行高（厘米）').fill('3.5')
      await a.getByLabel('表格行高（厘米）').press('Enter')
    }
    await waitSaved()
    await v.locator('.repeated-table-header').first().waitFor()
    // Ensure repeated header text is NOT duplicated in editable text content of table cells
    const headerMatches = await v.evaluate(() => {
      const realCells = [...document.querySelectorAll('.ProseMirror > .table-row .table-cell')]
      return realCells.filter((el) => el.textContent.includes('表头列甲')).length
    })
    assert.equal(headerMatches, 1)
    await shot(a, 'advanced-table-header-' + width)

    if (width === 1440) {
      await openTab('文件')
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/advanced-edit.docx')
      execFileSync(python, [
        '-c',
        String.raw`from pathlib import Path
from zipfile import ZipFile
from office.docx_io import read_docx
raw = Path('output/playwright/advanced-edit.docx').read_bytes()
with ZipFile('output/playwright/advanced-edit.docx') as zf:
    dxml = zf.read('word/document.xml').decode()
assert 'w:tblLayout w:type="fixed"' in dxml
assert '<w:tblHeader' in dxml
assert 'relativeFrom="page"' in dxml
m, w = read_docx(raw)
assert not w, f'unexpected warnings: {w}'
assert any(b.get('tblFit') == 'fixed' for b in m['blocks'])
assert any(b.get('tblHeader') == '1' for b in m['blocks'])
assert any(r.get('imgAnchor') == 'page' for b in m['blocks'] for r in b['runs'])`,
      ])
    }

    await a.reload()
    await a.locator('.table-row[data-tblfit="fixed"][data-tblheader="1"]').first().waitFor()
    await a.locator('.repeated-table-header').first().waitFor()
    await a.locator('.ProseMirror img.pic-fixed-page').waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS advanced-edit', width)
    await a.close()
  }
  await v.close()
}
