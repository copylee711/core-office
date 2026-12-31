import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkStructureCases(open, shot, python) {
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

    // Seed a 3-page document with a numbered list
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('封面第一页正文：测试首页不同页眉与脚注尾注分离。')
    await a.keyboard.press('Control+Enter')
    await a.keyboard.type('第二页正文：测试偶数页页眉与编号列表自定义起始值。')
    await a.keyboard.press('Enter')
    await a.keyboard.type('列表第一项')
    await a.keyboard.press('Enter')
    await a.keyboard.type('列表第二项')
    await a.keyboard.press('Enter')
    await a.keyboard.type('列表重启项')
    await a.keyboard.press('Control+Enter')
    await a.keyboard.type('第三页正文：测试奇数页页眉与文末尾注汇总。')
    await waitSaved()

    // C03: Insert footnote (1) + two independent endnotes (i, ii), navigate & edit
    await openTab('引用')
    await a.locator('.ProseMirror p').first().click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '插入脚注' }).click()
    const paperDlg = a.locator('.paper-dialog')
    await paperDlg.getByLabel('脚注内容').fill('首页脚注独立编号')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.locator('.ProseMirror p').first().click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '插入尾注' }).click()
    await paperDlg.getByLabel('尾注内容').fill('第一条尾注来源')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.locator('.ProseMirror p').last().click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '插入尾注' }).click()
    await paperDlg.getByLabel('尾注内容').fill('第二条尾注补充')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await v.locator('.paper-endnote').nth(1).waitFor()
    assert.deepEqual(await v.locator('.paper-note').allTextContents(), ['1'])
    assert.deepEqual(await v.locator('.paper-endnote').allTextContents(), ['i', 'ii'])
    await v.locator('.page-endnotes-head').waitFor()
    assert.equal(await v.locator('.paper-endnote-box').count(), 2)

    // Click first endnote -> navigate to next endnote -> edit
    await a.locator('.paper-endnote').first().click()
    await paperDlg.waitFor()
    await paperDlg.getByRole('button', { name: '下一条尾注' }).click()
    await paperDlg.getByLabel('尾注内容').fill('第二条尾注修订版')
    await shot(a, 'structure-endnote-' + width)
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await v.locator('.paper-endnote-box').filter({ hasText: '第二条尾注修订版' }).waitFor()
    await waitSaved()

    // N07 / B04: Different first page + Different odd/even headers & footers
    await openTab('布局')
    await a.getByRole('button', { name: '页面设置' }).click()
    const setupDlg = a.getByRole('dialog', { name: '页面设置' })
    await setupDlg.waitFor()
    await setupDlg.getByLabel('首页不同').check()
    await setupDlg.getByLabel('奇偶页不同').check()
    await setupDlg.getByPlaceholder('例如：项目计划书').fill('奇数页页眉')
    await setupDlg.getByLabel('首页页眉').fill('封面首页页眉')
    await setupDlg.getByLabel('首页页脚').fill('首页底注')
    await setupDlg.getByLabel('偶数页页眉').fill('偶数页页眉')
    await setupDlg.getByLabel('页码位置').selectOption('bottom-center')
    await shot(a, 'structure-headers-' + width)
    await setupDlg.getByRole('button', { name: '确定', exact: true }).click()
    await setupDlg.waitFor({ state: 'detached' })
    await waitSaved()

    await v.waitForFunction(() => {
      const furn = [...document.querySelectorAll('.page-furniture')]
      if (furn.length < 3) return false
      const h1 = furn[0].querySelector('.page-header-strip')?.textContent || ''
      const f1Num = furn[0].querySelector('.page-folio')
      const h2 = furn[1].querySelector('.page-header-strip')?.textContent || ''
      const f2Num = furn[1].querySelector('.page-folio')?.textContent || ''
      const h3 = furn[2].querySelector('.page-header-strip')?.textContent || ''
      const f3Num = furn[2].querySelector('.page-folio')?.textContent || ''
      return (
        h1.includes('封面首页页眉') &&
        !f1Num &&
        h2.includes('偶数页页眉') &&
        f2Num.trim() === '2' &&
        h3.includes('奇数页页眉') &&
        f3Num.trim() === '3'
      )
    })

    // H06 / H22 / H23: Numbered list custom start (5) + restart at 1
    await openTab('开始')
    const setNumMenu = async () => {
      const btn = a.getByTitle('编号', { exact: true }).filter({ visible: true }).first()
      if (!(await btn.isVisible())) {
        await a.getByTitle('更多工具').click()
        await a.locator('.pop').getByRole('button', { name: '编号与起始值…' }).click()
      } else {
        await btn.click()
      }
    }
    // Apply numbering to the 3 list items
    for (const label of ['列表第一项', '列表第二项', '列表重启项']) {
      await a.locator('.ProseMirror p', { hasText: label }).click()
      await setNumMenu()
      await a.locator('.pop').getByText('数字', { exact: true }).click()
      await waitSaved()
    }
    // Set custom start value = 5 on first list item
    await a.locator('.ProseMirror p', { hasText: '列表第一项' }).click()
    await setNumMenu()
    await a.locator('.pop').getByLabel('编号起始值').fill('5')
    await a.locator('.pop').getByRole('button', { name: '设置编号值', exact: true }).click()
    await v.locator('.ProseMirror p[data-p-liststart="5"]').waitFor()
    await waitSaved()

    // Restart at 1 on third list item
    await a.locator('.ProseMirror p', { hasText: '列表重启项' }).click()
    await setNumMenu()
    await shot(a, 'structure-numbering-' + width)
    await a.locator('.pop').getByRole('button', { name: '重新开始于 1', exact: true }).click()
    await v.locator('.ProseMirror p[data-p-liststart="1"]').waitFor()
    await waitSaved()

    // Export DOCX on desktop & verify native OOXML roundtrip
    if (width === 1440) {
      await openTab('文件')
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/structure-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`from pathlib import Path
from zipfile import ZipFile
from office.docx_io import read_docx
raw = Path('output/playwright/structure-edited.docx').read_bytes()
with ZipFile('output/playwright/structure-edited.docx') as zf:
    names = set(zf.namelist())
    assert 'word/footnotes.xml' in names and 'word/endnotes.xml' in names
    dxml = zf.read('word/document.xml').decode()
    exml = zf.read('word/endnotes.xml').decode()
    nxml = zf.read('word/numbering.xml').decode()
    sxml = zf.read('word/settings.xml').decode()
assert 'w:endnoteReference' in dxml and '第二条尾注修订版' in exml
assert 'w:titlePg' in dxml and 'w:evenAndOddHeaders' in sxml
assert 'w:startOverride w:val="5"' in nxml
m, w = read_docx(raw)
assert not w, f'unexpected warnings: {w}'
assert m['page'].get('diffFirst') == '1' and m['page'].get('headerFirst') == '封面首页页眉'
assert m['page'].get('diffOddEven') == '1' and m['page'].get('headerEven') == '偶数页页眉'
assert any(b.get('listStart') == '5' for b in m['blocks'])
assert any(b.get('listStart') == '1' for b in m['blocks'])`,
      ])
    }

    // Reload persistence & zero horizontal overflow
    await a.reload()
    await a.locator('.paper-endnote').nth(1).waitFor()
    await a.locator('.ProseMirror p[data-p-liststart="5"]').waitFor()
    await a.locator('.ProseMirror p[data-p-liststart="1"]').waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS structure', width)
    await a.close()
  }
  await v.close()
}
