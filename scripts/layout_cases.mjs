import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkLayoutCases(open, shot, python) {
  const v = await open('docx', 'view')
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (name) => a.getByText(name, { exact: true }).filter({ visible: true }).first()
    const waitSaved = () => a.getByText('已保存', { exact: true }).waitFor()

    // Seed two clean paragraphs
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('第一段：用于验证厘米页边距、自定义纸张、非等宽分栏与高级段落设置。')
    await a.keyboard.press('Enter')
    await a.keyboard.type('第二段：用于验证分栏符、悬挂缩进、固定值行距和制表位往返。')
    await waitSaved()

    // L01 / L02 / L03: PageSetupDialog in cm + Legal/Custom paper + left-biased columns with gap & rule
    if (!(await tab('布局').isVisible())) await a.getByTitle('更多选项卡').click()
    await tab('布局').click()
    await a.getByRole('button', { name: '页面设置' }).click()
    const setupDlg = a.getByRole('dialog', { name: '页面设置' })
    await setupDlg.waitFor()
    await setupDlg.getByLabel('纸张大小').selectOption('Legal')
    await setupDlg.getByLabel('纸张大小').selectOption('custom')
    await setupDlg.getByLabel('自定义宽度').fill('19')
    await setupDlg.getByLabel('自定义高度').fill('27')
    await setupDlg.getByLabel('弹窗分栏').selectOption('left')
    await setupDlg.getByLabel('栏间距').fill('1.1')
    await setupDlg.getByLabel('栏间分隔线').check()
    await setupDlg.getByLabel('上边距').fill('2.0')
    await setupDlg.getByLabel('下边距').fill('2.0')
    await setupDlg.getByLabel('左边距').fill('2.2')
    await setupDlg.getByLabel('右边距').fill('2.2')
    await shot(a, 'layout-setup-' + width)
    await setupDlg.getByRole('button', { name: '确定', exact: true }).click()
    await waitSaved()
    await v.waitForFunction(() => {
      const wr = document.querySelector('.writing')
      const area = document.querySelector('.paper-area')
      return (
        wr?.classList.contains('cols-left') &&
        wr?.classList.contains('col-rule') &&
        area?.style.width === '718px'
      )
    })

    // L04: Insert column break on second paragraph & verify editing mark
    await a.locator('.ProseMirror p').nth(1).click()
    await a.keyboard.press('Home')
    await a.getByRole('button', { name: '分隔符' }).click()
    await a.locator('.pop').getByText('插入分栏符', { exact: true }).click()
    await v.locator('.ProseMirror p.col-break').waitFor()
    await waitSaved()

    // L06: Quick right indent from Layout tab
    await a.locator('.ProseMirror p').first().click()
    await a.getByLabel('右缩进').selectOption('24')
    await v.locator('.ProseMirror p[data-p-rightindent="24"]').first().waitFor()
    await waitSaved()

    // H08: ParagraphDialog (right indent, hanging indent, exact 24pt line spacing, contextual spacing)
    await a.getByRole('button', { name: '段落选项' }).click()
    const paraDlg = a.getByRole('dialog', { name: '段落' })
    await paraDlg.waitFor()
    await paraDlg.getByLabel('行距规则').selectOption('exact')
    await paraDlg.getByLabel('行距设置值').fill('24')
    await paraDlg.getByLabel('行距设置值').dispatchEvent('change')
    await paraDlg.getByLabel('特殊缩进').selectOption('hanging')
    await paraDlg.getByLabel('右侧缩进').fill('21')
    await paraDlg.getByLabel('右侧缩进').dispatchEvent('change')
    await paraDlg.getByLabel('相同样式的段落间不添加间距').check()
    await shot(a, 'layout-para-' + width)
    await paraDlg.getByRole('button', { name: '确定', exact: true }).click()
    await waitSaved()
    await v.waitForFunction(() => {
      const p = document.querySelector('.ProseMirror p')
      return (
        p?.getAttribute('data-p-linerule') === 'exact' &&
        p?.getAttribute('data-p-line') === '24' &&
        p?.getAttribute('data-p-contextual') === '1' &&
        Number(p?.getAttribute('data-p-first') || '0') < 0 &&
        Number(p?.getAttribute('data-p-rightindent') || '0') === 28
      )
    })

    // H10: TabsDialog (from Layout tab -> add two tab stops + default tab stop)
    await a.getByRole('button', { name: '制表位', exact: true }).click()
    const tabsDlg = a.getByRole('dialog', { name: '制表位' })
    await tabsDlg.waitFor()
    await tabsDlg.getByLabel('制表位位置').fill('3.0')
    await tabsDlg.getByLabel('制表位对齐').selectOption('right')
    await tabsDlg.getByLabel('制表位前导符').selectOption('dot')
    await tabsDlg.getByRole('button', { name: '设置', exact: true }).click()
    await tabsDlg.getByLabel('制表位位置').fill('6.5')
    await tabsDlg.getByLabel('制表位对齐').selectOption('center')
    await tabsDlg.getByLabel('制表位前导符').selectOption('none')
    await tabsDlg.getByRole('button', { name: '设置', exact: true }).click()
    await tabsDlg.getByLabel('默认制表位').fill('1.5')
    await shot(a, 'layout-tabs-' + width)
    await tabsDlg.getByRole('button', { name: '确定', exact: true }).click()
    await waitSaved()
    await v.waitForFunction(() => {
      const tabs = document.querySelector('.ProseMirror p')?.getAttribute('data-p-tabs') || ''
      return tabs.includes(':right:dot') && tabs.includes(':center:none')
    })

    // Export DOCX on desktop and verify native OOXML roundtrip
    if (width === 1440) {
      await tab('文件').click()
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      const file = await dl
      await file.saveAs('output/playwright/layout-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`from pathlib import Path
from zipfile import ZipFile
from office.docx_io import read_docx
raw = Path('output/playwright/layout-edited.docx').read_bytes()
with ZipFile('output/playwright/layout-edited.docx') as zf:
    dxml = zf.read('word/document.xml').decode()
    sxml = zf.read('word/settings.xml').decode()
assert 'w:sep="1"' in dxml and 'w:equalWidth="0"' in dxml, 'missing unequal cols or sep'
assert 'w:type="column"' in dxml, 'missing column break'
assert 'w:lineRule="exact"' in dxml, 'missing exact lineRule'
assert 'w:contextualSpacing' in dxml, 'missing contextualSpacing'
assert 'w:leader="dot"' in dxml, 'missing tab stop leader'
assert 'w:defaultTabStop' in sxml, 'missing defaultTabStop'
m, w = read_docx(raw)
assert not w, f'unexpected warnings: {w}'
assert m['page'].get('cols') == 'left'
assert m['page'].get('colRule') == '1'
assert m['blocks'][0].get('lineRule') == 'exact'
assert m['blocks'][0].get('contextual') == '1'
assert ':right:dot' in m['blocks'][0].get('tabs', '')
assert any(b.get('colBreak') == '1' for b in m['blocks'])`,
      ])
    }

    // Reload persistence & zero horizontal overflow
    await a.reload()
    await a.locator('.writing.cols-left.col-rule').waitFor()
    await a.locator('.ProseMirror p.col-break').waitFor()
    await a.locator('.ProseMirror p[data-p-linerule="exact"]').waitFor()
    await a.locator('.ProseMirror p[data-p-tabs]').waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS layout', width)
    await a.close()
  }
  await v.close()
}
