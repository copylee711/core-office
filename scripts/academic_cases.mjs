import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkAcademicCases(open, shot, python) {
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

    // Seed headings + body paragraph
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('# 研究背景')
    await a.keyboard.press('Enter')
    await a.keyboard.type('## 问题提出')
    await a.keyboard.press('Enter')
    await a.keyboard.type('自定义样式测试段与域测试段：')
    await waitSaved()

    // H24: Multilevel list bound to headings (第1章 / 1.1) -> verify canvas & outline nav sync
    await openTab('开始')
    const multiBtn = a.getByTitle('多级列表').filter({ visible: true }).first()
    if (await multiBtn.isVisible()) {
      await multiBtn.click()
    } else {
      await a.getByTitle('更多工具').click()
      await a.locator('.pop').getByRole('button', { name: '多级列表与标题绑定…' }).click()
    }
    await a.locator('.pop').getByRole('button', { name: '第1章 / 1.1 / 1.1.1（标题 1–6）' }).click()
    await waitSaved()
    await v.locator('.heading-auto-num', { hasText: '第1章' }).waitFor()
    await v.locator('.heading-auto-num', { hasText: '1.1' }).waitFor()

    // H26: Create, name, apply, and redefine a custom style -> verify live paragraph update & sync
    await openTab('引用')
    await a.getByRole('button', { name: '管理样式' }).click()
    const paperDlg = a.locator('.paper-dialog')
    await paperDlg.waitFor()
    await paperDlg.getByRole('button', { name: '新建样式', exact: true }).click()
    const csName = '重点摘要' + width
    await paperDlg.getByLabel('自定义样式名称').fill(csName)
    await paperDlg.getByLabel('字号（磅）').fill('14')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await openTab('开始')
    await a.locator('.ProseMirror p', { hasText: '自定义样式测试段' }).click()
    const styleBtn = a.getByTitle('更多样式').filter({ visible: true }).first()
    if (await styleBtn.isVisible()) await styleBtn.click()
    else await a.getByTitle('样式', { exact: true }).filter({ visible: true }).first().click()
    await a.locator('.pop-styles').getByRole('button', { name: new RegExp(csName) }).click()
    await waitSaved()
    await v.locator('.ProseMirror p[data-p-style^="cs_"]').waitFor()

    // C07 / C08: Insert field (NUMWORDS), toggle field codes (Alt+F9), lock field, verify update skips locked,
    // insert second field (TITLE) and unlink it -> becomes plain text
    await openTab('引用')
    await a.locator('.ProseMirror p', { hasText: '自定义样式测试段' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '插入域' }).click()
    await paperDlg.getByLabel('域代码类型').selectOption('NUMWORDS')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    // Toggle field code display -> shows { NUMWORDS }
    await a.getByRole('button', { name: '域代码', exact: true }).click()
    await a.locator('.paper-field.field-code-mode', { hasText: '{ NUMWORDS }' }).waitFor()
    await shot(a, 'academic-fields-codes-' + width)
    await a.getByRole('button', { name: '域代码', exact: true }).click()

    // Lock NUMWORDS field, add more words, click 更新域 -> locked value must NOT change
    const lockedBefore = await a.locator('.paper-field.paper-field').first().textContent()
    await a.locator('.paper-field.paper-field').first().click()
    await paperDlg.waitFor()
    await paperDlg.getByLabel(/锁定域/).check()
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    await a.locator('.ProseMirror p', { hasText: '自定义样式测试段' }).click()
    await a.keyboard.press('End')
    await a.keyboard.type(' 追加十个测试字符验证锁定 ')
    await a.getByRole('button', { name: '更新域', exact: true }).click()
    await waitSaved()
    assert.equal(await a.locator('.paper-field.paper-field.field-locked').textContent(), lockedBefore)

    // Insert TITLE field and unlink it -> converts to plain text "Untitled"
    await a.getByRole('button', { name: '插入域' }).click()
    await paperDlg.getByLabel('域代码类型').selectOption('TITLE')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    await a.locator('.paper-field.paper-field', { hasText: 'Untitled' }).click()
    await paperDlg.waitFor()
    await paperDlg.getByRole('button', { name: '解除域链接（转为纯文本）' }).click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    assert.equal(await v.locator('.paper-field.paper-field', { hasText: 'Untitled' }).count(), 0)
    assert.ok((await v.locator('.ProseMirror').textContent()).includes('Untitled'))

    // C13: Insert footnote & endnote, open 注释选项, change numbering format + swap fn<->en (each converted once!)
    await a.locator('.ProseMirror p', { hasText: '研究背景' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '插入脚注' }).click()
    await paperDlg.getByLabel('脚注内容').fill('原脚注内容')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.locator('.ProseMirror p', { hasText: '问题提出' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '插入尾注' }).click()
    await paperDlg.getByLabel('尾注内容').fill('原尾注内容')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.getByRole('button', { name: '注释选项' }).click()
    await paperDlg.getByLabel('脚注编号格式').selectOption('upperRoman')
    await paperDlg.getByLabel('脚注起始值').fill('2')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    assert.deepEqual(await v.locator('.paper-note').allTextContents(), ['II'])

    // Atomic swap: old footnote becomes endnote, old endnote becomes footnote
    await a.getByRole('button', { name: '注释选项' }).click()
    await paperDlg.getByRole('button', { name: '脚注尾注互换' }).click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    await v.locator('.paper-note-box', { hasText: '原尾注内容' }).waitFor()
    await v.locator('.paper-endnote-box', { hasText: '原脚注内容' }).waitFor()

    // C15: Citation style switch (author-year <-> numeric [1]) & bibliography update
    await a.getByLabel('功能区引文样式').selectOption('author-year')
    await waitSaved()
    await a.locator('.ProseMirror p', { hasText: '自定义样式测试段' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '引文', exact: true }).click()
    const citePane = a.getByRole('dialog', { name: '引文管理' })
    await citePane.getByLabel('作者').fill('王五')
    await citePane.getByLabel('标题').fill('智能办公架构')
    await citePane.getByLabel('年份').fill('2026')
    await citePane.getByRole('button', { name: '在页面上插入' }).click()
    await v.locator('.office-cite', { hasText: '（王五，2026）' }).waitFor()
    await waitSaved()

    // Switch to numeric [1] style -> in-text citation updates immediately + bibliography generates [1]
    await a.getByLabel('功能区引文样式').selectOption('numeric')
    await waitSaved()
    await v.locator('.office-cite', { hasText: '[1]' }).waitFor()
    await a.getByRole('button', { name: '引文', exact: true }).click()
    await citePane.getByRole('button', { name: '在文末生成参考文献' }).click()
    await v.locator('.ProseMirror').getByText('[1] 王五. 智能办公架构. 2026.').waitFor()
    await shot(a, 'academic-styles-cites-' + width)

    if (width === 1440) {
      await openTab('文件')
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/academic-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`import json
from pathlib import Path
from zipfile import ZipFile
from office.docx_io import read_docx
raw = Path('output/playwright/academic-edited.docx').read_bytes()
with ZipFile('output/playwright/academic-edited.docx') as zf:
    dxml = zf.read('word/document.xml').decode()
    stxml = zf.read('word/styles.xml').decode()
    sxml = zf.read('word/settings.xml').decode()
assert 'w:fldLock="true"' in dxml and '重点摘要1440' in stxml and 'coHeadingNum' in sxml
m, w = read_docx(raw)
assert m['page']['headingNum'] == 'chapter' and m['page']['citeStyle'] == 'numeric'
assert m['page']['fnFmt'] == 'upperRoman' and m['page']['fnStart'] == '2'
cs = json.loads(m['page']['customStyles'])
assert any(x['name'] == '重点摘要1440' for x in cs)`,
      ])
    }

    await a.reload()
    await a.locator('.heading-auto-num', { hasText: '第1章' }).waitFor()
    await a.locator('.office-cite', { hasText: '[1]' }).waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS academic', width)
    await a.close()
  }
  await v.close()
}
