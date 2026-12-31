import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkEquationCases(open, shot, python) {
  const v = await open('docx', 'view')
  const b = await open('docx', 'edit')
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (name) => a.getByText(name, { exact: true }).filter({ visible: true }).first()
    const waitSaved = () => a.getByText('已保存', { exact: true }).waitFor()

    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.insertText('公式专项验收：')
    await waitSaved()

    await tab('插入').click()
    await a.getByRole('button', { name: '公式', exact: true }).click()
    const pane = a.getByRole('dialog', { name: '公式工具' })
    await pane.waitFor()

    // E01-E05: All 10 official categories + matrices + common equations
    for (const cat of [
      '上下标',
      '分数',
      '括号',
      '根式',
      '突出',
      '大型运算符',
      '函数',
      '积分',
      '极限和对数',
      '运算符',
      '矩阵',
      '常用公式',
    ]) {
      await pane.locator('.insert-library section strong', { hasText: cat }).first().waitFor()
    }

    // E06: Visual slot placeholders, Tab/Shift+Tab jump, nested insertion, local undo/redo
    const input = pane.getByLabel('公式输入')
    await pane.getByTitle('\\frac{a}{b}', { exact: true }).click()
    await pane.locator('.math-preview .slot-box').first().waitFor()
    await shot(a, 'equation-slots-' + width)
    await input.type('x+1')
    await a.keyboard.press('Tab')
    await pane.getByTitle('\\sqrt{x}', { exact: true }).click()
    await input.type('y')
    assert.equal(await input.inputValue(), '\\frac{x+1}{\\sqrt{y}}')

    // Local undo & redo inside equation panel
    await pane.getByTitle('撤销公式编辑 (Ctrl+Z)').click()
    assert.notEqual(await input.inputValue(), '\\frac{x+1}{\\sqrt{y}}')
    await pane.getByTitle('重做公式编辑 (Ctrl+Y)').click()
    assert.equal(await input.inputValue(), '\\frac{x+1}{\\sqrt{y}}')

    // Separate recent structures & recent symbols
    await pane.getByRole('button', { name: '符号', exact: true }).click()
    await pane.locator('.insert-library button[title="π"]').click()
    await pane.getByRole('button', { name: '最近', exact: true }).click()
    await pane.getByText('最近使用的结构', { exact: true }).waitFor()
    await pane.getByText('最近使用的符号', { exact: true }).waitFor()
    await shot(a, 'equation-recent-' + width)
    await pane.getByRole('button', { name: '结构', exact: true }).click()

    // Insert rich formula covering limits, delimiters, accents, contour integral, prescript
    const complexFormula = '\\limlow{lim}{x→∞}\\paren{\\frac{\\vec{a}}{\\sqrt{x}}}+\\oint{C}{}{F}+\\prescript{1}{2}{X}'
    await input.fill(complexFormula)
    await pane.locator('.math-preview munder').waitFor()
    await pane.locator('.math-preview mmultiscripts').waitFor()
    await pane.getByRole('button', { name: '在页面上插入' }).click()
    await v.locator('.ProseMirror math mmultiscripts').waitFor()
    await waitSaved()

    // Selection backfill & in-place update without duplicating
    await a.locator('.ProseMirror .office-equation').first().dblclick()
    await pane.waitFor()
    assert.equal(await input.inputValue(), complexFormula)
    const updatedFormula = '\\limlow{lim}{n→∞}\\paren{\\frac{\\vec{a}}{\\sqrt{n}}}+\\oint{C}{}{F}+\\prescript{1}{2}{X}'
    await input.fill(updatedFormula)
    await pane.getByRole('button', { name: '更新所选内容' }).click()
    await v.waitForFunction(() => document.querySelectorAll('.ProseMirror .office-equation').length === 1)
    await waitSaved()

    // Stale-selection guard when remote teammate edits while equation panel is open
    await a.locator('.ProseMirror .office-equation').first().dblclick()
    await pane.waitFor()
    await b.locator('.ProseMirror').click()
    await b.keyboard.press('Control+End')
    await b.keyboard.insertText('同事补充')
    await pane.getByRole('alert').filter({ hasText: '正文或选区已改变' }).waitFor()
    assert(await pane.getByRole('button', { name: '更新所选内容' }).isDisabled())
    await pane.getByTitle('关闭工具').click()

    if (width === 1440) {
      await tab('文件').click()
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/equation-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`from zipfile import ZipFile
from pathlib import Path
from office.docx_io import read_docx
raw = Path("output/playwright/equation-edited.docx").read_bytes()
xml = ZipFile(Path("output/playwright/equation-edited.docx")).read("word/document.xml").decode()
for tag in ("m:oMath", "m:limLow", "m:d", "m:acc", "m:nary", "m:sPre"):
    assert "<" + tag in xml, tag
m, _ = read_docx(raw)
math_runs = [r["math"] for blk in m["blocks"] for r in blk["runs"] if "math" in r]
assert len(math_runs) == 1 and "limLow" in math_runs[0] and "sPre" in math_runs[0]`,
      ])
    }

    await a.reload()
    await waitSaved()
    await a.locator('.ProseMirror math mmultiscripts').waitFor()
    assert(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth))
    await a.close()
    console.log('PASS equation-cases', width)
  }
  await b.close()
  await v.close()
}
