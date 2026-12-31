import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkTableCases(open, shot, python) {
  execFileSync(python, [
    '-c',
    String.raw`from office.word import PAGE
from office.docx_io import write_docx
from pathlib import Path
rows = [
    ["项目", "数值", "状态"],
    ["传感器", "100", "正常"],
    ["雷达", "200", "待检"],
    ["电池", "300", "备选"],
]
blocks = [{"runs": [{"t": "表格批次验收样本"}]}]
for r in rows:
    for i, txt in enumerate(r, 1):
        blocks.append({"cell": f"{i}/3", "runs": [{"t": txt}]})
Path("output/playwright/table-sample.docx").write_bytes(write_docx({"page": PAGE.copy(), "blocks": blocks}))`,
  ])

  const v = await open('docx', 'view')
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (name) => a.getByText(name, { exact: true }).filter({ visible: true }).first()
    const body = a.locator('.ProseMirror')
    const waitSaved = () => a.getByText('已保存', { exact: true }).waitFor()

    await tab('文件').click()
    await a.locator('input[accept=".docx"]').setInputFiles('output/playwright/table-sample.docx')
    await tab('确认导入').click()
    await v.locator('.ProseMirror .table-row').nth(3).waitFor()
    await tab('开始').click()

    // Focus cell (0, 1) -> contextual 表格 tab opens automatically
    await body.locator('.table-row').first().locator('.table-cell p').nth(1).click()
    await a.getByRole('button', { name: '选择', exact: true }).waitFor()

    // T03: Select whole column and apply alignment across every cell in column 2
    await a.getByRole('button', { name: '选择', exact: true }).click()
    await a.locator('.pop').getByRole('button', { name: '列', exact: true }).click()
    assert.equal(await body.locator('.table-cell.cell-selected').count(), 4)
    await shot(a, 'table-col-select-' + width)
    await a.getByTitle('单元格居中', { exact: true }).click()
    await v.waitForFunction(() => {
      const rows = [...document.querySelectorAll('.ProseMirror .table-row')]
      return rows.length === 4 && rows.every((r) => r.querySelectorAll('p')[1]?.style.textAlign === 'center')
    })
    await waitSaved()

    // T04: Delete Cell dialog (cancel, shiftLeft + undo, shiftUp + undo)
    await body.locator('.table-row').nth(1).locator('.table-cell p').first().click()
    await a.getByRole('button', { name: '删除单元格', exact: true }).click()
    const delDlg = a.getByRole('dialog', { name: '删除单元格' })
    await delDlg.waitFor()
    const delBox = await delDlg.boundingBox()
    assert(delBox && delBox.x >= 0 && delBox.x + delBox.width <= width + 1)
    assert(await delDlg.getByLabel('右侧单元格左移').isChecked())
    await shot(a, 'table-delete-cell-' + width)
    await delDlg.getByRole('button', { name: '取消', exact: true }).click()
    await delDlg.waitFor({ state: 'hidden' })
    assert.equal(await v.locator('.table-row').nth(1).locator('.table-cell').first().textContent(), '传感器')

    // Shift left + undo
    await a.getByRole('button', { name: '删除单元格', exact: true }).click()
    await delDlg.waitFor()
    await delDlg.getByRole('button', { name: '确定', exact: true }).click()
    await v.waitForFunction(() => {
      const cells = [...document.querySelectorAll('.ProseMirror .table-row')[1].querySelectorAll('.table-cell')]
      return cells.map((c) => c.textContent.trim()).join('|') === '100|正常|'
    })
    await waitSaved()
    await a.getByTitle('撤销', { exact: true }).click()
    await v.waitForFunction(() => {
      const cells = [...document.querySelectorAll('.ProseMirror .table-row')[1].querySelectorAll('.table-cell')]
      return cells.map((c) => c.textContent.trim()).join('|') === '传感器|100|正常'
    })
    await waitSaved()

    // Shift up + undo
    await body.locator('.table-row').nth(1).locator('.table-cell p').first().click()
    await a.getByRole('button', { name: '删除单元格', exact: true }).click()
    await delDlg.waitFor()
    await delDlg.getByLabel('下方单元格上移').check()
    await delDlg.getByRole('button', { name: '确定', exact: true }).click()
    await v.waitForFunction(() => {
      const rows = [...document.querySelectorAll('.ProseMirror .table-row')]
      return [1, 2, 3].map((r) => rows[r].querySelector('.table-cell').textContent.trim()).join('|') === '雷达|电池|'
    })
    await waitSaved()
    await a.getByTitle('撤销', { exact: true }).click()
    await v.waitForFunction(() => {
      const rows = [...document.querySelectorAll('.ProseMirror .table-row')]
      return [1, 2, 3].map((r) => rows[r].querySelector('.table-cell').textContent.trim()).join('|') === '传感器|雷达|电池'
    })
    await waitSaved()

    // T06 / T07 / T21: Normal cell default 2x1 -> vertical merge -> Tab skips covered cell -> split 2x2 default -> 1x2
    await body.locator('.table-row').nth(1).locator('.table-cell p').first().click()
    await a.getByRole('button', { name: '拆分单元格', exact: true }).click()
    const splitDlg = a.getByRole('dialog', { name: '拆分单元格' })
    await splitDlg.waitFor()
    assert.equal(await splitDlg.getByLabel('列数').inputValue(), '2')
    assert.equal(await splitDlg.getByLabel('行数').inputValue(), '1')
    await splitDlg.getByRole('button', { name: '取消', exact: true }).click()

    await a.getByRole('button', { name: '向下合并', exact: true }).click()
    await v.locator('.table-cell.vmerge-restart').waitFor()
    await v.locator('.table-cell.vmerge-continue').waitFor()
    await waitSaved()

    // Verify Tab from merged cell skips covered row-2 col-0 and lands on row-1 col-1 ("100")
    await body.locator('.table-row').nth(1).locator('.table-cell p').first().click()
    await a.keyboard.press('Tab')
    await a.keyboard.press('End')
    await a.keyboard.insertText('+')
    await v.locator('.table-row').nth(1).locator('.table-cell').nth(1).getByText('100+', { exact: true }).waitFor()
    await a.getByTitle('撤销', { exact: true }).click()
    await v.locator('.table-row').nth(1).locator('.table-cell').nth(1).getByText('100', { exact: true }).waitFor()
    await waitSaved()

    await body.locator('.table-row').nth(1).locator('.table-cell p').first().click()
    await a.getByRole('button', { name: '拆分单元格', exact: true }).click()
    await splitDlg.waitFor()
    assert.equal(await splitDlg.getByLabel('列数').inputValue(), '2')
    assert.equal(await splitDlg.getByLabel('行数').inputValue(), '2')
    await shot(a, 'table-split-' + width)
    await splitDlg.getByLabel('列数').fill('1')
    await splitDlg.getByLabel('行数').fill('2')
    await splitDlg.getByRole('button', { name: '确定', exact: true }).click()
    await v.locator('.table-cell.vmerge-restart').waitFor({ state: 'detached' })
    const topTxt = await v.locator('.table-row').nth(1).locator('.table-cell').first().textContent()
    assert(topTxt?.includes('传感器') && topTxt?.includes('雷达'))
    assert.equal((await v.locator('.table-row').nth(2).locator('.table-cell').first().textContent())?.trim(), '')
    await waitSaved()

    // T08: Row height, Column width, DOCX export roundtrip, Distribute rows & Distribute columns
    await body.locator('.table-row').first().locator('.table-cell p').first().click()
    const rowHInput = a.getByLabel('表格行高（厘米）')
    await rowHInput.fill('1.8')
    await rowHInput.dispatchEvent('change')
    await v.locator('.table-row[data-rowh]').first().waitFor()
    const colWInput = a.getByLabel('表格列宽（厘米）')
    await colWInput.fill('8')
    await colWInput.dispatchEvent('change')
    await v.locator('.table-cell[data-colw]').first().waitFor()
    await waitSaved()
    await shot(a, 'table-size-' + width)

    if (width === 1440) {
      await tab('文件').click()
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/table-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`from zipfile import ZipFile
from pathlib import Path
from office.docx_io import read_docx
raw = Path("output/playwright/table-edited.docx").read_bytes()
xml = ZipFile(Path("output/playwright/table-edited.docx")).read("word/document.xml").decode()
assert "w:trHeight" in xml
m, _ = read_docx(raw)
assert any(b.get("rowH") for b in m["blocks"])
assert any(b.get("colW") for b in m["blocks"])`,
      ])
      await body.locator('.table-row').first().locator('.table-cell p').first().click()
    }

    await a.getByRole('button', { name: '分布行', exact: true }).click()
    await v.waitForFunction(() => {
      const rows = [...document.querySelectorAll('.ProseMirror .table-row')]
      const vals = rows.map((r) => r.getAttribute('data-rowh'))
      return vals.length === 4 && vals[0] && vals.every((x) => x === vals[0])
    })
    await a.getByRole('button', { name: '分布列', exact: true }).click()
    await v.waitForFunction(() => document.querySelectorAll('.ProseMirror .table-cell[data-colw]').length === 0)
    await waitSaved()

    await a.reload()
    await a.getByText('已保存', { exact: true }).waitFor()
    assert.equal(await a.locator('.ProseMirror .table-row[data-rowh]').count(), 4)
    assert.equal(await a.locator('.ProseMirror .table-cell[data-colw]').count(), 0)
    assert(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth))
    await a.close()
    console.log('PASS table-cases', width)
  }
  await v.close()
}
