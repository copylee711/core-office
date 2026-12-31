import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { resolve } from 'node:path'

export async function checkExcelCases(open, shot, python) {
  const viewer = await open('xlsx', 'view', 1440)
  for (const width of [1440, 390]) {
    const p = await open('xlsx', 'owner', width)
    await p.setViewportSize({ width, height: width === 390 ? 844 : 900 })

    // Verify no horizontal viewport overflow
    const overflow = await p.evaluate(() => document.documentElement.scrollWidth - window.innerWidth)
    assert.ok(overflow <= 2, `Excel ${width}px overflow: ${overflow}`)

    if (width === 1440) {
      // Populate multi-row, multi-column data + formula
      const setCell = async (ref, val) => {
        await p.locator('#' + ref).click()
        await p.locator('.formula input').last().fill(val)
        await p.keyboard.press('Enter')
      }
      await setCell('A1', '项目')
      await setCell('B1', '预算')
      await setCell('C1', '备注')
      await setCell('A2', '设备')
      await setCell('B2', '120')
      await setCell('A3', '耗材')
      await setCell('B3', '80')
      await setCell('A4', '合计')
      await setCell('B4', '=SUM(B2:B3)')
      await p.locator('#B4').getByText('200').waitFor()
      await viewer.locator('#B4').getByText('200').waitFor()

      // Add Sheet2 with cross-sheet reference
      await p.getByTitle('新建工作表', { exact: true }).click()
      await p.locator('.sheet-tab', { hasText: 'Sheet2' }).waitFor()
      await setCell('A1', '跨表总计')
      await setCell('B1', '=Sheet1!B4')
      await p.locator('#B1').getByText('200').waitFor()
      await p.getByText('已保存', { exact: true }).waitFor()

      // Switch back to Sheet1 and test X01 Freeze Panes on C4 -> freeze 3 rows, 2 cols
      await p.locator('.sheet-tab', { hasText: 'Sheet1' }).click()
      await p.locator('#C4').click()
      await p.getByText('布局', { exact: true }).click()
      await p.getByRole('button', { name: /冻结窗格/ }).click()
      await p.locator('.pop').getByText('按当前选区冻结窗格').click()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '3' && s?.getAttribute('data-freeze-cols') === '2'
      })
      await viewer.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '3' && s?.getAttribute('data-freeze-cols') === '2'
      })
      assert.ok((await p.locator('.frozen-row').count()) > 0, 'frozen rows rendered')
      assert.ok((await p.locator('.frozen-col').count()) > 0, 'frozen cols rendered')
      await shot(p, 'excel-freeze-1440')

      // Switch to Sheet2: independent freeze state (0,0)
      await p.locator('.sheet-tab', { hasText: 'Sheet2' }).click()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '0' && s?.getAttribute('data-freeze-cols') === '0'
      })
      // Switch back to Sheet1: still 3,2
      await p.locator('.sheet-tab', { hasText: 'Sheet1' }).click()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '3' && s?.getAttribute('data-freeze-cols') === '2'
      })

      // Test FreezeTopRow (1,0), FreezeFirstCol (0,1), Unfreeze (0,0), then restore C4 (3,2)
      await p.getByRole('button', { name: /冻结 3行2列/ }).click()
      await p.locator('.pop').getByText('冻结首行').click()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '1' && s?.getAttribute('data-freeze-cols') === '0'
      })
      await p.getByRole('button', { name: /冻结前 1 行/ }).click()
      await p.locator('.pop').getByText('冻结首列').click()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '0' && s?.getAttribute('data-freeze-cols') === '1'
      })
      await p.getByRole('button', { name: /冻结前 1 列/ }).click()
      await p.locator('.pop').getByText('取消冻结窗格').click()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '0' && s?.getAttribute('data-freeze-cols') === '0'
      })
      // Re-freeze at C4 (3,2) and reload to verify persistence
      await p.locator('#C4').click()
      await p.getByRole('button', { name: /冻结窗格/ }).click()
      await p.locator('.pop').getByText('按当前选区冻结窗格').click()
      await p.getByText('已保存', { exact: true }).waitFor()
      await p.reload()
      await p.getByText('已保存', { exact: true }).waitFor()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '3' && s?.getAttribute('data-freeze-cols') === '2'
      })

      // X02 Native XLSX Export -> verify ZIP/XML -> edit cell -> Re-import XLSX -> verify restored
      await p.getByText('文件', { exact: true }).click()
      const dlPromise = p.waitForEvent('download')
      await p.locator('.file-menu-pop').getByText('导出 XLSX', { exact: true }).click()
      const dl = await dlPromise
      const outPath = resolve('output/playwright/excel-edited.xlsx')
      await dl.saveAs(outPath)

      // Inspect exported .xlsx via Python read_xlsx & raw XML check
      execFileSync(
        resolve(python),
        [
          '-c',
          `import sys, zipfile
from pathlib import Path
from office.xlsx_io import read_xlsx
raw = Path(sys.argv[1]).read_bytes()
with zipfile.ZipFile(sys.argv[1]) as zf:
    s1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert 'state="frozen"' in s1 and 'xSplit="2"' in s1 and 'ySplit="3"' in s1, s1
    assert '<f>SUM(B2:B3)</f>' in s1, s1
vals, warns = read_xlsx(raw)
assert not warns, warns
assert vals.get("freeze") == "3,2", vals
assert vals.get("B4") == "=SUM(B2:B3)", vals
assert vals.get("s2!B1") == "=Sheet1!B4", vals
print("PY_XLSX_OK")`,
          outPath,
        ],
        { stdio: 'inherit' },
      )

      // Mutate B2 and unfreeze, then re-import exported .xlsx to verify full roundtrip restore
      await p.locator('#B2').click()
      await p.locator('.formula input').last().fill('999')
      await p.keyboard.press('Enter')
      await p.locator('#B4').getByText('1079').waitFor()
      await p.getByText('已保存', { exact: true }).waitFor()
      await p.locator('input[accept=".xlsx"]').setInputFiles(outPath)
      await p.locator('#B4').getByText('200').waitFor()
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '3' && s?.getAttribute('data-freeze-cols') === '2'
      })
      await viewer.locator('#B4').getByText('200').waitFor()
      console.log('PASS Excel 1440px: X01 freeze panes (C4/top/col/unfreeze/multi-sheet/reload) + X02 native XLSX roundtrip')
    } else {
      // Narrow 390px check: persisted freeze panes visible and no overflow
      await p.waitForFunction(() => {
        const s = document.querySelector('.grid')
        return s?.getAttribute('data-freeze-rows') === '3' && s?.getAttribute('data-freeze-cols') === '2'
      })
      await shot(p, 'excel-freeze-390')
      console.log('PASS Excel 390px: freeze panes, responsive layout, zero horizontal overflow')
    }
    await p.close()
  }
  await viewer.close()
}
