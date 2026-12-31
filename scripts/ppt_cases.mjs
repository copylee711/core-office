import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { resolve } from 'node:path'

export async function checkPptCases(open, shot, python) {
  const viewer = await open('pptx', 'view', 1440)
  for (const width of [1440, 390]) {
    const p = await open('pptx', 'owner', width)
    await p.setViewportSize({ width, height: width === 390 ? 844 : 900 })

    const overflow = await p.evaluate(() => document.documentElement.scrollWidth - window.innerWidth)
    assert.ok(overflow <= 2, `PPT ${width}px overflow: ${overflow}`)

    if (width === 1440) {
      // Edit Slide 1 title and speaker notes
      await p.locator('.slide .title').fill('季度产品评审')
      await p.locator('textarea.notes').fill('主讲备注：重点演示对齐与分布')
      await p.getByText('已保存', { exact: true }).waitFor()
      await viewer.waitForFunction(() => document.querySelector('.slide .title')?.value === '季度产品评审')

      // Insert 3 shapes with different widths/positions (P01 scenario from docs/09-office-workflow.md)
      await p.getByTitle('插入矩形', { exact: true }).click()
      await p.getByTitle('插入圆形', { exact: true }).click()
      await p.getByTitle('插入文本框', { exact: true }).or(p.getByRole('button', { name: '文本框' })).first().click()
      await p.waitForFunction(() => document.querySelectorAll('.slide-shape').length === 3)

      // Move the 3 shapes to uneven positions using mouse drags so they have uneven X and Y
      const readGeom = () =>
        p.evaluate(() =>
          Array.from(document.querySelectorAll('.slide-shape')).map((el) => ({
            id: el.getAttribute('data-shape-id'),
            x: Number(el.getAttribute('data-x')),
            y: Number(el.getAttribute('data-y')),
            w: Number(el.getAttribute('data-w')),
            h: Number(el.getAttribute('data-h')),
            locked: el.getAttribute('data-locked') === '1',
          })),
        )

      // Drag 3rd shape far right (+320px right, +60px down) and 2nd shape slightly right (+40px, +30px)
      const s2Box = await p.locator('.slide-shape').nth(2).boundingBox()
      await p.mouse.move(s2Box.x + s2Box.width / 2, s2Box.y + s2Box.height / 2)
      await p.mouse.down()
      await p.mouse.move(s2Box.x + s2Box.width / 2 + 260, s2Box.y + s2Box.height / 2 + 50, { steps: 5 })
      await p.mouse.up()
      await p.getByText('已保存', { exact: true }).waitFor()

      // Shift-select all 3 shapes
      await p.locator('.slide-shape').nth(0).click({ position: { x: 12, y: 12 } })
      await p.locator('.slide-shape').nth(1).click({ modifiers: ['Shift'], position: { x: 12, y: 12 } })
      await p.locator('.slide-shape').nth(2).click({ modifiers: ['Shift'], position: { x: 12, y: 12 } })
      assert.equal(await p.locator('.slide-shape.multi-selected').count(), 3)

      // P01 Align Top (顶端对齐) + Distribute Horizontally (横向分布)
      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('顶端对齐', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      const afterTop = await readGeom()
      assert.equal(afterTop[0].y, afterTop[1].y, 'shapes 0 & 1 share top y')
      assert.equal(afterTop[1].y, afterTop[2].y, 'shapes 1 & 2 share top y')

      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('横向分布', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      const afterDist = (await readGeom()).sort((a, b) => a.x - b.x)
      const gap1 = afterDist[1].x - (afterDist[0].x + afterDist[0].w)
      const gap2 = afterDist[2].x - (afterDist[1].x + afterDist[1].w)
      assert.ok(Math.abs(gap1 - gap2) <= 2, `equal horizontal gaps expected: gap1=${gap1}, gap2=${gap2}`)
      await shot(p, 'ppt-arrange-1440')

      // Test Z-order: select first shape and send to back / bring to front
      const firstId = afterDist[0].id
      await p.locator(`.slide-shape[data-shape-id="${firstId}"]`).click({ position: { x: 12, y: 12 } })
      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('置于顶层', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      const zOrderIds = await p.evaluate(() =>
        Array.from(document.querySelectorAll('.slide-shape')).map((el) => el.getAttribute('data-shape-id')),
      )
      assert.equal(zOrderIds[zOrderIds.length - 1], firstId, 'shape brought to front')

      // Test Lock shape: lock firstId, verify Delete does NOT remove it & locked badge appears
      await p.getByTitle('锁定或解锁所选对象', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      await p.locator(`.slide-shape[data-shape-id="${firstId}"][data-locked="1"] .shape-lock-badge`).waitFor()
      await p.keyboard.press('Delete')
      assert.equal(await p.locator('.slide-shape').count(), 3, 'locked shape cannot be deleted')

      // Test Duplicate shape -> creates 4th unlocked copy
      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('复制对象', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      assert.equal(await p.locator('.slide-shape').count(), 4, 'duplicate added 4th shape')

      // Add Slide 2 with title & transition
      await p.getByTitle('添加幻灯片', { exact: true }).or(p.getByRole('button', { name: '新幻灯片' })).first().click()
      await p.waitForFunction(() => document.querySelectorAll('.thumbs > button').length === 2)
      await p.locator('.slide .title').fill('第二页：总结与计划')
      await p.getByText('切换', { exact: true }).click()
      await p.getByRole('button', { name: '淡入淡出' }).click()
      await p.getByText('已保存', { exact: true }).waitFor()

      // Reload and verify Slide 1 shapes + locked state + Slide 2 persist
      await p.reload()
      await p.getByText('已保存', { exact: true }).waitFor()
      assert.equal(await p.locator('.thumbs > button').count(), 2)
      assert.equal(await p.locator('.slide-shape').count(), 4)
      assert.equal(await p.locator('.slide-shape[data-locked="1"]').count(), 1)
      await viewer.waitForFunction(() => document.querySelectorAll('.slide-shape[data-locked="1"]').length === 1)

      // P02 Native PPTX Export -> verify via Python read_pptx -> mutate title -> Re-import PPTX -> verify restore
      await p.getByText('文件', { exact: true }).click()
      const dlPromise = p.waitForEvent('download')
      await p.locator('.file-menu-pop').getByText('导出 PPTX', { exact: true }).click()
      const dl = await dlPromise
      const outPath = resolve('output/playwright/ppt-edited.pptx')
      await dl.saveAs(outPath)

      execFileSync(
        resolve(python),
        [
          '-c',
          `import json, sys, zipfile
from pathlib import Path
from office.pptx_io import read_pptx
raw = Path(sys.argv[1]).read_bytes()
with zipfile.ZipFile(sys.argv[1]) as zf:
    s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    s2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
    assert 'noMove="1"' in s1, s1
    assert '<p:fade/>' in s2, s2
vals, warns = read_pptx(raw)
assert not warns, warns
assert vals.get("slides") == "2", vals
assert vals.get("title:1") == "季度产品评审", vals
assert vals.get("title:2") == "第二页：总结与计划", vals
assert "主讲备注" in vals.get("notes:1", ""), vals
shapes = json.loads(vals.get("shapes:1", "[]"))
assert len(shapes) == 4 and any(s.get("locked") for s in shapes), shapes
print("PY_PPTX_OK")`,
          outPath,
        ],
        { stdio: 'inherit' },
      )

      // Mutate title:1 then re-import exported .pptx to verify roundtrip restore
      await p.locator('.slide .title').fill('临时改动标题')
      await p.getByText('已保存', { exact: true }).waitFor()
      await p.locator('input[accept=".pptx"]').setInputFiles(outPath)
      await p.waitForFunction(() => document.querySelector('.slide .title')?.value === '季度产品评审')
      await viewer.waitForFunction(() => document.querySelector('.slide .title')?.value === '季度产品评审')
      console.log('PASS PPT 1440px: P01 align/distribute/z-order/lock/duplicate + P02 native PPTX roundtrip')
    } else {
      // Narrow 390px check
      await p.waitForFunction(() => document.querySelectorAll('.slide-shape').length === 4)
      await shot(p, 'ppt-arrange-390')
      console.log('PASS PPT 390px: shapes rendered, responsive layout, zero horizontal overflow')
    }
    await p.close()
  }
  await viewer.close()
}
