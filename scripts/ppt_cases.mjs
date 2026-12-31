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
            groupId: el.getAttribute('data-group-id') || '',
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

      // P24 Group & Ungroup shapes: Shift-select 2 unlocked shapes -> 组合对象 -> verify shared data-group-id
      const unlockedIds = (await readGeom())
        .filter((g) => !g.locked)
        .slice(0, 2)
        .map((g) => g.id)
      assert.equal(unlockedIds.length, 2, 'need 2 unlocked shapes for grouping')
      await p.locator(`.slide-shape[data-shape-id="${unlockedIds[0]}"]`).click({ position: { x: 12, y: 12 } })
      await p
        .locator(`.slide-shape[data-shape-id="${unlockedIds[1]}"]`)
        .click({ modifiers: ['Shift'], position: { x: 12, y: 12 } })
      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('组合对象', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()

      const afterGroup = await readGeom()
      const grpA = afterGroup.find((g) => g.id === unlockedIds[0])
      const grpB = afterGroup.find((g) => g.id === unlockedIds[1])
      assert.ok(grpA?.groupId && grpA.groupId === grpB?.groupId, 'grouped shapes share non-empty data-group-id')

      // Click 1 member selects whole group, and dragging moves both members together
      await p.locator('.slide').click({ position: { x: 8, y: 8 } })
      await p.locator(`.slide-shape[data-shape-id="${unlockedIds[0]}"]`).click({ position: { x: 12, y: 12 } })
      assert.equal(
        await p.locator(`.slide-shape[data-group-id="${grpA.groupId}"].selected`).count(),
        2,
        'clicking 1 group member selects whole group',
      )
      const gBox = await p.locator(`.slide-shape[data-shape-id="${unlockedIds[0]}"]`).boundingBox()
      await p.mouse.move(gBox.x + gBox.width / 2, gBox.y + gBox.height / 2)
      await p.mouse.down()
      await p.mouse.move(gBox.x + gBox.width / 2 + 40, gBox.y + gBox.height / 2 + 30, { steps: 5 })
      await p.mouse.up()
      await p.getByText('已保存', { exact: true }).waitFor()

      const afterGroupDrag = await readGeom()
      const movedA = afterGroupDrag.find((g) => g.id === unlockedIds[0])
      const movedB = afterGroupDrag.find((g) => g.id === unlockedIds[1])
      const dxA = movedA.x - grpA.x
      const dxB = movedB.x - grpB.x
      const dyA = movedA.y - grpA.y
      const dyB = movedB.y - grpB.y
      assert.ok(dxA > 10 && Math.abs(dxA - dxB) <= 2 && Math.abs(dyA - dyB) <= 2, 'group drag moves both shapes together')

      // Ungroup -> verify data-group-id cleared
      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('取消组合', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      const afterUngroup = await readGeom()
      assert.equal(afterUngroup.find((g) => g.id === unlockedIds[0])?.groupId, '', 'ungroup cleared member 1 groupId')
      assert.equal(afterUngroup.find((g) => g.id === unlockedIds[1])?.groupId, '', 'ungroup cleared member 2 groupId')

      // Re-group for reload & .pptx <p:grpSp> roundtrip verification
      await p.locator(`.slide-shape[data-shape-id="${unlockedIds[0]}"]`).click({ position: { x: 12, y: 12 } })
      await p
        .locator(`.slide-shape[data-shape-id="${unlockedIds[1]}"]`)
        .click({ modifiers: ['Shift'], position: { x: 12, y: 12 } })
      await p.getByTitle('排列、对齐、分布与叠放次序', { exact: true }).click()
      await p.locator('.pop').getByText('组合对象', { exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()

      // P13 Insert slide table -> edit cell text -> add row
      await p.locator('.tabs button', { hasText: /^插入$/ }).click()
      await p.getByRole('button', { name: '插入表格', exact: true }).click()
      await p.locator('.slide-shape.shape-table').waitFor()
      await p.getByText('已保存', { exact: true }).waitFor()
      const firstCell = p.locator('.slide-shape.shape-table .ppt-table-cell').first()
      await firstCell.fill('季度指标')
      await firstCell.blur()
      await p.getByText('已保存', { exact: true }).waitFor()
      if (!(await p.locator('.ppt-table-panel').isVisible())) {
        await p.locator('.rail.right button[title="形状属性"]').click()
      }
      await p.locator('.ppt-table-panel').getByRole('button', { name: '添加行', exact: true }).click()
      await p.getByText('已保存', { exact: true }).waitFor()
      assert.equal(await p.locator('.slide-shape.shape-table tr').count(), 4, 'table added 4th row')
      assert.equal(await p.locator('.slide-shape').count(), 5, '4 shapes + 1 slide table')

      // P25 Open Slide Master -> set logoText and titleColor -> visible across slides & synced to viewer
      await p.locator('.tabs button', { hasText: /^视图$/ }).click()
      await p.getByRole('button', { name: '幻灯片母版', exact: true }).click()
      await p.locator('.ppt-master-panel').waitFor()
      await p.getByLabel('母版徽标文本').fill('核心办公 · 研发中心')
      await p.getByLabel('母版标题颜色').fill('#1d4ed8')
      await p.getByText('已保存', { exact: true }).waitFor()
      assert.equal(
        (await p.locator('.slide-master-logo').textContent())?.trim(),
        '核心办公 · 研发中心',
        'master logo visible on slide 1',
      )
      await viewer.waitForFunction(
        () => document.querySelector('.slide-master-logo')?.textContent?.trim() === '核心办公 · 研发中心',
      )
      await shot(p, 'ppt-tools-1440')

      // Add Slide 2 with title & transition (switch back to 开始 tab first)
      await p.locator('.tabs button', { hasText: /^开始$/ }).click()
      await p.getByTitle('添加幻灯片', { exact: true }).or(p.getByRole('button', { name: '新幻灯片' })).first().click()
      await p.waitForFunction(() => document.querySelectorAll('.thumbs > button').length === 2)
      assert.equal(
        (await p.locator('.slide-master-logo').textContent())?.trim(),
        '核心办公 · 研发中心',
        'master logo visible across slides (slide 2)',
      )
      await p.locator('.slide .title').fill('第二页：总结与计划')
      await p.getByText('切换', { exact: true }).click()
      await p.getByRole('button', { name: '淡入淡出' }).click()
      await p.getByText('已保存', { exact: true }).waitFor()

      // Reload and verify Slide 1 shapes + locked + group + table + master + Slide 2 persist
      await p.reload()
      await p.getByText('已保存', { exact: true }).waitFor()
      assert.equal(await p.locator('.thumbs > button').count(), 2)
      assert.equal(await p.locator('.slide-shape').count(), 5)
      assert.equal(await p.locator('.slide-shape[data-locked="1"]').count(), 1)
      assert.equal(
        (await readGeom()).filter((g) => Boolean(g.groupId)).length,
        2,
        'grouped shapes persisted across reload',
      )
      assert.equal(await p.locator('.slide-shape.shape-table tr').count(), 4, 'table rows persisted')
      assert.equal(
        await p.locator('.slide-shape.shape-table .ppt-table-cell').first().inputValue(),
        '季度指标',
        'table cell text persisted',
      )
      assert.equal(
        (await p.locator('.slide-master-logo').textContent())?.trim(),
        '核心办公 · 研发中心',
        'master logo persisted across reload',
      )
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
    assert '<p:grpSp>' in s1, s1
    assert '<a:tbl>' in s1 and '季度指标' in s1, s1
    assert '<p:fade/>' in s2, s2
vals, warns = read_pptx(raw)
assert not warns, warns
assert vals.get("slides") == "2", vals
assert vals.get("title:1") == "季度产品评审", vals
assert vals.get("title:2") == "第二页：总结与计划", vals
assert "主讲备注" in vals.get("notes:1", ""), vals
shapes = json.loads(vals.get("shapes:1", "[]"))
assert len(shapes) == 5 and any(s.get("locked") for s in shapes), shapes
grouped = [s for s in shapes if s.get("groupId")]
assert len(grouped) == 2 and grouped[0]["groupId"] == grouped[1]["groupId"], grouped
tables = [s for s in shapes if s.get("kind") == "table"]
assert len(tables) == 1 and len(tables[0]["rows"]) == 4 and tables[0]["rows"][0][0] == "季度指标", tables
master = json.loads(vals.get("master", "{}"))
assert master.get("logoText") == "核心办公 · 研发中心" and master.get("titleColor") == "#1d4ed8", master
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
      assert.equal(
        await p.locator('.slide-shape.shape-table .ppt-table-cell').first().inputValue(),
        '季度指标',
        'table restored after PPTX re-import',
      )
      assert.equal(
        (await p.locator('.slide-master-logo').textContent())?.trim(),
        '核心办公 · 研发中心',
        'master logo restored after PPTX re-import',
      )
      console.log('PASS PPT 1440px: P01 align/distribute/z-order/lock/duplicate + P13 table + P24 group + P25 master + P02 native PPTX roundtrip')
    } else {
      // Narrow 390px check
      await p.waitForFunction(() => document.querySelectorAll('.slide-shape').length === 5)
      await shot(p, 'ppt-arrange-390')
      console.log('PASS PPT 390px: shapes rendered, responsive layout, zero horizontal overflow')
    }
    await p.close()
  }
  await viewer.close()
}
