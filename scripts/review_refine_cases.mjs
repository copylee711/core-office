import assert from 'node:assert/strict'

export async function checkReviewRefineCases(open, shot) {
  const b = await open('docx', 'edit', 1440)
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (p, name) => p.getByText(name, { exact: true }).filter({ visible: true }).first()
    const openTab = async (p, name) => {
      if (!(await tab(p, name).isVisible())) await p.getByTitle('更多选项卡').click()
      await tab(p, name).click()
    }
    const waitSaved = (p) => p.getByText('已保存', { exact: true }).waitFor()

    // Seed clean base document
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('审阅细化测试段落：原文基础内容。')
    await waitSaved(a)
    await b.locator('.ProseMirror', { hasText: '审阅细化测试段落' }).waitFor()

    // R15: Owner locks tracking -> Editor b is forced into suggestion mode & cannot turn off tracking
    await openTab(a, '审阅')
    await a.getByRole('button', { name: /跟踪修订/ }).click()
    await a.locator('.pop').getByRole('button', { name: '锁定跟踪修订（禁止关闭）' }).click()
    await waitSaved(a)

    // Verify editor b sees locked tracking and its edit becomes a pending suggestion
    await openTab(b, '审阅')
    await b.getByRole('button', { name: /退出跟踪修订/ }).waitFor()
    await b.getByRole('button', { name: /退出跟踪修订/ }).click()
    assert.equal(await b.locator('.pop').getByRole('button', { name: /关闭/ }).isDisabled(), true)
    await b.keyboard.press('Escape')

    await b.locator('.ProseMirror p').first().click()
    await b.keyboard.press('End')
    await b.keyboard.type('【编辑者建议】')
    await waitSaved(b)

    // Owner sees editor's inline insertion (and balloon on 1440)
    await a.locator('.rev-ins', { hasText: '【编辑者建议】' }).waitFor()
    if (width === 1440) await a.locator('.rev-bubble').first().waitFor()

    // R17: Switch balloon mode to inline (hides margin bubbles on 1440, keeps inline .rev-ins)
    await a.getByRole('button', { name: '显示标记' }).click()
    await shot(a, 'review-show-markup-' + width)
    await a.locator('.pop').getByRole('button', { name: '以嵌入方式显示所有修订' }).click()
    await a.locator('.rev-ins', { hasText: '【编辑者建议】' }).waitFor()
    assert.equal(await a.locator('.rev-bubble').count(), 0)

    // Switch back to balloons
    await a.getByRole('button', { name: '显示标记' }).click()
    await a.locator('.pop').getByRole('button', { name: '在批注框中显示修订' }).click()
    if (width === 1440) await a.locator('.rev-bubble').first().waitFor()

    // R16: Filter out insertions/deletions -> hides inline & bubble WITHOUT deleting pending suggestion
    await a.getByRole('button', { name: '显示标记' }).click()
    await a.locator('.pop').getByLabel('插入和删除').uncheck()
    await a.keyboard.press('Escape')
    assert.equal(await a.locator('.rev-ins').count(), 0)
    // Re-enable insertions/deletions -> pending suggestion immediately reappears
    await a.getByRole('button', { name: '显示标记' }).click()
    await a.locator('.pop').getByLabel('插入和删除').check()
    await a.keyboard.press('Escape')
    await a.locator('.rev-ins', { hasText: '【编辑者建议】' }).waitFor()

    // R19: Accept all shown revisions -> editor's suggestion is accepted into confirmed text
    await a.locator('.ribbon').getByRole('button', { name: '接受', exact: true }).click()
    await a.locator('.pop').getByRole('button', { name: '接受显示的所有修订' }).click()
    await waitSaved(a)
    await b.locator('.ProseMirror', { hasText: '【编辑者建议】' }).waitFor()
    assert.equal(await a.locator('.rev-ins').count(), 0)

    // Owner unlocks tracking so stop-tracking can exit suggestion mode
    await a.getByRole('button', { name: /退出跟踪修订/ }).click()
    await a.locator('.pop').getByRole('button', { name: '解除锁定跟踪修订' }).click()
    await waitSaved(a)

    // R20: Editor proposes another change -> Owner runs "拒绝所有修订并停止跟踪"
    await b.locator('.ProseMirror p').first().click()
    await b.keyboard.press('End')
    await b.keyboard.type('【待拒绝建议】')
    await waitSaved(b)
    await a.locator('.rev-ins', { hasText: '【待拒绝建议】' }).waitFor()
    await a.locator('.ribbon').getByRole('button', { name: '拒绝', exact: true }).click()
    await shot(a, 'review-reject-stop-' + width)
    await a.locator('.pop').getByRole('button', { name: '拒绝所有修订并停止跟踪' }).click()
    await waitSaved(a)
    assert.equal(await a.locator('.rev-ins').count(), 0)
    // Owner exited suggestion mode (button text returns to 跟踪修订)
    await a.getByRole('button', { name: '跟踪修订' }).waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS review-refine', width)
    await a.close()
  }
  await b.close()
}
