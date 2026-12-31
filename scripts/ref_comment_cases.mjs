import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkRefCommentCases(open, shot, python) {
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

    // Seed a 2-page document with text anchors for bookmarks, captions, and comments
    await a.locator('.ProseMirror').click()
    await a.keyboard.press('Control+a')
    await a.keyboard.press('Backspace')
    await a.keyboard.type('第一页正文：校园步行网络结构分析与研究方法概述。')
    await a.keyboard.press('Enter')
    await a.keyboard.type('图一说明占位段落')
    await a.keyboard.press('Enter')
    await a.keyboard.type('表一说明占位段落')
    await a.keyboard.press('Control+Enter')
    await a.keyboard.type('第二页正文：核心实验结论以及讨论与展望。')
    await a.keyboard.press('Enter')
    await a.keyboard.type('图二说明占位段落')
    await waitSaved()

    // Insert 2 figure captions + 1 table caption
    await openTab('引用')
    const paperDlg = a.locator('.paper-dialog')
    await a.locator('.ProseMirror p', { hasText: '图一说明占位段落' }).click()
    await a.getByRole('button', { name: '插入题注' }).click()
    await paperDlg.getByLabel('标签').selectOption('图')
    await paperDlg.getByLabel('题注').fill('校园拓扑图')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.locator('.ProseMirror p', { hasText: '表一说明占位段落' }).click()
    await a.getByRole('button', { name: '插入题注' }).click()
    await paperDlg.getByLabel('标签').selectOption('表')
    await paperDlg.getByLabel('题注').fill('指标对比表')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.locator('.ProseMirror p', { hasText: '图二说明占位段落' }).click()
    await a.getByRole('button', { name: '插入题注' }).click()
    await paperDlg.getByLabel('标签').selectOption('图')
    await paperDlg.getByLabel('题注').fill('人流热力图')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    // C17: Insert Table of Figures (图) & Table of Tables (表) at top of page 1
    await a.locator('.ProseMirror p').first().click()
    await a.getByRole('button', { name: '图表目录', exact: true }).click()
    await paperDlg.getByLabel('题注标签').selectOption('图')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await a.locator('.ProseMirror p', { hasText: '第一页正文' }).click()
    await a.getByRole('button', { name: '图表目录', exact: true }).click()
    await paperDlg.getByLabel('题注标签').selectOption('表')
    await paperDlg.getByLabel('前导符').selectOption('line')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await v.locator('.paper-tof').nth(1).waitFor()
    const figEntries = await v.locator('.paper-tof').first().locator('.toc-entry').allTextContents()
    assert.equal(figEntries.length, 2)
    assert.ok(figEntries[0].includes('校园拓扑图') && figEntries[1].includes('人流热力图'))
    const tblEntries = await v.locator('.paper-tof').nth(1).locator('.toc-entry').allTextContents()
    assert.equal(tblEntries.length, 1)
    assert.ok(tblEntries[0].includes('指标对比表'))
    // Click TOC jump link to second figure caption
    await a.locator('.paper-tof').first().locator('.toc-entry[data-jump]').nth(1).click()
    await shot(a, 'ref-tof-' + width)

    // N14: Bookmarks — create, duplicate check, jump (定位), cross-reference & broken-ref on delete
    await openTab('插入')
    await a.locator('.ProseMirror p', { hasText: '第一页正文' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '书签', exact: true }).click()
    await paperDlg.getByLabel('书签名称').fill('研究方法')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    await v.locator('.paper-bookmark', { hasText: '研究方法' }).waitFor()

    // Duplicate bookmark name is rejected inline
    await a.getByRole('button', { name: '书签', exact: true }).click()
    await paperDlg.getByLabel('书签名称').fill('研究方法')
    await paperDlg.getByRole('alert').filter({ hasText: '书签名已存在' }).waitFor()
    assert.equal(await paperDlg.locator('.primary').isDisabled(), true)
    await paperDlg.getByRole('button', { name: '取消', exact: true }).click()
    await paperDlg.waitFor({ state: 'hidden' })

    // Create second bookmark on page 2 + cross-reference it, then verify broken ref when deleted
    await a.locator('.ProseMirror p', { hasText: '第二页正文' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '书签', exact: true }).click()
    await paperDlg.getByLabel('书签名称').fill('tmp_bm')
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    await openTab('引用')
    await a.locator('.ProseMirror p', { hasText: '第一页正文' }).click()
    await a.keyboard.press('End')
    await a.getByRole('button', { name: '交叉引用' }).click()
    await paperDlg.getByLabel('引用类型').selectOption('书签')
    await paperDlg.getByLabel('引用目标').selectOption({ label: '研究方法' })
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    await v.locator('.paper-ref', { hasText: '研究方法' }).waitFor()

    await a.getByRole('button', { name: '交叉引用' }).click()
    await paperDlg.getByLabel('引用类型').selectOption('书签')
    await paperDlg.getByLabel('引用目标').selectOption({ label: 'tmp_bm' })
    await paperDlg.locator('.primary').click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    // Open bookmark dialog -> jump to tmp_bm -> screenshot -> delete tmp_bm -> verify broken ref
    await openTab('插入')
    await a.getByRole('button', { name: '书签', exact: true }).click()
    await paperDlg.getByLabel('已有书签').selectOption({ label: 'tmp_bm' })
    await shot(a, 'ref-bookmark-' + width)
    await paperDlg.getByRole('button', { name: '定位', exact: true }).click()
    await paperDlg.waitFor({ state: 'hidden' })

    await a.getByRole('button', { name: '书签', exact: true }).click()
    await paperDlg.getByLabel('已有书签').selectOption({ label: 'tmp_bm' })
    await paperDlg.getByRole('button', { name: '删除书签', exact: true }).click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()
    await v.locator('.paper-ref.broken').filter({ hasText: '未找到引用源' }).waitFor()
    // Surrounding text of page 2 remains intact
    await v.locator('.ProseMirror p', { hasText: '核心实验结论' }).waitFor()

    // Remove the intentionally broken temp reference so exported doc stays clean
    await a.locator('.paper-ref.broken').click()
    await paperDlg.waitFor()
    await paperDlg.getByRole('button', { name: '删除引用', exact: true }).click()
    await paperDlg.waitFor({ state: 'hidden' })
    await waitSaved()

    // R03 / R13 / R14: Anchored comments, reply, resolve, prev/next navigation, scoped delete & DOCX roundtrip
    const selectPhrase = async (phrase) => {
      await a.evaluate((needle) => {
        const root = document.querySelector('.ProseMirror')
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
        let node
        while ((node = walker.nextNode())) {
          const idx = node.textContent.indexOf(needle)
          if (idx >= 0) {
            const range = document.createRange()
            range.setStart(node, idx)
            range.setEnd(node, idx + needle.length)
            const sel = window.getSelection()
            sel.removeAllRanges()
            sel.addRange(range)
            root.focus()
            document.dispatchEvent(new Event('selectionchange'))
            return
          }
        }
        throw new Error('phrase not found: ' + needle)
      }, phrase)
      await a.waitForTimeout(150)
    }

    await openTab('审阅')
    await selectPhrase('校园步行网络')
    await a.locator('.ribbon').getByRole('button', { name: '讨论', exact: true }).click()
    const review = a.locator('aside.review')
    await review.waitFor()
    await review.locator('textarea').fill('第一条待审批注')
    await review.getByRole('button', { name: '发送', exact: true }).click()
    await review.locator('article', { hasText: '第一条待审批注' }).waitFor()
    await waitSaved()

    // Reply to comment #1
    await review.locator('article', { hasText: '第一条待审批注' }).getByRole('button', { name: '回复' }).click()
    await review.locator('textarea').fill('已记录补充说明')
    await review.getByRole('button', { name: '发送', exact: true }).click()
    await review.locator('.reply', { hasText: '已记录补充说明' }).waitFor()
    await waitSaved()

    // Add comment #2 on page 2 and resolve it
    await selectPhrase('核心实验结论')
    await review.locator('textarea').fill('第二条已解决批注')
    await review.getByRole('button', { name: '发送', exact: true }).click()
    const card2 = review.locator('article', { hasText: '第二条已解决批注' })
    await card2.waitFor()
    await card2.getByRole('button', { name: '解决', exact: true }).click()
    await card2.getByRole('button', { name: '重新打开', exact: true }).waitFor()
    await waitSaved()

    // Add comment #3 on page 2
    await selectPhrase('讨论与展望')
    await review.locator('textarea').fill('第三条待处理批注')
    await review.getByRole('button', { name: '发送', exact: true }).click()
    await review.locator('article', { hasText: '第三条待处理批注' }).waitFor()
    await waitSaved()

    // R14: Navigate prev/next via Ribbon controls and verify active anchor highlight in document
    await a.getByRole('button', { name: '下一条批注', exact: true }).click()
    await a.locator('.comment-anchor-active').waitFor()
    await a.locator('aside.review article.review-current').waitFor()
    await shot(a, 'ref-comments-' + width)

    // Export DOCX on desktop BEFORE deleting comments & verify native OOXML roundtrip
    if (width === 1440) {
      await openTab('文件')
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/ref-comments-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`from pathlib import Path
from zipfile import ZipFile
from office.docx_io import read_docx
raw = Path('output/playwright/ref-comments-edited.docx').read_bytes()
with ZipFile('output/playwright/ref-comments-edited.docx') as zf:
    names = set(zf.namelist())
    assert 'word/comments.xml' in names and 'word/commentsExtended.xml' in names
    dxml = zf.read('word/document.xml').decode()
    cxml = zf.read('word/comments.xml').decode()
    exml = zf.read('word/commentsExtended.xml').decode()
assert r'TOC \c "图"' in dxml and r'TOC \c "表"' in dxml
assert 'w:name="研究方法"' in dxml
assert 'w:commentRangeStart' in dxml and 'w:commentRangeEnd' in dxml
assert '第一条待审批注' in cxml and '已记录补充说明' in cxml
assert 'done="1"' in exml
cmts = []
m, w = read_docx(raw, comments_out=cmts)
assert len(cmts) == 3
assert any(c['text'] == '第一条待审批注' and c['anchor']['quote'] == '校园步行网络' for c in cmts)
assert any(c['text'] == '第二条已解决批注' and c['resolved'] is True for c in cmts)
assert any(c['text'] == '第三条待处理批注' and c['anchor']['quote'] == '讨论与展望' for c in cmts)`,
      ])
    }

    // R13: Scoped deletion — delete resolved comments via confirmation alert, then delete one single comment
    await openTab('审阅')
    if (!(await review.isVisible()))
      await a.locator('.ribbon').getByRole('button', { name: '讨论', exact: true }).click()
    await review.getByRole('button', { name: /删除已解决 \(1\)/ }).click()
    await review.getByRole('alert').filter({ hasText: '已解决的 1 条批注' }).waitFor()
    await review.getByRole('button', { name: '确认删除', exact: true }).click()
    await card2.waitFor({ state: 'detached' })
    await waitSaved()
    assert.equal(await review.locator('article').count(), 2)

    await review
      .locator('article', { hasText: '第三条待处理批注' })
      .getByRole('button', { name: '删除', exact: true })
      .click()
    await review.locator('article', { hasText: '第三条待处理批注' }).waitFor({ state: 'detached' })
    await waitSaved()
    assert.equal(await review.locator('article').count(), 1)

    // On desktop, re-import exported DOCX and verify external comments import cleanly
    if (width === 1440) {
      await openTab('文件')
      await a.locator('input[accept=".docx"]').setInputFiles('output/playwright/ref-comments-edited.docx')
      const impDlg = a.getByRole('dialog', { name: '导入 DOCX' })
      await impDlg.waitFor()
      await impDlg.getByText('3 条批注').waitFor()
      await impDlg.getByRole('button', { name: '确认导入', exact: true }).click()
      await impDlg.waitFor({ state: 'detached' })
      await waitSaved()
      await openTab('审阅')
      if (!(await review.isVisible()))
        await a.locator('.ribbon').getByRole('button', { name: '讨论', exact: true }).click()
      await review.locator('article', { hasText: '外部批注' }).nth(2).waitFor()
      // Verify scoped "删除显示项" cleans up all visible comments cleanly
      await review.getByRole('button', { name: /删除显示项/ }).click()
      await review.getByRole('alert').filter({ hasText: '全部显示' }).waitFor()
      await review.getByRole('button', { name: '确认删除', exact: true }).click()
      await review.getByText('暂无讨论记录').waitFor()
      await waitSaved()
    }

    // Reload persistence & zero horizontal overflow
    await a.reload()
    await a.locator('.paper-tof').nth(1).waitFor()
    await a.locator('.paper-bookmark', { hasText: '研究方法' }).waitFor()
    assert.equal(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true)
    console.log('PASS ref-comments', width)
    await a.close()
  }
  await v.close()
}
