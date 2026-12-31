import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkPaper(open, shot, python) {
  execFileSync(python, [
    '-c',
    String.raw`from office.word import plain
from office.docx_io import write_docx
from pathlib import Path
m=plain("校园步行网络研究\n摘要  本文比较两条步行路线 [1]。\n1 引言\n本研究以早高峰为例。详见\n2 方法\n2.1 采样\n记录两组步行时间。\n参考文献\n[1] 校园交通调查示例")
for i,n in [(2,1),(4,1),(5,2),(7,1)]:m["blocks"][i]["style"]="h"+str(n)
m["blocks"][4]["break"]="1"
Path("output/playwright/paper.docx").write_bytes(write_docx(m))`,
  ])
  const v = await open('docx', 'view')
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (name) => a.getByText(name, { exact: true }).filter({ visible: true }).first()
    const button = (name) => a.getByRole('button', { name, exact: true })
    const cmd = (name) => button(name).first().click()
    const body = a.locator('.ProseMirror')
    const at = async (text) => {
      await body.locator('p').filter({ hasText: text }).last().click()
      await a.keyboard.press('End')
    }
    const dialog = a.locator('.paper-dialog')
    const save = async () => {
      await dialog.locator('.primary').click()
      await dialog.waitFor({ state: 'hidden' })
      await a
        .getByText('已保存', { exact: true })
        .waitFor()
        .catch(async (e) => {
          console.log((await a.locator('body').innerText()).slice(-500))
          throw e
        })
    }
    const snap = async (name) => {
      const box = (await dialog.isVisible()) ? await dialog.boundingBox() : null
      if (box)
        assert(
          box.x >= 0 &&
            box.x + box.width <= width + 1 &&
            box.y >= 0 &&
            box.y + box.height <= a.viewportSize().height + 1 &&
            box.height > 150,
        )
      await shot(a, 'paper-' + name + '-' + width)
    }
    await tab('文件').click()
    await a.locator('input[accept=".docx"]').setInputFiles('output/playwright/paper.docx')
    await tab('确认导入').click()
    await body.getByText('1 引言', { exact: true }).waitFor()
    await tab('开始').click()
    await at('1 引言')
    if (!(await tab('引用').isVisible())) await a.getByTitle('更多选项卡').click()
    await tab('引用').click()
    await cmd('插入目录')
    await v.locator('.toc-entry').nth(3).waitFor()
    await cmd('目录设置')
    await dialog.getByLabel('显示级别').selectOption('1')
    await snap('toc')
    await save()
    await v.locator('.toc-entry').nth(3).waitFor({ state: 'detached' })
    assert.equal(await body.locator('.toc-entry').count(), 3)
    await cmd('更新目录')
    await cmd('修改样式')
    await dialog.getByLabel('字号（磅）').fill('20')
    await dialog.getByLabel('对齐').selectOption('center')
    await snap('style')
    await save()
    await v.waitForFunction(
      () => getComputedStyle(document.querySelector('.ProseMirror .h1')).textAlign === 'center',
    )
    for (const [text, note] of [
      ['记录两组', '每组十人。'],
      ['摘要', '路线长度均为一公里。'],
    ]) {
      await at(text)
      await cmd('插入脚注')
      await dialog.getByLabel('脚注内容').fill(note)
      await save()
    }
    await v.locator('.paper-note').nth(1).waitFor()
    assert.deepEqual(await body.locator('.paper-note').allTextContents(), ['1', '2'])
    await body.locator('.paper-note').first().click()
    await cmd('下一条脚注')
    await snap('note')
    await dialog.getByLabel('脚注内容').fill('每组十二人。')
    await save()
    await v
      .locator('.page-notes')
      .getByText(/每组十二人/)
      .waitFor()
    await at('记录两组')
    await cmd('插入题注')
    await dialog.getByLabel('题注', { exact: true }).fill('路线对比')
    await snap('caption')
    await save()
    await at('本研究')
    await cmd('交叉引用')
    await dialog.getByLabel('引用类型').selectOption('标题')
    await dialog.getByLabel('引用目标').selectOption({ index: 1 })
    await snap('ref')
    await save()
    await at('2 方法')
    await a.keyboard.insertText('与材料')
    await a.keyboard.press('F9')
    await v.locator('.paper-ref').filter({ hasText: '方法与材料' }).waitFor()
    await at('本研究')
    await a.keyboard.insertText('，见第')
    await cmd('交叉引用')
    await dialog.getByLabel('引用类型').selectOption('标题')
    await dialog.getByLabel('引用目标').selectOption({ index: 1 })
    await dialog.getByLabel('引用内容').selectOption('page')
    await save()
    await v.locator('.paper-ref').filter({ hasText: /^2$/ }).waitFor()
    await a.keyboard.insertText('页。')
    await a.getByText('已保存', { exact: true }).waitFor()
    await a.reload()
    await body.locator('.toc-entry').filter({ hasText: '方法与材料' }).waitFor()
    await body.locator('.paper-caption').waitFor()
    if (width === 390) {
      await a.getByTitle('选择缩放比例').click()
      await a.getByRole('menuitem', { name: '页面宽度' }).click()
    }
    await a.waitForFunction(
      () => document.querySelector('.paper').getBoundingClientRect().width <= innerWidth,
    )
    await snap('result')
    assert.equal(await a.locator('.page-notes').count(), 2)
    await a.locator('.paper-note-box').first().click()
    await dialog.getByLabel('脚注内容').waitFor()
    await dialog.getByText('取消').click()
    if (width === 1440) {
      await tab('文件').click()
      const dl = a.waitForEvent('download')
      await tab('导出 DOCX').click()
      await (await dl).saveAs('output/playwright/paper-edited.docx')
    }
    await tab('开始').click()
    await body.locator('.paper-ref').first().click()
    assert.equal(
      await a.evaluate(() => getSelection().anchorNode.parentElement.closest('p').innerText.trim()),
      '2 方法与材料',
    )
    await body.locator('.paper-note').first().click()
    await cmd('删除脚注')
    await v.locator('.paper-note').nth(1).waitFor({ state: 'detached' })
    assert.equal(await v.locator('.paper-note').first().innerText(), '1')
    await a.getByTitle('撤销', { exact: true }).click()
    await v.locator('.paper-note').nth(1).waitFor()
    await body.locator('.paper-ref').first().click({ button: 'right' })
    await tab('编辑交叉引用…').click()
    await dialog.getByLabel('引用目标').waitFor()
    await dialog.getByText('取消').click()
    await at('2 方法与材料')
    await a.keyboard.press('Control+Alt+0')
    await v.locator('.paper-ref.broken').first().waitFor()
    await a.getByTitle('撤销', { exact: true }).click()
    await v.locator('.paper-ref.broken').first().waitFor({ state: 'detached' })
    await cmd('删除目录')
    await v.locator('.paper-toc').waitFor({ state: 'detached' })
    assert.equal(await body.locator('.h1').count(), 3)
    const peer = await open('docx', 'edit', width)
    await body.locator('.paper-note').first().click()
    await dialog.getByLabel('脚注内容').fill('尚未保存的改动')
    await peer.locator('.ProseMirror').press('Control+End')
    await peer.keyboard.insertText('合作者备注')
    await dialog.getByRole('alert').waitFor()
    assert(await dialog.locator('.primary').isDisabled())
    await dialog.getByText('取消').click()
    await peer.close()
    await body.press('Control+a')
    await a.keyboard.insertText('暂时没有标题')
    await a.keyboard.press('Control+Alt+0')
    if (!(await tab('引用').isVisible())) await a.getByTitle('更多选项卡').click()
    await tab('引用').click()
    await cmd('插入目录')
    await v.locator('.paper-toc').filter({ hasText: '此文档没有任何标题' }).waitFor()
    await at('暂时没有标题')
    await a.keyboard.press('Control+Alt+1')
    await v.locator('.toc-entry').filter({ hasText: '暂时没有标题' }).waitFor()
    console.log('PASS paper', width)
    await a.close()
  }
}
