import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'

export async function checkImageCases(open, shot, python) {
  execFileSync(python, [
    '-c',
    String.raw`from io import BytesIO
from pathlib import Path
from docx import Document
from docx.shared import Pt
from PIL import Image, ImageDraw
doc = Document()
doc.add_paragraph("图片排版专项验收正文：首段用于验证环绕流向、图层叠放与坐标重定位。")
buf = BytesIO()
img = Image.new("RGB", (320, 180), "#eef4fb")
draw = ImageDraw.Draw(img)
draw.rectangle([20, 20, 300, 160], outline="#185abd", width=6)
draw.rectangle([50, 90, 110, 145], fill="#2873bf")
draw.rectangle([130, 60, 190, 145], fill="#446995")
draw.rectangle([210, 35, 270, 145], fill="#148076")
img.save(buf, "PNG")
buf.seek(0)
p = doc.add_paragraph("文字环绕样本段落，用于观察图片左侧、右侧、底层与浮于上方时文字如何重排。")
p.add_run().add_picture(buf, width=Pt(225))
doc.add_paragraph("第三段用于验证滚动与跨缩放倍率拖拽后的稳定位置。")
doc.save("output/playwright/image-sample.docx")`,
  ])

  const v = await open('docx', 'view')
  for (const width of [1440, 390]) {
    const a = await open('docx', 'owner', width)
    if (width === 1440) await a.setViewportSize({ width, height: 900 })
    const tab = (name) => a.getByText(name, { exact: true }).filter({ visible: true }).first()
    const waitSaved = () => a.getByText('已保存', { exact: true }).waitFor()

    await tab('文件').click()
    await a.locator('input[accept=".docx"]').setInputFiles('output/playwright/image-sample.docx')
    await tab('确认导入').click()
    await v.locator('.ProseMirror img').first().waitFor()
    await tab('开始').click()

    // Select picture -> contextual 图片 tab
    await a.locator('.ProseMirror img').first().click()
    await a.locator('.pic-overlay .pic-handle').first().waitFor()
    assert.equal(await a.locator('.pic-overlay .pic-handle').count(), 8)
    await a.locator('.pic-rot-handle').waitFor()

    // I01: Verify all 5 official wrap modes + 上下型
    const setWrap = async (label, expected) => {
      await a.getByRole('button', { name: '文字环绕' }).click()
      await a.locator('.pop').getByText(label, { exact: true }).click()
      if (expected) await v.locator(`.ProseMirror img[data-wrap="${expected}"]`).waitFor()
      else await v.locator('.ProseMirror img[data-wrap=""]').waitFor()
      await waitSaved()
    }
    await setWrap('四周型左对齐', 'left')
    await setWrap('四周型右对齐', 'right')
    await setWrap('上下型', 'block')
    await setWrap('衬于文字下方', 'behind')
    // Re-select behind-text image via chip
    await a.locator('.ProseMirror p').first().click()
    await a.locator('.behind-pic-chips button').first().click()
    await a.locator('.pic-overlay.floating').waitFor()
    await setWrap('浮于文字上方', 'front')

    // I02: Drag at 75%, 100%, and 150% zoom on desktop; test Esc cancel & single commit
    if (width === 1440) {
      const overlay = a.locator('.pic-overlay.floating')
      await overlay.scrollIntoViewIfNeeded()
      const b0 = await overlay.boundingBox()
      // Mid-drag Escape must cancel without writing any coordinate change
      await a.mouse.move(b0.x + b0.width / 2, b0.y + b0.height / 2)
      await a.mouse.down()
      await a.mouse.move(b0.x + b0.width / 2 + 60, b0.y + b0.height / 2 + 30, { steps: 3 })
      await a.keyboard.press('Escape')
      await a.mouse.up()
      await a.waitForTimeout(200)
      assert.equal(
        await v.evaluate(() => parseFloat(document.querySelector('.ProseMirror img')?.style.left || '0')),
        0,
      )

      for (const zoomPct of ['75%', '100%', '150%']) {
        await a.getByTitle('选择缩放比例', { exact: true }).click()
        await a.locator('.zoom-pop').getByRole('menuitem', { name: zoomPct }).click()
        await a.waitForTimeout(150)
        await overlay.scrollIntoViewIfNeeded()
        const box = await overlay.boundingBox()
        const beforeLeft = await v.evaluate(() =>
          parseFloat(document.querySelector('.ProseMirror img')?.style.left || '0'),
        )
        await a.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
        await a.mouse.down()
        await a.mouse.move(box.x + box.width / 2 + 36, box.y + box.height / 2 + 12, { steps: 4 })
        await a.mouse.up()
        await v.waitForFunction(
          (prev) => parseFloat(document.querySelector('.ProseMirror img')?.style.left || '0') > prev + 10,
          beforeLeft,
        )
        await waitSaved()
      }
      await a.getByTitle('选择缩放比例', { exact: true }).click()
      await a.locator('.zoom-pop').getByRole('menuitem', { name: '100%' }).click()
      await a.waitForTimeout(120)
    }
    await shot(a, 'image-floating-' + width)

    // I03 / I04 / I05: Picture Format pane (width, height/unlock, rotation, transparency, 4-side crop, border, alt text)
    await a.getByRole('button', { name: '图片属性', exact: true }).first().click()
    const setField = async (label, val) => {
      const inp = a.getByLabel(label)
      await inp.fill(val)
      await inp.dispatchEvent('change')
      await waitSaved()
    }
    await setField('图片宽度', '260')
    await setField('图片高度', '150')
    await setField('图片旋转角度', '30')
    await setField('图片透明度', '25')
    await setField('裁剪上', '10')
    await setField('裁剪右', '5')
    await a.getByLabel('图片边框样式').selectOption('#185ABD:2')
    await waitSaved()
    await v
      .waitForFunction(() => {
        const img = document.querySelector('.ProseMirror img')
        return (
          img &&
          img.getAttribute('width') === '260' &&
          img.style.transform.includes('rotate(30deg)') &&
          img.style.clipPath.includes('inset(10% 5%') &&
          Number(img.style.opacity) < 0.8
        )
      })
      .catch(async (err) => {
        console.log('IMG_HTML:', await v.evaluate(() => document.querySelector('.ProseMirror img')?.outerHTML))
        console.log('A_NOTICE:', await a.evaluate(() => document.querySelector('.notice')?.textContent))
        throw err
      })
    await waitSaved()
    await shot(a, 'image-format-' + width)

    // Set alt text
    await a.locator('.prop-panel').getByRole('button', { name: '替换文字…' }).click()
    const altDlg = a.getByRole('dialog', { name: '替换文字' })
    await altDlg.locator('input').fill('柱状图说明')
    await altDlg.getByRole('button', { name: '保存' }).click()
    await v.locator('.ProseMirror img[alt="柱状图说明"]').waitFor()
    await waitSaved()

    if (width === 1440) {
      // Export edited DOCX and verify full native OOXML roundtrip
      await tab('文件').click()
      const dl = a.waitForEvent('download')
      await a.getByText('导出 DOCX', { exact: true }).click()
      await (await dl).saveAs('output/playwright/image-edited.docx')
      execFileSync(python, [
        '-c',
        String.raw`from zipfile import ZipFile
from pathlib import Path
from office.docx_io import read_docx
raw = Path("output/playwright/image-edited.docx").read_bytes()
xml = ZipFile(Path("output/playwright/image-edited.docx")).read("word/document.xml").decode()
for needle in ("wp:anchor", "wp:wrapNone", "a:srcRect", "a:ln", "a:alphaModFix", "柱状图说明"):
    assert needle in xml, needle
m, _ = read_docx(raw)
pic = next(r for b in m["blocks"] for r in b["runs"] if "img" in r)
assert pic["wrap"] == "front" and pic["rot"] == "30" and pic["transp"] == "25"
assert pic["crop"] == "10,5,0,0" and pic["imgBorder"] == "#185ABD:2" and pic["alt"] == "柱状图说明"`,
      ])
    }

    // Reload persistence check
    const expectedLeft = await v.evaluate(() => document.querySelector('.ProseMirror img')?.style.left || '')
    await a.reload()
    await waitSaved()
    await a.locator('.ProseMirror img[alt="柱状图说明"]').waitFor()
    assert.equal(
      await a.evaluate(() => document.querySelector('.ProseMirror img')?.style.left || ''),
      expectedLeft,
    )

    // Reset picture preserves original image data and clears transforms, then undo restores
    await a.locator('.ProseMirror img[alt="柱状图说明"]').click()
    await a.getByRole('button', { name: '重置图片', exact: true }).click()
    await v.waitForFunction(() => {
      const img = document.querySelector('.ProseMirror img')
      return img && img.getAttribute('width') === '300' && !img.style.transform && !img.style.clipPath
    })
    await waitSaved()
    await a.getByTitle('撤销', { exact: true }).click()
    await v.waitForFunction(() => document.querySelector('.ProseMirror img')?.style.transform.includes('30deg'))
    await waitSaved()
    assert(await a.evaluate(() => document.documentElement.scrollWidth <= innerWidth))
    await a.close()
    console.log('PASS image-cases', width)
  }
  await v.close()
}
