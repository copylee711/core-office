<script setup lang="ts">
import {positions as numberPositions, formats as numberFormats, parseSections, resolvedSection} from "./pageNumbers"
import { computed, onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import { marginPresets } from './wordModel'
import { word } from './word'
import { readonly } from './session'

const emit = defineEmits<{ close: [] }>()
const dialog = ref<HTMLDialogElement>()
const secIdx = computed(() => word.sectionIndex)
const isExtraSec = computed(() => secIdx.value > 0)
const secCur = computed(() => resolvedSection(word.layout, secIdx.value))
const secOwn = computed(() => (secIdx.value > 0 ? parseSections(word.layout)[secIdx.value - 1] || {} : null))

const pxToCm = (px: number) => Number(((px * 2.54) / 96).toFixed(2))
const cmToPx = (cm: number, min = 16, max = 240) =>
  Math.max(min, Math.min(max, Math.round((cm * 96) / 2.54)))

const topCm = ref(pxToCm(word.layout.top))
const bottomCm = ref(pxToCm(word.layout.bottom))
const leftCm = ref(pxToCm(word.layout.left))
const rightCm = ref(pxToCm(word.layout.right))
const linkHeader = ref(secOwn.value ? secOwn.value.linkHeader !== '0' : true)
const header = ref(secIdx.value > 0 ? (secOwn.value?.header || secCur.value.header) : (word.layout.header || ''))
const footer = ref(secIdx.value > 0 ? (secOwn.value?.footer || secCur.value.footer) : (word.layout.footer || ''))
const diffFirst = ref(word.layout.diffFirst === '1')
const diffOddEven = ref(word.layout.diffOddEven === '1')
const headerFirst = ref(word.layout.headerFirst || '')
const footerFirst = ref(word.layout.footerFirst || '')
const headerEven = ref(word.layout.headerEven || '')
const footerEven = ref(word.layout.footerEven || '')
const pageNum = ref(word.layout.pageNum || '')
const secPageFormat = ref(secOwn.value?.pageFormat || '')
const secPageStart = ref(secOwn.value?.pageStart || '')
const watermark = ref(word.layout.watermark || '')
const bg = ref(word.layout.bg || '')
const cols = ref(secIdx.value > 0 ? (secOwn.value?.cols || secCur.value.cols || '1') : (word.layout.cols || '1'))
const colGapCm = ref(pxToCm(Number(word.layout.colGap || 28)))
const colRule = ref(secIdx.value > 0 ? secOwn.value?.colRule === '1' : word.layout.colRule === '1')

const paperName = () => {
  const { w, h } = word.layout
  const min = Math.min(w, h)
  const max = Math.max(w, h)
  if (min === 794 && max === 1123) return 'A4'
  if (min === 1123 && max === 1587) return 'A3'
  if (min === 559 && max === 794) return 'A5'
  if (min === 816 && max === 1056) return 'Letter'
  if (min === 816 && max === 1344) return 'Legal'
  if (min === 696 && max === 1008) return 'Executive'
  if (min === 665 && max === 945) return 'B5'
  return 'custom'
}
const paper = ref(paperName())
const landscape = ref(secCur.value.w > secCur.value.h)
const customWCm = ref(pxToCm(word.layout.w))
const customHCm = ref(pxToCm(word.layout.h))

const bgPresets = [
  ['纯白', ''],
  ['护眼绿', '#e3edcd'],
  ['羊皮黄', '#faf3e0'],
  ['淡雅蓝', '#e8f1fb'],
  ['浅灰', '#f3f4f6'],
]
const watermarkPresets = ['', '草稿', '机密', '内部资料', '严禁复制']

function applyPresetMargin(t: number, b: number, l: number, r: number) {
  topCm.value = pxToCm(t)
  bottomCm.value = pxToCm(b)
  leftCm.value = pxToCm(l)
  rightCm.value = pxToCm(r)
}

function applyAll(closeAfter = true) {
  if (!readonly.value) {
    if (isExtraSec.value) {
      const baseMin = Math.min(word.layout.w, word.layout.h)
      const baseMax = Math.max(word.layout.w, word.layout.h)
      const sw = landscape.value ? baseMax : baseMin
      const sh = landscape.value ? baseMin : baseMax
      const startClean = /^[1-9]\d{0,4}$/.test(secPageStart.value.trim()) && Number(secPageStart.value.trim()) <= 32767
        ? secPageStart.value.trim()
        : ''
      word.run('pageProp', 'pageNum=' + pageNum.value)
      word.run(
        'sectionProp',
        JSON.stringify({
          w: sw,
          h: sh,
          cols: cols.value,
          colRule: cols.value !== '1' && colRule.value ? '1' : '',
          linkHeader: linkHeader.value ? '1' : '0',
          header: linkHeader.value ? '' : header.value,
          footer: linkHeader.value ? '' : footer.value,
          pageFormat: secPageFormat.value,
          pageStart: startClean,
        }),
      )
      if (closeAfter) emit('close')
      return
    }
    if (paper.value === 'custom') {
      const pw = cmToPx(customWCm.value, 360, 2400)
      const ph = cmToPx(customHCm.value, 400, 2400)
      word.run('customPaper', `${pw},${ph}`)
    } else {
      if (paper.value !== paperName()) word.run('paper', paper.value)
      if (landscape.value !== word.layout.w > word.layout.h) word.run('orientation', '')
    }
    const t = cmToPx(topCm.value, 16, 240)
    const b = cmToPx(bottomCm.value, 16, 240)
    const l = cmToPx(leftCm.value, 16, 240)
    const r = cmToPx(rightCm.value, 16, 240)
    word.run('pageMargins', `${t},${b},${l},${r}`)
    word.run('pageProp', 'cols=' + cols.value)
    const gapPx = cmToPx(colGapCm.value, 12, 120)
    word.run('pageProp', 'colGap=' + (cols.value === '1' || gapPx === 28 ? '' : String(gapPx)))
    word.run('pageProp', 'colRule=' + (cols.value !== '1' && colRule.value ? '1' : ''))
    word.run('pageProp', 'header=' + header.value)
    word.run('pageProp', 'footer=' + footer.value)
    word.run('pageProp', 'diffFirst=' + (diffFirst.value ? '1' : ''))
    word.run('pageProp', 'diffOddEven=' + (diffOddEven.value ? '1' : ''))
    word.run('pageProp', 'headerFirst=' + (diffFirst.value ? headerFirst.value : ''))
    word.run('pageProp', 'footerFirst=' + (diffFirst.value ? footerFirst.value : ''))
    word.run('pageProp', 'headerEven=' + (diffOddEven.value ? headerEven.value : ''))
    word.run('pageProp', 'footerEven=' + (diffOddEven.value ? footerEven.value : ''))
    word.run('pageProp', 'pageNum=' + pageNum.value)
    word.run('pageProp', 'watermark=' + watermark.value)
    word.run('pageProp', 'bg=' + (bg.value === '#ffffff' ? '' : bg.value))
  }
  if (closeAfter) emit('close')
}

onMounted(() => dialog.value?.showModal())
</script>
<template>
  <dialog
    ref="dialog"
    class="paragraph-dialog page-setup-dialog"
    aria-labelledby="page-setup-title"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="applyAll(true)">
      <header>
        <h2 id="page-setup-title">
          页面设置<small v-if="word.sectionCount > 1" style="margin-left:8px;font-size:13px;font-weight:400;color:#185abd">第 {{ secIdx + 1 }} 节 / 共 {{ word.sectionCount }} 节</small>
        </h2>
        <button type="button" aria-label="关闭页面设置" @click="emit('close')"><X /></button>
      </header>
      <div class="para-body">
        <fieldset :disabled="readonly">
          <legend>纸张与页边距</legend>
          <div class="para-fields">
            <label
              >纸张大小
              <select v-model="paper" aria-label="纸张大小">
                <option value="A4">A4 (21.0 × 29.7 厘米)</option>
                <option value="A3">A3 (29.7 × 42.0 厘米)</option>
                <option value="A5">A5 (14.8 × 21.0 厘米)</option>
                <option value="Letter">Letter (21.59 × 27.94 厘米)</option>
                <option value="Legal">Legal 法定 (21.59 × 35.56 厘米)</option>
                <option value="Executive">Executive 行政 (18.41 × 26.67 厘米)</option>
                <option value="B5">B5 (17.6 × 25.0 厘米)</option>
                <option value="custom">自定义纸张尺寸</option>
              </select>
            </label>
            <label
              >纸张方向与分栏
              <div class="inline-pair">
                <select :value="landscape ? 'land' : 'port'" :disabled="paper === 'custom'" @change="landscape = ($event.target as HTMLSelectElement).value === 'land'">
                  <option value="port">纵向</option>
                  <option value="land">横向</option>
                </select>
                <select v-model="cols" aria-label="弹窗分栏">
                  <option value="1">1 栏</option>
                  <option value="2">2 栏</option>
                  <option value="3">3 栏</option>
                  <option value="left">偏左两栏</option>
                  <option value="right">偏右两栏</option>
                </select>
              </div>
            </label>
          </div>
          <div v-if="paper === 'custom'" class="para-fields">
            <label>自定义宽度 (cm)<input v-model.number="customWCm" type="number" step="0.01" min="10" max="60" aria-label="自定义宽度" /></label>
            <label>自定义高度 (cm)<input v-model.number="customHCm" type="number" step="0.01" min="11" max="60" aria-label="自定义高度" /></label>
          </div>
          <div v-if="cols !== '1'" class="para-fields">
            <label>栏间距 (cm)<input v-model.number="colGapCm" type="number" step="0.01" min="0.3" max="3.18" aria-label="栏间距" /></label>
            <label class="para-flag"><input v-model="colRule" type="checkbox" aria-label="栏间分隔线" />栏间分隔线</label>
          </div>
          <div class="preset-chips">
            <button v-for="m in marginPresets" :key="m.name" type="button"
              @click="applyPresetMargin(m.vertical, m.vertical, m.horizontal, m.horizontal)">{{ m.name }}</button>
          </div>
          <div class="para-fields margin-quad">
            <label>上边距 (cm)<input v-model.number="topCm" type="number" step="0.01" min="0.4" max="6.35" aria-label="上边距" /></label>
            <label>下边距 (cm)<input v-model.number="bottomCm" type="number" step="0.01" min="0.4" max="6.35" aria-label="下边距" /></label>
            <label>左边距 (cm)<input v-model.number="leftCm" type="number" step="0.01" min="0.4" max="6.35" aria-label="左边距" /></label>
            <label>右边距 (cm)<input v-model.number="rightCm" type="number" step="0.01" min="0.4" max="6.35" aria-label="右边距" /></label>
          </div>

          <h3>页眉、页脚与页面外观</h3>
          <div v-if="isExtraSec" class="para-fields">
            <label class="para-flag">
              <input v-model="linkHeader" type="checkbox" aria-label="链接到上一节" />链接到上一节页眉页脚
            </label>
            <label>本节页码格式
              <select v-model="secPageFormat" aria-label="本节页码格式">
                <option value="">沿用上一节</option>
                <option v-for="(lbl, k) in numberFormats" :key="k" :value="k">{{ lbl }}</option>
              </select>
            </label>
            <label>本节起始页码
              <input v-model="secPageStart" aria-label="本节起始页码" placeholder="留空表示续前节" maxlength="5" />
            </label>
          </div>
          <div v-else class="para-fields">
            <label class="para-flag">
              <input v-model="diffFirst" type="checkbox" aria-label="首页不同" />首页不同
            </label>
            <label class="para-flag">
              <input v-model="diffOddEven" type="checkbox" aria-label="奇偶页不同" />奇偶页不同
            </label>
          </div>
          <div class="para-fields">
            <label
              >{{ isExtraSec ? '本节页眉' : diffOddEven ? '奇数页页眉' : '页眉文字' }}
              <input
                v-model="header"
                :disabled="isExtraSec && linkHeader"
                placeholder="例如：项目计划书"
                :maxlength="200"
                @input="!isExtraSec && word.run('pageProp', 'header=' + header)"
              />
            </label>
            <label
              >{{ isExtraSec ? '本节页脚' : diffOddEven ? '奇数页页脚' : '页脚文字' }}
              <input
                v-model="footer"
                :disabled="isExtraSec && linkHeader"
                placeholder="例如：内部资料"
                :maxlength="200"
                @input="!isExtraSec && word.run('pageProp', 'footer=' + footer)"
              />
            </label>
            <template v-if="diffFirst">
              <label
                >首页页眉
                <input
                  v-model="headerFirst"
                  aria-label="首页页眉"
                  placeholder="封面或首页专属页眉（留空则隐藏）"
                  :maxlength="200"
                />
              </label>
              <label
                >首页页脚
                <input
                  v-model="footerFirst"
                  aria-label="首页页脚"
                  placeholder="首页专属页脚"
                  :maxlength="200"
                />
              </label>
            </template>
            <template v-if="diffOddEven">
              <label
                >偶数页页眉
                <input
                  v-model="headerEven"
                  aria-label="偶数页页眉"
                  placeholder="例如：第 X 章"
                  :maxlength="200"
                />
              </label>
              <label
                >偶数页页脚
                <input
                  v-model="footerEven"
                  aria-label="偶数页页脚"
                  placeholder="偶数页页脚文字"
                  :maxlength="200"
                />
              </label>
            </template>
            <label
              >页码位置
              <select v-model="pageNum" @change="word.run('pageProp', 'pageNum=' + pageNum)">
                <option value="">不显示</option>
                <option v-for="item in numberPositions" :key="item.value" :value="item.value">{{ item.label }}</option>
              </select>
            </label>
            <label
              >页面水印
              <input
                v-model="watermark"
                placeholder="例如：草稿 / 机密"
                :maxlength="40"
                @input="word.run('pageProp', 'watermark=' + watermark)"
              />
            </label>
          </div>
          <div class="preset-chips">
            <button
              v-for="wm in watermarkPresets"
              :key="wm || 'none'"
              type="button"
              :class="{ active: watermark === wm }"
              @click="((watermark = wm), word.run('pageProp', 'watermark=' + wm))"
            >
              {{ wm || '无水印' }}
            </button>
          </div>
          <div class="page-swatches">
            <span>纸张底色</span>
            <button
              v-for="[label, hex] in bgPresets"
              :key="label"
              type="button"
              :class="{ active: bg === hex }"
              :style="{ background: hex || '#ffffff' }"
              :title="label"
              @click="((bg = hex), word.run('pageProp', 'bg=' + hex))"
            >
              {{ label }}
            </button>
          </div>
        </fieldset>
      </div>
      <footer>
        <button type="submit" class="primary" :disabled="readonly">确定</button>
        <button type="button" @click="emit('close')">关闭</button>
      </footer>
    </form>
  </dialog>
</template>
