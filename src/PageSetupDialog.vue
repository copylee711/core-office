<script setup lang="ts">
import {positions as numberPositions} from "./pageNumbers"
import { onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import { marginPresets } from './wordModel'
import { word } from './word'
import { readonly } from './session'

const emit = defineEmits<{ close: [] }>()
const dialog = ref<HTMLDialogElement>()

const top = ref(word.layout.top)
const bottom = ref(word.layout.bottom)
const left = ref(word.layout.left)
const right = ref(word.layout.right)
const header = ref(word.layout.header || '')
const footer = ref(word.layout.footer || '')
const pageNum = ref(word.layout.pageNum || '')
const watermark = ref(word.layout.watermark || '')
const bg = ref(word.layout.bg || '')
const cols = ref(word.layout.cols || '1')

const paperName = () => {
  const { w, h } = word.layout
  const min = Math.min(w, h)
  const max = Math.max(w, h)
  if (min === 1123 && max === 1587) return 'A3'
  if (min === 559) return 'A5'
  if (min === 816) return 'Letter'
  if (min === 665) return 'B5'
  return 'A4'
}
const paper = ref(paperName())
const landscape = ref(word.layout.w > word.layout.h)

const bgPresets = [
  ['纯白', ''],
  ['护眼绿', '#e3edcd'],
  ['羊皮黄', '#faf3e0'],
  ['淡雅蓝', '#e8f1fb'],
  ['浅灰', '#f3f4f6'],
]
const watermarkPresets = ['', '草稿', '机密', '内部资料', '严禁复制']

function applyPresetMargin(t: number, b: number, l: number, r: number) {
  top.value = t
  bottom.value = b
  left.value = l
  right.value = r
}

function applyAll(closeAfter = true) {
  if (!readonly.value) {
    if (paper.value !== paperName()) word.run('paper', paper.value)
    if (landscape.value !== word.layout.w > word.layout.h) word.run('orientation', '')
    word.run('pageMargins', `${top.value},${bottom.value},${left.value},${right.value}`)
    word.run('pageProp', 'cols=' + cols.value)
    word.run('pageProp', 'header=' + header.value)
    word.run('pageProp', 'footer=' + footer.value)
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
        <h2 id="page-setup-title">页面设置</h2>
        <button type="button" aria-label="关闭页面设置" @click="emit('close')"><X /></button>
      </header>
      <div class="para-body">
        <fieldset :disabled="readonly">
          <legend>纸张与页边距</legend>
          <div class="para-fields">
            <label
              >纸张大小
              <select v-model="paper">
                <option value="A4">A4 (210 × 297 mm)</option>
                <option value="A3">A3 (297 × 420 mm)</option>
                <option value="A5">A5 (148 × 210 mm)</option>
                <option value="Letter">Letter (216 × 279 mm)</option>
                <option value="B5">B5 (176 × 250 mm)</option>
              </select>
            </label>
            <label
              >纸张方向与分栏
              <div class="inline-pair">
                <select :value="landscape ? 'land' : 'port'" @change="landscape = ($event.target as HTMLSelectElement).value === 'land'">
                  <option value="port">纵向</option>
                  <option value="land">横向</option>
                </select>
                <select v-model="cols" aria-label="弹窗分栏">
                  <option value="1">1 栏</option>
                  <option value="2">2 栏</option>
                  <option value="3">3 栏</option>
                </select>
              </div>
            </label>
          </div>
          <div class="preset-chips">
            <button v-for="m in marginPresets" :key="m.name" type="button"
              @click="applyPresetMargin(m.vertical, m.vertical, m.horizontal, m.horizontal)">{{ m.name }}</button>
          </div>
          <div class="para-fields margin-quad">
            <label>上边距 (px)<input v-model.number="top" type="number" min="16" max="240" /></label>
            <label>下边距 (px)<input v-model.number="bottom" type="number" min="16" max="240" /></label>
            <label>左边距 (px)<input v-model.number="left" type="number" min="16" max="240" /></label>
            <label>右边距 (px)<input v-model.number="right" type="number" min="16" max="240" /></label>
          </div>

          <h3>页眉、页脚与页面外观</h3>
          <div class="para-fields">
            <label
              >页眉文字
              <input
                v-model="header"
                placeholder="例如：项目计划书"
                :maxlength="200"
                @input="word.run('pageProp', 'header=' + header)"
              />
            </label>
            <label
              >页脚文字
              <input
                v-model="footer"
                placeholder="例如：内部资料"
                :maxlength="200"
                @input="word.run('pageProp', 'footer=' + footer)"
              />
            </label>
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
