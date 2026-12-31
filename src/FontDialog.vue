<script setup lang="ts">
import { computed, onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import type { Styles } from './wordModel'
import { readonly } from './session'

const props = defineProps<{ initial: Styles }>()
const emit = defineEmits<{ apply: [patch: Styles]; close: [] }>()
const dialog = ref<HTMLDialogElement>()
const s = ref<Styles>({ ...props.initial })
const touched = new Set<string>()

const fontGroups = [
  { label: '主题字体', items: ['等线', '等线 Light'] },
  { label: '中文字体', items: ['宋体', '黑体', '微软雅黑', '楷体', '仿宋'] },
  { label: '西文字体', items: ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Consolas'] },
]
const sizes = [
  ['初号 (42)', '42'],
  ['小初 (36)', '36'],
  ['一号 (26)', '26'],
  ['二号 (22)', '22'],
  ['三号 (16)', '16'],
  ['四号 (14)', '14'],
  ['小四 (12)', '12'],
  ['五号 (10.5)', '10.5'],
  ['小五 (9)', '9'],
  ['8', '8'],
  ['11', '11'],
  ['18', '18'],
  ['24', '24'],
  ['28', '28'],
  ['32', '32'],
  ['48', '48'],
]

function set(k: string, value: string) {
  s.value[k] = value
  touched.add(k)
}
function toggleFlag(k: 'bold' | 'italic' | 'underline' | 'strike') {
  set(k, s.value[k] === '1' ? '' : '1')
}
function toggleScript(v: 'sup' | 'sub') {
  set('script', s.value.script === v ? '' : v)
}
function apply() {
  if (readonly.value) return
  const patch: Styles = {}
  for (const k of touched) {
    if (s.value[k] !== props.initial[k]) patch[k] = s.value[k] || ''
  }
  emit('apply', patch)
}
const previewStyle = computed(() => ({
  fontFamily: s.value.font || '等线',
  fontSize: Math.min(34, Number(s.value.size) || 14) + 'pt',
  fontWeight: s.value.bold === '1' ? 'bold' : 'normal',
  fontStyle: s.value.italic === '1' ? 'italic' : 'normal',
  textDecoration: [s.value.underline === '1' ? 'underline' : '', s.value.strike === '1' ? 'line-through' : '']
    .filter(Boolean)
    .join(' '),
  color: s.value.color || '#111111',
  backgroundColor: s.value.fill || 'transparent',
  verticalAlign: s.value.script === 'sup' ? 'super' : s.value.script === 'sub' ? 'sub' : 'baseline',
}))

onMounted(() => dialog.value?.showModal())
</script>
<template>
  <dialog
    ref="dialog"
    class="paragraph-dialog font-dialog"
    aria-labelledby="font-dialog-title"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="apply">
      <header>
        <h2 id="font-dialog-title">字体</h2>
        <button type="button" aria-label="关闭字体设置" @click="emit('close')"><X /></button>
      </header>
      <div class="para-body">
        <fieldset :disabled="readonly">
          <div class="para-fields">
            <label
              >字体
              <select :value="s.font || '等线'" @change="set('font', ($event.target as HTMLSelectElement).value)">
                <optgroup v-for="g in fontGroups" :key="g.label" :label="g.label">
                  <option v-for="f in g.items" :key="f" :value="f" :style="{ fontFamily: f }">{{ f }}</option>
                </optgroup>
              </select>
            </label>
            <label
              >字号
              <select :value="s.size || '10.5'" @change="set('size', ($event.target as HTMLSelectElement).value)">
                <option v-for="[label, val] in sizes" :key="val" :value="val">{{ label }}</option>
              </select>
            </label>
            <label
              >字体颜色
              <div class="color-row">
                <input
                  type="color"
                  :value="s.color || '#111111'"
                  @input="set('color', ($event.target as HTMLInputElement).value)"
                />
                <button type="button" @click="set('color', '')">自动</button>
              </div>
            </label>
            <label
              >突出显示
              <div class="color-row">
                <input
                  type="color"
                  :value="s.fill || '#fff28a'"
                  @input="set('fill', ($event.target as HTMLInputElement).value)"
                />
                <button type="button" @click="set('fill', '')">无色</button>
              </div>
            </label>
          </div>
          <h3>效果</h3>
          <div class="font-flags">
            <label class="para-flag"
              ><input type="checkbox" :checked="s.bold === '1'" @change="toggleFlag('bold')" />加粗</label
            >
            <label class="para-flag"
              ><input type="checkbox" :checked="s.italic === '1'" @change="toggleFlag('italic')" />斜体</label
            >
            <label class="para-flag"
              ><input type="checkbox" :checked="s.underline === '1'" @change="toggleFlag('underline')" />下划线</label
            >
            <label class="para-flag"
              ><input type="checkbox" :checked="s.strike === '1'" @change="toggleFlag('strike')" />删除线</label
            >
            <label class="para-flag"
              ><input type="checkbox" :checked="s.script === 'sup'" @change="toggleScript('sup')" />上标</label
            >
            <label class="para-flag"
              ><input type="checkbox" :checked="s.script === 'sub'" @change="toggleScript('sub')" />下标</label
            >
          </div>
        </fieldset>
        <h3>预览</h3>
        <div class="para-sample font-sample">
          <span :style="previewStyle">Core Office 字体预览 AaBbCc 123</span>
        </div>
      </div>
      <footer>
        <button type="submit" class="primary" :disabled="readonly">确定</button>
        <button type="button" @click="emit('close')">取消</button>
      </footer>
    </form>
  </dialog>
</template>
