<script setup lang="ts">
import { onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import { readonly } from './session'

export type TabStop = { pos: number; align: 'left' | 'center' | 'right' | 'decimal'; leader: 'none' | 'dot' | 'dash' | 'line' }

const props = defineProps<{ initialTabs: string; defaultStopPx: number }>()
const emit = defineEmits<{ apply: [tabs: string, defaultStopPx: number]; close: [] }>()
const dialog = ref<HTMLDialogElement>()

const pxToCm = (px: number) => Number(((px * 2.54) / 96).toFixed(2))
const cmToPx = (cm: number) => Math.max(16, Math.min(900, Math.round((cm * 96) / 2.54)))

function parseTabs(raw: string): TabStop[] {
  if (!raw) return []
  return raw
    .split(';')
    .map((s) => {
      const [pos, align, leader] = s.split(':')
      return {
        pos: Number(pos) || 48,
        align: (['left', 'center', 'right', 'decimal'].includes(align) ? align : 'left') as TabStop['align'],
        leader: (['none', 'dot', 'dash', 'line'].includes(leader) ? leader : 'none') as TabStop['leader'],
      }
    })
    .sort((a, b) => a.pos - b.pos)
}

const stops = ref<TabStop[]>(parseTabs(props.initialTabs))
const selected = ref<number>(stops.value[0]?.pos ?? -1)
const posCm = ref<number>(stops.value[0] ? pxToCm(stops.value[0].pos) : 2.5)
const align = ref<TabStop['align']>(stops.value[0]?.align ?? 'left')
const leader = ref<TabStop['leader']>(stops.value[0]?.leader ?? 'none')
const defaultCm = ref<number>(pxToCm(props.defaultStopPx || 48))

function pickStop(s: TabStop) {
  selected.value = s.pos
  posCm.value = pxToCm(s.pos)
  align.value = s.align
  leader.value = s.leader
}

function setStop() {
  if (readonly.value) return
  const pos = cmToPx(Number(posCm.value) || 0)
  const rest = stops.value.filter((s) => Math.abs(s.pos - pos) > 2)
  if (rest.length >= 12) return
  rest.push({ pos, align: align.value, leader: leader.value })
  rest.sort((a, b) => a.pos - b.pos)
  stops.value = rest
  selected.value = pos
}

function removeSelected() {
  if (readonly.value || selected.value < 0) return
  stops.value = stops.value.filter((s) => s.pos !== selected.value)
  selected.value = stops.value[0]?.pos ?? -1
}

function clearAll() {
  if (readonly.value) return
  stops.value = []
  selected.value = -1
}

function submit() {
  if (readonly.value) return
  const encoded = stops.value.map((s) => `${s.pos}:${s.align}:${s.leader}`).join(';')
  const defPx = Math.max(16, Math.min(240, Math.round(((Number(defaultCm.value) || 1.27) * 96) / 2.54)))
  emit('apply', encoded, defPx)
}

const alignLabels: Record<TabStop['align'], string> = {
  left: '左对齐',
  center: '居中',
  right: '右对齐',
  decimal: '小数点对齐',
}
const leaderLabels: Record<TabStop['leader'], string> = {
  none: '无',
  dot: '点线 (……)',
  dash: '虚线 (----)',
  line: '下划线 (____)',
}
onMounted(() => dialog.value?.showModal())
</script>
<template>
  <dialog
    ref="dialog"
    class="paragraph-dialog tabs-dialog"
    aria-labelledby="tabs-title"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="submit">
      <header>
        <h2 id="tabs-title">制表位</h2>
        <button type="button" aria-label="关闭制表位" @click="emit('close')"><X /></button>
      </header>
      <div class="para-body">
        <fieldset :disabled="readonly">
          <div class="para-fields">
            <label
              >制表位位置 (厘米)
              <input v-model.number="posCm" type="number" step="0.01" min="0.4" max="23.8" aria-label="制表位位置" />
            </label>
            <label
              >默认制表位 (厘米)
              <input
                v-model.number="defaultCm"
                type="number"
                step="0.01"
                min="0.4"
                max="6.35"
                aria-label="默认制表位"
              />
            </label>
          </div>
          <div class="tabs-list" role="listbox" aria-label="已设置制表位">
            <p v-if="!stops.length" class="tabs-empty">暂无自定义制表位</p>
            <button
              v-for="s in stops"
              :key="s.pos"
              type="button"
              role="option"
              :aria-selected="selected === s.pos"
              :class="{ active: selected === s.pos }"
              @click="pickStop(s)"
            >
              {{ pxToCm(s.pos) }} 厘米 · {{ alignLabels[s.align] }} · {{ leaderLabels[s.leader] }}
            </button>
          </div>
          <div class="para-fields">
            <label
              >对齐方式
              <select v-model="align" aria-label="制表位对齐">
                <option v-for="(lbl, k) in alignLabels" :key="k" :value="k">{{ lbl }}</option>
              </select>
            </label>
            <label
              >前导符
              <select v-model="leader" aria-label="制表位前导符">
                <option v-for="(lbl, k) in leaderLabels" :key="k" :value="k">{{ lbl }}</option>
              </select>
            </label>
          </div>
          <div class="preset-chips">
            <button type="button" :disabled="readonly" @click="setStop">设置</button>
            <button type="button" :disabled="readonly || selected < 0" @click="removeSelected">清除</button>
            <button type="button" :disabled="readonly || !stops.length" @click="clearAll">全部清除</button>
          </div>
        </fieldset>
      </div>
      <footer>
        <button type="submit" class="primary" :disabled="readonly">确定</button>
        <button type="button" @click="emit('close')">取消</button>
      </footer>
    </form>
  </dialog>
</template>
<style scoped>
.tabs-list {
  display: grid;
  gap: 4px;
  max-height: 112px;
  overflow: auto;
  border: 1px solid var(--edge, #d5dbe3);
  border-radius: 4px;
  padding: 6px;
  margin: 8px 0;
  background: var(--surface, #fff);
}
.tabs-list button {
  text-align: left;
  padding: 4px 8px;
  border-radius: 3px;
  font-size: 12px;
}
.tabs-list button.active {
  background: #e8f1fb;
  color: #185abd;
  font-weight: 600;
}
.tabs-empty {
  margin: 4px;
  font-size: 12px;
  color: #6b7280;
}
</style>
