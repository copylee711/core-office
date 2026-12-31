<script lang="ts">
export type SlideMaster = {
  titleFont?: string
  bodyFont?: string
  titleColor?: string
  bodyColor?: string
  accentColor?: string
  defaultBg?: string
  logoText?: string
}

export type SlideTableShape = {
  id: string
  kind: 'table'
  x: number
  y: number
  w: number
  h: number
  fill: string
  color?: string
  fontSize?: number
  text: string
  rows: string[][]
  headerRow?: boolean
  rot?: number
  locked?: boolean
  groupId?: string
}

export const DEFAULT_SLIDE_MASTER: Required<SlideMaster> = {
  titleFont: '等线',
  bodyFont: '等线',
  titleColor: '#1f2937',
  bodyColor: '#334155',
  accentColor: '#446995',
  defaultBg: '#ffffff',
  logoText: '',
}
</script>

<script setup lang="ts">
import { computed } from 'vue'
import { Plus, Minus, RotateCcw, Table2, Palette } from '@lucide/vue'

const props = defineProps<{
  mode: 'master' | 'table'
  readonly?: boolean
  master?: SlideMaster
  tableShape?: SlideTableShape | null
}>()

const emit = defineEmits<{
  'update:master': [value: SlideMaster]
  'reset:master': []
  close: []
  'update:table': [patch: Partial<SlideTableShape>]
}>()

const FONT_OPTIONS = [
  '等线',
  '微软雅黑',
  '黑体',
  '宋体',
  '楷体',
  'Calibri',
  'Arial',
  'Times New Roman',
]

const TABLE_FILL_PRESETS = ['#446995', '#1e4e79', '#107c41', '#c43e1c', '#6d28d9', '#334155']

const currentMaster = computed<SlideMaster>(() => props.master || {})

function patchMaster<K extends keyof SlideMaster>(key: K, raw: string) {
  if (props.readonly) return
  const next: SlideMaster = { ...currentMaster.value }
  const val = key === 'logoText' ? raw.slice(0, 60) : raw.trim()
  if (val) {
    next[key] = val
  } else {
    delete next[key]
  }
  emit('update:master', next)
}

function resetMaster() {
  if (props.readonly) return
  emit('update:master', {})
  emit('reset:master')
}

const tableRows = computed<string[][]>(() => {
  const rows = props.tableShape?.rows
  if (Array.isArray(rows) && rows.length) return rows
  return [
    ['列 1', '列 2', '列 3'],
    ['', '', ''],
    ['', '', ''],
  ]
})

const rowCount = computed(() => tableRows.value.length)
const colCount = computed(() => Math.max(1, tableRows.value[0]?.length || 1))
const tableDisabled = computed(() => Boolean(props.readonly || props.tableShape?.locked))

function addRow() {
  if (tableDisabled.value || !props.tableShape || rowCount.value >= 10) return
  const nextRows = [...tableRows.value.map((r) => [...r]), Array.from({ length: colCount.value }, () => '')]
  const nextH = Math.min(500, Math.max(props.tableShape.h, nextRows.length * 36))
  emit('update:table', { rows: nextRows, h: nextH })
}

function removeRow() {
  if (tableDisabled.value || !props.tableShape || rowCount.value <= 1) return
  const nextRows = tableRows.value.slice(0, -1).map((r) => [...r])
  emit('update:table', { rows: nextRows })
}

function addCol() {
  if (tableDisabled.value || !props.tableShape || colCount.value >= 8) return
  const nextRows = tableRows.value.map((r, idx) => [...r, idx === 0 ? `列 ${colCount.value + 1}` : ''])
  const nextW = Math.min(900, Math.max(props.tableShape.w, (colCount.value + 1) * 90))
  emit('update:table', { rows: nextRows, w: nextW })
}

function removeCol() {
  if (tableDisabled.value || !props.tableShape || colCount.value <= 1) return
  const nextRows = tableRows.value.map((r) => r.slice(0, -1))
  emit('update:table', { rows: nextRows })
}

function toggleHeaderRow(checked: boolean) {
  if (tableDisabled.value || !props.tableShape) return
  emit('update:table', { headerRow: checked })
}

function setHeaderFill(color: string) {
  if (tableDisabled.value || !props.tableShape) return
  if (/^#[0-9a-fA-F]{6}$/.test(color)) {
    emit('update:table', { fill: color.toLowerCase() })
  }
}
</script>

<template>
  <section v-if="mode === 'master'" class="ppt-tools ppt-master-panel" aria-label="幻灯片母版设置">
    <div
      class="master-preview"
      :style="{
        background: currentMaster.defaultBg || DEFAULT_SLIDE_MASTER.defaultBg,
        borderTopColor: currentMaster.accentColor || DEFAULT_SLIDE_MASTER.accentColor,
      }"
    >
      <div
        class="preview-title"
        :style="{
          fontFamily: currentMaster.titleFont || DEFAULT_SLIDE_MASTER.titleFont,
          color: currentMaster.titleColor || DEFAULT_SLIDE_MASTER.titleColor,
        }"
      >
        母版标题样式
      </div>
      <div
        class="preview-body"
        :style="{
          fontFamily: currentMaster.bodyFont || DEFAULT_SLIDE_MASTER.bodyFont,
          color: currentMaster.bodyColor || DEFAULT_SLIDE_MASTER.bodyColor,
        }"
      >
        母版正文默认字体与配色预览
      </div>
      <div
        v-if="currentMaster.logoText"
        class="preview-logo"
        :style="{ color: currentMaster.accentColor || DEFAULT_SLIDE_MASTER.accentColor }"
      >
        {{ currentMaster.logoText }}
      </div>
    </div>

    <div class="tool-group">
      <div class="tool-heading"><Palette :size="14" />字体与版式默认</div>
      <label class="tool-field">
        <span>标题字体</span>
        <select
          aria-label="母版标题字体"
          :disabled="readonly"
          :value="currentMaster.titleFont || ''"
          @change="patchMaster('titleFont', ($event.target as HTMLSelectElement).value)"
        >
          <option value="">默认（跟随主题）</option>
          <option v-for="f in FONT_OPTIONS" :key="f" :value="f">{{ f }}</option>
        </select>
      </label>
      <label class="tool-field">
        <span>正文字体</span>
        <select
          aria-label="母版正文字体"
          :disabled="readonly"
          :value="currentMaster.bodyFont || ''"
          @change="patchMaster('bodyFont', ($event.target as HTMLSelectElement).value)"
        >
          <option value="">默认（跟随主题）</option>
          <option v-for="f in FONT_OPTIONS" :key="f" :value="f">{{ f }}</option>
        </select>
      </label>
    </div>

    <div class="tool-group">
      <div class="tool-heading">母版色彩</div>
      <div class="color-grid">
        <label class="color-field">
          <span>标题颜色</span>
          <div class="color-row">
            <input
              type="color"
              aria-label="母版标题颜色"
              :disabled="readonly"
              :value="currentMaster.titleColor || DEFAULT_SLIDE_MASTER.titleColor"
              @input="patchMaster('titleColor', ($event.target as HTMLInputElement).value)"
              @change="patchMaster('titleColor', ($event.target as HTMLInputElement).value)"
            />
            <code>{{ currentMaster.titleColor || '默认' }}</code>
          </div>
        </label>
        <label class="color-field">
          <span>正文颜色</span>
          <div class="color-row">
            <input
              type="color"
              aria-label="母版正文颜色"
              :disabled="readonly"
              :value="currentMaster.bodyColor || DEFAULT_SLIDE_MASTER.bodyColor"
              @input="patchMaster('bodyColor', ($event.target as HTMLInputElement).value)"
              @change="patchMaster('bodyColor', ($event.target as HTMLInputElement).value)"
            />
            <code>{{ currentMaster.bodyColor || '默认' }}</code>
          </div>
        </label>
        <label class="color-field">
          <span>强调色</span>
          <div class="color-row">
            <input
              type="color"
              aria-label="母版强调色"
              :disabled="readonly"
              :value="currentMaster.accentColor || DEFAULT_SLIDE_MASTER.accentColor"
              @input="patchMaster('accentColor', ($event.target as HTMLInputElement).value)"
              @change="patchMaster('accentColor', ($event.target as HTMLInputElement).value)"
            />
            <code>{{ currentMaster.accentColor || '默认' }}</code>
          </div>
        </label>
        <label class="color-field">
          <span>默认背景</span>
          <div class="color-row">
            <input
              type="color"
              aria-label="母版默认背景色"
              :disabled="readonly"
              :value="currentMaster.defaultBg || DEFAULT_SLIDE_MASTER.defaultBg"
              @input="patchMaster('defaultBg', ($event.target as HTMLInputElement).value)"
              @change="patchMaster('defaultBg', ($event.target as HTMLInputElement).value)"
            />
            <code>{{ currentMaster.defaultBg || '默认' }}</code>
          </div>
        </label>
      </div>
    </div>

    <div class="tool-group">
      <label class="tool-field">
        <span>全局徽标文本</span>
        <input
          type="text"
          aria-label="母版徽标文本"
          maxlength="60"
          placeholder="例如：核心办公 · 内部资料"
          :disabled="readonly"
          :value="currentMaster.logoText || ''"
          @input="patchMaster('logoText', ($event.target as HTMLInputElement).value)"
        />
      </label>
      <p class="tool-hint">母版设置会应用于全部幻灯片（未单独设置背景或字色的页面自动继承），并随 .pptx 导出保存。</p>
    </div>

    <div class="tool-actions">
      <button type="button" class="reset-btn" :disabled="readonly" @click="resetMaster">
        <RotateCcw :size="14" />重置默认
      </button>
    </div>
  </section>

  <section v-else-if="mode === 'table' && tableShape" class="ppt-tools ppt-table-panel" aria-label="幻灯片表格设置">
    <div class="tool-heading">
      <Table2 :size="14" />幻灯片表格（{{ rowCount }} 行 × {{ colCount }} 列）
    </div>
    <div class="tool-btn-grid">
      <button type="button" :disabled="tableDisabled || rowCount >= 10" @click="addRow">
        <Plus :size="13" />添加行
      </button>
      <button type="button" :disabled="tableDisabled || rowCount <= 1" @click="removeRow">
        <Minus :size="13" />删除行
      </button>
      <button type="button" :disabled="tableDisabled || colCount >= 8" @click="addCol">
        <Plus :size="13" />添加列
      </button>
      <button type="button" :disabled="tableDisabled || colCount <= 1" @click="removeCol">
        <Minus :size="13" />删除列
      </button>
    </div>

    <label class="tool-check">
      <input
        type="checkbox"
        aria-label="首行强调"
        :disabled="tableDisabled"
        :checked="Boolean(tableShape.headerRow)"
        @change="toggleHeaderRow(($event.target as HTMLInputElement).checked)"
      />
      <span>首行强调（标题行底纹）</span>
    </label>

    <div class="tool-field">
      <span>表头填充色</span>
      <div class="color-row">
        <input
          type="color"
          aria-label="表头填充色"
          :disabled="tableDisabled"
          :value="tableShape.fill || '#446995'"
          @input="setHeaderFill(($event.target as HTMLInputElement).value)"
          @change="setHeaderFill(($event.target as HTMLInputElement).value)"
        />
        <div class="swatch-row">
          <button
            v-for="c in TABLE_FILL_PRESETS"
            :key="c"
            type="button"
            class="swatch-dot"
            :class="{ active: (tableShape.fill || '#446995').toLowerCase() === c }"
            :style="{ background: c }"
            :title="c"
            :aria-label="'表头颜色 ' + c"
            :disabled="tableDisabled"
            @click="setHeaderFill(c)"
          ></button>
        </div>
      </div>
    </div>
  </section>
</template>

<style scoped>
.ppt-tools {
  display: flex;
  flex-direction: column;
  gap: 10px;
  font-size: 12.5px;
  color: var(--ink, #1f2937);
}

.master-preview {
  position: relative;
  border: 1px solid var(--line, #d1d5db);
  border-top: 4px solid #446995;
  border-radius: 6px;
  padding: 10px 12px 22px;
  min-height: 76px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.preview-title {
  font-size: 14px;
  font-weight: 700;
  line-height: 1.3;
}

.preview-body {
  font-size: 11.5px;
  line-height: 1.4;
}

.preview-logo {
  position: absolute;
  right: 8px;
  bottom: 5px;
  font-size: 10.5px;
  font-weight: 600;
  opacity: 0.88;
}

.tool-group {
  display: flex;
  flex-direction: column;
  gap: 7px;
  padding-top: 6px;
  border-top: 1px solid var(--line, #e5e7eb);
}

.tool-heading {
  display: flex;
  align-items: center;
  gap: 5px;
  font-size: 12px;
  font-weight: 600;
  color: var(--muted, #475569);
}

.tool-field {
  display: flex;
  flex-direction: column;
  gap: 4px;
  font-size: 12px;
}

.tool-field select,
.tool-field input[type='text'] {
  width: 100%;
  box-sizing: border-box;
  padding: 5px 8px;
  border: 1px solid var(--line, #cbd5e1);
  border-radius: 5px;
  background: var(--surface, #ffffff);
  color: var(--ink, #1f2937);
  font-size: 12px;
}

.color-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 8px;
}

.color-field {
  display: flex;
  flex-direction: column;
  gap: 3px;
  font-size: 11.5px;
}

.color-row {
  display: flex;
  align-items: center;
  gap: 6px;
}

.color-row input[type='color'] {
  width: 28px;
  height: 24px;
  padding: 1px;
  border: 1px solid var(--line, #cbd5e1);
  border-radius: 4px;
  background: transparent;
  cursor: pointer;
}

.color-row code {
  font-size: 11px;
  color: var(--muted, #64748b);
}

.tool-hint {
  margin: 0;
  font-size: 11px;
  line-height: 1.45;
  color: var(--muted, #64748b);
}

.tool-actions {
  display: flex;
  justify-content: flex-end;
  padding-top: 6px;
  border-top: 1px solid var(--line, #e5e7eb);
}

.reset-btn,
.tool-btn-grid button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  padding: 5px 9px;
  border: 1px solid var(--line, #cbd5e1);
  border-radius: 5px;
  background: var(--surface, #ffffff);
  color: var(--ink, #1f2937);
  font-size: 12px;
  cursor: pointer;
}

.reset-btn:hover:not(:disabled),
.tool-btn-grid button:hover:not(:disabled) {
  background: var(--hover, #f1f5f9);
}

.reset-btn:disabled,
.tool-btn-grid button:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

.tool-btn-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 6px;
}

.tool-check {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  cursor: pointer;
}

.swatch-row {
  display: flex;
  align-items: center;
  gap: 5px;
  flex-wrap: wrap;
}

.swatch-dot {
  width: 18px;
  height: 18px;
  border-radius: 50%;
  border: 2px solid transparent;
  padding: 0;
  cursor: pointer;
}

.swatch-dot.active {
  border-color: var(--ink, #0f172a);
  box-shadow: 0 0 0 1px #ffffff inset;
}
</style>
