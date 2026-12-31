<script setup lang="ts">
import { computed, ref, watchEffect, nextTick, onMounted } from 'vue'
import { X, BookOpenText, Sigma, Trash2, Undo2, Redo2 } from '@lucide/vue'
import { findMathSlots, linearMath, parseMath, renderMath } from './equation'
import { readonly } from './session'
import { word } from './word'

const props = defineProps<{ tool: string; initial: string; sources: string[]; stale: boolean }>()
const emit = defineEmits<{ close: []; apply: [key: string, value: string] }>()
const line = ref(props.tool === 'math' && props.initial ? linearMath(props.initial) : '')
const fields = ref<string[]>(
  props.tool === 'cite' && props.initial ? JSON.parse(props.initial) : ['', '', '', ''],
)
const allCopies = ref(false)
const tab = ref('结构')
const input = ref<HTMLInputElement>()
const preview = ref<HTMLElement>()

// Local equation undo/redo stack (ephemeral inside tool dialog)
const undoStack = ref<string[]>([])
const redoStack = ref<string[]>([])
function pushHistory(prev: string) {
  if (undoStack.value.at(-1) === prev) return
  undoStack.value.push(prev)
  if (undoStack.value.length > 50) undoStack.value.shift()
  redoStack.value = []
}
function mathUndo() {
  const prev = undoStack.value.pop()
  if (prev === undefined) return
  redoStack.value.push(line.value)
  line.value = prev
}
function mathRedo() {
  const next = redoStack.value.pop()
  if (next === undefined) return
  undoStack.value.push(line.value)
  line.value = next
}

// Separate recent symbols & recent structures persisted in localStorage
function loadRecent(key: string): string[] {
  try {
    const raw = JSON.parse(localStorage.getItem(key) || '[]')
    return Array.isArray(raw) ? raw.filter((x) => typeof x === 'string').slice(0, 16) : []
  } catch {
    return []
  }
}
const recentStructs = ref<string[]>(loadRecent('core-office-recent-math-structs'))
const recentSyms = ref<string[]>(loadRecent('core-office-recent-math-syms'))
function recordRecent(code: string, isSymbol: boolean) {
  const target = isSymbol ? recentSyms : recentStructs
  const key = isSymbol ? 'core-office-recent-math-syms' : 'core-office-recent-math-structs'
  target.value = [code, ...target.value.filter((s) => s !== code)].slice(0, 16)
  try {
    localStorage.setItem(key, JSON.stringify(target.value))
  } catch {}
}

type StructItem = { label: string; preview: string; insert: string }
const structureGroups: { name: string; items: StructItem[] }[] = [
  {
    name: '上下标',
    items: [
      { label: '上标', preview: '\\sup{x}{2}', insert: '\\sup{}{}' },
      { label: '下标', preview: '\\sub{x}{i}', insert: '\\sub{}{}' },
      { label: '上下标', preview: '\\scripts{x}{i}{2}', insert: '\\scripts{}{}{}' },
      { label: '左上下标', preview: '\\prescript{a}{b}{X}', insert: '\\prescript{}{}{}' },
    ],
  },
  {
    name: '分数',
    items: [
      { label: '竖式分数', preview: '\\frac{a}{b}', insert: '\\frac{}{}' },
      { label: '斜式分数', preview: '\\sfrac{a}{b}', insert: '\\sfrac{}{}' },
      { label: '线性分数', preview: '\\lfrac{a}{b}', insert: '\\lfrac{}{}' },
      { label: '嵌套分式', preview: '\\frac{1}{1+\\frac{1}{x}}', insert: '\\frac{1}{1+\\frac{}{}}' },
    ],
  },
  {
    name: '括号',
    items: [
      { label: '圆括号', preview: '\\paren{x}', insert: '\\paren{}' },
      { label: '方括号', preview: '\\brack{x}', insert: '\\brack{}' },
      { label: '大括号', preview: '\\brace{x}', insert: '\\brace{}' },
      { label: '尖括号', preview: '\\angle{x}', insert: '\\angle{}' },
      { label: '绝对值', preview: '\\abs{x}', insert: '\\abs{}' },
      { label: '范数', preview: '\\norm{x}', insert: '\\norm{}' },
    ],
  },
  {
    name: '根式',
    items: [
      { label: '平方根', preview: '\\sqrt{x}', insert: '\\sqrt{}' },
      { label: '任意次根', preview: '\\root{n}{x}', insert: '\\root{}{}' },
      { label: '立方根', preview: '\\root{3}{x}', insert: '\\root{3}{}' },
    ],
  },
  {
    name: '突出',
    items: [
      { label: '单点', preview: '\\dot{x}', insert: '\\dot{}' },
      { label: '双点', preview: '\\ddot{x}', insert: '\\ddot{}' },
      { label: '尖帽', preview: '\\hat{x}', insert: '\\hat{}' },
      { label: '向量', preview: '\\vec{a}', insert: '\\vec{}' },
      { label: '波浪线', preview: '\\tilde{x}', insert: '\\tilde{}' },
      { label: '顶线', preview: '\\overline{AB}', insert: '\\overline{}' },
      { label: '底线', preview: '\\underline{x}', insert: '\\underline{}' },
    ],
  },
  {
    name: '大型运算符',
    items: [
      { label: '求和', preview: '\\sum{i=1}{n}{\\sub{x}{i}}', insert: '\\sum{}{}{}' },
      { label: '连乘', preview: '\\prod{i=1}{n}{\\sub{a}{i}}', insert: '\\prod{}{}{}' },
      { label: '余积', preview: '\\coprod{i=1}{n}{\\sub{A}{i}}', insert: '\\coprod{}{}{}' },
      { label: '并集', preview: '\\union{i=1}{n}{\\sub{A}{i}}', insert: '\\union{}{}{}' },
      { label: '交集', preview: '\\inter{i=1}{n}{\\sub{A}{i}}', insert: '\\inter{}{}{}' },
    ],
  },
  {
    name: '函数',
    items: [
      { label: '正弦', preview: '\\func{sin}{x}', insert: '\\func{sin}{}' },
      { label: '余弦', preview: '\\func{cos}{x}', insert: '\\func{cos}{}' },
      { label: '正切', preview: '\\func{tan}{x}', insert: '\\func{tan}{}' },
      { label: '余切', preview: '\\func{cot}{x}', insert: '\\func{cot}{}' },
      { label: '反正弦', preview: '\\func{arcsin}{x}', insert: '\\func{arcsin}{}' },
      { label: '双曲正弦', preview: '\\func{sinh}{x}', insert: '\\func{sinh}{}' },
    ],
  },
  {
    name: '积分',
    items: [
      { label: '定积分', preview: '\\int{a}{b}{f(x) dx}', insert: '\\int{}{}{}' },
      { label: '二重积分', preview: '\\iint{D}{}{f(x,y) dσ}', insert: '\\iint{}{}{}' },
      { label: '三重积分', preview: '\\iiint{Ω}{}{f dV}', insert: '\\iiint{}{}{}' },
      { label: '环路积分', preview: '\\oint{C}{}{F·dr}', insert: '\\oint{}{}{}' },
    ],
  },
  {
    name: '极限和对数',
    items: [
      { label: '极限', preview: '\\limlow{lim}{x→∞}f(x)', insert: '\\limlow{lim}{}' },
      { label: '带底对数', preview: '\\func{\\sub{log}{a}}{x}', insert: '\\func{\\sub{log}{}}{}' },
      { label: '常用对数', preview: '\\func{log}{x}', insert: '\\func{log}{}' },
      { label: '自然对数', preview: '\\func{ln}{x}', insert: '\\func{ln}{}' },
      { label: '最小值', preview: '\\limlow{min}{x∈S}f(x)', insert: '\\limlow{min}{}' },
      { label: '最大值', preview: '\\limlow{max}{x∈S}f(x)', insert: '\\limlow{max}{}' },
    ],
  },
  {
    name: '运算符',
    items: [
      { label: '上方标注箭头', preview: '\\limupp{→}{f}', insert: '\\limupp{→}{}' },
      { label: '上方标注等号', preview: '\\limupp{=}{def}', insert: '\\limupp{=}{}' },
      { label: '下方标注', preview: '\\limlow{=}{n→∞}', insert: '\\limlow{=}{}' },
      { label: '定义等号', preview: 'a≔b', insert: '≔' },
      { label: '恒等于', preview: 'a≡b', insert: '≡' },
      { label: '双向推导', preview: 'P⇔Q', insert: '⇔' },
    ],
  },
  {
    name: '矩阵',
    items: [
      { label: '2×2 矩阵', preview: '\\matrix2{a}{b}{c}{d}', insert: '\\matrix2{}{}{}{}' },
      { label: '3×3 矩阵', preview: '\\matrix3{1}{0}{0}{0}{1}{0}{0}{0}{1}', insert: '\\matrix3{}{}{}{}{}{}{}{}{}' },
    ],
  },
  {
    name: '常用公式',
    items: [
      { label: '质能方程', preview: 'E=m\\sup{c}{2}', insert: 'E=m\\sup{c}{2}' },
      { label: '勾股定理', preview: '\\sup{a}{2}+\\sup{b}{2}=\\sup{c}{2}', insert: '\\sup{a}{2}+\\sup{b}{2}=\\sup{c}{2}' },
      { label: '求根公式', preview: 'x=\\frac{−b±\\sqrt{\\sup{b}{2}−4ac}}{2a}', insert: 'x=\\frac{−b±\\sqrt{\\sup{b}{2}−4ac}}{2a}' },
      { label: '圆面积', preview: 'A=π\\sup{r}{2}', insert: 'A=π\\sup{r}{2}' },
      { label: '重要极限', preview: '\\limlow{lim}{x→∞}\\sup{\\paren{1+\\frac{1}{x}}}{x}=e', insert: '\\limlow{lim}{x→∞}\\sup{\\paren{1+\\frac{1}{x}}}{x}=e' },
    ],
  },
]

const symbols = [...'±×÷∓⋅∘√∞∑∏∫∬∭∮∂∇∆≠≈≡≔≤≥≪≫∈∉⊂⊆∩∪∅∀∃→←↔⇒⇔∴∵⊥∥∠°αβγδεζηθικλμνξπρστυφχψωΓΔΘΛΞΠΣΦΨΩ']

const parsed = computed(() => {
  try {
    return { data: parseMath(line.value), error: '' }
  } catch (e) {
    return { data: '', error: (e as Error).message }
  }
})

watchEffect(() => {
  if (!preview.value) return
  if (!parsed.value.data) {
    preview.value.replaceChildren()
    return
  }
  const rendered = renderMath(parsed.value.data, true)
  preview.value.replaceChildren(rendered)
})

function template(el: unknown, code: string, showSlots = false) {
  if (el instanceof HTMLElement) el.replaceChildren(renderMath(parseMath(code), showSlots))
}

function selectSlotAt(idx: number) {
  const el = input.value
  if (!el) return
  const slots = findMathSlots(line.value)
  const target = slots[idx]
  if (!target) return
  el.focus()
  el.setSelectionRange(target.start, target.end)
}

function onPreviewClick(e: MouseEvent) {
  const slotEl = (e.target as Element | null)?.closest?.('[data-slot-idx]') as HTMLElement | null
  if (!slotEl) {
    input.value?.focus()
    return
  }
  const idx = Number(slotEl.getAttribute('data-slot-idx'))
  if (Number.isFinite(idx)) selectSlotAt(idx)
}

function jumpSlot(dir: 1 | -1) {
  const el = input.value
  if (!el) return false
  const slots = findMathSlots(line.value)
  if (!slots.length) return false
  const pos = el.selectionStart ?? 0
  const end = el.selectionEnd ?? pos
  let idx = slots.findIndex((s) => s.start === pos && s.end === end)
  if (idx === -1) {
    idx =
      dir > 0
        ? slots.findIndex((s) => s.start > pos)
        : [...slots].reverse().findIndex((s) => s.end < pos)
    if (dir < 0 && idx !== -1) idx = slots.length - 1 - idx
    if (idx === -1) idx = dir > 0 ? 0 : slots.length - 1
  } else {
    idx = (idx + dir + slots.length) % slots.length
  }
  el.setSelectionRange(slots[idx].start, slots[idx].end)
  return true
}

function onInputKeydown(e: KeyboardEvent) {
  if (e.isComposing) return
  if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z') {
    e.preventDefault()
    mathUndo()
    return
  }
  if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z'))) {
    e.preventDefault()
    mathRedo()
    return
  }
  if (e.key === 'Tab') {
    if (jumpSlot(e.shiftKey ? -1 : 1)) e.preventDefault()
    return
  }
  const el = input.value
  if (!el) return
  const pos = el.selectionStart ?? 0
  const end = el.selectionEnd ?? pos
  if (pos === end && (e.key === 'ArrowRight' || e.key === 'ArrowLeft')) {
    if (e.key === 'ArrowRight' && line.value[pos] === '}' && line.value[pos + 1] === '{') {
      e.preventDefault()
      el.setSelectionRange(pos + 2, pos + 2)
    } else if (e.key === 'ArrowLeft' && pos >= 2 && line.value[pos - 1] === '{' && line.value[pos - 2] === '}') {
      e.preventDefault()
      el.setSelectionRange(pos - 2, pos - 2)
    }
  }
}

function add(text: string, isSymbol = false, previewCode?: string) {
  const el = input.value!
  const start = el.selectionStart ?? line.value.length
  const end = el.selectionEnd ?? start
  const selected = line.value.slice(start, end)
  pushHistory(line.value)
  let inserted = text
  let focusOffset = text.length
  // If inserting a structure with empty slots while text is selected, put selection in first empty slot.
  const firstEmpty = text.indexOf('{}')
  if (!isSymbol && selected && firstEmpty >= 0) {
    inserted = text.slice(0, firstEmpty + 1) + selected + text.slice(firstEmpty + 1)
    const nextEmpty = inserted.indexOf('{}', firstEmpty + selected.length + 2)
    focusOffset = nextEmpty >= 0 ? nextEmpty + 1 : firstEmpty + 1 + selected.length
  } else if (firstEmpty >= 0) {
    focusOffset = firstEmpty + 1
  }
  line.value = line.value.slice(0, start) + inserted + line.value.slice(end)
  recordRecent(isSymbol ? text : text, isSymbol)
  nextTick(() => {
    el.focus()
    if (firstEmpty >= 0) {
      el.setSelectionRange(start + focusOffset, start + focusOffset)
    } else {
      const brace = inserted.indexOf('{')
      const close = brace >= 0 ? inserted.indexOf('}', brace) : -1
      if (brace >= 0 && close > brace && inserted[brace + 1] !== '\\') {
        el.setSelectionRange(start + brace + 1, start + close)
      } else {
        el.setSelectionRange(start + inserted.length, start + inserted.length)
      }
    }
  })
}

const citation = computed(() => fields.value.map((s) => s.trim()))
const valid = computed(() =>
  props.tool === 'math'
    ? !!parsed.value.data
    : props.tool === 'cite'
      ? citation.value.slice(0, 3).every(Boolean)
      : true,
)
function apply() {
  if (!valid.value || props.stale || readonly.value) return
  emit(
    'apply',
    props.tool === 'cite' && props.initial && allCopies.value ? 'citeAll' : props.tool,
    props.tool === 'math'
      ? parsed.value.data
      : props.tool === 'cite'
        ? JSON.stringify(citation.value)
        : fields.value[0],
  )
}
onMounted(() => {
  if (props.tool === 'alt') fields.value[0] = props.initial
  input.value?.focus()
})
</script>
<template>
  <aside
    class="insert-tools"
    role="dialog"
    :aria-label="tool === 'math' ? '公式工具' : tool === 'cite' ? '引文管理' : '替换文字'"
    @keydown.esc.stop="emit('close')"
  >
    <header>
      <Sigma v-if="tool === 'math'" /><BookOpenText v-else />
      <b>{{ tool === 'math' ? '公式工具' : tool === 'cite' ? '引文管理' : '图片替换文字' }}</b>
      <button title="关闭工具" @click="emit('close')"><X /></button>
    </header>
    <form @submit.prevent="apply">
      <template v-if="tool === 'math'">
        <div
          class="math-preview"
          ref="preview"
          title="点击虚线槽位直接定位编辑，按 Tab / Shift+Tab 切换槽位"
          @click="onPreviewClick"
        ></div>
        <div class="math-entry">
          <input
            aria-label="公式输入"
            ref="input"
            :value="line"
            placeholder="输入公式或选择下方结构（Tab 切换槽位）"
            maxlength="4096"
            @input="pushHistory(line); line = ($event.target as HTMLInputElement).value"
            @keydown="onInputKeydown"
          />
          <button type="button" title="撤销公式编辑 (Ctrl+Z)" :disabled="!undoStack.length" @click="mathUndo">
            <Undo2 />
          </button>
          <button type="button" title="重做公式编辑 (Ctrl+Y)" :disabled="!redoStack.length" @click="mathRedo">
            <Redo2 />
          </button>
          <button type="button" title="清空公式" @click="pushHistory(line); line = ''"><Trash2 /></button>
        </div>
        <small v-if="line && parsed.error">{{ parsed.error }}</small>
      </template>
      <template v-else-if="tool === 'cite'">
        <label
          >引文与书目样式
          <select
            aria-label="引文样式"
            :disabled="readonly"
            :value="word.layout.citeStyle || 'author-year'"
            @change="word.run('pageProp', 'citeStyle=' + ($event.target as HTMLSelectElement).value)"
          >
            <option value="author-year">作者-年份制（作者，年份）</option>
            <option value="numeric">顺序编码制 [1]（GB/T 7714）</option>
          </select>
        </label>
        <label v-for="(label, i) in ['作者', '标题', '年份', '出版物或网址（选填）']" :key="i"
          >{{ label }}
          <input v-model="fields[i]" maxlength="180" :required="i < 3" />
        </label>
        <label v-if="initial" class="apply-all"
          ><input type="checkbox" v-model="allCopies" />同步更新本文中的相同引文</label
        >
      </template>
      <label v-else>描述图片的主要内容<input v-model="fields[0]" maxlength="180" /></label>
      <small v-if="stale" role="alert">正文或选区已改变，请关闭后重新选择。</small>
      <button class="primary" :disabled="stale || readonly || !valid">
        {{ tool === 'alt' ? '保存' : initial ? '更新所选内容' : '在页面上插入' }}
      </button>
    </form>
    <template v-if="tool === 'math'">
      <div class="insert-tabs">
        <button
          v-for="t in ['最近', '符号', '结构']"
          :key="t"
          :class="{ chosen: t === tab }"
          @click="tab = t"
        >
          {{ t }}
        </button>
      </div>
      <div class="insert-library">
        <template v-if="tab === '结构'">
          <section v-for="group in structureGroups" :key="group.name">
            <strong>{{ group.name }}</strong>
            <button
              v-for="item in group.items"
              :key="item.label"
              type="button"
              :title="item.preview"
              :aria-label="item.label"
              @click="add(item.insert, false, item.preview)"
              :ref="(el) => template(el, item.preview)"
            ></button>
          </section>
        </template>
        <template v-else-if="tab === '最近'">
          <section>
            <strong>最近使用的结构</strong>
            <small v-if="!recentStructs.length" class="empty-recent">尚未插入结构</small>
            <button
              v-for="code in recentStructs"
              :key="'st-' + code"
              type="button"
              :title="code"
              @click="add(code, false)"
              :ref="(el) => template(el, code, true)"
            ></button>
          </section>
          <section>
            <strong>最近使用的符号</strong>
            <small v-if="!recentSyms.length" class="empty-recent">尚未插入符号</small>
            <button
              v-for="sym in recentSyms"
              :key="'sy-' + sym"
              type="button"
              :title="sym"
              @click="add(sym, true)"
              :ref="(el) => template(el, sym)"
            ></button>
          </section>
        </template>
        <section v-else>
          <button
            v-for="sym in symbols"
            :key="sym"
            type="button"
            :title="sym"
            @click="add(sym, true)"
            :ref="(el) => template(el, sym)"
          ></button>
        </section>
      </div>
    </template>
    <template v-if="tool === 'cite'">
      <b>本文档的来源 · {{ sources.length }}</b>
      <small>选择来源可复用。导出 DOCX 时引文和书目显示为文字。</small>
      <div class="insert-library">
        <button v-for="source in sources" :key="source" @click="fields = JSON.parse(source)">
          {{ JSON.parse(source).filter(Boolean).join(' · ') }}
        </button>
      </div>
      <button :disabled="stale || readonly || !sources.length" @click="emit('apply', 'bibliography', '')">
        在文末生成参考文献
      </button>
    </template>
  </aside>
</template>
<style scoped>
.insert-tools {
  position: fixed;
  z-index: 50;
  right: 8px;
  top: 136px;
  bottom: 32px;
  width: min(396px, calc(100vw - 16px));
  display: flex;
  flex-direction: column;
  gap: 12px;
  background: var(--chrome, #f5f5f5);
  padding: 16px;
  border: 1px solid var(--edge);
  box-shadow: 0 4px 18px #0002;
  border-radius: 9px;
  overflow: auto;
  font-size: 14px;
}
.apply-all {
  display: flex;
  align-items: center;
}
.apply-all input {
  width: auto;
}
header,
.math-entry,
.insert-tabs {
  display: flex;
  align-items: center;
  gap: 6px;
}
header {
  font-size: 18px;
}
header button {
  margin-left: auto;
}
button {
  padding: 7px 10px;
  border-radius: 4px;
}
svg {
  width: 18px;
  height: 18px;
}
form,
label {
  display: grid;
  gap: 6px;
}
input,
.math-preview,
.insert-library {
  background: var(--surface);
  color: inherit;
  border: 1px solid var(--edge);
  border-radius: 5px;
  padding: 8px;
  min-width: 0;
  width: 100%;
}
input:focus {
  outline: 2px solid var(--theme);
}
.math-preview {
  font-size: 21px;
  min-height: 58px;
  overflow: auto;
  box-shadow: 0 2px 4px #0001;
  cursor: text;
}
.math-preview :deep(.math-slot) {
  cursor: pointer;
  border-radius: 2px;
}
.math-preview :deep(.math-slot:hover) {
  background: color-mix(in srgb, var(--theme) 14%, transparent);
}
.math-preview :deep(.slot-box) {
  color: var(--theme, #185abd);
  border: 1px dashed var(--theme, #185abd);
  border-radius: 2px;
  padding: 0 3px;
  margin: 0 1px;
  font-size: 0.78em;
}
.empty-recent {
  display: block;
  color: #6b7280;
  padding: 2px 4px 6px;
}
.primary {
  background: var(--theme);
  color: white;
  justify-self: start;
  font-weight: 600;
  padding: 8px 18px;
}
.insert-tabs button {
  font-size: 15px;
  border-radius: 0;
  border-bottom: 3px solid transparent;
}
.insert-tabs .chosen {
  border-color: var(--theme);
  font-weight: bold;
}
.insert-library {
  min-height: 105px;
  overflow: auto;
  flex: 1;
}
.insert-library button {
  background: var(--chrome);
  margin: 2px;
  min-height: 40px;
  max-width: 100%;
  overflow-wrap: anywhere;
}
.insert-library button:hover {
  background: color-mix(in srgb, var(--theme) 12%, var(--surface));
  outline: 1px solid var(--theme);
}
section strong {
  display: block;
  margin: 10px 4px 6px;
  font-size: 13px;
}
section button {
  font-size: 18px;
  min-width: 40px;
}
@media (max-width: 700px) {
  .insert-tools {
    top: auto;
    max-height: 72dvh;
    bottom: 0;
    right: 0;
    width: 100%;
    padding: 12px;
  }
  .insert-library {
    flex: auto;
  }
}
</style>
