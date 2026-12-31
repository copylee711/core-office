<script setup lang="ts">
import PageNumberMenu from "./PageNumberMenu.vue"
import { nextTick, computed, ref, onMounted, onBeforeUnmount, watch } from 'vue'
import {
  Copy,
  Scissors,
  Clipboard,
  PaintRoller,
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Superscript,
  Subscript,
  Highlighter,
  Baseline,
  Eraser,
  List,
  ListOrdered,
  ListTree,
  IndentDecrease,
  IndentIncrease,
  ArrowDownUp,
  Pilcrow,
  AlignLeft,
  AlignRight,
  AlignCenter,
  AlignJustify,
  PaintBucket,
  SquareDashed,
  ChevronRight,
  ChevronDown,
  CaseSensitive,
  SquareDashedMousePointer,
  AlignVerticalJustifyStart,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  WrapText,
  Merge,
  Sigma,
  ArrowDownAZ,
  ArrowUpAZ,
  Funnel,
  Percent,
  Table2,
  Grid2X2,
  TableProperties,
  SquarePlus,
  PanelsTopLeft,
  Presentation,
  TextCursorInput,
  Image,
  Shapes,
  RectangleHorizontal,
  Circle,
  ArrowRight,
  Star,
  MessageSquare,
  History,
  FilePenLine,
  Sparkles,
  Plus,
  Minus,
  Search,
  Ruler,
  Printer,
  FileDown,
  FolderOpen,
  RotateCcw,
  Calendar,
  Replace,
  Palette,
  PenTool,
  BookMarked,
  Quote,
  Play,
  Sparkle,
  Eye,
  Layers,
  Lock,
  Link2,
  Omega,
  Moon,
  Sun,
  Minimize2,
  Keyboard,
  Trash2,
  FileText,
  Columns2,
  LayoutGrid,
  Code2,
  FilterX,
  BookOpen,
  SpellCheck2,
  Hash,
  FilePlus2,
  Smile,
  BoxSelect,
  SlidersHorizontal,
  Maximize2,
  Ellipsis,
  Accessibility,
  HelpCircle,
  BookOpenText,
} from '@lucide/vue'
import { marginPresets } from './wordModel'
import { word } from './word'
import { get, fmt, panel, target, readonly, setValue, actor, mode, team, pending, events, state } from './session'

import ColorPalette from './ColorPalette.vue'
const emit = defineEmits<{ action: [name: string, arg?: string] }>()
const ribbonProps = defineProps<{
  tab: string
  tabDir?: number
  uiState?: { dark: boolean; compact: boolean; reading?: boolean; immersive?: boolean; ruler?: boolean; zoom?: number }
  excelState?: {
    filterOpen: boolean
    nonEmptyOnly: boolean
    gridlines: boolean
    headers: boolean
    freezeTop: boolean
    freezeLabel?: string
    merged: boolean
    painter: boolean
    showFormulas?: boolean
  }
  pptState?: {
    transition: string
    anim: string
    canDeleteSlide: boolean
    slideSorter?: boolean
    selectedShapeCount?: number
    selectedLocked?: boolean
    selectedHasGroup?: boolean
  }
}>()

const lastExport = computed(() => events.value.find((e) => e.kind === 'export'))
const reviewerNames = computed(() => {
  const names = new Set<string>()
  for (const e of Object.values(state.value.suggestions || {})) {
    if (e.name) names.add(e.name)
  }
  return [...names]
})
function toggleReviewer(name: string) {
  if (word.hiddenReviewers.includes(name)) {
    word.hiddenReviewers = word.hiddenReviewers.filter((x) => x !== name)
  } else {
    word.hiddenReviewers = [...word.hiddenReviewers, name]
  }
}

const sheet = computed(() => fmt.value === 'xlsx')
const ppt = computed(() => fmt.value === 'pptx')
const key = (k: string) => target.value + '@' + k
const prop = (k: string) => (fmt.value === 'docx' ? word.attrs[k] : get(key(k)))
function set(k: string, v: string) {
  if (fmt.value === 'docx') word.run(k, v)
  else if (sheet.value) emit('action', 'cellStyle', k + '=' + v)
  else setValue(key(k), v)
}
import {definition,headingKeys,parseCustomStyles,type HKey} from './paper'
const customStylesList = computed(() => (fmt.value === 'docx' ? parseCustomStyles(word.layout) : []))
const headingStyle=computed(()=>{
  const k=prop('style') as HKey
  return fmt.value==='docx'&&headingKeys.includes(k)?definition(word.layout,k):undefined
})
const size = computed(() =>
  Number(
    prop('size') ||
      (sheet.value
        ? 11
        : ppt.value
          ? target.value.startsWith('title')
            ? 36
            : 20
          : headingStyle.value?.[1] || 10.5),
  ),
)
const font = computed(() => prop('font') || headingStyle.value?.[0] || (sheet.value ? 'Calibri' : '等线'))
const fontGroups = [
  { label: '主题字体', items: ['等线', '等线 Light'] },
  { label: '中文字体', items: ['宋体', '黑体', '微软雅黑', '楷体', '仿宋'] },
  { label: '西文字体', items: ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Consolas'] },
]
const sizes: Record<string, string> = {
  初号: '42',
  小初: '36',
  一号: '26',
  二号: '22',
  三号: '16',
  四号: '14',
  小四: '12',
  五号: '10.5',
  小五: '9',
}
const active = computed(() => !readonly.value && (fmt.value === 'docx' || mode.value === '编辑'))
const styles = [
  ['正文', ''],
  ['无间距', 'compact'],
  ['标题 1', 'h1'],
  ['标题 2', 'h2'],
  ['标题 3', 'h3'],
  ['标题 4', 'h4'],
  ['标题 5', 'h5'],
  ['标题 6', 'h6'],
  ['引用', 'quote'],
]
const activeStyleLabel = computed(() => {
  const cur = prop('style') || ''
  return (
    styles.find(([, c]) => c === cur)?.[0] ||
    customStylesList.value.find((c) => c.id === cur)?.name ||
    '正文'
  )
})
const pptThemes = [
  ['简约白', 'light', '#ffffff', '#222222'],
  ['商务蓝', 'blue', '#eef4fb', '#1e4e79'],
  ['深海夜', 'dark', '#1d2b3a', '#f2f6fa'],
  ['暖砂橙', 'warm', '#fdf6ee', '#8c3f19'],
  ['墨绿林', 'green', '#eef6f1', '#1f5a3c'],
]
const pptLayouts = [
  ['标题幻灯片', 'title'],
  ['标题和内容', 'content'],
  ['两栏内容', 'two'],
  ['仅标题', 'blank'],
]
const pptShapes = [
  { label: '矩形', kind: 'rect', icon: RectangleHorizontal },
  { label: '圆形', kind: 'circle', icon: Circle },
  { label: '右箭头', kind: 'arrow', icon: ArrowRight },
  { label: '加号', kind: 'plus', icon: Plus },
  { label: '减号', kind: 'minus', icon: Minus },
  { label: '星形', kind: 'star', icon: Star },
  { label: '菱形', kind: 'diamond', icon: Shapes },
  { label: '对话框', kind: 'callout', icon: MessageSquare },
  { label: '虚线框', kind: 'dashed', icon: SquareDashed },
  { label: '直线', kind: 'line', icon: ArrowRight },
]
const menu = ref('')
const expanded = ref('')
const cm = (px: number) => Number((px * 2.54 / 96).toFixed(3))
function matchesMargin(v: number, h: number) {
  const p = word.layout
  return p.top === v && p.bottom === v && p.left === h && p.right === h
}
const cases = { sentence: '句首字母大写。', lower: '小写', upper: '大写', title: '每个单词首字母大写', toggle: '切换大小写' }
const alignments = { left: AlignLeft, center: AlignCenter, right: AlignRight, justify: AlignJustify }
const subMenu = ref('')
const subStyle = ref({})
const subTrigger = ref<HTMLElement>()
const subPanel = ref<HTMLElement>()
const rows = ref(2), cols = ref(5)
const listStartVal = ref(1)
const validTable = computed(() => Number.isInteger(rows.value) && rows.value >= 1 && rows.value <= 20 &&
  Number.isInteger(cols.value) && cols.value >= 1 && cols.value <= 16)
watch(menu, () => { subMenu.value = '' })
async function openSub(name: string, event: Event) {
  const button = event.currentTarget as HTMLElement
  if (subMenu.value === name && event.type === 'click') {
    subPanel.value?.querySelector('button')?.focus({ preventScroll: true })
    return
  }
  subTrigger.value = button
  subMenu.value = name
  await nextTick()
  const panel = subPanel.value
  if (!panel) return
  const r = button.getBoundingClientRect()
  const x = r.right + panel.offsetWidth + 8 <= innerWidth ? r.right :
    r.left >= panel.offsetWidth + 8 ? r.left - panel.offsetWidth : innerWidth - panel.offsetWidth - 8
  subStyle.value = { left: Math.max(8, x) + 'px', top: Math.max(8, Math.min(r.top, innerHeight - panel.offsetHeight - 8)) + 'px' }
  if (event.type === 'keydown') panel.querySelector('button')?.focus({ preventScroll: true })
}
function closeSub() {
  subMenu.value = ''
  subTrigger.value?.focus()
}
const tableFlags = ref(['H','R'])
const gridIndex = ref(0)
function moveGrid(event: KeyboardEvent, row: number, col: number) {
  const r = row + Number(event.key === 'ArrowDown') - Number(event.key === 'ArrowUp')
  const c = col + Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft')
  if (r === row && c === col) return
  event.preventDefault()
  if (r < 1 || c < 1 || r > 8 || c > 10) return
  const grid = (event.currentTarget as HTMLElement).closest('.table-grid')
  grid?.querySelectorAll('button')[(r - 1) * 10 + c - 1]?.focus()
}
function insertCustomTable() {
  if (!validTable.value || !active.value) return
  word.run('table', rows.value + 'x' + cols.value)
  menu.value = ''
}
function closeGroups(event: PointerEvent) {
  const t = event.target as Element
  if (!t.closest('.group-toggle,.group.flyout,.ribbon .pop')) expanded.value = ''
  if (!t.closest('.ribbon')) menu.value = ''
}
function escapeGroups(event: KeyboardEvent) {
  if (event.key === 'Escape') {
    if (subMenu.value) {
      event.stopPropagation()
      return closeSub()
    }
    expanded.value = ''
    menu.value = ''
  }
}
const gridHover = ref<[number, number]>([0, 0])
watch(
  () => ribbonProps.tab,
  () => {
    expanded.value = ''
    menu.value = ''
  },
)
onMounted(() => {
  document.addEventListener('pointerdown', closeGroups, true)
  document.addEventListener('keydown', escapeGroups)
})
onBeforeUnmount(() => {
  document.removeEventListener('pointerdown', closeGroups, true)
  document.removeEventListener('keydown', escapeGroups)
})
const popStyle = ref<{ left: string; top: string }>({ left: '12px', top: '124px' })
const toggleMenu = (name: string, e?: Event) => {
  if (menu.value === name) {
    menu.value = ''
    return
  }
  const el = e?.currentTarget as HTMLElement | null
  if (el) {
    const r = el.getBoundingClientRect()
    popStyle.value = {
      left: name === 'moreHome' && window.innerWidth <= 700 ? '8px' : Math.max(8, Math.min(r.left, window.innerWidth - (name === 'margins' ? 306 : 246))) + 'px',
      top: Math.max(40, Math.min(r.bottom + 4, window.innerHeight - 220)) + 'px',
    }
  }
  if (name === 'tableSize') {
    gridHover.value = [0, 0]
    gridIndex.value = 0
  }
  menu.value = name
}
function reset() {
  if (fmt.value === 'docx') return word.run('reset')
  if (sheet.value) return emit('action', 'clearStyle')
  for (const k of ['bold', 'italic', 'underline', 'strike', 'color', 'fill', 'font', 'size', 'align'])
    if (prop(k)) set(k, '')
}
function stepDecimal(delta: number) {
  const order = ['fixed0', 'fixed1', 'fixed2', 'fixed3']
  const cur = prop('numfmt') || 'fixed2'
  const idx = Math.max(0, Math.min(order.length - 1, (order.includes(cur) ? order.indexOf(cur) : 1) + delta))
  set('numfmt', order[idx])
}
</script>
<template>
  <div class="ribbon" :class="{ sheet, ppt }">
    <div :key="tab" class="ribbon-pane" :data-tab="tab" :class="ribbonProps.tabDir && ribbonProps.tabDir < 0 ? 'dir-left' : 'dir-right'">
    <template v-if="tab === '开始'">
      <div class="group clip">
        <div>
          <button title="复制" @click="emit('action', '复制')"><Copy /></button
          ><button title="剪切" :disabled="!active" @click="emit('action', '剪切')"><Scissors /></button>
        </div>
        <div>
          <button title="粘贴" :disabled="!active" @click="emit('action', '粘贴')"><Clipboard /></button
          ><button
            title="格式刷"
            :disabled="!active || ppt"
            :class="{ on: (fmt === 'docx' && !!word.painter) || (sheet && !!excelState?.painter) }"
            @click="fmt === 'docx' ? word.run('painter') : emit('action', 'excelPainter')"
          >
            <PaintRoller />
          </button>
        </div>
      </div>
      <div class="group add" v-if="ppt">
        <button class="big" :disabled="!active" @click="emit('action', '新幻灯片')">
          <SquarePlus />添加幻灯片<ChevronDown />
        </button>
        <div>
          <button title="版式" :disabled="!active" @click="toggleMenu('layout', $event)">
            <PanelsTopLeft /></button
          ><button title="幻灯片放映" @click="emit('action', '放映')"><Presentation /></button>
        </div>
      </div>
      <button
        v-if="fmt === 'docx'"
        class="group-toggle"
        aria-label="字体"
        :aria-expanded="expanded === 'font'"
        @click="expanded = expanded === 'font' ? '' : 'font'"
      >
        <b>A</b>字体<ChevronDown />
      </button>
      <div class="group fonts" :class="{ flyout: expanded === 'font' }">
        <div>
          <select
            aria-label="字体"
            :disabled="!active"
            :value="font"
            @change="set('font', ($event.target as HTMLSelectElement).value)"
          >
            <optgroup v-for="g in fontGroups" :key="g.label" :label="g.label">
              <option v-for="f in g.items" :key="f" :value="f" :style="{ fontFamily: f }">{{ f }}</option>
            </optgroup>
          </select>
          <select
            aria-label="字号"
            :disabled="!active"
            :value="String(size)"
            @change="set('size', ($event.target as HTMLSelectElement).value)"
          >
            <option v-if="!sheet && !ppt" v-for="(n, label) in sizes" :value="n">{{ label }}</option>
            <option
              v-for="n in [
                8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96,
              ]"
              :value="n"
            >
              {{ n }}
            </option>
          </select>
          <button
            title="增大字号"
            :disabled="!active"
            @click="set('size', String(Math.min(96, Math.floor(size) + 2)))"
          >
            A<sup>⌃</sup></button
          ><button
            title="减小字号"
            :disabled="!active"
            @click="set('size', String(Math.max(8, Math.floor(size) - 2)))"
          >
            A<sup>⌄</sup>
          </button>
          <button :disabled="!active || fmt !== 'docx'" title="大小写转换" @click="toggleMenu('case', $event)">
            <CaseSensitive /><ChevronDown />
          </button>
        </div>
        <div>
          <button
            v-for="(icon, k) in { bold: Bold, italic: Italic, underline: Underline, strike: Strikethrough }"
            :title="{ bold: '加粗', italic: '斜体', underline: '下划线', strike: '删除线' }[k]"
            :disabled="!active"
            :class="{ on: prop(k) === '1' }"
            @click="set(k, prop(k) === '1' ? '' : '1')"
          >
            <component :is="icon" />
          </button>
          <button
            v-if="fmt === 'docx'"
            :disabled="!active"
            :class="{ on: prop('script') === 'sup' }"
            @click="set('script', prop('script') === 'sup' ? '' : 'sup')"
            title="上标"
          >
            <Superscript /></button
          ><button
            v-if="fmt === 'docx'"
            :disabled="!active"
            :class="{ on: prop('script') === 'sub' }"
            @click="set('script', prop('script') === 'sub' ? '' : 'sub')"
            title="下标"
          >
            <Subscript />
          </button>
          <button
            title="突出显示"
            :disabled="!active"
            @click="toggleMenu('highlight', $event)"
          >
            <Highlighter
              :style="{ borderBottom: '2px solid ' + (prop('fill') || '#f1df00') }"
            /><ChevronDown />
          </button>
          <button title="字体颜色" :disabled="!active" @click="toggleMenu('fontColor', $event)">
            <Baseline :style="{ borderBottom: '2.5px solid ' + (prop('color') || '#c42b1c') }" /><ChevronDown />
          </button>
          <button title="清除格式" :disabled="!active" @click="reset"><Eraser /></button>
          <button v-if="fmt === 'docx'" title="字体设置 (Ctrl+D)" :disabled="!active" @click="word.run('fontDialog')">
            <SlidersHorizontal />
          </button>
        </div>
      </div>
      <button
        v-if="fmt === 'docx'"
        class="group-toggle"
        aria-label="段落"
        :aria-expanded="expanded === 'para'"
        @click="expanded = expanded === 'para' ? '' : 'para'"
      >
        <AlignCenter />段落<ChevronDown />
      </button>
      <div class="group paragraph" :class="{ flyout: expanded === 'para' }">
        <div v-if="!sheet">
          <button
            v-if="fmt === 'docx'"
            :disabled="!active"
            :class="{ on: prop('list') === 'bullet' }"
            title="项目符号"
            @click="toggleMenu('bullets', $event)"
          >
            <List /><ChevronDown /></button
          ><button
            v-if="fmt === 'docx'"
            :disabled="!active"
            :class="{ on: prop('list') === 'number' }"
            title="编号"
            @click="toggleMenu('numbers', $event)"
          >
            <ListOrdered /><ChevronDown /></button
          ><button
            v-if="fmt === 'docx'"
            :disabled="!active"
            title="多级列表"
            @click="toggleMenu('multilist', $event)"
          >
            <ListTree /><ChevronDown /></button
          ><button v-if="fmt === 'docx'" :disabled="!active" title="减少缩进" @click="set('indent', '-24')">
            <IndentDecrease /></button
          ><button v-if="fmt === 'docx'" :disabled="!active" title="增加缩进" @click="set('indent', '24')">
            <IndentIncrease /></button
          ><button
            v-if="fmt === 'docx'"
            :disabled="!active"
            title="切换行距"
            @click="toggleMenu('lineSpacing', $event)"
          >
            <ArrowDownUp /><ChevronDown /></button
          ><button
            v-if="fmt === 'docx'"
            :class="{ on: word.showMarks }"
            title="显示/隐藏编辑标记"
            @click="word.run('showMarks')"
          >
            <Pilcrow />
          </button>
          <template v-if="ppt">
            <button title="添加幻灯片" :disabled="!active" @click="emit('action', '新幻灯片')">
              <Plus />
            </button>
            <button title="幻灯片版式" :disabled="!active" @click="toggleMenu('layout', $event)">
              <PanelsTopLeft />
            </button>
            <button title="幻灯片属性" @click="panel = '幻灯片属性'"><Palette /></button>
          </template>
        </div>
        <div v-else>
          <button
            v-for="(icon, k) in {
              top: AlignVerticalJustifyStart,
              middle: AlignVerticalJustifyCenter,
              bottom: AlignVerticalJustifyEnd,
            }"
            :title="{ top: '顶端对齐', middle: '垂直居中', bottom: '底端对齐' }[k]"
            :disabled="!active"
            :class="{ on: (prop('valign') || 'middle') === k }"
            @click="set('valign', k)"
          >
            <component :is="icon" />
          </button>
          <button
            title="自动换行"
            :disabled="!active"
            :class="{ on: prop('wrap') === '1' }"
            @click="set('wrap', prop('wrap') === '1' ? '' : '1')"
          >
            <WrapText />
          </button>
          <button
            title="合并居中"
            :disabled="!active"
            :class="{ on: !!excelState?.merged }"
            @click="emit('action', 'merge')"
          >
            <Merge />
          </button>
        </div>
        <div>
          <button
            v-for="(icon, k) in {
              left: AlignLeft,
              center: AlignCenter,
              right: AlignRight,
              justify: AlignJustify,
            }"
            :title="{ left: '左对齐', center: '居中', right: '右对齐', justify: '两端对齐' }[k]"
            :disabled="!active"
            :class="{ on: (prop('align') || (ppt ? 'center' : sheet ? 'left' : 'justify')) === k }"
            @click="set('align', k)"
          >
            <component :is="icon" />
          </button>
          <button v-if="fmt === 'docx'" title="段落属性" @click="word.run('paragraph')">
            <SlidersHorizontal /></button
          ><button
            :disabled="!active"
            @click="toggleMenu('shading', $event)"
            title="底纹"
          >
            <PaintBucket
              :style="{
                borderBottom: '2px solid ' + (prop(fmt === 'docx' ? 'shading' : 'fill') || '#446995'),
              }"
            /><ChevronDown /></button
          ><button
            v-if="!ppt"
            :disabled="!active"
            :class="{ on: Boolean(prop('border')) }"
            title="边框"
            @click="fmt === 'docx' ? toggleMenu('border', $event) : set('border', prop('border') ? '' : '1')"
          >
            <SquareDashed /><ChevronDown />
          </button>
        </div>
      </div>
      <template v-if="sheet">
        <div class="group">
          <div>
            <button title="自动求和" :disabled="!active" @click="emit('action', '求和')">
              <Sigma /><ChevronDown /></button
            ><button
              title="单元格边框"
              :disabled="!active"
              :class="{ on: prop('border') === '1' }"
              @click="set('border', prop('border') === '1' ? '' : '1')"
            >
              <SquareDashed />
            </button>
          </div>
          <div>
            <button title="清除单元格格式" :disabled="!active" @click="reset">
              <Eraser /><ChevronDown />
            </button>
          </div>
        </div>
        <div class="group">
          <div>
            <button title="当前列升序 A→Z" :disabled="!active" @click="emit('action', 'sortAsc')">
              <ArrowDownAZ /></button
            ><button title="当前列降序 Z→A" :disabled="!active" @click="emit('action', 'sortDesc')">
              <ArrowUpAZ />
            </button>
          </div>
          <div>
            <button
              title="筛选"
              :class="{ on: !!excelState?.filterOpen }"
              @click="emit('action', 'toggleFilter')"
            >
              <Funnel /></button
            ><button
              title="仅看非空行"
              :class="{ on: !!excelState?.nonEmptyOnly }"
              @click="emit('action', 'toggleNonEmpty')"
            >
              <List />
            </button>
          </div>
        </div>
        <div class="group number">
          <select
            aria-label="数字格式"
            :disabled="!active"
            :value="prop('numfmt') || 'general'"
            @change="set('numfmt', ($event.target as HTMLSelectElement).value)"
          >
            <option value="general">常规</option>
            <option value="currency">货币 (¥)</option>
            <option value="percent">百分比 (%)</option>
            <option value="comma">千分位</option>
            <option value="fixed2">两位小数</option>
            <option value="fixed0">整数</option>
          </select>
          <div>
            <button
              title="货币格式"
              :disabled="!active"
              :class="{ on: prop('numfmt') === 'currency' }"
              @click="set('numfmt', prop('numfmt') === 'currency' ? '' : 'currency')"
            >
              ￥</button
            ><button
              title="百分比"
              :disabled="!active"
              :class="{ on: prop('numfmt') === 'percent' }"
              @click="set('numfmt', prop('numfmt') === 'percent' ? '' : 'percent')"
            >
              <Percent /></button
            ><button
              title="千分位"
              :disabled="!active"
              :class="{ on: prop('numfmt') === 'comma' }"
              @click="set('numfmt', prop('numfmt') === 'comma' ? '' : 'comma')"
            >
              ,</button
            ><button title="增加小数位" :disabled="!active" @click="stepDecimal(1)">.00</button
            ><button title="减少小数位" :disabled="!active" @click="stepDecimal(-1)">.0</button>
          </div>
        </div>
        <div class="group">
          <div>
            <button title="套用表格样式" :disabled="!active" @click="emit('action', 'tableStyle')">
              <Table2 /><ChevronDown /></button
            ><button title="选区全边框" :disabled="!active" @click="emit('action', 'allBorders')">
              <Grid2X2 />
            </button>
          </div>
          <div>
            <button
              title="冻结首行"
              :class="{ on: !!excelState?.freezeTop }"
              @click="emit('action', 'toggleFreeze')"
            >
              <TableProperties /><ChevronDown /></button
            ><button title="单元格属性" @click="panel = panel === '单元格属性' ? '' : '单元格属性'">
              格式
            </button>
          </div>
        </div>
        <div class="swatches">
          <button
            v-for="(v, k) in { 常规: '', 中性: '#ffeba0', 坏: '#ffc8ce', 好: '#c6efce' }"
            :disabled="!active"
            :style="{ background: v }"
            @click="set('fill', v)"
          >
            {{ k }}
          </button>
        </div>
      </template>
      <template v-else-if="ppt"
        ><div class="group add">
          <button class="big" :disabled="!active" @click="emit('action', 'addShape', 'textbox')">
            <TextCursorInput />文本框<ChevronDown /></button
          ><button class="big" :disabled="!active" @click="emit('action', 'pptImage')"><Image />图片</button>
          <button class="big" :disabled="!active" @click="emit('action', '复制幻灯片')">
            <Copy />复制页
          </button>
          <button
            class="big"
            :disabled="!active || !pptState?.canDeleteSlide"
            @click="emit('action', 'deleteSlide')"
          >
            <Trash2 />删除页
          </button>
        </div>
        <div class="group shapes">
          <div>
            <button
              v-for="s in pptShapes.slice(0, 5)"
              :key="s.kind"
              :title="'插入' + s.label"
              :disabled="!active"
              @click="emit('action', 'addShape', s.kind)"
            >
              <component :is="s.icon" />
            </button>
          </div>
          <div>
            <button
              v-for="s in pptShapes.slice(5)"
              :key="s.kind"
              :title="'插入' + s.label"
              :disabled="!active"
              @click="emit('action', 'addShape', s.kind)"
            >
              <component :is="s.icon" />
            </button>
          </div>
        </div>
        <div class="group add">
          <button
            class="big"
            title="排列、对齐、分布与叠放次序"
            :disabled="!active || !(pptState?.selectedShapeCount)"
            @click="toggleMenu('pptArrange', $event)"
          >
            <Layers />排列<ChevronDown />
          </button>
          <button
            class="big"
            title="锁定或解锁所选对象"
            :class="{ on: Boolean(pptState?.selectedLocked) }"
            :disabled="!active || !(pptState?.selectedShapeCount)"
            @click="emit('action', 'toggleLockShape')"
          >
            <Lock />{{ pptState?.selectedLocked ? '解锁' : '锁定' }}
          </button>
        </div></template>
      <template v-else>
        <button class="compact-align" title="文本对齐" :disabled="!active" @click="toggleMenu('alignment', $event)">
          <component :is="alignments[prop('align') as keyof typeof alignments] || AlignJustify" /><ChevronDown />
        </button>
        <button
          class="cmd style-pill"
          title="样式"
          :disabled="!active"
          @click="toggleMenu('styles', $event)"
        >
          <span>{{ activeStyleLabel }}</span><span class="pill-sep"><ChevronDown /></span>
        </button>
        <button
          class="cmd more-home-btn"
          title="更多工具"
          :class="{ on: menu === 'moreHome' }"
          @click="toggleMenu('moreHome', $event)"
        >
          <Ellipsis />
        </button>
        <div class="gallery">
          <button
            v-for="([label, code], i) in styles.slice(0, 5)"
            :style="{ fontSize: [14, 14, 23, 20, 17][i] + 'px' }"
            :class="{ chosen: (prop('style') || '') === code }"
            :disabled="!active"
            @contextmenu.prevent="code.startsWith('h') && word.run('modifyStyle',code)"
            @click="set('style', code)"
          >
            {{ label }}</button
          ><button @click="toggleMenu('styles', $event)" title="更多样式"><ChevronDown /></button>
        </div>
      </template>
      <div class="group last">
        <button title="替换 (Ctrl+H)" @click="emit('action', '替换')"><Replace /></button
        ><button title="查找 (Ctrl+F)" @click="emit('action', '查找')"><SquareDashedMousePointer /></button
        ><button v-if="fmt === 'docx'" title="全选 (Ctrl+A)" @click="word.run('selectAll')">
          <BoxSelect />
        </button>
      </div>
    </template>
    <template v-else-if="tab === '文件'">
      <button v-if="team !== 'demo'" class="cmd" @click="emit('action', '团队')">
        <FolderOpen />返回团队
      </button>
      <template v-else
        ><a v-for="(label, id) in { docx: '文字', xlsx: '表格', pptx: '演示' }" :href="'/office/' + id">{{
          label
        }}</a></template
      >
      <template v-if="fmt === 'docx'"
        ><button class="cmd" :disabled="!active || !!pending" @click="word.run('import')">
          <FolderOpen />导入 DOCX</button
        ><button class="cmd" :disabled="actor.role === 'view' || !!pending" @click="word.run('export')">
          <FileDown />导出 DOCX</button
        ><button class="cmd" :disabled="actor.role === 'view'" @click="word.run('exportMd')">
          <FileDown />导出 Markdown</button
        ><button class="cmd" :disabled="actor.role === 'view'" @click="word.run('exportHtml')">
          <FileDown />导出 HTML</button
        ><button class="cmd" :disabled="actor.role === 'view'" @click="word.run('exportTxt')">
          <FileDown />导出纯文本
        </button></template
      >
      <template v-if="sheet && actor.role !== 'view'">
        <button class="cmd" :disabled="!active || !!pending" @click="emit('action', '导入XLSX')">
          <FolderOpen />导入 XLSX
        </button>
        <button class="cmd" :disabled="!!pending" @click="emit('action', '导出XLSX')">
          <FileDown />导出 XLSX
        </button>
        <button class="cmd" @click="emit('action', '导出CSV')">
          <FileDown />导出 CSV
        </button>
      </template>
      <template v-if="ppt && actor.role !== 'view'">
        <button class="cmd" :disabled="!active || !!pending" @click="emit('action', '导入PPTX')">
          <FolderOpen />导入 PPTX
        </button>
        <button class="cmd" :disabled="!!pending" @click="emit('action', '导出PPTX')">
          <FileDown />导出 PPTX
        </button>
      </template>
      <button class="cmd" @click="emit('action', '打印')"><Printer />打印 / PDF</button>
      <button v-if="actor.role !== 'view'" class="cmd" @click="emit('action', '下载')">
        <FileDown />导出草稿 JSON
      </button>
      <span v-if="lastExport" class="export-badge" :title="'上次导出基于 r' + lastExport.base">
        上次导出 r{{ lastExport.base }}
      </span>
      <a href="/office-static/core-office-source.zip" target="_blank" rel="noopener">源码 · AGPLv3</a>
    </template>
    <template v-else-if="tab === '绘图'">
      <template v-if="fmt === 'docx'">
        <button class="cmd" :disabled="!active" @click="word.run('draw')"><PenTool />打开画板手绘</button>
        <button class="cmd" :disabled="!active" @click="set('fill', '#fff28a')">
          <Highlighter />荧光笔标注
        </button>
        <button class="cmd" :disabled="!active" @click="word.run('hr')"><Minus />插入分隔线</button>
      </template>
      <template v-else-if="ppt">
        <button
          v-for="s in pptShapes.slice(0, 6)"
          :key="s.kind"
          class="cmd"
          :disabled="!active"
          @click="emit('action', 'addShape', s.kind)"
        >
          <component :is="s.icon" />{{ s.label }}
        </button>
      </template>
      <template v-else>
        <button class="cmd" :disabled="!active" @click="set('fill', '#fff28a')">
          <Highlighter />标黄单元格
        </button>
        <button class="cmd" :disabled="!active" @click="emit('action', 'allBorders')">
          <Grid2X2 />绘制边框
        </button>
        <button class="cmd" @click="panel = '选区图表'"><Sparkles />选区图表</button>
      </template>
    </template>
    <template v-else-if="tab === '引用' && fmt === 'docx'">
      <button class="cmd" :disabled="!active" @click="word.run('toc')"><BookMarked />插入目录</button>
      <button class="cmd" :disabled="!active" @click="word.run('footnote')"><FilePenLine />插入脚注</button>
      <button class="cmd" :disabled="!active" @click="word.run('crossRef')"><Link2/>交叉引用</button>
      <button class="cmd" :disabled="!active" @click="word.run('caption')"><FilePenLine/>插入题注</button>
      <button class="cmd" :disabled="!active" @click="word.run('tof')"><BookMarked/>图表目录</button>
      <button class="cmd" :disabled="!active" @click="word.run('insertField')"><Code2/>插入域</button>
      <button class="cmd" :class="{ on: word.showFieldCodes }" title="切换域代码 (Alt+F9)" @click="word.run('toggleFieldCodes')"><Code2/>域代码</button>
      <button class="cmd" title="更新目录和交叉引用 (F9)" @click="word.run('updateFields')"><BookMarked/>更新域</button>
      <button class="cmd" :disabled="!active" @click="word.run('modifyStyle')">管理样式</button>
      <button class="cmd" :disabled="!active" @click="word.run('endnote')"><FileText />插入尾注</button>
      <button class="cmd" :disabled="!active" @click="word.run('noteOptions')"><SlidersHorizontal />注释选项</button>
      <button class="cmd" :disabled="!active" @click="word.run('cite')"><BookOpenText />引文</button>
      <label
        >引文样式
        <select
          aria-label="功能区引文样式"
          :disabled="!active"
          :value="word.layout.citeStyle || 'author-year'"
          @change="word.run('pageProp', 'citeStyle=' + ($event.target as HTMLSelectElement).value)"
        >
          <option value="author-year">作者-年份</option>
          <option value="numeric">顺序编码 [1]</option>
        </select></label
      >
      <button class="cmd" :disabled="!active" @click="set('style', 'quote')"><Quote />引用段落</button>
      <button class="cmd" @click="word.nav = '大纲'"><ListTree />标题大纲</button>
      <button class="cmd" :disabled="actor.role === 'view'" @click="panel = '讨论'">
        <MessageSquare />新建批注
      </button>
    </template>
    <template v-else-if="tab === '协作'">
      <button v-if="fmt === 'docx'" class="cmd" @click="emit('action', 'proofCheck')">
        <SpellCheck2 />文档检查
      </button>
      <button v-if="fmt === 'docx'" class="cmd" @click="emit('action', 'stats')">
        <Hash />字数统计
      </button>
      <button v-if="fmt === 'docx'" class="cmd" @click="emit('action', 'a11yCheck')">
        <Accessibility />检查辅助功能
      </button>
      <button
        v-for="(icon, k) in { 讨论: MessageSquare, 修订: FilePenLine, 历史: History }"
        class="cmd"
        :disabled="actor.role === 'view'"
        @click="panel = k"
      >
        <component :is="icon" />{{ k }}
      </button>
      <template v-if="fmt === 'docx' && actor.role !== 'view'">
        <button class="cmd" title="上一条批注" @click="word.run('commentPrev')">上一条批注</button>
        <button class="cmd" title="下一条批注" @click="word.run('commentNext')">下一条批注</button>
      </template>
      <button
        class="cmd"
        :disabled="actor.role === 'view' || !!pending"
        :class="{ on: mode === '建议' }"
        @click="fmt === 'docx' ? toggleMenu('trackScope', $event) : (mode = mode === '建议' ? '编辑' : '建议')"
      >
        {{ mode === '建议' ? '退出跟踪修订' : '跟踪修订' }}<ChevronDown v-if="fmt === 'docx'" />
      </button>
      <button class="cmd" v-if="fmt==='docx'" :disabled="actor.role==='view'" @click="toggleMenu('markup',$event)">
        <FilePenLine/>{{ word.markup === 'simple' ? '简单标记' : '所有标记' }}<ChevronDown/>
      </button>
      <button class="cmd" v-if="fmt==='docx'" :disabled="actor.role==='view'" @click="toggleMenu('showMarkup',$event)">
        显示标记<ChevronDown/>
      </button>
      <template v-if="fmt === 'docx' && actor.role !== 'view'">
        <button class="cmd" title="上一条修订" @click="word.run('revPrev')">上一条</button>
        <button class="cmd" title="下一条修订" @click="word.run('revNext')">下一条</button>
        <button class="cmd" :disabled="readonly || !!pending" @click="toggleMenu('revAccept', $event)">
          接受<ChevronDown />
        </button>
        <button class="cmd" :disabled="readonly || !!pending" @click="toggleMenu('revReject', $event)">
          拒绝<ChevronDown />
        </button>
      </template>
      <button class="cmd" @click="panel = 'AI 助手'"><Sparkles />AI 助手</button>
    </template>
    <template v-else-if="tab === '布局'">
      <template v-if="fmt === 'docx'">
        <button class="cmd" :disabled="!active" @click="toggleMenu('margins', $event)">
          <Ruler />页边距<ChevronDown />
        </button>
        <button class="cmd" :disabled="!active" @click="toggleMenu('orientation', $event)">
          <RotateCcw />纸张方向<ChevronDown />
        </button>
        <label
          >分栏
          <select
            :disabled="!active"
            aria-label="分栏"
            :value="word.layout.cols || '1'"
            @change="word.run('pageProp', 'cols=' + ($event.target as HTMLSelectElement).value)"
          >
            <option value="1">1 栏</option>
            <option value="2">2 栏</option>
            <option value="3">3 栏</option>
            <option value="left">偏左两栏</option>
            <option value="right">偏右两栏</option>
          </select></label
        >
        <button
          v-if="word.layout.cols && word.layout.cols !== '1'"
          class="cmd"
          :class="{ on: word.layout.colRule === '1' }"
          :disabled="!active"
          @click="word.run('pageProp', 'colRule=' + (word.layout.colRule === '1' ? '' : '1'))"
        >
          分隔线
        </button>
        <label
          >大小
          <select
            :disabled="!active"
            :value="
              word.layout.w === 1123 && word.layout.h === 1587
                ? 'A3'
                : word.layout.w === 559
                  ? 'A5'
                  : word.layout.w === 816 && word.layout.h === 1344
                    ? 'Legal'
                    : word.layout.w === 816
                      ? 'Letter'
                      : word.layout.w === 696
                        ? 'Executive'
                        : word.layout.w === 665
                          ? 'B5'
                          : word.layout.w === 794 && word.layout.h === 1123
                            ? 'A4'
                            : 'custom'
            "
            @change="
              ($event.target as HTMLSelectElement).value === 'custom'
                ? (panel = '页面属性')
                : set('paper', ($event.target as HTMLSelectElement).value)
            "
          >
            <option value="A4">A4</option>
            <option value="A3">A3</option>
            <option value="A5">A5</option>
            <option value="Letter">Letter</option>
            <option value="Legal">Legal</option>
            <option value="Executive">Executive</option>
            <option value="B5">B5</option>
            <option value="custom">自定义…</option>
          </select></label
        >
        <button class="cmd" :disabled="!active" @click="toggleMenu('breaks', $event)">
          <FilePenLine />分隔符<ChevronDown />
        </button>
        <span v-if="word.sectionCount > 1" class="ribbon-stat">第 {{ word.sectionIndex + 1 }}/{{ word.sectionCount }} 节</span>
        <label
          >左缩进
          <select
            :disabled="!active"
            aria-label="左缩进"
            :value="prop('indent') || '0'"
            @change="
              set(
                'indent',
                String(Number(($event.target as HTMLSelectElement).value) - Number(prop('indent') || 0)),
              )
            "
          >
            <option value="0">0 字符</option>
            <option value="24">2 字符</option>
            <option value="48">4 字符</option>
            <option value="72">6 字符</option>
          </select></label
        >
        <label
          >右缩进
          <select
            :disabled="!active"
            aria-label="右缩进"
            :value="prop('rightIndent') || '0'"
            @change="
              set(
                'rightIndent',
                ($event.target as HTMLSelectElement).value === '0'
                  ? ''
                  : ($event.target as HTMLSelectElement).value,
              )
            "
          >
            <option value="0">0 字符</option>
            <option value="24">2 字符</option>
            <option value="48">4 字符</option>
            <option value="72">6 字符</option>
          </select></label
        >
        <label
          >段前间距
          <select
            :disabled="!active"
            :value="prop('before') || '0'"
            @change="
              set(
                'before',
                ($event.target as HTMLSelectElement).value === '0'
                  ? ''
                  : ($event.target as HTMLSelectElement).value,
              )
            "
          >
            <option v-for="n in ['0', '6', '12', '18', '24']" :value="n">{{ n }}pt</option>
          </select></label
        >
        <label
          >段后间距
          <select
            :disabled="!active"
            :value="prop('after') || '0'"
            @change="
              set(
                'after',
                ($event.target as HTMLSelectElement).value === '0'
                  ? ''
                  : ($event.target as HTMLSelectElement).value,
              )
            "
          >
            <option v-for="n in ['0', '6', '12', '18', '24']" :value="n">{{ n }}pt</option>
          </select></label
        >
        <button class="cmd" @click="panel = '页面属性'"><Palette />页面设置</button>
        <button class="cmd" @click="word.run('paragraph')"><SlidersHorizontal />段落选项</button>
        <button class="cmd" :disabled="!active" @click="word.run('tabs')">制表位</button>
      </template>
      <template v-else-if="sheet">
        <button class="cmd" :class="{ on: excelState?.gridlines }" @click="emit('action', 'toggleGridlines')">
          <Grid2X2 />网格线
        </button>
        <button class="cmd" :class="{ on: excelState?.headers }" @click="emit('action', 'toggleHeaders')">
          <Eye />行列标题
        </button>
        <button class="cmd" :class="{ on: excelState?.freezeTop }" @click="toggleMenu('freezePanes', $event)">
          <Lock />{{ excelState?.freezeLabel || '冻结窗格' }}<ChevronDown />
        </button>
        <button class="cmd" @click="emit('action', '打印')"><Printer />打印表格</button>
      </template>
    </template>
    <template v-else-if="tab === '公式' && sheet">
      <button
        v-for="[label, fn] in [
          ['自动求和 SUM', 'SUM'],
          ['平均值 AVG', 'AVERAGE'],
          ['计数 COUNT', 'COUNT'],
          ['最大值 MAX', 'MAX'],
          ['最小值 MIN', 'MIN'],
        ]"
        class="cmd"
        :disabled="!active"
        @click="emit('action', 'formula', fn)"
      >
        <Sigma />{{ label }}
      </button>
      <button
        class="cmd"
        :class="{ on: excelState?.showFormulas }"
        title="显示公式 (Ctrl+~)"
        @click="emit('action', 'toggleShowFormulas')"
      >
        <Code2 />显示公式
      </button>
      <button
        class="cmd"
        :class="{ on: panel === '名称与求值' }"
        @click="panel = panel === '名称与求值' ? '' : '名称与求值'"
      >
        <BookMarked />名称与求值
      </button>
    </template>
    <template v-else-if="tab === '数据' && sheet">
      <button class="cmd" :disabled="!active" @click="emit('action', 'sortAsc')">
        <ArrowDownAZ />升序 A→Z
      </button>
      <button class="cmd" :disabled="!active" @click="emit('action', 'sortDesc')">
        <ArrowUpAZ />降序 Z→A
      </button>
      <button class="cmd" :class="{ on: excelState?.filterOpen }" @click="emit('action', 'toggleFilter')">
        <Funnel />筛选行
      </button>
      <button class="cmd" :class="{ on: excelState?.nonEmptyOnly }" @click="emit('action', 'toggleNonEmpty')">
        <List />仅看非空
      </button>
      <button class="cmd" :disabled="!active" @click="emit('action', 'insertCol')">
        <Columns2 />插入列
      </button>
      <button class="cmd" :disabled="!active" @click="emit('action', 'deleteCol')">
        <Trash2 />删除列
      </button>
      <button class="cmd" @click="panel = '单元格属性'">
        <Sparkles />条件格式
      </button>
      <button
        class="cmd"
        :class="{ on: panel === '数据验证' }"
        @click="panel = panel === '数据验证' ? '' : '数据验证'"
      >
        <SlidersHorizontal />数据验证
      </button>
      <button class="cmd" :disabled="!active" @click="emit('action', 'removeDuplicates')">
        <FilterX />删除重复项
      </button>
      <button v-if="actor.role !== 'view'" class="cmd" @click="emit('action', '导出CSV')">
        <FileDown />导出 CSV
      </button>
    </template>
    <template v-else-if="tab === '设计' && ppt">
      <button
        v-for="[label, code, bg, fg] in pptThemes"
        class="cmd theme-chip"
        :class="{ on: (get('theme') || 'light') === code }"
        :disabled="!active"
        @click="emit('action', 'theme', code)"
      >
        <span class="swatch" :style="{ background: bg, color: fg }">Aa</span>{{ label }}
      </button>
      <button
        v-for="[label, code] in pptLayouts"
        class="cmd"
        :disabled="!active"
        @click="emit('action', 'layout', code)"
      >
        <PanelsTopLeft />{{ label }}
      </button>
    </template>
    <template v-else-if="tab === '切换' && ppt">
      <button
        v-for="[label, code] in [
          ['无切换', 'none'],
          ['淡入淡出', 'fade'],
          ['推入滑动', 'slide'],
          ['缩放切换', 'zoom'],
        ]"
        class="cmd"
        :class="{ on: (pptState?.transition || 'none') === code }"
        :disabled="!active"
        @click="emit('action', 'transition', code)"
      >
        <Sparkle />{{ label }}
      </button>
      <button class="cmd" @click="emit('action', '放映')"><Play />放映预览</button>
    </template>
    <template v-else-if="tab === '动画' && ppt">
      <button
        v-for="[label, code] in [
          ['无动画', 'none'],
          ['内容淡入', 'fadeIn'],
          ['上浮出现', 'riseUp'],
          ['缩放进入', 'zoomIn'],
        ]"
        class="cmd"
        :class="{ on: (pptState?.anim || 'none') === code }"
        :disabled="!active"
        @click="emit('action', 'anim', code)"
      >
        <Sparkles />{{ label }}
      </button>
      <button class="cmd" @click="emit('action', 'previewAnim')"><Play />预览动画</button>
    </template>
    <template v-else-if="tab === '视图'">
      <template v-if="fmt === 'docx'">
        <button
          class="cmd"
          :class="{ on: word.separatePages }"
          @click="word.separatePages = !word.separatePages"
        >
          <FileText />单独的页面
        </button>
        <button
          class="cmd"
          :class="{ on: uiState?.reading && !uiState?.immersive }"
          @click="emit('action', 'toggleReading')"
        >
          <BookOpen />阅读视图
        </button>
        <button
          class="cmd"
          :class="{ on: uiState?.immersive }"
          @click="emit('action', 'toggleImmersive')"
        >
          <BookOpenText />沉浸式阅读器
        </button>
        <label
          >缩放
          <select
            aria-label="视图缩放"
            :value="String(uiState?.zoom || 100)"
            @change="emit('action', 'setZoomVal', ($event.target as HTMLSelectElement).value)"
          >
            <option v-for="n in [50, 75, 100, 125, 150, 200]" :key="n" :value="n">{{ n }}%</option>
          </select></label
        >
        <button class="cmd" @click="emit('action', '还原')">100%</button>
        <button class="cmd" :class="{ on: uiState?.ruler }" @click="emit('action', '标尺')">
          <Ruler />标尺
        </button>
        <button
          class="cmd"
          :class="{ on: Boolean(word.nav) }"
          @click="word.nav = word.nav ? '' : '大纲'"
        >
          <ListTree />导航
        </button>
        <button class="cmd" @click="panel = '页面属性'">
          <FilePenLine />页眉和页脚
        </button>
        <button class="cmd" :class="{ on: uiState?.dark }" @click="emit('action', 'toggleDark')">
          <component :is="uiState?.dark ? Sun : Moon" />深色模式
        </button>
      </template>
      <template v-else>
        <button
          v-for="(icon, k) in {
            查找: Search,
            替换: Replace,
            缩小: Minus,
            放大: Plus,
            还原: RotateCcw,
          }"
          class="cmd"
          @click="emit('action', k)"
        >
          <component :is="icon" />{{ k }}
        </button>
        <button v-if="sheet" class="cmd" @click="panel = panel === '选区图表' ? '' : '选区图表'">
          <Sparkles />选区图表
        </button>
        <button
          v-if="ppt"
          class="cmd"
          :class="{ on: pptState?.slideSorter }"
          @click="emit('action', 'toggleSlideSorter')"
        >
          <LayoutGrid />幻灯片浏览
        </button>
        <button
          v-if="ppt"
          class="cmd"
          :class="{ on: panel === '幻灯片母版' }"
          @click="panel = panel === '幻灯片母版' ? '' : '幻灯片母版'"
        >
          <Palette />幻灯片母版
        </button>
        <button v-if="ppt" class="cmd" @click="emit('action', '放映')"><Presentation />幻灯片放映</button>
        <button class="cmd" @click="emit('action', 'toggleDark')">
          <component :is="uiState?.dark ? Sun : Moon" />{{ uiState?.dark ? '浅色界面' : '深色界面' }}
        </button>
        <button class="cmd" :class="{ on: uiState?.compact }" @click="emit('action', 'toggleCompact')">
          <Minimize2 />紧凑工具栏
        </button>
        <button class="cmd" @click="emit('action', 'shortcuts')"><Keyboard />快捷键</button>
      </template>
    </template>
    <template v-else-if="tab === '帮助'">
      <button class="cmd" @click="emit('action', 'shortcuts')"><HelpCircle />键盘快捷键与帮助</button>
      <button class="cmd" @click="panel = '设置'"><SlidersHorizontal />界面与辅助功能设置</button>
      <button v-if="fmt === 'docx'" class="cmd" @click="emit('action', 'stats')"><Hash />文档信息与字数</button>
      <a class="cmd" href="/office-static/core-office-source.zip" target="_blank" rel="noopener">
        <BookMarked />开源许可 · AGPLv3
      </a>
    </template>
    <template v-else-if="tab === '表格' && fmt === 'docx'">
      <div class="table-style-gallery" role="group" aria-label="表格样式">
        <button
          v-for="[label, code] in [
            ['网格表格', 'plain'],
            ['浅蓝表头', 'header'],
            ['条纹表格', 'striped'],
            ['深蓝表头', 'navy'],
            ['三线表', 'academic'],
          ]"
          :key="code"
          :title="label"
          :disabled="!active"
          class="table-thumb"
          :class="'tbl-' + code"
          @click="word.run('tableStyle', code)"
        >
          <span v-for="i in 9" :key="i"></span>
        </button>
      </div>
      <button class="cmd" :disabled="!active" @click="toggleMenu('tableOptions',$event)"><TableProperties/>样式选项<ChevronDown/></button>
      <button class="cmd" @click="toggleMenu('tableSelect',$event)"><BoxSelect/>选择<ChevronDown/></button>
      <button class="cmd" :disabled="!active || (!word.canMerge && !word.hasTableRectSel)" @click="word.run('tableOp','merge')"><Columns2/>合并单元格</button>
      <button class="cmd" :disabled="!active || !word.canMergeDown" @click="word.run('tableOp','mergeDown')"><Merge/>向下合并</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp','openSplit')"><Table2/>拆分单元格</button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('tableSort',$event)"><ArrowDownAZ/>排序<ChevronDown/></button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'rowAbove')"><Plus />上方插行</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'rowBelow')"><Plus />下方插行</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'colLeft')"><Columns2 />左侧插列</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'colRight')"><Columns2 />右侧插列</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'delRow')"><Minus />删行</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'delCol')"><Minus />删列</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'openDeleteCell')"><Trash2 />删除单元格</button>
      <button class="cmd" @click="word.run('selectTable')"><BoxSelect />全选表格</button>
      <button class="cmd danger" :disabled="!active" @click="word.run('tableOp', 'delTable')"><Trash2 />删表</button>
      <label class="ribbon-dim"
        >行高
        <input
          type="number"
          aria-label="表格行高（厘米）"
          :disabled="!active"
          step="0.2"
          min="0.6"
          max="15"
          :value="word.tableRowH ? Number((word.tableRowH * 2.54 / 96).toFixed(2)) : ''"
          placeholder="自动"
          @change="word.run('tableOp', 'setRowH:' + Math.round(Number(($event.target as HTMLInputElement).value) * 96 / 2.54))"
        />cm</label
      >
      <label class="ribbon-dim"
        >列宽
        <input
          type="number"
          aria-label="表格列宽（厘米）"
          :disabled="!active"
          step="0.2"
          min="0.8"
          max="20"
          :value="word.tableColW ? Number((word.tableColW * 2.54 / 96).toFixed(2)) : ''"
          placeholder="自动"
          @change="word.run('tableOp', 'setColW:' + Math.round(Number(($event.target as HTMLInputElement).value) * 96 / 2.54))"
        />cm</label
      >
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'distributeRows')">分布行</button>
      <button class="cmd" :disabled="!active" @click="word.run('tableOp', 'distributeCols')">分布列</button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('tableFit', $event)">自动调整<ChevronDown /></button>
      <button
        class="cmd"
        :disabled="!active"
        :class="{ on: word.tableRepeatHeader }"
        @click="word.run('tableOp', 'toggleRepeatHeader')"
      >
        重复标题行
      </button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('shading', $event)"><PaintBucket />底纹</button>
      <button
        v-for="(icon, k) in { left: AlignLeft, center: AlignCenter, right: AlignRight }"
        :key="k"
        class="cmd"
        :disabled="!active"
        :class="{ on: (prop('align') || 'left') === k }"
        :title="{ left: '单元格左对齐', center: '单元格居中', right: '单元格右对齐' }[k]"
        @click="set('align', k)"
      >
        <component :is="icon" />
      </button>
    </template>
    <template v-else-if="tab === '图片' && fmt === 'docx'">
      <button class="cmd" :disabled="!active" @click="toggleMenu('pictureWrap',$event)"><WrapText />文字环绕<ChevronDown /></button>
      <button
        class="cmd"
        :disabled="!active"
        :class="{ on: word.pictureAnchor === 'page' }"
        @click="word.run('pictureAnchor', word.pictureAnchor === 'page' ? 'text' : 'page')"
      >
        {{ word.pictureAnchor === 'page' ? '页面固定' : '随文字移动' }}
      </button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('pictureAlign',$event)"><AlignCenter />对齐<ChevronDown /></button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('pictureRot',$event)"><RotateCcw />旋转<ChevronDown /></button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('pictureCrop',$event)"><BoxSelect />裁剪<ChevronDown /></button>
      <button class="cmd" :disabled="!active" @click="toggleMenu('pictureBorder',$event)"><SquareDashed />图片边框<ChevronDown /></button>
      <button class="cmd" :disabled="!active" :class="{ on: word.pictureLock }" @click="word.run('pictureLock', word.pictureLock ? '0' : '1')"><Lock />锁定纵横比</button>
      <button class="cmd" :disabled="!active" @click="word.run('alt')"><Image />替换文字</button>
      <span class="ribbon-stat">宽 {{ word.pictureWidth }}px</span>
      <button class="cmd" :disabled="!active" @click="word.run('resizePicture', '-40')"><Minus />缩小</button>
      <button class="cmd" :disabled="!active" @click="word.run('resizePicture', '+40')"><Plus />放大</button>
      <button
        v-for="w in [160, 300, 440]"
        :key="w"
        class="cmd"
        :disabled="!active"
        :class="{ on: word.pictureWidth === w }"
        @click="word.run('resizePicture', String(w))"
      >
        {{ w }}px
      </button>
      <button class="cmd" :disabled="!active" @click="word.run('resetPicture')"><Eraser />重置图片</button>
      <button class="cmd" @click="panel = '图片属性'"><Image />图片属性</button>
      <button class="cmd danger" :disabled="!active" @click="word.run('delPicture')"><Trash2 />删除图片</button>
    </template>
    <template v-else-if="tab === '插入'"
      ><button v-if="ppt" class="cmd" @click="emit('action', '新幻灯片')" :disabled="!active">
        <SquarePlus />添加幻灯片</button
      ><button v-if="ppt" class="cmd" @click="emit('action', '复制幻灯片')" :disabled="!active">
        <Copy />复制当前页</button
      ><button v-if="ppt" class="cmd" :disabled="!active" @click="emit('action', 'addShape', 'textbox')">
        <TextCursorInput />文本框</button
      ><button v-if="ppt" class="cmd" :disabled="!active" @click="emit('action', 'pptImage')">
        <Image />图片</button
      ><button v-if="ppt" class="cmd" :disabled="!active" @click="emit('action', 'addShape', 'rect')">
        <RectangleHorizontal />插入形状</button
      ><button v-if="ppt" class="cmd" :disabled="!active" @click="emit('action', 'addShape', 'table')">
        <Table2 />插入表格</button
      ><button v-if="sheet" class="cmd" @click="panel = '选区图表'"><Sparkles />插入图表</button
      ><button v-if="sheet" class="cmd" :disabled="!active" @click="emit('action', '求和')">
        <Sigma />求和公式</button
      ><button class="cmd" title="批注" @click="panel = '讨论'" :disabled="actor.role === 'view'">
        <MessageSquare />批注</button
      ><template v-if="fmt === 'docx'">
        <button class="cmd" title="分页符" :disabled="!active" @click="word.run('pageBreak')"><FilePenLine />分页符</button>
        <button class="cmd" title="空白页" :disabled="!active" @click="word.run('blankPage')"><FilePlus2 />空白页</button>
        <button class="cmd" title="表格" :disabled="!active" @click="toggleMenu('tableSize', $event)">
          <Grid2X2 />表格<ChevronDown />
        </button>
        <button class="cmd" title="图片" :disabled="!active" @click="word.run('picture')"><Image />图片</button>
        <button class="cmd" title="绘图" :disabled="!active" @click="word.run('draw')"><PenTool />绘图</button>
        <button class="cmd" title="超链接" :disabled="!active" @click="word.run('link')"><Link2 />超链接</button>
        <button class="cmd" title="书签" @click="word.run('bookmark')"><BookMarked />书签</button>
        <button class="cmd" title="目录" :disabled="!active" @click="word.run('toc')"><BookMarked />目录</button>
        <button class="cmd" title="页眉和页脚" @click="panel = '页面属性'"><FileText />页眉和页脚</button>
        <button class="cmd" title="页码" :disabled="!active" @click="toggleMenu('pageNum', $event)">
          <Hash />页码<ChevronDown />
        </button>
        <button class="cmd" title="公式" :disabled="!active" @click="word.run('math')">
          <Sigma />公式
        </button>
        <button class="cmd" title="符号" :disabled="!active" @click="word.run('symbols')"><Omega />符号</button>
        <button class="cmd" title="表情符号" :disabled="!active" @click="toggleMenu('emoji', $event)">
          <Smile />表情符号<ChevronDown />
        </button>
        <button class="cmd" title="脚注" :disabled="!active" @click="word.run('footnote')"><FilePenLine />脚注</button>
        <button class="cmd" title="分隔线" :disabled="!active" @click="word.run('hr')"><Minus />分隔线</button>
        <button class="cmd" title="当前日期" :disabled="!active" @click="word.run('date')"><Calendar />当前日期</button>
      </template>
    </template>

    <!-- Ribbon Popovers -->
    </div>
    <div v-if="menu === 'styles'" class="pop pop-styles" :style="popStyle">
      <div class="pop-title">文档样式</div>
      <button v-if="fmt==='docx'" :disabled="!active" @click="(word.run('modifyStyle'),menu='')">新建 / 管理样式…</button>
      <button
        v-for="[label, code] in styles"
        :key="code"
        :disabled="!active"
        :class="['style-opt', 'st-' + (code || 'normal'), { active: (prop('style') || '') === code }]"
        @contextmenu.prevent="code.startsWith('h') && (word.run('modifyStyle',code),menu='')"
        @click="(set('style', code), (menu = ''))"
      >
        <span class="style-preview">{{ label }}</span>
        <small>{{ code === '' ? '正文' : code.toUpperCase() }}</small>
      </button>
      <template v-if="customStylesList.length">
        <hr />
        <div class="pop-title">自定义样式</div>
        <button
          v-for="cs in customStylesList"
          :key="cs.id"
          :disabled="!active"
          class="style-opt"
          :class="{ active: (prop('style') || '') === cs.id }"
          @contextmenu.prevent="(word.run('modifyStyle', cs.id), (menu = ''))"
          @click="(set('style', cs.id), (menu = ''))"
        >
          <span class="style-preview" :style="{ color: cs.color, fontWeight: cs.bold === '1' ? '700' : '400' }">{{
            cs.name
          }}</span>
          <small>自定义</small>
        </button>
      </template>
      <hr />
      <button :disabled="!active" @click="(reset(), (menu = ''))"><Eraser />清除所选内容的格式</button>
      <button @click="(word.run('paragraph'), (menu = ''))"><SlidersHorizontal />段落选项…</button>
      <button :disabled="!active" @click="(word.run('fontDialog'), (menu = ''))"><CaseSensitive />字体设置…</button>
    </div>
    <div v-else-if="menu === 'moreHome'" class="pop pop-menu more-home-pop" :style="popStyle" @pointerover="!($event.target as HTMLElement).closest('[aria-haspopup]') && (subMenu = '')"
      @wheel="subMenu = ''"  @touchmove="subMenu = ''">
      <div class="pop-title">撤消/剪贴板</div>
      <button aria-haspopup="menu" :aria-expanded="subMenu === 'clipboard'" @click="openSub('clipboard', $event)" @pointerenter="$event.pointerType === 'mouse' && openSub('clipboard', $event)" @keydown.right.prevent="openSub('clipboard', $event)">
        <Clipboard />剪贴板<ChevronRight class="sub-arrow" />
      </button>
      <button :disabled="!active" :class="{ active: !!word.painter }" @click="(word.run('painter'), menu = '')"><PaintRoller />格式刷</button>
      <hr />
      <div class="pop-title">字体</div>
      <label>字体名称<select :value="font" :disabled="!active" @change="set('font', ($event.target as HTMLSelectElement).value)">
        <optgroup v-for="g in fontGroups" :key="g.label" :label="g.label">
          <option v-for="f in g.items" :key="f" :style="{fontFamily:f}">{{ f }}</option>
        </optgroup>
      </select></label>
      <label>字号<select :value="size" :disabled="!active" @change="set('size', ($event.target as HTMLSelectElement).value)">
        <option v-for="n in [8,9,10,10.5,11,12,14,16,18,20,22,24,26,28,32,36,40,44,48,54,60,72,96]" :key="n">{{ n }}</option>
      </select></label>
      <button :disabled="!active" @click="set('size', String(Math.min(96, Math.floor(size) + 2)))"><span>A⁺</span>增加字号</button>
      <button :disabled="!active" @click="set('size', String(Math.max(8, Math.floor(size) - 2)))"><span>A⁻</span>减小字号</button>
      <button :disabled="!active" :class="{ active: prop('strike') === '1' }" @click="(set('strike', prop('strike') === '1' ? '' : '1'), (menu = ''))">
        <Strikethrough />删除线
      </button>
      <button :disabled="!active" :class="{ active: prop('script') === 'sub' }" @click="(set('script', prop('script') === 'sub' ? '' : 'sub'), (menu = ''))">
        <Subscript />下标
      </button>
      <button :disabled="!active" :class="{ active: prop('script') === 'sup' }" @click="(set('script', prop('script') === 'sup' ? '' : 'sup'), (menu = ''))">
        <Superscript />上标
      </button>
      <button :disabled="!active" aria-haspopup="menu" :aria-expanded="subMenu === 'case'" @click="openSub('case', $event)" @pointerenter="$event.pointerType === 'mouse' && openSub('case', $event)" @keydown.right.prevent="openSub('case', $event)">
        <CaseSensitive />更改大小写<ChevronRight class="sub-arrow" />
      </button>
      <button :disabled="!active" @click="toggleMenu('highlight', $event)"><Highlighter />突出显示</button>
      <button :disabled="!active" @click="toggleMenu('fontColor', $event)"><Baseline />字体颜色</button>
      <button :disabled="!active" @click="(reset(), (menu = ''))"><Eraser />清除格式</button>
      <button :disabled="!active" @click="(word.run('fontDialog'), (menu = ''))"><SlidersHorizontal />字体设置… (Ctrl+D)</button>
      <hr />
      <div class="pop-title">段落</div>
      <button :disabled="!active" @click="toggleMenu('numbers', $event)"><ListOrdered />编号与起始值…</button>
      <button :disabled="!active" @click="toggleMenu('multilist', $event)"><ListTree />多级列表与标题绑定…</button>
      <button :disabled="!active" :class="{ active: Boolean(prop('first')) }" @click="(set('first', prop('first') ? '' : '28'), (menu = ''))">
        <IndentIncrease />首行缩进
      </button>
      <button :class="{ active: word.showMarks }" @click="(word.run('showMarks'), (menu = ''))">
        <Pilcrow />显示/隐藏 ¶
      </button>
      <button :disabled="!active" @click="(word.run('sortParas', 'asc'), (menu = ''))"><ArrowDownAZ />段落升序 A→Z</button>
      <button @click="(word.run('paragraph'), (menu = ''))"><SlidersHorizontal />段落选项…</button>
      <hr />
      <div class="pop-title">编辑</div>
      <button @click="(emit('action', '查找'), (menu = ''))"><Search />查找 (Ctrl+F)</button>
      <button @click="(emit('action', '替换'), (menu = ''))"><Replace />替换 (Ctrl+H)</button>
      <button @click="(word.run('selectAll'), (menu = ''))"><BoxSelect />全选 (Ctrl+A)</button>
    </div>
    <div v-else-if="menu === 'multilist'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">多级列表（标题自动编号）</div>
      <button
        v-for="[label, val] in [
          ['无多级标题编号', ''],
          ['1 / 1.1 / 1.1.1（标题 1–6）', 'decimal'],
          ['第1章 / 1.1 / 1.1.1（标题 1–6）', 'chapter'],
          ['I. / A. / 1.（标题 1–6）', 'roman'],
        ]"
        :key="val || 'none'"
        :class="{ active: (word.layout.headingNum || '') === val }"
        :disabled="!active"
        @click="(word.run('pageProp', 'headingNum=' + val), (menu = ''))"
      >
        {{ label }}
      </button>
      <hr />
      <button :disabled="!active" @click="(word.run('multilist'), (menu = ''))">切换 / 递进层级</button>
      <button :disabled="!active" @click="(set('indent', '24'), (menu = ''))">降低列表级别（增加缩进）</button>
      <button :disabled="!active" @click="(set('indent', '-24'), (menu = ''))">提升列表级别（减少缩进）</button>
      <button :disabled="!active" @click="(word.run('listPreset', 'none'), (menu = ''))">无列表</button>
    </div>
    <div v-else-if="menu === 'lineSpacing'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">行距</div>
      <button
        v-for="n in ['1', '1.15', '1.5', '2', '2.5', '3']"
        :key="n"
        :class="{ active: (prop('line') || '1.5') === n }"
        @click="(set('line', n), (menu = ''))"
      >
        <span class="pop-check">{{ (prop('line') || '1.5') === n ? '✓' : '' }}</span>
        <span>{{ n }} 倍行距</span>
      </button>
      <hr />
      <button @click="(word.run('paragraph'), (menu = ''))">
        <span class="pop-check"></span>
        <span>行距选项…</span>
      </button>
    </div>
    <div v-else-if="menu === 'alignment'" class="pop pop-menu" :style="popStyle">
      <button v-for="(icon,k) in alignments" :key="k" :class="{active:(prop('align') || 'justify') === k}"
        :disabled="!active" @click="(set('align',k), menu = '')">
        <component :is="icon" />{{ {left:'左对齐',center:'居中',right:'右对齐',justify:'两端对齐'}[k] }}
      </button>
    </div>
    <div v-else-if="menu === 'fontColor'" class="pop" :style="popStyle">
      <ColorPalette :current="prop('color')" reset-label="自动颜色" @pick="(c) => (set('color', c), (menu = ''))" />
    </div>
    <div v-else-if="menu === 'highlight'" class="pop" :style="popStyle">
      <ColorPalette :current="prop('fill')" reset-label="无颜色" @pick="(c) => (set('fill', c), (menu = ''))" />
    </div>
    <div v-else-if="menu === 'shading'" class="pop" :style="popStyle">
      <ColorPalette
        :current="prop(fmt === 'docx' ? 'shading' : 'fill')"
        reset-label="无填充色"
        @pick="(c) => (set(fmt === 'docx' ? 'shading' : 'fill', c), (menu = ''))"
      />
    </div>
    <div v-else-if="menu === 'border'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">段落边框</div>
      <button :class="{ active: prop('border') === 'bottom' }" @click="(set('border', 'bottom'), (menu = ''))">
        <span class="pop-border-ico b-bottom"></span><span>下边框线</span>
      </button>
      <button :class="{ active: prop('border') === 'box' }" @click="(set('border', 'box'), (menu = ''))">
        <span class="pop-border-ico b-box"></span><span>外侧框线</span>
      </button>
      <button :class="{ active: prop('border') === 'left' }" @click="(set('border', 'left'), (menu = ''))">
        <span class="pop-border-ico b-left"></span><span>左侧引用线</span>
      </button>
      <hr />
      <button :class="{ active: !prop('border') }" @click="(set('border', ''), (menu = ''))">
        <span class="pop-border-ico b-none"></span><span>无框线</span>
      </button>
    </div>
    <div
      v-else-if="menu === 'tableSize'"
      class="pop table-grid-picker"
      :style="popStyle"
      @mouseleave="gridHover = [0, 0]"
    >
      <small>{{ gridHover[0] ? `插入 ${gridHover[0]} 行 × ${gridHover[1]} 列` : '插入表格' }}</small>
      <div class="table-grid">
        <template v-for="r in 8" :key="r">
          <button
            v-for="c in 10"
            :key="c"
            class="grid-cell"
            :class="{ lit: r <= gridHover[0] && c <= gridHover[1] }"
            :aria-label="`${r} 行 ${c} 列`"
            @focus="gridHover = [r, c]; gridIndex = (r - 1) * 10 + c - 1"
            :disabled="!active"
            :tabindex="gridIndex === (r - 1) * 10 + c - 1 ? 0 : -1"
            @keydown="moveGrid($event, r, c)"
            @mouseenter="gridHover = [r, c]"
            @click="(word.run('table', `${r}x${c}`), (menu = ''))"
          ></button>
        </template>
      </div>
      <button :disabled="!active" @click="menu = 'tableCustom'"><Table2 />选择行和列</button>
    </div>
    <form v-else-if="menu === 'tableCustom'" class="pop table-custom" :style="popStyle" role="dialog" aria-label="选择行和列" @submit.prevent="insertCustomTable">
      <strong>插入表格</strong>
      <label>列数 (1–16)<input v-model.number="cols" type="number" min="1" max="16" required /></label>
      <label>行数 (1–20)<input v-model.number="rows" type="number" min="1" max="20" required /></label>
      <small v-if="!validTable" role="alert">请输入范围内的整数</small>
      <footer><button type="button" @click="menu = 'tableSize'">返回</button><button class="primary" :disabled="!active || !validTable">插入</button></footer>
    </form>
    <div v-else-if="menu === 'pptArrange'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">对齐（{{ (pptState?.selectedShapeCount || 0) > 1 ? '相对所选对象' : '相对幻灯片' }}）</div>
      <button :disabled="!active" @click="(emit('action', 'arrangeShape', 'alignLeft'), (menu = ''))">左对齐</button>
      <button :disabled="!active" @click="(emit('action', 'arrangeShape', 'alignCenter'), (menu = ''))">水平居中</button>
      <button :disabled="!active" @click="(emit('action', 'arrangeShape', 'alignRight'), (menu = ''))">右对齐</button>
      <button :disabled="!active" @click="(emit('action', 'arrangeShape', 'alignTop'), (menu = ''))">顶端对齐</button>
      <button :disabled="!active" @click="(emit('action', 'arrangeShape', 'alignMiddle'), (menu = ''))">垂直居中</button>
      <button :disabled="!active" @click="(emit('action', 'arrangeShape', 'alignBottom'), (menu = ''))">底端对齐</button>
      <hr />
      <div class="pop-title">分布（需选 ≥3 个对象）</div>
      <button :disabled="!active || (pptState?.selectedShapeCount || 0) < 3" @click="(emit('action', 'arrangeShape', 'distributeH'), (menu = ''))">横向分布</button>
      <button :disabled="!active || (pptState?.selectedShapeCount || 0) < 3" @click="(emit('action', 'arrangeShape', 'distributeV'), (menu = ''))">纵向分布</button>
      <hr />
      <div class="pop-title">叠放次序与对象</div>
      <button :disabled="!active" @click="(emit('action', 'shapeOrder', 'front'), (menu = ''))">置于顶层</button>
      <button :disabled="!active" @click="(emit('action', 'shapeOrder', 'forward'), (menu = ''))">上移一层</button>
      <button :disabled="!active" @click="(emit('action', 'shapeOrder', 'backward'), (menu = ''))">下移一层</button>
      <button :disabled="!active" @click="(emit('action', 'shapeOrder', 'back'), (menu = ''))">置于底层</button>
      <button :disabled="!active" @click="(emit('action', 'duplicateShape'), (menu = ''))">复制对象</button>
      <button :disabled="!active" @click="(emit('action', 'toggleLockShape'), (menu = ''))">{{ pptState?.selectedLocked ? '解锁对象' : '锁定对象' }}</button>
      <hr />
      <div class="pop-title">组合</div>
      <button :disabled="!active || (pptState?.selectedShapeCount || 0) < 2" @click="(emit('action', 'groupShapes'), (menu = ''))">组合对象</button>
      <button :disabled="!active || !pptState?.selectedHasGroup" @click="(emit('action', 'ungroupShapes'), (menu = ''))">取消组合</button>
    </div>
    <div v-else-if="menu === 'freezePanes'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">冻结窗格</div>
      <button :disabled="!active" @click="(emit('action', 'freezePanes'), (menu = ''))">按当前选区冻结窗格</button>
      <button :disabled="!active" @click="(emit('action', 'freezeTopRow'), (menu = ''))">冻结首行</button>
      <button :disabled="!active" @click="(emit('action', 'freezeFirstCol'), (menu = ''))">冻结首列</button>
      <hr />
      <button :disabled="!active || !excelState?.freezeTop" @click="(emit('action', 'unfreeze'), (menu = ''))">取消冻结窗格</button>
    </div>
    <div v-else-if="menu === 'layout'" class="pop" :style="popStyle">
      <button v-for="[label, code] in pptLayouts" @click="(emit('action', 'layout', code), (menu = ''))">
        <Palette />{{ label }}
      </button>
    </div>
    <div v-else-if="menu === 'bullets'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">项目符号库</div>
      <div class="list-lib-grid">
        <button
          :class="{ active: prop('list') !== 'bullet' }"
          @click="(word.run('listPreset', 'none'), (menu = ''))"
        >
          <b>无</b><small>取消</small>
        </button>
        <button
          :class="{ active: prop('list') === 'bullet' && (!prop('listStyle') || prop('listStyle') === 'disc') }"
          @click="(word.run('listPreset', 'bullet:disc'), (menu = ''))"
        >
          <b>•</b><small>实心圆</small>
        </button>
        <button
          :class="{ active: prop('list') === 'bullet' && prop('listStyle') === 'circle' }"
          @click="(word.run('listPreset', 'bullet:circle'), (menu = ''))"
        >
          <b>◦</b><small>空心圆</small>
        </button>
        <button
          :class="{ active: prop('list') === 'bullet' && prop('listStyle') === 'square' }"
          @click="(word.run('listPreset', 'bullet:square'), (menu = ''))"
        >
          <b>▪</b><small>方块</small>
        </button>
      </div>
    </div>
    <div v-else-if="menu === 'numbers'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">编号库</div>
      <div class="list-lib-grid">
        <button
          :class="{ active: prop('list') !== 'number' }"
          @click="(word.run('listPreset', 'none'), (menu = ''))"
        >
          <b>无</b><small>取消</small>
        </button>
        <button
          :class="{ active: prop('list') === 'number' && (!prop('listStyle') || prop('listStyle') === 'decimal') }"
          @click="(word.run('listPreset', 'number:decimal'), (menu = ''))"
        >
          <b>1. 2.</b><small>数字</small>
        </button>
        <button
          :class="{ active: prop('list') === 'number' && prop('listStyle') === 'alpha' }"
          @click="(word.run('listPreset', 'number:alpha'), (menu = ''))"
        >
          <b>a. b.</b><small>小写字母</small>
        </button>
        <button
          :class="{ active: prop('list') === 'number' && prop('listStyle') === 'roman' }"
          @click="(word.run('listPreset', 'number:roman'), (menu = ''))"
        >
          <b>i. ii.</b><small>罗马</small>
        </button>
        <button
          :class="{ active: prop('list') === 'number' && prop('listStyle') === 'cjk' }"
          @click="(word.run('listPreset', 'number:cjk'), (menu = ''))"
        >
          <b>一、二</b><small>中文</small>
        </button>
      </div>
      <hr />
      <button :disabled="!active" @click="(word.run('listStart', '1'), (menu = ''))">重新开始于 1</button>
      <button :disabled="!active" @click="(word.run('listStart', ''), (menu = ''))">继续编号</button>
      <div class="inline-pair" style="padding: 4px 6px; gap: 4px; align-items: center">
        <input
          v-model.number="listStartVal"
          type="number"
          min="1"
          max="9999"
          aria-label="编号起始值"
          style="width: 68px; padding: 2px 5px; border: 1px solid #cbd5e1; border-radius: 3px"
        />
        <button
          type="button"
          :disabled="!active"
          @click="(word.run('listStart', String(Math.max(1, Math.min(9999, Math.round(listStartVal || 1))))), (menu = ''))"
        >
          设置编号值
        </button>
      </div>
    </div>
    <div v-else-if="menu === 'margins'" class="pop margin-presets" :style="popStyle">
      <button v-for="{name,vertical:v,horizontal:h} in marginPresets" :key="name" :disabled="!active"
        :aria-pressed="matchesMargin(v,h)" :class="{ active: matchesMargin(v,h) }"
        @click="(word.run('pageMargins', [v,v,h,h].join(',')), menu = '')">
        <span class="paper-sample" aria-hidden="true" :style="{ '--mx': Math.round(h/22) + 'px', '--my': Math.round(v/22) + 'px' }"></span>
        <span><b>{{ name }}</b><br />上: {{ cm(v) }} 厘米　下: {{ cm(v) }} 厘米<br />左: {{ cm(h) }} 厘米　右: {{ cm(h) }} 厘米</span>
      </button>
      <hr />
      <button @click="((panel = '页面属性'), (menu = ''))">自定义页边距…</button>
    </div>
    <div v-else-if="menu === 'orientation'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">纸张方向</div>
      <button
        :class="{ active: word.layout.h >= word.layout.w }"
        @click="(word.layout.w > word.layout.h && set('orientation', ''), (menu = ''))"
      >
        <span class="pop-check">{{ word.layout.h >= word.layout.w ? '✓' : '' }}</span>
        <span>纵向</span>
      </button>
      <button
        :class="{ active: word.layout.w > word.layout.h }"
        @click="(word.layout.h >= word.layout.w && set('orientation', ''), (menu = ''))"
      >
        <span class="pop-check">{{ word.layout.w > word.layout.h ? '✓' : '' }}</span>
        <span>横向</span>
      </button>
    </div>
    <div v-else-if="menu === 'breaks'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">分页与分栏</div>
      <button @click="(word.run('pageBreak'), (menu = ''))">插入分页符 (Ctrl+Enter)</button>
      <button @click="(word.run('colBreak'), (menu = ''))">插入分栏符</button>
      <button @click="(set('break', prop('break') ? '' : '1'), (menu = ''))">
        {{ prop('break') ? '取消段前分页' : '设置段前分页' }}
      </button>
      <hr />
      <div class="pop-title">分节符</div>
      <button @click="(word.run('secBreak', 'nextPage'), (menu = ''))">分节符（下一页）</button>
      <button @click="(word.run('secBreak', 'continuous'), (menu = ''))">分节符（连续）</button>
      <hr />
      <button @click="(word.run('hr'), (menu = ''))">插入水平分隔线</button>
    </div>
    <PageNumberMenu v-else-if="menu === 'pageNum'" :style="popStyle" @close="menu = ''" />
    <div v-else-if="menu==='pictureWrap'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">文字环绕</div>
      <button v-for="[label,key] in [['嵌入型',''],['四周型左对齐','left'],['四周型右对齐','right'],['衬于文字下方','behind'],['浮于文字上方','front'],['上下型','block']]" :key="label"
        :class="{active:word.pictureWrap===key}" :disabled="!active" @click="(word.run('pictureWrap',key),menu='')">
        <span class="wrap-sample" :class="key || 'inline'"></span>{{label}}
      </button>
    </div>
    <div v-else-if="menu==='pictureAlign'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">图片对齐</div>
      <button v-for="[label,key] in [['左对齐','left'],['水平居中','center'],['右对齐','right']]" :key="key"
        :class="{active:word.pictureAlign===key}" :disabled="!active" @click="(word.run('pictureAlign',key),menu='')">
        {{label}}
      </button>
    </div>
    <div v-else-if="menu==='pictureRot'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">图片旋转（当前 {{ word.pictureRot }}°）</div>
      <button :disabled="!active" @click="(word.run('pictureRot','+90'),menu='')">向右旋转 90°</button>
      <button :disabled="!active" @click="(word.run('pictureRot','-90'),menu='')">向左旋转 90°</button>
      <button :disabled="!active" @click="(word.run('pictureRot','180'),menu='')">旋转 180°</button>
      <hr />
      <button :disabled="!active" @click="(word.run('pictureRot','0'),menu='')">恢复 0°</button>
    </div>
    <div v-else-if="menu==='pictureCrop'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">图片裁剪（保留原图）</div>
      <button :disabled="!active" @click="(word.run('pictureCrop','0,0,0,0'),menu='')">无裁剪 (0%)</button>
      <button :disabled="!active" @click="(word.run('pictureCrop','10,10,10,10'),menu='')">四边裁剪 10%</button>
      <button :disabled="!active" @click="(word.run('pictureCrop','0,15,0,15'),menu='')">左右裁剪 15%</button>
      <button :disabled="!active" @click="(word.run('pictureCrop','15,0,15,0'),menu='')">上下裁剪 15%</button>
      <button :disabled="!active" @click="(word.run('pictureCrop','20,20,20,20'),menu='')">四边裁剪 20%</button>
    </div>
    <div v-else-if="menu==='pictureBorder'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">图片边框</div>
      <button :class="{active:!word.pictureBorder}" :disabled="!active" @click="(word.run('pictureBorder',''),menu='')">无边框</button>
      <button v-for="[label,key] in [['细边框 · 主题蓝','#185ABD:1'],['中边框 · 主题蓝','#185ABD:2'],['粗边框 · 主题蓝','#185ABD:4'],['深灰边框','#444444:2'],['强调红边框','#C42B1C:2']]" :key="key"
        :class="{active:word.pictureBorder===key}" :disabled="!active" @click="(word.run('pictureBorder',key),menu='')">
        {{label}}
      </button>
    </div>
    <div v-else-if="menu==='tableSelect'" class="pop pop-menu" :style="popStyle">
      <button v-for="[label,key] in [['表格','selectTable'],['列','selectCol'],['行','selectRow'],['单元格','selectCell']]" :key="key"
        @click="(word.run(key),menu='')">{{label}}</button>
    </div>
    <div v-else-if="menu==='tableOptions'" class="pop pop-menu table-options" :style="popStyle">
      <div class="pop-title">表格底纹</div>
      <label v-for="(label,key) in {H:'标题行',T:'汇总行',R:'镶边行',F:'第一列',L:'最后一列',C:'镶边列'}" :key="key">
        <input type="checkbox" v-model="tableFlags" :value="key" />{{label}}
      </label>
      <button :disabled="!active" @click="(word.run('tableOptions',tableFlags.join('')),menu='')">应用到当前表格</button>
    </div>
    <div v-else-if="menu==='tableFit'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">自动调整表格</div>
      <button :class="{ active: word.tableFit === 'content' }" :disabled="!active" @click="(word.run('tableOp','fitContent'),menu='')">
        根据内容自动调整表格
      </button>
      <button :class="{ active: !word.tableFit || word.tableFit === 'window' }" :disabled="!active" @click="(word.run('tableOp','fitWindow'),menu='')">
        根据窗口自动调整表格
      </button>
      <button :class="{ active: word.tableFit === 'fixed' }" :disabled="!active" @click="(word.run('tableOp','fitFixed'),menu='')">
        固定列宽
      </button>
    </div>
    <div v-else-if="menu==='tableSort'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">按当前列排序 · 保留首行</div>
      <button :disabled="!active" @click="(word.run('tableOp','asc'),menu='')">升序</button>
      <button :disabled="!active" @click="(word.run('tableOp','desc'),menu='')">降序</button>
    </div>
    <div v-else-if="menu==='markup'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">标记视图</div>
      <button v-for="[label,key] in [['所有标记','full'],['简单标记','simple']]" :key="key" :class="{active:word.markup===key}"
        @click="(word.markup=key,menu='')">{{label}} · {{key==='simple'?'仅显示页边修订线':'显示正文删除线与插入下划线'}}</button>
    </div>
    <div v-else-if="menu==='showMarkup'" class="pop pop-menu table-options" :style="popStyle">
      <div class="pop-title">标记类型</div>
      <label><input type="checkbox" v-model="word.showInsDel" />插入和删除</label>
      <label><input type="checkbox" v-model="word.showFmt" />格式更改</label>
      <hr />
      <div class="pop-title">批注框显示</div>
      <button
        v-for="[lbl, val] in [
          ['在批注框中显示修订', 'balloons'],
          ['以嵌入方式显示所有修订', 'inline'],
          ['仅在批注框中显示格式', 'fmtOnly'],
        ] as const"
        :key="val"
        :class="{ active: word.balloonMode === val }"
        @click="(word.balloonMode = val, (menu = ''))"
      >
        {{ lbl }}
      </button>
      <template v-if="reviewerNames.length">
        <hr />
        <div class="pop-title">特定审阅人</div>
        <label v-for="rn in reviewerNames" :key="rn">
          <input type="checkbox" :checked="!word.hiddenReviewers.includes(rn)" @change="toggleReviewer(rn)" />{{ rn }}
        </label>
      </template>
    </div>
    <div v-else-if="menu==='trackScope'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">跟踪修订{{ state.trackLocked ? '（已锁定）' : '' }}</div>
      <button
        :class="{ active: mode !== '建议' }"
        :disabled="!!pending || !!state.trackLocked"
        @click="(mode = '编辑', (word.trackScope = 'off'), (menu = ''))"
      >
        关闭{{ state.trackLocked ? '（已由所有者锁定）' : '' }}
      </button>
      <button
        :class="{ active: mode === '建议' && word.trackScope === 'all' }"
        :disabled="!!pending"
        @click="(mode = '建议', (word.trackScope = 'all'), (menu = ''))"
      >
        针对所有人
      </button>
      <button
        :class="{ active: mode === '建议' && word.trackScope !== 'all' }"
        :disabled="!!pending || !!state.trackLocked"
        @click="(mode = '建议', (word.trackScope = 'mine'), (menu = ''))"
      >
        只是我的
      </button>
      <template v-if="actor.role === 'owner'">
        <hr />
        <button
          :disabled="!!pending"
          @click="(word.run('trackLock', state.trackLocked ? '0' : '1'), (menu = ''))"
        >
          {{ state.trackLocked ? '解除锁定跟踪修订' : '锁定跟踪修订（禁止关闭）' }}
        </button>
      </template>
    </div>
    <div v-else-if="menu==='revAccept'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">接受修订</div>
      <button :disabled="readonly || !!pending" @click="(word.run('revAcceptNext'),menu='')">接受并移到下一条</button>
      <button :disabled="readonly || !!pending" @click="(word.run('revAcceptCurrent'),menu='')">接受当前修订</button>
      <button :disabled="readonly || !!pending" @click="(word.run('revAcceptShown'),menu='')">接受显示的所有修订</button>
      <button :disabled="readonly || !!pending" @click="(word.run('revAcceptAllStop'),menu='')">接受所有修订并停止跟踪</button>
    </div>
    <div v-else-if="menu==='revReject'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">拒绝修订</div>
      <button :disabled="readonly || !!pending" @click="(word.run('revRejectNext'),menu='')">拒绝并移到下一条</button>
      <button :disabled="readonly || !!pending" @click="(word.run('revRejectCurrent'),menu='')">拒绝当前修订</button>
      <button :disabled="readonly || !!pending" @click="(word.run('revRejectShown'),menu='')">拒绝显示的所有修订</button>
      <button :disabled="readonly || !!pending" @click="(word.run('revRejectAllStop'),menu='')">拒绝所有修订并停止跟踪</button>
    </div>
    <div v-else-if="menu === 'emoji'" class="pop pop-menu" :style="popStyle">
      <div class="pop-title">快捷表情符号</div>
      <div class="emoji-pop-grid">
        <button
          v-for="em in ['😀', '😊', '👍', '👏', '🎉', '✅', '❌', '⚠️', '📌', '💡', '🔥', '📅', '📊', '📝', '⭐', '❤️']"
          :key="em"
          @click="(word.run('insertText', em), (menu = ''))"
        >
          {{ em }}
        </button>
      </div>
    </div>
    <div v-if="menu === 'case' || subMenu" ref="subPanel" class="pop ribbon-child" role="menu"
      :style="subMenu ? subStyle : popStyle" @keydown.left.prevent="closeSub">
      <template v-if="subMenu === 'clipboard'">
        <button v-for="(icon,cmd) in {粘贴:Clipboard,剪切:Scissors,复制:Copy}" :key="cmd" :disabled="cmd !== '复制' && !active"
          @click="(emit('action',cmd), menu = '')"><component :is="icon" />{{ cmd }}</button>
      </template>
      <template v-else>
        <button v-for="(label,k) in cases" :key="k" :disabled="!active" @click="(word.run('case', k), menu = '')">{{ label }}</button>
      </template>
    </div>
  </div>
</template>
