<script setup lang="ts">
import OfficeBadge from './OfficeBadge.vue'
import AccountAssistant from "./AccountAssistant.vue"
import CloudDraft from "./CloudDraft.vue"
import {positions as numberPositions} from "./pageNumbers"
import { computed, nextTick, ref, watch, onMounted, onBeforeUnmount } from 'vue'
import {
  CloudCheck,
  Cloud,
  Share2,
  Grip,
  Settings,
  Check,
  Undo2,
  Redo2,
  Ellipsis,
  Search,
  MessageSquare,
  History,
  Info,
  Sparkles,
  Pilcrow,
  Table2,
  Image,
  Shapes,
  ChartColumn,
  FileText,
  Globe,
  BookOpen,
  Maximize2,
  ArrowRightLeft,
  Plus,
  Minus,
  ChevronLeft,
  ChevronRight,
  Menu,
  Presentation,
  PanelsTopLeft,
  Pencil,
  X,
  FilePenLine,
  ChevronDown,
  ListTree,
  Scissors,
  Copy,
  Clipboard,
  ClipboardType,
  Eraser,
  Merge,
  Sigma,
  ArrowDownAZ,
  ArrowUpAZ,
  Funnel,
  Trash2,
  LayoutGrid,
  RotateCw,
  AlignHorizontalJustifyCenter,
  AlignVerticalJustifyCenter,
  Layers,
  Lock,
  EyeOff,
  Play,
  CopyPlus,
  ArrowUp,
  ArrowDown,
  Columns2,
  Rows3,
  MessageSquarePlus,
  SlidersHorizontal,
  ArrowLeft,
  CloudCheck as CloudDoneIcon,
  FolderOpen,
  FileDown,
  Printer,
  Copy as CopyIcon,
  BookMarked,
  Accessibility,
  HelpCircle,
} from '@lucide/vue'
import {
  state,
  fmt,
  team,
  actor,
  members,
  target,
  readonly,
  denied,
  panel,
  error,
  edit,
  get,
  focus,
  flush,
  setValue,
  batchValues,
  save,
  saved,
  online,
  mode,
  pending,
  undo,
  undoable,
  redoable,
  drafts,
  fileMessage,
} from './session'
import Review from './Review.vue'
import Word from './Word.vue'
import { word } from './word'
import Ribbon from './Ribbon.vue'
import ExcelTools from './ExcelTools.vue'
import PptTools, { type SlideMaster, type SlideTableShape } from './PptTools.vue'
import ContextMenu, { type MenuItem } from './ContextMenu.vue'
import PageSetupDialog from './PageSetupDialog.vue'
import {
  cellInRange,
  evaluateCell,
  expandRange,
  formatCellValue,
  parseCell,
  shiftFormula,
  sheetKey,
  stripSheet,
  validateCellInput,
  FORMULA_CATALOG,
  type ChartDef,
  type DefinedNames,
  type DvRule,
  type SheetMeta,
} from './formula'

type SlideShape = {
  id: string
  kind:
    | 'rect'
    | 'circle'
    | 'arrow'
    | 'star'
    | 'diamond'
    | 'callout'
    | 'dashed'
    | 'line'
    | 'plus'
    | 'minus'
    | 'textbox'
    | 'image'
    | 'table'
  x: number
  y: number
  w: number
  h: number
  fill: string
  color?: string
  fontSize?: number
  text: string
  img?: string
  rows?: string[][]
  headerRow?: boolean
  rot?: number
  locked?: boolean
  groupId?: string
}

type CfRule = {
  id: string
  sheet: string
  col: string
  kind: 'gt' | 'lt' | 'dup' | 'bar'
  threshold: number
  color: string
}

const tab = ref('开始'),
  tabDir = ref(1),
  tabsEl = ref<HTMLElement>(),
  tabIndicator = ref({ left: 0, width: 0, visible: false }),
  zoom = ref(100),
  ruler = ref(false),
  thumbs = ref(true),
  slide = ref(1),
  query = ref(''),
  replacement = ref(''),
  matchCursor = ref(0),
  editingCell = ref(''),
  presenting = ref(false),
  presentBlank = ref<'' | 'black' | 'white'>(''),
  laserOn = ref(false),
  rangeAnchor = ref(''),
  draggingRange = ref(false)

// Common UI preferences & accessible dialogs (no window.prompt!)
const darkUi = ref(localStorage.getItem('co-dark') === '1'),
  renameDialog = ref<string | null>(null),
  sheetRenameDialog = ref<{ id: string; name: string } | null>(null),
  statsOpen = ref(false),
  shortcutsOpen = ref(false),
  fxOpen = ref(false)

// Excel multi-sheet, view, filter, fill-handle & col-resize states
const activeSheet = ref('s1'),
  showGridlines = ref(true),
  showHeaders = ref(true),
  freezeTop = ref(false),
  filterOpen = ref(false),
  filterCol = ref('A'),
  filterQuery = ref(''),
  nonEmptyOnly = ref(false),
  excelPainter = ref<Record<string, string> | null>(null),
  chartType = ref<'bar' | 'line'>('bar')

let fillDrag: { anchor: string; end: string } | null = null
const fillPreviewSet = ref<Set<string>>(new Set())
let colResize: { col: string; startX: number; origW: number } | null = null
const liveColW = ref<Record<string, number>>({})

// PowerPoint interactive shapes, inline edit, image upload & resize
const pptImageInput = ref<HTMLInputElement>(),
  xlsxImportInput = ref<HTMLInputElement>(),
  pptxImportInput = ref<HTMLInputElement>(),
  selectedShapeId = ref(''),
  selectedShapeIds = ref<string[]>([]),
  editingShapeId = ref(''),
  animReplay = ref(0)
let dragShape: {
  id: string
  mode: 'move' | 'resize'
  startX: number
  startY: number
  origX: number
  origY: number
  origW: number
  origH: number
  members?: Array<{ id: string; origX: number; origY: number; w: number; h: number }>
} | null = null
const liveShapeGeoms = ref<Record<string, { x: number; y: number; w: number; h: number }>>({})

const ctxMenu = ref<{ x: number; y: number; items: MenuItem[] } | null>(null)

const sheet = computed(() => fmt.value === 'xlsx'),
  ppt = computed(() => fmt.value === 'pptx')
const tabs = computed(() => [
  '文件',
  '开始',
  '插入',
  ...(sheet.value
    ? ['绘图', '布局', '公式', '数据']
    : ppt.value
      ? ['绘图', '设计', '切换', '动画']
      : ['布局', ...(word.inTable ? ['表格'] : []), ...(word.inPicture ? ['图片'] : []), '引用']),
  '协作',
  '视图',
  '帮助',
])
const viewportWidth = ref(innerWidth)
const visibleTabs = computed(() => {
  if (fmt.value !== 'docx' || viewportWidth.value > 700) return tabs.value
  const count = Math.max(2, Math.floor((viewportWidth.value - 212) / 46))
  const visible = tabs.value.slice(0, count)
  if (!visible.includes(tab.value)) visible[visible.length - 1] = tab.value
  return visible
})
const hiddenTabs = computed(() => tabs.value.filter(t => !visibleTabs.value.includes(t)))
const prevNonCtxTab = ref('开始')
watch(
  () => [fmt.value, word.inTable, word.inPicture] as const,
  ([f, inTbl, inPic], [, oldTbl, oldPic]) => {
    if (f !== 'docx') return
    if (inTbl && !oldTbl) {
      if (tab.value !== '表格' && tab.value !== '图片') prevNonCtxTab.value = tab.value
      tab.value = '表格'
    } else if (!inTbl && oldTbl && tab.value === '表格') {
      tab.value = prevNonCtxTab.value || '开始'
    }
    if (inPic && !oldPic) {
      if (tab.value !== '表格' && tab.value !== '图片') prevNonCtxTab.value = tab.value
      tab.value = '图片'
    } else if (!inPic && oldPic && tab.value === '图片') {
      tab.value = prevNonCtxTab.value || '开始'
    }
  },
)

const columns = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('')
const slides = computed(() => Number(get('slides') || 1))
const orderedSlides = computed<number[]>(() => {
  const raw = get('slideOrder')
  if (raw) {
    try {
      const arr = JSON.parse(raw) as number[]
      if (Array.isArray(arr) && arr.length) return arr
    } catch {}
  }
  return Array.from({ length: slides.value }, (_, i) => i + 1)
})
const currentSlidePos = computed(() => Math.max(0, orderedSlides.value.indexOf(slide.value)))
function updateTabIndicator() {
  nextTick(() => {
    const wrap = tabsEl.value
    const activeBtn = wrap?.querySelector<HTMLElement>('button.chosen')
    if (!wrap || !activeBtn) {
      tabIndicator.value = { left: 0, width: 0, visible: false }
      return
    }
    const pad = 11
    tabIndicator.value = {
      left: activeBtn.offsetLeft + pad,
      width: Math.max(12, activeBtn.offsetWidth - pad * 2),
      visible: true,
    }
  })
}

watch(orderedSlides, (list) => {
  if (list.length && !list.includes(slide.value)) selectSlide(list[0])
})
const sheetList = computed<SheetMeta[]>(() => {
  const raw = get('sheets')
  if (raw) {
    try {
      const parsed = JSON.parse(raw) as SheetMeta[]
      if (Array.isArray(parsed) && parsed.length) return parsed
    } catch {}
  }
  return [{ id: 's1', name: 'Sheet1' }]
})
watch(sheetList, (list) => {
  if (!list.some((s) => s.id === activeSheet.value)) activeSheet.value = list[0].id
})
const sk = (bare: string) => sheetKey(activeSheet.value, bare)

const remote = computed(() => members.value.filter((m) => m.id !== actor.value.id))
const failedAvatars = ref(new Set<string>())
const memberList = computed(() => [...new Map(members.value.map((m) => [m.id, m])).values()])
const currentDraft = computed(() => Object.keys(drafts).find((k) => drafts[k].blocked))
const scroll = ref<HTMLElement>(),
  stage = ref<HTMLElement>()
const documentLink = location.origin + location.pathname
const position = (s?: string) =>
  s === 'body'
    ? '正文'
    : s
        ?.replace('subtitle:', '副标题 ')
        .replace('title:', '标题 ')
        .replace('extra:', '右栏 ')
        .replace('notes:', '备注 ') || '在线'
const width = ref(900),
  height = ref(500)
const manualZoom = ref(false)
const actualZoom = computed(() => {
  if (fmt.value !== 'docx' || manualZoom.value || !word.workspaceWidth || (!word.nav && !panel.value))
    return zoom.value
  return Math.min(zoom.value, Math.max(45, Math.floor(((word.workspaceWidth - 26) * 100) / word.layout.w)))
})
const factor = computed(() => actualZoom.value / 100)
function setZoom(n: number) {
  manualZoom.value = true
  zoom.value = Math.max(30, Math.min(220, n))
}
function fitPageWidth() {
  if (fmt.value === 'docx') {
    manualZoom.value = false
    zoom.value = Math.max(
      30,
      Math.min(220, Math.floor((((scroll.value?.clientWidth || documentWidth()) - 48) * 100) / word.layout.w)),
    )
    return
  }
  setZoom(100)
}
const scale = computed(() => Math.min((width.value - 24) / 960, (height.value - 26) / 540) * factor.value)

// PowerPoint state
const slideTheme = computed(() => get('theme') || 'light')
const slideLayout = (i: number) => get('layout:' + i) || 'title'
const slideTransition = computed(() => get('transition:' + slide.value) || 'none')
const slideAnim = computed(() => get('anim:' + slide.value) || 'none')
const slideBg = (i: number) => get('bg:' + i) || ''
const isSlideHidden = (i: number) => get('hidden:' + i) === '1'
const deckFooter = computed<{ text: string; showNum: boolean; hideTitle: boolean }>(() => {
  const raw = get('footer')
  if (raw) {
    try {
      return { text: '', showNum: false, hideTitle: false, ...JSON.parse(raw) }
    } catch {}
  }
  return { text: '', showNum: false, hideTitle: false }
})
function saveDeckFooter(patch: Partial<{ text: string; showNum: boolean; hideTitle: boolean }>) {
  setValue('footer', JSON.stringify({ ...deckFooter.value, ...patch }))
}
const slideMaster = computed<SlideMaster>(() => {
  const raw = get('master')
  if (!raw) return {}
  try {
    const parsed = JSON.parse(raw)
    return parsed && typeof parsed === 'object' ? (parsed as SlideMaster) : {}
  } catch {
    return {}
  }
})
function saveSlideMaster(m: SlideMaster) {
  if (readonly.value) return
  const next = Object.keys(m).length ? JSON.stringify(m) : ''
  if (next !== get('master')) edit('master', next)
}
function slideBgStyle(i: number) {
  const bg = slideBg(i)
  if (!bg) return slideMaster.value.defaultBg ? { background: slideMaster.value.defaultBg } : undefined
  if (bg.startsWith('#')) return { background: bg }
  const grads: Record<string, string> = {
    grad1: 'linear-gradient(135deg,#1d4e89 0%,#00b2ca 100%)',
    grad2: 'linear-gradient(135deg,#4b2c5e 0%,#c85a7c 100%)',
    grad3: 'linear-gradient(135deg,#1f4037 0%,#99f2c8 100%)',
    grad4: 'linear-gradient(135deg,#f6d365 0%,#fda085 100%)',
  }
  return { background: grads[bg] || undefined }
}

const slideShapes = computed<SlideShape[]>(() => {
  if (!ppt.value) return []
  const raw = get('shapes:' + slide.value)
  if (!raw) return []
  try {
    return JSON.parse(raw) as SlideShape[]
  } catch {
    return []
  }
})
const selectedShape = computed(() => slideShapes.value.find((s) => s.id === selectedShapeId.value) || null)
const selectedShapes = computed(() => {
  const idSet = new Set(selectedShapeIds.value.length ? selectedShapeIds.value : selectedShapeId.value ? [selectedShapeId.value] : [])
  return slideShapes.value.filter((s) => idSet.has(s.id))
})
function selectSingleShape(id: string) {
  selectedShapeId.value = id
  selectedShapeIds.value = id ? [id] : []
}
function clearShapeSelection() {
  selectedShapeId.value = ''
  selectedShapeIds.value = []
  editingShapeId.value = ''
}
function saveShapes(list: SlideShape[]) {
  const key = 'shapes:' + slide.value
  const next = list.length ? JSON.stringify(list) : ''
  if (next !== get(key)) edit(key, next)
}
function addShape(kind: string, imgData?: string) {
  if (readonly.value) return
  const list = [...slideShapes.value]
  if (list.length >= 20) {
    error.value = '单页最多支持 20 个对象'
    return
  }
  const offset = (list.length % 5) * 26
  const item: SlideShape =
    kind === 'table'
      ? {
          id: 's' + Math.random().toString(36).slice(2, 8),
          kind: 'table',
          x: 120 + offset,
          y: 150 + offset,
          w: 460,
          h: 160,
          fill: slideMaster.value.accentColor || '#446995',
          color: '#1f2937',
          fontSize: 14,
          text: '',
          headerRow: true,
          rows: [
            ['标题 1', '标题 2', '标题 3'],
            ['', '', ''],
            ['', '', ''],
          ],
        }
      : {
          id: 's' + Math.random().toString(36).slice(2, 8),
          kind: kind as SlideShape['kind'],
          x: 130 + offset,
          y: 130 + offset,
          w: kind === 'line' ? 220 : kind === 'textbox' ? 260 : kind === 'image' ? 280 : 150,
          h: kind === 'line' ? 24 : kind === 'textbox' ? 76 : kind === 'image' ? 180 : 96,
          fill: kind === 'textbox' || kind === 'image' ? '' : '#446995',
          color: kind === 'textbox' ? '#1f2937' : '#ffffff',
          fontSize: kind === 'textbox' ? 20 : 16,
          text: kind === 'callout' ? '批注' : kind === 'textbox' ? '双击编辑文本' : '',
          ...(imgData ? { img: imgData } : {}),
        }
  list.push(item)
  saveShapes(list)
  selectSingleShape(item.id)
}
function updateTableCell(id: string, rIdx: number, cIdx: number, raw: string) {
  if (readonly.value) return
  const cur = slideShapes.value.find((s) => s.id === id)
  if (!cur || cur.kind !== 'table' || cur.locked || !cur.rows?.[rIdx]) return
  const val = raw.slice(0, 200)
  if (cur.rows[rIdx][cIdx] === val) return
  const nextRows = cur.rows.map((r, ri) => (ri === rIdx ? r.map((c, ci) => (ci === cIdx ? val : c)) : r))
  updateShape(id, { rows: nextRows })
}
function uploadPptImage(el: HTMLInputElement) {
  const file = el.files?.[0]
  el.value = ''
  if (!file) return
  if (file.size > 220000) {
    error.value = '幻灯片插图请小于 220 KB (PNG/JPEG)'
    return
  }
  const reader = new FileReader()
  reader.onload = () => {
    const data = String(reader.result)
    if (!/^data:image\/(png|jpeg);base64,/.test(data)) {
      error.value = '仅支持 PNG、JPEG 图片'
      return
    }
    addShape('image', data)
  }
  reader.readAsDataURL(file)
}
function updateShape(id: string, patch: Partial<SlideShape>) {
  if (readonly.value) return
  const cur = slideShapes.value.find((s) => s.id === id)
  if (!cur) return
  if (cur.locked && patch.locked === undefined && ('x' in patch || 'y' in patch || 'w' in patch || 'h' in patch || 'rot' in patch)) {
    error.value = '对象已锁定，请先解锁后再移动或调整大小'
    return
  }
  saveShapes(slideShapes.value.map((s) => (s.id === id ? { ...s, ...patch } : s)))
}
function reorderShape(id: string, toFront: boolean) {
  stepShapeOrder(id, toFront ? 'front' : 'back')
}
function stepShapeOrder(id: string, dir: 'front' | 'back' | 'forward' | 'backward') {
  if (readonly.value || !id) return
  const list = [...slideShapes.value]
  const idx = list.findIndex((s) => s.id === id)
  if (idx < 0) return
  if (dir === 'front') {
    const [item] = list.splice(idx, 1)
    list.push(item)
  } else if (dir === 'back') {
    const [item] = list.splice(idx, 1)
    list.unshift(item)
  } else if (dir === 'forward' && idx < list.length - 1) {
    ;[list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]
  } else if (dir === 'backward' && idx > 0) {
    ;[list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]
  } else {
    return
  }
  saveShapes(list)
}
function duplicateSelectedShapes() {
  if (readonly.value || !selectedShapes.value.length) return
  const list = [...slideShapes.value]
  const clones: SlideShape[] = []
  for (const s of selectedShapes.value) {
    if (list.length >= 20) {
      error.value = '单页最多支持 20 个对象'
      break
    }
    const { groupId: _dropGroup, ...baseShape } = s
    const copy: SlideShape = {
      ...baseShape,
      id: 's' + Math.random().toString(36).slice(2, 8),
      x: Math.min(920, Math.round(s.x + 24)),
      y: Math.min(500, Math.round(s.y + 24)),
      locked: false,
      ...(s.rows ? { rows: s.rows.map((r) => [...r]) } : {}),
    }
    list.push(copy)
    clones.push(copy)
  }
  if (!clones.length) return
  saveShapes(list)
  selectedShapeIds.value = clones.map((c) => c.id)
  selectedShapeId.value = clones[clones.length - 1].id
}
function groupSelectedShapes() {
  if (readonly.value) return
  const unlocked = selectedShapes.value.filter((s) => !s.locked)
  if (unlocked.length < 2) {
    error.value = '请先按住 Shift 选中至少 2 个未锁定对象后再组合'
    return
  }
  const gid = 'g' + Math.random().toString(36).slice(2, 8)
  const ids = new Set(unlocked.map((s) => s.id))
  saveShapes(slideShapes.value.map((s) => (ids.has(s.id) ? { ...s, groupId: gid } : s)))
  selectedShapeIds.value = unlocked.map((s) => s.id)
  selectedShapeId.value = unlocked[unlocked.length - 1].id
}
function ungroupSelectedShapes() {
  if (readonly.value) return
  const gids = new Set(selectedShapes.value.map((s) => s.groupId).filter((g): g is string => Boolean(g)))
  if (!gids.size) return
  const next = slideShapes.value.map((s) => {
    if (!s.groupId || !gids.has(s.groupId) || s.locked) return s
    const { groupId: _drop, ...rest } = s
    return rest
  })
  saveShapes(next)
}
function toggleLockSelectedShapes() {
  if (readonly.value || !selectedShapes.value.length) return
  const ids = new Set(selectedShapes.value.map((s) => s.id))
  const nextLocked = !selectedShapes.value.every((s) => s.locked)
  saveShapes(slideShapes.value.map((s) => (ids.has(s.id) ? { ...s, locked: nextLocked } : s)))
}
function arrangeShapes(op: string) {
  if (readonly.value || !selectedShapes.value.length) return
  const sel = selectedShapes.value
  const unlocked = sel.filter((s) => !s.locked)
  if (!unlocked.length) {
    error.value = '所选对象已锁定，请先解锁'
    return
  }
  const updates = new Map<string, Partial<SlideShape>>()
  if (op === 'distributeH' || op === 'distributeV') {
    if (sel.length < 3) {
      error.value = '分布需要至少选中 3 个对象（按住 Shift 点击多选）'
      return
    }
    if (op === 'distributeH') {
      const sorted = [...sel].sort((a, b) => a.x - b.x || a.y - b.y)
      const first = sorted[0],
        last = sorted[sorted.length - 1]
      const middle = sorted.slice(1, -1)
      const middleW = middle.reduce((acc, s) => acc + s.w, 0)
      const span = last.x - (first.x + first.w)
      const gap = (span - middleW) / (sorted.length - 1)
      let cursor = first.x + first.w + gap
      for (const m of middle) {
        if (!m.locked) updates.set(m.id, { x: Math.max(0, Math.min(920, Math.round(cursor))) })
        cursor += m.w + gap
      }
    } else {
      const sorted = [...sel].sort((a, b) => a.y - b.y || a.x - b.x)
      const first = sorted[0],
        last = sorted[sorted.length - 1]
      const middle = sorted.slice(1, -1)
      const middleH = middle.reduce((acc, s) => acc + s.h, 0)
      const span = last.y - (first.y + first.h)
      const gap = (span - middleH) / (sorted.length - 1)
      let cursor = first.y + first.h + gap
      for (const m of middle) {
        if (!m.locked) updates.set(m.id, { y: Math.max(0, Math.min(500, Math.round(cursor))) })
        cursor += m.h + gap
      }
    }
  } else {
    // 1 shape: relative to slide canvas (960x540); 2+ shapes: relative to selection bounding box.
    const minX = sel.length === 1 ? 0 : Math.min(...sel.map((s) => s.x))
    const maxX = sel.length === 1 ? 960 : Math.max(...sel.map((s) => s.x + s.w))
    const minY = sel.length === 1 ? 0 : Math.min(...sel.map((s) => s.y))
    const maxY = sel.length === 1 ? 540 : Math.max(...sel.map((s) => s.y + s.h))
    const midX = (minX + maxX) / 2
    const midY = (minY + maxY) / 2
    for (const s of unlocked) {
      if (op === 'alignLeft') updates.set(s.id, { x: Math.round(minX) })
      else if (op === 'alignCenter') updates.set(s.id, { x: Math.round(midX - s.w / 2) })
      else if (op === 'alignRight') updates.set(s.id, { x: Math.round(maxX - s.w) })
      else if (op === 'alignTop') updates.set(s.id, { y: Math.round(minY) })
      else if (op === 'alignMiddle') updates.set(s.id, { y: Math.round(midY - s.h / 2) })
      else if (op === 'alignBottom') updates.set(s.id, { y: Math.round(maxY - s.h) })
    }
  }
  if (!updates.size) return
  saveShapes(slideShapes.value.map((s) => (updates.has(s.id) ? { ...s, ...updates.get(s.id) } : s)))
}
function deleteShape(id: string) {
  if (readonly.value) return
  const targetIds = selectedShapeIds.value.includes(id) ? selectedShapeIds.value : [id]
  const idSet = new Set(targetIds)
  const lockedHit = slideShapes.value.some((s) => idSet.has(s.id) && s.locked)
  const remaining = slideShapes.value.filter((s) => !idSet.has(s.id) || s.locked)
  if (remaining.length === slideShapes.value.length) {
    if (lockedHit) error.value = '对象已锁定，请先解锁后再删除'
    return
  }
  if (lockedHit) error.value = '已跳过锁定对象，解锁后可删除'
  saveShapes(remaining)
  selectedShapeIds.value = selectedShapeIds.value.filter((x) => remaining.some((s) => s.id === x))
  if (!selectedShapeIds.value.includes(selectedShapeId.value)) {
    selectedShapeId.value = selectedShapeIds.value[selectedShapeIds.value.length - 1] || ''
  }
  if (editingShapeId.value && !remaining.some((s) => s.id === editingShapeId.value)) editingShapeId.value = ''
}
function startShapeDrag(e: PointerEvent, s: SlideShape, mode: 'move' | 'resize' = 'move') {
  if (presenting.value || editingShapeId.value === s.id) return
  if (mode === 'move' && (e.shiftKey || e.ctrlKey || e.metaKey)) {
    if (selectedShapeIds.value.includes(s.id)) {
      selectedShapeIds.value = selectedShapeIds.value.filter((id) => id !== s.id)
      selectedShapeId.value = selectedShapeIds.value[selectedShapeIds.value.length - 1] || ''
    } else {
      selectedShapeIds.value = [...selectedShapeIds.value, s.id]
      selectedShapeId.value = s.id
    }
    return
  }
  if (mode === 'move' && s.groupId) {
    const grp = slideShapes.value.filter((x) => x.groupId === s.groupId)
    selectedShapeIds.value = grp.map((x) => x.id)
    selectedShapeId.value = s.id
  } else {
    selectSingleShape(s.id)
  }
  if (readonly.value || s.locked) return
  const moving =
    mode === 'move' && s.groupId
      ? slideShapes.value.filter((x) => x.groupId === s.groupId && !x.locked)
      : [s]
  dragShape = {
    id: s.id,
    mode,
    startX: e.clientX,
    startY: e.clientY,
    origX: s.x,
    origY: s.y,
    origW: s.w,
    origH: s.h,
    members: moving.map((m) => ({ id: m.id, origX: m.x, origY: m.y, w: m.w, h: m.h })),
  }
  const initGeoms: Record<string, { x: number; y: number; w: number; h: number }> = {}
  for (const m of moving) initGeoms[m.id] = { x: m.x, y: m.y, w: m.w, h: m.h }
  liveShapeGeoms.value = initGeoms
}
function moveShapeDrag(e: PointerEvent) {
  if (!dragShape) return
  const sc = Math.max(0.1, scale.value)
  const dx = (e.clientX - dragShape.startX) / sc
  const dy = (e.clientY - dragShape.startY) / sc
  if (dragShape.mode === 'move') {
    const next: Record<string, { x: number; y: number; w: number; h: number }> = {}
    for (const m of dragShape.members || []) {
      next[m.id] = {
        x: Math.max(0, Math.min(920, Math.round(m.origX + dx))),
        y: Math.max(0, Math.min(500, Math.round(m.origY + dy))),
        w: m.w,
        h: m.h,
      }
    }
    liveShapeGeoms.value = next
  } else {
    liveShapeGeoms.value = {
      [dragShape.id]: {
        x: dragShape.origX,
        y: dragShape.origY,
        w: Math.max(40, Math.min(900, Math.round(dragShape.origW + dx))),
        h: Math.max(24, Math.min(500, Math.round(dragShape.origH + dy))),
      },
    }
  }
}
function endShapeDrag() {
  if (!dragShape) return
  const geoms = liveShapeGeoms.value
  const orig = dragShape
  dragShape = null
  liveShapeGeoms.value = {}
  if (orig.mode === 'move' && orig.members && orig.members.length > 1) {
    let changed = false
    for (const m of orig.members) {
      const g = geoms[m.id]
      if (g && (g.x !== m.origX || g.y !== m.origY)) changed = true
    }
    if (changed) {
      saveShapes(
        slideShapes.value.map((s) => {
          const g = geoms[s.id]
          return g ? { ...s, x: g.x, y: g.y } : s
        }),
      )
    }
    return
  }
  const g = geoms[orig.id]
  if (g && (g.x !== orig.origX || g.y !== orig.origY || g.w !== orig.origW || g.h !== orig.origH)) {
    updateShape(orig.id, { x: g.x, y: g.y, w: g.w, h: g.h })
  }
}
const showFormulas = ref(false),
  slideSorter = ref(false),
  readingView = ref(false),
  immersiveView = ref(false),
  zoomMenuOpen = ref(false),
  fileMenuOpen = ref(false),
  appLauncherOpen = ref(false),
  navHeadingFilter = ref(''),
  cfDraft = ref<{ kind: CfRule['kind']; threshold: number; color: string }>({
    kind: 'gt',
    threshold: 100,
    color: '#ffe082',
  })

watch(
  [tab, tabs, fileMenuOpen, visibleTabs],
  ([nextT], [prevT]) => {
    if (typeof nextT === 'string' && typeof prevT === 'string' && nextT !== prevT) {
      const a = tabs.value.indexOf(prevT)
      const b = tabs.value.indexOf(nextT)
      if (a >= 0 && b >= 0) tabDir.value = b >= a ? 1 : -1
    }
    updateTabIndicator()
  },
  { immediate: true },
)
watch(width, updateTabIndicator)

function shapeBox(s: SlideShape) {
  const g = liveShapeGeoms.value[s.id] || s
  return {
    left: g.x + 'px',
    top: g.y + 'px',
    width: g.w + 'px',
    height: g.h + 'px',
    transform: s.rot ? `rotate(${s.rot}deg)` : undefined,
  }
}

// Slide order operations
function addNewSlide() {
  if (readonly.value || slides.value >= 100) return
  const nextId = slides.value + 1
  const nextOrder = [...orderedSlides.value, nextId]
  batchValues(
    [
      { target: 'slides', value: String(nextId) },
      { target: 'slideOrder', value: JSON.stringify(nextOrder) },
    ],
    '新建幻灯片',
  )
  watch(
    orderedSlides,
    (list) => {
      if (list.includes(nextId)) selectSlide(nextId)
    },
    { once: true },
  )
}
function duplicateCurrentSlide() {
  if (readonly.value || slides.value >= 100) return
  const src = slide.value
  const nextId = slides.value + 1
  const list = [...orderedSlides.value]
  const idx = list.indexOf(src)
  list.splice(idx >= 0 ? idx + 1 : list.length, 0, nextId)
  const ops: { target: string; value: string }[] = [
    { target: 'slides', value: String(nextId) },
    { target: 'slideOrder', value: JSON.stringify(list) },
  ]
  for (const fieldName of [
    'title',
    'subtitle',
    'extra',
    'notes',
    'layout',
    'transition',
    'anim',
    'shapes',
    'bg',
  ]) {
    const val = get(fieldName + ':' + src)
    if (val) ops.push({ target: fieldName + ':' + nextId, value: val })
  }
  batchValues(ops, `复制第 ${idx + 1} 页`)
  watch(
    orderedSlides,
    (l) => {
      if (l.includes(nextId)) selectSlide(nextId)
    },
    { once: true },
  )
}
function deleteSlide(targetId = slide.value) {
  if (readonly.value || orderedSlides.value.length <= 1) return
  const list = orderedSlides.value.filter((n) => n !== targetId)
  setValue('slideOrder', JSON.stringify(list))
  if (slide.value === targetId) selectSlide(list[0])
}
function moveSlideOrder(targetId: number, delta: number) {
  if (readonly.value) return
  const list = [...orderedSlides.value]
  const idx = list.indexOf(targetId)
  const next = idx + delta
  if (idx < 0 || next < 0 || next >= list.length) return
  ;[list[idx], list[next]] = [list[next], list[idx]]
  setValue('slideOrder', JSON.stringify(list))
}
function stepPresentation(delta: number) {
  const list = orderedSlides.value.filter((id) => !isSlideHidden(id))
  if (!list.length) return
  const idx = list.indexOf(slide.value)
  const nextIdx = Math.max(0, Math.min(list.length - 1, (idx < 0 ? 0 : idx) + delta))
  selectSlide(list[nextIdx])
}

function resolveDraft(keepMine: boolean) {
  const key = currentDraft.value
  if (!key) return
  error.value = ''
  if (!keepMine) {
    delete drafts[key]
    return
  }
  drafts[key].base = state.value.rev[key] || 0
  drafts[key].epoch = state.value.epoch
  drafts[key].blocked = false
  flush(key)
}

// Excel selection & sheets
const selected = computed(() => target.value)
const selectedBare = computed(() => stripSheet(selected.value))
const selectedCells = computed(() => {
  if (!sheet.value) return []
  const prefix = activeSheet.value === 's1' ? '' : activeSheet.value + '!'
  const cells = rangeAnchor.value ? expandRange(rangeAnchor.value, selectedBare.value, prefix) : []
  return cells.length ? cells : [selected.value]
})
const selectedSet = computed(() => new Set(selectedCells.value))
const selectionLabel = computed(() =>
  selectedCells.value.length > 1
    ? stripSheet(selectedCells.value[0]) +
      ':' +
      stripSheet(selectedCells.value[selectedCells.value.length - 1])
    : selectedBare.value,
)

const commentedCells = computed(() => {
  const set = new Set<string>()
  for (const t of Object.values(state.value.threads || {})) {
    if (!t.resolved && t.target) set.add(t.target)
  }
  return set
})

function switchSheet(id: string) {
  activeSheet.value = id
  const cell = sheetKey(id, 'A1')
  rangeAnchor.value = 'A1'
  focus(cell)
}
function addSheet() {
  if (readonly.value || sheetList.value.length >= 12) return
  const used = new Set(sheetList.value.map((s) => s.id))
  let n = sheetList.value.length + 1
  while (used.has('s' + n)) n++
  const id = 's' + n
  const next = [...sheetList.value, { id, name: 'Sheet' + n }]
  setValue('sheets', JSON.stringify(next))
  switchSheet(id)
}
function renameSheetCommit() {
  const d = sheetRenameDialog.value
  if (!d) return
  const name = d.name.trim()
  if (name) {
    const next = sheetList.value.map((s) => (s.id === d.id ? { ...s, name: name.slice(0, 30) } : s))
    setValue('sheets', JSON.stringify(next))
  }
  sheetRenameDialog.value = null
}
function deleteSheet(id: string) {
  if (readonly.value || sheetList.value.length <= 1) return
  const next = sheetList.value.filter((s) => s.id !== id)
  setValue('sheets', JSON.stringify(next))
  if (activeSheet.value === id) switchSheet(next[0].id)
}
function colWidthPx(c: string) {
  const key = sk('colW:' + c)
  return liveColW.value[key] ?? (Number(get(key)) || 68)
}
function startColResize(e: PointerEvent, c: string) {
  if (readonly.value) return
  colResize = { col: c, startX: e.clientX, origW: colWidthPx(c) }
}
function moveColResize(e: PointerEvent) {
  if (!colResize) return
  const nextW = Math.max(
    38,
    Math.min(360, Math.round(colResize.origW + (e.clientX - colResize.startX) / factor.value)),
  )
  liveColW.value = { ...liveColW.value, [sk('colW:' + colResize.col)]: nextW }
}
function endColResize() {
  if (!colResize) return
  const key = sk('colW:' + colResize.col)
  const w = liveColW.value[key]
  colResize = null
  if (w && String(w) !== get(key)) setValue(key, String(w))
}

// Fill handle drag
function startFillHandle() {
  if (readonly.value || !sheet.value) return
  fillDrag = { anchor: selectedBare.value, end: selectedBare.value }
  fillPreviewSet.value = new Set([selected.value])
}
function updateFillPreview(bare: string) {
  if (!fillDrag) return
  fillDrag.end = bare
  const prefix = activeSheet.value === 's1' ? '' : activeSheet.value + '!'
  fillPreviewSet.value = new Set(expandRange(fillDrag.anchor, bare, prefix))
}
function commitFillHandle() {
  if (!fillDrag) return
  const p1 = parseCell(fillDrag.anchor)
  const p2 = parseCell(fillDrag.end)
  fillDrag = null
  fillPreviewSet.value = new Set()
  if (!p1 || !p2 || (p1[0] === p2[0] && p1[1] === p2[1])) return
  const srcKey = sk(columns[p1[0]] + p1[1])
  const srcRaw = get(srcKey)
  const srcNum = Number(srcRaw)
  const isSeqNum = srcRaw !== '' && !srcRaw.startsWith('=') && Number.isFinite(srcNum)
  const c1 = Math.min(p1[0], p2[0]),
    c2 = Math.max(p1[0], p2[0]),
    r1 = Math.min(p1[1], p2[1]),
    r2 = Math.max(p1[1], p2[1])
  const ops: { target: string; value: string }[] = []
  let step = 0
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const k = sk(columns[c] + r)
      if (k === srcKey) {
        step++
        continue
      }
      const val = srcRaw.startsWith('=')
        ? shiftFormula(srcRaw, c - p1[0], r - p1[1], 0, 1)
        : isSeqNum
          ? String(srcNum + (r - p1[1]) + (c - p1[0]))
          : srcRaw
      ops.push({ target: k, value: val })
      step++
    }
  }
  if (ops.length && step > 1) batchValues(ops, '自动填充')
}

// Excel cell merging map
const mergeInfo = computed(() => {
  const spans = new Map<string, [number, number]>()
  const hidden = new Set<string>()
  if (!sheet.value) return { spans, hidden }
  const prefix = activeSheet.value === 's1' ? '' : activeSheet.value + '!'
  for (const k of Object.keys(state.value.values)) {
    if (!k.endsWith('@span')) continue
    const cell = k.slice(0, -5)
    if (activeSheet.value === 's1' ? cell.includes('!') : !cell.startsWith(prefix)) continue
    const raw = get(k)
    const m = /^(\d+)x(\d+)$/.exec(raw)
    const parsed = parseCell(cell)
    if (!m || !parsed) continue
    const cs = Number(m[1]),
      rs = Number(m[2])
    if (cs <= 1 && rs <= 1) continue
    spans.set(cell, [cs, rs])
    for (let r = parsed[1]; r < parsed[1] + rs; r++) {
      for (let c = parsed[0]; c < parsed[0] + cs; c++) {
        const covered = prefix + columns[c] + r
        if (covered !== cell) hidden.add(covered)
      }
    }
  }
  return { spans, hidden }
})
const isSelectedMerged = computed(() => Boolean(get(selected.value + '@span')))

function toggleMerge() {
  if (readonly.value || !sheet.value) return
  if (get(selected.value + '@span')) {
    setValue(selected.value + '@span', '')
    return
  }
  if (selectedCells.value.length < 2) {
    error.value = '请先拖选或 Shift+点击选中多个单元格后再合并居中'
    return
  }
  const p1 = parseCell(selectedCells.value[0])
  const p2 = parseCell(selectedCells.value[selectedCells.value.length - 1])
  if (!p1 || !p2) return
  const cs = p2[0] - p1[0] + 1
  const rs = p2[1] - p1[1] + 1
  const topLeft = sk(columns[p1[0]] + p1[1])
  batchValues(
    [
      { target: topLeft + '@span', value: `${cs}x${rs}` },
      { target: topLeft + '@align', value: 'center' },
    ],
    '合并居中',
  )
  selectCell(columns[p1[0]] + p1[1])
}

const visibleRows = computed(() => {
  const rows: number[] = []
  for (let r = 1; r <= 100; r++) {
    if (r > 1 && filterOpen.value && filterQuery.value.trim()) {
      const v = display(sk(filterCol.value + r))
      if (!v.toLowerCase().includes(filterQuery.value.trim().toLowerCase())) continue
    }
    if (nonEmptyOnly.value) {
      let has = false
      for (let c = 0; c < 26; c++) {
        if (get(sk(columns[c] + r)) !== '') {
          has = true
          break
        }
      }
      if (!has) continue
    }
    rows.push(r)
  }
  return rows.length ? rows : [1]
})

const sheetStats = computed(() => {
  if (!sheet.value || selectedCells.value.length <= 1) return null
  const nums: number[] = []
  let nonEmpty = 0
  for (const c of selectedCells.value) {
    const v = evaluateCell(c, get, sheetList.value, definedNames.value)
    if (v !== '') nonEmpty++
    const n = Number(v)
    if (v !== '' && Number.isFinite(n)) nums.push(n)
  }
  if (!nonEmpty) return null
  const sum = nums.reduce((a, b) => a + b, 0)
  return {
    count: nonEmpty,
    sum: nums.length ? Number(sum.toFixed(6)) : null,
    avg: nums.length ? Number((sum / nums.length).toFixed(4)) : null,
  }
})

const dvRules = computed<DvRule[]>(() => {
  const raw = get('dv')
  if (!raw) return []
  try {
    const list = JSON.parse(raw)
    return Array.isArray(list) ? (list as DvRule[]) : []
  } catch {
    return []
  }
})
const sheetCharts = computed<ChartDef[]>(() => {
  const raw = get('charts')
  if (!raw) return []
  try {
    const list = JSON.parse(raw)
    return Array.isArray(list) ? (list as ChartDef[]) : []
  } catch {
    return []
  }
})
const definedNames = computed<DefinedNames>(() => {
  const raw = get('names')
  if (!raw) return {}
  try {
    const obj = JSON.parse(raw)
    return obj && typeof obj === 'object' && !Array.isArray(obj) ? (obj as DefinedNames) : {}
  } catch {
    return {}
  }
})
const activeSelectedDv = computed(() =>
  sheet.value
    ? dvRules.value.find((r) => r.sheet === activeSheet.value && cellInRange(selectedBare.value, r.range))
    : undefined,
)
function dvRuleForKey(key: string): DvRule | undefined {
  if (!sheet.value || !dvRules.value.length) return undefined
  const sh = key.includes('!') ? key.split('!', 2)[0] : 's1'
  const bare = stripSheet(key)
  return dvRules.value.find((r) => r.sheet === sh && cellInRange(bare, r.range))
}
function editCell(key: string, val: string, inputEl?: HTMLInputElement | null): boolean {
  const rule = dvRuleForKey(key)
  if (rule && val !== '' && !val.startsWith('=')) {
    const res = validateCellInput(val, rule)
    if (!res.ok) {
      error.value = res.message || '输入不符合数据验证规则'
      if (inputEl) inputEl.value = get(key)
      return false
    }
  }
  edit(key, val)
  return true
}
function typeCell(e: Event, key: string) {
  if ((e as InputEvent).isComposing) return
  editCell(key, field(e), e.target as HTMLInputElement)
}

const chartSeries = computed(() => {
  if (!sheet.value) return []
  const out: { label: string; value: number }[] = []
  const parsed = selectedCells.value.map(parseCell).filter((x): x is [number, number] => Boolean(x))
  const cols = [...new Set(parsed.map((p) => p[0]))].sort((a, b) => a - b)
  const rows = [...new Set(parsed.map((p) => p[1]))].sort((a, b) => a - b)
  if (cols.length >= 2 && rows.length >= 2) {
    for (const r of rows) {
      const label = display(sk(columns[cols[0]] + r)) || `第${r}行`
      const val = Number(evaluateCell(sk(columns[cols[1]] + r), get, sheetList.value, definedNames.value))
      if (Number.isFinite(val)) out.push({ label, value: val })
    }
  } else {
    for (let r = 1; r <= 20; r++) {
      const rawA = evaluateCell(sk('A' + r), get, sheetList.value, definedNames.value)
      const rawB = evaluateCell(sk('B' + r), get, sheetList.value, definedNames.value)
      const numB = Number(rawB)
      const numA = Number(rawA)
      if (rawB !== '' && Number.isFinite(numB)) out.push({ label: rawA || `行${r}`, value: numB })
      else if (rawA !== '' && Number.isFinite(numA)) out.push({ label: `A${r}`, value: numA })
    }
  }
  return out.slice(0, 12)
})
const chartMax = computed(() => Math.max(1, ...chartSeries.value.map((d) => Math.abs(d.value))))

const layoutOptions = { classic: '经典功能区', single: '单行功能区' }
const displayOptions = { always: '始终显示功能区', tabs: '仅显示选项卡', auto: '自动调整' }
const ribbonStyle = ref(localStorage.getItem('co-layout') === 'classic' ? 'classic' : 'single')
const ribbonDisplay = ref(
  localStorage.getItem('co-display') || (localStorage.getItem('co-compact') === '1' ? 'tabs' : 'auto'),
)
const layoutOpen = ref(false),
  peek = ref(false),
  shortWindow = ref(innerHeight < 480)
const compactRibbon = computed(
  () => ribbonDisplay.value === 'tabs' || (ribbonDisplay.value === 'auto' && shortWindow.value),
)
const ribbonVisible = computed(() => !compactRibbon.value || peek.value)
watch(ribbonStyle, (v) => localStorage.setItem('co-layout', v))
watch(ribbonDisplay, (v) => localStorage.setItem('co-display', v))
const strip = ref<HTMLElement>(),
  canScrollLeft = ref(false),
  canScrollRight = ref(false)
function updateOverflow() {
  const el = strip.value?.querySelector('.ribbon')
  canScrollLeft.value = !!el && el.scrollLeft > 1
  canScrollRight.value = !!el && el.scrollLeft + el.clientWidth < el.scrollWidth - 1
}
function scrollTools(dir: number) {
  const el = strip.value?.querySelector('.ribbon')
  if (el) el.scrollBy({ left: dir * Math.max(120, el.clientWidth * 0.72), behavior: 'smooth' })
}
const stripObserver = new ResizeObserver(updateOverflow)
watch(strip, (el) => {
  stripObserver.disconnect()
  if (el) stripObserver.observe(el)
})
watch([tab, ribbonStyle, ribbonVisible, fmt], () =>
  nextTick(() => {
    if (strip.value) stripObserver.observe(strip.value)
    updateOverflow()
  }),
)
onBeforeUnmount(() => stripObserver.disconnect())
const tabsOpen = ref(false)
watch(ribbonStyle, () => nextTick(() => strip.value?.querySelector('.ribbon')?.scrollTo(0, 0)))
function chooseTab(t: string) {
  tabsOpen.value = false
  tab.value = t
  peek.value = true
  layoutOpen.value = false
  nextTick(() => document.querySelector('.ribbon')?.scrollTo(0, 0))
}
function openSearch() {
  if (fmt.value === 'docx') word.nav = '查找'
  else panel.value = '查找'
  nextTick(() => document.querySelector<HTMLInputElement>('.find-panel input')?.focus())
}
function togglePane(name: string) {
  if (name === '段落属性') {
    word.run('paragraph')
    return
  }
  if (fmt.value === 'docx' && ['查找', '大纲'].includes(name)) {
    word.nav = word.nav === name ? '' : name
    return
  }
  panel.value = panel.value === name ? '' : name
}
function resizeRibbon() {
  viewportWidth.value = innerWidth
  tabsOpen.value = false
  shortWindow.value = innerHeight < 480
  peek.value = false
}
function closeLayout(e: PointerEvent) {
  const el = e.target as Element
  if (!el.closest('.more-tabs,.tabs-menu')) tabsOpen.value = false
  if (!el.closest('.layout-toggle,.settings,.layout-menu')) layoutOpen.value = false
  if (!el.closest('.file-menu-pop,.tabs')) fileMenuOpen.value = false
  if (!el.closest('.app-launcher-pop,.launcher')) appLauncherOpen.value = false
  if (!el.closest('.zoom-pop-wrap')) zoomMenuOpen.value = false
}
const toolInput = ref<HTMLInputElement>(),
  toolQuery = ref(''),
  searchOpen = ref(false)
function leaveSearch(e: FocusEvent) {
  if (!(e.currentTarget as HTMLElement).contains(e.relatedTarget as Node | null)) searchOpen.value = false
}
const matches = computed(() => {
  const commands: Array<{ label: string; run: () => void }> = []
  function add(label: string, fn: () => void) {
    commands.push({
      label,
      run() {
        searchOpen.value = false
        toolQuery.value = ''
        toolInput.value?.blur()
        fn()
      },
    })
  }
  add('查找与替换', openSearch)
  if (actor.value.role !== 'view') {
    add('批注与讨论', () => (panel.value = '讨论'))
    add('版本历史', () => (panel.value = '历史'))
    add('修订与审阅', () => (panel.value = '修订'))
    if (fmt.value === 'docx') {
      if (!readonly.value) add('导入 DOCX', () => word.run('import'))
      add('导出 DOCX', () => word.run('export'))
    }
    if (sheet.value) {
      if (!readonly.value) add('导入 XLSX', () => action('导入XLSX'))
      add('导出 XLSX', () => action('导出XLSX'))
      add('冻结窗格（按当前选区）', () => action('freezePanes'))
      add('冻结首行', () => action('freezeTopRow'))
      add('冻结首列', () => action('freezeFirstCol'))
      add('取消冻结窗格', () => action('unfreeze'))
      add('数据验证', () => (panel.value = '数据验证'))
      add('名称管理器与公式求值', () => (panel.value = '名称与求值'))
      add('持久化图表', () => (panel.value = '选区图表'))
    }
    if (ppt.value) {
      if (!readonly.value) add('导入 PPTX', () => action('导入PPTX'))
      add('导出 PPTX', () => action('导出PPTX'))
      add('幻灯片母版', () => (panel.value = '幻灯片母版'))
    }
  }
  if (fmt.value === 'docx') {
    add('页面属性 · 页边距、页眉和页脚', () => (panel.value = '页面属性'))
    add('AI 助手', () => (panel.value = 'AI 助手'))
    add('段落属性', () => word.run('paragraph'))
    add('文档大纲', () => (word.nav = '大纲'))
    add('字数统计', () => (statsOpen.value = true))
  }
  add('键盘快捷键帮助', () => action('shortcuts'))
  add('共享与成员', () => (panel.value = '成员'))
  add('打印', () => action('打印'))
  add('功能区布局', () => (layoutOpen.value = true))
  for (const name of tabs.value) add(name + '选项卡', () => chooseTab(name))
  return commands
    .filter((c) => c.label.toLowerCase().includes(toolQuery.value.trim().toLowerCase()))
    .slice(0, 8)
})
const uiState = computed(() => ({
  dark: darkUi.value,
  compact: compactRibbon.value,
  reading: readingView.value,
  immersive: immersiveView.value,
  ruler: ruler.value,
  zoom: actualZoom.value,
}))
type ProofIssue = { kind: string; detail: string; start: number; end: number }
const proofIssues = computed<ProofIssue[]>(() => {
  if (fmt.value !== 'docx') return []
  const text = get('body')
  const out: ProofIssue[] = []
  const dup = /([\u4e00-\u9fa5])\1|(\b[A-Za-z]{2,}\b)\s+\2/gi
  let m: RegExpExecArray | null
  while ((m = dup.exec(text)) && out.length < 24) {
    if (m[1] && '人人天天年年常常慢慢渐渐仅仅微微悄悄哈哈嘻嘻嘿嘿看看说说想想试试走走停停'.includes(m[1] + m[1]))
      continue
    out.push({ kind: '重复用词', detail: `“${m[0]}” 疑似重复`, start: m.index, end: m.index + m[0].length })
  }
  const sp = / {2,}/g
  while ((m = sp.exec(text)) && out.length < 30) {
    out.push({ kind: '多余空格', detail: `连续 ${m[0].length} 个空格`, start: m.index, end: m.index + m[0].length })
  }
  const mixed = /[\u4e00-\u9fa5][,;!?][\u4e00-\u9fa5]/g
  while ((m = mixed.exec(text)) && out.length < 36) {
    out.push({ kind: '标点混用', detail: `中文语境使用了半角标点 “${m[0]}”`, start: m.index + 1, end: m.index + 2 })
  }
  return out
})
const freezeSpec = computed(() => {
  if (!sheet.value) return { rows: 0, cols: 0 }
  const raw = get(sk('freeze'))
  if (raw && /^\d{1,2},\d{1,2}$/.test(raw)) {
    const [r, c] = raw.split(',').map(Number)
    return { rows: r, cols: c }
  }
  return freezeTop.value ? { rows: 1, cols: 0 } : { rows: 0, cols: 0 }
})
const frozenColOffsets = computed(() => {
  const out: Record<string, number> = {}
  let left = showHeaders.value ? 36 : 0
  for (let i = 0; i < freezeSpec.value.cols && i < columns.length; i++) {
    out[columns[i]] = left
    left += colWidthPx(columns[i])
  }
  return out
})
const excelState = computed(() => ({
  filterOpen: filterOpen.value,
  nonEmptyOnly: nonEmptyOnly.value,
  gridlines: showGridlines.value,
  headers: showHeaders.value,
  freezeTop: freezeSpec.value.rows > 0 || freezeSpec.value.cols > 0,
  freezeLabel:
    freezeSpec.value.rows > 0 && freezeSpec.value.cols > 0
      ? `冻结 ${freezeSpec.value.rows}行${freezeSpec.value.cols}列`
      : freezeSpec.value.rows > 0
        ? `冻结前 ${freezeSpec.value.rows} 行`
        : freezeSpec.value.cols > 0
          ? `冻结前 ${freezeSpec.value.cols} 列`
          : '冻结窗格',
  merged: isSelectedMerged.value,
  painter: Boolean(excelPainter.value),
  showFormulas: showFormulas.value,
}))
const pptState = computed(() => ({
  transition: slideTransition.value,
  anim: slideAnim.value,
  canDeleteSlide: orderedSlides.value.length > 1,
  slideSorter: slideSorter.value,
  selectedShapeCount: selectedShapes.value.length,
  selectedLocked: selectedShapes.value.length > 0 && selectedShapes.value.every((s) => Boolean(s.locked)),
  selectedHasGroup: selectedShapes.value.some((s) => Boolean(s.groupId)),
}))

const cfRules = computed<CfRule[]>(() => {
  const raw = get('cf')
  if (!raw) return []
  try {
    const list = JSON.parse(raw)
    return Array.isArray(list) ? list : []
  } catch {
    return []
  }
})
const activeSheetCf = computed(() => cfRules.value.filter((r) => r.sheet === activeSheet.value))
const cfColStats = computed(() => {
  const counts = new Map<string, Map<string, number>>()
  const maxPos = new Map<string, number>()
  if (!sheet.value || !activeSheetCf.value.length) return { counts, maxPos }
  const cols = new Set(activeSheetCf.value.map((r) => r.col))
  for (const col of cols) {
    const freq = new Map<string, number>()
    let hi = 0
    for (let r = 1; r <= 100; r++) {
      const v = evaluateCell(sk(col + r), get, sheetList.value, definedNames.value).trim()
      if (!v) continue
      freq.set(v, (freq.get(v) || 0) + 1)
      const n = Number(v)
      if (Number.isFinite(n) && n > hi) hi = n
    }
    counts.set(col, freq)
    maxPos.set(col, hi)
  }
  return { counts, maxPos }
})
function addCfRule() {
  if (readonly.value || cfRules.value.length >= 12) return
  const col = selectedBare.value[0] || 'A'
  const rule: CfRule = {
    id: 'cf' + Date.now().toString(36).slice(-5),
    sheet: activeSheet.value,
    col,
    kind: cfDraft.value.kind,
    threshold: Number.isFinite(Number(cfDraft.value.threshold)) ? Number(cfDraft.value.threshold) : 0,
    color: /^#[0-9a-fA-F]{6}$/.test(cfDraft.value.color) ? cfDraft.value.color : '#ffe082',
  }
  setValue('cf', JSON.stringify([...cfRules.value, rule]))
}
function removeCfRule(id: string) {
  if (readonly.value) return
  const next = cfRules.value.filter((r) => r.id !== id)
  setValue('cf', next.length ? JSON.stringify(next) : '')
}
function cfOverlay(key: string): { backgroundColor?: string; backgroundImage?: string } {
  if (!sheet.value || !activeSheetCf.value.length) return {}
  const bare = stripSheet(key)
  const col = bare[0]
  const rules = activeSheetCf.value.filter((r) => r.col === col)
  if (!rules.length) return {}
  const raw = evaluateCell(key, get, sheetList.value, definedNames.value).trim()
  if (!raw) return {}
  const num = Number(raw)
  let bg: string | undefined
  let img: string | undefined
  for (const rule of rules) {
    if (rule.kind === 'gt' && Number.isFinite(num) && num > rule.threshold) bg = rule.color
    else if (rule.kind === 'lt' && Number.isFinite(num) && num < rule.threshold) bg = rule.color
    else if (rule.kind === 'dup' && (cfColStats.value.counts.get(col)?.get(raw) || 0) >= 2) bg = rule.color
    else if (rule.kind === 'bar' && Number.isFinite(num) && num > 0) {
      const hi = cfColStats.value.maxPos.get(col) || 1
      const pct = Math.max(4, Math.min(100, Math.round((num / hi) * 100)))
      img = `linear-gradient(to right, ${rule.color}77 ${pct}%, transparent ${pct}%)`
    }
  }
  return { backgroundColor: bg, backgroundImage: img }
}

const footerText = computed(() =>
  ppt.value
    ? '幻灯片第' + (currentSlidePos.value + 1) + '张，共' + orderedSlides.value.length + '张'
    : '第 ' + word.current + ' 页，共 ' + word.pages + ' 页',
)
function style(key: string) {
  const p = (s: string) => get(key + '@' + s)
  const cf = sheet.value ? cfOverlay(key) : {}
  const isPptTitle = ppt.value && key.startsWith('title:')
  const isPptBody = ppt.value && (key.startsWith('subtitle:') || key.startsWith('extra:'))
  const masterFont = isPptTitle
    ? slideMaster.value.titleFont
    : isPptBody
      ? slideMaster.value.bodyFont
      : undefined
  const masterColor = isPptTitle
    ? slideMaster.value.titleColor
    : isPptBody
      ? slideMaster.value.bodyColor
      : undefined
  return {
    fontWeight: p('bold') ? 'bold' : 'normal',
    fontStyle: p('italic') ? 'italic' : 'normal',
    textDecoration: [p('underline') ? 'underline' : '', p('strike') ? 'line-through' : ''].join(' '),
    fontFamily: p('font') || masterFont || undefined,
    fontSize: p('size') ? p('size') + 'pt' : undefined,
    color: p('color') || masterColor || undefined,
    backgroundColor: p('fill') || cf.backgroundColor || undefined,
    backgroundImage: cf.backgroundImage || undefined,
    textAlign: (p('align') || undefined) as 'left' | undefined,
    verticalAlign: (p('valign') || undefined) as 'middle' | undefined,
  }
}
function field(e: Event) {
  return (e.target as HTMLInputElement).value
}
function type(e: Event, key: string) {
  if ((e as InputEvent).isComposing) return
  edit(key, field(e))
}
function selectSlide(i: number) {
  slide.value = i
  clearShapeSelection()
  focus('title:' + i)
}
function jump(key: string) {
  if (sheet.value) {
    editingCell.value = ''
    if (key.includes('!')) activeSheet.value = key.split('!', 2)[0]
    else activeSheet.value = 's1'
    nextTick(() =>
      document.getElementById(stripSheet(key))?.scrollIntoView({ block: 'nearest', inline: 'nearest' }),
    )
  } else if (ppt.value && key.includes(':')) slide.value = Number(key.split(':')[1])
  else word.run('select')
}
function selectCell(bare: string, extend = false) {
  editingCell.value = ''
  const full = sk(bare)
  if (!extend) rangeAnchor.value = bare
  else if (!rangeAnchor.value) rangeAnchor.value = selectedBare.value
  focus(full)
  if (excelPainter.value && !readonly.value) {
    const sample = excelPainter.value
    excelPainter.value = null
    const ops = Object.entries(sample)
      .filter(([p, v]) => get(full + '@' + p) !== v)
      .map(([p, v]) => ({ target: full + '@' + p, value: v }))
    if (ops.length) batchValues(ops, '格式刷')
  }
  nextTick(() => document.getElementById(bare)?.focus({ preventScroll: true }))
}
function move(dx: number, dy: number, extend = false) {
  const c = selectedBare.value
  const bare =
    columns[Math.max(0, Math.min(25, columns.indexOf(c[0]) + dx))] +
    Math.max(1, Math.min(100, Number(c.slice(1)) + dy))
  selectCell(bare, extend)
  jump(sk(bare))
}
function cellKey(e: KeyboardEvent) {
  if (e.isComposing) return
  if (e.ctrlKey || e.metaKey) {
    const k = e.key.toLowerCase()
    if (!readonly.value && ['b', 'i', 'u'].includes(k)) {
      e.preventDefault()
      const map: Record<string, string> = { b: 'bold', i: 'italic', u: 'underline' }
      const p = map[k]
      action('cellStyle', p + '=' + (get(selected.value + '@' + p) === '1' ? '' : '1'))
      return
    }
    if (!readonly.value && k === ';') {
      e.preventDefault()
      setValue(selected.value, new Date().toISOString().slice(0, 10))
      return
    }
    if (!readonly.value && (k === 'd' || k === 'r') && selectedCells.value.length > 1) {
      e.preventDefault()
      const first = selectedCells.value[0]
      const src = get(first)
      const ops = selectedCells.value.slice(1).map((c) => ({ target: c, value: src }))
      batchValues(ops, k === 'd' ? '向下填充' : '向右填充')
      return
    }
    if (k === '`' || k === '~') {
      e.preventDefault()
      showFormulas.value = !showFormulas.value
      return
    }
    if (k === 'c') {
      e.preventDefault()
      copyCells()
      return
    }
    if (k === 'v' && !readonly.value) {
      e.preventDefault()
      pasteCells(e.shiftKey)
      return
    }
    return
  }
  if (e.key === 'Enter' || e.key === 'Tab') {
    e.preventDefault()
    flush(selected.value)
    const d = e.shiftKey ? -1 : 1
    move(e.key === 'Tab' ? d : 0, e.key === 'Enter' ? d : 0)
  } else if (!editingCell.value) {
    if (e.key.startsWith('Arrow')) {
      e.preventDefault()
      move(
        Number(e.key === 'ArrowRight') - Number(e.key === 'ArrowLeft'),
        Number(e.key === 'ArrowDown') - Number(e.key === 'ArrowUp'),
        e.shiftKey,
      )
    } else if (!readonly.value) {
      if (e.key === 'Delete' || e.key === 'Backspace') {
        const ops = selectedCells.value.filter((c) => get(c) !== '').map((c) => ({ target: c, value: '' }))
        if (ops.length) batchValues(ops, '清除内容')
      } else if (e.key === 'F2' || e.key.length === 1) {
        e.preventDefault()
        openCell()
        if (e.key.length === 1) edit(selected.value, e.key)
      }
    }
  }
}
async function copyCells() {
  const parsed = selectedCells.value.map(parseCell).filter((x): x is [number, number] => Boolean(x))
  if (!parsed.length) return
  const c1 = Math.min(...parsed.map((p) => p[0])),
    c2 = Math.max(...parsed.map((p) => p[0])),
    r1 = Math.min(...parsed.map((p) => p[1])),
    r2 = Math.max(...parsed.map((p) => p[1]))
  const lines: string[] = []
  for (let r = r1; r <= r2; r++) {
    const row: string[] = []
    for (let c = c1; c <= c2; c++) row.push(evaluateCell(sk(columns[c] + r), get, sheetList.value, definedNames.value))
    lines.push(row.join('\t'))
  }
  try {
    await navigator.clipboard.writeText(lines.join('\n'))
  } catch {
    error.value = '无法访问剪贴板，请使用键盘快捷键'
  }
}
async function pasteCells(valuesOnly = false) {
  if (readonly.value) return
  const start = parseCell(selectedBare.value)
  if (!start) return
  try {
    const text = (await navigator.clipboard.readText()).replace(/\r\n?/g, '\n')
    if (!text) return
    const rows = text.split('\n')
    const ops: { target: string; value: string }[] = []
    rows.forEach((line, ri) => {
      line.split('\t').forEach((val, ci) => {
        const col = start[0] + ci,
          row = start[1] + ri
        if (col < 26 && row <= 100) {
          const v = valuesOnly && val.startsWith('=') ? val.slice(1) : val
          ops.push({ target: sk(columns[col] + row), value: v })
        }
      })
    })
    if (ops.length === 1) setValue(ops[0].target, ops[0].value)
    else if (ops.length > 1) batchValues(ops, '粘贴区域')
  } catch {
    error.value = '无法读取剪贴板，请使用键盘快捷键'
  }
}
function openCell() {
  if (!readonly.value) {
    editingCell.value = selected.value
    nextTick(() => document.querySelector<HTMLInputElement>('.cell input')?.focus())
  }
}
function display(key: string) {
  const raw = get(key)
  if (showFormulas.value && raw.startsWith('=')) return raw
  const val = evaluateCell(key, get, sheetList.value, definedNames.value)
  return formatCellValue(val, get(key + '@numfmt'))
}
function insertSheetFormula(fn: string) {
  const key = selected.value
  const cells = selectedCells.value
  if (cells.length > 1) {
    const first = stripSheet(cells[0]),
      last = stripSheet(cells[cells.length - 1])
    const lastRow = Number(last.slice(1))
    const destBare = lastRow < 100 ? last[0] + (lastRow + 1) : selectedBare.value
    selectCell(destBare)
    setValue(sk(destBare), `=${fn}(${first}:${last})`)
    return
  }
  const bare = selectedBare.value
  const n = Number(bare.slice(1))
  if (n > 1) edit(key, `=${fn}(${bare[0]}1:${bare[0]}${n - 1})`)
  else error.value = '请在数据下方的单元格插入公式'
}
// Row-preserving atomic sort across populated columns
function sortColumn(asc: boolean, colOverride?: string) {
  if (readonly.value) return
  const col = colOverride || selectedBare.value[0]
  const usedCols = new Set<number>()
  const populatedRows: number[] = []
  for (let r = 1; r <= 100; r++) {
    let has = false
    for (let c = 0; c < 26; c++) {
      if (get(sk(columns[c] + r)) !== '') {
        has = true
        usedCols.add(c)
      }
    }
    if (has && get(sk(col + r)) !== '') populatedRows.push(r)
  }
  if (populatedRows.length < 2) return
  const colList = [...usedCols].sort((a, b) => a - b)
  const records = populatedRows.map((r) => ({
    r,
    keyVal: get(sk(col + r)),
    vals: colList.map((c) => get(sk(columns[c] + r))),
  }))
  const sorted = [...records].sort((a, b) => {
    const na = Number(a.keyVal),
      nb = Number(b.keyVal)
    const cmp =
      Number.isFinite(na) && Number.isFinite(nb) ? na - nb : a.keyVal.localeCompare(b.keyVal, 'zh-CN')
    return asc ? cmp : -cmp
  })
  const ops: { target: string; value: string }[] = []
  records.forEach((slot, i) => {
    colList.forEach((c, ci) => {
      const k = sk(columns[c] + slot.r)
      if (get(k) !== sorted[i].vals[ci]) ops.push({ target: k, value: sorted[i].vals[ci] })
    })
  })
  if (ops.length) batchValues(ops, `按 ${col} 列${asc ? '升序' : '降序'}`)
}
function shiftRowsAt(atRow: number, delta: 1 | -1) {
  if (readonly.value) return
  let maxRow = atRow
  const usedCols = new Set<number>()
  for (let r = 1; r <= 100; r++) {
    for (let c = 0; c < 26; c++) {
      if (get(sk(columns[c] + r)) !== '') {
        maxRow = Math.max(maxRow, r)
        usedCols.add(c)
      }
    }
  }
  const ops: { target: string; value: string }[] = []
  const cols = [...usedCols]
  if (delta === 1) {
    for (let r = Math.min(99, maxRow); r >= atRow; r--) {
      for (const c of cols) {
        const src = get(sk(columns[c] + r))
        ops.push({ target: sk(columns[c] + (r + 1)), value: shiftFormula(src, 0, 1, 0, atRow) })
      }
    }
    for (const c of cols) ops.push({ target: sk(columns[c] + atRow), value: '' })
  } else {
    for (let r = atRow; r <= maxRow; r++) {
      for (const c of cols) {
        const nextV = r < 100 ? get(sk(columns[c] + (r + 1))) : ''
        ops.push({ target: sk(columns[c] + r), value: shiftFormula(nextV, 0, -1, 0, atRow + 1) })
      }
    }
  }
  if (ops.length) batchValues(ops, delta === 1 ? `第 ${atRow} 行上方插入行` : `删除第 ${atRow} 行`)
}
function shiftColsAt(atColIdx: number, delta: 1 | -1) {
  if (readonly.value || atColIdx < 0 || atColIdx > 25) return
  let maxCol = atColIdx
  const usedRows = new Set<number>()
  for (let r = 1; r <= 100; r++) {
    for (let c = 0; c < 26; c++) {
      if (get(sk(columns[c] + r)) !== '') {
        maxCol = Math.max(maxCol, c)
        usedRows.add(r)
      }
    }
  }
  const ops: { target: string; value: string }[] = []
  const rows = [...usedRows]
  if (delta === 1) {
    for (let c = Math.min(24, maxCol); c >= atColIdx; c--) {
      for (const r of rows) {
        const src = get(sk(columns[c] + r))
        ops.push({ target: sk(columns[c + 1] + r), value: shiftFormula(src, 1, 0, atColIdx, 1) })
      }
    }
    for (const r of rows) ops.push({ target: sk(columns[atColIdx] + r), value: '' })
  } else {
    for (let c = atColIdx; c <= maxCol; c++) {
      for (const r of rows) {
        const nextV = c < 25 ? get(sk(columns[c + 1] + r)) : ''
        ops.push({ target: sk(columns[c] + r), value: shiftFormula(nextV, -1, 0, atColIdx + 1, 1) })
      }
    }
  }
  if (ops.length) batchValues(ops, delta === 1 ? `在 ${columns[atColIdx]} 列左侧插入列` : `删除 ${columns[atColIdx]} 列`)
}
function removeDuplicates() {
  if (readonly.value || !sheet.value) return
  const keyCol = selectedBare.value[0] || 'A'
  const usedCols = new Set<number>()
  const populatedRows: number[] = []
  for (let r = 1; r <= 100; r++) {
    let any = false
    for (let c = 0; c < 26; c++) {
      if (get(sk(columns[c] + r)) !== '') {
        any = true
        usedCols.add(c)
      }
    }
    if (any) populatedRows.push(r)
  }
  if (populatedRows.length < 2) return
  const cols = [...usedCols].sort((a, b) => a - b)
  const seen = new Set<string>()
  const kept: string[][] = []
  for (const r of populatedRows) {
    const kVal = evaluateCell(sk(keyCol + r), get, sheetList.value, definedNames.value).trim()
    if (kVal !== '' && seen.has(kVal)) continue
    if (kVal !== '') seen.add(kVal)
    kept.push(cols.map((c) => get(sk(columns[c] + r))))
  }
  if (kept.length === populatedRows.length) return
  const ops: { target: string; value: string }[] = []
  populatedRows.forEach((r, idx) => {
    cols.forEach((c, ci) => {
      const k = sk(columns[c] + r)
      const val = idx < kept.length ? kept[idx][ci] : ''
      if (get(k) !== val) ops.push({ target: k, value: val })
    })
  })
  if (ops.length) batchValues(ops, `按 ${keyCol} 列删除重复项`)
}
function applyTableStyle() {
  if (readonly.value || !sheet.value) return
  const parsed = selectedCells.value.map(parseCell).filter((x): x is [number, number] => Boolean(x))
  if (!parsed.length) return
  const minRow = Math.min(...parsed.map((p) => p[1]))
  const ops: { target: string; value: string }[] = []
  for (const [colIdx, r] of parsed) {
    const k = sk(columns[colIdx] + r)
    ops.push({ target: k + '@border', value: '1' })
    if (r === minRow) {
      ops.push({ target: k + '@bold', value: '1' })
      ops.push({ target: k + '@fill', value: '#3a8056' })
      ops.push({ target: k + '@color', value: '#ffffff' })
    } else {
      ops.push({ target: k + '@fill', value: (r - minRow) % 2 === 0 ? '#eef6f1' : '' })
    }
  }
  if (ops.length) batchValues(ops, '套用表格样式')
}
function exportCSV() {
  let maxR = 0,
    maxC = 0
  for (let r = 1; r <= 100; r++) {
    for (let c = 0; c < 26; c++) {
      if (get(sk(columns[c] + r)) !== '') {
        maxR = Math.max(maxR, r)
        maxC = Math.max(maxC, c + 1)
      }
    }
  }
  const lines: string[] = []
  for (let r = 1; r <= Math.max(1, maxR); r++) {
    const row: string[] = []
    for (let c = 0; c < Math.max(1, maxC); c++) {
      const val = display(sk(columns[c] + r))
      row.push(/[",\r\n]/.test(val) ? '"' + val.replace(/"/g, '""') + '"' : val)
    }
    lines.push(row.join(','))
  }
  const a = document.createElement('a')
  a.href = URL.createObjectURL(new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }))
  a.download = (get('name') || 'Untitled') + '.csv'
  a.click()
  setTimeout(() => URL.revokeObjectURL(a.href), 5000)
}

// Right-click menus (Fluent icons + grouped submenus)
function openCellMenu(e: MouseEvent, bare: string) {
  const full = sk(bare)
  if (!selectedSet.value.has(full)) selectCell(bare)
  const ro = readonly.value
  const rowNum = Number(bare.slice(1))
  const colIdx = columns.indexOf(bare[0])
  ctxMenu.value = {
    x: e.clientX,
    y: e.clientY,
    items: [
      { label: '剪切', icon: Scissors, shortcut: 'Ctrl+X', disabled: ro, run: () => action('剪切') },
      { label: '复制', icon: Copy, shortcut: 'Ctrl+C', run: copyCells },
      { label: '粘贴', icon: Clipboard, accent: 'paste', shortcut: 'Ctrl+V', disabled: ro, run: () => pasteCells(false) },
      { label: '仅粘贴值', icon: ClipboardType, accent: 'paste', shortcut: 'Ctrl+Shift+V', disabled: ro, run: () => pasteCells(true) },
      { divider: true },
      {
        label: '插入',
        icon: Plus,
        disabled: ro,
        children: [
          { label: '在上方插入行', icon: Rows3, run: () => shiftRowsAt(rowNum, 1) },
          { label: '在左侧插入列', icon: Columns2, run: () => shiftColsAt(colIdx, 1) },
        ],
      },
      {
        label: '删除',
        icon: Minus,
        disabled: ro,
        children: [
          { label: '删除当前行', icon: Rows3, danger: true, run: () => shiftRowsAt(rowNum, -1) },
          { label: '删除当前列', icon: Columns2, danger: true, run: () => shiftColsAt(colIdx, -1) },
        ],
      },
      {
        label: '清除内容',
        icon: Eraser,
        shortcut: 'Del',
        disabled: ro,
        run: () => {
          const ops = selectedCells.value.filter((c) => get(c) !== '').map((c) => ({ target: c, value: '' }))
          if (ops.length) batchValues(ops, '清除内容')
        },
      },
      { label: '清除格式', icon: Eraser, disabled: ro, run: () => action('clearStyle') },
      { label: isSelectedMerged.value ? '取消合并' : '合并居中', icon: Merge, disabled: ro, run: toggleMerge },
      { divider: true },
      { label: '自动求和 (=SUM)', icon: Sigma, disabled: ro, run: () => insertSheetFormula('SUM') },
      { label: '当前列升序 A→Z', icon: ArrowDownAZ, disabled: ro, run: () => sortColumn(true) },
      { label: '单元格属性…', icon: SlidersHorizontal, run: () => (panel.value = '单元格属性') },
      {
        label: '新建批注',
        icon: MessageSquarePlus,
        accent: 'comment',
        disabled: actor.value.role === 'view',
        run: () => (panel.value = '讨论'),
      },
    ],
  }
}
function openColMenu(e: MouseEvent, col: string) {
  rangeAnchor.value = col + '1'
  focus(sk(col + '100'))
  const ro = readonly.value
  const colIdx = columns.indexOf(col)
  ctxMenu.value = {
    x: e.clientX,
    y: e.clientY,
    items: [
      { label: `在 ${col} 列左侧插入列`, icon: Columns2, disabled: ro, run: () => shiftColsAt(colIdx, 1) },
      { label: `删除 ${col} 列`, icon: Trash2, accent: 'danger', disabled: ro, danger: true, run: () => shiftColsAt(colIdx, -1) },
      { divider: true },
      { label: `按 ${col} 列升序 A→Z`, icon: ArrowDownAZ, disabled: ro, run: () => sortColumn(true, col) },
      { label: `按 ${col} 列降序 Z→A`, icon: ArrowUpAZ, disabled: ro, run: () => sortColumn(false, col) },
      {
        label: `筛选 ${col} 列…`,
        icon: Funnel,
        run: () => {
          filterCol.value = col
          filterOpen.value = true
        },
      },
      { label: `重置 ${col} 列宽`, icon: ArrowRightLeft, disabled: ro, run: () => setValue(sk('colW:' + col), '') },
      { divider: true },
      {
        label: `清空 ${col} 列内容`,
        icon: Eraser,
        accent: 'danger',
        disabled: ro,
        danger: true,
        run: () => {
          const ops: { target: string; value: string }[] = []
          for (let r = 1; r <= 100; r++) if (get(sk(col + r))) ops.push({ target: sk(col + r), value: '' })
          if (ops.length) batchValues(ops, `清空 ${col} 列`)
        },
      },
    ],
  }
}
function openRowMenu(e: MouseEvent, r: number) {
  rangeAnchor.value = 'A' + r
  focus(sk('Z' + r))
  const ro = readonly.value
  ctxMenu.value = {
    x: e.clientX,
    y: e.clientY,
    items: [
      { label: `在第 ${r} 行上方插入行`, icon: Rows3, disabled: ro, run: () => shiftRowsAt(r, 1) },
      { label: `删除第 ${r} 行`, icon: Trash2, accent: 'danger', disabled: ro, danger: true, run: () => shiftRowsAt(r, -1) },
      { divider: true },
      {
        label: `第 ${r} 行设为加粗表头`,
        icon: Table2,
        disabled: ro,
        run: () => {
          const ops: { target: string; value: string }[] = []
          for (let c = 0; c < 26; c++)
            if (get(sk(columns[c] + r))) ops.push({ target: sk(columns[c] + r) + '@bold', value: '1' })
          if (ops.length) batchValues(ops, `第 ${r} 行加粗`)
        },
      },
    ],
  }
}
function openSheetTabMenu(e: MouseEvent, s: SheetMeta) {
  const ro = readonly.value
  ctxMenu.value = {
    x: e.clientX,
    y: e.clientY,
    items: [
      {
        label: '重命名工作表…',
        icon: Pencil,
        disabled: ro,
        run: () => (sheetRenameDialog.value = { id: s.id, name: s.name }),
      },
      { label: '新建工作表', icon: Plus, disabled: ro, run: addSheet },
      { divider: true },
      {
        label: '删除工作表',
        icon: Trash2,
        accent: 'danger',
        disabled: ro || sheetList.value.length <= 1,
        danger: true,
        run: () => deleteSheet(s.id),
      },
    ],
  }
}
function openSlideMenu(e: MouseEvent, shape?: SlideShape) {
  const ro = readonly.value
  if (shape) {
    if (!selectedShapeIds.value.includes(shape.id)) selectSingleShape(shape.id)
    else selectedShapeId.value = shape.id
    const multiCount = selectedShapes.value.length
    ctxMenu.value = {
      x: e.clientX,
      y: e.clientY,
      items: [
        {
          label: '编辑文字',
          icon: Pencil,
          disabled: ro || shape.kind === 'image' || shape.kind === 'table',
          run: () => (editingShapeId.value = shape.id),
        },
        { label: '复制对象', icon: CopyPlus, disabled: ro, run: duplicateSelectedShapes },
        {
          label: shape.locked ? '解锁对象' : '锁定对象',
          icon: Lock,
          disabled: ro,
          run: toggleLockSelectedShapes,
        },
        { label: '组合对象', disabled: ro || multiCount < 2, run: groupSelectedShapes },
        {
          label: '取消组合',
          disabled: ro || !selectedShapes.value.some((s) => Boolean(s.groupId)),
          run: ungroupSelectedShapes,
        },
        { label: '图形属性…', icon: SlidersHorizontal, run: () => (panel.value = '形状属性') },
        { divider: true },
        {
          label: '对齐与分布',
          icon: RotateCw,
          disabled: ro,
          children: [
            { label: '左对齐', run: () => arrangeShapes('alignLeft') },
            { label: '水平居中', icon: AlignHorizontalJustifyCenter, run: () => arrangeShapes('alignCenter') },
            { label: '右对齐', run: () => arrangeShapes('alignRight') },
            { divider: true },
            { label: '顶端对齐', run: () => arrangeShapes('alignTop') },
            { label: '垂直居中', icon: AlignVerticalJustifyCenter, run: () => arrangeShapes('alignMiddle') },
            { label: '底端对齐', run: () => arrangeShapes('alignBottom') },
            { divider: true },
            { label: '横向分布', disabled: multiCount < 3, run: () => arrangeShapes('distributeH') },
            { label: '纵向分布', disabled: multiCount < 3, run: () => arrangeShapes('distributeV') },
            { divider: true },
            { label: '旋转 90°', icon: RotateCw, disabled: Boolean(shape.locked), run: () => updateShape(shape.id, { rot: ((shape.rot || 0) + 90) % 360 }) },
          ],
        },
        {
          label: '叠放次序',
          icon: Layers,
          disabled: ro,
          children: [
            { label: '置于顶层', run: () => stepShapeOrder(shape.id, 'front') },
            { label: '上移一层', run: () => stepShapeOrder(shape.id, 'forward') },
            { label: '下移一层', run: () => stepShapeOrder(shape.id, 'backward') },
            { label: '置于底层', run: () => stepShapeOrder(shape.id, 'back') },
          ],
        },
        { divider: true },
        { label: '删除对象', icon: Trash2, accent: 'danger', shortcut: 'Del', disabled: ro || Boolean(shape.locked), danger: true, run: () => deleteShape(shape.id) },
      ],
    }
    return
  }
  ctxMenu.value = {
    x: e.clientX,
    y: e.clientY,
    items: [
      { label: '剪切', icon: Scissors, shortcut: 'Ctrl+X', disabled: ro, run: () => action('剪切') },
      { label: '复制', icon: Copy, shortcut: 'Ctrl+C', run: () => action('复制') },
      { label: '粘贴', icon: Clipboard, accent: 'paste', shortcut: 'Ctrl+V', disabled: ro, run: () => action('粘贴') },
      { divider: true },
      { label: '新建幻灯片', icon: Plus, disabled: ro, run: addNewSlide },
      { label: '复制当前页', icon: CopyPlus, disabled: ro, run: duplicateCurrentSlide },
      { label: '插入文本框', icon: FileText, disabled: ro, run: () => addShape('textbox') },
      { label: '插入矩形', icon: Shapes, disabled: ro, run: () => addShape('rect') },
      { label: '插入图片…', icon: Image, disabled: ro, run: () => pptImageInput.value?.click() },
      { divider: true },
      { label: '幻灯片属性…', icon: SlidersHorizontal, run: () => (panel.value = '幻灯片属性') },
      { label: '开始放映', icon: Play, shortcut: 'F5', run: () => action('放映') },
      { label: '新建批注', icon: MessageSquarePlus, accent: 'comment', disabled: actor.value.role === 'view', run: () => (panel.value = '讨论') },
    ],
  }
}
function openThumbMenu(e: MouseEvent, id: number) {
  selectSlide(id)
  const ro = readonly.value
  const pos = orderedSlides.value.indexOf(id)
  ctxMenu.value = {
    x: e.clientX,
    y: e.clientY,
    items: [
      { label: '新建幻灯片', icon: Plus, disabled: ro, run: addNewSlide },
      { label: `复制第 ${pos + 1} 页`, icon: CopyPlus, disabled: ro, run: duplicateCurrentSlide },
      { divider: true },
      { label: '上移一页', icon: ArrowUp, disabled: ro || pos <= 0, run: () => moveSlideOrder(id, -1) },
      {
        label: '下移一页',
        icon: ArrowDown,
        disabled: ro || pos >= orderedSlides.value.length - 1,
        run: () => moveSlideOrder(id, 1),
      },
      {
        label: isSlideHidden(id) ? '取消隐藏此页' : '隐藏此页',
        icon: EyeOff,
        disabled: ro,
        run: () => setValue('hidden:' + id, isSlideHidden(id) ? '' : '1'),
      },
      { divider: true },
      {
        label: '删除此页',
        icon: Trash2,
        accent: 'danger',
        disabled: ro || orderedSlides.value.length <= 1,
        danger: true,
        run: () => deleteSlide(id),
      },
      { label: '从此页开始放映', icon: Play, shortcut: 'Shift+F5', run: () => action('放映') },
    ],
  }
}

async function action(k: string, arg = '') {
  const key = target.value
  if (k === 'toggleDark') {
    darkUi.value = !darkUi.value
    localStorage.setItem('co-dark', darkUi.value ? '1' : '0')
    return
  }
  if (k === 'toggleCompact') {
    ribbonDisplay.value = compactRibbon.value ? 'always' : 'tabs'
    peek.value = false
    return
  }
  if (k === 'shortcuts') {
    shortcutsOpen.value = true
    return
  }
  if (fmt.value === 'docx' && ['复制', '剪切', '粘贴'].includes(k)) return word.run(k)
  if (sheet.value && k === '复制') return copyCells()
  if (sheet.value && k === '粘贴') return pasteCells(false)
  if (k === '复制' || k === '剪切' || k === '粘贴') {
    const el = document.querySelector<HTMLTextAreaElement>('.slide textarea:focus')
    const v = get(key),
      a = el?.selectionStart ?? 0,
      b = el?.selectionEnd ?? v.length
    try {
      if (k !== '粘贴') await navigator.clipboard.writeText(v.slice(a, b) || v)
      if (k === '剪切' && a !== b) edit(key, v.slice(0, a) + v.slice(b))
      if (k === '粘贴') edit(key, v.slice(0, a) + (await navigator.clipboard.readText()) + v.slice(b))
    } catch {
      error.value = '无法访问剪贴板，请使用键盘快捷键'
    }
  }
  if (k === 'excelPainter' && sheet.value) {
    if (excelPainter.value) {
      excelPainter.value = null
      return
    }
    const sample: Record<string, string> = {}
    for (const p of [
      'bold',
      'italic',
      'underline',
      'strike',
      'color',
      'fill',
      'font',
      'size',
      'align',
      'valign',
      'wrap',
      'border',
      'numfmt',
    ]) {
      sample[p] = get(selected.value + '@' + p)
    }
    excelPainter.value = sample
    return
  }
  if (k === 'cellStyle' && sheet.value) {
    const eq = arg.indexOf('=')
    const prop = arg.slice(0, eq),
      val = arg.slice(eq + 1)
    if (selectedCells.value.length === 1) setValue(selectedCells.value[0] + '@' + prop, val)
    else
      batchValues(
        selectedCells.value.map((c) => ({ target: c + '@' + prop, value: val })),
        '批量格式',
      )
    return
  }
  if (k === 'clearStyle' && sheet.value) {
    const props = [
      'bold',
      'italic',
      'underline',
      'strike',
      'color',
      'fill',
      'font',
      'size',
      'align',
      'valign',
      'wrap',
      'border',
      'numfmt',
      'span',
    ]
    const ops: { target: string; value: string }[] = []
    for (const c of selectedCells.value)
      for (const p of props) if (get(c + '@' + p)) ops.push({ target: c + '@' + p, value: '' })
    if (ops.length) batchValues(ops, '清除格式')
    return
  }
  if (k === 'merge' && sheet.value) return toggleMerge()
  if (k === 'toggleFilter' && sheet.value) {
    filterOpen.value = !filterOpen.value
    if (filterOpen.value) filterCol.value = selectedBare.value[0] || 'A'
    return
  }
  if (k === 'toggleNonEmpty' && sheet.value) {
    nonEmptyOnly.value = !nonEmptyOnly.value
    return
  }
  if (k === 'toggleGridlines' && sheet.value) {
    showGridlines.value = !showGridlines.value
    return
  }
  if (k === 'toggleHeaders' && sheet.value) {
    showHeaders.value = !showHeaders.value
    return
  }
  if (k === 'toggleFreeze' && sheet.value) {
    setValue(sk('freeze'), freezeSpec.value.rows > 0 || freezeSpec.value.cols > 0 ? '' : '1,0')
    return
  }
  if (k === 'freezePanes' && sheet.value) {
    const parsed = parseCell(selectedBare.value)
    if (!parsed) return
    const [ci, r] = parsed
    const fr = Math.max(0, r - 1)
    const fc = Math.max(0, ci)
    setValue(sk('freeze'), fr === 0 && fc === 0 ? '1,0' : `${fr},${fc}`)
    return
  }
  if (k === 'freezeTopRow' && sheet.value) {
    setValue(sk('freeze'), '1,0')
    return
  }
  if (k === 'freezeFirstCol' && sheet.value) {
    setValue(sk('freeze'), '0,1')
    return
  }
  if (k === 'unfreeze' && sheet.value) {
    setValue(sk('freeze'), '')
    return
  }
  if (k === '导出XLSX' && sheet.value) {
    fileMessage('save')
    return
  }
  if (k === '导入XLSX' && sheet.value) {
    xlsxImportInput.value?.click()
    return
  }
  if (k === '导出PPTX' && ppt.value) {
    fileMessage('save')
    return
  }
  if (k === '导入PPTX' && ppt.value) {
    pptxImportInput.value?.click()
    return
  }
  if (k === 'arrangeShape' && ppt.value) {
    arrangeShapes(arg)
    return
  }
  if (k === 'shapeOrder' && ppt.value && selectedShapeId.value) {
    stepShapeOrder(selectedShapeId.value, (arg || 'front') as 'front' | 'back' | 'forward' | 'backward')
    return
  }
  if (k === 'duplicateShape' && ppt.value) {
    duplicateSelectedShapes()
    return
  }
  if (k === 'toggleLockShape' && ppt.value) {
    toggleLockSelectedShapes()
    return
  }
  if (k === 'groupShapes' && ppt.value) {
    groupSelectedShapes()
    return
  }
  if (k === 'ungroupShapes' && ppt.value) {
    ungroupSelectedShapes()
    return
  }
  if (k === 'tableStyle' && sheet.value) return applyTableStyle()
  if (k === 'allBorders' && sheet.value) {
    batchValues(
      selectedCells.value.map((c) => ({ target: c + '@border', value: '1' })),
      '添加边框',
    )
    return
  }
  if (k === 'formula' && sheet.value) return insertSheetFormula(arg || 'SUM')
  if (k === 'sortAsc' && sheet.value) return sortColumn(true)
  if (k === 'sortDesc' && sheet.value) return sortColumn(false)
  if (k === '导出CSV' && sheet.value) return exportCSV()
  if (k === 'theme' && ppt.value) return setValue('theme', arg)
  if (k === 'layout' && ppt.value) return setValue('layout:' + slide.value, arg)
  if (k === 'transition' && ppt.value) return setValue('transition:' + slide.value, arg)
  if (k === 'anim' && ppt.value) {
    setValue('anim:' + slide.value, arg)
    animReplay.value++
    return
  }
  if (k === 'previewAnim' && ppt.value) {
    animReplay.value++
    return
  }
  if (k === 'toggleReading' && fmt.value === 'docx') {
    immersiveView.value = false
    readingView.value = !readingView.value
    if (readingView.value) {
      panel.value = ''
      word.nav = ''
    }
    return
  }
  if (k === 'toggleImmersive' && fmt.value === 'docx') {
    immersiveView.value = !immersiveView.value
    readingView.value = immersiveView.value
    if (immersiveView.value) {
      panel.value = ''
      word.nav = ''
    }
    return
  }
  if (k === 'setZoomVal') {
    const n = Number(arg)
    if (Number.isFinite(n) && n >= 30) setZoom(n)
    return
  }
  if (k === 'a11yCheck' && fmt.value === 'docx') {
    panel.value = '文档检查'
    return
  }
  if (k === 'fitWidth') {
    fitPageWidth()
    return
  }
  if (k === 'stats') {
    statsOpen.value = true
    return
  }
  if (k === 'proofCheck' && fmt.value === 'docx') {
    panel.value = panel.value === '文档检查' ? '' : '文档检查'
    return
  }
  if (k === 'toggleShowFormulas' && sheet.value) {
    showFormulas.value = !showFormulas.value
    return
  }
  if (k === 'insertCol' && sheet.value) return shiftColsAt(columns.indexOf(selectedBare.value[0]), 1)
  if (k === 'deleteCol' && sheet.value) return shiftColsAt(columns.indexOf(selectedBare.value[0]), -1)
  if (k === 'removeDuplicates' && sheet.value) return removeDuplicates()
  if (k === 'toggleSlideSorter' && ppt.value) {
    slideSorter.value = !slideSorter.value
    return
  }
  if (k === 'addShape' && ppt.value) return addShape(arg || 'rect')
  if (k === 'pptImage' && ppt.value) {
    pptImageInput.value?.click()
    return
  }
  if (k === 'deleteSlide' && ppt.value) return deleteSlide(slide.value)
  if (k === '复制幻灯片' && ppt.value) return duplicateCurrentSlide()
  if (k === '新幻灯片' && ppt.value) return addNewSlide()
  if (k === '查找' || k === '替换') openSearch()
  if (k === '团队') location.assign(team.value.startsWith('drive:') ? '/' : '/t/' + team.value)
  if (k === '打印') window.print()
  if (k === '标尺') ruler.value = !ruler.value
  if (k === '还原') setZoom(100)
  if (k === '放大' || k === '缩小') setZoom(actualZoom.value + (k === '放大' ? 10 : -10))
  if (k === '文本框') stage.value?.querySelector('textarea')?.focus()
  if (k === '求和') insertSheetFormula('SUM')
  if (k === '下载') {
    const a = document.createElement('a')
    a.href = URL.createObjectURL(
      new Blob(
        [
          JSON.stringify(
            { format: fmt.value, content: state.value.content, values: state.value.values },
            null,
            2,
          ),
        ],
        { type: 'application/json' },
      ),
    )
    a.download = get('name') + '.office.json'
    a.click()
    URL.revokeObjectURL(a.href)
  }
  if (k === '放映') {
    presentBlank.value = ''
    presenting.value = true
    stage.value?.requestFullscreen?.().catch(() => {})
  }
}
function hotkey(e: KeyboardEvent) {
  if (e.altKey && e.key.toLowerCase() === 'q' && !e.isComposing) {
    e.preventDefault()
    toolInput.value?.focus()
    return
  }
  if (e.key === 'Escape') {
    layoutOpen.value = false
    tabsOpen.value = false
    peek.value = false
    zoomMenuOpen.value = false
    fileMenuOpen.value = false
    appLauncherOpen.value = false
    readingView.value = false
    immersiveView.value = false
  }
  if (e.isComposing || e.defaultPrevented) return
  if (e.key === 'Escape') {
    if (!panel.value) word.nav = ''
    panel.value = ''
    editingCell.value = ''
    editingShapeId.value = ''
    presenting.value = false
    presentBlank.value = ''
    laserOn.value = false
    ctxMenu.value = null
    fxOpen.value = false
    renameDialog.value = null
    sheetRenameDialog.value = null
    statsOpen.value = false
    shortcutsOpen.value = false
    word.painter = null
    excelPainter.value = null
    if (document.fullscreenElement) document.exitFullscreen()
  }
  if (
    ppt.value &&
    !presenting.value &&
    selectedShapeId.value &&
    !editingShapeId.value &&
    (e.key === 'Delete' || e.key === 'Backspace')
  ) {
    const activeEl = document.activeElement
    if (!activeEl || !['INPUT', 'TEXTAREA'].includes(activeEl.tagName)) {
      e.preventDefault()
      deleteShape(selectedShapeId.value)
      return
    }
  }
  if (ppt.value && e.key === 'F5') {
    e.preventDefault()
    if (!e.shiftKey) {
      const firstVisible = orderedSlides.value.find((id) => !isSlideHidden(id)) ?? orderedSlides.value[0]
      if (firstVisible) selectSlide(firstVisible)
    }
    action('放映')
    return
  }
  if (presenting.value) {
    if (['ArrowLeft', 'PageUp'].includes(e.key)) stepPresentation(-1)
    else if (['ArrowRight', 'PageDown', ' '].includes(e.key)) stepPresentation(1)
    else if (e.key === 'Home') selectSlide(orderedSlides.value[0])
    else if (e.key === 'End') selectSlide(orderedSlides.value[orderedSlides.value.length - 1])
    else if (e.key.toLowerCase() === 'b') presentBlank.value = presentBlank.value === 'black' ? '' : 'black'
    else if (e.key.toLowerCase() === 'w') presentBlank.value = presentBlank.value === 'white' ? '' : 'white'
  }
  if (e.ctrlKey || e.metaKey) {
    const k = e.key.toLowerCase()
    if (k === 's') {
      e.preventDefault()
      save()
    }
    if ((k === '`' || k === '~') && sheet.value) {
      e.preventDefault()
      showFormulas.value = !showFormulas.value
    }
    if (k === 'f' || k === 'h') {
      e.preventDefault()
      openSearch()
    }
    if (k === '/') {
      e.preventDefault()
      shortcutsOpen.value = !shortcutsOpen.value
    }
    if (k === 'm' && e.altKey && actor.value.role !== 'view') {
      e.preventDefault()
      panel.value = '讨论'
    }
    if ((k === 'z' || k === 'y') && !pending.value && !panel.value) {
      e.preventDefault()
      undo(k === 'y' || e.shiftKey)
    }
  }
}
function fullscreen() {
  if (!document.fullscreenElement) {
    presenting.value = false
    presentBlank.value = ''
  }
}
const observer = new ResizeObserver(([e]) => {
  width.value = e.contentRect.width
  height.value = e.contentRect.height
})
watch(stage, (el) => {
  observer.disconnect()
  if (el) observer.observe(el)
})
const endPointer = () => {
  draggingRange.value = false
  commitFillHandle()
  endColResize()
  endShapeDrag()
}
const movePointer = (e: PointerEvent) => {
  moveColResize(e)
  moveShapeDrag(e)
}
function handleOfficeFile(event: Event) {
  const m = (event as CustomEvent).detail
  if (!sheet.value && !ppt.value) return
  if (m.type === 'fileError') {
    error.value = m.message
    return
  }
  if (m.type === 'download' && (m.ext === 'xlsx' || m.ext === 'pptx')) {
    const bytes = Uint8Array.from(atob(m.data), (c) => c.charCodeAt(0))
    const mime =
      m.ext === 'xlsx'
        ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        : 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    const a = document.createElement('a')
    a.download = (m.name || 'Untitled').replace(/\.(xlsx|pptx)$/i, '') + '.' + m.ext
    a.href = URL.createObjectURL(new Blob([bytes], { type: mime }))
    a.click()
    setTimeout(() => URL.revokeObjectURL(a.href), 10000)
    return
  }
  if (m.type === 'xlsxPreview' && sheet.value && !readonly.value) {
    const imported = (m.values || {}) as Record<string, string>
    const ops: { target: string; value: string }[] = []
    for (const [k, v] of Object.entries(imported)) {
      if (k !== 'name' && typeof v === 'string') ops.push({ target: k, value: v })
    }
    if (ops.length) {
      for (let i = 0; i < ops.length; i += 240) {
        batchValues(ops.slice(i, i + 240), '导入 XLSX')
      }
      activeSheet.value = 's1'
    }
    if (m.warnings?.length) error.value = m.warnings.join('；')
  }
  if (m.type === 'pptxPreview' && ppt.value && !readonly.value) {
    const imported = (m.values || {}) as Record<string, string>
    const targetSlides = Math.max(1, Number(imported.slides || 1))
    const curSlides = Number(get('slides') || 1)
    const ops: { target: string; value: string }[] = []
    for (let n = curSlides + 1; n <= targetSlides; n++) {
      ops.push({ target: 'slides', value: String(n) })
    }
    for (const [k, v] of Object.entries(imported)) {
      if (k !== 'name' && k !== 'slides' && typeof v === 'string') ops.push({ target: k, value: v })
    }
    if (ops.length) {
      batchValues(ops.slice(0, 250), '导入 PPTX')
      selectSlide(1)
    }
    if (m.warnings?.length) error.value = m.warnings.join('；')
  }
}
function uploadOfficeBinary(el: HTMLInputElement) {
  const file = el.files?.[0]
  el.value = ''
  if (!file) return
  if (file.size > 6000000) {
    error.value = '文件超过 6 MB，原稿未修改'
    return
  }
  const reader = new FileReader()
  reader.onload = () => {
    const data = String(reader.result || '').split(',')[1] || ''
    if (data) fileMessage('open', data)
  }
  reader.readAsDataURL(file)
}
onMounted(() => {
  window.addEventListener('word-file', handleOfficeFile)
  window.addEventListener('resize', resizeRibbon)
  window.addEventListener('resize', updateTabIndicator)
  window.addEventListener('pointerdown', closeLayout)
  window.addEventListener('keydown', hotkey)
  window.addEventListener('pointerup', endPointer)
  window.addEventListener('pointermove', movePointer)
  updateTabIndicator()
  requestAnimationFrame(updateTabIndicator)
  document.addEventListener('fullscreenchange', fullscreen)
})
onBeforeUnmount(() => {
  window.removeEventListener('word-file', handleOfficeFile)
  observer.disconnect()
  window.removeEventListener('resize', resizeRibbon)
  window.removeEventListener('pointerdown', closeLayout)
  window.removeEventListener('keydown', hotkey)
  window.removeEventListener('pointerup', endPointer)
  window.removeEventListener('pointermove', movePointer)
  document.removeEventListener('fullscreenchange', fullscreen)
})

// Search sync with Word live decorations
watch(query, (q) => {
  matchCursor.value = 0
  word.search.query = q
  word.search.activeIndex = 0
})
watch(
  () => word.nav,
  (p) => {
    if (p === '查找') nextTick(() => document.querySelector<HTMLInputElement>('.find-panel input')?.focus())
    if (p !== '查找') word.search.query = ''
    else word.search.query = query.value
  },
)
const findTab = ref<'find' | 'goto'>('find')
const gotoKind = ref<'page' | 'heading' | 'bookmark' | 'note' | 'endnote' | 'table' | 'section'>('page')
const gotoVal = ref('1')
const wordMatches = computed<[number, number][]>(() => {
  if (fmt.value !== 'docx' || !query.value) return []
  const body = get('body')
  const flags = word.search.caseSensitive ? 'g' : 'gi'
  let pattern = query.value
  if (!word.search.useRegex) {
    let out = ''
    for (let i = 0; i < query.value.length; i++) {
      if (query.value[i] === '^' && i + 1 < query.value.length) {
        const nx = query.value[i + 1]
        if (nx === 'p') { out += '\\n'; i++; continue }
        if (nx === 't') { out += '\\t'; i++; continue }
        if (nx === '#') { out += '\\d'; i++; continue }
        if (nx === '$') { out += '[A-Za-z]'; i++; continue }
        if (nx === '^') { out += '\\^'; i++; continue }
      }
      out += query.value[i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }
    pattern = out
  }
  if (word.search.wholeWord) pattern = `(?<![A-Za-z0-9_])(?:${pattern})(?![A-Za-z0-9_])`
  let re: RegExp
  try {
    re = new RegExp(pattern, flags)
  } catch {
    return []
  }
  const useSel = word.search.inSelection && word.selection.end > word.selection.start
  const selStart = useSel ? [...body].slice(0, word.selection.start).join('').length : 0
  const selEnd = useSel ? [...body].slice(0, word.selection.end).join('').length : body.length
  const out: [number, number][] = []
  let m: RegExpExecArray | null
  let guard = 0
  while ((m = re.exec(body)) && guard < 2000) {
    guard++
    if (!m[0].length) {
      re.lastIndex++
      continue
    }
    const start = m.index
    const end = start + m[0].length
    if (!useSel || (start >= selStart && end <= selEnd)) out.push([start, end])
  }
  return out
})
const results = computed(() =>
  Object.keys(state.value.values).filter(
    (k) =>
      !k.includes('@') &&
      k !== '_word' &&
      k !== 'name' &&
      k !== 'slides' &&
      k !== 'theme' &&
      k !== 'sheets' &&
      k !== 'cf' &&
      k !== 'dv' &&
      k !== 'charts' &&
      k !== 'names' &&
      k !== 'master' &&
      k !== 'slideOrder' &&
      k !== 'footer' &&
      !k.startsWith('layout:') &&
      !k.startsWith('transition:') &&
      !k.startsWith('anim:') &&
      !k.startsWith('shapes:') &&
      !k.startsWith('hidden:') &&
      !k.startsWith('bg:') &&
      !k.includes('colW:') &&
      !k.includes('rowH:') &&
      query.value &&
      get(k).toLowerCase().includes(query.value.toLowerCase()),
  ),
)
function locate(k: string, step = 0) {
  focus(k)
  jump(k)
  if (k === 'body' && wordMatches.value.length) {
    const n = wordMatches.value.length
    matchCursor.value = (matchCursor.value + step + n) % n
    word.search.activeIndex = matchCursor.value
    const [a, b] = wordMatches.value[matchCursor.value]
    word.select(a, b)
  }
}
function doReplace(all = false) {
  if (!query.value || readonly.value) return
  if (fmt.value === 'docx') {
    word.replace(query.value, replacement.value, all)
    return
  }
  const targets = all ? results.value : results.value.slice(0, 1)
  const ops: { target: string; value: string }[] = []
  for (const k of targets) {
    const cur = get(k)
    const next = all
      ? cur.split(query.value).join(replacement.value)
      : cur.replace(query.value, replacement.value)
    if (next !== cur) ops.push({ target: k, value: next })
  }
  if (ops.length === 1) setValue(ops[0].target, ops[0].value)
  else if (ops.length > 1) batchValues(ops, '全部替换')
}
function documentWidth() {
  return document.querySelector('.document')?.clientWidth || 842
}
function rename() {
  renameDialog.value = get('name') || 'Untitled'
}
function commitRename() {
  const v = renameDialog.value?.trim()
  if (v) setValue('name', v)
  renameDialog.value = null
}
const rightRailButtons = computed(() =>
  sheet.value
    ? [
        { name: '单元格属性', icon: Table2 },
        { name: '选区图表', icon: ChartColumn },
      ]
    : ppt.value
      ? [
          { name: '幻灯片属性', icon: PanelsTopLeft },
          { name: '形状属性', icon: Shapes },
        ]
      : [
          { name: '段落属性', icon: Pilcrow },
          { name: '表格属性', icon: Table2 },
          { name: '图片属性', icon: Image },
          { name: '页面属性', icon: FileText },
        ],
)
</script>
<template>
  <div v-if="denied" class="denied">
    当前会话已失效或权限发生变化。<button
      @click="($event.target as HTMLElement).ownerDocument.location.reload()"
    >
      重新验证
    </button>
  </div>
  <main
    v-else
    :class="[
      fmt,
      ribbonStyle,
      {
        'dark-ui': darkUi,
        'compact-ribbon': compactRibbon,
        'reading-view': readingView,
        'immersive-view': immersiveView,
      },
    ]"
  >
    <div v-if="readingView" class="reading-bar" role="toolbar" aria-label="阅读视图控制栏">
      <span>{{ immersiveView ? '沉浸式阅读器' : '阅读视图' }} · {{ get('name') || 'Untitled' }}</span>
      <button @click="((readingView = false), (immersiveView = false))">编辑文档 (Esc)</button>
    </div>
    <input
      ref="pptImageInput"
      hidden
      type="file"
      accept="image/png,image/jpeg"
      @change="uploadPptImage($event.target as HTMLInputElement)"
    />
    <div class="bar">
      <button
        class="launcher"
        title="应用启动器"
        :aria-expanded="appLauncherOpen"
        @click="((appLauncherOpen = !appLauncherOpen), (fileMenuOpen = false))"
      >
        <Grip />
      </button>
      <div v-if="appLauncherOpen" class="app-launcher-pop" role="menu" aria-label="Core Office 应用">
        <div class="launcher-head">
          <span>Core Office 应用</span>
          <button aria-label="关闭应用启动器" @click="appLauncherOpen = false"><X /></button>
        </div>
        <div class="launcher-grid">
          <a href="/office/docx" class="app-tile tile-word"><OfficeBadge letter="W" /><span>文字 Word</span></a>
          <a href="/office/xlsx" class="app-tile tile-excel"><OfficeBadge letter="X" /><span>表格 Excel</span></a>
          <a href="/office/pptx" class="app-tile tile-ppt"><OfficeBadge letter="P" /><span>演示 PPT</span></a>
        </div>
        <hr />
        <button v-if="team !== 'demo'" role="menuitem" @click="((appLauncherOpen = false), action('团队'))">
          <FolderOpen />返回团队空间
        </button>
        <button role="menuitem" @click="((appLauncherOpen = false), (fileMenuOpen = true))">
          <FileDown />打开文件菜单…
        </button>
      </div>
      <OfficeBadge :letter="sheet ? 'X' : ppt ? 'P' : 'W'" class="app-symbol" />
      <button class="filename" title="重命名" :disabled="readonly" @click="rename">
        {{ get('name') || 'Untitled' }}
      </button>
      <CloudDraft v-if="team.startsWith('drive:')" />
      <button v-else class="sync-icon" :title="'团队草稿 r' + state.content" @click="save">
        <CloudCheck v-if="online && !pending" /><Cloud v-else /><span role="status">{{ saved }}</span>
      </button>
      <div class="tool-search" @focusout="leaveSearch">
        <Search /><input
          ref="toolInput"
          v-model="toolQuery"
          placeholder="搜索工具、帮助等 (Alt + Q)"
          aria-label="搜索工具"
          @focus="searchOpen = true"
          @input="searchOpen = true"
          @keydown.enter.prevent="!$event.isComposing && matches[0]?.run()"
          @keydown.esc.stop="
            () => {
              searchOpen = false
              toolInput?.blur()
            }
          "
        />
        <div class="tool-results" v-if="searchOpen">
          <strong>{{ toolQuery ? '匹配的命令' : '常用命令' }}</strong>
          <button v-for="cmd in matches" :key="cmd.label" @mousedown.prevent @click="cmd.run()">
            {{ cmd.label }}
          </button>
          <span v-if="!matches.length">没有匹配的工具</span>
        </div>
      </div>
      <div class="people">
        <button
          class="settings"
          title="设置"
          :class="{ on: panel === '设置' }"
          @click="panel = panel === '设置' ? '' : '设置'"
        >
          <Settings />
        </button>
        <button
          v-for="m in memberList.slice(0, 4)"
          :key="m.id"
          class="avatar"
          :aria-label="m.name"
          :title="m.name + ' · ' + (m.target || '在线')"
          @click="panel = '成员'"
        >
          <img v-if="m.avatar && !failedAvatars.has(m.avatar)" :src="m.avatar" alt=""
            @error="failedAvatars.add(m.avatar)" />
          <template v-else>{{ m.name[0] }}</template>
        </button>
      </div>
    </div>
    <nav>
      <div ref="tabsEl" class="tabs" @scroll="updateTabIndicator">
        <button
          v-for="t in visibleTabs"
          :key="t"
          :class="{
            chosen: t === '文件' ? fileMenuOpen : tab === t,
            contextual: t === '表格' || t === '图片',
          }"
          @click="
            t === '文件'
              ? ((fileMenuOpen = !fileMenuOpen), (appLauncherOpen = false))
              : ((fileMenuOpen = false), chooseTab(t))
          "
        >
          {{ t === '协作' ? '审阅' : t }}
        </button>
        <span
          v-show="tabIndicator.visible"
          class="tab-indicator"
          aria-hidden="true"
          :style="{
            transform: `translateX(${tabIndicator.left}px)`,
            width: tabIndicator.width + 'px',
          }"
        ></span>
      </div>
      <div v-if="fileMenuOpen" class="file-menu-pop" role="menu" aria-label="文件菜单">
        <div class="file-sync-banner">
          <CloudDoneIcon /><span>已自动保存到 Core Office · r{{ state.content }}</span>
        </div>
        <template v-if="team === 'demo'">
          <div class="file-apps-row">
            <a href="/office/docx">新建文字</a>
            <a href="/office/xlsx">新建表格</a>
            <a href="/office/pptx">新建演示</a>
          </div>
        </template>
        <button v-else role="menuitem" @click="((fileMenuOpen = false), action('团队'))">
          <FolderOpen /><span>返回团队</span>
        </button>
        <button
          v-if="fmt === 'docx'"
          role="menuitem"
          :disabled="readonly || !!pending"
          @click="((fileMenuOpen = false), word.run('import'))"
        >
          <FolderOpen /><span>导入 DOCX</span>
        </button>
        <button
          v-if="sheet"
          role="menuitem"
          :disabled="readonly || !!pending"
          @click="((fileMenuOpen = false), action('导入XLSX'))"
        >
          <FolderOpen /><span>导入 XLSX</span>
        </button>
        <button
          v-if="ppt"
          role="menuitem"
          :disabled="readonly || !!pending"
          @click="((fileMenuOpen = false), action('导入PPTX'))"
        >
          <FolderOpen /><span>导入 PPTX</span>
        </button>
        <hr />
        <button role="menuitem" @click="((fileMenuOpen = false), (panel = '成员'))">
          <Share2 /><span>共享与成员</span>
        </button>
        <button
          v-if="fmt === 'docx'"
          role="menuitem"
          :disabled="actor.role === 'view' || !!pending"
          @click="((fileMenuOpen = false), word.run('export'))"
        >
          <FileDown /><span>导出 DOCX</span>
        </button>
        <button
          v-if="sheet"
          role="menuitem"
          :disabled="actor.role === 'view' || !!pending"
          @click="((fileMenuOpen = false), action('导出XLSX'))"
        >
          <FileDown /><span>导出 XLSX</span>
        </button>
        <button
          v-if="ppt"
          role="menuitem"
          :disabled="actor.role === 'view' || !!pending"
          @click="((fileMenuOpen = false), action('导出PPTX'))"
        >
          <FileDown /><span>导出 PPTX</span>
        </button>
        <button
          v-if="fmt === 'docx'"
          role="menuitem"
          :disabled="actor.role === 'view'"
          @click="((fileMenuOpen = false), word.run('exportMd'))"
        >
          <FileDown /><span>导出 Markdown (.md)</span>
        </button>
        <button
          v-if="fmt === 'docx'"
          role="menuitem"
          :disabled="actor.role === 'view'"
          @click="((fileMenuOpen = false), word.run('exportHtml'))"
        >
          <FileDown /><span>导出 HTML (.html)</span>
        </button>
        <button
          v-if="fmt === 'docx'"
          role="menuitem"
          :disabled="actor.role === 'view'"
          @click="((fileMenuOpen = false), word.run('exportTxt'))"
        >
          <FileDown /><span>导出纯文本 (.txt)</span>
        </button>
        <button
          v-if="sheet && actor.role !== 'view'"
          role="menuitem"
          @click="((fileMenuOpen = false), action('导出CSV'))"
        >
          <FileDown /><span>导出 CSV</span>
        </button>
        <button
          v-if="actor.role !== 'view'"
          role="menuitem"
          @click="((fileMenuOpen = false), action('下载'))"
        >
          <CopyIcon /><span>创建副本 (JSON)</span>
        </button>
        <button role="menuitem" @click="((fileMenuOpen = false), action('打印'))">
          <Printer /><span>打印 / PDF</span>
        </button>
        <hr />
        <button role="menuitem" :disabled="readonly" @click="((fileMenuOpen = false), rename())">
          <Pencil /><span>重命名</span>
        </button>
        <button
          role="menuitem"
          :disabled="actor.role === 'view'"
          @click="((fileMenuOpen = false), (panel = '历史'))"
        >
          <History /><span>版本历史记录</span>
        </button>
        <button role="menuitem" @click="((fileMenuOpen = false), (statsOpen = true))">
          <Info /><span>信息与字数统计</span>
        </button>
        <a href="/office-static/core-office-source.zip" target="_blank" rel="noopener" @click="fileMenuOpen = false">
          <BookMarked /><span>源码 · AGPLv3</span>
        </a>
      </div>
      <button v-if="fmt !== 'docx' || viewportWidth > 700 || hiddenTabs.length" class="more-tabs"  title="更多选项卡" :aria-expanded="tabsOpen" @click="tabsOpen = !tabsOpen">
        <ChevronDown />
      </button>
      <div v-if="tabsOpen" class="tabs-menu" role="menu" aria-label="更多选项卡">
        <button
          v-for="t in hiddenTabs.length ? hiddenTabs : tabs"
          :key="t"
          role="menuitem"
          @click="
            t === '文件'
              ? ((tabsOpen = false), (fileMenuOpen = true))
              : chooseTab(t)
          "
        >
          {{ t === '协作' ? '审阅' : t }}
        </button>
      </div>
      <button title="历史" :disabled="actor.role === 'view'" @click="togglePane('历史')"><History /></button>
      <button title="讨论" class="comments" :disabled="actor.role === 'view'" @click="togglePane('讨论')">
        <MessageSquare /><span>批注</span>
      </button>
      <label v-if="actor.role !== 'view'" class="mode"
        ><Pencil /><select aria-label="编辑模式" v-model="mode" :disabled="!!pending">
          <option>编辑</option>
          <option>建议</option>
          <option>查看</option>
        </select></label
      ><span v-else>只读</span>
      <button class="share" title="共享" @click="togglePane('成员')"><Share2 />共享<ChevronDown /></button>
      <button
        title="功能区显示选项"
        class="layout-toggle"
        v-if="!ribbonVisible"
        @click="layoutOpen = !layoutOpen"
      >
        <Ellipsis />
      </button>
    </nav>
    <div ref="strip" class="command-strip" v-show="ribbonVisible" @scroll.capture="updateOverflow">
      <div class="quick">
        <button title="撤销" :disabled="!undoable || !!pending || readonly" @click="undo()"><Undo2 /></button>
        <button title="重做" :disabled="!redoable || !!pending || readonly" @click="undo(true)">
          <Redo2 />
        </button>
        <button v-if="ppt" title="放映 (F5)" @click="action('放映')"><Presentation /></button>
      </div>
      <button v-show="canScrollLeft" title="向左浏览工具" class="overflow-arrow" @click="scrollTools(-1)">
        <ChevronLeft />
      </button>
      <Ribbon
        :tab="tab"
        :tab-dir="tabDir"
        :ui-state="uiState"
        :excel-state="excelState"
        :ppt-state="pptState"
        @action="action"
      />
      <button v-show="canScrollRight" title="向右浏览工具" class="overflow-arrow" @click="scrollTools(1)">
        <ChevronRight />
      </button>
      <button
        class="layout-toggle"
        title="功能区显示选项"
        :aria-expanded="layoutOpen"
        @click="layoutOpen = !layoutOpen"
      >
        <ChevronDown />
      </button>
    </div>
    <div
      class="layout-menu"
      :class="{ raised: ribbonVisible }"
      v-if="layoutOpen"
      role="menu"
      aria-label="功能区显示选项"
    >
      <strong>功能区布局</strong>
      <button
        v-for="(label, id) in layoutOptions"
        :key="id"
        role="menuitemradio"
        :aria-checked="ribbonStyle === id"
        @click="
          () => {
            ribbonStyle = id
            layoutOpen = false
          }
        "
      >
        <Check />{{ label }}
      </button>
      <hr />
      <strong>显示功能区</strong>
      <button
        v-for="(label, id) in displayOptions"
        :key="id"
        role="menuitemradio"
        :aria-checked="ribbonDisplay === id"
        @click="
          () => {
            ribbonDisplay = id
            peek = false
            layoutOpen = false
          }
        "
      >
        <Check />{{ label }}
      </button>
    </div>
    <div class="work" @pointerdown="peek = false">
      <div class="rail left">
        <button v-if="fmt === 'docx'" title="大纲" @click="togglePane('大纲')"><ListTree /></button>
        <button title="查找与替换" @click="togglePane('查找')"><Search /></button>
        <button v-if="ppt" title="缩略图" @click="thumbs = !thumbs"><PanelsTopLeft /></button>
        <button title="信息" @click="togglePane('信息')"><Info /></button>
      </div>
      <aside
        class="review auxiliary word-navigation"
        v-if="fmt === 'docx' ? word.nav : panel === '查找'"
        aria-label="导航"
      >
        <header class="nav-header">
          <button
            class="nav-back"
            title="隐藏导航窗格"
            aria-label="关闭导航"
            @click="fmt === 'docx' ? (word.nav = '') : (panel = '')"
          >
            <ArrowLeft />
          </button>
          <span>{{ fmt === 'docx' ? '导航' : '查找' }}</span>
        </header>
        <div class="navigation-tabs" v-if="fmt === 'docx'">
          <button
            v-for="name in ['大纲', '页面', '查找']"
            :aria-pressed="word.nav === name"
            @click="word.nav = name"
          >
            {{ name === '大纲' ? '标题' : name }}
          </button>
        </div>
        <section v-if="fmt !== 'docx' || word.nav === '查找'" class="find-panel">
          <div v-if="fmt === 'docx'" class="find-tabs" role="tablist">
            <button type="button" role="tab" :aria-selected="findTab === 'find'" :class="{ active: findTab === 'find' }" @click="findTab = 'find'">查找与替换</button>
            <button type="button" role="tab" :aria-selected="findTab === 'goto'" :class="{ active: findTab === 'goto' }" @click="findTab = 'goto'">定位</button>
          </div>
          <template v-if="fmt === 'docx' && findTab === 'goto'">
            <label>定位目标
              <select v-model="gotoKind" aria-label="定位目标">
                <option value="page">页</option>
                <option value="section">节</option>
                <option value="heading">标题</option>
                <option value="bookmark">书签</option>
                <option value="table">表格</option>
                <option value="note">脚注</option>
                <option value="endnote">尾注</option>
              </select>
            </label>
            <label>{{ gotoKind === 'bookmark' ? '书签名称或序号' : '目标序号' }}
              <input v-model="gotoVal" aria-label="定位值" :placeholder="gotoKind === 'bookmark' ? '输入书签名或序号' : '输入正整数序号'" @keydown.enter="word.run('goTo', gotoKind + ':' + gotoVal)" />
            </label>
            <div class="find-actions">
              <button class="primary" type="button" @click="word.run('goTo', gotoKind + ':' + gotoVal)">转到</button>
            </div>
          </template>
          <template v-else>
          <input
            autofocus
            placeholder="查找内容（支持 ^p ^t ^#）"
            v-model="query"
            @keydown.enter="locate(results[0] || 'body', 1)"
          />
          <input
            v-if="!readonly"
            placeholder="替换为"
            v-model="replacement"
            @keydown.enter="doReplace(false)"
          />
          <div v-if="fmt === 'docx'" class="find-opts">
            <label><input type="checkbox" v-model="word.search.caseSensitive" />区分大小写</label>
            <label><input type="checkbox" v-model="word.search.wholeWord" />全字匹配</label>
            <label><input type="checkbox" v-model="word.search.useRegex" />正则表达式</label>
            <label><input type="checkbox" v-model="word.search.inSelection" />仅所选内容</label>
          </div>
          <div v-if="fmt === 'docx'" class="find-specials">
            <button type="button" title="插入段落标记 ^p" @click="query += '^p'">^p 段落</button>
            <button type="button" title="插入制表符 ^t" @click="query += '^t'">^t 制表</button>
            <button type="button" title="插入任意数字 ^#" @click="query += '^#'">^# 数字</button>
          </div>
          <div class="find-actions">
            <template v-if="fmt === 'docx' && wordMatches.length">
              <button @click="locate('body', -1)">上一个</button>
              <button @click="locate('body', 1)">下一个</button>
              <small>{{ matchCursor + 1 }} / {{ wordMatches.length }}</small>
            </template>
            <template v-if="!readonly && query">
              <button
                :disabled="fmt === 'docx' ? !wordMatches.length : !results.length"
                @click="doReplace(false)"
              >
                替换
              </button>
              <button
                class="primary"
                :disabled="fmt === 'docx' ? !wordMatches.length : !results.length"
                @click="doReplace(true)"
              >
                全部替换
              </button>
            </template>
          </div>

          <template v-if="fmt === 'docx'">
            <button
              v-for="([mStart, mEnd], i) in wordMatches.slice(0, 200)"
              :key="mStart + '-' + mEnd"
              class="search-context"
              :class="{ active: i === matchCursor }"
              @click="locate('body', i - matchCursor)"
            >
              {{ get('body').slice(Math.max(0, mStart - 10), mStart)
              }}<mark>{{ get('body').slice(mStart, mEnd) }}</mark
              >{{ get('body').slice(mEnd, mEnd + 14) }}
            </button>
            <p v-if="query && !wordMatches.length">未找到匹配内容</p>
          </template>
          <template v-else
            ><button v-for="k in results" @click="locate(k)">
              {{ position(k) }} · {{ get(k).slice(0, 50) }}
            </button>
            <p v-if="query && !results.length">未找到匹配内容</p></template
          >
          </template>
        </section>
        <section v-else-if="word.nav === '页面'" class="nav-pages">
          <button
            v-for="n in word.pages"
            :aria-current="word.current === n ? 'page' : undefined"
            @click="word.run('goPage', String(n))"
          >
            <FileText />第 {{ n }} 页
          </button>
        </section>
        <section v-else class="outline-panel">
          <div class="nav-inline-search">
            <Search />
            <input
              v-model="navHeadingFilter"
              placeholder="在文档中搜索"
              aria-label="筛选标题或搜索文档"
              @keydown.enter="
                () => {
                  if (navHeadingFilter.trim()) {
                    query = navHeadingFilter.trim()
                    word.nav = '查找'
                  }
                }
              "
            />
          </div>
          <p v-if="!word.headings.length" class="nav-empty">
            此文档没有任何标题。若要添加用于创建交互式大纲的标题，请转到「开始 &gt; 样式」。
          </p>
          <button
            v-for="(h, idx) in word.headings.filter(
              (item) => !navHeadingFilter.trim() || item.text.toLowerCase().includes(navHeadingFilter.trim().toLowerCase()),
            )"
            :key="idx"
            class="outline-item"
            :style="{ paddingLeft: 8 + (h.level - 1) * 14 + 'px' }"
            @click="word.select(h.offset, h.offset)"
          >
            {{ h.text }}
          </button>
        </section>
      </aside>
      <div v-if="sheet" class="grid-wrap">
        <div class="formula">
          <input
            aria-label="单元格名称"
            :value="selectionLabel"
            @change="
              (e) => {
                const v = field(e).toUpperCase()
                if (/^[A-Z]([1-9]\d?|100)$/.test(v)) {
                  selectCell(v)
                  jump(sk(v))
                }
              }
            "
          /><ChevronDown /><button class="fx-btn" title="插入函数" @click="fxOpen = !fxOpen">fx</button
          ><input
            aria-label="公式栏"
            :readonly="readonly"
            :value="get(selected)"
            @input="typeCell($event, selected)"
            @compositionend="editCell(selected, field($event), $event.target as HTMLInputElement)"
            @keydown.enter="($event as KeyboardEvent).isComposing || (flush(selected), move(0, 1))"
          /><select
            v-if="activeSelectedDv?.kind === 'list' && !readonly"
            aria-label="数据验证下拉"
            class="dv-select"
            :value="get(selected)"
            @change="setValue(selected, ($event.target as HTMLSelectElement).value)"
          >
            <option value="">选择…</option>
            <option v-for="o in activeSelectedDv.options" :key="o" :value="o">{{ o }}</option>
          </select><ChevronDown />
        </div>
        <div v-if="fxOpen" class="fx-pop">
          <button
            v-for="[name, tpl, desc] in FORMULA_CATALOG"
            :key="name"
            :disabled="readonly"
            @click="(edit(selected, tpl), (fxOpen = false))"
          >
            <b>{{ name }}</b> <span>{{ desc }}</span> <code>{{ tpl }}</code>
          </button>
        </div>
        <div v-if="filterOpen" class="filter-bar">
          <span>筛选列</span>
          <select aria-label="筛选列" v-model="filterCol">
            <option v-for="c in columns" :key="c" :value="c">{{ c }}</option>
          </select>
          <input aria-label="筛选关键字" placeholder="输入关键字筛选第 2–100 行" v-model="filterQuery" />
          <label><input type="checkbox" v-model="nonEmptyOnly" />仅非空</label>
          <button @click="((filterQuery = ''), (nonEmptyOnly = false))">清除</button>
          <button @click="filterOpen = false"><X /></button>
        </div>
        <input
          ref="xlsxImportInput"
          hidden
          type="file"
          accept=".xlsx"
          @change="uploadOfficeBinary($event.target as HTMLInputElement)"
        />
        <div
          class="grid"
          ref="scroll"
          :class="{
            'no-gridlines': !showGridlines,
            'no-headers': !showHeaders,
            'freeze-top': freezeSpec.rows > 0 || freezeSpec.cols > 0,
          }"
          :data-freeze-rows="freezeSpec.rows"
          :data-freeze-cols="freezeSpec.cols"
          :style="{ zoom: factor }"
        >
          <table>
            <thead v-if="showHeaders">
              <tr>
                <th class="corner-hdr">◢</th>
                <th
                  v-for="(c, ci) in columns"
                  :style="{
                    width: colWidthPx(c) + 'px',
                    minWidth: colWidthPx(c) + 'px',
                    maxWidth: colWidthPx(c) + 'px',
                    ...(ci < freezeSpec.cols ? { left: frozenColOffsets[c] + 'px' } : {}),
                  }"
                  :class="{
                    marked: selectedBare[0] === c,
                    'frozen-col': ci < freezeSpec.cols,
                    'frozen-col-edge': freezeSpec.cols > 0 && ci === freezeSpec.cols - 1,
                  }"
                  @contextmenu.prevent="openColMenu($event, c)"
                >
                  {{ c }}
                  <span class="col-resize" @pointerdown.stop="startColResize($event, c)"></span>
                </th>
              </tr>
            </thead>
            <tbody>
              <tr
                v-for="r in visibleRows"
                :key="r"
                :class="{
                  'frozen-row': r <= freezeSpec.rows,
                  'frozen-row-edge': freezeSpec.rows > 0 && r === freezeSpec.rows,
                }"
                :style="r <= freezeSpec.rows ? { '--freeze-top': (19 + (r - 1) * 26) + 'px' } : undefined"
              >
                <th
                  v-if="showHeaders"
                  :class="{ marked: selectedBare.slice(1) === String(r), 'frozen-row-hdr': freezeSpec.cols > 0 }"
                  @contextmenu.prevent="openRowMenu($event, r)"
                >
                  {{ r }}
                </th>
                <template v-for="(c, ci) in columns" :key="c">
                  <td
                    v-if="!mergeInfo.hidden.has(sk(c + r))"
                    :id="c + r"
                    :colspan="mergeInfo.spans.get(sk(c + r))?.[0]"
                    :rowspan="mergeInfo.spans.get(sk(c + r))?.[1]"
                    :tabindex="selected === sk(c + r) ? 0 : -1"
                    class="cell"
                    :class="{
                      selected: selected === sk(c + r),
                      inrange:
                        (selectedCells.length > 1 && selectedSet.has(sk(c + r))) ||
                        fillPreviewSet.has(sk(c + r)),
                      remote: remote.some((m) => m.target === sk(c + r)),
                      wrapped: get(sk(c + r) + '@wrap') === '1',
                      bordered: get(sk(c + r) + '@border') === '1',
                      'has-comment': commentedCells.has(sk(c + r)),
                      'frozen-col': ci < freezeSpec.cols,
                      'frozen-col-edge': freezeSpec.cols > 0 && ci === freezeSpec.cols - 1,
                    }"
                    :style="{
                      ...style(sk(c + r)),
                      ...(ci < freezeSpec.cols ? { left: frozenColOffsets[c] + 'px' } : {}),
                    }"
                    @mousedown="
                      editingCell === sk(c + r) ||
                      ((draggingRange = true), selectCell(c + r, $event.shiftKey))
                    "
                    @mouseenter="
                      fillDrag ? updateFillPreview(c + r) : draggingRange && selectCell(c + r, true)
                    "
                    @dblclick="openCell"
                    @keydown="cellKey"
                    @contextmenu.prevent="openCellMenu($event, c + r)"
                  >
                    <input
                      v-if="editingCell === sk(c + r) && !readonly"
                      :value="get(sk(c + r))"
                      @input="typeCell($event, sk(c + r))"
                      @compositionend="editCell(sk(c + r), field($event), $event.target as HTMLInputElement)"
                      @blur="flush(sk(c + r))"
                    /><span v-else>{{ display(sk(c + r)) }}</span>
                    <i
                      v-if="selected === sk(c + r) && !readonly && editingCell !== sk(c + r)"
                      class="fill-handle"
                      title="拖动自动填充"
                      @pointerdown.stop="startFillHandle"
                    ></i>
                  </td>
                </template>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
      <template v-else-if="ppt">
        <input
          ref="pptxImportInput"
          hidden
          type="file"
          accept=".pptx"
          @change="uploadOfficeBinary($event.target as HTMLInputElement)"
        />
        <div v-if="slideSorter && !presenting" class="slide-sorter" role="region" aria-label="幻灯片浏览视图">
          <div
            v-for="(id, idx) in orderedSlides"
            :key="id"
            class="sorter-card"
            :class="{ selected: slide === id, 'hidden-slide': isSlideHidden(id) }"
            @click="(selectSlide(id), (slideSorter = false))"
            @contextmenu.prevent="openThumbMenu($event, id)"
          >
            <div class="sorter-preview" :class="'theme-' + slideTheme" :style="slideBgStyle(id)">
              <b>{{ get('title:' + id) || '无标题幻灯片' }}</b>
              <small>{{ get('subtitle:' + id) }}</small>
            </div>
            <div class="sorter-meta">
              <span>第 {{ idx + 1 }} 页{{ isSlideHidden(id) ? ' · 已隐藏' : '' }}</span>
              <div class="sorter-actions" @click.stop>
                <button :disabled="readonly || idx <= 0" title="前移" @click="moveSlideOrder(id, -1)">←</button>
                <button
                  :disabled="readonly || idx >= orderedSlides.length - 1"
                  title="后移"
                  @click="moveSlideOrder(id, 1)"
                >
                  →
                </button>
                <button
                  :disabled="readonly || orderedSlides.length <= 1"
                  title="删除"
                  @click="deleteSlide(id)"
                >
                  ×
                </button>
              </div>
            </div>
          </div>
          <button v-if="!readonly" class="sorter-card sorter-add" @click="addNewSlide">+ 添加幻灯片</button>
        </div>
        <template v-else>
          <div v-if="thumbs" class="thumbs">
          <button
            v-for="(id, idx) in orderedSlides"
            :key="id"
            :class="{ selected: slide === id, 'hidden-slide': isSlideHidden(id) }"
            @click="selectSlide(id)"
            @contextmenu.prevent="openThumbMenu($event, id)"
          >
            <span>{{ idx + 1 }}</span>
            <div :class="'theme-' + slideTheme" :style="slideBgStyle(id)">
              <b>{{ get('title:' + id) }}</b><small>{{ get('subtitle:' + id) }}</small>
            </div>
          </button>
        </div>
        <div class="deck">
          <div
            class="stage"
            ref="stage"
            :class="{ showing: presenting, 'laser-cursor': presenting && laserOn }"
            @click="presenting && stepPresentation(1)"
            @contextmenu.prevent="openSlideMenu($event)"
          >
            <div
              v-if="presenting && presentBlank"
              class="blank-screen"
              :class="presentBlank"
              @click.stop="presentBlank = ''"
            ></div>
            <div
              v-else
              :key="'slide-' + slide + '-' + animReplay"
              class="slide"
              :class="[
                'theme-' + slideTheme,
                'layout-' + slideLayout(slide),
                'trans-' + slideTransition,
                'anim-' + slideAnim,
              ]"
              :style="{ zoom: Math.max(0.1, scale), ...slideBgStyle(slide) }"
              @click.self="clearShapeSelection()"
            >
              <textarea
                :key="'title' + slide"
                aria-label="幻灯片标题"
                :placeholder="presenting ? '' : '幻灯片标题'"
                :readonly="readonly || presenting"
                class="title"
                :style="style('title:' + slide)"
                :value="get('title:' + slide)"
                @focus="focus('title:' + slide)"
                @input="type($event, 'title:' + slide)"
                @compositionend="edit('title:' + slide, field($event))"
              ></textarea>
              <div v-if="slideLayout(slide) === 'two'" class="two-cols">
                <textarea
                  :key="'subtitle' + slide"
                  aria-label="幻灯片左栏"
                  :placeholder="presenting ? '' : '左栏内容'"
                  :readonly="readonly || presenting"
                  class="subtitle"
                  :style="style('subtitle:' + slide)"
                  :value="get('subtitle:' + slide)"
                  @focus="focus('subtitle:' + slide)"
                  @input="type($event, 'subtitle:' + slide)"
                  @compositionend="edit('subtitle:' + slide, field($event))"
                ></textarea>
                <textarea
                  :key="'extra' + slide"
                  aria-label="幻灯片右栏"
                  :placeholder="presenting ? '' : '右栏内容'"
                  :readonly="readonly || presenting"
                  class="subtitle"
                  :style="style('extra:' + slide)"
                  :value="get('extra:' + slide)"
                  @focus="focus('extra:' + slide)"
                  @input="type($event, 'extra:' + slide)"
                  @compositionend="edit('extra:' + slide, field($event))"
                ></textarea>
              </div>
              <textarea
                v-else-if="slideLayout(slide) !== 'blank'"
                :key="'subtitle' + slide"
                aria-label="幻灯片副标题"
                :placeholder="
                  presenting ? '' : slideLayout(slide) === 'content' ? '单击此处添加正文要点' : '幻灯片副标题'
                "
                :readonly="readonly || presenting"
                class="subtitle"
                :style="style('subtitle:' + slide)"
                :value="get('subtitle:' + slide)"
                @focus="focus('subtitle:' + slide)"
                @input="type($event, 'subtitle:' + slide)"
                @compositionend="edit('subtitle:' + slide, field($event))"
              ></textarea>
              <!-- Interactive SVG Shapes / Text Boxes / Images Layer -->
              <div
                v-for="s in slideShapes"
                :key="s.id"
                class="slide-shape"
                :class="[
                  {
                    selected: selectedShapeId === s.id || selectedShapeIds.includes(s.id),
                    'multi-selected': selectedShapeIds.length > 1 && selectedShapeIds.includes(s.id),
                    locked: Boolean(s.locked),
                  },
                  'shape-' + s.kind,
                ]"
                :data-shape-id="s.id"
                :data-group-id="s.groupId || ''"
                :data-x="s.x"
                :data-y="s.y"
                :data-w="s.w"
                :data-h="s.h"
                :data-locked="s.locked ? '1' : '0'"
                :style="shapeBox(s)"
                @pointerdown.stop="startShapeDrag($event, s, 'move')"
                @dblclick.stop="!readonly && !s.locked && s.kind !== 'image' && s.kind !== 'table' && (editingShapeId = s.id)"
                @contextmenu.prevent.stop="openSlideMenu($event, s)"
              >
                <img v-if="s.kind === 'image' && s.img" :src="s.img" alt="幻灯片图片" draggable="false" />
                <table
                  v-else-if="s.kind === 'table'"
                  class="ppt-table"
                  :style="{ fontSize: (s.fontSize || 14) + 'px' }"
                >
                  <tbody>
                    <tr
                      v-for="(row, rIdx) in s.rows || []"
                      :key="rIdx"
                      :class="{ 'ppt-table-header': rIdx === 0 && s.headerRow !== false }"
                    >
                      <td
                        v-for="(cell, cIdx) in row"
                        :key="cIdx"
                        :style="
                          rIdx === 0 && s.headerRow !== false
                            ? { background: s.fill || '#446995', color: '#ffffff' }
                            : { color: s.color || '#1f2937' }
                        "
                      >
                        <input
                          class="ppt-table-cell"
                          :aria-label="`表格第 ${rIdx + 1} 行第 ${cIdx + 1} 列`"
                          :readonly="readonly || presenting || Boolean(s.locked)"
                          :value="cell"
                          @pointerdown.stop="selectSingleShape(s.id)"
                          @dblclick.stop
                          @change="updateTableCell(s.id, rIdx, cIdx, ($event.target as HTMLInputElement).value)"
                          @blur="updateTableCell(s.id, rIdx, cIdx, ($event.target as HTMLInputElement).value)"
                        />
                      </td>
                    </tr>
                  </tbody>
                </table>
                <div
                  v-else-if="s.kind === 'textbox'"
                  class="free-textbox"
                  :style="{
                    background: s.fill || 'transparent',
                    color: s.color || '#1f2937',
                    fontSize: (s.fontSize || 20) + 'px',
                  }"
                >
                  <textarea
                    v-if="editingShapeId === s.id"
                    autofocus
                    :value="s.text"
                    @blur="
                      (updateShape(s.id, { text: ($event.target as HTMLTextAreaElement).value }),
                      (editingShapeId = ''))
                    "
                  ></textarea>
                  <span v-else>{{ s.text || '双击编辑文本' }}</span>
                </div>
                <template v-else>
                  <svg viewBox="0 0 100 100" preserveAspectRatio="none">
                    <rect v-if="s.kind === 'rect'" x="3" y="3" width="94" height="94" rx="4" :fill="s.fill" />
                    <rect
                      v-else-if="s.kind === 'dashed'"
                      x="3"
                      y="3"
                      width="94"
                      height="94"
                      rx="4"
                      fill="none"
                      :stroke="s.fill"
                      stroke-width="5"
                      stroke-dasharray="10 6"
                    />
                    <ellipse v-else-if="s.kind === 'circle'" cx="50" cy="50" rx="47" ry="47" :fill="s.fill" />
                    <polygon v-else-if="s.kind === 'diamond'" points="50,3 97,50 50,97 3,50" :fill="s.fill" />
                    <polygon
                      v-else-if="s.kind === 'arrow'"
                      points="4,32 62,32 62,12 96,50 62,88 62,68 4,68"
                      :fill="s.fill"
                    />
                    <polygon
                      v-else-if="s.kind === 'star'"
                      points="50,4 63,36 97,38 70,60 79,94 50,75 21,94 30,60 3,38 37,36"
                      :fill="s.fill"
                    />
                    <path
                      v-else-if="s.kind === 'callout'"
                      d="M6,8 H94 V74 H40 L20,94 V74 H6 Z"
                      :fill="s.fill"
                    />
                    <path
                      v-else-if="s.kind === 'plus'"
                      d="M36,6 H64 V36 H94 V64 H64 V94 H36 V64 H6 V36 H36 Z"
                      :fill="s.fill"
                    />
                    <rect
                      v-else-if="s.kind === 'minus'"
                      x="6"
                      y="38"
                      width="88"
                      height="24"
                      rx="4"
                      :fill="s.fill"
                    />
                    <line
                      v-else
                      x1="4"
                      y1="50"
                      x2="96"
                      y2="50"
                      :stroke="s.fill"
                      stroke-width="8"
                      stroke-linecap="round"
                    />
                  </svg>
                  <input
                    v-if="editingShapeId === s.id"
                    class="shape-inline-edit"
                    autofocus
                    :value="s.text"
                    @blur="
                      (updateShape(s.id, { text: ($event.target as HTMLInputElement).value }),
                      (editingShapeId = ''))
                    "
                    @keydown.enter="($event.target as HTMLInputElement).blur()"
                  />
                  <span
                    v-else-if="s.text"
                    class="shape-label"
                    :style="{ color: s.color || '#fff', fontSize: (s.fontSize || 16) + 'px' }"
                    >{{ s.text }}</span
                  >
                </template>
                <span
                  v-if="s.locked"
                  class="shape-lock-badge"
                  title="已锁定（解锁后可移动或删除）"
                >🔒</span>
                <span
                  v-if="selectedShapeId === s.id && !s.locked && !readonly && !presenting"
                  class="shape-resize"
                  title="拖动调整大小"
                  @pointerdown.stop="startShapeDrag($event, s, 'resize')"
                ></span>
              </div>
              <div
                v-if="slideMaster.logoText"
                class="slide-master-logo"
                :style="{ color: slideMaster.accentColor || undefined }"
              >
                {{ slideMaster.logoText }}
              </div>
              <div
                v-if="
                  (deckFooter.text || deckFooter.showNum) && !(deckFooter.hideTitle && currentSlidePos === 0)
                "
                class="slide-footer-bar"
              >
                <span>{{ deckFooter.text }}</span>
                <span v-if="deckFooter.showNum">{{ currentSlidePos + 1 }} / {{ orderedSlides.length }}</span>
              </div>
            </div>
            <div v-if="presenting" class="present-hud" @click.stop>
              <button :disabled="currentSlidePos <= 0" @click="stepPresentation(-1)"><ChevronLeft /></button>
              <span>{{ currentSlidePos + 1 }} / {{ orderedSlides.length }}</span>
              <button :disabled="currentSlidePos >= orderedSlides.length - 1" @click="stepPresentation(1)">
                <ChevronRight />
              </button>
              <button :class="{ on: laserOn }" @click="laserOn = !laserOn">激光笔</button>
              <button @click="presentBlank = presentBlank === 'black' ? '' : 'black'">黑屏 (B)</button>
              <button @click="((presenting = false), (presentBlank = ''))">退出</button>
            </div>
          </div>
          <textarea
            class="notes"
            placeholder="单击此处添加备注"
            :readonly="readonly"
            :value="get('notes:' + slide)"
            @focus="focus('notes:' + slide)"
            @input="type($event, 'notes:' + slide)"
            @compositionend="edit('notes:' + slide, field($event))"
          ></textarea>
        </div>
        </template>
      </template>
      <Word v-else-if="fmt === 'docx'" :factor="factor" :ruler="ruler" />
      <div v-else class="document">正在连接…</div>
      <div class="rail right">
        <button
          v-for="item in rightRailButtons"
          :key="item.name"
          :title="item.name"
          :class="{ on: panel === item.name }"
          @click="togglePane(item.name)"
        >
          <component :is="item.icon" />
        </button>
        <button
          title="修订"
          :disabled="actor.role === 'view'"
          :class="{ on: panel === '修订' }"
          @click="panel = '修订'"
        >
          <FilePenLine />
        </button>
        <button
          title="AI 助手"
          :class="{ on: panel === 'AI 助手' }"
          @click="panel = panel === 'AI 助手' ? '' : 'AI 助手'"
        >
          <Sparkles />
        </button>
      </div>
      <Review v-if="['历史', '讨论', '修订'].includes(panel) && actor.role !== 'view'" @jump="jump" />
      <aside v-else-if="panel && panel !== '查找' && !(fmt === 'docx' && panel === '页面属性')" class="review auxiliary">
        <header>
          {{ panel }}<button @click="panel = ''"><X /></button>
        </header>
        <section v-if="panel === '表格属性'" class="prop-panel">
          <p v-if="!word.inTable">当前光标不在表格内，可快捷插入新表格：</p>
          <div class="prop-btns">
            <button
              v-for="dim in ['2x2', '3x3', '4x3', '5x4']"
              :key="dim"
              :disabled="readonly"
              @click="word.run('table', dim)"
            >
              插入 {{ dim }}
            </button>
          </div>
          <template v-if="word.inTable">
            <hr />
            <div class="prop-btns">
              <button :disabled="readonly" @click="word.run('table:rowAbove')">上方插行</button>
              <button :disabled="readonly" @click="word.run('table:rowBelow')">下方插行</button>
              <button :disabled="readonly" @click="word.run('table:colLeft')">左侧插列</button>
              <button :disabled="readonly" @click="word.run('table:colRight')">右侧插列</button>
              <button :disabled="readonly" @click="word.run('table:delRow')">删行</button>
              <button :disabled="readonly" @click="word.run('table:delCol')">删列</button>
              <button :disabled="readonly" class="danger" @click="word.run('table:delTable')">
                删除表格
              </button>
            </div>
          </template>
        </section>
        <section v-else-if="panel === '图片属性'" class="prop-panel">
          <div class="prop-btns">
            <button :disabled="readonly" @click="word.run('picture')">上传图片…</button>
            <button :disabled="readonly" @click="word.run('draw')">手绘插图…</button>
          </div>
          <template v-if="word.inPicture">
            <div class="prop-group">
              <b>大小与旋转</b>
              <label
                >宽度 (px)
                <input
                  type="number"
                  aria-label="图片宽度"
                  min="40"
                  max="999"
                  :disabled="readonly"
                  :value="word.pictureWidth"
                  @change="word.run('pictureWidth', ($event.target as HTMLInputElement).value)"
              /></label>
              <label
                >高度 (px)
                <input
                  type="number"
                  aria-label="图片高度"
                  min="30"
                  max="999"
                  :disabled="readonly"
                  :value="word.pictureHeight || ''"
                  placeholder="自动"
                  @change="word.run('pictureHeight', ($event.target as HTMLInputElement).value)"
              /></label>
              <label class="prop-check"
                ><input
                  type="checkbox"
                  :disabled="readonly"
                  :checked="word.pictureLock"
                  @change="word.run('pictureLock', ($event.target as HTMLInputElement).checked ? '1' : '0')"
                />锁定纵横比</label
              >
              <label
                >旋转角度 (°)
                <input
                  type="number"
                  aria-label="图片旋转角度"
                  min="0"
                  max="359"
                  :disabled="readonly"
                  :value="word.pictureRot"
                  @change="word.run('pictureRot', ($event.target as HTMLInputElement).value)"
              /></label>
            </div>
            <div class="prop-group">
              <b>透明度 · {{ word.pictureTransp }}%</b>
              <input
                type="range"
                aria-label="图片透明度"
                min="0"
                max="95"
                step="5"
                :disabled="readonly"
                :value="word.pictureTransp"
                @change="word.run('pictureTransp', ($event.target as HTMLInputElement).value)"
              />
            </div>
            <div class="prop-group">
              <b>四边裁剪偏移（%，保留原图）</b>
              <div class="prop-grid-2">
                <label
                  v-for="([label, side, idx]) in [
                    ['上', 't', 0],
                    ['右', 'r', 1],
                    ['下', 'b', 2],
                    ['左', 'l', 3],
                  ] as const"
                  :key="side"
                  >{{ label }}
                  <input
                    type="number"
                    :aria-label="'裁剪' + label"
                    min="0"
                    max="85"
                    :disabled="readonly"
                    :value="Number((word.pictureCrop || '0,0,0,0').split(',')[idx] || 0)"
                    @change="word.run('pictureCropSide', side + '=' + ($event.target as HTMLInputElement).value)"
                  />
                </label>
              </div>
            </div>
            <div class="prop-group">
              <b>环绕与边框</b>
              <label
                >文字环绕
                <select
                  aria-label="图片环绕方式"
                  :disabled="readonly"
                  :value="word.pictureWrap"
                  @change="word.run('pictureWrap', ($event.target as HTMLSelectElement).value)"
                >
                  <option value="">嵌入型</option>
                  <option value="left">四周型左对齐</option>
                  <option value="right">四周型右对齐</option>
                  <option value="behind">衬于文字下方</option>
                  <option value="front">浮于文字上方</option>
                  <option value="block">上下型</option>
                </select></label
              >
              <label
                >位置锚点
                <select
                  aria-label="图片位置锚点"
                  :disabled="readonly"
                  :value="word.pictureAnchor || 'text'"
                  @change="word.run('pictureAnchor', ($event.target as HTMLSelectElement).value)"
                >
                  <option value="text">随文字移动</option>
                  <option value="page">在页面上固定位置</option>
                </select></label
              >
              <label
                >图片边框
                <select
                  aria-label="图片边框样式"
                  :disabled="readonly"
                  :value="word.pictureBorder"
                  @change="word.run('pictureBorder', ($event.target as HTMLSelectElement).value)"
                >
                  <option value="">无边框</option>
                  <option value="#185ABD:1">细边框 · 主题蓝</option>
                  <option value="#185ABD:2">中边框 · 主题蓝</option>
                  <option value="#185ABD:4">粗边框 · 主题蓝</option>
                  <option value="#444444:2">深灰边框</option>
                  <option value="#C42B1C:2">强调红边框</option>
                </select></label
              >
            </div>
            <div class="prop-btns">
              <button :disabled="readonly" @click="word.run('alt')">替换文字…</button>
              <button :disabled="readonly" @click="word.run('resetPicture')">重置图片</button>
              <button :disabled="readonly" class="danger" @click="word.run('delPicture')">删除图片</button>
            </div>
          </template>
          <p v-else>单击正文中的图片后，可在此调整大小、旋转、透明度、裁剪、环绕与边框。</p>
        </section>
        <section v-else-if="panel === '页面属性'" class="prop-panel">
          <p>纸张：{{ word.layout.w }} × {{ word.layout.h }} px</p>
          <div class="prop-btns">
            <button
              v-for="p in ['A4', 'A3', 'A5', 'Letter', 'B5']"
              :key="p"
              :disabled="readonly"
              @click="word.run('paper', p)"
            >
              {{ p }}
            </button>
            <button :disabled="readonly" @click="word.run('orientation', '')">横/纵向</button>
          </div>
          <div class="prop-btns">
            <button :disabled="readonly" @click="word.run('margin', 'normal')">标准边距</button>
            <button :disabled="readonly" @click="word.run('margin', 'small')">窄边距</button>
            <button :disabled="readonly" @click="word.run('pageMargins', '72,72,88,88')">适中边距</button>
          </div>
          <hr />
          <label
            >页眉文字
            <input
              :disabled="readonly"
              :value="word.layout.header || ''"
              placeholder="例如：项目计划书"
              :maxlength="200"
              @input="word.run('pageProp', 'header=' + ($event.target as HTMLInputElement).value)"
            />
          </label>
          <label
            >页脚文字
            <input
              :disabled="readonly"
              :value="word.layout.footer || ''"
              placeholder="例如：内部资料"
              :maxlength="200"
              @input="word.run('pageProp', 'footer=' + ($event.target as HTMLInputElement).value)"
            />
          </label>
          <label
            >分栏版式
            <select
              :disabled="readonly"
              :value="word.layout.cols || '1'"
              @change="word.run('pageProp', 'cols=' + ($event.target as HTMLSelectElement).value)"
            >
              <option value="1">1 栏</option>
              <option value="2">2 栏</option>
              <option value="3">3 栏</option>
            </select>
          </label>
          <label
            >页码位置
            <select
              :disabled="readonly"
              :value="word.layout.pageNum || ''"
              @change="word.run('pageProp', 'pageNum=' + ($event.target as HTMLSelectElement).value)"
            >
              <option value="">不显示</option>
              <option v-for="item in numberPositions" :key="item.value" :value="item.value">{{ item.label }}</option>
            </select>
          </label>
          <label
            >页面水印
            <input
              :disabled="readonly"
              :value="word.layout.watermark || ''"
              placeholder="例如：草稿 / 机密"
              :maxlength="40"
              @input="word.run('pageProp', 'watermark=' + ($event.target as HTMLInputElement).value)"
            />
          </label>
          <label
            >纸张底色
            <input
              type="color"
              :disabled="readonly"
              :value="word.layout.bg || '#ffffff'"
              @change="
                word.run(
                  'pageProp',
                  'bg=' +
                    (($event.target as HTMLInputElement).value === '#ffffff'
                      ? ''
                      : ($event.target as HTMLInputElement).value),
                )
              "
            />
          </label>
        </section>
        <!-- Excel Property Panels -->
        <section v-else-if="panel === '单元格属性'" class="prop-panel">
          <p>当前选区：{{ selectionLabel }}</p>
          <label
            >数字格式
            <select
              :disabled="readonly"
              :value="get(selected + '@numfmt') || 'general'"
              @change="action('cellStyle', 'numfmt=' + ($event.target as HTMLSelectElement).value)"
            >
              <option value="general">常规</option>
              <option value="currency">货币 (¥)</option>
              <option value="percent">百分比 (%)</option>
              <option value="comma">千分位</option>
              <option value="fixed2">两位小数</option>
              <option value="fixed0">整数</option>
            </select>
          </label>
          <label
            >水平对齐
            <select
              :disabled="readonly"
              :value="get(selected + '@align') || 'left'"
              @change="action('cellStyle', 'align=' + ($event.target as HTMLSelectElement).value)"
            >
              <option value="left">左对齐</option>
              <option value="center">居中</option>
              <option value="right">右对齐</option>
            </select>
          </label>
          <label
            >垂直对齐
            <select
              :disabled="readonly"
              :value="get(selected + '@valign') || 'middle'"
              @change="action('cellStyle', 'valign=' + ($event.target as HTMLSelectElement).value)"
            >
              <option value="top">顶端</option>
              <option value="middle">居中</option>
              <option value="bottom">底端</option>
            </select>
          </label>
          <div class="prop-btns">
            <button :disabled="readonly" @click="toggleMerge">
              {{ isSelectedMerged ? '取消合并' : '合并居中' }}
            </button>
            <button :disabled="readonly" @click="applyTableStyle">套用表格样式</button>
            <button :disabled="readonly" @click="action('clearStyle')">清除格式</button>
          </div>
          <hr />
          <h4>条件格式（当前 {{ selectedBare[0] }} 列）</h4>
          <label
            >规则类型
            <select v-model="cfDraft.kind" :disabled="readonly" aria-label="条件格式类型">
              <option value="gt">大于阈值</option>
              <option value="lt">小于阈值</option>
              <option value="dup">突出显示重复值</option>
              <option value="bar">数据条</option>
            </select>
          </label>
          <label v-if="cfDraft.kind === 'gt' || cfDraft.kind === 'lt'"
            >阈值
            <input v-model.number="cfDraft.threshold" type="number" :disabled="readonly" aria-label="条件格式阈值" />
          </label>
          <label
            >标记颜色
            <input v-model="cfDraft.color" type="color" :disabled="readonly" />
          </label>
          <button :disabled="readonly || cfRules.length >= 12" @click="addCfRule">添加条件格式</button>
          <div v-for="r in activeSheetCf" :key="r.id" class="cf-rule-item">
            <span class="cf-swatch" :style="{ background: r.color }"></span>
            <span>
              {{ r.col }}列 ·
              {{
                r.kind === 'gt'
                  ? `> ${r.threshold}`
                  : r.kind === 'lt'
                    ? `< ${r.threshold}`
                    : r.kind === 'dup'
                      ? '重复值'
                      : '数据条'
              }}
            </span>
            <button :disabled="readonly" @click="removeCfRule(r.id)">删除</button>
          </div>
        </section>
        <section
          v-else-if="sheet && ['选区图表', '数据验证', '名称与求值'].includes(panel)"
          class="prop-panel"
        >
          <ExcelTools
            :mode="panel === '数据验证' ? 'dv' : panel === '名称与求值' ? 'names' : 'charts'"
            :readonly="readonly"
            :active-sheet="activeSheet"
            :selected-bare="selectedBare"
            :selected-range="selectionLabel"
            :sheets="sheetList"
            :get="get"
            :dv-rules="dvRules"
            :charts="sheetCharts"
            :defined-names="definedNames"
            :active-formula="get(selected)"
            @save-dv="(r) => setValue('dv', r.length ? JSON.stringify(r) : '')"
            @save-charts="(c) => setValue('charts', c.length ? JSON.stringify(c) : '')"
            @save-names="(n) => setValue('names', Object.keys(n).length ? JSON.stringify(n) : '')"
            @close="panel = ''"
          />
        </section>
        <!-- PowerPoint Property Panels -->
        <section v-else-if="panel === '幻灯片母版'" class="prop-panel">
          <PptTools
            mode="master"
            :readonly="readonly"
            :master="slideMaster"
            @update:master="saveSlideMaster"
            @reset:master="saveSlideMaster({})"
            @close="panel = ''"
          />
        </section>
        <section v-else-if="panel === '幻灯片属性'" class="prop-panel">
          <label
            >主题配色
            <select
              :disabled="readonly"
              :value="slideTheme"
              @change="action('theme', ($event.target as HTMLSelectElement).value)"
            >
              <option value="light">简约白</option>
              <option value="blue">商务蓝</option>
              <option value="dark">深海夜</option>
              <option value="warm">暖砂橙</option>
              <option value="green">墨绿林</option>
            </select>
          </label>
          <label
            >当前页版式
            <select
              :disabled="readonly"
              :value="slideLayout(slide)"
              @change="action('layout', ($event.target as HTMLSelectElement).value)"
            >
              <option value="title">标题幻灯片</option>
              <option value="content">标题和内容</option>
              <option value="two">两栏内容</option>
              <option value="blank">仅标题</option>
            </select>
          </label>
          <label
            >单页背景
            <select
              :disabled="readonly"
              :value="slideBg(slide)"
              @change="setValue('bg:' + slide, ($event.target as HTMLSelectElement).value)"
            >
              <option value="">跟随主题</option>
              <option value="grad1">海洋渐变</option>
              <option value="grad2">暮色渐变</option>
              <option value="grad3">翠林渐变</option>
              <option value="grad4">暖阳渐变</option>
              <option value="#1e293b">深岩灰</option>
            </select>
          </label>
          <label
            >切换效果
            <select
              :disabled="readonly"
              :value="slideTransition"
              @change="action('transition', ($event.target as HTMLSelectElement).value)"
            >
              <option value="none">无</option>
              <option value="fade">淡入淡出</option>
              <option value="slide">推入滑动</option>
              <option value="zoom">缩放切换</option>
            </select>
          </label>
          <label
            >内容动画
            <select
              :disabled="readonly"
              :value="slideAnim"
              @change="action('anim', ($event.target as HTMLSelectElement).value)"
            >
              <option value="none">无</option>
              <option value="fadeIn">内容淡入</option>
              <option value="riseUp">上浮出现</option>
              <option value="zoomIn">缩放进入</option>
            </select>
          </label>
          <hr />
          <label
            >页脚文字
            <input
              :disabled="readonly"
              :value="deckFooter.text"
              placeholder="全局页脚"
              @change="saveDeckFooter({ text: ($event.target as HTMLInputElement).value })"
            />
          </label>
          <div class="prop-btns">
            <label
              ><input
                type="checkbox"
                :disabled="readonly"
                :checked="deckFooter.showNum"
                @change="saveDeckFooter({ showNum: ($event.target as HTMLInputElement).checked })"
              />显示页码</label
            >
            <label
              ><input
                type="checkbox"
                :disabled="readonly"
                :checked="deckFooter.hideTitle"
                @change="saveDeckFooter({ hideTitle: ($event.target as HTMLInputElement).checked })"
              />首页隐藏</label
            >
          </div>
          <div class="prop-btns">
            <button :disabled="readonly || currentSlidePos <= 0" @click="moveSlideOrder(slide, -1)">
              上移此页
            </button>
            <button
              :disabled="readonly || currentSlidePos >= orderedSlides.length - 1"
              @click="moveSlideOrder(slide, 1)"
            >
              下移此页
            </button>
            <button
              :disabled="readonly || orderedSlides.length <= 1"
              class="danger"
              @click="deleteSlide(slide)"
            >
              删除此页
            </button>
          </div>
        </section>
        <section v-else-if="panel === '形状属性'" class="prop-panel">
          <div class="prop-btns">
            <button :disabled="readonly" @click="addShape('textbox')">+ 文本框</button>
            <button :disabled="readonly" @click="addShape('rect')">+ 矩形</button>
            <button :disabled="readonly" @click="addShape('circle')">+ 圆形</button>
            <button :disabled="readonly" @click="addShape('arrow')">+ 箭头</button>
            <button :disabled="readonly" @click="addShape('table')">+ 表格</button>
            <button :disabled="readonly" @click="pptImageInput?.click()">+ 图片</button>
          </div>
          <template v-if="selectedShape">
            <hr />
            <PptTools
              v-if="selectedShape.kind === 'table'"
              mode="table"
              :readonly="readonly"
              :table-shape="selectedShape as SlideTableShape"
              @update:table="(patch) => updateShape(selectedShape!.id, patch)"
            />
            <label v-if="selectedShape.kind !== 'image' && selectedShape.kind !== 'table'"
              >对象文字
              <input
                :disabled="readonly"
                :value="selectedShape.text"
                @change="updateShape(selectedShape.id, { text: ($event.target as HTMLInputElement).value })"
              />
            </label>
            <label v-if="selectedShape.kind !== 'image' && selectedShape.kind !== 'table'"
              >填充颜色
              <input
                type="color"
                :disabled="readonly"
                :value="selectedShape.fill || '#446995'"
                @input="updateShape(selectedShape.id, { fill: ($event.target as HTMLInputElement).value })"
              />
            </label>
            <div class="prop-btns">
              <button :disabled="readonly || selectedShapes.length < 2" @click="groupSelectedShapes()">组合对象</button>
              <button :disabled="readonly || !pptState.selectedHasGroup" @click="ungroupSelectedShapes()">取消组合</button>
            </div>
            <div class="prop-btns">
              <button :disabled="readonly" @click="arrangeShapes('alignLeft')">左对齐</button>
              <button :disabled="readonly" @click="arrangeShapes('alignCenter')">水平居中</button>
              <button :disabled="readonly" @click="arrangeShapes('alignRight')">右对齐</button>
              <button :disabled="readonly" @click="arrangeShapes('alignTop')">顶端对齐</button>
              <button :disabled="readonly" @click="arrangeShapes('alignMiddle')">垂直居中</button>
              <button :disabled="readonly" @click="arrangeShapes('alignBottom')">底端对齐</button>
            </div>
            <div class="prop-btns">
              <button :disabled="readonly || selectedShapes.length < 3" @click="arrangeShapes('distributeH')">横向分布</button>
              <button :disabled="readonly || selectedShapes.length < 3" @click="arrangeShapes('distributeV')">纵向分布</button>
              <button
                :disabled="readonly || Boolean(selectedShape.locked)"
                @click="updateShape(selectedShape.id, { rot: ((selectedShape.rot || 0) + 90) % 360 })"
              >
                旋转 90° ({{ selectedShape.rot || 0 }}°)
              </button>
            </div>
            <div class="prop-btns">
              <button :disabled="readonly" @click="stepShapeOrder(selectedShape.id, 'front')">置于顶层</button>
              <button :disabled="readonly" @click="stepShapeOrder(selectedShape.id, 'forward')">上移一层</button>
              <button :disabled="readonly" @click="stepShapeOrder(selectedShape.id, 'backward')">下移一层</button>
              <button :disabled="readonly" @click="stepShapeOrder(selectedShape.id, 'back')">置于底层</button>
            </div>
            <div class="prop-btns">
              <button :disabled="readonly" @click="duplicateSelectedShapes()">复制对象</button>
              <button :disabled="readonly" @click="toggleLockSelectedShapes()">
                {{ selectedShape.locked ? '解锁对象' : '锁定对象' }}
              </button>
              <button :disabled="readonly || Boolean(selectedShape.locked)" class="danger" @click="deleteShape(selectedShape.id)">删除</button>
            </div>
          </template>
          <p v-else>点击幻灯片上的对象可选中拖动、缩放或修改属性。</p>
        </section>
        <section v-else-if="panel === '成员'">
          <p>当前在线</p>
          <article v-for="m in memberList">
            {{ m.name }} · {{ m.role === 'owner' ? '负责人' : m.role === 'view' ? '只读' : '编辑' }} ·
            {{ position(m.target) }}
          </article>
          <p>复制地址后，仅有团队权限的成员可打开。演示环境请使用独立角色链接。</p>
          <div v-if="team === 'demo'" class="demo-links">
            <a
              v-for="(label, id) in { owner: '负责人', edit: '编辑成员', view: '只读成员' }"
              :href="documentLink + '?as=' + id"
              target="_blank"
              rel="noopener"
              >{{ label }}</a
            >
          </div>
          <input readonly :value="documentLink" @focus="($event.target as HTMLInputElement).select()" />
        </section>
        <section v-else-if="panel === '设置'" class="prop-panel settings-drawer">
          <h3>功能区布局</h3>
          <div class="prop-btns">
            <button
              v-for="(label, k) in layoutOptions"
              :key="k"
              :class="{ active: ribbonStyle === k }"
              @click="ribbonStyle = k"
            >
              {{ label }}
            </button>
          </div>
          <h3>显示功能区</h3>
          <div class="prop-btns">
            <button
              v-for="(label, k) in displayOptions"
              :key="k"
              :class="{ active: ribbonDisplay === k }"
              @click="((ribbonDisplay = k), (peek = false))"
            >
              {{ label }}
            </button>
          </div>
          <hr />
          <h3>界面与阅读偏好</h3>
          <label class="setting-toggle"
            ><span>深色界面</span><input type="checkbox" v-model="darkUi"
          /></label>
          <label v-if="fmt === 'docx'" class="setting-toggle"
            ><span>单独的页面</span><input type="checkbox" v-model="word.separatePages"
          /></label>
          <label v-if="fmt === 'docx'" class="setting-toggle"
            ><span>显示标尺</span><input type="checkbox" v-model="ruler"
          /></label>
          <label v-if="fmt === 'docx'" class="setting-toggle"
            ><span>显示编辑标记 ¶</span><input type="checkbox" v-model="word.showMarks"
          /></label>
          <hr />
          <h3>辅助功能</h3>
          <button @click="shortcutsOpen = true"><Accessibility />键盘快捷键与辅助功能 →</button>
          <button v-if="fmt === 'docx'" @click="panel = '文档检查'"><HelpCircle />检查文档可读性 →</button>
        </section>
        <section v-else-if="panel === '文档检查'" class="prop-panel">
          <h3>文档检查（编辑器）</h3>
          <p v-if="!proofIssues.length">未发现明显的重复用词、多余空格或中英文标点混用问题。</p>
          <template v-else>
            <p>发现 {{ proofIssues.length }} 处建议检查项，点击可跳转定位：</p>
            <button
              v-for="(iss, idx) in proofIssues"
              :key="idx"
              class="proof-item"
              @click="word.select(iss.start, iss.end)"
            >
              <b>{{ iss.kind }}</b>
              <small>{{ iss.detail }}</small>
            </button>
          </template>
          <hr />
          <div class="prop-btns">
            <button @click="statsOpen = true">查看字数统计</button>
            <button @click="openSearch">查找和替换</button>
          </div>
        </section>
        <AccountAssistant v-else-if="panel === 'AI 助手'" :cells="selectedCells" :slide="slide" />
        <section v-else>
          <h3>Core Office</h3>
          <p>团队草稿 · r{{ state.content }} · {{ saved }}</p>
          <p>
            文字支持 DOCX 导入导出、超链接、页眉页脚、水印、表格与手绘；表格支持多工作表、35+
            公式、自动填充、合并与图表；演示支持主题、版式、图片/文本框/图形与动画。
          </p>
          <a href="/office-static/core-office-source.zip">AGPL-3.0-only · 源码</a
          ><a href="/office-static/THIRD-PARTY-NOTICES.txt">第三方许可声明</a>
        </section>
      </aside>
    </div>
    <footer class="status">
      <template v-if="sheet"
        ><ChevronLeft /><ChevronRight /><button title="新建工作表" :disabled="readonly" @click="addSheet">
          <Plus /></button
        ><Menu />
        <div class="sheet-tabs">
          <button
            v-for="s in sheetList"
            :key="s.id"
            class="sheet-tab"
            :class="{ current: activeSheet === s.id }"
            @click="switchSheet(s.id)"
            @dblclick="!readonly && (sheetRenameDialog = { id: s.id, name: s.name })"
            @contextmenu.prevent="openSheetTabMenu($event, s)"
          >
            {{ s.name }}
          </button>
        </div>
        <span v-if="sheetStats" class="sheet-stats">
          计数 {{ sheetStats.count }}
          <template v-if="sheetStats.avg !== null"> · 平均值 {{ sheetStats.avg }}</template>
          <template v-if="sheetStats.sum !== null"> · 求和 {{ sheetStats.sum }}</template>
        </span>
      </template>
      <template v-else
        ><button v-if="ppt" @click="action('放映')"><Presentation /></button
        ><button v-if="!ppt" title="打开页面导航" @click="word.nav = word.nav === '页面' ? '' : '页面'">
          {{ footerText }}</button
        ><span v-else>{{ footerText }}</span
        ><button v-if="!ppt" class="stats-btn" title="查看详细字数统计" @click="statsOpen = true">
          {{ [...get('body').replace(/\s/g, '')].length }} 个字</button
        ><span v-if="!ppt" class="language">中文(中国)</span
        ><button
          v-if="fmt === 'docx'"
          class="proof-status"
          title="打开文档检查（编辑器）"
          @click="action('proofCheck')"
        >
          编辑器建议: {{ proofIssues.length ? proofIssues.length + ' 处' : '就绪' }}
        </button></template
      >
      <button class="since" v-if="remote.length" @click="panel = '成员'">
        {{ remote[0].name }} · {{ position(remote[0].target) }}
      </button>
      <div class="space"></div>
      <template v-if="!sheet"
        ><button
          v-if="fmt === 'docx'"
          title="阅读视图"
          :class="{ on: readingView }"
          @click="action('toggleReading')"
        >
          <BookOpen /></button
      ></template>
      <button
        v-if="ppt"
        title="幻灯片浏览视图"
        :class="{ on: slideSorter }"
        @click="slideSorter = !slideSorter"
      >
        <LayoutGrid /></button
      ><button title="缩小" @click="action('缩小')"><Minus /></button
      ><input
        class="zoom-slider"
        type="range"
        aria-label="缩放滑块"
        min="30"
        max="220"
        step="5"
        :value="actualZoom"
        @input="setZoom(Number(($event.target as HTMLInputElement).value))"
      /><button title="放大" @click="action('放大')"><Plus /></button
      ><span class="zoom-pop-wrap"
        ><button title="选择缩放比例" @click="zoomMenuOpen = !zoomMenuOpen">{{ actualZoom }}%</button>
        <div v-if="zoomMenuOpen" class="zoom-pop" role="menu" aria-label="缩放预设">
          <button
            v-for="pct in [50, 75, 100, 125, 150, 200]"
            :key="pct"
            role="menuitem"
            :class="{ active: actualZoom === pct }"
            @click="(setZoom(pct), (zoomMenuOpen = false))"
          >
            {{ pct }}%
          </button>
          <hr />
          <button role="menuitem" @click="(fitPageWidth(), (zoomMenuOpen = false))">页面宽度</button>
        </div></span
      ><button title="实际大小" @click="setZoom(100)"><Maximize2 /></button
      ><button title="适合宽度" @click="fitPageWidth">
        <ArrowRightLeft /><span class="fit-label">最佳宽度</span>
      </button>
    </footer>
    <PageSetupDialog v-if="fmt === 'docx' && panel === '页面属性'" @close="panel = ''" />
    <ContextMenu
      v-if="ctxMenu"
      :x="ctxMenu.x"
      :y="ctxMenu.y"
      :items="ctxMenu.items"
      @close="ctxMenu = null"
    />
    <!-- Accessible In-App Modals (replacing window.prompt) -->
    <div v-if="renameDialog !== null" class="import-backdrop" @click.self="renameDialog = null">
      <section class="import-dialog" role="dialog" aria-label="重命名文档">
        <h2>重命名文档</h2>
        <label class="dlg-field"
          >文件名<input v-model="renameDialog" autofocus @keydown.enter="commitRename"
        /></label>
        <footer>
          <button @click="renameDialog = null">取消</button
          ><button class="primary" @click="commitRename">保存</button>
        </footer>
      </section>
    </div>
    <div v-if="sheetRenameDialog" class="import-backdrop" @click.self="sheetRenameDialog = null">
      <section class="import-dialog" role="dialog" aria-label="重命名工作表">
        <h2>重命名工作表</h2>
        <label class="dlg-field"
          >工作表名称<input v-model="sheetRenameDialog.name" autofocus @keydown.enter="renameSheetCommit"
        /></label>
        <footer>
          <button @click="sheetRenameDialog = null">取消</button
          ><button class="primary" @click="renameSheetCommit">确定</button>
        </footer>
      </section>
    </div>
    <div v-if="statsOpen" class="import-backdrop" @click.self="statsOpen = false">
      <section class="import-dialog" role="dialog" aria-label="字数统计">
        <h2>字数统计</h2>
        <table class="stats-table">
          <tr>
            <td>页数</td>
            <td>{{ word.pages }}</td>
          </tr>
          <tr>
            <td>段落数</td>
            <td>{{ word.stats.paragraphs }}</td>
          </tr>
          <tr>
            <td>字数（不含空格）</td>
            <td>{{ word.stats.chars }}</td>
          </tr>
          <tr>
            <td>字符数（含空格）</td>
            <td>{{ word.stats.charsWithSpaces }}</td>
          </tr>
          <tr>
            <td>中文字符</td>
            <td>{{ word.stats.cjk }}</td>
          </tr>
          <tr>
            <td>英文/数字词数</td>
            <td>{{ word.stats.englishWords }}</td>
          </tr>
          <tr>
            <td>当前选区字符</td>
            <td>{{ Math.max(0, word.selection.end - word.selection.start) }}</td>
          </tr>
        </table>
        <footer><button class="primary" @click="statsOpen = false">关闭</button></footer>
      </section>
    </div>
    <div v-if="shortcutsOpen" class="import-backdrop" @click.self="shortcutsOpen = false">
      <section class="import-dialog" role="dialog" aria-label="键盘快捷键">
        <h2>键盘快捷键</h2>
        <table class="stats-table">
          <tr>
            <td>保存 / 同步</td>
            <td>Ctrl+S</td>
          </tr>
          <tr>
            <td>撤销 / 重做</td>
            <td>Ctrl+Z / Ctrl+Y / Ctrl+Shift+Z</td>
          </tr>
          <tr>
            <td>加粗 / 斜体 / 下划线</td>
            <td>Ctrl+B / Ctrl+I / Ctrl+U</td>
          </tr>
          <tr>
            <td>查找 / 替换</td>
            <td>Ctrl+F / Ctrl+H</td>
          </tr>
          <tr>
            <td>新建批注</td>
            <td>Ctrl+Alt+M</td>
          </tr>
          <tr>
            <td>插入超链接 (Word)</td>
            <td>Ctrl+K</td>
          </tr>
          <tr>
            <td>粘贴纯文本 (Word / Excel)</td>
            <td>Ctrl+Shift+V</td>
          </tr>
          <tr>
            <td>插入分页符 (Word)</td>
            <td>Ctrl+Enter</td>
          </tr>
          <tr>
            <td>向下/向右填充 / 今日日期 (Excel)</td>
            <td>Ctrl+D / Ctrl+R / Ctrl+;</td>
          </tr>
          <tr>
            <td>幻灯片放映 / 黑屏 / 白屏 (PPT)</td>
            <td>F5 / Shift+F5 / B / W</td>
          </tr>
        </table>
        <footer><button class="primary" @click="shortcutsOpen = false">关闭</button></footer>
      </section>
    </div>
    <div v-if="error || currentDraft" class="notice">
      {{ error }}
      <template v-if="currentDraft"
        ><p>团队版本 · {{ state.values[currentDraft] }}</p>
        <p>我的草稿 · {{ drafts[currentDraft].value }}</p>
        <button @click="resolveDraft(false)">采用团队版本</button>
        <button @click="resolveDraft(true)">提交我的版本</button></template
      >
      <button v-else @click="error = ''"><X /></button>
    </div>
  </main>
</template>
