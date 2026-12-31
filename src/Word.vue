<script setup lang="ts">
import {pageLabel, parseSections, resolvedSection, type SectionOverride} from "./pageNumbers"
import PaperTools from './PaperTools.vue'
import {
  definition,
  headingKeys,
  indexPaper,
  paintPaper,
  identity,
  paperDOM,
  parseCustomStyles,
  computeHeadingNumbers,
  type CustomStyle,
  type Target,
  type PageNote,
  type HKey,
} from './paper'
import { shallowRef, ref, computed, onMounted, onBeforeUnmount, watch, nextTick } from 'vue'
import InsertTools from './InsertTools.vue'
import { linearMath, renderMath } from './equation'
import { Fragment, Slice } from 'prosemirror-model'
import { EditorState, NodeSelection, TextSelection } from 'prosemirror-state'
import { EditorView, DecorationSet, Decoration } from 'prosemirror-view'
import { baseKeymap, splitBlock } from 'prosemirror-commands'
import { keymap } from 'prosemirror-keymap'
import 'prosemirror-view/style/prosemirror.css'
import './word.css'
import {
  state,
  get,
  drafts,
  edit,
  flush,
  readonly,
  mode,
  members,
  actor,
  cursor,
  focus,
  error,
  fileMessage,
  transferring,
  pending,
  online,
  undo,
  send,
  type Entry,
} from './session'
import {
  schema,
  fromModel,
  toModel,
  encodeModel,
  plain,
  offsets,
  markKeys,
  legacy,
  type WordModel,
  type Styles,
} from './wordModel'
import { paginate } from './paginate'
import { word, type HeadingItem } from './word'
import ContextMenu, { type MenuItem } from './ContextMenu.vue'
import {
  Scissors,
  Copy,
  Clipboard,
  ClipboardType,
  ClipboardPaste,
  FileCode2,
  Link2,
  PaintRoller,
  AlignLeft,
  Search,
  BoxSelect,
  Trash2,
  ImageIcon,
  Rows3,
  Plus,
  Minus,
  Type,
  Scaling,
} from '@lucide/vue'
import ParagraphDialog from './ParagraphDialog.vue'
import TabsDialog from './TabsDialog.vue'
import FontDialog from './FontDialog.vue'
import SplitCellDialog from './SplitCellDialog.vue'
import DeleteCellDialog, { type DeleteCellAction } from './DeleteCellDialog.vue'
import DrawPad from './DrawPad.vue'
import { panel } from './session'
import {
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Highlighter,
  Link as LinkIcon,
  MessageSquarePlus,
  Eraser,
} from '@lucide/vue'

const props = defineProps<{ factor: number; ruler: boolean }>()
const root = ref<HTMLElement>(),
  input = ref<HTMLInputElement>(),
  image = ref<HTMLInputElement>()
const drawOpen = ref(false)
const symbolsOpen = ref(false)
const linkDialog = ref<{ text: string; url: string; from: number; to: number } | null>(null)
const ctxMenu = ref<{ x: number; y: number; items: MenuItem[] } | null>(null)
const tableHandle = ref<{ top: number; left: number } | null>(null)
const splitDialog = ref<{ defaultCols: number; defaultRows: number; maxCols: number } | null>(null)
const deleteCellDialog = ref(false)
const tabsOpen = ref(false)
type PicOverlay = {
  pos: number
  left: number
  top: number
  width: number
  height: number
  rot: number
  floating: boolean
  hud: string
}
const picOverlay = ref<PicOverlay | null>(null)
const behindPics = ref<{ pos: number; label: string }[]>([])
let picAction: {
  mode: string
  pos: number
  img: string
  startX: number
  startY: number
  origLeft: number
  origTop: number
  origW: number
  origH: number
  origPx: number
  origPy: number
  origRot: number
  locked: boolean
  ratio: number
  nextW: number
  nextH: number
  nextPx: number
  nextPy: number
  nextRot: number
  changed: boolean
} | null = null
const picDragging = ref(false)
type RevBubble = {
  entry: Entry
  top: number
  stale: boolean
  removed: string
  inserted: string
  canAccept: boolean
  isSelf: boolean
  timeLabel: string
}
const revBubbles = ref<RevBubble[]>([])
let pendingAdvanceRev = 0
const pendingBodyRevs = computed<Entry[]>(() => {
  if (actor.value.role === 'view') return []
  return Object.values(state.value.suggestions || {})
    .filter((e) => e.status === 'pending' && e.target === 'body')
    .sort((a, b) => a.seq - b.seq)
})
const visibleBodyRevs = computed<Entry[]>(() =>
  pendingBodyRevs.value.filter((e) => {
    if (word.hiddenReviewers.includes(e.name)) return false
    const ch = revChange(e)
    const hasTextDiff = Boolean(ch.removed || ch.inserted)
    const isFmtOnly = !hasTextDiff && Boolean(e.formatting)
    if (isFmtOnly && !word.showFmt) return false
    if (!isFmtOnly && !word.showInsDel) return false
    return true
  }),
)
function revChange(e: Entry) {
  if (e.change) return e.change
  const before = [...(e.before ?? '')]
  const after = [...(e.after ?? '')]
  let left = 0
  while (left < before.length && left < after.length && before[left] === after[left]) left++
  let end = before.length
  let stop = after.length
  while (end > left && stop > left && before[end - 1] === after[stop - 1]) {
    end--
    stop--
  }
  return {
    start: left,
    removed: before.slice(left, end).join(''),
    inserted: after.slice(left, stop).join(''),
  }
}
function revAnchorPos(s: EditorState, e: Entry) {
  const map = offsets(s.doc)
  const bodyStr = get('body')
  const cps = [...bodyStr]
  const ch = revChange(e)
  const u1 = cps.slice(0, Math.min(ch.start, cps.length)).join('').length
  const u2 = cps.slice(0, Math.min(ch.start + [...ch.removed].length, cps.length)).join('').length
  return { p1: map.pos(u1), p2: map.pos(u2), ch }
}
function refreshRevBubbles() {
  if (
    !view ||
    view.isDestroyed ||
    actor.value.role === 'view' ||
    word.workspaceWidth < 1020 ||
    word.balloonMode === 'inline' ||
    !visibleBodyRevs.value.length
  ) {
    revBubbles.value = []
    return
  }
  const paperEl = root.value?.querySelector('.paper') as HTMLElement | null
  if (!paperEl) return
  const pr = paperEl.getBoundingClientRect()
  const z = props.factor || 1
  const bodyRev = state.value.rev.body || 0
  const bubbleSource =
    word.balloonMode === 'fmtOnly'
      ? visibleBodyRevs.value.filter((e) => {
          const ch = revChange(e)
          return !ch.removed && !ch.inserted && Boolean(e.formatting)
        })
      : visibleBodyRevs.value
  const raw = bubbleSource.map((e) => {
    const stale = e.base !== bodyRev
    const { p1, ch } = revAnchorPos(view.state, e)
    let desiredTop = 24
    try {
      const c = view.coordsAtPos(Math.min(p1, view.state.doc.content.size))
      desiredTop = Math.max(8, Math.round((c.top - pr.top) / z))
    } catch {}
    const isSelf = e.actor === actor.value.id
    return {
      entry: e,
      top: desiredTop,
      stale,
      removed: ch.removed,
      inserted: ch.inserted,
      canAccept: !readonly.value && !stale && !isSelf,
      isSelf,
      timeLabel: new Date(e.stamp * 1000).toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' }),
    }
  })
  raw.sort((a, b) => a.top - b.top || a.entry.seq - b.entry.seq)
  let nextMinTop = 8
  for (const item of raw) {
    item.top = Math.max(item.top, nextMinTop)
    const estH = 76 + (item.removed || item.inserted ? 26 : 0) + (item.stale ? 18 : 0)
    nextMinTop = item.top + estH
  }
  revBubbles.value = raw
}
function focusRevision(seq: number, openPanelOnNarrow = false) {
  const e = pendingBodyRevs.value.find((item) => item.seq === seq)
  if (!e || !view || view.isDestroyed) return
  word.activeRevision = e.seq
  const { p1, p2 } = revAnchorPos(view.state, e)
  try {
    view.dispatch(
      view.state.tr
        .setSelection(TextSelection.create(view.state.doc, p1, Math.max(p1, p2)))
        .scrollIntoView(),
    )
  } catch {}
  if (openPanelOnNarrow && word.workspaceWidth < 1020) panel.value = '修订'
  decorate()
}
function navigateRevision(dir: 1 | -1) {
  const list = visibleBodyRevs.value
  if (!list.length) {
    error.value = '当前没有可见的待处理修订'
    return
  }
  const idx = list.findIndex((e) => e.seq === word.activeRevision)
  const target =
    list[idx < 0 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length]
  focusRevision(target.seq, true)
}
function batchDecideRevisions(kind: 'accept' | 'reject', scope: 'shown' | 'all', stopTracking = false) {
  if (readonly.value || pending.value) return
  const source = scope === 'shown' ? visibleBodyRevs.value : pendingBodyRevs.value
  const bodyRev = state.value.rev.body || 0
  const candidates = source.filter((e) =>
    kind === 'accept' ? e.actor !== actor.value.id && e.base === bodyRev : true,
  )
  if (!candidates.length) {
    if (stopTracking && !state.value.trackLocked) {
      mode.value = '编辑'
      word.trackScope = 'off'
      return
    }
    error.value = kind === 'accept' ? '当前范围内没有可采纳的修订' : '当前范围内没有可拒绝的修订'
    return
  }
  if (kind === 'accept' && candidates.length > 1) {
    // Reject ambiguous batch accept on the same target to prevent overwriting teammates.
    const uniqueTargets = new Set(candidates.map((c) => c.target))
    if (uniqueTargets.size !== candidates.length) {
      // Accept only the first non-conflicting suggestion; leave remaining for explicit review.
      send('accept', { ref: candidates[0].seq })
      if (stopTracking && !state.value.trackLocked) {
        mode.value = '编辑'
        word.trackScope = 'off'
      }
      return
    }
  }
  for (const item of candidates) send(kind, { ref: item.seq })
  if (stopTracking) {
    if (state.value.trackLocked) {
      error.value = '已处理修订，但文档已锁定跟踪修订，无法关闭跟踪'
    } else {
      mode.value = '编辑'
      word.trackScope = 'off'
    }
  }
}
function decideRevision(e: Entry, kind: 'accept' | 'reject', advance = false) {
  if (readonly.value || pending.value) return
  if (kind === 'accept' && e.actor === actor.value.id) {
    error.value = '不能自行采纳本人提出的建议'
    return
  }
  if (kind === 'accept' && e.base !== (state.value.rev.body || 0)) {
    error.value = '原文已变化，请先核对或拒绝过期建议'
    return
  }
  word.activeRevision = e.seq
  if (advance) pendingAdvanceRev = e.seq
  send(kind, { ref: e.seq })
}
type TableSel = { start: number; end: number; r1: number; c1: number; r2: number; c2: number }
const tableSel = ref<TableSel | null>(null)
let tableDrag: { start: number; end: number; anchorR: number; anchorC: number; moved: boolean } | null = null
const rulerDrag = ref<{ side: 'left' | 'right'; startX: number; orig: number; current: number } | null>(null)
function startRulerDrag(e: PointerEvent, side: 'left' | 'right') {
  if (readonly.value) return
  e.preventDefault()
  const orig = side === 'left' ? word.layout.left : word.layout.right
  rulerDrag.value = { side, startX: e.clientX, orig, current: orig }
}
function moveRulerDrag(e: PointerEvent) {
  if (!rulerDrag.value) return
  const d = rulerDrag.value
  const delta = Math.round((e.clientX - d.startX) / Math.max(0.2, props.factor))
  const other = d.side === 'left' ? word.layout.right : word.layout.left
  const maxVal = Math.min(260, Math.max(40, word.layout.w - other - 200))
  const raw = d.side === 'left' ? d.orig + delta : d.orig - delta
  rulerDrag.value = { ...d, current: Math.max(24, Math.min(maxVal, raw)) }
}
function endRulerDrag() {
  if (!rulerDrag.value) return
  const d = rulerDrag.value
  rulerDrag.value = null
  if (d.current === d.orig) return
  const p = word.layout
  const nextL = d.side === 'left' ? d.current : p.left
  const nextR = d.side === 'right' ? d.current : p.right
  run('pageMargins', `${p.top},${p.bottom},${nextL},${nextR}`)
}
const symbolGroups = [
  {
    name: '数学与逻辑',
    items: ['±', '×', '÷', '≠', '≈', '≤', '≥', '∞', '√', '∑', '∏', '∫', '°', '‰', '∠', '⊥'],
  },
  {
    name: '货币与符号',
    items: ['¥', '$', '€', '£', '©', '®', '™', '§', '№', '℃', '℉', '★', '☆', '✓', '✗', '●'],
  },
  {
    name: '箭头与标点',
    items: ['→', '←', '↑', '↓', '↔', '⇒', '⇔', '—', '…', '·', '《', '》', '「', '」', '【', '】'],
  },
  { name: '希腊字母', items: ['α', 'β', 'γ', 'δ', 'ε', 'θ', 'λ', 'μ', 'π', 'σ', 'φ', 'ω', 'Δ', 'Σ', 'Ω'] },
  {
    name: '表情符号',
    items: ['😀', '👍', '👏', '🎉', '✅', '❌', '⚠️', '📌', '💡', '🔥', '📅', '📊', '📝', '⭐', '❤️', '🚀'],
  },
]
let view: EditorView,
  frame = 0
let gaps: Decoration[] = []
const page = computed(() => word.layout)
const rich = computed(() => drafts.body?.rich || state.value.values._word || '')
const model = () =>
  rich.value ? (JSON.parse(rich.value) as WordModel) : legacy(get('body'), state.value.values)
const pageStyle = computed(() => ({
  width: page.value.w + 'px',
  zoom: props.factor,
  '--w': page.value.w + 'px',
  '--h': page.value.h + 'px',
  '--left': (rulerDrag.value?.side === 'left' ? rulerDrag.value.current : page.value.left) + 'px',
  '--right': (rulerDrag.value?.side === 'right' ? rulerDrag.value.current : page.value.right) + 'px',
  '--top': page.value.top + 'px',
  '--bottom': page.value.bottom + 'px',
  '--col-gap': (page.value.colGap || '28') + 'px',
  '--pages': word.pages,
}))
const pageSections = ref<number[]>([0])
function pageHeader(n: number) {
  const p = page.value
  const secIdx = pageSections.value[n - 1] ?? 0
  if (secIdx === 0) {
    if (n === 1 && p.diffFirst === '1') return p.headerFirst || ''
    if (n % 2 === 0 && p.diffOddEven === '1') return p.headerEven || ''
    return p.header || ''
  }
  return resolvedSection(p, secIdx).header
}
function pageFooter(n: number) {
  const p = page.value
  const secIdx = pageSections.value[n - 1] ?? 0
  if (secIdx === 0) {
    if (n === 1 && p.diffFirst === '1') return p.footerFirst || ''
    if (n % 2 === 0 && p.diffOddEven === '1') return p.footerEven || ''
    return p.footer || ''
  }
  return resolvedSection(p, secIdx).footer
}
function showPageNum(n: number, edge: 'top' | 'bottom') {
  const p = page.value
  const secIdx = pageSections.value[n - 1] ?? 0
  const pn = secIdx === 0 ? p.pageNum : resolvedSection(p, secIdx).pageNum
  if (!pn?.startsWith(edge)) return false
  if (n === 1 && p.diffFirst === '1') return false
  return true
}
const preview = ref<{
  model: WordModel
  warnings: string[]
  base: number
  epoch: number
  hash: string
  revisions?: number
  comments?: number
}>()
let filename = ''

function compileSearchRegex(query: string, caseSensitive: boolean, wholeWord: boolean, useRegex: boolean): RegExp | null {
  if (!query) return null
  const flags = caseSensitive ? 'g' : 'gi'
  let pattern = query
  if (!useRegex) {
    // Support Word special search tokens: ^p (paragraph break), ^t (tab), ^# (digit), ^$ (letter)
    let out = ''
    for (let i = 0; i < query.length; i++) {
      if (query[i] === '^' && i + 1 < query.length) {
        const next = query[i + 1]
        if (next === 'p') { out += '\\n'; i++; continue }
        if (next === 't') { out += '\\t'; i++; continue }
        if (next === '#') { out += '\\d'; i++; continue }
        if (next === '$') { out += '[A-Za-z]'; i++; continue }
        if (next === '^') { out += '\\^'; i++; continue }
      }
      out += query[i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }
    pattern = out
  }
  if (wholeWord) pattern = `(?<![A-Za-z0-9_])(?:${pattern})(?![A-Za-z0-9_])`
  try {
    return new RegExp(pattern, flags)
  } catch {
    return null
  }
}
function findMatchRanges(
  text: string,
  query: string,
  caseSensitive: boolean,
  wholeWord: boolean,
  useRegex = false,
  bounds?: [number, number],
) {
  const re = compileSearchRegex(query, caseSensitive, wholeWord, useRegex)
  if (!re) return []
  const out: [number, number][] = []
  let m: RegExpExecArray | null
  let guard = 0
  while ((m = re.exec(text)) && guard < 2000) {
    guard++
    if (!m[0].length) {
      re.lastIndex++
      continue
    }
    const start = m.index
    const end = start + m[0].length
    if (!bounds || (start >= bounds[0] && end <= bounds[1])) {
      out.push([start, end])
    }
  }
  return out
}
function cursorDecorations(s: EditorState) {
  const out: Decoration[] = []
  const customMap = new Map(parseCustomStyles(word.layout).map((c) => [c.id, c]))
  const autoNums = computeHeadingNumbers(s.doc, word.layout)
  s.doc.forEach((node, pos) => {
    const k = String(node.attrs.style || '')
    if (headingKeys.includes(k as HKey)) {
      const [font, size, color, bold, align, before, after, , indent, italic, spacing] = definition(
        word.layout,
        k as HKey,
      )
      const a = node.attrs
      const css = [
        `font-family:"${font}"`,
        `font-size:${size}pt`,
        `color:${color}`,
        `font-weight:${bold === '1' ? 700 : 400}`,
        !a.line && 'line-height:' + spacing,
        'font-style:' + (italic === '1' ? 'italic' : 'normal'),
        !a.align && 'text-align:' + align,
        !a.before && 'padding-top:' + before + 'pt',
        !a.after && 'padding-bottom:' + after + 'pt',
        !a.indent && 'padding-left:' + indent + 'pt',
      ]
      out.push(Decoration.node(pos, pos + node.nodeSize, { style: css.filter(Boolean).join(';') }))
      const numPrefix = autoNums.get(pos)
      if (numPrefix) {
        out.push(
          Decoration.widget(
            pos + 1,
            () => {
              const sp = document.createElement('span')
              sp.className = 'heading-auto-num'
              sp.textContent = numPrefix
              return sp
            },
            { side: -1, ignoreSelection: true, key: 'hnum-' + pos + '-' + numPrefix },
          ),
        )
      }
      return
    }
    const cs = customMap.get(k)
    if (cs) {
      const a = node.attrs
      const css = [
        cs.font && `font-family:"${cs.font}"`,
        cs.size && `font-size:${cs.size}pt`,
        cs.color && `color:${cs.color}`,
        cs.bold && `font-weight:${cs.bold === '1' ? 700 : 400}`,
        cs.italic && `font-style:${cs.italic === '1' ? 'italic' : 'normal'}`,
        !a.align && cs.align && 'text-align:' + cs.align,
        !a.before && cs.before && 'padding-top:' + cs.before + 'pt',
        !a.after && cs.after && 'padding-bottom:' + cs.after + 'pt',
        !a.indent && cs.indent && 'padding-left:' + cs.indent + 'pt',
        !a.line && cs.line && 'line-height:' + cs.line,
      ]
      out.push(Decoration.node(pos, pos + node.nodeSize, { style: css.filter(Boolean).join(';') }))
    }
  })
  const map = offsets(s.doc)
  // Table vertical merge interior borders and ephemeral drag-selected rectangle.
  let docIdx = 0
  while (docIdx < s.doc.childCount) {
    if (s.doc.child(docIdx).type.name !== 'row') {
      docIdx++
      continue
    }
    const cols = gridWidth(s.doc.child(docIdx))
    let tEnd = docIdx
    while (
      tEnd + 1 < s.doc.childCount &&
      s.doc.child(tEnd + 1).type.name === 'row' &&
      gridWidth(s.doc.child(tEnd + 1)) === cols
    )
      tEnd++
    const tg = buildTableGrid(s.doc, docIdx, tEnd)
    for (const c of tg.cells) {
      if (c.vmerge === 'continue') {
        const origin = tg.grid[c.originRowIdx]?.[c.colStart]
        const isLast = !origin || c.rowIdx === origin.rowIdx + origin.spanRows - 1
        out.push(
          Decoration.node(c.cellPos, c.cellPos + c.cellNode.nodeSize, {
            class: isLast ? 'vmerge-end' : 'vmerge-mid',
          }),
        )
      }
      const sel = tableSel.value
      if (
        sel &&
        sel.start === docIdx &&
        sel.end === tEnd &&
        (sel.r2 > sel.r1 || sel.c2 > sel.c1) &&
        c.rowIdx >= sel.r1 &&
        c.rowIdx <= sel.r2 &&
        c.colStart >= sel.c1 &&
        c.colStart + c.spanCols - 1 <= sel.c2
      ) {
        out.push(
          Decoration.node(c.cellPos, c.cellPos + c.cellNode.nodeSize, {
            class: 'cell-selected',
          }),
        )
      }
    }
    docIdx = tEnd + 1
  }
  // Live ephemeral search match decorations.
  if (word.search.query) {
    const txt = plain(toModel(s.doc, word.layout))
    const bounds: [number, number] | undefined =
      word.search.inSelection && !s.selection.empty
        ? [map.index(s.selection.from), map.index(s.selection.to)]
        : undefined
    const ranges = findMatchRanges(
      txt,
      word.search.query,
      word.search.caseSensitive,
      word.search.wholeWord,
      word.search.useRegex,
      bounds,
    )
    word.search.total = ranges.length
    ranges.forEach(([a, b], idx) => {
      const p1 = map.pos(a),
        p2 = map.pos(b)
      if (p2 > p1)
        out.push(
          Decoration.inline(p1, p2, {
            class: idx === word.search.activeIndex ? 'search-hit-active' : 'search-hit',
          }),
        )
    })
  } else word.search.total = 0
  // Subtle ephemeral comment anchor highlights from active discussion threads.
  const threads = state.value.threads || {}
  if (!drafts.body) {
    const bodyStr = get('body')
    const cpToUtf16 = (n: number) => [...bodyStr].slice(0, n).join('').length
    for (const t of Object.values(threads)) {
      if (!t.anchor || t.anchor.lost) continue
      const isActive = word.activeComment === t.seq
      if (t.resolved && !isActive) continue
      const p1 = map.pos(cpToUtf16(t.anchor.start)),
        p2 = map.pos(cpToUtf16(t.anchor.end))
      if (p2 > p1)
        out.push(
          Decoration.inline(p1, p2, {
            class: isActive ? 'comment-anchor comment-anchor-active' : 'comment-anchor',
            'data-comment-seq': String(t.seq),
          }),
        )
    }
  }
  // Ephemeral inline revision decorations (never written to doc, word count, export, or history).
  if (!drafts.body && actor.value.role !== 'view' && visibleBodyRevs.value.length) {
    const bodyRev = state.value.rev.body || 0
    for (const e of visibleBodyRevs.value) {
      const stale = e.base !== bodyRev
      const { p1, p2, ch } = revAnchorPos(s, e)
      const isActive = word.activeRevision === e.seq
      const safeP1 = Math.max(0, Math.min(p1, s.doc.content.size))
      const safeP2 = Math.max(safeP1, Math.min(p2, s.doc.content.size))
      const $p = s.doc.resolve(safeP1)
      if ($p.depth >= 1) {
        out.push(
          Decoration.node($p.before(1), $p.after(1), {
            class: 'rev-bar' + (isActive ? ' rev-bar-active' : ''),
            'data-rev-seq': String(e.seq),
          }),
        )
      }
      if (word.markup === 'full' && !stale) {
        if (ch.removed && safeP2 > safeP1) {
          out.push(
            Decoration.inline(safeP1, safeP2, {
              class: 'rev-del' + (isActive ? ' rev-active' : ''),
              'data-rev-seq': String(e.seq),
            }),
          )
        }
        if (ch.inserted) {
          out.push(
            Decoration.widget(
              safeP2,
              () => {
                const span = document.createElement('span')
                span.className = 'rev-ins' + (isActive ? ' rev-active' : '')
                span.dataset.revSeq = String(e.seq)
                span.title = `${e.name} 插入`
                span.textContent = ch.inserted
                return span
              },
              { key: 'rev-ins-' + e.seq + '-' + (isActive ? '1' : '0'), side: 1, ignoreSelection: true },
            ),
          )
        } else if (!ch.removed && e.formatting && $p.depth >= 1) {
          out.push(Decoration.node($p.before(1), $p.after(1), { class: 'rev-fmt' }))
        }
      }
    }
  }
  if (!drafts.body) {
    members.value.forEach((m, i) => {
      if (m.id === actor.value.id || !m.cursor || m.cursor[2] !== (state.value.rev.body || 0)) return
      const a = map.pos(m.cursor[0]),
        b = map.pos(m.cursor[1])
      if (a !== b) out.push(Decoration.inline(a, b, { class: 'remote-text' }))
      out.push(
        Decoration.widget(
          b,
          () => {
            const node = document.createElement('span')
            node.className = 'cursor-layer'
            node.style.setProperty('--peer', ['#9544b4', '#148076', '#c04c43'][i % 3])
            const label = document.createElement('b')
            label.dataset.name = m.name
            node.append(label)
            return node
          },
          { key: m.id + '-' + m.name, side: -1, ignoreSelection: true },
        ),
      )
    })
  }
  return DecorationSet.create(s.doc, [...gaps, ...out])
}
function decorate() {
  if (view && !view.isDestroyed) view.setProps({ decorations: cursorDecorations })
}
const paperSession=shallowRef<{kind:string;initial:string[];pos:number;targets:Target[];base:typeof view.state.doc;style?:string}>()
const paperStale=ref(false)
const paperNotes=ref<PageNote[]>([])
function openPaper(kind:string,pos=-1,key=''){
 const s=view.state
 const initial:string[]=kind==='style'?[key||'h1']:pos<0?[]:JSON.parse(s.doc.nodeAt(pos)!.attrs.paper)
 paperStale.value=false
 paperSession.value={kind,initial,pos,targets:indexPaper(s.doc,word.layout).targets,base:s.doc,style:JSON.stringify(word.layout)}
}
function gotoPaper(pos:number){
 if(pos<0||pos>view.state.doc.content.size)return
 view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(pos))).scrollIntoView())
 view.focus()
}
function closePaper(){
 paperSession.value=undefined
 nextTick(()=>view.focus())
}
function evaluateFieldExpr(expr: string): string {
  if (expr === 'DATE')
    return new Date().toLocaleDateString('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' })
  if (expr === 'NUMPAGES') return String(word.pages)
  if (expr === 'NUMWORDS') return String(word.stats.chars)
  if (expr === 'TITLE' || expr === 'FILENAME') return get('name') || 'Untitled'
  if (expr === 'AUTHOR') return actor.value.name || '作者'
  return expr
}
function updateAllFields() {
  if (!view || view.isDestroyed) return
  if (!readonly.value) {
    const s = view.state
    const tr = s.tr
    s.doc.descendants((n, pos) => {
      if (n.type.name !== 'paper') return
      const data: string[] = JSON.parse(n.attrs.paper)
      if (data[0] === 'field' && data[4] !== '1') {
        const fresh = evaluateFieldExpr(data[2])
        if (data[3] !== fresh) {
          tr.setNodeMarkup(pos, undefined, {
            paper: JSON.stringify(['field', data[1], data[2], fresh, data[4] || '0']),
          })
        }
      }
    })
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
  }
  refreshOutline()
  layout()
}
function paintCitations() {
  if (!view || view.isDestroyed) return
  const numeric = word.layout.citeStyle === 'numeric'
  const order = new Map<string, number>()
  view.state.doc.descendants((n, pos) => {
    if (n.type.name !== 'cite') return
    const el = view.nodeDOM(pos) as HTMLElement | null
    if (!el) return
    const raw = String(n.attrs.cite)
    if (numeric) {
      if (!order.has(raw)) order.set(raw, order.size + 1)
      el.textContent = `[${order.get(raw)}]`
    } else {
      const [author, , year] = JSON.parse(raw)
      el.textContent = `（${author}，${year}）`
    }
  })
}
function paperAction(action:string,pos=-1){
 const s=view.state
 if(action==='tocUpdate'){updateAllFields();return}
 if(action==='note'||action==='endnote'||action==='bookmark'||action==='field'){openPaper(action,pos);return}
 if(readonly.value)return
 if(action==='fieldLock'||action==='fieldUnlock'){
  const n=s.doc.nodeAt(pos)
  if(n?.type.name==='paper'){
   const d=JSON.parse(n.attrs.paper)
   if(d[0]==='field'){
    d[4]=action==='fieldLock'?'1':'0'
    view.dispatch(s.tr.setNodeMarkup(pos,undefined,{paper:JSON.stringify(d)}).setMeta('immediate',true))
   }
  }
  return
 }
 if(action==='fieldUnlink'){
  const n=s.doc.nodeAt(pos)
  if(n?.type.name==='paper'){
   const d=JSON.parse(n.attrs.paper)
   const domEl=view.nodeDOM(pos) as HTMLElement|null
   const txt=d[0]==='field'?(d[3]||d[2]):(domEl?.textContent||'')
   if(txt)view.dispatch(s.tr.replaceWith(pos,pos+1,schema.text(txt)).setMeta('immediate',true))
  }
  return
 }
 if(action==='tocDelete'){
  const $at=s.doc.resolve(pos)
  const tr=$at.depth===1&&$at.parent.content.size===1?s.tr.delete($at.before(),$at.after()):s.tr.delete(pos,pos+1)
  view.dispatch(tr.setMeta('immediate',true))
  return
 }
 openPaper(action==='tocSettings'?'toc':action==='tofSettings'?'tof':action,pos)
}
function commitPaper(values:string[],remove=false){
 const session=paperSession.value
 if(!session||readonly.value||paperStale.value)return
 const s=view.state
 if(session.base!==s.doc||session.style!==JSON.stringify(word.layout)){paperStale.value=true;return}
 const {kind,pos}=session
 const tr=s.tr
 const atom=(data:string[])=>schema.nodes.paper.create({paper:JSON.stringify(data)})
 if(kind==='style'){
  if(values[0]==='saveCustomStyle'){
   const cs=JSON.parse(values[1]) as CustomStyle
   const list=parseCustomStyles(word.layout)
   const idx=list.findIndex(x=>x.id===cs.id)
   if(idx>=0)list[idx]=cs
   else list.push(cs)
   word.layout.customStyles=JSON.stringify(list)
   decorate();refreshOutline();saveLocal(true);layout()
   closePaper();return
  }
  if(values[0]==='deleteCustomStyle'){
   const delId=values[1]
   const list=parseCustomStyles(word.layout).filter(x=>x.id!==delId)
   if(list.length)word.layout.customStyles=JSON.stringify(list)
   else delete word.layout.customStyles
   s.doc.descendants((n,p)=>{
    if(n.isTextblock&&n.attrs.style===delId)tr.setNodeMarkup(p,undefined,{...n.attrs,style:''})
   })
   if(tr.docChanged)view.dispatch(tr.setMeta('immediate',true))
   else saveLocal(true)
   decorate();refreshOutline();layout()
   closePaper();return
  }
  const key=values[0] as HKey
  word.layout[key]=JSON.stringify(values.slice(1))
  decorate();refreshOutline();saveLocal(true);layout()
  closePaper();return
 }
 if(kind==='noteOptions'){
  if(values[0]==='convertAllNotes'){
   const mode=values[1]
   s.doc.descendants((n,p)=>{
    if(n.type.name!=='paper')return
    const d=JSON.parse(n.attrs.paper)
    if(mode==='fnToEn'&&d[0]==='note')tr.setNodeMarkup(p,undefined,{paper:JSON.stringify(['endnote',d[1],d[2]])})
    else if(mode==='enToFn'&&d[0]==='endnote')tr.setNodeMarkup(p,undefined,{paper:JSON.stringify(['note',d[1],d[2]])})
    else if(mode==='swap'&&(d[0]==='note'||d[0]==='endnote'))
     tr.setNodeMarkup(p,undefined,{paper:JSON.stringify([d[0]==='note'?'endnote':'note',d[1],d[2]])})
   })
   if(tr.docChanged)view.dispatch(tr.setMeta('immediate',true))
   closePaper();return
  }
  const [,fnF,fnS,enF,enS]=values
  if(fnF&&fnF!=='decimal')word.layout.fnFmt=fnF; else delete word.layout.fnFmt
  if(fnS&&fnS!=='1')word.layout.fnStart=fnS; else delete word.layout.fnStart
  if(enF&&enF!=='lowerRoman')word.layout.enFmt=enF; else delete word.layout.enFmt
  if(enS&&enS!=='1')word.layout.enStart=enS; else delete word.layout.enStart
  saveLocal(true);layout()
  closePaper();return
 }
 if((kind==='note'||kind==='endnote')&&values[0]==='convertSingleNote'&&pos>=0){
  const n=s.doc.nodeAt(pos)
  if(n?.type.name==='paper'){
   const d=JSON.parse(n.attrs.paper)
   const nextKind=d[0]==='note'?'endnote':'note'
   tr.setNodeMarkup(pos,undefined,{paper:JSON.stringify([nextKind,d[1],d[2]])})
   view.dispatch(tr.setMeta('immediate',true))
  }
  closePaper();return
 }
 if(kind==='field'){
  if(values[0]==='unlinkField'&&pos>=0){
   paperAction('fieldUnlink',pos)
   closePaper();return
  }
  const expr=values[1]
  const locked=values[2]==='1'?'1':'0'
  const cached=pos>=0&&locked==='1'&&session.initial[2]===expr&&session.initial[3]?session.initial[3]:evaluateFieldExpr(expr)
  const payload=['field',session.initial[1]||identity(),expr,cached,locked]
  if(pos>=0)tr.setNodeMarkup(pos,undefined,{paper:JSON.stringify(payload)})
  else tr.insert(s.selection.to,atom(payload))
  view.dispatch(tr.setMeta('immediate',true).scrollIntoView())
  closePaper();return
 }
 if(kind==='bookmark'){
  if(values[0]==='bookmarkDelete'){
   const bpos=Number(values[1])
   if(bpos>=0&&bpos<s.doc.content.size&&s.doc.nodeAt(bpos)?.type.name==='paper'){
    tr.delete(bpos,bpos+1)
    view.dispatch(tr.setMeta('immediate',true))
   }
   closePaper();return
  }
  const name=values[1]
  if(!name)return
  tr.insert(s.selection.from,atom(['bookmark',identity(),name]))
  view.dispatch(tr.setMeta('immediate',true).scrollIntoView())
  closePaper();return
 }
 if(remove){
  if(pos<0)return
  if(kind==='toc'||kind==='tof'){paperAction('tocDelete',pos);closePaper();return}
  tr.delete(pos,pos+1)
 }else if(kind==='caption'){
  const [label,title,above]=values
  const $at=s.selection.$from
  let i=$at.index(0)
  const row=(idx:number)=>s.doc.maybeChild(idx)?.type.name==='row'
  let at=$at.before(1)
  if(row(i)){
   if(above==='1')while(i>0&&row(i-1)){i--;at-=s.doc.child(i).nodeSize}
   else while(row(i)){at+=s.doc.child(i).nodeSize;i++}
  }else if(above!=='1')at=$at.after(1)
  const content=[atom(['caption',identity(),label])]
  if(title)content.push(schema.text(' '+title))
  tr.insert(at,schema.nodes.paragraph.create({align:'center',keepNext:above},content))
 }else{
  if(kind==='note'||kind==='endnote')values=[kind,session.initial[1]||identity(),values[0]]
  if(kind==='ref'){
   const target=session.targets.find(t=>t.pos===Number(values[1]))
   if(!target)return
   if(!target.id){
    const node=s.doc.nodeAt(target.pos)!
    target.id=identity()
    tr.setNodeMarkup(target.pos,undefined,{...node.attrs,anchor:target.id})
   }
   values[1]=target.id
  }
  if(pos>=0)tr.setNodeMarkup(pos,undefined,{paper:JSON.stringify(values)})
  else if(kind==='toc'||kind==='tof')tr.insert(s.selection.$from.before(1),schema.nodes.paragraph.create(null,atom(values)))
  else tr.insert(s.selection.to,atom(values))
 }
 view.dispatch(tr.setMeta('immediate',true).scrollIntoView())
 closePaper()
}
function handlePaperClick(e:MouseEvent){
 const target=e.target as HTMLElement
 const el=target.closest<HTMLElement>('.paper-field')
 if(!el||!view.dom.contains(el))return
 e.preventDefault()
 const pos=Number(el.dataset.pos)
 const action=target.closest<HTMLElement>('[data-action]')?.dataset.action
 const jump=target.closest<HTMLElement>('[data-jump]')?.dataset.jump
 if(action)paperAction(action,pos)
 else if(jump!==undefined&&!e.altKey)gotoPaper(Number(jump))
 else if(el.classList.contains('paper-note'))paperAction('note',pos)
 else if(el.classList.contains('paper-endnote'))paperAction('endnote',pos)
 else if(el.classList.contains('paper-bookmark'))paperAction('bookmark',pos)
 else if(el.classList.contains('paper-field')&&el.classList.contains('paper-field')) {
  if(el.classList.contains('paper-ref'))paperAction('ref',pos)
  else if(el.dataset.pos!==undefined){
   const n=view.state.doc.nodeAt(pos)
   if(n?.type.name==='paper'&&JSON.parse(n.attrs.paper)[0]==='field')paperAction('field',pos)
  }
 }
}
function reserveNotes(notes:PageNote[]){
 const heights:number[]=[]
 if(!notes.length)return heights
 const probe=document.createElement('div')
 probe.className='paper-note-box'
 Object.assign(probe.style,{position:'absolute',visibility:'hidden',width:(word.layout.w-word.layout.left-word.layout.right)+'px',left:'0',right:'auto',bottom:'0'})
 root.value!.append(probe)
 for(const note of notes){
  probe.textContent=note.num+'　'+note.text
  heights[note.page]=(heights[note.page]||12)+probe.offsetHeight
 }
 probe.remove()
 return heights
}
function layout() {
  cancelAnimationFrame(frame)
  frame = requestAnimationFrame(() => {
    if (!view || view.isDestroyed || view.composing) return
    const top = root.value!.scrollTop
    const index=indexPaper(view.state.doc,word.layout)
    const provisional=paintPaper(view,word.layout,word.pages,false,index,word.showFieldCodes,word.fieldShading)
    let reserves=reserveNotes(paperNotes.value.length?paperNotes.value:provisional)
    for(let pass=0;pass<5;pass++){
      const flow=paginate(view,word.layout,reserves)
      gaps=flow.deco
      word.pages=flow.pages
      pageSections.value=flow.pageSections
      decorate()
      const notes=paintPaper(view,word.layout,word.pages,true,index,word.showFieldCodes,word.fieldShading)
      paperNotes.value=notes
      const next=reserveNotes(notes)
      if(JSON.stringify(reserves)===JSON.stringify(next))break
      reserves=next
    }
    paintCitations()
    root.value!.scrollTop = top
    pageNumber()
    positionLink()
    refreshPicOverlay()
    refreshRevBubbles()
  })
}
function onPicEsc(e: KeyboardEvent) {
  if (e.key === 'Escape' && word.activeLink) dismissLink()
  if (e.key === 'Escape' && picAction) {
    e.preventDefault()
    cancelPicAction()
  }
}
function refreshPicOverlay() {
  if (!view || view.isDestroyed || picAction) return
  const s = view.state
  const list: { pos: number; label: string }[] = []
  let idx = 1
  s.doc.descendants((node, pos) => {
    if (node.type.name === 'picture' && node.attrs.wrap === 'behind') {
      list.push({ pos, label: node.attrs.alt ? `底层 · ${node.attrs.alt.slice(0, 10)}` : `底层图片 #${idx}` })
      idx++
    }
  })
  behindPics.value = list
  const sel = s.selection
  if (!(sel instanceof NodeSelection) || sel.node.type.name !== 'picture') {
    picOverlay.value = null
    return
  }
  const imgEl = view.nodeDOM(sel.from) as HTMLImageElement | null
  const paperEl = root.value?.querySelector('.paper') as HTMLElement | null
  if (!imgEl || !paperEl) {
    picOverlay.value = null
    return
  }
  const z = props.factor || 1
  const pr = paperEl.getBoundingClientRect()
  const ir = imgEl.getBoundingClientRect()
  const w = imgEl.offsetWidth || Number(sel.node.attrs.width || 300)
  const h = imgEl.offsetHeight || Number(sel.node.attrs.height || 180)
  const cx = (ir.left + ir.width / 2 - pr.left) / z
  const cy = (ir.top + ir.height / 2 - pr.top) / z
  const wrap = String(sel.node.attrs.wrap || '')
  picOverlay.value = {
    pos: sel.from,
    left: Math.round(cx - w / 2),
    top: Math.round(cy - h / 2),
    width: Math.round(w),
    height: Math.round(h),
    rot: Number(sel.node.attrs.rot || 0),
    floating: ['left', 'right', 'behind', 'front'].includes(wrap),
    hud: '',
  }
}
function selectPictureAt(pos: number) {
  if (!view || view.isDestroyed) return
  try {
    view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)).scrollIntoView())
    view.focus()
  } catch {}
}
function startPicAction(e: PointerEvent, mode: string) {
  if (readonly.value || !view || view.isDestroyed || !picOverlay.value) return
  const sel = view.state.selection
  if (!(sel instanceof NodeSelection) || sel.node.type.name !== 'picture') return
  e.preventDefault()
  e.stopPropagation()
  const a = sel.node.attrs
  const ov = picOverlay.value
  picAction = {
    mode,
    pos: sel.from,
    img: String(a.img || ''),
    startX: e.clientX,
    startY: e.clientY,
    origLeft: ov.left,
    origTop: ov.top,
    origW: ov.width,
    origH: ov.height,
    origPx: Number(a.px || 0),
    origPy: Number(a.py || 0),
    origRot: Number(a.rot || 0),
    locked: a.lock !== '0',
    ratio: ov.width / Math.max(1, ov.height),
    nextW: ov.width,
    nextH: ov.height,
    nextPx: Number(a.px || 0),
    nextPy: Number(a.py || 0),
    nextRot: Number(a.rot || 0),
    changed: false,
  }
  picDragging.value = true
}
function movePicAction(e: PointerEvent) {
  if (!picAction || !picOverlay.value || !view || view.isDestroyed) return
  const d = picAction
  const z = props.factor || 1
  const dx = (e.clientX - d.startX) / z
  const dy = (e.clientY - d.startY) / z
  const maxW = Math.min(999, Math.max(120, word.layout.w - word.layout.left - word.layout.right))
  if (d.mode === 'move') {
    const nextPx = Math.max(-600, Math.min(800, Math.round(d.origPx + dx)))
    const nextPy = Math.max(-600, Math.min(1000, Math.round(d.origPy + dy)))
    d.nextPx = nextPx
    d.nextPy = nextPy
    d.changed = nextPx !== d.origPx || nextPy !== d.origPy
    picOverlay.value = {
      ...picOverlay.value,
      left: d.origLeft + (nextPx - d.origPx),
      top: d.origTop + (nextPy - d.origPy),
      hud: `位置 ${nextPx}, ${nextPy} px`,
    }
  } else if (d.mode === 'rot') {
    const paperEl = root.value?.querySelector('.paper') as HTMLElement | null
    if (!paperEl) return
    const pr = paperEl.getBoundingClientRect()
    const cx = pr.left + (d.origLeft + d.origW / 2) * z
    const cy = pr.top + (d.origTop + d.origH / 2) * z
    let deg = Math.round((Math.atan2(e.clientY - cy, e.clientX - cx) * 180) / Math.PI + 90)
    deg = ((deg % 360) + 360) % 360
    if (e.shiftKey) deg = Math.round(deg / 15) * 15 % 360
    d.nextRot = deg
    d.changed = deg !== d.origRot
    picOverlay.value = { ...picOverlay.value, rot: deg, hud: `${deg}°` }
  } else {
    let w = d.origW
    let h = d.origH
    if (d.mode.includes('e')) w = d.origW + dx
    if (d.mode.includes('w')) w = d.origW - dx
    if (d.mode.includes('s')) h = d.origH + dy
    if (d.mode.includes('n')) h = d.origH - dy
    if (d.locked) {
      if (d.mode === 'n' || d.mode === 's') {
        h = Math.max(30, Math.min(999, Math.round(h)))
        w = Math.max(40, Math.min(maxW, Math.round(h * d.ratio)))
        h = Math.max(30, Math.min(999, Math.round(w / d.ratio)))
      } else {
        w = Math.max(40, Math.min(maxW, Math.round(w)))
        h = Math.max(30, Math.min(999, Math.round(w / d.ratio)))
      }
    } else {
      w = Math.max(40, Math.min(maxW, Math.round(w)))
      h = Math.max(30, Math.min(999, Math.round(h)))
    }
    d.nextW = w
    d.nextH = h
    d.changed = w !== d.origW || h !== d.origH
    picOverlay.value = {
      ...picOverlay.value,
      width: w,
      height: h,
      left: d.mode.includes('w') ? d.origLeft + (d.origW - w) : d.origLeft,
      top: d.mode.includes('n') ? d.origTop + (d.origH - h) : d.origTop,
      hud: `${w} × ${h} px`,
    }
  }
}
function cancelPicAction() {
  if (!picAction) return
  picAction = null
  picDragging.value = false
  refreshPicOverlay()
}
function endPicAction() {
  if (!picAction) return
  const d = picAction
  picAction = null
  picDragging.value = false
  if (readonly.value || !d.changed || !view || view.isDestroyed) {
    refreshPicOverlay()
    return
  }
  const s = view.state
  if (d.pos < 0 || d.pos >= s.doc.content.size) {
    refreshPicOverlay()
    return
  }
  const node = s.doc.nodeAt(d.pos)
  if (!node || node.type.name !== 'picture' || node.attrs.img !== d.img) {
    refreshPicOverlay()
    return
  }
  const attrs = { ...node.attrs }
  if (d.mode === 'move') {
    attrs.px = d.nextPx ? String(d.nextPx) : ''
    attrs.py = d.nextPy ? String(d.nextPy) : ''
    attrs.imgAlign = ''
  } else if (d.mode === 'rot') {
    attrs.rot = d.nextRot ? String(d.nextRot) : ''
  } else {
    attrs.width = String(d.nextW)
    if (!d.locked) {
      attrs.height = String(d.nextH)
      attrs.lock = '0'
    } else {
      attrs.height = ''
    }
  }
  const tr = s.tr.setNodeMarkup(d.pos, undefined, attrs)
  tr.setSelection(NodeSelection.create(tr.doc, d.pos))
  view.dispatch(tr.setMeta('immediate', true))
  view.focus()
  nextTick(refreshPicOverlay)
}
function pageNumber() {
  if (!root.value) return
  const y = root.value.scrollTop + Math.min(root.value.clientHeight / 2, 300)
  word.current = Math.min(word.pages, 1 + Math.floor(y / (word.layout.h + 24) / props.factor))
}
function refreshOutline() {
  if (!view || view.isDestroyed) return
  const s = view.state
  const map = offsets(s.doc)
  const list: HeadingItem[] = []
  const autoNums = computeHeadingNumbers(s.doc, word.layout)
  let paragraphs = 0
  let secCount = 1
  s.doc.forEach((node, pos) => {
    if (node.isTextblock) {
      paragraphs++
      if (node.attrs.secBreak === 'nextPage' || node.attrs.secBreak === 'continuous') secCount++
      const st = String(node.attrs.style || '')
      const level=headingKeys.includes(st as HKey)?Number(definition(word.layout,st as HKey)[7]):0
      if (level) {
        const prefix = autoNums.get(pos) || ''
        list.push({
          level,
          text: prefix + (node.textContent.trim() || '（空标题）'),
          offset: map.index(pos + 1),
        })
      }
    } else if (node.type.name === 'row') paragraphs++
  })
  word.headings = list
  word.sectionCount = secCount
  const txt = plain(toModel(s.doc, word.layout))
  const cjk = (txt.match(/[\u4e00-\u9fff]/g) || []).length
  const englishWords = (txt.match(/[A-Za-z0-9]+/g) || []).length
  word.stats = {
    chars: txt.replace(/\s/g, '').length,
    charsWithSpaces: txt.length,
    cjk,
    englishWords,
    paragraphs,
  }
}
const miniCommands = [
  ['bold', '加粗', Bold],
  ['italic', '倾斜', Italic],
  ['underline', '下划线', Underline],
  ['strike', '删除线', Strikethrough],
  ['fill', '突出显示', Highlighter],
  ['reset', '清除格式', Eraser],
  ['link', '插入链接', LinkIcon],
  ['comment', '添加批注', MessageSquarePlus],
] as const
const mini = ref<{ x: number; y: number }>()
function hideMini() {
  mini.value = undefined
}
function outsideMini(e: Event) {
  if (!(e.target as Element)?.closest?.('.link-tools, .ProseMirror a.word-link')) dismissLink()
  if (!(e.target as Element)?.closest?.('.selection-tools')) hideMini()
}
function showMini() {
  if (view.isDestroyed || readonly.value || view.composing || word.painter || word.activeLink) return
  const sel = view.state.selection
  if (sel.empty || !(sel instanceof TextSelection) || !view.hasFocus()) return
  const rect = window.getSelection()?.rangeCount
    ? window.getSelection()!.getRangeAt(0).getBoundingClientRect()
    : undefined
  if (!rect || !rect.height) return
  const bounds = root.value!.getBoundingClientRect()
  const y = rect.top - 48 >= bounds.top ? rect.top - 48 : rect.bottom + 6
  if (y + 42 > bounds.bottom || y < bounds.top) return
  mini.value = { x: Math.max(6, Math.min(innerWidth - 264, rect.left + rect.width / 2 - 128)), y }
}
function miniAction(k: string) {
  if (readonly.value) return
  if (k === 'comment') {
    panel.value = '讨论'
    hideMini()
    return
  }
  if (k === 'link') {
    hideMini()
    openLinkDialog()
    return
  }
  if (k === 'reset') format('reset', '')
  else if (k === 'fill') format('fill', word.attrs.fill ? '' : '#FFFF00')
  else command(k)()
}
function paragraphShortcut(key: string, value: string) {
  return () => {
    if (!readonly.value) format(key, value)
    return true
  }
}
function selection() {
  const s = view.state,
    sel = s.selection
  const data: Styles = { ...sel.$from.parent.attrs }
  if (sel.empty) {
    for (const m of s.storedMarks ?? sel.$from.marks()) data[m.type.name] = m.attrs.v
    hideMini()
  } else {
    let common: Styles | undefined
    s.doc.nodesBetween(sel.from, sel.to, (node) => {
      if (!node.isText) return
      if (!common) common = Object.fromEntries(node.marks.map((m) => [m.type.name, m.attrs.v]))
      else
        for (const key of Object.keys(common)) {
          if (!node.marks.some((m) => m.type.name === key && m.attrs.v === common![key])) delete common[key]
        }
    })
    Object.assign(data, common)
  }
  word.attrs = data
  if (word.activeLink !== (data.link || '')) {
    linkCopied.value = false
    dismissedLink = ''
  }
  word.activeLink = data.link || ''
  positionLink()
  word.inTable = sel.$from.depth >= 3
  if (word.inTable) {
    const ctx = tableContext()
    if (ctx) {
      const tg = buildTableGrid(s.doc, ctx.start, ctx.end)
      const relRow = ctx.rowIndex - ctx.start
      const curCell = tg.cells.find((c) => c.rowIdx === relRow && c.cellIdx === ctx.colIndex)
      const origin = curCell ? tg.grid[curCell.originRowIdx]?.[curCell.colStart] ?? curCell : undefined
      word.cellSpan = origin?.spanCols ?? 1
      word.cellRowSpan = origin?.spanRows ?? 1
      const curRowNode = s.doc.child(ctx.rowIndex)
      const firstRowNode = s.doc.child(ctx.start)
      const curRowDom = view.nodeDOM(ctx.rowPositions[ctx.rowIndex]) as HTMLElement | null
      const curCellDom = origin ? (view.nodeDOM(origin.cellPos) as HTMLElement | null) : null
      word.tableRowH = Number(curRowNode.attrs.rowH || 0) || Math.round(curRowDom?.offsetHeight || 0)
      word.tableColW =
        Number(origin?.cellNode.attrs.colW || 0) || Math.round(curCellDom?.offsetWidth || 0)
      word.tableFit = String(firstRowNode.attrs.tblFit || 'window')
      word.tableRepeatHeader = curRowNode.attrs.tblHeader === '1'
      const ts = tableSel.value
      const hasRect = Boolean(
        ts && ts.start === ctx.start && ts.end === ctx.end && (ts.r2 > ts.r1 || ts.c2 > ts.c1),
      )
      word.hasTableRectSel = hasRect
      let canMergeRight = false
      let canMergeDown = false
      if (origin) {
        const rightCol = origin.colStart + origin.spanCols
        if (rightCol < tg.cols) {
          const rightCell = tg.grid[origin.rowIdx]?.[rightCol]
          if (rightCell && rightCell.originRowIdx === origin.rowIdx && rightCell.spanRows === origin.spanRows)
            canMergeRight = true
        }
        const belowRow = origin.rowIdx + origin.spanRows
        if (belowRow < tg.rows) {
          const belowCell = tg.grid[belowRow]?.[origin.colStart]
          if (
            belowCell &&
            belowCell.isOrigin &&
            belowCell.colStart === origin.colStart &&
            belowCell.spanCols === origin.spanCols
          )
            canMergeDown = true
        }
      }
      word.canMerge = canMergeRight || hasRect
      word.canMergeDown = canMergeDown
      const paperEl = root.value?.querySelector('.paper') as HTMLElement | null
      const rowDom = view.nodeDOM(ctx.rowPositions[ctx.start]) as HTMLElement | null
      if (paperEl && rowDom) {
        const pr = paperEl.getBoundingClientRect()
        const rr = rowDom.getBoundingClientRect()
        const z = props.factor || 1
        tableHandle.value = {
          top: Math.max(4, Math.round((rr.top - pr.top) / z) - 20),
          left: Math.max(4, Math.round((rr.left - pr.left) / z) - 20),
        }
      }
    }
  } else {
    word.cellSpan = 1
    word.cellRowSpan = 1
    word.tableRowH = 0
    word.tableColW = 0
    word.tableFit = ''
    word.tableRepeatHeader = false
    word.canMerge = false
    word.canMergeDown = false
    word.hasTableRectSel = false
    tableHandle.value = null
    if (tableSel.value) {
      tableSel.value = null
      decorate()
    }
  }
  if (sel instanceof NodeSelection && sel.node.type.name === 'picture') {
    word.inPicture = true
    word.pictureWrap = sel.node.attrs.wrap || ''
    word.pictureWidth = Number(sel.node.attrs.width || 300)
    word.pictureHeight = Number(sel.node.attrs.height || 0)
    word.pictureLock = sel.node.attrs.lock !== '0'
    word.pictureRot = Number(sel.node.attrs.rot || 0)
    word.pictureCrop = sel.node.attrs.crop || '0,0,0,0'
    word.pictureTransp = Number(sel.node.attrs.transp || 0)
    word.pictureBorder = sel.node.attrs.imgBorder || ''
    word.pictureAlign = sel.node.attrs.imgAlign || ''
    word.pictureAnchor = sel.node.attrs.imgAnchor || ''
  } else word.inPicture = false
  nextTick(refreshPicOverlay)
  const map = offsets(s.doc),
    from = map.index(sel.from),
    to = map.index(sel.to)
  const txt = get('body')
  word.selection = { start: [...txt.slice(0, from)].length, end: [...txt.slice(0, to)].length }
  let curSec = 0
  let walkPos = 0
  for (let i = 0; i < s.doc.childCount; i++) {
    const ch = s.doc.child(i)
    if (walkPos <= sel.from && (ch.attrs.secBreak === 'nextPage' || ch.attrs.secBreak === 'continuous')) {
      curSec++
    }
    walkPos += ch.nodeSize
  }
  word.sectionIndex = curSec
  cursor({ selectionStart: from, selectionEnd: to })
}
function select(a: number, b: number) {
  const map = offsets(view.state.doc)
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(view.state.doc, map.pos(a), map.pos(b))).scrollIntoView(),
  )
  view.focus()
}
// The canvas stays on this revision until the browser finalizes the IME transaction.
let composing: { doc: EditorState['doc']; base: number; epoch: number } | undefined
function finishComposition() {
  if (!composing || view.isDestroyed || view.composing) return
  const start = composing
  composing = undefined
  if (!view.state.doc.eq(start.doc)) saveLocal(false, undefined, { base: start.base, epoch: start.epoch })
  if (!drafts.body) sync()
  layout()
}
function saveLocal(immediate = false, source?: string, origin?: { base: number; epoch: number }) {
  if (word.layout.sections) {
    let secCount = 0
    view.state.doc.forEach((n) => {
      if (n.attrs.secBreak === 'nextPage' || n.attrs.secBreak === 'continuous') secCount++
    })
    const extras = parseSections(word.layout)
    if (extras.length > secCount) {
      if (secCount === 0) delete word.layout.sections
      else word.layout.sections = JSON.stringify(extras.slice(0, secCount))
    }
  }
  const value = toModel(view.state.doc, word.layout)
  edit('body', plain(value), encodeModel(value), source, origin)
  if (immediate) flush('body')
}
function sync() {
  if (composing || !view || view.isDestroyed || view.composing) return
  const next = model()
  const doc = fromModel(next),
    s = view.state
  word.layout = { ...next.page }
  if(paperSession.value && (!doc.eq(s.doc)||paperSession.value.style!==JSON.stringify(word.layout))) paperStale.value=true
  if (!doc.eq(s.doc)) {
    cancelPicAction()
    hideMini()
    if (paragraphDraft.value) paragraphStale.value = true
    if (insertTool.value) toolStale.value = true
    const oldText = plain(toModel(s.doc, word.layout)),
      text = plain(next)
    const old = offsets(s.doc),
      now = offsets(doc)
    let left = 0,
      tail = 0
    while (left < Math.min(text.length, oldText.length) && text[left] === oldText[left]) left++
    while (
      tail < Math.min(text.length, oldText.length) - left &&
      text[text.length - tail - 1] === oldText[oldText.length - tail - 1]
    )
      tail++
    function remap(pos: number) {
      const i = old.index(pos)
      return now.pos(
        i <= left ? i : i >= oldText.length - tail ? i + text.length - oldText.length : text.length - tail,
      )
    }
    gaps = []
    const tr = s.tr.replaceWith(0, s.doc.content.size, doc.content)
    tr.setSelection(TextSelection.create(tr.doc, remap(s.selection.from), remap(s.selection.to)))
    view.updateState(s.apply(tr))
  }
  refreshOutline()
  selection()
  nextTick(layout)
}
function format(k: string, v: string) {
  const { state: s } = view,
    { from, to, empty } = s.selection
  const tr = s.tr
  // Apply paragraph/cell formatting across all cells in an active multi-cell rectangle selection (e.g., whole column).
  const ts = tableSel.value
  if (
    ts &&
    (ts.r2 > ts.r1 || ts.c2 > ts.c1) &&
    ts.start < s.doc.childCount &&
    ts.end < s.doc.childCount &&
    s.doc.child(ts.start).type.name === 'row' &&
    s.doc.child(ts.end).type.name === 'row' &&
    !schema.marks[k] &&
    k !== 'reset'
  ) {
    const tg = buildTableGrid(s.doc, ts.start, ts.end)
    for (const c of tg.cells) {
      if (
        c.isOrigin &&
        c.rowIdx >= ts.r1 &&
        c.rowIdx <= ts.r2 &&
        c.colStart >= ts.c1 &&
        c.colStart + c.spanCols - 1 <= ts.c2
      ) {
        const pPos = c.cellPos + 1
        const node = c.cellNode.child(0)
        const attrs = { ...node.attrs }
        if (k === 'indent') {
          const n = Math.max(0, Math.min(240, Number(attrs.indent) + Number(v)))
          attrs.indent = n ? String(n) : ''
        } else if (k === 'style') {
          attrs.style = v
          attrs.list = ''
          attrs.listStart = ''
        } else if (k === 'list') {
          attrs.style = ''
          attrs.list = attrs.list === v ? '' : v
          if (attrs.list !== 'number') attrs.listStart = ''
        } else if (k === 'border') {
          attrs.border = attrs.border === v ? '' : v
        } else attrs[k] = v
        tr.setNodeMarkup(pPos, undefined, attrs)
      }
    }
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (k === 'reset' || schema.marks[k]) {
    const keys = k === 'reset' ? markKeys : [k]
    for (const key of keys) {
      const mark = schema.marks[key]
      if (empty) {
        tr.removeStoredMark(mark)
        if (v) tr.addStoredMark(mark.create({ v }))
      } else {
        tr.removeMark(from, to, mark)
        if (v) tr.addMark(from, to, mark.create({ v }))
      }
    }
    if (k === 'reset') {
      s.doc.nodesBetween(from, to, (node, pos) => {
        if (!node.isTextblock) return
        const attrs = {
          ...node.attrs,
          align: '',
          style: '',
          list: '',
          listStyle: '',
          listStart: '',
          indent: '',
          rightIndent: '',
          first: '',
          lineRule: '',
          line: '',
          before: '',
          after: '',
          contextual: '',
          tabs: '',
          colBreak: '',
          shading: '',
          border: '',
        }
        tr.setNodeMarkup(pos, undefined, attrs)
      })
    }
  } else {
    s.doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isTextblock) return
      const attrs = { ...node.attrs }
      if (k === 'indent') {
        const n = Math.max(0, Math.min(240, Number(attrs.indent) + Number(v)))
        attrs.indent = n ? String(n) : ''
      } else if (k === 'style') {
        attrs.style = v
        attrs.list = ''
        attrs.listStart = ''
      } else if (k === 'list') {
        attrs.style = ''
        attrs.list = attrs.list === v ? '' : v
        if (attrs.list !== 'number') attrs.listStart = ''
      } else if (k === 'border') {
        attrs.border = attrs.border === v ? '' : v
      } else attrs[k] = v
      tr.setNodeMarkup(pos, undefined, attrs)
    })
  }
  view.dispatch(tr.setMeta('immediate', true))
  view.focus()
}
function applyPainter() {
  const sample = word.painter
  if (!sample || readonly.value || !view || view.isDestroyed) return
  const { state: s } = view,
    { from, to, empty } = s.selection
  if (empty) return
  const tr = s.tr
  for (const key of markKeys) {
    const mark = schema.marks[key]
    tr.removeMark(from, to, mark)
    if (sample[key]) tr.addMark(from, to, mark.create({ v: sample[key] }))
  }
  word.painter = null
  view.dispatch(tr.setMeta('immediate', true))
}
function transformCase(kind: string) {
  const { state: s } = view,
    { from, to, empty } = s.selection
  if (empty) {
    error.value = '请先选中要转换大小写的英文文字'
    return
  }
  if (readonly.value || view.composing) return
  const tr = s.tr
  // A format change inside a word must not start a new word.
  let sentenceStart = true, wordStart = true
  s.doc.nodesBetween(from, to, (node, pos) => {
    if (node.isTextblock) sentenceStart = wordStart = true
    if (!node.isText || !node.text) return
    const a = Math.max(from, pos), b = Math.min(to, pos + node.text.length)
    const slice = node.text.slice(a - pos, b - pos)
    let next = ''
    for (const ch of slice) {
      const upper = ch.toUpperCase(), lower = ch.toLowerCase()
      if (kind === 'toggle') next += ch === upper ? lower : upper
      else if (kind === 'upper' || (kind === 'title' && wordStart) || (kind === 'sentence' && sentenceStart))
        next += upper
      else next += lower
      if (upper !== lower) sentenceStart = wordStart = false
      else if (!/['’\p{M}]/u.test(ch)) wordStart = true
      if (/[.!?。！？\n]/u.test(ch)) sentenceStart = true
    }
    if (next !== slice) tr.replaceWith(tr.mapping.map(a), tr.mapping.map(b), schema.text(next, node.marks))
  })
  if (!tr.docChanged) return view.focus()
  const start = tr.mapping.map(from, -1), end = tr.mapping.map(to, 1)
  tr.setSelection(TextSelection.between(tr.doc.resolve(start), tr.doc.resolve(end)))
  view.dispatch(tr.setMeta('immediate', true))
  view.focus()
}
function insertBreak() {
  const s = view.state
  if (s.selection.$from.depth > 1) {
    error.value = '请在表格外插入分页符'
    return
  }
  const tr = s.tr.deleteSelection()
  if (tr.selection.$from.parentOffset > 0) tr.split(tr.selection.from)
  const pos = tr.selection.$from.before()
  tr.setNodeMarkup(pos, undefined, { ...tr.selection.$from.parent.attrs, break: '1' })
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function insertColBreak() {
  const s = view.state
  if (s.selection.$from.depth > 1) {
    error.value = '请在表格外插入分栏符'
    return
  }
  const tr = s.tr.deleteSelection()
  if (tr.selection.$from.parentOffset > 0) tr.split(tr.selection.from)
  const pos = tr.selection.$from.before()
  tr.setNodeMarkup(pos, undefined, { ...tr.selection.$from.parent.attrs, colBreak: '1' })
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function insertSectionBreak(kind: 'nextPage' | 'continuous') {
  const s = view.state
  if (s.selection.$from.depth > 1) {
    error.value = '请在表格外插入分节符'
    return
  }
  let secBefore = 0
  let pWalk = 0
  const curBlockPos = s.selection.$from.before(1)
  for (let i = 0; i < s.doc.childCount; i++) {
    const ch = s.doc.child(i)
    if (pWalk <= curBlockPos && (ch.attrs.secBreak === 'nextPage' || ch.attrs.secBreak === 'continuous')) {
      secBefore++
    }
    pWalk += ch.nodeSize
  }
  const extras = parseSections(word.layout)
  if (extras.length >= 20) {
    error.value = '最多支持 20 个附加分节'
    return
  }
  extras.splice(secBefore, 0, { linkHeader: '1' })
  word.layout.sections = JSON.stringify(extras)
  const tr = s.tr.deleteSelection()
  if (tr.selection.$from.parentOffset > 0 || tr.selection.$from.before(1) === 0) {
    tr.split(tr.selection.from)
  }
  const pos = tr.selection.$from.before()
  tr.setNodeMarkup(pos, undefined, {
    ...tr.selection.$from.parent.attrs,
    break: '',
    colBreak: '',
    secBreak: kind,
  })
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function updateSectionProp(secIdx: number, patch: SectionOverride) {
  if (secIdx <= 0) return
  const extras = parseSections(word.layout)
  while (extras.length < secIdx) extras.push({ linkHeader: '1' })
  const next: SectionOverride = { ...extras[secIdx - 1], ...patch }
  for (const key of Object.keys(next) as (keyof SectionOverride)[]) {
    if (next[key] === '' || next[key] === undefined) delete next[key]
  }
  extras[secIdx - 1] = next
  word.layout.sections = JSON.stringify(extras)
  saveLocal(true)
  nextTick(layout)
}
function applyTabs(encoded: string, defaultStopPx: number) {
  tabsOpen.value = false
  if (readonly.value || !view || view.isDestroyed) return
  if (defaultStopPx && defaultStopPx !== 48) word.layout.tabStop = String(defaultStopPx)
  else delete word.layout.tabStop
  const s = view.state
  const tr = s.tr
  s.doc.nodesBetween(s.selection.from, s.selection.to, (node, pos) => {
    if (!node.isTextblock) return
    if ((node.attrs.tabs || '') !== encoded) {
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, tabs: encoded })
    }
  })
  if (tr.docChanged) {
    view.dispatch(tr.setMeta('immediate', true))
  } else {
    saveLocal(true)
  }
  view.focus()
}
function makeRow(cols: number) {
  return schema.nodes.row.create(
    null,
    Array.from({ length: cols }, () => schema.nodes.cell.create(null, schema.nodes.paragraph.create())),
  )
}
function insertTable(rows = 3, cols = 3) {
  const s = view.state
  if (s.selection.$from.depth > 1) {
    error.value = '暂不支持在表格内嵌套表格'
    return
  }
  const rCount = Math.max(1, Math.min(20, rows)),
    cCount = Math.max(1, Math.min(16, cols))
  const pos = s.selection.$from.after()
  const nodes = [...Array.from({ length: rCount }, () => makeRow(cCount)), schema.nodes.paragraph.create()]
  const tr = s.tr.insert(pos, nodes)
  tr.setSelection(TextSelection.create(tr.doc, pos + 3))
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function gridWidth(row: ReturnType<typeof schema.node>) {
  let width = 0
  row.forEach((cell) => {
    width += cell.attrs.span
  })
  return width
}
type GridCell = {
  rowIdx: number
  docRowIdx: number
  cellIdx: number
  cellPos: number
  cellNode: ReturnType<typeof schema.node>
  colStart: number
  spanCols: number
  vmerge: string
  originRowIdx: number
  originCellIdx: number
  spanRows: number
  isOrigin: boolean
}
function buildTableGrid(doc: EditorState['doc'], start: number, end: number) {
  const rows = end - start + 1
  const cols = gridWidth(doc.child(start))
  const rowPositions: number[] = []
  let p = 0
  for (let i = 0; i < doc.childCount; i++) {
    rowPositions.push(p)
    p += doc.child(i).nodeSize
  }
  const cells: GridCell[] = []
  const grid: (GridCell | undefined)[][] = Array.from({ length: rows }, () =>
    Array.from({ length: cols }, () => undefined),
  )
  for (let r = 0; r < rows; r++) {
    const docRowIdx = start + r
    const rowNode = doc.child(docRowIdx)
    let cPos = rowPositions[docRowIdx] + 1
    let colStart = 0
    for (let ci = 0; ci < rowNode.childCount; ci++) {
      const cellNode = rowNode.child(ci)
      const spanCols = Number(cellNode.attrs.span || 1)
      const vmerge = String(cellNode.attrs.vmerge || '')
      let originRowIdx = r
      let originCellIdx = ci
      if (vmerge === 'continue' && r > 0) {
        const above = grid[r - 1]?.[colStart]
        if (above && above.colStart === colStart && above.spanCols === spanCols) {
          originRowIdx = above.originRowIdx
          originCellIdx = above.originCellIdx
        }
      }
      const entry: GridCell = {
        rowIdx: r,
        docRowIdx,
        cellIdx: ci,
        cellPos: cPos,
        cellNode,
        colStart,
        spanCols,
        vmerge,
        originRowIdx,
        originCellIdx,
        spanRows: 1,
        isOrigin: vmerge !== 'continue',
      }
      cells.push(entry)
      for (let dc = 0; dc < spanCols && colStart + dc < cols; dc++) grid[r][colStart + dc] = entry
      cPos += cellNode.nodeSize
      colStart += spanCols
    }
  }
  for (const c of cells) {
    if (c.vmerge === 'continue') {
      const origin = grid[c.originRowIdx]?.[c.colStart]
      if (origin && origin.isOrigin) origin.spanRows = Math.max(origin.spanRows, c.rowIdx - origin.rowIdx + 1)
    }
  }
  return { rows, cols, cells, grid, rowPositions }
}
function expandTableRect(
  tg: ReturnType<typeof buildTableGrid>,
  r1: number,
  c1: number,
  r2: number,
  c2: number,
) {
  let nr1 = Math.max(0, Math.min(r1, r2))
  let nr2 = Math.min(tg.rows - 1, Math.max(r1, r2))
  let nc1 = Math.max(0, Math.min(c1, c2))
  let nc2 = Math.min(tg.cols - 1, Math.max(c1, c2))
  let changed = true
  while (changed) {
    changed = false
    for (let r = nr1; r <= nr2; r++) {
      for (let c = nc1; c <= nc2; c++) {
        const cell = tg.grid[r]?.[c]
        if (!cell) continue
        const origin = tg.grid[cell.originRowIdx]?.[cell.colStart] ?? cell
        const or1 = origin.rowIdx
        const or2 = origin.rowIdx + origin.spanRows - 1
        const oc1 = origin.colStart
        const oc2 = origin.colStart + origin.spanCols - 1
        if (or1 < nr1) { nr1 = or1; changed = true }
        if (or2 > nr2) { nr2 = or2; changed = true }
        if (oc1 < nc1) { nc1 = oc1; changed = true }
        if (oc2 > nc2) { nc2 = oc2; changed = true }
      }
    }
  }
  return { r1: nr1, c1: nc1, r2: nr2, c2: nc2 }
}
function combineCellParagraphs(cells: ReturnType<typeof schema.node>[]) {
  const firstPara = cells[0]?.child(0) ?? schema.nodes.paragraph.create()
  let content = Fragment.empty
  for (const cell of cells) {
    const para = cell.child(0)
    if (!para.content.size) continue
    if (content.size) content = content.append(Fragment.from(schema.nodes.br.create()))
    content = content.append(para.content)
  }
  return firstPara.copy(content)
}
function locateCellDom(el: HTMLElement | null) {
  const cellEl = el?.closest?.('.table-cell') as HTMLElement | null
  if (!cellEl || !view || view.isDestroyed) return null
  let pos: number
  try {
    pos = view.posAtDOM(cellEl, 0)
  } catch {
    return null
  }
  const $pos = view.state.doc.resolve(Math.min(pos, view.state.doc.content.size))
  if ($pos.depth < 2) return null
  const rowIndex = $pos.index(0)
  const colIndex = $pos.index(1)
  const rowNode = view.state.doc.child(rowIndex)
  if (rowNode.type.name !== 'row') return null
  const cols = gridWidth(rowNode)
  let start = rowIndex
  let end = rowIndex
  while (start > 0 && view.state.doc.child(start - 1).type.name === 'row' && gridWidth(view.state.doc.child(start - 1)) === cols)
    start--
  while (
    end + 1 < view.state.doc.childCount &&
    view.state.doc.child(end + 1).type.name === 'row' &&
    gridWidth(view.state.doc.child(end + 1)) === cols
  )
    end++
  const tg = buildTableGrid(view.state.doc, start, end)
  const relRow = rowIndex - start
  const cell = tg.cells.find((c) => c.rowIdx === relRow && c.cellIdx === colIndex)
  if (!cell) return null
  return { start, end, tg, cell }
}
function onTablePointerDown(e: PointerEvent) {
  if (e.button !== 0 || !view || view.isDestroyed) return
  const hit = locateCellDom(e.target as HTMLElement | null)
  if (!hit) {
    if (tableSel.value) {
      tableSel.value = null
      decorate()
    }
    return
  }
  tableDrag = {
    start: hit.start,
    end: hit.end,
    anchorR: hit.cell.originRowIdx,
    anchorC: hit.cell.colStart,
    moved: false,
  }
}
function onTablePointerMove(e: PointerEvent) {
  if (!tableDrag || !view || view.isDestroyed) return
  const el = document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null
  const hit = locateCellDom(el)
  if (!hit || hit.start !== tableDrag.start || hit.end !== tableDrag.end) return
  if (hit.cell.originRowIdx !== tableDrag.anchorR || hit.cell.colStart !== tableDrag.anchorC) {
    tableDrag.moved = true
    const rect = expandTableRect(
      hit.tg,
      tableDrag.anchorR,
      tableDrag.anchorC,
      hit.cell.rowIdx,
      hit.cell.colStart + hit.cell.spanCols - 1,
    )
    tableSel.value = { start: hit.start, end: hit.end, ...rect }
    window.getSelection()?.removeAllRanges()
    decorate()
    selection()
  }
}
function onTablePointerUp(e: PointerEvent) {
  if (!tableDrag) return
  const drag = tableDrag
  tableDrag = null
  if (!drag.moved) {
    if (tableSel.value) {
      tableSel.value = null
      decorate()
    }
    const hit = locateCellDom(e.target as HTMLElement | null)
    if (hit && hit.cell.vmerge === 'continue') {
      const origin = hit.tg.grid[hit.cell.originRowIdx]?.[hit.cell.colStart]
      if (origin && view && !view.isDestroyed) {
        view.dispatch(
          view.state.tr.setSelection(TextSelection.create(view.state.doc, origin.cellPos + 2)),
        )
      }
    }
    selection()
  }
}
function tableContext() {
  const s = view.state
  if (s.selection.$from.depth < 3) return null
  const rowIndex = s.selection.$from.index(0)
  const colIndex = s.selection.$from.index(1)
  const rowNode = s.doc.child(rowIndex)
  const cols = gridWidth(rowNode)
  let start = rowIndex,
    end = rowIndex
  while (
    start > 0 &&
    s.doc.child(start - 1).type.name === 'row' &&
    gridWidth(s.doc.child(start - 1)) === cols
  )
    start--
  while (
    end + 1 < s.doc.childCount &&
    s.doc.child(end + 1).type.name === 'row' &&
    gridWidth(s.doc.child(end + 1)) === cols
  )
    end++
  const rowPositions: number[] = []
  let p = 0
  for (let i = 0; i < s.doc.childCount; i++) {
    rowPositions.push(p)
    p += s.doc.child(i).nodeSize
  }
  return { s, rowIndex, colIndex, cols, start, end, rowPositions }
}
function applySplit(targetCols: number, targetRows: number) {
  splitDialog.value = null
  const ctx = tableContext()
  if (!ctx || readonly.value) return
  const { s, rowIndex, colIndex, cols, start, end, rowPositions } = ctx
  const tg = buildTableGrid(s.doc, start, end)
  const relRow = rowIndex - start
  const curCell = tg.cells.find((c) => c.rowIdx === relRow && c.cellIdx === colIndex)
  if (!curCell) return
  const origin = tg.grid[curCell.originRowIdx]?.[curCell.colStart] ?? curCell
  const spanCols = origin.spanCols
  const spanRows = origin.spanRows
  const r1 = origin.rowIdx
  const r2 = origin.rowIdx + spanRows - 1
  const c1 = origin.colStart
  const c2 = origin.colStart + spanCols - 1
  const extraCols = Math.max(0, targetCols - spanCols)
  if (cols + extraCols > 16) {
    error.value = '表格最多支持 16 列'
    return
  }
  if (tg.rows + Math.max(0, targetRows - spanRows) > 60) {
    error.value = '拆分后表格行数过多'
    return
  }
  // Column widths for the targetCols split cells
  const totalTargetSpan = Math.max(spanCols, targetCols)
  const baseW = Math.floor(totalTargetSpan / targetCols)
  const remW = totalTargetSpan % targetCols
  const splitColSpans = Array.from({ length: targetCols }, (_, i) => baseW + (i < remW ? 1 : 0))
  const origPara = origin.cellNode.child(0)
  const extraRows = Math.max(0, targetRows - spanRows)
  const finalRows = spanRows + extraRows
  // Distribute finalRows across targetRows vertical groups (for targetRows <= spanRows)
  const baseH = Math.floor(finalRows / targetRows)
  const remH = finalRows % targetRows
  const rowGroupStarts = new Set<number>()
  const rowGroupSpans = new Map<number, number>()
  let cursorR = 0
  for (let g = 0; g < targetRows; g++) {
    const h = baseH + (g < remH ? 1 : 0)
    rowGroupStarts.add(cursorR)
    rowGroupSpans.set(cursorR, h)
    cursorR += h
  }
  const newRows: ReturnType<typeof schema.node>[] = []
  let focusRowOffset = r1
  let focusCellIndex = 0
  for (let r = 0; r < tg.rows; r++) {
    const rowNode = s.doc.child(start + r)
    const builtCells: ReturnType<typeof schema.node>[] = []
    if (r < r1 || r > r2) {
      let colPos = 0
      let widened = false
      rowNode.forEach((cell) => {
        const sp = Number(cell.attrs.span || 1)
        const coversTarget = !widened && colPos <= c2 && colPos + sp - 1 >= c1
        const nextSpan = coversTarget && extraCols > 0 ? sp + extraCols : sp
        if (coversTarget && extraCols > 0) widened = true
        builtCells.push(schema.nodes.cell.create({ span: nextSpan, vmerge: cell.attrs.vmerge || '' }, cell.child(0)))
        colPos += sp
      })
      newRows.push(schema.nodes.row.create(null, builtCells))
    } else {
      const localR = r - r1
      const isLastOrigRow = r === r2
      let colPos = 0
      rowNode.forEach((cell) => {
        const sp = Number(cell.attrs.span || 1)
        if (colPos === c1) {
          if (localR === 0) focusCellIndex = builtCells.length
          for (let sc = 0; sc < targetCols; sc++) {
            const isFirstCell = localR === 0 && sc === 0
            const grpH = rowGroupSpans.get(localR)
            const vm = rowGroupStarts.has(localR) ? (grpH && grpH > 1 ? 'restart' : '') : 'continue'
            builtCells.push(
              schema.nodes.cell.create(
                { span: splitColSpans[sc], vmerge: vm },
                isFirstCell ? origPara : schema.nodes.paragraph.create(),
              ),
            )
          }
        } else {
          // Outside split columns: if we will append extraRows after r2, turn non-merged neighbor cells on r2 into restart
          let vm = String(cell.attrs.vmerge || '')
          if (isLastOrigRow && extraRows > 0 && !vm) vm = 'restart'
          builtCells.push(schema.nodes.cell.create({ span: sp, vmerge: vm }, cell.child(0)))
        }
        colPos += sp
      })
      newRows.push(schema.nodes.row.create(null, builtCells))
      if (isLastOrigRow && extraRows > 0) {
        for (let er = 1; er <= extraRows; er++) {
          const extraCells: ReturnType<typeof schema.node>[] = []
          let colPos2 = 0
          rowNode.forEach((cell) => {
            const sp = Number(cell.attrs.span || 1)
            if (colPos2 === c1) {
              for (let sc = 0; sc < targetCols; sc++) {
                extraCells.push(
                  schema.nodes.cell.create(
                    { span: splitColSpans[sc], vmerge: '' },
                    schema.nodes.paragraph.create(),
                  ),
                )
              }
            } else {
              extraCells.push(
                schema.nodes.cell.create({ span: sp, vmerge: 'continue' }, schema.nodes.paragraph.create()),
              )
            }
            colPos2 += sp
          })
          newRows.push(schema.nodes.row.create(null, extraCells))
        }
      }
    }
  }
  const from = rowPositions[start]
  const to = rowPositions[end] + s.doc.child(end).nodeSize
  const tr = s.tr.replaceWith(from, to, newRows)
  let focusPos = from
  for (let i = 0; i < focusRowOffset; i++) focusPos += newRows[i].nodeSize
  focusPos += 1
  for (let ci = 0; ci < focusCellIndex; ci++) focusPos += newRows[focusRowOffset].child(ci).nodeSize
  tableSel.value = null
  tr.setSelection(TextSelection.create(tr.doc, focusPos + 2))
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function applyDeleteCell(action: DeleteCellAction) {
  deleteCellDialog.value = false
  if (readonly.value) return
  if (action === 'delRow' || action === 'delCol') {
    tableOp(action)
    return
  }
  const ctx = tableContext()
  if (!ctx) return
  const { s, rowIndex, colIndex, start, end, rowPositions } = ctx
  const tg = buildTableGrid(s.doc, start, end)
  const relRow = rowIndex - start
  const curCell = tg.cells.find((c) => c.rowIdx === relRow && c.cellIdx === colIndex)
  if (!curCell) return
  const tr = s.tr
  if (action === 'shiftLeft') {
    const rowNode = s.doc.child(rowIndex)
    let hasMerge = false
    for (let c = colIndex; c < rowNode.childCount; c++) {
      const cell = rowNode.child(c)
      if (cell.attrs.span > 1 || cell.attrs.vmerge) hasMerge = true
    }
    if (hasMerge) {
      error.value = '当前行包含合并单元格，请先拆分后再左移单元格'
      return
    }
    const rebuilt: ReturnType<typeof schema.node>[] = []
    for (let c = 0; c < rowNode.childCount; c++) {
      const orig = rowNode.child(c)
      if (c < colIndex) rebuilt.push(orig)
      else if (c < rowNode.childCount - 1)
        rebuilt.push(schema.nodes.cell.create(orig.attrs, rowNode.child(c + 1).child(0)))
      else rebuilt.push(schema.nodes.cell.create(orig.attrs, schema.nodes.paragraph.create()))
    }
    const newRow = schema.nodes.row.create(rowNode.attrs, rebuilt)
    tr.replaceWith(rowPositions[rowIndex], rowPositions[rowIndex] + rowNode.nodeSize, newRow)
    let fPos = rowPositions[rowIndex] + 1
    for (let c = 0; c < colIndex; c++) fPos += rebuilt[c].nodeSize
    tr.setSelection(TextSelection.create(tr.doc, fPos + 2))
  } else if (action === 'shiftUp') {
    const colStart = curCell.colStart
    let hasMerge = false
    for (let r = relRow; r < tg.rows; r++) {
      const cell = tg.grid[r]?.[colStart]
      if (!cell || cell.spanCols > 1 || cell.vmerge) hasMerge = true
    }
    if (hasMerge) {
      error.value = '当前列包含合并单元格，请先拆分后再上移单元格'
      return
    }
    const newRows: ReturnType<typeof schema.node>[] = []
    for (let r = relRow; r < tg.rows; r++) {
      const rowNode = s.doc.child(start + r)
      const rebuilt: ReturnType<typeof schema.node>[] = []
      rowNode.forEach((cell, _, ci) => {
        const gridEntry = tg.cells.find((x) => x.rowIdx === r && x.cellIdx === ci)
        if (gridEntry && gridEntry.colStart === colStart) {
          const below = r + 1 < tg.rows ? tg.grid[r + 1]?.[colStart] : undefined
          rebuilt.push(
            schema.nodes.cell.create(
              cell.attrs,
              below ? below.cellNode.child(0) : schema.nodes.paragraph.create(),
            ),
          )
        } else {
          rebuilt.push(cell)
        }
      })
      newRows.push(schema.nodes.row.create(rowNode.attrs, rebuilt))
    }
    const from = rowPositions[start + relRow]
    const to = rowPositions[end] + s.doc.child(end).nodeSize
    tr.replaceWith(from, to, newRows)
    let fPos = from + 1
    for (let c = 0; c < colIndex; c++) fPos += newRows[0].child(c).nodeSize
    tr.setSelection(TextSelection.create(tr.doc, fPos + 2))
  }
  tableSel.value = null
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function tableOp(op: string) {
  const ctx = tableContext()
  if (!ctx) return
  const { s, rowIndex, colIndex, cols, start, end, rowPositions } = ctx
  const tg = buildTableGrid(s.doc, start, end)
  const relRow = rowIndex - start
  const curCell = tg.cells.find((c) => c.rowIdx === relRow && c.cellIdx === colIndex)
  const origin = curCell ? tg.grid[curCell.originRowIdx]?.[curCell.colStart] ?? curCell : undefined
  const tr = s.tr

  if (op === 'openDeleteCell') {
    deleteCellDialog.value = true
    return
  }
  if (op.startsWith('setRowH:')) {
    const px = Math.round(Number(op.slice(8)))
    if (!Number.isFinite(px) || px < 20 || px > 600) {
      error.value = '行高范围应为 0.6 至 15 厘米'
      return
    }
    const ts = tableSel.value
    const rFrom = ts && ts.start === start && ts.end === end ? start + ts.r1 : rowIndex
    const rTo = ts && ts.start === start && ts.end === end ? start + ts.r2 : rowIndex
    for (let r = rFrom; r <= rTo; r++) {
      const rn = s.doc.child(r)
      tr.setNodeMarkup(rowPositions[r], undefined, { ...rn.attrs, rowH: String(px) })
    }
    view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (op.startsWith('setColW:')) {
    if (!origin) return
    const px = Math.round(Number(op.slice(8)))
    if (!Number.isFinite(px) || px < 30 || px > 800) {
      error.value = '列宽范围应为 0.8 至 20 厘米'
      return
    }
    const usable = Math.max(240, word.layout.w - word.layout.left - word.layout.right)
    const defaultUnit = Math.max(40, Math.round(usable / cols))
    // Compute current per-logical-column widths so modifying one column keeps others stable.
    const colWidths = Array.from({ length: cols }, (_, ci) => {
      for (let r = 0; r < tg.rows; r++) {
        const entry = tg.grid[r]?.[ci]
        if (entry && entry.cellNode.attrs.colW) {
          return Math.max(30, Math.round(Number(entry.cellNode.attrs.colW) / entry.spanCols))
        }
      }
      return defaultUnit
    })
    const unitPx = Math.max(30, Math.round(px / origin.spanCols))
    for (let c = origin.colStart; c < origin.colStart + origin.spanCols; c++) colWidths[c] = unitPx
    for (const c of tg.cells) {
      let sum = 0
      for (let k = c.colStart; k < c.colStart + c.spanCols; k++) sum += colWidths[k]
      const clamped = Math.max(30, Math.min(800, sum))
      tr.setNodeMarkup(c.cellPos, undefined, { ...c.cellNode.attrs, colW: String(clamped) })
    }
    view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (op === 'distributeRows') {
    let totalH = 0
    for (let r = start; r <= end; r++) {
      const rn = s.doc.child(r)
      const dom = view.nodeDOM(rowPositions[r]) as HTMLElement | null
      totalH += Number(rn.attrs.rowH || 0) || Math.round(dom?.offsetHeight || 36)
    }
    const avg = Math.max(24, Math.min(400, Math.round(totalH / tg.rows)))
    for (let r = start; r <= end; r++) {
      const rn = s.doc.child(r)
      tr.setNodeMarkup(rowPositions[r], undefined, { ...rn.attrs, rowH: String(avg) })
    }
    view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (op === 'distributeCols') {
    for (const c of tg.cells) {
      if (c.cellNode.attrs.colW) {
        tr.setNodeMarkup(c.cellPos, undefined, { ...c.cellNode.attrs, colW: '' })
      }
    }
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (op === 'fitWindow' || op === 'fitContent' || op === 'fitFixed') {
    const modeVal = op === 'fitWindow' ? 'window' : op === 'fitContent' ? 'content' : 'fixed'
    const usableW = Math.max(240, word.layout.w - word.layout.left - word.layout.right)
    let colWidths: number[] = []
    if (op === 'fitContent') {
      const weights = Array.from({ length: cols }, () => 40)
      for (const c of tg.cells) {
        if (!c.isOrigin || c.spanCols !== 1) continue
        const txt = c.cellNode.textContent || ''
        let hasImg = false
        let imgW = 0
        c.cellNode.descendants((n) => {
          if (n.type.name === 'picture') {
            hasImg = true
            imgW = Math.max(imgW, Number(n.attrs.width || 120))
          }
        })
        const cjk = (txt.match(/[\u4e00-\u9fff]/g) || []).length
        const ascii = txt.length - cjk
        const est = Math.max(44, Math.min(480, Math.round(cjk * 15 + ascii * 9 + 26), hasImg ? Math.max(imgW + 16, 80) : 999))
        if (hasImg) weights[c.colStart] = Math.max(weights[c.colStart], Math.min(usableW - 40, imgW + 16))
        else weights[c.colStart] = Math.max(weights[c.colStart], est)
      }
      const sum = weights.reduce((a, b) => a + b, 0) || 1
      colWidths =
        sum > usableW
          ? weights.map((w) => Math.max(36, Math.round((w * usableW) / sum)))
          : weights.map((w) => Math.max(36, Math.min(700, w)))
    } else if (op === 'fitFixed') {
      const perCol = Math.max(40, Math.round(usableW / cols))
      colWidths = Array.from({ length: cols }, (_, ci) => {
        const sample = tg.cells.find((c) => c.colStart === ci && c.spanCols === 1)
        const existing = Number(sample?.cellNode.attrs.colW || 0)
        return existing >= 30 ? existing : perCol
      })
    }
    for (let r = start; r <= end; r++) {
      const rn = s.doc.child(r)
      tr.setNodeMarkup(rowPositions[r], undefined, { ...rn.attrs, tblFit: r === start ? modeVal : '' })
    }
    for (const c of tg.cells) {
      let nextW = ''
      if (op !== 'fitWindow') {
        let sumW = 0
        for (let k = 0; k < c.spanCols; k++) sumW += colWidths[c.colStart + k] || 80
        nextW = String(Math.max(30, Math.min(800, sumW)))
      }
      if ((c.cellNode.attrs.colW || '') !== nextW) {
        tr.setNodeMarkup(c.cellPos, undefined, { ...c.cellNode.attrs, colW: nextW })
      }
    }
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (op === 'toggleRepeatHeader') {
    const curRowNode = s.doc.child(rowIndex)
    const turningOn = curRowNode.attrs.tblHeader !== '1'
    if (turningOn) {
      // Mark contiguous leading rows from table start through current row as repeating headers.
      for (let r = start; r <= rowIndex; r++) {
        const rn = s.doc.child(r)
        if (rn.attrs.tblHeader !== '1') {
          tr.setNodeMarkup(rowPositions[r], undefined, { ...rn.attrs, tblHeader: '1' })
        }
      }
    } else {
      // Unmark from current row through end of table so headers remain a contiguous prefix.
      for (let r = rowIndex; r <= end; r++) {
        const rn = s.doc.child(r)
        if (rn.attrs.tblHeader === '1') {
          tr.setNodeMarkup(rowPositions[r], undefined, { ...rn.attrs, tblHeader: '' })
        }
      }
    }
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (op === 'openSplit' || op === 'split') {
    if (!origin) return
    const maxCols = Math.max(1, Math.min(16, 16 - (cols - origin.spanCols)))
    splitDialog.value = {
      defaultCols: origin.spanCols > 1 ? origin.spanCols : Math.min(2, maxCols),
      defaultRows: origin.spanRows,
      maxCols,
    }
    return
  }
  if (op === 'merge' || op === 'mergeDown') {
    if (!origin) return
    let r1 = origin.rowIdx
    let c1 = origin.colStart
    let r2 = origin.rowIdx + origin.spanRows - 1
    let c2 = origin.colStart + origin.spanCols - 1
    const ts = tableSel.value
    if (op === 'merge' && ts && ts.start === start && ts.end === end && (ts.r2 > ts.r1 || ts.c2 > ts.c1)) {
      const closed = expandTableRect(tg, ts.r1, ts.c1, ts.r2, ts.c2)
      r1 = closed.r1
      c1 = closed.c1
      r2 = closed.r2
      c2 = closed.c2
    } else if (op === 'merge') {
      const rightCol = c2 + 1
      if (rightCol >= tg.cols) return
      const rightCell = tg.grid[r1]?.[rightCol]
      if (!rightCell) return
      const rightOrigin = tg.grid[rightCell.originRowIdx]?.[rightCell.colStart] ?? rightCell
      if (rightOrigin.rowIdx !== r1 || rightOrigin.spanRows !== origin.spanRows) {
        error.value = '右侧单元格跨行范围不一致，请先拖选完整矩形区域再合并'
        return
      }
      c2 = rightOrigin.colStart + rightOrigin.spanCols - 1
    } else {
      const belowRow = r2 + 1
      if (belowRow >= tg.rows) return
      const belowCell = tg.grid[belowRow]?.[c1]
      if (!belowCell || !belowCell.isOrigin || belowCell.colStart !== c1 || belowCell.spanCols !== origin.spanCols) {
        error.value = '下方单元格列宽不一致，请先拖选完整矩形区域再合并'
        return
      }
      r2 = belowCell.rowIdx + belowCell.spanRows - 1
    }
    // Collect origin cells inside [r1..r2] x [c1..c2] in reading order
    const toMerge: ReturnType<typeof schema.node>[] = []
    for (const cell of tg.cells) {
      if (
        cell.isOrigin &&
        cell.rowIdx >= r1 &&
        cell.rowIdx <= r2 &&
        cell.colStart >= c1 &&
        cell.colStart + cell.spanCols - 1 <= c2
      ) {
        toMerge.push(cell.cellNode)
      }
    }
    if (toMerge.length < 2) return
    const mergedPara = combineCellParagraphs(toMerge)
    const mergedSpan = c2 - c1 + 1
    const multiRow = r2 > r1
    const newRows: ReturnType<typeof schema.node>[] = []
    let focusCellIdx = 0
    for (let r = r1; r <= r2; r++) {
      const rowNode = s.doc.child(start + r)
      const built: ReturnType<typeof schema.node>[] = []
      let colPos = 0
      let insertedMerged = false
      rowNode.forEach((cell) => {
        const sp = Number(cell.attrs.span || 1)
        if (colPos >= c1 && colPos + sp - 1 <= c2) {
          if (!insertedMerged) {
            if (r === r1) focusCellIdx = built.length
            built.push(
              schema.nodes.cell.create(
                { span: mergedSpan, vmerge: multiRow ? (r === r1 ? 'restart' : 'continue') : '' },
                r === r1 ? mergedPara : schema.nodes.paragraph.create(),
              ),
            )
            insertedMerged = true
          }
        } else {
          built.push(cell)
        }
        colPos += sp
      })
      newRows.push(schema.nodes.row.create(null, built))
    }
    const from = rowPositions[start + r1]
    const to = rowPositions[start + r2] + s.doc.child(start + r2).nodeSize
    tr.replaceWith(from, to, newRows)
    let focusPos = from + 1
    for (let ci = 0; ci < focusCellIdx; ci++) focusPos += newRows[0].child(ci).nodeSize
    tableSel.value = null
    tr.setSelection(TextSelection.create(tr.doc, focusPos + 2))
  } else if (
    ['colLeft', 'colRight', 'delCol', 'asc', 'desc'].includes(op) &&
    tg.cells.some((c) => {
      if ((op === 'asc' || op === 'desc') && c.rowIdx === 0) return false
      return c.spanCols > 1 || Boolean(c.vmerge)
    })
  ) {
    error.value = '请先拆分表格中的合并单元格，再调整列或排序'
    return
  } else if (op === 'asc' || op === 'desc') {
    if (end - start < 2) return
    const rows = rowPositions.slice(start + 1, end + 1).map((_, i) => s.doc.child(start + 1 + i))
    const collator = new Intl.Collator('zh-CN', { numeric: true })
    rows.sort(
      (a, b) =>
        (op === 'asc' ? 1 : -1) * collator.compare(a.child(colIndex).textContent, b.child(colIndex).textContent),
    )
    tr.replaceWith(rowPositions[start + 1], rowPositions[end] + s.doc.child(end).nodeSize, rows)
    tr.setSelection(TextSelection.create(tr.doc, rowPositions[start + 1] + 3))
  } else if (op === 'rowAbove' || op === 'rowBelow') {
    const insertDocRow = op === 'rowAbove' ? rowIndex : rowIndex + 1
    const insertPos =
      op === 'rowAbove' ? rowPositions[rowIndex] : rowPositions[rowIndex] + s.doc.child(rowIndex).nodeSize
    // Preserve any vertical merges spanning across the insertion boundary
    const belowRel = insertDocRow - start
    const builtCells: ReturnType<typeof schema.node>[] = []
    if (belowRel > 0 && belowRel < tg.rows) {
      let c = 0
      while (c < cols) {
        const below = tg.grid[belowRel]?.[c]
        if (below && below.vmerge === 'continue') {
          builtCells.push(
            schema.nodes.cell.create({ span: below.spanCols, vmerge: 'continue' }, schema.nodes.paragraph.create()),
          )
          c += below.spanCols
        } else {
          builtCells.push(schema.nodes.cell.create(null, schema.nodes.paragraph.create()))
          c += 1
        }
      }
    } else {
      for (let c = 0; c < cols; c++) builtCells.push(schema.nodes.cell.create(null, schema.nodes.paragraph.create()))
    }
    const newRow = schema.nodes.row.create(null, builtCells)
    tr.insert(insertPos, newRow)
    let focusPos = insertPos + 1
    for (let ci = 0; ci < newRow.childCount; ci++) {
      if (newRow.child(ci).attrs.vmerge !== 'continue') {
        focusPos += 2
        break
      }
      focusPos += newRow.child(ci).nodeSize
    }
    tr.setSelection(TextSelection.create(tr.doc, Math.min(focusPos, tr.doc.content.size)))
  } else if (op === 'delRow') {
    if (tg.rows === 1) {
      const from = rowPositions[rowIndex]
      const to = from + s.doc.child(rowIndex).nodeSize
      if (s.doc.childCount === 1) tr.replaceWith(from, to, schema.nodes.paragraph.create())
      else tr.delete(from, to)
    } else {
      // Rebuild affected rows so deleted restart promotes below, and lone restart clears vmerge.
      const remainingRows: ReturnType<typeof schema.node>[] = []
      const rowData: { span: number; vmerge: string; para: ReturnType<typeof schema.node> }[][] = []
      for (let r = 0; r < tg.rows; r++) {
        if (r === relRow) continue
        const rowNode = s.doc.child(start + r)
        const cells: { span: number; vmerge: string; para: ReturnType<typeof schema.node> }[] = []
        rowNode.forEach((cell) => {
          cells.push({ span: Number(cell.attrs.span || 1), vmerge: String(cell.attrs.vmerge || ''), para: cell.child(0) })
        })
        rowData.push(cells)
      }
      // Clean up vertical merge invariants across remaining rows
      for (let r = 0; r < rowData.length; r++) {
        let off = 0
        for (const cell of rowData[r]) {
          if (cell.vmerge === 'continue') {
            let aboveHasMerge = false
            if (r > 0) {
              let aOff = 0
              for (const ac of rowData[r - 1]) {
                if (aOff === off && ac.span === cell.span && (ac.vmerge === 'restart' || ac.vmerge === 'continue'))
                  aboveHasMerge = true
                aOff += ac.span
              }
            }
            if (!aboveHasMerge) cell.vmerge = 'restart'
          }
          off += cell.span
        }
      }
      for (let r = 0; r < rowData.length; r++) {
        let off = 0
        for (const cell of rowData[r]) {
          if (cell.vmerge === 'restart') {
            let belowContinue = false
            if (r + 1 < rowData.length) {
              let bOff = 0
              for (const bc of rowData[r + 1]) {
                if (bOff === off && bc.span === cell.span && bc.vmerge === 'continue') belowContinue = true
                bOff += bc.span
              }
            }
            if (!belowContinue) cell.vmerge = ''
          }
          off += cell.span
        }
      }
      for (const rCells of rowData) {
        remainingRows.push(
          schema.nodes.row.create(
            null,
            rCells.map((c) => schema.nodes.cell.create({ span: c.span, vmerge: c.vmerge }, c.para)),
          ),
        )
      }
      const from = rowPositions[start]
      const to = rowPositions[end] + s.doc.child(end).nodeSize
      tr.replaceWith(from, to, remainingRows)
      const targetR = Math.min(relRow, remainingRows.length - 1)
      let fPos = from
      for (let i = 0; i < targetR; i++) fPos += remainingRows[i].nodeSize
      tr.setSelection(TextSelection.create(tr.doc, fPos + 3))
    }
    tableSel.value = null
  } else if (op === 'colLeft' || op === 'colRight') {
    if (cols >= 16) {
      error.value = '表格最多支持 16 列'
      return
    }
    const targetCol = op === 'colLeft' ? colIndex : colIndex + 1
    for (let r = end; r >= start; r--) {
      const row = s.doc.child(r)
      let pos = rowPositions[r] + 1
      for (let c = 0; c < targetCol; c++) pos += row.child(c).nodeSize
      tr.insert(pos, schema.nodes.cell.create(null, schema.nodes.paragraph.create()))
      if (r === rowIndex) tr.setSelection(TextSelection.create(tr.doc, pos + 2))
    }
  } else if (op === 'delCol') {
    if (cols <= 1) {
      tableOp('delTable')
      return
    }
    for (let r = end; r >= start; r--) {
      const row = s.doc.child(r)
      let pos = rowPositions[r] + 1
      for (let c = 0; c < colIndex; c++) pos += row.child(c).nodeSize
      tr.delete(pos, pos + row.child(colIndex).nodeSize)
      if (r === rowIndex) {
        const neighbor = colIndex === cols - 1 ? pos - row.child(colIndex - 1).nodeSize : pos
        tr.setSelection(TextSelection.create(tr.doc, neighbor + 2))
      }
    }
  } else if (op === 'delTable') {
    const from = rowPositions[start],
      to = rowPositions[end] + s.doc.child(end).nodeSize
    if (start === 0 && end === s.doc.childCount - 1) tr.replaceWith(from, to, schema.nodes.paragraph.create())
    else tr.delete(from, to)
    tableSel.value = null
  }
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
}
function moveCell(dir: 1 | -1) {
  const s = view.state
  if (s.selection.$from.depth < 3) return false
  const cells: number[] = []
  s.doc.descendants((node, pos) => {
    if (node.type.name === 'cell') {
      if (node.attrs.vmerge !== 'continue') cells.push(pos + 2)
      return false
    }
  })
  let curPos = s.selection.$from.before(2) + 2
  let idx = cells.indexOf(curPos)
  if (idx === -1) {
    // Cursor was on a covered continue cell: find nearest editable cell
    idx = cells.findIndex((p) => p > curPos)
    if (idx === -1) idx = cells.length - 1
    else if (dir === -1) idx = Math.max(0, idx - 1)
  } else {
    idx += dir
  }
  const nextPos = cells[idx]
  if (nextPos === undefined) {
    if (dir === 1 && !readonly.value) tableOp('rowBelow')
    return true
  }
  view.dispatch(s.tr.setSelection(TextSelection.create(s.doc, nextPos)).scrollIntoView())
  return true
}
function resizePicture(val: string) {
  const s = view.state
  if (!(s.selection instanceof NodeSelection) || s.selection.node.type.name !== 'picture') return
  const cur = Number(s.selection.node.attrs.width || 300)
  const maxW = Math.max(120, word.layout.w - word.layout.left - word.layout.right)
  const w = val.startsWith('+') || val.startsWith('-') ? cur + Number(val) : Number(val)
  const clamped = Math.max(40, Math.min(maxW, Math.min(999, Math.round(w))))
  const tr = s.tr.setNodeMarkup(s.selection.from, undefined, {
    ...s.selection.node.attrs,
    width: String(clamped),
  })
  tr.setSelection(NodeSelection.create(tr.doc, s.selection.from))
  view.dispatch(tr.setMeta('immediate', true))
  view.focus()
}
const linkTools = ref<HTMLElement>()
const linkCopied = ref(false)
let linkFrame = 0
let dismissedLink = ''
let linkSource: typeof view.state.doc | undefined
function linkRange() {
  const { from, to, $from } = view.state.selection
  if (!word.activeLink || from !== to) return { from, to }
  let left = from, right = to
  const base = $from.start()
  // A link may span several text runs with different bold or color marks.
  let start = -1
  $from.parent.forEach((node, offset) => {
    if (!node.marks.some(m => m.type.name === 'link' && m.attrs.v === word.activeLink)) {
      start = -1
      return
    }
    if (start < 0) start = base + offset
    const end = base + offset + node.nodeSize
    if (start <= from && end >= from) {
      left = start
      right = end
    }
  })
  return { from:left, to:right }
}
function dismissLink() {
  dismissedLink = word.activeLink
  if (linkTools.value) linkTools.value.hidden = true
}
function positionLink() {
  cancelAnimationFrame(linkFrame)
  if (!word.activeLink) return
  linkFrame = requestAnimationFrame(() => {
    const bar = linkTools.value
    if (!bar || !root.value || view.isDestroyed) return
    const box = root.value.getBoundingClientRect()
    const caret = view.coordsAtPos(view.state.selection.from)
    bar.hidden = dismissedLink === word.activeLink || caret.bottom < box.top ||
      caret.top > box.bottom || caret.left < box.left || caret.left > box.right
    if (bar.hidden) return
    const top = caret.bottom + 6 + bar.offsetHeight < box.bottom ? caret.bottom + 6 : caret.top - bar.offsetHeight - 6
    bar.style.left = Math.max(box.left+6,Math.min(caret.left-12,box.right-bar.offsetWidth-6))+'px'
    bar.style.top = Math.max(box.top+4,top)+'px'
    bar.style.visibility = 'visible'
  })
}
async function copyActiveLink() {
  const url = word.activeLink
  try {
    await navigator.clipboard.writeText(url)
    linkCopied.value = word.activeLink === url
  } catch {
    error.value = '无法访问剪贴板，请手动复制链接地址'
  }
}
function openLinkDialog() {
  if (readonly.value || !view || view.isDestroyed) return
  const { from, to } = linkRange()
  linkSource = view.state.doc
  const text = view.state.doc.textBetween(from, to, ' ')
  linkDialog.value = { text, url: word.activeLink || 'https://', from, to }
}
function commitLink() {
  const d = linkDialog.value
  if (!d || readonly.value) return
  if (linkSource !== view.state.doc) {
    linkDialog.value = null
    error.value = '正文已变化，请重新选择链接'
    return
  }
  const url = d.url.trim()
  if (!/^(?:https?:\/\/[^\s<>"']+|mailto:[^\s<>"'@]+@[^\s<>"']+)$/.test(url)) {
    error.value = '请输入有效的 https://、http:// 或 mailto: 链接'
    return
  }
  const label = d.text.trim() || url
  const tr = view.state.tr
  const mark = schema.marks.link.create({ v: url })
  if (d.to > d.from && label === view.state.doc.textBetween(d.from, d.to, ' ')) {
    tr.addMark(d.from, d.to, mark)
  } else {
    tr.replaceWith(d.from, d.to, schema.text(label, [mark]))
  }
  view.dispatch(tr.setMeta('immediate', true))
  linkDialog.value = null
  view.focus()
}
function removeLink() {
  if (readonly.value || !view) return
  const { state: s } = view
  const { from, to } = linkRange()
  if (from === to) return
  view.dispatch(s.tr.removeMark(from, to, schema.marks.link).setMeta('immediate', true))
  view.focus()
}
function openActiveLink() {
  if (word.activeLink && /^(?:https?:\/\/|mailto:)/.test(word.activeLink))
    window.open(word.activeLink, '_blank', 'noopener,noreferrer')
}
function insertSymbol(ch: string) {
  if (readonly.value || !view) return
  view.dispatch(view.state.tr.insertText(ch).setMeta('immediate', true))
  symbolsOpen.value = false
  view.focus()
}
function replaceText(find: string, replacement: string, all = false) {
  if (!find || readonly.value || !view || view.isDestroyed) return 0
  const s = view.state
  const map = offsets(s.doc)
  const text = plain(toModel(s.doc, word.layout))
  const bounds: [number, number] | undefined =
    word.search.inSelection && !s.selection.empty
      ? [map.index(s.selection.from), map.index(s.selection.to)]
      : undefined
  const matches = findMatchRanges(
    text,
    find,
    word.search.caseSensitive,
    word.search.wholeWord,
    word.search.useRegex,
    bounds,
  )
  if (!matches.length) return 0
  const unescapeRepl = (raw: string) =>
    word.search.useRegex ? raw : raw.replace(/\^t/g, '\t').replace(/\^p/g, '\n')
  const replVal = unescapeRepl(replacement)
  const tr = s.tr
  if (all) {
    for (const [mStart, mEnd] of [...matches].reverse()) {
      const a = map.pos(mStart),
        b = map.pos(mEnd)
      tr.insertText(replVal, a, b)
    }
    view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
    view.focus()
    return matches.length
  }
  const curStart = map.index(s.selection.from)
  const curEnd = map.index(s.selection.to)
  const hit =
    matches.find(([ms, me]) => ms === curStart && me === curEnd) ??
    matches.find(([ms]) => ms >= curStart) ??
    matches[0]
  const a = map.pos(hit[0]),
    b = map.pos(hit[1])
  tr.insertText(replVal, a, b)
  tr.setSelection(TextSelection.create(tr.doc, a, a + replVal.length))
  view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
  view.focus()
  return 1
}
function goToTarget(spec: string) {
  if (!view || view.isDestroyed) return
  const colon = spec.indexOf(':')
  const kind = colon >= 0 ? spec.slice(0, colon) : 'page'
  const val = (colon >= 0 ? spec.slice(colon + 1) : spec).trim()
  const s = view.state
  if (kind === 'page') {
    const n = Math.max(1, Math.min(word.pages, Math.floor(Number(val) || 1)))
    if (root.value) {
      root.value.scrollTop = (n - 1) * (word.layout.h + 24) * props.factor
      pageNumber()
    }
    return
  }
  if (kind === 'heading') {
    const idx = Math.max(1, Math.floor(Number(val) || 1)) - 1
    const h = word.headings[idx]
    if (!h) {
      error.value = '未找到指定序号的标题'
      return
    }
    select(h.offset, h.offset)
    return
  }
  if (kind === 'bookmark') {
    const targets = indexPaper(s.doc, word.layout).targets.filter((t) => t.kind === '书签')
    const found =
      targets.find((t) => t.text.toLowerCase() === val.toLowerCase()) ??
      targets[Math.max(0, (Math.floor(Number(val)) || 1) - 1)]
    if (!found) {
      error.value = '未找到指定书签'
      return
    }
    gotoPaper(found.pos)
    return
  }
  if (kind === 'note' || kind === 'endnote') {
    const label = kind === 'endnote' ? '尾注' : '脚注'
    const targets = indexPaper(s.doc, word.layout).targets.filter((t) => t.kind === label)
    const found = targets[Math.max(0, (Math.floor(Number(val)) || 1) - 1)]
    if (!found) {
      error.value = `未找到第 ${val || 1} 条${label}`
      return
    }
    gotoPaper(found.pos)
    return
  }
  if (kind === 'table') {
    const tablePositions: number[] = []
    let pos = 0
    let inTbl = false
    for (let i = 0; i < s.doc.childCount; i++) {
      const ch = s.doc.child(i)
      if (ch.type.name === 'row') {
        if (!inTbl) {
          tablePositions.push(pos + 3)
          inTbl = true
        }
      } else inTbl = false
      pos += ch.nodeSize
    }
    const found = tablePositions[Math.max(0, (Math.floor(Number(val)) || 1) - 1)]
    if (found === undefined) {
      error.value = '未找到指定序号的表格'
      return
    }
    gotoPaper(found)
    return
  }
  if (kind === 'section') {
    const secPositions: number[] = [1]
    let pos = 0
    for (let i = 0; i < s.doc.childCount; i++) {
      const ch = s.doc.child(i)
      if (ch.attrs.secBreak === 'nextPage' || ch.attrs.secBreak === 'continuous') {
        secPositions.push(pos + 1)
      }
      pos += ch.nodeSize
    }
    const found = secPositions[Math.max(0, (Math.floor(Number(val)) || 1) - 1)]
    if (found === undefined) {
      error.value = '未找到指定分节'
      return
    }
    gotoPaper(found)
  }
}
let paragraphSelection: EditorState['selection']
const paragraphDraft = ref<Styles>()
const paragraphStale = ref(false)
const fontDialog = ref<Styles | null>(null)
function openFontDialog() {
  if (!view || view.isDestroyed) return
  hideMini()
  fontDialog.value = { ...word.attrs }
}
function applyFontDialog(patch: Styles) {
  if (!readonly.value && Object.keys(patch).length) {
    for (const [k, v] of Object.entries(patch)) format(k, v)
  }
  fontDialog.value = null
  nextTick(() => {
    if (!view.isDestroyed) view.focus()
  })
}
function openParagraph() {
  hideMini()
  paragraphSelection = view.state.selection
  paragraphStale.value = false
  paragraphDraft.value = { ...paragraphSelection.$from.parent.attrs }
}
function closeParagraph() {
  paragraphDraft.value = undefined
  nextTick(() => {
    if (!view.isDestroyed) view.focus()
  })
}
function applyParagraph(patch: Styles) {
  if (readonly.value || paragraphStale.value) return
  const { from, to } = paragraphSelection
  const tr = view.state.tr
  view.state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isTextblock) return
    if (Object.keys(patch).some((k) => node.attrs[k] !== patch[k]))
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...patch })
  })
  if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
  closeParagraph()
}
watch(
  () => state.value.epoch,
  () => {
    if (paragraphDraft.value) paragraphStale.value = true
  },
)
const insertTool=ref(''), initialTool=ref(''), toolSources=ref<string[]>([]), toolStale=ref(false)
let toolDoc: typeof view.state.doc | undefined
let toolSelection: typeof view.state.selection | undefined
function openInsertTool(key:string) {
  if (readonly.value || view.composing) return
  toolDoc=view.state.doc
  toolSelection=view.state.selection
  const node=toolSelection instanceof NodeSelection ? toolSelection.node : null
  initialTool.value=node?.attrs[key] || ''
  const sources=new Set<string>()
  toolDoc.descendants(n=>{ if(n.attrs.cite) sources.add(n.attrs.cite) })
  toolSources.value=[...sources]
  toolStale.value=false
  insertTool.value=key
}
function applyTool(key:string,value:string) {
  const s=view.state
  if(readonly.value || toolStale.value || !toolDoc?.eq(s.doc) || !toolSelection?.eq(s.selection)){
    toolStale.value=true
    return
  }
  const tr=s.tr
  if(key==='bibliography'){
    const isAuthorYear=word.layout.citeStyle==='author-year'
    const items=toolSources.value.map((source,i)=>{
      const [author,title,year,publisher]=JSON.parse(source)
      const label=isAuthorYear
        ? `${author} (${year}). ${[title,publisher].filter(Boolean).join('. ')}.`
        : '['+(i+1)+'] '+[author,title,publisher,year].filter(Boolean).join('. ')+'.'
      return schema.nodes.paragraph.create(null,schema.text(label))
    })
    // Replace existing trailing 参考文献 section if present so style switches stay clean.
    let replaceFrom=-1
    let scan=0
    for(let i=0;i<s.doc.childCount;i++){
      const ch=s.doc.child(i)
      if(ch.isTextblock&&ch.attrs.style==='h2'&&ch.textContent.trim()==='参考文献'){replaceFrom=scan;break}
      scan+=ch.nodeSize
    }
    const bibNodes=[schema.nodes.paragraph.create({style:'h2'},schema.text('参考文献')),...items]
    if(replaceFrom>=0)tr.replaceWith(replaceFrom,s.doc.content.size,bibNodes)
    else tr.insert(s.doc.content.size,bibNodes)
    tr.setSelection(TextSelection.atEnd(tr.doc))
  } else if(key==='citeAll' && initialTool.value){
    s.doc.descendants((node,pos)=>{
      if(node.type.name==='cite' && node.attrs.cite===initialTool.value)
        tr.setNodeMarkup(pos,undefined,{cite:value})
    })
  } else if(key==='alt' && s.selection instanceof NodeSelection){
    tr.setNodeMarkup(s.selection.from,undefined,{...s.selection.node.attrs,alt:value.trim()})
    tr.setSelection(NodeSelection.create(tr.doc,s.selection.from))
  } else if(key==='cite'||key==='math'){
    tr.replaceSelectionWith(schema.nodes[key].create({[key]:value}),false)
  } else return
  insertTool.value=''
  view.dispatch(tr.setMeta('immediate',true).scrollIntoView())
  view.focus()
}
function readable(r:Styles){
  if(r.math) return linearMath(r.math)
  if(r.cite){const [name,,year]=JSON.parse(r.cite);return '（'+name+'，'+year+'）'}
  if(r.paper){
    try{const d=JSON.parse(r.paper);if(d[0]==='bookmark')return ''}catch{}
  }
  return r.t
}
function focusComment(seq: number) {
  const t = state.value.threads?.[String(seq)]
  if (!t || !view || view.isDestroyed) return
  word.activeComment = t.seq
  panel.value = '讨论'
  if (t.anchor && !t.anchor.lost) {
    const bodyStr = get('body')
    const cpToUtf16 = (n: number) => [...bodyStr].slice(0, n).join('').length
    select(cpToUtf16(t.anchor.start), cpToUtf16(t.anchor.end))
  }
  decorate()
}
function navigateComment(dir: 1 | -1) {
  if (actor.value.role === 'view') return
  const list = Object.values(state.value.threads || {})
    .filter((t) => t.target === 'body')
    .sort((a, b) => (a.anchor?.start ?? Number.MAX_SAFE_INTEGER) - (b.anchor?.start ?? Number.MAX_SAFE_INTEGER) || a.seq - b.seq)
  if (!list.length) {
    error.value = '当前没有批注'
    return
  }
  const idx = list.findIndex((e) => e.seq === word.activeComment)
  const item =
    list[idx < 0 ? (dir > 0 ? 0 : list.length - 1) : (idx + dir + list.length) % list.length]
  focusComment(item.seq)
}
async function run(k: string, v = '') {
  if (k === 'goTo') return goToTarget(v)
  if (k === 'commentPrev') return navigateComment(-1)
  if (k === 'commentNext') return navigateComment(1)
  if (k === 'commentFocus') return focusComment(Number(v))
  if (k === 'bookmark') {
    openPaper('bookmark')
    return
  }
  if (k === 'revPrev') return navigateRevision(-1)
  if (k === 'revNext') return navigateRevision(1)
  if (k === 'revFocus') return focusRevision(Number(v))
  if (k === 'revAcceptNext' || k === 'revRejectNext' || k === 'revAcceptCurrent' || k === 'revRejectCurrent') {
    const list = visibleBodyRevs.value
    if (!list.length) {
      error.value = '当前没有可见的待处理修订'
      return
    }
    const target = list.find((e) => e.seq === word.activeRevision) || list[0]
    const isAccept = k === 'revAcceptNext' || k === 'revAcceptCurrent'
    const advance = k === 'revAcceptNext' || k === 'revRejectNext'
    decideRevision(target, isAccept ? 'accept' : 'reject', advance)
    return
  }
  if (k === 'revAcceptShown') return batchDecideRevisions('accept', 'shown', false)
  if (k === 'revRejectShown') return batchDecideRevisions('reject', 'shown', false)
  if (k === 'revAcceptAllStop') return batchDecideRevisions('accept', 'all', true)
  if (k === 'revRejectAllStop') return batchDecideRevisions('reject', 'all', true)
  if (k === 'trackLock') {
    if (actor.value.role !== 'owner') {
      error.value = '仅文档所有者可锁定或解除跟踪修订'
      return
    }
    send('track_lock', { value: v === '1' ? '1' : '0' })
    return
  }
  if (['math','cite','alt'].includes(k)) return openInsertTool(k)
  if (
    [
      'pictureWrap',
      'pictureAlign',
      'pictureRot',
      'pictureCrop',
      'pictureCropSide',
      'pictureTransp',
      'pictureHeight',
      'pictureBorder',
      'pictureLock',
      'pictureAnchor',
      'resetPicture',
    ].includes(k) &&
    !readonly.value
  ) {
    const s = view.state
    if (!(s.selection instanceof NodeSelection) || s.selection.node.type.name !== 'picture') return
    const attrs = { ...s.selection.node.attrs }
    if (k === 'pictureWrap') {
      attrs.wrap = v
      if (!v) {
        attrs.px = ''
        attrs.py = ''
        attrs.imgAlign = ''
      }
    } else if (k === 'pictureAlign') {
      attrs.imgAlign = v
      attrs.px = ''
      if (!attrs.wrap) attrs.wrap = 'block'
    } else if (k === 'pictureRot') {
      const cur = Number(attrs.rot || 0)
      const deg = v.startsWith('+') || v.startsWith('-') ? ((cur + Number(v)) % 360 + 360) % 360 : ((Number(v) % 360) + 360) % 360
      attrs.rot = deg ? String(deg) : ''
    } else if (k === 'pictureCrop') {
      attrs.crop = v === '0,0,0,0' ? '' : v
    } else if (k === 'pictureCropSide') {
      const [side, rawVal] = v.split('=')
      const parts = (attrs.crop || '0,0,0,0').split(',').map((n: string) => Number(n) || 0)
      const idx = { t: 0, r: 1, b: 2, l: 3 }[side]
      if (idx !== undefined) {
        const opp = idx === 0 ? 2 : idx === 2 ? 0 : idx === 1 ? 3 : 1
        const clamped = Math.max(0, Math.min(89 - parts[opp], Math.round(Number(rawVal) || 0)))
        parts[idx] = clamped
        attrs.crop = parts.some(Boolean) ? parts.join(',') : ''
      }
    } else if (k === 'pictureTransp') {
      const pct = Math.max(0, Math.min(95, Math.round(Number(v) || 0)))
      attrs.transp = pct ? String(pct) : ''
    } else if (k === 'pictureHeight') {
      const h = Math.max(30, Math.min(999, Math.round(Number(v) || 0)))
      if (h) {
        attrs.height = String(h)
        attrs.lock = '0'
      }
    } else if (k === 'pictureBorder') {
      attrs.imgBorder = v
    } else if (k === 'pictureLock') {
      attrs.lock = v === '0' ? '0' : ''
      if (v !== '0') attrs.height = ''
    } else if (k === 'pictureAnchor') {
      attrs.imgAnchor = v === 'page' ? 'page' : ''
      if (attrs.imgAnchor === 'page') {
        if (!attrs.wrap || attrs.wrap === 'block') attrs.wrap = 'front'
        if (!attrs.py) {
          const domImg = view.nodeDOM(s.selection.from) as HTMLElement | null
          if (domImg) {
            const pmRect = view.dom.getBoundingClientRect()
            const ir = domImg.getBoundingClientRect()
            const z = props.factor || 1
            attrs.py = String(Math.max(0, Math.min(900, Math.round((ir.top - pmRect.top) / z))))
            if (!attrs.px) {
              attrs.px = String(Math.max(0, Math.min(600, Math.round((ir.left - pmRect.left) / z))))
            }
          }
        }
      }
    } else if (k === 'resetPicture') {
      attrs.width = '300'
      attrs.height = ''
      attrs.lock = ''
      attrs.rot = ''
      attrs.crop = ''
      attrs.transp = ''
      attrs.imgBorder = ''
      attrs.px = ''
      attrs.py = ''
      attrs.imgAlign = ''
      attrs.imgAnchor = ''
    }
    const tr = s.tr.setNodeMarkup(s.selection.from, undefined, attrs)
    tr.setSelection(NodeSelection.create(tr.doc, s.selection.from))
    view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (k === 'paragraph') {
    openParagraph()
    return
  }
  if (k === 'tabs') {
    if (!readonly.value) {
      hideMini()
      tabsOpen.value = true
    }
    return
  }
  if (k === 'colBreak') {
    if (!readonly.value) insertColBreak()
    return
  }
  if (k === 'secBreak') {
    if (!readonly.value && (v === 'nextPage' || v === 'continuous')) insertSectionBreak(v)
    return
  }
  if (k === 'sectionProp') {
    if (!readonly.value && word.sectionIndex > 0) {
      updateSectionProp(word.sectionIndex, JSON.parse(v))
    }
    return
  }
  if (k === 'customPaper') {
    if (readonly.value) return
    const [pw, ph] = v.split(',').map(Number)
    if (Number.isFinite(pw) && Number.isFinite(ph) && pw >= 360 && pw <= 2400 && ph >= 400 && ph <= 2400) {
      const p = word.layout
      p.w = Math.round(pw)
      p.h = Math.round(ph)
      if (p.w - p.left - p.right < 200) {
        const m = Math.max(16, Math.floor((p.w - 200) / 2))
        p.left = m
        p.right = m
      }
      if (p.h - p.top - p.bottom < 240) {
        const m = Math.max(16, Math.floor((p.h - 240) / 2))
        p.top = m
        p.bottom = m
      }
      saveLocal(true)
      nextTick(layout)
    }
    return
  }
  if (k === 'fontDialog') {
    openFontDialog()
    return
  }
  if (k === 'exportMd' || k === 'exportHtml' || k === 'exportTxt') {
    const m = toModel(view.state.doc, word.layout)
    const name = (get('name') || 'Untitled').replace(/\.(docx|md|html|txt)$/i, '')
    let content = ''
    let mime = 'text/plain;charset=utf-8'
    let ext = 'txt'
    if (k === 'exportTxt') {
      content = m.blocks.map(b=>b.runs.map(readable).join('')).join('\n')
    } else if (k === 'exportMd') {
      mime = 'text/markdown;charset=utf-8'
      ext = 'md'
      content = m.blocks
        .map((b) => {
          const inner = b.runs
            .map((r) => {
              let t = readable(r)
              if (r.bold) t = `**${t}**`
              if (r.italic) t = `*${t}*`
              if (r.strike) t = `~~${t}~~`
              if (r.link) t = `[${t}](${r.link})`
              return t
            })
            .join('')
          const st = typeof b.style === 'string' ? b.style : ''
          const hm = /^h([1-6])$/.exec(st)
          if (hm) return '#'.repeat(Number(hm[1])) + ' ' + inner
          if (b.list === 'bullet') return '- ' + inner
          if (b.list === 'number') return '1. ' + inner
          if (st === 'quote') return '> ' + inner
          return inner
        })
        .join('\n\n')
    } else {
      mime = 'text/html;charset=utf-8'
      ext = 'html'
      const esc = (s: string) =>
        s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
      const body = m.blocks
        .map((b) => {
          const st = typeof b.style === 'string' ? b.style : ''
          const tag = /^h[1-6]$/.test(st) ? st : st === 'quote' ? 'blockquote' : 'p'
          const inner = b.runs
            .map((r) => {
              if(r.math) return renderMath(r.math).innerHTML
              let t = esc(readable(r))
              if (r.bold) t = `<strong>${t}</strong>`
              if (r.italic) t = `<em>${t}</em>`
              if (r.underline) t = `<u>${t}</u>`
              if (r.strike) t = `<s>${t}</s>`
              if (r.link) t = `<a href="${esc(r.link)}">${t}</a>`
              return t
            })
            .join('')
          return `<${tag}>${inner || '<br>'}</${tag}>`
        })
        .join('\n')
      content = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>${esc(name)}</title><style>body{max-width:794px;margin:32px auto;padding:0 24px;font:14px/1.65 "Segoe UI","Microsoft YaHei",sans-serif;color:#222}blockquote{border-left:3px solid #185abd;padding:4px 12px;color:#555;background:#f7f9fc}</style></head><body>${body}</body></html>`
    }
    const a = document.createElement('a')
    a.href = URL.createObjectURL(new Blob([content], { type: mime }))
    a.download = `${name}.${ext}`
    a.click()
    setTimeout(() => URL.revokeObjectURL(a.href), 5000)
    return
  }
  if (k === 'selectCell' || k === 'selectRow') {
    const ctx=tableContext()
    if(!ctx)return
    const {s,rowIndex,rowPositions}=ctx
    tableSel.value = null
    const a=k==='selectRow'? rowPositions[rowIndex]+3 : s.selection.$from.start()
    const b=k==='selectRow'? rowPositions[rowIndex]+s.doc.child(rowIndex).nodeSize-3 : s.selection.$from.end()
    view.dispatch(s.tr.setSelection(TextSelection.create(s.doc,a,b)))
    view.focus()
    return
  }
  if (k === 'selectCol') {
    const ctx = tableContext()
    if (!ctx) return
    const { s, rowIndex, colIndex, start, end } = ctx
    const tg = buildTableGrid(s.doc, start, end)
    const relRow = rowIndex - start
    const curCell = tg.cells.find((c) => c.rowIdx === relRow && c.cellIdx === colIndex)
    const origin = curCell ? tg.grid[curCell.originRowIdx]?.[curCell.colStart] ?? curCell : undefined
    if (!origin) return
    const rect = expandTableRect(tg, 0, origin.colStart, tg.rows - 1, origin.colStart + origin.spanCols - 1)
    tableSel.value = { start, end, ...rect }
    const firstInCol = tg.grid[rect.r1]?.[rect.c1]
    if (firstInCol) {
      view.dispatch(s.tr.setSelection(TextSelection.create(s.doc, firstInCol.cellPos + 2)))
    }
    decorate()
    selection()
    view.focus()
    return
  }
  if (k === 'selectTable') {
    const ctx = tableContext()
    if (!ctx) return
    const from = ctx.rowPositions[ctx.start]
    const to = ctx.rowPositions[ctx.end] + ctx.s.doc.child(ctx.end).nodeSize
    view.dispatch(ctx.s.tr.setSelection(TextSelection.create(ctx.s.doc, from + 3, to - 3)))
    view.focus()
    return
  }
  if (k === 'sortParas') {
    if (readonly.value) return
    const s = view.state
    const items: { idx: number; node: ReturnType<typeof s.doc.child>; text: string; from: number; to: number }[] = []
    let pos = 0
    for (let i = 0; i < s.doc.childCount; i++) {
      const child = s.doc.child(i)
      const end = pos + child.nodeSize
      const overlaps =
        s.selection.empty || (end > s.selection.from && pos < s.selection.to)
      if (overlaps && child.type === schema.nodes.paragraph && child.textContent.trim()) {
        items.push({ idx: i, node: child, text: child.textContent.trim(), from: pos, to: end })
      }
      pos = end
    }
    if (items.length < 2) return
    const dir = v === 'desc' ? -1 : 1
    const sorted = [...items].sort((a, b) => a.text.localeCompare(b.text, 'zh-CN') * dir)
    const tr = s.tr
    for (let i = items.length - 1; i >= 0; i--) {
      if (items[i].node !== sorted[i].node) tr.replaceWith(items[i].from, items[i].to, sorted[i].node)
    }
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (k === 'goPage' && root.value) {
    root.value.scrollTop = (Number(v) - 1) * (word.layout.h + 24) * props.factor
    pageNumber()
    return
  }
  if (k === 'select') {
    view.focus()
    return
  }
  if (k === 'export') {
    fileMessage('save')
    return
  }
  if (k === 'import') {
    input.value?.click()
    return
  }
  if (k === 'selectAll') {
    view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, 0, view.state.doc.content.size)),
    )
    view.focus()
    return
  }
  if (k === 'showMarks') {
    word.showMarks = !word.showMarks
    return
  }
  if (k === 'painter') {
    if (readonly.value) return
    if (word.painter) {
      word.painter = null
      return
    }
    const sample: Styles = {}
    for (const key of markKeys) if (word.attrs[key]) sample[key] = word.attrs[key]
    word.painter = sample
    return
  }
  if (k === '复制' || k === '剪切' || k === '粘贴') {
    view.focus()
    try {
      if (k === '复制' || k === '剪切') {
        if (k === '剪切' && readonly.value) return
        document.execCommand(k === '复制' ? 'copy' : 'cut')
      } else if (!readonly.value) view.pasteText(await navigator.clipboard.readText())
    } catch {
      error.value = '请使用键盘快捷键访问剪贴板'
    }
    return
  }
  if (readonly.value) return
  if (k === 'pastePlain' || k === 'pasteMerge') {
    if (readonly.value) return
    view.focus()
    try {
      const txt = (await navigator.clipboard.readText()).replace(/\r\n?/g, '\n')
      if (!txt) return
      const tr = view.state.tr
      if (k === 'pasteMerge') {
        const marks = view.state.storedMarks || view.state.selection.$from.marks()
        tr.replaceSelectionWith(schema.text(txt, marks), false)
      } else {
        tr.insertText(txt)
      }
      view.dispatch(tr.setMeta('immediate', true))
    } catch {
      error.value = '请使用 Ctrl+Shift+V 粘贴纯文本'
    }
    return
  }
  if (k === 'copyMarkdown') {
    const { from, to } = view.state.selection
    if (from === to) return
    const lines: string[] = []
    view.state.doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isTextblock) return
      const start = Math.max(from, pos + 1)
      const end = Math.min(to, pos + node.nodeSize - 1)
      if (start > end) return
      let line = ''
      node.forEach((child, offset) => {
        const cStart = pos + 1 + offset
        const cEnd = cStart + child.nodeSize
        if (cEnd <= start || cStart >= end) return
        if(child.type.name==='math'||child.type.name==='cite') { line+=readable({...child.attrs,t:''});return }
        if(!child.isText)return
        let seg = child.text!.slice(Math.max(0, start - cStart), Math.min(child.text!.length, end - cStart))
        const m = child.marks.find((mk) => mk.type === schema.marks.style)
        if (m?.attrs.bold) seg = `**${seg}**`
        if (m?.attrs.italic) seg = `*${seg}*`
        if (m?.attrs.strike) seg = `~~${seg}~~`
        if (m?.attrs.link) seg = `[${seg}](${m.attrs.link})`
        line += seg
      })
      const st = node.attrs.style || ''
      const h = /^h([1-6])$/.exec(st)
      if (h) line = '#'.repeat(Number(h[1])) + ' ' + line
      else if (node.attrs.list === 'bullet') line = '- ' + line
      else if (node.attrs.list === 'number') line = '1. ' + line
      else if (st === 'quote') line = '> ' + line
      lines.push(line)
      return false
    })
    try {
      await navigator.clipboard.writeText(lines.join('\n\n'))
    } catch {
      error.value = '无法写入剪贴板'
    }
    return
  }
  if (k === 'pasteMarkdown') {
    if (readonly.value) return
    view.focus()
    try {
      const raw = (await navigator.clipboard.readText()).replace(/\r\n?/g, '\n')
      if (!raw.trim()) return
      const blocks = raw.split(/\n+/).map((line) => {
        let style = '', list = ''
        const hm = /^(#{1,6})\s+(.*)$/.exec(line)
        const bm = /^[-*+]\s+(.*)$/.exec(line)
        const nm = /^\d+\.\s+(.*)$/.exec(line)
        const qm = /^>\s+(.*)$/.exec(line)
        let body = line
        if (hm) { style = 'h' + hm[1].length; body = hm[2] }
        else if (bm) { list = 'bullet'; body = bm[1] }
        else if (nm) { list = 'number'; body = nm[1] }
        else if (qm) { style = 'quote'; body = qm[1] }
        const runs: ReturnType<typeof schema.text>[] = []
        const re = /(\*\*([^*]+)\*\*|\*([^*]+)\*|~~([^~]+)~~|\[([^\]]+)\]\((https?:\/\/[^\s)]+)\))/g
        let last = 0, match: RegExpExecArray | null
        while ((match = re.exec(body))) {
          if (match.index > last) runs.push(schema.text(body.slice(last, match.index)))
          if (match[2]) runs.push(schema.text(match[2], [schema.marks.style.create({ bold: '1' })]))
          else if (match[3]) runs.push(schema.text(match[3], [schema.marks.style.create({ italic: '1' })]))
          else if (match[4]) runs.push(schema.text(match[4], [schema.marks.style.create({ strike: '1' })]))
          else if (match[5] && match[6]) runs.push(schema.text(match[5], [schema.marks.style.create({ link: match[6], color: '#185abd', underline: '1' })]))
          last = re.lastIndex
        }
        if (last < body.length) runs.push(schema.text(body.slice(last)))
        return schema.nodes.paragraph.create({ ...(style ? { style } : {}), ...(list ? { list } : {}) }, runs)
      })
      const tr = view.state.tr
      if (blocks.length === 1 && !blocks[0].attrs.style && !blocks[0].attrs.list) {
        tr.replaceSelection(new Slice(blocks[0].content, 0, 0))
      } else {
        tr.replaceSelection(new Slice(Fragment.fromArray(blocks), 0, 0))
      }
      view.dispatch(tr.setMeta('immediate', true))
    } catch {
      error.value = '无法从剪贴板读取 Markdown'
    }
    return
  }
  if (k === 'link') {
    openLinkDialog()
    return
  }
  if (k === 'unlink') {
    removeLink()
    return
  }
  if (k === 'tableOp') {
    tableOp(v)
    return
  }
  if (k === 'resizePicture') {
    resizePicture(v)
    return
  }
  if (k === 'tableStyle' || k === 'tableOptions') {
    const ctx = tableContext()
    if (!ctx) return
    const { s, start, end, rowPositions } = ctx
    const tr = s.tr
    for (let r = start; r <= end; r++) {
      const row = s.doc.child(r)
      const isHeader = r === start
      const isLast = r === end
      const isEven = (r - start) % 2 === 0
      const shading =
        v === 'navy'
          ? isHeader
            ? '#185abd'
            : isEven
              ? '#eef4fb'
              : ''
          : v === 'header'
            ? isHeader
              ? '#d9e6f7'
              : ''
            : v === 'striped'
              ? isHeader
                ? '#e8f1fb'
                : isEven
                  ? '#f7f8fa'
                  : ''
              : v === 'academic'
                ? isHeader
                  ? '#f5f6f8'
                  : ''
                : ''
      const border = v === 'academic' && (isHeader || isLast) ? 'bottom' : ''
      let cellPos = rowPositions[r] + 1
      for (let c = 0; c < row.childCount; c++) {
        const cell = row.child(c)
        const pPos = cellPos + 1
        const pNode = cell.child(0)
        if(k==='tableOptions'){
          const emphasis=(isHeader&&v.includes('H'))||(isLast&&v.includes('T'))||
              (c===0&&v.includes('F'))||(c===row.childCount-1&&v.includes('L'))
          const band=(isEven&&v.includes('R'))||(c%2===0&&v.includes('C'))
          const color=emphasis?'#c9def6':band?'#edf4fc':''
          tr.setNodeMarkup(pPos,undefined,{...pNode.attrs,shading:color})
          if(pNode.content.size) tr.removeMark(pPos+1,pPos+1+pNode.content.size,schema.marks.color.create({v:'#ffffff'}))
          cellPos+=cell.nodeSize
          continue
        }
        tr.setNodeMarkup(pPos, undefined, { ...pNode.attrs, shading, border })
        if (v === 'navy' && isHeader && pNode.content.size) {
          tr.addMark(pPos + 1, pPos + 1 + pNode.content.size, schema.marks.bold.create())
          tr.addMark(pPos + 1, pPos + 1 + pNode.content.size, schema.marks.color.create({ v: '#ffffff' }))
        } else if (isHeader && pNode.content.size) {
          tr.removeMark(pPos + 1, pPos + 1 + pNode.content.size, schema.marks.color)
        }
        cellPos += cell.nodeSize
      }
    }
    view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (k === 'symbols') {
    symbolsOpen.value = true
    return
  }
  if (k === 'numberPages') {
    if (readonly.value) return
    const values = JSON.parse(v)
    if (word.sectionIndex > 0) {
      if (values.pageNum) word.layout.pageNum = values.pageNum
      else delete word.layout.pageNum
      if (values.pageTotal) word.layout.pageTotal = values.pageTotal
      else delete word.layout.pageTotal
      updateSectionProp(word.sectionIndex, {
        pageFormat: values.pageFormat || '',
        pageStart: values.pageStart || '',
      })
      return
    }
    for (const key of ['pageNum','pageTotal','pageFormat','pageStart'] as const) {
      if (values[key]) word.layout[key] = values[key]
      else delete word.layout[key]
    }
    saveLocal(true)
    nextTick(layout)
    return
  }
  if (k === 'pageProp') {
    const eq = v.indexOf('=')
    const pk = v.slice(0, eq) as
      | 'header'
      | 'footer'
      | 'diffFirst'
      | 'diffOddEven'
      | 'headerFirst'
      | 'footerFirst'
      | 'headerEven'
      | 'footerEven'
      | 'pageNum'
      | 'watermark'
      | 'bg'
      | 'cols'
      | 'colGap'
      | 'colRule'
      | 'tabStop'
      | 'headingNum'
      | 'citeStyle'
    const pv = v.slice(eq + 1)
    if (pv && !(pk === 'cols' && pv === '1')) word.layout[pk] = pv
    else delete word.layout[pk]
    if (pk === 'cols' && (!pv || pv === '1')) {
      delete word.layout.colRule
      delete word.layout.colGap
    }
    if(pk==='pageNum' && !pv) delete word.layout.pageTotal
    saveLocal(
      [
        'pageNum',
        'bg',
        'cols',
        'colGap',
        'colRule',
        'tabStop',
        'diffFirst',
        'diffOddEven',
        'headerFirst',
        'footerFirst',
        'headerEven',
        'footerEven',
        'headingNum',
        'citeStyle',
      ].includes(pk),
    )
    if (pk === 'headingNum') refreshOutline()
    if (pk === 'citeStyle') nextTick(paintCitations)
    nextTick(layout)
    return
  }
  if (k === 'draw') {
    drawOpen.value = true
    return
  }
  if (k === 'multilist') {
    const s = view.state,
      attrs = s.selection.$from.parent.attrs
    if (attrs.list !== 'number') {
      format('list', 'number')
      return
    }
    const cur = Number(attrs.indent || 0)
    const next = cur >= 48 ? 0 : cur + 24
    format('indent', String(next - cur))
    return
  }
  if (k === 'toc') {
    const s=view.state
    if(s.selection.$from.depth!==1){error.value='请在表格外插入目录';return}
    const atom=schema.nodes.paper.create({paper:JSON.stringify(['toc','3','dots','1','1'])})
    view.dispatch(s.tr.insert(s.selection.$from.before(),schema.nodes.paragraph.create(null,atom)).setMeta('immediate',true).scrollIntoView())
    view.focus()
    return
  }
  if (k === 'tof') {
    const s = view.state
    if (s.selection.$from.depth !== 1) {
      error.value = '请在表格外插入图表目录'
      return
    }
    openPaper('tof')
    return
  }
  if(k==='modifyStyle'){openPaper('style',-1,v||(/^(?:h[1-6]|cs_[a-z0-9]{1,12})$/.test(word.attrs.style)?word.attrs.style:'h1'));return}
  if(k==='noteOptions'){openPaper('noteOptions');return}
  if(k==='insertField'){openPaper('field');return}
  if(k==='toggleFieldCodes'){word.showFieldCodes=!word.showFieldCodes;nextTick(layout);return}
  if(k==='toggleFieldShading'){word.fieldShading=word.fieldShading==='always'?'never':'always';nextTick(layout);return}
  if(k==='crossRef'||k==='caption'){openPaper(k==='crossRef'?'ref':'caption');return}
  if(k==='updateFields'){updateAllFields();return}
  if (k === 'listStart') {
    if (readonly.value) return
    const s = view.state
    const tr = s.tr
    const startStr = /^[1-9]\d{0,3}$/.test(v) ? v : ''
    let applied = false
    s.doc.nodesBetween(s.selection.from, s.selection.to, (node, pos) => {
      if (!node.isTextblock || applied) return
      tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        style: '',
        list: 'number',
        listStart: startStr,
      })
      applied = true
    })
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (k === 'listPreset') {
    const s = view.state
    const tr = s.tr
    if (!v || v === 'none') {
      s.doc.nodesBetween(s.selection.from, s.selection.to, (node, pos) => {
        if (node.isTextblock)
          tr.setNodeMarkup(pos, undefined, { ...node.attrs, list: '', listStyle: '', listStart: '' })
      })
    } else {
      const [kind, ls] = v.split(':')
      s.doc.nodesBetween(s.selection.from, s.selection.to, (node, pos) => {
        if (node.isTextblock)
          tr.setNodeMarkup(pos, undefined, {
            ...node.attrs,
            list: kind,
            listStyle: ls && ls !== 'disc' && ls !== 'decimal' ? ls : '',
            ...(kind !== 'number' ? { listStart: '' } : {}),
          })
      })
    }
    if (tr.docChanged) view.dispatch(tr.setMeta('immediate', true))
    view.focus()
    return
  }
  if (k === 'blankPage') {
    const s = view.state
    const pos = s.selection.$from.after()
    const tr = s.tr.insert(pos, [
      schema.nodes.paragraph.create({ break: '1' }),
      schema.nodes.paragraph.create(),
    ])
    tr.setSelection(TextSelection.create(tr.doc, pos + 1))
    view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
    view.focus()
    return
  }
  if (k === 'endnote') {
    openPaper('endnote')
    return
  }
  if(k==='footnote'){openPaper('note');return}
  if (k === 'pageMargins') {
    const [t, b, l, r] = v.split(',').map(Number)
    if ([t, b, l, r].every((n) => Number.isFinite(n) && n >= 16 && n <= 240)) {
      Object.assign(word.layout, { top: t, bottom: b, left: l, right: r })
      saveLocal(true)
      nextTick(layout)
    }
    return
  }
  if (k === 'case') {
    transformCase(v)
    return
  }
  if (k === 'pageBreak') {
    insertBreak()
    return
  }
  if (k === 'insertText') {
    if (v) view.dispatch(view.state.tr.insertText(v).setMeta('immediate', true).scrollIntoView())
    view.focus()
    return
  }
  if (k === 'date') {
    const str = new Date().toLocaleDateString('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' })
    view.dispatch(view.state.tr.insertText(str).setMeta('immediate', true).scrollIntoView())
    view.focus()
    return
  }
  if (k === 'hr') {
    const s = view.state
    if (s.selection.$from.depth > 1) {
      error.value = '请在表格外插入分隔线'
      return
    }
    const pos = s.selection.$from.after()
    const tr = s.tr.insert(pos, [
      schema.nodes.paragraph.create({ border: 'bottom' }),
      schema.nodes.paragraph.create(),
    ])
    tr.setSelection(TextSelection.create(tr.doc, pos + 3))
    view.dispatch(tr.setMeta('immediate', true).scrollIntoView())
    view.focus()
    return
  }
  if (k === 'table') {
    const [r, c] = (v || '3x3').split('x').map(Number)
    insertTable(r || 3, c || 3)
    return
  }
  if (k.startsWith('table:')) {
    tableOp(k.slice(6))
    return
  }
  if (k === 'pictureWidth') {
    resizePicture(v)
    return
  }
  if (k === 'delPicture') {
    const s = view.state
    if (s.selection instanceof NodeSelection && s.selection.node.type.name === 'picture') {
      view.dispatch(s.tr.deleteSelection().setMeta('immediate', true))
      view.focus()
    }
    return
  }
  if (k === 'picture') {
    image.value?.click()
    return
  }
  if (k === 'margin' || k === 'orientation' || k === 'paper') {
    const p = word.layout
    if (k === 'margin')
      Object.assign(
        p,
        v === 'normal'
          ? { left: 96, right: 96, top: 96, bottom: 96 }
          : { left: 48, right: 48, top: 48, bottom: 48 },
      )
    if (k === 'orientation') Object.assign(p, { w: p.h, h: p.w })
    if (k === 'paper') {
      const dims: Record<string, [number, number]> = {
        A4: [794, 1123],
        A3: [1123, 1587],
        A5: [559, 794],
        Letter: [816, 1056],
        Legal: [816, 1344],
        Executive: [696, 1008],
        B5: [665, 945],
      }
      const d = dims[v] || dims.A4
      Object.assign(p, { w: d[0], h: d[1] })
    }
    saveLocal(true)
    nextTick(layout)
    return
  }
  format(k, v)
}
function command(k: string) {
  return () => {
    if (!readonly.value) format(k, word.attrs[k] === '1' ? '' : '1')
    return true
  }
}
function enter() {
  const s = view.state
  if (s.selection.$from.depth > 1) {
    view.dispatch(s.tr.replaceSelectionWith(schema.nodes.br.create()))
    return true
  }
  if (s.selection.$from.parent.attrs.list && !s.selection.$from.parent.content.size) {
    format('list', s.selection.$from.parent.attrs.list)
    return true
  }
  return splitBlock(s, (tr) => {
    const p = tr.selection.$from
    if (p.parent.isTextblock)
      tr.setNodeMarkup(p.before(), undefined, {
        ...p.parent.attrs,
        break: '',
        colBreak: '',
        secBreak: '',
        listStart: '',
        border: '',
        style: p.parent.attrs.style?.startsWith('h') ? '' : p.parent.attrs.style,
      })
    view.dispatch(tr)
  })
}
function fileResult(event: Event) {
  const m = (event as CustomEvent).detail
  if (m.type === 'preview') preview.value = m
  else if (m.type === 'fileError') error.value = m.message
  else if (m.type === 'download') {
    const bytes = Uint8Array.from(atob(m.data), (c) => c.charCodeAt(0))
    const a = document.createElement('a')
    a.download = m.name.replace(/\.docx$/i, '') + '.docx'
    a.href = URL.createObjectURL(
      new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }),
    )
    a.click()
    setTimeout(() => URL.revokeObjectURL(a.href), 10000)
  }
}
function importDoc() {
  const p = preview.value
  if (!p) return
  if (p.base !== (state.value.rev.body || 0) || p.epoch !== state.value.epoch || pending.value) {
    error.value = '原稿有新修改，请重新导入'
    preview.value = undefined
    return
  }
  edit('body', plain(p.model), encodeModel(p.model), filename.slice(0, 105) + ' · ' + p.hash)
  flush('body')
  preview.value = undefined
}
function upload(el: HTMLInputElement, picture = false) {
  const file = el.files?.[0]
  el.value = ''
  if (!file) return
  if (file.size > (picture ? 240000 : 6000000)) {
    error.value = picture ? '请选用小于 240 KB 的 PNG 或 JPEG' : '文件超过 6 MB，原稿未修改'
    return
  }
  const reader = new FileReader()
  reader.onload = () => {
    const data = String(reader.result)
    if (picture) {
      if (!/^data:image\/(png|jpeg);base64,/.test(data)) {
        error.value = '仅支持 PNG、JPEG'
        return
      }
      if (!readonly.value)
        view.dispatch(
          view.state.tr
            .replaceSelectionWith(schema.nodes.picture.create({ img: data, width: '300' }))
            .setMeta('immediate', true),
        )
    } else {
      filename = file.name
      fileMessage('open', data.split(',')[1])
    }
  }
  reader.readAsDataURL(file)
}
function insertDrawing(dataUrl: string, w: number) {
  if (readonly.value || !view || view.isDestroyed) return
  view.dispatch(
    view.state.tr
      .replaceSelectionWith(schema.nodes.picture.create({ img: dataUrl, width: String(w) }))
      .setMeta('immediate', true),
  )
  view.focus()
}
function openContextMenu(e: MouseEvent) {
  if (!view || view.isDestroyed) return
  hideMini()
  const targetEl = e.target as HTMLElement | null
  const field=targetEl?.closest<HTMLElement>('.paper-field')
  if(field && !field.classList.contains('paper-caption')){
    const pos=Number(field.dataset.pos)
    const items:MenuItem[]=[]
    const base=view.state.doc
    const item=(label:string,action:string,edit=false)=>items.push({
      label,disabled:edit&&readonly.value,run:()=>{
        if(base!==view.state.doc){error.value='文档已更新，请重新选择';return}
        paperAction(action,pos)
      }
    })
    if(field.classList.contains('paper-toc')){
      item('更新目录','tocUpdate')
      item('目录设置…','tocSettings',true)
      item('删除目录','tocDelete',true)
    }else if(field.classList.contains('paper-tof')){
      item('更新图表目录','tocUpdate')
      item('图表目录设置…','tofSettings',true)
      item('删除图表目录','tocDelete',true)
    }else if(field.classList.contains('paper-bookmark'))item('管理书签…','bookmark')
    else if(field.classList.contains('paper-note'))item(readonly.value?'查看脚注':'编辑脚注…','note')
    else if(field.classList.contains('paper-endnote'))item(readonly.value?'查看尾注':'编辑尾注…','endnote')
    else if(view.state.doc.nodeAt(pos)?.type.name==='paper'&&JSON.parse(view.state.doc.nodeAt(pos)!.attrs.paper)[0]==='field'){
      const fdata=JSON.parse(view.state.doc.nodeAt(pos)!.attrs.paper)
      item('更新域','tocUpdate')
      item('编辑域…','field',true)
      item(fdata[4]==='1'?'解锁域':'锁定域',fdata[4]==='1'?'fieldUnlock':'fieldLock',true)
      item('解除域链接（转为纯文本）','fieldUnlink',true)
    }else{
      item('更新域','tocUpdate')
      item('编辑交叉引用…','ref',true)
      item('解除域链接（转为纯文本）','fieldUnlink',true)
    }
    ctxMenu.value={x:e.clientX,y:e.clientY,items}
    return
  }
  const isImg = targetEl?.tagName === 'IMG'
  if (isImg) {
    const pos = view.posAtDOM(targetEl, 0)
    try {
      view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
    } catch {}
  } else {
    const hit = view.posAtCoords({ left: e.clientX, top: e.clientY })
    if (
      hit &&
      (view.state.selection.empty || hit.pos < view.state.selection.from || hit.pos > view.state.selection.to)
    ) {
      try {
        view.dispatch(view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(hit.pos))))
      } catch {}
    }
  }
  selection()
  const ro = readonly.value
  const hasSel = !view.state.selection.empty
  const linkChildren: MenuItem[] = [
    {
      label: word.activeLink ? '编辑链接…' : '插入链接…',
      icon: Link2,
      shortcut: 'Ctrl+K',
      disabled: ro,
      run: openLinkDialog,
    },
    ...(word.activeLink
      ? [
          { label: '打开链接', run: openActiveLink },
          { label: '取消链接', disabled: ro, danger: true, run: removeLink },
        ]
      : []),
  ]
  const items: MenuItem[] = []
  if (word.inPicture) {
    items.push(
      { label: '复制', icon: Copy, shortcut: 'Ctrl+C', run: () => run('复制') },
      { divider: true },
      {
        label: '环绕文字',
        disabled: ro,
        children: [
          { label: '嵌入型', active: word.pictureWrap === '', run: () => run('pictureWrap', '') },
          { label: '四周型左对齐', active: word.pictureWrap === 'left', run: () => run('pictureWrap', 'left') },
          { label: '四周型右对齐', active: word.pictureWrap === 'right', run: () => run('pictureWrap', 'right') },
          { label: '衬于文字下方', active: word.pictureWrap === 'behind', run: () => run('pictureWrap', 'behind') },
          { label: '浮于文字上方', active: word.pictureWrap === 'front', run: () => run('pictureWrap', 'front') },
          { label: '上下型', active: word.pictureWrap === 'block', run: () => run('pictureWrap', 'block') },
        ],
      },
      {
        label: '调整图片大小',
        icon: Scaling,
        disabled: ro,
        children: [
          { label: '放大图片 (+40px)', run: () => resizePicture('+40') },
          { label: '缩小图片 (-40px)', run: () => resizePicture('-40') },
          { divider: true },
          { label: '设为 300px 宽度', run: () => resizePicture('300') },
          { label: '设为 480px 宽度', run: () => resizePicture('480') },
        ],
      },
      { label: '重置图片', disabled: ro, run: () => run('resetPicture') },
      { label: '替换文字…', disabled: ro, run: () => run('alt') },
      {
        label: '图片属性…',
        icon: ImageIcon,
        run: () => {
          panel.value = '图片属性'
        },
      },
      { divider: true },
      { label: '删除图片', icon: Trash2, accent: 'danger', disabled: ro, danger: true, run: () => run('delPicture') },
    )
  } else if (word.inTable) {
    items.push(
      { label: '剪切', icon: Scissors, shortcut: 'Ctrl+X', disabled: ro || !hasSel, run: () => run('剪切') },
      { label: '复制', icon: Copy, shortcut: 'Ctrl+C', disabled: !hasSel, run: () => run('复制') },
      { label: '粘贴', icon: Clipboard, accent: 'paste', shortcut: 'Ctrl+V', disabled: ro, run: () => run('粘贴') },
      {
        label: '仅粘贴文本',
        icon: ClipboardType,
        accent: 'paste',
        shortcut: 'Ctrl+Shift+V',
        disabled: ro,
        run: () => run('pastePlain'),
      },
      { divider: true },
      {
        label: '插入',
        icon: Plus,
        disabled: ro,
        children: [
          { label: '在上方插入行', run: () => tableOp('rowAbove') },
          { label: '在下方插入行', run: () => tableOp('rowBelow') },
          { label: '在左侧插入列', run: () => tableOp('colLeft') },
          { label: '在右侧插入列', run: () => tableOp('colRight') },
        ],
      },
      {
        label: '删除',
        icon: Minus,
        disabled: ro,
        children: [
          { label: '删除单元格…', run: () => tableOp('openDeleteCell') },
          { divider: true },
          { label: '删除当前行', run: () => tableOp('delRow') },
          { label: '删除当前列', run: () => tableOp('delCol') },
          { label: '删除整个表格', danger: true, run: () => tableOp('delTable') },
        ],
      },
      {
        label: '选择整列',
        run: () => run('selectCol'),
      },
      {
        label: '合并单元格',
        disabled: ro || (!word.canMerge && !word.hasTableRectSel),
        run: () => tableOp('merge'),
      },
      {
        label: '向下合并',
        disabled: ro || !word.canMergeDown,
        run: () => tableOp('mergeDown'),
      },
      {
        label: '拆分单元格…',
        disabled: ro,
        run: () => tableOp('openSplit'),
      },
      {
        label: '单元格对齐',
        icon: Rows3,
        disabled: ro,
        children: [
          { label: '左对齐', run: () => format('align', 'left') },
          { label: '居中', run: () => format('align', 'center') },
          { label: '右对齐', run: () => format('align', 'right') },
        ],
      },
      { label: '段落选项', icon: AlignLeft, run: openParagraph },
      { divider: true },
      { label: '链接', icon: Link2, children: linkChildren },
      {
        label: '新建批注',
        icon: MessageSquarePlus,
        accent: 'comment',
        shortcut: 'Ctrl+Alt+M',
        disabled: actor.value.role === 'view',
        run: () => {
          panel.value = '讨论'
        },
      },
    )
  } else {
    items.push(
      { label: '剪切', icon: Scissors, shortcut: 'Ctrl+X', disabled: ro || !hasSel, run: () => run('剪切') },
      { label: '复制', icon: Copy, shortcut: 'Ctrl+C', disabled: !hasSel, run: () => run('复制') },
      { label: '复制为 Markdown', icon: FileCode2, disabled: !hasSel, run: () => run('copyMarkdown') },
      { label: '粘贴', icon: Clipboard, accent: 'paste', shortcut: 'Ctrl+V', disabled: ro, run: () => run('粘贴') },
      {
        label: '仅粘贴文本',
        icon: ClipboardType,
        accent: 'paste',
        shortcut: 'Ctrl+Shift+V',
        disabled: ro,
        run: () => run('pastePlain'),
      },
      {
        label: '粘贴(合并格式)',
        icon: ClipboardPaste,
        accent: 'merge',
        disabled: ro,
        run: () => run('pasteMerge'),
      },
      {
        label: '从 Markdown 粘贴',
        icon: FileCode2,
        accent: 'merge',
        disabled: ro,
        run: () => run('pasteMarkdown'),
      },
      { divider: true },
      {
        label: '字体与格式',
        icon: Type,
        disabled: ro,
        children: [
          {
            label: '加粗',
            icon: Bold,
            shortcut: 'Ctrl+B',
            active: word.attrs.bold === '1',
            run: () => format('bold', word.attrs.bold === '1' ? '' : '1'),
          },
          {
            label: '斜体',
            icon: Italic,
            shortcut: 'Ctrl+I',
            active: word.attrs.italic === '1',
            run: () => format('italic', word.attrs.italic === '1' ? '' : '1'),
          },
          {
            label: '下划线',
            icon: Underline,
            shortcut: 'Ctrl+U',
            active: word.attrs.underline === '1',
            run: () => format('underline', word.attrs.underline === '1' ? '' : '1'),
          },
          { divider: true },
          { label: '格式刷', icon: PaintRoller, active: !!word.painter, run: () => run('painter') },
          { label: '清除格式', icon: Eraser, run: () => format('reset', '') },
          { divider: true },
          { label: '段落升序 (A→Z)', run: () => run('sortParas', 'asc') },
          { label: '段落降序 (Z→A)', run: () => run('sortParas', 'desc') },
          {
            label: '全选',
            icon: BoxSelect,
            shortcut: 'Ctrl+A',
            run: () => run('selectAll'),
          },
        ],
      },
      { label: '字体…', icon: Type, shortcut: 'Ctrl+D', disabled: ro, run: openFontDialog },
      { label: '段落选项', icon: AlignLeft, run: openParagraph },
      {
        label: '查找与替换',
        icon: Search,
        shortcut: 'Ctrl+H',
        run: () => {
          word.nav = '查找'
        },
      },
      { divider: true },
      { label: '链接', icon: Link2, children: linkChildren },
      {
        label: '新建批注',
        icon: MessageSquarePlus,
        accent: 'comment',
        shortcut: 'Ctrl+Alt+M',
        disabled: actor.value.role === 'view',
        run: () => {
          panel.value = '讨论'
        },
      },
    )
  }
  ctxMenu.value = { x: e.clientX, y: e.clientY, items }
}
const pageObserver = new ResizeObserver(() => {
  if (root.value) word.workspaceWidth = root.value.clientWidth
  positionLink()
})
onMounted(() => {
  pageObserver.observe(root.value!)
  document.addEventListener('pointerdown', outsideMini, true)
  window.addEventListener('resize', hideMini)
  word.suggestSelection = (start,end,text) => {
    if(readonly.value || !view || view.isDestroyed || start>=end || !text) return false
    const s=view.state
    const body=plain(toModel(s.doc,word.layout))
    if(body!==get('body'))return false
    const map=offsets(s.doc)
    const chars=[...body]
    const from=map.pos(chars.slice(0,start).join('').length)
    const to=map.pos(chars.slice(0,end).join('').length)
    if(!s.doc.resolve(from).sameParent(s.doc.resolve(to))) return false
    const next=toModel(s.tr.insertText(text,from,to).doc,word.layout)
    send('suggest',{target:'body',base:state.value.rev.body||0,value:plain(next),rich:encodeModel(next)})
    return true
  }
  word.run = run
  word.select = select
  word.replace = replaceText
  const init = model()
  word.layout = { ...init.page }
  view = new EditorView(root.value!.querySelector('.writing')!, {
    nodeViews:{paper:paperDOM},
    state: EditorState.create({
      schema,
      doc: fromModel(init),
      plugins: [
        keymap({
          'Mod-Alt-f':()=>{if(!readonly.value)openPaper('note');return true},
          F9:()=>{updateAllFields();return true},
          'Alt-F9':()=>{word.showFieldCodes=!word.showFieldCodes;nextTick(layout);return true},
          'Alt-=': () => { openInsertTool('math'); return true },
          'Mod-b': command('bold'),
          'Mod-l': paragraphShortcut('align', 'left'),
          'Mod-r': paragraphShortcut('align', 'right'),
          'Mod-e': paragraphShortcut('align', 'center'),
          'Mod-j': paragraphShortcut('align', 'justify'),
          'Mod-1': paragraphShortcut('line', '1'),
          'Mod-2': paragraphShortcut('line', '2'),
          'Mod-5': paragraphShortcut('line', '1.5'),
          'Mod-Alt-1': paragraphShortcut('style', 'h1'),
          'Mod-Alt-2': paragraphShortcut('style', 'h2'),
          'Mod-Alt-3': paragraphShortcut('style', 'h3'),
          'Mod-Alt-0': paragraphShortcut('style', ''),
          'Shift-Mod-l': paragraphShortcut('list', 'bullet'),
          'Mod-Space': () => {
            if (!readonly.value) format('reset', '')
            return true
          },
          'Mod-Alt-m': () => {
            if (!readonly.value) panel.value = '讨论'
            return true
          },
          'Mod-i': command('italic'),
          'Mod-u': command('underline'),
          'Mod-g': () => {
            word.nav = '查找'
            return true
          },
          'Mod-d': () => {
            if (!readonly.value) openFontDialog()
            return true
          },
          'Mod-k': () => {
            openLinkDialog()
            return true
          },
          'Shift-Mod-v': () => {
            run('pastePlain')
            return true
          },
          'Mod-Enter': () => {
            if (!readonly.value) insertBreak()
            return true
          },
          'Shift-Enter': () => {
            if (!readonly.value) view.dispatch(view.state.tr.replaceSelectionWith(schema.nodes.br.create()))
            return true
          },
          Enter: () => !readonly.value && enter(),
          Backspace: () => {
            const s = view.state,
              $f = s.selection.$from
            if (!readonly.value && s.selection.empty && $f.parentOffset === 0 && $f.parent.attrs.list) {
              format('list', $f.parent.attrs.list)
              return true
            }
            return false
          },
          Tab: () => {
            if (moveCell(1)) return true
            if (!readonly.value && view.state.selection.$from.parent.attrs.list) {
              format('indent', '24')
              return true
            }
            return false
          },
          'Shift-Tab': () => {
            if (moveCell(-1)) return true
            if (!readonly.value && view.state.selection.$from.parent.attrs.list) {
              format('indent', '-24')
              return true
            }
            return false
          },
          Escape: () => {
            if (picAction) {
              cancelPicAction()
              return true
            }
            if (word.painter) {
              word.painter = null
              return true
            }
            return false
          },
          'Mod-z': () => {
            undo()
            return true
          },
          'Shift-Mod-z': () => {
            undo(true)
            return true
          },
          'Mod-y': () => {
            undo(true)
            return true
          },
        }),
        keymap(baseKeymap),
      ],
    }),
    attributes: { 'aria-label': '正文', role: 'textbox', spellcheck: 'false' },
    editable: () => !readonly.value,
    decorations: cursorDecorations,
    handleDoubleClickOn(v,_pos,node,pos) {
      if (readonly.value || !['math','cite'].includes(node.type.name)) return false
      v.dispatch(v.state.tr.setSelection(NodeSelection.create(v.state.doc,pos)))
      openInsertTool(node.type.name)
      return true
    },
    handleTextInput(v, from, to, text) {
      if (readonly.value || text !== ' ' || v.composing || from !== to) return false
      const $f = v.state.doc.resolve(from)
      if ($f.depth !== 1 || $f.parent.type !== schema.nodes.paragraph) return false
      const before = $f.parent.textBetween(0, $f.parentOffset, '\n', '\ufffc')
      const blockStart = $f.before()
      let patch: Styles | null = null
      if (before === '-' || before === '*') patch = { list: 'bullet', listStyle: '' }
      else if (before === '1.') patch = { list: 'number', listStyle: '' }
      else if (before === '#') patch = { style: 'h1' }
      else if (before === '##') patch = { style: 'h2' }
      else if (before === '###') patch = { style: 'h3' }
      else if (before === '>') patch = { style: 'quote' }
      if (!patch) return false
      const tr = v.state.tr
        .delete(blockStart + 1, from)
        .setNodeMarkup(blockStart, undefined, { ...$f.parent.attrs, ...patch })
      v.dispatch(tr.setMeta('immediate', true))
      return true
    },
    transformPastedText: (t) => t.replace(/\r\n?/g, '\n').replace(/[\x00-\x08\x0b-\x1f\ufffe\uffff]/g, ''),
    handleDOMEvents: {
      focus: () => {
        focus('body')
        selection()
        return false
      },
      click: (_, event) => {
        const anchor = (event.target as HTMLElement)?.closest('a.word-link')
        if (!anchor || event.ctrlKey || event.metaKey) return false
        event.preventDefault()
        dismissedLink = ''
        if (view.state.selection.empty) {
          const pos = view.posAtDOM(anchor, 0)
          const end = view.posAtDOM(anchor, anchor.childNodes.length)
          // Include one-character links, where neither boundary inherits a mark.
          const cursor = Math.min(end, Math.max(pos, view.state.selection.from))
          word.activeLink = anchor.getAttribute('href') || ''
          if (cursor !== view.state.selection.from) {
            view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, cursor)))
            word.activeLink = anchor.getAttribute('href') || ''
          }
        }
        positionLink()
        return true
      },
      keydown: (_, event) => {
        if (event.key === 'Escape') dismissLink()
        hideMini()
        return false
      },
      mouseup: (_, event) => {
        const cmtEl = (event.target as HTMLElement | null)?.closest?.('[data-comment-seq]') as HTMLElement | null
        if (cmtEl?.dataset.commentSeq && actor.value.role !== 'view') {
          word.activeComment = Number(cmtEl.dataset.commentSeq)
          panel.value = '讨论'
          decorate()
        }
        const revEl = (event.target as HTMLElement | null)?.closest?.('[data-rev-seq]') as HTMLElement | null
        if (revEl?.dataset.revSeq) {
          word.activeRevision = Number(revEl.dataset.revSeq)
          if (word.workspaceWidth < 1020) panel.value = '修订'
          decorate()
        }
        if (word.painter) setTimeout(applyPainter, 0)
        else if (event.button === 0) setTimeout(showMini, 0)
        return false
      },
      compositionstart: () => {
        finishComposition()
        composing ??= {
          doc: view.state.doc,
          base: drafts.body?.base ?? state.value.rev.body ?? 0,
          epoch: state.value.epoch,
        }
        return false
      },
      compositionend: () => {
        setTimeout(finishComposition, 30)
        return false
      },
    },
    dispatchTransaction(tr) {
      if (tr.docChanged && readonly.value) return
      if(tr.docChanged&&paperSession.value)paperStale.value=true
      if(tr.docChanged){
        const seen=new Set<string>()
        const seenBmNames=new Set<string>()
        const dupBmPos:number[]=[]
        tr.doc.descendants((n,pos)=>{
          if(n.type.name==='paper'){
            const data=JSON.parse(n.attrs.paper)
            if(data[0]==='note'||data[0]==='endnote'||data[0]==='caption'||data[0]==='bookmark'){
              if(data[0]==='bookmark'){
                const bmKey=String(data[2]||'').toLowerCase()
                if(seenBmNames.has(bmKey)){dupBmPos.push(pos);return}
                seenBmNames.add(bmKey)
              }
              if(seen.has(data[1])){
                data[1]=identity()
                tr.setNodeMarkup(pos,undefined,{paper:JSON.stringify(data)})
              }
              seen.add(data[1])
            }
          }
          if(n.attrs.anchor){
            if(seen.has(n.attrs.anchor))tr.setNodeMarkup(pos,undefined,{...n.attrs,anchor:''})
            seen.add(n.attrs.anchor)
          }
        })
        for(let i=dupBmPos.length-1;i>=0;i--)tr.delete(dupBmPos[i],dupBmPos[i]+1)
      }
      if (insertTool.value && (tr.docChanged || !tr.selection.eq(view.state.selection))) toolStale.value=true
      const next = view.state.apply(tr)
      if (tr.docChanged) gaps = []
      view.updateState(next)
      if (tr.docChanged && !composing && !view.composing) saveLocal(tr.getMeta('immediate'))
      if (tr.docChanged) refreshOutline()
      selection()
      if (tr.docChanged) layout()
    },
  })
  window.addEventListener('word-file', fileResult)
  root.value?.addEventListener('load', layout, true)
  window.addEventListener('resize', layout)
  window.addEventListener('pointermove', moveRulerDrag)
  window.addEventListener('pointerup', endRulerDrag)
  root.value?.addEventListener('pointerdown', onTablePointerDown)
  window.addEventListener('pointermove', onTablePointerMove)
  window.addEventListener('pointerup', onTablePointerUp)
  window.addEventListener('pointermove', movePicAction)
  window.addEventListener('pointerup', endPicAction)
  window.addEventListener('blur', cancelPicAction)
  window.addEventListener('keydown', onPicEsc)
  refreshOutline()
  selection()
  nextTick(layout)
})
watch([() => state.value.epoch, rich, () => get('body'), () => !drafts.body], () => {
  if (!drafts.body) sync()
})
watch(readonly, (r) => {
  if (r) cancelPicAction()
  view?.setProps({ editable: () => !readonly.value })
})
watch(members, decorate)
watch(
  () => [
    word.search.query,
    word.search.caseSensitive,
    word.search.wholeWord,
    word.search.useRegex,
    word.search.inSelection,
    word.search.activeIndex,
    word.markup,
    word.showInsDel,
    word.showFmt,
    word.hiddenReviewers,
    word.balloonMode,
    word.activeRevision,
    word.activeComment,
    word.workspaceWidth,
    state.value.trackLocked,
    state.value.threads,
    state.value.suggestions,
  ],
  () => {
    if (state.value.trackLocked && actor.value.role !== 'view' && mode.value !== '建议') {
      mode.value = '建议'
      word.trackScope = 'all'
    }
    if (
      pendingAdvanceRev &&
      !pendingBodyRevs.value.some((e) => e.seq === pendingAdvanceRev)
    ) {
      pendingAdvanceRev = 0
      const next = pendingBodyRevs.value[0]
      word.activeRevision = next ? next.seq : 0
      if (next) focusRevision(next.seq)
    }
    decorate()
    nextTick(refreshRevBubbles)
  },
  { deep: true },
)
watch(
  () => word.showMarks,
  () => nextTick(layout),
)
watch(
  () => props.factor,
  (z, previous) => {
    const y = (root.value?.scrollTop || 0) / previous
    nextTick(() => {
      if (root.value) root.value.scrollTop = y * z
      layout()
    })
  },
)
onBeforeUnmount(() => {
  pageObserver.disconnect()
  cancelAnimationFrame(linkFrame)
  word.activeLink = ''
  document.removeEventListener('pointerdown', outsideMini, true)
  window.removeEventListener('resize', hideMini)
  cancelAnimationFrame(frame)
  root.value?.removeEventListener('load', layout, true)
  window.removeEventListener('resize', layout)
  window.removeEventListener('pointermove', moveRulerDrag)
  window.removeEventListener('pointerup', endRulerDrag)
  root.value?.removeEventListener('pointerdown', onTablePointerDown)
  window.removeEventListener('pointermove', onTablePointerMove)
  window.removeEventListener('pointerup', onTablePointerUp)
  window.removeEventListener('pointermove', movePicAction)
  window.removeEventListener('pointerup', endPicAction)
  window.removeEventListener('blur', cancelPicAction)
  window.removeEventListener('keydown', onPicEsc)
  window.removeEventListener('word-file', fileResult)
  view.destroy()
})
</script>
<template>
  <div
    class="document"
    ref="root"
    @scroll="
      () => {
        hideMini()
        positionLink()
        pageNumber()
      }
    "
    @click.self="view.focus()"
    @contextmenu.prevent="openContextMenu"
  >
    <PaperTools
      v-if="paperSession"
      :key="paperSession.pos + ':' + paperSession.kind"
      :kind="paperSession.kind"
      :initial="paperSession.initial"
      :targets="paperSession.targets"
      :stale="paperStale"
      @close="closePaper"
      @save="commitPaper"
      @remove="commitPaper([], true)"
      @navigate="
        (p) => {
          if (paperSession?.kind === 'bookmark') {
            gotoPaper(p)
            closePaper()
          } else {
            openPaper(paperSession?.kind === 'endnote' ? 'endnote' : 'note', p)
          }
        }
      "
    />
    <ParagraphDialog
      v-if="paragraphDraft"
      :initial="paragraphDraft"
      :in-table="word.inTable"
      :stale="paragraphStale"
      @apply="applyParagraph"
      @open-tabs="paragraphDraft = undefined; tabsOpen = true"
      @close="closeParagraph"
    />
    <TabsDialog
      v-if="tabsOpen"
      :initial-tabs="word.attrs.tabs || ''"
      :default-stop-px="Number(word.layout.tabStop || 48)"
      @apply="applyTabs"
      @close="tabsOpen = false; view.focus()"
    />
    <FontDialog
      v-if="fontDialog"
      :initial="fontDialog"
      @apply="applyFontDialog"
      @close="fontDialog = null"
    />
    <SplitCellDialog
      v-if="splitDialog"
      :default-cols="splitDialog.defaultCols"
      :default-rows="splitDialog.defaultRows"
      :max-cols="splitDialog.maxCols"
      @apply="applySplit"
      @close="splitDialog = null; view.focus()"
    />
    <DeleteCellDialog
      v-if="deleteCellDialog"
      @apply="applyDeleteCell"
      @close="deleteCellDialog = false; view.focus()"
    />
    <Teleport to="body">
      <div
        v-if="mini && !readonly"
        class="selection-tools"
        role="toolbar"
        aria-label="选区工具"
        :style="{ left: mini.x + 'px', top: mini.y + 'px' }"
        @mousedown.prevent
        @keydown.esc="hideMini"
      >
        <button
          v-for="[key, label, icon] in miniCommands"
          :key="key"
          :aria-label="label"
          :aria-pressed="key === 'fill' ? !!word.attrs.fill : word.attrs[key] === '1'"
          @click="miniAction(key)"
        >
          <component :is="icon" />
        </button>
      </div>
    </Teleport>
    <input
      ref="input"
      hidden
      type="file"
      accept=".docx"
      @change="upload($event.target as HTMLInputElement)"
    />
    <input
      ref="image"
      hidden
      type="file"
      accept="image/png,image/jpeg"
      @change="upload($event.target as HTMLInputElement, true)"
    />
    <div v-if="word.activeLink && !linkDialog" ref="linkTools" class="context-bar link-tools" role="toolbar"
      aria-label="超链接工具" @mousedown.prevent @keydown.esc="dismissLink(); view.focus()">
      <a :href="word.activeLink" target="_blank" rel="noopener noreferrer" class="link-preview">{{
        word.activeLink
      }}</a>
      <button @click="openActiveLink">打开</button>
      <button aria-label="复制链接" @click="copyActiveLink">{{ linkCopied ? '已复制' : '复制' }}</button>
      <button v-if="!readonly" @click="openLinkDialog">编辑</button>
      <button v-if="!readonly" class="danger" @click="removeLink">移除</button>
    </div>
    <div
      class="paper-area word-pages"
      :class="{ continuous: !word.separatePages, 'has-bubbles': revBubbles.length > 0 }"
      :style="pageStyle"
    >
      <div v-if="ruler" class="measure" title="拖动滑块调整左右页边距，双击打开页面设置" @dblclick="panel = '页面属性'">
        <div class="ticks">
          <span v-for="i in Math.floor(page.w / 38)">{{ Math.abs(i - 4) || '' }}</span>
        </div>
        <i title="拖动调整左边距" @pointerdown.stop="startRulerDrag($event, 'left')"></i>
        <b title="拖动调整右边距" @pointerdown.stop="startRulerDrag($event, 'right')"></b>
      </div>
      <div class="paper" :style="{ '--paper-color': page.bg || undefined }" @click.self="view.focus()">
        <button
          v-if="tableHandle && word.inTable && !readonly"
          class="table-select-handle"
          title="全选表格"
          aria-label="全选表格"
          :style="{ top: tableHandle.top + 'px', left: tableHandle.left + 'px' }"
          @mousedown.prevent
          @click.stop="run('selectTable')"
          @contextmenu.prevent.stop="openContextMenu"
        >
          ✥
        </button>
        <div
          v-if="rulerDrag"
          class="ruler-guide"
          :style="rulerDrag.side === 'left' ? { left: rulerDrag.current + 'px' } : { right: rulerDrag.current + 'px' }"
        ></div>
        <div v-if="behindPics.length" class="behind-pic-chips" aria-label="底层图片选择">
          <button
            v-for="bp in behindPics"
            :key="bp.pos"
            type="button"
            @mousedown.prevent
            @click.stop="selectPictureAt(bp.pos)"
          >
            {{ bp.label }}
          </button>
        </div>
        <div
          v-if="picOverlay && word.inPicture && !readonly"
          class="pic-overlay"
          :class="{ floating: picOverlay.floating, dragging: picDragging }"
          :style="{
            left: picOverlay.left + 'px',
            top: picOverlay.top + 'px',
            width: picOverlay.width + 'px',
            height: picOverlay.height + 'px',
            transform: picOverlay.rot ? `rotate(${picOverlay.rot}deg)` : undefined,
          }"
          @pointerdown="picOverlay.floating && startPicAction($event, 'move')"
        >
          <span class="pic-rot-stem"></span>
          <button
            type="button"
            class="pic-rot-handle"
            aria-label="旋转图片"
            title="拖动旋转图片（按住 Shift 以 15° 对齐）"
            @pointerdown.stop="startPicAction($event, 'rot')"
          >
            ↻
          </button>
          <span
            v-for="dir in ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']"
            :key="dir"
            class="pic-handle"
            :class="dir"
            :aria-label="'缩放手柄 ' + dir"
            @pointerdown.stop="startPicAction($event, dir)"
          ></span>
          <span v-if="picOverlay.hud" class="pic-hud">{{ picOverlay.hud }}</span>
        </div>
        <div
          v-for="n in word.pages"
          :key="n"
          class="page-furniture"
          :style="{ top: (n - 1) * (page.h + 24) + 'px' }"
        >
          <div v-if="paperNotes.some(x=>x.page===n)" class="page-notes" :style="{maxHeight:(page.h-page.top-page.bottom)*0.42+'px'}">
            <button v-for="x in paperNotes.filter(x=>x.kind!=='endnote'&&x.page===n)" :key="'fn-'+x.pos" class="paper-note-box" @click="gotoPaper(x.pos);openPaper('note',x.pos)">{{x.num}}　{{x.text}}</button>
            <template v-if="n===word.pages && paperNotes.some(x=>x.kind==='endnote')">
              <div class="page-endnotes-head">尾注</div>
              <button v-for="x in paperNotes.filter(x=>x.kind==='endnote')" :key="'en-'+x.pos" class="paper-note-box paper-endnote-box" @click="gotoPaper(x.pos);openPaper('endnote',x.pos)">{{x.num}}　{{x.text}}</button>
            </template>
          </div>
          <div v-if="page.watermark" class="page-watermark" aria-hidden="true">{{ page.watermark }}</div>
          <template v-for="edge in (['top','bottom'] as const)" :key="edge">
            <div v-if="(edge==='top' ? pageHeader(n) : pageFooter(n)) || showPageNum(n, edge)"
              :class="edge==='top' ? 'page-header-strip' : 'page-footer-strip'"
              :title="edge==='top' ? '双击编辑页眉' : '双击编辑页脚与页码'"
              @dblclick.stop="panel = '页面属性'">
              <span>{{ edge==='top' ? pageHeader(n) : pageFooter(n) }}</span>
              <span v-if="showPageNum(n, edge)" class="page-folio" :class="page.pageNum">{{ pageLabel(page,n,word.pages,pageSections) }}</span>
            </div>
          </template>
        </div>
        <div
          @click.capture="handlePaperClick"
          @keydown.enter.capture="($event.target as HTMLElement).closest('.paper-field') && ($event.target as HTMLElement).click()"
          class="writing"
          :class="{
            'show-marks': word.showMarks,
            'painter-active': !!word.painter,
            'cols-2': page.cols === '2',
            'cols-3': page.cols === '3',
            'cols-left': page.cols === 'left',
            'cols-right': page.cols === 'right',
            'col-rule': page.colRule === '1',
          }"
        ></div>
        <aside v-if="revBubbles.length" class="revision-bubbles" aria-label="修订气泡">
          <article
            v-for="b in revBubbles"
            :key="b.entry.seq"
            class="rev-bubble"
            :class="{ active: word.activeRevision === b.entry.seq }"
            :style="{ top: b.top + 'px' }"
            @click.stop="focusRevision(b.entry.seq)"
          >
            <header>
              <strong>{{ b.entry.name }}</strong>
              <small>{{ b.timeLabel }}</small>
            </header>
            <div v-if="b.stale" class="rev-stale">原文已变化（过期建议）</div>
            <div v-if="b.entry.formatting" class="change-note">{{ b.entry.formatting }}</div>
            <div v-if="b.removed || b.inserted" class="rev-diff">
              <del v-if="b.removed">{{ b.removed.slice(0, 60) }}</del>
              <ins v-if="b.inserted">{{ b.inserted.slice(0, 60) }}</ins>
            </div>
            <footer v-if="!readonly">
              <button
                v-if="!b.isSelf"
                type="button"
                class="accept"
                :disabled="!b.canAccept || !!pending"
                @click.stop="decideRevision(b.entry, 'accept', true)"
              >
                采纳
              </button>
              <button
                type="button"
                :disabled="!!pending"
                @click.stop="decideRevision(b.entry, 'reject', true)"
              >
                {{ b.isSelf ? '撤回' : '拒绝' }}
              </button>
            </footer>
          </article>
        </aside>
      </div>
    </div>
    <div class="vertical" v-if="ruler">
      <span v-for="i in 28">{{ Math.abs(i - 3) || '' }}</span>
    </div>
    <div v-if="transferring" class="notice">正在处理 DOCX…</div>
    <div v-if="preview" class="import-backdrop" @click.self="preview = undefined">
      <section class="import-dialog" role="dialog" aria-label="导入 DOCX">
        <h2>导入 DOCX</h2>
        <b>{{ filename }}</b>
        <p>
          {{ preview.model.blocks.length }} 个段落或单元格 · {{ plain(preview.model).length }} 字符<template
            v-if="preview.comments"
          >
            · {{ preview.comments }} 条批注</template
          >
        </p>
        <blockquote>{{ plain(preview.model).slice(0, 220) }}</blockquote>
        <p>
          将{{
            mode === '建议' ? '提出全文替换建议' : '替换当前协作正文并保留历史'
          }}。服务器会归档原件。本人直接导入后正文未变时导出原件，含原有元数据和外部引用。其他情况下重新生成，可能丢失自定义样式、复杂版式和不支持的对象。
        </p>
        <p v-for="msg in preview.warnings" class="warning">{{ msg }}</p>
        <footer>
          <button @click="preview = undefined">取消</button
          ><button class="primary" :disabled="readonly || !!pending || !online" @click="importDoc">
            确认导入
          </button>
        </footer>
      </section>
    </div>
    <ContextMenu
      v-if="ctxMenu"
      :x="ctxMenu.x"
      :y="ctxMenu.y"
      :items="ctxMenu.items"
      @close="ctxMenu = null"
    />
    <InsertTools v-if="insertTool" :key="insertTool" :tool="insertTool" :initial="initialTool" :sources="toolSources"
      :stale="toolStale" @close="insertTool=''; view.focus()" @apply="applyTool" />
    <DrawPad v-if="drawOpen" @close="drawOpen = false" @insert="insertDrawing" />
    <div v-if="linkDialog" class="import-backdrop" @click.self="linkDialog = null">
      <section class="import-dialog" role="dialog" aria-label="插入或编辑超链接">
        <h2>插入超链接</h2>
        <label class="dlg-field">显示文字<input v-model="linkDialog.text" placeholder="链接文本" /></label>
        <label class="dlg-field"
          >链接地址<input
            v-model="linkDialog.url"
            placeholder="https://example.com"
            @keydown.enter="commitLink"
        /></label>
        <footer>
          <button @click="linkDialog = null">取消</button
          ><button class="primary" @click="commitLink">确定</button>
        </footer>
      </section>
    </div>
    <div v-if="symbolsOpen" class="import-backdrop" @click.self="symbolsOpen = false">
      <section class="import-dialog" role="dialog" aria-label="插入特殊符号">
        <h2>特殊符号</h2>
        <div v-for="g in symbolGroups" :key="g.name" class="sym-group">
          <b>{{ g.name }}</b>
          <div class="sym-grid">
            <button v-for="ch in g.items" :key="ch" @click="insertSymbol(ch)">{{ ch }}</button>
          </div>
        </div>
        <footer><button @click="symbolsOpen = false">关闭</button></footer>
      </section>
    </div>
  </div>
</template>
