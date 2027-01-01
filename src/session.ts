import { computed, reactive, ref, watch } from 'vue'
export type Person = {
  name: string
  avatar?: string
  id: string
  role: string
  target?: string
  cursor?: [number, number, number]
}
export type Entry = {
  formatting?: string
  source?: string
  originalHash?: string
  changes?: { target: string; before: string; after: string }[]
  artifact?: string
  oldWord?: string
  newWord?: string
  change?: { start: number; removed: string; inserted: string }
  epoch: number
  anchor?: { start: number; end: number; quote: string; lost?: boolean }
  seq: number
  actor: string
  name: string
  kind: string
  target: string
  stamp: number
  ref: number
  base?: number
  text?: string
  before?: string
  after?: string
  authorName?: string
  content: number
  op: string
  resolved?: boolean
  replies?: Entry[]
  status?: string
  by?: string
}
type State = {
  values: Record<string, string>
  rev: Record<string, number>
  seq: number
  content: number
  epoch: number
  threads?: Record<string, Entry>
  suggestions?: Record<string, Entry>
  trackLocked?: boolean
  review?: { seq: number; status: string; author: string; name: string; by: string }
}
type Action = {
  rich?: string
  source?: string
  ops?: { target: string; value: string }[]
  start?: number
  end?: number
  kind: string
  target?: string
  value?: string
  base?: number
  ref?: number
  op: string
  epoch: number
}
type Draft = {
  suggest?: boolean
  rich?: string
  source?: string
  value: string
  base: number
  epoch: number
  blocked?: boolean
}
export const state = ref<State>({ values: {}, rev: {}, seq: 0, content: 0, epoch: 1 })
export const actor = ref<Person>({ id: '', name: '', role: 'view' }),
  members = ref<Person[]>([]),
  events = ref<Entry[]>([])
export const fmt = ref(location.pathname.split('/').pop() || 'docx'),
  team = ref(''),
  target = ref('body')
export const online = ref(false),
  denied = ref(false),
  error = ref(''),
  panel = ref(''),
  mode = ref('编辑')
export const readonly = computed(() => actor.value.role === 'view' || mode.value === '查看')
export const drafts = reactive<Record<string, Draft>>({})
const queue = reactive<Action[]>([])
export const pending = computed(() => queue.length + Object.keys(drafts).length)
export const saved = computed(() =>
  denied.value
    ? '无访问权限'
    : !online.value
      ? '连接中…'
      : pending.value
        ? '未同步 ' + pending.value
        : '已保存',
)
export const get = (key: string) => drafts[key]?.value ?? state.value.values[key] ?? ''
const timers = new Map<string, number>()
let ws: WebSocket
export const more = ref(false)
export function older() {
  if (online.value && events.value.length) ws.send(JSON.stringify({ before: events.value.at(-1)?.seq }))
}
let stopped = false
let inFlight = ''
let acknowledged = 0
export function send(kind: string, fields: Partial<Action> = {}) {
  if (actor.value.role === 'view' || denied.value) return
  queue.push({ kind, epoch: state.value.epoch, op: crypto.randomUUID(), ...fields })
  pump()
}
function pump() {
  if (online.value && !inFlight && queue.length && ws.readyState === 1) {
    const cmd = queue[0]
    inFlight = cmd.op
    ws.send(JSON.stringify(cmd))
  }
}
export function edit(
  key: string,
  value: string,
  rich?: string,
  source?: string,
  origin?: { base: number; epoch: number },
) {
  if (readonly.value) return
  const d = drafts[key] ?? {
    base: state.value.rev[key] || 0,
    epoch: state.value.epoch,
    value,
    suggest: mode.value === '建议',
    ...origin,
  }
  drafts[key] = { ...d, value, rich, source: source || drafts[key]?.source }
  clearTimeout(timers.get(key))
  timers.set(
    key,
    window.setTimeout(() => flush(key), 350),
  )
}
export function flush(key: string) {
  const d = drafts[key]
  if (!d || d.blocked || queue.some((a) => a.target === key)) return
  if (
    !d.source &&
    (!d.rich || d.rich === state.value.values._word) &&
    (d.value === state.value.values[key] || (!d.value && !state.value.values[key]))
  ) {
    delete drafts[key]
    return
  }
  send(d.suggest ? 'suggest' : 'set', {
    target: key,
    value: d.value,
    rich: d.rich,
    source: d.source,
    base: d.base,
    epoch: d.epoch,
  })
}
export function save() {
  Object.keys(drafts).forEach(flush)
}
export function setValue(key: string, value: string) {
  if (!readonly.value && get(key) !== value)
    send(mode.value === '建议' ? 'suggest' : 'set', { target: key, value, base: state.value.rev[key] || 0 })
}
export function batchValues(ops: { target: string; value: string }[], label = '') {
  if (readonly.value || !ops.length) return
  if (mode.value === '建议') {
    error.value = '批量操作暂不支持建议模式，未修改正文'
    return
  }
  if (ops.length > 250) {
    error.value = '批量操作超过 250 项，未提交任何修改'
    return
  }
  send('batch', { ops, value: label, base: state.value.content })
}
let cursorTimeout = 0
export function cursor(el: { selectionStart: number; selectionEnd: number }) {
  clearTimeout(cursorTimeout)
  cursorTimeout = window.setTimeout(() => {
    if (
      online.value &&
      target.value === 'body' &&
      !drafts.body &&
      ws.readyState === 1 &&
      document.activeElement?.classList.contains('ProseMirror')
    )
      ws.send(
        JSON.stringify({
          focus: 'body',
          cursor: [el.selectionStart, el.selectionEnd, state.value.rev.body || 0],
        }),
      )
  }, 90)
}
export function focus(key: string) {
  target.value = key
  if (online.value && ws.readyState === 1) ws.send(JSON.stringify({ focus: key }))
}
export const transferring = ref(false)
export function fileMessage(file: 'open' | 'save', data?: string) {
  if (!online.value || pending.value || transferring.value || ws.readyState !== 1) {
    error.value = '请等待同步完成后重试'
    return
  }
  transferring.value = true
  ws.send(JSON.stringify({ file, data }))
}
function connect() {
  const id = location.pathname.split('/').pop()
  const role = new URLSearchParams(location.search).get('as') || 'owner'
  ws = new WebSocket(
    (location.protocol === 'https:' ? 'wss://' : 'ws://') +
      location.host +
      '/api/office/ws/' +
      id +
      '?as=' +
      encodeURIComponent(role),
  )
  ws.onmessage = ({ data }) => {
    const m = JSON.parse(data)
    if (m.members) members.value = m.members
    if (['preview', 'xlsxPreview', 'pptxPreview', 'download', 'fileError'].includes(m.type)) {
      transferring.value = false
      window.dispatchEvent(new CustomEvent('word-file', { detail: m }))
      return
    }
    if (m.type === 'history') {
      const seen = new Set(events.value.map((e) => e.seq))
      events.value.push(...m.events.filter((e: Entry) => !seen.has(e.seq)))
      more.value = m.events.length === 40
      return
    }
    if (m.type === 'ack' && m.op === inFlight) acknowledged = m.seq
    if (m.type === 'error' && m.op === inFlight) {
      const a = queue.shift()!
      inFlight = ''
      acknowledged = 0
      error.value = m.message
      if (a.target && drafts[a.target]) drafts[a.target].blocked = true
      pump()
    }
    if (m.type !== 'sync') return
    const first = !online.value
    if (first && actor.value.id && (actor.value.id !== m.actor.id || actor.value.role !== m.actor.role)) {
      stopped = true
      ws.close(4403)
      return
    }
    if (
      actor.value.id &&
      state.value.epoch !== m.state.epoch &&
      !(queue[0]?.kind === 'restore' && acknowledged === m.state.seq) &&
      (queue.length || Object.keys(drafts).length)
    ) {
      inFlight = ''
      acknowledged = 0
      queue.splice(0)
      Object.values(drafts).forEach((d) => (d.blocked = true))
      error.value = '权限或版本已变化，已停止自动提交'
    }
    actor.value = m.actor
    team.value = m.team
    fmt.value = m.fmt
    if (first && !state.value.seq && target.value === 'body')
      target.value = m.fmt === 'xlsx' ? 'A1' : m.fmt === 'pptx' ? 'title:1' : 'body'
    state.value = m.state
    if (first || m.events.length === 40) {
      events.value = m.events
      more.value = m.events.length === 40
    } else events.value = [...m.events, ...events.value]
    online.value = true
    document.title = get('name') + '.' + m.fmt + ' · Core Office'
    if (acknowledged && acknowledged <= m.state.seq && queue.length) {
      const a = queue.shift()!
      const key = a.target
      if (key && drafts[key] && ['set', 'suggest'].includes(a.kind)) {
        const d = drafts[key]
        if (d.value === a.value && d.rich === a.rich) delete drafts[key]
        else if (
          m.state.rev[key] === acknowledged &&
          m.state.values[key] === a.value &&
          (!a.rich || m.state.values._word === a.rich)
        ) {
          d.base = acknowledged
          d.source = undefined
        } else {
          d.blocked = true
          error.value = '同步期间出现新修改，请确认草稿'
        }
        if (a.kind === 'suggest') panel.value = '修订'
      }
      inFlight = ''
      acknowledged = 0
      if (key) flush(key)
    }
    if (first) focus(target.value)
    pump()
  }
  ws.onclose = (e) => {
    transferring.value = false
    online.value = false
    inFlight = ''
    acknowledged = 0
    if ([4401, 4403, 1008].includes(e.code)) {
      denied.value = true
      stopped = true
      state.value = { values: {}, rev: {}, seq: 0, content: 0, epoch: 1 }
      events.value = []
      queue.splice(0)
      Object.keys(drafts).forEach((k) => delete drafts[k])
    }
    if (!stopped) setTimeout(connect, 1200)
  }
}
// Reconstruct only the authenticated member's history. Undo and redo each
// become a new event; their original events are never edited or re-attributed.
const stacks = computed(() => {
  const back: Entry[] = []
  const forward: Entry[] = []
  for (const e of [...events.value].reverse()) {
    if (e.epoch !== state.value.epoch || e.target === 'slides') continue
    if (!['set', 'batch', 'undo', 'redo', 'accept'].includes(e.kind)) continue
    if (e.actor !== actor.value.id || e.kind === 'accept') {
      if (e.target !== 'body') {
        for (let i = back.length - 1; i >= 0; i--) if (back[i].target === e.target) back.splice(i, 1)
        for (let i = forward.length - 1; i >= 0; i--) if (forward[i].target === e.target) forward.splice(i, 1)
      } else if (e.kind === 'accept') {
        for (let i = forward.length - 1; i >= 0; i--) if (forward[i].target === 'body') forward.splice(i, 1)
      }
      continue
    }
    if (e.kind === 'set' || e.kind === 'batch') {
      back.push(e)
      forward.length = 0
    } else if (e.kind === 'undo') {
      if (back.at(-1)?.seq === e.ref) back.pop()
      forward.push(e)
    } else if (e.kind === 'redo') {
      if (forward.at(-1)?.seq === e.ref) forward.pop()
      back.push(e)
    }
  }
  return { back, forward }
})
export const undoable = computed(() => stacks.value.back.at(-1))
export const redoable = computed(() => stacks.value.forward.at(-1))
export function undo(redo = false) {
  if (readonly.value) return
  if (!redo && !queue.length) {
    const key = Object.keys(drafts).find((k) => !drafts[k].blocked)
    if (key) {
      clearTimeout(timers.get(key))
      delete drafts[key]
      return
    }
  }
  const e = redo ? redoable.value : undoable.value
  if (e && !pending.value) send(redo ? 'redo' : 'undo', { ref: e.seq })
}
watch(mode, () => {
  if (mode.value === '建议') panel.value = '修订'
})
window.addEventListener('beforeunload', (e) => {
  if (pending.value) e.preventDefault()
})
connect()
