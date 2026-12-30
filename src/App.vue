<script setup lang="ts">
import { computed, nextTick, ref, watch, onMounted, onBeforeUnmount } from 'vue'
import {
  Save,
  Printer,
  Undo2,
  Redo2,
  Ellipsis,
  FolderOpen,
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
  Link,
  FilePenLine,
  ChevronDown,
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
  save,
  saved,
  mode,
  pending,
  undo,
  undoable,
  redoable,
  drafts,
  cursor,
} from './session'
import Review from './Review.vue'
import Ribbon from './Ribbon.vue'
const tab = ref('开始'),
  zoom = ref(100),
  ruler = ref(true),
  thumbs = ref(true),
  slide = ref(1),
  query = ref(''),
  editingCell = ref(''),
  presenting = ref(false)
const sheet = computed(() => fmt.value === 'xlsx'),
  ppt = computed(() => fmt.value === 'pptx')
const tabs = computed(() => [
  '文件',
  '开始',
  '插入',
  '绘图',
  ...(sheet.value ? ['布局', '公式', '数据'] : ppt.value ? ['设计', '切换', '动画'] : ['布局', '引用']),
  '协作',
  '视图',
])
const columns = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('')
const slides = computed(() => Number(get('slides') || 1))
const remote = computed(() => members.value.filter((m) => m.id !== actor.value.id))
const visibleCursors = computed(() =>
  remote.value.filter((m) => m.cursor && m.cursor[2] === (state.value.rev.body || 0) && !drafts.body),
)
const memberList = computed(() => [...new Map(members.value.map((m) => [m.id, m])).values()])
const currentDraft = computed(() => Object.keys(drafts).find((k) => drafts[k].blocked))
const body = ref<HTMLTextAreaElement>(),
  scroll = ref<HTMLElement>(),
  stage = ref<HTMLElement>()
const documentLink = location.origin + location.pathname
const position = (s?: string) =>
  s === 'body'
    ? '正文'
    : s?.replace('subtitle:', '副标题 ').replace('title:', '标题 ').replace('notes:', '备注 ') || '在线'
const width = ref(900),
  height = ref(500)
const factor = computed(() => zoom.value / 100)
const scale = computed(() => Math.min((width.value - 24) / 960, (height.value - 26) / 540) * factor.value)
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
const selected = computed(() => target.value)
const footerText = computed(() =>
  ppt.value
    ? '幻灯片第' + slide.value + '张，共' + slides.value + '张'
    : get('body').length
      ? '连续草稿'
      : '第1页共1页',
)
function style(key: string) {
  const p = (s: string) => get(key + '@' + s)
  return {
    fontWeight: p('bold') ? 'bold' : 'normal',
    fontStyle: p('italic') ? 'italic' : 'normal',
    textDecoration: [p('underline') ? 'underline' : '', p('strike') ? 'line-through' : ''].join(' '),
    fontFamily: p('font') || undefined,
    fontSize: p('size') ? p('size') + 'pt' : undefined,
    color: p('color') || undefined,
    backgroundColor: p('fill') || undefined,
    textAlign: (p('align') || undefined) as 'left' | undefined,
  }
}
function field(e: Event) {
  return (e.target as HTMLInputElement).value
}
function type(e: Event, key: string) {
  if ((e as InputEvent).isComposing) return
  edit(key, field(e))
}
function adjust() {
  if (body.value) {
    body.value.style.height = 'auto'
    body.value.style.height = Math.max(895, body.value.scrollHeight) + 'px'
  }
}
watch(
  () => get('body'),
  () => nextTick(adjust),
)
watch(slides, (count) => {
  if (slide.value > count) slide.value = count
})
function selectSlide(i: number) {
  slide.value = i
  focus('title:' + i)
}
function jump(key: string) {
  if (sheet.value) {
    editingCell.value = ''
    document.getElementById(key)?.scrollIntoView({ block: 'nearest', inline: 'nearest' })
  } else if (ppt.value && key.includes(':')) slide.value = Number(key.split(':')[1])
  else body.value?.focus()
}
function selectCell(key: string) {
  editingCell.value = ''
  focus(key)
  nextTick(() => document.getElementById(key)?.focus({ preventScroll: true }))
}
function move(dx: number, dy: number) {
  const c = selected.value
  const key =
    columns[Math.max(0, Math.min(25, columns.indexOf(c[0]) + dx))] +
    Math.max(1, Math.min(100, Number(c.slice(1)) + dy))
  selectCell(key)
  jump(key)
}
function cellKey(e: KeyboardEvent) {
  if (e.isComposing || e.ctrlKey || e.metaKey) return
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
      )
    } else if (!readonly.value) {
      if (e.key === 'Delete' || e.key === 'Backspace') edit(selected.value, '')
      else if (e.key === 'F2' || e.key.length === 1) {
        e.preventDefault()
        openCell()
        if (e.key.length === 1) edit(selected.value, e.key)
      }
    }
  }
}
function openCell() {
  if (!readonly.value) {
    editingCell.value = selected.value
    nextTick(() => document.querySelector<HTMLInputElement>('.cell input')?.focus())
  }
}
function display(key: string) {
  const raw = get(key),
    m = /^=SUM\(([A-Z])(\d+):\1(\d+)\)$/i.exec(raw)
  if (!m || +m[2] < 1 || +m[3] > 100 || +m[3] < +m[2]) return raw
  let total = 0
  for (let i = +m[2]; i <= +m[3]; i++) {
    const v = get(m[1].toUpperCase() + i)
    if (v.startsWith('=')) return raw
    total += Number(v) || 0
  }
  return String(total)
}
async function action(k: string) {
  const key = target.value
  if (k === '复制' || k === '剪切' || k === '粘贴') {
    const el =
      key === 'body' ? body.value : document.querySelector<HTMLTextAreaElement>('.slide textarea:focus')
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
  if (k === '查找') panel.value = '查找'
  if (k === '团队') location.assign('/t/' + team.value)
  if (k === '打印') window.print()
  if (k === '标尺') ruler.value = !ruler.value
  if (k === '还原') zoom.value = 100
  if (k === '放大' || k === '缩小')
    zoom.value = Math.max(30, Math.min(220, zoom.value + (k === '放大' ? 10 : -10)))
  if (k === '新幻灯片' && slides.value < 100) {
    setValue('slides', String(slides.value + 1))
    watch(slides, (i) => selectSlide(i), { once: true })
  }
  if (k === '文本框') stage.value?.querySelector('textarea')?.focus()
  if (k === '求和') {
    const n = Number(key.slice(1))
    if (n > 1) edit(key, '=SUM(' + key[0] + '1:' + key[0] + (n - 1) + ')')
    else error.value = '请在数据下方的单元格求和'
  }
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
    presenting.value = true
    stage.value?.requestFullscreen?.().catch(() => {})
  }
}
function hotkey(e: KeyboardEvent) {
  if (e.isComposing) return
  if (e.key === 'Escape') {
    panel.value = ''
    editingCell.value = ''
    presenting.value = false
    if (document.fullscreenElement) document.exitFullscreen()
  }
  if (presenting.value && ['ArrowLeft', 'ArrowRight', ' '].includes(e.key))
    selectSlide(Math.max(1, Math.min(slides.value, slide.value + (e.key === 'ArrowLeft' ? -1 : 1))))
  if (e.ctrlKey || e.metaKey) {
    const k = e.key.toLowerCase()
    if (k === 's') {
      e.preventDefault()
      save()
    }
    if (k === 'f') {
      e.preventDefault()
      panel.value = '查找'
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
  if (!document.fullscreenElement) presenting.value = false
}
const observer = new ResizeObserver(([e]) => {
  width.value = e.contentRect.width
  height.value = e.contentRect.height
})
watch(stage, (el) => {
  observer.disconnect()
  if (el) observer.observe(el)
})
onMounted(() => {
  window.addEventListener('keydown', hotkey)
  document.addEventListener('fullscreenchange', fullscreen)
  adjust()
})
onBeforeUnmount(() => {
  observer.disconnect()
  window.removeEventListener('keydown', hotkey)
  document.removeEventListener('fullscreenchange', fullscreen)
})
const results = computed(() =>
  Object.keys(state.value.values).filter(
    (k) => !k.includes('@') && k !== 'name' && k !== 'slides' && query.value && get(k).includes(query.value),
  ),
)
function locate(k: string) {
  focus(k)
  jump(k)
  if (k === 'body') {
    const i = get(k).indexOf(query.value)
    body.value?.setSelectionRange(i, i + query.value.length)
  }
}
function rename() {
  const s = prompt('文件名', get('name'))
  if (s?.trim()) setValue('name', s.trim())
}
</script>
<template>
  <div v-if="denied" class="denied">
    当前会话已失效或权限发生变化。<button
      @click="($event.target as HTMLElement).ownerDocument.location.reload()"
    >
      重新验证
    </button>
  </div>
  <main v-else :class="fmt">
    <div class="bar">
      <div class="quick">
        <button title="保存" :disabled="!pending" @click="save"><Save /></button
        ><button title="打印" @click="action('打印')"><Printer /></button
        ><button title="撤销" :disabled="!undoable || !!pending || readonly" @click="undo()"><Undo2 /></button
        ><button title="重做" :disabled="!redoable || !!pending || readonly" @click="undo(true)">
          <Redo2 /></button
        ><button v-if="ppt" title="放映" @click="action('放映')"><Presentation /></button
        ><button title="文件菜单" @click="tab = '文件'"><Ellipsis /></button>
      </div>
      <button class="filename" title="重命名" :disabled="readonly" @click="rename">
        {{ get('name') || 'Untitled' }}.{{ fmt }}
      </button>
      <div class="people">
        <span class="save" :title="'团队草稿 r' + state.content">{{ saved }}</span><button
          v-for="m in memberList.slice(0, 4)"
          :title="m.name + ' · ' + (m.target || '在线')"
          @click="panel = '成员'"
        >
          {{ m.name[0] }}</button
        ><button title="共享" @click="panel = '成员'"><Link /></button>
      </div>
    </div>
    <nav>
      <div class="tabs">
        <button
          v-for="t in tabs"
          :class="{ chosen: tab === t }"
          :disabled="!['开始', '文件', '插入', '协作', '视图'].includes(t)"
          @click="tab = t"
        >
          {{ t }}
        </button>
      </div>
      <label v-if="actor.role !== 'view'" class="mode"
        ><Pencil /><select aria-label="编辑模式" v-model="mode" :disabled="!!pending">
          <option>编辑</option>
          <option>建议</option>
          <option>查看</option>
        </select></label
      ><span v-else>只读</span> <button title="文件" @click="tab = '文件'"><FolderOpen /></button
      ><button title="查找" @click="panel = '查找'"><Search /></button>
    </nav>
    <Ribbon :tab="tab" @action="action" />
    <div class="work">
      <div class="rail left">
        <button title="查找" @click="panel = panel === '查找' ? '' : '查找'"><Search /></button
        ><button v-if="ppt" title="缩略图" :class="{ on: thumbs }" @click="thumbs = !thumbs">
          <PanelsTopLeft /></button
        ><button
          title="讨论"
          :disabled="actor.role === 'view'"
          @click="panel = panel === '讨论' ? '' : '讨论'"
        >
          <MessageSquare /></button
        ><button
          title="历史"
          :disabled="actor.role === 'view'"
          @click="panel = panel === '历史' ? '' : '历史'"
        >
          <History /></button
        ><button title="信息" @click="panel = '信息'"><Info /></button>
      </div>
      <div v-if="sheet" class="grid-wrap">
        <div class="formula">
          <input
            aria-label="单元格名称"
            :value="selected"
            @change="
              (e) => {
                const v = field(e).toUpperCase()
                if (/^[A-Z]([1-9]\d?|100)$/.test(v)) {
                  selectCell(v)
                  jump(v)
                }
              }
            "
          /><ChevronDown /><i>fx</i
          ><input
            aria-label="公式栏"
            :readonly="readonly"
            :value="get(selected)"
            @input="type($event, selected)"
            @compositionend="edit(selected, field($event))"
            @keydown.enter="($event as KeyboardEvent).isComposing || move(0, 1)"
          /><ChevronDown />
        </div>
        <div class="grid" ref="scroll" :style="{ zoom: factor }">
          <table>
            <thead>
              <tr>
                <th>◢</th>
                <th v-for="c in columns" :class="{ marked: selected[0] === c }">{{ c }}</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="r in 100" :key="r">
                <th :class="{ marked: selected.slice(1) === String(r) }">{{ r }}</th>
                <td
                  v-for="c in columns"
                  :key="c"
                  :id="c + r"
                  :tabindex="selected === c + r ? 0 : -1"
                  class="cell"
                  :class="{ selected: selected === c + r, remote: remote.some((m) => m.target === c + r) }"
                  :style="style(c + r)"
                  @click="editingCell === c + r || selectCell(c + r)"
                  @dblclick="openCell"
                  @keydown="cellKey"
                >
                  <input
                    v-if="editingCell === c + r && !readonly"
                    :value="get(c + r)"
                    @input="type($event, c + r)"
                    @compositionend="edit(c + r, field($event))"
                    @blur="flush(c + r)"
                  /><span v-else>{{ display(c + r) }}</span>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
      <template v-else-if="ppt">
        <div v-if="thumbs" class="thumbs">
          <button v-for="i in slides" :class="{ selected: slide === i }" @click="selectSlide(i)">
            <span>{{ i }}</span>
            <div>
              <b>{{ get('title:' + i) }}</b><small>{{ get('subtitle:' + i) }}</small>
            </div>
          </button>
        </div>
        <div class="deck">
          <div class="stage" ref="stage" :class="{ showing: presenting }">
            <div class="slide" :style="{ zoom: Math.max(0.1, scale) }">
              <textarea
                v-for="k in ['title', 'subtitle']"
                :key="k + slide"
                :aria-label="k === 'title' ? '幻灯片标题' : '幻灯片副标题'"
                :placeholder="presenting ? '' : k === 'title' ? '幻灯片标题' : '幻灯片副标题'"
                :readonly="readonly || presenting"
                :class="k"
                :style="style(k + ':' + slide)"
                :value="get(k + ':' + slide)"
                @focus="focus(k + ':' + slide)"
                @input="type($event, k + ':' + slide)"
                @compositionend="edit(k + ':' + slide, field($event))"
              ></textarea>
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
      <div v-else class="document" ref="scroll" @click.self="body?.focus()">
        <div class="paper-area" :style="{ zoom: factor }">
          <div class="measure" v-if="ruler">
            <div class="ticks">
              <span v-for="i in 19">{{ Math.abs(i - 4) || '' }}</span>
            </div>
            <i></i><b></b>
          </div>
          <div class="paper" @click="body?.focus()">
            <div class="writing">
              <textarea
                ref="body"
                @click="cursor(body!)"
                @select="cursor(body!)"
                @keyup="cursor(body!)"
                aria-label="正文"
                :style="style('body')"
                :readonly="readonly"
                :value="get('body')"
                @focus="focus('body')"
                @input="type($event, 'body')"
                @compositionend="edit('body', field($event))"
                spellcheck="false"
              ></textarea>
              <div
                v-for="(m, i) in visibleCursors"
                :key="m.id + i"
                aria-hidden="true"
                class="cursor-layer"
                :style="{
                  ...style('body'),
                  color: 'transparent',
                  background: 'none',
                  '--peer': ['#9a46c1', '#12766c', '#c04c43'][i % 3],
                }"
              >
                {{ get('body').slice(0, m.cursor![0])
                }}<mark>{{ get('body').slice(m.cursor![0], m.cursor![1]) }}</mark
                ><i
                  ><b>{{ m.name }}</b></i
                >{{ get('body').slice(m.cursor![1]) }}
              </div>
            </div>
          </div>
        </div>
        <div class="vertical" v-if="ruler">
          <span v-for="i in 28">{{ Math.abs(i - 3) || '' }}</span>
        </div>
      </div>
      <div class="rail right">
        <button v-for="icon in sheet ? [Table2] : ppt ? [PanelsTopLeft] : [Pilcrow, Table2]" disabled>
          <component :is="icon" />
        </button>
        <button v-for="icon in [Image, Shapes, ChartColumn, FileText]" disabled>
          <component :is="icon" />
        </button>
        <button title="修订" :disabled="actor.role === 'view'" @click="panel = '修订'">
          <FilePenLine />
        </button>
        <button title="AI 助手" @click="panel = panel === 'AI 助手' ? '' : 'AI 助手'"><Sparkles /></button>
      </div>
      <Review v-if="['历史', '讨论', '修订'].includes(panel) && actor.role !== 'view'" @jump="jump" />
      <aside v-else-if="panel" class="review auxiliary">
        <header>
          {{ panel }}<button @click="panel = ''"><X /></button>
        </header>
        <section v-if="panel === '查找'">
          <input autofocus placeholder="搜索文档" v-model="query" /><button
            v-for="k in results"
            @click="locate(k)"
          >
            {{ k }} · {{ get(k).slice(0, 50) }}
          </button>
          <p v-if="query && !results.length">未找到匹配内容</p>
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
        <section v-else-if="panel === 'AI 助手'">
          <h3>AI 协作 · 尚未接入</h3>
          <p>计划支持个人模型和团队统一服务。当前未读取密钥，也不会发送任何文档内容。</p>
          <article>
            作用范围 · {{ position(target) }}<br />修改方式 · 生成修订建议<br />生效条件 · 人工采纳
          </article>
          <button disabled>基于选区提出建议</button>
        </section>
        <section v-else>
          <h3>Core Office</h3>
          <p>团队草稿 · r{{ state.content }} · {{ saved }}</p>
          <p>当前为内部草稿，支持按正文、单元格或文本框设置格式。尚不支持原生 Office 文件读写。</p>
          <a href="/office-static/core-office-source.zip">AGPL-3.0-only · 源码</a
          ><a href="/office-static/THIRD-PARTY-NOTICES.txt">第三方许可声明</a>
        </section>
      </aside>
    </div>
    <footer class="status">
      <template v-if="sheet"><ChevronLeft /><ChevronRight /><Plus /><Menu /><b>Sheet1</b></template>
      <template v-else
        ><button v-if="ppt" @click="action('放映')"><Presentation /></button><span>{{ footerText }}</span
        ><span v-if="!ppt">字数统计 {{ get('body').replace(/\s/g, '').length || '' }}</span></template
      >
      <button class="since" v-if="remote.length" @click="panel = '成员'">
        {{ remote[0].name }} · {{ position(remote[0].target) }}
      </button>
      <div class="space"></div>
      <template v-if="!sheet"
        ><span class="language">中文 – 中华人民共和国 <Globe /></span><BookOpen /></template
      ><button title="实际大小" @click="zoom = 100"><Maximize2 /></button
      ><button
        title="适合宽度"
        @click="zoom = sheet || ppt ? 100 : Math.max(30, Math.floor((scroll!.clientWidth - 48) / 7.94))"
      >
        <ArrowRightLeft /></button
      ><button title="缩小" @click="action('缩小')"><Minus /></button
      ><button @click="zoom = 100">缩放{{ zoom }}%</button
      ><button title="放大" @click="action('放大')"><Plus /></button>
    </footer>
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
