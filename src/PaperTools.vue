<script setup lang="ts">
import { computed, onMounted, ref, watch } from 'vue'
import { X } from '@lucide/vue'
import {
  definition,
  headingKeys,
  headingCSS,
  parseCustomStyles,
  customStyleCSS,
  type CustomStyle,
  type Target,
  type HKey,
} from './paper'
import { word } from './word'
import { readonly } from './session'

const props = defineProps<{ kind: string; initial: string[]; targets: Target[]; stale: boolean }>()
const emit = defineEmits<{ close: []; save: [string[]]; remove: []; navigate: [number] }>()
const title = (
  {
    note: '脚注',
    endnote: '尾注',
    noteOptions: '脚注和尾注选项',
    field: '插入或编辑域',
    ref: '交叉引用',
    caption: '插入题注',
    toc: '目录设置',
    tof: '图表目录',
    bookmark: '书签',
    style: '样式管理',
  } as Record<string, string>
)[props.kind]
const isNoteKind = props.kind === 'note' || props.kind === 'endnote'
const noteLabel = props.kind === 'endnote' ? '尾注' : '脚注'
const dialog = ref<HTMLDialogElement>()
const note = ref(props.initial[2] || '')
const notes = props.targets.filter((t) => t.kind === noteLabel)
const current = notes.findIndex((t) => t.id === props.initial[1])
const category = ref(
  props.targets.find((t) => t.id && t.id === props.initial[1])?.kind ||
    props.targets.find((t) => t.kind === '标题')?.kind ||
    props.targets[0]?.kind ||
    '标题',
)
const options = computed(() => props.targets.filter((t) => t.kind === category.value))
const target = ref(props.targets.find((t) => t.id && t.id === props.initial[1])?.pos ?? options.value[0]?.pos)
const mode = ref(props.initial[2] || 'text')
if ((category.value === '脚注' || category.value === '尾注') && !props.initial.length) mode.value = 'number'
const link = ref(props.initial[3] !== '0')
watch(category, () => {
  target.value = options.value[0]?.pos
  mode.value = category.value === '标题' || category.value === '书签' ? 'text' : 'number'
})
const caption = ref('图')
const description = ref('')
const above = ref(false)
watch(caption, () => (above.value = caption.value === '表'))
const depth = ref(props.initial[1] || '3')
const tofLabel = ref(props.initial[1] && ['图', '表', '公式'].includes(props.initial[1]) ? props.initial[1] : '图')
const leader = ref(props.initial[2] || 'dots')
const pages = ref(props.initial[3] !== '0')
const jump = ref(props.initial[4] !== '0')
const bmName = ref('')
const bmSort = ref<'pos' | 'name'>('pos')
const bookmarks = computed(() => {
  const list = props.targets.filter((t) => t.kind === '书签')
  return bmSort.value === 'name'
    ? [...list].sort((a, b) => a.text.localeCompare(b.text, 'zh-CN'))
    : list
})
const selectedBm = ref<number | undefined>(
  props.targets.find((t) => t.kind === '书签' && t.id === props.initial[1])?.pos ??
    props.targets.find((t) => t.kind === '书签')?.pos,
)
const bmError = computed(() => {
  const v = bmName.value.trim()
  if (!v) return ''
  if (!/^[A-Za-z\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]{0,39}$/.test(v))
    return '需以字母或汉字开头，仅含字母、汉字、数字或下划线（1–40 字）'
  if (/^(?:Ch|Cc|Cn|Ce|Cf|Cb|Ct|Cg)/.test(v))
    return '名称不能使用内部保留前缀（Ch/Cc/Cn/Ce/Cf/Cb/Ct/Cg）'
  if (props.targets.some((t) => t.kind === '书签' && t.text.toLowerCase() === v.toLowerCase()))
    return '书签名已存在，请更换名称或先删除旧书签'
  return ''
})
const key = ref<string>(props.initial[0] || 'h1')
const customList = ref<CustomStyle[]>(parseCustomStyles(word.layout))
const isCustomStyle = computed(() => key.value.startsWith('cs_'))
const customName = ref('')
const style = ref(definition(word.layout, (headingKeys.includes(key.value as HKey) ? key.value : 'h1') as HKey))
function loadStyleTarget(k: string) {
  if (headingKeys.includes(k as HKey)) {
    style.value = definition(word.layout, k as HKey)
    customName.value = ''
  } else {
    const cs = customList.value.find((c) => c.id === k)
    if (cs) {
      customName.value = cs.name
      style.value = [
        cs.font || '等线',
        cs.size || '10.5',
        cs.color || '#111111',
        cs.bold || '0',
        cs.align || 'left',
        cs.before || '0',
        cs.after || '0',
        '0',
        cs.indent || '0',
        cs.italic || '0',
        cs.line || '1.5',
      ]
    }
  }
}
loadStyleTarget(key.value)
watch(key, (k) => loadStyleTarget(k))
function startNewCustomStyle() {
  if (customList.value.length >= 16) return
  const id = 'cs_' + Math.random().toString(36).slice(2, 8)
  const fresh: CustomStyle = {
    id,
    name: '自定义样式 ' + (customList.value.length + 1),
    font: word.attrs.font || '等线',
    size: word.attrs.size || '12',
    color: word.attrs.color || '#185abd',
    bold: word.attrs.bold || '1',
    italic: word.attrs.italic || '0',
    align: word.attrs.align || 'left',
    before: word.attrs.before || '6',
    after: word.attrs.after || '6',
    indent: word.attrs.indent || '0',
    line: '1.5',
  }
  customList.value = [...customList.value, fresh]
  key.value = id
}
function deleteCurrentCustomStyle() {
  if (!isCustomStyle.value) return
  emit('save', ['deleteCustomStyle', key.value])
}

// C13: Footnote & Endnote options
const fnFmt = ref(word.layout.fnFmt || 'decimal')
const fnStart = ref(Number(word.layout.fnStart || 1))
const enFmt = ref(word.layout.enFmt || 'lowerRoman')
const enStart = ref(Number(word.layout.enStart || 1))

// C07 / C08: Field insert/edit
const fieldExpr = ref(props.initial[2] || 'DATE')
const fieldLocked = ref(props.initial[4] === '1')
const fieldOptions = [
  ['DATE', '当前日期 (DATE)'],
  ['NUMPAGES', '文档总页数 (NUMPAGES)'],
  ['NUMWORDS', '文档总字数 (NUMWORDS)'],
  ['TITLE', '文档标题 (TITLE)'],
  ['FILENAME', '文件名 (FILENAME)'],
  ['AUTHOR', '当前作者 (AUTHOR)'],
] as const

const canSave = computed(
  () =>
    !readonly.value &&
    !props.stale &&
    (!isNoteKind || note.value.trim()) &&
    (props.kind !== 'ref' || target.value !== undefined) &&
    (props.kind !== 'style' || !isCustomStyle.value || Boolean(customName.value.trim())) &&
    (props.kind !== 'bookmark' || (Boolean(bmName.value.trim()) && !bmError.value)),
)
function save() {
  if (!canSave.value) return
  switch (props.kind) {
    case 'note':
    case 'endnote':
      return emit('save', [note.value.trim().replace(/[\x00-\x1f]+/g, ' ')])
    case 'noteOptions':
      return emit('save', [
        'noteOptions',
        fnFmt.value,
        String(Math.max(1, Math.min(999, Math.floor(fnStart.value) || 1))),
        enFmt.value,
        String(Math.max(1, Math.min(999, Math.floor(enStart.value) || 1))),
      ])
    case 'field':
      return emit('save', ['field', fieldExpr.value, fieldLocked.value ? '1' : '0'])
    case 'style':
      if (isCustomStyle.value) {
        const updated: CustomStyle = {
          id: key.value,
          name: customName.value.trim().slice(0, 40),
          font: style.value[0],
          size: String(style.value[1]),
          color: style.value[2],
          bold: style.value[3],
          align: style.value[4],
          before: String(style.value[5]),
          after: String(style.value[6]),
          indent: String(style.value[8]),
          italic: style.value[9],
          line: style.value[10],
        }
        return emit('save', ['saveCustomStyle', JSON.stringify(updated)])
      }
      return emit('save', [key.value, ...style.value.map(String)])
    case 'caption':
      return emit('save', [caption.value, description.value.trim(), above.value ? '1' : '0'])
    case 'toc':
      return emit('save', [
        'toc',
        String(depth.value),
        leader.value,
        pages.value ? '1' : '0',
        jump.value ? '1' : '0',
      ])
    case 'tof':
      return emit('save', [
        'tof',
        tofLabel.value,
        leader.value,
        pages.value ? '1' : '0',
        jump.value ? '1' : '0',
      ])
    case 'bookmark':
      return emit('save', ['bookmark', bmName.value.trim()])
    case 'ref':
      return emit('save', ['ref', String(target.value), mode.value, link.value ? '1' : '0'])
  }
}
function deleteBookmark() {
  if (readonly.value || props.stale || selectedBm.value === undefined) return
  emit('save', ['bookmarkDelete', String(selectedBm.value)])
}
onMounted(() => {
  dialog.value?.showModal()
  dialog.value?.querySelector('textarea')?.focus()
})
</script>
<template>
  <dialog
    ref="dialog"
    :aria-label="title"
    class="paper-dialog"
    :class="{ 'note-editor': isNoteKind }"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="save">
      <header>
        <strong>{{ title }}</strong
        ><button type="button" aria-label="关闭" @click="emit('close')"><X :size="17" /></button>
      </header>
      <template v-if="kind === 'style'">
        <div class="row">
          <label
            >样式名称<select v-model="key">
              <optgroup label="内置标题样式">
                <option v-for="k in headingKeys" :key="k" :value="k">标题 {{ k[1] }}</option>
              </optgroup>
              <optgroup v-if="customList.length" label="自定义样式">
                <option v-for="cs in customList" :key="cs.id" :value="cs.id">{{ cs.name }}</option>
              </optgroup>
            </select></label
          >
          <button
            v-if="!readonly"
            type="button"
            :disabled="customList.length >= 16"
            @click="startNewCustomStyle"
          >
            新建样式
          </button>
        </div>
        <div v-if="isCustomStyle" class="row">
          <label>自定义名称<input v-model="customName" aria-label="自定义样式名称" maxlength="40" required /></label>
          <button v-if="!readonly" type="button" class="danger" @click="deleteCurrentCustomStyle">删除样式</button>
        </div>
        <div class="row">
          <label
            >字体<input
              v-model="style[0]"
              required
              maxlength="80"
              list="paper-fonts"
              pattern="[\p{L}\p{N}_ .（）\(\)\+\-]+"
          /></label>
          <datalist id="paper-fonts">
            <option
              v-for="f in ['黑体', '宋体', '等线', '微软雅黑', '楷体', '仿宋', 'Times New Roman', 'Arial']"
              :key="f"
            >
              {{ f }}
            </option>
          </datalist>
          <label>字号（磅）<input v-model="style[1]" type="number" min="1" max="99" required /></label>
          <label>颜色<input type="color" v-model="style[2]" /></label>
        </div>
        <div class="row">
          <label><input type="checkbox" v-model="style[3]" true-value="1" false-value="0" />加粗</label>
          <label
            >对齐<select v-model="style[4]">
              <option
                v-for="(t, k) in { left: '左对齐', center: '居中', right: '右对齐', justify: '两端对齐' }"
                :key="k"
                :value="k"
              >
                {{ t }}
              </option>
            </select></label
          >
          <label
            >大纲级别<select v-model="style[7]">
              <option value="0">正文</option>
              <option v-for="n in 6" :key="n" :value="String(n)">{{ n }} 级</option>
            </select></label
          >
        </div>
        <div class="row">
          <label
            v-for="[idx, label] in [
              [5, '段前'],
              [6, '段后'],
              [8, '左缩进'],
            ] as const"
            :key="idx"
            >{{ label }}（磅）<input v-model="style[idx]" type="number" min="0" max="120" required
          /></label>
        </div>
        <div class="row">
          <label><input type="checkbox" v-model="style[9]" true-value="1" false-value="0" />斜体</label>
          <label
            >行距<select v-model="style[10]">
              <option value="1">单倍</option>
              <option value="1.5">1.5 倍</option>
              <option value="2">双倍</option>
            </select></label
          >
        </div>
        <div class="sample">
          <small>上一段正文</small>
          <div
            :style="
              isCustomStyle
                ? customStyleCSS({
                    id: key,
                    name: customName,
                    font: style[0],
                    size: style[1],
                    color: style[2],
                    bold: style[3],
                    align: style[4],
                    before: style[5],
                    after: style[6],
                    indent: style[8],
                    italic: style[9],
                    line: style[10],
                  })
                : headingCSS(style)
            "
          >
            {{ isCustomStyle ? customName || '自定义样式示例文字' : '第 1 章　研究背景' }}
          </div>
          <small>下一段正文</small>
        </div>
        <small>仅此文档 · 同一样式的已有段落和新段落都会同步更新。直接格式优先。</small>
      </template>
      <template v-if="kind === 'noteOptions'">
        <div class="row">
          <label
            >脚注编号格式
            <select v-model="fnFmt" aria-label="脚注编号格式">
              <option value="decimal">1, 2, 3, …</option>
              <option value="lowerRoman">i, ii, iii, …</option>
              <option value="upperRoman">I, II, III, …</option>
              <option value="lowerLetter">a, b, c, …</option>
            </select></label
          >
          <label
            >脚注起始值
            <input v-model.number="fnStart" aria-label="脚注起始值" type="number" min="1" max="999" />
          </label>
        </div>
        <div class="row">
          <label
            >尾注编号格式
            <select v-model="enFmt" aria-label="尾注编号格式">
              <option value="lowerRoman">i, ii, iii, …</option>
              <option value="decimal">1, 2, 3, …</option>
              <option value="upperRoman">I, II, III, …</option>
              <option value="lowerLetter">a, b, c, …</option>
            </select></label
          >
          <label
            >尾注起始值
            <input v-model.number="enStart" aria-label="尾注起始值" type="number" min="1" max="999" />
          </label>
        </div>
        <div v-if="!readonly" class="row">
          <button type="button" @click="emit('save', ['convertAllNotes', 'fnToEn'])">全部脚注转尾注</button>
          <button type="button" @click="emit('save', ['convertAllNotes', 'enToFn'])">全部尾注转脚注</button>
          <button type="button" @click="emit('save', ['convertAllNotes', 'swap'])">脚注尾注互换</button>
        </div>
        <small>批量互换在单次事务内完成，同一注释只转换一次。</small>
      </template>
      <template v-if="kind === 'field'">
        <label
          >域代码类型
          <select v-model="fieldExpr" aria-label="域代码类型">
            <option v-for="[code, lbl] in fieldOptions" :key="code" :value="code">{{ lbl }}</option>
          </select></label
        >
        <label><input type="checkbox" v-model="fieldLocked" />锁定域（更新域时保持当前结果不变）</label>
        <div class="sample">域代码：<code>{ {{ fieldExpr }} }</code></div>
        <div v-if="initial.length && !readonly" class="row">
          <button type="button" @click="emit('save', ['unlinkField'])">解除域链接（转为纯文本）</button>
        </div>
      </template>
      <template v-if="isNoteKind">
        <div class="row" v-if="current >= 0">
          <button
            type="button"
            :disabled="current === 0 || stale || note !== initial[2]"
            @click="emit('navigate', notes[current - 1].pos)"
          >
            上一条{{ noteLabel }}
          </button>
          <span>第 {{ current + 1 }} 条，共 {{ notes.length }} 条</span>
          <button
            type="button"
            :disabled="current === notes.length - 1 || stale || note !== initial[2]"
            @click="emit('navigate', notes[current + 1].pos)"
          >
            下一条{{ noteLabel }}
          </button>
          <button
            v-if="!readonly"
            type="button"
            :disabled="stale"
            @click="emit('save', ['convertSingleNote'])"
          >
            转为{{ kind === 'endnote' ? '脚注' : '尾注' }}
          </button>
        </div>
        <textarea
          v-model="note"
          :aria-label="noteLabel + '内容'"
          :readonly="readonly"
          maxlength="800"
          :placeholder="'输入' + noteLabel + '内容'"
          rows="3"
          @keydown.ctrl.enter.prevent="save"
        />
        <small>正文中的标号按出现顺序自动更新。{{ note.length }} / 800</small>
      </template>
      <template v-if="kind === 'toc'">
        <label
          >显示级别<select v-model="depth">
            <option v-for="n in 6" :key="n" :value="String(n)">{{ n }} 级</option>
          </select></label
        >
        <label><input type="checkbox" v-model="pages" />显示页码并右对齐</label>
        <label
          >前导符<select v-model="leader" :disabled="!pages">
            <option value="dots">········</option>
            <option value="line">——</option>
            <option value="none">无</option>
          </select></label
        >
        <label><input type="checkbox" v-model="jump" />将标题链接到正文</label>
        <div class="sample">
          引言 {{ pages ? (leader === 'dots' ? '········ 1' : leader === 'line' ? '—— 1' : '　1') : '' }}
        </div>
      </template>
      <template v-if="kind === 'tof'">
        <label
          >题注标签<select v-model="tofLabel">
            <option value="图">图</option>
            <option value="表">表</option>
            <option value="公式">公式</option>
          </select></label
        >
        <label><input type="checkbox" v-model="pages" />显示页码并右对齐</label>
        <label
          >前导符<select v-model="leader" :disabled="!pages">
            <option value="dots">········</option>
            <option value="line">——</option>
            <option value="none">无</option>
          </select></label
        >
        <label><input type="checkbox" v-model="jump" />将条目链接到题注</label>
        <div class="sample">
          {{ tofLabel === '公式' ? '(1) 核心公式' : tofLabel + ' 1 示例说明' }}
          {{ pages ? (leader === 'dots' ? '········ 1' : leader === 'line' ? '—— 1' : '　1') : '' }}
        </div>
      </template>
      <template v-if="kind === 'bookmark'">
        <label v-if="!readonly"
          >书签名称<input
            v-model="bmName"
            maxlength="40"
            placeholder="例如：研究方法 或 sec_intro"
        /></label>
        <small v-if="bmError" role="alert" style="color: #a4262c">{{ bmError }}</small>
        <div class="row">
          <span>排序方式</span>
          <label><input type="radio" v-model="bmSort" value="pos" />位置</label>
          <label><input type="radio" v-model="bmSort" value="name" />名称</label>
        </div>
        <label class="stack"
          >文档中的书签（{{ bookmarks.length }}）<select v-model="selectedBm" size="6" aria-label="已有书签">
            <option v-for="b in bookmarks" :key="b.pos" :value="b.pos">{{ b.text }}</option>
          </select></label
        >
        <small v-if="!bookmarks.length">当前文档暂无书签。输入名称后点击“添加”即可在光标处创建。</small>
        <div class="row">
          <button
            type="button"
            :disabled="selectedBm === undefined"
            @click="selectedBm !== undefined && emit('navigate', selectedBm)"
          >
            定位
          </button>
          <button
            v-if="!readonly"
            type="button"
            class="danger"
            :disabled="selectedBm === undefined || stale"
            @click="deleteBookmark"
          >
            删除书签
          </button>
        </div>
      </template>
      <template v-if="kind === 'caption'">
        <label
          >标签<select v-model="caption">
            <option>图</option>
            <option>表</option>
            <option>公式</option>
          </select></label
        >
        <label
          >题注<input v-model="description" maxlength="200" placeholder="输入说明，编号自动生成"
        /></label>
        <label
          >位置<select v-model="above">
            <option :value="true">所选项目上方</option>
            <option :value="false">所选项目下方</option>
          </select></label
        >
      </template>
      <template v-if="kind === 'ref'">
        <div class="row">
          <label
            >引用类型<select v-model="category">
              <option
                v-for="name in ['标题', '图', '表', '公式', '书签', '脚注', '尾注', '编号项', '参考文献']"
                :key="name"
              >
                {{ name }}
              </option>
            </select></label
          >
          <label
            >引用内容<select v-model="mode">
              <option v-if="category !== '脚注' && category !== '尾注'" value="text">
                {{ category === '标题' ? '标题文字' : category === '书签' ? '书签名称' : '完整文字' }}
              </option>
              <option v-if="category !== '书签'" value="number">编号</option>
              <option value="page">页码</option>
            </select></label
          >
        </div>
        <label><input type="checkbox" v-model="link" />插入为超链接</label>
        <label class="stack"
          >引用哪一个{{ category
          }}<select v-model="target" size="7" aria-label="引用目标">
            <option v-for="t in options" :key="t.pos" :value="t.pos">
              {{ t.kind === '脚注' || t.kind === '尾注' ? t.number + ' ' : '' }}{{ t.text }}
            </option>
          </select></label
        >
        <small v-if="!options.length">先在正文中添加{{ category }}，再插入引用。</small>
        <small v-else-if="mode === 'number' && !options.find((t) => t.pos === target)?.number"
          >此标题没有章节编号，将显示标题文字。</small
        >
      </template>
      <small v-if="stale" role="alert">文档已更新，请关闭后重新选择。</small>
      <footer>
        <button
          type="button"
          v-if="initial.length && kind !== 'style' && kind !== 'bookmark' && kind !== 'noteOptions' && !readonly"
          class="danger"
          :disabled="stale"
          @click="emit('remove')"
        >
          删除{{
            kind === 'note'
              ? '脚注'
              : kind === 'endnote'
                ? '尾注'
                : kind === 'toc'
                  ? '目录'
                  : kind === 'tof'
                    ? '图表目录'
                    : kind === 'field'
                      ? '域'
                      : '引用'
          }}
        </button>
        <button v-if="!readonly" type="submit" class="primary" :disabled="!canSave">
          {{
            kind === 'bookmark'
              ? '添加'
              : initial.length || kind === 'style' || kind === 'noteOptions'
                ? '确定'
                : '插入'
          }}
        </button>
        <button type="button" @click="emit('close')">{{ readonly ? '关闭' : '取消' }}</button>
      </footer>
    </form>
  </dialog>
</template>
<style scoped>
.paper-dialog {
  width: min(470px, 96vw);
  border: none;
  box-shadow: 0 12px 45px #12274438;
  border-radius: 8px;
  padding: 0;
  max-height: 92dvh;
  color: #242424;
}
.paper-dialog::backdrop {
  background: #18263838;
}
.note-editor {
  width: min(800px, 98vw);
  margin: auto auto 12px;
}
.note-editor::backdrop {
  background: transparent;
}
form {
  display: grid;
  gap: 11px;
  padding: 18px;
  font-size: 14px;
  grid-template-columns: minmax(0, 1fr);
}
header,
footer,
.row,
label {
  display: flex;
  gap: 9px;
  align-items: center;
  justify-content: space-between;
  min-width: 0;
}
header {
  font-size: 18px;
}
label {
  justify-content: flex-start;
  flex-wrap: wrap;
}
.row label {
  flex: 1;
  align-content: start;
}
input,
textarea,
select {
  border: 1px solid #aaa;
  border-radius: 4px;
  padding: 6px;
  max-width: 100%;
  font: inherit;
  box-sizing: border-box;
  accent-color: #185abd;
}
input:not([type='checkbox']):not([type='radio']),
select {
  height: 34px;
  flex: 1;
  min-width: 55px;
}
input[type='color'] {
  padding: 2px;
}
textarea {
  width: 100%;
  resize: vertical;
}
.stack {
  display: grid;
  grid-template-columns: minmax(0, 1fr);
}
.stack select {
  height: 150px;
  width: 100%;
}
option {
  padding: 4px;
}
button {
  min-height: 32px;
  padding: 5px 12px;
  background: white;
  border: 1px solid #ccc;
  border-radius: 4px;
  color: inherit;
  font-size: 14px;
}
button:enabled:hover {
  background: #eff5fc;
}
header button {
  padding: 5px;
  border: none;
}
footer {
  justify-content: flex-end;
  flex-wrap: wrap;
}
footer button {
  min-width: 74px;
}
.primary,
.primary:enabled:hover {
  background: #185abd;
  color: white;
  border-color: #185abd;
}
.danger {
  color: #a4262c;
  margin-right: auto;
}
.sample small {
  color: #767676;
}
.sample {
  border: 1px solid #ddd;
  max-height: 135px;
  overflow: auto;
  padding: 10px;
  overflow-wrap: anywhere;
}
small {
  color: #555;
}
@media (max-width: 500px) {
  form {
    padding: 14px;
    gap: 10px;
  }
  .row {
    flex-wrap: wrap;
  }
  .row label {
    flex-basis: 86px;
  }
  button {
    padding: 4px 8px;
  }
}
</style>
