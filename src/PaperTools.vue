<script setup lang="ts">
import { computed, onMounted, ref, watch } from 'vue'
import { X } from '@lucide/vue'
import { definition, headingKeys, headingCSS, type Target, type HKey } from './paper'
import { word } from './word'
import { readonly } from './session'

const props = defineProps<{ kind: string; initial: string[]; targets: Target[]; stale: boolean }>()
const emit = defineEmits<{ close: []; save: [string[]]; remove: []; navigate: [number] }>()
const title = (
  { note: '脚注', endnote: '尾注', ref: '交叉引用', caption: '插入题注', toc: '目录设置', style: '修改样式' } as Record<
    string,
    string
  >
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
  mode.value = category.value === '标题' ? 'text' : 'number'
})
const caption = ref('图')
const description = ref('')
const above = ref(false)
watch(caption, () => (above.value = caption.value === '表'))
const depth = ref(props.initial[1] || '3')
const leader = ref(props.initial[2] || 'dots')
const pages = ref(props.initial[3] !== '0')
const jump = ref(props.initial[4] !== '0')
const key = ref<HKey>((props.initial[0] as HKey) || 'h1')
const style = ref(definition(word.layout, key.value))
watch(key, () => (style.value = definition(word.layout, key.value)))
const canSave = computed(
  () =>
    !readonly.value &&
    !props.stale &&
    (!isNoteKind || note.value.trim()) &&
    (props.kind !== 'ref' || target.value !== undefined),
)
function save() {
  if (!canSave.value) return
  switch (props.kind) {
    case 'note':
    case 'endnote':
      return emit('save', [note.value.trim().replace(/[\x00-\x1f]+/g, ' ')])
    case 'style':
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
    case 'ref':
      return emit('save', ['ref', String(target.value), mode.value, link.value ? '1' : '0'])
  }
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
        <label
          >样式名称<select v-model="key">
            <option v-for="k in headingKeys" :key="k" :value="k">标题 {{ k[1] }}</option>
          </select></label
        >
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
          <div :style="headingCSS(style)">第 1 章　研究背景</div>
          <small>下一段正文</small>
        </div>
        <small>仅此文档 · 同一样式的已有标题和新标题都会更新。直接格式优先。</small>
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
              <option v-for="name in ['标题', '图', '表', '公式', '脚注', '尾注', '编号项', '参考文献']" :key="name">
                {{ name }}
              </option>
            </select></label
          >
          <label
            >引用内容<select v-model="mode">
              <option v-if="category !== '脚注' && category !== '尾注'" value="text">
                {{ category === '标题' ? '标题文字' : '完整文字' }}
              </option>
              <option value="number">编号</option>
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
          v-if="initial.length && kind !== 'style' && !readonly"
          class="danger"
          :disabled="stale"
          @click="emit('remove')"
        >
          删除{{ kind === 'note' ? '脚注' : kind === 'endnote' ? '尾注' : kind === 'toc' ? '目录' : '引用' }}
        </button>
        <button v-if="!readonly" type="submit" class="primary" :disabled="!canSave">
          {{ initial.length ? '确定' : kind === 'style' ? '确定' : '插入' }}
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
input:not([type='checkbox']),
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
