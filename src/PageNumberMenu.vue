<script setup lang="ts">
import { ref, nextTick, computed } from 'vue'
import { Settings, Trash2 } from '@lucide/vue'
import { formats, positions, pageLabel, parseSections } from './pageNumbers'
import { word } from './word'
import { readonly } from './session'

const emit = defineEmits<{ close: [] }>()
const dialog = ref<HTMLDialogElement>()
const page = word.layout
const secOwn = word.sectionIndex > 0 ? parseSections(page)[word.sectionIndex - 1] || {} : null
const format = ref((secOwn ? secOwn.pageFormat : page.pageFormat) || 'decimal')
const customStart = ref(Boolean(secOwn ? secOwn.pageStart : page.pageStart))
const start = ref(Number((secOwn ? secOwn.pageStart : page.pageStart) || 1))
const total = ref(!!page.pageTotal)
const startValue = computed(() => (customStart.value ? String(start.value) : ''))
const changed = computed(() => page !== word.layout || readonly.value)
const invalid = computed(
  () => customStart.value && (!Number.isInteger(start.value) || start.value < 1 || start.value > 32767),
)
function apply(position: string) {
  if (changed.value || invalid.value) return
  word.run(
    'numberPages',
    JSON.stringify({
      pageNum: position,
      pageTotal: position && total.value ? '1' : '',
      pageFormat: format.value === 'decimal' ? '' : format.value,
      pageStart: startValue.value,
    }),
  )
  emit('close')
}
function manage() {
  dialog.value?.showModal()
  nextTick(() => dialog.value?.querySelector('select')?.focus())
}
</script>
<template>
  <div class="pop pop-menu page-number-menu" aria-label="页码位置">
    <strong>添加到页眉或页脚</strong>
    <div class="positions">
      <button
        v-for="item of positions"
        :key="item.value"
        :title="item.label"
        :aria-label="item.label"
        :aria-pressed="page.pageNum === item.value"
        :disabled="changed"
        @click="apply(item.value)"
      >
        <span :class="[item.edge, item.side]">{{ total ? '1 / 3' : '1' }}</span>
      </button>
    </div>
    <hr />
    <label
      ><input
        v-model="total"
        type="checkbox"
        :disabled="changed"
        @change="page.pageNum && apply(page.pageNum)"
      />插入页数</label
    >
    <hr />
    <button :disabled="changed" @click="manage"><Settings />管理页码</button>
    <button :disabled="changed || !page.pageNum" @click="apply('')"><Trash2 />删除页码</button>
    <dialog ref="dialog" aria-label="管理页码" @cancel.prevent="emit('close')" @keydown.stop>
      <form @submit.prevent="apply(page.pageNum || 'bottom-center')">
        <strong>管理页码</strong>
        <label
          >编号格式
          <select v-model="format">
            <option v-for="(label, key) in formats" :key="key" :value="key">{{ label }}</option>
          </select>
        </label>
        <fieldset>
          <legend>页码编号</legend>
          <label><input v-model="customStart" type="radio" :value="false" />续前节</label>
          <div class="start-row">
            <label><input v-model="customStart" type="radio" :value="true" />起始页码</label>
            <input
              v-model.number="start"
              aria-label="起始值"
              type="number"
              min="1"
              max="32767"
              required
              :disabled="!customStart"
            />
          </div>
        </fieldset>
        <small v-if="changed">页面设置已改变或不可编辑，请关闭后重试。</small>
        <small v-else-if="invalid">请输入 1 至 32767 的整数。</small>
        <small v-else
          >首页预览　{{
            pageLabel(
              { ...page, pageFormat: format, pageStart: startValue, pageTotal: total ? '1' : '' },
              1,
              word.pages,
            )
          }}
          · {{
            word.sectionCount > 1
              ? `当前为第 ${word.sectionIndex + 1} 节（共 ${word.sectionCount} 节），可独立设置续前节或起始页码`
              : page.pageNum
                ? '单节文档续前节从 1 开始'
                : '确定后插入页底居中页码'
          }}</small
        >
        <footer>
          <button type="submit" :disabled="invalid || changed">确定</button
          ><button type="button" @click="emit('close')">取消</button>
        </footer>
      </form>
    </dialog>
  </div>
</template>
<style scoped>
.ribbon .page-number-menu {
  width: 236px;
  max-width: calc(100vw - 16px);
  max-height: calc(100dvh - 135px);
  overflow: auto;
  padding: 8px;
  gap: 3px;
}
.page-number-menu strong {
  font-size: 14px;
  display: block;
  padding: 6px;
}
.positions {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 4px;
}
.ribbon .positions button {
  height: auto;
  justify-content: center;
  padding: 4px;
  min-width: 0;
}
.positions button[aria-pressed='true'] {
  background: #deebf9;
  box-shadow: inset 0 0 0 1px #185abd;
}
.positions span {
  width: 50px;
  height: 62px;
  display: flex;
  background: white;
  border: 1px solid #838383;
  padding: 4px;
  color: #303030;
  font: 12px/1.2 system-ui;
}
.positions .bottom {
  align-items: flex-end;
}
.positions .center {
  justify-content: center;
}
.positions .right {
  justify-content: flex-end;
}
.page-number-menu label {
  display: flex;
  align-items: center;
  gap: 9px;
  padding: 7px;
  font-size: 14px;
}
.page-number-menu input[type='checkbox'],
.page-number-menu input[type='radio'] {
  width: 16px;
  height: 16px;
  accent-color: #185abd;
}
dialog {
  width: min(368px, 92vw);
  max-height: 90dvh;
  border: 0;
  border-radius: 8px;
  box-shadow: 0 12px 40px #0003;
  padding: 18px;
  color: #242424;
}
dialog::backdrop {
  background: #0004;
}
.page-number-menu:has(dialog[open]) {
  visibility: hidden;
}
dialog[open] {
  visibility: visible;
}
.ribbon dialog strong {
  font-size: 18px;
}
.ribbon dialog select {
  width: 164px;
  max-width: 58%;
}
dialog fieldset {
  margin: 14px 0;
  border: 1px solid #ddd;
  border-radius: 4px;
}
dialog legend {
  padding: 0 6px;
}
.start-row {
  display: flex;
  align-items: center;
  gap: 4px;
}
dialog input[type='number'] {
  width: 88px;
}
dialog select,
dialog input[type='number'] {
  border: 1px solid #aaa;
  padding: 5px;
  border-radius: 4px;
  margin-left: auto;
  height: 32px;
}
dialog small {
  white-space: normal;
  color: #505050;
}
dialog footer {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
  margin-top: 18px;
}
.ribbon dialog button {
  min-width: 76px;
  border: 1px solid #ddd;
  justify-content: center;
}
.ribbon dialog button[type='submit'] {
  background: #185abd;
  color: white;
}
</style>
