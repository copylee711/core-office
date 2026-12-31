<script setup lang="ts">
import { onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import { readonly } from './session'

const props = defineProps<{
  defaultCols: number
  defaultRows: number
  maxCols: number
}>()
const emit = defineEmits<{ apply: [cols: number, rows: number]; close: [] }>()
const dialog = ref<HTMLDialogElement>()
const cols = ref(Math.max(1, Math.min(props.maxCols, props.defaultCols)))
const rows = ref(Math.max(1, Math.min(20, props.defaultRows)))

function submit() {
  if (readonly.value) return
  const c = Math.max(1, Math.min(props.maxCols, Math.round(Number(cols.value) || 1)))
  const r = Math.max(1, Math.min(20, Math.round(Number(rows.value) || 1)))
  emit('apply', c, r)
}
onMounted(() => dialog.value?.showModal())
</script>
<template>
  <dialog
    ref="dialog"
    class="paragraph-dialog split-cell-dialog"
    aria-labelledby="split-cell-title"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="submit">
      <header>
        <h2 id="split-cell-title">拆分单元格</h2>
        <button type="button" aria-label="关闭拆分单元格" @click="emit('close')"><X /></button>
      </header>
      <div class="para-body">
        <fieldset :disabled="readonly">
          <div class="para-fields">
            <label
              >列数（1–{{ maxCols }}）
              <input v-model.number="cols" type="number" min="1" :max="maxCols" required aria-label="列数" />
            </label>
            <label
              >行数（1–20）
              <input v-model.number="rows" type="number" min="1" max="20" required aria-label="行数" />
            </label>
          </div>
          <p class="split-hint">拆分后原内容保留在第一个单元格，其余新增单元格保持为空。</p>
        </fieldset>
      </div>
      <footer>
        <button type="submit" class="primary" :disabled="readonly">确定</button>
        <button type="button" @click="emit('close')">取消</button>
      </footer>
    </form>
  </dialog>
</template>
