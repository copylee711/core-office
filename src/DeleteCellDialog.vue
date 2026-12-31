<script setup lang="ts">
import { onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import { readonly } from './session'

export type DeleteCellAction = 'shiftLeft' | 'shiftUp' | 'delRow' | 'delCol'

const emit = defineEmits<{ apply: [action: DeleteCellAction]; close: [] }>()
const dialog = ref<HTMLDialogElement>()
const choice = ref<DeleteCellAction>('shiftLeft')

function submit() {
  if (readonly.value) return
  emit('apply', choice.value)
}
onMounted(() => dialog.value?.showModal())
</script>
<template>
  <dialog
    ref="dialog"
    class="paragraph-dialog delete-cell-dialog"
    aria-labelledby="delete-cell-title"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="submit">
      <header>
        <h2 id="delete-cell-title">删除单元格</h2>
        <button type="button" aria-label="关闭删除单元格" @click="emit('close')"><X /></button>
      </header>
      <div class="para-body">
        <fieldset :disabled="readonly" class="delete-cell-options">
          <label><input type="radio" v-model="choice" value="shiftLeft" />右侧单元格左移</label>
          <label><input type="radio" v-model="choice" value="shiftUp" />下方单元格上移</label>
          <label><input type="radio" v-model="choice" value="delRow" />删除整行</label>
          <label><input type="radio" v-model="choice" value="delCol" />删除整列</label>
        </fieldset>
      </div>
      <footer>
        <button type="submit" class="primary" :disabled="readonly">确定</button>
        <button type="button" @click="emit('close')">取消</button>
      </footer>
    </form>
  </dialog>
</template>
<style scoped>
.delete-cell-options {
  display: grid;
  gap: 10px;
  border: 0;
  padding: 4px 0;
  margin: 0;
}
.delete-cell-options label {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 14px;
  cursor: pointer;
}
.delete-cell-options input {
  width: auto;
  accent-color: var(--theme, #185abd);
}
</style>
