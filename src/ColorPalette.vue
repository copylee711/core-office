<script setup lang="ts">
import { ref } from 'vue'

defineProps<{
  current?: string
  resetLabel?: string
}>()
const emit = defineEmits<{ pick: [color: string] }>()
const custom = ref<HTMLInputElement>()

const themeRows = [
  ['#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'],
  ['#f2f2f2', '#7f7f7f', '#d0cece', '#d6dce4', '#d9e1f2', '#fce4d6', '#ededed', '#fff2cc', '#ddebf7', '#e2efda'],
  ['#d9d9d9', '#595959', '#aeaaaa', '#acb9ca', '#b4c6e7', '#f8cbad', '#dbdbdb', '#ffe699', '#bdd7ee', '#c6e0b4'],
  ['#bfbfbf', '#3f3f3f', '#757171', '#8497b0', '#8ea9db', '#f4b084', '#c9c9c9', '#ffd966', '#9bc2e6', '#a9d08e'],
  ['#808080', '#262626', '#3a3838', '#333f4f', '#305496', '#c65911', '#7b7b7b', '#bf8f00', '#2f75b5', '#548235'],
]
const standard = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0']
</script>
<template>
  <div class="color-palette" @mousedown.prevent>
    <button class="palette-reset" @click="emit('pick', '')">{{ resetLabel || '自动 / 无颜色' }}</button>
    <small>主题颜色</small>
    <div class="palette-grid">
      <template v-for="(row, r) in themeRows" :key="r">
        <button
          v-for="hex in row"
          :key="hex"
          class="swatch-cell"
          :class="{ active: current?.toLowerCase() === hex }"
          :style="{ background: hex }"
          :title="hex"
          @click="emit('pick', hex)"
        ></button>
      </template>
    </div>
    <small>标准色</small>
    <div class="palette-grid">
      <button
        v-for="hex in standard"
        :key="hex"
        class="swatch-cell"
        :class="{ active: current?.toLowerCase() === hex }"
        :style="{ background: hex }"
        :title="hex"
        @click="emit('pick', hex)"
      ></button>
    </div>
    <button class="palette-more" @click="custom?.click()">更多颜色…</button>
    <input ref="custom" hidden type="color" :value="current || '#185abd'" @change="emit('pick', ($event.target as HTMLInputElement).value)" />
  </div>
</template>
