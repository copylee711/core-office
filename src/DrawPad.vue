<script setup lang="ts">
import { onMounted, ref } from 'vue'

const emit = defineEmits<{ close: []; insert: [dataUrl: string, width: number] }>()
const canvas = ref<HTMLCanvasElement>()
const tool = ref<'pen' | 'highlighter' | 'eraser'>('pen')
const color = ref('#1a2b42')
const size = ref(3)
const colors = ['#1a2b42', '#c92a2a', '#1c7ed6', '#2b8a3e', '#d9480f']
type Stroke = { tool: 'pen' | 'highlighter' | 'eraser'; color: string; size: number; pts: [number, number][] }
const strokes = ref<Stroke[]>([])
let active: Stroke | null = null

function redraw() {
  const el = canvas.value
  if (!el) return
  const ctx = el.getContext('2d')!
  ctx.clearRect(0, 0, el.width, el.height)
  ctx.lineCap = 'round'
  ctx.lineJoin = 'round'
  for (const s of strokes.value) {
    if (s.pts.length < 2) continue
    ctx.save()
    if (s.tool === 'eraser') {
      ctx.globalCompositeOperation = 'destination-out'
      ctx.lineWidth = s.size * 4
    } else if (s.tool === 'highlighter') {
      ctx.globalAlpha = 0.35
      ctx.strokeStyle = s.color
      ctx.lineWidth = s.size * 5
    } else {
      ctx.strokeStyle = s.color
      ctx.lineWidth = s.size
    }
    ctx.beginPath()
    ctx.moveTo(s.pts[0][0], s.pts[0][1])
    for (let i = 1; i < s.pts.length; i++) ctx.lineTo(s.pts[i][0], s.pts[i][1])
    ctx.stroke()
    ctx.restore()
  }
}
function point(e: PointerEvent): [number, number] {
  const r = canvas.value!.getBoundingClientRect()
  return [((e.clientX - r.left) * canvas.value!.width) / r.width, ((e.clientY - r.top) * canvas.value!.height) / r.height]
}
function down(e: PointerEvent) {
  canvas.value!.setPointerCapture(e.pointerId)
  const p = point(e)
  active = { tool: tool.value, color: color.value, size: size.value, pts: [p, [p[0] + 0.1, p[1] + 0.1]] }
  strokes.value.push(active)
  redraw()
}
function move(e: PointerEvent) {
  if (!active) return
  active.pts.push(point(e))
  redraw()
}
function up() {
  active = null
}
function undoStroke() {
  strokes.value.pop()
  redraw()
}
function clearAll() {
  strokes.value = []
  redraw()
}
function confirm() {
  const el = canvas.value
  if (!el || !strokes.value.length) return
  const out = document.createElement('canvas')
  out.width = el.width
  out.height = el.height
  const ctx = out.getContext('2d')!
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, out.width, out.height)
  ctx.drawImage(el, 0, 0)
  emit('insert', out.toDataURL('image/png'), 360)
  emit('close')
}
onMounted(redraw)
</script>
<template>
  <div class="import-backdrop" @click.self="emit('close')">
    <section class="import-dialog draw-dialog" role="dialog" aria-label="手绘与批注画板">
      <h2>绘图画板</h2>
      <div class="draw-tools">
        <button :class="{ on: tool === 'pen' }" @click="tool = 'pen'">钢笔</button>
        <button :class="{ on: tool === 'highlighter' }" @click="tool = 'highlighter'">荧光笔</button>
        <button :class="{ on: tool === 'eraser' }" @click="tool = 'eraser'">橡皮擦</button>
        <span class="sep"></span>
        <button
          v-for="c in colors"
          :key="c"
          class="dot"
          :class="{ on: color === c }"
          :style="{ background: c }"
          @click="color = c"
        ></button>
        <span class="sep"></span>
        <select aria-label="笔触粗细" v-model.number="size">
          <option :value="2">细</option>
          <option :value="4">中</option>
          <option :value="7">粗</option>
        </select>
        <button :disabled="!strokes.length" @click="undoStroke">撤销笔画</button>
        <button :disabled="!strokes.length" @click="clearAll">清空</button>
      </div>
      <canvas
        ref="canvas"
        width="560"
        height="260"
        class="draw-canvas"
        @pointerdown="down"
        @pointermove="move"
        @pointerup="up"
        @pointercancel="up"
      ></canvas>
      <footer>
        <button @click="emit('close')">取消</button>
        <button class="primary" :disabled="!strokes.length" @click="confirm">插入到文档</button>
      </footer>
    </section>
  </div>
</template>
