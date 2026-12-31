<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import {
  NAME_KEY_RE,
  evaluateFormulaSteps,
  extractChartSeries,
  parseCell,
  stripSheet,
  type ChartDef,
  type DefinedNames,
  type DvRule,
  type SheetMeta,
} from './formula'

const props = defineProps<{
  mode: 'dv' | 'charts' | 'names'
  readonly: boolean
  activeSheet: string
  selectedBare: string
  selectedRange: string
  sheets: SheetMeta[]
  get: (key: string) => string
  dvRules: DvRule[]
  charts: ChartDef[]
  definedNames: DefinedNames
  activeFormula: string
}>()

const emit = defineEmits<{
  saveDv: [rules: DvRule[]]
  saveCharts: [charts: ChartDef[]]
  saveNames: [names: DefinedNames]
  close: []
}>()

const activeTab = ref<'dv' | 'charts' | 'names'>(props.mode)
watch(
  () => props.mode,
  (m) => {
    activeTab.value = m
  },
)

const activeSheetName = computed(
  () => props.sheets.find((s) => s.id === props.activeSheet)?.name || 'Sheet1',
)

const palette = ['#3a8056', '#2b6cb0', '#d97706', '#7c3aed', '#dc2626', '#0891b2', '#4f46e5', '#65a30d']

// ---------- X25: Data Validation ----------
const dvRange = ref(props.selectedRange || props.selectedBare || 'A1')
const dvKind = ref<DvRule['kind']>('list')
const dvOptions = ref('待办,进行中,已完成')
const dvMin = ref<string>('0')
const dvMax = ref<string>('100')
const dvPrompt = ref('')
const dvError = ref('')

watch(
  () => props.selectedRange,
  (rng) => {
    if (rng) dvRange.value = rng
  },
)

const activeSheetDv = computed(() => props.dvRules.filter((r) => r.sheet === props.activeSheet))
const otherSheetDvCount = computed(() => props.dvRules.length - activeSheetDv.value.length)

function isValidRange(raw: string): string {
  const clean = stripSheet(raw).replace(/\$/g, '').trim().toUpperCase()
  if (!clean) return ''
  if (clean.includes(':')) {
    const [a, b] = clean.split(':', 2)
    return parseCell(a) && parseCell(b) ? `${a}:${b}` : ''
  }
  return parseCell(clean) ? clean : ''
}

function addDvRule() {
  dvError.value = ''
  if (props.readonly || props.dvRules.length >= 30) return
  const rng = isValidRange(dvRange.value)
  if (!rng) {
    dvError.value = '请输入有效单元格或区域（如 C2 或 A1:A10）'
    return
  }
  const rule: DvRule = {
    id: 'dv' + Date.now().toString(36).slice(-5) + Math.random().toString(36).slice(2, 4),
    sheet: props.activeSheet,
    range: rng,
    kind: dvKind.value,
  }
  if (dvKind.value === 'list') {
    const opts = dvOptions.value
      .split(/[,，\n]/)
      .map((s) => s.replace(/["]/g, '').trim())
      .filter(Boolean)
      .slice(0, 50)
    if (!opts.length) {
      dvError.value = '请至少输入一个下拉选项'
      return
    }
    rule.options = opts
  } else {
    const mnStr = String(dvMin.value ?? '').trim()
    const mxStr = String(dvMax.value ?? '').trim()
    const mn = mnStr === '' ? undefined : Number(mnStr)
    const mx = mxStr === '' ? undefined : Number(mxStr)
    if ((mn !== undefined && !Number.isFinite(mn)) || (mx !== undefined && !Number.isFinite(mx))) {
      dvError.value = '最小值与最大值必须为数字'
      return
    }
    if (mn === undefined && mx === undefined) {
      dvError.value = '请至少填写最小值或最大值'
      return
    }
    if (mn !== undefined && mx !== undefined && mn > mx) {
      dvError.value = '最小值不能大于最大值'
      return
    }
    if (mn !== undefined) rule.min = mn
    if (mx !== undefined) rule.max = mx
  }
  if (dvPrompt.value.trim()) rule.prompt = dvPrompt.value.trim().slice(0, 200)
  emit('saveDv', [...props.dvRules, rule])
  dvPrompt.value = ''
}

function removeDvRule(id: string) {
  if (props.readonly) return
  emit(
    'saveDv',
    props.dvRules.filter((r) => r.id !== id),
  )
}

function dvSummary(r: DvRule): string {
  if (r.kind === 'list') return (r.options || []).join(' / ')
  const unit = r.kind === 'length' ? ' 字符' : ''
  if (typeof r.min === 'number' && typeof r.max === 'number') return `${r.min} ~ ${r.max}${unit}`
  if (typeof r.min === 'number') return `≥ ${r.min}${unit}`
  if (typeof r.max === 'number') return `≤ ${r.max}${unit}`
  return ''
}

// ---------- X27: Persisted Charts ----------
const chartTitle = ref('数据图表')
const chartType = ref<ChartDef['type']>('bar')
const chartRange = ref(props.selectedRange && props.selectedRange.includes(':') ? props.selectedRange : 'A1:B5')
const chartError = ref('')
const hoveredPoint = ref<{ chartId: string; idx: number } | null>(null)

watch(
  () => props.selectedRange,
  (rng) => {
    if (rng && rng.includes(':')) chartRange.value = rng
  },
)

const activeSheetCharts = computed(() => props.charts.filter((c) => c.sheet === props.activeSheet))
const otherSheetChartCount = computed(() => props.charts.length - activeSheetCharts.value.length)

function addChart() {
  chartError.value = ''
  if (props.readonly || props.charts.length >= 8) return
  const rng = chartRange.value.trim()
  if (!rng) {
    chartError.value = '请输入数据范围（如 A2:B4）'
    return
  }
  const title = chartTitle.value.trim().slice(0, 80) || '未命名图表'
  const ch: ChartDef = {
    id: 'ch' + Date.now().toString(36).slice(-5) + Math.random().toString(36).slice(2, 4),
    sheet: props.activeSheet,
    type: chartType.value,
    title,
    range: rng,
    w: 320,
    h: 220,
  }
  emit('saveCharts', [...props.charts, ch])
}

function updateChart(id: string, patch: Partial<ChartDef>) {
  if (props.readonly) return
  emit(
    'saveCharts',
    props.charts.map((c) => (c.id === id ? { ...c, ...patch } : c)),
  )
}

function removeChart(id: string) {
  if (props.readonly) return
  emit(
    'saveCharts',
    props.charts.filter((c) => c.id !== id),
  )
}

function chartPoints(ch: ChartDef) {
  return extractChartSeries(ch.range, ch.sheet, props.get, props.sheets, props.definedNames)
}

function pieSlices(points: { label: string; value: number }[]) {
  const pos = points
    .map((p, idx) => ({ ...p, color: palette[idx % palette.length] }))
    .filter((p) => p.value > 0)
  const total = pos.reduce((acc, p) => acc + p.value, 0)
  if (!total) return []
  const cx = 80,
    cy = 82,
    r = 60
  if (pos.length === 1) {
    return [
      {
        ...pos[0],
        pct: 100,
        d: `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx} ${cy + r} A ${r} ${r} 0 1 1 ${cx} ${cy - r} Z`,
      },
    ]
  }
  let angle = -Math.PI / 2
  return pos.map((p) => {
    const frac = p.value / total
    const nextAngle = angle + frac * Math.PI * 2
    const x1 = cx + r * Math.cos(angle)
    const y1 = cy + r * Math.sin(angle)
    const x2 = cx + r * Math.cos(nextAngle)
    const y2 = cy + r * Math.sin(nextAngle)
    const largeArc = nextAngle - angle > Math.PI ? 1 : 0
    const d = `M ${cx} ${cy} L ${x1.toFixed(2)} ${y1.toFixed(2)} A ${r} ${r} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} Z`
    angle = nextAngle
    return { ...p, pct: Math.round(frac * 1000) / 10, d }
  })
}

function barGeom(points: { label: string; value: number }[]) {
  const maxVal = Math.max(1, ...points.map((p) => Math.abs(p.value)))
  const count = Math.max(1, points.length)
  const step = 236 / count
  const barW = Math.max(10, Math.min(34, step * 0.65))
  return points.map((p, i) => {
    const h = Math.max(3, (Math.abs(p.value) / maxVal) * 114)
    const x = 32 + i * step + (step - barW) / 2
    return {
      ...p,
      x,
      y: 146 - h,
      w: barW,
      h,
      cx: x + barW / 2,
      color: palette[i % palette.length],
    }
  })
}

function lineGeom(points: { label: string; value: number }[]) {
  const maxVal = Math.max(1, ...points.map((p) => Math.abs(p.value)))
  const count = points.length
  const coords = points.map((p, i) => {
    const x = count === 1 ? 150 : 38 + (i * 224) / (count - 1)
    const y = 144 - (Math.abs(p.value) / maxVal) * 112
    return { ...p, x, y }
  })
  const polyline = coords.map((c) => `${c.x.toFixed(1)},${c.y.toFixed(1)}`).join(' ')
  return { coords, polyline }
}

// ---------- X20: Name Manager & Formula Evaluator ----------
const newNameKey = ref('')
const newNameRef = ref(`${activeSheetName.value}!${props.selectedRange || props.selectedBare || 'A1'}`)
const nameError = ref('')

watch(
  () => [props.selectedRange, activeSheetName.value] as const,
  ([rng, sh]) => {
    if (rng) newNameRef.value = `${sh}!${rng}`
  },
)

const nameEntries = computed(() => Object.entries(props.definedNames))

function addDefinedName() {
  nameError.value = ''
  if (props.readonly) return
  const key = newNameKey.value.trim()
  const refVal = newNameRef.value.trim().replace(/^=/, '')
  if (!NAME_KEY_RE.test(key)) {
    nameError.value = '名称须以字母或下划线开头，仅含字母/数字/下划线/点，最长 32 字符'
    return
  }
  if (!refVal || refVal.length > 120) {
    nameError.value = '请输入有效的单元格或区域引用（如 Sheet1!B2:B4）'
    return
  }
  if (!Object.prototype.hasOwnProperty.call(props.definedNames, key) && nameEntries.value.length >= 40) {
    nameError.value = '最多支持 40 个自定义名称'
    return
  }
  emit('saveNames', { ...props.definedNames, [key]: refVal })
  newNameKey.value = ''
}

function removeDefinedName(key: string) {
  if (props.readonly) return
  const next: DefinedNames = { ...props.definedNames }
  delete next[key]
  emit('saveNames', next)
}

const evalExpr = ref(props.activeFormula || '')
const stepLimit = ref<number | null>(null)

watch(
  () => props.activeFormula,
  (val) => {
    evalExpr.value = val || ''
    stepLimit.value = null
  },
  { immediate: true },
)

const evalSteps = computed(() =>
  evaluateFormulaSteps(evalExpr.value, props.get, props.sheets, props.definedNames, props.activeSheet),
)

const visibleEvalSteps = computed(() =>
  stepLimit.value === null ? evalSteps.value : evalSteps.value.slice(0, stepLimit.value),
)

function stepForward() {
  if (!evalSteps.value.length) return
  if (stepLimit.value === null || stepLimit.value >= evalSteps.value.length) {
    stepLimit.value = 1
  } else {
    stepLimit.value++
  }
}
</script>

<template>
  <div class="et-root">
    <div class="et-tabs" role="tablist" aria-label="表格工具">
      <button
        type="button"
        role="tab"
        :aria-selected="activeTab === 'dv'"
        :class="{ active: activeTab === 'dv' }"
        @click="activeTab = 'dv'"
      >
        数据验证
      </button>
      <button
        type="button"
        role="tab"
        :aria-selected="activeTab === 'charts'"
        :class="{ active: activeTab === 'charts' }"
        @click="activeTab = 'charts'"
      >
        持久化图表
      </button>
      <button
        type="button"
        role="tab"
        :aria-selected="activeTab === 'names'"
        :class="{ active: activeTab === 'names' }"
        @click="activeTab = 'names'"
      >
        名称与求值
      </button>
    </div>

    <!-- X25: Data Validation -->
    <section v-if="activeTab === 'dv'" class="et-section" aria-label="数据验证面板">
      <div class="et-meta">
        <span>当前表：<b>{{ activeSheetName }}</b></span>
        <span>规则：{{ dvRules.length }}/30</span>
      </div>
      <div class="et-form">
        <label class="et-field">
          <span>应用范围</span>
          <div class="et-inline">
            <input
              v-model="dvRange"
              aria-label="验证范围"
              placeholder="如 C2:C10 或 D2"
              :disabled="readonly"
            />
            <button
              type="button"
              class="et-mini"
              :disabled="readonly"
              @click="dvRange = selectedRange || selectedBare"
            >
              取选区
            </button>
          </div>
        </label>
        <label class="et-field">
          <span>验证类型</span>
          <select v-model="dvKind" aria-label="验证类型" :disabled="readonly">
            <option value="list">下拉列表</option>
            <option value="number">数值范围</option>
            <option value="length">文本长度</option>
          </select>
        </label>
        <label v-if="dvKind === 'list'" class="et-field">
          <span>下拉选项（逗号分隔）</span>
          <input
            v-model="dvOptions"
            aria-label="下拉选项"
            placeholder="待办,进行中,已完成"
            :disabled="readonly"
          />
        </label>
        <div v-else class="et-grid-2">
          <label class="et-field">
            <span>最小值</span>
            <input v-model="dvMin" type="number" aria-label="最小值" :disabled="readonly" />
          </label>
          <label class="et-field">
            <span>最大值</span>
            <input v-model="dvMax" type="number" aria-label="最大值" :disabled="readonly" />
          </label>
        </div>
        <label class="et-field">
          <span>提示信息（可选）</span>
          <input
            v-model="dvPrompt"
            aria-label="验证提示"
            placeholder="输入不合法时的提示"
            :disabled="readonly"
          />
        </label>
        <p v-if="dvError" class="et-err" role="alert">{{ dvError }}</p>
        <button
          type="button"
          class="et-primary"
          :disabled="readonly || dvRules.length >= 30"
          @click="addDvRule"
        >
          添加验证规则
        </button>
      </div>

      <div class="et-list">
        <h4>本表验证规则（{{ activeSheetDv.length }}）</h4>
        <p v-if="!activeSheetDv.length" class="et-empty">当前工作表暂无数据验证规则。</p>
        <div v-for="r in activeSheetDv" :key="r.id" class="et-item" :data-dv-id="r.id">
          <div class="et-item-main">
            <div class="et-item-head">
              <code class="et-badge">{{ r.range }}</code>
              <span class="et-tag">
                {{ r.kind === 'list' ? '下拉列表' : r.kind === 'number' ? '数值范围' : '文本长度' }}
              </span>
            </div>
            <small class="et-detail">{{ dvSummary(r) }}</small>
            <small v-if="r.prompt" class="et-prompt">提示：{{ r.prompt }}</small>
          </div>
          <button
            type="button"
            class="et-danger"
            aria-label="删除验证规则"
            :disabled="readonly"
            @click="removeDvRule(r.id)"
          >
            删除
          </button>
        </div>
        <p v-if="otherSheetDvCount > 0" class="et-hint">另有 {{ otherSheetDvCount }} 条规则位于其他工作表。</p>
      </div>
    </section>

    <!-- X27: Persisted Sheet Charts -->
    <section v-else-if="activeTab === 'charts'" class="et-section" aria-label="持久化图表面板">
      <div class="et-meta">
        <span>当前表：<b>{{ activeSheetName }}</b></span>
        <span>图表：{{ charts.length }}/8</span>
      </div>
      <div class="et-form">
        <label class="et-field">
          <span>图表标题</span>
          <input
            v-model="chartTitle"
            aria-label="图表标题"
            placeholder="如：预算分布"
            :disabled="readonly"
          />
        </label>
        <div class="et-grid-2">
          <label class="et-field">
            <span>图表类型</span>
            <select v-model="chartType" aria-label="图表类型" :disabled="readonly">
              <option value="bar">柱状图</option>
              <option value="line">折线图</option>
              <option value="pie">饼图</option>
            </select>
          </label>
          <label class="et-field">
            <span>数据范围</span>
            <input
              v-model="chartRange"
              aria-label="数据范围"
              placeholder="如 A2:B4"
              :disabled="readonly"
            />
          </label>
        </div>
        <div class="et-inline">
          <button
            type="button"
            class="et-mini"
            :disabled="readonly"
            @click="chartRange = selectedRange || selectedBare"
          >
            取当前选区
          </button>
          <button
            type="button"
            class="et-primary"
            style="flex: 1"
            :disabled="readonly || charts.length >= 8"
            @click="addChart"
          >
            创建图表
          </button>
        </div>
        <p v-if="chartError" class="et-err" role="alert">{{ chartError }}</p>
      </div>

      <div class="et-list">
        <h4>已持久化图表（{{ activeSheetCharts.length }}）</h4>
        <p v-if="!activeSheetCharts.length" class="et-empty">
          暂无持久化图表。框选包含标签与数值的区域（如 A2:B4）后点击「创建图表」。
        </p>
        <article
          v-for="ch in activeSheetCharts"
          :key="ch.id"
          class="et-chart-card"
          :data-chart-id="ch.id"
          :data-chart-type="ch.type"
        >
          <div class="et-chart-head">
            <input
              class="et-chart-title"
              aria-label="编辑图表标题"
              :value="ch.title"
              :disabled="readonly"
              @change="updateChart(ch.id, { title: ($event.target as HTMLInputElement).value.trim() || '未命名图表' })"
            />
            <button
              type="button"
              class="et-danger"
              aria-label="删除图表"
              :disabled="readonly"
              @click="removeChart(ch.id)"
            >
              删除
            </button>
          </div>
          <div class="et-chart-bar">
            <code class="et-badge">{{ ch.range }}</code>
            <div class="et-type-switch">
              <button
                v-for="[t, lbl] in ([
                  ['bar', '柱状'],
                  ['line', '折线'],
                  ['pie', '饼图'],
                ] as const)"
                :key="t"
                type="button"
                :class="{ active: ch.type === t }"
                :disabled="readonly"
                @click="updateChart(ch.id, { type: t })"
              >
                {{ lbl }}
              </button>
            </div>
          </div>

          <template v-for="pts in [chartPoints(ch)]" :key="ch.id + '-svg'">
            <div v-if="pts.length" class="et-svg-wrap">
              <svg v-if="ch.type === 'bar'" class="et-chart-svg" viewBox="0 0 280 176" role="img" :aria-label="ch.title">
                <line x1="28" y1="32" x2="270" y2="32" stroke="#e5e7eb" stroke-dasharray="2 2" />
                <line x1="28" y1="89" x2="270" y2="89" stroke="#e5e7eb" stroke-dasharray="2 2" />
                <line x1="28" y1="146" x2="270" y2="146" stroke="#9ca3af" />
                <g
                  v-for="(b, i) in barGeom(pts)"
                  :key="i"
                  @mouseenter="hoveredPoint = { chartId: ch.id, idx: i }"
                  @mouseleave="hoveredPoint = null"
                >
                  <rect
                    :x="b.x"
                    :y="b.y"
                    :width="b.w"
                    :height="b.h"
                    :fill="b.color"
                    :opacity="hoveredPoint?.chartId === ch.id && hoveredPoint.idx === i ? 0.8 : 1"
                    rx="2"
                  />
                  <text :x="b.cx" :y="Math.max(12, b.y - 4)" text-anchor="middle" font-size="9" fill="#374151">
                    {{ b.value }}
                  </text>
                  <text :x="b.cx" y="162" text-anchor="middle" font-size="9" fill="#4b5563">
                    {{ b.label.slice(0, 5) }}
                  </text>
                </g>
              </svg>

              <svg v-else-if="ch.type === 'line'" class="et-chart-svg" viewBox="0 0 280 176" role="img" :aria-label="ch.title">
                <line x1="28" y1="32" x2="270" y2="32" stroke="#e5e7eb" stroke-dasharray="2 2" />
                <line x1="28" y1="89" x2="270" y2="89" stroke="#e5e7eb" stroke-dasharray="2 2" />
                <line x1="28" y1="146" x2="270" y2="146" stroke="#9ca3af" />
                <polyline
                  v-if="pts.length > 1"
                  fill="none"
                  stroke="#3a8056"
                  stroke-width="2.2"
                  :points="lineGeom(pts).polyline"
                />
                <g
                  v-for="(pt, i) in lineGeom(pts).coords"
                  :key="i"
                  @mouseenter="hoveredPoint = { chartId: ch.id, idx: i }"
                  @mouseleave="hoveredPoint = null"
                >
                  <circle
                    :cx="pt.x"
                    :cy="pt.y"
                    :r="hoveredPoint?.chartId === ch.id && hoveredPoint.idx === i ? 5 : 3.5"
                    fill="#3a8056"
                    stroke="#fff"
                    stroke-width="1.2"
                  />
                  <text :x="pt.x" :y="Math.max(12, pt.y - 7)" text-anchor="middle" font-size="9" fill="#374151">
                    {{ pt.value }}
                  </text>
                  <text :x="pt.x" y="162" text-anchor="middle" font-size="9" fill="#4b5563">
                    {{ pt.label.slice(0, 5) }}
                  </text>
                </g>
              </svg>

              <svg v-else class="et-chart-svg" viewBox="0 0 280 176" role="img" :aria-label="ch.title">
                <template v-for="slices in [pieSlices(pts)]" :key="ch.id + '-pie'">
                  <g v-if="slices.length">
                    <path
                      v-for="(sl, i) in slices"
                      :key="i"
                      :d="sl.d"
                      :fill="sl.color"
                      stroke="#fff"
                      stroke-width="1.2"
                      :opacity="hoveredPoint?.chartId === ch.id && hoveredPoint.idx === i ? 0.82 : 1"
                      @mouseenter="hoveredPoint = { chartId: ch.id, idx: i }"
                      @mouseleave="hoveredPoint = null"
                    />
                    <g v-for="(sl, i) in slices.slice(0, 7)" :key="'leg-' + i">
                      <rect :x="156" :y="22 + i * 20" width="9" height="9" rx="2" :fill="sl.color" />
                      <text :x="170" :y="30 + i * 20" font-size="9.5" fill="#374151">
                        {{ sl.label.slice(0, 6) }} {{ sl.pct }}%
                      </text>
                    </g>
                  </g>
                  <text v-else x="140" y="92" text-anchor="middle" font-size="11" fill="#6b7280">
                    饼图需要正数值数据
                  </text>
                </template>
              </svg>
              <div
                v-if="hoveredPoint && hoveredPoint.chartId === ch.id && pts[hoveredPoint.idx]"
                class="et-tooltip"
              >
                {{ pts[hoveredPoint.idx].label }}：<b>{{ pts[hoveredPoint.idx].value }}</b>
              </div>
            </div>
            <p v-else class="et-empty">范围 {{ ch.range }} 内暂无可绘制的数值。</p>
          </template>
        </article>
        <p v-if="otherSheetChartCount > 0" class="et-hint">
          另有 {{ otherSheetChartCount }} 个图表位于其他工作表。
        </p>
      </div>
    </section>

    <!-- X20: Name Manager & Formula Evaluator -->
    <section v-else class="et-section" aria-label="名称管理器与公式求值面板">
      <div class="et-meta">
        <span><b>名称管理器</b></span>
        <span>已定义：{{ nameEntries.length }}/40</span>
      </div>
      <div class="et-form">
        <label class="et-field">
          <span>名称（英文/下划线开头）</span>
          <input
            v-model="newNameKey"
            aria-label="定义名称"
            placeholder="如：Items 或 TaxRate"
            :disabled="readonly"
          />
        </label>
        <label class="et-field">
          <span>引用位置</span>
          <div class="et-inline">
            <input
              v-model="newNameRef"
              aria-label="引用范围"
              placeholder="如：Sheet1!B2:B4"
              :disabled="readonly"
            />
            <button
              type="button"
              class="et-mini"
              :disabled="readonly"
              @click="newNameRef = `${activeSheetName}!${selectedRange || selectedBare}`"
            >
              取选区
            </button>
          </div>
        </label>
        <p v-if="nameError" class="et-err" role="alert">{{ nameError }}</p>
        <button
          type="button"
          class="et-primary"
          :disabled="readonly || nameEntries.length >= 40"
          @click="addDefinedName"
        >
          添加名称
        </button>
      </div>

      <div class="et-list">
        <p v-if="!nameEntries.length" class="et-empty">尚未定义任何名称。定义后可在公式中直接写 =SUM(Items)。</p>
        <div v-for="[nm, refStr] in nameEntries" :key="nm" class="et-item et-name-item" :data-name="nm">
          <div class="et-item-main">
            <div class="et-item-head">
              <b>{{ nm }}</b>
              <code class="et-badge">{{ refStr }}</code>
            </div>
          </div>
          <button
            type="button"
            class="et-danger"
            aria-label="删除名称"
            :disabled="readonly"
            @click="removeDefinedName(nm)"
          >
            删除
          </button>
        </div>
      </div>

      <hr class="et-sep" />

      <div class="et-eval">
        <div class="et-meta">
          <span><b>公式求值器</b>（当前 {{ selectedBare }}）</span>
          <div class="et-inline">
            <button type="button" class="et-mini" :disabled="!evalSteps.length" @click="stepForward">
              {{ stepLimit === null || stepLimit >= evalSteps.length ? '单步演示' : '下一步' }}
            </button>
            <button
              v-if="stepLimit !== null"
              type="button"
              class="et-mini"
              @click="stepLimit = null"
            >
              全部
            </button>
          </div>
        </div>
        <input
          v-model="evalExpr"
          class="et-eval-input"
          aria-label="求值公式"
          placeholder="选择公式单元格或输入如 =SUM(Items)"
        />
        <ol v-if="visibleEvalSteps.length" class="et-eval-steps">
          <li v-for="(st, idx) in visibleEvalSteps" :key="idx">
            <div class="et-step-head">
              <span class="et-tag">{{ idx + 1 }}. {{ st.step }}</span>
              <strong class="et-step-res">{{ st.result }}</strong>
            </div>
            <code class="et-step-expr">{{ st.expr }}</code>
          </li>
        </ol>
        <p v-else class="et-empty">选中含公式的单元格或在上方输入公式即可查看分步求值过程。</p>
      </div>
    </section>
  </div>
</template>

<style scoped>
.et-root {
  display: flex;
  flex-direction: column;
  gap: 8px;
  font-size: 12px;
  color: inherit;
}
.et-tabs {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 3px;
  background: rgba(0, 0, 0, 0.05);
  padding: 3px;
  border-radius: 5px;
}
.et-tabs button {
  padding: 5px 4px;
  border-radius: 4px;
  font-size: 11px;
  font-weight: 500;
}
.et-tabs button.active {
  background: #3a8056;
  color: #fff;
}
.et-section {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.et-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 11px;
  color: #555;
}
.et-form {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 8px;
  border: 1px solid var(--edge, #d1d5db);
  border-radius: 5px;
  background: rgba(255, 255, 255, 0.65);
}
.et-field {
  display: flex;
  flex-direction: column;
  gap: 2px;
  font-size: 11px;
}
.et-field input,
.et-field select,
.et-eval-input,
.et-chart-title {
  width: 100%;
  padding: 4px 6px;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  background: #fff;
  color: #1f2937;
  min-width: 0;
}
.et-grid-2 {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 6px;
}
.et-inline {
  display: flex;
  align-items: center;
  gap: 4px;
}
.et-primary {
  background: #3a8056;
  color: #fff;
  border-radius: 4px;
  padding: 5px 8px;
  font-weight: 500;
}
.et-primary:hover:enabled {
  background: #2f6b47;
}
.et-primary:disabled {
  background: #9ca3af;
  color: #f3f4f6;
}
.et-mini {
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  padding: 3px 6px;
  font-size: 11px;
  background: #fff;
  color: #374151;
}
.et-danger {
  color: #b91c1c;
  border: 1px solid #fecaca;
  border-radius: 4px;
  padding: 2px 6px;
  font-size: 11px;
  flex: none;
}
.et-danger:hover:enabled {
  background: #fee2e2;
}
.et-err {
  margin: 0;
  color: #b91c1c;
  font-size: 11px;
}
.et-list {
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.et-list h4 {
  margin: 0;
  font-size: 12px;
  font-weight: 600;
}
.et-empty,
.et-hint {
  margin: 0;
  font-size: 11px;
  color: #6b7280;
}
.et-item {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 6px;
  padding: 6px 8px;
  border: 1px solid var(--edge, #d1d5db);
  border-radius: 5px;
  background: #fff;
  color: #1f2937;
}
.et-item-main {
  display: flex;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
  flex: 1;
}
.et-item-head {
  display: flex;
  align-items: center;
  gap: 5px;
  flex-wrap: wrap;
}
.et-badge {
  background: #eef6f1;
  color: #215737;
  padding: 1px 5px;
  border-radius: 3px;
  font-size: 11px;
  word-break: break-all;
}
.et-tag {
  background: #f3f4f6;
  color: #374151;
  padding: 1px 5px;
  border-radius: 3px;
  font-size: 10px;
}
.et-detail {
  color: #374151;
  word-break: break-all;
}
.et-prompt {
  color: #6b7280;
}
.et-chart-card {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 8px;
  border: 1px solid var(--edge, #d1d5db);
  border-radius: 6px;
  background: #fff;
  color: #1f2937;
}
.et-chart-head {
  display: flex;
  align-items: center;
  gap: 6px;
}
.et-chart-title {
  font-weight: 600;
  font-size: 12px;
}
.et-chart-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
}
.et-type-switch {
  display: inline-flex;
  gap: 2px;
}
.et-type-switch button {
  padding: 2px 6px;
  border: 1px solid #d1d5db;
  border-radius: 3px;
  font-size: 10px;
}
.et-type-switch button.active {
  background: #3a8056;
  border-color: #3a8056;
  color: #fff;
}
.et-svg-wrap {
  position: relative;
}
.et-chart-svg {
  width: 100%;
  height: auto;
  display: block;
  background: #fafafa;
  border-radius: 4px;
}
.et-tooltip {
  margin-top: 4px;
  font-size: 11px;
  color: #215737;
  background: #eef6f1;
  padding: 2px 6px;
  border-radius: 3px;
  text-align: center;
}
.et-sep {
  border: none;
  border-top: 1px solid var(--edge, #d1d5db);
  margin: 2px 0;
}
.et-eval {
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.et-eval-steps {
  margin: 0;
  padding: 0;
  list-style: none;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.et-eval-steps li {
  padding: 5px 7px;
  border: 1px solid #e5e7eb;
  border-radius: 4px;
  background: #fff;
  color: #1f2937;
  display: flex;
  flex-direction: column;
  gap: 2px;
}
.et-step-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
}
.et-step-res {
  color: #215737;
  font-size: 12px;
}
.et-step-expr {
  font-size: 11px;
  color: #4b5563;
  word-break: break-all;
}
</style>
