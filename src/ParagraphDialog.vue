<script setup lang="ts">
import { computed, onMounted, ref } from 'vue'
import { X } from '@lucide/vue'
import type { Styles } from './wordModel'
import { readonly } from './session'
const props = defineProps<{ initial: Styles; stale: boolean; inTable: boolean }>()
const emit = defineEmits<{ apply: [patch: Styles]; openTabs: []; close: [] }>()
const dialog = ref<HTMLDialogElement>()
const tab = ref('缩进和间距')
const settings = ref<Styles>({ ...props.initial })
const touched = new Set<string>()
const defaults: Styles = { align: 'left', line: '1.5', lineRule: 'auto' }
const flags = { widow: '孤行控制', keepNext: '与下段同页', keepLines: '段中不分页', break: '段前分页' }
const numeric = {
  indent: '左侧缩进',
  rightIndent: '右侧缩进',
  first: '首行缩进',
  before: '段前间距',
  after: '段后间距',
}
function set(k: string, value: string) {
  settings.value[k] = value
  touched.add(k)
}
const specialKind = computed(() => {
  const f = Number(settings.value.first || 0)
  return f > 0 ? 'first' : f < 0 ? 'hanging' : 'none'
})
function changeSpecial(kind: string) {
  const curAbs = Math.abs(Number(settings.value.first || 0)) || 24
  if (kind === 'none') {
    set('first', '')
  } else if (kind === 'first') {
    set('first', String(curAbs))
  } else if (kind === 'hanging') {
    set('first', String(-curAbs))
    if (Number(settings.value.indent || 0) < curAbs) set('indent', String(curAbs))
  }
}
function changeLineRule(rule: string) {
  set('lineRule', rule === 'auto' ? '' : rule)
  if (rule === 'atLeast' || rule === 'exact') {
    const cur = Number(settings.value.line || 0)
    if (cur < 6 || cur > 120) set('line', '20')
  } else {
    const cur = Number(settings.value.line || 0)
    if (cur > 6 || cur < 0.5) set('line', '1.5')
  }
}
function changeList(e: Event) {
  const v = (e.target as HTMLSelectElement).value
  const kind = ['disc', 'circle', 'square'].includes(v) ? 'bullet' : v ? 'number' : ''
  set('listStyle', v)
  set('list', kind)
  if (kind !== 'number') set('listStart', '')
}
function apply() {
  if (props.stale || readonly.value) return
  const patch: Styles = {}
  for (const k of touched) {
    const v = settings.value[k]
    if (v !== props.initial[k]) patch[k] = v
  }
  emit('apply', patch)
}
const sample = computed<Record<string, string>>(() => {
  const a = settings.value
  const rule = a.lineRule || 'auto'
  return {
    textAlign: a.align || 'left',
    lineHeight:
      a.line && (rule === 'exact' || rule === 'atLeast') ? a.line + 'pt' : a.line || '1.5',
    marginLeft: Math.min(130, Number(a.indent) || 0) / 2 + 'px',
    marginRight: Math.min(130, Number(a.rightIndent) || 0) / 2 + 'px',
    textIndent: Math.max(-50, Math.min(100, Number(a.first) || 0)) / 2 + 'px',
    marginTop: Math.min(40, Number(a.before) || 0) / 2 + 'px',
    marginBottom: Math.min(40, Number(a.after) || 0) / 2 + 'px',
  }
})
onMounted(() => dialog.value?.showModal())
</script>
<template>
  <dialog
    ref="dialog"
    class="paragraph-dialog"
    aria-labelledby="paragraph-title"
    @cancel.prevent="emit('close')"
    @keydown.stop
  >
    <form @submit.prevent="apply">
      <header>
        <h2 id="paragraph-title">段落</h2>
        <button type="button" aria-label="关闭段落设置" @click="emit('close')"><X /></button>
      </header>
      <div class="para-tabs">
        <button
          v-for="name in ['缩进和间距', '换行和分页']"
          :key="name"
          type="button"
          :aria-pressed="tab === name"
          @click="tab = name"
        >
          {{ name }}
        </button>
      </div>
      <div class="para-body">
        <fieldset :disabled="readonly" v-show="tab === '缩进和间距'">
          <legend>常规</legend>
          <div class="para-fields">
            <label
              >对齐方式<select
                :value="settings.align || defaults.align"
                @change="set('align', ($event.target as HTMLSelectElement).value)"
              >
                <option value="left">左对齐</option>
                <option value="center">居中</option>
                <option value="right">右对齐</option>
                <option value="justify">两端对齐</option>
              </select></label
            >
            <label
              >行距规则<select
                aria-label="行距规则"
                :value="settings.lineRule || 'auto'"
                @change="changeLineRule(($event.target as HTMLSelectElement).value)"
              >
                <option value="auto">多倍行距</option>
                <option value="atLeast">最小值</option>
                <option value="exact">固定值</option>
              </select></label
            >
            <label v-if="(settings.lineRule || 'auto') === 'auto'"
              >行距<select
                :value="settings.line || defaults.line"
                @change="set('line', ($event.target as HTMLSelectElement).value)"
              >
                <option
                  v-for="n in [
                    ...new Set(['1', '1.15', '1.5', '2', '2.5', '3', settings.line].filter(Boolean)),
                  ]"
                  :value="n"
                >
                  {{ n === '1' ? '单倍行距' : n + ' 倍' }}
                </option>
              </select></label
            >
            <label v-else
              >行距设置值（磅）
              <input
                type="number"
                step="1"
                min="6"
                max="120"
                aria-label="行距设置值"
                :value="Number(settings.line || 20)"
                @change="
                  set(
                    'line',
                    String(
                      Math.max(6, Math.min(120, Math.round(($event.target as HTMLInputElement).valueAsNumber || 20))),
                    ),
                  )
                "
            /></label>
            <label
              >特殊缩进<select
                aria-label="特殊缩进"
                :value="specialKind"
                @change="changeSpecial(($event.target as HTMLSelectElement).value)"
              >
                <option value="none">无</option>
                <option value="first">首行缩进</option>
                <option value="hanging">悬挂缩进</option>
              </select></label
            >
          </div>
          <h3>缩进和间距（磅）</h3>
          <div class="para-fields">
            <label v-for="(label, k) in numeric" :key="k"
              >{{ label }}
              <input
                type="number"
                step="0.25"
                :min="k === 'first' ? -180 : 0"
                :max="Math.max(180, Number(initial[k] || 0) * 0.75)"
                :value="Number(settings[k] || 0) * 0.75"
                @change="
                  set(k, String(Math.round(($event.target as HTMLInputElement).valueAsNumber / 0.75) || ''))
                "
            /></label>
            <label
              >边框样式<select
                :value="settings.border"
                @change="set('border', ($event.target as HTMLSelectElement).value)"
              >
                <option value="">无边框</option>
                <option value="bottom">下边框</option>
                <option value="left">左边框</option>
                <option value="box">外框</option>
              </select></label
            >
            <label
              >列表样式<select :value="settings.listStyle" @change="changeList">
                <option value="">默认</option>
                <option
                  v-for="(label, k) in {
                    disc: '实心圆点',
                    circle: '空心圆',
                    square: '方块',
                    decimal: '数字',
                    roman: '罗马数字',
                    alpha: '字母',
                    cjk: '中文',
                  }"
                  :value="k"
                >
                  {{ label }}
                </option>
              </select></label
            >
          </div>
          <label class="para-flag">
            <input
              type="checkbox"
              :checked="settings.contextual === '1'"
              @change="set('contextual', ($event.target as HTMLInputElement).checked ? '1' : '')"
            />相同样式的段落间不添加间距
          </label>
        </fieldset>
        <fieldset v-show="tab === '换行和分页'" :disabled="readonly || inTable">
          <legend>分页</legend>
          <label v-for="(label, k) in flags" class="para-flag" :key="k"
            ><input
              type="checkbox"
              :checked="settings[k] === '1'"
              @change="set(k, ($event.target as HTMLInputElement).checked ? '1' : k === 'break' ? '' : '0')"
            />{{ label }}</label
          >
          <p v-if="inTable">表格内按单元格内容自动换页。</p>
        </fieldset>
        <h3>预览</h3>
        <div class="para-sample">
          <div :style="sample">
            团队成员可以共同编辑这份文档。调整段落设置时，可在这里查看文字的对齐、缩进和间距。
          </div>
        </div>
        <p v-if="stale" role="alert">正文已更新，请关闭后重新选择段落。</p>
      </div>
      <footer>
        <button type="button" :disabled="readonly" @click="emit('openTabs')">制表位…</button>
        <button class="primary" :disabled="readonly || stale">确定</button
        ><button type="button" @click="emit('close')">取消</button>
      </footer>
    </form>
  </dialog>
</template>
