<script setup lang="ts">
import { computed, ref } from 'vue'
import {
  Copy,
  Scissors,
  Clipboard,
  PaintRoller,
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Superscript,
  Subscript,
  Highlighter,
  Baseline,
  Eraser,
  List,
  ListOrdered,
  ListTree,
  IndentDecrease,
  IndentIncrease,
  ArrowDownUp,
  Pilcrow,
  AlignLeft,
  AlignRight,
  AlignCenter,
  AlignJustify,
  PaintBucket,
  SquareDashed,
  ChevronDown,
  CaseSensitive,
  SquareDashedMousePointer,
  AlignVerticalJustifyStart,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  WrapText,
  Merge,
  Sigma,
  ArrowDownAZ,
  ArrowUpAZ,
  Funnel,
  Percent,
  Table2,
  Grid2X2,
  TableProperties,
  SquarePlus,
  PanelsTopLeft,
  Presentation,
  TextCursorInput,
  Image,
  Shapes,
  RectangleHorizontal,
  Circle,
  ArrowRight,
  Star,
  MessageSquare,
  History,
  FilePenLine,
  Sparkles,
  Plus,
  Minus,
  Search,
  Ruler,
  Printer,
  FileDown,
  FolderOpen,
  RotateCcw,
} from '@lucide/vue'
import { get, fmt, panel, target, readonly, setValue, actor, mode, team, pending } from './session'
const emit = defineEmits<{ action: [name: string] }>()
defineProps<{ tab: string }>()
const sheet = computed(() => fmt.value === 'xlsx'),
  ppt = computed(() => fmt.value === 'pptx')
const key = (k: string) => target.value + '@' + k
const prop = (k: string) => get(key(k))
function set(k: string, v: string) {
  setValue(key(k), v)
}
const size = computed(() =>
  Number(
    prop('size') || (sheet.value ? 11 : ppt.value ? (target.value.startsWith('title') ? 36 : 20) : 10.5),
  ),
)
const font = computed(() => prop('font') || (sheet.value ? 'Calibri' : '等线'))
const fonts = ['等线', '宋体', '黑体', '微软雅黑', '楷体', 'Calibri', 'Arial', 'Times New Roman']
const sizes: Record<string, string> = {
  初号: '42',
  小初: '36',
  一号: '26',
  二号: '22',
  三号: '16',
  四号: '14',
  小四: '12',
  五号: '10.5',
  小五: '9',
}
const active = computed(() => !readonly.value && mode.value === '编辑')
const styles = [
  ['正文', '10.5'],
  ['无间距', '11'],
  ['标题 1', '22'],
  ['标题 2', '18'],
  ['标题 3', '16'],
]
const pop = ref(false)
const color = ref<HTMLInputElement>()
function reset() {
  for (const k of ['bold', 'italic', 'underline', 'strike', 'color', 'fill', 'font', 'size', 'align'])
    if (prop(k)) set(k, '')
}
</script>
<template>
  <div class="ribbon" :class="{ sheet, ppt }">
    <template v-if="tab === '开始'">
      <div class="group clip">
        <div>
          <button title="复制" @click="emit('action', '复制')"><Copy /></button
          ><button title="剪切" :disabled="!active" @click="emit('action', '剪切')"><Scissors /></button>
        </div>
        <div>
          <button title="粘贴" :disabled="!active" @click="emit('action', '粘贴')"><Clipboard /></button
          ><button title="格式刷" disabled><PaintRoller /></button>
        </div>
      </div>
      <div class="group add" v-if="ppt">
        <button class="big" :disabled="!active" @click="emit('action', '新幻灯片')">
          <SquarePlus />添加幻灯片<ChevronDown />
        </button>
        <div>
          <button title="版式" disabled><PanelsTopLeft /></button
          ><button title="幻灯片放映" @click="emit('action', '放映')"><Presentation /></button>
        </div>
      </div>
      <div class="group fonts">
        <div>
          <select
            aria-label="字体"
            :disabled="!active"
            :value="font"
            @change="set('font', ($event.target as HTMLSelectElement).value)"
          >
            <option v-for="f in fonts">{{ f }}</option>
          </select>
          <select
            aria-label="字号"
            :disabled="!active"
            :value="String(size)"
            @change="set('size', ($event.target as HTMLSelectElement).value)"
          >
            <option v-if="!sheet && !ppt" v-for="(n, label) in sizes" :value="n">{{ label }}</option>
            <option
              v-for="n in [
                8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96,
              ]"
              :value="n"
            >
              {{ n }}
            </option>
          </select>
          <button
            title="增大字号"
            :disabled="!active"
            @click="set('size', String(Math.min(96, Math.floor(size) + 2)))"
          >
            A<sup>⌃</sup></button
          ><button
            title="减小字号"
            :disabled="!active"
            @click="set('size', String(Math.max(8, Math.floor(size) - 2)))"
          >
            A<sup>⌄</sup>
          </button>
          <button disabled title="大小写"><CaseSensitive /><ChevronDown /></button>
        </div>
        <div>
          <button
            v-for="(icon, k) in { bold: Bold, italic: Italic, underline: Underline, strike: Strikethrough }"
            :title="{ bold: '加粗', italic: '斜体', underline: '下划线', strike: '删除线' }[k]"
            :disabled="!active"
            :class="{ on: prop(k) }"
            @click="set(k, prop(k) ? '' : '1')"
          >
            <component :is="icon" />
          </button>
          <button disabled title="上标"><Superscript /></button
          ><button v-if="!sheet" disabled title="下标"><Subscript /></button>
          <button title="突出显示" :disabled="!active" @click="set('fill', prop('fill') ? '' : '#fff28a')">
            <Highlighter style="border-bottom: 2px solid #f1df00" /><ChevronDown />
          </button>
          <button title="字体颜色" :disabled="!active" @click="color?.click()">
            <Baseline :style="{ borderBottom: '2px solid ' + (prop('color') || '#222') }" /><ChevronDown />
          </button>
          <input
            ref="color"
            hidden
            type="color"
            @change="set('color', ($event.target as HTMLInputElement).value)"
          />
          <button title="清除格式" :disabled="!active" @click="reset"><Eraser /></button>
        </div>
      </div>
      <div class="group paragraph">
        <div v-if="!sheet">
          <button disabled v-for="icon in [List, ListOrdered, ListTree]">
            <component :is="icon" /><ChevronDown /></button
          ><button disabled><IndentDecrease /></button><button disabled><IndentIncrease /></button
          ><button disabled><ArrowDownUp /><ChevronDown /></button><button disabled><Pilcrow /></button>
        </div>
        <div v-else>
          <button
            disabled
            v-for="icon in [
              AlignVerticalJustifyStart,
              AlignVerticalJustifyCenter,
              AlignVerticalJustifyEnd,
              WrapText,
              Merge,
            ]"
          >
            <component :is="icon" />
          </button>
        </div>
        <div>
          <button
            v-for="(icon, k) in {
              left: AlignLeft,
              center: AlignCenter,
              right: AlignRight,
              justify: AlignJustify,
            }"
            :title="{ left: '左对齐', center: '居中', right: '右对齐', justify: '两端对齐' }[k]"
            :disabled="!active"
            :class="{ on: (prop('align') || (ppt ? 'center' : sheet ? 'left' : 'justify')) === k }"
            @click="set('align', k)"
          >
            <component :is="icon" />
          </button>
          <button v-if="!sheet" disabled><Pilcrow /><ChevronDown /></button
          ><button :disabled="!active" @click="set('fill', prop('fill') ? '' : '#d9ebff')" title="底纹">
            <PaintBucket /><ChevronDown /></button
          ><button disabled><SquareDashed /><ChevronDown /></button>
        </div>
      </div>
      <template v-if="sheet">
        <div class="group">
          <div>
            <button title="自动求和" :disabled="!active" @click="emit('action', '求和')">
              <Sigma /><ChevronDown /></button
            ><button disabled><SquareDashed /></button>
          </div>
          <div>
            <button disabled><Eraser /><ChevronDown /></button>
          </div>
        </div>
        <div class="group">
          <div>
            <button disabled><ArrowDownAZ /></button><button disabled><ArrowUpAZ /></button>
          </div>
          <div>
            <button disabled><Funnel /></button><button disabled><List /></button>
          </div>
        </div>
        <div class="group number">
          <select disabled>
            <option>常规</option>
          </select>
          <div>
            <button disabled>￥</button><button disabled><Percent /></button><button disabled>❜</button
            ><button disabled>.00</button><button disabled>.0</button>
          </div>
        </div>
        <div class="group">
          <div>
            <button disabled><Table2 /><ChevronDown /></button><button disabled><Grid2X2 /></button>
          </div>
          <div>
            <button disabled><TableProperties /><ChevronDown /></button><button disabled>格式</button>
          </div>
        </div>
        <div class="swatches">
          <button
            v-for="(v, k) in { 常规: '', 中性: '#ffeba0', 坏: '#ffc8ce', 好: '#c6efce' }"
            :disabled="!active"
            :style="{ background: v }"
            @click="set('fill', v)"
          >
            {{ k }}
          </button>
        </div>
      </template>
      <template v-else-if="ppt"
        ><div class="group add">
          <button class="big" @click="emit('action', '文本框')">
            <TextCursorInput />文本框<ChevronDown /></button
          ><button class="big" disabled><Image />图片<ChevronDown /></button>
        </div>
        <div class="group shapes">
          <div>
            <button v-for="icon in [RectangleHorizontal, Circle, ArrowRight, Plus, Minus]" disabled>
              <component :is="icon" />
            </button>
          </div>
          <div>
            <button v-for="icon in [Star, Shapes, MessageSquare, SquareDashed, ArrowRight]" disabled>
              <component :is="icon" />
            </button>
          </div></div
      ></template>
      <div v-else class="gallery">
        <button
          v-for="([label, n], i) in styles"
          :style="{ fontSize: [14, 14, 23, 20, 17][i] + 'px' }"
          :class="{ chosen: size === Number(n) }"
          :disabled="!active"
          @click="set('size', n)"
        >
          {{ label }}</button><button @click="pop = !pop" title="样式列表"><ChevronDown /></button>
      </div>
      <div v-if="pop" class="pop">
        <button
          v-for="[label, n] in styles"
          @click="
            () => {
              set('size', n)
              pop = false
            }
          "
        >
          {{ label }}
        </button>
      </div>
      <div class="group last">
        <button disabled><CaseSensitive /></button
        ><button title="查找" @click="panel = '查找'"><SquareDashedMousePointer /></button>
      </div>
    </template>
    <template v-else-if="tab === '文件'">
      <button v-if="team !== 'demo'" class="cmd" @click="emit('action', '团队')">
        <FolderOpen />返回团队
      </button>
      <template v-else
        ><a v-for="(label, id) in { docx: '文字', xlsx: '表格', pptx: '演示' }" :href="'/office/' + id">{{
          label
        }}</a></template
      >
      <button class="cmd" @click="emit('action', '打印')"><Printer />打印</button>
      <button v-if="actor.role !== 'view'" class="cmd" @click="emit('action', '下载')">
        <FileDown />导出草稿 JSON
      </button>
      <a href="/office-static/core-office-source.zip" target="_blank" rel="noopener">源码 · AGPLv3</a>
    </template>
    <template v-else-if="tab === '协作'">
      <button
        v-for="(icon, k) in { 讨论: MessageSquare, 修订: FilePenLine, 历史: History }"
        class="cmd"
        :disabled="actor.role === 'view'"
        @click="panel = k"
      >
        <component :is="icon" />{{ k }}
      </button>
      <button
        class="cmd"
        :disabled="actor.role === 'view' || !!pending"
        @click="mode = mode === '建议' ? '编辑' : '建议'"
      >
        {{ mode === '建议' ? '退出建议' : '建议模式' }}
      </button>
      <button class="cmd" @click="panel = 'AI 助手'"><Sparkles />AI 助手</button>
    </template>
    <template v-else-if="tab === '视图'">
      <button
        v-for="(icon, k) in { 查找: Search, 缩小: Minus, 放大: Plus, 还原: RotateCcw, 标尺: Ruler }"
        v-show="k !== '标尺' || fmt === 'docx'"
        class="cmd"
        @click="emit('action', k)"
      >
        <component :is="icon" />{{ k }}
      </button>
    </template>
    <template v-else-if="tab === '插入'"
      ><button v-if="ppt" class="cmd" @click="emit('action', '新幻灯片')" :disabled="!active">
        <SquarePlus />添加幻灯片</button
      ><button class="cmd" @click="panel = '讨论'" :disabled="actor.role === 'view'">
        <MessageSquare />批注</button
      ><button disabled class="cmd"><Image />图片</button
      ><button disabled class="cmd"><Table2 />表格</button></template
    >
  </div>
</template>
