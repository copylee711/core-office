import { parseMath, linearMath } from './equation'
import { encodeModel, legacy, plain, type Block, type Styles, type WordModel } from './wordModel'
import { expandRange } from './formula'

type Step = Record<string, unknown>
export type Plan = { changes: { target: string; value: string }[]; rich?: string; preview: string[] }

function check(ok: unknown, why = '操作参数不匹配，请重新生成'): asserts ok {
  if (!ok) throw Error(why)
}
function string(x: unknown) {
  check(typeof x === 'string' && x.length <= 4000 && !/[\0\ufffc]/.test(x))
  return x
}
function attrs(x: unknown, keys: string) {
  check(x && typeof x === 'object' && !Array.isArray(x))
  const out: Styles = {}
  for (const [k, v] of Object.entries(x)) {
    check(keys.split(' ').includes(k), '不支持的属性 ' + k)
    out[k] = string(v)
  }
  return out
}
function patch(obj: Styles, changes: Styles) {
  for (const [k, v] of Object.entries(changes)) {
    if (v === '') delete obj[k]
    else obj[k] = v
  }
}
function paragraph(x: unknown): Block {
  const t = string(x)
  check(!/[\r\n]/.test(t))
  return { runs: t ? [{ t }] : [] }
}
function content(b: Block) {
  return b.runs.map((r) => r.t).join('')
}

function replace(b: Block, a: string, z: string) {
  check(a && !/[\r\n\ufffc]/.test(a + z))
  const source = content(b)
  const occurrences = source.split(a).length - 1
  check(
    occurrences <= 1000 && source.length + occurrences * (z.length - a.length) <= 50000,
    '替换量过大，请缩小范围',
  )
  let at = source.lastIndexOf(a)
  while (at >= 0) {
    const end = at + a.length
    let cursor = 0
    b.runs = b.runs.flatMap((r) => {
      const start = cursor
      cursor += r.t.length
      if (cursor <= at || start >= end) return [r]
      const t = (start <= at ? r.t.slice(0, at - start) + z : '') + r.t.slice(Math.max(0, end - start))
      return t ? [{ ...r, t }] : []
    })
    at = at >= a.length ? source.lastIndexOf(a, at - a.length) : -1
  }
}

function model(values: Styles): WordModel {
  return values._word ? JSON.parse(values._word) : structuredClone(legacy(values.body || '', values))
}
const cell = /^(?:s[1-9]\d?!)?[A-Z](?:[1-9]\d?|100)$/
export function inspect(fmt: string, v: Styles) {
  if (fmt === 'docx') {
    const doc = model(v)
    return [
      JSON.stringify(doc.page),
      ...doc.blocks.map((b, i) => {
        const { runs, ...props } = b
        return JSON.stringify([
          i + 1,
          props,
          runs
            .map((r) =>
              r.math ? '【公式 ' + linearMath(r.math) + '】' : r.paper ? '【域 ' + r.paper + '】' : r.t,
            )
            .join(''),
          runs.filter((r) => r.img).map((r) => r.alt || '图片'),
        ])
      }),
    ]
  }
  return Object.entries(v)
    .filter(([k]) =>
      fmt === 'xlsx'
        ? cell.test(k) || k === 'sheets'
        : /^(slides|slideOrder|theme|footer)$|^(title|subtitle|notes|extra|transition|bg|layout):\d+$/.test(
            k,
          ),
    )
    .map((x) => JSON.stringify(x))
}

export const tools: Styles = {
  docx: '第0行页面，其余[段号,属性,文字,图片]，cell为单元格列序/本行格数。段号从1起且固定。replace {from,to,find,text}区间全部替换；format {from,to,paragraph:{style:h1..h6|quote,align:left|center|right|justify,list:number|bullet,shading,first,line,before,after,break,tblHeader},font:{bold,italic,underline,size,font,color,fill}}；picture {from,to,set:{width,height,wrap:left|right|block,alt,rot}}；page {set:{header,footer,watermark,pageNum:bottom-center,bg,cols}}；insert {after,lines:[单行文字],style}在段号后新增段落；table {after,rows:[[字符串]]}插入矩形表，after=0表示文首。from和to都是含端点的数字，to默认from，不要在表格行内插入。toc {after}插入三级目录；equation {after,text}插入单行原生公式；note {from,text}给指定段尾加脚注；endnote {from,text}加尾注。',
  xlsx: 'write {values:{"A1":"内容","B2":"=SUM(B3:B6)"}}写数据或公式，非首张表使用s2!A1等实际前缀。format {range:"A1:C3",set:{bold,italic,align,wrap,border,color,fill,numfmt:percent|currency|fixed2}}。A1到Z100。freeze {sheet:"s1",rows:1,cols:0}冻结行列；chart {sheet:"s1",type:bar|line|pie,title,range:"A1:B4"}插图表。',
  pptx: 'slide {id:页ID,set:{title,subtitle,extra,notes,bg,layout:title|content|two|blank,transition:fade|slide|zoom,anim:fadeIn|riseUp}}；addSlide {set:同上}追加页；deck {set:{theme:blue|dark|light|warm|green,footer}}；master {set:{titleFont,bodyFont,titleColor,bodyColor,accentColor,defaultBg,logoText}}设置母版；order {ids:[按新顺序的所有页ID数字]}。',
}

const names: Styles = {
  freeze: '冻结行列',
  titleFont: '标题字体',
  bodyFont: '正文字体',
  titleColor: '标题颜色',
  bodyColor: '正文颜色',
  accentColor: '强调色',
  defaultBg: '背景',
  logoText: '标识文字',
  header: '页眉',
  footer: '页脚',
  watermark: '水印',
  pageNum: '页码',
  bg: '背景',
  cols: '分栏',
  style: '样式',
  align: '对齐',
  list: '列表',
  shading: '底纹',
  first: '首行',
  line: '行距',
  before: '段前',
  after: '段后',
  break: '分页',
  tblHeader: '重复表头',
  bold: '加粗',
  italic: '斜体',
  underline: '下划线',
  size: '字号',
  font: '字体',
  color: '颜色',
  fill: '填充',
  width: '宽度',
  height: '高度',
  wrap: '环绕',
  alt: '替代文字',
  rot: '旋转',
  numfmt: '数字格式',
  border: '边框',
  title: '标题',
  subtitle: '副标题',
  notes: '演讲备注',
  extra: '补充内容',
  layout: '版式',
  anim: '动画',
  transition: '切换方式',
  theme: '主题',
  slides: '页数',
  slideOrder: '顺序',
}
function describe(props: unknown) {
  return Object.entries(props || {})
    .map(([key, v]) => (names[key] || key) + ' ' + (v || '清除'))
    .join('，')
}
function label(target: string) {
  const [name, attr] = target.split('@')
  const [field, id] = name.split(':')
  return (id ? '第 ' + id + ' 页 ' : '') + (names[field] || field) + (attr ? ' ' + (names[attr] || attr) : '')
}
export function compile(fmt: string, values: Styles, steps: unknown): Plan {
  check(Array.isArray(steps) && steps.length > 0 && steps.length <= 60, '每次任务须有 1 至 60 步')
  const preview: string[] = []
  const changes: Plan['changes'] = []
  const draft = { ...values }
  const write = (target: string, value: string) => {
    if (fmt === 'xlsx' && target.includes('!')) {
      check(
        JSON.parse(values.sheets || '[]').some((s: { id: string }) => s.id === target.split('!')[0]),
        '工作表不存在',
      )
    }
    if ((draft[target] || '') === value) return
    preview.push(label(target) + ' · ' + (draft[target] || '空') + ' → ' + (value || '清空'))
    draft[target] = value
    changes.push({ target, value })
    check(changes.length <= 250, '超过 250 项，请分批执行')
  }
  const doc = fmt === 'docx' ? model(values) : undefined
  const extra = new Map<number, Block[]>()
  for (const op of steps as Step[]) {
    check(op && typeof op === 'object')
    const { tool } = op
    if (doc) {
      const blocks = doc.blocks
      if (tool === 'page') {
        const props = attrs(op.set, 'header footer watermark pageNum bg cols')
        patch(doc.page as unknown as Styles, props)
        preview.push('页面 · ' + describe(props))
      } else if (tool === 'note' || tool === 'endnote') {
        const at = Number(op.from),
          text = string(op.text)
        check(
          Number.isInteger(at) &&
            at > 0 &&
            at <= blocks.length &&
            text.trim() &&
            text.length <= 800 &&
            !/[\r\n]/.test(text) &&
            blocks[at - 1].vmerge !== 'continue',
        )
        const key = 'a' + crypto.randomUUID().replaceAll('-', '')
        blocks[at - 1].runs.push({ t: '\ufffc', paper: JSON.stringify([tool, key, text]) })
        preview.push('第 ' + at + ' 段' + (tool === 'note' ? '脚注' : '尾注') + ' · ' + text)
      } else if (tool === 'insert' || tool === 'table' || tool === 'equation' || tool === 'toc') {
        const after = Number(op.after)
        check(
          Number.isInteger(after) &&
            after >= 0 &&
            after <= blocks.length &&
            (!blocks[after]?.cell || String(blocks[after].cell).startsWith('1/')),
        )
        const list = extra.get(after) || []
        if (tool === 'equation' || tool === 'toc') {
          const atom: Styles = { t: '\ufffc' }
          if (tool === 'equation') atom.math = parseMath(string(op.text))
          else atom.paper = JSON.stringify(['toc', '3', 'dots', '1', '1'])
          list.push({ runs: [atom] })
          extra.set(after, list)
          preview.push(
            (after ? '第 ' + after + ' 段后' : '文首') +
              (tool === 'toc' ? '插入目录' : '插入公式 · ' + op.text),
          )
          continue
        }
        if (tool === 'insert') {
          check(Array.isArray(op.lines))
          for (const t of op.lines)
            list.push({ ...paragraph(t), ...(op.style ? { style: string(op.style) } : {}) })
        } else {
          const rows = op.rows
          check(
            Array.isArray(rows) &&
              rows.length &&
              Array.isArray(rows[0]) &&
              rows[0].length > 0 &&
              rows[0].length <= 16,
          )
          if (blocks[after - 1]?.cell || list.at(-1)?.cell) list.push(paragraph(''))
          rows.forEach((row, i) => {
            check(Array.isArray(row) && row.length === rows[0].length)
            row.forEach((t, j) =>
              list.push({
                ...paragraph(t),
                cell: j + 1 + '/' + row.length,
                ...(i ? {} : { ...(j ? {} : { tblHeader: '1' }), shading: '#e8eff9' }),
              }),
            )
          })
          if (blocks[after]?.cell) list.push(paragraph(''))
        }
        extra.set(after, list)
        preview.push(
          (after ? '第 ' + after + ' 段后' : '文首') +
            (tool === 'insert'
              ? '新增段落 ' + (op.style || '') + ' · ' + (op.lines as string[]).join(' / ')
              : '插入表格 · ' + (op.rows as string[][]).map((row) => row.join(' ｜ ')).join('\n')),
        )
      } else {
        const start = Number(op.from),
          end = Number(op.to ?? start)
        check(
          Number.isInteger(start) &&
            Number.isInteger(end) &&
            start > 0 &&
            start <= end &&
            end <= blocks.length,
        )
        let count = 0
        for (const b of blocks.slice(start - 1, end)) {
          const before = JSON.stringify(b)
          if (tool === 'replace') replace(b, string(op.find), string(op.text))
          else if (tool === 'format') {
            patch(
              b as unknown as Styles,
              attrs(op.paragraph ?? {}, 'style align list shading first line before after break tblHeader'),
            )
            const props = attrs(op.font ?? {}, 'bold italic underline size font color fill')
            for (const r of b.runs) if (r.t !== '\ufffc') patch(r, props)
          } else if (tool === 'picture') {
            for (const r of b.runs) if (r.img) patch(r, attrs(op.set, 'width height wrap alt rot'))
          } else throw Error('无法执行 ' + String(tool))
          if (before !== JSON.stringify(b)) count++
        }
        const detail =
          tool === 'replace'
            ? '替换「' + op.find + '」为「' + op.text + '」'
            : tool === 'picture'
              ? '图片 ' + describe(op.set)
              : [describe(op.paragraph), describe(op.font)].filter(Boolean).join('，')
        preview.push(
          '第 ' + start + (start === end ? '' : '–' + end) + ' 段 · ' + detail + '（修改 ' + count + ' 段）',
        )
      }
    } else if (fmt === 'xlsx') {
      if (tool === 'freeze' || tool === 'chart') {
        const sheet = string(op.sheet || 's1')
        check(
          /^s[1-9]\d?$/.test(sheet) &&
            JSON.parse(values.sheets || '[{"id":"s1"}]').some((item: { id: string }) => item.id === sheet),
          '工作表不存在',
        )
        if (tool === 'freeze') {
          const rows = Number(op.rows || 0),
            cols = Number(op.cols || 0)
          check(
            Number.isInteger(rows) &&
              rows >= 0 &&
              rows <= 99 &&
              Number.isInteger(cols) &&
              cols >= 0 &&
              cols <= 25,
          )
          write((sheet === 's1' ? '' : sheet + '!') + 'freeze', rows || cols ? rows + ',' + cols : '')
        } else {
          const range = string(op.range),
            type = string(op.type),
            title = string(op.title || '')
          check(
            range.split(':').length === 2 &&
              range.split(':').every((c) => cell.test(c) && !c.includes('!')) &&
              ['bar', 'line', 'pie'].includes(type) &&
              title.length <= 80,
          )
          const charts = JSON.parse(draft.charts || '[]')
          check(charts.length < 8, '已有 8 张图表')
          charts.push({
            id: crypto.randomUUID().replaceAll('-', ''),
            sheet,
            range,
            type,
            title,
            x: 60,
            y: 60,
            w: 400,
            h: 260,
          })
          write('charts', JSON.stringify(charts))
          preview[preview.length - 1] =
            sheet +
            ' · ' +
            range +
            ' 新增' +
            ({ bar: '柱状图', line: '折线图', pie: '饼图' } as Styles)[type] +
            ' ' +
            title
        }
      } else if (tool === 'write') {
        check(op.values && typeof op.values === 'object')
        for (const [k, v] of Object.entries(op.values)) {
          check(cell.test(k))
          write(k, string(v))
        }
      } else {
        check(tool === 'format')
        const match = /^(s[1-9]\d?!)?([A-Z]\d{1,3})(?::([A-Z]\d{1,3}))?$/.exec(string(op.range))
        check(match && cell.test(match[2]) && cell.test(match[3] || match[2]))
        const props = attrs(op.set, 'bold italic align wrap border color fill numfmt')
        for (const c of expandRange(match[2], match[3] || match[2], match[1] || '')) {
          for (const [k, v] of Object.entries(props)) write(c + '@' + k, v)
        }
      }
    } else {
      check(fmt === 'pptx')
      const count = Number(draft.slides || 1)
      if (tool === 'master') {
        const props = attrs(op.set, 'titleFont bodyFont titleColor bodyColor accentColor defaultBg logoText')
        const before = changes.length
        write('master', JSON.stringify({ ...JSON.parse(draft.master || '{}'), ...props }))
        if (changes.length > before) preview[preview.length - 1] = '幻灯片母版 · ' + describe(props)
      } else if (tool === 'deck') {
        for (const [k, v] of Object.entries(attrs(op.set, 'theme footer'))) write(k, v)
      } else if (tool === 'order') {
        check(
          Array.isArray(op.ids) &&
            op.ids.length === count &&
            new Set(op.ids).size === count &&
            op.ids.every((i) => Number.isInteger(i) && i > 0 && i <= count),
        )
        write('slideOrder', JSON.stringify(op.ids))
      } else {
        check(tool === 'slide' || tool === 'addSlide')
        const id = tool === 'slide' ? Number(op.id) : count + 1
        if (tool === 'addSlide') {
          const order = draft.slideOrder
            ? JSON.parse(draft.slideOrder)
            : Array.from({ length: count }, (_, i) => i + 1)
          write('slides', String(id))
          write('slideOrder', JSON.stringify([...order, id]))
        }
        check(Number.isInteger(id) && id >= 1 && id <= Number(draft.slides || 1) && id <= 100)
        for (const [k, v] of Object.entries(
          attrs(op.set, 'title subtitle extra notes bg layout transition anim'),
        ))
          write(k + ':' + id, v)
      }
    }
  }
  if (doc) {
    doc.blocks = [...(extra.get(0) || []), ...doc.blocks.flatMap((b, i) => [b, ...(extra.get(i + 1) || [])])]
    const rich = encodeModel(doc)
    check(rich.length <= 440000 && plain(doc).length <= 50000, '修改后超过文档容量，请分批精简内容')
    check(rich !== encodeModel(model(values)), '没有匹配的内容或格式已相同')
    return { preview, changes: [{ target: 'body', value: plain(doc) }], rich }
  }
  check(changes.length, '没有需要修改的内容')
  return { preview, changes }
}
