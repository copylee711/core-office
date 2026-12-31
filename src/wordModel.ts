import { renderMath, parseMath, linearMath } from './equation'
import { Schema, type Node as PMNode, type MarkSpec, type NodeSpec } from 'prosemirror-model'
export type Styles = Record<string, string>
export type Block = { runs: Styles[]; [key: string]: string | Styles[] }
export type Layout = Partial<Record<'h1'|'h2'|'h3'|'h4'|'h5'|'h6',string>> & {
  w: number
  h: number
  top: number
  bottom: number
  left: number
  right: number
  header?: string
  footer?: string
  diffFirst?: string
  diffOddEven?: string
  headerFirst?: string
  footerFirst?: string
  headerEven?: string
  footerEven?: string
  pageNum?: string
  pageTotal?: string
  pageFormat?: string
  pageStart?: string
  watermark?: string
  bg?: string
  cols?: string
  colGap?: string
  colRule?: string
  tabStop?: string
  sections?: string
  headingNum?: string
  customStyles?: string
  fnFmt?: string
  enFmt?: string
  fnStart?: string
  enStart?: string
  citeStyle?: string
}
export type WordModel = { page: Layout; blocks: Block[] }
// Symmetric presets in CSS pixels at 96 dpi. Existing documents keep their stored layout.
export const marginPresets = [
  { name: '常规', vertical: 96, horizontal: 96 },
  { name: '窄', vertical: 48, horizontal: 48 },
  { name: '中等', vertical: 96, horizontal: 72 },
  { name: '宽', vertical: 96, horizontal: 192 },
  { name: 'Office 2003 默认值', vertical: 96, horizontal: 120 },
]
export const standard: Layout = { w: 794, h: 1123, top: 96, bottom: 96, left: 120, right: 120 }
const runCSS: Record<string, (v: string) => string> = {
  bold: (v) => 'font-weight:' + (v === '1' ? '700' : '400'),
  italic: (v) => 'font-style:' + (v === '1' ? 'italic' : 'normal'),
  underline: (v) => 'text-decoration:' + (v === '1' ? 'underline' : 'none'),
  strike: (v) => 'text-decoration:' + (v === '1' ? 'line-through' : 'none'),
  color: (v) => 'color:' + v,
  fill: (v) => 'background-color:' + v,
  font: (v) => 'font-family:"' + v + '"',
  size: (v) => 'font-size:' + v + 'pt',
  script: (v) => 'font-size:75%;vertical-align:' + (v === 'sup' ? 'super' : 'sub'),
  link: () => 'color:#1155cc;text-decoration:underline;cursor:pointer',
}
const paraAttrs = [
  'anchor',
  'align',
  'style',
  'list',
  'listStyle',
  'listStart',
  'break',
  'colBreak',
  'secBreak',
  'keepNext',
  'keepLines',
  'widow',
  'indent',
  'rightIndent',
  'first',
  'lineRule',
  'line',
  'before',
  'after',
  'contextual',
  'tabs',
  'shading',
  'border',
]
// Preserve local rich clipboard content without copying arbitrary HTML styles.
const markValue: Record<string, RegExp> = {
  color: /^#[0-9a-f]{6}$/i,
  fill: /^#[0-9a-f]{6}$/i,
  font: /^[\p{L}\p{N}_ .()（）+\-]{1,80}$/u,
  size: /^(?:[1-9]\d?|1[0-4]\d)(?:\.5)?$/,
  script: /^(sup|sub)$/,
}
const paraValue: Record<string, RegExp> = {
  anchor: /^[A-Za-z][A-Za-z0-9_]{0,35}$/,
  style: /^(h[1-6]|compact|quote|cs_[a-z0-9]{1,12})$/,
  align: /^(left|right|center|justify)$/,
  list: /^(number|bullet)$/,
  listStyle: /^(disc|circle|square|decimal|alpha|roman|cjk)$/,
  listStart: /^[1-9]\d{0,3}$/,
  break: /^1$/,
  colBreak: /^1$/,
  secBreak: /^(nextPage|continuous)$/,
  keepNext: /^[01]$/,
  keepLines: /^[01]$/,
  widow: /^[01]$/,
  rightIndent: /^\d{1,3}$/,
  first: /^-?\d{1,3}$/,
  lineRule: /^(auto|atLeast|exact)$/,
  line: /^(?:[1-9]\d{0,2}(?:\.\d{1,2})?|0\.\d+)$/,
  contextual: /^[01]$/,
  tabs: /^[^\x00-\x1f]{1,300}$/,
  shading: markValue.fill,
  border: /^(bottom|box|left)$/,
}
export const marks: Record<string, MarkSpec> = {}
export const markKeys = Object.keys(runCSS)
const tags: Record<string, string> = { bold: 'strong', italic: 'em', underline: 'u', strike: 's' }
for (const [name, css] of Object.entries(runCSS)) {
  const tag = tags[name]
  if (name === 'link') {
    marks[name] = {
      attrs: { v: { default: '' } },
      inclusive: false,
      parseDOM: [
        {
          tag: 'a[href]',
          getAttrs: (el) => {
            const h = (el as HTMLElement).getAttribute('href') || ''
            return /^(?:https?:\/\/|mailto:)/.test(h) ? { v: h } : false
          },
        },
      ],
      toDOM: (mark) => [
        'a',
        { href: mark.attrs.v, class: 'word-link', rel: 'noopener noreferrer', title: mark.attrs.v },
        0,
      ],
    }
  } else {
    marks[name] = {
      attrs: { v: { default: '1' } },
      parseDOM: [
        {
          tag: `[data-office-${name}]`,
          getAttrs(el) {
            const v = el.getAttribute('data-office-' + name) || ''
            return (markValue[name] || /^[01]$/).test(v) ? { v } : false
          },
        },
        ...(tag ? [{ tag }] : []),
        ...(name === 'bold' ? [{ tag: 'b' }] : name === 'italic' ? [{ tag: 'i' }] : []),
      ],
      toDOM: (mark) => [
        tag || 'span',
        { ['data-office-' + name]: mark.attrs.v, style: css(mark.attrs.v) },
        0,
      ],
    }
  }
}
const paragraph: NodeSpec = {
  group: 'block',
  content: 'inline*',
  attrs: Object.fromEntries(paraAttrs.map((k) => [k, { default: '' }])),
  parseDOM: [
    {
      tag: 'p',
      getAttrs(el) {
        const values: Styles = {}
        for (const key of paraAttrs) {
          const v = el.getAttribute('data-p-' + key)
          if (v && (paraValue[key] || /^\d{1,3}$/).test(v)) values[key] = v
        }
        return values
      },
    },
    ...[1, 2, 3, 4, 5, 6].map((i) => ({ tag: 'h' + i, attrs: { style: 'h' + i } })),
  ],
  toDOM(node) {
    const a = node.attrs
    const lineCss =
      a.line &&
      'line-height:' + (a.lineRule === 'exact' || a.lineRule === 'atLeast' ? a.line + 'pt' : a.line)
    const tabPx = a.tabs ? Number(String(a.tabs).split(':')[0]) || 0 : 0
    const css = [
      a.align && 'text-align:' + a.align,
      a.indent && 'padding-left:' + a.indent + 'px',
      a.rightIndent && 'padding-right:' + a.rightIndent + 'px',
      a.first && 'text-indent:' + a.first + 'px',
      lineCss,
      a.before && 'padding-top:' + a.before + 'px',
      a.after && 'padding-bottom:' + a.after + 'px',
      a.shading && 'background-color:' + a.shading,
      tabPx > 0 && 'tab-size:' + Math.max(2, Math.round(tabPx / 8)),
      a.list === 'number' && a.listStart && 'counter-set:item ' + Math.max(0, Number(a.listStart) - 1),
    ]
      .filter(Boolean)
      .join(';')
    return [
      'p',
      {
        ...Object.fromEntries(paraAttrs.filter((k) => a[k]).map((k) => ['data-p-' + k, a[k]])),
        class: [
          a.style,
          a.list,
          a.listStyle ? 'ls-' + a.listStyle : '',
          a.break ? 'manual-break' : '',
          a.colBreak ? 'col-break' : '',
          a.secBreak ? 'sec-break sec-break-' + a.secBreak : '',
          a.border ? 'bdr-' + a.border : '',
        ]
          .filter(Boolean)
          .join(' '),
        style: css,
      },
      0,
    ]
  },
}
export const schema = new Schema({
  nodes: {
    doc: { content: 'block+' },
    paragraph,
    cell: {
      content: 'paragraph',
      isolating: true,
      attrs: { span: { default: 1 }, vmerge: { default: '' }, colW: { default: '' } },
      toDOM: (n) => [
        'div',
        {
          class: 'table-cell' + (n.attrs.vmerge ? ' vmerge-' + n.attrs.vmerge : ''),
          'data-vmerge': n.attrs.vmerge || undefined,
          'data-colw': n.attrs.colW || undefined,
          style: 'grid-column:span ' + n.attrs.span,
        },
        0,
      ],
    },
    row: {
      group: 'block',
      content: 'cell+',
      isolating: true,
      attrs: { rowH: { default: '' }, tblFit: { default: '' }, tblHeader: { default: '' } },
      toDOM: (n) => {
        const css: string[] = []
        if (n.attrs.rowH) css.push('min-height:' + n.attrs.rowH + 'px')
        const tracks: string[] = []
        let hasCustomW = false
        n.forEach((cell) => {
          const sp = Number(cell.attrs.span || 1)
          const cw = Number(cell.attrs.colW || 0)
          if (cw > 0) hasCustomW = true
          const unit = cw > 0 ? Math.max(30, Math.round(cw / sp)) : 120
          for (let k = 0; k < sp; k++) tracks.push(n.attrs.tblFit === 'fixed' ? `${unit}px` : `minmax(0, ${unit}fr)`)
        })
        if (hasCustomW && tracks.length) css.push('grid-template-columns:' + tracks.join(' '))
        const cls = [
          'table-row',
          n.attrs.tblFit ? 'tbl-fit-' + n.attrs.tblFit : '',
          n.attrs.tblHeader === '1' ? 'tbl-header-row' : '',
        ]
          .filter(Boolean)
          .join(' ')
        return [
          'div',
          {
            class: cls,
            'data-rowh': n.attrs.rowH || undefined,
            'data-tblfit': n.attrs.tblFit || undefined,
            'data-tblheader': n.attrs.tblHeader || undefined,
            style: css.join(';') || undefined,
          },
          0,
        ]
      },
    },
    text: { group: 'inline' },
    br: { inline: true, group: 'inline', selectable: false, toDOM: () => ['br'], parseDOM: [{ tag: 'br' }] },
    paper: {
      inline:true, group:'inline', atom:true, attrs:{paper:{}},
      toDOM:()=>['span',{class:'paper-field'}],
    },
    math: {
      group: 'inline',
      inline: true,
      atom: true,
      attrs: { math: {} },
      leafText: (n) => linearMath(n.attrs.math),
      parseDOM: [
        {
          tag: 'span[data-equation]',
          getAttrs: (el) => {
            const line = el.getAttribute('data-equation') || ''
            if (line.length > 4096) return false
            try {
              return { math: parseMath(line) }
            } catch {
              return false
            }
          },
        },
      ],
      toDOM: (n) => renderMath(n.attrs.math),
    },
    cite: {
      group: 'inline',
      inline: true,
      atom: true,
      attrs: { cite: {} },
      parseDOM: [
        {
          tag: 'span[data-citation]',
          getAttrs: (el) => {
            const cite = el.getAttribute('data-citation') || ''
            if (cite.length > 2000) return false
            try {
              const arr = JSON.parse(cite)
              if (
                Array.isArray(arr) &&
                arr.length === 4 &&
                arr.slice(0, 3).every(Boolean) &&
                arr.every(
                  (x) => typeof x === 'string' && x.length <= 180 && !/[\x00-\x1f\ufffe\uffff]/.test(x),
                )
              )
                return { cite: JSON.stringify(arr) }
            } catch {
              return false
            }
            return false
          },
        },
      ],
      toDOM: (n) => {
        const [author, title, year, publisher] = JSON.parse(n.attrs.cite)
        return [
          'span',
          {
            class: 'office-cite',
            'data-citation': n.attrs.cite,
            title: [title, publisher].filter(Boolean).join(' · '),
          },
          '（' + author + '，' + year + '）',
        ]
      },
    },
    picture: {
      group: 'inline',
      inline: true,
      atom: true,
      attrs: {
        img: {},
        width: {},
        height: { default: '' },
        lock: { default: '' },
        wrap: { default: '' },
        alt: { default: '' },
        px: { default: '' },
        py: { default: '' },
        rot: { default: '' },
        crop: { default: '' },
        transp: { default: '' },
        imgBorder: { default: '' },
        imgAlign: { default: '' },
        imgAnchor: { default: '' },
      },
      parseDOM: [
        {
          tag: 'img[src]',
          getAttrs(el) {
            const img = el.getAttribute('src') || '',
              width = el.getAttribute('width') || '300'
            return img.length <= 320100 && /^data:image\/(?:png|jpeg);base64,[a-zA-Z0-9+/]+=*$/.test(img)
              ? { img, width: /^[1-9]\d{0,2}$/.test(width) ? width : '300' }
              : false
          },
        },
      ],
      toDOM: (n) => {
        const a = n.attrs
        const css: string[] = [`width:${a.width}px`]
        if (a.height && a.lock === '0') css.push(`height:${a.height}px`, 'object-fit:fill')
        const px = Number(a.px || 0)
        const py = Number(a.py || 0)
        if (a.wrap === 'behind' || a.wrap === 'front') {
          css.push(`left:${px}px`, `top:${py}px`)
        } else if ((a.wrap === 'left' || a.wrap === 'right') && (px || py)) {
          css.push('position:relative', `left:${px}px`, `top:${py}px`)
        }
        if (a.wrap === 'block' && a.imgAlign) {
          if (a.imgAlign === 'left') css.push('margin-left:0', 'margin-right:auto')
          else if (a.imgAlign === 'right') css.push('margin-left:auto', 'margin-right:0')
          else css.push('margin-left:auto', 'margin-right:auto')
        }
        if (a.rot && Number(a.rot)) css.push(`transform:rotate(${a.rot}deg)`)
        if (a.crop && /^\d{1,2},\d{1,2},\d{1,2},\d{1,2}$/.test(a.crop) && a.crop !== '0,0,0,0') {
          const [t, r, b, l] = a.crop.split(',')
          css.push(`clip-path:inset(${t}% ${r}% ${b}% ${l}%)`)
        }
        if (a.transp && Number(a.transp) > 0) {
          css.push(`opacity:${((100 - Math.min(95, Number(a.transp))) / 100).toFixed(2)}`)
        }
        if (a.imgBorder && /^#[0-9a-f]{6}:[1-6]$/i.test(a.imgBorder)) {
          const [col, bw] = a.imgBorder.split(':')
          css.push(`border:${bw}px solid ${col}`, 'box-sizing:border-box')
        }
        return [
          'img',
          {
            src: a.img,
            width: a.width,
            alt: a.alt || '文档图片',
            class: a.imgAnchor === 'page' ? 'pic-fixed-page' : undefined,
            'data-wrap': a.wrap || '',
            'data-align': a.imgAlign || '',
            'data-imganchor': a.imgAnchor || '',
            style: css.join(';'),
          },
        ]
      },
    },
  },
  marks,
})
export function fromModel(model: WordModel) {
  const blocks: PMNode[] = []
  let row: PMNode[] = []
  let rowHeight = ''
  let rowFit = ''
  let rowHeader = ''
  for (const p of model.blocks) {
    const text: PMNode[] = []
    for (const r of p.runs) {
      if(r.paper){text.push(schema.nodes.paper.create(r));continue}
      if (r.math || r.cite) {
        text.push(schema.nodes[r.math ? 'math' : 'cite'].create(r))
        continue
      }
      if (r.img) {
        text.push(schema.nodes.picture.create({ ...r, width: r.width || '300' }))
        continue
      }
      const styles = Object.keys(marks)
        .filter((k) => r[k])
        .map((k) => schema.mark(k, { v: r[k] }))
      r.t.split('\n').forEach((s, i) => {
        if (i) text.push(schema.nodes.br.create())
        if (s) text.push(schema.text(s, styles))
      })
    }
    const block = schema.nodes.paragraph.create(p, text)
    if (p.cell) {
      if (String(p.cell).startsWith('1/')) {
        rowHeight = String(p.rowH || '')
        rowFit = String(p.tblFit || '')
        rowHeader = String(p.tblHeader || '')
      }
      row.push(
        schema.nodes.cell.create(
          { span: Number(p.span || 1), vmerge: String(p.vmerge || ''), colW: String(p.colW || '') },
          block,
        ),
      )
      const [i, n] = String(p.cell).split('/')
      if (i === n) {
        const rAttrs: Styles = {}
        if (rowHeight) rAttrs.rowH = rowHeight
        if (rowFit) rAttrs.tblFit = rowFit
        if (rowHeader) rAttrs.tblHeader = rowHeader
        blocks.push(schema.nodes.row.create(Object.keys(rAttrs).length ? rAttrs : null, row))
        row = []
        rowHeight = ''
        rowFit = ''
        rowHeader = ''
      }
    } else blocks.push(block)
  }
  return schema.nodes.doc.createChecked(null, blocks)
}
export function toModel(doc: PMNode, page: Layout): WordModel {
  const blocks: Block[] = []
  const pack = (node: PMNode, cell?: string) => {
    const p: Block = { runs: [] }
    for (const k of paraAttrs) if (node.attrs[k]) p[k] = node.attrs[k]
    if (cell) p.cell = cell
    node.forEach((n) => {
      const r: Styles = { t: n.text ?? (n.type.name === 'br' ? '\n' : '\ufffc') }
      if (['picture', 'math', 'cite','paper'].includes(n.type.name)) {
        for (const [key, val] of Object.entries(n.attrs)) if (val) r[key] = String(val)
      } else for (const m of n.marks) r[m.type.name] = m.attrs.v
      p.runs.push(r)
    })
    blocks.push(p)
  }
  doc.forEach((node) => {
    if (node.type.name === 'row') {
      node.forEach((cell, _, index) => {
        if (cell.firstChild) {
          pack(cell.firstChild, index + 1 + '/' + node.childCount)
          if (index === 0 && node.attrs.rowH) blocks[blocks.length - 1].rowH = String(node.attrs.rowH)
          if (index === 0 && node.attrs.tblFit) blocks[blocks.length - 1].tblFit = String(node.attrs.tblFit)
          if (index === 0 && node.attrs.tblHeader) blocks[blocks.length - 1].tblHeader = String(node.attrs.tblHeader)
          if (cell.attrs.span > 1) blocks[blocks.length - 1].span = String(cell.attrs.span)
          if (cell.attrs.vmerge) blocks[blocks.length - 1].vmerge = String(cell.attrs.vmerge)
          if (cell.attrs.colW) blocks[blocks.length - 1].colW = String(cell.attrs.colW)
        }
      })
    } else if (node.isTextblock) pack(node)
  })
  const pg: Layout = {
    w: page.w,
    h: page.h,
    top: page.top,
    bottom: page.bottom,
    left: page.left,
    right: page.right,
  }
  for (const k of ['h1','h2','h3','h4','h5','h6','header', 'footer', 'diffFirst', 'diffOddEven', 'headerFirst', 'footerFirst', 'headerEven', 'footerEven', 'pageNum', 'pageTotal', 'pageFormat', 'pageStart', 'watermark', 'bg', 'cols', 'colGap', 'colRule', 'tabStop', 'sections', 'headingNum', 'customStyles', 'fnFmt', 'enFmt', 'fnStart', 'enStart', 'citeStyle'] as const)
    if (page[k]) pg[k] = page[k]
  return { blocks, page: pg }
}
function canonical(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(canonical)
  if (v && typeof v === 'object') {
    const out: Record<string, unknown> = {}
    for (const k of Object.keys(v as Record<string, unknown>).sort())
      out[k] = canonical((v as Record<string, unknown>)[k])
    return out
  }
  return v
}
export function encodeModel(m: WordModel) {
  return JSON.stringify(canonical(m))
}
export function plain(m: WordModel) {
  return m.blocks.map((p) => p.runs.map((r) => r.t).join('')).join('\n')
}
export function legacy(body: string, values: Styles): WordModel {
  const attrs: Styles = {}
  for (const k in marks) if (values['body@' + k]) attrs[k] = values['body@' + k]
  return {
    page: standard,
    blocks: body
      .split('\n')
      .map((t) => ({ align: values['body@align'] || '', runs: t ? [{ ...attrs, t }] : [] })),
  }
}
// The flattened projection uses one separator per paragraph, including cells.
export function offsets(doc: PMNode) {
  const spans: { pos: number; start: number; length: number }[] = []
  let start = 0
  doc.descendants((n, pos) => {
    if (n.isTextblock) {
      spans.push({ pos: pos + 1, start, length: n.content.size })
      start += n.content.size + 1
      return false
    }
  })
  function map(from: 'pos' | 'start', to: 'pos' | 'start', n: number) {
    const s = spans.find((s) => s[from] + s.length >= n) ?? spans[spans.length - 1]
    return s[to] + Math.max(0, Math.min(n - s[from], s.length))
  }
  return {
    index: (pos: number) => map('pos', 'start', pos),
    pos: (index: number) => map('start', 'pos', index),
  }
}
