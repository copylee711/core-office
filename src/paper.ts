import type { Node as PMNode } from 'prosemirror-model'
import type { EditorView } from 'prosemirror-view'
import { pageLabel } from './pageNumbers'
import type { Layout } from './wordModel'

export type HKey = 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6'
export const headingKeys: HKey[] = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']
export function definition(page: Layout, k: HKey): string[] {
  const n = Number(k[1])
  return page[k]
    ? JSON.parse(page[k]!)
    : [
        '黑体',
        String([22, 18, 16, 14, 12, 11][n - 1]),
        '#000000',
        '1',
        'left',
        '9',
        '6',
        String(n),
        '0',
        '0',
        '1.5',
      ]
}
export function headingCSS(d: string[]) {
  return {
    fontFamily: d[0],
    fontStyle: d[9] === '1' ? 'italic' : 'normal',
    lineHeight: d[10],
    fontSize: d[1] + 'pt',
    color: d[2],
    fontWeight: d[3] === '1' ? '700' : '400',
    textAlign: d[4] as 'left' | 'right' | 'center' | 'justify',
    paddingTop: d[5] + 'pt',
    paddingBottom: d[6] + 'pt',
    paddingLeft: d[8] + 'pt',
  }
}
export function identity() {
  return 'P' + crypto.randomUUID().replaceAll('-', '')
}
export function romanLower(n: number): string {
  const table: [number, string][] = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ]
  let rem = Math.max(1, Math.floor(n))
  let out = ''
  for (const [val, sym] of table) {
    while (rem >= val) {
      out += sym
      rem -= val
    }
  }
  return out
}
export type Target = { kind: string; id: string; pos: number; text: string; number: string; level: number }
export type Field = { pos: number; data: string[] }
export function indexPaper(doc: PMNode, page: Layout) {
  const fields: Field[] = [],
    targets: Target[] = []
  const counts: Record<string, number> = {}
  const next = (type: string) => String((counts[type] = (counts[type] || 0) + 1))
  doc.descendants((node, pos, parent) => {
    if (node.isTextblock && parent === doc) {
      const key = node.attrs.style
      const level = headingKeys.includes(key) ? Number(definition(page, key)[7]) : 0
      const title = node.textContent.trim()
      const bib = title.match(/^\[(\d+)\]\s/)
      if (level || bib || node.attrs.list === 'number') {
        const kind = level ? '标题' : bib ? '参考文献' : '编号项'
        const number = level
          ? title.match(/^(?:第[一二三四五六七八九十百\d]+[章节]|\d+(?:\.\d+)*)/)?.[0] || ''
          : bib
            ? bib[0].trim()
            : next(kind)
        targets.push({ kind, level, id: node.attrs.anchor, pos, text: title || '（空标题）', number })
      }
    }
    if (node.type.name !== 'paper') return
    const data: string[] = JSON.parse(node.attrs.paper)
    fields.push({ pos, data })
    const [type, id, value] = data
    if (type === 'caption' || type === 'note' || type === 'endnote') {
      const kind = type === 'note' ? '脚注' : type === 'endnote' ? '尾注' : value
      const number =
        kind === '脚注'
          ? next(kind)
          : kind === '尾注'
            ? romanLower(Number(next(kind)))
            : kind === '公式'
              ? '(' + next(kind) + ')'
              : kind + ' ' + next(kind)
      const text = type === 'note' || type === 'endnote' ? value : number + ' ' + (parent?.textContent.trim() || '')
      targets.push({ kind, id, pos, text, number, level: 0 })
    } else if (type === 'bookmark') {
      targets.push({ kind: '书签', id, pos, text: value, number: value, level: 0 })
    }
  })
  return { targets, fields }
}

export function paperDOM() {
  const dom = document.createElement('span')
  dom.contentEditable = 'false'
  dom.className = 'paper-field'
  return {
    dom,
    ignoreMutation: () => true,
    stopEvent: (e: Event) => e.type === 'mousedown' || e.type === 'click',
  }
}

export type PageNote = { pos: number; text: string; num: string; page: number; kind?: 'note' | 'endnote' }
export function paintPaper(
  view: EditorView,
  page: Layout,
  pages: number,
  measured: boolean,
  index: ReturnType<typeof indexPaper>,
) {
  const { targets, fields } = index
  if (!fields.length) return []
  const notes: PageNote[] = []
  const box = view.dom.getBoundingClientRect()
  const scale = box.width / view.dom.offsetWidth || 1
  const location = (pos: number) => {
    if (!measured) return 1
    const y = (view.coordsAtPos(pos).top - box.top) / scale + page.top
    return Math.max(1, Math.min(pages, 1 + Math.floor(y / (page.h + 24))))
  }
  const number = (pos: number) => pageLabel({ ...page, pageTotal: '' }, location(pos), pages)
  const byId = new Map(targets.filter((t) => t.id).map((t) => [t.id, t]))
  for (const { pos, data } of fields) {
    const el = view.nodeDOM(pos) as HTMLElement
    if (!el) continue
    const [kind, id, value, opt, links] = data
    const target = byId.get(id)
    el.className = 'paper-field paper-' + kind
    el.dataset.pos = String(pos)
    if (kind === 'toc' || kind === 'tof') {
      const isTof = kind === 'tof'
      const entries = isTof
        ? targets.filter((t) => t.kind === id)
        : targets.filter((t) => t.level && t.level <= Number(id))
      const title = document.createElement('strong')
      title.textContent = isTof ? id + '目录' : '目录'
      const actions = document.createElement('span')
      actions.className = 'toc-actions'
      const actionDefs = isTof
        ? [
            ['tocUpdate', '更新图表目录'],
            ['tofSettings', '图表目录设置'],
            ['tocDelete', '删除图表目录'],
          ]
        : [
            ['tocUpdate', '更新目录'],
            ['tocSettings', '目录设置'],
            ['tocDelete', '删除目录'],
          ]
      for (const [key, label] of actionDefs) {
        const btn = document.createElement('button')
        btn.type = 'button'
        btn.textContent = label
        btn.dataset.action = key
        if (view.editable) actions.append(btn)
      }
      el.replaceChildren(title, actions)
      if (!entries.length)
        el.append(
          document.createElement('br'),
          isTof
            ? `此文档暂无“${id}”题注。请在“引用 → 插入题注”添加题注后再更新。`
            : '此文档没有任何标题。请在“开始 → 样式”中应用标题样式，再更新目录。',
        )
      for (const h of entries) {
        const line = document.createElement('span')
        line.className = 'toc-entry'
        if (!isTof) line.style.paddingLeft = String((h.level - 1) * 16) + 'px'
        line.textContent = h.text
        const jumpPos = isTof ? h.pos : h.pos + 1
        if (links === '1') {
          line.dataset.jump = String(jumpPos)
          line.tabIndex = 0
          line.setAttribute('role', 'link')
        }
        if (opt === '1') {
          const leader = document.createElement('i')
          leader.className = value
          line.append(leader, number(jumpPos))
        }
        el.append(line)
      }
      continue
    }
    if (kind === 'bookmark') {
      el.textContent = '🔖 ' + value
      el.title = '书签：' + value + '（点击管理或定位）'
      el.dataset.bookmark = value
      el.tabIndex = 0
      continue
    }
    if (kind === 'note' || kind === 'endnote') {
      const num = target?.number || '?'
      el.textContent = num
      el.title = value
      notes.push({
        pos,
        num,
        text: value,
        page: kind === 'endnote' ? pages : location(pos),
        kind: kind === 'endnote' ? 'endnote' : 'note',
      })
    } else if (kind === 'caption') {
      el.textContent = target?.number || ''
    } else {
      el.textContent = target
        ? value === 'page'
          ? number(target.pos + (target.level ? 1 : 0))
          : value === 'number'
            ? target.number || target.text
            : target.text
        : '错误！未找到引用源。'
      el.classList.toggle('broken', !target)
      if (target && opt === '1')
        el.dataset.jump = String(
          target.pos + (target.level || target.kind === '参考文献' || target.kind === '编号项' ? 1 : 0),
        )
      else delete el.dataset.jump
      el.title = target?.text || '引用源已删除'
    }
    el.tabIndex = 0
  }
  return notes
}
