import type { Node as PMNode } from 'prosemirror-model'
import { Decoration, type EditorView } from 'prosemirror-view'
import type { Layout } from './wordModel'

// Widgets only change the presentation. They never enter the document or undo log.
export function paginate(view: EditorView, page: Layout, reserves:number[] = []) {
  const dom = view.dom,
    doc = view.state.doc
  let pages = 1
  let curSec = 0
  const pageSections: number[] = [0]
  const deco: Decoration[] = []

  dom.classList.add('measure-flow')
  try {
    const origin = dom.getBoundingClientRect()
    const scale = origin.width / dom.offsetWidth || 1
    const capacity = page.h - page.top - page.bottom
    const reserved=()=>Math.min(capacity*0.43,reserves[pages]||0)
    let pageStart = 0,
      end = capacity-reserved()
    let activeTableHeaders: HTMLElement[] = []
    let activeTableCols = 0
    function next(pos: number, y: number, repeatHeaders?: HTMLElement[]) {
      const height = Math.max(0, end + reserved() - y + page.top + page.bottom + 24)
      pages++
      pageSections[pages - 1] = curSec
      const clones = repeatHeaders?.length ? repeatHeaders.map((h) => h.cloneNode(true) as HTMLElement) : []
      const headerHeight = repeatHeaders?.length
        ? repeatHeaders.reduce((sum, h) => sum + h.getBoundingClientRect().height / scale, 0)
        : 0
      deco.push(
        Decoration.widget(
          pos,
          () => {
            if (!clones.length) {
              const gap = document.createElement('span')
              gap.className = 'page-gap'
              gap.setAttribute('aria-hidden', 'true')
              gap.style.height = height + 'px'
              return gap
            }
            const wrap = document.createElement('div')
            wrap.className = 'page-gap-with-header'
            wrap.setAttribute('aria-hidden', 'true')
            wrap.contentEditable = 'false'
            const gap = document.createElement('span')
            gap.className = 'page-gap'
            gap.style.height = height + 'px'
            wrap.append(gap)
            for (const c of clones) {
              c.classList.add('repeated-table-header')
              c.removeAttribute('contenteditable')
              wrap.append(c)
            }
            return wrap
          },
          { side: -1, ignoreSelection: true, key: 'page-' + pos + '-' + height + '-' + clones.length },
        ),
      )
      pageStart = y
      end = y + Math.max(60, capacity - reserved() - headerHeight)
    }
    // Look ahead across linked paragraphs once, in flow coordinates before page spacers.
    const linkedEnds = new Map<number, number>()
    let following = 0,
      followingBreak = false,
      at = doc.content.size
    for (let i = doc.childCount - 1; i >= 0; i--) {
      const n = doc.child(i)
      at -= n.nodeSize
      const element = view.nodeDOM(at) as HTMLElement | null
      if (!element) continue
      const bounds = element.getBoundingClientRect()
      const bottom = (bounds.bottom - origin.top) / scale
      let keepWithNextRow = false
      if (n.type.name === 'row' && i + 1 < doc.childCount && doc.child(i + 1).type.name === 'row') {
        const nextRow = doc.child(i + 1)
        nextRow.forEach((cell) => {
          if (cell.attrs.vmerge === 'continue') keepWithNextRow = true
        })
      }
      if ((n.attrs.keepNext === '1' || keepWithNextRow) && !followingBreak && following > bottom) {
        const groupHeight = following - (bounds.top - origin.top) / scale
        if (groupHeight <= capacity) linkedEnds.set(at, following)
        else following = bottom
      } else following = bottom
      followingBreak = n.attrs.break === '1' || n.attrs.secBreak === 'nextPage'
    }
    function measure(node: PMNode, offset: number) {
      const el = view.nodeDOM(offset) as HTMLElement | null
      if (!el) return
      const box = el.getBoundingClientRect()
      const top = (box.top - origin.top) / scale,
        bottom = (box.bottom - origin.top) / scale
      if (doc.resolve(offset).depth === 0) {
        if (node.type.name === 'row') {
          let rowCols = 0
          node.forEach((c) => (rowCols += Number(c.attrs.span || 1)))
          if (rowCols !== activeTableCols) {
            activeTableCols = rowCols
            activeTableHeaders = []
          }
        } else {
          activeTableCols = 0
          activeTableHeaders = []
        }
        if (node.attrs.secBreak === 'nextPage' || node.attrs.secBreak === 'continuous') {
          curSec++
        }
        if (
          node.attrs.break === '1' ||
          node.attrs.secBreak === 'nextPage' ||
          (top > pageStart + 0.5 &&
            ((linkedEnds.get(offset) ?? 0) > end + 0.5 ||
              (bottom > end + 0.5 &&
                (node.type.name === 'row' || (node.attrs.keepLines === '1' && bottom - top <= capacity)))))
        ) {
          const repeat =
            node.type.name === 'row' && node.attrs.tblHeader !== '1' && activeTableHeaders.length
              ? activeTableHeaders
              : undefined
          next(offset, top, repeat)
        }
        if (node.type.name === 'row' && node.attrs.tblHeader === '1') {
          activeTableHeaders.push(el)
        }
      }
      if (bottom <= end + 0.5) return
      if (node.type.name === 'row') {
        // Each cell wraps independently. The deepest cell determines the next row's page.
        const initial = { pageStart, end, pages }
        let deepest = initial
        node.forEach((cell, relative) => {
          pageStart = initial.pageStart
          end = initial.end
          pages = initial.pages
          measure(cell.firstChild!, offset + relative + 2)
          if (pages > deepest.pages || (pages === deepest.pages && end < deepest.end))
            deepest = { pageStart, end, pages }
        })
        pageStart = deepest.pageStart
        end = deepest.end
        pages = deepest.pages
        return
      }
      if (!node.isTextblock) return
      // Find the first overflowing line without constructing a DOM range per character.
      const lineHeight = parseFloat(getComputedStyle(el).lineHeight) || 21
      const metrics = (i: number) => {
        const rect = view.coordsAtPos(offset + 1 + i, 1)
        const h = (rect.bottom - rect.top) / scale
        const top = (rect.top - origin.top) / scale - Math.max(0, (lineHeight - h) / 2)
        return { top, bottom: Math.max(top + lineHeight, (rect.bottom - origin.top) / scale) }
      }
      let start = 0
      while (bottom > end + 0.5 && start < node.content.size) {
        let lo = start,
          hi = node.content.size
        while (lo < hi) {
          const mid = (lo + hi) >> 1
          if (metrics(mid).bottom > end + 0.5) hi = mid
          else lo = mid + 1
        }
        if (lo >= node.content.size) break
        if (lo === 0 && top > pageStart + 0.5 && doc.resolve(offset).depth === 0) {
          next(offset, top)
          if (bottom <= end + 0.5) break
          continue
        }
        if (node.attrs.widow === '1' && node.isTextblock && doc.resolve(offset).depth === 0) {
          const first = metrics(start).top
          const split = metrics(lo).top
          if (split - first < lineHeight * 1.5 && top > pageStart + 0.5 && start === 0) {
            next(offset, top)
            if (bottom <= end + 0.5) break
            continue
          }
          // Pull the preceding line across if there would be only one line on the next page.
          if (bottom - split < lineHeight * 1.5 && split - first > lineHeight * 2.5) {
            let l = start,
              r = lo
            const previous = metrics(lo - 1).top
            while (l < r) {
              const mid = (l + r) >> 1
              if (metrics(mid).top < previous - 0.5) l = mid + 1
              else r = mid
            }
            lo = l
          }
        }
        const y = metrics(lo).top
        if (y <= pageStart + 0.5) break
        next(offset + 1 + lo, y)
        start = lo + 1
      }
    }
    doc.forEach(measure)
    return { pages, deco, pageSections }
  } finally {
    dom.classList.remove('measure-flow')
  }
}
