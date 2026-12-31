import type { Layout } from './wordModel'

export const positions = ['top', 'bottom'].flatMap((edge) =>
  ['left', 'center', 'right'].map((side, i) => ({
    value: edge + '-' + side,
    label: (edge === 'top' ? '页首' : '页底') + ['居左', '居中', '居右'][i],
    side,
    edge,
  })),
)

export const formats = {
  decimal: '1, 2, 3, …',
  upperRoman: 'I, II, III, …',
  lowerRoman: 'i, ii, iii, …',
  upperLetter: 'A, B, C, …',
  lowerLetter: 'a, b, c, …',
  numberInDash: '– 1 –, – 2 –, – 3 –, …',
}

export type SectionOverride = {
  w?: number
  h?: number
  cols?: string
  colGap?: string
  colRule?: string
  linkHeader?: string
  header?: string
  footer?: string
  pageFormat?: string
  pageStart?: string
  pageNum?: string
}

export function parseSections(layout: Layout): SectionOverride[] {
  if (!layout.sections) return []
  try {
    const arr = JSON.parse(layout.sections)
    return Array.isArray(arr) ? arr : []
  } catch {
    return []
  }
}

export function resolvedSection(layout: Layout, secIdx: number) {
  const extras = parseSections(layout)
  let header = layout.header || ''
  let footer = layout.footer || ''
  let pageFormat = layout.pageFormat || 'decimal'
  let pageNum = layout.pageNum || ''
  let w = layout.w
  let h = layout.h
  let cols = layout.cols || '1'
  for (let i = 0; i < Math.min(secIdx, extras.length); i++) {
    const s = extras[i] || {}
    if (s.w) w = s.w
    if (s.h) h = s.h
    if (s.cols) cols = s.cols
    if (s.linkHeader === '0') {
      header = s.header || ''
      footer = s.footer || ''
    }
    if (s.pageFormat) pageFormat = s.pageFormat
    if (s.pageNum) pageNum = s.pageNum
  }
  const own = secIdx > 0 ? extras[secIdx - 1] || {} : null
  return { header, footer, pageFormat, pageNum, w, h, cols, own }
}

export function formatNumber(n: number, fmt: string, total: number, showTotal: boolean) {
  let num = Math.max(1, n)
  let value = String(num)
  if (fmt.endsWith('Roman') && num < 4000) {
    value = ''
    for (const [size, letters] of [
      [1000, 'M'],
      [900, 'CM'],
      [500, 'D'],
      [400, 'CD'],
      [100, 'C'],
      [90, 'XC'],
      [50, 'L'],
      [40, 'XL'],
      [10, 'X'],
      [9, 'IX'],
      [5, 'V'],
      [4, 'IV'],
      [1, 'I'],
    ] as const) {
      while (num >= size) {
        value += letters
        num -= size
      }
    }
  } else if (fmt.endsWith('Letter')) {
    value = ''
    while (num > 0) {
      num--
      value = String.fromCharCode(65 + (num % 26)) + value
      num = Math.floor(num / 26)
    }
  } else if (fmt === 'numberInDash') value = '– ' + num + ' –'
  if (fmt.startsWith('lower')) value = value.toLowerCase()
  return showTotal ? value + ' / ' + total : value
}

export function pageLabel(layout: Layout, page: number, total: number, pageSections?: number[]) {
  if (!pageSections || pageSections.length <= 1) {
    const n = Number(layout.pageStart || 1) + page - 1
    return formatNumber(n, layout.pageFormat || 'decimal', total, !!layout.pageTotal)
  }
  const extras = parseSections(layout)
  let n = Number(layout.pageStart || 1)
  let prevSec = pageSections[0] ?? 0
  for (let p = 1; p <= page; p++) {
    const sIdx = pageSections[p - 1] ?? prevSec
    if (p > 1) {
      if (sIdx !== prevSec) {
        const own = sIdx > 0 ? extras[sIdx - 1] : undefined
        n = own?.pageStart ? Number(own.pageStart) : n + 1
      } else {
        n++
      }
    }
    prevSec = sIdx
  }
  const secInfo = resolvedSection(layout, pageSections[page - 1] ?? 0)
  return formatNumber(n, secInfo.pageFormat, total, !!layout.pageTotal)
}
