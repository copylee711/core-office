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

export function pageLabel(layout: Layout, page: number, total: number) {
  let n = Number(layout.pageStart || 1) + page - 1
  const fmt = layout.pageFormat || 'decimal'
  let value = String(n)
  if (fmt.endsWith('Roman') && n < 4000) {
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
      while (n >= size) {
        value += letters
        n -= size
      }
    }
  } else if (fmt.endsWith('Letter')) {
    value = ''
    while (n > 0) {
      n--
      value = String.fromCharCode(65 + (n % 26)) + value
      n = Math.floor(n / 26)
    }
  } else if (fmt === 'numberInDash') value = '– ' + n + ' –'
  if (fmt.startsWith('lower')) value = value.toLowerCase()
  return layout.pageTotal ? value + ' / ' + total : value
}
