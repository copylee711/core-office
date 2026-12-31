// The same slot order is used by office/equation.py for native OMML.
type Row = (string | [string, ...Row[]])[]

const kinds: Record<string, [string, number, string]> = {
  matrix2: ['matrix2', 4, 'mtable'],
  matrix3: ['matrix3', 9, 'mtable'],
  sum: ['sum', 3, 'munderover'],
  prod: ['prod', 3, 'munderover'],
  coprod: ['coprod', 3, 'munderover'],
  union: ['union', 3, 'munderover'],
  inter: ['inter', 3, 'munderover'],
  int: ['integral', 3, 'msubsup'],
  iint: ['iint', 3, 'msubsup'],
  iiint: ['iiint', 3, 'msubsup'],
  oint: ['oint', 3, 'msubsup'],
  frac: ['f', 2, 'mfrac'],
  sfrac: ['fSkw', 2, 'mfrac'],
  lfrac: ['fLin', 2, 'mrow'],
  sup: ['sSup', 2, 'msup'],
  sub: ['sSub', 2, 'msub'],
  scripts: ['sSubSup', 3, 'msubsup'],
  prescript: ['sPre', 3, 'mmultiscripts'],
  root: ['rad', 2, 'mroot'],
  paren: ['dParen', 1, 'mrow'],
  brack: ['dBrack', 1, 'mrow'],
  brace: ['dBrace', 1, 'mrow'],
  angle: ['dAngle', 1, 'mrow'],
  abs: ['dAbs', 1, 'mrow'],
  norm: ['dNorm', 1, 'mrow'],
  dot: ['accDot', 1, 'mover'],
  ddot: ['accDdot', 1, 'mover'],
  hat: ['accHat', 1, 'mover'],
  vec: ['accVec', 1, 'mover'],
  tilde: ['accTilde', 1, 'mover'],
  overline: ['barTop', 1, 'mover'],
  underline: ['barBot', 1, 'munder'],
  func: ['func', 2, 'mrow'],
  limlow: ['limLow', 2, 'munder'],
  limupp: ['limUpp', 2, 'mover'],
}

const naryGlyph: Record<string, string> = {
  sum: '∑',
  prod: '∏',
  coprod: '∐',
  union: '⋃',
  inter: '⋂',
  integral: '∫',
  iint: '∬',
  iiint: '∭',
  oint: '∮',
}

const delimPair: Record<string, [string, string]> = {
  dParen: ['(', ')'],
  dBrack: ['[', ']'],
  dBrace: ['{', '}'],
  dAngle: ['⟨', '⟩'],
  dAbs: ['|', '|'],
  dNorm: ['‖', '‖'],
}

const accentGlyph: Record<string, string> = {
  accDot: '˙',
  accDdot: '¨',
  accHat: '^',
  accVec: '→',
  accTilde: '~',
}

const cmdRegex = new RegExp(
  '^\\\\(' + [...Object.keys(kinds), 'sqrt'].sort((a, b) => b.length - a.length).join('|') + ')\\{',
)

export function parseMath(input: string) {
  // Expand simple typed scripts, leaving escaped literals untouched.
  input = input.replace(
    /(?<!\\)([a-zA-Z0-9α-ωΑ-Ω])([_^])(?:\{([^{}]+)\}|([a-zA-Z0-9]))/g,
    (_, base, op, group, atom) =>
      '\\' + (op === '^' ? 'sup' : 'sub') + '{' + base + '}{' + (group || atom) + '}',
  )
  let i = 0
  function row(depth: number): Row {
    if (depth > 12) throw Error('最多嵌套 12 层')
    const result: Row = []
    let raw = ''
    function flush() {
      if (raw) result.push(raw)
      raw = ''
    }
    while (i < input.length) {
      if (input[i] === '}') {
        if (!depth) throw Error('多余的右花括号')
        i++
        flush()
        return result
      }
      const match = cmdRegex.exec(input.slice(i))
      if (match) {
        flush()
        i += match[0].length - 1
        const sqrt = match[1] === 'sqrt'
        const [kind, count] = kinds[sqrt ? 'root' : match[1]]
        const item: [string, ...Row[]] = [kind]
        if (sqrt) item.push([])
        while (item.length <= count) {
          if (input[i++] !== '{') throw Error('请补全结构参数 {…}')
          item.push(row(depth + 1))
        }
        result.push(item)
      } else {
        if (input[i] === '\\' && /[{}\\^_]/.test(input[i + 1] || '')) i++
        else if (input[i] === '{') throw Error('请使用结构模板或转义花括号')
        raw += input[i++]
      }
    }
    if (depth) throw Error('缺少右花括号')
    flush()
    return result
  }
  const data = JSON.stringify(row(0))
  if (!input.trim() || /[\x00-\x1f\ufffe\uffff]/.test(input)) throw Error('请输入单行公式')
  if (data.length > 4096) throw Error('公式过长')
  return data
}

function command(kind: string) {
  return Object.keys(kinds).find((k) => kinds[k][0] === kind)!
}

export function linearMath(data: string) {
  function print(row: Row): string {
    return row
      .map((item) => {
        if (typeof item === 'string') return item.replace(/[\\{}^_]/g, '\\$&')
        const [kind, ...args] = item
        if (kind === 'rad' && !args[0].length) return '\\sqrt{' + print(args[1]) + '}'
        return '\\' + command(kind) + args.map((a) => '{' + print(a) + '}').join('')
      })
      .join('')
  }
  return print(JSON.parse(data))
}

export type MathSlotSpan = { start: number; end: number; empty: boolean }

/** Return ordered {start, end} ranges inside every brace slot of a linear equation string. */
export function findMathSlots(line: string): MathSlotSpan[] {
  const slots: MathSlotSpan[] = []
  const stack: number[] = []
  for (let i = 0; i < line.length; i++) {
    if (line[i] === '\\' && i + 1 < line.length) {
      i++
      continue
    }
    if (line[i] === '{') {
      stack.push(i + 1)
    } else if (line[i] === '}' && stack.length) {
      const start = stack.pop()!
      slots.push({ start, end: i, empty: line.slice(start, i).trim() === '' })
    }
  }
  return slots.sort((a, b) => a.start - b.start)
}

export function renderMath(data: string, interactive = false) {
  const el = (name: string) => document.createElementNS('http://www.w3.org/1998/Math/MathML', name)
  let slotCounter = 0

  function draw(row: Row, isSlot = false) {
    const group = el('mrow')
    if (interactive && isSlot) {
      group.setAttribute('class', row.length ? 'math-slot' : 'math-slot empty')
      group.setAttribute('data-slot-idx', String(slotCounter++))
      if (!row.length) {
        const box = el('mo')
        box.setAttribute('class', 'slot-box')
        box.textContent = '□'
        group.append(box)
        return group
      }
    }
    for (const item of row) {
      if (typeof item === 'string') {
        for (const token of item.match(/\d+(?:\.\d+)?|[^\d]/gu) || []) {
          const node = el(
            /^\d/.test(token) ? 'mn' : /\p{L}/u.test(token) ? 'mi' : token === ' ' ? 'mtext' : 'mo',
          )
          node.textContent = token === ' ' ? '\u00a0' : token
          group.append(node)
        }
      } else {
        const [kind, ...args] = item
        if (kind === 'matrix2' || kind === 'matrix3') {
          const node = el('mtable')
          const width = Number(kind.at(-1))
          for (let index = 0; index < args.length; index += width) {
            const tr = el('mtr')
            for (const slot of args.slice(index, index + width)) {
              const td = el('mtd')
              td.append(draw(slot, true))
              tr.append(td)
            }
            node.append(tr)
          }
          group.append(node)
          continue
        }
        if (kind in naryGlyph) {
          const node = el(kinds[command(kind)][2])
          const symbol = el('mo')
          symbol.textContent = naryGlyph[kind]
          node.append(symbol, draw(args[0], true), draw(args[1], true))
          group.append(node, draw(args[2], true))
          continue
        }
        if (kind === 'fSkw') {
          const node = el('mfrac')
          node.setAttribute('bevelled', 'true')
          node.append(draw(args[0], true), draw(args[1], true))
          group.append(node)
          continue
        }
        if (kind === 'fLin') {
          const node = el('mrow')
          const slash = el('mo')
          slash.textContent = '/'
          node.append(draw(args[0], true), slash, draw(args[1], true))
          group.append(node)
          continue
        }
        if (kind === 'sPre') {
          const node = el('mmultiscripts')
          const prescripts = el('mprescripts')
          const sub = draw(args[0], true)
          const sup = draw(args[1], true)
          const base = draw(args[2], true)
          node.append(base, prescripts, sub, sup)
          group.append(node)
          continue
        }
        if (kind in delimPair) {
          const [beg, end] = delimPair[kind]
          const node = el('mrow')
          const open = el('mo')
          open.setAttribute('stretchy', 'true')
          open.textContent = beg
          const close = el('mo')
          close.setAttribute('stretchy', 'true')
          close.textContent = end
          node.append(open, draw(args[0], true), close)
          group.append(node)
          continue
        }
        if (kind in accentGlyph) {
          const node = el('mover')
          node.setAttribute('accent', 'true')
          const mark = el('mo')
          mark.textContent = accentGlyph[kind]
          node.append(draw(args[0], true), mark)
          group.append(node)
          continue
        }
        if (kind === 'barTop' || kind === 'barBot') {
          const node = el(kind === 'barTop' ? 'mover' : 'munder')
          node.setAttribute(kind === 'barTop' ? 'accent' : 'accentunder', 'true')
          const bar = el('mo')
          bar.setAttribute('stretchy', 'true')
          bar.textContent = kind === 'barTop' ? '¯' : '_'
          node.append(draw(args[0], true), bar)
          group.append(node)
          continue
        }
        if (kind === 'func') {
          const node = el('mrow')
          const fn = draw(args[0], true)
          fn.setAttribute('mathvariant', 'normal')
          const apply = el('mo')
          apply.textContent = '\u2061'
          node.append(fn, apply, draw(args[1], true))
          group.append(node)
          continue
        }
        if (kind === 'limLow' || kind === 'limUpp') {
          const node = el(kind === 'limLow' ? 'munder' : 'mover')
          node.append(draw(args[0], true), draw(args[1], true))
          group.append(node)
          continue
        }
        const sqrt = kind === 'rad' && !args[0].length
        const node = el(sqrt ? 'msqrt' : kinds[command(kind)][2])
        if (kind === 'rad') {
          if (sqrt) {
            node.append(draw(args[1], true))
          } else {
            const deg = draw(args[0], true)
            const body = draw(args[1], true)
            node.append(body, deg)
          }
        } else {
          for (const slot of args) node.append(draw(slot, true))
        }
        group.append(node)
      }
    }
    return group
  }

  const math = el('math')
  math.setAttribute('display', 'inline')
  math.setAttribute('aria-label', linearMath(data))
  math.append(draw(JSON.parse(data), false))
  const wrapper = document.createElement('span')
  wrapper.className = 'office-equation'
  wrapper.dataset.equation = linearMath(data)
  wrapper.title = '双击编辑公式'
  wrapper.append(math)
  return wrapper
}
