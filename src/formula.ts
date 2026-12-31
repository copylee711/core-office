const COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

export type SheetMeta = { id: string; name: string }

export const FORMULA_CATALOG: [string, string, string][] = [
  ['SUM', '=SUM(A1:A5)', '求和'],
  ['AVERAGE', '=AVERAGE(A1:A5)', '平均值'],
  ['COUNT', '=COUNT(A1:A5)', '数值计数'],
  ['COUNTA', '=COUNTA(A1:A5)', '非空计数'],
  ['MIN', '=MIN(A1:A5)', '最小值'],
  ['MAX', '=MAX(A1:A5)', '最大值'],
  ['MEDIAN', '=MEDIAN(A1:A5)', '中位数'],
  ['IF', '=IF(A1>0,"是","否")', '条件判断'],
  ['IFERROR', '=IFERROR(A1/B1,0)', '容错值'],
  ['SUMIF', '=SUMIF(A1:A5,">10",B1:B5)', '条件求和'],
  ['COUNTIF', '=COUNTIF(A1:A5,">10")', '条件计数'],
  ['VLOOKUP', '=VLOOKUP(A1,B1:C10,2,0)', '纵向查找'],
  ['CONCAT', '=CONCAT(A1,B1)', '文本连接'],
  ['ROUND', '=ROUND(A1,2)', '四舍五入'],
  ['TODAY', '=TODAY()', '今日日期'],
]

export function parseCell(key: string): [number, number] | null {
  const bare = key.includes('!') ? key.split('!', 2)[1] : key
  const m = /^\$?([A-Z])\$?([1-9]\d?|100)$/i.exec(bare)
  if (!m) return null
  return [COLS.indexOf(m[1].toUpperCase()), Number(m[2])]
}

export function stripSheet(key: string): string {
  return key.includes('!') ? key.split('!', 2)[1] : key
}

export function sheetKey(sheetId: string, cell: string): string {
  return sheetId === 's1' ? cell : `${sheetId}!${cell}`
}

export function expandRange(a: string, b: string, prefix = ''): string[] {
  const p1 = parseCell(a)
  const p2 = parseCell(b)
  if (!p1 || !p2) return []
  const c1 = Math.min(p1[0], p2[0]),
    c2 = Math.max(p1[0], p2[0])
  const r1 = Math.min(p1[1], p2[1]),
    r2 = Math.max(p1[1], p2[1])
  const out: string[] = []
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) out.push(prefix + COLS[c] + r)
  }
  return out
}

export function shiftFormula(raw: string, dCol: number, dRow: number, minCol = 0, minRow = 1): string {
  if (!raw.startsWith('=')) return raw
  return (
    '=' +
    raw.slice(1).replace(/(\$?)([A-Z])(\$?)([1-9]\d?|100)\b/gi, (full, cAbs, col, rAbs, row) => {
      const ci = COLS.indexOf(col.toUpperCase())
      const ri = Number(row)
      if (ci < 0) return full
      const nc = !cAbs && ci >= minCol ? ci + dCol : ci
      const nr = !rAbs && ri >= minRow ? ri + dRow : ri
      if (nc < 0 || nc >= 26 || nr < 1 || nr > 100) return '#REF!'
      return `${cAbs}${COLS[nc]}${rAbs}${nr}`
    })
  )
}

type Token =
  | { t: 'num'; v: number }
  | { t: 'str'; v: string }
  | { t: 'id'; v: string }
  | { t: 'op'; v: string }

function tokenize(src: string): Token[] {
  const out: Token[] = []
  let i = 0
  while (i < src.length) {
    const ch = src[i]
    if (/\s/.test(ch)) {
      i++
      continue
    }
    if (/[0-9.]/.test(ch)) {
      let j = i
      while (j < src.length && /[0-9.]/.test(src[j])) j++
      const n = Number(src.slice(i, j))
      if (!Number.isFinite(n)) throw new Error('#ERR!')
      out.push({ t: 'num', v: n })
      i = j
      continue
    }
    if (ch === '"') {
      let j = i + 1
      let s = ''
      while (j < src.length && src[j] !== '"') {
        s += src[j]
        j++
      }
      if (j >= src.length) throw new Error('#ERR!')
      out.push({ t: 'str', v: s })
      i = j + 1
      continue
    }
    if (/[A-Za-z_$]/.test(ch)) {
      let j = i
      while (j < src.length && /[A-Za-z0-9_$:!\u4e00-\u9fff]/.test(src[j])) j++
      out.push({ t: 'id', v: src.slice(i, j) })
      i = j
      continue
    }
    const two = src.slice(i, i + 2)
    if (['<=', '>=', '<>', '!='].includes(two)) {
      out.push({ t: 'op', v: two })
      i += 2
      continue
    }
    if ('+-*/^&(),=<>'.includes(ch)) {
      out.push({ t: 'op', v: ch })
      i++
      continue
    }
    throw new Error('#ERR!')
  }
  return out
}

type Val = number | string | boolean
type ArgItem = { kind: 'val'; val: Val } | { kind: 'range'; vals: Val[]; cols: number; rows: number }

function toNum(v: Val): number {
  if (typeof v === 'number') return v
  if (typeof v === 'boolean') return v ? 1 : 0
  if (v === '') return 0
  const n = Number(v)
  if (!Number.isFinite(n)) throw new Error('#VALUE!')
  return n
}

function matchCriteria(v: Val, criteria: Val): boolean {
  const c = String(criteria)
  const m = /^(>=|<=|<>|!=|>|<|=)(.*)$/.exec(c)
  if (m) {
    const op = m[1],
      rhsRaw = m[2]
    const rhsNum = Number(rhsRaw)
    if (rhsRaw !== '' && Number.isFinite(rhsNum) && typeof v === 'number') {
      if (op === '>') return v > rhsNum
      if (op === '<') return v < rhsNum
      if (op === '>=') return v >= rhsNum
      if (op === '<=') return v <= rhsNum
      if (op === '=') return v === rhsNum
      return v !== rhsNum
    }
    if (op === '=') return String(v) === rhsRaw
    if (op === '<>' || op === '!=') return String(v) !== rhsRaw
    return false
  }
  return String(v).toLowerCase() === c.toLowerCase()
}

export function evaluateCell(
  key: string,
  read: (k: string) => string,
  sheets: SheetMeta[] = [{ id: 's1', name: 'Sheet1' }],
  seen = new Set<string>(),
): string {
  const raw = read(key)
  if (!raw.startsWith('=')) return raw
  if (seen.has(key)) return '#CYCLE!'
  seen.add(key)
  const currentPrefix = key.includes('!') ? key.split('!', 2)[0] + '!' : ''

  const resolvePrefix = (ref: string): [string, string] => {
    if (!ref.includes('!')) return [currentPrefix, ref.toUpperCase()]
    const [sheetPart, rest] = ref.split('!', 2)
    const found = sheets.find(
      (s) => s.id.toLowerCase() === sheetPart.toLowerCase() || s.name.toLowerCase() === sheetPart.toLowerCase(),
    )
    if (!found) throw new Error('#REF!')
    return [found.id === 's1' ? '' : found.id + '!', rest.toUpperCase()]
  }

  try {
    const tokens = tokenize(raw.slice(1))
    if (!tokens.length) return ''
    let pos = 0
    const peek = () => tokens[pos]
    const take = () => tokens[pos++]

    const cellValue = (ref: string): Val => {
      const [pref, bare] = resolvePrefix(ref)
      const clean = bare.replace(/\$/g, '')
      if (!parseCell(clean)) throw new Error('#REF!')
      const evaluated = evaluateCell(pref + clean, read, sheets, new Set(seen))
      if (evaluated.startsWith('#')) throw new Error(evaluated)
      if (evaluated === '') return ''
      const n = Number(evaluated)
      return Number.isFinite(n) ? n : evaluated
    }

    const collectArgs = (): ArgItem[] => {
      const items: ArgItem[] = []
      while (peek() && !(peek().t === 'op' && peek().v === ')')) {
        const cur = peek()
        if (cur.t === 'id' && cur.v.includes(':')) {
          take()
          const [pref, rest] = resolvePrefix(cur.v)
          const [a, b] = rest.split(':')
          const p1 = parseCell(a),
            p2 = parseCell(b)
          const cells = expandRange(a, b, pref)
          if (!cells.length || !p1 || !p2) throw new Error('#REF!')
          items.push({
            kind: 'range',
            vals: cells.map((c) => cellValue(c)),
            cols: Math.abs(p2[0] - p1[0]) + 1,
            rows: Math.abs(p2[1] - p1[1]) + 1,
          })
        } else {
          items.push({ kind: 'val', val: parseCompare() })
        }
        if (peek()?.t === 'op' && peek().v === ',') take()
        else break
      }
      return items
    }

    const flatVals = (items: ArgItem[]): Val[] => items.flatMap((it) => (it.kind === 'range' ? it.vals : [it.val]))
    const scalar = (it?: ArgItem): Val => (!it ? '' : it.kind === 'val' ? it.val : (it.vals[0] ?? ''))

    const parsePrimary = (): Val => {
      const tok = peek()
      if (!tok) throw new Error('#ERR!')
      if (tok.t === 'num' || tok.t === 'str') {
        take()
        return tok.v
      }
      if (tok.t === 'op' && tok.v === '(') {
        take()
        const v = parseCompare()
        const close = take()
        if (!close || close.t !== 'op' || close.v !== ')') throw new Error('#ERR!')
        return v
      }
      if (tok.t === 'id') {
        take()
        const upper = tok.v.toUpperCase()
        if (peek()?.t === 'op' && peek().v === '(') {
          take()
          // Special lazy error catcher for IFERROR
          if (upper === 'IFERROR') {
            let first: Val = ''
            let failed = false
            try {
              first = parseCompare()
            } catch {
              failed = true
              let depth = 0
              while (peek() && (depth > 0 || !(peek().t === 'op' && (peek().v === ',' || peek().v === ')')))) {
                const t = take()
                if (t.t === 'op' && t.v === '(') depth++
                if (t.t === 'op' && t.v === ')') depth--
              }
            }
            let fallback: Val = ''
            if (peek()?.t === 'op' && peek().v === ',') {
              take()
              fallback = parseCompare()
            }
            const close = take()
            if (!close || close.t !== 'op' || close.v !== ')') throw new Error('#ERR!')
            return failed || String(first).startsWith('#') ? fallback : first
          }
          const items = collectArgs()
          const close = take()
          if (!close || close.t !== 'op' || close.v !== ')') throw new Error('#ERR!')
          const args = flatVals(items)
          const nums = args.filter((x): x is number => typeof x === 'number')
          if (upper === 'SUM') return nums.reduce((a, b) => a + b, 0)
          if (upper === 'AVERAGE' || upper === 'AVG') return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0
          if (upper === 'MIN') return nums.length ? Math.min(...nums) : 0
          if (upper === 'MAX') return nums.length ? Math.max(...nums) : 0
          if (upper === 'COUNT') return nums.length
          if (upper === 'COUNTA') return args.filter((x) => x !== '').length
          if (upper === 'PRODUCT') return nums.length ? nums.reduce((a, b) => a * b, 1) : 0
          if (upper === 'MEDIAN') {
            if (!nums.length) return 0
            const s = [...nums].sort((a, b) => a - b)
            const m = s.length >> 1
            return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2
          }
          if (upper === 'ABS') return Math.abs(toNum(scalar(items[0])))
          if (upper === 'INT') return Math.floor(toNum(scalar(items[0])))
          if (upper === 'SQRT') {
            const x = toNum(scalar(items[0]))
            if (x < 0) throw new Error('#NUM!')
            return Math.sqrt(x)
          }
          if (upper === 'POWER') return toNum(scalar(items[0])) ** toNum(scalar(items[1]))
          if (upper === 'MOD') {
            const d = toNum(scalar(items[1]))
            if (d === 0) throw new Error('#DIV/0!')
            return toNum(scalar(items[0])) % d
          }
          if (upper === 'FLOOR') {
            const step = toNum(scalar(items[1])) || 1
            return Math.floor(toNum(scalar(items[0])) / step) * step
          }
          if (upper === 'CEILING') {
            const step = toNum(scalar(items[1])) || 1
            return Math.ceil(toNum(scalar(items[0])) / step) * step
          }
          if (upper === 'ROUND') {
            const d = Math.max(0, Math.min(8, Math.round(toNum(scalar(items[1])))))
            const f = 10 ** d
            return Math.round(toNum(scalar(items[0])) * f) / f
          }
          if (upper === 'IF') {
            const cond = scalar(items[0])
            const truthy = typeof cond === 'boolean' ? cond : typeof cond === 'number' ? cond !== 0 : Boolean(cond)
            return truthy ? scalar(items[1]) : scalar(items[2])
          }
          if (upper === 'IFS') {
            for (let k = 0; k + 1 < items.length; k += 2) {
              const cond = scalar(items[k])
              if (cond === true || (typeof cond === 'number' && cond !== 0)) return scalar(items[k + 1])
            }
            throw new Error('#N/A')
          }
          if (upper === 'AND') return args.every((v) => v === true || (typeof v === 'number' && v !== 0))
          if (upper === 'OR') return args.some((v) => v === true || (typeof v === 'number' && v !== 0))
          if (upper === 'NOT') {
            const v = scalar(items[0])
            return !(v === true || (typeof v === 'number' && v !== 0))
          }
          if (upper === 'COUNTIF') {
            const r = items[0]?.kind === 'range' ? items[0].vals : [scalar(items[0])]
            const crit = scalar(items[1])
            return r.filter((v) => v !== '' && matchCriteria(v, crit)).length
          }
          if (upper === 'SUMIF' || upper === 'AVERAGEIF') {
            const r = items[0]?.kind === 'range' ? items[0].vals : [scalar(items[0])]
            const crit = scalar(items[1])
            const sumR = items[2]?.kind === 'range' ? items[2].vals : r
            let total = 0,
              cnt = 0
            r.forEach((v, idx) => {
              if (v !== '' && matchCriteria(v, crit)) {
                const sv = sumR[idx]
                if (typeof sv === 'number') {
                  total += sv
                  cnt++
                }
              }
            })
            return upper === 'AVERAGEIF' ? (cnt ? total / cnt : 0) : total
          }
          if (upper === 'VLOOKUP') {
            const needle = scalar(items[0])
            const tbl = items[1]
            const colIdx = Math.round(toNum(scalar(items[2])))
            if (!tbl || tbl.kind !== 'range' || colIdx < 1 || colIdx > tbl.cols) throw new Error('#REF!')
            for (let r = 0; r < tbl.rows; r++) {
              const k = tbl.vals[r * tbl.cols]
              if (String(k).toLowerCase() === String(needle).toLowerCase()) return tbl.vals[r * tbl.cols + colIdx - 1] ?? ''
            }
            throw new Error('#N/A')
          }
          if (upper === 'INDEX') {
            const tbl = items[0]
            const rIdx = Math.round(toNum(scalar(items[1]))) || 1
            const cIdx = items[2] ? Math.round(toNum(scalar(items[2]))) : 1
            if (!tbl || tbl.kind !== 'range' || rIdx < 1 || rIdx > tbl.rows || cIdx < 1 || cIdx > tbl.cols)
              throw new Error('#REF!')
            return tbl.vals[(rIdx - 1) * tbl.cols + (cIdx - 1)] ?? ''
          }
          if (upper === 'MATCH') {
            const needle = String(scalar(items[0])).toLowerCase()
            const arr = items[1]?.kind === 'range' ? items[1].vals : [scalar(items[1])]
            const found = arr.findIndex((v) => String(v).toLowerCase() === needle)
            if (found < 0) throw new Error('#N/A')
            return found + 1
          }
          if (upper === 'CONCAT' || upper === 'CONCATENATE') return args.map((v) => String(v)).join('')
          if (upper === 'LEFT') return String(scalar(items[0])).slice(0, Math.max(0, Math.round(toNum(scalar(items[1]) || 1))))
          if (upper === 'RIGHT') {
            const s = String(scalar(items[0]))
            const n = Math.max(0, Math.round(toNum(scalar(items[1]) || 1)))
            return n ? s.slice(-n) : ''
          }
          if (upper === 'MID') {
            const s = String(scalar(items[0]))
            const start = Math.max(1, Math.round(toNum(scalar(items[1]))))
            const len = Math.max(0, Math.round(toNum(scalar(items[2]))))
            return s.slice(start - 1, start - 1 + len)
          }
          if (upper === 'LEN') return String(scalar(items[0])).length
          if (upper === 'TRIM') return String(scalar(items[0])).trim().replace(/\s+/g, ' ')
          if (upper === 'UPPER') return String(scalar(items[0])).toUpperCase()
          if (upper === 'LOWER') return String(scalar(items[0])).toLowerCase()
          if (upper === 'SUBSTITUTE') return String(scalar(items[0])).split(String(scalar(items[1]))).join(String(scalar(items[2])))
          if (upper === 'VALUE') return toNum(scalar(items[0]))
          if (upper === 'TODAY') return new Date().toISOString().slice(0, 10)
          if (upper === 'YEAR' || upper === 'MONTH' || upper === 'DAY') {
            const d = new Date(String(scalar(items[0])))
            if (Number.isNaN(d.getTime())) throw new Error('#VALUE!')
            return upper === 'YEAR' ? d.getFullYear() : upper === 'MONTH' ? d.getMonth() + 1 : d.getDate()
          }
          throw new Error('#NAME?')
        }
        if (upper === 'TRUE') return true
        if (upper === 'FALSE') return false
        return cellValue(tok.v)
      }
      throw new Error('#ERR!')
    }

    const parseUnary = (): Val => {
      if (peek()?.t === 'op' && (peek().v === '+' || peek().v === '-')) {
        const op = take().v
        const v = toNum(parseUnary())
        return op === '-' ? -v : v
      }
      return parsePrimary()
    }

    const parsePow = (): Val => {
      let left = parseUnary()
      while (peek()?.t === 'op' && peek().v === '^') {
        take()
        left = toNum(left) ** toNum(parseUnary())
      }
      return left
    }

    const parseMul = (): Val => {
      let left = parsePow()
      while (peek()?.t === 'op' && (peek().v === '*' || peek().v === '/')) {
        const op = take().v
        const right = toNum(parsePow())
        if (op === '/') {
          if (right === 0) throw new Error('#DIV/0!')
          left = toNum(left) / right
        } else left = toNum(left) * right
      }
      return left
    }

    const parseAdd = (): Val => {
      let left = parseMul()
      while (peek()?.t === 'op' && (peek().v === '+' || peek().v === '-')) {
        const op = take().v
        const right = toNum(parseMul())
        left = op === '+' ? toNum(left) + right : toNum(left) - right
      }
      return left
    }

    const parseConcat = (): Val => {
      let left = parseAdd()
      while (peek()?.t === 'op' && peek().v === '&') {
        take()
        left = String(left) + String(parseAdd())
      }
      return left
    }

    const parseCompare = (): Val => {
      let left = parseConcat()
      while (peek()?.t === 'op' && ['=', '<>', '!=', '<', '>', '<=', '>='].includes(String(peek().v))) {
        const op = String(take().v)
        const right = parseConcat()
        if (op === '=') left = left === right
        else if (op === '<>' || op === '!=') left = left !== right
        else if (op === '<') left = toNum(left) < toNum(right)
        else if (op === '>') left = toNum(left) > toNum(right)
        else if (op === '<=') left = toNum(left) <= toNum(right)
        else left = toNum(left) >= toNum(right)
      }
      return left
    }

    const res = parseCompare()
    if (pos < tokens.length) return '#ERR!'
    if (typeof res === 'number') {
      if (!Number.isFinite(res)) return '#ERR!'
      return String(Number(res.toFixed(10)))
    }
    if (typeof res === 'boolean') return res ? 'TRUE' : 'FALSE'
    return res
  } catch (err) {
    const msg = err instanceof Error ? err.message : '#ERR!'
    return msg.startsWith('#') ? msg : '#ERR!'
  }
}

export function formatCellValue(value: string, numfmt?: string): string {
  if (!value || value.startsWith('#') || !numfmt || numfmt === 'general') return value
  const n = Number(value)
  if (!Number.isFinite(n)) return value
  if (numfmt === 'currency') return '¥' + n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
  if (numfmt === 'percent') return (n * 100).toLocaleString('zh-CN', { maximumFractionDigits: 2 }) + '%'
  if (numfmt === 'comma') return n.toLocaleString('zh-CN', { maximumFractionDigits: 2 })
  if (numfmt === 'fixed0') return n.toFixed(0)
  if (numfmt === 'fixed1') return n.toFixed(1)
  if (numfmt === 'fixed2') return n.toFixed(2)
  if (numfmt === 'fixed3') return n.toFixed(3)
  return value
}
