const COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

export type SheetMeta = { id: string; name: string }

export type DvRule = {
  id: string
  sheet: string
  range: string
  kind: 'list' | 'number' | 'length'
  options?: string[]
  min?: number
  max?: number
  prompt?: string
}

export type ChartDef = {
  id: string
  sheet: string
  type: 'bar' | 'line' | 'pie'
  title: string
  range: string
  x?: number
  y?: number
  w?: number
  h?: number
}

export type DefinedNames = Record<string, string>

export type EvalStep = {
  step: string
  expr: string
  result: string
}

export const NAME_KEY_RE = /^[A-Za-z_][A-Za-z0-9_.]{0,31}$/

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

export function cellInRange(bareCell: string, range: string): boolean {
  const cell = parseCell(bareCell)
  if (!cell) return false
  const clean = stripSheet(range).trim()
  if (!clean) return false
  if (clean.includes(':')) {
    const [a, b] = clean.split(':', 2)
    const p1 = parseCell(a)
    const p2 = parseCell(b)
    if (!p1 || !p2) return false
    const c1 = Math.min(p1[0], p2[0]),
      c2 = Math.max(p1[0], p2[0])
    const r1 = Math.min(p1[1], p2[1]),
      r2 = Math.max(p1[1], p2[1])
    return cell[0] >= c1 && cell[0] <= c2 && cell[1] >= r1 && cell[1] <= r2
  }
  const single = parseCell(clean)
  return Boolean(single && single[0] === cell[0] && single[1] === cell[1])
}

export function validateCellInput(val: string, rule: DvRule): { ok: boolean; message?: string } {
  if (val === '') return { ok: true }
  if (rule.kind === 'list') {
    const opts = (rule.options || []).map((s) => s.trim()).filter(Boolean)
    if (!opts.length || opts.includes(val)) return { ok: true }
    return { ok: false, message: rule.prompt || `输入值必须为列表选项之一：${opts.join(' / ')}` }
  }
  if (rule.kind === 'number') {
    const n = Number(val)
    if (val.trim() === '' || !Number.isFinite(n)) {
      return { ok: false, message: rule.prompt || '请输入有效的数值' }
    }
    if (typeof rule.min === 'number' && n < rule.min) {
      return { ok: false, message: rule.prompt || `数值不能小于 ${rule.min}` }
    }
    if (typeof rule.max === 'number' && n > rule.max) {
      return { ok: false, message: rule.prompt || `数值不能大于 ${rule.max}` }
    }
    return { ok: true }
  }
  if (rule.kind === 'length') {
    const len = [...val].length
    if (typeof rule.min === 'number' && len < rule.min) {
      return { ok: false, message: rule.prompt || `文本长度不能少于 ${rule.min} 个字符` }
    }
    if (typeof rule.max === 'number' && len > rule.max) {
      return { ok: false, message: rule.prompt || `文本长度不能超过 ${rule.max} 个字符` }
    }
    return { ok: true }
  }
  return { ok: true }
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
    if (/[A-Za-z_$\u4e00-\u9fff]/.test(ch)) {
      let j = i
      while (j < src.length && /[A-Za-z0-9_$:!.\u4e00-\u9fff]/.test(src[j])) j++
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

function lookupDefinedName(name: string, names: DefinedNames): string | undefined {
  if (!names) return undefined
  if (Object.prototype.hasOwnProperty.call(names, name)) return names[name]
  const low = name.toLowerCase()
  for (const [k, v] of Object.entries(names)) {
    if (k.toLowerCase() === low) return v
  }
  return undefined
}

function evalFormulaExpr(
  rawExpr: string,
  currentPrefix: string,
  read: (k: string) => string,
  sheets: SheetMeta[],
  names: DefinedNames,
  seen: Set<string>,
  trace?: EvalStep[],
): string {
  const resolvePrefix = (ref: string): [string, string] => {
    const cleanRef = ref.replace(/^'(.*)'!/, '$1!')
    if (!cleanRef.includes('!')) return [currentPrefix, cleanRef.toUpperCase()]
    const [sheetPart, rest] = cleanRef.split('!', 2)
    const found = sheets.find(
      (s) => s.id.toLowerCase() === sheetPart.toLowerCase() || s.name.toLowerCase() === sheetPart.toLowerCase(),
    )
    if (!found) throw new Error('#REF!')
    return [found.id === 's1' ? '' : found.id + '!', rest.toUpperCase()]
  }

  const formatVal = (v: Val): string => {
    if (typeof v === 'number') return Number.isFinite(v) ? String(Number(v.toFixed(10))) : '#ERR!'
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
    return v
  }

  const tokens = tokenize(rawExpr)
  if (!tokens.length) return ''
  let pos = 0
  const peek = () => tokens[pos]
  const peekNext = () => tokens[pos + 1]
  const take = () => tokens[pos++]

  const cellValue = (ref: string): Val => {
    const [pref, bare] = resolvePrefix(ref)
    const clean = bare.replace(/\$/g, '')
    if (!parseCell(clean)) throw new Error('#REF!')
    const evaluated = evaluateCell(pref + clean, read, sheets, names, new Set(seen))
    if (evaluated.startsWith('#')) throw new Error(evaluated)
    if (evaluated === '') return ''
    const n = Number(evaluated)
    return Number.isFinite(n) ? n : evaluated
  }

  const resolveRange = (rangeExpr: string): { kind: 'range'; vals: Val[]; cols: number; rows: number } => {
    const [pref, rest] = resolvePrefix(rangeExpr)
    const [a, b] = rest.split(':')
    const p1 = parseCell(a),
      p2 = parseCell(b)
    const cells = expandRange(a, b, pref)
    if (!cells.length || !p1 || !p2) throw new Error('#REF!')
    return {
      kind: 'range',
      vals: cells.map((c) => cellValue(c)),
      cols: Math.abs(p2[0] - p1[0]) + 1,
      rows: Math.abs(p2[1] - p1[1]) + 1,
    }
  }

  const collectArgs = (): ArgItem[] => {
    const items: ArgItem[] = []
    while (peek() && !(peek().t === 'op' && peek().v === ')')) {
      const cur = peek()
      const nxt = peekNext()
      const isArgEnd = !nxt || (nxt.t === 'op' && (nxt.v === ',' || nxt.v === ')'))
      if (cur.t === 'id' && cur.v.includes(':') && isArgEnd) {
        take()
        items.push(resolveRange(cur.v))
      } else if (cur.t === 'id' && isArgEnd) {
        const defTarget = lookupDefinedName(cur.v, names)?.replace(/^=/, '').trim()
        if (defTarget && defTarget.includes(':')) {
          take()
          items.push(resolveRange(defTarget))
        } else {
          items.push({ kind: 'val', val: parseCompare() })
        }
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
          const res = failed || String(first).startsWith('#') ? fallback : first
          trace?.push({ step: '函数求值 IFERROR', expr: `IFERROR(${failed ? '#ERR!' : formatVal(first)}, ${formatVal(fallback)})`, result: formatVal(res) })
          return res
        }
        const items = collectArgs()
        const close = take()
        if (!close || close.t !== 'op' || close.v !== ')') throw new Error('#ERR!')
        const args = flatVals(items)
        const nums = args.filter((x): x is number => typeof x === 'number')
        const recordFn = (val: Val): Val => {
          if (trace) {
            const argPreview = items
              .map((it) =>
                it.kind === 'range'
                  ? `[${it.vals.slice(0, 6).map(formatVal).join(', ')}${it.vals.length > 6 ? ', …' : ''}]`
                  : formatVal(it.val),
              )
              .join(', ')
            trace.push({ step: `函数求值 ${upper}`, expr: `${upper}(${argPreview})`, result: formatVal(val) })
          }
          return val
        }
        if (upper === 'SUM') return recordFn(nums.reduce((a, b) => a + b, 0))
        if (upper === 'AVERAGE' || upper === 'AVG')
          return recordFn(nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0)
        if (upper === 'MIN') return recordFn(nums.length ? Math.min(...nums) : 0)
        if (upper === 'MAX') return recordFn(nums.length ? Math.max(...nums) : 0)
        if (upper === 'COUNT') return recordFn(nums.length)
        if (upper === 'COUNTA') return recordFn(args.filter((x) => x !== '').length)
        if (upper === 'PRODUCT') return recordFn(nums.length ? nums.reduce((a, b) => a * b, 1) : 0)
        if (upper === 'MEDIAN') {
          if (!nums.length) return recordFn(0)
          const s = [...nums].sort((a, b) => a - b)
          const m = s.length >> 1
          return recordFn(s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2)
        }
        if (upper === 'ABS') return recordFn(Math.abs(toNum(scalar(items[0]))))
        if (upper === 'INT') return recordFn(Math.floor(toNum(scalar(items[0]))))
        if (upper === 'SQRT') {
          const x = toNum(scalar(items[0]))
          if (x < 0) throw new Error('#NUM!')
          return recordFn(Math.sqrt(x))
        }
        if (upper === 'POWER') return recordFn(toNum(scalar(items[0])) ** toNum(scalar(items[1])))
        if (upper === 'MOD') {
          const d = toNum(scalar(items[1]))
          if (d === 0) throw new Error('#DIV/0!')
          return recordFn(toNum(scalar(items[0])) % d)
        }
        if (upper === 'FLOOR') {
          const step = toNum(scalar(items[1])) || 1
          return recordFn(Math.floor(toNum(scalar(items[0])) / step) * step)
        }
        if (upper === 'CEILING') {
          const step = toNum(scalar(items[1])) || 1
          return recordFn(Math.ceil(toNum(scalar(items[0])) / step) * step)
        }
        if (upper === 'ROUND') {
          const d = Math.max(0, Math.min(8, Math.round(toNum(scalar(items[1])))))
          const f = 10 ** d
          return recordFn(Math.round(toNum(scalar(items[0])) * f) / f)
        }
        if (upper === 'IF') {
          const cond = scalar(items[0])
          const truthy = typeof cond === 'boolean' ? cond : typeof cond === 'number' ? cond !== 0 : Boolean(cond)
          return recordFn(truthy ? scalar(items[1]) : scalar(items[2]))
        }
        if (upper === 'IFS') {
          for (let k = 0; k + 1 < items.length; k += 2) {
            const cond = scalar(items[k])
            if (cond === true || (typeof cond === 'number' && cond !== 0)) return recordFn(scalar(items[k + 1]))
          }
          throw new Error('#N/A')
        }
        if (upper === 'AND') return recordFn(args.every((v) => v === true || (typeof v === 'number' && v !== 0)))
        if (upper === 'OR') return recordFn(args.some((v) => v === true || (typeof v === 'number' && v !== 0)))
        if (upper === 'NOT') {
          const v = scalar(items[0])
          return recordFn(!(v === true || (typeof v === 'number' && v !== 0)))
        }
        if (upper === 'COUNTIF') {
          const r = items[0]?.kind === 'range' ? items[0].vals : [scalar(items[0])]
          const crit = scalar(items[1])
          return recordFn(r.filter((v) => v !== '' && matchCriteria(v, crit)).length)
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
          return recordFn(upper === 'AVERAGEIF' ? (cnt ? total / cnt : 0) : total)
        }
        if (upper === 'VLOOKUP') {
          const needle = scalar(items[0])
          const tbl = items[1]
          const colIdx = Math.round(toNum(scalar(items[2])))
          if (!tbl || tbl.kind !== 'range' || colIdx < 1 || colIdx > tbl.cols) throw new Error('#REF!')
          for (let r = 0; r < tbl.rows; r++) {
            const k = tbl.vals[r * tbl.cols]
            if (String(k).toLowerCase() === String(needle).toLowerCase())
              return recordFn(tbl.vals[r * tbl.cols + colIdx - 1] ?? '')
          }
          throw new Error('#N/A')
        }
        if (upper === 'INDEX') {
          const tbl = items[0]
          const rIdx = Math.round(toNum(scalar(items[1]))) || 1
          const cIdx = items[2] ? Math.round(toNum(scalar(items[2]))) : 1
          if (!tbl || tbl.kind !== 'range' || rIdx < 1 || rIdx > tbl.rows || cIdx < 1 || cIdx > tbl.cols)
            throw new Error('#REF!')
          return recordFn(tbl.vals[(rIdx - 1) * tbl.cols + (cIdx - 1)] ?? '')
        }
        if (upper === 'MATCH') {
          const needle = String(scalar(items[0])).toLowerCase()
          const arr = items[1]?.kind === 'range' ? items[1].vals : [scalar(items[1])]
          const found = arr.findIndex((v) => String(v).toLowerCase() === needle)
          if (found < 0) throw new Error('#N/A')
          return recordFn(found + 1)
        }
        if (upper === 'CONCAT' || upper === 'CONCATENATE') return recordFn(args.map((v) => String(v)).join(''))
        if (upper === 'LEFT')
          return recordFn(String(scalar(items[0])).slice(0, Math.max(0, Math.round(toNum(scalar(items[1]) || 1)))))
        if (upper === 'RIGHT') {
          const s = String(scalar(items[0]))
          const n = Math.max(0, Math.round(toNum(scalar(items[1]) || 1)))
          return recordFn(n ? s.slice(-n) : '')
        }
        if (upper === 'MID') {
          const s = String(scalar(items[0]))
          const start = Math.max(1, Math.round(toNum(scalar(items[1]))))
          const len = Math.max(0, Math.round(toNum(scalar(items[2]))))
          return recordFn(s.slice(start - 1, start - 1 + len))
        }
        if (upper === 'LEN') return recordFn(String(scalar(items[0])).length)
        if (upper === 'TRIM') return recordFn(String(scalar(items[0])).trim().replace(/\s+/g, ' '))
        if (upper === 'UPPER') return recordFn(String(scalar(items[0])).toUpperCase())
        if (upper === 'LOWER') return recordFn(String(scalar(items[0])).toLowerCase())
        if (upper === 'SUBSTITUTE')
          return recordFn(String(scalar(items[0])).split(String(scalar(items[1]))).join(String(scalar(items[2]))))
        if (upper === 'VALUE') return recordFn(toNum(scalar(items[0])))
        if (upper === 'TODAY') return recordFn(new Date().toISOString().slice(0, 10))
        if (upper === 'YEAR' || upper === 'MONTH' || upper === 'DAY') {
          const d = new Date(String(scalar(items[0])))
          if (Number.isNaN(d.getTime())) throw new Error('#VALUE!')
          return recordFn(upper === 'YEAR' ? d.getFullYear() : upper === 'MONTH' ? d.getMonth() + 1 : d.getDate())
        }
        throw new Error('#NAME?')
      }
      if (upper === 'TRUE') return true
      if (upper === 'FALSE') return false
      const defTarget = lookupDefinedName(tok.v, names)?.replace(/^=/, '').trim()
      if (defTarget !== undefined) {
        const nameKey = `__name__:${tok.v.toLowerCase()}`
        if (seen.has(nameKey)) throw new Error('#CYCLE!')
        const nextSeen = new Set(seen)
        nextSeen.add(nameKey)
        if (defTarget.includes(':')) {
          const firstCell = defTarget.split(':', 2)[0]
          return cellValue(firstCell)
        }
        const directNum = Number(defTarget)
        if (defTarget !== '' && Number.isFinite(directNum)) return directNum
        if (parseCell(stripSheet(defTarget))) return cellValue(defTarget)
        const evaluated = evalFormulaExpr(defTarget, currentPrefix, read, sheets, names, nextSeen)
        if (evaluated.startsWith('#')) throw new Error(evaluated)
        const n = Number(evaluated)
        return evaluated !== '' && Number.isFinite(n) ? n : evaluated
      }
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
  return formatVal(res)
}

export function evaluateCell(
  key: string,
  read: (k: string) => string,
  sheets: SheetMeta[] = [{ id: 's1', name: 'Sheet1' }],
  names: DefinedNames = {},
  seen = new Set<string>(),
): string {
  const raw = read(key)
  if (!raw.startsWith('=')) return raw
  // Backward-compatibility guard if a caller passed a Set as the 4th arg.
  const actualNames: DefinedNames = names instanceof Set ? {} : names
  const actualSeen: Set<string> = names instanceof Set ? (names as unknown as Set<string>) : seen
  if (actualSeen.has(key)) return '#CYCLE!'
  actualSeen.add(key)
  const currentPrefix = key.includes('!') ? key.split('!', 2)[0] + '!' : ''
  try {
    return evalFormulaExpr(raw.slice(1), currentPrefix, read, sheets, actualNames, actualSeen)
  } catch (err) {
    const msg = err instanceof Error ? err.message : '#ERR!'
    return msg.startsWith('#') ? msg : '#ERR!'
  }
}

export function evaluateFormulaSteps(
  expr: string,
  read: (k: string) => string,
  sheets: SheetMeta[] = [{ id: 's1', name: 'Sheet1' }],
  names: DefinedNames = {},
  activeSheetId = 's1',
): EvalStep[] {
  const trimmed = expr.trim()
  if (!trimmed) return []
  if (!trimmed.startsWith('=')) {
    return [{ step: '常量值', expr: trimmed, result: trimmed }]
  }
  const currentPrefix = activeSheetId === 's1' ? '' : `${activeSheetId}!`
  const steps: EvalStep[] = [{ step: '原始公式', expr: trimmed, result: '开始解析' }]
  const body = trimmed.slice(1)

  try {
    const tokens = tokenize(body)
    let expanded = body
    const usedNames: string[] = []
    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i]
      const nxt = tokens[i + 1]
      if (tok.t === 'id' && !(nxt?.t === 'op' && nxt.v === '(')) {
        const target = lookupDefinedName(tok.v, names)
        if (target) {
          usedNames.push(`${tok.v} → ${target}`)
          expanded = expanded.replace(new RegExp(`\\b${tok.v.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'g'), target)
        }
      }
    }
    if (usedNames.length) {
      steps.push({ step: '替换名称', expr: '=' + expanded, result: usedNames.join('；') })
    }

    const fnTrace: EvalStep[] = []
    const finalResult = evalFormulaExpr(body, currentPrefix, read, sheets, names, new Set<string>(), fnTrace)
    for (const st of fnTrace) steps.push(st)
    steps.push({ step: '最终结果', expr: trimmed, result: finalResult })
  } catch (err) {
    const msg = err instanceof Error ? err.message : '#ERR!'
    steps.push({ step: '求值出错', expr: trimmed, result: msg.startsWith('#') ? msg : '#ERR!' })
  }
  return steps
}

export function extractChartSeries(
  range: string,
  sheetId: string,
  read: (k: string) => string,
  sheets: SheetMeta[] = [{ id: 's1', name: 'Sheet1' }],
  names: DefinedNames = {},
): { label: string; value: number }[] {
  let target = range.trim()
  if (!target) return []
  const resolvedName = lookupDefinedName(target, names)
  if (resolvedName) target = resolvedName.replace(/^=/, '').trim()

  let prefix = sheetId === 's1' ? '' : `${sheetId}!`
  let bareRange = target
  if (target.includes('!')) {
    const [sheetPart, rest] = target.split('!', 2)
    const found = sheets.find(
      (s) => s.id.toLowerCase() === sheetPart.toLowerCase() || s.name.toLowerCase() === sheetPart.toLowerCase(),
    )
    prefix = found ? (found.id === 's1' ? '' : `${found.id}!`) : prefix
    bareRange = rest
  }

  const [startRef, endRef] = bareRange.includes(':') ? bareRange.split(':', 2) : [bareRange, bareRange]
  const p1 = parseCell(startRef)
  const p2 = parseCell(endRef)
  if (!p1 || !p2) return []

  const c1 = Math.min(p1[0], p2[0]),
    c2 = Math.max(p1[0], p2[0])
  const r1 = Math.min(p1[1], p2[1]),
    r2 = Math.max(p1[1], p2[1])
  const out: { label: string; value: number }[] = []

  if (c2 > c1) {
    for (let r = r1; r <= r2; r++) {
      const label = evaluateCell(prefix + COLS[c1] + r, read, sheets, names).trim() || `第${r}行`
      const valStr = evaluateCell(prefix + COLS[c1 + 1] + r, read, sheets, names).trim()
      const num = Number(valStr)
      if (valStr !== '' && Number.isFinite(num)) {
        out.push({ label, value: num })
      }
    }
  } else {
    for (let r = r1; r <= r2; r++) {
      const valStr = evaluateCell(prefix + COLS[c1] + r, read, sheets, names).trim()
      const num = Number(valStr)
      if (valStr !== '' && Number.isFinite(num)) {
        const leftLabel = c1 > 0 ? evaluateCell(prefix + COLS[c1 - 1] + r, read, sheets, names).trim() : ''
        out.push({ label: leftLabel || `${COLS[c1]}${r}`, value: num })
      }
    }
  }
  return out.slice(0, 20)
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
