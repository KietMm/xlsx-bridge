/**
 * Formula text: `_xlfn.` / `_xlfn._xlws.` / `_xlpm.` storage prefixes,
 * `A1#` spill refs <-> `_xlfn.ANCHORARRAY(A1)`, and shared-formula shifting.
 * All rewriting is token-based so string literals, quoted sheet names,
 * structured references and error literals are never touched.
 */

type Tok =
  | { k: 'str' | 'quoted' | 'bracket' | 'error' | 'word' | 'ws'; v: string }
  | { k: 'p'; v: string }

const ERRORS = ['#GETTING_DATA', '#BLOCKED!', '#DIV/0!', '#VALUE!', '#SPILL!', '#CALC!', '#NULL!', '#NAME?', '#REF!', '#NUM!', '#N/A']

export const isErrorLiteral = (s: string): boolean => ERRORS.includes(s.toUpperCase())

const isWordChar = (c: string) => {
  const n = c.charCodeAt(0)
  if (n < 128) return (n >= 48 && n <= 57) || (n >= 65 && n <= 90) || (n >= 97 && n <= 122) || n === 95 || n === 46 || n === 36 || n === 92 || n === 63
  return /[\p{L}\p{N}]/u.test(c)
}

function tokenize(src: string): Tok[] {
  const ch = Array.from(src)
  const out: Tok[] = []
  let i = 0
  while (i < ch.length) {
    const c = ch[i]!
    if (c === '"' || c === "'") {
      let s = c
      i++
      while (i < ch.length) {
        s += ch[i]
        if (ch[i] === c) {
          if (ch[i + 1] === c) {
            s += c
            i += 2
            continue
          }
          i++
          break
        }
        i++
      }
      out.push({ k: c === '"' ? 'str' : 'quoted', v: s })
    } else if (c === '[') {
      let depth = 0
      let s = ''
      while (i < ch.length) {
        const x = ch[i]!
        s += x
        i++
        if (x === "'" && i < ch.length) {
          s += ch[i]
          i++
          continue
        }
        if (x === '[') depth++
        else if (x === ']' && --depth === 0) break
      }
      out.push({ k: 'bracket', v: s })
    } else if (c === '#') {
      const prev = out[out.length - 1]
      const prevIsRef = prev && (prev.k === 'word' || (prev.k === 'p' && prev.v === ')'))
      const rest = ch.slice(i, i + 14).join('').toUpperCase()
      const e = prevIsRef ? undefined : ERRORS.find((x) => rest.startsWith(x))
      if (e) {
        out.push({ k: 'error', v: ch.slice(i, i + e.length).join('') })
        i += e.length
      } else {
        out.push({ k: 'p', v: '#' })
        i++
      }
    } else if (/\s/.test(c)) {
      let s = ''
      while (i < ch.length && /\s/.test(ch[i]!)) s += ch[i++]
      out.push({ k: 'ws', v: s })
    } else if (isWordChar(c)) {
      let s = ''
      while (i < ch.length && isWordChar(ch[i]!)) s += ch[i++]
      // scientific notation 1.5E+10
      if (/^[\d.]+[eE]$/.test(s) && (ch[i] === '+' || ch[i] === '-') && /\d/.test(ch[i + 1] ?? '')) {
        s += ch[i++]
        while (i < ch.length && /\d/.test(ch[i]!)) s += ch[i++]
      }
      out.push({ k: 'word', v: s })
    } else {
      out.push({ k: 'p', v: c })
      i++
    }
  }
  return out
}

const render = (t: Tok[]) => t.map((x) => x.v).join('')
const isP = (t: Tok | undefined, v: string) => !!t && t.k === 'p' && t.v === v
const isCall = (t: Tok[], i: number) => isP(t[i + 1], '(')

// ------------------------------------------------------------ function lists

/** Stored as `_xlfn._xlws.NAME`. */
export const XLWS_FUNCS = new Set(['FILTER', 'SORT'])

/**
 * Stored as `_xlfn.NAME` (functions added after Excel 2007). Source:
 * Microsoft "Issue: An _xlfn. prefix is displayed in front of a formula".
 */
export const XLFN_FUNCS = new Set([
  // 2010
  'AGGREGATE', 'BETA.DIST', 'BETA.INV', 'BINOM.DIST', 'BINOM.INV', 'CEILING.PRECISE', 'CHISQ.DIST', 'CHISQ.DIST.RT',
  'CHISQ.INV', 'CHISQ.INV.RT', 'CHISQ.TEST', 'CONFIDENCE.NORM', 'CONFIDENCE.T', 'COVARIANCE.P', 'COVARIANCE.S',
  'ERF.PRECISE', 'ERFC.PRECISE', 'EXPON.DIST', 'F.DIST', 'F.DIST.RT', 'F.INV', 'F.INV.RT', 'F.TEST', 'FLOOR.PRECISE',
  'GAMMA.DIST', 'GAMMA.INV', 'GAMMALN.PRECISE', 'HYPGEOM.DIST', 'LOGNORM.DIST', 'LOGNORM.INV', 'MODE.MULT',
  'MODE.SNGL', 'NEGBINOM.DIST', 'NETWORKDAYS.INTL', 'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV',
  'PERCENTILE.EXC', 'PERCENTILE.INC', 'PERCENTRANK.EXC', 'PERCENTRANK.INC', 'POISSON.DIST', 'QUARTILE.EXC',
  'QUARTILE.INC', 'RANK.AVG', 'RANK.EQ', 'STDEV.P', 'STDEV.S', 'T.DIST', 'T.DIST.2T', 'T.DIST.RT', 'T.INV', 'T.INV.2T',
  'T.TEST', 'VAR.P', 'VAR.S', 'WEIBULL.DIST', 'WORKDAY.INTL', 'ECMA.CEILING', 'ISO.CEILING',
  // 2013
  'ACOT', 'ACOTH', 'ARABIC', 'BASE', 'BINOM.DIST.RANGE', 'BITAND', 'BITLSHIFT', 'BITOR', 'BITRSHIFT', 'BITXOR',
  'CEILING.MATH', 'COMBINA', 'COT', 'COTH', 'CSC', 'CSCH', 'DAYS', 'DECIMAL', 'ENCODEURL', 'FILTERXML', 'FLOOR.MATH',
  'FORMULATEXT', 'GAMMA', 'GAUSS', 'IFNA', 'IMCOSH', 'IMCOT', 'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMSINH', 'IMTAN',
  'ISFORMULA', 'ISOWEEKNUM', 'MUNIT', 'NUMBERVALUE', 'PDURATION', 'PERMUTATIONA', 'PHI', 'RRI', 'SEC', 'SECH',
  'SHEET', 'SHEETS', 'SKEW.P', 'UNICHAR', 'UNICODE', 'WEBSERVICE', 'XOR',
  // 2016 / 2019
  'CONCAT', 'FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT',
  'FORECAST.LINEAR', 'IFS', 'MAXIFS', 'MINIFS', 'SWITCH', 'TEXTJOIN',
  // 2021 / 2024 / Microsoft 365
  'ANCHORARRAY', 'SINGLE', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'XLOOKUP', 'XMATCH', 'LET', 'LAMBDA',
  'STOCKHISTORY', 'FIELDVALUE', 'TEXTBEFORE', 'TEXTAFTER', 'TEXTSPLIT', 'VSTACK', 'HSTACK', 'TOROW', 'TOCOL',
  'WRAPROWS', 'WRAPCOLS', 'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'EXPAND', 'ARRAYTOTEXT', 'VALUETOTEXT',
  'BYROW', 'BYCOL', 'MAP', 'REDUCE', 'SCAN', 'MAKEARRAY', 'ISOMITTED', 'IMAGE', 'GROUPBY', 'PIVOTBY', 'PERCENTOF',
  'REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE', 'TRIMRANGE', 'TRANSLATE', 'DETECTLANGUAGE', 'COPILOT',
])

/** Functions whose result spills (dynamic array). */
export const DYNAMIC_FUNCS = new Set([
  'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'RANDARRAY', 'TEXTSPLIT', 'VSTACK', 'HSTACK', 'TOROW', 'TOCOL',
  'WRAPROWS', 'WRAPCOLS', 'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'EXPAND', 'BYROW', 'BYCOL', 'MAP', 'SCAN',
  'MAKEARRAY', 'GROUPBY', 'PIVOTBY', 'REGEXEXTRACT', 'TRIMRANGE', 'ANCHORARRAY', 'STOCKHISTORY',
])

const PREFIX_RE = /^(?:_xlfn\.|_xlws\.|_xlpm\.)+/i
const stripPrefixes = (w: string) => w.replace(PREFIX_RE, '')

function matchingParen(t: Tok[], open: number): number {
  let depth = 0
  for (let j = open; j < t.length; j++) {
    const x = t[j]!
    if (x.k !== 'p') continue
    if (x.v === '(' || x.v === '{') depth++
    else if (x.v === ')' || x.v === '}') {
      if (--depth === 0) return j
    }
  }
  return -1
}

function callArgs(t: Tok[], open: number, close: number): [number, number][] {
  const args: [number, number][] = []
  let depth = 0
  let start = open + 1
  for (let j = open + 1; j < close; j++) {
    const x = t[j]!
    if (x.k !== 'p') continue
    if (x.v === '(' || x.v === '{') depth++
    else if (x.v === ')' || x.v === '}') depth--
    else if (x.v === ',' && depth === 0) {
      args.push([start, j])
      start = j + 1
    }
  }
  args.push([start, close])
  return args
}

/** File -> Univer: strip storage prefixes, `ANCHORARRAY(A1)` -> `A1#`. No leading `=`. */
export function fromFile(f: string): string {
  if (!/_xl/i.test(f)) return f // nothing to strip: the common case
  const t = tokenize(f)
  for (const x of t) if (x.k === 'word') x.v = stripPrefixes(x.v)
  for (let i = 0; i < t.length; i++) {
    const x = t[i]!
    if (x.k === 'word' && x.v.toUpperCase() === 'ANCHORARRAY' && isCall(t, i)) {
      const close = matchingParen(t, i + 1)
      if (close < 0) continue
      const inner = t.slice(i + 2, close)
      const simple = inner.length > 0 && inner.every((y) => y.k === 'word' || y.k === 'quoted' || y.k === 'bracket' || isP(y, '!') || isP(y, ':'))
      if (simple) t.splice(i, close - i + 1, ...inner, { k: 'p', v: '#' })
    }
  }
  return render(t)
}

/** Univer -> file: add the prefixes Excel needs. Accepts a leading `=`; returns without. */
export function toFile(formula: string): string {
  const t = tokenize(formula.replace(/^=/, ''))
  // ref#  ->  _xlfn.ANCHORARRAY(ref)
  for (let i = 1; i < t.length; i++) {
    if (!isP(t[i], '#') || t[i - 1]!.k !== 'word') continue
    let start = i - 1
    if (start >= 2 && isP(t[start - 1], '!') && (t[start - 2]!.k === 'word' || t[start - 2]!.k === 'quoted')) start -= 2
    const rep: Tok[] = [{ k: 'word', v: '_xlfn.ANCHORARRAY' }, { k: 'p', v: '(' }, ...t.slice(start, i), { k: 'p', v: ')' }]
    t.splice(start, i - start + 1, ...rep)
    i = start + rep.length - 1
  }
  // LET / LAMBDA parameter names, valid only inside their own call
  const isParam = new Set<Tok>()
  for (let i = 0; i < t.length; i++) {
    const x = t[i]!
    if (x.k !== 'word' || !isCall(t, i)) continue
    const name = stripPrefixes(x.v).toUpperCase()
    if (name !== 'LET' && name !== 'LAMBDA') continue
    const close = matchingParen(t, i + 1)
    if (close < 0) continue
    const args = callArgs(t, i + 1, close)
    const params = new Set<string>()
    args.slice(0, -1).forEach(([a, b], k) => {
      if (name === 'LET' && k % 2 === 1) return
      const words = t.slice(a, b).filter((y) => y.k !== 'ws')
      if (words.length === 1 && words[0]!.k === 'word') params.add(stripPrefixes(words[0]!.v).toUpperCase())
    })
    for (let j = i + 2; j < close; j++) if (t[j]!.k === 'word' && params.has(t[j]!.v.toUpperCase()) && !isP(t[j - 1], '!')) isParam.add(t[j]!)
  }
  for (let i = 0; i < t.length; i++) {
    const x = t[i]!
    if (x.k !== 'word' || /^_xl(fn|ws|pm)\./i.test(x.v)) continue
    const upper = x.v.toUpperCase()
    if (isParam.has(x)) x.v = `_xlpm.${x.v}`
    else if (isCall(t, i) && XLWS_FUNCS.has(upper)) x.v = `_xlfn._xlws.${x.v}`
    else if (isCall(t, i) && XLFN_FUNCS.has(upper)) x.v = `_xlfn.${x.v}`
  }
  return render(t)
}

/** Does the formula use a function that spills (or a spill reference)? */
export function isDynamic(formula: string): boolean {
  const t = tokenize(formula.replace(/^=/, ''))
  return t.some((x, i) => (x.k === 'word' && isCall(t, i) && DYNAMIC_FUNCS.has(stripPrefixes(x.v).toUpperCase())) || isP(x, '#'))
}

// ---------------------------------------------------------------- references

export const MAX_ROW = 1_048_576
export const MAX_COL = 16_384

export function colToLetters(c: number): string {
  let s = ''
  let n = c + 1
  while (n > 0) {
    const r = (n - 1) % 26
    s = String.fromCharCode(65 + r) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

export function lettersToCol(s: string): number | undefined {
  if (!/^[A-Za-z]{1,3}$/.test(s)) return undefined
  let n = 0
  for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n > MAX_COL ? undefined : n - 1
}

/** "B3" -> [row 2, col 1] (0-based). */
export function parseA1(s: string): [number, number] | undefined {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(s)
  if (!m) return undefined
  const col = lettersToCol(m[1]!)
  const row = Number(m[2])
  if (col === undefined || row < 1 || row > MAX_ROW) return undefined
  return [row - 1, col]
}

export const a1 = (row: number, col: number): string => `${colToLetters(col)}${row + 1}`

export interface Range {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export function parseRange(s: string): Range | undefined {
  const [x, y = x] = s.split(':')
  const a = parseA1(x ?? '')
  const b = parseA1(y ?? '')
  if (!a || !b) return undefined
  return { startRow: Math.min(a[0], b[0]), endRow: Math.max(a[0], b[0]), startColumn: Math.min(a[1], b[1]), endColumn: Math.max(a[1], b[1]) }
}

export function rangeToA1(r: Range): string {
  const s = a1(r.startRow, r.startColumn)
  const e = a1(r.endRow, r.endColumn)
  return s === e ? s : `${s}:${e}`
}

const REF_RE = /^(\$?)([A-Za-z]{1,3})?(\$?)(\d{1,7})?$/

/** Shift relative references by (dr, dc); out-of-range becomes `#REF!`. */
export function shiftFormula(f: string, dr: number, dc: number): string {
  if (!dr && !dc) return f
  const t = tokenize(f)
  for (let i = 0; i < t.length; i++) {
    const x = t[i]!
    if (x.k !== 'word' || isCall(t, i)) continue
    const prev = t[i - 1]
    const next = t[i + 1]
    if (prev?.k === 'bracket' || next?.k === 'bracket' || isP(next, '!')) continue
    const m = REF_RE.exec(x.v)
    if (!m) continue
    let [, colAbs = '', colL, rowAbs = '', rowD] = m
    if (!colL && !rowD) continue
    if (colAbs && !colL) [colAbs, rowAbs] = ['', '$']
    const inRange = isP(prev, ':') || isP(next, ':')
    if ((!colL || !rowD) && !inRange) continue
    let bad = false
    let out = ''
    if (colL) {
      let c = lettersToCol(colL)
      if (c === undefined) continue
      if (!colAbs) c += dc
      if (c < 0 || c >= MAX_COL) bad = true
      out += colAbs + colToLetters(Math.max(0, c))
    }
    if (rowD) {
      let r = Number(rowD)
      if (r < 1 || r > MAX_ROW) continue
      if (!rowAbs) r += dr
      if (r < 1 || r > MAX_ROW) bad = true
      out += rowAbs + r
    }
    t[i] = bad ? { k: 'error', v: '#REF!' } : { k: 'word', v: out }
  }
  return render(t)
}
