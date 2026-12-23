/**
 * styles.xml <-> Univer IStyleData.
 *
 * Reading derives one Univer style per `cellXfs` entry (id `x{n}`).
 * Writing is append-only: an existing xf is reused when its derived style is
 * identical, otherwise font/fill/border/numFmt/xf records are appended.
 * dxfs (used by conditional formats), cellStyleXfs, cellStyles, tableStyles,
 * colors and extLst are never touched.
 */
import type { IStyleData } from './univer-types'
import { Elem, XML_DECL, el, parseDoc, type Doc } from './xml'

type Style = Record<string, unknown>

// ------------------------------------------------------------------- colours

const INDEXED = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000',
  '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080',
  'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080',
  'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99',
  '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699',
  '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
]

const argbToRgb = (v: string) => {
  const h = v.replace(/^#/, '').toUpperCase()
  return h.length === 8 ? h.slice(2) : h
}

function find(e: Elem, local: string): Elem | undefined {
  if (e.local === local) return e
  for (const c of e.elems()) {
    const r = find(c, local)
    if (r) return r
  }
  return undefined
}

export class Palette {
  /** Theme colours in SpreadsheetML index order: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink. */
  theme: string[] = []
  indexed: string[] = [...INDEXED]

  constructor(themeXml?: string, stylesRoot?: Elem) {
    if (themeXml) {
      try {
        const scheme = find(parseDoc(themeXml).root, 'clrScheme')
        if (scheme) {
          this.theme = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n) => {
            const c = scheme.child(n)?.elems()[0]
            const v = c?.local === 'srgbClr' ? c.attr('val') : c?.attr('lastClr')
            return (v ?? '000000').toUpperCase()
          })
        }
      } catch {
        /* theme is optional; fall back to no theme colours */
      }
    }
    const ic = stylesRoot?.child('colors')?.child('indexedColors')
    ic?.childrenNamed('rgbColor').forEach((c, i) => {
      const v = c.attr('rgb')
      if (v && i < this.indexed.length) this.indexed[i] = argbToRgb(v)
    })
  }

  /** CT_Color -> `#RRGGBB`. */
  resolve(c: Elem | undefined): string | undefined {
    if (!c || c.attr('auto') === '1') return undefined
    let base: string | undefined
    const rgb = c.attr('rgb')
    const theme = c.attr('theme')
    const indexed = c.attr('indexed')
    if (rgb) base = argbToRgb(rgb)
    else if (theme !== undefined) base = this.theme[Number(theme)]
    else if (indexed !== undefined) base = Number(indexed) < 64 ? this.indexed[Number(indexed)] : undefined
    if (!base || !/^[0-9A-F]{6}$/.test(base)) return undefined
    return `#${applyTint(base, Number(c.attr('tint') ?? 0))}`
  }
}

export function applyTint(hex: string, tint: number): string {
  if (!tint) return hex
  const p = (i: number) => parseInt(hex.slice(i, i + 2), 16) / 255
  const [r, g, b] = [p(0), p(2), p(4)]
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  let l = (max + min) / 2
  const d = max - min
  let h = 0
  let s = 0
  if (d) {
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4
    h /= 6
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  let rr = l
  let gg = l
  let bb = l
  if (s) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s
    const pp = 2 * l - q
    rr = hue(pp, q, h + 1 / 3)
    gg = hue(pp, q, h)
    bb = hue(pp, q, h - 1 / 3)
  }
  const c = (v: number) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).toUpperCase().padStart(2, '0')
  return c(rr) + c(gg) + c(bb)
}

/** Normalise a Univer colour (`#rgb`, `#rrggbb`, `rgb(r,g,b)`, `{rgb}`) to `#RRGGBB`. */
export function normColor(v: unknown): string | undefined {
  const s = (typeof v === 'string' ? v : v && typeof v === 'object' ? (v as { rgb?: unknown }).rgb : undefined) as string | undefined
  if (typeof s !== 'string') return undefined
  const t = s.trim()
  if (t.startsWith('#')) {
    const h = t.slice(1).toUpperCase()
    if (/^[0-9A-F]{3}$/.test(h)) return `#${[...h].map((c) => c + c).join('')}`
    if (/^[0-9A-F]{6}$/.test(h)) return `#${h}`
    if (/^[0-9A-F]{8}$/.test(h)) return `#${h.slice(2)}`
    return undefined
  }
  const m = /^rgba?\(([^)]*)\)$/i.exec(t)
  if (!m) return undefined
  const parts = m[1]!.split(',').slice(0, 3).map((x) => Math.max(0, Math.min(255, Math.round(Number(x.trim())))))
  if (parts.length !== 3 || parts.some(Number.isNaN)) return undefined
  return `#${parts.map((x) => x.toString(16).toUpperCase().padStart(2, '0')).join('')}`
}

// ------------------------------------------------------------ number formats

const BUILTIN_NUMFMT: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?',
  13: '# ??/??', 14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM',
  20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0',
  48: '##0.0E+0', 49: '@',
}

export const builtinNumFmt = (id: number): string | undefined => BUILTIN_NUMFMT[id]

const isBuiltinDateId = (id: number) => (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)

export function isDateFormat(code: string): boolean {
  let s = ''
  for (let i = 0; i < code.length; i++) {
    const c = code[i]!
    if (c === '"') {
      const e = code.indexOf('"', i + 1)
      i = e < 0 ? code.length : e
    } else if (c === '\\' || c === '_' || c === '*') i++
    else if (c === '[') {
      const e = code.indexOf(']', i + 1)
      const inner = code.slice(i + 1, e < 0 ? code.length : e).toLowerCase()
      if (/^[hms]+$/.test(inner)) s += 'h'
      i = e < 0 ? code.length : e
    } else if (c === ';') break
    else s += c.toLowerCase()
  }
  if (s.includes('general') || /e[+-]/.test(s)) return false
  return /[dmyhsb]/.test(s)
}

// -------------------------------------------------------------------- styles

const truthy = (e: Elem) => !['0', 'false'].includes(e.attr('val') ?? '')

const BORDER_CODES: Record<string, number> = {
  thin: 1, hair: 2, dotted: 3, dashed: 4, dashDot: 5, dashDotDot: 6, double: 7, medium: 8, mediumDashed: 9,
  mediumDashDot: 10, mediumDashDotDot: 11, slantDashDot: 12, thick: 13,
}
const BORDER_NAMES = Object.fromEntries(Object.entries(BORDER_CODES).map(([k, v]) => [v, k])) as Record<number, string>

const H_ALIGN: Record<string, number> = { left: 1, center: 2, centerContinuous: 2, right: 3, justify: 4, distributed: 6 }
const H_ALIGN_OUT: Record<number, string> = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 5: 'justify', 6: 'distributed' }
const V_ALIGN: Record<string, number> = { top: 1, center: 2, bottom: 3 }
const V_ALIGN_OUT: Record<number, string> = { 1: 'top', 2: 'center', 3: 'bottom' }

/** Records of a style section, reading `mc:AlternateContent` wrappers through their fallback. */
const records = (sec: Elem | undefined): Elem[] =>
  (sec?.elems() ?? []).flatMap((e) => (e.local === 'AlternateContent' ? (e.child('Fallback')?.elems() ?? []) : [e]))

export class Styles {
  doc?: Doc
  palette: Palette
  numFmts = new Map<number, string>()
  fonts: Elem[] = []
  fills: Elem[] = []
  borders: Elem[] = []
  xfs: Elem[] = []
  /** Derived Univer style per xf. */
  univer: Style[] = []
  dateXf: boolean[] = []
  lockedXf: boolean[] = []

  constructor(stylesXml?: string, themeXml?: string) {
    this.doc = stylesXml ? parseDoc(stylesXml) : undefined
    const root = this.doc?.root
    this.palette = new Palette(themeXml, root)
    if (root) {
      for (const f of root.child('numFmts')?.childrenNamed('numFmt') ?? []) {
        const id = Number(f.attr('numFmtId'))
        const code = f.attr('formatCode')
        if (Number.isInteger(id) && code !== undefined) this.numFmts.set(id, code)
      }
      this.fonts = records(root.child('fonts'))
      this.fills = records(root.child('fills'))
      this.borders = records(root.child('borders'))
      this.xfs = records(root.child('cellXfs'))
    }
    if (!this.xfs.length) this.xfs = [el('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 })]
    for (const xf of this.xfs) {
      this.univer.push(this.derive(xf))
      const nf = Number(xf.attr('numFmtId') ?? 0)
      const code = this.numFmts.get(nf)
      this.dateXf.push(isBuiltinDateId(nf) || (code !== undefined && isDateFormat(code)))
      this.lockedXf.push(xf.child('protection')?.attr('locked') !== '0')
    }
  }

  numFmtCode(id: number): string | undefined {
    return this.numFmts.get(id) ?? builtinNumFmt(id)
  }

  fontStyle(font: Elem | undefined, out: Style = {}): Style {
    for (const c of font?.elems() ?? []) {
      switch (c.local) {
        case 'name':
        case 'rFont': {
          const v = c.attr('val')
          if (v) out.ff = v
          break
        }
        case 'sz': {
          const v = Number(c.attr('val'))
          if (v > 0) out.fs = v
          break
        }
        case 'i':
          if (truthy(c)) out.it = 1
          break
        case 'b':
          if (truthy(c)) out.bl = 1
          break
        case 'u':
          if (c.attr('val') !== 'none') out.ul = { s: 1 }
          break
        case 'strike':
          if (truthy(c)) out.st = { s: 1 }
          break
        case 'color': {
          const rgb = this.palette.resolve(c)
          if (rgb) out.cl = { rgb }
          break
        }
        case 'vertAlign': {
          const v = c.attr('val')
          if (v === 'subscript') out.va = 2
          else if (v === 'superscript') out.va = 3
          break
        }
      }
    }
    return out
  }

  fillStyle(fill: Elem | undefined, out: Style = {}): Style {
    const p = fill?.child('patternFill')
    if (p?.attr('patternType') === 'solid') {
      const rgb = this.palette.resolve(p.child('fgColor')) ?? this.palette.resolve(p.child('bgColor'))
      if (rgb) out.bg = { rgb }
    }
    return out
  }

  borderStyle(b: Elem | undefined, out: Style = {}): Style {
    const bd: Style = {}
    for (const [tag, alt, key] of [['top', 'top', 't'], ['bottom', 'bottom', 'b'], ['left', 'start', 'l'], ['right', 'end', 'r']] as const) {
      const side = b?.child(tag) ?? b?.child(alt)
      const code = BORDER_CODES[side?.attr('style') ?? ''] ?? 0
      if (side && code) bd[key] = { s: code, cl: { rgb: this.palette.resolve(side.child('color')) ?? '#000000' } }
    }
    if (Object.keys(bd).length) out.bd = bd
    return out
  }

  derive(xf: Elem): Style {
    const out: Style = {}
    const idx = (k: string) => Number(xf.attr(k) ?? 0)
    this.fontStyle(this.fonts[idx('fontId')], out)
    this.fillStyle(this.fills[idx('fillId')], out)
    this.borderStyle(this.borders[idx('borderId')], out)
    const a = xf.child('alignment')
    if (a) {
      const ht = H_ALIGN[a.attr('horizontal') ?? '']
      if (ht) out.ht = ht
      const vt = V_ALIGN[a.attr('vertical') ?? '']
      if (vt) out.vt = vt
      if (['1', 'true'].includes(a.attr('wrapText') ?? '')) out.tb = 3
      const r = Number(a.attr('textRotation') ?? 0)
      if (r === 255) out.tr = { a: 0, v: 1 }
      else if (r) out.tr = { a: r > 90 ? r - 90 : -r } // Excel: 1..90 up, 91..180 down; Univer: negative is up
    }
    const nf = idx('numFmtId')
    if (nf) {
      const code = this.numFmtCode(nf)
      if (code) out.n = { pattern: code }
    }
    return out
  }
}

/**
 * Text colour Univer's cell editor writes into every cell the user types in
 * (its theme default). Nobody picked it, so it must not end up in the file.
 */
export const UNIVER_DEFAULT_TEXT = '#1B1C1F'

/** Keep only modelled keys, drop defaults, normalise colours — so styles compare. */
export function normalizeStyle(v: unknown): Style {
  const out: Style = {}
  if (!v || typeof v !== 'object') return out
  const o = v as IStyleData
  const num = (x: unknown) => (typeof x === 'number' && Number.isFinite(x) ? x : typeof x === 'string' && x.trim() !== '' ? Number(x) : undefined)
  if (typeof o.ff === 'string' && o.ff) out.ff = o.ff
  const fs = num(o.fs)
  if (fs && fs > 0) out.fs = fs
  if (num(o.it)) out.it = 1
  if (num(o.bl)) out.bl = 1
  if (num(o.ul?.s)) out.ul = { s: 1 }
  if (num(o.st?.s)) out.st = { s: 1 }
  const cl = normColor(o.cl)
  if (cl) out.cl = { rgb: cl }
  const va = num(o.va)
  if (va === 2 || va === 3) out.va = va
  const bg = normColor(o.bg)
  if (bg) out.bg = { rgb: bg }
  if (o.bd && typeof o.bd === 'object') {
    const nb: Style = {}
    for (const k of ['t', 'b', 'l', 'r'] as const) {
      const side: { s?: unknown; cl?: unknown } | null | undefined = o.bd[k]
      const s = num(side?.s) ?? 0
      if (side && BORDER_NAMES[s]) nb[k] = { s, cl: { rgb: normColor(side.cl) ?? '#000000' } }
    }
    if (Object.keys(nb).length) out.bd = nb
  }
  const ht = num(o.ht)
  if (ht && H_ALIGN_OUT[ht]) out.ht = ht
  const vt = num(o.vt)
  if (vt && V_ALIGN_OUT[vt]) out.vt = vt
  if (num(o.tb) === 3) out.tb = 3
  if (o.tr) {
    if (num(o.tr.v)) out.tr = { a: 0, v: 1 }
    else if (num(o.tr.a)) out.tr = { a: num(o.tr.a) }
  }
  const p = o.n?.pattern
  if (typeof p === 'string' && p && p !== 'General') out.n = { pattern: p }
  return out
}

/** Canonical JSON (sorted keys) for use as a map key. */
export function canon(v: unknown): string {
  if (Array.isArray(v)) return `[${v.map(canon).join(',')}]`
  if (v && typeof v === 'object') {
    const o = v as Record<string, unknown>
    return `{${Object.keys(o)
      .filter((k) => o[k] !== undefined)
      .sort()
      .map((k) => `${JSON.stringify(k)}:${canon(o[k])}`)
      .join(',')}}`
  }
  return JSON.stringify(v ?? null)
}

export const fmtNum = (n: number): string => String(n)

// -------------------------------------------------------------------- writer

const STYLESHEET_ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']

const FONT_KEYS = ['ff', 'fs', 'it', 'bl', 'ul', 'st', 'cl', 'va']
const FONT_ORDER = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme']
const BORDER_ORDER = ['start', 'left', 'end', 'right', 'top', 'bottom', 'diagonal', 'vertical', 'horizontal']

const rankOf = (order: string[], local: string) => (order.includes(local) ? order.indexOf(local) : order.length)

/** Replace (or remove, when `next` is undefined) a child, keeping schema order. */
function putChild(parent: Elem, local: string, next: Elem | undefined, order: string[]) {
  const i = parent.children.findIndex((c) => c instanceof Elem && c.local === local)
  if (i >= 0) {
    if (next) parent.children[i] = next
    else parent.children.splice(i, 1)
    return
  }
  if (!next) return
  const rank = order.indexOf(local)
  const pos = parent.children.findIndex((c) => c instanceof Elem && order.indexOf(c.local) > rank)
  if (pos < 0) parent.children.push(next)
  else parent.children.splice(pos, 0, next)
}

/** Identity of an xf: everything except the redundant apply* flags. */
const xfKey = (x: Elem) =>
  ['numFmtId', 'fontId', 'fillId', 'borderId', 'xfId', 'quotePrefix', 'pivotButton'].map((k) => x.attr(k) ?? '0').join(',') + x.elems().map((e) => e.toXml()).join('')

/**
 * Appends styles on demand. A new xf starts from the cell's original xf and
 * changes only the properties that differ, so whatever Univer cannot model
 * (gradient fills, diagonal borders, theme colours, indent, protection...)
 * survives an unrelated style edit.
 */
export class StyleWriter {
  private newFonts: Elem[] = []
  private newFills: Elem[] = []
  private newBorders: Elem[] = []
  private newNumFmts: [number, string][] = []
  private newXfs: Elem[] = []
  private cache = new Map<string, number>()
  private namedXfCount: number
  private baseNorm: Style[]
  private baseCanon: string[]
  private xfIndex = new Map<string, number>()
  private fontIndex = new Map<string, number>()
  private fillIndex = new Map<string, number>()
  private borderIndex = new Map<string, number>()

  constructor(readonly base: Styles) {
    this.namedXfCount = records(base.doc?.root.child('cellStyleXfs')).length
    this.baseNorm = base.univer.map(normalizeStyle)
    this.baseCanon = this.baseNorm.map(canon)
    base.xfs.forEach((x, i) => setIfAbsent(this.xfIndex, xfKey(x), i))
    base.fonts.forEach((f, i) => setIfAbsent(this.fontIndex, f.toXml(), i))
    base.fills.forEach((f, i) => setIfAbsent(this.fillIndex, canon(normalizeStyle(base.fillStyle(f))), i))
    base.borders.forEach((b, i) => setIfAbsent(this.borderIndex, b.toXml(), i))
  }

  get changed(): boolean {
    return this.newXfs.length > 0
  }

  isDateXf(xf: number): boolean {
    if (xf < this.base.dateXf.length) return this.base.dateXf[xf]!
    const x = this.newXfs[xf - this.base.xfs.length]
    const nf = Number(x?.attr('numFmtId') ?? 0)
    const code = this.base.numFmts.get(nf) ?? this.newNumFmts.find(([id]) => id === nf)?.[1]
    return isBuiltinDateId(nf) || (code !== undefined && isDateFormat(code))
  }

  isLockedXf(xf: number): boolean {
    if (xf < this.base.lockedXf.length) return this.base.lockedXf[xf]!
    return this.newXfs[xf - this.base.xfs.length]?.child('protection')?.attr('locked') !== '0'
  }

  /** xf index rendering the normalised `style`, derived from the cell's original xf. */
  xfFor(style: Style, baseXf: number): number {
    if (!this.base.xfs[baseXf]) baseXf = 0
    if (normColor(style.cl) === UNIVER_DEFAULT_TEXT) style = { ...style, cl: this.baseNorm[baseXf]!.cl }
    const key = canon(style)
    if (this.baseCanon[baseXf] === key) return baseXf
    const cacheKey = `${baseXf}|${key}`
    const hit = this.cache.get(cacheKey)
    if (hit !== undefined) return hit

    const base = this.base.xfs[baseXf]!
    const was = this.baseNorm[baseXf]!
    // Univer omits font family/size when they are the default: keep the original ones
    const want: Style = { ...style, ff: style.ff ?? was.ff, fs: style.fs ?? was.fs }
    const differs = (k: string) => canon(want[k]) !== canon(was[k])
    const xf = base.clone()
    if (!this.namedXfCount) xf.unset('xfId')
    else if (Number(xf.attr('xfId') ?? 0) >= this.namedXfCount) xf.set('xfId', 0)
    if (FONT_KEYS.some(differs)) xf.set('fontId', this.fontFor(want, base, differs)).set('applyFont', 1)
    if (differs('bg')) xf.set('fillId', this.fillFor(want)).set('applyFill', 1)
    if (differs('bd')) xf.set('borderId', this.borderFor(want, was, base)).set('applyBorder', 1)
    if (differs('n')) xf.set('numFmtId', this.numFmtFor((want.n as { pattern?: string } | undefined)?.pattern)).set('applyNumberFormat', 1)
    if (['ht', 'vt', 'tb', 'tr'].some(differs)) {
      const al = base.child('alignment')?.clone() ?? new Elem(base.q('alignment'))
      const put = (k: string, v: string | number | undefined) => (v === undefined ? al.unset(k) : al.set(k, v))
      if (differs('ht')) put('horizontal', H_ALIGN_OUT[want.ht as number])
      if (differs('vt')) put('vertical', V_ALIGN_OUT[want.vt as number])
      if (differs('tb')) put('wrapText', want.tb === 3 ? 1 : undefined)
      if (differs('tr')) {
        const tr = want.tr as { a?: number; v?: number } | undefined
        const a = Math.max(-90, Math.min(90, Math.round(tr?.a ?? 0)))
        put('textRotation', tr?.v ? 255 : a ? (a < 0 ? -a : 90 + a) : undefined)
      }
      putChild(xf, 'alignment', al.attrs.length ? al : undefined, ['alignment', 'protection', 'extLst'])
      xf.set('applyAlignment', 1)
    }
    const k = xfKey(xf)
    let idx = this.xfIndex.get(k)
    if (idx === undefined) {
      idx = this.base.xfs.length + this.newXfs.length
      this.newXfs.push(xf)
      this.xfIndex.set(k, idx)
    }
    this.cache.set(cacheKey, idx)
    return idx
  }

  private fontFor(want: Style, baseXf: Elem, differs: (k: string) => boolean): number {
    const proto = this.base.fonts[Number(baseXf.attr('fontId') ?? 0)] ?? this.base.fonts[0]
    const f = proto?.clone() ?? new Elem('font')
    const put = (local: string, e: Record<string, string | number> | undefined) => putChild(f, local, e && el(f.q(local), e), FONT_ORDER)
    if (differs('bl')) put('b', want.bl ? {} : undefined)
    if (differs('it')) put('i', want.it ? {} : undefined)
    if (differs('st')) put('strike', want.st ? {} : undefined)
    if (differs('ul')) put('u', want.ul ? {} : undefined)
    if (differs('va')) put('vertAlign', want.va === 2 ? { val: 'subscript' } : want.va === 3 ? { val: 'superscript' } : undefined)
    if (differs('fs') && typeof want.fs === 'number') put('sz', { val: want.fs })
    if (differs('cl')) {
      const cl = normColor(want.cl)
      put('color', cl ? { rgb: `FF${cl.slice(1)}` } : undefined)
    }
    if (differs('ff') && typeof want.ff === 'string') {
      put('name', { val: want.ff })
      // these describe the old typeface
      for (const k of ['family', 'charset', 'scheme']) put(k, undefined)
    }
    // The copied record may carry defects tolerated in the original; do not write them again.
    f.children = f.elems().sort((x, y) => rankOf(FONT_ORDER, x.local) - rankOf(FONT_ORDER, y.local))
    const color = f.child('color')
    const rgb = color?.attr('rgb')
    if (rgb && /^[0-9a-f]{6}$/i.test(rgb)) color!.set('rgb', `FF${rgb}`)
    return this.intern(this.fontIndex, f.toXml(), f, this.newFonts, this.base.fonts.length)
  }

  private fillFor(want: Style): number {
    const bg = normColor(want.bg)
    if (!bg) return 0
    const f = el('fill', {}, [el('patternFill', { patternType: 'solid' }, [el('fgColor', { rgb: `FF${bg.slice(1)}` }), el('bgColor', { indexed: 64 })])])
    return this.intern(this.fillIndex, canon({ bg: { rgb: bg } }), f, this.newFills, Math.max(2, this.base.fills.length))
  }

  private borderFor(want: Style, was: Style, baseXf: Elem): number {
    const b = this.base.borders[Number(baseXf.attr('borderId') ?? 0)]?.clone() ?? new Elem('border')
    type Sides = Record<string, { s: number; cl?: unknown } | undefined>
    const now = (want.bd ?? {}) as Sides
    const old = (was.bd ?? {}) as Sides
    for (const [tag, alt, k] of [['left', 'start', 'l'], ['right', 'end', 'r'], ['top', 'top', 't'], ['bottom', 'bottom', 'b']] as const) {
      if (canon(now[k]) === canon(old[k])) continue
      const local = !b.child(tag) && b.child(alt) ? alt : tag
      const side = new Elem(b.q(local))
      const name = BORDER_NAMES[now[k]?.s ?? 0]
      if (name) {
        side.set('style', name)
        side.add(el(b.q('color'), { rgb: `FF${(normColor(now[k]!.cl) ?? '#000000').slice(1)}` }))
      }
      putChild(b, local, side, BORDER_ORDER)
    }
    return this.intern(this.borderIndex, b.toXml(), b, this.newBorders, Math.max(1, this.base.borders.length))
  }

  private intern(index: Map<string, number>, key: string, e: Elem, list: Elem[], offset: number): number {
    let i = index.get(key)
    if (i === undefined) {
      i = offset + list.length
      list.push(e)
      index.set(key, i)
    }
    return i
  }

  private numFmtFor(pattern: string | undefined): number {
    if (!pattern || pattern === 'General') return 0
    for (const [id, code] of Object.entries(BUILTIN_NUMFMT)) if (code === pattern) return Number(id)
    for (const [id, code] of this.base.numFmts) if (code === pattern) return id
    for (const [id, code] of this.newNumFmts) if (code === pattern) return id
    const ids = [...this.base.numFmts.keys(), ...this.newNumFmts.map(([i]) => i)]
    const id = Math.max(163, ...ids) + 1
    this.newNumFmts.push([id, pattern])
    return id
  }

  /** styles.xml with appended records, or undefined if nothing was added. */
  finish(): Doc | undefined {
    if (!this.changed) return undefined
    const doc: Doc = this.base.doc ? { prolog: this.base.doc.prolog, root: this.base.doc.root.clone() } : { prolog: XML_DECL, root: minimalStylesheet() }
    const root = doc.root
    const fix = (e: Elem) => requalify(e, root.prefix)
    if (this.newNumFmts.length) {
      const sec = ensureSection(root, 'numFmts')
      for (const [id, code] of this.newNumFmts) sec.add(fix(el('numFmt', { numFmtId: id, formatCode: code })))
      recount(sec)
    }
    const groups: [string, Elem[], number][] = [
      ['fonts', this.newFonts, this.base.fonts.length],
      ['fills', this.newFills, this.base.fills.length],
      ['borders', this.newBorders, this.base.borders.length],
      ['cellXfs', this.newXfs, this.base.xfs.length],
    ]
    for (const [name, items, existing] of groups) {
      if (!items.length) continue
      const sec = ensureSection(root, name)
      if (name === 'fills') for (const pt of ['none', 'gray125'].slice(existing)) sec.add(fix(el('fill', {}, [el('patternFill', { patternType: pt })])))
      if (name === 'borders' && existing < 1) sec.add(fix(new Elem('border')))
      if (name === 'cellXfs' && !this.base.doc?.root.child('cellXfs')) sec.children.unshift(fix(this.base.xfs[0]!.clone()))
      for (const it of items) sec.add(fix(it.clone()))
      recount(sec)
    }
    return doc
  }
}

function setIfAbsent<K, V>(m: Map<K, V>, k: K, v: V) {
  if (!m.has(k)) m.set(k, v)
}

function requalify(e: Elem, prefix: string | undefined): Elem {
  if (prefix && !e.name.includes(':')) e.name = `${prefix}:${e.name}`
  for (const c of e.elems()) requalify(c, prefix)
  return e
}

function ensureSection(root: Elem, name: string): Elem {
  const existing = root.child(name)
  if (existing) return existing
  const rank = STYLESHEET_ORDER.indexOf(name)
  const pos = root.children.findIndex((n) => n instanceof Elem && STYLESHEET_ORDER.indexOf(n.local) > rank)
  const sec = new Elem(root.q(name))
  if (pos < 0) root.children.push(sec)
  else root.children.splice(pos, 0, sec)
  return sec
}

function recount(sec: Elem) {
  sec.set('count', records(sec).length)
}

function minimalStylesheet(): Elem {
  const r = el('styleSheet', { xmlns: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main' }, [
    el('fonts', {}, [el('font', {}, [el('sz', { val: 11 }), el('name', { val: 'Calibri' })])]),
    el('fills', {}, [el('fill', {}, [el('patternFill', { patternType: 'none' })]), el('fill', {}, [el('patternFill', { patternType: 'gray125' })])]),
    el('borders', {}, [new Elem('border')]),
    el('cellXfs'),
  ])
  for (const e of r.elems()) recount(e)
  return r
}
