/** XLSX -> Univer IWorkbookData (Univer 1.6 shape), plus comparison helpers. */
import { fail } from './errors'
import { fromFile, shiftFormula } from './formula'
import { DEFAULT_LIMITS, type Limits } from './limits'
import { Package } from './pkg'
import { cellType, cellXf, colSpan, formulaKind, frozen, mergeRanges, scanSheet, showGridlines, type CellRaw, type Scan } from './sheet'
import { parseSi, parseSst, toDoc, fromDoc, type RichString } from './sst'
import { Styles, canon, normalizeStyle } from './styles'
import { CellValueType, type DefinedName, type ICellData, type IColumnData, type IRowData, type IWorkbookData, type IWorksheetData } from './univer-types'
import { loadWorkbook, univerSheetId, type SheetInfo, type Workbook } from './workbook'
import { decodeXstring, getAttr } from './xml'

/** Serial offset between the 1904 and 1900 date systems. */
export const DATE1904_OFFSET = 1462

/** Files up to this many times `maxCells` can still be viewed; beyond it they are rejected. */
const VIEW_FACTOR = 4

export interface Loaded {
  pkg: Package
  wb: Workbook
  styles: Styles
  sst: RichString[]
  /** One entry per `wb.sheets`; undefined for non-worksheets. */
  scans: (Scan | undefined)[]
}

export function load(bytes: Uint8Array, limits: Limits = DEFAULT_LIMITS): Loaded {
  const pkg = new Package(bytes, limits)
  const wb = loadWorkbook(pkg)
  const styles = new Styles(wb.stylesPart ? pkg.text(wb.stylesPart) : undefined, wb.themePart ? pkg.text(wb.themePart) : undefined)
  const sst = parseSst(wb.sstPart ? pkg.text(wb.sstPart) : undefined, styles)
  let cells = 0
  const scans = wb.sheets.map((s) => {
    if (s.kind !== 'worksheet') return undefined
    if (!s.part) return fail('MISSING_PART', `sheet ${JSON.stringify(s.name)} has no part`)
    const sc = scanSheet(pkg.require(s.part), limits.maxCells * VIEW_FACTOR - cells)
    cells += sc.cellCount
    return sc
  })
  assertExpandedSize(scans, sst, limits)
  return { pkg, wb, styles, sst, scans }
}

function assertExpandedSize(scans: (Scan | undefined)[], sst: RichString[], limits: Limits): void {
  let chars = 0
  for (const scan of scans) {
    const masters = new Map<string, number>()
    for (const row of scan?.rows ?? [])
      for (const c of row.cells)
        if (c.f?.text && formulaKind(c.f) === 'shared') {
          const si = getAttr(c.f.attrs, 'si') ?? ''
          masters.set(si, Math.max(masters.get(si) ?? 0, c.f.text.length))
        }
    for (const row of scan?.rows ?? [])
      for (const c of row.cells) {
        if (cellType(c) === 's') chars += sst[Number(c.v)]?.text.length ?? 0
        if (c.f && !c.f.text && formulaKind(c.f) === 'shared') chars += masters.get(getAttr(c.f.attrs, 'si') ?? '') ?? 0
        if (chars > limits.maxExpandedChars) fail('LIMIT_EXCEEDED', 'cell text is too large once shared strings and formulas are expanded')
      }
  }
}

export const cellCount = (l: Loaded): number => l.scans.reduce((a, s) => a + (s?.cellCount ?? 0), 0)

export interface Ctx {
  styles: Styles
  sst: RichString[]
  date1904: boolean
}

export const ctxOf = (l: Loaded): Ctx => ({ styles: l.styles, sst: l.sst, date1904: l.wb.date1904 })

/** File-syntax formula per formula cell, with shared formulas expanded. */
export function expandFormulas(scan: Scan): Map<string, string> {
  const masters = new Map<string, [number, number, string]>()
  for (const row of scan.rows)
    for (const c of row.cells) {
      const si = c.f && formulaKind(c.f) === 'shared' && c.f.text ? getAttr(c.f.attrs, 'si') : undefined
      if (si !== undefined && !masters.has(si)) masters.set(si, [c.row, c.col, c.f!.text])
    }
  const out = new Map<string, string>()
  for (const row of scan.rows)
    for (const c of row.cells) {
      if (!c.f) continue
      let text = c.f.text
      if (formulaKind(c.f) === 'shared' && !text) {
        const m = masters.get(getAttr(c.f.attrs, 'si') ?? '')
        if (!m) continue
        text = shiftFormula(m[2], c.row - m[0], c.col - m[1])
      }
      if (text) out.set(`${c.row}:${c.col}`, text)
    }
  return out
}

function daysFromCivil(y: number, m: number, d: number): number {
  return Math.floor(Date.UTC(y, m - 1, d) / 86400000)
}

/** ISO 8601 (`t="d"`) -> 1900-system serial. */
export function isoToSerial(s: string): number | undefined {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?/.exec(s.trim())
  if (!m) return undefined
  let serial = daysFromCivil(+m[1]!, +m[2]!, +m[3]!) - daysFromCivil(1899, 12, 30)
  if (m[4]) serial += (+m[4] * 3600 + +m[5]! * 60 + +(m[6] ?? 0)) / 86400
  // Excel's fictitious 1900-02-29
  if (serial >= 1 && serial < 61) serial -= 1
  return serial
}

export const styleId = (xf: number): string => `x${xf}`

export function cellJson(c: CellRaw, formula: string | undefined, ctx: Ctx, explicitDefault = false): ICellData | undefined {
  const o: ICellData = {}
  const xf = cellXf(c)
  const v = c.v
  const id = `p${c.row}-${c.col}`
  const setRich = (rs: RichString) => {
    o.v = rs.text
    o.t = CellValueType.STRING
    if (rs.runs) o.p = toDoc(rs, id)
  }
  switch (cellType(c)) {
    case 's': {
      const rs = ctx.sst[Number(v)]
      if (rs) setRich(rs)
      break
    }
    case 'inlineStr':
      if (c.inline) setRich(parseSi(c.inline, ctx.styles))
      break
    case 'str':
    case 'e':
      if (v !== undefined) {
        o.v = decodeXstring(v)
        o.t = CellValueType.STRING
      }
      break
    case 'b':
      if (v !== undefined) {
        o.v = v.trim() === '1' || v.trim().toLowerCase() === 'true' ? 1 : 0
        o.t = CellValueType.BOOLEAN
      }
      break
    case 'd': {
      const n = v !== undefined ? isoToSerial(v) : undefined
      if (n !== undefined) {
        o.v = n
        o.t = CellValueType.NUMBER
      }
      break
    }
    default: {
      const n = v !== undefined && v.trim() !== '' ? Number(v) : NaN
      if (Number.isFinite(n)) {
        o.v = ctx.date1904 && ctx.styles.dateXf[xf] ? n + DATE1904_OFFSET : n
        o.t = CellValueType.NUMBER
      }
    }
  }
  if (formula) o.f = `=${fromFile(formula)}`
  // xf 0 must be explicit where a row/column style would otherwise show through
  if ((xf || explicitDefault) && xf < ctx.styles.xfs.length) o.s = styleId(xf)
  return Object.keys(o).length ? o : undefined
}

export const colPx = (w: number): number => Math.max(0, Math.trunc(w * 7 + 0.4921875))
export const pxToCol = (px: number): number => Math.max(0, Math.trunc((px / 7) * 256) / 256)
export const round2 = (n: number): number => Math.round(n * 100) / 100
export const ptToPx = (pt: number): number => round2((pt * 4) / 3)
export const pxToPt = (px: number): number => round2(px * 0.75)
const truthy = (v: string | undefined) => v === '1' || v === 'true'

export function rowData(scan: Scan, nxf: number): Record<string, IRowData> {
  const out: Record<string, IRowData> = {}
  for (const r of scan.rows) {
    const g = (k: string) => getAttr(r.attrs, k)
    const o: IRowData = {}
    const ht = Number(g('ht'))
    if (g('ht') !== undefined && Number.isFinite(ht)) o.h = ptToPx(ht)
    if (truthy(g('hidden'))) o.hd = 1
    const s = Number(g('s') ?? 0)
    if (truthy(g('customFormat')) && s > 0 && s < nxf) o.s = styleId(s)
    if (Object.keys(o).length) out[r.r] = o
  }
  return out
}

export function columnData(scan: Scan, nxf: number): Record<string, IColumnData> {
  const out: Record<string, IColumnData> = {}
  for (const c of scan.cols) {
    const span = colSpan(c)
    if (!span) continue
    const o: IColumnData = {}
    const w = Number(c.attr('width'))
    if (c.attr('width') !== undefined && Number.isFinite(w)) o.w = colPx(w)
    if (truthy(c.attr('hidden'))) o.hd = 1
    const s = Number(c.attr('style') ?? 0)
    if (s > 0 && s < nxf) o.s = styleId(s)
    if (!Object.keys(o).length) continue
    for (let i = span[0]; i <= span[1]; i++) out[i] = { ...o }
  }
  return out
}

export function sheetJson(info: Pick<SheetInfo, 'name' | 'sheetId' | 'state'>, scan: Scan, ctx: Ctx): IWorksheetData {
  const fmap = expandFormulas(scan)
  const cellData: Record<string, Record<string, ICellData>> = {}
  let maxR = 0
  let maxC = 0
  const nxf = ctx.styles.xfs.length
  const rows = rowData(scan, nxf)
  const columns = columnData(scan, nxf)
  for (const row of scan.rows)
    for (const c of row.cells) {
      const v = cellJson(c, c.f && fmap.get(`${c.row}:${c.col}`), ctx, !!(rows[c.row]?.s || columns[c.col]?.s))
      if (!v) continue
      ;(cellData[c.row] ??= {})[c.col] = v
      maxR = Math.max(maxR, c.row)
      maxC = Math.max(maxC, c.col)
    }
  const mergeData = mergeRanges(scan).map((r) => {
    maxR = Math.max(maxR, r.endRow)
    maxC = Math.max(maxC, r.endColumn)
    return { ...r }
  })
  const [xs, ys] = frozen(scan)
  const view = scan.sheetViews?.child('sheetView')
  const zoom = Number(view?.attr('zoomScale') ?? 100)
  const fmt = scan.sheetFormat
  const drh = Number(fmt?.attr('defaultRowHeight'))
  const dcw = Number(fmt?.attr('defaultColWidth'))
  const bcw = Number(fmt?.attr('baseColWidth'))
  return {
    id: univerSheetId(info as SheetInfo),
    name: info.name,
    tabColor: ctx.styles.palette.resolve(scan.sheetPr?.child('tabColor')) ?? '',
    hidden: info.state === 'veryHidden' ? 2 : info.state === 'hidden' ? 1 : 0,
    freeze: { xSplit: xs, ySplit: ys, startRow: ys > 0 ? ys : -1, startColumn: xs > 0 ? xs : -1 },
    rowCount: Math.max(maxR + 1, 1000),
    columnCount: Math.max(maxC + 1, 26),
    zoomRatio: zoom >= 10 && zoom <= 400 ? zoom / 100 : 1,
    scrollTop: 0,
    scrollLeft: 0,
    defaultColumnWidth: Number.isFinite(dcw) && dcw > 0 ? colPx(dcw) : Number.isFinite(bcw) && bcw > 0 ? bcw * 7 + 5 : 64,
    defaultRowHeight: Number.isFinite(drh) && drh > 0 ? ptToPx(drh) : 20,
    mergeData,
    cellData,
    rowData: rows,
    columnData: columns,
    rowHeader: { width: 46, hidden: 0 },
    columnHeader: { height: 20, hidden: 0 },
    showGridlines: showGridlines(scan) ? 1 : 0,
    rightToLeft: truthy(view?.attr('rightToLeft')) ? 1 : 0,
  }
}

export const stylesJson = (styles: Styles): IWorkbookData['styles'] =>
  Object.fromEntries(styles.univer.map((s, i) => [styleId(i), s as IWorkbookData['styles'][string]]))

export function convert(l: Loaded): { data: IWorkbookData; definedNames: DefinedName[] } {
  const ctx = ctxOf(l)
  const sheets: IWorkbookData['sheets'] = {}
  const sheetOrder: string[] = []
  l.wb.sheets.forEach((info, i) => {
    const scan = l.scans[i]
    if (!scan) return
    const id = univerSheetId(info)
    sheetOrder.push(id)
    sheets[id] = sheetJson(info, scan, ctx)
  })
  return {
    data: { id: 'workbook', name: '', appVersion: '1.6.0', locale: 'enUS' as IWorkbookData['locale'], styles: stylesJson(l.styles), sheetOrder, sheets, resources: [] },
    definedNames: l.wb.definedNames,
  }
}

// ------------------------------------------------------------ normalisation

export type NVal = { k: 'none' } | { k: 'num'; v: number } | { k: 'str'; v: string } | { k: 'bool'; v: boolean }

export interface NCell {
  val: NVal
  formula?: string
  rich?: string
}

type StyleMap = Record<string, unknown>

/** Resolve `s` (style id or inline object) to a normalised style. */
export function resolveStyle(s: unknown, styles: StyleMap): Record<string, unknown> | undefined {
  if (typeof s === 'string') return s in styles ? normalizeStyle(styles[s]) : undefined
  if (s && typeof s === 'object') return normalizeStyle(s)
  return undefined
}

export function normValue(c: ICellData): NVal {
  const v = c.v
  const t = c.t
  if (v === undefined || v === null) return { k: 'none' }
  if (t === CellValueType.BOOLEAN) return { k: 'bool', v: v === true || v === 1 || v === '1' || String(v).toLowerCase() === 'true' }
  if (t === CellValueType.NUMBER && typeof v === 'string') {
    const n = Number(v)
    return v.trim() !== '' && Number.isFinite(n) ? { k: 'num', v: n } : { k: 'str', v }
  }
  if ((t === CellValueType.STRING || t === CellValueType.FORCE_STRING) && typeof v === 'number') return { k: 'str', v: String(v) }
  if (typeof v === 'number') return Number.isFinite(v) ? { k: 'num', v } : { k: 'none' }
  if (typeof v === 'boolean') return { k: 'bool', v }
  return { k: 'str', v: String(v) }
}

export function normFormula(c: ICellData): string | undefined {
  if (typeof c.f !== 'string') return undefined
  const f = c.f.trim().replace(/^=/, '').trim()
  return f || undefined
}

export function normCell(c: ICellData): NCell {
  let val = normValue(c)
  let rich: string | undefined
  if (c.p && typeof c.p === 'object') {
    const rs = fromDoc(c.p)
    if (rs) {
      val = { k: 'str', v: rs.text }
      if (rs.runs) rich = canon(rs.runs.map((r) => [r.text, canon(r.style)]))
    }
  }
  const formula = normFormula(c)
  return { val, formula, rich }
}

export const sameContent = (a: NCell, b: NCell): boolean =>
  a.formula === b.formula && a.rich === b.rich && a.val.k === b.val.k && (a.val as { v?: unknown }).v === (b.val as { v?: unknown }).v

type CellData = Record<number | string, Record<number | string, ICellData>>

/** cellData with Univer `si` (shared formula id) references resolved to `f`. */
export function resolveSharedIds(cellData: CellData): CellData {
  const origins = new Map<string, [number, number, string]>()
  let pending = false
  for (const r in cellData)
    for (const c in cellData[r]) {
      const cell = cellData[r]![c]
      if (typeof cell?.si !== 'string' || !cell.si) continue
      if (cell.f) {
        if (!origins.has(cell.si)) origins.set(cell.si, [Number(r), Number(c), cell.f])
      } else pending = true
    }
  if (!pending) return cellData
  const out: CellData = {}
  for (const r in cellData) {
    const row: Record<string, ICellData> = (out[r] = {})
    for (const c in cellData[r]) {
      const cell = cellData[r]![c]!
      const o = cell && !cell.f && typeof cell.si === 'string' ? origins.get(cell.si) : undefined
      row[c] = o ? { ...cell, f: `=${shiftFormula(o[2].replace(/^=/, ''), Number(r) - o[0], Number(c) - o[1])}` } : cell
    }
  }
  return out
}
