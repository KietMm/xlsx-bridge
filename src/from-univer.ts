/**
 * fromUniver(): patch-in-place save.
 *
 * Only parts the bridge "owns" are rewritten (sheet XML of changed sheets,
 * styles.xml when new styles are needed, workbook.xml when sheets/calc change,
 * metadata.xml for new dynamic arrays, docProps/app.xml for sheet names).
 * Everything else is copied byte-for-byte. Inside a changed sheet, only
 * sheetData / dimension / cols / mergeCells / sheetViews / sheetPr are
 * regenerated; every other element keeps its bytes and CT_Worksheet order.
 * Unchanged cells keep their original markup.
 */
import { fail, toBridgeError } from './errors'
import { a1, fromFile, isDynamic, isErrorLiteral, rangeToA1, toFile } from './formula'
import { inspectLoaded } from './inspect'
import { DEFAULT_LIMITS, type Limits } from './limits'
import { CT, Edits, NS, REL, relKind, addRel, ctAddOverride, ctRemoveOverride, nextRelId, relativeTarget, relsDoc, relsPathFor, removeRel, resolveTarget } from './pkg'
import { WORKSHEET_ORDER, cellType, cellXf, colSpan, formulaKind, frozen, isProtected, scanSheet, showGridlines, type CellRaw, type RowRaw, type Scan } from './sheet'
import { fromDoc, runsXml, tElem } from './sst'
import { StyleWriter, canon, normColor, normalizeStyle } from './styles'
import {
  DATE1904_OFFSET,
  ctxOf,
  expandFormulas,
  load,
  normCell,
  pxToCol,
  pxToPt,
  resolveStyle,
  round2,
  resolveSharedIds,
  sameContent,
  sheetJson,
  stylesJson,
  type Ctx,
  type Loaded,
  type NCell,
} from './to-univer'
import type { ICellData, IColumnData, IRowData, IWorkbookData, IWorksheetData } from './univer-types'
import { univerSheetId, type SheetInfo } from './workbook'
import { Elem, XML_DECL, XmlScanner, docToBytes, el, escapeAttr, escapeText, getAttr, parseDoc, setAttr, type Attrs, type Doc } from './xml'

type StyleMap = Record<string, unknown>
type Rep = { kind: 'keep' } | { kind: 'replace'; xml: string } | { kind: 'remove' }

const attrsXml = (attrs: Attrs) => attrs.map(([k, v]) => ` ${k}="${escapeAttr(v)}"`).join('')
const fmtNumber = (n: number) => String(n)

// ------------------------------------------------------- dynamic-array meta

const DYNAMIC_ARRAY_METADATA = `${XML_DECL}<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`

class DynMeta {
  private value?: number
  readonly create: boolean
  used = false

  constructor(l: Loaded) {
    const part = l.wb.metadataPart
    const text = part ? l.pkg.text(part) : undefined
    if (!text) {
      this.create = true
      this.value = 1
      return
    }
    this.create = false
    try {
      const root = parseDoc(text).root
      const types = root.child('metadataTypes')?.childrenNamed('metadataType') ?? []
      const t = types.findIndex((m) => m.attr('name') === 'XLDAPR') + 1
      const fm = root.childrenNamed('futureMetadata').find((f) => f.attr('name') === 'XLDAPR')
      const isDyn = (e: Elem): boolean => (e.local === 'dynamicArrayProperties' && e.attr('fDynamic') === '1') || e.elems().some(isDyn)
      const v = fm ? fm.childrenNamed('bk').findIndex(isDyn) : -1
      const bks = root.child('cellMetadata')?.childrenNamed('bk') ?? []
      const i = bks.findIndex((bk) => bk.childrenNamed('rc').some((rc) => Number(rc.attr('t')) === t && Number(rc.attr('v')) === v))
      if (t > 0 && v >= 0 && i >= 0) this.value = i + 1
    } catch {
      /* unknown metadata layout: fall back to CSE arrays */
    }
  }

  /** `cm` value for a new dynamic-array cell, or undefined (write a CSE array). */
  cm(): number | undefined {
    if (this.value !== undefined) this.used = true
    return this.value
  }
}

// --------------------------------------------------------------- sheet patch

interface SheetPatch {
  scan: Scan
  snap: Partial<IWorksheetData>
  derived: IWorksheetData
  snapStyles: StyleMap
  derivedStyles: StyleMap
  defaultStyle: Record<string, unknown>
  protected: boolean
  sw: StyleWriter
  dyn: DynMeta
  ctx: Ctx
  stats: { formulas: boolean }
  sheetName: string
}

const normRow = (d: IRowData | undefined, styles: StyleMap) =>
  canon({ h: typeof d?.h === 'number' ? round2(d.h) : undefined, hd: d?.hd ? 1 : undefined, s: d?.s ? canon(resolveStyle(d.s, styles)) : undefined })

const normCol = (d: IColumnData | undefined, styles: StyleMap) =>
  canon({ w: typeof d?.w === 'number' ? Math.round(d.w) : undefined, hd: d?.hd ? 1 : undefined, s: d?.s ? canon(resolveStyle(d.s, styles)) : undefined })

/** Style lookups for one snapshot, cached per style id. */
class StyleResolver {
  private byId = new Map<string, { style: Record<string, unknown>; key: string; xf?: number }>()
  private readonly fallback: { style: Record<string, unknown>; key: string }
  constructor(
    private styles: StyleMap,
    defaultStyle: Record<string, unknown>,
    /** Styles generated by toUniver(): an id still holding its original style maps straight to its xf. */
    private derived?: StyleResolver,
  ) {
    this.fallback = { style: defaultStyle, key: canon(defaultStyle) }
  }
  get(s: unknown): { style: Record<string, unknown>; key: string; xf?: number } {
    if (typeof s === 'string') {
      let hit = this.byId.get(s)
      if (!hit) {
        const style = resolveStyle(s, this.styles)
        if (!style) return this.fallback
        hit = { style, key: canon(style) }
        const m = /^x(\d+)$/.exec(s)
        if (m && this.derived && s in this.derived.styles && this.derived.get(s).key === hit.key) hit.xf = Number(m[1])
        this.byId.set(s, hit)
      }
      return hit
    }
    const style = resolveStyle(s, this.styles)
    return style ? { style, key: canon(style) } : this.fallback
  }
}

function freezeOf(f: IWorksheetData['freeze'] | undefined): [number, number] {
  if (!f) return [0, 0]
  const xs = f.xSplit > 0 ? f.xSplit : f.startColumn > 0 ? f.startColumn : 0
  const ys = f.ySplit > 0 ? f.ySplit : f.startRow > 0 ? f.startRow : 0
  return [Math.trunc(xs), Math.trunc(ys)]
}

function patchSheet(p: SheetPatch): string | undefined {
  const { scan, snap, derived, sw } = p
  const src = scan.src
  const P = scan.rootName.includes(':') ? scan.rootName.slice(0, scan.rootName.indexOf(':') + 1) : ''
  const derivedSt = new StyleResolver(p.derivedStyles, p.defaultStyle)
  const snapSt = new StyleResolver(p.snapStyles, p.defaultStyle, derivedSt)
  const snapCells = resolveSharedIds((snap.cellData ?? {}) as Record<string, Record<string, ICellData>>)
  const derivedCells = derived.cellData as Record<string, Record<string, ICellData>>
  const snapRowData = snap.rowData ?? {}
  const snapColData = snap.columnData ?? {}

  const origRows = new Map<number, RowRaw>()
  const irregular = new Set<number>() // rows that cannot be copied as a whole
  for (const row of scan.rows) {
    const first = origRows.get(row.r)
    if (first) {
      origRows.set(row.r, { ...first, cells: [...first.cells, ...row.cells] })
      irregular.add(row.r)
    } else origRows.set(row.r, row)
    if (getAttr(row.attrs, 'r') === undefined) irregular.add(row.r)
  }

  const assertEditable = (r: number, c: number, oc: CellRaw | undefined) => {
    if (p.protected && sw.isLockedXf(oc ? cellXf(oc) : 0)) fail('PROTECTED_CELL', `${p.sheetName}!${a1(r, c)} is locked by sheet protection`)
  }
  const sameStyle = (sc: ICellData, dc: ICellData) => snapSt.get(sc.s).key === derivedSt.get(dc.s).key
  const sameValue = (sc: ICellData, dc: ICellData) => {
    if (!sc.p && !dc.p && (sc.v ?? undefined) === dc.v && (sc.t ?? undefined) === dc.t && (sc.f || undefined) === dc.f) return true
    return sameContent(normCell(sc), normCell(dc))
  }

  /** xf for a cell's `s`; an unstyled cell takes its row's, then its column's style. */
  const xfOf = (s: unknown, r: number, c: number, oc: CellRaw | undefined): number => {
    const own = s || oc ? s : (snapRowData[r]?.s ?? snapColData[c]?.s)
    const st = snapSt.get(own)
    const base = oc ? cellXf(oc) : (st.xf ?? 0)
    if (st.xf !== undefined && (!oc || !p.protected || sw.isLockedXf(st.xf) === sw.isLockedXf(base))) return st.xf
    return sw.xfFor(st.style, base)
  }

  // Shared formulas stay shared unless their master cell is rewritten or deleted.
  const fmap = expandFormulas(scan)
  const splitShared = new Set<string>()
  for (const row of scan.rows)
    for (const c of row.cells) {
      if (!c.f?.text || formulaKind(c.f) !== 'shared') continue
      const sc = snapCells[c.row]?.[c.col]
      const dc = derivedCells[c.row]?.[c.col]
      if (!sc || !dc || !sameValue(sc, dc)) splitShared.add(getAttr(c.f.attrs, 'si') ?? '')
    }

  // ---- sheetData
  const rowIdx = new Set<number>(origRows.keys())
  for (const o of [snapCells, snapRowData]) for (const k in o) if (isIndex(k)) rowIdx.add(Number(k))
  const out: string[] = []
  const dim = { r0: Infinity, c0: Infinity, r1: -1, c1: -1 }
  const extend = (r: number, c: number) => {
    if (r < dim.r0) dim.r0 = r
    if (r > dim.r1) dim.r1 = r
    if (c < dim.c0) dim.c0 = c
    if (c > dim.c1) dim.c1 = c
  }
  let dataChanged = false
  for (const r of [...rowIdx].sort((a, b) => a - b)) {
    const orow = origRows.get(r)
    const sRow = snapCells[r] ?? {}
    const dRow = derivedCells[r] ?? {}
    const byCol = new Map<number, CellRaw>()
    const cols: number[] = []
    let ordered = true
    for (const c of orow?.cells ?? []) {
      if (cols.length && c.col <= cols[cols.length - 1]!) ordered = false
      byCol.set(c.col, c)
      cols.push(c.col)
    }
    for (const k in sRow)
      if (isIndex(k) && !byCol.has(Number(k)) && sRow[k] && typeof sRow[k] === 'object') {
        if (cols.length && Number(k) < cols[cols.length - 1]!) ordered = false
        cols.push(Number(k))
      }
    const sortedCols = ordered ? cols : [...new Set(cols)].sort((a, b) => a - b)

    let rowChanged = false
    const cells: string[] = []
    for (const c of sortedCols) {
      const oc = byCol.get(c)
      const sc = sRow[c]
      const dc = dRow[c]
      if (!sc) {
        if (dc) {
          assertEditable(r, c, oc)
          rowChanged = true // deleted
          if (dc.f) p.stats.formulas = true
        } else if (oc) cells.push(copyCell(src, P, oc)) // nothing Univer could show: keep
        continue
      }
      const styleSame = dc ? sameStyle(sc, dc) : snapSt.get(sc.s).key === snapSt.get(undefined).key
      const valueSame = dc ? sameValue(sc, dc) : isEmptyContent(normCell(sc))
      const split = !!oc?.f && formulaKind(oc.f) === 'shared' && splitShared.has(getAttr(oc.f.attrs, 'si') ?? '')
      if (styleSame && valueSame && !split) {
        if (oc) {
          cells.push(copyCell(src, P, oc))
          extend(r, c)
        }
        continue
      }
      rowChanged = true
      if (!styleSame || !valueSame) assertEditable(r, c, oc)
      const xf = styleSame && oc ? cellXf(oc) : xfOf(sc.s, r, c, oc)
      extend(r, c)
      const keepsSerial = !p.ctx.date1904 || !oc || sw.isDateXf(xf) === sw.isDateXf(cellXf(oc))
      if (valueSame && oc && !split && keepsSerial) {
        cells.push(copyCell(src, P, oc, xf)) // style only: content (rich text, images, cached value) untouched
        continue
      }
      const n = normCell(sc)
      if (!valueSame && (n.formula || dc?.f)) p.stats.formulas = true
      cells.push(genCell(p, P, r, c, sc, n, xf, oc, oc && fmap.get(`${r}:${c}`)))
    }

    const attrs: Attrs = (orow?.attrs ?? []).filter(([k]) => k !== 'r' && k !== 'spans').map(([k, v]) => [k, v])
    if (normRow(snapRowData[r], p.snapStyles) !== normRow(derived.rowData[r], p.derivedStyles)) {
      rowChanged = true
      const d = snapRowData[r]
      for (const k of ['ht', 'customHeight', 'hidden', 's', 'customFormat']) {
        const i = attrs.findIndex(([a]) => a === k)
        if (i >= 0) attrs.splice(i, 1)
      }
      if (typeof d?.h === 'number' && d.h >= 0) attrs.push(['ht', fmtNumber(pxToPt(d.h))], ['customHeight', '1'])
      if (d?.hd) attrs.push(['hidden', '1'])
      if (d?.s) {
        const st = snapSt.get(d.s)
        const xf = st.xf ?? sw.xfFor(st.style, Number(getAttr(orow?.attrs ?? [], 's') ?? 0))
        if (xf) attrs.push(['s', String(xf)], ['customFormat', '1'])
      }
    }
    if (rowChanged) dataChanged = true
    if (!rowChanged && orow && !irregular.has(r) && ordered) {
      out.push(src.slice(orow.start, orow.end))
      continue
    }
    if (!attrs.length && !cells.length) continue
    const open = `<${P}row r="${r + 1}"${attrsXml(attrs)}`
    out.push(cells.length ? `${open}>${cells.join('')}</${P}row>` : `${open}/>`)
  }
  let changed = dataChanged

  const reps = new Map<string, Rep>()

  // ---- cols
  if (colsKey(snap.columnData, p.snapStyles) !== colsKey(derived.columnData, p.derivedStyles)) {
    changed = true
    const xml = genCols(p, P)
    reps.set('cols', xml ? { kind: 'replace', xml } : { kind: 'remove' })
  }

  // ---- merges
  const mergeKey = (m: IWorksheetData['mergeData'] | undefined) =>
    (m ?? [])
      .map((x) => rangeToA1(x))
      .sort()
      .join(',')
  if (mergeKey(snap.mergeData) !== mergeKey(derived.mergeData)) {
    changed = true
    const refs = (snap.mergeData ?? []).filter((m) => m.endRow >= m.startRow && m.endColumn >= m.startColumn && (m.endRow > m.startRow || m.endColumn > m.startColumn))
    reps.set(
      'mergeCells',
      refs.length ? { kind: 'replace', xml: `<${P}mergeCells count="${refs.length}">${refs.map((m) => `<${P}mergeCell ref="${rangeToA1(m)}"/>`).join('')}</${P}mergeCells>` } : { kind: 'remove' },
    )
  }

  // ---- sheetViews (freeze, gridlines)
  const [fx, fy] = freezeOf(snap.freeze)
  const [ox, oy] = frozen(scan)
  const grid = snap.showGridlines === undefined ? showGridlines(scan) : !!snap.showGridlines
  if (fx !== ox || fy !== oy || grid !== showGridlines(scan)) {
    changed = true
    reps.set('sheetViews', { kind: 'replace', xml: genSheetViews(scan, P, fx, fy, grid) })
  }

  // ---- sheetPr (tab colour)
  const tab = normColor(snap.tabColor ?? '') ?? ''
  if (tab !== (normColor(derived.tabColor) ?? '')) {
    changed = true
    const pr = scan.sheetPr?.clone() ?? new Elem(`${P}sheetPr`)
    pr.removeChildren('tabColor')
    if (tab) pr.children.unshift(el(`${P}tabColor`, { rgb: `FF${tab.slice(1)}` }))
    reps.set('sheetPr', pr.children.length || pr.attrs.length ? { kind: 'replace', xml: pr.toXml() } : { kind: 'remove' })
  }

  if (!changed) return undefined
  if (dataChanged) {
    reps.set('sheetData', { kind: 'replace', xml: out.length ? `<${P}sheetData>${out.join('')}</${P}sheetData>` : `<${P}sheetData/>` })
    const ref = dim.r1 < 0 ? 'A1' : rangeToA1({ startRow: dim.r0, startColumn: dim.c0, endRow: dim.r1, endColumn: dim.c1 })
    reps.set('dimension', { kind: 'replace', xml: `<${P}dimension ref="${ref}"/>` })
  }
  return assemble(scan, reps)
}

const isIndex = (k: string) => /^\d+$/.test(k)
const isEmptyContent = (n: NCell) => n.val.k === 'none' && !n.formula && !n.rich

/** Original cell markup, optionally with another style index. */
function copyCell(src: string, P: string, oc: CellRaw, xf?: number): string {
  if (xf === undefined && !oc.noRef) return src.slice(oc.start, oc.end)
  const attrs = oc.attrs.map(([k, v]) => [k, v] as [string, string])
  if (oc.noRef) setAttr(attrs, 'r', a1(oc.row, oc.col))
  if (xf !== undefined) setAttr(attrs, 's', String(xf))
  return oc.open === oc.end ? `<${P}c${attrsXml(attrs)}/>` : `<${P}c${attrsXml(attrs)}>${src.slice(oc.open, oc.end)}`
}

function genCell(p: SheetPatch, P: string, r: number, c: number, sc: ICellData, n: NCell, xf: number, oc: CellRaw | undefined, origFormula: string | undefined): string {
  const attrs: Attrs = [['r', a1(r, c)]]
  if (xf) attrs.push(['s', String(xf)])
  const ph = oc ? getAttr(oc.attrs, 'ph') : undefined
  let inner = ''
  const f = n.formula
  if (f) {
    const fAttrs: Attrs = []
    const of = oc?.f
    const sameAsOrig = origFormula !== undefined && fromFile(origFormula) === f
    if (of && formulaKind(of) === 'array' && sameAsOrig) {
      for (const [k, v] of of.attrs) fAttrs.push([k, v])
      const cm = getAttr(oc!.attrs, 'cm')
      if (cm) attrs.push(['cm', cm])
    } else if (of && formulaKind(of) === 'array' && getAttr(oc!.attrs, 'cm') === undefined) {
      fAttrs.push(['t', 'array'], ['ref', getAttr(of.attrs, 'ref') ?? a1(r, c)])
    } else if (isDynamic(f)) {
      fAttrs.push(['t', 'array'], ['ref', (of && getAttr(of.attrs, 't') === 'array' && getAttr(of.attrs, 'ref')) || a1(r, c)])
      const cm = p.dyn.cm()
      if (cm !== undefined) attrs.push(['cm', String(cm)])
    }
    inner += `<${P}f${attrsXml(fAttrs)}>${escapeText(toFile(f))}</${P}f>`
  }
  const v = n.val
  if (!f && sc.p && n.rich !== undefined) {
    const runs = fromDocRuns(sc)
    attrs.push(['t', 'inlineStr'])
    inner += `<${P}is>${runsXml(runs, P)}</${P}is>`
  } else if (v.k === 'num') {
    const num = p.ctx.date1904 && p.sw.isDateXf(xf) ? v.v - DATE1904_OFFSET : v.v
    inner += `<${P}v>${fmtNumber(num)}</${P}v>`
  } else if (v.k === 'bool') {
    attrs.push(['t', 'b'])
    inner += `<${P}v>${v.v ? 1 : 0}</${P}v>`
  } else if (v.k === 'str') {
    const isErr = isErrorLiteral(v.v) && (!!f || (oc !== undefined && cellType(oc) === 'e'))
    if (isErr) {
      attrs.push(['t', 'e'])
      inner += `<${P}v>${escapeText(v.v)}</${P}v>`
    } else if (f) {
      attrs.push(['t', 'str'])
      inner += `<${P}v>${escapeText(v.v)}</${P}v>`
    } else {
      attrs.push(['t', 'inlineStr'])
      inner += `<${P}is>${tElem(v.v, P)}</${P}is>`
    }
  }
  if (ph) attrs.push(['ph', ph])
  return inner ? `<${P}c${attrsXml(attrs)}>${inner}</${P}c>` : `<${P}c${attrsXml(attrs)}/>`
}

function fromDocRuns(sc: ICellData) {
  return fromDoc(sc.p)?.runs ?? [{ text: String(sc.v ?? ''), style: {} }]
}

function colsKey(cd: Record<string, IColumnData> | undefined, styles: StyleMap): string {
  return Object.entries(cd ?? {})
    .filter(([k]) => Number.isInteger(Number(k)))
    .map(([k, v]) => [Number(k), normCol(v, styles)] as const)
    .filter(([, v]) => v !== '{}')
    .sort((a, b) => a[0] - b[0])
    .map(([k, v]) => `${k}=${v}`)
    .join(';')
}

function genCols(p: SheetPatch, P: string): string {
  const origAt = new Map<number, Elem>()
  for (const c of p.scan.cols) {
    const span = colSpan(c)
    if (span) for (let i = span[0]; i <= span[1]; i++) origAt.set(i, c)
  }
  const snapCols = p.snap.columnData ?? {}
  const idx = new Set<number>(origAt.keys())
  for (const k of Object.keys(snapCols)) if (Number.isInteger(Number(k)) && Number(k) >= 0 && Number(k) < 16384) idx.add(Number(k))
  const specs: [number, string][] = []
  for (const i of [...idx].sort((a, b) => a - b)) {
    const s = snapCols[i]
    const o = origAt.get(i)
    let attrs: Attrs
    if (o && normCol(s, p.snapStyles) === normCol(p.derived.columnData[i], p.derivedStyles)) {
      attrs = o.attrs.filter(([k]) => k !== 'min' && k !== 'max')
    } else {
      attrs = (o?.attrs ?? []).filter(([k]) => !['min', 'max', 'width', 'customWidth', 'hidden', 'style'].includes(k))
      if (typeof s?.w === 'number' && s.w >= 0) attrs.unshift(['width', fmtNumber(pxToCol(s.w))], ['customWidth', '1'])
      else if (o?.attr('width')) attrs.unshift(['width', o.attr('width')!])
      if (s?.hd) attrs.push(['hidden', '1'])
      const rs = s?.s ? resolveStyle(s.s, p.snapStyles) : undefined
      if (rs) {
        const xf = p.sw.xfFor(rs, Number(o?.attr('style') ?? 0))
        if (xf) attrs.push(['style', String(xf)])
      }
    }
    // Excel requires width on <col>; fall back to the sheet default
    if (attrs.length && !attrs.some(([k]) => k === 'width')) attrs.unshift(['width', fmtNumber(pxToCol(p.derived.defaultColumnWidth))])
    if (attrs.length) specs.push([i, attrsXml(attrs)])
  }
  let out = ''
  for (let j = 0; j < specs.length; ) {
    let k = j
    while (k + 1 < specs.length && specs[k + 1]![0] === specs[k]![0] + 1 && specs[k + 1]![1] === specs[j]![1]) k++
    out += `<${P}col min="${specs[j]![0] + 1}" max="${specs[k]![0] + 1}"${specs[j]![1]}/>`
    j = k + 1
  }
  return out ? `<${P}cols>${out}</${P}cols>` : ''
}

function genSheetViews(scan: Scan, P: string, xs: number, ys: number, grid: boolean): string {
  const views = scan.sheetViews?.clone() ?? el(`${P}sheetViews`, {}, [el(`${P}sheetView`, { workbookViewId: 0 })])
  let view = views.child('sheetView')
  if (!view) views.add((view = el(`${P}sheetView`, { workbookViewId: 0 })))
  if (grid) view.unset('showGridLines')
  else view.set('showGridLines', 0)
  const [ox, oy] = frozen(scan)
  if (xs !== ox || ys !== oy) {
    view.removeChildren('pane')
    view.removeChildren('selection')
    if (xs || ys) {
      const active = xs && ys ? 'bottomRight' : ys ? 'bottomLeft' : 'topRight'
      view.children.unshift(
        el(`${P}pane`, { xSplit: xs || undefined, ySplit: ys || undefined, topLeftCell: a1(ys, xs), activePane: active, state: 'frozen' }),
        el(`${P}selection`, { pane: active }),
      )
    }
  }
  return views.toXml()
}

/** Rebuild the sheet keeping untouched children verbatim and in schema order. */
function assemble(scan: Scan, reps: Map<string, Rep>): string {
  const src = scan.src
  const rank = (local: string) => WORKSHEET_ORDER.indexOf(local)
  const [os, oe] = scan.rootOpen
  let out: string
  let closeStart: number
  let tail: string
  if (scan.rootClose) {
    out = src.slice(0, oe)
    closeStart = scan.rootClose[0]
    tail = src.slice(scan.rootClose[0])
  } else {
    out = src.slice(0, os) + src.slice(os, oe).replace(/\s*\/>$/, '>')
    closeStart = oe
    tail = `</${scan.rootName}>` + src.slice(oe)
  }
  const present = new Set(scan.children.map((c) => c.local))
  const pending = [...reps.entries()]
    .filter(([k, r]) => r.kind === 'replace' && !present.has(k))
    .map(([k, r]) => [rank(k), (r as { xml: string }).xml] as const)
    .sort((a, b) => a[0] - b[0])
  const done = new Set<string>()
  let cursor = oe
  let lastRank = -1
  for (const ch of scan.children) {
    const r = rank(ch.local)
    const effective = r >= 0 ? r : lastRank
    if (r >= 0) lastRank = r
    while (pending.length && pending[0]![0] < effective) out += pending.shift()![1]
    out += src.slice(cursor, ch.start)
    const rep = done.has(ch.local) ? undefined : reps.get(ch.local)
    if (!rep || rep.kind === 'keep') out += src.slice(ch.start, ch.end)
    else {
      done.add(ch.local)
      if (rep.kind === 'replace') out += rep.xml
    }
    cursor = ch.end
  }
  for (const [, xml] of pending) out += xml
  return out + src.slice(cursor, closeStart) + tail
}

// ------------------------------------------------------------ other parts

/** Set an attribute on the root element of a part, keeping all other bytes. */
export function patchRootAttr(src: string, key: string, value: string): string {
  const sc = new XmlScanner(src)
  for (let ev = sc.next(); ev; ev = sc.next()) {
    if (ev.kind !== 'start') continue
    const attrs = ev.attrs.map(([k, v]) => [k, v] as [string, string])
    if (getAttr(attrs, key) === value) return src
    setAttr(attrs, key, value)
    const tag = `<${ev.name}${attrsXml(attrs)}${ev.selfClosing ? '/>' : '>'}`
    return src.slice(0, ev.start) + tag + src.slice(ev.end)
  }
  return src
}

function updateAppXml(src: string, names: string[]): string | undefined {
  const doc = parseDoc(src)
  const hp = doc.root.child('HeadingPairs')?.child('vector')
  const tp = doc.root.child('TitlesOfParts')?.child('vector')
  if (!hp || !tp) return undefined
  const variants = hp.childrenNamed('variant')
  let offset = 0
  for (let i = 0; i + 1 < variants.length; i += 2) {
    const label = variants[i]!.elems()[0]?.text() ?? ''
    const countEl = variants[i + 1]!.elems()[0]
    const count = Number(countEl?.text() ?? 0)
    if (/^(worksheets|tabellenbl|feuilles|hojas|fogli|planilhas|листы|ワークシート|工作表)/i.test(label) && countEl) {
      const items = tp.elems()
      if (offset + count > items.length) return undefined
      const proto = items[offset] ?? new Elem(tp.q('lpstr'))
      const fresh = names.map((n) => new Elem(proto.name, [], [n]))
      const all = [...items.slice(0, offset), ...fresh, ...items.slice(offset + count)]
      tp.children = all
      tp.set('size', all.length)
      countEl.children = [String(names.length)]
      return doc.prolog + doc.root.toXml()
    }
    offset += count
  }
  return undefined
}

// ---------------------------------------------------------------------- API

export interface FromUniverOptions {
  limits?: Limits
}

const NEW_SHEET_XML = `${XML_DECL}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`

export function fromUniver(original: Uint8Array, snap: IWorkbookData, opts: FromUniverOptions = {}): Uint8Array {
  try {
    return save(original, snap, opts.limits ?? DEFAULT_LIMITS)
  } catch (e) {
    throw toBridgeError(e)
  }
}

function save(original: Uint8Array, snap: IWorkbookData, limits: Limits): Uint8Array {
  if (!snap || typeof snap !== 'object' || !snap.sheets || typeof snap.sheets !== 'object') fail('INVALID_SNAPSHOT', 'snapshot has no sheets')
  const l = load(original, limits)
  const report = inspectLoaded(l, limits)
  if (report.blocked) fail('BLOCKED', report.reason ?? 'file is view-only')
  const ctx = ctxOf(l)
  const pkg = l.pkg
  const wb = l.wb
  const edits = new Edits(pkg)
  const sw = new StyleWriter(l.styles)
  const dyn = new DynMeta(l)
  const stats = { formulas: false }
  const snapStyles = (snap.styles ?? {}) as StyleMap
  const derivedStyles = stylesJson(l.styles) as StyleMap
  const defaultStyle = normalizeStyle(l.styles.univer[0])

  const order = (Array.isArray(snap.sheetOrder) ? snap.sheetOrder : Object.keys(snap.sheets)).filter((id) => snap.sheets[id])
  const worksheets = wb.sheets.map((s, i) => ({ info: s, scan: l.scans[i] })).filter((x): x is { info: SheetInfo; scan: Scan } => !!x.scan)
  const byId = new Map(worksheets.map((w) => [univerSheetId(w.info), w]))
  const origOrder = worksheets.map((w) => univerSheetId(w.info))

  // ---- structure diff
  const removed = origOrder.filter((id) => !order.includes(id))
  const added = order.filter((id) => !byId.has(id))
  const kept = order.filter((id) => byId.has(id))
  const reordered = kept.join('|') !== origOrder.filter((id) => kept.includes(id)).join('|')
  const renamed = kept.filter((id) => (snap.sheets[id]!.name ?? byId.get(id)!.info.name) !== byId.get(id)!.info.name)
  const structural = removed.length > 0 || added.length > 0 || reordered || renamed.length > 0
  if (structural && report.structureLocked) fail('STRUCTURE_LOCKED', report.reason ?? 'structural changes are disabled for this file')
  if (structural && wb.sheets.some((s) => s.kind !== 'worksheet')) fail('STRUCTURE_LOCKED', 'workbook has non-worksheet sheets')

  // ---- sheets
  const changedNames: string[] = []
  for (const id of kept) {
    const { info, scan } = byId.get(id)!
    const derived = sheetJson(info, scan, ctx)
    const out = patchSheet({
      scan,
      snap: snap.sheets[id]!,
      derived,
      snapStyles,
      derivedStyles,
      defaultStyle,
      protected: isProtected(scan),
      sw,
      dyn,
      ctx,
      stats,
      sheetName: info.name,
    })
    if (out !== undefined) {
      edits.set(info.part!, out)
      changedNames.push(info.name)
    }
  }

  const wbDoc: Doc = { prolog: wb.doc.prolog, root: wb.doc.root.clone() }
  let wbChanged = false
  let wbRels: Doc | undefined
  let ct: Doc | undefined
  const getRels = () => (wbRels ??= relsDoc(pkg, wb.part))
  const getCt = () => (ct ??= parseDoc(pkg.require('[Content_Types].xml')))

  const newSheets = new Map<string, Elem>()
  if (added.length) {
    let maxId = Math.max(0, ...wb.sheets.map((s) => s.sheetId))
    let n = 1
    for (const id of added) {
      while (pkg.has(`xl/worksheets/sheet${n}.xml`) || edits.add.some(([a]) => a === `xl/worksheets/sheet${n}.xml`)) n++
      const part = `xl/worksheets/sheet${n}.xml`
      const info = { name: snap.sheets[id]!.name ?? `Sheet${n}`, sheetId: ++maxId, state: undefined }
      const scan = scanSheet(NEW_SHEET_XML)
      const derived = sheetJson(info, scan, ctx)
      const xml =
        patchSheet({ scan, snap: snap.sheets[id]!, derived, snapStyles, derivedStyles, defaultStyle, protected: false, sw, dyn, ctx, stats, sheetName: info.name }) ??
        NEW_SHEET_XML
      edits.set(part, xml)
      const rid = nextRelId(getRels())
      addRel(getRels(), rid, REL.worksheet, relativeTarget(wb.part, part))
      ctAddOverride(getCt(), part, CT.worksheet)
      const sheetEl = el(wbDoc.root.q('sheet'), { name: info.name, sheetId: info.sheetId })
      sheetEl.set(`${wb.relPrefix}:id`, rid)
      // some writers declare the prefix on each <sheet> instead of the root
      if (!wbDoc.root.attr(`xmlns:${wb.relPrefix}`)) sheetEl.set(`xmlns:${wb.relPrefix}`, NS.rel)
      newSheets.set(id, sheetEl)
    }
  }
  for (const id of removed) {
    const { info } = byId.get(id)!
    if (info.part) {
      edits.delete(info.part)
      if (pkg.has(relsPathFor(info.part))) edits.delete(relsPathFor(info.part))
      ctRemoveOverride(getCt(), info.part)
    }
    removeRel(getRels(), info.rid)
  }

  // ---- workbook.xml <sheets>
  const sheetsEl = wbDoc.root.child('sheets')
  if (sheetsEl) {
    const byRid = new Map(sheetsEl.childrenNamed('sheet').map((s) => [s.attr(`${wb.relPrefix}:id`) ?? s.attr('id'), s] as const))
    const applyState = (e: Elem, id: string) => {
      const want = (['visible', 'hidden', 'veryHidden'] as const)[Number(snap.sheets[id]?.hidden ?? 0)] ?? 'visible'
      if (want === (e.attr('state') ?? 'visible')) return
      wbChanged = true
      if (want === 'visible') e.unset('state')
      else e.set('state', want)
    }
    if (structural) {
      wbChanged = true
      const children: Elem[] = []
      for (const id of order) {
        const e = byId.has(id) ? byRid.get(byId.get(id)!.info.rid)!.clone() : newSheets.get(id)!
        const name = snap.sheets[id]!.name
        if (name && byId.has(id)) e.set('name', name)
        applyState(e, id)
        children.push(e)
      }
      sheetsEl.children = children
      for (const bv of wbDoc.root.child('bookViews')?.childrenNamed('workbookView') ?? []) {
        for (const k of ['activeTab', 'firstSheet']) if (Number(bv.attr(k) ?? 0) >= children.length) bv.set(k, 0)
      }
    } else {
      for (const id of kept) {
        const e = byRid.get(byId.get(id)!.info.rid)
        if (e) applyState(e, id)
      }
    }
    // Excel refuses a workbook whose active tab is hidden
    const visible = sheetsEl.childrenNamed('sheet').map((s) => !s.attr('state') || s.attr('state') === 'visible')
    if (!visible.some(Boolean)) fail('INVALID_SNAPSHOT', 'at least one sheet must stay visible')
    for (const bv of wbDoc.root.child('bookViews')?.childrenNamed('workbookView') ?? []) {
      const at = Number(bv.attr('activeTab') ?? 0)
      if (!visible[at]) {
        bv.set('activeTab', visible.indexOf(true))
        wbChanged = true
      }
    }
  }

  // ---- calcPr: ask Excel to recalculate after formula edits
  if (stats.formulas) {
    let calc = wbDoc.root.child('calcPr')
    if (!calc) {
      calc = new Elem(wbDoc.root.q('calcPr'))
      const after = ['definedNames', 'externalReferences', 'functionGroups', 'sheets']
      const idx = wbDoc.root.children.findIndex((c) => c instanceof Elem && after.includes(c.local))
      let pos = -1
      wbDoc.root.children.forEach((c, i) => {
        if (c instanceof Elem && after.includes(c.local)) pos = i
      })
      wbDoc.root.children.splice(pos >= 0 ? pos + 1 : idx >= 0 ? idx + 1 : wbDoc.root.children.length, 0, calc)
    }
    if (calc.attr('fullCalcOnLoad') !== '1') {
      calc.set('fullCalcOnLoad', 1)
      wbChanged = true
    }
  }

  // ---- calcChain.xml lists every formula cell; a stale entry makes Excel offer
  // to repair the file. It is a cache Excel rebuilds, so drop it.
  const chain = wb.rels.find((r) => !r.external && relKind(r) === 'calcChain')
  if (chain && (stats.formulas || structural)) {
    const part = resolveTarget(wb.part, chain.target)
    edits.delete(part)
    removeRel(getRels(), chain.id)
    ctRemoveOverride(getCt(), part)
  }

  // ---- metadata.xml for new dynamic arrays
  if (dyn.used && dyn.create) {
    let part = 'xl/metadata.xml'
    for (let i = 2; pkg.has(part); i++) part = `xl/metadata${i}.xml`
    edits.set(part, DYNAMIC_ARRAY_METADATA)
    addRel(getRels(), nextRelId(getRels()), REL.sheetMetadata, relativeTarget(wb.part, part))
    ctAddOverride(getCt(), part, CT.metadata)
  }

  // ---- pivot caches whose source data changed: refresh on open (never recompute)
  if (changedNames.length) {
    const changed = new Set(changedNames.map((n) => n.toLowerCase()))
    for (const name of pkg.withPrefix('xl/pivotCache/')) {
      if (!/pivotCacheDefinition\d*\.xml$/i.test(name)) continue
      const src = pkg.text(name)
      if (!src) continue
      const ws = findDesc(parseDoc(src).root, 'worksheetSource')
      const sheet = ws?.attr('sheet')
      const affected = !ws || (sheet ? changed.has(sheet.toLowerCase()) : true) // named/table sources: be safe
      if (affected) {
        const patched = patchRootAttr(src, 'refreshOnLoad', '1')
        if (patched !== src) edits.set(name, patched)
      }
    }
  }

  // ---- docProps/app.xml sheet titles
  if (structural) {
    const app = pkg.rels('').find((r) => r.type.endsWith('/extended-properties'))
    const appPart = app ? resolveTarget('', app.target) : 'docProps/app.xml'
    const src = pkg.text(appPart)
    if (src) {
      const names = order.map((id) => snap.sheets[id]!.name ?? byId.get(id)?.info.name ?? id)
      const out = updateAppXml(src, names)
      if (out) edits.set(appPart, out)
    }
  }

  const styles = sw.finish()
  if (styles) {
    const part = wb.stylesPart ?? 'xl/styles.xml'
    edits.set(part, styles)
    if (!wb.stylesPart) {
      addRel(getRels(), nextRelId(getRels()), 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', relativeTarget(wb.part, part))
      ctAddOverride(getCt(), part, 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')
    }
  }
  if (wbChanged) edits.set(wb.part, docToBytes(wbDoc))
  if (wbRels) edits.set(relsPathFor(wb.part), wbRels)
  if (ct) edits.set('[Content_Types].xml', ct)
  return edits.write()
}

function findDesc(e: Elem, local: string): Elem | undefined {
  if (e.local === local) return e
  for (const c of e.elems()) {
    const r = findDesc(c, local)
    if (r) return r
  }
  return undefined
}
