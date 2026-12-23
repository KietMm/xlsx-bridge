/**
 * Streaming scan of a worksheet part. Records the string span of every
 * top-level child and every cell, so untouched markup is re-emitted verbatim.
 */
import { fail } from './errors'
import { MAX_COL, parseA1, parseRange, type Range } from './formula'
import { Elem, XmlScanner, getAttr, localName, parseDoc, type Attrs } from './xml'

export interface Child {
  local: string
  start: number
  end: number
}

export interface FormulaRaw {
  text: string
  attrs: Attrs
}

export interface CellRaw {
  row: number
  col: number
  attrs: Attrs
  /** `r` is missing or invalid; the cell was placed by position and needs a real reference when moved. */
  noRef?: true
  start: number
  /** End offset of the start tag. */
  open: number
  end: number
  v?: string
  f?: FormulaRaw
  /** `<is>` element of an inline string. */
  inline?: Elem
}

export const cellType = (c: CellRaw): string => getAttr(c.attrs, 't') ?? 'n'
export const cellXf = (c: CellRaw): number => Number(getAttr(c.attrs, 's') ?? 0) || 0
export const formulaKind = (f: FormulaRaw | undefined): string | undefined => (f ? getAttr(f.attrs, 't') : undefined)

export interface RowRaw {
  r: number
  attrs: Attrs
  start: number
  end: number
  cells: CellRaw[]
}

export interface Scan {
  src: string
  rootName: string
  rootOpen: [number, number]
  /** undefined for a self-closing root. */
  rootClose?: [number, number]
  children: Child[]
  rows: RowRaw[]
  cols: Elem[]
  merges: string[]
  sheetPr?: Elem
  sheetViews?: Elem
  sheetFormat?: Elem
  protection?: Elem
  cellCount: number
}

const frag = (src: string, a: number, b: number) => parseDoc(src.slice(a, b)).root

/** `maxCells` aborts the scan as soon as it is exceeded, bounding memory for hostile files. */
export function scanSheet(src: string, maxCells = Infinity): Scan {
  const sc = new XmlScanner(src)
  const s: Scan = { src, rootName: '', rootOpen: [0, 0], children: [], rows: [], cols: [], merges: [], cellCount: 0 }
  let inRoot = false
  for (let ev = sc.next(); ev; ev = sc.next()) {
    if (ev.kind === 'start' && !inRoot) {
      s.rootName = ev.name
      s.rootOpen = [ev.start, ev.end]
      if (ev.selfClosing) break
      inRoot = true
      continue
    }
    if (ev.kind === 'end' && inRoot) {
      s.rootClose = [ev.start, ev.end]
      while (sc.next()); // validate the rest of the document too
      break
    }
    if (ev.kind !== 'start') continue
    const ln = localName(ev.name)
    let end = ev.end
    if (!ev.selfClosing) {
      if (ln === 'sheetData') end = scanSheetData(sc, s, maxCells)
      else end = sc.skipElement()
    }
    record(s, ln, ev.start, end)
  }
  if (!s.rootName) fail('XML_MALFORMED', 'worksheet has no root element')
  return s
}

function record(s: Scan, ln: string, start: number, end: number) {
  switch (ln) {
    case 'cols':
      s.cols = frag(s.src, start, end).childrenNamed('col')
      break
    case 'mergeCells':
      s.merges = frag(s.src, start, end)
        .childrenNamed('mergeCell')
        .map((m) => m.attr('ref'))
        .filter((r): r is string => !!r)
      break
    case 'sheetPr':
      s.sheetPr = frag(s.src, start, end)
      break
    case 'sheetViews':
      s.sheetViews = frag(s.src, start, end)
      break
    case 'sheetFormatPr':
      s.sheetFormat = frag(s.src, start, end)
      break
    case 'sheetProtection':
      s.protection = frag(s.src, start, end)
      break
  }
  s.children.push({ local: ln, start, end })
}

function scanSheetData(sc: XmlScanner, s: Scan, maxCells: number): number {
  let nextRow = 0
  for (;;) {
    const ev = sc.next()
    if (!ev) return fail('XML_MALFORMED', 'unexpected end of sheetData')
    if (ev.kind === 'end') return ev.end // </sheetData>
    if (ev.kind !== 'start') continue
    if (localName(ev.name) !== 'row') {
      if (!ev.selfClosing) sc.skipElement()
      continue
    }
    const rAttr = Number(getAttr(ev.attrs, 'r'))
    const r = Number.isInteger(rAttr) && rAttr >= 1 ? rAttr - 1 : nextRow
    nextRow = r + 1
    const row: RowRaw = { r, attrs: ev.attrs, start: ev.start, end: ev.end, cells: [] }
    if (!ev.selfClosing) row.end = scanRow(sc, row, maxCells - s.cellCount)
    s.cellCount += row.cells.length
    s.rows.push(row)
  }
}

function scanRow(sc: XmlScanner, row: RowRaw, room: number): number {
  let nextCol = 0
  for (;;) {
    const ev = sc.next()
    if (!ev) return fail('XML_MALFORMED', 'unexpected end of row')
    if (ev.kind === 'end') return ev.end // </row>
    if (ev.kind !== 'start') continue
    if (localName(ev.name) !== 'c') {
      if (!ev.selfClosing) sc.skipElement()
      continue
    }
    const pos = parseA1(getAttr(ev.attrs, 'r') ?? '')
    const [r, c] = pos ?? [row.r, nextCol]
    nextCol = c + 1
    const cell: CellRaw = { row: r, col: c, attrs: ev.attrs, start: ev.start, open: ev.end, end: ev.end }
    if (!pos) cell.noRef = true
    if (!ev.selfClosing) {
      for (;;) {
        const e2 = sc.next()
        if (!e2) return fail('XML_MALFORMED', 'unexpected end of cell')
        if (e2.kind === 'end') {
          cell.end = e2.end
          break
        }
        if (e2.kind !== 'start') continue
        const ln = localName(e2.name)
        if (ln === 'v') cell.v = e2.selfClosing ? '' : sc.readText()
        else if (ln === 'f') cell.f = { attrs: e2.attrs, text: e2.selfClosing ? '' : sc.readText() }
        else if (ln === 'is') {
          const end = e2.selfClosing ? e2.end : sc.skipElement()
          cell.inline = frag(sc.src, e2.start, end)
        } else if (!e2.selfClosing) sc.skipElement()
      }
    }
    if (row.cells.length >= room) fail('LIMIT_EXCEEDED', 'too many cells to load')
    row.cells.push(cell)
  }
}

// ------------------------------------------------------------------ helpers

export const hasChild = (s: Scan, local: string): boolean => s.children.some((c) => c.local === local)

export const isProtected = (s: Scan): boolean => ['1', 'true'].includes(s.protection?.attr('sheet') ?? '')

/** Frozen pane as [xSplit, ySplit]. */
export function frozen(s: Scan): [number, number] {
  const pane = s.sheetViews?.child('sheetView')?.child('pane')
  if (!pane || !['frozen', 'frozenSplit'].includes(pane.attr('state') ?? '')) return [0, 0]
  return [Math.trunc(Number(pane.attr('xSplit') ?? 0)) || 0, Math.trunc(Number(pane.attr('ySplit') ?? 0)) || 0]
}

export const showGridlines = (s: Scan): boolean => !['0', 'false'].includes(s.sheetViews?.child('sheetView')?.attr('showGridLines') ?? '')

export const mergeRanges = (s: Scan): Range[] => s.merges.map(parseRange).filter((r): r is Range => !!r)

/** 0-based inclusive column span of a `<col>`. */
export function colSpan(c: Elem): [number, number] | undefined {
  const min = Number(c.attr('min'))
  const max = Number(c.attr('max'))
  if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max < min || max > MAX_COL) return undefined
  return [min - 1, max - 1]
}

/** CT_Worksheet child order (ECMA-376 Part 1 §18.3.1.99). */
export const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection',
  'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells',
  'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
  'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
  'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
  'webPublishItems', 'tableParts', 'extLst',
]
