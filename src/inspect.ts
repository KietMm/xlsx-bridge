/** inspect(): per-feature support report, identical in browser and Node. */
import { BridgeError, toBridgeError } from './errors'
import { a1 } from './formula'
import { DEFAULT_LIMITS, type Limits } from './limits'
import { cellType, cellXf, formulaKind, hasChild, isProtected } from './sheet'
import { cellCount, load, type Loaded } from './to-univer'
import { univerSheetId } from './workbook'
import { assertSafeXml, getAttr } from './xml'

export type Level = 'editable' | 'preserved' | 'blocked'
const RANK: Record<Level, number> = { editable: 0, preserved: 1, blocked: 2 }

export interface Report {
  features: Record<string, Level>
  /** Any feature `blocked`: open read-only. */
  blocked: boolean
  /** Insert/delete rows/cols and rename/delete/move sheets are locked. */
  structureLocked: boolean
  reason?: string
  error?: { code: string; message: string }
  cellCount: number
  /** Univer sheet ids with sheet protection on; their locked cells are read-only. */
  protectedSheets: string[]
  /** For protected sheets: cells (A1) whose style unlocks them. */
  unlockedCells: Record<string, string[]>
  version: string
}

export const BRIDGE_VERSION = '0.1.1'

const BLOCKING_FEATURE: Record<string, string> = {
  ENCRYPTED: 'encrypted',
  LEGACY_XLS: 'legacy-xls',
  STRICT_OOXML: 'strict-ooxml',
  LIMIT_EXCEEDED: 'limits',
  UNSAFE_PATH: 'unsafe-content',
  XML_DTD: 'unsafe-content',
  UNSUPPORTED_ZIP: 'unsupported-zip',
}

function emptyReport(): Report {
  return { features: {}, blocked: false, structureLocked: false, cellCount: 0, protectedSheets: [], unlockedCells: {}, version: BRIDGE_VERSION }
}

export function blockedReport(e: BridgeError): Report {
  const r = emptyReport()
  r.features[BLOCKING_FEATURE[e.code] ?? 'unreadable'] = 'blocked'
  r.blocked = true
  r.structureLocked = true
  r.reason = e.message
  r.error = e.toJSON()
  return r
}

/** Features whose parts reference cell ranges: structural edits stay locked in v1. */
export const STRUCTURE_SENSITIVE = new Set([
  'chart', 'pivot', 'slicer', 'table', 'conditional-format', 'data-validation', 'defined-name', 'comment', 'hyperlink',
  'image', 'drawing', 'macro', 'ole-object', 'form-control', 'protection', 'external-link', 'query-table', 'chartsheet',
  'unknown-sheet', 'array-formula', 'auto-filter', 'scenario',
])

export function inspect(bytes: Uint8Array, limits: Limits = DEFAULT_LIMITS): Report {
  try {
    return inspectLoaded(load(bytes, limits), limits)
  } catch (e) {
    return blockedReport(toBridgeError(e))
  }
}

export function inspectLoaded(l: Loaded, limits: Limits = DEFAULT_LIMITS): Report {
  const r = emptyReport()
  const set = (name: string, level: Level) => {
    const cur = r.features[name]
    if (!cur || RANK[level] > RANK[cur]) r.features[name] = level
  }
  const pkg = l.pkg
  const any = (prefix: string) => pkg.withPrefix(prefix).length > 0

  // Parts we copy verbatim must still be safe XML.
  // Skip the big ones load() has already tokenized to the end.
  const parsed = new Set([l.wb.part, l.wb.stylesPart, l.wb.sstPart, ...l.wb.sheets.filter((_, i) => l.scans[i]).map((s) => s.part)])
  for (const [name, b] of pkg.inflatedParts()) if (!parsed.has(name)) assertSafeXml(b)

  // ---- preserved: copied byte-for-byte, not shown in Univer
  if (any('xl/charts/') || any('xl/chartsheets/')) set('chart', 'preserved')
  if (any('xl/pivotTables/') || any('xl/pivotCache/')) set('pivot', 'preserved')
  if (any('xl/media/')) set('image', 'preserved')
  if (pkg.names.some((n) => n.toLowerCase().endsWith('vbaproject.bin'))) set('macro', 'preserved')
  if (any('xl/slicers/') || any('xl/slicerCaches/') || any('xl/timelines/') || any('xl/timelineCaches/')) set('slicer', 'preserved')
  if (any('xl/externalLinks/')) set('external-link', 'preserved')
  if (any('xl/tables/')) set('table', 'preserved')
  if (any('xl/comments') || any('xl/threadedComments/')) set('comment', 'preserved')
  if (any('xl/drawings/') && !r.features.chart && !r.features.image) set('drawing', 'preserved')
  if (any('xl/embeddings/')) set('ole-object', 'preserved')
  if (any('xl/ctrlProps/') || any('xl/activeX/')) set('form-control', 'preserved')
  if (any('xl/queryTables/') || any('xl/connections.xml')) set('query-table', 'preserved')
  if (any('customXml/')) set('custom-xml', 'preserved')
  for (const s of l.wb.sheets) {
    if (s.kind === 'chartsheet') set('chartsheet', 'preserved')
    if (s.kind === 'other') set('unknown-sheet', 'preserved')
    if (s.kind === 'macrosheet' || s.kind === 'dialogsheet') set('macro', 'preserved')
  }
  const root = l.wb.doc.root
  if (root.child('workbookProtection')) set('protection', 'preserved')
  if (root.child('extLst')) set('extension', 'preserved')
  if (root.child('calcPr')?.attrs.some(([k]) => k !== 'calcId')) set('calc-settings', 'preserved')

  // Kept as-is: fromUniver() does not write defined-name edits back yet.
  if (l.wb.definedNames.length) set('defined-name', 'preserved')

  // ---- editable
  if (l.sst.some((s) => s.runs)) set('rich-text', 'editable')
  if (l.wb.metadataPart) set('dynamic-array', 'editable')
  const st = l.styles
  if (
    st.fills.some((f) => f.child('gradientFill') || !['none', 'solid', 'gray125', undefined].includes(f.child('patternFill')?.attr('patternType'))) ||
    st.borders.some((b) => b.child('diagonal')?.attr('style')) ||
    st.xfs.some((x) => x.child('alignment')?.attr('indent') || x.child('alignment')?.attr('shrinkToFit'))
  )
    set('style-extra', 'editable')

  const SHEET_CHILDREN: [string, string][] = [
    ['conditionalFormatting', 'conditional-format'],
    ['dataValidations', 'data-validation'],
    ['hyperlinks', 'hyperlink'],
    ['sheetProtection', 'protection'],
    ['protectedRanges', 'protection'],
    ['extLst', 'extension'],
    ['pageSetup', 'page-layout'],
    ['headerFooter', 'page-layout'],
    ['rowBreaks', 'page-layout'],
    ['colBreaks', 'page-layout'],
    ['printOptions', 'page-layout'],
    ['oleObjects', 'ole-object'],
    ['controls', 'form-control'],
    ['autoFilter', 'auto-filter'],
    ['sortState', 'auto-filter'],
    ['scenarios', 'scenario'],
    ['dataConsolidate', 'scenario'],
  ]
  l.wb.sheets.forEach((info, i) => {
    const scan = l.scans[i]
    if (!scan) return
    for (const [child, feat] of SHEET_CHILDREN) if (hasChild(scan, child)) set(feat, 'preserved')
    if (scan.rows.some((row) => (getAttr(row.attrs, 'outlineLevel') ?? '0') !== '0') || scan.cols.some((c) => (c.attr('outlineLevel') ?? '0') !== '0'))
      set('outline', 'editable')
    if (scan.rows.some((row) => ['1', 'true'].includes(getAttr(row.attrs, 'customFormat') ?? '')) || scan.cols.some((c) => (c.attr('style') ?? '0') !== '0'))
      set('row-col-style', 'editable')
    for (const row of scan.rows)
      for (const c of row.cells) {
        if (formulaKind(c.f) === 'array') set(getAttr(c.attrs, 'cm') !== undefined ? 'dynamic-array' : 'array-formula', 'editable')
        if (cellType(c) === 'inlineStr' && c.inline?.child('r')) set('rich-text', 'editable')
        if (getAttr(c.attrs, 'vm') !== undefined) set('image', 'preserved') // picture-in-cell (rich value)
      }
    if (isProtected(scan)) {
      const id = univerSheetId(info)
      r.protectedSheets.push(id)
      r.unlockedCells[id] = scan.rows.flatMap((row) => row.cells.filter((c) => st.lockedXf[cellXf(c)] === false).map((c) => a1(c.row, c.col)))
    }
  })

  r.cellCount = cellCount(l)
  if (r.cellCount > limits.maxCells) {
    set('too-many-cells', 'blocked')
    r.reason = `${r.cellCount} cells exceeds the edit limit of ${limits.maxCells}`
  }
  r.blocked = Object.values(r.features).includes('blocked')
  const sensitive = Object.keys(r.features).filter((k) => STRUCTURE_SENSITIVE.has(k))
  r.structureLocked = r.blocked || sensitive.length > 0
  if (!r.reason && sensitive.length)
    r.reason = `This file contains ${sensitive.join(', ')} that reference cell ranges; inserting/deleting rows or columns and renaming, deleting or moving sheets are disabled.`
  return r
}
