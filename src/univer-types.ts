/**
 * Subset of Univer 1.6 snapshot types the bridge reads and writes.
 * Structural, with type-only imports, so the bridge never loads @univerjs/core
 * at runtime. The public API uses the real `IWorkbookData`; tests/univer.test.ts
 * fails to compile if these types stop being assignable to it.
 */

import type { LocaleType } from '@univerjs/core'

export const CellValueType = { STRING: 1, NUMBER: 2, BOOLEAN: 3, FORCE_STRING: 4 } as const
export type CellValueType = (typeof CellValueType)[keyof typeof CellValueType]

export interface IColorStyle {
  rgb?: string | null
  th?: number
}

export interface IBorderStyleData {
  s: number
  cl: IColorStyle
}

export interface IStyleData {
  ff?: string | null
  fs?: number
  it?: 0 | 1
  bl?: 0 | 1
  ul?: { s: 0 | 1; cl?: IColorStyle }
  st?: { s: 0 | 1; cl?: IColorStyle }
  cl?: IColorStyle | null
  va?: number
  bg?: IColorStyle | null
  bd?: { t?: IBorderStyleData | null; b?: IBorderStyleData | null; l?: IBorderStyleData | null; r?: IBorderStyleData | null } | null
  ht?: number
  vt?: number
  tb?: number
  tr?: { a: number; v?: 0 | 1 }
  n?: { pattern: string } | null
  [k: string]: unknown
}

export interface ITextRun {
  st: number
  ed: number
  ts?: IStyleData
}

export interface IDocumentData {
  id: string
  body?: { dataStream: string; textRuns?: ITextRun[]; paragraphs?: { startIndex: number; paragraphId: string }[] }
  documentStyle: Record<string, unknown>
  [k: string]: unknown
}

export interface ICellData {
  v?: string | number | boolean | null
  t?: CellValueType | null
  s?: string | IStyleData | null
  f?: string | null
  si?: string | null
  p?: IDocumentData | null
  custom?: Record<string, unknown>
  [k: string]: unknown
}

export type CellMatrix<T> = Record<number | string, Record<number | string, T>>

export interface IRowData {
  h?: number
  ah?: number
  hd?: 0 | 1
  s?: string | IStyleData | null
  [k: string]: unknown
}

export interface IColumnData {
  w?: number
  hd?: 0 | 1
  s?: string | IStyleData | null
  [k: string]: unknown
}

export interface IRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
  [k: string]: unknown
}

export interface IFreeze {
  xSplit: number
  ySplit: number
  startRow: number
  startColumn: number
}

export interface IWorksheetData {
  id: string
  name: string
  tabColor: string
  /** 0 visible, 1 hidden, 2 very hidden */
  hidden: 0 | 1 | 2
  freeze: IFreeze
  rowCount: number
  columnCount: number
  zoomRatio: number
  scrollTop: number
  scrollLeft: number
  defaultColumnWidth: number
  defaultRowHeight: number
  mergeData: IRange[]
  cellData: CellMatrix<ICellData>
  rowData: Record<number | string, IRowData>
  columnData: Record<number | string, IColumnData>
  rowHeader: { width: number; hidden?: 0 | 1 }
  columnHeader: { height: number; hidden?: 0 | 1 }
  showGridlines: 0 | 1
  rightToLeft: 0 | 1
  [k: string]: unknown
}

export interface IWorkbookData {
  id: string
  name: string
  appVersion: string
  locale: LocaleType
  styles: Record<string, IStyleData | null>
  sheetOrder: string[]
  sheets: Record<string, Partial<IWorksheetData>>
  resources?: { name: string; data: string }[]
  [k: string]: unknown
}

export interface DefinedName {
  id: string
  name: string
  formulaOrRefString: string
  localSheetId?: string
  hidden?: boolean
  comment?: string
}
