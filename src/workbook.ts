/** workbook.xml and its relationships. */
import { fail } from './errors'
import { fromFile } from './formula'
import { NS, REL, relKind, resolveTarget, type Package, type Rel } from './pkg'
import type { DefinedName } from './univer-types'
import { parseDoc, type Doc } from './xml'

export type SheetKind = 'worksheet' | 'chartsheet' | 'dialogsheet' | 'macrosheet' | 'other'

export interface SheetInfo {
  name: string
  sheetId: number
  rid: string
  state?: string
  /** Resolved (original-case) part name. */
  part?: string
  kind: SheetKind
}

export const univerSheetId = (s: SheetInfo): string => `sheet-${s.sheetId}`

export interface Workbook {
  part: string
  doc: Doc
  rels: Rel[]
  sheets: SheetInfo[]
  definedNames: DefinedName[]
  date1904: boolean
  stylesPart?: string
  sstPart?: string
  themePart?: string
  metadataPart?: string
  /** Namespace prefix bound to the relationships namespace (usually `r`). */
  relPrefix: string
}

export function locateWorkbook(pkg: Package): string {
  const rels = pkg.rels('')
  if (rels.some((r) => r.type === REL.officeDocumentStrict)) fail('STRICT_OOXML', 'Strict Open XML files are view-only')
  const rel = rels.find((r) => r.type === REL.officeDocument) ?? fail('MISSING_PART', 'no officeDocument relationship')
  return resolveTarget('', rel.target)
}

export function loadWorkbook(pkg: Package): Workbook {
  const p = locateWorkbook(pkg)
  const part = pkg.canonical(p) ?? p
  const doc = parseDoc(pkg.require(part))
  if (doc.root.attrs.some(([, v]) => v === NS.strictMain)) fail('STRICT_OOXML', 'Strict Open XML files are view-only')
  const rels = pkg.rels(part)
  const resolve = (t: string) => {
    const r = resolveTarget(part, t)
    return pkg.canonical(r) ?? r
  }
  const find = (kind: string) => {
    const r = rels.find((x) => !x.external && relKind(x) === kind)
    return r ? resolve(r.target) : undefined
  }
  const relPrefix = doc.root.attrs.find(([k, v]) => k.startsWith('xmlns:') && v === NS.rel)?.[0].slice(6) ?? 'r'
  const sheets: SheetInfo[] = (doc.root.child('sheets')?.childrenNamed('sheet') ?? []).map((s) => {
    const rid = s.attr(`${relPrefix}:id`) ?? s.attr('id') ?? ''
    const rel = rels.find((r) => r.id === rid)
    const k = rel ? relKind(rel) : ''
    const kind: SheetKind =
      k === 'worksheet' ? 'worksheet' : k === 'chartsheet' ? 'chartsheet' : k === 'dialogsheet' ? 'dialogsheet' : k === 'xlMacrosheet' || k === 'xlIntlMacrosheet' ? 'macrosheet' : 'other'
    return {
      name: s.attr('name') ?? '',
      sheetId: Number(s.attr('sheetId') ?? 0),
      rid,
      state: s.attr('state'),
      part: rel && !rel.external ? resolve(rel.target) : undefined,
      kind,
    }
  })
  const definedNames: DefinedName[] = (doc.root.child('definedNames')?.childrenNamed('definedName') ?? []).map((d, i) => {
    const local = d.attr('localSheetId')
    const sheet = local !== undefined ? sheets[Number(local)] : undefined
    return {
      id: `dn-${i}`,
      name: d.attr('name') ?? '',
      formulaOrRefString: `=${fromFile(d.text())}`,
      ...(sheet ? { localSheetId: univerSheetId(sheet) } : {}),
      hidden: ['1', 'true'].includes(d.attr('hidden') ?? ''),
      ...(d.attr('comment') ? { comment: d.attr('comment') } : {}),
    }
  })
  return {
    part,
    doc,
    rels,
    sheets,
    definedNames,
    date1904: ['1', 'true'].includes(doc.root.child('workbookPr')?.attr('date1904') ?? ''),
    stylesPart: find('styles'),
    sstPart: find('sharedStrings'),
    themePart: find('theme'),
    metadataPart: find('sheetMetadata'),
    relPrefix,
  }
}
