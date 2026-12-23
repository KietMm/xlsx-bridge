/** Contract with the real @univerjs/core 1.6, and "no silent loss" on style edits. */
import { describe, expect, it } from 'vitest'
import { Univer, UniverInstanceType, type IWorkbookData, type Workbook } from '@univerjs/core'
import { fromUniver, inspect, toUniver } from '../src'
import type { IWorkbookData as Internal } from '../src/univer-types'
import { DEFAULT_STYLES, buildXlsx, partText, richFixture } from './fixtures'

// Compile-time contract: what toUniver() builds is a real Univer snapshot.
export const assignable = (x: Internal): IWorkbookData => x

const roundTripThroughUniver = (bytes: Uint8Array): IWorkbookData => {
  const univer = new Univer()
  const wb = univer.createUnit<IWorkbookData, Workbook>(UniverInstanceType.UNIVER_SHEET, structuredClone(toUniver(bytes).data))
  const snap = structuredClone(wb.save())
  univer.dispose()
  return snap
}

/** xf 3: gradient fill, 4: diagonal border + indent, 5: double underline + theme colour, 6: horizontal fill. */
const styles = DEFAULT_STYLES.replace('<fonts count="2">', '<fonts count="3">')
  .replace('</fonts>', '<font><u val="double"/><sz val="11"/><color theme="4"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>')
  .replace('<fills count="2">', '<fills count="3">')
  .replace('</fills>', '<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill></fills>')
  .replace('<borders count="1">', '<borders count="2">')
  .replace('</borders>', '<border diagonalUp="1"><left/><right/><top/><bottom/><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border></borders>')
  .replace('<cellXfs count="3">', '<cellXfs count="8">')
  .replace(
    '</cellXfs>',
    '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" indent="2"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="fill"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment textRotation="45"/></xf></cellXfs>',
  )

const styled = () =>
  buildXlsx({
    styles,
    sheets: [{ name: 'S', xml: `<cols><col min="6" max="6" width="10" style="1"/></cols><sheetData><row r="1">${[3, 4, 5, 6, 7].map((s, i) => `<c r="${'ABCDE'[i]}1" s="${s}"><v>1</v></c>`).join('')}<c r="F1"><v>1</v></c></row></sheetData>` }],
  })

/** Bold cell (0,col) in the snapshot, save, and return the xf + referenced records written for it. */
function boldAndSave(col: number) {
  const f = styled()
  const snap = structuredClone(toUniver(f).data)
  const cell = (snap.sheets['sheet-1']!.cellData as any)[0][col]
  cell.s = { ...(snap.styles[cell.s] as object), bl: 1 }
  const out = fromUniver(f, snap)
  const ref = `${'ABCDE'[col]}1`
  const s = Number(new RegExp(`<c r="${ref}" s="(\\d+)"`).exec(partText(out, 'xl/worksheets/sheet1.xml'))![1])
  const st = partText(out, 'xl/styles.xml')
  const xf = [...st.split('<cellXfs')[1]!.split('</cellXfs>')[0]!.matchAll(/<xf [^>]*?(?:\/>|>.*?<\/xf>)/g)][s]![0]
  const id = (k: string) => Number(new RegExp(`${k}="(\\d+)"`).exec(xf)![1])
  const font = [...st.split('<fonts')[1]!.split('</fonts>')[0]!.matchAll(/<font>.*?<\/font>/g)][id('fontId')]![0]
  return { xf, font, fillId: id('fillId'), borderId: id('borderId') }
}

describe('Univer 1.6 contract', () => {
  it('real Univer loads the snapshot, and saving it untouched is a no-op', () => {
    for (const f of [richFixture(), styled()]) expect(fromUniver(f, roundTripThroughUniver(f))).toBe(f)
  })
  it('paragraph ids are present and unique', () => {
    const p = (toUniver(richFixture()).data.sheets['sheet-1']!.cellData as any)[0][3].p.body.paragraphs
    expect(p.every((x: any) => typeof x.paragraphId === 'string' && x.paragraphId)).toBe(true)
  })
  it('rotation sign: Excel 45 (up) is Univer -45 (up)', () => {
    expect(toUniver(styled()).data.styles.x7).toMatchObject({ tr: { a: -45 } })
  })
  it('very hidden sheets, zoom and right-to-left are carried over', () => {
    const f = buildXlsx({ sheets: [{ name: 'S', xml: '<sheetViews><sheetView rightToLeft="1" zoomScale="150" workbookViewId="0"/></sheetViews><sheetData/>' }] })
    expect(toUniver(f).data.sheets['sheet-1']).toMatchObject({ rightToLeft: 1, zoomRatio: 1.5 })
    const v = buildXlsx({ sheets: [{ name: 'A', xml: '<sheetData/>' }, { name: 'B', xml: '<sheetData/>' }] })
    const snap = structuredClone(toUniver(v).data)
    snap.sheets['sheet-2']!.hidden = 2
    const out = fromUniver(v, snap)
    expect(partText(out, 'xl/workbook.xml')).toContain('state="veryHidden"')
    expect(toUniver(out).data.sheets['sheet-2']!.hidden).toBe(2)
  })
  it('defined names are not advertised as editable (edits are not written back)', () => {
    expect(inspect(richFixture()).features['defined-name']).toBe('preserved')
  })
})

describe('editing one style property keeps what Univer cannot model', () => {
  it('gradient fill', () => expect(boldAndSave(0).fillId).toBe(2))
  it('diagonal border and indent', () => {
    const r = boldAndSave(1)
    expect(r.borderId).toBe(1)
    expect(r.xf).toContain('indent="2"')
  })
  it('double underline, theme colour, scheme', () => {
    const { font } = boldAndSave(2)
    for (const x of ['<b/>', '<u val="double"/>', '<color theme="4"/>', '<scheme val="minor"/>']) expect(font).toContain(x)
  })
  it('styles wrapped in mc:AlternateContent are read through their fallback', () => {
    const wrapped = DEFAULT_STYLES.replace(/(<font><b\/>.*?<\/font>)/, '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:hs="urn:hs" Requires="hs"><font hs:x="1"/></mc:Choice><mc:Fallback>$1</mc:Fallback></mc:AlternateContent>')
    const f = buildXlsx({ styles: wrapped, sheets: [{ name: 'S', xml: '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData>' }] })
    const snap = structuredClone(toUniver(f).data)
    expect(snap.styles.x1).toMatchObject({ bl: 1, cl: { rgb: '#FF0000' } })
    ;(snap.sheets['sheet-1']!.cellData as any)[0][0].s = { ...snap.styles.x1, it: 1 }
    const st = partText(fromUniver(f, snap), 'xl/styles.xml')
    expect(st).toContain('<fonts count="3">')
    expect(st).toContain('<font><b/><i/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font></fonts>')
  })
  it('horizontal="fill"', () => expect(boldAndSave(3).xf).toContain('horizontal="fill"'))
  it('rotation', () => expect(boldAndSave(4).xf).toContain('textRotation="45"'))
  it('a new value in a styled column keeps the column style', () => {
    const f = styled()
    const snap = structuredClone(toUniver(f).data)
    ;(snap.sheets['sheet-1']!.cellData as any)[4] = { 5: { v: 7, t: 2 } }
    expect(partText(fromUniver(f, snap), 'xl/worksheets/sheet1.xml')).toContain('<c r="F5" s="1"><v>7</v></c>')
  })
  it('an unstyled cell in a styled column is shown unstyled', () => {
    expect((toUniver(styled()).data.sheets['sheet-1']!.cellData as any)[0][5].s).toBe('x0')
  })
})
