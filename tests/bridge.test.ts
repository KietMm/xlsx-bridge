import { describe, expect, it } from 'vitest'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import ExcelJS from 'exceljs'
import { fromUniver, inspect, toUniver, type IWorkbookData } from '../src'
import { canSave, detectUnsupported } from '../examples/app-adapter'
import { buildXlsx, partText, parts, richFixture } from './fixtures'

const clone = <T>(x: T): T => structuredClone(x)
const OWNED = /^(xl\/worksheets\/sheet\d+\.xml|xl\/sharedStrings\.xml|xl\/styles\.xml|xl\/workbook\.xml|xl\/metadata\d*\.xml|docProps\/app\.xml|\[Content_Types\]\.xml|xl\/_rels\/workbook\.xml\.rels)$/

function edit(bytes: Uint8Array, fn: (d: IWorkbookData) => void): Uint8Array {
  const { data } = toUniver(bytes)
  const snap = clone(data)
  fn(snap)
  return fromUniver(bytes, snap)
}

const sheet = (d: IWorkbookData, i = 0) => d.sheets[d.sheetOrder[i]!]!
const cell = (d: IWorkbookData, r: number, c: number, i = 0) => (sheet(d, i).cellData as Record<number, Record<number, Record<string, unknown>>>)[r]?.[c]

describe('toUniver', () => {
  it('reads values, formulas, styles, rich text, merges and freeze', () => {
    const { data, definedNames, report } = toUniver(richFixture())
    expect(data.sheetOrder).toEqual(['sheet-1', 'sheet-2'])
    expect(sheet(data).name).toBe('Data')
    expect(cell(data, 0, 0)).toMatchObject({ v: 'Name', t: 1 })
    expect(cell(data, 1, 2)).toMatchObject({ v: 30, t: 2, f: '=A2+B2' })
    expect(cell(data, 3, 2)).toMatchObject({ v: 12, f: '=A4*B4' }) // shared formula expanded
    expect(cell(data, 3, 3)).toMatchObject({ v: 1, t: 3 })
    expect(cell(data, 0, 2)).toMatchObject({ s: 'x1' })
    expect(data.styles.x1).toMatchObject({ bl: 1, cl: { rgb: '#FF0000' } })
    expect((cell(data, 0, 3) as { p: { body: { textRuns: unknown[] } } }).p.body.textRuns).toHaveLength(1)
    expect(sheet(data).mergeData).toEqual([{ startRow: 5, endRow: 5, startColumn: 0, endColumn: 1 }])
    expect(sheet(data).freeze).toMatchObject({ ySplit: 1, startRow: 1 })
    expect(sheet(data).tabColor).toBe('#00B050')
    expect(sheet(data).columnData![0]).toMatchObject({ w: 145 })
    expect(definedNames).toEqual([expect.objectContaining({ name: 'Total', formulaOrRefString: '=Data!$C$2' })])
    expect(report.features).toMatchObject({ chart: 'preserved', macro: 'preserved', 'conditional-format': 'preserved', 'data-validation': 'preserved', 'rich-text': 'editable' })
    expect(report.blocked).toBe(false)
    expect(report.structureLocked).toBe(true)
  })

  it('reads an ExcelJS-written workbook', async () => {
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet('S')
    ws.getCell('A1').value = 'hello'
    ws.getCell('A2').value = 3.5
    ws.getCell('A3').value = { formula: 'A2*2', result: 7 }
    ws.getCell('A1').font = { bold: true, italic: true }
    const buf = new Uint8Array(await wb.xlsx.writeBuffer())
    const { data } = toUniver(buf)
    expect(cell(data, 0, 0)).toMatchObject({ v: 'hello' })
    expect(cell(data, 2, 0)).toMatchObject({ v: 7, f: '=A2*2' })
    const s = data.styles[cell(data, 0, 0)!.s as string]
    expect(s).toMatchObject({ bl: 1, it: 1 })
  })
})

describe('fromUniver: patch in place', () => {
  it('open + save without edits returns the original bytes', () => {
    const f = richFixture()
    const { data } = toUniver(f)
    expect(fromUniver(f, clone(data))).toBe(f)
  })

  it('a one-cell edit keeps every non-owned part byte-identical', () => {
    const f = richFixture()
    const out = edit(f, (d) => {
      cell(d, 1, 0)!.v = 99
    })
    const a = parts(f)
    const b = parts(out)
    expect(Object.keys(b).sort()).toEqual(Object.keys(a).sort())
    for (const name of Object.keys(a)) {
      if (OWNED.test(name)) continue
      expect(Buffer.from(b[name]!).equals(Buffer.from(a[name]!)), name).toBe(true)
    }
    // the untouched sheet is not rewritten either
    expect(strFromU8(b['xl/worksheets/sheet2.xml']!)).toBe(strFromU8(a['xl/worksheets/sheet2.xml']!))
    const s1 = strFromU8(b['xl/worksheets/sheet1.xml']!)
    expect(s1).toContain('<c r="A2"><v>99</v></c>')
    // untouched cells keep their exact markup
    expect(s1).toContain('<c r="B2"><v>20</v></c>')
    expect(s1).toContain('<c r="A1" t="s"><v>0</v></c>')
    // unowned sheet elements are preserved verbatim
    for (const frag of ['<conditionalFormatting sqref="A2:A4">', '<dataValidations count="1">', '<drawing r:id="rId1"/>', '<pageSetup orientation="landscape"/>', '<extLst><ext uri="{CCE6A557'])
      expect(s1).toContain(frag)
    expect(toUniver(out).data.sheets['sheet-1']!.cellData![1]![0]).toMatchObject({ v: 99 })
  })

  it('keeps CT_Worksheet child order', () => {
    const out = edit(richFixture(), (d) => {
      sheet(d).mergeData!.push({ startRow: 8, endRow: 9, startColumn: 0, endColumn: 0 })
      sheet(d).freeze = { xSplit: 1, ySplit: 2, startRow: 2, startColumn: 1 }
      cell(d, 1, 1)!.v = 1
    })
    const s = partText(out, 'xl/worksheets/sheet1.xml')
    const order = ['<sheetPr', '<dimension', '<sheetViews', '<sheetFormatPr', '<cols', '<sheetData', '<mergeCells', '<conditionalFormatting', '<dataValidations', '<pageMargins', '<pageSetup', '<drawing', '<extLst']
    const pos = order.map((t) => s.indexOf(t))
    expect(pos.every((p) => p >= 0)).toBe(true)
    expect([...pos].sort((a, b) => a - b)).toEqual(pos)
    expect(s).toContain('<mergeCell ref="A9:A10"/>')
    expect(s).toContain('xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"')
  })

  it('writes formulas with prefixes and cached values, and flags recalculation', () => {
    const out = edit(richFixture(), (d) => {
      Object.assign(cell(d, 1, 3)!, { f: '=XLOOKUP(1,A2:A4,B2:B4)', v: 20, t: 2 })
      ;(sheet(d).cellData as Record<number, Record<number, unknown>>)[7] = { 0: { f: '=SORT(A2:A4)', v: 1, t: 2 } }
    })
    const s = partText(out, 'xl/worksheets/sheet1.xml')
    expect(s).toContain('<c r="D2" s="2"><f>_xlfn.XLOOKUP(1,A2:A4,B2:B4)</f><v>20</v></c>')
    expect(s).toMatch(/<c r="A8" cm="1"><f t="array" ref="A8">_xlfn\._xlws\.SORT\(A2:A4\)<\/f><v>1<\/v><\/c>/)
    expect(partText(out, 'xl/metadata.xml')).toContain('dynamicArrayProperties fDynamic="1"')
    expect(partText(out, '[Content_Types].xml')).toContain('/xl/metadata.xml')
    expect(partText(out, 'xl/_rels/workbook.xml.rels')).toContain('sheetMetadata')
    expect(partText(out, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"')
    // reading it back gives the Univer syntax
    expect(cell(toUniver(out).data, 7, 0)).toMatchObject({ f: '=SORT(A2:A4)' })
  })

  it('keeps shared formulas when only their inputs change', () => {
    const out = edit(richFixture(), (d) => {
      cell(d, 2, 0)!.v = 5
    })
    expect(partText(out, 'xl/worksheets/sheet1.xml')).toContain('<f t="shared" ref="C3:C4" si="0">A3*B3</f>')
  })

  it('splits a shared formula when its master cell changes', () => {
    const out = edit(richFixture(), (d) => {
      Object.assign(cell(d, 2, 2)!, { f: '=A3+1', v: 2 })
    })
    const s = partText(out, 'xl/worksheets/sheet1.xml')
    expect(s).toContain('<c r="C3"><f>A3+1</f><v>2</v></c>')
    expect(s).toContain('<c r="C4"><f>A4*B4</f><v>12</v></c>')
    expect(s).not.toContain('t="shared"')
  })

  it('a style-only edit keeps the cell content markup (shared string, rich text)', () => {
    const out = edit(richFixture(), (d) => {
      cell(d, 0, 3)!.s = 'x1'
    })
    expect(partText(out, 'xl/worksheets/sheet1.xml')).toContain('<c r="D1" t="s" s="1"><v>3</v></c>')
    expect(Object.keys(parts(out))).toEqual(Object.keys(parts(richFixture())))
  })

  it('appends styles without touching dxfs', () => {
    const out = edit(richFixture(), (d) => {
      cell(d, 1, 0)!.s = { bl: 1, bg: { rgb: '#FFFF00' }, n: { pattern: '0.00%' } }
    })
    const st = partText(out, 'xl/styles.xml')
    expect(st).toContain('<cellXfs count="4">')
    expect(st).toContain('<dxfs count="1"><dxf><font><color rgb="FF9C0006"/>')
    const back = toUniver(out).data
    const s = back.styles[cell(back, 1, 0)!.s as string]
    expect(s).toMatchObject({ bl: 1, bg: { rgb: '#FFFF00' }, n: { pattern: '0.00%' } })
  })

  it('writes strings, booleans, rich text and deletions', () => {
    const out = edit(richFixture(), (d) => {
      Object.assign(cell(d, 1, 0)!, { v: '  a & <b>  ', t: 1 })
      Object.assign(cell(d, 1, 1)!, { v: 1, t: 3 })
      delete (sheet(d).cellData as Record<number, Record<number, unknown>>)[3]![3]
      const p = { id: 'x', documentStyle: {}, body: { dataStream: 'ab\r\n', textRuns: [{ st: 0, ed: 1, ts: { it: 1 } }] } }
      Object.assign(cell(d, 0, 1)!, { v: 'ab', p })
    })
    const s = partText(out, 'xl/worksheets/sheet1.xml')
    expect(s).toContain('<c r="A2" t="inlineStr"><is><t xml:space="preserve">  a &amp; &lt;b&gt;  </t></is></c>')
    expect(s).toContain('<c r="B2" t="b"><v>1</v></c>')
    expect(s).not.toContain('r="D4"')
    expect(s).toContain('<c r="B1" t="inlineStr"><is><r><rPr><i/></rPr><t>a</t></r><r><t>b</t></r></is></c>')
    const back = toUniver(out).data
    expect(cell(back, 1, 0)).toMatchObject({ v: '  a & <b>  ' })
    expect(cell(back, 3, 3)).toBeUndefined()
  })

  it('honours date1904', () => {
    const f = buildXlsx({
      workbookExtra: '<workbookPr date1904="1"/>',
      sheets: [{ name: 'S', xml: '<sheetData><row r="1"><c r="A1" s="2"><v>0</v></c><c r="B1"><v>0</v></c></row></sheetData>' }],
    })
    const { data } = toUniver(f)
    expect(cell(data, 0, 0)).toMatchObject({ v: 1462 }) // 1904-01-01 in the 1900 system
    expect(cell(data, 0, 1)).toMatchObject({ v: 0 }) // not a date: untouched
    const out = edit(f, (d) => {
      cell(d, 0, 0)!.v = 1463
    })
    expect(partText(out, 'xl/worksheets/sheet1.xml')).toContain('<c r="A1" s="2"><v>1</v></c>')
  })

  it('sets refreshOnLoad on pivot caches whose source sheet changed', () => {
    const cache = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="S"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>'
    const f = buildXlsx({ sheets: [{ name: 'S', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }], extraParts: { 'xl/pivotCache/pivotCacheDefinition1.xml': cache } })
    const out = edit(f, (d) => {
      cell(d, 0, 0)!.v = 2
    })
    const t = partText(out, 'xl/pivotCache/pivotCacheDefinition1.xml')
    expect(t).toContain('refreshOnLoad="1"')
    expect(t).toContain('<worksheetSource ref="A1:B3" sheet="S"/>')
  })

  it('drops calcChain when a formula or a sheet goes away, keeps it otherwise', () => {
    const f = buildXlsx({
      sheets: [
        { name: 'A', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1</f><v>1</v></c></row></sheetData>' },
        { name: 'B', xml: '<sheetData/>' },
      ],
      extraParts: { 'xl/calcChain.xml': '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>' },
      extraOverrides: '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>',
      extraWorkbookRels: '<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>',
    })
    const has = (fn: (d: IWorkbookData) => void) => {
      const out = edit(f, fn)
      expect(validateRels(out)).toEqual([])
      return 'xl/calcChain.xml' in parts(out)
    }
    expect(has((d) => void (cell(d, 0, 0)!.v = 2))).toBe(true)
    expect(has((d) => void delete (sheet(d).cellData as any)[0][1])).toBe(false)
    expect(has((d) => void Object.assign(cell(d, 0, 1)!, { f: null, v: 9 }))).toBe(false)
    expect(has((d) => void (d.sheetOrder.pop(), delete d.sheets['sheet-2']))).toBe(false)
  })

  it('new sheet in a workbook that declares the r: prefix on <sheet> only', () => {
    const p = parts(buildXlsx({ sheets: [{ name: 'A', xml: '<sheetData/>' }] }))
    const ns = ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    p['xl/workbook.xml'] = strToU8(strFromU8(p['xl/workbook.xml']!).replace(ns, '').replace('<sheet ', `<sheet${ns} `))
    const out = edit(zipSync(p), (d) => {
      d.sheetOrder.push('n')
      d.sheets.n = { id: 'n', name: 'N', cellData: {} }
    })
    expect(partText(out, 'xl/workbook.xml')).toMatch(/<sheet name="N"[^>]* xmlns:r="/)
  })

  it('cells with a missing or invalid reference stay in place when a neighbour is deleted', () => {
    const f = buildXlsx({ sheets: [{ name: 'A', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B"><v>2</v></c><c><v>3</v></c></row></sheetData>' }] })
    const back = sheet(toUniver(edit(f, (d) => void delete (sheet(d).cellData as any)[0][0])).data).cellData as any
    expect(back[0][0]).toBeUndefined()
    expect([back[0][1].v, back[0][2].v]).toEqual([2, 3])
  })

  it("typing in a cell does not write Univer's default text colour", () => {
    const f = buildXlsx({ sheets: [{ name: 'A', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }] })
    const out = edit(f, (d) => {
      Object.assign(cell(d, 0, 0)!, { v: 5, s: { cl: { rgb: '#1B1C1F' } } })
      ;(sheet(d).cellData as any)[0][1] = { v: 2, t: 2, s: { bl: 1, cl: { rgb: '#1B1C1F' } } }
    })
    expect(partText(out, 'xl/styles.xml')).not.toContain('1B1C1F')
    expect(partText(out, 'xl/worksheets/sheet1.xml')).toContain('<v>5</v>')
  })

  it('blocks structural edits when ranges are referenced, allows them otherwise', () => {
    expect(() =>
      edit(richFixture(), (d) => {
        sheet(d).name = 'Renamed'
      }),
    ).toThrow(expect.objectContaining({ code: 'STRUCTURE_LOCKED' }))

    const plain = buildXlsx({ sheets: [{ name: 'A', xml: '<sheetData/>' }, { name: 'B', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }] })
    const out = edit(plain, (d) => {
      d.sheets['sheet-2']!.name = 'Bee'
      d.sheetOrder = ['sheet-2', 'new-1']
      d.sheets['new-1'] = { id: 'new-1', name: 'Fresh', cellData: { 0: { 0: { v: 'x', t: 1 } } } }
      delete d.sheets['sheet-1']
    })
    const wb = partText(out, 'xl/workbook.xml')
    expect(wb).toMatch(/<sheet name="Bee" sheetId="2" r:id="rId2"\/><sheet name="Fresh" sheetId="3" r:id="rId\d+"\/>/)
    const names = Object.keys(parts(out))
    expect(names).not.toContain('xl/worksheets/sheet1.xml')
    expect(names).toContain('xl/worksheets/sheet3.xml')
    expect(partText(out, '[Content_Types].xml')).not.toContain('/xl/worksheets/sheet1.xml')
    expect(partText(out, '[Content_Types].xml')).toContain('/xl/worksheets/sheet3.xml')
    expect(partText(out, 'xl/_rels/workbook.xml.rels')).not.toContain('worksheets/sheet1.xml')
    expect(partText(out, 'docProps/app.xml')).toContain('<vt:lpstr>Bee</vt:lpstr><vt:lpstr>Fresh</vt:lpstr>')
    const back = toUniver(out).data
    expect(back.sheetOrder.map((id) => back.sheets[id]!.name)).toEqual(['Bee', 'Fresh'])
    expect(cell(back, 0, 0, 1)).toMatchObject({ v: 'x' })
    expect(validateRels(out)).toEqual([])
  })

  it('protected sheets: locked cells are read-only, unlocked editable', () => {
    const styles = partText(richFixture(), 'xl/styles.xml').replace(
      '<cellXfs count="3">',
      '<cellXfs count="4">',
    ).replace('</cellXfs>', '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs>')
    const f = buildXlsx({
      styles,
      sheets: [{ name: 'P', xml: '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="3"><v>2</v></c></row></sheetData><sheetProtection sheet="1" objects="1" scenarios="1"/>' }],
    })
    expect(inspect(f).unlockedCells['sheet-1']).toEqual(['B1'])
    const ok = edit(f, (d) => {
      cell(d, 0, 1)!.v = 5
    })
    const s = partText(ok, 'xl/worksheets/sheet1.xml')
    expect(s).toContain('<c r="B1" s="3"><v>5</v></c>')
    expect(s).toContain('<sheetProtection sheet="1" objects="1" scenarios="1"/>')
    expect(() =>
      edit(f, (d) => {
        cell(d, 0, 0)!.v = 5
      }),
    ).toThrow(expect.objectContaining({ code: 'PROTECTED_CELL' }))
  })

  it('output is readable by ExcelJS (independent parser)', async () => {
    const out = edit(richFixture(), (d) => {
      cell(d, 1, 0)!.v = 42
      cell(d, 1, 0)!.s = { bl: 1 }
    })
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(out as unknown as ArrayBuffer)
    const ws = wb.getWorksheet('Data')!
    expect(ws.getCell('A2').value).toBe(42)
    expect(ws.getCell('A2').font?.bold).toBe(true)
    expect(ws.getCell('C2').value).toMatchObject({ formula: 'A2+B2' })
    expect(validateRels(out)).toEqual([])
  })
})

/** Every rel target exists, every part has a content type. */
function validateRels(b: Uint8Array): string[] {
  const p = parts(b)
  const errs: string[] = []
  const ct = strFromU8(p['[Content_Types].xml']!)
  const defaults = [...ct.matchAll(/Default Extension="([^"]+)"/g)].map((m) => m[1]!.toLowerCase())
  const overrides = new Set([...ct.matchAll(/PartName="([^"]+)"/g)].map((m) => m[1]!.slice(1).toLowerCase()))
  for (const name of Object.keys(p)) {
    if (name === '[Content_Types].xml' || name.endsWith('/')) continue
    const ext = name.split('.').pop()!.toLowerCase()
    if (!overrides.has(name.toLowerCase()) && !defaults.includes(ext)) errs.push(`no content type: ${name}`)
  }
  for (const o of overrides) if (!Object.keys(p).some((n) => n.toLowerCase() === o)) errs.push(`override for missing part: ${o}`)
  for (const [name, data] of Object.entries(p)) {
    if (!name.endsWith('.rels')) continue
    const src = name.replace(/_rels\/(.*)\.rels$/, '$1').replace(/^_rels\/\.rels$/, '')
    const dir = src.includes('/') ? src.slice(0, src.lastIndexOf('/')) : ''
    for (const m of strFromU8(data).matchAll(/<Relationship [^>]*Target="([^"]+)"[^>]*>/g)) {
      if (/TargetMode="External"/.test(m[0])) continue
      const t = m[1]!.startsWith('/') ? m[1]!.slice(1) : [...dir.split('/'), ...m[1]!.split('/')].reduce<string[]>((a, s) => (s === '..' ? a.slice(0, -1) : s && s !== '.' ? [...a, s] : a), []).join('/')
      if (!(t in p)) errs.push(`${name}: dangling ${m[1]}`)
    }
  }
  return errs
}

describe('safety', () => {
  it('blocks non-xlsx and encrypted/legacy files', () => {
    expect(inspect(strToU8('hello')).error?.code).toBe('NOT_ZIP')
    const cfb = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...Array(100).fill(0)])
    expect(inspect(cfb).features).toEqual({ 'legacy-xls': 'blocked' })
    const enc = new Uint8Array([...cfb, ...Array.from('EncryptionInfo').flatMap((c) => [c.charCodeAt(0), 0])])
    expect(inspect(enc).features).toEqual({ encrypted: 'blocked' })
  })

  it('zip bomb: inflating stops at the cap', () => {
    const big = new Uint8Array(300 * 1024 * 1024) // compresses to ~300 KB
    const f = zipSync({ '[Content_Types].xml': strToU8('<Types/>'), 'xl/worksheets/sheet1.xml': big }, { level: 9 })
    const t = Date.now()
    const r = inspect(f)
    expect(r.blocked).toBe(true)
    expect(r.error?.code).toBe('LIMIT_EXCEEDED')
    expect(Date.now() - t).toBeLessThan(5000)
  })

  it('compression-ratio guard', () => {
    const f = buildXlsx({ sheets: [{ name: 'S', xml: `<sheetData/><extLst>${'<ext uri="x"/>'.repeat(200_000)}</extLst>` }] })
    expect(inspect(f, { ...defaultLimits(), maxRatio: 50 }).error?.code).toBe('LIMIT_EXCEEDED')
  })

  it('path traversal', () => {
    const f = zipSync({ '[Content_Types].xml': strToU8('<Types/>'), '../evil.xml': strToU8('<a/>') })
    expect(inspect(f).error?.code).toBe('UNSAFE_PATH')
  })

  it('XXE / DTD in any part, even one we never edit', () => {
    const evil = '<?xml version="1.0"?><!DOCTYPE c [<!ENTITY x SYSTEM "file:///etc/passwd">]><c>&x;</c>'
    const f = buildXlsx({ sheets: [{ name: 'S', xml: '<sheetData/>' }], extraParts: { 'xl/charts/chart1.xml': evil } })
    expect(inspect(f).error?.code).toBe('XML_DTD')
    expect(() => toUniver(f)).toThrow(expect.objectContaining({ code: 'XML_DTD' }))
  })

  it('too many cells is view-only, and saving is refused', () => {
    const rows = Array.from({ length: 20 }, (_, r) => `<row r="${r + 1}"><c r="A${r + 1}"><v>${r}</v></c></row>`).join('')
    const f = buildXlsx({ sheets: [{ name: 'S', xml: `<sheetData>${rows}</sheetData>` }] })
    const lim = { ...defaultLimits(), maxCells: 10 }
    expect(inspect(f, lim).features['too-many-cells']).toBe('blocked')
    const { data } = toUniver(f)
    expect(() => fromUniver(f, data, { limits: lim })).toThrow(expect.objectContaining({ code: 'BLOCKED' }))
  })

  it('stops scanning as soon as the hard cell cap is passed', () => {
    const f = buildXlsx({ sheets: [{ name: 'S', xml: `<sheetData><row>${'<c/>'.repeat(50)}</row></sheetData>` }] })
    expect(inspect(f, { ...defaultLimits(), maxCells: 10 }).error?.message).toBe('too many cells to load')
  })

  it('shared string / shared formula amplification', () => {
    const lim = { ...defaultLimits(), maxExpandedChars: 100_000 }
    const cells = (f: (i: number) => string) => `<sheetData>${Array.from({ length: 200 }, (_, i) => `<row r="${i + 1}">${f(i + 1)}</row>`).join('')}</sheetData>`
    const long = 'x'.repeat(1000)
    const str = buildXlsx({ sheets: [{ name: 'S', xml: cells((r) => `<c r="A${r}" t="s"><v>0</v></c>`) }], sst: [long] })
    const fml = buildXlsx({ sheets: [{ name: 'S', xml: cells((r) => `<c r="A${r}"><f t="shared" si="0"${r === 1 ? ' ref="A1:A200"' : ''}>${r === 1 ? `"${long}"` : ''}</f></c>`) }] })
    for (const f of [str, fml]) {
      expect(inspect(f, lim).error?.code).toBe('LIMIT_EXCEEDED')
      expect(inspect(f).blocked).toBe(false)
    }
  })

  it('never throws non-BridgeErrors on garbage (light fuzz)', () => {
    const base = richFixture()
    let seed = 1
    const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff)
    for (let i = 0; i < 300; i++) {
      const b = base.slice()
      for (let k = 0; k < 1 + Math.floor(rnd() * 8); k++) b[Math.floor(rnd() * b.length)] = Math.floor(rnd() * 256)
      const r = inspect(b)
      expect(typeof r.blocked).toBe('boolean')
      try {
        toUniver(b)
      } catch (e) {
        expect((e as { name: string }).name).toBe('BridgeError')
      }
    }
  })
})

describe('bridge.ts wrapper', () => {
  it('detectUnsupported and canSave agree with inspect', () => {
    expect(detectUnsupported(richFixture())).toEqual([])
    expect(canSave(richFixture()).ok).toBe(true)
    const bad = canSave(strToU8('nope'))
    expect(bad).toMatchObject({ ok: false, status: 422 })
  })
  it('server and client get the same report (same module, deterministic)', () => {
    const f = richFixture()
    expect(JSON.stringify(inspect(f))).toBe(JSON.stringify(inspect(f.slice())))
  })
})

import { DEFAULT_LIMITS } from '../src'
const defaultLimits = () => ({ ...DEFAULT_LIMITS })
void unzipSync
