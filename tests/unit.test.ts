import { readFileSync } from 'node:fs'
import { BRIDGE_VERSION } from '../src/inspect'
import { describe, expect, it } from 'vitest'
import { fromFile, isDynamic, parseA1, a1, colToLetters, shiftFormula, toFile } from '../src/formula'
import { decodeXstring, encodeXstring, parseDoc } from '../src/xml'
import { Styles, StyleWriter, applyTint, isDateFormat, normColor, normalizeStyle } from '../src/styles'
import { fromDoc, toDoc } from '../src/sst'
import { isSafePath } from '../src/zip'
import { relativeTarget, resolveTarget, relsPathFor } from '../src/pkg'
import { isoToSerial, colPx, pxToCol, ptToPx } from '../src/to-univer'
import { scanSheet, frozen } from '../src/sheet'
import { DEFAULT_STYLES } from './fixtures'

describe('formula prefixes', () => {
  it('strips storage prefixes', () => {
    expect(fromFile('_xlfn._xlws.FILTER(A1:A9,B1:B9>0)')).toBe('FILTER(A1:A9,B1:B9>0)')
    expect(fromFile('_xlfn.LET(_xlpm.x,1,_xlpm.x+1)')).toBe('LET(x,1,x+1)')
    expect(fromFile('SUM(_xlfn.ANCHORARRAY(B2))')).toBe('SUM(B2#)')
    expect(fromFile('"_xlfn.X"&A1')).toBe('"_xlfn.X"&A1')
  })
  it('adds prefixes Excel needs', () => {
    expect(toFile('=FILTER(A1:A9,B1:B9>0)')).toBe('_xlfn._xlws.FILTER(A1:A9,B1:B9>0)')
    expect(toFile('=SORT(A1:A9)')).toBe('_xlfn._xlws.SORT(A1:A9)')
    expect(toFile('=XLOOKUP(1,A:A,B:B)')).toBe('_xlfn.XLOOKUP(1,A:A,B:B)')
    expect(toFile('=LET(x,1,x+1)')).toBe('_xlfn.LET(_xlpm.x,1,_xlpm.x+1)')
    expect(toFile('=LAMBDA(a,b,a*b)(2,3)')).toBe('_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a*_xlpm.b)(2,3)')
    expect(toFile('=SUM(B2#)')).toBe('SUM(_xlfn.ANCHORARRAY(B2))')
    expect(toFile('=SUM(Sheet2!B2#)')).toBe('SUM(_xlfn.ANCHORARRAY(Sheet2!B2))')
    expect(toFile('=SUM(A1)+"FILTER("')).toBe('SUM(A1)+"FILTER("')
    expect(toFile('=IF(ISNA(A1),#N/A,1)')).toBe('IF(ISNA(A1),#N/A,1)')
    expect(toFile('=_xlfn.XLOOKUP(1,A:A,B:B)')).toBe('_xlfn.XLOOKUP(1,A:A,B:B)')
    expect(toFile('=SUM(A1:A3)')).toBe('SUM(A1:A3)')
    for (const f of ['=CONCAT(A1,B1)', '=STDEV.S(A:A)', '=TEXTJOIN(",",1,A1:A3)', '=IFS(A1>1,"x",TRUE,"y")'])
      expect(fromFile(toFile(f))).toBe(f.slice(1))
  })
  it('detects dynamic arrays', () => {
    expect(isDynamic('=SORT(A1:A5)')).toBe(true)
    expect(isDynamic('=SUM(A1#)')).toBe(true)
    expect(isDynamic('=SUM(A1:A5)')).toBe(false)
    expect(isDynamic('="SORT("&A1')).toBe(false)
  })
})

describe('shared formula shifting', () => {
  it('shifts relative refs only', () => {
    expect(shiftFormula('A1+$B$1+C$1+$D1', 2, 1)).toBe('B3+$B$1+D$1+$D3')
    expect(shiftFormula('SUM(A1:A3)*Sheet2!B2', 1, 0)).toBe('SUM(A2:A4)*Sheet2!B3')
    expect(shiftFormula('SUM(A:A)+SUM(1:1)', 1, 1)).toBe('SUM(B:B)+SUM(2:2)')
    expect(shiftFormula("'My Sheet'!A1&\"A1\"", 1, 0)).toBe("'My Sheet'!A2&\"A1\"")
    expect(shiftFormula('A1', -1, 0)).toBe('#REF!')
    expect(shiftFormula('LOG10(A1)', 1, 0)).toBe('LOG10(A2)')
    expect(shiftFormula('Table1[Col1]+A1', 1, 0)).toBe('Table1[Col1]+A2')
    expect(shiftFormula('1.5E+3*A1', 1, 0)).toBe('1.5E+3*A2')
    expect(shiftFormula('SUM($1:$1)', 3, 0)).toBe('SUM($1:$1)')
  })
  it('a1 helpers', () => {
    expect(parseA1('A1')).toEqual([0, 0])
    expect(parseA1('$AB$12')).toEqual([11, 27])
    expect(a1(11, 27)).toBe('AB12')
    expect(colToLetters(16383)).toBe('XFD')
    expect(parseA1('XFE1')).toBeUndefined()
  })
})

describe('xml safety', () => {
  it('rejects DOCTYPE (XXE / billion laughs)', () => {
    const lol = '<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;">]><a>&lol2;</a>'
    expect(() => parseDoc(lol)).toThrow(/DOCTYPE/)
    const xxe = '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]><a>&x;</a>'
    expect(() => parseDoc(xxe)).toThrow(expect.objectContaining({ code: 'XML_DTD' }))
  })
  it('rejects undefined entities and malformed markup', () => {
    expect(() => parseDoc('<a>&foo;</a>')).toThrow(/entit/)
    expect(() => parseDoc('<a><b></a>')).toThrow()
    expect(() => parseDoc('<a>')).toThrow()
  })
  it('bounds nesting depth', () => {
    expect(() => parseDoc('<a>'.repeat(1000) + '</a>'.repeat(1000))).toThrow(expect.objectContaining({ code: 'LIMIT_EXCEEDED' }))
  })
  it('decodes entities and char refs', () => {
    expect(parseDoc('<a x="1&amp;2">&lt;&#65;&#x42;</a>').root.text()).toBe('<AB')
  })
  it('ST_Xstring', () => {
    const s = 'a\u0001b_x0041_c'
    expect(encodeXstring(s)).toBe('a_x0001_b_x005F_x0041_c')
    expect(decodeXstring(encodeXstring(s))).toBe(s)
  })
})

describe('paths', () => {
  it('zip path safety', () => {
    for (const p of ['../evil', '/etc/passwd', 'xl/../../x', 'C:/x', 'a\\b', './x']) expect(isSafePath(p)).toBe(false)
    expect(isSafePath('xl/worksheets/sheet1.xml')).toBe(true)
  })
  it('relationship targets', () => {
    expect(resolveTarget('xl/workbook.xml', 'worksheets/sheet1.xml')).toBe('xl/worksheets/sheet1.xml')
    expect(resolveTarget('xl/worksheets/sheet1.xml', '../drawings/d1.xml')).toBe('xl/drawings/d1.xml')
    expect(resolveTarget('xl/workbook.xml', '/xl/styles.xml')).toBe('xl/styles.xml')
    expect(relsPathFor('xl/workbook.xml')).toBe('xl/_rels/workbook.xml.rels')
    expect(relativeTarget('xl/workbook.xml', 'xl/worksheets/sheet3.xml')).toBe('worksheets/sheet3.xml')
    expect(relativeTarget('xl/worksheets/sheet1.xml', 'xl/metadata.xml')).toBe('../metadata.xml')
  })
})

describe('styles', () => {
  it('date formats', () => {
    expect(isDateFormat('yyyy-mm-dd')).toBe(true)
    expect(isDateFormat('[h]:mm:ss')).toBe(true)
    expect(isDateFormat('d/m/yy;@')).toBe(true)
    expect(isDateFormat('0.00')).toBe(false)
    expect(isDateFormat('[Red]#,##0')).toBe(false)
    expect(isDateFormat('"days" 0')).toBe(false)
    expect(isDateFormat('0.00E+00')).toBe(false)
  })
  it('colours', () => {
    expect(applyTint('000000', 0.5)).toBe('808080')
    expect(normColor({ rgb: '#abc' })).toBe('#AABBCC')
    expect(normColor('rgb(255, 0, 16)')).toBe('#FF0010')
  })
  it('writer appends and reuses, leaves dxfs alone', () => {
    const s = new Styles(DEFAULT_STYLES)
    expect(s.univer[1]).toMatchObject({ bl: 1, cl: { rgb: '#FF0000' } })
    expect(s.dateXf).toEqual([false, false, true])
    const w = new StyleWriter(s)
    expect(w.xfFor(normalizeStyle(s.univer[1]), 1)).toBe(1)
    const want = normalizeStyle({ ff: 'Calibri', fs: 11, it: 1, bg: { rgb: '#FFFF00' }, n: { pattern: '0.000' } })
    const i = w.xfFor(want, 0)
    expect(i).toBe(3)
    expect(w.xfFor(want, 0)).toBe(3)
    const xml = w.finish()!.root.toXml()
    expect(xml).toContain('<cellXfs count="4">')
    expect(xml).toContain('<numFmt numFmtId="165" formatCode="0.000"/>')
    expect(xml).toContain('<dxfs count="1"><dxf><font><color rgb="FF9C0006"/>')
    const re = new Styles(xml)
    expect(normalizeStyle(re.univer[3])).toEqual(want)
  })
})

describe('rich text', () => {
  it('round-trips through a Univer document', () => {
    const rs = { text: 'Héllo 😀 world\nline2', runs: [{ text: 'Héllo 😀 ', style: { bl: 1 } }, { text: 'world\nline2', style: {} }] }
    const doc = toDoc(rs, 'x')
    expect(doc.body!.dataStream).toBe('Héllo 😀 world\rline2\r\n')
    expect(fromDoc(doc)).toEqual(rs)
  })
})

describe('units and dates', () => {
  it('converts', () => {
    expect(isoToSerial('2024-01-01')).toBe(45292)
    expect(isoToSerial('2024-01-01T12:00:00')).toBe(45292.5)
    expect(colPx(9.140625)).toBe(64)
    expect(pxToCol(64)).toBe(9.140625)
    expect(ptToPx(15)).toBe(20)
  })
})

describe('sheet scanner', () => {
  it('records spans, cells and children', () => {
    const x =
      '<?xml version="1.0"?>\n<worksheet xmlns="m"><dimension ref="A1:B2"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><sheetData><row r="1" ht="20" customHeight="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="2"><f>A1+1</f><v>2</v></c></row><row r="3"><c t="inlineStr"><is><t>hi</t></is></c><c r="C3"/></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>1</formula></cfRule></conditionalFormatting><extLst><ext uri="x"/></extLst></worksheet>'
    const s = scanSheet(x)
    expect(s.children.map((c) => c.local)).toEqual(['dimension', 'sheetViews', 'sheetData', 'mergeCells', 'conditionalFormatting', 'extLst'])
    expect(s.rows[0]!.cells[1]!.f!.text).toBe('A1+1')
    expect(s.rows[1]!.cells[0]).toMatchObject({ row: 2, col: 0 })
    const c = s.rows[1]!.cells[1]!
    expect(x.slice(c.start, c.end)).toBe('<c r="C3"/>')
    const c0 = s.rows[0]!.cells[0]!
    expect(x.slice(c0.start, c0.end)).toBe('<c r="A1" t="s"><v>0</v></c>')
    expect(frozen(s)).toEqual([0, 1])
    const cf = s.children[4]!
    expect(x.slice(cf.start, cf.end)).toMatch(/^<conditionalFormatting.*<\/conditionalFormatting>$/)
  })
})

it('BRIDGE_VERSION, package.json and CHANGELOG agree', () => {
  const read = (f: string) => readFileSync(new URL(`../${f}`, import.meta.url), 'utf8')
  expect(BRIDGE_VERSION).toBe(JSON.parse(read('package.json')).version)
  expect(read('CHANGELOG.md')).toContain(`## ${BRIDGE_VERSION} - `)
  expect(read('README.md')).toContain(`/v${BRIDGE_VERSION}/xlsx-bridge-${BRIDGE_VERSION}.tgz`)
})

it('LET / LAMBDA parameters are prefixed only inside their own call', () => {
  expect(toFile('LET(x,1,x)+SUM(x)')).toBe('_xlfn.LET(_xlpm.x,1,_xlpm.x)+SUM(x)')
  expect(toFile('LET(f,LAMBDA(x,x*2),f(3))+x')).toBe('_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.f(3))+x')
})

it("drops the text colour Univer's editor adds to runs", () => {
  const p = { body: { dataStream: 'ab\r\n', textRuns: [{ st: 0, ed: 1, ts: { bl: 1, cl: { rgb: '#1b1c1f' } } }, { st: 1, ed: 2, ts: { cl: { rgb: '#1B1C1F' } } }] } }
  expect(fromDoc(p)?.runs).toEqual([{ text: 'a', style: { bl: 1 } }, { text: 'b', style: {} }])
})
