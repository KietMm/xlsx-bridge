import { expect, it } from 'vitest'
import { fromUniver, toUniver } from '../src'
import { buildXlsx } from './fixtures'

it('reads + writes 100 000 cells in under 1 s (5 s on CI)', () => {
  let rows = ''
  for (let r = 1; r <= 10_000; r++) {
    let cells = ''
    for (let c = 0; c < 10; c++) {
      const ref = String.fromCharCode(65 + c) + r
      cells += c === 9 ? `<c r="${ref}"><f>SUM(A${r}:I${r})</f><v>${r * 45}</v></c>` : `<c r="${ref}"><v>${r * c}</v></c>`
    }
    rows += `<row r="${r}">${cells}</row>`
  }
  const f = buildXlsx({ sheets: [{ name: 'Big', xml: `<sheetData>${rows}</sheetData>` }] })
  const t0 = performance.now()
  const { data } = toUniver(f)
  const t1 = performance.now()
  ;(data.sheets['sheet-1']!.cellData as any)[5000][3].v = 1
  const out = fromUniver(f, data)
  const t2 = performance.now()
  console.log(`size ${(f.length / 1024).toFixed(0)} KB  read ${(t1 - t0).toFixed(0)} ms  write ${(t2 - t1).toFixed(0)} ms`)
  expect(out.length).toBeGreaterThan(0)
  expect(t2 - t0).toBeLessThan(process.env.CI ? 5000 : 1000)
})
