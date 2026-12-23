/** Shared strings / inline rich text <-> Univer `p` (IDocumentData). */
import { UNIVER_DEFAULT_TEXT, canon, fmtNum, normColor, normalizeStyle, type Styles } from './styles'
import type { IDocumentData } from './univer-types'
import { decodeXstring, encodeXstring, escapeAttr, escapeText, parseDoc, type Elem } from './xml'

export interface Run {
  text: string
  /** Normalised Univer text style; `{}` when the run has no rPr. */
  style: Record<string, unknown>
}

export interface RichString {
  text: string
  /** undefined for a plain string. */
  runs?: Run[]
}

export function parseSi(e: Elem, styles: Styles): RichString {
  let text = ''
  const runs: Run[] = []
  let rich = false
  for (const c of e.elems()) {
    if (c.local === 't') text += decodeXstring(c.text())
    else if (c.local === 'r') {
      rich = true
      const t = decodeXstring(c.child('t')?.text() ?? '')
      text += t
      runs.push({ text: t, style: normalizeStyle(styles.fontStyle(c.child('rPr'))) })
    }
    // rPh / phoneticPr are not displayed
  }
  return rich ? { text, runs } : { text }
}

export function parseSst(xml: string | undefined, styles: Styles): RichString[] {
  if (!xml) return []
  return parseDoc(xml).root.childrenNamed('si').map((si) => parseSi(si, styles))
}

/** Rich string -> Univer document. Indices are UTF-16 code units, like JS strings. */
export function toDoc(rs: RichString, id: string): IDocumentData {
  const stream = rs.text.replace(/\r\n?|\n/g, '\r')
  const textRuns: { st: number; ed: number; ts: Record<string, unknown> }[] = []
  let pos = 0
  for (const r of rs.runs ?? []) {
    const len = r.text.replace(/\r\n?|\n/g, '\r').length
    if (Object.keys(r.style).length) textRuns.push({ st: pos, ed: pos + len, ts: r.style })
    pos += len
  }
  const paragraphs: { startIndex: number; paragraphId: string }[] = []
  const mark = (startIndex: number) => paragraphs.push({ startIndex, paragraphId: `${id}-${paragraphs.length}` })
  for (let i = 0; i < stream.length; i++) if (stream[i] === '\r') mark(i)
  mark(stream.length)
  return { id, documentStyle: {}, body: { dataStream: `${stream}\r\n`, textRuns, paragraphs } }
}

/** Run style without the editor's default text colour, which the user did not pick. */
const runStyle = (ts: unknown) => {
  const s = normalizeStyle(ts)
  if (normColor(s.cl) === UNIVER_DEFAULT_TEXT) delete s.cl
  return s
}

/** Univer document -> runs (normalised; adjacent equal styles merged). */
export function fromDoc(p: unknown): RichString | undefined {
  const body = (p as IDocumentData | undefined)?.body
  if (!body || typeof body.dataStream !== 'string') return undefined
  const stream = body.dataStream.replace(/\r?\n$/, '')
  const cuts = (body.textRuns ?? [])
    .map((tr) => ({ st: Math.max(0, tr.st | 0), ed: Math.min(stream.length, tr.ed | 0), style: runStyle(tr.ts) }))
    .filter((c) => c.st < c.ed)
    .sort((a, b) => a.st - b.st)
  const seg = (a: number, b: number) => stream.slice(a, b).replace(/\r/g, '\n')
  const runs: Run[] = []
  const push = (text: string, style: Record<string, unknown>) => {
    if (!text) return
    const last = runs[runs.length - 1]
    if (last && canon(last.style) === canon(style)) last.text += text
    else runs.push({ text, style })
  }
  let pos = 0
  for (const c of cuts) {
    const st = Math.max(c.st, pos)
    if (st >= c.ed) continue
    if (st > pos) push(seg(pos, st), {})
    push(seg(st, c.ed), c.style)
    pos = c.ed
  }
  if (pos < stream.length) push(seg(pos, stream.length), {})
  const text = runs.map((r) => r.text).join('')
  return runs.every((r) => !Object.keys(r.style).length) ? { text } : { text, runs }
}

export function tElem(text: string, prefix = ''): string {
  const enc = escapeText(encodeXstring(text))
  const space = /^\s|\s$|\n/.test(text) ? ' xml:space="preserve"' : ''
  return `<${prefix}t${space}>${enc}</${prefix}t>`
}

/** `<r>` runs for an inline `<is>`. */
export function runsXml(runs: Run[], p = ''): string {
  let s = ''
  for (const r of runs) {
    s += `<${p}r>`
    const o = r.style as Record<string, unknown>
    if (Object.keys(o).length) {
      s += `<${p}rPr>`
      if (o.bl) s += `<${p}b/>`
      if (o.it) s += `<${p}i/>`
      if (o.st) s += `<${p}strike/>`
      if (o.ul) s += `<${p}u/>`
      if (o.va === 2) s += `<${p}vertAlign val="subscript"/>`
      if (o.va === 3) s += `<${p}vertAlign val="superscript"/>`
      if (typeof o.fs === 'number') s += `<${p}sz val="${fmtNum(o.fs)}"/>`
      const cl = normColor(o.cl)
      if (cl) s += `<${p}color rgb="FF${cl.slice(1)}"/>`
      if (typeof o.ff === 'string') s += `<${p}rFont val="${escapeAttr(o.ff)}"/>`
      s += `</${p}rPr>`
    }
    s += tElem(r.text, p) + `</${p}r>`
  }
  return s
}
