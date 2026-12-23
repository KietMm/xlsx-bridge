/** OPC package: parts, relationships, content types, and writing edits. */
import { fail } from './errors'
import { DEFAULT_LIMITS, type Limits } from './limits'
import { Elem, XML_DECL, docToBytes, el, parseDoc, utf8Decode, type Doc } from './xml'
import { inflateEntry, readZip, writeZip, type OutEntry, type ZipEntry } from './zip'

export const NS = {
  main: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  rel: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  pkgRel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  strictMain: 'http://purl.oclc.org/ooxml/spreadsheetml/main',
}

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  officeDocumentStrict: 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument',
  worksheet: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
  sheetMetadata: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata',
}

export const CT = {
  worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  metadata: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
}

export interface Rel {
  id: string
  type: string
  target: string
  external: boolean
}

export const relKind = (r: Rel): string => r.type.slice(r.type.lastIndexOf('/') + 1)

const shouldInflate = (lower: string) => lower.endsWith('.xml') || lower.endsWith('.rels') || lower.endsWith('.vml')

export class Package {
  readonly entries: ZipEntry[]
  private byLower = new Map<string, number>()
  private parts = new Map<number, Uint8Array>()
  private texts = new Map<number, string>()

  constructor(
    readonly input: Uint8Array,
    readonly limits: Limits = DEFAULT_LIMITS,
  ) {
    this.entries = readZip(input, limits)
    let total = 0
    this.entries.forEach((e, i) => {
      const lower = e.name.toLowerCase()
      this.byLower.set(lower, i)
      if (!shouldInflate(lower)) return
      const cap = Math.min(limits.maxPartBytes, limits.maxTotalBytes - total)
      const b = inflateEntry(e, cap, limits)
      total += b.length
      this.parts.set(i, b)
    })
  }

  get names(): string[] {
    return this.entries.map((e) => e.name)
  }
  indexOf(name: string): number | undefined {
    return this.byLower.get(name.replace(/^\//, '').toLowerCase())
  }
  has(name: string): boolean {
    return this.indexOf(name) !== undefined
  }
  /** Original-case name of a part. */
  canonical(name: string): string | undefined {
    const i = this.indexOf(name)
    return i === undefined ? undefined : this.entries[i]!.name
  }
  bytes(name: string): Uint8Array | undefined {
    const i = this.indexOf(name)
    return i === undefined ? undefined : this.parts.get(i)
  }
  text(name: string): string | undefined {
    const i = this.indexOf(name)
    if (i === undefined) return undefined
    let t = this.texts.get(i)
    if (t === undefined) {
      const b = this.parts.get(i)
      if (!b) return undefined
      t = utf8Decode(b)
      this.texts.set(i, t)
    }
    return t
  }
  require(name: string): string {
    return this.text(name) ?? fail('MISSING_PART', `missing part ${name}`)
  }
  withPrefix(prefix: string): string[] {
    const p = prefix.toLowerCase()
    return this.names.filter((n) => n.toLowerCase().startsWith(p))
  }
  inflatedParts(): [string, Uint8Array][] {
    return [...this.parts.entries()].map(([i, b]) => [this.entries[i]!.name, b])
  }
  rels(part: string): Rel[] {
    const t = this.text(relsPathFor(part))
    return t ? parseRels(t) : []
  }
}

export function parseRels(xml: string): Rel[] {
  return parseDoc(xml).root.childrenNamed('Relationship').map((e) => ({
    id: e.attr('Id') ?? '',
    type: e.attr('Type') ?? '',
    target: e.attr('Target') ?? '',
    external: e.attr('TargetMode') === 'External',
  }))
}

/** `xl/workbook.xml` -> `xl/_rels/workbook.xml.rels`; `` -> `_rels/.rels`. */
export function relsPathFor(part: string): string {
  if (!part) return '_rels/.rels'
  const i = part.lastIndexOf('/')
  return i < 0 ? `_rels/${part}.rels` : `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`
}

function normalize(segs: string[]): string {
  const out: string[] = []
  for (const s of segs) {
    if (!s || s === '.') continue
    if (s === '..') out.pop()
    else out.push(s)
  }
  return out.join('/')
}

/** Resolve a relationship target relative to its source part. */
export function resolveTarget(source: string, target: string): string {
  const t = target.split('#')[0] ?? ''
  if (t.startsWith('/')) return normalize(t.split('/'))
  const i = source.lastIndexOf('/')
  const base = i < 0 ? [] : source.slice(0, i).split('/')
  return normalize([...base, ...t.split('/')])
}

/** Relative target from `source`'s folder to `target`. */
export function relativeTarget(source: string, target: string): string {
  const i = source.lastIndexOf('/')
  const base = i < 0 ? [] : source.slice(0, i).split('/')
  const tgt = target.split('/')
  let common = 0
  while (common < base.length && common < tgt.length - 1 && base[common] === tgt[common]) common++
  return [...Array(base.length - common).fill('..'), ...tgt.slice(common)].join('/')
}

export function relsDoc(pkg: Package, part: string): Doc {
  const t = pkg.text(relsPathFor(part))
  return t ? parseDoc(t) : { prolog: XML_DECL, root: el('Relationships', { xmlns: NS.pkgRel }) }
}

export function nextRelId(doc: Doc): string {
  const used = new Set(doc.root.childrenNamed('Relationship').map((e) => e.attr('Id')))
  for (let n = 1; ; n++) if (!used.has(`rId${n}`)) return `rId${n}`
}

export function addRel(doc: Doc, id: string, type: string, target: string): void {
  doc.root.add(el(doc.root.q('Relationship'), { Id: id, Type: type, Target: target }))
}

export function removeRel(doc: Doc, id: string): void {
  doc.root.children = doc.root.children.filter((c) => !(c instanceof Elem && c.local === 'Relationship' && c.attr('Id') === id))
}

export function ctAddOverride(doc: Doc, part: string, type: string): void {
  const pn = `/${part}`.toLowerCase()
  if (doc.root.childrenNamed('Override').some((e) => e.attr('PartName')?.toLowerCase() === pn)) return
  doc.root.add(el(doc.root.q('Override'), { PartName: `/${part}`, ContentType: type }))
}

export function ctRemoveOverride(doc: Doc, part: string): void {
  const pn = `/${part}`.toLowerCase()
  doc.root.children = doc.root.children.filter((c) => !(c instanceof Elem && c.local === 'Override' && c.attr('PartName')?.toLowerCase() === pn))
}

// --------------------------------------------------------------------- edits

export class Edits {
  readonly replace = new Map<string, Uint8Array>()
  readonly remove = new Set<string>()
  readonly add: [string, Uint8Array][] = []

  constructor(private pkg: Package) {}

  set(name: string, data: Uint8Array | string | Doc): void {
    const bytes = typeof data === 'string' ? new TextEncoder().encode(data) : data instanceof Uint8Array ? data : docToBytes(data)
    const c = this.pkg.canonical(name)
    if (c) {
      this.replace.set(c.toLowerCase(), bytes)
      this.remove.delete(c.toLowerCase())
      return
    }
    const slot = this.add.find(([n]) => n.toLowerCase() === name.toLowerCase())
    if (slot) slot[1] = bytes
    else this.add.push([name, bytes])
  }
  delete(name: string): void {
    this.remove.add(name.toLowerCase())
  }
  get empty(): boolean {
    return !this.replace.size && !this.remove.size && !this.add.length
  }

  /** Write the package. Untouched entries keep their compressed bytes. */
  write(): Uint8Array {
    if (this.empty) return this.pkg.input
    const out: OutEntry[] = []
    for (const e of this.pkg.entries) {
      const lower = e.name.toLowerCase()
      if (this.remove.has(lower)) continue
      const rep = this.replace.get(lower)
      out.push(rep ? { name: e.name, data: rep, time: e.time, date: e.date } : { name: e.name, copy: e })
    }
    for (const [name, data] of this.add) out.push({ name, data })
    return writeZip(out)
  }
}
