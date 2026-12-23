/**
 * Minimal, safe XML layer.
 *
 * - Hand-written tokenizer: no DTD support at all. `<!DOCTYPE` is rejected,
 *   so there is no XXE and no entity-expansion attack ("billion laughs").
 *   Only the five predefined entities and numeric character references are
 *   decoded; any other `&name;` is an error.
 * - Every event carries string offsets, so callers can copy untouched markup
 *   verbatim (patch-in-place).
 * - A tiny DOM (`Elem`) is used for small parts we rewrite.
 */
import { BridgeError, fail } from './errors'
import { DEFAULT_LIMITS } from './limits'

export type Attrs = [string, string][]

export type XmlEvent =
  | { kind: 'start'; name: string; attrs: Attrs; selfClosing: boolean; start: number; end: number }
  | { kind: 'end'; name: string; start: number; end: number }
  | { kind: 'text'; text: string; start: number; end: number }
  | { kind: 'cdata'; text: string; start: number; end: number }
  | { kind: 'other'; start: number; end: number }

const decoder = new TextDecoder('utf-8', { ignoreBOM: true })
const encoder = new TextEncoder()
export const utf8Decode = (b: Uint8Array): string => decoder.decode(b)
export const utf8Encode = (s: string): Uint8Array => encoder.encode(s)

const malformed = (msg: string, pos: number): never => fail('XML_MALFORMED', `${msg} at offset ${pos}`)

export function decodeEntities(s: string, pos = 0): string {
  if (s.indexOf('&') < 0) return s
  return s.replace(/&([^;&\s]{0,16});?/g, (m, body: string) => {
    if (!m.endsWith(';')) return malformed('bare "&"', pos)
    switch (body) {
      case 'amp':
        return '&'
      case 'lt':
        return '<'
      case 'gt':
        return '>'
      case 'quot':
        return '"'
      case 'apos':
        return "'"
    }
    if (body.startsWith('#')) {
      const hex = body[1] === 'x' || body[1] === 'X'
      const n = hex ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10)
      if (!Number.isFinite(n) || n < 0 || n > 0x10ffff) return malformed('bad character reference', pos)
      return String.fromCodePoint(n)
    }
    return fail('XML_MALFORMED', `undefined entity &${body}; (entities are not supported)`)
  })
}

const isNameChar = (c: number) =>
  c > 0x7f || (c >= 48 && c <= 57) || (c >= 65 && c <= 90) || (c >= 97 && c <= 122) || c === 95 || c === 58 || c === 45 || c === 46

export class XmlScanner {
  pos = 0
  private depth = 0
  private stack: string[] = []
  constructor(readonly src: string) {}

  /** Next event, or null at end of input. */
  next(): XmlEvent | null {
    const s = this.src
    const start = this.pos
    if (start >= s.length) {
      if (this.stack.length) malformed(`unclosed <${this.stack[this.stack.length - 1]}>`, start)
      return null
    }
    if (s.charCodeAt(start) !== 60 /* < */) {
      let lt = s.indexOf('<', start)
      if (lt < 0) lt = s.length
      this.pos = lt
      return { kind: 'text', text: decodeEntities(s.slice(start, lt), start), start, end: lt }
    }
    const c1 = s.charCodeAt(start + 1)
    if (c1 === 63 /* ? */) {
      const e = s.indexOf('?>', start + 2)
      if (e < 0) malformed('unterminated processing instruction', start)
      this.pos = e + 2
      return { kind: 'other', start, end: this.pos }
    }
    if (c1 === 33 /* ! */) {
      if (s.startsWith('<!--', start)) {
        const e = s.indexOf('-->', start + 4)
        if (e < 0) malformed('unterminated comment', start)
        this.pos = e + 3
        return { kind: 'other', start, end: this.pos }
      }
      if (s.startsWith('<![CDATA[', start)) {
        const e = s.indexOf(']]>', start + 9)
        if (e < 0) malformed('unterminated CDATA', start)
        this.pos = e + 3
        return { kind: 'cdata', text: s.slice(start + 9, e), start, end: this.pos }
      }
      if (s.slice(start, start + 9).toUpperCase() === '<!DOCTYPE') fail('XML_DTD', 'DOCTYPE is not allowed')
      return malformed('unexpected markup declaration', start)
    }
    if (c1 === 47 /* / */) {
      const e = s.indexOf('>', start + 2)
      if (e < 0) malformed('unterminated end tag', start)
      const name = s.slice(start + 2, e).trim()
      const open = this.stack.pop()
      if (open !== name) malformed(`mismatched </${name}> (expected </${open ?? ''}>)`, start)
      this.depth--
      this.pos = e + 1
      return { kind: 'end', name, start, end: this.pos }
    }
    // start tag
    let i = start + 1
    while (i < s.length && isNameChar(s.charCodeAt(i))) i++
    const name = s.slice(start + 1, i)
    if (!name) malformed('empty tag name', start)
    const attrs: Attrs = []
    for (;;) {
      while (i < s.length && s.charCodeAt(i) <= 32) i++
      const c = s.charCodeAt(i)
      if (Number.isNaN(c)) malformed('unterminated start tag', start)
      if (c === 62 /* > */) {
        this.pos = i + 1
        this.push(name, start)
        return { kind: 'start', name, attrs, selfClosing: false, start, end: this.pos }
      }
      if (c === 47 /* / */ && s.charCodeAt(i + 1) === 62) {
        this.pos = i + 2
        return { kind: 'start', name, attrs, selfClosing: true, start, end: this.pos }
      }
      const ns = i
      while (i < s.length && isNameChar(s.charCodeAt(i))) i++
      const an = s.slice(ns, i)
      if (!an) malformed('bad attribute', i)
      while (i < s.length && s.charCodeAt(i) <= 32) i++
      if (s.charCodeAt(i) !== 61 /* = */) malformed('attribute without value', i)
      i++
      while (i < s.length && s.charCodeAt(i) <= 32) i++
      const q = s[i]
      if (q !== '"' && q !== "'") malformed('unquoted attribute', i)
      const ve = s.indexOf(q as string, i + 1)
      if (ve < 0) malformed('unterminated attribute', i)
      const raw = s.slice(i + 1, ve)
      if (raw.indexOf('<') >= 0) malformed('"<" in attribute value', i)
      attrs.push([an, decodeEntities(raw, i)])
      i = ve + 1
    }
  }

  private push(name: string, at: number) {
    this.stack.push(name)
    if (++this.depth > DEFAULT_LIMITS.maxXmlDepth) fail('LIMIT_EXCEEDED', `XML nesting deeper than ${DEFAULT_LIMITS.maxXmlDepth} at ${at}`)
  }

  /** After a non-self-closing start event: skip to its end. Returns end offset. */
  skipElement(): number {
    const target = this.stack.length - 1
    for (;;) {
      const ev = this.next()
      if (!ev) return malformed('unexpected end of document', this.pos)
      if (ev.kind === 'end' && this.stack.length === target) return ev.end
    }
  }

  /** Collect text content up to the end of the current element. */
  readText(): string {
    const target = this.stack.length - 1
    let out = ''
    for (;;) {
      const ev = this.next()
      if (!ev) return malformed('unexpected end of document', this.pos)
      if (ev.kind === 'text' || ev.kind === 'cdata') out += ev.text
      else if (ev.kind === 'end' && this.stack.length === target) return out
    }
  }
}

export const localName = (name: string): string => {
  const i = name.indexOf(':')
  return i < 0 ? name : name.slice(i + 1)
}

export function getAttr(attrs: Attrs, key: string): string | undefined {
  for (const [k, v] of attrs) if (k === key) return v
  if (key.includes(':')) return undefined
  for (const [k, v] of attrs) if (!k.startsWith('xmlns') && localName(k) === key) return v
  return undefined
}

export function setAttr(attrs: Attrs, key: string, value: string): void {
  const slot = attrs.find(([k]) => k === key)
  if (slot) slot[1] = value
  else attrs.push([key, value])
}

export function removeAttr(attrs: Attrs, key: string): void {
  for (let i = attrs.length - 1; i >= 0; i--) if (attrs[i]![0] === key) attrs.splice(i, 1)
}

// ------------------------------------------------------------------ escaping

export const escapeText = (s: string): string => s.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'))

export const escapeAttr = (s: string): string =>
  s.replace(/[&<>"\n\r\t]/g, (c) =>
    c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : c === '"' ? '&quot;' : `&#${c.charCodeAt(0)};`,
  )

/**
 * ST_Xstring encoding (ECMA-376 Part 1 §22.9.2.19): characters XML 1.0
 * cannot carry become `_xHHHH_`; a literal `_xHHHH_` is protected as
 * `_x005F_xHHHH_`.
 */
export function encodeXstring(s: string): string {
  return s
    .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`)
}

export function decodeXstring(s: string): string {
  if (s.indexOf('_x') < 0) return s
  return s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)))
}

// ----------------------------------------------------------------------- DOM

export type Node = Elem | string | { raw: string }

export class Elem {
  constructor(
    public name: string,
    public attrs: Attrs = [],
    public children: Node[] = [],
  ) {}

  get local(): string {
    return localName(this.name)
  }
  get prefix(): string | undefined {
    const i = this.name.indexOf(':')
    return i < 0 ? undefined : this.name.slice(0, i)
  }
  /** Qualify a local name with this element's prefix. */
  q(local: string): string {
    const p = this.prefix
    return p ? `${p}:${local}` : local
  }
  attr(k: string): string | undefined {
    return getAttr(this.attrs, k)
  }
  set(k: string, v: string | number): this {
    setAttr(this.attrs, k, String(v))
    return this
  }
  unset(k: string): this {
    removeAttr(this.attrs, k)
    return this
  }
  elems(): Elem[] {
    return this.children.filter((c): c is Elem => c instanceof Elem)
  }
  child(local: string): Elem | undefined {
    for (const c of this.children) if (c instanceof Elem && c.local === local) return c
    return undefined
  }
  childrenNamed(local: string): Elem[] {
    return this.elems().filter((e) => e.local === local)
  }
  removeChildren(local: string): void {
    this.children = this.children.filter((c) => !(c instanceof Elem && c.local === local))
  }
  add(e: Elem): Elem {
    this.children.push(e)
    return e
  }
  text(): string {
    let s = ''
    for (const c of this.children) {
      if (typeof c === 'string') s += c
      else if (c instanceof Elem) s += c.text()
    }
    return s
  }
  clone(): Elem {
    return new Elem(
      this.name,
      this.attrs.map(([k, v]) => [k, v] as [string, string]),
      this.children.map((c) => (c instanceof Elem ? c.clone() : typeof c === 'string' ? c : { raw: c.raw })),
    )
  }
  toXml(): string {
    let s = `<${this.name}`
    for (const [k, v] of this.attrs) s += ` ${k}="${escapeAttr(v)}"`
    if (!this.children.length) return s + '/>'
    s += '>'
    for (const c of this.children) s += typeof c === 'string' ? escapeText(c) : c instanceof Elem ? c.toXml() : c.raw
    return `${s}</${this.name}>`
  }
}

export const el = (name: string, attrs: Record<string, string | number | undefined> = {}, children: Node[] = []): Elem =>
  new Elem(
    name,
    Object.entries(attrs)
      .filter(([, v]) => v !== undefined)
      .map(([k, v]) => [k, String(v)] as [string, string]),
    children,
  )

export interface Doc {
  /** Everything before the root element, verbatim. */
  prolog: string
  root: Elem
}

export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

export function parseDoc(input: string | Uint8Array): Doc {
  const src = typeof input === 'string' ? input : utf8Decode(input)
  const sc = new XmlScanner(src)
  const stack: Elem[] = []
  let prolog = ''
  let root: Elem | undefined
  for (let ev = sc.next(); ev; ev = sc.next()) {
    const parent = stack[stack.length - 1]
    switch (ev.kind) {
      case 'start': {
        const e = new Elem(ev.name, ev.attrs)
        if (parent) parent.children.push(e)
        else if (root) malformed('multiple root elements', ev.start)
        else root = e
        if (!ev.selfClosing) stack.push(e)
        break
      }
      case 'end':
        stack.pop()
        break
      case 'text':
        if (parent) parent.children.push(ev.text)
        else if (!root) prolog += src.slice(ev.start, ev.end)
        break
      case 'cdata':
      case 'other':
        if (parent) parent.children.push({ raw: src.slice(ev.start, ev.end) })
        else if (!root) prolog += src.slice(ev.start, ev.end)
        break
    }
  }
  if (!root) return fail('XML_MALFORMED', 'no root element')
  return { prolog, root }
}

export const docToBytes = (d: Doc): Uint8Array => utf8Encode(d.prolog + d.root.toXml())

/** Validate a part we never otherwise parse (rejects DTDs, malformed XML). */
export function assertSafeXml(b: Uint8Array): void {
  const sc = new XmlScanner(utf8Decode(b))
  while (sc.next());
}

export { BridgeError }
