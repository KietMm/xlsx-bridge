/**
 * Minimal zip reader/writer for OPC packages.
 *
 * Reader: central-directory based, never trusts declared sizes when
 * inflating (output is counted while inflating in small steps), rejects
 * unsafe paths, encrypted entries, duplicates and zip64.
 *
 * Writer: untouched entries are copied as their original *compressed* bytes
 * (no re-inflate / re-deflate), so their content stays byte-identical.
 */
import { Inflate, deflateSync } from 'fflate'
import { BridgeError, fail } from './errors'
import type { Limits } from './limits'

export interface ZipEntry {
  name: string
  method: number
  flags: number
  crc: number
  compressedSize: number
  declaredSize: number
  time: number
  date: number
  /** Compressed payload (view into the input). */
  data: Uint8Array
}

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]

const u16 = (b: Uint8Array, o: number) => b[o]! | (b[o + 1]! << 8)
const u32 = (b: Uint8Array, o: number) => (b[o]! | (b[o + 1]! << 8) | (b[o + 2]! << 16) | (b[o + 3]! << 24)) >>> 0

export function isSafePath(name: string): boolean {
  return !(
    !name ||
    name.startsWith('/') ||
    name.includes('\\') ||
    name.includes('\0') ||
    /^[A-Za-z]:/.test(name) ||
    name.split('/').some((s) => s === '..' || s === '.')
  )
}

function classifyNonZip(b: Uint8Array): never {
  if (CFB_MAGIC.every((v, i) => b[i] === v)) {
    // Encrypted OOXML lives in a CFB container with an "EncryptionInfo" stream.
    const needle = Array.from('EncryptionInfo').flatMap((c) => [c.charCodeAt(0), 0])
    outer: for (let i = 0; i + needle.length <= b.length; i++) {
      for (let j = 0; j < needle.length; j++) if (b[i + j] !== needle[j]) continue outer
      fail('ENCRYPTED', 'file is password-protected (encrypted OOXML)')
    }
    fail('LEGACY_XLS', 'legacy .xls (BIFF) files are view-only')
  }
  fail('NOT_ZIP', 'not a zip/OOXML file')
}

export function readZip(input: Uint8Array, limits: Limits): ZipEntry[] {
  if (input.length > limits.maxInputBytes) fail('LIMIT_EXCEEDED', `file larger than ${limits.maxInputBytes} bytes`)
  if (input.length < 22 || input[0] !== 0x50 || input[1] !== 0x4b || input[2] !== 3 || input[3] !== 4) classifyNonZip(input)
  // End of central directory: last 22..65557 bytes.
  let eocd = -1
  for (let i = input.length - 22; i >= Math.max(0, input.length - 65557); i--) {
    if (u32(input, i) === 0x06054b50) {
      eocd = i
      break
    }
  }
  if (eocd < 0) fail('NOT_ZIP', 'zip end-of-central-directory not found')
  const count = u16(input, eocd + 10)
  const cdSize = u32(input, eocd + 12)
  const cdOff = u32(input, eocd + 16)
  if (count === 0xffff || cdOff === 0xffffffff || cdSize === 0xffffffff) fail('UNSUPPORTED_ZIP', 'zip64 archives are not supported')
  if (count > limits.maxEntries) fail('LIMIT_EXCEEDED', `more than ${limits.maxEntries} zip entries`)
  if (cdOff + cdSize > input.length) fail('NOT_ZIP', 'corrupt central directory')
  const out: ZipEntry[] = []
  const seen = new Set<string>()
  let p = cdOff
  for (let n = 0; n < count; n++) {
    if (p + 46 > input.length || u32(input, p) !== 0x02014b50) fail('NOT_ZIP', 'corrupt central directory entry')
    const flags = u16(input, p + 8)
    const method = u16(input, p + 10)
    const time = u16(input, p + 12)
    const date = u16(input, p + 14)
    const crc = u32(input, p + 16)
    const csize = u32(input, p + 20)
    const usize = u32(input, p + 24)
    const nlen = u16(input, p + 28)
    const xlen = u16(input, p + 30)
    const clen = u16(input, p + 32)
    const lho = u32(input, p + 42)
    const name = new TextDecoder().decode(input.subarray(p + 46, p + 46 + nlen))
    p += 46 + nlen + xlen + clen
    if (csize === 0xffffffff || usize === 0xffffffff || lho === 0xffffffff) fail('UNSUPPORTED_ZIP', 'zip64 entries are not supported')
    if (!isSafePath(name)) fail('UNSAFE_PATH', `unsafe path in zip: ${JSON.stringify(name)}`)
    if (flags & 1) fail('ENCRYPTED', 'zip entries are encrypted')
    const lower = name.toLowerCase()
    if (seen.has(lower)) fail('UNSAFE_PATH', `duplicate zip entry ${JSON.stringify(name)}`)
    seen.add(lower)
    if (name.endsWith('/')) continue
    if (method !== 0 && method !== 8) fail('UNSUPPORTED_ZIP', `unsupported compression method ${method} for ${name}`)
    if (lho + 30 > input.length || u32(input, lho) !== 0x04034b50) fail('NOT_ZIP', `bad local header for ${name}`)
    const ds = lho + 30 + u16(input, lho + 26) + u16(input, lho + 28)
    if (ds + csize > input.length) fail('NOT_ZIP', `truncated entry ${name}`)
    out.push({ name, method, flags, crc, compressedSize: csize, declaredSize: usize, time, date, data: input.subarray(ds, ds + csize) })
  }
  return out
}

const STEP = 16 * 1024

/** Inflate an entry with a hard output cap (zip-bomb safe). */
export function inflateEntry(e: ZipEntry, cap: number, limits: Limits): Uint8Array {
  if (e.method === 0) {
    if (e.data.length > cap) fail('LIMIT_EXCEEDED', `${e.name}: decompressed size limit exceeded`)
    return e.data
  }
  const chunks: Uint8Array[] = []
  let total = 0
  const inf = new Inflate((chunk) => {
    total += chunk.length
    if (total > cap) throw new BridgeError('LIMIT_EXCEEDED', `${e.name}: decompressed size limit exceeded (zip bomb?)`)
    chunks.push(chunk)
  })
  try {
    for (let i = 0; i < e.data.length; i += STEP) inf.push(e.data.subarray(i, Math.min(e.data.length, i + STEP)), i + STEP >= e.data.length)
    if (e.data.length === 0) inf.push(new Uint8Array(0), true)
  } catch (err) {
    if (err instanceof BridgeError) throw err
    fail('NOT_ZIP', `${e.name}: corrupt deflate stream`)
  }
  if (total > limits.ratioFloorBytes && total > Math.max(1, e.compressedSize) * limits.maxRatio)
    fail('LIMIT_EXCEEDED', `${e.name}: compression ratio limit exceeded (zip bomb?)`)
  if (chunks.length === 1) return chunks[0]!
  const out = new Uint8Array(total)
  let o = 0
  for (const c of chunks) {
    out.set(c, o)
    o += c.length
  }
  return out
}

// -------------------------------------------------------------------- writer

const CRC_TABLE = (() => {
  const t = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    t[n] = c >>> 0
  }
  return t
})()

export function crc32(b: Uint8Array): number {
  let c = 0xffffffff
  for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]!) & 0xff]! ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

export type OutEntry =
  | { name: string; copy: ZipEntry }
  | { name: string; data: Uint8Array; time?: number; date?: number }

const DOS_DATE_1980 = 0x21

export function writeZip(entries: OutEntry[]): Uint8Array {
  const parts: Uint8Array[] = []
  const central: Uint8Array[] = []
  let offset = 0
  const enc = new TextEncoder()
  for (const e of entries) {
    if (!isSafePath(e.name)) fail('UNSAFE_PATH', `refusing to write ${JSON.stringify(e.name)}`)
    const name = enc.encode(e.name)
    let method: number, crc: number, csize: number, usize: number, payload: Uint8Array, time: number, date: number
    if ('copy' in e) {
      const c = e.copy
      method = c.method
      crc = c.crc
      csize = c.compressedSize
      usize = c.declaredSize
      payload = c.data
      time = c.time
      date = c.date
    } else {
      const comp = e.data.length > 64 ? deflateSync(e.data, { level: 5 }) : e.data
      method = comp === e.data ? 0 : 8
      crc = crc32(e.data)
      csize = comp.length
      usize = e.data.length
      payload = comp
      time = e.time ?? 0
      date = e.date ?? DOS_DATE_1980
    }
    if (offset > 0xfffffff0 || csize > 0xfffffff0) fail('UNSUPPORTED_ZIP', 'output would need zip64')
    const flags = 0x0800 // UTF-8 names
    const lh = new Uint8Array(30 + name.length)
    const lv = new DataView(lh.buffer)
    lv.setUint32(0, 0x04034b50, true)
    lv.setUint16(4, 20, true)
    lv.setUint16(6, flags, true)
    lv.setUint16(8, method, true)
    lv.setUint16(10, time, true)
    lv.setUint16(12, date, true)
    lv.setUint32(14, crc, true)
    lv.setUint32(18, csize, true)
    lv.setUint32(22, usize, true)
    lv.setUint16(26, name.length, true)
    lv.setUint16(28, 0, true)
    lh.set(name, 30)
    const ch = new Uint8Array(46 + name.length)
    const cv = new DataView(ch.buffer)
    cv.setUint32(0, 0x02014b50, true)
    cv.setUint16(4, 20, true)
    cv.setUint16(6, 20, true)
    cv.setUint16(8, flags, true)
    cv.setUint16(10, method, true)
    cv.setUint16(12, time, true)
    cv.setUint16(14, date, true)
    cv.setUint32(16, crc, true)
    cv.setUint32(20, csize, true)
    cv.setUint32(24, usize, true)
    cv.setUint16(28, name.length, true)
    cv.setUint32(42, offset, true)
    ch.set(name, 46)
    parts.push(lh, payload)
    central.push(ch)
    offset += lh.length + payload.length
  }
  const cdSize = central.reduce((a, c) => a + c.length, 0)
  const end = new Uint8Array(22)
  const ev = new DataView(end.buffer)
  ev.setUint32(0, 0x06054b50, true)
  ev.setUint16(8, entries.length, true)
  ev.setUint16(10, entries.length, true)
  ev.setUint32(12, cdSize, true)
  ev.setUint32(16, offset, true)
  const all = new Uint8Array(offset + cdSize + 22)
  let o = 0
  for (const p of [...parts, ...central, end]) {
    all.set(p, o)
    o += p.length
  }
  return all
}
