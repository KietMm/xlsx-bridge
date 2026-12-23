/**
 * Example: thin adapter for an app that opens files in Univer and saves them
 * through its own API route. Copy and adjust; in your app import from 'xlsx-bridge'.
 */
import { fromUniver, inspect, toUniver, type IWorkbookData, type Report } from '../src'

export type { Report, Level, DefinedName, IWorkbookData } from '../src'
export { BridgeError } from '../src'

const toBytes = (b: ArrayBuffer | Uint8Array): Uint8Array => (b instanceof Uint8Array ? b : new Uint8Array(b))

/** Open a file for the viewer. */
export async function xlsxToUniver(buffer: ArrayBuffer | Uint8Array) {
  return toUniver(toBytes(buffer))
}

/** Save: patches the original file in place, so the original bytes are required. */
export async function univerToXlsx(original: ArrayBuffer | Uint8Array, snapshot: IWorkbookData): Promise<Uint8Array> {
  return fromUniver(toBytes(original), snapshot)
}

/** Reasons the file can only be viewed. */
export function detectUnsupported(buffer: ArrayBuffer | Uint8Array): string[] {
  const r = inspect(toBytes(buffer))
  return Object.entries(r.features)
    .filter(([, l]) => l === 'blocked')
    .map(([k]) => k)
}

/** Server guard: reject with 422 when the file is not editable. */
export function canSave(buffer: ArrayBuffer | Uint8Array): { ok: true; report: Report } | { ok: false; status: 422; report: Report } {
  const report = inspect(toBytes(buffer))
  return report.blocked ? { ok: false, status: 422, report } : { ok: true, report }
}

export { inspect }
