/**
 * Public entry of the XLSX <-> Univer bridge. Pure TypeScript, no DOM or Node
 * APIs: the same module runs in the browser (main thread or Web Worker) and in
 * Node (server-side 422 guard), so both apply exactly the same rules.
 */
import { toBridgeError } from './errors'
import { inspectLoaded, type Report } from './inspect'
import { DEFAULT_LIMITS, type Limits } from './limits'
import type { IWorkbookData } from '@univerjs/core'
import { fromUniver as save, type FromUniverOptions } from './from-univer'
import { convert, load } from './to-univer'
import type { DefinedName, IWorkbookData as Snapshot } from './univer-types'

export { inspect, type Report, type Level } from './inspect'
export { BridgeError, type ErrorCode } from './errors'
export type { FromUniverOptions } from './from-univer'
export { DEFAULT_LIMITS, type Limits } from './limits'
export * as formula from './formula'
export type { IWorkbookData } from '@univerjs/core'
export type { DefinedName } from './univer-types'

export interface ToUniverResult {
  data: IWorkbookData
  definedNames: DefinedName[]
  report: Report
}

/** Parse an .xlsx. Throws BridgeError when the file cannot be read safely. */
export function toUniver(xlsx: Uint8Array, limits: Limits = DEFAULT_LIMITS): ToUniverResult {
  try {
    const l = load(xlsx, limits)
    const report = inspectLoaded(l, limits)
    return { ...convert(l), report }
  } catch (e) {
    throw toBridgeError(e)
  }
}

/** Patch `snap` into the original file. Throws BridgeError; never returns a partial file. */
export function fromUniver(original: Uint8Array, snap: IWorkbookData, opts?: FromUniverOptions): Uint8Array {
  return save(original, snap as Snapshot, opts)
}
