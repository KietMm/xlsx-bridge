/**
 * Optional Web Worker entry: keeps parsing/saving off the main thread.
 *   new Worker(new URL('xlsx-bridge/worker', import.meta.url), { type: 'module' })
 * Messages: { id, op: 'inspect'|'toUniver'|'fromUniver', bytes, snapshot? }
 * Replies:  { id, ok: true, result } | { id, ok: false, error: { code, message } }
 */
import { toBridgeError } from './errors'
import { fromUniver, inspect, toUniver, type IWorkbookData } from './index'

type Req = { id: number; op: 'inspect' | 'toUniver' | 'fromUniver'; bytes: Uint8Array; snapshot?: IWorkbookData }

const ctx = self as unknown as { onmessage: ((e: MessageEvent<Req>) => void) | null; postMessage: (m: unknown, t?: Transferable[]) => void }

ctx.onmessage = (e) => {
  const { id, op, bytes, snapshot } = e.data
  try {
    if (op === 'inspect') ctx.postMessage({ id, ok: true, result: inspect(bytes) })
    else if (op === 'toUniver') ctx.postMessage({ id, ok: true, result: toUniver(bytes) })
    else {
      const out = fromUniver(bytes, snapshot as IWorkbookData)
      ctx.postMessage({ id, ok: true, result: out }, [out.buffer as ArrayBuffer])
    }
  } catch (err) {
    ctx.postMessage({ id, ok: false, error: toBridgeError(err).toJSON() })
  }
}
