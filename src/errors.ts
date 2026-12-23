/** Structured errors. Every failure inside the bridge is a BridgeError. */
export type ErrorCode =
  | 'NOT_ZIP'
  | 'ENCRYPTED'
  | 'LEGACY_XLS'
  | 'LIMIT_EXCEEDED'
  | 'UNSAFE_PATH'
  | 'XML_DTD'
  | 'XML_MALFORMED'
  | 'MISSING_PART'
  | 'STRICT_OOXML'
  | 'UNSUPPORTED_ZIP'
  | 'BLOCKED'
  | 'STRUCTURE_LOCKED'
  | 'PROTECTED_CELL'
  | 'INVALID_SNAPSHOT'
  | 'INTERNAL'

export class BridgeError extends Error {
  readonly code: ErrorCode
  constructor(code: ErrorCode, message: string) {
    super(message)
    this.name = 'BridgeError'
    this.code = code
  }
  toJSON(): { code: ErrorCode; message: string } {
    return { code: this.code, message: this.message }
  }
}

export function fail(code: ErrorCode, message: string): never {
  throw new BridgeError(code, message)
}

/** Normalise anything thrown into a BridgeError (never leak raw exceptions). */
export function toBridgeError(e: unknown): BridgeError {
  if (e instanceof BridgeError) return e
  if (e instanceof RangeError) return new BridgeError('LIMIT_EXCEEDED', e.message)
  return new BridgeError('INTERNAL', e instanceof Error ? e.message : String(e))
}
