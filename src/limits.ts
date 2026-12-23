/** Hard limits for untrusted input. */
export interface Limits {
  /** Max uploaded (compressed) size. */
  maxInputBytes: number
  maxEntries: number
  /** Max decompressed size of one part. */
  maxPartBytes: number
  /** Max total decompressed size of all parts we inflate. */
  maxTotalBytes: number
  /** Max uncompressed/compressed ratio for parts above `ratioFloorBytes`. */
  maxRatio: number
  ratioFloorBytes: number
  /** Above this many cells the file is view-only (MAX_EDIT_CELLS); above 4x it is rejected.
   * 500k measured: read ~0.7 s, save ~1.1 s. Raise only with new measurements. */
  maxCells: number
  maxXmlDepth: number
  /**
   * Max characters once every cell gets its own copy of its shared string or
   * shared formula. A tiny file can point thousands of cells at one huge string.
   */
  maxExpandedChars: number
}

export const DEFAULT_LIMITS: Limits = {
  maxInputBytes: 25 * 1024 * 1024,
  maxEntries: 10_000,
  maxPartBytes: 128 * 1024 * 1024,
  maxTotalBytes: 256 * 1024 * 1024,
  maxRatio: 200,
  ratioFloorBytes: 1024 * 1024,
  maxCells: 500_000,
  maxXmlDepth: 256,
  maxExpandedChars: 64 * 1024 * 1024,
}
