import JSZip from 'jszip'
import type { Workbook } from '../core/workbook.js'
import {
  deserializeWorkbook,
  serializeWorkbook,
  validateSnapshot,
  type ReadableWorkbookSnapshot,
} from '../core/serialize.js'
import { PACKAGE_VERSION } from '../version.js'

/**
 * `.xwbk` ("Extensible Workbook") — ZIP-based native workbook package.
 *
 * Layout:
 *
 *   manifest.json     — kind + version + workbook id + dimensions + checksum
 *   workbook.json     — the WorkbookSnapshot (sheets, cells, formulas, formats)
 *
 * The names `sheets/`, `styles/`, `formulas/`, `tables/`, `history/`,
 * `media/` and `previews/` are reserved for later entries. Unknown entries are
 * ignored on import, so a newer writer's extra content does not break an
 * older reader.
 *
 * Import treats the package as untrusted input. It enforces an input-byte
 * cap, a per-entry inflated-size cap and a whole-package compression-ratio
 * cap while inflating (an oversized entry is refused part-way through, not
 * after it has been fully expanded in memory), verifies the SHA-256 of
 * workbook.json against the manifest, validates the snapshot structure, and
 * caps sheet and cell counts. Every cap is an option with a documented
 * default.
 */

/** Manifest kind string written by this version. */
export const XWBK_MANIFEST_SCHEMA = 'spreadsheet-core.xwbk.manifest' as const
/** Manifest layout version. Version 2 changed only the kind strings. */
export const XWBK_MANIFEST_SCHEMA_VERSION = 2 as const
/**
 * Manifest kind string of version 1 packages, written while the engine was
 * developed inside its first host application. Accepted on import; never
 * written.
 */
export const LEGACY_XWBK_MANIFEST_SCHEMA = 'taskrox.xwbk.manifest' as const
export const LEGACY_XWBK_MANIFEST_SCHEMA_VERSION = 1 as const
export const XWBK_FORMAT_VERSION = '2.0.0'
export const XWBK_GENERATOR = `spreadsheet-core/${PACKAGE_VERSION}`

export type XwbkManifest = {
  schema: typeof XWBK_MANIFEST_SCHEMA | typeof LEGACY_XWBK_MANIFEST_SCHEMA
  schemaVersion: typeof XWBK_MANIFEST_SCHEMA_VERSION | typeof LEGACY_XWBK_MANIFEST_SCHEMA_VERSION
  formatVersion: string
  workbookId: string
  exportedAt: string
  sheetCount: number
  cellCount: number
  checksum: { algo: 'sha256'; value: string }
  generator: string
}

export type XwbkExportOptions = {
  /** Override the generator identifier in the manifest. Default `spreadsheet-core/<version>`. */
  generator?: string
  /** Override the exportedAt timestamp (for byte-reproducible output). Default: now. */
  exportedAt?: string
  /** Compression level 0–9 (matches JSZip). Default 6. */
  compressionLevel?: number
}

export type XwbkImportOptions = {
  /** Maximum input byte length before unzip. Default 25 MiB. */
  maxInputBytes?: number
  /** Maximum inflated bytes for a single entry. Default 50 MiB. */
  maxEntryUncompressedBytes?: number
  /** Maximum ratio of inflated bytes (all entries read) to input bytes. Default 100. */
  maxCompressionRatio?: number
  /** Maximum number of sheets in the imported workbook. Default 100. */
  maxSheets?: number
  /** Maximum aggregate cell count across all sheets. Default 1,000,000. */
  maxCells?: number
}

export const XWBK_IMPORT_DEFAULTS: Readonly<Required<XwbkImportOptions>> = Object.freeze({
  maxInputBytes: 25 * 1024 * 1024,
  maxEntryUncompressedBytes: 50 * 1024 * 1024,
  maxCompressionRatio: 100,
  maxSheets: 100,
  maxCells: 1_000_000,
})

export type XwbkErrorCode =
  | 'INPUT_TOO_LARGE'
  | 'INVALID_ZIP'
  | 'MISSING_MANIFEST'
  | 'INVALID_MANIFEST'
  | 'UNSUPPORTED_SCHEMA'
  | 'UNSUPPORTED_SCHEMA_VERSION'
  | 'MISSING_WORKBOOK'
  | 'MALFORMED_WORKBOOK'
  | 'CHECKSUM_MISMATCH'
  | 'UNCOMPRESSED_TOO_LARGE'
  | 'COMPRESSION_RATIO_TOO_HIGH'
  | 'TOO_MANY_SHEETS'
  | 'TOO_MANY_CELLS'

export class XwbkError extends Error {
  readonly code: XwbkErrorCode
  constructor(code: XwbkErrorCode, message: string) {
    super(`${code}: ${message}`)
    this.name = 'XwbkError'
    this.code = code
  }
}

/**
 * Pack a Workbook into a `.xwbk` ZIP byte stream.
 */
export async function exportWorkbookToXwbk(workbook: Workbook, options: XwbkExportOptions = {}): Promise<Uint8Array> {
  const snapshot = serializeWorkbook(workbook)
  const workbookJson = JSON.stringify(snapshot)
  const workbookBytes = new TextEncoder().encode(workbookJson)
  const checksum = await sha256Hex(workbookBytes)

  const cellCount = snapshot.sheets.reduce((sum, sheet) => sum + sheet.cells.length, 0)
  const manifest: XwbkManifest = {
    schema: XWBK_MANIFEST_SCHEMA,
    schemaVersion: XWBK_MANIFEST_SCHEMA_VERSION,
    formatVersion: XWBK_FORMAT_VERSION,
    workbookId: snapshot.id,
    exportedAt: options.exportedAt ?? new Date().toISOString(),
    sheetCount: snapshot.sheets.length,
    cellCount,
    checksum: { algo: 'sha256', value: checksum },
    generator: options.generator ?? XWBK_GENERATOR,
  }
  const manifestJson = JSON.stringify(manifest)

  const zip = new JSZip()
  zip.file('manifest.json', manifestJson)
  zip.file('workbook.json', workbookJson)

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: options.compressionLevel ?? 6 },
  })
}

/**
 * Unpack and validate a `.xwbk` ZIP byte stream, returning a Workbook.
 * Packages of manifest version 1 and 2 are both accepted.
 *
 * Throws `XwbkError` with a typed `code` on any validation failure.
 */
export async function importWorkbookFromXwbk(input: Uint8Array, options: XwbkImportOptions = {}): Promise<Workbook> {
  const maxInputBytes = options.maxInputBytes ?? XWBK_IMPORT_DEFAULTS.maxInputBytes
  const maxEntryUncompressedBytes = options.maxEntryUncompressedBytes ?? XWBK_IMPORT_DEFAULTS.maxEntryUncompressedBytes
  const maxCompressionRatio = options.maxCompressionRatio ?? XWBK_IMPORT_DEFAULTS.maxCompressionRatio
  const maxSheets = options.maxSheets ?? XWBK_IMPORT_DEFAULTS.maxSheets
  const maxCells = options.maxCells ?? XWBK_IMPORT_DEFAULTS.maxCells

  if (input.byteLength > maxInputBytes) {
    throw new XwbkError('INPUT_TOO_LARGE', `Input is ${input.byteLength} bytes, exceeds cap ${maxInputBytes}`)
  }

  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(input)
  } catch (err) {
    throw new XwbkError('INVALID_ZIP', `Not a valid ZIP archive: ${(err as Error).message}`)
  }

  // Shared across entries: the ratio cap bounds everything inflated from
  // this one input, so splitting a bomb over two entries does not help.
  const budget: InflateBudget = {
    inflated: 0,
    maxTotal: input.byteLength === 0 ? 0 : input.byteLength * maxCompressionRatio,
    maxCompressionRatio,
    inputBytes: input.byteLength,
  }

  const manifestEntry = zip.file('manifest.json')
  if (!manifestEntry) {
    throw new XwbkError('MISSING_MANIFEST', 'Package is missing manifest.json')
  }
  const manifestBytes = await readBoundedEntry(manifestEntry, maxEntryUncompressedBytes, budget, 'manifest.json')
  const manifestText = new TextDecoder().decode(manifestBytes)
  let manifest: XwbkManifest
  try {
    manifest = JSON.parse(manifestText) as XwbkManifest
  } catch (err) {
    throw new XwbkError('INVALID_MANIFEST', `manifest.json is not valid JSON: ${(err as Error).message}`)
  }
  validateManifestShape(manifest)

  const workbookEntry = zip.file('workbook.json')
  if (!workbookEntry) {
    throw new XwbkError('MISSING_WORKBOOK', 'Package is missing workbook.json')
  }
  const workbookBytes = await readBoundedEntry(workbookEntry, maxEntryUncompressedBytes, budget, 'workbook.json')

  const actualChecksum = await sha256Hex(workbookBytes)
  if (actualChecksum !== manifest.checksum.value) {
    throw new XwbkError(
      'CHECKSUM_MISMATCH',
      `workbook.json checksum ${actualChecksum} does not match manifest ${manifest.checksum.value}`,
    )
  }

  const workbookText = new TextDecoder().decode(workbookBytes)
  let snapshot: ReadableWorkbookSnapshot
  try {
    snapshot = JSON.parse(workbookText) as ReadableWorkbookSnapshot
  } catch (err) {
    throw new XwbkError('MALFORMED_WORKBOOK', `workbook.json is not valid JSON: ${(err as Error).message}`)
  }

  try {
    validateSnapshot(snapshot)
  } catch (err) {
    throw new XwbkError('MALFORMED_WORKBOOK', (err as Error).message)
  }

  if (snapshot.sheets.length > maxSheets) {
    throw new XwbkError('TOO_MANY_SHEETS', `Workbook has ${snapshot.sheets.length} sheets, exceeds cap ${maxSheets}`)
  }
  const totalCells = snapshot.sheets.reduce((sum, s) => sum + s.cells.length, 0)
  if (totalCells > maxCells) {
    throw new XwbkError('TOO_MANY_CELLS', `Workbook has ${totalCells} cells, exceeds cap ${maxCells}`)
  }

  return deserializeWorkbook(snapshot)
}

/**
 * JSZip's documented `ZipObject#internalStream` (present throughout JSZip 3.x)
 * is missing from its bundled type declarations, so the slice of it used here
 * is declared locally.
 */
type EntryStream = {
  on(event: 'data', callback: (chunk: Uint8Array) => void): EntryStream
  on(event: 'end', callback: () => void): EntryStream
  on(event: 'error', callback: (error: Error) => void): EntryStream
  pause(): EntryStream
  resume(): EntryStream
}

type StreamableEntry = JSZip.JSZipObject & { internalStream(type: 'uint8array'): EntryStream }

type InflateBudget = {
  inflated: number
  maxTotal: number
  maxCompressionRatio: number
  inputBytes: number
}

/**
 * Inflate one entry while counting bytes, and stop the moment either the
 * per-entry cap or the package ratio budget is exceeded. JSZip inflates in
 * chunks, so the overshoot is bounded by what one compressed chunk expands
 * to; the excess is discarded, never buffered.
 */
function readBoundedEntry(
  entry: JSZip.JSZipObject,
  cap: number,
  budget: InflateBudget,
  label: string,
): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = []
    let entryBytes = 0
    let settled = false
    const stream = (entry as StreamableEntry).internalStream('uint8array')
    const fail = (err: XwbkError): void => {
      settled = true
      stream.pause()
      reject(err)
    }
    stream.on('data', (chunk) => {
      if (settled) return
      entryBytes += chunk.byteLength
      budget.inflated += chunk.byteLength
      if (entryBytes > cap) {
        fail(
          new XwbkError(
            'UNCOMPRESSED_TOO_LARGE',
            `${label} inflates past the ${cap}-byte cap (refused after ${entryBytes} bytes)`,
          ),
        )
        return
      }
      if (budget.inflated > budget.maxTotal) {
        fail(
          new XwbkError(
            'COMPRESSION_RATIO_TOO_HIGH',
            `Package inflates past ${budget.maxCompressionRatio}x its ${budget.inputBytes} input bytes (refused after ${budget.inflated} bytes)`,
          ),
        )
        return
      }
      chunks.push(chunk)
    })
    stream.on('error', (err) => {
      if (settled) return
      settled = true
      reject(new XwbkError('INVALID_ZIP', `${label} could not be decompressed: ${err.message}`))
    })
    stream.on('end', () => {
      if (settled) return
      settled = true
      const out = new Uint8Array(entryBytes)
      let offset = 0
      for (const chunk of chunks) {
        out.set(chunk, offset)
        offset += chunk.byteLength
      }
      resolve(out)
    })
    stream.resume()
  })
}

function validateManifestShape(manifest: XwbkManifest): void {
  if (typeof manifest !== 'object' || manifest === null || Array.isArray(manifest)) {
    throw new XwbkError('INVALID_MANIFEST', 'manifest must be an object')
  }
  const expectedVersion =
    manifest.schema === XWBK_MANIFEST_SCHEMA
      ? XWBK_MANIFEST_SCHEMA_VERSION
      : manifest.schema === LEGACY_XWBK_MANIFEST_SCHEMA
        ? LEGACY_XWBK_MANIFEST_SCHEMA_VERSION
        : null
  if (expectedVersion === null) {
    throw new XwbkError('UNSUPPORTED_SCHEMA', `Unknown manifest schema: ${String(manifest.schema)}`)
  }
  if (manifest.schemaVersion !== expectedVersion) {
    throw new XwbkError(
      'UNSUPPORTED_SCHEMA_VERSION',
      `Unsupported manifest schemaVersion for ${manifest.schema}: ${String(manifest.schemaVersion)}`,
    )
  }
  if (typeof manifest.workbookId !== 'string' || manifest.workbookId.length === 0) {
    throw new XwbkError('INVALID_MANIFEST', 'manifest.workbookId must be a non-empty string')
  }
  if (!manifest.checksum || manifest.checksum.algo !== 'sha256' || typeof manifest.checksum.value !== 'string') {
    throw new XwbkError('INVALID_MANIFEST', 'manifest.checksum must be { algo: "sha256", value: hex string }')
  }
  if (!Number.isInteger(manifest.sheetCount) || manifest.sheetCount < 0) {
    throw new XwbkError('INVALID_MANIFEST', `manifest.sheetCount must be a non-negative integer`)
  }
  if (!Number.isInteger(manifest.cellCount) || manifest.cellCount < 0) {
    throw new XwbkError('INVALID_MANIFEST', `manifest.cellCount must be a non-negative integer`)
  }
}

async function sha256Hex(bytes: Uint8Array): Promise<string> {
  // Web Crypto keeps this module usable in browsers and workers as well as Node.
  const hash = await globalThis.crypto.subtle.digest('SHA-256', bytes as Uint8Array<ArrayBuffer>)
  const view = new Uint8Array(hash)
  let out = ''
  for (let i = 0; i < view.length; i += 1) {
    out += view[i].toString(16).padStart(2, '0')
  }
  return out
}
