/**
 * Failure cases a host relies on, exercised through the public paths a host
 * actually calls (`applyOperation`, `importWorkbookFromXwbk`):
 *
 * - A circular reference evaluates to `#CYCLE!` promptly; it never hangs.
 * - A formula asking for an unbounded range is refused promptly.
 * - A `.xwbk` whose workbook.json does not match its manifest checksum is
 *   refused.
 * - A `.xwbk` that inflates past the entry cap or the compression-ratio cap
 *   is refused part-way through inflation, not after full expansion.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { applyOperation, type Operation } from '../src/core/operation.js'
import { serializeWorkbook } from '../src/core/serialize.js'
import { createWorkbook, getCell, type Workbook } from '../src/core/workbook.js'
import { MAX_RANGE_CELLS } from '../src/core/formula/limits.js'
import { exportWorkbookToXwbk, importWorkbookFromXwbk, XWBK_IMPORT_DEFAULTS } from '../src/format/xwbk.js'

const NOW = '2026-06-07T00:00:00.000Z'

function newWorkbook(): Workbook {
  const wb = createWorkbook({
    id: 'wb',
    name: 'Acceptance',
    createdAt: NOW,
    initialSheetId: 'sh1',
    initialSheetName: 'Sheet1',
  })
  applyOperation(wb, {
    operationId: 'op-sheet2',
    workbookId: 'wb',
    sequence: 1,
    baseSequence: 0,
    actorId: 'actor',
    clientOperationId: 'c-sheet2',
    operationType: 'CREATE_SHEET',
    operationVersion: 1,
    payload: { sheetId: 'sh2', name: 'Sheet2' },
    createdAt: NOW,
  } as Operation)
  return wb
}

function set(wb: Workbook, sheetId: string, row: number, column: number, raw: string): void {
  const sequence = wb.currentSequence + 1
  const isFormula = raw.startsWith('=')
  const n = Number(raw)
  applyOperation(wb, {
    operationId: `op-${sequence}`,
    workbookId: wb.id,
    sequence,
    baseSequence: sequence - 1,
    actorId: 'actor',
    clientOperationId: `c-${sequence}`,
    operationType: 'SET_CELL_VALUE',
    operationVersion: 1,
    payload: {
      sheetId,
      address: { row, column },
      rawValue: raw,
      formula: isFormula ? raw : null,
      // Deliberately wrong for formula cells: apply must re-evaluate, not trust it.
      computedValue: isFormula ? { kind: 'number', value: 0 } : { kind: 'number', value: n },
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    },
    createdAt: NOW,
  } as Operation)
}

function valueAt(wb: Workbook, sheetId: string, row: number, column: number) {
  const sheet = wb.sheets.find((s) => s.id === sheetId)!
  return getCell(sheet, { row, column })?.computedValue
}

const CYCLE = { kind: 'error', code: '#CYCLE!' }

describe('circular references', () => {
  it('a self-reference evaluates to #CYCLE!', () => {
    const wb = newWorkbook()
    set(wb, 'sh1', 0, 0, '=A1+1')
    expect(valueAt(wb, 'sh1', 0, 0)).toEqual(CYCLE)
  })

  it('a two-cell loop marks both cells #CYCLE! and dependents inherit the error', () => {
    const wb = newWorkbook()
    set(wb, 'sh1', 0, 0, '=B1+1')
    set(wb, 'sh1', 0, 1, '=A1*2')
    set(wb, 'sh1', 0, 2, '=A1+100')
    expect(valueAt(wb, 'sh1', 0, 0)).toEqual(CYCLE)
    expect(valueAt(wb, 'sh1', 0, 1)).toEqual(CYCLE)
    expect(valueAt(wb, 'sh1', 0, 2)).toMatchObject({ kind: 'error', code: '#CYCLE!' })
  })

  it('a loop through a range argument and across sheets evaluates to #CYCLE!', () => {
    const wb = newWorkbook()
    set(wb, 'sh1', 0, 0, '=SUM(Sheet2!A1:A3)')
    set(wb, 'sh2', 1, 0, '=Sheet1!A1*2')
    expect(valueAt(wb, 'sh1', 0, 0)).toEqual(CYCLE)
    expect(valueAt(wb, 'sh2', 1, 0)).toEqual(CYCLE)
  })

  it('a 1,000-cell chain closed into a loop resolves promptly', () => {
    const wb = newWorkbook()
    const n = 1000
    // A(i) = A(i+1) for i < n, A(n) = A1: one long cycle. "Promptly" is
    // the suite's per-test timeout; a recursive walk would overflow the stack.
    for (let i = 0; i < n - 1; i += 1) {
      wb.sheets[0].cells.set(`${i}:0`, {
        rawValue: `=A${i + 2}`,
        formula: `=A${i + 2}`,
        computedValue: { kind: 'blank' },
        displayValue: null,
        valueType: 'blank',
        styleId: null,
        style: null,
        numberFormat: null,
        error: null,
        updatedAt: NOW,
      })
    }
    set(wb, 'sh1', n - 1, 0, '=A1')
    expect(valueAt(wb, 'sh1', 0, 0)).toEqual(CYCLE)
    expect(valueAt(wb, 'sh1', n - 1, 0)).toEqual(CYCLE)
  })

  it('breaking the loop restores normal values', () => {
    const wb = newWorkbook()
    set(wb, 'sh1', 0, 0, '=B1+1')
    set(wb, 'sh1', 0, 1, '=A1*2')
    set(wb, 'sh1', 0, 1, '5')
    expect(valueAt(wb, 'sh1', 0, 0)).toEqual({ kind: 'number', value: 6 })
  })
})

describe('unbounded ranges', () => {
  it('a range larger than the cell limit evaluates to #NUM! without expanding it', () => {
    const wb = newWorkbook()
    // Expanding the 700-million-cell range would run far past the suite's
    // per-test timeout, so finishing at all shows it was refused up front.
    set(wb, 'sh1', 0, 0, '=SUM(B1:ZZ999999)')
    expect(valueAt(wb, 'sh1', 0, 0)).toMatchObject({ kind: 'error', code: '#NUM!' })
  })

  it('a reference outside the Excel grid evaluates to #REF!', () => {
    const wb = newWorkbook()
    set(wb, 'sh1', 0, 0, '=A1048577+1')
    expect(valueAt(wb, 'sh1', 0, 0)).toMatchObject({ kind: 'error', code: '#REF!' })
  })

  it('a range at the limit still evaluates', () => {
    const wb = newWorkbook()
    set(wb, 'sh1', 0, 1, '7')
    // One full column of the grid is exactly MAX_RANGE_CELLS.
    expect(MAX_RANGE_CELLS).toBe(1_048_576)
    set(wb, 'sh1', 0, 0, '=SUM(B1:B1048576)')
    expect(valueAt(wb, 'sh1', 0, 0)).toEqual({ kind: 'number', value: 7 })
  }, 30_000)
})

async function exportedPackage(): Promise<{ wb: Workbook; bytes: Uint8Array }> {
  const wb = newWorkbook()
  set(wb, 'sh1', 0, 0, '42')
  set(wb, 'sh1', 0, 1, '=A1*2')
  return { wb, bytes: await exportWorkbookToXwbk(wb, { exportedAt: NOW }) }
}

describe('.xwbk checksum', () => {
  it('an untampered package imports', async () => {
    const { wb, bytes } = await exportedPackage()
    expect(serializeWorkbook(await importWorkbookFromXwbk(bytes))).toEqual(serializeWorkbook(wb))
  })

  it('a package whose workbook.json was edited after export is refused', async () => {
    const { bytes } = await exportedPackage()
    const zip = await JSZip.loadAsync(bytes)
    const json = await zip.file('workbook.json')!.async('string')
    const edited = json.replace('"rawValue":"42"', '"rawValue":"43"')
    expect(edited).not.toBe(json)
    zip.file('workbook.json', edited)
    const tampered = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
    await expect(importWorkbookFromXwbk(tampered)).rejects.toMatchObject({
      name: 'XwbkError',
      code: 'CHECKSUM_MISMATCH',
    })
  })

  it('a package whose manifest checksum was edited is refused', async () => {
    const { bytes } = await exportedPackage()
    const zip = await JSZip.loadAsync(bytes)
    const manifest = JSON.parse(await zip.file('manifest.json')!.async('string'))
    manifest.checksum.value = manifest.checksum.value.replace(/^./, (c: string) => (c === '0' ? '1' : '0'))
    zip.file('manifest.json', JSON.stringify(manifest))
    const tampered = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
    await expect(importWorkbookFromXwbk(tampered)).rejects.toMatchObject({ code: 'CHECKSUM_MISMATCH' })
  })
})

/**
 * A package that is valid in every respect except size: workbook.json is a
 * real snapshot followed by `padBytes` of JSON whitespace, and the manifest
 * carries the correct checksum of the padded bytes. Only the inflation caps
 * stand between it and a successful import.
 */
async function bombPackage(padBytes: number): Promise<Uint8Array> {
  const { wb } = await exportedPackage()
  const body = new TextEncoder().encode(JSON.stringify(serializeWorkbook(wb)))
  const padded = new Uint8Array(body.byteLength + padBytes)
  padded.set(body)
  padded.fill(0x20, body.byteLength)
  const digest = new Uint8Array(await globalThis.crypto.subtle.digest('SHA-256', padded))
  const checksum = Array.from(digest, (b) => b.toString(16).padStart(2, '0')).join('')
  const source = await JSZip.loadAsync(await exportWorkbookToXwbk(wb, { exportedAt: NOW }))
  const manifest = JSON.parse(await source.file('manifest.json')!.async('string'))
  manifest.checksum.value = checksum
  const zip = new JSZip()
  zip.file('manifest.json', JSON.stringify(manifest))
  zip.file('workbook.json', padded)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } })
}

function refusedAfter(err: unknown): number {
  const m = /refused after (\d+) bytes/.exec((err as Error).message)
  if (!m) throw new Error(`no byte count in: ${(err as Error).message}`)
  return Number(m[1])
}

describe('.xwbk decompression bombs', () => {
  const PAD = 64 * 1024 * 1024

  it('a small padded package imports when the caps allow it (control)', async () => {
    const bytes = await bombPackage(64 * 1024)
    const wb = await importWorkbookFromXwbk(bytes, { maxCompressionRatio: 10_000 })
    expect(wb.id).toBe('wb')
  })

  it('the default caps refuse a 64 MiB entry from a ~64 KiB package part-way through inflation', async () => {
    const bytes = await bombPackage(PAD)
    expect(bytes.byteLength).toBeLessThan(XWBK_IMPORT_DEFAULTS.maxInputBytes)
    const err = await importWorkbookFromXwbk(bytes).catch((e: unknown) => e)
    expect(err).toMatchObject({ name: 'XwbkError', code: 'COMPRESSION_RATIO_TOO_HIGH' })
    expect(refusedAfter(err)).toBeLessThan(PAD / 2)
  })

  it('the per-entry cap refuses an oversized entry part-way through inflation', async () => {
    const bytes = await bombPackage(PAD)
    const cap = 4 * 1024 * 1024
    const err = await importWorkbookFromXwbk(bytes, {
      maxCompressionRatio: 1_000_000,
      maxEntryUncompressedBytes: cap,
    }).catch((e: unknown) => e)
    expect(err).toMatchObject({ code: 'UNCOMPRESSED_TOO_LARGE' })
    const at = refusedAfter(err)
    expect(at).toBeGreaterThan(cap)
    expect(at).toBeLessThan(PAD / 2)
  })
})
