/**
 * `.xwbk` package export/import tests.
 *
 * Covers:
 * - Round-trip identity (workbook → buffer → workbook = byte-identical)
 * - Manifest version/schema gating (rejects wrong schema or schemaVersion)
 * - workbook.json missing / malformed
 * - Checksum mismatch rejection (tamper detection)
 * - Security caps: input-too-large, uncompressed-too-large, ratio-too-high,
 *   too-many-sheets, too-many-cells
 * - Corrupt-package handling (not a ZIP)
 * - Forward-compat (extra unknown files in the ZIP are ignored)
 */

import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { createEmptySheetSizing, createWorkbook, setCell, type Workbook } from '../src/core/workbook.js'
import { serializeWorkbook } from '../src/core/serialize.js'
import {
  exportWorkbookToXwbk,
  importWorkbookFromXwbk,
  XwbkError,
  XWBK_MANIFEST_SCHEMA,
  XWBK_MANIFEST_SCHEMA_VERSION,
  type XwbkManifest,
} from '../src/format/xwbk.js'

function makeWorkbook(): Workbook {
  const wb = createWorkbook({
    id: 'wb-xwbk',
    name: 'XWBK Test',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: 'sheet-1',
    initialSheetName: 'Sheet1',
  })
  setCell(
    wb.sheets[0],
    { row: 0, column: 0 },
    {
      rawValue: '42',
      formula: null,
      computedValue: { kind: 'number', value: 42 },
      displayValue: '42',
      valueType: 'number',
      styleId: null,
      style: null,
      numberFormat: '0.00',
      error: null,
      updatedAt: '2026-06-07T00:00:00.000Z',
    },
  )
  setCell(
    wb.sheets[0],
    { row: 0, column: 1 },
    {
      rawValue: '=A1*2',
      formula: '=A1*2',
      computedValue: { kind: 'number', value: 84 },
      displayValue: '84',
      valueType: 'number',
      styleId: null,
      style: null,
      numberFormat: null,
      error: null,
      updatedAt: '2026-06-07T00:00:00.000Z',
    },
  )
  return wb
}

async function packCustom(
  manifest: unknown,
  workbookJson: string,
  extra?: Record<string, string>,
): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('manifest.json', JSON.stringify(manifest))
  zip.file('workbook.json', workbookJson)
  if (extra) for (const [name, content] of Object.entries(extra)) zip.file(name, content)
  return zip.generateAsync({ type: 'uint8array' })
}

describe('xwbk — round-trip', () => {
  it('exports a workbook and re-imports to byte-identical state', async () => {
    const wb = makeWorkbook()
    const before = serializeWorkbook(wb)
    const buf = await exportWorkbookToXwbk(wb, { exportedAt: '2026-06-07T00:00:00.000Z' })
    expect(buf.byteLength).toBeGreaterThan(0)
    const restored = await importWorkbookFromXwbk(buf)
    const after = serializeWorkbook(restored)
    expect(after).toEqual(before)
  })

  it('preserves cell numberFormat through round-trip', async () => {
    const wb = makeWorkbook()
    const buf = await exportWorkbookToXwbk(wb)
    const restored = await importWorkbookFromXwbk(buf)
    expect(restored.sheets[0].cells.get('0:0')?.numberFormat).toBe('0.00')
    expect(restored.sheets[0].cells.get('0:1')?.numberFormat).toBeNull()
  })

  it('preserves formula text + computed value through round-trip', async () => {
    const wb = makeWorkbook()
    const buf = await exportWorkbookToXwbk(wb)
    const restored = await importWorkbookFromXwbk(buf)
    const b1 = restored.sheets[0].cells.get('0:1')
    expect(b1?.formula).toBe('=A1*2')
    expect(b1?.computedValue).toEqual({ kind: 'number', value: 84 })
  })

  it('manifest carries SHA-256 checksum + dimensions', async () => {
    const wb = makeWorkbook()
    const buf = await exportWorkbookToXwbk(wb)
    const zip = await JSZip.loadAsync(buf)
    const manifestText = await zip.file('manifest.json')!.async('string')
    const manifest = JSON.parse(manifestText) as XwbkManifest
    expect(manifest.schema).toBe(XWBK_MANIFEST_SCHEMA)
    expect(manifest.schemaVersion).toBe(XWBK_MANIFEST_SCHEMA_VERSION)
    expect(manifest.workbookId).toBe('wb-xwbk')
    expect(manifest.sheetCount).toBe(1)
    expect(manifest.cellCount).toBe(2)
    expect(manifest.checksum.algo).toBe('sha256')
    expect(manifest.checksum.value).toMatch(/^[0-9a-f]{64}$/)
  })

  it('forward-compat: extra unknown files in the ZIP are ignored', async () => {
    const wb = makeWorkbook()
    const buf = await exportWorkbookToXwbk(wb)
    const zip = await JSZip.loadAsync(buf)
    zip.file('previews/thumbnail.png', new Uint8Array([1, 2, 3]))
    zip.file('media/note.txt', 'hello')
    const extended = await zip.generateAsync({ type: 'uint8array' })
    const restored = await importWorkbookFromXwbk(extended)
    expect(restored.id).toBe('wb-xwbk')
  })
})

describe('xwbk — manifest validation', () => {
  it('rejects a non-ZIP input', async () => {
    const garbage = new TextEncoder().encode('not a zip')
    await expect(importWorkbookFromXwbk(garbage)).rejects.toMatchObject({ code: 'INVALID_ZIP' })
  })

  it('rejects missing manifest.json', async () => {
    const zip = new JSZip()
    zip.file('workbook.json', '{}')
    const buf = await zip.generateAsync({ type: 'uint8array' })
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'MISSING_MANIFEST' })
  })

  it('rejects an invalid manifest (not JSON)', async () => {
    const zip = new JSZip()
    zip.file('manifest.json', 'not json')
    zip.file('workbook.json', '{}')
    const buf = await zip.generateAsync({ type: 'uint8array' })
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'INVALID_MANIFEST' })
  })

  it('rejects a wrong manifest schema', async () => {
    const wb = makeWorkbook()
    const snap = serializeWorkbook(wb)
    const buf = await packCustom(
      {
        schema: 'evil.format.manifest',
        schemaVersion: 1,
        workbookId: 'wb-xwbk',
        exportedAt: 't',
        sheetCount: 1,
        cellCount: 1,
        checksum: { algo: 'sha256', value: 'x' },
        generator: 'g',
        formatVersion: '1.0.0',
      },
      JSON.stringify(snap),
    )
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'UNSUPPORTED_SCHEMA' })
  })

  it('rejects an unsupported schemaVersion', async () => {
    const wb = makeWorkbook()
    const snap = serializeWorkbook(wb)
    const buf = await packCustom(
      {
        schema: XWBK_MANIFEST_SCHEMA,
        schemaVersion: 99,
        workbookId: 'wb-xwbk',
        exportedAt: 't',
        sheetCount: 1,
        cellCount: 1,
        checksum: { algo: 'sha256', value: 'x' },
        generator: 'g',
        formatVersion: '1.0.0',
      },
      JSON.stringify(snap),
    )
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'UNSUPPORTED_SCHEMA_VERSION' })
  })

  it('rejects a manifest with a missing checksum', async () => {
    const wb = makeWorkbook()
    const snap = serializeWorkbook(wb)
    const buf = await packCustom(
      {
        schema: XWBK_MANIFEST_SCHEMA,
        schemaVersion: XWBK_MANIFEST_SCHEMA_VERSION,
        workbookId: 'wb-xwbk',
        exportedAt: 't',
        sheetCount: 1,
        cellCount: 1,
        generator: 'g',
        formatVersion: '1.0.0',
        // checksum intentionally absent
      },
      JSON.stringify(snap),
    )
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'INVALID_MANIFEST' })
  })
})

describe('xwbk — workbook validation', () => {
  it('rejects missing workbook.json', async () => {
    const zip = new JSZip()
    zip.file(
      'manifest.json',
      JSON.stringify({
        schema: XWBK_MANIFEST_SCHEMA,
        schemaVersion: XWBK_MANIFEST_SCHEMA_VERSION,
        workbookId: 'x',
        exportedAt: 't',
        sheetCount: 0,
        cellCount: 0,
        checksum: { algo: 'sha256', value: 'x' },
        generator: 'g',
        formatVersion: '1.0.0',
      }),
    )
    const buf = await zip.generateAsync({ type: 'uint8array' })
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'MISSING_WORKBOOK' })
  })

  it('rejects a malformed workbook.json (not JSON)', async () => {
    const garbageJson = 'not json'
    // Need the manifest to carry the correct checksum for the garbage payload
    const wbBytes = new TextEncoder().encode(garbageJson)
    const hash = await globalThis.crypto.subtle.digest('SHA-256', wbBytes)
    const checksum = Array.from(new Uint8Array(hash))
      .map((b) => b.toString(16).padStart(2, '0'))
      .join('')
    const buf = await packCustom(
      {
        schema: XWBK_MANIFEST_SCHEMA,
        schemaVersion: XWBK_MANIFEST_SCHEMA_VERSION,
        workbookId: 'wb-xwbk',
        exportedAt: 't',
        sheetCount: 1,
        cellCount: 0,
        checksum: { algo: 'sha256', value: checksum },
        generator: 'g',
        formatVersion: '1.0.0',
      },
      garbageJson,
    )
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'MALFORMED_WORKBOOK' })
  })

  it('rejects a structurally invalid snapshot (validateSnapshot fails)', async () => {
    // Build a workbook snapshot with no sheets — validateSnapshot rejects.
    const badSnap = {
      schema: 'spreadsheet-core.workbook',
      schemaVersion: 2,
      id: 'wb-bad',
      name: 'Bad',
      formatVersion: '1.0.0',
      currentSequence: 0,
      createdAt: 't',
      updatedAt: 't',
      sheets: [],
    }
    const wbJson = JSON.stringify(badSnap)
    const wbBytes = new TextEncoder().encode(wbJson)
    const hash = await globalThis.crypto.subtle.digest('SHA-256', wbBytes)
    const checksum = Array.from(new Uint8Array(hash))
      .map((b) => b.toString(16).padStart(2, '0'))
      .join('')
    const buf = await packCustom(
      {
        schema: XWBK_MANIFEST_SCHEMA,
        schemaVersion: XWBK_MANIFEST_SCHEMA_VERSION,
        workbookId: 'wb-bad',
        exportedAt: 't',
        sheetCount: 0,
        cellCount: 0,
        checksum: { algo: 'sha256', value: checksum },
        generator: 'g',
        formatVersion: '1.0.0',
      },
      wbJson,
    )
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'MALFORMED_WORKBOOK' })
  })
})

describe('xwbk — checksum tamper detection', () => {
  it('rejects a workbook.json whose bytes do not match the manifest checksum', async () => {
    const wb = makeWorkbook()
    const snap = serializeWorkbook(wb)
    const buf = await packCustom(
      {
        schema: XWBK_MANIFEST_SCHEMA,
        schemaVersion: XWBK_MANIFEST_SCHEMA_VERSION,
        workbookId: 'wb-xwbk',
        exportedAt: 't',
        sheetCount: 1,
        cellCount: 2,
        checksum: { algo: 'sha256', value: '00'.repeat(32) }, // wrong
        generator: 'g',
        formatVersion: '1.0.0',
      },
      JSON.stringify(snap),
    )
    await expect(importWorkbookFromXwbk(buf)).rejects.toMatchObject({ code: 'CHECKSUM_MISMATCH' })
  })
})

describe('xwbk — security caps', () => {
  it('rejects an oversized input before unzipping', async () => {
    const wb = makeWorkbook()
    const buf = await exportWorkbookToXwbk(wb)
    await expect(importWorkbookFromXwbk(buf, { maxInputBytes: 100 })).rejects.toMatchObject({
      code: 'INPUT_TOO_LARGE',
    })
  })

  it('rejects an uncompressed entry that exceeds the cap', async () => {
    const wb = makeWorkbook()
    const buf = await exportWorkbookToXwbk(wb)
    // workbook.json for our test is well under 50MB, so use a tiny cap to force the rejection.
    await expect(importWorkbookFromXwbk(buf, { maxEntryUncompressedBytes: 10 })).rejects.toMatchObject({
      code: 'UNCOMPRESSED_TOO_LARGE',
    })
  })

  it('rejects a workbook with too many sheets', async () => {
    const wb = createWorkbook({
      id: 'multi',
      name: 'M',
      createdAt: 't',
      initialSheetId: 'sh-0',
      initialSheetName: 'S0',
    })
    for (let i = 1; i <= 3; i += 1) {
      wb.sheets.push({
        id: `sh-${i}`,
        name: `S${i}`,
        index: i,
        rowCount: 10,
        columnCount: 5,
        ...createEmptySheetSizing(),
        cells: new Map(),
        protectedRanges: [],
      })
    }
    const buf = await exportWorkbookToXwbk(wb)
    await expect(importWorkbookFromXwbk(buf, { maxSheets: 2 })).rejects.toMatchObject({
      code: 'TOO_MANY_SHEETS',
    })
  })

  it('rejects a workbook with too many cells (aggregate)', async () => {
    const wb = makeWorkbook()
    // makeWorkbook has 2 cells; cap of 1 triggers
    const buf = await exportWorkbookToXwbk(wb)
    await expect(importWorkbookFromXwbk(buf, { maxCells: 1 })).rejects.toMatchObject({
      code: 'TOO_MANY_CELLS',
    })
  })
})

describe('xwbk — XwbkError shape', () => {
  it('XwbkError carries a typed `code` field', () => {
    const err = new XwbkError('INVALID_ZIP', 'demo')
    expect(err).toBeInstanceOf(Error)
    expect(err.code).toBe('INVALID_ZIP')
    expect(err.name).toBe('XwbkError')
  })
})
