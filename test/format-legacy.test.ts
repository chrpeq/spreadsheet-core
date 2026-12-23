/**
 * Version 1 → version 2 compatibility. Version 2 changed only the kind
 * strings of the snapshot and the `.xwbk` manifest; files, snapshots and
 * operation logs written as version 1 must still open, and anything written
 * now must carry the version 2 kinds.
 *
 * `fixtures/legacy-v1.xwbk` was written by the version 1 code before the
 * rename, so it exercises the real byte layout rather than a re-creation.
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  deserializeWorkbook,
  LEGACY_WORKBOOK_SNAPSHOT_SCHEMA,
  LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION,
  SerializeError,
  serializeWorkbook,
  upgradeSnapshot,
  validateSnapshot,
  workbookFromJson,
  WORKBOOK_SNAPSHOT_SCHEMA,
  WORKBOOK_SNAPSHOT_SCHEMA_VERSION,
  type LegacyWorkbookSnapshot,
} from '../src/core/serialize.js'
import { applyOperation, type Operation } from '../src/core/operation.js'
import { createWorkbook, getCell } from '../src/core/workbook.js'
import {
  exportWorkbookToXwbk,
  importWorkbookFromXwbk,
  LEGACY_XWBK_MANIFEST_SCHEMA,
  LEGACY_XWBK_MANIFEST_SCHEMA_VERSION,
  XWBK_FORMAT_VERSION,
  XWBK_GENERATOR,
  XWBK_MANIFEST_SCHEMA,
  XWBK_MANIFEST_SCHEMA_VERSION,
} from '../src/format/xwbk.js'
import { PACKAGE_VERSION } from '../src/version.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const NOW = '2026-06-07T00:00:00.000Z'

function legacyFixture(): Uint8Array {
  return new Uint8Array(readFileSync(join(HERE, 'fixtures/legacy-v1.xwbk')))
}

function legacySnapshot(): LegacyWorkbookSnapshot {
  const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
  const current = serializeWorkbook(wb)
  return { ...current, schema: LEGACY_WORKBOOK_SNAPSHOT_SCHEMA, schemaVersion: LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION }
}

describe('format versions', () => {
  it('writes version 2 kind strings that carry no host-application name', () => {
    expect(WORKBOOK_SNAPSHOT_SCHEMA).toBe('spreadsheet-core.workbook')
    expect(WORKBOOK_SNAPSHOT_SCHEMA_VERSION).toBe(2)
    expect(XWBK_MANIFEST_SCHEMA).toBe('spreadsheet-core.xwbk.manifest')
    expect(XWBK_MANIFEST_SCHEMA_VERSION).toBe(2)
    expect(XWBK_FORMAT_VERSION).toBe('2.0.0')
    expect(LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION).toBe(1)
    expect(LEGACY_XWBK_MANIFEST_SCHEMA_VERSION).toBe(1)
  })

  it('stamps the package version from package.json into the generator tag', () => {
    const pkg = JSON.parse(readFileSync(join(HERE, '../package.json'), 'utf8')) as { version: string }
    expect(PACKAGE_VERSION).toBe(pkg.version)
    expect(XWBK_GENERATOR).toBe(`spreadsheet-core/${pkg.version}`)
  })
})

describe('version 1 snapshots', () => {
  it('validate and deserialise unchanged', () => {
    const snap = legacySnapshot()
    expect(() => validateSnapshot(snap)).not.toThrow()
    const wb = deserializeWorkbook(snap)
    expect(wb.id).toBe('wb1')
    expect(wb.sheets[0].name).toBe('Sheet1')
  })

  it('read through workbookFromJson', () => {
    const wb = workbookFromJson(JSON.stringify(legacySnapshot()))
    expect(wb.id).toBe('wb1')
  })

  it('re-serialise with the version 2 kind', () => {
    const snap = serializeWorkbook(deserializeWorkbook(legacySnapshot()))
    expect(snap.schema).toBe(WORKBOOK_SNAPSHOT_SCHEMA)
    expect(snap.schemaVersion).toBe(WORKBOOK_SNAPSHOT_SCHEMA_VERSION)
  })

  it('upgradeSnapshot changes only the kind and version', () => {
    const legacy = legacySnapshot()
    const upgraded = upgradeSnapshot(legacy)
    expect(upgraded.schema).toBe(WORKBOOK_SNAPSHOT_SCHEMA)
    expect(upgraded.schemaVersion).toBe(WORKBOOK_SNAPSHOT_SCHEMA_VERSION)
    const { schema: _a, schemaVersion: _b, ...legacyBody } = legacy
    const { schema: _c, schemaVersion: _d, ...upgradedBody } = upgraded
    expect(upgradedBody).toEqual(legacyBody)
    const current = serializeWorkbook(deserializeWorkbook(legacy))
    expect(upgradeSnapshot(current)).toBe(current)
  })

  it('reject a kind paired with the other version', () => {
    const legacyKindV2 = { ...legacySnapshot(), schemaVersion: 2 } as unknown as LegacyWorkbookSnapshot
    expect(() => validateSnapshot(legacyKindV2)).toThrow(SerializeError)
    const currentKindV1 = { ...legacySnapshot(), schema: WORKBOOK_SNAPSHOT_SCHEMA } as unknown as LegacyWorkbookSnapshot
    expect(() => validateSnapshot(currentKindV1)).toThrow(SerializeError)
  })

  it('replay inside a RESTORE_SNAPSHOT op from an existing operation log', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Renamed later', createdAt: NOW, initialSheetId: 'sh1' })
    const op = {
      operationId: 'op-1',
      workbookId: 'wb1',
      sequence: 1,
      baseSequence: 0,
      actorId: 'actor-1',
      clientOperationId: 'c-1',
      operationType: 'RESTORE_SNAPSHOT',
      operationVersion: 1,
      payload: { snapshotId: 'snap-1', snapshot: legacySnapshot() },
      createdAt: NOW,
    } as Operation
    applyOperation(wb, op)
    expect(wb.name).toBe('Demo')
    expect(wb.currentSequence).toBe(1)
  })

  it('reject invalid JSON with a typed error', () => {
    expect(() => workbookFromJson('{not json')).toThrow(SerializeError)
  })
})

describe('version 1 .xwbk packages', () => {
  it('the fixture really is a version 1 package', async () => {
    const zip = await JSZip.loadAsync(legacyFixture())
    const manifest = JSON.parse(await zip.file('manifest.json')!.async('string'))
    const workbook = JSON.parse(await zip.file('workbook.json')!.async('string'))
    expect(manifest.schema).toBe(LEGACY_XWBK_MANIFEST_SCHEMA)
    expect(manifest.schemaVersion).toBe(1)
    expect(workbook.schema).toBe(LEGACY_WORKBOOK_SNAPSHOT_SCHEMA)
    expect(workbook.schemaVersion).toBe(1)
  })

  it('import with values, formula and number format intact', async () => {
    const wb = await importWorkbookFromXwbk(legacyFixture())
    expect(wb.id).toBe('wb-legacy')
    expect(wb.name).toBe('Legacy fixture')
    const sheet = wb.sheets[0]
    expect(sheet.name).toBe('Costs')
    expect(getCell(sheet, { row: 1, column: 1 })?.computedValue).toEqual({ kind: 'number', value: 1200.5 })
    const total = getCell(sheet, { row: 3, column: 1 })
    expect(total?.formula).toBe('=SUM(B2:B3)')
    expect(total?.computedValue).toEqual({ kind: 'number', value: 2000 })
    expect(total?.numberFormat).toBe('0.00')
  })

  it('re-export as a version 2 package', async () => {
    const wb = await importWorkbookFromXwbk(legacyFixture())
    const bytes = await exportWorkbookToXwbk(wb, { exportedAt: NOW })
    const zip = await JSZip.loadAsync(bytes)
    const manifest = JSON.parse(await zip.file('manifest.json')!.async('string'))
    const workbook = JSON.parse(await zip.file('workbook.json')!.async('string'))
    expect(manifest.schema).toBe(XWBK_MANIFEST_SCHEMA)
    expect(manifest.schemaVersion).toBe(XWBK_MANIFEST_SCHEMA_VERSION)
    expect(manifest.generator).toBe(XWBK_GENERATOR)
    expect(workbook.schema).toBe(WORKBOOK_SNAPSHOT_SCHEMA)
    const again = await importWorkbookFromXwbk(bytes)
    expect(serializeWorkbook(again)).toEqual(serializeWorkbook(wb))
  })

  it('reject the version 1 manifest kind with a version 2 number', async () => {
    const zip = await JSZip.loadAsync(legacyFixture())
    const manifest = JSON.parse(await zip.file('manifest.json')!.async('string'))
    zip.file('manifest.json', JSON.stringify({ ...manifest, schemaVersion: 2 }))
    const bytes = await zip.generateAsync({ type: 'uint8array' })
    await expect(importWorkbookFromXwbk(bytes)).rejects.toMatchObject({ code: 'UNSUPPORTED_SCHEMA_VERSION' })
  })
})
