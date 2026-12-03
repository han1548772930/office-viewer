import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { FEmbedHostSurface } from '../src/domain/office-embed.ts'
import { readOfficeEmbeddedSheetDrawing } from '../src/domain/office-embedded-anchor.ts'
import { officeEmbedRuntimeFor } from '../src/features/embedding/office-embed-runtime.ts'
import assert from 'node:assert/strict'
import { afterEach, describe, expect, test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { GRID_HEADER_HEIGHT } from '../src/rendering/spreadsheet/layout.ts'
import { loadSheetEmbeddingPreview, sheetEmbeddingPreviewModel, sheetEmbeddingWorksheetContentHeight } from '../src/features/sheet-workbench/sheet-embedding-preview.ts'
import { createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'

function workbook() {
  const model = createBlankWorkbook()
  model.id = 'embedding-height-source'
  const sheet = model.sheets[0]
  sheet.rowCount = 100; sheet.columnCount = 20; sheet.defaultRowHeight = 24; sheet.defaultColumnWidth = 88
  return { model, sheet, height: () => sheetEmbeddingWorksheetContentHeight(model, sheet.id) }
}

test('used worksheet height reads typed sparse cell rows rather than A1 view addresses', () => {
  const { model, sheet, height } = workbook()
  assert.equal(height(), GRID_HEADER_HEIGHT + 24)
  sheet.cells['79:3'] = createCell(79, 3, 'Last author row')
  assert.equal(height(), GRID_HEADER_HEIGHT + 80 * 24)
  assert.equal(sheetEmbeddingWorksheetContentHeight(model, 'missing'), 0)
})

test('worksheet content height follows actual hidden rows and authored row dimensions', () => {
  const { sheet, height } = workbook()
  sheet.cells['79:3'] = createCell(79, 3, 'Last author row')
  sheet.hiddenRows = [20, 21]; sheet.rowHeights = { 79: 60 }
  assert.equal(height(), GRID_HEADER_HEIGHT + 80 * 24 - 48 + 36)
})

test('merged tails and visible affine drawings extend the height without changing source author data', () => {
  const { model, sheet, height } = workbook()
  sheet.mergedRanges = [{ startRow: 10, endRow: 89, startCol: 0, endCol: 2 }]
  assert.equal(height(), GRID_HEADER_HEIGHT + 90 * 24)
  const shape = createSheetShape(sheet.id, { id: 'content-tail', preset: 'rect', width: 100, height: 120 })
  delete shape.placement
  shape.geometry = drawingAffineFromFrame({ left: 40, top: 2400, width: 100, height: 120 })
  sheet.shapes = [shape]
  const original = structuredClone(model)
  assert.equal(height(), GRID_HEADER_HEIGHT + 2520)
  assert.deepEqual(model, original)
  shape.visible = false
  assert.equal(height(), GRID_HEADER_HEIGHT + 90 * 24)
})

const studios = []
afterEach(() => { for (const studio of studios.splice(0)) studio.dispose() })

function previewFixture(external = false) {
  const studio = new OfficeStudio()
  studios.push(studio)
  const hostId = studio.activeWorkbookId, childId = studio.activeDocumentId
  const ref = external
    ? { file: { kind: 'uri', uri: 'fixture://sheet-preview' }, unit: { type: 'doc', selector: 'source' } }
    : { file: { kind: 'self' }, unit: { type: 'doc', selector: childId } }
  const runtime = officeEmbedRuntimeFor(studio)
  const provider = external ? runtime.registerUnitProvider({ registrationId: 'preview-provider',
    match: { fileKinds: ['uri'], uriSchemes: ['fixture'], unitTypes: ['doc'] },
    provider: { ensureUnit: () => ({ unitId: childId, unitType: 1 }) } }) : undefined
  const embed = FOffice.newAPI(studio).createEmbed({ embedId: 'preview-lifecycle',
    host: { unitId: hostId, surface: FEmbedHostSurface.SheetFloating, context: { runtimeMountMode: 'stage2' } },
    content: { ref, unitType: 1 } })
  const shape = studio.getWorkbookModel(hostId).sheets.flatMap(sheet => sheet.shapes ?? [])
    .find(value => value.id === embed.getHostAnchorId())
  const anchor = readOfficeEmbeddedSheetDrawing(shape.metadata)
  const open = (signal = new AbortController().signal) => loadSheetEmbeddingPreview(studio, hostId, anchor, signal)
  return { studio, hostId, childId, runtime, provider, embed, open }
}

describe('Sheets preview readers use the embedding lifecycle', () => {
  test('stage1 shares current author data without mounting a workbench or changing host history', async () => {
    const fixture = previewFixture(), before = fixture.studio.editor.history.captureSavepoint(fixture.hostId)
    const preview = await fixture.open()
    expect(preview.active.value).toBe(true)
    expect(preview.view).toBeUndefined()
    expect(preview.studio).toBe(fixture.studio.authority)
    expect(sheetEmbeddingPreviewModel(preview)).toBe(fixture.studio.getDocumentModel(fixture.childId))
    fixture.studio.commitDocument(fixture.childId, 'edit child', draft => { draft.name = 'Current preview' })
    expect(sheetEmbeddingPreviewModel(preview).name).toBe('Current preview')
    expect(fixture.studio.editor.history.captureSavepoint(fixture.hostId)).toEqual(before)
    expect(fixture.studio.undo('document', fixture.childId)).toBe(true)
    expect(sheetEmbeddingPreviewModel(preview).name).not.toBe('Current preview')
    preview.dispose()
  })

  test('disposing a preview clears its model and keeps another live view and the author unit', async () => {
    const fixture = previewFixture(), preview = await fixture.open()
    const view = await fixture.runtime.acquireView(fixture.hostId, fixture.embed.getId())
    preview.dispose()
    preview.dispose()
    expect(preview.active.value).toBe(false)
    expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
    expect(view.active.value).toBe(true)
    expect(fixture.studio.getDocumentModel(fixture.childId)).toBeDefined()
    view.dispose()
  })

  test.each(['child', 'host'])('%s service read revocation removes preview content and a new permitted load can recover', async target => {
    const fixture = previewFixture(), preview = await fixture.open()
    const targetId = target === 'child' ? fixture.childId : fixture.hostId
    let allowed = true
    const guard = fixture.studio.registerContentReadGuard(targetId, () => { if (!allowed) throw new Error('preview view denied') })
    try {
      allowed = false
      fixture.studio.notifyContentReadPermissionChanged(targetId)
      expect(preview.active.value).toBe(false)
      expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
      expect(fixture.studio.getDocumentModel(fixture.childId)).toBeDefined()
      await expect(fixture.open()).rejects.toThrow('preview view denied')
      allowed = true
      fixture.studio.notifyContentReadPermissionChanged(targetId)
      const recovered = await fixture.open()
      expect(sheetEmbeddingPreviewModel(recovered)).toBe(fixture.studio.getDocumentModel(fixture.childId))
      expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
      recovered.dispose()
    } finally { guard.dispose() }
  })

  test('unregistering a provider revokes its stage1 preview without disposing application owned content', async () => {
    const fixture = previewFixture(true), preview = await fixture.open()
    fixture.provider.dispose()
    expect(preview.active.value).toBe(false)
    expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
    expect(fixture.studio.getDocumentModel(fixture.childId)).toBeDefined()
    await expect(fixture.open()).rejects.toThrow()
  })

  test('removing the host anchor revokes the reader and undo allows a fresh reader', async () => {
    const fixture = previewFixture(), preview = await fixture.open()
    expect(fixture.embed.remove()).toBe(true)
    expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
    expect(fixture.studio.getDocumentModel(fixture.childId)).toBeDefined()
    expect(fixture.studio.undo('workbook', fixture.hostId)).toBe(true)
    const restored = await fixture.open()
    expect(restored.active.value).toBe(true)
    expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
    restored.dispose()
  })

  test('an aborted preview loses access while another reader remains active', async () => {
    const fixture = previewFixture(), controller = new AbortController()
    const preview = await fixture.open(controller.signal), other = await fixture.open()
    controller.abort()
    expect(preview.active.value).toBe(false)
    expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
    expect(sheetEmbeddingPreviewModel(other)).toBe(fixture.studio.getDocumentModel(fixture.childId))
    other.dispose()
  })

  test.each(['child', 'host'])('closing the %s clears the preview instead of retaining an old document object', async target => {
    const fixture = previewFixture(), preview = await fixture.open()
    fixture.studio.disposeUnit(target === 'child' ? fixture.childId : fixture.hostId)
    expect(preview.active.value).toBe(false)
    expect(sheetEmbeddingPreviewModel(preview)).toBeUndefined()
  })

  test('a signal cancelled before loading does not acquire a reader', async () => {
    const fixture = previewFixture(), controller = new AbortController()
    controller.abort(new Error('preview cancelled'))
    await expect(fixture.open(controller.signal)).rejects.toThrow('preview cancelled')
    expect(fixture.runtime.resolvedChild(fixture.hostId, fixture.embed.getId())).toBeUndefined()
    expect(fixture.studio.getDocumentModel(fixture.childId)).toBeDefined()
  })
})
