import { PDF_CANVAS_CONTEXT, PDF_THUMBNAIL_CONTEXT } from '../src/features/pdf/pdf-menu-keys.ts'
import { pdfContextExtensions } from '../src/components/pdf/pdf-context-menu.ts'
import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { pdfRibbonMenuKeys } from '../src/components/pdf/pdf-ribbon-menu-keys.ts'
import { workbenchMenuRegistryFor } from '../src/platform/ribbon/workbench-menu-registry.ts'

test('PDF reference and local paths mount in one group and keep command and editor restrictions after customization', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), menus = workbenchMenuRegistryFor(studio)
  onTestFinished(() => studio.dispose())
  const tabs = pdfRibbonMenuKeys([{ id: 'home', title: 'Start', groups: [{ id: 'pdf-history', items: [
    { id: 'pdf.ui.copy', commandId: 'pdf.ui.copy', type: 'button', title: 'Copy' },
    { id: 'pdf.ui.cut', commandId: 'pdf.ui.cut', type: 'button', title: 'Cut', disabled: true },
  ] }] }, { id: 'table', title: 'Table', contextual: true, groups: [{ id: 'pdf-table-cell', items: [] }] }])
  const current = () => menus.decorateTabs(tabs, pdf.getId())
  const local = menus.append(['ribbon.start', 'ribbon.start.pdf-history'], { id: 'legacy', title: 'Legacy' })
  const standard = menus.append(['ribbon.start', 'ribbon.start.history'], { id: 'public', title: 'Public' })
  const cell = menus.append(['pdf.ribbon.table', 'pdf.table.cell'], { id: 'tools', title: 'Cell tools' })
  const lock = studio.acquireCommandLock(['pdf.ui.copy'], { id: 'policy', message: 'Locked' }, { unitId: pdf.getId() })
  menus.updateMenuConfig({ 'pdf.menu.copy': { title: 'Copy selection', disabled: false }, 'pdf.menu.cut': { disabled: false },
    'pdf.ribbon.table': { title: 'Table tools' }, 'pdf.table.cell': { title: 'Cell' } })
  const result = current()
  expect(result).toHaveLength(2)
  expect(result[0]!.groups).toHaveLength(1)
  expect(result[0]!.groups[0]!.items).toMatchObject([{ id: 'pdf.ui.copy', title: 'Copy selection', disabled: true },
    { id: 'pdf.ui.cut', disabled: true }, { id: 'legacy' }, { id: 'public' }])
  expect(result[1]).toMatchObject({ title: 'Table tools', groups: [{ title: 'Cell', items: [{ id: 'tools' }] }] })
  menus.updateMenuConfig({ 'pdf.menu.copy': { commandId: 'host.custom-copy', disabled: false } })
  expect(current()[0]!.groups[0]!.items[0]).toMatchObject({ commandId: 'host.custom-copy', disabled: true })
  local.dispose(); standard.dispose(); cell.dispose(); lock.dispose()
  expect(current()[0]!.groups[0]!.items).toMatchObject([{ disabled: false }, { disabled: true }])
  expect(current()[1]!.groups[0]!.items).toHaveLength(0)
})


test('PDF text menu aliases merge fields without clearing a restriction or changing execution IDs', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), menus = workbenchMenuRegistryFor(studio)
  onTestFinished(() => studio.dispose())
  const tabs = pdfRibbonMenuKeys([{ id: 'text', title: 'Text', groups: [{ id: 'pdf-text-font', items: [
    { id: 'pdf.ui.text-bold', title: 'Bold', type: 'button', commandId: 'pdf.ui.text-bold' },
  ] }] }])
  menus.updateMenuConfig({ 'pdf.ui.text-bold': { disabled: true, tooltip: 'Author only' },
    'doc.command.set-inline-format-bold': { title: 'Strong', disabled: false } })
  const current = () => menus.decorateTabs(tabs, pdf.getId())[0]!.groups[0]!.items[0]
  expect(current()).toMatchObject({ disabled: true, tooltip: 'Author only', title: 'Strong', commandId: 'pdf.ui.text-bold' })
  menus.updateMenuConfig({ 'pdf.ui.text-bold': { disabled: false } })
  expect(current()?.disabled).toBe(false)
})

test('PDF context aliases share generic positions once, isolate thumbnail mounts and reject disabled descendants', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), menus = workbenchMenuRegistryFor(studio)
  onTestFinished(() => studio.dispose())
  menus.append('contextMenu.quick', { id: 'common', title: 'Common' })
  menus.append(['contextMenu.drawing', 'contextMenu.quick'], { id: 'legacy', title: 'Legacy' })
  const canvas = menus.append(['contextMenu', PDF_CANVAS_CONTEXT, 'contextMenu.quick'], { id: 'canvas', title: 'Canvas' })
  menus.append([PDF_THUMBNAIL_CONTEXT, 'contextMenu.layout'], { id: 'rail', title: 'Page', groups: [[{ id: 'nested', title: 'Move' }]] })
  const drawings = () => menus.contextGroups('contextMenu.drawing', pdf.getId(), [PDF_CANVAS_CONTEXT]).flatMap(group => group.items.map(i => i.id))
  const rail = () => pdfContextExtensions(menus.contextGroups(PDF_THUMBNAIL_CONTEXT, pdf.getId()).flatMap(group => group.items))
  expect(drawings()).toEqual(['common', 'legacy', 'canvas'])
  expect([...rail().actions.values()].map(item => item.id)).toEqual(['common', 'nested'])
  menus.updateMenuConfig({ rail: { disabled: true } })
  expect([...rail().actions.values()].map(item => item.id)).toEqual(['common'])
  canvas.dispose()
  expect(drawings()).toEqual(['common', 'legacy'])
})
