import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
let server, OfficeStudio, FDocument, domain, model, permission
const studios = new Set(), copy = value => structuredClone(value)
beforeAll(async () => {
  server = await createServer({ configFile: process.cwd() + '/vite.config.ts', root: process.cwd(), cacheDir: 'node_modules/.vite/document-permission-facade',
    optimizeDeps: { noDiscovery: true }, server: { middlewareMode: true, hmr: false, ws: false, watch: null }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  ;[domain, model, permission] = await Promise.all(['domain/model', 'features/document/model/document-model', 'api/document-permission-objects']
    .map(path => server.ssrLoadModule('/packages/office-studio/src/' + path + '.ts')))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })
const paragraph = (id, text = id) => ({ ...model.createParagraph(text), id })
const selection = id => ({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } })
const member = { id: 'collaborator-editor', role: 1, subject: { userID: 'member' } }
function value() {
  return { ...domain.createBlankDocument(), id: 'permission-facade', blocks: [paragraph('a', 'Alpha'), paragraph('tail', 'Tail')],
    metadata: { documentCollaborators: [member] } }
}
function open(input = value(), userId = 'owner') {
  const studio = new OfficeStudio({ document: input, currentUserId: userId, permissionAdminUserId: 'owner' }); studios.add(studio); studio.activateDocument(input.id)
  return { studio, document: new FDocument(studio, input.id) }
}

test('unit and paragraph edit ceilings govern real editor mutations and share administrator history', async () => {
  const { studio, document } = open(), paragraph = document.getParagraph('a'), events = []
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  await paragraph.getPermission().setReadOnly()
  assert.equal(paragraph.getPermission().canEdit(), false); assert.equal(document.getParagraph('tail').getPermission().canEdit(), true)
  assert.throws(() => paragraph.setText('Denied'))
  assert.equal(document.getModel().blocks[0].runs[0].text, 'Alpha')
  assert.equal(studio.editor.history.units[document.id].undo.length, 1); assert.deepEqual(events, ['doc.command.set-permission'])
  assert.equal(document.undo(), true); assert.equal(paragraph.getPermission().canEdit(), true)
  assert.equal(document.redo(), true); assert.equal(paragraph.getPermission().canEdit(), false)
  await paragraph.getPermission().setEditable()
  await document.getPermission().setReadOnly()
  assert.equal(document.getPermission().canEdit(), false); assert.equal(paragraph.getPermission().canEdit(), false)
  assert.throws(() => document.getParagraph('tail').appendText('!'))
  await document.getPermission().setEditable()
  assert.equal(paragraph.getPermission().canEdit(), true)
})

test('unit output/comment points use the existing authority and persist across public save/reopen', async () => {
  const { document } = open()
  for (const action of [3, 5, 6, 8]) await document.getPermission().setPoint(action, false)
  for (const action of [3, 5, 6, 8]) assert.equal(document.getPermission().getPoint(action), false)
  assert.deepEqual(document.getOutputPermissions(), { print: false, export: false })
  assert.throws(() => document.assertCanCopyContent())
  // The model snapshot remains inspectable; normal export command permissions are independent.
  const reopened = open(copy(document.getModel())).document
  for (const action of [3, 5, 6, 8]) assert.equal(reopened.getPermission().getPoint(action), false)
})

test('member policy denies unselected existing users while permitting selected editors and the owner', async () => {
  const { studio, document } = open(), objectId = permission.getDocumentParagraphPermissionObjectId('', 'a')
  const result = await document.getPermission().setObjectPermissions([{ objectId, policy: { edit: 'members', collaborators: [member], strategies: [] } }])
  assert.deepEqual(result, { succeeded: [objectId], failed: [] })
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(open(copy(document.getModel()), 'member').document.getParagraph('a').getPermission().canEdit(), true)
  assert.equal(open(copy(document.getModel()), 'other').document.getParagraph('a').getPermission().canEdit(), false)
  const reopened = open(document.save(), 'member').document
  assert.equal(reopened.getParagraph('a').getPermission().canEdit(), true)
  assert.ok(reopened.getPermissionRules().some(rule => rule.exceptUserIds?.includes('member')))
  await document.getPermission().setObjectPermissions([{ objectId, policy: null }])
  assert.equal(open(copy(document.getModel()), 'other').document.getParagraph('a').getPermission().canEdit(), true)
})

test('object policies cannot clear document or preexisting local denies', async () => {
  const input = value(); input.permissionRules = [{ id: 'local-deny', scope: 'paragraph', targetId: 'a', action: 'edit', effect: 'deny', userIds: [] }]
  const { document } = open(input), objectId = permission.getDocumentParagraphPermissionObjectId('', 'a')
  await document.getPermission().setObjectPermissions([{ objectId, policy: { edit: 'all', collaborators: [], strategies: [] } }])
  assert.equal(document.getParagraph('a').getPermission().canEdit(), false)
  await document.getPermission().setObjectPermissions([{ objectId, policy: null }])
  assert.equal(document.getParagraph('a').getPermission().canEdit(), false)
})

test('invalid batches, foreign members and unauthorized authors leave all policies unchanged', async () => {
  const { studio, document } = open(), id = permission.getDocumentParagraphPermissionObjectId('', 'a'), before = copy(document.getModel())
  for (const changes of [[], [{ objectId: document.id, policy: null }], [{ objectId: id, policy: null }, { objectId: id, policy: null }],
    [{ objectId: id, policy: { edit: 'members', collaborators: [{ id: 'stranger', role: 1 }], strategies: [] } }],
    [{ objectId: id, policy: { edit: 'all', collaborators: [], strategies: [{ action: 3, role: 1 }] } }]]) {
    await assert.rejects(() => document.getPermission().setObjectPermissions(changes))
    assert.deepEqual(document.getModel(), before)
  }
  assert.equal(studio.editor.history.units[document.id].undo.length, 0)
  await assert.rejects(() => open(value(), 'member').document.getPermission().setReadOnly(), /管理员/)
})

test('encoded target IDs retain slash/Unicode identities and reject an incorrect segment before policy creation', async () => {
  const input = value(); input.blocks[0].id = 'a/子%'
  const { document } = open(input), id = permission.getDocumentParagraphPermissionObjectId('', 'a/子%')
  assert.equal(id, 'paragraph//a%2F%E5%AD%90%25')
  await document.getParagraph('a/子%').getPermission().setReadOnly()
  assert.equal(document.getParagraph('a/子%').getPermission().canEdit(), false)
  await assert.rejects(() => document.getPermission().setObjectPermissions([{ objectId: permission.getDocumentParagraphPermissionObjectId('missing', 'a/子%'), policy: null }]))
})

test('section parent restrictions re-resolve for a stable paragraph after its containing section changes', async () => {
  const input = value(); input.blocks.splice(1, 0, { ...paragraph('break', ''), type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous' } })
  const { document } = open(input), handle = document.getParagraph('tail').getPermission()
  await document.getSection(1).getPermission().setReadOnly()
  assert.equal(handle.canEdit(), false); assert.equal(document.getParagraph('a').getPermission().canEdit(), true)
  const before = copy(document.getModel()); assert.throws(() => document.getParagraph('tail').appendText('!')); assert.deepEqual(document.getModel(), before)
})

test('BeforeCommandExecute reentry cannot redirect an asynchronous public permission target', async () => {
  const { studio, document } = open(), before = copy(document.getModel())
  const listener = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.set-permission') event.params.objectId = permission.getDocumentParagraphPermissionObjectId('', 'tail') })
  await assert.rejects(() => document.getParagraph('a').getPermission().setReadOnly(), /参数|改变/)
  assert.deepEqual(document.getModel(), before); listener.dispose()
})
