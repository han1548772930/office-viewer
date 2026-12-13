import assert from 'node:assert/strict'
import { test } from 'vitest'
import type { PdfSnapshot } from '../src/api/pdf-facade.ts'
import type { OfficeServerGrant, OfficeServerPolicy } from '../src/features/collaboration/office-server-protocol.ts'
import { assertOfficePdfPolicyChange } from '../src/features/collaboration/pdf-server-permissions.ts'
import { normalizeAnnotation } from '../src/features/pdf/pdf-annotation-model.ts'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const unitId = 'workplace-pdf', userId = 'reviewer'
const shape: PdfContentObject = { id: 'geometry', basisRotation: 0,
  ...normalizeContentObject({ kind: 'rectangle', bounds: [.1, .1, .3, .3] }) }
const page: PdfPage = { id: 'report', sourceIndex: 0, width: 240, height: 320, rotation: 0, contentObjects: [shape] }
const original: PdfSnapshot = { version: 1, id: unitId, name: 'Report', source: new Blob(['native bytes']),
  pages: [page, { ...page, id: 'summary', sourceIndex: 1, contentObjects: [] }] }

function withPage(change: Partial<PdfPage>): PdfSnapshot {
  return { ...original, pages: [{ ...page, ...change }, original.pages[1]!] }
}

function policy(grants: OfficeServerGrant[], wholeEdit = false): OfficeServerPolicy {
  return { protocolVersion: 1, unitId, generation: 1, ownerUserId: 'owner', grants, canManage: false,
    capabilities: { view: true, edit: wholeEdit, comment: false, copy: false, chat: false, export: false, print: false, manage: false, restore: false } }
}

const pageGrant: OfficeServerGrant = { grantId: 'page-edit', userId, scope: { kind: 'entity', id: page.id }, actions: ['edit'], deny: false }
const denied = { code: 'PERMISSION_DENIED', status: 403 }

test('a PDF page permit honors specific object and native field denies', () => {
  const rights = policy([pageGrant,
    { grantId: 'protect-shape', userId, scope: { kind: 'entity', id: shape.id }, actions: ['edit'], deny: true },
    { grantId: 'protect-field', userId, scope: { kind: 'path', path: [{ kind: 'key', value: 'pages' },
      { kind: 'id', value: page.id }, { kind: 'key', value: 'formValues' }, { kind: 'id', value: 'account' }] }, actions: ['edit'], deny: true },
  ])
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(rights, userId, original, withPage({ rotation: 90 })))
  assert.throws(() => assertOfficePdfPolicyChange(rights, userId, original, withPage({ contentObjects: [{ ...shape, angle: 30 }] })), denied)
  assert.throws(() => assertOfficePdfPolicyChange(rights, userId, original, withPage({ contentObjects: [] })), denied)
  assert.throws(() => assertOfficePdfPolicyChange(rights, userId, original, withPage({
    formValues: [{ fieldId: 'account', value: { kind: 'text', text: 'A denied field' } }],
  })), denied)
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(rights, userId, original, withPage({
    formValues: [{ fieldId: 'contact', value: { kind: 'text', text: 'A permitted field' } }],
  })))
})

test('a scoped PDF commenter writes annotations under Comment permission', () => {
  const note = { id: 'note', rotation: 0 as const, ...normalizeAnnotation({ kind: 'text', bounds: [.1, .15, .25, .3], content: 'Review' }) }
  const next = withPage({ annotations: [note] })
  const scoped = policy([{ ...pageGrant, grantId: 'page-comment', actions: ['comment'] }])
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(scoped, userId, original, next))
  assert.throws(() => assertOfficePdfPolicyChange(policy([pageGrant]), userId, original, next), denied)
  assert.throws(() => assertOfficePdfPolicyChange(scoped, userId, original, withPage({ rotation: 90 })), denied)
})

test('replacing the native PDF requires whole-unit Edit based on blob identity', () => {
  class UnreadSource extends Blob {
    override async arrayBuffer(): Promise<ArrayBuffer> { throw new Error('Permission checks must leave native bytes unread.') }
  }
  const next = { ...original, source: new UnreadSource(['native bytes']) }
  assert.throws(() => assertOfficePdfPolicyChange(policy([pageGrant]), userId, original, next), denied)
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(policy([], true), userId, original, next))
})


test('changing PDF layer order requires both page rights even with unchanged annotation and shape records', () => {
  const note = { id: 'memo', rotation: 0 as const, ...normalizeAnnotation({ kind: 'text', bounds: [.1, .15, .25, .3], content: 'Review' }) }
  const before = withPage({ annotations: [note] })
  const after = withPage({ annotations: [note], elementStack: 'AC' })
  const comment: OfficeServerGrant = { ...pageGrant, grantId: 'comment', actions: ['comment'] }
  for (const [from, to] of [[before, after], [after, before]] as const) {
    assert.throws(() => assertOfficePdfPolicyChange(policy([pageGrant]), userId, from, to), denied)
    assert.throws(() => assertOfficePdfPolicyChange(policy([comment]), userId, from, to), denied)
    assert.doesNotThrow(() => assertOfficePdfPolicyChange(policy([pageGrant, comment]), userId, from, to))
  }
  const withoutPage = { ...before, pages: [before.pages[1]!] }
  assert.throws(() => assertOfficePdfPolicyChange(policy([], true), userId, withoutPage, after), denied)
})

test('stack projection checks surviving identities on delete and undo, even when layer counts match', () => {
  const memo = { id: 'memo', rotation: 0 as const, ...normalizeAnnotation({ kind: 'text', bounds: [.1, .15, .25, .3], content: 'Review' }) }
  const other = { ...memo, id: 'other' }
  const before = withPage({ sourceIndex: null, annotations: [memo, other], elementStack: 'ACA' })
  const fewerNotes = withPage({ sourceIndex: null, annotations: [other] })
  const fewerObjects = withPage({ sourceIndex: null, annotations: [memo, other], contentObjects: [] })
  const comment = policy([{ ...pageGrant, grantId: 'comment', actions: ['comment'] }])
  const edit = policy([pageGrant])
  for (const [candidate, allow, disallow] of [[fewerNotes, comment, edit], [fewerObjects, edit, comment]] as const) {
    assert.doesNotThrow(() => assertOfficePdfPolicyChange(allow, userId, before, candidate))
    assert.doesNotThrow(() => assertOfficePdfPolicyChange(allow, userId, candidate, before))
    assert.throws(() => assertOfficePdfPolicyChange(disallow, userId, before, candidate), denied)
  }
  for (const changed of [withPage({ sourceIndex: null, annotations: [memo] }),
    withPage({ sourceIndex: null, annotations: [other], elementStack: 'AC' }),
    withPage({ sourceIndex: null, annotations: [{ ...memo, id: 'new' }] })]) {
    assert.throws(() => assertOfficePdfPolicyChange(comment, userId, before, changed), denied)
  }
  assert.throws(() => assertOfficePdfPolicyChange(comment, userId,
    withPage({ annotations: [memo, other], elementStack: 'ACA' }), withPage({ annotations: [other] })), denied)
})


test('PDF image stamp creation needs annotation rights plus media rights for a new asset', () => {
  const stamp = { id: 'seal', rotation: 0 as const, ...normalizeAnnotation({ kind: 'stamp', stampName: 'OfficeViewerCustomImage',
    stampImageAssetId: 'picture', bounds: [.1, .15, .25, .3] }) }
  const next: PdfSnapshot = { ...withPage({ annotations: [stamp] }), imageAssets: [{ id: 'picture', format: 'png', blob: new Blob(['fixture']) }] }
  const scoped = { ...pageGrant, grantId: 'page-comment', actions: ['comment'] } as OfficeServerGrant
  assert.throws(() => assertOfficePdfPolicyChange(policy([scoped]), userId, original, next), denied)
  assert.throws(() => assertOfficePdfPolicyChange(policy([], true), userId, original, next), denied)
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(policy([scoped], true), userId, original, next))
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(policy([scoped]), userId, next,
    { ...next, pages: [{ ...page, annotations: [{ ...stamp, content: 'reviewed' }] }, next.pages[1]!] }))
})
