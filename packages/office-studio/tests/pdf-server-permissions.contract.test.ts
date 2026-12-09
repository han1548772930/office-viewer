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
    override async arrayBuffer() { throw new Error('Permission checks must leave native bytes unread.') }
  }
  const next = { ...original, source: new UnreadSource(['native bytes']) }
  assert.throws(() => assertOfficePdfPolicyChange(policy([pageGrant]), userId, original, next), denied)
  assert.doesNotThrow(() => assertOfficePdfPolicyChange(policy([], true), userId, original, next))
})
