import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { OfficeServerPlugin } from '../src/features/collaboration/office-server-plugin.ts'

const options = user => ({
  baseUrl: 'https://office.example.test',
  token: () => 'fixture',
  fetch: async () => Response.json({ protocolVersion: 1, userId: user, displayName: user }),
})

test('the workbench binds the first authenticated user and rejects a different account in the same instance', async () => {
  const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true })
  const alice = new OfficeServerPlugin(studio, options('alice'))
  const bob = new OfficeServerPlugin(studio, options('bob'))
  try {
    assert.equal(studio.currentUserId, 'local-user')
    await alice.signIn()
    assert.equal(studio.currentUserId, 'alice')
    assert.equal(studio.permissionAdminUserId, 'alice')
    await assert.rejects(bob.signIn(), { code: 'AUTH_IDENTITY' })
    assert.equal(studio.currentUserId, 'alice')
  } finally {
    bob.dispose()
    alice.dispose()
    studio.dispose()
  }
})

test('a library host with its own fixed identity cannot bind a different server account', async () => {
  const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true, currentUserId: 'host-user' })
  const actor = new OfficeServerPlugin(studio, options('other'))
  try {
    await assert.rejects(actor.signIn(), { code: 'AUTH_IDENTITY' })
    assert.equal(studio.currentUserId, 'host-user')
  } finally {
    actor.dispose()
    studio.dispose()
  }
})
