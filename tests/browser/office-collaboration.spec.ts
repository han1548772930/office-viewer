import { execFile, spawn, type ChildProcess } from 'node:child_process'
import { once } from 'node:events'
import { mkdtemp, rm } from 'node:fs/promises'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { expect, test, type Page } from '@playwright/test'
import type { FOffice, OfficeServerPlugin, OfficeStudio } from '../../packages/office-studio/src/index'

type Library = typeof import('../../packages/office-studio/src/index')
type Client = { studio: OfficeStudio; plugin: OfficeServerPlugin; api: FOffice; unit: string }
type TestWindow = Window & { officeCollaborationClient?: Client }
const run = promisify(execFile)
const workspace = fileURLToPath(new URL('../..', import.meta.url))
const sourcePath = fileURLToPath(new URL('../../packages/office-studio/src/index.ts', import.meta.url))
const modulePath = '/@fs' + (sourcePath.startsWith('/') ? '' : '/') + sourcePath.replaceAll('\\', '/')

async function executable(): Promise<string> {
  const { stdout } = await run('cargo', [
    'build', '--locked', '--manifest-path', join(workspace, 'services', 'office-server', 'Cargo.toml'),
    '--bin', 'office-server', '--message-format', 'json',
  ], { cwd: workspace, maxBuffer: 32 * 1024 * 1024, timeout: 300_000 })
  const binary = stdout.trim().split(/\r?\n/).map(line => JSON.parse(line) as {
    reason: string; target?: { name: string }; executable?: string
  })
    .find(message => message.reason === 'compiler-artifact' && message.target?.name === 'office-server' && message.executable)?.executable
  if (!binary) throw new Error('Cargo did not produce the Office Server executable')
  return binary
}

async function unusedPort(): Promise<number> {
  const socket = createServer()
  socket.listen({ host: '127.0.0.1', port: 0 })
  await once(socket, 'listening')
  const address = socket.address()
  await new Promise<void>((resolve, reject) => socket.close(error => error ? reject(error) : resolve()))
  if (!address || typeof address === 'string') throw new Error('No loopback port for the Office Server fixture')
  return address.port
}

async function finish(child: ChildProcess | undefined): Promise<void> {
  if (!child || child.exitCode !== null || child.signalCode !== null) return
  const completed = once(child, 'exit')
  child.kill()
  await completed
}

async function memberToken(binary: string, env: NodeJS.ProcessEnv, user: string): Promise<string> {
  const { stdout } = await run(binary, ['identity', 'create', user, user], { env, timeout: 10_000 })
  const result: { token?: unknown } = JSON.parse(stdout)
  if (typeof result.token !== 'string') throw new Error('Office Server did not create the test identity')
  return result.token
}

async function openBrowserClient(page: Page, baseURL: string, token: string, userId: string, unit?: string): Promise<string> {
  await page.goto('/')
  return page.evaluate(async ({ modulePath, baseURL, token, userId, unit }) => {
    const { FOffice, OfficeServerPlugin, OfficeStudio } = await import(modulePath) as Library
    const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true })
    const plugin = new OfficeServerPlugin(studio, { baseUrl: baseURL, token: () => token })
    await plugin.signIn()
    if (studio.currentUserId !== userId) throw new Error('Unexpected identity returned by the fixture service')
    const unitId = unit ?? studio.activeWorkbookId
    if (unit) await plugin.open(unit)
    else await plugin.connect(unitId, { create: true })
    const api = FOffice.newAPI(studio)
    ;(window as TestWindow).officeCollaborationClient = { studio, plugin, api, unit: unitId }
    return unitId
  }, { modulePath, baseURL, token, userId, unit })
}

async function editCell(page: Page, address: string, value: string): Promise<void> {
  await page.evaluate(({ address, value }) => {
    const { api, unit } = (window as TestWindow).officeCollaborationClient!
    api.getWorkbook(unit)!.getActiveSheet()!.getRange(address).setValue(value)
  }, { address, value })
}

async function compareCells(page: Page): Promise<[unknown, unknown]> {
  return page.evaluate(() => {
    const { api, unit } = (window as TestWindow).officeCollaborationClient!
    const worksheet = api.getWorkbook(unit)!.getActiveSheet()!
    return [worksheet.getRange('A1').getValue(), worksheet.getRange('C4').getValue()]
  })
}

test('two authenticated browser clients rebase offline cells through a row insert and recover history after restart', async ({ browser, baseURL, request }) => {
  test.setTimeout(420_000)
  const binary = await executable()
  const directory = await mkdtemp(join(tmpdir(), 'office-server-browser-'))
  const host = '127.0.0.1:' + await unusedPort()
  const serviceURL = 'http://' + host
  const env = { ...process.env, OFFICE_SERVER_BIND: host, OFFICE_SERVER_DATA_DIR: directory, OFFICE_SERVER_ORIGIN: new URL(baseURL!).origin }
  const ownerContext = await browser.newContext({ baseURL })
  const memberContext = await browser.newContext({ baseURL })
  let server: ChildProcess | undefined
  async function start(): Promise<void> {
    server = spawn(binary, [], { env, stdio: 'ignore', windowsHide: true })
    await once(server, 'spawn')
    await expect.poll(async () => {
      try { return (await request.get(serviceURL + '/health', { timeout: 2_000 })).ok() }
      catch { return false }
    }, { timeout: 15_000 }).toBe(true)
  }
  try {
    const ownerToken = await memberToken(binary, env, 'fixture-owner')
    const collaboratorToken = await memberToken(binary, env, 'fixture-collaborator')
    await start()
    const owner = await ownerContext.newPage(), collaborator = await memberContext.newPage()
    const unit = await openBrowserClient(owner, serviceURL, ownerToken, 'fixture-owner')
    await owner.evaluate(async () => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.replacePermissions(unit, plugin.policy(unit)!.generation, [{
        grantId: 'edit-and-comment', userId: 'fixture-collaborator', scope: { kind: 'unit' },
        actions: ['view', 'edit', 'comment', 'chat'], deny: false,
      }])
    })
    await openBrowserClient(collaborator, serviceURL, collaboratorToken, 'fixture-collaborator', unit)
    // Chat has its own durable stream. Unicode segmentation and event delivery
    // must not create content revisions or entries in either editor's undo stack.
    await owner.evaluate(async () => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.chat(unit).refresh()
    })
    const chatText = '共享消息🙂\n'.repeat(420)
    const chatResult = await collaborator.evaluate(async text => {
      const { api, studio, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.chat(unit).refresh()
      const revision = plugin.session(unit)!.state.serverRevision
      const undo = studio.editor.history.units[unit]?.undo.length ?? 0
      await api.sendChatMessage(unit, text)
      return { revision, afterRevision: plugin.session(unit)!.state.serverRevision,
        undo, afterUndo: studio.editor.history.units[unit]?.undo.length ?? 0,
        chunks: plugin.state.chat[unit]!.messages.map(message => message.text) }
    }, chatText)
    expect(chatResult.afterRevision).toBe(chatResult.revision)
    expect(chatResult.afterUndo).toBe(chatResult.undo)
    expect(chatResult.chunks.length).toBeGreaterThan(1)
    expect(chatResult.chunks.join('')).toBe(chatText)
    expect(chatResult.chunks.every(text => text.length <= 2048)).toBe(true)
    await expect.poll(() => owner.evaluate(() => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return plugin.state.chat[unit]?.messages.map(message => message.text).join('')
    }), { timeout: 15_000 }).toBe(chatText)
    const copyError = await collaborator.evaluate(() => {
      const { studio, unit } = (window as TestWindow).officeCollaborationClient!
      try {
        studio.executeCommandSync('sheet.command.copy', { unitId: unit, sheetId: studio.getWorkbookModel(unit)!.activeSheetId,
          range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } })
        return null
      } catch (error) { return error && typeof error === 'object' && 'code' in error ? error.code : null }
    })
    expect(copyError).toBe('PERMISSION_DENIED')

    await collaborator.evaluate(() => {
      const { studio, unit } = (window as TestWindow).officeCollaborationClient!
      const sheetId = studio.getWorkbookModel(unit)!.activeSheetId
      studio.setSelection(unit, sheetId, { startRow: 3, endRow: 3, startColumn: 5, endColumn: 5 })
    })
    await expect.poll(() => owner.evaluate(() => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return plugin.state.presence[unit]?.some(item => item.userId === 'fixture-collaborator' && item.value?.position?.kind === 'sheet')
    }), { timeout: 15_000 }).toBe(true)

    await memberContext.setOffline(true)
    await editCell(collaborator, 'C3', 'offline contributor')
    await owner.evaluate(async () => {
      const { api, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      api.getWorkbook(unit)!.getActiveSheet()!.insertRowsBefore(0, 1)
      await plugin.flush(unit)
    })
    await editCell(owner, 'A1', 'online owner')
    await owner.evaluate(() => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return plugin.flush(unit)
    })
    await expect.poll(() => collaborator.evaluate(() => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return plugin.session(unit)!.state.pendingCount
    })).toBe(1)
    await memberContext.setOffline(false)
    await collaborator.evaluate(async () => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.session(unit)!.retry()
      await plugin.flush(unit)
    })
    await expect.poll(() => compareCells(owner), { timeout: 15_000 }).toEqual(['online owner', 'offline contributor'])
    await expect.poll(() => compareCells(collaborator)).toEqual(['online owner', 'offline contributor'])

    await collaborator.evaluate(async () => {
      const { studio, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      const sheet = studio.getWorkbookModel(unit)!.activeSheetId
      await plugin.client.writeComment(unit, {
        commentId: 'blank-cell-thread', body: 'Comment on a blank cell', sourceRevision: plugin.session(unit)!.state.serverRevision,
        anchor: { path: [{ kind: 'key', value: 'sheets' }, { kind: 'id', value: sheet },
          { kind: 'key', value: 'cells' }, { kind: 'key', value: '10:5' }] },
      })
    })
    // A view + scoped Comment identity can publish workbook-thread history,
    // but neither the same range's grid nor any other thread becomes writable.
    await owner.evaluate(async () => {
      const { studio, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.replacePermissions(unit, plugin.policy(unit)!.generation, [
        { grantId: 'view-book', userId: 'fixture-collaborator', scope: { kind: 'unit' }, actions: ['view'], deny: false },
        { grantId: 'comment-f11', userId: 'fixture-collaborator', scope: { kind: 'range',
          sheetId: studio.getWorkbookModel(unit)!.activeSheetId, startRow: 10, endRow: 10, startColumn: 5, endColumn: 5 },
          actions: ['comment'], deny: false },
      ])
    })
    await expect.poll(() => collaborator.evaluate(() => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      const policy = plugin.policy(unit)!
      return !policy.capabilities.edit && policy.grants.some(grant => grant.grantId === 'comment-f11')
    }), { timeout: 15_000 }).toBe(true)
    const deniedErrors = await collaborator.evaluate(async () => {
      const { api, plugin, studio, unit } = (window as TestWindow).officeCollaborationClient!
      const sheet = api.getWorkbook(unit)!.getActiveSheet()!
      const rejected = (apply: () => void) => {
        try { apply(); return null } catch (error) { return error && typeof error === 'object' && 'code' in error ? error.code : null }
      }
      const errors = [rejected(() => sheet.getRange('F11').setValue('forbidden')),
        rejected(() => sheet.changeCellThread(11, 5, { kind: 'create', text: 'outside the allowed anchor' }))]
      sheet.changeCellThread(10, 5, { kind: 'create', text: 'Workbook discussion' })
      sheet.changeCellThread(10, 5, { kind: 'reply', text: 'Author reply' })
      sheet.changeCellThread(10, 5, { kind: 'edit', messageId: sheet.getCellThread(10, 5)!.root.id, text: 'Edited workbook discussion' })
      sheet.changeCellThread(10, 5, { kind: 'resolve', resolved: true })
      await plugin.flush(unit)
      studio.executeCommandSync('core.command.undo')
      await plugin.flush(unit)
      return errors
    })
    expect(deniedErrors).toEqual(['PERMISSION_DENIED', 'PERMISSION_DENIED'])
    const revokedChat = await collaborator.evaluate(async () => {
      const { api, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      let rejected = false
      try { await api.sendChatMessage(unit, 'revoked message') } catch { rejected = true }
      return { cleared: plugin.state.chat[unit] === undefined, rejected }
    })
    expect(revokedChat).toEqual({ cleared: true, rejected: true })
    await expect.poll(() => owner.evaluate(() => {
      const { api, unit } = (window as TestWindow).officeCollaborationClient!
      const sheet = api.getWorkbook(unit)!.getActiveSheet()!, thread = sheet.getCellThread(10, 5)
      return [sheet.getRange('F11').getValue(), thread?.root.text, thread?.replies?.[0]?.text, thread?.resolved]
    }), { timeout: 15_000 }).toEqual([null, 'Edited workbook discussion', 'Author reply', false])

    await owner.evaluate(async () => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.replacePermissions(unit, plugin.policy(unit)!.generation, [])
    })
    await expect.poll(() => collaborator.evaluate(() => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return plugin.state.blockedViews[unit]
    }), { timeout: 15_000 }).toBe(true)
    // A browser owner holds its durable queue's Web Lock until it closes.
    // Restart the owner as a new page after releasing that existing owner.
    await owner.evaluate(async () => {
      const { plugin, unit, studio } = (window as TestWindow).officeCollaborationClient!
      const session = plugin.session(unit)!
      plugin.dispose()
      await session.drained()
      studio.dispose()
    })
    await owner.close()
    await finish(server)
    await start()
    const reconnected = await ownerContext.newPage()
    await openBrowserClient(reconnected, serviceURL, ownerToken, 'fixture-owner', unit)
    const restoredChat = await reconnected.evaluate(async () => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return (await plugin.client.chat(unit)).messages.map(message => message.text).join('')
    })
    expect(restoredChat).toBe(chatText)
    await expect.poll(() => compareCells(reconnected)).toEqual(['online owner', 'offline contributor'])
    const restoredComment = await reconnected.evaluate(async () => {
      const { plugin, unit } = (window as TestWindow).officeCollaborationClient!
      return (await plugin.client.comments(unit)).find(item => item.commentId === 'blank-cell-thread')?.body
    })
    expect(restoredComment).toBe('Comment on a blank cell')
    const history = await reconnected.evaluate(async modulePath => {
      const { OfficeHistorySession, prepareOfficeHistoryQuery } = await import(modulePath) as Library
      const { plugin, unit, studio } = (window as TestWindow).officeCollaborationClient!
      const history = new OfficeHistorySession(plugin.client)
      const revision = plugin.session(unit)!.state.serverRevision
      const active = studio.getWorkbookModel(unit)!
      try {
        const preview = await history.open({ unitId: unit, fromRevision: 0, sourceRevision: revision })
        // The query uses only structural navigation data here. Rendering uses the normalized snapshots.
        const before = { ...active, ...preview.before!.model } as typeof active
        const after = { ...active, ...preview.source.model } as typeof active
        const prepared = prepareOfficeHistoryQuery(preview.difference!, before, after)
        const match = prepared.query({ sheetId: active.activeSheetId, search: 'offline contributor' })
        await plugin.restore(unit, 0)
        return {
          changedCells: match.items.map(item => item.after?.label),
          sourceRevision: revision,
          revisions: (await plugin.client.history(unit)).versions.map(item => item.revision),
        }
      } finally {
        history.dispose()
      }
    }, modulePath)
    expect(history.changedCells).toHaveLength(1)
    expect(history.changedCells[0]).toMatch(/!C4$/)
    expect(history.revisions[0]).toBe(history.sourceRevision + 1)
    expect(history.revisions).toContain(history.sourceRevision)
    expect(history.revisions).toContain(0)
    await expect.poll(() => compareCells(reconnected)).toEqual([null, null])
  } finally {
    await Promise.allSettled([ownerContext.close(), memberContext.close()])
    await finish(server)
    await rm(directory, { recursive: true, force: true })
  }
})

test('external guests accept scoped credentials, edit, rename and lose access after persistent revocation', async ({ browser, baseURL, request }) => {
  test.setTimeout(420_000)
  const binary = await executable(), directory = await mkdtemp(join(tmpdir(), 'office-external-browser-'))
  const host = '127.0.0.1:' + await unusedPort(), serviceURL = 'http://' + host
  const env = { ...process.env, OFFICE_SERVER_BIND: host, OFFICE_SERVER_DATA_DIR: directory, OFFICE_SERVER_ORIGIN: new URL(baseURL!).origin }
  const ownerContext = await browser.newContext({ baseURL }), guestContext = await browser.newContext({ baseURL })
  let server: ChildProcess | undefined
  async function start(): Promise<void> {
    server = spawn(binary, [], { env, stdio: 'ignore', windowsHide: true }); await once(server, 'spawn')
    await expect.poll(async () => { try { return (await request.get(serviceURL + '/health', { timeout: 2000 })).ok() } catch { return false } }, { timeout: 15_000 }).toBe(true)
  }
  try {
    const ownerToken = await memberToken(binary, env, 'invitation-owner'); await start()
    const owner = await ownerContext.newPage(), guest = await guestContext.newPage()
    const unit = await openBrowserClient(owner, serviceURL, ownerToken, 'invitation-owner')
    const invitation = await owner.evaluate(async modulePath => {
      const { createExternalAccessRequest } = await import(modulePath) as Library
      const { api, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      const input = createExternalAccessRequest('Guest', ['view', 'edit', 'chat'], Date.now() + 86_400_000)
      const before = plugin.session(unit)!.state.serverRevision, access = await api.createExternalAccess(unit, input)
      if (!access) throw new Error('Invitation command was cancelled')
      const retry = await api.createExternalAccess(unit, input)
      if (!retry || retry.accessId !== access.accessId) throw new Error('Duplicate invitation after retry')
      return { access, token: input.token, before, after: plugin.session(unit)!.state.serverRevision }
    }, modulePath)
    expect(invitation.after).toBe(invitation.before)
    await guest.goto('/')
    await guest.evaluate(async ({ modulePath, serviceURL, token, unit }) => {
      const { OfficeStudio, OfficeServerPlugin, FOffice } = await import(modulePath) as Library
      const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true })
      const plugin = new OfficeServerPlugin(studio, { baseUrl: serviceURL, token: () => token })
      if (await plugin.acceptExternalAccess('外部访客🙂') !== unit) throw new Error('Unexpected invitation document')
      await plugin.open(unit)
      ;(window as TestWindow).officeCollaborationClient = { studio, plugin, api: FOffice.newAPI(studio), unit }
    }, { modulePath, serviceURL, token: invitation.token, unit })
    await editCell(guest, 'A1', 'external contribution')
    await guest.evaluate(async () => {
      const { api, plugin, unit } = (window as TestWindow).officeCollaborationClient!
      await plugin.flush(unit); await api.sendChatMessage(unit, 'original guest attribution'); await api.renameGuest(unit, '更新名字')
    })
    await expect.poll(() => compareCells(owner)).toEqual(['external contribution', null])
    const info = await owner.evaluate(async userId => {
      const { api, unit } = (window as TestWindow).officeCollaborationClient!
      return api.queryCollaborationMembers(unit, { kind: 'info', ids: [userId] })
    }, invitation.access.userId)
    expect(info && info.members[0]?.displayName).toBe('更新名字')
    await finish(server); await start()
    const identity = await request.get(serviceURL + '/api/v1/me', { headers: { Authorization: `Bearer ${invitation.token}` } })
    expect(identity.ok()).toBe(true); expect((await identity.json()).displayName).toBe('更新名字')
    await owner.evaluate(async () => { await (window as TestWindow).officeCollaborationClient!.plugin.session((window as TestWindow).officeCollaborationClient!.unit)!.retry() })
    const revoked = await owner.evaluate(async access => {
      const { api, unit } = (window as TestWindow).officeCollaborationClient!
      return api.updateExternalAccess(unit, access.accessId, { expectedGeneration: access.generation, actions: access.actions, expiresAt: access.expiresAt, revoked: true })
    }, invitation.access)
    expect(revoked && revoked.revoked).toBe(true)
    await expect.poll(async () => (await request.get(serviceURL + '/api/v1/me', { headers: { Authorization: `Bearer ${invitation.token}` } })).status()).toBe(401)
    await finish(server); await start()
    expect((await request.post(serviceURL + '/api/v1/access/accept', { headers: { Authorization: `Bearer ${invitation.token}` },
      data: { protocolVersion: 1, displayName: 'Reentry' } })).status()).toBe(401)
    const chat = await request.get(`${serviceURL}/api/v1/units/${unit}/chat`, { headers: { Authorization: `Bearer ${ownerToken}` } })
    expect((await chat.json()).messages.some((message: { displayName: string; text: string }) => message.displayName === '外部访客🙂' && message.text === 'original guest attribution')).toBe(true)
  } finally {
    await Promise.allSettled([ownerContext.close(), guestContext.close()]); await finish(server)
    await rm(directory, { recursive: true, force: true })
  }
})
