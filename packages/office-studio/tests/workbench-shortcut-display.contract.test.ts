import { expect, it, vi } from 'vitest'
import { FShortcut } from '../src/platform/ribbon/workbench-shortcuts.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'

it('publishes only named groups, protects registry data and retires registrations once', () => {
  const api = new FShortcut({ isDisposed: false } as OfficeStudio, vi.fn())
  const changed = vi.fn(), subscription = api.onDisplayShortcutsChanged(changed)
  const definition = { id: 'next', binding: 'Mod+F8', commandId: 'next' }
  api.registerShortcut(definition)
  expect(api.getDisplayShortcuts()).toEqual([])
  expect(changed).not.toHaveBeenCalled()
  expect(() => api.registerShortcut({ ...definition, group: 'bad', groupTitle: 'Tools' })).toThrow()
  expect(() => api.registerShortcut({ ...definition, group: '2_tools' })).toThrow()
  const release = api.registerShortcut({ ...definition, group: '2_tools', groupTitle: 'Tools' })
  expect(api.getDisplayShortcuts()).toEqual([{ group: '2_tools', groupTitle: 'Tools', title: 'next', binding: 'Mod+F8' }])
  Object.assign(api.getDisplayShortcuts()[0]!, { title: 'modified' })
  expect(api.getDisplayShortcuts()[0]?.title).toBe('next')
  release.dispose(); release.dispose()
  expect(changed).toHaveBeenCalledTimes(2)
  expect(api.getDisplayShortcuts()).toEqual([])
  subscription.dispose(); api.dispose()
  expect(changed).toHaveBeenCalledTimes(2)
})
