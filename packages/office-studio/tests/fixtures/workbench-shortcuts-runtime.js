const { FShortcut } = await import('../../src/platform/ribbon/workbench-shortcuts.ts')
    const calls = [], errors = [], state = { current: true }
    const api = { editor: { state: { activeKind: 'workbook' } }, activeWorkbookId: 'book',
      async executeCommand(id, params) { if (params?.denied) throw new Error('permission'); calls.push(id) } }
    const first = new FShortcut(api, error => errors.push(error.message)), second = new FShortcut(api, error => errors.push(error.message))
    first.bind(document.querySelector('#a'), () => state.current); second.bind(document.querySelector('#b'), () => state.current)
    first.registerShortcut({ id: 'first', binding: 'Ctrl+Shift+K', commandId: 'first' })
    second.registerShortcut({ id: 'second', binding: 'Ctrl+Shift+K', commandId: 'second' })
    window.fixture = { first, second, calls, errors, state, api }