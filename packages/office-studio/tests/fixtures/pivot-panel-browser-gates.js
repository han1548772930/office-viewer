/** Delay the mounted panel's actual owner/read or command boundary, then call
 * its original implementation with the captured context and stale guards. */
export function gatePivotPanelRead(method, pending, kind) {
  let component = document.querySelector('[data-testid="pivot-table-panel"]')?.__vueParentComponent
  while (component && component.type.__name !== 'PivotTablePanel') component = component.parent
  const captured = component?.setupState.owner
  return gatePivotOwnerRead(captured?.value ?? captured, method, pending, kind)
}

export function gatePivotOwnerRead(owner, method, pending, kind) {
  const original = owner?.[method]
  if (typeof original !== 'function') throw new Error(`Mounted pivot owner read ${method} is unavailable`)
  const delayed = async function(pivotId, fieldId, ...rest) {
    await new Promise(resolve => pending.push({ kind, pivotId, fieldId, resolve }))
    return original.call(this, pivotId, fieldId, ...rest)
  }
  owner[method] = delayed
  return () => { if (owner[method] === delayed) owner[method] = original }
}

export function gatePivotStudioCommands(studio, kindForCommand, pending) {
  const original = studio.executeCommand
  const delayed = async function(id, input, ...rest) {
    const kind = kindForCommand(id, input)
    if (kind) await new Promise(resolve => pending.push({ kind, pivotId: input?.pivotTableId,
      fieldId: input?.fieldId ?? input?.tableFieldId, resolve }))
    return original.call(this, id, input, ...rest)
  }
  studio.executeCommand = delayed
  return () => { if (studio.executeCommand === delayed) studio.executeCommand = original }
}
