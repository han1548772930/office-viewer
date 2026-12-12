import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import type { DocumentPermissionContext } from './document-permissions'

const denied = () => new Error('The current user is not authorized to fill this OFORM field.')

/** The field names a role; only the trusted host context names the active actor's role.
 * FormsTab.js:581-593 (f79972a4) chooses the first assigned role for filling.
 * In this host, only explicit assignments can write a role-bound document.
 */
export function assertDocumentOformFieldRole(model: DocumentModel, control: DocumentContentControl,
  actor: DocumentPermissionContext): void {
  const retained = model.metadata?.source
  const rolePackage = !!retained && typeof retained === 'object' && Object.hasOwn(retained, 'nativeOformSource')
  const first = actor.oformRoles?.[0]
  let field: DocumentContentControl | undefined = control
  const seen = new Set<string>()
  while (field) {
    if (seen.has(field.id)) throw denied()
    seen.add(field.id)
    const binding = field.metadata?.nativeOformRole
    if (binding !== undefined || field === control && rolePackage) {
      if (!binding || typeof binding !== 'object' || !('role' in binding) || typeof binding.role !== 'string' || !binding.role
        || actor.documentId !== model.id || first !== binding.role) throw denied()
    }
    const parentId: string | undefined = field.parentId
    if (parentId === undefined) break
    const parents: DocumentContentControl[] = model.contentControls?.filter(item => item.id === parentId) ?? []
    if (parents.length !== 1) throw denied()
    field = parents[0]
  }
}
