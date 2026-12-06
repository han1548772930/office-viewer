import { defineStore } from 'pinia'
import { computed, shallowReactive } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { SyncConnectionState } from './sync-unit-session'
import type { OfficeServerComment, OfficeServerJob, OfficeServerPolicy, SyncVersion } from './office-server-protocol'
import type { OfficePresenceMember } from './office-presence-value'
import type { OfficeChatState } from './office-chat-session.ts'
import type { OfficeMembersState } from './office-members-session'
import type { OfficeServerIdentity } from './office-external-access'

export const useOfficeServerStore = defineStore('office-server-connections', () => {
  const connections = shallowReactive<Record<string, SyncConnectionState>>({})
  const policies = shallowReactive<Record<string, OfficeServerPolicy>>({})
  const blockedViews = shallowReactive<Record<string, boolean>>({})
  const jobs = shallowReactive<Record<string, OfficeServerJob[]>>({})
  const versions = shallowReactive<Record<string, SyncVersion[]>>({})
  const historyHasMore = shallowReactive<Record<string, boolean>>({})
  const historyLoading = shallowReactive<Record<string, boolean>>({})
  const comments = shallowReactive<Record<string, OfficeServerComment[]>>({})
  const chat = shallowReactive<Record<string, OfficeChatState>>({})
  const directories = shallowReactive<Record<string, OfficeMembersState>>({})
  const identities = shallowReactive<Record<string, OfficeServerIdentity>>({})
  const presence = shallowReactive<Record<string, OfficePresenceMember[]>>({})
  const embeddingChanges = shallowReactive<Record<string, { reset: number; revisions: ReadonlyMap<string, number> }>>({})
  function setState(value: SyncConnectionState): void { connections[value.unitId] = value }
  function setPolicy(value: OfficeServerPolicy): void {
    policies[value.unitId] = value
    blockedViews[value.unitId] = !value.capabilities.view
  }
  function markEmbeddingsChanged(unitId: string, changed: readonly string[], reset: boolean): void {
    const previous = embeddingChanges[unitId]
    const revisions = new Map(reset ? undefined : previous?.revisions)
    for (const id of changed) revisions.set(id, (revisions.get(id) ?? 0) + 1)
    embeddingChanges[unitId] = { reset: (previous?.reset ?? 0) + (reset ? 1 : 0), revisions }
  }
  function clear(unitId: string): void { delete directories[unitId]; delete identities[unitId]; delete connections[unitId]; delete policies[unitId]; delete blockedViews[unitId]; delete jobs[unitId]; delete versions[unitId]; delete comments[unitId]; delete chat[unitId]; delete presence[unitId]; delete embeddingChanges[unitId]; delete historyHasMore[unitId]; delete historyLoading[unitId] }
  return { connections, policies, blockedViews, jobs, versions, comments, chat, presence, directories, identities, embeddingChanges, historyHasMore, historyLoading, setState, setPolicy, markEmbeddingsChanged, clear }
})

const noMembers: readonly OfficePresenceMember[] = []

/** The latest verified outcome for an active service binding. */
export function useOfficeServerViewBlocked(studio: OfficeStudio, currentUnitId: () => string) {
  const store = useOfficeServerStore(studio.pinia)
  return computed(() => store.blockedViews[currentUnitId()] === true)
}

/** Selections describe confirmed content and only apply to an identical local revision. */
export function useOfficePresence(studio: OfficeStudio, currentUnitId: () => string) {
  const store = useOfficeServerStore(studio.pinia)
  const members = computed(() => store.presence[currentUnitId()] ?? noMembers)
  const cursors = computed(() => {
    const connection = store.connections[currentUnitId()]
    if (connection?.status !== 'ready' || connection.pendingCount || !members.value.length) return noMembers
    return members.value.filter(member => member.value?.revision === connection.serverRevision && member.value.position)
  })
  return { members, cursors }
}
