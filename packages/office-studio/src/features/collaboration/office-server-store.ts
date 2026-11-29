import { defineStore } from 'pinia'
import { shallowReactive } from 'vue'
import type { SyncConnectionState } from './sync-unit-session'
import type { OfficeServerComment, OfficeServerJob, OfficeServerPolicy, SyncVersion } from './office-server-protocol'

export const useOfficeServerStore = defineStore('office-server-connections', () => {
  const connections = shallowReactive<Record<string, SyncConnectionState>>({})
  const policies = shallowReactive<Record<string, OfficeServerPolicy>>({})
  const jobs = shallowReactive<Record<string, OfficeServerJob[]>>({})
  const versions = shallowReactive<Record<string, SyncVersion[]>>({})
  const historyHasMore = shallowReactive<Record<string, boolean>>({})
  const historyLoading = shallowReactive<Record<string, boolean>>({})
  const comments = shallowReactive<Record<string, OfficeServerComment[]>>({})
  function setState(value: SyncConnectionState): void { connections[value.unitId] = value }
  function setPolicy(value: OfficeServerPolicy): void { policies[value.unitId] = value }
  function clear(unitId: string): void { delete connections[unitId]; delete policies[unitId]; delete jobs[unitId]; delete versions[unitId]; delete comments[unitId]; delete historyHasMore[unitId]; delete historyLoading[unitId] }
  return { connections, policies, jobs, versions, comments, historyHasMore, historyLoading, setState, setPolicy, clear }
})
