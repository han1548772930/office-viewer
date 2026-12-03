interface HostTaskScheduler {
  scheduler?: { yield?: () => Promise<void> }
}

/** Resume in a new host task, with no retained MessagePort after completion. */
export async function yieldHostTask(): Promise<void> {
  const scheduler = (globalThis as typeof globalThis & HostTaskScheduler).scheduler
  if (typeof scheduler?.yield === 'function') return scheduler.yield()
  if (typeof MessageChannel === 'function') {
    return new Promise<void>((resolve, reject) => {
      const channel = new MessageChannel()
      const close = (): void => {
        channel.port1.onmessage = null
        channel.port1.onmessageerror = null
        channel.port1.close()
        channel.port2.close()
      }
      channel.port1.onmessage = () => { close(); resolve() }
      channel.port1.onmessageerror = () => { close(); reject(new Error('Host task message channel could not resume')) }
      try { channel.port2.postMessage(0) }
      catch (error) { close(); reject(error) }
    })
  }
  return new Promise<void>(resolve => setTimeout(resolve, 0))
}
