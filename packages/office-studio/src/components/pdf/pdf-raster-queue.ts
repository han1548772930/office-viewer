interface RasterTask {
  start(): Promise<void>
}

export interface PdfRasterQueue {
  run<T>(render: () => Promise<T>, signal: AbortSignal, thumbnail: boolean): Promise<T>
}

/** Keep a single live native raster task for pages and thumbnails in this workbench. */
export function createPdfRasterQueue(): PdfRasterQueue {
  const pending: RasterTask[] = []
  let running = false

  function drain(): void {
    if (running) return
    const task = pending.shift()
    if (!task) return
    running = true
    void task.start().finally(() => {
      running = false
      drain()
    })
  }

  return {
    run<T>(render: () => Promise<T>, signal: AbortSignal, thumbnail: boolean): Promise<T> {
      return new Promise<T>((resolve, reject) => {
        signal.throwIfAborted()
        const cancel = () => {
          const index = pending.indexOf(task)
          if (index >= 0) pending.splice(index, 1)
          reject(signal.reason)
        }
        const task: RasterTask = {
          async start() {
            signal.removeEventListener('abort', cancel)
            try {
              signal.throwIfAborted()
              resolve(await render())
            } catch (error) { reject(error) }
          },
        }
        signal.addEventListener('abort', cancel, { once: true })
        if (thumbnail) pending.push(task)
        else pending.unshift(task)
        drain()
      })
    },
  }
}
