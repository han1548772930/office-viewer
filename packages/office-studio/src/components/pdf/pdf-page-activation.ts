/** Owns one pointer while a visible PDF page becomes the active editing page. */
export function createPdfPageActivation() {
  let generation = 0
  let pending: { id: number; generation: number } | undefined
  return {
    async begin(id: number, activate: () => Promise<boolean>, start: () => void): Promise<void> {
      const owner = { id, generation: ++generation }
      pending = owner
      try {
        if (await activate() && pending === owner && owner.generation === generation) {
          pending = undefined
          start()
        }
      } finally { if (pending === owner) pending = undefined }
    },
    end(id: number): void { if (pending?.id === id) { pending = undefined; generation++ } },
    cancel(): void { pending = undefined; generation++ },
  }
}
