import type { DrawCommand, RenderScene, RetainedSceneBackground } from '../../../rendering/contracts'

/** Retain the complete nonblinking viewport, including selection, object order,
 * content-control feedback and watermarks. Only the caret is drawn above it.
 * Build both command arrays once; blinking allocates no scene or command array.
 * The owner must replace these scenes for any content/resource/viewport change.
 */
export function retainDocumentCaretScene(content: RenderScene, carets: readonly DrawCommand[]): {
  hidden: RenderScene; visible: RenderScene
} {
  if (!carets.length) return { hidden: content, visible: content }
  const retainedBackground: RetainedSceneBackground = { commands: content.commands }
  return {
    hidden: { ...content, retainedBackground },
    visible: { ...content, retainedBackground, commands: [...content.commands, ...carets] },
  }
}
