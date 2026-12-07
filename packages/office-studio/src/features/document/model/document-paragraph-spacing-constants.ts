// Dependency-free values shared by paragraph validation and formatting.
export const DOCUMENT_PARAGRAPH_SPACING_FLAGS = ['beforeAutoSpacing', 'afterAutoSpacing', 'contextualSpacing'] as const
export const DOCUMENT_PARAGRAPH_AUTO_SPACING = 14 * 96 / 72
export const DOCUMENT_PARAGRAPH_SPACING_INPUT_MAXIMUM = 558.8 * 96 / 25.4
export const DOCUMENT_LINE_SPACING_MINIMUM = .3 * 96 / 25.4
export const DOCUMENT_LINE_SPACING_DEFAULT = 5 * 96 / 25.4
export const DOCUMENT_LINE_SPACING_INPUT_MAXIMUM = 1320 * 96 / 25.4
