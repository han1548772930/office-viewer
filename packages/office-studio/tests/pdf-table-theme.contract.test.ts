import { describe, expect, test } from 'vitest'
import { newPdfTable, normalizePdfStructuredContent, normalizePdfTableTheme, type PdfTableContent, type PdfTableThemeOptions } from '../src/features/pdf/pdf-structured-content.ts'
import { DEFAULT_PDF_TABLE_STYLE_ID, DEFAULT_PDF_TABLE_STYLE_OPTIONS, DEFAULT_PDF_TABLE_THEME_PALETTE, DEFAULT_PDF_TABLE_THEME_PRESETS,
  buildDefaultPdfTableThemes, mergePdfTableCellStyle, pdfTableThemeRegions, resolvePdfTableCellStyle, resolvePdfTableThemePalette } from '../src/features/pdf/pdf-table-theme.ts'
import { PdfWorkbenchHosts, type PdfWorkbenchHost } from '../src/features/pdf/pdf-workbench-hosts.ts'
import { PDF_WORKBENCH_ACTIONS } from '../src/features/pdf/pdf-workbench-actions.ts'

describe('Univer 1.6.3 PDF table theme contracts', () => {
  test('resolves published token paths in order and preserves defaults for unavailable families', () => {
    const source: Record<string, string> = { 'bg.white': '#fedcba', 'gray.600': '', 'gray.700': '#101010', 'gray.200': '#202020',
      'gray.50': '#303030', 'primary.50': '#404040', 'blue.100': '', 'blue.200': '#505050', 'cyan.700': '#606060' }
    const calls: string[] = []
    const palette = resolvePdfTableThemePalette(path => { calls.push(path); return source[path] })
    expect(palette).toMatchObject({ background: '#fedcba', border: '#202020', primary: DEFAULT_PDF_TABLE_THEME_PALETTE.primary,
      primarySubtle: '#404040', primarySubtleAlt: '#404040', neutral: { strong: '#101010', medium: '#202020',
        subtle: '#303030', subtleAlt: '#303030', border: '#202020' }, blue: { medium: '#505050' }, cyan: { strong: '#606060' } })
    expect(palette.green).toEqual({ ...DEFAULT_PDF_TABLE_THEME_PALETTE.green, border: DEFAULT_PDF_TABLE_THEME_PALETTE.green!.strong })
    expect(calls.indexOf('gray.600')).toBeLessThan(calls.indexOf('gray.700'))
    expect(calls.indexOf('blue.100')).toBeLessThan(calls.indexOf('blue.200'))
    expect(calls.indexOf('blue.200')).toBeLessThan(calls.indexOf('blue.50'))
    expect(Object.isFrozen(palette)).toBe(true)
    expect(Object.isFrozen(palette.neutral)).toBe(true)
    const detached = buildDefaultPdfTableThemes(palette)
    source['primary.50'] = '#000000'
    expect(detached.univerPrimaryPlainGrid!.bandRow!.fill).toBe('#404040')
    expect(resolvePdfTableThemePalette(null).primary).toBe(DEFAULT_PDF_TABLE_THEME_PALETTE.primary)
  })

  test('publishes 64 unique preset identities in four fixed gallery groups', () => {
    expect(DEFAULT_PDF_TABLE_THEME_PRESETS).toHaveLength(64)
    expect(new Set(DEFAULT_PDF_TABLE_THEME_PRESETS.map(entry => entry.id)).size).toBe(64)
    expect(DEFAULT_PDF_TABLE_THEME_PRESETS.slice(0, 6).map(entry => entry.id)).toEqual([
      'univerPrimaryPlainGrid', 'univerPrimaryHeader', 'univerPrimaryHeaderBandedRows', 'univerNeutralPlainGrid',
      'univerGreenHeaderBandedRows', 'univerPurpleStrongHeader',
    ])
    expect(['bestMatch', 'light', 'medium', 'minimal'].map(group => DEFAULT_PDF_TABLE_THEME_PRESETS.filter(entry => entry.group === group).length)).toEqual([6, 24, 24, 10])
    expect(Object.isFrozen(DEFAULT_PDF_TABLE_THEME_PRESETS[0])).toBe(true)
  })

  test('new tables use the PDF theme, row bands and 4.5 point padding without rewriting legacy omissions', () => {
    const table = newPdfTable(2, 2)
    expect(table.theme).toEqual({ styleId: DEFAULT_PDF_TABLE_STYLE_ID, options: DEFAULT_PDF_TABLE_STYLE_OPTIONS })
    expect(table.cells[0]!.style?.padding).toEqual({ top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 })
    const legacy = normalizePdfStructuredContent({ ...table, theme: undefined, cells: table.cells.map(cell => ({ id: cell.id, text: cell.text })) })
    expect(legacy).toMatchObject({ theme: undefined })
    expect(legacy.kind === 'table' && legacy.cells[0]!.style).toBeUndefined()
  })

  test('builds detached palette snapshots with PDF point borders and horizontal-only minimal lines', () => {
    const themes = buildDefaultPdfTableThemes({ ...DEFAULT_PDF_TABLE_THEME_PALETTE, primary: '#123456', primarySubtle: '#abcdef' })
    expect(Object.keys(themes)).toHaveLength(64)
    expect(themes.univerPrimaryPlainGrid!.wholeTable!.borders!.left).toEqual({ color: '#123456', width: .75 })
    expect(themes.univerPrimaryPlainGrid!.bandRow!.fill).toBe('#abcdef')
    expect(Object.keys(themes.univerBlueHorizontalLines!.wholeTable!.borders!)).toEqual(['top', 'bottom'])
    expect(Object.isFrozen(themes.univerBlueLightPlainGrid!.wholeTable!.borders)).toBe(true)
    expect(buildDefaultPdfTableThemes().univerPrimaryPlainGrid!.bandRow!.fill).toBe('#eef4ff')
    expect(themes.univerPrimaryPlainGrid!.name).toBe('Primary Plain Grid')
    expect(themes.univerPurpleMediumStrongHeader!.name).toBe('Purple Medium Header')
    expect(() => buildDefaultPdfTableThemes({ ...DEFAULT_PDF_TABLE_THEME_PALETTE, primary: 'bad' })).toThrow(/palette/)
  })

  test('bands begin on the first body row and exclude separately styled first and last rows', () => {
    const options: PdfTableThemeOptions = { bandRow: true, firstRow: true, lastRow: true, bandCol: true, firstCol: true, lastCol: true }
    expect(pdfTableThemeRegions(options, 0, 0, 5, 5)).toEqual(['wholeTable', 'firstCol', 'firstRow'])
    expect(pdfTableThemeRegions(options, 1, 1, 5, 5)).toEqual(['wholeTable', 'bandRow', 'bandCol'])
    expect(pdfTableThemeRegions(options, 2, 2, 5, 5)).toEqual(['wholeTable'])
    expect(pdfTableThemeRegions(options, 4, 4, 5, 5)).toEqual(['wholeTable', 'lastCol', 'lastRow'])
    expect(pdfTableThemeRegions({ bandRow: true, bandCol: true }, 0, 0, 3, 3)).toEqual(['wholeTable', 'bandRow', 'bandCol'])
  })

  test('single-row and single-column intersections apply the published region precedence', () => {
    const table: PdfTableContent = { ...newPdfTable(1, 1), theme: {
      styleId: 'author', options: { firstRow: true, lastRow: true, firstCol: true, lastCol: true, bandRow: true, bandCol: true },
      snapshot: { id: 'author', name: 'Author', wholeTable: { fill: '#000000' }, firstCol: { fill: '#111111' },
        lastCol: { fill: '#222222' }, firstRow: { fill: '#333333' }, lastRow: { fill: '#444444' } },
    } }
    expect(resolvePdfTableCellStyle(table, 0, 0).fill).toBe('#444444')
  })

  test('table defaults and direct cell patches override themed fields while retaining unrelated borders', () => {
    const table: PdfTableContent = { ...newPdfTable(1, 1), defaultCellStyle: { fill: '#123456', bold: true,
      borders: { top: { color: '#111111', width: 2 } } }, cells: [{ id: 'cell', text: '', style: { bold: false,
      borders: { right: { color: '#222222', width: 0 } } } }] }
    const style = resolvePdfTableCellStyle(table, 0, 0)
    expect(style.fill).toBe('#123456')
    expect(style.bold).toBe(false)
    expect(style.borders).toMatchObject({ top: { color: '#111111', width: 2 }, right: { width: 0 }, bottom: { width: .75 }, left: { width: .75 } })
    expect(mergePdfTableCellStyle({ italic: true }, { italic: false, bold: undefined })).toEqual({ italic: false })
  })

  test('normalizes custom themes and table inheritance into detached native DTOs', () => {
    const theme = { styleId: 'custom', options: { firstRow: true }, snapshot: { id: 'custom', name: 'Custom',
      wholeTable: { fill: '#123456' }, firstRow: { fontColor: '#fff', fontSize: 22, bold: false } } }
    const normalized = normalizePdfTableTheme(theme)
    theme.options.firstRow = false
    theme.snapshot.wholeTable.fill = '#000000'
    expect(normalized.options?.firstRow).toBe(true)
    expect(normalized.snapshot?.wholeTable?.fill).toEqual([0x12 / 255, 0x34 / 255, 0x56 / 255])
    expect(normalized.snapshot?.firstRow).toMatchObject({ fontColor: [1, 1, 1], fontSize: 22, bold: false })
    expect(Object.isFrozen(normalized.snapshot?.firstRow)).toBe(true)
    const body = normalizePdfStructuredContent({ ...newPdfTable(1, 1), theme: normalized, defaultCellStyle: { fontColor: '#369' } })
    expect(body.kind === 'table' && body.defaultCellStyle?.fontColor).toEqual([.2, .4, .6])
  })

  test('rejects mismatched custom identities, illegal options and invalid custom strokes before dispatch', () => {
    expect(() => normalizePdfTableTheme({ styleId: 'different', snapshot: { id: 'author', name: 'Author' } })).toThrow(/snapshot/)
    expect(() => normalizePdfTableTheme({ options: { bandRow: 1 } as unknown as PdfTableThemeOptions })).toThrow(/theme/)
    expect(() => normalizePdfTableTheme({ snapshot: { id: 'author', name: 'Author', wholeTable: { borders: { top: { color: '#123456', width: 73 } } } } })).toThrow(/width/)
    expect(() => normalizePdfTableTheme({ styleId: ' ' })).toThrow(/theme/)
  })

  test('rejects hidden and accessor theme fields before any getter runs or request is dispatched', () => {
    let reads = 0
    const theme = { styleId: 'univerPrimaryHeader', options: Object.defineProperty({}, 'firstRow', {
      enumerable: true, get: () => { reads++; return true },
    }) }
    expect(() => normalizePdfTableTheme(theme)).toThrow(/accessors/)
    const routing = new PdfWorkbenchHosts()
    const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true,
      run: () => { throw new Error('invalid data cannot be dispatched') } }
    routing.bind('pdf', host)
    expect(() => routing.forHost({ unitId: 'pdf', tableTheme: theme }, host)).toThrow(/accessors/)
    expect(reads).toBe(0)
    expect(() => normalizePdfTableTheme(Object.defineProperty({}, 'styleId', { value: 'univerPrimaryHeader' }))).toThrow(/hidden/)
  })

  test('unknown named styles retain their identity without inventing preset colors', () => {
    const table: PdfTableContent = { ...newPdfTable(1, 1), cells: [{ id: 'cell', text: '' }], theme: { styleId: 'unpublished-theme', options: { firstRow: true } } }
    expect(normalizePdfTableTheme(table.theme!)).toMatchObject({ styleId: 'unpublished-theme' })
    expect(resolvePdfTableCellStyle(table, 0, 0)).toEqual({})
    expect(() => resolvePdfTableCellStyle(table, 1, 0)).toThrow(/outside/)
  })

  test('contextual requests capture object identity and detach theme options before host dispatch', () => {
    const routing = new PdfWorkbenchHosts(), calls: unknown[] = []
    const host: PdfWorkbenchHost = { current: () => true, focused: () => true, capture: () => () => true,
      run: (_action, params) => { calls.push(params); return true } }
    const binding = routing.bind('pdf', host), theme = { styleId: 'univerGreenHeaderBandedRows', options: { bandRow: true } }
    const request = routing.forHost({ unitId: 'pdf', pageId: 'page', objectId: 'table', tableTheme: theme }, host)
    theme.options.bandRow = false
    expect(routing.run(PDF_WORKBENCH_ACTIONS.tableTheme, request)).toBe(true)
    expect(calls).toMatchObject([{ objectId: 'table', tableTheme: { options: { bandRow: true } } }])
    binding.dispose()
    expect(routing.run(PDF_WORKBENCH_ACTIONS.tableTheme, request)).toBe(false)
  })
})
