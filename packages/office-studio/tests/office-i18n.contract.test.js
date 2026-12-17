import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createOfficeI18n, createOfficeMessages, createOfficeTranslator, supportedOfficeLocales } from '../src/i18n/office-i18n.ts'
import { sheetsEnUS } from '../src/i18n/sheets/locales/en-US.ts'
import { docsEnUS } from '../src/i18n/docs/locales/en-US.ts'
import { coreEnUS } from '../src/i18n/core/locales/en-US.ts'
import { createSheetRibbon } from '../src/components/spreadsheet/sheet-ribbon.ts'
import { createDocumentRibbon } from '../src/components/document/document-ribbon.ts'
import { localizeRibbon } from '../src/i18n/office-i18n.ts'

test('Traditional Chinese validation labels agree across ribbon and editor', () => {
  for (const locale of ['zh-HK', 'zh-TW']) {
    const translate = createOfficeTranslator(locale)
    for (const key of ['groups.validation', 'items.sheet.operation.open-data-validation', 'validation.title']) {
      assert.equal(translate(key, ''), '資料驗證')
    }
  }
})

test('Ribbon arguments preserve dollar substitutions and placeholder-like content literally', () => {
  const argument = '$& $1 $$ {1}'
  const items = [{ id: 'literal', type: 'button', title: '{0} {1}', titleArgs: [argument, 'OK'] }]
  const output = localizeRibbon([{ id: 'home', groups: [{ id: 'format', items }] }], 'sheet', (_key, fallback) => fallback)
  assert.equal(output[0].groups[0].items[0].title, argument + ' OK')
})

test('explicit shared Ribbon state keys resolve the current enter/exit action in every locale', () => {
  const messages = createOfficeMessages()
  for (const locale of supportedOfficeLocales) for (const namespace of ['doc', 'sheet']) {
    const tabs = [{ id: 'view', title: 'View', groups: [{ id: 'display', title: 'Display', items:
      ['enter', 'exit'].map(state => ({ id: `${namespace}-fullscreen`, type: 'button',
        title: state, titleKey: `common.fullscreen.${state}` })) }] }]
    const items = localizeRibbon(tabs, namespace, createOfficeTranslator(locale))[0].groups[0].items
    assert.deepEqual(items.map(item => item.title), ['enter', 'exit'].map(state => messages[locale][`common.fullscreen.${state}`]))
    assert.notEqual(items[0].title, items[1].title)
  }
})

test('function category captions preserve meaning in every locale and statistical is distinct from date/time', () => {
  const messages = createOfficeMessages()
  for (const locale of supportedOfficeLocales) {
    const entries = createSheetRibbon({ hasSheet: true }, createOfficeTranslator(locale)).find(tab => tab.id === 'formulas').groups[0].items
    assert.equal(entries.length, 11)
    for (const [index, entry] of entries.entries()) {
      assert.ok(entry.titleKey.startsWith('function-categories.'))
      assert.equal(entry.title, messages[locale][entry.titleKey])
      assert.equal(entry.id, `sheet.operation.open-function.category-${index}`)
    }
    assert.notEqual(entries[4].title, entries[7].title)
  }
  const entries = createSheetRibbon({ hasSheet: true }, createOfficeTranslator('zh-CN')).find(tab => tab.id === 'formulas').groups[0].items
  assert.deepEqual(entries.map(entry => entry.title), ['常用与统计', '财务', '逻辑', '文本', '日期与时间', '查找与引用', '数学', '统计', '工程', '信息', '数据库'])
})

test('Vue i18n resolves parent menu labels and dotted option keys independently in every locale', () => {
  const i18n = createOfficeI18n(), messages = createOfficeMessages()
  try {
    for (const locale of supportedOfficeLocales) {
      i18n.global.locale.value = locale
      for (const key of ['items.sheet.operation.open-function', 'items.sheet.operation.open-function.category-0',
        'items.sheet.menu.text-rotation', 'items.sheet.menu.text-rotation.0', 'items.sheet.menu.text-rotation.-45']) {
        assert.equal(i18n.global.t(key), messages[locale][key], `${locale} ${key}`)
      }
    }
  } finally { i18n.dispose() }
})

test('document settings labels and the current Docs Ribbon groups come from the Docs locale catalog', () => {
  const messages = createOfficeMessages()
  assert.equal(messages['en-US']['doc.paragraph-settings.title'], 'Paragraph settings')
  assert.equal(messages['en-US']['doc.section-settings.title'], 'Section settings')
  assert.equal(messages['zh-CN']['doc.paragraph-settings.title'], '段落设置')
  assert.equal(messages['zh-CN']['doc.section-settings.title'], '分节设置')
  assert.equal(messages['zh-CN']['header-footer.margin-header'], '页眉距顶端')
  assert.equal(messages['zh-TW']['header-footer.margin-footer'], '頁尾距底端')
  for (const locale of supportedOfficeLocales) {
    for (const groupId of ['doc-others', 'doc-insert-media', 'doc-insert-cell', 'doc-insert-extensions', 'doc-view-visibility', 'doc-view-others']) {
      assert.ok(messages[locale][`groups.${groupId}`], `${locale} missing groups.${groupId}`)
    }
  }
})

test('all fixed Univer locales have complete non-empty fallback catalogs', () => {
  const messages = createOfficeMessages()
  assert.deepEqual(supportedOfficeLocales, [
    'ar-SA', 'ca-ES', 'de-DE', 'en-US', 'es-ES', 'fa-IR', 'fr-FR', 'id-ID', 'it-IT', 'ja-JP',
    'ko-KR', 'pl-PL', 'pt-BR', 'ru-RU', 'sk-SK', 'vi-VN', 'zh-CN', 'zh-HK', 'zh-TW',
  ])

  for (const locale of supportedOfficeLocales) {
    assert.ok(Object.keys(messages[locale]).length >= 300, `${locale} catalog is incomplete`)
    assert.ok(Object.values(messages[locale]).every(value => typeof value === 'string' && value.length > 0), `${locale} has an empty translation`)
    assert.ok(Object.values(messages[locale]).every(value => !/^[?]+$/.test(value) && !value.includes('\ufffd')), `${locale} has a damaged translation`)
  }
})

test('sheet find and replace controls have feature-localized messages in every supported locale', () => {
  const messages = createOfficeMessages()
  const keys = ['find', 'find-placeholder', 'match-count', 'enter-query', 'previous-match', 'next-match', 'close', 'replace-placeholder',
    'replace', 'replace-all', 'scope', 'current-sheet', 'workbook', 'direction', 'by-row', 'by-column', 'find-by', 'value', 'formula',
    'case-sensitive', 'whole-cell', 'replace-error', 'replaced-all', 'replaced-one'].map(key => `sheet.find.${key}`)
  for (const locale of supportedOfficeLocales) {
    for (const key of keys) assert.ok(messages[locale][key], `${locale} missing ${key}`)
    if (locale !== 'en-US') assert.notEqual(messages[locale]['sheet.find.replace-all'], messages['en-US']['sheet.find.replace-all'], `${locale} uses English fallback`)
  }
})

test('each supported locale translates every Ribbon and registered panel key', () => {
  const messages = createOfficeMessages()
  const productionKeys = [...new Set([
    ...Object.keys(sheetsEnUS),
    ...Object.keys(docsEnUS),
    ...Object.keys(coreEnUS),
  ])]
  const expected = supportedOfficeLocales.filter(locale => locale !== 'en-US')
  const identicalTerms = {
    'ca-ES': ['sheet.validation.preset.no', 'workspace.zoom', 'groups.font', 'items.sheet.command.set-font-family', 'items.sheet.operation.set-zoom', 'items.sheet.operation.open-function.category-3', 'options.sheet.command.set-number-format.general', 'options.sheet.command.set-number-format.text', 'options.sheet.command.set-calculation-mode.manual', 'items.doc-font-family', 'items.doc-emoji', 'items.doc-zoom', 'common.general', 'common.text', 'common.no', 'workspace.document', 'workspace.pending-document', 'workspace.severity-error', 'number-format.text', 'validation.type.decimal'],
    'de-DE': ['sheet.validation.preset.option1', 'sheet.validation.preset.option2', 'workspace.region', 'workspace.theme-orange', 'items.sheet.operation.open-function.category-3', 'items.sheet.menu.text-rotation.0', 'options.sheet.command.set-number-format.text', 'items.doc-link', 'items.doc-symbol', 'items.doc-emoji', 'document.latex.inline', 'common.standard', 'common.text', 'number-format.text', 'page-settings.margin-top', 'colors.orange'],
    'es-ES': ['workspace.zoom', 'common.no'],
    'fr-FR': ['sheet.validation.preset.option1', 'sheet.validation.preset.option2', 'workspace.theme-orange', 'workspace.direction', 'options.sheet.command.set-number-format.date', 'items.doc-orientation', 'document.code-block.source', 'common.date', 'common.portrait', 'sparkline.minimum', 'number-format.date', 'validation.type.date', 'content-control.type.date', 'colors.orange'],
    'id-ID': ['tabs.data'],
    'it-IT': ['sheet.validation.preset.no', 'workspace.zoom', 'items.sheet.operation.set-zoom', 'items.doc-emoji', 'items.doc-zoom', 'common.no'],
    'pl-PL': ['workspace.region', 'items.doc-link', 'items.doc-symbol', 'items.doc-emoji'],
    'pt-BR': ['workspace.zoom', 'items.sheet.operation.set-zoom', 'items.doc-emoji', 'items.doc-zoom'],
    'sk-SK': ['items.sheet.data.filter', 'items.sheet.operation.set-zoom', 'items.sheet.operation.open-function.category-3', 'options.sheet.command.set-number-format.text', 'items.doc-symbol', 'items.doc-emoji', 'items.doc-zoom', 'document.latex.inline', 'common.text', 'sparkline.minimum', 'number-format.text'],
  }

  for (const locale of expected) {
    const allowedIdentical = new Set(identicalTerms[locale] ?? [])
    const untranslated = productionKeys.filter(key => !messages[locale][key] || (messages[locale][key] === messages['en-US'][key] && !allowedIdentical.has(key)))
    assert.deepEqual(untranslated, [], `${locale} has English fallbacks: ${untranslated.join(', ')}`)
  }
})

test('localized production Ribbons use a non-English catalog value for every visible display string', () => {
  const sheetTabs = createSheetRibbon({
    canUndo: true, canRedo: true, hasSheet: true, canMerge: true, canUnmerge: true,
    canDeleteRow: true, canDeleteColumn: true, chartAvailable: true, dataValidationAvailable: true, canSort: true,
    fontFamily: 'Arial', fontSize: 11, numberFormat: 'general', bold: false, italic: false, underline: false,
    wrap: true, align: 'left', gridlines: true, frozen: false, zoom: 100,
  })
  const docState = { marks: {}, mixedMarks: [], paragraph: { align: 'left' }, hasSelection: false }
  const docTabs = createDocumentRibbon({
    state: docState, canUndo: true, canRedo: true, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true,
  })
  const messages = createOfficeMessages()

  const missing = new Set()
  for (const source of [sheetTabs, docTabs]) for (const tab of source) {
    if (!messages['en-US'][`tabs.${tab.id}`]) missing.add(`tabs.${tab.id}: ${tab.title}`)
    for (const group of tab.groups) {
      if (!messages['en-US'][`doc.groups.${group.id}`] && !messages['en-US'][`groups.${group.id}`]) missing.add(`groups.${group.id}: ${group.title}`)
      for (const item of group.items) {
        if (!messages['en-US'][`doc.items.${item.id}`] && !messages['en-US'][`items.${item.id}`]) missing.add(`${item.id}: ${item.title}`)
      }
    }
  }
  assert.deepEqual([...missing], [], 'every Ribbon entry requires a catalog key')
  for (const locale of supportedOfficeLocales.filter(value => value !== 'en-US')) {
    for (const [namespace, source] of [['sheet', sheetTabs], ['doc', docTabs]]) {
      const localized = localizeRibbon(source, namespace, createOfficeTranslator(locale))
      for (const tab of localized) {
        assert.equal(tab.title, messages[locale][`tabs.${tab.id}`], `${locale} tab ${tab.id}`)
        for (const group of tab.groups) {
          assert.equal(group.title, messages[locale][`doc.groups.${group.id}`] ?? messages[locale][`groups.${group.id}`], `${locale} group ${group.id}`)
          for (const item of group.items) {
            assert.equal(item.title, messages[locale][`doc.items.${item.id}`] ?? messages[locale][`items.${item.id}`], `${locale} item ${item.id}`)
            if (item.id === 'sheet.menu.font-script') for (const child of item.children) {
              assert.equal(child.title, messages[locale][`items.${child.id}`], `${locale} script ${child.id}`)
            }
            const original = source.find(candidate => candidate.id === tab.id)?.groups
              .find(candidate => candidate.id === group.id)?.items.find(candidate => candidate.id === item.id)
            for (const [index, option] of (item.options ?? []).entries()) {
              const key = `options.${namespace}.${item.id}.${String(option.value)}`
              const expected = messages[locale][key] ?? original?.options?.[index]?.label
              assert.equal(option.label, expected, `${locale} option ${item.id}`)
            }
          }
        }
      }
    }
  }
})

test('locale lookup uses feature translations and falls back to English before the caller text', () => {
  const arabic = createOfficeTranslator('ar-SA')
  const french = createOfficeTranslator('fr-FR')
  assert.equal(arabic('sheet.items.sheet.command.paste', '粘贴'), 'لصق')
  assert.equal(french('doc.items.doc-copy', '复制'), 'Copier')
  assert.equal(arabic('core.workspace.rename', 'Rename'), 'إعادة تسمية')
})
