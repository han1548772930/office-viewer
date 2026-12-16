import type { OfficeLocale } from './regional-settings'
import { completeSheetFunctionCategoryMessages } from './sheet-function-category-labels'
import { sheetLayerLocales } from './sheets/locales/layers.ts'

const aliases: Record<string, string> = {
  'items.sheet.menu.horizontal-align': 'groups.layout',
  'items.sheet.menu.text-wrap': 'items.sheet.command.toggle-wrap',
  'items.sheet.menu.merge': 'items.sheet.command.merge',
  'items.sheet.number-format.percent': 'options.sheet.command.set-number-format.percent',
  'items.sheet.number-format.currency': 'options.sheet.command.set-number-format.currency',
  'items.base-ui.operation.toggle-shortcut-panel': 'shortcut-panel.title',
  'items.ui.operation.open-feature-search': 'feature-search.title',
  'items.sheet.menu.print': 'items.doc-print',
  'items.sheet.menu.image': 'items.doc-image',
  'items.sheet.operation.insert-hyperlink': 'items.doc-link',
  'items.sheet.operation.open-sparkline-selector': 'items.sheet.operation.open-sparkline',
  'items.sheet.menu.sort': 'groups.sort',
  'items.sheet.operation.open-table-selector': 'items.doc-table',
  'items.sheets-formula-ui.operation.calculation-options': 'groups.calculation-options',
  'items.doc-format-painter': 'ui.formatPainter',
  'items.doc-clear-format': 'ui.clearFormatting',
  'items.docs-history-ui.operation.open': 'docs-history-ui.menu.history',
  'items.sheet.pivot-chart.insert': 'sheet.pivot-chart.insert',
  'items.sheet.operation.open-pivot-table-range-selector-panel': 'sheet.items.sheet.operation.open-pivot',
  'items.sheet.operation.open-pivot': 'sheet.pivot-table.settings',
  'items.sheet.operation.open-shape-object-list-panel': 'drawing-ui.objectListPanel.title',
  'items.doc-extra-styles': 'items.doc-block-style',
  'items.doc-insert-quote': 'options.doc.doc-block-style.quote',
  'items.sheet.command.reset-text-color': 'sheet.color.reset-text',
  'items.sheet.command.reset-background-color': 'sheet.color.no-fill',
  'items.sheet.menu.data-validation': 'sheet.validation.quick-title',
  'items.sheet.operation.add-data-validation': 'conditional.add',
  'items.sheet.command.toggle-superscript': 'items.doc-superscript',
  'items.sheet.command.toggle-subscript': 'items.doc-subscript',
}

const fontScript: Record<OfficeLocale, readonly [string, string]> = {
  'ar-SA': ['مرتفع ومنخفض', 'خط الأساس العادي'],
  'ca-ES': ['Superíndex i subíndex', 'Línia de base normal'],
  'de-DE': ['Hoch- und tiefgestellt', 'Normale Grundlinie'],
  'en-US': ['Superscript and Subscript', 'Normal Baseline'],
  'es-ES': ['Superíndice y subíndice', 'Línea de base normal'],
  'fa-IR': ['بالانویس و زیرنویس', 'خط مبنای معمولی'],
  'fr-FR': ['Exposant et indice', 'Ligne de base normale'],
  'id-ID': ['Superskrip dan Subskrip', 'Garis Dasar Normal'],
  'it-IT': ['Apice e pedice', 'Linea di base normale'],
  'ja-JP': ['上付き文字と下付き文字', '標準のベースライン'],
  'ko-KR': ['위 첨자 및 아래 첨자', '일반 기준선'],
  'pl-PL': ['Indeks górny i dolny', 'Zwykła linia bazowa'],
  'pt-BR': ['Sobrescrito e subscrito', 'Linha de base normal'],
  'ru-RU': ['Надстрочный и подстрочный', 'Обычная базовая линия'],
  'sk-SK': ['Horný a dolný index', 'Normálna základná línia'],
  'vi-VN': ['Chỉ số trên và chỉ số dưới', 'Đường cơ sở bình thường'],
  'zh-CN': ['上下标', '普通基线'],
  'zh-HK': ['上下標', '普通基線'],
  'zh-TW': ['上下標', '普通基線'],
}

const media: Record<OfficeLocale, string> = {
  'ar-SA': 'الوسائط', 'ca-ES': 'Multimèdia', 'de-DE': 'Medien', 'en-US': 'Media', 'es-ES': 'Multimedia',
  'fa-IR': 'رسانه', 'fr-FR': 'Médias', 'id-ID': 'Media', 'it-IT': 'Contenuti multimediali', 'ja-JP': 'メディア',
  'ko-KR': '미디어', 'pl-PL': 'Multimedia', 'pt-BR': 'Multimédia', 'ru-RU': 'Мультимедиа', 'sk-SK': 'Médiá',
  'vi-VN': 'Phương tiện', 'zh-CN': '媒体', 'zh-HK': '媒體', 'zh-TW': '媒體',
}

const changeChartType: Record<OfficeLocale, string> = {
  'ar-SA': 'تغيير نوع المخطط', 'ca-ES': 'Canvia el tipus de gràfic', 'de-DE': 'Diagrammtyp ändern',
  'en-US': 'Change Chart Type', 'es-ES': 'Cambiar tipo de gráfico', 'fa-IR': 'تغییر نوع نمودار',
  'fr-FR': 'Modifier le type de graphique', 'id-ID': 'Ubah Jenis Bagan', 'it-IT': 'Cambia tipo di grafico',
  'ja-JP': 'グラフの種類を変更', 'ko-KR': '차트 종류 변경', 'pl-PL': 'Zmień typ wykresu',
  'pt-BR': 'Alterar Tipo de Gráfico', 'ru-RU': 'Изменить тип диаграммы', 'sk-SK': 'Zmeniť typ grafu',
  'vi-VN': 'Thay đổi loại biểu đồ', 'zh-CN': '更改图表类型', 'zh-HK': '變更圖表類型', 'zh-TW': '變更圖表類型',
}

const groups: Record<OfficeLocale, readonly [string, string, string, string]> = {
  'ar-SA': ['أخرى', 'تنظيم البيانات', 'أدوات', 'كتل متقدمة'],
  'ca-ES': ['Altres', 'Organització de dades', 'Eines', 'Blocs avançats'],
  'de-DE': ['Weitere', 'Datenorganisation', 'Werkzeuge', 'Erweiterte Blöcke'],
  'en-US': ['Other', 'Data Organization', 'Tools', 'Advanced Blocks'],
  'es-ES': ['Otros', 'Organización de datos', 'Herramientas', 'Bloques avanzados'],
  'fa-IR': ['سایر', 'سازمان‌دهی داده‌ها', 'ابزارها', 'بلوک‌های پیشرفته'],
  'fr-FR': ['Autres', 'Organisation des données', 'Outils', 'Blocs avancés'],
  'id-ID': ['Lainnya', 'Pengelolaan Data', 'Alat', 'Blok Lanjutan'],
  'it-IT': ['Altro', 'Organizzazione dei dati', 'Strumenti', 'Blocchi avanzati'],
  'ja-JP': ['その他', 'データの整理', 'ツール', '高度なブロック'],
  'ko-KR': ['기타', '데이터 정리', '도구', '고급 블록'],
  'pl-PL': ['Inne', 'Organizacja danych', 'Narzędzia', 'Zaawansowane bloki'],
  'pt-BR': ['Outros', 'Organização de dados', 'Ferramentas', 'Blocos avançados'],
  'ru-RU': ['Прочее', 'Организация данных', 'Инструменты', 'Расширенные блоки'],
  'sk-SK': ['Ďalšie', 'Usporiadanie údajov', 'Nástroje', 'Rozšírené bloky'],
  'vi-VN': ['Khác', 'Tổ chức dữ liệu', 'Công cụ', 'Khối nâng cao'],
  'zh-CN': ['其他', '数据整理', '工具', '高级块'],
  'zh-HK': ['其他', '資料整理', '工具', '進階區塊'],
  'zh-TW': ['其他', '資料整理', '工具', '進階區塊'],
}

const english: Record<string, string> = {
  'items.sheet.command.menu-insert-shape': 'Shapes',
  'items.sheet.command.add-data-bar-conditional-rule': 'Data Bars',
  'items.sheet.command.add-icon-set-conditional-rule': 'Icon Sets',
  'items.sheet.toolbar.dimension-outline.group': 'Group',
  'items.sheet.menu.outline-details': 'Group Details',
  'items.sheet.operation.open-outline-settings': 'Outline Settings',
  'items.sheet.operation.open-function.category-8': 'Engineering',
  'items.sheet.operation.open-function.category-9': 'Information',
  'items.sheet.operation.open-function.category-10': 'Database',
  'items.sheet.menu.worksheet-background-image': 'Background Image',
  'items.sheet.menu.watermark': 'Watermark',
  'items.doc-font-assets': 'Document Fonts',
  'items.doc.command.menu-insert-shape': 'Shapes',
  'items.doc-bookmarks': 'Bookmarks',
  'items.doc-insert-callout': 'Callout',
  'items.doc-insert-column-group': 'Column Group',
  'items.doc.operation.open-shape-object-list-panel': 'Object List',
  'items.doc-insert-chart': 'Chart',
  'items.doc-author-watermark': 'Author Watermark',
}

const chinese: Record<string, string> = {
  'items.sheet.menu.horizontal-align': '水平对齐',
  'items.sheet.command.menu-insert-shape': '形状',
  'items.sheet.command.add-data-bar-conditional-rule': '数据条',
  'items.sheet.command.add-icon-set-conditional-rule': '图标集',
  'items.sheet.toolbar.dimension-outline.group': '组合',
  'items.sheet.menu.outline-details': '分组显示',
  'items.sheet.operation.open-outline-settings': '大纲设置',
  'items.sheet.operation.open-function.category-8': '工程',
  'items.sheet.operation.open-function.category-9': '信息',
  'items.sheet.operation.open-function.category-10': '数据库',
  'items.sheet.menu.worksheet-background-image': '背景图',
  'items.sheet.menu.watermark': '水印',
  'items.doc-font-assets': '文档字体资源',
  'items.doc.command.menu-insert-shape': '形状',
  'items.doc-bookmarks': '书签',
  'items.doc-insert-callout': '标注块',
  'items.doc-insert-column-group': '多栏组',
  'items.doc.operation.open-shape-object-list-panel': '对象列表',
  'items.doc-insert-chart': '图表',
  'items.doc-author-watermark': '作者水印',
}

/** Entry aliases follow their existing translated feature, without falling
 * through to the Chinese literals used to construct the source Ribbon. */
export function completeRibbonMessages(messages: Record<string, string>, locale: OfficeLocale): void {
  // The insertion menu and context menu still use the namespaced Pivot Table
  // caption. The open-pivot command itself now opens the settings panel.
  messages['sheet.items.sheet.operation.open-pivot'] ??= messages['items.sheet.operation.open-pivot']!
  messages['drawing-ui.objectListPanel.title'] = sheetLayerLocales[locale]!.title
  if (locale === 'fr-FR') messages['items.sheet.operation.open-range-protection'] = 'Protéger la plage'
  messages['items.sheet.menu.change-chart-type'] = changeChartType[locale]
  messages['groups.media'] = media[locale]
  messages['items.sheet.menu.font-script'] = fontScript[locale][0]
  messages['items.sheet.command.set-font-script'] = fontScript[locale][1]
  for (const [index, key] of ['shape-objects', 'organization', 'data-tools', 'doc-insert-structured-blocks'].entries()) {
    messages[`groups.${key}`] = groups[locale][index]!
  }
  for (const [key, value] of Object.entries(english)) messages[key] ??= value
  for (const [key, source] of Object.entries(aliases)) if (messages[source]) messages[key] = messages[source]
  if (locale === 'zh-CN') Object.assign(messages, chinese)
  completeSheetFunctionCategoryMessages(messages, locale)
}
