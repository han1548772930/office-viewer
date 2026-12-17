import { headerFooterRibbonMessages } from './header-footer-ribbon.ts'

const reviewed: Partial<Record<string, Record<string, string>>> = {
  'ar-SA': { 'items.doc-bullet': 'قائمة نقطية', 'header-footer.fields': 'حقول الصفحات', 'header-footer.insert-page-header': 'إدراج رقم الصفحة في الرأس', 'header-footer.insert-page-footer': 'إدراج رقم الصفحة في التذييل', 'header-footer.insert-total-pages': 'إدراج إجمالي الصفحات' }, 'ca-ES': { 'items.doc-bullet': 'Llista amb pics', 'header-footer.fields': 'Camps de pàgina', 'header-footer.insert-page-header': 'Insereix el número de pàgina a la capçalera', 'header-footer.insert-page-footer': 'Insereix el número de pàgina al peu', 'header-footer.insert-total-pages': 'Insereix el total de pàgines' },
  'de-DE': { 'items.doc-bullet': 'Aufzählung', 'header-footer.fields': 'Seitenfelder', 'header-footer.insert-page-header': 'Aktuelle Seitenzahl in Kopfzeile einfügen', 'header-footer.insert-page-footer': 'Aktuelle Seitenzahl in Fußzeile einfügen', 'header-footer.insert-total-pages': 'Gesamtseitenzahl einfügen' }, 'es-ES': { 'items.doc-bullet': 'Viñetas', 'header-footer.fields': 'Campos de página', 'header-footer.insert-page-header': 'Insertar página actual en el encabezado', 'header-footer.insert-page-footer': 'Insertar página actual en el pie', 'header-footer.insert-total-pages': 'Insertar número total de páginas' },
  'fa-IR': { 'items.doc-bullet': 'فهرست نشانه‌دار', 'header-footer.fields': 'فیلدهای صفحه', 'header-footer.insert-page-header': 'درج شماره صفحه در سربرگ', 'header-footer.insert-page-footer': 'درج شماره صفحه در پابرگ', 'header-footer.insert-total-pages': 'درج تعداد کل صفحه‌ها' }, 'fr-FR': { 'items.doc-bullet': 'Liste à puces', 'header-footer.fields': 'Champs de page', 'header-footer.insert-page-header': 'Insérer la page actuelle dans l’en-tête', 'header-footer.insert-page-footer': 'Insérer la page actuelle dans le pied de page', 'header-footer.insert-total-pages': 'Insérer le nombre total de pages' },
  'id-ID': { 'items.doc-bullet': 'Daftar berpoin', 'header-footer.fields': 'Bidang halaman', 'header-footer.insert-page-header': 'Sisipkan nomor halaman di header', 'header-footer.insert-page-footer': 'Sisipkan nomor halaman di footer', 'header-footer.insert-total-pages': 'Sisipkan jumlah halaman' }, 'it-IT': { 'items.doc-bullet': 'Elenco puntato', 'header-footer.fields': 'Campi pagina', 'header-footer.insert-page-header': 'Inserisci il numero di pagina nell’intestazione', 'header-footer.insert-page-footer': 'Inserisci il numero di pagina nel piè di pagina', 'header-footer.insert-total-pages': 'Inserisci il numero totale di pagine' },
  'ja-JP': { 'items.doc-bullet': '箇条書き', 'header-footer.fields': 'ページフィールド', 'header-footer.insert-page-header': 'ヘッダーに現在のページ番号を挿入', 'header-footer.insert-page-footer': 'フッターに現在のページ番号を挿入', 'header-footer.insert-total-pages': '総ページ数を挿入' }, 'ko-KR': { 'items.doc-bullet': '글머리 기호', 'header-footer.fields': '페이지 필드', 'header-footer.insert-page-header': '머리글에 현재 페이지 번호 삽입', 'header-footer.insert-page-footer': '바닥글에 현재 페이지 번호 삽입', 'header-footer.insert-total-pages': '총 페이지 수 삽입' },
  'pl-PL': { 'items.doc-bullet': 'Lista punktowana', 'header-footer.fields': 'Pola strony', 'header-footer.insert-page-header': 'Wstaw bieżący numer strony w nagłówku', 'header-footer.insert-page-footer': 'Wstaw bieżący numer strony w stopce', 'header-footer.insert-total-pages': 'Wstaw łączną liczbę stron' }, 'pt-BR': { 'items.doc-bullet': 'Lista com marcadores', 'header-footer.fields': 'Campos de página', 'header-footer.insert-page-header': 'Inserir página atual no cabeçalho', 'header-footer.insert-page-footer': 'Inserir página atual no rodapé', 'header-footer.insert-total-pages': 'Inserir total de páginas' },
  'ru-RU': { 'items.doc-bullet': 'Маркированный список', 'header-footer.fields': 'Поля страницы', 'header-footer.insert-page-header': 'Вставить номер текущей страницы в верхний колонтитул', 'header-footer.insert-page-footer': 'Вставить номер текущей страницы в нижний колонтитул', 'header-footer.insert-total-pages': 'Вставить общее число страниц' }, 'sk-SK': { 'items.doc-bullet': 'Zoznam s odrážkami', 'items.doc-section-break-evenPage': 'Párna strana', 'content-control.type.comboBox': 'Kombinované pole', 'header-footer.fields': 'Polia strany', 'header-footer.insert-page-header': 'Vložiť aktuálnu stranu do hlavičky', 'header-footer.insert-page-footer': 'Vložiť aktuálnu stranu do päty', 'header-footer.insert-total-pages': 'Vložiť celkový počet strán' },
  'vi-VN': { 'items.doc-bullet': 'Danh sách dấu đầu dòng', 'header-footer.fields': 'Trường trang', 'header-footer.insert-page-header': 'Chèn số trang hiện tại vào đầu trang', 'header-footer.insert-page-footer': 'Chèn số trang hiện tại vào chân trang', 'header-footer.insert-total-pages': 'Chèn tổng số trang' }, 'zh-CN': { 'items.doc-bullet': '项目符号列表', 'header-footer.fields': '页码字段', 'header-footer.insert-page-header': '在页眉插入当前页码', 'header-footer.insert-page-footer': '在页脚插入当前页码', 'header-footer.insert-total-pages': '在页脚插入总页数' },
  'zh-HK': { 'items.doc-header-footer': '頁首及頁尾', 'items.doc-bullet': '項目符號清單', 'header-footer.fields': '頁碼欄位', 'header-footer.insert-page-header': '在頁首插入目前頁碼', 'header-footer.insert-page-footer': '在頁尾插入目前頁碼', 'header-footer.insert-total-pages': '在頁尾插入總頁數' }, 'zh-TW': { 'items.doc-header-footer': '頁首及頁尾', 'items.doc-bullet': '項目符號清單', 'header-footer.fields': '頁碼欄位', 'header-footer.insert-page-header': '在頁首插入目前頁碼', 'header-footer.insert-page-footer': '在頁尾插入目前頁碼', 'header-footer.insert-total-pages': '在頁尾插入總頁數' },
}

// Outline titles from Univer docs-ui/src/locale @ 6a0969cc (Apache-2.0).
const outlineTitles: Record<string, string> = {
  'ar-SA': 'مخطط المستند',
  'ca-ES': 'Esquema del document',
  'de-DE': 'Dokumentgliederung',
  'en-US': 'Outline',
  'es-ES': 'Esquema del documento',
  'fa-IR': 'طرح کلی سند',
  'fr-FR': 'Plan du document',
  'id-ID': 'Kerangka dokumen',
  'it-IT': 'Struttura del documento',
  'ja-JP': 'ドキュメントのアウトライン',
  'ko-KR': '문서 개요',
  'pl-PL': 'Konspekt dokumentu',
  'pt-BR': 'Estrutura do documento',
  'ru-RU': 'Структура документа',
  'sk-SK': 'Osnova dokumentu',
  'vi-VN': 'Dàn ý tài liệu',
  'zh-CN': '文档大纲',
  'zh-HK': '文件大綱',
  'zh-TW': '文件大綱',
}

// Fixed Univer ui/src/menu/format-painter.menu.ts and ui/src/locale @ 6a0969cc.
const formatLabels: Record<string, Record<string, string>> = {
  'ar-SA': { 'ui.formatPainter': 'نسخ التنسيق', 'ui.clearFormatting': 'مسح التنسيق' },
  'ca-ES': { 'ui.formatPainter': 'Copia el format', 'ui.clearFormatting': 'Esborra el format' },
  'de-DE': { 'ui.formatPainter': 'Format übertragen', 'ui.clearFormatting': 'Formatierung löschen' },
  'en-US': { 'ui.formatPainter': 'Format Painter', 'ui.clearFormatting': 'Clear formatting' },
  'es-ES': { 'ui.formatPainter': 'Copiar formato', 'ui.clearFormatting': 'Borrar formato' },
  'fa-IR': { 'ui.formatPainter': 'کپی قالب‌بندی', 'ui.clearFormatting': 'پاک کردن قالب\u200Cبندی' },
  'fr-FR': { 'ui.formatPainter': 'Reproduire la mise en forme', 'ui.clearFormatting': 'Effacer la mise en forme' },
  'id-ID': { 'ui.formatPainter': 'Salin Format', 'ui.clearFormatting': 'Hapus pemformatan' },
  'it-IT': { 'ui.formatPainter': 'Copia formato', 'ui.clearFormatting': 'Cancella formattazione' },
  'ja-JP': { 'ui.formatPainter': '書式のコピー', 'ui.clearFormatting': '書式をクリア' },
  'ko-KR': { 'ui.formatPainter': '서식 복사', 'ui.clearFormatting': '서식 지우기' },
  'pl-PL': { 'ui.formatPainter': 'Malarz formatów', 'ui.clearFormatting': 'Wyczyść formatowanie' },
  'pt-BR': { 'ui.formatPainter': 'Pincel de Formatação', 'ui.clearFormatting': 'Limpar formatação' },
  'ru-RU': { 'ui.formatPainter': 'Формат по образцу', 'ui.clearFormatting': 'Очистить форматирование' },
  'sk-SK': { 'ui.formatPainter': 'Kopírovať formát', 'ui.clearFormatting': 'Vymazať formátovanie' },
  'vi-VN': { 'ui.formatPainter': 'Sao chép định dạng', 'ui.clearFormatting': 'Xóa định dạng' },
  'zh-CN': { 'ui.formatPainter': '格式刷', 'ui.clearFormatting': '清除格式' },
  'zh-HK': { 'ui.formatPainter': '複製格式', 'ui.clearFormatting': '清除格式' },
  'zh-TW': { 'ui.formatPainter': '複製格式', 'ui.clearFormatting': '清除格式' },
}

// Labels for the retained project repeating-row extension group. Its command
// uses the existing SDT capability, permission and content-history path.
const contentControlExtensionTitles: Record<string, string> = {
  'ar-SA': 'إضافات',
  'ca-ES': 'Extensions',
  'de-DE': 'Erweiterungen',
  'en-US': 'Extensions',
  'es-ES': 'Extensiones',
  'fa-IR': 'افزونه‌ها',
  'fr-FR': 'Extensions',
  'id-ID': 'Ekstensi',
  'it-IT': 'Estensioni',
  'ja-JP': '拡張',
  'ko-KR': '확장',
  'pl-PL': 'Rozszerzenia',
  'pt-BR': 'Extensões',
  'ru-RU': 'Расширения',
  'sk-SK': 'Rozšírenia',
  'vi-VN': 'Tiện ích mở rộng',
  'zh-CN': '扩展',
  'zh-HK': '擴充',
  'zh-TW': '擴充',
}

export const reviewedDocsTranslations = Object.fromEntries(Object.entries(headerFooterRibbonMessages)
  .map(([locale, messages]) => [locale, { ...reviewed[locale], ...formatLabels[locale], ...messages,
    'docs-ui.outline.title': outlineTitles[locale]!, 'groups.content-control-extensions': contentControlExtensionTitles[locale]! }]))
