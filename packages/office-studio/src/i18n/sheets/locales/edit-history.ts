import type { OfficeLocale } from '../../office-i18n.ts'

// Short labels observed in sheets-history-ui 1.6.3 locale/* loader.panel.title.
// Source identities and static REA limits: .codex-artifacts/univer-1.6.3/rea-sheets-alignment-evidence.json.
const labels: Record<OfficeLocale, string> = {
  'ar-SA': 'سجل التحرير', 'ca-ES': "Historial d'edicions", 'de-DE': 'Bearbeitungsverlauf', 'en-US': 'Edit History',
  'es-ES': 'Historial de ediciones', 'fa-IR': 'تاریخچه ویرایش', 'fr-FR': 'Historique des modifications', 'id-ID': 'Riwayat Edit',
  'it-IT': 'Cronologia modifiche', 'ja-JP': '編集履歴', 'ko-KR': '편집 기록', 'pl-PL': 'Historia edycji',
  'pt-BR': 'Histórico de Edição', 'ru-RU': 'История изменений', 'sk-SK': 'História úprav', 'vi-VN': 'Lịch sử chỉnh sửa',
  'zh-CN': '历史记录', 'zh-HK': '編輯歷程', 'zh-TW': '編輯歷程',
}

export const sheetEditHistoryLocales = Object.fromEntries<Record<string, string>>(Object.entries(labels).map(([locale, label]) => [locale, {
  'sheets-history-ui.loader.panel.title': label,
  'items.sheets-history-ui.operation.open': label,
}])) as Record<OfficeLocale, Record<string, string>>
