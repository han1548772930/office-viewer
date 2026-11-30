import type { OfficeLocale } from './regional-settings'

export const SHEET_FUNCTION_CATEGORY_KEYS: Readonly<Record<string, string>> = {
  '常用与统计': 'common', 财务: 'financial', 逻辑: 'logical', 文本: 'text', '日期与时间': 'date-time',
  '查找与引用': 'lookup-reference', 数学: 'math', 统计: 'statistical', 工程: 'engineering', 信息: 'information', 数据库: 'database',
}
const additional: Record<OfficeLocale, readonly [string, string, string, string]> = {
  'ar-SA': ['إحصائية', 'هندسية', 'معلومات', 'قاعدة البيانات'],
  'ca-ES': ['Estadístiques', 'Enginyeria', 'Informació', 'Base de dades'],
  'de-DE': ['Statistik', 'Technik', 'Informationen', 'Datenbank'],
  'en-US': ['Statistical', 'Engineering', 'Information', 'Database'],
  'es-ES': ['Estadísticas', 'Ingeniería', 'Información', 'Base de datos'],
  'fa-IR': ['آماری', 'مهندسی', 'اطلاعات', 'پایگاه داده'],
  'fr-FR': ['Statistiques', 'Ingénierie', 'Informations', 'Base de données'],
  'id-ID': ['Statistik', 'Teknik', 'Informasi', 'Basis data'],
  'it-IT': ['Statistiche', 'Ingegneria', 'Informazioni', 'Database'],
  'ja-JP': ['統計', 'エンジニアリング', '情報', 'データベース'],
  'ko-KR': ['통계', '공학', '정보', '데이터베이스'],
  'pl-PL': ['Statystyczne', 'Inżynierskie', 'Informacje', 'Baza danych'],
  'pt-BR': ['Estatística', 'Engenharia', 'Informações', 'Banco de dados'],
  'ru-RU': ['Статистические', 'Инженерные', 'Информация', 'База данных'],
  'sk-SK': ['Štatistické', 'Inžinierske', 'Informácie', 'Databáza'],
  'vi-VN': ['Thống kê', 'Kỹ thuật', 'Thông tin', 'Cơ sở dữ liệu'],
  'zh-CN': ['统计', '工程', '信息', '数据库'],
  'zh-HK': ['統計', '工程', '資訊', '資料庫'],
  'zh-TW': ['統計', '工程', '資訊', '資料庫'],
}

/** Preserve the old entry IDs while resolving their captions by category meaning. */
export function completeSheetFunctionCategoryMessages(messages: Record<string, string>, locale: OfficeLocale): void {
  const legacy = [0, 6, 1, 3, 4, 5, 2].map(index => messages[`items.sheet.operation.open-function.category-${index}`]!)
  const captions = [...legacy, ...additional[locale]]
  if (locale === 'zh-CN') captions.splice(0, 7, '常用与统计', '财务', '逻辑', '文本', '日期与时间', '查找与引用', '数学')
  Object.values(SHEET_FUNCTION_CATEGORY_KEYS).forEach((key, index) => {
    messages[`function-categories.${key}`] = captions[index]!
    messages[`items.sheet.operation.open-function.category-${index}`] = captions[index]!
  })
}
