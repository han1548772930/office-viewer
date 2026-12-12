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

// Apache-2.0 Univer 1.6.3 sheets-formula-ui catalogue captions.
const catalogKeys = ['title', 'all', 'search', 'syntax', 'confirm'] as const
const catalogLabels: Record<OfficeLocale, readonly string[]> = {
  'ar-SA': ['دوال', 'كل الدوال', 'البحث عن دالة', 'الصيغة', 'تأكيد'],
  'ca-ES': ['Funcions', 'Totes les funcions', 'Cerca funció', 'SINTAXI', 'Confirma'],
  'de-DE': ['Funktionen', 'Alle Funktionen', 'Funktion suchen', 'SYNTAX', 'Bestätigen'],
  'en-US': ['Functions', 'All Functions', 'Search function', 'SYNTAX', 'Confirm'],
  'es-ES': ['Funciones', 'Todas las funciones', 'Buscar función', 'SINTAXIS', 'Confirmar'],
  'fa-IR': ['توابع', 'همه توابع', 'جستجوی تابع', 'سینتکس', 'تایید'],
  'fr-FR': ['Fonctions', 'Toutes les fonctions', 'Rechercher une fonction', 'SYNTAXE', 'Confirmer'],
  'id-ID': ['Fungsi', 'Semua Fungsi', 'Cari fungsi', 'SINTAKS', 'Konfirmasi'],
  'it-IT': ['Funzioni', 'Tutte le funzioni', 'Cerca funzione', 'SINTASSI', 'Conferma'],
  'ja-JP': ['関数', 'すべての関数', '関数を検索', '構文', 'OK'],
  'ko-KR': ['함수', '모든 함수', '함수 검색', '구문', '확인'],
  'pl-PL': ['Funkcje', 'Wszystkie funkcje', 'Wyszukaj funkcję', 'SKŁADNIA', 'Potwierdź'],
  'pt-BR': ['Funções', 'Todas as Funções', 'Pesquisar função', 'SINTAXE', 'Confirmar'],
  'ru-RU': ['Функции', 'Все функции', 'Поиск функции', 'СИНТАКСИС', 'Подтвердить'],
  'sk-SK': ['Funkcie', 'Všetky funkcie', 'Hľadať funkciu', 'SYNTAX', 'Potvrdiť'],
  'vi-VN': ['Hàm', 'Tất cả các hàm', 'Tìm kiếm hàm', 'Cú pháp', 'Áp dụng'],
  'zh-CN': ['函数', '全部函数', '搜索函数', '语法', '应用'],
  'zh-HK': ['函數', '全部函數', '搜尋函數', '語法', '應用'],
  'zh-TW': ['函數', '全部函數', '搜尋函數', '語法', '應用'],
}

/** Preserve the old entry IDs while resolving their captions by category meaning. */
export function completeSheetFunctionCategoryMessages(messages: Record<string, string>, locale: OfficeLocale): void {
  catalogKeys.forEach((key, index) => { messages['function-catalog.' + key] = catalogLabels[locale][index]! })
  const legacy = [0, 6, 1, 3, 4, 5, 2].map(index => messages[`items.sheet.operation.open-function.category-${index}`]!)
  const captions = [...legacy, ...additional[locale]]
  if (locale === 'zh-CN') captions.splice(0, 7, '常用与统计', '财务', '逻辑', '文本', '日期与时间', '查找与引用', '数学')
  Object.values(SHEET_FUNCTION_CATEGORY_KEYS).forEach((key, index) => {
    messages[`function-categories.${key}`] = captions[index]!
    messages[`items.sheet.operation.open-function.category-${index}`] = captions[index]!
  })
}
