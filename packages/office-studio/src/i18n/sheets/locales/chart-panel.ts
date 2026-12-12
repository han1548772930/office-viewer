// Sheets chart editor shell. The shared chart field editor owns its own field labels.
type Labels = readonly [title: string, data: string, style: string]
const labels: Record<string, Labels> = {
  'ar-SA': ['محرر المخطط', 'إعداد', 'تخصيص'],
  'ca-ES': ['Editor de gràfics', 'Configurar', 'Personalitzar'],
  'de-DE': ['Diagramm-Editor', 'Einrichten', 'Anpassen'],
  'en-US': ['Chart editor', 'Setup', 'Customize'],
  'es-ES': ['Editor de gráficos', 'Configurar', 'Personalizar'],
  'fa-IR': ['ویرایش نمودار', 'تنظیم نمودار', 'سفارشی‌سازی نمودار'],
  'fr-FR': ['Éditeur de graphique', 'Configurer', 'Personnaliser'],
  'id-ID': ['Editor grafik', 'Pengaturan', 'Kustomisasi'],
  'it-IT': ['Editor grafico', 'Configura', 'Personalizza'],
  'ja-JP': ['グラフエディター', '設定', 'カスタマイズ'],
  'ko-KR': ['차트 편집', '설정', '사용자 지정'],
  'pl-PL': ['Edytor wykresów', 'Konfiguracja', 'Dostosuj'],
  'pt-BR': ['Editor de gráfico', 'Configurar', 'Personalizar'],
  'ru-RU': ['Редактор диаграмм', 'Настройка', 'Настроить'],
  'sk-SK': ['Editor grafu', 'Nastavenie', 'Prispôsobiť'],
  'vi-VN': ['Biên tập biểu đồ', 'Thiết lập', 'Tùy chỉnh'],
  'zh-CN': ['编辑图表', '类型与数据', '自定义样式'],
  'zh-HK': ['編輯圖表', '設定圖表', '自訂圖表'],
  'zh-TW': ['編輯圖表', '設定圖表', '自訂圖表'],
}
export function sheetChartPanelLabels(locale = 'zh-CN') {
  const [title, data, style] = labels[locale] ?? labels['en-US']!
  return { title, tabs: [{ key: 'data', label: data }, { key: 'style', label: style }] }
}
