// One-time documentation consolidation; no product/test code is executed.
const fs = require('node:fs')
const path = require('node:path')
const { execFileSync } = require('node:child_process')
const root = path.resolve('docs/feature-evidence')
const files = fs.readdirSync(root).filter(file => file.endsWith('.md'))
const source = new Map(files.map(file => [file, fs.readFileSync(path.join(root, file), 'utf8').replace(/\r\n/g, '\n')]))
const claimed = new Set()
const groups = []
function take(name, title, select) {
  const members = files.filter(file => !claimed.has(file) && select(file)).sort()
  if (members.length < 2) throw new Error(`Not a consolidation: ${name} (${members.length})`)
  if (files.includes(`${name}.md`)) throw new Error(`Destination exists: ${name}`)
  members.forEach(file => claimed.add(file))
  groups.push({ file: `${name}.md`, title, members })
}
const starts = (...prefixes) => file => prefixes.some(prefix => file.startsWith(prefix))
const contains = (prefix, ...terms) => file => file.startsWith(prefix) && terms.some(term => file.includes(term))
take('COMMON-01-02-workbench', '共享工作台、上下文菜单与功能搜索', starts('COMMON-01-', 'COMMON-02-'))
take('COMMON-06-07-collaboration', '协作服务、权限、身份与远端选区', starts('COMMON-06-'))
take('COMMON-11-wasm-performance', 'WASM 平台、依赖、调度与性能证据', starts('COMMON-11-'))
take('SHEET-01-worksheets', 'Sheets 工作表生命周期与复制', starts('SHEET-01-'))
take('SHEET-02-selection-editing', 'Sheets 选区、编辑、填充与单元格移位', file => /^SHEET-02-[a-z]/.test(file))
take('SHEET-03-axis-structure', 'Sheets 行列结构、公开尺寸与表格公式变换', starts('SHEET-03-'))
take('SHEET-04-range-theme', 'Sheets 范围主题、编辑器与结构变换', starts('SHEET-04-range-theme'))
take('SHEET-04-05-fonts-rich-text', 'Sheets 字体、字号与富文本输入', starts('SHEET-04-font-', 'SHEET-04-05-', 'SHEET-05-'))
take('SHEET-04-formatting', 'Sheets 样式继承、颜色、边框、格式刷与文字布局', starts('SHEET-04-'))
take('SHEET-09-calculation-controls', 'Sheets 函数插入与计算选项', file => file.startsWith('SHEET-09-') && !file.includes('formulas-entry'))
take('SHEET-11-18-table-filters', 'Sheets 结构化表格筛选、排序与原生条件', starts('SHEET-11-18-'))
take('SHEET-11-filter-office', 'Sheets 颜色、复合条件与日期组的 Office 保真', starts('SHEET-11-29-'))
take('SHEET-11-12-filter-sort', 'Sheets 筛选入口、连续区域、日期树与排序', starts('SHEET-11-'))
take('SHEET-13-validation-rules', 'Sheets 数据验证规则、列表值与 Office 来源', contains('SHEET-13-', 'data-validation', 'list-json', 'list-multiple', 'native-validation'))
take('SHEET-13-validation-query', 'Sheets 验证列表索引、查询、缓存与标签布局', contains('SHEET-13-', 'list-source', 'list-cache', 'tag-dimensions'))
take('SHEET-13-validation-controls', 'Sheets 下拉、日期、复选框与输入交互', starts('SHEET-13-'))
take('SHEET-14-conditional-formatting', 'Sheets 条件格式、快捷入口与原生来源', starts('SHEET-14-', 'conditional-formatting-'))
take('SHEET-18-table-themes', 'Sheets 表格主题、配置及 Office 样式目录', contains('SHEET-18-', 'theme', 'config'))
take('SHEET-18-table-structure', 'Sheets 表格列行、计算列与自动扩展', contains('SHEET-18-', 'column-', 'rows-', 'row-structure', 'auto-expand'))
take('SHEET-18-table-totals', 'Sheets 表格设计、汇总行与隐藏作者内容', contains('SHEET-18-', 'totals'))
take('SHEET-18-table-api', 'Sheets 表格入口、公开 API、元数据与转换回区域', starts('SHEET-18-'))
take('SHEET-19-watermarks', 'Sheets 作者水印、实例配置与 Office 保存', contains('SHEET-19-', 'watermark'))
take('SHEET-21-drawing-groups', 'Sheets 绘图组合、混合层级与工作台变换', starts('SHEET-21-drawing-'))
take('SHEET-21-shapes-smartart', 'Sheets 形状、SmartArt 与原生绘图保真', starts('SHEET-21-'))
take('SHEET-22-chart-text-layout', '图表标题、副标题、图例与线面样式', contains('SHEET-22-', 'title-', 'legend-', 'line-and-area'))
take('SHEET-22-chart-editing', '图表对象、绘图区、数据标记与属性编辑', file => file.startsWith('SHEET-22-') && !file.includes('chart-type-audit'))
take('SHEET-23-24-pivot-values', '透视表与透视图的值显示和字段位置', contains('SHEET-23-', 'show-data-as', 'values-position'))
take('SHEET-23-pivot-fields', '透视字段、筛选、展开折叠与公开 API', starts('SHEET-23-'))
take('SHEET-24-pivot-charts', '透视图创建、字段按钮与源生命周期', starts('SHEET-24-'))
take('SHEET-25-slicer-connectivity', '切片器连接、缓存选项与资源生命周期', contains('SHEET-25-', 'connections', 'cache-options'))
take('SHEET-25-timeline', '时间线设置、日期筛选与工作台交互', contains('SHEET-25-', 'timeline-settings'))
take('SHEET-25-slicer-interaction', '切片器成员、样式、Canvas 交互与 Worker', starts('SHEET-25-'))
take('SHEET-26-sparklines', '迷你图设置、分组与 Office 往返', starts('SHEET-26-'))
take('SHEET-27-outlines', 'Sheets 大纲分组、工作台与原生 Office', starts('SHEET-27-'))
take('SHEET-28-printing', 'Sheets 分页打印、截图与 Office 页设置', starts('SHEET-28-'))
take('DOC-02-paragraph-formatting', 'Docs 段落、命名样式、上下标与分隔线', file => (file.startsWith('DOC-02-') && !file.includes('clear-formatting')) || file.startsWith('DOC-named-'))
take('DOC-03-columns-pagination', 'Docs 非等宽栏、连续节均衡与跨栏表格重排', file => /^DOC-03-(?:06-|07-|12-)/.test(file))
take('DOC-03-sections', 'Docs 节布局与页面方向初始化', starts('DOC-03-section-layout', 'DOC-03-page-orientation'))
take('DOC-03-fields', 'Docs 原生字段、指令包与显示锁', starts('DOC-03-22-native-', 'DOC-22-native-fields'))
take('DOC-04-outline-toc', 'Docs 标题大纲、折叠与正文目录', starts('DOC-04-'))
take('DOC-06-tables', 'Docs 增强表格、宿主 API 与内容宽度', starts('DOC-06-'))
take('DOC-11-controls', 'Docs 内容控件、表格单元格与原生部件库', starts('DOC-11-'))
take('DOC-13-code-layout', 'Docs 代码字体、原生停站与字段布局', starts('DOC-13-22-', 'DOC-03-13-22-'))
take('DOC-13-14-16-17-blocks', 'Docs 代码、多栏、引用和标注块的模型与交互', starts('DOC-13-14-16-17-structured-', 'DOC-13-14-16-17-code-', 'DOC-13-14-16-17-canvas-'))
take('DOC-13-14-16-17-office-layout', 'Docs 结构容器原生保真、宿主宽度与引用分页', starts('DOC-13-14-16-17-22-', 'DOC-14-22-', 'DOC-16-'))
take('DOC-15-formulas', 'Docs LaTeX 编辑、模板、菜单与原生 OfficeMath', starts('DOC-15-'))
take('DOC-18-drawings', 'Docs 形状、组合与原生 DrawingML', starts('DOC-18-'))
take('DOC-20-21-watermark-print', 'Docs 实例水印、作者水印与分页打印', starts('DOC-20-'))
take('DOC-22-office-preservation', 'Docs 原生表格、编号、XML 与旧快照恢复', starts('DOC-22-', 'DOC-03-22-legacy-'))

const escape = value => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
const prefix = file => file.replace(/\.md$/, '').toLowerCase()
const moves = new Map(groups.flatMap(group => group.members.map(file => [file, { file: group.file, anchor: prefix(file) }])))
const references = new RegExp(`(?<![\\w.-])(${[...moves.keys()].map(escape).join('|')})(?:#([^\\s\\])>"'\x60<|]+))?`, 'g')
function rewrite(text) {
  return text.replace(references, (_, original, anchor) => {
    const next = moves.get(original)
    return `${next.file}#${next.anchor}${anchor ? '--' + anchor : ''}`
  })
}
function slug(text) {
  return text.toLowerCase().replace(/<[^>]*>/g, '').replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
    .replace(/[^\p{L}\p{M}\p{N}_\-\s]/gu, '').replace(/ /g, '-')
}
function section(file) {
  const id = prefix(file)
  let text = source.get(file)
  const definitions = [...text.matchAll(/^\[([^\]]+)\]:/gm)].map(match => match[1])
  // Reference labels are local to their original file. Namespace them on merge.
  for (const label of definitions) {
    const escaped = escape(label)
    text = text.replace(new RegExp(`\\[([^\\]]+)\\]\\[${escaped}\\]`, 'g'), (_, title) => `[${title}][${id}--${label}]`)
    text = text.replace(new RegExp(`^\\[${escaped}\\]:`, 'gm'), `[${id}--${label}]:`)
    text = text.replace(new RegExp(`(?<!\\])\\[${escaped}\\](?![\\[(:])`, 'g'), `[${label}][${id}--${label}]`)
  }
  text = text.replace(/\]\(#([^)]*)\)/g, (_, fragment) => `](#${id}--${fragment})`)
  text = text.replace(/(<a\s+(?:id|name)=['"])([^'"]+)(['"])/g, (_, open, anchor, close) => `${open}${id}--${anchor}${close}`)
  const used = new Map()
  let fence
  const lines = text.split('\n').map(line => {
    const marker = line.match(/^\s*(`{3,}|~{3,})/)
    if (marker) {
      if (!fence) fence = marker[1]
      else if (marker[1][0] === fence[0] && marker[1].length >= fence.length) fence = undefined
      return line
    }
    if (fence) return line
    const heading = line.match(/^(#{1,6})\s+(.+)$/)
    if (!heading) return line
    const base = slug(heading[2]), count = used.get(base) ?? 0
    used.set(base, count + 1)
    const anchor = `${id}--${base}${count ? '-' + count : ''}`
    return `<a id="${anchor}"></a>\n\n${'#'.repeat(Math.min(6, heading[1].length + 1))} ${heading[2]}`
  })
  return `<a id="${id}"></a>\n\n${rewrite(lines.join('\n')).trim()}\n`
}
const output = groups.map(group => {
  const contents = group.members.map(section)
  const toc = group.members.map(file => {
    const title = source.get(file).match(/^#\s+(.+)$/m)?.[1] ?? file
    return `- [${title}](#${prefix(file)})`
  }).join('\n')
  const text = `# ${group.title}\n\n合并日期：2026-12-01。按功能归并原批次证据；各节日期、来源、实现差异、测试结果及未验收项保留。历史阶段描述仅代表该节记录时点，当前状态以代码和最新专项记录为准。后续同功能进展追加到本专题，不再按日期另建文件。\n\n[返回功能证据索引](README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)\n\n${toc}\n\n${contents.join('\n---\n\n')}`
  return { ...group, text }
})
if (!process.argv.includes('--write')) {
  console.log(JSON.stringify({ before: files.length, merged: claimed.size, topics: groups.length, after: files.length - claimed.size + groups.length, groups: output.map(({ file, members, text }) => ({ file, inputs: members.length, lines: text.split('\n').length })) }, null, 2))
  process.exit(0)
}
function safe(file) {
  const result = path.resolve(root, file), relative = path.relative(root, result)
  if (relative.startsWith('..') || path.isAbsolute(relative)) throw new Error(`Outside evidence directory: ${result}`)
  return result
}
for (const group of output) fs.writeFileSync(safe(group.file), group.text)
for (const original of claimed) fs.unlinkSync(safe(original))
const repo = execFileSync('rg', ['--files', '-g', '*.md', '-g', '*.ts', '-g', '*.js', '-g', '*.mjs', '-g', '*.json', '-g', '*.html', '-g', '*.rs'], { encoding: 'utf8', maxBuffer: 20 * 1024 * 1024 }).split(/\r?\n/)
const outputs = new Set(output.map(group => safe(group.file)))
let updated = 0
for (const file of repo.filter(Boolean)) {
  if (path.resolve(file) === __filename || outputs.has(path.resolve(file)) || !fs.existsSync(file) || fs.statSync(file).size > 2_000_000) continue
  const before = fs.readFileSync(file, 'utf8'), after = rewrite(before)
  if (before !== after) { fs.writeFileSync(file, after); updated++ }
}
const indexSections = [['共享能力', file => file.startsWith('COMMON-')], ['Sheets', file => file.startsWith('SHEET-') || file.startsWith('formula-')], ['Docs', file => file.startsWith('DOC-')], ['入口清点与续接', file => !/^(?:COMMON-|SHEET-|DOC-|formula-)/.test(file)]]
const finalFiles = fs.readdirSync(root).filter(file => file.endsWith('.md') && file !== 'README.md')
const table = (title, select) => `## ${title}\n\n| 专题 | 记录 |\n| --- | --- |\n${finalFiles.filter(select).sort().map(file => {
  const heading = fs.readFileSync(safe(file), 'utf8').match(/^#\s+(.+)$/m)?.[1] ?? file
  const group = groups.find(group => group.file === file)
  return `| [${heading.replace(/\|/g, '\\|')}](${file}) | ${group ? `${group.members.length} 份记录合并` : '专项记录'} |`
}).join('\n')}\n`
fs.writeFileSync(safe('README.md'), `# 功能实现与验证证据\n\n[文档入口](../README.md) · [完整功能清单](../UNIVER_FEATURE_PARITY.md)\n\n同一功能的历次实现记录集中在专题内，保留原始日期、固定源码依据、接口变化和验证状态。新增进展更新已有专题；只有独立功能域才新增文件。入口数、测试数与文件数均不代表完整功能验收。\n\n${indexSections.map(([title, select]) => table(title, select)).join('\n')}`)
fs.writeFileSync(path.resolve('test-results/document-consolidation-static-2026-12-01.json'), JSON.stringify({ originalEvidenceFiles: files.length, mergedInputFiles: claimed.size, topicFiles: groups.length, remainingEvidenceFiles: finalFiles.length, referencesUpdated: updated, groups: groups.map(({ file, members }) => ({ file, members })) }, null, 2) + '\n')
console.log(JSON.stringify({ originalEvidenceFiles: files.length, mergedInputFiles: claimed.size, topicFiles: groups.length, remainingEvidenceFiles: finalFiles.length, referencesUpdated: updated }, null, 2))
