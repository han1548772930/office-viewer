// Read pinned declarations as syntax. Never import or execute the reference bundle.
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { createRequire } from 'node:module'
import { resolve } from 'node:path'
import { createHash } from 'node:crypto'
const require = createRequire(resolve('package.json')), ts = require('typescript'), reference = '.research.local/univer-1.6.0/packages', output = 'packages/office-studio/src/features/sheet-shapes/data'
const version = '1.6.0', commit = 'eaf4cfa04fabdbcfc922c692f3450459f8a29546', files = []
function declarations(product) {
  const file = `${reference}/${product}/lib/es/index.js`, raw = readFileSync(file, 'utf8'), source = ts.createSourceFile(file, raw, ts.ScriptTarget.Latest, true, ts.ScriptKind.JS), variables = new Map()
  const visit = node => { if (ts.isVariableDeclaration(node) && ts.isIdentifier(node.name) && node.initializer) variables.set(node.name.text, node.initializer); ts.forEachChild(node, visit) }; visit(source)
  files.push({ package: `@univerjs-pro/${product}`, version, path: `${product}/lib/es/index.js`, sha256: createHash('sha256').update(raw).digest('hex') })
  function literal(node, depth = 0) {
    if (!node || depth > 40) throw Error('Declaration recursion budget exceeded')
    if (ts.isParenthesizedExpression(node)) return literal(node.expression, depth + 1)
    if (ts.isStringLiteralLike(node)) return node.text
    if (ts.isTemplateExpression(node)) return node.head.text + node.templateSpans.map(span => `${literal(span.expression, depth + 1)}${span.literal.text}`).join('')
    if (ts.isNumericLiteral(node)) return Number(node.text)
    if (ts.isArrowFunction(node)) return literal(node.body, depth + 1)
    if (ts.isVoidExpression(node)) return undefined
    if (ts.isIdentifier(node) && variables.has(node.text)) return literal(variables.get(node.text), depth + 1)
    if (node.kind === ts.SyntaxKind.TrueKeyword) return true
    if (node.kind === ts.SyntaxKind.FalseKeyword) return false
    if (node.kind === ts.SyntaxKind.NullKeyword) return null
    if (ts.isPrefixUnaryExpression(node) && node.operator === ts.SyntaxKind.MinusToken) return -literal(node.operand, depth + 1)
    if (ts.isPrefixUnaryExpression(node) && node.operator === ts.SyntaxKind.ExclamationToken) return !literal(node.operand, depth + 1)
    if (ts.isArrayLiteralExpression(node)) return node.elements.map(item => literal(item, depth + 1))
    if (ts.isObjectLiteralExpression(node)) return Object.fromEntries(node.properties.map(property => [property.name.text, literal(property.initializer, depth + 1)]))
    if (ts.isCallExpression(node) && node.expression.getText(source) === 'Oc') return literal(node.arguments[0], depth + 1)
    if (ts.isCallExpression(node) && ts.isPropertyAccessExpression(node.expression) && node.expression.name.text === 'split') return literal(node.expression.expression, depth + 1).split(literal(node.arguments[0], depth + 1))
    if (ts.isCallExpression(node) && ts.isPropertyAccessExpression(node.expression) && node.expression.name.text === 'slice') return literal(node.expression.expression, depth + 1).slice(...node.arguments.map(argument => literal(argument, depth + 1)))
    throw Error(`Not a declaration: ${ts.SyntaxKind[node.kind]} at ${node.pos}`)
  }
  return { read: name => literal(variables.get(name)), prefix: (name, count) => variables.get(name).elements.slice(0, count).map(node => literal(node)) }
}
const engine = declarations('engine-shape'), editor = declarations('shape-editor-ui'), templates = engine.read('Uu'), semantic = engine.read('Hu'), profiles = engine.read('Pc'), programs = engine.read('Ac'), strings = engine.read('kc'), catalog = editor.read('Zh'), rawGallery = editor.read('Qh')
const gallery = rawGallery.map((row, index) => ({ id: row.id, category: row.category, galleryId: `${index}:${row.category}:${row.id}` })), ids = catalog.map(row => row.id)
if (ids.length !== 159 || new Set(ids).size !== 159 || gallery.length !== 215) throw Error('Pinned SmartArt catalog cardinality changed')
const templateDepth = template => { const depths = []; for (const [index, node] of template.nodes.entries()) depths[index] = node.parentIndex < 0 ? 1 : depths[node.parentIndex] + 1; return Math.max(1, ...depths) }
const metadata = catalog.map(row => ({ id: row.id, category: row.category, name: row.name, defaultNodes: templates[row.id].nodes, ...(row.category === 'hierarchy' ? {} : { maxDepth: templateDepth(templates[row.id]) }), supportsAssistant: row.category === 'hierarchy', supportsAddAfter: templates[row.id].supportsAddAfter,
  variants: (templates[row.id].variants ?? []).map(variant => ({ nodes: variant.nodes, presentationShapeCount: variant.presentationShapes.length })), source: { package: '@univerjs-pro/shape-editor-ui', version, catalog: 'views/smart-art/smart-art-layout-catalog.generated', template: 'engine-shape/smart-art/smart-art-layout-templates.generated' } }))
const quickStyles = engine.read('mh'), accentPalette = engine.read('ey'), shadePalette = engine.read('ty'), colorStyles = engine.prefix('ry', 8)
for (let accent = 1; accent <= 6; accent++) for (const [index, variant] of ['outline', 'fill', 'gradient', 'cycle', 'transparent'].entries()) colorStyles.push({ id: `${engine.read('$v')}/accent${accent}_${index + 1}`, key: `accent${accent}_${index + 1}`, section: `accent${accent}`, colors: index < 2 ? [accentPalette[accent - 1]] : index === 2 ? shadePalette : [accentPalette[accent - 1], ...shadePalette.slice(1)], variant })
mkdirSync(output, { recursive: true })
for (const [name, value] of Object.entries({ catalog: { version, commit, catalog: metadata, gallery }, templates, semantics: semantic, topology: profiles, programs: { strings, rows: programs }, styles: { quickStyles, colorStyles } })) writeFileSync(`${output}/smart-art-${name}.json`, `${JSON.stringify(value)}\n`)
const countBy = values => Object.fromEntries([...new Set(values)].map(value => [value, values.filter(item => item === value).length]))
const operations = new Set(), algorithms = new Set()
for (const rows of Object.values(programs)) for (const row of rows) { operations.add(strings[row[1]]); if (strings[row[1]] === 'alg') for (let index = 2; index < row.length; index += 2) if (strings[row[index]] === 'type') algorithms.add(strings[row[index + 1]]) }
const report = { version, commit, extraction: 'TypeScript AST literal declarations only', productExecutions: 0, sources: files, counts: { catalog: ids.length, gallery: gallery.length, programs: Object.keys(programs).length, programRows: Object.values(programs).reduce((sum, rows) => sum + rows.length, 0), templateCaches: Object.keys(templates).length, cacheVariants: Object.values(templates).reduce((sum, template) => sum + (template.variants?.length ?? 0), 0), cacheShapes: Object.values(templates).reduce((sum, template) => sum + [template, ...template.variants ?? []].reduce((count, variant) => count + variant.presentationShapes.length, 0), 0), semanticOverlays: Object.keys(semantic).length, topologyProfiles: Object.keys(profiles).length, quickStyles: quickStyles.length, colorStyles: colorStyles.length }, catalogCategories: countBy(catalog.map(row => row.category)), galleryCategories: countBy(gallery.map(row => row.category)), operations: [...operations], algorithms: [...algorithms], entries: ids.map(id => ({ id, category: metadata.find(row => row.id === id).category, hasProgram: !!programs[id], hasCache: !!templates[id], hasSemanticOverlay: !!semantic[id], hasTopology: !!profiles[id], variants: templates[id]?.variants?.length ?? 0, acceptance: 'pending' })), missingCatalogIds: Object.keys(programs).filter(id => !ids.includes(id)), missingProgramIds: ids.filter(id => !programs[id]), missingCacheIds: ids.filter(id => !templates[id]), missingSemanticOverlayIds: ids.filter(id => !semantic[id]), implementationReviewPending: { reason: 'Dynamic program branches, topology changes and complex Office visual behavior require the deferred implementation/acceptance matrix; declaration presence is not functional completion.', ids }, acceptancePendingIds: ids }
writeFileSync('docs/feature-evidence/SHEET-21-smartart-catalog-1.6.0.json', `${JSON.stringify(report, null, 2)}\n`)
console.log(JSON.stringify({ ...report.counts, missingCatalogIds: report.missingCatalogIds, missingProgramIds: report.missingProgramIds, missingCacheIds: report.missingCacheIds, acceptancePending: report.acceptancePendingIds.length, productExecutions: 0 }))
