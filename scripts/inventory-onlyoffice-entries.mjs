import fs from 'node:fs'
import path from 'node:path'
import ts from 'typescript'

// Source inventory only: no editor, SDK, test, build or browser is executed.
// Expressions remain source expressions when the entry depends on runtime
// permissions, selection or plugins. Counts describe definitions, not features.
const project = path.resolve(import.meta.dirname, '..')
const upstream = path.resolve(project, '../web-apps')
const roots = [
  ['upstream', 'sheets', path.join(upstream, 'apps/spreadsheeteditor/main/app/view')],
  ['upstream', 'docs', path.join(upstream, 'apps/documenteditor/main/app/view')],
  ['upstream', 'extensions', path.join(upstream, 'apps/common/main/lib/view')],
  ['project', 'sheets', path.join(project, 'packages/office-studio/src/components/spreadsheet')],
  ['project', 'docs', path.join(project, 'packages/office-studio/src/components/document')],
  ['project', 'extensions', path.join(project, 'packages/office-studio/src/platform/ribbon')],
]
const entries = [], dynamicSites = []
const selected = /toolbar|ribbon|protection|reviewchanges|plugins|documentholder|rightmenu|signature|contextmenu/i
const fields = new Set(['id', 'title', 'caption', 'hint', 'text', 'value', 'type', 'commandId', 'action', 'order', 'gridLayout',
  'hidden', 'visible', 'disabled', 'disabledReason', 'activated', 'lock', 'lockId', 'el', 'iconCls', 'showLabel'])
function readProperties(node, source) {
  const data = {}
  for (const property of node.properties) {
    if (!ts.isPropertyAssignment(property)) continue
    const key = property.name.getText(source).replace(/^['"]|['"]$/g, '')
    if (fields.has(key)) data[key] = property.initializer.getText(source)
  }
  return data
}
function files(directory) {
  return fs.readdirSync(directory, { withFileTypes: true }).flatMap(entry => entry.isDirectory()
    ? files(path.join(directory, entry.name)) : /\.(js|ts|vue)$/.test(entry.name) && selected.test(entry.name)
      ? [path.join(directory, entry.name)] : [])
}
for (const [owner, product, directory] of roots) for (const file of files(directory)) {
  const content = fs.readFileSync(file, 'utf8')
  const script = file.endsWith('.vue') ? content.match(/<script\b[^>]*>([\s\S]*?)<\/script>/)?.[1] ?? '' : content
  const source = ts.createSourceFile(file, script, ts.ScriptTarget.Latest, true)
  const relative = path.relative(owner === 'upstream' ? upstream : project, file).replaceAll('\\', '/')
  const category = /context|documentholder|rightmenu/i.test(file) ? 'contextual'
    : /overflow/i.test(file) ? 'overflow' : /plugin|extension|menu-registry/i.test(file) ? 'extension' : 'resident'
  const location = node => ({ file: relative, line: source.getLineAndCharacterOfPosition(node.getStart(source)).line + 1 })
  function visit(node, ancestors = []) {
    let next = ancestors
    if (ts.isObjectLiteralExpression(node)) {
      const properties = readProperties(node, source)
      const keys = node.properties.filter(ts.isPropertyAssignment).map(item => item.name.getText(source))
      if (keys.some(key => ['groups', 'items', 'children', 'menu'].includes(key))) next = [...ancestors, properties]
      if (Object.keys(properties).some(key => ['id', 'caption', 'title', 'commandId', 'el'].includes(key))) {
        entries.push({ owner, product, category, ...location(node), hierarchy: ancestors, properties })
      }
    }
    if (ts.isCallExpression(node) && /(?:button|action|menuItem|reviewRibbonAction|create.*Ribbon|append|registerUIPart)$/.test(node.expression.getText(source))) {
      dynamicSites.push({ owner, product, category, ...location(node), hierarchy: ancestors,
        factory: node.expression.getText(source), arguments: node.arguments.map(argument => argument.getText(source)) })
    }
    ts.forEachChild(node, child => visit(child, next))
  }
  visit(source)
}
function count(values) {
  const result = {}
  for (const { owner, product, category } of values) {
    const key = `${owner}/${product}/${category}`
    result[key] = (result[key] ?? 0) + 1
  }
  return result
}
const result = { version: 1, upstreamCommit: 'f79972a400c3a696490094961772d1f86fac1b82',
  status: 'source inventory; dynamic expansion and behavioral acceptance remain unverified',
  coordinateConvention: 'gridLayout expressions or source hierarchy/order for classic layout',
  countDefinitions: count(entries), countFactorySites: count(dynamicSites), entries, dynamicSites }
const output = path.resolve(project, 'third_party/onlyoffice-ui/entry-inventory.json')
fs.mkdirSync(path.dirname(output), { recursive: true })
fs.writeFileSync(output, JSON.stringify(result, null, 2) + '\n')
console.log(JSON.stringify({ output: path.relative(project, output), definitions: result.countDefinitions, factorySites: result.countFactorySites }))
