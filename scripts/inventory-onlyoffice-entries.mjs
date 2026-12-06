import fs from 'node:fs'
import path from 'node:path'
import { execFileSync } from 'node:child_process'
import ts from 'typescript'

// Source inventory only: no editor, SDK, test, build or browser is executed.
// Expressions remain source expressions when the entry depends on runtime
// permissions, selection or plugins. Counts describe definitions, not features.
const project = path.resolve(import.meta.dirname, '..')
const upstream = path.resolve(project, '../web-apps')
const upstreamCommit = 'f79972a400c3a696490094961772d1f86fac1b82'
const roots = [
  ['upstream', 'sheets', 'apps/spreadsheeteditor/main/app'],
  ['upstream', 'docs', 'apps/documenteditor/main/app'],
  ['upstream', 'extensions', 'apps/common/main/lib'],
  ['project', 'sheets', path.join(project, 'packages/office-studio/src/components/spreadsheet')],
  ['project', 'docs', path.join(project, 'packages/office-studio/src/components/document')],
  ['project', 'extensions', path.join(project, 'packages/office-studio/src/platform/ribbon')],
]
const entries = [], dynamicSites = [], bindings = [], classicSlots = [], sourceFiles = []
const selected = /toolbar|ribbon|protection|review|plugins?|documentholder|rightmenu|filemenu|signature|contextmenu|history|^draw\.|overflow/i
const sourceFile = /\.(?:js|ts|vue|template)$/u
const overflow = /overflow|more(?:items|buttons|controls|commands|menu)|hidden(?:items|buttons|controls)/iu
const git = (args, extra = {}) => execFileSync('git', ['-c', `safe.directory=${upstream.replaceAll('\\', '/')}`,
  '-C', upstream, ...args], { maxBuffer: 64 * 1024 * 1024, ...extra })
const fields = new Set(['id', 'title', 'caption', 'hint', 'text', 'value', 'type', 'commandId', 'action', 'order', 'gridLayout',
  'hidden', 'visible', 'disabled', 'disabledReason', 'activated', 'lock', 'lockId', 'el', 'iconCls', 'showLabel',
  'command', 'checked', 'contextual', 'canEdit', 'isProFeature', 'placement', 'row', 'column'])
function readProperties(node, source) {
  const data = {}
  for (const property of node.properties) {
    if (!ts.isPropertyAssignment(property)) continue
    const key = property.name.getText(source).replace(/^['"]|['"]$/g, '')
    if (fields.has(key)) data[key] = property.initializer.getText(source)
  }
  return data
}
function projectFiles(directory) {
  return fs.readdirSync(directory, { withFileTypes: true }).flatMap(entry => entry.isDirectory()
    ? projectFiles(path.join(directory, entry.name)) : sourceFile.test(entry.name) && selected.test(entry.name)
      ? [path.join(directory, entry.name)] : [])
}
function upstreamFiles(directory) {
  const tree = git(['ls-tree', '-r', '-z', '--name-only', upstreamCommit, '--', directory], { encoding: 'utf8' })
  return tree.split('\0').filter(file => sourceFile.test(file) && selected.test(path.basename(file)))
}
function parentSymbol(node, source) {
  for (let parent = node.parent; parent; parent = parent.parent) {
    if (ts.isBinaryExpression(parent) && parent.operatorToken.kind === ts.SyntaxKind.EqualsToken)
      return parent.left.getText(source)
    if (ts.isVariableDeclaration(parent) || ts.isPropertyAssignment(parent) || ts.isMethodDeclaration(parent))
      return parent.name.getText(source)
    if (ts.isSourceFile(parent) || ts.isFunctionLike(parent)) break
  }
  return undefined
}
function guards(node, source) {
  const result = []
  for (let child = node, parent = child.parent; parent; child = parent, parent = parent.parent) {
    if (ts.isIfStatement(parent) && child !== parent.expression)
      result.unshift({ when: parent.expression.getText(source), branch: child === parent.elseStatement ? 'otherwise' : 'then' })
    else if (ts.isConditionalExpression(parent) && child !== parent.condition)
      result.unshift({ when: parent.condition.getText(source), branch: child === parent.whenTrue ? 'then' : 'otherwise' })
  }
  return result
}
for (const [owner, product, directory] of roots) {
  const files = owner === 'upstream' ? upstreamFiles(directory) : projectFiles(directory).sort()
  for (const file of files) {
    const relative = owner === 'upstream' ? file : path.relative(project, file).replaceAll('\\', '/')
    const content = owner === 'upstream' ? git(['show', `${upstreamCommit}:${file}`], { encoding: 'utf8' }) : fs.readFileSync(file, 'utf8')
    const category = /context|documentholder|rightmenu|reviewchanges/i.test(relative) ? 'contextual'
      : overflow.test(relative) ? 'overflow' : /plugin|extension|menu-registry/i.test(relative) ? 'extension' : 'resident'
    const base = { owner, product, category, file: relative }
    const kind = relative.endsWith('.template') ? 'layout'
      : relative.includes('/controller/') ? 'controller' : relative.endsWith('.vue') ? 'component' : 'view'
    sourceFiles.push({ ...base, kind })
    if (kind === 'layout') {
      const source = ts.createSourceFile(relative, content, ts.ScriptTarget.Latest, false)
      for (const match of content.matchAll(/<([\w:-]+)\b[^>]*?\bid\s*=\s*(['"])((?:slot-|toolbar-)[^'"]+)\2[^>]*>/giu)) {
        const layoutName = match[0].match(/\bdata-layout-name\s*=\s*(['"])([^'"]+)\1/iu)?.[2]
        const line = source.getLineAndCharacterOfPosition(match.index).line + 1
        classicSlots.push({ ...base, id: match[3], line, ...(layoutName ? { layoutName } : {}) })
      }
      continue
    }
    const block = kind === 'component' ? content.match(/<script\b[^>]*>([\s\S]*?)<\/script>/) : undefined
    const script = kind === 'component' ? block?.[1] ?? '' : content
    const firstLine = block ? content.slice(0, block.index + block[0].indexOf(block[1])).split('\n').length : 1
    const source = ts.createSourceFile(relative, script, ts.ScriptTarget.Latest, true)
    const location = node => ({ ...base, line: source.getLineAndCharacterOfPosition(node.getStart(source)).line + firstLine })
  function visit(node, ancestors = []) {
    let next = ancestors
    if (ts.isObjectLiteralExpression(node)) {
      const properties = readProperties(node, source)
      const keys = node.properties.filter(ts.isPropertyAssignment).map(item => item.name.getText(source))
      if (keys.some(key => ['groups', 'items', 'children', 'menu'].includes(key))) next = [...ancestors, properties]
      const constructor = ts.isNewExpression(node.parent) ? node.parent.expression.getText(source) : undefined
      if (constructor && /\.UI\.(Button|MenuItem|Menu|ComboBox|Tab|Switcher|DataView|ColorPalette)$/.test(constructor)
        || Object.keys(properties).some(key => ['id', 'caption', 'title', 'commandId', 'el'].includes(key))) {
        const symbol = parentSymbol(node, source)
        const visibility = guards(node, source)
        entries.push({ ...location(node), category: overflow.test(symbol ?? '') ? 'overflow' : category, hierarchy: ancestors, properties,
          ...(constructor ? { constructor } : {}), ...(symbol ? { symbol } : {}), ...(visibility.length ? { guards: visibility } : {}) })
      }
    }
    if (ts.isCallExpression(node)) {
      const factory = node.expression.getText(source)
      const method = ts.isPropertyAccessExpression(node.expression) ? node.expression.name.text : undefined
      const classification = overflow.test(factory) ? 'overflow' : category
      if (/(?:button|action|menuItem|reviewRibbonAction|create.*Ribbon|append|registerUIPart|addItem|addItemToMenu|createButton|createMenu|setMenu)$/.test(factory)) {
        const visibility = guards(node, source)
        const symbol = parentSymbol(node, source)
        dynamicSites.push({ ...location(node), category: classification, hierarchy: ancestors, factory,
          arguments: node.arguments.map(argument => argument.getText(source)),
          ...(symbol ? { symbol } : {}), ...(visibility.length ? { guards: visibility } : {}) })
      }
      if (method && (['on', 'listenTo', 'bind', 'setDisabled', 'setVisible', 'setChecked'].includes(method)
        || method.startsWith('asc_') || overflow.test(method))) {
        const visibility = guards(node, source)
        bindings.push({ ...location(node), category: classification, target: node.expression.expression.getText(source),
          method, arguments: node.arguments.map(argument => argument.getText(source)),
          ...(visibility.length ? { guards: visibility } : {}) })
      }
    }
    ts.forEachChild(node, child => visit(child, next))
  }
  visit(source)
  }
}
function count(values) {
  const result = {}
  for (const { owner, product, category } of values) {
    const key = `${owner}/${product}/${category}`
    result[key] = (result[key] ?? 0) + 1
  }
  return result
}
const result = { version: 2, upstreamCommit,
  status: 'static inventory; runtime SDK, plugin and viewport-dependent entries await browser validation',
  coordinateConvention: 'gridLayout expressions, classic template slots or source hierarchy/order',
  countDefinitions: count(entries), countFactorySites: count(dynamicSites), countBindings: count(bindings), countClassicSlots: count(classicSlots),
  sourceFiles, entries, dynamicSites, bindings, classicSlots }
const output = path.resolve(project, 'third_party/onlyoffice-ui/entry-inventory.json')
fs.mkdirSync(path.dirname(output), { recursive: true })
fs.writeFileSync(output, JSON.stringify(result, null, 2) + '\n')
console.log(JSON.stringify({ output: path.relative(project, output), files: sourceFiles.length, definitions: result.countDefinitions,
  factorySites: result.countFactorySites, bindings: result.countBindings, classicSlots: result.countClassicSlots }))
