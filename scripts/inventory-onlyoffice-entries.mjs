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
const upstreamText = new Map()
const selected = /toolbar|ribbon|protection|(?<!p)review|plugins?|documentholder|(?:right|left|file)menu|signature|contextmenu|history|^draw\.|overflow|external(?:diagram|ole|merge)?editor|layoutmanager|tabstyler|statusbar|viewport|mailmerge|goalseek|solver|pivottable|pivotsettings|slicer|externallinks|externalusers|rolesmanager|^chat\.|controlsettings|watermark/i
const sourceFile = /\.(?:js|ts|vue|template)$/u
const overflow = /overflow|(?:btn|menu|update|adjust)more\b|more(?:items|buttons|controls|commands|menu)|hidden(?:items|buttons|controls)/iu
const git = (args, extra = {}) => execFileSync('git', ['-c', `safe.directory=${upstream.replaceAll('\\', '/')}`,
  '-C', upstream, ...args], { maxBuffer: 64 * 1024 * 1024, ...extra })
const fields = new Set(['id', 'title', 'caption', 'hint', 'text', 'value', 'type', 'commandId', 'action', 'order', 'gridLayout',
  'hidden', 'visible', 'disabled', 'disabledReason', 'activated', 'lock', 'lockId', 'el', 'iconCls', 'showLabel',
  'command', 'checked', 'contextual', 'canEdit', 'isProFeature', 'placement', 'row', 'column', 'layout', 'icon',
  'guid', 'parentEl', 'menuId', 'removed', 'name', 'label', 'panel', 'split', 'enableToggle'])
const controls = /\.UI\.(?:Button|MenuItem|Menu|ComboBox|ComboDataView|Tab|Switcher|DataView|ColorPalette|CheckBox|InputField|MetricSpinner|RadioBox|Toolbar)$/u
const collections = new Set(['groups', 'items', 'children', 'menu', 'tabs', 'variations'])
const factories = new Set(['button', 'action', 'menuItem', 'reviewRibbonAction', 'registerUIPart', 'addItemToMenu',
  'createButton', 'createMenu', 'setMenu', 'createView', 'createPluginButton', 'createBackgroundPluginsButton',
  'addCustomControls', 'addCustomMenuItems', 'updateCustomMenuItems', 'clearCustomControls', 'clearCustomMenuItems',
  'addHeaderCustomControls', 'updateHeaderMenu', 'updatePluginsButtons', 'addPluginToSideMenu', 'addPluginToWindow',
  'removePlugin', 'closePluginInPanel', 'addFloatActionButtons', 'renderFloatActionButton', 'updateMoreMenu', 'updateCustomItems'])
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
  return tree.split('\0').filter(file => sourceFile.test(file)
    && (selected.test(path.basename(file)) || file.endsWith('/controller/Main.js')))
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
    else if (ts.isBinaryExpression(parent) && child === parent.right
      && [ts.SyntaxKind.AmpersandAmpersandToken, ts.SyntaxKind.BarBarToken, ts.SyntaxKind.QuestionQuestionToken].includes(parent.operatorToken.kind))
      result.unshift({ when: parent.left.getText(source), operator: parent.operatorToken.getText(source) })
  }
  return result
}
for (const [owner, product, directory] of roots) {
  const files = owner === 'upstream' ? upstreamFiles(directory) : projectFiles(directory).sort()
  for (const file of files) {
    const relative = owner === 'upstream' ? file : path.relative(project, file).replaceAll('\\', '/')
    const content = owner === 'upstream' ? git(['show', `${upstreamCommit}:${file}`], { encoding: 'utf8' }) : fs.readFileSync(file, 'utf8')
    if (owner === 'upstream') upstreamText.set(relative, content)
    const category = /context|documentholder|rightmenu|reviewchanges|external(?:diagram|ole|merge)editor/i.test(relative) ? 'contextual'
      : overflow.test(relative) ? 'overflow' : /plugin|extension|menu-registry|layoutmanager|tabstyler/i.test(relative) ? 'extension' : 'resident'
    const base = { owner, product, category, file: relative }
    const kind = relative.endsWith('.template') ? 'layout'
      : relative.includes('/controller/') ? 'controller' : relative.includes('/collection/') ? 'collection'
        : relative.includes('/model/') ? 'model' : relative.endsWith('.vue') ? 'component' : 'view'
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
      if (keys.some(key => collections.has(key))) next = [...ancestors, properties]
      const constructor = ts.isNewExpression(node.parent) ? node.parent.expression.getText(source) : undefined
      const collectionItem = ts.isArrayLiteralExpression(node.parent) && ts.isPropertyAssignment(node.parent.parent)
        && collections.has(node.parent.parent.name.getText(source))
      const definition = constructor && controls.test(constructor) ? 'control-constructor'
        : collectionItem && Object.keys(properties).some(key => ['id', 'caption', 'title', 'commandId', 'el', 'text', 'value'].includes(key))
          ? 'collection-item' : owner === 'project' && properties.commandId !== undefined ? 'command-item' : undefined
      if (definition) {
        const symbol = parentSymbol(node, source)
        const visibility = guards(node, source)
        entries.push({ ...location(node), category: overflow.test(symbol ?? '') ? 'overflow' : category, definition, hierarchy: ancestors, properties,
          ...(constructor ? { constructor } : {}), ...(symbol ? { symbol } : {}), ...(visibility.length ? { guards: visibility } : {}) })
      }
    }
    if (ts.isCallExpression(node)) {
      const factory = node.expression.getText(source)
      const method = ts.isPropertyAccessExpression(node.expression) ? node.expression.name.text : undefined
      const symbol = parentSymbol(node, source)
      const classification = overflow.test(factory) || overflow.test(symbol ?? '') ? 'overflow' : category
      if (factories.has(method ?? factory) || /(?:^|\.)create\w+Ribbon$/u.test(factory)) {
        const visibility = guards(node, source)
        dynamicSites.push({ ...location(node), category: classification, hierarchy: ancestors, factory,
          arguments: node.arguments.map(argument => argument.getText(source)),
          ...(symbol ? { symbol } : {}), ...(visibility.length ? { guards: visibility } : {}) })
      }
      if (method && (['on', 'listenTo', 'bind', 'setDisabled', 'setVisible', 'setChecked'].includes(method)
        || method.startsWith('asc_') || overflow.test(method))) {
        const visibility = guards(node, source)
        bindings.push({ ...location(node), category: classification, target: node.expression.expression.getText(source),
          method, arguments: node.arguments.map(argument => argument.getText(source)),
          ...(symbol ? { symbol } : {}),
          ...(visibility.length ? { guards: visibility } : {}) })
      }
    }
    ts.forEachChild(node, child => visit(child, next))
  }
  visit(source)
  }
}
const common = 'apps/common/main/lib'
const sheets = 'apps/spreadsheeteditor/main/app'
const docs = 'apps/documenteditor/main/app'
const both = ['sheets', 'docs']
const sharedController = file => `${common}/controller/${file}.js`
const controller = (product, file) => `${product}/controller/${file}.js`
const view = (product, file) => `${product}/view/${file}.js`

// Each anchor identifies source evidence for a lifecycle step. Generation fails
// if the selected files or their anchors no longer identify the recorded step.
function anchor(stage, file, match, after) {
  const lines = upstreamText.get(file)?.split(/\r?\n/u)
  if (!lines) throw new Error(`Missing fixed-commit source ${file}`)
  const from = after ? lines.findIndex(item => item.includes(after)) : 0
  if (from < 0) throw new Error(`Missing enclosing source expression in ${file}: ${after}`)
  const line = lines.findIndex((item, index) => index >= from && item.includes(match))
  if (line < 0) throw new Error(`Missing source expression in ${file}: ${match}`)
  return { stage, file, line: line + 1, expression: lines[line].trim() }
}
const entryRoutes = []
function route(id, products, category, sources, runtimeRequired) {
  entryRoutes.push({ id, products, category, status: 'source route traced',
    sources: sources.map(([stage, file, match, after]) => anchor(stage, file, match, after)), runtimeRequired })
}

route('external-diagram-editor', ['docs'], 'contextual', [
  ['register', controller(docs, 'Main'), "getController('Common.Controllers.ExternalDiagramEditor').setApi"],
  ['edit-gate', controller(docs, 'DocumentHolderExt'), 'this.mode.isEdit && !(this._isDisabled', 'dh.onDoubleClickOnChart ='],
  ['open', controller(docs, 'DocumentHolderExt'), 'diagramEditor.setChartData(chart)'],
  ['update', sharedController('ExternalDiagramEditor'), "serviceCommand('generalToFrameData'"],
  ['close-request', sharedController('ExternalDiagramEditor'), "serviceCommand('queryClose'"],
  ['close-confirmation', sharedController('ExternalDiagramEditor'), 'eventData.data.answer === true'],
  ['publish', sharedController('ExternalDiagramEditor'), 'asc_getInformationBetweenFrameAndGeneralEditor'],
], ['SDK-provided chart selection and saved object state', 'iframe readiness and actual close response'])

route('external-ole-editor', both, 'contextual', [
  ['register', controller(sheets, 'Main'), "getController('Common.Controllers.ExternalOleEditor').setApi"],
  ['register', controller(docs, 'Main'), "getController('Common.Controllers.ExternalOleEditor').setApi"],
  ['edit-gate', controller(sheets, 'DocumentHolderExt'), 'this.permissions.isEdit && !this._isDisabled', 'dh.onDoubleClickOnTableOleObject ='],
  ['edit-gate', controller(docs, 'DocumentHolderExt'), 'this.mode.isEdit && !(this._isDisabled', 'dh.onDoubleClickOnTableOleObject ='],
  ['open', controller(sheets, 'DocumentHolderExt'), 'oleEditor.setOleData(frameBinary)'],
  ['open', controller(docs, 'Toolbar'), 'oleEditor.show();'],
  ['open', controller(docs, 'DocumentHolderExt'), 'oleEditor.setOleData(frameBinary)'],
  ['close-request', sharedController('ExternalOleEditor'), "serviceCommand('queryClose'"],
  ['publish', sharedController('ExternalOleEditor'), "if (eventData.data.mr == 'ok')"],
  ['hide', sharedController('ExternalOleEditor'), "'hide':  _.bind"],
], ['package attachment type and external editor selection', 'edit permissions and native round trip'])

route('external-merge-editor', ['docs'], 'contextual', [
  ['register', controller(docs, 'Main'), "getController('Common.Controllers.ExternalMergeEditor').setApi"],
  ['open', controller(docs, 'Toolbar'), "getController('Common.Controllers.ExternalMergeEditor').getView"],
  ['close-request', sharedController('ExternalMergeEditor'), "serviceCommand('queryClose'"],
], ['merge SDK result and document revision behavior'])

route('customized-layout', both, 'extension', [
  ['capability-gate', controller(sheets, 'Main'), 'this.appOptions.canBrandingExt = params.asc_getCanBranding()'],
  ['capability-gate', controller(docs, 'Main'), 'this.appOptions.canBrandingExt = params.asc_getCanBranding()'],
  ['register', controller(sheets, 'Main'), 'Common.UI.LayoutManager.init('],
  ['register', controller(docs, 'Main'), 'Common.UI.LayoutManager.init('],
  ['hide', sharedController('LayoutManager'), 'cmp && cmp.hide && cmp.hide()'],
  ['visibility-gate', sharedController('LayoutManager'), 'if (!_licensed || !config) return true'],
  ['runtime-feature-gate', sharedController('LayoutManager'), "_config[name].change===false"],
], ['SDK branding entitlement', 'resolved configuration, platform and layout mode'])

route('tab-style-and-background', both, 'extension', [
  ['register', controller(sheets, 'Main'), 'Common.UI.TabStyler.init('],
  ['register', controller(docs, 'Main'), 'Common.UI.TabStyler.init('],
  ['style-gate', sharedController('TabStyler'), "FeaturesManager.canChange('tabStyle', true)"],
  ['background-gate', sharedController('TabStyler'), "FeaturesManager.canChange('tabBackground', true)"],
  ['update', sharedController('TabStyler'), "$(window).on('storage'"],
  ['update', sharedController('TabStyler'), 'var _onThemeChanged = function()'],
], ['local settings and current theme', 'lifecycle of the window storage listener'])

const plugins = sharedController('Plugins')
const layout = sharedController('LayoutManager')
route('plugin-registration-and-release', both, 'extension', [
  ['registration-callback', plugins, "asc_registerCallback('asc_onPluginsInit'"],
  ['register', plugins, "this.api.asc_pluginsRegister('', arr)"],
  ['update', plugins, 'updatePluginsButtons: function()'],
  ['open', plugins, 'onPluginShow: function(plugin, variationIndex'],
  ['close', plugins, 'onPluginClose: function(plugin, saveCustomControls)'],
  ['conditional-header-cleanup', plugins, '!saveCustomControls && frameId && delete this.headerCustomControls[frameId]'],
  ['toolbar-cleanup', plugins, 'Common.UI.LayoutManager.clearCustomControls(guid)'],
], ['registered plugins and variations', 'host plugin policy and keep-controls close option'])

route('plugin-ribbon-controls', both, 'extension', [
  ['registration-callback', controller(sheets, 'Toolbar'), "asc_registerCallback('onPluginToolbarMenu'"],
  ['registration-callback', controller(docs, 'Toolbar'), "asc_registerCallback('onPluginToolbarMenu'"],
  ['update-callback', controller(sheets, 'Toolbar'), "asc_registerCallback('onPluginUpdateToolbarMenu'"],
  ['update-callback', controller(docs, 'Toolbar'), "asc_registerCallback('onPluginUpdateToolbarMenu'"],
  ['remove-condition', layout, 'if (item.removed)'],
  ['register-update', layout, 'toolbar.addCustomControls({action: tab.id'],
  ['unregister', layout, 'var _clearCustomControls = function(guid)'],
], ['plugin tab descriptors, selection, view-mode locks and registered command payloads'])

route('plugin-toolbar-menu-items', both, 'extension', [
  ['register', layout, 'var _addCustomMenuItems = function (action, data, callback)'],
  ['deferred-menu-create', layout, "btn.on('menu:created'"],
  ['update', layout, 'var _updateCustomMenuItems = function (action, menu, data, callback)'],
  ['unregister', layout, 'var _clearCustomMenuItems = function(guid)'],
  ['unregister', plugins, 'Common.UI.LayoutManager.clearCustomMenuItems(guid)'],
], ['plugin GUID, action, control identity and deferred menu creation'])

route('plugin-context-menu-items', both, 'contextual', [
  ['request', controller(sheets, 'DocumentHolder'), 'me.api.onPluginContextMenuShow(event)'],
  ['request', controller(docs, 'DocumentHolder'), 'me.api.onPluginContextMenuShow(event)'],
  ['registration-callback', controller(sheets, 'DocumentHolderExt'), "asc_registerCallback('onPluginContextMenu'"],
  ['registration-callback', controller(docs, 'DocumentHolderExt'), "asc_registerCallback('onPluginContextMenu'"],
  ['visibility-gate', controller(sheets, 'DocumentHolder'), 'this.currentMenu.isVisible()', 'onPluginContextMenu: function(data)'],
  ['visibility-gate', controller(docs, 'DocumentHolderExt'), 'this.documentHolder.currentMenu.isVisible()', 'dh.onPluginContextMenu ='],
  ['update', controller(sheets, 'DocumentHolder'), 'this.documentHolder.updateCustomItems(this.currentMenu, data)'],
  ['update', controller(docs, 'DocumentHolderExt'), 'this.documentHolder.updateCustomItems(this.documentHolder.currentMenu, data)'],
  ['dispatch', controller(sheets, 'Toolbar'), 'api.onPluginContextMenuItemClick(guid, value)'],
  ['dispatch', controller(docs, 'Toolbar'), 'api.onPluginContextMenuItemClick(guid, value)'],
], ['active context type and actual plugin menu payload', 'menu disposal after selection or plugin close'])

route('plugin-window-header-controls', both, 'extension', [
  ['registration-callback', plugins, "asc_registerCallback('onPluginWindowHeaderMenu'"],
  ['update-callback', plugins, "asc_registerCallback('onPluginUpdateWindowHeaderMenu'"],
  ['register-update', plugins, 'addHeaderCustomControls: function(guid, frameId'],
  ['unregister', view(common, 'PluginPanel'), 'customControl.$slot.remove()'],
  ['unregister', view(common, 'PluginDlg'), 'customControl.$slot.remove()'],
], ['existing plugin panel or frame and control descriptors'])

route('plugin-floating-action-buttons', both, 'extension', [
  ['registration-callback', plugins, "asc_registerCallback('onPluginFloatActionButtons'"],
  ['update-callback', plugins, "asc_registerCallback('onPluginUpdateFloatActionButtons'"],
  ['update', plugins, 'onPluginUpdateFloatActionButtons: function(data)'],
  ['unregister', plugins, 'this._removeAllFloatActionButtons(guid)'],
], ['plugin-provided coordinates, enabled state, focus and viewport'])

route('plugin-header-overflow', both, 'overflow', [
  ['update', view(common, 'PluginDlg'), 'updateMoreMenu: function()'],
  ['update', view(common, 'PluginPanel'), 'updateMoreMenu: function()'],
  ['visibility', view(common, 'PluginDlg'), 'item.$slot.hide()'],
  ['move-to-overflow', view(common, 'PluginPanel'), 'me.btnMore.$panel.prepend(item.$elRef)'],
], ['slot widths, collapsed controls and current viewport'])

route('mail-merge', ['docs'], 'resident', [
  ['capability-gate', controller(docs, 'Main'), 'this.appOptions.canUseMailMerge='],
  ['visibility-gate', view(docs, 'RightMenu'), 'mode.canCoAuthoring && mode.canUseMailMerge'],
  ['register', controller(docs, 'Toolbar'), "Common.Gateway.on('setmailmergerecipients'"],
  ['update', controller(docs, 'Toolbar'), 'setMailMergeRecipients: function(recepients)'],
], ['SDK license, server spreadsheet source, recipients and edited document'])

route('version-history', both, 'resident', [
  ['capability-gate', controller(sheets, 'Main'), 'this.appOptions.canUseHistory  = this.appOptions.canLicense'],
  ['capability-gate', controller(docs, 'Main'), 'this.appOptions.canUseHistory  = this.appOptions.canLicense'],
  ['publish-restore', sharedController('History'), 'Common.Gateway.requestRestore('],
], ['host version list, authorization to restore and server publication'])

route('collaboration-permissions-and-chat', both, 'resident', [
  ['capability-gate', controller(sheets, 'Main'), 'this.appOptions.canUseReviewPermissions ='],
  ['capability-gate', controller(docs, 'Main'), 'this.appOptions.canUseReviewPermissions ='],
  ['capability-gate', controller(sheets, 'Main'), 'this.appOptions.canChat        ='],
  ['capability-gate', controller(docs, 'Main'), 'this.appOptions.canChat        ='],
  ['request', sharedController('ExternalUsers'), "Common.Gateway.requestUsers(type || 'mention'"],
  ['update', sharedController('ExternalUsers'), 'externalUsers[type] = users'],
  ['invalidate', sharedController('ExternalUsers'), "externalUsers[type || 'mention'] = undefined"],
], ['host identity, license, group grants, membership and pending server results'])

function count(values) {
  const result = {}
  for (const { owner, product, category } of values) {
    const key = `${owner}/${product}/${category}`
    result[key] = (result[key] ?? 0) + 1
  }
  return result
}
const result = { version: 3, upstreamCommit,
  status: 'static source inventory; runtime behavior awaits validation',
  coordinateConvention: 'gridLayout expressions, classic template slots or source hierarchy/order',
  countMeaning: { countDefinitions: 'control constructors, collection items and explicit project command items',
    countFactorySites: 'named construction or lifecycle call sites', countBindings: 'source references only',
    countClassicSlots: 'template slot declarations', countEntryRoutes: 'traced interaction routes by category' },
  runtimeEvidenceGaps: [
    'The public UI records SDK license and host capability expressions. Edition-specific entitlement values and the complete Pro-only runtime catalog require product verification.',
    'Plugins provide IDs, menu items and properties at runtime. Their concrete button counts, labels and execution depend on the plugins loaded by the host.',
    'Selection, effective permissions, frame readiness, viewport and file contents affect visible entries and behavior.',
    'Undo, redo, native save and Office reopen behavior require feature verification.',
  ],
  countDefinitions: count(entries), countFactorySites: count(dynamicSites), countBindings: count(bindings), countClassicSlots: count(classicSlots),
  countEntryRoutes: Object.fromEntries(['resident', 'extension', 'overflow', 'contextual']
    .map(category => [category, entryRoutes.filter(route => route.category === category).length])),
  sourceFiles, entries, dynamicSites, bindings, classicSlots, entryRoutes }
const output = path.resolve(project, 'third_party/onlyoffice-ui/entry-inventory.json')
fs.mkdirSync(path.dirname(output), { recursive: true })
fs.writeFileSync(output, JSON.stringify(result, null, 2) + '\n')
console.log(JSON.stringify({ output: path.relative(project, output), files: sourceFiles.length, definitions: result.countDefinitions,
  factorySites: result.countFactorySites, bindings: result.countBindings, classicSlots: result.countClassicSlots, entryRoutes: result.countEntryRoutes }))
