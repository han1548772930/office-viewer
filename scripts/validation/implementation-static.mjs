import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'
import ts from 'typescript'
const { parse: parseSfc, compileTemplate } = createRequire(new URL('../../packages/office-studio/package.json', import.meta.url))('vue/compiler-sfc')

// Read-only syntax/reference checks for the implementation phase. No type
// checking, tests, emitted code, dev server, WASM or frontend build is run.
const roots = process.argv.slice(2)
if (!roots.length) roots.push('packages/office-studio/src', 'examples/workbench/src')
const files = []
function visit(location) {
  const stat = fs.statSync(location)
  if (stat.isDirectory()) {
    for (const entry of fs.readdirSync(location, { withFileTypes: true })) {
      if (['node_modules', 'dist', 'target', 'test-results'].includes(entry.name)) continue
      visit(path.join(location, entry.name))
    }
  } else if (/\.(?:[cm]?[jt]sx?|vue)$/u.test(location)) files.push(location)
}
for (const root of roots) visit(root)
let failures = 0, references = 0, templates = 0
for (const file of files) {
  let content = fs.readFileSync(file, 'utf8')
  if (file.endsWith('.vue')) {
    const parsed = parseSfc(content, { filename: file })
    for (const issue of parsed.errors) { console.error(`${file} ${String(issue)}`); failures++ }
    const template = parsed.descriptor.template
    if (template && !template.src && !template.lang) {
      // Compile only in memory to validate directive/expression syntax. This
      // does not resolve components, type-check bindings or emit build output.
      const result = compileTemplate({ source: template.content, filename: file, id: 'implementation-static',
        compilerOptions: { expressionPlugins: ['typescript'] } })
      templates++
      for (const issue of result.errors) { console.error(`${file} ${String(issue)}`); failures++ }
    }
    content = [parsed.descriptor.script?.content, parsed.descriptor.scriptSetup?.content].filter(Boolean).join('\n')
  }
  const source = ts.createSourceFile(file.endsWith('.vue') ? file + '.ts' : file, content, ts.ScriptTarget.Latest, true)
  for (const issue of source.parseDiagnostics) {
    const { line, character } = source.getLineAndCharacterOfPosition(issue.start ?? 0)
    console.error(`${file}:${line + 1}:${character + 1} ${ts.flattenDiagnosticMessageText(issue.messageText, '\n')}`)
    failures++
  }
  for (const node of source.statements) {
    if (!ts.isImportDeclaration(node) && !ts.isExportDeclaration(node)) continue
    const value = node.moduleSpecifier
    if (!value || !ts.isStringLiteral(value) || !value.text.startsWith('.')) continue
    references++
    const target = path.resolve(path.dirname(file), value.text.split(/[?#]/u, 1)[0])
    if (![target, ...['.ts', '.tsx', '.js', '.mjs', '.vue', '/index.ts', '/index.js'].map(extension => target + extension)]
      .some(candidate => fs.existsSync(candidate))) {
      console.error(`${file} missing relative module ${value.text}`); failures++
    }
  }
}
console.log(JSON.stringify({ syntaxFiles: files.length, templateSyntaxFiles: templates, relativeReferences: references, failures, typesChecked: false, testsRun: false, emittedFiles: 0 }))
process.exitCode = failures ? 1 : 0
