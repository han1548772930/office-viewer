import fs from 'node:fs'
import path from 'node:path'
import ts from 'typescript'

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
  } else if (/\.[cm]?[jt]sx?$/u.test(location)) files.push(location)
}
for (const root of roots) visit(root)
let failures = 0, references = 0
for (const file of files) {
  const source = ts.createSourceFile(file, fs.readFileSync(file, 'utf8'), ts.ScriptTarget.Latest, true)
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
console.log(JSON.stringify({ syntaxFiles: files.length, relativeReferences: references, failures, typesChecked: false, testsRun: false, emittedFiles: 0 }))
process.exitCode = failures ? 1 : 0
