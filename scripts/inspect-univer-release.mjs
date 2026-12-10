// Inspect inert release syntax without importing or evaluating commercial code.
import fs from 'node:fs'
import path from 'node:path'
import { createHash } from 'node:crypto'
import ts from 'typescript'

const config = JSON.parse(fs.readFileSync(new URL('./univer-reference.json', import.meta.url), 'utf8'))
const [slug, ...options] = process.argv.slice(2)
if (!slug || !/^[a-z][a-z0-9-]*$/.test(slug)) throw new Error('Supply a retained package directory name.')
const root = path.resolve(config.cacheDirectory)
const retained = JSON.parse(fs.readFileSync(path.join(root, 'retained-packages.json'), 'utf8'))
if (!retained.some(entry => entry.directory === slug && entry.version === config.version)) throw new Error('Package is not retained at the fixed version.')
const symbols = new Set((options.find(value => value.startsWith('--symbols='))?.slice(10) ?? '').split(',').filter(Boolean))
const search = options.find(value => value.startsWith('--search='))?.slice(9)
const imports = options.includes('--imports')
const printer = ts.createPrinter({ newLine: ts.NewLineKind.LineFeed })

function files(directory) {
  return fs.readdirSync(directory, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name)).flatMap(entry => {
    const file = path.join(directory, entry.name)
    return entry.isDirectory() ? entry.name === 'locale' ? [] : files(file) : file.endsWith('.js') ? [file] : []
  })
}

for (const file of files(path.join(root, slug, 'package/lib/es')).filter(file => options.includes('--all-modules') || path.basename(file) === 'index.js')) {
  const content = fs.readFileSync(file, 'utf8')
  const source = ts.createSourceFile(file, content, ts.ScriptTarget.Latest, true, ts.ScriptKind.JS)
  const sha256 = createHash('sha256').update(content).digest('hex')
  const selected = new Set(symbols)
  for (const statement of source.statements) {
    if (!ts.isExportDeclaration(statement) || !statement.exportClause || !ts.isNamedExports(statement.exportClause)) continue
    for (const element of statement.exportClause.elements) {
      if (symbols.has(element.name.text)) selected.add((element.propertyName ?? element.name).text)
    }
  }
  const print = (name, node) => {
    const offset = node.getStart(source)
    const location = source.getLineAndCharacterOfPosition(offset)
    const identity = { file: path.relative(root, file).replaceAll('\\', '/'), sha256, name,
      offset, end: node.getEnd(), line: location.line + 1, column: location.character + 1 }
    if (selected.has(name) || imports && ts.isImportDeclaration(node)) {
      console.log(JSON.stringify(identity))
      console.log(printer.printNode(ts.EmitHint.Unspecified, node, source))
    } else if (search && node.getText(source).includes(search)) console.log(JSON.stringify(identity))
  }
  for (const statement of source.statements) {
    if (ts.isImportDeclaration(statement)) {
      print('import', statement)
      const bindings = statement.importClause?.namedBindings
      if (bindings && ts.isNamedImports(bindings)) for (const element of bindings.elements) {
        if (!selected.has(element.name.text)) continue
        console.log(JSON.stringify({ file: path.relative(root, file).replaceAll('\\', '/'), sha256,
          name: element.name.text, imported: (element.propertyName ?? element.name).text,
          module: statement.moduleSpecifier.text, offset: element.getStart(source), end: element.getEnd() }))
      }
    }
    else if (ts.isVariableStatement(statement)) {
      for (const declaration of statement.declarationList.declarations) print(declaration.name.getText(source), declaration)
    } else if (ts.isFunctionDeclaration(statement) || ts.isClassDeclaration(statement)) print(statement.name?.text ?? '', statement)
    else if (ts.isExpressionStatement(statement)) print(statement.expression.getText(source).slice(0, 80), statement)
  }
}
