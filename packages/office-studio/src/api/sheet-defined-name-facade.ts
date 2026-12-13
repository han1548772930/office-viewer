import type { FWorksheet } from './facade.ts'
import type { OfficeStudio } from './office-studio.ts'
import { columnLabel } from '../features/formula/formula-reference-areas.ts'
import { listSheetDefinedNames, SHEET_DEFINED_NAME_COMMANDS, SHEET_NAME_WORKBOOK_SCOPE, validateSheetDefinedName, type SheetDefinedName } from '../features/sheet-workbench/sheet-defined-names.ts'

export function readableSheetNames(api: OfficeStudio, unitId: string) {
  api.assertContentReadAllowed(unitId)
  const book = api.getWorkbookModel(unitId)
  if (!book) throw new Error('工作簿已关闭。')
  return listSheetDefinedNames(book, unitId, (id, range) => range ? api.assertCanViewRange(unitId, id, range) : api.assertCanViewWorksheet(unitId, id))
}

function rangeText(row: number, column: number, numRows: number, numColumns: number) {
  if (![row, column, numRows, numColumns].every(Number.isSafeInteger) || row < 0 || column < 0 || numRows < 1 || numColumns < 1
    || row + numRows > 1048576 || column + numColumns > 16384) throw new RangeError('名称引用区域无效。')
  const first = `${columnLabel(column)}${row + 1}`
  return numRows === 1 && numColumns === 1 ? first : `${first}:${columnLabel(column + numColumns - 1)}${row + numRows}`
}

export class FDefinedNameBuilder {
  private draft: SheetDefinedName
  private readonly api: OfficeStudio
  private readonly unitId: string
  constructor(api: OfficeStudio, unitId: string) {
    this.api = api
    this.unitId = unitId
    this.draft = { id: crypto.randomUUID(), unitId, name: '', formulaOrRefString: '', localSheetId: SHEET_NAME_WORKBOOK_SCOPE }
  }
  load(value: SheetDefinedName) {
    if (value.unitId !== this.unitId) throw new Error('定义名称不属于当前工作簿。')
    this.draft = { ...value }
    return this
  }
  setName(value: string) { this.draft.name = value; return this }
  setFormula(value: string) { return this.setRef(value.startsWith('=') ? value : `=${value}`) }
  setRef(value: string) { this.draft.formulaOrRefString = value; return this }
  setRefByRange(row: number, column: number, numRows: number, numColumns: number) { return this.setRef(rangeText(row, column, numRows, numColumns)) }
  setComment(value: string) { this.draft.comment = value; return this }
  setScopeToWorksheet(sheet: FWorksheet) {
    if (sheet.getWorkbook().getId() !== this.unitId) throw new Error('工作表不属于当前工作簿。')
    this.draft.localSheetId = sheet.getSheetId()
    return this
  }
  setScopeToWorkbook() { this.draft.localSheetId = SHEET_NAME_WORKBOOK_SCOPE; return this }
  setHidden(hidden: boolean) { this.draft.hidden = hidden; return this }
  build(): SheetDefinedName {
    const api = this.api, unitId = this.unitId, book = api.getWorkbookModel(unitId)
    if (!book) throw new Error('工作簿已关闭。')
    api.assertContentReadAllowed(unitId)
    validateSheetDefinedName(book, this.draft, {
      editSheet: id => api.assertCanEditWorksheet(unitId, id), editCell: (id, range) => api.assertCanEditRange(unitId, id, range),
      view: (id, range) => range ? api.assertCanViewRange(unitId, id, range) : api.assertCanViewWorksheet(unitId, id),
      customFunctions: api.getFormulaCustomFunctions().descriptors,
    }, this.draft.id)
    return { ...this.draft }
  }
}

export class FDefinedName {
  private readonly api: OfficeStudio
  private readonly unitId: string
  private readonly id: string
  constructor(api: OfficeStudio, unitId: string, id: string) {
    this.api = api
    this.unitId = unitId
    this.id = id
  }
  private current() {
    const entry = readableSheetNames(this.api, this.unitId).find(item => item.id === this.id)
    if (!entry) throw new Error('定义名称已删除或当前无权查看。')
    return entry
  }
  private update(builder: FDefinedNameBuilder) {
    if (!this.api.executeCommandSync(SHEET_DEFINED_NAME_COMMANDS.set, builder.build())) throw new Error('无法修改定义名称。')
  }
  getName() { return this.current().name }
  getFormulaOrRefString() { return this.current().formulaOrRefString }
  getComment() { return this.current().comment }
  getLocalSheetId() { return this.current().localSheetId }
  isWorkbookScope() { return this.getLocalSheetId() === SHEET_NAME_WORKBOOK_SCOPE }
  isHidden() { return this.current().hidden === true }
  toBuilder() { return new FDefinedNameBuilder(this.api, this.unitId).load(this.current()) }
  setName(value: string) { this.update(this.toBuilder().setName(value)) }
  setFormula(value: string) { this.update(this.toBuilder().setFormula(value)) }
  setRef(value: string) { this.update(this.toBuilder().setRef(value)) }
  setRefByRange(row: number, column: number, numRows: number, numColumns: number) { this.update(this.toBuilder().setRefByRange(row, column, numRows, numColumns)) }
  setComment(value: string) { this.update(this.toBuilder().setComment(value)) }
  setScopeToWorksheet(sheet: FWorksheet) { this.update(this.toBuilder().setScopeToWorksheet(sheet)) }
  setScopeToWorkbook() { this.update(this.toBuilder().setScopeToWorkbook()) }
  setHidden(value: boolean) { this.update(this.toBuilder().setHidden(value)) }
  delete() { return this.api.executeCommandSync<SheetDefinedName, boolean>(SHEET_DEFINED_NAME_COMMANDS.remove, this.current()) }
}
