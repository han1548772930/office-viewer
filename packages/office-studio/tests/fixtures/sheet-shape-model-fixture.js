import { createBlankWorkbook } from '../../src/domain/model.ts'
import { createSheetShape } from '../../src/features/sheet-shapes/sheet-shape-authoring.ts'

export const shapeRef = id => ({ kind: 'shape', id })
export const json = value => JSON.parse(JSON.stringify(value))
export function sheetShapeWorkbook() {
  const workbook = createBlankWorkbook('Shape contracts'); workbook.id = 'shape-contract'; workbook.activeSheetId = 'data'
  const sheet = workbook.sheets[0]; sheet.id = 'data'; sheet.name = 'Shapes'
  sheet.shapes = [
    createSheetShape('data', { id: 'first', preset: 'roundRect', name: 'First', left: 80, top: 80, width: 160, height: 100,
      shapeData: { version: 1, fill: { kind: 'solid', color: '#156082' }, text: { text: 'First text', color: '#FFFFFF' } } }),
    createSheetShape('data', { id: 'second', preset: 'ellipse', name: 'Second', left: 420, top: 180, width: 160, height: 100,
      shapeData: { version: 1, fill: { kind: 'solid', color: '#196B24' }, text: { text: 'Second text', color: '#FFFFFF' } } }),
    createSheetShape('data', { id: 'connector', preset: 'bentConnector3', left: 180, top: 120, width: 100, height: 80,
      shapeData: { version: 1, stroke: { fill: { kind: 'solid', color: '#E97132' }, width: 2 }, connector: {
        start: { x: 0, y: 0, shapeId: 'first', connectionIndex: 0 }, end: { x: 100, y: 80, shapeId: 'second', connectionIndex: 2 }, routing: 'orthogonal', endArrow: { kind: 'triangle', width: 'large', length: 'large' },
      } } }),
  ]
  return workbook
}
