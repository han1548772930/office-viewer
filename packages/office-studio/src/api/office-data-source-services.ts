import type { OfficeServiceKey } from './office-plugins.ts'
import type { SheetLegacyQueryProvider } from './sheet-legacy-query-commands.ts'
import type { WorkbookExternalLinkSourceResolver } from '../features/sheet-workbench/sheet-external-link-service.ts'

/** Instance-scoped data-supply ports, not permission providers. Commands
 * retain all source, scope, lifetime and candidate checks with any override. */
export const OFFICE_DATA_SOURCE_SERVICES = Object.freeze({
  workbookExternalLinks: Symbol('office.workbook.externalLinkFiles') as OfficeServiceKey<WorkbookExternalLinkSourceResolver>,
  sheetLegacyQueries: Symbol('office.sheet.legacyQueryRows') as OfficeServiceKey<SheetLegacyQueryProvider>,
})

export function assertOfficeDataSourceService(key: OfficeServiceKey, value: unknown): void {
  if ((key === OFFICE_DATA_SOURCE_SERVICES.workbookExternalLinks || key === OFFICE_DATA_SOURCE_SERVICES.sheetLegacyQueries)
    && typeof value !== 'function') throw new TypeError('办公数据源适配器必须是函数。')
}
