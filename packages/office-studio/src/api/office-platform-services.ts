import type { OfficeServiceKey } from './office-plugins.ts'
import type { OfficeParserClient } from '../services/wasmAdapter.ts'
import type { OfficeWriterClient } from '../services/exportService.ts'

/** Each call creates an independently disposable parser owner. The client must
 * honor the existing typed import/control/budget contract, including file and
 * unit identity. Permission checks remain with the importing command. */
export type OfficeParserFactory = () => OfficeParserClient
/** Creates a writer with independent preparation/Worker ownership. Adapters
 * preserve the protocol 2 control, budgets, warnings and copy metrics. */
export type OfficeWriterFactory = () => OfficeWriterClient
export const OFFICE_PLATFORM_SERVICES = Object.freeze({
  parser: Symbol('office.platform.parser') as OfficeServiceKey<OfficeParserFactory>,
  writer: Symbol('office.platform.writer') as OfficeServiceKey<OfficeWriterFactory>,
})
export function assertOfficePlatformService(key: OfficeServiceKey, value: unknown): void {
  if (key === OFFICE_PLATFORM_SERVICES.parser && typeof value !== 'function') throw new TypeError('办公解析服务必须提供独立解析器工厂。')
  if (key === OFFICE_PLATFORM_SERVICES.writer && typeof value !== 'function') throw new TypeError('办公写出服务必须提供独立写出器工厂。')
}
