import type { OfficeServiceKey } from './office-plugins.ts'
import type { OfficeParserClient } from '../services/wasmAdapter.ts'

/** Each call creates an independently disposable parser owner. The client must
 * honor the existing typed import/control/budget contract, including file and
 * unit identity. Permission checks remain with the importing command. */
export type OfficeParserFactory = () => OfficeParserClient
export const OFFICE_PLATFORM_SERVICES = Object.freeze({
  parser: Symbol('office.platform.parser') as OfficeServiceKey<OfficeParserFactory>,
})
export function assertOfficePlatformService(key: OfficeServiceKey, value: unknown): void {
  if (key === OFFICE_PLATFORM_SERVICES.parser && typeof value !== 'function') throw new TypeError('办公解析服务必须提供独立解析器工厂。')
}
