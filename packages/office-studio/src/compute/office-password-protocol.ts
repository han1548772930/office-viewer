import { ComputeError } from './errors.ts'
import { isCompleteArrayBufferView } from '../platform/wasm/task-protocol.ts'

export const OFFICE_PASSWORD_ALGORITHMS = { MD2: 16, MD4: 16, MD5: 16, 'RIPEMD-160': 20,
  'SHA-1': 20, 'SHA-256': 32, 'SHA-384': 48, 'SHA-512': 64, WHIRLPOOL: 64 } as const
export type OfficePasswordAlgorithm = keyof typeof OFFICE_PASSWORD_ALGORITHMS
export interface OfficePasswordParams { algorithm: OfficePasswordAlgorithm; spinCount: number; passwordBytes: number; saltBytes: number }
export interface OfficePasswordTask { kind: 'officePassword'; input: Uint8Array; params: OfficePasswordParams }
export interface OfficePasswordOutput { kind: 'officePassword'; hash: Uint8Array }
export function officePasswordMemory(params: OfficePasswordParams) {
  return { inputBytes: params.passwordBytes + params.saltBytes, outputBytes: OFFICE_PASSWORD_ALGORITHMS[params.algorithm], estimatedPeakBytes: 65536 }
}
export function validateOfficePasswordTask(value: unknown): asserts value is OfficePasswordTask {
  const task = value as OfficePasswordTask, params = task?.params
  if (!task || task.kind !== 'officePassword' || !(task.input instanceof Uint8Array) || !params
    || !Object.hasOwn(OFFICE_PASSWORD_ALGORITHMS, params.algorithm) || !Number.isSafeInteger(params.spinCount) || params.spinCount < 0 || params.spinCount > 10_000_000
    || !Number.isSafeInteger(params.passwordBytes) || params.passwordBytes < 0 || params.passwordBytes > 510 || params.passwordBytes % 2 !== 0
    || !Number.isSafeInteger(params.saltBytes) || params.saltBytes < 1 || params.saltBytes > 256
    || task.input.byteLength !== params.passwordBytes + params.saltBytes) throw new ComputeError('COMPUTE_INVALID_INPUT', 'Office 密码计算参数无效。')
}
export function readOfficePasswordOutput(value: unknown, params: OfficePasswordParams): OfficePasswordOutput | null {
  const output = value as OfficePasswordOutput
  return output?.kind === 'officePassword' && output.hash instanceof Uint8Array && isCompleteArrayBufferView(output.hash)
    && output.hash.length === OFFICE_PASSWORD_ALGORITHMS[params.algorithm] ? output : null
}
