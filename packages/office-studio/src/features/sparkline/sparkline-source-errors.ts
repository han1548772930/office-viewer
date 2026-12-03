import { ComputeError } from '../../compute/errors.ts'

/** Distinguish an ACL denial from malformed author data or a cancelled task. */
export class SparklineSourceAccessDenied extends ComputeError {
  constructor() { super('COMPUTE_INVALID_INPUT', '当前用户无权读取迷你图的数据、日期或公式依赖。') }
}

export class SparklineSourceUnavailable extends ComputeError {
  readonly sourceStatus: 'unresolved' | 'broken' | 'invalid'
  readonly reason: string
  constructor(sourceStatus: 'unresolved' | 'broken' | 'invalid', reason: string) {
    super('COMPUTE_INVALID_INPUT', `迷你图来源无法准备：${reason}。`)
    this.sourceStatus = sourceStatus
    this.reason = reason
  }
}
