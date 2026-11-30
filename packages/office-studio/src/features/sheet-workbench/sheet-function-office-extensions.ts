import type { SheetFunctionMetadata, SheetFunctionParameter } from './sheet-function-metadata.ts'

export interface SheetFunctionOfficeExtension { sourceMaximum?: number; officeExtensionSource?: string }
const parameter = (key: string, name: string, detail: string, example: string): SheetFunctionParameter => ({ key, name, detail, example, required: false, repeat: false })
const caseParameter = parameter('caseSensitivity', '大小写', '0 区分大小写；1 忽略大小写。默认值为 0。', '0')
const extensions: Readonly<Record<string, { maximum: number; url: string; parameters: SheetFunctionParameter[]; difference: string }>> = {
  REGEXTEST: { maximum: 3, url: 'https://support.microsoft.com/en-us/excel/functions/regextest-function', parameters: [caseParameter],
    difference: '固定 REGEXMATCH 别名为 2 参数；本地增加 Office 的 case_sensitivity 参数。正则引擎仍遵守固定版 JavaScript admission contract。' },
  REGEXEXTRACT: { maximum: 4, url: 'https://support.microsoft.com/en-us/excel/functions/regexextract-function',
    parameters: [parameter('returnMode', '返回模式', '显式 0 返回首次完整匹配；1 返回全部匹配；2 返回首次捕获组。不传第三参数时保留固定版的捕获组默认值。全部匹配使用纵向数组。', '0'), caseParameter],
    difference: '固定实现仅 2 参数，默认提取首次捕获组；本地保留旧默认，并增加 Office 显式 return_mode 和 case_sensitivity。全部匹配纵向输出，方向未由公开文本核实；不宣称完整 PCRE2。' },
  REGEXREPLACE: { maximum: 5, url: 'https://support.microsoft.com/en-us/excel/functions/regexreplace-function',
    parameters: [parameter('occurrence', '匹配序号', '0 替换全部匹配；正数替换第 N 个；负数从最后一个匹配倒数。默认值为 0。', '0'), caseParameter],
    difference: '固定实现为 3 参数；本地增加 Office occurrence 和 case_sensitivity，并保留固定 JavaScript 替换引用及安全检查。' },
}
export function extendSheetFunctionParameters<T extends SheetFunctionMetadata>(entry: T): T & SheetFunctionOfficeExtension {
  const extension = extensions[entry.name]
  return extension ? { ...entry, sourceMaximum: entry.maximum, maximum: extension.maximum, officeExtensionSource: extension.url,
    parameters: [...entry.parameters, ...extension.parameters], arityDifference: extension.difference } : entry
}
