"""Read pinned Univer source literals; never execute upstream TypeScript.

Regenerate the local registration sources/arity and function-wizard metadata.
This is source inventory/code generation, not behavioral acceptance.
"""
from __future__ import annotations

import argparse
import ast
import json
import re
from collections import Counter
from pathlib import Path


TOKEN = re.compile(r"\s+|//[^\n]*|/\*[\s\S]*?\*/|'(?:\\[\s\S]|[^'\\])*'|\"(?:\\[\s\S]|[^\"\\])*\"|`(?:\\[\s\S]|[^`\\])*`|-?\d+(?:\.\d+)?|[\w$]+(?:\.[\w$]+)*|.")


def tokens(source: str) -> list[str]:
    return [part for part in TOKEN.findall(source) if not part.isspace() and not part.startswith(('//', '/*'))]


def literal_string(token: str) -> str:
    if token.startswith('`'):
        if '${' in token:
            raise ValueError('Dynamic template is not a source literal')
        token = "'" + token[1:-1].replace("'", "\\'").replace('\n', '\\n').replace('\r', '\\r') + "'"
    return ast.literal_eval(token)


class LiteralReader:
    def __init__(self, source: str):
        self.parts = tokens(source)
        self.position = 0

    def take(self, expected: str | None = None) -> str:
        part = self.parts[self.position]
        self.position += 1
        if expected is not None and part != expected:
            raise ValueError(f'Expected {expected!r}, read {part!r} at token {self.position}')
        return part

    def value(self):
        part = self.take()
        if part == '{':
            result = {}
            while self.parts[self.position] != '}':
                key = self.take()
                key = literal_string(key) if key[0] in "'\"`" else key
                self.take(':')
                result[key] = self.value()
                if self.parts[self.position] != '}':
                    self.take(',')
            self.take('}')
            return result
        if part == '[':
            result = []
            while self.parts[self.position] != ']':
                result.append(self.value())
                if self.parts[self.position] != ']':
                    self.take(',')
            self.take(']')
            return result
        if part[0] in "'\"`":
            value = literal_string(part)
            while self.parts[self.position] == '+':
                self.take('+')
                value += literal_string(self.take())
            return value
        if re.fullmatch(r'-?\d+(?:\.\d+)?', part):
            return float(part) if '.' in part else int(part)
        return {'true': True, 'false': False, 'null': None}.get(part, part)


def assigned_literal(path: Path, declaration: str):
    text = path.read_text(encoding='utf-8-sig')
    match = re.search(declaration, text)
    if not match:
        raise ValueError(f'No literal declaration in {path}')
    return LiteralReader(text[match.end():]).value()


def enum_values(path: Path) -> dict[str, str]:
    text = ' '.join(tokens(path.read_text(encoding='utf-8-sig')))
    return {key: literal_string(value) for key, value in re.findall(r"(\w+)\s*=\s*('(?:\\.|[^'\\])*'|\"(?:\\.|[^\"\\])*\")", text)}


def resolved_module(directory: Path, specifier: str) -> Path:
    path = directory / specifier
    candidates = [path.with_suffix('.ts'), path / 'index.ts']
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError(f'Upstream import {specifier} from {directory}')


def concrete_arity(path: Path, seen: frozenset[Path] = frozenset()) -> tuple[int | None, int | None, list[Path]]:
    if path in seen:
        raise ValueError(f'Cyclic upstream inheritance: {path}')
    source = ' '.join(tokens(path.read_text(encoding='utf-8-sig')))
    minimum = re.search(r'\bminParams\s*(?::\s*number\s*)?=\s*(-?\d+)\s*;', source)
    maximum = re.search(r'\bmaxParams\s*(?::\s*number\s*)?=\s*(-?\d+)\s*;', source)
    minimum_value, maximum_value = int(minimum[1]) if minimum else None, int(maximum[1]) if maximum else None
    sources = [path]
    if minimum is None or maximum is None:
        parent = re.search(r'\bclass\s+\w+\s+extends\s+(\w+)\s*\{', source)
        if parent:
            for imported, specifier in re.findall(r"import\s*\{([^}]+)\}\s*from\s*('(?:\\.|[^'\\])*'|\"(?:\\.|[^\"\\])*\")", source):
                if parent[1] in [symbol.strip() for symbol in imported.split(',')]:
                    inherited_minimum, inherited_maximum, inherited_sources = concrete_arity(resolved_module(path.parent, literal_string(specifier)), seen | {path})
                    if minimum is None:
                        minimum_value = inherited_minimum
                    if maximum is None:
                        maximum_value = inherited_maximum
                    sources.extend(inherited_sources)
                    break
    return minimum_value, maximum_value, sources


def registrations(upstream: Path) -> list[dict]:
    result = []
    root = upstream / 'packages/engine-formula/src/functions'
    for map_path in sorted(root.glob('*/function-map.ts')):
        category = map_path.parent.name
        source = ' '.join(tokens(map_path.read_text(encoding='utf-8-sig')))
        names = enum_values(map_path.parent / 'function-names.ts')
        imports = {}
        for imported, specifier in re.findall(r"import\s*\{([^}]+)\}\s*from\s*('(?:\\.|[^'\\])*'|\"(?:\\.|[^\"\\])*\")", source):
            for symbol in imported.split(','):
                symbol = symbol.strip()
                if symbol.startswith('FUNCTION_NAMES_'):
                    continue
                imports[symbol] = resolved_module(map_path.parent, literal_string(specifier))
        for implementation, enum_key in re.findall(r'\[\s*(\w+)\s*,\s*FUNCTION_NAMES_\w+\.(\w+)\s*\]', source):
            implementation_path = imports[implementation]
            minimum, maximum, arity_sources = concrete_arity(implementation_path)
            office_maximum = 255 if names[enum_key] == 'SWITCH' and (maximum is None or maximum < 0) else None
            if minimum is None or minimum < 0 or (maximum is None or maximum < 0) and office_maximum is None:
                raise ValueError(f'Missing concrete source arity: {implementation_path}')
            result.append({'name': names[enum_key], 'category': category, 'minimum': minimum, 'maximum': office_maximum if office_maximum else maximum,
                           'source': implementation_path.relative_to(upstream).as_posix(),
                           **({'aritySources': [path.relative_to(upstream).as_posix() for path in arity_sources]} if len(arity_sources) > 1 else {}),
                           **({'arityDifference': '固定实现未覆盖 maxParams（继承 -1）；本地沿用 Office 的 255 参数上限。'} if office_maximum else {})})
    duplicates = [name for name, count in Counter(entry['name'] for entry in result).items() if count > 1]
    if duplicates:
        raise ValueError(f'Duplicate actual registrations: {duplicates}')
    return result


CATEGORY_LABELS = {'array': '数组', 'compatibility': '兼容', 'database': '数据库', 'date': '日期与时间', 'engineering': '工程',
                   'financial': '财务', 'information': '信息', 'logical': '逻辑', 'lookup': '查找与引用', 'math': '数学',
                   'meta': '运算符', 'statistical': '统计', 'text': '文本', 'univer': 'Univer', 'web': 'Web'}


def metadata(upstream: Path, registry: list[dict]) -> list[dict]:
    descriptions = {}
    engine = upstream / 'packages/engine-formula/src'
    for path in sorted((engine / 'services/formula/function-list').glob('*.ts')):
        if path.name == 'function-list.ts':
            continue
        category = path.stem
        names = enum_values(engine / 'functions' / category / 'function-names.ts')
        locale_path = engine / 'locale/function-list' / category / 'zh-CN.ts'
        locale = assigned_literal(locale_path, r'const\s+locale[^=]*=\s*')
        entries = assigned_literal(path, r'export\s+const\s+FUNCTION_LIST_\w+[^=]*=\s*')
        for entry in entries:
            enum_key = entry['functionName'].split('.')[-1]
            name = names[enum_key]
            translated = locale.get(enum_key, locale.get(name, {}))
            parameters = []
            for parameter in entry['functionParameter']:
                key = parameter['name'].split('.')[-2]
                wording = translated.get('functionParameter', {}).get(key, {})
                parameters.append({'key': key, 'name': wording.get('name', key), 'detail': wording.get('detail', ''),
                                   'example': parameter.get('example', ''), 'required': bool(parameter['require']), 'repeat': bool(parameter['repeat'])})
            descriptions[name] = {'label': translated.get('abstract', name), 'description': translated.get('description', name), 'parameters': parameters,
                                  'descriptionSource': path.relative_to(upstream).as_posix(), 'localeSource': locale_path.relative_to(upstream).as_posix()}
    descriptions['REGEXTEST'] = {**descriptions['REGEXMATCH'], 'descriptorAlias': 'REGEXMATCH'}
    manual = {
        'ANCHORARRAY': ('动态数组溢出引用', '返回指定公式单元格的完整动态数组，等价于锚点后的 # 溢出运算符。',
                        [('reference', '锚点引用', '指向动态数组公式所在单元格。', 'A1', True, False)]),
        'GROUPBY': ('按字段分组汇总', '按行字段生成分组汇总，支持多个汇总函数、字段标题、总计、排序和筛选。',
                    [('rowFields', '行字段', '用于分组的一列或多列。', 'A2:A10', True, False), ('values', '值', '需要汇总的值区域。', 'B2:B10', True, False),
                     ('function', '汇总函数', 'SUM、COUNT、COUNTA、MIN、MAX、PERCENTOF、ARRAYTOTEXT 或 LAMBDA。', 'SUM', True, False),
                     ('fieldHeaders', '字段标题', '字段标题模式。', '0', False, False), ('totalDepth', '总计层级', '是否显示总计。', '1', False, False),
                     ('sortOrder', '排序', '带符号的一基列序号；0 保留分组顺序。', '0', False, False), ('filterArray', '筛选数组', '与源行对应的逻辑筛选条件。', 'B2:B10>0', False, False)]),
        'PERCENTOF': ('子集占比', '返回 SUM(子集) / SUM(全集)，也可作为 GROUPBY 汇总函数。',
                      [('dataSubset', '数据子集', '需要计算占比的数据。', 'A1:A3', True, False), ('dataAll', '数据全集', '作为分母的数据全集。', 'A1:A10', True, False)]),
        'COMPARE': ('比较运算', '比较两个标量或逐元素数组值。', [('left', '左值', '左侧比较值。', 'A1', True, False), ('right', '右值', '右侧比较值。', 'B1', True, False)]),
        'DIVIDED': ('除法运算', '计算两个标量或数组的除法。', [('left', '被除数', '被除数或数组。', 'A1', True, False), ('right', '除数', '除数或数组。', 'B1', True, False)]),
        'MINUS': ('减法运算', '计算两个标量或逐元素数组的减法。', [('left', '左值', '被减数或数组。', 'A1', True, False), ('right', '右值', '减数或数组。', 'B1', True, False)]),
        'MULTIPLY': ('乘法运算', '计算两个标量或逐元素数组的乘法。', [('left', '左值', '左侧乘数。', 'A1', True, False), ('right', '右值', '右侧乘数。', 'B1', True, False)]),
        'PLUS': ('加法运算', '计算两个标量或逐元素数组的加法。', [('left', '左值', '左侧加数或数组。', 'A1', True, False), ('right', '右值', '右侧加数或数组。', 'B1', True, False)]),
        'CUBE': ('多区域引用', '将多个引用保留为多个区域，供 INDEX 的 area_num 等引用操作使用。',
                 [('reference1', '引用 1', '第一个区域引用。', 'A1:B3', True, False), ('reference2', '其他引用', '后续区域引用。', 'D1:E3', False, True)]),
    }
    result = []
    missing = []
    for entry in registry:
        name = entry['name']
        descriptor = descriptions.get(name)
        if descriptor is None:
            if name not in manual:
                missing.append(name)
                continue
            label, description, parameters = manual[name]
            descriptor = {'label': label, 'description': description,
                          'parameters': [dict(zip(['key', 'name', 'detail', 'example', 'required', 'repeat'], values)) for values in parameters],
                          'descriptionSource': entry['source'], 'localeSource': '', 'sourceDescription': False}
        elif not all(parameter['detail'] for parameter in descriptor['parameters']):
            print('Parameter wording missing:', name)
        result.append({**entry, 'category': CATEGORY_LABELS[entry['category']], **descriptor})
    if missing:
        raise ValueError(f'Missing source descriptions: {missing}')
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--upstream', type=Path, default=Path('E:/rust_test/univer'))
    parser.add_argument('--project', type=Path, default=Path(__file__).resolve().parents[1])
    args = parser.parse_args()
    registry = registrations(args.upstream.resolve())
    entries = metadata(args.upstream.resolve(), registry)
    target = args.project / 'packages/office-studio/src/features/formula'
    header = '/** Source inventory generated from Univer v1.6.0, commit eaf4cfa04fabdbcfc922c692f3450459f8a29546.\n * Registration and description coverage do not establish behavioral acceptance.\n */\n'
    declaration = 'export interface FormulaFunctionRegistration { name: string; category: string; minimum: number; maximum: number; source: string; arityDifference?: string; aritySources?: readonly string[] }\n'
    payload = header + declaration + 'export const FORMULA_FUNCTION_REGISTRATIONS: readonly FormulaFunctionRegistration[] = [\n'
    payload += ''.join('  ' + json.dumps(entry, ensure_ascii=False) + ',\n' for entry in registry) + ']\n'
    (target / 'formula-function-registry.ts').write_text(payload, encoding='utf-8', newline='\n')
    attribution = '/**\n * Copyright 2023-present DreamNum Co., Ltd.\n * Licensed under the Apache License, Version 2.0.\n * http://www.apache.org/licenses/LICENSE-2.0\n * Adapted source descriptions and Chinese locale strings; see each source path.\n */\n'
    declaration = 'export interface SheetFunctionParameter { key: string; name: string; detail: string; example: string; required: boolean; repeat: boolean }\n'
    declaration += 'export interface SheetFunctionMetadata { name: string; label: string; description: string; category: string; minimum: number; maximum: number; source: string; descriptionSource: string; localeSource: string; sourceDescription?: boolean; descriptorAlias?: string; arityDifference?: string; aritySources?: readonly string[]; parameters: readonly SheetFunctionParameter[] }\n'
    payload = attribution + header + declaration + 'export const SHEET_FUNCTION_METADATA: readonly SheetFunctionMetadata[] = [\n'
    payload += ''.join('  ' + json.dumps(entry, ensure_ascii=False) + ',\n' for entry in entries) + ']\n'
    (args.project / 'packages/office-studio/src/features/sheet-workbench/sheet-function-metadata.ts').write_text(payload, encoding='utf-8', newline='\n')
    print(json.dumps({'uniqueActualRegistrations': len(registry), 'categories': dict(Counter(entry['category'] for entry in registry)),
                      'sourceDescriptions': sum(entry.get('sourceDescription', True) for entry in entries),
                      'localSourceDescriptors': [entry['name'] for entry in entries if entry.get('sourceDescription') is False]}, ensure_ascii=False))


if __name__ == '__main__':
    main()
