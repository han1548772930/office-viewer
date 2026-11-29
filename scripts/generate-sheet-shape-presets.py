"""Generate data only; never import or execute the application or a commercial SDK.

Input: Apache POI 5.4.1's DrawingML preset definitions, retained with its license
and notice. Output uses this project's namespace-free domain geometry contract.
"""
from pathlib import Path
import hashlib
import json
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / 'third_party/apache-poi-shapes/presetShapeDefinitions.xml'
EXPECTED = 'a7dad593d27bd70536b41da9b761fa16409536cc0c25ef2b6c7a61c5d9b3e738'
if hashlib.sha256(SOURCE.read_bytes()).hexdigest() != EXPECTED:
    raise ValueError('Expected pinned Apache POI 5.4.1 geometry data')

def name(node):
    return node.tag.rsplit('}', 1)[-1]

def child(node, key):
    return next((entry for entry in node if name(entry) == key), None)

def children(node, key):
    group = child(node, key)
    return list(group) if group is not None else []

def coordinate(value):
    try:
        return int(value)
    except ValueError:
        return value

definitions = {}
operators = set()
for shape in ET.fromstring(SOURCE.read_bytes()):
    result = {'adjustments': [], 'guides': [], 'handles': [], 'connections': [],
              'textRect': {'left': 'l', 'top': 't', 'right': 'r', 'bottom': 'b'}, 'paths': []}
    for group, key in [('avLst', 'adjustments'), ('gdLst', 'guides')]:
        for entry in children(shape, group):
            operators.add(entry.attrib['fmla'].split()[0])
            result[key].append({'name': entry.attrib['name'], 'formula': entry.attrib['fmla']})
    handle_keys = {'gdRefX': 'xGuide', 'gdRefY': 'yGuide', 'gdRefR': 'radiusGuide', 'gdRefAng': 'angleGuide',
                   'minX': 'minX', 'maxX': 'maxX', 'minY': 'minY', 'maxY': 'maxY',
                   'minR': 'minRadius', 'maxR': 'maxRadius', 'minAng': 'minAngle', 'maxAng': 'maxAngle'}
    for entry in children(shape, 'ahLst'):
        pos = child(entry, 'pos')
        handle = {'kind': 'polar' if name(entry) == 'ahPolar' else 'xy',
                  'x': coordinate(pos.attrib['x']), 'y': coordinate(pos.attrib['y'])}
        handle.update({target: coordinate(entry.attrib[key]) for key, target in handle_keys.items() if key in entry.attrib})
        result['handles'].append(handle)
    for entry in children(shape, 'cxnLst'):
        pos = child(entry, 'pos')
        result['connections'].append({'x': coordinate(pos.attrib['x']), 'y': coordinate(pos.attrib['y']), 'angle': coordinate(entry.attrib['ang'])})
    rect = child(shape, 'rect')
    if rect is not None:
        result['textRect'] = {target: coordinate(rect.attrib[key]) for key, target in [('l', 'left'), ('t', 'top'), ('r', 'right'), ('b', 'bottom')]}
    commands = {'moveTo': 'move', 'lnTo': 'line', 'cubicBezTo': 'cubic', 'quadBezTo': 'quadratic', 'arcTo': 'arc', 'close': 'close'}
    for path in children(shape, 'pathLst'):
        item = {'commands': []}
        for key, target in [('w', 'width'), ('h', 'height')]:
            if key in path.attrib:
                item[target] = int(path.attrib[key])
        if 'fill' in path.attrib:
            item['fill'] = path.attrib['fill']
        for key, target in [('stroke', 'stroke'), ('extrusionOk', 'extrusion')]:
            if key in path.attrib:
                item[target] = path.attrib[key] not in ['false', '0']
        for entry in path:
            kind = name(entry)
            if kind not in commands:
                raise ValueError('Unknown DrawingML path command: '+kind)
            values = [coordinate(entry.attrib[key]) for key in ['wR', 'hR', 'stAng', 'swAng']] if kind == 'arcTo' else [coordinate(point.attrib[key]) for point in entry for key in ['x', 'y']]
            item['commands'].append({'kind': commands[kind], 'values': values})
        result['paths'].append(item)
    definitions[name(shape)] = result

output = ROOT / 'packages/office-studio/src/features/sheet-shapes/data/drawingml-presets.json'
output.parent.mkdir(parents=True, exist_ok=True)
output.write_text(json.dumps(definitions, ensure_ascii=False, separators=(',', ':'))+'\n', encoding='utf-8')
print(json.dumps({'definitions': len(definitions), 'operators': sorted(operators), 'bytes': output.stat().st_size,
                  'guides': sum(len(item['guides']) for item in definitions.values()),
                  'paths': sum(len(item['paths']) for item in definitions.values()),
                  'handles': sum(len(item['handles']) for item in definitions.values())}))
