"""Cache exact public Pro releases as inert reference data; never run SDK code."""
import base64
import hashlib
import json
import re
import shutil
import subprocess
import tarfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path, PurePosixPath
from urllib.error import HTTPError
from urllib.parse import urlsplit
from urllib.request import urlopen
from time import sleep

PROJECT = Path(__file__).resolve().parents[1]
CONFIG = json.loads((PROJECT / 'scripts/univer-reference.json').read_text('utf8'))
VERSION = CONFIG['version']
ROOT = PROJECT / CONFIG['cacheDirectory']
REG = 'https://registry.npmjs.org/'
ORG = REG + '-/org/univerjs-pro/package'


def json_url(url):
    with urlopen(url, timeout=60) as response:
        return json.load(response)


def write_json(path, value):
    part = path.with_suffix('.tmp')
    part.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', 'utf8')
    part.replace(path)


def family(name, families):
    slug = name.split('/')[-1]
    return any(slug == prefix or slug.startswith(prefix + '-') for prefix in families)


def metadata(name):
    endpoint = REG + name.replace('/', '%2f') + '/' + VERSION
    for attempt in range(3):
        try:
            manifest = json_url(endpoint)
            if manifest.get('name') != name or manifest.get('version') != VERSION:
                raise ValueError('unexpected package identity: ' + name)
            return manifest
        except HTTPError as error:
            if error.code == 404:
                return None
            if attempt == 2:
                raise
        except (OSError, ValueError):
            if attempt == 2:
                raise
        sleep(1 + attempt)


def discover():
    organization = json_url(ORG)
    seeds = {name for name in organization
             if re.fullmatch(r'@univerjs-pro/[a-z0-9-]+', name)
             and family(name, CONFIG['productFamilies'])}
    seeds.update(CONFIG['sharedRoots'])
    if not all('@univerjs-pro/' + product in seeds
               or any(name.startswith('@univerjs-pro/' + product + '-') for name in seeds)
               for product in CONFIG['productFamilies']):
        raise ValueError('registry discovery omitted a product family')
    manifests, missing, required_by, excluded = {}, [], {}, []
    pending, visited = seeds, set()
    # Shared collaboration bundles declare other products too. Preserve those
    # edges as exclusions; this reference cache is intentionally not a runnable SDK.
    with ThreadPoolExecutor(max_workers=4) as pool:
        while pending:
            names = sorted(pending)
            pending = set()
            for name, manifest in zip(names, pool.map(metadata, names)):
                visited.add(name)
                if manifest is None:
                    missing.append(dict(name=name, version=VERSION, status='not-published'))
                    continue
                manifests[name] = manifest
                for field in ('dependencies', 'peerDependencies', 'optionalDependencies'):
                    for dependency, version in manifest.get(field, {}).items():
                        if not dependency.startswith('@univerjs-pro/'):
                            continue
                        edge = dict(name=name, field=field, version=version)
                        if family(dependency, CONFIG['excludedProductFamilies']):
                            excluded.append(dict(dependency=dependency, **edge,
                                                 reason='outside Sheets / Docs / PDF scope'))
                            continue
                        if version != VERSION:
                            raise ValueError(f'{name}: {dependency}@{version} differs from {VERSION}')
                        required_by.setdefault(dependency, []).append(edge)
                        if dependency not in visited:
                            pending.add(dependency)
            pending -= visited
    required_missing = [item for item in missing if item['name'] in required_by]
    if required_missing:
        raise ValueError('unpublished in-scope dependencies: ' + str(required_missing))
    return manifests, sorted(seeds), missing, required_by, excluded


def hashes(path):
    sha = hashlib.sha256()
    sri = hashlib.sha512()
    with path.open('rb') as src:
        for chunk in iter(lambda: src.read(1024 * 1024), b''):
            sha.update(chunk)
            sri.update(chunk)
    return sha.hexdigest(), 'sha512-' + base64.b64encode(sri.digest()).decode()


def fetch(manifest):
    name = manifest['name']
    url = manifest['dist']['tarball']
    assert urlsplit(url).scheme == 'https' and urlsplit(url).hostname == 'registry.npmjs.org'
    slug = name.split('/')[1]
    directory = ROOT / slug
    directory.mkdir(exist_ok=True)
    write_json(directory / 'registry.json', manifest)
    archive = directory / (slug + '.tgz')
    sri = manifest['dist']['integrity']
    if archive.exists():
        sha, actual = hashes(archive)
    else:
        actual = None
    if actual != sri:
        part = archive.with_suffix('.part')
        with urlopen(url, timeout=120) as src, part.open('wb') as dst:
            shutil.copyfileobj(src, dst, 1024 * 1024)
        sha, actual = hashes(part)
        if actual != sri:
            raise ValueError('SRI mismatch')
        part.replace(archive)
    # Keep the complete archive and regular files, including styles, assets,
    # types, ESM chunks and legal notices. No SDK execution or package install.
    count = 0
    with tarfile.open(archive, 'r:gz') as tar:
        for member in tar:
            path = PurePosixPath(member.name)
            if not member.isfile() or path.is_absolute() or not path.parts or path.parts[0] != 'package':
                continue
            if any(p in {'.', '..'} or not re.fullmatch(r'[\w.@+~() -]+', p) for p in path.parts):
                continue
            dest = directory.joinpath(*path.parts)
            if not dest.resolve().is_relative_to(directory.resolve()):
                raise ValueError('path outside package')
            dest.parent.mkdir(parents=True, exist_ok=True)
            with tar.extractfile(member) as src, dest.open('wb') as dst:
                shutil.copyfileobj(src, dst)
            count += 1
    identity = json.loads((directory / 'package/package.json').read_text('utf8'))
    if identity.get('name') != name or identity.get('version') != VERSION:
        raise ValueError('archive package identity mismatch: ' + name)
    return dict(name=name, version=VERSION, status='cached', directory=slug,
                archive=archive.relative_to(ROOT).as_posix(), bytes=archive.stat().st_size,
                sha256=sha, integrity=sri, url=url, extracted=count,
                license=manifest.get('license'))


def retrieve(manifest):
    for i in range(3):
        try:
            return fetch(manifest)
        except Exception as error:
            if i == 2:
                return dict(name=manifest['name'], status='error', reason=str(error))
            sleep(1 + i)


if __name__ == '__main__':
    ROOT.mkdir(parents=True, exist_ok=True)
    reference = (PROJECT / CONFIG['referenceDirectory']).resolve()
    actual_commit = subprocess.check_output(
        ['git', '-C', str(reference), 'rev-parse', CONFIG['tag'] + '^{commit}'], text=True).strip()
    if actual_commit != CONFIG['commit']:
        raise ValueError('reference tag does not match the pinned commit')
    manifests, seeds, missing, required_by, excluded = discover()
    print(f'{VERSION}: {len(manifests)} in-scope packages, {len(missing)} unpublished names', flush=True)
    with ThreadPoolExecutor(max_workers=4) as pool:
        result = list(pool.map(retrieve, [manifests[name] for name in sorted(manifests)]))
    for item in result:
        item['requiredBy'] = required_by.get(item['name'], [])
        item['scope'] = ('product' if family(item['name'], CONFIG['productFamilies']) else 'shared')
        if item['name'] in CONFIG['sharedRoots']:
            item['scopeReason'] = CONFIG['sharedRoots'][item['name']]
    report = dict(registry=ORG, version=VERSION, reference=CONFIG, seeds=seeds,
                  packages=result, notPublished=missing, excludedDependencies=excluded,
                  sdkExecuted=False, sdkInstalled=False,
                  analysisStatus='retrieved and integrity-checked; behavior not re-audited')
    write_json(ROOT / 'registry-inventory.json', report)
    print({k: sum(p['status'] == k for p in result) for k in ('cached', 'error')}, flush=True)
    if any(p['status'] == 'error' for p in result):
        raise SystemExit(1)
    write_json(ROOT / 'retained-packages.json', result)
