"""Cache exact public Pro releases as inert reference data; never run SDK code."""
import base64
import hashlib
import json
import re
import shutil
import tarfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path, PurePosixPath
from urllib.error import HTTPError
from urllib.parse import urlsplit
from urllib.request import urlopen
from time import sleep

VERSION = '1.5.2'
ROOT = Path(__file__).resolve().parents[1] / '.codex-artifacts' / ('univer-' + VERSION)
REG = 'https://registry.npmjs.org/'
ORG = REG + '-/org/univerjs-pro/package'


def json_url(url):
    with urlopen(url, timeout=60) as response:
        return json.load(response)


def hashes(path):
    sha = hashlib.sha256()
    sri = hashlib.sha512()
    with path.open('rb') as src:
        for chunk in iter(lambda: src.read(1024 * 1024), b''):
            sha.update(chunk)
            sri.update(chunk)
    return sha.hexdigest(), 'sha512-' + base64.b64encode(sri.digest()).decode()


def fetch(name):
    endpoint = REG + name.replace('/', '%2f') + '/' + VERSION
    try:
        manifest = json_url(endpoint)
    except HTTPError as error:
        if error.code == 404:
            return dict(name=name, status='not-published', endpoint=endpoint)
        raise
    assert manifest['name'] == name and manifest['version'] == VERSION
    url = manifest['dist']['tarball']
    assert urlsplit(url).scheme == 'https' and urlsplit(url).hostname == 'registry.npmjs.org'
    slug = name.split('/')[1]
    directory = ROOT / slug
    directory.mkdir(exist_ok=True)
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
    # Keep full signed-by-digest archive (including native assets); extract only
    # regular files useful for static source/API inspection. No tar.extractall.
    count = 0
    with tarfile.open(archive, 'r:gz') as tar:
        for member in tar:
            path = PurePosixPath(member.name)
            if not member.isfile() or path.is_absolute() or not path.parts or path.parts[0] != 'package':
                continue
            if any(p in {'.', '..'} or not re.fullmatch(r'[\w.@+~() -]+', p) for p in path.parts):
                continue
            if not (str(path).startswith(('package/lib/es/', 'package/lib/types/')) or
                    str(path) in {'package/package.json', 'package/LICENSE', 'package/README.md'}):
                continue
            dest = directory.joinpath(*path.parts)
            if not dest.resolve().is_relative_to(directory.resolve()):
                raise ValueError('path outside package')
            dest.parent.mkdir(parents=True, exist_ok=True)
            with tar.extractfile(member) as src, dest.open('wb') as dst:
                shutil.copyfileobj(src, dst)
            count += 1
    return dict(name=name, version=VERSION, status='cached', archive=archive.relative_to(ROOT).as_posix(),
                bytes=archive.stat().st_size, sha256=sha, integrity=sri, url=url, extracted=count)


def retrieve(name):
    for i in range(3):
        try:
            return fetch(name)
        except Exception as error:
            if i == 2:
                return dict(name=name, status='error', reason=str(error))
            sleep(1 + i)


if __name__ == '__main__':
    ROOT.mkdir(parents=True, exist_ok=True)
    names = sorted(n for n in json_url(ORG) if re.fullmatch(r'@univerjs-pro/[a-z0-9-]+', n))
    with ThreadPoolExecutor(max_workers=5) as pool:
        result = list(pool.map(retrieve, names))
    target = ROOT / 'registry-inventory.json'
    part = target.with_suffix('.tmp')
    part.write_text(json.dumps(dict(registry=ORG, version=VERSION, packages=result), indent=2) + '\n', 'utf8')
    part.replace(target)
    print({k: sum(p['status'] == k for p in result) for k in ('cached', 'not-published', 'error')})
    if any(p['status'] == 'error' for p in result):
        raise SystemExit(1)
