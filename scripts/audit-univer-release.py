"""Inventory every retained Univer release file and optionally collect static REA Evidence.

Nothing from the SDK is imported, installed in the product, or executed. File and
syntax coverage are reference evidence; they do not establish product acceptance.
"""

import argparse
import base64
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import tarfile


ROOT = Path(__file__).resolve().parents[1]
CONFIG = json.loads((ROOT / "scripts/univer-reference.json").read_text(encoding="utf-8"))


def save(path, value):
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    temporary.replace(path)


def role(relative):
    if relative.endswith(".d.ts"):
        return "facade-types" if "facade" in relative else "declaration"
    if "worker" in relative.lower() and relative.endswith(".js"):
        return "worker"
    if relative.startswith("lib/es/") and relative.endswith(".js"):
        return "esm-locale" if "/locale/" in relative else "esm"
    if relative.endswith(".css"):
        return "style"
    if relative.endswith(".js"):
        return "alternate-distribution"
    if relative.endswith(".map"):
        return "source-map"
    if "license" in relative.lower() or "notice" in relative.lower():
        return "license"
    return "resource-or-metadata"


def inventory(cache, packages):
    result = []
    for package in packages:
        archive = cache / package["archive"]
        data = archive.read_bytes()
        sha256 = hashlib.sha256(data).hexdigest()
        integrity = "sha512-" + base64.b64encode(hashlib.sha512(data).digest()).decode("ascii")
        if sha256 != package["sha256"] or integrity != package["integrity"]:
            raise ValueError(f"Archive digest mismatch: {archive}")
        directory = cache / package["directory"] / "package"
        manifest = json.loads((directory / "package.json").read_text(encoding="utf-8"))
        if manifest["name"] != package["name"] or manifest["version"] != CONFIG["version"]:
            raise ValueError(f"Unexpected package identity: {directory}")
        members = {}
        with tarfile.open(archive, mode="r:gz") as bundle:
            for member in bundle:
                if not member.isfile():
                    continue
                relative = member.name.removeprefix("package/")
                if relative in members or not member.name.startswith("package/"):
                    raise ValueError(f"Duplicate or unexpected archive member: {member.name}")
                source = bundle.extractfile(member)
                members[relative] = hashlib.file_digest(source, "sha256").hexdigest()
        files = []
        counts = {}
        for file in sorted(directory.rglob("*")):
            if not file.is_file():
                continue
            relative = file.relative_to(directory).as_posix()
            with file.open("rb") as source:
                digest = hashlib.file_digest(source, "sha256").hexdigest()
            if members.pop(relative, None) != digest:
                raise ValueError(f"Extracted file differs from archive: {file}")
            kind = role(relative)
            counts[kind] = counts.get(kind, 0) + 1
            files.append({"path": relative, "bytes": file.stat().st_size, "sha256": digest, "role": kind})
        if members:
            raise ValueError(f"Missing extracted files in {package['name']}: {list(members)}")
        esm_digest = hashlib.sha256(json.dumps(
            [(file["path"], file["sha256"]) for file in files if file["path"].startswith("lib/es/")],
            separators=(",", ":"),
        ).encode("utf-8")).hexdigest()
        result.append({"name": package["name"], "version": manifest["version"], "scope": package["scope"],
                       "directory": package["directory"], "archiveSha256": sha256, "integrity": integrity,
                       "esmManifestSha256": esm_digest, "roles": counts, "files": files})
    report = {"version": CONFIG["version"], "commit": CONFIG["commit"], "staticOnly": True,
              "sdkExecuted": False, "packageCount": len(result),
              "fileCount": sum(len(package["files"]) for package in result), "packages": result,
              "limits": ["File identity and coverage do not establish behavioral equivalence or acceptance.",
                         "REA semantic coverage, when requested, is recorded separately per package."]}
    save(cache / "all-package-files.json", report)
    print(f"Inventoried {len(result)} packages / {report['fileCount']} files; archive and extracted hashes match.", flush=True)
    return result


def analyze(cache, packages):
    pnpm = shutil.which("pnpm.cmd") or shutil.which("pnpm")
    if not pnpm:
        raise RuntimeError("pnpm is required to invoke the static REA CLI")
    ledger_path = cache / "rea-packages.json"
    previous = json.loads(ledger_path.read_text(encoding="utf-8")) if ledger_path.exists() else {}
    recorded = {entry["name"]: entry for entry in previous.get("packages", [])}
    ledger = {"version": CONFIG["version"], "commit": CONFIG["commit"], "staticOnly": True,
              "sdkExecuted": False, "tool": "rea-agents@6.4.0", "packages": []}
    priority = {name: index for index, name in enumerate(("pdfs-ui", "pdfs", "pdfs-editor", "pdfs-print", "pdfs-exchange-client"))}
    for package in sorted(packages, key=lambda item: (priority.get(item["directory"], 10), item["directory"])):
        slug = package["directory"]
        evidence_path = cache / f"rea-{slug}.json"
        old = recorded.get(package["name"], {})
        unchanged = old.get("esmManifestSha256") == package["esmManifestSha256"] and evidence_path.exists()
        # The first PDF evidence was acquired in the same investigation before
        # this batch driver; retain it after recording the current file manifest.
        initial_pdf = slug == "pdfs-ui" and evidence_path.exists() and not old
        if not unchanged and not initial_pdf:
            target = cache / slug / "package/lib/es"
            temporary = evidence_path.with_suffix(".json.pending")
            command = [pnpm, "--silent", "dlx", "rea-agents@6.4.0", "analyze-javascript-application", str(target),
                       "--max-heap-mb", "768", "--analysis-timeout-ms", "45000", "--format", "json"]
            print(f"REA static analysis: {package['name']}", flush=True)
            with temporary.open("wb") as output, (cache / f"rea-{slug}.log").open("wb") as errors:
                process = subprocess.run(command, cwd=ROOT, stdout=output, stderr=errors, check=False)
            if not temporary.stat().st_size:
                raise RuntimeError(f"REA returned no evidence for {slug}, exit {process.returncode}")
            temporary.replace(evidence_path)
        evidence = json.loads(evidence_path.read_text(encoding="utf-8"))
        normalized = evidence.get("normalized_result", {})
        entry = {"name": package["name"], "esmManifestSha256": package["esmManifestSha256"],
                 "archiveSha256": package["archiveSha256"], "evidence": evidence_path.name,
                 "evidenceId": evidence.get("evidence_id"), "subject": evidence.get("subject"),
                 "summary": normalized.get("summary"), "statistics": normalized.get("statistics"),
                 "limitations": evidence.get("limitations", []), "error": evidence.get("code")}
        ledger["packages"].append(entry)
        save(ledger_path, ledger)
        print(f"Recorded {len(ledger['packages'])}/{len(packages)}: {slug} {entry['evidenceId'] or entry['error']}", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rea", action="store_true", help="Collect or reuse static REA Evidence for every ESM tree")
    args = parser.parse_args()
    cache = ROOT / CONFIG["cacheDirectory"]
    retained = json.loads((cache / "retained-packages.json").read_text(encoding="utf-8"))
    packages = inventory(cache, retained)
    if args.rea:
        analyze(cache, packages)


if __name__ == "__main__":
    main()
