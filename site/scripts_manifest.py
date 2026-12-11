#!/usr/bin/env python3
"""The script library's manifest (scripts.json on the website) and its version check.

  python3 site/scripts_manifest.py                  prints the manifest (site/build.py writes it to _site/scripts.json)
  python3 site/scripts_manifest.py --check BASE     each script changed since the commit BASE has a higher @altrun.version (Tests workflow)

scripts.json tells ALTRun which version of each library script is the latest, and which file contents were published before
(their SHA-256, from the git history), so it can tell a copy nobody changed (safe to replace) from one the user edited (left alone):
  {"format": 1, "scripts": [{"file": "Translate.ahk", "title": "Translate", "keyword": "fy", "version": "2026.12.09",
    "min_altrun": "", "network": "api.mymemory.translated.net, ...", "sha256": "...", "size": 1234,
    "url": "https://raw.githubusercontent.com/<repo>/<commit>/docs/scripts/Translate.ahk",
    "mirror": "https://cnb.cool/<cnb repo>/-/git/raw/main/docs/scripts/Translate.ahk",
    "known": ["<sha256 of an earlier published version>", ...]}]}
"url" names the commit the site was built from, so the file matches "sha256"; the CNB mirror (.github/workflows/cnb.yml) is a day behind at most, so a
download from it is only kept when its SHA-256 matches. "known" needs the whole history: the Pages workflow checks out with fetch-depth 0.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.parse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FOLDER = "docs/scripts"
EXTENSIONS = (".ahk", ".ps1", ".bat", ".cmd")
REPO = os.environ.get("GITHUB_REPOSITORY", "zhugecaomao/ALTRun")
CNB_REPO = os.environ.get("CNB_REPO", "altrun.ahk/ALTRun")                 # must match ScriptUpdates.Sources, which ALTRun checks
HEADER = re.compile(r"^\s*(?:;|#|//|::|rem\b)\s*@altrun\.(\w+)\s+(.*?)\s*$", re.I)
VERSION = re.compile(r"^\d{4}\.\d{2}\.\d{2}(?:\.\d+)?$")


def git(*args, binary=False):
    result = subprocess.run(["git", *args], cwd=ROOT, capture_output=True, check=True)
    return result.stdout if binary else result.stdout.decode("utf-8")


def meta_of(data):
    """@altrun.xxx in the first 30 lines (keys in lower case), as ScriptProvider.ReadScript reads them"""
    meta = {}
    text = data.decode("utf-8-sig", errors="replace")
    for number, line in enumerate(text.splitlines()):
        if number >= 30:
            break
        match = HEADER.match(line)
        if match:
            meta[match.group(1).lower()] = match.group(2)
    return meta


def version_key(version):
    """"2026.12.09.1" -> (2026, 12, 9, 1); None when it isn't a version"""
    return tuple(int(part) for part in version.split(".")) + (0,) * (4 - version.count(".") - 1) if VERSION.match(version or "") else None


def script_names():
    return sorted((name for name in os.listdir(os.path.join(ROOT, FOLDER)) if name.lower().endswith(EXTENSIONS)), key=str.lower)


def published_hashes(name):
    """SHA-256 of every content the file had in the history, following renames (an old copy keeps its old name)"""
    hashes = set()
    log = git("log", "--follow", "--format=%H", "--name-only", "--", f"{FOLDER}/{name}")
    commit = None
    for line in log.splitlines():
        line = line.strip()
        if re.fullmatch(r"[0-9a-f]{40}", line):
            commit = line
        elif line and commit:
            try:
                hashes.add(hashlib.sha256(git("show", f"{commit}:{line}", binary=True)).hexdigest())
            except subprocess.CalledProcessError:                                # deleted in that commit
                pass
    return hashes


def manifest():
    commit = os.environ.get("GITHUB_SHA") or git("rev-parse", "HEAD").strip()
    scripts = []
    for name in script_names():
        data = open(os.path.join(ROOT, FOLDER, name), "rb").read()
        meta = meta_of(data)
        digest = hashlib.sha256(data).hexdigest()
        path = urllib.parse.quote(f"{FOLDER}/{name}")
        scripts.append({
            "file": name, "title": meta.get("title", name), "keyword": meta.get("keyword", ""),
            "version": meta.get("version", ""), "min_altrun": meta.get("min_altrun", ""), "network": meta.get("network", ""),
            "sha256": digest, "size": len(data),
            "url": f"https://raw.githubusercontent.com/{REPO}/{commit}/{path}",
            "mirror": f"https://cnb.cool/{CNB_REPO}/-/git/raw/main/{path}",
            "known": sorted(published_hashes(name) - {digest}),
        })
    return {"format": 1, "scripts": scripts}


def check(base):
    """Problems of the scripts changed since base: a changed script needs a higher @altrun.version than base had"""
    problems = []
    changed = git("diff", "--name-only", "--diff-filter=AMR", base, "HEAD", "--", FOLDER).splitlines()
    for path in changed:
        name = path[len(FOLDER) + 1:]
        if "/" in name or not name.lower().endswith(EXTENSIONS):
            continue
        new = meta_of(open(os.path.join(ROOT, path), "rb").read()).get("version", "")
        if not version_key(new):
            problems.append(f"{name}: @altrun.version {new or '(none)'} isn't a version like 2026.12.09")
            continue
        try:
            old = meta_of(git("show", f"{base}:{path}", binary=True)).get("version", "")
        except subprocess.CalledProcessError:                                    # a new script
            continue
        if version_key(old) and version_key(new) <= version_key(old):
            problems.append(f"{name}: changed, but @altrun.version is still {new} (was {old}): raise it, e.g. to today's date")
    return problems


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--check":
        found = check(sys.argv[2])
        for problem in found:
            print(f"::error::{problem}")
        print(f"Script versions: {len(found)} problem(s)")
        sys.exit(1 if found else 0)
    print(json.dumps(manifest(), ensure_ascii=False, indent=1))
