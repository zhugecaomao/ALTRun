#!/usr/bin/env python3
"""Builds the ALTRun website (GitHub Pages): the site/index.html template + data from the repository -> _site/

Filled in automatically:
  - the latest version, release date, download link and zip size, total downloads (GitHub API; the version in App.ahk if it can't be read)
  - the theme screenshots (docs/images/screenshots/theme-*.png; order and names from ThemeManager.ahk / I18n.ahk / Resources/Lang/zh-CN.json)
  - the latest version's changes (the section of CHANGELOG.md for the version being downloaded; the Chinese page shows its Chinese
    text, the English page its English summary, with the English details in a section that can be expanded)
  - the width and height of the front page animation demo.png (APNG)
  - the script library (docs/scripts: the @altrun.xxx lines at the top of each script, see docs/scripts/README.md), and scripts.json:
    each script's latest version and the contents published before, for ALTRun's update check (site/scripts_manifest.py)
  - the theme builder page theme.html: the keys and defaults of ThemeManager.Defaults(), the density factors, the built-in themes
    (Resources/Themes) and their names, so the page always offers the keys this version of ALTRun reads

Python standard library only. Local preview:
  python3 site/build.py && python3 -m http.server -d _site
Environment variables: GITHUB_REPOSITORY (default zhugecaomao/ALTRun), GITHUB_TOKEN (optional, avoids the API rate limit), SITE_OUT (default _site),
                       SITE_URL (the site's address; link previews need the full URL; default https://zhugecaomao.github.io/ALTRun/)
"""
import html
import json
import os
import re
import shutil
import struct
import urllib.parse
import urllib.request

import scripts_manifest                                                        # site/scripts_manifest.py (python3 site/build.py puts site/ on the path)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SITE = os.path.join(ROOT, "site")
SHOTS = os.path.join(ROOT, "docs", "images", "screenshots")
OUT = os.path.join(ROOT, os.environ.get("SITE_OUT", "_site"))
REPO = os.environ.get("GITHUB_REPOSITORY", "zhugecaomao/ALTRun")
SITE_URL = os.environ.get("SITE_URL", "https://zhugecaomao.github.io/ALTRun/").rstrip("/") + "/"
GITEE_REPO = os.environ.get("GITEE_REPO", "zhugecaomao/ALTRun")            # the mirror (.github/workflows/gitee.yml), a day behind at most
CNB_REPO = os.environ.get("CNB_REPO", "altrun.ahk/ALTRun")                 # the release mirror (packaging/Update-CnbRelease.ps1), faster in mainland China


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


def api(path):
    request = urllib.request.Request("https://api.github.com/repos/" + REPO + path,
                                     headers={"Accept": "application/vnd.github+json", "User-Agent": "altrun-site"})
    token = os.environ.get("GITHUB_TOKEN")
    if token:
        request.add_header("Authorization", "Bearer " + token)
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.load(response)


def release_info():
    """最新版本; 取不到 (本地没有网络等) 时用源码里的版本号, 链接指向 Releases 页"""
    version = re.search(r'static Version := "([^"]+)"', read("Src", "Core", "App.ahk")).group(1)
    info = {"version": version, "date": "", "url": f"https://github.com/{REPO}/releases/latest",
            "size": "", "downloads": "", "cnb": f"https://cnb.cool/{CNB_REPO}/-/releases"}
    try:
        latest = api("/releases/latest")
        info["version"] = latest["tag_name"]
        info["date"] = latest["published_at"][:10]
        zips = [a for a in latest["assets"] if a["name"].lower().endswith(".zip")]
        if zips:
            info["url"] = zips[0]["browser_download_url"]
            info["size"] = f"{zips[0]['size'] / 1024:.0f} KB"
            info["cnb"] = f"https://cnb.cool/{CNB_REPO}/-/releases/download/{latest['tag_name']}/{zips[0]['name']}"   # the same file
        total, page = 0, 1
        while True:
            releases = api(f"/releases?per_page=100&page={page}")
            total += sum(a["download_count"] for r in releases if not r["prerelease"] for a in r["assets"])   # not the test builds (test-latest)
            if len(releases) < 100:
                break
            page += 1
        info["downloads"] = f"{total:,}"
    except Exception as e:                                   # noqa: BLE001 - the site is built anyway, just missing a few numbers
        print("GitHub API unavailable, using fallback values:", e)
    return info


def inline(text):
    """CHANGELOG 里的行内格式: `代码`、**粗体**、[链接](url)"""
    text = html.escape(text, quote=False)
    text = re.sub(r"`([^`]+)`", r"<code>\1</code>", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    return re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", r'<a href="\2">\1</a>', text)


CJK = re.compile(r"[\u3400-\u9fff]")
ZH_HEADING = "### 中文说明"                                    # a release's Chinese text follows this heading (#### subheadings)


def changes_html(lines):
    """CHANGELOG 的几行 -> HTML (段落、### 小标题、- 列表, 缩进两格的 "  - " 是上一项下面的子列表)"""
    out, in_list, in_sub = [], False, False
    for line in lines:
        if line.startswith("  - ") and in_list:
            if not in_sub:
                out[-1] = out[-1].removesuffix("</li>") + "<ul>"            # the sublist goes into the previous <li>
                in_sub = True
            out.append(f"<li>{inline(line[4:])}</li>")
            continue
        if in_sub:
            out.append("</ul></li>")
            in_sub = False
        if line.startswith("- "):
            if not in_list:
                out.append("<ul>")
                in_list = True
            out.append(f"<li>{inline(line[2:])}</li>")
            continue
        if in_list:
            out.append("</ul>")
            in_list = False
        if line.startswith("### "):
            out.append(f"<h4>{inline(line[4:])}</h4>")
        elif line and line != "---":                                    # "---" separates the English and Chinese text
            out.append(f"<p>{inline(line)}</p>")
    if in_sub:
        out.append("</ul></li>")
    if in_list:
        out.append("</ul>")
    return "\n".join(out)


def latest_changes(version):
    """The section of CHANGELOG.md for the version being downloaded (without one, the first three-part release, never a test build
    YYYY.MM.DD.N) -> (version, HTML). A release written in English with the Chinese text under "### 中文说明": the Chinese page
    shows the Chinese text, the English page shows the summary (the text before the first heading after "### Summary") with the
    English sections in a <details> that can be expanded. An older section without "### 中文说明": the Chinese page shows all of it,
    the English page the paragraphs without Chinese, and the rest in the <details>"""
    changelog = read("CHANGELOG.md")
    match = re.search(r"^## \[(" + re.escape(version) + r")\]\s*\n(.*?)(?=^## \[|\Z)", changelog, re.M | re.S) \
        or re.search(r"^## \[(\d{4}\.\d{2}\.\d{2})\]\s*\n(.*?)(?=^## \[|\Z)", changelog, re.M | re.S)
    if not match:
        return "", ""
    lines = [line.rstrip() for line in match.group(2).splitlines()]
    if ZH_HEADING in lines:
        # Split by section, not by script: the English summary quotes Chinese names (微信), which made it look Chinese
        cut = lines.index(ZH_HEADING)
        english = [line for line in lines[:cut] if line != "### Summary"]
        chinese = [re.sub(r"^#### ", "### ", line) for line in lines[cut + 1:]]
        first = next((i for i, line in enumerate(english) if line.startswith("### ")), len(english))
        en = changes_html(english[:first])
        if first < len(english):
            en += "\n<details><summary>Details</summary>\n" + changes_html(english[first:]) + "\n</details>"
        return match.group(1), f'<div lang="zh">\n{changes_html(chinese)}\n</div>\n<div lang="en">\n{en}\n</div>'
    english = [line for line in lines if line and not line.startswith(("- ", "### ", "  ")) and not CJK.search(line)]
    details = [line for line in lines if line not in english]
    en = changes_html(english) or "<p>Release notes (in Chinese):</p>"
    en += ('\n<details><summary>Details (in English and Chinese)</summary>\n<div lang="zh-CN">\n'   # lang="zh-CN": not hidden by the [lang="zh"] rules
           + changes_html(details) + "\n</div>\n</details>")
    return match.group(1), f'<div lang="zh">\n{changes_html(lines)}\n</div>\n<div lang="en">\n{en}\n</div>'


def png_size(path):
    """PNG 的宽和高 (IHDR), 写进 <img> 让图片载入前就按正确的比例占位"""
    with open(path, "rb") as f:
        return struct.unpack(">II", f.read(24)[16:24])


def theme_names():
    """Built-in themes in the list's order (Light first; files not in BuiltinOrder after it) and their names: {key: (English, Chinese)}"""
    english = {m.group(1).lower(): m.group(2)
               for m in re.finditer(r's\["Theme\.(\w+)"\]\s*:=\s*"([^"]*)"', read("Src", "Core", "I18n.ahk"))}
    chinese = {key[6:].lower(): text for key, text in json.loads(read("Resources", "Lang", "zh-CN.json")).items()
               if key.startswith("Theme.")}
    names = {key: (en, chinese.get(key, en)) for key, en in english.items()}
    order = re.findall(r'"(\w+)"', re.search(r"BuiltinOrder\s*:=\s*\[(.*?)\]", read("Src", "UI", "ThemeManager.ahk"), re.S).group(1))
    return names, ["Light"] + order


def theme_gallery():
    """theme-*.png (Light 用 search.png), 按主题列表里的顺序, 显示中英文名称"""
    names, order = theme_names()
    files = {"light": "search.png"}
    for name in os.listdir(SHOTS):
        # theme-compact.png shows Dark in Compact density, not a separate theme, so it is not counted or shown
        if name.startswith("theme-") and name.endswith(".png") and name != "theme-compact.png":
            files[name[6:-4]] = name
    keys = [k.lower() for k in order]
    keys += sorted(k for k in files if k not in keys)                    # screenshots that exist but aren't in the list are shown too
    cards = []
    for key in keys:
        if key not in files:
            continue
        en, zh = names.get(key, (key, key))
        width, height = png_size(os.path.join(SHOTS, files[key]))
        cards.append(
            f'<figure class="theme"><img src="images/{files[key]}" alt="{html.escape(en)}" loading="lazy" width="{width}" height="{height}">'
            f'<figcaption><span lang="zh">{html.escape(zh)}</span><span lang="en">{html.escape(en)}</span></figcaption></figure>')
    return len(cards), "\n".join(cards)


def theme_builder_data():
    """What the theme builder page needs, read from the source ALTRun uses (JSON for a <script type="application/json">):
    keys = ThemeManager.Defaults() in order (the Light theme, the complete set), density = DensityScale, themes = the built-in theme files"""
    source = read("Src", "UI", "ThemeManager.ahk")
    body = re.search(r"static Defaults\(\) \{(.*?)\n    \}", source, re.S).group(1)
    defaults = {}
    for key, text, number in re.findall(r'"(\w+)"\s*,\s*(?:"([^"]*)"|(-?\d+(?:\.\d+)?))', body):
        defaults[key] = text if number == "" else (float(number) if "." in number else int(number))
    density = {}
    for name, factors in re.findall(r'"(\w+)"\s*,\s*Map\(([^)]*)\)', re.search(r"static DensityScale := Map\((.*?)\)\)", source, re.S).group(0)):
        density[name] = {key: float(value) for key, value in re.findall(r'"(\w+)"\s*,\s*([\d.]+)', factors)}
    names, order = theme_names()
    folder = os.path.join(ROOT, "Resources", "Themes")
    files = {os.path.splitext(name)[0]: name for name in os.listdir(folder) if name.lower().endswith(".json")}
    order = [name for name in order if name == "Light" or name in files] + sorted((n for n in files if n not in order), key=str.lower)
    themes = {name: json.loads(read("Resources", "Themes", files[name])) for name in order if name in files}
    data = {"defaults": defaults, "density": density, "order": order, "themes": themes,
            "names": {name: list(names.get(name.lower(), (name, name))) for name in order},
            "width": int(re.search(r'^\s*"Width"\s*,\s*(\d+),', read("Src", "Core", "AppSettings.ahk"), re.M).group(1))}   # default Appearance.Width
    return json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")


HEADER = re.compile(r"^\s*(?:;|#|//|::|rem\b)\s*@altrun\.(\w+)\s+(.*?)\s*$", re.I)


def script_meta(path):
    """@altrun.xxx in the first 30 lines, read as ScriptProvider.ReadScript reads them (keys in lower case)"""
    meta = {}
    with open(path, encoding="utf-8-sig") as f:
        for number, line in enumerate(f):
            if number >= 30:
                break
            match = HEADER.match(line)
            if match:
                meta[match.group(1).lower()] = match.group(2)
    return meta


def script_library():
    """docs/scripts/*.ahk, *.ps1, *.bat, *.cmd -> (count, cards): title, keyword, description, what it needs and connects to, author, download links"""
    folder = os.path.join(ROOT, "docs", "scripts")
    cards = []
    for name in sorted(os.listdir(folder), key=str.lower):
        if not name.lower().endswith((".ahk", ".ps1", ".bat", ".cmd")):
            continue
        meta = script_meta(os.path.join(folder, name))
        esc = lambda key, default="": html.escape(meta.get(key, default))   # noqa: E731
        path = "docs/scripts/" + urllib.parse.quote(name)
        kind = {".ahk": "AutoHotkey v2", ".ps1": "PowerShell"}.get(os.path.splitext(name)[1].lower(), "Batch (cmd)")
        keyword = f' <code>{esc("keyword")}</code>' if meta.get("keyword") else ""
        hosts = meta.get("network", "none").strip()
        network = (('<li><span lang="zh">不联网</span><span lang="en">No network</span></li>') if hosts.lower() == "none" else
                   f'<li><span lang="zh">联网: {html.escape(hosts)}</span><span lang="en">Connects to: {html.escape(hosts)}</span></li>')
        requires = (f'<li><span lang="zh">需要: {esc("requires_zh")}</span><span lang="en">Needs: {esc("requires")}</span></li>'
                    if meta.get("requires") else "")
        version = (f'<li><span lang="zh">版本 {esc("version")}</span><span lang="en">Version {esc("version")}</span></li>'
                   if meta.get("version") else "")
        author = meta.get("author", "").strip()                                 # contributed scripts: a GitHub user name (checked by the tests)
        author = (f'<li><span lang="zh">作者: </span><span lang="en">By </span><a href="https://github.com/{html.escape(author)}">@{html.escape(author)}</a></li>'
                  if re.fullmatch(r"[A-Za-z0-9](?:[A-Za-z0-9-]{0,38})", author) else "")
        cards.append(
            f'<article>\n<h3>{esc("title", name)}{keyword}</h3>\n'
            f'<p><span lang="zh">{esc("description_zh")}</span><span lang="en">{esc("description")}</span></p>\n'
            f'<ul class="facts">{requires}{network}<li>{kind}</li>{version}{author}</ul>\n'
            f'<p class="get"><a href="https://raw.githubusercontent.com/{REPO}/main/{path}"><span lang="zh">下载</span><span lang="en">Download</span></a>'
            f' · <a href="https://github.com/{REPO}/blob/main/{path}"><span lang="zh">源码</span><span lang="en">Source</span></a>'
            f' · <a href="https://gitee.com/{GITEE_REPO}/blob/main/{path}"><span lang="zh">Gitee 镜像</span><span lang="en">Gitee mirror</span></a></p>\n'
            f'</article>')
    return len(cards), "\n".join(cards)


def main():
    info = release_info()
    changes_version, changes = latest_changes(info["version"])
    theme_count, themes = theme_gallery()
    script_count, scripts = script_library()
    demo_w, demo_h = png_size(os.path.join(SHOTS, "demo.png"))
    values = {
        "DEMO_W": str(demo_w),
        "DEMO_H": str(demo_h),
        "VERSION": info["version"],
        "DATE": info["date"],
        "DOWNLOAD_URL": info["url"],
        "CNB_URL": info["cnb"],
        "SIZE": info["size"] or "< 1 MB",
        "DOWNLOADS": info["downloads"] or "—",
        "THEME_COUNT": str(theme_count),
        "THEMES": themes,
        "SCRIPTS": scripts,
        "CHANGES_VERSION": changes_version,
        "CHANGES": changes,
        "REPO": REPO,
        "SITE_URL": SITE_URL,
        "THEME_DATA": theme_builder_data(),
    }
    shutil.rmtree(OUT, ignore_errors=True)
    os.makedirs(os.path.join(OUT, "images"))
    for name in ("index.html", "theme.html"):
        page = re.sub(r"\{\{(\w+)\}\}", lambda m: values[m.group(1)], read("site", name))
        with open(os.path.join(OUT, name), "w", encoding="utf-8") as f:
            f.write(page)
    for name in ("style.css", "script.js", "theme.js"):
        shutil.copy(os.path.join(SITE, name), OUT)
    for name in os.listdir(SHOTS):
        if name.endswith((".png", ".gif")):
            shutil.copy(os.path.join(SHOTS, name), os.path.join(OUT, "images", name))
    shutil.copy(os.path.join(ROOT, "docs", "images", "logo.png"), os.path.join(OUT, "images", "logo.png"))
    with open(os.path.join(OUT, "scripts.json"), "w", encoding="utf-8") as f:     # the script library's versions, for ALTRun's update check
        json.dump(scripts_manifest.manifest(), f, ensure_ascii=False, separators=(",", ":"))
    shutil.copy(os.path.join(ROOT, "Resources", "ALTRun.ico"), os.path.join(OUT, "favicon.ico"))
    print(f"Built {OUT}: {info['version']} ({info['size'] or 'size unknown'}), {theme_count} themes, {script_count} scripts, changes {changes_version}")


if __name__ == "__main__":
    main()
