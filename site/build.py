#!/usr/bin/env python3
"""Builds the ALTRun website (GitHub Pages): the site/index.html template + data from the repository -> _site/

Filled in automatically:
  - the latest version, release date, download link and zip size, total downloads: the releases plus the test builds (GitHub API; the version
    in App.ahk if it can't be read)
  - the README's Release and Downloads badges, badges/release.svg and badges/downloads.svg, and downloads.json with the numbers behind them;
    when the GitHub API can't be read, the numbers of the site online now (its downloads.json). The README's fixed badges (AutoHotkey,
    Windows, license) are in docs/images/badges, drawn once by: python3 site/build.py --badges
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
import datetime
import html
import json
import os
import re
import shutil
import struct
import sys
import urllib.parse
import urllib.request

import scripts_manifest                                                        # site/scripts_manifest.py (python3 site/build.py puts site/ on the path)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SITE = os.path.join(ROOT, "site")
SHOTS = os.path.join(ROOT, "docs", "images", "screenshots")
OUT = os.path.join(ROOT, os.environ.get("SITE_OUT", "_site"))
REPO = os.environ.get("GITHUB_REPOSITORY", "zhugecaomao/ALTRun")
SITE_URL = os.environ.get("SITE_URL", "https://zhugecaomao.github.io/ALTRun/").rstrip("/") + "/"
CNB_REPO = os.environ.get("CNB_REPO", "altrun.ahk/ALTRun")                 # the mirror, faster in mainland China: releases (packaging/Update-CnbRelease.ps1) and code (.github/workflows/cnb.yml, a day behind at most)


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


# The test build's pre-release (test-latest) loses a zip's downloads when packaging/Update-TestRelease.ps1 replaces it; before that the
# script adds them to a line in the release notes, an HTML comment GitHub doesn't show: <!-- altrun-test-downloads: N counted: id=n,... -->
# N = the downloads of the zips replaced so far; counted = the zips (asset id) whose downloads N already has, and how many it has of each
TEST_DOWNLOADS = re.compile(r"<!--\s*altrun-test-downloads:\s*(\d+)(?:\s+counted:\s*([\d=,]*))?\s*-->")


def release_downloads(release):
    """A release's downloads: its zips', plus for test-latest the replaced zips' kept in its notes. A zip counted there that is still
    there (the script stopped before replacing it) adds only what came since"""
    total, counted = 0, {}
    mark = TEST_DOWNLOADS.search(release.get("body") or "")
    if mark:
        total = int(mark.group(1))
        counted = {int(asset): int(count) for asset, count in re.findall(r"(\d+)=(\d+)", mark.group(2) or "")}
    return total + sum(max(a["download_count"] - counted.get(a["id"], 0), 0) for a in release["assets"])


def release_info():
    """最新版本; 取不到 (本地没有网络等) 时用源码里的版本号, 链接指向 Releases 页. stable / test: 正式版和测试版的下载次数, 取不到时 None"""
    version = re.search(r'static Version := "([^"]+)"', read("Src", "Core", "App.ahk")).group(1)
    info = {"version": version, "date": "", "url": f"https://github.com/{REPO}/releases/latest",
            "size": "", "cnb": f"https://cnb.cool/{CNB_REPO}/-/releases", "latest": False, "stable": None, "test": None}
    try:
        latest = api("/releases/latest")
        info["version"] = latest["tag_name"]
        info["date"] = latest["published_at"][:10]
        info["latest"] = True                                # the version is the latest release's, not the source's (maybe a test build's)
        zips = [a for a in latest["assets"] if a["name"].lower().endswith(".zip")]
        if zips:
            info["url"] = zips[0]["browser_download_url"]
            info["size"] = f"{zips[0]['size'] / 1024:.0f} KB"
            info["cnb"] = f"https://cnb.cool/{CNB_REPO}/-/releases/download/{latest['tag_name']}/{zips[0]['name']}"   # the same file
        stable, test, page = 0, 0, 1
        while True:
            releases = api(f"/releases?per_page=100&page={page}")
            for r in releases:
                if r["prerelease"]:
                    test += release_downloads(r)             # the test builds (test-latest)
                else:
                    stable += release_downloads(r)
            if len(releases) < 100:
                break
            page += 1
        info["stable"], info["test"] = stable, test
    except Exception as e:                                   # noqa: BLE001 - the site is built anyway, just missing a few numbers
        print("GitHub API unavailable, using fallback values:", e)
    return info


def published_downloads():
    """downloads.json of the site online now (the last build's numbers), or None"""
    try:
        request = urllib.request.Request(SITE_URL + "downloads.json", headers={"User-Agent": "altrun-site"})
        with urllib.request.urlopen(request, timeout=30) as response:
            data = json.load(response)
        if all(isinstance(data.get(key), int) for key in ("total", "stable", "test")) and isinstance(data.get("version"), str):
            return data
        print("downloads.json online has no numbers:", data)
    except Exception as e:                                   # noqa: BLE001
        print("downloads.json online unavailable:", e)
    return None


def downloads_data(info):
    """The numbers for the site, the badges and downloads.json: this build's from the GitHub API, else the last build's (online), else None"""
    if info["stable"] is not None and info["latest"]:
        return {"total": info["stable"] + info["test"], "stable": info["stable"], "test": info["test"], "version": info["version"],
                "updated": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")}
    return published_downloads()


# Badges in the style of shields.io's "flat": a grey label, the value on a colour, white text in Verdana 11px. The width of the text,
# from Verdana's character widths at 11px (other characters: 7); textLength makes the text fill it in whatever font the viewer has
VERDANA = dict(zip(" !\"#$%&'()*+,-./0123456789:;<=>?@", [3.9, 4.6, 5.5, 9.2, 7.0, 12.0, 8.0, 3.0, 5.0, 5.0, 7.0, 9.2, 4.0, 5.0, 4.0, 5.0]
                   + [7.0] * 10 + [5.0, 5.0, 9.2, 9.2, 9.2, 6.0, 11.0]))
VERDANA.update(zip("ABCDEFGHIJKLMNOPQRSTUVWXYZ", [7.5, 7.5, 7.7, 8.5, 7.0, 6.3, 8.5, 8.3, 4.6, 5.0, 7.6, 6.1, 9.3, 8.2, 8.7, 6.6, 8.7, 7.7,
                                                  7.5, 6.8, 8.0, 7.5, 10.9, 7.5, 6.8, 7.5]))
VERDANA.update(zip("abcdefghijklmnopqrstuvwxyz", [6.7, 6.9, 5.8, 6.9, 6.6, 3.9, 6.9, 7.0, 3.0, 3.8, 6.5, 3.0, 10.7, 7.0, 6.7, 6.9, 6.9, 4.7,
                                                  5.7, 4.3, 7.0, 6.5, 9.0, 6.5, 6.5, 5.8]))
VERDANA.update({"[": 5.0, "]": 5.0, "_": 7.0, "|": 5.0, "—": 11.0})
# AutoHotkey's logo from Simple Icons (https://simpleicons.org, CC0), 24 x 24
AUTOHOTKEY_LOGO = ("M20.514.508V.51H1.803C1.053.51.079 1.135 0 2.27v17.133h.002v2.325c.08 1.136 1.05 1.763 1.8 1.763h1.505l.002-.002h18.869"
                   "c1.256-.053 1.766-1.066 1.822-1.699v-3.023h-.002V2.209c-.056-.633-.567-1.648-1.824-1.701h-1.66zM3.412 1.623h17.154c.898 0 "
                   "1.618.72 1.618 1.617v16.64c0 .898-.72 1.62-1.618 1.62H3.412a1.616 1.616 0 01-1.619-1.62V3.24c0-.897.722-1.617 1.62-1.617z"
                   "m3.315 12.412l-1.895 5.037h.703l.526-1.467h2.02l.497 1.467h.744l-1.824-5.037h-.771zm8.43.008v5.037h.679v-1.767l.793-.758 "
                   "1.76 2.525h.884l-2.154-3.002 2.098-2.035h-.94l-2.441 2.441v-2.441h-.68zm-5.153.027v5.037h.682v-2.351h2.628v2.351h.682V14.07"
                   "h-.682v2.084h-2.628V14.07h-.682zm-2.926.717h.014l.742 2.217H6.271l.807-2.217z")


def badge(label, value, color, logo=""):
    """A badge as SVG text: label on grey, value on color (#rrggbb), with a white 14 x 14 logo (an SVG path in a 24 x 24 box) before the label"""
    def width(text):
        return round(sum(VERDANA.get(c, 7.0) for c in text))
    left = 17 if logo else 0                                 # the logo at x 5, the label 3 after it
    label_w, value_w = width(label), width(value)
    lw, vw = label_w + 10 + left, value_w + 10
    title = html.escape(f"{label}: {value}")

    def text(x, w, content):
        content = html.escape(content)
        return (f'<text x="{x}" y="15" fill="#010101" fill-opacity=".3" textLength="{w}">{content}</text>'
                f'<text x="{x}" y="14" textLength="{w}">{content}</text>')
    icon = (f'<svg x="5" y="3" width="14" height="14" viewBox="0 0 24 24"><path fill="#fff" d="{logo}"/></svg>') if logo else ""
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{lw + vw}" height="20" role="img" aria-label="{title}"><title>{title}</title>'
            f'<clipPath id="r"><rect width="{lw + vw}" height="20" rx="3" fill="#fff"/></clipPath>'
            f'<g clip-path="url(#r)"><rect width="{lw}" height="20" fill="#555"/><rect x="{lw}" width="{vw}" height="20" fill="{color}"/></g>'
            f'<g fill="#fff" text-anchor="middle" font-family="Verdana,Geneva,DejaVu Sans,sans-serif" font-size="11">'
            f'{text(left + lw / 2 - left / 2, label_w, label)}{text(lw + vw / 2, value_w, value)}</g>{icon}</svg>\n')


def fixed_badges():
    """The README's badges that don't change: {file name in docs/images/badges: SVG}"""
    return {"autohotkey.svg": badge("AutoHotkey", "v2.0", "#334455", AUTOHOTKEY_LOGO),
            "platform.svg": badge("platform", "Windows 10 | 11", "#0078d6"),
            "license.svg": badge("license", "GPL-3.0", "#007ec6")}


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
            f' · <a href="https://cnb.cool/{CNB_REPO}/-/blob/main/{path}"><span lang="zh">CNB 镜像</span><span lang="en">CNB mirror</span></a></p>\n'
            f'</article>')
    return len(cards), "\n".join(cards)


def main():
    if "--badges" in sys.argv[1:]:                           # the fixed badges: drawn again only when one changes
        folder = os.path.join(ROOT, "docs", "images", "badges")
        os.makedirs(folder, exist_ok=True)
        for name, svg in fixed_badges().items():
            with open(os.path.join(folder, name), "w", encoding="utf-8", newline="\n") as f:
                f.write(svg)
        print("Wrote", ", ".join(fixed_badges()), "in", folder)
        return
    info = release_info()
    downloads = downloads_data(info)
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
        "DOWNLOADS": f"{downloads['total']:,}" if downloads else "—",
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
    # The README's Release and Downloads badges; without numbers this time or last time, the version in App.ahk and "—"
    os.makedirs(os.path.join(OUT, "badges"))
    version = info["version"] if info["latest"] or not downloads else downloads["version"]
    for name, svg in (("release.svg", badge("release", ("v" if version[:1].isdigit() else "") + version, "#007ec6")),
                      ("downloads.svg", badge("downloads", f"{downloads['total']:,}" if downloads else "—", "#4c1"))):
        with open(os.path.join(OUT, "badges", name), "w", encoding="utf-8") as f:
            f.write(svg)
    if downloads:                                            # the numbers behind them, and the ones the next build keeps when it can't read GitHub
        with open(os.path.join(OUT, "downloads.json"), "w", encoding="utf-8") as f:
            json.dump(downloads, f, indent=2)
    print(f"Built {OUT}: {info['version']} ({info['size'] or 'size unknown'}), {theme_count} themes, {script_count} scripts, changes {changes_version}, "
          + (f"{downloads['total']:,} downloads ({downloads['stable']:,} + {downloads['test']:,} test builds, {downloads['updated']})" if downloads else "downloads unknown"))


if __name__ == "__main__":
    main()
