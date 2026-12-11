**English** · [中文](Web-Search-zh)

# Web search

Type "keyword search terms" to search a website, for example `g autohotkey hotkeys` searches Google; `Enter` opens it in your browser (the default one, or Preferences → General → Browser).

![Web search: g autohotkey v2 hotkeys](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch.png)

## Built-in search engines
| Keyword | Site |
|---|---|
| `g` | Google |
| `bing` | Bing |
| `bd` | Baidu |
| `gh` | GitHub |
| `wiki` | Wikipedia (English) |
| `yt` | YouTube |
| `tb` | Taobao |
| `jd` | JD.com |
| `tr` | Google Translate (into Simplified Chinese) |

- Once the keyword is followed by a space (for example `g `), only that site shows in the results, not mixed with apps and files
- Typing only the keyword (`g`) shows "Type after 'g '" and `Enter` completes it to `g `; typing the site name (for example `google`) shows the hint too
- The keyword and a space (`g `) with nothing after it searches the **text on the clipboard**: the built-in sites all have `{query|clipboard}` in their URL, the list shows "Search Google for clipboard: '...'" and `Enter` opens it; if the clipboard has no text (copied files, empty) it says "The clipboard has no text" and can't be opened. If you go on to type search words, those are searched
- Select text in any program and press `Ctrl+Alt+\`: the action panel can search the selection on every site, see [Actions on selected content](Usage#actions-on-selected-content)

## Adding and editing
Preferences → Web Search: double-click an engine in the list to edit it, or click "Add". More ▾ → **Add Built-ins** puts back the built-in engines you deleted (an engine with the same Id or keyword counts as already there) and tells you how many were added and skipped; saved when you press OK / Apply. Each engine has these fields:

![Preferences → Web Search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-websearch.png)

| Field | Description |
|---|---|
| Title | Shown in the result, for example "Search Google for ..." |
| Keyword | Type it followed by a space to search this site. Several keywords: separate them with commas, for example `g, ㅎ, google` (handy when you switch keyboard layouts: any of them works); hints and completion use the one you typed. In an action panel (the selection hotkey, `→`), typing a keyword finds that engine's row too (`g` → "Search Google") |
| URL | The address of the results page; `{query}` is replaced by what you typed (encoded). With a non-empty `{query\|default}`, the keyword and a space with no search words searches the default value, for example `https://www.bing.com/search?q={query\|weather}` searches "weather" when you type `bing `; with the default `clipboard` (`https://www.google.com/search?q={query\|clipboard}`), the text on the clipboard is searched. An empty default (`{query\|}`) opens the URL with nothing in place of `{query}`: `https://www.baidu.com/s?wd={query\|}` opens Baidu when you type `bd `. Typing only the keyword (`bing`) never uses the default, it completes to `bing `. [Custom commands](Custom-Commands#commands-with-an-argument-query) follow the same rules. Several lines, one address per line, open several pages at once: see [Opening several pages at once](#opening-several-pages-at-once) |
| Icon | Optional: the button at the end of the Title row shows the engine's icon and changes it, the same button as for [custom commands](Custom-Commands#icon). Its menu: **Choose Icon File...** (an `.ico`, `.png`, `.exe`... file; one inside the Data folder is saved as a relative path), **Download Site Icon** (visits the website of the first address once and saves its icon as `Data\Icons\<site>.<extension>`, for example `Icons\www.merriam-webster.com.png`; engines and commands of the same site share it) and **Use Default Icon**. The default is the built-in icon (the engines above have one, found by their Id) or the browser icon |

**Find URL...** below it finds the address for you when the website says what it is (many do, with an OpenSearch description or a schema.org SearchAction on the home page): type the website (`stackoverflow.com`; the site of the URL box at first) and press OK. ALTRun visits that site once, puts the address it found into the URL box, and the site's name into an empty Title box. If the site doesn't say, search on it once, copy the address of the results page and put `{query}` where your search words are.

**Test** at the right of the URL box opens the addresses as they are now, before you save, to check them: type the search words (`test` at first; empty = as typing just the keyword and a space, so `{query|...}` defaults can be tried too) and press OK. The same browser and encoding as a real search are used.

Each engine also has an Id, a short name that isn't shown in the dialog: the settings file and [fallback searches](#fallback-searches) refer to engines by it, and the built-in engines find their icon by it. A new engine gets one from its first keyword when you click OK (`gh` → `gh`; if another engine has it, `gh2`; a keyword with no Latin letters or digits → `web`); it stays when you change the keyword later. To set one yourself, use the Id column of an [imported table](#importing-and-exporting) or `ALTRun.json`.

Examples:

| Title | Keyword | URL |
|---|---|---|
| Merriam-Webster | `dict` | `https://www.merriam-webster.com/dictionary/{query}` |
| Amazon | `amz` | `https://www.amazon.com/s?k={query}` |
| Local dev server | `lh` | `http://localhost:{query\|8000}` (8000 is the port: `lh ` opens 8000, `lh 3000` opens 3000) |

### Opening several pages at once
Write several addresses in **URL**, one per line (press `Enter` in the box for a new line). One search then opens all of them, in that order, for example to compare prices or to look a word up in two dictionaries:

![An engine with two addresses](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch-editor.png)

```text
https://www.merriam-webster.com/dictionary/{query}
https://dictionary.cambridge.org/dictionary/english/{query}
```

| You type | What opens |
|---|---|
| `def hello` | Both pages for "hello", each in a new browser tab |
| `def` and `Enter` | Completes to `def ` (nothing opens yet) |

![The result: the first address and how many more](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch-multi.png)

- At most 10 addresses; blank lines are skipped
- `{query}` / `{query\|default}` work in every line. The default used when nothing is typed after the keyword comes from the first `{query\|...}`; with an empty default (`{query\|}`), each line opens with nothing in place of `{query}`
- The result shows the first address and how many more, for example `https://www.merriam-webster.com/dictionary/hello  (+1 more)`; `Alt+Enter` copies all the addresses, one per line
- The pages open a quarter of a second apart, so a browser that is still starting gets each one. Searching the selection or a clipboard history item with this engine (`→`) also opens all of them
- The list in Preferences shows the lines separated by `|`; **Download Site Icon** uses the first address's site

### Searching the clipboard
- The clipboard is read only after the keyword and a space (`g `); the completion hint for only the keyword (`g`) or the engine name (for example `google`) doesn't read it
- Only text is used: whitespace is merged into one space, at most 200 characters. When text and an image are copied together (for example Excel cells), the text is searched; copied files are not searched
- Content copied from password managers (KeePass, 1Password, Bitwarden...) is not read, just like in the clipboard history; the full address is shown under the title before you press `Enter`, so you can see what will be sent
- When you upgrade, built-in engines whose URL is still the old default (`{query}`) switch to `{query|clipboard}`; engines whose URL you changed and engines you added are left alone. To get this for them, change `{query}` to `{query|clipboard}` in the URL
- In the clipboard history, select a text item and press `→` to search it with each site

## Importing and exporting
Preferences → Web Search → "More ▾":
- **Import from a table**: paste cells copied from Excel, or click "Open File" to read a CSV / TSV file (UTF-8, or the system's default encoding). Columns: Name | Keyword | URL | Id (optional) | Icon (optional). A header row is skipped
- Rows without a keyword or URL are skipped; a missing name is taken from the keyword. Several addresses ([Opening several pages at once](#opening-several-pages-at-once)) go in one cell, one per line (in Excel, `Alt+Enter` starts a new line in a cell)
- A row whose name matches an existing engine (ignoring case) updates its keyword and URL, and its Id and icon when the row has them; other rows are added. A new engine without an Id gets one from its keyword (`gh` → `gh`; `gh2` if another engine already has it), which [fallback searches](#fallback-searches) use
- Imported engines are saved when you click OK or Apply in Preferences; Cancel discards them
- **Export to CSV**: the list as it is in Preferences now, with a header row, UTF-8 with BOM, so Excel opens it directly; edit it there and import it again

| Name | Keyword | URL | Id | Icon |
|---|---|---|---|---|
| Google | g | https://www.google.com/search?q={query\|clipboard} | google | |
| Jira | jira | https://jira.example.com/browse/{query} | | |

## Fallback searches
When nothing matches, the list shows a few fallback items, by default "Search Google for '...'", "Search files" and "Search Bing for '...'". Change them in Preferences → Web Search → "Fallback searches": the list has every engine and "Search files"; check the ones to show, and select one and click Move Up / Move Down to change the order. An engine added above appears at the end of the list, unchecked; a deleted engine leaves it. The setting saves the engines' Ids (see [Adding and editing](#adding-and-editing)).

## Settings file
`Features.WebSearch` → `Engines` (the engine list, each with `Id` / `Keyword` / `Title` / `Url` / `Icon`) and `Fallbacks`, see [Settings reference](Configuration#websearch). The whole feature can be turned off in Preferences → Features.
