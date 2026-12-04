// ALTRun Theme Builder (theme.html): start from a theme, change its keys with a live preview, download Themes\<name>.json.
// The keys, defaults, density factors and built-in themes come from the source (site/build.py -> #theme-data), so a key that
// ThemeManager gains shows up here by itself; LABELS only gives it a nicer name (ProjectTests.ThemeBuilder checks every key has one).
(function () {
  "use strict";
  var root = document.documentElement;
  var data = JSON.parse(document.getElementById("theme-data").textContent);
  var defaults = data.defaults, keys = Object.keys(defaults);

  // key: [English, Chinese, unit]
  var LABELS = {
    FontName:           ["Font", "字体", ""],
    InputFontSize:      ["Search box", "搜索框", "pt"],
    TitleFontSize:      ["Result title", "结果标题", "pt"],
    SubtitleFontSize:   ["Result subtitle", "结果说明", "pt"],
    ShortcutFontSize:   ["Ctrl+N hint", "Ctrl+N 提示", "pt"],
    Padding:            ["Padding", "内边距", "px"],
    RowHeight:          ["Row height", "行高", "px"],
    IconSize:           ["Icon size", "图标大小", "px"],
    SelectedRadius:     ["Selection corner radius", "选中行圆角", "px"],
    Opacity:            ["Opacity (255 = opaque)", "不透明度 (255 = 不透明)", ""],
    Background:         ["Background", "背景", ""],
    Border:             ["Border (Windows 11)", "边框 (Windows 11)", ""],
    InputText:          ["Search text", "搜索框文字", ""],
    Separator:          ["Separator", "分隔线", ""],
    Title:              ["Title", "标题", ""],
    Subtitle:           ["Subtitle", "说明", ""],
    Shortcut:           ["Ctrl+N hint", "Ctrl+N 提示", ""],
    SelectedBackground: ["Selected row", "选中行背景", ""],
    SelectedTitle:      ["Selected title", "选中行标题", ""],
    SelectedSubtitle:   ["Selected subtitle", "选中行说明", ""],
    SelectedShortcut:   ["Selected Ctrl+N hint", "选中行 Ctrl+N 提示", ""],
    Highlight:          ["Matched letters", "匹配的字", ""],
    SelectedHighlight:  ["Matched letters, selected row", "选中行匹配的字", ""]
  };
  var RANGES = {                                                       // [min, max, step] of the sliders; the number box takes any value
    InputFontSize: [8, 40, 0.5], TitleFontSize: [7, 30, 0.5], SubtitleFontSize: [6, 24, 0.5], ShortcutFontSize: [6, 24, 0.5],
    Padding: [0, 40, 1], RowHeight: [24, 100, 1], IconSize: [16, 64, 2], SelectedRadius: [0, 24, 1], Opacity: [60, 255, 1]
  };
  var GROUPS = [
    ["font", "Font and text size", "字体和字号"],
    ["size", "Sizes", "尺寸"],
    ["color", "Colors", "颜色"],
    ["other", "Other", "其他"]
  ];
  var FONTS = ["auto", "Segoe UI", "Segoe UI Variable Text", "Microsoft YaHei UI", "Microsoft JhengHei UI", "Yu Gothic UI", "Meiryo UI",
               "DengXian", "SimSun", "HarmonyOS Sans SC", "MiSans", "Sarasa UI SC", "LXGW WenKai", "Cascadia Code", "Consolas"];
  var AUTO_FONT = { zh: "Microsoft YaHei UI", en: "Segoe UI" };     // FontName "auto" = by interface language (ThemeManager.FontFrom)
  var FALLBACK = ', "Segoe UI", "Microsoft YaHei UI", system-ui, -apple-system, "PingFang SC", sans-serif';
  var ROWS = {                                                          // [title, subtitle, icon]; the first row is selected
    en: { query: "re", rows: [
      ["Remote Desktop Connection", "C:\\Windows\\System32\\mstsc.exe", "app"],
      ["Website Redesign", "C:\\Demo Projects\\Website Redesign", "folder"],
      ["Annual Report 2026", "C:\\Demo Projects\\Annual Report 2026.docx", "doc"],
      ["Reload ALTRun", "System command", "reload"],
      ["Restart", "System command", "power"],
      ["Registry Editor", "Windows tool", "gear"]] },
    zh: { query: "报", rows: [
      ["年度报告 2026", "D:\\演示项目\\年度报告 2026.docx", "doc"],
      ["周报", "D:\\演示项目\\周报", "folder"],
      ["报表工具", "C:\\Program Files\\Report\\report.exe", "app"],
      ["重新载入 ALTRun", "系统命令", "reload"],
      ["重启", "系统命令", "power"],
      ["注册表编辑器", "Windows 工具", "gear"]] }
  };
  var ICONS = {                                                         // stand-ins for the file icons, 32 x 32
    app: '<rect x="3" y="5" width="26" height="22" rx="3" fill="#3B82F6"/><rect x="3" y="5" width="26" height="6" rx="3" fill="#1D4ED8"/><rect x="7" y="15" width="12" height="2" rx="1" fill="#fff"/><rect x="7" y="20" width="18" height="2" rx="1" fill="#BFDBFE"/>',
    folder: '<path d="M3 9a3 3 0 0 1 3-3h7l3 3h10a3 3 0 0 1 3 3v12a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3z" fill="#F4B400"/><path d="M3 13h26v11a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3z" fill="#FFCD3C"/>',
    doc: '<path d="M8 3h11l6 6v18a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z" fill="#2B579A"/><path d="M19 3v6h6z" fill="#7FA6E0"/><path d="M10 15l1.5 7 2-5 2 5 1.5-7" stroke="#fff" stroke-width="1.6" fill="none" stroke-linejoin="round"/>',
    reload: '<path d="M24 9A10 10 0 1 0 26 17" stroke="#2D8CFF" stroke-width="3.5" fill="none" stroke-linecap="round"/><path d="M19 4h8v8z" fill="#2D8CFF"/>',
    power: '<rect x="3" y="3" width="26" height="26" rx="5" fill="#E04A2F"/><path d="M11.5 11.5a7 7 0 1 0 9 0" stroke="#fff" stroke-width="2.4" fill="none" stroke-linecap="round"/><path d="M16 8v8" stroke="#fff" stroke-width="2.4" stroke-linecap="round"/>',
    gear: '<circle cx="16" cy="16" r="9" fill="none" stroke="#6B7280" stroke-width="6" stroke-dasharray="4.7 2.4"/><circle cx="16" cy="16" r="8" fill="#6B7280"/><circle cx="16" cy="16" r="3.5" fill="#2563EB"/>'
  };

  var state = { start: "Light", base: null, values: null, origin: null, extra: {}, density: "Normal", backdrop: "light" };
  var controls = {};                                                   // key -> {set(value), row}
  var lang = function () { return root.getAttribute("data-lang") === "zh" ? "zh" : "en"; };
  var $ = function (id) { return document.getElementById(id); };

  function kind(key) {
    var value = defaults[key];
    if (key === "FontName" || /FontSize$/.test(key)) return "font";
    if (typeof value === "number") return "size";
    if (typeof value === "string" && /^[0-9A-Fa-f]{6}$/.test(value)) return "color";
    return "other";
  }
  function el(tag, attrs, children) {
    var node = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (name) {
      if (name === "text") node.textContent = attrs[name];
      else if (name === "html") node.innerHTML = attrs[name];
      else node.setAttribute(name, attrs[name]);
    });
    (children || []).forEach(function (child) { if (child) node.appendChild(child); });
    return node;
  }
  function both(en, zh) {                                              // a text in both languages; style.css shows the current one
    var span = el("span");
    span.appendChild(el("span", { lang: "zh", text: zh }));
    span.appendChild(el("span", { lang: "en", text: en }));
    return span;
  }
  function findTheme(name) {                                           // theme names are case-insensitive, as file names on Windows
    var lower = String(name).toLowerCase();
    for (var i = 0; i < data.order.length; i++)
      if (data.order[i].toLowerCase() === lower) return data.order[i];
    return "";
  }
  function themeLabel(name) {
    var names = data.names[name];
    return names ? (lang() === "zh" ? names[1] : names[0]) : name;
  }

  // ThemeManager.Resolve: start from Light (the defaults) and layer each "Base"
  function resolve(name, depth) {
    var result = {}, own = data.themes[name];
    depth = depth || 0;
    if (!own || name === "Light" || depth > 8) {
      keys.forEach(function (key) { result[key] = defaults[key]; });
      return result;
    }
    var base = findTheme(own.Base || "Light") || "Light";
    result = resolve(base === name ? "Light" : base, depth + 1);
    Object.keys(own).forEach(function (key) { if (key !== "Base") result[key] = own[key]; });
    return result;
  }

  // A value as ALTRun reads it: colors RRGGBB in capitals, numbers as numbers
  function normalize(key, value) {
    var k = kind(key);
    if (k === "color") return String(value).replace(/^#/, "").toUpperCase();
    if (typeof defaults[key] === "number") {
      var number = Number(value);
      return isFinite(number) ? number : defaults[key];
    }
    return String(value);
  }
  function same(key, a, b) { return normalize(key, a) === normalize(key, b); }

  // ThemeManager.Scaled: the density's factors, font sizes to 0.5 pt, icons to even numbers, the rest rounded
  function scaled(values) {
    var factors = data.density[state.density], result = {};
    keys.forEach(function (key) { result[key] = values[key]; });
    if (!factors) return result;
    Object.keys(factors).forEach(function (key) {
      if (typeof result[key] !== "number") return;
      var value = result[key] * factors[key];
      result[key] = /FontSize$/.test(key) ? Math.round(value * 2) / 2 : key === "IconSize" ? Math.round(value / 2) * 2 : Math.round(value);
    });
    return result;
  }
  function mix(a, b, t) {                                              // SearchStatusBar.MixColor
    var out = "#";
    for (var i = 0; i < 6; i += 2) {
      var ca = parseInt(a.substr(i, 2), 16), cb = parseInt(b.substr(i, 2), 16);
      out += ("0" + Math.round(ca + (cb - ca) * t).toString(16)).slice(-2);
    }
    return out;
  }
  function hex(value) { return "#" + normalize("Background", value); }
  function px(pt) { return pt * 96 / 72; }

  // ---- controls ----
  function buildControls() {
    var holder = $("groups");
    holder.textContent = "";
    controls = {};
    GROUPS.forEach(function (group) {
      var groupKeys = keys.filter(function (key) { return kind(key) === group[0]; });
      if (!groupKeys.length) return;
      var fieldset = el("fieldset", { "class": "panel" }, [el("legend", {}, [both(group[1], group[2])])]);
      var list = el("div", { "class": group[0] === "color" ? "fields colors" : "fields" });
      groupKeys.forEach(function (key) { list.appendChild(buildControl(key)); });
      fieldset.appendChild(list);
      holder.appendChild(fieldset);
    });
  }

  function buildControl(key) {
    var label = LABELS[key] || [key, key, ""], k = kind(key), id = "key-" + key;
    var row = el("div", { "class": "field key", "data-key": key });
    var title = el("label", { "for": id, "class": "label", title: key }, [both(label[0], label[1])]);
    if (label[2]) title.appendChild(el("small", { text: " " + label[2] }));
    var reset = el("button", { type: "button", "class": "revert", title: "", "aria-label": "Reset " + key, text: "↺" });
    reset.addEventListener("click", function () { change(key, state.base[key]); });
    var input, set;
    if (k === "color") {
      var picker = el("input", { type: "color", id: id });
      input = el("input", { type: "text", "class": "hex", maxlength: "7", spellcheck: "false", "aria-label": key });
      picker.addEventListener("input", function () { change(key, picker.value); });
      input.addEventListener("change", function () {
        if (/^#?[0-9A-Fa-f]{6}$/.test(input.value.trim())) change(key, input.value.trim());
        else set(state.values[key]);
      });
      set = function (value) { picker.value = hex(value); input.value = normalize(key, value); };
      row.appendChild(title);
      row.appendChild(el("div", { "class": "inputs" }, [picker, input, reset]));
    } else if (typeof defaults[key] === "number") {
      var range = RANGES[key] || [0, 100, 1];
      var slider = el("input", { type: "range", min: range[0], max: range[1], step: range[2], "aria-label": key });
      input = el("input", { type: "number", id: id, min: "0", step: range[2] });
      slider.addEventListener("input", function () { change(key, Number(slider.value)); });
      input.addEventListener("change", function () {
        var value = Number(input.value);
        if (input.value !== "" && isFinite(value) && value >= 0) change(key, key === "Opacity" ? Math.min(255, Math.max(1, Math.round(value))) : value);
        else set(state.values[key]);
      });
      set = function (value) { slider.value = value; input.value = value; };
      row.appendChild(title);
      row.appendChild(el("div", { "class": "inputs" }, [slider, input, reset]));
    } else if (key === "FontName") {
      // A <select>, not a text box with a <datalist>: browsers filter a datalist by the box's text, so "auto" offered only "auto"
      var OTHER = "\u0000other";
      input = el("select", { id: id });
      var custom = el("input", { type: "text", spellcheck: "false", autocomplete: "off", "aria-label": key, hidden: "" }), typing = false;
      var fill = function (value) {                                    // the list, plus a font from a theme file that isn't in it
        var name = String(value) === "" ? "auto" : String(value), known = null;
        FONTS.forEach(function (font) { if (font.toLowerCase() === name.toLowerCase()) known = font; });   // font names ignore case
        input.textContent = "";
        FONTS.concat(known ? [] : [name]).forEach(function (font) { input.appendChild(el("option", { value: font, text: font })); });
        input.appendChild(el("option", { value: OTHER, text: lang() === "zh" ? "其他..." : "Other..." }));
        custom.placeholder = lang() === "zh" ? "字体名称" : "Font name";
        input.value = known || name;
      };
      input.addEventListener("change", function () {
        if (input.value !== OTHER) { custom.hidden = true; change(key, input.value); return; }
        custom.hidden = false;
        custom.value = "";
        custom.focus();
      });
      custom.addEventListener("input", function () {                  // the preview follows the typing; the list waits for the change event
        typing = true;
        try { change(key, custom.value.trim() === "" ? state.base[key] : custom.value.trim()); } finally { typing = false; }
      });
      custom.addEventListener("change", function () { set(state.values[key]); });   // done typing: the name joins the list
      set = function (value) {
        if (typing) return;
        custom.hidden = true;
        fill(value);
      };
      row.appendChild(title);
      row.appendChild(el("div", { "class": "inputs" }, [input, custom, reset]));
      row.appendChild(el("p", { "class": "note" }, [both("auto = Segoe UI for an English interface, Microsoft YaHei UI for Chinese, Yu Gothic UI for Japanese. Pick a font installed on the computers that run ALTRun.",
                                                          "auto = 英文界面用 Segoe UI, 中文界面用 Microsoft YaHei UI, 日文界面用 Yu Gothic UI. 请选运行 ALTRun 的电脑上装了的字体.")]));
    } else {
      input = el("input", { type: "text", id: id, spellcheck: "false", autocomplete: "off" });
      input.addEventListener("input", function () { change(key, input.value.trim() === "" ? state.base[key] : input.value.trim(), true); });
      set = function (value) { if (document.activeElement !== input) input.value = value; };
      row.appendChild(title);
      row.appendChild(el("div", { "class": "inputs" }, [input, reset]));
    }
    controls[key] = { set: set, row: row };
    return row;
  }

  function change(key, value) {
    state.values[key] = normalize(key, value);
    controls[key].set(state.values[key]);
    refresh();
  }

  function syncControls() {
    keys.forEach(function (key) { if (controls[key]) controls[key].set(state.values[key]); });
  }

  // ---- start: a built-in theme or a file ----
  function buildStart() {
    var select = $("start");
    select.textContent = "";
    data.order.forEach(function (name) {
      select.appendChild(el("option", { value: name, text: themeLabel(name) + (themeLabel(name) !== name ? " (" + name + ")" : "") }));
    });
    select.value = state.start;
  }

  function startFrom(name) {
    state.start = name;
    state.base = resolve(name);
    state.values = Object.assign({}, state.base);
    state.origin = Object.assign({}, state.values);
    state.extra = {};
    $("start-note").hidden = true;
    buildStart();
    syncControls();
    refresh();
  }

  function openFile(file) {
    var reader = new FileReader();
    reader.onload = function () { loadTheme(String(reader.result), file.name.replace(/\.json$/i, ""), file.name); };
    reader.readAsText(file);
  }

  // A theme's JSON (a file, or what ALTRun's "Edit Online..." put in the address) -> the start theme, its keys and the name
  function loadTheme(text, name, source) {
    var parsed;
    try {
      parsed = JSON.parse(text.replace(/^\uFEFF/, ""));
      if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) throw new Error("not an object");
    } catch (e) {
      showStartNote(source + " isn't a theme (JSON): " + e.message, source + " 不是主题 (JSON): " + e.message, true);
      return;
    }
    var baseName = parsed.Base === undefined || parsed.Base === "" || parsed.Base === "System" ? "Light" : String(parsed.Base);
    var base = findTheme(baseName), notes = [[], []];
    if (!base) {
      notes[0].push("Its Base \"" + baseName + "\" isn't a built-in theme: started from Light.");
      notes[1].push("它的 Base \"" + baseName + "\" 不是内置主题, 改从 浅色 开始。");
      base = "Light";
    }
    state.start = base;
    state.base = resolve(base);
    state.values = Object.assign({}, state.base);
    state.extra = {};
    Object.keys(parsed).forEach(function (key) {
      if (key === "Base") return;
      if (Object.prototype.hasOwnProperty.call(defaults, key)) state.values[key] = normalize(key, parsed[key]);
      else state.extra[key] = parsed[key];                             // kept in the download as it was
    });
    var extra = Object.keys(state.extra);
    if (extra.length) {
      notes[0].push("Kept as they are (not shown here): " + extra.join(", ") + ".");
      notes[1].push("保留原样 (这里不显示): " + extra.join(", ") + "。");
    }
    state.origin = Object.assign({}, state.values);
    if (name) $("theme-name").value = name;
    buildStart();
    syncControls();
    showStartNote("Opened " + source + " (Base: " + base + "). " + notes[0].join(" "), "已打开 " + source + " (Base: " + base + ")。" + notes[1].join(""), false);
    refresh();
  }

  // ALTRun's Preferences -> Appearance -> "Edit Online..." opens theme.html#theme=<JSON>&name=<name>, both percent-encoded.
  // The part after # stays in the browser: it isn't sent to the server. Returns whether a theme was loaded
  function fromAddress() {
    var params = {};
    location.hash.replace(/^#/, "").split("&").forEach(function (pair) {
      var at = pair.indexOf("=");
      if (at > 0) {
        try { params[pair.slice(0, at)] = decodeURIComponent(pair.slice(at + 1)); } catch (e) { /* not valid percent-encoding: ignored */ }
      }
    });
    if (!params.theme) return false;
    var name = params.name || "";
    loadTheme(params.theme, name, name ? name + " (ALTRun)" : "ALTRun");
    return true;
  }

  function showStartNote(en, zh, warn) {
    var note = $("start-note");
    note.textContent = "";
    note.appendChild(both(en, zh));
    note.className = warn ? "note warn" : "note";
    note.hidden = false;
  }

  // ---- preview: the search window, laid out like SearchWindow / ResultRows (sizes at 96 DPI) ----
  function highlight(title, query) {                                   // matched letters: the query as one piece, otherwise letter by letter
    var lower = title.toLowerCase(), q = query.trim().toLowerCase(), marks = [];
    if (!q) return marks;
    var at = lower.indexOf(q);
    if (at >= 0) { for (var i = 0; i < q.length; i++) marks[at + i] = true; return marks; }
    var from = 0;
    for (var j = 0; j < q.length; j++) {
      if (q[j] === " ") continue;
      var found = lower.indexOf(q[j], from);
      if (found < 0) return [];
      marks[found] = true;
      from = found + 1;
    }
    return marks;
  }

  var preview = { query: null };

  function renderPreview() {
    var v = scaled(state.values), demo = ROWS[lang()];
    if (preview.query === null || preview.lang !== lang()) { preview.query = demo.query; preview.lang = lang(); }
    var width = data.width, pad = v.Padding, rowH = v.RowHeight, icon = v.IconSize, radius = v.SelectedRadius;
    var font = (v.FontName === "auto" || v.FontName === "") ? AUTO_FONT[lang()] : v.FontName;
    var family = '"' + String(font).replace(/["\\]/g, "") + '"' + FALLBACK;
    var inputPx = px(v.InputFontSize), inputH = Math.max(Math.round(inputPx * 1.4), 40);
    var listTop = pad + inputH + Math.floor(pad / 2), menu = 28, statusH = 38;
    var height = listTop + 1 + demo.rows.length * rowH + Math.floor(pad / 2) + statusH;

    var win = el("div", { "class": "altrun-window" });
    win.style.cssText = "width:" + width + "px;height:" + height + "px;background:" + hex(v.Background) + ";border-color:" + hex(v.Border) +
      ";opacity:" + Math.min(255, Math.max(1, v.Opacity)) / 255 + ";font-family:" + family;

    var input = el("input", { type: "text", "class": "aw-input", value: preview.query, "aria-label": "Search", spellcheck: "false" });
    input.style.cssText = "left:" + pad + "px;top:" + pad + "px;width:" + (width - pad - menu - 10 - pad) + "px;height:" + inputH + "px;font-size:" + inputPx +
      "px;color:" + hex(v.InputText) + ";caret-color:" + hex(v.InputText) + ";font-family:" + family;
    input.addEventListener("input", function () {
      preview.query = input.value;
      var start = input.selectionStart;
      renderPreview();
      var again = document.querySelector(".aw-input");
      again.focus();
      again.setSelectionRange(start, start);
    });
    win.appendChild(input);
    var logo = el("img", { src: "images/logo.png", alt: "", "class": "aw-menu" });
    logo.style.cssText = "left:" + (width - pad - menu) + "px;top:" + (pad + (inputH - menu) / 2) + "px;width:" + menu + "px;height:" + menu + "px";
    win.appendChild(logo);
    var line = el("div", { "class": "aw-line" });
    line.style.cssText = "top:" + listTop + "px;background:" + hex(v.Separator);
    win.appendChild(line);

    demo.rows.forEach(function (item, index) {
      var selected = index === 0, top = listTop + 1 + index * rowH;
      var row = el("div", { "class": "aw-row" });
      row.style.cssText = "top:" + top + "px;height:" + rowH + "px";
      if (selected) {
        var bar = el("div", { "class": "aw-selected" });
        bar.style.cssText = radius > 0
          ? "left:6px;right:6px;top:2px;bottom:2px;border-radius:" + radius + "px;background:" + hex(v.SelectedBackground)
          : "left:0;right:0;top:0;bottom:0;background:" + hex(v.SelectedBackground);
        row.appendChild(bar);
      }
      var svg = el("span", { "class": "aw-icon", html: '<svg viewBox="0 0 32 32" width="100%" height="100%">' + ICONS[item[2]] + "</svg>" });
      svg.style.cssText = "left:" + pad + "px;top:" + Math.floor((rowH - icon) / 2) + "px;width:" + icon + "px;height:" + icon + "px";
      row.appendChild(svg);
      var textLeft = pad + icon + 12, textRight = width - pad - 56 - 8, middle = Math.round(rowH * 0.54);
      var title = el("div", { "class": "aw-text aw-title" });
      var marks = highlight(item[0], preview.query);
      Array.from(item[0]).forEach(function (ch, i) {
        var span = el("span", { text: ch });
        if (marks[i]) span.style.color = hex(selected ? v.SelectedHighlight : v.Highlight);
        title.appendChild(span);
      });
      title.style.cssText = "left:" + textLeft + "px;width:" + (textRight - textLeft) + "px;bottom:" + (rowH - middle) + "px;font-size:" + px(v.TitleFontSize) +
        "px;color:" + hex(selected ? v.SelectedTitle : v.Title);
      row.appendChild(title);
      var sub = el("div", { "class": "aw-text", text: item[1] });
      sub.style.cssText = "left:" + textLeft + "px;width:" + (textRight - textLeft) + "px;top:" + (middle + 2) + "px;font-size:" + px(v.SubtitleFontSize) +
        "px;color:" + hex(selected ? v.SelectedSubtitle : v.Subtitle);
      row.appendChild(sub);
      var hint = el("div", { "class": "aw-text aw-hint", text: "Ctrl+" + (index + 1) });
      hint.style.cssText = "right:" + pad + "px;width:56px;line-height:" + rowH + "px;font-size:" + px(v.ShortcutFontSize) +
        "px;color:" + hex(selected ? v.SelectedShortcut : v.Shortcut);
      row.appendChild(hint);
      win.appendChild(row);
    });

    // the status bar (SearchStatusBar): colors mixed from the background and the title color
    var bar = el("div", { "class": "aw-status" });
    bar.style.cssText = "height:" + statusH + "px;padding-right:" + pad + "px;background:" + mix(v.Background, v.Title, 0.045) +
      ";border-top-color:" + hex(v.Separator) + ";font-size:" + px(v.SubtitleFontSize) + "px;color:" + mix(v.Title, v.Background, 0.15);
    var keyStyle = "background:" + mix(v.Background, v.Title, 0.11) + ";color:" + mix(v.Title, v.Background, 0.3);
    var words = lang() === "zh" ? ["打开", "操作"] : ["Open", "Actions"];
    bar.appendChild(el("span", { text: words[0] }));
    bar.appendChild(el("kbd", { text: "↵", style: keyStyle }));
    bar.appendChild(el("i", { style: "background:" + mix(v.Background, v.Title, 0.18) }));
    bar.appendChild(el("span", { text: words[1] }));
    bar.appendChild(el("kbd", { text: "→", style: keyStyle }));
    win.appendChild(bar);

    var fit = $("stage-fit");
    fit.textContent = "";
    fit.appendChild(win);
    fit.dataset.width = width;
    fit.dataset.height = height;
    fitPreview();
  }

  function fitPreview() {                                              // narrower screens: scale the 700 px window down to fit
    var fit = $("stage-fit"), stage = $("stage"), win = fit.firstChild;
    if (!win) return;
    var width = Number(fit.dataset.width), height = Number(fit.dataset.height);
    var room = stage.clientWidth - 2 * parseFloat(getComputedStyle(stage).paddingLeft);
    var scale = Math.min(1, room / width);
    win.style.transform = scale < 1 ? "scale(" + scale + ")" : "";
    fit.style.width = width * scale + "px";
    fit.style.height = height * scale + "px";
  }

  // ---- the file ----
  function output() {
    var file = { Base: state.start };
    keys.forEach(function (key) { if (!same(key, state.values[key], state.base[key])) file[key] = state.values[key]; });
    Object.keys(state.extra).forEach(function (key) { file[key] = state.extra[key]; });
    return JSON.stringify(file, null, 2) + "\n";
  }

  var RESERVED = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])$/i;
  function fileName() {
    var name = $("theme-name").value.trim().replace(/[<>:"\/\\|?*\x00-\x1f]/g, "").replace(/[. ]+$/, "");
    if (!name || RESERVED.test(name)) name = "MyTheme";
    return name;
  }

  function refresh() {
    keys.forEach(function (key) {
      if (controls[key]) controls[key].row.classList.toggle("changed", !same(key, state.values[key], state.base[key]));
    });
    renderPreview();
    $("json").textContent = output();
    var name = fileName(), download = $("download");
    download.textContent = "";
    download.appendChild(both("Download " + name + ".json", "下载 " + name + ".json"));
    var note = $("name-note"), builtin = findTheme(name);
    if (builtin) {
      note.textContent = "";
      note.appendChild(both("Same name as the built-in theme " + themeLabel(builtin) + ": ALTRun uses this file instead of it.",
                            "和内置主题 " + themeLabel(builtin) + " 同名: ALTRun 会用这个文件代替它。"));
    }
    note.hidden = !builtin;
  }

  function buildSegmented(holder, options, current, onPick) {
    holder.textContent = "";
    options.forEach(function (option) {
      var button = el("button", { type: "button", role: "radio", "aria-checked": option[0] === current() ? "true" : "false" }, [both(option[1], option[2])]);
      button.addEventListener("click", function () {
        onPick(option[0]);
        Array.prototype.forEach.call(holder.children, function (b) { b.setAttribute("aria-checked", b === button ? "true" : "false"); });
      });
      holder.appendChild(button);
    });
  }

  // ---- wire up ----
  buildControls();
  buildSegmented($("density"), [["Comfortable", "Comfortable", "宽松"], ["Normal", "Normal", "常规"], ["Compact", "Compact", "紧凑"]],
    function () { return state.density; }, function (density) { state.density = density; renderPreview(); });
  buildSegmented($("backdrop"), [["light", "Light desktop", "浅色桌面"], ["dark", "Dark desktop", "深色桌面"]],
    function () { return state.backdrop; }, function (backdrop) { state.backdrop = backdrop; $("stage").setAttribute("data-backdrop", backdrop); });
  $("start").addEventListener("change", function () { startFrom($("start").value); });
  $("import").addEventListener("change", function () {
    var input = $("import");
    if (input.files && input.files[0]) openFile(input.files[0]);
    input.value = "";                                                  // the same file can be opened again
  });
  $("reset-all").addEventListener("click", function () {
    state.values = Object.assign({}, state.origin);
    syncControls();
    refresh();
  });
  $("theme-name").addEventListener("input", refresh);
  $("download").addEventListener("click", function () {
    var blob = new Blob([output()], { type: "application/json" });
    var link = el("a", { href: URL.createObjectURL(blob), download: fileName() + ".json" });
    document.body.appendChild(link);
    link.click();
    setTimeout(function () { URL.revokeObjectURL(link.href); link.remove(); }, 1000);
  });
  $("copy-json").addEventListener("click", function () {
    var button = $("copy-json");
    if (!navigator.clipboard) return;
    navigator.clipboard.writeText(output()).then(function () {
      var label = Array.prototype.slice.call(button.childNodes);
      button.textContent = lang() === "zh" ? "已复制" : "Copied";
      setTimeout(function () { button.replaceChildren.apply(button, label); }, 1500);
    }, function () {});
  });
  document.addEventListener("altrun-lang", function () {
    buildStart();
    if (controls.FontName) controls.FontName.set(state.values.FontName);   // "Other..." in the new language
    renderPreview();
    refresh();
  });
  window.addEventListener("resize", fitPreview);
  window.addEventListener("hashchange", fromAddress);                  // "Edit Online..." again while the page is open in this tab

  startFrom("Light");
  fromAddress();
})();
