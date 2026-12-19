// ALTRun 官网: 中英文切换、截图切换、复制命令 (also loaded by theme.html, which has no screenshots)
(function () {
  var root = document.documentElement;
  var titles = {                                                     // a page can name its own titles: <html data-title-zh=".." data-title-en="..">
    zh: root.getAttribute("data-title-zh") || "ALTRun — 轻量的 Windows 启动器",
    en: root.getAttribute("data-title-en") || "ALTRun — A lightweight launcher for Windows"
  };
  var captions = {                                                   // screenshots and animations (demo-*.png): [Chinese caption, English caption, file name]
    quickswitch: ["在打开 / 保存对话框里按 Ctrl+G 跳到文件管理器当前的文件夹; 下面的文件夹面板列出已经打开和最近用过的文件夹, 输入几个字回车就跳过去", "In an Open / Save dialog, Ctrl+G jumps to the folder open in your file manager; the folder panel below lists the folders you have open or used recently: type a few letters and press Enter to jump", "demo-quickswitch.png"],
    actions: ["选中结果按 → 打开操作面板: 以管理员身份运行、打开所在位置、复制路径…", "Press → on a result for actions: run as administrator, open location, copy path…", "actions.png"],
    files: ["空白搜索框先按空格再输入名称, 搜索文件和文件夹 (Everything 或内置索引)", "Press Space first to search files and folders (Everything or the built-in index)", "files.png"],
    filetype: ["doc 报告 只搜文档, 还有 pic、video、audio、zip、exe、cad, 类型可以自定义", "doc report searches documents only; pic, video, audio, zip, exe and cad too, and you can add your own types", "filetype.png"],
    clipboard: ["Ctrl+Alt+C 或输入 clip: 复制过的文字、文件和图片; 输入几个字筛选, 回车粘贴到当前的程序", "Ctrl+Alt+C or type clip: text, files and images you copied; type to filter, Enter pastes into the program you were in", "demo-clipboard.png"],
    calculator: ["直接输入算式, 边输入边出结果, 也支持单位换算 (10 km in mi)", "Type a formula and see the result as you type; unit conversion works too (10 km in mi)", "demo-calculator.png"],
    pinyin: ["拼音首字母: jsb → 记事本", "Pinyin initials: jsb → 记事本 (Notepad)", "pinyin.png"],
    websearch: ["g 关键词 用 Google 搜索, 搜索引擎可以自定义", "g keywords searches Google; engines are customizable", "websearch.png"],
    empty: ["还没输入时列出置顶的项目 (带图钉) 和最近打开的项目", "Before you type: pinned items (with a pin) and recently opened items", "empty.png"],
    windows: ["w 加空格列出所有打开的窗口, 再输入标题或程序名筛选, Enter 切换过去, → 可以关闭窗口", "w and a space lists your open windows; type a title or program name to filter, Enter switches to it, → closes it", "windows.png"],
    "menu-search": ["m 加命令名的一部分, 搜索打开 ALTRun 之前那个程序的菜单栏, Enter 在那个程序里执行 (适用于有标准菜单栏的程序)", "m and part of a command's name searches the menu bar of the program you came from; Enter runs it there (programs with a standard menu bar)", "menu-search.png"],
    sendto: ["资源管理器里右键 → 发送到 → ALTRun, 把文件和文件夹加成自定义命令 (可以多选)", "In Explorer, right-click → Send to → ALTRun adds files and folders as custom commands (several at once works too)", "sendto.png"],
    browse: ["输入路径浏览文件夹, Tab 进入, 输入几个字筛选, Backspace 返回上一级", "Type a path to browse a folder; Tab goes in, typing filters, Backspace goes up", "demo-browse.png"],
    "prefs-general": ["偏好设置: 每一项都有说明", "Preferences: every option is explained", "prefs-general.png"],
    snippets: ["文字片段: 在任何程序里输入 ;关键字 自动展开 (这里是 ;thx), 光标停在要接着写的地方; 也可以在 ALTRun 里搜索名称或正文粘贴", "Snippets: type ;keyword in any program to expand it (here ;thx), with the caret where you go on typing; or search them by name or text in ALTRun", "demo-snippets.png"]
  };

  function current() { return root.getAttribute("data-lang"); }

  function setLang(lang) {
    root.setAttribute("data-lang", lang);
    root.lang = lang === "zh" ? "zh-CN" : "en";
    document.title = titles[lang];
    document.getElementById("lang-toggle").textContent = lang === "zh" ? "EN" : "中文";
    updateCaption();
    try { localStorage.setItem("altrun-lang", lang); } catch (e) { /* 隐私模式等: 不记住也能用 */ }
    document.dispatchEvent(new CustomEvent("altrun-lang", { detail: lang }));   // theme.js rebuilds the texts it can't show in both languages
  }

  var saved = null;
  try { saved = localStorage.getItem("altrun-lang"); } catch (e) { saved = null; }
  var preferred = saved || ((navigator.language || "").toLowerCase().indexOf("zh") === 0 ? "zh" : "en");

  document.getElementById("lang-toggle").addEventListener("click", function () {
    setLang(current() === "zh" ? "en" : "zh");
  });

  // 截图切换
  var shot = document.getElementById("shot");
  var tabs = document.querySelectorAll(".tabs button");
  var selected = "actions";
  function updateCaption() {
    var caption = document.getElementById("shot-caption"), text = captions[selected];
    if (caption) caption.textContent = text ? text[current() === "zh" ? 0 : 1] : "";
  }
  tabs.forEach(function (tab) {
    tab.addEventListener("click", function () {
      var key = tab.getAttribute("data-shot");
      if (!Object.prototype.hasOwnProperty.call(captions, key)) return;   // 只认上面列出的截图
      selected = key;
      shot.src = "images/" + captions[key][2];
      tabs.forEach(function (t) { t.setAttribute("aria-selected", t === tab ? "true" : "false"); });
      updateCaption();
    });
  });

  // 点图看大图 (主题、截图、首屏演示): 原图按窗口大小缩放显示; Esc、点图或点外面关闭
  var viewer = document.getElementById("viewer");                    // theme.html has none
  if (viewer && viewer.showModal) {
    var big = viewer.querySelector("img");
    var show = function (img) {
      big.src = img.currentSrc || img.src;
      big.alt = img.alt;
      viewer.showModal();
    };
    document.querySelectorAll(".themes img, #shot, .hero-shot img").forEach(function (img) {
      img.classList.add("zoomable");
      img.tabIndex = 0;
      img.setAttribute("role", "button");
      img.addEventListener("click", function () { show(img); });
      img.addEventListener("keydown", function (e) {
        if (e.key === "Enter" || e.key === " ") { e.preventDefault(); show(img); }
      });
    });
    viewer.addEventListener("click", function () { viewer.close(); });
  }

  // 复制命令
  document.querySelectorAll(".copy").forEach(function (button) {
    button.addEventListener("click", function () {
      var text = button.getAttribute("data-copy");
      var done = function () {
        var label = Array.prototype.slice.call(button.childNodes);           // 原来的中英文标签, 之后原样放回
        button.textContent = current() === "zh" ? "已复制" : "Copied";
        setTimeout(function () { button.replaceChildren.apply(button, label); }, 1500);
      };
      if (navigator.clipboard) navigator.clipboard.writeText(text).then(done, function () {});
    });
  });

  // 下载次数: 页面里是生成网站时的数字 (定时任务常晚几个小时), 打开时再向 GitHub API 要一次现在的; 算法同 site/build.py
  // release_downloads (正式版 + 测试版, 加上测试版说明里记下的被替换 zip 的次数). 不带 token 每个 IP 每小时 60 次, 所以 10 分钟内
  // 用 localStorage 里上次的结果; 读不到或比页面里的数字小 (只读到一部分等) 就保留页面里的
  var downloads = document.getElementById("downloads");                // theme.html has none
  if (downloads && window.fetch) {
    var shown = parseInt(downloads.textContent.replace(/\D/g, ""), 10) || 0;
    var showCount = function (total) {
      if (total > shown) downloads.textContent = total.toLocaleString("en-US");
    };
    var releaseDownloads = function (release) {
      var total = 0, counted = {}, asset;
      var mark = /<!--\s*altrun-test-downloads:\s*(\d+)(?:\s+counted:\s*([\d=,]*))?\s*-->/.exec(release.body || "");
      if (mark) {
        total = parseInt(mark[1], 10);
        (mark[2] || "").replace(/(\d+)=(\d+)/g, function (all, id, count) { counted[id] = parseInt(count, 10); });
      }
      (release.assets || []).forEach(function (a) {
        total += Math.max(a.download_count - (counted[a.id] || 0), 0);
      });
      return total;
    };
    var cached = null;
    try { cached = JSON.parse(localStorage.getItem("altrun-downloads") || "null"); } catch (e) { cached = null; }
    if (cached && typeof cached.total === "number" && Date.now() - cached.time < 10 * 60 * 1000) {
      showCount(cached.total);
    } else {
      var sum = 0;
      var page = function (n) {
        return fetch("https://api.github.com/repos/zhugecaomao/ALTRun/releases?per_page=100&page=" + n, { headers: { Accept: "application/vnd.github+json" } })
          .then(function (response) {
            if (!response.ok) throw new Error(response.status);
            return response.json();
          })
          .then(function (releases) {
            releases.forEach(function (r) { sum += releaseDownloads(r); });
            return releases.length < 100 ? sum : page(n + 1);
          });
      };
      page(1).then(function (total) {
        try { localStorage.setItem("altrun-downloads", JSON.stringify({ total: total, time: Date.now() })); } catch (e) { /* 不记住也能用 */ }
        showCount(total);
      }, function () { /* 没网、超出次数限制等: 保留生成网站时的数字 */ });
    }
  }

  setLang(preferred);
})();
