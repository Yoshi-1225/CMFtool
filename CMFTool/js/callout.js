/* CMF Tool — 標註分頁 */
(function () {
  var App = window.CMFApp;
  var cep = window.__adobe_cep__;
  var KEY = "cmfCalloutSettings";
  var STYLE_FIELDS = ["fontSize", "textColor", "fontName", "badge", "badgeColor", "badgeTextColor", "badgePadding",
    "badgeStrokeWidth", "badgeStrokeColor", "lineWidth", "lineColor", "endStyle", "noteEnd", "endSize", "styleName", "styleScale", "gap"];
  var FIELDS = ["sortMode", "autoSync"].concat(STYLE_FIELDS);
  var $ = function (id) { return document.getElementById(id); };

  // ---------- 與 ExtendScript 溝通 ----------
  function extensionPath() {
    if (!cep) return "";
    var p = decodeURI(cep.getSystemPath("extension"));
    return /^file:\/\/\/[A-Za-z]:/.test(p) ? p.replace("file:///", "") : p.replace("file://", "");
  }

  // JSON 物件 → ExtendScript 字串常值（U+2028/2029 在 ExtendScript 字串裡不合法）
  function q(obj) {
    return JSON.stringify(JSON.stringify(obj)).replace(/\u2028/g, "\\u2028").replace(/\u2029/g, "\\u2029");
  }

  function run(expr, cb, quiet) {
    if (!cep) { setStatus("請在 Illustrator 中開啟此面板", true); return; }
    cep.evalScript(expr, function (raw) {
      var r;
      try { r = JSON.parse(raw); } catch (e) { r = { ok: false, msg: "腳本錯誤：" + raw }; }
      if (!quiet && r.msg) setStatus(r.msg, !r.ok);
      if (cb) cb(r);
    });
  }

  function callHost(fn, obj, cb, quiet) {
    run("CMF." + fn + "(" + (obj ? q(obj) : "") + ")", cb, quiet);
  }

  function setStatus(msg, isError) { App.setStatus(msg, isError); }

  // ---------- 設定 ----------
  function readSettings() {
    var o = {};
    FIELDS.forEach(function (k) {
      var el = $(k);
      if (el.type === "checkbox") o[k] = el.checked;
      else if (App.isNum(el)) o[k] = parseFloat(el.value) || 0;
      else o[k] = el.value;
    });
    o.hostPath = extensionPath() + "/jsx/host.jsx";
    return o;
  }

  function applySettings(o) {
    FIELDS.forEach(function (k) {
      if (!o || o[k] === undefined) return;
      var el = $(k);
      if (el.type === "checkbox") el.checked = !!o[k];
      else if (el.tagName === "SELECT") App.setField(el, o[k]);     // 舊版存的選項可能已經沒有了
      else el.value = o[k];
    });
  }

  // 面板自己的設定沒有時（第一次開啟），沿用快捷鍵腳本用的設定檔
  function loadSettings(done) {
    var saved = null;
    try { saved = localStorage.getItem(KEY); } catch (e) {}
    if (saved || !cep) {
      try { applySettings(JSON.parse(saved || "{}")); } catch (e) {}
      done();
      return;
    }
    run("CMF.loadSettings()", function (r) {
      if (r && r.ok && r.settings) applySettings(r.settings);
      done();
    }, true);
  }

  function saveLocal() {
    try { localStorage.setItem(KEY, JSON.stringify(readSettings())); } catch (e) {}
  }

  var saveTimer = null;
  function saveSettings() {
    var o = readSettings();
    try { localStorage.setItem(KEY, JSON.stringify(o)); } catch (e) {}
    clearTimeout(saveTimer);
    saveTimer = setTimeout(function () { if (cep) callHost("saveSettings", o, null, true); }, 400);
  }

  // ---------- 樣式：常用的設定和標註的圖（js/stylebox.js） ----------
  // 圖照目前的樣式畫一個標註；點編號、圓圈、引線、端點「細節」就只列那個部位的設定，按住左右拖曳直接改大小：
  // 編號 = 字級、圓圈 = 內距、引線 = 線寬、端點 = 大小（繪圖樣式 = %）
  var PART_NAMES = { text: "編號", badge: "圓圈", line: "引線", end: "端點" };
  function partName(p) { return p === "text" && kind !== "number" ? "文字" : PART_NAMES[p]; }
  App.segment($("endStyle"));
  App.segment($("noteEnd"));

  function lum(hex) {
    var n = parseInt(String(hex).slice(1), 16) || 0;
    return (0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255;
  }
  // 編號的樣子：實心圓、空心圓（白底、有邊框）、只有數字
  function lookOf(o) {
    if (!o.badge) return "plain";
    return o.badgeStrokeWidth > 0 && lum(o.badgeColor) > 0.95 ? "ring" : "solid";
  }
  // 顏色用在引線、端點和編號；look 沒給 = 樣子不變，只換顏色
  function paintLook(c, look) {
    var o = readSettings(), v = look || lookOf(o);
    $("lineColor").value = c;
    if (look) $("badge").checked = v !== "plain";
    if (v === "plain") $("textColor").value = c;
    else if (v === "ring") {
      $("badgeColor").value = "#ffffff";
      $("badgeTextColor").value = $("badgeStrokeColor").value = c;
      if (!(o.badgeStrokeWidth > 0)) $("badgeStrokeWidth").value = o.lineWidth || 0.75;
    } else {
      $("badgeColor").value = c;
      $("badgeTextColor").value = lum(c) > 0.62 ? "#000000" : "#ffffff";
      if (look) $("badgeStrokeWidth").value = 0;
    }
  }
  $("lookSeg").addEventListener("click", function (e) {
    var b = e.target.closest("button"), o = readSettings();
    if (!b || b.getAttribute("data-v") === lookOf(o)) return;
    paintLook(o.lineColor, b.getAttribute("data-v"));
    styleChanged();
  });

  function num0(id) { return parseFloat($(id).value) || 0; }
  var box = App.styleBox({
    svg: $("preview"), more: $("styleMore"), name: partName,
    size: { input: $("mainSize"), main: $("fontSize"), ratio: {
      badgePadding: 0.4, lineWidth: 0.075, endSize: 0.35, gap: 0.2, styleScale: null,
      badgeStrokeWidth: function () { return num0("badgeStrokeWidth") ? 0.075 : 0; }        // 沒有邊框的維持沒有
    } },
    reset: $("btnReset"),
    color: { input: $("mainColor"), main: $("lineColor"), set: function (c) { paintLook(c); } }
  });

  // 不是在欄位裡改的（按鈕）：畫面、存檔、自動套用一起做
  function styleChanged() {
    renderPreview();
    saveSettings();
    scheduleSync();
  }

  // 顏色欄位外面包著滴管按鈕的框（見「取色」）
  function boxOf(id) {
    var el = $(id);
    return el.parentNode && el.parentNode.classList.contains("colorbox") ? el.parentNode : el;
  }

  function clamp(v, lo, hi) { return isFinite(v) ? Math.max(lo, Math.min(hi, v)) : lo; }

  function renderPreview() {
    var o = readSettings(), note = kind === "note";
    if (note) o.endStyle = o.noteEnd;
    $("badgeRows").classList.toggle("hidden", !o.badge || kind !== "number");
    $("noteEndRow").classList.toggle("hidden", !note);
    $("endRow").classList.toggle("hidden", note);
    Array.prototype.forEach.call(document.querySelectorAll("#page-callout .for-number"), function (el) { el.classList.toggle("hidden", kind !== "number"); });
    $("styleRow").classList.toggle("hidden", o.endStyle !== "style");
    $("badgeStrokeColor").disabled = !(o.badgeStrokeWidth > 0);
    // 編號的顏色：有圓圈底時是圓圈裡的數字顏色
    boxOf("textColor").classList.toggle("hidden", !!o.badge);
    boxOf("badgeTextColor").classList.toggle("hidden", !o.badge);
    $("preview").innerHTML = figure(o);
    App.markSeg($("lookSeg"), lookOf(o));
    $("endSize").disabled = o.endStyle === "none" || o.endStyle === "style";
    box.sync();
  }

  function figure(o) {
    var K = 1.6, out = [];
    var lw = clamp(o.lineWidth * K, 0.8, 6), es = clamp(o.endSize * K, 3, 16), fs = clamp(o.fontSize * K, 9, 28);
    var gap = clamp(o.gap * K, 0, 14), pad = clamp(o.badgePadding * K, 0, 10);
    var bsw = o.badgeStrokeWidth > 0 ? clamp(o.badgeStrokeWidth * K, 0.75, 4) : 0;
    // 編號端在右上 → (轉折) → 目標點（落在左下角的產品上）；最大的圓圈也放得下
    var pts = [[152, 36], [118, 36], [80, 72]];
    var S = pts[0], S1 = pts[1], E = pts[pts.length - 1], E1 = pts[pts.length - 2];
    // 拖曳改哪個欄位：[欄位 id, 顯示的名稱, 單位]；沒有圓圈底、端點是「無」時不能拖
    var size = {
      text: ["mainSize", "文字大小", "pt"],
      badge: o.badge ? ["badgePadding", "圓圈內距", "pt"] : null,
      line: ["lineWidth", "線寬", "pt"],
      end: o.endStyle === "style" ? ["styleScale", "繪圖樣式", "%"] : o.endStyle === "none" ? null : ["endSize", "端點大小", "pt"]
    };
    var group = function (name, body) {
      var z = size[name];
      return '<g data-part="' + name + '" tabindex="0" role="button" aria-label="' + partName(name) + '的設定"' +
        (z ? ' data-scrub-for="' + z[0] + '" data-scrub-label="' + z[1] + '" data-scrub-unit="' + z[2] + '"' : "") +
        ">" + body + "</g>";
    };
    var xy = function (p) { return p[0].toFixed(2) + "," + p[1].toFixed(2); };

    out.push('<rect class="prod" x="14" y="48" width="98" height="80" rx="18"/><circle class="prod" cx="38" cy="72" r="11"/><circle class="prod" cx="38" cy="72" r="5"/>');

    // 引線（箭頭時線縮到箭頭底部，跟 host.jsx 一樣）
    var ux = E[0] - E1[0], uy = E[1] - E1[1], L = Math.sqrt(ux * ux + uy * uy) || 1;
    ux /= L; uy /= L;
    var tip = o.endStyle === "arrow" ? [E[0] - ux * es * 1.6, E[1] - uy * es * 1.6] : E;
    var full = pts.map(xy).join(" "), drawn = pts.slice(0, -1).concat([tip]).map(xy).join(" ");
    out.push(group("line",
      '<polyline class="hl glow" points="' + full + '" style="stroke-width:' + (lw + 7) + 'px"/>' +   // style：蓋過 css 的 .hl 線寬
      '<polyline points="' + drawn + '" fill="none" stroke="' + o.lineColor + '" stroke-width="' + lw + '" stroke-linejoin="round"/>' +
      '<polyline class="hit" points="' + full + '" stroke-width="14"/>'));

    // 端點
    var mark, len = es * 1.6, B = [E[0] - ux * len, E[1] - uy * len];
    if (o.endStyle === "arrow") {
      var hw = es * 0.5;
      mark = '<path d="M' + xy(E) + "L" + xy([B[0] - uy * hw, B[1] + ux * hw]) + "L" + xy([B[0] + uy * hw, B[1] - ux * hw]) + 'Z" fill="' + o.lineColor + '"/>';
    } else if (o.endStyle === "dot") {
      mark = '<circle cx="' + E[0] + '" cy="' + E[1] + '" r="' + es / 2 + '" fill="' + o.lineColor + '"/>';
    } else if (o.endStyle === "style") {
      // 繪圖樣式：實際的樣子看不到，用開放箭頭代表
      var ow = es * 0.6;
      mark = '<polyline points="' + xy([B[0] - uy * ow, B[1] + ux * ow]) + " " + xy(E) + " " + xy([B[0] + uy * ow, B[1] - ux * ow]) +
        '" fill="none" stroke="' + o.lineColor + '" stroke-width="' + lw + '" stroke-linejoin="round" stroke-linecap="round"/>';
    } else {
      mark = '<circle class="ghost" cx="' + E[0] + '" cy="' + E[1] + '" r="4"/>';
    }
    var er = Math.max(es * 1.2, 7) + 3;
    out.push(group("end", '<circle class="hl" cx="' + E[0] + '" cy="' + E[1] + '" r="' + er + '"/>' + mark +
      '<circle class="hit" cx="' + E[0] + '" cy="' + E[1] + '" r="' + Math.max(er, 12) + '"/>'));

    var pf = previewFont(o);
    var font = pf.family + '" font-weight="' + pf.weight + '" font-style="' + (pf.italic ? "italic" : "normal");

    // 色號、說明：色塊和文字（host.jsx 的 buildMark）
    if (kind !== "number") {
      var chip = kind === "swatch" ? fs : 0, x0 = S[0] + gap, words = chip ? "Black" : "說明", w = chip ? fs * 2.6 : fs * 2.1, tx = x0 + (chip ? chip * 1.4 : 0);
      var area = 'x="' + (x0 - 3).toFixed(2) + '" y="' + (S[1] - fs * 0.65).toFixed(2) + '" width="' + (tx - x0 + w + 6).toFixed(2) + '" height="' + (fs * 1.3).toFixed(2) + '"';
      out.push(group("text", '<rect class="hl" ' + area + ' rx="2"/>' +
        (chip ? '<rect x="' + x0.toFixed(2) + '" y="' + (S[1] - chip / 2).toFixed(2) + '" width="' + chip + '" height="' + chip + '" fill="#080404"/>' : "") +
        '<text x="' + tx.toFixed(2) + '" y="' + S[1] + '" fill="' + (o.badge ? o.lineColor : o.textColor) + '" font-size="' + fs +
        '" font-family="' + font + '" dominant-baseline="central">' + words + '</text><rect class="hit" ' + area + "/>"));
      return out.join("");
    }

    // 編號：沿線的第一段往外推（跟 host.jsx 的 buildCallout 一樣）
    var dx = S[0] - S1[0], dy = S[1] - S1[1], dl = Math.sqrt(dx * dx + dy * dy) || 1;
    dx /= dl; dy /= dl;
    var tw = fs * 0.3, th = fs * 0.36, R = Math.max(tw, th) + pad, C;
    if (o.badge) {
      C = [S[0] + dx * (gap + R + bsw / 2), S[1] + dy * (gap + R + bsw / 2)];
    } else {
      var ext = Math.min(Math.abs(dx) > 0.001 ? tw / Math.abs(dx) : 1e9, Math.abs(dy) > 0.001 ? th / Math.abs(dy) : 1e9);
      C = [S[0] + dx * (gap + ext), S[1] + dy * (gap + ext)];
    }
    var cx = C[0].toFixed(2), cy = C[1].toFixed(2);
    var rr = o.badge ? R + bsw / 2 : Math.max(tw, th) + 5;   // 圓圈（沒有圓圈底時是虛線圈）的外緣
    out.push(group("badge", '<circle class="hl" cx="' + cx + '" cy="' + cy + '" r="' + (rr + 3) + '"/>' +
      (o.badge
        ? '<circle cx="' + cx + '" cy="' + cy + '" r="' + R + '" fill="' + o.badgeColor + '"' +
          (bsw ? ' stroke="' + o.badgeStrokeColor + '" stroke-width="' + bsw + '"' : "") + "/>"
        : '<circle class="ghost" cx="' + cx + '" cy="' + cy + '" r="' + rr + '"/>') +
      '<circle class="hit" cx="' + cx + '" cy="' + cy + '" r="' + (rr + 6) + '"/>'));

    var box = 'x="' + (C[0] - tw - 2).toFixed(2) + '" y="' + (C[1] - th - 2).toFixed(2) + '" width="' + (tw * 2 + 4).toFixed(2) +
      '" height="' + (th * 2 + 4).toFixed(2) + '"';
    out.push(group("text", '<rect class="hl" ' + box + ' rx="2"/>' +
      '<text x="' + cx + '" y="' + cy + '" fill="' + (o.badge ? o.badgeTextColor : o.textColor) + '" font-size="' + fs +
      '" font-family="' + font + '" text-anchor="middle" dominant-baseline="central">3</text>' +
      '<rect class="hit" ' + box + "/>"));
    return out.join("");
  }

  // ---------- 字體選單 ----------
  // fonts：{ 家族: [[字重, PostScript 名稱], ...] }，快取在 localStorage，避免每次開面板都掃描
  var FONT_KEY = "cmfCalloutFonts";
  var fonts = {}, fontIndex = {}; // fontIndex：PostScript 名稱 → [家族, 字重]

  function setFontData(list) {
    fonts = {}; fontIndex = {};
    list.forEach(function (f) {
      if (!fonts[f[0]]) fonts[f[0]] = [];
      fonts[f[0]].push([f[1], f[2]]);
      fontIndex[f[2]] = [f[0], f[1]];
    });
    var fam = $("fontFamily");
    var families = Object.keys(fonts).sort(function (a, b) { return a.localeCompare(b); });
    var html = '<option value="">預設字體</option>';
    families.forEach(function (name) {
      html += '<option value="' + name.replace(/"/g, "&quot;") + '">' + name.replace(/</g, "&lt;") + '</option>';
    });
    fam.innerHTML = html;
    syncFontSelects();
    App.fontList = list;      // 尺寸分頁共用字體清單
    App.emit("fonts", list);
  }

  // 依目前的 PostScript 名稱，把兩個選單切到對應位置
  function syncFontSelects() {
    var hit = fontIndex[$("fontName").value];
    $("fontFamily").value = hit ? hit[0] : "";
    fillStyles(hit ? hit[1] : null);
  }

  function fillStyles(selected) {
    var fam = $("fontFamily").value, st = $("fontStyle");
    var styles = fonts[fam] || [];
    st.disabled = !styles.length;
    st.innerHTML = styles.map(function (s) {
      return '<option value="' + s[1].replace(/"/g, "&quot;") + '">' + s[0].replace(/</g, "&lt;") + '</option>';
    }).join("");
    if (!styles.length) return;
    var pick = null;
    styles.forEach(function (s) { if (s[0] === selected) pick = s[1]; });
    if (!pick) {
      // 換家族時，優先選一般字重
      styles.forEach(function (s) { if (!pick && /^(regular|roman|book|normal|w3|medium)$/i.test(s[0])) pick = s[1]; });
    }
    st.value = pick || styles[0][1];
  }

  function setFontName(name) {
    var el = $("fontName");
    if (el.value === name) return;
    el.value = name;
    el.dispatchEvent(new Event("change"));
  }

  function loadFonts(force) {
    if (!force) {
      try {
        var cached = JSON.parse(localStorage.getItem(FONT_KEY) || "null");
        if (cached && cached.length) { setFontData(cached); return; }
      } catch (e) {}
    }
    if (!cep) return;
    setStatus("讀取字體清單中…");
    run("CMF.listFonts()", function (r) {
      if (!r.ok || !r.fonts) return;
      try { localStorage.setItem(FONT_KEY, JSON.stringify(r.fonts)); } catch (e) {}
      setFontData(r.fonts);
    });
  }

  $("fontFamily").addEventListener("change", function () {
    fillStyles(null);
    setFontName($("fontFamily").value ? $("fontStyle").value : "");
  });
  $("fontStyle").addEventListener("change", function () { setFontName($("fontStyle").value); });
  $("btnFonts").addEventListener("click", function () { loadFonts(true); });
  App.reloadFonts = function () { loadFonts(true); };

  // 預覽用：PostScript 名稱 → CSS 字體設定（尺寸分頁的圖也用）
  function previewFont(o) { return App.previewFont(o.fontName); }
  App.previewFont = function (name) {
    var hit = fontIndex[name];
    if (!hit) return { family: "sans-serif", weight: 400, italic: false };
    var st = hit[1];
    var weight = /thin|hairline|w1/i.test(st) ? 200 : /extralight|ultralight|light|w2|w3/i.test(st) ? 300
      : /semibold|demibold|w6/i.test(st) ? 600 : /extrabold|ultrabold|heavy|black|w8|w9/i.test(st) ? 800
      : /bold|w7/i.test(st) ? 700 : /medium|w5/i.test(st) ? 500 : 400;
    return { family: "'" + hit[0].replace(/'/g, "") + "', sans-serif", weight: weight, italic: /italic|oblique/i.test(st) };
  };

  // ---------- 取色 ----------
  // 每個顏色欄位旁加一個滴管按鈕：按下後點畫布上的物件，取它的顏色
  var DROPPER = '<svg viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><path d="M13.7 2.3a2 2 0 0 0-2.8 0L9.2 4 8.5 3.3 7.1 4.7l.7.7-5.1 5.1-.5 2.4-.9.9 1.4 1.4.9-.9 2.4-.5 5.1-5.1.7.7 1.4-1.4-.7-.7 1.7-1.7a2 2 0 0 0 0-2.8zM5.1 12.3l-1.3.3.3-1.3 5.1-5.1 1 1z"/></svg>';
  var STROKE_FIRST = { lineColor: true, badgeStrokeColor: true, dimLineColor: true };
  var picking = null, pickTimer = null, pickBusy = false, pickStart = 0;

  // 之後才產生的顏色欄位（表格分頁的零件清單）也用；欄位要有 id
  App.addPicker = function (input) {
    var box = document.createElement("span");
    box.className = "colorbox";
    input.parentNode.insertBefore(box, input);
    box.appendChild(input);
    var btn = document.createElement("button");
    btn.className = "pick";
    btn.type = "button";
    btn.title = "從畫布上的物件取色";
    btn.innerHTML = DROPPER;
    btn.addEventListener("click", function () {
      if (picking === input.id) { stopPick("已取消取色"); return; }
      startPick(input.id, btn);
    });
    box.appendChild(btn);
    // 顏色欄位停用時，滴管也停用
    new MutationObserver(function () { btn.disabled = input.disabled; })
      .observe(input, { attributes: true, attributeFilter: ["disabled"] });
  };
  Array.prototype.forEach.call(document.querySelectorAll('input[type=color]'), App.addPicker);

  function startPick(id, btn) {
    if (!cep) { setStatus("請在 Illustrator 中開啟此面板", true); return; }
    if (adding) stopAdd(true);
    if (picking) stopPick();
    callHost("beginPick", null, function (r) {
      if (!r.ok) return;
      picking = id;
      App.picking = true;
      pickStart = Date.now();
      btn.classList.add("active");
      setStatus("點一下畫布上要取色的物件（再按一次滴管或 Esc 取消）");
      pickTimer = setInterval(pollPick, 150);
    });
  }

  function stopPick(msg, isError) {
    clearInterval(pickTimer);
    pickTimer = null;
    picking = null;
    App.picking = false;
    Array.prototype.forEach.call(document.querySelectorAll(".pick.active"), function (b) { b.classList.remove("active"); });
    if (cep) cep.evalScript("CMF.endPick()", function () {});
    if (msg) setStatus(msg, isError);
  }

  function pollPick() {
    if (!picking || pickBusy) return;
    if (Date.now() - pickStart > 20000) { stopPick("取色逾時，已取消"); return; }
    pickBusy = true;
    var id = picking;
    run("CMF.pollPick(" + q({ prefer: STROKE_FIRST[id] ? "stroke" : "fill" }) + ")", function (r) {
      pickBusy = false;
      if (picking !== id || !r || r.state !== "done") return;
      if (r.ok && r.hex) {
        var input = $(id);
        stopPick(r.msg);
        if (!input) return;
        input.value = r.hex;
        input.dispatchEvent(new Event("input"));
        input.dispatchEvent(new Event("change"));
        if (id === "swColor") otherPicked(r);
        return;
      }
      stopPick(r.msg, !r.ok);
    }, true);
  }

  // ---------- 零件清單 ----------
  // 跟表格分頁是同一份（js/cmftable.js 的 App.table）：排第幾列就是幾號，圓圈實心 = 圖上已經標了。
  // 點還沒標的零件就開始畫它的標註，點標過的就移過去。還沒有 CMF 表時，列出圖上的標註編號。
  // 沒有 CMF 表、但有指定 Excel 的 CMF 清單時，每個編號選擇對應的物件（xl）
  var xl = null, renaming = 0;      // xl：{ list: Excel 的 CMF 清單, keys: { 編號: 物件 } }；renaming：正在改名稱的編號

  function parts() { return App.table ? App.table.state() : { table: false, rows: [], gaps: false }; }
  function partAt(n) { return parts().rows.filter(function (r) { return r.n === n; })[0] || null; }
  function partLabel(r) { return r.n + (r.name ? " " + r.name : ""); }

  // ---------- 要標哪一種：編號、色號、說明 ----------
  var KIND_KEY = "cmftool:kind", kind = "number";
  try { kind = localStorage.getItem(KIND_KEY) || kind; } catch (e) {}
  if (!/^(number|swatch|note)$/.test(kind)) kind = "number";

  function setKind(k) {
    if (k === kind) return;
    if (adding) stopAdd(false);
    kind = k;
    try { localStorage.setItem(KIND_KEY, k); } catch (e) {}
    App.markSeg($("kindSeg"), kind);
    renderPreview();
    renderParts();
  }
  $("kindSeg").addEventListener("click", function (e) {
    var b = e.target.closest("button");
    if (b) setKind(b.getAttribute("data-v"));
  });

  // ---------- 色號 ----------
  // 清單 = 表格裡用到的顏色（一樣的只列一次），加上圖上標了、表格沒有的。marks：圖上的 [{ text, hex, spot, count }]
  // other：下面那一列填的其他顏色，標好就清掉。sw：正在標的顏色
  var marks = [], other = null, sw = null;

  function sameHex(a, b) {
    if (a === b) return true;
    if (a === "none" || b === "none") return false;
    return [1, 3, 5].every(function (i) { return Math.abs(parseInt(a.substr(i, 2), 16) - parseInt(b.substr(i, 2), 16)) <= 3; });
  }
  function sameColor(a, b) { return a.text === b.text && sameHex(a.hex, b.hex); }
  function findColor(list, c) { return list.filter(function (x) { return sameColor(x, c); })[0]; }
  function trim(s) { return String(s || "").replace(/\s+/g, " ").replace(/^ | $/g, ""); }

  function colors() {
    var out = [];
    parts().rows.forEach(function (r) {
      var c = { text: trim(r.color) || String(r.hex || "").toUpperCase(), hex: r.hex || "none", spot: "", count: 0, used: [] };
      if (!c.text) return;
      var hit = findColor(out, c);
      if (!hit) out.push(hit = c);
      hit.used.push(partLabel(r));
    });
    marks.forEach(function (m) {
      var hit = findColor(out, m);
      if (hit) { hit.count += m.count; hit.spot = m.spot; } else out.push({ text: m.text, hex: m.hex, spot: m.spot, count: m.count, used: [] });
    });
    return out;
  }
  // 按「新增色號」標哪一個：下面填的 → 還沒標的 → 第一個
  function nextColor() {
    var list = colors();
    return other || list.filter(function (c) { return !c.count; })[0] || list[0] || null;
  }

  function otherChanged(spot) {
    var text = trim($("swText").value);
    other = text ? { text: text, hex: $("swColor").value, spot: spot || "" } : null;
    renderAddButton();
  }
  // 滴管取到顏色：帶入色票名稱，沒有就用色碼
  function otherPicked(r) {
    $("swText").value = r.spot || r.hex.toUpperCase();
    otherChanged(r.spot);
  }
  $("swText").addEventListener("input", function () { otherChanged(other && other.spot); });
  $("swText").addEventListener("keydown", function (e) {
    if (e.key === "Enter" && !e.isComposing && e.keyCode !== 229 && other) { $("swText").blur(); startAdd(); }
  });
  $("swColor").addEventListener("input", function () {
    if (!trim($("swText").value) || /^#[0-9A-F]{6}$/.test($("swText").value)) $("swText").value = $("swColor").value.toUpperCase();
    otherChanged();
  });

  function renderColors(box) {
    var list = colors();
    if (!list.length) box.innerHTML = '<div class="empty">表格還沒有顏色，用下面的滴管吸取</div>';
    list.forEach(function (c) {
      var row = document.createElement("div"), chip = span("tsw" + (c.hex === "none" ? " none" : ""));
      row.className = "numrow color" + (adding && sw && sameColor(sw, c) ? " is-target" : "");
      row.title = (adding ? "接下來標這個顏色" : c.count ? "點一下選取並移到這個色號" : "點一下，到圖上標這個顏色") + (c.used.length ? "\n" + c.used.join("、") : "");
      if (c.hex !== "none") chip.style.background = c.hex;
      row.appendChild(chip);
      row.appendChild(span("part", c.text));
      row.appendChild(span("count", c.count ? "已標 " + c.count : "未標"));
      if (!adding && c.count) {
        var acts = span("acts");
        acts.appendChild(rowButton(PLUS, "再標一處：同一個顏色", function () { startAdd(0, true, c); }));
        row.appendChild(acts);
      }
      row.addEventListener("click", function () {
        if (adding) { sw = c; once = false; renderParts(); setStatus(addTip()); }
        else if (c.count) callHost("selectSwatch", { text: c.text, hex: c.hex, page: App.table.page() });
        else startAdd(0, false, c);
      });
      box.appendChild(row);
    });
  }

  // 選了兩個以上的標註（js/cmftable.js 每秒看一次）
  App.on("labels", function (n) { $("alignRow").hidden = !(n > 1) || adding; });
  $("btnAlignRow").addEventListener("click", function () { callHost("alignLabels", { dir: "row" }); });
  $("btnAlignCol").addEventListener("click", function () { callHost("alignLabels", { dir: "col" }); });

  // o.peek：使用者還在畫布上（見 js/cmftable.js 的 load）
  function refreshTable(o) {
    var peek = !!(o && o.peek);
    if (!cep || !App.table) return;       // js/cmftable.js 還沒載入：它載入好會再叫一次
    if (refreshing) { refreshAgain = true; return; }
    refreshing = true;
    run("CMF.listNumbers()", function (r) {
      var info = App.excel ? App.excel.cmfInfo() : Promise.resolve(null);
      Promise.all([info, App.table.load(peek)]).then(function (res) {
        var keys = {};
        ((r && r.page) || []).forEach(function (it) { keys[it.num] = it.key; });
        marks = (r && r.marks) || [];
        xl = res[0] && !parts().table ? { list: res[0], keys: keys } : null;
        renderParts();
        if (App.excel) App.excel.numbersChanged(r);
      }).catch(function () { xl = null; renderParts(); }).then(function () {
        refreshing = false;
        if (refreshAgain) { refreshAgain = false; refreshTable(); }
      });
    }, true);
  }
  var refreshing = false, refreshAgain = false;

  function option(value, text, selected) {
    var o = document.createElement("option");
    o.value = value;
    o.textContent = text;
    o.selected = !!selected;
    return o;
  }

  function span(cls, text) {
    var e = document.createElement("span");
    e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }

  function rowButton(svg, title, fn) {
    var b = document.createElement("button");
    b.type = "button";
    b.className = "icon-btn";
    b.innerHTML = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + svg + "</svg>";
    b.title = title;
    b.setAttribute("aria-label", title.split("：")[0]);
    b.addEventListener("click", function (e) { e.stopPropagation(); fn(); });
    return b;
  }
  var PLUS = '<path d="M8 3.5v9M3.5 8h9"/>', PEN = '<path d="M10.8 3.2l2 2L6 12l-2.6.6L4 10z"/>';

  function renderMeta(st) {
    $("tableInfo").textContent = xl && xl.list.error || "";
    $("btnLinkExcel").hidden = !!(xl || st.table);
    $("btnGaps").hidden = !st.gaps;
    $("partsMore").hidden = kind !== "number" || !(st.gaps || !(xl || st.table) || (xl && xl.list.error));
  }

  function renderParts() {
    if (App.dragging) return;             // 放開後補畫
    var st = parts(), box = $("numTable"), active = document.activeElement;
    renderMeta(st);
    renderAddButton();
    // 正在改名稱、選物件時不重畫，避免打字被打斷
    if (box.contains(active) && (active.tagName === "INPUT" || active.tagName === "SELECT")) return;
    renaming = 0;
    var top = box.scrollTop;
    box.innerHTML = "";
    box.hidden = kind === "note";
    $("noteText").hidden = kind !== "note";
    $("otherRow").hidden = kind !== "swatch";
    $("sortRow").hidden = kind !== "number";
    if (kind === "swatch") renderColors(box);
    if (kind !== "number") { box.scrollTop = top; return; }
    if (!st.rows.length) {
      box.innerHTML = '<div class="empty">還沒有標註</div>';
      return;
    }
    st.rows.forEach(function (r) { box.appendChild(partRow(r, st, box)); });
    box.scrollTop = top;
  }

  function partRow(r, st, box) {
    var row = document.createElement("div"), current = adding && target && target.n === r.n;
    row.className = "numrow" + (current ? " is-target" : "");
    row.setAttribute("data-n", r.n);
    row.title = adding ? "接下來標這個零件" : r.count ? "點一下選取並移到這個標註" : "點一下，到圖上畫這個零件的標註";

    var grip = span("grip");
    grip.innerHTML = '<svg viewBox="0 0 10 16" fill="currentColor" aria-hidden="true"><circle cx="3" cy="4" r="1.1"/><circle cx="7" cy="4" r="1.1"/><circle cx="3" cy="8" r="1.1"/><circle cx="7" cy="8" r="1.1"/><circle cx="3" cy="12" r="1.1"/><circle cx="7" cy="12" r="1.1"/></svg>';
    grip.title = "拖曳換順序：編號跟著換";
    grip.addEventListener("pointerdown", function (e) { if (!adding) App.dragRow(e, row, box, ".numrow", App.table.move); });
    grip.addEventListener("click", function (e) { e.stopPropagation(); });
    row.appendChild(grip);
    row.appendChild(span("nbadge" + (r.count ? " on" : ""), r.n));

    if (xl) row.appendChild(linkSelect(r, row));
    else {
      if (st.table) {
        var chip = span("tsw" + (r.hex ? "" : " none"));
        chip.style.background = r.hex || "";
        row.appendChild(chip);
      }
      row.appendChild(span("part" + (r.name ? "" : " is-empty"), r.name || (st.table ? "未填名稱" : "")));
    }

    row.appendChild(span("count", r.count > 1 ? "×" + r.count : st.table && !r.count ? "未標" : ""));
    if (!adding) {
      var acts = span("acts");
      if (st.table) acts.appendChild(rowButton(PEN, "改名稱", function () { rename(r.n); }));
      if (r.count) acts.appendChild(rowButton(PLUS, "再標一處：同一個零件，編號一樣", function () { startAdd(r.n, true); }));
      row.appendChild(acts);
    }
    row.addEventListener("click", function () {
      if (adding) { target = { n: r.n, once: false }; renderParts(); setStatus(addTip()); }
      else if (r.count) callHost("selectNumber", { num: r.n, center: true, page: App.table.page() });
      else startAdd(r.n);
    });
    return row;
  }

  // 改名稱：跟表格的 Name 欄是同一個。Enter 接著改下一個；離開欄位才寫進表格，避免 Illustrator 搶走鍵盤焦點
  function rename(n) {
    var r = partAt(n), row = $("numTable").querySelector('.numrow[data-n="' + n + '"]');
    if (!r || !row) return;
    var old = row.querySelector(".part"), input = document.createElement("input");
    renaming = n;
    input.type = "text";
    input.className = "part";
    input.value = r.name;
    input.placeholder = "零件名稱";
    input.setAttribute("spellcheck", "false");
    input.setAttribute("aria-label", "編號 " + n + " 的零件名稱");
    var cancel = false;
    input.addEventListener("click", function (e) { e.stopPropagation(); });
    input.addEventListener("keydown", function (e) {
      if (e.key === "Enter" && !e.isComposing && e.keyCode !== 229) {
        var st = parts().rows, i = st.map(function (x) { return x.n; }).indexOf(n);
        if (i + 1 < st.length) rename(st[i + 1].n); else input.blur();
      }
      if (e.key === "Escape") { cancel = true; input.blur(); }
    });
    input.addEventListener("blur", function () {
      if (!cancel && input.value !== r.name) App.table.setName(n, input.value);
      var name = cancel ? r.name : input.value.trim();
      var s = span("part" + (name ? "" : " is-empty"), name || "未填名稱");
      if (renaming === n) renaming = 0;
      // 晚一步才換掉：馬上拿掉欄位的話，「離開欄位就寫進表格」（focusout）收不到
      setTimeout(function () {
        if (input.parentNode) input.parentNode.replaceChild(s, input);
        if (!renaming) renderParts();
      }, 0);
    });
    row.replaceChild(input, old);
    input.focus();
    input.select();
  }

  // Excel 的 CMF 清單：這個編號對應哪個物件
  function linkSelect(r, row) {
    var sel = document.createElement("select"), key = xl.keys[r.n] || "", names = xl.list.names || [], owner = {}, known = false;
    Object.keys(xl.keys).forEach(function (n) { if (xl.keys[n] && owner[xl.keys[n]] === undefined) owner[xl.keys[n]] = +n; });
    sel.setAttribute("aria-label", "編號 " + r.n + " 對應的物件");
    sel.appendChild(option("", "—", !key));
    names.forEach(function (n) {
      if (n.name === key) known = true;
      var other = owner[n.name] !== undefined && owner[n.name] !== r.n ? "（" + owner[n.name] + "）" : "";
      sel.appendChild(option(n.name, n.name + other, n.name === key));
    });
    if (key && !known) {
      sel.appendChild(option(key, key + "（清單中沒有）", true));
      row.classList.add("is-missing");
    }
    sel.disabled = !!xl.list.error;
    sel.classList.toggle("is-empty", !key);
    sel.title = key || "選擇對應的物件";
    sel.addEventListener("click", function (e) { e.stopPropagation(); });
    sel.addEventListener("change", function () {
      callHost("setLink", { num: r.n, key: sel.value, page: App.table.page() }, function () {
        sel.blur();
        setTimeout(refreshTable, 0);
      });
    });
    return sel;
  }

  // ---------- 互動新增 ----------
  // target：正在標的零件 { n, once: 標完這個就結束 }；null = 還沒有 CMF 表，編號由 Illustrator 端接下去
  var target = null;

  // 下一個要標的：after 後面第一個還沒標的，沒有就從頭找；全部標了 = 新的零件（fresh）
  function nextTarget(after) {
    var st = parts();
    if (!st.table) return null;
    var free = st.rows.filter(function (r) { return !r.count; });
    var hit = free.filter(function (r) { return r.n > (after || 0); })[0] || free[0];
    if (hit) return { n: hit.n };
    return { n: st.rows.reduce(function (m, r) { return Math.max(m, r.n); }, 0) + 1, fresh: true };
  }

  function targetLabel(t) { return t.fresh ? "新零件 " + t.n : partLabel(partAt(t.n) || t); }

  function addTip() {
    var tip = "左鍵一直點下去，" + (keys ? "右鍵、Enter 或 Esc 完成" : "按「完成這條線」完成");
    if (kind === "swatch") return sw.text + "：" + tip + "；只點一下 = 不要引線";
    if (kind === "note") return tip + (noteText() ? "；只點一下 = 不要引線" : "");
    return target ? targetLabel(target) + "：" + tip : tip;
  }

  function addSettings() {
    var o = readSettings();
    if (target) o.target = target.n;
    if (kind !== "number") o.kind = kind;
    if (kind === "swatch" && sw) { o.swText = sw.text; o.swHex = sw.hex; o.swSpot = sw.spot || ""; }
    if (kind === "note") o.noteText = noteText();
    return o;
  }

  function noteText() { return $("noteText").value.trim(); }
  $("noteText").addEventListener("input", renderAddButton);

  function addLabel() {
    if (kind === "note") return noteText() ? "新增說明" : "新增箭頭";
    if (kind === "swatch") { var c = nextColor(); return "新增色號" + (c ? "：" + c.text : ""); }
    var t = nextTarget();
    return "新增標註" + (t ? "：" + targetLabel(t) : "");
  }
  function renderAddButton() {
    $("btnAdd").textContent = adding ? "結束新增" : addLabel();
    $("btnAdd").classList.toggle("active", adding);
  }

  // 色號、說明畫好一個：換下一個還沒標的顏色；有文字的說明標一個就結束，箭頭可以一直畫
  function advanceMark(r) {
    if (kind === "note") {
      if (noteText()) { $("noteText").value = ""; return false; }
      setStatus(r.msg + "，繼續畫下一個" + (keys ? "；再按一次 Esc 結束" : ""));
      return true;
    }
    var hit = findColor(marks, sw);
    if (hit) hit.count++; else marks.push({ text: sw.text, hex: sw.hex, spot: sw.spot || "", count: 1 });
    if (other && sameColor(other, sw)) { other = null; $("swText").value = ""; return false; }
    if (once || r.page !== App.table.page()) return false;
    sw = colors().filter(function (c) { return !c.count; })[0];
    if (!sw) return false;
    renderParts();
    setStatus(r.msg + "，接著標 " + sw.text + (keys ? "；再按一次 Esc 結束" : ""));
    return true;
  }

  // 畫好一條：記下來，換下一個。回傳還要不要繼續
  function advance(r) {
    if (kind !== "number") return advanceMark(r);
    var was = target, n = r.next - 1;
    if (r.elsewhere) was = null;
    else App.table.added(n);
    if (was && was.once) return false;
    target = nextTarget(n);
    renderParts();
    if (was && !was.fresh && target && target.fresh) {
      setStatus(r.msg + "，零件都標好了");
      return null;
    }
    setStatus(r.msg + (target ? "，接著標 " + targetLabel(target) : "，繼續畫下一條") + (keys ? "；再按一次 Esc 結束" : ""));
    return true;
  }

  // 右鍵、Enter、Esc（js/endkeys.js）在工作區按得到時不用按鈕
  var keys = false;
  function updateFinishButton() { $("btnFinish").classList.toggle("hidden", !adding || keys); }

  // 完成正在畫的線：停在最後點的那一點，換下一個。沒有在畫、只點了一下 = 結束新增
  var finishing = false;
  function finishLine() {
    if (!adding || finishing) return;
    finishing = true;
    run("CMF.finishFree(" + q(addSettings()) + "," + App.table.page() + ")", function (r) {
      finishing = false;
      if (!adding) return;
      if (!r.ok || r.state !== "done") { stopAdd(false); return; }
      idleSince = Date.now();
      afterLine(r);
    }, true);
  }

  function afterLine(r) {
    // 畫到別的工作區去了：編號是那一頁的，清單換到那一頁再接著標
    if (kind === "number" && r.page !== undefined && r.page !== App.table.page() && !r.elsewhere) {
      if (target && target.once) { setStatus(r.msg); stopAdd(false, true); return; }
      r.elsewhere = true;
      App.table.load().then(function () { if (adding) afterLine(r); });
      return;
    }
    var go = advance(r);
    if (go === false) setStatus(r.msg);
    if (!go) stopAdd(false, true);
  }

  var adding = false, pollTimer = null, polling = false, idleSince = 0;
  var IDLE_LIMIT = 45000; // 閒置太久自動結束，避免誤轉換其他線段

  // n：標哪個零件，沒寫 = 下一個還沒標的；one：只標一處；color：標哪個顏色（色號），沒寫 = 下一個
  var once = false;
  function startAdd(n, one, color) {
    if (!cep) { setStatus("請在 Illustrator 中開啟此面板", true); return; }
    if (adding) return;
    if (picking) stopPick();
    if (kind === "swatch" && !(color || nextColor())) { setStatus("先用滴管吸取顏色，或打上色號", true); $("swText").focus(); return; }
    App.emit("pen");
    // 先寫完、重新讀一次：使用者可能剛在畫布上刪了標註
    App.table.flush().then(App.table.load).then(function () {
      target = kind !== "number" ? null : n ? { n: n, once: !!one } : nextTarget();
      once = !!one;
      sw = kind === "swatch" ? color || nextColor() : null;
      callHost("beginAdd", null, function (r) {
        if (!r.ok) return;
        adding = App.adding = true;
        idleSince = Date.now();
        keys = true;                      // 開好之前先不顯示按鈕，免得閃一下
        updateFinishButton();
        $("alignRow").hidden = true;
        renderParts();
        if (!r.msg) setStatus(addTip());
        App.endKeys.start(finishLine, function (ok) {
          if (!adding || keys === ok) return;
          keys = ok;
          updateFinishButton();
          if (!r.msg) setStatus(addTip());
        });
        clearInterval(pollTimer);
        pollTimer = setInterval(poll, 200);
      });
    });
  }

  // quiet：狀態列維持現在的字
  function stopAdd(keepTool, quiet) {
    clearInterval(pollTimer);
    pollTimer = null;
    adding = App.adding = false;
    App.endKeys.stop();
    updateFinishButton();
    run("CMF.endAdd(" + (keepTool ? "true" : "false") + "," + q(addSettings()) + "," + App.table.page() + ")", function (r) {
      if (!quiet) setStatus(r.msg, !r.ok);
      afterAdded();
    }, true);
    target = sw = null;
    renderParts();
  }
  App.on("tab", function (name) { if (adding && name !== "callout") stopAdd(false); });

  function afterAdded() { App.table.settle().then(refreshTable); }

  function poll() {
    if (polling || !adding) return;
    polling = true;
    run("CMF.pollAdd(" + q(addSettings()) + "," + App.table.page() + ")", function (r) {
      polling = false;
      if (!adding || !r) return;
      if (r.state === "drawing") { idleSince = Date.now(); return; }
      if (r.state === "error") { setStatus(r.msg, true); stopAdd(true); return; }
      if (r.state === "done") {
        idleSince = Date.now();
        afterLine(r);
        return;
      }
      if (Date.now() - idleSince > IDLE_LIMIT) {
        setStatus("閒置過久，已結束新增");
        stopAdd(true);
      }
    }, true);
  }

  // ---------- 樣式自動同步 ----------
  var syncTimer = null;
  function scheduleSync() {
    if (!$("autoSync").checked || !cep) return;
    clearTimeout(syncTimer);
    syncTimer = setTimeout(function () { syncAll(); }, 700);
  }

  function pageHost(fn, cb) { run("CMF." + fn + "(" + q(readSettings()) + "," + App.table.page() + ")", cb); }
  function syncAll() { pageHost("syncAll"); }

  // ---------- 吸取樣式 ----------
  // 選一個標註按「吸取樣式」：面板的樣式改成這個標註記錄的樣式，之後新增的標註、按「套用到全部」就跟它一樣。
  // 只改面板（快捷鍵腳本用的設定檔也一起存），不會觸發「改了就馬上套用到全部」。
  // 記錄裡沒有的項目（舊版的標註）或不認得的值，用 host.jsx 遇到時的做法
  var PICK_DEFAULT = { textColor: "#000000", fontName: "", badge: false, badgeStrokeWidth: 0, lineColor: "#000000",
    endStyle: "none", styleScale: 100 };

  // r = CMF.pickStyle()：{ callout, num, callouts }
  function applyPicked(r) {
    var st = r.callout;
    STYLE_FIELDS.forEach(function (k) {
      if (!App.setField($(k), st[k]) && PICK_DEFAULT[k] !== undefined) App.setField($(k), PICK_DEFAULT[k]);
    });
    syncFontSelects();
    renderPreview();
    saveSettings();
    var msg = "已吸取「" + (r.label || "標註 " + r.num) + "」的樣式";
    if (r.callouts > 1) msg += "（選了 " + r.callouts + " 個標註，吸取的是這一個）";
    if (st.fontName && Object.keys(fontIndex).length && !fontIndex[st.fontName]) msg += "；字體清單裡沒有「" + st.fontName + "」";
    setStatus(msg);
  }

  function pickStyle() {
    if (picking) stopPick();
    callHost("pickStyle", null, function (r) {
      if (r.ok && r.callout) applyPicked(r);
      else if (r.ok && r.dim) { App.showTab("dim"); App.emit("pickedDim", r); }   // 選的是尺寸：改尺寸分頁的樣式
      else setStatus(r.msg || "請先選取要吸取樣式的標註或尺寸", true);
    }, true);
  }

  // ---------- 事件 ----------
  // 打字時（input）只更新預覽和面板的設定；按 Enter、離開欄位或改選項時（change）才呼叫 Illustrator
  // 存設定檔、自動同步（打字中途呼叫 Illustrator 會搶走鍵盤焦點，見 App.typing）
  FIELDS.forEach(function (k) {
    var isStyle = STYLE_FIELDS.indexOf(k) >= 0;
    $(k).addEventListener("input", function () {
      renderPreview();
      saveLocal();
    });
    $(k).addEventListener("change", function () {
      renderPreview();
      saveSettings();
      if (isStyle) scheduleSync();
    });
  });

  $("btnAdd").addEventListener("click", function () { if (adding) stopAdd(false); else startAdd(); });
  $("btnFinish").addEventListener("click", finishLine);
  document.addEventListener("keydown", function (e) {
    if (e.key === "Escape" && picking) { stopPick("已取消取色"); return; }
    if ((e.key === "Escape" || e.key === "Enter") && adding && !/INPUT|SELECT|BUTTON/.test(document.activeElement.tagName)) finishLine();
  });

  $("btnRenumber").addEventListener("click", function () {
    App.table.flush().then(function () { pageHost("renumber", refreshTable); });
  });
  $("btnGaps").addEventListener("click", function () { App.table.compact(); });
  $("btnLinkExcel").addEventListener("click", function () {
    App.table.showExcel(false);
    App.showTab("table");
  });
  $("btnSync").addEventListener("click", syncAll);
  $("btnRestyle").addEventListener("click", function () { callHost("restyle", readSettings()); });
  $("btnRelayout").addEventListener("click", function () { callHost("relayout"); });
  $("btnPickStyle").addEventListener("click", pickStyle);
  App.on("pickedCallout", applyPicked);   // 在尺寸分頁按「吸取樣式」、選的是標註
  $("btnSelectAll").addEventListener("click", function () { run("CMF.selectAll(" + App.table.page() + ")"); });
  $("btnToggle").addEventListener("click", function () { callHost("toggleLayer"); });
  // 滑鼠移回面板或切換文件時，更新編號表（使用者可能在畫布上刪除或複製了標註）
  var lastEnter = 0;
  document.body.addEventListener("mouseenter", App.whenIdle(function () {
    if (adding || Date.now() - lastEnter < 800) return;
    lastEnter = Date.now();
    refreshTable();
  }));

  if (cep) {
    try { cep.addEventListener("com.cmf.callout.add", function () { if (adding) stopAdd(false); else startAdd(); }); } catch (e) {}
    try { cep.addEventListener("com.cmf.callout.finish", finishLine); } catch (e) {}
    try { cep.addEventListener("documentAfterActivate", refreshTable); } catch (e) {}
  }
  App.on("theme", renderPreview);
  App.on("dropped", renderParts);
  App.on("parts", renderParts);        // 表格分頁改了零件清單
  App.on("tab", function (name) { if (name === "callout") refreshTable(); });
  App.on("numbers", refreshTable);   // Excel 連動頁改了 CMF 清單或自動對應之後

  // 縮放分頁縮放了文件：樣式裡跟尺寸有關的數值用同一個倍率縮放
  // （跟 host.jsx 的 scaleNote 一樣的欄位；只存檔，不觸發自動同步）
  var SIZE_FIELDS = ["fontSize", "badgePadding", "badgeStrokeWidth", "lineWidth", "endSize", "styleScale", "gap"];
  App.on("scaled", function (s) {
    SIZE_FIELDS.forEach(function (k) {
      var el = $(k);
      el.value = Math.round((parseFloat(el.value) || 0) * s * 1000) / 1000;
    });
    renderPreview();
    saveSettings();
  });

  // 「恢復建議比例」：線寬、圓圈、端點、間距改回跟文字大小相配的，其他不動。
  // 跟改其他樣式一樣：存起來，勾了「改了就馬上套用到全部」就同步
  $("btnReset").addEventListener("click", function () {
    box.fit();
    styleChanged();
    setStatus("線寬、圓圈、端點、間距已照文字大小調好");
  });

  App.markSeg($("kindSeg"), kind);
  loadSettings(function () {
    box.once();
    loadFonts(false);
    renderPreview();
    saveSettings();
    refreshTable();
  });
  if (!cep) setStatus("預覽模式：請在 Illustrator 中使用", true);
})();
