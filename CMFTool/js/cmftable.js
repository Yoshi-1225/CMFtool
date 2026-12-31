/* CMF Tool — 表格分頁：內建的 CMF 表和標題欄，不需要 Excel
 * 資料存在 .ai 裡（jsx/table.jsx），這裡只是編輯：零件清單排第幾列就是幾號，圖上的標註指向清單裡的零件。
 * 標註分頁（js/callout.js）顯示的是同一份清單的窄版，透過 App.table 讀和改。
 * 什麼時候寫進 Illustrator：游標離開清單、標題欄的欄位時。打字中途不寫，因為 Illustrator 執行腳本時會搶走鍵盤焦點（見 App.typing）；
 * 用滑鼠做的（排序、刪除、選顏色）馬上寫。
 * 面板寬的時候一列攤開成一行（像試算表），窄的時候點一列展開；同一份 HTML，由 css 切換。 */
(function () {
  'use strict';

  var App = window.CMFApp;
  var cep = App.cep;
  var $ = function (id) { return document.getElementById(id); };
  var list = $('tblRows');
  var DEFAULTS = 'cmftool:tableDefaults';
  var TEMPLATE = 'cmftool:tableTemplate';

  // k = 資料的欄位；say = 表格上的標題，給說明用
  var FIELDS = [
    { k: 'name', t: '名稱', say: 'Name' }, { k: 'qty', t: '數量', say: 'Qty' }, { k: 'color', t: '顏色', say: 'Color' },
    { k: 'mat', t: '材質', say: 'Material' }, { k: 'fin', t: '加工', say: 'Finishing' }, { k: 'tex', t: '質感', say: 'Texture' },
    { k: 'note', t: '備註', say: 'Note' }
  ];
  var KEYS = FIELDS.map(function (f) { return f.k; });
  var INFO = ['company', 'dept', 'model', 'designer', 'date', 'rev', 'conf'];     // conf：右上角「公司名 Confidential」的公司名
  var SHARED = ['company', 'dept', 'model', 'designer', 'conf'];      // 印刷標題欄跟標題欄一樣的欄位
  var ART = ['title'].concat(SHARED, ['date', 'scale', 'rev']);

  // 下拉選項的預設值。自己新增、移掉的存在這台電腦（OPTIONS）；文件裡用過但不在選項裡的，接在後面
  var OPTIONS = 'cmftool:tableOptions';
  var COMMON = {
    color: ['Black', 'Natural Silver', 'Translucent White'],
    mat: ['Plastic', 'Metal', 'Rubber', 'PC'],
    fin: ['Painting', 'Original', 'PVD', 'Transparent', 'Molded', 'Anodized'],
    tex: ['Matte', 'Polished', 'Glossy'],
    note: ['Ref color chip', 'Sample ready', 'with Pearl pigment', 'with Silver pigment', 'Visual tone reference', 'Text Printing']
  };
  var HEX = {
    black: '#000000', white: '#ffffff', gray: '#808080', grey: '#808080', 'dark gray': '#404040', 'light gray': '#d0d0d0',
    silver: '#c0c0c0', 'natural silver': '#bfbfbf', gold: '#d4af37', 'rose gold': '#b76e79', champagne: '#e3cfb4',
    'space gray': '#535458', gunmetal: '#4a4e52', red: '#c8202f', blue: '#1f4fa3', navy: '#1b2a4a', green: '#2e7d4f',
    yellow: '#f2c230', orange: '#e8762c', brown: '#6b4a32',
    '黑': '#000000', '黑色': '#000000', '白': '#ffffff', '白色': '#ffffff', '灰': '#808080', '灰色': '#808080', '銀': '#c0c0c0', '銀色': '#c0c0c0',
    '金': '#d4af37', '金色': '#d4af37', '紅色': '#c8202f', '藍色': '#1f4fa3', '綠色': '#2e7d4f'
  };

  // 內建的預設零件：沒有自己設過預設內容時用。名稱、數量、顏色、色塊、材質、加工、質感、備註
  var STARTER = [
    ['Temple-Outer', '2', 'Black', '#080404', 'Plastic', 'Painting', 'Matte', 'Ref color chip'],
    ['Light Guide', '1', 'Translucent White', '', 'PC', 'Original', 'Matte', ''],
    ['Front-Outer', '1', 'Black', '#080404', 'Plastic', 'Painting', 'Matte', 'Ref color chip'],
    ['Temple-Inner', '2', 'Black', '#080404', 'Plastic', 'Painting', 'Matte', 'Ref color chip'],
    ['Slide Key', '1', 'Black', '#080404', 'Plastic', 'Painting', 'Matte', 'Ref color chip'],
    ['Function Key', '1', 'Black', '#080404', 'Plastic', 'Painting', 'Matte', 'Ref color chip'],
    ['Front-Inner', '1', 'Black', '#080404', 'Plastic', 'Painting', 'Matte', 'Ref color chip'],
    ['Nosepad', '2', 'Black', '#262626', 'Rubber', 'Original', 'Matte', ''],
    ['Hinge', '2', 'Natural Silver', '#bfbfbf', 'Metal', 'Anodized', 'Polished', 'Sample ready'],
    ['Temple Deco', '4', 'Black', '#080404', 'Metal', 'Anodized', 'Matte', '盡可能與外殼黑一致 (best effort)'],
    ['Hinge Screw', '4', 'Black', '#262626', 'Metal', 'PVD', 'Matte', '']
  ];

  var S = {
    doc: null, name: '', nums: [], table: null, info: null,
    dirty: false, saving: false, again: false,
    drops: [],          // 還沒從文件刪掉的標註：刪掉的零件原本的編號
    moved: {},          // 還沒寫進文件的換號碼：原本的編號 → 現在的
    open: 0             // 展開的那一列（編號）
  };

  /* ==================== 小工具 ==================== */

  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  function trim(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
  function byNum(a, b) { return a.n - b.n; }
  function blankRow(n) { return { n: n, name: '', qty: '', color: '', hex: '', mat: '', fin: '', tex: '', note: '' }; }

  function host(fn, obj) {
    return new Promise(function (resolve) {
      if (!cep) return resolve({ ok: false, msg: '請在 Illustrator 中開啟此面板' });
      var arg = obj === undefined ? '' : JSON.stringify(typeof obj === 'string' ? obj : JSON.stringify(obj))
        .replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
      cep.evalScript('CMFTable.' + fn + '(' + arg + ')', function (raw) {
        var r;
        try { r = JSON.parse(raw); } catch (e) { r = { ok: false, msg: '腳本錯誤：' + raw }; }
        resolve(r);
      });
    });
  }

  /* ==================== 貼上、匯入的內容 → 列（不碰畫面） ==================== */

  var HEADS = {
    n: /^(item|no\.?|#|序號|編號|項次)$/i, name: /^(name|part( ?name)?|parts|component|名稱|物件|物件名稱|零件|零件名稱|品名|部位)$/i,
    qty: /^(qty\.?|q'?ty|quantity|數量)$/i, color: /^(colou?r|顏色|色彩|顏色名稱)$/i, mat: /^(materials?|材質|材料)$/i,
    fin: /^(finish(ing)?|process|surface( finish)?|加工|處理|表面處理|製程)$/i, tex: /^(texture|gloss|質感|紋理|咬花|光澤)$/i,
    note: /^(notes?|remarks?|comments?|備註|說明)$/i
  };

  // 一列標題 → { name: 1, qty: 2, ... , sw: 色塊那一欄 }；認得的不到 3 個、沒有名稱就不是標題列
  function headerMap(cells) {
    var map = {}, n = 0;
    cells.forEach(function (c, i) {
      var t = trim(c);
      Object.keys(HEADS).forEach(function (k) { if (map[k] === undefined && HEADS[k].test(t)) { map[k] = i; n++; } });
    });
    if (n < 3 || map.name === undefined) return null;
    // 色塊：Color 右邊沒有標題的那一欄
    if (map.color !== undefined && map.color + 1 < cells.length && !trim(cells[map.color + 1])) map.sw = map.color + 1;
    return map;
  }

  // Excel 複製的文字：Tab 分欄、換行分列，格子裡有換行時前後有引號
  function parseTsv(text) {
    var rows = [], row = [], cell = '', q = false, i, c;
    text = String(text).replace(/\r\n?/g, '\n').replace(/\n$/, '');
    for (i = 0; i < text.length; i++) {
      c = text.charAt(i);
      if (q) {
        if (c === '"' && text.charAt(i + 1) === '"') { cell += '"'; i++; }
        else if (c === '"') q = false;
        else cell += c;
      } else if (c === '"' && cell === '') q = true;
      else if (c === '\t') { row.push(cell); cell = ''; }
      else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += c;
    }
    row.push(cell);
    rows.push(row);
    return rows;
  }

  // 整張表：回傳列（n = 序號，沒有序號的接在後面）；看不出是整張表時回傳 null
  // fills：跟 cells 一樣大的填色（從 Excel 檔讀時才有）
  function rowsFrom(cells, fills) {
    var map = null, start = 0, i, w = 0;
    for (i = 0; i < Math.min(cells.length, 5) && !map; i++) { map = headerMap(cells[i]); if (map) start = i + 1; }
    cells.forEach(function (r) { w = Math.max(w, r.length); });
    if (!map) {
      // 沒有標題列：第一欄都是數字、欄數跟這張表一樣（有沒有色塊那一欄都可以）
      if (w < 8 || w > 9 || !cells.every(function (r) { return /^\s*\d+\s*$/.test(r[0]); })) return null;
      map = { n: 0 };
      KEYS.forEach(function (k, j) { map[k] = j + 1 + (w === 9 && j > 2 ? 1 : 0); });
      if (w === 9) map.sw = 4;
    }
    var out = [], used = {}, max = 0;
    cells.slice(start).forEach(function (r, ri) {
      var row = blankRow(0), any = false;
      KEYS.forEach(function (k) { if (map[k] !== undefined) { row[k] = trim(r[map[k]]); if (row[k]) any = true; } });
      if (!any) return;
      var f = fills && fills[start + ri];
      if (f && map.sw !== undefined && f[map.sw]) row.hex = f[map.sw];
      else if (row.color) row.hex = HEX[row.color.toLowerCase()] || '';
      var n = map.n === undefined ? 0 : parseInt(r[map.n], 10);
      row.n = n > 0 && !used[n] ? n : 0;
      if (row.n) { used[row.n] = true; max = Math.max(max, row.n); }
      out.push(row);
    });
    out.forEach(function (r) { if (!r.n) r.n = ++max; });
    return out.length ? out.sort(byNum) : null;
  }

  /* ==================== 資料 ==================== */

  function rowAt(n) { return S.table ? S.table.rows.filter(function (r) { return r.n === n; })[0] || null : null; }
  function hasCallout(n) { return S.nums.some(function (x) { return x.num === n; }); }

  // 清單顯示的列：表格的列，加上還沒有列的標註編號（ghost：下次寫入時變成表格的一列空白的）
  function shown() {
    var rows = S.table ? S.table.rows.slice() : [], have = {};
    rows.forEach(function (r) { have[r.n] = true; });
    S.nums.forEach(function (x) { if (!have[x.num]) { var g = blankRow(x.num); g.ghost = true; rows.push(g); } });
    return rows.sort(byNum);
  }

  // 要改這一列：還沒進表格的先放進去
  function ensure(n) {
    var r = rowAt(n);
    if (!r) { r = blankRow(n); S.table.rows.push(r); S.table.rows.sort(byNum); }
    return r;
  }

  // 換號碼：列和標註一起換。map = { 舊: 新 }
  function applyMoves(map) {
    var to = function (n) { return map[n] || n; };
    if (S.table) {
      S.table.rows.forEach(function (r) { r.n = to(r.n); });
      S.table.rows.sort(byNum);
    }
    S.nums.forEach(function (x) {
      var from = x.from || x.num;
      x.num = to(x.num);
      x.from = from;
      S.moved[from] = x.num;
    });
    if (S.open) S.open = to(S.open);
  }

  // 照新的順序排：第幾列就是幾號
  function reorder(order) {
    var map = {};
    order.forEach(function (r, i) { map[r.n] = i + 1; });
    applyMoves(map);
  }

  function autoTitle(model) { return model ? model + '-CMF' : 'CMF'; }

  // 檔名開頭當型號：AB123-CMF_v3.ai → AB123；還沒存檔的文件沒有
  function modelFromName(name) {
    return /\.(ai|ait|pdf|eps|svg)$/i.test(name) ? name.replace(/\.[^.]+$/, '').split(/[\s_\-]+/)[0] : '';
  }

  function today() {
    var d = new Date(), p = function (v) { return ('0' + v).slice(-2); };
    return d.getFullYear() + '/' + p(d.getMonth() + 1) + '/' + p(d.getDate());
  }

  // 下拉選項：{ color: [...], ..., hex: { 自己新增的顏色名稱: 色塊 } }，沒改過的欄位用 COMMON
  function loadOptions() { try { return JSON.parse(localStorage.getItem(OPTIONS)) || {}; } catch (e) { return {}; } }
  function saveOptions(o) { try { localStorage.setItem(OPTIONS, JSON.stringify(o)); } catch (e) {} }
  function options(k) { return loadOptions()[k] || COMMON[k] || []; }
  function hasOption(k, text) {
    var t = trim(text).toLowerCase();
    return options(k).some(function (v) { return v.toLowerCase() === t; });
  }
  function addOption(k, text, hex) {
    var o = loadOptions(), t = trim(text);
    if (!t || hasOption(k, t)) return;
    o[k] = options(k).concat(t);
    saveOptions(o);
    if (k === 'color') keepHex(t, hex);
  }
  function removeOption(k, text) {
    var o = loadOptions(), t = text.toLowerCase();
    o[k] = options(k).filter(function (v) { return v.toLowerCase() !== t; });
    if (k === 'color' && o.hex) delete o.hex[t];
    saveOptions(o);
  }
  // 自己新增的顏色記住選過的色塊，下次選這個名稱就帶出來
  function keepHex(name, hex) {
    var o = loadOptions(), t = trim(name).toLowerCase();
    if (!hex || HEX[t] || !hasOption('color', t)) return;
    o.hex = o.hex || {};
    o.hex[t] = hex;
    saveOptions(o);
  }

  function loadDefaults() { try { return JSON.parse(localStorage.getItem(DEFAULTS)) || {}; } catch (e) { return {}; } }
  function saveDefaults() {
    var i = S.info || {}, d = loadDefaults();
    ['company', 'dept', 'designer', 'conf'].forEach(function (k) { if (i[k]) d[k] = i[k]; });
    if (S.table) d.st = { accent: S.table.st.accent, font: S.table.st.font, bold: S.table.st.bold };
    try { localStorage.setItem(DEFAULTS, JSON.stringify(d)); } catch (e) {}
  }

  // 新表格的預設內容：{ rows: [...], info: { company, dept, model, designer, rev, conf } }，存在這台電腦；沒設過 = null
  function ownTemplate() {
    try { var t = JSON.parse(localStorage.getItem(TEMPLATE)); return t && t.rows && t.rows.length ? t : null; } catch (e) { return null; }
  }
  // 自己設的，沒有就用內建的（公司、設計師這些不內建，用上次填的）
  function loadTemplate() {
    return ownTemplate() || { info: {}, rows: STARTER.map(function (a, i) {
      return { n: i + 1, name: a[0], qty: a[1], color: a[2], hex: a[3], mat: a[4], fin: a[5], tex: a[6], note: a[7] };
    }) };
  }
  function copyRow(r) { var c = blankRow(r.n); KEYS.concat('hex').forEach(function (k) { c[k] = r[k] || ''; }); return c; }
  function saveTemplate() {
    var t = { rows: S.table.rows.map(copyRow), info: {} };
    if (S.info) ['company', 'dept', 'model', 'designer', 'rev', 'conf'].forEach(function (k) { t.info[k] = S.info[k] || ''; });
    try { localStorage.setItem(TEMPLATE, JSON.stringify(t)); return true; } catch (e) { return false; }
  }

  // 型號照檔名，檔名看不出來（還沒存檔）才用預設的；日期一律是今天
  function newInfo() {
    var d = loadDefaults(), t = loadTemplate().info || {}, b = S.base;      // 別的工作區已經有標題欄：照那一份
    if (b) return { company: b.company, dept: b.dept, model: b.model, designer: b.designer, date: today(), rev: b.rev, conf: b.conf || '', st: S.table ? copyStyle(S.table.st) : { accent: b.st.accent, font: b.st.font, bold: b.st.bold } };   // 字級照這一頁的大小算（jsx）
    return { company: t.company || d.company || '', dept: t.dept || d.dept || '', model: modelFromName(S.name) || t.model || '',
             designer: t.designer || d.designer || '', date: today(), rev: t.rev || '1.0', conf: t.conf || d.conf || '', st: S.table ? copyStyle(S.table.st) : (d.st || {}) };
  }
  function artTitle(model) { return (model ? model + ' ' : '') + 'Artwork'; }
  function newArt() {
    var i = S.info || S.base || newInfo();
    return { title: artTitle(i.model), company: i.company, dept: i.dept, model: i.model, designer: i.designer,
             date: today(), scale: '1:1', rev: i.rev || '1.0', conf: i.conf || '', st: copyStyle(i.st || {}) };
  }
  function copyStyle(st) { return { size: st.size, accent: st.accent, font: st.font, bold: st.bold }; }

  // 下一版：最後一段數字加一（1.0 → 1.1、R09 → R10），字母換下一個（A → B）。看不懂 = ''
  function nextRev(rev) {
    var m = /(\d+)(?!.*\d)/.exec(rev), n;
    if (m) {
      n = String(Number(m[1]) + 1);
      while (n.length < m[1].length) n = '0' + n;
      return rev.slice(0, m.index) + n + rev.slice(m.index + m[1].length);
    }
    m = /(^|[^A-Za-z])([A-Ya-y])$/.exec(rev);
    return m ? rev.slice(0, -1) + String.fromCharCode(m[2].charCodeAt(0) + 1) : '';
  }
  // 進版：o = S.info 或 S.art。工作區改名在 jsx/table.jsx 的 nameArtboard
  function bumpRev(o) {
    if (!o) return;
    var was = trim(o.rev), next = nextRev(was);
    if (!next) {
      next = '版次看不出下一版是什麼，請直接改';
      if (S.dirty) commit(next); else App.setStatus(next, true);
      return;
    }
    o.rev = next;
    o.date = today();
    touch();
    render();
    commit('版次 ' + was + ' → ' + next);
  }

  /* ==================== 讀、寫 Illustrator ==================== */

  // 正在這個分頁的欄位裡打字
  function editing() {
    var a = document.activeElement;
    return App.typing() && ($('tblView').contains(a) || $('numTable').contains(a));
  }
  // 正在選色：選色視窗開著時重畫清單，視窗會被關掉。選好（change）就算結束；取消沒有通知，一分鐘沒動也算
  var colorAt = 0;
  function coloring() {
    var a = document.activeElement;
    return !!a && a.type === 'color' && $('tblView').contains(a) && Date.now() - colorAt < 60000;
  }
  ['click', 'input', 'change'].forEach(function (t) {
    $('tblView').addEventListener(t, function (e) { if (e.target.type === 'color') colorAt = t === 'change' ? 0 : Date.now(); }, true);
  });

  // 在畫布上直接改過的地方（jsx/table.jsx 的 harvest 已經放進 table、info、art）：補上連帶要改的，回傳狀態列的字
  function fromCanvas(edits) {
    if (!edits || !edits.length) return '';
    var hexed = {};
    edits.forEach(function (e) { if (e[2] === 'hex') hexed[e[1]] = true; });
    edits.forEach(function (e) {
      var kind = e[0], k = e[2], row = kind === 'CMF_TABLE|' && rowAt(e[1]);
      // 色塊本來是照顏色名稱帶出來的：名稱改了，跟著換
      if (row && k === 'color' && !hexed[e[1]] && row.hex.toLowerCase() === hexOf(e[3], e[1]).toLowerCase()) row.hex = hexOf(row.color, e[1]);
      if ((kind === 'CMF_ART|' || (kind === 'CMF_CONF|' && S.art)) && SHARED.indexOf(k) >= 0) {
        if (S.info) S.info[k] = S.art[k];
        else if (S.base) { S.base[k] = S.art[k]; S.rebase = true; }
      }
    });
    return '已讀回在工作區上改的 ' + edits.length + ' 格';
  }

  // peek：使用者還在畫布上，只更新面板，等滑鼠回來再寫（寫會重畫表格，選取的色塊、正在打的字會不見）
  var loading = null, refitted = {};
  function load(peek) {
    if (loading) return loading;
    if (S.dirty || S.saving || App.picking || App.dragging) return Promise.resolve();
    loading = host('read').then(function (r) {
      loading = null;
      if (App.dragging) { S.missed = true; return; }
      if (S.dirty || S.saving) return;            // 讀的時候又改了：等寫完再讀
      if (!r.ok) { if (cep) App.setStatus(r.msg, true); return; }
      var other = r.doc !== S.doc || r.artAb !== S.artAb;
      if (other) S.open = 0;
      S.doc = r.doc;
      S.loaded = true;
      S.name = r.name || '';
      S.nums = r.nums || [];
      S.table = r.table || null;
      S.info = r.info || null;
      S.art = r.art || null;                       // 印刷標題欄
      S.base = r.base || null;                     // 這一頁沒有標題欄時，印刷標題欄跟著哪一頁的
      S.baseAb = r.baseAb;
      S.rebase = false;                            // base 也改了，要一起寫
      S.pages = r.pages || 1;
      S.artAb = r.artAb;
      S.artName = r.artName || '';
      S.size = r.size;                             // 工作區的大小
      S.moved = {};
      S.drops = [];
      var drawn = fromCanvas(r.edits);
      if (other || !(editing() || coloring())) render(); else S.stale = true;
      S.sig = r.sig;
      if (drawn && peek !== true) { S.dirty = true; return commit(drawn); }
      // 工作區改了大小：字級、位置照新的大小重新排。同一個大小只做一次，使用者按 Ctrl+Z 復原後才不會又改回去
      var key = [r.doc, r.artAb, r.size].join('|');
      if (r.outgrown && peek !== true && !$('page-table').hidden && !refitted[key]) {
        refitted[key] = true;
        return commit('工作區大小變了，表格的字級跟著調整');
      }
    });
    return loading;
  }

  // 選了好幾格（js/cellselect.js）：改其中一格，其他的跟著改
  var cells = App.cellSelect({
    list: list, keys: KEYS,
    wide: function () { return window.matchMedia('(min-width: 700px)').matches; },
    get: function (n, k) { return (rowAt(n) || blankRow(n))[k]; },
    put: putCell,
    done: function (count, start) { if (start) hideSuggest(); renderMeta(); },
    pick: function (input) { if (COMMON[input.getAttribute('data-k')]) suggest(input, input.getAttribute('data-k'), true); else hideSuggest(); }
  });
  function rowBox(n) { return list.querySelector('.trow[data-n="' + n + '"]'); }
  function putCell(n, k, v) {
    var row = rowBox(n);
    if (!row) return;
    $('tf-' + k + '-' + n).value = v;
    row._put(k, v);
  }

  function touch() {
    S.dirty = true;
    renderMeta();
  }

  // msg：寫好之後狀態列顯示的字
  function commit(msg) {
    if (!S.table && !S.info && !S.art && !S.drops.length && !Object.keys(S.moved).length) return Promise.resolve();
    if (S.saving) { S.again = msg || true; return Promise.resolve(); }
    var moves = Object.keys(S.moved).filter(function (k) { return S.moved[k] !== +k; }).map(function (k) { return [+k, S.moved[k]]; });
    var drops = S.drops, refit = !!S.refit;
    S.refit = false;
    if (S.table) S.nums.forEach(function (x) { ensure(x.num); });       // 有標註的都是一列
    S.saving = true;
    S.dirty = false;
    S.moved = {};
    S.drops = [];
    App.emit('parts');
    S.nums.forEach(function (x) { delete x.from; });
    saveDefaults();
    return host('save', { doc: S.doc, table: S.table, info: S.info, art: S.art, base: S.rebase ? S.base : null, baseAb: S.baseAb, artAb: S.artAb, refit: refit, moves: moves, drops: drops }).then(function (r) {
      S.saving = false;
      if (!r.ok) {
        S.again = false;
        App.setStatus(r.msg, true);
        if (!r.other) {                                   // 還沒寫進去：留著，下次再試
          S.dirty = true;
          S.refit = refit;
          S.drops = drops.concat(S.drops);
          if (!Object.keys(S.moved).length) {
            moves.forEach(function (m) { S.moved[m[0]] = m[1]; S.nums.forEach(function (x) { if (x.num === m[1]) x.from = m[0]; }); });
          }
          renderMeta();
          return;
        }
      } else {
        App.setStatus((msg || (r.changed ? '表格已更新' : '就緒')) + (r.named ? '，工作區改名為「' + r.named + '」' : ''));
      }
      if (S.again && !r.other) { var m = S.again; S.again = false; return commit(m === true ? '' : m); }
      if (S.dirty) return;
      return load().then(function () { if (moves.length || drops.length || r.created) App.emit('numbers'); });
    });
  }

  // 游標離開之後才寫；移到同一個分頁的另一格、正在選色時繼續等。picked：顏色選好了
  function commitSoon(picked) {
    setTimeout(function () {
      if (editing() || App.picking || (picked !== true && coloring())) return;
      if (S.dirty) commit();
      else if (S.stale) render();
    }, 80);
  }

  /* ==================== 畫面 ==================== */

  // 提示寫在狀態列：選了好幾格、改了還沒寫進表格。不蓋掉別的訊息
  function renderMeta() {
    if (!S.table) return;
    var many = cells.count(), was = S.hint || '';
    S.hint = many ? '選了 ' + many + ' 格：打字或選選項，全部一起改（Enter 完成，Esc 取消選取）' : S.dirty ? '點面板空白處就會更新到表格' : '';
    if (S.hint === was) return;
    if (S.hint) App.setStatus(S.hint);
    else if ($('status').textContent === was) App.setStatus('就緒');
  }
  function render() {
    S.stale = false;
    App.emit('parts');
    hideSuggest();
    $('tblEmpty').hidden = !!S.table;
    $('tblBody').hidden = !S.table;
    $('btnTblNew').disabled = $('btnTblBlank').disabled = $('btnTblImport').disabled = !S.doc;
    $('tblEmptyHint').hidden = !!S.doc;
    renderArt();
    if (!S.table) return;
    setValue($('tblTitle'), S.table.title);
    renderRows();
    renderMeta();
    $('tblInfoFields').hidden = !S.info;
    $('btnTblInfoAdd').hidden = !!S.info;
    if (S.info) INFO.forEach(function (k) { setValue($('tblInfo_' + k), S.info[k]); });
    setValue($('tblSize'), String(Math.round((S.table.st.size || 0) * 10) / 10 || ''));
    $('btnTblFit').classList.toggle('strong', !!S.table.fit);
    $('btnTblFit').setAttribute('aria-pressed', S.table.fit ? 'true' : 'false');
    $('tblAccent').value = (S.table.st.accent || '#136ab2').toLowerCase();
    fillFonts();
  }

  function renderArt() {
    $('tblArt').hidden = !S.doc || (!!S.table && !S.art);      // 有 CMF 表的那一頁已經有標題欄，不用再加
    $('tblArtFields').hidden = !S.art;
    $('btnTblArtAdd').hidden = !!S.art;
    $('btnTblArtAdd').textContent = '加到工作區「' + S.artName + '」';
    $('tblArtOwn').hidden = !!(S.info || S.base);
    if (S.art) ART.forEach(function (k) { setValue($('tblArt_' + k), S.art[k]); });
  }

  function setValue(input, v) { if (document.activeElement !== input) input.value = v == null ? '' : v; }

  var GRIP = '<svg viewBox="0 0 10 16" fill="currentColor" aria-hidden="true"><circle cx="3" cy="4" r="1.1"/><circle cx="7" cy="4" r="1.1"/><circle cx="3" cy="8" r="1.1"/><circle cx="7" cy="8" r="1.1"/><circle cx="3" cy="12" r="1.1"/><circle cx="7" cy="12" r="1.1"/></svg>';
  var X = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><path d="M4.5 4.5l7 7M11.5 4.5l-7 7"/></svg>';
  var COPY = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><rect x="5.5" y="5.5" width="8" height="8" rx="2"/><path d="M10.5 3.5a1.5 1.5 0 0 0-1.5-1H4a1.5 1.5 0 0 0-1.5 1.5v5a1.5 1.5 0 0 0 1 1.5"/></svg>';
  var BIN = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5"/></svg>';

  function iconButton(svg, title, fn) {
    var b = el('button', 'icon-btn');
    b.type = 'button';
    b.innerHTML = svg;
    b.title = title;
    b.setAttribute('aria-label', title.split('：')[0]);
    b.addEventListener('click', function (e) { e.stopPropagation(); fn(); });
    return b;
  }

  function renderRows() {
    cells.clear();
    list.innerHTML = '';
    var rows = shown();
    if (!rows.length) { list.appendChild(el('div', 'empty', '還沒有零件，按「新增一列」，或從 Excel 複製整張表貼上')); return; }
    var head = el('div', 'trow-head');
    ['', '編號'].concat(FIELDS.map(function (f) { return f.t; }), ['']).forEach(function (t, i) {
      var f = i > 1 && FIELDS[i - 2], h = el('span', f ? 'c-' + f.k : '', t);
      if (f) { h.setAttribute('data-col', f.k); h.title = '點一下選整欄，一次改'; }
      head.appendChild(h);
    });
    list.appendChild(head);
    rows.forEach(function (r) { list.appendChild(rowEl(r)); });
  }

  function rowEl(r) {
    var row = el('div', 'trow' + (r.ghost ? ' is-ghost' : '') + (r.n === S.open ? ' open' : ''));
    row.setAttribute('data-n', r.n);

    var top = el('div', 'trow-top');
    var grip = el('span', 'grip');
    grip.innerHTML = GRIP;
    grip.title = '拖曳換順序：標註的編號跟著換（鍵盤：Alt + ↑↓）';
    grip.addEventListener('pointerdown', function (e) { App.dragRow(e, row, list, '.trow', function (i, to) { if (moveTo(i, to)) commit(MOVED); }); });
    top.appendChild(grip);

    var on = hasCallout(r.n), num = el('span', 'nbadge' + (on ? ' on' : ''), r.n);
    num.title = on ? '圖上已經標了' : '圖上還沒標：到標註分頁點這個零件就可以標';
    top.appendChild(num);

    var chip = el('span', 'tsw'), name = el('span', 'tname');
    top.appendChild(chip);
    top.appendChild(name);
    var toggle = el('button', 'chev');
    toggle.type = 'button';
    toggle.setAttribute('aria-label', '展開編號 ' + r.n);
    top.appendChild(toggle);
    top.addEventListener('click', function () { setOpen(S.open === r.n ? 0 : r.n, 'name'); });
    row.appendChild(top);

    function paint() {
      var d = rowAt(r.n) || r;
      chip.style.background = d.hex || '';
      chip.classList.toggle('none', !d.hex);
      name.textContent = d.name || '未填名稱';
      name.classList.toggle('is-empty', !d.name);
      row.classList.toggle('is-ghost', !rowAt(r.n));
    }

    function put(k, v) {
      ensure(r.n)[k] = v;
      if (k === 'color') guessHex(v);
      touch();
      paint();
    }
    row._put = put;

    var fields = el('div', 'tfields');
    FIELDS.forEach(function (f) {
      var box = el('div', 'tf c-' + f.k), id = 'tf-' + f.k + '-' + r.n, input = el('input'), lab = el('label', 'tl', f.t);
      lab.htmlFor = id;
      input.id = id;
      input.type = 'text';
      input.value = r[f.k];
      input.setAttribute('data-k', f.k);
      input.setAttribute('spellcheck', 'false');
      input.setAttribute('autocomplete', 'off');
      if (f.k === 'qty') { input.setAttribute('data-ime', 'off'); input.setAttribute('inputmode', 'decimal'); }
      input.title = '表格的 ' + f.say + ' 欄';
      input.addEventListener('input', function () {
        put(f.k, input.value);
        cells.others(r.n, f.k).forEach(function (c) { putCell(c[0], c[1], input.value); });
        if (COMMON[f.k]) suggest(input, f.k);
      });
      if (COMMON[f.k]) {
        input.classList.add('has-list');
        input.addEventListener('focus', function () {
          suggest(input, f.k, true);
          setTimeout(function () { if (document.activeElement === input) input.select(); }, 0);    // 直接打字就換掉原本的
        });
        input.addEventListener('click', function () { if (sg.box.hidden) suggest(input, f.k, true); });
      }
      input.addEventListener('blur', hideSuggest);
      input.addEventListener('keydown', function (e) { onKey(e, input, f.k, r.n); });
      input.addEventListener('paste', function (e) { onPaste(e, r.n, f.k); });
      box.appendChild(lab);
      if (f.k === 'color') {
        var pair = el('div', 'pair');
        pair.appendChild(input);
        pair.appendChild(colorEl());
        box.appendChild(pair);
      } else box.appendChild(input);
      fields.appendChild(box);
    });

    // 色塊：選顏色、從畫布取色、清掉。autoHex = 照顏色名稱猜的，改名稱時可以跟著換
    var colorInput, clear, autoHex = !r.hex || r.hex.toLowerCase() === hexOf(r.color, r.n).toLowerCase();
    function colorEl() {
      var wrap = el('span', 'tcolor');
      colorInput = el('input');
      colorInput.type = 'color';
      colorInput.id = 'tf-hex-' + r.n;
      colorInput.title = '表格上的色塊';
      colorInput.value = r.hex || '#ffffff';
      wrap.appendChild(colorInput);
      App.addPicker(colorInput);
      colorInput.addEventListener('input', function () { pickHex(colorInput.value); });
      colorInput.addEventListener('change', function () { pickHex(colorInput.value); keepHex(ensure(r.n).color, colorInput.value); commitSoon(true); });
      clear = iconButton(X, '不要色塊：例如透明的零件', function () { pickHex(''); commitSoon(); });
      clear.classList.add('tclear');
      wrap.appendChild(clear);
      // 按 Tab 從 Color 直接到 Material：停在按鈕上會被當成填完了，表格先寫進去，焦點就不見了
      Array.prototype.forEach.call(wrap.querySelectorAll('input, button'), function (e) { e.tabIndex = -1; });
      wrap.classList.toggle('none', !r.hex);
      return wrap;
    }
    function setHex(hex) {
      ensure(r.n).hex = hex;
      if (hex) colorInput.value = hex;
      clear.parentNode.classList.toggle('none', !hex);
      touch();
      paint();
    }
    row._setHex = function (hex) { autoHex = false; setHex(hex); };
    // 自己選的色塊；選了好幾格顏色時一起換
    function pickHex(hex) {
      row._setHex(hex);
      cells.others(r.n, 'color').forEach(function (c) { if (c[1] === 'color') rowBox(c[0])._setHex(hex); });
    }
    function guessHex(text) {
      if (!autoHex) return;
      setHex(hexOf(text, r.n));
    }

    var acts = el('div', 'tacts');
    acts.appendChild(iconButton(COPY, '複製這一列：放在下一列，後面的編號往後移（標註也跟著改）', function () { duplicate(r.n); }));
    acts.appendChild(iconButton(BIN, '刪除這個零件：它的標註一起刪，後面的編號往前補', function () { removeRow(r.n); }));
    fields.appendChild(acts);
    row.appendChild(fields);
    paint();
    return row;
  }

  // 顏色名稱 → 色塊：先用文件裡同名的，再用常用的
  function hexOf(text, n) {
    var t = trim(text).toLowerCase(), same;
    if (!t) return '';
    same = S.table.rows.filter(function (r) { return r.n !== n && r.hex && trim(r.color).toLowerCase() === t; })[0];
    return same ? same.hex : HEX[t] || (loadOptions().hex || {})[t] || '';
  }

  function setOpen(n, field) {
    S.open = n;
    Array.prototype.forEach.call(list.querySelectorAll('.trow'), function (e) {
      e.classList.toggle('open', +e.getAttribute('data-n') === n);
    });
    if (n && field) focusField(n, field);
    else if (!n) commitSoon();
  }

  function focusField(n, k) {
    var e = $('tf-' + k + '-' + n);
    if (!e) return false;
    if (S.open !== n) setOpen(n);
    e.focus();
    e.select();
    if (e.scrollIntoViewIfNeeded) e.scrollIntoViewIfNeeded(false);
    return true;
  }

  /* ---------- 列的動作 ---------- */

  function addRow() {
    var n = shown().reduce(function (m, r) { return Math.max(m, r.n); }, 0) + 1;
    S.table.rows.push(blankRow(n));
    S.open = n;
    touch();
    renderRows();
    focusField(n, 'name');
  }

  function duplicate(n) {
    var rows = shown(), max = rows[rows.length - 1].n + 1, src = rowAt(n) || blankRow(n), copy = {}, k;
    for (k in src) copy[k] = src[k];
    copy.n = max;
    S.table.rows.push(copy);
    var i = rows.map(function (r) { return r.n; }).indexOf(n);
    rows.splice(i + 1, 0, copy);
    reorder(rows);
    S.open = i + 2;
    touch();
    renderRows();
    commit('已複製編號 ' + n);
  }

  // 零件和它的標註一起刪，後面的往前補
  function removeRow(n) {
    var r = rowAt(n), at = S.nums.filter(function (x) { return x.num === n; })[0];
    if (r) S.table.rows.splice(S.table.rows.indexOf(r), 1);
    if (at) {
      var from = at.from || at.num;
      S.drops.push(from);
      delete S.moved[from];
      S.nums.splice(S.nums.indexOf(at), 1);
    }
    if (S.open === n) S.open = 0;
    reorder(shown());
    touch();
    renderRows();
    commit('已刪除 ' + n + (r && r.name ? ' ' + r.name : '') + (at ? '和它的 ' + at.count + ' 個標註，在工作區按 Ctrl+Z 可以復原' : ''));
  }

  // 把第 i 列移到第 to 列（從 0 算）
  function moveTo(i, to) {
    var rows = shown();
    if (i < 0 || to < 0 || i >= rows.length || to >= rows.length || i === to) return false;
    rows.splice(to, 0, rows.splice(i, 1)[0]);
    reorder(rows);
    touch();
    if (S.table) renderRows();
    return true;
  }
  var MOVED = '順序已更新，標註編號跟著換了';

  /* ---------- 鍵盤、貼上 ---------- */
  // Enter：同一欄的下一列（跟試算表一樣），最後一列就寫進表格。Esc：離開欄位。Alt + ↑↓：這一列往上、往下移
  // 選了好幾格時：Enter 就寫進表格
  function onKey(e, input, k, n) {
    if (cells.key(e, n, k)) return;
    if (e.altKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
      e.preventDefault();
      var at = shown().map(function (r) { return r.n; }).indexOf(n), to = at + (e.key === 'ArrowUp' ? -1 : 1);
      if (moveTo(at, to)) { S.open = 0; focusField(to + 1, k); }
      return;
    }
    if (suggestKey(e)) return;
    if (e.key === 'Enter' && !e.isComposing && e.keyCode !== 229) {
      e.preventDefault();
      var rows = shown(), i = rows.map(function (r) { return r.n; }).indexOf(n);
      if (cells.count() || i < 0 || i + 1 >= rows.length || !focusField(rows[i + 1].n, k)) input.blur();
    } else if (e.key === 'Escape') input.blur();
  }

  // 從 Excel 複製好幾格貼上：整張表 = 照標題（或序號）放進對應的列；其他 = 從這一格往右、往下填
  function onPaste(e, n, k) {
    var text = e.clipboardData && e.clipboardData.getData('text/plain');
    if (!text || !/[\t\n]/.test(text.replace(/[\r\n]+$/, ''))) return;
    e.preventDefault();
    var grid = parseTsv(text), whole = rowsFrom(grid), first = cells.first(), many = cells.rows();
    if (first) {                                         // 選了好幾格：從左上角開始；只複製一列時，選到的每一列都貼
      n = first.n;
      k = first.k;
      if (grid.length === 1) while (grid.length < many.length) grid.push(grid[0]);
    }
    if (whole) mergeRows(whole);
    else {
      var rows = shown(), i = rows.map(function (r) { return r.n; }).indexOf(n), c0 = KEYS.indexOf(k), max = rows[rows.length - 1].n;
      // 貼的範圍蓋過 Color 時，右邊空白的那一欄是色塊
      var skip = c0 <= 2 ? 3 - c0 : -1;
      if (skip >= 0 && !(grid[0].length > skip && grid.every(function (r) { return !trim(r[skip]); }))) skip = -1;
      grid.forEach(function (r, j) {
        var row = ensure(i + j < rows.length ? rows[i + j].n : ++max), c = c0;
        r.forEach(function (v, x) {
          if (x === skip || c >= KEYS.length) return;
          row[KEYS[c]] = trim(v);
          if (KEYS[c] === 'color' && !row.hex) row.hex = hexOf(v, row.n);
          c++;
        });
      });
    }
    touch();
    if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
    renderRows();
    commit('已貼上 ' + (whole || grid).length + ' 列');
  }

  function mergeRows(rows) {
    rows.forEach(function (r) {
      var old = ensure(r.n), hex = r.hex || (r.color === old.color ? old.hex : '');
      KEYS.forEach(function (k) { old[k] = r[k]; });
      old.hex = hex;
    });
  }

  /* ---------- 建議清單 ---------- */
  // items：{ t: 文字, opt: 在選項裡（可以移掉）, add: 「加入選項」那一行 }
  var sg = { box: el('div', 'suggest'), input: null, k: '', items: [], at: -1 };
  sg.box.hidden = true;
  document.body.appendChild(sg.box);
  sg.box.addEventListener('mousedown', function (e) {
    e.preventDefault();                                   // 游標留在欄位裡
    var o = e.target;
    while (o && o !== sg.box && !o.hasAttribute('data-i')) o = o.parentNode;
    if (!o || o === sg.box || e.button) return;
    var i = +o.getAttribute('data-i');
    if (e.target.classList.contains('sg-x')) {
      removeOption(sg.k, sg.items[i].t);
      suggest(sg.input, sg.k, true);
    } else choose(i);
  });

  function suggest(input, k, all) {
    var typed = trim(input.value), q = typed.toLowerCase(), seen = {}, items = [];
    var add = function (v, opt) {
      var t = trim(v), key = t.toLowerCase();
      if (!t || seen[key]) return;
      seen[key] = true;
      if (all || !q || key.indexOf(q) >= 0) items.push({ t: t, opt: opt });
    };
    options(k).forEach(function (v) { add(v, true); });
    // 正在打的字就在這一列裡，不算用過的
    S.table.rows.forEach(function (r) { if (trim(r[k]).toLowerCase() !== q) add(r[k], false); });
    if (q && !hasOption(k, typed)) items.push({ t: typed, add: true });
    sg.input = input;
    sg.k = k;
    sg.items = items;
    sg.at = -1;
    if (!items.length) { sg.box.hidden = true; return; }
    sg.box.innerHTML = '';
    items.forEach(function (it, i) {
      var o = el('div', 'sg' + (it.add ? ' sg-add' : '') + (!it.add && it.t.toLowerCase() === q ? ' is-cur' : ''));
      o.setAttribute('data-i', i);
      if (k === 'color' && !it.add) {
        var c = el('span', 'tsw'), hex = hexOf(it.t, 0);
        c.style.background = hex;
        if (!hex) c.classList.add('none');
        o.appendChild(c);
      }
      o.appendChild(el('span', 'sg-t', it.add ? '＋ 加入選項「' + it.t + '」' : it.t));
      if (it.opt) {
        var x = el('span', 'sg-x', '×');
        x.title = '從選項移掉（表格裡已經填的不會變）';
        o.appendChild(x);
      }
      sg.box.appendChild(o);
    });
    sg.box.hidden = false;
    var b = cells.boxOf(input), h = sg.box.offsetHeight, vh = document.documentElement.clientHeight;
    sg.box.style.minWidth = b.width + 'px';
    sg.box.style.left = Math.max(4, Math.min(b.left, document.documentElement.clientWidth - sg.box.offsetWidth - 4)) + 'px';
    sg.box.style.top = (b.bottom + h + 34 > vh && b.top - h > 4 ? b.top - h - 3 : b.bottom + 3) + 'px';
  }
  function hideSuggest() { sg.box.hidden = true; sg.input = null; sg.at = -1; }
  function choose(i) {
    var input = sg.input;
    if (!input) return;
    var it = sg.items[i], row = it.add && S.table.rows.filter(function (r) { return trim(r[sg.k]) === it.t && r.hex; })[0];
    if (it.add) {
      addOption(sg.k, it.t, row ? row.hex : '');
      App.setStatus('「' + it.t + '」已加入選項');
      hideSuggest();
      return;
    }
    input.value = it.t;
    input.dispatchEvent(new Event('input', { bubbles: true }));
    hideSuggest();
  }
  function suggestKey(e) {
    if (sg.box.hidden) return false;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      sg.at = (sg.at + (e.key === 'ArrowDown' ? 1 : sg.at < 0 ? 0 : -1) + sg.items.length) % sg.items.length;
      Array.prototype.forEach.call(sg.box.children, function (o, i) {
        o.classList.toggle('on', i === sg.at);
        if (i === sg.at && o.scrollIntoViewIfNeeded) o.scrollIntoViewIfNeeded(false);
      });
      return true;
    }
    if (e.key === 'Enter' && sg.at >= 0) { e.preventDefault(); choose(sg.at); return true; }
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); hideSuggest(); return true; }
    return false;
  }
  window.addEventListener('scroll', function (e) { if (e.target !== sg.box) hideSuggest(); }, true);

  /* ---------- 建立、匯入、標題欄、樣式 ---------- */

  function create(rows, msg) {
    var d = loadDefaults(), fresh = !S.info;
    if (fresh) S.info = newInfo();
    var st = S.info && S.info.st && S.info.st.size ? copyStyle(S.info.st) : d.st || {};
    S.table = { title: autoTitle(S.info.model), rows: rows, st: st };
    if (fresh) S.info.st = copyStyle(st);
    S.nums.forEach(function (x) { ensure(x.num); });
    if (!S.table.rows.length) S.table.rows.push(blankRow(1));
    S.open = 0;
    commit(msg || 'CMF 表放在工作區左下角，可以搬動、縮放，之後更新會維持');
  }

  function importExcel() {
    if (!App.excel || !App.excel.pickCells) { App.setStatus('讀不到 Excel 的元件', true); return; }
    load().then(function () { return App.excel.pickCells(headerMap); }).then(function (r) {
      if (!r) return;
      var rows = rowsFrom(r.cells, r.fills);
      if (!rows) throw new Error('「' + r.name + '」裡找不到 CMF 表（要有 Name、Color、Material 這類標題）');
      var msg = '已從 ' + r.name + ' 帶入 ' + rows.length + ' 列，之後跟 Excel 沒有關係';
      if (!S.table) { create(rows, msg); return; }
      mergeRows(rows);
      touch();
      renderRows();
      commit(msg);
    }).catch(function (e) { App.setStatus(e.message || String(e), true); });
  }

  function fillFonts() {
    var sel = $('tblFont'), fonts = {}, cur = '';
    if (document.activeElement === sel) return;
    (App.fontList || []).forEach(function (f) {
      (fonts[f[0]] = fonts[f[0]] || []).push(f);
      if (S.table && f[2] === S.table.st.font) cur = f[0];
    });
    sel.innerHTML = '';
    sel.appendChild(new Option('預設（微軟正黑體）', ''));
    Object.keys(fonts).sort(function (a, b) { return a.localeCompare(b); }).forEach(function (n) { sel.appendChild(new Option(n, n)); });
    if (S.table && S.table.st.font && !cur) { sel.appendChild(new Option(S.table.st.font, '?')); cur = '?'; }
    sel.value = cur;
  }

  // 家族 → 一般和粗體的 PostScript 名稱
  function facesOf(family) {
    var faces = (App.fontList || []).filter(function (f) { return f[0] === family; });
    var pick = function (re) { return faces.filter(function (f) { return re.test(f[1]); })[0]; };
    var font = pick(/^(regular|roman|book|normal|w3|w4)$/i) || pick(/^medium$/i) || faces[0];
    var bold = pick(/^(bold|w6|w7)$/i) || pick(/semi ?bold|demi/i) || pick(/bold|heavy|black/i) || font;
    return { font: font ? font[2] : '', bold: bold ? bold[2] : '' };
  }

  function setStyle(k, v) {
    S.table.st[k] = v;
    if (S.info) S.info.st[k] = v;
    if (S.art && k !== 'size') S.art.st[k] = v;
    touch();
  }

  $('btnTblNew').addEventListener('click', function () { load().then(function () { if (S.doc && !S.table) create(loadTemplate().rows.map(copyRow)); }); });
  $('btnTblBlank').addEventListener('click', function () { load().then(function () { if (S.doc && !S.table) create([]); }); });
  $('btnTblTpl').addEventListener('click', function (e) {
    if (e.shiftKey) {
      try { localStorage.removeItem(TEMPLATE); } catch (e2) {}
      App.setStatus('新表格改回內建的預設內容');
      return;
    }
    var ok = saveTemplate();
    App.setStatus(ok ? '已設為預設，之後建立新表格會先填好這 ' + S.table.rows.length + ' 列' : '存不進這台電腦的設定', !ok);
  });
  $('btnTblImport').addEventListener('click', importExcel);
  $('btnTblImport2').addEventListener('click', importExcel);
  $('btnTblAdd').addEventListener('click', addRow);
  $('btnTblSelect').addEventListener('click', function () { host('select', 'table').then(function (r) { App.setStatus(r.msg, !r.ok); }); });
  $('btnTblInfoAdd').addEventListener('click', function () { S.info = newInfo(); commit('已加上標題欄'); });
  $('btnTblToday').addEventListener('click', function () {
    S.info.date = $('tblInfo_date').value = today();
    touch();
    commitSoon();
  });

  $('btnTblRev').addEventListener('click', function () { bumpRev(S.info); });
  $('btnTblArtRev').addEventListener('click', function () { bumpRev(S.art); });
  $('tblTitle').addEventListener('input', function () { S.table.title = $('tblTitle').value; touch(); });
  INFO.forEach(function (k) {
    var input = $('tblInfo_' + k);
    input.addEventListener('input', function () {
      if (!S.info) return;
      // 標題是「型號-CMF」時跟著型號改
      if (k === 'model' && S.table && S.table.title === autoTitle(S.info.model)) {
        S.table.title = $('tblTitle').value = autoTitle(trim(input.value));
      }
      if (k === 'model') retitleArt(S.info.model, trim(input.value));
      S.info[k] = k === 'model' ? trim(input.value) : input.value;
      if (S.art && SHARED.indexOf(k) >= 0) S.art[k] = S.info[k];
      touch();
    });
  });

  /* 印刷標題欄：目前的工作區一份。公司、部門、型號、設計師跟標題欄一樣；文件裡沒有標題欄時在這裡填 */
  function retitleArt(was, now) {          // 標題是「型號 Artwork」時跟著型號改
    if (S.art && S.art.title === artTitle(was)) S.art.title = $('tblArt_title').value = artTitle(now);
  }
  $('btnTblArtAdd').addEventListener('click', function () {
    load().then(function () {
      if (!S.doc || S.art) return;
      S.art = newArt();
      return commit('已在工作區「' + S.artName + '」加上印刷標題欄，可以搬動、縮放');
    });
  });
  $('btnTblArtToday').addEventListener('click', function () {
    S.art.date = $('tblArt_date').value = today();
    touch();
    commitSoon();
  });
  ART.forEach(function (k) {
    var input = $('tblArt_' + k);
    input.addEventListener('input', function () {
      if (!S.art) return;
      if (k === 'model') retitleArt(S.art.model, trim(input.value));
      S.art[k] = k === 'model' ? trim(input.value) : input.value;
      touch();
    });
  });
  [$('tblTitle')].concat(INFO.map(function (k) { return $('tblInfo_' + k); }), ART.map(function (k) { return $('tblArt_' + k); })).forEach(function (input) {
    input.addEventListener('keydown', function (e) { if ((e.key === 'Enter' && !e.isComposing && e.keyCode !== 229) || e.key === 'Escape') input.blur(); });
  });
  $('tblSize').addEventListener('change', function () {
    var v = parseFloat($('tblSize').value);
    if (!(v > 0)) { $('tblSize').value = S.table.st.size; return; }
    setStyle('size', v);
    S.table.fit = '';                              // 自己指定的字級：不再跟著工作區
    commitSoon();
  });
  $('btnTblFit').addEventListener('click', function () {
    if (!S.table) return;
    S.refit = true;
    commit('字級和位置照工作區大小排好了');
  });
  $('tblAccent').addEventListener('change', function () { setStyle('accent', $('tblAccent').value); commitSoon(true); });
  $('tblFont').addEventListener('change', function () {
    if ($('tblFont').value === '?') return;
    var f = facesOf($('tblFont').value);
    setStyle('font', f.font);
    setStyle('bold', f.bold);
    commitSoon();
  });

  $('tblView').addEventListener('focusout', commitSoon);
  $('numTable').addEventListener('focusout', commitSoon);    // 標註分頁的編號表也可以填名稱
  window.addEventListener('blur', commitSoon);

  /* ---------- Excel 連動（舊檔案、綁定文字）收在另一頁 ---------- */
  function showExcel(on) {
    $('tblView').hidden = on;
    $('xlView').hidden = !on;
    window.scrollTo(0, 0);
    if (!on) load();
  }
  // 平常用不到，入口不顯示：按住 Shift 點「表格」分頁的圖示
  document.querySelector('.tab[data-tab=table]').addEventListener('click', function (e) { if (e.shiftKey) showExcel(true); });
  $('btnXlBack').addEventListener('click', function () { showExcel(false); });

  /* ---------- 給其他分頁用 ---------- */
  App.table = {
    load: function (peek) { return load(peek === true); },
    page: function () { return S.artAb === undefined ? null : S.artAb; },      // 面板現在顯示的工作區
    // 目前的零件清單：table = 有沒有 CMF 表；rows：[{ n, name, color, hex, count: 有幾個標註 }]；gaps = 中間有空號
    state: function () {
      var at = {}, rows = shown();
      S.nums.forEach(function (x) { at[x.num] = x.count; });
      rows = rows.map(function (r) { return { n: r.n, name: r.name, color: r.color, hex: r.hex, count: at[r.n] || 0 }; });
      return { loaded: !!S.loaded, doc: S.doc, table: !!S.table, rows: rows, gaps: rows.some(function (r, i) { return r.n !== i + 1; }) };
    },
    move: function (i, to) { if (moveTo(i, to)) commit(MOVED); },
    // 空號補起來
    compact: function () { reorder(shown()); touch(); if (S.table) renderRows(); commit('編號已補齊'); },
    // 剛畫好一個標註：先記著，不用等重新讀取
    added: function (n) {
      var x = S.nums.filter(function (v) { return v.num === n; })[0];
      if (x) x.count++; else S.nums.push({ num: n, count: 1 });
    },
    // 標完之後：新的編號在表格裡補一列空白的
    settle: function () {
      return load().then(function () {
        if (S.table && !S.dirty && shown().length > S.table.rows.length) return commit('表格加了新的列，到表格分頁填資料');
      });
    },
    // 還沒寫進去的先寫（接著要讓 Illustrator 改編號時）
    flush: function () { return S.dirty ? commit() : Promise.resolve(); },
    // 連續填好幾個名稱時，等游標離開欄位才寫進文件
    setName: function (n, name) {
      if (!S.table) return;
      ensure(n).name = trim(name);
      touch();
      commitSoon();
    },
    showExcel: showExcel,
    tools: { parseTsv: parseTsv, rowsFrom: rowsFrom, headerMap: headerMap }
  };

  App.on('dropped', function () { if (S.missed) { S.missed = false; load(); } });
  App.on('fonts', fillFonts);
  App.on('tab', function (name) { if (name === 'table') load(); });
  App.on('scaled', function () { load(); });
  App.onEnter(function () { if (!$('page-table').hidden) load(); });
  // 點了別的工作區、直接在成品上改了表格：Illustrator 沒有通知，每秒看一次
  var looking = false;
  if (cep) setInterval(function () {
    var marks = !$('page-callout').hidden;          // 標註分頁：也看選了幾個標註
    if (looking || !(marks || S.pages > 1 || S.table || S.info || S.art) || document.hidden || App.typing() || App.adding || App.dragging || App.picking || S.dirty || S.saving || loading) return;
    if ($('page-table').hidden && $('page-callout').hidden) return;
    looking = true;
    host('page', marks ? '1' : undefined).then(function (r) {
      looking = false;
      if (marks) App.emit('labels', r.labels || 0);
      if (r.ok && r.doc && r.doc === S.doc && (r.ab !== S.artAb || r.name !== S.artName || r.size !== S.size || r.sig !== S.sig)) App.emit('numbers', { peek: true });
    });
  }, 1000);
  if (cep) { try { cep.addEventListener('documentAfterActivate', function () { load(); }); } catch (e) {} }
  load();
  App.emit('numbers');
})();
