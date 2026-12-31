/* CMF Tool — 樣式的設定（標註分頁 js/callout.js、尺寸分頁 js/dimension.js 共用）
 *
 * 平常只調「文字大小」：線寬、圓圈、端點、間距照固定的比例（size.ratio）一起變，其餘收在「細節」。
 *   顏色：常用的幾個色點直接點，最後一個圓是自己選的顏色。
 *   文字大小：一條滑桿和一個數字；在「細節」裡個別調過的，之後照調過的比例變，按「恢復建議比例」改回來。
 * 圖上的部位是 <g data-part="名稱">：點一下，「細節」只列那個部位的設定（[data-pane="名稱"] 裡的列、data-for 有它的列）；
 * 左右拖曳直接改大小（js/numfield.js 的拖曳把手）。鍵盤：Tab 到部位上按 Enter。
 *
 *   var sb = App.styleBox({ svg, more, name, hidden, size: { input, main, ratio }, reset, color: { input, main, set } })
 *     more：「細節」的 <details>；name(部位)：標題；hidden()：示範圖用不到的列（選擇器，可以不給）；size.main：字級的欄位；size.ratio：{ 欄位 id: 文字大小的幾倍 }；reset：「恢復建議比例」，比例不一樣時才出現；
 *     color.main：代表目前顏色的欄位；color.set(顏色)：把顏色寫進各個欄位
 *   sb.sync()：欄位的值變了之後呼叫，讓這幾個控制項跟上
 *   App.segment(select)：下拉選單改成一排按鈕（選單留著當資料，改了一樣送出 input、change）
 */
(function () {
  'use strict';

  var App = window.CMFApp;

  function icon(body) {
    return '<svg viewBox="0 0 26 14" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + body + '</svg>';
  }
  var ICONS = {
    dot: icon('<path d="M3 7h16"/><circle cx="20" cy="7" r="2.8" fill="currentColor" stroke="none"/>'),
    arrow: icon('<path d="M3 7h13"/><path d="M23 7l-8 3.4V3.6z" fill="currentColor" stroke="none"/>'),
    open: icon('<path d="M3 7h19M17 3l5 4-5 4"/>'),
    tick: icon('<path d="M3 7h19M18 11l6-8"/>'),
    none: icon('<path d="M3 7h19"/>')
  };

  var COLORS = [['#000000', '黑'], ['#8a8a8a', '灰'], ['#ffffff', '白'], ['#2b7bd6', '藍'], ['#e0342b', '紅']];

  function fire(el, type) {
    var e = document.createEvent('Event');
    e.initEvent(type, true, false);
    el.dispatchEvent(e);
  }

  var segs = [];
  App.segment = function (select) {
    var box = document.createElement('div');
    box.className = 'seg';
    box.setAttribute('role', 'group');
    box.setAttribute('aria-label', select.getAttribute('aria-label') || '');
    Array.prototype.forEach.call(select.options, function (o) {
      var b = document.createElement('button');
      b.type = 'button';
      b.setAttribute('data-v', o.value);
      if (ICONS[o.value]) b.innerHTML = ICONS[o.value]; else b.textContent = o.text;
      b.title = o.title || o.text;
      b.setAttribute('aria-label', o.text);
      b.addEventListener('click', function () {
        if (select.value === o.value) return;
        select.value = o.value;
        fire(select, 'input');
        fire(select, 'change');
      });
      box.appendChild(b);
    });
    select.hidden = true;
    select.parentNode.insertBefore(box, select.nextSibling);
    var seg = { sync: function () { App.markSeg(box, select.value); } };
    select.addEventListener('change', seg.sync);
    segs.push(seg);
    seg.sync();
    return seg;
  };
  App.markSeg = function (box, v) {
    Array.prototype.forEach.call(box.querySelectorAll('button'), function (b) {
      var on = b.getAttribute('data-v') === v;
      b.classList.toggle('on', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
  };

  App.styleBox = function (o) {
    var num = function (el) { return parseFloat(el.value) || 0; };
    var ratio = o.size.ratio, all = [o.size.main].concat(Object.keys(ratio).map(function (id) { return document.getElementById(id); }));
    var base = null, out = null;       // base：開始改大小時的數值，out：上次照比例寫進去的（被別的地方改過就重新開始，才不會越差越多）

    // 滑桿：接在數字欄位前面，拖曳等於改數字
    var range = document.createElement('input'), field = o.size.input.parentNode;
    range.type = 'range';
    range.min = 4; range.max = 40; range.step = 1;
    range.title = o.size.input.title;
    range.setAttribute('aria-label', '大小');
    field.parentNode.insertBefore(range, field);
    ['input', 'change'].forEach(function (type) {
      range.addEventListener(type, function () {
        o.size.input.value = range.value;
        fire(o.size.input, type);
        fill();
      });
    });
    function fill() {
      var p = (range.value - range.min) / (range.max - range.min) * 100;
      range.style.backgroundImage = 'linear-gradient(to right, var(--accent) ' + p + '%, var(--track) ' + p + '%)';
    }

    // 色點
    var dots = COLORS.map(function (c) {
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'cdot';
      b.title = c[1];
      b.setAttribute('aria-label', c[1]);
      b.style.background = c[0];
      b.addEventListener('click', function () {
        o.color.input.value = c[0];
        fire(o.color.input, 'input');
        fire(o.color.input, 'change');
      });
      var box = o.color.input.closest('.swatches');
      box.insertBefore(b, box.lastElementChild);
      return b;
    });
    o.color.input.classList.add('custom');

    o.size.input.addEventListener('input', function () {
      var v = num(o.size.input);
      if (!(v >= 1)) return;                                    // 打字中途（空白、0）先不動
      var now = all.map(num);
      if (!out || out.some(function (x, i) { return x !== now[i]; })) base = now;
      if (!(base[0] > 0)) return;
      all.forEach(function (el, i) { el.value = i ? Math.round(base[i] * v / base[0] * 1000) / 1000 : v; });
      out = all.map(num);
      fire(o.size.main, 'input');
    });
    o.size.input.addEventListener('change', function () { fire(o.size.main, 'change'); sync(true); });

    ['input', 'change'].forEach(function (type) {
      o.color.input.addEventListener(type, function () {
        o.color.set(o.color.input.value);
        fire(o.color.main, type);
      });
    });

    function sync(force) {
      if (force === true || document.activeElement !== o.size.input) o.size.input.value = o.size.main.value;
      if (document.activeElement !== range) range.value = o.size.main.value;
      fill();
      o.reset.hidden = fits();
      var c = o.color.input.value = o.color.main.value, hit = false;
      dots.forEach(function (b, i) {
        var on = COLORS[i][0] === c.toLowerCase();
        hit = hit || on;
        b.classList.toggle('on', on);
        b.setAttribute('aria-pressed', on ? 'true' : 'false');
      });
      o.color.input.classList.toggle('on', !hit);
      var rgb = parseInt(c.slice(1), 16);
      o.svg.closest('.cfig').classList.toggle('inv', ((rgb >> 16) * 0.3 + (rgb >> 8 & 255) * 0.59 + (rgb & 255) * 0.11) > 205);
      segs.forEach(function (s) { s.sync(); });
      mark();
    }

    // 建議比例：每個欄位是文字大小的幾倍（函式 = 看目前的樣子決定；沒有值 = 不管）
    function wanted(el) {
      var r = ratio[el.id];
      if (typeof r === 'function') r = r();
      return typeof r === 'number' ? Math.round(num(o.size.main) * r * 1000) / 1000 : null;
    }
    function fit() {
      all.slice(1).forEach(function (el) { var v = wanted(el); if (v !== null) el.value = v; });
      out = null;
    }
    function fits() {
      return all.slice(1).every(function (el) { var v = wanted(el); return v === null || Math.abs(num(el) - v) <= Math.max(0.02, v * 0.03); });
    }

    // 點圖上的部位：「細節」只列那個部位的設定，標題換成部位的名稱；再點一次、點空白的地方收起來，「顯示全部」列出全部。
    // 每一列屬於哪些部位：data-for="部位 部位"，沒寫就看外面的 [data-pane]
    var part = null, title = o.more.querySelector('summary'), titleAll = title.textContent;
    var items = Array.prototype.slice.call(o.more.querySelectorAll('.row, .sw, .sub, .hint, .links'));
    var showAll = document.createElement('button');
    showAll.type = 'button';
    showAll.className = 'link show-all';
    showAll.textContent = '顯示全部';
    showAll.hidden = true;
    showAll.addEventListener('click', function () { pick(null); });
    o.more.appendChild(showAll);

    function belongs(el) {
      if (el.classList.contains('sub')) return false;
      if (o.hidden && el.closest(o.hidden())) return false;      // 目前的示範圖用不到的
      var pane = el.closest('[data-pane]'), parts = el.getAttribute('data-for') || (pane ? pane.getAttribute('data-pane') : '');
      return parts.split(' ').indexOf(part) >= 0;
    }
    function pick(p) {
      part = p;
      if (p) o.more.setAttribute('data-only', p); else o.more.removeAttribute('data-only');
      showAll.hidden = !p;
      mark();
    }
    // 圖重畫、換示範圖之後也要重做
    function mark() {
      if (part && !o.svg.querySelector('[data-part="' + part + '"]')) { close(); return; }
      title.textContent = part ? o.name(part) : titleAll;
      items.forEach(function (el) { el.classList.toggle('not-part', !!part && !belongs(el)); });
      Array.prototype.forEach.call(o.svg.querySelectorAll('[data-part]'), function (g) {
        g.classList.toggle('sel', g.getAttribute('data-part') === part);
      });
    }
    function close() { pick(null); o.more.open = false; }
    o.more.addEventListener('toggle', function () { if (!o.more.open && part) pick(null); });

    function show(p) {
      if (p === part) { close(); return; }
      pick(p);
      o.more.open = true;
      setTimeout(function () { o.more.scrollIntoView({ block: 'nearest' }); }, 0);
    }
    function partOf(e) { return e.target.closest && e.target.closest('[data-part]'); }
    o.svg.addEventListener('click', function (e) {
      var g = partOf(e);
      if (g) show(g.getAttribute('data-part'));
      else if (part) close();
    });
    o.svg.addEventListener('keydown', function (e) {
      var g = (e.key === 'Enter' || e.key === ' ') && partOf(e);
      if (!g) return;
      e.preventDefault();
      show(g.getAttribute('data-part'));
    });

    // 第一次用新版：以前調出來的大小換成建議比例，文字大小不變
    function once() {
      var key = 'cmftool:fit:' + o.size.main.id;
      try { if (localStorage.getItem(key)) return; localStorage.setItem(key, '1'); } catch (e) { return; }
      fit();
    }

    return { sync: sync, fit: fit, once: once };
  };
})();
