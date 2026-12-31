/* CMF Tool — 樣式的設定（標註分頁 js/callout.js、尺寸分頁 js/dimension.js 共用）
 *
 * 常用的幾項直接看得到（端點、顏色、大小、字體），其餘收在「細部調整」。
 *   大小：一個數字（= 字級），線寬、端點、間距⋯ 照同樣的比例一起變；要個別調整的在「細部調整」。
 *   顏色：一個顏色，由分頁決定用在哪些地方。
 * 圖上的部位是 <g data-part="名稱">：點一下，「細部調整」打開並移到那個部位的設定（[data-pane="名稱"]）；
 * 左右拖曳直接改大小（js/numfield.js 的拖曳把手）。鍵盤：Tab 到部位上按 Enter。
 *
 *   var sb = App.styleBox({ svg, more, size: { input, main, fields }, color: { input, main, set } })
 *     more：「細部調整」的 <details>；size.main：字級的欄位；size.fields：跟著等比縮放的欄位；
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
    var all = [o.size.main].concat(o.size.fields);
    var base = null, out = null;       // base：開始改大小時的數值，out：上次照比例寫進去的（被別的地方改過就重新開始，才不會越差越多）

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
      o.color.input.value = o.color.main.value;
      segs.forEach(function (s) { s.sync(); });
    }

    // 圖上的部位 → 「細部調整」裡那一組
    var timer = null;
    function show(part) {
      var group = o.more.querySelector('[data-pane="' + part + '"]');
      if (!group) return;
      o.more.open = true;
      setTimeout(function () { group.scrollIntoView({ block: 'nearest' }); }, 0);
      Array.prototype.forEach.call(o.more.querySelectorAll('.flash'), function (g) { g.classList.remove('flash'); });
      group.classList.add('flash');
      clearTimeout(timer);
      timer = setTimeout(function () { group.classList.remove('flash'); }, 1200);
    }
    function partOf(e) { return e.target.closest && e.target.closest('[data-part]'); }
    o.svg.addEventListener('click', function (e) {
      var g = partOf(e);
      if (g) show(g.getAttribute('data-part'));
    });
    o.svg.addEventListener('keydown', function (e) {
      var g = (e.key === 'Enter' || e.key === ' ') && partOf(e);
      if (!g) return;
      e.preventDefault();
      show(g.getAttribute('data-part'));
    });

    return { sync: sync };
  };
})();
