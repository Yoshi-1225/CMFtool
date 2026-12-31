/* CMF Tool — 清單的列拖曳排序（標註、表格分頁共用）
 *
 *   App.dragRow(e, row, box, sel, done)：在把手的 pointerdown 呼叫。box = 清單，sel = 列的選擇器；
 *   放開時呼叫 done(原本第幾列, 移到第幾列)，都從 0 算；沒有移動、按 Esc 就不呼叫。
 *   抓著的列浮起來跟著滑鼠，其他列滑開讓位，編號（.nbadge）跟著變；放開後滑到定位才呼叫 done。
 *   拖到清單（清單自己不捲動時是面板）的上下邊緣會跟著捲。 */
(function () {
  'use strict';

  var App = window.CMFApp, SETTLE = 160;      // 滑到定位的時間 (ms)，跟 css 的 .drag-list 一樣
  var drag = null;

  function shift(el, y) { el.style.transform = y ? 'translateY(' + y + 'px)' : ''; }

  // 滑鼠在清單內容裡的位置：清單、面板捲動過也對
  function pos() { return drag.y - drag.box.getBoundingClientRect().top + drag.box.scrollTop; }

  function begin() {
    var top = drag.box.getBoundingClientRect().top - drag.box.scrollTop;
    drag.moved = true;
    App.emit('dragging');
    drag.rows = Array.prototype.slice.call(drag.box.querySelectorAll(drag.sel)).map(function (el) {
      var b = el.getBoundingClientRect(), n = el.querySelector('.nbadge');
      return { el: el, top: b.top - top, h: b.height, num: n, text: n ? n.textContent : '' };
    });
    drag.from = drag.to = drag.rows.map(function (r) { return r.el; }).indexOf(drag.row);
    drag.box.classList.add('drag-list');
    drag.row.classList.add('dragging');
  }

  // 抓著的列放在第 to 列：其他的讓開，編號照新的順序
  function arrange(to) {
    var rows = drag.rows, from = drag.from, h = rows[from].h;
    drag.to = to;
    rows.forEach(function (r, j) {
      var at = j === from ? to : j > from && j <= to ? j - 1 : j < from && j >= to ? j + 1 : j;
      if (j !== from) shift(r.el, (at - j) * h);
      if (r.num) r.num.textContent = to === from ? r.text : at + 1;
    });
  }

  function follow() {
    var rows = drag.rows, me = rows[drag.from], last = rows[rows.length - 1], to = drag.from, j;
    var y = Math.max(rows[0].top, Math.min(last.top + last.h - me.h, me.top + pos() - drag.start));
    shift(me.el, y - me.top);
    // 蓋過別列的一半就換位置
    for (j = drag.from + 1; j < rows.length && y + me.h > rows[j].top + rows[j].h / 2; j++) to = j;
    for (j = drag.from - 1; j >= 0 && y < rows[j].top + rows[j].h / 2; j--) to = j;
    if (to !== drag.to) arrange(to);
  }

  function scroll() {
    if (!drag || !drag.moved) return;
    var own = drag.box.scrollHeight > drag.box.clientHeight + 1, b = own ? drag.box.getBoundingClientRect() : { top: 40, bottom: window.innerHeight - 24 };
    var d = drag.y < b.top + 16 ? -5 : drag.y > b.bottom - 16 ? 5 : 0, el = own ? drag.box : document.scrollingElement || document.documentElement, was = el.scrollTop;
    if (!d) return;
    el.scrollTop = was + d;
    if (el.scrollTop !== was) follow();
  }

  function move(e) {
    drag.y = e.clientY;
    if (!drag.moved) {
      if (Math.abs(e.clientY - drag.y0) < 4) return;
      begin();
    }
    follow();
  }

  function release() {
    window.removeEventListener('pointermove', move);
    window.removeEventListener('pointerup', end);
    window.removeEventListener('pointercancel', cancel);
    window.removeEventListener('keydown', key, true);
    clearInterval(drag.timer);
  }

  function over() { drag = null; App.dragging = false; App.emit('dropped'); }

  // 滑到定位，再把清單交還
  function settle() {
    release();
    if (!drag.moved) { over(); return; }
    var d = drag, rows = d.rows, me = rows[d.from], y = 0, j;
    for (j = d.from + 1; j <= d.to; j++) y += rows[j].h;
    for (j = d.from - 1; j >= d.to; j--) y -= rows[j].h;
    me.el.classList.add('settling');
    shift(me.el, y);
    setTimeout(function () {
      d.box.classList.remove('drag-list');
      me.el.classList.remove('dragging', 'settling');
      rows.forEach(function (r) { shift(r.el, 0); });
      drag = null;
      App.dragging = false;
      if (d.to !== d.from) d.done(d.from, d.to);
      App.emit('dropped');
    }, SETTLE);
  }

  // 列跟著滑鼠，放開時會變成點了那一列：這一下不算
  function swallow(e) { e.stopPropagation(); e.preventDefault(); }
  function end() {
    if (drag.moved) {
      window.addEventListener('click', swallow, true);
      setTimeout(function () { window.removeEventListener('click', swallow, true); }, 0);
    }
    settle();
  }
  function cancel() { if (drag.moved) arrange(drag.from); settle(); }
  function key(e) { if (e.key === 'Escape') { e.stopPropagation(); cancel(); } }

  App.dragRow = function (e, row, box, sel, done) {
    if (e.button !== 0 || drag) return;
    e.preventDefault();
    e.stopPropagation();
    if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
    drag = { row: row, box: box, sel: sel, done: done, y0: e.clientY, y: e.clientY, moved: false, timer: setInterval(scroll, 30) };
    App.dragging = true;         // 拖曳中不重畫清單，放開後補（'dropped'）
    drag.start = pos();
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', end);
    window.addEventListener('pointercancel', cancel);
    window.addEventListener('keydown', key, true);
  };
})();
