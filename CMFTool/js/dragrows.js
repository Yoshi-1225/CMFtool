/* CMF Tool — 清單的列拖曳排序（標註、表格分頁共用）
 *
 *   App.dragRow(e, row, box, sel, done)：在把手的 pointerdown 呼叫。box = 清單，sel = 列的選擇器；
 *   放開時呼叫 done(原本第幾列, 移到第幾列)，都從 0 算；沒有移動、按 Esc 就不呼叫。
 *   清單自己會捲動時，拖到上下邊緣會跟著捲。 */
(function () {
  'use strict';

  var drag = null;

  function rows() { return Array.prototype.slice.call(drag.box.querySelectorAll(drag.sel)); }

  function mark() {
    var els = rows(), at = els.length;
    for (var i = 0; i < els.length; i++) {
      var b = els[i].getBoundingClientRect();
      if (drag.y < (b.top + b.bottom) / 2) { at = i; break; }
    }
    drag.at = at;
    els.forEach(function (x, j) {
      x.classList.toggle('drop-before', j === at);
      x.classList.toggle('drop-after', at === els.length && j === at - 1);
    });
  }

  function scroll() {
    if (!drag || !drag.moved) return;
    var b = drag.box.getBoundingClientRect(), d = drag.y < b.top + 16 ? -5 : drag.y > b.bottom - 16 ? 5 : 0, was = drag.box.scrollTop;
    if (!d) return;
    drag.box.scrollTop = was + d;
    if (drag.box.scrollTop !== was) mark();
  }

  function move(e) {
    drag.y = e.clientY;
    if (!drag.moved && Math.abs(e.clientY - drag.y0) < 4) return;
    if (!drag.moved) { drag.moved = true; drag.row.classList.add('dragging'); }
    mark();
  }

  function stop() {
    window.removeEventListener('pointermove', move);
    window.removeEventListener('pointerup', end);
    window.removeEventListener('pointercancel', stop);
    window.removeEventListener('keydown', key, true);
    clearInterval(drag.timer);
    rows().forEach(function (x) { x.classList.remove('drop-before', 'drop-after', 'dragging'); });
    var d = drag;
    drag = null;
    return d;
  }

  function key(e) { if (e.key === 'Escape') { e.stopPropagation(); stop(); } }

  function end() {
    var from = rows().indexOf(drag.row), d = stop(), to = d.at > from ? d.at - 1 : d.at;
    if (d.moved && from >= 0 && to !== from) d.done(from, to);
  }

  window.CMFApp.dragRow = function (e, row, box, sel, done) {
    if (e.button !== 0 || drag) return;
    e.preventDefault();
    e.stopPropagation();
    if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
    drag = { row: row, box: box, sel: sel, done: done, y0: e.clientY, y: e.clientY, at: -1, moved: false, timer: setInterval(scroll, 30) };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', end);
    window.addEventListener('pointercancel', stop);
    window.addEventListener('keydown', key, true);
  };
})();
