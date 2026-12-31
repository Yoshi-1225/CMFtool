/* CMF Tool — 表格分頁：像 Excel 一樣選好幾格，一次改（面板寬、一列攤開成一行時）
 *
 * 選：按住拖過好幾格、Shift + 點（或 Shift + 方向鍵）選範圍、Ctrl + 點加選、點欄位標題選整欄。Esc 取消。
 * 改：游標留在第一格（anchor），在那一格打字、選下拉選項、貼上一個值，其他選到的格子跟著變；
 *     Delete 全部清空，Ctrl + C 複製成可以貼到 Excel 的格式。
 *
 *   var cs = App.cellSelect({ list, keys, wide(), get(n, k), put(n, k, 值), done(幾格), pick(input) })
 *     list：清單（.trow[data-n] 裡的 .tf input[data-k]）；keys：欄位的順序；put：改一格（連畫面）；
 *     done：選的範圍變了；pick：選好了，游標在這一格（打開下拉選項）
 *   cs.count()：選了幾格（一格以下 = 0）；cs.others(n, k)：n、k 在選的範圍裡時，其他選到的格子 [[n, k], ...]
 *   cs.boxOf(input)：下拉選項要避開的範圍；cs.key(e, n, k)：處理按鍵，處理了回傳 true；cs.rows()、cs.first()：貼上用；cs.clear() */
(function () {
  'use strict';

  window.CMFApp.cellSelect = function (o) {
    var list = o.list, cells = {}, size = 0, anchor = null, head = null, down = null;

    function rowNums() { return Array.prototype.map.call(list.querySelectorAll('.trow'), function (e) { return +e.getAttribute('data-n'); }); }
    function inputOf(c) { return c && list.querySelector('.trow[data-n="' + c.n + '"] input[data-k="' + c.k + '"]'); }
    function cellOf(input) { return { n: +input.closest('.trow').getAttribute('data-n'), k: input.getAttribute('data-k') }; }
    function id(c) { return c.n + '|' + c.k; }
    function same(a, b) { return !!a && !!b && a.n === b.n && a.k === b.k; }

    function paint() {
      Array.prototype.forEach.call(list.querySelectorAll('.tf'), function (box) {
        var input = box.querySelector('input[data-k]');
        box.classList.toggle('sel', size > 1 && !!cells[id(cellOf(input))]);
      });
      o.done(size > 1 ? size : 0);
    }

    function clear() {
      var had = size > 1;
      cells = {};
      size = 0;
      head = null;
      if (had) paint();
    }

    // a 到 b 的長方形
    function range(a, b) {
      var ns = rowNums(), r0 = ns.indexOf(a.n), r1 = ns.indexOf(b.n), c0 = o.keys.indexOf(a.k), c1 = o.keys.indexOf(b.k), r, c;
      if (r0 < 0 || r1 < 0) return;
      cells = {};
      size = 0;
      for (r = Math.min(r0, r1); r <= Math.max(r0, r1); r++) {
        for (c = Math.min(c0, c1); c <= Math.max(c0, c1); c++) { cells[ns[r] + '|' + o.keys[c]] = true; size++; }
      }
      head = b;
      paint();
    }

    // 選好了：游標回到第一格，原本的字全選，直接打字就換掉
    function settle() {
      var input = inputOf(anchor);
      if (!input) return;
      input.focus();
      input.select();
      var one = Object.keys(cells).every(function (x) { return x.split('|')[1] === anchor.k; });
      if (one) o.pick(input);
    }

    // 滑鼠在哪一格：用位置找，下拉選項蓋住格子時也找得到
    function cellAt(x, y) {
      var rows = list.querySelectorAll('.trow'), i, j, b, boxes, row = null;
      for (i = 0; i < rows.length; i++) {
        b = rows[i].getBoundingClientRect();
        if (y < b.bottom || i === rows.length - 1) { row = rows[i]; break; }
      }
      if (!row) return null;
      boxes = row.querySelectorAll('.tf');
      for (j = 0; j < boxes.length; j++) if (x < boxes[j].getBoundingClientRect().right || j === boxes.length - 1) return cellOf(boxes[j].querySelector('input[data-k]'));
      return null;
    }

    function onDown(e) {
      var input = e.target;
      if (e.button !== 0 || !o.wide() || input.tagName !== 'INPUT' || !input.getAttribute('data-k')) return;
      var c = cellOf(input), a = anchor && inputOf(anchor) === document.activeElement ? anchor : null;
      if (e.shiftKey && a) {
        e.preventDefault();
        range(a, c);
        settle();
      } else if ((e.ctrlKey || e.metaKey) && a) {
        e.preventDefault();
        if (!size) { cells[id(a)] = true; size = 1; }
        if (!cells[id(c)]) { cells[id(c)] = true; size++; }
        else if (!same(a, c)) { delete cells[id(c)]; size--; }
        head = c;
        paint();
        settle();
      } else {
        clear();
        anchor = c;
        down = { c: c, input: input, on: false };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      }
    }
    function onMove(e) {
      if (!down) return;
      if (!(e.buttons & 1)) { onUp(); return; }
      var c = cellAt(e.clientX, e.clientY);
      if (!c || (!down.on && same(c, down.c)) || (down.on && same(c, head))) return;    // 還在同一格：照常選文字
      if (!down.on) { down.on = true; list.classList.add('selecting'); o.done(0, true); }
      range(down.c, c);
    }
    function onUp() {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      list.classList.remove('selecting');
      var d = down;
      down = null;
      if (d && d.on) { if (size > 1) settle(); else clear(); }
    }

    // 欄位標題：選整欄
    function onHead(e) {
      var k = e.target.getAttribute && e.target.getAttribute('data-col'), ns = rowNums();
      if (!k || !ns.length || !o.wide()) return;
      e.preventDefault();
      clear();
      anchor = { n: ns[0], k: k };
      range(anchor, { n: ns[ns.length - 1], k: k });
      settle();
    }

    list.addEventListener('mousedown', onDown);
    list.addEventListener('mousedown', onHead);
    // 格子裡的字已經選起來時，瀏覽器會當成在拖曳那段文字，收不到放開滑鼠
    list.addEventListener('dragstart', function (e) { if (o.wide()) e.preventDefault(); });
    // 用 Tab、Enter 到別的格子：不再是多選
    list.addEventListener('focusin', function (e) {
      if (!e.target.getAttribute('data-k')) return;
      var c = cellOf(e.target);
      if (down || same(c, anchor)) return;
      clear();
      anchor = c;
    });

    function table() {
      var ns = rowNums().filter(function (n) { return o.keys.some(function (k) { return cells[n + '|' + k]; }); });
      var ks = o.keys.filter(function (k) { return ns.some(function (n) { return cells[n + '|' + k]; }); });
      return ns.map(function (n) {
        return ks.map(function (k) {
          var v = cells[n + '|' + k] ? String(o.get(n, k)) : '';
          return /["\t\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
        }).join('\t');
      }).join('\r\n');
    }
    function empty() { Object.keys(cells).forEach(function (x) { var p = x.split('|'); o.put(+p[0], p[1], ''); }); }

    function onCopy(e) {
      if (size < 2) return;
      e.preventDefault();
      e.clipboardData.setData('text/plain', table());
      if (e.type === 'cut') empty();
    }
    list.addEventListener('copy', onCopy);
    list.addEventListener('cut', onCopy);

    var STEP = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

    return {
      count: function () { return size > 1 ? size : 0; },
      clear: clear,
      others: function (n, k) {
        if (size < 2 || !cells[n + '|' + k]) return [];
        return Object.keys(cells).filter(function (x) { return x !== n + '|' + k; }).map(function (x) { var p = x.split('|'); return [+p[0], p[1]]; });
      },
      rows: function () { return rowNums().filter(function (n) { return o.keys.some(function (k) { return cells[n + '|' + k]; }); }); },
      // 下拉選項要避開的範圍：這一格；選了好幾格時是這一欄選到的全部
      boxOf: function (input) {
        var b = input.getBoundingClientRect(), k = input.getAttribute('data-k'), out = { left: b.left, width: b.width, top: b.top, bottom: b.bottom };
        if (size > 1) Object.keys(cells).forEach(function (x) {
          var p = x.split('|'), c = p[1] === k && inputOf({ n: +p[0], k: k });
          if (!c) return;
          b = c.getBoundingClientRect();
          out.top = Math.min(out.top, b.top);
          out.bottom = Math.max(out.bottom, b.bottom);
        });
        return out;
      },
      first: function () {
        var ns = this.rows();
        return size < 2 ? null : { n: ns[0], k: o.keys.filter(function (k) { return ns.some(function (n) { return cells[n + '|' + k]; }); })[0] };
      },
      key: function (e, n, k) {
        var s = STEP[e.key], input = e.target;
        // Shift + ↑↓ 開始選；← → 平常是選文字，已經選了好幾格時才是加寬
        if (s && e.shiftKey && !e.altKey && !e.ctrlKey && o.wide() && (s[0] || size > 1)) {
          e.preventDefault();
          var from = size > 1 && head ? head : { n: n, k: k }, ns = rowNums(), r = ns.indexOf(from.n) + s[0], c = o.keys.indexOf(from.k) + s[1];
          anchor = { n: n, k: k };
          if (r >= 0 && r < ns.length && c >= 0 && c < o.keys.length) range(anchor, { n: ns[r], k: o.keys[c] });
          if (size < 2) clear();
          settle();
          return true;
        }
        if (size < 2) return false;
        if (e.key === 'Escape') { e.preventDefault(); clear(); return true; }
        if ((e.key === 'Delete' || e.key === 'Backspace') && input.selectionStart === 0 && input.selectionEnd === input.value.length) {
          e.preventDefault();
          empty();
          return true;
        }
        return false;
      }
    };
  };
})();
