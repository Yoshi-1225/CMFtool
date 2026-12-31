/* CMF Tool — 數字欄位：中文輸入法開著也能直接打數字
 *
 * 注音等中文輸入法開著時，數字鍵會變成ㄅㄉˇˋ…進入組字，數字欄位收不到數字。
 * Chromium 在不能編輯的欄位上不啟用輸入法，所以數字欄位取得焦點時設成唯讀，
 * 按鍵就會以原本的字元進來；按下的當下暫時解除唯讀，讓瀏覽器照常插入、刪除、移動游標、
 * 複製貼上，處理完馬上鎖回去。唯讀時瀏覽器不畫游標，所以自己畫一條。
 *
 * 套用的欄位：
 *   <input type="number">：轉成文字欄位並加上 data-num（數字欄位讀不到游標位置），↑↓ 照 step 加減，
 *     Shift 一次 10 格；只接受數字、小數點、正負號。其他程式用 App.isNum(el) 判斷。
 *   有 inputmode="decimal" 或 data-ime="off" 的文字欄位（可以帶單位，例如 150mm、1:2）。
 * 之後才加入的欄位（例如編號表）也會自動套用。全形數字會換成半形。
 * 數字欄位也可以用滑鼠改：左右拖曳、點進去後轉滾輪（見最後的「滑鼠」）。
 */
(function () {
  'use strict';

  var App = window.CMFApp;
  var LOCK = 'data-ime-lock';   // 這個欄位現在由這裡鎖成唯讀
  var NUM_KEYS = /^[0-9.,+\-eE]$/;
  var FULL = /[０-９．－＋：，]/g;   // ０-９ ． － ＋ ： ，

  App.isNum = function (el) { return !!el && el.tagName === 'INPUT' && el.hasAttribute('data-num'); };

  function applies(el) {
    return !!el && el.tagName === 'INPUT' && !el.disabled &&
      (el.hasAttribute('data-num') || el.getAttribute('inputmode') === 'decimal' || el.getAttribute('data-ime') === 'off');
  }

  function isLocked(el) { return !!el && el.nodeType === 1 && el.hasAttribute(LOCK); }

  // type="number" → 文字欄位（step、min、max 屬性留著，↑↓ 用）
  function convert(el) {
    if (el.type !== 'number') return;
    var v = el.value;
    el.type = 'text';
    el.value = v;
    el.setAttribute('data-num', '');
    el.setAttribute('inputmode', 'decimal');
    el.setAttribute('spellcheck', 'false');
    el.setAttribute('autocomplete', 'off');
  }

  Array.prototype.forEach.call(document.querySelectorAll('input[type=number]'), convert);
  new MutationObserver(function (list) {
    list.forEach(function (m) {
      Array.prototype.forEach.call(m.addedNodes, function (n) {
        if (n.nodeType !== 1) return;
        if (n.tagName === 'INPUT') convert(n);
        else Array.prototype.forEach.call(n.querySelectorAll('input[type=number]'), convert);
      });
    });
  }).observe(document.body, { childList: true, subtree: true });

  /* ---------- 自己畫的游標 ---------- */
  var caret = document.createElement('div');
  caret.className = 'ime-caret';
  caret.hidden = true;
  document.body.appendChild(caret);
  var measure = document.createElement('canvas').getContext('2d');

  function placeCaret() {
    var el = document.activeElement;
    if (!isLocked(el) || !el.readOnly || el.selectionStart !== el.selectionEnd) { caret.hidden = true; return; }
    var cs = getComputedStyle(el), r = el.getBoundingClientRect();
    measure.font = cs.fontStyle + ' ' + cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
    var padL = parseFloat(cs.paddingLeft) + parseFloat(cs.borderLeftWidth);
    var padR = parseFloat(cs.paddingRight) + parseFloat(cs.borderRightWidth);
    var inner = r.width - padL - padR, text = el.value;
    var full = measure.measureText(text).width, before = measure.measureText(text.slice(0, el.selectionStart)).width;
    var off = 0;
    if (full < inner) off = cs.textAlign === 'center' ? (inner - full) / 2 : /right|end/.test(cs.textAlign) ? inner - full : 0;
    var x = Math.round(r.left + padL + off + before - el.scrollLeft);
    var h = Math.round(parseFloat(cs.fontSize) * 1.3);
    caret.style.left = x + 'px';
    caret.style.top = Math.round(r.top + (r.height - h) / 2) + 'px';
    caret.style.height = h + 'px';
    caret.hidden = x < r.left + padL - 1 || x > r.right - padR + 1;
    caret.classList.remove('blink');
    void caret.offsetWidth;   // 重新開始閃爍，打字時游標保持顯示
    caret.classList.add('blink');
  }

  function placeSoon() { setTimeout(placeCaret, 0); }

  /* ---------- 按鍵不要傳給 Illustrator ---------- */
  // CEP：焦點不在可以打字的欄位時，按鍵也會傳給 Illustrator（數字鍵台會被當成方向鍵移動物件、
  // Backspace 會刪掉選取的物件、字母會切換工具）。鎖住的欄位是唯讀的，所以編輯期間跟 CEP 登記
  // 這些按鍵由面板自己處理（CSInterface.registerKeyEventsInterest），離開欄位就取消。
  var cep = window.__adobe_cep__;
  var KEY_INTEREST = (function () {
    var mac = /^Mac/.test(navigator.platform), list = [], i;
    function add(codes, mods) {
      codes.forEach(function (c) {
        (mods || [{}]).forEach(function (m) {
          var o = { keyCode: c };
          for (var k in m) o[k] = m[k];
          list.push(o);
        });
      });
    }
    var plainShift = [{}, { shiftKey: true }], cmd = mac ? 'metaKey' : 'ctrlKey', edit = {}, editShift = {};
    edit[cmd] = true; editShift[cmd] = true; editShift.shiftKey = true;
    if (mac) {
      // Mac 虛擬鍵碼：字母、數字列、數字鍵台、符號、空白、刪除、方向、Home/End、Return、Tab、Esc
      var keys = [];
      for (i = 0; i <= 50; i++) if (i !== 10) keys.push(i);
      add(keys.concat([51, 53, 65, 67, 69, 75, 76, 78, 81, 82, 83, 84, 85, 86, 87, 88, 89, 91, 92, 115, 117, 119, 123, 124, 125, 126]), plainShift);
      add([0, 6, 7, 8, 9, 51, 117, 123, 124], [edit]);         // ⌘A ⌘Z ⌘X ⌘C ⌘V、刪字、到行首行尾
      add([6, 123, 124], [editShift]);                          // ⌘⇧Z、選到行首行尾
    } else {
      // Windows 虛擬鍵碼：Backspace Tab Enter Esc 空白 End Home 方向 Delete、數字、字母、數字鍵台、符號
      var win = [8, 9, 13, 27, 32, 35, 36, 37, 38, 39, 40, 46];
      for (i = 48; i <= 57; i++) win.push(i);
      for (i = 65; i <= 90; i++) win.push(i);
      for (i = 96; i <= 111; i++) win.push(i);
      for (i = 186; i <= 192; i++) win.push(i);
      for (i = 219; i <= 222; i++) win.push(i);
      add(win, plainShift);
      add([65, 67, 86, 88, 89, 90, 8, 46, 35, 36, 37, 39], [edit]);   // Ctrl+A C V X Y Z、刪字、跳字、行首行尾
      add([90, 35, 36, 37, 39], [editShift]);
    }
    return JSON.stringify(list);
  })();

  var claimed = false;
  function claimKeys(on) {
    if (on === claimed || !cep || typeof cep.registerKeyEventsInterest !== 'function') return;
    try { cep.registerKeyEventsInterest(on ? KEY_INTEREST : ''); claimed = on; } catch (e) {}
  }

  /* ---------- 鎖定 / 暫時解鎖 ---------- */
  var pending = null;   // 暫時解鎖、等這次按鍵處理完的欄位

  function relock() {
    var el = pending;
    pending = null;
    if (el && isLocked(el) && document.activeElement === el) el.readOnly = true;
    placeCaret();
  }

  document.addEventListener('focusin', function (e) {
    var el = e.target;
    if (!applies(el) || (el.readOnly && !isLocked(el))) return;   // 原本就唯讀的欄位不動
    el.setAttribute(LOCK, '');
    el.readOnly = true;
    claimKeys(true);
    placeSoon();
  });

  document.addEventListener('focusout', function (e) {
    var el = e.target;
    if (!isLocked(el)) return;
    el.removeAttribute(LOCK);
    el.readOnly = false;
    if (pending === el) pending = null;
    caret.hidden = true;
    claimKeys(false);
  });

  function stepOf(el) { return parseFloat(el.getAttribute('step')) || 1; }

  // 限制在 min、max 之間，去掉浮點數的尾數
  function clampNum(el, v) {
    var min = parseFloat(el.getAttribute('min')), max = parseFloat(el.getAttribute('max'));
    if (isFinite(min) && v < min) v = min;
    if (isFinite(max) && v > max) v = max;
    return Math.round(v * 1e6) / 1e6;
  }

  function step(el, dir, times) {
    var v = parseFloat(el.value), min = parseFloat(el.getAttribute('min'));
    el.value = String(clampNum(el, isFinite(v) ? v + dir * stepOf(el) * times : (isFinite(min) ? min : 0)));
    el.setSelectionRange(el.value.length, el.value.length);
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    placeCaret();
  }

  // 先於欄位自己的處理（捕獲階段）
  document.addEventListener('keydown', function (e) {
    var el = e.target;
    if (!isLocked(el)) return;
    var plain = !e.ctrlKey && !e.metaKey && !e.altKey;
    if (App.isNum(el) && plain && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
      e.preventDefault();
      step(el, e.key === 'ArrowUp' ? 1 : -1, e.shiftKey ? 10 : 1);
      return;
    }
    if (e.key === 'Tab' || e.key === 'Escape') return;
    var printable = e.key.length === 1 && plain;
    if (printable && App.isNum(el) && !NUM_KEYS.test(e.key)) { e.preventDefault(); return; }
    el.readOnly = false;
    caret.hidden = true;
    pending = el;
    // 字元在 keydown 之後才插入：等 input 事件（或放開按鍵）再鎖；其他按鍵的預設動作在 keydown 就做完了
    if (!printable) setTimeout(relock, 0);
  }, true);

  document.addEventListener('input', function (e) {
    var el = e.target;
    if (!isLocked(el)) return;
    if (!e.isComposing && FULL.test(el.value)) {
      var pos = el.selectionStart;
      el.value = el.value.replace(FULL, function (c) {
        var code = c.charCodeAt(0);
        return code >= 0xFF10 && code <= 0xFF19 ? String(code - 0xFF10) : { '．': '.', '－': '-', '＋': '+', '：': ':', '，': ',' }[c];
      });
      el.setSelectionRange(pos, pos);
    }
    if (pending === el) relock(); else placeCaret();
  }, true);

  document.addEventListener('keyup', function (e) {
    if (!isLocked(e.target)) return;
    if (pending === e.target) relock(); else placeCaret();
  }, true);

  ['mouseup', 'select'].forEach(function (name) {
    document.addEventListener(name, function (e) { if (isLocked(e.target)) placeSoon(); }, true);
  });
  document.addEventListener('selectionchange', function () { if (isLocked(document.activeElement)) placeCaret(); });
  window.addEventListener('scroll', function () { if (!caret.hidden) placeCaret(); }, true);
  window.addEventListener('resize', function () { if (!caret.hidden) placeCaret(); });

  /* ---------- 滑鼠：左右拖曳、滾輪 ---------- */
  // 數字欄位（data-num）：
  //   還沒點進去的格子上按住左右拖曳：每 DRAG_PX 一格（step），往右加、往左減；只點一下沒有拖 = 點進格子、選取整個數字
  //   點進格子後轉滾輪：一格加減一個 step，往上加；格子沒點進去時滾輪照常捲動面板，捲動時才不會不小心改到
  //   Shift ×10，Alt ×0.1（沒有 step 屬性的整數欄位不 ×0.1）；拖曳中按 Esc 回到原本的數字
  // 拖曳中只送 input（預覽、面板的設定跟著變），放開才送一次 change（存檔、自動同步），跟打完字按 Enter 一樣。
  // 不要這樣改的欄位加 data-scrub="off"（例如編號表：改了就會重新編號）
  // 拖曳把手：有 data-scrub-for="欄位 id" 的元素（例如標註的圖上的部位），按住左右拖曳改那個欄位，
  //   滑鼠旁邊顯示 data-scrub-label 和數值；只點一下照常是 click（不會點進欄位）
  //   把手裡按到的東西有 data-scrub-dir="x,y"（畫面上的方向，y 往下）時，改成沿那個方向拖曳 = 加，
  //   data-scrub-px = 數值 1 在 SVG 裡是多長：拖的東西跟著滑鼠走（例如尺寸線離物件的距離）
  var DRAG_PX = 4, WHEEL_NOTCH = 30;
  var drag = null;   // { el, handle, cap, id, x0, x, acc, v, start, slop, moved }
  var tip = document.createElement('div');
  tip.className = 'scrub-tip';
  tip.hidden = true;
  document.body.appendChild(tip);
  var eatClick = false;   // 拖過把手之後，放開時的 click 不算（不然會打開設定）

  function scrubbable(el) {
    return App.isNum(el) && !el.disabled && el.getAttribute('data-scrub') !== 'off' && (!el.readOnly || isLocked(el));
  }

  // 沿著方向拖的把手：{ x, y, px: 每一格幾 px }；不是的話 null（左右拖）
  function dirOf(t, el) {
    var g = t.closest('[data-scrub-dir]'), svg = g && g.ownerSVGElement, m = svg && svg.getScreenCTM();
    if (!m) return null;
    var d = g.getAttribute('data-scrub-dir').split(',').map(parseFloat);
    return { x: d[0], y: d[1], px: Math.max(0.5, parseFloat(g.getAttribute('data-scrub-px')) * m.a * stepOf(el)) };
  }
  // 從按下的地方拖了多遠（沿著方向）
  function travel(d, e) { return d.dir ? (e.clientX - d.x0) * d.dir.x + (e.clientY - d.y0) * d.dir.y : e.clientX - d.x0; }

  // 正在拖哪個欄位的把手（還沒開始拖、不是把手 = 空字串）
  App.scrubbing = function () { return drag && drag.moved && drag.handle ? drag.el.id : ''; };

  function factor(el, e) { return e.shiftKey ? 10 : e.altKey && el.hasAttribute('step') ? 0.1 : 1; }

  function fire(el, type) { el.dispatchEvent(new Event(type, { bubbles: true })); }

  // 按的是還沒點進去的數字欄位，或拖曳把手（它對應的欄位）
  function sourceOf(t) {
    if (scrubbable(t) && document.activeElement !== t) return { el: t, handle: null };
    var h = t.closest && t.closest('[data-scrub-for]'), el = h && document.getElementById(h.getAttribute('data-scrub-for'));
    return el && App.isNum(el) && !el.disabled ? { el: el, handle: h } : null;
  }

  document.addEventListener('pointerdown', function (e) {
    eatClick = false;
    if (drag && !drag.moved) drag = null;   // 上一次按下沒收到放開（還沒開始拖）：當作沒按過
    var src = !drag && e.button === 0 && !e.ctrlKey && !e.metaKey && sourceOf(e.target);
    if (!src) return;
    var el = src.el, v = parseFloat(el.value), min = parseFloat(el.getAttribute('min'));
    // 把手所在的 SVG 會重畫，滑鼠要抓在不會換掉的 SVG 本身；而且等開始拖了才抓，只點一下時 click 才會落在部位上
    var cap = src.handle ? src.handle.ownerSVGElement || src.handle : el;
    drag = { el: el, handle: src.handle, cap: cap, id: e.pointerId, x0: e.clientX, y0: e.clientY, x: 0, acc: 0,
      dir: src.handle ? dirOf(e.target, el) : null, start: el.value, moved: false,
      v: isFinite(v) ? v : isFinite(min) ? min : 0, slop: e.pointerType === 'mouse' ? 3 : 6 };   // 繪圖筆點一下會抖，多留一點
    if (!src.handle) { try { cap.setPointerCapture(e.pointerId); } catch (err) {} }
  }, true);

  // 按下時先不點進格子、不選字，放開時沒拖過才點進去
  document.addEventListener('mousedown', function (e) { if (drag && (drag.handle || e.target === drag.el)) e.preventDefault(); }, true);

  function showTip(d, e) {
    var unit = d.handle.getAttribute('data-scrub-unit') || '';
    tip.textContent = (d.handle.getAttribute('data-scrub-label') || '') + ' ' + d.el.value + (unit ? ' ' + unit : '');
    tip.hidden = false;
    var w = tip.offsetWidth, h = tip.offsetHeight, vw = document.documentElement.clientWidth;
    tip.style.left = Math.max(4, Math.min(e.clientX + 14, vw - w - 4)) + 'px';
    tip.style.top = Math.max(4, e.clientY - h - 10) + 'px';
  }

  document.addEventListener('pointermove', function (e) {
    if (!drag || e.pointerId !== drag.id) return;
    if (!drag.moved) {
      if (Math.abs(e.clientX - drag.x0) + Math.abs(e.clientY - drag.y0) > drag.slop * 2) drag.slid = true;   // 往別的方向拖：不改數值，也不算點一下
      if (Math.abs(travel(drag, e)) < drag.slop) return;
      drag.moved = true;
      document.documentElement.classList.add('scrubbing');
      if (drag.dir) document.documentElement.classList.add(Math.abs(drag.dir.x) < 0.01 ? 'scrub-y' : Math.abs(drag.dir.y) < 0.01 ? 'scrub-x' : 'scrub-xy');
      if (drag.handle) { try { drag.cap.setPointerCapture(drag.id); } catch (err) {} }
    }
    var at = travel(drag, e), px = drag.dir ? drag.dir.px : DRAG_PX;
    drag.acc += at - drag.x;
    drag.x = at;
    var n = drag.acc > 0 ? Math.floor(drag.acc / px) : Math.ceil(drag.acc / px);
    if (!n) return;
    drag.acc -= n * px;
    var v = clampNum(drag.el, drag.v + n * stepOf(drag.el) * factor(drag.el, e));
    if (v === drag.v) return;
    drag.v = v;
    drag.el.value = String(v);
    fire(drag.el, 'input');
    if (drag.handle) showTip(drag, e);
  }, true);

  // cancel：按了 Esc，回到原本的數字
  function endDrag(cancel) {
    var d = drag;
    if (!d) return;
    drag = null;
    document.documentElement.classList.remove('scrubbing', 'scrub-x', 'scrub-y', 'scrub-xy');
    tip.hidden = true;
    try { d.cap.releasePointerCapture(d.id); } catch (err) {}
    if (d.handle && (d.moved || d.slid)) {
      eatClick = true;
      if (!cancel) setTimeout(function () { eatClick = false; }, 0);   // 按 Esc 時滑鼠還沒放開：等那一次 click
    }
    if (cancel) {
      if (d.el.value !== d.start) { d.el.value = d.start; fire(d.el, 'input'); }
    } else if (d.moved) {
      if (d.el.value !== d.start) fire(d.el, 'change');
    } else if (!d.handle) {
      d.el.focus();
      d.el.select();
    }
  }

  document.addEventListener('click', function (e) {
    if (eatClick) { eatClick = false; e.stopPropagation(); e.preventDefault(); }
  }, true);

  document.addEventListener('pointerup', function (e) { if (drag && e.pointerId === drag.id) endDrag(false); }, true);
  document.addEventListener('pointercancel', function (e) { if (drag && e.pointerId === drag.id) endDrag(false); }, true);
  // 拖曳中失去滑鼠（例如切到別的視窗）：照放開處理
  document.addEventListener('lostpointercapture', function (e) { if (drag && drag.moved && e.pointerId === drag.id) endDrag(false); }, true);
  document.addEventListener('keydown', function (e) {
    if (drag && e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); endDrag(true); }
  }, true);

  var wheelAcc = 0, wheelEl = null, wheelAt = 0;
  document.addEventListener('wheel', function (e) {
    var el = e.target;
    if (!scrubbable(el) || document.activeElement !== el) return;
    e.preventDefault();
    var d = e.deltaY || e.deltaX;   // Shift + 滾輪在 Chromium 是左右捲動
    if (e.deltaMode === 1) d *= 33; else if (e.deltaMode === 2) d *= 300;
    if (el !== wheelEl || e.timeStamp - wheelAt > 250) wheelAcc = 0;
    wheelEl = el;
    wheelAt = e.timeStamp;
    wheelAcc += d;
    if (Math.abs(wheelAcc) < WHEEL_NOTCH) return;   // 觸控板一點一點捲：累積到一格
    step(el, wheelAcc < 0 ? 1 : -1, factor(el, e));
    wheelAcc = 0;
  }, { capture: true, passive: false });
})();
