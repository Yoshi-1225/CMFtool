/* CMF Tool — 表格分頁：在零件清單上點兩下，面板放大（一列攤開成一行）；目前的工作區沒有表格、切到其他分頁時縮回原本的大小
 *
 * 用 CEP 的 resizeContent，只有浮動的面板改得了；停靠的面板 Illustrator 不理，就維持原樣（表格用窄的排法）。
 * 放大後自己又拉過寬度：下次放大到那個寬度。進表格分頁之前本來就夠寬：不用放大，離開一樣縮回窄的寬度。
 * 切到表格分頁時維持窄的，不自動放大。點面板外面（回去做圖）時縮起來。
 * 放大前的大小存起來，重新載入外掛、重開 Illustrator 之後離開表格分頁一樣縮得回去。 */
(function () {
  'use strict';

  var App = window.CMFApp;
  var cep = window.__adobe_cep__;
  if (!cep || !cep.resizeContent) return;

  var KEY = 'cmftool:panelSize';
  var WIDE = 700;             // 表格攤開成一行的寬度，跟 css 的 @media (min-width: 700px) 一樣
  var FIRST = 820;            // 第一次放大到多寬
  var NARROW = 280;           // 不知道原本多寬時縮回這個寬度（manifest 的預設）

  // on：表格分頁放大中 { w0, h0：放大前的大小；w1, h1：放大後的大小 }；width：使用者自己拉的寬度
  // base：上次縮回去的目標 { w, h }。Illustrator 給的大小會差 1、2 px，差一點點時當作還是原本的大小，來回切換才不會越來越大
  var st = { on: null, width: 0 };
  try { st = JSON.parse(localStorage.getItem(KEY)) || st; } catch (e) {}
  function save() { try { localStorage.setItem(KEY, JSON.stringify(st)); } catch (e) {} }

  // resizeContent 的數值 × k = 面板實際的大小。寬、高分開算：有的 Illustrator 會乘上介面縮放，或只乘其中一邊
  var kx = 1, ky = 1;
  var tab = '', busy = false, again = false, told = false;
  var big = null;             // 上次套用的是放大還是縮回。沒有換的時候，使用者自己拉的寬度不動它
  var folded = false;         // 在表格分頁先維持窄的：剛切過來，或點了外面
  var stuck = false;          // 縮不起來的面板（停靠）：不再試
  var DOCKED = '面板停靠時不能自動放大，拖出來變成浮動面板就可以';

  // 該放大嗎。還沒讀過文件 = null
  function wanted() {
    if (tab !== 'table' || folded) return false;
    var s = App.table && App.table.state();
    return s && s.loaded ? s.table : null;
  }

  function hostResize(w, h) { try { cep.resizeContent(Math.round(w / kx), Math.round(h / ky)); } catch (e) {} }

  // 等面板的大小改好（停了 80 ms 沒再變，最多等 700 ms）
  function settle(cb) {
    var t = null, max = setTimeout(fin, 700);
    function fin() { clearTimeout(t); clearTimeout(max); window.removeEventListener('resize', on); cb(); }
    function on() { clearTimeout(t); t = setTimeout(fin, 80); }
    window.addEventListener('resize', on);
  }

  // 改成 w × h。給的大小不對時照差的比例修正倍率再要，最多兩次。
  // persist：完全沒動也再要（縮回時）；不然當作改不了（停靠）
  function resizeTo(w, h, persist, cb) {
    var pw = window.innerWidth, ph = window.innerHeight, tries = 0;
    hostResize(w, h);
    settle(look);
    function look() {
      var W = window.innerWidth, H = window.innerHeight;
      var offW = Math.abs(W - w) > 3, offH = Math.abs(H - h) > 3;
      if ((!offW && !offH) || tries >= 2) { cb(); return; }
      var movedW = Math.abs(W - pw) > 2 || Math.abs(pw - w) <= 3, movedH = Math.abs(H - ph) > 2 || Math.abs(ph - h) <= 3;
      if (offW && movedW && W / w > 0.5 && W / w < 2) kx *= W / w;
      if (offH && movedH && H / h > 0.5 && H / h < 2) ky *= H / h;
      if (!persist && !(offW && movedW) && !(offH && movedH)) { cb(); return; }
      tries++;
      pw = W; ph = H;
      setTimeout(function () { hostResize(w, h); settle(look); }, 120);
    }
  }

  // 縮回去的寬度：上次窄的時候多寬，不知道就用預設
  function narrow() { return st.base && st.base.w < WIDE ? st.base.w : NARROW; }
  // 已經是寬的：當作從窄的放大過來
  function wide() { return { w0: narrow(), h0: window.innerHeight, w1: window.innerWidth, h1: window.innerHeight }; }

  function grow(cb) {
    var w0 = window.innerWidth, h0 = window.innerHeight, b = st.base;
    if (b && Math.abs(w0 - b.w) <= 6) w0 = b.w;
    if (b && Math.abs(h0 - b.h) <= 6) h0 = b.h;
    function done() {
      st.on = { w0: w0, h0: h0, w1: window.innerWidth, h1: window.innerHeight };
      save();
      cb();
    }
    if (w0 >= WIDE) { st.width = w0; st.on = wide(); save(); cb(); return; }
    resizeTo(st.width || FIRST, h0, false, function () {
      if (window.innerWidth < w0 + 6 && !told) {   // 說一次就好
        told = true;
        App.setStatus(DOCKED);
      }
      done();
    });
  }

  function shrink(cb) {
    var o = st.on || wide(), w = window.innerWidth, h = window.innerHeight;
    st.on = null;
    if (o.w1 > o.w0 + 6 && w >= WIDE && Math.abs(w - o.w1) > 6) st.width = w;      // 放大之後自己拉過
    st.base = { w: o.w0, h: Math.abs(h - o.h1) > 6 ? h : o.h0 };
    save();
    // 只看現在的寬度，不看 o.w1：Illustrator 忙的時候放大會慢一步，那時記到的還是窄的
    if (w <= o.w0 + 6) { cb(); return; }
    resizeTo(st.base.w, st.base.h, true, cb);
  }

  // 一次做一件：還在改大小時又換分頁，做完再看現在是哪一個分頁
  function apply() {
    if (busy) { again = true; return; }
    if (window.innerWidth < 100) return;           // 面板收合成圖示
    var want = wanted();
    if (want === null) return;                     // 讀好之後（'parts'）再決定
    big = want;
    var job = want ? (st.on ? null : grow) : (st.on || window.innerWidth >= WIDE ? shrink : null);
    if (!job) return;
    busy = true;
    job(function () {
      busy = false;
      if (again) { again = false; apply(); }
    });
  }

  App.on('tab', function (name) { if (name !== tab) folded = busy || window.innerWidth < WIDE; tab = name; apply(); });
  // 換工作區、建立或刪掉表格
  App.on('parts', function () { var w = wanted(); if (tab === 'table' && w !== null && w !== big) apply(); });
  window.addEventListener('resize', function () {
    var s = document.getElementById('status');
    if (told && s && s.textContent === DOCKED && window.innerWidth >= WIDE) App.setStatus('就緒');
  });

  /* ---------- 點外面縮起來，零件清單點兩下展開 ---------- */
  // 面板失去焦點、滑鼠也在外面 = 點了外面。用滴管吸色時本來就要點外面，不算
  var inside = false;
  function fold() {
    if (tab !== 'table' || stuck || busy || document.hasFocus() || App.picking || App.dragging || window.innerWidth < WIDE) return;
    folded = true;
    apply();
    setTimeout(function () { if (folded && !busy && window.innerWidth >= WIDE) { folded = false; stuck = true; } }, 2500);
  }
  function unfold() {
    if (!folded) return;
    folded = false;
    apply();
  }
  window.addEventListener('blur', function () { setTimeout(function () { if (!inside) fold(); }, 120); });
  document.documentElement.addEventListener('mouseenter', function () { inside = true; });
  // 焦點早就不在面板（例如剛吸完色），滑鼠經過又離開、沒有點：一樣縮起來
  document.documentElement.addEventListener('mouseleave', function () { inside = false; setTimeout(function () { if (!inside) fold(); }, 300); });

  // 縮著的時候，零件的那一列點兩下 = 展開面板；點一下照舊，打開那一列來改。
  // 點一下的先等一下看有沒有第二下，不然列會先打開又關掉。點 ＞ 一定是要打開那一列，不用等。
  // 不用 dblclick：面板取得焦點時清單會重畫，兩下點到的不是同一個元素就不會送
  // 第二下慢一點（半秒內，跟 Windows 一樣）也算，那時列已經先打開了
  var WAIT = 280, TWICE = 500, first = null, down = null, replay = false;
  window.addEventListener('mousedown', function (e) { down = { x: e.clientX, y: e.clientY }; }, true);
  window.addEventListener('click', function (e) {
    var head = !replay && folded && window.innerWidth < WIDE && e.target.closest && !e.target.closest('.chev') && e.target.closest('#tblRows .trow-top');
    if (!head || App.dragging || !down || Math.abs(e.clientX - down.x) + Math.abs(e.clientY - down.y) > 6) return;   // 拖曳放開的不算
    e.preventDefault();
    e.stopPropagation();
    if (first && Date.now() - first.at < TWICE && Math.abs(e.clientX - first.x) + Math.abs(e.clientY - first.y) <= 12) {
      clearTimeout(first.timer);
      first = null;
      unfold();
      return;
    }
    if (first) clearTimeout(first.timer);
    var n = head.parentNode.getAttribute('data-n');
    first = { x: e.clientX, y: e.clientY, at: Date.now(), timer: setTimeout(function () {
      var top = document.querySelector('#tblRows .trow[data-n="' + n + '"] .trow-top');
      if (!top) return;
      replay = true;
      try { top.click(); } finally { replay = false; }
    }, WAIT) };
  }, true);

  // 剛載入：等面板的大小定下來。停在表格分頁時，寬的 = 之前放大的（沒有記錄就縮回預設寬度），窄的就維持窄的
  setTimeout(function () {
    if (tab) return;                               // 已經換過分頁
    tab = document.getElementById('page-table').hidden ? 'other' : 'table';
    if (tab === 'table') {
      var w = window.innerWidth;
      if (w < WIDE) { st.on = null; folded = true; }
      else if (!st.on) { st.on = wide(); save(); }
    } else if (st.on && window.innerWidth < WIDE) st.on = null;
    apply();
  }, 400);
})();
