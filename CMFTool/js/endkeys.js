/* CMF Tool — 畫標註時，在工作區按 Enter、Esc 或右鍵結束這條線
 *
 * 焦點在工作區時面板收不到鍵盤和滑鼠，鋼筆工具按 Esc、右鍵也不會結束路徑，
 * 所以新增期間在背景開一個小程式（scripts/endkeys.ps1）看這三個鍵，結束新增就關掉。
 *
 *   App.endKeys.start(onKey, onReady)：按了就呼叫 onKey；onReady(能不能用)。Mac 或開不起來 = false，改用面板的按鈕
 *   App.endKeys.stop() */
(function () {
  'use strict';

  var App = window.CMFApp, child = null;
  var req = typeof cep_node !== 'undefined' && cep_node.require ? cep_node.require : typeof require === 'function' ? require : null;

  function stop() {
    var c = child;
    child = null;
    if (!c) return;
    try { c.stdin.end('quit\n'); } catch (e) {}
  }

  function start(onKey, onReady) {
    stop();
    var me = null, buffer = '';
    function fail() {
      if (child !== me || !me) return;
      child = null;
      onReady(false);
    }
    try {
      if (!req || req('os').platform() !== 'win32') { onReady(false); return; }
      var file = req('path').join(new CSInterface().getSystemPath(SystemPath.EXTENSION), 'scripts', 'endkeys.ps1');
      me = child = req('child_process').spawn('powershell.exe',
        ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', file], { windowsHide: true });
    } catch (e) { onReady(false); return; }
    me.on('error', fail);
    me.on('exit', fail);
    me.stdin.on('error', function () {});
    me.stdout.on('data', function (d) {
      buffer += d;
      var lines = buffer.split(/\r?\n/);
      buffer = lines.pop();
      lines.forEach(function (s) {
        if (child !== me) return;
        if (s === 'ready') onReady(true); else if (s) onKey(s);
      });
    });
  }

  window.addEventListener('unload', stop);
  App.endKeys = { start: start, stop: stop };
})();
