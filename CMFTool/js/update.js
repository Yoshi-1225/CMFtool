/* CMF Tool — 線上更新：跟 GitHub 的 main 比對檔案內容，不一樣就出現「更新」按鈕，按一下換好檔案並重新載入。
 * 比的是檔案內容（git 的 blob SHA-1），不是版本號，所以推上 main 就等於發布，不用另外改版本。 */
(function () {
  'use strict';

  var REPO = 'Yoshi-1225/CMFtool', BRANCH = 'main', DIR = 'CMFTool/';
  var API = 'https://api.github.com/repos/' + REPO;
  var RAW = 'https://raw.githubusercontent.com/' + REPO + '/';
  var EVERY = 60 * 60 * 1000;   // 面板一直開著時，每小時檢查一次

  var App = window.CMFApp;
  var btn = document.getElementById('btnUpdateApp');
  var req = typeof cep_node !== 'undefined' && cep_node.require ? cep_node.require : typeof require === 'function' ? require : null;
  if (!App.cep || !req) return;

  var fs = req('fs'), path = req('path'), os = req('os'), crypto = req('crypto'), NodeBuffer = req('buffer').Buffer;
  var ROOT = path.resolve(App.extPath());
  var updating = false;

  /* ---------- 下載：用面板的瀏覽器連線，公司的代理伺服器設定也適用 ---------- */
  function get(url, type) {
    return new Promise(function (resolve, reject) {
      var x = new XMLHttpRequest();
      x.open('GET', url);
      x.responseType = type;
      x.timeout = 30000;
      x.onload = function () {
        if (x.status === 200 && x.response) return resolve(x.response);
        reject(new Error(x.status === 403 || x.status === 429 ? 'GitHub 暫時限制查詢次數，請晚一點再試' : 'GitHub 回應 ' + x.status));
      };
      x.onerror = function () { reject(new Error('連不上 GitHub，請檢查網路')); };
      x.ontimeout = function () { reject(new Error('連線逾時')); };
      x.send();
    });
  }

  /* ---------- 比對 ---------- */
  function blobSha(buf) {
    return crypto.createHash('sha1').update('blob ' + buf.length + '\0').update(buf).digest('hex');
  }
  // 從 Windows 的 git 資料夾複製過來的檔案，換行是 CRLF；只有換行不同時算一樣
  function sameFile(file, sha) {
    var buf;
    try { buf = fs.readFileSync(file); } catch (e) { return false; }
    return blobSha(buf) === sha || blobSha(NodeBuffer.from(buf.toString('latin1').replace(/\r\n/g, '\n'), 'latin1')) === sha;
  }

  // 回傳 { commit, title, date, files: 要換的檔案 }；已經是最新版時 files 是空的
  function check() {
    var info = {};
    return get(API + '/commits?sha=' + BRANCH + '&path=' + DIR.slice(0, -1) + '&per_page=1&_=' + Date.now(), 'json').then(function (list) {
      if (!list[0]) throw new Error('GitHub 上找不到外掛');
      info.commit = list[0].sha;
      info.title = list[0].commit.message.split('\n')[0];
      info.date = new Date(list[0].commit.committer.date);
      return get(API + '/git/trees/' + info.commit + '?recursive=1', 'json');
    }).then(function (tree) {
      if (tree.truncated) throw new Error('GitHub 的檔案清單不完整');
      var all = tree.tree.filter(function (f) {
        return f.type === 'blob' && /^100/.test(f.mode) && f.path.indexOf(DIR) === 0;
      }).map(function (f) { return { rel: f.path.slice(DIR.length), sha: f.sha }; });
      if (!all.some(function (f) { return f.rel === 'index.html'; })) throw new Error('GitHub 上的外掛不完整');
      all.forEach(function (f) {
        f.dest = path.resolve(ROOT, f.rel);
        if (f.dest.indexOf(ROOT + path.sep) !== 0) throw new Error('檔案路徑不對：' + f.rel);
      });
      var diff = all.filter(function (f) { return !sameFile(f.dest, f.sha); });
      // 只有說明文件不同時不用提醒更新
      info.files = diff.some(function (f) { return f.rel !== 'README.md'; }) ? diff : [];
      return info;
    });
  }

  /* ---------- 更新 ---------- */
  function mkdirs(dir) {
    if (fs.existsSync(dir)) return;
    mkdirs(path.dirname(dir));
    fs.mkdirSync(dir);
  }

  // 全部下載並核對完才開始換；換到一半失敗時，已經換掉的檔案都還原
  function install(info) {
    var n = 0, url = RAW + info.commit + '/' + DIR;
    return Promise.all(info.files.map(function (f) {
      return get(url + f.rel.split('/').map(encodeURIComponent).join('/'), 'arraybuffer').then(function (data) {
        f.data = NodeBuffer.from(data);
        if (blobSha(f.data) !== f.sha) throw new Error('下載的檔案不完整：' + f.rel);
        App.setStatus('正在下載新版…（' + (++n) + '/' + info.files.length + '）');
      });
    })).then(function () {
      var done = [];
      try {
        info.files.forEach(function (f) {
          var old = fs.existsSync(f.dest) ? fs.readFileSync(f.dest) : null;
          mkdirs(path.dirname(f.dest));
          done.push({ dest: f.dest, old: old });
          fs.writeFileSync(f.dest, f.data);
        });
      } catch (e) {
        var stuck = [];
        done.forEach(function (d) {
          try {
            if (d.old) fs.writeFileSync(d.dest, d.old);
            else if (fs.existsSync(d.dest)) fs.unlinkSync(d.dest);
          } catch (e2) { if (d.old && !sameFile(d.dest, blobSha(d.old))) stuck.push(path.basename(d.dest)); }
        });
        if (stuck.length) throw new Error('換檔案時失敗，這些檔案沒有還原，請重新安裝外掛：' + stuck.join('、'));
        throw new Error(/^(EPERM|EACCES|EROFS)$/.test(e.code) ? '沒有權限寫入外掛資料夾（' + ROOT + '）' : '換檔案時失敗，已還原成原本的版本：' + e.message);
      }
    });
  }

  // 直接連到 git 資料夾（開發用）時不換檔案，免得蓋掉還沒 commit 的修改
  function isCheckout() {
    try { return fs.existsSync(path.join(path.dirname(fs.realpathSync(ROOT)), '.git')); } catch (e) { return false; }
  }

  /* ---------- 按鈕 ---------- */
  function show(info) {
    btn.hidden = !info.files.length;
    if (btn.hidden) return;
    var d = info.date;
    btn.title = '有新版本：' + d.getFullYear() + '/' + (d.getMonth() + 1) + '/' + d.getDate() + '　' + info.title +
      '。按一下就更新，不用重開 Illustrator，設定都會保留';
  }

  // tell：把結果寫在狀態列（按 ⟳ 之後）；自動檢查時不打擾，只顯示按鈕
  function look(tell) {
    if (updating) return;
    check().then(function (info) {
      if (updating) return;
      show(info);
      if (tell) App.setStatus(info.files.length ? '已重新載入外掛，有新版本可以更新' : '已重新載入外掛，目前是最新版');
    }).catch(function (e) {
      if (tell && !updating) App.setStatus('已重新載入外掛（無法檢查更新：' + e.message + '）');
    });
  }

  btn.addEventListener('click', function () {
    if (updating) return;
    if (isCheckout()) { App.setStatus('這是開發用的 git 資料夾，請用 git pull 更新', true); return; }
    updating = true;
    btn.disabled = true;
    App.setStatus('正在下載新版…');
    // 按鈕可能是幾小時前出現的，更新前再查一次，直接換成當下最新的
    check().then(function (info) {
      return install(info).then(function () {
        var restart = info.files.some(function (f) { return f.rel === 'CSXS/manifest.xml'; });
        App.reload(restart ? '已更新到最新版，重開 Illustrator 後完全生效' : '已更新到最新版');
      });
    }).catch(function (e) {
      updating = false;
      btn.disabled = false;
      App.setStatus('更新失敗：' + e.message, true);
    });
  });

  App.on('ready', function (r) { look(r.reloaded && !r.message); });
  setInterval(function () { look(false); }, EVERY);
})();
