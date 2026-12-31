/*
 * CMF 表 — Illustrator 端 (ExtendScript / ES3)
 * 內建的 CMF 表格和標題欄：資料存在 .ai 裡（群組的備註），不需要 Excel。面板在 js/cmftable.js
 *   表格：群組「CMF 表格」，備註 CMF_TABLE|{ w, h, data:{ title, rows:[{ n, name, qty, color, hex, mat, fin, tex, note }], st } }
 *   標題：群組「CMF 標題」，備註 CMF_TITLE|{ w, h, data:{ text, st } }，放在表格那個工作區的左上角；內容跟著表格的 title（見 syncTitle）
 *   標題欄：群組「CMF 標題欄」，備註 CMF_INFO|{ w, h, data:{ company, dept, model, designer, date, rev, st } }
 *   st = { size 字級, accent 主色, font / bold 字體的 PostScript 名稱（空白 = 預設） }
 * 列的 n 就是標註編號：第 3 列說明編號 3 的標註。標註重新編號時，列跟著換號碼（見 moved，由 host.jsx 呼叫）。
 * 改資料時整個重畫，位置和縮放比例照原本的（w = 沒縮放時的寬度，跟看不見的外框 CMF_Frame 比就知道縮放了多少）。
 * 由 host.jsx 在最後載入。
 * 注意：連著寫的 ?: 一定要加括號：a ? b : (c ? d : e)。ExtendScript 會把 a ? b : c ? d : e 算成 (a ? b : c) ? d : e
 */
$.global.CMFTable = (function () {
    var LAYER = "CMF Table", FRAME = "CMF_Frame";
    var T = { tag: "CMF_TABLE|", name: "CMF 表格" }, I = { tag: "CMF_INFO|", name: "CMF 標題欄" },
        N = { tag: "CMF_TITLE|", name: "CMF 標題" };
    var LINE = "#C4C4C4", INK = "#000000", VALUE = "#1A2B51", ACCENT = "#136ab2";
    var FONTS = [["MicrosoftJhengHeiUIRegular", "MicrosoftJhengHeiUIBold"], ["MicrosoftJhengHeiRegular", "MicrosoftJhengHeiBold"],
                 ["PingFangTC-Regular", "PingFangTC-Semibold"], ["NotoSansTC-Regular", "NotoSansTC-Bold"]];

    // 以下的長度都是字級的倍數
    var ROW = 1.46, HEAD = 1.62, TITLE = 2.25, PAD = 0.3;
    // 欄寬是最小值，內容比較長時自動加寬。sw = 色塊，標題跟前一欄（Color）合在一起
    var COLS = [
        { k: "n", t: "Item", w: 3.55, a: "c" }, { k: "name", t: "Name", w: 14.8 }, { k: "qty", t: "Qty", w: 3.6, a: "c" },
        { k: "color", t: "Color", w: 15.3 }, { k: "sw", t: "", w: 1.65 }, { k: "mat", t: "Material", w: 8.2 },
        { k: "fin", t: "Finishing", w: 8.9 }, { k: "tex", t: "Texture", w: 9.4 }, { k: "note", t: "Note", w: 16.9 }
    ];
    var INFO_W = [7.3, 10.6, 4.7, 4.7];       // 標題欄：標籤、日期、REV、版次

    function H() { return $.global.CMF._; }

    /* ---------- 資料 ---------- */
    function json(v) {
        if (v === null || v === undefined) return "null";
        if (typeof v === "number") return isFinite(v) ? String(v) : "0";
        if (typeof v === "boolean") return v ? "true" : "false";
        if (typeof v === "string") return '"' + H().esc(v) + '"';
        var parts = [], k;
        if (v instanceof Array) {
            for (k = 0; k < v.length; k++) parts.push(json(v[k]));
            return "[" + parts.join(",") + "]";
        }
        for (k in v) if (v.hasOwnProperty(k)) parts.push('"' + k + '":' + json(v[k]));
        return "{" + parts.join(",") + "}";
    }

    function str(v) { return v === null || v === undefined ? "" : String(v).replace(/[\r\n\t\u2028\u2029]+/g, " "); }
    function hex6(v) { return /^#[0-9a-fA-F]{6}$/.test(String(v)) ? String(v).toLowerCase() : ""; }

    function cleanStyle(st) {
        st = st || {};
        var size = Number(st.size);
        return { size: size > 0 ? size : 0, accent: hex6(st.accent) || ACCENT, font: str(st.font), bold: str(st.bold) };
    }

    // 固定的欄位和順序，才能直接比對有沒有改過
    function cleanTable(o) {
        var rows = [], i;
        for (i = 0; i < (o.rows || []).length; i++) {
            var r = o.rows[i], n = parseInt(r.n, 10);
            if (!(n > 0)) continue;
            rows.push({ n: n, name: str(r.name), qty: str(r.qty), color: str(r.color), hex: hex6(r.hex),
                        mat: str(r.mat), fin: str(r.fin), tex: str(r.tex), note: str(r.note) });
        }
        rows.sort(function (a, b) { return a.n - b.n; });
        return { title: str(o.title), rows: rows, st: cleanStyle(o.st) };
    }

    function cleanInfo(o) {
        return { company: str(o.company), dept: str(o.dept), model: str(o.model), designer: str(o.designer),
                 date: str(o.date), rev: str(o.rev), st: cleanStyle(o.st) };
    }

    function cleanTitle(o) { return { text: str(o.text), st: cleanStyle(o.st) }; }

    function isKind(it, kind) {
        return it && it.typename === "GroupItem" && it.note && String(it.note).indexOf(kind.tag) === 0;
    }

    function groupsOf(d, kind) {
        var out = [], gs = d.groupItems;
        for (var i = 0; i < gs.length; i++) if (isKind(gs[i], kind)) out.push(gs[i]);
        return out;
    }

    function metaOf(g, kind) {
        try { return eval("(" + String(g.note).substring(kind.tag.length) + ")"); } catch (e) { return null; }
    }

    // 文件裡第一個讀得到的（複製到別的工作區的，內容都一樣）
    function dataOf(d, kind, clean) {
        var gs = groupsOf(d, kind);
        for (var i = 0; i < gs.length; i++) {
            var m = metaOf(gs[i], kind);
            if (m && m.data) return clean(m.data);
        }
        return null;
    }

    /* ---------- 畫 ---------- */
    function fontByName(n) { try { return n ? app.textFonts.getByName(n) : null; } catch (e) { return null; } }

    function defaultFonts() {
        for (var i = 0; i < FONTS.length; i++) {
            var f = fontByName(FONTS[i][0]);
            if (f) return { font: f, bold: fontByName(FONTS[i][1]) || f };
        }
        return { font: null, bold: null };
    }

    var hasCjk = {};     // 字體有沒有中文字（查過的記起來）

    // cjk：選的字體沒有中文字時，中文字改用的字體；lacks = 已經知道沒有
    function fontsOf(g, st) {
        var def = defaultFonts(), font = fontByName(st.font), out;
        if (!font) return { font: def.font, bold: def.bold, cjk: null, cjkBold: null, lacks: false };
        out = { font: font, bold: fontByName(st.bold) || font, cjk: def.font, cjkBold: def.bold, lacks: false };
        try {
            if (hasCjk[font.name] === undefined) hasCjk[font.name] = H().hasGlyph(g, font, "\u4E2D");
            out.lacks = !hasCjk[font.name];
        } catch (e) {}
        return out;
    }

    function rect(g, x, y, w, h, color, d) {
        var p = g.pathItems.rectangle(-y, x, w, h);
        p.stroked = false;
        p.filled = !!color;
        if (color) p.fillColor = H().hexToColor(color, d);
        return p;
    }

    function line(g, x1, y1, x2, y2, w, d) {
        var p = g.pathItems.add();
        p.setEntirePath([[x1, -y1], [x2, -y2]]);
        p.filled = false;
        p.stroked = true;
        p.strokeDashes = [];
        p.strokeWidth = w;
        p.strokeColor = H().hexToColor(LINE, d);
        return p;
    }

    // 先放在 x = 0，量完寬度、算好欄寬再搬過去
    function text(g, s, size, color, fonts, bold, d) {
        var t = g.textFrames.pointText([0, 0]);
        t.contents = s;
        var ca = t.textRange.characterAttributes, f = bold ? fonts.bold : fonts.font, alt = bold ? fonts.cjkBold : fonts.cjk;
        ca.size = size;
        if (f) { try { ca.textFont = f; } catch (e) {} }
        ca.fillColor = H().hexToColor(color, d);
        if (alt && /[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/.test(s)) {
            for (var i = 0; i < s.length; i++) {
                if (/[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/.test(s.charAt(i))) {
                    // Illustrator 可能已經自己把字體沒有的字換成別的（例如 Adobe 明體）：也換成跟預設一樣的黑體
                    try {
                        var cc = t.characters[i].characterAttributes;
                        if (fonts.lacks || cc.textFont.name !== f.name) cc.textFont = alt;
                    } catch (e2) {}
                }
            }
        }
        return t;
    }

    // 放進格子：a = "c" 置中，其他靠左；上下置中（照字級算基線，每一列的字才會對齊）
    function put(t, size, x, y, w, h, pad, a) {
        t.translate(a === "c" ? x + (w - t.width) / 2 : x + pad, -(y + h / 2 + size * 0.35));
    }

    function newGroup(container, kind) {
        var g = container.groupItems.add();
        g.name = kind.name;
        return g;
    }

    function finish(g, kind, w, h, data, d) {
        var f = rect(g, 0, 0, w, h, null, d);
        f.name = FRAME;
        f.zOrder(ZOrderMethod.SENDTOBACK);
        g.note = kind.tag + json({ w: w, h: h, data: data });
        return g;
    }

    function drawTable(d, container, data) {
        var g = newGroup(container, T), s = data.st.size, fonts = fontsOf(g, data.st), accent = data.st.accent;
        var pad = PAD * s, i, c, r, cells = [], widths = [], x = [0], total = 0;
        var y0 = HEAD * s, bottom = y0 + data.rows.length * ROW * s;

        for (c = 0; c < COLS.length; c++) widths.push(COLS[c].w * s);
        // 內容
        for (r = 0; r < data.rows.length; r++) {
            for (c = 0; c < COLS.length; c++) {
                var v = COLS[c].k === "sw" ? "" : String(data.rows[r][COLS[c].k]);
                if (!v) continue;
                var t = text(g, v, s, INK, fonts, false, d);
                widths[c] = Math.max(widths[c], t.width + pad * 2);
                cells.push({ t: t, r: r, c: c });
            }
        }
        var heads = [];
        for (c = 0; c < COLS.length; c++) {
            if (!COLS[c].t) continue;
            var ht = text(g, COLS[c].t, s, "#FFFFFF", fonts, true, d);
            widths[c] = Math.max(widths[c], ht.width + pad * 2);
            heads.push({ t: ht, c: c });
        }
        for (c = 0; c < widths.length; c++) { total += widths[c]; x.push(total); }

        for (i = 0; i < cells.length; i++) {
            put(cells[i].t, s, x[cells[i].c], y0 + cells[i].r * ROW * s, widths[cells[i].c], ROW * s, pad, COLS[cells[i].c].a);
        }
        for (i = 0; i < heads.length; i++) {
            c = heads[i].c;
            put(heads[i].t, s, x[c], 0, widths[c] + (COLS[c].k === "color" ? widths[c + 1] : 0), HEAD * s, pad, "c");
        }

        // 底色、色塊、格線都放在文字下面
        var back = g.groupItems.add();
        back.name = "CMF_Grid";
        for (r = 0; r < data.rows.length; r++) {
            if (data.rows[r].hex) rect(back, x[4], y0 + r * ROW * s, widths[4], ROW * s, data.rows[r].hex, d);
        }
        var lw = s * 0.05;
        for (r = 1; r <= data.rows.length; r++) line(back, 0, y0 + r * ROW * s, total, y0 + r * ROW * s, lw, d);
        if (data.rows.length) for (c = 0; c < x.length; c++) line(back, x[c], y0, x[c], bottom, lw, d);
        rect(back, 0, 0, total, HEAD * s, accent, d);
        back.zOrder(ZOrderMethod.SENDTOBACK);
        return finish(g, T, total, bottom, data, d);
    }

    // 字級是表格的 TITLE 倍
    function drawTitle(d, container, data) {
        var g = newGroup(container, N), s = TITLE * data.st.size;
        var t = text(g, data.text, s, data.st.accent, fontsOf(g, data.st), true, d), w = t.width;
        put(t, s, 0, 0, w, s, 0, "l");
        return finish(g, N, w, s, data, d);
    }

    function drawInfo(d, container, data) {
        var g = newGroup(container, I), s = data.st.size, fonts = fontsOf(g, data.st), pad = PAD * s, h = ROW * s, i, w = [], x = [0];
        // [列, 從第幾欄, 到第幾欄, 文字, 顏色, 粗體]
        var cells = [[0, 0, 2, data.company, INK, true], [0, 3, 3, data.dept, INK, false],
                     [1, 0, 0, "Model", INK, false], [1, 1, 3, data.model, VALUE, false],
                     [2, 0, 0, "Designer", INK, false], [2, 1, 3, data.designer, VALUE, false],
                     [3, 0, 0, "Date", INK, false], [3, 1, 1, data.date, VALUE, false], [3, 2, 2, "REV", INK, false], [3, 3, 3, data.rev, VALUE, false]];
        for (i = 0; i < INFO_W.length; i++) w.push(INFO_W[i] * s);
        for (i = 0; i < cells.length; i++) {
            var c = cells[i];
            if (!c[3]) continue;
            c.t = text(g, c[3], s, c[4], fonts, c[5], d);
            var have = 0, k;
            for (k = c[1]; k <= c[2]; k++) have += w[k];
            // 放不下時加寬：跨欄的加在日期那一欄
            if (c.t.width + pad * 2 > have) w[c[1] === c[2] ? c[1] : 1] += c.t.width + pad * 2 - have;
        }
        for (i = 0; i < w.length; i++) x.push(x[i] + w[i]);
        for (i = 0; i < cells.length; i++) {
            if (cells[i].t) put(cells[i].t, s, x[cells[i][1]], cells[i][0] * h, x[cells[i][2] + 1] - x[cells[i][1]], h, pad, "c");
        }
        var back = g.groupItems.add(), lw = s * 0.05, W = x[4];
        back.name = "CMF_Grid";
        for (i = 0; i <= 4; i++) line(back, 0, i * h, W, i * h, lw, d);
        line(back, 0, 0, 0, 4 * h, lw, d);
        line(back, W, 0, W, 4 * h, lw, d);
        line(back, x[1], h, x[1], 4 * h, lw, d);
        line(back, x[2], 3 * h, x[2], 4 * h, lw, d);
        line(back, x[3], 0, x[3], h, lw, d);
        line(back, x[3], 3 * h, x[3], 4 * h, lw, d);
        back.zOrder(ZOrderMethod.SENDTOBACK);
        return finish(g, I, W, 4 * h, data, d);
    }

    // 使用中的圖層鎖定或隱藏時，Illustrator 不讓腳本畫線（就算是畫在別的圖層）：畫的時候先切到表格的圖層
    function draw(d, container, kind, data) {
        var active = d.activeLayer;
        try { d.activeLayer = container.typename === "Layer" ? container : container.layer; } catch (e) {}
        try {
            if (kind === N) return drawTitle(d, container, data);
            return kind === T ? drawTable(d, container, data) : drawInfo(d, container, data);
        } finally { try { d.activeLayer = active; } catch (e2) {} }
    }

    // 外框的範圍 [左, 上, 右, 下]：文字比格子高也不影響位置
    function frameOf(g) {
        for (var i = g.pathItems.length - 1; i >= 0; i--) if (g.pathItems[i].name === FRAME) return g.pathItems[i].geometricBounds;
        return g.geometricBounds;
    }

    /* ---------- 重畫：位置和縮放照原本的 ---------- */
    // 放在工作區下半部的，底邊不動、往上長（圖框的表格都在下面，加列才不會超出工作區）；標題欄放在右半部時，右邊不動
    function redraw(d, old, kind, data) {
        var meta = metaOf(old, kind), ob = frameOf(old), locked = old.locked, hidden = old.hidden, picked = old.selected, fresh = null;
        var saved = H().openAncestors(old);
        try {
            var scale = meta && meta.w ? (ob[2] - ob[0]) / meta.w : 1;
            fresh = draw(d, old.parent, kind, data);
            if (Math.abs(scale - 1) > 0.0005) {
                var pct = scale * 100;
                fresh.resize(pct, pct, true, true, true, true, pct, Transformation.TOPLEFT);
            }
            var nb = frameOf(fresh), ab = H().artboardOf(d, ob), dx = ob[0] - nb[0], dy = ob[1] - nb[1];
            if (ab >= 0) {
                var a = d.artboards[ab].artboardRect;
                if ((ob[1] + ob[3]) / 2 < (a[1] + a[3]) / 2) dy = ob[3] - nb[3];
                if (kind === I && (ob[0] + ob[2]) / 2 > (a[0] + a[2]) / 2) dx = ob[2] - nb[2];
            }
            fresh.translate(dx, dy);
            fresh.move(old, ElementPlacement.PLACEBEFORE);
            old.remove();
            if (picked) fresh.selected = true;
            H().keepState(fresh, locked, hidden);
        } catch (e) {
            if (fresh) { try { fresh.remove(); } catch (e2) {} }
            throw e;
        } finally { H().restoreTemp(saved); }
        return fresh;
    }

    // 內容有變的才重畫；回傳重畫了幾個。force：沒變也重畫
    function update(d, kind, data, clean, force) {
        var gs = groupsOf(d, kind), n = 0, i, m;
        // 沒給字級：沿用原本的
        for (i = 0; i < gs.length && !data.st.size; i++) {
            m = metaOf(gs[i], kind);
            if (m && m.data) data.st.size = clean(m.data).st.size;
        }
        var want = json(data);
        for (i = 0; i < gs.length; i++) {
            m = metaOf(gs[i], kind);
            if (!force && m && m.data && json(clean(m.data)) === want) continue;
            redraw(d, gs[i], kind, data);
            n++;
        }
        return n;
    }

    /* ---------- 標題：每個放了表格的工作區左上角一個 ---------- */
    function marginOf(a) { return Math.min(a[2] - a[0], a[1] - a[3]) * 0.03; }

    // 改表格都經過這裡：表格重畫，標題跟著更新；還沒有標題的工作區補一個，標題清空就拿掉。
    // 舊版的標題畫在表格裡（文件裡沒有標題的群組）：表格重畫一次，標題就搬出來
    function updateTable(d, table) {
        var old = table.title && !groupsOf(d, N).length;
        return update(d, T, table, cleanTable, old) + syncTitle(d, table);
    }

    function syncTitle(d, table) {
        var ts = groupsOf(d, N), i, n = 0, has = {}, data = { text: table.title, st: table.st };
        if (!table.title) {
            for (i = ts.length - 1; i >= 0; i--) {
                var saved = H().openAncestors(ts[i]);
                try { ts[i].remove(); n++; } finally { H().restoreTemp(saved); }
            }
            return n;
        }
        n = update(d, N, data, cleanTitle);
        ts = groupsOf(d, N);
        for (i = 0; i < ts.length; i++) has[H().artboardOf(d, frameOf(ts[i]))] = true;
        var gs = groupsOf(d, T);
        for (i = 0; i < gs.length; i++) {
            var b = frameOf(gs[i]), ab = H().artboardOf(d, b);
            if (has[ab]) continue;
            has[ab] = true;
            addTitle(d, gs[i], b, ab, data);
            n++;
        }
        return n;
    }

    // 左邊跟表格對齊（表格在右半部時靠工作區左邊）；表格不在工作區裡時放在表格上面
    function addTitle(d, table, b, ab, data) {
        var meta = metaOf(table, T), scale = meta && meta.w ? (b[2] - b[0]) / meta.w : 1, saved = H().openAncestors(table);
        try {
            var g = draw(d, table.layer, N, data), x = b[0], y = b[1] + data.st.size * scale * (TITLE + 0.55), f;
            if (Math.abs(scale - 1) > 0.0005) g.resize(scale * 100, scale * 100, true, true, true, true, scale * 100, Transformation.TOPLEFT);
            if (ab >= 0) {
                var a = d.artboards[ab].artboardRect, m = marginOf(a);
                y = a[1] - m;
                if (x < a[0] || x > (a[0] + a[2]) / 2) x = a[0] + m;
            }
            f = frameOf(g);
            g.translate(x - f[0], y - f[1]);
        } finally { H().restoreTemp(saved); }
    }

    /* ---------- 第一次放進文件 ---------- */
    // 表格在工作區左下角，標題欄在右下角；放不下時標題欄放在表格上面
    function tableEm() { var w = 0; for (var i = 0; i < COLS.length; i++) w += COLS[i].w; return w; }

    function place(d, table, info) {
        var a = d.artboards[d.artboards.getActiveArtboardIndex()].artboardRect;   // [左, 上, 右, 下]
        var W = a[2] - a[0], margin = marginOf(a), active = d.activeLayer;
        var size = Math.max(3, Math.round(W * 0.68 / tableEm() * 2) / 2), layer = H().getLayer(d, true, LAYER), g, b, tb = null;
        if (table) {
            if (!table.st.size) table.st.size = size;
            g = draw(d, layer, T, table);
            b = frameOf(g);
            g.translate(a[0] + margin - b[0], a[3] + margin - b[3]);
            syncTitle(d, table);
        }
        var gs = groupsOf(d, T);
        if (gs.length) tb = frameOf(gs[0]);
        if (info) {
            if (!info.st.size) info.st.size = table ? table.st.size : size;
            g = draw(d, layer, I, info);
            b = frameOf(g);
            var x = a[2] - margin - (b[2] - b[0]), y = a[3] + margin;
            if (tb && tb[2] + info.st.size > x && tb[0] < a[2] && tb[2] > a[0] && tb[3] < y + (b[1] - b[3]) && tb[1] > y) y = tb[1] + info.st.size;
            g.translate(x - b[0], y - b[3]);
        }
        try { d.activeLayer = active; } catch (e) {}
    }

    /* ---------- 面板呼叫的函式（CMFTable.*） ---------- */
    function fail(e) { return '{"ok":false,"msg":"' + H().esc(e.message || e) + '"}'; }

    function read() {
        var coords = H().useDocCoords();
        try {
            if (app.documents.length === 0) return '{"ok":true,"doc":null}';
            var d = app.activeDocument;
            return '{"ok":true,"doc":' + json(H().docKey(d)) + ',"name":' + json(d.name) +
                ',"nums":' + json(H().numbers(d)) + ',"table":' + json(dataOf(d, T, cleanTable)) + ',"info":' + json(dataOf(d, I, cleanInfo)) + "}";
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    // o = { doc, table, info, moves: [[舊編號, 新編號], ...], drops: [編號, ...] }：table、info 沒有就不動，文件裡還沒有的會放進去；
    // moves：列換了號碼時，標註也跟著換；drops：刪掉的零件（原本的編號），標註一起刪
    function save(optStr) {
        var coords = H().useDocCoords();
        try {
            var d = H().getDoc(), o = eval("(" + optStr + ")"), sel = d.selection;
            if (o.doc && o.doc !== H().docKey(d)) return '{"ok":false,"other":true,"msg":"已經換到別的文件，剛才的修改沒有寫進去"}';
            var table = o.table ? cleanTable(o.table) : null, info = o.info ? cleanInfo(o.info) : null, n = 0;
            var newT = table && !groupsOf(d, T).length, newI = info && !groupsOf(d, I).length;
            if (table && !newT) n += updateTable(d, table);
            if (info && !newI) n += update(d, I, info, cleanInfo);
            if (newT || newI) {
                place(d, newT ? table : null, newI ? info : null);
                n++;
            }
            if (o.drops && o.drops.length) H().removeNumbers(d, o.drops);
            if (o.moves && o.moves.length) H().mapNumbers(d, o.moves);     // 最後才換：前面失敗時標註還沒動，面板可以再試一次
            if (!sel || !sel.length) d.selection = null;
            return '{"ok":true,"changed":' + n + ',"created":' + (newT || newI ? "true" : "false") + "}";
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    // 表格的列號，由小到大；沒有表格 = []
    function rowNumbers(d) {
        var data = dataOf(d, T, cleanTable), out = [];
        if (data) for (var i = 0; i < data.rows.length; i++) out.push(data.rows[i].n);
        return out.sort(function (a, b) { return a - b; });
    }

    // 標註改了編號（依位置排序）：表格的列跟著換。map(n) 回傳新的編號，沒有這個編號的標註時回傳 0，排到最後
    function moved(d, map) {
        var data = dataOf(d, T, cleanTable);
        if (!data) return;
        var max = 0, rest = [], i, n, coords = H().useDocCoords();
        try {
            for (i = 0; i < data.rows.length; i++) {
                n = map(data.rows[i].n);
                if (n > 0) { data.rows[i].n = n; max = Math.max(max, n); }
                else rest.push(data.rows[i]);
            }
            var nums = H().numbers(d);
            for (i = 0; i < nums.length; i++) max = Math.max(max, nums[i].num);
            for (i = 0; i < rest.length; i++) rest[i].n = ++max;
            updateTable(d, cleanTable(data));
        } finally { H().restoreCoords(coords); }
    }

    // 選取表格或標題欄，並把畫面移過去
    function select(what) {
        var coords = H().useDocCoords();
        try {
            var d = H().getDoc(), gs = groupsOf(d, what === "info" ? I : T);
            if (!gs.length) return '{"ok":false,"msg":"文件裡找不到' + (what === "info" ? "標題欄" : "表格") + '"}';
            d.selection = gs;
            var b = frameOf(gs[0]);
            d.views[0].centerPoint = [(b[0] + b[2]) / 2, (b[1] + b[3]) / 2];
            return '{"ok":true,"msg":"已選取' + (what === "info" ? "標題欄" : "表格") + '，可以搬動或縮放，之後更新會維持"}';
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    return { read: read, save: save, moved: moved, rowNumbers: rowNumbers, select: select };
})();
