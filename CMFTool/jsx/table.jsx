/*
 * CMF 表 — Illustrator 端 (ExtendScript / ES3)
 * 內建的 CMF 表格和標題欄：資料存在 .ai 裡（群組的備註），不需要 Excel。面板在 js/cmftable.js
 *   表格：群組「CMF 表格」，備註 CMF_TABLE|{ w, h, data:{ title, rows:[{ n, name, qty, color, hex, mat, fin, tex, note }], st, fit } }
 *     fit：字級配合工作區（見 fitPage），"寬,高" = 上次照多大的工作區算的；空白 = 字級自己指定
 *   標題：群組「CMF 標題」，備註 CMF_TITLE|{ w, h, data:{ text, st } }，放在表格那個工作區的左上角；內容跟著表格的 title（見 syncTitle）
 *   標題欄：群組「CMF 標題欄」，備註 CMF_INFO|{ w, h, data:{ company, dept, model, designer, date, rev, st } }
 *   印刷標題欄：群組「CMF 印刷標題欄」，備註 CMF_ART|{ w, h, data:{ title, company, dept, model, designer, date, scale, rev, st } }，
 *     放在印刷搞件的工作區右下角，它的標題另外是群組「CMF 印刷標題」（備註 CMF_ARTTITLE|，內容跟 CMF_TITLE 一樣），放在左上角；
 *     公司、部門、型號、設計師跟著標題欄，標題、日期、比例、版次每個工作區各自一份
 *   機密標示：群組「CMF 機密標示」，備註 CMF_CONF|{ w, h, data:{ text, st } }，放在有標題欄（或印刷標題欄）的工作區右上角：
 *     標題欄的 conf（公司名）加上 Confidential（見 confText）；conf 空白就沒有
 *   st = { size 字級, accent 主色, font / bold 字體的 PostScript 名稱（空白 = 預設） }
 * 列的 n 就是標註編號：第 3 列說明編號 3 的標註。標註重新編號時，列跟著換號碼（見 moved，由 host.jsx 呼叫）。
 * 直接在畫布上改字、改色塊也可以：文字和色塊的名稱記著是哪一格（c|列|欄位、s|列），讀的時候跟備註比，不一樣就用畫布上的（見 harvest）。
 * 改資料時整個重畫，位置和縮放比例照原本的（w = 沒縮放時的寬度，跟看不見的外框 CMF_Frame 比就知道縮放了多少）。
 * 由 host.jsx 在最後載入。
 * 注意：連著寫的 ?: 一定要加括號：a ? b : (c ? d : e)。ExtendScript 會把 a ? b : c ? d : e 算成 (a ? b : c) ? d : e
 */
$.global.CMFTable = (function () {
    var LAYER = "CMF Table", FRAME = "CMF_Frame";
    var T = { tag: "CMF_TABLE|", name: "CMF 表格" }, I = { tag: "CMF_INFO|", name: "CMF 標題欄" },
        N = { tag: "CMF_TITLE|", name: "CMF 標題" }, A = { tag: "CMF_ART|", name: "CMF 印刷標題欄" },
        B = { tag: "CMF_ARTTITLE|", name: "CMF 印刷標題" }, C = { tag: "CMF_CONF|", name: "CMF 機密標示" };
    var SHARED = ["company", "dept", "model", "designer", "conf"];     // 印刷標題欄跟標題欄一樣的欄位
    var LINE = "#C4C4C4", INK = "#000000", VALUE = "#1A2B51", ACCENT = "#136ab2";
    var FONTS = [["MicrosoftJhengHeiUIRegular", "MicrosoftJhengHeiUIBold"], ["MicrosoftJhengHeiRegular", "MicrosoftJhengHeiBold"],
                 ["PingFangTC-Regular", "PingFangTC-Semibold"], ["NotoSansTC-Regular", "NotoSansTC-Bold"]];

    // 以下的長度都是字級的倍數
    var ROW = 1.46, HEAD = 1.62, TITLE = 2.25, MARK = 1.6, PAD = 0.3;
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
        return { title: str(o.title), rows: rows, st: cleanStyle(o.st), fit: str(o.fit) };
    }

    function cleanInfo(o) {
        return { company: str(o.company), dept: str(o.dept), model: str(o.model), designer: str(o.designer),
                 date: str(o.date), rev: str(o.rev), conf: str(o.conf), st: cleanStyle(o.st) };
    }

    function cleanArt(o) {
        return { title: str(o.title), company: str(o.company), dept: str(o.dept), model: str(o.model), designer: str(o.designer),
                 date: str(o.date), scale: str(o.scale), rev: str(o.rev), conf: str(o.conf), st: cleanStyle(o.st) };
    }

    function cleanTitle(o) { return { text: str(o.text), st: cleanStyle(o.st) }; }

    // 機密標示的字：公司名 + Confidential；自己寫的字裡已經有 confidential 就照原樣。空白 = 沒有
    var SECRET = " Confidential";
    function confText(name) { return !name || name.toLowerCase().indexOf("confidential") >= 0 ? name : name + SECRET; }
    function confName(s) {
        var n = s.length - SECRET.length;
        return n > 0 && s.substring(n) === SECRET ? s.substring(0, n) : s;
    }

    function isKind(it, kind) {
        return it && it.typename === "GroupItem" && it.note && String(it.note).indexOf(kind.tag) === 0;
    }

    // ab：只要這個工作區的（每個工作區各自一份），沒給 = 整份文件
    function groupsOf(d, kind, ab) {
        var out = [], gs = d.groupItems;
        for (var i = 0; i < gs.length; i++) if (isKind(gs[i], kind) && (ab === undefined || H().pageOf(d, frameOf(gs[i])) === ab)) out.push(gs[i]);
        return out;
    }

    function metaOf(g, kind) {
        try { return eval("(" + String(g.note).substring(kind.tag.length) + ")"); } catch (e) { return null; }
    }

    // gs 裡第一個讀得到的（同一個工作區有好幾個時，內容都一樣）；有在畫布上直接改過的，用那一個。
    // edits：把改過的地方加進去 [種類, 列, 欄位, 原本的值]
    function dataOf(d, kind, clean, edits, gs) {
        var first = null;
        for (var i = 0; i < gs.length; i++) {
            var m = metaOf(gs[i], kind);
            if (!m || !m.data) continue;
            var data = clean(m.data), found = m.v ? harvest(d, gs[i], kind, data) : [];
            if (found.length) {
                if (edits) edits.push.apply(edits, found);
                return data;
            }
            if (!first) first = data;
        }
        return first;
    }

    // 表格和標題
    function tableData(d, edits, ab) {
        return withTitle(d, dataOf(d, T, cleanTable, edits, groupsOf(d, T, ab)), N, edits, ab);
    }

    // 印刷標題欄和它的標題
    function artData(d, edits, ab, gs) {
        return withTitle(d, dataOf(d, A, cleanArt, edits, gs || groupsOf(d, A, ab)), B, edits, ab);
    }

    // 機密標示在畫布上直接改過的，寫回標題欄、印刷標題欄的 conf
    function withConf(d, info, art, edits, ab) {
        var found = [], t = info || art ? dataOf(d, C, cleanTitle, found, groupsOf(d, C, ab)) : null;
        if (!found.length) return;
        if (info) info.conf = confName(t.text);
        if (art) art.conf = confName(t.text);
        edits.push([C.tag, 0, "conf", confName(found[0][3])]);
    }

    // 標題在畫布上直接改過的，用改過的
    function withTitle(d, data, kind, edits, ab) {
        var found = [], t = data ? dataOf(d, kind, cleanTitle, found, groupsOf(d, kind, ab)) : null;
        if (found.length) {
            data.title = t.text;
            if (edits) edits.push.apply(edits, found);
        }
        return data;
    }

    function sameColor(a, b) {
        if (a.typename !== b.typename) return false;
        var ks = a.typename === "CMYKColor" ? ["cyan", "magenta", "yellow", "black"] : ["red", "green", "blue"];
        for (var i = 0; i < ks.length; i++) if (Math.abs(a[ks[i]] - b[ks[i]]) > 1) return false;
        return true;
    }

    // 畫布上的字、色塊跟 data 不一樣的，寫進 data。整個不見的（刪掉、建立外框）不算，下次更新會畫回來
    function harvest(d, g, kind, data) {
        var out = [], rows = {}, i, m, o, v;
        if (kind === T) for (i = 0; i < data.rows.length; i++) rows[data.rows[i].n] = data.rows[i];
        for (i = 0; i < g.textFrames.length; i++) {
            m = /^c\|(\d+)\|(\w+)$/.exec(g.textFrames[i].name);
            o = m && (kind === T ? rows[m[1]] : data);
            if (!o || m[2] === "n" || o[m[2]] === undefined) continue;   // 編號不能直接改
            v = str(g.textFrames[i].contents);
            if (v === o[m[2]]) continue;
            out.push([kind.tag, +m[1], m[2], o[m[2]]]);
            o[m[2]] = v;
        }
        if (kind !== T) return out;
        for (i = 0; i < g.groupItems.length; i++) if (g.groupItems[i].name === "CMF_Grid") break;
        if (i === g.groupItems.length) return out;
        var ps = g.groupItems[i].pathItems;
        for (i = 0; i < ps.length; i++) {
            m = /^s\|(\d+)$/.exec(ps[i].name);
            o = m && rows[m[1]];
            if (!o || !o.hex) continue;
            if (ps[i].filled) {
                if (sameColor(ps[i].fillColor, H().hexToColor(o.hex, d))) continue;
                v = hex6(H().colorToHex(ps[i].fillColor));
                if (!v || v === o.hex) continue;           // 漸層、圖樣：讀不出一個顏色
            } else v = "";
            out.push([kind.tag, +m[1], "hex", o.hex]);
            o.hex = v;
        }
        return out;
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

    // 先放在 x = 0，量完寬度、算好欄寬再搬過去。cell：是哪一格（畫布上直接改字時認得出來）
    function text(g, s, size, color, fonts, bold, d, cell) {
        var t = g.textFrames.pointText([0, 0]);
        if (cell) t.name = "c|" + cell;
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
        g.note = kind.tag + json({ v: 2, w: w, h: h, data: data });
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
                var t = text(g, v, s, INK, fonts, false, d, data.rows[r].n + "|" + COLS[c].k);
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
            if (data.rows[r].hex) rect(back, x[4], y0 + r * ROW * s, widths[4], ROW * s, data.rows[r].hex, d).name = "s|" + data.rows[r].n;
        }
        var lw = s * 0.05;
        for (r = 1; r <= data.rows.length; r++) line(back, 0, y0 + r * ROW * s, total, y0 + r * ROW * s, lw, d);
        if (data.rows.length) for (c = 0; c < x.length; c++) line(back, x[c], y0, x[c], bottom, lw, d);
        rect(back, 0, 0, total, HEAD * s, accent, d);
        back.zOrder(ZOrderMethod.SENDTOBACK);
        return finish(g, T, total, bottom, data, d);
    }

    // 字級是表格的 TITLE 倍，機密標示是 MARK 倍；外框一樣高，兩個放在同一個高度時才會對齊
    function drawTitle(d, container, data, kind) {
        var g = newGroup(container, kind), h = TITLE * data.st.size, s = kind === C ? MARK * data.st.size : h;
        var t = text(g, data.text, s, data.st.accent, fontsOf(g, data.st), true, d, "0|text"), w = t.width;
        put(t, s, 0, 0, w, h, 0, "l");
        return finish(g, kind, w, h, data, d);
    }

    // 標題欄和印刷標題欄（多一行標題；日期自己一列，最後一列是比例和版次）
    function drawInfo(d, container, data, kind) {
        var g = newGroup(container, kind), art = kind === A, s = data.st.size, fonts = fontsOf(g, data.st), pad = PAD * s, h = ROW * s, i, w = [], x = [0];
        // [列, 從第幾欄, 到第幾欄, 文字, 顏色, 粗體, 欄位]
        var cells = [[0, 0, 2, data.company, INK, true, "company"], [0, 3, 3, data.dept, INK, false, "dept"],
                     [1, 0, 0, "Model", INK, false], [1, 1, 3, data.model, VALUE, false, "model"],
                     [2, 0, 0, "Designer", INK, false], [2, 1, 3, data.designer, VALUE, false, "designer"],
                     [3, 0, 0, "Date", INK, false], [3, 1, art ? 3 : 1, data.date, VALUE, false, "date"]];
        var n = art ? 5 : 4, last = n - 1;
        if (art) cells.push([last, 0, 0, "Scale", INK, false], [last, 1, 1, data.scale, VALUE, false, "scale"]);
        cells.push([last, 2, 2, "REV", INK, false], [last, 3, 3, data.rev, VALUE, false, "rev"]);
        for (i = 0; i < INFO_W.length; i++) w.push(INFO_W[i] * s);
        for (i = 0; i < cells.length; i++) {
            var c = cells[i];
            if (!c[3]) continue;
            c.t = text(g, c[3], s, c[4], fonts, c[5], d, c[6] ? "0|" + c[6] : "");
            var have = 0, k;
            for (k = c[1]; k <= c[2]; k++) have += w[k];
            // 放不下時加寬：跨欄的加在日期那一欄
            if (c.t.width + pad * 2 > have) w[c[1] === c[2] ? c[1] : 1] += c.t.width + pad * 2 - have;
        }
        for (i = 0; i < w.length; i++) x.push(x[i] + w[i]);
        for (i = 0; i < cells.length; i++) {
            if (cells[i].t) put(cells[i].t, s, x[cells[i][1]], cells[i][0] * h, x[cells[i][2] + 1] - x[cells[i][1]], h, pad, "c");
        }
        var back = g.groupItems.add(), lw = s * 0.05, W = x[4], end = n * h, low = last * h;
        back.name = "CMF_Grid";
        for (i = 0; i <= n; i++) line(back, 0, i * h, W, i * h, lw, d);
        line(back, 0, 0, 0, end, lw, d);
        line(back, W, 0, W, end, lw, d);
        line(back, x[1], h, x[1], end, lw, d);
        line(back, x[2], low, x[2], end, lw, d);
        line(back, x[3], 0, x[3], h, lw, d);
        line(back, x[3], low, x[3], end, lw, d);
        back.zOrder(ZOrderMethod.SENDTOBACK);
        return finish(g, kind, W, end, data, d);
    }

    // 使用中的圖層鎖定或隱藏時，Illustrator 不讓腳本畫線（就算是畫在別的圖層）：畫的時候先切到表格的圖層
    function draw(d, container, kind, data) {
        var active = d.activeLayer;
        try { d.activeLayer = container.typename === "Layer" ? container : container.layer; } catch (e) {}
        try {
            if (kind === N || kind === B || kind === C) return drawTitle(d, container, data, kind);
            return kind === T ? drawTable(d, container, data) : drawInfo(d, container, data, kind);
        } finally { try { d.activeLayer = active; } catch (e2) {} }
    }

    // 外框的範圍 [左, 上, 右, 下]：文字比格子高也不影響位置
    function frameOf(g) {
        for (var i = g.pathItems.length - 1; i >= 0; i--) if (g.pathItems[i].name === FRAME) return g.pathItems[i].geometricBounds;
        return g.geometricBounds;
    }

    /* ---------- 重畫：位置和縮放照原本的 ---------- */
    // 放在工作區下半部的，底邊不動、往上長（圖框的表格都在下面，加列才不會超出工作區）；標題欄、機密標示放在右半部時，右邊不動
    // plain：不管原本縮放過多少，照字級畫
    function redraw(d, old, kind, data, plain) {
        var meta = metaOf(old, kind), ob = frameOf(old), locked = old.locked, hidden = old.hidden, picked = old.selected, fresh = null;
        var saved = H().openAncestors(old);
        try {
            var scale = !plain && meta && meta.w ? (ob[2] - ob[0]) / meta.w : 1;
            fresh = draw(d, old.parent, kind, data);
            if (Math.abs(scale - 1) > 0.0005) {
                var pct = scale * 100;
                fresh.resize(pct, pct, true, true, true, true, pct, Transformation.TOPLEFT);
            }
            var nb = frameOf(fresh), ab = H().artboardOf(d, ob), dx = ob[0] - nb[0], dy = ob[1] - nb[1];
            if (ab >= 0) {
                var a = d.artboards[ab].artboardRect;
                if ((ob[1] + ob[3]) / 2 < (a[1] + a[3]) / 2) dy = ob[3] - nb[3];
                if ((kind === I || kind === A || kind === C) && (ob[0] + ob[2]) / 2 > (a[0] + a[2]) / 2) dx = ob[2] - nb[2];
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
    function update(d, kind, data, clean, force, ab) {
        var gs = groupsOf(d, kind, ab), n = 0, i, m;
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

    /* ---------- 印刷標題欄：每個工作區各自一個 ---------- */
    // art：工作區 ab 的內容（沒有就放一個）；src：公司、部門、型號、設計師、主色、字體跟著誰；
    // srcAb：src 是哪個工作區的標題欄（-1 = 文件裡沒有標題欄），跟著它的都一起改
    function updateArt(d, art, ab, src, srcAb) {
        var gs = groupsOf(d, A), infos = infoPages(d), here = 0, n = 0, i, m, data;
        for (i = 0; i < gs.length; i++) {
            m = metaOf(gs[i], A);
            if (!m || !m.data) continue;
            var pg = H().pageOf(d, frameOf(gs[i])), own = !!art && pg === ab;
            if (own) here++;
            data = own ? cleanArt(art) : artData(d, null, pg, [gs[i]]);
            if (own && !data.st.size) data.st.size = cleanArt(m.data).st.size;
            if (follows(infos, pg) === srcAb) follow(data, src);
            // 舊版的標題畫在標題欄裡（沒有另外的標題）：重畫一次，標題就搬到左上角
            if (json(data) !== json(cleanArt(m.data)) || (data.title && !groupsOf(d, B, pg).length)) {
                redraw(d, gs[i], A, data);
                n++;
            }
            n += syncText(d, B, A, data, pg);
        }
        if (art && !here) {
            data = follow(cleanArt(art), src);
            placeArt(d, data, ab);
            syncText(d, B, A, data, ab);
            n++;
        }
        return n;
    }

    // 有標題欄的工作區
    function infoPages(d) {
        var gs = groupsOf(d, I), out = [];
        for (var i = 0; i < gs.length; i++) out.push(H().pageOf(d, frameOf(gs[i])));
        return out;
    }
    // 工作區 ab 跟著哪一頁的標題欄：自己的，沒有就往前找最近的，前面都沒有就用後面的；文件裡沒有 = -1
    function follows(infos, ab) {
        var before = -1, after = -1;
        for (var i = 0; i < infos.length; i++) {
            if (infos[i] <= ab && infos[i] > before) before = infos[i];
            if (infos[i] > ab && (after < 0 || infos[i] < after)) after = infos[i];
        }
        return before >= 0 ? before : after;
    }

    function follow(data, src) {
        if (!src) return data;
        for (var i = 0; i < SHARED.length; i++) data[SHARED[i]] = src[SHARED[i]];
        data.st.accent = src.st.accent; data.st.font = src.st.font; data.st.bold = src.st.bold;
        return data;
    }

    function placeArt(d, art, ab) {
        var a = d.artboards[ab].artboardRect, margin = marginOf(a), g, b;
        art.st.size = baseSize(a);
        g = draw(d, H().getLayer(d, true, LAYER), A, art);
        b = frameOf(g);
        g.translate(a[2] - margin - b[2], a[3] + margin - b[3]);
    }

    /* ---------- 標題：放了表格、印刷標題欄的工作區，左上角一個 ---------- */
    function marginOf(a) { return Math.min(a[2] - a[0], a[1] - a[3]) * 0.03; }

    // 改表格都經過這裡：表格重畫，標題跟著更新；還沒有標題就補一個，標題清空就拿掉。
    // 舊版的標題畫在表格裡（沒有標題的群組）：表格重畫一次，標題就搬出來
    function updateTable(d, table, ab) {
        var old = table.title && !groupsOf(d, N, ab).length;
        return update(d, T, table, cleanTable, old, ab) + syncTitle(d, table, ab);
    }

    function syncTitle(d, table, ab) { return syncText(d, N, T, table, ab); }

    // kind：哪一種標題，of：它屬於表格（T）還是印刷標題欄（A），src：那一個的內容
    function syncText(d, kind, of, src, ab) {
        var ts = groupsOf(d, kind, ab), i, n = 0, data = { text: src.title, st: src.st };
        if (!src.title) {
            for (i = ts.length - 1; i >= 0; i--) {
                var saved = H().openAncestors(ts[i]);
                try { ts[i].remove(); n++; } finally { H().restoreTemp(saved); }
            }
            return n;
        }
        n = update(d, kind, data, cleanTitle, false, ab);
        var gs = ts.length ? [] : groupsOf(d, of, ab);
        if (gs.length) {
            var b = frameOf(gs[0]);
            addTitle(d, gs[0], of, b, H().artboardOf(d, b), kind, data);
            n++;
        }
        return n;
    }

    // 機密標示：標題欄的公司名、樣式變了就跟著改；還沒有就在右上角補一個，公司名清空就拿掉。
    // 同一頁標題欄和印刷標題欄都有時照標題欄。其他頁的公司名跟著標題欄一起改，所以每一頁都對一次
    function syncConf(d) {
        var own = {}, marks = {}, n = 0, i, p, m, gs = groupsOf(d, A), k = gs.length, k2;
        gs = gs.concat(groupsOf(d, I));
        for (i = 0; i < gs.length; i++) {
            m = metaOf(gs[i], i < k ? A : I);
            p = H().pageOf(d, frameOf(gs[i]));
            if (m && m.data) own[p] = { kind: i < k ? A : I, data: i < k ? cleanArt(m.data) : cleanInfo(m.data) };
        }
        gs = groupsOf(d, C);
        for (i = 0; i < gs.length; i++) {
            m = metaOf(gs[i], C);
            p = H().pageOf(d, frameOf(gs[i]));
            (marks[p] = marks[p] || []).push(m && m.data ? json(cleanTitle(m.data)) : "");
        }
        for (p in own) if (own.hasOwnProperty(p)) {
            var o = own[p], src = { title: confText(o.data.conf), st: o.data.st }, want = json({ text: src.title, st: src.st }), has = marks[p] || [], same = src.title ? has.length > 0 : !has.length;
            for (k2 = 0; same && k2 < has.length; k2++) same = has[k2] === want;
            if (!same) n += syncText(d, C, o.kind, src, Number(p));
        }
        return n;
    }

    // 左邊跟表格對齊（在右半部時靠工作區左邊）；表格不在工作區裡時放在表格上面。同一頁已經有另一種標題時放在它下面
    function addTitle(d, table, of, b, ab, kind, data) {
        var meta = metaOf(table, of), scale = meta && meta.w ? (b[2] - b[0]) / meta.w : 1, saved = H().openAncestors(table);
        try {
            var g = draw(d, table.layer, kind, data), x = b[0], y = b[1] + data.st.size * scale * (TITLE + 0.55), f;
            if (Math.abs(scale - 1) > 0.0005) g.resize(scale * 100, scale * 100, true, true, true, true, scale * 100, Transformation.TOPLEFT);
            if (ab >= 0) {
                var a = d.artboards[ab].artboardRect, m = marginOf(a), other = groupsOf(d, kind === N ? B : N, ab), o = other.length ? frameOf(other[0]) : null;
                y = a[1] - m;
                if (o && o[1] > y - data.st.size * scale * TITLE && o[3] < y) y = o[3] - data.st.size * scale * 0.6;
                if (x < a[0] || x > (a[0] + a[2]) / 2) x = a[0] + m;
            }
            f = frameOf(g);
            if (kind === C && ab >= 0) {
                // 右上角；標題太長會碰到時放在標題下面
                x = a[2] - m - (f[2] - f[0]);
                y = a[1] - m;
                other = groupsOf(d, N, ab).concat(groupsOf(d, B, ab));
                for (var i = 0; i < other.length; i++) {
                    o = frameOf(other[i]);
                    if (o[2] > x && o[0] < a[2] - m && o[3] < y && o[1] > y - (f[1] - f[3])) y = o[3] - data.st.size * scale * 0.3;
                }
            }
            g.translate(x - f[0], y - f[1]);
        } finally { H().restoreTemp(saved); }
    }

    /* ---------- 第一次放進文件 ---------- */
    // 表格在工作區左下角，標題欄在右下角；放不下時標題欄放在表格上面
    function tableEm() { var w = 0; for (var i = 0; i < COLS.length; i++) w += COLS[i].w; return w; }

    function place(d, table, info, ab) {
        var a = d.artboards[ab].artboardRect;   // [左, 上, 右, 下]
        var margin = marginOf(a), active = d.activeLayer;
        var size = baseSize(a), layer = H().getLayer(d, true, LAYER), g, b, tb = null;
        if (table) {
            if (!table.st.size) table.st.size = size;
            g = draw(d, layer, T, table);
            b = frameOf(g);
            g.translate(a[0] + margin - b[0], a[3] + margin - b[3]);
            syncTitle(d, table, ab);
        }
        var gs = groupsOf(d, T, ab);
        if (gs.length) tb = frameOf(gs[0]);
        if (info) {
            if (!info.st.size) info.st.size = table ? table.st.size : size;
            g = draw(d, layer, I, info);
            b = frameOf(g);
            var to = infoSpot(a, b, tb, info.st.size);
            g.translate(to[0] - b[0], to[1] - b[3]);
        }
        try { d.activeLayer = active; } catch (e) {}
    }

    // 標題欄放哪裡 [左, 下]：右下角，跟表格（tb）碰到時放在表格上面
    function infoSpot(a, b, tb, size) {
        var margin = marginOf(a), x = a[2] - margin - (b[2] - b[0]), y = a[3] + margin;
        if (tb && tb[2] + size > x && tb[0] < a[2] && tb[2] > a[0] && tb[3] < y + (b[1] - b[3]) && tb[1] > y) y = tb[1] + size;
        return [x, y];
    }

    /* ---------- 字級配合工作區 ---------- */
    // 工作區這麼寬時的字級：表格約佔 68%，旁邊放得下標題欄
    function baseSize(a) { return tenth((a[2] - a[0]) * 0.68 / tableEm()); }
    function tenth(v) { return Math.max(1, Math.floor(v * 10 + 0.001) / 10); }
    function pageKey(a) { return Math.round(a[2] - a[0]) + "," + Math.round(a[1] - a[3]); }

    // w、h：表格的寬、高，iw、ih：標題欄的寬、高（沒有 = 0），都是字級的倍數（內容長的欄會加寬，所以量畫出來的）。
    // 橫的工作區：表格和標題欄並排；直的，或並排字會太小：表格佔滿寬度，標題欄在上面。高度最多佔六成
    function fitSize(a, w, h, iw, ih) {
        var m = marginOf(a), W = a[2] - a[0], H0 = a[1] - a[3], room = W - m * 2, base = W * 0.68 / tableEm(), size;
        var beside = iw ? room / (w + iw + 1) : base;
        if (W >= H0 && beside >= base * 0.75) {
            size = Math.min(base, beside);
            h = Math.max(h, ih);
        } else {
            size = Math.min(W >= H0 ? base : base * 1.5, room / w);
            h += ih ? ih + 1 : 0;
        }
        return tenth(Math.min(size, (H0 - m * 2) * 0.6 / h));
    }

    function scaleOf(g, m) { var b = frameOf(g); return m && m.w ? (b[2] - b[0]) / m.w : 1; }

    // 工作區現在是上次的幾倍；長寬比例不一樣 = 0
    function pageRatio(a, fit) {
        var p = String(fit).split(","), kw = (a[2] - a[0]) / Number(p[0]), kh = (a[1] - a[3]) / Number(p[1]);
        return kw > 0 && Math.abs(kw - kh) < 0.01 * kw ? kw : 0;
    }
    // 工作區改了大小，表格沒有跟著：要重新排。整個工作區連內容一起縮放的不算（比例已經對了）
    function outgrown(d, ab) {
        var gs = groupsOf(d, T, ab), m = gs.length ? metaOf(gs[0], T) : null, a = d.artboards[ab].artboardRect;
        if (!m || !m.data || !m.data.fit || m.data.fit === pageKey(a)) return false;
        var k = pageRatio(a, m.data.fit);
        return !k || Math.abs(scaleOf(gs[0], m) - k) > 0.01 * k;
    }

    function moveTo(g, x, bottom) {
        var saved = H().openAncestors(g), b = frameOf(g);
        try { g.translate(x - b[0], bottom - b[3]); } finally { H().restoreTemp(saved); }
    }
    function dropAll(gs) {
        for (var i = gs.length - 1; i >= 0; i--) {
            var saved = H().openAncestors(gs[i]);
            try { gs[i].remove(); } finally { H().restoreTemp(saved); }
        }
    }

    // 內容寫好之後：照工作區大小調整字級。all：連位置都重新排（按「配合工作區」、工作區改了大小）；
    // 平常只有差超過 3% 才改（例如備註變長，表格放不下），搬過的留在原地，手動縮放過的不動
    function fitPage(d, ab, all) {
        var gs = groupsOf(d, T, ab), is = groupsOf(d, I, ab), tm = gs.length ? metaOf(gs[0], T) : null, im = is.length ? metaOf(is[0], I) : null;
        if (!tm || !tm.data) return 0;
        var table = cleanTable(tm.data), info = im && im.data ? cleanInfo(im.data) : null, a = d.artboards[ab].artboardRect, m = marginOf(a), i, g, tb, b, to;
        if (!all && !table.fit) return 0;
        var ks = scaleOf(gs[0], tm), ki = info ? scaleOf(is[0], im) : 1, old = table.st.size;
        if (!all && outgrown(d, ab)) all = true;
        var size = fitSize(a, tm.w / old, tm.h / old, info ? im.w / info.st.size : 0, info ? im.h / info.st.size : 0), home = all;
        if (!all) {
            if (Math.abs(ks - (pageRatio(a, table.fit) || 1)) > 0.01 * ks) return 0;
            if (Math.abs(size / (old * ks) - 1) <= 0.03 && (!info || Math.abs(size / (info.st.size * ki) - 1) <= 0.03)) return 0;
            tb = frameOf(gs[0]);
            b = info ? frameOf(is[0]) : null;
            home = Math.abs(tb[0] - a[0] - m) < 2 && Math.abs(tb[3] - a[3] - m) < 2 && (!b || Math.abs(a[2] - m - b[2]) < 2);
        }
        table.st.size = all ? size : Math.round(size / ks * 1000) / 1000;
        if (all) table.fit = pageKey(a);
        for (i = 0; i < gs.length; i++) {
            g = redraw(d, gs[i], T, table, all);
            if (i) continue;
            if (home) moveTo(g, a[0] + m, a[3] + m);
            tb = frameOf(g);
        }
        if (info) {
            info.st.size = all ? size : Math.round(size / ki * 1000) / 1000;
            for (i = 0; i < is.length; i++) {
                g = redraw(d, is[i], I, info, all);
                if (i || !home) continue;
                to = infoSpot(a, frameOf(g), tb, size);
                moveTo(g, to[0], to[1]);
            }
        }
        // 標題、右上角的機密標示：重新放（機密標示在 syncConf 補回來）
        if (all) {
            dropAll(groupsOf(d, N, ab));
            dropAll(groupsOf(d, C, ab));
        }
        syncTitle(d, table, ab);
        return 1;
    }

    /* ---------- 工作區名稱：有標題欄的，叫「名稱_版次_日期」，例如 AB1-CMF_1.0_26'1231 ---------- */
    // 這一頁的標題、版次、日期；標題欄和印刷標題欄都有時照標題欄。沒有 = null
    function revOf(d, ab) {
        var info = noted(d, I, ab), art = info ? null : noted(d, A, ab), t = null;
        if (info) t = noted(d, N, ab);
        if (!info && !art) return null;
        return info ? { title: t ? str(t.text) : "", rev: str(info.rev), date: str(info.date) } : { title: str(art.title), rev: str(art.rev), date: str(art.date) };
    }
    function noted(d, kind, ab) {
        var gs = groupsOf(d, kind, ab), m = gs.length ? metaOf(gs[0], kind) : null;
        return m && m.data ? m.data : null;
    }

    // 2026/12/31 → 26'1231；看不懂 = ""
    function shortDate(s) {
        var m = /(\d{4})\D+(\d{1,2})\D+(\d{1,2})/.exec(s);
        return m ? m[1].substring(2) + "'" + ("0" + m[2]).slice(-2) + ("0" + m[3]).slice(-2) : "";
    }
    function revTail(r) { return (r.rev ? "_" + r.rev : "") + (shortDate(r.date) ? "_" + shortDate(r.date) : ""); }

    // 複製工作區時 Illustrator 在名稱最後加「 複本」（英文版「 copy」，第二份再加數字）。回傳 [前面的名稱, 加上去的那段]
    // 這裡和 dropRev 逐字比對，不用正規表示式：測試時 Illustrator 曾經在比對工作區名稱時卡住
    var COPIES = ["複本", "拷貝", "copy"];
    function splitCopy(s) {
        var end = s.length, i, w, p;
        while (end > 0 && " 0123456789".indexOf(s.charAt(end - 1)) >= 0) end--;
        for (i = 0; i < COPIES.length; i++) {
            w = COPIES[i];
            p = end - w.length;
            if (p < 2 || s.substring(p, end).toLowerCase() !== w || s.charAt(p - 1) !== " ") continue;
            while (p > 0 && s.charAt(p - 1) === " ") p--;
            if (p > 0) return [s.substring(0, p), s.substring(p)];
        }
        return [s, ""];
    }
    // 拿掉最後面的「_版次_26'1231」；不是這樣結尾就原樣
    function dropRev(s) {
        var d = s.lastIndexOf("_"), i, c, r;
        if (d < 1 || s.length - d !== 8) return s;
        for (i = 1; i < 8; i++) {
            c = s.charAt(d + i);
            if (i === 3 ? c !== "'" : (c < "0" || c > "9")) return s;
        }
        r = s.lastIndexOf("_", d - 1);
        return r < 0 ? s : s.substring(0, r);
    }

    // was：寫入之前的。標題、版次、日期有變（或剛加上標題欄）才改名。
    // 名稱：自己取的留著，只換後面的版次、日期；還是預設的「工作區域 1」，或本來就是照標題取的，用標題。回傳新的名稱，沒改 = ""
    function nameArtboard(d, ab, was) {
        var now = revOf(d, ab), board = d.artboards[ab], base = String(board.name), name;
        if (!now || (was && was.title === now.title && was.rev === now.rev && was.date === now.date)) return "";
        var tail = was ? revTail(was) : "";
        if (tail && base.length > tail.length && base.substring(base.length - tail.length) === tail) base = base.substring(0, base.length - tail.length);
        else base = dropRev(base);
        // 複製出來的：版次、日期夾在「複本」前面，也要拿掉，不然會重複
        var parts = splitCopy(base);
        if (parts[1]) {
            base = dropRev(parts[0]);
            base = now.title && was && was.title !== now.title && base === was.title ? now.title : base + parts[1];
        }
        if (now.title && (/^\s*(工作區域|工作區|画板|Artboard)?\s*\d*\s*$/i.test(base) || (was && was.title === base))) base = now.title;
        name = base + revTail(now);
        if (name === String(board.name)) return "";
        board.name = name;
        return name;
    }

    /* ---------- 面板呼叫的函式（CMFTable.*） ---------- */
    function fail(e) { return '{"ok":false,"msg":"' + H().esc(e.message || e) + '"}'; }

    // 面板每秒問一次，有變才重新讀：目前的工作區；sig = 在成品上直接改過、還沒讀回去的地方。
    // 只看表格圖層裡的，圖很複雜時也快
    // marks：標註分頁開著，順便回報選了幾個標註（選兩個以上才出現對齊按鈕）
    function page(marks) {
        var coords = H().useDocCoords();
        try {
            if (app.documents.length === 0) return '{"ok":true,"doc":null}';
            var d = app.activeDocument;
            var ab = d.artboards.getActiveArtboardIndex();
            return '{"ok":true,"doc":' + json(H().docKey(d)) + ',"ab":' + ab + ',"name":' + json(d.artboards[ab].name) + ',"size":' + json(pageKey(d.artboards[ab].artboardRect)) + ',"sig":' + json(canvasSig(d, ab)) +
                (marks ? ',"labels":' + H().selectedLabels(d).length : "") + "}";
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    // 表格改了哪些顏色：[[原本的文字, 原本的色碼, 新的文字, 新的色碼], ...]。同一列才比；別列還在用原本的顏色就不算
    function colorOf(r) { return [r.color || String(r.hex || "").toUpperCase(), r.hex || "none"]; }
    function recolored(was, now) {
        var out = [], used = {}, i, k;
        for (i = 0; i < now.rows.length; i++) used[colorOf(now.rows[i]).join("|")] = true;
        for (i = 0; i < was.rows.length; i++) {
            var a = colorOf(was.rows[i]);
            if (!(was.rows[i].color || was.rows[i].hex) || used[a.join("|")]) continue;
            for (k = 0; k < now.rows.length; k++) {
                var r = now.rows[k], b = colorOf(r);
                if (r.n !== was.rows[i].n || !(r.color || r.hex)) continue;
                out.push([a[0], a[1], b[0], b[1]]);
                used[a.join("|")] = true;
                break;
            }
        }
        return out;
    }

    function canvasSig(d, ab) {
        var out = [], L = H().getLayer(d, false, LAYER), kinds = [[T, cleanTable], [N, cleanTitle], [I, cleanInfo], [A, cleanArt], [B, cleanTitle], [C, cleanTitle]], i, k, j;
        for (i = 0; L && i < L.groupItems.length; i++) {
            var g = L.groupItems[i];
            for (k = 0; k < kinds.length; k++) {
                if (!isKind(g, kinds[k][0]) || H().pageOf(d, frameOf(g)) !== ab) continue;
                var m = metaOf(g, kinds[k][0]);
                if (!m || !m.data || !m.v) continue;
                var data = kinds[k][1](m.data), found = harvest(d, g, kinds[k][0], data);
                for (j = 0; j < found.length; j++) out.push(found[j].join("|") + ">" + valueOf(kinds[k][0], data, found[j]));
            }
        }
        return out.join("\n");
    }

    // harvest 讀到的一格現在的值
    function valueOf(kind, data, f) {
        if (kind !== T) return data[f[2]];
        for (var i = 0; i < data.rows.length; i++) if (data.rows[i].n === f[1]) return data.rows[i][f[2]];
        return "";
    }

    // 面板寫進來之前，成品上又直接改過、面板還沒讀到的：面板沒改的那幾格，留成品上的
    function keepCanvas(d, kind, clean, data, ab) {
        var gs = groupsOf(d, kind, ab), i, j, r, o;
        for (i = 0; i < gs.length; i++) {
            var m = metaOf(gs[i], kind);
            if (!m || !m.data || !m.v) continue;
            var was = clean(m.data), now = clean(m.data), found = harvest(d, gs[i], kind, now);
            for (j = 0; j < found.length; j++) {
                o = data;
                if (kind === T) for (r = 0, o = null; r < data.rows.length; r++) {
                    // 同一列（換過順序的不猜）
                    if (data.rows[r].n === found[j][1] && data.rows[r].name === valueOf(T, was, [0, found[j][1], "name"])) o = data.rows[r];
                }
                if (o && o[found[j][2]] === found[j][3]) o[found[j][2]] = valueOf(kind, now, found[j]);
            }
        }
        return data;
    }

    // 目前工作區的零件、表格、標題欄。base：這一頁沒有標題欄時，印刷標題欄跟著哪一頁的（baseAb）
    function read() {
        var coords = H().useDocCoords();
        try {
            if (app.documents.length === 0) return '{"ok":true,"doc":null}';
            var d = app.activeDocument, edits = [], ab = d.artboards.getActiveArtboardIndex(), from = follows(infoPages(d), ab);
            var table = tableData(d, edits, ab), info = dataOf(d, I, cleanInfo, edits, groupsOf(d, I, ab)), art = artData(d, edits, ab);
            withConf(d, info, art, edits, ab);
            return '{"ok":true,"doc":' + json(H().docKey(d)) + ',"name":' + json(d.name) +
                ',"nums":' + json(H().numbers(d, ab)) + ',"table":' + json(table) + ',"info":' + json(info) +
                ',"base":' + (from >= 0 && from !== ab ? json(dataOf(d, I, cleanInfo, null, groupsOf(d, I, from))) : "null") + ',"baseAb":' + from + ',"baseName":' + json(from >= 0 ? d.artboards[from].name : "") + ',"pages":' + d.artboards.length +
                ',"art":' + json(art) + ',"artAb":' + ab + ',"size":' + json(pageKey(d.artboards[ab].artboardRect)) + ',"outgrown":' + (outgrown(d, ab) ? "true" : "false") + ',"artName":' + json(d.artboards[ab].name) + ',"sig":' + json(canvasSig(d, ab)) + ',"edits":' + json(edits) + "}";
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    // o = { doc, artAb: 哪個工作區, table, info, art, base, baseAb, refit, moves: [[舊編號, 新編號], ...], drops: [編號, ...] }：table、info 沒有就不動，這個工作區還沒有的會放進去；
    // refit：字級和位置照工作區大小重新排（見 fitPage）；新的表格都是。moves：列換了號碼時，標註也跟著換；drops：刪掉的零件（原本的編號），標註一起刪
    function save(optStr) {
        var coords = H().useDocCoords();
        try {
            var d = H().getDoc(), o = eval("(" + optStr + ")"), sel = d.selection;
            if (o.doc && o.doc !== H().docKey(d)) return '{"ok":false,"other":true,"msg":"已經換到別的文件，剛才的修改沒有寫進去"}';
            var table = o.table ? cleanTable(o.table) : null, info = o.info ? cleanInfo(o.info) : null, n = 0;
            if (o.artAb >= d.artboards.length) return '{"ok":false,"other":true,"msg":"那個工作區已經刪掉了，剛才的修改沒有寫進去"}';
            var ab = H().pageIndex(d, o.artAb), newT = table && !groupsOf(d, T, ab).length, newI = info && !groupsOf(d, I, ab).length;
            var before = revOf(d, ab);
            var base = !info && o.base && o.baseAb >= 0 && groupsOf(d, I, o.baseAb).length ? cleanInfo(o.base) : null;
            var colors = [], who = info || (o.art ? o.art : null), mark = who ? keepCanvas(d, C, cleanTitle, { text: confText(str(who.conf)), st: cleanStyle(who.st) }, ab).text : "";
            if (info) info.conf = confName(mark);
            if (o.art) o.art.conf = confName(mark);
            if (table && !newT) {
                var m0 = metaOf(groupsOf(d, T, ab)[0], T), was = m0 && m0.data && !(o.moves && o.moves.length) && !(o.drops && o.drops.length) ? cleanTable(m0.data) : null;
                if (o.table.fit === undefined && m0 && m0.data) table.fit = str(m0.data.fit);
                keepCanvas(d, T, cleanTable, table, ab);
                table.title = keepCanvas(d, N, cleanTitle, { text: table.title, st: table.st }, ab).text;
                n += updateTable(d, table, ab);
                if (was) colors = recolored(was, table);
            }
            if (info && !newI) n += update(d, I, keepCanvas(d, I, cleanInfo, info, ab), cleanInfo, false, ab);
            if (base) n += update(d, I, base, cleanInfo, false, o.baseAb);
            if (newT) {
                // 字級照這一頁算，不用別頁的
                table.st.size = 0;
                table.fit = pageKey(d.artboards[ab].artboardRect);
                if (newI) info.st.size = 0;
            }
            if (newT || newI) {
                place(d, newT ? table : null, newI ? info : null, ab);
                n++;
            }
            var own = o.art ? keepCanvas(d, A, cleanArt, cleanArt(o.art), ab) : null;
            if (own) own.title = keepCanvas(d, B, cleanTitle, { text: own.title, st: own.st }, ab).text;
            if (own || info) n += updateArt(d, own, ab, info || base || own, info ? ab : (base ? o.baseAb : -1));
            n += fitPage(d, ab, !!o.refit);
            n += syncConf(d);
            if (o.drops && o.drops.length) H().removeNumbers(d, o.drops, ab);
            if (o.moves && o.moves.length) H().mapNumbers(d, o.moves, ab);     // 最後才換：前面失敗時標註還沒動，面板可以再試一次
            H().recolor(d, colors, ab);
            var named = nameArtboard(d, ab, before);
            if (!sel || !sel.length) d.selection = null;
            return '{"ok":true,"named":' + json(named) + ',"changed":' + n + ',"created":' + (newT || newI ? "true" : "false") + "}";
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    // 表格的列號，由小到大；沒有表格 = []
    function rowNumbers(d, ab) {
        var out = [], coords = H().useDocCoords(), data;
        try { data = dataOf(d, T, cleanTable, null, groupsOf(d, T, H().pageIndex(d, ab))); } finally { H().restoreCoords(coords); }
        if (data) for (var i = 0; i < data.rows.length; i++) out.push(data.rows[i].n);
        return out.sort(function (a, b) { return a - b; });
    }

    // 標註改了編號（依位置排序）：表格的列跟著換。map(n) 回傳新的編號，沒有這個編號的標註時回傳 0，排到最後
    function moved(d, map, ab) {
        var data, max = 0, rest = [], i, n, coords = H().useDocCoords();
        ab = H().pageIndex(d, ab);
        try {
            data = tableData(d, null, ab);
            if (!data) return;
            for (i = 0; i < data.rows.length; i++) {
                n = map(data.rows[i].n);
                if (n > 0) { data.rows[i].n = n; max = Math.max(max, n); }
                else rest.push(data.rows[i]);
            }
            var nums = H().numbers(d, ab);
            for (i = 0; i < nums.length; i++) max = Math.max(max, nums[i].num);
            for (i = 0; i < rest.length; i++) rest[i].n = ++max;
            updateTable(d, cleanTable(data), ab);
        } finally { H().restoreCoords(coords); }
    }

    // 選取表格或標題欄，並把畫面移過去
    function select(what) {
        var coords = H().useDocCoords();
        try {
            var d = H().getDoc(), gs = groupsOf(d, what === "info" ? I : T, H().pageIndex(d));
            if (!gs.length) return '{"ok":false,"msg":"這個工作區找不到' + (what === "info" ? "標題欄" : "表格") + '"}';
            d.selection = gs;
            var b = frameOf(gs[0]);
            d.views[0].centerPoint = [(b[0] + b[2]) / 2, (b[1] + b[3]) / 2];
            return '{"ok":true,"msg":"已選取' + (what === "info" ? "標題欄" : "表格") + '，可以搬動或縮放，之後更新會維持"}';
        } catch (e) { return fail(e); }
        finally { H().restoreCoords(coords); }
    }

    return { page: page, read: read, save: save, moved: moved, rowNumbers: rowNumbers, select: select };
})();
