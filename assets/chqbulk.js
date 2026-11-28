/* "Print many cheques" on cheque.niveshsahayak.in (byof2-cheque, 28 Nov 2026).
   Drop a payment list (Excel / CSV from Tally, Busy, Marg or your own sheet) or a Tally day book XML: payee, amount, date, cheque no.
   (or a first number), A/C payee, bearer or order. Every row is checked (chqcore.js), then all good cheques print in one go on the chosen
   bank layout (moved in mm after a test print on plain paper), with the amount in words and the A/C payee crossing. The cheques printed
   go into a cheques-issued register kept in this browser (Excel, or print / PDF). Nothing leaves the browser. English only (owner, 28 Nov).
   Mounts in <div data-chq-bulk>.
   Designed & Developed by: Nivesh Sahayak (https://www.niveshsahayak.in/) */
(function () {
  'use strict';
  var NS = window.NS, C = window.NSChq, $ = function (s, r) { return (r || document).querySelector(s); }, $$ = function (s, r) { return [].slice.call((r || document).querySelectorAll(s)); };
  var esc = NS.esc, t = function (k, v) { return NS.t(k, v); };
  var KL = 'ns-chq-layouts', KS = 'ns-chq-set', KR = 'ns-chq-issued', SHOW = 300;
  var S = { rows: null, from: '', L: null, src: null, res: null, only: false, sample: false, tally: null, lastPrinted: null };

  function ls(k, d) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
  function layouts() { var l = ls(KL, null); if (!l || !l.list || !l.list.length) l = { cur: 0, list: [C.layout()] }; return l; }
  function cur() { var l = layouts(); return C.layout(l.list[l.cur] || l.list[0]); }
  function set() { return Object.assign({ start: '', limit: 200000, acp: true, bearer: 'order', dated: '' }, ls(KS, {})); }
  function reg() { return ls(KR, []); }
  function used() { var u = {}; reg().forEach(function (c) { if (c.chq) u[c.chq] = 1; }); return u; }
  function inr(n) { return '₹' + C.money(n); }

  function card() {
    var o = set();
    return '<section class="gt-card cq" aria-labelledby="cq-h"><h2 id="cq-h">' + esc(t('cq.h')) + '</h2>' +
      '<p class="soft">' + esc(t('cq.help')) + '</p>' +
      '<ol class="bk-steps"><li>' + esc(t('cq.s1')) + '</li><li>' + esc(t('cq.s2')) + '</li><li>' + esc(t('cq.s3')) + '</li></ol>' +
      '<div class="bk-drop" data-cq-drop tabindex="0" role="button"><b>' + esc(t('cq.drop')) + '</b><span class="soft">' + esc(t('cq.drophow')) + '</span>' +
      '<span class="row"><span class="btn primary" data-cq-pick>' + esc(t('cq.choose')) + '</span><button type="button" class="btn" data-cq-sample>' + esc(t('cq.sample')) + '</button><button type="button" class="btn" data-cq-blank>' + esc(t('cq.blank')) + '</button></span>' +
      '<input type="file" data-cq-file accept=".xlsx,.csv,.txt,.xml,text/csv,text/xml" hidden></div>' +
      '<div class="cq-opts">' +
      '<label>' + esc(t('cq.o.start')) + '<input data-cq-o="start" inputmode="numeric" maxlength="12" value="' + esc(o.start) + '" placeholder="000101"></label>' +
      '<label>' + esc(t('cq.o.limit')) + '<input data-cq-o="limit" inputmode="numeric" value="' + esc(o.limit || '') + '"></label>' +
      '<label>' + esc(t('cq.o.dated')) + '<input type="date" data-cq-o="dated" value="' + esc(o.dated) + '"></label>' +
      '<label>' + esc(t('cq.o.acp')) + '<select data-cq-o="acp"><option value="1"' + (o.acp ? ' selected' : '') + '>' + esc(t('cq.yes')) + '</option><option value="0"' + (o.acp ? '' : ' selected') + '>' + esc(t('cq.no')) + '</option></select></label>' +
      '<label>' + esc(t('cq.o.bearer')) + '<select data-cq-o="bearer"><option value="order"' + (o.bearer === 'bearer' ? '' : ' selected') + '>' + esc(t('cq.order')) + '</option><option value="bearer"' + (o.bearer === 'bearer' ? ' selected' : '') + '>' + esc(t('cq.bearer')) + '</option></select></label>' +
      '</div><p class="bk-priv">🔒 ' + esc(t('cq.priv')) + '</p>' +
      '<div data-cq-out aria-live="polite"></div>' + layoutBox() + regBox() + '</section>';
  }

  /* ---------- the bank layout ---------- */
  var FIELDS = [['date', 'cq.f.date'], ['payee', 'cq.f.payee'], ['words1', 'cq.f.w1'], ['words2', 'cq.f.w2'], ['figs', 'cq.f.figs'], ['bearer', 'cq.f.bearer'], ['acp', 'cq.f.acp']];
  function num(name, v, step) { return '<input type="number" step="' + (step || 0.5) + '" data-cq-l="' + name + '" value="' + v + '">'; }
  function layoutBox() {
    var l = layouts(), L = cur();
    return '<details class="cq-lay" data-cq-lay><summary>' + esc(t('cq.lay.h')) + ': <b>' + esc(L.name) + '</b></summary>' +
      '<p class="soft">' + esc(t('cq.lay.help')) + '</p>' +
      '<div class="row"><label>' + esc(t('cq.lay.pick')) + ' <select data-cq-laypick>' + l.list.map(function (x, i) { return '<option value="' + i + '"' + (i === l.cur ? ' selected' : '') + '>' + esc(x.name) + '</option>'; }).join('') + '</select></label>' +
      '<button type="button" class="btn sm" data-cq-laynew>' + esc(t('cq.lay.new')) + '</button>' + (l.list.length > 1 ? '<button type="button" class="btn sm danger" data-cq-laydel>' + esc(t('cq.lay.del')) + '</button>' : '') + '</div>' +
      '<div class="cq-grid"><label>' + esc(t('cq.lay.name')) + '<input data-cq-l="name" value="' + esc(L.name) + '" maxlength="40"></label>' +
      '<label>' + esc(t('cq.lay.w')) + num('w', L.w) + '</label><label>' + esc(t('cq.lay.hh')) + num('h', L.h) + '</label><label>' + esc(t('cq.lay.font')) + num('font', L.font) + '</label>' +
      '<label>' + esc(t('cq.lay.dx')) + num('dx', L.dx, 0.25) + '</label><label>' + esc(t('cq.lay.dy')) + num('dy', L.dy, 0.25) + '</label>' +
      '<label>' + esc(t('cq.lay.page')) + '<select data-cq-l="page"><option value="leaf"' + (L.page === 'a4' ? '' : ' selected') + '>' + esc(t('cq.lay.leaf')) + '</option><option value="a4"' + (L.page === 'a4' ? ' selected' : '') + '>' + esc(t('cq.lay.a4')) + '</option></select></label>' +
      '<label>' + esc(t('cq.lay.ax')) + num('ax', L.ax) + '</label><label>' + esc(t('cq.lay.ay')) + num('ay', L.ay) + '</label></div>' +
      '<div class="tbl-wrap"><table class="cq-ft"><thead><tr><th>' + esc(t('cq.lay.field')) + '</th><th>' + esc(t('cq.lay.x')) + '</th><th>' + esc(t('cq.lay.y')) + '</th><th>' + esc(t('cq.lay.wd')) + '</th></tr></thead><tbody>' +
      FIELDS.map(function (f) { var p = L[f[0]]; return '<tr><th scope="row">' + esc(t(f[1])) + '</th><td>' + num(f[0] + '.x', p.x) + '</td><td>' + num(f[0] + '.y', p.y) + '</td><td>' + (f[0] === 'date' ? num('date.pitch', p.pitch, 0.1) : 'w' in p ? num(f[0] + '.w', p.w) : '') + '</td></tr>'; }).join('') +
      '</tbody></table></div>' +
      '<div class="cq-prev" data-cq-prev></div>' +
      '<div class="row"><button type="button" class="btn" data-cq-test>' + esc(t('cq.test')) + '</button><button type="button" class="btn sm" data-cq-layreset>' + esc(t('cq.lay.reset')) + '</button></div></details>';
  }
  function saveLayout(L) { var l = layouts(); l.list[l.cur] = L; lsSet(KL, l); }
  function preview(el) {
    var box = $('[data-cq-prev]', el); if (!box) return;
    var c = (S.res && S.res.list.filter(function (x) { return x.st !== 'bad'; })[0]) || demo();
    var L = cur(), wpx = Math.min(box.clientWidth || 600, 760), sc = wpx / (L.w * 3.7795);
    box.innerHTML = '<div class="cq-scale" style="width:' + wpx + 'px;height:' + Math.round(L.h * 3.7795 * sc) + 'px"><div style="transform:scale(' + sc + ');transform-origin:0 0">' + C.leaf(c, L, true) + '</div></div>';
  }
  function demo() { var c = C.check([{ r: 1, payee: 'Garg Steel Traders', amt: 125000, date: NS.today(), chq: '000101', acp: true, bearer: 'order' }], { today: NS.today(), layout: cur(), words: NS.inWords }).list[0]; return c; }

  /* ---------- the register ---------- */
  function regBox() {
    var R = reg(), tot = R.reduce(function (a, c) { return a + (+c.amt || 0); }, 0);
    return '<details class="cq-reg" data-cq-reg><summary>' + esc(t('cq.reg.h')) + ' (' + R.length + ')</summary>' +
      '<p class="soft">' + esc(t('cq.reg.help')) + '</p>' +
      (R.length ? '<p>' + esc(t('cq.reg.sum', { n: R.length, a: inr(tot) })) + '</p><div class="row"><button type="button" class="btn" data-cq-regx>' + esc(t('cq.reg.xl')) + '</button><button type="button" class="btn" data-cq-regp>' + esc(t('cq.reg.pdf')) + '</button><button type="button" class="btn sm danger" data-cq-regclr>' + esc(t('cq.reg.clr')) + '</button></div>' : '<p class="soft">' + esc(t('cq.reg.none')) + '</p>') +
      '</details>';
  }

  /* ---------- reading ---------- */
  function fromFile(el, f) {
    var out = $('[data-cq-out]', el);
    if (/\.xls$/i.test(f.name)) { out.innerHTML = '<p class="note bad-note">' + esc(t('cq.xls')) + '</p>'; return; }
    out.innerHTML = '<div class="shim" style="height:90px"></div>';
    f.arrayBuffer().then(function (buf) {
      var b = new Uint8Array(buf), head = '';
      try { head = new TextDecoder(b[0] === 0xFF || b[0] === 0xFE ? 'utf-16le' : 'utf-8').decode(b.slice(0, 600)); } catch (e) {}
      if (/\.xml$/i.test(f.name) || /<ENVELOPE|<TALLYMESSAGE|<VOUCHER/i.test(head)) {
        if (!window.NSTallyIn) throw new Error('tally');
        var M = window.NSTallyIn.collect([b]), T = C.fromTally(M);
        if (!T.list.length) { out.innerHTML = '<p class="note bad-note">' + esc(t('cq.tally.none', { n: T.skipped.notPay + T.skipped.noCheque })) + '</p>'; return; }
        S = Object.assign(S, { rows: null, from: f.name, L: null, src: T.list, tally: T, sample: false, only: false }); run(el); return;
      }
      return NS.xlsx.read(f, { keepEmpty: true }).then(function (rows) { start(el, rows, f.name, false); });
    }).catch(function (er) { out.innerHTML = '<p class="note bad-note">' + esc(t('cq.unread', { f: f.name })) + '</p>'; });
  }
  function start(el, rows, from, sample) {
    var L = C.findLayout(rows, window.NSTpl);
    S = Object.assign(S, { rows: rows, from: from, L: L, sample: sample, tally: null, only: false });
    if (!L || !('payee' in L.map) || !('amt' in L.map)) { cols(el, rows, L); return; }
    S.src = C.fromRows(rows, L, window.NSTpl); run(el);
  }
  /* no heading found for payee or amount: let the visitor point at the columns */
  function cols(el, rows, L) {
    var out = $('[data-cq-out]', el), hr = L ? L.row : 0, heads = rows[hr] || [];
    var opt = function (f) { return '<select data-cq-col="' + f + '"><option value="">' + esc(t('cq.col.none')) + '</option>' + heads.map(function (h, i) { return '<option value="' + i + '"' + (L && L.map[f] === i ? ' selected' : '') + '>' + esc(String.fromCharCode(65 + (i % 26)) + ': ' + (h || '')) + '</option>'; }).join('') + '</select>'; };
    out.innerHTML = '<div class="note"><p><b>' + esc(t('cq.col.h')) + '</b> ' + esc(t('cq.col.help')) + '</p><label>' + esc(t('cq.col.row')) + ' <input type="number" min="1" data-cq-hr value="' + (hr + 1) + '" style="width:5em"></label><div class="cq-grid">' +
      C.COLS.map(function (c) { return '<label>' + esc(c.h) + (c.need ? ' *' : '') + opt(c.k) + '</label>'; }).join('') + '</div><button type="button" class="btn primary" data-cq-colgo>' + esc(t('cq.col.go')) + '</button></div>';
    $('[data-cq-hr]', out).addEventListener('change', function () { var r = Math.max(0, (+this.value || 1) - 1); cols(el, rows, { row: r, map: (L && L.map) || {} }); });
    $('[data-cq-colgo]', out).addEventListener('click', function () {
      var map = {}; $$('[data-cq-col]', out).forEach(function (s) { if (s.value !== '') map[s.getAttribute('data-cq-col')] = +s.value; });
      if (!('payee' in map) || !('amt' in map)) { NS.toast(t('cq.col.need'), 'bad'); return; }
      S.L = { row: Math.max(0, (+$('[data-cq-hr]', out).value || 1) - 1), map: map }; S.src = C.fromRows(rows, S.L, window.NSTpl); run(el);
    });
  }

  /* ---------- checking and showing ---------- */
  function opts() { var o = set(); return { today: NS.today(), start: o.start, limit: +o.limit || 0, acpDefault: !!o.acp, bearerDefault: o.bearer, dateDefault: o.dated, layout: cur(), used: used(), words: NS.inWords }; }
  function run(el) { if (!S.src) return; S.res = C.check(S.src, opts()); draw(el); preview(el); }
  function draw(el) {
    var out = $('[data-cq-out]', el), R = S.res, s = R.sum, good = s.ok + s.warn;
    var list = S.only ? R.list.filter(function (c) { return c.st !== 'ok'; }) : R.list;
    var map = S.L ? Object.keys(S.L.map).map(function (k) { var c = C.COLS.filter(function (x) { return x.k === k; })[0]; return esc(c ? c.h : k) + ' = ' + esc((S.rows[S.L.row] || [])[S.L.map[k]] || ''); }).join(' · ') : '';
    out.innerHTML = '<div class="bk-sum"><p><b>' + esc(S.from) + '</b>' + (S.sample ? ' <span class="pill">' + esc(t('cq.samplepill')) + '</span>' : '') + '</p>' +
      (S.tally ? '<p class="soft">' + esc(t('cq.tally.read', { n: s.n, c: S.tally.company || 'Tally', x: S.tally.skipped.noCheque })) + '</p>' : '<p class="soft">' + esc(t('cq.read', { n: s.n, r: (S.L.row + 1) })) + ' ' + map + ' <button type="button" class="btn sm" data-cq-cols>' + esc(t('cq.cols')) + '</button></p>') +
      '<p>' + esc(t('cq.sum', { ok: s.ok, w: s.warn, b: s.bad, a: inr(s.total) })) + (s.more ? ' ' + esc(t('cq.more', { n: s.more, m: C.MAX })) : '') + '</p>' +
      '<div class="row"><button type="button" class="btn primary" data-cq-print' + (good ? '' : ' disabled') + '>' + esc(t('cq.print', { n: good })) + '</button>' +
      '<button type="button" class="btn" data-cq-test>' + esc(t('cq.test')) + '</button><button type="button" class="btn" data-cq-x>' + esc(t('cq.xl')) + '</button>' +
      '<label class="cq-only"><input type="checkbox" data-cq-only' + (S.only ? ' checked' : '') + '> ' + esc(t('cq.only')) + '</label></div>' +
      (s.bad ? '<p class="note bad-note">' + esc(t('cq.badnote', { n: s.bad })) + '</p>' : '') + '</div>' +
      '<div class="tbl-wrap"><table class="cq-tb"><thead><tr><th>' + esc(t('cq.c.row')) + '</th><th>' + esc(t('cq.c.st')) + '</th><th>' + esc(t('cq.c.no')) + '</th><th>' + esc(t('cq.c.date')) + '</th><th>' + esc(t('cq.c.payee')) + '</th><th class="n">' + esc(t('cq.c.amt')) + '</th><th>' + esc(t('cq.c.words')) + '</th><th>' + esc(t('cq.c.note')) + '</th></tr></thead><tbody>' +
      list.slice(0, SHOW).map(function (c) {
        return '<tr class="cq-' + c.st + '"><td>' + c.r + '</td><td>' + esc(t('cq.st.' + c.st)) + '</td><td class="mono">' + esc(c.chq) + (c.autoNo ? '*' : '') + '</td><td>' + esc(c.date ? NS.fmtDate(c.date) : '') + '</td><td>' + esc(c.payee) +
          '<small>' + esc((c.acp ? 'A/C payee' : 'Not crossed') + ' · ' + (c.bearer === 'bearer' ? 'Bearer' : 'Order') + (c.ref ? ' · ' + c.ref : '')) + '</small></td><td class="n">' + (isFinite(c.amt) ? esc(C.money(c.amt)) : '') + '</td><td><small>' + esc(c.words || '') + '</small></td><td>' +
          c.why.map(function (w) { return '<span class="cq-why">' + esc(w) + '</span>'; }).join('') + c.warn.map(function (w) { return '<span class="cq-warn">' + esc(w) + '</span>'; }).join('') + '</td></tr>';
      }).join('') + '</tbody></table></div>' + (list.length > SHOW ? '<p class="soft">' + esc(t('cq.first', { n: SHOW, m: list.length })) + '</p>' : '') +
      (R.list.some(function (c) { return c.autoNo; }) ? '<p class="soft">' + esc(t('cq.autono')) + '</p>' : '');
  }

  /* ---------- printing ---------- */
  function printHtml(html) {
    var f = document.createElement('iframe'); f.setAttribute('aria-hidden', 'true'); f.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden';
    document.body.appendChild(f);
    var w = f.contentWindow, d = w.document; d.open(); d.write(html); d.close();
    var done = false, go = function () { if (done) return; done = true; try { w.focus(); w.print(); } catch (e) { NS.toast(t('cq.noprint'), 'bad'); } setTimeout(function () { f.remove(); }, 60000); };
    if (d.readyState === 'complete') setTimeout(go, 250); else f.onload = function () { setTimeout(go, 250); };
  }
  function printAll(el) {
    var good = S.res.list.filter(function (c) { return c.st !== 'bad'; }); if (!good.length) return;
    printHtml(C.page(good, cur(), false));
    S.lastPrinted = good;
    var out = $('[data-cq-out]', el), box = document.createElement('div'); box.className = 'note cq-after';
    box.innerHTML = '<p>' + esc(t('cq.after', { n: good.length })) + '</p><div class="row"><button type="button" class="btn primary" data-cq-addreg>' + esc(t('cq.addreg')) + '</button></div>';
    var old = $('.cq-after', out); if (old) old.remove(); out.insertBefore(box, out.firstChild);
  }
  function testPrint() {
    var c = (S.res && S.res.list.filter(function (x) { return x.st !== 'bad'; })[0]) || demo();
    printHtml(C.page([c], cur(), true));
  }
  function regPdf() {
    var R = reg(), rows = C.regRows(R);
    var html = '<!doctype html><html><head><meta charset="utf-8"><title>Cheques issued</title><style>@page{size:A4 landscape;margin:12mm}body{font:10pt Arial,sans-serif;color:#000}table{border-collapse:collapse;width:100%}th,td{border:1px solid #999;padding:3px 5px;text-align:left;vertical-align:top}td.n{text-align:right;white-space:nowrap}h1{font-size:14pt}' + NS.creditCss + '</style></head><body><h1>Cheques issued</h1><p>' + R.length + ' cheques, total ' + inr(R.reduce(function (a, c) { return a + (+c.amt || 0); }, 0)) + '</p><table><thead><tr>' +
      rows[0].map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + '</tr></thead><tbody>' + rows.slice(1).map(function (r) { return '<tr>' + r.map(function (v, i) { return i === 3 ? '<td class="n">' + esc(C.money(v)) + '</td>' : '<td>' + esc(v) + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</tbody></table>' + NS.creditLine() + '</body></html>';
    printHtml(html);
  }
  function dl(blob, name) { var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }
  function xl(rows, name) { return Promise.resolve(NS.xlsx.write([[name, rows]])).then(function (b) { dl(b instanceof Blob ? b : new Blob([b], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name + ' ' + NS.today() + '.xlsx'); }); }

  /* ---------- wiring (one delegated listener per mount) ---------- */
  function wireDrop(el) {
    var file = $('[data-cq-file]', el), drop = $('[data-cq-drop]', el);
    drop.addEventListener('click', function (e) { if (!e.target.closest('button')) file.click(); });
    drop.addEventListener('keydown', function (e) { if ((e.key === 'Enter' || e.key === ' ') && e.target === drop) { e.preventDefault(); file.click(); } });
    file.addEventListener('change', function () { if (file.files[0]) fromFile(el, file.files[0]); file.value = ''; });
    ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('on'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('on'); }); });
    drop.addEventListener('drop', function (e) { var f = e.dataTransfer && e.dataTransfer.files[0]; if (f) fromFile(el, f); });
  }
  function wire(el) {
    if (el.__cqw) return; el.__cqw = 1;
    el.addEventListener('change', function (e) {
      var x = e.target, o;
      if (x.matches('[data-cq-o]')) { o = set(); var k = x.getAttribute('data-cq-o'); o[k] = k === 'acp' ? x.value === '1' : x.value.trim(); lsSet(KS, o); run(el); }
      else if (x.matches('[data-cq-l]')) {
        var L = cur(), p = x.getAttribute('data-cq-l').split('.'), v = x.type === 'number' ? (parseFloat(x.value) || 0) : x.value;
        if (p.length === 2) L[p[0]][p[1]] = v; else L[p[0]] = v;
        saveLayout(L); if (p[0] === 'name') { relay(el); return; } run(el); preview(el);
      }
      else if (x.matches('[data-cq-laypick]')) { var l = layouts(); l.cur = +x.value; lsSet(KL, l); relay(el); run(el); }
      else if (x.matches('[data-cq-only]')) { S.only = x.checked; draw(el); }
    });
    el.addEventListener('click', function (e) {
      var b = e.target.closest('button,[data-cq-pick]'); if (!b || !el.contains(b)) return;
      if (b.matches('[data-cq-pick]')) { e.stopPropagation(); $('[data-cq-file]', el).click(); }
      else if (b.matches('[data-cq-sample]')) { e.stopPropagation(); start(el, C.sample(NS.today()), t('cq.samplename'), true); var st = $('[data-cq-o="start"]', el); if (st && !st.value) { st.value = '000101'; var o = set(); o.start = '000101'; lsSet(KS, o); run(el); } }
      else if (b.matches('[data-cq-blank]')) { e.stopPropagation(); xl([C.COLS.map(function (c) { return c.h; }), ['Garg Steel Traders', 125000, NS.fmtDate(NS.today()), '000101', 'Yes', 'Order', 'GST/1021']], 'Cheque payment list'); }
      else if (b.matches('[data-cq-cols]')) cols(el, S.rows, S.L);
      else if (b.matches('[data-cq-print]')) printAll(el);
      else if (b.matches('[data-cq-test]')) testPrint();
      else if (b.matches('[data-cq-x]')) xl([['Row', 'Result', 'Problems'].concat(C.REGHEAD.slice(0, 8))].concat(S.res.list.map(function (c) { return [c.r, t('cq.st.' + c.st), c.why.concat(c.warn).join('; ')].concat(C.regRows([c])[1].slice(0, 8)); })), 'Cheques checked');
      else if (b.matches('[data-cq-addreg]')) {
        var now = NS.today(), R = reg(), have = used(), n = 0;
        (S.lastPrinted || []).forEach(function (c) { if (have[c.chq]) return; R.push({ chq: c.chq, date: c.date, payee: c.payee, amt: c.amt, words: c.words, acp: c.acp, bearer: c.bearer, ref: c.ref, printed: now }); n++; });
        lsSet(KR, R); NS.toast(t('cq.added', { n: n })); S.lastPrinted = null; b.closest('.cq-after').remove(); reReg(el); run(el);
        var o = set(); if (o.start) { var last = R.filter(function (c) { return /^\d+$/.test(c.chq); }).map(function (c) { return c.chq; }).sort().pop(); if (last) { o.start = C.nextNo(last, 1); lsSet(KS, o); var st2 = $('[data-cq-o="start"]', el); if (st2) st2.value = o.start; } }
      }
      else if (b.matches('[data-cq-regx]')) xl(C.regRows(reg()), 'Cheques issued');
      else if (b.matches('[data-cq-regp]')) regPdf();
      else if (b.matches('[data-cq-regclr]')) { (NS.ask ? NS.ask(t('cq.reg.ask'), { ok: t('cq.reg.clr'), danger: true }) : Promise.resolve(window.confirm(t('cq.reg.ask')))).then(function (ok) { if (!ok) return; lsSet(KR, []); reReg(el); run(el); }); }
      else if (b.matches('[data-cq-laynew]')) { var l = layouts(), L = C.layout(); L.name = t('cq.lay.mine') + ' ' + (l.list.length + 1); l.list.push(L); l.cur = l.list.length - 1; lsSet(KL, l); relay(el, true); }
      else if (b.matches('[data-cq-laydel]')) { var l2 = layouts(); l2.list.splice(l2.cur, 1); l2.cur = 0; lsSet(KL, l2); relay(el, true); run(el); }
      else if (b.matches('[data-cq-layreset]')) { var L2 = C.layout(); L2.name = cur().name; saveLayout(L2); relay(el, true); run(el); }
    });
    window.addEventListener('resize', function () { preview(el); });
  }
  function relay(el, open) { var d = $('[data-cq-lay]', el), wasOpen = open || (d && d.open); d.outerHTML = layoutBox(); if (wasOpen) $('[data-cq-lay]', el).open = true; preview(el); }
  function reReg(el) { var d = $('[data-cq-reg]', el), o = d && d.open; d.outerHTML = regBox(); if (o) $('[data-cq-reg]', el).open = true; }

  function mount() {
    var el = $('[data-chq-bulk]'); if (!el || !C || el.__cq) return; el.__cq = 1;
    el.innerHTML = card(); wire(el); wireDrop(el); preview(el);
    var d = $('[data-cq-lay]', el); if (d) d.addEventListener('toggle', function () { preview(el); });
  }
  window.addEventListener('ns-lang', function () { var el = $('[data-chq-bulk]'); if (el && el.__cq) { el.__cq = 0; mount(); if (S.res) draw(el); } });
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
})();
