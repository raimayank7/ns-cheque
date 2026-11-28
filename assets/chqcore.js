/* NSChq: the pure logic of "Print many cheques" on cheque.niveshsahayak.in (byof2-cheque, 28 Nov 2026). No screen; the page (chqbulk.js)
   and Node tests (scripts/test_chqbulk.js) use it.
   In:  a payment list (any Excel/CSV sheet, its heading row and columns found with NSTpl.matchCols) or Tally payment vouchers (NSTallyIn.collect).
   Out: cheques { r, payee, amt, date, chq, acp, bearer, ref, words, st, why[] } checked before printing:
        payee empty or longer than the payee line holds, amount not a number or 0, amount above the visitor's limit (warning),
        date missing, older than 3 months (stale: a bank will not pay it) or more than 3 months ahead, the same cheque number twice
        (in this list or among cheques already in the register), a bearer cheque above Rs 10,000 (counts as cash for income tax).
   Layout: positions in mm from the top-left corner of the cheque leaf; the default is a starting point for a CTS-2010 leaf, to be moved
   with a test print on plain paper (banks print the boxes in slightly different places).
   Designed & Developed by: Nivesh Sahayak (https://www.niveshsahayak.in/) */
(function (G) {
  'use strict';
  function t(s) { return String(s == null ? '' : s).trim(); }
  function key(s) { return t(s).toLowerCase().replace(/\s+/g, ' '); }
  function r2(n) { return Math.round((+n + Number.EPSILON) * 100) / 100; }
  var MAX = 5000;

  /* ---------- the columns of a payment list ---------- */
  var COLS = [
    { k: 'payee', h: 'Payee', need: 1, a: ['pay to', 'payee name', 'name', 'party', 'party name', 'supplier', 'supplier name', 'vendor', 'vendor name', 'beneficiary', 'beneficiary name', 'account name', 'ledger', 'ledger name', 'particulars', 'name of payee', 'in favour of', 'favouring'] },
    { k: 'amt', h: 'Amount', need: 1, a: ['amt', 'amt rs', 'amount in rs', 'amount rs', 'amount (rs)', 'amount (rs.)', 'rs', 'cheque amount', 'chq amount', 'net amount', 'net payable', 'payable', 'amount paid', 'payment', 'paid', 'debit', 'value', 'total'] },
    { k: 'date', h: 'Cheque date', a: ['date', 'chq date', 'chq dt', 'cheque dt', 'dt', 'payment date', 'voucher date', 'vch date', 'date of cheque', 'instrument date'] },
    { k: 'chq', h: 'Cheque no', a: ['cheque no', 'cheque number', 'chq no', 'chq no.', 'cheque no.', 'chq number', 'instrument no', 'instrument number', 'leaf no', 'cheque'] },
    { k: 'acp', h: 'A/C payee', a: ['ac payee', 'a/c payee only', 'account payee', 'crossing', 'crossed', 'acpayee'] },
    { k: 'bearer', h: 'Bearer or order', a: ['bearer', 'order', 'bearer/order', 'type', 'cheque type', 'mode'] },
    { k: 'ref', h: 'Bill or voucher no', a: ['bill no', 'invoice no', 'voucher no', 'vch no', 'ref', 'reference', 'ref no', 'narration', 'remarks', 'purpose', 'details'] }
  ];

  /* ---------- the leaf and where each thing is printed (mm) ---------- */
  var DEFAULT = {
    name: 'Standard CTS-2010 leaf', w: 203, h: 93, font: 11,
    date: { x: 157, y: 8, pitch: 5.1 },          /* eight boxes D D M M Y Y Y Y */
    payee: { x: 18, y: 21, w: 150 },
    words1: { x: 30, y: 30, w: 140 },
    words2: { x: 10, y: 38, w: 130 },
    figs: { x: 160, y: 36 },
    bearer: { x: 172, y: 21, w: 22 },            /* the printed words "OR BEARER" struck through on an order cheque */
    acp: { x: 5, y: 17 },                        /* the crossing in the top left corner (turned up from its lower left end) */
    page: 'leaf', ax: 0, ay: 0,                  /* page 'leaf' = page as big as the leaf; 'a4' = an A4 sheet with the leaf at ax, ay */
    dx: 0, dy: 0                                 /* fine-tune for the whole printout */
  };
  function layout(o) { var L = JSON.parse(JSON.stringify(DEFAULT)); if (o) Object.keys(o).forEach(function (k) { L[k] = (o[k] && typeof o[k] === 'object' && L[k] && typeof L[k] === 'object') ? Object.assign(L[k], o[k]) : o[k]; }); return L; }
  /* how many letters fit a line of w mm at f pt (Arial capitals and lower case mixed: about 0.5 em each) */
  function fits(w, f) { return Math.floor(w / (f * 0.3528 * 0.52)); }

  /* ---------- reading values ---------- */
  function yes(v, def) { var s = key(v); if (!s) return def; if (/^(y|yes|true|1|a\/?c|ac payee|a\/c payee|a\/c payee only|crossed|x|✓)$/.test(s)) return true; if (/^(n|no|false|0|not crossed|open)$/.test(s)) return false; return def; }
  function bearerOf(v) { var s = key(v); return /bearer|^b$|cash|self/.test(s) ? 'bearer' : 'order'; }
  function amtOf(s, T) { if (typeof s === 'number') return s; var x = t(s); if (!x) return NaN; if (!/\d/.test(x)) return NaN; return T && T.num ? T.num(x) : parseFloat(x.replace(/[^\d.\-]/g, '')); }

  /* the column layout of a sheet (heading row within the first 15 rows) */
  function findLayout(rows, T) { return T.matchCols(rows, COLS); }
  function fromRows(rows, L, T) {
    var objs = T.objects(rows, L), out = [];
    objs.forEach(function (o) {
      if (/^(total|grand total|sub total)\b/i.test(t(o.payee))) return;
      out.push({ r: o._r, payee: t(o.payee).replace(/\s+/g, ' '), amtTxt: t(o.amt), amt: amtOf(o.amt, T), dateTxt: t(o.date), date: t(o.date) ? T.date(o.date) : '',
        chq: t(o.chq).replace(/\.0+$/, ''), acp: yes(o.acp, null), bearer: o.bearer ? bearerOf(o.bearer) : '', ref: t(o.ref) });
    });
    return out;
  }

  /* Tally Payment vouchers that went out of a bank account by cheque (TallyPrime bank allocation: instrument number, transaction type) */
  var BANKG = ['bank accounts', 'bank od a/c', 'bank occ a/c'];
  function topGroup(M, g) { var seen = {}, k = key(g); while (k && !seen[k]) { seen[k] = 1; if (BANKG.indexOf(k) >= 0) return k; var p = M.groups[k]; if (!p) return k; k = key(p.parent); } return k; }
  function isBank(M, name) { var l = M.ledgers[key(name)]; if (l && BANKG.indexOf(topGroup(M, l.parent || l.group || '')) >= 0) return true; return /\bbank\b|\bod\b/i.test(name) && !(l && l.parent); }
  function isPayment(M, v) { var k = key(v.f.VOUCHERTYPENAME), seen = {}; while (k && !seen[k]) { seen[k] = 1; if (k === 'payment') return true; var p = M.vtypes[k]; if (!p) break; k = key(p); } return /payment/.test(key(v.f.VOUCHERTYPENAME)); }
  function ymd(s) { s = t(s); return /^\d{8}$/.test(s) ? s.slice(0, 4) + '-' + s.slice(4, 6) + '-' + s.slice(6) : ''; }
  function fromTally(M) {
    var out = [], skipped = { notPay: 0, noCheque: 0, cancelled: 0 };
    (M.vouchers || []).forEach(function (v, i) {
      if (!isPayment(M, v)) { skipped.notPay++; return; }
      if (/^yes$/i.test(v.f.ISCANCELLED || '') || /^yes$/i.test(v.f.ISOPTIONAL || '') || /^yes$/i.test(v.f.ISDELETED || '')) { skipped.cancelled++; return; }
      var bank = (v.lines || []).filter(function (l) { return l.amt < 0 && (l.chq || l.ttype || isBank(M, l.name)); })[0];
      if (!bank || (bank.ttype && !/cheque|dd|draft/i.test(bank.ttype) && !bank.chq)) { skipped.noCheque++; return; }
      var payee = t(v.f.PARTYLEDGERNAME); if (!payee || key(payee) === key(bank.name)) { var dr = (v.lines || []).filter(function (l) { return l.amt > 0; }).sort(function (a, b) { return b.amt - a.amt; })[0]; payee = dr ? dr.name : ''; }
      out.push({ r: i + 1, payee: payee, amtTxt: String(-bank.amt), amt: r2(-bank.amt), dateTxt: ymd(v.f.DATE), date: ymd(v.f.DATE), chq: t(bank.chq), acp: null, bearer: '',
        ref: t(v.f.VOUCHERNUMBER) ? 'Vch ' + t(v.f.VOUCHERNUMBER) : '', bank: bank.name, narr: t(v.f.NARRATION) });
    });
    return { list: out, skipped: skipped, company: M.company || '' };
  }

  /* ---------- dates ---------- */
  function addMonths(iso, n) { var y = +iso.slice(0, 4), m = +iso.slice(5, 7) - 1 + n, d = +iso.slice(8, 10); var x = new Date(Date.UTC(y, m, 1)); var last = new Date(Date.UTC(x.getUTCFullYear(), x.getUTCMonth() + 1, 0)).getUTCDate(); x.setUTCDate(Math.min(d, last)); return x.toISOString().slice(0, 10); }
  /* a cheque is valid for three months from the date on it (RBI, from 1 April 2012): the last day it can be presented */
  function lastDay(iso) { return addMonths(iso, 3); }

  /* ---------- cheque numbers ---------- */
  function nextNo(s, n) { var m = String(s).match(/^(.*?)(\d+)$/); if (!m) return ''; var v = String(+m[2] + n); while (v.length < m[2].length) v = '0' + v; return m[1] + v; }

  /* ---------- checking the whole list ----------
     o: { today, start (first cheque no. for rows without one), limit (warn above), acpDefault (true), bearerDefault ('order'), layout, used: { 'cheque no': true } from the register, words(amount) } */
  function check(list, o) {
    o = o || {}; var L = o.layout || DEFAULT, today = o.today, words = o.words;
    var maxPayee = fits(L.payee.w, L.font), max1 = fits(L.words1.w, L.font), max2 = fits(L.words2.w, L.font);
    var seen = {}, k = 0, used = o.used || {}, out = [];
    list.slice(0, MAX).forEach(function (c0) {
      var c = Object.assign({}, c0), why = [], warn = [];
      if (c.acp == null) c.acp = o.acpDefault !== false;
      if (!c.bearer) c.bearer = o.bearerDefault || 'order';
      if (!c.chq && o.start) { do { c.chq = nextNo(o.start, k++); } while (c.chq && (seen[c.chq] || used[c.chq] || list.some(function (x) { return x.chq === c.chq; }))); c.autoNo = true; }
      if (!c.payee) why.push('No payee name');
      else if (c.payee.length > maxPayee) why.push('Payee name is ' + c.payee.length + ' letters; the payee line holds about ' + maxPayee + '. Shorten it or use a smaller font.');
      if (!isFinite(c.amt) || isNaN(c.amt)) why.push('Amount "' + (c.amtTxt || '') + '" is not a number');
      else if (c.amt <= 0) why.push('Amount must be more than 0');
      else {
        c.amt = r2(c.amt);
        if (o.limit && c.amt > o.limit) warn.push('Above your limit of Rs ' + o.limit.toLocaleString('en-IN'));
        if (c.bearer === 'bearer' && c.amt > 10000) warn.push('Bearer cheque above Rs 10,000: for income tax it counts as a cash payment');
        if (c.amt >= 50000) warn.push('Rs 50,000 or more: give the details to your bank under Positive Pay');
      }
      if (!c.date) { if (c.dateTxt) why.push('Date "' + c.dateTxt + '" could not be read'); else if (o.dateDefault) { c.date = o.dateDefault; c.dateAuto = true; } else why.push('No cheque date'); }
      if (c.date && today) {
        if (lastDay(c.date) < today) why.push('Dated ' + c.date + ': more than 3 months old, a bank will not pay it');
        if (c.date > addMonths(today, 3)) warn.push('Dated more than 3 months ahead');
        else if (c.date > today) warn.push('Post-dated');
      }
      if (!c.chq) why.push('No cheque number (type the first cheque number above)');
      else if (seen[c.chq]) why.push('Cheque no. ' + c.chq + ' is also on row ' + seen[c.chq]);
      else if (used[c.chq]) why.push('Cheque no. ' + c.chq + ' is already in your cheques-issued register');
      if (c.chq && !/^\d{6}$/.test(c.chq)) warn.push('Cheque numbers on a leaf have 6 digits');
      if (c.chq && !seen[c.chq]) seen[c.chq] = c.r;
      if (isFinite(c.amt) && c.amt > 0 && words) {
        c.words = words(c.amt); var sp = split(c.words, max1, max2); c.w1 = sp[0]; c.w2 = sp[1];
        if (sp[2]) why.push('Amount in words does not fit the two lines');
      }
      c.why = why; c.warn = warn; c.st = why.length ? 'bad' : warn.length ? 'warn' : 'ok';
      out.push(c);
    });
    var sum = { n: out.length, ok: 0, warn: 0, bad: 0, total: 0, more: Math.max(0, list.length - MAX) };
    out.forEach(function (c) { sum[c.st]++; if (c.st !== 'bad') sum.total = r2(sum.total + c.amt); });
    return { list: out, sum: sum, maxPayee: maxPayee };
  }
  /* words onto line 1 and line 2 at a word break; the last part ends with "Only" */
  function split(s, a, b) {
    var w = s.split(' '), l1 = '', l2 = '';
    while (w.length && (l1 ? l1.length + 1 : 0) + w[0].length <= a) l1 += (l1 ? ' ' : '') + w.shift();
    while (w.length && (l2 ? l2.length + 1 : 0) + w[0].length <= b) l2 += (l2 ? ' ' : '') + w.shift();
    return [l1, l2, w.length > 0];
  }

  /* ---------- printing ---------- */
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function money(n) { var s = r2(n).toFixed(2).split('.'), x = s[0], last = x.slice(-3), rest = x.slice(0, -3); if (rest) last = ',' + last; return rest.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + last + '.' + s[1]; }
  function at(p, L) { return 'left:' + r2(p.x + L.dx) + 'mm;top:' + r2(p.y + L.dy) + 'mm'; }
  /* one cheque; test = the outline of the leaf and of every box, for a test print on plain paper */
  function leaf(c, L, test) {
    var d = (c.date || '').replace(/-/g, ''), dd = d ? d.slice(6, 8) + d.slice(4, 6) + d.slice(0, 4) : '        ';
    var boxes = dd.split('').map(function (ch, i) { return '<span class="cq-db" style="left:' + r2(L.date.x + L.dx + i * L.date.pitch) + 'mm;top:' + r2(L.date.y + L.dy) + 'mm;width:' + L.date.pitch + 'mm">' + esc(ch.trim()) + '</span>'; }).join('');
    var h = '<div class="cq-leaf' + (test ? ' cq-test' : '') + '" style="width:' + L.w + 'mm;height:' + L.h + 'mm;font-size:' + L.font + 'pt">';
    if (c.acp) h += '<span class="cq-acp" style="' + at(L.acp, L) + '"><i></i><b>A/C PAYEE ONLY</b><i></i></span>';
    h += boxes;
    h += '<span class="cq-t" style="' + at(L.payee, L) + ';width:' + L.payee.w + 'mm">' + esc(c.payee) + '</span>';
    if (c.bearer === 'order') h += '<span class="cq-strike" style="' + at(L.bearer, L) + ';width:' + L.bearer.w + 'mm"></span>';
    h += '<span class="cq-t" style="' + at(L.words1, L) + ';width:' + L.words1.w + 'mm">' + esc(c.w1 || '') + '</span>';
    h += '<span class="cq-t" style="' + at(L.words2, L) + ';width:' + L.words2.w + 'mm">' + esc(c.w2 || '') + '</span>';
    h += '<span class="cq-t cq-f" style="' + at(L.figs, L) + '">' + (c.amt ? '**' + esc(money(c.amt)) + '/-' : '') + '</span>';
    if (test) h += '<span class="cq-lbl" style="left:' + r2(3 + L.dx) + 'mm;top:' + r2(L.h - 8 + L.dy) + 'mm">Test print ' + esc(L.name) + ' · ' + L.w + ' × ' + L.h + ' mm · hold it on a real leaf against the light</span>';
    return h + '</div>';
  }
  var CSS = '.cq-leaf{position:relative;box-sizing:border-box;overflow:hidden;color:#000;background:#fff;font-family:Arial,Helvetica,sans-serif;line-height:1}' +
    '.cq-leaf>span{position:absolute;white-space:nowrap}.cq-t{overflow:hidden;text-overflow:clip}.cq-f{font-weight:700;font-size:1.1em}' +
    '.cq-db{text-align:center;font-weight:700}.cq-strike{height:0;border-top:.35mm solid #000;margin-top:.55em}' +
    '.cq-acp{display:flex;flex-direction:column;align-items:center;transform:rotate(-30deg);transform-origin:0 100%;font-size:.75em}.cq-acp i{display:block;width:30mm;border-top:.3mm solid #000}.cq-acp b{padding:.6mm 0}' +
    '.cq-test{outline:.2mm dashed #999}.cq-test .cq-t,.cq-test .cq-db{outline:.15mm dotted #c00;min-height:1em}.cq-lbl{font-size:6pt;color:#666}';
  /* the print page: one cheque a page; page = leaf size, or A4 with the leaf placed at ax, ay */
  function page(list, L, test) {
    var a4 = L.page === 'a4', pw = a4 ? 210 : L.w, ph = a4 ? 297 : L.h;
    var body = list.map(function (c) { return '<div class="pg"><div style="position:absolute;left:' + (a4 ? L.ax : 0) + 'mm;top:' + (a4 ? L.ay : 0) + 'mm">' + leaf(c, L, test) + '</div></div>'; }).join('');
    return '<!doctype html><html><head><meta charset="utf-8"><title>Cheques</title><style>@page{size:' + pw + 'mm ' + ph + 'mm;margin:0}html,body{margin:0;padding:0}' + CSS +
      '.pg{width:' + pw + 'mm;height:' + ph + 'mm;position:relative;overflow:hidden;page-break-after:always;break-after:page}.pg:last-child{page-break-after:auto;break-after:auto}' +
      'body{-webkit-print-color-adjust:exact;print-color-adjust:exact}</style></head><body>' + body + '</body></html>';
  }

  /* ---------- the cheques-issued register ---------- */
  var REGHEAD = ['Cheque no', 'Cheque date', 'Payee', 'Amount', 'Amount in words', 'A/C payee', 'Bearer or order', 'Bill or voucher no', 'Printed on'];
  function dmy(d) { return /^\d{4}-\d\d-\d\d$/.test(d || '') ? d.slice(8, 10) + '-' + d.slice(5, 7) + '-' + d.slice(0, 4) : (d || ''); }
  function regRows(list) { return [REGHEAD].concat(list.map(function (c) { return [c.chq, dmy(c.date), c.payee, c.amt, c.words || '', c.acp ? 'Yes' : 'No', c.bearer === 'bearer' ? 'Bearer' : 'Order', c.ref || '', c.printed || '']; })); }
  /* the sample payment list: made up, with one row for each check */
  function sample(today) {
    var m1 = addMonths(today, -1), old = addMonths(today, -4), fut = addMonths(today, 1);
    return [['Payment list (SAMPLE, made-up names)'], [],
      ['Pay to', 'Amount (Rs)', 'Chq Date', 'Chq No', 'A/C Payee', 'Bearer/Order', 'Bill No'],
      ['Garg Steel Traders', '1,25,000', d(today), '', 'Yes', 'Order', 'GST/1021'],
      ['Sharma Transport Co', '18,450.50', d(today), '', 'Yes', 'Order', 'LR 554'],
      ['Punjab Packaging Industries', '42,000', d(fut), '', 'Yes', 'Order', 'PP/77'],
      ['Ram Lal', '15,000', d(today), '', 'No', 'Bearer', 'Labour'],
      ['Mehta and Sons Hardware', '9,999', d(m1), '', 'Yes', 'Order', 'MS-12'],
      ['Old Supplier Pvt Ltd', '5,000', d(old), '', 'Yes', 'Order', 'OS/9'],
      ['Shree Radhe Krishna Engineering Works and Fabricators Private Limited, Focal Point Unit Two', '2,30,000', d(today), '', 'Yes', 'Order', 'SRK/3'],
      ['Total', '4,45,449.50']];
    function d(iso) { return iso.slice(8, 10) + '-' + iso.slice(5, 7) + '-' + iso.slice(0, 4); }
  }

  var API = { COLS: COLS, DEFAULT: DEFAULT, MAX: MAX, layout: layout, fits: fits, findLayout: findLayout, fromRows: fromRows, fromTally: fromTally, check: check, split: split,
    lastDay: lastDay, addMonths: addMonths, nextNo: nextNo, leaf: leaf, page: page, CSS: CSS, money: money, regRows: regRows, REGHEAD: REGHEAD, sample: sample };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else G.NSChq = API;
})(typeof window !== 'undefined' ? window : this);
