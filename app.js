/* Roberta's Studio — כל טפסי העבודה של רוברטה וינצ'י בעיצוב מותג B (שחור / לבן / אפור)
 * הקובץ נקרא בדפדפן בלבד, שום דבר לא עולה לשרת.
 * מודולים: עמדות הכנה (רשימות + מנות, כל העמדות, ימים), הזמנות ספקים, טופס סגירה (קבוע), ספר מתכונים (מהגיליון החי), סטודיו חופשי (studio.js: עורך גרירה לכל קובץ).
 * python/build_pdf.py מריץ את אותו קובץ ב-Chrome, כך שיש מקור אחד לכל החוקים.
 */
(function () {
  'use strict';

  // ================= טופס סגירה (קבוע). לשינוי פריטים: לערוך כאן =================
  const CLOSING = {
    sub: 'סגירת מטבח יומית',
    countsTitle: 'ספירת חלבונים',
    split: { name: 'סלמון', parts: ['פרוס', 'שלם', 'אחרי בריין'] },
    counts: ['דג שלם', 'אוסובוקו', 'מנות סרדינים לפסטה', "קרפצ'יו", 'קרודו', 'אינטיאס שלם', 'לזניה', 'בצק פיצה'],
    notes: 'הערות למחר',
    checkTitle: 'וידוא סגירת מטבח',
    checks: ['לוודא שלא הושאר מזון בחוץ', 'לוודא חדר הכנות מסודר ונקי', 'לוודא שחדר קירור מסודר', 'לוודא שהגז סגור',
      'לוודא טמפ מקררים ותקינותם', 'לוודא תנורים כבויים', 'לוודא שמקפיאים עובדים'],
    sign: 'חתימת השף:',
    free: [{ title: 'ספיישלים', lines: 5, box: true }, { title: 'השלמות סופר לשבת', lines: 4, box: false }]
  };

  const ALL_SHEET = 'עמדת הכנות כל העמדות';
  const DAYRE = /^יום (.)'$/;
  const SKIP_DEFAULT = /לא\s*ר[לך]/;           // גיליונות "לא רלוונטי" לא מסומנים כברירת מחדל
  const PHONE = /0\d[\d\- ]{6,}\d/;
  const TONE = {
    FFBDB5A8: '#555555', FFD5CFC4: '#bbbbbb', FFEAE5DB: '#f0f0f0',
    FF00B0F0: '#555555', FFFFC000: '#bbbbbb', FFFFFF00: '#f0f0f0'
  };

  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const norm = v => (v === null || v === undefined) ? '' : String(v).replace(/\s+/g, ' ').trim();

  // ---------- קריאת תאים (מתנהג כמו openpyxl) ----------
  function rawValue(cell) {
    if (cell.isMerged && cell.master && cell.master.address !== cell.address) return null;
    let v = cell.value;
    if (v === null || v === undefined) return null;
    if (typeof v === 'object') {
      if (Array.isArray(v.richText)) v = v.richText.map(t => t.text).join('');
      else if ('result' in v) v = v.result;
      else if ('text' in v) v = v.text;
      else if (v instanceof Date) v = v.toLocaleDateString('he-IL');
      else v = '';
    }
    if (v === '' || v === null || v === undefined) return null;
    return v;
  }
  function makeSheet(ws) {
    const rows = ws.rowCount, cols = Math.max(ws.columnCount, 11);
    const get = (r, c) => ws.getCell(r, c);
    const sh = {
      name: norm(ws.name), maxRow: rows, maxCol: cols,
      v: (r, c) => rawValue(get(r, c)),
      bold: (r, c) => !!(get(r, c).font && get(r, c).font.bold),
      fill: (r, c) => {
        const f = get(r, c).fill;
        return (f && f.type === 'pattern' && f.pattern && f.pattern !== 'none' && f.fgColor && f.fgColor.argb) ? f.fgColor.argb.toUpperCase() : null;
      }
    };
    // פס לוגו שהכלי עצמו הוסיף בעבר: שורות 1,3,4 ריקות ובשורה 2 תא אחד (כותרת המשנה)
    const rowCells = r => { const o = []; for (let c = 1; c <= cols; c++) { const v = sh.v(r, c); if (v !== null) o.push(norm(v)); } return o; };
    const band = rows >= 5 && !rowCells(1).length && rowCells(2).length === 1 && !rowCells(3).length && !rowCells(4).length;
    sh.o = band ? 4 : 0;
    sh.bandText = band ? rowCells(2)[0] : '';
    return sh;
  }

  // ---------- חלקים משותפים ----------
  const head = sub => '<img class="logo" src="assets/logo-black.png" alt="Roberta Vinci">' + (sub ? `<div class="sub">${esc(sub)}</div>` : '') + '<div class="flag"><i></i><i></i><i></i></div>';

  function cellsFrom(sh) {
    const out = [];
    for (let r = sh.o + 1; r <= sh.maxRow; r++) for (let c = 1; c <= sh.maxCol; c++) { const v = sh.v(r, c); if (v !== null) out.push([r, c, v]); }
    return out;
  }

  function groups(sh, col, r0, r1) {
    const gs = []; let cur = null;
    const end = Math.min(r1 === undefined ? Infinity : r1, sh.maxRow + 1);
    for (let r = r0; r < end; r++) {
      const v = sh.v(r, col);
      if (v === null) continue;
      const t = norm(v);
      if (sh.bold(r, col)) { cur = { h: t, items: [], f: sh.fill(r, col) }; gs.push(cur); }
      else { if (!cur) { cur = { h: '', items: [], f: null }; gs.push(cur); } cur.items.push(t); }
    }
    return gs;
  }

  function cardHtml(g, opt) {
    const qty = !!opt.qty, all = !!opt.all, two = !!opt.two;
    const bg = all ? ` style="background:${TONE[g.f] || (g.f ? '#e6e6e6' : '#ffffff')}"` : '';
    if (!g.items.length) return `<div class="pill"${bg}>${esc(g.h)}</div>`;
    const h = g.h ? `<div class="hd"${bg}>${esc(g.h)}</div>` : '';
    let rows;
    if (two && !qty && g.items.length >= 5) {
      const k = Math.ceil(g.items.length / 2);
      rows = `<div class="it2" style="--k:${k}">` + g.items.map((i, idx) => `<div class="row${idx >= k ? ' lft' : ''}"><div class="nm">${esc(i)}</div></div>`).join('') + '</div>';
    } else {
      rows = g.items.map(i => `<div class="row"><div class="nm">${esc(i)}</div>${qty ? '<div class="q"></div>' : ''}</div>`).join('');
    }
    return `<div class="card">${h}${rows}</div>`;
  }

  // חלוקה ל-n עמודות רציפות שממזערת את העמודה הגבוהה (שומר על הסדר המקורי; בתיקו - החיתוך המוקדם)
  function balance(units, n) {
    n = Math.min(n, units.length);
    if (n <= 1) return [units];
    const pre = [0]; units.forEach(u => pre.push(pre[pre.length - 1] + u[1]));
    const L = units.length; let best = null;
    (function rec(start, cuts) {
      if (cuts.length === n - 1) {
        const all = [0].concat(cuts, [L]); let m = 0;
        for (let k = 0; k + 1 < all.length; k++) m = Math.max(m, pre[all[k + 1]] - pre[all[k]]);
        if (!best || m < best[0]) best = [m, cuts.slice()];
        return;
      }
      for (let c = start; c <= L - (n - 1 - cuts.length); c++) { cuts.push(c); rec(c + 1, cuts); cuts.pop(); }
    })(1, []);
    const all = [0].concat(best[1], [L]); const parts = [];
    for (let k = 0; k + 1 < all.length; k++) parts.push(units.slice(all[k], all[k + 1]));
    return parts;
  }

  // ================= עמדות הכנה =================
  function dayPage(sh, sub) {
    const o = sh.o, cells = cellsFrom(sh);
    const days = [];
    for (const [, c, v] of cells) { const m = DAYRE.exec(norm(v)); if (m && c >= 2 && days.length < 7) days.push([c, m[1]]); }
    const dl = {}; days.forEach(([c, l]) => { dl[c] = l; });
    let station = '', label = ''; const body = []; let cur = null;
    for (let r = o + 1; r <= sh.maxRow; r++) {
      const a = sh.v(r, 1); const rv = [];
      for (let c = 2; c <= 8; c++) rv.push(sh.v(r, c));
      if (rv.some(v => v !== null && norm(v).includes('השלמה'))) { station = norm(a); label = 'השלמה ל-'; continue; }
      if (a === null && rv.every(v => v === null)) continue;
      const isDayRow = rv.some(v => v !== null && DAYRE.test(norm(v)));
      if (sh.bold(r, 1) || isDayRow) { cur = { h: norm(a), items: [] }; body.push(cur); continue; }
      if (!cur) { cur = { h: '', items: [] }; body.push(cur); }
      const cs = rv.map(v => v === null ? '' : (typeof v === 'number' && Number.isInteger(v) ? String(v) : norm(v)));
      cur.items.push([norm(a), cs]);
    }
    let daylab = ''; for (let c = 2; c <= 8; c++) daylab += `<b>${esc(dl[c] || '')}</b>`;
    const out = [head(sub)];
    if (station || label) out.push(`<div class="st"><b>${esc(station)}</b><span>${esc(label)}</span></div>`);
    for (const g of body) {
      if (!g.items.length) { out.push(`<div class="pill" style="margin-bottom:3mm">${esc(g.h)}</div>`); continue; }
      const h = `<div class="hd"><span>${esc(g.h)}</span><div class="days">${daylab}</div></div>`;
      const rows = g.items.map(([n, cs]) => `<div class="row" style="--rh:9.5mm"><div class="nm">${esc(n)}</div><div class="sqs">${cs.map(v => `<div class="sq${v.length > 3 ? ' s' : ''}">${esc(v)}</div>`).join('')}</div></div>`).join('');
      out.push(`<div class="card" style="margin-bottom:3.5mm">${h}${rows}</div>`);
    }
    return `<div class="page" style="--sq:7.4mm"><div class="fit">${out.join('')}</div></div>`;
  }

  function allStationsPage(sh, sub, boxes) {
    const o = sh.o, out = [head(sub)];
    out.push(`<div class="title" style="font-size:12pt;background:#555555;color:#fff">${esc(norm(sh.v(o + 1, 1)))}</div>`);
    const units = []; let pend = '', pw = 0, lastp = null;
    for (const col of [1, 5]) {
      for (let g of groups(sh, col, o + 2)) {
        if (!g.items.length && g.h.startsWith('איש הכנות')) continue;           // כותרות "איש הכנות" לא מוצגות
        if (!g.items.length) lastp = g;
        if (g.items.length && g.h.trim() === 'סידור סחורה' && lastp) {           // "ירקות ועלים" במקום "סידור סחורה"
          g = Object.assign({}, g, { h: lastp.h, f: lastp.f }); pend = ''; pw = 0;
        }
        const h = cardHtml(g, { qty: boxes, all: true });
        if (!g.items.length) { pend += h; pw += 1.4; continue; }
        units.push([pend + h, pw + 1.3 + g.items.length]); pend = ''; pw = 0;
      }
    }
    if (pend) units.push([pend, pw]);
    const parts = balance(units, 3);
    out.push('<div class="cols" style="--rh:8mm;--qw:13.5mm;--rg:1.2mm">' + parts.map(p => `<div class="col">${p.map(u => u[0]).join('')}</div>`).join('') + '</div>');
    return `<div class="page"><div class="fit">${out.join('')}</div></div>`;
  }

  // רשימות (עמדות הכנה וכל טופס כללי): כותרת מודגשת ופריטים מתחתיה, ופירוט מנות אחרי רווח של 3 שורות
  function listPage(sh, sub, boxes) {
    const o = sh.o, cells = cellsFrom(sh);
    const out = [head(sub)];
    const ttl = norm(sh.v(o + 1, 1));
    if (sh.bold(o + 1, 1) && ttl) out.push(`<div class="title">${esc(ttl)}</div>`);
    const ncol = [...new Set(cells.map(x => x[1]))].sort((a, b) => a - b);
    const occ = [...new Set(cells.filter(x => x[0] >= o + 2).map(x => x[0]))].sort((a, b) => a - b);
    let split = Infinity;
    for (let i = 0; i + 1 < occ.length; i++) if (occ[i + 1] - occ[i] >= 3) { split = occ[i + 1]; break; }
    let lg = ncol.map(c => groups(sh, c, o + 2, split));
    if (sh.name.includes('פס קר') && lg.length >= 3) {                       // בישול ואחר עוברים לעמודה השמאלית
      const mv = []; lg.forEach(l => l.forEach(g => { if (norm(g.h).startsWith('בישול') || norm(g.h) === 'אחר') mv.push(g); }));
      lg = lg.map(l => l.filter(g => !mv.includes(g)));
      lg[lg.length - 1] = lg[lg.length - 1].concat(mv);
    }
    const colsStyle = boxes ? '--rh:8mm;--qw:16mm;--rg:1.5mm' : '--rh:6.4mm';
    out.push(`<div class="cols" style="${colsStyle}">` + lg.map(l => `<div class="col">${l.map(g => cardHtml(g, { two: !boxes, qty: boxes })).join('')}</div>`).join('') + '</div>');
    if (split !== Infinity) {
      const per = ncol.map(c => groups(sh, c, split));
      const n = Math.max(0, ...per.map(p => p.length));
      let ch = '';
      for (let i = 0; i < n; i++) for (const p of per) {
        if (i < p.length) ch += `<div class="dc"><div class="dh">${esc(p[i].h)}</div><div class="db">${esc(p[i].items.join(' '))}</div></div>`;
        else ch += '<div class="dc" style="border:0"></div>';
      }
      out.push(`<div class="dgrid" style="grid-template-columns:repeat(${ncol.length},1fr)">${ch}</div>`);
    }
    return `<div class="page lp${boxes ? ' bx' : ''}"><div class="fit">${out.join('')}</div></div>`;
  }

  // ================= הזמנות ספקים =================
  const dayCount = t => (t.match(/(^|[^א-ת])[אבגדהו]'/g) || []).length;
  function splitTitle(t) {
    const m = PHONE.exec(t);
    const phone = m ? m[0].trim() : '';
    let name = m ? t.replace(m[0], ' ') : t;
    name = name.replace(/\s*[-–]\s*$/, '').replace(/^[\s-]+|[\s-]+$/g, '').replace(/\s+/g, ' ');
    return [name, phone];
  }
  function parseOrders(sh) {
    const o = sh.o;
    const itemCols = [];
    for (let c = 1; c <= sh.maxCol; c++) for (let r = o + 1; r <= sh.maxRow; r++) if (norm(sh.v(r, c)) === 'מוצר') { itemCols.push(c); break; }
    let sheetTitle = '';
    const blocks = [];
    itemCols.forEach((c, k) => {
      const nextC = k + 1 < itemCols.length ? itemCols[k + 1] : Math.min(c + 5, sh.maxCol + 1);
      const qcols = []; for (let q = c + 1; q < nextC; q++) qcols.push(q);
      const nextNonEmpty = r => { for (let x = r + 1; x <= sh.maxRow; x++) { const t = norm(sh.v(x, c)); if (t) return t; } return ''; };
      let cur = null;
      for (let r = o + 1; r <= sh.maxRow; r++) {
        const t = norm(sh.v(r, c)); if (!t) continue;
        if (t === 'מוצר') {
          const labels = qcols.map(q => norm(sh.v(r, q)));
          if (!cur) { cur = { title: sheetTitle || sh.name, labels, items: [] }; blocks.push(cur); }
          else if (!cur.labels) cur.labels = labels;
          continue;
        }
        if (sh.bold(r, c)) {
          const extra = qcols.map(q => norm(sh.v(r, q))).filter(x => PHONE.test(x)).join(' ');
          const isBlock = !cur || PHONE.test(t) || extra || nextNonEmpty(r) === 'מוצר' || dayCount(t) >= 2;
          if (isBlock) {
            cur = { title: (t + ' ' + extra).trim(), labels: null, items: [] }; blocks.push(cur);
            if (!sheetTitle) sheetTitle = splitTitle(cur.title)[0];
          } else cur.items.push({ n: t, sub: true });
          continue;
        }
        if (!cur) { cur = { title: sheetTitle || sh.name, labels: null, items: [] }; blocks.push(cur); }
        cur.items.push({ n: t, sub: false });
      }
    });
    return blocks.filter(b => b.items.length);
  }
  function ordersPage(sh) {
    const blocks = parseOrders(sh);
    const short = sh.name.replace(/^הזמנות\s*ספקים\s*/, '').trim() || sh.name;
    const sub = 'הזמנות ספקים · ' + short;
    const units = blocks.map(b => {
      const labels = (b.labels || []).filter(Boolean); if (!labels.length) labels.push('כמות');
      const [name, phone] = splitTitle(b.title);
      const bw = labels.length === 1 ? 24 : labels.length === 2 ? 28 : 33;
      const rows = b.items.map(it => it.sub
        ? `<div class="osub">${esc(it.n)}</div>`
        : `<div class="or"><div class="on">${esc(it.n)}</div><div class="oq">${labels.map(() => '<i></i>').join('')}</div></div>`).join('');
      const html = `<section class="oc" style="--bw:${bw}mm"><div class="ot"><span>${esc(name)}</span>${phone ? `<small>${esc(phone)}</small>` : ''}</div>`
        + `<div class="olab"><div class="oq">${labels.map(l => `<span>${esc(l)}</span>`).join('')}</div></div>${rows}</section>`;
      return [html, 3.2 + b.items.length * 1 + b.items.filter(i => i.sub).length * 0.4];
    });
    const ncols = Math.max(2, Math.min(3, countItemCols(sh)));
    const parts = balance(units, ncols);
    const body = `<div class="ocols">${parts.map(p => `<div class="ocol">${p.map(u => u[0]).join('')}</div>`).join('')}</div>`;
    return `<div class="page op"><div class="fit">${head(sub)}${body}</div></div>`;
  }
  function countItemCols(sh) {
    let n = 0;
    for (let c = 1; c <= sh.maxCol; c++) for (let r = sh.o + 1; r <= sh.maxRow; r++) if (norm(sh.v(r, c)) === 'מוצר') { n++; break; }
    return n;
  }

  // ================= טופס סגירה =================
  function closingPage() {
    const C = CLOSING;
    const box = '<i class="cb"></i>';
    const split = `<div class="crow salmon"><div class="cn">${esc(C.split.name)}</div><div class="split">${C.split.parts.map(p => `<div><span>${esc(p)}</span><i></i></div>`).join('')}</div></div>`;
    const counts = C.counts.map(n => `<div class="crow"><div class="cn">${esc(n)}</div>${box}</div>`).join('');
    const notes = `<div class="crow notes"><div class="cn">${esc(C.notes)}</div>${box}</div>`;
    const checks = C.checks.map((t, i) => `<div class="crow"><div class="cn"><b>${i + 1}</b>${esc(t)}</div><div class="tick"><i></i></div></div>`).join('');
    const free = C.free.map(f => `<section class="ccard free"><h2>${esc(f.title)}</h2><div class="crows">${Array.from({ length: f.lines }, () => `<div class="crow"><div class="ln"></div>${f.box ? '<i class="cb sm"></i>' : ''}</div>`).join('')}</div></section>`).join('');
    return `<div class="page cl nofit"><div class="fit">${head(C.sub)}<div class="ccols">`
      + `<div class="ccol r"><section class="ccard prot"><h2>${esc(C.countsTitle)}</h2><div class="crows">${split}${counts}${notes}</div></section>`
      + `<section class="ccard check"><h2>${esc(C.checkTitle)}</h2><div class="colhead"><span>✓ בוצע</span></div><div class="crows">${checks}</div>`
      + `<div class="sig"><span>${esc(C.sign)}</span><div class="sl"></div></div></section></div>`
      + `<div class="ccol l">${free}</div></div></div></div>`;
  }

  // ================= ספר מתכונים (מהגיליון החי) =================
  // המתכונים לא נשמרים בריפו: נקראים בדפדפן מה-Web App של הגיליון (אותו אחד שספר המתכונים האונליין משתמש בו),
  // או מקובץ CSV של הטאב recipes. הם לא עולים לשום שרת.
  const RECIPES_URL = 'https://script.google.com/macros/s/AKfycbyT2q5HDJJ77nzPrpd-FayB1Mq5piCG6kLpP9Kx1zq-h4dbEYZPtgNK5JYG4WXv9xSj/exec';
  const CAT_ORDER = ['פס קר', 'פס חם', 'טאבון', "צ'קר", 'קונדיטוריה'];
  const RCOLS = { cat: 'קטגוריה', title: 'שם', ingredients: 'מצרכים', steps: 'הוראות הכנה', note: 'הערות', allergens: 'אלרגנים', variants: 'גרסאות' };

  function parseCSV(text) {
    const rows = []; let row = [], cell = '', q = false;
    text = text.replace(/^﻿/, '');
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
      else if (c === '"') q = true;
      else if (c === ',') { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); cell = '';
        if (row.some(x => x.trim() !== '')) rows.push(row);
        row = [];
      } else cell += c;
    }
    row.push(cell);
    if (row.some(x => x.trim() !== '')) rows.push(row);
    return rows;
  }
  const textLines = s => (s || '').split('\n').map(x => x.trim()).filter(Boolean);
  // עמודת "גרסאות": בלוקים מופרדים בשורה של ---, בכל בלוק שורה ראשונה = שם הגרסה והשאר = המצרכים
  function parseVariants(text) {
    const out = [];
    for (const block of (text || '').split(/^[ \t]*-{3,}[ \t]*\r?$/m)) {
      const ls = textLines(block);
      if (ls.length >= 2) out.push({ label: ls[0], ingredients: ls.slice(1) });
    }
    return out.length >= 2 ? out : null;
  }
  function parseRecipes(text) {
    const rows = parseCSV(text);
    if (!rows.length) return null;
    const header = rows[0].map(h => h.trim());
    const idx = {}; for (const [k, n] of Object.entries(RCOLS)) idx[k] = header.indexOf(n);
    if (['cat', 'title', 'ingredients', 'steps'].some(k => idx[k] < 0)) return null;
    const get = (r, k) => idx[k] < 0 ? '' : (r[idx[k]] || '').trim();
    const list = rows.slice(1).map((r, i) => {
      const al = get(r, 'allergens');
      return {
        cat: get(r, 'cat'), title: get(r, 'title'), ingredients: textLines(get(r, 'ingredients')), steps: textLines(get(r, 'steps')),
        note: get(r, 'note'), variants: parseVariants(get(r, 'variants')), order: i,
        allergens: !al ? null : /^(ללא|אין|none|-)$/i.test(al) ? [] : al.split(/[,\n;،]+/).map(x => x.trim()).filter(Boolean)
      };
    }).filter(r => r.title);
    return list.length ? list : null;
  }
  // התשובה של ה-Web App היא JSON עם csv (ואולי extra: טאב recipes-extra). קובץ CSV רגיל נקרא ישירות.
  function recipesFromSource(text) {
    let o = null; try { o = JSON.parse(text); } catch (e) { /* CSV */ }
    if (o && typeof o === 'object') {
      if (o.status !== 'ok') return null;
      const main = parseRecipes(o.csv || '') || [];
      const extra = o.extra ? parseRecipes(o.extra) || [] : [];
      const have = new Set(main.map(r => r.cat + '|' + r.title));
      extra.forEach((r, i) => { if (!have.has(r.cat + '|' + r.title)) { r.order = main.length + i; main.push(r); } });
      return main.length ? main : null;
    }
    return parseRecipes(text);
  }

  // שורת מצרך: כמות | יחידה | מוצר. שורת "תפוקה:" / "מנות:" היא שורת סיכום, ושורה שמסתיימת ב-: היא כותרת משנה
  const R_UNITS = ['ק"ג', 'ק״ג', 'קג', 'גרם', 'מ"ל', 'מ״ל', 'ליטרים', 'ליטר', "ל'", 'כפות', 'כפית', 'כפיות', 'כף', 'כוסות', 'כוס', 'יחידות', 'יחידה', "יח'",
    'חבילות', 'חבילה', 'פחים', 'פח', 'קופסאות', 'קופסה', 'צרורות', 'צרור', 'שיניים', 'שן', 'פרוסות', 'פרוסה', 'חופן', 'קורט', 'ענפים', 'ענף',
    'שקיות', 'שקית', 'בקבוקים', 'בקבוק', 'מנות', 'מנה', 'פחיות', 'פחית', 'גביעים', 'גביע'].sort((a, b) => b.length - a.length);
  const R_UNIT_RE = new RegExp('^(' + R_UNITS.map(u => u.replace(/[.*+?^${}()|[\]\\"]/g, '\\$&')).join('|') + ')(?=\\s|$|[,;(])\\s*(.*)$');
  const R_NUM = String.raw`\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?`;
  const R_LEAD = new RegExp(String.raw`^((?:כ-?|~|עד)\s*)?((?:${R_NUM})(?:\s*-\s*(?:${R_NUM}))?\s*[½¼¾⅓⅔⅛]?|חצי|רבע|שליש|[½¼¾⅓⅔⅛])(?=\s|$|[א-ת])\s*(.*)$`);
  function parseIng(line) {
    const t = norm(line);
    const m0 = /^(תפוקה|מנות)\s*:\s*(.*)$/.exec(t);
    if (m0) return { k: 'meta', key: m0[1], val: m0[2], text: t };
    if (/:$/.test(t) && !/\d/.test(t)) return { k: 'sub', text: t.replace(/:$/, '') };
    const m = R_LEAD.exec(t);
    if (!m) return { k: 'ing', qty: '', unit: '', prod: t };
    const um = R_UNIT_RE.exec(m[3]);
    return { k: 'ing', qty: (m[1] ? (/^כ/.test(m[1]) ? 'כ-' : /^~/.test(m[1]) ? '~' : 'עד ') : '') + m[2].replace(/\s+/g, ' ').trim(), unit: um ? um[1] : '', prod: um ? um[2] : m[3] };
  }
  const prodKey = s => s.replace(/[\s"'״׳]/g, '');

  // כמה גדלי מנה: עמודה לכל גדלי המנה, והשורות מיושרות לפי שם המוצר (מוצר שחסר בגודל מסוים מקבל תא ריק)
  function alignVariants(vs) {
    const rows = []; const find = new Map();
    vs.forEach((v, vi) => {
      const seen = {}; let prev = -1;
      v.items.forEach(it => {
        const base = it.k === 'ing' ? 'i' + prodKey(it.prod) : it.k === 'meta' ? 'm' + it.key : 's' + it.text;
        seen[base] = (seen[base] || 0) + 1; const key = base + '#' + seen[base];
        let row = find.get(key);
        if (!row) {
          row = { key, it, cells: vs.map(() => '') };
          rows.splice(prev + 1, 0, row); find.set(key, row);
        }
        row.cells[vi] = it.k === 'ing' ? [it.qty, it.unit].filter(Boolean).join(' ') : it.k === 'meta' ? it.val : '';
        prev = rows.indexOf(row);
      });
    });
    const metaRows = rows.filter(r => r.it.k === 'meta');
    return metaRows.concat(rows.filter(r => r.it.k !== 'meta'));
  }

  function ingredientsHtml(r) {
    if (r.variants) {
      const vs = r.variants.map(v => ({ label: v.label, items: v.ingredients.map(parseIng) }));
      const rows = alignVariants(vs), n = vs.length;
      let h = `<div class="it v" style="--n:${n}"><div class="c hh"></div>` + vs.map(v => `<div class="c hh"><span>${esc(v.label)}</span></div>`).join('');
      for (const row of rows) {
        if (row.it.k === 'sub') { h += `<div class="c sh">${esc(row.it.text)}</div>`; continue; }
        const mt = row.it.k === 'meta';
        h += `<div class="c p${mt ? ' mt' : ''}">${esc(mt ? row.it.key : row.it.prod)}</div>` + row.cells.map(c => `<div class="c iq${mt ? ' mt' : ''}">${esc(c)}</div>`).join('');
      }
      return { html: h + '</div>', n };
    }
    const items = r.ingredients.map(parseIng);
    const metas = items.filter(i => i.k === 'meta').map(i => `<div class="mt1"><b>${esc(i.key)}</b> ${esc(i.val)}</div>`).join('');
    let h = '<div class="it s">';
    for (const it of items) {
      if (it.k === 'meta') continue;
      if (it.k === 'sub') { h += `<div class="c sh">${esc(it.text)}</div>`; continue; }
      h += `<div class="c iq">${esc(it.qty)}</div><div class="c u">${esc(it.unit)}</div><div class="c p">${esc(it.prod)}</div>`;
    }
    return { html: metas + h + '</div>', n: 1 };
  }
  function recipeCard(r) {
    const ing = ingredientsHtml(r);
    const iw = r.variants ? Math.min(62, 36 + 8 * r.variants.length) : 40;
    const steps = r.steps.map((s, i) => `<li><b>${i + 1}</b><span>${esc(s)}</span></li>`).join('');
    const note = r.note ? `<div class="rn"><b>הערות</b>${esc(r.note).replace(/\n/g, '<br>')}</div>` : '';
    const al = r.allergens && r.allergens.length ? `<div class="ra">אלרגנים: ${esc(r.allergens.join(', '))}</div>` : '';
    return `<section class="rc"><div class="rh"><span>${esc(r.title)}</span><small>${esc(r.cat)}</small></div>`
      + `<div class="rb" style="--iw:${iw}%"><div class="ri">${ing.html}</div><div class="rs"><ol>${steps}</ol>${note}</div></div>${al}</section>`;
  }
  const catRank = c => { const i = CAT_ORDER.indexOf(c); return i < 0 ? CAT_ORDER.length : i; };

  // כל מתכון הוא כרטיס אחד שלא נחתך בין עמודים. כרטיסים נארזים לעמודים לפי הגובה, ובכל קטגוריה מתחילים עמוד חדש
  async function recipePages(list) {
    const meas = document.createElement('div');
    meas.className = 'rp'; meas.style.cssText = 'position:absolute;left:-99999px;top:0;width:200mm;visibility:hidden';
    meas.innerHTML = `<div class="mh">${head('ספר מתכונים')}</div>` + list.map(r => `<div class="mc">${recipeCard(r)}</div>`).join('');
    document.body.appendChild(meas);
    await document.fonts.ready;
    await Promise.all([...meas.querySelectorAll('img')].map(im => im.complete ? 0 : new Promise(x => { im.onload = im.onerror = x; })));
    const mm = 96 / 25.4;
    const hh = meas.querySelector('.mh').getBoundingClientRect().height;
    const hs = [...meas.querySelectorAll('.mc')].map(e => e.getBoundingClientRect().height);
    meas.remove();
    const cap = 287 * mm - hh - 2.5 * mm, gap = 3.5 * mm;
    const pages = []; let cur = null;
    list.forEach((r, i) => {
      const h = hs[i];
      if (!cur || cur.cat !== r.cat || cur.used + gap + h > cap) { cur = { cat: r.cat, used: 0, cards: [] }; pages.push(cur); }
      cur.used += (cur.cards.length ? gap : 0) + h; cur.cards.push(recipeCard(r));
    });
    return pages.map(p => `<div class="page rp"><div class="fit">${head('ספר מתכונים · ' + (p.cat || 'כללי'))}<div class="rcol">${p.cards.join('')}</div></div></div>`);
  }

  // ================= סיווג גיליון =================
  function classify(sh) {
    const cells = cellsFrom(sh);
    if (cells.some(x => norm(x[2]) === 'מוצר')) return 'orders';
    if (cells.some(x => DAYRE.test(norm(x[2])))) return 'day';
    if (sh.name === ALL_SHEET) return 'all';
    return 'list';
  }
  const TYPE_LABEL = { orders: 'הזמנות', day: 'ימים', all: 'כל העמדות', list: 'רשימה' };

  function buildPage(sh, opt) {
    const t = classify(sh);
    const sub = opt.sub;
    if (t === 'orders') return ordersPage(sh);
    if (t === 'day') return dayPage(sh, sub);
    if (t === 'all') return allStationsPage(sh, sub, opt.boxes);
    return listPage(sh, sub, opt.boxes);
  }

  // ---------- התאמה לעמוד: מתפרס עד הקצוות ----------
  function fitPages(root) {
    root.querySelectorAll('.page').forEach(p => {
      if (p.classList.contains('nofit')) return;
      const f = p.querySelector('.fit'); const cs = getComputedStyle(p);
      const aw = p.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
      const ah = p.clientHeight - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom);
      const boxes = [...f.querySelectorAll('.card,.it2,.dc,.oc,.or,.rc,.ri,.rs,.gt')];
      const isRp = p.classList.contains('rp') || p.classList.contains('nf');   // ספר מתכונים / עמוד סטודיו בלי "מילוי עמוד": לא מגדילים מעבר לגודל המקורי
      const fits = s => {
        f.style.width = (aw / s) + 'px'; f.style.transform = 'scale(' + s + ')';
        if (f.scrollHeight * s > ah) return false;
        return !boxes.some(e => e.scrollWidth > e.clientWidth + 1);   // לא לחתוך מילים בכרטיסים צרים
      };
      let lo = 0.6, hi = isRp ? 1 : 1.8;
      if (isRp && fits(1)) lo = 1;
      else for (let k = 0; k < 18; k++) { const s = (lo + hi) / 2; if (fits(s)) lo = s; else hi = s; }
      if (lo === 0.6 && !fits(0.6)) { lo = 0.3; hi = 0.6; for (let k = 0; k < 18; k++) { const s = (lo + hi) / 2; if (fits(s)) lo = s; else hi = s; } }
      fits(lo);
      p.dataset.scale = lo.toFixed(3);
    });
  }

  // ================= ממשק =================
  let WB = null, SHEETS = [], MODE = 'none', RECIPES = [];
  const $ = id => document.getElementById(id);
  const Q = new URLSearchParams(location.search);
  function setMsg(t) { $('msg').textContent = t; }

  async function finish(html) {
    const pages = $('pages');
    pages.innerHTML = html.join('');
    $('empty').style.display = html.length ? 'none' : 'block';
    await document.fonts.ready;
    await Promise.all([...pages.querySelectorAll('img')].map(im => im.complete ? 0 : new Promise(r => { im.onload = im.onerror = r; })));
    fitPages(pages);
    $('print').disabled = !html.length;
    const small = [...pages.querySelectorAll('.page')].filter(p => p.dataset.scale && +p.dataset.scale < 0.7).length;
    setMsg(html.length ? `${html.length} עמודים מוכנים להדפסה` + (small ? ` · שים לב: ${small} עמודים צפופים, הכתב בהם קטן` : '') : 'לא נבחרו גיליונות');
    document.title = 'ready';
  }

  async function render() {
    $('sbar').style.display = MODE === 'studio' ? 'flex' : 'none';
    $('toStudio').style.display = MODE === 'excel' ? '' : 'none';
    $('pages').classList.toggle('studio', MODE === 'studio');
    if (MODE === 'studio') return window.Studio.render();
    if (MODE === 'closing') return finish([closingPage()]);
    if (MODE === 'recipes') {
      const on = [...document.querySelectorAll('#sheets .chip')].filter(ch => ch.querySelector('.inc').checked).map(ch => ch.dataset.cat);
      const list = RECIPES.filter(r => on.includes(r.cat)).sort((a, b) => catRank(a.cat) - catRank(b.cat) || (a.cat < b.cat ? -1 : a.cat > b.cat ? 1 : 0) || a.order - b.order);
      const pages = list.length ? await recipePages(list) : [];
      await finish(pages);
      if (pages.length) setMsg(`${list.length} מתכונים ב-${pages.length} עמודים` + ([...document.querySelectorAll('#pages .page')].some(p => +p.dataset.scale < 0.85) ? ' · שים לב: יש מתכון ארוך שהוקטן כדי להיכנס לעמוד' : ''));
      return;
    }
    const html = [];
    const sub = $('subtitle').value.trim();
    document.querySelectorAll('#sheets .chip').forEach(ch => {
      if (!ch.querySelector('.inc').checked) return;
      const i = +ch.dataset.i; const bx = ch.querySelector('.box');
      try { html.push(buildPage(SHEETS[i], { sub, boxes: !!(bx && bx.checked) })); }
      catch (e) { console.error(e); html.push(`<div class="page"><div class="fit">${head('')}<div class="title">שגיאה בגיליון ${esc(SHEETS[i].name)}</div></div></div>`); }
    });
    return finish(html);
  }

  // ExcelJS נופל על תמונות/ציורים בחלק מהקבצים. הכלי צריך רק טקסט, הדגשה ומילוי, אז מסירים אותם לפני הקריאה.
  async function stripDrawings(buf) {
    const zip = await JSZip.loadAsync(buf);
    for (const n of Object.keys(zip.files)) {
      if (/^xl\/(drawings|media)\//.test(n) || /^xl\/worksheets\/_rels\//.test(n)) { zip.remove(n); continue; }
      if (/^xl\/worksheets\/[^/]+\.xml$/.test(n)) {
        let x = await zip.file(n).async('string');
        x = x.replace(/<(drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|tableParts|hyperlinks)\b[^>]*\/>|<(drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|tableParts|hyperlinks)\b[^>]*>[\s\S]*?<\/\2>/g, '');   // גם אלמנט עם ילדים (tableParts של Google Sheets)
        zip.file(n, x);
      }
    }
    if (zip.file('[Content_Types].xml')) {
      let ct = await zip.file('[Content_Types].xml').async('string');
      ct = ct.replace(/<Override[^>]*PartName="\/xl\/(drawings|media)\/[^"]*"[^>]*\/>/g, '');
      zip.file('[Content_Types].xml', ct);
    }
    return zip.generateAsync({ type: 'arraybuffer' });
  }

  const listParam = k => { const v = Q.get(k); return v === null ? null : v.split('|').map(norm).filter(Boolean); };

  async function loadBuffer(buf, fname) {
    WB = new ExcelJS.Workbook();
    let clean = buf;
    try { clean = await stripDrawings(buf); } catch (e) { console.warn('strip failed', e); }
    await WB.xlsx.load(clean);
    SHEETS = WB.worksheets.map(makeSheet);
    MODE = 'excel';
    const pSheets = listParam('sheets'), pBoxes = listParam('boxes');
    const box = $('sheets'); box.innerHTML = '';
    let band = '';
    SHEETS.forEach((sh, i) => {
      const t = classify(sh);
      if (!band && sh.bandText) band = sh.bandText;
      let on = !SKIP_DEFAULT.test(sh.name);
      if (pSheets) on = pSheets.includes('all') || pSheets.includes(sh.name);
      const canBox = t === 'list' || t === 'all';
      let bx = t === 'all';
      if (pBoxes) bx = pBoxes.includes(sh.name);
      box.insertAdjacentHTML('beforeend', `<span class="chip" data-i="${i}"><label><input class="inc" type="checkbox"${on ? ' checked' : ''}> ${esc(sh.name)}</label>`
        + `<em>${TYPE_LABEL[t]}</em>` + (canBox ? `<label class="bxl" title="משבצות כתיבה ליד כל פריט"><input class="box" type="checkbox"${bx ? ' checked' : ''}> משבצות</label>` : '') + '</span>');
    });
    $('subtitle').value = Q.get('sub') !== null ? Q.get('sub') : band;
    $('subwrap').style.display = '';
    box.querySelectorAll('input').forEach(i => i.addEventListener('change', render));
    setMsg(fname ? `נטען: ${fname}` : '');
    await render();
  }

  // מתכונים: מקבל את הטקסט (תשובת ה-Web App או CSV) ובונה צ'יפ לכל קטגוריה
  async function loadRecipes(text, label) {
    const list = recipesFromSource(text);
    if (!list) { setMsg('לא נמצאו מתכונים. הקובץ צריך את העמודות: קטגוריה, שם, מצרכים, הוראות הכנה'); document.title = 'error'; return; }
    RECIPES = list; MODE = 'recipes';
    const cats = [...new Set(list.map(r => r.cat))].sort((a, b) => catRank(a) - catRank(b) || (a < b ? -1 : 1));
    const pCats = listParam('cats');
    const box = $('sheets'); box.innerHTML = '';
    cats.forEach(c => {
      const on = pCats ? pCats.includes(c) : true;
      box.insertAdjacentHTML('beforeend', `<span class="chip" data-cat="${esc(c)}"><label><input class="inc" type="checkbox"${on ? ' checked' : ''}> ${esc(c || 'ללא קטגוריה')}</label><em>${list.filter(r => r.cat === c).length} מתכונים</em></span>`);
    });
    $('subwrap').style.display = 'none';
    box.querySelectorAll('input').forEach(i => i.addEventListener('change', render));
    setMsg(label || '');
    await render();
  }
  async function fetchRecipes() {
    setMsg('טוען את המתכונים מהגיליון...');
    let text = '';
    try {
      const ctl = new AbortController(); const t = setTimeout(() => ctl.abort(), 20000);
      const r = await fetch(RECIPES_URL + '?a=recipes', { cache: 'no-store', signal: ctl.signal });
      clearTimeout(t); text = await r.text();
    } catch (e) { console.warn(e); }
    if (!text) { setMsg('לא הצלחתי להתחבר לגיליון. אפשר להוריד את הטאב recipes כקובץ CSV ולבחור אותו ב"בחר קובץ".'); document.title = 'error'; return; }
    await loadRecipes(text, 'נטען מהגיליון');
  }

  async function showClosing() {
    MODE = 'closing';
    $('sheets').innerHTML = ''; $('subwrap').style.display = 'none';
    await render();
  }

  window.addEventListener('DOMContentLoaded', () => {
    $('file').addEventListener('change', async e => {
      const f = e.target.files[0]; if (!f) return;
      setMsg('קורא את הקובץ...');
      try {
        if (/\.json$/i.test(f.name)) await window.Studio.openJson(await f.text());
        else if (/\.docx$/i.test(f.name)) await window.Studio.openDocx(await f.arrayBuffer(), f.name);
        else if (/\.csv$/i.test(f.name)) { const t = await f.text(); if (/מצרכים/.test(t.slice(0, 600))) await loadRecipes(t, `נטען: ${f.name}`); else await window.Studio.openCsv(t, f.name); }
        else await loadBuffer(await f.arrayBuffer(), f.name);
      }
      catch (err) { console.error(err); setMsg('לא הצלחתי לקרוא את הקובץ. הסוגים הנתמכים: xlsx, docx, csv וקובץ עיצוב json.'); }
      e.target.value = '';
    });
    $('closing').addEventListener('click', showClosing);
    $('recipes').addEventListener('click', fetchRecipes);
    $('subtitle').addEventListener('input', () => { clearTimeout(window.__st); window.__st = setTimeout(render, 300); });
    $('print').addEventListener('click', () => window.print());
    // שורת פקודה / בדיקות: index.html?src=file.xlsx&sheets=all|שם&boxes=שם|שם&sub=טקסט  או  index.html?form=closing
    if (Q.get('form') === 'closing') { showClosing(); return; }
    if (Q.get('form') === 'studio') { window.Studio.openUrl(Q.get('src') || ''); return; }   // ?form=studio[&src=doc.json|file.docx|file.csv]
    const src = Q.get('src');
    if (Q.get('form') === 'recipes') {                                   // index.html?form=recipes (חי)  או  ?form=recipes&src=recipes.csv
      if (src) fetch(src).then(r => r.text()).then(t => loadRecipes(t, src)).catch(e => { console.error(e); setMsg('טעינה נכשלה'); document.title = 'error'; });
      else fetchRecipes();
      return;
    }
    if (src) fetch(src).then(r => r.arrayBuffer()).then(b => loadBuffer(b, src)).catch(e => { console.error(e); setMsg('טעינה נכשלה'); document.title = 'error'; });
  });
  // פנימיות שהסטודיו החופשי (studio.js) משתמש בהן
  const selectedSheets = () => [...document.querySelectorAll('#sheets .chip')].filter(ch => ch.querySelector('.inc').checked && ch.dataset.i !== undefined)
    .map(ch => { const bx = ch.querySelector('.box'); return { sh: SHEETS[+ch.dataset.i], boxes: !!(bx && bx.checked) }; });
  window.RobertaStudio = {
    loadBuffer, render, parseOrders: ws => parseOrders(makeSheet(ws)),
    _i: { esc, norm, head, fitPages, finish, groups, cellsFrom, classify, TONE, parseCSV, selectedSheets, setMode: m => { MODE = m; }, mode: () => MODE }
  };
})();
