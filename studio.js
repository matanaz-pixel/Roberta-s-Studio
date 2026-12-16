/* Roberta's Studio — סטודיו חופשי: מסמך אחד שאפשר לערוך, לגרור ולהדפיס בעיצוב המותג.
 * מקורות: אקסל (גיליונות שנבחרו), CSV, וורד (docx), קובץ עיצוב JSON (אותו קובץ אני מייצר בצ'אט מתמונה / PDF / כל דבר).
 * המסמך הוא JSON פשוט: { v:1, sub, pages:[ { title, fill, cols:[ [בלוקים], [בלוקים] ] } ] }
 * או { v:1, sub, cols:2, blocks:[...] } והכלי מסדר ומחלק לעמודים בעצמו.
 * סוגי בלוקים: card (כותרת + שורות), pill, table, text, lines.
 */
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  const I = () => window.RobertaStudio._i;
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const PX = 96 / 25.4, GAP = 3.5, LS = 'rs.studio.v1';
  let DOC = null, SEL = null, HIST = [], FOCUS = null, DRAG = null, lastType = 0, refitT = null, saveT = null;

  // ---------- מודל ----------
  const newPage = (n, fill) => ({ title: '', fill: !!fill, cols: Array.from({ length: Math.max(1, n || 2) }, () => []) });
  const blankDoc = () => ({ v: 1, sub: '', pages: [newPage(2, false)] });
  function newBlock(t) {
    if (t === 'card') return { t: 'card', h: 'כותרת', items: ['פריט', 'פריט', 'פריט'], qty: false, tick: false, two: false, tone: '' };
    if (t === 'pill') return { t: 'pill', x: 'כותרת' };
    if (t === 'table') return { t: 'table', h: 'טבלה', head: ['עמודה', 'עמודה'], rows: [['', ''], ['', '']], box: false, boxh: '' };
    if (t === 'text') return { t: 'text', h: 'כותרת', x: 'טקסט חופשי' };
    return { t: 'lines', h: 'הערות', n: 4, box: false };
  }
  const S = v => (v == null ? '' : String(v));
  function normBlock(b) {
    if (b == null || typeof b !== 'object') return { t: 'text', x: S(b) };
    const hasH = b.h !== undefined && b.h !== null && b.h !== false;
    const base = hasH ? { h: S(b.h) } : {};
    let t = b.t;
    if (!['card', 'pill', 'table', 'text', 'lines'].includes(t)) t = Array.isArray(b.head) || Array.isArray(b.rows) ? 'table' : Array.isArray(b.items) ? 'card' : (b.n ? 'lines' : 'text');
    if (t === 'pill') return { t, x: S(b.x != null ? b.x : b.h) };
    if (t === 'card') return { t, ...base, items: (Array.isArray(b.items) ? b.items : []).map(S), qty: !!b.qty, tick: !!b.tick, two: !!b.two, tone: b.tone === 'dark' || b.tone === 'mid' ? b.tone : '' };
    if (t === 'table') {
      const head = (Array.isArray(b.head) ? b.head : []).map(S);
      let rows = (Array.isArray(b.rows) ? b.rows : []).map(r => (Array.isArray(r) ? r : [r]).map(S));
      const n = Math.max(head.length, ...rows.map(r => r.length), 1);
      while (head.length < n) head.push('');
      rows = rows.map(r => { r = r.slice(); while (r.length < n) r.push(''); return r; });
      const secs = (Array.isArray(b.secs) ? b.secs : []).map(x => +x).filter(x => Number.isInteger(x) && x >= 0 && x < rows.length);
      const w = Array.isArray(b.w) && b.w.length === head.length ? b.w.map(x => Math.max(0.2, +x || 1)) : null;
      return { t, ...base, head, rows, box: !!b.box, boxh: S(b.boxh), ...(secs.length ? { secs } : {}), ...(w ? { w } : {}), ...(b.ctr ? { ctr: true } : {}), ...(b.vl ? { vl: true } : {}) };
    }
    if (t === 'lines') return { t, ...base, n: Math.max(1, Math.min(40, +b.n || 4)), box: !!b.box };
    return { t, ...base, x: S(b.x) };
  }
  function normalize(j) {
    if (!j || typeof j !== 'object') throw new Error('bad doc');
    const d = { v: 1, sub: S(j.sub), pages: [] };
    (Array.isArray(j.pages) ? j.pages : []).forEach(p => {
      const pg = { title: S(p.title), fill: !!p.fill };
      if (Array.isArray(p.cols)) pg.cols = p.cols.map(c => (Array.isArray(c) ? c : []).map(normBlock));
      else { pg.blocks = (Array.isArray(p.blocks) ? p.blocks : []).map(normBlock); pg.n = Math.max(1, Math.min(4, +p.n || +p.ncols || 2)); }
      if (pg.cols && !pg.cols.length) pg.cols = [[]];
      d.pages.push(pg);
    });
    if (Array.isArray(j.blocks)) d.pages.push({ title: S(j.title), fill: false, blocks: j.blocks.map(normBlock), n: Math.max(1, Math.min(4, +j.cols || 2)) });
    if (!d.pages.length) d.pages.push(newPage(2, false));
    return d;
  }

  // ---------- HTML ----------
  const ce = (ed, f, k, ph, extra) => ed ? ` contenteditable="plaintext-only" spellcheck="false" data-f="${f}"${k != null ? ` data-k="${k}"` : ''}${ph ? ` data-ph="${ph}"` : ''}${extra || ''}` : '';
  function inner(b, ed) {
    const hasH = b.h !== undefined && b.h !== null;
    const hd = cls => hasH ? `<div class="hd${cls || ''}"><span${ce(ed, 'h', null, 'כותרת')}>${esc(b.h)}</span></div>` : '';
    const add = ed ? '<div class="addi ui" data-sa="additem">+ שורה</div>' : '';
    if (b.t === 'pill') return `<div class="pill"><span${ce(ed, 'x', null, 'כותרת')}>${esc(b.x)}</span></div>`;
    if (b.t === 'card') {
      const tone = b.tone === 'dark' ? ' td' : b.tone === 'mid' ? ' tm' : '';
      const row = (t, i, lft) => `<div class="row${lft ? ' lft' : ''}"><div class="nm"${ce(ed, 'it', i, 'פריט')}>${esc(t)}</div>${b.tick ? '<div class="tk"><i></i></div>' : ''}${b.qty ? '<div class="q"></div>' : ''}</div>`;
      let rows;
      if (b.two && !b.qty && !b.tick && b.items.length >= 2) {
        const k = Math.ceil(b.items.length / 2);
        rows = `<div class="it2" style="--k:${k}">${b.items.map((t, i) => row(t, i, i >= k)).join('')}</div>`;
      } else rows = b.items.map((t, i) => row(t, i, false)).join('');
      return `<div class="card${b.qty ? ' qx' : ''}">${hd(tone)}${rows}${add}</div>`;
    }
    if (b.t === 'table') {
      const n = b.head.length, tot = n + (b.box ? 1 : 0);
      let g = b.head.map((t, k) => `<div class="gh${k ? ' gk' : ''}"><span${ce(ed, 'th', k, 'עמודה')}>${esc(t)}</span></div>`).join('');
      if (b.box) g += `<div class="gh"><span${ce(ed, 'bh', null, 'כמות')}>${esc(b.boxh)}</span></div>`;
      const sec = new Set(b.secs || []);
      b.rows.forEach((r, ri) => {
        if (sec.has(ri)) { g += `<div class="gc gs"><span${ce(ed, 'tc', 0, '', ` data-r="${ri}"`)}>${esc(r[0])}</span></div>`; return; }
        g += r.map((t, k) => `<div class="gc${k ? ' gk' : ''}"><span${ce(ed, 'tc', k, '', ` data-r="${ri}"`)}>${esc(t)}</span></div>`).join('');
        if (b.box) g += '<div class="gc gb"><i></i></div>';
      });
      const cols = b.w ? b.w.map(x => x + 'fr').concat(b.box ? ['1fr'] : []).join(' ') : '';
      return `<div class="card">${hd('')}<div class="gt${b.box ? ' bq' : ''}${b.ctr ? ' ctr' : ''}${b.vl ? ' vl' : ''}" style="--n:${tot}${cols ? `;grid-template-columns:${cols.replace(/(\d+(?:\.\d+)?)fr/g, 'minmax(0,$1fr)')}` : ''}">${g}</div></div>`;
    }
    if (b.t === 'lines') {
      const ln = Array.from({ length: b.n }, () => `<div class="lr"><div class="ln"></div>${b.box ? '<i class="cb"></i>' : ''}</div>`).join('');
      return `<div class="card">${hd('')}${ln}${add}</div>`;
    }
    return `<div class="card tx">${hd('')}<div class="tb"${ce(ed, 'x', null, 'טקסט')}>${esc(b.x)}</div></div>`;
  }
  const blk = (b, p, c, i, ed) => `<div class="blk${SEL && SEL.p === p && SEL.c === c && SEL.b === i ? ' sel' : ''}" data-p="${p}" data-c="${c}" data-b="${i}">${ed ? '<span class="bh ui" title="גרור להזזה">⠿</span>' : ''}${inner(b, ed)}</div>`;
  const addBar = () => '<div class="addb ui"><span>הוסף:</span>' + [['card', 'כרטיס'], ['pill', 'כותרת'], ['table', 'טבלה'], ['text', 'טקסט'], ['lines', 'שורות כתיבה']].map(([t, l]) => `<button data-sa="add" data-t="${t}">${l}</button>`).join('') + '</div>';

  function pageHtml(pg, pi) {
    const H = I(), n = pg.cols.length;
    const out = [H.head(DOC.sub)];
    if (pg.title) out.push(`<div class="title"><span${ce(true, 'pt', null, 'כותרת עמוד')}>${esc(pg.title)}</span></div>`);
    out.push('<div class="cols">' + pg.cols.map((col, ci) => `<div class="col${col.length ? '' : ' emp'}" data-c="${ci}">${col.map((b, bi) => blk(b, pi, ci, bi, true)).join('')}${addBar()}</div>`).join('') + '</div>');
    const bar = `<div class="pbar ui" data-p="${pi}"><b>עמוד ${pi + 1}</b><span>עמודות:</span>`
      + [1, 2, 3, 4].map(k => `<button data-sa="pcols" data-k="${k}" class="${k === n ? 'act' : ''}">${k}</button>`).join('')
      + `<button data-sa="pfill" class="${pg.fill ? 'act' : ''}" title="מותח את התוכן עד קצוות העמוד, כמו בטפסי העבודה">מילוי עמוד</button>`
      + `<button data-sa="ptitle" class="${pg.title ? 'act' : ''}">כותרת עמוד</button>`
      + '<button data-sa="pup">▲</button><button data-sa="pdn">▼</button><button data-sa="padd">הוסף עמוד אחריו</button><button data-sa="pdel">מחק עמוד</button></div>';
    return bar + `<div class="page sd${pg.fill ? '' : ' nf'}" data-p="${pi}"><div class="fit">${out.join('')}</div></div>`;
  }

  // ---------- מדידה וסידור אוטומטי ----------
  function host() {
    let h = $('sdmeasure');
    if (!h) { h = document.createElement('div'); h.id = 'sdmeasure'; h.style.cssText = 'position:absolute;left:-99999px;top:0;visibility:hidden;width:210mm'; document.body.appendChild(h); }
    return h;
  }
  function heights(blocks, colMm) {
    const h = host();
    h.innerHTML = `<div class="page sd nf" style="height:auto;overflow:visible"><div class="fit"><div class="cols"><div class="col" style="flex:none;width:${colMm}mm">${blocks.map(b => `<div class="mx">${inner(b, false)}</div>`).join('')}</div></div></div></div>`;
    const r = [...h.querySelectorAll('.mx')].map(e => e.offsetHeight / PX);
    h.innerHTML = '';
    return r;
  }
  function headMm() {
    const h = host();
    h.innerHTML = `<div class="page sd nf" style="height:auto;overflow:visible"><div class="fit">${I().head(DOC ? DOC.sub : '')}</div></div>`;
    const r = h.querySelector('.fit').offsetHeight / PX; h.innerHTML = '';
    return r;
  }
  async function flow(blocks, n, title) {
    await document.fonts.ready;
    n = Math.max(1, Math.min(4, n || 2));
    const colMm = (200 - 4 * (n - 1)) / n, head = headMm();
    const CAP = 297 - 10 - head - 3, TITLE = 13;
    const queue = blocks.map(b => JSON.parse(JSON.stringify(b)));
    let hq = queue.length ? heights(queue, colMm) : [];
    const out = []; let pg = newPage(n, false), ci = 0, used = 0;
    pg.title = title || '';
    let cap = CAP - (pg.title ? TITLE : 0);
    let target = 0;
    const remain = () => hq.reduce((s, x) => s + x + GAP, 0);
    const begin = () => { used = 0; target = Math.min(cap, remain() / (n - ci)); };
    const adv = () => { ci++; if (ci >= n) { out.push(pg); pg = newPage(n, false); ci = 0; cap = CAP; } begin(); };
    begin();
    let guard = 0;
    while (queue.length && guard++ < 5000) {
      const b = queue[0], h = hq[0], col = pg.cols[ci], g = col.length ? GAP : 0;
      const better = ci === n - 1 || !col.length || Math.abs(used + g + h - target) <= Math.abs(used - target);   // מאזנים את גובה העמודות
      if (used + g + h <= cap && better) { col.push(b); used += g + h; queue.shift(); hq.shift(); continue; }
      if (used + g + h <= cap && !better) { adv(); continue; }
      if (b.t === 'card' && b.items.length >= 6) {
        const probe = heights([{ ...b, items: b.items.slice(0, 1) }, { ...b, items: b.items.slice(0, 3) }], colMm);
        const per = (probe[1] - probe[0]) / 2, base = probe[0] - per, k = Math.floor((cap - used - g - base) / per);
        if (k >= 3 && k < b.items.length) {
          const a = { ...b, items: b.items.slice(0, k) }, rest = { ...b, items: b.items.slice(k), h: b.h != null ? (b.h.replace(/ \(המשך\)$/, '') + ' (המשך)') : b.h };
          queue.splice(0, 1, a, rest); hq.splice(0, 1, ...heights([a, rest], colMm)); continue;
        }
      }
      if (col.length) { adv(); continue; }
      col.push(b); queue.shift(); hq.shift(); adv();                      // בלוק גבוה מעמוד: נכנס לבד ויוקטן
    }
    out.push(pg);
    return out.filter((p, i) => i === 0 || p.cols.some(c => c.length));
  }
  async function layout(d) {                                          // pages עם blocks שטוחים → pages עם cols
    const out = [];
    for (const p of d.pages) {
      if (p.cols) { out.push(p); continue; }
      const fl = await flow(p.blocks || [], p.n, p.title);
      fl.forEach(x => { x.fill = p.fill; });
      out.push(...fl);
    }
    d.pages = out.length ? out : [newPage(2, false)];
    return d;
  }

  // ---------- מקורות ----------
  const tone = f => { const t = I().TONE[f]; return t === '#555555' ? 'dark' : t === '#bbbbbb' ? 'mid' : ''; };
  function sheetToPage(sh, boxes) {
    const H = I(), norm = H.norm, o = sh.o, cells = H.cellsFrom(sh);
    const t = H.classify(sh);
    if (t === 'list' || t === 'all') {
      const ttl = norm(sh.v(o + 1, 1));
      const ncol = [...new Set(cells.map(x => x[1]))].sort((a, b) => a - b);
      const occ = [...new Set(cells.filter(x => x[0] >= o + 2).map(x => x[0]))].sort((a, b) => a - b);
      let split = Infinity;
      for (let i = 0; i + 1 < occ.length; i++) if (occ[i + 1] - occ[i] >= 3) { split = occ[i + 1]; break; }
      const mk = g => g.items.length ? { t: 'card', ...(g.h ? { h: g.h } : {}), items: g.items, qty: !!boxes, tick: false, two: false, tone: t === 'all' ? tone(g.f) : '' } : { t: 'pill', x: g.h };
      const cols = ncol.map(c => H.groups(sh, c, o + 2, split).map(mk));
      if (split !== Infinity) ncol.forEach((c, i) => H.groups(sh, c, split).forEach(g => cols[i].push({ t: 'text', h: g.h, x: g.items.join(' ') })));
      return { title: sh.bold(o + 1, 1) && ttl ? ttl : '', fill: true, cols: cols.length ? cols : [[]] };
    }
    return { title: '', fill: false, cols: [[tableFromRows(gridRows(sh), sh.name)]] };
  }
  function gridRows(sh) {
    const rows = []; const norm = I().norm;
    let c0 = Infinity, c1 = 0;
    for (let r = sh.o + 1; r <= sh.maxRow; r++) for (let c = 1; c <= sh.maxCol; c++) if (sh.v(r, c) !== null) { c0 = Math.min(c0, c); c1 = Math.max(c1, c); }
    for (let r = sh.o + 1; r <= sh.maxRow; r++) {
      const row = []; let any = false;
      for (let c = c0; c <= c1; c++) { const v = sh.v(r, c); row.push(v === null ? '' : norm(v)); if (v !== null) any = true; }
      if (any) rows.push(row);
    }
    return rows;
  }
  function tableFromRows(rows, title) {
    if (!rows.length) return { t: 'text', ...(title ? { h: title } : {}), x: '' };
    return normBlock({ t: 'table', ...(title ? { h: title } : {}), head: rows[0], rows: rows.slice(1) });
  }
  async function fromSheets(list, sub) {
    const d = { v: 1, sub: sub || '', pages: list.map(x => sheetToPage(x.sh, x.boxes)) };
    if (!d.pages.length) d.pages.push(newPage(2, false));
    setDoc(d);
  }
  async function docxBlocks(buf) {
    const zip = await JSZip.loadAsync(buf);
    const f = zip.file('word/document.xml'); if (!f) throw new Error('not docx');
    const xml = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const kids = el => [...el.childNodes].filter(n => n.nodeType === 1);
    const ln = (n, name) => kids(n).filter(k => k.localName === name);
    const body = ln(xml.documentElement, 'body')[0];
    const ptext = p => { let s = ''; [...p.getElementsByTagNameNS(W, '*')].forEach(e => { if (e.localName === 't') s += e.textContent; else if (e.localName === 'tab') s += ' '; else if (e.localName === 'br') s += ' '; }); return s.replace(/\s+/g, ' ').trim(); };
    const isHead = p => {
      const st = p.getElementsByTagNameNS(W, 'pStyle')[0]; const v = st ? (st.getAttributeNS(W, 'val') || st.getAttribute('w:val') || '') : '';
      if (/heading|title|כותרת/i.test(v)) return true;
      const runs = [...p.getElementsByTagNameNS(W, 'r')].filter(r => ptext(r));
      return runs.length > 0 && runs.every(r => { const b = r.getElementsByTagNameNS(W, 'b')[0]; return b && b.getAttributeNS(W, 'val') !== '0' && b.getAttribute('w:val') !== '0'; }) && ptext(p).length <= 80;
    };
    const blocks = []; let cur = null;
    const flush = () => {
      if (!cur) return;
      if (cur.items.length) { blocks.push({ t: 'card', ...(cur.h ? { h: cur.h } : {}), items: cur.items }); cur.longs.forEach(x => blocks.push({ t: 'text', x })); }
      else if (cur.longs.length) blocks.push({ t: 'text', ...(cur.h ? { h: cur.h } : {}), x: cur.longs.join('\n') });
      else if (cur.h) blocks.push({ t: 'pill', x: cur.h });
      cur = null;
    };
    kids(body).forEach(n => {
      if (n.localName === 'p') {
        const t = ptext(n); if (!t) return;
        if (isHead(n)) { flush(); cur = { h: t, items: [], longs: [] }; return; }
        if (!cur) cur = { h: '', items: [], longs: [] };
        if (t.length > 110 && !ln(n, 'pPr')[0]?.getElementsByTagNameNS(W, 'numPr').length) cur.longs.push(t); else cur.items.push(t);
      } else if (n.localName === 'tbl') {
        const title = cur && !cur.items.length && !cur.longs.length ? cur.h : ''; if (title) cur = null; else flush();
        const rows = ln(n, 'tr').map(tr => ln(tr, 'tc').map(tc => ln(tc, 'p').map(ptext).filter(Boolean).join(' ')));
        if (rows.length) blocks.push(tableFromRows(rows, title));
      }
    });
    flush();
    return blocks;
  }

  // ---------- שמירה / היסטוריה ----------
  function save() { clearTimeout(saveT); saveT = setTimeout(() => { try { localStorage.setItem(LS, JSON.stringify(DOC)); } catch (e) { /* אחסון לא זמין */ } }, 400); }
  function snap() { HIST.push(JSON.stringify(DOC)); if (HIST.length > 60) HIST.shift(); }
  function undo() { if (!HIST.length) return setMsg('אין מה לבטל'); DOC = JSON.parse(HIST.pop()); SEL = null; $('subtitle').value = DOC.sub || ''; save(); return render(); }
  const setMsg = t => { $('msg').textContent = t; };
  async function setDoc(d) {
    await layout(d);
    DOC = d; SEL = null; HIST = [];
    I().setMode('studio');
    $('sheets').innerHTML = '';
    $('subtitle').value = DOC.sub || ''; $('subwrap').style.display = '';
    save();
    return render();
  }

  // ---------- תצוגה ----------
  async function render() {
    if (!DOC) DOC = blankDoc();
    I().setMode('studio');
    const html = DOC.pages.map(pageHtml);
    const el = $('pages'); el.classList.add('noui', 'studio');
    await I().finish(html);
    el.classList.remove('noui');
    $('sbar').style.display = 'flex';
    $('toStudio').style.display = 'none';
    $('print').disabled = false;
    paintSel();
    setMsg(`${DOC.pages.length} עמודים · לחץ על טקסט לעריכה, גרור בלוקים בידית ⠿, ובחר בלוק כדי לשנות אותו`);
    document.title = 'ready';
    if (FOCUS) {
      const f = FOCUS; FOCUS = null;
      const q = `.blk[data-p="${f.p}"][data-c="${f.c}"][data-b="${f.b}"] [data-f="${f.f}"]` + (f.k != null ? `[data-k="${f.k}"]` : '');
      const e = document.querySelector(q);
      if (e) { e.focus(); const r = document.createRange(); r.selectNodeContents(e); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
    }
  }
  function refit() { const el = $('pages'); el.classList.add('noui'); I().fitPages(el); el.classList.remove('noui'); }
  const getBlock = s => s && DOC.pages[s.p] && DOC.pages[s.p].cols[s.c] && DOC.pages[s.p].cols[s.c][s.b];
  function paintSel() {
    document.querySelectorAll('#pages .blk.sel').forEach(e => e.classList.remove('sel'));
    const b = getBlock(SEL); if (!b) SEL = null;
    if (SEL) { const e = document.querySelector(`.blk[data-p="${SEL.p}"][data-c="${SEL.c}"][data-b="${SEL.b}"]`); if (e) e.classList.add('sel'); }
    const tg = $('stog'); const bb = getBlock(SEL);
    document.querySelectorAll('#sbar [data-blk]').forEach(x => { x.disabled = !bb; });
    if (!bb) { tg.innerHTML = '<span class="hint">בחר בלוק כדי לשנות אותו</span>'; return; }
    const T = (k, l, on) => `<button data-sa="tg" data-k="${k}" class="${on ? 'act' : ''}">${l}</button>`;
    let h = T('h', 'כותרת', bb.h != null);
    if (bb.t === 'card') h += T('qty', 'משבצות כתיבה', bb.qty) + T('tick', 'וי', bb.tick) + T('two', 'שתי עמודות', bb.two) + `<button data-sa="tone" class="${bb.tone ? 'act' : ''}">גוון כותרת: ${bb.tone === 'dark' ? 'כהה' : bb.tone === 'mid' ? 'אפור' : 'רגיל'}</button>`;
    if (bb.t === 'table') h += T('box', 'משבצת כתיבה', bb.box) + '<button data-sa="trow">+ שורה</button><button data-sa="trow-">− שורה</button><button data-sa="tcol">+ עמודה</button><button data-sa="tcol-">− עמודה</button>';
    if (bb.t === 'lines') h += T('box', 'משבצות', bb.box) + '<button data-sa="additem">+ שורה</button><button data-sa="lines-">− שורה</button>';
    if (bb.t === 'pill') h = '';
    tg.innerHTML = h || '<span class="hint">לכותרת בודדת אין הגדרות</span>';
  }
  function select(p, c, b) { SEL = { p, c, b }; paintSel(); }
  async function mutate(fn, focus) { snap(); fn(); FOCUS = focus || null; save(); await render(); }

  // ---------- פעולות ----------
  const P = () => DOC.pages[SEL.p], CL = () => P().cols[SEL.c];
  function moveTo(p, c, idx) {
    const b = CL().splice(SEL.b, 1)[0];
    const dst = DOC.pages[p].cols[c]; idx = Math.max(0, Math.min(idx, dst.length)); dst.splice(idx, 0, b);
    SEL = { p, c, b: idx };
  }
  const actions = {
    up() { if (SEL.b > 0) moveTo(SEL.p, SEL.c, SEL.b - 1); },
    down() { if (SEL.b < CL().length - 1) moveTo(SEL.p, SEL.c, SEL.b + 1); },
    left() { if (SEL.c < P().cols.length - 1) moveTo(SEL.p, SEL.c + 1, SEL.b); },        // RTL: עמודה 0 מימין
    right() { if (SEL.c > 0) moveTo(SEL.p, SEL.c - 1, SEL.b); },
    pprev() { if (SEL.p > 0) { const pg = DOC.pages[SEL.p - 1]; moveTo(SEL.p - 1, Math.min(SEL.c, pg.cols.length - 1), 1e9); } },
    pnext() { if (SEL.p < DOC.pages.length - 1) { const pg = DOC.pages[SEL.p + 1]; moveTo(SEL.p + 1, Math.min(SEL.c, pg.cols.length - 1), 0); } },
    dup() { CL().splice(SEL.b + 1, 0, JSON.parse(JSON.stringify(CL()[SEL.b]))); SEL.b++; },
    del() { CL().splice(SEL.b, 1); SEL = null; }
  };

  function toggle(b, k) {
    if (k === 'h') { if (b.h == null) b.h = b.t === 'lines' ? 'הערות' : 'כותרת'; else delete b.h; return; }
    b[k] = !b[k];
    if (b.t === 'card' && (k === 'qty' || k === 'tick') && b[k]) b.two = false;
    if (b.t === 'card' && k === 'two' && b.two) { b.qty = false; b.tick = false; }
  }
  const sub = {
    additem(b) { if (b.t === 'lines') b.n = Math.min(40, b.n + 1); else b.items.push(''); },
    'lines-'(b) { b.n = Math.max(1, b.n - 1); },
    trow(b) { b.rows.push(b.head.map(() => '')); },
    'trow-'(b) { if (b.rows.length) b.rows.pop(); },
    tcol(b) { b.head.push(''); b.rows.forEach(r => r.push('')); },
    'tcol-'(b) { if (b.head.length > 1) { b.head.pop(); b.rows.forEach(r => r.pop()); } },
    tone(b) { b.tone = b.tone === '' ? 'mid' : b.tone === 'mid' ? 'dark' : ''; }
  };
  function setCols(pg, n) {
    while (pg.cols.length < n) pg.cols.push([]);
    while (pg.cols.length > n) { const x = pg.cols.pop(); pg.cols[pg.cols.length - 1].push(...x); }
  }
  async function reflowAll(n) {
    snap();
    const all = []; DOC.pages.forEach(p => p.cols.forEach(c => c.forEach(b => all.push(b))));
    const t = DOC.pages[0].title;
    DOC.pages = await flow(all, n, t); SEL = null; save(); await render();
  }
  function exportText() { return JSON.stringify(DOC, null, 1); }
  function download() {
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([exportText()], { type: 'application/json' }));
    a.download = 'עיצוב-רוברטה-' + new Date().toISOString().slice(0, 10) + '.json'; document.body.appendChild(a); a.click(); a.remove();
  }
  async function copyJson() {
    try { await navigator.clipboard.writeText(exportText()); setMsg('הועתק. הדבק אותו בצ\'אט איתי, ונמשיך משם'); }
    catch (e) { download(); setMsg('לא הצלחתי להעתיק, ירד קובץ עיצוב במקום. אפשר לצרף אותו לצ\'אט'); }
  }

  // ---------- אירועים ----------
  function onClick(e) {
    const t = e.target;
    const btn = t.closest('[data-sa]');
    if (btn) { handle(btn, e); return; }
    const bl = t.closest('.blk');
    if (bl) select(+bl.dataset.p, +bl.dataset.c, +bl.dataset.b);
    else if (!t.closest('.pbar')) { SEL = null; paintSel(); }
  }
  function handle(btn, e) {
    const a = btn.dataset.sa;
    const pbar = btn.closest('.pbar'), colEl = btn.closest('.col');
    const pi = pbar ? +pbar.dataset.p : (btn.closest('.page') ? +btn.closest('.page').dataset.p : (SEL ? SEL.p : 0));
    if (a === 'add') {
      const p = +colEl.closest('.page').dataset.p, c = +colEl.dataset.c;
      mutate(() => { DOC.pages[p].cols[c].push(newBlock(btn.dataset.t)); SEL = { p, c, b: DOC.pages[p].cols[c].length - 1 }; }, { p, c, b: DOC.pages[p].cols[c].length, f: 'h' });
      return;
    }
    if (a === 'additem') {
      const bl = btn.closest('.blk'); const s = bl ? { p: +bl.dataset.p, c: +bl.dataset.c, b: +bl.dataset.b } : SEL; if (!s) return;
      const b = DOC.pages[s.p].cols[s.c][s.b]; SEL = s;
      mutate(() => sub.additem(b), b.t === 'card' ? { ...s, f: 'it', k: b.items.length } : null); return;
    }
    if (a === 'tg') { const b = getBlock(SEL); if (b) mutate(() => toggle(b, btn.dataset.k)); return; }
    if (sub[a]) { const b = getBlock(SEL); if (b) mutate(() => sub[a](b)); return; }
    if (a === 'pcols') { mutate(() => setCols(DOC.pages[pi], +btn.dataset.k)); return; }
    if (a === 'pfill') { mutate(() => { DOC.pages[pi].fill = !DOC.pages[pi].fill; }); return; }
    if (a === 'ptitle') { mutate(() => { DOC.pages[pi].title = DOC.pages[pi].title ? '' : 'כותרת עמוד'; }); return; }
    if (a === 'padd') { mutate(() => { DOC.pages.splice(pi + 1, 0, newPage(DOC.pages[pi].cols.length, DOC.pages[pi].fill)); SEL = null; }); return; }
    if (a === 'pdel') { if (DOC.pages.length > 1) mutate(() => { DOC.pages.splice(pi, 1); SEL = null; }); else setMsg('חייב להישאר לפחות עמוד אחד'); return; }
    if (a === 'pup') { if (pi > 0) mutate(() => { const x = DOC.pages.splice(pi, 1)[0]; DOC.pages.splice(pi - 1, 0, x); SEL = null; }); return; }
    if (a === 'pdn') { if (pi < DOC.pages.length - 1) mutate(() => { const x = DOC.pages.splice(pi, 1)[0]; DOC.pages.splice(pi + 1, 0, x); SEL = null; }); return; }
  }
  function onInput(e) {
    const el = e.target.closest('[data-f]'); if (!el) return;
    const f = el.dataset.f, v = (f === 'x' && el.classList.contains('tb')) ? el.innerText.replace(/\n$/, '') : el.textContent;
    if (f === 'pt') { DOC.pages[+el.closest('.page').dataset.p].title = v; }
    else {
      const bl = el.closest('.blk'); const b = DOC.pages[+bl.dataset.p].cols[+bl.dataset.c][+bl.dataset.b];
      if (Date.now() - lastType > 2000) snap();
      if (f === 'h') b.h = v; else if (f === 'x') b.x = v; else if (f === 'it') b.items[+el.dataset.k] = v;
      else if (f === 'th') b.head[+el.dataset.k] = v; else if (f === 'bh') b.boxh = v; else if (f === 'tc') b.rows[+el.dataset.r][+el.dataset.k] = v;
    }
    lastType = Date.now(); save(); clearTimeout(refitT); refitT = setTimeout(refit, 500);
  }
  function onKey(e) {
    const el = e.target.closest && e.target.closest('[data-f]');
    if (el) {
      const f = el.dataset.f, multi = f === 'x' && el.classList.contains('tb');
      if (e.key === 'Enter' && !multi) {
        e.preventDefault();
        if (f === 'it') { const bl = el.closest('.blk'), s = { p: +bl.dataset.p, c: +bl.dataset.c, b: +bl.dataset.b }, k = +el.dataset.k; const b = DOC.pages[s.p].cols[s.c][s.b]; mutate(() => b.items.splice(k + 1, 0, ''), { ...s, f: 'it', k: k + 1 }); }
        else el.blur();
      } else if (e.key === 'Backspace' && f === 'it' && el.textContent === '') {
        const bl = el.closest('.blk'), s = { p: +bl.dataset.p, c: +bl.dataset.c, b: +bl.dataset.b }, k = +el.dataset.k; const b = DOC.pages[s.p].cols[s.c][s.b];
        if (b.items.length > 1) { e.preventDefault(); mutate(() => b.items.splice(k, 1), { ...s, f: 'it', k: Math.max(0, k - 1) }); }
      }
      return;
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !/INPUT|TEXTAREA/.test(document.activeElement.tagName)) { e.preventDefault(); undo(); return; }
    if ((e.key === 'Delete') && SEL && !/INPUT|TEXTAREA/.test(document.activeElement.tagName)) { e.preventDefault(); mutate(() => actions.del()); }
  }
  function onPaste(e) {
    const el = e.target.closest && e.target.closest('[data-f]'); if (!el) return;
    const t = (e.clipboardData || window.clipboardData).getData('text'); const f = el.dataset.f;
    if (f === 'it' && /\n/.test(t.trim())) {
      e.preventDefault();
      const lines = t.split(/\r?\n/).map(x => x.trim()).filter(Boolean);
      const bl = el.closest('.blk'), s = { p: +bl.dataset.p, c: +bl.dataset.c, b: +bl.dataset.b }, k = +el.dataset.k; const b = DOC.pages[s.p].cols[s.c][s.b];
      mutate(() => { if (b.items[k] === '') b.items.splice(k, 1, ...lines); else b.items.splice(k + 1, 0, ...lines); }, { ...s, f: 'it', k: k + lines.length - 1 });
    } else if (!(f === 'x' && el.classList.contains('tb')) && /\n/.test(t)) {
      e.preventDefault(); document.execCommand('insertText', false, t.replace(/\s*\n\s*/g, ' '));
    }
  }
  // גרירה: אחיזה רק בידית, כדי שאפשר יהיה לסמן טקסט בתוך הבלוק
  function dropTarget(e) {
    const col = e.target.closest && e.target.closest('.col'); if (!col) return null;
    const page = col.closest('.page'); const blks = [...col.querySelectorAll(':scope > .blk')];
    let idx = blks.length;
    for (let i = 0; i < blks.length; i++) { const r = blks[i].getBoundingClientRect(); if (e.clientY < r.top + r.height / 2) { idx = i; break; } }
    return { col, p: +page.dataset.p, c: +col.dataset.c, idx, el: blks[idx] || null };
  }
  function clearDrop() { document.querySelectorAll('.dropb,.dropend').forEach(x => x.classList.remove('dropb', 'dropend')); }
  function wire() {
    const el = $('pages');
    el.addEventListener('click', onClick);
    el.addEventListener('input', onInput);
    document.addEventListener('keydown', onKey);
    $('sbar').addEventListener('click', e => { const b = e.target.closest('[data-sa]'); if (b) handle(b, e); });
    el.addEventListener('paste', onPaste);
    el.addEventListener('focusin', e => { const bl = e.target.closest && e.target.closest('.blk'); if (bl && el.classList.contains('studio')) select(+bl.dataset.p, +bl.dataset.c, +bl.dataset.b); });
    el.addEventListener('mousedown', e => { const h = e.target.closest && e.target.closest('.bh'); if (h) h.closest('.blk').draggable = true; });
    el.addEventListener('mouseup', () => document.querySelectorAll('.blk[draggable="true"]').forEach(b => { b.draggable = false; }));
    el.addEventListener('dragstart', e => {
      const bl = e.target.closest && e.target.closest('.blk'); if (!bl) return;
      DRAG = { p: +bl.dataset.p, c: +bl.dataset.c, b: +bl.dataset.b };
      e.dataTransfer.effectAllowed = 'move'; try { e.dataTransfer.setData('text/plain', 'blk'); } catch (x) { /* ignore */ }
      bl.classList.add('drag');
    });
    el.addEventListener('dragend', () => { DRAG = null; clearDrop(); document.querySelectorAll('.blk.drag').forEach(b => { b.classList.remove('drag'); b.draggable = false; }); });
    el.addEventListener('dragover', e => {
      if (!DRAG) return;
      const t = dropTarget(e); clearDrop();
      if (t) { e.preventDefault(); if (t.el) t.el.classList.add('dropb'); else t.col.classList.add('dropend'); return; }
      const pb = e.target.closest && e.target.closest('.pbar'); if (pb) e.preventDefault();
    });
    el.addEventListener('drop', e => {
      if (!DRAG) return; e.preventDefault();
      const src = DRAG; DRAG = null;
      let t = dropTarget(e);
      if (!t) { const pb = e.target.closest && e.target.closest('.pbar'); if (!pb) { clearDrop(); return; } t = { p: +pb.dataset.p, c: 0, idx: 1e9 }; }
      clearDrop();
      mutate(() => {
        SEL = src;
        const same = src.p === t.p && src.c === t.c;
        moveTo(t.p, t.c, same && src.b < t.idx ? t.idx - 1 : t.idx);
      });
    });
  }

  // ---------- כניסות ----------
  async function openJson(text) {
    let j; try { j = JSON.parse(text); } catch (e) { setMsg('קובץ העיצוב לא תקין (JSON שבור)'); document.title = 'error'; return; }
    try { await setDoc(normalize(j)); } catch (e) { console.error(e); setMsg('קובץ העיצוב לא תקין'); document.title = 'error'; }
  }
  async function openDocx(buf, name) {
    try { const blocks = await docxBlocks(buf); await setDoc({ v: 1, sub: '', pages: [{ title: '', fill: false, blocks, n: 2 }] }); setMsg(`נטען: ${name}. ${DOC.pages.length} עמודים, אפשר לגרור ולשנות`); }
    catch (e) { console.error(e); setMsg('לא הצלחתי לקרוא את קובץ הוורד'); document.title = 'error'; }
  }
  async function openCsv(text, name) {
    const rows = I().parseCSV(text);
    if (!rows.length) { setMsg('הקובץ ריק'); return; }
    await setDoc({ v: 1, sub: '', pages: [{ title: '', fill: false, cols: [[tableFromRows(rows.map(r => r.map(x => x.trim())), '')]] }] });
    setMsg(`נטען: ${name}`);
  }
  async function openNew() { const prev = DOC ? JSON.stringify(DOC) : null; await setDoc(blankDoc()); if (prev) HIST.push(prev); }
  async function openLast() {
    let t = null; try { t = localStorage.getItem(LS); } catch (e) { /* ignore */ }
    if (!t) { setMsg('אין מסמך שמור בדפדפן הזה'); return; }
    await openJson(t);
  }
  async function openUrl(src) {
    try {
      if (/\.json$/i.test(src)) await openJson(await (await fetch(src)).text());
      else if (/\.docx$/i.test(src)) await openDocx(await (await fetch(src)).arrayBuffer(), src);
      else if (/\.csv$/i.test(src)) await openCsv(await (await fetch(src)).text(), src);
      else await openNew();
    } catch (e) { console.error(e); setMsg('טעינה נכשלה'); document.title = 'error'; }
  }

  window.addEventListener('DOMContentLoaded', () => {
    wire();
    $('studio').addEventListener('click', () => { if (DOC) { I().setMode('studio'); render(); } else openNew(); });
    $('toStudio').addEventListener('click', () => {
      const list = I().selectedSheets();
      if (!list.length) { setMsg('לא נבחרו גיליונות'); return; }
      fromSheets(list, $('subtitle').value.trim());
    });
    const S = (id, fn) => $(id).addEventListener('click', fn);
    S('s-new', openNew); S('s-undo', undo); S('s-save', download); S('s-copy', copyJson); S('s-last', openLast);
    S('s-flow1', () => reflowAll(1)); S('s-flow2', () => reflowAll(2)); S('s-flow3', () => reflowAll(3));
    S('s-addpage', () => mutate(() => { DOC.pages.push(newPage(DOC.pages[DOC.pages.length - 1].cols.length, false)); }));
    document.querySelectorAll('#sbar [data-blk]').forEach(b => b.addEventListener('click', () => { if (SEL) mutate(() => actions[b.dataset.blk]()); }));
    $('subtitle').addEventListener('input', () => { if (I().mode() === 'studio' && DOC) { DOC.sub = $('subtitle').value.trim(); save(); } });
  });
  window.Studio = { render, openJson, openDocx, openCsv, openNew, openUrl, fromSheets, getDoc: () => DOC, normalize, flow };
})();
