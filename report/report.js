// ---------------------------------------------------------------------------------
// MICS investor report. marquee_screener.py puts this file, and assets.json, inside the page.
//
//   RP.build(ctx)            -> { pages, title }   the whole report as plain drawing steps
//   RP.toPdf(jsPDF, book)    -> Blob               the same pages as a PDF
//   RP.toPptx(Pptx, book)    -> presentation       the same pages as an editable PowerPoint
//   RP.addClosing(zip, C, book)                    adds the closing slides to that PowerPoint
//
// Every sentence is written from the figures on the page. Nothing is typed in by hand, so a
// new screen gives new text. To change wording or layout, edit this file. The closing pages, from
// the disclaimer to Thank You, are the slides of a MICS deck: see make_closing.py.
// ---------------------------------------------------------------------------------
const RP = (() => {
  const A = REPORT_ASSETS;
  const FIRM = 'MI Capital Services';
  const NAVY = '0A1B2E', NAVY2 = '1D3557', TAN = 'C8A58E', TAN2 = 'E6D5C9', SAND = 'F7F2EE', GRID = 'ECE4DC',
        INK = '000000', WHITE = 'FFFFFF', UP = '1E7B34', DOWN = 'B42318', EYE = '8C5A3A';
  const PW = 13.333, PH = 7.5, X0 = 0.6, CW = PW - 1.2, BOTTOM = 6.85;

  // ------------------------------------------------------------------ numbers and words
  const ok = v => v !== null && v !== undefined && typeof v === 'number' && !Number.isNaN(v);
  const grp = (v, d) => v.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
  const F = {
    x: v => ok(v) ? grp(v, 1) + 'x' : '-', pct: v => ok(v) ? grp(v, 1) + '%' : '-', n2: v => ok(v) ? grp(v, 2).replace(/^-0\.00$/, '0.00') : '-',
    int: v => ok(v) ? grp(v, 0) : '-', sgn: v => ok(v) ? (v > 0 ? '+' : '') + grp(v, 1) + '%' : '-',
    usd: v => !ok(v) ? '-' : v >= 1e12 ? '$' + grp(v / 1e12, 1) + 'tn' : v >= 1e10 ? '$' + grp(v / 1e9, 0) + 'bn'
      : v >= 1e9 ? '$' + grp(v / 1e9, 1) + 'bn' : '$' + grp(v / 1e6, 0) + 'm',
  };
  const median = a => { a = a.filter(ok).sort((x, y) => x - y); const m = a.length >> 1;
    return !a.length ? null : a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; };
  const WORDS = ['no', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten'];
  const nw = n => WORDS[n] || F.int(n);
  const Cap = s => s.charAt(0).toUpperCase() + s.slice(1);
  const pl = (n, one, many) => n === 1 ? one : (many || one + 's');
  const list = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1];
  const share = (n, t) => Math.round(100 * n / t) + '%';
  const by = (rows, f) => { const m = new Map(); rows.forEach(r => { const k = f(r); m.set(k, (m.get(k) || 0) + 1); });
    return [...m.entries()].sort((a, b) => b[1] - a[1] || String(a[0]).localeCompare(b[0])); };
  const country = c => c === 'United States' ? 'the United States' : c === 'United Kingdom' ? 'the United Kingdom'
    : c === 'Netherlands' ? 'the Netherlands' : c === 'Cayman Islands' ? 'the Cayman Islands' : c || 'an unreported country';
  const dec1 = t => String(t).replace(/(\d+\.\d{2,})(%|x)/g, (_, v, u) => (+v).toFixed(1) + u);
  // the reasons arrive already rounded to two decimals; rounding those again can differ from the
  // tables by 0.1, so the figure is written afresh from the original value
  const FIELD = { 'P/E': 'pe', ROE: 'roe', ROA: 'roa', ROIC: 'roic', ROCE: 'roce', 'Gross margin': 'gm', 'Op. margin': 'om', 'Net margin': 'nmPct',
    'FCF margin': 'fcfm', 'Interest cover': 'ic', 'Current ratio': 'cr', 'Debt / equity': 'de', 'Altman Z': 'az' };
  const exact = (r, t) => { const m = String(t).match(/^(\D*?) (-?[\d.]+)(%|x)?/), v = m && r[FIELD[m[1]]]; if (!ok(v)) return dec1(t);
    const two = ['de', 'cr', 'az'].includes(FIELD[m[1]]);
    return m[1] + ' ' + (two ? F.n2(v) : m[3] === 'x' ? F.x(v) : F.pct(v)) + dec1(t.slice(m[0].length)); };
  // the scorecard's name for a measure, and the name the rules use for it
  const SAME = { 'return on invested capital': 'ROIC', 'operating margin': 'Op. margin', 'free cash flow margin': 'FCF margin', 'return on equity': 'ROE', 'return on assets': 'ROA', 'net margin': 'Net margin', 'interest cover': 'Interest cover', 'altman z': 'Altman Z', 'piotroski score': 'Piotroski F', 'debt to equity': 'Debt / equity', 'a p/e': 'P/E', 'gross margin': 'Gross margin', 'current ratio': 'Current ratio' };
  const SAYS = [[/return on invested capital/i, 'roic', 'roic', 1], [/return on equity/i, 'roe', 'roe', 1], [/return on assets/i, 'roa', 'roa', 1], [/gross margin/i, 'gm', 'gm', 1],
    [/operating margin/i, 'om', 'om', 1], [/net margin/i, 'nmPct', 'nm', 1], [/free cash flow margin/i, 'fcfm', 'fcfm', 1], [/debt to equity/i, 'de', 'de', -1]];
  const agrees = (r, t) => { const k = SAYS.find(x => x[0].test(t)), good = /better than|best quarter/.test(t), bad = /worse than|worst quarter/.test(t); if (!k || (!good && !bad)) return true;
    const v = r[k[1]], m = (r.med || {})[k[2]]; if (!ok(v) || !ok(m)) return true; const up = k[3] > 0 ? v >= m : v <= m && v >= 0; return good ? up : !up || v === m; };
  const pos = v => !ok(v) ? '-' : v < 0.05 ? '<0.1%' : F.pct(v);       // a position too small to round up is still a position
  const fitRow = (n, room, max) => Math.min(max, Math.floor(room / Math.max(1, n) * 1000) / 1000);   // rows close up a little before a table needs a second page
  const paged = (n, max) => Math.ceil(n / Math.ceil(n / max));         // even pages, never one or two rows alone at the end
  // a listing of bundled share classes carries only its own value, not the whole company's
  const mktVal = r => F.usd(r.mcap) + (/\bUnits? Cons\b/i.test(r.name || '') ? ' (this listing only)' : '');
  const isUS = r => r.ctry === 'United States';
  function shortName(n) {
    let s = String(n || '').replace(/\s*\([^)]*\)/g, '').replace(/\s+(Class [A-Z]\s+)?(Common|Ordinary) (Stock|Shares?)\b.*$/i, '').replace(/\s+(Sponsored|Unsponsored)?\s*(ADR|ADS|GDR)\b.*$/i, '').replace(/\s+SAB de CV\b.*$/i, '').replace(/\s+Units? Cons\b.*$/i, '').replace(/\s+Class [A-Z]$/, '').trim();
    const suf = /[,\s]+(incorporated|inc\.?|corporation|corp\.?|company|co\.?|limited|ltd\.?|plc|p\.l\.c\.|n\.v\.|nv|s\.a\.?|sa|s\.p\.a\.|spa|ag|se|asa|ab|a\/s|oyj|kgaa|lp|l\.p\.|llc|holdings?|group|& co\.?)$/i;
    for (let i = 0; i < 3 && suf.test(s) && s.replace(suf, '').length > 2; i++) s = s.replace(suf, '');
    return s.replace(/[,&\s]+$/, '') || String(n || '');
  }
  const mgr = n => { n = n.replace('Bill & Melinda Gates Foundation', 'Gates Foundation'); const i = n.indexOf(' - '); return i < 0 ? { who: n, firm: '' } : { who: n.slice(0, i), firm: n.slice(i + 3) }; };
  const inv = r => r.mq ? Math.max(r.inv || 0, (r.hs || []).length, 1) : 0;
  const REGION = {};
  [['Americas outside the US', 'Canada,Brazil,Mexico,Chile,Colombia,Peru,Argentina,Uruguay,Panama,Puerto Rico,Costa Rica'],
   ['Registered offshore', 'Bermuda,Cayman Islands,British Virgin Islands,Bahamas'],
   ['Europe', 'United Kingdom,Ireland,Germany,France,Netherlands,Switzerland,Sweden,Norway,Denmark,Finland,Belgium,Luxembourg,Spain,Italy,Austria,Portugal,Greece,Poland,Czech Republic,Hungary,Iceland,Jersey,Guernsey,Isle of Man,Monaco,Cyprus,Malta,Romania,Bulgaria,Croatia,Slovenia,Estonia,Latvia,Lithuania,Serbia,Liechtenstein,Faroe Islands,Gibraltar'],
   ['Asia Pacific', 'Japan,China,Hong Kong,Taiwan,South Korea,India,Singapore,Australia,New Zealand,Indonesia,Malaysia,Thailand,Philippines,Vietnam,Pakistan,Bangladesh,Sri Lanka,Macau,Kazakhstan'],
   ['Middle East and Africa', 'Israel,Saudi Arabia,United Arab Emirates,Qatar,Kuwait,Bahrain,Oman,Jordan,Egypt,South Africa,Nigeria,Kenya,Morocco,Tunisia,Turkey,Mauritius,Türkiye,Ghana']]
    .forEach(([g, cs]) => cs.split(',').forEach(c => { REGION[c] = g; }));
  const region = r => REGION[r.ctry] || 'Other markets';

  // ------------------------------------------------------------------ measuring text
  const chW = (c, b) => { const w = A.widths[b ? 'bold' : 'regular']; return w[c] === undefined ? 0.55 : w[c]; };
  const clean = s => String(s).replace(/\u2014/g, ', ').replace(/[\u2010\u2011]/g, '-').normalize('NFC')
    .replace(/[^\n]/gu, c => A.widths.regular[c] !== undefined ? c : (c.normalize('NFD').replace(/[\u0300-\u036f]/g, '') || ' '))
    .replace(/[^\n]/gu, c => A.widths.regular[c] !== undefined ? c : ' ');
  const strW = (s, b, size) => { let w = 0; for (const c of s) w += chW(c, b); return w * size / 72; };
  // runs: a string, or [{s, b, c}] with '\n' for a new line. Gives lines of [{s,b,c,x}].
  function wrap(runs, w, size, bold) {
    if (!Array.isArray(runs)) runs = [{ s: runs }];
    const lines = [[]]; let x = 0;
    const push = (s, r) => { const L = lines[lines.length - 1], last = L[L.length - 1];
      const b = r.b === undefined ? !!bold : r.b, sw = strW(s, b, size);
      if (last && last.b === b && last.c === r.c) last.s += s; else L.push({ s, b, c: r.c, x });
      x += sw; };
    for (const r of runs) {
      const b = r.b === undefined ? !!bold : r.b;
      clean(r.s).split('\n').forEach((part, i) => {
        if (i) { lines.push([]); x = 0; }
        for (const tok of part.match(/\s+|[^\s]+/g) || []) {
          const tw = strW(tok, b, size);
          if (/^\s/.test(tok)) { if (x > 0) push(tok, r); continue; }
          if (x > 0 && x + tw > w * 0.985) { lines.push([]); x = 0; }
          push(tok, r);
        }
      });
    }
    return lines.map(L => { const e = L[L.length - 1]; if (e) e.s = e.s.replace(/\s+$/, ''); return L; });
  }
  const LH = 1.22;
  const textH = (runs, w, size, bold, lh) => wrap(runs, w, size, bold).length * size * (lh || LH) / 72;
  function cut(s, w, size, b) {
    s = clean(s); if (strW(s, b, size) <= w) return s;
    while (s.length > 1 && strW(s + '\u2026', b, size) > w) s = s.slice(0, -1);
    return s.replace(/[\s,;.]+$/, '') + '\u2026';
  }

  // ------------------------------------------------------------------ the page builder
  class Page {
    constructor(dark) { this.dark = !!dark; this.ops = []; }
    rect(x, y, w, h, fill, line, alpha) { this.ops.push({ t: 'rect', x, y, w: Math.max(0.001, w), h, fill, line, alpha }); return this; }
    dot(cx, cy, r, fill, alpha) { this.ops.push({ t: 'dot', x: cx - r, y: cy - r, d: 2 * r, fill, alpha }); return this; }
    line(x1, y1, x2, y2, c, w, dash) { this.ops.push({ t: 'line', x1, y1, x2, y2, c, w: w || 0.75, dash }); return this; }
    img(key, x, y, w) { this.ops.push({ t: 'img', key, x, y, w, h: w * A[key].ratio }); return this; }
    // text that shrinks, down to a floor, rather than spill out of its box
    text(runs, x, y, w, h, o = {}) {
      let size = o.size || 12; const min = o.min || Math.min(size, 9);
      while (size > min && textH(runs, w, size, o.b, o.lh) > h + 0.02) size -= 0.5;
      this.ops.push({ t: 'text', lines: wrap(runs, w, size, o.b), runs, x, y, w, h, size, b: !!o.b,
        c: o.c || (this.dark ? WHITE : INK), a: o.a || 'left', v: o.v || 'top', lh: o.lh || LH, link: o.link, page: o.page });
      return this;
    }
    bullets(items, x, y, w, o = {}) {
      const size = o.size || 11, max = o.h || 99; let yy = y;
      for (const it of items) {
        const h = textH(it, w - 0.18, size); if (yy + h > y + max + 0.03) break;
        this.rect(x, yy + size * 0.52 / 72, 0.055, 0.055, o.dot || TAN);
        this.text(it, x + 0.18, yy, w - 0.18, h, { size, min: size }); yy += h + (o.gap === undefined ? 0.07 : o.gap);
      }
      return yy;
    }
    chart(x, y, w, h, dates, series) { this.ops.push({ t: 'chart', x, y, w, h, dates, series }); return this; }
    table(cols, rows, x, y, o = {}) {
      this.ops.push({ t: 'table', cols, rows, x, y, rowH: o.rowH || 0.3, headH: o.headH || o.rowH || 0.32, size: o.size || 10.5,
        headSize: o.headSize || (o.size || 10.5) - 0.5, plain: o.plain });
      return y + (o.headH || o.rowH || 0.32) + rows.length * (o.rowH || 0.3);
    }
  }

  // ------------------------------------------------------------------ the report
  function build(ctx) {
    const { rows, meta: m, opt } = ctx;
    const N = rows.length, U = ctx.universe, fun = ctx.funnel;
    const month = ctx.monthYear, live = ctx.live, nLive = rows.filter(r => r.deep).length;
    rows.forEach(r => { r.nm = shortName(r.name); // one decimal is enough for a reader
      // the scorecard measures P/E against every company in the sector, the tables against profitable
      // peers, so its P/E sentences can contradict the table; the page states P/E itself instead
      const pe = t => !/\ba P\/E of/i.test(t); r.dLifts = (r.dLifts || []).filter(pe); r.dDrags = (r.dDrags || []).filter(pe);
      // the same check for every other measure: a sentence that disagrees with the sector median on the page is dropped
      r.dLifts = r.dLifts.filter(t => agrees(r, t)); r.dDrags = r.dDrags.filter(t => agrees(r, t) && !/^(Nothing is below|Weakest reading)/.test(t));
      // a rule the company missed is stated once, with its figure and its level: the scorecard neither repeats nor praises it
      const missed = t => (r.missed || []).some(x => x.startsWith((SAME[t.split(' of ')[0].toLowerCase()] || '?') + ' '));
      r.dLifts = r.dLifts.filter(t => !missed(t)); r.dDrags = r.dDrags.filter(t => !missed(t));
      // no promise of growth next to a forecast that says otherwise
      if ((r.warn || []).some(w => /^Profit is expected to/.test(w))) [r.dLifts, r.dDrags] = [r.dLifts, r.dDrags].map(a => a.map(t => t.replace(/, so earnings are expected to grow/, '')));
      // the page checks a margin only when the sector uses it. A company judged on its industry's rules can
      // still show one that no operating business earns, so it is checked here as well, and never praised
      const used = r.useKeysI || r.useKeys || [], seen = r.checks || [];
      r.checks = seen.concat([['Operating margin', 'om', 'op_margin_min'], ['Net margin', 'nmPct', 'net_margin_min'], ['Free cash flow margin', 'fcfm', 'fcf_margin_min']]
        .filter(([l, f, k]) => used.includes(k) && ok(r[f]) && Math.abs(r[f]) > 100 && !seen.some(c => c.startsWith(l))).map(([l, f]) => `${l} of ${r[f].toFixed(0)}% is not plausible`));
      const wild = t => /(margin)[^\d-]*-?(\d+(\.\d+)?)%/i.test(t) && +t.match(/(\d+(\.\d+)?)%/)[1] > 100;
      r.dLifts = r.dLifts.filter(t => !wild(t)); r.whyList = (r.whyList || []).filter(x => !wild(x.txt));
      r.whyList = r.whyList.map(x => ({ ...x, txt: exact(r, x.txt) })); r.closeTxt = exact(r, r.closeTxt || ''); });
    const label = r => `${r.nm} (${r.sym})`;
    const odd = r => (r.checks || []).length > 0;
    const ranked = rows.slice().sort((a, b) => (ok(b.dScore) ? b.dScore : -1) - (ok(a.dScore) ? a.dScore : -1)
      || inv(b) - inv(a) || (b.mcap || 0) - (a.mcap || 0));
    const held = rows.filter(r => r.mq), us = rows.filter(isUS), non = rows.filter(r => !isUS(r));
    const sectors = by(rows, r => r.sector), ctries = by(rows, r => r.ctry || 'Not reported');
    const pages = [], toc = [];
    const foot = `${FIRM}   |   Equity Research   |   ${month}`;
    const uses = (r, k) => { const u = r.useKeysI || r.useKeys; return !u || !u.length || u.includes(k); };

    const add = (eyebrow, title, sub, dark) => {
      const p = new Page(dark); pages.push(p);
      if (dark) p.rect(0, 0, PW, PH, NAVY);
      p.img(dark ? 'logoDark' : 'logo', PW - X0 - 1.12, 0.3, 1.12);
      p.text(eyebrow.toUpperCase(), X0, 0.42, 9, 0.24, { size: 10.5, b: true, c: dark ? TAN : EYE });
      p.text(title, X0, 0.64, 10.6, 0.5, { size: 26, b: true, c: dark ? WHITE : NAVY, min: 18 });
      p.line(X0, 1.24, X0 + CW, 1.24, dark ? NAVY2 : TAN, 1);
      if (sub) p.text(sub, X0, 1.34, CW, 0.26, { size: 11.5 });
      return p;
    };
    const section = (name, note) => toc.push({ name, note, page: pages.length });
    const divider = (eyebrow, title, note, stats) => {
      const p = new Page(true); pages.push(p);
      p.rect(0, 0, PW, PH, NAVY).rect(0, 0, 0.09, PH, TAN).img('logoDark', PW - X0 - 1.12, 0.3, 1.12);
      p.text(eyebrow.toUpperCase(), X0, 2.35, 10, 0.3, { size: 12, b: true, c: TAN });
      p.text(title, X0, 2.65, 11, 0.8, { size: 38, b: true, min: 26 });
      p.text(note, X0, 3.6, 9.6, 0.9, { size: 15, lh: 1.4 });
      stats.forEach(([v, l], i) => { p.text(v, X0 + i * 2.6, 4.85, 2.4, 0.5, { size: 28, b: true });
        p.text(l, X0 + i * 2.6, 5.38, 2.4, 0.3, { size: 12, c: TAN2 }); });
      return p;
    };
    const bars = (p, items, x, y, w, o = {}) => {
      const lab = o.lab || 2.3, step = o.step || 0.36, max = Math.max(...items.map(i => i[1]), 1), bw = w - lab - 0.75;
      items.forEach(([n, v, t], i) => { const yy = y + i * step, h = step * (step < 0.3 ? 0.74 : 0.62);
        p.text(cut(n, lab - 0.1, step < 0.24 ? 10 : 11), x, yy, lab - 0.1, h, { size: step < 0.24 ? 10 : 11, a: 'right', v: 'mid' });
        p.rect(x + lab, yy, bw, h, SAND).rect(x + lab, yy, bw * v / max, h, i < 3 ? NAVY : TAN);
        p.text(t || F.int(v), x + lab + bw + 0.1, yy, 0.8, h, { size: step < 0.24 ? 10 : 11, b: true, v: 'mid' }); });
      return y + items.length * step;
    };

    // ---- 1. cover
    { const p = new Page(true); pages.push(p);
      p.rect(0, 0, PW, PH, NAVY).rect(0, 0, PW, 0.07, TAN).img('logoDark', X0, 0.55, 1.9);
      p.text(`EQUITY RESEARCH PORTFOLIO   |   ${month.toUpperCase()}`, X0, 2.45, 10, 0.3, { size: 12.5, b: true, c: TAN });
      p.text(opt.title, X0, 2.78, 12, 0.85, { size: 42, b: true, min: 26 });
      const who = fun.investors.length ? (fun.investors.length <= 3 ? `held by ${fun.investors.length === 1 ? '' : fun.anyOf ? 'at least one of ' : 'all of '}${list(fun.investors.map(n => mgr(n).who))}`
          : `held by ${fun.anyOf ? 'at least one' : 'all'} of ${nw(fun.investors.length)} chosen marquee investors`)
        : held.length === N ? 'held by marquee investors' : held.length ? `${nw(held.length)} of them held by marquee investors` : '';
      p.text(`${Cap(nw(N))} ${pl(N, 'company', 'companies')} selected from ${F.int(U.n)} worldwide on value, profitability, balance sheet strength and cash generation${who ? ', ' + who : ''}.`,
        X0, 3.78, 9.8, 0.95, { size: 16, lh: 1.4 });
      if (opt.client) p.text([{ s: 'Prepared for  ', c: TAN }, { s: opt.client, b: true }], X0, 4.85, 10, 0.3, { size: 14 });
      p.line(X0, 5.55, X0 + CW, 5.55, NAVY2, 1);
      [[F.int(U.n), 'Companies screened'], [F.int(N), 'Companies in this report'], [`${us.length} / ${non.length}`, 'US / outside the US'],
       [F.int(sectors.length), pl(sectors.length, 'Sector')], [F.int(ctx.nManagers), 'Marquee investors tracked']]
        .forEach(([v, l], i) => { p.text(v, X0 + i * 2.45, 5.75, 2.35, 0.5, { size: 28, b: true }); p.text(l, X0 + i * 2.45, 6.28, 2.35, 0.3, { size: 12, c: TAN2 }); });
      p.text(`Data as at ${m.asOf}${nLive ? `   |   Deep analysis run ${live.when}` : ''}`, X0, 6.95, 10, 0.25, { size: 10.5, c: TAN2 }); }

    // ---- 3. executive summary
    const mostHeld = held.slice().sort((a, b) => inv(b) - inv(a) || (b.mcap || 0) - (a.mcap || 0));
    const tie = held.filter(r => inv(r) === inv(mostHeld[0])).sort((a, b) => (b.mcap || 0) - (a.mcap || 0));
    const topC = ctries[0], topS = sectors[0];
    const med = k => median(rows.map(r => r[k]));
    { const p = add('Executive summary', 'The report in one page');
      section('Executive summary', 'What was done, what it found and what to watch');
      const mm = U.med, P = [];
      P.push(['What we did. ', `We started with ${F.int(U.n)} companies worldwide and kept those that ${fun.mostly ? 'beat most of' : 'clear'} our tests on price, profitability, balance sheet and cash${fun.best ? `, then took the best ${fun.best} from each market` : ''}. ${F.int(fun.passed)} ${pl(fun.passed, 'company', 'companies')} passed${N < fun.passed ? `, and ${N} of them ${pl(N, 'is', 'are')} covered here` : ''}: ${us.length} in the United States and ${non.length} elsewhere.${nLive ? ` ${nLive === N ? (N === 1 ? 'It' : 'Each one') : `${Cap(nw(nLive))} of them`} then went through our full analysis of accounts, prices and risk.` : ''}`]);
      P.push(['What the list looks like. ', `The typical company here trades at ${F.x(med('pe'))} trailing earnings${ok(mm.pe) ? `, against ${F.x(mm.pe)} for the typical company worldwide` : ''}, and earns ${F.pct(med('roe'))} on equity${ok(mm.roe) ? `, against ${F.pct(mm.roe)}` : ''}. ${topS[0]} is the largest group with ${nw(topS[1])} ${pl(topS[1], 'name')}${sectors[1] ? `, followed by ${sectors[1][0]} with ${nw(sectors[1][1])}` : ''}.`]);
      if (held.length) P.push(['Who owns them. ', `${held.length === N ? (N === 1 ? 'It is' : 'Every one is') : Cap(nw(held.length)) + ' of the ' + N + (held.length === 1 ? ' is' : ' are')} held by at least one marquee investor. ${tie.length > 1 && inv(tie[0]) > 1 ? `${list(tie.slice(0, 4).map(r => r.nm))} are the most widely held, with ${nw(inv(tie[0]))} holders each` : `${mostHeld[0].nm} is the most widely held, with ${nw(inv(mostHeld[0]))} ${pl(inv(mostHeld[0]), 'holder')}${mostHeld[1] ? `, then ${mostHeld[1].nm} with ${nw(inv(mostHeld[1]))}` : ''}`}.`]);
      const best = ranked.filter(r => ok(r.dScore) && !odd(r) && (r.dCov || 0) >= 80).slice(0, 3);
      if (best.length > 1) P.push(['What scores highest. ', `${list(best.map(r => `${r.nm} (${F.int(r.dScore)})`))} have the best MICS scores out of 100. ${best[0].nm} trades at ${F.x(best[0].pe)} earnings${ok(best[0].roe) ? ` and earns ${F.pct(best[0].roe)} on equity` : ok(best[0].roic) ? ` and earns ${F.pct(best[0].roic)} on invested capital` : ''}.`]);
      const fall = rows.filter(r => ok(r.y1) && r.y1 <= -20).sort((a, b) => a.y1 - b.y1);
      P.push(['What to watch. ', `${topC[1] / N >= 0.5 ? `${share(topC[1], N)} of the names are registered in ${country(topC[0])}, so the list leans on one market. ` : ''}${fall.length ? `${Cap(nw(fall.length))} ${pl(fall.length, 'name has', 'names have')} fallen more than 20% in a year, led by ${fall[0].nm} at ${F.sgn(fall[0].y1)}. ` : ''}The screen is a starting point for research. It does not replace it.`]);
      let y = 1.5; const size = 14;
      P.forEach(([h, t]) => { const r = [{ s: h, b: true, c: NAVY }, { s: t }], hh = textH(r, 7.35, size, false, 1.35);
        p.text(r, X0, y, 7.35, hh + 0.02, { size, lh: 1.35 }); y += hh + 0.2; });
      const bx = 8.55, bw = X0 + CW - bx; p.rect(bx, 1.5, bw, 5.15, SAND).rect(bx, 1.5, bw, 0.06, NAVY);
      p.text('AT A GLANCE', bx + 0.3, 1.72, 3, 0.25, { size: 10.5, b: true, c: EYE });
      [[F.int(N), pl(N, 'Company', 'Companies') + ' in this report'], [F.usd(med('mcap')), 'Median market value'],
       [F.x(med('pe')), 'Median price to earnings'], [F.pct(med('roe')), 'Median return on equity'],
       held.length ? [F.int(inv(mostHeld[0])), tie.length > 1 ? 'Most marquee holders of one name' : `Most holders of one name (${mostHeld[0].nm})`] : [F.sgn(med('y1')), 'Median one year return']]
        .forEach(([v, l], i) => { p.text(v, bx + 0.3, 2.02 + i * 0.91, 4, 0.46, { size: 24, b: true, c: NAVY }); p.text(l, bx + 0.3, 2.47 + i * 0.91, bw - 0.5, 0.25, { size: 12 }); }); }

    // ---- 4. every company, ranked
    if (N >= 2) { const per = paged(N, 22), partial = r => ok(r.dScore) && (r.dCov || 0) < 80, note = ranked.some(r => odd(r) || partial(r) || !ok(r.dScore));
      for (let i = 0; i < N; i += per) { const T = ranked.slice(i, i + per), p = add('Ranking', N <= 10 ? `The ${nw(N)} companies, ranked` : `All ${F.int(N)} companies, ranked`, `MICS score out of 100, against each company\u2019s own sector. 50 is a typical company.${N > per ? ` Page ${i / per + 1} of ${Math.ceil(N / per)}.` : ''}`);
        if (!i) section('Ranking', `All ${F.int(N)} companies by score, with the main reason for each`);
        const rowH = fitRow(T.length, 4.5, 0.4);
        p.table([{ h: '', w: 0.4, a: 'right' }, { h: 'Company', w: 2.75 }, { h: 'Sector', w: 1.95 }, { h: 'Country', w: 1.4 }, { h: 'Score', w: 0.65, a: 'right' },
          { h: 'P/E', w: 0.7, a: 'right' }, { h: 'Holders', w: 0.75, a: 'right' }, { h: 'What stands out', w: 3.533 }],
          T.map((r, k) => [String(i + k + 1), { s: label(r) + (odd(r) || partial(r) ? ' *' : ''), b: true }, r.sector, r.ctry || '-', { s: F.int(r.dScore), b: true }, F.x(r.pe), inv(r) ? String(inv(r)) : '-',
            (r.whyList || [])[0] ? r.whyList[0].txt + ', ' + r.whyList[0].where : '-']), X0, 1.72, { rowH, headH: 0.3, size: rowH < 0.26 ? 10 : 11 });
        if (note) p.text('* Read this score with care: a figure looks distorted by one-off items, or less than 80% of the figures were reported.', X0, 6.66, CW, 0.22, { size: 10 }); } }

    // ---- 5. funnel
    { const p = add('Selection', 'From the whole market to this list', null, true);
      section('How the list was chosen', 'The steps, the rules and the numbers left at each one');
      const st = fun.steps.concat(N < fun.passed ? [{ n: N, t: 'Chosen for this report', d: 'From the companies that passed' }] : []);
      const h = Math.min(0.72, 5.3 / st.length), mx = Math.log(st[0].n + 1), wM = 6.6;
      st.forEach((s, i) => { const last = i === st.length - 1, w = Math.max(1.3, wM * Math.pow(Math.log(s.n + 1) / mx, 1.6)), y = 1.5 + i * h;
        p.rect(X0 + (wM - w) / 2, y, w, h - 0.1, last ? TAN : NAVY2);
        p.text(F.int(s.n), X0, y, wM, h - 0.1, { size: 18, b: true, a: 'center', v: 'mid', c: last ? NAVY : WHITE });
        p.text([{ s: s.t, b: true }, { s: '\n' + s.d, c: TAN2 }], X0 + wM + 0.35, y, CW - wM - 0.35, h - 0.1, { size: 12, v: 'mid', min: 9 }); }); }

    // ---- 6. rules
    { const used = m.ruleLabels.filter(l => m.rules.some(r => r.rules[l]));
      const p = add('Selection', fun.mostly ? 'The rules each company was judged on' : 'The rules each company had to clear', opt.ruleNote);
      const fw = 2.1, cw = (CW - fw) / Math.max(1, used.length);
      const inList = new Set(rows.map(r => r.sector)); let R = m.rules.filter(r => inList.has(r.sector)); if (!R.length) R = m.rules;
      if (used.length) p.table([{ h: 'Sector', w: fw }].concat(used.map(l => ({ h: l, w: cw, a: 'center' }))),
        R.map(r => [{ s: r.sector, b: true }].concat(used.map(l => r.rules[l] || '-'))), X0, 1.9, { rowH: 0.36, headH: 0.5, size: used.length > 12 ? 9 : 10, headSize: 9 });
      const y = 1.9 + 0.5 + R.length * 0.36 + 0.2;
      if (y < 6.3) p.bullets(['A dash means the rule is not used for that sector, because the measure does not describe that kind of business well. Debt ratios for a bank are one example.',
        opt.blankNote, opt.aheadNote, 'Investment funds are not screened. A company must report its P/E, its operating margin and its return on capital or equity.'].filter(Boolean), X0, y, CW, { size: 11, h: BOTTOM - y }); }

    // ---- 7. where the list comes from
    { const p = add('Portfolio view', 'Where the list is invested', 'Every company counts equally. These are shares of names, not recommended weights.');
      section('Portfolio view', 'Sectors, countries and how the list compares with the market');
      p.text('By sector', X0, 1.75, 4, 0.3, { size: 14, b: true, c: NAVY });
      bars(p, sectors.map(([k, v]) => [k, v, share(v, N)]), X0, 2.15, 5.0, { lab: 2.05, step: 0.4 });
      p.text('By country of registration', 5.85, 1.75, 4, 0.3, { size: 14, b: true, c: NAVY });
      const c9 = ctries.slice(0, 9), rest = ctries.slice(9).reduce((s, c) => s + c[1], 0);
      bars(p, c9.concat(rest ? [['All others', rest]] : []).map(([k, v]) => [k, v, share(v, N)]), 5.85, 2.15, 3.4, { lab: 1.4, step: 0.4 });
      const M = [['Price to earnings', 'pe', F.x], ['Forward P/E', 'fpe', F.x], ['Return on equity', 'roe', F.pct], ['Return on invested capital', 'roic', F.pct],
        ['Operating margin', 'om', F.pct], ['Free cash flow margin', 'fcfm', F.pct], ['Debt to equity', 'de', F.n2], ['One year return', 'y1', F.sgn]];
      p.text('Typical company', 9.45, 1.75, 3.3, 0.3, { size: 14, b: true, c: NAVY });
      p.table([{ h: 'Median', w: 1.65 }, { h: 'List', w: 0.8, a: 'right' }, { h: 'World', w: 0.833, a: 'right' }],
        M.map(([l, k, f]) => [l, { s: f(med(k)), b: true }, f(U.med[k])]), 9.45, 2.15, { rowH: 0.38, size: 10 });
      p.text(`World is the median of all ${F.int(U.n)} companies in the universe that report the figure and, for P/E, make a profit.`, 9.45, 5.72, 3.28, 0.6, { size: 9.5 }); }

    // ---- 8. marquee investors
    const invs = new Map();
    rows.forEach(r => (r.hs || []).forEach(h => { if (!invs.has(h.name)) invs.set(h.name, []); invs.get(h.name).push({ r, pct: h.pct, act: h.act }); }));
    const chosen = fun.investors.filter(n => invs.has(n));
    const order = [...invs.entries()].sort((a, b) => b[1].length - a[1].length || (b[1].reduce((s, h) => s + (h.pct || 0), 0) - a[1].reduce((s, h) => s + (h.pct || 0), 0)));
    if (invs.size) {
      // chosen investors first; with only a few of them, the page also shows who else owns the same companies
      const first = order.filter(([n]) => chosen.includes(n)), more = order.filter(([n]) => !chosen.includes(n));
      const show = first.concat(more), lim = !first.length ? show.slice(0, 24) : first.length >= 10 ? first : show.slice(0, 11), plus = first.length && lim.length > first.length;
      const none = fun.investors.filter(n => !invs.has(n)).map(n => mgr(n).who); per = paged(lim.length, 12);
      for (let i = 0; i < lim.length; i += per) {
        const p = add('Marquee investors', plus ? 'The chosen investors, and who else owns these companies' : chosen.length ? 'What the chosen investors own from this list' : 'The investors who own the most from this list',
          `${invs.size} of the ${ctx.nManagers} investors we track hold at least one company in this report.${none.length ? ` Of those chosen, ${list(none)} ${none.length === 1 ? 'holds' : 'hold'} none of them.` : ''}${plus ? ' Chosen investors are listed first.' : ''}${lim.length > per ? ` Page ${i / per + 1} of ${Math.ceil(lim.length / per)}.` : ''}`);
        if (!i) section('Marquee investors', 'Who owns these companies and how much it matters to them');
        p.table([{ h: 'Investor', w: 2.55 }, { h: 'Firm', w: 2.55 }, { h: 'Names held', w: 1.0, a: 'right' }, { h: 'Combined share of their portfolio', w: 1.6, a: 'right' }, { h: 'Largest positions from this list, with share of portfolio', w: 4.433 }],
          lim.slice(i, i + per).map(([n, h]) => { const g = mgr(n), s = h.slice().sort((a, b) => (b.pct || 0) - (a.pct || 0));
            return [{ s: g.who, b: true }, g.firm, String(h.length), h.some(x => ok(x.pct)) ? pos(h.reduce((t, x) => t + (x.pct || 0), 0)) : '-',
              s.slice(0, 4).map(x => x.r.sym + (ok(x.pct) ? ' ' + pos(x.pct) : '')).join(',  ') + (s.length > 4 ? `,  and ${s.length - 4} more` : '')]; }),
          X0, 1.78, { rowH: 0.36, headH: 0.5, size: 10.5 }); }

      // depth of ownership
      { const T = mostHeld.slice(0, 24), one = held.filter(r => inv(r) === 1).length, p = add('Marquee investors', 'How widely each company is held', `Number of marquee investors holding each company.${held.length > T.length ? ` The ${T.length} most widely held of ${held.length} are shown.` : ''}`);
        bars(p, T.map(r => [label(r), inv(r)]), X0, 1.85, 7.2, { lab: 2.9, step: fitRow(T.length, 4.95, 0.4) });
        const conv = []; invs.forEach((h, n) => h.forEach(x => { if (ok(x.pct)) conv.push({ n, ...x }); })); conv.sort((a, b) => b.pct - a.pct);
        p.text('The biggest single commitments', 8.3, 1.8, 4.4, 0.3, { size: 14, b: true, c: NAVY });
        p.table([{ h: 'Investor', w: 2.35 }, { h: 'Company', w: 0.95 }, { h: '% of portfolio', w: 1.133, a: 'right' }],
          conv.slice(0, 7).map(x => [mgr(x.n).who, { s: x.r.sym, b: true }, F.pct(x.pct)]), 8.3, 2.2, { rowH: 0.33 });
        p.text(`${tie.length > 1 ? `${Cap(nw(tie.length))} companies share the top spot, with ${nw(inv(T[0]))} ${pl(inv(T[0]), 'holder')} each.` : `${T[0].nm} has the most holders, with ${nw(inv(T[0]))}.`} ${one ? `${Cap(nw(one))} ${pl(one, 'company has', 'companies have')} a single holder, so the ownership signal there rests on one manager\u2019s view. ` : ''}Ownership supports the case for a company. It says nothing about whether the price is right.`,
          8.3, 5.2, 4.43, 1.5, { size: 12, lh: 1.35 }); }

      // matrix
      { const colsI = (first.length >= 8 ? first : show).slice(0, 10).map(([n]) => n);
        const RR = mostHeld, others = r => Math.max(0, inv(r) - (r.hs || []).filter(h => colsI.includes(h.name)).length), per2 = paged(RR.length, 22);
        if (colsI.length > 1 && RR.length > 1) for (let i = 0; i < RR.length; i += per2) {
          const p = add('Marquee investors', 'Who holds what', `Share of each investor\u2019s own portfolio. A darker cell is a larger commitment. An empty cell means no reported holding. The last column counts investors not shown here.${RR.length > per2 ? ` Page ${i / per2 + 1} of ${Math.ceil(RR.length / per2)}.` : ''}`);
          const cw = Math.min(1.1, (CW - 2.9) / (colsI.length + 1));
          // the heading row grows with the longest name, so no name runs out of it
          const hH = Math.max(0.52, ...colsI.map(n => textH(mgr(n).who, cw - 0.14, 9, true) + 0.1));
          p.table([{ h: 'Company', w: 2.9 }].concat(colsI.map(n => ({ h: mgr(n).who, w: cw, a: 'center' })), [{ h: 'Other holders', w: cw, a: 'center' }]),
            RR.slice(i, i + per2).map(r => [{ s: label(r), b: true }].concat(colsI.map(n => { const h = (r.hs || []).find(x => x.name === n); if (!h) return '';
              const v = h.pct || 0; return { s: pos(h.pct), f: v >= 5 ? NAVY : v >= 2 ? TAN : TAN2, c: v >= 5 ? WHITE : INK, b: v >= 5 }; }), [others(r) ? '+' + others(r) : ''])), X0, 1.78, { rowH: fitRow(Math.min(per2, RR.length), 5.02 - hH, 0.295), headH: hH, size: 10, headSize: 9, plain: true }); } }
    }

    // ---- 9. quality against momentum
    { const D = rows.filter(r => ok(r.roe) && ok(r.y1));
      if (D.length >= 4) {
        const p = add('Comparison', 'Profitability against the past year', `Return on equity against one year price return. A larger circle means more marquee holders.${D.length < N ? ` Not shown, as a figure is not reported: ${rows.length - D.length > 6 ? nw(N - D.length) + ' companies' : list(rows.filter(r => !D.includes(r)).map(r => r.sym))}.` : ''}`);
        section('Side by side comparison', 'Profitability, price, cash, ownership and financial strength');
        const q = (a, f) => { a = a.slice().sort((x, y) => x - y); return a[Math.min(a.length - 1, Math.max(0, Math.round(f * (a.length - 1))))]; };
        const xs = D.map(r => r.y1), ys = D.map(r => r.roe), step = v => v > 150 ? 100 : v > 80 ? 50 : v > 40 ? 20 : 10;
        let xa = Math.min(0, q(xs, 0.04)), xb = Math.max(20, q(xs, 0.94)), yb = Math.max(20, q(ys, 0.94)), ya = Math.min(0, q(ys, 0.04));
        const sx = step(xb - xa), sy = step(yb - ya); xa = Math.floor(xa / sx) * sx; xb = Math.ceil(xb / sx) * sx; ya = Math.floor(ya / sy) * sy; yb = Math.ceil(yb / sy) * sy;
        const gx = X0 + 0.65, gy = 2.0, gw = CW - 0.75, gh = 3.98;
        const X = v => gx + gw * (Math.min(xb, Math.max(xa, v)) - xa) / (xb - xa), Y = v => gy + gh * (1 - (Math.min(yb, Math.max(ya, v)) - ya) / (yb - ya));
        for (let v = xa; v <= xb + 1e-6; v += sx) { p.line(X(v), gy, X(v), gy + gh, GRID, 0.75); p.text((v > 0 ? '+' : '') + v + '%', X(v) - 0.4, gy + gh + 0.05, 0.8, 0.2, { size: 10, a: 'center' }); }
        for (let v = ya; v <= yb + 1e-6; v += sy) { p.line(gx, Y(v), gx + gw, Y(v), GRID, 0.75); p.text(v + '%', X0, Y(v) - 0.1, 0.55, 0.2, { size: 10, a: 'right' }); }
        p.text('Return on equity (%), up is more profitable', X0, 1.68, 5, 0.22, { size: 11, b: true }).text('One year price return (%), right is stronger', gx, gy + gh + 0.25, gw, 0.22, { size: 11, b: true, a: 'center' });
        const mx = median(xs), my = median(ys); p.line(X(mx), gy, X(mx), gy + gh, NAVY, 0.75, true).line(gx, Y(my), gx + gw, Y(my), NAVY, 0.75, true);
        const rad = r => 0.075 + 0.035 * Math.sqrt(inv(r)), boxes = D.map(r => [X(r.y1) - rad(r), Y(r.roe) - rad(r), X(r.y1) + rad(r), Y(r.roe) + rad(r)]);
        D.slice().sort((a, b) => inv(b) - inv(a)).forEach(r => p.dot(X(r.y1), Y(r.roe), rad(r), isUS(r) ? NAVY : TAN, 0.88));
        const hit = b => boxes.some(o => b[0] < o[2] && b[2] > o[0] && b[1] < o[3] && b[3] > o[1]); let hidden = 0;
        D.slice().sort((a, b) => inv(b) - inv(a) || (b.dScore || 0) - (a.dScore || 0)).forEach(r => {
          const off = r.y1 > xb || r.y1 < xa ? ' ' + F.sgn(r.y1) : r.roe > yb || r.roe < ya ? ' ROE ' + F.pct(r.roe) : '', t = r.sym + off, w = strW(t, true, 9.5) + 0.05, h = 0.16, cx = X(r.y1), cy = Y(r.roe), R = rad(r);
          for (const [x, y] of [[cx + R + 0.02, cy - h / 2], [cx - R - w - 0.02, cy - h / 2], [cx - w / 2, cy - R - h], [cx - w / 2, cy + R]]) {
            const b = [x, y, x + w, y + h]; if (x < gx || x + w > gx + gw + 0.08 || y < gy - 0.08 || y + h > gy + gh || hit(b)) continue;
            boxes.push(b); p.text(t, x, y, w + 0.05, h, { size: 9.5, b: true, min: 9.5 }); return; }
          hidden++; });
        p.dot(gx + 0.1, 6.62, 0.075, NAVY).text('United States', gx + 0.25, 6.52, 1.2, 0.2, { size: 10.5 }).dot(gx + 1.5, 6.62, 0.075, TAN).text('Outside the US', gx + 1.65, 6.52, 1.3, 0.2, { size: 10.5 });
        p.text(`Dashed lines mark the median of the list. Names beyond the edge carry their value.${hidden ? ` ${Cap(nw(hidden))} ${pl(hidden, 'label')} left off where circles crowd.` : ''}`, gx + 3.1, 6.52, gw - 3.1, 0.2, { size: 10.5, a: 'right' }); } }

    // ---- 10. heatmap and health
    const rank = (k, dir) => { const a = rows.map(r => r[k]).filter(v => ok(v) && (k !== 'pe' || v > 0)).sort((x, y) => x - y);
      return v => !ok(v) || a.length < 3 ? null : (dir > 0 ? a.filter(x => x < v).length : a.filter(x => x > v).length) / (a.length - 1); };
    const shade = q => q === null ? {} : q >= 0.75 ? { f: NAVY, c: WHITE } : q >= 0.5 ? { f: TAN } : q >= 0.25 ? { f: TAN2 } : { f: SAND };
    const PER = paged(N, 22);
    { const H = [['P/E', 'pe', F.x, -1], ['ROE', 'roe', F.pct, 1], ['ROIC', 'roic', F.pct, 1], ['Op. margin', 'om', F.pct, 1], ['FCF margin', 'fcfm', F.pct, 1], ['Holders', '_h', v => v ? String(v) : '-', 1], ['1 year', 'y1', F.sgn, 1], ['Score', 'dScore', F.int, 1]];
      rows.forEach(r => { r._h = inv(r); }); const rk = H.map(h => rank(h[1], h[3]));
      for (let i = 0; i < N; i += PER) { const p = add('Comparison', 'Every company on the same measures', `Shaded within this list: the darkest quarter is the best quarter. For P/E, lower ranks better.${N > PER ? ` Page ${i / PER + 1} of ${Math.ceil(N / PER)}.` : ''}`);
        if (!toc.some(t => t.name.startsWith('Side'))) section('Side by side comparison', 'Profitability, price, cash, ownership and financial strength');
        p.table([{ h: 'Company', w: 3.333 }].concat(H.map(h => ({ h: h[0], w: 1.1, a: 'center' }))),
          ranked.slice(i, i + PER).map(r => [{ s: label(r), b: true }].concat(H.map((h, j) => ({ s: h[2](r[h[1]]), ...shade(rk[j](r[h[1]])) })))), X0, 1.76, { rowH: fitRow(PER, 4.75, 0.29), headH: 0.32, size: 10.5, plain: true }); } }
    { const B = [['Interest cover', 'ic', F.x, 8, 4, 'int_cov_min'], ['Debt / equity', 'de', F.n2, -0.5, -1.5, 'de_max'], ['Current ratio', 'cr', F.n2, 1.5, 1, 'current_ratio_min'], ['FCF margin', 'fcfm', F.pct, 15, 5, 'fcf_margin_min'], ['Altman Z', 'az', F.n2, 3, 1.8, 'altman_min'], ['Piotroski', 'pf', v => ok(v) ? v + ' of 9' : '-', 7, 4, 'piotroski_min'], ['Strength', 'dF', F.int, 65, 45, null]];
      const band = (r, b) => { const v = r[b[1]]; if (!ok(v) || (b[5] && !uses(r, b[5]))) return {}; const s = b[3] < 0 ? (v < 0 ? 0 : v <= -b[3] ? 2 : v <= -b[4] ? 1 : 0) : v >= b[3] ? 2 : v >= b[4] ? 1 : 0;
        return s === 2 ? { f: NAVY, c: WHITE } : s ? { f: TAN2 } : { f: 'F4D9D5' }; };
      const R = ranked.slice().sort((a, b) => (ok(b.dF) ? b.dF : -1) - (ok(a.dF) ? a.dF : -1));
      for (let i = 0; i < N; i += PER) { const p = add('Comparison', 'Financial strength', `Dark is strong, tan is adequate, red is one to check. An unshaded figure is not used to judge that kind of business.${N > PER ? ` Page ${i / PER + 1} of ${Math.ceil(N / PER)}.` : ''}`);
        p.table([{ h: 'Company', w: 3.383 }].concat(B.map(b => ({ h: b[0], w: 1.25, a: 'center' }))),
          R.slice(i, i + PER).map(r => [{ s: label(r), b: true }].concat(B.map(b => ({ s: b[2](r[b[1]]), ...band(r, b) })))), X0, 1.76, { rowH: fitRow(PER, 4.48, 0.28), headH: 0.32, size: 10.5, plain: true });
        p.text('Strong and adequate levels: interest cover 8x and 4x, debt to equity 0.5 and 1.5, current ratio 1.5 and 1.0, free cash flow margin 15% and 5%, Altman Z 3.0 and 1.8, Piotroski 7 and 4, strength score 65 and 45.', X0, 6.62, CW, 0.3, { size: 9.5 }); } }

    // ---- 11. cash and price
    { const f = rows.filter(r => ok(r.fcfm) && uses(r, 'fcf_margin_min') && !(r.checks || []).some(c => /free cash/i.test(c)))  .sort((a, b) => b.fcfm - a.fcfm).slice(0, 24), y = rows.filter(r => ok(r.y1)).sort((a, b) => b.y1 - a.y1);
      if (y.length >= 3) { const p = add('Comparison', f.length >= 3 ? 'Cash generation and price moves' : 'Price moves');
        if (f.length >= 3) { p.text('Free cash flow as a share of sales', X0, 1.42, 5.8, 0.3, { size: 14, b: true, c: NAVY });
          bars(p, f.map(r => [label(r), Math.max(0, r.fcfm), F.pct(r.fcfm)]), X0, 1.85, 5.8, { lab: 2.55, step: fitRow(f.length, 4.6, 0.38) }); }
        const S = y.length <= 24 ? y : y.slice(0, 12).concat(y.slice(-12)), st = fitRow(S.length, 4.6, 0.38), sz = st < 0.24 ? 10 : 11, bx = f.length >= 3 ? 6.9 : X0, bw = X0 + CW - bx, mxv = Math.max(...S.map(r => Math.abs(r.y1)), 1), neg = S.some(r => r.y1 < 0), lab = 2.55, z = bx + lab + (neg ? (bw - lab) / 2 : 0.05), half = (neg ? (bw - lab) / 2 : bw - lab) - 0.75;
        p.text(y.length <= 24 ? 'One year price return' : 'One year price return: twelve best and twelve weakest', bx, 1.42, bw, 0.3, { size: 14, b: true, c: NAVY });
        S.forEach((r, i) => { const yy = 1.85 + i * st, h = st * (st < 0.3 ? 0.74 : 0.62), w = half * Math.abs(r.y1) / mxv; p.text(cut(label(r), lab - 0.1, sz), bx, yy, lab - 0.1, h, { size: sz, a: 'right', v: 'mid' });
          p.rect(r.y1 >= 0 ? z : z - w, yy, w, h, r.y1 >= 0 ? NAVY : TAN); p.text(F.sgn(r.y1), r.y1 >= 0 ? z + w + 0.07 : z - w - 0.77, yy, 0.7, h, { size: sz, b: true, v: 'mid', a: r.y1 >= 0 ? 'left' : 'right' }); });
        p.line(z, 1.8, z, 1.85 + S.length * st, NAVY, 0.75);
        p.text('Free cash flow leaves out companies where the measure does not apply, such as banks and insurers. Price returns are in local currency and exclude dividends.', X0, 6.58, CW, 0.25, { size: 10.5 }); } }

    // ---- 12. the companies, US then the rest
    const read = L => { const a = [], pe = L.filter(r => ok(r.pe) && r.pe > 0 && !odd(r)).sort((x, y) => x.pe - y.pe), q = L.filter(r => ok(r.roe) && !odd(r)).sort((x, y) => y.roe - x.roe), y = L.filter(r => ok(r.y1)).sort((p1, p2) => p2.y1 - p1.y1);
      if (pe.length > 1) a.push(`${pe[0].nm} has the lowest price to earnings ratio at ${F.x(pe[0].pe)}. The middle of the group is ${F.x(median(pe.map(r => r.pe)))}.`);
      if (q.length > 1) a.push(`${q[0].nm} earns the most on its equity at ${F.pct(q[0].roe)}${q[0].pe ? `, and trades at ${F.x(q[0].pe)} earnings` : ''}.`);
      if (y.length > 1) a.push(`Over one year, ${y[0].nm} did best at ${F.sgn(y[0].y1)} and ${y[y.length - 1].nm} did worst at ${F.sgn(y[y.length - 1].y1)}.`);
      return a; };
    const market = (L, eyebrow, title, note, groupOf, orderG, mid) => {
      if (!L.length) return;
      divider(eyebrow, title, note, [[F.int(L.length), pl(L.length, 'company', 'companies')], [F.int(by(L, r => r.sector).length), pl(by(L, r => r.sector).length, 'sector')], [F.int(L.filter(r => r.mq).length), 'held by marquee investors']]);
      section(title, `${F.int(L.length)} ${pl(L.length, 'company', 'companies')} with their key figures`);
      const lines = []; orderG.forEach(g => { const S = L.filter(r => groupOf(r) === g).sort((a, b) => (b.mcap || 0) - (a.mcap || 0)); if (S.length) { lines.push({ band: g, n: S.length }); S.forEach(r => lines.push(r)); } });
      const per = lines.length <= 18 ? 18 : paged(lines.length + 2, 18), chunks = []; let c = [], g = null;
      lines.forEach((l, i) => { if (l.band) g = l; if (c.length >= per || (l.band && c.length >= per - 1)) { chunks.push(c); c = l.band ? [] : [{ band: g.band + ', continued' }]; } c.push(l); }); chunks.push(c);
      chunks.forEach((ch, i) => { const p = add(eyebrow, title, chunks.length > 1 ? `Largest first within each group. Page ${i + 1} of ${chunks.length}.` : 'Largest first within each group.');
        const cols = [{ h: 'Ticker', w: 0.85 }, { h: 'Company', w: 2.35 }, ...mid.map(x => ({ h: x[0], w: x[2] })), { h: 'Mkt value', w: 0.85, a: 'right' }, { h: 'P/E', w: 0.65, a: 'right' }, { h: 'ROE', w: 0.7, a: 'right' }, { h: 'ROIC', w: 0.7, a: 'right' }, { h: 'Net mgn', w: 0.75, a: 'right' }, { h: 'FCF mgn', w: 0.75, a: 'right' }, { h: '1 year', w: 0.8, a: 'right' }, { h: 'Holders', w: 0.7, a: 'right' }, { h: 'Score', w: 0.6, a: 'right' }];
        const used = cols.reduce((s, x) => s + x.w, 0); cols[1].w += CW - used;
        const end = p.table(cols, ch.map(r => r.band ? { band: r.band } : [{ s: r.sym, b: true }, r.nm + (odd(r) ? ' *' : ''), ...mid.map(x => x[1](r)), F.usd(r.mcap), F.x(r.pe), F.pct(r.roe), F.pct(r.roic), F.pct(r.nm_), F.pct(r.fcfm), { s: F.sgn(r.y1), c: ok(r.y1) ? (r.y1 < 0 ? DOWN : UP) : INK, b: true }, inv(r) ? String(inv(r)) : '-', { s: F.int(r.dScore), b: true }]), X0, 1.76, { rowH: chunks.length === 1 ? fitRow(ch.length, ch.some(r => !r.band && odd(r)) ? 3.68 : 3.92, 0.27) : 0.255, headH: 0.32, size: 10 });
        let y = end + 0.18; const star = ch.some(r => !r.band && odd(r));
        if (i === chunks.length - 1 && BOTTOM - y > 0.55) { p.text('Our read', X0, y, 1.2, 0.25, { size: 13, b: true, c: NAVY }); p.bullets(read(L), X0 + 1.25, y + 0.02, CW - 1.25, { size: 11.5, h: BOTTOM - y - (star ? 0.25 : 0), gap: 0.05 }); }
        if (star) p.text('* A reported figure looks distorted by one-off or investment items. See the company page.', X0, 6.68, CW, 0.22, { size: 9.5 }); }); };
    rows.forEach(r => { r.nm_ = r.nmPct; });
    const hasIndustry = r => r.ind || '-';
    market(us, 'United States', 'US companies', 'Companies registered in the United States, grouped by sector.', r => r.sector, m.sectorOrder, [['Industry', hasIndustry, 2.0]]);
    market(non, 'Outside the United States', 'International companies', 'Companies registered outside the United States, grouped by region. Many of them also trade in New York.', region,
      ['Europe', 'Americas outside the US', 'Asia Pacific', 'Middle East and Africa', 'Registered offshore', 'Other markets'], [['Country', r => r.ctry || '-', 1.15], ['Sector', r => r.sector.replace('Information Technology', 'Technology').replace('Communication Services', 'Communication').replace('Consumer Discretionary', 'Cons. Discretionary'), 1.3]]);

    // ---- 13. one page of research per company
    if (opt.profiles) {
      divider('Company research', 'One page on each company', nLive ? 'The case for each company on one page: score, value, peers and owners, with its annual accounts, price record and the checks on its numbers. Highest score first.'
        : 'What the business is worth and earns, why it passed, what to watch, how it compares with its peers, how the price has moved and who owns it. Highest score first.', nLive ? [[F.int(N), pl(N, 'company', 'companies')], [F.int(nLive), 'with the full analysis']] : [[F.int(N), pl(N, 'company page')]]);
      section('Company research', `One page on each of the ${N} ${pl(N, 'company', 'companies')}`);
      ranked.forEach(r => { r.page = pages.length + 1; (r.deep ? fullPage : profile)(r); });
    }
    function soften(c) { // the data checks, worded for a reader who is not running the screen
      const a = c.match(/^(.*) of (-?\d+)% is not plausible/); if (a) return `${a[1]} of ${a[2]}% probably includes one-off or investment items, so check the accounts`;
      if (/^A P\/E of/.test(c)) return c.replace('usually means', 'usually reflects'); return c; }
    function caseFor(r) {
      const fin = !uses(r, 'roic_min'), im = r.imed || {}, sm = r.med || {}, h = r.hs || [], n = inv(r);
      // the case in words
      const k = fin ? 'roe' : 'roic', kn = fin ? 'equity' : 'invested capital', bits = [], useI = ok(im.pe) && r.ind;
      const peer = useI ? im : sm, pn = useI ? 'industry' : 'sector';
      const nmS = r.nm;
      bits.push(r.ind ? `${nmS} operates in the ${(/^[A-Z][a-z]/.test(r.ind) ? r.ind.toLowerCase() : r.ind).replace(/\//g, ', ').replace(/: (.*)$/, ' ($1)')} industry and is registered in ${country(r.ctry)}.` : `${nmS} is registered in ${country(r.ctry)}.`);
      if (ok(r.pe) && r.pe > 0) bits.push(`The shares trade at ${F.x(r.pe)} trailing earnings${ok(peer.pe) ? `, ${r.pe < peer.pe * 0.97 ? 'below' : r.pe > peer.pe * 1.03 ? 'above' : 'in line with'} the ${pn} median of ${F.x(peer.pe)}` : ''}${ok(r.fpe) && r.fpe > 0 ? `, and at ${F.x(r.fpe)} expected earnings` : ''}.${r.pn ? ` The second figure is the fairer one, because ${r.pn.gain ? 'past profit looks lifted by a one-off gain' : 'profit is expected to fall'}.` : ''}`);
      if (ok(r[k])) bits.push(`It earns ${F.pct(r[k])} on ${kn}${ok(peer[k]) ? `, against ${F.pct(peer[k])} for the ${pn} median` : ''}.`);
      const h0 = h[0]; if (n) bits.push(`${Cap(nw(n))} marquee ${pl(n, 'investor holds', 'investors hold')} it${h0 && ok(h0.pct) && h0.pct >= 0.05 ? (n === 1 ? ': ' : '. The largest commitment is ') + `${mgr(h0.name).who}, at ${F.pct(h0.pct)} of the portfolio` : ''}.`);
      if (ok(r.y1)) bits.push(`The price is ${r.y1 >= 0 ? 'up' : 'down'} ${F.pct(Math.abs(r.y1))} over one year.`);
      return bits;
    }
    function reasons(r) {
      const txt = s => String(s).replace(/ since (\d+) days ago/, (_, d) => ` for ${F.int(+d)} days`).replace(/superinvestors? tracked on Dataroma/, x => x.startsWith('superinvestors') ? 'marquee investors' : 'marquee investor').replace(/\.$/, '') + '.';
      const why = (r.whyList || []).filter(x => !(r.pn && (/^P\/E/.test(x.txt) || r.pn.gain && /^(Net margin|ROA|ROE)/.test(x.txt)))).map(x => txt(x.txt + ', ' + x.where)); (r.dLifts || []).forEach(l => { const w = l.split(' of ')[0].toLowerCase();
        const same = SAME[w];
        if (!same || !why.some(z => z.startsWith(same))) why.push(txt(l)); });
      const cl = String(r.closeTxt || '').match(/^(.*?) \((?:industry )?bar (.*?)\)/), watch = (r.checks || []).map(c => txt(soften(c))).concat((r.dFlags || []).map(txt), (r.dDrags || []).filter(d => !/no clear trend/.test(d)).map(txt));
      if ((r.missed || []).length) watch.unshift(`Misses ${nw(r.missed.length)} of its ${r.judged} rules: ${r.missed.join('; ')}.${r.gaps ? ` Also ${r.gaps}.` : ''}`);
      else if (r.gaps) watch.unshift(`${Cap(r.gaps)}.`);
      else if (cl) watch.push(`Least room to spare: ${cl[1]}, where the rule is ${cl[2]}.`); if ((r.dDrags || []).some(d => /no clear trend/.test(d))) watch.push('The price sits between its averages, with no clear trend.');
      (r.good || []).forEach(x => why.push(txt(x))); if (r.aheadAt) watch.unshift(`Outlook checked on ${new Date(r.aheadAt + 'T12:00:00').toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' })}. ${(r.warn || []).length ? r.warn.map(txt).join(' ') : 'No warning in the sources checked.'}`);
      if (r.pn && r.pn.txt) watch.unshift(txt(r.pn.txt));
      return { why, watch };
    }
    function profile(r) {
      const im = r.imed || {}, sm = r.med || {}, h = r.hs || [], n = inv(r), useI = ok(im.pe) && r.ind;
      const p = add(`${r.sector}   |   ${r.ctry || ''}`, String(r.name || r.sym).replace(/\s+Units? Cons\b.*$/i, ''));
      const facts = [['Ticker', r.sym], ['Industry', r.ind || '-'], ['Market value', mktVal(r)], ['Price', ok(r.px) ? grp(r.px, 2) + ' ' + (r.ccy || '') : '-'], ['Marquee holders', n ? String(n) : 'None']];
      p.text(facts.flatMap(([k, v], i) => [{ s: (i ? '      ' : '') + k + '  ' }, { s: v, b: true }]), X0, 1.34, 9.9, 0.25, { size: 11.5 });
      if (r.link) p.text('Open the live analysis', X0 + CW - 2, 1.34, 2, 0.25, { size: 11, a: 'right', b: true, c: NAVY2, link: r.link });
      const bits = caseFor(r);
      p.text(bits.join(' '), X0, 1.72, CW, 0.78, { size: 12.5, lh: 1.3, min: 10.5 });
      // score
      const y1 = 2.68; p.rect(X0, y1, 3.35, 0.78, NAVY);
      p.text(ok(r.dScore) ? F.int(r.dScore) : 'n/a', X0 + 0.2, y1, 1.0, 0.78, { size: 30, b: true, c: WHITE, v: 'mid' });
      p.text([{ s: 'MICS score', b: true }, { s: ok(r.dScore) ? '\nout of 100' + (opt.opinion && r.dOp ? `   |   ${r.dOp}` : '') + (ok(r.dCov) && r.dCov < 80 ? `, ${r.dCov}% of data` : '') + (live && !r.deep ? ', screener data only' : '') : '\nNot scored' }], X0 + 1.2, y1, 2.1, 0.78, { size: 11.5, c: WHITE, v: 'mid' });
      [['Quality', r.dQ], ['Strength', r.dF], ['Valuation', r.dV], ['Momentum', r.dM], ['Signals', r.dG]].forEach(([l, v], i) => { const y = y1 + 0.9 + i * 0.235;
        p.text(l, X0, y, 0.95, 0.2, { size: 10.5, v: 'mid' }).rect(X0 + 1.0, y + 0.03, 1.85, 0.14, GRID); if (ok(v)) p.rect(X0 + 1.0, y + 0.03, 1.85 * Math.max(0, Math.min(100, v)) / 100, 0.14, v >= 65 ? NAVY : v >= 45 ? TAN : DOWN);
        p.text(ok(v) ? F.int(v) : 'n/a', X0 + 2.9, y, 0.45, 0.2, { size: 10.5, b: true, a: 'right', v: 'mid' }); });
      const head = (t, x) => { p.text(t, x, y1, 4, 0.27, { size: 13.5, b: true, c: NAVY }); p.rect(x, y1 + 0.29, 0.55, 0.03, TAN); };
      const { why, watch } = reasons(r);
      head('Why it passed', 4.3); p.bullets(why, 4.3, y1 + 0.42, 4.05, { size: 11, h: 1.68 });
      head('What to watch', 8.68); p.bullets(watch.length ? watch : ['Nothing stands out in the figures we track.'], 8.68, y1 + 0.42, 4.05, { size: 11, h: 1.68, dot: DOWN });
      // peers
      const all = [['P/E', 'pe', F.x, 'pe_max', -1], ['ROIC', 'roic', F.pct, 'roic_min', 1], ['ROE', 'roe', F.pct, 'roe_min', 1], ['ROA', 'roa', F.pct, 'roa_min', 1], ['Gross mgn', 'gm', F.pct, 'gross_margin_min', 1], ['Op. mgn', 'om', F.pct, 'op_margin_min', 1], ['Net mgn', 'nm', F.pct, 'net_margin_min', 1], ['FCF mgn', 'fcfm', F.pct, 'fcf_margin_min', 1], ['Debt/eq.', 'de', F.n2, 'de_max', -1], ['Altman Z', 'az', F.n2, 'altman_min', 1]].filter(c => uses(r, c[3]));
      const val = c => c[1] === 'nm' ? r.nmPct : r[c[1]], y2 = 4.95, wL = 7.75, cw = (wL - 1.75) / all.length;
      const col = c => { const v = val(c); if (!ok(v)) return INK; const t = [im[c[1]], sm[c[1]]].filter(ok).map(x => c[4] < 0 ? v > 0 && v <= x : v >= x); return !t.length ? INK : t.every(Boolean) ? UP : t.some(Boolean) ? INK : DOWN; };
      p.text('Against its peers', X0, y2, 3, 0.25, { size: 13.5, b: true, c: NAVY }).text('Green beats both medians, red trails both', X0 + 3.75, y2 + 0.04, 4, 0.2, { size: 9.5, a: 'right' });
      p.table([{ h: '', w: 1.75 }].concat(all.map(c => ({ h: c[0], w: cw, a: 'right' }))), [[{ s: r.nm, b: true }].concat(all.map(c => ({ s: c[2](val(c)), b: true, c: col(c) }))),
        ...(useI ? [[`Industry median${r.indN ? ` (${F.int(r.indN)})` : ''}`].concat(all.map(c => c[2](im[c[1]])))] : []), ['Sector median'].concat(all.map(c => c[2](sm[c[1]])))], X0, y2 + 0.3, { rowH: 0.24, headH: 0.36, size: 9.5, headSize: 9.5 });
      const vs = (a, b) => ok(a) && ok(b) && b > 0 ? F.sgn((a / b - 1) * 100) : '-', T = [['1 month', F.sgn(r.m1)], ['3 months', F.sgn(r.m3)], ['6 months', F.sgn(r.m6)], ['This year', F.sgn(r.ytd)], ['1 year', F.sgn(r.y1)], ['5 yr, a year', F.sgn(r.cagr)], ['vs 50 day', vs(r.px, r.e50)], ['vs 200 day', vs(r.px, r.e200)], ['vs high', vs(r.px, r.h52)], ['RSI', F.int(r.rsi)]];
      p.table(T.map(t => ({ h: t[0], w: wL / T.length, a: 'center' })), [T.map(t => ({ s: t[1], b: true, c: /^-\d/.test(t[1]) ? DOWN : INK }))], X0, y2 + 1.44, { rowH: 0.25, headH: 0.25, size: 9.5, headSize: 9.5 });
      // holders
      const xh = 8.68; p.text('Who owns it', xh, y2, 3, 0.25, { size: 13.5, b: true, c: NAVY });
      if (h.length) { const lim = h.length > 5 ? 4 : 5; p.table([{ h: 'Marquee investor', w: 2.2 }, { h: '% of portfolio', w: 0.92, a: 'right' }, { h: 'Latest move', w: 0.933 }], h.slice(0, lim).map(x => [{ s: mgr(x.name).who, b: true }, ok(x.pct) ? pos(x.pct) : '-', move(x.act)]), xh, y2 + 0.3, { rowH: 0.25, headH: 0.25, size: 9.5, headSize: 9.5 });
        if (n > lim) p.text(`And ${nw(n - Math.min(lim, h.length))} more.`, xh, y2 + 0.3 + 0.25 * (lim + 1) + 0.05, 4, 0.2, { size: 10 }); }
      else p.text(n ? 'Held, but the names of the holders are not available.' : 'No marquee investor we track reports a holding.', xh, y2 + 0.32, 4, 0.4, { size: 11 });
    }
    // one page with everything, when the live deep analysis has been run
    function fullPage(r) {
      const D = r.deep, im = r.imed || {}, sm = r.med || {}, n = inv(r), useI = ok(im.pe) && r.ind, p = add(`${r.sector}   |   ${r.ctry || ''}`, String(r.name || r.sym).replace(/\s+Units? Cons\b.*$/i, ''));
      const day = t => new Date(t + 'T12:00:00').toLocaleDateString('en-GB', { day: 'numeric', month: 'short' }), L = D.last;
      const facts = [['Ticker', r.sym], ['Industry', cut(r.ind || '-', 2.1, 11)], ['Market value', mktVal(r)], L ? ['Close ' + day(L.date), `${grp(L.close, 2)} ${L.ccy || ''}`] : ['Price', ok(r.px) ? grp(r.px, 2) + ' ' + (r.ccy || '') : '-'], ['Marquee holders', n ? String(n) : 'None'], ['Analysed', D.when]];
      p.text(facts.flatMap(([k, v], i) => [{ s: (i ? '     ' : '') + k + '  ' }, { s: v, b: true }]), X0, 1.33, 10.6, 0.22, { size: 11, min: 9.5 });
      if (r.link) p.text('Open the live analysis', X0 + CW - 1.5, 1.33, 1.5, 0.22, { size: 10.5, a: 'right', b: true, c: NAVY2, link: r.link });
      // the case, with the owners named here because there is no holder table on this page
      const own = (r.hs || []).filter(h => ok(h.pct) && h.pct >= 0.05).slice(0, 3).map((h, i) => `${mgr(h.name).who} (${F.pct(h.pct)}${i ? '' : ' of portfolio'})`);
      const bits = caseFor(r).filter(b => !/marquee invest|over one year\.$/.test(b)); if (n) bits.push(`${Cap(nw(n))} marquee ${pl(n, 'investor holds', 'investors hold')} it${own.length ? `${n === 1 ? ': ' : ', led by '}${list(own)}` : ''}.`);
      p.text(bits.join(' '), X0, 1.63, CW, 0.62, { size: 11.5, lh: 1.25, min: 9.5 });
      const h = (t, x, y) => p.text(t, x, y, 4.5, 0.25, { size: 12.5, b: true, c: NAVY }), gone = (t, x, y, w) => p.text(t, x, y, w, 0.5, { size: 10.5 }), S = { rowH: 0.205, headH: 0.23, size: 9.5, headSize: 9.5 };
      // row one: score, reasons, chart
      const y1 = 2.38; p.rect(X0, y1, 2.55, 0.6, NAVY).text(ok(r.dScore) ? F.int(r.dScore) : 'n/a', X0 + 0.15, y1, 0.8, 0.6, { size: 25, b: true, c: WHITE, v: 'mid' });
      p.text([{ s: 'MICS score', b: true }, { s: ok(r.dScore) ? '\nout of 100' + (opt.opinion && r.dOp ? `  |  ${r.dOp}` : '') + (ok(r.dCov) && r.dCov < 80 ? `, ${r.dCov}% of data` : '') : '\nNot scored' }], X0 + 0.92, y1, 1.6, 0.6, { size: 10.5, c: WHITE, v: 'mid', min: 9 });
      [['Quality', r.dQ], ['Strength', r.dF], ['Valuation', r.dV], ['Momentum', r.dM], ['Signals', r.dG]].forEach(([l, v], i) => { const y = y1 + 0.7 + i * 0.215;
        p.text(l, X0, y, 0.85, 0.18, { size: 10, v: 'mid' }).rect(X0 + 0.87, y + 0.03, 1.3, 0.12, GRID); if (ok(v)) p.rect(X0 + 0.87, y + 0.03, 1.3 * Math.max(0, Math.min(100, v)) / 100, 0.12, v >= 65 ? NAVY : v >= 45 ? TAN : DOWN);
        p.text(ok(v) ? F.int(v) : 'n/a', X0 + 2.15, y, 0.4, 0.18, { size: 10, b: true, a: 'right', v: 'mid' }); });
      const { why, watch } = reasons(r), xW = 3.45, xC = 6.35, wB = 2.65;
      h('Why it passed', xW, y1 - 0.03); p.rect(xW, y1 + 0.24, 0.5, 0.025, TAN); p.bullets(why.slice(0, 4), xW, y1 + 0.33, wB, { size: 10, h: 1.45, gap: 0.05 });
      h('What to watch', xC, y1 - 0.03); p.rect(xC, y1 + 0.24, 0.5, 0.025, TAN); p.bullets(watch.length ? watch.slice(0, 4) : ['Nothing stands out in the figures we track.'], xC, y1 + 0.33, wB, { size: 10, h: 1.45, gap: 0.05, dot: DOWN });
      const xG = 9.25, wG = X0 + CW - xG; h('Five years against the S&P 500', xG, y1 - 0.03);
      if (D.chart && D.chart.dates.length > 10) { const s = [{ n: r.nm, v: D.chart.stock, c: NAVY }]; if (D.chart.bench) s.push({ n: 'S&P 500', v: D.chart.bench, c: TAN });
        p.chart(xG, y1 + 0.22, wG, 1.4, D.chart.dates, s); p.dot(xG + 0.1, y1 + 1.73, 0.045, NAVY).text(cut(r.nm, 1.3, 9.5), xG + 0.2, y1 + 1.64, 1.4, 0.18, { size: 9.5 }); if (s[1]) p.dot(xG + 1.65, y1 + 1.73, 0.045, TAN).text('S&P 500', xG + 1.75, y1 + 1.64, 0.7, 0.18, { size: 9.5 });
        p.text('Start = 100', xG + 2.5, y1 + 1.64, wG - 2.5, 0.18, { size: 9.5, a: 'right' }); }
      else gone('Yahoo did not return a price history.', xG, y1 + 0.35, wG);
      // row two, left: accounts
      const y2 = 4.36, yT = y2 + 0.27, Y = (D.years || []).slice(-5), fin = !uses(r, 'fcf_margin_min'), mx = Math.max(...Y.flatMap(y => [y.revenue, y.net_income].filter(ok).map(Math.abs)), 0), [u, un] = mx >= 1e9 ? [1e9, 'bn'] : [1e6, 'm'];
      const money = v => ok(v) ? grp(v / u, Math.abs(v / u) >= 100 ? 0 : 1) : '-', part = (a, b) => ok(a) && ok(b) && b > 0 ? F.pct(100 * a / b) : '-', wA = 5.6;
      h(`Annual accounts${Y.length ? `, ${D.ccy ? D.ccy + ' ' + un : un + ', reporting currency'}` : ''}`, X0, y2);
      if (Y.length) { const w0 = 1.6, cw = (wA - w0) / Y.length, row = (t, f, o) => [{ s: t, b: !!o }].concat(Y.map((y, i) => ({ s: f(y, i), b: !!o })));
        const T = [row('Revenue', y => money(y.revenue), 1), row('Revenue growth', (y, i) => i && ok(y.revenue) && ok(Y[i - 1].revenue) && Y[i - 1].revenue > 0 ? F.sgn(100 * (y.revenue / Y[i - 1].revenue - 1)) : '-')];
        if (!fin) T.push(row('Operating margin', y => part(y.op_income, y.revenue)));
        T.push(row('Net profit', y => money(y.net_income), 1)); if (fin) T.push(row('Net margin', y => part(y.net_income, y.revenue)));
        T.push(row('Return on equity', y => F.pct(y.roe))); if (!fin) T.push(row('Free cash flow', y => money(y.fcf), 1), row('Cash flow / profit', y => ok(y.cfo) && ok(y.net_income) && y.net_income > 0 ? F.n2(y.cfo / y.net_income) + 'x' : '-'));
        p.table([{ h: 'Year to', w: w0 }].concat(Y.map(y => ({ h: y.label, w: cw, a: 'right' }))), T, X0, yT, S); }
      else gone('Yahoo did not return annual accounts.', X0, yT + 0.05, wA);
      // row two, right: peers, then price and risk
      const xR = 6.5, wR = X0 + CW - xR, val = c => c[1] === 'nm' ? r.nmPct : r[c[1]];
      const cols = [['P/E', 'pe', F.x, 'pe_max', -1], ['ROIC', 'roic', F.pct, 'roic_min', 1], ['ROE', 'roe', F.pct, 'roe_min', 1], ['ROA', 'roa', F.pct, 'roa_min', 1], ['Op. mgn', 'om', F.pct, 'op_margin_min', 1], ['Net mgn', 'nm', F.pct, 'net_margin_min', 1], ['FCF mgn', 'fcfm', F.pct, 'fcf_margin_min', 1], ['Debt/eq.', 'de', F.n2, 'de_max', -1]].filter(c => uses(r, c[3])).filter((c, i, a) => c[0] !== 'ROA' || a.length < 8);
      const col = c => { const v = val(c); if (!ok(v)) return INK; const t = [im[c[1]], sm[c[1]]].filter(ok).map(x => c[4] < 0 ? v > 0 && v <= x : v >= x); return !t.length ? INK : t.every(Boolean) ? UP : t.some(Boolean) ? INK : DOWN; };
      h('Against its peers', xR, y2); p.text('Green beats both medians, red trails both', xR + 2.7, y2 + 0.06, wR - 2.7, 0.18, { size: 9.5, a: 'right' });
      const w1 = 1.55, end = p.table([{ h: '', w: w1 }].concat(cols.map(c => ({ h: c[0], w: (wR - w1) / cols.length, a: 'right' }))), [[{ s: r.nm, b: true }].concat(cols.map(c => ({ s: c[2](val(c)), b: true, c: col(c) }))),
        ...(useI ? [['Industry median'].concat(cols.map(c => c[2](im[c[1]])))] : []), ['Sector median'].concat(cols.map(c => c[2](sm[c[1]])))], xR, yT, S);
      const W = (D.windows || []).filter(w => ['1Y', '5Y'].includes(w.label)); if (!W.some(w => w.label === '5Y')) W.push(...(D.windows || []).filter(w => w.label === '2Y'));
      const y3 = yT + 0.23 + 3 * 0.205 + 0.13;
      if (W.length) p.table([{ h: 'Price and risk', w: w1 }].concat(['Change', 'S&P 500', 'Volatility', 'Worst fall', 'Low in', 'Beta'].map(t => ({ h: t, w: (wR - w1) / 6, a: 'right' }))), W.slice(0, 2).map(w => [{ s: { '1Y': '1 year', '2Y': '2 years', '5Y': '5 years' }[w.label], b: true }, { s: F.sgn(w.change), b: true, c: ok(w.change) ? (w.change < 0 ? DOWN : UP) : INK }, F.sgn(w.bench), F.pct(w.vol), { s: F.pct(w.fall), c: DOWN }, w.low || '-', F.n2(w.beta)]), xR, y3, S);
      else gone('There is not enough price history to measure risk.', xR, y3 + 0.05, wR);
      // the checks, as one strip
      const bad = t => /flagged|distress|high|weak|ahead of cash|thin/i.test(t), C = (D.checks || []).filter(c => c[1] !== '-').slice(0, 6), y4 = 6.42, NAME = { 'Ohlson distress probability': 'Distress risk (Ohlson)' };
      if (C.length) p.table([{ h: 'Accounting checks', w: 1.6 }].concat(C.map(c => ({ h: NAME[c[0]] || c[0], w: (CW - 1.6) / C.length, a: 'center' }))), [[{ s: 'Result', b: true }].concat(C.map(c => ({ s: `${c[1]}, ${c[2].charAt(0).toLowerCase() + c[2].slice(1)}`, b: bad(c[2]), c: bad(c[2]) ? DOWN : INK })))], X0, y4, S);
      else gone('The accounting checks need annual accounts, which Yahoo did not return.', X0, y4 + 0.05, CW);
    }
    function plainNum(t) { return t.replace(/\u2212/g, '-'); }
    function move(a) { a = String(a || '').split('/')[0].trim(); if (!a) return 'No change'; if (/^Buy/i.test(a)) return 'New position'; const x = a.match(/(Add|Reduce) ([\d.,]+)%/i); if (!x) return a;
      const v = parseFloat(x[2].replace(/,/g, '')); return v < 0.05 ? 'No change' : (x[1].toLowerCase() === 'add' ? 'Added ' : 'Cut ') + (v >= 10 ? Math.round(v) : v.toFixed(1)) + '%'; }

    // ---- 14. risks, from the list itself
    { const R = [], lv = v => v ? 2 : 1, names = (L, f) => list(L.slice(0, 3).map(f));
      R.push([lv(topC[1] / N >= 0.6), 'Country concentration', `${share(topC[1], N)} of the names are registered in ${country(topC[0])}. ${ctries.length > 1 ? `The other ${N - topC[1]} are spread over ${nw(ctries.length - 1)} ${pl(ctries.length - 1, 'country', 'countries')}.` : 'There is no country diversification.'}`]);
      const cyc = rows.filter(r => ['Energy', 'Materials', 'Industrials', 'Consumer Discretionary'].includes(r.sector));
      if (cyc.length) R.push([lv(cyc.length / N >= 0.45), 'Economic cycle', `${share(cyc.length, N)} of the names are in energy, materials, industrials or consumer discretionary. Their profits move with commodity prices, freight rates and spending, and today\u2019s low multiples can sit on peak earnings.`]);
      const dn = rows.filter(r => ok(r.y1) && r.y1 <= -20).sort((a, b) => a.y1 - b.y1);
      const hot = rows.filter(r => ok(r.y1) && r.y1 >= 50);
      R.push([lv(dn.length / N >= 0.25), 'Falling prices', dn.length ? `${Cap(nw(dn.length))} ${pl(dn.length, 'name has', 'names have')} lost more than 20% in a year: ${names(dn, r => `${r.nm} (${F.sgn(r.y1)})`)}${dn.length > 3 ? ' among them' : ''}. A cheap price can reflect a real problem.` : `No name has lost more than 20% in a year.${hot.length ? ` The other side of that: ${nw(hot.length)} ${pl(hot.length, 'name is', 'names are')} up more than 50%, and could give some of it back.` : ''}`]);
      const dear = rows.filter(r => ok(r.pe) && r.pe >= 25).sort((a, b) => b.pe - a.pe);
      R.push([lv(dear.length / N >= 0.25), 'Valuation', dear.length ? `${Cap(nw(dear.length))} ${pl(dear.length, 'name trades', 'names trade')} at 25 times earnings or more: ${names(dear, r => `${r.nm} (${F.x(r.pe)})`)}${dear.length > 3 ? ' among them' : ''}. High multiples leave little room for disappointment.` : `No name trades above 25 times earnings, and the median is ${F.x(med('pe'))}. The risk is that earnings fall, not that multiples are stretched.`]);
      const fx = rows.filter(r => r.ccy && r.ccy !== 'USD'); if (fx.length) R.push([lv(fx.length / N >= 0.4), 'Currency', `${Cap(nw(fx.length))} ${pl(fx.length, 'name is', 'names are')} priced in a currency other than the US dollar. A dollar based investor carries the exchange rate as well as the share price.`]);
      if (held.length) { const one = held.filter(r => inv(r) === 1).length; R.push([1, 'Ownership data is delayed', `Holdings come from quarterly filings, which can arrive 45 days after the quarter ends, and show long US listed positions only. An investor may already have sold.${one ? ` ${Cap(nw(one))} ${pl(one, 'name has', 'names have')} only one marquee holder.` : ''}`]); }
      const az = rows.filter(r => uses(r, 'altman_min') && ok(r.az) && r.az < 1.8).sort((a, b) => a.az - b.az); if (az.length) R.push([lv(az.length / N >= 0.25), 'Balance sheet stress', `${Cap(nw(az.length))} ${pl(az.length, 'name scores', 'names score')} in the distress zone on Altman Z: ${names(az, r => `${r.nm} (${F.n2(r.az)})`)}${az.length > 3 ? ' among them' : ''}. Asset heavy businesses often score low, so check the debt schedule.`]);
      const bad = rows.filter(odd); if (bad.length) R.push([1, 'Distorted figures', `${names(bad, r => r.nm)}${bad.length > 3 ? ` and ${nw(bad.length - 3)} more` : ''} ${bad.length === 1 ? 'reports' : 'report'} at least one figure that looks shaped by one-off or investment items. Check the accounts first.`]);
      const fl = rows.filter(r => r.deep && (r.dFlags || []).some(x => /Beneish|not turning into cash/i.test(x)));
      if (fl.length) R.push([2, 'Accounting flags', `${names(fl, r => r.nm)}${fl.length > 3 ? ` and ${nw(fl.length - 3)} more` : ''} ${fl.length === 1 ? 'fails' : 'fail'} a check on earnings quality. That is a reason to read the accounts closely, not proof of a problem.`]);
      R.push([0, 'Limits of a screen', 'The figures describe the past twelve months. A screen cannot see management, competition, regulation or litigation.']);
      R.sort((a, b) => b[0] - a[0]);
      const p = add('Risk', 'What could go wrong', 'Written from the companies in this report, most important first.'); section('Risks', 'What could go wrong with this list');
      const half = Math.min(4, Math.ceil(Math.min(8, R.length) / 2)), h = Math.min(1.24, 5.0 / half);
      (R.length > 8 ? R.slice(0, 7).concat([R[R.length - 1]]) : R).forEach(([l, t, d], i) => { const x = X0 + (i % 2) * 6.2, y = 1.82 + Math.floor(i / 2) * h, w = 5.93;
        p.rect(x, y, 0.06, h - 0.2, l === 2 ? DOWN : l ? TAN : GRID); p.text(t, x + 0.22, y, 4, 0.26, { size: 13.5, b: true, c: NAVY });
        p.text(l === 2 ? 'HIGHER' : l ? 'MODERATE' : 'ALWAYS', x + w - 1.5, y + 0.03, 1.5, 0.2, { size: 9.5, b: true, a: 'right', c: l === 2 ? DOWN : INK }); p.text(d, x + 0.22, y + 0.28, w - 0.22, h - 0.5, { size: 11.5, min: 9.5 }); }); }

    // ---- 15. method
    { const p = add('Method', 'How to read the figures'); section('Method', 'How to read the figures');
      const K = [['Data', `Company figures are as at ${m.asOf}, from the TradingView screener. Marquee holdings are from Dataroma, read on ${m.marqueeAsOf}.`],
        ['Periods', 'P/E, returns and margins cover the trailing twelve months. Current ratio and debt to equity are from the latest quarter. Market values are in US dollars. Price returns are in local currency, without dividends.'],
        ['Peers', 'A company is compared with its industry and with its GICS sector. Small industries lean on their sector, because a handful of companies makes a poor yardstick. Medians use companies worth at least $300 million, and for P/E only the more profitable ones.'],
        ['MICS score', 'Each figure is scored from 0 to 100 against the company\u2019s own sector, then combined: quality 30%, valuation 25%, financial strength 20%, momentum 15% and signals 10%. When a pillar has no data its weight goes to the others.'],
        ['Marquee holder', 'An investor whose portfolio we track reported owning the stock in the latest filing. A share of portfolio is the position as a percentage of that investor\u2019s reported holdings.'],
        ['US and international', 'Split by country of registration. A company registered abroad can still have its main listing in New York.'],
        ['Quality scores', 'Altman Z estimates the risk of financial distress: above 3 is safe, below 1.8 is a warning. Piotroski counts nine signs of improving finances. Neither suits banks, insurers or property companies.']];
      if (nLive) K.splice(1, 0, ['Full analysis', `Run on ${live.when} for ${nLive} of the ${N} companies, with accounts and prices from Yahoo. It sets the MICS score for those companies, using the ratios from the company data above. Annual accounts cover up to five years.${nLive < N ? ' The others are scored on screener figures only.' : ''}`]);
      p.table([{ h: 'Item', w: 2.1 }, { h: 'What it means', w: CW - 2.1, wrap: true }], K.map(k => [{ s: k[0], b: true }, k[1]]), X0, 1.5, { rowH: K.length > 7 ? 0.6 : 0.64, headH: 0.32, size: 11.5 }); }

    // ---- 16. the closing pages: the original MICS slides, placed when the file is written
    const nClose = opt.firm ? ctx.nClosing : 1;
    toc.push({ name: nClose > 1 ? 'Disclaimer and about MICS' : 'Disclaimer', note: nClose > 1 ? 'Our team, initiatives and how to reach us' : 'Important information', page: pages.length + 1 });
    for (let i = 0; i < nClose; i++) { const p = new Page(); p.closing = i; p.full = i === ctx.nClosing - 1; pages.push(p); }

    // ---- 2. contents, now that the page numbers are known
    { const p = add('Contents', 'What is inside'); pages.splice(1, 0, pages.pop());
      const T = toc.map(t => ({ ...t, page: t.page + 1 })), half = Math.ceil(T.length / 2), h = Math.min(0.95, 5.1 / half);
      T.forEach((t, i) => { const c = i < half ? 0 : 1, x = X0 + c * 6.2, y = 1.55 + (i - c * half) * h; p.text(String(t.page), x, y, 0.75, 0.4, { size: 20, b: true, c: EYE, page: t.page });
        p.text(t.name, x + 0.8, y + 0.02, 5.0, 0.3, { size: 15, b: true, c: NAVY, page: t.page }).text(t.note, x + 0.8, y + 0.33, 5.0, 0.25, { size: 11.5 }).line(x, y + h - 0.12, x + 5.93, y + h - 0.12, GRID, 1); }); }
    pages.forEach((p, i) => { if (!i || p.full) return;
      if (p.closing !== undefined) { // the footer of the original slides, with this report's name and page number
        p.line(0.2025, 7.178, 13.127, 7.178, INK, 1).text(foot, 0.315, 7.24, 7, 0.15, { size: 9 }).text('*Back to Index*', 11.34, 7.253, 1.9, 0.15, { size: 9, a: 'center', page: 2 })
          .text(String(i + 1), 12, 7.262, 1.026, 0.15, { size: 9, a: 'right' }); return; }
      p.line(X0, 7.02, X0 + CW, 7.02, p.dark ? NAVY2 : GRID, 0.75).text(foot, X0, 7.09, 8, 0.22, { size: 9.5, c: p.dark ? TAN2 : INK }).text(String(i + 1), X0 + CW - 1, 7.09, 1, 0.22, { size: 9.5, a: 'right', b: true, c: p.dark ? TAN2 : INK }); });
    return { pages, title: opt.title, foot };
  }

  // ------------------------------------------------------------------ PDF
  function chartAxes(o) { const a = o.series.flatMap(s => s.v).filter(ok), lo = Math.min(...a), hi = Math.max(...a), raw = (hi - lo) / 4 || 1, m = Math.pow(10, Math.floor(Math.log10(raw))), step = [1, 2, 2.5, 5, 10].map(k => k * m).find(k => k >= raw);
    return { lo: Math.floor(lo / step) * step, hi: Math.ceil(hi / step) * step, step }; }
  const norm = c => typeof c === 'object' && c ? c : { s: c };
  async function toPdf(jsPDF, book, PDFLib, C) {
    const d = new jsPDF({ unit: 'in', format: [PW, PH], orientation: 'landscape', compress: true, putOnlyUsedFonts: true });
    d.addFileToVFS('r.ttf', A.font.regular); d.addFont('r.ttf', 'Carlito', 'normal'); d.addFileToVFS('b.ttf', A.font.bold); d.addFont('b.ttf', 'Carlito', 'bold');
    d.setProperties({ title: book.title, author: 'MICS International', subject: 'Equity research' });
    const alpha = a => d.setGState(new d.GState({ opacity: a === undefined ? 1 : a }));
    const fill = c => d.setFillColor('#' + c), draw = (c, w) => { d.setDrawColor('#' + c); d.setLineWidth(w / 72); };
    const text = o => { const L = o.lines, lh = o.size * o.lh / 72, H = L.length * lh; let y = o.v === 'mid' ? o.y + (o.h - H) / 2 : o.y;
      d.setFontSize(o.size);
      for (const ln of L) { const e = ln[ln.length - 1], tw = e ? e.x + strW(e.s, e.b, o.size) : 0, off = o.a === 'right' ? o.w - tw : o.a === 'center' ? (o.w - tw) / 2 : 0;
        for (const s of ln) if (s.s) { d.setFont('Carlito', s.b ? 'bold' : 'normal'); d.setTextColor('#' + (s.c || o.c)); d.text(s.s, o.x + off + s.x, y + lh / 2 + o.size * 0.31 / 72); }
        y += lh; }
      if (o.link) d.link(o.x, o.y, o.w, o.h, { url: o.link }); if (o.page) d.link(o.x, o.y, o.w, o.h, { pageNumber: o.page }); };
    const pad = 0.07;
    const cell = (c, x, y, w, h, o, a, wr) => { if (c.f) { fill(c.f); d.rect(x, y, w, h, 'F'); } const s = c.s === null || c.s === undefined ? '' : String(c.s); if (!s) return;
      text({ lines: wrap(wr ? s : cut(s, w - 2 * pad, o.size, c.b), w - 2 * pad + (wr ? 0 : 0.2), o.size, c.b), x: x + pad, y, w: w - 2 * pad, h, size: o.size, lh: wr ? 1.15 : LH, c: c.c || INK, a: a || 'left', v: 'mid' }); };
    book.pages.forEach((p, i) => { if (i) d.addPage([PW, PH], 'landscape');
      for (const o of p.ops) {
        if (o.t === 'rect') { fill(o.fill); d.rect(o.x, o.y, o.w, o.h, 'F'); }
        else if (o.t === 'dot') { alpha(o.alpha); fill(o.fill); draw(WHITE, 0.75); d.circle(o.x + o.d / 2, o.y + o.d / 2, o.d / 2, 'FD'); alpha(1); }
        else if (o.t === 'line') { draw(o.c, o.w); d.setLineDashPattern(o.dash ? [0.06, 0.05] : [], 0); d.line(o.x1, o.y1, o.x2, o.y2); d.setLineDashPattern([], 0); }
        else if (o.t === 'img') d.addImage('data:image/png;base64,' + A[o.key].png, 'PNG', o.x, o.y, o.w, o.h, o.key, 'FAST');
        else if (o.t === 'text') text(o);
        else if (o.t === 'chart') { const A1 = chartAxes(o), gx = o.x + 0.42, gw = o.w - 0.5, gy = o.y + 0.08, gh = o.h - 0.32, n = o.dates.length, Y = v => gy + gh * (1 - (v - A1.lo) / (A1.hi - A1.lo)), X = i => gx + gw * i / (n - 1);
          const lab = (t, x, y, w, a) => text({ lines: wrap(t, w, 9.5), x, y, w, h: 0.18, size: 9.5, lh: LH, c: INK, a, v: 'mid' });
          for (let v = A1.lo; v <= A1.hi + 1e-6; v += A1.step) { draw(GRID, 0.75); d.line(gx, Y(v), gx + gw, Y(v)); lab(F.int(v), o.x, Y(v) - 0.09, 0.36, 'right'); }
          let last = ''; o.dates.forEach((t, i) => { const y = t.slice(0, 4); if (y !== last) { if (last) lab(y, X(i) - 0.3, gy + gh + 0.05, 0.6, 'center'); last = y; } });
          o.series.slice().reverse().forEach(s => { draw(s.c, 1.75); d.setLineJoin('round'); let prev = null; s.v.forEach((v, i) => { if (!ok(v)) { prev = null; return; } if (prev) d.line(prev[0], prev[1], X(i), Y(v)); prev = [X(i), Y(v)]; }); }); }
        else if (o.t === 'table') { let x = o.x, y = o.y; const W = o.cols.reduce((s, c) => s + c.w, 0);
          fill(NAVY); d.rect(x, y, W, o.headH, 'F'); o.cols.forEach(c => { cell({ s: c.h, b: true, c: WHITE }, x, y, c.w, o.headH, { size: o.headSize }, c.a, true); x += c.w; }); y += o.headH;
          let z = 0; o.rows.forEach(r => { x = o.x;
            if (r.band) { fill(TAN2); d.rect(x, y, W, o.rowH, 'F'); cell({ s: r.band, b: true, c: NAVY }, x, y, W, o.rowH, o); z = 0; }
            else { if (!o.plain && z++ % 2) { fill(SAND); d.rect(x, y, W, o.rowH, 'F'); } r.forEach((c, j) => { cell(norm(c), x, y, o.cols[j].w, o.rowH, o, o.cols[j].a, o.cols[j].wrap); x += o.cols[j].w; }); }
            y += o.rowH; draw(o.plain ? WHITE : GRID, o.plain ? 1.5 : 0.5); d.line(o.x, y, o.x + W, y); });
          if (o.plain) { draw(WHITE, 1.5); let xx = o.x; o.cols.slice(0, -1).forEach(c => { xx += c.w; d.line(xx, o.y + o.headH, xx, y); }); } }
      } });
    const close = book.pages.map((p, i) => [p, i]).filter(([p]) => p.closing !== undefined);
    close.forEach(([p, i]) => { d.setPage(i + 1); (C.links[p.closing] || []).forEach(([x, y, w, h, url]) => d.link(x * PW, y * PH, w * PW, h * PH, { url })); });
    // the original pages go in whole, as vectors and live text. Only their own footer strip is left out.
    const out = await PDFLib.PDFDocument.load(d.output('arraybuffer')), src = await PDFLib.PDFDocument.load(C.pdf), from = src.getPages();
    const box = close.map(([p]) => { const { width, height } = from[p.closing].getSize(); return { left: 0, bottom: p.full ? 0 : height * (1 - 7.165 / PH), right: width, top: height }; });
    const pics = await out.embedPages(close.map(([p]) => from[p.closing]), box);   // all in one go, so shared pictures are stored once
    close.forEach(([, i], k) => { const to = out.getPage(i), T = to.getSize(), q = T.height / box[k].top, y = box[k].bottom * q; to.drawPage(pics[k], { x: 0, y, width: T.width, height: T.height - y }); });
    return new Blob([await out.save()], { type: 'application/pdf' });
  }

  // ------------------------------------------------------------------ PowerPoint
  function toPptx(Pptx, book) {
    const P = new Pptx(); P.layout = 'LAYOUT_WIDE'; P.author = P.company = 'MICS International'; P.title = book.title; P.theme = { headFontFace: 'Calibri', bodyFontFace: 'Calibri' };
    const al = { left: 'left', right: 'right', center: 'center' };
    book.pages.forEach(p => { if (p.closing !== undefined) return; const s = P.addSlide(); s.background = { color: p.dark ? NAVY : WHITE };
      for (const o of p.ops) {
        if (o.t === 'rect') { if (o.w >= PW && o.h >= PH) continue; s.addShape('rect', { x: o.x, y: o.y, w: o.w, h: o.h, fill: { color: o.fill }, line: { type: 'none' } }); }
        else if (o.t === 'dot') s.addShape('ellipse', { x: o.x, y: o.y, w: o.d, h: o.d, fill: { color: o.fill, transparency: Math.round(100 * (1 - (o.alpha === undefined ? 1 : o.alpha))) }, line: { color: WHITE, width: 0.75 } });
        else if (o.t === 'line') s.addShape('line', { x: Math.min(o.x1, o.x2), y: Math.min(o.y1, o.y2), w: Math.abs(o.x2 - o.x1), h: Math.abs(o.y2 - o.y1), line: { color: o.c, width: o.w, dashType: o.dash ? 'dash' : 'solid' } });
        else if (o.t === 'img') s.addImage({ data: 'image/png;base64,' + A[o.key].png, x: o.x, y: o.y, w: o.w, h: o.h, altText: 'MICS logo' });
        else if (o.t === 'chart') { const A1 = chartAxes(o);
          s.addChart('line', o.series.map(z => ({ name: z.n, labels: o.dates.map(t => t.slice(0, 4)), values: z.v })), { x: o.x, y: o.y, w: o.w, h: o.h, chartColors: o.series.map(z => z.c), lineSize: 1.75, lineDataSymbol: 'none', showLegend: false,
            valAxisMinVal: A1.lo, valAxisMaxVal: A1.hi, valAxisMajorUnit: A1.step, valAxisLabelFormatCode: '#,##0', valAxisLabelFontSize: 9, catAxisLabelFontSize: 9, valAxisLabelFontFace: 'Calibri', catAxisLabelFontFace: 'Calibri', valAxisLabelColor: INK, catAxisLabelColor: INK,
            catAxisLabelFrequency: String(Math.max(1, Math.round(o.dates.length / 5))), valGridLine: { color: GRID, size: 0.75 }, catGridLine: { style: 'none' }, valAxisLineShow: false }); }
        else if (o.t === 'text') { const runs = [], R = Array.isArray(o.runs) ? o.runs : [{ s: o.runs }];
          R.forEach(r => clean(r.s).split('\n').forEach((t, i) => { if (i && runs.length) runs[runs.length - 1].options.breakLine = true; if (!t && i) return;
            const q = { bold: r.b === undefined ? o.b : r.b, color: r.c || o.c }; if (o.link) q.hyperlink = { url: o.link }; if (o.page) q.hyperlink = { slide: o.page }; runs.push({ text: t, options: q }); }));
          // one-line labels must not wrap in PowerPoint if its text runs a hair wider
          s.addText(runs, { x: o.x, y: o.y, w: o.w, h: o.h, fontFace: 'Calibri', fontSize: o.size, align: al[o.a], valign: o.v === 'mid' ? 'middle' : 'top', margin: 0, wrap: o.lines.length > 1, lineSpacingMultiple: +(o.lh / LH).toFixed(2), isTextBox: true }); }
        else if (o.t === 'table') { const none = { type: 'none' }, ln = o.plain ? { type: 'solid', pt: 1.5, color: WHITE } : { type: 'solid', pt: 0.5, color: GRID }, bd = o.plain ? [ln, ln, ln, ln] : [none, none, ln, none], pad = 0.07; let z = 0;
          const mk = (c, a, w, f, size, wr) => ({ text: c.s === null || c.s === undefined ? '' : wr ? clean(c.s) : cut(c.s, w - 2 * pad, size, c.b), options: { bold: !!c.b, color: c.c || INK, align: al[a || 'left'], valign: 'middle', fontSize: size, border: bd, ...(c.f || f ? { fill: { color: c.f || f } } : {}) } });
          const T = [o.cols.map(c => mk({ s: c.h, b: true, c: WHITE, f: NAVY }, c.a, c.w, null, o.headSize, true))];
          o.rows.forEach(r => { if (r.band) { z = 0; const c = mk({ s: r.band, b: true, c: NAVY, f: TAN2 }, 'left', 9, null, o.size); c.options.colspan = o.cols.length; T.push([c]); return; } const f = !o.plain && z++ % 2 ? SAND : null; T.push(r.map((c, j) => mk(norm(c), o.cols[j].a, o.cols[j].w, f, o.size, o.cols[j].wrap))); });
          s.addTable(T, { x: o.x, y: o.y, w: o.cols.reduce((t, c) => t + c.w, 0), colW: o.cols.map(c => c.w), rowH: [o.headH].concat(o.rows.map(() => o.rowH)), fontFace: 'Calibri', margin: [0.01, pad, 0.01, pad], autoPage: false }); }
      } });
    return P;
  }
  // Adds the original closing slides, with their own master, layouts, theme and pictures, to the
  // finished PowerPoint file. They stay native slides, exactly as in the MICS deck.
  async function addClosing(zip, C, book) {
    const read = f => zip.file(f).async('string'), RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/', CT = 'application/vnd.openxmlformats-officedocument.';
    const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', relFile = L => HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + L.join('') + '</Relationships>';
    const next = re => 1 + Math.max(0, ...Object.keys(zip.files).map(f => (f.match(re) || [])[1] | 0));
    const m = next(/^ppt\/slideMasters\/slideMaster(\d+)\.xml$/), l = next(/^ppt\/slideLayouts\/slideLayout(\d+)\.xml$/), t = next(/^ppt\/theme\/theme(\d+)\.xml$/), s = next(/^ppt\/slides\/slide(\d+)\.xml$/);
    for (const f of Object.keys(zip.files).filter(f => /^ppt\/charts\/chart\d+\.xml$/.test(f))) zip.file(f, (await read(f)).replace(/<c:majorTickMark val="[a-z]+"\/>/g, '<c:majorTickMark val="none"/>'));
    const want = book.pages.filter(p => p.closing !== undefined).map(p => p.closing), parts = [];
    const fix = r => r.replace(/LAYOUT(\d+)"/, (_, i) => `../slideLayouts/slideLayout${l + +i - 1}.xml"`).replace('"MASTER"', `"../slideMasters/slideMaster${m}.xml"`).replace('"THEME"', `"../theme/theme${t}.xml"`).replace('"CONTENTS"', '"../slides/slide2.xml"');
    const put = (dir, name, type, o) => { zip.file(`ppt/${dir}/${name}.xml`, o.xml); zip.file(`ppt/${dir}/_rels/${name}.xml.rels`, relFile(o.rels.map(fix))); parts.push([`/ppt/${dir}/${name}.xml`, CT + 'presentationml.' + type + '+xml']); };
    put('slideMasters', 'slideMaster' + m, 'slideMaster', { rels: C.master.rels, xml: C.master.xml.replace(/LAYOUTID(\d+)/g, (_, i) => 2147484000 + +i).replace('FOOTERTEXT', book.foot.replace(/&/g, '&amp;').replace(/</g, '&lt;')) });
    C.layouts.forEach((o, i) => put('slideLayouts', 'slideLayout' + (l + i), 'slideLayout', o));
    zip.file(`ppt/theme/theme${t}.xml`, C.theme); parts.push([`/ppt/theme/theme${t}.xml`, CT + 'theme+xml']);
    want.forEach((c, i) => put('slides', 'slide' + (s + i), 'slide', C.slides[c]));
    const used = new Set(want.flatMap(c => C.slides[c].rels).concat(C.master.rels, ...C.layouts.map(o => o.rels)).map(r => (r.match(/media\/([^"]+)"/) || [])[1]).filter(Boolean));
    used.forEach(f => zip.file('ppt/media/' + f, C.media[f], { base64: true }));
    let pr = await read('ppt/_rels/presentation.xml.rels'), px = await read('ppt/presentation.xml'), ct = await read('[Content_Types].xml');
    const rid = 1 + Math.max(...[...pr.matchAll(/Id="rId(\d+)"/g)].map(x => +x[1])), sid = 1 + Math.max(...[...px.matchAll(/<p:sldId id="(\d+)"/g)].map(x => +x[1]));
    pr = pr.replace('</Relationships>', `<Relationship Id="rId${rid}" Type="${RT}slideMaster" Target="slideMasters/slideMaster${m}.xml"/>` + want.map((_, i) => `<Relationship Id="rId${rid + 1 + i}" Type="${RT}slide" Target="slides/slide${s + i}.xml"/>`).join('') + '</Relationships>');
    px = px.replace('</p:sldMasterIdLst>', `<p:sldMasterId id="2147484000" r:id="rId${rid}"/></p:sldMasterIdLst>`).replace('</p:sldIdLst>', want.map((_, i) => `<p:sldId id="${sid + i}" r:id="rId${rid + 1 + i}"/>`).join('') + '</p:sldIdLst>');
    // the library lists some parts it never writes; those entries go, so that each part is listed once
    const mine = new Set(parts.map(p => p[0]));
    ct = ct.replace(/<Override PartName="([^"]+)"[^>]*\/>/g, (x, f) => mine.has(f) || !zip.file(f.slice(1)) ? '' : x).replace('</Types>', parts.map(([f, y]) => `<Override PartName="${f}" ContentType="${y}"/>`).join('') + '</Types>');
    zip.file('ppt/_rels/presentation.xml.rels', pr); zip.file('ppt/presentation.xml', px); zip.file('[Content_Types].xml', ct);
  }
  return { build, toPdf, toPptx, addClosing, shortName };
})();
