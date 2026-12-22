/* Driver roster optimiser engine.
   Reads the roster workbook (ExcelJS), builds a mixed-integer model (CPLEX LP text for HiGHS),
   interprets the solution, and writes the solved roster back out as an Excel workbook.
   Works in the browser (window.RosterEngine) and in Node (module.exports). */
(function (root) {
  'use strict';
  const DAY = 86400000;
  const LODGES = ['Bush Lodge', 'Earth Lodge', 'Little Bush Camp', 'Selati Camp'];
  const LODGE_RGB = ['FFFFFF00', 'FF92D050', 'FFFFC000', 'FF00B0F0'];
  const TYPES = { 'working': 1, 'day off': 2, 'leave': 3, 'training': 4 };
  const STATUS_RGB = { 2: 'FFAEAAAA', 3: 'FF757171', 4: 'FFFF0000' };
  const WEIGHTS = {
    hold: 10000000,    // a vehicle-load left on hold (outweighs every rule)
    pin: 3000000,      // honour "Pin to guide" and bookings already under way (only guests on hold count for more)
    req: 1000000,      // honour "Requested guide" (above every rule tab)
    keep: 300,         // keep a guest with the guide from the last run
    avoid: 30,         // "Reallocate guests" (below every rule tab): a guide on the list taking a guest they did not have, or taking back one moved away from them
    offHome: 100,      // per drive a Bush Lodge guide spends at another lodge
    taukMax: 2000,     // per Tauk drive of the busiest Tauk guide (year to date) - keeps Tauk even
    taukBF: 2,         // per Tauk drive already done this year by the chosen guide
    dMax: 10,          // per drive of the busiest guide this month
    vehicleDrive: 1    // per vehicle out on a drive (favours sharing)
  };

  // ---------- reading ----------
  function val(cell) { // SheetJS cell -> value (numbers for dates; we convert serials ourselves)
    if (!cell) return null;
    let v = cell.v;
    if (v === null || v === undefined) return null;
    if (cell.t === 'e') return null;
    if (typeof v === 'string') { v = v.replace(/\u00a0/g, ' ').trim(); return v === '' ? null : v; }
    return v;
  }
  function toDay(v) { // -> days since 1970 (UTC midnight), or null
    if (v === null || v === undefined) return null;
    if (v instanceof Date) return Math.round(v.getTime() / DAY);
    if (typeof v === 'number') return Math.round(v - 25569);
    if (typeof v === 'string') {
      const m = v.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (m) return Math.round(Date.UTC(+m[1], +m[2] - 1, +m[3]) / DAY);
      const m2 = v.match(/^(\d{1,2})[\/.](\d{1,2})[\/.](\d{2,4})$/);
      if (m2) { const y = +m2[3] < 100 ? 2000 + +m2[3] : +m2[3]; return Math.round(Date.UTC(y, +m2[2] - 1, +m2[1]) / DAY); }
    }
    return null;
  }
  const yes = v => typeof v === 'string' && /^y/i.test(v.trim());
  const str = v => (v === null || v === undefined) ? '' : String(v).trim();

  function readWorkbook(XLSX, wb) { // SheetJS workbook
    return readBook(n => { const s = wb.Sheets[n]; return s ? { getCell: (r, c) => typeof r === 'string' ? s[r] : s[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })],
      rowCount: s['!ref'] ? XLSX.utils.decode_range(s['!ref']).e.r + 1 : 0 } : null; });
  }
  // Grid of values (as Excel's used range gives them) -> sheet reader. grid[0][0] is cell (r0+1, c0+1).
  function gridSheet(grid, r0, c0) {
    r0 = r0 || 0; c0 = c0 || 0;
    const at = (r, c) => { const row = grid[r - 1 - r0]; if (!row) return undefined; const v = row[c - 1 - c0];
      if (v === '' || v === null || v === undefined) return undefined; if (typeof v === 'string' && /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!|SPILL!|CALC!)$/.test(v)) return { v, t: 'e' }; return { v, t: typeof v === 'number' ? 'n' : 's' }; };
    return { getCell: (r, c) => { if (typeof r === 'string') { const m = r.match(/^([A-Z]+)(\d+)$/); let col = 0; for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64; return at(+m[2], col); } return at(r, c); },
      rowCount: r0 + grid.length };
  }
  function readBook(getSheet) {
    const need = n => { const s = getSheet(n); if (!s) throw new Error('The workbook has no "' + n + '" sheet - open the Driver Roster Auto workbook.'); return s; };
    const ros = need('Roster'), bk = need('Bookings'), gd = need('Guides'), lv = need('Leave'), st = getSheet('Settings');
    let m = toDay(val(ros.getCell('A1')));
    if (m === null) throw new Error('Roster cell A1 needs the month (any date in it).');
    const md = new Date(m * DAY); const monthStart = Math.round(Date.UTC(md.getUTCFullYear(), md.getUTCMonth(), 1) / DAY);
    const s = (addr, d) => { const v = st ? val(st.getCell(addr)) : null; return v === null ? d : v; };
    // Settings: find values by their label in column A (falls back to B3:B6)
    const setting = (re, addr, d) => {
      if (st) for (let r = 1; r <= Math.min(st.rowCount, 60); r++) { const a = str(val(st.getCell(r, 1))).toLowerCase(); if (re.test(a)) { const v = val(st.getCell(r, 2)); if (v !== null) return v; } }
      return s(addr, d);
    };
    const settings = { maxPax: +setting(/max.*guest|shared vehicle/, 'B3', 6) || 6, cycle: +setting(/cycle length/, 'B4', 56) || 56,
      leaveLen: +setting(/^leave length/, 'B5', 14) || 14, tauk: str(setting(/tauk/, 'B6', 'Tauk')) || 'Tauk' };
    // Columns are found by header name, so inserted or moved columns still work.
    const norm = x => str(x).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
    const columns = (sh, fields, defaults, keyAliases) => {
      let hr = 4, best = -1;
      for (let r = 1; r <= Math.min(sh.rowCount, 12); r++) {
        let hits = 0; for (let c = 1; c <= 60; c++) { const h = norm(val(sh.getCell(r, c))); if (h && Object.values(fields).some(al => al.some(a => h === a || h.startsWith(a + ' ')))) hits++; }
        if (hits > best) { best = hits; hr = r; }
      }
      const heads = []; for (let c = 1; c <= 80; c++) heads[c] = norm(val(sh.getCell(hr, c)));
      const map = {}, used = new Set();
      Object.keys(fields).forEach(f => {
        let col = 0;
        for (const a of fields[f]) { col = heads.findIndex((h, c) => c > 0 && !used.has(c) && h === a); if (col > 0) break; }
        if (col <= 0) for (const a of fields[f]) { col = heads.findIndex((h, c) => c > 0 && !used.has(c) && h && h.startsWith(a + ' ')); if (col > 0) break; }
        if (col <= 0) col = defaults[f] || 0;
        map[f] = col; used.add(col);
      });
      return { hr, map };
    };
    // Guides: newer workbooks keep one "Combined guide list" on the Calc sheet (built from the lodge blocks on Guides,
    // one row per Roster block). Older workbooks have a single team table on the Guides sheet.
    const GF = { idx: ['#', 'no'], vehicle: ['vehicle', 'vehicle code'], guide: ['guide', 'guide name'], tracker: ['tracker'], home: ['home lodge', 'lodge'],
      active: ['guide active y n', 'active y n', 'active'], leaveStart: ['leave cycle start guide', 'leave cycle start', 'leave start'],
      taukBF: ['tauck trips brought forward', 'tauk trips brought forward', 'tauck brought forward', 'tauk drives brought forward', 'tauk brought forward'] };
    const pick = (heads, fields) => {   // header names -> columns (exact names first, then "starts with")
      const map = {}, used = new Set();
      Object.keys(fields).forEach(f => {
        let col = 0;
        for (const a of fields[f]) { col = heads.findIndex((h, c) => c > 0 && !used.has(c) && h === a); if (col > 0) break; }
        if (col <= 0) for (const a of fields[f]) { col = heads.findIndex((h, c) => c > 0 && !used.has(c) && h && h.startsWith(a + ' ')); if (col > 0) break; }
        map[f] = col > 0 ? col : 0; if (col > 0) used.add(col);
      });
      return map;
    };
    const readGuides = (sh, hr, map, firstRow, lastRow) => {
      const out = [];
      for (let r = firstRow; r <= lastRow; r++) {
        const g = f => map[f] ? val(sh.getCell(r, map[f])) : null;
        const name = str(g('guide')), veh = str(g('vehicle'));
        if (!name && !veh) continue;
        if (!name && map.idx && typeof g('idx') !== 'number') continue;   // notes under the table, not a vehicle
        if (/^(guide|guide name|name)$/i.test(name)) continue;    // a header, not a guide
        out.push({ v: out.length + 1, row: r, vehicle: veh, guide: name, tracker: str(g('tracker')),
          home: Math.max(1, LODGES.indexOf(str(g('home'))) + 1), active: !/^n/i.test(str(g('active'))),
          leaveStart: toDay(g('leaveStart')), taukBF: +g('taukBF') || 0 });
      }
      return out;
    };
    let guides = null, guidesSource = 'Guides', G = { hr: 0, map: {} };
    const calc = getSheet('Calc');
    if (calc) {
      let at = null;
      for (let r = 1; r <= Math.min(calc.rowCount, 10) && !at; r++) for (let c = 1; c <= 160; c++) { if (/^combined guide list/i.test(str(val(calc.getCell(r, c))))) { at = { r, c }; break; } }
      if (at) {
        for (let hr = at.r; hr <= at.r + 3; hr++) {
          const heads = []; for (let c = at.c; c <= at.c + 14; c++) heads[c] = norm(val(calc.getCell(hr, c)));
          const map = pick(heads, GF);
          if (!map.guide || !map.vehicle) continue;
          map.taukBF = 0;    // the list's "Tauck's Driven To Date" is this month's count; earlier Tauck groups come from the Tauck tab
          const list = readGuides(calc, hr, map, hr + 1, Math.min(calc.rowCount, hr + 60));
          if (list.length) { guides = list; guidesSource = 'Calc'; G = { hr, map }; }
          break;
        }
      }
    }
    if (!guides) {
      G = columns(gd, GF, { idx: 1, vehicle: 2, guide: 3, tracker: 4, home: 5, active: 6, leaveStart: 7, taukBF: 0 });
      if (G.map.taukBF && !/brought forward/.test(norm(val(gd.getCell(G.hr, G.map.taukBF))))) G.map.taukBF = 0;
      guides = readGuides(gd, G.hr, G.map, G.hr + 1, gd.rowCount);
    }
    const Bc = columns(bk, { name: ['guest booking name', 'booking name', 'guest name', 'booking', 'name'], pax: ['guests', 'pax', 'no of guests', 'number of guests'],
      lodge: ['lodge'], arr: ['arrival date', 'arrival', 'arrive'], dep: ['departure date', 'departure', 'depart'], excl: ['exclusive'], group: ['group split over vehicles', 'group'],
      prov: ['provisional'], req: ['requested guide', 'request'], pin: ['pin to guide', 'pin', 'locked guide'], vehOverride: ['vehicles override'], notes: ['notes'],
      optimised: ['optimised guide s', 'optimised guides', 'optimised guide'], language: ['language', 'special language', 'language requested'],
      photo: ['photographic y', 'photographic', 'photo'] },
      { name: 2, pax: 3, lodge: 4, arr: 5, dep: 6, excl: 7, group: 8, prov: 9, req: 10, pin: 11, vehOverride: 12, notes: 13, optimised: 0, language: 0, photo: 0 });
    const bookings = [];
    for (let r = Bc.hr + 1; r <= bk.rowCount; r++) {
      const g = f => val(bk.getCell(r, Bc.map[f]));
      const name = str(g('name')); if (!name) continue;
      bookings.push({ row: r, no: bookings.length + 1, name, pax: +g('pax') || 0, lodgeName: str(g('lodge')), lodge: LODGES.indexOf(str(g('lodge'))) + 1,
        arr: toDay(g('arr')), dep: toDay(g('dep')), excl: yes(g('excl')), group: yes(g('group')), prov: yes(g('prov')), req: str(g('req')), pin: str(g('pin')),
        vehOverride: +g('vehOverride') || 0, notes: str(g('notes')), optimised: Bc.map.optimised ? str(g('optimised')) : '',
        language: Bc.map.language ? str(g('language')) : '', photo: Bc.map.photo ? yes(g('photo')) : false });
    }
    const Lc = columns(lv, { guide: ['guide'], type: ['type'], from: ['from date'], fromS: ['from am pm'], to: ['to date'], toS: ['to am pm'], label: ['label shown on roster', 'label'] },
      { guide: 1, type: 2, from: 3, fromS: 4, to: 5, toS: 6, label: 7 });
    const leave = [];
    for (let r = Lc.hr + 1; r <= lv.rowCount; r++) {
      const g = f => val(lv.getCell(r, Lc.map[f]));
      const guide = str(g('guide')), type = str(g('type')).toLowerCase(), from = toDay(g('from'));
      if (!guide || !TYPES[type] || from === null) continue;
      const to = toDay(g('to'));
      leave.push({ id: leave.length + 1, guide, code: TYPES[type], from, fromPM: /^p/i.test(str(g('fromS'))), to: to === null ? from : to, toAM: /^a/i.test(str(g('toS'))), label: str(g('label')) });
    }
    return { monthStart, settings, guides, bookings, leave, layout: { bookingsHeaderRow: Bc.hr, optimisedCol: Bc.map.optimised || 0, bookingsLastCol: Math.max(...Object.values(Bc.map)),
      guidesHeaderRow: G.hr, taukBFCol: G.map.taukBF || 0, guidesSource } };
  }

  // Last allocation, as written in the Bookings "Optimised guide(s)" column
  function prevFromBookings(input) {
    const m = {};
    input.bookings.forEach(b => { if (!b.optimised || b.arr === null) return; b.optimised.split(',').map(s => s.trim()).forEach((n, i) => { if (n && !/^on hold$/i.test(n)) m[[b.name.toLowerCase(), b.arr, b.lodge, i + 1].join('|')] = n; }); });
    return m;
  }
  // What to write back into the "Optimised guide(s)" column, one value per booking (null = leave as is)
  function optimisedColumn(R) {
    return R.P.bookingInfo.map(i => {
      if (!i.units.length) return i.problem === 'Outside this month' ? null : '';
      return i.units.map(u => u.veh ? R.P.guides[u.veh - 1].guide : 'ON HOLD').join(', ');
    });
  }
  // Rules kept on a sheet: header row then one rule per row
  const RULE_COLS = ['Active', 'Rule', 'Type', 'Guide', 'Guides', 'Level', 'Lodge', 'Text', 'Number', 'Strength', 'Note', 'ID'];
  function rulesToRows(rules) {
    return [RULE_COLS].concat(rules.map(r => [r.on === false ? 'N' : 'Y', describe(r), r.type, r.guide || '', (r.guides || []).join(', '), r.level || '', r.lodge || '',
      r.text || '', r.n === undefined ? '' : r.n, r.strength || '', r.note || '', r.id || '']));
  }
  function rulesFromRows(rows) {
    const out = [];
    (rows || []).slice(1).forEach((x, i) => {
      const type = str(x[2]); if (!type) return;
      const r = { id: str(x[11]) || 'r' + i, on: !/^n/i.test(str(x[0])), type };
      if (str(x[3])) r.guide = str(x[3]);
      if (str(x[4])) r.guides = str(x[4]).split(',').map(s => s.trim()).filter(Boolean);
      if (str(x[5])) r.level = str(x[5]);
      if (str(x[6])) r.lodge = +x[6];
      if (str(x[7])) r.text = str(x[7]);
      if (str(x[8]) !== '') r.n = +x[8];
      if (str(x[9])) r.strength = str(x[9]);
      if (str(x[10])) r.note = str(x[10]);
      out.push(r);
    });
    return out;
  }
  // Day-by-day list for phones: one row per guide per drive
  function phoneRows(R) {
    const P = R.P, out = [], DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    for (let t = 1; t <= P.NS; t++) {
      const day = P.monthStart + Math.floor((t - 1) / 2), d = new Date(day * DAY);
      const date = DAYS[d.getUTCDay()] + ' ' + d.getUTCDate() + ' ' + MON[d.getUTCMonth()], drive = t % 2 ? 'AM' : 'PM';
      P.guides.forEach(g => {
        if (!g.guide) return;
        const on = P.units.filter(u => u.veh === g.v && u.sc <= t && u.ec >= t);
        if (on.length) {
          const guests = on.map(u => (t === u.s ? '(--- ' : '') + u.label + (t === u.e ? ' ---)' : '')).join(' + ');
          out.push({ date, drive, t, v: g.v, guide: g.guide, tracker: g.tracker, vehicle: g.vehicle, guests, pax: on.reduce((a, u) => a + u.pax, 0), lodge: on[0].lodge });
        } else if (P.status[g.v][t] === 4) {
          const id = P.adjId[g.v][t];
          out.push({ date, drive, t, v: g.v, guide: g.guide, tracker: g.tracker, vehicle: g.vehicle, guests: 'Training / special: ' + (P.adjLabel[id] || ''), pax: '', lodge: 0, special: true });
        }
      });
      P.units.filter(u => !u.veh && u.sc <= t && u.ec >= t).forEach(u => out.push({ date, drive, guide: 'ON HOLD', tracker: '', vehicle: '', guests: u.label, pax: u.pax, lodge: u.lodge }));
    }
    return out;
  }

  // ---------- ordered rule tabs (Excel add-in) ----------
  // Order = importance: if not every guest can be allocated, the bottom rule is broken first.
  const TABS = [
    { id: 'rating', name: 'Priority Rating' },
    { id: 'earth', name: 'Earth Lodge Ranger' },
    { id: 'nongroup', name: 'Non group guides' },
    { id: 'lang', name: 'Special Languages Guides' },
    { id: 'photo', name: 'Photographic' },
    { id: 'tauck', name: 'Tauck Counter' }];
  const LANGUAGES = ['French', 'Spanish', 'Afrikaans', 'Russian', 'German', 'Portuguese'];
  const TIER_WEIGHTS = [200000, 40000, 8000, 1600, 320, 64];   // per vehicle-load (about 4 drives), top tab first
  const RATING_COST = { 1: 0, 2: 0.15, 3: 0.4, 4: 1 };          // share of the tab weight for using a guide of each rating
  // Final step (not reorderable): guides who should lose a number of guest allocations.
  // realloc: { guide: { total, left } }; reallocMoved: { guide: [booking keys moved away from them] }
  const REALLOC = { id: 'realloc', name: 'Reallocate guests', memory: 'Reallocated bookings' };
  function defaultConfig() { return { order: TABS.map(t => t.id), on: {}, rating: {}, earth: [], nongroup: [], lang: {}, photo: [], tauckBF: {}, realloc: {}, reallocMoved: {} }; }
  function normConfig(c) {
    const d = defaultConfig(); c = Object.assign(d, c || {});
    const known = TABS.map(t => t.id);
    c.order = (c.order || []).filter(id => known.includes(id)); known.forEach(id => { if (!c.order.includes(id)) c.order.push(id); });
    return c;
  }
  function configToRows(c) {
    c = normConfig(c);
    const rows = [['Order', 'Rule', 'Active', 'Guide', 'Setting']];
    c.order.forEach((id, i) => {
      const name = TABS.find(t => t.id === id).name;
      rows.push([i + 1, name, c.on[id] === false ? 'N' : 'Y', '', '']);
      if (id === 'rating') Object.keys(c.rating).sort().forEach(g => { if (+c.rating[g] > 1) rows.push([i + 1, name, '', g, +c.rating[g]]); });
      if (id === 'earth' || id === 'nongroup' || id === 'photo') c[id].forEach(g => rows.push([i + 1, name, '', g, 'Y']));
      if (id === 'lang') Object.keys(c.lang).sort().forEach(g => { if ((c.lang[g] || []).length) rows.push([i + 1, name, '', g, c.lang[g].join(', ')]); });
      if (id === 'tauck') Object.keys(c.tauckBF).sort().forEach(g => rows.push([i + 1, name, '', g, +c.tauckBF[g] || 0]));
    });
    const last = c.order.length + 1;
    rows.push([last, REALLOC.name, c.on.realloc === false ? 'N' : 'Y', '', '']);
    Object.keys(c.realloc).sort().forEach(g => { const r = c.realloc[g]; rows.push([last, REALLOC.name, '', g, r.total + ' total, ' + r.left + ' left']); });
    Object.keys(c.reallocMoved).sort().forEach(g => { if ((c.reallocMoved[g] || []).length) rows.push([last, REALLOC.memory, '', g, c.reallocMoved[g].join('; ')]); });
    return rows;
  }
  function configFromRows(rows) {
    const c = defaultConfig();
    if (!rows || !rows.length || str(rows[0][0]).toLowerCase() !== 'order') return { config: c, legacy: !!(rows && rows.length) };
    const byName = {}; TABS.forEach(t => byName[t.name.toLowerCase()] = t.id);
    const ord = [];
    rows.slice(1).forEach(x => {
      const rn = str(x[1]).toLowerCase();
      if (rn === REALLOC.name.toLowerCase()) {
        const g = str(x[3]);
        if (!g) { if (/^n/i.test(str(x[2]))) c.on.realloc = false; return; }
        const m = str(x[4]).match(/(\d+)\D+(\d+)/) || [0, str(x[4]).match(/\d+/) || 0, null];
        const total = Math.max(0, Math.round(+m[1]) || 0), left = m[2] === null ? total : Math.min(total, Math.max(0, Math.round(+m[2]) || 0));
        if (total && left) c.realloc[g] = { total, left };
        return;
      }
      if (rn === REALLOC.memory.toLowerCase()) { const g = str(x[3]); if (g) c.reallocMoved[g] = str(x[4]).split(';').map(s => s.trim()).filter(Boolean); return; }
      const id = byName[rn]; if (!id) return;
      const guide = str(x[3]), set = str(x[4]);
      if (!guide) { ord.push([+x[0] || 99, id]); if (/^n/i.test(str(x[2]))) c.on[id] = false; return; }
      if (id === 'rating') c.rating[guide] = Math.min(4, Math.max(1, Math.round(+set) || 1));
      else if (id === 'lang') c.lang[guide] = set.split(',').map(s => s.trim()).filter(l => LANGUAGES.includes(l));
      else if (id === 'tauck') c.tauckBF[guide] = Math.max(0, Math.round(+set) || 0);
      else if (/^y/i.test(set)) c[id].push(guide);
    });
    if (ord.length) c.order = ord.sort((a, b) => a[0] - b[0]).map(o => o[1]);
    return { config: normConfig(c), legacy: false };
  }
  const isTauck = (name, kw) => { const n = name.toLowerCase(); return /tau(c)?k/.test(n) || (!!kw && n.includes(kw)); };

  // ---------- preparation ----------
  // opts: { keep: true/false (prefer last guide for future bookings), today: day number (bookings arriving on or before it are locked) }
  function prepare(input, prev, rulesIn, configIn, opts) {
    opts = opts || {};
    const keep = opts.keep !== false, today = (opts.today === undefined || opts.today === null) ? null : opts.today;
    const { monthStart, settings, bookings, leave } = input;
    // Tauck groups driven earlier this year: kept with the rule tabs (falls back to the Guides sheet in older workbooks)
    const bfIn = (configIn && configIn.tauckBF) || {};
    const guides = input.guides.map(g => Object.assign({}, g, bfIn[g.guide] !== undefined ? { taukBF: +bfIn[g.guide] || 0 } : {}));
    const md = new Date(monthStart * DAY);
    const days = new Date(Date.UTC(md.getUTCFullYear(), md.getUTCMonth() + 1, 0)).getUTCDate();
    const NS = days * 2, C = settings.maxPax;
    const byName = {}; guides.forEach(g => { if (g.guide) byName[g.guide.toLowerCase()] = g.v; });
    const gv = n => byName[(n || '').toLowerCase()] || 0;
    // allocation rules (muted ones are skipped)
    const allRules = (rulesIn || []).map((r, i) => Object.assign({ i }, r));
    allRules.forEach(r => {
      // a rule can name one guide (guide), several (guides) or everyone (guide '*')
      r.vs = r.guide === '*' ? null : (r.guides && r.guides.length) ? new Set(r.guides.map(gv).filter(Boolean)) : (r.guide ? new Set([gv(r.guide)].filter(Boolean)) : null);
      r.missing = !!r.vs && r.vs.size === 0; r.txt = (r.text || '').toLowerCase().trim();
    });
    const live = allRules.filter(r => r.on !== false && !r.missing);
    const hits = (r, v) => !r.vs || r.vs.has(v);
    const matches = (r, b) => !!r.txt && (b.name + ' ' + (b.notes || '')).toLowerCase().includes(r.txt);
    const blocks = (r, u, v) => (r.type === 'neverLodge' && hits(r, v) && u.lodge === +r.lodge) || (r.type === 'keepOff' && hits(r, v) && matches(r, u.b)) ||
      (r.type === 'only' && matches(r, u.b) && !hits(r, v));
    const LEVEL = { preferred: -50, behind: 300, last: 20000 };
    const ruleCost = (u, v) => {
      let c = 0;
      live.forEach(r => {
        if (r.strength === 'prefer' && blocks(r, u, v)) c += 3000;
        if (r.type === 'prefer' && matches(r, u.b) && !hits(r, v)) c += 3000;
        if (r.type === 'priority' && !u.tauk && hits(r, v) && v !== u.pin && v !== u.req) c += (LEVEL[r.level] || 0) * Math.max(1, u.drives);
      });
      return c;
    };
    // availability grid: status[v][t] (t 1..NS): 0 free, 2 day off, 3 leave, 4 training; label start ids
    const status = {}, adjId = {}, adjLabel = {};
    leave.forEach(a => { a.v = gv(a.guide); a.fs = (a.from - monthStart) * 2 + 1 + (a.fromPM ? 1 : 0); a.ts = (a.to - monthStart) * 2 + 1 + (a.toAM ? 0 : 1); adjLabel[a.id] = a.label; });
    guides.forEach(g => {
      status[g.v] = new Array(NS + 2).fill(0); adjId[g.v] = new Array(NS + 2).fill(0);
      for (let t = 1; t <= NS; t++) {
        let code = 0, id = 0;
        leave.forEach(a => { if (a.v === g.v && a.fs <= t && a.ts >= t && (a.code > code || (a.code === code && a.id > id))) { code = a.code; id = a.id; } });
        const day = monthStart + Math.floor((t - 1) / 2);
        const cyc = g.leaveStart !== null && ((((day - g.leaveStart) % settings.cycle) + settings.cycle) % settings.cycle) < settings.leaveLen;
        status[g.v][t] = code >= 2 ? code : (code === 1 ? 0 : (cyc ? 3 : 0));
        adjId[g.v][t] = code >= 2 ? id : 0;
      }
    });
    const units = [], bookingInfo = [];
    const kw = settings.tauk.toLowerCase();
    bookings.forEach(b => {
      const info = { b, units: [], problem: '' };
      bookingInfo.push(info);
      if (!b.pax || !b.lodge || b.arr === null || b.dep === null) { info.problem = 'Missing details (guests, lodge or dates)'; return; }
      if (b.dep <= b.arr) { info.problem = 'Check dates'; return; }
      const s = (b.arr - monthStart) * 2 + 2, e = (b.dep - monthStart) * 2 + 1;
      if (e < 1 || s > NS) { info.problem = 'Outside this month'; return; }
      const n = b.vehOverride || (b.group ? Math.ceil(b.pax / C) : 1);
      const cap = Math.ceil(b.pax / n);
      const own = b.excl || b.group || b.pax > C || n > 1 || live.some(r => r.type === 'exclusive' && matches(r, b));
      for (let k = 1; k <= n; k++) {
        const pax = Math.max(0, Math.min(cap, b.pax - cap * (k - 1)));
        const u = { id: units.length, b, k, n, pax, lodge: b.lodge, s, e, sc: Math.max(s, 1), ec: Math.min(e, NS), own,
          w: own ? C : pax, tauk: isTauck(b.name, kw), req: gv(b.req), pin: k === 1 ? gv(b.pin) : 0,
          lang: LANGUAGES.find(l => l.toLowerCase() === (b.language || '').trim().toLowerCase()) || '', photo: !!b.photo,
          key: [b.name.toLowerCase(), b.arr, b.lodge, k].join('|') };
        u.drives = Math.max(0, u.ec - u.sc + 1);
        const was = prev && prev[u.key] ? gv(prev[u.key]) : 0;
        u.was = was; u.prev = keep ? was : 0;
        // a booking that has started (arrived on or before today) stays with the guide it already has
        u.locked = !!(was && today !== null && b.arr <= today && !u.pin);
        if (u.locked) u.pin = was;
        u.label = b.name + (b.excl ? ' (E)' : ' (' + pax + ')') + (b.prov ? ' *prov' : '') + (b.req ? ' Req' : '');
        units.push(u); info.units.push(u);
      }
    });
    // eligibility
    units.forEach(u => {
      u.cands = [];
      guides.forEach(g => {
        if (!g.guide || !g.active) return;
        const lodgeOk = g.home === u.lodge || g.home === 1 || g.v === u.req || g.v === u.pin;
        if (!lodgeOk) return;
        if (u.tauk && g.home !== 1 && g.v !== u.pin) return;   // only Bush Lodge guides drive Tauck
        let free = true;
        for (let t = u.sc; t <= u.ec; t++) if (status[g.v][t] > 0) { free = false; break; }
        if (!free && g.v !== u.pin) return;
        if (g.v !== u.pin && live.some(r => r.strength !== 'prefer' && blocks(r, u, g.v))) return;
        u.cands.push(g.v);
      });
    });
    // bookings the "Reallocate guests" step moved away from a guide stay away (softly) in later runs
    const movedIn = (configIn && configIn.reallocMoved) || {};
    Object.keys(movedIn).forEach(n => { const v = gv(n); if (!v) return; const ks = new Set(movedIn[n]); units.forEach(u => { if (ks.has(u.key)) (u.avoid = u.avoid || new Set()).add(v); }); });
    const reallocIn = configIn && configIn.on && configIn.on.realloc === false ? {} : ((configIn && configIn.realloc) || {});
    const realloc = Object.keys(reallocIn).map(n => ({ guide: n, v: gv(n), left: Math.max(0, Math.round(+reallocIn[n].left) || 0) })).filter(r => r.v && r.left > 0);
    const missCost = u => live.reduce((a, r) => a + (r.type === 'prefer' && matches(r, u.b) ? 3000 : 0), 0);
    // ordered rule tabs
    let cfg = null;
    if (configIn) {
      const c = normConfig(configIn), G = {}; guides.forEach(g => G[g.v] = g);
      const set = names => new Set((names || []).map(gv).filter(Boolean));
      const w = {}; c.order.forEach((id, i) => { w[id] = c.on[id] === false ? 0 : TIER_WEIGHTS[i]; });
      const rating = {}; guides.forEach(g => { rating[g.v] = Math.min(4, Math.max(1, +c.rating[g.guide] || 1)); });
      const langs = {}; Object.keys(c.lang).forEach(n => { const v = gv(n); if (v) langs[v] = new Set(c.lang[n]); });
      cfg = { c, w, rating, earth: set(c.earth), nongroup: set(c.nongroup), photo: set(c.photo), langs, pos: id => c.order.indexOf(id) + 1 };
      // which rules a guide would break by taking a vehicle-load (requests and pins are exempt)
      cfg.broken = (u, v) => {
        const out = [];
        if (v === u.pin || v === u.req) return out;
        if (u.lodge === 2 && G[v].home === 1 && cfg.earth.size && !cfg.earth.has(v)) out.push('earth');
        if (u.n >= 2 && cfg.nongroup.has(v)) out.push('nongroup');
        if (u.lang && !(cfg.langs[v] && cfg.langs[v].has(u.lang))) out.push('lang');
        if (u.photo && cfg.photo.size && !cfg.photo.has(v)) out.push('photo');
        return out;
      };
      cfg.cost = (u, v) => {
        if (v === u.pin || v === u.req) return 0;
        const f = Math.max(1, u.drives) / 4;
        let c2 = 0;
        if (!u.tauk) c2 += w.rating * RATING_COST[rating[v]] * f;
        cfg.broken(u, v).forEach(id => { c2 += w[id] * f; });
        if (u.tauk && G[v].home === 1) c2 += (w.tauck / 50) * G[v].taukBF;
        return c2;
      };
    }
    return { input, settings, guides, units, bookingInfo, status, adjId, adjLabel, NS, days, monthStart, C, gv, allRules, live, hits, matches, blocks, ruleCost, missCost, cfg, realloc, reallocV: new Set(realloc.map(r => r.v)), today };
  }

  // ---------- costs shared by the model and the clean-up pass ----------
  function xCost(P, W, G, u, v) {
    const g = G[v];
    let c = 0;
    if (g.home !== u.lodge) c += W.offHome * Math.max(1, u.drives);
    if (u.pin && v !== u.pin) c += W.pin;
    if (u.req && v !== u.req) c += W.req;
    if (u.prev && v !== u.prev) c += W.keep;
    if (v !== u.pin && v !== u.req && ((u.avoid && u.avoid.has(v)) || (P.reallocV && P.reallocV.has(v) && u.was !== v))) c += W.avoid;
    if (u.tauk && !P.cfg) c += W.taukBF * g.taukBF;
    c += P.ruleCost(u, v);
    if (P.cfg) c += P.cfg.cost(u, v);
    return c;
  }
  function holdCost(P, W, u) { return W.hold + (u.pin ? W.pin : 0) + (u.req ? W.req : 0) + (u.prev ? W.keep : 0) + P.missCost(u); }

  // Clean-up pass: repeatedly move single vehicle-loads to a cheaper guide where the rules allow it.
  function improve(P, W, passes) {
    W = Object.assign({}, WEIGHTS, W || {});
    const G = {}; P.guides.forEach(g => G[g.v] = g);
    const occ = {};   // v -> t -> [units]
    const add = (u, v) => { for (let t = u.sc; t <= u.ec; t++) { const m = occ[v] = occ[v] || {}; (m[t] = m[t] || []).push(u); } };
    const rem = (u, v) => { for (let t = u.sc; t <= u.ec; t++) { const a = occ[v][t]; a.splice(a.indexOf(u), 1); } };
    P.units.forEach(u => { if (u.veh) add(u, u.veh); });
    const capped = new Set(); P.live.filter(r => r.type === 'maxDrives' && r.strength !== 'prefer').forEach(r => P.guides.forEach(g => { if (P.hits(r, g.v)) capped.add(g.v); }));
    const fits = (u, v) => {
      if (capped.has(v) && v !== u.pin) return false;
      for (let t = u.sc; t <= u.ec; t++) {
        const on = (occ[v] && occ[v][t]) || [];
        if (!on.length) continue;
        if (u.own || on.some(o => o.own || o.lodge !== u.lodge)) return false;
        if (on.reduce((a, o) => a + o.w, 0) + u.w > P.C) return false;
      }
      return true;
    };
    let moved = 0;
    for (let pass = 0; pass < (passes || 4); pass++) {
      let changed = false;
      P.units.forEach(u => {
        const cur = u.veh ? xCost(P, W, G, u, u.veh) : holdCost(P, W, u);
        if (u.veh) rem(u, u.veh);
        let best = u.veh, bc = cur;
        u.cands.forEach(v => { if (v === u.veh || !fits(u, v)) return; const c = xCost(P, W, G, u, v); if (c < bc - 1e-6) { bc = c; best = v; } });
        if (best) add(u, best);
        if (best !== u.veh) { u.veh = best; changed = true; moved++; }
      });
      if (!changed) break;
    }
    return moved;
  }

  // ---------- final step: Reallocate guests ----------
  // Moves up to "left" vehicle-loads away from each listed guide, after the roster has been optimised.
  // A move is only made when it fits (nobody goes on hold, no clash, no capacity or lodge breach) and it breaks
  // no rule tab, request or pin that the guest's current allocation keeps. Bookings already under way never move.
  // If the guide that would take it is full, one of their bookings may be passed on to a third guide (same tests).
  function reallocate(P, W) {
    const out = [];
    if (!P.realloc || !P.realloc.length) return out;
    W = Object.assign({}, WEIGHTS, W || {});
    const G = {}; P.guides.forEach(g => G[g.v] = g);
    const occ = {};
    const add = (u, v) => { for (let t = u.sc; t <= u.ec; t++) { const m = occ[v] = occ[v] || {}; (m[t] = m[t] || []).push(u); } };
    const rem = (u, v) => { for (let t = u.sc; t <= u.ec; t++) { const a = occ[v][t]; a.splice(a.indexOf(u), 1); } };
    P.units.forEach(u => { if (u.veh) add(u, u.veh); });
    const capped = new Set(); P.live.filter(r => r.type === 'maxDrives' && r.strength !== 'prefer').forEach(r => P.guides.forEach(g => { if (P.hits(r, g.v)) capped.add(g.v); }));
    const fits = (u, v) => {
      if (capped.has(v)) return false;
      for (let t = u.sc; t <= u.ec; t++) {
        const on = (occ[v] && occ[v][t]) || [];
        if (!on.length) continue;
        if (u.own || on.some(o => o.own || o.lodge !== u.lodge)) return false;
        if (on.reduce((a, o) => a + o.w, 0) + u.w > P.C) return false;
      }
      return true;
    };
    const losing = new Set(P.realloc.map(r => r.v));
    const brokenIds = (u, v) => P.cfg ? P.cfg.broken(u, v).filter(id => P.cfg.w[id]) : [];
    // may u leave guide `from` for guide v without making anything worse (apart from the guest changing guide)?
    const allowed = (u, from, v) => {
      if (v === from || losing.has(v) || !u.cands.includes(v)) return false;
      if (u.avoid && u.avoid.has(v)) return false;
      if (u.req && u.req === from) return false;
      if (G[v].home !== u.lodge && G[from].home === u.lodge) return false;           // no new fill-in away from home
      const was = brokenIds(u, from); if (brokenIds(u, v).some(id => !was.includes(id))) return false;
      if (P.cfg && P.cfg.w.rating && !u.tauk && P.cfg.rating[v] === 4 && P.cfg.rating[from] !== 4) return false;
      if (P.ruleCost(u, v) > P.ruleCost(u, from)) return false;
      return true;
    };
    const movable = u => u.veh && !u.locked && !u.pin;
    P.realloc.forEach(r => {
      const res = { guide: r.guide, v: r.v, wanted: r.left, moved: [], passedOn: [] };
      const list = P.units.filter(u => u.veh === r.v && movable(u) && u.req !== r.v).sort((a, b) => a.s - b.s || a.id - b.id);
      for (const u of list) {
        if (res.moved.length >= r.left) break;
        rem(u, r.v);
        // 1. straight to a free, suitable guide (cheapest first)
        const direct = u.cands.filter(v => allowed(u, r.v, v) && fits(u, v)).sort((a, b) => xCost(P, W, G, u, a) - xCost(P, W, G, u, b) || a - b);
        let done = false;
        if (direct.length) { u.veh = direct[0]; add(u, u.veh); done = true; }
        // 2. or pass one of that guide's bookings on to a third guide
        if (!done) {
          const vs = u.cands.filter(v => allowed(u, r.v, v)).sort((a, b) => xCost(P, W, G, u, a) - xCost(P, W, G, u, b) || a - b);
          for (const v of vs) {
            const block = P.units.filter(o => o.veh === v && o.sc <= u.ec && o.ec >= u.sc);
            if (block.length !== 1 || !movable(block[0])) continue;
            const w = block[0];
            if (w.req === v) continue;
            rem(w, v);
            if (!fits(u, v)) { add(w, v); continue; }
            add(u, v);
            const zs = w.cands.filter(z => z !== r.v && allowed(w, v, z) && fits(w, z)).sort((a, b) => xCost(P, W, G, w, a) - xCost(P, W, G, w, b) || a - b);
            if (!zs.length) { rem(u, v); add(w, v); continue; }
            w.veh = zs[0]; add(w, w.veh); u.veh = v; done = true;
            res.passedOn.push({ key: w.key, name: w.b.name, arr: w.b.arr, from: G[v].guide, to: G[w.veh].guide });
            break;
          }
        }
        if (done) res.moved.push({ key: u.key, name: u.b.name, arr: u.b.arr, to: G[u.veh].guide });
        else add(u, r.v);
      }
      out.push(res);
    });
    return out;
  }

  // ---------- model ----------
  function buildLP(P, W, opts) {
    opts = opts || {};
    W = Object.assign({}, WEIGHTS, W || {});
    const G = {}; P.guides.forEach(g => G[g.v] = g);
    const obj = [], cons = [], bins = [], xNames = [], hNames = [];
    const wrap = parts => { const out = []; for (let i = 0; i < parts.length; i += 40) out.push(parts.slice(i, i + 40).join('')); return out.join('\n  '); };
    const line = (name, terms, tail) => ' ' + name + ':' + wrap(terms) + ' ' + tail;
    const fmt = (c, n) => (c < 0 ? ' - ' : ' + ') + (Math.abs(c) === 1 ? '' : +Math.abs(c).toFixed(4) + ' ') + n;
    const cover = {}; // `${v}|${t}|${l}` -> [unit ids]
    P.units.forEach(u => {
      const row = [];
      bins.push('h' + u.id); obj.push(fmt(holdCost(P, W, u), 'h' + u.id)); hNames.push('h' + u.id);
      u.cands.forEach(v => {
        const x = 'x' + u.id + '_' + v; bins.push(x); row.push(' + ' + x); xNames.push(x);
        const c = xCost(P, W, G, u, v);
        if (c) obj.push(fmt(c, x));
        for (let t = u.sc; t <= u.ec; t++) { const k = v + '|' + t + '|' + u.lodge; (cover[k] = cover[k] || []).push(u); }
      });
      cons.push(line('a' + u.id, row.concat([' + h' + u.id]), '= 1'));
    });
    const zByVT = {}, zByV = {}, zMeta = [];
    Object.keys(cover).forEach(k => {
      const [v, t, l] = k.split('|'); const z = 'z' + v + '_' + t + '_' + l; const us = cover[k];
      bins.push(z); obj.push(fmt(W.vehicleDrive, z)); zMeta.push([z, +v, +t, +l]);
      cons.push(line('c' + v + '_' + t + '_' + l, us.map(u => fmt(u.w, 'x' + u.id + '_' + v)).concat([fmt(-P.C, z)]), '<= 0'));
      (zByVT[v + '|' + t] = zByVT[v + '|' + t] || []).push(z); (zByV[v] = zByV[v] || []).push(z);
    });
    Object.keys(zByVT).forEach(k => { if (zByVT[k].length > 1) cons.push(line('l' + k.replace('|', '_'), zByVT[k].map(z => ' + ' + z), '<= 1')); });
    // workload balance (exact drives via z)
    Object.keys(zByV).forEach(v => cons.push(line('d' + v, zByV[v].map(z => ' + ' + z).concat([' - Dmax']), '<= 0')));
    obj.push(fmt(W.dMax, 'Dmax'));
    // "max drives this month" rules
    const slacks = [], maxMeta = [];
    P.live.filter(r => r.type === 'maxDrives' && +r.n >= 0).forEach(r => Object.keys(zByV).forEach(v => {
      if (!P.hits(r, +v)) return;
      const terms = zByV[v].map(z => ' + ' + z);
      if (r.strength === 'prefer') { const s = 'sm' + r.i + '_' + v; slacks.push(s); terms.push(' - ' + s); obj.push(fmt(500, s)); }
      maxMeta.push({ v: +v, n: +r.n, slack: r.strength === 'prefer' ? 'sm' + r.i + '_' + v : null });
      cons.push(line('m' + r.i + '_' + v, terms, '<= ' + (+r.n)));
    }));
    // Tauk fairness among Bush Lodge guides (rule tabs: counted per group, weighted by the tab's place)
    const tk = {}, perTrip = !!P.cfg, tqMeta = [];
    P.units.forEach(u => { if (u.tauk) u.cands.forEach(v => { if (G[v].home === 1) (tk[v] = tk[v] || []).push(u); }); });
    const tW = P.cfg ? P.cfg.w.tauck : W.taukMax;
    if (Object.keys(tk).length && tW > 0) {
      Object.keys(tk).forEach(v => cons.push(line('t' + v, tk[v].map(u => fmt(perTrip ? 1 : (u.drives || 1), 'x' + u.id + '_' + v)).concat([' - Tmax']), '<= ' + (-G[v].taukBF))));
      obj.push(fmt(tW, 'Tmax'));
      // rule tabs: each extra Tauck group costs more the more a guide already has, so the counts even out (not just the highest)
      if (perTrip) Object.keys(tk).forEach(v => {
        const bf = G[v].taukBF, top = bf + Math.min(tk[v].length, 8);
        for (let k = Math.max(1, bf); k <= top; k++) {
          const s = 'tq' + v + '_' + k; slacks.push(s); obj.push(fmt(+(tW / 10).toFixed(4), s)); tqMeta.push([s, +v, k]);
          cons.push(line('q' + v + '_' + k, tk[v].map(u => ' + x' + u.id + '_' + v).concat([' - ' + s]), '<= ' + (k - bf)));
        }
      });
    }
    // Earth Lodge Ranger fairness: spread Earth Lodge drives evenly over the listed rangers
    const er = {};
    if (P.cfg && P.cfg.earth.size && P.cfg.w.earth > 0) {
      P.units.forEach(u => { if (u.lodge === 2) u.cands.forEach(v => { if (P.cfg.earth.has(v)) (er[v] = er[v] || []).push(u); }); });
      if (Object.keys(er).length) {
        Object.keys(er).forEach(v => cons.push(line('e' + v, er[v].map(u => fmt(Math.max(1, u.drives), 'x' + u.id + '_' + v)).concat([' - Emax']), '<= 0')));
        obj.push(fmt(+(P.cfg.w.earth / 40).toFixed(4), 'Emax'));
      }
    }
    if (opts.maxHolds !== undefined && hNames.length) cons.push(line('hc', hNames.map(h => ' + ' + h), '<= ' + opts.maxHolds));
    const objective = opts.holdOnly ? hNames.map(h => ' + ' + h) : obj;
    const lp = 'Minimize\n obj:' + wrap(objective.length ? objective : [' + Dmax']) + '\nSubject To\n' + cons.join('\n') +
      '\nBounds\n Dmax >= 0\n Tmax >= 0\n Emax >= 0\n' + slacks.map(s => ' ' + s + ' >= 0\n').join('') + 'Binary\n ' + wrap(bins.map(b => ' ' + b)) + '\nEnd\n';
    return { lp, nVars: bins.length + 3, nCons: cons.length, xNames, hNames, zMeta, maxMeta, perTrip, tkMeta: Object.keys(tk).map(v => ({ v: +v, bf: G[v].taukBF })),
      erMeta: Object.keys(er).map(v => +v), tqMeta };
  }

  // Starting roster for the solver, from an allocation (e.g. the quick allocation)
  function startValues(P, M) {
    const s = {};
    P.units.forEach(u => { s['h' + u.id] = u.veh ? 0 : 1; u.cands.forEach(v => { s['x' + u.id + '_' + v] = u.veh === v ? 1 : 0; }); });
    const used = {}; P.units.forEach(u => { if (u.veh) for (let t = u.sc; t <= u.ec; t++) used[u.veh + '|' + t + '|' + u.lodge] = 1; });
    const per = {};
    M.zMeta.forEach(([z, v, t, l]) => { const on = used[v + '|' + t + '|' + l] ? 1 : 0; s[z] = on; per[v] = (per[v] || 0) + on; });
    s.Dmax = Math.max(0, ...Object.values(per));
    s.Tmax = Math.max(0, ...M.tkMeta.map(k => k.bf + P.units.filter(u => u.veh === k.v && u.tauk).reduce((a, u) => a + (M.perTrip ? 1 : (u.drives || 1)), 0)));
    (M.tqMeta || []).forEach(([n, v, k]) => { const t = (P.guides[v - 1].taukBF || 0) + P.units.filter(u => u.veh === v && u.tauk).length; s[n] = Math.max(0, t - k); });
    s.Emax = Math.max(0, ...(M.erMeta || []).map(v => P.units.filter(u => u.veh === v && u.lodge === 2).reduce((a, u) => a + Math.max(1, u.drives), 0)));
    M.maxMeta.forEach(m => { if (m.slack) s[m.slack] = Math.max(s[m.slack] || 0, (per[m.v] || 0) - m.n); });
    return s;
  }
  // Solve with a persistent HiGHS model, seeded with a starting roster. Returns the names of chosen x variables.
  function solveWithHighs(highs, M, start, options) {
    const m = highs.createModel({ format: 'lp', data: M.lp });
    try {
      m.options.set(Object.assign({ output_flag: false }, options || {}));
      if (start) {
        const idx = [], vals = [];
        Object.keys(start).forEach(n => { const i = m.getColByName(n); if (i >= 0) { idx.push(i); vals.push(start[n]); } });
        try { m.setSolution({ indices: Int32Array.from(idx), values: Float64Array.from(vals) }); } catch (e) { /* start not accepted: solve from scratch */ }
      }
      m.run();
      const code = m.getModelStatus(), sol = m.getSolution(), cv = sol && sol.colValue;
      const chosen = [];
      if (cv && cv.length) M.xNames.forEach(n => { const i = m.getColByName(n); if (i >= 0 && cv[i] > 0.5) chosen.push(n); });
      return { code, status: code === 7 ? 'Optimal' : code === 13 ? 'Time limit reached' : 'Status ' + code, chosen, objective: cv && cv.length ? m.getObjectiveValue() : null };
    } finally { if (m.dispose) m.dispose(); }
  }

  // Two-step search: (1) fit as many guests as possible, (2) best roster without putting anyone else on hold.
  function solveTwoStep(highs, P, W, limit, onStep) {
    const t0 = Date.now(), left = () => Math.max(5, limit - (Date.now() - t0) / 1000);
    greedy(P); improve(P, W);
    let best = P.units.map(u => u.veh), steps = [];
    const apply = names => { const s = new Set(names); P.units.forEach(u => { u.veh = 0; u.cands.forEach(v => { if (s.has('x' + u.id + '_' + v)) u.veh = v; }); }); };
    const valid = names => { const per = {}; names.forEach(n => { const u = +n.slice(1).split('_')[0]; per[u] = (per[u] || 0) + 1; }); return Object.values(per).every(c => c === 1); };
    const holds = () => P.units.filter(u => !u.veh).length;
    if (holds() > 0) {
      if (onStep) onStep('Fitting every guest in');
      const M1 = buildLP(P, W, { holdOnly: true });
      const r1 = solveWithHighs(highs, M1, startValues(P, M1), { time_limit: Math.max(5, limit * 0.35), mip_rel_gap: 0 });
      steps.push(r1.status);
      if (r1.chosen.length && valid(r1.chosen)) { const before = holds(); apply(r1.chosen); if (holds() <= before) { improve(P, W); best = P.units.map(u => u.veh); } else P.units.forEach((u, i) => u.veh = best[i]); }
    }
    if (onStep) onStep('Balancing the roster');
    const H = holds();
    const M2 = buildLP(P, W, { maxHolds: H });
    const r2 = solveWithHighs(highs, M2, startValues(P, M2), { time_limit: left(), mip_rel_gap: 0.002 });
    steps.push(r2.status);
    if (r2.chosen.length && valid(r2.chosen)) apply(r2.chosen); else P.units.forEach((u, i) => u.veh = best[i]);
    improve(P, W);
    if (P.realloc && P.realloc.length && onStep) onStep('Reallocating guests');
    const realloc = reallocate(P, W);
    const chosen = []; P.units.forEach(u => { if (u.veh) chosen.push('x' + u.id + '_' + u.veh); });
    return { chosen, realloc, status: r2.code === 7 ? 'Optimal' : (r2.code === 13 ? 'Time limit reached' : steps.join(' / ')), secs: (Date.now() - t0) / 1000, nVars: M2.nVars };
  }

  // ---------- interpretation ----------
  function interpret(P, cols, solveInfo) {
    const G = {}; P.guides.forEach(g => G[g.v] = g);
    if (Array.isArray(cols)) { const o = {}; cols.forEach(n => o[n] = 1); cols = o; }
    const get = n => cols && cols[n] ? (cols[n].Primal !== undefined ? cols[n].Primal : cols[n]) : 0;
    P.units.forEach(u => { u.veh = 0; u.cands.forEach(v => { if (get('x' + u.id + '_' + v) > 0.5) u.veh = v; }); });
    return finish(P, solveInfo);
  }
  function finish(P, solveInfo) {
    const G = {}; P.guides.forEach(g => G[g.v] = g);
    // lanes
    const byVeh = {};
    P.units.forEach(u => (byVeh[u.veh] = byVeh[u.veh] || []).push(u));
    const lanesNeeded = {};
    Object.keys(byVeh).forEach(v => {
      const ends = [];
      byVeh[v].slice().sort((a, b) => a.s - b.s || a.id - b.id).forEach(u => {
        let l = ends.findIndex(e => e < u.s);
        if (l < 0) { l = ends.length; ends.push(0); }
        ends[l] = u.e; u.lane = l + 1;
      });
      lanesNeeded[v] = ends.length;
    });
    // issues
    const issues = [];
    P.units.forEach(u => {
      const who = u.b.name + ' (' + fmtDay(u.b.arr) + ' - ' + fmtDay(u.b.dep) + ', ' + LODGES[u.lodge - 1] + ')';
      if (!u.veh) {
        const ideas = [];
        P.guides.forEach(g => {
          if (!g.guide || !g.active || !(g.home === u.lodge || g.home === 1)) return;
          let blocked = 0, why = new Set();
          for (let t = u.sc; t <= u.ec; t++) if (P.status[g.v][t] > 0) { blocked++; why.add(P.status[g.v][t]); }
          if (blocked && !why.has(4)) {
            const busy = P.units.some(o => o.veh === g.v && o.s <= u.e && o.e >= u.s);
            if (!busy) ideas.push(g.guide + ' (' + (why.has(3) ? 'leave' : 'day off') + ')');
          }
        });
        issues.push({ level: 'hold', unit: u, text: who + ' - no guide free' + (u.n > 1 ? ' for vehicle ' + u.k + ' of ' + u.n : '') + '.',
          fix: ideas.length ? 'Would fit if one of these came in: ' + ideas.slice(0, 4).join(', ') + '.' : 'Every suitable guide is driving or in training. Consider raising the vehicle limit or a relief guide.' });
      } else {
        const fixedAs = u.locked ? 'already under way with ' : 'pinned to ';
        if (u.pin && u.veh !== u.pin) issues.push({ level: 'warn', unit: u, text: who + ' - ' + fixedAs + G[u.pin].guide + ' but that clashes; moved to ' + G[u.veh].guide + '.' });
        if (u.pin && u.veh === u.pin) { for (let t = u.sc; t <= u.ec; t++) if (P.status[u.veh][t] > 0) { issues.push({ level: 'warn', unit: u, text: who + ' - ' + fixedAs + G[u.veh].guide + ', who is marked unavailable on part of the stay (check the Leave sheet).' }); break; } }
        if (u.req && u.veh !== u.req) issues.push({ level: 'warn', unit: u, text: who + ' - requested ' + G[u.req].guide + (u.tauk && G[u.req].home !== 1 ? ', but only Bush Lodge guides drive Tauck' : ', who is not free') + '; given to ' + G[u.veh].guide + '.' });
        if ((lanesNeeded[u.veh] || 0) > 6 && u.lane > 6) issues.push({ level: 'warn', unit: u, text: who + ' - more than 6 parties at once on ' + G[u.veh].guide + '.' });
      }
    });
    const drv = {}; P.units.forEach(u => { if (u.veh) { const s = drv[u.veh] = drv[u.veh] || new Set(); for (let t = u.sc; t <= u.ec; t++) s.add(t); } });
    P.units.forEach(u => {
      if (!u.veh) return;
      const who = u.b.name + ' (' + fmtDay(u.b.arr) + ')', gn = G[u.veh].guide;
      P.live.forEach(r => {
        if (P.blocks(r, u, u.veh)) issues.push({ level: 'warn', unit: u, text: who + ' - rule ' + (r.strength === 'prefer' ? 'bent' : 'overridden by pin') + ': ' + describe(r) + ' (given to ' + gn + ').' });
        if (r.type === 'priority' && r.level === 'last' && !u.tauk && P.hits(r, u.veh) && u.veh !== u.pin && u.veh !== u.req) issues.push({ level: 'info', unit: u, text: who + ' - last-resort guide ' + gn + ' used: nobody else could take it.' });
        if (r.type === 'prefer' && P.matches(r, u.b) && !P.hits(r, u.veh)) issues.push({ level: 'info', unit: u, text: who + ' - ' + describe(r) + ', but they were not free; given to ' + gn + '.' });
      });
    });
    P.live.filter(r => r.type === 'maxDrives').forEach(r => P.guides.forEach(g => { const n = drv[g.v] ? drv[g.v].size : 0; if (P.hits(r, g.v) && g.guide && n > +r.n) issues.push({ level: 'warn', text: g.guide + ' has ' + n + ' drives - rule ' + (r.strength === 'prefer' ? 'bent' : 'broken by pins') + ': ' + describe(r) + '.' }); }));
    P.allRules.filter(r => r.on !== false && r.missing).forEach(r => issues.push({ level: 'input', text: 'Rule ignored - guide not in this workbook: ' + describe(r) + '.' }));
    if (P.cfg) {
      const NAMES = {}; TABS.forEach(t => NAMES[t.id] = t.name);
      // why a better-suited guide did not get a vehicle-load
      const whyNot = (u, x) => {
        for (let t = u.sc; t <= u.ec; t++) { const st = P.status[x.v][t]; if (st) return st === 4 ? 'was in training then' : st === 2 ? 'was off then' : 'was on leave then'; }
        const busy = P.units.find(o => o.veh === x.v && o.s <= u.e && o.e >= u.s);
        if (busy) return 'was driving ' + busy.b.name;
        if (!u.cands.includes(x.v)) return 'cannot drive at ' + LODGES[u.lodge - 1];
        return 'was free, but using them would have broken a more important rule';
      };
      P.units.forEach(u => {
        if (!u.veh) return;
        const who = u.b.name + ' (' + fmtDay(u.b.arr) + ')', g = G[u.veh];
        P.cfg.broken(u, u.veh).forEach(id => {
          if (!P.cfg.w[id]) return;
          let why = '';
          if (id === 'earth') why = g.guide + ' is not on the Earth Lodge Ranger list';
          if (id === 'nongroup') why = g.guide + ' is a non group guide but drives this ' + u.n + '-vehicle group';
          if (id === 'lang') { const sp = P.guides.filter(x => P.cfg.langs[x.v] && P.cfg.langs[x.v].has(u.lang)); why = 'needs ' + u.lang + ' but ' + g.guide + ' does not speak it' + (sp.length ? ' (' + sp.map(x => x.guide + ' ' + whyNot(u, x)).join('; ') + ')' : ' (no guide is listed for ' + u.lang + ')'); }
          if (id === 'photo') { const pg = P.guides.filter(x => P.cfg.photo.has(x.v)); why = 'photographic guests, but ' + g.guide + ' is not on the Photographic list (' + pg.map(x => x.guide + ' ' + whyNot(u, x)).join('; ') + ')'; }
          issues.push({ level: 'warn', unit: u, text: who + ' - rule ' + P.cfg.pos(id) + ' "' + NAMES[id] + '" broken: ' + why + '.' });
        });
        if (P.cfg.w.rating && !u.tauk && P.cfg.rating[u.veh] === 4 && u.veh !== u.pin && u.veh !== u.req) issues.push({ level: 'info', unit: u, text: who + ' - rating 4 (last resort) guide ' + g.guide + ' used.' });
      });
    }
    ((solveInfo && solveInfo.realloc) || []).forEach(r => {
      const n = r.moved.length, left = r.wanted - n;
      const list = r.moved.map(m => m.name + ' (' + fmtDay(m.arr) + ') to ' + m.to).join('; ');
      const passed = r.passedOn.length ? ' To make room, ' + r.passedOn.map(m => m.name + ' (' + fmtDay(m.arr) + ') went from ' + m.from + ' to ' + m.to).join('; ') + '.' : '';
      issues.push({ level: 'info', text: 'Reallocate guests: ' + n + ' of ' + r.wanted + ' moved away from ' + r.guide + (n ? ' - ' + list + '.' : '.') + passed,
        fix: left > 0 ? left + ' still to go: no other guide could take ' + (left > 1 ? 'them' : 'it') + ' without breaking a rule or putting someone on hold. It will try again next time you optimise.' : r.guide + ' is done and comes off the list.' });
    });
    P.bookingInfo.forEach(i => { if (i.problem && i.problem !== 'Outside this month') issues.push({ level: 'input', text: i.b.name + ' (row ' + i.b.row + ') - ' + i.problem + '.' }); });
    // per guide stats
    const stats = P.guides.map(g => {
      const on = new Set(); let tauk = 0, trips = 0, away = 0, earth = 0;
      P.units.forEach(u => { if (u.veh === g.v) { for (let t = u.sc; t <= u.ec; t++) on.add(t); if (u.tauk) { tauk += u.drives; trips++; } if (g.home !== u.lodge) away += u.drives; if (u.lodge === 2) earth += u.drives; } });
      return { g, drives: on.size, tauk, taukTrips: trips, taukYTD: g.taukBF + (P.cfg ? trips : tauk), away, earth };
    });
    const held = P.units.filter(u => !u.veh);
    return { P, lanesNeeded, issues, stats, held, solveInfo,
      summary: { locked: P.units.filter(u => u.locked).length, bookings: P.bookingInfo.filter(i => i.units.length).length, units: P.units.length, allocated: P.units.length - held.length,
        hold: held.length, reqMet: P.units.filter(u => u.req && u.veh === u.req).length, reqTotal: P.units.filter(u => u.req).length,
        fillIns: P.units.filter(u => u.veh && G[u.veh].home !== u.lodge).length } };
  }

  // Greedy allocation (instant first answer, and fallback if the solver cannot run)
  function greedy(P) {
    const G = {}; P.guides.forEach(g => G[g.v] = g);
    const load = {}; // v -> t -> {lodge, w}
    const fits = (u, v) => {
      for (let t = u.sc; t <= u.ec; t++) { const o = load[v] && load[v][t]; if (o && (o.lodge !== u.lodge || o.w + u.w > P.C)) return false; }
      return true;
    };
    const order = P.units.slice().sort((a, b) => (b.pin ? 1 : 0) - (a.pin ? 1 : 0) || (b.req ? 1 : 0) - (a.req ? 1 : 0) || (b.own - a.own) || (b.drives - a.drives) || a.id - b.id);
    const drives = {}, slots = {}, taukSoFar = {};
    const caps = {}; P.live.filter(r => r.type === 'maxDrives' && r.strength !== 'prefer').forEach(r => P.guides.forEach(g => { if (P.hits(r, g.v)) caps[g.v] = Math.min(caps[g.v] ?? Infinity, +r.n); }));
    const capOk = (u, v) => { if (caps[v] === undefined) return true; const s = slots[v] || new Set(); let n = s.size; for (let t = u.sc; t <= u.ec; t++) if (!s.has(t)) n++; return n <= caps[v]; };
    order.forEach(u => {
      let best = 0, bs = Infinity;
      u.cands.forEach(v => {
        if (!fits(u, v) || (v !== u.pin && !capOk(u, v))) return;
        let sc = (G[v].home !== u.lodge ? 1e5 : 0) - (v === u.pin ? 1e7 : 0) - (v === u.req ? 1e6 : 0) - (v === u.prev ? 1e3 : 0) + (drives[v] || 0) + (u.tauk ? (G[v].taukBF + (taukSoFar[v] || 0)) * 2000 : 0) + P.ruleCost(u, v) + (P.cfg ? P.cfg.cost(u, v) : 0);
        if (sc < bs) { bs = sc; best = v; }
      });
      u.veh = best;
      if (best) { load[best] = load[best] || {}; for (let t = u.sc; t <= u.ec; t++) { const o = load[best][t] || { lodge: u.lodge, w: 0 }; o.w += u.w; load[best][t] = o; } drives[best] = (drives[best] || 0) + u.drives; if (u.tauk) taukSoFar[best] = (taukSoFar[best] || 0) + (P.cfg ? 1 : u.drives); const s = slots[best] = slots[best] || new Set(); for (let t = u.sc; t <= u.ec; t++) s.add(t); }
    });
    return finish(P, { status: 'Quick allocation', time: 0 });
  }

  function verify(R) { // independent check of the hard rules
    const P = R.P, bad = [];
    P.units.forEach(u => { if (u.veh && u.veh !== u.pin) P.live.forEach(r => { if (r.strength !== 'prefer' && P.blocks(r, u, u.veh)) bad.push('rule: ' + describe(r) + ' / ' + u.b.name); }); });
    const dv = {}; P.units.forEach(u => { if (u.veh) { const s = dv[u.veh] = dv[u.veh] || new Set(); for (let t = u.sc; t <= u.ec; t++) s.add(t); } });
    P.live.filter(r => r.type === 'maxDrives' && r.strength !== 'prefer').forEach(r => P.guides.forEach(g => { if (P.hits(r, g.v) && dv[g.v] && dv[g.v].size > +r.n && !P.units.some(u => u.pin === g.v)) bad.push('max drives ' + g.guide); }));
    P.guides.forEach(g => {
      for (let t = 1; t <= P.NS; t++) {
        const on = P.units.filter(u => u.veh === g.v && u.sc <= t && u.ec >= t);
        if (!on.length) continue;
        if (on.reduce((a, u) => a + u.pax, 0) > P.C && !(on.length === 1)) bad.push('capacity ' + g.guide + ' slot ' + t);
        if (on.length > 1 && on.some(u => u.own)) bad.push('exclusive shared ' + g.guide + ' slot ' + t);
        if (new Set(on.map(u => u.lodge)).size > 1) bad.push('two lodges ' + g.guide + ' slot ' + t);
        if (P.status[g.v][t] > 0 && on.some(u => u.pin !== g.v)) bad.push('unavailable ' + g.guide + ' slot ' + t);
        if (on.some(u => u.lodge !== g.home && g.home !== 1 && u.req !== g.v && u.pin !== g.v)) bad.push('home lodge ' + g.guide + ' slot ' + t);
        if (g.home !== 1 && on.some(u => u.tauk && u.pin !== g.v)) bad.push('Tauck with non-Bush guide ' + g.guide + ' slot ' + t);
      }
    });
    return bad;
  }

  const LEVEL_NAME = { preferred: 'preferred (allocated ahead of others)', behind: 'behind others (used after the normal team)', last: 'last resort (only when nobody else can)' };
  function ruleGuides(r) { return r.guide === '*' ? ['*'] : (r.guides && r.guides.length) ? r.guides : (r.guide ? [r.guide] : []); }
  function describe(r) {
    const list = ruleGuides(r), every = list[0] === '*', many = every || list.length > 1;
    const names = every ? 'every guide' : list.length ? (list.length === 1 ? list[0] : list.slice(0, -1).join(', ') + ' and ' + list[list.length - 1]) : '?';
    const Who = every ? 'Every guide' : names, q = '"' + (r.text || '') + '"';
    switch (r.type) {
      case 'priority': return (every ? 'Every guide is ' : names + (many ? ' are ' : ' is ')) + (LEVEL_NAME[r.level] || r.level) + ' - Tauk excepted';
      case 'neverLodge': return (every ? 'No guide drives' : names + (many ? ' never drive' : ' never drives')) + ' at ' + (LODGES[+r.lodge - 1] || '?');
      case 'keepOff': return (every ? 'No guide gets' : names + (many ? ' never get' : ' never gets')) + ' bookings containing ' + q;
      case 'only': return 'Bookings containing ' + q + ' only go to ' + names;
      case 'prefer': return 'Bookings containing ' + q + ' go to ' + names + ' where possible';
      case 'maxDrives': return Who + (many && !every ? ' each drive' : ' drives') + ' at most ' + r.n + ' times this month';
      case 'exclusive': return 'Bookings containing ' + q + ' always get their own vehicle';
    }
    return r.type;
  }
  function fmtDay(d) { if (d === null || d === undefined) return '?'; const x = new Date(d * DAY); return x.getUTCDate() + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][x.getUTCMonth()]; }
  function ordinal(n) { const s = (n % 100 >= 11 && n % 100 <= 13) ? 'th' : ['th', 'st', 'nd', 'rd', 'th', 'th', 'th', 'th', 'th', 'th'][n % 10]; return n + s; }
  const DOW = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

  // Roster layout shared by the web view and the Excel export
  function layout(R) {
    const P = R.P, blocks = [];
    const holdLanes = Math.max(3, R.lanesNeeded[0] || 0);
    blocks.push({ hold: true, lanes: holdLanes, rows: holdLanes });
    P.guides.forEach(g => { const lanes = Math.max(4, R.lanesNeeded[g.v] || 0); blocks.push({ g, lanes, rows: lanes + 1 }); });
    const cell = (v, lane, t) => { // text for a lane cell
      const u = P.units.find(x => x.veh === v && x.lane === lane && x.sc <= t && x.ec >= t);
      if (u) return t === u.e ? '---)' : (t === u.s ? '(--- ' + u.label : u.label);
      if (v && lane === 1) { const id = P.adjId[v][t]; if (id && (t === 1 || P.adjId[v][t - 1] !== id)) return P.adjLabel[id] || ''; }
      return '';
    };
    const colour = (v, lane, t) => { // ARGB or ''
      if (v) {
        const st = P.status[v][t]; if (st >= 2) return STATUS_RGB[st];
        const u = P.units.find(x => x.veh === v && x.sc <= t && x.ec >= t); return u ? LODGE_RGB[u.lodge - 1] : '';
      }
      const u = P.units.find(x => x.veh === 0 && x.lane === lane && x.sc <= t && x.ec >= t); return u ? LODGE_RGB[u.lodge - 1] : '';
    };
    const header = [];
    for (let d = 1; d <= P.days; d++) { const dow = new Date((P.monthStart + d - 1) * DAY).getUTCDay(); header.push({ day: DOW[dow], date: ordinal(d) }); }
    const md = new Date(P.monthStart * DAY);
    const title = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'][md.getUTCMonth()] + ' ' + md.getUTCFullYear();
    return { blocks, cell, colour, header, title, LODGE_RGB };
  }

  // ---------- Excel export ----------
  function exportWorkbook(ExcelJS, R) {
    const P = R.P, Lx = layout(R);
    const wb = new ExcelJS.Workbook(); wb.creator = 'Roster optimiser';
    const ws = wb.addWorksheet('Roster', { views: [{ state: 'frozen', xSplit: 1, ySplit: 3, zoomScale: 40 }] });
    const font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF000000' } };
    const med = { style: 'medium' };
    ws.getColumn(1).width = 20.83;
    for (let t = 1; t <= P.NS; t++) ws.getColumn(t + 1).width = 20.83;
    ws.mergeCells(1, 1, 3, 1);
    const a1 = ws.getCell(1, 1); a1.value = Lx.title; a1.font = Object.assign({}, font, { size: 14 }); a1.alignment = { horizontal: 'center', vertical: 'middle' };
    for (let d = 1; d <= P.days; d++) {
      const am = 2 * d, pm = 2 * d + 1;
      ws.getCell(1, am).value = Lx.header[d - 1].day; ws.getCell(1, pm).value = Lx.header[d - 1].date;
      ws.mergeCells(2, am, 3, am); ws.mergeCells(2, pm, 3, pm);
      ws.getCell(2, am).value = 'AM'; ws.getCell(2, pm).value = 'PM';
      [am, pm].forEach(c => [1, 2].forEach(r => { const x = ws.getCell(r, c); x.font = font; x.alignment = { horizontal: 'center', vertical: 'middle' };
        x.border = { left: c === am ? med : { style: 'thin' }, right: c === pm ? med : undefined, top: med, bottom: med }; }));
    }
    let r = 4;
    Lx.blocks.forEach(B => {
      const v = B.hold ? 0 : B.g.v, r0 = r;
      for (let i = 0; i < B.rows; i++) {
        const isNotes = !B.hold && i === B.rows - 1;
        ws.getRow(r).height = 16;
        for (let t = 1; t <= P.NS; t++) {
          const c = ws.getCell(r, t + 1);
          if (!isNotes) { const txt = Lx.cell(v, i + 1, t); if (txt) c.value = txt; }
          const col = B.hold ? Lx.colour(0, i + 1, t) : Lx.colour(v, 1, t);
          if (col) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: col } };
          c.font = font;
          c.border = { left: t % 2 === 1 ? med : undefined, top: i === 0 ? med : undefined, bottom: i === B.rows - 1 ? med : undefined };
        }
        r++;
      }
      // column A
      const A = ws.getCell(r0, 1);
      if (B.hold) { ws.mergeCells(r0, 1, r - 1, 1); A.value = 'On Hold'; }
      else {
        ws.getCell(r0, 1).value = B.g.guide || null; ws.getCell(r0 + 1, 1).value = B.g.tracker || null; ws.getCell(r - 1, 1).value = B.g.vehicle || null;
        for (let rr = r0; rr < r; rr++) ws.getCell(rr, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: LODGE_RGB[B.g.home - 1] } };
      }
      for (let rr = r0; rr < r; rr++) { const c = ws.getCell(rr, 1); c.font = font; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        c.border = { left: med, right: med, top: rr === r0 ? med : undefined, bottom: rr === r - 1 ? med : undefined }; }
    });
    // Allocations sheet
    const al = wb.addWorksheet('Allocations', { views: [{ state: 'frozen', ySplit: 1 }] });
    al.columns = [{ header: 'Booking', key: 'n', width: 28 }, { header: 'Guests', key: 'p', width: 8 }, { header: 'Lodge', key: 'l', width: 18 },
      { header: 'Arrival', key: 'a', width: 12 }, { header: 'Departure', key: 'd', width: 12 }, { header: 'Vehicle', key: 'k', width: 9 },
      { header: 'Guide', key: 'g', width: 18 }, { header: 'Vehicle code', key: 'vc', width: 12 }, { header: 'Note', key: 'x', width: 50 }];
    P.units.forEach(u => {
      const g = u.veh ? P.guides[u.veh - 1] : null;
      const note = R.issues.filter(i => i.unit === u).map(i => i.text.split(' - ').slice(1).join(' - ')).join(' ');
      al.addRow({ n: u.label, p: u.pax, l: LODGES[u.lodge - 1], a: fmtDay(u.b.arr), d: fmtDay(u.b.dep), k: u.n > 1 ? u.k + ' of ' + u.n : '',
        g: g ? g.guide : 'ON HOLD', vc: g ? g.vehicle : '', x: note });
    });
    al.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    al.getRow(1).eachCell(c => c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B1433' } });
    al.eachRow((row, i) => { if (i > 1) { const l = row.getCell(3).value; const ix = LODGES.indexOf(l); if (ix >= 0) row.getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: LODGE_RGB[ix] } }; if (row.getCell(7).value === 'ON HOLD') row.getCell(7).font = { bold: true, color: { argb: 'FFC00000' } }; } });
    // Guides summary
    const gs = wb.addWorksheet('Guide totals');
    gs.columns = [{ header: 'Guide', width: 18 }, { header: 'Home lodge', width: 18 }, { header: 'Drives this month', width: 18 }, { header: 'Drives away from home lodge', width: 26 },
      { header: 'Tauk drives this month', width: 22 }, { header: 'Tauk drives YTD', width: 16 }];
    R.stats.filter(s => s.g.guide).forEach(s => gs.addRow([s.g.guide, LODGES[s.g.home - 1], s.drives, s.away, s.tauk, s.taukYTD]));
    gs.getRow(1).font = { bold: true };
    // Issues
    const rs = wb.addWorksheet('Rules');
    rs.columns = [{ header: 'Rule', width: 80 }, { header: 'Strength', width: 12 }, { header: 'Status', width: 12 }, { header: 'Note', width: 40 }];
    P.allRules.forEach(r => rs.addRow([describe(r), r.type === 'priority' || r.type === 'prefer' || r.type === 'exclusive' ? '' : (r.strength === 'prefer' ? 'Prefer' : 'Must'), r.on === false ? 'Muted' : (r.missing ? 'Ignored' : 'Active'), r.note || '']));
    rs.getRow(1).font = { bold: true };
    const is = wb.addWorksheet('Issues');
    is.columns = [{ header: 'Type', width: 12 }, { header: 'Issue', width: 90 }, { header: 'Suggestion', width: 70 }];
    R.issues.forEach(i => is.addRow([i.level === 'hold' ? 'On hold' : i.level === 'input' ? 'Input' : i.level === 'warn' ? 'Check' : 'Info', i.text, i.fix || '']));
    is.getRow(1).font = { bold: true };
    return wb;
  }

  function allocationMap(R) { const m = {}; R.P.units.forEach(u => { if (u.veh) m[u.key] = R.P.guides[u.veh - 1].guide; }); return m; }

  const api = { LODGES, LODGE_RGB, STATUS_RGB, WEIGHTS, readWorkbook, prepare, buildLP, interpret, greedy, verify, layout, exportWorkbook, allocationMap, fmtDay, describe, ruleGuides, startValues, solveWithHighs, solveTwoStep, improve, reallocate, REALLOC, TABS, LANGUAGES, TIER_WEIGHTS, defaultConfig, normConfig, configToRows, configFromRows, readBook, gridSheet, prevFromBookings, optimisedColumn, rulesToRows, rulesFromRows, phoneRows, RULE_COLS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.RosterEngine = api;
})(typeof self !== 'undefined' ? self : this);
