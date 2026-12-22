/* Workbook updates for the Roster Allocator.
   Each patch makes one targeted change to the open workbook. It checks the exact formulas it expects
   and leaves anything else alone, so changes the user has made are never overwritten.
   Works in the add-in (window.RosterPatches) and in Node tests (module.exports). */
(function (root) {
  'use strict';
  const LATEST = '2026.12.22-1';

  // Only Bush Lodge guides drive Tauck: add the condition to the eligibility test of each guide score formula.
  // Matches  OR(<X>=$L<r>,INDEX(<home>,<X>)=$G<r>,INDEX(<home>,<X>)=1)  and appends  ,OR($K<r><>1,INDEX(<home>,<X>)=1)
  const TAUCK_RE = /OR\(([A-Z]{1,3}\$1)=\$L(\d+),INDEX\((Guides!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+),\1\)=\$G\2,INDEX\(\3,\1\)=1\)/;
  function tauckFormula(f) {
    if (typeof f !== 'string' || !f.startsWith('=')) return { status: 'unknown' };
    if (/OR\(\$K\d+<>1,INDEX\(/.test(f)) return { status: 'done' };
    const m = f.match(TAUCK_RE);
    if (!m) return { status: 'unknown' };
    const [all, X, r, home] = m;
    return { status: 'change', formula: f.replace(all, all + ',OR($K' + r + '<>1,INDEX(' + home + ',' + X + ')=1)') };
  }

  // Stand-in trackers come from the lodge the guide is driving out of, then Bush Lodge.
  // In the Engine "tracker#" formula (column BS) the lodge that trackers are matched against becomes the booking's
  // lodge ($G<r>) instead of the guide's home lodge, and the ranking becomes: same lodge 0, Bush Lodge 1, other 2 (x 1,000,000).
  // Excel shows LET names without the "_xlpm." prefix that the file stores, so both spellings are accepted.
  const GL_RE = /,((?:_xlpm\.)?gl),INDEX\(Calc!\$CJ\$\d+:\$CJ\$\d+,\$BG(\d+)\)/;
  const RANK_RE = /\(((?:_xlpm\.)?tl)<>((?:_xlpm\.)?gl)\)\*1000000/g;
  const DONE_RE = /\(\(((?:_xlpm\.)?tl)<>((?:_xlpm\.)?gl)\)\+\(\1<>\2\)\*\(\1<>1\)\)\*1000000/;
  function trackerFormula(f) {
    if (typeof f !== 'string' || !f.startsWith('=')) return { status: 'unknown' };
    if (DONE_RE.test(f) && /,(?:_xlpm\.)?gl,\$G\d+,/.test(f)) return { status: 'done' };
    const m = f.match(GL_RE);
    const ranks = f.match(RANK_RE) || [];
    if (!m || ranks.length !== 2) return { status: 'unknown' };
    const out = f.replace(GL_RE, ',' + m[1] + ',$G' + m[2]).replace(RANK_RE, (all, tl, gl) => '((' + tl + '<>' + gl + ')+(' + tl + '<>' + gl + ')*(' + tl + '<>1))*1000000');
    return { status: 'change', formula: out };
  }

  const PATCHES = [
    {
      id: 'tauck-bush-only',
      title: 'Only Bush Lodge guides drive Tauck',
      detail: 'Adds the Tauck rule to the guide score formulas on the hidden Engine sheet (row 3, filled down to every booking row).',
      // returns {state: 'needed'|'done'|'skip', note, plan}
      async check(ctx) {
        const eng = ctx.workbook.worksheets.getItemOrNullObject('Engine'); eng.load('isNullObject'); await ctx.sync();
        if (eng.isNullObject) return { state: 'skip', note: 'This workbook has no Engine sheet.' };
        const hdr = eng.getRange('R1:BE1'), row3 = eng.getRange('R3:BE3'), used = eng.getUsedRange(true);
        hdr.load('values'); row3.load('formulas'); used.load('rowIndex,rowCount'); await ctx.sync();
        const nums = hdr.values[0];
        if (!nums.every((v, i) => +v === i + 1)) return { state: 'skip', note: 'The Engine score columns are not where expected (R:BE), so nothing was changed.' };
        const lastRow = used.rowIndex + used.rowCount;
        const tail = eng.getRange('R' + lastRow + ':BE' + lastRow); tail.load('formulas'); await ctx.sync();
        const res = row3.formulas[0].map(tauckFormula);
        const tailDone = tail.formulas[0].every(f => tauckFormula(f).status === 'done');
        if (res.every(x => x.status === 'done') && tailDone) return { state: 'done' };
        if (res.every(x => x.status === 'done')) return { state: 'needed', plan: { formulas: res.map(() => null), lastRow } };   // finish an interrupted update
        if (res.some(x => x.status === 'unknown')) {
          const cols = res.map((x, i) => x.status === 'unknown' ? i : -1).filter(i => i >= 0);
          return { state: 'skip', note: cols.length + ' score formula(s) on the Engine sheet differ from the expected design, so nothing was changed. Ask Claude to look at them.' };
        }
        return { state: 'needed', plan: { formulas: res.map(x => x.status === 'done' ? null : x.formula), lastRow } };
      },
      async apply(ctx, plan) {
        const eng = ctx.workbook.worksheets.getItem('Engine');
        const row3 = eng.getRange('R3:BE3'); row3.load('formulas'); await ctx.sync();
        row3.formulas = [plan.formulas.map((f, i) => f || row3.formulas[0][i])];
        await ctx.sync();
        const last = Math.max(4, plan.lastRow);
        eng.getRange('R4:BE' + last).copyFrom(row3, 'Formulas', false, false);
        await ctx.sync();
      }
    },
    {
      id: 'tracker-lodge',
      title: "Stand-in trackers from the lodge being driven",
      detail: "When a guide's own tracker can't go out (or they have none), the stand-in comes from the lodge the guests are staying at; if none is free there, from Bush Lodge. Changes the tracker formula on the hidden Engine sheet (column BS, every booking row).",
      async check(ctx) {
        const eng = ctx.workbook.worksheets.getItemOrNullObject('Engine'); eng.load('isNullObject'); await ctx.sync();
        if (eng.isNullObject) return { state: 'skip', note: 'This workbook has no Engine sheet.' };
        const hdr = eng.getRange('BS1'), g1 = eng.getRange('G1'), row3 = eng.getRange('BS3'), used = eng.getUsedRange(true);
        hdr.load('values'); g1.load('values'); row3.load('formulas'); used.load('rowIndex,rowCount'); await ctx.sync();
        if (String(hdr.values[0][0]).trim().toLowerCase() !== 'tracker#') return { state: 'skip', note: 'This workbook has no stand-in tracker column (Engine BS "tracker#"), so there is nothing to change.' };
        if (String(g1.values[0][0]).trim().toLowerCase() !== 'lodge') return { state: 'skip', note: 'The booking lodge column on the Engine sheet (G) is not where expected, so nothing was changed.' };
        const lastRow = used.rowIndex + used.rowCount;
        const tail = eng.getRange('BS' + lastRow); tail.load('formulas'); await ctx.sync();
        const r3 = trackerFormula(row3.formulas[0][0]), tailDone = trackerFormula(tail.formulas[0][0]).status === 'done';
        if (r3.status === 'done' && tailDone) return { state: 'done' };
        if (r3.status === 'done') return { state: 'needed', plan: { formula: null, lastRow } };      // finish an interrupted update
        if (r3.status === 'unknown') return { state: 'skip', note: 'The tracker formula on the Engine sheet (BS3) differs from the expected design, so nothing was changed. Ask Claude to look at it.' };
        return { state: 'needed', plan: { formula: r3.formula, lastRow } };
      },
      async apply(ctx, plan) {
        const eng = ctx.workbook.worksheets.getItem('Engine');
        const row3 = eng.getRange('BS3');
        if (plan.formula) { row3.formulas = [[plan.formula]]; await ctx.sync(); }
        const last = Math.max(4, plan.lastRow);
        eng.getRange('BS4:BS' + last).copyFrom(row3, 'Formulas', false, false);
        await ctx.sync();
      }
    }
  ];

  const api = { LATEST, PATCHES, tauckFormula, TAUCK_RE, trackerFormula };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.RosterPatches = api;
})(typeof self !== 'undefined' ? self : this);
