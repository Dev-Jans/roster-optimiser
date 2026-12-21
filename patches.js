/* Workbook updates for the Roster Allocator.
   Each patch makes one targeted change to the open workbook. It checks the exact formulas it expects
   and leaves anything else alone, so changes the user has made are never overwritten.
   Works in the add-in (window.RosterPatches) and in Node tests (module.exports). */
(function (root) {
  'use strict';
  const LATEST = '2026.12.21-2';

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
    }
  ];

  const api = { LATEST, PATCHES, tauckFormula, TAUCK_RE };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.RosterPatches = api;
})(typeof self !== 'undefined' ? self : this);
