/* Runs the optimiser off the main thread.
   In: {input, rules, prev, limit}. Out: {step} progress messages, then {ok, chosen, status, secs, nVars} or {ok:false, error}. */
let ready = null;
function load() {
  if (!ready) {
    ready = (async () => {
      importScripts(new URL('highs.js', self.location).href, new URL('engine.js', self.location).href);
      const res = await fetch(new URL('highs.wasm', self.location).href);
      if (!res.ok) throw new Error('Could not load the solver (' + res.status + ')');
      return Module({ wasmBinary: await res.arrayBuffer() });
    })();
  }
  return ready;
}
self.onmessage = async (e) => {
  try {
    const highs = await load();
    if (e.data.warmup) { self.postMessage({ ok: true, warm: true }); return; }
    const E = self.RosterEngine;
    const P = E.prepare(e.data.input, e.data.prev, e.data.rules, e.data.config, e.data.opts);
    const r = E.solveTwoStep(highs, P, null, e.data.limit, step => self.postMessage({ step }));
    self.postMessage({ ok: true, chosen: r.chosen, realloc: r.realloc, status: r.status, secs: r.secs, nVars: r.nVars });
  } catch (err) {
    self.postMessage({ ok: false, error: String(err && err.message || err) });
  }
};
