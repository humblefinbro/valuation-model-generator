// Forecast modules: how the revenue of one segment is built from operating data. The rest of the model does not change.
// Without operating data for the latest actual period a segment grows by a percentage, whatever module is chosen.
globalThis.VG = globalThis.VG || {};
{
const VG = globalThis.VG;
// kind: stock = units at period end, flow = volume in the period, prop = marketing sales and backlog. k: units per typed unit. days: periods per year in the price.
const MODS = {
  gen: { t: 'General: growth in revenue' },
  ship: { t: 'Shipping, heavy equipment and other fleets', kind: 'stock', q: 'Units in operation at period end', util: 1, days: 365, k: 1, pw: 'rate per working day', pu: c => `${c} per unit per working day`, xu: 'added unit' },
  mine: { t: 'Mining and plantations', kind: 'flow', q: 'Sales volume, thousand tonnes', days: 1, k: 1000, pw: 'selling price', pu: c => `${c} per tonne`, cap: 'Production capacity per year, thousand tonnes', xu: 'added thousand tonnes of yearly capacity' },
  retail: { t: 'Stores and restaurants', kind: 'stock', q: 'Stores at period end', days: 1, k: 1, inUN: 1, pw: 'sales per store', pu: (c, u) => `${u} per store per year`, xu: 'new store' },
  mfg: { t: 'Manufacturing and consumer goods', kind: 'flow', q: 'Sales volume, thousand units', days: 1, k: 1000, pw: 'selling price', pu: c => `${c} per unit`, cap: 'Production capacity per year, thousand units', xu: 'added thousand units of yearly capacity' },
  telco: { t: 'Telecom and subscriptions', kind: 'stock', q: 'Subscribers at period end, thousand', days: 12, k: 1000, pw: 'ARPU', pu: c => `${c} per subscriber per month`, xu: 'added thousand subscribers' },
  prop: { t: 'Property development', kind: 'prop', pw: 'marketing sales' }
};
const BY_NAME = [['gen', /galangan|shipyard|docking|hotel|perkantoran|office/i], ['ship', /charter|kapal|vessel|shipping|pelayaran|tongkang|barge|alat berat|heavy equipment|sewa (alat|kendaraan)|\brig\b/i], ['mine', /batu ?bara|\bcoal|nikel|nickel|\bemas\b|\bgold\b|timah|tembaga|copper|bauksit|sawit|\bcpo\b|\bpalm|kernel|karet/i], ['telco', /selular|seluler|cellular|broadband|internet|subscri|berlangganan/i], ['prop', /rumah|perumahan|apartemen|apartment|real ?estat|kavling|residen/i], ['retail', /ritel|retail|gerai|\btoko|restoran|restaurant|supermarket|minimarket/i], ['mfg', /semen|cement|\bmi[e]?\b|noodle|minuman|beverage|makanan|rokok|cigarette|kimia|chemical|\bbaja|steel|farmasi|pharma|tekstil|textile|kertas|paper|otomotif/i]];
const BY_SECTOR = [['mine', /\bcoal|gold|metals? (&|and)? ?min|mineral mining|plantation|agricultural/i], ['telco', /telecommunication|wireless/i], ['prop', /real estate (development|management)|propert/i], ['retail', /retail|restaurant|supermarket|department store/i], ['ship', /marine|shipping|transportation/i], ['mfg', /cement|chemical|food|beverage|tobacco|pharma|textile|automotive|household|paper|steel|manufactur/i]];
const find = (list, s) => list.find(x => x[1].test(s))?.[0];
const suggest = (seg, D) => { if (seg === 'Other revenue') return 'gen'; const n = find(BY_NAME, seg); if (n) return n; const s = find(BY_SECTOR, D.sector || '') || 'gen'; return s === 'prop' && /sewa|rent|lease|jasa|service|pengelola/i.test(seg) ? 'gen' : s; };
const UNIT_COST = { ship: /wage|crew|labou?r|repair|maintenance|insurance|upah|gaji|awak|perbaikan|pemeliharaan|asuransi/i, retail: /\brent|sewa/i, mfg: /raw|material|bahan baku/i };
// Adds the module choices to the prepared data set
function modules(P) {
  const { O, D, segs, segV, lastFY, cost, T } = P, tot = segV[lastFY].reduce((a, b) => a + b, 0) || 1;
  P.sug = segs.map(s => suggest(s, D)); P.mods = segs.map((s, i) => MODS[O.mod?.[s]] ? O.mod[s] : P.sug[i]);
  const has = (s, f) => +O.op?.[`${s}|${P.mods[segs.indexOf(s)]}|${f}`]?.[T.act.y] > 0; P.on = segs.map((s, i) => { const M = MODS[P.mods[i]]; return !M.kind ? false : M.kind === 'prop' ? has(s, 'b') && has(s, 's') : has(s, 'q'); });
  // what a cost line can follow: one segment, or all segments that use the same module
  const V = segs.map((_, i) => i).filter(i => ['stock', 'flow'].includes(MODS[P.mods[i]].kind)); P.targets = V.map(i => ({ v: 's:' + segs[i], t: segs[i], ix: [i] }));
  for (const m of new Set(V.map(i => P.mods[i]))) { const ix = V.filter(i => P.mods[i] === m); if (ix.length > 1) P.targets.push({ v: 'm:' + m, t: ix.map(i => segs[i]).join(' + '), ix }); }
  const big = segs.findIndex((_, i) => segV[lastFY][i] / tot >= .8), bm = big >= 0 ? P.mods[big] : null, keys = [...cost.map(c => 'c:' + c), 'oth', 'sell', 'ga'];
  P.cm = {}; P.cmSug = {}; for (const k of keys) { const auto = bm && MODS[bm].kind && (bm === 'mine' ? (k === 'oth' || k[0] === 'c' && !/royalt|iuran/i.test(k)) : UNIT_COST[bm]?.test(k.slice(2))) ? 's:' + segs[big] : 'pct'; P.cmSug[k] = auto; const w = O.cm?.[k] ?? auto, t = P.targets.find(x => x.v === w); if (t) P.cm[k] = t; }
  P.capSug = bm === 'telco' ? 'rev' : 'dep'; P.capm = ['dep', 'rev'].includes(O.capm) ? O.capm : P.capSug;
  P.prop = P.mods.some(m => m === 'prop'); P.adv = {}; for (const p in P.st.BS) P.adv[p] = P.st.BS[p].filter(x => !x.tot && x.g === 'OCL' && /uang muka pelanggan|liabilitas kontrak|pendapatan diterima di ?muka|pendapatan ditangguhkan/i.test(x.l)).reduce((a, x) => a + x.v, 0);
  return P;
}
// Extra driver rows. h = history, j = part actual year, fd = starting formula in a forecast column, ro = never typed
function opRows(P, i, UN) {
  const s = P.segs[i], M = MODS[P.mods[i]], S = P.T.S, I = P.T.I, c = P.D.ccy, K = f => `op:${s}|${P.mods[i]}|${f}`, row = f => `[${K(f)}]`, R = [], add = (f, label, x) => R.push({ k: K(f), op: `${s}|${P.mods[i]}|${f}`, i, sec: 'Revenue', label: `${s}: ${label}`, ...x });
  if (!M.kind) return R; const same = (y, f) => `${y.prev === null ? '' : (y === P.T.F[0] ? P.T.base : y.prev).L}${row(f)}`, N1 = '#,##0.0;(#,##0.0);"-"', NN = '#,##0;(#,##0);"-"';
  const flow = f => ({ j: () => `${I.L}${row(f)}+${S.L}${row(f)}`, fd: y => y === S ? `${I.L}${row(f)}*${S.m}/${I.m}` : same(y, f) }), stock = f => ({ j: () => `${S.L}${row(f)}`, fd: y => same(y, f) });
  if (M.kind === 'prop') { const o = flow('s'); add('s', `marketing sales (${UN})`, { f: NN, need: 1, j: o.j, fd: y => y === S ? o.fd(y) : `${same(y, 's')}*(1+${y.L}[g:${s}])` }); add('b', `backlog at period end, sold but not yet recognised (${UN})`, { f: NN, need: 1, j: y => `Model!${y.L}{UB${i}}`, fd: y => `Model!${y.L}{UB${i}}`, roF: 1 }); add('r', 'revenue recognised, % of opening backlog plus marketing sales', { f: '0.0%;(0.0%);"-"', h: y => `Model!${y.L}{UR${i}}`, j: y => `Model!${y.L}{UR${i}}`, fd: y => y === S ? null : same(y, 'r'), roH: 1, noS: 1 }); return R; }
  add('q', M.q.toLowerCase(), { f: N1, need: 1, ...(M.kind === 'flow' ? flow('q') : stock('q')) }); if (M.util) add('u', 'utilisation (empty = 100%)', { f: '0.0%;(0.0%);"-"', j: y => `IFERROR(Model!${y.L}{UV${i}}/Model!${y.L}{UQ${i}}/${M.days},0)`, fd: y => same(y, 'u') });
  add('p', `${M.pw} (${M.pu(c, UN)})`, { f: '#,##0.00;(#,##0.00);"-"', h: y => `Model!${y.L}{UP${i}}`, j: y => `Model!${y.L}{UP${i}}`, fd: y => `Model!${y.L}{UP${i}}`, ro: 1 });
  if (M.cap) add('c', M.cap.toLowerCase() + ' (optional)', { f: N1, ...stock('c') }); add('x', `expansion capex per ${M.xu} (${UN}, optional)`, { f: '#,##0.00;(#,##0.00);"-"', fd: () => null, noH: 1 });
  return R;
}
Object.assign(VG, { MODS, modules, opRows });
}
