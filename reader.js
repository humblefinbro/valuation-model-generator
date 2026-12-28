// Reads IDX XBRL financial statement workbooks in the browser and turns them into one clean data set.
// Nothing here is specific to one company. Works in a browser and in Node (tests).
globalThis.VG = globalThis.VG || {};
{
const VG = globalThis.VG;
const clean = s => (s ?? '').toString().replace(/\s+/g, ' ').trim();
const num = x => { if (typeof x === 'number') return x; let s = clean(x); if (/^\(?-?\d{1,3}(,\d{3})+(\.\d+)?\)?$/.test(s)) s = (s[0] === '(' ? '-' : '') + s.replace(/[(),]/g, ''); return s && /^[-+]?\d*\.?\d+(e[-+]?\d+)?$/i.test(s) ? +s : null; };
const unxml = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&amp;/g, '&');
const colNo = r => { let n = 0; for (const c of r) { const k = c.charCodeAt(0); if (k < 65) break; n = n * 26 + k - 64; } return n - 1; };
const texts = x => [...x.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => unxml(m[1])).join('');

// ---- xlsx container: only the sheets the generator needs are opened
const NEED = /^(1000000|\d(210000|220000|311000|312000|321000|322000|510000|520000)|\d611000.*|\d617000.*|\d670000.*|4(614100|631100|632100))$/;
async function readXlsx(buf, JSZip) {
  let zip;
  try { zip = await JSZip.loadAsync(buf); } catch { throw new Error('This is not a readable .xlsx workbook. A very small file is usually the temporary lock file Excel makes while a workbook is open.'); }
  const get = async p => { const f = zip.file(p); return f ? f.async('string') : ''; };
  const wb = await get('xl/workbook.xml'); if (!wb) throw new Error('This file has no Excel workbook inside.');
  const rels = {}; for (const m of (await get('xl/_rels/workbook.xml.rels')).matchAll(/<Relationship\s[^>]*>/g)) rels[/\bId="([^"]+)"/.exec(m[0])?.[1]] = /Target="([^"]+)"/.exec(m[0])?.[1];
  const names = [...wb.matchAll(/<sheet\s[^>]*>/g)].map(m => ({ name: unxml(/name="([^"]*)"/.exec(m[0])[1]), t: rels[/r:id="([^"]+)"/.exec(m[0])?.[1]] }));
  const sst = []; for (const m of (await get('xl/sharedStrings.xml')).matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) sst.push(m[1] ? texts(m[1]) : '');
  const out = {};
  for (const { name, t } of names) {
    if (!t || !NEED.test(clean(name))) continue;
    const xml = await get(t.startsWith('/') ? t.slice(1) : 'xl/' + t), rows = [];
    for (const r of xml.matchAll(/<row\s([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const row = []; rows[+/\br="(\d+)"/.exec(r[1])[1] - 1] = row;
      for (const c of (r[2] || '').matchAll(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ty = /\bt="(\w+)"/.exec(c[1])?.[1], v = /<v[^>]*>([\s\S]*?)<\/v>/.exec(c[2] || '')?.[1];
        let x = null;
        if (ty === 's') x = v == null ? null : sst[+v]; else if (ty === 'inlineStr') x = texts(c[2] || ''); else if (ty === 'str') x = v == null ? null : unxml(v); else if (ty !== 'e' && v != null) x = +v;
        if (x !== null && x !== '') row[colNo(/\br="([A-Z]+)/.exec(c[1])[1])] = x;
      }
    }
    for (let i = 0; i < rows.length; i++) rows[i] = rows[i] || [];
    out[clean(name)] = rows;
  }
  return { sheets: out, names: names.map(n => n.name) };
}

// ---- one filing: general information, three statements, notes
const isoDate = x => { if (typeof x === 'number') return new Date(Math.round((x - 25569) * 864e5)).toISOString().slice(0, 10); const m = /(\d{4})-(\d{2})-(\d{2})/.exec(x || ''); return m ? m[0] : null; };
const ym = d => d.slice(0, 7);
const addY = (p, n) => (+p.slice(0, 4) + n) + p.slice(4);
const monthsBetween = (a, b) => (+b.slice(0, 4) - +a.slice(0, 4)) * 12 + (+b.slice(5, 7) - +a.slice(5, 7)) + 1;
function parseFiling(wb, fileName) {
  const S = wb.sheets, gi = S['1000000'];
  if (!gi) throw new Error('Sheet 1000000 (general information) is missing, so this does not look like an IDX financial statement workbook.');
  const info = k => { const r = gi.find(r => clean(r[0]).toLowerCase().startsWith(k)); return r ? r[1] ?? null : null; };
  const f = { file: fileName, name: clean(info('nama entitas')), code: clean(info('kode entitas')), industry: clean(info('industri utama')), sector: clean(info('sektor')), sub: clean(info('subindustri')) || clean(info('industri')),
    start: isoDate(info('tanggal awal periode berjalan')), end: isoDate(info('tanggal akhir periode berjalan')), pye: isoDate(info('tanggal akhir tahun sebelum')), cur: clean(info('mata uang pelaporan')), fx: num(info('kurs konversi')), round: clean(info('pembulatan')), audit: clean(info('jenis laporan atas')) };
  // banks have their own model (bank.js). Insurers, finance companies and securities firms are turned away, because no sample file has proven them.
  const fin = /bank|keuangan|financ|asuransi|insur|sekuritas|securit|pembiayaan/i.test(f.industry), g3 = clean(info('subsektor')), bank = fin && !!S['4220000'] && /\bbanks?\b/i.test([g3, clean(info('industri')) === f.industry ? '' : clean(info('industri')), f.sub].join(' ')) && S['4220000'].some(r => /^(giro|tabungan|deposito)( wadiah| wakalah| berjangka)?( mudharabah)? pihak ketiga/i.test(clean(r[0])) && num(r[1]));
  if (fin && !bank) throw Object.assign(new Error(`${f.name || 'This company'} is filed as "${[f.industry, g3].filter(Boolean).join(', ')}". Among financial institutions the generator builds a model for banks only. Insurers, finance companies and securities firms are not supported yet.`), { fi: true });
  if (!f.end || !f.start) throw new Error('The reporting period dates are missing from sheet 1000000.');
  f.ccy = /USD|dollar/i.test(f.cur) ? 'USD' : /IDR|rupiah/i.test(f.cur) || !f.cur ? 'IDR' : (/\b([A-Z]{3})\b/.exec(f.cur) || [])[1] || 'IDR';
  f.mult = /ribu|thousand/i.test(f.round) ? 1e3 : /juta|million/i.test(f.round) ? 1e6 : /miliar|milyar|billion/i.test(f.round) ? 1e9 : 1;
  f.months = monthsBetween(f.start, f.end); f.per = ym(f.end);
  f.bsPrior = f.pye ? ym(f.pye) : f.months >= 12 ? addY(f.per, -1) : null;
  const pick = cands => { let best = null, bn = 1; for (const n in S) if (cands.includes(n.slice(1, 7)) && n.length === 7) { const k = S[n].reduce((a, r) => a + (num(r[1]) !== null || num(r[2]) !== null ? 1 : 0), 0); if (k > bn) { bn = k; best = n; } } return best; };
  const lines = sh => { const seen = {}; let i = 0; return (S[sh] || []).map(r => { i++; const l = clean(r[0]); if (!l || /^\[\d/.test(l)) return null; seen[l] = (seen[l] || 0) + 1; const c = num(r[1]), p = num(r[2]); let en = ''; for (let j = 3; j < r.length; j++) if (typeof r[j] === 'string' && clean(r[j])) { en = clean(r[j]); break; } return { l, n: seen[l], c: c === null ? null : c * f.mult, p: p === null ? null : p * f.mult, en, row: i }; }).filter(Boolean); };
  f.sh = { BS: pick(['210000', '220000']), IS: pick(['311000', '312000', '321000', '322000']), CF: pick(['510000', '520000']) };
  for (const [k, t] of [['BS', 'balance sheet'], ['IS', 'income statement'], ['CF', 'cash flow statement']]) if (!f.sh[k]) throw new Error(`No filled ${t} sheet was found in this file.`);
  if (bank) VG.bankScale(f, S, num);
  // headings are kept because they tell which section a line is in; empty lines are dropped
  f.st = {}; for (const k in f.sh) f.st[k] = lines(f.sh[k]).filter(x => x.c !== null || x.p !== null || (HEAD[k] || []).some(h => h[0].test(nl(x.l))) || bank && k === 'BS' && VG.BANKHEAD.some(h => h.test(nl(x.l))));
  if (bank) for (const k in f.st) f.st[k] = f.st[k].filter(x => x.c || x.p || x.c === null && x.p === null || /^jumlah/i.test(x.l));
  // per share figures must not be scaled
  for (const x of f.st.IS) if (/per saham/i.test(x.l)) { if (x.c !== null) x.c /= f.mult; if (x.p !== null) x.p /= f.mult; }
  const find = re => Object.keys(S).filter(n => re.test(n));
  // revenue by type
  f.seg = { c: [], p: [] };
  for (const n of find(/^\d617000/)) for (const r of S[n]) {
    const l = clean(r[0]); if (!/^Pendapatan (dari (jasa|produk) \d+|jasa lainnya|produk lainnya)$/i.test(l)) continue;
    let j = -1; for (let q = 3; q < r.length; q++) if (/^Pendapatan/i.test(clean(r[q])) && typeof r[q] === 'string') { j = q; break; }
    const v = num(r[2]), dn = clean(r[1]) || (/lainnya/i.test(l) ? 'Lain-lain' : l);
    if (j < 0) { if (v !== null) f.seg.c.push([dn, v * f.mult]); const q = num(r[3]); if (q !== null) f.seg.p.push([dn, q * f.mult]); }
    else { if (v !== null) f.seg.c.push([dn, v * f.mult]); const q = num(r[j + 2]); if (q !== null) f.seg.p.push([clean(r[j + 1]) || (/lainnya/i.test(l) ? 'Lain-lain' : l), q * f.mult]); }
  }
  // cost of revenue by nature
  f.cost = [];
  for (const n of find(/^\d670000/)) for (const x of lines(n)) if (x.c !== null || x.p !== null) f.cost.push(x);
  // fixed asset roll forward: gross cost, land and depreciation charge
  const fa = n => {
    const R = S[n] || [], h = R.find(r => r.some(x => /^Penambahan aset tetap/i.test(clean(x)))); if (!h) return null;
    const add = h.findIndex(x => /^Penambahan aset tetap/i.test(clean(x))); let close = -1; h.forEach((x, i) => { if (/^Aset tetap(, akhir periode)?$/i.test(clean(x)) && i > add) close = i; });
    let sec = '', o = {}; for (const r of R) { if (clean(r[0])) sec = clean(r[0]); const l = clean(r[1]);
      if (/^Nilai perolehan/i.test(sec) && l === 'Aset tetap' && o.gross === undefined) o.gross = num(r[close]);
      if (/^Nilai perolehan/i.test(sec) && l === 'Tanah, dimiliki langsung' && o.land === undefined) o.land = num(r[close]);
      if (/^Akumulasi/i.test(sec) && l === 'Aset tetap' && o.dep === undefined) o.dep = num(r[add]); }
    for (const k in o) o[k] = o[k] === null ? null : o[k] * f.mult; return o; };
  const fs = find(/^\d611000/), py = n => /PY|Prior/i.test(n.slice(7));
  f.fa = { c: fa(fs.find(n => !py(n))), p: fa(fs.find(py)) };
  if (bank) VG.bankNotes(f, S, num);
  return f;
}

// ---- mapping of filed lines to model groups. Order matters. Anything unknown falls back to "other" in its section and is flagged.
const G = {
  BS: { CASH: 'Cash and cash equivalents', RESTR: 'Restricted funds', OFA: 'Short term investments and financial assets', AR: 'Trade receivables', INV: 'Inventories', OCA: 'Other current assets', PPE: 'Fixed assets and other operating assets', INVA: 'Associates and joint ventures', ONCA: 'Other non current assets',
    AP: 'Trade payables', OCL: 'Accruals and other current liabilities', DEBT_ST: 'Short term bank loans', DEBT_CUR: 'Bank loans due within one year', DEBT_LT: 'Long term bank loans', LEASE_CUR: 'Leases due within one year', LEASE_LT: 'Leases, long term', BOND_CUR: 'Bonds and other debt due within one year', BOND_LT: 'Bonds and other debt, long term', PENS: 'Post employment benefits', ONCL: 'Other non current liabilities', CAPITAL: 'Share capital and paid in capital', RE: 'Retained earnings and other equity', NCI: 'Non controlling interests' },
  IS: { REV: 'Revenue', COGS: 'Cost of revenue', COGS_DA: 'Depreciation shown on the income statement', SELL: 'Selling expenses', GA: 'G&A expenses', FININC: 'Finance and investment income', INT: 'Interest and finance cost', FX: 'Foreign exchange gain (loss)', ASSOC: 'Share of associates and joint ventures', OTH: 'Other gains (losses)', OTHX: 'Other expenses', FTAX: 'Final tax', TAX: 'Income tax', DISC: 'Discontinued operations' },
  CF: { CAPEX: 'Capital expenditure', DISP: 'Asset sale proceeds', BORR: 'New borrowing', REPAY: 'Debt repayment', LEASEP: 'Lease payments', DIV: 'Dividends paid', REST: 'Other (kept in the section total)' }
};
const T = { BS: { 'jumlah aset lancar': 'T_CA', 'jumlah aset tidak lancar': 'T_NCA', 'jumlah aset': 'T_ASSETS', 'jumlah liabilitas jangka pendek': 'T_CL', 'jumlah liabilitas jangka panjang': 'T_NCL', 'jumlah liabilitas': 'T_LIAB', 'jumlah ekuitas yang diatribusikan kepada pemilik entitas induk': 'T_EQP', 'jumlah ekuitas': 'T_EQ', 'jumlah liabilitas dan ekuitas': 'T_LE' },
  IS: { 'jumlah laba bruto': 'T_GP', 'jumlah laba (rugi) sebelum pajak penghasilan': 'T_PBT', 'jumlah laba (rugi) dari operasi yang dilanjutkan': 'T_CONT', 'jumlah laba (rugi)': 'T_NI', 'laba (rugi) yang dapat diatribusikan ke entitas induk': 'NIP', 'laba (rugi) yang dapat diatribusikan ke kepentingan non-pengendali': 'NIN', 'jumlah laba rugi komprehensif': 'T_CI' },
  CF: {} };
const cfTot = [[/^jumlah arus kas bersih .*aktivitas operasi/, 'T_CFO'], [/^jumlah arus kas bersih .*aktivitas investasi/, 'T_CFI'], [/^jumlah arus kas bersih .*aktivitas pendanaan/, 'T_CFF'], [/^jumlah kenaikan \(penurunan\) bersih kas/, 'T_NET'], [/^kas dan setara kas arus kas, awal/, 'BEG'], [/^efek perubahan nilai kurs|^kas dan setara kas dari entitas anak|^kenaikan \(penurunan\) kas dan setara kas lainnya/, 'CFXO'], [/^kas dan setara kas arus kas, akhir/, 'END']];
const nl = s => clean(s).toLowerCase();
// returns {g: group, sure: bool}
function mapBS(l, sec) {
  const nc = /tidak lancar/.test(l), due = /jatuh tempo dalam satu tahun|jangka pendek/.test(l);
  const r = (g, sure = true) => ({ g, sure });
  if (sec === 'A') {
    if (/^kas dan setara kas/.test(l)) return r('CASH'); if (/dana yang dibatasi|dana cadangan perawatan/.test(l)) return r('RESTR');
    if (/ventura bersama|entitas asosiasi|metode ekuitas/.test(l)) return r('INVA');
    if (/^uang muka|^biaya dibayar|^pajak dibayar|^klaim|^jaminan/.test(l)) return r(nc ? 'ONCA' : 'OCA');
    if (/^investasi jangka pendek|^aset keuangan/.test(l)) return r(nc ? 'ONCA' : 'OFA');
    if (/^piutang usaha|^wesel tagih|^piutang retensi|^tagihan bruto|^piutang subsidi|^piutang nasabah/.test(l)) return r(nc ? 'ONCA' : 'AR');
    if (/^persediaan|^aset real estat/.test(l)) return r(nc ? 'ONCA' : 'INV'); if (/^aset biologis/.test(l)) return r(nc ? 'PPE' : 'INV');
    if (/^aset tetap|^aset hak guna|^properti investasi|^hutan tanaman|^tanaman perkebunan|^hewan ternak produksi|^aset minyak|^aset eksplorasi|^hak konsesi|^properti pertambangan|^aset ijarah|^biaya pengupasan .*tidak lancar|^biaya mobilisasi .*tidak lancar/.test(l)) return r('PPE');
    if (/^piutang lainnya|^aset non-keuangan lancar|dimiliki untuk (dijual|didis)|^aset pengampunan pajak lancar|^biaya (pengupasan|mobilisasi)|dividen dan bunga/.test(l)) return r('OCA');
    if (/^aset pajak tangguhan|^goodwill|^aset takberwujud|^beban tangguhan|^aset tidak lancar non|^piutang (tidak lancar|dari)|^tanah belum|^aset imbalan|^perkebunan plasma|^agunan/.test(l)) return r('ONCA');
    return null; }
  if (sec === 'E') return /kepentingan non-pengendali/.test(l) ? r('NCI') : /saham biasa|saham preferen|tambahan modal|saham treasuri|uang muka setoran|opsi saham/.test(l) ? r('CAPITAL') : /cadangan|saldo laba|komponen ekuitas|selisih|penjabaran|proforma/.test(l) ? r('RE') : null;
  if (/^utang usaha|^utang proyek/.test(l)) return r('AP');
  if (/imbalan pasca kerja/.test(l)) return r('PENS');
  if (/sewa pembiayaan|pembiayaan konsumen|liabilitas sewa/.test(l)) return r(due ? 'LEASE_CUR' : 'LEASE_LT');
  if (/^utang bank jangka pendek|^utang trust|^liabilitas anjak|^pinjaman jangka pendek/.test(l)) return r('DEBT_ST');
  if (/utang bank/.test(l)) return r(due ? 'DEBT_CUR' : 'DEBT_LT');
  if (/listrik swasta|retensi|pembebasan tanah|kerja sama operasi/.test(l)) return r(due || sec === 'LC' ? 'OCL' : 'ONCL');
  if (/pinjaman|lembaga keuangan non|wesel bayar|surat utang|obligasi|sukuk|^utang pihak berelasi|^utang pemegang saham/.test(l)) return r(due ? 'BOND_CUR' : 'BOND_LT');
  if (/^utang lainnya|^beban akrual|^utang pajak|^utang cukai|^utang dividen|^uang muka pelanggan|^pendapatan di|^provisi|^kontrak liabilitas|^liabilitas atas kontrak|^liabilitas (non-)?keuangan|^uang jaminan|^liabilitas pajak|^liabilitas bruto|^liabilitas pembayaran|^liabilitas pengampunan|^liabilitas yang secara/.test(l)) return r(sec === 'LN' || /jangka panjang|liabilitas pajak tangguhan/.test(l) ? 'ONCL' : 'OCL');
  return null;
}
function mapIS(l, nature) {
  const r = g => ({ g, sure: true });
  if (/^penjualan dan pendapatan usaha/.test(l)) return r('REV'); if (/^beban pokok/.test(l)) return r('COGS'); if (/^beban penjualan/.test(l)) return r('SELL'); if (/^beban umum/.test(l)) return r('GA');
  if (/^pendapatan (keuangan|dividen|bunga|investasi)/.test(l)) return r('FININC'); if (/^beban (bunga|keuangan)/.test(l)) return r('INT'); if (/selisih kurs mata uang/.test(l)) return r('FX');
  if (/^bagian atas laba/.test(l)) return r('ASSOC'); if (/^beban pajak final/.test(l)) return r('FTAX'); if (/^pendapatan \(beban\) pajak/.test(l)) return r('TAX'); if (/operasi yang dihentikan/.test(l)) return r('DISC');
  if (/^keuntungan \(kerugian\)|^pendapatan lainnya/.test(l)) return r('OTH');
  if (nature) { if (/penyusutan dan amortisasi/.test(l)) return r('COGS_DA'); if (/^(beban|bahan|kenaikan|pembentukan)/.test(l)) return r('COGS'); }
  if (/^beban lainnya/.test(l)) return r('OTHX');
  return null;
}
function mapCF(l, sec) {
  const r = g => ({ g, sure: true });
  if (sec === 'I') { if (/^pembayaran (untuk perolehan|uang muka pembelian aset tetap|biaya (pengupasan|mobilisasi|ditangguhkan))/.test(l) && !/entitas|aset keuangan|kepemilikan/.test(l)) return r('CAPEX'); if (/^penerimaan dari penjualan/.test(l) && !/aset keuangan/.test(l)) return r('DISP'); return r('REST'); }
  if (sec === 'F') { if (/sewa pembiayaan|pembiayaan konsumen|liabilitas sewa/.test(l)) return r(/^penerimaan/.test(l) ? 'BORR' : 'LEASEP'); if (/dividen/.test(l)) return r('DIV'); if (/biaya emisi|saham|bunga|pajak|ekuitas|kepemilikan|derivatif/.test(l) && !/pemegang saham/.test(l)) return r('REST'); if (/pinjaman|utang|wesel|obligasi|sukuk|liabilitas kerja/.test(l)) return r(/^pembayaran/.test(l) ? 'REPAY' : 'BORR'); return r('REST'); }
  return r(/dividen dari aktivitas operasi/.test(l) && /^pembayaran/.test(l) ? 'DIV_OP' : 'REST');
}
const HEAD = { BS: [[/^aset$/, 'A', 'A'], [/^aset lancar$/, 'A', 'AC'], [/^aset tidak lancar$/, 'A', 'AN'], [/^liabilitas$/, 'L', 'L'], [/^liabilitas jangka pendek$/, 'LC', 'LC'], [/^liabilitas jangka panjang$/, 'LN', 'LN'], [/^ekuitas$/, 'E', 'E']], CF: [[/^arus kas dari aktivitas operasi/, 'O'], [/^arus kas dari aktivitas investasi/, 'I'], [/^arus kas dari aktivitas pendanaan/, 'F']] };

// Classifies the lines of one statement in one filing column. key 'c' (current) or 'p' (prior)
function classify(st, rows, key, sheet) {
  const out = []; let sec = '', sub = ''; const nature = /^.31?2|^.322|^.312/.test(sheet) && st === 'IS' && /^.3[12]2/.test(sheet);
  let past = false;
  rows.forEach((x, i) => {
    const l = nl(x.l); for (const h of HEAD[st] || []) if (h[0].test(l) && x[key] === null) { sec = h[1]; sub = h[2] || h[1]; }
    const v = x[key]; if (v === null) return;
    const tot = st === 'CF' ? (cfTot.find(t => t[0].test(l)) || [])[1] : T[st][l];
    if (tot) { out.push({ l: x.l, n: x.n, en: x.en, v, g: tot, tot: true, sure: true }); if (tot === 'T_NI') past = true; return; }
    if (st === 'IS' && past) { out.push({ l: x.l, n: x.n, en: x.en, v, g: 'memo', sure: true }); return; }
    let m = st === 'BS' ? mapBS(l, sec) : st === 'IS' ? mapIS(l, nature) : mapCF(l, sec);
    if (!m) m = { sure: false, g: st === 'BS' ? ({ AC: 'OCA', AN: 'ONCA', A: 'OCA', LC: 'OCL', LN: 'ONCL', L: 'OCL', E: 'RE' }[sub] || 'memo') : st === 'IS' ? 'OTH' : 'REST' };
    // a heading that repeats the sum of the lines right below it must not be counted twice
    const w = l.split(' ').slice(0, 2).join(' '); let s = 0, hit = false;
    if (v && st === 'BS') for (let k = i + 1; k < Math.min(rows.length, i + 22) && nl(rows[k].l).startsWith(w); k++) { s += rows[k][key] || 0; if (Math.abs(s - v) <= 1.5 && s) { hit = true; break; } }
    out.push({ l: x.l, n: x.n, en: x.en, v, g: hit ? 'memo' : m.g, sure: m.sure || hit, sec, sub });
  });
  return out;
}

// Income statement signs: IDX files give expenses as positive numbers, but some filers enter them as negatives. Signs are settled by the reported totals.
const PLUS = ['REV', 'FININC', 'FX', 'ASSOC', 'OTH'], MINUS = ['COGS', 'COGS_DA', 'SELL', 'GA', 'INT', 'OTHX', 'FTAX'];
function settleSigns(L) {
  const tot = g => { const x = L.find(q => q.g === g); return x ? x.v : null; }, notes = [];
  const live = L.filter(x => PLUS.includes(x.g) || MINUS.includes(x.g)), pbt = tot('T_PBT');
  const sg = x => MINUS.includes(x.g) ? -1 : 1, tol = Math.max(2, Math.abs(tot('REV') || 0) * 1e-6);
  if (pbt !== null) {
    const base = live.reduce((a, x) => a + sg(x) * x.v, 0);
    if (Math.abs(base - pbt) > tol) {
      const c = live.filter(x => x.v && x.g !== 'REV').slice(0, 16); let best = null;
      for (let m = 1; m < 1 << c.length; m++) { let d = base, k = 0; for (let j = 0; j < c.length; j++) if (m >> j & 1) { d -= 2 * sg(c[j]) * c[j].v; k++; } if (Math.abs(d - pbt) <= tol && (!best || k < best.k)) best = { m, k }; }
      if (best) { const w = c.filter((x, j) => best.m >> j & 1); w.forEach(x => { x.v = -x.v; }); notes.push(`The sign of ${w.map(x => '"' + (x.en || x.l) + '"').join(', ')} was reversed so that the lines add up to reported profit before tax.`); }
      else { const d = pbt - base; L.push({ l: 'Selisih dengan jumlah dilaporkan', en: 'Difference to reported profit before tax (not itemised)', n: 1, v: d, g: 'OTH', sure: false, gap: true }); notes.push('Income statement lines do not add up to reported profit before tax. The difference is in other gains (losses).'); }
    }
    const ni = tot('T_NI'), tx = L.filter(x => x.g === 'TAX'), t = tx.reduce((a, x) => a + x.v, 0), dc = L.filter(x => x.g === 'DISC').reduce((a, x) => a + x.v, 0);
    if (ni !== null && Math.abs(pbt + t + dc - ni) > tol) { if (Math.abs(pbt - t + dc - ni) <= tol) { tx.forEach(x => x.v = -x.v); notes.push('Sign of income tax was reversed so that it agrees with reported net profit.'); } else L.push({ l: 'Selisih laba bersih', en: 'Difference to reported net profit (not itemised)', n: 1, v: ni - pbt - t - dc, g: 'DISC', sure: false, gap: true }); }
  }
  return notes;
}
// Balance sheet: anything not itemised goes to "other" in its section so that totals always agree with the filing
function settleBS(L) {
  const tot = g => { const x = L.find(q => q.g === g); return x ? x.v : null; }, sum = f => L.filter(x => !x.tot && x.g !== 'memo' && f(x)).reduce((a, x) => a + x.v, 0), notes = [];
  const add = (d, g, t) => { if (Math.abs(d) > 1.5) { L.push({ l: 'Selisih ' + t, en: 'Difference to reported ' + t + ' (not itemised)', n: 1, v: d, g, sure: false, gap: true, sec: g === 'OCA' || g === 'ONCA' ? 'A' : g === 'RE' ? 'E' : 'L' }); notes.push(`Balance sheet lines differ from reported ${t}; the difference is in "${G.BS[g]}".`); } };
  const A = tot('T_ASSETS'), LI = tot('T_LIAB'), E = tot('T_EQ');
  if (tot('T_CA') !== null && tot('T_NCA') !== null) { add(tot('T_CA') - sum(x => x.sub === 'AC'), 'OCA', 'current assets'); add(tot('T_NCA') - sum(x => x.sub === 'AN'), 'ONCA', 'non current assets'); }
  if (A !== null) add(A - sum(x => x.sec === 'A'), 'ONCA', 'total assets');
  if (tot('T_CL') !== null && tot('T_NCL') !== null) { add(tot('T_CL') - sum(x => x.sub === 'LC'), 'OCL', 'current liabilities'); add(tot('T_NCL') - sum(x => x.sub === 'LN'), 'ONCL', 'non current liabilities'); }
  if (LI !== null) add(LI - sum(x => ['L', 'LC', 'LN'].includes(x.sec)), 'ONCL', 'total liabilities');
  if (E !== null) add(E - sum(x => x.sec === 'E'), 'RE', 'total equity');
  return notes;
}

// ---- cost of revenue by nature: which lines may be shown separately
const COST = [[/^bahan baku yang digunakan/, 'Raw materials used'], [/^beban jasa/, 'Service cost'], [/^makan dan minum/, 'Food and beverage'], [/^material/, 'Material'], [/^pertambangan/, 'Mining cost'], [/^royalti/, 'Royalties'], [/^pengangkutan/, 'Freight and handling'], [/^biaya reklamasi/, 'Mine reclamation'], [/^biaya pelaksanaan proyek/, 'Project cost'], [/^subkontraktor/, 'Subcontractors'], [/^upah/, 'Wages and direct labor'], [/^sewa/, 'Rent'], [/^perbaikan/, 'Repairs and maintenance'], [/^pemrosesan/, 'Mining product processing'], [/^beban utilitas/, 'Utilities'], [/^beban bahan bakar/, 'Fuel'], [/^pembelian barang jadi/, 'Purchased finished goods'], [/^realti/, 'Realty and property'], [/^biaya konstruksi/, 'Construction cost']];

// ---- combine filings into one data set
const segKey = s => clean(s).toLowerCase().replace(/^(pendapatan|penjualan)( dari| atas)?( jasa| produk)? /, '').replace(/^(lain-lain|lain lain|lainnya|lain)$/, 'lain-lain').replace(/[^a-z0-9&\- ]/g, '').trim();
const cap = s => s.charAt(0).toUpperCase() + s.slice(1);
function combine(fs) {
  const warn = []; fs = fs.slice();
  // one company, one currency
  const cnt = {}; fs.forEach(f => cnt[f.code || f.name] = (cnt[f.code || f.name] || 0) + 1);
  const main = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0];
  if (Object.keys(cnt).length > 1) { warn.push(`Files from more than one company were added. Only ${main} is used; the others are ignored.`); fs = fs.filter(f => (f.code || f.name) === main); }
  if (fs.some(f => f.kind === 'bank')) return VG.combineBank(fs.filter(f => f.kind === 'bank'), warn);
  fs.sort((a, b) => a.per < b.per ? -1 : a.per > b.per ? 1 : 0);
  const ccy = fs[fs.length - 1].ccy; if (fs.some(f => f.ccy !== ccy)) { warn.push(`Filings not in ${ccy} were left out, because the reporting currency changed.`); fs = fs.filter(f => f.ccy === ccy); }
  const by = {}; for (const f of fs) { if (by[f.per]) warn.push(`Two files cover ${f.per}: "${by[f.per].file}" and "${f.file}". ${JSON.stringify(by[f.per].st) === JSON.stringify(f.st) ? 'Their statements are identical, so one is used.' : 'Their figures differ; the one added last is used.'}`); by[f.per] = f; }
  fs = Object.keys(by).sort().map(p => by[p]);
  const last = fs[fs.length - 1], ann = fs.filter(f => f.months === 12);
  if (!ann.length) throw new Error('Add at least one annual (Tahunan) file. Interim files alone do not give a full year to forecast from.');
  const fye = ann[ann.length - 1].per.slice(5);
  const st = { BS: {}, IS: {}, CF: {} }, src = { BS: {}, IS: {}, CF: {} }, per = {};
  const take = (s, p, f, key) => { const L = classify(s, f.st[s], key, f.sh[s]); if (!L.some(x => x.tot)) return false;
    const n = s === 'IS' ? settleSigns(L) : s === 'BS' ? settleBS(L) : [];
    if (s === 'CF') for (const x of L) { if (['CAPEX', 'REPAY', 'LEASEP', 'DIV', 'DISP', 'BORR'].includes(x.g)) x.v = Math.abs(x.v); if (x.n > 1 && !x.tot) x.g = 'REST'; }
    n.forEach(t => warn.push(`${p}: ${t}`)); st[s][p] = L; src[s][p] = f.file + (key === 'p' ? ' (prior column)' : ''); return true; };
  for (const f of fs) for (const s in st) take(s, f.per, f, 'c');
  for (const f of ann.concat(fs)) if (f.bsPrior && !st.BS[f.bsPrior]) take('BS', f.bsPrior, f, 'p');
  for (const f of fs) { per[f.per] = f.months; const p = addY(f.per, -1); per[p] = per[p] || f.months; for (const s of ['IS', 'CF']) if (!st[s][p]) take(s, p, f, 'p'); }
  // periods
  let FY = Object.keys(st.IS).filter(p => per[p] === 12 && st.BS[p] && st.CF[p]).sort();
  if (!FY.length) throw new Error('No full year with a balance sheet, income statement and cash flow statement was found.');
  let L = last.months < 12 && last.per > FY[FY.length - 1] ? last.per : null;
  for (let i = FY.length - 1; i > 0; i--) if (FY[i - 1] !== addY(FY[i], -1)) { warn.push(`Years before ${FY[i]} are not used, because the annual figures for ${addY(FY[i], -1)} are missing.`); FY = FY.slice(i); break; }
  if (L && addY(FY[FY.length - 1], 1).slice(0, 4) !== (L.slice(5) > fye ? addY(L, 1) : L).slice(0, 4)) { warn.push(`The latest interim file (${L}) is not used, because the annual file between ${FY[FY.length - 1]} and ${L} is missing. Add it to bring the model up to date.`); L = null; }
  // notes
  const raw = {}, seg = {}, cost = {}, dep = {}, gross = {}, land = {};
  const rev = p => st.IS[p]?.find(x => x.g === 'REV')?.v ?? 0, cogs = p => st.IS[p]?.filter(x => x.g === 'COGS' || x.g === 'COGS_DA').reduce((a, x) => a + x.v, 0) ?? 0;
  const putSeg = (p, arr) => { if (seg[p] || !arr.length || !arr.some(x => x[1])) return; const o = {}; for (const [n, v] of arr) { const k = segKey(n) || 'lain-lain'; o[k] = (o[k] || 0) + v; raw[k] = raw[k] || cap(segKey(n) || 'Lain-lain'); } seg[p] = o; };
  for (const f of fs) putSeg(f.per, f.seg.c); for (const f of fs) putSeg(addY(f.per, -1), f.seg.p);
  const putCost = (p, f, k) => { if (cost[p]) return; const o = {}; let any = false; for (const x of f.cost) { const v = x[k]; if (v === null) continue; const l = nl(x.l), c = COST.find(c => c[0].test(l)); if (c) { o[c[1]] = (o[c[1]] || 0) + v; any = any || !!v; } else if (/^depresiasi/.test(l)) o._dep = v; else if (/^amortisasi/.test(l)) o._amo = v; } if (any) { for (const q in o) o[q] = cogs(p) * o[q] < 0 ? -o[q] : o[q]; cost[p] = o; } };
  for (const f of fs) putCost(f.per, f, 'c'); for (const f of fs) putCost(addY(f.per, -1), f, 'p');
  const putFA = (p, o, flow) => { if (!o) return; if (o.gross && gross[p] === undefined) { gross[p] = o.gross; land[p] = o.land || 0; } if (flow && o.dep && dep[p] === undefined) dep[p] = Math.abs(o.dep); };
  for (const f of fs) putFA(f.per, f.fa.c, true); for (const f of ann.concat(fs)) if (f.fa.p && f.bsPrior) putFA(f.bsPrior, f.fa.p, per[f.bsPrior] === 12);
  // income statement depreciation (by nature format) is used when the fixed asset note is empty
  const isDep = p => st.IS[p]?.filter(x => x.g === 'COGS_DA').reduce((a, x) => a + x.v, 0) || 0;
  const est = {}, DA = {}, cdep = {};
  const allP = Object.keys(st.IS).sort();
  for (const p of allP) { const amo = cost[p]?._amo || 0; cdep[p] = (cost[p]?._dep || 0) + amo || isDep(p); if (isDep(p)) DA[p] = isDep(p); else if (dep[p] !== undefined) DA[p] = dep[p] + amo; }
  for (const p of allP) if (DA[p] === undefined) { const n = per[p], fy = Object.keys(per).filter(q => per[q] === 12 && q >= p && DA[q] !== undefined && !est[q]).sort()[0], same = fy && monthsBetween(p + '-01', fy + '-01') <= 12, yr = p.slice(0, 4) === (fy || '').slice(0, 4);
      const nxt = allP.find(q => q > p && per[q] < 12 && DA[q] !== undefined && !est[q] && q.slice(0, 4) === p.slice(0, 4)), rf = nxt || (same && fye === '12' && yr ? fy : null);
      if (rf) { DA[p] = cdep[p] ? cdep[p] + (DA[rf] - cdep[rf]) * n / per[rf] : DA[rf] * n / per[rf]; est[p] = `Estimated from ${rf}`; } else if (cdep[p]) { DA[p] = cdep[p]; est[p] = 'Cost of revenue part only'; } }
  return { name: last.name, code: last.code, sector: [last.sector, last.sub].filter(Boolean).join(' / ').replace(/\b[A-Z]\d*\. /g, ''), ccy, fxFiling: last.fx, fye, per, FY, last: L, st, src, seg, segNames: raw, cost, DA, cdep, est, gross, land, warn, revs: Object.fromEntries(allP.map(p => [p, rev(p)])),
    eps: (() => { const last = by[L || FY[FY.length - 1]] || ann.at(-1), f = ann.at(-1), x = last.st.IS.filter(x => /per saham dasar/i.test(x.l) && x.c).at(-1) || f.st.IS.filter(x => /per saham dasar/i.test(x.l) && x.c).at(-1), n = st.IS[last.per].find(x => x.g === 'NIP') || st.IS[last.per].find(x => x.g === 'T_NI'); return x && n ? { eps: x.c, ni: n.v, per: last.per } : null; })(),
    files: fs.map(f => ({ file: f.file, per: f.per, months: f.months, audit: f.audit, sh: f.sh, round: f.round })) };
}
Object.assign(VG, { readXlsx, parseFiling, combine, GROUPS: G, clean, segKey, addY, monthsBetween, NEED });
}
