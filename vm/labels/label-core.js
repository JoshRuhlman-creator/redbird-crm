// The parts of the label sync that don't need a browser or the internet, so they can be tested anywhere.
'use strict';
const { buildRows, TABS, COLS } = require('./label-rows');
const { workbook } = require('./xlsx-lite');
const EXTRA = ['WeightBoth', 'WeightOz', 'StrainName'];                       // new columns stay last: linked templates keep their order
const LIST_COLS = COLS.filter(c => !EXTRA.includes(c)).concat('Check', EXTRA);
const pacific = v => { const d = new Date(v); return isNaN(d) ? '' : new Intl.DateTimeFormat('en-US', { timeZone: 'America/Los_Angeles', month: '2-digit', day: '2-digit', year: 'numeric' }).format(d); };

// One lab PDF (text from pdftotext -layout) → [{ sample, lot, name, thca, total }].
function parseCoa(text) {
  const out = {}; let cur = null;
  String(text).split(/\r?\n/).forEach(line => {
    let m;
    if ((m = line.match(/Lab Sample ID:\s*(WA-\d+-\d+)/))) { cur = out[m[1]] = out[m[1]] || { sample: m[1], lot: '', name: '', thca: '', total: '' }; return; }
    if ((m = line.match(/Batch #:\s*(\d{17}),\s*ID:\s*(WA-\d+-\d+)/))) { cur = out[m[2]] = out[m[2]] || { sample: m[2], lot: '', name: '', thca: '', total: '' }; cur.lot = m[1]; return; }
    if (!cur) return;
    if ((m = line.match(/Sample Name:\s*(.+?),\s*Type:/))) cur.name = m[1].trim();
    else if (!cur.total && (m = line.match(/Total Cannabinoids:\s*([\d.]+)\s*%/))) cur.total = m[1];
    else if (!cur.thca && (m = line.match(/^\s*d9-thca\s+([\d.]+)\s/))) cur.thca = m[1];
  });
  return Object.values(out).filter(r => r.lot && r.total && r.thca);
}

// "Strawberries & Cream" → two short lines; one-word names stay on one.
function nameLines(name) {
  const p = name.split(' '); if (p.length === 1) return ['', '', name];
  let best = null;
  for (let i = 1; i < p.length; i++) { const w = Math.max(p.slice(0, i).join(' ').length, p.slice(i).join(' ').length); if (!best || w < best[0]) best = [w, i]; }
  let i = best[1]; if ((p[i - 1] === '&' || p[i - 1] === 'x') && i > 1) i--;
  return [p.slice(0, i).join(' '), p.slice(i).join(' '), ''];
}
// A row on the "Label Strains" tab: Strain | Genetics | Type | Breeder
function strainRow(r) {
  const name = String(r.Strain || '').trim(), [a, b, c] = nameLines(name), type = String(r.Type || '').trim().toUpperCase(), t = type.split(/\s+/);
  const gen = String(r.Genetics || '').trim(), br = String(r.Breeder || '').trim().replace(/^bred by\s+/i, '');
  const check = !type ? 'Needs type' : t.length > 2 ? 'Type has too many words' : Math.max(a.length, b.length, c.length) > 12 ? 'Name line too long' : !gen ? 'Needs genetics' : gen.length > 38 ? 'Genetics too long' : 'OK';
  return { Strain: name, NameLine1: a, NameLine2: b, NameSingle: c, Genetics: gen, TypeBig: t.length === 1 ? type : '', TypeTop: t.length === 2 ? t[0] : '', TypeBottom: t.length === 2 ? t[1] : '',
    Breeder: br && !/^(unknown|n\/?a|-+)$/i.test(br) ? 'Bred by ' + br : '', Check: check };
}

// lots: what gather() reads from Cultivera. harvests: { lot barcode: UTC date }. labs: { lot barcode: { thca, total } }.
function makeLists({ lots, harvests, labs, strains }) {
  const early = [], inv = [], hd = {}, totals = {};
  lots.forEach(l => {
    const hold = why => early.push({ Product: l.Product, Lot: l.Barcode, Room: l.Room, Units: l.Units, Reason: why });
    if (!l.HasQa) return hold('no lab test linked in Cultivera');
    if (!l.QaInLine) return hold('the lab test in Cultivera belongs to a different bulk lot (' + l.QaLots.join(', ') + ') than the one this was made from');
    const days = [...new Set(l.Roots.map(b => harvests[b] ? pacific(harvests[b]) : ''))];
    if (days.length === 1 && days[0]) hd[l.Barcode] = days[0];                  // mixed or unknown harvests print no date
    const lab = l.QaLots.length === 1 ? labs[l.QaLots[0]] : null;
    if (lab && Math.abs(Number(lab.thca) - l.Thca) <= 0.55) totals[l.Barcode] = lab.total + '%';   // QA changed since the PDF: print no total
    inv.push({ Barcode: l.Barcode, Product: l.Product, Room: l.Room, 'Batch Date': pacific(l.BatchDate), 'QA THCA': l.Thca, 'QA THC': l.Thc, 'QA CBD': l.Cbd, 'QA Total': l.Total, 'Units in Stocks': l.Units });
  });
  const o = buildRows(inv, strains.map(strainRow), hd, totals), files = {};
  TABS.forEach(t => {
    files[t + '.xlsx'] = workbook('Strains', [LIST_COLS].concat(o.tabs[t].map(r0 => {
      const r = Object.assign({}, r0, { StrainName: r0.Strain, Strain: r0.Pick, Check: 'OK' });
      if (t === 'Micro buds') r.Weight = r.WeightBoth;
      return LIST_COLS.map(c => String(r[c] === undefined || r[c] === null ? '' : r[c]));
    })));
  });
  const known = new Set(o.left.map(x => x.Lot)); TABS.forEach(t => o.tabs[t].forEach(r => known.add(r.Lot))); early.forEach(x => known.add(x.Lot));
  lots.forEach(l => { if (!known.has(l.Barcode)) early.push({ Product: l.Product, Lot: l.Barcode, Room: l.Room, Units: l.Units, Reason: 'no label design for this product yet' }); });
  const warn = []; TABS.forEach(t => o.tabs[t].forEach(r => { const w = []; if (!r.HarvestDate) w.push('no harvest date'); if (!r.TotalCannabinoids) w.push('no total cannabinoids'); if (!r.Genetics) w.push('no genetics'); if (!r.Breeder) w.push('no breeder'); if (w.length) warn.push({ Lot: r.Lot, Pick: r.Pick, Note: w.join(', ') }); }));
  return { tabs: o.tabs, files, left: early.concat(o.left), warn };
}
module.exports = { parseCoa, nameLines, strainRow, makeLists, pacific, LIST_COLS, TABS };
