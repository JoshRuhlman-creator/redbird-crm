// Turns Cultivera's inventory rows + our strain list into label-ready rows, one per lot.
// Every value is finished text, so the label templates only print what they are given.
'use strict';
const OWN_LABEL = ['Blue Dream','Blueberry Haze','Chocolate Bars','Collision Kush','Crumbled Lime','Crunch Berries','GMO','Grape Cake','Grape Pie','Kush Cream Cake','Kush Mints','LA Pop Rockz','Miracle Fruit','Raspberry Dosido','Shipera Sour','Sour Diesel','Tropicanna Garlic','White OG'];
const key = s => String(s || '').toLowerCase().replace(/[^a-z0-9#&]/g, '');
const own = new Set(OWN_LABEL.map(key));
const RULES = [
  ['10pk - 5.0 Gram - Preroll - ', 'Variable sticker', '5g', '10pk'],
  ['5pk - 5.0 Gram - Preroll - ', 'Variable sticker', '5g', '5pk 1g'],
  ['5pk - 2.5 Gram - Infused Preroll - ', 'Variable sticker', '2.5g', '5pk infused'],
  ['01.0 Gram - Live Resin Cart - ', 'Variable sticker', '1g', 'Live cart'],
  ['01.0 Gram - Cured Resin Cart - ', 'Variable sticker', '1g', 'Cured cart'],
  ['01.0 Gram - Live Resin Disposable - ', 'Variable sticker', '1g', 'Live disposable'],
  ['01.0 Gram - Cured Resin Disposable - ', 'Variable sticker', '1g', 'Cured disposable'],
  ['14.0 Gram - Micro Buds - ', 'Micro buds', '14g', 'Micro 14g'],
  ['03.5 Gram - Flower - ', 'EIGHTH', '3.5g', '3.5g'],
  ['07.0 Gram - Flower - ', 'Flower quarter', '7g', '7g'],
  ['28.0 Gram - Flower - ', 'Flower ounce', '28g', '28g'],
];
const ROOMS = [/^8\. Label Ready/];
const TABS = ['Variable sticker', 'Beta jar', 'Micro buds', 'Flower eighth', 'Flower quarter', 'Flower ounce'];
const COLS = ['Pick','Lot','Strain','NameLine1','NameLine2','NameSingle','Genetics','Gen1','Gen2','Type','TypeBig','TypeTop','TypeBottom','TotalTHC','THCA','TotalCBD','Weight','HarvestLabel','HarvestDate','Breeder','TotalCannabinoids','TotalCannLabel','WeightBoth','WeightOz','Product','Room','Units'];
const OZ = g => (g / 28.349523125).toFixed(2) + ' oz';
const num = v => { const s = String(v === undefined || v === null ? '' : v).replace(/[,%]/g, '').trim(); return s === '' || isNaN(s) ? null : Number(s); };
const pct = n => (Math.round((n + 1e-9) * 10) / 10).toFixed(1) + '%';
const mdy = v => { const m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? m[1].padStart(2, '0') + '/' + m[2].padStart(2, '0') + '/' + m[3] : ''; };

function buildRows(inventory, strains, harvestByLot, labTotals) {
  const S = {}; strains.forEach(s => { if (s.Strain) S[key(s.Strain)] = s; });
  const out = {}; TABS.forEach(t => { out[t] = []; }); const left = [];
  inventory.forEach(r => {
    const product = String(r['Product'] || '').trim(), rule = RULES.find(x => product.startsWith(x[0]));
    if (!rule) return;
    const room = String(r['Room'] || ''), rank = ROOMS.findIndex(x => x.test(room)); if (rank < 0) return;
    const lot = String(r['Barcode'] || '').trim(), name = product.slice(rule[0].length).trim(), s = S[key(name)], why = [];
    let tab = rule[1]; if (tab === 'EIGHTH') tab = own.has(key(name)) ? 'Flower eighth' : 'Beta jar';
    if (tab === 'Flower quarter' && !own.has(key(name))) tab = 'Beta jar'; // 7g with no pre-printed strain label goes on the Beta label
    if (/^Flower (quarter|ounce)$/.test(tab) && !own.has(key(name))) why.push('no printed flower label for this strain');
    if (!/^\d{17}$/.test(lot)) why.push('lot number is not 17 digits');
    if (!s) why.push('strain is not on the strain list'); else if (s.Check !== 'OK' && s.Check !== 'Genetics too long') why.push('strain list: ' + String(s.Check || 'not checked').toLowerCase());
    const a = num(r['QA THCA']), t = num(r['QA THC']), c = num(r['QA CBD']), tot = num(r['QA Total']);
    if (a === null || t === null || c === null || tot === null) why.push('test results are incomplete in Cultivera');
    else if (a + t <= 0) why.push('test results are zero in Cultivera');
    else if (tot + 0.05 < a + t + c) why.push('test results do not add up in Cultivera');
    if (why.length) { left.push({ Product: product, Lot: lot, Room: room, Units: num(r['Units in Stocks']) || 0, Reason: why.join('; ') }); return; }
    // Cultivera's total is THC + THCA + CBD + CBDA, so what is left over is CBDA.
    let cbda = tot - a - t - c; if (cbda < 0.015) cbda = 0;
    const type = s.TypeBig || (s.TypeTop + ' ' + s.TypeBottom), gen = s.Check === 'Genetics too long' ? '' : s.Genetics || '', cut = gen.indexOf(' x ');
    const h = mdy((harvestByLot || {})[lot]), d = mdy(r['Batch Date']);
    const row = { Pick: s.Strain + '  |  ' + rule[3] + '  |  lot ' + lot.slice(-6) + '  |  ' + d.slice(0, 5), Lot: lot, Strain: s.Strain, NameLine1: s.NameLine1 || '', NameLine2: s.NameLine2 || '', NameSingle: s.NameSingle || '',
      Genetics: gen, Gen1: gen.length <= 30 || cut < 0 ? gen : gen.slice(0, cut + 2), Gen2: gen.length <= 30 || cut < 0 ? '' : gen.slice(cut + 3),
      Type: type, TypeBig: s.TypeBig || '', TypeTop: s.TypeTop || '', TypeBottom: s.TypeBottom || '',
      TotalTHC: pct(t + a * 0.877), THCA: pct(a), TotalCBD: pct(c + cbda * 0.877), Weight: rule[2], WeightOz: OZ(parseFloat(rule[2])), WeightBoth: OZ(parseFloat(rule[2])) + ' (' + rule[2] + ')',
      HarvestLabel: h ? 'Harvest' : '', HarvestDate: h, Breeder: s.Breeder || '', TotalCannabinoids: (labTotals || {})[lot] || '', TotalCannLabel: (labTotals || {})[lot] ? 'Total cannabinoids' : '', Product: product, Room: room, Units: num(r['Units in Stocks']) || 0, _s: [rank, s.Strain, rule[3], -Date.parse(r['Batch Date'])] };
    out[tab].push(row);
  });
  const cmp = (x, y) => { for (let i = 0; i < x._s.length; i++) { if (x._s[i] < y._s[i]) return -1; if (x._s[i] > y._s[i]) return 1; } return 0; };
  TABS.forEach(t => out[t].sort(cmp));
  left.sort((x, y) => x.Reason.localeCompare(y.Reason) || x.Product.localeCompare(y.Product));
  return { tabs: out, left, COLS };
}
module.exports = { buildRows, TABS, COLS };
