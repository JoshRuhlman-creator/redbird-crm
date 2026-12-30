// label-sync.js: builds the label print lists from what is in "8. Label Ready" in Cultivera.
// Runs on the redbird-sync VM, next to load-env.js, .env and credentials.json. READ ONLY in Cultivera.
//
//   node label-sync.js              sync now
//   node label-sync.js --if-asked   sync only if someone pressed Refresh labels (cron, every minute)
//   node label-sync.js --dry-run    read everything, print the result, write nothing
//
// Reads  : Cultivera (inventory, lab tests, harvests), CRM Master "Label Strains", lab PDFs in the Drive QA folder.
// Writes : CRM Master "Label Files" (the finished lists), "Label Sync" (status), "Label Held Back", "Label Lab Totals".
'use strict';
try { require('./load-env'); } catch (e) {}
const path = require('path'), fs = require('fs'), os = require('os'), { execFileSync } = require('child_process');
const core = require('./label-core');
const SHEET = process.env.CRM_SHEET_ID || '1Nrz05Rr8B1-5-2HXIXByy_pL6TH9U6wz-HUgu9LSkjw';
const QA_FOLDER = process.env.LABEL_QA_FOLDER || '1Kwmt-rxHdVRnkrvt5jvX_DEwQCOmMQov';
const BASE = process.env.CULTIVERA_BASE || 'https://wa.cultiverapro.com';
const LOCK = path.join(os.tmpdir(), 'label-sync.lock');
const dry = process.argv.includes('--dry-run'), ifAsked = process.argv.includes('--if-asked');
const log = (...a) => console.log('[' + new Date().toISOString() + ']', ...a);

// ── runs inside the Cultivera page; every call here only reads ───────────────
/* istanbul ignore next */
async function gather() {
  const inj = angular.element(document.body).injector(), http = inj.get('$http'), api = inj.get('appSettings').apiUrl + '/v1';
  const get = async u => (await http.get(api + u)).data;
  const g = jQuery('[data-role=grid]').first().data('kendoGrid');
  await new Promise((ok, no) => { const t = setTimeout(() => no(new Error('the inventory list did not load')), 60000); g.dataSource.one('change', () => { clearTimeout(t); ok(); }); g.dataSource.pageSize(5000); });
  const all = g.dataSource.data().map(r => r.toJSON());
  if (!all.length || all.length < g.dataSource.total()) throw new Error('only ' + all.length + ' of ' + g.dataSource.total() + ' inventory rows loaded');
  const ready = all.filter(r => /^8\. Label Ready/.test(r.Room || '') && r.RemainingQuantity > 0), cache = {}, lots = [];
  const detail = async id => cache[id] || (cache[id] = await get('/product/get-product-batch-detail?inventoryId=' + id));
  for (const r of ready) {
    const d = await detail(r.InventoryId), qa = (d.BatchQaParentList || []).map(q => q.InventoryId).filter(Boolean);
    let front = [r.InventoryId]; const seen = new Set(), roots = new Set();
    for (let k = 0; k < 15 && front.length; k++) {
      const next = [];
      for (const id of front) {
        if (seen.has(id)) continue; seen.add(id);
        const x = await detail(id);
        let up = (x.BatchDirectParentList || []).map(q => q.InventoryId).filter(Boolean);
        if (!up.length) up = (x.BatchQaParentList || []).map(q => q.InventoryId).filter(q => q && q !== id);
        if (up.length) next.push(...up); else roots.add(x.BatchSummary.Barcode);
      }
      front = next;
    }
    const qaLots = []; for (const q of qa) qaLots.push((await detail(q)).BatchSummary.Barcode);
    lots.push({ Barcode: r.Barcode, Product: r.Name, Room: r.Room, BatchDate: r.BatchDate, Thca: r.Thca, Thc: r.Thc, Cbd: r.Cbd, Total: r.Total, HasQa: !!r.HasQaResult && qa.length > 0,
      Units: r.RemainingQuantity, Roots: [...roots], QaInLine: qa.length > 0 && qa.every(q => seen.has(q)), QaLots: qaLots });
  }
  // Newest harvests first, stopping once every lot's harvest is found.
  const want = new Set(lots.flatMap(l => l.Roots)), harvests = {};
  const list = (await http.post(api + '/harvest/harvest-list', { Name: null, StrainIds: [], DateHarvestedFrom: null, DateHarvestedTo: null, RoomIds: [], PlantBarcode: null, UnitOfMeasure: 1, HideFinishedHarvested: false })).data;
  list.sort((a, b) => new Date(b.DateHarvested) - new Date(a.DateHarvested));
  for (const h of list.slice(0, 400)) {
    if (!want.size) break;
    const d = await get('/harvest/harvest-detail?harvestId=' + h.Id);
    (d.HarvestOutputList || []).forEach(x => { if (want.delete(x.Barcode)) harvests[x.Barcode] = h.DateHarvested; });
  }
  return { lots, harvests };
}
async function readCultivera() {
  const { chromium } = require('playwright');
  if (!process.env.CULTIVERA_USER || !process.env.CULTIVERA_PASSWORD) throw new Error('CULTIVERA_USER / CULTIVERA_PASSWORD missing from .env');
  const browser = await chromium.launch({ headless: process.env.HEADLESS !== 'false' });
  try {
    const p = await (await browser.newContext({ viewport: { width: 1600, height: 1000 } })).newPage();
    await p.goto(BASE + '/#/sign-in', { waitUntil: 'domcontentloaded' });
    await p.waitForSelector('input[placeholder="Email address"]', { timeout: 30000 });
    await p.fill('input[placeholder="Email address"]', process.env.CULTIVERA_USER);
    await p.fill('input[placeholder="Password"]', process.env.CULTIVERA_PASSWORD);
    await p.click('button:has-text("LOGIN")');
    await p.waitForFunction(() => !location.href.includes('sign-in'), null, { timeout: 30000 });
    await p.goto(BASE + '/inventory/#/batch-products', { waitUntil: 'domcontentloaded' });
    await p.waitForFunction(() => { try { return jQuery('[data-role=grid]').first().data('kendoGrid').dataSource.total() > 0; } catch (e) { return false; } }, null, { timeout: 60000 });
    return await p.evaluate(gather);
  } finally { await browser.close(); }
}

// ── Google ───────────────────────────────────────────────────────────────────
async function google_() {
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ keyFile: path.join(__dirname, 'credentials.json'), scopes: ['https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive.readonly'] });
  const c = await auth.getClient();
  return { sheets: google.sheets({ version: 'v4', auth: c }), drive: google.drive({ version: 'v3', auth: c }) };
}
async function readTab(sheets, tab) {
  try {
    const v = (await sheets.spreadsheets.values.get({ spreadsheetId: SHEET, range: "'" + tab + "'!A1:Z" })).data.values || [], h = (v[0] || []).map(x => String(x).trim());
    return v.slice(1).map(r => Object.fromEntries(h.map((k, i) => [k, r[i] === undefined ? '' : String(r[i])])));
  } catch (e) { if (/Unable to parse range/i.test(e.message)) return null; throw e; }
}
async function writeTab(sheets, tab, rows) {
  const meta = (await sheets.spreadsheets.get({ spreadsheetId: SHEET, fields: 'sheets.properties.title' })).data.sheets.map(s => s.properties.title);
  if (!meta.includes(tab)) await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET, requestBody: { requests: [{ addSheet: { properties: { title: tab } } }] } });
  const w = Math.max(...rows.map(r => r.length));
  const old = ((await sheets.spreadsheets.values.get({ spreadsheetId: SHEET, range: "'" + tab + "'!A1:A" })).data.values || []).length;
  const body = rows.map(r => r.concat(Array(w - r.length).fill(''))); while (body.length < old) body.push(Array(w).fill(''));   // one write: readers never see a half-empty tab
  await sheets.spreadsheets.values.update({ spreadsheetId: SHEET, range: "'" + tab + "'!A1", valueInputOption: 'RAW', requestBody: { values: body } });
}
// Total cannabinoids is only in the lab PDFs. New PDFs are read once and remembered on "Label Lab Totals".
async function labTotals(g) {
  const rows = (await readTab(g.sheets, 'Label Lab Totals')) || [], seen = new Set(rows.map(r => r.File)); let note = '';
  try {
    const files = (await g.drive.files.list({ q: "'" + QA_FOLDER + "' in parents and mimeType='application/pdf' and trashed=false", orderBy: 'modifiedTime desc', pageSize: 25, fields: 'files(id,name,modifiedTime)', supportsAllDrives: true, includeItemsFromAllDrives: true })).data.files || [];
    if (!files.length) note = 'The QA folder looks empty to the sync. Share it with the service account.';
    let added = 0;
    for (const f of files) {
      const key = f.name + ' @ ' + f.modifiedTime; if (seen.has(key)) continue;
      const tmp = path.join(os.tmpdir(), 'label-coa-' + process.pid + '.pdf');
      try {
        fs.writeFileSync(tmp, Buffer.from((await g.drive.files.get({ fileId: f.id, alt: 'media', supportsAllDrives: true }, { responseType: 'arraybuffer' })).data));
        const got = core.parseCoa(execFileSync('pdftotext', ['-layout', tmp, '-'], { maxBuffer: 1 << 28 }).toString('utf8'));
        if (!got.length) got.push({ sample: '', lot: '', name: '(no potency reports found)', thca: '', total: '' });
        got.forEach(r => rows.push({ Lot: r.lot, Sample: r.sample, Name: r.name, THCA: r.thca, Total: r.total, File: key })); added += got.length;
      } finally { try { fs.unlinkSync(tmp); } catch (e) {} }
    }
    if (added && !dry) await writeTab(g.sheets, 'Label Lab Totals', [['Lot', 'Sample', 'Name', 'THCA', 'Total', 'File']].concat(rows.map(r => [r.Lot, r.Sample, r.Name, r.THCA, r.Total, r.File])));
  } catch (e) { note = 'Could not read new lab PDFs: ' + String(e.message).split('\n')[0]; }
  const labs = {}; rows.forEach(r => { if (r.Lot) (labs[r.Lot] = labs[r.Lot] || []).push(r); });
  // A lot tested twice: use the newest sample ID (WA-yymmdd-nnn sorts by date).
  return { labs: Object.fromEntries(Object.entries(labs).map(([k, v]) => { const n = v.sort((a, b) => (a.Sample < b.Sample ? 1 : -1))[0]; return [k, { thca: n.THCA, total: n.Total }]; })), note };
}
async function status(sheets, o) { if (!dry) await writeTab(sheets, 'Label Sync', [['Key', 'Value'], ['Synced', o.synced || ''], ['Result', o.result], ['Lots loaded', String(o.loaded || 0)], ['Lots held back', String(o.held || 0)], ['Last try', o.started]]); }

async function main() {
  const g = await google_();
  const st = Object.fromEntries(((await readTab(g.sheets, 'Label Sync')) || []).map(r => [r.Key, r.Value]));
  if (ifAsked) {
    const asked = ((await readTab(g.sheets, 'Label Request')) || [])[0];
    if (!asked || !asked.Asked || (st['Last try'] && asked.Asked <= st['Last try'])) return;
  }
  try { if (Date.now() - fs.statSync(LOCK).mtimeMs < 10 * 60000) { log('another sync is running'); return; } fs.unlinkSync(LOCK); } catch (e) {}
  fs.writeFileSync(LOCK, String(process.pid), { flag: 'wx' });
  const started = new Date().toISOString();                                     // a click during a sync still gets its own run
  try {
    const strains = await readTab(g.sheets, 'Label Strains');
    if (!strains || !strains.length) throw new Error('the "Label Strains" tab is missing or empty');
    const lab = await labTotals(g), cv = await readCultivera();
    const o = core.makeLists({ lots: cv.lots, harvests: cv.harvests, labs: lab.labs, strains });
    const now = new Date().toISOString(), loaded = Object.values(o.tabs).flat().length;
    if (dry) { core.TABS.forEach(t => log(t + ': ' + (o.tabs[t].map(r => r.Pick).join(' ; ') || 'none'))); o.left.forEach(x => log('HELD ' + x.Product + ' ' + x.Lot + ': ' + x.Reason)); o.warn.forEach(x => log('NOTE ' + x.Pick + ': ' + x.Note)); if (lab.note) log(lab.note); return; }
    await writeTab(g.sheets, 'Label Files', [['File', 'Synced', 'Lots', 'Data']].concat(core.TABS.map(t => [t + '.xlsx', now, String(o.tabs[t].length), o.files[t + '.xlsx'].toString('base64')])));
    await writeTab(g.sheets, 'Label Held Back', [['Product', 'Lot', 'Units', 'Why']].concat(o.left.map(x => [x.Product, x.Lot, String(x.Units), x.Reason]), o.warn.map(x => [x.Pick, x.Lot, '', 'Prints, but with ' + x.Note])));
    await status(g.sheets, { started, synced: now, result: 'OK' + (lab.note ? '. ' + lab.note : ''), loaded, held: o.left.length });
    log('synced: ' + loaded + ' lots loaded, ' + o.left.length + ' held back. ' + lab.note);
  } catch (e) {
    const why = String(e.message).split('\n')[0]; log('ERROR ' + why);
    await status(g.sheets, { started, synced: st.Synced, result: 'ERROR: ' + why, loaded: st['Lots loaded'], held: st['Lots held back'] }).catch(() => {});
    process.exitCode = 1;                                                       // the last good lists stay in place
  } finally { try { fs.unlinkSync(LOCK); } catch (e) {} }
}
if (require.main === module) main().catch(e => { log('ERROR ' + String(e.message).split('\n')[0]); process.exitCode = 1; });
module.exports = { gather, main };
