// sample-submitter.js — builds Redbird's trade-sample orders in Cultivera.
// Runs on the redbird-sync VM from cron (hourly), next to download.js:
//
//   cd /opt/redbird-sync && node sample-submitter.js            normal run
//   node sample-submitter.js --dry-run                          log in, find each store, build nothing
//   node sample-submitter.js --cart-only                        build 20-day orders as carts too (no submit)
//
// Reads two tabs on CRM Master that the Apps Script trip planner fills:
//
//  "Sample Orders"   (20-day rule)  Status "To submit"  → one SUBMITTED order per store,
//                    every line marked Trade Sample, est. delivery date set, not manifested.
//                    Writes Status "Submitted" + the Cultivera order #, and logs a
//                    "sample" row to Activity_Log.
//  "Trip Pick List"  (store visits) Cultivera "To draft" → one CART per stop (a draft):
//                    Josh reviews and submits it. Writes "Cart drafted" + the cart #.
//
// Safety: a store that already has an open cart is left alone; nothing is submitted
// unless every line is in the cart, marked Trade Sample, and the grand total is $0.00;
// a row is set to "Submitting" before the submit click, so a crash can never lead to
// a second order (the next run marks it "Check Cultivera" instead of retrying).
// Uses the Cultivera login in .env (CULTIVERA_USER / CULTIVERA_PASSWORD) and the
// service account in credentials.json, the same as the order sync.
'use strict';
const path = require('path');
const fs = require('fs');

const SPREADSHEET_ID = process.env.CRM_SHEET_ID || '1Nrz05Rr8B1-5-2HXIXByy_pL6TH9U6wz-HUgu9LSkjw';
const ORDERS_TAB = 'Sample Orders';
const PICK_TAB = 'Trip Pick List';
const LOG_TAB = 'Activity_Log';
const MAX_JOBS = parseInt(process.env.SAMPLE_MAX_JOBS || '15', 10);   // per run
const LEAD_DAYS = 7;                                                   // est. delivery is never closer than this...
const MIN_LEAD_DAYS = 2;                                               // ...when a queued date has already gone by

// ── small helpers ───────────────────────────────────────────────────────────
const log = (...a) => console.log('[' + new Date().toISOString() + ']', ...a);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const esc = s => String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
function colLetter(i) { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
function iso(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function parseDay(v) {
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/); if (m) return new Date(m[3].length === 2 ? 2000 + +m[3] : +m[3], +m[1] - 1, +m[2]);
  return null;
}
function today() { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function addDays(d, n) { const x = new Date(d.getTime()); x.setDate(x.getDate() + n); return x; }
function cultiveraDate(d) { return String(d.getMonth() + 1).padStart(2, '0') + '/' + String(d.getDate()).padStart(2, '0') + '/' + d.getFullYear() + ' 12:00 AM'; }
function stamp() { const d = new Date(); return iso(d) + ' ' + String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); }

// ── Google Sheets ───────────────────────────────────────────────────────────
async function googleSheets() {
  const { google } = require('googleapis');
  const auth = new google.auth.GoogleAuth({ keyFile: path.join(__dirname, 'credentials.json'), scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
  return google.sheets({ version: 'v4', auth: await auth.getClient() });
}
// A tab as { header, rows: [{ _row, Col: value, ... }] }, or null if it doesn't exist yet.
async function readTab(sheets, name) {
  try {
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: "'" + name + "'!A1:Z", valueRenderOption: 'FORMATTED_VALUE' });
    const v = r.data.values || [];
    if (!v.length) return { name, header: [], rows: [] };
    const header = v[0].map(h => String(h).trim());
    const rows = v.slice(1).map((row, i) => { const o = { _row: i + 2 }; header.forEach((h, j) => { if (h && o[h] === undefined) o[h] = row[j] === undefined ? '' : String(row[j]); }); return o; });
    return { name, header, rows };
  } catch (e) {
    if (/Unable to parse range/i.test(String(e.message))) return null;
    throw e;
  }
}
async function setCells(sheets, tab, rows, values) {
  const data = [];
  rows.forEach(r => Object.keys(values).forEach(col => {
    const j = tab.header.indexOf(col);
    if (j < 0) return;
    data.push({ range: "'" + tab.name + "'!" + colLetter(j) + r._row, values: [[values[col]]] });
    r[col] = values[col];
  }));
  if (data.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SPREADSHEET_ID, requestBody: { valueInputOption: 'RAW', data } });
}
async function appendLog(sheets, row) {
  await sheets.spreadsheets.values.append({ spreadsheetId: SPREADSHEET_ID, range: "'" + LOG_TAB + "'!A1", valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: [row] } });
}

// ── the queue ───────────────────────────────────────────────────────────────
async function buildQueue(sheets) {
  const jobs = [], stale = [];
  const orders = await readTab(sheets, ORDERS_TAB);
  if (orders) {
    const groups = {};
    orders.rows.forEach(r => {
      if (r['Status'] === 'Submitting') stale.push({ tab: orders, row: r, statusCol: 'Status' });
      if (r['Status'] !== 'To submit') return;
      const k = [r['License #'], r['Estimated delivery'], r['Trigger order']].join('|');
      (groups[k] = groups[k] || []).push(r);
    });
    Object.keys(groups).forEach(k => {
      const rows = groups[k], r = rows[0];
      jobs.push({ kind: 'order', tab: orders, rows, store: r['Store'], license: String(r['License #'] || '').trim(),
        est: parseDay(r['Estimated delivery']), transporter: r['Transporter'] || '', trigger: r['Trigger order'],
        products: rows.map(x => x['Product']), statusCol: 'Status', idCol: 'Cultivera order #' });
    });
  }
  const pick = await readTab(sheets, PICK_TAB);
  if (pick) {
    const groups = {};
    pick.rows.forEach(r => {
      if (r['Cultivera'] === 'Building cart') stale.push({ tab: pick, row: r, statusCol: 'Cultivera' });
      if (r['Cultivera'] !== 'To draft') return;
      const k = [r['Trip'], r['License #'], r['Stop date']].join('|');
      (groups[k] = groups[k] || []).push(r);
    });
    Object.keys(groups).forEach(k => {
      const rows = groups[k], r = rows[0];
      jobs.push({ kind: 'cart', tab: pick, rows, store: r['Store'], license: String(r['License #'] || '').trim(),
        est: parseDay(r['Stop date']), trip: r['Trip'], products: rows.map(x => x['Product']), statusCol: 'Cultivera', idCol: 'Cultivera cart #' });
    });
  }
  // Soonest delivery first, so a short run still gets the urgent ones done.
  jobs.sort((a, b) => (a.est ? a.est.getTime() : 0) - (b.est ? b.est.getTime() : 0));
  return { jobs, stale };
}

// ── Cultivera ───────────────────────────────────────────────────────────────
class Cultivera {
  constructor(page, base) { this.page = page; this.base = base; }

  async login() {
    const p = this.page;
    if (!process.env.CULTIVERA_USER || !process.env.CULTIVERA_PASSWORD) throw new Error('CULTIVERA_USER / CULTIVERA_PASSWORD missing from .env');
    await p.goto(this.base + '/#/sign-in', { waitUntil: 'domcontentloaded' });
    await p.waitForSelector('input[placeholder="Email address"]', { timeout: 30000 });
    await p.fill('input[placeholder="Email address"]', process.env.CULTIVERA_USER);
    await p.fill('input[placeholder="Password"]', process.env.CULTIVERA_PASSWORD);
    await p.click('button:has-text("LOGIN")');
    await p.waitForFunction(() => !location.href.includes('sign-in'), null, { timeout: 30000 });
    log('Logged in to Cultivera.');
  }

  // Sales > Accounts, "My Accounts" off, search the license, return the account row.
  async findAccount(license) {
    const p = this.page;
    await p.goto(this.base + '/sales#/accounts', { waitUntil: 'domcontentloaded' });
    const search = p.locator('input[ng-model="vm.clientCriteria.SearchKey"]');
    await search.waitFor({ timeout: 30000 });
    const mine = p.locator('#myonoffswitch');
    if (await mine.count() && await mine.isChecked()) {
      const label = p.locator('label[for="myonoffswitch"]');
      if (await label.count()) await label.click(); else await mine.click({ force: true });
      await sleep(1500);
    }
    await search.fill('');
    await search.type(license, { delay: 30 });
    await search.press('Enter');
    const row = p.locator('tr', { has: p.locator('a[href*="client-cart/"]') }).filter({ hasText: new RegExp('\\b' + esc(license) + '\\b') });
    try { await row.first().waitFor({ timeout: 20000 }); } catch (e) { throw new Error('Store with license ' + license + ' not found in Cultivera accounts'); }
    if (await row.count() > 1) throw new Error((await row.count()) + ' Cultivera accounts match license ' + license);
    const link = row.first().locator('a[href*="client-cart/"]').first();
    const href = await link.getAttribute('href');
    return { row: row.first(), href, clientId: (href.match(/client-cart\/(\d+)/) || [])[1] };
  }

  // Opens a NEW cart for the account and lands on the Build page. Returns the cart id.
  async newCart(acct) {
    const p = this.page;
    await p.goto(this.base + '/sales' + acct.href.replace(/^.*?(#\/client-cart\/)/, '$1'), { waitUntil: 'domcontentloaded' });
    const start = p.locator('button:has-text("Start new Cart")');
    const addBtn = p.locator('button[ng-click="vm.addProductFromInventory()"]');
    await Promise.race([start.waitFor({ timeout: 20000 }), addBtn.waitFor({ timeout: 20000 })]).catch(() => {});
    if (!(await start.isVisible().catch(() => false))) {
      throw new Error('Store already has an open cart in Cultivera, left it alone (finish or delete it, then set the row back)');
    }
    await start.click();
    await addBtn.waitFor({ timeout: 20000 });
    await addBtn.click();
    await p.waitForURL(/new-order\?cartId=\d+/, { timeout: 20000 });
    const cartId = (p.url().match(/cartId=(\d+)/) || [])[1];
    await p.locator('input[ng-model="vm.searchText"]').waitFor({ timeout: 20000 });
    return cartId;
  }

  // Build page: search the strain, put 1 of the exact product in the cart.
  async addProduct(product) {
    const p = this.page;
    const strain = String(product).split(' - ').pop().trim();
    const search = p.locator('input[ng-model="vm.searchText"]');
    await search.fill('');
    await search.type(strain, { delay: 20 });
    const row = p.locator('.no-product-row').filter({ has: p.locator('.no-product-name', { hasText: new RegExp('^\\s*' + esc(product) + '\\s*$') }) });
    // Results come one page at a time (a strain can have 20+ products): look on each page.
    await p.locator('.no-product-row').first().waitFor({ timeout: 15000 }).catch(() => {});
    await sleep(800);
    let found = await row.count() > 0;
    for (let pg = 0; !found && pg < 15; pg++) {
      const next = p.locator('button, a').filter({ hasText: /^\s*Next\b/ }).first();
      if (!(await next.count()) || !(await next.isVisible()) || await next.isDisabled().catch(() => false) ||
          /disabled/.test((await next.getAttribute('class')) || '')) break;
      const before = (await p.locator('.no-product-name').allInnerTexts()).join('|');
      await next.click();
      await p.waitForFunction(b => [...document.querySelectorAll('.no-product-name')].map(e => e.innerText).join('|') !== b, before, { timeout: 10000 }).catch(() => {});
      await sleep(500);
      if ((await p.locator('.no-product-name').allInnerTexts()).join('|') === before) break;   // last page
      found = await row.count() > 0;
    }
    if (!found) {
      log('  search "' + strain + '" showed: ' + (await p.locator('.no-product-name').allInnerTexts()).join(' / '));
      throw new Error('Not available in Cultivera: ' + product);
    }
    await row.first().locator('input.no-qty-input').fill('1');
    await row.first().locator('button.no-add-btn').click();
    await row.first().locator('text=In cart').waitFor({ timeout: 10000 }).catch(() => sleep(1500));
  }

  // Full view: select every line, Mark Trade Samples, check the cart is exactly the pack.
  async markSamplesAndCheck(products) {
    const p = this.page;
    await p.locator('button.cvs-opt:has-text("Full view")').click();
    await p.waitForURL(/#\/cart\/\d+/, { timeout: 20000 });
    const items = p.locator('input[ng-model="i.selected"]');
    await items.first().waitFor({ timeout: 20000 });
    const n = await items.count();
    for (let i = 0; i < n; i++) if (!(await items.nth(i).isChecked())) await items.nth(i).check();
    await p.locator('button[ng-click="vm.markSamples(1)"]').click();
    const dlg = p.locator('.sweet-alert.visible');
    await dlg.waitFor({ timeout: 10000 });
    await dlg.locator('button.confirm').click();
    await dlg.waitFor({ state: 'hidden', timeout: 10000 }).catch(() => {});
    await sleep(2000);
    const rows = p.locator('tr', { has: p.locator('input[ng-model="i.selected"]') });
    const texts = await rows.allInnerTexts();
    const problems = [];
    if (texts.length !== products.length) problems.push('cart has ' + texts.length + ' lines, expected ' + products.length);
    products.forEach(prod => {
      const t = texts.find(x => x.includes(prod));
      if (!t) problems.push('missing ' + prod);
      else if (!/Trade Sample/i.test(t)) problems.push(prod + ' not marked Trade Sample');
    });
    if (problems.length) throw new Error('Cart check failed: ' + problems.join('; '));
  }

  // Deletes a cart this job made (only used when building it failed).
  async deleteCart(cartId) {
    const p = this.page;
    await p.goto(this.base + '/sales#/cart/' + cartId, { waitUntil: 'domcontentloaded' });
    const del = p.locator('button[ng-click="vm.removeCart()"]');
    await del.waitFor({ timeout: 20000 });
    await del.click();
    const dlg = p.locator('.sweet-alert.visible');
    await dlg.waitFor({ timeout: 10000 });
    await dlg.locator('button.confirm').click();
    await p.waitForURL(/open-carts/, { timeout: 20000 });
  }

  async setEstDate(d, saveSelector) {
    const p = this.page;
    const input = p.locator('input[placeholder="Est. Delivery Date"]').first();
    await input.waitFor({ timeout: 15000 });
    await input.click({ clickCount: 3 });
    await input.fill(cultiveraDate(d));
    await input.press('Tab');
    await p.locator(saveSelector).first().click();
    await sleep(2000);
    return (await input.inputValue()).startsWith(cultiveraDate(d).slice(0, 10));
  }

  async grandTotalIsZero() {
    const body = (await this.page.locator('body').innerText()).replace(/\s+/g, ' ');
    const m = body.match(/Grand Total \$ ?([\d,]+\.\d\d)/i);
    return !!m && parseFloat(m[1].replace(/,/g, '')) === 0;
  }

  // Review Order → est. date → Submit Order. beforeSubmit() runs right before the click.
  async submit(est, beforeSubmit) {
    const p = this.page;
    await p.locator('button[ng-click="vm.reviewOrder()"]').click();
    await p.waitForURL(/review-order\/\d+/, { timeout: 20000 });
    await this.setEstDate(est, 'button.ro-save-date');
    if (!(await this.grandTotalIsZero())) throw new Error('Grand total is not $0.00 on the review page, not submitted');
    await beforeSubmit();
    await p.locator('button[ng-click="vm.submitOrder()"]').click();
    const dlg = p.locator('.sweet-alert.visible');
    if (await dlg.waitFor({ timeout: 4000 }).then(() => true).catch(() => false)) await dlg.locator('button.confirm').click();
    await p.waitForURL(/#\/order\/\d+\/\d+/, { timeout: 45000 });
    const m = p.url().match(/#\/order\/(\d+)\/(\d+)/);
    const orderNo = m[2];
    // The date entered on the review page doesn't always stick: set it again on the order.
    await p.locator('input[placeholder="Est. Delivery Date"]').first().waitFor({ timeout: 20000 });
    let estOk = (await p.locator('input[placeholder="Est. Delivery Date"]').first().inputValue()).startsWith(cultiveraDate(est).slice(0, 10));
    if (!estOk) estOk = await this.setEstDate(est, 'button:has-text("Save date")');
    return { orderNo, estOk };
  }
}

// ── one job ─────────────────────────────────────────────────────────────────
async function runJob(c, sheets, job, opts) {
  const label = (job.kind === 'order' ? 'Sample order' : 'Trip cart') + ' for ' + job.store + ' (' + job.license + ')';
  if (!job.license) throw new Error('No license on file');
  let est = job.est;
  if (job.kind === 'order' && (!est || est < addDays(today(), MIN_LEAD_DAYS))) est = addDays(today(), LEAD_DAYS);   // queued date already gone by
  const acct = await c.findAccount(job.license);
  if (opts.dryRun) { log('DRY RUN ' + label + ': account found (client ' + acct.clientId + '), would add ' + job.products.join(', ')); return; }
  log(label + ': building cart with ' + job.products.length + ' lines');
  await setCells(sheets, job.tab, job.rows, { [job.statusCol]: job.kind === 'order' ? 'Submitting' : 'Building cart' });
  let cartId = '';
  try {
    cartId = await c.newCart(acct);
    for (const prod of job.products) await c.addProduct(prod);
    await c.markSamplesAndCheck(job.products);
  } catch (e) {
    let note = '';
    if (cartId) note = await c.deleteCart(cartId).then(() => ' · the half-built cart ' + cartId + ' was deleted', () => ' · cart ' + cartId + ' is still open in Cultivera: delete it by hand');
    e.message = String(e.message).split('\n')[0] + note;
    e.beforeSubmit = true;
    throw e;
  }
  if (job.kind === 'cart' || opts.cartOnly) {
    await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Cart drafted', [job.idCol]: cartId,
      Notes: stamp() + ' · trade-sample cart ready for ' + iso(est || today()) + ': review and submit it in Cultivera' });
    log(label + ': cart ' + cartId + ' drafted');
    return;
  }
  let submitted = false;
  const res = await c.submit(est, async () => { submitted = true; }).catch(e => { e.beforeSubmit = !submitted; e.cartId = cartId; throw e; });
  await setCells(sheets, job.tab, job.rows, { Status: 'Submitted', [job.idCol]: res.orderNo,
    Notes: stamp() + ' · submitted, est. delivery ' + iso(est) + (res.estOk ? '' : ' (CHECK: est. date did not save)') + (job.transporter ? ' · ' + job.transporter : '') });
  await appendLog(sheets, [stamp() + ':00', job.store, 'sample',
    'Trade sample order ' + res.orderNo + ' submitted: ' + job.products.join(', ') + ' · est. delivery ' + iso(est) +
    (job.transporter ? ' · ' + job.transporter : '') + ' · 20 days after ' + job.trigger, 'Sample submitter', iso(est)]);
  log(label + ': order ' + res.orderNo + ' submitted, est ' + iso(est) + (res.estOk ? '' : ' (est date did not save)'));
}

// ── main ────────────────────────────────────────────────────────────────────
async function run(opts) {
  opts = Object.assign({ base: 'https://wa.cultiverapro.com', headless: process.env.HEADLESS !== 'false' }, opts || {});
  const sheets = opts.sheets || await googleSheets();
  const { jobs, stale } = await buildQueue(sheets);
  for (const s of (opts.dryRun ? [] : stale)) {
    await setCells(sheets, s.tab, [s.row], { [s.statusCol]: 'Check Cultivera', Notes: stamp() + ' · the job stopped mid-way last run: look in Cultivera before setting this back' });
  }
  if (!jobs.length) { log('Nothing to build.' + (stale.length ? ' (' + stale.length + ' row(s) marked Check Cultivera)' : '')); return { done: 0 }; }
  log(jobs.length + ' job(s) queued' + (jobs.length > MAX_JOBS ? ', doing the first ' + MAX_JOBS : '') + (opts.dryRun ? ' (dry run)' : ''));

  const { chromium } = opts.playwright || require('playwright');
  const browser = await chromium.launch({ headless: opts.headless });
  const page = await (await browser.newContext()).newPage();
  const c = new Cultivera(page, opts.base);
  let done = 0, failed = 0;
  try {
    await c.login();
    for (const job of jobs.slice(0, MAX_JOBS)) {
      try { await runJob(c, sheets, job, opts); done++; }
      catch (e) {
        failed++;
        e.message = String(e.message).split('\n')[0];   // Playwright appends a long call log
        log('ERROR ' + job.kind + ' ' + job.store + ' (' + job.license + '): ' + e.message);
        const shot = path.join(__dirname, 'logs', 'sample-error-' + Date.now() + '.png');
        try { fs.mkdirSync(path.dirname(shot), { recursive: true }); await page.screenshot({ path: shot, fullPage: true }); } catch (x) {}
        const status = e.beforeSubmit === false ? 'Check Cultivera' : 'Error';
        await setCells(sheets, job.tab, job.rows, { [job.statusCol]: status,
          Notes: stamp() + ' · ' + e.message + (e.beforeSubmit === false ? ' · the submit was clicked: look in Cultivera before setting this back' : ' · set back to "' + (job.kind === 'order' ? 'To submit' : 'To draft') + '" to retry') }).catch(() => {});
      }
    }
  } finally { await browser.close(); }
  log('Done: ' + done + (opts.dryRun ? ' checked' : ' built') + ', ' + failed + ' failed.');
  return { done, failed };
}

module.exports = { run, buildQueue, Cultivera, colLetter, cultiveraDate };

if (require.main === module) {
  try { require('./load-env'); } catch (e) {}
  const lock = path.join(require('os').tmpdir(), 'sample-submitter.lock');
  try {
    const old = fs.existsSync(lock) ? parseInt(fs.readFileSync(lock, 'utf8'), 10) : 0;
    if (old) { try { process.kill(old, 0); log('Another run is still going (pid ' + old + '), skipping.'); process.exit(0); } catch (e) { /* stale lock */ } }
    fs.writeFileSync(lock, String(process.pid));
  } catch (e) {}
  const args = process.argv.slice(2);
  run({ dryRun: args.includes('--dry-run'), cartOnly: args.includes('--cart-only') })
    .then(() => { try { fs.unlinkSync(lock); } catch (e) {} })
    .catch(e => { log('FAILED: ' + (e.stack || e.message)); try { fs.unlinkSync(lock); } catch (x) {} process.exit(1); });
}
