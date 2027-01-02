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
//                    est. delivery = the queued date, delivered by Terpene Transit. Also logs
//                    a "sample" row to Activity_Log.
//  "Trip Pick List"  (store visits) Cultivera "To submit" → one SUBMITTED order per stop,
//                    est. delivery = the stop date (Josh drives them).
//  "VMI Reorders"   (VMI stores)   rows set to "Approve" → one regular (paid) order per store, once
//                                  none of that store's rows is still "Draft" (the rest set to "Skip"); the
//                    Approved qty of each line (blank = Suggested qty, 0 = leave out).
//  "Order Owners"    (written here) Order # → salesperson and portal flag, from the same scan.
//  "Order Releases" (written here) Order # → release day, read from Cultivera's fulfillment API
//                    every run. OrdersLog has no release date, so the 20-day rule reads this tab.
// Every order: all lines marked Trade Sample, not manifested, and ONE line sublotted
// (Sublot Selected) so it lands in Partially Sublotted on the Fulfillment board.
// Cultivera refuses Skip Sublot on samples, so this is a real sublot of one line.
// If the sublot step fails, the row says "Submitted · sublot pending" and the next run
// retries only that step.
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
const RELEASES_TAB = 'Order Releases';
const OWNERS_TAB = 'Order Owners';          // Order # → Cultivera salesperson + portal flag (OrdersLog has neither)
const VMI_TAB = 'VMI Reorders';             // VMI reorder drafts; Scott sets Status "Approve" to have one submitted
const VMI_LEAD_DAYS = 7;                    // est. delivery of an approved VMI reorder     // Order # → the day Cultivera released it (CCRS manifest upload)
const AFTER_RELEASE_DAYS = 20;             // the 20-day rule counts from the release, never the est. delivery date
const MAX_JOBS = parseInt(process.env.SAMPLE_MAX_JOBS || '15', 10);   // per run
const LEAD_DAYS = 7;                                                   // est. delivery is never closer than this...
const MIN_LEAD_DAYS = 2;
const SUBLOT_PENDING = 'Submitted · sublot pending';                                               // ...when a queued date has already gone by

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
// "1/6/2027 12:00 AM" and "01/06/2027" are the same day: compare the parsed date, not the text.
function sameDay(text, d) {
  const m = String(text || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return !!m && +m[1] === d.getMonth() + 1 && +m[2] === d.getDate() && +m[3] === d.getFullYear();
}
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
  const jobs = [], stale = [], sublots = {};
  // Orders already submitted whose one-line sublot still has to be done (one job per order).
  const addSublot = (tab, r, statusCol) => {
    const fid = (String(r['Notes'] || '').match(/fid (\d+)/) || [])[1];
    const k = tab.name + '|' + (r['Cultivera order #'] || fid);
    if (!sublots[k]) { sublots[k] = { kind: 'sublot', tab, rows: [], store: r['Store'], license: String(r['License #'] || '').trim(), fid, orderNo: r['Cultivera order #'], statusCol }; jobs.push(sublots[k]); }
    sublots[k].rows.push(r);
  };
  const orders = await readTab(sheets, ORDERS_TAB);
  if (orders) {
    const groups = {};
    orders.rows.forEach(r => {
      if (r['Status'] === 'Submitting') stale.push({ tab: orders, row: r, statusCol: 'Status' });
      if (r['Status'] === SUBLOT_PENDING) { addSublot(orders, r, 'Status'); return; }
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
      if (r['Cultivera'] === 'Building cart' || r['Cultivera'] === 'Submitting') stale.push({ tab: pick, row: r, statusCol: 'Cultivera' });
      if (r['Cultivera'] === SUBLOT_PENDING) { addSublot(pick, r, 'Cultivera'); return; }
      if (r['Cultivera'] !== 'To submit' && r['Cultivera'] !== 'To draft') return;
      const k = [r['Trip'], r['License #'], r['Stop date']].join('|');
      (groups[k] = groups[k] || []).push(r);
    });
    Object.keys(groups).forEach(k => {
      const rows = groups[k], r = rows[0];
      jobs.push({ kind: 'trip', tab: pick, rows, store: r['Store'], license: String(r['License #'] || '').trim(),
        est: parseDay(r['Stop date']), trip: r['Trip'], products: rows.map(x => x['Product']), statusCol: 'Cultivera',
        idCol: pick.header.indexOf('Cultivera order #') >= 0 ? 'Cultivera order #' : 'Cultivera cart #' });
    });
  }
  const vmi = await readTab(sheets, VMI_TAB);
  if (vmi) {
    // Scott decides row by row: Approve (with Approved qty, or the Suggested qty) or Skip. A store's
    // order goes in only once none of its rows is still Draft, so it never submits half-reviewed.
    const groups = {}, undecided = {};
    vmi.rows.forEach(r => {
      if (r['Status'] === 'Submitting') stale.push({ tab: vmi, row: r, statusCol: 'Status' });
      const k = [r['License #'], r['Last order']].join('|'), st = String(r['Status'] || '').trim();
      if (/^(draft|)$/i.test(st) && r['Product']) undecided[k] = true;
      if (!/^approved?$/i.test(st)) return;
      (groups[k] = groups[k] || []).push(r);
    });
    Object.keys(groups).forEach(k => {
      if (undecided[k]) return;
      const rows = groups[k], r = rows[0];
      const lines = [];
      rows.forEach(x => {
        const a = String(x['Approved qty'] || '').trim();
        const q = a === '' ? parseInt(String(x['Suggested qty'] || '0').replace(/,/g, ''), 10) : parseInt(a.replace(/,/g, ''), 10);
        if (q > 0 && x['Product']) lines.push({ product: String(x['Product']).trim(), qty: q });
      });
      jobs.push({ kind: 'vmi', tab: vmi, rows, store: r['Store'], license: String(r['License #'] || '').trim(),
        est: vmiDelivery(r['Proposed delivery']), lines, products: lines.map(l => l.product), statusCol: 'Status', idCol: 'Cultivera order #' });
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
  async addProduct(product, qty = 1) {
    const p = this.page;
    const strain = String(product).split(' - ').pop().trim();
    const search = p.locator('input[ng-model="vm.searchText"]');
    // Cultivera re-runs the search ~300 ms after typing and swaps the list: set the whole text
    // at once, then wait until every listed product belongs to this strain before touching a row.
    // Always re-run the search, even when the box already holds this strain: after the last
    // product the list may still be on page 2+, and paging below only moves forward.
    {
      if ((await search.inputValue()).trim() !== '') {
        await search.fill('');
        await sleep(800);
      }
      await search.fill(strain);
      await p.waitForFunction(s => {
        const n = [...document.querySelectorAll('.no-product-name')].map(e => e.innerText.toLowerCase());
        return n.length > 0 && n.every(t => t.includes(s));
      }, strain.toLowerCase(), { timeout: 15000 }).catch(() => {});
      await sleep(1000);
    }
    // The name cell can carry a tag on a second line ("Bought this week"): match the first line only.
    const rows = p.locator('.no-product-row');
    const idx = async () => (await p.locator('.no-product-name').allInnerTexts()).findIndex(t => t.split('\n')[0].trim() === product);
    // After an Add, Cultivera refreshes the list; a check made mid-refresh sees no rows. Give it a few tries.
    let found = (await idx()) >= 0;
    for (let t = 0; !found && t < 4; t++) { await sleep(1500); found = (await idx()) >= 0; }
    // Results come one page at a time: look on each page.
    for (let pg = 0; !found && pg < 15; pg++) {
      const next = p.locator('button, a').filter({ hasText: /^\s*Next\b/ }).first();
      if (!(await next.count()) || !(await next.isVisible()) || await next.isDisabled().catch(() => false) ||
          /disabled/.test((await next.getAttribute('class')) || '')) break;
      const before = (await p.locator('.no-product-name').allInnerTexts()).join('|');
      await next.click();
      await p.waitForFunction(b => [...document.querySelectorAll('.no-product-name')].map(e => e.innerText).join('|') !== b, before, { timeout: 10000 }).catch(() => {});
      await sleep(500);
      if ((await p.locator('.no-product-name').allInnerTexts()).join('|') === before) break;   // last page
      found = (await idx()) >= 0;
    }
    if (!found) {
      log('  search "' + strain + '" showed: ' + (await p.locator('.no-product-name').allInnerTexts()).join(' / '));
      throw new Error('Not available in Cultivera: ' + product);
    }
    const inCart = () => p.waitForFunction(prod => {
      const r = [...document.querySelectorAll('.no-product-row')].find(x => (x.querySelector('.no-product-name') || {}).innerText.split('\n')[0].trim() === prod);
      return r && /In cart/i.test(r.innerText);
    }, product, { timeout: 8000 }).then(() => true, () => false);
    for (let attempt = 0; attempt < 2; attempt++) {
      const hit = rows.nth(await idx());   // re-find the row each time: the list may have re-rendered
      await hit.locator('input.no-qty-input').fill(String(qty));
      await hit.locator('button.no-add-btn').click();
      if (await inCart()) return;
      await sleep(1500);
    }
    throw new Error('Could not add ' + product + ' to the cart (no "In cart" mark after 2 tries)');
  }

  // Full view: select every line, Mark Trade Samples, check the cart is exactly the pack.
  async markSamplesAndCheck(products) {
    const p = this.page;
    await p.locator('button.cvs-opt:has-text("Full view")').click();
    await p.waitForURL(/#\/cart\/\d+/, { timeout: 20000 });
    const items = p.locator('input[ng-model="i.selected"]');
    // Wait for the lines to exist (not necessarily on screen); reload once if they don't show.
    let ok = await items.first().waitFor({ state: 'attached', timeout: 15000 }).then(() => true, () => false);
    if (!ok) { await p.reload({ waitUntil: 'domcontentloaded' }); ok = await items.first().waitFor({ state: 'attached', timeout: 20000 }).then(() => true, () => false); }
    if (!ok) {
      log('  Full view page text: ' + (await p.locator('body').innerText()).replace(/\s+/g, ' ').slice(0, 600));
      throw new Error('Full view showed no cart lines (url ' + p.url().replace(/^.*#/, '#') + ')');
    }
    const n = await items.count();
    for (let i = 0; i < n; i++) if (!(await items.nth(i).isChecked())) await items.nth(i).check({ force: true });
    await p.locator('button[ng-click="vm.markSamples(1)"]').click();
    const dlg = p.locator('.sweet-alert.visible');
    await dlg.waitFor({ timeout: 10000 });
    await dlg.locator('button.confirm').click();
    await dlg.waitFor({ state: 'hidden', timeout: 10000 }).catch(() => {});
    await sleep(2000);
    const rows = p.locator('tr', { has: p.locator('input[ng-model="i.selected"]') });
    const texts = await rows.evaluateAll(els => els.map(e => (e.textContent || '').replace(/\s+/g, ' ')));
    const problems = [];
    if (texts.length !== products.length) problems.push('cart has ' + texts.length + ' lines, expected ' + products.length);
    products.forEach(prod => {
      const t = texts.find(x => x.includes(prod));
      if (!t) problems.push('missing ' + prod);
      else if (!/Trade Sample/i.test(t)) problems.push(prod + ' not marked Trade Sample');
    });
    if (problems.length) throw new Error('Cart check failed: ' + problems.join('; '));
  }

  // Full view of a regular (paid) order: exactly these lines, none marked Trade Sample.
  async checkPaidCart(lines) {
    const p = this.page;
    await p.locator('button.cvs-opt:has-text("Full view")').click();
    await p.waitForURL(/#\/cart\/\d+/, { timeout: 20000 });
    const items = p.locator('input[ng-model="i.selected"]');
    const ok = await items.first().waitFor({ state: 'attached', timeout: 20000 }).then(() => true, () => false);
    if (!ok) throw new Error('Full view showed no cart lines (url ' + p.url().replace(/^.*#/, '#') + ')');
    await sleep(1500);
    const rows = p.locator('tr', { has: p.locator('input[ng-model="i.selected"]') });
    const texts = await rows.evaluateAll(els => els.map(e => (e.textContent || '').replace(/\s+/g, ' ')));
    const problems = [];
    if (texts.length !== lines.length) problems.push('cart has ' + texts.length + ' lines, expected ' + lines.length);
    lines.forEach(l => { if (!texts.some(x => x.includes(l.product))) problems.push('missing ' + l.product); });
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

  // The date box is a Kendo DateTimePicker. Typing into it does not always reach Angular, which
  // leaves "Save date" disabled: set the value through the widget, fire its change event, then save.
  async setEstDate(d, saveSelector, inputSelector = 'input[placeholder="Est. Delivery Date"]') {
    const p = this.page;
    const input = p.locator(inputSelector).first();
    await input.waitFor({ state: 'attached', timeout: 15000 });
    const viaWidget = await input.evaluate((el, t) => {
      const jq = window.jQuery || window.$;
      const w = jq && (jq(el).data('kendoDateTimePicker') || jq(el).data('kendoDatePicker'));
      if (!w) return false;
      w.value(new Date(t)); w.trigger('change'); return true;
    }, d.getTime()).catch(() => false);
    if (!viaWidget) {
      await input.click({ clickCount: 3 });
      await input.fill(cultiveraDate(d));
      await input.press('Tab');
    }
    await sleep(600);
    const save = p.locator(saveSelector).first();
    if (await save.isEnabled().catch(() => false)) { await save.click(); await sleep(2000); }
    return sameDay(await input.inputValue(), d);
  }

  async grandTotalIsZero() {
    const body = (await this.page.locator('body').innerText()).replace(/\s+/g, ' ');
    const m = body.match(/Grand Total \$ ?([\d,]+\.\d\d)/i);
    return !!m && parseFloat(m[1].replace(/,/g, '')) === 0;
  }

  // Review Order → est. date → Submit Order. beforeSubmit() runs right before the click.
  async submit(est, beforeSubmit, paid = false) {
    const p = this.page;
    await p.locator('button[ng-click="vm.reviewOrder()"]').click();
    await p.waitForURL(/review-order\/\d+/, { timeout: 20000 });
    await this.setEstDate(est, 'button.ro-save-date');
    if (!paid && !(await this.grandTotalIsZero())) throw new Error('Grand total is not $0.00 on the review page, not submitted');
    if (paid && (await this.grandTotalIsZero())) throw new Error('Grand total is $0.00 on a regular order, not submitted');
    await beforeSubmit();
    await p.locator('button[ng-click="vm.submitOrder()"]').click();
    const dlg = p.locator('.sweet-alert.visible');
    if (await dlg.waitFor({ timeout: 4000 }).then(() => true).catch(() => false)) await dlg.locator('button.confirm').click();
    await p.waitForURL(/#\/order\/\d+\/\d+/, { timeout: 45000 });
    const m = p.url().match(/#\/order\/(\d+)\/(\d+)/);
    const orderNo = m[2], fid = m[1];
    // Check the date stuck. On the order page the box is k-ng-model "vm.order.EstimateDeliveryDate"
    // (placeholder "Estimate"); the review page calls it "Est. Delivery Date". Never fail the job here:
    // the order exists, so a date problem is only noted.
    let estOk = false;
    try {
      const sel = 'input[k-ng-model="vm.order.EstimateDeliveryDate"]';
      await p.locator(sel).first().waitFor({ state: 'attached', timeout: 20000 });
      await sleep(1500);
      estOk = sameDay(await p.locator(sel).first().inputValue(), est);
      if (!estOk) estOk = await this.setEstDate(est, 'button:has-text("Save date")', sel);
    } catch (e) { estOk = false; }
    return { orderNo, fid, estOk };
  }

  // Fulfillment order page: sublot the first fully allocated line (Sublot Selected).
  // Leaves the order Partially Sublotted so fulfillment picks it up. Returns that line's product.
  async sublotOneLine(fid) {
    const p = this.page;
    const open = async (reload) => {
      if (reload) await p.reload({ waitUntil: 'domcontentloaded' });
      else await p.goto(this.base + '/fulfillment#/order/' + fid, { waitUntil: 'domcontentloaded' });
      // the real checkboxes are hidden (visibility:hidden) behind a styled label
      await p.locator('input[ng-model="i.selected"]').first().waitFor({ state: 'attached', timeout: 30000 });
      await sleep(1500);
    };
    await open();
    const boxes = p.locator('input[ng-model="i.selected"]');
    const lines = await boxes.evaluateAll(els => els.map(el => { const r = el.closest('tr') || el.parentElement.parentElement; return (r.innerText || '').replace(/\s+/g, ' ').trim(); }));
    if (lines.some(t => /\bSublotted\b/.test(t))) return '(a line was already sublotted)';
    const k = lines.findIndex(t => /Fully Allocated/i.test(t));
    if (k < 0) throw new Error('no line is allocated yet, so nothing can be sublotted');
    const tick = i => p.locator('div.checkbox-nice:has(input[ng-model="i.selected"]) > label').nth(i).click();
    for (let i = 0; i < lines.length; i++) if (await boxes.nth(i).isChecked()) await tick(i);
    await tick(k);
    await sleep(500);
    if (!(await boxes.nth(k).isChecked())) throw new Error('could not tick the line to sublot');
    await p.locator('a[ng-click="vm.sublotSelected()"]').click();
    const go = p.locator('.modal.in button[ng-click="vm.sublotSelectedOrder()"]');
    await go.waitFor({ timeout: 15000 });
    await go.click();
    const err = p.locator('.sweet-alert.visible');
    if (await err.waitFor({ timeout: 6000 }).then(() => true).catch(() => false)) {
      const msg = (await err.innerText()).replace(/\s+/g, ' ').trim();
      await err.locator('button.confirm').click().catch(() => {});
      if (/error|cannot|not /i.test(msg)) throw new Error('Cultivera refused the sublot: ' + msg.slice(0, 120));
    }
    await sleep(2000);
    await open(true);
    const body = (await p.locator('body').innerText()).replace(/\s+/g, ' ');
    if (!/PARTIALLY SUBLOTTED|\bSUBLOTTED\b/.test(body)) throw new Error('sublot did not show on the order');
    return (lines[k].match(/^\d*\s*(.+?)\s+(DOH|Fully Allocated)/) || [, lines[k].slice(0, 60)])[1];
  }
}


// ── release dates ───────────────────────────────────────────────────────────
// Cultivera's order export has no release date, so every run asks the fulfillment API for
// recent orders and records the day each was released (its CCRS manifest upload) on the
// "Order Releases" tab. A fulfillment id runs ~150–175 above its order #, so the scan covers
// fulfillment ids from (newest release on file − 400 orders) to (newest order + 200).
// Who each order belongs to: the VMI reorder drafts count only Scott Walsh's non-portal orders.
async function recordOwners(sheets, found) {
  let tab = await readTab(sheets, OWNERS_TAB);
  if (!tab) {
    await sheets.spreadsheets.batchUpdate({ spreadsheetId: SPREADSHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title: OWNERS_TAB } } }] } });
    await sheets.spreadsheets.values.update({ spreadsheetId: SPREADSHEET_ID, range: "'" + OWNERS_TAB + "'!A1", valueInputOption: 'RAW', requestBody: { values: [['Order #', 'Salesperson', 'Portal']] } });
    tab = { name: OWNERS_TAB, header: ['Order #', 'Salesperson', 'Portal'], rows: [] };
  }
  const have = {};
  tab.rows.forEach(r => { have[String(r['Order #']).replace(/\D/g, '')] = r; });
  const add = [], fix = [];
  found.forEach(([o, , rep, portal]) => {
    const n = String(parseInt(o, 10)); if (n === 'NaN' || !rep) return;
    const r = have[n];
    if (!r) { add.push([n, rep, portal]); have[n] = { 'Salesperson': rep, 'Portal': portal }; }
    else if (r._row && (r['Salesperson'] !== rep || r['Portal'] !== portal)) fix.push({ range: "'" + OWNERS_TAB + "'!B" + r._row + ':C' + r._row, values: [[rep, portal]] });
  });
  if (add.length) await sheets.spreadsheets.values.append({ spreadsheetId: SPREADSHEET_ID, range: "'" + OWNERS_TAB + "'!A1", valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: add } });
  if (fix.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SPREADSHEET_ID, requestBody: { valueInputOption: 'RAW', data: fix } });
  log('Order Owners: ' + add.length + ' added, ' + fix.length + ' corrected');
}

async function refreshReleases(c, sheets) {
  let tab = await readTab(sheets, RELEASES_TAB);
  if (!tab) {
    await sheets.spreadsheets.batchUpdate({ spreadsheetId: SPREADSHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title: RELEASES_TAB } } }] } });
    await sheets.spreadsheets.values.update({ spreadsheetId: SPREADSHEET_ID, range: "'" + RELEASES_TAB + "'!A1", valueInputOption: 'RAW', requestBody: { values: [['Order #', 'Released']] } });
    tab = { name: RELEASES_TAB, header: ['Order #', 'Released'], rows: [] };
  }
  const known = {};
  tab.rows.forEach(r => { const n = parseInt(String(r['Order #']).replace(/\D/g, ''), 10); if (n) known[n] = r['Released']; });
  const col = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: "'OrdersLog'!A2:A" });
  let newest = 0;
  (col.data.values || []).forEach(r => { const n = parseInt(String(r[0] || '').replace(/\D/g, ''), 10); if (n > newest && n < 1e7) newest = n; });
  const released = Object.keys(known).map(Number);
  const top = Math.max(newest, released.length ? Math.max(...released) : 0);
  if (!top) { log('Order Releases: no order numbers to go by, skipped'); return known; }
  const from = (released.length ? Math.max(...released) : top) - 400 + 150, to = top + 200 + 175;
  await c.page.goto(c.base + '/fulfillment#/', { waitUntil: 'domcontentloaded' });
  await c.page.waitForFunction(() => window.angular && angular.element(document.body).injector(), null, { timeout: 30000 });
  const found = await c.page.evaluate(async ([a, b]) => {
    const $http = angular.element(document.body).injector().get('$http');
    const out = [], ids = [];
    for (let f = a; f <= b; f++) ids.push(f);
    for (let i = 0; i < ids.length; i += 8) {
      await Promise.all(ids.slice(i, i + 8).map(f => $http.get('https://api-wa.cultiverapro.com/api/v1/fulfillment/order-pick-list/' + f)
        .then(r => { const d = r.data || {}; if (d.OrderNo) out.push([String(d.OrderNo), d.Released && d.CCRSUploadedDate ? d.CCRSUploadedDate : '', d.SalesPersonName || '', d.IsPortalOrder ? 'yes' : 'no']); }, () => {})));
    }
    return out;
  }, [from, to]);
  const add = [];
  await recordOwners(sheets, found);
  found.forEach(([o, up]) => {
    if (!up) return;
    const n = parseInt(o, 10); if (!n || known[n]) return;
    const day = iso(new Date(up));            // the VM runs on Pacific time, so this is the local day
    known[n] = day; add.push([String(n), day]);
  });
  if (add.length) await sheets.spreadsheets.values.append({ spreadsheetId: SPREADSHEET_ID, range: "'" + RELEASES_TAB + "'!A1", valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS', requestBody: { values: add } });
  log('Order Releases: scanned fulfillment ids ' + from + '–' + to + ', ' + add.length + ' newly released order(s) recorded');
  return known;
}

// ── one job ─────────────────────────────────────────────────────────────────
// Est. delivery of an approved VMI reorder: the draft's proposed delivery (last delivery + the
// store's cadence), but never sooner than VMI_LEAD_DAYS out, so fulfillment has time.
function vmiDelivery(proposed) {
  const soonest = addDays(today(), VMI_LEAD_DAYS), d = parseDay(proposed);
  return d && d > soonest ? d : soonest;
}
// An approved VMI reorder: a regular order at standard prices, est. delivery from vmiDelivery().
async function runVmiJob(c, sheets, job, opts) {
  const label = 'VMI reorder for ' + job.store + ' (' + job.license + ')';
  if (!job.lines.length) throw new Error('no line has a quantity above 0');
  const acct = await c.findAccount(job.license);
  if (opts.dryRun) { log('DRY RUN ' + label + ': account found, would add ' + job.lines.map(l => l.qty + ' × ' + l.product).join(', ')); return; }
  log(label + ': building cart with ' + job.lines.length + ' lines');
  await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Submitting' });
  let cartId = '';
  try {
    cartId = await c.newCart(acct);
    for (const l of job.lines) await c.addProduct(l.product, l.qty);
    await c.checkPaidCart(job.lines);
  } catch (e) {
    let note = '';
    if (cartId) note = await c.deleteCart(cartId).then(() => ' · the half-built cart ' + cartId + ' was deleted', () => ' · cart ' + cartId + ' is still open in Cultivera: delete it by hand');
    e.message = String(e.message).split('\n')[0] + note;
    e.beforeSubmit = true;
    throw e;
  }
  let submitted = false;
  const res = await c.submit(job.est, async () => { submitted = true; }, true).catch(e => { e.beforeSubmit = !submitted; e.cartId = cartId; throw e; });
  await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Submitted', [job.idCol]: res.orderNo,
    Notes: stamp() + ' · submitted as approved, est. delivery ' + iso(job.est) + (res.estOk ? '' : ' (CHECK: est. date did not save)') + ' · fid ' + res.fid });
  await appendLog(sheets, [stamp() + ':00', job.store, 'order', 'VMI reorder ' + res.orderNo + ' submitted as approved: ' +
    job.lines.map(l => l.qty + ' × ' + l.product).join(', ') + ' · est. delivery ' + iso(job.est), 'VMI reorders', iso(job.est)]);
  log(label + ': order ' + res.orderNo + ' submitted');
}

async function runJob(c, sheets, job, opts) {
  const what = { order: 'Sample order', trip: 'Trip order', vmi: 'VMI reorder', sublot: 'Sublot for order ' + (job.orderNo || '') };
  const label = what[job.kind] + ' for ' + job.store + ' (' + job.license + ')';
  if (job.kind === 'sublot') {
    if (!job.fid) throw new Error('order ' + job.orderNo + ' has no fulfillment id in Notes: sublot one line by hand');
    if (opts.dryRun) { log('DRY RUN ' + label + ': would sublot one line'); return; }
    const line = await c.sublotOneLine(job.fid);
    await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Submitted', Notes: stamp() + ' · Partially Sublotted (sublotted: ' + line + ') · fid ' + job.fid });
    log(label + ': sublotted ' + line);
    return;
  }
  if (!job.license) throw new Error('No license on file');
  if (job.kind === 'vmi') return runVmiJob(c, sheets, job, opts);
  if (job.kind === 'order') {   // never trust a queued row blindly: the trigger order must be released 20+ days ago
    const n = parseInt(String(job.trigger || '').replace(/\D/g, ''), 10);
    const rel = opts.releases && parseDay(opts.releases[n]);
    if (!rel) throw new Error('trigger order ' + job.trigger + ' has no release date on "' + RELEASES_TAB + '" yet, not submitted');
    const age = Math.round((today() - rel) / 86400000);
    if (age < AFTER_RELEASE_DAYS) throw new Error('trigger order ' + job.trigger + ' was released ' + iso(rel) + ', only ' + age + ' days ago, not submitted');
  }
  let est = job.est;
  if (!est || est < addDays(today(), job.kind === 'trip' ? 0 : MIN_LEAD_DAYS)) {
    if (job.kind === 'trip') throw new Error('stop date ' + (est ? iso(est) : '(none)') + ' has passed');
    est = addDays(today(), LEAD_DAYS);   // queued date already gone by
  }
  const acct = await c.findAccount(job.license);
  if (opts.dryRun) { log('DRY RUN ' + label + ': account found (client ' + acct.clientId + '), would add ' + job.products.join(', ')); return; }
  log(label + ': building cart with ' + job.products.length + ' lines');
  await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Submitting' });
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
  if (opts.cartOnly) {
    await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Cart drafted', [job.idCol]: cartId,
      Notes: stamp() + ' · trade-sample cart ready for ' + iso(est) + ': review and submit it in Cultivera' });
    log(label + ': cart ' + cartId + ' drafted');
    return;
  }
  let submitted = false;
  const res = await c.submit(est, async () => { submitted = true; }).catch(e => { e.beforeSubmit = !submitted; e.cartId = cartId; throw e; });
  const by = job.kind === 'trip' ? 'Josh · Ford Edge' : (job.transporter || '');
  const base = stamp() + ' · submitted, est. delivery ' + iso(est) + (res.estOk ? '' : ' (CHECK: est. date did not save)') + (by ? ' · ' + by : '');
  await setCells(sheets, job.tab, job.rows, { [job.statusCol]: SUBLOT_PENDING, [job.idCol]: res.orderNo, Notes: base + ' · fid ' + res.fid });
  if (job.kind === 'order') {
    await appendLog(sheets, [stamp() + ':00', job.store, 'sample',
      'Trade sample order ' + res.orderNo + ' submitted: ' + job.products.join(', ') + ' · est. delivery ' + iso(est) +
      (by ? ' · ' + by : '') + ' · 20 days after ' + job.trigger, 'Sample submitter', iso(est)]);
  }
  log(label + ': order ' + res.orderNo + ' submitted, est ' + iso(est) + (res.estOk ? '' : ' (est date did not save)'));
  try {
    const line = await c.sublotOneLine(res.fid);
    await setCells(sheets, job.tab, job.rows, { [job.statusCol]: 'Submitted', Notes: base + ' · Partially Sublotted (sublotted: ' + line + ') · fid ' + res.fid });
    log(label + ': sublotted ' + line);
  } catch (e) {
    await setCells(sheets, job.tab, job.rows, { Notes: base + ' · sublot not done yet (' + String(e.message).split('\n')[0] + '), retrying next run · fid ' + res.fid });
    log(label + ': sublot step failed, will retry: ' + String(e.message).split('\n')[0]);
  }
}

// ── main ────────────────────────────────────────────────────────────────────
async function run(opts) {
  opts = Object.assign({ base: 'https://wa.cultiverapro.com', headless: process.env.HEADLESS !== 'false' }, opts || {});
  const sheets = opts.sheets || await googleSheets();
  const { jobs, stale } = await buildQueue(sheets);
  for (const s of (opts.dryRun ? [] : stale)) {
    await setCells(sheets, s.tab, [s.row], { [s.statusCol]: 'Check Cultivera', Notes: stamp() + ' · the job stopped mid-way last run: look in Cultivera before setting this back' });
  }
  log(jobs.length + ' job(s) queued' + (jobs.length > MAX_JOBS ? ', doing the first ' + MAX_JOBS : '') + (opts.dryRun ? ' (dry run)' : ''));

  const { chromium } = opts.playwright || require('playwright');
  const browser = await chromium.launch({ headless: opts.headless });
  // A desktop-size window: Cultivera lays some pages out differently in small windows.
  const page = await (await browser.newContext({ viewport: { width: 1600, height: 1000 } })).newPage();
  const c = new Cultivera(page, opts.base);
  let done = 0, failed = 0;
  try {
    await c.login();
    try { opts.releases = await refreshReleases(c, sheets); }
    catch (e) { log('Order Releases refresh failed: ' + String(e.message).split('\n')[0]); opts.releases = null; }
    if (!opts.releases) {   // without release dates no 20-day order may go out; trip orders still can
      jobs.forEach(j => { if (j.kind === 'order') j.blocked = true; });
    }
    for (const job of jobs.slice(0, MAX_JOBS)) {
      if (job.blocked) { log('Skipped ' + job.store + ': no release dates this run'); continue; }
      try { await runJob(c, sheets, job, opts); done++; }
      catch (e) {
        failed++;
        e.message = String(e.message).split('\n')[0];   // Playwright appends a long call log
        log('ERROR ' + job.kind + ' ' + job.store + ' (' + job.license + '): ' + e.message);
        const shot = path.join(__dirname, 'logs', 'sample-error-' + Date.now() + '.png');
        try { fs.mkdirSync(path.dirname(shot), { recursive: true }); await page.screenshot({ path: shot, fullPage: true }); } catch (x) {}
        if (job.kind === 'sublot') {   // the order exists: keep retrying the sublot, just record why
          await setCells(sheets, job.tab, job.rows, { Notes: stamp() + ' · sublot not done yet (' + e.message + '), retrying next run · fid ' + job.fid }).catch(() => {});
          continue;
        }
        const status = e.beforeSubmit === false ? 'Check Cultivera' : 'Error';
        await setCells(sheets, job.tab, job.rows, { [job.statusCol]: status,
          Notes: stamp() + ' · ' + e.message + (e.beforeSubmit === false ? ' · the submit was clicked: look in Cultivera before setting this back' : ' · set back to "' + (job.kind === 'vmi' ? 'Approve' : 'To submit') + '" to retry') }).catch(() => {});
      }
    }
  } finally { await browser.close(); }
  log('Done: ' + done + (opts.dryRun ? ' checked' : ' built') + ', ' + failed + ' failed.');
  return { done, failed };
}

module.exports = { run, buildQueue, Cultivera, colLetter, cultiveraDate, refreshReleases };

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
