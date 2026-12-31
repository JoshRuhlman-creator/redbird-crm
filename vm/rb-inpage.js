// In-page driver for Cultivera /sales (paste into the console). Mirrors vm/sample-submitter.js.
(function () {
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const $$ = s => [...document.querySelectorAll(s)];
  const waitFor = async (fn, ms = 20000, step = 300) => { const t = Date.now(); while (Date.now() - t < ms) { const v = fn(); if (v) return v; await sleep(step); } return null; };
  const ng = el => window.angular.element(el);
  const vis = el => el && el.offsetParent !== null;
  const setModel = (el, v) => { const c = ng(el).controller('ngModel'); ng(el).scope().$apply(() => { c.$setViewValue(v); c.$render(); }); };
  const R = window.__rb = {};

  R.account = async lic => {
    location.hash = '#/accounts';
    const inp = await waitFor(() => document.querySelector('input[ng-model="vm.clientCriteria.SearchKey"]'));
    if (!inp) throw new Error('accounts page did not load');
    const sw = document.querySelector('#myonoffswitch');
    if (sw && sw.checked) { document.querySelector('label[for="myonoffswitch"]').click(); await sleep(1500); }
    const sc = ng(inp).scope();
    sc.$apply(() => { sc.vm.clientCriteria.SearchKey = String(lic); sc.vm.search(); });
    const rows = await waitFor(() => { const r = $$('tr').filter(tr => tr.querySelector('a[href*="client-cart/"]') && new RegExp('\\b' + lic + '\\b').test(tr.innerText)); return r.length ? r : null; }, 20000);
    if (!rows) throw new Error('license ' + lic + ' not found');
    if (rows.length > 1) throw new Error(rows.length + ' accounts match ' + lic);
    return rows[0].querySelector('a[href*="client-cart/"]').getAttribute('href');
  };

  R.newCart = async href => {
    location.hash = href.replace(/^.*?#/, '#');
    await sleep(1500);
    const got = await waitFor(() => { const st = $$('button').find(b => /Start new Cart/i.test(b.innerText) && vis(b)); if (st) return st; const ad = document.querySelector('button[ng-click="vm.addProductFromInventory()"]'); return vis(ad) ? ad : null; }, 20000);
    if (!got || !/Start new Cart/i.test(got.innerText)) throw new Error('store already has an open cart');
    got.click();
    const add = await waitFor(() => { const b = document.querySelector('button[ng-click="vm.addProductFromInventory()"]'); return vis(b) && b; });
    add.click();
    await waitFor(() => /new-order\?cartId=\d+/.test(location.hash));
    const cartId = (location.hash.match(/cartId=(\d+)/) || [])[1];
    await waitFor(() => document.querySelector('input[ng-model="vm.searchText"]'));
    await sleep(1000);
    return cartId;
  };

  const names = () => $$('.no-product-name').map(e => e.innerText.split('\n')[0].trim());
  R.add = async product => {
    const strain = product.split(' - ').pop().trim();
    const s = document.querySelector('input[ng-model="vm.searchText"]');
    const sc = ng(s).scope();
    sc.$apply(() => { sc.vm.searchText = strain; sc.vm.search(); });
    await waitFor(() => { const n = names(); return n.length && n.every(t => t.toLowerCase().includes(strain.toLowerCase())); }, 15000);
    await sleep(1000);
    let i = -1;
    for (let t = 0; t < 5 && i < 0; t++) { i = names().indexOf(product); if (i < 0) await sleep(1500); }
    if (i < 0) throw new Error('not listed: ' + product + ' (saw ' + names().join(' / ') + ')');
    if (/In cart/i.test($$('.no-product-row')[i].innerText)) return 'already';
    for (let a = 0; a < 2; a++) {
      const row = $$('.no-product-row')[names().indexOf(product)];
      const q = row.querySelector('input.no-qty-input');
      if (ng(q).controller('ngModel')) setModel(q, '1'); else { q.value = '1'; q.dispatchEvent(new Event('input', { bubbles: true })); }
      row.querySelector('button.no-add-btn').click();
      // A slow refresh once led to a second click and a duplicate line: wait long before any retry.
      const ok = await waitFor(() => { const r = $$('.no-product-row')[names().indexOf(product)]; return r && /In cart/i.test(r.innerText); }, 15000);
      if (ok) return true;
    }
    throw new Error('could not add ' + product);
  };

  R.mark = async products => {
    const fv = $$('button.cvs-opt').find(b => /Full view/i.test(b.innerText));
    fv.click();
    await waitFor(() => /#\/cart\/\d+/.test(location.hash));
    const ok = await waitFor(() => $$('input[ng-model="i.selected"]').length >= products.length, 20000);
    if (!ok) throw new Error('full view shows ' + $$('input[ng-model="i.selected"]').length + ' lines');
    await sleep(800);
    $$('input[ng-model="i.selected"]').forEach(b => { if (!b.checked) { const l = b.closest('div.checkbox-nice') && b.closest('div.checkbox-nice').querySelector('label'); (l || b).click(); } });
    await sleep(500);
    if ($$('input[ng-model="i.selected"]').some(b => !b.checked)) throw new Error('could not tick all lines');
    document.querySelector('button[ng-click="vm.markSamples(1)"]').click();
    const c = await waitFor(() => document.querySelector('.sweet-alert.visible button.confirm'), 10000);
    c.click();
    await sleep(2500);
    const texts = $$('tr').filter(tr => tr.querySelector('input[ng-model="i.selected"]')).map(tr => tr.textContent.replace(/\s+/g, ' '));
    const bad = [];
    if (texts.length !== products.length) bad.push(texts.length + ' lines');
    products.forEach(p => { const t = texts.find(x => x.includes(p)); if (!t) bad.push('missing ' + p); else if (!/Trade Sample/i.test(t)) bad.push(p + ' not sample'); });
    if (bad.length) throw new Error('cart check: ' + bad.join('; '));
    return true;
  };

  const setDate = async (sel, d, saveSel) => {
    const inp = await waitFor(() => document.querySelector(sel), 15000);
    const w = window.jQuery(inp).data('kendoDateTimePicker') || window.jQuery(inp).data('kendoDatePicker');
    w.value(d); w.trigger('change');
    await sleep(700);
    const save = document.querySelector(saveSel) || $$('button').find(b => /Save date/i.test(b.innerText));
    if (save && !save.disabled) { save.click(); await sleep(2000); }
    const v = inp.value.match(/(\d+)\/(\d+)\/(\d+)/);
    return !!v && +v[1] === d.getMonth() + 1 && +v[2] === d.getDate() && +v[3] === d.getFullYear();
  };

  R.submit = async est => {
    document.querySelector('button[ng-click="vm.reviewOrder()"]').click();
    await waitFor(() => /review-order\/\d+/.test(location.hash));
    await waitFor(() => document.querySelector('input[k-ng-model="vm.cart.EstimatedDeliveryDate"]'), 15000);
    for (let k = 0; k < 40 && !/Grand Total\s*\$\s*[\d,]+\.\d\d/i.test(document.body.innerText); k++) await sleep(300);
    await sleep(1000);
    const dOk = await setDate('input[k-ng-model="vm.cart.EstimatedDeliveryDate"]', est, 'button.ro-save-date');
    const body = document.body.innerText.replace(/\s+/g, ' ');
    const m = body.match(/Grand Total \$ ?([\d,]+\.\d\d)/i);
    if (!m || parseFloat(m[1].replace(/,/g, '')) !== 0) throw new Error('grand total not $0 (' + (m && m[1]) + ')');
    document.querySelector('button[ng-click="vm.submitOrder()"]').click();
    const c = await waitFor(() => document.querySelector('.sweet-alert.visible button.confirm'), 4000);
    if (c) c.click();
    const ok = await waitFor(() => /#\/order\/\d+\/\d+/.test(location.hash), 45000);
    if (!ok) throw new Error('no order page after submit');
    const mm = location.hash.match(/#\/order\/(\d+)\/(\d+)/);
    await sleep(2500);
    let estOk = false;
    try { const i = await waitFor(() => document.querySelector('input[k-ng-model="vm.order.EstimateDeliveryDate"]'), 15000); const v = i.value.match(/(\d+)\/(\d+)\/(\d+)/); estOk = !!v && +v[1] === est.getMonth() + 1 && +v[2] === est.getDate(); if (!estOk) estOk = await setDate('input[k-ng-model="vm.order.EstimateDeliveryDate"]', est, 'button.save-date-btn'); } catch (e) {}
    return { fid: mm[1], orderNo: mm[2], reviewDate: dOk, estOk };
  };

  R.note = async text => {
    const ta = await waitFor(() => document.querySelector('textarea[ng-model="vm.newNote"]'), 10000);
    if (!ta) return false;
    if (document.body.innerText.includes(text.slice(0, 40))) return 'exists';
    setModel(ta, text);
    document.querySelector('button[ng-click="vm.addNote()"]').click();
    return !!(await waitFor(() => document.body.innerText.includes(text.slice(0, 40)), 8000));
  };

  R.one = async (lic, products, est, note) => {
    const log = [];
    try {
      const href = await R.account(lic); log.push('acct');
      const cart = await R.newCart(href); log.push('cart ' + cart);
      for (const p of products) { await R.add(p); }
      log.push('added');
      await R.mark(products); log.push('marked');
      const r = await R.submit(est); log.push('submitted');
      r.note = await R.note(note).catch(e => 'note err ' + e.message);
      r.cart = cart;
      return Object.assign({ ok: true, lic }, r);
    } catch (e) { return { ok: false, lic, err: e.message, at: log.join('>'), hash: location.hash }; }
  };
  return 'loaded';
})();
