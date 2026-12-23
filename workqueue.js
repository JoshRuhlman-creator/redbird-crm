// ═══════════════════════════════════════════════════════════════════════
// WORK QUEUE — accounts that need a call, samples, a store visit or
// account maintenance, grouped by routing area.
//
// Rules (set by Josh, Dec 2026):
//   Active customer  = a paid (non-sample) order in the last 12 months
//   Store visit      = every active store, every 90 days, until the 2027 plan
//                      starts (Regions.PLAN.start, Jan 4 2027). From then on, by
//                      tier: A monthly, B every 90 days, C twice a year; lapsed
//                      customers (last paid order 12–24 months ago) twice a year
//   Touches (2027)   = a Call item when a store hasn't heard from us in its
//                      tier's window: A every 14 days, B/C/lapsed every 30
//   Route (2027)     = 4-week rotation (Tacoma, Seattle, Southwest, North) +
//                      Thursday East/Central day; the queue opens on this week's
//   Samples          = store isn't buying a product CATEGORY we're currently
//                      selling (Flower, Micro Buds, Prerolls, Infused Prerolls,
//                      Vapes, Concentrates), and hasn't been sampled on it recently
//   Maintenance      = twice a year (every 182 days): confirm store roles
//                      and the store's sample protocol
//   Call             = reorder overdue, lapsed 60+ days, sales down 30%+,
//                      or a sample sent 14+ days ago with no order since
//   Bad email        = an email to a contact at the store bounced. Shows for any
//                      store (active or not) until that address is changed or
//                      removed on the contact, or someone marks it fixed.
//   Everyone (fulfillment + outside sales) works one shared queue.
//
// Data, all read-only except the log write:
//   OPPS_DATA / ACCOUNT_DATA  — built by sheets-loader.js (OrdersLog + SF history)
//   Activity_Log tab          — last visit / maintenance / call / sample per store
//   regions.js                — region, tier and route for every store (shared
//                               with every other tab of the CRM)
// Checking an item off writes a visit / sample / maintenance / call entry to
// Activity_Log (same Apps Script "log" action the account page uses), which
// restarts that store's clock. No list to maintain by hand.
// ═══════════════════════════════════════════════════════════════════════
(function () {
  'use strict';

  var CFG = {
    activeDays: 365,
    visitEveryDays: 90,
    maintEveryDays: 182,
    lapsedDays: 60,
    reorderFactor: 1.5,       // overdue when days since last order > 1.5× usual gap
    reorderMinOrders: 3,      // need this many orders in 12 months to know a usual gap
    downPct: 0.30,            // last 90 days vs same 90 days a year earlier
    downMinPrior: 1000,       // ignore "down" when last year's 90 days were under $1,000
    sampleFollowDays: 14,     // call this long after a sample goes out…
    sampleFollowWindow: 60,   // …until the sample is this old
    callQuietDays: 14,        // a logged call clears the Call item for this long
    emailNoReplyDays: 2,      // an email logged as the call, with no reply or order this many days later, flags a follow-up call
    notCarriedDays: 120,      // "not buying" = no paid order of the product in this window
    sampleCooldownDays: 60,   // don't re-suggest a product sampled in this window
    sampleLogCooldownDays: 30,// a logged sample drop clears the Samples item for this long
    sellingWindowDays: 90,    // a product counts as "currently selling"…
    sellingMinStores: 5,      // …if this many stores bought it in the window
    cacheMinutes: 5
  };

  // Regions and the 2027 plan live in regions.js so every tab uses the same names.
  var R = window.Regions;
  var REGIONS = R.LIST, COUNTY_REGION = R.COUNTY_REGION, UNASSIGNED = R.UNASSIGNED;
  // Activity-log types that count as contact with the store (orders, order
  // edits and task bookkeeping don't).
  // Mass sends (Campaigns tab, Share Inventory blasts) aren't one-on-one contact.
  // Exception: a campaign sent as a plain personal email (the meeting-request emails,
  // for example) does count. New sends are logged as "Campaign email sent (personal)";
  // older ones are recognised by subject from the Email Drafts tab (Style = plain).
  var MASS_SEND = /^\s*(campaign email sent|\[share inventory\]|sent inventory email)/i;
  var PERSONAL_SEND = /^\s*campaign email sent \(personal\)/i;
  function isMassSend(notes) {
    var n = String(notes || '');
    if (!MASS_SEND.test(n)) return false;
    if (PERSONAL_SEND.test(n)) return false;
    var m = n.match(/Subject:\s*([\s\S]+)$/);
    return !(m && st.plainSubjects[m[1].replace(/\s+/g, ' ').trim().toLowerCase()]);
  }
  var CONTACT_TYPES = { call: 'Call', email: 'Email', visit: 'Visit', meeting: 'Meeting', sample: 'Samples', maintenance: 'Maintenance' };

  var KINDS = [
    { id: 'bounce',      label: 'Bad email',   logType: 'bounce-fixed' },
    { id: 'call',        label: 'Call',        logType: 'call' },
    { id: 'visit',       label: 'Store visit', logType: 'visit' },
    { id: 'sample',      label: 'Samples',     logType: 'sample' },
    { id: 'maintenance', label: 'Maintenance', logType: 'maintenance' }
  ];

  // UI state
  var ui = { kind: 'all', region: null, tier: 'all', q: '', open: {} }; // region null = pick default on first draw
  // Loaded state
  var st = { log: null, logAt: 0, logLoading: false, logError: '', localLog: [], plainSubjects: {} };

  // ── helpers ──────────────────────────────────────────────────────────
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function jsq(s) { return String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); }
  function dayMs() { return 86400000; }
  function todayMid() { var d = new Date(); d.setHours(0, 0, 0, 0); return d; }
  function parseD(s) {
    if (!s) return null;
    if (s instanceof Date) return isNaN(s) ? null : s;
    var str = String(s).trim();
    var m = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    var d = new Date(str);
    return isNaN(d) ? null : d;
  }
  function daysSince(d) { return d ? Math.floor((todayMid() - d) / dayMs()) : null; }
  function money(v) {
    if (v == null || isNaN(v)) return '—';
    var a = Math.abs(v);
    if (a >= 1e6) return '$' + (v / 1e6).toFixed(2) + 'M';
    if (a >= 1e4) return '$' + Math.round(v / 1e3) + 'K';
    if (a >= 1e3) return '$' + (v / 1e3).toFixed(1) + 'K';
    return '$' + Math.round(v);
  }
  function fmtDate(d) { return d ? d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' }) : ''; }
  var FULFILLED = R.FULFILLED;

  // Sample categories. A store "carries" a category if it bought ANY size or
  // format in it (3.5g, 7g or 28g all count as Flower). Read from the product
  // NAME, not the product-line field. Same six families the CRM uses elsewhere.
  function productCat(name) {
    var q = String(name || '').toLowerCase().trim();
    if (!q || /^i-502/.test(q) || /bulk|28pk|shake/.test(q)) return null;
    if (/disposable|cart/.test(q)) return 'Vapes';
    if (/donut|infused/.test(q)) return 'Infused Prerolls';
    if (/rosin|ice water hash|\bhash\b|concentrate|extract/.test(q)) return 'Concentrates';
    if (/preroll|pre-roll|joint/.test(q)) return 'Prerolls';
    if (/micro bud/.test(q)) return 'Micro Buds';
    if (/flower/.test(q)) return 'Flower';
    return null;
  }

  // Bounces are Activity_Log rows of type "bounce" whose notes read
  // "Email bounced: someone@store.com — reason …". "bounce-fixed" rows clear them.
  function bounceAddrs(notes) {
    return (String(notes || '').toLowerCase().match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/g) || []);
  }
  (function addStyle() {
    if (document.getElementById('wqBounceStyle')) return;
    var s = document.createElement('style'); s.id = 'wqBounceStyle';
    s.textContent = '.wq-bounce .wq-tag{background:var(--amber-bg);color:var(--amber);border:1px solid var(--amber-border);}';
    (document.head || document.documentElement).appendChild(s);
  })();

  // ── loading ──────────────────────────────────────────────────────────
  function loadLog(force) {
    if (st.logLoading) return;
    if (!force && st.log && (Date.now() - st.logAt) < CFG.cacheMinutes * 60000) return;
    if (typeof fetchTab !== 'function') { st.logError = 'Sheet loader not available'; return; }
    st.logLoading = true; st.logError = '';
    var pLog = fetchTab('Activity_Log').then(function (rows) {
      st.log = rows.map(function (r) {
        return {
          account: String(r['Account'] || '').trim(),
          type: String(r['Type'] || '').trim().toLowerCase(),
          notes: r['Notes'] || '',
          user: r['User'] || '',
          d: parseD(r['Timestamp']) || parseD(r['Date'])
        };
      }).filter(function (e) { return e.account && e.d; });
      st.logAt = Date.now();
    }).catch(function (e) { st.logError = 'Could not load the activity log (' + e.message + ')'; st.log = st.log || []; });
    var pPlain = fetchTab('Email Drafts').then(function (rows) {
      var map = {};
      rows.forEach(function (r) {
        var subj = String(r['Subject'] || '').replace(/\s+/g, ' ').trim().toLowerCase();
        if (subj && String(r['Style'] || '').trim().toLowerCase() === 'plain' && String(r['Status'] || '').trim().toLowerCase() === 'sent') map[subj] = true;
      });
      st.plainSubjects = map;
    }).catch(function () { /* tab is optional */ });
    // Trip planner output (apps-script/TripPlanner.gs writes this tab every hour)
    var pTrips = fetchTab('Trip Plan').then(function (rows) { st.trips = rows; }).catch(function () { st.trips = []; });
    // Store size (average monthly retail sales) for the Missing contact list.
    var pSales = fetchTab('RetailerSales').then(function (rows) {
      var m = {};
      rows.forEach(function (r) {
        var v = parseFloat(String(r['AvgMonthly 2026'] || '').replace(/[$,]/g, '')) || parseFloat(String(r['AvgMonthly 2025'] || '').replace(/[$,]/g, '')) || 0;
        var lic = String(r['License'] || '').trim(); if (lic) m[lic] = Math.max(m[lic] || 0, v);
      });
      st.sales = m;
    }).catch(function () { st.sales = {}; });
    R.load(); R.onReady(render);
    Promise.all([pLog, pPlain, pTrips, pSales]).then(function () { st.logLoading = false; render(); });
  }

  // ── build the queue ──────────────────────────────────────────────────
  function build() {
    var A = window.ACCOUNT_DATA || {}, O = window.OPPS_DATA || [];
    var now = todayMid(), t0 = now.getTime();
    var cut = function (days) { return new Date(t0 - days * dayMs()); };
    var c365 = cut(CFG.activeDays), c90 = cut(90);
    var cPrior90a = cut(365 + 90), cPrior90b = cut(365);

    // Per-account order facts
    var facts = {};
    function F(name) {
      return facts[name] || (facts[name] = { paidDates: [], rev12: 0, rev90: 0, revPrior90: 0, catLast: {}, samples: [], lastPlaced: null });
    }
    var sellingStores = {}; // cat -> {acct:true}
    O.forEach(function (o) {
      var name = o.a; if (!name || !A[name]) return;
      // Orders are dated by expected delivery date (same as the account page),
      // falling back to transfer/close date, then submitted date.
      var d = parseD(o.dd || o.d || o.sd); if (!d) return;
      var f = F(name);
      var fulfilled = FULFILLED.test(o.s || '');
      (o.lineItems || []).forEach(function (li) {
        var cat = productCat(li.product);
        if (li.sample) {
          if (cat) f.samples.push({ cat: cat, d: d });
          return;
        }
        if (!(li.amount > 0) || !fulfilled) return;
        if (cat) {
          if (!f.catLast[cat] || d > f.catLast[cat]) f.catLast[cat] = d;
          if (d >= cut(CFG.sellingWindowDays)) (sellingStores[cat] = sellingStores[cat] || {})[name] = true;
        }
      });
      // When the order was placed (submitted date), for "has the store ordered since we emailed?".
      // Any live order counts, delivered or not.
      if (!o.isSample && o.r > 0 && !/cancel|lost|void/i.test(o.s || '')) {
        var placed = parseD(o.sd || o.d || o.dd);
        if (placed && (!f.lastPlaced || placed > f.lastPlaced)) f.lastPlaced = placed;
      }
      if (o.isSample || !fulfilled || !(o.r > 0)) return;
      f.paidDates.push(d);
      if (d >= c365) f.rev12 += o.r;
      if (d >= c90) f.rev90 += o.r;
      if (d >= cPrior90a && d < cPrior90b) f.revPrior90 += o.r;
    });
    var selling = Object.keys(sellingStores).filter(function (c) {
      return Object.keys(sellingStores[c]).length >= CFG.sellingMinStores;
    });

    // Last logged activity per account + type
    var lastContact = {}; // most recent touch of any kind (call, email, visit, …)
    var lastLog = {};
    var lastReply = {};   // most recent email received from the store (inbox logger)
    var bounces = {};     // account (lowercase) -> { name, addrs: { email: { b: bounce entry, f: fixed entry } } }
    (st.log || []).concat(st.localLog).forEach(function (e) {
      if (e.type === 'bounce' || e.type === 'bounce-fixed') {
        var ba = bounces[String(e.account).toLowerCase()] || (bounces[String(e.account).toLowerCase()] = { name: e.account, addrs: {} });
        // A bounce row names one address (the first in its notes); a fixed row can name several.
        var list = bounceAddrs(e.notes); if (e.type === 'bounce') list = list.slice(0, 1);
        list.forEach(function (addr) {
          var rec = ba.addrs[addr] || (ba.addrs[addr] = { b: null, f: null });
          var slot = e.type === 'bounce' ? 'b' : 'f';
          if (!rec[slot] || e.d > rec[slot].d) rec[slot] = e;
        });
        return;
      }
      // Store names compared without case: entries can come from the account page,
      // the queue, or the inbox logger, which may spell capitals differently.
      var acct = String(e.account).toLowerCase();
      var k = acct + '|' + e.type;
      if (!lastLog[k] || e.d > lastLog[k].d) lastLog[k] = e;
      if (e.type === 'email' && /^email received from/i.test(e.notes || '') && (!lastReply[acct] || e.d > lastReply[acct].d)) lastReply[acct] = e;
      if (CONTACT_TYPES[e.type] && !isMassSend(e.notes) && (!lastContact[acct] || e.d > lastContact[acct].d)) lastContact[acct] = e;
    });
    function lastOf(name, type) { return lastLog[String(name).toLowerCase() + '|' + type] || null; }
    // Open bounces for a store: bounced, not marked fixed since, and the address is
    // still on one of the store's contacts (unknown while contacts are loading = still shown).
    function bounceItem(name) {
      var ba = bounces[String(name).toLowerCase()]; if (!ba) return null;
      var cs = contactsFor(name), onFile = null;
      if (cs !== null) { onFile = {}; cs.forEach(function (c) { bounceAddrs(c.email).forEach(function (a) { onFile[a] = true; }); }); }
      var open = [], reasons = [];
      Object.keys(ba.addrs).sort().forEach(function (addr) {
        var rec = ba.addrs[addr];
        if (!rec.b) return;
        if (rec.f && rec.f.d >= rec.b.d) return;
        if (onFile && !onFile[addr]) return;
        open.push(addr);
        var why = String(rec.b.notes || '').replace(/^\s*email bounced:\s*/i, '').replace(/\s+/g, ' ').trim();
        reasons.push(why + ' (' + fmtDate(rec.b.d) + ')');
      });
      return open.length ? { kind: 'bounce', reasons: reasons, addrs: open, overdue: 9999 } : null;
    }

    var rows = [], queued = {};
    Object.keys(facts).forEach(function (name) {
      var f = facts[name], a = A[name];
      if (!f.paidDates.length) return;
      f.paidDates.sort(function (x, y) { return x - y; });
      var last = f.paidDates[f.paidDates.length - 1];
      // From the 2027 plan start, lapsed customers (last paid order 12–24 months
      // ago) come back on the list as prospects to win back.
      var live = R.planLive(now), lapsedCust = false;
      if (last < c365) { if (!live || last < cut(730)) return; lapsedCust = true; }
      var tier = lapsedCust ? 'Lapsed' : R.tierOf(name).tier;
      var rule = live ? R.tierRule(tier) : null;
      var tierName = tier === 'Lapsed' ? 'Lapsed customer' : 'Tier ' + tier;
      // An invoiced order can still be on its way (delivery date ahead of today).
      var nextDelivery = last > now ? last : null;
      var delivered = f.paidDates.filter(function (d) { return d <= now; });
      var lastDelivered = delivered.length ? delivered[delivered.length - 1] : null;
      var dsl = Math.max(0, daysSince(last));
      var items = [];

      // CALL
      var reasons = [];
      if (!lapsedCust) {
      var recent = f.paidDates.filter(function (d) { return d >= c365; });
      var uniq = []; recent.forEach(function (d) { if (!uniq.length || d - uniq[uniq.length - 1] >= dayMs()) uniq.push(d); });
      if (uniq.length >= CFG.reorderMinOrders) {
        var gaps = []; for (var i = 1; i < uniq.length; i++) gaps.push((uniq[i] - uniq[i - 1]) / dayMs());
        gaps.sort(function (x, y) { return x - y; });
        var med = gaps[Math.floor(gaps.length / 2)];
        if (med > 0 && dsl > CFG.reorderFactor * med && dsl < CFG.lapsedDays) {
          reasons.push('Reorder overdue: ' + dsl + 'd since last order (usually every ' + Math.round(med) + 'd)');
        }
      }
      if (dsl >= CFG.lapsedDays) reasons.push('Lapsed: no order in ' + dsl + 'd');
      if (f.rev90 > 0 && f.revPrior90 >= CFG.downMinPrior && f.rev90 <= f.revPrior90 * (1 - CFG.downPct)) { // no orders at all = Lapsed, not "down"
        reasons.push('Sales down ' + Math.round((1 - f.rev90 / f.revPrior90) * 100) + '%: ' + money(f.rev90) + ' last 90d vs ' + money(f.revPrior90) + ' a year ago');
      }
      var followCats = {};
      f.samples.forEach(function (s) {
        var age = daysSince(s.d);
        if (age >= CFG.sampleFollowDays && age <= CFG.sampleFollowWindow && !(f.catLast[s.cat] && f.catLast[s.cat] > s.d)) {
          followCats[s.cat] = followCats[s.cat] && followCats[s.cat] > s.d ? followCats[s.cat] : s.d;
        }
      });
      Object.keys(followCats).forEach(function (c) { reasons.push('Sample follow-up: ' + c + ' sampled ' + fmtDate(followCats[c]) + ', no order since'); });
      }
      // 2027 plan: every store hears from us within its tier's window.
      if (rule) {
        var lc = lastContact[name.toLowerCase()], lcAge = lc ? daysSince(lc.d) : null;
        if (lcAge == null || lcAge >= rule.touchDays) {
          reasons.push('Touch due (' + tierName + ': ' + rule.touchText + '): ' + (lc ? 'last contact ' + lcAge + 'd ago' : 'no contact logged'));
        }
      }
      var lastCall = lastOf(name, 'call');
      // Follow-up on an email that was logged as the call: no reply and no order since.
      // Clears when they reply, order, or a real call is logged (that becomes the last call).
      var noReply = false;
      if (lastCall && /email instead of (a )?call/i.test(lastCall.notes || '')) {
        var sent = lastCall.d, sentDay = new Date(sent.getFullYear(), sent.getMonth(), sent.getDate());
        var reply = lastReply[name.toLowerCase()];
        if (daysSince(sentDay) >= CFG.emailNoReplyDays && !(reply && reply.d > sent) && !(f.lastPlaced && f.lastPlaced >= sentDay)) {
          var subj = (String(lastCall.notes).match(/Subject:\s*(.+)$/) || [])[1];
          reasons.unshift('No reply to ' + fmtDate(sent) + ' email' + (subj ? ' (' + subj.trim() + ')' : '') + ', no order since');
          noReply = true;
        }
      }
      if (reasons.length && (noReply || !(lastCall && daysSince(lastCall.d) < CFG.callQuietDays))) {
        items.push({ kind: 'call', reasons: reasons, overdue: dsl });
      }

      // VISIT
      var lv = lastOf(name, 'visit');
      var vAge = lv ? daysSince(lv.d) : null;
      var visitEvery = rule ? rule.visitDays : CFG.visitEveryDays;
      if (vAge == null || vAge >= visitEvery) {
        items.push({ kind: 'visit', reasons: [(lv ? 'Last visit ' + fmtDate(lv.d) + ' (' + vAge + 'd ago)' : 'No visit logged') + (rule ? ' · ' + tierName + ': ' + rule.visitText : '')], overdue: vAge == null ? 9999 : vAge - visitEvery });
      }

      // SAMPLES (active stores only)
      var ls = lastOf(name, 'sample');
      if (!lapsedCust && !(ls && daysSince(ls.d) < CFG.sampleLogCooldownDays)) {
        var missing = selling.filter(function (c) {
          var bought = f.catLast[c];
          if (bought && daysSince(bought) <= CFG.notCarriedDays) return false;
          var sampled = f.samples.some(function (s) { return s.cat === c && daysSince(s.d) <= CFG.sampleCooldownDays; });
          return !sampled;
        });
        if (missing.length) items.push({ kind: 'sample', reasons: ['Not buying: ' + missing.join(', ')], cats: missing, overdue: missing.length });
      }

      // MAINTENANCE
      var lm = lastOf(name, 'maintenance');
      var mAge = lm ? daysSince(lm.d) : null;
      if (!lapsedCust && (mAge == null || mAge >= CFG.maintEveryDays)) {
        items.push({ kind: 'maintenance', reasons: [lm ? 'Last check ' + fmtDate(lm.d) + ' (' + mAge + 'd ago)' : 'Never done'], overdue: mAge == null ? 9999 : mAge - CFG.maintEveryDays, lastNotes: lm ? lm.notes : '' });
      }

      var bi = bounceItem(name);
      if (bi) items.unshift(bi);
      queued[String(name).toLowerCase()] = true;
      if (!items.length) return;
      rows.push({
        name: name, city: a.city || '', county: a.county || '', license: a.license || '',
        region: R.of(name), tier: tier, lapsed: lapsedCust, onRoute: R.onRoute(name, R.routeFor(now)), onNextRoute: R.onRoute(name, R.nextRoute(now)), rev12: f.rev12, lastOrder: lastDelivered || last, nextDelivery: nextDelivery, daysSinceOrder: dsl, items: items,
        lastContact: lastContact[String(name).toLowerCase()] || null
      });
    });
    // Bad emails at stores that aren't active customers (or have no orders at all).
    var byLower = {}; Object.keys(A).forEach(function (n) { byLower[n.toLowerCase()] = n; });
    Object.keys(bounces).forEach(function (k) {
      if (queued[k]) return;
      var name = byLower[k] || bounces[k].name, a = A[name] || {}, f = facts[name];
      var bi = bounceItem(name); if (!bi) return;
      var paid = f ? f.paidDates.slice().sort(function (x, y) { return x - y; }) : [];
      rows.push({
        name: name, city: a.city || '', county: a.county || '', license: a.license || '',
        region: R.of(name), tier: R.tierOf(name).tier, lapsed: false, onRoute: R.onRoute(name, R.routeFor(now)), onNextRoute: R.onRoute(name, R.nextRoute(now)), rev12: f ? f.rev12 : 0, lastOrder: paid.length ? paid[paid.length - 1] : null, nextDelivery: null,
        daysSinceOrder: null, items: [bi], lastContact: lastContact[k] || null
      });
    });
    return { rows: rows, selling: selling };
  }

  // ── render ───────────────────────────────────────────────────────────
  function render() {
    var root = document.getElementById('workQueueRoot');
    if (!root) return;
    var page = document.getElementById('queuePage');
    if (page && page.style.display === 'none') return; // only draw when visible

    var A = window.ACCOUNT_DATA || {};
    if (!Object.keys(A).length || !(window.OPPS_DATA || []).length) {
      root.innerHTML = '<div class="wq-empty">Loading orders…</div>';
      return;
    }
    if (!st.log) {
      loadLog();
      root.innerHTML = '<div class="wq-empty">Loading the activity log…</div>';
      return;
    }
    loadLog(); // refresh in the background if the cache is stale

    var b = build();
    var rows = b.rows;

    var live = R.planLive(), route = R.routeFor(), next = R.nextRoute();
    if (ui.region === null || (!live && ui.region === 'route') || (!next && ui.region === 'next')) ui.region = live ? 'route' : 'all';
    function inRegion(r) {
      return ui.region === 'all' || (ui.region === 'route' ? r.onRoute : ui.region === 'next' ? r.onNextRoute : r.region === ui.region);
    }
    function inTier(r) { return ui.tier === 'all' || r.tier === ui.tier; }
    function hasKind(r) { return ui.kind === 'all' || r.items.some(function (it) { return it.kind === ui.kind; }); }

    // Counts per kind, region and tier (each ignores its own filter, after search)
    var q = ui.q.toLowerCase();
    var searched = rows.filter(function (r) { return !q || (r.name + ' ' + r.city + ' ' + r.county).toLowerCase().indexOf(q) >= 0 || R.matchQuery(r.name, q); });
    var kindCount = { all: 0 }; KINDS.forEach(function (k) { kindCount[k.id] = 0; });
    var regionCount = { all: 0, route: 0, next: 0 };
    var tierCount = { all: 0 };
    searched.forEach(function (r) {
      if (inRegion(r) && inTier(r)) { kindCount.all++; r.items.forEach(function (it) { kindCount[it.kind]++; }); }
      if (hasKind(r) && inTier(r)) {
        regionCount.all++; regionCount[r.region] = (regionCount[r.region] || 0) + 1;
        if (r.onRoute) regionCount.route++;
        if (r.onNextRoute) regionCount.next++;
      }
      if (hasKind(r) && inRegion(r)) { tierCount.all++; tierCount[r.tier] = (tierCount[r.tier] || 0) + 1; }
    });
    var shown = searched.filter(function (r) { return inRegion(r) && inTier(r) && hasKind(r); });

    var h = '';
    if (st.logError) h += '<div class="wq-warn">' + esc(st.logError) + '. Visits, maintenance and calls may show as due when they aren\'t.</div>';
    h += planBanner(live, route, next);
    h += tripsPanel();
    h += missingPanel();

    // Kind chips
    h += '<div class="wq-bar"><div class="wq-chips">';
    h += chip('kind', 'all', 'All', kindCount.all, ui.kind === 'all');
    KINDS.forEach(function (k) { h += chip('kind', k.id, k.label, kindCount[k.id], ui.kind === k.id); });
    h += '</div>';
    h += '<div class="wq-tools"><input type="text" class="wq-search" placeholder="Search store, city or region…" value="' + esc(ui.q) + '" oninput="WorkQueue.search(this.value)">'
      + '<button class="wq-btn" onclick="WorkQueue.reload()">Refresh</button></div></div>';

    // Region chips
    var regs = REGIONS.concat(regionCount[UNASSIGNED] ? [UNASSIGNED] : []);
    // Route views list the Mon–Wed trip region first, then the Thursday day trip.
    var wk = ui.region === 'route' ? route : ui.region === 'next' ? next : null;
    var groupOrder = wk ? [wk.west].concat(regs.filter(function (g) { return g !== wk.west; })) : regs;
    h += '<div class="wq-chips wq-regions">';
    if (route) h += chip('region', 'route', 'This week: ' + route.name, regionCount.route, ui.region === 'route');
    if (next) h += chip('region', 'next', 'Next week: ' + next.name, regionCount.next, ui.region === 'next');
    h += chip('region', 'all', 'All areas', regionCount.all, ui.region === 'all');
    regs.forEach(function (r) { h += chip('region', r, r, regionCount[r] || 0, ui.region === r); });
    h += '</div>';

    // Tier chips (2027 plan tiers, shown before the plan starts too)
    h += '<div class="wq-chips wq-regions">' + chip('tier', 'all', 'All tiers', tierCount.all, ui.tier === 'all');
    R.PLAN.tiers.forEach(function (t) { h += chip('tier', t.id, 'Tier ' + t.id, tierCount[t.id] || 0, ui.tier === t.id); });
    if (live) h += chip('tier', 'Lapsed', 'Lapsed customers', tierCount.Lapsed || 0, ui.tier === 'Lapsed');
    h += '</div>';

    h += '<div class="wq-sub">' + shown.length + ' stores · active = paid order in the last 12 months · tiers by last-12-month revenue: A $40K+, B $10K–$40K, C under $10K · products currently selling: ' + esc(b.selling.join(', ')) + '</div>';

    if (!shown.length) {
      h += '<div class="wq-empty">Nothing due here.</div>';
      root.innerHTML = h; return;
    }

    // Group by region → city, stores by revenue
    var byRegion = {};
    shown.forEach(function (r) { (byRegion[r.region] = byRegion[r.region] || []).push(r); });
    groupOrder.forEach(function (reg) {
      var list = byRegion[reg]; if (!list) return;
      var rev = list.reduce(function (s, r) { return s + r.rev12; }, 0);
      h += '<div class="wq-region"><div class="wq-region-hdr">' + esc(reg) + '<span>' + list.length + ' stores · ' + money(rev) + ' last 12 mo</span></div>';
      if (reg === UNASSIGNED) h += '<div class="wq-note">These stores have no county on file. Use Edit account to set the county, or pick an area in the "WQ Regions" tab of the CRM Master sheet.</div>';
      var byCity = {};
      list.forEach(function (r) { var c = r.city || '(no city)'; (byCity[c] = byCity[c] || []).push(r); });
      Object.keys(byCity).sort().forEach(function (city) {
        var cl = byCity[city].sort(function (x, y) { return y.rev12 - x.rev12; });
        h += '<div class="wq-city">' + esc(titleCase(city)) + ' <span>' + cl.length + '</span></div>';
        cl.forEach(function (r) { h += storeRow(r); });
      });
      h += '</div>';
    });
    root.innerHTML = h;
  }

  function wkDate(d, plus) { var x = new Date(d.getTime() + (plus || 0) * dayMs()); return x.toLocaleDateString('en-US', { month: 'short', day: 'numeric' }); }
  // ── upcoming trips (trade-sample packs + drop-ins) ──────────────────
  function tripsPanel() {
    var rows = (st.trips || []).filter(function (r) { return r['Trip'] && r['Date'] >= isoDay(todayMid()); });
    if (!rows.length) return '';
    var trips = {}, order = [];
    rows.forEach(function (r) { if (!trips[r['Trip']]) { trips[r['Trip']] = []; order.push(r['Trip']); } trips[r['Trip']].push(r); });
    var h = '<div class="wq-trips"><div class="wq-trips-head">Upcoming trips · trade samples</div>';
    order.forEach(function (id) {
      var tr = trips[id], dep = parseD(tr[0]['Departure']);
      var meetings = tr.filter(function (r) { return r['Type'] === 'Meeting'; });
      var drops = tr.filter(function (r) { return r['Type'] === 'Drop-in'; });
      var yes = drops.filter(function (r) { return r['Status'] === 'Yes' || /^(yes|add)/i.test(r['Override'] || ''); }).length;
      var check = tr.filter(function (r) { return /check|not matched/i.test(r['Status']); }).length;
      var frozen = tr.some(function (r) { return r['Frozen']; });
      var sentOut = drops.some(function (r) { return /^(heads-up sent|yes|no|replied)/i.test(r['Status']); });
      var stage = frozen ? 'Set · pick list sent' : (drops.some(function (r) { return r['Heads-up draft']; }) ? (sentOut ? 'Heads-up sent' : 'Heads-up in your drafts') + ' · samples set ' + fmtDate(addDays(dep, -7))
        : 'Heads-up drafts ' + fmtDate(addDays(dep, -12)) + ' · samples set ' + fmtDate(addDays(dep, -7)));
      var open = ui.open['trip:' + id];
      h += '<div class="wq-trip"><a class="wq-trip-sum" onclick="WorkQueue.toggleTrip(\'' + jsq(id) + '\')">' + (open ? '▾ ' : '▸ ')
        + '<b>' + esc(id) + '</b> · ' + meetings.length + ' meetings · ' + drops.length + ' drop-ins (' + yes + ' yes) · ' + esc(stage)
        + (check ? ' · <span class="wq-trip-warn">' + check + ' to check</span>' : '') + '</a>';
      if (open) {
        h += '<table class="wq-trip-tbl"><tr><th>Day</th><th>Time</th><th>Store</th><th>Type</th><th>Status</th><th>Extra drive</th><th>Notes</th></tr>';
        tr.forEach(function (r) {
          h += '<tr' + (/^(no|dropped)/i.test(r['Status']) || /^(no|skip)/i.test(r['Override'] || '') ? ' class="wq-trip-off"' : '') + '><td>' + esc(fmtDate(parseD(r['Date']))) + '</td><td>' + esc(r['Time']) + '</td>'
            + '<td><a onclick="WorkQueue.openAccount(\'' + jsq(r['Store']) + '\')">' + esc(r['Store']) + '</a>' + (r['License #'] ? ' <span class="wq-faint">' + esc(r['License #']) + '</span>' : '') + '</td>'
            + '<td>' + esc(r['Type']) + '</td><td>' + esc(r['Override'] ? r['Status'] + ' · override: ' + r['Override'] : r['Status']) + '</td>'
            + '<td>' + (r['Extra drive (min)'] !== '' ? esc(r['Extra drive (min)']) + ' min' : '') + '</td><td class="wq-faint">' + esc(r['Notes']) + '</td></tr>';
        });
        h += '</table><div class="wq-faint" style="margin:6px 0 4px">To change a stop, type Yes, No, Skip, Add, or "lic 123456" (to pin a meeting to the right store) in the Override column of the Trip Plan tab on CRM Master. The planner rereads it every hour.</div>';
      }
      h += '</div>';
    });
    return h + '</div>';
  }
  // ── Missing contact: big stores with no working email ─────────────────
  // Trip drop-ins need a yes to the heads-up email, so a big store with no email (or only
  // bounced ones) can never be picked. Stores at MISSING_MIN+ a month in retail sales,
  // biggest first; stores in an area with a trip in the next 3 weeks go to the top.
  var MISSING_MIN = 100000;
  function missingPanel() {
    var A = window.ACCOUNT_DATA || {};
    if (!st.sales || !window._contactsLoaded) return '';
    var bounced = {};
    (st.log || []).forEach(function (e) {
      if (e.type === 'bounce') bounceAddrs(e.notes).slice(0, 1).forEach(function (x) { bounced[x] = true; });
    });
    (st.log || []).forEach(function (e) {
      if (e.type === 'bounce-fixed') bounceAddrs(e.notes).forEach(function (x) { delete bounced[x]; });
    });
    var soon = isoDay(addDays(todayMid(), 21)), tripRegions = {}, tripOf = {};
    (st.trips || []).forEach(function (r) {
      if (r['Date'] && r['Date'] >= isoDay(todayMid()) && r['Date'] <= soon) { var g = R.of(r['Store']); tripRegions[g] = true; tripOf[g] = tripOf[g] || r['Trip']; }
    });
    var list = [];
    Object.keys(A).forEach(function (name) {
      var a = A[name] || {}, lic = String(a.license || '').trim();
      var sales = st.sales[lic] || 0;
      if (sales < MISSING_MIN) return;
      var cs = contactsFor(name) || [];
      var ok = cs.some(function (c) { return bounceAddrs(c.email || '').some(function (x) { return !bounced[x]; }); });
      if (ok) return;
      var g = R.of(name);
      list.push({ name: name, lic: lic, city: a.city || '', region: g, sales: sales, trip: tripRegions[g] ? tripOf[g] : '', bouncedOnly: cs.some(function (c) { return c.email; }) });
    });
    if (!list.length) return '';
    list.sort(function (x, y) { return (y.trip ? 1 : 0) - (x.trip ? 1 : 0) || y.sales - x.sales; });
    var open = ui.open['missing'], soonN = list.filter(function (x) { return x.trip; }).length;
    var h = '<div class="wq-trips"><a class="wq-trip-sum" onclick="WorkQueue.toggleMissing()">' + (open ? '▾ ' : '▸ ')
      + '<b>Missing contact</b> · ' + list.length + ' stores doing ' + money(MISSING_MIN) + '+/mo with no working email'
      + (soonN ? ' · <span class="wq-trip-warn">' + soonN + ' in an area with a trip in the next 3 weeks</span>' : '') + '</a>';
    if (open) {
      h += '<div class="wq-faint" style="margin:4px 0">Trip drop-ins need a yes to the heads-up email, so these stores can\'t be picked until they have one. Biggest first.</div>';
      h += '<table class="wq-trip-tbl"><tr><th>Store</th><th>City</th><th>Area</th><th>Store sales/mo</th><th>Trip</th><th></th></tr>';
      list.forEach(function (x) {
        h += '<tr><td><a onclick="WorkQueue.openAccount(\'' + jsq(x.name) + '\')">' + esc(x.name) + '</a> <span class="wq-faint">' + esc(x.lic) + '</span></td>'
          + '<td>' + esc(titleCase(x.city)) + '</td><td>' + esc(x.region) + '</td><td>' + money(x.sales) + '</td>'
          + '<td>' + (x.trip ? '<span class="wq-trip-warn">' + esc(x.trip) + '</span>' : '') + '</td>'
          + '<td><a onclick="WorkQueue.addContact(\'' + jsq(x.name) + '\')">+ Contact</a>' + (x.bouncedOnly ? ' <span class="wq-faint">(email on file bounced)</span>' : '') + '</td></tr>';
      });
      h += '</table>';
    }
    return h + '</div>';
  }
  function toggleMissing() { ui.open['missing'] = !ui.open['missing']; render(); }

  function isoDay(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function addDays(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
  function toggleTrip(id) { ui.open['trip:' + id] = !ui.open['trip:' + id]; render(); }

  function planBanner(live, route, next) {
    if (!live) {
      var start = R.PLAN.start;
      return '<div class="wq-plan">2027 plan starts <b>' + esc(fmtDate(start)) + '</b>. From then on the queue runs on the plan: store visits by tier '
        + '(A monthly, B every 90 days, C twice a year), a touch every other week for A stores and monthly for the rest, lapsed customers back on the list, '
        + 'and the 4-week route rotation. Until then, every active store is due a visit every 90 days. Tiers below are live now.</div>';
    }
    var h = '<div class="wq-plan"><b>Week ' + route.week + ' of 4 · ' + esc(route.name) + '</b> (' + wkDate(route.monday) + '–' + wkDate(route.monday, 4) + '): '
      + esc(route.west) + ' Mon–Wed · Thursday: ' + esc(route.thu.label) + ' · Friday: office and calls.';
    if (next) h += '<span class="wq-faint"> Next week: ' + esc(next.name) + ' (' + esc(next.west) + ', Thursday ' + esc(next.thu.label) + '). Book A and B stops on Friday.</span>';
    return h + '</div>';
  }

  function titleCase(s) { return /^[A-Z\s.'-]+$/.test(s) ? s.toLowerCase().replace(/\b\w/g, function (c) { return c.toUpperCase(); }) : s; }

  function chip(group, val, label, n, active) {
    return '<button class="wq-chip' + (active ? ' active' : '') + '" onclick="WorkQueue.set(\'' + group + '\',\'' + jsq(val) + '\')">'
      + esc(label) + ' <b>' + (n || 0) + '</b></button>';
  }

  function contactsFor(name) {
    if (!window._contactsLoaded || typeof getContactsForAccount !== 'function') return null;
    try { return getContactsForAccount(name) || []; } catch (e) { return []; }
  }
  function contactName(c) { return ((c.firstName || '') + ' ' + (c.lastName || '')).trim() || c.name || c.email || '(no name)'; }
  function contactsLine(name) {
    var cs = contactsFor(name);
    if (cs === null) return '<div class="wq-contacts-line wq-faint">Loading contacts…</div>';
    if (!cs.length) return '<div class="wq-contacts-line wq-faint">No contacts on file</div>';
    return '<div class="wq-contacts-line">' + cs.slice(0, 4).map(function (c) {
      return '<a onclick="WorkQueue.editContact(\'' + jsq(c.contactId) + '\')" title="Edit contact">' + esc(contactName(c)) + '</a>'
        + (c.title ? ' <span class="wq-faint">' + esc(c.title) + '</span>' : '');
    }).join(' · ') + (cs.length > 4 ? ' <span class="wq-faint">+' + (cs.length - 4) + ' more</span>' : '') + '</div>';
  }

  function lastContactLine(c) {
    if (!c) return '<div class="wq-last wq-faint">Last contact: none logged</div>';
    var age = daysSince(c.d), when = age <= 0 ? 'today' : age === 1 ? 'yesterday' : age + 'd ago';
    var note = String(c.notes || '').replace(/\s+/g, ' ').trim();
    // Replies logged from the inbox (apps-script/InboxLogger.gs) read "Email received from …".
    var label = /^email received from/i.test(note) ? 'Email reply' : (CONTACT_TYPES[c.type] || c.type);
    return '<div class="wq-last' + (age > 30 ? ' wq-stale' : '') + '" title="' + esc(note) + '">Last contact: <b>' + esc(label) + '</b> · '
      + esc(fmtDate(c.d)) + ' (' + when + ')' + (c.user ? ' · ' + esc(c.user) : '')
      + (note ? '<div class="wq-last-note">' + esc(note.length > 90 ? note.slice(0, 90) + '…' : note) + '</div>' : '') + '</div>';
  }

  function storeRow(r) {
    var items = r.items.filter(function (it) { return ui.kind === 'all' || it.kind === ui.kind; });
    var h = '<div class="wq-row">';
    h += '<div class="wq-store"><a onclick="WorkQueue.openAccount(\'' + jsq(r.name) + '\')">' + esc(r.name) + '</a>'
      + '<div class="wq-meta">' + (r.tier ? '<span class="rg-tier rg-tier-' + r.tier.toLowerCase() + '">' + (r.tier === 'Lapsed' ? 'Lapsed' : 'Tier ' + r.tier) + '</span> ' : '') + money(r.rev12) + ' last 12 mo · ' + (r.lastOrder ? 'last delivery ' + fmtDate(r.lastOrder) + ' (' + Math.max(0, daysSince(r.lastOrder)) + 'd)' : 'no paid orders on file')
      + (r.nextDelivery ? ' · next delivery ' + fmtDate(r.nextDelivery) : '') + '</div>'
      + lastContactLine(r.lastContact)
      + contactsLine(r.name)
      + '<div class="wq-links"><a onclick="WorkQueue.addContact(\'' + jsq(r.name) + '\')">+ Contact</a>'
      + '<a onclick="WorkQueue.editAccount(\'' + jsq(r.name) + '\')">Edit account</a>'
      + '<a onclick="WorkQueue.email(\'' + jsq(r.name) + '\')">Email</a></div></div>';
    h += '<div class="wq-items">';
    items.forEach(function (it) {
      var k = KINDS.filter(function (x) { return x.id === it.kind; })[0];
      h += '<div class="wq-item wq-' + it.kind + '"><span class="wq-tag">' + esc(k.label) + '</span>'
        + '<span class="wq-why">' + it.reasons.map(esc).join('<br>') + '</span>'
        + '<button class="wq-done" onclick="WorkQueue.done(\'' + jsq(r.name) + '\',\'' + it.kind + '\')">' + (it.kind === 'bounce' ? 'Mark fixed' : 'Log ' + esc(k.label.toLowerCase())) + '</button></div>';
    });
    h += '</div></div>';
    return h;
  }

  // ── logging (modal) ──────────────────────────────────────────────────
  function done(name, kind) {
    var k = KINDS.filter(function (x) { return x.id === kind; })[0];
    var b = build();
    var row = b.rows.filter(function (r) { return r.name === name; })[0];
    var item = row ? row.items.filter(function (it) { return it.kind === kind; })[0] : null;
    var h = '<div class="wq-modal-card"><div class="wq-modal-title">' + (kind === 'bounce' ? 'Bad email fixed' : 'Log ' + esc(k.label.toLowerCase())) + ' — ' + esc(name) + '</div>';
    if (kind === 'bounce') {
      var bad = item ? item.addrs : [];
      var bcs = ((typeof getContactsForAccount === 'function') ? getContactsForAccount(name) : []).filter(function (c) {
        return bounceAddrs(c.email).some(function (a) { return bad.indexOf(a) >= 0; });
      });
      h += '<div class="wq-label">Bounced</div><ul class="wq-contacts">' + (item ? item.reasons : []).map(function (r) { return '<li>' + esc(r) + '</li>'; }).join('') + '</ul>';
      h += '<div class="wq-label">Contacts using these addresses</div>';
      h += bcs.length
        ? '<ul class="wq-contacts">' + bcs.map(function (c) {
            return '<li><a onclick="WorkQueue.closeModal();WorkQueue.editContact(\'' + jsq(c.contactId) + '\')">' + esc(contactName(c)) + '</a> · ' + esc(c.email || '') + '</li>';
          }).join('') + '</ul>'
        : '<div class="wq-note">No contact on file with these addresses.</div>';
      h += '<div class="wq-note" style="padding:8px 0">Changing or removing the address on the contact clears this on its own. Use Mark fixed when the address is right and should stay (a full mailbox, for example).</div>';
      h += '<div class="wq-label">Notes</div>';
    } else if (kind === 'maintenance') {
      var contacts = (typeof getContactsForAccount === 'function') ? getContactsForAccount(name) : [];
      h += '<div class="wq-label">Store roles on file</div>';
      h += contacts.length
        ? '<ul class="wq-contacts">' + contacts.map(function (c) {
            return '<li><a onclick="WorkQueue.closeModal();WorkQueue.editContact(\'' + jsq(c.contactId) + '\')">' + esc(contactName(c)) + '</a>'
              + (c.title ? ' — ' + esc(c.title) : ' — <i>no title</i>') + (c.email ? ' · ' + esc(c.email) : '') + (c.phone ? ' · ' + esc(c.phone) : '') + '</li>';
          }).join('') + '</ul>'
        : '<div class="wq-note">No contacts on file.</div>';
      h += '<div class="wq-links"><a onclick="WorkQueue.closeModal();WorkQueue.addContact(\'' + jsq(name) + '\')">+ Add contact</a> <span class="wq-faint">(closes this window; come back to log it)</span></div>';
      h += '<label class="wq-check"><input type="checkbox" id="wqRolesOk"> Roles confirmed (buyer, manager, budtender lead)</label>';
      h += '<div class="wq-label">Sample protocol at this store</div>';
      h += '<textarea id="wqProtocol" class="wq-text" placeholder="Who receives samples, how many, drop-off days, rules…">' + esc(item && item.lastNotes ? extractProtocol(item.lastNotes) : '') + '</textarea>';
      h += '<div class="wq-label">Other notes</div>';
    } else if (kind === 'sample' && item && item.cats) {
      h += '<div class="wq-label">Sampled</div><div class="wq-cats">' + item.cats.map(function (c, i) {
        return '<label class="wq-check"><input type="checkbox" class="wqCat" value="' + esc(c) + '" checked> ' + esc(c) + '</label>';
      }).join('') + '</div><div class="wq-label">Notes</div>';
    } else {
      h += '<div class="wq-label">Notes</div>';
    }
    h += '<textarea id="wqNotes" class="wq-text" placeholder="What happened?"></textarea>';
    h += '<div class="wq-modal-actions"><button class="wq-btn" onclick="WorkQueue.closeModal()">Cancel</button>'
      + '<button class="wq-btn primary" onclick="WorkQueue.save(\'' + jsq(name) + '\',\'' + kind + '\')">Save</button></div></div>';
    showModal(h);
  }
  function extractProtocol(notes) {
    var m = String(notes).match(/Sample protocol: ([\s\S]*?)(?:\n|$)/);
    return m ? m[1] : '';
  }
  function closeModal() { var m = document.getElementById('wqModal'); if (m) m.style.display = 'none'; }

  function save(name, kind) {
    var notes = (document.getElementById('wqNotes') || {}).value || '';
    var parts = [];
    if (kind === 'maintenance') {
      var ok = document.getElementById('wqRolesOk');
      var proto = ((document.getElementById('wqProtocol') || {}).value || '').trim();
      parts.push('Maintenance — roles ' + (ok && ok.checked ? 'confirmed' : 'NOT confirmed'));
      if (proto) parts.push('Sample protocol: ' + proto.replace(/\n+/g, ' '));
    } else if (kind === 'sample') {
      var cats = Array.prototype.slice.call(document.querySelectorAll('.wqCat:checked')).map(function (x) { return x.value; });
      parts.push('Samples dropped' + (cats.length ? ': ' + cats.join(', ') : ''));
    } else if (kind === 'visit') {
      parts.push('Store visit');
    } else if (kind === 'call') {
      parts.push('Call');
    } else if (kind === 'bounce') {
      var bRow = build().rows.filter(function (r) { return r.name === name; })[0];
      var bItem = bRow ? bRow.items.filter(function (it) { return it.kind === 'bounce'; })[0] : null;
      parts.push('Bad email fixed: ' + (bItem ? bItem.addrs.join(', ') : ''));
    }
    var logType = kind === 'bounce' ? 'bounce-fixed' : kind;
    if (notes.trim()) parts.push(notes.trim());
    var text = parts.join('\n');
    var user = (typeof CRM_USER !== 'undefined' && CRM_USER) ? CRM_USER : 'Unknown';

    // Optimistic: clear it from the queue right away
    st.localLog.push({ account: name, type: logType, notes: text, user: user, d: new Date() });
    closeModal(); render();

    if (typeof ACTIVITY_LOG_URL === 'undefined' || !ACTIVITY_LOG_URL) return;
    var cb = 'wq_log_cb_' + Date.now();
    window[cb] = function (data) {
      if (!data || !data.ok) {
        alert('The ' + kind + ' for ' + name + ' did not save to the activity log' + (data && data.error ? ': ' + data.error : '') + '. It will reappear on refresh.');
      }
      delete window[cb];
      var tag = document.getElementById(cb); if (tag) tag.parentNode.removeChild(tag);
    };
    var s = document.createElement('script');
    s.id = cb;
    s.src = ACTIVITY_LOG_URL + '?action=log'
      + '&account=' + encodeURIComponent(name)
      + '&type=' + encodeURIComponent(logType)
      + '&notes=' + encodeURIComponent(text)
      + '&user=' + encodeURIComponent(user)
      + '&callback=' + cb;
    s.onerror = function () { window[cb]({ ok: false, error: 'network error' }); };
    document.body.appendChild(s);
  }

  // ── edit account (address / county / notes) ─────────────────────────
  // Uses the same Apps Script actions as the account page's Account Info card
  // (getAccountInfo / updateAccount). Renaming stays on the account page,
  // because a rename cascades across orders, contacts and activity.
  var WA_COUNTIES = Object.keys(COUNTY_REGION).sort();
  function showModal(html) {
    var m = document.getElementById('wqModal');
    if (!m) { m = document.createElement('div'); m.id = 'wqModal'; m.className = 'wq-modal'; document.body.appendChild(m); }
    m.innerHTML = html; m.style.display = 'flex';
  }
  function jsonp(qs, cb) {
    if (typeof ACTIVITY_LOG_URL === 'undefined' || !ACTIVITY_LOG_URL) { cb(null, 'No Apps Script URL'); return; }
    var name = 'wq_cb_' + Date.now() + '_' + Math.floor(Math.random() * 1e6);
    var s = document.createElement('script');
    var done = false;
    window[name] = function (resp) { done = true; delete window[name]; if (s.parentNode) s.parentNode.removeChild(s); cb(resp, null); };
    s.onerror = function () { if (done) return; delete window[name]; if (s.parentNode) s.parentNode.removeChild(s); cb(null, 'Network error'); };
    s.src = ACTIVITY_LOG_URL + qs + '&callback=' + name;
    document.head.appendChild(s);
  }
  var editing = null;
  function editAccount(name) {
    showModal('<div class="wq-modal-card"><div class="wq-modal-title">Edit account — ' + esc(name) + '</div><div class="wq-faint">Loading account info…</div></div>');
    jsonp('?action=getAccountInfo&account=' + encodeURIComponent(name), function (resp, err) {
      var a = (window.ACCOUNT_DATA || {})[name] || {};
      var info = resp && resp.ok && resp.account ? resp.account : null;
      if (!info) {
        showModal('<div class="wq-modal-card"><div class="wq-modal-title">Edit account — ' + esc(name) + '</div>'
          + '<div class="wq-warn">' + esc(err || 'No account record on file for this store') + '. Open the account page to add one.</div>'
          + '<div class="wq-modal-actions"><button class="wq-btn" onclick="WorkQueue.closeModal()">Close</button>'
          + '<button class="wq-btn primary" onclick="WorkQueue.closeModal();WorkQueue.openAccount(\'' + jsq(name) + '\')">Open account</button></div></div>');
        return;
      }
      editing = { name: name, info: info };
      var f = function (id, label, val, extra) {
        return '<div class="wq-field' + (extra || '') + '"><div class="wq-label">' + label + '</div><input id="' + id + '" class="wq-input" value="' + esc(val || '') + '"' + (id === 'wqAcCounty' ? ' list="wqCountyList"' : '') + '></div>';
      };
      var h = '<div class="wq-modal-card"><div class="wq-modal-title">Edit account — ' + esc(info.tradeName || name) + '</div>'
        + '<div class="wq-faint">License # ' + esc(info.license || '—') + (info.source ? ' · source ' + esc(info.source) : '') + '</div>'
        + '<div class="wq-grid">'
        + f('wqAcAddress', 'Address', info.address, ' wq-span2')
        + f('wqAcCity', 'City', info.city)
        + f('wqAcCounty', 'County', info.county)
        + f('wqAcState', 'State', info.state || 'WA')
        + f('wqAcZip', 'Zip', info.zip)
        + '</div><datalist id="wqCountyList">' + WA_COUNTIES.map(function (c) { return '<option value="' + esc(c) + '">'; }).join('') + '</datalist>'
        + '<div class="wq-faint" id="wqAcRegion"></div>'
        + '<div class="wq-label">Notes</div><textarea id="wqAcNotes" class="wq-text">' + esc(info.notes || '') + '</textarea>'
        + '<div class="wq-faint" style="margin-top:6px">To rename the account, use Rename on the account page.</div>'
        + '<div id="wqAcStatus" class="wq-status"></div>'
        + '<div class="wq-modal-actions"><button class="wq-btn" onclick="WorkQueue.closeModal()">Cancel</button>'
        + '<button class="wq-btn primary" id="wqAcSave" onclick="WorkQueue.saveAccount()">Save</button></div></div>';
      showModal(h);
      var cty = document.getElementById('wqAcCounty');
      var showReg = function () {
        var c = (cty.value || '').trim().replace(/ county$/i, '');
        var reg = COUNTY_REGION[c] || null;
        document.getElementById('wqAcRegion').textContent = reg ? 'Work Queue area: ' + reg : (c ? 'Not a WA county name — store will stay in "' + UNASSIGNED + '"' : '');
      };
      cty.addEventListener('input', showReg); showReg();
    });
  }
  function saveAccount() {
    if (!editing) return;
    var info = editing.info, name = editing.name;
    if (!info.license) { document.getElementById('wqAcStatus').textContent = 'Cannot save: no license # on this record.'; return; }
    var v = function (id) { return ((document.getElementById(id) || {}).value || '').trim(); };
    var vals = { address: v('wqAcAddress'), city: v('wqAcCity'), county: v('wqAcCounty').replace(/ county$/i, ''), state: v('wqAcState').toUpperCase(), zip: v('wqAcZip'), notes: v('wqAcNotes') };
    var btn = document.getElementById('wqAcSave'); if (btn) btn.disabled = true;
    document.getElementById('wqAcStatus').textContent = 'Saving…';
    var qs = '?action=updateAccount&license=' + encodeURIComponent(info.license);
    Object.keys(vals).forEach(function (k) { qs += '&' + k + '=' + encodeURIComponent(vals[k]); });
    jsonp(qs, function (resp, err) {
      if (resp && resp.ok) {
        Object.keys(vals).forEach(function (k) { info[k] = vals[k]; });
        var a = (window.ACCOUNT_DATA || {})[name];
        if (a) { a.address = vals.address; a.city = vals.city; a.county = vals.county; a.state = vals.state; a.zip = vals.zip; }
        if (window._currentAccountInfo && window._currentAccountInfo.license === info.license) window._currentAccountInfo = info;
        closeModal(); render();
      } else {
        if (btn) btn.disabled = false;
        document.getElementById('wqAcStatus').textContent = 'Save failed: ' + (err || (resp && resp.error) || 'unknown error');
      }
    });
  }

  // ── email from the queue ─────────────────────────────────────────────
  // Sends through Gmail with the same sign-in (initGmailAuth / gmailToken) and
  // 'email' activity-log entry as the account page's Email tab, but as a plain
  // email that looks typed in Gmail, not the account page's banner layout. Templates are filled from why the store is
  // in the queue.
  var mailing = null;
  function firstName(c) { return (c && c.firstName) ? String(c.firstName).trim() : ''; }
  function signoffHTML() { return '<div data-wq="signoff">Talk soon,<br>' + esc((typeof CRM_USER !== 'undefined' && CRM_USER) ? CRM_USER : '') + '</div>'; }
  // Buyer's own order-portal link (same ?c=<contactId> link as the account page's
  // Portal button), when exactly one contact is ticked.
  function portalLine() {
    var ticked = Array.prototype.slice.call(document.querySelectorAll('.wqTo:checked'));
    var id = ticked.length === 1 ? ticked[0].getAttribute('data-cid') : '';
    if (!id || typeof PORTAL_BASE_URL === 'undefined') return '';
    return '<div data-wq="portal">You can also see what\'s in stock and reserve upcoming strains on <a href="' + esc(PORTAL_BASE_URL + '?c=' + encodeURIComponent(id)) + '">your Redbird order page</a>.</div><div data-wq="portalgap"><br></div>';
  }
  // Templates are written in a light shorthand (- bullets, **bold**) and turned
  // into formatted text in the editor, so nobody sees the shorthand.
  // {name} becomes the ticked contacts' first names.
  // Short product label from a product name: "03.5 Gram - Flower - GMO" → "GMO 3.5g".
  function shortProduct(li) {
    var p = String(li.product || ''), q = p.toLowerCase();
    var strain = String(li.strain || '').trim();
    if (!strain) { var parts = p.split(' - '); if (parts.length >= 3) strain = parts[parts.length - 1].trim(); }
    var fmt = /live resin disposable/.test(q) ? 'Live Resin Disposable' : /cured resin disposable/.test(q) ? 'Cured Resin Disposable'
      : /live resin cart/.test(q) ? 'Live Resin Cart' : /cured resin cart/.test(q) ? 'Cured Resin Cart'
      : /donut/.test(q) ? 'Donut' : /rosin/.test(q) ? 'Rosin' : /ice water hash/.test(q) ? 'Hash'
      : /^5pk/.test(q) && /infused/.test(q) ? '5pk Infused' : /infused/.test(q) ? 'Infused Preroll'
      : /^10pk/.test(q) ? '10pk' : /^2pk/.test(q) ? '2pk' : /preroll/.test(q) ? '1g Preroll'
      : /micro bud/.test(q) ? 'Micro Buds' : /^0?3\.5/.test(q) ? '3.5g' : /^0?7\.0/.test(q) ? '7g' : /^28\.0/.test(q) ? '28g' : '';
    if (/^(rosin|hash|donut)$/i.test(fmt) && /dry sift|ice water/i.test(q)) fmt = /donut/.test(q) ? 'Donut' : /ice water/.test(q) ? 'Ice Water Hash' : 'Dry Sift Rosin';
    return { strain: strain, fmt: fmt || p };
  }
  function strainKey(x) { return String(x || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
  // Last paid order for a store: date + its products (biggest lines first).
  function lastOrderInfo(name) {
    var best = null;
    (window.OPPS_DATA || []).forEach(function (o) {
      if (o.a !== name || o.isSample || !(o.r > 0) || !FULFILLED.test(o.s || '')) return;
      var d = parseD(o.dd || o.d || o.sd); if (!d || d > todayMid()) return; // already delivered
      if (!best || d > best.d) best = { d: d, o: o };
    });
    if (!best) return null;
    // Group by product type: "3.5g: Blue Dream, GMO" — every line, biggest types first.
    var groups = {}, total = {};
    (best.o.lineItems || []).forEach(function (li) {
      if (li.sample || !(li.amount > 0)) return;
      var sp = shortProduct(li), g = groups[sp.fmt] || (groups[sp.fmt] = []);
      total[sp.fmt] = (total[sp.fmt] || 0) + li.amount;
      if (sp.strain && g.indexOf(sp.strain) < 0) g.push(sp.strain);
    });
    var items = Object.keys(groups).sort(function (a, b) { return total[b] - total[a]; }).map(function (f) {
      return groups[f].length ? '**' + f + ':** ' + groups[f].join(', ') : f;
    });
    return { d: best.d, items: items };
  }
  // Strains this store has bought before (Cultivera lines carry the strain).
  function strainsBought(name) {
    var set = {};
    (window.OPPS_DATA || []).forEach(function (o) {
      if (o.a !== name || o.isSample) return;
      (o.lineItems || []).forEach(function (li) { if (!li.sample && li.amount > 0) { var k = strainKey(li.strain || (String(li.product).split(' - ').slice(-1)[0])); if (k) set[k] = true; } });
    });
    return set;
  }
  // Coming up: the projected harvest schedule (same INV_DATA the Inventory tab
  // and order portal use). Flower available on fd; live-resin harvests go to vapes.
  var COMING_DAYS = 45, COMING_MAX = 5;
  function comingUp(name) {
    var today = todayMid(), until = new Date(today.getTime() + COMING_DAYS * dayMs());
    var bought = strainsBought(name), by = {};
    (window.INV_DATA || []).forEach(function (r) {
      var d = parseD(r.fd); if (!r.strain || !d || d < today || d > until) return;
      var prod = r.live ? 'live resin vapes' : ((r.p35 || 0) > 0 || (r.pm || 0) > 0) ? 'flower' : '';
      if (!prod) return;
      var sname = r.strain.trim().replace(/\s+\d+$/, ''); // "Chemnesia 1" → "Chemnesia" (pheno/room numbering)
      var k = strainKey(sname);
      var e = by[k] || (by[k] = { strain: sname, d: d, prods: [], isNew: !bought[k] });
      if (d < e.d) e.d = d;
      if (e.prods.indexOf(prod) < 0) e.prods.push(prod);
    });
    return Object.keys(by).map(function (k) { return by[k]; })
      .sort(function (a, b) { return (b.isNew - a.isNew) || (a.d - b.d); })
      .slice(0, COMING_MAX)
      .sort(function (a, b) { return a.d - b.d; });
  }
  function weekOf(d) {
    if (d - todayMid() < 7 * dayMs()) return 'available now';
    return 'week of ' + d.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
  }

  function weeksAgo(d) { var w = Math.round(daysSince(d) / 7); return w <= 1 ? 'about a week' : 'about ' + w + ' weeks'; }
  function templates(row, store) {
    var cats = [], carried = [];
    (row ? row.items : []).forEach(function (it) { if (it.kind === 'sample') cats = it.cats || []; });
    var last = row ? row.lastOrder : null;
    var bullets = function (list) { return list.map(function (c) { return '- ' + c; }).join('\n'); };
    return {
      reorder: (function () {
        var lo = lastOrderInfo(store), up = comingUp(store);
        var body = 'Hi {name},\n\nHope all is well at ' + store + '. ';
        if (lo) {
          body += 'I wanted to follow up on your last order, delivered ' + fmtDate(lo.d) + (lo.items.length ? ':\n\n' + bullets(lo.items) + '\n\n' : '.\n\n');
        } else {
          body += 'I wanted to follow up on your last Redbird order.\n\n';
        }
        body += '**Did everything arrive in good shape, and how has it been moving?** I\'d love to hear what your customers are saying.';
        if (up.length) {
          body += '\n\nWe also have some strains coming up that I think would do well for you:\n\n'
            + up.map(function (u) { return '- **' + u.strain + '** (' + u.prods.join(' + ') + '), ' + weekOf(u.d) + (u.isNew ? ', new for you' : ''); }).join('\n')
            + '\n\nLet me know if you\'d like me to hold any of these for you.';
        } else {
          body += '\n\nWe have some new strains on the way too, and I\'m happy to walk you through what\'s coming.';
        }
        return { label: 'Order follow-up', subject: 'Following up on your last Redbird order', body: body };
      })(),
      samples: { label: 'Sample offer', subject: 'Redbird samples for ' + store,
        body: 'Hi {name},\n\nI\'d like to get some Redbird samples in front of your team. Based on what ' + store + ' is carrying now, these are the ones I think are worth a look:\n\n'
          + (cats.length ? bullets(cats) : '- [products]')
          + '\n\nTwo quick questions so I get it right:\n\n- **Who should the samples go to?**\n- **What day works best for a drop-off?**' },
      visit: { label: 'Schedule a visit', subject: 'Stopping by ' + store,
        body: 'Hi {name},\n\nI\'ll be out ' + (row && row.city ? 'in ' + titleCase(row.city) + ' ' : '') + 'soon and would love to stop in, say hello, and see how Redbird is doing on your shelves. It only takes about 15 minutes.\n\n**What day and time works best for you** this week or next?' },
      maintenance: { label: 'Account check-in', subject: 'Quick check-in from Redbird',
        body: 'Hi {name},\n\nI\'m updating our records so we\'re always reaching the right people at ' + store + '. When you have a minute, could you confirm a few things?\n\n- **Who places orders** for the store?\n- **Anyone else** we should keep in the loop?\n- **Samples:** who should receive them, and which days are best?\n\nThanks, this helps make sure nothing slips through the cracks.' },
      blank: { label: 'Blank', subject: '', body: 'Hi {name},\n\n' }
    };
  }
  function defaultTemplate(row) {
    var kinds = (row ? row.items : []).map(function (i) { return i.kind; });
    if (kinds.indexOf('call') >= 0) return 'reorder';
    if (kinds.indexOf('sample') >= 0) return 'samples';
    if (kinds.indexOf('visit') >= 0) return 'visit';
    if (kinds.indexOf('maintenance') >= 0) return 'maintenance';
    return 'blank';
  }
  function email(name) {
    var row = build().rows.filter(function (r) { return r.name === name; })[0] || null;
    var cs = (contactsFor(name) || []).filter(function (c) { return c.email; });
    var tpls = templates(row, name), tk = defaultTemplate(row);
    mailing = { name: name, row: row, tpls: tpls };
    var connected = !!(typeof gmailToken !== 'undefined' && gmailToken);
    var h = '<div class="wq-modal-card"><div class="wq-modal-title">Email — ' + esc(name) + '</div>';
    h += '<div class="wq-faint" id="wqMailConn">' + (connected ? 'Gmail connected' : 'You\'ll be asked to connect Gmail when you send.') + '</div>';
    h += '<div class="wq-label">To</div>';
    h += cs.length
      ? cs.map(function (c, i) {
          return '<label class="wq-check"><input type="checkbox" class="wqTo" value="' + esc(c.email) + '" data-cid="' + esc(c.contactId || '') + '" data-first="' + esc(firstName(c)) + '"' + (i === 0 ? ' checked' : '') + '> '
            + esc(contactName(c)) + (c.title ? ' <span class="wq-faint">' + esc(c.title) + '</span>' : '') + ' <span class="wq-faint">&lt;' + esc(c.email) + '&gt;</span></label>';
        }).join('')
      : '<div class="wq-note" style="padding:0">No contacts with an email on file. <a onclick="WorkQueue.closeModal();WorkQueue.addContact(\'' + jsq(name) + '\')">+ Add contact</a></div>';
    h += '<input id="wqMailExtra" class="wq-input" placeholder="Other addresses, comma-separated" style="margin-top:6px">';
    h += '<div class="wq-label">Template</div><div class="wq-chips">' + Object.keys(tpls).map(function (k) {
      return '<button class="wq-chip' + (k === tk ? ' active' : '') + '" data-tpl="' + k + '" onclick="WorkQueue.useTemplate(\'' + k + '\')">' + esc(tpls[k].label) + '</button>';
    }).join('') + '</div>';
    h += '<div class="wq-label">Subject</div><input id="wqMailSubject" class="wq-input">';
    h += '<div class="wq-label">Message</div>'
      + '<div class="wq-toolbar">'
      + '<button type="button" title="Bold" onmousedown="event.preventDefault()" onclick="WorkQueue.fmt(\'bold\')"><b>B</b></button>'
      + '<button type="button" title="Bulleted list" onmousedown="event.preventDefault()" onclick="WorkQueue.fmt(\'list\')">&bull; List</button>'
      + '<button type="button" title="Link" onmousedown="event.preventDefault()" onclick="WorkQueue.fmt(\'link\')">Link</button>'
      + '</div><div id="wqMailBody" class="wq-editor" contenteditable="true"></div>';
    if (row && row.items.some(function (i) { return i.kind === 'call'; })) {
      h += '<label class="wq-check"><input type="checkbox" id="wqMailCountsCall"> Count this as the call for this store (clears it from the Call list)</label>';
    }
    h += '<div id="wqMailStatus" class="wq-status"></div>';
    h += '<div class="wq-modal-actions"><button class="wq-btn" onclick="WorkQueue.closeModal()">Cancel</button>'
      + '<button class="wq-btn primary" id="wqMailSend" onclick="WorkQueue.sendEmail()">Send</button></div></div>';
    showModal(h);
    Array.prototype.forEach.call(document.querySelectorAll('.wqTo'), function (el) { el.addEventListener('change', fillName); });
    // Paste as plain text so formatting from other apps doesn't come along.
    document.getElementById('wqMailBody').addEventListener('paste', function (e) {
      var t = (e.clipboardData || window.clipboardData).getData('text/plain');
      if (t == null) return; e.preventDefault(); document.execCommand('insertText', false, t);
    });
    useTemplate(tk);
  }
  function greetName() {
    var names = Array.prototype.slice.call(document.querySelectorAll('.wqTo:checked')).map(function (x) { return x.getAttribute('data-first'); }).filter(Boolean);
    if (!names.length) return 'there';
    if (names.length === 1) return names[0];
    return names.slice(0, -1).join(', ') + ' and ' + names[names.length - 1];
  }
  function fillName() {
    var ed = document.getElementById('wqMailBody'); if (!ed || !mailing) return;
    // Swap the greeting only if it's still the one the template wrote.
    var first = ed.firstElementChild;
    if (first && mailing.greeted != null && first.textContent === 'Hi ' + mailing.greeted + ',') {
      var g = greetName(); first.textContent = 'Hi ' + g + ','; mailing.greeted = g;
    }
    // The order-page link is personal to one buyer: re-pick it (or drop it).
    var old = ed.querySelector('[data-wq="portal"]'), gap = ed.querySelector('[data-wq="portalgap"]');
    var html = portalLine();
    if (old) { if (gap) gap.remove(); old.insertAdjacentHTML('afterend', html); old.remove(); }
    else if (mailing.tpl === 'reorder' && html) {
      var sig = ed.querySelector('[data-wq="signoff"]');
      if (sig) sig.insertAdjacentHTML('beforebegin', html);
    }
  }
  function useTemplate(k) {
    if (!mailing) return;
    var t = mailing.tpls[k]; if (!t) return;
    var g = greetName();
    document.getElementById('wqMailSubject').value = t.subject;
    var html = bodyToHTML(t.body.replace('{name}', g));
    if (k !== 'blank') html += '<div><br></div>' + (k === 'reorder' ? portalLine() : '') + signoffHTML();
    document.getElementById('wqMailBody').innerHTML = html;
    mailing.greeted = g; mailing.tpl = k;
    Array.prototype.forEach.call(document.querySelectorAll('.wq-chip[data-tpl]'), function (el) { el.classList.toggle('active', el.getAttribute('data-tpl') === k); });
  }
  // Body text → the plainest HTML possible, so the email looks like one typed in
  // Gmail: no header, banner, brand colors, fonts or styled signature. Only
  // paragraphs, bullets, bold and ordinary links. The sign-off stays as typed.
  function inlineFmt(t) {
    var x = esc(t), links = [];
    x = x.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, function (_, label, url) {
      links.push('<a href="' + url + '">' + label + '</a>'); return '\u0000' + (links.length - 1) + '\u0000';
    });
    x = x.replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
    x = x.replace(/(https?:\/\/[^\s<\u0000]+)/g, '<a href="$1">$1</a>');
    return x.replace(/\u0000(\d+)\u0000/g, function (_, i) { return links[+i]; });
  }
  function bodyToHTML(body) {
    var blocks = String(body).replace(/\r/g, '').split(/\n\s*\n/);
    return blocks.map(function (bl) {
      var lines = bl.split('\n').filter(function (l) { return l.trim() !== ''; });
      if (!lines.length) return '';
      if (lines.every(function (l) { return /^\s*[-•*]\s+/.test(l); })) {
        return '<ul style="margin:0">' + lines.map(function (l) { return '<li>' + inlineFmt(l.replace(/^\s*[-•*]\s+/, '')) + '</li>'; }).join('') + '</ul><div><br></div>';
      }
      return '<div>' + lines.map(inlineFmt).join('<br>') + '</div><div><br></div>';
    }).join('').replace(/<div><br><\/div>$/, '');
  }

  // Editor formatting buttons.
  function fmt(kind) {
    var ed = document.getElementById('wqMailBody'); if (!ed) return;
    ed.focus();
    if (kind === 'bold') document.execCommand('bold');
    else if (kind === 'list') document.execCommand('insertUnorderedList');
    else if (kind === 'link') {
      var url = prompt('Link address (https://…)');
      if (url && /^https?:\/\//i.test(url.trim())) {
        var sel = window.getSelection();
        if (sel && sel.isCollapsed) document.execCommand('insertHTML', false, '<a href="' + esc(url.trim()) + '">' + esc(url.trim()) + '</a>');
        else document.execCommand('createLink', false, url.trim());
      }
    }
  }
  // Keep only plain email markup: text, line breaks, paragraphs, bold/italic/
  // underline, lists and https links. Drops styles, classes and our markers.
  var KEEP = { DIV: 'div', P: 'div', BR: 'br', B: 'b', STRONG: 'b', I: 'i', EM: 'i', U: 'u', UL: 'ul', OL: 'ol', LI: 'li', A: 'a', SPAN: '' };
  function cleanHTML(node) {
    var out = '';
    Array.prototype.forEach.call(node.childNodes, function (n) {
      if (n.nodeType === 3) { out += esc(n.nodeValue); return; }
      if (n.nodeType !== 1) return;
      var tag = KEEP[n.tagName];
      if (tag === undefined) { out += cleanHTML(n); return; }
      if (tag === '') { out += cleanHTML(n); return; }
      if (tag === 'br') { out += '<br>'; return; }
      if (tag === 'a') {
        var href = n.getAttribute('href') || '';
        out += /^https?:\/\//i.test(href) ? '<a href="' + esc(href) + '">' + cleanHTML(n) + '</a>' : cleanHTML(n);
        return;
      }
      out += '<' + tag + (tag === 'ul' || tag === 'ol' ? ' style="margin:0"' : '') + '>' + cleanHTML(n) + '</' + tag + '>';
    });
    return out;
  }
  // Plain-text copy for mail apps that don't show formatting.
  function textOf(node) {
    var out = '';
    Array.prototype.forEach.call(node.childNodes, function (n) {
      if (n.nodeType === 3) { out += n.nodeValue; return; }
      if (n.nodeType !== 1) return;
      var t = n.tagName;
      if (t === 'BR') { out += '\n'; return; }
      if (t === 'LI') { out += '- ' + textOf(n).trim() + '\n'; return; }
      if (t === 'A') { var h = n.getAttribute('href') || '', tx = textOf(n); out += (h && tx !== h) ? tx + ' (' + h + ')' : tx; return; }
      if (t === 'DIV' || t === 'P' || t === 'UL' || t === 'OL') {
        var inner = textOf(n);
        if (out && !/\n$/.test(out)) out += '\n';
        out += inner; if (!/\n$/.test(inner)) out += '\n'; return;
      }
      out += textOf(n);
    });
    return out;
  }

  function sendEmail() {
    if (!mailing) return;
    var name = mailing.name;
    var status = document.getElementById('wqMailStatus');
    var to = Array.prototype.slice.call(document.querySelectorAll('.wqTo:checked')).map(function (x) { return x.value; });
    ((document.getElementById('wqMailExtra') || {}).value || '').split(/[,;\s]+/).forEach(function (e) { if (e && to.indexOf(e) < 0) to.push(e); });
    var bad = to.filter(function (e) { return !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); });
    var subject = (document.getElementById('wqMailSubject').value || '').trim();
    var ed = document.getElementById('wqMailBody');
    var body = ed ? (ed.innerText || '').trim() : '';
    if (!to.length) { status.textContent = 'Pick at least one recipient.'; return; }
    if (bad.length) { status.textContent = 'Not a valid email: ' + bad.join(', '); return; }
    if (!subject) { status.textContent = 'Add a subject.'; return; }
    if (!body) { status.textContent = 'Write a message.'; return; }
    if (typeof initGmailAuth !== 'function') { status.textContent = 'Email isn\'t available on this page.'; return; }
    if (typeof gmailToken === 'undefined' || !gmailToken) {
      status.textContent = 'Connecting Gmail…';
      initGmailAuth(function () { var c = document.getElementById('wqMailConn'); if (c) c.textContent = 'Gmail connected'; sendEmail(); });
      return;
    }
    var countsCall = !!(document.getElementById('wqMailCountsCall') || {}).checked;
    var btn = document.getElementById('wqMailSend'); btn.disabled = true; btn.textContent = 'Sending…'; status.textContent = '';
    var boundary = 'wq_' + Date.now();
    var subj = (typeof mimeEncodeSubject === 'function') ? mimeEncodeSubject(subject) : subject;
    // Each part is base64-encoded UTF-8 so accents, curly quotes and dashes
    // arrive intact in every mail app (no "â€™"-style garbling).
    var b64 = function (str) { return btoa(unescape(encodeURIComponent(str))).replace(/(.{76})/g, '$1\r\n'); };
    var raw = ['To: ' + to.join(', '), 'Subject: ' + subj, 'MIME-Version: 1.0',
      'Content-Type: multipart/alternative; boundary="' + boundary + '"', '',
      '--' + boundary, 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '',
      b64(textOf(ed).replace(/\n{3,}/g, '\n\n').trim()), '',
      '--' + boundary, 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '',
      b64('<div dir="ltr">' + cleanHTML(ed) + '</div>'), '',
      '--' + boundary + '--'].join('\r\n');
    var encoded = btoa(unescape(encodeURIComponent(raw))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
    fetch('https://gmail.googleapis.com/gmail/v1/users/me/messages/send', {
      method: 'POST', headers: { 'Authorization': 'Bearer ' + gmailToken, 'Content-Type': 'application/json' },
      body: JSON.stringify({ raw: encoded })
    }).then(function (r) {
      if (r.status === 401) { gmailToken = null; throw new Error('Gmail sign-in expired. Press Send again to reconnect.'); }
      return r.json();
    }).then(function (data) {
      if (!data || !data.id) throw new Error(data && data.error && data.error.message ? data.error.message : 'Send failed');
      var note = 'Email sent to ' + to.join(', ') + ' - Subject: ' + subject;
      logEntry(name, 'email', note);
      st.localLog.push({ account: name, type: 'email', notes: note, user: currentUser(), d: new Date() });
      if (countsCall) { st.localLog.push({ account: name, type: 'call', notes: 'Email instead of call', user: currentUser(), d: new Date() }); logEntry(name, 'call', 'Reached out by email instead of a call - Subject: ' + subject, true); }
      closeModal(); render(); toast('Email sent to ' + to.join(', '));
    }).catch(function (e) {
      btn.disabled = false; btn.textContent = 'Send'; status.textContent = e.message;
    });
  }
  function currentUser() { return (typeof CRM_USER !== 'undefined' && CRM_USER) ? CRM_USER : 'Unknown'; }
  // Write one entry to Activity_Log (same Apps Script 'log' action as everywhere else).
  function logEntry(name, type, notes, quiet) {
    jsonp('?action=log&account=' + encodeURIComponent(name) + '&type=' + encodeURIComponent(type)
      + '&notes=' + encodeURIComponent(notes) + '&user=' + encodeURIComponent(currentUser()), function (resp, err) {
      if (!(resp && resp.ok) && !quiet) toast('The email went out, but logging it to the activity log failed' + (err ? ' (' + err + ')' : '') + '.');
    });
  }
  function toast(msg) {
    var t = document.getElementById('wqToast');
    if (!t) { t = document.createElement('div'); t.id = 'wqToast'; t.className = 'wq-toast'; document.body.appendChild(t); }
    t.textContent = msg; t.style.display = 'block';
    clearTimeout(t._h); t._h = setTimeout(function () { t.style.display = 'none'; }, 4000);
  }

  // Re-draw the queue whenever contacts load, save or delete. The CRM calls
  // renderContactsList() in all three cases, so wrap it.
  (function hookContacts() {
    var orig = window.renderContactsList;
    if (typeof orig !== 'function' || orig._wqHooked) return;
    var wrapped = function () { var r = orig.apply(this, arguments); try { render(); } catch (e) {} return r; };
    wrapped._wqHooked = true;
    window.renderContactsList = wrapped;
  })();

  // ── public API ───────────────────────────────────────────────────────
  window.WorkQueue = { toggleTrip: toggleTrip,
    render: render,
    set: function (group, val) { ui[group] = val; render(); },
    search: function (v) {
      ui.q = v; render();
      var el = document.querySelector('.wq-search'); if (el) { el.focus(); el.setSelectionRange(v.length, v.length); }
    },
    reload: function () { loadLog(true); render(); },
    toggleMissing: toggleMissing,
    openAccount: function (name) { if (typeof openAccount === 'function') openAccount(name); },
    done: done, save: save, closeModal: closeModal,
    addContact: function (name) { if (typeof openContactModalForAccount === 'function') openContactModalForAccount(name); },
    editContact: function (id) { if (typeof openContactModal === 'function') openContactModal(id); },
    editAccount: editAccount, saveAccount: saveAccount,
    email: email, useTemplate: useTemplate, sendEmail: sendEmail, fmt: fmt,
    _build: build, _cfg: CFG, _state: st
  };
  // crm.html's renderActive() calls this whenever tasks or data change.
  window.renderWorkQueue = render;
})();
