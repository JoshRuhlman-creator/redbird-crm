// ═══════════════════════════════════════════════════════════════════════
// REGIONS + 2027 SALES PLAN — one source for area and tier language across
// the whole CRM (Work Queue, Accounts, Opportunities, Reports, Contacts,
// Campaigns, bulk tasks, Share Inventory, Revenue Map, account page).
//
// Region of a store, first match wins:
//   1. WQ Regions tab (License # → Region), for stores whose county is blank
//      or wrong. Edit the tab; every tab picks it up on the next load.
//   2. County on the account record → one of the six regions below.
//   3. Otherwise "No area set".
//
// Tier (2027 field rep plan, from last-12-month paid revenue, recomputed live):
//   A $40K+ · B $10K–$40K · C under $10K (active = paid order in 12 months)
//   Lapsed = last paid order 12–24 months ago (a prospect to win back)
//
// Plan cadence and the 4-week route rotation switch on PLAN.start.
// ═══════════════════════════════════════════════════════════════════════
(function () {
  'use strict';

  var LIST = ['East', 'Central', 'North Sound', 'King', 'South Sound', 'Southwest'];
  var UNASSIGNED = 'No area set';

  var COUNTY_REGION = {
    'Spokane': 'East', 'Stevens': 'East', 'Pend Oreille': 'East', 'Whitman': 'East', 'Asotin': 'East',
    'Lincoln': 'East', 'Adams': 'East', 'Ferry': 'East', 'Garfield': 'East',
    'Chelan': 'Central', 'Douglas': 'Central', 'Grant': 'Central', 'Okanogan': 'Central', 'Kittitas': 'Central',
    'Yakima': 'Central', 'Benton': 'Central', 'Franklin': 'Central', 'Walla Walla': 'Central', 'Columbia': 'Central',
    'Whatcom': 'North Sound', 'Skagit': 'North Sound', 'Snohomish': 'North Sound', 'Island': 'North Sound', 'San Juan': 'North Sound',
    'King': 'King',
    'Pierce': 'South Sound', 'Thurston': 'South Sound', 'Kitsap': 'South Sound', 'Mason': 'South Sound',
    'Grays Harbor': 'South Sound', 'Lewis': 'South Sound', 'Clallam': 'South Sound', 'Jefferson': 'South Sound',
    'Clark': 'Southwest', 'Cowlitz': 'Southwest', 'Pacific': 'Southwest', 'Skamania': 'Southwest',
    'Wahkiakum': 'Southwest', 'Klickitat': 'Southwest'
  };

  // ── 2027 field rep plan (draft) ──────────────────────────────────────
  var PLAN = {
    start: new Date(2027, 0, 4),   // Mon Jan 4, 2027: week 1 of the rotation
    tiers: [
      { id: 'A', min: 40000, label: 'A ($40K+)',       visitDays: 30,  touchDays: 14, visitText: 'monthly',        touchText: 'every other week' },
      { id: 'B', min: 10000, label: 'B ($10K–$40K)',   visitDays: 90,  touchDays: 30, visitText: 'every 90 days',  touchText: 'monthly' },
      { id: 'C', min: 0,     label: 'C (under $10K)',  visitDays: 182, touchDays: 30, visitText: 'twice a year',   touchText: 'monthly' }
    ],
    lapsed: { id: 'Lapsed', label: 'Lapsed customer', visitDays: 182, touchDays: 30, visitText: 'twice a year', touchText: 'monthly email' },
    // Mon–Wed west trip by region; Thursday day trip by county.
    rotation: [
      { week: 1, name: 'Tacoma week',    west: 'South Sound', thu: { label: 'Spokane metro',          counties: ['Spokane'] } },
      { week: 2, name: 'Seattle week',   west: 'King',        thu: { label: 'Pullman + Clarkston',    counties: ['Whitman', 'Asotin'] } },
      { week: 3, name: 'Southwest week', west: 'Southwest',   thu: { label: 'Spokane metro',          counties: ['Spokane'] } },
      { week: 4, name: 'North week',     west: 'North Sound', thu: { label: 'Tri-Cities and Yakima',  counties: ['Benton', 'Franklin', 'Yakima'] } }
    ]
  };

  var FULFILLED = /closed.won|invoiced|delivered|sublotted|manifested/i;
  var st = { byLicense: {}, loaded: false, loading: false, tierCache: null, tierKey: '' };

  function dayMs() { return 86400000; }
  function todayMid() { var d = new Date(); d.setHours(0, 0, 0, 0); return d; }
  function parseD(s) {
    if (!s) return null;
    if (s instanceof Date) return isNaN(s) ? null : s;
    var m = String(s).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    var d = new Date(String(s).trim());
    return isNaN(d) ? null : d;
  }
  function canonCounty(raw) {
    var c = String(raw || '').replace(/\bcounty\b/ig, '').replace(/\bco\.?$/i, '').replace(/\s+/g, ' ').trim();
    if (!c) return '';
    var key = c.toLowerCase();
    for (var k in COUNTY_REGION) if (k.toLowerCase() === key) return k;
    return c;
  }

  // Case-insensitive account lookup (names arrive with different capitals).
  var lcIndex = null, lcIndexSize = -1;
  function acctRec(name) {
    var A = window.ACCOUNT_DATA || {};
    if (A[name]) return A[name];
    var keys = Object.keys(A);
    if (!lcIndex || lcIndexSize !== keys.length) {
      lcIndex = {}; lcIndexSize = keys.length;
      keys.forEach(function (k) { lcIndex[k.toLowerCase()] = k; });
    }
    var k = lcIndex[String(name || '').toLowerCase()];
    return k ? A[k] : null;
  }

  function countyOf(name) { var a = acctRec(name); return a ? canonCounty(a.county) : ''; }

  function of(name) {
    var a = acctRec(name);
    if (!a) return UNASSIGNED;
    var lic = String(a.license || '').trim();
    if (lic && st.byLicense[lic]) return st.byLicense[lic];
    return COUNTY_REGION[canonCounty(a.county)] || UNASSIGNED;
  }

  // ── tiers ────────────────────────────────────────────────────────────
  function buildTiers() {
    var O = window.OPPS_DATA || [];
    var key = O.length + '|' + todayMid().getTime();
    if (st.tierCache && st.tierKey === key) return st.tierCache;
    var t0 = todayMid().getTime();
    var c365 = new Date(t0 - 365 * dayMs()), c730 = new Date(t0 - 730 * dayMs());
    var f = {};
    O.forEach(function (o) {
      if (!o.a || o.isSample || !(o.r > 0) || !FULFILLED.test(o.s || '')) return;
      var d = parseD(o.dd || o.d || o.sd); if (!d) return;
      var k = o.a.toLowerCase();
      var x = f[k] || (f[k] = { rev12: 0, last: null });
      if (d >= c365) x.rev12 += o.r;
      if (!x.last || d > x.last) x.last = d;
    });
    var out = {};
    Object.keys(f).forEach(function (k) {
      var x = f[k], tier = '';
      if (x.last >= c365) {
        for (var i = 0; i < PLAN.tiers.length; i++) if (x.rev12 >= PLAN.tiers[i].min) { tier = PLAN.tiers[i].id; break; }
      } else if (x.last >= c730) tier = 'Lapsed';
      out[k] = { tier: tier, rev12: x.rev12, lastPaid: x.last };
    });
    st.tierCache = out; st.tierKey = key;
    return out;
  }
  function tierOf(name) { return buildTiers()[String(name || '').toLowerCase()] || { tier: '', rev12: 0, lastPaid: null }; }
  function tierRule(tier) {
    if (tier === 'Lapsed') return PLAN.lapsed;
    for (var i = 0; i < PLAN.tiers.length; i++) if (PLAN.tiers[i].id === tier) return PLAN.tiers[i];
    return null;
  }

  // ── plan dates + route rotation ──────────────────────────────────────
  function planLive(d) { return (d || todayMid()) >= PLAN.start; }
  function routeFor(d) {
    d = d || todayMid();
    if (d < PLAN.start) return null;
    var weeks = Math.floor((d - PLAN.start) / (7 * dayMs()));
    var r = PLAN.rotation[weeks % PLAN.rotation.length];
    var mon = new Date(PLAN.start.getTime() + weeks * 7 * dayMs());
    return { week: r.week, name: r.name, west: r.west, thu: r.thu, monday: mon };
  }
  function nextRoute(d) { d = d || todayMid(); return routeFor(new Date(d.getTime() + 7 * dayMs())); }
  function onRoute(name, route) {
    if (!route) return false;
    if (of(name) === route.west) return true;
    return route.thu.counties.indexOf(countyOf(name)) >= 0;
  }

  // ── filters + search, the same everywhere ────────────────────────────
  // Region select values: '' (all), one of LIST, or UNASSIGNED.
  function matchRegion(name, val) { return !val || of(name) === val; }
  // Tier select values: '' (all), 'A', 'B', 'C', 'Lapsed', 'none'.
  function matchTier(name, val) {
    if (!val) return true;
    var t = tierOf(name).tier;
    return val === 'none' ? !t : t === val;
  }
  // Search boxes: typing a region name ("king", "south sound") finds its stores.
  function matchQuery(name, q) {
    q = String(q || '').toLowerCase().trim();
    if (q.length < 3) return false;
    return of(name).toLowerCase().indexOf(q) >= 0;
  }
  function regionOptions(selected, allLabel) {
    var h = '<option value="">' + (allLabel || 'All regions') + '</option>';
    LIST.concat([UNASSIGNED]).forEach(function (r) {
      h += '<option value="' + r + '"' + (r === selected ? ' selected' : '') + '>' + r + '</option>';
    });
    return h;
  }
  function tierOptions(selected, allLabel) {
    var h = '<option value="">' + (allLabel || 'All tiers') + '</option>';
    PLAN.tiers.forEach(function (t) { h += '<option value="' + t.id + '"' + (t.id === selected ? ' selected' : '') + '>Tier ' + t.label + '</option>'; });
    h += '<option value="Lapsed"' + (selected === 'Lapsed' ? ' selected' : '') + '>Lapsed customers</option>';
    h += '<option value="none"' + (selected === 'none' ? ' selected' : '') + '>No paid orders (2 yrs)</option>';
    return h;
  }
  function fillSelects(root) {
    (root || document).querySelectorAll('select[data-region-select]').forEach(function (el) {
      if (el.options.length > 1) return;
      el.innerHTML = regionOptions(el.value, el.getAttribute('data-all') || 'All regions');
    });
    (root || document).querySelectorAll('select[data-tier-select]').forEach(function (el) {
      if (el.options.length > 1) return;
      el.innerHTML = tierOptions(el.value, el.getAttribute('data-all') || 'All tiers');
    });
  }
  // Small "King · A" label for lists.
  function badge(name) {
    var r = of(name), t = tierOf(name).tier;
    return '<span class="rg-badge' + (r === UNASSIGNED ? ' rg-none' : '') + '">' + r + '</span>' +
      (t ? '<span class="rg-tier rg-tier-' + t.toLowerCase() + '">' + (t === 'Lapsed' ? 'Lapsed' : 'Tier ' + t) + '</span>' : '');
  }

  // ── WQ Regions overrides ─────────────────────────────────────────────
  var readyCbs = [];
  function load(force) {
    if (st.loading || (st.loaded && !force)) return;
    if (typeof fetchTab !== 'function') return;
    st.loading = true;
    fetchTab('WQ Regions').then(function (rows) {
      var map = {};
      rows.forEach(function (r) {
        var lic = String(r['License #'] || r['License'] || '').trim();
        var reg = String(r['Region'] || '').trim();
        if (lic && reg) map[lic] = reg;
      });
      st.byLicense = map; st.loaded = true;
    }).catch(function () { /* tab is optional; retried on the next load() */ }).then(function () {
      st.loading = false;
      if (!st.loaded) return;
      var cbs = readyCbs; readyCbs = [];
      cbs.forEach(function (cb) { try { cb(); } catch (e) {} });
      refreshVisible();
    });
  }
  function onReady(cb) { if (st.loaded) cb(); else readyCbs.push(cb); }

  // Re-draw whichever list is on screen once the overrides arrive.
  var PAGES = { accountsPage: 'renderAccountsList', contactsPage: 'renderContactsList', opportunitiesPage: 'renderOpportunities',
    pipelinePage: 'renderReports', campaignsPage: 'renderCampAccountList', revmapPage: 'renderRevMap' };
  function refreshVisible() {
    Object.keys(PAGES).forEach(function (id) {
      var el = document.getElementById(id), fn = window[PAGES[id]];
      if (el && el.style.display !== 'none' && typeof fn === 'function') { try { fn(); } catch (e) {} }
    });
  }

  function init() { fillSelects(); load(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();

  window.Regions = {
    LIST: LIST, UNASSIGNED: UNASSIGNED, COUNTY_REGION: COUNTY_REGION, PLAN: PLAN, FULFILLED: FULFILLED,
    of: of, countyOf: countyOf, canonCounty: canonCounty,
    tierOf: tierOf, tierRule: tierRule, planLive: planLive, routeFor: routeFor, nextRoute: nextRoute, onRoute: onRoute,
    matchRegion: matchRegion, matchTier: matchTier, matchQuery: matchQuery,
    regionOptions: regionOptions, tierOptions: tierOptions, fillSelects: fillSelects, badge: badge,
    load: load, onReady: onReady, isLoaded: function () { return st.loaded; }, byLicense: function () { return st.byLicense; }
  };
})();
