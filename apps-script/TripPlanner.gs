// ══════════════════════════════════════════════════════════════════════════════
// TRIP PLANNER — trade-sample packs and drop-ins for Josh's store-visit trips
//
// Runs on its own every hour (installTripPlanner() once). Nothing here sends an
// email or submits anything to Cultivera:
//
//  1. Meetings   — "Store visit: …" / "TENTATIVE store visit: …" / "Redbird x …"
//                  events on Josh's calendar, next TRIP.lookaheadDays days.
//                  Consecutive days in the same part of the state are one trip.
//  2. Drop-ins   — up to TRIP.maxDropsPerDay stores per day that fit between the
//                  meetings by real Google Maps drive time, have a good email,
//                  and are under the 120-unit quarterly trade-sample cap.
//  3. Heads-up   — TRIP.headsUpDays before departure: one plain email draft per
//                  trip day lands in the CRM draft hopper for Josh to send.
//                  ("I'll be in Tacoma Tue 1/5 with fresh samples. Want a set?")
//  4. Replies    — the inbox logger writes store replies to Activity_Log; a reply
//                  to the heads-up marks the drop-in Yes / No / Check reply.
//                  Only Yes (or "Yes" typed in the Override column) gets samples.
//  5. Freeze     — TRIP.freezeDays before departure: picks the freshest pack
//                  (2 pre-roll strains in both sizes + 2 strains of 3.5g flower),
//                  writes the floor pick list (the rows the server job submits as
//                  one trade-sample order per stop), and emails Josh.
//  6. Log        — on each stop's day the samples are logged to the store's
//                  activity (type "sample"), unless the stop is marked Skipped.
//
// Tabs it writes on CRM Master: "Trip Plan", "Trip Pick List", plus two caches
// ("Trip Geo", "Trip Drive Times"). Edit only the Override / Notes columns of
// Trip Plan: Yes, No, Skip, or Add (to force a store in).
// ══════════════════════════════════════════════════════════════════════════════
var TRIP = {
  calendarId:      'josh.ruhlman@redbird-cannabis.com',
  lookaheadDays:   60,
  headsUpDays:     12,     // heads-up email drafts go to the hopper this many days before departure
  freezeDays:      8,      // pick list + Cultivera orders this many days before departure (8 = the Monday a week before a Tuesday trip, so fulfillment has the week and the driver picks up the day before)
  maxDropsPerDay:  7,
  repeatDays:      30,     // a store seen on another trip or logged as a visit/sample within this many days is not a drop-in; a store with a meeting on any trip never is
  dropMinutes:     15,     // time on site for a drop-in
  maxExtraDrive:   30,
  minStoreSales:   10000,      // drop-ins: skip stores under this average monthly retail sales (closed / not reporting)     // minutes of extra driving one drop-in may add
  searchKm:        40,     // drop-ins are looked for within this distance of a day's meetings
  splitKm:         250,    // meeting days farther apart than this are separate trips
  dayStart:        '08:30',
  dayEnd:          '17:30',
  firstDayLeave:   '07:00',
  home:            'Spokane, WA',          // where trips start (first-day drive)
  driver:          'Josh Ruhlman',
  vehicle:         'Ford Edge',
  strains:         2,
  packSizes:       ['1g Preroll', '2pk (.5g each)'],   // one unit of each size per pre-roll strain
  flowerStrains:   2,                                   // plus one 3.5g of each of 2 flower strains
  flowerSize:      '3.5g Flower',
  flowerProduct:   /^03\.5 Gram - Flower - /i,          // Cultivera product names, e.g. "03.5 Gram - Flower - Grape Cake"
  transporter:     'Terpene Transit',                  // 20-day sample orders (trips go in the Ford Edge)
  quarterCap:      120,    // WAC 314-55-096: trade-sample units per retail business per calendar quarter
  sellableRooms:   ['9. Packaged Inventory', '8. Label Ready'],
  notifyEmail:     'josh.ruhlman@redbird-cannabis.com',
  renames:         { 'colonel crunch': 'Blue Lobster' },
  draftSource:     'trip-heads-up'
};
var TRIP_PLAN_TAB = 'Trip Plan', TRIP_PICK_TAB = 'Trip Pick List', TRIP_GEO_TAB = 'Trip Geo', TRIP_DRIVE_TAB = 'Trip Drive Times';
var TRIP_PLAN_COLS = ['Trip', 'Departure', 'Date', 'Time', 'Stop', 'Store', 'Type', 'Status', 'Override', 'Notes',
  'Contacts', 'Extra drive (min)', 'Address', 'License #', 'Quarter units', 'Pack', 'Heads-up draft', 'Frozen', 'Logged'];

// ── setup ────────────────────────────────────────────────────────────────────
function installTripPlanner() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'runTripPlanner') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('runTripPlanner').timeBased().everyHours(1).create();
  runTripPlanner();
  Logger.log('Trip planner is on (every hour). See the "Trip Plan" tab.');
}
function stopTripPlanner() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'runTripPlanner') ScriptApp.deleteTrigger(t); });
}
// Put the heads-up drafts in the hopper now for every upcoming trip that is
// not frozen yet, even if it is more than headsUpDays out.
function draftHeadsUpNow() { runTripPlanner({ forceHeadsUp: true }); }

// ── main ─────────────────────────────────────────────────────────────────────
function runTripPlanner(opts) {
  opts = opts || {};
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  _tpTabCache = {};
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = Session.getScriptTimeZone() || 'America/Los_Angeles';
    var today = _tpDay(new Date());
    var ctx = {
      ss: ss, tz: tz, today: today, started: Date.now(), outOfTime: false,
      accounts: _tpAccounts(ss), contacts: _tpContacts(ss), log: _tpLog(ss),
      geo: _tpCacheTab(ss, TRIP_GEO_TAB, ['Address', 'Lat', 'Lng']),
      drive: _tpCacheTab(ss, TRIP_DRIVE_TAB, ['From', 'To', 'Minutes'])
    };
    ctx.bounced = _tpBounced(ctx.log);
    ctx.samplesQtr = _tpQuarterSamples(ss, today);
    ctx.joints12 = _tpJointBuyers(ss, today);
    ctx.storeSales = _tpStoreSales(ss);
    var old = _tpReadPlan(ss);

    var meetings = _tpMeetings(ctx);
    var trips = _tpGroupTrips(ctx, meetings);
    ctx.seen = _tpSeenStores(ctx, trips, old);
    var rows = [];
    trips.forEach(function (trip) {
      var prev = old.byTrip[trip.id] || {};
      var frozen = Object.keys(prev).some(function (k) { return prev[k]['Frozen']; });
      if (!frozen && trip.departure < ctx.today) {   // under way or past and never frozen: leave it alone
        Object.keys(prev).forEach(function (k) { rows.push(prev[k]); });
        return;
      }
      if (frozen) {               // a frozen trip is kept as written, apart from replies and logging
        Object.keys(prev).forEach(function (k) { rows.push(prev[k]); });
        return;
      }
      rows = rows.concat(_tpPlanTrip(ctx, trip, prev, opts));
    });
    // Keep finished trips (departure within the last 30 days) so their history stays readable.
    Object.keys(old.byTrip).forEach(function (id) {
      if (trips.some(function (t) { return t.id === id; })) return;
      Object.keys(old.byTrip[id]).forEach(function (k) {
        var r = old.byTrip[id][k], dep = _tpParseDay(r['Departure']);
        if (dep && dep >= _tpAddDays(today, -30)) rows.push(r);
      });
    });

    _tpUpdateReplies(ctx, rows);
    _tpFreezeDue(ctx, rows);
    _tpLogDelivered(ctx, rows);
    _tpWritePlan(ss, rows);
    try { runSampleReorders(ctx); } catch (e) { Logger.log('Sample orders: ' + e); }
    try { runVmiReorders(ctx); } catch (e) { Logger.log('VMI reorders: ' + e); }
    _tpFlushCaches(ctx);
  } finally { lock.releaseLock(); }
}

// ── calendar → meetings ──────────────────────────────────────────────────────
function _tpMeetings(ctx) {
  var cal = CalendarApp.getCalendarById(TRIP.calendarId) || CalendarApp.getDefaultCalendar();
  // Look back two weeks so a trip that is under way keeps its name and stays one trip.
  var from = _tpAddDays(ctx.today, -14), to = _tpAddDays(ctx.today, TRIP.lookaheadDays);
  var seen = {}, out = [];
  cal.getEvents(from, to).forEach(function (ev) {
    var title = ev.getTitle() || '';
    if (!/store visit|redbird x |x redbird/i.test(title) || ev.isAllDayEvent()) return;
    var start = ev.getStartTime(), end = ev.getEndTime();
    var raw = title.replace(/^\s*(tentative\s+)?store visit:\s*/i, '').replace(/^redbird x\s*/i, '').replace(/\s*x redbird.*$/i, '');
    var person = (raw.match(/\(([^)]+)\)/) || [])[1] || '';
    var match = _tpMatchAccount(ctx, raw.replace(/\([^)]*\)/g, ' ').replace(/:.*$/, ''), (ev.getLocation() || '') + ' ' + raw);
    var acct = match ? match.acct : null;
    var key = Utilities.formatDate(start, ctx.tz, 'yyyy-MM-dd HH:mm') + '|' + (acct ? acct.name : raw);
    if (seen[key]) return;      // the same meeting entered twice
    seen[key] = true;
    out.push({ start: start, end: end, title: title, person: person, tentative: /^\s*tentative/i.test(title),
      location: ev.getLocation() || '', acct: acct, ambiguous: match ? match.ambiguous : 0,
      label: raw.replace(/\s*\([^)]*\)/g, '').trim(), name: acct ? acct.name : raw.replace(/\s*\([^)]*\)/g, '').trim() });
  });
  out.sort(function (a, b) { return a.start - b.start; });
  return out;
}

// Several licenses share a trade name (5 Uncle Ike's, 3 Zips), so the store is
// picked by name words first, then by words of the event's location found in
// the store's street address or city ("Martin Way", "Lake City", "Lacey").
// Returns { acct, ambiguous } — ambiguous = how many stores tied for first.
function _tpMatchAccount(ctx, text, location) {
  var stop = { the: 1, cannabis: 1, co: 1, company: 1, store: 1, shop: 1, recreational: 1, rec: 1, llc: 1, inc: 1, wa: 1, and: 1, of: 1, visit: 1, tentative: 1 };
  var toks = function (s) { return String(s).toLowerCase().replace(/[^a-z0-9 ]/g, ' ').split(/\s+/).filter(function (t) { return t.length > 1 && !stop[t]; }); };
  var near = function (a, b) { return a === b || (a.length >= 4 && b.length >= 4 && (a.indexOf(b) === 0 || b.indexOf(a) === 0)); };
  var want = toks(text), place = toks(location).filter(function (t) { return t.length >= 4 && want.indexOf(t) < 0; });
  if (!want.length) return null;
  var scored = [];
  ctx.accounts.forEach(function (a) {
    var have = toks(a.name);
    var nameHits = want.filter(function (t) { return have.some(function (h) { return near(t, h); }); }).length;
    if (!nameHits || nameHits / have.length < 0.5) return;
    var where = toks(a.addr + ' ' + a.city);
    var placeHits = place.concat(want).filter(function (t) { return t.length >= 4 && where.some(function (w) { return near(t, w); }); }).length;
    scored.push({ acct: a, score: nameHits * 2 + placeHits });
  });
  if (!scored.length) return null;
  scored.sort(function (x, y) { return y.score - x.score; });
  var ties = scored.filter(function (x) { return x.score === scored[0].score; }).length;
  return { acct: scored[0].acct, ambiguous: ties > 1 ? ties : 0 };
}

// Consecutive meeting days near each other are one trip.
function _tpGroupTrips(ctx, meetings) {
  var days = {};
  meetings.forEach(function (m) {
    var d = Utilities.formatDate(m.start, ctx.tz, 'yyyy-MM-dd');
    (days[d] = days[d] || []).push(m);
  });
  var keys = Object.keys(days).sort(), trips = [], cur = null;
  keys.forEach(function (d) {
    var pt = _tpPoint(ctx, _tpStopAddress(days[d][0]));
    var day = _tpParseDay(d);
    if (cur) {
      var gap = Math.round((day - cur.lastDay) / 86400000);
      var far = pt && cur.lastPt ? _tpKm(pt, cur.lastPt) > TRIP.splitKm : false;
      if (gap > 1 || far) cur = null;
    }
    if (!cur) {
      cur = { id: '', departure: day, days: [], lastDay: day, lastPt: pt };
      trips.push(cur);
    }
    cur.days.push({ date: day, meetings: days[d] });
    cur.lastDay = day; cur.lastPt = pt || cur.lastPt;
  });
  trips.forEach(function (t) {
    var first = null;
    t.days.forEach(function (d) { d.meetings.forEach(function (m) { if (!first && m.acct && m.acct.city) first = m.acct.city; }); });
    t.id = Utilities.formatDate(t.departure, ctx.tz, 'yyyy-MM-dd') + ' ' + (first || 'trip');
  });
  return trips;
}

// ── one trip: meetings + drop-ins ────────────────────────────────────────────
function _tpPlanTrip(ctx, trip, prev, opts) {
  var rows = [], usedStores = {};
  trip.days.forEach(function (d) { d.meetings.forEach(function (m) { usedStores[_tpKey(m.acct, m.name)] = 1; if (m.acct && m.acct.addr) usedStores['addr:' + m.acct.addr.toLowerCase()] = 1; }); });
  var headsUpDue = (opts.forceHeadsUp || ctx.today >= _tpAddDays(trip.departure, -TRIP.headsUpDays)) &&
                   ctx.today < _tpAddDays(trip.departure, -TRIP.freezeDays);   // too late to ask once the plan is frozen
  var depIso = Utilities.formatDate(trip.departure, ctx.tz, 'yyyy-MM-dd');

  trip.days.forEach(function (day, di) {
    var dayIso = Utilities.formatDate(day.date, ctx.tz, 'yyyy-MM-dd');
    var stops = day.meetings.map(function (m) {
      // Override "lic 433474" on a meeting row pins the store when the calendar name matched the wrong license.
      var pin = Object.keys(prev).map(function (k) { return prev[k]; }).filter(function (r) {
        return r['Type'] === 'Meeting' && r['Date'] === dayIso && r['Time'] === Utilities.formatDate(m.start, ctx.tz, 'h:mm a') && /lic\s*\d+/i.test(r['Override'] || '');
      })[0];
      if (pin) { var pa = _tpAcctByLicense(ctx, (pin['Override'].match(/lic\s*(\d+)/i) || [])[1]); if (pa) { m.acct = pa; m.name = pa.name; m.ambiguous = 0; m.pinned = pin; } }
      return { kind: 'Meeting', name: m.name, acct: m.acct, start: m.start, end: m.end, addr: _tpStopAddress(m), ambiguous: m.ambiguous, prev: m.pinned,
        note: (m.tentative ? 'TENTATIVE · ' : '') + 'Calendar: ' + m.label + (m.person ? ' with ' + m.person : '') };
    });
    // Drop-ins already emailed for this day stay fixed; otherwise pick them now.
    var fixed = Object.keys(prev).map(function (k) { return prev[k]; }).filter(function (r) {
      return r['Type'] === 'Drop-in' && r['Date'] === dayIso && (r['Heads-up draft'] || /^add$/i.test(r['Override'] || ''));
    });
    var drops;
    var planDrops = opts.forceHeadsUp || ctx.today >= _tpAddDays(trip.departure, -(TRIP.headsUpDays + 3));
    if (!planDrops) {
      drops = [];
    } else if (fixed.length) {
      drops = fixed.map(function (r) {
        var a = _tpAcctByLicense(ctx, r['License #']) || _tpAcctByName(ctx, r['Store']);
        return { kind: 'Drop-in', name: r['Store'], acct: a, start: _tpTimeOn(day.date, r['Time']), addr: r['Address'], extra: r['Extra drive (min)'], prev: r };
      });
    } else {
      drops = _tpPickDrops(ctx, day, di === 0, stops, usedStores, trip.id);
    }
    drops.forEach(function (x) { usedStores[_tpKey(x.acct, x.name)] = 1; if (x.addr) usedStores['addr:' + String(x.addr).toLowerCase()] = 1; });
    var all = stops.concat(drops).sort(function (a, b) { return a.start - b.start; });
    all.forEach(function (s, i) {
      var p = prev[_tpKey(s.acct, s.name)] || (s.prev || {});
      var contacts = _tpStoreContacts(ctx, s.name);
      var lic = s.acct ? s.acct.license : '';
      var row = {};
      TRIP_PLAN_COLS.forEach(function (c) { row[c] = ''; });
      row['Trip'] = trip.id; row['Departure'] = depIso; row['Date'] = dayIso;
      row['Time'] = Utilities.formatDate(s.start, ctx.tz, 'h:mm a'); row['Stop'] = i + 1;
      row['Store'] = s.name; row['Type'] = s.kind;
      row['Override'] = p['Override'] || ''; row['Notes'] = p['Notes'] || s.note || '';
      row['Contacts'] = contacts.map(function (c) { return c.email; }).join(', ');
      row['Extra drive (min)'] = s.kind === 'Drop-in' ? (s.extra != null ? s.extra : '') : '';
      row['Address'] = s.addr || '';
      row['License #'] = lic;
      row['Quarter units'] = lic ? (ctx.samplesQtr[lic] || 0) : '';
      row['Pack'] = _tpPackText();
      row['Heads-up draft'] = p['Heads-up draft'] || '';
      row['Status'] = s.kind === 'Meeting' ? 'Meeting' : (p['Status'] || (row['Heads-up draft'] ? 'Heads-up drafted' : 'Proposed'));
      if (s.kind === 'Meeting' && !s.acct) row['Status'] = 'Meeting · store not matched';
      else if (s.kind === 'Meeting' && s.ambiguous) row['Status'] = 'Meeting · check store (' + s.ambiguous + ' with this name)';
      rows.push(row);
    });
    // Heads-up email for the day's drop-ins
    var dayDrops = rows.filter(function (r) { return r['Trip'] === trip.id && r['Date'] === dayIso && r['Type'] === 'Drop-in' && !r['Heads-up draft'] && !/^no$/i.test(r['Override']); });
    if (headsUpDue && dayDrops.length && !ctx.outOfTime) {   // never email a half-finished list
      var id = _tpHeadsUpDraft(ctx, trip, day, dayDrops);
      dayDrops.forEach(function (r) { r['Heads-up draft'] = id; r['Status'] = 'Heads-up drafted'; });
    }
  });
  return rows;
}

// Greedy insertion: meetings stay fixed; each drop-in goes in the gap where it
// adds the least driving and still fits the clock.
// Stores already being seen, so a drop-in never repeats another stop.
// license -> [{ day, trip, kind }]: meetings on every trip in the calendar window,
// drop-ins that are locked in on other trips (heads-up sent, Add, or frozen), and
// visits / samples logged to Activity_Log.
function _tpSeenStores(ctx, trips, old) {
  var seen = {};
  var add = function (lic, day, trip, kind) { if (!lic || !day) return; (seen[lic] = seen[lic] || []).push({ day: day, trip: trip, kind: kind }); };
  trips.forEach(function (t) { t.days.forEach(function (d) { d.meetings.forEach(function (m) { if (m.acct) add(m.acct.license, d.date, t.id, 'meeting'); }); }); });
  Object.keys(old.byTrip).forEach(function (id) {
    var rs = old.byTrip[id];
    var frozen = Object.keys(rs).some(function (k) { return rs[k]['Frozen']; });
    Object.keys(rs).forEach(function (k) {
      var r = rs[k];
      if (r['Type'] !== 'Drop-in' || /^(no|skip)$/i.test(r['Override'] || '')) return;
      if (frozen || r['Heads-up draft'] || /^(yes|add)$/i.test(r['Override'] || '')) add(String(r['License #'] || '').trim(), _tpParseDay(r['Date']), id, 'drop-in');
    });
  });
  var packs = _tpPacksOut(ctx);
  Object.keys(packs).forEach(function (lic) { packs[lic].forEach(function (p) { add(lic, p.day, p.trip, 'sample'); }); });
  var licByName = {};
  ctx.accounts.forEach(function (a) { if (a.license) licByName[a.name.toLowerCase()] = a.license; });
  ctx.log.forEach(function (e) {
    if (e.type !== 'visit' && e.type !== 'sample') return;
    add(licByName[e.account], _tpParseDay(String(e.d).slice(0, 10)), '', e.type);
  });
  return seen;
}
// True when this store is a meeting on any other trip, or was / will be seen within
// TRIP.repeatDays of this day on another trip or in the activity log.
function _tpSeenNear(ctx, lic, day, tripId) {
  return (ctx.seen && ctx.seen[lic] || []).some(function (s) {
    if (s.trip && s.trip === tripId) return false;                   // this trip's own stops are handled by `used`
    if (s.kind === 'meeting') return true;
    return Math.abs(Math.round((day - s.day) / 86400000)) <= TRIP.repeatDays;
  });
}

function _tpPickDrops(ctx, day, firstDay, meetings, used, tripId) {
  var start = _tpTimeOn(day.date, firstDay ? TRIP.firstDayLeave : TRIP.dayStart);
  var endOfDay = _tpTimeOn(day.date, TRIP.dayEnd);
  var origin = firstDay ? TRIP.home : (meetings[0] ? meetings[0].addr : TRIP.home);
  var seq = [{ addr: origin, end: start, anchor: true }].concat(meetings.map(function (m) { return { addr: m.addr, start: m.start, end: m.end }; }));
  seq.push({ addr: null, start: endOfDay, open: true });

  var mPts = meetings.map(function (m) { return _tpPoint(ctx, m.addr); }).filter(Boolean);
  if (!mPts.length) return [];
  var cands = ctx.accounts.filter(function (a) {
    if (!a.addr || used[_tpKey(a, a.name)] || used['addr:' + a.addr.toLowerCase()]) return false;
    if (!_tpStoreContacts(ctx, a.name).length) return false;                       // no good email = no way to get a yes
    if (a.license && _tpSeenNear(ctx, a.license, day.date, tripId)) return false;  // no repeat of a meeting or a recent stop
    if (a.license && (ctx.samplesQtr[a.license] || 0) + _tpPackUnits() > TRIP.quarterCap) return false;
    a._sales = ctx.storeSales[a.license] || 0;
    if (a._sales < TRIP.minStoreSales) return false;                               // biggest stores only; no data = skip
    var pt = _tpPoint(ctx, a.addr); if (!pt) return false;
    a._km = Math.min.apply(null, mPts.map(function (q) { return _tpKm(pt, q); }));
    return a._km <= TRIP.searchKm;
  }).sort(function (x, y) { return y._sales - x._sales; }).slice(0, 15);         // the 15 biggest stores in range

  var picked = [];
  while (picked.length < TRIP.maxDropsPerDay) {
    var best = null;
    cands.forEach(function (a) {
      if (a._done) return;
      for (var i = 0; i < seq.length - 1; i++) {
        var p = seq[i], q = seq[i + 1];
        if (!p.addr) continue;
        // Cheap straight-line check first, so Google Maps is only asked about plausible gaps
        var pp = _tpPoint(ctx, p.addr), ap = _tpPoint(ctx, a.addr);
        if (pp && ap && _tpKm(pp, ap) * 60 / 100 > TRIP.maxExtraDrive + 60) continue;
        var toC = _tpDrive(ctx, p.addr, a.addr); if (toC == null) continue;
        var arrive = new Date(p.end.getTime() + toC * 60000);
        var leave = new Date(arrive.getTime() + TRIP.dropMinutes * 60000);
        var extra;
        if (q.open || !q.addr) {
          if (leave > q.start) continue;
          extra = toC;
        } else {
          var cToQ = _tpDrive(ctx, a.addr, q.addr), pToQ = _tpDrive(ctx, p.addr, q.addr);
          if (cToQ == null || pToQ == null) continue;
          if (new Date(leave.getTime() + cToQ * 60000) > q.start) continue;
          extra = toC + cToQ - pToQ;
        }
        if (extra > TRIP.maxExtraDrive) continue;
        // Biggest store first; drive time only has to fit (<= maxExtraDrive). Ties: less driving.
        var score = -a._sales + Math.max(0, extra);
        if (!best || score < best.score) best = { a: a, i: i, arrive: arrive, leave: leave, extra: Math.max(0, Math.round(extra)), score: score };
      }
    });
    if (!best) break;
    best.a._done = true;
    cands.forEach(function (c) { if (c.addr === best.a.addr) c._done = true; });   // same storefront under two licenses
    var stop = { kind: 'Drop-in', name: best.a.name, acct: best.a, start: best.arrive, end: best.leave, addr: best.a.addr, extra: best.extra,
      note: 'Store sales $' + Math.round(best.a._sales).toLocaleString('en-US') + '/mo' + (ctx.joints12[best.a.license] ? '' : ' · not buying Redbird pre-rolls (12 mo)') };
    seq.splice(best.i + 1, 0, { addr: stop.addr, start: stop.start, end: stop.end });
    picked.push(stop);
  }
  return picked;
}

// ── heads-up drafts (CRM hopper, never sent from here) ──────────────────────
function _tpHeadsUpSubject(ctx, day, city) {
  return "I'll be in " + city + ' ' + Utilities.formatDate(day.date, ctx.tz, 'EEE M/d') + ' with fresh samples';
}
function _tpHeadsUpDraft(ctx, trip, day, dayRows) {
  var cities = {};
  dayRows.forEach(function (r) { var a = _tpAcctByName(ctx, r['Store']); if (a && a.city) cities[a.city] = (cities[a.city] || 0) + 1; });
  var city = Object.keys(cities).sort(function (a, b) { return cities[b] - cities[a]; })[0] || 'your area';
  var subject = _tpHeadsUpSubject(ctx, day, city);
  var when = Utilities.formatDate(day.date, ctx.tz, 'EEEE, MMMM d');
  var body = 'Hi {name},\n\n' +
    "I'll be visiting stores around " + city + ' on ' + when + ' and will have trade samples of our freshest product with me: a 1g pre-roll and a .5g 2pk of two strains, plus an eighth (3.5g) of two flower strains.\n\n' +
    'Would you like me to drop a set off at {account} that day? Just reply yes and I\'ll bring them by. If someone else at the store should get them, let me know who.\n\n' +
    'Thanks,\nJosh Ruhlman\nRedbird Cannabis';
  var recipients = [];
  dayRows.forEach(function (r) {
    _tpStoreContacts(ctx, r['Store']).forEach(function (c) { recipients.push({ name: c.first || '', email: c.email, account: r['Store'] }); });
  });
  if (!recipients.length || typeof addEmailDraft !== 'function') return '';
  return addEmailDraft({ source: TRIP.draftSource, subject: subject, body: body, audience: 'custom', recipients: recipients, style: 'plain',
    notes: 'Trip ' + trip.id + ' · ' + dayRows.length + ' drop-in stores on ' + when + '. Replies are read automatically; only stores that say yes get samples.' });
}

// ── replies → Yes / No / Check reply ─────────────────────────────────────────
function _tpUpdateReplies(ctx, rows) {
  var YES = /\b(yes|yep|yeah|yea|sure|absolutely|definitely|please do|please bring|sounds good|that works|would love|we'd love|love to|count us in|bring them|drop (them|it|some) off)\b/i;
  var NO = /\b(no thanks|no thank you|not interested|pass on|we('re| are) good|don't need|do not need|no samples|not at this time|no,)\b/i;
  rows.forEach(function (r) {
    if (r['Type'] !== 'Drop-in' || !r['Heads-up draft'] || r['Frozen']) return;
    var store = String(r['Store']).toLowerCase();
    var replies = ctx.log.filter(function (e) {
      return e.account === store && /^email received from/i.test(e.notes) && /with fresh (pre-roll )?samples/i.test(e.notes);
    });
    var sent = ctx.log.some(function (e) { return e.account === store && /with fresh (pre-roll )?samples/i.test(e.notes) && !/^email received from/i.test(e.notes); });
    if (!replies.length) { r['Status'] = sent ? 'Heads-up sent · no reply' : 'Heads-up drafted'; return; }
    var text = replies.map(function (e) { return (e.notes.match(/"([\s\S]*)"/) || [])[1] || ''; }).join(' ');
    r['Status'] = NO.test(text) ? 'No' : YES.test(text) ? 'Yes' : 'Replied · check';
  });
}
function _tpGetsSamples(r) {
  var o = String(r['Override'] || '').toLowerCase();
  if (/^(no|skip)/.test(o)) return false;
  if (r['Type'] === 'Meeting') return r['Status'] === 'Meeting' || /^(yes|add|lic)/.test(o);
  return /^(yes|add)/.test(o) || r['Status'] === 'Yes';
}

// ── freeze: strains, pick list, Cultivera rows ──────────────────────────────
function _tpFreezeDue(ctx, rows) {
  var trips = {};
  rows.forEach(function (r) { (trips[r['Trip']] = trips[r['Trip']] || []).push(r); });
  Object.keys(trips).forEach(function (id) {
    var tr = trips[id];
    if (tr.some(function (r) { return r['Frozen']; })) return;
    var dep = _tpParseDay(tr[0]['Departure']);
    if (!dep || ctx.today < _tpAddDays(dep, -TRIP.freezeDays)) return;
    // A store that already has a sample pack going out within TRIP.repeatDays (another trip, or a
    // 20-day sample order) gets no second pack: the visit still happens.
    var packs = _tpPacksOut(ctx);
    var stops = tr.filter(function (r) {
      if (!_tpGetsSamples(r)) return false;
      var day = _tpParseDay(r['Date']), lic = String(r['License #'] || '').trim();
      var near = (packs[lic] || []).filter(function (p) { return p.trip !== id && Math.abs(Math.round((day - p.day) / 86400000)) <= TRIP.repeatDays; })[0];
      if (near) { r['Notes'] = (r['Notes'] ? r['Notes'] + ' · ' : '') + 'no sample pack: one goes out ' + Utilities.formatDate(near.day, ctx.tz, 'M/d') + ' (' + near.from + ')'; return false; }
      return true;
    });
    var pack = _tpPickPack(ctx, stops.length);
    var stamp = Utilities.formatDate(new Date(), ctx.tz, 'yyyy-MM-dd HH:mm');
    tr.forEach(function (r) {
      r['Frozen'] = stamp;
      if (r['Type'] === 'Drop-in' && !_tpGetsSamples(r) && !/^(no|skip)/i.test(r['Override'] || '')) {
        r['Status'] = r['Status'] === 'No' ? 'No' : 'Dropped · no yes by cutoff';
      }
    });
    _tpWritePickList(ctx, id, stops, pack);
    _tpEmailPickList(ctx, id, stops, pack, tr);
  });
}

// Sample packs already planned or sent, by license: trip pick lists and 20-day sample orders.
function _tpPacksOut(ctx) {
  var out = {};
  var add = function (lic, day, trip, from) { lic = String(lic || '').trim(); if (lic && day) (out[lic] = out[lic] || []).push({ day: day, trip: trip, from: from }); };
  _tpReadTab(ctx.ss, TRIP_PICK_TAB).forEach(function (r) {
    if (/error/i.test(r['Cultivera'] || '')) return;
    add(r['License #'], _tpParseDay(r['Stop date']), r['Trip'], 'trip ' + r['Trip']);
  });
  _tpReadTab(ctx.ss, SAMPLE_ORDERS_TAB).forEach(function (r) {
    if (/error/i.test(r['Status'] || '')) return;
    add(r['License #'], _tpParseDay(r['Estimated delivery']), '', '20-day sample order');
  });
  return out;
}

// The freshest strains: newest harvest week on Processing 2.0 that has BOTH
// pack sizes in a sellable room with enough units for every stop.
function _tpPickStrains(ctx, needEach) {
  var inv = _tpInventory(ctx.ss), harvest = _tpHarvestDates();
  var byStrain = {};
  inv.forEach(function (x) {
    var s = byStrain[x.strainKey] || (byStrain[x.strainKey] = { strain: x.strain, sizes: {} });
    (s.sizes[x.size] = s.sizes[x.size] || []).push(x);
  });
  var ok = Object.keys(byStrain).map(function (k) {
    var s = byStrain[k], lots = {}, oldestPick = null, good = true;
    TRIP.packSizes.forEach(function (size) {
      var list = (s.sizes[size] || []).filter(function (x) { return x.units >= needEach; }).sort(function (a, b) { return b.batch - a.batch; });
      if (!list.length) { good = false; return; }
      lots[size] = list[0];
      if (!oldestPick || list[0].batch < oldestPick) oldestPick = list[0].batch;
    });
    // Freshness = when the joints going out were made (the older of the two sizes),
    // then the strain's newest harvest week as a tie-break.
    return good ? { strain: s.strain, key: k, lots: lots, harvest: harvest[k] || null, batch: oldestPick } : null;
  }).filter(Boolean);
  ok.sort(function (a, b) {
    if ((b.batch || 0) - (a.batch || 0)) return (b.batch || 0) - (a.batch || 0);
    var ha = a.harvest ? a.harvest.getTime() : 0, hb = b.harvest ? b.harvest.getTime() : 0;
    return hb - ha;
  });
  return ok.slice(0, TRIP.strains);
}

// ── the sample pack ─────────────────────────────────────────────────────────
// One pack = 1 unit of each pre-roll size for TRIP.strains strains, plus one
// 3.5g of each of TRIP.flowerStrains flower strains (6 units).
function _tpPackUnits() { return TRIP.strains * TRIP.packSizes.length + TRIP.flowerStrains; }
function _tpPackText() {
  return _tpPackUnits() + ' units (' + TRIP.strains + ' strains × ' + TRIP.packSizes.join(' + ') + '; ' +
    TRIP.flowerStrains + ' strains × ' + TRIP.flowerSize + ')';
}
// The pack for needEach stores, as one line per product (the Cultivera cart lines).
function _tpPickPack(ctx, needEach) {
  var joints = _tpPickStrains(ctx, needEach);
  var flower = _tpPickFlower(ctx, needEach, joints);
  var lines = [];
  joints.forEach(function (p) {
    TRIP.packSizes.forEach(function (size) {
      var lot = p.lots[size];
      lines.push({ strain: p.strain, size: size, product: lot.product, barcode: lot.barcode, batch: lot.batch, units: lot.units, harvest: p.harvest });
    });
  });
  flower.forEach(function (f) {
    lines.push({ strain: f.strain, size: TRIP.flowerSize, product: f.product, barcode: f.barcode, batch: f.batch, units: f.units, harvest: f.harvest });
  });
  return { joints: joints, flower: flower, lines: lines, short: joints.length < TRIP.strains || flower.length < TRIP.flowerStrains };
}
// Freshest 3.5g flower: newest packaged batch with enough units for every store.
// On a tie, a strain that is also in the pre-roll picks goes first, then the bigger lot.
function _tpPickFlower(ctx, needEach, joints) {
  var harvest = _tpHarvestDates(), same = {}, best = {};
  joints.forEach(function (p) { same[p.key] = 1; });
  _tpReadTab(ctx.ss, 'Inventory').forEach(function (r) {
    var product = String(r['Product'] || '').trim();
    if (!TRIP.flowerProduct.test(product) || TRIP.sellableRooms.indexOf(String(r['Room']).trim()) < 0) return;
    var units = parseInt(String(r['Units For Sale']).replace(/,/g, ''), 10) || 0;
    if (units < needEach) return;
    var strain = product.replace(TRIP.flowerProduct, '').trim(), key = _tpStrainKey(strain);
    var batch = new Date(String(r['Batch Date']).split(' ')[0]);
    var cur = best[key];
    if (!cur || batch > cur.batch || (batch.getTime() === cur.batch.getTime() && units > cur.units)) {
      best[key] = { strain: strain, key: key, product: product, barcode: r['Barcode'], units: units, batch: batch, harvest: harvest[key] || null };
    }
  });
  return Object.keys(best).map(function (k) { return best[k]; }).sort(function (a, b) {
    var d = b.batch - a.batch; if (d) return d;
    var t = (same[b.key] ? 1 : 0) - (same[a.key] ? 1 : 0); if (t) return t;
    return b.units - a.units;
  }).slice(0, TRIP.flowerStrains);
}

var TRIP_PICK_COLS = ['Trip', 'Stop date', 'Stop', 'Store', 'License #', 'Strain', 'Size', 'Product', 'Barcode', 'Units',
  'Harvest week', 'Driver', 'Vehicle', 'Cultivera', 'Cultivera order #', 'Notes'];
// "Cultivera" = To submit → the server job (vm/sample-submitter.js) submits one trade-sample
// order per stop, est. delivery = the stop date, sublots one line so it shows as Partially
// Sublotted for fulfillment, then writes "Submitted" + the order #.
function _tpWritePickList(ctx, tripId, stops, pack) {
  var sh = ctx.ss.getSheetByName(TRIP_PICK_TAB) || ctx.ss.insertSheet(TRIP_PICK_TAB);
  if (sh.getLastRow() === 0) { sh.appendRow(TRIP_PICK_COLS); sh.setFrozenRows(1); }
  var out = [];
  stops.forEach(function (r) {
    pack.lines.forEach(function (l) {
      out.push([tripId, r['Date'], r['Stop'], r['Store'], r['License #'], l.strain, l.size, l.product, l.barcode, 1,
        l.harvest ? Utilities.formatDate(l.harvest, ctx.tz, 'yyyy-MM-dd') : '', TRIP.driver, TRIP.vehicle,
        r['License #'] ? 'To submit' : 'No license on file', '', '']);
    });
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, TRIP_PICK_COLS.length).setValues(out);
}

function _tpEmailPickList(ctx, tripId, stops, pack, tripRows) {
  var lines = [];
  lines.push('Trip ' + tripId + ' is set. ' + stops.length + ' stores get trade samples (' + _tpPackText() + ' each).');
  lines.push('');
  if (pack.joints.length < TRIP.strains) lines.push('WARNING: only ' + pack.joints.length + ' pre-roll strain(s) have both sizes in stock for every stop.');
  if (pack.flower.length < TRIP.flowerStrains) lines.push('WARNING: only ' + pack.flower.length + ' flower strain(s) have enough 3.5g in stock for every stop.');
  lines.push('PRODUCT');
  pack.lines.forEach(function (l) {
    lines.push('- ' + l.product + ' · lot ' + l.barcode + ' (made ' + Utilities.formatDate(l.batch, ctx.tz, 'M/d') + ', ' + l.units + ' on hand) · pull ' + stops.length);
  });
  lines.push('');
  lines.push('Label every unit "TRADE SAMPLE – NOT FOR RESALE OR DONATION".');
  lines.push('The server job submits one trade-sample order per stop in Cultivera (est. delivery = the stop date) and sublots one line, so each shows as Partially Sublotted on the Fulfillment board.');
  lines.push('');
  lines.push('STOPS');
  stops.forEach(function (r) { lines.push('- ' + r['Date'] + ' ' + r['Time'] + ' · ' + r['Store'] + ' (' + r['Type'] + ')' + (r['License #'] ? ' · lic ' + r['License #'] : ' · NO LICENSE ON FILE')); });
  var fix = tripRows.filter(function (r) { return r['Type'] === 'Meeting' && !_tpGetsSamples(r); });
  if (fix.length) {
    lines.push('');
    lines.push('MEETINGS LEFT OFF: pick the store, then type "lic 123456" in Override on the Trip Plan tab');
    fix.forEach(function (r) { lines.push('- ' + r['Date'] + ' ' + r['Time'] + ' ' + r['Store'] + ': ' + r['Status'] + ' (' + r['Notes'] + ')'); });
  }
  var dropped = tripRows.filter(function (r) { return r['Type'] === 'Drop-in' && !_tpGetsSamples(r); });
  if (dropped.length) {
    lines.push('');
    lines.push('NOT ON THE MANIFEST (no yes by the cutoff, or marked No/Skip)');
    dropped.forEach(function (r) { lines.push('- ' + r['Store'] + ': ' + r['Status']); });
  }
  lines.push('');
  lines.push('Driver ' + TRIP.driver + ', vehicle ' + TRIP.vehicle + '. Samples go on their own manifest, separate from any sale product.');
  lines.push('Full list: the "' + TRIP_PICK_TAB + '" tab on CRM Master.');
  MailApp.sendEmail(TRIP.notifyEmail, 'Trip samples set: ' + tripId, lines.join('\n'));
}

// ── on the day: log the samples to each store ───────────────────────────────
function _tpLogDelivered(ctx, rows) {
  var sheet = getActivityLogSheet(), now = new Date();
  var pick = {};
  _tpReadTab(ctx.ss, TRIP_PICK_TAB).forEach(function (p) {
    var k = p['Trip'] + '|' + (p['License #'] || String(p['Store']).toLowerCase());
    (pick[k] = pick[k] || []).push(p['Strain'] + ' ' + p['Size']);
  });
  rows.forEach(function (r) {
    if (!r['Frozen'] || r['Logged'] || !_tpGetsSamples(r)) return;
    var day = _tpParseDay(r['Date']);
    if (!day || ctx.today < day) return;
    var items = pick[r['Trip'] + '|' + (r['License #'] || String(r['Store']).toLowerCase())] || [];
    sheet.appendRow([Utilities.formatDate(now, ctx.tz, 'yyyy-MM-dd H:mm:ss'), r['Store'], 'sample',
      'Trade samples ' + (r['Type'] === 'Meeting' ? 'at meeting' : 'drop-in') + ': ' + (items.join(', ') || _tpPackText()) + ' · trip ' + r['Trip'],
      'Trip planner', r['Date']]);
    r['Logged'] = Utilities.formatDate(now, ctx.tz, 'yyyy-MM-dd');
  });
}

// ── data readers ─────────────────────────────────────────────────────────────
// Big tabs (OrdersLog) are read once per run: several steps need them.
var _tpTabCache = {};
function _tpReadTab(ss, name) {
  if (name === 'OrdersLog' && _tpTabCache[name]) return _tpTabCache[name];
  var rows = _tpReadTabRaw(ss, name);
  if (name === 'OrdersLog') _tpTabCache[name] = rows;
  return rows;
}
function _tpReadTabRaw(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getDataRange().getDisplayValues(), h = v[0].map(function (x) { return String(x).trim(); });
  return v.slice(1).map(function (row) { var o = {}; h.forEach(function (k, i) { if (k && o[k] === undefined) o[k] = row[i]; }); return o; });
}
function _tpAccounts(ss) {
  return _tpReadTab(ss, 'CRM Accounts').map(function (r) {
    var addr = [r['Address'], r['City'], (r['State'] || 'WA') + ' ' + (/^\d{5}/.test(r['Zip'] || '') ? r['Zip'] : '')].filter(function (x) { return String(x || '').trim(); }).join(', ');
    return { name: String(r['Trade Name'] || '').trim(), license: String(r['License #'] || '').trim(), city: String(r['City'] || '').trim(),
      county: r['County'] || '', addr: r['Address'] ? addr : '' };
  }).filter(function (a) { return a.name; });
}
// Average monthly retail sales per license (RetailerSales tab: latest year with data).
function _tpStoreSales(ss) {
  var out = {};
  _tpReadTab(ss, 'RetailerSales').forEach(function (r) {
    var v = parseFloat(String(r['AvgMonthly 2026'] || '').replace(/[$,]/g, '')) || parseFloat(String(r['AvgMonthly 2025'] || '').replace(/[$,]/g, '')) || 0;
    var lic = String(r['License'] || '').trim();
    if (lic) out[lic] = Math.max(out[lic] || 0, v);
  });
  return out;
}
function _tpAcctByLicense(ctx, lic) {
  lic = String(lic || '').trim(); if (!lic) return null;
  for (var i = 0; i < ctx.accounts.length; i++) if (ctx.accounts[i].license === lic) return ctx.accounts[i];
  return null;
}
function _tpAcctByName(ctx, name) {
  var k = String(name || '').toLowerCase();
  for (var i = 0; i < ctx.accounts.length; i++) if (ctx.accounts[i].name.toLowerCase() === k) return ctx.accounts[i];
  return null;
}
function _tpContacts(ss) {
  var by = {};
  _tpReadTab(ss, 'Contacts').forEach(function (r) {
    var store = String(r['Trade Name'] || '').trim().toLowerCase();
    String(r['Email'] || '').split(/[,;\s]+/).forEach(function (e) {
      e = e.trim().toLowerCase();
      if (!store || !/@/.test(e)) return;
      (by[store] = by[store] || []).push({ email: e, first: String(r['First Name'] || '').trim(), title: String(r['Title'] || '') });
    });
  });
  return by;
}
// Up to two good addresses for a store, buyers first.
function _tpStoreContacts(ctx, name) {
  var list = (ctx.contacts[String(name || '').toLowerCase()] || []).filter(function (c) { return !ctx.bounced[c.email]; });
  list.sort(function (a, b) { return (/buy|purchas|inventory|order/i.test(b.title) ? 1 : 0) - (/buy|purchas|inventory|order/i.test(a.title) ? 1 : 0); });
  var seen = {};
  return list.filter(function (c) { if (seen[c.email]) return false; seen[c.email] = 1; return true; }).slice(0, 2);
}
function _tpLog(ss) {
  var sh = getActivityLogSheet();
  if (!sh || sh.getLastRow() < 2) return [];
  var first = Math.max(2, sh.getLastRow() - 6000);
  var v = sh.getRange(first, 1, sh.getLastRow() - first + 1, 4).getValues();
  return v.map(function (r) { return { d: r[0], account: String(r[1] || '').trim().toLowerCase(), type: String(r[2] || '').trim().toLowerCase(), notes: String(r[3] || '') }; });
}
function _tpBounced(log) {
  var st = {};
  log.forEach(function (e) {
    if (e.type !== 'bounce' && e.type !== 'bounce-fixed') return;
    var m = e.notes.toLowerCase().match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/g) || [];
    if (e.type === 'bounce') m = m.slice(0, 1);
    m.forEach(function (a) { st[a] = e.type === 'bounce'; });   // log is in time order: the last word wins
  });
  return st;
}
// Trade-sample units already sent this calendar quarter, by license.
function _tpQuarterSamples(ss, today) {
  var q0 = new Date(today.getFullYear(), Math.floor(today.getMonth() / 3) * 3, 1), out = {};
  _tpReadTab(ss, 'OrdersLog').forEach(function (r) {
    if (!/^(true|yes|y|1|sample)/i.test(String(r['Sample'] || ''))) return;
    var d = _tpParseDay(r['Submitted Date']); if (!d || d < q0) return;
    var lic = String(r['License #'] || '').trim(); if (!lic) return;
    out[lic] = (out[lic] || 0) + (parseFloat(String(r['Units']).replace(/,/g, '')) || 0);
  });
  return out;
}
// Licenses that bought Redbird joints (non-sample) in the last 12 months.
function _tpJointBuyers(ss, today) {
  var cut = _tpAddDays(today, -365), out = {};
  _tpReadTab(ss, 'OrdersLog').forEach(function (r) {
    if (r['Product Line'] !== 'Joints' || /^(true|yes|y|1)/i.test(String(r['Sample'] || ''))) return;
    var d = _tpParseDay(r['Submitted Date']); if (!d || d < cut) return;
    var lic = String(r['License #'] || '').trim(); if (lic) out[lic] = true;
  });
  return out;
}
function _tpStrainKey(s) {
  var k = String(s || '').toLowerCase().replace(/\s+\d+$/, '').trim();       // "Chemnesia 3" -> chemnesia
  if (TRIP.renames[k]) k = TRIP.renames[k].toLowerCase();
  return k.replace(/[^a-z0-9]/g, '');
}
function _tpInventory(ss) {
  return _tpReadTab(ss, 'Inventory').filter(function (r) {
    return r['Product-Line'] === 'Joints' && TRIP.packSizes.indexOf(r['Sub-Product-Line']) >= 0 && TRIP.sellableRooms.indexOf(String(r['Room']).trim()) >= 0;
  }).map(function (r) {
    var strain = String(r['Product'] || '').replace(/^.*Preroll\s*-\s*/i, '').trim();
    return { strain: strain, strainKey: _tpStrainKey(strain), size: r['Sub-Product-Line'], product: r['Product'], barcode: r['Barcode'],
      units: parseInt(String(r['Units For Sale']).replace(/,/g, ''), 10) || 0, batch: new Date(String(r['Batch Date']).split(' ')[0]) };
  });
}
// Newest harvest week per strain from Processing 2.0 → Summary (harvests past drying).
// Closed harvests count too: their joints can still be on the shelf.
function _tpHarvestDates() {
  var sh = SpreadsheetApp.openById(MARKET_PROCESSING_ID).getSheetByName(MARKET_PROCESSING_TAB);
  var values = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 12)).getDisplayValues();
  var h = _mktHeader(values, ['Week Of', 'Strain', 'Status']), out = {};
  if (!h) return out;
  for (var r = h.row + 1; r < values.length; r++) {
    var status = String(values[r][h.col['Status']] || '');
    if (/drying|bucking/i.test(status)) continue;          // nothing packaged from it yet
    var weekOf = _mktDate(values[r][h.col['Week Of']]), k = _tpStrainKey(values[r][h.col['Strain']]);
    if (!weekOf || !k) continue;
    if (!out[k] || weekOf > out[k]) out[k] = weekOf;
  }
  return out;
}

// ── plan tab ─────────────────────────────────────────────────────────────────
function _tpReadPlan(ss) {
  var byTrip = {};
  _tpReadTab(ss, TRIP_PLAN_TAB).forEach(function (r) {
    if (!r['Trip']) return;
    (byTrip[r['Trip']] = byTrip[r['Trip']] || {})[_tpRowKey(r)] = r;
  });
  return { byTrip: byTrip };
}
function _tpWritePlan(ss, rows) {
  var sh = ss.getSheetByName(TRIP_PLAN_TAB) || ss.insertSheet(TRIP_PLAN_TAB);
  rows.sort(function (a, b) { return (a['Departure'] + a['Date'] + _tpPad(a['Stop'])).localeCompare(b['Departure'] + b['Date'] + _tpPad(b['Stop'])); });
  var out = [TRIP_PLAN_COLS].concat(rows.map(function (r) { return TRIP_PLAN_COLS.map(function (c) { return r[c] == null ? '' : r[c]; }); }));
  sh.clearContents();
  sh.getRange(1, 1, out.length, TRIP_PLAN_COLS.length).setValues(out);
  sh.setFrozenRows(1);
}
// One store = one license (several stores share a trade name, e.g. Have A Heart).
function _tpKey(acct, name) { return acct && acct.license ? 'lic:' + acct.license : 'name:' + String(name || '').toLowerCase(); }
function _tpRowKey(r) { return r['License #'] ? 'lic:' + r['License #'] : 'name:' + String(r['Store']).toLowerCase(); }
function _tpPad(n) { return ('000' + n).slice(-3); }

// ── geo + drive-time caches (Google Maps, cached on the sheet forever) ──────
function _tpCacheTab(ss, name, cols) {
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); sh.hideSheet(); }
  var map = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, cols.length).getValues().forEach(function (r) {
    map[cols.length === 3 && name === TRIP_DRIVE_TAB ? r[0] + '|' + r[1] : r[0]] = r;
  });
  return { sheet: sh, map: map, add: [] };
}
function _tpFlushCaches(ctx) {
  [ctx.geo, ctx.drive].forEach(function (c) {
    if (c.add.length) c.sheet.getRange(c.sheet.getLastRow() + 1, 1, c.add.length, c.add[0].length).setValues(c.add);
  });
}
function _tpStopAddress(m) {
  if (m.acct && m.acct.addr) return m.acct.addr;
  return m.location || '';
}
function _tpPoint(ctx, addr) {
  if (!addr) return null;
  var hit = ctx.geo.map[addr];
  if (hit) return hit[1] === '' ? null : { lat: +hit[1], lng: +hit[2] };
  var lat = '', lng = '';
  if (Date.now() - ctx.started > 4 * 60 * 1000) { ctx.outOfTime = true; return null; }
  try {
    var r = Maps.newGeocoder().setRegion('us').geocode(addr);
    if (r.status === 'OK' && r.results.length) { lat = r.results[0].geometry.location.lat; lng = r.results[0].geometry.location.lng; }
  } catch (e) { return null; }       // quota or network: try again next run, do not cache
  var row = [addr, lat, lng];
  ctx.geo.map[addr] = row; ctx.geo.add.push(row);
  return lat === '' ? null : { lat: +lat, lng: +lng };
}
function _tpDrive(ctx, from, to) {
  if (!from || !to) return null;
  if (from === to) return 0;
  var key = from + '|' + to, hit = ctx.drive.map[key];
  if (hit) return hit[2] === '' ? null : +hit[2];
  // Apps Script stops a run at 6 minutes. Leave room to save; the next hourly run
  // picks up where this one stopped, with everything looked up so far cached.
  if (Date.now() - ctx.started > 4 * 60 * 1000) { ctx.outOfTime = true; return null; }
  var min = '';
  try {
    var d = Maps.newDirectionFinder().setOrigin(from).setDestination(to).setMode(Maps.DirectionFinder.Mode.DRIVING).getDirections();
    if (d.status === 'OK' && d.routes.length) min = Math.round(d.routes[0].legs[0].duration.value / 60);
  } catch (e) { return null; }
  var row = [from, to, min];
  ctx.drive.map[key] = row; ctx.drive.add.push(row);
  return min === '' ? null : min;
}
function _tpKm(a, b) {
  var R = 6371, r = Math.PI / 180, dLat = (b.lat - a.lat) * r, dLng = (b.lng - a.lng) * r;
  var x = Math.sin(dLat / 2) * Math.sin(dLat / 2) + Math.cos(a.lat * r) * Math.cos(b.lat * r) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.sqrt(x));
}

// ── dates ────────────────────────────────────────────────────────────────────
function _tpDay(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function _tpAddDays(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function _tpParseDay(v) {
  if (v instanceof Date) return isNaN(v) ? null : _tpDay(v);
  var s = String(v || '').trim(), m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) return new Date(m[3].length === 2 ? 2000 + +m[3] : +m[3], +m[1] - 1, +m[2]);
  return null;
}
function _tpTimeOn(day, hhmm) {
  var m = String(hhmm || '').match(/(\d{1,2}):(\d{2})\s*([ap]m)?/i);
  if (!m) return new Date(day.getTime());
  var h = +m[1]; if (m[3]) { if (/pm/i.test(m[3]) && h < 12) h += 12; if (/am/i.test(m[3]) && h === 12) h = 0; }
  return new Date(day.getFullYear(), day.getMonth(), day.getDate(), h, +m[2]);
}

// ══════════════════════════════════════════════════════════════════════════════
// 20-DAY SAMPLE ORDERS — runs inside runTripPlanner (hourly)
//
// A store gets one trade-sample order when its newest paid (non-sample) order
// is Invoiced, was released 20+ days ago, nothing newer is in the system, and
// the store has a sample protocol on file (Work Queue → Maintenance). The order
// carries the trip pack (2 pre-roll strains in both sizes + 3.5g of 2 flower
// strains) and an estimated delivery date; it is SUBMITTED in Cultivera but not
// manifested. Delivery: TRIP.transporter (Terpene Transit).
//
// Writes rows to the "Sample Orders" tab with Status "To submit". The server job
// (vm/sample-submitter.js) submits them, fills in the Cultivera order # and sets
// Status "Submitted".
// Only orders released within the last SAMPLE_REORDER.lookbackDays count.
// ══════════════════════════════════════════════════════════════════════════════
var SAMPLE_REORDER = {
  afterDays:    20,
  lookbackDays: 60,
  leadDays:     7,      // estimated delivery = the day the row is made + this
  refuse:       /\b(no samples?|not? accept|don'?t (want|take|accept)|do not (want|take|accept)|no trade samples?)\b/i
};
var SAMPLE_ORDERS_TAB = 'Sample Orders';
var SAMPLE_ORDERS_COLS = ['Created', 'Store', 'License #', 'Trigger order', 'Released', 'Days since', 'Sample protocol',
  'Strain', 'Size', 'Product', 'Barcode', 'Units', 'Estimated delivery', 'Transporter', 'Status', 'Cultivera order #', 'Notes'];

function runSampleReorders(ctx) {
  var today = ctx.today;
  var sh = ctx.ss.getSheetByName(SAMPLE_ORDERS_TAB);
  if (!sh) sh = ctx.ss.insertSheet(SAMPLE_ORDERS_TAB);
  if (sh.getLastRow() === 0) { sh.appendRow(SAMPLE_ORDERS_COLS); sh.setFrozenRows(1); }
  var done = {};
  _tpReadTab(ctx.ss, SAMPLE_ORDERS_TAB).forEach(function (r) { done[r['License #'] + '|' + r['Trigger order']] = true; });

  // The day each order was released, from the "Order Releases" tab the VM job keeps from
  // Cultivera (OrdersLog has no release date). The 20-day clock runs from the release, never
  // from the estimated delivery date; an order with no release on file is not counted yet.
  var releasedOn = {};
  _tpReadTab(ctx.ss, 'Order Releases').forEach(function (r) {
    var n = String(r['Order #'] || '').replace(/\D/g, ''), d = _tpParseDay(r['Released']);
    if (n && d) releasedOn[n] = d;
  });

  // Newest order per license (any status counts as "a new order in the system")
  var orders = {};
  _tpReadTab(ctx.ss, 'OrdersLog').forEach(function (r) {
    var id = r['Order #'], lic = String(r['License #'] || '').trim();
    if (!id || !lic) return;
    var o = orders[id] || (orders[id] = { id: id, lic: lic, client: r['Client'], status: r['Status'], total: 0, sample: true,
      submitted: _tpParseDay(r['Submitted Date']), released: releasedOn[String(id).replace(/\D/g, '')] || null });
    o.total += parseFloat(String(r['Line Total'] || '0').replace(/[$,]/g, '')) || 0;
    if (!/^(true|yes|y|1|sample)/i.test(String(r['Sample'] || ''))) o.sample = false;
  });
  var newest = {};
  Object.keys(orders).forEach(function (id) {
    var o = orders[id];
    if (o.sample || !o.submitted) return;
    if (!newest[o.lic] || o.submitted > newest[o.lic].submitted) newest[o.lic] = o;
  });

  // Sample protocols on file, by store name (last one wins)
  var protocol = {};
  ctx.log.forEach(function (e) {
    var m = e.notes.match(/Sample protocol:\s*([^\n]*)/i);
    if (m && m[1].trim()) protocol[e.account] = m[1].trim();
  });

  var packsOut = _tpPacksOut(ctx);
  var due = [];
  Object.keys(newest).forEach(function (lic) {
    var o = newest[lic];
    if (!/invoiced/i.test(o.status || '') || !(o.total > 0) || !o.released) return;
    var age = Math.round((today - o.released) / 86400000);
    if (age < SAMPLE_REORDER.afterDays || age > SAMPLE_REORDER.lookbackDays) return;
    if (done[lic + '|' + o.id]) return;
    var acct = _tpAcctByLicense(ctx, lic);
    var name = acct ? acct.name : String(o.client || '');
    // A "Sample protocol:" note is optional: with none on file the store gets the standard pack.
    // Only a protocol that says the store won't take samples stops the order.
    var proto = protocol[name.toLowerCase()] || protocol[String(o.client || '').toLowerCase()] || '';
    if (proto && SAMPLE_REORDER.refuse.test(proto)) return;
    if (!proto) proto = 'none on file (standard pack)';
    if ((ctx.samplesQtr[lic] || 0) + _tpPackUnits() > TRIP.quarterCap) return;
    // No second pack inside TRIP.repeatDays of one already planned or sent (trip stop or 20-day order).
    var estDay = _tpAddDays(today, SAMPLE_REORDER.leadDays);
    if ((packsOut[lic] || []).some(function (p) { return Math.abs(Math.round((estDay - p.day) / 86400000)) <= TRIP.repeatDays; })) return;
    due.push({ o: o, name: name, age: age, proto: proto });
  });
  if (!due.length) return 0;

  var pack = _tpPickPack(ctx, due.length);
  if (pack.short) {
    var key = 'tpShortMail' + Utilities.formatDate(today, ctx.tz, 'yyyyMMdd');   // once a day, not every hour
    var props = PropertiesService.getScriptProperties();
    if (!props.getProperty(key)) {
      props.setProperty(key, '1');
      MailApp.sendEmail(TRIP.notifyEmail, 'Sample orders waiting: not enough stock',
        due.length + ' stores are due a 20-day sample order (' + _tpPackText() + ' each), but only ' + pack.joints.length +
        ' pre-roll strain(s) and ' + pack.flower.length + ' flower strain(s) have enough in stock for all of them. They will be made as soon as stock allows.');
    }
    return 0;
  }
  var est = Utilities.formatDate(_tpAddDays(today, SAMPLE_REORDER.leadDays), ctx.tz, 'yyyy-MM-dd');
  var stamp = Utilities.formatDate(new Date(), ctx.tz, 'yyyy-MM-dd HH:mm');
  var out = [];
  due.forEach(function (d) {
    pack.lines.forEach(function (l) {
      out.push([stamp, d.name, d.o.lic, d.o.id, Utilities.formatDate(d.o.released, ctx.tz, 'yyyy-MM-dd'), d.age, d.proto,
        l.strain, l.size, l.product, l.barcode, 1, est, TRIP.transporter, 'To submit', '', '']);
    });
  });
  sh.getRange(sh.getLastRow() + 1, 1, out.length, SAMPLE_ORDERS_COLS.length).setValues(out);
  return due.length;
}


// ══════════════════════════════════════════════════════════════════════════════
// VMI REORDERS — draft reorders for stores whose orders Scott Walsh builds (VMI)
//
// A VMI order: Cultivera salesperson Scott Walsh, not a Cultivera Market (portal) order,
// not a sample, over $0, with packaged (non-bulk) lines. The "Order Owners" tab, kept by
// the VM job from Cultivera, says who each order belongs to (OrdersLog doesn't).
// An active VMI store has 2+ VMI orders and its last within VMI.activeDays.
// Its cadence is the median gap between its last VMI.gaps deliveries; its proposed delivery is
// when its last order (any kind but samples) reaches it (released, else est. delivery) + cadence.
// VMI.draftLeadDays before that, one draft per store
// lands on "VMI Reorders": its usual order (packages × strains × units per strain, from its last VMI.templateOrders VMI orders), filled with what can ship.
// Suggested qty is its usual units per strain for that package, a stand-in until WSLCB
// sell-through data is loaded. Scott fills Approved qty (blank = suggested,
// 0 = leave out) and sets Status to Approve on the store's rows; the VM job then submits
// the order in Cultivera. Upsell is a suggestion only: nothing is added for it.
// ══════════════════════════════════════════════════════════════════════════════
var VMI = {
  rep:            'Scott Walsh',
  activeDays:     90,
  gaps:           6,
  templateOrders: 3,        // the store's usual order is read from its last this-many VMI orders
  draftLeadDays:  14,       // a store's draft appears this many days before its proposed delivery, for Scott to review
  sameRestockDays: 5,       // orders this close together are one restock when working out cadence
  upsellShare:    0.25,     // a category at least this share of active VMI stores buys
  processingTab:  'Status Data'   // Processing 2.0 tab the In pipeline column comes from
  // Suggested qty basis: the store's usual order (packages × strains × units per strain), a stand-in
  // until WSLCB sell-through data loads.
};
var VMI_TAB = 'VMI Reorders';
// Action columns first (what Scott reads and fills in), store details after.
var VMI_COLS = ['Status', 'Store', 'License #', 'Product', 'Suggested qty', 'Approved qty', 'Unit price', 'Line total', 'Order total', 'In stock', 'In pipeline', 'Proposed delivery', 'Cadence (days)',
  'Last order', 'Last order date', 'Upsell (suggestion only)', 'Notes', 'Cultivera order #', 'Created'];
var ORDER_OWNERS_TAB = 'Order Owners';

function _vmiCategory(p) {
  var s = String(p || '').toLowerCase();
  if (/bulk/.test(s)) return null;
  if (/disposable/.test(s)) return 'Disposable vape';
  if (/cart/.test(s)) return 'Vape cart';
  if (/infused/.test(s)) return 'Infused preroll';
  if (/rosin/.test(s)) return 'Rosin';
  if (/^10pk/.test(s)) return '10pk preroll';
  if (/^5pk/.test(s)) return '5pk preroll';
  if (/^2pk/.test(s)) return '2pk preroll';
  if (/preroll/.test(s)) return '1g preroll';
  if (/micro/.test(s)) return '14g micro buds';
  var m = s.match(/0?(\d+\.\d) gram - flower/);
  if (m) return ({ '3.5': '3.5g flower', '7.0': '7g flower', '14.0': '14g flower', '28.0': '28g flower' })[m[1]] || (m[1] + 'g flower');
  return 'Other';
}

// A product's package without the strain: "10pk - 5.0 Gram - Preroll - Blue Dream" → "10pk - 5.0 Gram - Preroll".
function _vmiFormat(product) { return String(product).split(' - ').slice(0, -1).join(' - ').toLowerCase().replace(/\s+/g, ' ').trim(); }

// Wider substitute pool when a package is sold out: all flower sizes and micro buds, or all plain prerolls.
function _vmiFamily(product) {
  var c = _vmiCategory(product) || '';
  if (/flower|micro/i.test(c)) return 'flower';
  if (/preroll/i.test(c) && !/infused/i.test(c)) return 'preroll';
  return c || null;
}

function runVmiReorders(ctx) {
  var ss = ctx.ss, today = ctx.today;
  var owners = {};
  _tpReadTab(ss, ORDER_OWNERS_TAB).forEach(function (r) {
    var n = String(r['Order #'] || '').replace(/\D/g, '');
    if (n) owners[n] = { rep: String(r['Salesperson'] || '').trim(), portal: /^(yes|true|1)$/i.test(String(r['Portal'] || '')) };
  });
  if (!Object.keys(owners).length) return 0;

  // Orders from OrdersLog, line by line
  var orders = {};
  _tpReadTab(ss, 'OrdersLog').forEach(function (r) {
    var id = String(r['Order #'] || ''), n = id.replace(/\D/g, ''), lic = String(r['License #'] || '').trim();
    if (!n || !lic) return;
    var o = orders[n] || (orders[n] = { n: n, id: id, lic: lic, client: String(r['Client'] || ''), sd: _tpParseDay(r['Submitted Date']),
      ed: _tpParseDay(r['Estimated delivery date']), lines: [], sample: true });
    var smp = /^(true|yes|y|1|sample)/i.test(String(r['Sample'] || ''));
    if (!smp) o.sample = false;
    o.lines.push({ product: String(r['Product'] || '').trim(), units: parseFloat(String(r['Units'] || '0').replace(/,/g, '')) || 0,
      amt: parseFloat(String(r['Line Total'] || '0').replace(/[$,]/g, '')) || 0, sample: smp });
  });
  // Products each store has bought before (any order, any rep), to flag strains new to it.
  var storeProducts = {};
  Object.keys(orders).forEach(function (n) {
    var o = orders[n];
    o.lines.forEach(function (l) { if (!l.sample && l.amt > 0) (storeProducts[o.lic] = storeProducts[o.lic] || {})[l.product] = true; });
  });
  // Package sizes each store has bought before (any order, any rep): substitutes stay inside these.
  var storePkgs = {};
  Object.keys(orders).forEach(function (n) {
    var o = orders[n];
    o.lines.forEach(function (l) { if (!l.sample && l.amt > 0) (storePkgs[o.lic] = storePkgs[o.lic] || {})[_vmiFormat(l.product)] = true; });
  });
  // Latest price any store paid per unit, for a substitute this store has never bought.
  var anyPrice = {};
  Object.keys(orders).sort(function (a, b) { return a - b; }).forEach(function (n) {
    orders[n].lines.forEach(function (l) { if (!l.sample && l.units > 0 && l.amt > 0) anyPrice[l.product] = Math.round(100 * l.amt / l.units) / 100; });
  });
  var byStore = {}, lastAny = {};
  Object.keys(orders).forEach(function (n) {
    var o = orders[n];
    if (o.sample || !o.sd) return;
    var pk = o.lines.filter(function (l) { return !l.sample && _vmiCategory(l.product); });
    var total = pk.reduce(function (a, l) { return a + l.amt; }, 0);
    if (!(total > 0)) return;
    if (!lastAny[o.lic] || o.sd > lastAny[o.lic].sd || (+o.sd === +lastAny[o.lic].sd && +o.n > +lastAny[o.lic].n)) lastAny[o.lic] = o;
    var own = owners[n];
    if (!own || own.rep !== VMI.rep || own.portal) return;
    o.pk = pk;
    (byStore[o.lic] = byStore[o.lic] || []).push(o);
  });

  var releasedOn = {};
  _tpReadTab(ss, 'Order Releases').forEach(function (r) {
    var n = String(r['Order #'] || '').replace(/\D/g, ''), d = _tpParseDay(r['Released']);
    if (n && d) releasedOn[n] = d;
  });
  // When an order reaches the store: released, else estimated delivery, else submitted + a week.
  var landedOn = function (o) { return releasedOn[o.n] || o.ed || _tpAddDays(o.sd, 7); };

  // Active VMI stores and what they buy
  var active = [], catStores = {};
  Object.keys(byStore).forEach(function (lic) {
    var os = byStore[lic].sort(function (a, b) { return a.sd - b.sd || a.n - b.n; });
    var last = os[os.length - 1];
    if (os.length < 2 || (today - last.sd) / 86400000 > VMI.activeDays) return;
    // Orders a few days apart (a split or a top-up) count as one restock.
    var days = [];
    // Cadence is the gap between deliveries, not submissions: an order placed early for a later
    // delivery (Main Street's 12/23 order for 1/18) doesn't shorten it.
    os.slice().sort(function (a, b) { return landedOn(a) - landedOn(b); })
      .forEach(function (o) { var t = +landedOn(o); if (!days.length || (t - days[days.length - 1]) / 86400000 > VMI.sameRestockDays) days.push(t); });
    var gaps = [];
    for (var i = 1; i < days.length; i++) gaps.push(Math.round((days[i] - days[i - 1]) / 86400000));
    gaps = gaps.slice(-VMI.gaps);
    if (!gaps.length) return;
    var sorted = gaps.slice().sort(function (a, b) { return a - b; }), mid = Math.floor(sorted.length / 2);
    var cadence = Math.round(sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2);
    var cats = {};
    os.forEach(function (o) { o.pk.forEach(function (l) { cats[_vmiCategory(l.product)] = true; }); });
    Object.keys(cats).forEach(function (c) { catStores[c] = (catStores[c] || 0) + 1; });
    active.push({ lic: lic, os: os, cadence: cadence, cats: cats });
  });
  if (!active.length) return 0;

  // Packaged stock for sale, by product
  var stock = {};
  _tpReadTab(ss, 'Inventory').forEach(function (r) {
    if (TRIP.sellableRooms.indexOf(String(r['Room']).trim()) < 0) return;
    var p = String(r['Product'] || '').trim();
    stock[p] = (stock[p] || 0) + (parseFloat(String(r['Units For Sale'] || '0').replace(/,/g, '')) || 0);
  });

  // What's on its way, from Processing 2.0's "Status Data" (one row per harvest): flower not yet
  // labeled (by package size) and joint material not yet back and labeled, by strain.
  var pipe = { flower: {}, joint: {} };
  try {
    var st = SpreadsheetApp.openById(MARKET_PROCESSING_ID).getSheetByName(VMI.processingTab).getDataRange().getValues();
    var hd = st[0].map(String), col = function (n) { return hd.indexOf(n); };
    var num = function (v) { return parseFloat(String(v === undefined ? '' : v).replace(/[,g ]/g, '')) || 0; };
    var sizeCol = { '3.5g': col('3.5g'), '7g': col('7g'), '14g': col('14g'), '28g': col('28g') };
    st.slice(1).forEach(function (r) {
      var strain = String(r[col('Strain')] || '').trim(); if (!strain) return;
      var key = _tpStrainKey(strain), wk = r[col('Week Of')];
      var week = 'wk of ' + (wk instanceof Date ? Utilities.formatDate(wk, ctx.tz, 'M/d') : String(wk).replace(/^\d{4}-0?(\d+)-0?(\d+).*/, '$1/$2'));
      var fs = String(r[col('Flower status')] || '').trim(), js = String(r[col('Joints status')] || '').trim();
      // Flower and micro buds count from packaging on: Packing %, Packed · COA pending, COA in ·
      // ready to label, Labeling %. Drying, bucking and trim don't count yet.
      if (/^(Packing|Packed|COA|Labeling)/i.test(fs)) {
        var packed = num(r[col('Packed g (used)')]), labeled = num(r[col('Labeled g')]);
        var left = packed > 0 ? Math.max(0, 1 - labeled / packed) : 1, units = {};
        Object.keys(sizeCol).forEach(function (z) { if (sizeCol[z] >= 0) units[z] = Math.round(num(r[sizeCol[z]]) * left); });
        // Still packing: the weight not yet packed can go into any size (bucked − joint material − packed).
        // Past packing the sizes are set, so only the units of each size still to label count.
        var packing = /^Packing/i.test(fs);
        var gramsLeft = packing ? Math.max(0, num(r[col('Bucked g')]) - num(r[col('Joints g')]) - packed) : 0;
        (pipe.flower[key] = pipe.flower[key] || []).push({ week: week, stage: fs, units: units, units0: JSON.parse(JSON.stringify(units)), packed: packed > 0, packing: packing, grams: gramsLeft });
      }
      // Joints count once material is at the toll processor or later (@<processor>, Back, Labeling):
      // the material sent, less joints already labeled. Material pending/ready and ready to manifest
      // are left out. Infused prerolls, vapes and rosin never count from here: they must be in stock.
      if (/^(@|Back|Labeling)/i.test(js)) {   // the status itself must read @<processor>, not "Ready to Manifest … · @Toll"
        var g = Math.max(0, num(r[col('Joint material sent g')]) - num(r[col('Joints labeled g')]));
        (pipe.joint[key] = pipe.joint[key] || []).push({ week: week, stage: js.replace(/\s*·\s*$/, ''), g: g, g0: g });
      }
    });
  } catch (e) { Logger.log('VMI reorders: Processing 2.0 not readable: ' + e); }
  var pipelineFor = function (product) {
    var key = _tpStrainKey(product.split(' - ').pop()), c = _vmiCategory(product), out = [];
    if (/flower|micro/i.test(c)) {
      var z = /micro/i.test(c) ? '14g' : (String(product).match(/^0?(\d+(?:\.\d)?) Gram/) || [])[1];
      z = z === '3.5' ? '3.5g' : z === '7.0' || z === '7' ? '7g' : z === '14.0' ? '14g' : z === '28.0' ? '28g' : z;
      (pipe.flower[key] || []).forEach(function (h) {
        var u = h.units0[z];
        out.push(h.week + ': ' + h.stage + (h.packed && u ? ', ~' + u.toLocaleString('en-US') + ' × ' + z + ' to label' : ''));
      });
    } else if (/preroll/i.test(c) && !/infused/i.test(c)) {
      (pipe.joint[key] || []).forEach(function (h) { out.push(h.week + ': joints ' + h.stage + (h.g0 && !/\d,?\d* g/.test(h.stage) ? ' (' + Math.round(h.g0).toLocaleString('en-US') + ' g)' : '')); });
    }
    return out.join(' · ');
  };
  // How many units of a product the pipeline can still cover, shared across every draft in this run.
  var sizeOf = function (product) {
    var c = _vmiCategory(product) || '', m = String(product).match(/(\d+(?:\.\d+)?) Gram/);
    var g = m ? parseFloat(m[1]) : 0;
    var z = /micro/i.test(c) ? '14g' : g === 3.5 ? '3.5g' : g === 7 ? '7g' : g === 14 ? '14g' : g === 28 ? '28g' : '';
    return { fam: /flower|micro/i.test(c) ? 'flower' : (/preroll/i.test(c) && !/infused/i.test(c)) ? 'joint' : '', z: z, g: g };
  };
  var pipeTake = function (product, want, dryRun) {
    var sz = sizeOf(product), key = _tpStrainKey(product.split(' - ').pop()), got = 0;
    if (!sz.fam || !(sz.g > 0)) return 0;
    (pipe[sz.fam][key] || []).forEach(function (h) {
      if (got >= want) return;
      if (sz.fam === 'flower') {
        var u = Math.min(want - got, h.units[sz.z] || 0);             // already packed in this size
        if (!dryRun) h.units[sz.z] = (h.units[sz.z] || 0) - u;
        got += u;
        if (h.packing && got < want) {                                // weight still to package, any size
          var w = Math.min(want - got, Math.floor(h.grams / sz.g));
          if (!dryRun) h.grams -= w * sz.g;
          got += w;
        }
      } else {
        var j = Math.min(want - got, Math.floor(h.g / sz.g));
        if (!dryRun) h.g -= j * sz.g;
        got += j;
      }
    });
    return got;
  };

  var sh = ss.getSheetByName(VMI_TAB);
  if (!sh) sh = ss.insertSheet(VMI_TAB);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, VMI_COLS.length).setValues([VMI_COLS]); sh.setFrozenRows(1); }
  var head = sh.getRange(1, 1, 1, VMI_COLS.length).getValues()[0].map(String);
  if (head.join('|') !== VMI_COLS.join('|')) { Logger.log('VMI Reorders: header does not match the expected columns, nothing written'); return 0; }
  var drafted = {};
  _tpReadTab(ss, VMI_TAB).forEach(function (r) { drafted[String(r['License #']).trim() + '|' + String(r['Last order']).replace(/\D/g, '')] = true; });

  var stamp = Utilities.formatDate(new Date(), ctx.tz, 'yyyy-MM-dd HH:mm');
  var fmt = function (d) { return Utilities.formatDate(d, ctx.tz, 'yyyy-MM-dd'); };
  var out = [], startRow = sh.getLastRow() + 1;
  var left = {}; Object.keys(stock).forEach(function (p) { left[p] = stock[p]; });   // stock not yet put on a draft this run
  // Every packaged product we could draft: in stock, or ever sold (so pipeline-only products count too).
  var allProducts = {};
  Object.keys(stock).concat(Object.keys(anyPrice)).forEach(function (p) { if (_vmiCategory(p)) allProducts[p] = true; });
  active.forEach(function (s) {
    var last = lastAny[s.lic];                       // the store's newest order of any kind resets the clock
    // Cadence runs from when the last order reaches the store (released, else estimated delivery,
    // else submitted + a week), so a big order still on its way pushes the next one out.
    var landed = landedOn(last);
    var due = _tpAddDays(landed, s.cadence);
    if (_tpAddDays(today, VMI.draftLeadDays) < due) return;
    if (drafted[s.lic + '|' + last.n]) return;
    // The store's usual order, from its last VMI.templateOrders VMI orders: which package sizes it
    // buys (in at least half of them), how many strains of each, and how many units per strain.
    // e.g. Zips: 3 strains of 10pk prerolls at 30, 3 strains of 28g flower at 12.
    var basis = s.os.slice(-VMI.templateOrders), price = {}, fmtPrice = {}, pk = {};
    s.os.forEach(function (o) { o.pk.forEach(function (l) {
      if (l.units > 0 && l.amt > 0) { price[l.product] = Math.round(100 * l.amt / l.units) / 100; fmtPrice[_vmiFormat(l.product)] = price[l.product]; }
    }); });
    basis.forEach(function (o, oi) {
      var per = {};
      o.pk.forEach(function (l) { if (l.units > 0) { var f = _vmiFormat(l.product); (per[f] = per[f] || []).push(l.units); } });
      Object.keys(per).forEach(function (f) {
        var p = pk[f] || (pk[f] = { f: f, orders: 0, strains: [], qtys: [], first: oi, units: 0 });
        p.orders++; p.strains.push(per[f].length); p.qtys = p.qtys.concat(per[f]); p.units += per[f].reduce(function (x, y) { return x + y; }, 0);
      });
    });
    var med = function (a) { var b = a.slice().sort(function (x, y) { return x - y; }), m = Math.floor(b.length / 2); return b.length % 2 ? b[m] : (b[m - 1] + b[m]) / 2; };
    var tpl = Object.keys(pk).map(function (f) { return pk[f]; })
      .filter(function (p) { return p.orders >= Math.ceil(basis.length / 2) && fmtPrice[p.f]; })
      .map(function (p) { return { f: p.f, n: Math.max(1, Math.round(p.strains.reduce(function (x, y) { return x + y; }, 0) / basis.length)), qty: Math.max(1, Math.round(med(p.qtys))), price: fmtPrice[p.f], units: p.units }; })
      .sort(function (x, y) { return y.units * y.price - x.units * x.price; });
    var target = tpl.reduce(function (a, t) { return a + t.n * t.qty * t.price; }, 0);
    // Strains on the store's last VMI order rotate out when there's something else to send.
    var lastStrains = {};
    s.os[s.os.length - 1].pk.forEach(function (l) { lastStrains[l.product] = true; });
    // The store's current name in Cultivera (its newest order), not the CRM account name, which can be stale.
    var name = String(last.client || s.os[s.os.length - 1].client || '').trim();
    if (!name) { var acct = _tpAcctByLicense(ctx, s.lic); name = acct ? acct.name : s.lic; }
    var upsell = Object.keys(catStores).filter(function (c) { return c !== 'Other' && !s.cats[c] && catStores[c] / active.length >= VMI.upsellShare; })
      .sort(function (a, b) { return catStores[b] - catStores[a]; }).slice(0, 2)
      .map(function (c) { return c + ' (' + Math.round(100 * catStores[c] / active.length) + '% of VMI stores buy it)'; }).join(' · ');

    var lines = [], onDraft = {}, total = 0, shortNotes = [];
    var avail = function (c) { return Math.floor(Math.max(0, left[c] || 0)) + pipeTake(c, 100000, true); };
    var pick = function (t, count, note) {
      // Every product in this package that is in stock or coming, not yet on this draft.
      var cands = Object.keys(allProducts).filter(function (c) { return !onDraft[c] && _vmiFormat(c) === t.f && avail(c) >= Math.ceil(t.qty / 2); })
        .map(function (c) { return { c: c, a: avail(c), st: Math.floor(Math.max(0, left[c] || 0)) }; })
        .sort(function (x, y) {
          return (lastStrains[x.c] ? 1 : 0) - (lastStrains[y.c] ? 1 : 0)      // not on the last order first
            || (y.a >= t.qty ? 1 : 0) - (x.a >= t.qty ? 1 : 0)               // can fill the usual quantity
            || (y.st >= t.qty ? 1 : 0) - (x.st >= t.qty ? 1 : 0)             // from stock rather than pipeline
            || y.a - x.a;
        });
      var got = 0;
      cands.forEach(function (x) {
        if (got >= count) return;
        var q = Math.min(t.qty, x.a); if (q < Math.ceil(t.qty / 2)) return;   // not worth a line under half the usual quantity
        var fromStock = Math.min(q, x.st); left[x.c] = (left[x.c] || 0) - fromStock; pipeTake(x.c, q - fromStock);
        onDraft[x.c] = true; got++;
        var p = price[x.c] || t.price;
        total += q * p;
        var n = [note, q < t.qty ? 'only ' + q + ' available (usual ' + t.qty + ')' : '', lastStrains[x.c] ? 'also on last order' : '',
          (storeProducts[s.lic] || {})[x.c] ? '' : 'new strain for this store'].filter(String).join(' · ');
        lines.push({ p: x.c, qty: q, price: p, note: n, stock: x.st });
      });
      return got;
    };
    tpl.forEach(function (t) {
      var got = pick(t, t.n, '');
      if (got < t.n) shortNotes.push(t.f.replace(/ - /g, ' ') + ': ' + got + ' of ' + t.n + ' strains available');
    });
    // Short on a package: hold the usual order value with extra strains of the store's other usual packages.
    tpl.forEach(function (t) {
      while (total < target - t.qty * t.price / 2 && pick(t, 1, 'extra strain to hold the usual order value')) {}
    });

    var summary = ['Usual order: ' + tpl.map(function (t) { return t.n + ' × ' + t.f.replace(/ - /g, ' ') + ' @ ' + t.qty; }).join(', ') +
      ' (last ' + basis.length + ' orders, ~$' + Math.round(target).toLocaleString('en-US') + ')'].concat(shortNotes);
    var first = startRow + out.length, lastRow = first + lines.length - 1;
    lines.forEach(function (l, i) {
      var r = first + i;
      // Line total follows Approved qty when Scott fills it in, otherwise Suggested qty; the store's
      // order total sits on its first row and adds up its lines.
      out.push(['Draft', name, s.lic, l.p, l.qty, '', l.price,
        '=IF(F' + r + '="",E' + r + ',F' + r + ')*G' + r, i === 0 ? '=SUM(H' + first + ':H' + lastRow + ')' : '',
        Math.round(stock[l.p] || 0), l.qty > l.stock ? pipelineFor(l.p) : '',
        fmt(due), s.cadence, last.id, fmt(last.sd), i === 0 ? upsell : '',
        (i === 0 ? summary : []).concat([l.note]).filter(String).join(' · '), '', stamp]);
    });
  });
  if (out.length) sh.getRange(startRow, 1, out.length, VMI_COLS.length).setValues(out);
  return out.length;
}
