/**
 * INBOX LOGGER — logs email replies from CRM contacts to the Activity_Log.
 *
 * Every 15 minutes it looks at the last 2 days of the running user's Gmail
 * inbox. Any message FROM an email address on the Contacts tab is written to
 * Activity_Log as an 'email' entry on that contact's store (and on every other
 * store the contact is linked to in Contact Accounts). The Work Queue's
 * "Last contact" line and the account page's activity feed pick it up.
 *
 * Each message is logged once: its Gmail message ID is recorded on the
 * "Inbox Log" tab, which also serves as an audit trail of what was logged.
 *
 * Whose inbox: Apps Script triggers run as the person who creates them, so
 * this reads the inbox of whoever runs setupInboxLogger(). Each person who
 * wants their inbox logged runs it once from their own Google account.
 *
 * Setup (once per person):
 *   1. In the CRM Master sheet: Extensions > Apps Script.
 *   2. Add this file (InboxLogger.gs) next to Code.gs and save.
 *   3. Pick setupInboxLogger in the function menu and press Run.
 *      Approve the Gmail permission when Google asks.
 * To stop: run stopInboxLogger.
 * To backfill older replies once: run backfillInboxLogger (last 30 days).
 */

var INBOX_LOG_TAB = 'Inbox Log';
var INBOX_LOOKBACK = 'newer_than:2d';
var INBOX_MAX_THREADS = 150;

function setupInboxLogger() {
  stopInboxLogger();
  ScriptApp.newTrigger('logInboxReplies').timeBased().everyMinutes(15).create();
  logInboxReplies();
  Logger.log('Inbox logger is on for ' + Session.getEffectiveUser().getEmail() + ' (every 15 minutes).');
}

function stopInboxLogger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'logInboxReplies') ScriptApp.deleteTrigger(t);
  });
}

function backfillInboxLogger() {
  return logInboxReplies_('newer_than:30d', 500);
}

function logInboxReplies() {
  return logInboxReplies_(INBOX_LOOKBACK, INBOX_MAX_THREADS);
}

function logInboxReplies_(window, maxThreads) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return 0; // another run is still going
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var me = Session.getEffectiveUser().getEmail().toLowerCase();
    var myDomain = me.split('@')[1] || '';
    var byEmail = inboxContactIndex_(ss);
    if (!Object.keys(byEmail).length) return 0;

    var logSheet = inboxLogSheet_(ss);
    var seen = {};
    if (logSheet.getLastRow() > 1) {
      logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 1).getValues()
        .forEach(function (r) { if (r[0]) seen[String(r[0])] = true; });
    }

    var activity = getActivityLogSheet();
    var tz = Session.getScriptTimeZone();
    var threads = GmailApp.search('in:inbox ' + window + ' -from:me', 0, maxThreads);
    var actRows = [], logRows = [];

    threads.forEach(function (thread) {
      thread.getMessages().forEach(function (msg) {
        var id = msg.getId();
        if (seen[id]) return;
        var from = parseAddress_(msg.getFrom());
        if (!from.email || from.email === me) return;
        // Coworkers (same email domain) aren't store contact, even if they're on the Contacts tab.
        if (myDomain && from.email.split('@')[1] === myDomain) return;
        var contact = byEmail[from.email];
        if (!contact) return;

        var when = msg.getDate();
        var subject = msg.getSubject() || '(no subject)';
        var snippet = replySnippet_(msg.getPlainBody());
        var who = contact.name || from.name || from.email;
        var notes = 'Email received from ' + who + ' <' + from.email + '> - Subject: ' + subject
          + (snippet ? '\n"' + snippet + '"' : '');
        var stamp = Utilities.formatDate(when, tz, 'yyyy-MM-dd HH:mm:ss');
        var label = Utilities.formatDate(when, tz, 'MMM d, yyyy h:mm a');

        contact.accounts.forEach(function (acct) {
          actRows.push([stamp, acct, 'email', notes, 'Inbox: ' + me, label]);
        });
        logRows.push([id, stamp, from.email, contact.accounts.join(' | '), subject, new Date(), me]);
        seen[id] = true;
      });
    });

    if (actRows.length) {
      activity.getRange(activity.getLastRow() + 1, 1, actRows.length, 6).setValues(actRows);
    }
    if (logRows.length) {
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, 7).setValues(logRows);
    }
    return logRows.length;
  } finally {
    lock.releaseLock();
  }
}

// email (lowercase) -> { name, accounts: [store names as the CRM spells them] }
function inboxContactIndex_(ss) {
  var contacts = ss.getSheetByName('Contacts');
  if (!contacts || contacts.getLastRow() < 2) return {};
  var data = contacts.getDataRange().getValues();
  var h = data[0].map(function (x) { return String(x).trim(); });
  var cId = h.indexOf('Contact ID'), cTrade = h.indexOf('Trade Name'), cFirst = h.indexOf('First Name'),
      cLast = h.indexOf('Last Name'), cEmail = h.indexOf('Email');
  if (cEmail < 0 || cTrade < 0) return {};

  // Store names exactly as the CRM's account list spells them, so the entry
  // lands on the same account the Work Queue and account page use.
  var canon = {};
  var acctSheet = ss.getSheetByName('CRM Accounts');
  if (acctSheet && acctSheet.getLastRow() > 1) {
    acctSheet.getRange(2, 1, acctSheet.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var n = String(r[0] || '').trim(); if (n) canon[n.toLowerCase()] = n;
    });
  }
  // Not on CRM Accounts: title-case ALL-CAPS names the way the CRM does
  // ("BETTER BUDS LONGVIEW" -> "Better Buds Longview").
  var fix = function (n) {
    n = String(n || '').trim();
    if (canon[n.toLowerCase()]) return canon[n.toLowerCase()];
    if (n && n === n.toUpperCase() && /[A-Z]/.test(n)) {
      n = n.toLowerCase().replace(/(^|[\s\-\/(])([a-z])/g, function (m, p, c) { return p + c.toUpperCase(); });
    }
    return n;
  };

  // Extra stores linked to a contact (multi-store buyers)
  var links = {};
  var ca = ss.getSheetByName('Contact Accounts');
  if (ca && ca.getLastRow() > 1) {
    ca.getRange(2, 1, ca.getLastRow() - 1, 2).getValues().forEach(function (r) {
      var id = String(r[0] || '').trim(), t = String(r[1] || '').trim();
      if (id && t) (links[id] = links[id] || []).push(fix(t));
    });
  }

  var out = {};
  data.slice(1).forEach(function (r) {
    var emails = String(r[cEmail] || '').toLowerCase().split(/[,;\s]+/).filter(function (e) { return e.indexOf('@') > 0; });
    if (!emails.length) return;
    var accounts = [];
    var add = function (a) { if (a && accounts.indexOf(a) < 0) accounts.push(a); };
    add(fix(r[cTrade]));
    (links[String(cId >= 0 ? r[cId] : '').trim()] || []).forEach(add);
    if (!accounts.length) return;
    var name = [cFirst >= 0 ? r[cFirst] : '', cLast >= 0 ? r[cLast] : ''].join(' ').trim();
    emails.forEach(function (e) {
      if (!out[e]) out[e] = { name: name, accounts: [] };
      accounts.forEach(function (a) { if (out[e].accounts.indexOf(a) < 0) out[e].accounts.push(a); });
      if (!out[e].name && name) out[e].name = name;
    });
  });
  return out;
}

function parseAddress_(s) {
  s = String(s || '');
  var m = s.match(/^\s*"?([^"<]*?)"?\s*<([^>]+)>\s*$/);
  if (m) return { name: m[1].trim(), email: m[2].trim().toLowerCase() };
  return { name: '', email: s.trim().toLowerCase() };
}

// First part of the reply only: drop quoted history and signatures, cap length.
function replySnippet_(body) {
  var text = String(body || '').replace(/\r/g, '');
  var cut = text.search(/\n\s*On .+wrote:|\n\s*-{2,}\s*Original Message|\n\s*From: |\n>/i);
  if (cut > 0) text = text.slice(0, cut);
  text = text.replace(/\n\s*--\s*\n[\s\S]*$/, '');
  text = text.replace(/\s+/g, ' ').trim();
  return text.length > 240 ? text.slice(0, 240) + '…' : text;
}

function inboxLogSheet_(ss) {
  var sheet = ss.getSheetByName(INBOX_LOG_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(INBOX_LOG_TAB);
    sheet.getRange(1, 1, 1, 7).setValues([['Message ID', 'Received', 'From', 'Logged to', 'Subject', 'Logged At', 'Mailbox']]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  return sheet;
}
