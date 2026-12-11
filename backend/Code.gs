/**
 * Rolls-Right newsletter: collects answers into this Google Sheet.
 *
 * Paste this whole file into Extensions > Apps Script, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Copy the Web app URL into the newsletter.
 *
 * Tabs it creates (one row per phone / entry, every issue in the same sheet):
 *   Answers          - tap answers, one column per question. No names.
 *                      New questions in the newsletter add their own column; no script change needed.
 *   Draw             - names and ticket counts only. Not linked to Answers.
 *   Written answers  - time-sink and safety notes. No names.
 *   Nominations      - peer nominations (the nominee's name, not the sender's).
 *   Committee sign-ups - people who tapped "I'm interested" for a committee.
 *                      Each one is also emailed to that committee (addresses below).
 *   Winners          - filled by the "Newsletter > Pick 5 winners" menu.
 */

// Committee inboxes. Sign-ups are only ever emailed to these two addresses.
var COMMITTEES = {
  social: { name: 'RR Social Committee', email: 'socialcommittee@rollsright.ca' },
  jhsc:   { name: 'Joint Health & Safety Committee (JHSC)', email: 'safetycommittee@rollsright.ca' }
};

var FIXED = ['Issue', 'Phone', 'Updated'];
var MULTI = ' | ';   // several picks in one answer are joined with this

function tab_(name, headers) {
  var ss = SpreadsheetApp.getActive();
  var s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(headers);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return s;
}

// Plain text only, trimmed, and never treated as a spreadsheet formula.
function clean_(v, max) {
  if (v === null || v === undefined) return '';
  if (Array.isArray(v)) v = v.join(', ');
  v = String(v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 300);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function upsert_(sheet, issue, key, row) {
  var last = sheet.getLastRow();
  if (last > 1) {
    var ids = sheet.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === issue && String(ids[i][1]) === key) {
        sheet.getRange(i + 2, 1, 1, row.length).setValues([row]);
        return;
      }
    }
  }
  sheet.appendRow(row);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var b = JSON.parse(e.postData.contents || '{}');
    var issue = clean_(b.issue, 20);
    var now = new Date();
    var today = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (!issue) return out_('missing issue');

    if (b.type === 'answers') {
      var d = b.data || {};
      var s = tab_('Answers', FIXED);
      var head = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), FIXED.length)).getValues()[0].map(String);
      var keys = Object.keys(d).slice(0, 60);
      keys.forEach(function (k) {
        var h = clean_(k, 100);
        if (h && head.indexOf(h) < 0) { head.push(h); s.getRange(1, head.length).setValue(h).setFontWeight('bold'); }
      });
      var row = head.map(function () { return ''; });
      row[0] = issue; row[1] = clean_(b.id, 40); row[2] = now;
      keys.forEach(function (k) { var i = head.indexOf(clean_(k, 100)); if (i > 2) row[i] = clean_(d[k], 200); });
      upsert_(s, issue, row[1], row);
    } else if (b.type === 'draw') {
      var t = Math.max(0, Math.min(10, parseInt(b.tickets, 10) || 0));
      upsert_(tab_('Draw', ['Issue', 'Entry', 'Date', 'Name', 'Tickets']), issue, clean_(b.id, 40),
        [issue, clean_(b.id, 40), today, clean_(b.name, 80), t]);
    } else if (b.type === 'note') {
      var n = b.data || {};
      tab_('Written answers', ['Issue', 'Date', 'Kind', 'Topic', 'Site', 'Text'])
        .appendRow([issue, today, clean_(n.kind, 40), clean_(n.topic, 120), clean_(n.site, 60), clean_(n.text, 1000)]);
    } else if (b.type === 'nom') {
      var m = b.data || {};
      tab_('Nominations', ['Issue', 'Date', 'Value', 'Nominee', 'Why'])
        .appendRow([issue, today, clean_(m.value, 60), clean_(m.nominee, 80), clean_(m.why, 600)]);
    } else if (b.type === 'join') {
      var c = COMMITTEES[b.committee];
      if (!c) return out_('unknown committee');
      var who = clean_(b.name, 80), team = clean_(b.team, 80), contact = clean_(b.contact, 100);
      if (!who || !contact) return out_('missing name');
      tab_('Committee sign-ups', ['Issue', 'Date', 'Committee', 'Name', 'Team and site', 'Phone or email'])
        .appendRow([issue, today, c.name, who, team, contact]);
      var plain = function (v) { return String(v).replace(/^'/, ''); };
      var opts = { name: 'Rolls-Right Newsletter' };
      if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(plain(contact))) opts.replyTo = plain(contact);
      MailApp.sendEmail(c.email, 'New ' + c.name + ' sign-up: ' + plain(who),
        'Someone signed up through the staff newsletter (' + issue + ').\n\n' +
        'Name: ' + plain(who) + '\n' +
        'Team and site: ' + (plain(team) || '(not given)') + '\n' +
        'Phone or email: ' + plain(contact) + '\n\n' +
        'Please reach out to them. All sign-ups are also listed in the "Committee sign-ups" tab of the newsletter sheet.', opts);
    }
    return out_('ok');
  } finally {
    lock.releaseLock();
  }
}

// Team totals for the bars in the newsletter (counts only, never names).
function doGet(e) {
  var issue = String((e.parameter || {}).issue || '');
  var exclude = String((e.parameter || {}).exclude || '');
  var res = { n: 0, counts: {} };
  var s = SpreadsheetApp.getActive().getSheetByName('Answers');
  if (s && s.getLastRow() > 1) {
    var head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
    var rows = s.getRange(2, 1, s.getLastRow() - 1, head.length).getValues();
    rows.forEach(function (r) {
      if (String(r[0]) !== issue || String(r[1]) === exclude) return;
      res.n++;
      for (var i = FIXED.length; i < head.length; i++) {
        var v = String(r[i] || '').replace(/^'/, '');
        if (!v) continue;
        var c = res.counts[head[i]] = res.counts[head[i]] || {};
        v.split(MULTI).forEach(function (x) { c[x] = (c[x] || 0) + 1; });
      }
    });
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function out_(msg) {
  return ContentService.createTextOutput(msg);
}

// Run this once from the editor after updating the script: it asks Google for
// permission to send email, and sends a test only to you (the sheet owner).
function testEmail() {
  var me = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(me, 'Newsletter test: email works',
    'Committee sign-ups will be emailed to:\n' + COMMITTEES.social.email + '\n' + COMMITTEES.jhsc.email);
}

// ---- for HR: menu in the spreadsheet ----
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Newsletter').addItem('Pick 5 winners', 'pickWinners').addToUi();
}

function pickWinners() {
  var ui = SpreadsheetApp.getUi();
  var s = SpreadsheetApp.getActive().getSheetByName('Draw');
  if (!s || s.getLastRow() < 2) { ui.alert('No draw entries yet.'); return; }
  var rows = s.getRange(2, 1, s.getLastRow() - 1, 5).getValues();
  var latest = rows.map(function (r) { return String(r[0]); }).sort().pop();
  var ask = ui.prompt('Pick 5 winners', 'Which issue? (e.g. ' + latest + ')', ui.ButtonSet.OK_CANCEL);
  if (ask.getSelectedButton() !== ui.Button.OK) return;
  var issue = ask.getResponseText().trim() || latest;

  // One entry per name (the highest ticket count), so a second phone doesn't double someone's chances.
  var best = {};
  rows.forEach(function (r) {
    if (String(r[0]) !== issue) return;
    var name = String(r[3]).replace(/^'/, '').trim(), key = name.toLowerCase().replace(/\s+/g, ' ');
    var t = Number(r[4]) || 0;
    if (name && t > 0 && (!best[key] || t > best[key].t)) best[key] = { name: name, t: t };
  });
  var pool = Object.keys(best).map(function (k) { return best[k]; }), win = [];
  while (win.length < 5 && pool.length) {
    var total = pool.reduce(function (a, p) { return a + p.t; }, 0), x = Math.random() * total, i = 0;
    for (; i < pool.length - 1; i++) { x -= pool[i].t; if (x < 0) break; }
    win.push(pool.splice(i, 1)[0]);
  }
  if (!win.length) { ui.alert('No entries with tickets for ' + issue + '.'); return; }
  var w = tab_('Winners', ['Issue', 'Drawn on', 'Name', 'Tickets']);
  win.forEach(function (p) { w.appendRow([issue, new Date(), p.name, p.t]); });
  ui.alert('Winners for ' + issue + ':\n\n' + win.map(function (p) { return p.name + ' (' + p.t + ' tickets)'; }).join('\n'));
}
