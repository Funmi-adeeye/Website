/**
 * 21 in 21 challenge backend (Google Apps Script, bound to a Google Sheet).
 *
 * What it does:
 *  - Stores sign-ups (nickname, email, goal) in the "Participants" tab
 *  - Stores daily check-ins in the "Checkins" tab
 *  - Only accepts a check-in for TODAY (midnight to midnight, US Central time)
 *  - Sends each new person a confirmation email with their check-in code
 *  - Only nicknames are ever shown publicly. Emails and goals stay in the Sheet.
 *
 * First time: run setup() once from the editor, then deploy as a Web app.
 */

// ===== SETTINGS (edit these) =====
const CHALLENGE_NAME = '21 in 21';
const HOST_NAME = 'Funmilayo Adeeye';
const SIGN_OFF = 'Funmi';
const START_MS = Date.UTC(2026, 11, 7, 6, 0, 0); // Mon Dec 7, 2026, 12:00 AM Central (CST = UTC-6)
const DAYS = 21;
const PAGE_URL = 'https://funmilayoadeeye.com/challenges/21in21/';
const GROUP_CHAT_URL = '';  // group chat invite link (optional)
const INSTAGRAM_HANDLE = ''; // e.g. funmilayoadeeye (optional, no @)

// ===== INTERNALS =====
const DAY_MS = 24 * 60 * 60 * 1000;
const P_SHEET = 'Participants';
const C_SHEET = 'Checkins';
const P_HEAD = ['Joined at', 'Slot', 'Nickname', 'Email', 'Goal', 'Code', 'Email status'];
const C_HEAD = ['Logged at', 'Slot', 'Nickname', 'Day', 'Note'];
// Participants columns (0-based)
const P = { joined: 0, slot: 1, nick: 2, email: 3, goal: 4, code: 5, status: 6 };
// Checkins columns (0-based)
const C = { at: 0, slot: 1, nick: 2, day: 3, note: 4 };

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  [[P_SHEET, P_HEAD], [C_SHEET, C_HEAD]].forEach(function (pair) {
    const sh = ss.getSheetByName(pair[0]) || ss.insertSheet(pair[0]);
    if (sh.getLastRow() === 0) {
      sh.appendRow(pair[1]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, pair[1].length).setFontWeight('bold');
    }
  });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendPendingEmails') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendPendingEmails').timeBased().everyHours(1).create();
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name) { return book_().getSheetByName(name); }
function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function currentDay_(now) {
  // Day 1 = first 24h after START_MS. Returns 0 before start, DAYS+1 after the end.
  if (now < START_MS) return 0;
  const d = Math.floor((now - START_MS) / DAY_MS) + 1;
  return d > DAYS ? DAYS + 1 : d;
}
function cleanText_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
}
function cleanEmail_(v) { return String(v == null ? '' : v).trim().toLowerCase().slice(0, 254); }
function validEmail_(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(e); }
function newCode_() {
  const abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < 6; i++) s += abc.charAt(Math.floor(Math.random() * abc.length));
  return s;
}
function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}
function findByEmail_(email) {
  const rows = rows_(P_SHEET);
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][P.email]).toLowerCase() === email) return { row: rows[i], rowNum: i + 2 };
  }
  return null;
}

// ===== PUBLIC STATE (no emails, no goals) =====
function state_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('state');
  if (hit) {
    const s = JSON.parse(hit);
    s.now = Date.now();
    return s;
  }
  const participants = rows_(P_SHEET).map(function (r) { return { s: Number(r[P.slot]), n: String(r[P.nick]) }; });
  const checkins = {};
  rows_(C_SHEET).forEach(function (r) {
    const d = String(r[C.day]);
    (checkins[d] = checkins[d] || []).push(Number(r[C.slot]));
  });
  const s = { ok: true, start: START_MS, days: DAYS, participants: participants, checkins: checkins };
  cache.put('state', JSON.stringify(s), 10);
  s.now = Date.now();
  return s;
}
function bust_() { CacheService.getScriptCache().remove('state'); }

function doGet(e) {
  try {
    return out_(state_());
  } catch (err) {
    return out_({ ok: false, error: 'server', message: 'Something went wrong. Please try again.' });
  }
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  try {
    switch (body.action) {
      case 'join': return out_(join_(body));
      case 'checkin': return out_(checkin_(body));
      case 'verify': return out_(verify_(body));
      case 'resend': return out_(resend_(body));
      default: return out_({ ok: false, error: 'bad_action', message: 'Unknown request.' });
    }
  } catch (err) {
    return out_({ ok: false, error: 'server', message: 'Something went wrong. Please try again.' });
  }
}

function join_(b) {
  const nickname = cleanText_(b.nickname, 16);
  const email = cleanEmail_(b.email);
  const goal = cleanText_(b.goal, 200);
  if (!nickname) return { ok: false, error: 'nickname', message: 'Add a nickname.' };
  if (!validEmail_(email)) return { ok: false, error: 'email', message: 'That email does not look right.' };
  if (!goal) return { ok: false, error: 'goal', message: 'Tell us the goal you are working towards.' };
  if (currentDay_(Date.now()) > DAYS) return { ok: false, error: 'ended', message: 'This challenge has ended.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'busy', message: 'Lots of people joining right now. Try again in a moment.' };
  let slot, code, rowNum;
  try {
    if (findByEmail_(email)) {
      return { ok: false, error: 'already', message: 'This email has already joined. Use "Already joined?" below to check in.' };
    }
    const sh = sheet_(P_SHEET);
    // next free slot (safe even if you delete a test row)
    slot = rows_(P_SHEET).reduce(function (m, r) { const s = Number(r[P.slot]); return isNaN(s) ? m : Math.max(m, s + 1); }, 0);
    code = newCode_();
    sh.appendRow([new Date(), slot, nickname, email, goal, code, 'pending']);
    rowNum = sh.getLastRow();
    SpreadsheetApp.flush();
    bust_();
  } finally {
    lock.releaseLock();
  }
  try {
    if (MailApp.getRemainingDailyQuota() > 0) {
      sendConfirmation_(nickname, email, goal, code);
      sheet_(P_SHEET).getRange(rowNum, P.status + 1).setValue('sent');
    }
  } catch (err) { /* stays pending; the hourly trigger retries */ }
  return { ok: true, slot: slot, nickname: nickname, code: code };
}

function verify_(b) {
  const email = cleanEmail_(b.email);
  const code = cleanText_(b.code, 10).toUpperCase();
  const f = findByEmail_(email);
  if (!f || String(f.row[P.code]).toUpperCase() !== code) {
    return { ok: false, error: 'auth', message: 'That email and code do not match.' };
  }
  return { ok: true, slot: Number(f.row[P.slot]), nickname: String(f.row[P.nick]) };
}

function checkin_(b) {
  const v = verify_(b);
  if (!v.ok) return v;
  const now = Date.now();
  const day = currentDay_(now);
  if (day < 1) return { ok: false, error: 'not_started', message: 'Check-ins open when the challenge starts.' };
  if (day > DAYS) return { ok: false, error: 'ended', message: 'The challenge has ended.' };
  const note = cleanText_(b.note, 280);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'busy', message: 'Busy right now. Try again in a moment.' };
  try {
    const done = rows_(C_SHEET).some(function (r) { return Number(r[C.slot]) === v.slot && Number(r[C.day]) === day; });
    if (done) return { ok: true, day: day, slot: v.slot, already: true };
    sheet_(C_SHEET).appendRow([new Date(), v.slot, v.nickname, day, note]);
    SpreadsheetApp.flush();
    bust_();
  } finally {
    lock.releaseLock();
  }
  return { ok: true, day: day, slot: v.slot };
}

function resend_(b) {
  const email = cleanEmail_(b.email);
  const generic = { ok: true, message: 'If that email has joined, your code is on its way. Check your inbox and spam.' };
  if (!validEmail_(email)) return generic;
  const cache = CacheService.getScriptCache();
  if (cache.get('resend:' + email)) return generic;
  cache.put('resend:' + email, '1', 600);
  const f = findByEmail_(email);
  if (f && MailApp.getRemainingDailyQuota() > 0) {
    sendConfirmation_(String(f.row[P.nick]), email, String(f.row[P.goal]), String(f.row[P.code]));
  }
  return generic;
}

// Retries confirmations that could not be sent (for example, Gmail's daily sending limit). Runs hourly.
function sendPendingEmails() {
  const sh = sheet_(P_SHEET);
  const rows = rows_(P_SHEET);
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][P.status]) !== 'pending') continue;
    if (MailApp.getRemainingDailyQuota() < 1) break;
    try {
      sendConfirmation_(String(rows[i][P.nick]), String(rows[i][P.email]), String(rows[i][P.goal]), String(rows[i][P.code]));
      sh.getRange(i + 2, P.status + 1).setValue('sent');
    } catch (err) { /* try again next hour */ }
  }
}

// ===== CONFIRMATION EMAIL =====
function sendConfirmation_(nickname, email, goal, code) {
  const subject = "You're in 21 in 21. Your piece of the bulb is lit";
  const startText = 'Monday, December 7 at 12:00 AM Central';
  const pageLink = PAGE_URL ? '<a href="' + esc_(PAGE_URL) + '" style="color:#6C4BD8;font-weight:600">the challenge page</a>' : 'the challenge page';
  const chat = GROUP_CHAT_URL
    ? '<p style="margin:0 0 16px">Join the group chat for daily reminders: <a href="' + esc_(GROUP_CHAT_URL) + '" style="color:#6C4BD8;font-weight:600">join here</a>.</p>'
    : '';
  const ig = INSTAGRAM_HANDLE ? ' on Instagram (@' + esc_(INSTAGRAM_HANDLE) + ')' : ' on Instagram';

  const html =
    '<div style="font-family:Helvetica,Arial,sans-serif;font-size:16px;line-height:1.55;color:#1d1a26;max-width:520px">' +
    '<p style="margin:0 0 16px">Hi ' + esc_(nickname) + ',</p>' +
    '<p style="margin:0 0 16px">You\'re in. Your piece of the bulb is lit, and it has your name on it.</p>' +
    '<p style="margin:0 0 6px"><b>Your goal for the next 21 days:</b></p>' +
    '<p style="margin:0 0 16px;padding:12px 14px;background:#F6F2FF;border-left:3px solid #FFC94D">' + esc_(goal) + '</p>' +
    '<p style="margin:0 0 6px"><b>How it works</b></p>' +
    '<ol style="margin:0 0 16px;padding-left:20px">' +
    '<li>The challenge starts ' + startText + '.</li>' +
    '<li>Every day, put 21 focused minutes into your goal.</li>' +
    '<li>Log it on ' + pageLink + ' before midnight Central. Your piece lights up for that day.</li>' +
    '<li>Miss the window and that day stays dark. There is no catching up later, so log it the same day.</li>' +
    '</ol>' +
    '<p style="margin:0 0 6px"><b>Your check-in code</b></p>' +
    '<p style="margin:0 0 6px;font-size:26px;letter-spacing:4px;font-weight:700;color:#6C4BD8">' + esc_(code) + '</p>' +
    '<p style="margin:0 0 16px;font-size:14px;color:#5b5670">Keep this email. You need this code with your email to check in from a new phone or browser.</p>' +
    chat +
    '<p style="margin:0 0 16px">We go live' + ig + ' during the challenge. Starting December 2, I\'ll email you each day as we count down to day 1.</p>' +
    '<p style="margin:0 0 4px">See you on the 7th,</p>' +
    '<p style="margin:0">' + esc_(SIGN_OFF) + '</p>' +
    '</div>';

  const text =
    'Hi ' + nickname + ',\n\n' +
    "You're in. Your piece of the bulb is lit, and it has your name on it.\n\n" +
    'Your goal for the next 21 days: ' + goal + '\n\n' +
    'How it works:\n' +
    '1. The challenge starts ' + startText + '.\n' +
    '2. Every day, put 21 focused minutes into your goal.\n' +
    '3. Log it on the challenge page' + (PAGE_URL ? ' (' + PAGE_URL + ')' : '') + ' before midnight Central. Your piece lights up for that day.\n' +
    '4. Miss the window and that day stays dark. There is no catching up later.\n\n' +
    'Your check-in code: ' + code + '\n' +
    'Keep this email. You need this code with your email to check in from a new phone or browser.\n\n' +
    (GROUP_CHAT_URL ? 'Group chat for daily reminders: ' + GROUP_CHAT_URL + '\n\n' : '') +
    "Starting December 2, I'll email you each day as we count down to day 1.\n\n" +
    'See you on the 7th,\n' + SIGN_OFF;

  MailApp.sendEmail({ to: email, subject: subject, body: text, htmlBody: html, name: HOST_NAME });
}
