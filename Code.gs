// Google Sheet > Extensions > Apps Script
var SITE = 'https://fimegamingfimegamine-wq.github.io/rftopupbd/';
var ADMIN_USERNAME = 'Rohim';
var ADMIN_PASSWORD = 'rohimrohim12';
var HEAD = {
  Orders: ['সময়', 'Status', 'Gmail', 'প্যাকেজ', 'দাম', 'UID', 'ID'],
  Deposits: ['সময়', 'Status', 'Gmail', 'টাকা', 'মাধ্যম', 'প্রেরক', 'TrxID'],
  Sessions: ['Session', 'Gmail', 'মেয়াদ'],
  Users: ['Gmail', 'নাম', 'প্রথম লগইন', 'শেষ লগইন', 'Banned']
};
var STATUS = { Orders: ['Pending', 'Done', 'Cancelled'], Deposits: ['Pending', 'Approved', 'Rejected'] };

function doPost(e) {
  var lock = LockService.getScriptLock();
  var out;
  try {
    var d = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    out = handle(d);
  } catch (err) {
    out = { error: 'সার্ভারে সমস্যা হয়েছে, আবার চেষ্টা করুন।' };
    console.error(err);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function config() {
  return JSON.parse(UrlFetchApp.fetch(SITE + 'config.json?t=' + Date.now()).getContentText());
}

function sheet(name) {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var s = book.getSheetByName(name);
  if (!s) { s = book.insertSheet(name); s.appendRow(HEAD[name]); }
  return s;
}

function rows(name) { return sheet(name).getDataRange().getValues().slice(1); }

function add(name, row) {
  var s = sheet(name);
  s.appendRow(row.map(function (v) { return typeof v === 'string' ? "'" + v.slice(0, 100) : v; }));
  if (STATUS[name]) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUS[name], true).build();
    s.getRange(s.getLastRow(), 2).setDataValidation(rule);
  }
}

function login(idToken) {
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
  var t = JSON.parse(r.getContentText());
  var currentConfig = config();
  if (r.getResponseCode() !== 200 || t.aud !== currentConfig.clientId || String(t.email_verified) !== 'true') {
    return { error: 'লগইন যাচাই হয়নি।' };
  }
  var session = Utilities.getUuid() + Utilities.getUuid();
  add('Sessions', [session, t.email, Date.now() + 30 * 86400000]);
  saveUser(t.email, t.name || '');
  return { session: session, email: t.email, name: t.name || t.email };
}

function wallet(email) {
  var mine = function (r) { return r[2] === email; };
  var dep = rows('Deposits').filter(mine);
  var ord = rows('Orders').filter(mine);
  var balance = 0;
  dep.forEach(function (r) { if (r[1] === 'Approved') balance += Number(r[3]) || 0; });
  ord.forEach(function (r) { if (r[1] !== 'Cancelled') balance -= Number(r[4]) || 0; });
  var day = function (v) { return Utilities.formatDate(new Date(v), 'Asia/Dhaka', 'dd MMM, hh:mm a'); };
  return {
    balance: balance,
    orders: ord.slice(-30).reverse().map(function (r) { return { time: day(r[0]), status: r[1], pack: String(r[3]), price: r[4], uid: String(r[5]) }; }),
    deposits: dep.slice(-30).reverse().map(function (r) { return { time: day(r[0]), status: r[1], amount: r[3], trx: String(r[6]) }; })
  };
}

function notify(subject, text) {
  try { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, text); } catch (err) { console.error(err); }
}

function handle(d) {
  if (d.action === 'login') return login(d.idToken);
  if (String(d.action).indexOf('admin') === 0) return admin(d);
  var s = rows('Sessions').filter(function (r) { return r[0] === d.session && Number(r[2]) > Date.now(); })[0];
  if (!s) return { error: 'login' };
  var email = s[1];
  if (d.action !== 'data' && rows('Users').some(function (r) { return r[0] === email && r[4] === 'Yes'; })) {
    return { error: 'আপনার অ্যাকাউন্ট বন্ধ আছে। সাপোর্টে যোগাযোগ করুন।' };
  }

  if (d.action === 'deposit') {
    var amount = Number(d.amount);
    var trx = String(d.trx).toUpperCase();
    if (!(amount >= 10 && amount <= 25000) || !/^01\d{9}$/.test(d.from) || !/^[A-Z0-9]{6,20}$/.test(trx)) return { error: 'তথ্য ঠিক নেই।' };
    if (rows('Deposits').some(function (r) { return String(r[6]).toUpperCase() === trx; })) return { error: 'এই TrxID আগেই জমা হয়েছে।' };
    add('Deposits', [new Date(), 'Pending', email, amount, d.method === 'নগদ' ? 'নগদ' : 'বিকাশ', String(d.from), trx]);
    notify('অ্যাড মানি অনুরোধ ৳' + amount, email + '\nপ্রেরক: ' + d.from + '\nTrxID: ' + trx + '\nটাকা মিলিয়ে Sheet-এ Approved করুন।');
  }

  if (d.action === 'order') {
    if (rows('Orders').some(function (r) { return String(r[6]) === String(d.id); })) return wallet(email);
    var cat = config().cats[d.cat];
    var pack = cat && cat.packs[d.index];
    if (!pack || Number(pack[1]) !== Number(d.price)) return { error: 'দাম বদলেছে। অ্যাপ বন্ধ করে আবার খুলুন।' };
    if (!/^\d{6,12}$/.test(d.uid)) return { error: 'UID ঠিক নেই।' };
    if (wallet(email).balance < Number(pack[1])) return { error: 'ব্যালেন্স কম। আগে অ্যাড মানি করুন।' };
    add('Orders', [new Date(), 'Pending', email, String(pack[0]), Number(pack[1]), String(d.uid), String(d.id)]);
    notify('নতুন টপ আপ অর্ডার', email + '\n' + pack[0] + ' ৳' + pack[1] + '\nUID: ' + d.uid);
  }
  return wallet(email);
}

function test() {
  Object.keys(HEAD).forEach(sheet);
  config();
  notify('RF Top Up', 'নোটিফিকেশন চালু আছে।');
}

var REPO = 'fimegamingfimegamine-wq/rftopupbd';

function saveUser(email, name) {
  var s = sheet('Users');
  var found = rows('Users').map(function (r) { return r[0]; }).indexOf(email);
  if (found < 0) return s.appendRow([email, "'" + String(name).slice(0, 100), new Date(), new Date(), '']);
  s.getRange(found + 2, 4).setValue(new Date());
}

function github(method, body, raw) {
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('GITHUB_TOKEN Script Property সেট করা নেই।');
  var res = UrlFetchApp.fetch('https://api.github.com/repos/' + REPO + '/contents/config.json', {
    method: method,
    muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token, Accept: raw ? 'application/vnd.github.raw+json' : 'application/vnd.github+json' },
    payload: body ? JSON.stringify(body) : null
  });
  var code = res.getResponseCode();
  if (code === 404 && method === 'get') return null;
  if (code >= 300) throw new Error('GitHub ' + code + ' ' + res.getContentText());
  return JSON.parse(res.getContentText());
}

function admin(d) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('ADMIN_KEY') || ADMIN_PASSWORD;
  if (!key || d.key !== key) return { error: 'পাসওয়ার্ড ভুল।' };

  if (d.action === 'adminStatus') {
    var name = d.type === 'Deposits' ? 'Deposits' : 'Orders';
    var list = rows(name);
    for (var i = 0; i < list.length; i++) {
      if (String(list[i][6]) !== String(d.id)) continue;
      if (list[i][1] !== 'Pending') return { error: 'এটা আগেই ' + list[i][1] + ' করা হয়েছে। রিফ্রেশ করুন।' };
      if (STATUS[name].indexOf(d.status) < 0) return { error: 'ভুল Status' };
      sheet(name).getRange(i + 2, 2).setValue(d.status);
      return { ok: true };
    }
    return { error: 'পাওয়া যায়নি।' };
  }

  if (d.action === 'adminBan') {
    var n = rows('Users').map(function (r) { return r[0]; }).indexOf(d.email);
    if (n < 0) return { error: 'ইউজার পাওয়া যায়নি।' };
    sheet('Users').getRange(n + 2, 5).setValue(d.ban ? 'Yes' : '');
    return { ok: true };
  }

  if (d.action === 'adminConfig') return { config: github('get', null, true) };

  if (d.action === 'adminSave') {
    if (!d.config || !d.config.cats) return { error: 'তথ্য ঠিক নেই।' };
    d.config.orderUrl = ScriptApp.getService().getUrl();
    var old = github('get');
    var text = JSON.stringify(d.config, null, 2);
    github('put', { message: 'admin update', content: Utilities.base64Encode(text, Utilities.Charset.UTF_8), sha: old ? old.sha : undefined });
    return { ok: true };
  }

  var time = function (v) { return v ? Utilities.formatDate(new Date(v), 'Asia/Dhaka', 'dd MMM, hh:mm a') : ''; };
  var orders = rows('Orders').map(function (r) { return { time: time(r[0]), status: r[1], email: r[2], pack: String(r[3]), price: Number(r[4]), uid: String(r[5]), id: String(r[6]) }; }).reverse();
  var deposits = rows('Deposits').map(function (r) { return { time: time(r[0]), status: r[1], email: r[2], amount: Number(r[3]), method: r[4], from: String(r[5]), id: String(r[6]) }; }).reverse();
  var users = {};
  var get = function (e) { return users[e] || (users[e] = { email: e, name: '', last: '', banned: false, uids: [], saved: false }); };
  rows('Users').forEach(function (r) { var u = get(r[0]); u.name = String(r[1]); u.last = time(r[3]); u.banned = r[4] === 'Yes'; u.saved = true; });
  rows('Sessions').forEach(function (r) { get(r[1]); });
  deposits.forEach(function (x) { get(x.email); });
  orders.forEach(function (x) { var u = get(x.email); if (u.uids.indexOf(x.uid) < 0) u.uids.push(x.uid); });
  return { orders: orders, deposits: deposits, users: Object.keys(users).map(function (k) { return users[k]; }) };
}
