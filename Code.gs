/**
 * DOCUMENT AUTOMATION SYSTEM (Google Sheets + Apps Script)
 *
 *   form filled in > checked > approved if required > PDF created > saved in Drive > sent by email
 *
 * Sections: 1 Configuration, 2 Calculations, 3 Data layer, 4 Security, 5 Templates,
 * 6 PDF and email, 7 Documents, 8 Public form and verification, 9 Users and settings,
 * 10 Dashboard numbers, 11 Web app, 12 Sheet setup, 13 Demo data, 14 Scheduled work
 *
 * SECURITY NOTE: in Apps Script every function whose name does not end in "_"
 * can be called by anyone who opens the web app. Such functions must check the
 * caller themselves (requireOwner_, requireTrigger_ or the api login check).
 */

/* ===================== 1. CONFIGURATION ===================== */

// Column types: s = text, n = number, t = date and time
var SCHEMA = {
  Documents: 'Doc_No:s,Template_ID:s,Type:s,Recipient:s,Email:s,Amount:n,Status:s,Source:s,Created_By:s,Created_On:t,Decided_By:s,Decided_On:t,Sent_On:t,Tries:n,Note:s,File_ID:s,Verify_Code:s,Data:s',
  Templates: 'Template_ID:s,Name:s,Prefix:s,Layout:s,Colour:s,Release:s,Public_Form:s,Subject:s,Message:s,Body:s,Fields:s,Active:s',
  Users: 'User_ID:s,Name:s,Role:s,Email:s,Active:s,Access:s',
  Settings: 'Key:s,Value:s,Note:s',
  Activity_Log: 'Time:t,User_ID:s,Action:s,Record:s,Detail:s'
};
var COLS = (function () {
  var out = {};
  Object.keys(SCHEMA).forEach(function (tab) {
    out[tab] = SCHEMA[tab].split(',').map(function (c) { var p = c.split(':'); return { key: p[0], type: p[1] }; });
  });
  return out;
})();
var ROLES = ['ADMIN', 'MANAGER', 'STAFF', 'VIEWER'];
// Pending Approval > Queued > Sending > Sent. Created: no email address was given. Sending that stays: the run was cut off.
var STATUSES = ['Pending Approval', 'Queued', 'Sending', 'Sent', 'Created', 'Failed', 'Rejected', 'Void'];
var RELEASE = ['Automatic', 'Approval'];
var PUBLIC_FORM = ['Off', 'Review', 'Automatic'];
var LAYOUTS = ['Document', 'Certificate'];
var FIELD_TYPES = ['name', 'email', 'text', 'area', 'number', 'money', 'percent', 'date', 'select', 'items'];
var RESERVED = ['Document No', 'Date', 'Company', 'Total', 'Total in Words', 'Verification Code'];
var MAX_TRIES = 3, BULK_LIMIT = 200, QUOTA_RESERVE = 5;
var PUBLIC_PER_HOUR = 30, PUBLIC_PER_EMAIL = 3;

var DEFAULT_SETTINGS = [
  ['Company_Name', 'My Company', 'Displayed in the web app, on documents and in emails'],
  ['Address', '', 'Displayed on every document'],
  ['Phone', '', 'Displayed on every document'],
  ['Email', '', 'Displayed on every document'],
  ['Currency', 'INR', 'Displayed before every amount'],
  ['Footer_Note', 'This is a computer-generated document.', 'Last line of every document'],
  ['Reply_To', '', 'Replies from recipients go to this address. Empty: the owner of the sheet'],
  ['Copy_To', '', 'A blind copy of every email goes to this address. Empty: no copy'],
  ['Web_App_URL', '', 'Link ending in /exec. Empty: detected when the web app is opened'],
  ['Session_Hours', '6', 'Session duration in hours (1 to 6)']
];

/** Added by Setup only when the Templates tab is empty. Everything can be changed in the web app. */
var DEFAULT_TEMPLATES = [
  {
    Name: 'Quotation', Prefix: 'QT', Layout: 'Document', Colour: '#1f4fb8', Release: 'Approval', Public_Form: 'Review',
    Fields: [['Customer Name', 'name', 1], ['Customer Email', 'email', 1], ['Organisation', 'text', 0], ['Items', 'items', 1], ['Tax %', 'percent', 0], ['Valid Until', 'date', 1], ['Notes', 'area', 0]],
    Subject: 'Quotation {{Document No}} from {{Company}}',
    Message: 'Dear {{Customer Name}},\n\nThank you for your interest. Please find attached our quotation {{Document No}} for a total of {{Total}}.\n\nThe quotation is valid until {{Valid Until}}. Please let us know if you have any questions.\n\nKind regards,\n{{Company}}',
    Body: 'To: **{{Customer Name}}**\n{{Organisation}}\n\nThank you for the opportunity to submit this quotation. The details are set out below.\n\n{{Items}}\n\nAmount in words: **{{Total in Words}}**\n\n## Terms\n- This quotation is valid until {{Valid Until}}.\n- Work begins after written confirmation of the order.\n\n## Notes\n{{Notes}}'
  },
  {
    Name: 'Payment Receipt', Prefix: 'RC', Layout: 'Document', Colour: '#13703c', Release: 'Automatic', Public_Form: 'Off',
    Fields: [['Received From', 'name', 1], ['Email', 'email', 0], ['Amount', 'money', 1], ['Payment Mode', 'select', 1, 'Bank transfer, UPI, Cheque, Cash, Card'], ['Reference No', 'text', 0], ['Towards', 'text', 1]],
    Subject: 'Payment receipt {{Document No}}',
    Message: 'Dear {{Received From}},\n\nWe confirm receipt of {{Amount}}. Your receipt {{Document No}} is attached for your records.\n\nThank you,\n{{Company}}',
    Body: 'Received with thanks from **{{Received From}}** the sum of **{{Amount}}**.\n\nAmount in words: **{{Total in Words}}**\n\n## Payment Details\nPayment mode: {{Payment Mode}}\nReference: {{Reference No}}\nTowards: {{Towards}}'
  },
  {
    Name: 'Certificate', Prefix: 'CT', Layout: 'Certificate', Colour: '#8a5a00', Release: 'Automatic', Public_Form: 'Off',
    Fields: [['Participant Name', 'name', 1], ['Email', 'email', 0], ['Course', 'text', 1], ['Completion Date', 'date', 1], ['Grade', 'text', 0]],
    Subject: 'Your certificate: {{Course}}',
    Message: 'Dear {{Participant Name}},\n\nCongratulations on completing {{Course}}. Your certificate is attached.\n\nBest wishes,\n{{Company}}',
    Body: 'This is to certify that\n\n## {{Participant Name}}\n\nhas successfully completed the course\n\n**{{Course}}**\n\non {{Completion Date}}\n\nGrade: {{Grade}}'
  },
  {
    Name: 'Offer Letter', Prefix: 'OL', Layout: 'Document', Colour: '#5b2fb0', Release: 'Approval', Public_Form: 'Off',
    Fields: [['Candidate Name', 'name', 1], ['Candidate Email', 'email', 1], ['Position', 'text', 1], ['Annual Salary', 'money', 1], ['Joining Date', 'date', 1], ['Work Location', 'text', 1], ['Reporting To', 'text', 0]],
    Subject: 'Offer of employment: {{Position}}',
    Message: 'Dear {{Candidate Name}},\n\nWe are pleased to offer you the position of {{Position}} at {{Company}}. Your offer letter is attached.\n\nPlease confirm your acceptance by replying to this email.\n\nKind regards,\n{{Company}}',
    Body: 'Dear **{{Candidate Name}}**,\n\nWe are pleased to offer you the position of **{{Position}}** at {{Company}}.\n\n## Terms of the Offer\n- Annual salary: {{Annual Salary}}\n- Date of joining: {{Joining Date}}\n- Work location: {{Work Location}}\n- Reporting to: {{Reporting To}}\n\nPlease confirm your acceptance in writing before the date of joining. We look forward to welcoming you to the team.\n\nYours sincerely,\n**{{Company}}**'
  },
  {
    Name: 'Service Request', Prefix: 'SR', Layout: 'Document', Colour: '#0b6b78', Release: 'Automatic', Public_Form: 'Automatic',
    Fields: [['Full Name', 'name', 1], ['Email', 'email', 1], ['Phone', 'text', 1], ['Service', 'select', 1, 'Installation, Repair, Annual maintenance, Consultation'], ['Preferred Date', 'date', 0], ['Details', 'area', 1]],
    Subject: 'Service request {{Document No}} received',
    Message: 'Dear {{Full Name}},\n\nThank you for contacting us. We have registered your request as {{Document No}}. A confirmation is attached.\n\nKind regards,\n{{Company}}',
    Body: 'Dear **{{Full Name}}**,\n\nWe confirm that your service request has been registered.\n\n## Request Details\nService: **{{Service}}**\nPreferred date: {{Preferred Date}}\nPhone: {{Phone}}\n\n## Description\n{{Details}}\n\nOur team will contact you to confirm the appointment.'
  }
];

/* ===================== 2. CALCULATIONS (no Google services) ===================== */
function addDays_(ymd, n) {
  var p = ymd.split('-');
  return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n)).toISOString().slice(0, 10);
}
function percent_(part, total) { return total ? Math.round(part * 100 / total) : null; }
function round2_(n) { return Math.round((Number(n) + 1e-9) * 100) / 100; }
function same_(a) { return String(a).toLowerCase().replace(/[^a-z0-9]/g, ''); }

/* --- SHA-256 and PBKDF2. Written here because Apps Script has no slow password hash. --- */
var SHA_K_ = [], SHA_H_ = [];
(function () {
  var n = 2, found = 0;
  function frac(x) { return ((x - Math.floor(x)) * 4294967296) | 0; }
  while (found < 64) {
    var prime = true;
    for (var f = 2; f * f <= n; f++) if (n % f === 0) { prime = false; break; }
    if (prime) {
      if (found < 8) SHA_H_.push(frac(Math.pow(n, 1 / 2)));
      SHA_K_.push(frac(Math.pow(n, 1 / 3)));
      found++;
    }
    n++;
  }
})();
var SHA_W_ = new Int32Array(64);
function shaBlock_(state, m) { // state: 8 words, m: 16 words. Returns the new state
  var w = SHA_W_, i, a = state[0], b = state[1], c = state[2], d = state[3],
    e = state[4], f = state[5], g = state[6], h = state[7];
  for (i = 0; i < 64; i++) {
    if (i < 16) w[i] = m[i];
    else {
      var x = w[i - 15], y = w[i - 2];
      w[i] = (w[i - 16] + w[i - 7] +
        ((x >>> 7 | x << 25) ^ (x >>> 18 | x << 14) ^ (x >>> 3)) +
        ((y >>> 17 | y << 15) ^ (y >>> 19 | y << 13) ^ (y >>> 10))) | 0;
    }
    var t1 = (h + ((e >>> 6 | e << 26) ^ (e >>> 11 | e << 21) ^ (e >>> 25 | e << 7)) +
      ((e & f) ^ (~e & g)) + SHA_K_[i] + w[i]) | 0;
    var t2 = (((a >>> 2 | a << 30) ^ (a >>> 13 | a << 19) ^ (a >>> 22 | a << 10)) +
      ((a & b) ^ (a & c) ^ (b & c))) | 0;
    h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
  }
  return [(state[0] + a) | 0, (state[1] + b) | 0, (state[2] + c) | 0, (state[3] + d) | 0,
    (state[4] + e) | 0, (state[5] + f) | 0, (state[6] + g) | 0, (state[7] + h) | 0];
}
function utf8_(s) {
  return unescape(encodeURIComponent(s)).split('').map(function (c) { return c.charCodeAt(0); });
}
function shaBytes_(bytes, state, before) { // before: bytes already inside state
  var len = bytes.length, b = bytes.concat([128]);
  while (b.length % 64 !== 56) b.push(0);
  var bits = (len + (before || 0)) * 8;
  b.push(0, 0, 0, 0, bits >>> 24 & 255, bits >>> 16 & 255, bits >>> 8 & 255, bits & 255);
  var st = state || SHA_H_;
  for (var i = 0; i < b.length; i += 64) {
    var m = [];
    for (var j = 0; j < 64; j += 4) m.push(b[i + j] << 24 | b[i + j + 1] << 16 | b[i + j + 2] << 8 | b[i + j + 3]);
    st = shaBlock_(st, m);
  }
  return st;
}
function hex_(words) {
  return words.map(function (w) { return ('00000000' + (w >>> 0).toString(16)).slice(-8); }).join('');
}
function sha256_(text) { return hex_(shaBytes_(utf8_(text))); }
function pbkdf2_(password, salt, rounds) {
  var key = utf8_(password);
  if (key.length > 64) {
    key = shaBytes_(key).reduce(function (a, w) { return a.concat([w >>> 24, w >>> 16 & 255, w >>> 8 & 255, w & 255]); }, []);
  }
  while (key.length < 64) key.push(0);
  function pad(x) {
    var m = [];
    for (var j = 0; j < 64; j += 4) m.push((key[j] ^ x) << 24 | (key[j + 1] ^ x) << 16 | (key[j + 2] ^ x) << 8 | (key[j + 3] ^ x));
    return shaBlock_(SHA_H_, m);
  }
  var inner = pad(0x36), outer = pad(0x5c);
  function finish(st) { return shaBlock_(outer, st.concat([-2147483648, 0, 0, 0, 0, 0, 0, 768])); }
  var u = finish(shaBytes_(utf8_(salt).concat([0, 0, 0, 1]), inner, 64)), out = u.slice();
  for (var r = 1; r < rounds; r++) {
    u = finish(shaBlock_(inner, u.concat([-2147483648, 0, 0, 0, 0, 0, 0, 768])));
    for (var k = 0; k < 8; k++) out[k] ^= u[k];
  }
  return hex_(out);
}
function sameText_(a, b) { // takes the same time wherever the difference is
  var diff = a.length ^ b.length;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i % (b.length || 1));
  return diff === 0;
}
/** 1234567.5 becomes "12,34,567.50". */
function amount_(n) {
  var p = Math.abs(Number(n) || 0).toFixed(2).split('.'), a = p[0], tail = a.slice(-3), front = a.slice(0, -3);
  return (n < 0 ? '-' : '') + (front ? front.replace(/\B(?=(\d\d)+$)/g, ',') + ',' : '') + tail + '.' + p[1];
}
/** Whole amount in words, Indian system (lakh, crore). */
function words_(n) {
  var one = ' One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve Thirteen Fourteen Fifteen Sixteen Seventeen Eighteen Nineteen'.split(' '), ten = '  Twenty Thirty Forty Fifty Sixty Seventy Eighty Ninety'.split(' ');
  function small(x) { return x < 20 ? one[x] : ten[Math.floor(x / 10)] + (x % 10 ? ' ' + one[x % 10] : ''); }
  function all(x) {
    var out = [];
    [[10000000, 'Crore'], [100000, 'Lakh'], [1000, 'Thousand'], [100, 'Hundred']].forEach(function (s) {
      var q = Math.floor(x / s[0]);
      if (q) { out.push((q < 100 ? small(q) : all(q)) + ' ' + s[1]); x -= q * s[0]; }
    });
    if (x) out.push(small(x));
    return out.join(' ');
  }
  var cents = Math.round(n * 100), whole = Math.floor(cents / 100), rest = cents % 100;
  return (whole ? all(whole) : 'Zero') + (rest ? ' and ' + ('0' + rest).slice(-2) + '/100' : '') + ' Only';
}
function longDate_(ymd) {
  var p = ymd.split('-');
  return Number(p[2]) + ' ' + 'January February March April May June July August September October November December'.split(' ')[p[1] - 1] + ' ' + p[0];
}
/** Subtotal, tax and total of the line items. */
function totals_(items, tax) {
  var sub = round2_(items.reduce(function (a, i) { return a + round2_(i.qty * i.rate); }, 0)), t = round2_(sub * (Number(tax) || 0) / 100);
  return { sub: sub, tax: t, total: round2_(sub + t) };
}

/* ===================== 3. DATA LAYER ===================== */

/** An error whose message is safe to show to the user. */
function fail_(message, code) {
  var e = new Error(message);
  e.isUserError = true;
  e.code = code || 'INVALID';
  throw e;
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function props_() { return PropertiesService.getScriptProperties(); }
function toYmd_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function today_() { return toYmd_(new Date()); }

function toCell_(v, type) {
  if (v === '' || v === null || v === undefined) return '';
  if (type === 'n') return Number(v);
  if (type === 'd') { var p = String(v).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  if (type === 't') { // a time that was read as text goes back as a real time
    var m = /^(\d{4})-(\d\d)-(\d\d) (\d\d):(\d\d)$/.exec(v);
    return m ? new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]) : v;
  }
  return "'" + String(v); // the apostrophe stops text such as =IMPORTXML(...) from running
}
function fromCell_(v, type) {
  if (v === '' || v === null || v === undefined) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), type === 't' ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  if (type === 'n') return Number(v) || 0;
  return String(v);
}
function sheet_(tab) {
  var sh = ss_().getSheetByName(tab);
  if (!sh) throw new Error('Tab missing: ' + tab + '. Run Automation > 1. Setup.');
  return sh;
}
/** All rows as objects. _row is the sheet row number. */
var MEMO_ = {}; // tabs already read in this request. Emptied after every write and when a lock is taken
function read_(tab) { return MEMO_[tab] || (MEMO_[tab] = readSheet_(tab)); }
function readSheet_(tab) {
  var sh = sheet_(tab), cols = COLS[tab], last = sh.getLastRow();
  var values = sh.getRange(1, 1, Math.max(last, 1), cols.length).getValues();
  cols.forEach(function (c, i) {
    if (values[0][i] !== c.key) throw new Error('Column changed in ' + tab + ': expected ' + c.key + '. Run Automation > 1. Setup.');
  });
  var out = [];
  for (var r = 1; r < values.length; r++) {
    if (values[r][0] === '') continue;
    var o = { _row: r + 1 };
    for (var c = 0; c < cols.length; c++) o[cols[c].key] = fromCell_(values[r][c], cols[c].type);
    out.push(o);
  }
  return out;
}
function rowOf_(tab, o) {
  return COLS[tab].map(function (c) { return toCell_(o[c.key], c.type); });
}
function append_(tab, list) {
  list = Array.isArray(list) ? list : [list];
  if (!list.length) return;
  delete MEMO_[tab];
  var sh = sheet_(tab), start = sh.getLastRow() + 1, missing = start + list.length - 1 - sh.getMaxRows();
  if (missing > 0) sh.insertRowsAfter(sh.getMaxRows(), missing + 200);
  sh.getRange(start, 1, list.length, COLS[tab].length)
    .setValues(list.map(function (o) { return rowOf_(tab, o); }));
}
function save_(tab, o) {
  delete MEMO_[tab];
  sheet_(tab).getRange(o._row, 1, 1, COLS[tab].length).setValues([rowOf_(tab, o)]);
}
function find_(list, key, value, label) {
  var hit = list.filter(function (o) { return o[key] === value; })[0];
  if (!hit) fail_((label || 'Record') + ' not found', 'NOT_FOUND');
  return hit;
}
/** Next number for a prefix. Call only while holding the lock. */
function nextId_(prefix) {
  var key = 'seq:' + prefix, n = Number(props_().getProperty(key) || 0) + 1;
  props_().setProperty(key, String(n));
  return prefix + '-' + ('0000' + n).slice(-Math.max(4, String(n).length));
}
function settings_() {
  var out = {};
  DEFAULT_SETTINGS.forEach(function (s) { out[s[0]] = s[1]; });
  read_('Settings').forEach(function (s) { if (s.Value !== '') out[s.Key] = s.Value; });
  return out;
}
function log_(user, action, record, detail) {
  append_('Activity_Log', { Time: new Date(), User_ID: user, Action: action, Record: record || '', Detail: String(detail || '').slice(0, 500) });
}
function withLock_(work) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) fail_('The system is busy. Please try again.', 'BUSY');
  MEMO_ = {};
  try {
    var result = work();
    SpreadsheetApp.flush();
    return result;
  } finally { lock.releaseLock(); }
}

/* --- input checks --- */
function text_(v, label, max, optional) {
  v = v === null || v === undefined ? '' : String(v).replace(/[\u0000-\u0008\u000b-\u001f]/g, ' ').trim();
  if (!v && !optional) fail_(label + ' is required');
  if (v.length > (max || 200)) fail_(label + ' is too long (maximum ' + (max || 200) + ' characters)');
  return v;
}
function number_(v, label, min, max) {
  if (v === '' || v === null || v === undefined || !isFinite(Number(v))) fail_(label + ' must be a number');
  v = Number(v);
  if (v < min || v > max) fail_(label + ' must be between ' + min + ' and ' + max);
  return v;
}
function date_(v, label) {
  v = String(v || '');
  if (!/^20\d\d-\d\d-\d\d$/.test(v) || isNaN(Date.parse(v)) || addDays_(v, 0) !== v) fail_(label + ' is not a valid date');
  return v;
}
function choice_(v, list, label) {
  if (list.indexOf(v) < 0) fail_(label + ' is not valid');
  return v;
}

/* ===================== 4. SECURITY ===================== */

var HASH_ROUNDS = 10000;
var MAX_FAILS = 5;
var LOCK_MINUTES = 15;
// Only for the first login and for demo users. The app shows a warning until it is changed.
var START_PASSWORD = '1234';

/**
 * Menu actions run only for a person who opened the sheet itself and may edit it.
 * A web app visitor is refused, because there the visitor and the script owner are different accounts.
 */
function requireOwner_() {
  var active = Session.getActiveUser().getEmail(), effective = Session.getEffectiveUser().getEmail();
  if (!active || active !== effective) throw new Error('Only the sheet owner can perform this action.');
}
/** Scheduled functions accept only a call that comes from a real trigger of this project. */
function requireTrigger_(e) {
  var id = e && e.triggerUid ? String(e.triggerUid) : '';
  var ok = id && ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === id; });
  if (!ok) requireOwner_();
}

/* Passwords live in Script Properties, never in a tab. */
function getCred_(uid) {
  var raw = props_().getProperty('cred:' + uid);
  return raw ? JSON.parse(raw) : null;
}
function putCred_(uid, cred) { props_().setProperty('cred:' + uid, JSON.stringify(cred)); }

function setPassword_(uid, password, mustChange, isStart) {
  var old = getCred_(uid), salt = Utilities.getUuid();
  putCred_(uid, {
    salt: salt, hash: pbkdf2_(password, salt, HASH_ROUNDS), rounds: HASH_ROUNDS,
    must: !!mustChange, start: !!isStart, fails: 0, until: 0,
    version: (old ? old.version : 0) + 1 // a new version ends all old logins
  });
}
function tempPassword_() {
  return 'Doc-' + Utilities.getUuid().replace(/-/g, '').slice(0, 11);
}
function endSessions_(uid) {
  var c = getCred_(uid);
  if (c) { c.version++; putCred_(uid, c); }
}
function checkNewPassword_(uid, p) {
  p = String(p || '');
  if (p.length < 6 || p.length > 100) fail_('The password must contain at least 6 characters');
  if (p.toLowerCase().indexOf(uid.toLowerCase()) >= 0) fail_('The password must not contain the user ID');
  if (/^(.)\1+$/.test(p) || /password|qwerty|12345|54321/i.test(p)) fail_('This password is too easy to guess. Please choose a stronger one');
  return p;
}

function login_(p) {
  var uid = String(p.user || '').trim().toLowerCase().slice(0, 60);
  var password = String(p.password || '').slice(0, 200);
  if (!uid || !password) fail_('Please enter your user ID and password');
  var cache = CacheService.getScriptCache(), wrong = 'Incorrect user ID or password';
  var tooMany = 'Too many unsuccessful attempts. Please try again after ' + LOCK_MINUTES + ' minutes.';
  // The attempt is counted before the password is checked, so parallel guesses cannot pass the limit.
  var cred = withLock_(function () {
    var c = getCred_(uid);
    if (!c) {
      var key = 'fail:' + sha256_(uid), n = Number(cache.get(key) || 0) + 1;
      cache.put(key, String(n), LOCK_MINUTES * 60);
      if (n > MAX_FAILS) fail_(tooMany, 'LOCKED');
      return null;
    }
    if (c.until > Date.now()) fail_(tooMany, 'LOCKED');
    if (c.until) { c.until = 0; c.fails = 0; }
    c.fails++;
    if (c.fails >= MAX_FAILS) c.until = Date.now() + LOCK_MINUTES * 60000;
    putCred_(uid, c);
    return c;
  });
  var hash = pbkdf2_(password, cred ? cred.salt : 'no-such-user', cred ? cred.rounds : HASH_ROUNDS);
  if (!cred || !sameText_(hash, cred.hash)) {
    if (cred && cred.until) withLock_(function () { log_(uid, 'LOGIN_LOCKED', uid, MAX_FAILS + ' wrong passwords'); });
    fail_(wrong);
  }
  var user = read_('Users').filter(function (u) { return u.User_ID === uid; })[0];
  if (!user || user.Active !== 'Yes') fail_(wrong);

  return withLock_(function () {
    var now = getCred_(uid);
    if (!now || now.version !== cred.version) fail_(wrong);
    now.fails = 0; now.until = 0;
    putCred_(uid, now);
    var token = Utilities.getUuid() + Utilities.getUuid();
    var hours = Math.min(6, Math.max(1, Number(settings_().Session_Hours) || 6));
    cache.put('sess:' + sha256_(token), JSON.stringify({ uid: uid, version: now.version, exp: Date.now() + hours * 3600000 }), hours * 3600);
    log_(uid, 'LOGIN', uid);
    return { token: token, me: profile_(user, now) };
  });
}

/** Reads the user again on every request, so a role change or block works at once. */
function sessionUser_(token) {
  var raw = token && CacheService.getScriptCache().get('sess:' + sha256_(String(token)));
  var s = raw ? JSON.parse(raw) : null, cred = s && getCred_(s.uid);
  if (!s || s.exp < Date.now() || !cred || cred.version !== s.version) fail_('Your session has expired. Please sign in again', 'LOGIN');
  var user = read_('Users').filter(function (u) { return u.User_ID === s.uid; })[0];
  if (!user || user.Active !== 'Yes' || ROLES.indexOf(user.Role) < 0) fail_('Your session has expired. Please sign in again', 'LOGIN');
  user.mustChange = cred.must;
  user.start = cred.start;
  return user;
}

/* --- who may do what --- */
// The admin ticks these for each user. The first list is pages, the second is powers.
var PAGE_PERMS = [['dashboard', 'Dashboard'], ['create', 'New Document'], ['documents', 'Documents'], ['approve', 'Approvals'], ['bulk', 'Bulk Create'], ['templates', 'Templates']];
var POWER_PERMS = [['alldocs', 'View documents of other users'], ['resend', 'Send documents again'], ['void', 'Void documents']];
var PERMS = PAGE_PERMS.concat(POWER_PERMS).map(function (p) { return p[0]; });
var ROLE_PERMS = { STAFF: ['create', 'documents', 'bulk', 'resend'], VIEWER: ['dashboard', 'documents', 'alldocs'] };
function defaultPerms_(role) {
  if (role === 'ADMIN' || role === 'MANAGER') return PERMS.slice();
  return PERMS.filter(function (p) { return (ROLE_PERMS[role] || []).indexOf(p) >= 0; });
}
/** Users, Settings and Activity Log are not in the list: they always belong to the ADMIN role only. */
function permsOf_(u) {
  if (u.Role === 'ADMIN' || !u.Access) return defaultPerms_(u.Role);
  var own = u.Access.split(',').map(function (x) { return x.trim(); });
  return PERMS.filter(function (p) { return own.indexOf(p) >= 0; });
}
function may_(u, p) { return permsOf_(u).indexOf(p) >= 0; }
function isAdmin_(u) { return u.Role === 'ADMIN'; }
function any_() { return true; }
function need_() { // one of the given permissions is enough
  var list = [].slice.call(arguments);
  return function (u) { return list.some(function (p) { return may_(u, p); }); };
}
/** Allowed users per action. Anything not listed here is refused. */
var ACCESS = {
  me: any_, logout: any_, changePassword: any_, alerts: any_, dashboard: need_('dashboard'),
  forms: need_('create', 'bulk'), preview: need_('create'), create: need_('create'), bulk: need_('bulk'), queueRun: need_('bulk', 'approve'),
  documents: need_('documents'), document: need_('documents', 'approve'), docGet: need_('documents'), resend: need_('resend'), voidDoc: need_('void'), pending: need_('approve'), decide: need_('approve'),
  templates: need_('templates'), templateSave: need_('templates'), templatePreview: need_('templates'),
  users: isAdmin_, userSave: isAdmin_, userReset: isAdmin_, activity: isAdmin_, settings: isAdmin_, settingsSave: isAdmin_
};
function profile_(u, cred) {
  var admin = isAdmin_(u), roles = {};
  if (admin) ROLES.forEach(function (r) { roles[r] = defaultPerms_(r); });
  return {
    id: u.User_ID, name: u.Name, role: u.Role, mustChange: cred ? cred.must : u.mustChange, start: !!(cred ? cred.start : u.start),
    company: settings_().Company_Name, perms: permsOf_(u).concat(admin ? ['users', 'activity', 'settings'] : []),
    can: Object.keys(ACCESS).filter(function (a) { return ACCESS[a](u); }),
    lists: { roles: ROLES, types: FIELD_TYPES, release: RELEASE, open: PUBLIC_FORM, layouts: LAYOUTS, reserved: RESERVED, statuses: STATUSES },
    pagePerms: admin ? PAGE_PERMS : [], powerPerms: admin ? POWER_PERMS : [], defaults: roles
  };
}

/* ===================== 5. TEMPLATES ===================== */

function fieldsOf_(t) { return JSON.parse(t.Fields); }
function holders_(text) { return (String(text).match(/\{\{[^{}]*\}\}/g) || []).map(function (x) { return x.slice(2, -2).trim(); }); }
function templateView_(t) {
  return { id: t.Template_ID, name: t.Name, prefix: t.Prefix, layout: t.Layout, colour: t.Colour, release: t.Release, open: t.Public_Form, subject: t.Subject, message: t.Message, body: t.Body, fields: fieldsOf_(t), active: t.Active === 'Yes' };
}
function templates_() {
  var used = {};
  read_('Documents').forEach(function (d) { used[d.Template_ID] = (used[d.Template_ID] || 0) + 1; });
  return { rows: read_('Templates').map(function (t) { var v = templateView_(t); v.used = used[t.Template_ID] || 0; return v; }), url: appUrl_() };
}
/** What a person needs to fill in a form. */
function forms_() {
  return { rows: read_('Templates').filter(function (t) { return t.Active === 'Yes'; }).map(function (t) { return { id: t.Template_ID, name: t.Name, colour: t.Colour, release: t.Release, fields: fieldsOf_(t) }; }) };
}
function getTemplate_(id, active) {
  var t = find_(read_('Templates'), 'Template_ID', String(id || ''), 'Template');
  if (active && t.Active !== 'Yes') fail_('This template is not active');
  return t;
}
/** Checks a template that comes from the editor and returns the row to be saved. */
function cleanTemplate_(p) {
  var seen = {}, count = { name: 0, email: 0, items: 0 };
  if (!Array.isArray(p.fields) || !p.fields.length || p.fields.length > 30) fail_('A template requires between 1 and 30 fields');
  var fields = p.fields.map(function (f) {
    var label = text_(f && f.label, 'Field name', 40), type = choice_(f.type, FIELD_TYPES, 'Field type'), key = label.toLowerCase();
    if (!/^[A-Za-z0-9][A-Za-z0-9 %\/.,'()&-]*$/.test(label)) fail_('The field name "' + label + '" contains characters that are not allowed');
    if (RESERVED.some(function (r) { return r.toLowerCase() === key; })) fail_('"' + label + '" is a system name. Please choose another field name');
    if (has_(seen, key)) fail_('The field name "' + label + '" is used twice');
    seen[key] = label;
    if (has_(count, type)) count[type]++;
    var out = { label: label, type: type, required: type === 'name' || !!f.required };
    if (type === 'select') {
      out.options = text_(f.options, 'Options of "' + label + '"', 600).split(',').map(function (x) { return x.trim(); }).filter(String);
      if (out.options.length < 2) fail_('"' + label + '" requires at least two options, separated by commas');
    }
    return out;
  });
  if (count.name !== 1) fail_('A template requires exactly one field of the type Recipient name');
  if (count.email > 1 || count.items > 1) fail_('A template can have only one email field and one line items field');
  var t = {
    Name: text_(p.name, 'Template name', 60), Prefix: text_(p.prefix, 'Number prefix', 6).toUpperCase(), Layout: choice_(p.layout, LAYOUTS, 'Layout'), Colour: text_(p.colour, 'Colour', 7),
    Release: choice_(p.release, RELEASE, 'Release'), Public_Form: choice_(p.open, PUBLIC_FORM, 'Public form'), Subject: text_(p.subject, 'Email subject', 150), Message: text_(p.message, 'Email message', 3000), Body: text_(p.body, 'Document text', 8000),
    Fields: JSON.stringify(fields), Active: p.active ? 'Yes' : 'No'
  };
  if (!/^[A-Z][A-Z0-9]{1,5}$/.test(t.Prefix) || t.Prefix === 'DEMO') fail_('The number prefix must contain 2 to 6 letters or digits and start with a letter');
  if (!/^#[0-9a-f]{6}$/i.test(t.Colour)) fail_('Colour is not valid');
  var known = fields.map(function (f) { return f.label; }).concat(RESERVED);
  holders_(t.Subject + t.Message + t.Body).forEach(function (h) { if (known.indexOf(h) < 0) fail_('{{' + h + '}} does not match any field. Please check the spelling'); });
  return t;
}
function templateSave_(u, p) {
  var list = read_('Templates'), old = p.id ? getTemplate_(p.id) : null, t = cleanTemplate_(p);
  list.forEach(function (x) {
    if (old && x.Template_ID === old.Template_ID) return;
    if (same_(x.Name) === same_(t.Name)) fail_('A template with this name already exists');
    if (x.Prefix === t.Prefix) fail_('This number prefix is already used by ' + x.Name);
  });
  if (old) { t._row = old._row; t.Template_ID = old.Template_ID; save_('Templates', t); } else { t.Template_ID = nextId_('T'); append_('Templates', t); }
  log_(u.User_ID, old ? 'TEMPLATE_CHANGED' : 'TEMPLATE_CREATED', t.Template_ID, t.Name);
  return { id: t.Template_ID };
}
/** Sample values, so a template can be previewed before it is used. */
function sample_(fields) {
  var v = {}, t = today_();
  fields.forEach(function (f) {
    v[f.label] = { name: 'Sample Name', email: 'sample@example.com', number: 5, money: 25000, percent: 18, date: t, area: 'Sample text for ' + f.label.toLowerCase() + '.', select: (f.options || [''])[0], items: [{ text: 'First sample item', qty: 2, rate: 12500 }, { text: 'Second sample item', qty: 1, rate: 8000 }] }[f.type] || 'Sample ' + f.label.toLowerCase();
  });
  return v;
}
function templatePreview_(u, p) {
  var t = cleanTemplate_(p), data = sample_(JSON.parse(t.Fields));
  return { html: html_(t, { Doc_No: t.Prefix + '-' + today_().slice(0, 4) + '-0001', Created_On: today_(), Verify_Code: 'SAMPLE' }, data) };
}

/* --- form values --- */
/** Only known fields are read. Every value is checked by its type. */
function cleanData_(t, raw) {
  var out = {};
  raw = raw && typeof raw === 'object' ? raw : {};
  fieldsOf_(t).forEach(function (f) {
    var v = has_(raw, f.label) ? raw[f.label] : '', l = f.label;
    if (f.type === 'items') {
      v = (Array.isArray(v) ? v : []).filter(function (i) { return i && (i.text || i.qty || i.rate); });
      if (!v.length && f.required) fail_(l + ': please add at least one line');
      if (v.length > 40) fail_(l + ': a maximum of 40 lines is allowed');
      out[l] = v.map(function (i, n) { var at = l + ', line ' + (n + 1) + ': '; return { text: text_(i.text, at + 'description', 200), qty: number_(i.qty, at + 'quantity', 0.001, 1e6), rate: number_(i.rate, at + 'rate', 0, 1e9) }; });
      return;
    }
    v = text_(v, l, f.type === 'area' ? 2000 : 200, !f.required);
    if (v === '') { out[l] = ''; return; }
    if (f.type === 'number') v = number_(v, l, -1e12, 1e12);
    if (f.type === 'money') v = round2_(number_(v, l, 0.01, 1e12));
    if (f.type === 'percent') v = number_(v, l, 0, 100);
    if (f.type === 'date') v = date_(v, l);
    if (f.type === 'email') v = email_(v, l);
    if (f.type === 'select') v = choice_(v, f.options, l);
    out[l] = v;
  });
  return out;
}
function email_(v, label) {
  if (v.length > 120 || !/^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/.test(v)) fail_(label + ' is not valid');
  return v;
}
function pick_(t, data, type) {
  var f = fieldsOf_(t).filter(function (x) { return x.type === type; })[0];
  return f ? data[f.label] : '';
}
/** Total of the line items with tax, or the first amount field. */
function value_(t, data) {
  var items = pick_(t, data, 'items');
  return items && items.length ? totals_(items, pick_(t, data, 'percent')).total : Number(pick_(t, data, 'money')) || 0;
}

/* ===================== 6. PDF AND EMAIL ===================== */

function escape_(v) { return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
/** Text for every placeholder. Line items are drawn separately as a table. */
function texts_(t, doc, data, set) {
  var cur = set.Currency, total = value_(t, data);
  var v = { 'Document No': doc.Doc_No, 'Date': longDate_(String(doc.Created_On).slice(0, 10)), 'Company': set.Company_Name, 'Total': total ? cur + ' ' + amount_(total) : '', 'Total in Words': total ? cur + ' ' + words_(total) : '', 'Verification Code': doc.Verify_Code };
  fieldsOf_(t).forEach(function (f) {
    var x = data[f.label];
    if (x === '' || x === undefined || x === null) { v[f.label] = ''; return; }
    v[f.label] = f.type === 'items' ? x.map(function (i) { return i.text; }).join(', ') : f.type === 'money' ? cur + ' ' + amount_(x) : f.type === 'percent' ? x + '%' : f.type === 'date' ? longDate_(x) : String(x);
  });
  return v;
}
function fill_(text, v) { return String(text).replace(/\{\{([^{}]*)\}\}/g, function (all, k) { k = k.trim(); return has_(v, k) ? v[k] : ''; }); }
function itemTable_(items, tax, set, colour) {
  var s = totals_(items, tax), th = 'padding:8px 6px;border-bottom:2px solid ' + colour + ';color:' + colour + ';font-size:12px;', td = 'padding:8px 6px;border-bottom:1px solid #d9dee8;vertical-align:top;';
  function sum(label, value, strong) { return '<tr><td colspan="4" style="padding:6px;text-align:right;' + (strong ? 'font-weight:bold;font-size:15px;color:' + colour : '') + '">' + label + '</td><td style="padding:6px;text-align:right;white-space:nowrap;' + (strong ? 'font-weight:bold;font-size:15px;color:' + colour : '') + '">' + value + '</td></tr>'; }
  return '<table style="width:100%;border-collapse:collapse;margin:14px 0"><tr><th style="' + th + 'text-align:left;width:26px">No</th><th style="' + th + 'text-align:left">Description</th><th style="' + th + 'text-align:right">Quantity</th><th style="' + th + 'text-align:right">Rate</th><th style="' + th + 'text-align:right">Amount</th></tr>' +
    items.map(function (i, n) { return '<tr><td style="' + td + '">' + (n + 1) + '</td><td style="' + td + '">' + escape_(i.text) + '</td><td style="' + td + 'text-align:right">' + i.qty + '</td><td style="' + td + 'text-align:right;white-space:nowrap">' + amount_(i.rate) + '</td><td style="' + td + 'text-align:right;white-space:nowrap">' + amount_(round2_(i.qty * i.rate)) + '</td></tr>'; }).join('') +
    (Number(tax) ? sum('Subtotal', amount_(s.sub)) + sum('Tax (' + tax + '%)', amount_(s.tax)) : '') + sum('Total', escape_(set.Currency) + ' ' + amount_(s.total), true) + '</table>';
}
/**
 * The document as HTML. Tables and inline styles only, because the PDF converter of Apps Script knows simple CSS.
 * Marks in the text: ## heading, - bullet, **bold**. A line whose fields are all empty is left out,
 * and so is a heading with nothing below it.
 */
function html_(t, doc, data) {
  var set = settings_(), v = texts_(t, doc, data, set), cert = t.Layout === 'Certificate', c = t.Colour, items = pick_(t, data, 'items'), lines = [];
  var itemLabel = (fieldsOf_(t).filter(function (f) { return f.type === 'items'; })[0] || {}).label;
  t.Body.split('\n').forEach(function (raw) {
    var keys = holders_(raw), line = raw.trim();
    if (keys.length && keys.every(function (k) { return !v[k]; })) return;
    if (itemLabel && line === '{{' + itemLabel + '}}') { lines.push(['items', itemTable_(items, pick_(t, data, 'percent'), set, c)]); return; }
    var kind = /^## /.test(line) ? 'head' : /^- /.test(line) ? 'item' : line ? 'text' : 'gap';
    line = line.replace(/^(## |- )/, '');
    // Bold marks count only in the template, never in what a person typed
    var html = line.split('**').map(function (part, i) { var x = escape_(fill_(part, v)).replace(/\n/g, '<br>'); return i % 2 ? '<b>' + x + '</b>' : x; }).join('');
    lines.push([kind, html]);
  });
  lines = lines.filter(function (l, i) {
    if (l[0] !== 'head' || cert) return true;
    var next = lines.slice(i + 1).filter(function (x) { return x[0] !== 'gap'; })[0];
    return !!next && next[0] !== 'head';
  });
  var body = '', open = false;
  lines.forEach(function (l) {
    if (open && l[0] !== 'item') { body += '</ul>'; open = false; }
    if (l[0] === 'item') { if (!open) { body += '<ul style="margin:4px 0 10px;padding-left:22px">'; open = true; } body += '<li style="margin:3px 0">' + l[1] + '</li>'; }
    if (l[0] === 'items') body += l[1];
    if (l[0] === 'gap') body += '<div style="height:10px"></div>';
    if (l[0] === 'text') body += '<div style="margin:3px 0">' + l[1] + '</div>';
    if (l[0] === 'head') body += cert ? '<div style="font-size:34px;font-weight:bold;color:' + c + ';margin:6px 0">' + l[1] + '</div>' : '<div style="font-size:14px;font-weight:bold;color:' + c + ';margin:14px 0 4px">' + l[1] + '</div>';
  });
  if (open) body += '</ul>';
  var url = appUrl_(), check = 'Verification code: <b>' + escape_(doc.Verify_Code) + '</b>' + (url && /^[0-9A-F]{12}$/.test(doc.Verify_Code) ? '<br>Verify at ' + escape_(url) + '?verify=' + escape_(doc.Verify_Code) : '');
  var contact = [set.Phone, set.Email].filter(String).map(escape_).join(' &nbsp;|&nbsp; '), top = '<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + escape_(doc.Doc_No) + '</title></head><body style="font-family:Arial,Helvetica,sans-serif;font-size:13px;line-height:1.5;color:#1f2a3d;margin:0;padding:' + (cert ? '10px' : '28px 34px') + '">';
  if (cert) {
    return top + '<div style="border:3px solid ' + c + ';padding:8px"><div style="border:1px solid ' + c + ';padding:60px 40px;text-align:center"><div style="font-size:18px;font-weight:bold">' + escape_(set.Company_Name) + '</div><div style="font-size:12px;color:#5a6577">' + escape_(set.Address) + '</div><div style="font-size:30px;letter-spacing:3px;color:' + c + ';margin:46px 0 34px">' + escape_(t.Name.toUpperCase()) + '</div><div style="font-size:16px">' + body +
      '</div><table style="width:100%;margin-top:90px;font-size:12px"><tr><td style="text-align:left;vertical-align:bottom">' + escape_(doc.Doc_No) + '<br>' + v.Date + '</td><td style="text-align:right;vertical-align:bottom"><span style="border-top:1px solid #5a6577;padding-top:4px">&nbsp;&nbsp;&nbsp;Authorised Signatory&nbsp;&nbsp;&nbsp;</span></td></tr></table><div style="font-size:10px;color:#5a6577;margin-top:40px;word-break:break-all">' + check + '</div></div></div></body></html>';
  }
  return top + '<table style="width:100%;border-collapse:collapse;border-bottom:4px solid ' + c + '"><tr><td style="padding-bottom:12px;vertical-align:top"><div style="font-size:21px;font-weight:bold;color:' + c + '">' + escape_(set.Company_Name) + '</div><div style="font-size:11px;color:#5a6577">' + escape_(set.Address) + (set.Address && contact ? '<br>' : '') + contact + '</div></td><td style="padding-bottom:12px;text-align:right;vertical-align:top"><div style="font-size:18px;font-weight:bold">' + escape_(t.Name.toUpperCase()) + '</div><div style="font-size:12px">' + escape_(doc.Doc_No) + '<br>' + v.Date + '</div></td></tr></table>' +
    '<div style="padding:20px 0 10px">' + body + '</div><table style="width:100%;border-top:1px solid #d9dee8;margin-top:36px;font-size:10px;color:#5a6577"><tr><td style="padding-top:8px;vertical-align:top;word-break:break-all">' + check + '</td><td style="padding-top:8px;text-align:right;vertical-align:top">' + escape_(set.Footer_Note) + '</td></tr></table></body></html>';
}
function pdf_(t, doc, data) {
  return Utilities.newBlob(html_(t, doc, data), 'text/html', doc.Doc_No + '.html').getAs('application/pdf').setName(doc.Doc_No + '.pdf');
}
/** One private folder in the Drive of the owner. */
function folder_() {
  var id = props_().getProperty('docFolder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* the folder was deleted: make a new one */ } }
  var f = DriveApp.createFolder('Document Automation PDFs');
  props_().setProperty('docFolder', f.getId());
  return f;
}
/** example.com and similar addresses are reserved for samples. No email leaves the system for them. */
function isSample_(address) { return /@(.+\.)?example\.(com|org|net)$/i.test(address); }

/**
 * Creates the PDF and sends the email. Call only while holding the lock.
 * The status becomes "Sending" before the email leaves, so a run that is cut off is never sent twice by itself.
 */
function deliver_(d) {
  try {
    var t = getTemplate_(d.Template_ID), data = JSON.parse(d.Data), set = settings_(), v = texts_(t, d, data, set);
    var pdf = pdf_(t, d, data);
    if (!d.File_ID) d.File_ID = folder_().createFile(pdf).getId();
    if (d.Email) {
      d.Status = 'Sending'; d.Tries = (d.Tries || 0) + 1;
      save_('Documents', d); SpreadsheetApp.flush();
      if (!isSample_(d.Email)) {
        var text = fill_(t.Message, v), mail = { to: d.Email, subject: fill_(t.Subject, v).replace(/\s+/g, ' ').slice(0, 200), body: text, htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5">' + escape_(text).replace(/\n/g, '<br>') + '</div>', attachments: [pdf], name: set.Company_Name };
        if (set.Reply_To) mail.replyTo = set.Reply_To;
        if (set.Copy_To) mail.bcc = set.Copy_To;
        MailApp.sendEmail(mail);
      }
    }
    d.Status = d.Email ? 'Sent' : 'Created'; d.Sent_On = new Date();
    d.Note = d.Email && isSample_(d.Email) ? 'Sample address: no email was sent' : '';
    log_('SYSTEM', d.Email ? 'DOCUMENT_SENT' : 'DOCUMENT_CREATED', d.Doc_No, d.Email);
  } catch (e) {
    if (d.Status !== 'Sending') d.Tries = (d.Tries || 0) + 1;
    console.error('Delivery of ' + d.Doc_No + ': ' + (e && e.stack || e));
    d.Status = d.Tries >= MAX_TRIES ? 'Failed' : 'Queued';
    d.Note = 'Attempt ' + d.Tries + ' was not successful: ' + String(e && e.message || e).slice(0, 200);
    log_('SYSTEM', 'DELIVERY_FAILED', d.Doc_No, d.Note);
  }
  save_('Documents', d);
  return d.Status;
}
/**
 * Works through waiting documents, oldest first. Every document gets one attempt per run (seen).
 * When the daily email quota is nearly used up, only documents without an email are handled.
 */
function runQueue_(limit, seen) {
  var start = Date.now(), done = 0;
  while (done < limit && Date.now() - start < 60000) {
    var full = MailApp.getRemainingDailyQuota() <= QUOTA_RESERVE;
    var d = read_('Documents').filter(function (x) { return x.Status === 'Queued' && !has_(seen, x.Doc_No) && (!full || !x.Email || isSample_(x.Email)); })[0];
    if (!d) break;
    seen[d.Doc_No] = true;
    deliver_(d); done++;
  }
  return done;
}

/* ===================== 7. DOCUMENTS ===================== */

function docView_(d) {
  return { no: d.Doc_No, type: d.Type, to: d.Recipient, email: d.Email, amount: d.Amount || 0, status: d.Status, source: d.Source, by: d.Created_By, on: d.Created_On, sent: d.Sent_On, note: d.Note };
}
function mine_(u, d) { return d.Created_By === u.User_ID || may_(u, 'alldocs'); }
function documents_(u) { return { rows: read_('Documents').filter(function (d) { return mine_(u, d); }).map(docView_).reverse(), types: read_('Templates').map(function (t) { return t.Name; }) }; }
function pending_() { return { rows: read_('Documents').filter(function (d) { return d.Status === 'Pending Approval'; }).map(docView_) }; }
function getDoc_(u, no) {
  var d = find_(read_('Documents'), 'Doc_No', String(no || ''), 'Document');
  if (!mine_(u, d) && !(d.Status === 'Pending Approval' && may_(u, 'approve'))) fail_('Document not found', 'NOT_FOUND');
  return d;
}
function document_(u, p) {
  var d = getDoc_(u, p.no), o = docView_(d), t = getTemplate_(d.Template_ID), data = JSON.parse(d.Data);
  o.template = d.Template_ID; o.data = data; o.code = d.Verify_Code; o.decidedBy = d.Decided_By; o.decidedOn = d.Decided_On; o.html = html_(t, d, data);
  o.log = read_('Activity_Log').filter(function (a) { return a.Record === d.Doc_No; }).map(function (a) { return { time: a.Time, user: a.User_ID, action: a.Action, detail: a.Detail }; }).reverse();
  var waiting = d.Status === 'Pending Approval', out = ['Sent', 'Created'].indexOf(d.Status) >= 0;
  o.can = {
    decide: waiting && may_(u, 'approve') && (d.Created_By !== u.User_ID || isAdmin_(u)), own: waiting && d.Created_By === u.User_ID,
    resend: may_(u, 'resend') && (out || d.Status === 'Failed' || d.Status === 'Sending'), voiding: may_(u, 'void') && (out || d.Status === 'Failed' || d.Status === 'Sending'), copy: may_(u, 'create'), pdf: ['Rejected', 'Pending Approval'].indexOf(d.Status) < 0
  };
  return o;
}
function newDoc_(t, data, by, source, hold) {
  var json = JSON.stringify(data);
  if (json.length > 40000) fail_('The form contains too much text');
  return {
    Doc_No: nextId_(t.Prefix + '-' + today_().slice(0, 4)), Template_ID: t.Template_ID, Type: t.Name, Recipient: pick_(t, data, 'name'), Email: pick_(t, data, 'email'), Amount: value_(t, data) || '', Status: hold ? 'Pending Approval' : 'Queued', Source: source,
    Created_By: by, Created_On: new Date(), Tries: 0, Verify_Code: Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase(), Data: json
  };
}
/** Saves one new document and, if no approval is needed, delivers it at once. */
function addDoc_(d) {
  append_('Documents', d);
  log_(d.Created_By, 'DOCUMENT_SUBMITTED', d.Doc_No, d.Type + ', ' + d.Source);
  if (d.Status !== 'Queued') return d.Status;
  if (d.Email && !isSample_(d.Email) && MailApp.getRemainingDailyQuota() <= QUOTA_RESERVE) return 'Queued';
  return deliver_(find_(read_('Documents'), 'Doc_No', d.Doc_No));
}
function create_(u, p) {
  var t = getTemplate_(p.template, true), d = newDoc_(t, cleanData_(t, p.data), u.User_ID, 'Staff', t.Release === 'Approval');
  return { status: addDoc_(d), no: d.Doc_No };
}
function preview_(u, p) {
  var t = getTemplate_(p.template, true), data = cleanData_(t, p.data);
  return { html: html_(t, { Doc_No: t.Prefix + '-DRAFT', Created_On: today_(), Verify_Code: 'ISSUED ON RELEASE' }, data) };
}
/** Many documents from rows copied out of a spreadsheet. Nothing is saved while any row has an error. */
function bulk_(u, p) {
  var t = getTemplate_(p.template, true), errors = [], good = [];
  if (fieldsOf_(t).some(function (f) { return f.type === 'items'; })) fail_('Templates with line items cannot be created in bulk');
  if (!Array.isArray(p.rows) || !p.rows.length) fail_('No rows were found');
  if (p.rows.length > BULK_LIMIT) fail_('A maximum of ' + BULK_LIMIT + ' rows can be created at a time');
  p.rows.forEach(function (r, i) {
    try { good.push(cleanData_(t, r)); } catch (e) { if (!e.isUserError) throw e; errors.push({ row: i + 1, text: e.message }); }
  });
  if (errors.length || p.check) return { errors: errors.slice(0, 50), ready: good.length };
  var docs = good.map(function (data) { return newDoc_(t, data, u.User_ID, 'Bulk', t.Release === 'Approval'); });
  append_('Documents', docs);
  log_(u.User_ID, 'BULK_CREATED', t.Template_ID, docs.length + ' x ' + t.Name);
  return { errors: [], created: docs.length, status: docs[0].Status };
}
function queueRun_() {
  var done = runQueue_(5, {}), left = read_('Documents').filter(function (d) { return d.Status === 'Queued'; }).length;
  return { done: done, left: left };
}
/** One document is delivered at once. Several go to the queue. */
function decide_(u, p) {
  var list = (Array.isArray(p.nos) ? p.nos : []).slice(0, BULK_LIMIT), ok = !!p.ok, note = text_(p.note, 'Reason', 300, ok), count = 0, status = '';
  if (!list.length) fail_('Please select a document');
  list.forEach(function (no) {
    var d = find_(read_('Documents'), 'Doc_No', String(no), 'Document');
    if (d.Status !== 'Pending Approval') { if (list.length === 1) fail_('This document is already ' + d.Status.toLowerCase() + '. Please refresh the page.', 'CHANGED'); return; }
    if (d.Created_By === u.User_ID && !isAdmin_(u)) { if (list.length === 1) fail_('You created this document, so another person must approve it', 'DENIED'); return; }
    d.Status = status = ok ? 'Queued' : 'Rejected'; d.Decided_By = u.User_ID; d.Decided_On = new Date(); d.Note = note;
    save_('Documents', d); count++;
    log_(u.User_ID, ok ? 'DOCUMENT_APPROVED' : 'DOCUMENT_REJECTED', d.Doc_No, note);
  });
  if (ok && list.length === 1 && count && (!readDoc_(list[0]).Email || MailApp.getRemainingDailyQuota() > QUOTA_RESERVE)) status = deliver_(readDoc_(list[0]));
  return { count: count, status: status };
}
function readDoc_(no) { return find_(read_('Documents'), 'Doc_No', String(no), 'Document'); }
function resend_(u, p) {
  var d = getDoc_(u, p.no);
  if (['Sent', 'Created', 'Failed', 'Sending'].indexOf(d.Status) < 0) fail_('This document cannot be sent now. Please refresh the page.', 'CHANGED');
  var email = email_(text_(p.email, 'Email', 120), 'Email');
  if (!isSample_(email) && MailApp.getRemainingDailyQuota() <= QUOTA_RESERVE) fail_('The daily email limit of this account has been reached. Please try again tomorrow.');
  log_(u.User_ID, 'DOCUMENT_RESENT', d.Doc_No, email);
  d.Email = email; d.Tries = 0; // the attempts start again
  return { status: deliver_(d) };
}
function void_(u, p) {
  var d = getDoc_(u, p.no);
  if (['Sent', 'Created', 'Failed', 'Sending'].indexOf(d.Status) < 0) fail_('This document cannot be voided now. Please refresh the page.', 'CHANGED');
  d.Status = 'Void'; d.Note = text_(p.note, 'Reason', 300); d.Decided_By = u.User_ID; d.Decided_On = new Date();
  save_('Documents', d);
  log_(u.User_ID, 'DOCUMENT_VOIDED', d.Doc_No, d.Note);
  return {};
}
function docGet_(u, p) {
  var d = getDoc_(u, p.no), blob = null;
  if (['Rejected', 'Pending Approval'].indexOf(d.Status) >= 0) fail_('The PDF is available after approval');
  if (d.File_ID) { try { blob = DriveApp.getFileById(d.File_ID).getBlob(); } catch (e) { blob = null; } } // deleted in Drive: made again
  blob = blob || pdf_(getTemplate_(d.Template_ID), d, JSON.parse(d.Data));
  return { name: d.Doc_No + '.pdf', data: Utilities.base64Encode(blob.getBytes()) };
}

/* ===================== 8. PUBLIC FORM AND VERIFICATION (no login) ===================== */

/** Address of the web app. Setting first, otherwise the one noted when the page was opened. */
function appUrl_() { return settings_().Web_App_URL || props_().getProperty('url') || ''; }
function publicTemplate_(id) {
  var t = read_('Templates').filter(function (x) { return x.Template_ID === String(id || '') && x.Active === 'Yes' && x.Public_Form !== 'Off'; })[0];
  if (!t) fail_('This form is not available', 'NOT_FOUND');
  return t;
}
function publicForm_(p) {
  var t = publicTemplate_(p.id);
  return { id: t.Template_ID, name: t.Name, colour: t.Colour, company: settings_().Company_Name, fields: fieldsOf_(t) };
}
/** Counts use of the open form, so nobody can use it to send emails in bulk. */
function limit_(key, max, seconds, message) {
  var cache = CacheService.getScriptCache(), n = Number(cache.get(key) || 0) + 1;
  if (n > max) fail_(message, 'LIMIT');
  cache.put(key, String(n), seconds);
}
function publicSubmit_(p) {
  var t = publicTemplate_(p.id);
  if (p.website) return { no: '', held: true }; // a hidden box that only robots fill in
  var data = cleanData_(t, p.data), email = pick_(t, data, 'email');
  limit_('pub:' + today_() + new Date().getHours(), PUBLIC_PER_HOUR, 3600, 'We are receiving a high number of requests. Please try again later.');
  if (email) limit_('pub:' + sha256_(email.toLowerCase()), PUBLIC_PER_EMAIL, 21600, 'Several requests have already been received from this email address. Please try again later.');
  var hold = t.Public_Form === 'Review' || t.Release === 'Approval', d = newDoc_(t, data, 'PUBLIC', 'Public form', hold);
  addDoc_(d);
  return { no: d.Doc_No, held: hold };
}
/** Confirms that a document is genuine. Only what is needed for that is shown. */
function verify_(p) {
  var code = String(p.code || '').trim().toUpperCase();
  var d = /^[0-9A-F]{12}$/.test(code) ? read_('Documents').filter(function (x) { return x.Verify_Code === code; })[0] : null;
  if (!d || ['Sent', 'Created', 'Void'].indexOf(d.Status) < 0) return { found: false, company: settings_().Company_Name };
  return { found: true, company: settings_().Company_Name, no: d.Doc_No, type: d.Type, to: d.Recipient, date: String(d.Created_On).slice(0, 10), valid: d.Status !== 'Void' };
}

/* ===================== 9. USERS AND SETTINGS ===================== */
function users_() {
  return {
    rows: read_('Users').map(function (u) {
      var c = getCred_(u.User_ID);
      return { perms: permsOf_(u), special: u.Role !== 'ADMIN' && !!u.Access, start: !!(c && c.start), id: u.User_ID, name: u.Name, role: u.Role, email: u.Email, active: u.Active === 'Yes', locked: !!(c && c.until > Date.now()) };
    })
  };
}
/** Password typed by the admin, or a random one that must be changed at first login. */
function givePassword_(uid, typed) {
  if (typed) { setPassword_(uid, checkNewPassword_(uid, typed), false); return ''; }
  var password = tempPassword_();
  setPassword_(uid, password, true);
  return password;
}
function userSave_(u, p) {
  var list = read_('Users'), id = text_(p.id, 'User ID', 40).toLowerCase();
  var o = list.filter(function (x) { return x.User_ID === id; })[0], isNew = !o;
  if (p.isNew && o) fail_('This user ID already exists');
  if (!p.isNew && !o) fail_('User not found', 'NOT_FOUND');
  if (isNew && !/^[a-z0-9][a-z0-9._-]{2,39}$/.test(id)) fail_('The user ID must contain 3 to 40 lowercase letters, numbers, dots or dashes');
  o = o || { User_ID: id };
  var wasAdmin = o.Role === 'ADMIN' && o.Active === 'Yes';
  o.Name = text_(p.name, 'Name', 80);
  o.Role = choice_(p.role, ROLES, 'Role');
  o.Email = text_(p.email, 'Email', 120, true);
  if (o.Email && !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(o.Email)) fail_('Email is not valid');
  o.Active = isNew || p.active ? 'Yes' : 'No';
  if (Array.isArray(p.perms)) {
    var perms = PERMS.filter(function (x) { return p.perms.indexOf(x) >= 0; });
    o.Access = o.Role === 'ADMIN' || perms.join() === defaultPerms_(o.Role).join() ? '' : perms.join(',') || 'none';
  }
  if (isNew && p.password) checkNewPassword_(id, p.password);
  if (wasAdmin && (o.Role !== 'ADMIN' || o.Active !== 'Yes') &&
    list.filter(function (x) { return x.Role === 'ADMIN' && x.Active === 'Yes'; }).length < 2) fail_('At least one active administrator is required');
  var out = {};
  if (isNew) {
    append_('Users', o);
    out.password = givePassword_(id, p.password);
  } else {
    save_('Users', o);
    if (o.Active !== 'Yes') endSessions_(id);
  }
  log_(u.User_ID, isNew ? 'USER_CREATED' : 'USER_CHANGED', id, o.Role + ', active ' + o.Active + ', access ' + (o.Access || 'standard'));
  return out;
}
function userReset_(u, p) {
  var o = find_(read_('Users'), 'User_ID', p.id, 'User'), password = givePassword_(o.User_ID, p.password);
  log_(u.User_ID, 'PASSWORD_RESET', o.User_ID);
  return { password: password };
}
function changePassword_(u, p) {
  var c = getCred_(u.User_ID);
  if (!sameText_(pbkdf2_(String(p.old || '').slice(0, 200), c.salt, c.rounds), c.hash)) fail_('The current password is incorrect');
  if (p.old === p.next) fail_('The new password must be different from the current one');
  setPassword_(u.User_ID, checkNewPassword_(u.User_ID, p.next), false);
  log_(u.User_ID, 'PASSWORD_CHANGED', u.User_ID);
  return {}; // every old login has ended; the browser asks for the new password
}
function activity_() {
  return { rows: read_('Activity_Log').slice(-200).reverse().map(function (a) { return { time: a.Time, user: a.User_ID, action: a.Action, record: a.Record, detail: a.Detail }; }) };
}
function settingsView_() { return { values: settings_(), detected: props_().getProperty('url') || '', quota: MailApp.getRemainingDailyQuota() }; }
function settingsSave_(u, p) {
  function mail(k, label) { var v = text_(p[k], label, 120, true); return v ? email_(v, label) : ''; }
  var next = {
    Company_Name: text_(p.Company_Name, 'Company name', 80), Address: text_(p.Address, 'Address', 200, true), Phone: text_(p.Phone, 'Phone', 40, true), Email: mail('Email', 'Email'), Currency: text_(p.Currency, 'Currency', 6), Footer_Note: text_(p.Footer_Note, 'Footer note', 160, true),
    Reply_To: mail('Reply_To', 'Reply-to address'), Copy_To: mail('Copy_To', 'Copy address'), Web_App_URL: text_(p.Web_App_URL, 'Web app link', 300, true), Session_Hours: String(number_(p.Session_Hours, 'Session duration', 1, 6))
  };
  if (next.Web_App_URL && !/^https:\/\/script\.google\.com\/[\w\/.-]+\/exec$/.test(next.Web_App_URL)) fail_('The web app link must start with https://script.google.com/ and end with /exec');
  var have = read_('Settings').map(function (s) { return s.Key; });
  append_('Settings', DEFAULT_SETTINGS.filter(function (s) { return have.indexOf(s[0]) < 0; }).map(function (s) { return { Key: s[0], Value: s[1], Note: s[2] }; }));
  read_('Settings').forEach(function (s) { if (has_(next, s.Key) && s.Value !== next[s.Key]) { s.Value = next[s.Key]; save_('Settings', s); } });
  log_(u.User_ID, 'SETTINGS_CHANGED');
  return {};
}

/* ===================== 10. DASHBOARD NUMBERS ===================== */
function count_(l, f) { return l.filter(f).length; }
function alerts_(u) {
  var out = { badges: {}, list: [] }, all = read_('Documents'), seen = all.filter(function (d) { return mine_(u, d); });
  function add(ok, page, count, text, badge) { if (!count || !ok) return; if (badge) out.badges[page] = count; out.list.push({ page: page, count: count, text: text }); }
  add(may_(u, 'approve'), 'approve', count_(all, function (d) { return d.Status === 'Pending Approval'; }), 'documents awaiting approval', true);
  add(may_(u, 'documents'), 'documents', count_(seen, function (d) { return d.Status === 'Failed' || d.Status === 'Sending'; }), 'documents require attention', true);
  add(may_(u, 'documents'), 'documents', count_(seen, function (d) { return d.Status === 'Queued'; }), 'documents in the delivery queue');
  return out;
}
/** Same rules as the formulas in dashCells_. */
function kpis_() {
  var all = read_('Documents'), first = today_().slice(0, 8) + '01';
  function is(s) { return count_(all, function (d) { return d.Status === s; }); }
  var month = all.filter(function (d) { return d.Created_On.slice(0, 10) >= first; });
  return { total: all.length, month: month.length, sent: count_(all, function (d) { return d.Status === 'Sent' && d.Sent_On.slice(0, 10) >= first; }), pending: is('Pending Approval'), queued: is('Queued'), attention: is('Failed') + is('Sending'), rejected: is('Rejected'), voided: is('Void') };
}
function dashboard_(u) {
  var all = read_('Documents'), t = today_(), k = kpis_(), days = [], tips = [], done = all.filter(function (d) { return d.Status === 'Sent' || d.Status === 'Created'; });
  function tip(kind, page, title, text) { tips.push({ kind: kind, page: page, title: title, text: text }); }
  function minutes(a, b) { return (Date.parse(b.replace(' ', 'T') + ':00Z') - Date.parse(a.replace(' ', 'T') + ':00Z')) / 60000; }
  for (var i = 13; i >= 0; i--) { var day = addDays_(t, -i); days.push({ day: day, made: count_(all, function (d) { return d.Created_On.slice(0, 10) === day; }), sent: count_(done, function (d) { return d.Sent_On.slice(0, 10) === day; }) }); }
  var types = read_('Templates').map(function (x) { var l = all.filter(function (d) { return d.Template_ID === x.Template_ID; }); return { name: x.Name, colour: x.Colour, total: l.length, done: count_(l, function (d) { return d.Status === 'Sent' || d.Status === 'Created'; }) }; }).sort(function (a, b) { return b.total - a.total; });
  var auto = done.filter(function (d) { return !d.Decided_On; }).map(function (d) { return minutes(d.Created_On, d.Sent_On); }), held = done.filter(function (d) { return d.Decided_On; }).map(function (d) { return minutes(d.Created_On, d.Decided_On) / 60; });
  function avg(l) { return l.length ? l.reduce(function (a, b) { return a + b; }, 0) / l.length : null; }
  var old = count_(all, function (d) { return d.Status === 'Pending Approval' && d.Created_On.slice(0, 10) < t; }), week = addDays_(t, -6), before = addDays_(t, -13);
  var now = count_(all, function (d) { return d.Created_On.slice(0, 10) >= week; }), then = count_(all, function (d) { var x = d.Created_On.slice(0, 10); return x >= before && x < week; });
  if (old) tip('warn', 'approve', 'Approvals waiting', old + (old === 1 ? ' document has' : ' documents have') + ' been waiting for approval since before today.');
  if (k.attention) tip('bad', 'documents', 'Delivery problems', k.attention + (k.attention === 1 ? ' document needs' : ' documents need') + ' attention. Check the email address and send again.');
  if (then) { var c = Math.round((now - then) * 100 / then); tip(c < 0 ? 'warn' : 'good', 'documents', 'Weekly volume', c ? 'Volume in the last 7 days is ' + Math.abs(c) + '% ' + (c > 0 ? 'higher' : 'lower') + ' than in the 7 days before.' : 'Volume in the last 7 days matches the 7 days before.'); }
  if (held.length) tip('good', 'approve', 'Approval time', 'On average, a document is approved in ' + Math.max(1, Math.round(avg(held))) + ' hours.');
  if (types[0] && types[0].total) tip('good', 'documents', 'Most used template', types[0].name + ' accounts for ' + percent_(types[0].total, all.length) + '% of all documents.');
  var tried = count_(all, function (d) { return ['Sent', 'Created', 'Failed', 'Sending', 'Void'].indexOf(d.Status) >= 0; }), source = {};
  all.forEach(function (d) { source[d.Source] = (source[d.Source] || 0) + 1; });
  return { kpis: k, rate: tried ? Math.round((tried - k.attention) * 100 / tried) : null, minutes: avg(auto) === null ? null : Math.round(avg(auto)), quota: MailApp.getRemainingDailyQuota(), days: days, types: types, tips: tips, source: Object.keys(source).map(function (s) { return { name: s, count: source[s] }; }), recent: may_(u, 'documents') ? all.filter(function (d) { return mine_(u, d); }).slice(-8).reverse().map(docView_) : [] };
}

/* ===================== 11. WEB APP ===================== */

function doGet() {
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { /* not deployed yet */ }
  if (/\/exec$/.test(url) && props_().getProperty('url') !== url) props_().setProperty('url', url);
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Document Automation')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

var READ_ACTIONS = {
  me: function (u) { return profile_(u); }, alerts: alerts_, dashboard: dashboard_, forms: forms_, preview: preview_, documents: documents_, document: document_, docGet: docGet_, pending: pending_,
  templates: templates_, templatePreview: templatePreview_, users: users_, activity: activity_, settings: settingsView_
};
var WRITE_ACTIONS = {
  changePassword: changePassword_, create: create_, bulk: bulk_, queueRun: queueRun_, decide: decide_, resend: resend_, voidDoc: void_, templateSave: templateSave_,
  userSave: userSave_, userReset: userReset_, settingsSave: settingsSave_
};
var PUBLIC_ACTIONS = { publicForm: publicForm_, verify: verify_ };
function has_(map, key) { return Object.prototype.hasOwnProperty.call(map, key); }

/** Runs a change once: lock, then a check for a double click or a repeated request. */
function once_(who, requestId, work) {
  var rid = String(requestId || '');
  if (!/^[\w-]{8,64}$/.test(rid)) fail_('Request ID missing');
  return withLock_(function () {
    var cache = CacheService.getScriptCache(), key = 'req:' + who + ':' + rid;
    if (cache.get(key)) return { ok: true, data: { duplicate: true } };
    var data = work();
    cache.put(key, '1', 900);
    return { ok: true, data: data };
  });
}
/** The single door for the browser: login check, permission check, lock, duplicate check. */
function api(action, token, payload, requestId) {
  MEMO_ = {};
  try {
    action = String(action);
    payload = payload && typeof payload === 'object' ? payload : {};
    if (action === 'login') return { ok: true, data: login_(payload) };
    if (has_(PUBLIC_ACTIONS, action)) return { ok: true, data: PUBLIC_ACTIONS[action](payload) };
    if (action === 'publicSubmit') return once_('PUBLIC', requestId, function () { return publicSubmit_(payload); });
    var user = sessionUser_(token);
    if (action === 'logout') {
      CacheService.getScriptCache().remove('sess:' + sha256_(String(token)));
      return { ok: true, data: {} };
    }
    if (!has_(ACCESS, action) || !ACCESS[action](user)) fail_('You do not have permission to perform this action', 'DENIED');
    if (user.mustChange && action !== 'changePassword' && action !== 'me') fail_('Please change your password to continue', 'MUST_CHANGE');
    if (has_(READ_ACTIONS, action)) return { ok: true, data: READ_ACTIONS[action](user, payload) };
    return once_(user.User_ID, requestId, function () {
      user = sessionUser_(token); // rights may have changed while waiting for the lock
      if (!ACCESS[action](user)) fail_('You do not have permission to perform this action', 'DENIED');
      return WRITE_ACTIONS[action](user, payload);
    });
  } catch (e) {
    if (e && e.isUserError) return { ok: false, error: e.message, code: e.code };
    var ref = Utilities.getUuid().slice(0, 8);
    console.error('Error ' + ref + ': ' + (e && e.stack || e));
    return { ok: false, error: 'An unexpected error occurred. Please share this reference with your administrator: ' + ref, code: 'ERROR' };
  }
}

/* ===================== 12. SHEET SETUP ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Automation')
    .addItem('1. Setup (safe to run again)', 'setup')
    .addItem('2. Create admin or reset a password', 'menuPassword')
    .addItem('3. Set admin login to admin / 1234', 'menuAdminStart')
    .addSeparator()
    .addItem('Load demo data', 'loadDemoData')
    .addItem('Clear demo data', 'clearDemoData')
    .addSeparator()
    .addItem('Make backup now', 'menuBackup')
    .addToUi();
}

/** Records changes typed directly into the sheet. */
function onEdit(e) {
  if (!e || !e.range || typeof e.range.getSheet !== 'function') return; // not a real edit
  var tab = e.range.getSheet().getName();
  if (!SCHEMA[tab] || tab === 'Activity_Log' || e.range.getRow() === 1) return;
  var single = e.range.getNumRows() * e.range.getNumColumns() === 1;
  append_('Activity_Log', {
    Time: new Date(), User_ID: 'SHEET', Action: 'MANUAL_EDIT', Record: tab + '!' + e.range.getA1Notation(),
    Detail: single ? '"' + (e.oldValue === undefined ? '' : e.oldValue) + '" > "' + (e.value === undefined ? '' : e.value) + '"' : 'Multiple cells changed'
  });
}
var TAB_COLOR = { Documents: '#1f5f8b', Templates: '#a0431a', Users: '#6a3fb5', Settings: '#6a3fb5', Activity_Log: '#6b7280' };
var INK = '#17324d', LINE = '#d5dde6', RED = '#b3261e', GREEN = '#1e7b4d';

function setup() {
  requireOwner_();
  withLock_(function () {
    var ss = ss_();
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    ['Dashboard'].concat(Object.keys(SCHEMA)).forEach(function (name) { if (!ss.getSheetByName(name)) ss.insertSheet(name, ss.getSheets().length); });
    Object.keys(SCHEMA).forEach(buildTab_);
    var have = read_('Settings').map(function (s) { return s.Key; });
    append_('Settings', DEFAULT_SETTINGS.filter(function (s) { return have.indexOf(s[0]) < 0; }).map(function (s) { return { Key: s[0], Value: s[1], Note: s[2] }; }));
    if (!read_('Templates').length) append_('Templates', DEFAULT_TEMPLATES.map(function (d) {
      var o = {};
      Object.keys(d).forEach(function (k) { o[k] = d[k]; });
      o.Template_ID = nextId_('T'); o.Active = 'Yes';
      o.Fields = JSON.stringify(d.Fields.map(function (f) { var x = { label: f[0], type: f[1], required: !!f[2] }; if (f[3]) x.options = f[3].split(',').map(function (y) { return y.trim(); }); return x; }));
      return o;
    }));
    if (!read_('Users').some(function (u) { return u.Role === 'ADMIN'; })) startAdmin_();
    addDropdowns_();
    buildDashboard_();
    protectAll_();
    var blank = ss.getSheetByName('Sheet1');
    if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
    ss.setActiveSheet(ss.getSheetByName('Dashboard'));
    log_('OWNER', 'SETUP', '');
  });
  folder_(); // asks for the Drive permission now, not at the first document
  installTriggers_();
  ss_().toast('Setup is complete. First login: admin / ' + START_PASSWORD + ' (only on a new sheet)', 'Automation', 10);
}
function buildTab_(tab) {
  var sh = ss_().getSheetByName(tab), cols = COLS[tab], n = cols.length, header = sh.getRange(1, 1, 1, n);
  var now = header.getValues()[0];
  if (now.join('') !== '') {
    // Columns added by a newer version are empty at the end and may be filled in
    cols.forEach(function (c, i) { if (now[i] !== c.key && now.slice(i).join('') !== '') throw new Error('Column names were changed in "' + tab + '". Expected ' + c.key + ', found ' + now[i]); });
  }
  header.setValues([cols.map(function (c) { return c.key; })]);
  delete MEMO_[tab];
  header.setFontWeight('bold').setFontColor('#ffffff').setBackground(TAB_COLOR[tab]).setVerticalAlignment('middle');
  sh.setRowHeight(1, 32);
  sh.setFrozenRows(1);
  sh.setTabColor(TAB_COLOR[tab]);
  cols.forEach(function (c, i) {
    var body = sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1);
    if (c.type === 't') body.setNumberFormat('dd-mmm-yyyy hh:mm');
    if (c.type === 'n') body.setNumberFormat(c.key === 'Amount' ? '#,##0.00' : '0');
    sh.setColumnWidth(i + 1, /^Name|Recipient|Note|Detail|Email|Value|Subject|Message|Body|Fields|Data/.test(c.key) ? 230 : 128);
  });
  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, sh.getMaxRows(), n).createFilter();
  if (tab === 'Documents') {
    var s = '$' + colLetter_(tab, 'Status') + '2', col = cols.map(function (c) { return c.key; }).indexOf('Status') + 1;
    sh.setConditionalFormatRules([['Sent', '#e2f3ea', GREEN], ['Created', '#e2f3ea', GREEN], ['Pending Approval', '#fff1d1', '#8a5a00'], ['Queued', '#e3ecfb', '#1f4fb8'], ['Sending', '#fde7e5', RED], ['Failed', '#fde7e5', RED], ['Rejected', '#fde7e5', RED], ['Void', '#eceff4', '#53617a']].map(function (r) {
      return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + s + '="' + r[0] + '"').setBackground(r[1]).setFontColor(r[2]).setRanges([sh.getRange(2, col, sh.getMaxRows() - 1, 1)]).build();
    }));
  }
}
function addDropdowns_() {
  function list(tab, key, values) {
    var sh = sheet_(tab), i = COLS[tab].map(function (c) { return c.key; }).indexOf(key) + 1;
    sh.getRange(2, i, sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build());
  }
  list('Users', 'Role', ROLES); list('Users', 'Active', ['Yes', 'No']); list('Templates', 'Active', ['Yes', 'No']); list('Documents', 'Status', STATUSES);
}
function colLetter_(tab, key) {
  var i = COLS[tab].map(function (c) { return c.key; }).indexOf(key);
  if (i < 0) throw new Error('No column ' + tab + '.' + key);
  return i < 26 ? String.fromCharCode(65 + i) : 'A' + String.fromCharCode(39 + i);
}
function ref_(tab, key) { var c = colLetter_(tab, key); return tab + '!$' + c + '$2:$' + c; }
/** Only the owner can edit. Staff should not have access to this file at all. */
function protectAll_() {
  ss_().getSheets().forEach(function (sh) {
    var p = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0] || sh.protect();
    p.setDescription('Automation: owner only').setWarningOnly(false);
    p.removeEditors(p.getEditors());
    if (p.canDomainEdit()) p.setDomainEdit(false);
  });
}
/* --- Dashboard tab --- */
var KPI_CARDS = [
  ['total', 'Total Documents', 'Since the start', '#1d5fa8'], ['month', 'Submitted', 'This month', '#6a3fb5'], ['sent', 'Sent by Email', 'This month', '#1e7b4d'], ['pending', 'Pending Approval', 'Awaiting a decision', '#a85b00'],
  ['queued', 'In the Queue', 'Delivered automatically', '#0b6b85'], ['attention', 'Need Attention', 'Failed or interrupted', '#c0322b'], ['rejected', 'Rejected', 'Since the start', '#b83280'], ['voided', 'Void', 'Since the start', '#4d5a70']
];
var DASH_ROW = 14, DASH_TYPES = 20;
var DASH_COLS = [['Total', ''], ['Sent', 'Sent'], ['Created', 'Created'], ['Pending', 'Pending Approval'], ['Queued', 'Queued'], ['Failed', 'Failed'], ['Rejected', 'Rejected'], ['Void', 'Void']];
/** Every formula cell of the Dashboard: [cell, formula]. Kept separate so it can be tested. */
function dashCells_() {
  var S = ref_('Documents', 'Status'), first = 'DATE(YEAR(TODAY()),MONTH(TODAY()),1)', out = [];
  function is(s) { return 'COUNTIF(' + S + ',"' + s + '")'; }
  var f = { total: '=COUNTA(' + ref_('Documents', 'Doc_No') + ')', month: '=COUNTIF(' + ref_('Documents', 'Created_On') + ',">="&' + first + ')', sent: '=COUNTIFS(' + S + ',"Sent",' + ref_('Documents', 'Sent_On') + ',">="&' + first + ')', pending: '=' + is('Pending Approval'), queued: '=' + is('Queued'), attention: '=' + is('Failed') + '+' + is('Sending'), rejected: '=' + is('Rejected'), voided: '=' + is('Void') };
  KPI_CARDS.forEach(function (c, i) { out.push(['BDFH'.charAt(i % 4) + (5 + Math.floor(i / 4) * 4), f[c[0]]]); });
  for (var r = 0; r < DASH_TYPES; r++) {
    var row = DASH_ROW + r, name = '$B' + row;
    out.push(['B' + row, '=IFERROR(INDEX(' + ref_('Templates', 'Name') + ',' + (r + 1) + ')&"","")']);
    DASH_COLS.forEach(function (c, i) { out.push([String.fromCharCode(67 + i) + row, '=IF(' + name + '="","",COUNTIFS(' + ref_('Documents', 'Type') + ',' + name + (c[1] ? ',' + S + ',"' + c[1] + '"' : '') + '))']); });
  }
  return out;
}
function buildDashboard_() {
  var sh = ss_().getSheetByName('Dashboard');
  sh.clear();
  sh.setHiddenGridlines(true);
  sh.setTabColor(INK);
  sh.getRange('A1:K40').setFontFamily('Roboto').setFontColor(INK);
  sh.setColumnWidth(1, 24);
  for (var c = 2; c <= 10; c++) sh.setColumnWidth(c, 118);
  sh.getRange('B1:J1').merge().setFormula('=IFERROR(INDEX(' + ref_('Settings', 'Value') + ',MATCH("Company_Name",' + ref_('Settings', 'Key') + ',0)),"")&"  |  Document Automation"').setFontSize(18).setFontWeight('bold').setBackground(INK).setFontColor('#ffffff').setVerticalAlignment('middle');
  sh.setRowHeight(1, 46);
  sh.getRange('B2:J2').merge().setFormula('="Figures update automatically. Today: "&TEXT(TODAY(),"dd-mmm-yyyy")').setFontColor('#5b6b79');
  KPI_CARDS.forEach(function (k, i) {
    var r = 4 + Math.floor(i / 4) * 4, col = 2 + (i % 4) * 2;
    [[r, k[1], 11], [r + 1, null, 20], [r + 2, k[2], 10]].forEach(function (x) {
      var cell = sh.getRange(x[0], col, 1, 2).merge().setBackground(k[3]).setFontColor('#ffffff').setFontSize(x[2]).setHorizontalAlignment('left');
      if (x[1] !== null) sh.getRange(x[0], col).setValue(x[1]); else cell.setFontWeight('bold').setNumberFormat('0');
    });
  });
  sh.getRange('B12').setValue('Documents by Template').setFontSize(13).setFontWeight('bold');
  sh.getRange(DASH_ROW - 1, 2, 1, 9).setValues([['Template'].concat(DASH_COLS.map(function (x) { return x[0]; }))]).setFontWeight('bold').setBackground('#e6edf8');
  dashCells_().forEach(function (x) { sh.getRange(x[0]).setFormula(x[1]); });
}
function menuPassword() {
  requireOwner_();
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('Create admin or reset a password', 'User ID (for example: admin). If the ID does not exist, a new administrator is created.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var id = a.getResponseText().trim().toLowerCase();
  if (!/^[a-z0-9][a-z0-9._-]{2,39}$/.test(id)) return ui.alert('The user ID must contain 3 to 40 lowercase letters, numbers, dots or dashes.');
  var b = ui.prompt('New password for ' + id, 'Enter a password of at least 6 characters, or leave it blank to generate one.', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  var typed = b.getResponseText().trim(), random = '';
  try {
    withLock_(function () {
      if (typed) checkNewPassword_(id, typed);
      if (!read_('Users').some(function (u) { return u.User_ID === id; })) {
        append_('Users', { User_ID: id, Name: id, Role: 'ADMIN', Active: 'Yes' });
      }
      random = givePassword_(id, typed);
      log_('OWNER', 'PASSWORD_RESET', id, 'From the sheet menu');
    });
  } catch (e) { if (e.isUserError) return ui.alert(e.message); throw e; }
  ui.alert('User ID: ' + id + (random ? '\nTemporary password: ' + random + '\n\nPlease note it down now. It must be changed at first sign-in.' : '\nThe new password has been set.'));
}
/** admin / 1234, for the first login only. The app keeps warning until it is changed. */
function menuAdminStart() {
  requireOwner_();
  withLock_(startAdmin_);
  SpreadsheetApp.getUi().alert('User ID: admin\nPassword: ' + START_PASSWORD + '\n\nPlease change this password before you enter real data or share the link.');
}
function startAdmin_() {
  var u = read_('Users').filter(function (x) { return x.User_ID === 'admin'; })[0];
  if (!u) append_('Users', { User_ID: 'admin', Name: 'Admin', Role: 'ADMIN', Active: 'Yes' });
  else if (u.Role !== 'ADMIN' || u.Active !== 'Yes') { u.Role = 'ADMIN'; u.Active = 'Yes'; save_('Users', u); }
  setPassword_('admin', START_PASSWORD, false, true);
  log_('OWNER', 'PASSWORD_RESET', 'admin', 'Starting password');
}
function menuBackup() {
  requireOwner_();
  backup_();
  ss_().toast('Backup saved in your Google Drive', 'Automation', 6);
}

/* ===================== 13. DEMO DATA (all names are fictional) ===================== */

var DEMO_USERS = [['manager', 'Meera Demo', 'MANAGER'], ['staff1', 'Rohan Demo', 'STAFF'], ['staff2', 'Sana Demo', 'STAFF'], ['viewer', 'Kavya Demo', 'VIEWER']];
function loadDemoData() {
  requireOwner_();
  withLock_(function () {
    if (read_('Users').some(function (u) { return u.User_ID.indexOf('demo.') === 0; })) throw new Error('Demo data is already loaded. Use Automation > Clear demo data first.');
    writeDemo_();
    DEMO_USERS.forEach(function (u) { setPassword_('demo.' + u[0], START_PASSWORD, false, true); });
    log_('OWNER', 'DEMO_LOADED', '');
  });
  SpreadsheetApp.getUi().alert('Demo data is ready: 50 documents.\n\nUser IDs: ' + DEMO_USERS.map(function (u) { return 'demo.' + u[0]; }).join(', ') + '\nPassword for all: ' + START_PASSWORD + '\n\nDemo addresses never receive an email. Please clear the demo data before you enter real data.');
}
/** No random numbers, so every load looks the same. */
function writeDemo_() {
  var tpl = read_('Templates').filter(function (t) { return DEFAULT_TEMPLATES.some(function (d) { return d.Name === t.Name; }); }), t0 = today_(), docs = [];
  if (!tpl.length) throw new Error('The standard templates were renamed or removed, so demo data cannot be created.');
  append_('Users', DEMO_USERS.map(function (u) { return { User_ID: 'demo.' + u[0], Name: u[1], Role: u[2], Active: 'Yes' }; }));
  var people = ['Aditi Verma', 'Kabir Nair', 'Farah Khan', 'Dev Malhotra', 'Isha Reddy', 'Nikhil Joshi', 'Tara Menon', 'Arjun Bose', 'Leela Iyer', 'Omar Sheikh', 'Pooja Rao', 'Vikram Das', 'Naina Kapoor', 'Rahul Sethi', 'Maya Pillai'];
  var firms = ['Bluepeak Foods', 'Orchid Pharma', 'Zenline Textiles', 'Sunfield Agro', 'Kaveri Dairy', 'Horizon Packaging'], jobs = ['Operations Executive', 'Accounts Assistant', 'Data Analyst', 'Site Supervisor'], courses = ['Advanced Excel for Business', 'Workplace Safety', 'Customer Service Essentials', 'Project Planning Basics'];
  var items = [['Office network installation', 1, 48000], ['Workstation with monitor', 6, 42500], ['Annual maintenance plan', 1, 36000], ['CCTV camera, outdoor', 8, 6200], ['Training session, half day', 2, 9500], ['Software licence, 1 year', 10, 3400]];
  var issue = ['Installation', 'Repair', 'Annual maintenance', 'Consultation'], order = ['Service Request', 'Quotation', 'Certificate', 'Payment Receipt', 'Quotation', 'Certificate', 'Service Request', 'Offer Letter', 'Payment Receipt', 'Service Request'];
  function at(ymd, h, m) { var p = ymd.split('-'); return new Date(+p[0], p[1] - 1, +p[2], h, m); }
  function plus(d, min) { return new Date(Math.min(d.getTime() + min * 60000, Date.now())); }
  function sample(f, n) {
    var person = people[n % people.length];
    if (f.type === 'name') return person + ' (Demo)';
    if (f.type === 'email') return person.toLowerCase().replace(' ', '.') + '@example.com';
    if (f.type === 'items') return [0, 1, 2].slice(0, 1 + n % 3).map(function (k) { var x = items[(n + k * 2) % 6]; return { text: x[0], qty: x[1], rate: x[2] }; });
    if (f.type === 'money') return /Salary/.test(f.label) ? 360000 + n % 5 * 60000 : 8500 + n % 9 * 3750;
    if (f.type === 'percent') return 18;
    if (f.type === 'date') return addDays_(t0, /Completion/.test(f.label) ? -(3 + n % 9) : 12 + n % 10);
    if (f.type === 'number') return 1 + n % 5;
    if (f.type === 'select') return f.options[n % f.options.length];
    return { Organisation: firms[n % 6] + ' (Demo)', Position: jobs[n % 4], Course: courses[n % 4], Grade: n % 3 ? 'A' : 'Distinction', 'Work Location': n % 2 ? 'Head Office' : 'City Branch', 'Reporting To': 'Department Manager', Phone: '00000 00000', 'Reference No': 'DEMO-UTR-' + (2000 + n), Towards: 'Invoice DEMO-INV-' + (300 + n), Details: 'The equipment needs attention. Please confirm a suitable time for the visit.', Notes: n % 2 ? 'Delivery within two weeks of the order.' : '' }[f.label] || 'Demo ' + f.label.toLowerCase();
  }
  for (var n = 0; n < 50; n++) {
    var t = tpl.filter(function (x) { return x.Name === order[n % 10]; })[0] || tpl[n % tpl.length], back = Math.round((49 - n) * 0.75), day = addDays_(t0, -back), made = plus(at(day, 9 + n % 8, n * 7 % 60), 0), data = {};
    fieldsOf_(t).forEach(function (f) { data[f.label] = sample(f, n); });
    var hold = t.Release === 'Approval', d = {
      Doc_No: 'DEMO-' + t.Prefix + '-' + ('000' + (n + 1)).slice(-3), Template_ID: t.Template_ID, Type: t.Name, Recipient: pick_(t, data, 'name'), Email: pick_(t, data, 'email'), Amount: value_(t, data) || '', Status: 'Sent', Source: t.Public_Form === 'Automatic' ? 'Public form' : t.Name === 'Certificate' ? 'Bulk' : 'Staff',
      Created_By: t.Public_Form === 'Automatic' ? 'PUBLIC' : n % 2 ? 'demo.staff1' : 'demo.staff2', Created_On: made, Tries: 1, Verify_Code: sha256_('demo' + n + Utilities.getUuid()).slice(0, 12).toUpperCase(), Data: JSON.stringify(data)
    };
    if (hold && n >= 37) { d.Status = 'Pending Approval'; d.Tries = 0; }
    else {
      if (hold) { d.Decided_By = 'demo.manager'; d.Decided_On = plus(made, 60 + n * 53 % 1300); }
      d.Sent_On = plus(d.Decided_On || made, 1 + n % 3);
      if (n === 11 || n === 24) { d.Status = 'Rejected'; d.Decided_By = 'demo.manager'; d.Decided_On = plus(made, 200); d.Sent_On = ''; d.Tries = 0; d.Note = 'Please revise the rates and submit again'; }
      if (n === 43 || n === 28) { d.Status = 'Failed'; d.Tries = 3; d.Sent_On = ''; d.Note = 'Attempt 3 was not successful: the email address was not accepted'; }
      if (n === 18) { d.Status = 'Void'; d.Decided_By = 'demo.manager'; d.Decided_On = plus(made, 900); d.Note = 'Issued twice'; }
      if (n === 33) { d.Status = 'Created'; d.Email = ''; data[fieldsOf_(t).filter(function (f) { return f.type === 'email'; })[0].label] = ''; d.Data = JSON.stringify(data); }
    }
    docs.push(d);
  }
  append_('Documents', docs);
}
function clearDemoData() {
  requireOwner_();
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Clear demo data', 'All DEMO documents and demo users will be deleted. Your own records and templates will not be affected. Do you want to continue?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  withLock_(clearDemo_);
  ui.alert('The demo data has been cleared.');
}
function clearDemo_() {
  read_('Users').forEach(function (u) { if (u.User_ID.indexOf('demo.') === 0) props_().deleteProperty('cred:' + u.User_ID); });
  [['Users', function (o) { return o.User_ID.indexOf('demo.') === 0; }], ['Documents', function (o) { return o.Doc_No.indexOf('DEMO-') === 0 || o.Created_By.indexOf('demo.') === 0; }]].forEach(function (x) {
    var tab = x[0], all = read_(tab), keep = all.filter(function (o) { return !x[1](o); }), sh = sheet_(tab);
    if (keep.length === all.length) return;
    sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), COLS[tab].length).clearContent();
    delete MEMO_[tab];
    append_(tab, keep);
  });
  log_('OWNER', 'DEMO_CLEARED', '');
}

/* ===================== 14. SCHEDULED WORK ===================== */

function installTriggers_() {
  var have = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  if (have.indexOf('queueTimer') < 0) ScriptApp.newTrigger('queueTimer').timeBased().everyMinutes(5).create();
  if (have.indexOf('morningRun') < 0) ScriptApp.newTrigger('morningRun').timeBased().everyDays(1).atHour(8).create();
  if (have.indexOf('weeklyRun') < 0) ScriptApp.newTrigger('weeklyRun').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(2).create();
}
/** Delivers waiting documents every 5 minutes. The lock is released after each one, so people can keep working. */
function queueTimer(e) {
  requireTrigger_(e);
  var start = Date.now(), seen = {};
  while (Date.now() - start < 240000) { if (!withLock_(function () { return runQueue_(1, seen); })) break; }
}
function weeklyRun(e) { requireTrigger_(e); backup_(); }
function backup_() {
  ss_().copy('Document Automation backup ' + today_());
  log_('SYSTEM', 'BACKUP', '');
}
/** A short summary for active admins and managers who have an email in the Users tab. Sent only if something is waiting. */
function morningRun(e) {
  requireTrigger_(e);
  MEMO_ = {};
  var to = read_('Users').filter(function (u) { return u.Active === 'Yes' && (u.Role === 'ADMIN' || u.Role === 'MANAGER') && u.Email && !isSample_(u.Email); }).map(function (u) { return u.Email; }), k = kpis_();
  if (!to.length || !(k.pending + k.attention + k.queued)) return;
  MailApp.sendEmail({ to: to.join(','), subject: settings_().Company_Name + ': ' + k.pending + ' documents awaiting approval', body: 'Awaiting approval: ' + k.pending + '\nIn the delivery queue: ' + k.queued + '\nNeed attention: ' + k.attention });
}
