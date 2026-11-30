// Forex Dashboard backend. Paste into Extensions > Apps Script of your spreadsheet.
// Project Settings > Script properties: ADMIN_KEY = secret code used to sign up an Admin.
const SHEET = 'Transactions';
const HEAD = ['id','year','month','particulars','usd','aed','inr','version','party','set'];
const PARTY_LIST = ['NIM', 'TURKEY B2B', 'COO GROUP', 'DMC ONLINE', 'DUBAI GRP', 'SRI LANKA', 'NEPAL', 'BANGLA', 'PUNE GROUP'];
const STATEMENTS = [['Dashboard Statement', ['NIM', 'TURKEY B2B']],
  ['COO Statement', ['COO GROUP', 'DMC ONLINE']], ['Dubai Statement', ['DUBAI GRP']],
  ['Sri Lanka Statement', ['SRI LANKA']], ['Nepal Statement', ['NEPAL']], ['Bangla Statement', ['BANGLA']],
  ['Pune Statement', ['PUNE GROUP']]];
const MONTHS = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];

function doGet() { return reply({ok: true, message: 'Forex backend is running'}); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  let authed = true;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'ping') return reply({ok: true});
    lock.waitLock(20000);
    const props = PropertiesService.getScriptProperties();
    const cache = CacheService.getScriptCache();
    const name = String(req.user || '').trim().toLowerCase();

    if (req.action === 'signup' || req.action === 'login') {
      if (!/^[a-z0-9._-]{3,30}$/.test(name)) throw new Error('Username: 3-30 letters, numbers, . _ -');
      const found = readUser(props, name);
      if (req.action === 'signup') {
        const code = props.getProperty('ADMIN_KEY');
        if (req.setup && (!code || req.setup !== code)) throw new Error('Wrong Admin setup code.');
        if (found && !req.setup) throw new Error('That username is taken.');
        if (String(req.pass).length < 8) throw new Error('Password needs 8 characters or more.');
        const salt = Utilities.getUuid();
        writeUser(props, name, {salt: salt, hash: hash(req.pass, salt), role: req.setup ? 'ADMIN' : 'PENDING', tabs: []});
        audit(name, req.setup ? 'Admin sign-up / password reset' : 'Signed up', 'Users', '', '');
        return reply({ok: true});
      }
      const fails = Number(cache.get('F_' + name)) || 0;
      if (fails >= 5) throw new Error('Too many attempts. Try again in 15 minutes.');
      if (!found || found.hash !== hash(req.pass, found.salt)) {
        cache.put('F_' + name, String(fails + 1), 900);
        throw new Error('Wrong username or password.');
      }
      if (found.role === 'PENDING') throw new Error('Your account is waiting for Admin approval.');
      req.token = Utilities.getUuid() + Utilities.getUuid();
      cache.put('S_' + req.token, JSON.stringify({user: name, salt: found.salt}), 21600);
    }

    const session = JSON.parse(cache.get('S_' + req.token) || 'null');
    const account = session && readUser(props, session.user);
    if (!account || account.salt !== session.salt || account.role === 'PENDING') {
      authed = false;
      throw new Error('Please log in again.');
    }
    if (req.action === 'logout') { cache.remove('S_' + req.token); return reply({ok: true}); }
    const admin = account.role === 'ADMIN';
    const out = {ok: true, role: account.role, user: session.user};
    if (req.action === 'login') out.token = req.token;

    if (['users', 'setRole', 'setTabs'].indexOf(req.action) >= 0) {
      if (!admin) throw new Error('Admin only.');
      if (req.action === 'setRole') {
        const target = readUser(props, name);
        if (!target || name === session.user) throw new Error('That user cannot be changed.');
        if (req.newRole === 'REMOVE') props.deleteProperty('U_' + name);
        else if (['PENDING', 'VIEWER', 'EDITOR', 'ADMIN'].indexOf(req.newRole) >= 0) {
          target.role = req.newRole;
          writeUser(props, name, target);
        }
      }
      if (req.action === 'setTabs') {
        const person = readUser(props, name);
        if (!person) throw new Error('User not found.');
        person.tabs = ALL_TABS.filter(function (t) { return (req.tabs || []).indexOf(t) >= 0; });
        writeUser(props, name, person);
      }
      out.users = props.getKeys().filter(function (k) { return k.indexOf('U_') === 0; }).sort()
        .map(function (k) { const u = readUser(props, k.slice(2)); return {user: k.slice(2), role: u.role, tabs: tabsOf(u)}; });
    }

    const sh = getSheet();
    const tabs = tabsOf(account);
    checkAccess(sh, req, tabs);
    const before = auditState(sh, req);
    if (req.action === 'save') {
      if (!admin && account.role !== 'EDITOR') throw new Error('You have view-only access.');
      save(sh, req, admin);
    } else if (req.action === 'audit') {
      if (!admin) throw new Error('Admin only.');
      out.audit = auditList();
    } else if (req.action === 'fileUpload') {
      if (!admin && account.role !== 'EDITOR') throw new Error('You have view-only access.');
      attachSave(req.file, session.user);
    } else if (req.action === 'fileGet') {
      out.file = attachGet(req.id);
    } else if (req.action === 'fileDelete') {
      if (!admin) throw new Error('Only the Admin can delete attachments.');
      attachDelete(req.id);
    } else if (req.action === 'noteSave') {
      if (!admin) throw new Error('Only the Admin can update the note.');
      props.setProperty('CALC_NOTE', String(req.note || '').slice(0, 2000));
    } else if (req.action === 'calcSave') {
      if (!admin && account.role !== 'EDITOR') throw new Error('You have view-only access.');
      calcSave(req.calc, session.user);
    } else if (req.action === 'cbSave') {
      if (!admin && account.role !== 'EDITOR') throw new Error('You have view-only access.');
      cbSave(req, admin);
    } else if (req.action === 'cbDelete') cbDelete(req, admin);
    else if (req.action === 'delete') remove(sh, req, admin);
    else if (['list', 'login', 'users', 'setRole', 'setTabs'].indexOf(req.action) < 0) throw new Error('Unknown action.');
    SpreadsheetApp.flush();
    auditChange(sh, req, session.user, before);
    out.records = list(sh);
    out.cash = cbList();
    out.note = props.getProperty('CALC_NOTE') || '';
    if (req.action === 'save' || req.action === 'delete') {
      try { buildStatement(out.records); } catch (e2) { console.log('Statement: ' + e2.message); }
    }
    out.tabs = tabs;
    out.records = out.records.filter(function (r) { return tabs.indexOf(tabOfParty(r.party)) >= 0; });
    if (tabs.indexOf('cb') < 0) out.cash = [];
    if (tabs.indexOf('calc') < 0) out.note = '';
    out.files = tabs.indexOf('calc') < 0 ? [] : attachList();
    return reply(out);
  } catch (err) {
    return reply(authed ? {ok: false, error: err.message} : {ok: false, auth: false, error: err.message});
  } finally {
    lock.releaseLock();
  }
}

function readUser(props, name) { return JSON.parse(props.getProperty('U_' + name) || 'null'); }
function writeUser(props, name, data) { props.setProperty('U_' + name, JSON.stringify(data)); }
function hash(pass, salt) {
  let value = salt + pass;
  for (let i = 0; i < 500; i++) {
    value = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value + salt));
  }
  return value;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
  }
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  return sh;
}

function rows(sh) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, HEAD.length).getValues() : [];
}

function list(sh) {
  const out = [];
  rows(sh).forEach(function (r, i) {
    if (!r[1] || !r[2]) return;
    if (!r[0]) { // row typed or pasted by hand: give it an ID
      r[0] = 'FX-' + Utilities.getUuid();
      sh.getRange(i + 2, 1).setValue(r[0]);
    }
    out.push({id: String(r[0]), year: Number(r[1]), month: String(r[2]).trim().toUpperCase().slice(0, 3),
      particulars: String(r[3]), usd: Number(r[4]) || 0, aed: Number(r[5]) || 0, inr: Number(r[6]) || 0,
      version: String(r[7]),
      party: String(r[8] || 'NIM').trim().toUpperCase(), set: Number(r[9]) || 1});
  });
  return out;
}

function find(sh, id) {
  const data = rows(sh);
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === id) return {row: i + 2, version: String(data[i][7])};
  }
  return null;
}

function checkUnchanged(hit, req) {
  if (!hit) throw new Error('This transaction was deleted by another user.');
  if (hit.version !== String(req.baseVersion)) {
    throw new Error('Another user changed this transaction. Clear the form, sync, then try again.');
  }
}

function save(sh, req, admin) {
  const r = req.record;
  const part = String(r.particulars || '').trim().toUpperCase();
  const year = Number(r.year);
  if (!r.id || !(year >= 2000 && year <= 2100) || MONTHS.indexOf(r.month) < 0 || !part) {
    throw new Error('Invalid year, month or particulars.');
  }
  if (/^[=+\-@]/.test(part)) throw new Error('Particulars cannot start with = + - or @.');
  if (PARTY_LIST.indexOf(r.party) < 0) throw new Error('Unknown party.');
  const hit = find(sh, String(r.id));
  if (hit && req.isNew) { // a retried add: accept only if nothing differs
    const old = sh.getRange(hit.row, 1, 1, HEAD.length).getValues()[0];
    const same = Number(old[4]) === (Number(r.usd) || 0) && Number(old[5]) === (Number(r.aed) || 0) &&
      Number(old[6]) === (Number(r.inr) || 0) && String(old[3]) === part;
    if (same) return;
  }
  if (hit || !req.isNew) {
    if (!admin) throw new Error('Only the Admin can edit entries.');
    checkUnchanged(hit, req);
  }
  const row = hit ? hit.row : sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, HEAD.length).setValues([[String(r.id), year, r.month, part,
    Number(r.usd) || 0, Number(r.aed) || 0, Number(r.inr) || 0, Date.now(),
    r.party, Number(r.set) || 1]]);
}

function remove(sh, req, admin) {
  if (!admin) throw new Error('Only the Admin can delete entries.');
  const hit = find(sh, String(req.id));
  checkUnchanged(hit, req);
  sh.deleteRow(hit.row);
}

// Run from the Apps Script editor to create or reset an Admin.
// Fill in both values, Run, then set PASSWORD back to '' and save.
function createAdmin() {
  const USERNAME = 'admin';
  const PASSWORD = '';
  const name = USERNAME.trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(name)) throw new Error('Username: 3-30 letters, numbers, . _ -');
  if (PASSWORD.length < 8) throw new Error('Password needs 8 characters or more.');
  const salt = Utilities.getUuid();
  writeUser(PropertiesService.getScriptProperties(), name,
    {salt: salt, hash: hash(PASSWORD, salt), role: 'ADMIN'});
  CacheService.getScriptCache().remove('F_' + name);
  console.log('Admin ready: ' + name);
}

// ---- Statement tab laid out like the dashboard (rebuilt automatically) ----
function refreshStatement() { buildStatement(list(getSheet())); }

function onEdit(e) {
  if (!e) return;
  const tab = e.range.getSheet().getName();
  if (tab === SHEET || tab === 'CashBook') {
    const single = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
    audit('(direct sheet edit)', 'Edited in sheet', tab + ' ' + e.range.getA1Notation(),
      single ? e.oldValue || '' : '(several cells)', single ? e.value || '' : '(several cells)');
  }
  if (tab === SHEET) refreshStatement();
}

function buildStatement(records) {
  STATEMENTS.forEach(function (s) {
    buildOne(s[0], s[1], records.filter(function (r) { return s[1].indexOf(r.party) >= 0; }));
  });
}

function buildOne(title, parties, records) {
  const multi = parties.length > 1;
  const width = multi ? 16 : 8;
  const cur = ['usd', 'aed', 'inr'];
  const sum = function (rows, party, part) {
    return cur.map(function (c) {
      return rows.reduce(function (t, r) {
        return r.party === party && r.particulars === part ? t + r[c] : t;
      }, 0);
    });
  };
  const round = function (v) { return Math.round(v * 100) / 100; };
  const line = function (year, month, label, vals) {
    const t = cur.map(function (c, i) { return round(vals.reduce(function (a, v) { return a + v[i]; }, 0)); });
    let out = [year, month, label];
    if (multi) vals.forEach(function (v) { out = out.concat(v.map(round), ['']); });
    return out.concat(t, [t[0] ? t[2] / t[0] : '-', t[1] ? t[2] / t[1] : '-']);
  };
  const groups = {};
  records.forEach(function (r) {
    if (r.particulars === 'OPENING BALANCE') return;
    const key = r.year * 10000 + (MONTHS.indexOf(r.month) + 1) * 100 + r.set;
    (groups[key] = groups[key] || []).push(r);
  });

  const closing = parties.map(function (p) { return sum(records, p, 'OPENING BALANCE'); });
  const opening = line('', '', 'OPENING', closing);
  const body = [opening];
  const colors = ['#ffe3d1'];

  Object.keys(groups).sort(function (x, y) { return x - y; }).forEach(function (key) {
    const items = groups[key];
    const add = function (label, values, color) {
      body.push(line(items[0].year, items[0].month, label, values));
      colors.push(color);
    };
    const parts = {};
    ['CONFIRMATION', 'PAYMENT', 'ADJUSTMENT'].forEach(function (k) {
      parts[k] = parties.map(function (p) { return sum(items, p, k); });
      if (k !== 'ADJUSTMENT' || items.some(function (r) { return r.particulars === k; })) {
        add(k, parts[k], '#f5f6ff');
      }
    });
    const pnl = parties.map(function (p, n) {
      return cur.map(function (c, i) {
        const v = parts.CONFIRMATION[n][i] - parts.PAYMENT[n][i] + parts.ADJUSTMENT[n][i];
        closing[n][i] += v;
        return v;
      });
    });
    add('FOREX P&L', pnl, '#ffd666');
  });
  body.push(line('', '', 'EXTRA PAID', closing));
  colors.push('#92d050');

  let top = ['', '', ''], sub = ['YEAR', 'MONTH', 'PARTICULARS'];
  const blocks = multi ? parties.concat(['TOTAL']) : parties;
  blocks.forEach(function (name, n) {
    const last = n === blocks.length - 1;
    top = top.concat([name, '', ''], last ? ['', ''] : ['']);
    sub = sub.concat(['USD', 'AED', 'INR'], last ? ['USD ROE', 'AED ROE'] : ['']);
  });
  const values = [top, sub].concat(body);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(title) || ss.insertSheet(title);
  sh.clear();
  const n = values.length;
  if (sh.getMaxRows() < n) sh.insertRowsAfter(sh.getMaxRows(), n - sh.getMaxRows());
  const all = sh.getRange(1, 1, n, width);
  all.setValues(values).setFontSize(10)
    .setBorder(true, true, true, true, true, true, '#9aa6b6', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1, 1, 2, width).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#e9e8f8');
  (multi ? [[4, 3, '#3b2f9e'], [8, 3, '#0b7274'], [12, 5, '#a83e12']] : [[4, 5, '#3b2f9e']]).forEach(function (b) {
    sh.getRange(1, b[0], 1, b[1]).merge().setBackground(b[2]).setFontColor('#ffffff');
  });
  sh.getRange(3, 1, body.length, width).setBackgrounds(colors.map(function (c) { return Array(width).fill(c); }));
  sh.getRange(3, 4, body.length, width - 5).setNumberFormat('#,##0.00;[Red](#,##0.00);"-"');
  sh.getRange(3, width - 1, body.length, 1).setNumberFormat('0.000');
  sh.getRange(3, width, body.length, 1).setNumberFormat('0.00');
  sh.getRange(n, 1, 1, width).setFontWeight('bold');
  sh.setFrozenRows(2);
  sh.setColumnWidths(1, 2, 60);
  sh.setColumnWidth(3, 130);
  sh.setColumnWidths(4, width - 3, 105);
  (multi ? [7, 11] : []).forEach(function (c) {
    sh.setColumnWidth(c, 15);
    sh.getRange(1, c, n, 1).setBackground('#000000');
  });
}

// ---- Cash book (CB tab) ----
const CB_HEAD = ['id', 'date', 'particulars', 'qc', 'roe', 'amount', 'side', 'type', 'version'];
const CB_TYPES = ['Sale', 'Sale return', 'Purchase', 'Profit', 'Expense', 'Interbranch adj', 'Converted', 'MCash', 'Opening balance'];

function cbSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('CashBook');
  if (!sh) {
    sh = ss.insertSheet('CashBook');
    sh.appendRow(CB_HEAD);
    sh.setFrozenRows(1);
  }
  return sh;
}

function cbList() {
  const sh = cbSheet();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, n, CB_HEAD.length).getValues().filter(function (r) { return r[0]; }).map(function (r) {
    const date = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]);
    return {id: String(r[0]), date: date, particulars: String(r[2]), qc: String(r[3]), roe: Number(r[4]) || 0,
      amount: Number(r[5]) || 0, side: String(r[6]), type: String(r[7]), version: String(r[8])};
  });
}

function cbFind(id) {
  const sh = cbSheet();
  const all = sh.getDataRange().getValues();
  for (let i = 1; i < all.length; i++) {
    if (String(all[i][0]) === String(id)) return {row: i + 1, version: String(all[i][8]), values: all[i]};
  }
  return null;
}

function cbSave(req, admin) {
  const e = req.entry;
  const text = [String(e.particulars || '').trim(), String(e.qc || '').trim()];
  if (!e.id || !/^\d{4}-\d{2}-\d{2}$/.test(e.date) || !text[0] || !(Number(e.amount) > 0) ||
      ['R', 'P'].indexOf(e.side) < 0 || CB_TYPES.indexOf(e.type) < 0) throw new Error('Invalid cash book entry.');
  if (/^[=+@]/.test(text[0]) || /^[=+@]/.test(text[1])) throw new Error('Text cannot start with = + or @.');
  const hit = cbFind(e.id);
  if (hit && req.isNew && Number(hit.values[5]) === Number(e.amount) && String(hit.values[2]) === text[0]) return;
  if (hit || !req.isNew) {
    if (!admin) throw new Error('Only the Admin can edit entries.');
    checkUnchanged(hit, req);
  }
  const sh = cbSheet();
  const range = sh.getRange(hit ? hit.row : sh.getLastRow() + 1, 1, 1, CB_HEAD.length);
  range.setNumberFormats([['@', '@', '@', '@', '0.0000', '0.00', '@', '@', '0']]);
  range.setValues([[e.id, e.date, text[0], text[1], Number(e.roe) || 0, Number(e.amount), e.side, e.type, Date.now()]]);
}

function cbDelete(req, admin) {
  if (!admin) throw new Error('Only the Admin can delete entries.');
  const hit = cbFind(req.id);
  checkUnchanged(hit, req);
  cbSheet().deleteRow(hit.row);
}

// ---- Calculator tab ----
function setupCalculator() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Calculator');
  if (!sh) {
    sh = ss.insertSheet('Calculator');
    sh.appendRow(['SAVED ON', 'USER', 'USD', 'usd to inr', 'INR', 'inr to aed', 'reaching', 'demand', 'short aed', 'short usd', 'DEMAND', 'id']);
    sh.getRange(1, 1, 1, 12).setFontWeight('bold').setBackground('#ffd966');
    sh.setFrozenRows(1);
  }
  return sh;
}

function calcSave(c, user) {
  const usd = Number(c.usd), toInr = Number(c.toInr), toAed = Number(c.toAed);
  if (!/^CL-[a-z0-9-]+$/.test(c.id) || !(usd > 0 && toInr > 0 && toAed > 0)) throw new Error('Fill all three orange boxes.');
  const sh = setupCalculator();
  const last = sh.getLastRow();
  if (last > 1 && sh.getRange(2, 12, last - 1, 1).getValues().some(function (r) { return r[0] === c.id; })) return;
  const n = last + 1;
  sh.getRange(n, 1, 1, 12).setValues([[new Date(), user, usd, toInr, '=C' + n + '*D' + n, toAed,
    '=E' + n + '/F' + n, '=C' + n + '*3.67', '=H' + n + '-G' + n, '=I' + n + '/3.67', '=C' + n + '+J' + n, c.id]]);
  sh.getRange(n, 1).setNumberFormat('dd-mm-yyyy hh:mm');
  sh.getRange(n, 3).setNumberFormat('0.00');
  sh.getRange(n, 5).setNumberFormat('0.##');
  sh.getRange(n, 7, 1, 3).setNumberFormat('0');
  sh.getRange(n, 10, 1, 2).setNumberFormat('0.00');
  [3, 4, 6].forEach(function (col) { sh.getRange(n, col).setBackground('#ffc000'); });
  sh.getRange(n, 11).setBackground('#ffff00');
}

// ---- Tab access ----
const ALL_TABS = STATEMENTS.map(function (s, i) { return 'g' + i; }).concat(['ledger', 'cb', 'calc']);

// Admins see everything. Accounts created before tab access existed keep all tabs.
function tabsOf(u) { return u.role === 'ADMIN' || !u.tabs ? ALL_TABS : u.tabs; }

function tabOfParty(party) {
  for (let i = 0; i < STATEMENTS.length; i++) {
    if (STATEMENTS[i][1].indexOf(party) >= 0) return 'g' + i;
  }
  return '';
}

function checkAccess(sh, req, tabs) {
  const need = function (tab) {
    if (tabs.indexOf(tab) < 0) throw new Error('You do not have access to this tab.');
  };
  if (req.action === 'cbSave' || req.action === 'cbDelete') need('cb');
  if (['calcSave', 'fileUpload', 'fileGet', 'fileDelete'].indexOf(req.action) >= 0) need('calc');
  if (req.action === 'save') need(tabOfParty(req.record.party));
  if (req.action === 'save' || req.action === 'delete') {
    const hit = find(sh, String(req.action === 'save' ? req.record.id : req.id));
    if (hit) need(tabOfParty(String(sh.getRange(hit.row, 9).getValue() || 'NIM').trim().toUpperCase()));
  }
}

// ---- Calculator attachments: private Drive folder + "Attachments" index tab ----
// Run setupAttachments once from the editor to grant Drive permission.
function setupAttachments() { attachFolder(); attachSheet(); }

function attachFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ATTACH_FOLDER');
  if (id) return DriveApp.getFolderById(id);
  const folder = DriveApp.createFolder('Forex Dashboard Attachments');
  props.setProperty('ATTACH_FOLDER', folder.getId());
  return folder;
}

function attachSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Attachments');
  if (!sh) {
    sh = ss.insertSheet('Attachments');
    sh.appendRow(['id', 'name', 'size', 'user', 'date']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function attachList() {
  const sh = attachSheet();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 5).getDisplayValues().filter(function (r) { return r[0]; }).map(function (r) {
    return {id: r[0], name: r[1], size: Number(r[2]) || 0, user: r[3], date: r[4]};
  });
}

function attachSave(file, user) {
  const name = String(file.name || '').replace(/[\\\/]/g, '_').replace(/^[=+\-@\s]+/, '').slice(-120);
  if (!/\.(pdf|jpe?g|png|gif|webp|docx?|xlsx?|csv|txt)$/i.test(name)) throw new Error('This file type is not allowed.');
  const bytes = Utilities.base64Decode(file.data);
  if (!bytes.length || bytes.length > 5 * 1024 * 1024) throw new Error('File must be 5 MB or smaller.');
  const saved = attachFolder().createFile(Utilities.newBlob(bytes, file.type || 'application/octet-stream', name));
  const sh = attachSheet();
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, 5);
  range.setNumberFormat('@');
  range.setValues([[saved.getId(), name, String(bytes.length), user,
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm')]]);
}

// Only serves files that are both listed and inside the attachments folder.
function attachFind(id) {
  const index = attachList().map(function (f) { return f.id; }).indexOf(String(id));
  if (index < 0) throw new Error('Attachment not found.');
  const file = DriveApp.getFileById(String(id));
  const folderId = attachFolder().getId();
  const parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === folderId) return {file: file, index: index};
  }
  throw new Error('Attachment not found.');
}

function attachGet(id) {
  const file = attachFind(id).file;
  return {name: file.getName(), data: Utilities.base64Encode(file.getBlob().getBytes())};
}

function attachDelete(id) {
  const hit = attachFind(id);
  hit.file.setTrashed(true);
  const sh = attachSheet();
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === String(id)) { sh.deleteRow(i + 2); return; }
  }
}

// ---- Audit log ----
function auditSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('AuditLog');
  if (!sh) {
    sh = ss.insertSheet('AuditLog');
    sh.appendRow(['TIME', 'USER', 'ACTION', 'AREA', 'BEFORE', 'AFTER']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// A logging problem is reported but never blocks the change itself.
function audit(user, action, area, before, after) {
  try {
    const safe = function (v) { return String(v).slice(0, 2000).replace(/^[=+\-@]/, "'$&"); };
    const sh = auditSheet();
    const range = sh.getRange(sh.getLastRow() + 1, 1, 1, 6);
    range.setNumberFormat('@');
    range.setValues([[Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MM-yyyy HH:mm:ss'),
      user, action, area, safe(before), safe(after)]]);
  } catch (e) { console.log('Audit failed: ' + e.message); }
}

function auditList() {
  const sh = auditSheet();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - 499);
  return sh.getRange(start, 1, last - start + 1, 6).getDisplayValues().reverse();
}

// Text description of the item a request is about, as it currently stands.
function auditState(sh, req) {
  const byId = function (items, id) { return items.filter(function (x) { return x.id === String(id); })[0]; };
  if (req.action === 'save' || req.action === 'delete') {
    const r = byId(list(sh), req.action === 'save' ? req.record.id : req.id);
    return r ? [r.year + ' ' + r.month, r.party, r.particulars, 'USD ' + r.usd, 'AED ' + r.aed, 'INR ' + r.inr, 'block ' + r.set].join(' | ') : '';
  }
  if (req.action === 'cbSave' || req.action === 'cbDelete') {
    const c = byId(cbList(), req.action === 'cbSave' ? req.entry.id : req.id);
    return c ? [c.date, c.side === 'R' ? 'Receipt' : 'Payment', c.particulars, c.type, 'QC ' + c.qc, 'ROE ' + c.roe, 'Amount ' + c.amount].join(' | ') : '';
  }
  if (req.action === 'noteSave') return PropertiesService.getScriptProperties().getProperty('CALC_NOTE') || '';
  if (req.action === 'fileDelete') { const f = byId(attachList(), req.id); return f ? f.name : ''; }
  return '';
}

function auditChange(sh, req, user, before) {
  const a = req.action;
  const areas = {save: 'Transactions', delete: 'Transactions', cbSave: 'Cash book', cbDelete: 'Cash book',
    calcSave: 'Calculator', noteSave: 'Calculator note', fileUpload: 'Attachments', fileDelete: 'Attachments',
    setRole: 'Users', setTabs: 'Users'};
  if (!areas[a]) return;
  let after = auditState(sh, req);
  let action = a === 'delete' || a === 'cbDelete' || a === 'fileDelete' ? 'Deleted' : before ? 'Edited' : 'Added';
  if (a === 'calcSave') after = 'USD ' + req.calc.usd + ' | usd to inr ' + req.calc.toInr + ' | inr to aed ' + req.calc.toAed;
  if (a === 'fileUpload') after = req.file.name;
  if (a === 'setRole') { action = 'Changed level'; after = req.user + ' -> ' + req.newRole; }
  if (a === 'setTabs') { action = 'Changed tab access'; after = req.user + ' -> ' + (req.tabs || []).join(', '); }
  if ((a === 'save' || a === 'cbSave' || a === 'noteSave') && before === after) return;
  audit(user, action, areas[a], before, after);
}
