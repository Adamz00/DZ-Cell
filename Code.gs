/**
 * DZ Cell — Backend Google Apps Script
 * Spreadsheet tujuan: 14D-zppXX-h1z81GNXUnFdS5BLO6YnXdw9OzroeK3c6Q
 *
 * Jalankan setupDatabase() satu kali dari editor Apps Script.
 * Setelah itu deploy sebagai Web app.
 */
const SPREADSHEET_ID = '14D-zppXX-h1z81GNXUnFdS5BLO6YnXdw9OzroeK3c6Q';

const SHEETS = {
  OWNER: 'Owner',
  ADMINS: 'Admins',
  TRANSACTIONS: 'Transactions'
};

const HEADERS = {
  Owner: ['username', 'password', 'name', 'konter', 'photo'],
  Admins: ['username', 'name', 'password', 'shift', 'active', 'photo', 'role'],
  Transactions: ['id', 'type', 'date', 'amount', 'category', 'note',
    'adminUsername', 'adminName', 'adminShift', 'createdAt']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('DZ Cell — Pencatat Keuangan')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Jalankan satu kali untuk membuat sheet dan header yang diperlukan. */
function setupDatabase() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
      sh.setFrozenRows(1);
    } else {
      const current = sh.getRange(1, 1, 1, HEADERS[name].length).getValues()[0];
      if (current.join('|') !== HEADERS[name].join('|')) {
        throw new Error('Header sheet "' + name + '" tidak sesuai. Jangan ubah urutan kolom.');
      }
    }
  });

  const ownerSheet = ss.getSheetByName(SHEETS.OWNER);
  if (ownerSheet.getLastRow() < 2) {
    ownerSheet.appendRow(['owner', 'owner123', 'Owner DZ Cell', 'DZ Cell', '']);
  }
  return 'Database DZ Cell berhasil disiapkan.';
}

function db_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function rowsAsObjects_(sheetName) {
  const sh = db_().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const headers = values.shift().map(String);
  return values.filter(row => row.some(v => v !== '' && v !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });
}

function getInitialData() {
  setupDatabase();
  const owners = rowsAsObjects_(SHEETS.OWNER);
  const owner = owners[0] || {
    username: 'owner', password: 'owner123',
    name: 'Owner DZ Cell', konter: 'DZ Cell', photo: ''
  };
  const employees = rowsAsObjects_(SHEETS.ADMINS).map(a => ({
    username: String(a.username || ''),
    name: String(a.name || ''),
    password: String(a.password || ''),
    shift: String(a.shift || 'Pagi'),
    active: a.active === true || String(a.active).toLowerCase() === 'true',
    photo: String(a.photo || ''),
    role: 'admin'
  }));
  const transactions = rowsAsObjects_(SHEETS.TRANSACTIONS).map(t => ({
    id: String(t.id || ''),
    type: String(t.type || ''),
    date: normalizeDate_(t.date),
    amount: Number(t.amount) || 0,
    category: String(t.category || ''),
    note: String(t.note || ''),
    adminUsername: String(t.adminUsername || ''),
    adminName: String(t.adminName || ''),
    adminShift: String(t.adminShift || ''),
    createdAt: Number(t.createdAt) || 0
  }));
  return { ok: true, owner: {
    username: String(owner.username || 'owner'),
    password: String(owner.password || ''),
    name: String(owner.name || 'Owner DZ Cell'),
    konter: String(owner.konter || 'DZ Cell'),
    photo: String(owner.photo || '')
  }, employees, transactions };
}

function normalizeDate_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  if (!value) return '';
  const s = String(value);
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : s;
}

function appendObject_(sheetName, obj, headers) {
  const sh = db_().getSheetByName(sheetName);
  sh.appendRow(headers.map(h => obj[h] === undefined || obj[h] === null ? '' : obj[h]));
}

function addTransaction(payload) {
  if (!payload || !payload.date || !(Number(payload.amount) > 0)) {
    return { ok: false, error: 'Data transaksi tidak valid.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const item = Object.assign({}, payload, { id: 'tx_' + Utilities.getUuid() });
    appendObject_(SHEETS.TRANSACTIONS, item, HEADERS.Transactions);
    return { ok: true, id: item.id };
  } finally {
    lock.releaseLock();
  }
}

function updateTransaction(id, payload) {
  const sh = db_().getSheetByName(SHEETS.TRANSACTIONS);
  if (!sh || sh.getLastRow() < 2) return { ok: false, error: 'Transaksi tidak ditemukan.' };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  const index = ids.indexOf(String(id));
  if (index < 0) return { ok: false, error: 'Transaksi tidak ditemukan.' };
  const row = index + 2;
  const old = rowsAsObjects_(SHEETS.TRANSACTIONS)[index];
  const updated = Object.assign({}, old, payload, { id: String(id) });
  sh.getRange(row, 1, 1, HEADERS.Transactions.length)
    .setValues([HEADERS.Transactions.map(h => updated[h] === undefined ? '' : updated[h])]);
  return { ok: true };
}

function deleteTransaction(id) {
  const sh = db_().getSheetByName(SHEETS.TRANSACTIONS);
  if (!sh || sh.getLastRow() < 2) return { ok: false, error: 'Transaksi tidak ditemukan.' };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  const index = ids.indexOf(String(id));
  if (index < 0) return { ok: false, error: 'Transaksi tidak ditemukan.' };
  sh.deleteRow(index + 2);
  return { ok: true };
}

function saveOwnerProfile(payload) {
  const sh = db_().getSheetByName(SHEETS.OWNER);
  const row = [ 'owner', payload.password || '', payload.name || '',
    payload.konter || 'DZ Cell', payload.photo || '' ];
  if (sh.getLastRow() < 2) sh.appendRow(row);
  else sh.getRange(2, 1, 1, row.length).setValues([row]);
  return { ok: true };
}

function saveAdminAccount(emp, actorRole) {
  if (actorRole !== 'owner') return { ok: false, error: 'Akses ditolak.' };
  if (!emp || !String(emp.username || '').trim()) {
    return { ok: false, error: 'Username admin wajib diisi.' };
  }
  const sh = db_().getSheetByName(SHEETS.ADMINS);
  const all = rowsAsObjects_(SHEETS.ADMINS);
  const index = all.findIndex(x => String(x.username).toLowerCase() === String(emp.username).toLowerCase());
  const item = {
    username: String(emp.username).trim().toLowerCase(),
    name: emp.name || '',
    password: emp.password || '',
    shift: emp.shift || 'Pagi',
    active: emp.active !== false,
    photo: emp.photo || '',
    role: 'admin'
  };
  const values = HEADERS.Admins.map(h => item[h] === undefined ? '' : item[h]);
  if (index >= 0) sh.getRange(index + 2, 1, 1, values.length).setValues([values]);
  else sh.appendRow(values);
  return { ok: true };
}

function deleteAdminAccount(username, actorRole) {
  if (actorRole !== 'owner') return { ok: false, error: 'Akses ditolak.' };
  const sh = db_().getSheetByName(SHEETS.ADMINS);
  if (!sh || sh.getLastRow() < 2) return { ok: false, error: 'Admin tidak ditemukan.' };
  const usernames = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().flat();
  const index = usernames.findIndex(x => x.toLowerCase() === String(username).toLowerCase());
  if (index < 0) return { ok: false, error: 'Admin tidak ditemukan.' };
  sh.deleteRow(index + 2);
  return { ok: true };
}


/** Menyisipkan file HTML pendukung (Style dan Script) ke template utama. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
