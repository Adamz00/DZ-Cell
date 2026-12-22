const SHEET_NAMES = {
  TRANSACTIONS: 'Transactions',
  ADMINS: 'AdminAccounts',
  OWNER: 'OwnerProfile'
};

function doGet() {
  ensureSheetsExist();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('DZ Cell — Pencatat Keuangan & Monitoring Real-time')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function getDb() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheetsExist() {
  const ss = getDb();

  let txSheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!txSheet) {
    txSheet = ss.insertSheet(SHEET_NAMES.TRANSACTIONS);
    txSheet.appendRow([
      'id', 'type', 'date', 'amount', 'category', 'note',
      'adminUsername', 'adminName', 'adminShift', 'createdAt', 'updatedAt'
    ]);
    txSheet.setFrozenRows(1);
  }

  let adminSheet = ss.getSheetByName(SHEET_NAMES.ADMINS);
  if (!adminSheet) {
    adminSheet = ss.insertSheet(SHEET_NAMES.ADMINS);
    adminSheet.appendRow([
      'username', 'name', 'password', 'shift', 'color', 'active',
      'photo', 'role', 'label', 'konter', 'access', 'createdByOwner',
      'createdAt', 'updatedAt'
    ]);
    adminSheet.setFrozenRows(1);
  }

  let ownerSheet = ss.getSheetByName(SHEET_NAMES.OWNER);
  if (!ownerSheet) {
    ownerSheet = ss.insertSheet(SHEET_NAMES.OWNER);
    ownerSheet.appendRow(['username', 'password', 'name', 'konter', 'photo', 'updatedAt']);
    ownerSheet.appendRow(['owner', 'owner123', 'Owner DZ Cell', 'DZ Cell', '', Date.now()]);
    ownerSheet.setFrozenRows(1);
  }
}

function sheetToObjects(sheetName) {
  const ss = getDb();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    let hasValue = false;
    for (let j = 0; j < headers.length; j++) {
      const val = data[i][j];
      if (val !== '' && val !== null) hasValue = true;
      obj[headers[j]] = val instanceof Date
        ? Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : val;
    }
    if (hasValue) rows.push(obj);
  }
  return rows;
}

function getInitialData() {
  try {
    ensureSheetsExist();
    const ownerRows = sheetToObjects(SHEET_NAMES.OWNER);
    const owner = ownerRows[0] || {
      username: 'owner',
      password: 'owner123',
      name: 'Owner DZ Cell',
      konter: 'DZ Cell',
      photo: ''
    };

    const admins = sheetToObjects(SHEET_NAMES.ADMINS).map(a => ({
      ...a,
      username: String(a.username || '').toLowerCase(),
      password: String(a.password || ''),
      active: a.active === true || String(a.active).toLowerCase() === 'true',
      createdAt: Number(a.createdAt) || 0,
      updatedAt: Number(a.updatedAt) || 0
    }));

    const transactions = sheetToObjects(SHEET_NAMES.TRANSACTIONS).map(t => ({
      ...t,
      id: String(t.id),
      amount: Number(t.amount) || 0,
      createdAt: Number(t.createdAt) || 0,
      updatedAt: Number(t.updatedAt) || 0
    }));

    return {
      ok: true,
      owner,
      employees: admins,
      transactions,
      serverTime: Date.now()
    };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function getOwnerSummary() {
  try {
    ensureSheetsExist();
    const txs = sheetToObjects(SHEET_NAMES.TRANSACTIONS);
    let saldoAwal = 0;
    let pemasukan = 0;
    let saldoKeluar = 0;
    const perAdmin = {};

    txs.forEach(t => {
      const amt = Number(t.amount) || 0;
      const key = String(t.adminUsername || 'unknown').toLowerCase();
      if (!perAdmin[key]) {
        perAdmin[key] = {
          username: key,
          name: t.adminName || key,
          shift: t.adminShift || '-',
          saldoAwal: 0,
          pemasukan: 0,
          saldoKeluar: 0,
          jumlahTransaksi: 0
        };
      }
      perAdmin[key].jumlahTransaksi += 1;

      if (t.type === 'saldo_awal') {
        saldoAwal += amt;
        perAdmin[key].saldoAwal += amt;
      } else if (t.type === 'pemasukan') {
        pemasukan += amt;
        perAdmin[key].pemasukan += amt;
      } else {
        saldoKeluar += amt;
        perAdmin[key].saldoKeluar += amt;
      }
    });

    return {
      ok: true,
      total: {
        saldoAwal,
        pemasukan,
        saldoKeluar,
        sisaSaldo: saldoAwal + pemasukan - saldoKeluar,
        jumlahTransaksi: txs.length
      },
      perAdmin: Object.values(perAdmin).map(a => ({
        ...a,
        sisaSaldo: a.saldoAwal + a.pemasukan - a.saldoKeluar
      }))
    };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveOwnerProfile(payload) {
  try {
    ensureSheetsExist();
    const sheet = getDb().getSheetByName(SHEET_NAMES.OWNER);
    const row = [
      'owner',
      String(payload.password || 'owner123'),
      String(payload.name || 'Owner DZ Cell'),
      String(payload.konter || 'DZ Cell'),
      String(payload.photo || ''),
      Date.now()
    ];
    if (sheet.getLastRow() >= 2) {
      sheet.getRange(2, 1, 1, row.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function saveAdminAccount(emp, requesterRole) {
  try {
    if (requesterRole && String(requesterRole).toLowerCase() !== 'owner' && !emp.isSelfProfileUpdate) {
      return { ok: false, error: 'Akses ditolak: hanya Owner yang dapat mengelola akun admin.' };
    }
    ensureSheetsExist();
    const sheet = getDb().getSheetByName(SHEET_NAMES.ADMINS);
    const username = String(emp.username || '').toLowerCase().trim();
    const data = sheet.getDataRange().getValues();
    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().trim() === username) {
        rowIdx = i + 1;
        break;
      }
    }

    const rowValues = [
      username,
      emp.name || '',
      String(emp.password || ''),
      emp.shift || '',
      emp.color || 'emerald',
      emp.active !== false,
      emp.photo || '',
      'admin',
      'Admin',
      emp.konter || 'DZ Cell',
      emp.access || 'Catat & Kelola Transaksi Pribadi',
      emp.createdByOwner || 'Owner DZ Cell',
      Number(emp.createdAt) || Date.now(),
      Date.now()
    ];

    if (rowIdx > 0) {
      sheet.getRange(rowIdx, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }
    return { ok: true };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function deleteAdminAccount(username, requesterRole) {
  try {
    if (requesterRole && String(requesterRole).toLowerCase() !== 'owner') {
      return { ok: false, error: 'Akses ditolak: hanya Owner yang dapat menghapus akun admin.' };
    }
    ensureSheetsExist();
    const sheet = getDb().getSheetByName(SHEET_NAMES.ADMINS);
    const target = String(username || '').toLowerCase().trim();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).toLowerCase().trim() === target) {
        sheet.deleteRow(i + 1);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Akun tidak ditemukan' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function addTransaction(payload) {
  try {
    ensureSheetsExist();
    const sheet = getDb().getSheetByName(SHEET_NAMES.TRANSACTIONS);
    const id = 'tx_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
    const now = Date.now();
    const rowValues = [
      id,
      payload.type || 'pemasukan',
      payload.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      Number(payload.amount) || 0,
      payload.category || '',
      payload.note || '',
      String(payload.adminUsername || '').toLowerCase(),
      payload.adminName || '',
      payload.adminShift || '',
      Number(payload.createdAt) || now,
      now
    ];
    sheet.appendRow(rowValues);
    return { ok: true, id };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function updateTransaction(id, patch) {
  try {
    ensureSheetsExist();
    const sheet = getDb().getSheetByName(SHEET_NAMES.TRANSACTIONS);
    const data = sheet.getDataRange().getValues();
    const targetId = String(id);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === targetId) {
        const row = data[i];
        row[1] = patch.type !== undefined ? patch.type : row[1];
        row[2] = patch.date !== undefined ? patch.date : row[2];
        row[3] = patch.amount !== undefined ? Number(patch.amount) : row[3];
        row[4] = patch.category !== undefined ? patch.category : row[4];
        row[5] = patch.note !== undefined ? patch.note : row[5];
        row[10] = Date.now();
        sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Transaksi tidak ditemukan' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function deleteTransaction(id) {
  try {
    ensureSheetsExist();
    const sheet = getDb().getSheetByName(SHEET_NAMES.TRANSACTIONS);
    const data = sheet.getDataRange().getValues();
    const targetId = String(id);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === targetId) {
        sheet.deleteRow(i + 1);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Transaksi tidak ditemukan' };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}
