/**
 * ============================================================================
 * WABA COEX V2.1 — Google Apps Script Backend (apps-script/Code.gs)
 * Mendukung: Login, Register (PENDING -> APPROVED), Admin Role & Granular
 * Staff Permissions, 20-Kolom Order History + Dedup Customer DB (Latest
 * Order Year), Hold 2 Hari, Rule Engine History, dan Full Live Sync.
 * ============================================================================
 */

// Akun pendaftar pertama pada sheet WEB_USERS otomatis menjadi Owner ADMIN (APPROVED).

const SHEETS = {
  USERS: 'WEB_USERS',
  ORDERS_RAW: 'ORDER_HISTORY_RAW',
  CUSTOMER_DB: 'CUSTOMER_DB',
  MASTER_LOOKUP: 'MASTER_LOOKUP',
  RESULT_RAW: 'RESULT_RAW',
  RESULT_ORDER: 'RESULT_ORDER',
  EXCLUDE_DB: 'EXCLUDE_DATABASE',
  ORDER_OVERRIDE: 'ORDER_OVERRIDE',
  REPLY_HOLD: 'REPLY_HOLD_2D',
  BATCH_MASTER: 'BATCH_MASTER',
  RULES_CONFIG: 'SEGMENT_RULES_CONFIG',
  CONTENT_TODAY: 'CONTENT_TODAY'
};

function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || 'sync').toLowerCase();

  try {
    ensureCoreSheets_();
    if (action === 'login') {
      return jsonOut_(handleLogin_(params.email, params.pin));
    }
    if (action === 'sync') {
      return jsonOut_(handleSync_());
    }
    return jsonOut_({ ok: false, error: 'Action GET tidak dikenal: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    ensureCoreSheets_();
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = String(body.action || '').toLowerCase();

    switch (action) {
      case 'register':
        return jsonOut_(handleRegister_(body));
      case 'approve_user':
        return jsonOut_(handleApproveUser_(body));
      case 'update_permissions':
        return jsonOut_(handleUpdatePermissions_(body));
      case 'reset_pin':
        return jsonOut_(handleResetPin_(body));
      case 'add_customers':
        return jsonOut_(handleAddCustomers_(body));
      default:
        return jsonOut_({ ok: false, error: 'Action POST tidak dikenal: ' + action });
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureCoreSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schemas = {
    [SHEETS.USERS]: ['email', 'nama', 'pin', 'role', 'status', 'permissions_json', 'created_at', 'updated_at'],
    [SHEETS.ORDERS_RAW]: [
      'order_date', 'name', 'whatsapp', 'address', 'district', 'city', 'post_code',
      'notes', 'product', 'variable_1', 'variable_2', 'variable_3',
      'piece', 'price', 'amount', 'shipping_cost', 'paid_transfer',
      'cost_offer', 'cogs', 'gross_profit', 'order_year', 'ingested_at'
    ],
    [SHEETS.CUSTOMER_DB]: [
      'whatsapp', 'name', 'latest_order_date', 'latest_order_year', 'first_order_year',
      'order_count', 'total_pc', 'total_amount', 'city', 'address', 'address_changed',
      'active', 'updated_at'
    ],
    [SHEETS.MASTER_LOOKUP]: ['whatsapp', 'latest_order_year', 'latest_order_date', 'order_count', 'total_amount', 'city'],
    [SHEETS.RESULT_RAW]: ['id', 'phone_number', 'contact_name', 'status', 'error_code', 'blast_code', 'hours_ago', 'sent_streak', 'failed_streak', 'note'],
    [SHEETS.RESULT_ORDER]: ['order_id', 'nama_depan', 'telepon', 'status_pembayaran', 'days_ago'],
    [SHEETS.EXCLUDE_DB]: ['whatsapp', 'name', 'reason', 'active'],
    [SHEETS.ORDER_OVERRIDE]: ['order_id', 'nama', 'status', 'note'],
    [SHEETS.REPLY_HOLD]: ['whatsapp', 'name', 'status_label', 'note', 'created_at', 'expires_at'],
    [SHEETS.BATCH_MASTER]: ['blast_code', 'cycle_name', 'schedule', 'target_segment', 'manual_run_override', 'est_cost_idr', 'read', 'delivered', 'sent', 'failed'],
    [SHEETS.RULES_CONFIG]: ['version_id', 'label', 'created_by', 'created_at', 'rules_json'],
    [SHEETS.CONTENT_TODAY]: ['blast_code', 'schedule', 'funnel_stage', 'image_url', 'copywriting', 'footer_text', 'ctas_json']
  };

  Object.keys(schemas).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.appendRow(schemas[name]);
      sh.setFrozenRows(1);
    } else if (sh.getLastRow() === 0) {
      sh.appendRow(schemas[name]);
      sh.setFrozenRows(1);
    }
  });

  // Tidak ada akun admin hardcode; pendaftar pertama otomatis menjadi ADMIN (APPROVED).
}

function normalizePhone_(raw) {
  let d = String(raw || '').replace(/[^\d]/g, '');
  if (d.indexOf('0') === 0) d = '62' + d.slice(1);
  return /^62\d{8,14}$/.test(d) ? d : '';
}

function parsePermissions_(raw) {
  if (!raw) return { canEditLogo: false, canCreateWorkbook: false, canEditRules: false };
  try {
    const obj = typeof raw === 'string' ? JSON.parse(raw) : raw;
    return {
      canEditLogo: Boolean(obj.canEditLogo),
      canCreateWorkbook: Boolean(obj.canCreateWorkbook),
      canEditRules: Boolean(obj.canEditRules)
    };
  } catch (e) {
    return { canEditLogo: false, canCreateWorkbook: false, canEditRules: false };
  }
}

function handleLogin_(emailRaw, pinRaw) {
  const email = String(emailRaw || '').trim().toLowerCase();
  const pin = String(pinRaw || '').trim();
  if (!email || !pin) return { ok: false, error: 'Email dan PIN wajib diisi' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const rEmail = String(rows[i][0] || '').trim().toLowerCase();
    const rNama = String(rows[i][1] || '').trim();
    const rPin = String(rows[i][2] || '').trim();
    const rRole = String(rows[i][3] || 'STAFF').trim().toUpperCase();
    const rStatus = String(rows[i][4] || 'PENDING').trim().toUpperCase();
    const perms = parsePermissions_(rows[i][5]);

    if (rEmail === email) {
      if (rPin !== pin) return { ok: false, error: 'PIN salah' };
      if (rStatus === 'REJECTED') return { ok: false, error: 'Akses akun ditolak/dicabut oleh Admin' };
      return {
        ok: true,
        user: {
          email: rEmail,
          nama: rNama,
          role: rRole,
          status: rStatus,
          permissions: rRole === 'ADMIN'
            ? { canEditLogo: true, canCreateWorkbook: true, canEditRules: true }
            : perms
        }
      };
    }
  }
  return { ok: false, error: 'Email belum terdaftar. Silakan klik Daftar Akses.' };
}

function handleRegister_(body) {
  const nama = String(body.nama || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  const pin = String(body.pin || '').trim();

  if (!nama || !email || pin.length < 4) {
    return { ok: false, error: 'Nama, email, dan PIN minimal 4 digit wajib diisi' };
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toLowerCase() === email) {
      return { ok: false, error: 'Email sudah terdaftar. Silakan langsung Login.' };
    }
  }

  const hasExistingAdmin = rows.slice(1).some(function(r) {
    return String(r[3] || '').trim().toUpperCase() === 'ADMIN' && String(r[4] || '').trim().toUpperCase() === 'APPROVED';
  });
  const isOwner = !hasExistingAdmin;
  const role = isOwner ? 'ADMIN' : 'STAFF';
  const status = isOwner ? 'APPROVED' : 'PENDING';
  const perms = isOwner
    ? { canEditLogo: true, canCreateWorkbook: true, canEditRules: true }
    : { canEditLogo: false, canCreateWorkbook: false, canEditRules: false };
  const nowIso = new Date().toISOString();

  sh.appendRow([email, nama, pin, role, status, JSON.stringify(perms), nowIso, nowIso]);
  return {
    ok: true,
    user: { email: email, nama: nama, role: role, status: status, permissions: perms }
  };
}

function handleApproveUser_(body) {
  const adminEmail = String(body.adminEmail || '').trim().toLowerCase();
  const targetEmail = String(body.targetEmail || '').trim().toLowerCase();
  const status = body.status ? String(body.status).trim().toUpperCase() : null;
  const role = body.role ? String(body.role).trim().toUpperCase() : null;
  const demoteSelf = Boolean(body.demoteSelf);

  if (!isVerifiedAdmin_(adminEmail)) {
    return { ok: false, error: 'Hanya Admin terverifikasi yang dapat mengubah status atau role user' };
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  let updated = false;
  const nowIso = new Date().toISOString();

  for (let i = 1; i < rows.length; i++) {
    const rowEmail = String(rows[i][0] || '').trim().toLowerCase();
    if (rowEmail === targetEmail) {
      const nextRole = role || String(rows[i][3] || 'STAFF').trim().toUpperCase();
      const nextStatus = status || String(rows[i][4] || 'APPROVED').trim().toUpperCase();
      sh.getRange(i + 1, 4).setValue(nextRole);
      sh.getRange(i + 1, 5).setValue(nextStatus);
      if (nextRole === 'ADMIN') {
        sh.getRange(i + 1, 6).setValue(JSON.stringify({
          canEditLogo: true,
          canCreateWorkbook: true,
          canEditRules: true
        }));
      }
      sh.getRange(i + 1, 8).setValue(nowIso);
      updated = true;
    }
  }

  if (!updated) {
    return { ok: false, error: 'Target user tidak ditemukan' };
  }

  if (demoteSelf && adminEmail && adminEmail !== targetEmail) {
    for (let i = 1; i < rows.length; i++) {
      const rowEmail = String(rows[i][0] || '').trim().toLowerCase();
      if (rowEmail === adminEmail) {
        sh.getRange(i + 1, 4).setValue('STAFF');
        sh.getRange(i + 1, 8).setValue(nowIso);
      }
    }
  }

  return { ok: true };
}

function handleUpdatePermissions_(body) {
  const adminEmail = String(body.adminEmail || '').trim().toLowerCase();
  const targetEmail = String(body.targetEmail || '').trim().toLowerCase();
  if (!isVerifiedAdmin_(adminEmail)) {
    return { ok: false, error: 'Akses ditolak: bukan Admin' };
  }

  const perms = parsePermissions_(body.permissions);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toLowerCase() === targetEmail) {
      sh.getRange(i + 1, 6).setValue(JSON.stringify(perms));
      sh.getRange(i + 1, 8).setValue(new Date().toISOString());
      return { ok: true, permissions: perms };
    }
  }
  return { ok: false, error: 'User tidak ditemukan' };
}

function isVerifiedAdmin_(email) {
  if (!email) return false;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (
      String(rows[i][0] || '').trim().toLowerCase() === email &&
      String(rows[i][3] || '').trim().toUpperCase() === 'ADMIN' &&
      String(rows[i][4] || '').trim().toUpperCase() === 'APPROVED'
    ) {
      return true;
    }
  }
  return false;
}

function handleResetPin_(body) {
  const adminEmail = String(body.adminEmail || '').trim().toLowerCase();
  const targetEmail = String(body.targetEmail || '').trim().toLowerCase();
  const newPin = String(body.newPin || '').trim();

  if (!isVerifiedAdmin_(adminEmail)) {
    return { ok: false, error: 'Hanya Admin terverifikasi yang dapat mereset PIN' };
  }
  if (!targetEmail || newPin.length < 4) {
    return { ok: false, error: 'Email target dan PIN baru (minimal 4 digit) wajib diisi' };
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  const nowIso = new Date().toISOString();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toLowerCase() === targetEmail) {
      sh.getRange(i + 1, 3).setValue(newPin);
      sh.getRange(i + 1, 8).setValue(nowIso);
      return { ok: true, targetEmail: targetEmail, updated_at: nowIso };
    }
  }
  return { ok: false, error: 'User target tidak ditemukan di WEB_USERS' };
}

function resetUserPinFromSheet(emailInput, newPinInput) {
  ensureCoreSheets_();
  const email = String(emailInput || '').trim().toLowerCase();
  const newPin = String(newPinInput || '').trim();
  if (!email || newPin.length < 4) {
    throw new Error('Format reset: email wajib diisi dan PIN minimal 4 digit.');
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toLowerCase() === email) {
      sh.getRange(i + 1, 3).setValue(newPin);
      sh.getRange(i + 1, 8).setValue(new Date().toISOString());
      return true;
    }
  }
  throw new Error('Email tidak ditemukan pada sheet WEB_USERS: ' + email);
}

function promptResetUserPin() {
  const ui = SpreadsheetApp.getUi();
  const rEmail = ui.prompt('Reset PIN Operator / Admin', 'Masukkan email user yang PIN-nya akan direset:', ui.ButtonSet.OK_CANCEL);
  if (rEmail.getSelectedButton() !== ui.Button.OK) return;
  const email = String(rEmail.getResponseText() || '').trim().toLowerCase();

  const rPin = ui.prompt('PIN Baru', 'Masukkan PIN baru (minimal 4 digit) untuk ' + email + ':', ui.ButtonSet.OK_CANCEL);
  if (rPin.getSelectedButton() !== ui.Button.OK) return;
  const newPin = String(rPin.getResponseText() || '').trim();

  try {
    resetUserPinFromSheet(email, newPin);
    ui.alert('Berhasil', 'PIN untuk ' + email + ' berhasil diperbarui.', ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('Gagal Reset PIN', String(err && err.message ? err.message : err), ui.ButtonSet.OK);
  }
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('WABA COEX Admin')
    .addItem('Reset PIN Operator / Admin', 'promptResetUserPin')
    .addToUi();
}

function handleAddCustomers_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEETS.ORDERS_RAW);
  const custSheet = ss.getSheetByName(SHEETS.CUSTOMER_DB);
  const lookupSheet = ss.getSheetByName(SHEETS.MASTER_LOOKUP);

  const incoming = Array.isArray(body.customers) ? body.customers : [];
  if (!incoming.length) return { ok: true, processed: 0 };

  const nowIso = new Date().toISOString();
  const rawRowsToAppend = [];

  incoming.forEach(function (item) {
    const wa = normalizePhone_(item.whatsapp);
    if (!wa) return;
    const orderDate = String(item.order_date || nowIso.slice(0, 10)).trim();
    const orderYear = String(item.latest_order_year || item.db_year || orderDate.slice(0, 4) || '2026').trim();

    rawRowsToAppend.push([
      orderDate,
      String(item.name || 'Pelanggan').trim(),
      wa,
      String(item.address || '').trim(),
      String(item.district || '').trim(),
      String(item.city || '').trim(),
      String(item.post_code || '').trim(),
      String(item.notes || '').trim(),
      String(item.product || '').trim(),
      String(item.variable_1 || '').trim(),
      String(item.variable_2 || '').trim(),
      String(item.variable_3 || '').trim(),
      Number(item.piece) || 1,
      Number(item.price) || 0,
      Number(item.amount) || 0,
      Number(item.shipping_cost) || 0,
      Number(item.paid_transfer) || 0,
      Number(item.cost_offer) || 0,
      Number(item.cogs) || 0,
      Number(item.gross_profit) || 0,
      orderYear,
      nowIso
    ]);
  });

  if (rawRowsToAppend.length) {
    rawSheet.getRange(rawSheet.getLastRow() + 1, 1, rawRowsToAppend.length, rawRowsToAppend[0].length).setValues(rawRowsToAppend);
  }

  const allRaw = rawSheet.getDataRange().getValues();
  const byWa = {};

  for (let i = 1; i < allRaw.length; i++) {
    const r = allRaw[i];
    const wa = normalizePhone_(r[2]);
    if (!wa) continue;
    const oDate = String(r[0] || '').trim();
    const oYear = String(r[20] || oDate.slice(0, 4) || '2026').trim();
    const addr = String(r[3] || '').trim();
    const city = String(r[5] || '').trim();
    const pc = Number(r[12]) || 1;
    const amt = Number(r[14]) || 0;

    if (!byWa[wa]) {
      byWa[wa] = {
        whatsapp: wa,
        name: String(r[1] || 'Pelanggan').trim(),
        latest_order_date: oDate,
        latest_order_year: oYear,
        first_order_year: oYear,
        order_count: 1,
        total_pc: pc,
        total_amount: amt,
        city: city,
        address: addr,
        address_changed: false
      };
    } else {
      const cur = byWa[wa];
      cur.order_count += 1;
      cur.total_pc += pc;
      cur.total_amount += amt;
      if (oYear && (!cur.first_order_year || oYear < cur.first_order_year)) {
        cur.first_order_year = oYear;
      }
      if (oDate >= cur.latest_order_date) {
        if (addr && cur.address && addr.toLowerCase() !== cur.address.toLowerCase()) {
          cur.address_changed = true;
        }
        cur.latest_order_date = oDate;
        cur.latest_order_year = oYear;
        if (r[1]) cur.name = String(r[1]).trim();
        if (city) cur.city = city;
        if (addr) cur.address = addr;
      }
    }
  }

  const dedupList = Object.keys(byWa).map(function (k) { return byWa[k]; });
  if (custSheet.getLastRow() > 1) {
    custSheet.getRange(2, 1, custSheet.getLastRow() - 1, 13).clearContent();
  }
  if (lookupSheet.getLastRow() > 1) {
    lookupSheet.getRange(2, 1, lookupSheet.getLastRow() - 1, 6).clearContent();
  }

  if (dedupList.length) {
    const custRows = dedupList.map(function (c) {
      return [
        c.whatsapp, c.name, c.latest_order_date, c.latest_order_year, c.first_order_year,
        c.order_count, c.total_pc, c.total_amount, c.city, c.address,
        c.address_changed ? 'YES' : 'NO', 'TRUE', nowIso
      ];
    });
    const lookupRows = dedupList.map(function (c) {
      return [c.whatsapp, c.latest_order_year, c.latest_order_date, c.order_count, c.total_amount, c.city];
    });
    custSheet.getRange(2, 1, custRows.length, 13).setValues(custRows);
    lookupSheet.getRange(2, 1, lookupRows.length, 6).setValues(lookupRows);
  }

  return { ok: true, processed: rawRowsToAppend.length, uniqueCustomers: dedupList.length };
}

function handleSync_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userRows = ss.getSheetByName(SHEETS.USERS).getDataRange().getValues();
  const users = [];
  for (let i = 1; i < userRows.length; i++) {
    if (!userRows[i][0]) continue;
    const role = String(userRows[i][3] || 'STAFF').toUpperCase();
    users.push({
      email: String(userRows[i][0]).trim().toLowerCase(),
      nama: String(userRows[i][1] || '').trim(),
      role: role,
      status: String(userRows[i][4] || 'PENDING').toUpperCase(),
      permissions: role === 'ADMIN'
        ? { canEditLogo: true, canCreateWorkbook: true, canEditRules: true }
        : parsePermissions_(userRows[i][5]),
      created_at: String(userRows[i][6] || '')
    });
  }

  const custRows = ss.getSheetByName(SHEETS.CUSTOMER_DB).getDataRange().getValues();
  const customers = [];
  for (let i = 1; i < custRows.length; i++) {
    if (!custRows[i][0]) continue;
    customers.push({
      whatsapp: String(custRows[i][0]).trim(),
      name: String(custRows[i][1] || 'Pelanggan').trim(),
      latest_order_date: String(custRows[i][2] || '').trim(),
      db_year: String(custRows[i][3] || '2026').trim(),
      latest_order_year: String(custRows[i][3] || '2026').trim(),
      first_order_year: String(custRows[i][4] || '').trim(),
      order_count: Number(custRows[i][5]) || 1,
      total_pc: Number(custRows[i][6]) || 1,
      total_amount: Number(custRows[i][7]) || 0,
      city: String(custRows[i][8] || '').trim(),
      address: String(custRows[i][9] || '').trim(),
      address_changed: String(custRows[i][10] || '').toUpperCase() === 'YES',
      active: String(custRows[i][11] || 'TRUE').toUpperCase() !== 'FALSE'
    });
  }

  return {
    ok: true,
    syncedAt: new Date().toISOString(),
    users: users,
    customers: customers
  };
}
