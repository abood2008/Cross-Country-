/**
 * Shared Offline-First Sync Backend (Google Apps Script) — Safe v164 + Monthly Summary Tabs
 * Paste into your Google Sheet: Extensions -> Apps Script -> Code.gs
 * Then click Deploy -> Manage deployments -> Edit -> New version -> Deploy:
 *   Execute as: Me
 *   Who has access: Anyone
 * Copy the Web App URL and paste it in the app under Data -> Cloud Sync.
 */
const SHEET_NAME = 'SyncData';
// Set this to match your app PIN in Data -> Cloud Sync (leave '' for none).
const SECRET_PIN = '';
const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MAX_JSON_LEN = 48000;

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['ID', 'Date', 'Vehicle', 'VIN', 'Stock#', 'Price', 'Cost', 'Sell', 'Profit', 'UpdatedAt', 'DeletedAt', 'JSON']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function isValidIncomingRecord_(v) {
  if (!v || !v.id) return false;
  const id = String(v.id || '').trim();
  if (!id) return false;
  if (v._meta === 'user' || id.indexOf('__USER__') === 0) return !!String(v.name || '').trim();
  if (v._meta === 'activity' || id === '__ACTIVITY__') return true;
  // Never allow empty {} or blank vehicle records to overwrite SyncData
  return Boolean(String(v.vehicle || '').trim() || String(v.vin || '').trim());
}

function safeJsonForSheet_(v) {
  let obj = v || {};
  let json = '';
  try {
    json = JSON.stringify(obj);
  } catch (e) {
    return '';
  }
  if (json.length > MAX_JSON_LEN) {
    const slim = Object.assign({}, obj);
    slim.photoDataUrl = '';
    if (typeof slim.photo === 'string' && slim.photo.indexOf('data:') === 0) slim.photo = '';
    try { json = JSON.stringify(slim); } catch (e) { json = ''; }
  }
  return json.length <= MAX_JSON_LEN ? json : '';
}

function readAll_(sh) {
  const values = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const id = String(row[0] || '').trim();
    if (!id) continue;
    let obj = null;
    try { obj = row[11] ? JSON.parse(String(row[11])) : null; } catch (e) {}
    const updatedAt = String(row[9] || '');
    const deletedAt = String(row[10] || '');
    // Ignore corrupt empty {} rows with no vehicle/meta data and no deletion timestamp
    if (!deletedAt && (!obj || !isValidIncomingRecord_(obj))) continue;
    map[id] = { id, updatedAt, deletedAt, vehicle: obj };
  }
  return map;
}

function writeAll_(sh, map) {
  const rows = [['ID', 'Date', 'Vehicle', 'VIN', 'Stock#', 'Price', 'Cost', 'Sell', 'Profit', 'UpdatedAt', 'DeletedAt', 'JSON']];
  const ids = Object.keys(map);
  for (let i = 0; i < ids.length; i++) {
    const rec = map[ids[i]];
    const v = rec.vehicle || {};
    const vin = String(v.vin || '');
    const stock = vin.length >= 8 ? vin.slice(-8).toUpperCase() : vin.toUpperCase();
    const price = Number(v.price || 0);
    const cost = Number(v.cost || 0);
    const sell = Number(v.sell || 0);
    const profit = sell - price - cost;
    const isDeleted = Boolean(rec.deletedAt && (!rec.updatedAt || rec.deletedAt >= rec.updatedAt));
    rows.push([
      rec.id,
      isDeleted ? '' : (v.date || ''),
      isDeleted ? '' : (v.vehicle || ''),
      isDeleted ? '' : vin,
      isDeleted ? '' : stock,
      isDeleted ? 0 : price,
      isDeleted ? 0 : cost,
      isDeleted ? 0 : sell,
      isDeleted ? 0 : profit,
      rec.updatedAt || '',
      rec.deletedAt || '',
      isDeleted ? '' : safeJsonForSheet_(v)
    ]);
  }
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

function monthTabName_(dateStr) {
  if (!dateStr) {
    const now = new Date();
    return MONTH_NAMES[now.getMonth()] + ' ' + now.getFullYear();
  }
  const s = String(dateStr).trim();
  const iso = s.match(/^(\d{4})-(\d{1,2})/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]) - 1;
    if (m >= 0 && m <= 11) return MONTH_NAMES[m] + ' ' + y;
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return MONTH_NAMES[d.getMonth()] + ' ' + d.getFullYear();
  }
  const now = new Date();
  return MONTH_NAMES[now.getMonth()] + ' ' + now.getFullYear();
}

function updateMonthlyTabs_(map) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const groups = {};
    const ids = Object.keys(map);
    for (let i = 0; i < ids.length; i++) {
      const rec = map[ids[i]];
      if (!rec || rec.deletedAt || !rec.vehicle) continue;
      const v = rec.vehicle;
      const id = String(v.id || rec.id || '');
      if (v._meta || id.indexOf('__') === 0) continue;
      if (!isValidIncomingRecord_(v)) continue;
      const tab = monthTabName_(v.date || v.soldDate || rec.updatedAt);
      if (!groups[tab]) groups[tab] = [];
      groups[tab].push(v);
    }
    const tabNames = Object.keys(groups);
    for (let t = 0; t < tabNames.length; t++) {
      const name = tabNames[t];
      const list = groups[name];
      let sh = ss.getSheetByName(name);
      if (!sh) sh = ss.insertSheet(name);
      const rows = [['Date', 'Vehicle', 'Vin (Last 8)', 'Price', 'Cost', 'Sell', 'Profit']];
      for (let j = 0; j < list.length; j++) {
        const v = list[j];
        const vin = String(v.vin || '').toUpperCase();
        const last8 = vin.length >= 8 ? vin.slice(-8) : vin;
        const price = Number(v.price || 0);
        const cost = Number(v.cost || 0);
        const sell = Number(v.sell || 0);
        const rIdx = j + 2;
        rows.push([v.date || '', v.vehicle || '', last8, price, cost, sell, '=F' + rIdx + '-D' + rIdx + '-E' + rIdx]);
      }
      const lastDataRow = rows.length;
      rows.push(['', '', 'Total', '=SUM(D2:D' + lastDataRow + ')', '=SUM(E2:E' + lastDataRow + ')', '=SUM(F2:F' + lastDataRow + ')', '=SUM(G2:G' + lastDataRow + ')']);
      sh.clearContents();
      sh.getRange(1, 1, rows.length, 7).setValues(rows);
      sh.getRange(2, 4, rows.length - 1, 4).setNumberFormat('$#,##0.00');
      sh.setFrozenRows(1);
    }
  } catch (e) {
    // Never let monthly summary tab formatting block SyncData sync
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return jsonOut_({ ok: true, message: 'Vehicle Sync Backend Ready (v164 safe + monthly)' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (SECRET_PIN && String(body.pin || '') !== SECRET_PIN) {
      return jsonOut_({ ok: false, error: 'Wrong PIN' });
    }
    const sh = getOrCreateSheet_();
    const db = readAll_(sh);
    let dirty = false;

    const incomingVehicles = Array.isArray(body.vehicles) ? body.vehicles : [];
    const incomingTombstones = Array.isArray(body.tombstones) ? body.tombstones : [];

    // Merge incoming vehicles (last-write-wins by updatedAt, rejecting empty {} objects)
    for (let i = 0; i < incomingVehicles.length; i++) {
      const v = incomingVehicles[i];
      if (!isValidIncomingRecord_(v)) continue;
      const incUpd = String(v.updatedAt || '');
      const cur = db[v.id];
      const curTs = cur ? (cur.deletedAt > cur.updatedAt ? cur.deletedAt : cur.updatedAt) : '';
      if (!cur || incUpd > curTs) {
        db[v.id] = { id: v.id, updatedAt: incUpd || new Date().toISOString(), deletedAt: '', vehicle: v };
        dirty = true;
      }
    }

    // Merge incoming deletions (tombstones)
    for (let i = 0; i < incomingTombstones.length; i++) {
      const t = incomingTombstones[i];
      if (!t || !t.id || !t.deletedAt) continue;
      const cur = db[t.id];
      const curTs = cur ? (cur.deletedAt > cur.updatedAt ? cur.deletedAt : cur.updatedAt) : '';
      if (!cur || String(t.deletedAt) > curTs) {
        db[t.id] = { id: t.id, updatedAt: '', deletedAt: String(t.deletedAt), vehicle: null };
        dirty = true;
      }
    }

    if (dirty) {
      writeAll_(sh, db);
      updateMonthlyTabs_(db);
    }

    const outVehicles = [];
    const outTombstones = [];
    const ids = Object.keys(db);
    for (let i = 0; i < ids.length; i++) {
      const rec = db[ids[i]];
      if (rec.deletedAt) outTombstones.push({ id: rec.id, deletedAt: rec.deletedAt });
      else if (rec.vehicle && isValidIncomingRecord_(rec.vehicle)) outVehicles.push(rec.vehicle);
    }

    return jsonOut_({
      ok: true,
      vehicles: outVehicles,
      tombstones: outTombstones,
      serverTime: new Date().toISOString()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}
