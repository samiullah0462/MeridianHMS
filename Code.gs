/**
 * MeridianHMS — Google Apps Script Web App Backend
 * Deploy as Web App: Execute as "Me", Who has access "Anyone"
 * Optional: Set Script Property API_TOKEN to protect endpoints.
 */
const SCHEMAS = {
  Patients: ['id','full_name','gender','dob','blood_group','phone','email','address','emergency_contact','allergies','status','registered_at','notes'],
  Doctors: ['id','full_name','specialty','department','phone','email','schedule','consultation_fee','status','room_no'],
  Appointments: ['id','patient_id','patient_name','doctor_id','doctor_name','department','date','time','type','reason','status','notes'],
  Beds: ['id','ward','bed_no','type','daily_rate','status','current_patient_id','current_patient_name'],
  Admissions: ['id','patient_id','patient_name','doctor_id','doctor_name','ward','bed_no','admit_date','discharge_date','diagnosis','status','daily_rate'],
  Prescriptions: ['id','patient_id','patient_name','doctor_id','doctor_name','date','diagnosis','vitals','medications','instructions','follow_up_date'],
  Pharmacy: ['id','name','category','batch_no','supplier','quantity','reorder_level','unit_price','expiry_date','status'],
  LabOrders: ['id','patient_id','patient_name','doctor_id','doctor_name','test_name','category','order_date','result','cost','status'],
  Billing: ['id','patient_id','patient_name','date','due_date','items','subtotal','tax','discount','total','paid_amount','payment_method','status','notes'],
  Staff: ['id','full_name','role','department','shift','phone','email','salary','status'],
  Settings: ['key','value','description'],
  AuditLog: ['id','timestamp','action','module','record_id','details','user']
};

function checkToken(token) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!expected) return true;
  return token === expected;
}

function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (SCHEMAS[name]) sh.appendRow(SCHEMAS[name]);
  }
  return sh;
}

function readSheet(name) {
  const sh = getOrCreateSheet(name);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(r => r.some(c => c !== '')).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function doGet(e) {
  const p = e.parameter || {};
  if (!checkToken(p.token || '')) return jsonOut({ ok: false, error: 'Unauthorized' });
  if (p.action === 'ping') return jsonOut({ ok: true, message: 'MeridianHMS connected' });
  if (p.action === 'getAll') {
    const data = {};
    Object.keys(SCHEMAS).forEach(k => data[k] = readSheet(k));
    return jsonOut({ ok: true, data });
  }
  return jsonOut({ ok: true, status: 'alive' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (!checkToken(body.token || '')) return jsonOut({ ok: false, error: 'Unauthorized' });
    const action = body.action;
    if (action === 'getAll') {
      const data = {};
      Object.keys(SCHEMAS).forEach(k => data[k] = readSheet(k));
      return jsonOut({ ok: true, data });
    }
    if (action === 'bulkSync' && body.data) {
      Object.keys(SCHEMAS).forEach(name => {
        const sh = getOrCreateSheet(name);
        const cols = SCHEMAS[name];
        const rows = body.data[name] || [];
        sh.clearContents();
        sh.appendRow(cols);
        if (rows.length) {
          const matrix = rows.map(r => cols.map(c => r[c] !== undefined ? r[c] : ''));
          sh.getRange(2, 1, matrix.length, cols.length).setValues(matrix);
        }
      });
      return jsonOut({ ok: true });
    }
    const sh = getOrCreateSheet(body.sheet);
    const cols = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const idKey = body.sheet === 'Settings' ? 'key' : 'id';
    if (action === 'create') {
      sh.appendRow(cols.map(c => body.record[c] !== undefined ? body.record[c] : ''));
      return jsonOut({ ok: true });
    }
    if (action === 'update' || action === 'delete') {
      const vals = sh.getDataRange().getValues();
      const idx = cols.indexOf(idKey);
      const target = String(body.id || (body.record && body.record[idKey]));
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][idx]) === target) {
          if (action === 'delete') sh.deleteRow(i + 1);
          else sh.getRange(i + 1, 1, 1, cols.length).setValues([cols.map(c => body.record[c] !== undefined ? body.record[c] : '')]);
          return jsonOut({ ok: true });
        }
      }
      if (action === 'update') {
        sh.appendRow(cols.map(c => body.record[c] !== undefined ? body.record[c] : ''));
      }
      return jsonOut({ ok: true });
    }
    return jsonOut({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}