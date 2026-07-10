const SCHEMA = {
  users:        ['id', 'username', 'password', 'role', 'created_at'],
  patients:     ['id', 'name', 'phone', 'email', 'gender', 'age', 'address', 'blood_group', 'status', 'created_at'],
  doctors:      ['id', 'name', 'specialization', 'phone', 'email', 'status', 'created_at'],
  staff:        ['id', 'name', 'role', 'department', 'phone', 'status', 'created_at'],
  appointments: ['id', 'patient_id', 'doctor_id', 'appointment_date', 'time_slot', 'reason', 'status', 'created_at'],
  attendance:   ['id', 'staff_id', 'date', 'status', 'notes', 'created_at'],
  laboratory:   ['id', 'patient_id', 'test_name', 'result', 'status', 'created_at'],
  medicines:    ['id', 'name', 'category', 'stock', 'price', 'status', 'created_at'],
  beds:         ['id', 'ward', 'bed_number', 'patient_id', 'status', 'created_at'],
  billing:      ['id', 'patient_id', 'amount', 'date', 'description', 'status', 'created_at'],
  salary:       ['id', 'staff_id', 'amount', 'month', 'status', 'created_at'],
  diagnoses:    ['id', 'patient_id', 'body_part', 'diagnosis', 'notes', 'diagnosed_date']
};

const NUMERIC_COLS = {
  patients:     ['id', 'age'], doctors: ['id'], staff: ['id'],
  appointments: ['id', 'patient_id', 'doctor_id'], attendance: ['id', 'staff_id'],
  laboratory:   ['id', 'patient_id'], medicines: ['id', 'stock', 'price'],
  beds:         ['id', 'patient_id'], billing: ['id', 'patient_id', 'amount'],
  salary:       ['id', 'staff_id', 'amount'], diagnoses: ['id', 'patient_id']
};

const SPREADSHEET_ID = '1kemWcgIl7QbNp_Rv0RHHn-6YHQPCIjQKvZ2JX2_0en4';

// ============================================================
// SERVE HTML OR API
// ============================================================
function doGet(e) {
  if (!e.parameter.action) {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('MediCare General Hospital')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return handle_(e);
}

function doPost(e) {
  // Process only Hospital API requests (Telegram webhook removed)
  return handle_(e);
}

function processApiRequest(action, params) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return JSON.stringify(routeAction_(action, params || {})); }
  catch (err) { return JSON.stringify({ status: 'error', message: err.toString() }); }
  finally { lock.releaseLock(); }
}

function handle_(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = (e && e.parameter) || {};
    return ContentService.createTextOutput(JSON.stringify(routeAction_(p.action || '', p)))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}

function routeAction_(action, p) {
  switch (action) {
    case 'login': return login_(p);
    case 'bootstrap': return bootstrap_();
    case 'add_patient': return addPatient_(p);
    case 'add_doctor': return addDoctor_(p);
    case 'add_staff': return addStaff_(p);
    case 'add_appointment': return addAppointment_(p);
    case 'add_attendance': return addAttendance_(p);
    case 'add_laboratory': return addLaboratory_(p);
    case 'add_medicine': return addMedicine_(p);
    case 'add_bed': return addBed_(p);
    case 'add_invoice': return addInvoice_(p);
    case 'add_salary': return addSalary_(p);
    case 'add_diagnosis': return addDiagnosis_(p);
    case 'toggle_status': return toggleStatus_(p);
    default: return { status: 'error', message: 'Unknown action: ' + action };
  }
}

// ============================================================
// LOW-LEVEL HELPERS
// ============================================================
function getSheet_(name) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss && SPREADSHEET_ID) ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!ss) throw new Error("Spreadsheet not linked. Bind the script to a sheet or set SPREADSHEET_ID.");
  let sh = ss.getSheetByName(name);
  if (!sh) { initialize(); sh = ss.getSheetByName(name); }
  return sh;
}

function initialize() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss && SPREADSHEET_ID) ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  Object.entries(SCHEMA).forEach(([name, cols]) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, cols.length)
      .setValues([cols])
      .setFontWeight('bold')
      .setBackground('#1e293b')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  });

  const usersSheet = ss.getSheetByName('users');
  const lastRow = usersSheet.getLastRow();
  if (lastRow <= 1) {
    // No data row – add the new secure admin user
    usersSheet.appendRow([1, 'admin@gmail.com', 'admin123', 'System Administrator', new Date().toISOString()]);
  } else {
    // Check if the first user is the old default "admin / admin123" and replace it
    const firstUserRow = usersSheet.getRange(2, 1, 1, usersSheet.getLastColumn()).getValues()[0];
    const oldUsername = String(firstUserRow[1] || '').toLowerCase();
    const oldPassword = String(firstUserRow[2] || '');
    if (oldUsername === 'admin' && oldPassword === 'admin123') {
      // Overwrite with new credentials
      usersSheet.getRange(2, 2).setValue('admin@gmail.com');
      usersSheet.getRange(2, 3).setValue('admin123');
      // Keep the same ID and role
    }
    // Otherwise leave existing users untouched
  }
}

function readSheet_(name) {
  const sh = getSheet_(name);
  const values = sh.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0].map(h => String(h));
  const rows = values.slice(1);
  const numCols = NUMERIC_COLS[name] || ['id'];

  return rows.map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      let v = row[i];
      if (numCols.includes(h)) v = (v === '' || v == null) ? null : Number(v);
      obj[h] = v;
    });
    return obj;
  });
}

function appendRow_(name, obj) {
  const sh = getSheet_(name);
  const headers = SCHEMA[name];
  const values = headers.map(h => obj[h] !== undefined ? obj[h] : '');
  const rows = readSheet_(name);
  const newId = rows.length ? Math.max(...rows.map(r => Number(r.id) || 0)) + 1 : 1;
  const idIdx = headers.indexOf('id');
  if (!values[idIdx]) values[idIdx] = newId;
  const timeIdx = headers.indexOf('created_at');
  if (timeIdx >= 0 && !values[timeIdx]) values[timeIdx] = new Date().toISOString();
  // For diagnoses, auto‑set diagnosed_date if not provided
  if (name === 'diagnoses') {
    const diagDateIdx = headers.indexOf('diagnosed_date');
    if (diagDateIdx >= 0 && !values[diagDateIdx]) {
      values[diagDateIdx] = new Date().toISOString().slice(0, 10);
    }
  }
  sh.appendRow(values);
  return { id: values[idIdx], ...obj };
}

function updateRow_(name, id, updates) {
  const sh = getSheet_(name);
  const headers = SCHEMA[name];
  const data = sh.getDataRange().getValues();
  const idCol = headers.indexOf('id');
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][idCol]) === Number(id)) {
      const row = data[i].slice();
      Object.entries(updates).forEach(([k, v]) => {
        const col = headers.indexOf(k);
        if (col >= 0) row[col] = v;
      });
      sh.getRange(i + 1, 1, 1, headers.length).setValues([row]);
      return true;
    }
  }
  return false;
}

function requireFK_(table, id) {
  if (!readSheet_(table).some(r => Number(r.id) === Number(id)))
    throw new Error(`Foreign key violation: ${table}.id=${id} not found.`);
}

function computeStats_() {
  const appts = readSheet_('appointments');
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const apptCounts = appts.reduce((acc, a) => { acc[a.status] = (acc[a.status] || 0) + 1; return acc; }, {});

  return {
    patients: readSheet_('patients').length,
    doctors: readSheet_('doctors').length,
    staff: readSheet_('staff').length,
    appointments_today: appts.filter(a => {
      try {
        return Utilities.formatDate(new Date(a.appointment_date), Session.getScriptTimeZone(), 'yyyy-MM-dd') === todayStr;
      } catch (e) { return false; }
    }).length,
    pending_appointments: apptCounts['Pending'] || 0,
    low_stock: readSheet_('medicines').filter(m => Number(m.stock) < 10).length,
    beds_available: readSheet_('beds').filter(b => b.status === 'Available').length,
    revenue: readSheet_('billing').filter(b => b.status === 'Paid').reduce((s, b) => s + (Number(b.amount) || 0), 0),
    apt_stats: { Completed: apptCounts['Completed']||0, Pending: apptCounts['Pending']||0, Cancelled: apptCounts['Cancelled']||0 }
  };
}

// ============================================================
// HANDLERS
// ============================================================
function login_(p) {
  const u = readSheet_('users').find(x =>
    String(x.username).toLowerCase() === String(p.username || '').toLowerCase() &&
    String(x.password) === String(p.password || '')
  );
  if (!u) return { status: 'error', message: 'Invalid credentials.' };
  return { status: 'ok', user: { id: u.id, username: u.username, role: u.role } };
}

function bootstrap_() {
  const pMap = Object.fromEntries(readSheet_('patients').map(p => [p.id, p.name]));
  const dMap = Object.fromEntries(readSheet_('doctors').map(d => [d.id, d.name]));
  const sMap = Object.fromEntries(readSheet_('staff').map(s => [s.id, s.name]));

  const diagnoses = readSheet_('diagnoses').map(diag => ({
    ...diag,
    patient_name: pMap[diag.patient_id] || `#${diag.patient_id}`
  }));

  return {
    status: 'ok',
    data: {
      patients: readSheet_('patients'),
      doctors: readSheet_('doctors'),
      staff: readSheet_('staff'),
      appointments: readSheet_('appointments').map(a => ({
        ...a,
        patient_name: pMap[a.patient_id] || `#${a.patient_id}`,
        doctor_name: dMap[a.doctor_id] || `#${a.doctor_id}`
      })),
      attendance: readSheet_('attendance').map(a => ({
        ...a,
        staff_name: sMap[a.staff_id] || `#${a.staff_id}`
      })),
      laboratory: readSheet_('laboratory').map(l => ({
        ...l,
        patient_name: pMap[l.patient_id] || `#${l.patient_id}`
      })),
      medicines: readSheet_('medicines'),
      beds: readSheet_('beds').map(b => ({
        ...b,
        patient_name: b.patient_id ? (pMap[b.patient_id] || `#${b.patient_id}`) : null
      })),
      billing: readSheet_('billing').map(b => ({
        ...b,
        patient_name: pMap[b.patient_id] || `#${b.patient_id}`
      })),
      salary: readSheet_('salary').map(s => ({
        ...s,
        staff_name: sMap[s.staff_id] || `#${s.staff_id}`
      })),
      diagnoses: diagnoses,
      stats: computeStats_()
    }
  };
}

function addPatient_(p) { return { status: 'ok', record: appendRow_('patients', { name: p.name, phone: p.phone, email: p.email, gender: p.gender, age: p.age?Number(p.age):null, address: p.address, blood_group: p.blood_group, status: 'Registered' }) }; }
function addDoctor_(p) { return { status: 'ok', record: appendRow_('doctors', { name: p.name, specialization: p.specialization, phone: p.phone, email: p.email, status: 'Active' }) }; }
function addStaff_(p) { return { status: 'ok', record: appendRow_('staff', { name: p.name, role: p.role, department: p.department, phone: p.phone, status: 'Active' }) }; }
function addAppointment_(p) { requireFK_('patients', p.patient_id); requireFK_('doctors', p.doctor_id); return { status: 'ok', record: appendRow_('appointments', { patient_id: Number(p.patient_id), doctor_id: Number(p.doctor_id), appointment_date: p.appointment_date, time_slot: p.time_slot, reason: p.reason, status: 'Pending' }) }; }
function addAttendance_(p) { requireFK_('staff', p.staff_id); return { status: 'ok', record: appendRow_('attendance', { staff_id: Number(p.staff_id), date: p.date, status: p.status||'Present', notes: p.notes }) }; }
function addLaboratory_(p) { requireFK_('patients', p.patient_id); return { status: 'ok', record: appendRow_('laboratory', { patient_id: Number(p.patient_id), test_name: p.test_name, result: '', status: 'Pending' }) }; }
function addMedicine_(p) { const stock = Number(p.stock)||0; return { status: 'ok', record: appendRow_('medicines', { name: p.name, category: p.category, stock: stock, price: Number(p.price)||0, status: stock < 10 ? 'Low Stock' : 'In Stock' }) }; }
function addBed_(p) { return { status: 'ok', record: appendRow_('beds', { ward: p.ward, bed_number: p.bed_number, patient_id: null, status: 'Available' }) }; }
function addInvoice_(p) { requireFK_('patients', p.patient_id); return { status: 'ok', record: appendRow_('billing', { patient_id: Number(p.patient_id), amount: Number(p.amount)||0, date: new Date().toISOString().slice(0, 10), description: p.description, status: 'Unpaid' }) }; }
function addSalary_(p) { requireFK_('staff', p.staff_id); return { status: 'ok', record: appendRow_('salary', { staff_id: Number(p.staff_id), amount: Number(p.amount)||0, month: p.month, status: 'Paid' }) }; }

function addDiagnosis_(p) {
  requireFK_('patients', p.patient_id);
  return {
    status: 'ok',
    record: appendRow_('diagnoses', {
      patient_id: Number(p.patient_id),
      body_part: p.body_part,
      diagnosis: p.diagnosis,
      notes: p.notes || ''
    })
  };
}

function toggleStatus_(p) {
  let next = null;
  const id = Number(p.id);
  if (p.table === 'appointments' || p.table === 'laboratory') next = 'Completed';
  else if (p.table === 'billing') next = 'Paid';
  else if (p.table === 'beds') next = readSheet_('beds').find(r=>r.id===id)?.status === 'Available' ? 'Occupied' : 'Available';
  else if (p.table === 'attendance') next = {'Present':'Absent', 'Absent':'On Leave', 'On Leave':'Present'}[readSheet_('attendance').find(r=>r.id===id)?.status||'Present'];
  else return { status: 'error', message: 'Not supported' };

  if (updateRow_(p.table, id, { status: next })) return { status: 'ok', id: id, new_status: next };
  return { status: 'error', message: 'Record not found.' };
}
