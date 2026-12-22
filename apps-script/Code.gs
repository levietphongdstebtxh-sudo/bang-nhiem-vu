const TASKS_SHEET_NAME = 'NhiemVu';
const STAFF_SHEET_NAME = 'NhanSu';
const ARCHIVE_SHEET_NAME = 'NhiemVu_Archive';
const TASK_HEADERS = [
  'Nhiệm vụ',
  'Người thực hiện',
  'Hạn hoàn thành',
  'Trạng thái',
  'File đính kèm',
  'File người thực hiện'
];
const STAFF_HEADERS = [
  'ID',
  'Họ và tên',
  'Trạng thái',
  'Ngày sinh',
  'Trình độ chuyên môn',
  'Chức vụ',
  'Chuyên môn phụ trách'
];
const SESSION_TTL_SECONDS = 1800;

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'list';
  if (action === 'health') return jsonOut_({ ok: true, message: 'API ready' });

  const tasks = readTasks_();
  const visibleStaff = readAllStaff_().filter(person => person.active).map(person => ({
    id: person.id,
    name: person.name,
    active: person.active,
    education: person.education,
    position: person.position,
    responsibility: person.responsibility
  }));
  return jsonOut_({ ok: true, staff: visibleStaff, data: tasks });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (error) {
    return jsonOut_({ ok: false, error: 'Invalid JSON request' });
  }

  if (body.action === 'login') return login_(body);
  if (!isAdminTokenValid_(body.token)) {
    return jsonOut_({ ok: false, error: 'Unauthorized' });
  }

  try {
    switch (body.action) {
      case 'create':
        return createTask_(body.task);
      case 'update':
        return updateTask_(body.task);
      case 'delete':
        return archiveAndDeleteTask_(body.task);
      case 'staff_create':
        return createStaff_(body.staff);
      case 'staff_list':
        return jsonOut_({ ok: true, staff: readAllStaff_() });
      case 'staff_update':
        return updateStaff_(body.staff);
      default:
        return jsonOut_({ ok: false, error: 'Unsupported action' });
    }
  } catch (error) {
    return jsonOut_({ ok: false, error: error.message || 'Request failed' });
  }
}

function login_(body) {
  const properties = PropertiesService.getScriptProperties();
  const adminEmail = properties.getProperty('ADMIN_EMAIL');
  const adminPassword = properties.getProperty('ADMIN_PASSWORD');
  if (!adminEmail || !adminPassword) {
    return jsonOut_({ ok: false, error: 'Admin credentials are not configured' });
  }

  const emailMatches = String(body.email || '').trim().toLowerCase() === adminEmail.trim().toLowerCase();
  const passwordMatches = String(body.password || '') === adminPassword;
  if (!emailMatches || !passwordMatches) {
    return jsonOut_({ ok: false, error: 'Invalid email or password' });
  }

  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('admin-session:' + token, adminEmail, SESSION_TTL_SECONDS);
  return jsonOut_({ ok: true, token: token });
}

function isAdminTokenValid_(token) {
  if (!token || typeof token !== 'string') return false;
  return Boolean(CacheService.getScriptCache().get('admin-session:' + token));
}

function createTask_(task) {
  validateTask_(task);
  const sheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  sheet.appendRow(taskToRow_(task));
  return jsonOut_({ ok: true });
}

function updateTask_(task) {
  validateTask_(task);
  const row = Number(task.id);
  const sheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  assertExistingRow_(sheet, row);
  sheet.getRange(row, 1, 1, TASK_HEADERS.length).setValues([taskToRow_(task)]);
  return jsonOut_({ ok: true });
}

function archiveAndDeleteTask_(task) {
  const row = Number(task && task.id);
  const sheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  assertExistingRow_(sheet, row);
  const archive = getOrCreateSheet_(ARCHIVE_SHEET_NAME, ['Archived at'].concat(TASK_HEADERS));
  archive.appendRow([new Date()].concat(sheet.getRange(row, 1, 1, TASK_HEADERS.length).getValues()[0]));
  sheet.deleteRow(row);
  return jsonOut_({ ok: true });
}

function createStaff_(staff) {
  const name = String(staff && staff.name || '').trim();
  if (!name) throw new Error('Staff name is required');
  const sheet = getOrCreateStaffSheet_();
  const existing = readAllStaff_().some(person => person.name.toLowerCase() === name.toLowerCase());
  if (existing) throw new Error('This staff member already exists');
  sheet.appendRow([
    Utilities.getUuid(),
    name,
    'active',
    normalizeDate_(staff.dob),
    String(staff.education || '').trim(),
    String(staff.position || '').trim(),
    String(staff.responsibility || '').trim()
  ]);
  return jsonOut_({ ok: true });
}

function updateStaff_(staff) {
  const id = String(staff && staff.id || '');
  const name = String(staff && staff.name || '').trim();
  const active = staff && staff.active !== false;
  if (!id || !name) throw new Error('Staff ID and name are required');
  const sheet = getOrCreateStaffSheet_();
  const values = sheet.getDataRange().getValues();
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[0]) === id);
  const existing = rowIndex < 1 ? ['', '', '', '', '', '', ''] : values[rowIndex];
  const updated = [
    id,
    name,
    active ? 'active' : 'inactive',
    Object.prototype.hasOwnProperty.call(staff, 'dob') ? normalizeDate_(staff.dob) : existing[3] || '',
    Object.prototype.hasOwnProperty.call(staff, 'education') ? String(staff.education || '').trim() : existing[4] || '',
    Object.prototype.hasOwnProperty.call(staff, 'position') ? String(staff.position || '').trim() : existing[5] || '',
    Object.prototype.hasOwnProperty.call(staff, 'responsibility') ? String(staff.responsibility || '').trim() : existing[6] || ''
  ];
  if (rowIndex < 1) sheet.appendRow(updated);
  else sheet.getRange(rowIndex + 1, 1, 1, STAFF_HEADERS.length).setValues([updated]);
  return jsonOut_({ ok: true });
}

function validateTask_(task) {
  if (!task || !String(task.title || '').trim()) throw new Error('Task title is required');
  if (!String(task.assignee || '').trim()) throw new Error('Assignee is required');
  if (!String(task.dueDate || '').trim()) throw new Error('Due date is required');
  if (!['pending', 'in_progress', 'completed'].includes(task.status)) {
    throw new Error('Invalid task status');
  }
}

function taskToRow_(task) {
  const statusLabels = {
    pending: 'Chưa bắt đầu',
    in_progress: 'Đang thực hiện',
    completed: 'Hoàn thành'
  };
  return [
    String(task.title).trim(),
    String(task.assignee).trim(),
    String(task.dueDate),
    statusLabels[task.status],
    safeUrl_(task.attachmentUrl),
    safeUrl_(task.resultUrl)
  ];
}

function readTasks_() {
  const sheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(String);
  return values.slice(1).map((row, index) => {
    const task = { row: index + 2 };
    headers.forEach((header, column) => {
      task[header] = row[column] instanceof Date
        ? row[column].toISOString()
        : row[column];
    });
    return task;
  }).filter(task => String(task['Nhiệm vụ'] || '').trim());
}

function readStaff_() {
  const sheet = getOrCreateStaffSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(row => row[0] && row[1]).map(row => ({
    id: String(row[0]),
    name: String(row[1]),
    active: String(row[2]).toLowerCase() !== 'inactive',
    dob: dateForInput_(row[3]),
    education: String(row[4] || ''),
    position: String(row[5] || ''),
    responsibility: String(row[6] || '')
  }));
}

function readAllStaff_() {
  const staff = readStaff_();
  const knownNames = new Set(staff.map(person => person.name.toLowerCase()));
  [...new Set(readTasks_().map(task => task.assignee).filter(Boolean))]
    .filter(name => !knownNames.has(name.toLowerCase()))
    .forEach(name => staff.push({
      id: name,
      name: name,
      active: true,
      dob: '',
      education: '',
      position: '',
      responsibility: ''
    }));
  return staff;
}

function getOrCreateStaffSheet_() {
  const sheet = getOrCreateSheet_(STAFF_SHEET_NAME, STAFF_HEADERS);
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(String);
  const legacyHeaders = ['ID', 'Họ và tên', 'Trạng thái'];
  if (headers.slice(0, legacyHeaders.length).join('|') !== legacyHeaders.join('|')) {
    throw new Error('Unexpected NhanSu header row; please preserve its existing data and headers');
  }
  if (headers.length < STAFF_HEADERS.length) {
    sheet.getRange(1, headers.length + 1, 1, STAFF_HEADERS.length - headers.length)
      .setValues([STAFF_HEADERS.slice(headers.length)]);
  }
  return sheet;
}

function normalizeDate_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) throw new Error('Birth date must use YYYY-MM-DD');
  return text;
}

function dateForInput_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(value || '').slice(0, 10);
}

function getOrCreateSheet_(name, headers) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('This Apps Script must be bound to the task spreadsheet');
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function assertExistingRow_(sheet, row) {
  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    throw new Error('Task row not found');
  }
}

function safeUrl_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  if (!/^https?:\/\/\S+$/i.test(text)) throw new Error('File links must use http or https');
  return text;
}

function jsonOut_(object) {
  return ContentService
    .createTextOutput(JSON.stringify(object))
    .setMimeType(ContentService.MimeType.JSON);
}
