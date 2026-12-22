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
const STAFF_HEADERS = ['ID', 'Họ và tên', 'Trạng thái'];
const SESSION_TTL_SECONDS = 1800;

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'list';
  if (action === 'health') return jsonOut_({ ok: true, message: 'API ready' });

  const tasks = readTasks_();
  const staff = readStaff_().filter(person => person.active);
  const visibleStaff = staff.length
    ? staff
    : [...new Set(tasks.map(task => task.assignee).filter(Boolean))]
      .map(name => ({ id: name, name: name, active: true }));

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
        return jsonOut_({ ok: true, staff: readStaff_() });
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
  const sheet = getOrCreateSheet_(STAFF_SHEET_NAME, STAFF_HEADERS);
  const existing = readStaff_().some(person => person.name.toLowerCase() === name.toLowerCase());
  if (existing) throw new Error('This staff member already exists');
  sheet.appendRow([Utilities.getUuid(), name, 'active']);
  return jsonOut_({ ok: true });
}

function updateStaff_(staff) {
  const id = String(staff && staff.id || '');
  const name = String(staff && staff.name || '').trim();
  const active = staff && staff.active !== false;
  if (!id || !name) throw new Error('Staff ID and name are required');
  const sheet = getOrCreateSheet_(STAFF_SHEET_NAME, STAFF_HEADERS);
  const values = sheet.getDataRange().getValues();
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[0]) === id);
  if (rowIndex < 1) throw new Error('Staff member not found');
  sheet.getRange(rowIndex + 1, 2, 1, 2).setValues([[name, active ? 'active' : 'inactive']]);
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
  const sheet = getOrCreateSheet_(STAFF_SHEET_NAME, STAFF_HEADERS);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(row => row[0] && row[1]).map(row => ({
    id: String(row[0]),
    name: String(row[1]),
    active: String(row[2]).toLowerCase() !== 'inactive'
  }));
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
