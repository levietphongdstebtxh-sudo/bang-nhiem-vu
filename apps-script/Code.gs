const TASKS_SHEET_NAME = 'NhiemVu';
const STAFF_SHEET_NAME = 'NhanSu';
const ARCHIVE_SHEET_NAME = 'NhiemVu_Archive';
const SUBMISSIONS_SHEET_NAME = 'BaoCao';
const CALENDAR_SHEET_NAME = 'LichTuan';
const CALENDAR_HEADERS = [
  'ID',
  'Ngày',
  'Giờ bắt đầu',
  'Giờ kết thúc',
  'Nội dung',
  'Người tham gia',
  'Địa điểm',
  'Ghi chú'
];
const FORM_RESPONSE_HEADERS = {
  staffName: 'Họ Tên',
  taskTitle: 'Nhiệm vụ',
  submissionType: 'Loại nộp',
  content: 'Nội dung công việc',
  fileUrl: 'File đính kèm'
};
const TASK_HEADERS = [
  'Nhiệm vụ',
  'Người thực hiện',
  'Hạn hoàn thành',
  'Trạng thái',
  'File đính kèm',
  'File người thực hiện'
];
const COMPLETED_AT_HEADER = 'Thời điểm hoàn thành';
const SUBMISSION_HEADERS = [
  'Mã phản hồi',
  'Thời điểm nộp',
  'Dòng nhiệm vụ',
  'Nhiệm vụ',
  'Người nộp',
  'Loại nộp',
  'Nội dung công việc',
  'Link file',
  'Kết quả xác minh'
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
  return jsonOut_({
    ok: true,
    staff: visibleStaff,
    data: tasks,
    submissions: readLatestSubmissions_(),
    calendar: readCalendarEvents_()
  });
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
      case 'calendar_create':
        return createCalendarEvent_(body.event);
      case 'calendar_update':
        return updateCalendarEvent_(body.event);
      case 'calendar_delete':
        return deleteCalendarEvent_(body.event);
      default:
        return jsonOut_({ ok: false, error: 'Unsupported action' });
    }
  } catch (error) {
    return jsonOut_({ ok: false, error: error.message || 'Request failed' });
  }
}

function onFormSubmit(e) {
  if (!e || !e.range) throw new Error('Form submit event is missing its response row');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    processFormSubmission_(e);
  } finally {
    lock.releaseLock();
  }
}

function processFormSubmission_(e) {
  const responseSheet = e.range.getSheet();
  const responseRow = e.range.getRow();
  const headers = responseSheet.getRange(1, 1, 1, responseSheet.getLastColumn()).getValues()[0].map(String);
  const values = responseSheet.getRange(responseRow, 1, 1, responseSheet.getLastColumn()).getValues()[0];
  const sourceKey = responseSheet.getSheetId() + ':' + responseRow;
  const timestampColumn = headers.findIndex(header => ['timestamp', 'dau thoi gian'].includes(normalizeFormHeader_(header)));
  const submittedAt = timestampColumn < 0 ? null : values[timestampColumn];
  if (!(submittedAt instanceof Date) || isNaN(submittedAt.getTime())) {
    throw new Error('The Form response must include a valid timestamp column');
  }

  const staffName = readFormField_(headers, values, 'staffName', ['họ và tên', 'họ tên', 'tên nhân sự', 'người thực hiện']);
  const taskTitle = readFormField_(headers, values, 'taskTitle', ['nhiệm vụ', 'công việc']);
  const submissionType = readFormField_(headers, values, 'submissionType', ['loại nộp', 'hình thức nộp', 'lần nộp']);
  const content = readFormField_(headers, values, 'content', ['nội dung công việc', 'nội dung']);
  const fileUrl = safeUrl_(readFormField_(headers, values, 'fileUrl', ['tải file báo cáo', 'file báo cáo', 'tệp báo cáo']));
  if (!staffName || !taskTitle || !fileUrl) {
    throw new Error('The Form response needs a staff name, task, and report file');
  }

  const taskSheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  const taskValues = taskSheet.getDataRange().getValues();
  const matchingRows = taskValues.slice(1).reduce((matches, row, index) => {
    if (normalizeFormValue_(row[0]) === normalizeFormValue_(taskTitle) &&
        normalizeFormValue_(row[1]) === normalizeFormValue_(staffName)) {
      matches.push(index + 2);
    }
    return matches;
  }, []);
  if (matchingRows.length !== 1) {
    throw new Error(matchingRows.length
      ? 'The submitted task title and staff name match more than one task'
      : 'The submitted staff name does not match the assignee of this task');
  }

  const taskRow = matchingRows[0];
  const history = getOrCreateSheet_(SUBMISSIONS_SHEET_NAME, SUBMISSION_HEADERS);
  const existing = findSubmissionBySource_(history, sourceKey);
  if (!existing) {
    history.appendRow([
      sourceKey,
      submittedAt,
      taskRow,
      String(taskValues[taskRow - 1][0]),
      String(taskValues[taskRow - 1][1]),
      submissionType || 'Nộp lần đầu',
      content,
      fileUrl,
      'Đã đối chiếu tên người nộp với người được giao'
    ]);
  }

  const completionColumn = ensureColumnHeader_(taskSheet, COMPLETED_AT_HEADER);
  taskSheet.getRange(taskRow, 4).setValue('Hoàn thành');
  taskSheet.getRange(taskRow, 6).setValue(fileUrl);
  taskSheet.getRange(taskRow, completionColumn).setValue(submittedAt);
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
  const row = sheet.getLastRow();
  const completionColumn = ensureColumnHeader_(sheet, COMPLETED_AT_HEADER);
  if (task.status === 'completed') sheet.getRange(row, completionColumn).setValue(new Date());
  return jsonOut_({ ok: true });
}

function updateTask_(task) {
  validateTask_(task);
  const row = Number(task.id);
  const sheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  assertExistingRow_(sheet, row);
  const completionColumn = ensureColumnHeader_(sheet, COMPLETED_AT_HEADER);
  const existingStatus = sheet.getRange(row, 4).getValue();
  const existingCompletion = sheet.getRange(row, completionColumn).getValue();
  sheet.getRange(row, 1, 1, TASK_HEADERS.length).setValues([taskToRow_(task)]);
  const completionAt = task.status !== 'completed'
    ? ''
    : isCompletedStatus_(existingStatus) && existingCompletion
      ? existingCompletion
      : new Date();
  sheet.getRange(row, completionColumn).setValue(completionAt);
  return jsonOut_({ ok: true });
}

function archiveAndDeleteTask_(task) {
  const row = Number(task && task.id);
  const sheet = getOrCreateSheet_(TASKS_SHEET_NAME, TASK_HEADERS);
  assertExistingRow_(sheet, row);
  const completionColumn = ensureColumnHeader_(sheet, COMPLETED_AT_HEADER);
  const archive = getOrCreateSheet_(ARCHIVE_SHEET_NAME, ['Archived at'].concat(TASK_HEADERS));
  const archiveCompletionColumn = ensureColumnHeader_(archive, COMPLETED_AT_HEADER);
  archive.appendRow([new Date()].concat(sheet.getRange(row, 1, 1, TASK_HEADERS.length).getValues()[0]));
  archive.getRange(archive.getLastRow(), archiveCompletionColumn).setValue(sheet.getRange(row, completionColumn).getValue());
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

function createCalendarEvent_(event) {
  validateCalendarEvent_(event);
  const sheet = getCalendarSheet_();
  const id = Utilities.getUuid();
  sheet.appendRow(calendarEventToRow_(event, id));
  return jsonOut_({ ok: true, id: id });
}

function updateCalendarEvent_(event) {
  validateCalendarEvent_(event);
  const id = String(event.id || '').trim();
  if (!id) throw new Error('Calendar event ID is required');
  const sheet = getCalendarSheet_();
  const row = findCalendarRow_(sheet, id);
  if (!row) throw new Error('Calendar event not found');
  sheet.getRange(row, 1, 1, CALENDAR_HEADERS.length).setValues([calendarEventToRow_(event, id)]);
  return jsonOut_({ ok: true });
}

function deleteCalendarEvent_(event) {
  const id = String(event && event.id || '').trim();
  if (!id) throw new Error('Calendar event ID is required');
  const sheet = getCalendarSheet_();
  const row = findCalendarRow_(sheet, id);
  if (!row) throw new Error('Calendar event not found');
  sheet.deleteRow(row);
  return jsonOut_({ ok: true });
}

function validateCalendarEvent_(event) {
  if (!event || !String(event.title || '').trim()) throw new Error('Calendar event title is required');
  const date = String(event.date || '').trim();
  const parsedDate = /^\d{4}-\d{2}-\d{2}$/.test(date) ? new Date(date + 'T00:00:00Z') : null;
  if (!parsedDate || isNaN(parsedDate.getTime()) || parsedDate.toISOString().slice(0, 10) !== date) {
    throw new Error('Calendar event date must use YYYY-MM-DD');
  }
  const startTime = String(event.startTime || '').trim();
  const endTime = String(event.endTime || '').trim();
  if ((startTime && !/^([01]\d|2[0-3]):[0-5]\d$/.test(startTime)) ||
      (endTime && !/^([01]\d|2[0-3]):[0-5]\d$/.test(endTime))) {
    throw new Error('Calendar event times must use HH:mm');
  }
  if (startTime && endTime && endTime < startTime) {
    throw new Error('Calendar event end time must be after its start time');
  }
}

function calendarEventToRow_(event, id) {
  return [
    id,
    String(event.date),
    String(event.startTime || ''),
    String(event.endTime || ''),
    String(event.title || '').trim(),
    [...new Set((Array.isArray(event.participants) ? event.participants : [])
      .map(name => String(name || '').trim()).filter(Boolean))].join(', '),
    String(event.location || '').trim(),
    String(event.note || '').trim()
  ];
}

function readCalendarEvents_() {
  const sheet = getCalendarSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(row => row[0] && row[1]).map(row => ({
    id: String(row[0]),
    date: row[1] instanceof Date
      ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(row[1]).slice(0, 10),
    startTime: calendarTimeValue_(row[2]),
    endTime: calendarTimeValue_(row[3]),
    title: String(row[4] || ''),
    participants: String(row[5] || '').split(',').map(name => name.trim()).filter(Boolean),
    location: String(row[6] || ''),
    note: String(row[7] || '')
  }));
}

function calendarTimeValue_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'HH:mm');
  }
  const text = String(value || '').trim();
  const match = text.match(/(?:^|T|\s)(\d{1,2}):(\d{2})(?::\d{2})?/);
  return match ? ('0' + match[1]).slice(-2) + ':' + match[2] : text;
}

function getCalendarSheet_() {
  const sheet = getOrCreateSheet_(CALENDAR_SHEET_NAME, CALENDAR_HEADERS);
  const headers = sheet.getRange(1, 1, 1, CALENDAR_HEADERS.length).getValues()[0].map(String);
  if (headers.join('|') !== CALENDAR_HEADERS.join('|')) {
    throw new Error('Unexpected LichTuan header row; preserve the data and headers');
  }
  return sheet;
}

function findCalendarRow_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const match = sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    .findIndex(row => String(row[0]) === id);
  return match < 0 ? 0 : match + 2;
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
  ensureColumnHeader_(sheet, COMPLETED_AT_HEADER);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(String);
  return values.slice(1).map((row, index) => {
    const task = { row: index + 2 };
    headers.forEach((header, column) => {
      if (row[column] instanceof Date && header === 'Hạn hoàn thành') {
        task[header] = Utilities.formatDate(row[column], Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else if (row[column] instanceof Date && header === COMPLETED_AT_HEADER) {
        task[header] = Utilities.formatDate(row[column], Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        task[header] = row[column] instanceof Date ? row[column].toISOString() : row[column];
      }
    });
    return task;
  }).filter(task => String(task['Nhiệm vụ'] || '').trim());
}

function readLatestSubmissions_() {
  const all = readAllSubmissions_();
  const staffByName = new Map(readAllStaff_().map(person => [normalizeFormValue_(person.name), person]));
  const groups = new Map();
  all.forEach(submission => {
    const key = normalizeFormValue_(submission.taskTitle) + '|' + normalizeFormValue_(submission.staffName);
    const group = groups.get(key) || { count: 0, latest: null };
    group.count += 1;
    if (!group.latest || submission.submittedAt > group.latest.submittedAt) group.latest = submission;
    groups.set(key, group);
  });
  return [...groups.values()].map(group => {
    const submission = group.latest;
    const staff = staffByName.get(normalizeFormValue_(submission.staffName));
    return {
      id: submission.id,
      taskId: submission.taskId,
      taskTitle: submission.taskTitle,
      staffId: staff ? staff.id : submission.staffName,
      staffName: submission.staffName,
      submittedAt: submission.submittedAt,
      submissionType: submission.submissionType,
      fileUrl: submission.fileUrl,
      submissionCount: group.count
    };
  });
}

function readAllSubmissions_() {
  const sheet = getOrCreateSheet_(SUBMISSIONS_SHEET_NAME, SUBMISSION_HEADERS);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(row => row[0] && String(row[8]).startsWith('Đã đối chiếu')).map(row => ({
    id: String(row[0]),
    submittedAt: row[1] instanceof Date ? row[1].toISOString() : String(row[1] || ''),
    taskId: String(row[2]),
    taskTitle: String(row[3] || ''),
    staffName: String(row[4] || ''),
    submissionType: String(row[5] || ''),
    content: String(row[6] || ''),
    fileUrl: safeUrl_(row[7])
  }));
}

function findSubmissionBySource_(sheet, sourceKey) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const match = sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    .findIndex(row => String(row[0]) === sourceKey);
  return match < 0 ? null : match + 2;
}

function readFormField_(headers, values, field, aliases) {
  const expected = normalizeFormHeader_(FORM_RESPONSE_HEADERS[field]);
  let matches = headers.reduce((result, header, index) =>
    normalizeFormHeader_(header) === expected ? result.concat(index) : result, []);
  if (!matches.length) {
    const normalizedAliases = aliases.map(normalizeFormHeader_);
    matches = headers.reduce((result, header, index) => {
      const normalized = normalizeFormHeader_(header);
      return normalizedAliases.some(alias => normalized.includes(alias)) ? result.concat(index) : result;
    }, []);
  }
  if (matches.length !== 1) {
    throw new Error(matches.length
      ? 'More than one Form column matches ' + field + '; set its exact header in FORM_RESPONSE_HEADERS'
      : 'Form response column not found for ' + field + '; set its exact header in FORM_RESPONSE_HEADERS');
  }
  return String(values[matches[0]] || '').trim();
}

function normalizeFormHeader_(value) {
  return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .trim().replace(/\s+/g, ' ').toLowerCase();
}

function normalizeFormValue_(value) {
  return normalizeFormHeader_(value);
}

function isCompletedStatus_(status) {
  const value = String(status || '').trim();
  return value === 'completed' || value === 'Hoàn thành';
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

function ensureColumnHeader_(sheet, header) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(String);
  const matches = headers.reduce((result, value, index) => value === header ? result.concat(index + 1) : result, []);
  if (matches.length > 1) throw new Error('Duplicate column header: ' + header);
  if (matches.length === 1) return matches[0];
  const column = lastColumn + 1;
  sheet.getRange(1, column).setValue(header);
  return column;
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
