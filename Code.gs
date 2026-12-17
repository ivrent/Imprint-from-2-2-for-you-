const SHEET_NAME = 'Messages';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('أثر طيب')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Run once from the Apps Script editor.
 * Creates the private spreadsheet used to store submissions.
 */
function setupProject() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('أثر طيب - المشاركات');
    id = ss.getId();
    props.setProperty('SHEET_ID', id);
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'Timestamp', 'Name', 'Message', 'Status']);
    sheet.setFrozenRows(1);
  }
  return 'تم تجهيز ملف المشاركات. افتحي الرابط من سجل التنفيذ للاحتفاظ به.';
}

function submitMessage(name, message) {
  name = String(name || '').trim().slice(0, 60);
  message = String(message || '').trim();
  if (message.length < 2) throw new Error('اكتبي رسالة أطول قليلًا.');
  if (message.length > 1500) throw new Error('الرسالة طويلة جدًا؛ الحد 1500 حرف.');
  const sheet = getSheet_();
  sheet.appendRow([Utilities.getUuid(), new Date(), name, message, 'pending']);
  return { ok: true };
}

function login(role, password) {
  role = String(role || '');
  password = String(password || '');
  const props = PropertiesService.getScriptProperties();
  const key = role === 'admin' ? 'ADMIN_PASSWORD' : role === 'teacher' ? 'TEACHER_PASSWORD' : '';
  if (!key) throw new Error('نوع الدخول غير صحيح.');
  const saved = props.getProperty(key);
  if (!saved) throw new Error('لم تُضبط كلمة المرور بعد. راجعي دليل الإعداد.');
  if (password !== saved) throw new Error('كلمة المرور غير صحيحة.');

  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('session_' + token, role, 21600);
  return { token: token, role: role };
}

function getMessages(token) {
  const role = getRole_(token);
  const rows = getSheet_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const [id, timestamp, name, message, status] = rows[i];
    if (role === 'teacher' && status !== 'approved') continue;
    if (status === 'deleted') continue;
    out.push({
      id: String(id),
      timestamp: timestamp instanceof Date ? timestamp.toISOString() : String(timestamp),
      name: String(name || ''),
      message: String(message || ''),
      status: String(status || 'pending')
    });
  }
  out.sort((a, b) => b.timestamp.localeCompare(a.timestamp));
  return { role: role, messages: out };
}

function moderateMessage(token, id, action) {
  const role = getRole_(token);
  if (role !== 'admin') throw new Error('هذه الصلاحية للمشرفة فقط.');
  if (!['approved', 'deleted'].includes(action)) throw new Error('الإجراء غير صالح.');

  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.getRange(i + 1, 5).setValue(action);
      return { ok: true };
    }
  }
  throw new Error('لم نعثر على الرسالة.');
}

function logout(token) {
  CacheService.getScriptCache().remove('session_' + String(token || ''));
  return { ok: true };
}

function getRole_(token) {
  const role = CacheService.getScriptCache().get('session_' + String(token || ''));
  if (!['admin', 'teacher'].includes(role)) throw new Error('انتهت الجلسة. سجّلي الدخول من جديد.');
  return role;
}

function getSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('لم يتم إعداد المشروع بعد. شغّلي setupProject أولًا.');
  const ss = SpreadsheetApp.openById(id);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ID', 'Timestamp', 'Name', 'Message', 'Status']);
  }
  return sheet;
}
