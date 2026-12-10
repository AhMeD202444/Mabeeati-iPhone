/**
 * Mabeeati V37 — independent backend (API v5), explicit demo opening inventory. Private source data resides in Google Sheets.
 * Paste the entire file into the EXISTING spreadsheet-bound Code.gs project.
 * Existing installation: save and update the existing web app deployment to a new version.
 * Do not rerun setup or catalog import for an already configured installation.
 * Web app: execute as the deploying owner; access Anyone for the external sign-in screen.
 * Application actions remain protected by the existing server-side authentication/authorization.
 * UI is hosted separately as index.html on GitHub Pages.
 */

function setupMabeeatiV73Base_() {
  m51Guard_();
  mabeeatiRequireEditorIdentity_();
  const expectedId = 'MABEEATI_LOCAL';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || ss.getId() !== expectedId) {
    throw new Error('افتح Apps Script من شيت Mabeeati الصحيح، ثم شغّل الدالة من المحرر.');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('التهيئة قيد التشغيل. انتظر قليلاً ثم أعد المحاولة.');
  }

  try {
    const schema = mabeeatiSchema_();
    // Check every existing target before writing anything.
    schema.forEach(function (def) {
      const sheet = ss.getSheetByName(def.name);
      if (!sheet || sheet.getLastRow() === 0) return;
      const width = sheet.getLastColumn();
      const existing = sheet.getRange(1, 1, 1, width).getValues()[0];
      if (width !== def.columns.length || existing.some(function (v, i) {
        return String(v) !== def.columns[i];
      })) {
        throw new Error('توقفت التهيئة لحماية بياناتك: أعمدة ورقة ' + def.name + ' مختلفة. أرسل صورة الخطأ قبل التعديل.');
      }
    });

    let created = 0;
    schema.forEach(function (def) {
      let sheet = ss.getSheetByName(def.name);
      if (!sheet) {
        sheet = ss.insertSheet(def.name);
        created++;
      }
      if (sheet.getMaxColumns() < def.columns.length) {
        sheet.insertColumnsAfter(sheet.getMaxColumns(), def.columns.length - sheet.getMaxColumns());
      }
      const header = sheet.getRange(1, 1, 1, def.columns.length);
      if (sheet.getLastRow() === 0) header.setValues([def.columns]);
      header.setBackground('#18283C').setFontColor('#FFFFFF')
        .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
      sheet.getRange(1, 1).setNote(def.description);
      sheet.setFrozenRows(1);
      sheet.setRowHeight(1, 38);
      sheet.setColumnWidths(1, def.columns.length, 145);
      sheet.setTabColor(def.color || '#177A68');
    });

    const time = new Date().toISOString();
    mabeeatiSeedMissing_(ss.getSheetByName('Settings'), [
      ['schema_version', 'bootstrap-v1', 'نسخة الهيكل الأولي؛ ليست نسخة نظام البيع.', time],
      ['app_name', 'Mabeeati', 'اسم المشروع بالإنكليزية.', time],
      ['app_name_ar', 'مبيعاتي', 'اسم التطبيق في الواجهة.', time],
      ['shop_name', '', 'اسم المحل الذي سيظهر في الفواتير.', time],
      ['shop_address', '', 'عنوان المحل.', time],
      ['shop_phone', '', 'رقم الهاتف.', time],
      ['shop_logo_url', '', 'شعار المحل؛ يُضبط لاحقاً من الواجهة.', time],
      ['invoice_footer', 'شكراً لتعاملكم معنا', 'النص أسفل الفاتورة.', time],
      ['currency', '', 'تُحدد مع المستخدم قبل بدء العمليات.', time],
      ['timezone', 'Asia/Baghdad', 'توقيت عرض العمليات والتقارير.', time],
      ['setup_stage', 'structure_ready', 'هيكل فقط؛ تسجيل الدخول والربط لم يُفعّلا بعد.', time]
    ]);

    // Role definitions ONLY. Future server handlers must enforce these permissions.
    // No passwords, default administrator, or working accounts are created here.
    mabeeatiSeedMissing_(ss.getSheetByName('Roles'), [
      ['admin', 'مدير النظام', JSON.stringify(['system.admin']),
        'كل الصلاحيات بعد تفعيل المصادقة والتحقق الخادمي.', time],
      ['sales', 'موظف مبيعات', JSON.stringify([
        'catalog.read_sale_fields', 'sales.create', 'sales.read_own', 'sales.print_own'
      ]), 'لا تكلفة شراء ولا أرباح ولا مشتريات ولا إدارة مستخدمين. تفاصيل بقية الصلاحيات تضبط لاحقاً.', time]
    ]);

    SpreadsheetApp.flush();
    // Verify headers and baseline records after the writes.
    schema.forEach(function (def) {
      const values = ss.getSheetByName(def.name).getRange(1, 1, 1, def.columns.length).getValues()[0];
      if (JSON.stringify(values) !== JSON.stringify(def.columns)) {
        throw new Error('تعذّر تأكيد كتابة أعمدة ' + def.name + '. أعد التهيئة؛ لن تتكرر السجلات الأساسية.');
      }
    });
    const roleIds = ss.getSheetByName('Roles').getRange(2, 1, ss.getSheetByName('Roles').getLastRow() - 1, 1)
      .getValues().map(function (row) { return String(row[0]); });
    if (roleIds.indexOf('admin') < 0 || roleIds.indexOf('sales') < 0) {
      throw new Error('تعذّر تأكيد تعريف الأدوار. أعد التهيئة.');
    }
    const message = 'تم تجهيز جداول Mabeeati بنجاح. الجداول: ' + schema.length +
      ' | الجديدة: ' + created + ' | تسجيل الدخول والربط يُفعّلان في الخطوة التالية.';
    console.log(message);
    ss.toast(message, 'Mabeeati', 10);
    return message;
  } finally {
    lock.releaseLock();
  }
}

function mabeeatiSeedMissing_(sheet, rows) {
  const lastRow = sheet.getLastRow();
  const keys = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function (r) {
    return String(r[0]);
  }) : [];
  const missing = rows.filter(function (row) { return keys.indexOf(String(row[0])) < 0; });
  if (missing.length) {
    const requiredRows = lastRow + missing.length;
    if (requiredRows > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
    }
    sheet.getRange(lastRow + 1, 1, missing.length, missing[0].length).setValues(missing);
  }
}

function mabeeatiSchema_() {
  return [
    {name: 'Settings', description: 'إعدادات التطبيق والمحل والطباعة. key ثابت ولا يتكرر.', color: '#B88A59',
      columns: ['key', 'value', 'description', 'updated_at']},
    {name: 'Roles', description: 'تعريف الأدوار المقترحة. وجود هذه الورقة وحده لا يطبق الصلاحيات.', color: '#B88A59',
      columns: ['role_id', 'role_name', 'permissions_json', 'notes', 'updated_at']},
    {name: 'Users', description: 'المستخدمون. لا تكتب كلمات مرور هنا. آلية تسجيل الدخول ستُجهز لاحقاً.', color: '#B88A59',
      columns: ['user_id', 'display_name', 'login_name', 'email', 'role_id', 'status', 'identity_provider', 'identity_subject', 'created_at', 'updated_at']},
    {name: 'Categories', description: 'أصناف المواد. ترتبط المواد بمعرف الصنف category_id.',
      columns: ['category_id', 'name', 'status', 'created_at', 'updated_at']},
    {name: 'Products', description: 'تعريف المواد وأسعار البيع. الرصيد والتكلفة يحسبان من الحركات المعتمدة وليس من تعديل هذه الورقة.',
      columns: ['product_id', 'sku', 'barcode', 'name', 'category_id', 'unit', 'sale_price', 'minimum_stock', 'status', 'created_at', 'updated_at', 'version']},
    {name: 'Contacts', description: 'الأشخاص: customer / supplier / both. الأرصدة الافتتاحية تُدخل بحركات موثقة لاحقاً.',
      columns: ['contact_id', 'name', 'contact_type', 'phone', 'address', 'notes', 'status', 'created_at', 'updated_at', 'version']},
    {name: 'Invoices', description: 'الفواتير: sale / purchase / sale_return / purchase_return. المسودة لا تؤثر في المخزون أو الحسابات. المصادقة والاعتماد لم يُنفذا بعد.',
      columns: ['invoice_id', 'invoice_number', 'invoice_type', 'invoice_date', 'contact_id', 'original_invoice_id', 'supplier_reference', 'status', 'currency', 'subtotal', 'discount_total', 'total', 'notes', 'shop_snapshot_json', 'created_by', 'created_at', 'posted_at', 'updated_at', 'version', 'request_id']},
    {name: 'InvoiceItems', description: 'أسطر الفواتير. تحفظ الأسماء والأسعار وقت العملية. أصل السطر والخصم والتكلفة المحفوظة أساس معالجة المرتجعات.',
      columns: ['line_id', 'invoice_id', 'line_number', 'product_id', 'product_name_snapshot', 'category_name_snapshot', 'quantity', 'unit_price', 'line_discount', 'invoice_discount_share', 'net_total', 'unit_cost_snapshot', 'original_line_id', 'return_condition', 'notes']},
    {name: 'StockMovements', description: 'حركة المخزون: الداخل موجب والخارج سالب. الحركات المعتمدة فقط تدخل في الرصيد. يدعم التهيئة والجرد والإلغاء الموثق.',
      columns: ['movement_id', 'product_id', 'location_id', 'movement_type', 'source_id', 'source_line_id', 'movement_date', 'quantity_delta', 'inventory_value_delta', 'unit_cost', 'condition', 'status', 'created_by', 'created_at', 'reversal_of', 'request_id']},
    {name: 'Payments', description: 'سندات القبض والدفع والدفعات الجزئية ورد المبالغ. التحصيل منفصل عن قيمة الفاتورة.',
      columns: ['payment_id', 'payment_number', 'payment_date', 'direction', 'contact_id', 'invoice_id', 'amount', 'currency', 'method', 'status', 'notes', 'created_by', 'created_at', 'reversal_of', 'request_id']},
    {name: 'Expenses', description: 'المصروفات؛ تفصل عن تكلفة شراء البضاعة. تربط حركة الدفع بالسند لتجنب احتسابها مرتين.',
      columns: ['expense_id', 'expense_date', 'category', 'description', 'amount', 'currency', 'payment_id', 'status', 'created_by', 'created_at', 'request_id']},
    {name: 'AccountMovements', description: 'حركة حساب الشخص: ذمم الزبائن وذمم الموردين تفصل عبر ledger_type. تشمل الأرصدة الافتتاحية والفواتير والدفعات والمرتجعات.',
      columns: ['entry_id', 'contact_id', 'ledger_type', 'entry_date', 'source_type', 'source_id', 'amount_delta', 'currency', 'status', 'notes', 'created_by', 'created_at', 'reversal_of', 'request_id']},
    {name: 'Requests', description: 'سجل الطلبات لمنع تكرار العمليات ومعالجة إعادة المحاولة. يحتاج تنفيذ الخدمة قبل الاستخدام.', color: '#18283C',
      columns: ['request_id', 'user_id', 'action', 'payload_hash', 'status', 'result_json', 'created_at', 'updated_at']},
    {name: 'AuditLog', description: 'سجل تدقيق العمليات. لا يخزن كلمات مرور أو رموز جلسات.', color: '#18283C',
      columns: ['event_id', 'event_date', 'user_id', 'action', 'entity_type', 'entity_id', 'details_json', 'request_id']}
  ];
}

/* Mabeeati Step 2: first administrator only. No public endpoint or sessions yet. */

function setupMabeeatiAccountsV73Base_() {
  const ss = mabeeatiEditorBook_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('هناك عملية إعداد جارية؛ حاول بعد قليل.');
  let ready;
  try {
    mabeeatiAccountTables_(ss);
    ready = mabeeatiReadyAdmin_(ss);
    if (!ready && PropertiesService.getScriptProperties().getProperty('MAB_ADMIN_INITIALIZED')) {
      throw new Error('تم إنشاء المدير سابقاً لكن بياناته تغيرت. لا تنشئ بديلاً؛ أرسل وصف المشكلة لنراجع الحساب.');
    }
    if (ready) PropertiesService.getScriptProperties().setProperty('MAB_ADMIN_INITIALIZED', ready.user_id);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  if (ready) {
    SpreadsheetApp.getUi().alert('حساب المدير جاهز', 'اسم الحساب: ' + ready.login_name + '\nلم يتم تغيير كلمة المرور. الخطوة التالية تجهيز الدخول وربط الواجهة.', SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  PropertiesService.getUserProperties().setProperty('MAB_ADMIN_CHALLENGE', JSON.stringify({
    token: token, expires: Date.now() + 20 * 60 * 1000
  }));
  const html = mabeeatiAdminForm_(token);
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(480).setHeight(630), 'Mabeeati — إنشاء حساب المدير');
  console.log('افتح تبويب Google Sheet: نافذة إنشاء المدير تظهر هناك. لم يتم إنشاء حساب حتى تحفظ النموذج.');
}

function mabeeatiEditorBook_() {
  m51Guard_();
  mabeeatiRequireEditorIdentity_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || ss.getId() !== 'MABEEATI_LOCAL') {
    throw new Error('هذه الخطوة تعمل من داخل شيت Mabeeati المرتبط فقط.');
  }
  return ss;
}

function mabeeatiAccountTables_(ss) {
  const usersDef = mabeeatiSchema_().filter(function (d) { return d.name === 'Users'; })[0];
  const users = ss.getSheetByName('Users');
  if (!users) throw new Error('جدول Users غير موجود. أكمل التهيئة الأولى.');
  mabeeatiCheckHeaders_(users, usersDef.columns);
  const columns = ['user_id', 'password_hash', 'algorithm', 'failed_attempts', 'locked_until', 'password_changed_at', 'auth_version', 'updated_at'];
  let credentials = ss.getSheetByName('Credentials');
  if (credentials && credentials.getLastRow() > 0) mabeeatiCheckHeaders_(credentials, columns);
  if (!credentials) credentials = ss.insertSheet('Credentials');
  if (credentials.getLastRow() === 0) {
    credentials.getRange(1, 1, 1, columns.length).setValues([columns])
      .setBackground('#18283C').setFontColor('#FFFFFF').setFontWeight('bold');
    credentials.getRange(1, 1).setNote('تجزئات كلمات المرور bcrypt فقط؛ لا تكتب كلمات مرور هنا. المستخدمون العاديون لن يحصلوا على وصول إلى الشيت.');
    credentials.setFrozenRows(1);
    credentials.setTabColor('#18283C');
    credentials.setColumnWidths(1, columns.length, 155);
  }
  return {users: users, credentials: credentials};
}

function mabeeatiCheckHeaders_(sheet, expected) {
  const n = sheet.getLastColumn();
  const headers = n ? sheet.getRange(1, 1, 1, n).getValues()[0] : [];
  if (JSON.stringify(headers) !== JSON.stringify(expected)) {
    throw new Error('أعمدة ' + sheet.getName() + ' مختلفة. توقفت العملية دون تعديل بيانات الحساب.');
  }
}

function mabeeatiRows_(sheet) {
  const count = sheet.getLastRow();
  if (count < 2) return [];
  const cols = sheet.getLastColumn();
  const values = sheet.getRange(1, 1, count, cols).getValues();
  const headers = values[0];
  return values.slice(1).map(function (row, i) {
    const result = {_row: i + 2};
    headers.forEach(function (name, c) { result[name] = row[c]; });
    return result;
  });
}

function mabeeatiReadyAdmin_(ss) {
  const credentials = mabeeatiRows_(ss.getSheetByName('Credentials'));
  return mabeeatiRows_(ss.getSheetByName('Users')).filter(function (u) {
    return u.role_id === 'admin' && u.status === 'active' && u.identity_provider === 'local_password' &&
      credentials.some(function (c) { return c.user_id === u.user_id && /^\$2[aby]\$12\$[./A-Za-z0-9]{53}$/.test(String(c.password_hash)); });
  })[0] || null;
}

// Callback available only to the spreadsheet setup dialog. Each call checks its
// spreadsheet context and short-lived user-specific setup challenge.
function createMabeeatiFirstAdminV73Base_(payload) {
  const ss = mabeeatiEditorBook_();
  if (!payload || typeof payload !== 'object') throw new Error('أعد فتح نافذة الإعداد.');
  const challenge = JSON.parse(PropertiesService.getUserProperties().getProperty('MAB_ADMIN_CHALLENGE') || 'null');
  if (!challenge || typeof payload.token !== 'string' || challenge.token !== payload.token || challenge.expires < Date.now()) {
    throw new Error('انتهت جلسة الإعداد. أغلق النافذة وشغّل setupMabeeatiAccounts من جديد.');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('هناك عملية حفظ جارية؛ انتظر قليلاً.');
  try {
    const tables = mabeeatiAccountTables_(ss);
    const props = PropertiesService.getScriptProperties();
    const ready = mabeeatiReadyAdmin_(ss);
    if (ready) {
      props.setProperty('MAB_ADMIN_INITIALIZED', ready.user_id);
      return {ok: true, alreadyCreated: true, username: ready.login_name};
    }
    if (props.getProperty('MAB_ADMIN_INITIALIZED')) {
      throw new Error('الحساب مهيأ سابقاً؛ لا يمكن استبداله من نافذة الإنشاء.');
    }
    const username = typeof payload.username === 'string' ? payload.username.trim().toLowerCase() : '';
    const name = typeof payload.name === 'string' ? payload.name.trim() : '';
    const password = typeof payload.password === 'string' ? payload.password : '';
    if (!/^[a-z][a-z0-9._-]{2,29}$/.test(username)) {
      throw new Error('اسم الحساب: 3–30 حرفاً إنكليزياً أو رقماً، ويبدأ بحرف.');
    }
    if (!name || name.length > 60 || /^[=+@\-]/.test(name)) throw new Error('اكتب اسم عرض صحيحاً حتى 60 حرفاً.');
    if (password.length < 10 || password.length > 72 || MabeeatiBcrypt_.truncates(password)) {
      throw new Error('كلمة المرور: 10 أحرف على الأقل، ولا تتجاوز 72 بايت. قلّل طولها إذا كانت بالعربية.');
    }
    if (!Array.isArray(payload.saltBytes) || payload.saltBytes.length !== 16 || payload.saltBytes.some(function (x) {
      return !Number.isInteger(x) || x < 0 || x > 255;
    })) throw new Error('تعذّر تجهيز كلمة المرور؛ أعد فتح النافذة بمتصفح حديث.');

    const pending = JSON.parse(props.getProperty('MAB_ADMIN_PENDING') || 'null');
    const users = mabeeatiRows_(tables.users);
    // Only resume a provisioning record created by this same bootstrap.
    if (users.some(function (u) { return !pending || u.user_id !== pending.id || u.status !== 'provisioning'; })) {
      throw new Error('جدول المستخدمين يحتوي حسابات سابقة. توقفت العملية لحمايتها؛ نراجعها قبل إنشاء المدير.');
    }
    if (pending && (pending.username !== username || pending.name !== name)) {
      throw new Error('إنشاء سابق لم يكتمل. استخدم نفس اسم الحساب واسم العرض لاستكماله.');
    }
    const id = pending ? pending.id : Utilities.getUuid();
    const now = new Date().toISOString();
    const salt = '$2b$12$' + MabeeatiBcrypt_.encodeBase64(payload.saltBytes, 16);
    const hash = MabeeatiBcrypt_.hashSync(password, salt);
    if (!MabeeatiBcrypt_.compareSync(password, hash)) throw new Error('تعذّر التحقق من تجهيز كلمة المرور.');
    // Mark provisioning before writing either row; a retry can safely finish.
    props.setProperty('MAB_ADMIN_PENDING', JSON.stringify({id: id, username: username, name: name}));
    let user = users.filter(function (u) { return u.user_id === id; })[0];
    const userRow = user ? user._row : tables.users.getLastRow() + 1;
    const record = [id, name, username, '', 'admin', 'provisioning', 'local_password', id, user ? user.created_at : now, now];
    mabeeatiWriteRow_(tables.users, userRow, record);
    const creds = mabeeatiRows_(tables.credentials).filter(function (c) { return c.user_id === id; });
    if (creds.length > 1) throw new Error('سجل بيانات الدخول مكرر؛ راجع الإعداد قبل المتابعة.');
    const credentialRow = creds.length ? creds[0]._row : tables.credentials.getLastRow() + 1;
    mabeeatiWriteRow_(tables.credentials, credentialRow, [id, hash, 'bcrypt-12', 0, '', now, 1, now]);
    SpreadsheetApp.flush();
    const saved = tables.credentials.getRange(credentialRow, 1, 1, 8).getValues()[0];
    if (saved[0] !== id || saved[1] !== hash) throw new Error('تعذّر تأكيد الحفظ. أعد المحاولة بنفس البيانات.');
    record[5] = 'active';
    mabeeatiWriteRow_(tables.users, userRow, record);
    SpreadsheetApp.flush();
    const savedUser = tables.users.getRange(userRow, 1, 1, 10).getValues()[0];
    if (JSON.stringify(savedUser) !== JSON.stringify(record)) throw new Error('تعذّر تأكيد تفعيل الحساب. أعد فتح نافذة الإعداد.');
    props.setProperty('MAB_ADMIN_INITIALIZED', id);
    props.deleteProperty('MAB_ADMIN_PENDING');
    return {ok: true, alreadyCreated: false, username: username};
  } finally { lock.releaseLock(); }
}

function mabeeatiWriteRow_(sheet, row, values) {
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  // All string fields here are validated identifiers, generated hashes, ISO dates,
  // or display names checked against formula prefixes.
  sheet.getRange(row, 1, 1, values.length).setValues([values]);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Mabeeati').addItem('تجهيز شاشة الدخول', 'prepareMabeeatiLogin').addItem('إعداد حساب المدير', 'setupMabeeatiAccounts').addSeparator().addItem('تعبئة مخزون تجريبي', 'seedMabeeatiDemoStock').addItem('إلغاء التعبئة التجريبية', 'cancelMabeeatiDemoStock').addSeparator().addItem('تحديث ذاكرة القراءة', 'invalidateMabeeatiCache').addToUi();
}

function mabeeatiAdminForm_(token) {
  return "<!doctype html><html lang=\"ar\" dir=\"rtl\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><link href=\"https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap\" rel=\"stylesheet\"><style>\n*{box-sizing:border-box}body{font-family:Cairo,Tahoma,sans-serif;margin:0;padding:22px;background:#f6f4ef;color:#18283c;font-size:13px;line-height:1.7}h1{font-size:24px;margin:0;font-weight:800}p{margin:5px 0 17px;color:#6d7782;font-size:12px}.tag{background:#e2eee9;color:#177a68;display:inline-block;padding:3px 10px;border-radius:7px;font-size:10px;margin-bottom:8px}label{display:block;font-weight:700;font-size:12px;margin:12px 0 5px}input,button{font:inherit}input{width:100%;border:1px solid #d9e0df;background:#fff;border-radius:10px;padding:10px 12px;color:#18283c;outline-offset:2px}input:focus{outline:2px solid #72b6a3}.hint{font-size:10px;color:#6d7782;margin:4px 0 0}.password{position:relative}.password input{padding-left:65px}.show{position:absolute;left:4px;top:5px;border:0;background:transparent;color:#177a68;padding:6px;font-size:11px;cursor:pointer}.primary{width:100%;background:#177a68;color:#fff;border:0;border-radius:10px;padding:12px;margin-top:17px;font-weight:700;cursor:pointer}.primary:disabled{opacity:.6;cursor:wait}.error{font-size:12px;color:#b53b3b;min-height:0;margin-top:12px}.success{text-align:center;padding:45px 12px}.check{margin:0 auto 20px;width:60px;height:60px;border-radius:50%;background:#dcefe6;color:#177a68;display:grid;place-items:center;font-size:30px}.account{background:white;border:1px solid #d9e0df;border-radius:12px;padding:14px;direction:ltr;font-size:20px;font-weight:bold;margin:20px 0}.foot{font-size:10px;text-align:center;margin-top:12px;color:#77818a}[hidden]{display:none!important}\n</style></head><body><div id=\"formScreen\"><span class=\"tag\">الخطوة الثانية · حساب المدير</span><h1>أهلاً بك في مبيعاتي</h1><p>أنشئ حسابك لإدارة النظام. بيانات الدخول تختارها هنا بنفسك.</p><form id=\"form\"><label for=\"displayName\">الاسم الظاهر داخل التطبيق</label><input id=\"displayName\" maxlength=\"60\" required placeholder=\"مثلاً: أحمد\"><label for=\"username\">اسم الحساب</label><input id=\"username\" dir=\"ltr\" autocomplete=\"username\" pattern=\"[A-Za-z][A-Za-z0-9._\\-]{2,29}\" minlength=\"3\" maxlength=\"30\" value=\"admin\" required><p class=\"hint\">حروف إنكليزية وأرقام، بدون مسافات.</p><label for=\"password\">كلمة المرور</label><div class=\"password\"><input id=\"password\" type=\"password\" dir=\"ltr\" autocomplete=\"new-password\" minlength=\"10\" maxlength=\"72\" required><button type=\"button\" class=\"show\" id=\"showPass\">إظهار</button></div><p class=\"hint\">10 أحرف على الأقل. احفظها عندك للدخول لاحقاً.</p><label for=\"confirm\">تأكيد كلمة المرور</label><input id=\"confirm\" type=\"password\" dir=\"ltr\" autocomplete=\"new-password\" minlength=\"10\" maxlength=\"72\" required><div id=\"error\" class=\"error\" role=\"alert\"></div><button class=\"primary\" id=\"submit\" type=\"submit\">إنشاء حساب المدير</button><div class=\"foot\">الصلاحية: مدير النظام · الوصول إلى جميع الأقسام</div></form></div><section id=\"successScreen\" class=\"success\" hidden><div class=\"check\">✓</div><h1>حساب المدير جاهز</h1><p>احتفظ باسم الحساب وكلمة المرور عندك.</p><div class=\"account\" id=\"account\"></div><p>الخطوة التالية: تجهيز شاشة الدخول وربط الواجهة.</p><button class=\"primary\" id=\"close\" type=\"button\">تم، إغلاق</button></section><script>\nconst setupToken=__MAB_TOKEN_JSON__;\nconst form=document.getElementById('form'),button=document.getElementById('submit'),err=document.getElementById('error');\ndocument.getElementById('showPass').onclick=function(){const p=document.getElementById('password');p.type=p.type==='password'?'text':'password';this.textContent=p.type==='password'?'إظهار':'إخفاء'};\nform.onsubmit=function(event){event.preventDefault();if(button.disabled)return;err.textContent='';const password=document.getElementById('password').value;if(password!==document.getElementById('confirm').value){err.textContent='كلمتا المرور غير متطابقتين.';return}if(new TextEncoder().encode(password).length>72){err.textContent='كلمة المرور طويلة؛ قلّلها إلى 72 بايت أو أقل.';return}let salt;try{salt=Array.from(crypto.getRandomValues(new Uint8Array(16)))}catch(e){err.textContent='افتح الشيت بمتصفح حديث لإكمال الإعداد.';return}button.disabled=true;button.textContent='جارٍ إنشاء حسابك…';const payload={token:setupToken,username:document.getElementById('username').value,name:document.getElementById('displayName').value,password:password,saltBytes:salt};google.script.run.withSuccessHandler(function(result){button.disabled=false;button.textContent='إنشاء حساب المدير';if(!result||!result.ok){err.textContent='لم يصل تأكيد الحفظ. أعد المحاولة بنفس البيانات.';return}document.getElementById('password').value='';document.getElementById('confirm').value='';document.getElementById('formScreen').hidden=true;document.getElementById('account').textContent=result.username;document.getElementById('successScreen').hidden=false}).withFailureHandler(function(error){button.disabled=false;button.textContent='إنشاء حساب المدير';err.textContent=error.message||'تعذّر الحفظ. حاول مرة أخرى بنفس البيانات.'}).createMabeeatiFirstAdmin(payload)};\ndocument.getElementById('close').onclick=function(){google.script.host.close()};\n</script></body></html>\n".replace("__MAB_TOKEN_JSON__", JSON.stringify(token));
}

// Bundled bcryptjs 3.0.3. License retained below. No external library setup.
var MabeeatiBcrypt_ = (function () {
var exports = {}; var module = {exports: exports};
function require(name) { if (name === "crypto") return {}; throw new Error("Unsupported module"); }
function setTimeout() { throw new Error("Only synchronous bcrypt is supported in Apps Script"); }
// GENERATED FILE. DO NOT EDIT.
(function (global, factory) {
  function preferDefault(exports) {
    return exports.default || exports;
  }
  if (typeof define === "function" && define.amd) {
    define(["crypto"], function (_crypto) {
      var exports = {};
      factory(exports, _crypto);
      return preferDefault(exports);
    });
  } else if (typeof exports === "object") {
    factory(exports, require("crypto"));
    if (typeof module === "object") module.exports = preferDefault(exports);
  } else {
    (function () {
      var exports = {};
      factory(exports, global.crypto);
      global.bcrypt = preferDefault(exports);
    })();
  }
})(
  typeof globalThis !== "undefined"
    ? globalThis
    : typeof self !== "undefined"
      ? self
      : this,
  function (_exports, _crypto) {
    "use strict";

    Object.defineProperty(_exports, "__esModule", {
      value: true,
    });
    _exports.compare = compare;
    _exports.compareSync = compareSync;
    _exports.decodeBase64 = decodeBase64;
    _exports.default = void 0;
    _exports.encodeBase64 = encodeBase64;
    _exports.genSalt = genSalt;
    _exports.genSaltSync = genSaltSync;
    _exports.getRounds = getRounds;
    _exports.getSalt = getSalt;
    _exports.hash = hash;
    _exports.hashSync = hashSync;
    _exports.setRandomFallback = setRandomFallback;
    _exports.truncates = truncates;
    _crypto = _interopRequireDefault(_crypto);
    function _interopRequireDefault(e) {
      return e && e.__esModule ? e : { default: e };
    }
    /*
   Copyright (c) 2012 Nevins Bartolomeo <nevins.bartolomeo@gmail.com>
   Copyright (c) 2012 Shane Girish <shaneGirish@gmail.com>
   Copyright (c) 2025 Daniel Wirtz <dcode@dcode.io>
  
   Redistribution and use in source and binary forms, with or without
   modification, are permitted provided that the following conditions
   are met:
   1. Redistributions of source code must retain the above copyright
   notice, this list of conditions and the following disclaimer.
   2. Redistributions in binary form must reproduce the above copyright
   notice, this list of conditions and the following disclaimer in the
   documentation and/or other materials provided with the distribution.
   3. The name of the author may not be used to endorse or promote products
   derived from this software without specific prior written permission.
  
   THIS SOFTWARE IS PROVIDED BY THE AUTHOR ``AS IS'' AND ANY EXPRESS OR
   IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES
   OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED.
   IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR ANY DIRECT, INDIRECT,
   INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT
   NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE,
   DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY
   THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
   (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF
   THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
   */

    // The Node.js crypto module is used as a fallback for the Web Crypto API. When
    // building for the browser, inclusion of the crypto module should be disabled,
    // which the package hints at in its package.json for bundlers that support it.

    /**
     * The random implementation to use as a fallback.
     * @type {?function(number):!Array.<number>}
     * @inner
     */
    var randomFallback = null;

    /**
     * Generates cryptographically secure random bytes.
     * @function
     * @param {number} len Bytes length
     * @returns {!Array.<number>} Random bytes
     * @throws {Error} If no random implementation is available
     * @inner
     */
    function randomBytes(len) {
      // Web Crypto API. Globally available in the browser and in Node.js >=23.
      try {
        return crypto.getRandomValues(new Uint8Array(len));
      } catch {}
      // Node.js crypto module for non-browser environments.
      try {
        return _crypto.default.randomBytes(len);
      } catch {}
      // Custom fallback specified with `setRandomFallback`.
      if (!randomFallback) {
        throw Error(
          "Neither WebCryptoAPI nor a crypto module is available. Use bcrypt.setRandomFallback to set an alternative",
        );
      }
      return randomFallback(len);
    }

    /**
     * Sets the pseudo random number generator to use as a fallback if neither node's `crypto` module nor the Web Crypto
     *  API is available. Please note: It is highly important that the PRNG used is cryptographically secure and that it
     *  is seeded properly!
     * @param {?function(number):!Array.<number>} random Function taking the number of bytes to generate as its
     *  sole argument, returning the corresponding array of cryptographically secure random byte values.
     * @see http://nodejs.org/api/crypto.html
     * @see http://www.w3.org/TR/WebCryptoAPI/
     */
    function setRandomFallback(random) {
      randomFallback = random;
    }

    /**
     * Synchronously generates a salt.
     * @param {number=} rounds Number of rounds to use, defaults to 10 if omitted
     * @param {number=} seed_length Not supported.
     * @returns {string} Resulting salt
     * @throws {Error} If a random fallback is required but not set
     */
    function genSaltSync(rounds, seed_length) {
      rounds = rounds || GENSALT_DEFAULT_LOG2_ROUNDS;
      if (typeof rounds !== "number")
        throw Error(
          "Illegal arguments: " + typeof rounds + ", " + typeof seed_length,
        );
      if (rounds < 4) rounds = 4;
      else if (rounds > 31) rounds = 31;
      var salt = [];
      salt.push("$2b$");
      if (rounds < 10) salt.push("0");
      salt.push(rounds.toString());
      salt.push("$");
      salt.push(base64_encode(randomBytes(BCRYPT_SALT_LEN), BCRYPT_SALT_LEN)); // May throw
      return salt.join("");
    }

    /**
     * Asynchronously generates a salt.
     * @param {(number|function(Error, string=))=} rounds Number of rounds to use, defaults to 10 if omitted
     * @param {(number|function(Error, string=))=} seed_length Not supported.
     * @param {function(Error, string=)=} callback Callback receiving the error, if any, and the resulting salt
     * @returns {!Promise} If `callback` has been omitted
     * @throws {Error} If `callback` is present but not a function
     */
    function genSalt(rounds, seed_length, callback) {
      if (typeof seed_length === "function")
        (callback = seed_length), (seed_length = undefined); // Not supported.
      if (typeof rounds === "function")
        (callback = rounds), (rounds = undefined);
      if (typeof rounds === "undefined") rounds = GENSALT_DEFAULT_LOG2_ROUNDS;
      else if (typeof rounds !== "number")
        throw Error("illegal arguments: " + typeof rounds);
      function _async(callback) {
        nextTick(function () {
          // Pretty thin, but salting is fast enough
          try {
            callback(null, genSaltSync(rounds));
          } catch (err) {
            callback(err);
          }
        });
      }
      if (callback) {
        if (typeof callback !== "function")
          throw Error("Illegal callback: " + typeof callback);
        _async(callback);
      } else
        return new Promise(function (resolve, reject) {
          _async(function (err, res) {
            if (err) {
              reject(err);
              return;
            }
            resolve(res);
          });
        });
    }

    /**
     * Synchronously generates a hash for the given password.
     * @param {string} password Password to hash
     * @param {(number|string)=} salt Salt length to generate or salt to use, default to 10
     * @returns {string} Resulting hash
     */
    function hashSync(password, salt) {
      if (typeof salt === "undefined") salt = GENSALT_DEFAULT_LOG2_ROUNDS;
      if (typeof salt === "number") salt = genSaltSync(salt);
      if (typeof password !== "string" || typeof salt !== "string")
        throw Error(
          "Illegal arguments: " + typeof password + ", " + typeof salt,
        );
      return _hash(password, salt);
    }

    /**
     * Asynchronously generates a hash for the given password.
     * @param {string} password Password to hash
     * @param {number|string} salt Salt length to generate or salt to use
     * @param {function(Error, string=)=} callback Callback receiving the error, if any, and the resulting hash
     * @param {function(number)=} progressCallback Callback successively called with the percentage of rounds completed
     *  (0.0 - 1.0), maximally once per `MAX_EXECUTION_TIME = 100` ms.
     * @returns {!Promise} If `callback` has been omitted
     * @throws {Error} If `callback` is present but not a function
     */
    function hash(password, salt, callback, progressCallback) {
      function _async(callback) {
        if (typeof password === "string" && typeof salt === "number")
          genSalt(salt, function (err, salt) {
            _hash(password, salt, callback, progressCallback);
          });
        else if (typeof password === "string" && typeof salt === "string")
          _hash(password, salt, callback, progressCallback);
        else
          nextTick(
            callback.bind(
              this,
              Error(
                "Illegal arguments: " + typeof password + ", " + typeof salt,
              ),
            ),
          );
      }
      if (callback) {
        if (typeof callback !== "function")
          throw Error("Illegal callback: " + typeof callback);
        _async(callback);
      } else
        return new Promise(function (resolve, reject) {
          _async(function (err, res) {
            if (err) {
              reject(err);
              return;
            }
            resolve(res);
          });
        });
    }

    /**
     * Compares two strings of the same length in constant time.
     * @param {string} known Must be of the correct length
     * @param {string} unknown Must be the same length as `known`
     * @returns {boolean}
     * @inner
     */
    function safeStringCompare(known, unknown) {
      var diff = known.length ^ unknown.length;
      for (var i = 0; i < known.length; ++i) {
        diff |= known.charCodeAt(i) ^ unknown.charCodeAt(i);
      }
      return diff === 0;
    }

    /**
     * Synchronously tests a password against a hash.
     * @param {string} password Password to compare
     * @param {string} hash Hash to test against
     * @returns {boolean} true if matching, otherwise false
     * @throws {Error} If an argument is illegal
     */
    function compareSync(password, hash) {
      if (typeof password !== "string" || typeof hash !== "string")
        throw Error(
          "Illegal arguments: " + typeof password + ", " + typeof hash,
        );
      if (hash.length !== 60) return false;
      return safeStringCompare(
        hashSync(password, hash.substring(0, hash.length - 31)),
        hash,
      );
    }

    /**
     * Asynchronously tests a password against a hash.
     * @param {string} password Password to compare
     * @param {string} hashValue Hash to test against
     * @param {function(Error, boolean)=} callback Callback receiving the error, if any, otherwise the result
     * @param {function(number)=} progressCallback Callback successively called with the percentage of rounds completed
     *  (0.0 - 1.0), maximally once per `MAX_EXECUTION_TIME = 100` ms.
     * @returns {!Promise} If `callback` has been omitted
     * @throws {Error} If `callback` is present but not a function
     */
    function compare(password, hashValue, callback, progressCallback) {
      function _async(callback) {
        if (typeof password !== "string" || typeof hashValue !== "string") {
          nextTick(
            callback.bind(
              this,
              Error(
                "Illegal arguments: " +
                  typeof password +
                  ", " +
                  typeof hashValue,
              ),
            ),
          );
          return;
        }
        if (hashValue.length !== 60) {
          nextTick(callback.bind(this, null, false));
          return;
        }
        hash(
          password,
          hashValue.substring(0, 29),
          function (err, comp) {
            if (err) callback(err);
            else callback(null, safeStringCompare(comp, hashValue));
          },
          progressCallback,
        );
      }
      if (callback) {
        if (typeof callback !== "function")
          throw Error("Illegal callback: " + typeof callback);
        _async(callback);
      } else
        return new Promise(function (resolve, reject) {
          _async(function (err, res) {
            if (err) {
              reject(err);
              return;
            }
            resolve(res);
          });
        });
    }

    /**
     * Gets the number of rounds used to encrypt the specified hash.
     * @param {string} hash Hash to extract the used number of rounds from
     * @returns {number} Number of rounds used
     * @throws {Error} If `hash` is not a string
     */
    function getRounds(hash) {
      if (typeof hash !== "string")
        throw Error("Illegal arguments: " + typeof hash);
      return parseInt(hash.split("$")[2], 10);
    }

    /**
     * Gets the salt portion from a hash. Does not validate the hash.
     * @param {string} hash Hash to extract the salt from
     * @returns {string} Extracted salt part
     * @throws {Error} If `hash` is not a string or otherwise invalid
     */
    function getSalt(hash) {
      if (typeof hash !== "string")
        throw Error("Illegal arguments: " + typeof hash);
      if (hash.length !== 60)
        throw Error("Illegal hash length: " + hash.length + " != 60");
      return hash.substring(0, 29);
    }

    /**
     * Tests if a password will be truncated when hashed, that is its length is
     * greater than 72 bytes when converted to UTF-8.
     * @param {string} password The password to test
     * @returns {boolean} `true` if truncated, otherwise `false`
     */
    function truncates(password) {
      if (typeof password !== "string")
        throw Error("Illegal arguments: " + typeof password);
      return utf8Length(password) > 72;
    }

    /**
     * Continues with the callback after yielding to the event loop.
     * @function
     * @param {function(...[*])} callback Callback to execute
     * @inner
     */
    var nextTick =
      typeof setImmediate === "function"
        ? setImmediate
        : typeof scheduler === "object" &&
            typeof scheduler.postTask === "function"
          ? scheduler.postTask.bind(scheduler)
          : setTimeout;

    /** Calculates the byte length of a string encoded as UTF8. */
    function utf8Length(string) {
      var len = 0,
        c = 0;
      for (var i = 0; i < string.length; ++i) {
        c = string.charCodeAt(i);
        if (c < 128) len += 1;
        else if (c < 2048) len += 2;
        else if (
          (c & 0xfc00) === 0xd800 &&
          (string.charCodeAt(i + 1) & 0xfc00) === 0xdc00
        ) {
          ++i;
          len += 4;
        } else len += 3;
      }
      return len;
    }

    /** Converts a string to an array of UTF8 bytes. */
    function utf8Array(string) {
      var offset = 0,
        c1,
        c2;
      var buffer = new Array(utf8Length(string));
      for (var i = 0, k = string.length; i < k; ++i) {
        c1 = string.charCodeAt(i);
        if (c1 < 128) {
          buffer[offset++] = c1;
        } else if (c1 < 2048) {
          buffer[offset++] = (c1 >> 6) | 192;
          buffer[offset++] = (c1 & 63) | 128;
        } else if (
          (c1 & 0xfc00) === 0xd800 &&
          ((c2 = string.charCodeAt(i + 1)) & 0xfc00) === 0xdc00
        ) {
          c1 = 0x10000 + ((c1 & 0x03ff) << 10) + (c2 & 0x03ff);
          ++i;
          buffer[offset++] = (c1 >> 18) | 240;
          buffer[offset++] = ((c1 >> 12) & 63) | 128;
          buffer[offset++] = ((c1 >> 6) & 63) | 128;
          buffer[offset++] = (c1 & 63) | 128;
        } else {
          buffer[offset++] = (c1 >> 12) | 224;
          buffer[offset++] = ((c1 >> 6) & 63) | 128;
          buffer[offset++] = (c1 & 63) | 128;
        }
      }
      return buffer;
    }

    // A base64 implementation for the bcrypt algorithm. This is partly non-standard.

    /**
     * bcrypt's own non-standard base64 dictionary.
     * @type {!Array.<string>}
     * @const
     * @inner
     **/
    var BASE64_CODE =
      "./ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789".split(
        "",
      );

    /**
     * @type {!Array.<number>}
     * @const
     * @inner
     **/
    var BASE64_INDEX = [
      -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1,
      -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, -1,
      -1, -1, -1, -1, -1, -1, -1, -1, -1, -1, 0, 1, 54, 55, 56, 57, 58, 59, 60,
      61, 62, 63, -1, -1, -1, -1, -1, -1, -1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11,
      12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, -1, -1,
      -1, -1, -1, -1, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41,
      42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, -1, -1, -1, -1, -1,
    ];

    /**
     * Encodes a byte array to base64 with up to len bytes of input.
     * @param {!Array.<number>} b Byte array
     * @param {number} len Maximum input length
     * @returns {string}
     * @inner
     */
    function base64_encode(b, len) {
      var off = 0,
        rs = [],
        c1,
        c2;
      if (len <= 0 || len > b.length) throw Error("Illegal len: " + len);
      while (off < len) {
        c1 = b[off++] & 0xff;
        rs.push(BASE64_CODE[(c1 >> 2) & 0x3f]);
        c1 = (c1 & 0x03) << 4;
        if (off >= len) {
          rs.push(BASE64_CODE[c1 & 0x3f]);
          break;
        }
        c2 = b[off++] & 0xff;
        c1 |= (c2 >> 4) & 0x0f;
        rs.push(BASE64_CODE[c1 & 0x3f]);
        c1 = (c2 & 0x0f) << 2;
        if (off >= len) {
          rs.push(BASE64_CODE[c1 & 0x3f]);
          break;
        }
        c2 = b[off++] & 0xff;
        c1 |= (c2 >> 6) & 0x03;
        rs.push(BASE64_CODE[c1 & 0x3f]);
        rs.push(BASE64_CODE[c2 & 0x3f]);
      }
      return rs.join("");
    }

    /**
     * Decodes a base64 encoded string to up to len bytes of output.
     * @param {string} s String to decode
     * @param {number} len Maximum output length
     * @returns {!Array.<number>}
     * @inner
     */
    function base64_decode(s, len) {
      var off = 0,
        slen = s.length,
        olen = 0,
        rs = [],
        c1,
        c2,
        c3,
        c4,
        o,
        code;
      if (len <= 0) throw Error("Illegal len: " + len);
      while (off < slen - 1 && olen < len) {
        code = s.charCodeAt(off++);
        c1 = code < BASE64_INDEX.length ? BASE64_INDEX[code] : -1;
        code = s.charCodeAt(off++);
        c2 = code < BASE64_INDEX.length ? BASE64_INDEX[code] : -1;
        if (c1 == -1 || c2 == -1) break;
        o = (c1 << 2) >>> 0;
        o |= (c2 & 0x30) >> 4;
        rs.push(String.fromCharCode(o));
        if (++olen >= len || off >= slen) break;
        code = s.charCodeAt(off++);
        c3 = code < BASE64_INDEX.length ? BASE64_INDEX[code] : -1;
        if (c3 == -1) break;
        o = ((c2 & 0x0f) << 4) >>> 0;
        o |= (c3 & 0x3c) >> 2;
        rs.push(String.fromCharCode(o));
        if (++olen >= len || off >= slen) break;
        code = s.charCodeAt(off++);
        c4 = code < BASE64_INDEX.length ? BASE64_INDEX[code] : -1;
        o = ((c3 & 0x03) << 6) >>> 0;
        o |= c4;
        rs.push(String.fromCharCode(o));
        ++olen;
      }
      var res = [];
      for (off = 0; off < olen; off++) res.push(rs[off].charCodeAt(0));
      return res;
    }

    /**
     * @type {number}
     * @const
     * @inner
     */
    var BCRYPT_SALT_LEN = 16;

    /**
     * @type {number}
     * @const
     * @inner
     */
    var GENSALT_DEFAULT_LOG2_ROUNDS = 10;

    /**
     * @type {number}
     * @const
     * @inner
     */
    var BLOWFISH_NUM_ROUNDS = 16;

    /**
     * @type {number}
     * @const
     * @inner
     */
    var MAX_EXECUTION_TIME = 100;

    /**
     * @type {Array.<number>}
     * @const
     * @inner
     */
    var P_ORIG = [
      0x243f6a88, 0x85a308d3, 0x13198a2e, 0x03707344, 0xa4093822, 0x299f31d0,
      0x082efa98, 0xec4e6c89, 0x452821e6, 0x38d01377, 0xbe5466cf, 0x34e90c6c,
      0xc0ac29b7, 0xc97c50dd, 0x3f84d5b5, 0xb5470917, 0x9216d5d9, 0x8979fb1b,
    ];

    /**
     * @type {Array.<number>}
     * @const
     * @inner
     */
    var S_ORIG = [
      0xd1310ba6, 0x98dfb5ac, 0x2ffd72db, 0xd01adfb7, 0xb8e1afed, 0x6a267e96,
      0xba7c9045, 0xf12c7f99, 0x24a19947, 0xb3916cf7, 0x0801f2e2, 0x858efc16,
      0x636920d8, 0x71574e69, 0xa458fea3, 0xf4933d7e, 0x0d95748f, 0x728eb658,
      0x718bcd58, 0x82154aee, 0x7b54a41d, 0xc25a59b5, 0x9c30d539, 0x2af26013,
      0xc5d1b023, 0x286085f0, 0xca417918, 0xb8db38ef, 0x8e79dcb0, 0x603a180e,
      0x6c9e0e8b, 0xb01e8a3e, 0xd71577c1, 0xbd314b27, 0x78af2fda, 0x55605c60,
      0xe65525f3, 0xaa55ab94, 0x57489862, 0x63e81440, 0x55ca396a, 0x2aab10b6,
      0xb4cc5c34, 0x1141e8ce, 0xa15486af, 0x7c72e993, 0xb3ee1411, 0x636fbc2a,
      0x2ba9c55d, 0x741831f6, 0xce5c3e16, 0x9b87931e, 0xafd6ba33, 0x6c24cf5c,
      0x7a325381, 0x28958677, 0x3b8f4898, 0x6b4bb9af, 0xc4bfe81b, 0x66282193,
      0x61d809cc, 0xfb21a991, 0x487cac60, 0x5dec8032, 0xef845d5d, 0xe98575b1,
      0xdc262302, 0xeb651b88, 0x23893e81, 0xd396acc5, 0x0f6d6ff3, 0x83f44239,
      0x2e0b4482, 0xa4842004, 0x69c8f04a, 0x9e1f9b5e, 0x21c66842, 0xf6e96c9a,
      0x670c9c61, 0xabd388f0, 0x6a51a0d2, 0xd8542f68, 0x960fa728, 0xab5133a3,
      0x6eef0b6c, 0x137a3be4, 0xba3bf050, 0x7efb2a98, 0xa1f1651d, 0x39af0176,
      0x66ca593e, 0x82430e88, 0x8cee8619, 0x456f9fb4, 0x7d84a5c3, 0x3b8b5ebe,
      0xe06f75d8, 0x85c12073, 0x401a449f, 0x56c16aa6, 0x4ed3aa62, 0x363f7706,
      0x1bfedf72, 0x429b023d, 0x37d0d724, 0xd00a1248, 0xdb0fead3, 0x49f1c09b,
      0x075372c9, 0x80991b7b, 0x25d479d8, 0xf6e8def7, 0xe3fe501a, 0xb6794c3b,
      0x976ce0bd, 0x04c006ba, 0xc1a94fb6, 0x409f60c4, 0x5e5c9ec2, 0x196a2463,
      0x68fb6faf, 0x3e6c53b5, 0x1339b2eb, 0x3b52ec6f, 0x6dfc511f, 0x9b30952c,
      0xcc814544, 0xaf5ebd09, 0xbee3d004, 0xde334afd, 0x660f2807, 0x192e4bb3,
      0xc0cba857, 0x45c8740f, 0xd20b5f39, 0xb9d3fbdb, 0x5579c0bd, 0x1a60320a,
      0xd6a100c6, 0x402c7279, 0x679f25fe, 0xfb1fa3cc, 0x8ea5e9f8, 0xdb3222f8,
      0x3c7516df, 0xfd616b15, 0x2f501ec8, 0xad0552ab, 0x323db5fa, 0xfd238760,
      0x53317b48, 0x3e00df82, 0x9e5c57bb, 0xca6f8ca0, 0x1a87562e, 0xdf1769db,
      0xd542a8f6, 0x287effc3, 0xac6732c6, 0x8c4f5573, 0x695b27b0, 0xbbca58c8,
      0xe1ffa35d, 0xb8f011a0, 0x10fa3d98, 0xfd2183b8, 0x4afcb56c, 0x2dd1d35b,
      0x9a53e479, 0xb6f84565, 0xd28e49bc, 0x4bfb9790, 0xe1ddf2da, 0xa4cb7e33,
      0x62fb1341, 0xcee4c6e8, 0xef20cada, 0x36774c01, 0xd07e9efe, 0x2bf11fb4,
      0x95dbda4d, 0xae909198, 0xeaad8e71, 0x6b93d5a0, 0xd08ed1d0, 0xafc725e0,
      0x8e3c5b2f, 0x8e7594b7, 0x8ff6e2fb, 0xf2122b64, 0x8888b812, 0x900df01c,
      0x4fad5ea0, 0x688fc31c, 0xd1cff191, 0xb3a8c1ad, 0x2f2f2218, 0xbe0e1777,
      0xea752dfe, 0x8b021fa1, 0xe5a0cc0f, 0xb56f74e8, 0x18acf3d6, 0xce89e299,
      0xb4a84fe0, 0xfd13e0b7, 0x7cc43b81, 0xd2ada8d9, 0x165fa266, 0x80957705,
      0x93cc7314, 0x211a1477, 0xe6ad2065, 0x77b5fa86, 0xc75442f5, 0xfb9d35cf,
      0xebcdaf0c, 0x7b3e89a0, 0xd6411bd3, 0xae1e7e49, 0x00250e2d, 0x2071b35e,
      0x226800bb, 0x57b8e0af, 0x2464369b, 0xf009b91e, 0x5563911d, 0x59dfa6aa,
      0x78c14389, 0xd95a537f, 0x207d5ba2, 0x02e5b9c5, 0x83260376, 0x6295cfa9,
      0x11c81968, 0x4e734a41, 0xb3472dca, 0x7b14a94a, 0x1b510052, 0x9a532915,
      0xd60f573f, 0xbc9bc6e4, 0x2b60a476, 0x81e67400, 0x08ba6fb5, 0x571be91f,
      0xf296ec6b, 0x2a0dd915, 0xb6636521, 0xe7b9f9b6, 0xff34052e, 0xc5855664,
      0x53b02d5d, 0xa99f8fa1, 0x08ba4799, 0x6e85076a, 0x4b7a70e9, 0xb5b32944,
      0xdb75092e, 0xc4192623, 0xad6ea6b0, 0x49a7df7d, 0x9cee60b8, 0x8fedb266,
      0xecaa8c71, 0x699a17ff, 0x5664526c, 0xc2b19ee1, 0x193602a5, 0x75094c29,
      0xa0591340, 0xe4183a3e, 0x3f54989a, 0x5b429d65, 0x6b8fe4d6, 0x99f73fd6,
      0xa1d29c07, 0xefe830f5, 0x4d2d38e6, 0xf0255dc1, 0x4cdd2086, 0x8470eb26,
      0x6382e9c6, 0x021ecc5e, 0x09686b3f, 0x3ebaefc9, 0x3c971814, 0x6b6a70a1,
      0x687f3584, 0x52a0e286, 0xb79c5305, 0xaa500737, 0x3e07841c, 0x7fdeae5c,
      0x8e7d44ec, 0x5716f2b8, 0xb03ada37, 0xf0500c0d, 0xf01c1f04, 0x0200b3ff,
      0xae0cf51a, 0x3cb574b2, 0x25837a58, 0xdc0921bd, 0xd19113f9, 0x7ca92ff6,
      0x94324773, 0x22f54701, 0x3ae5e581, 0x37c2dadc, 0xc8b57634, 0x9af3dda7,
      0xa9446146, 0x0fd0030e, 0xecc8c73e, 0xa4751e41, 0xe238cd99, 0x3bea0e2f,
      0x3280bba1, 0x183eb331, 0x4e548b38, 0x4f6db908, 0x6f420d03, 0xf60a04bf,
      0x2cb81290, 0x24977c79, 0x5679b072, 0xbcaf89af, 0xde9a771f, 0xd9930810,
      0xb38bae12, 0xdccf3f2e, 0x5512721f, 0x2e6b7124, 0x501adde6, 0x9f84cd87,
      0x7a584718, 0x7408da17, 0xbc9f9abc, 0xe94b7d8c, 0xec7aec3a, 0xdb851dfa,
      0x63094366, 0xc464c3d2, 0xef1c1847, 0x3215d908, 0xdd433b37, 0x24c2ba16,
      0x12a14d43, 0x2a65c451, 0x50940002, 0x133ae4dd, 0x71dff89e, 0x10314e55,
      0x81ac77d6, 0x5f11199b, 0x043556f1, 0xd7a3c76b, 0x3c11183b, 0x5924a509,
      0xf28fe6ed, 0x97f1fbfa, 0x9ebabf2c, 0x1e153c6e, 0x86e34570, 0xeae96fb1,
      0x860e5e0a, 0x5a3e2ab3, 0x771fe71c, 0x4e3d06fa, 0x2965dcb9, 0x99e71d0f,
      0x803e89d6, 0x5266c825, 0x2e4cc978, 0x9c10b36a, 0xc6150eba, 0x94e2ea78,
      0xa5fc3c53, 0x1e0a2df4, 0xf2f74ea7, 0x361d2b3d, 0x1939260f, 0x19c27960,
      0x5223a708, 0xf71312b6, 0xebadfe6e, 0xeac31f66, 0xe3bc4595, 0xa67bc883,
      0xb17f37d1, 0x018cff28, 0xc332ddef, 0xbe6c5aa5, 0x65582185, 0x68ab9802,
      0xeecea50f, 0xdb2f953b, 0x2aef7dad, 0x5b6e2f84, 0x1521b628, 0x29076170,
      0xecdd4775, 0x619f1510, 0x13cca830, 0xeb61bd96, 0x0334fe1e, 0xaa0363cf,
      0xb5735c90, 0x4c70a239, 0xd59e9e0b, 0xcbaade14, 0xeecc86bc, 0x60622ca7,
      0x9cab5cab, 0xb2f3846e, 0x648b1eaf, 0x19bdf0ca, 0xa02369b9, 0x655abb50,
      0x40685a32, 0x3c2ab4b3, 0x319ee9d5, 0xc021b8f7, 0x9b540b19, 0x875fa099,
      0x95f7997e, 0x623d7da8, 0xf837889a, 0x97e32d77, 0x11ed935f, 0x16681281,
      0x0e358829, 0xc7e61fd6, 0x96dedfa1, 0x7858ba99, 0x57f584a5, 0x1b227263,
      0x9b83c3ff, 0x1ac24696, 0xcdb30aeb, 0x532e3054, 0x8fd948e4, 0x6dbc3128,
      0x58ebf2ef, 0x34c6ffea, 0xfe28ed61, 0xee7c3c73, 0x5d4a14d9, 0xe864b7e3,
      0x42105d14, 0x203e13e0, 0x45eee2b6, 0xa3aaabea, 0xdb6c4f15, 0xfacb4fd0,
      0xc742f442, 0xef6abbb5, 0x654f3b1d, 0x41cd2105, 0xd81e799e, 0x86854dc7,
      0xe44b476a, 0x3d816250, 0xcf62a1f2, 0x5b8d2646, 0xfc8883a0, 0xc1c7b6a3,
      0x7f1524c3, 0x69cb7492, 0x47848a0b, 0x5692b285, 0x095bbf00, 0xad19489d,
      0x1462b174, 0x23820e00, 0x58428d2a, 0x0c55f5ea, 0x1dadf43e, 0x233f7061,
      0x3372f092, 0x8d937e41, 0xd65fecf1, 0x6c223bdb, 0x7cde3759, 0xcbee7460,
      0x4085f2a7, 0xce77326e, 0xa6078084, 0x19f8509e, 0xe8efd855, 0x61d99735,
      0xa969a7aa, 0xc50c06c2, 0x5a04abfc, 0x800bcadc, 0x9e447a2e, 0xc3453484,
      0xfdd56705, 0x0e1e9ec9, 0xdb73dbd3, 0x105588cd, 0x675fda79, 0xe3674340,
      0xc5c43465, 0x713e38d8, 0x3d28f89e, 0xf16dff20, 0x153e21e7, 0x8fb03d4a,
      0xe6e39f2b, 0xdb83adf7, 0xe93d5a68, 0x948140f7, 0xf64c261c, 0x94692934,
      0x411520f7, 0x7602d4f7, 0xbcf46b2e, 0xd4a20068, 0xd4082471, 0x3320f46a,
      0x43b7d4b7, 0x500061af, 0x1e39f62e, 0x97244546, 0x14214f74, 0xbf8b8840,
      0x4d95fc1d, 0x96b591af, 0x70f4ddd3, 0x66a02f45, 0xbfbc09ec, 0x03bd9785,
      0x7fac6dd0, 0x31cb8504, 0x96eb27b3, 0x55fd3941, 0xda2547e6, 0xabca0a9a,
      0x28507825, 0x530429f4, 0x0a2c86da, 0xe9b66dfb, 0x68dc1462, 0xd7486900,
      0x680ec0a4, 0x27a18dee, 0x4f3ffea2, 0xe887ad8c, 0xb58ce006, 0x7af4d6b6,
      0xaace1e7c, 0xd3375fec, 0xce78a399, 0x406b2a42, 0x20fe9e35, 0xd9f385b9,
      0xee39d7ab, 0x3b124e8b, 0x1dc9faf7, 0x4b6d1856, 0x26a36631, 0xeae397b2,
      0x3a6efa74, 0xdd5b4332, 0x6841e7f7, 0xca7820fb, 0xfb0af54e, 0xd8feb397,
      0x454056ac, 0xba489527, 0x55533a3a, 0x20838d87, 0xfe6ba9b7, 0xd096954b,
      0x55a867bc, 0xa1159a58, 0xcca92963, 0x99e1db33, 0xa62a4a56, 0x3f3125f9,
      0x5ef47e1c, 0x9029317c, 0xfdf8e802, 0x04272f70, 0x80bb155c, 0x05282ce3,
      0x95c11548, 0xe4c66d22, 0x48c1133f, 0xc70f86dc, 0x07f9c9ee, 0x41041f0f,
      0x404779a4, 0x5d886e17, 0x325f51eb, 0xd59bc0d1, 0xf2bcc18f, 0x41113564,
      0x257b7834, 0x602a9c60, 0xdff8e8a3, 0x1f636c1b, 0x0e12b4c2, 0x02e1329e,
      0xaf664fd1, 0xcad18115, 0x6b2395e0, 0x333e92e1, 0x3b240b62, 0xeebeb922,
      0x85b2a20e, 0xe6ba0d99, 0xde720c8c, 0x2da2f728, 0xd0127845, 0x95b794fd,
      0x647d0862, 0xe7ccf5f0, 0x5449a36f, 0x877d48fa, 0xc39dfd27, 0xf33e8d1e,
      0x0a476341, 0x992eff74, 0x3a6f6eab, 0xf4f8fd37, 0xa812dc60, 0xa1ebddf8,
      0x991be14c, 0xdb6e6b0d, 0xc67b5510, 0x6d672c37, 0x2765d43b, 0xdcd0e804,
      0xf1290dc7, 0xcc00ffa3, 0xb5390f92, 0x690fed0b, 0x667b9ffb, 0xcedb7d9c,
      0xa091cf0b, 0xd9155ea3, 0xbb132f88, 0x515bad24, 0x7b9479bf, 0x763bd6eb,
      0x37392eb3, 0xcc115979, 0x8026e297, 0xf42e312d, 0x6842ada7, 0xc66a2b3b,
      0x12754ccc, 0x782ef11c, 0x6a124237, 0xb79251e7, 0x06a1bbe6, 0x4bfb6350,
      0x1a6b1018, 0x11caedfa, 0x3d25bdd8, 0xe2e1c3c9, 0x44421659, 0x0a121386,
      0xd90cec6e, 0xd5abea2a, 0x64af674e, 0xda86a85f, 0xbebfe988, 0x64e4c3fe,
      0x9dbc8057, 0xf0f7c086, 0x60787bf8, 0x6003604d, 0xd1fd8346, 0xf6381fb0,
      0x7745ae04, 0xd736fccc, 0x83426b33, 0xf01eab71, 0xb0804187, 0x3c005e5f,
      0x77a057be, 0xbde8ae24, 0x55464299, 0xbf582e61, 0x4e58f48f, 0xf2ddfda2,
      0xf474ef38, 0x8789bdc2, 0x5366f9c3, 0xc8b38e74, 0xb475f255, 0x46fcd9b9,
      0x7aeb2661, 0x8b1ddf84, 0x846a0e79, 0x915f95e2, 0x466e598e, 0x20b45770,
      0x8cd55591, 0xc902de4c, 0xb90bace1, 0xbb8205d0, 0x11a86248, 0x7574a99e,
      0xb77f19b6, 0xe0a9dc09, 0x662d09a1, 0xc4324633, 0xe85a1f02, 0x09f0be8c,
      0x4a99a025, 0x1d6efe10, 0x1ab93d1d, 0x0ba5a4df, 0xa186f20f, 0x2868f169,
      0xdcb7da83, 0x573906fe, 0xa1e2ce9b, 0x4fcd7f52, 0x50115e01, 0xa70683fa,
      0xa002b5c4, 0x0de6d027, 0x9af88c27, 0x773f8641, 0xc3604c06, 0x61a806b5,
      0xf0177a28, 0xc0f586e0, 0x006058aa, 0x30dc7d62, 0x11e69ed7, 0x2338ea63,
      0x53c2dd94, 0xc2c21634, 0xbbcbee56, 0x90bcb6de, 0xebfc7da1, 0xce591d76,
      0x6f05e409, 0x4b7c0188, 0x39720a3d, 0x7c927c24, 0x86e3725f, 0x724d9db9,
      0x1ac15bb4, 0xd39eb8fc, 0xed545578, 0x08fca5b5, 0xd83d7cd3, 0x4dad0fc4,
      0x1e50ef5e, 0xb161e6f8, 0xa28514d9, 0x6c51133c, 0x6fd5c7e7, 0x56e14ec4,
      0x362abfce, 0xddc6c837, 0xd79a3234, 0x92638212, 0x670efa8e, 0x406000e0,
      0x3a39ce37, 0xd3faf5cf, 0xabc27737, 0x5ac52d1b, 0x5cb0679e, 0x4fa33742,
      0xd3822740, 0x99bc9bbe, 0xd5118e9d, 0xbf0f7315, 0xd62d1c7e, 0xc700c47b,
      0xb78c1b6b, 0x21a19045, 0xb26eb1be, 0x6a366eb4, 0x5748ab2f, 0xbc946e79,
      0xc6a376d2, 0x6549c2c8, 0x530ff8ee, 0x468dde7d, 0xd5730a1d, 0x4cd04dc6,
      0x2939bbdb, 0xa9ba4650, 0xac9526e8, 0xbe5ee304, 0xa1fad5f0, 0x6a2d519a,
      0x63ef8ce2, 0x9a86ee22, 0xc089c2b8, 0x43242ef6, 0xa51e03aa, 0x9cf2d0a4,
      0x83c061ba, 0x9be96a4d, 0x8fe51550, 0xba645bd6, 0x2826a2f9, 0xa73a3ae1,
      0x4ba99586, 0xef5562e9, 0xc72fefd3, 0xf752f7da, 0x3f046f69, 0x77fa0a59,
      0x80e4a915, 0x87b08601, 0x9b09e6ad, 0x3b3ee593, 0xe990fd5a, 0x9e34d797,
      0x2cf0b7d9, 0x022b8b51, 0x96d5ac3a, 0x017da67d, 0xd1cf3ed6, 0x7c7d2d28,
      0x1f9f25cf, 0xadf2b89b, 0x5ad6b472, 0x5a88f54c, 0xe029ac71, 0xe019a5e6,
      0x47b0acfd, 0xed93fa9b, 0xe8d3c48d, 0x283b57cc, 0xf8d56629, 0x79132e28,
      0x785f0191, 0xed756055, 0xf7960e44, 0xe3d35e8c, 0x15056dd4, 0x88f46dba,
      0x03a16125, 0x0564f0bd, 0xc3eb9e15, 0x3c9057a2, 0x97271aec, 0xa93a072a,
      0x1b3f6d9b, 0x1e6321f5, 0xf59c66fb, 0x26dcf319, 0x7533d928, 0xb155fdf5,
      0x03563482, 0x8aba3cbb, 0x28517711, 0xc20ad9f8, 0xabcc5167, 0xccad925f,
      0x4de81751, 0x3830dc8e, 0x379d5862, 0x9320f991, 0xea7a90c2, 0xfb3e7bce,
      0x5121ce64, 0x774fbe32, 0xa8b6e37e, 0xc3293d46, 0x48de5369, 0x6413e680,
      0xa2ae0810, 0xdd6db224, 0x69852dfd, 0x09072166, 0xb39a460a, 0x6445c0dd,
      0x586cdecf, 0x1c20c8ae, 0x5bbef7dd, 0x1b588d40, 0xccd2017f, 0x6bb4e3bb,
      0xdda26a7e, 0x3a59ff45, 0x3e350a44, 0xbcb4cdd5, 0x72eacea8, 0xfa6484bb,
      0x8d6612ae, 0xbf3c6f47, 0xd29be463, 0x542f5d9e, 0xaec2771b, 0xf64e6370,
      0x740e0d8d, 0xe75b1357, 0xf8721671, 0xaf537d5d, 0x4040cb08, 0x4eb4e2cc,
      0x34d2466a, 0x0115af84, 0xe1b00428, 0x95983a1d, 0x06b89fb4, 0xce6ea048,
      0x6f3f3b82, 0x3520ab82, 0x011a1d4b, 0x277227f8, 0x611560b1, 0xe7933fdc,
      0xbb3a792b, 0x344525bd, 0xa08839e1, 0x51ce794b, 0x2f32c9b7, 0xa01fbac9,
      0xe01cc87e, 0xbcc7d1f6, 0xcf0111c3, 0xa1e8aac7, 0x1a908749, 0xd44fbd9a,
      0xd0dadecb, 0xd50ada38, 0x0339c32a, 0xc6913667, 0x8df9317c, 0xe0b12b4f,
      0xf79e59b7, 0x43f5bb3a, 0xf2d519ff, 0x27d9459c, 0xbf97222c, 0x15e6fc2a,
      0x0f91fc71, 0x9b941525, 0xfae59361, 0xceb69ceb, 0xc2a86459, 0x12baa8d1,
      0xb6c1075e, 0xe3056a0c, 0x10d25065, 0xcb03a442, 0xe0ec6e0e, 0x1698db3b,
      0x4c98a0be, 0x3278e964, 0x9f1f9532, 0xe0d392df, 0xd3a0342b, 0x8971f21e,
      0x1b0a7441, 0x4ba3348c, 0xc5be7120, 0xc37632d8, 0xdf359f8d, 0x9b992f2e,
      0xe60b6f47, 0x0fe3f11d, 0xe54cda54, 0x1edad891, 0xce6279cf, 0xcd3e7e6f,
      0x1618b166, 0xfd2c1d05, 0x848fd2c5, 0xf6fb2299, 0xf523f357, 0xa6327623,
      0x93a83531, 0x56cccd02, 0xacf08162, 0x5a75ebb5, 0x6e163697, 0x88d273cc,
      0xde966292, 0x81b949d0, 0x4c50901b, 0x71c65614, 0xe6c6c7bd, 0x327a140a,
      0x45e1d006, 0xc3f27b9a, 0xc9aa53fd, 0x62a80f00, 0xbb25bfe2, 0x35bdd2f6,
      0x71126905, 0xb2040222, 0xb6cbcf7c, 0xcd769c2b, 0x53113ec0, 0x1640e3d3,
      0x38abbd60, 0x2547adf0, 0xba38209c, 0xf746ce76, 0x77afa1c5, 0x20756060,
      0x85cbfe4e, 0x8ae88dd8, 0x7aaaf9b0, 0x4cf9aa7e, 0x1948c25c, 0x02fb8a8c,
      0x01c36ae4, 0xd6ebe1f9, 0x90d4f869, 0xa65cdea0, 0x3f09252d, 0xc208e69f,
      0xb74e6132, 0xce77e25b, 0x578fdfe3, 0x3ac372e6,
    ];

    /**
     * @type {Array.<number>}
     * @const
     * @inner
     */
    var C_ORIG = [
      0x4f727068, 0x65616e42, 0x65686f6c, 0x64657253, 0x63727944, 0x6f756274,
    ];

    /**
     * @param {Array.<number>} lr
     * @param {number} off
     * @param {Array.<number>} P
     * @param {Array.<number>} S
     * @returns {Array.<number>}
     * @inner
     */
    function _encipher(lr, off, P, S) {
      // This is our bottleneck: 1714/1905 ticks / 90% - see profile.txt
      var n,
        l = lr[off],
        r = lr[off + 1];
      l ^= P[0];

      /*
      for (var i=0, k=BLOWFISH_NUM_ROUNDS-2; i<=k;)
          // Feistel substitution on left word
          n  = S[l >>> 24],
          n += S[0x100 | ((l >> 16) & 0xff)],
          n ^= S[0x200 | ((l >> 8) & 0xff)],
          n += S[0x300 | (l & 0xff)],
          r ^= n ^ P[++i],
          // Feistel substitution on right word
          n  = S[r >>> 24],
          n += S[0x100 | ((r >> 16) & 0xff)],
          n ^= S[0x200 | ((r >> 8) & 0xff)],
          n += S[0x300 | (r & 0xff)],
          l ^= n ^ P[++i];
      */

      //The following is an unrolled version of the above loop.
      //Iteration 0
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[1];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[2];
      //Iteration 1
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[3];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[4];
      //Iteration 2
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[5];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[6];
      //Iteration 3
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[7];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[8];
      //Iteration 4
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[9];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[10];
      //Iteration 5
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[11];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[12];
      //Iteration 6
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[13];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[14];
      //Iteration 7
      n = S[l >>> 24];
      n += S[0x100 | ((l >> 16) & 0xff)];
      n ^= S[0x200 | ((l >> 8) & 0xff)];
      n += S[0x300 | (l & 0xff)];
      r ^= n ^ P[15];
      n = S[r >>> 24];
      n += S[0x100 | ((r >> 16) & 0xff)];
      n ^= S[0x200 | ((r >> 8) & 0xff)];
      n += S[0x300 | (r & 0xff)];
      l ^= n ^ P[16];
      lr[off] = r ^ P[BLOWFISH_NUM_ROUNDS + 1];
      lr[off + 1] = l;
      return lr;
    }

    /**
     * @param {Array.<number>} data
     * @param {number} offp
     * @returns {{key: number, offp: number}}
     * @inner
     */
    function _streamtoword(data, offp) {
      for (var i = 0, word = 0; i < 4; ++i)
        (word = (word << 8) | (data[offp] & 0xff)),
          (offp = (offp + 1) % data.length);
      return {
        key: word,
        offp: offp,
      };
    }

    /**
     * @param {Array.<number>} key
     * @param {Array.<number>} P
     * @param {Array.<number>} S
     * @inner
     */
    function _key(key, P, S) {
      var offset = 0,
        lr = [0, 0],
        plen = P.length,
        slen = S.length,
        sw;
      for (var i = 0; i < plen; i++)
        (sw = _streamtoword(key, offset)),
          (offset = sw.offp),
          (P[i] = P[i] ^ sw.key);
      for (i = 0; i < plen; i += 2)
        (lr = _encipher(lr, 0, P, S)), (P[i] = lr[0]), (P[i + 1] = lr[1]);
      for (i = 0; i < slen; i += 2)
        (lr = _encipher(lr, 0, P, S)), (S[i] = lr[0]), (S[i + 1] = lr[1]);
    }

    /**
     * Expensive key schedule Blowfish.
     * @param {Array.<number>} data
     * @param {Array.<number>} key
     * @param {Array.<number>} P
     * @param {Array.<number>} S
     * @inner
     */
    function _ekskey(data, key, P, S) {
      var offp = 0,
        lr = [0, 0],
        plen = P.length,
        slen = S.length,
        sw;
      for (var i = 0; i < plen; i++)
        (sw = _streamtoword(key, offp)),
          (offp = sw.offp),
          (P[i] = P[i] ^ sw.key);
      offp = 0;
      for (i = 0; i < plen; i += 2)
        (sw = _streamtoword(data, offp)),
          (offp = sw.offp),
          (lr[0] ^= sw.key),
          (sw = _streamtoword(data, offp)),
          (offp = sw.offp),
          (lr[1] ^= sw.key),
          (lr = _encipher(lr, 0, P, S)),
          (P[i] = lr[0]),
          (P[i + 1] = lr[1]);
      for (i = 0; i < slen; i += 2)
        (sw = _streamtoword(data, offp)),
          (offp = sw.offp),
          (lr[0] ^= sw.key),
          (sw = _streamtoword(data, offp)),
          (offp = sw.offp),
          (lr[1] ^= sw.key),
          (lr = _encipher(lr, 0, P, S)),
          (S[i] = lr[0]),
          (S[i + 1] = lr[1]);
    }

    /**
     * Internaly crypts a string.
     * @param {Array.<number>} b Bytes to crypt
     * @param {Array.<number>} salt Salt bytes to use
     * @param {number} rounds Number of rounds
     * @param {function(Error, Array.<number>=)=} callback Callback receiving the error, if any, and the resulting bytes. If
     *  omitted, the operation will be performed synchronously.
     *  @param {function(number)=} progressCallback Callback called with the current progress
     * @returns {!Array.<number>|undefined} Resulting bytes if callback has been omitted, otherwise `undefined`
     * @inner
     */
    function _crypt(b, salt, rounds, callback, progressCallback) {
      var cdata = C_ORIG.slice(),
        clen = cdata.length,
        err;

      // Validate
      if (rounds < 4 || rounds > 31) {
        err = Error("Illegal number of rounds (4-31): " + rounds);
        if (callback) {
          nextTick(callback.bind(this, err));
          return;
        } else throw err;
      }
      if (salt.length !== BCRYPT_SALT_LEN) {
        err = Error(
          "Illegal salt length: " + salt.length + " != " + BCRYPT_SALT_LEN,
        );
        if (callback) {
          nextTick(callback.bind(this, err));
          return;
        } else throw err;
      }
      rounds = (1 << rounds) >>> 0;
      var P,
        S,
        i = 0,
        j;

      //Use typed arrays when available - huge speedup!
      if (typeof Int32Array === "function") {
        P = new Int32Array(P_ORIG);
        S = new Int32Array(S_ORIG);
      } else {
        P = P_ORIG.slice();
        S = S_ORIG.slice();
      }
      _ekskey(salt, b, P, S);

      /**
       * Calcualtes the next round.
       * @returns {Array.<number>|undefined} Resulting array if callback has been omitted, otherwise `undefined`
       * @inner
       */
      function next() {
        if (progressCallback) progressCallback(i / rounds);
        if (i < rounds) {
          var start = Date.now();
          for (; i < rounds; ) {
            i = i + 1;
            _key(b, P, S);
            _key(salt, P, S);
            if (Date.now() - start > MAX_EXECUTION_TIME) break;
          }
        } else {
          for (i = 0; i < 64; i++)
            for (j = 0; j < clen >> 1; j++) _encipher(cdata, j << 1, P, S);
          var ret = [];
          for (i = 0; i < clen; i++)
            ret.push(((cdata[i] >> 24) & 0xff) >>> 0),
              ret.push(((cdata[i] >> 16) & 0xff) >>> 0),
              ret.push(((cdata[i] >> 8) & 0xff) >>> 0),
              ret.push((cdata[i] & 0xff) >>> 0);
          if (callback) {
            callback(null, ret);
            return;
          } else return ret;
        }
        if (callback) nextTick(next);
      }

      // Async
      if (typeof callback !== "undefined") {
        next();

        // Sync
      } else {
        var res;
        while (true)
          if (typeof (res = next()) !== "undefined") return res || [];
      }
    }

    /**
     * Internally hashes a password.
     * @param {string} password Password to hash
     * @param {?string} salt Salt to use, actually never null
     * @param {function(Error, string=)=} callback Callback receiving the error, if any, and the resulting hash. If omitted,
     *  hashing is performed synchronously.
     *  @param {function(number)=} progressCallback Callback called with the current progress
     * @returns {string|undefined} Resulting hash if callback has been omitted, otherwise `undefined`
     * @inner
     */
    function _hash(password, salt, callback, progressCallback) {
      var err;
      if (typeof password !== "string" || typeof salt !== "string") {
        err = Error("Invalid string / salt: Not a string");
        if (callback) {
          nextTick(callback.bind(this, err));
          return;
        } else throw err;
      }

      // Validate the salt
      var minor, offset;
      if (salt.charAt(0) !== "$" || salt.charAt(1) !== "2") {
        err = Error("Invalid salt version: " + salt.substring(0, 2));
        if (callback) {
          nextTick(callback.bind(this, err));
          return;
        } else throw err;
      }
      if (salt.charAt(2) === "$")
        (minor = String.fromCharCode(0)), (offset = 3);
      else {
        minor = salt.charAt(2);
        if (
          (minor !== "a" && minor !== "b" && minor !== "y") ||
          salt.charAt(3) !== "$"
        ) {
          err = Error("Invalid salt revision: " + salt.substring(2, 4));
          if (callback) {
            nextTick(callback.bind(this, err));
            return;
          } else throw err;
        }
        offset = 4;
      }

      // Extract number of rounds
      if (salt.charAt(offset + 2) > "$") {
        err = Error("Missing salt rounds");
        if (callback) {
          nextTick(callback.bind(this, err));
          return;
        } else throw err;
      }
      var r1 = parseInt(salt.substring(offset, offset + 1), 10) * 10,
        r2 = parseInt(salt.substring(offset + 1, offset + 2), 10),
        rounds = r1 + r2,
        real_salt = salt.substring(offset + 3, offset + 25);
      password += minor >= "a" ? "\x00" : "";
      var passwordb = utf8Array(password),
        saltb = base64_decode(real_salt, BCRYPT_SALT_LEN);

      /**
       * Finishes hashing.
       * @param {Array.<number>} bytes Byte array
       * @returns {string}
       * @inner
       */
      function finish(bytes) {
        var res = [];
        res.push("$2");
        if (minor >= "a") res.push(minor);
        res.push("$");
        if (rounds < 10) res.push("0");
        res.push(rounds.toString());
        res.push("$");
        res.push(base64_encode(saltb, saltb.length));
        res.push(base64_encode(bytes, C_ORIG.length * 4 - 1));
        return res.join("");
      }

      // Sync
      if (typeof callback == "undefined")
        return finish(_crypt(passwordb, saltb, rounds));
      // Async
      else {
        _crypt(
          passwordb,
          saltb,
          rounds,
          function (err, bytes) {
            if (err) callback(err, null);
            else callback(null, finish(bytes));
          },
          progressCallback,
        );
      }
    }

    /**
     * Encodes a byte array to base64 with up to len bytes of input, using the custom bcrypt alphabet.
     * @function
     * @param {!Array.<number>} bytes Byte array
     * @param {number} length Maximum input length
     * @returns {string}
     */
    function encodeBase64(bytes, length) {
      return base64_encode(bytes, length);
    }

    /**
     * Decodes a base64 encoded string to up to len bytes of output, using the custom bcrypt alphabet.
     * @function
     * @param {string} string String to decode
     * @param {number} length Maximum output length
     * @returns {!Array.<number>}
     */
    function decodeBase64(string, length) {
      return base64_decode(string, length);
    }
    var _default = (_exports.default = {
      setRandomFallback,
      genSaltSync,
      genSalt,
      hashSync,
      hash,
      compareSync,
      compare,
      getRounds,
      getSalt,
      truncates,
      encodeBase64,
      decodeBase64,
    });
  },
);

return module.exports;
})();

function mabeeatiRequireEditorIdentity_() {
 const active=Session.getActiveUser().getEmail(), effective=Session.getEffectiveUser().getEmail();
 if (!active || !effective || active!==effective) throw new Error("هذه العملية متاحة من محرر الشيت لصاحبه فقط.");
}

/* STEP 3: login, expiring server-validated sessions, and sales staff accounts.
 * Public web routes never return credential hashes or Script Properties.
 * Do not share the spreadsheet with staff; they use the app login.
 */

function prepareMabeeatiLogin() {
  const ss = mabeeatiEditorBook_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('الإعداد مشغول، حاول بعد قليل.');
  try {
    mabeeatiAccountTables_(ss);
    if (!mabeeatiReadyAdmin_(ss)) throw new Error('أنشئ حساب المدير أولاً.');
    mabeeatiSessionTable_(ss, true);
    SpreadsheetApp.flush();
    if (PropertiesService.getScriptProperties().getProperty('MAB_LOGIN_READY') === 'v3') {
      SpreadsheetApp.getUi().alert('الربط جاهز للنشر', 'حساب المدير محفوظ. الخطوة التالية: نشر المشروع كتطبيق ويب.', SpreadsheetApp.getUi().ButtonSet.OK);
      console.log('Mabeeati v3: الربط جاهز للنشر.');
      return;
    }
  } finally { lock.releaseLock(); }
  const challenge = Utilities.getUuid() + Utilities.getUuid();
  PropertiesService.getUserProperties().setProperty('MAB_LOGIN_CHALLENGE', JSON.stringify({token: challenge, expires: Date.now() + 1200000}));
  const html = '<!doctype html><html dir="rtl" lang="ar"><meta charset="utf-8"><style>body{font-family:Tahoma,sans-serif;background:#f6f4ef;color:#18283c;padding:35px;text-align:center;line-height:1.9}h2{color:#177a68}button{background:#177a68;color:white;border:0;border-radius:10px;padding:12px 25px;cursor:pointer}</style><h2 id="title">جارٍ تجهيز الربط…</h2><p id="message">ثوانٍ قليلة، وحساب المدير يبقى محفوظاً.</p><button id="close" hidden onclick="google.script.host.close()">تم، إغلاق</button><script>try{const bytes=crypto.getRandomValues(new Uint8Array(32));const seed=Array.from(bytes,b=>b.toString(16).padStart(2,"0")).join("");google.script.run.withSuccessHandler(function(r){document.getElementById("title").textContent="الربط جاهز للنشر ✓";document.getElementById("message").textContent="تم تجهيز شاشة الدخول وإدارة موظفي المبيعات. الخطوة التالية: نشر المشروع.";document.getElementById("close").hidden=false}).withFailureHandler(function(e){document.getElementById("title").textContent="لم يكتمل الإعداد";document.getElementById("message").textContent=e.message}).finishMabeeatiLoginSetup({token:' + JSON.stringify(challenge) + ',seed:seed})}catch(e){document.getElementById("message").textContent="تعذّر الإعداد. أعد فتح الشيت بمتصفح حديث."}</script></html>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(450).setHeight(310), 'Mabeeati — تجهيز الدخول');
  console.log('ارجع إلى تبويب الشيت؛ نافذة تجهيز الربط تظهر هناك وتعمل تلقائياً.');
}

function finishMabeeatiLoginSetupV73Base_(data) {
  const ss = mabeeatiEditorBook_();
  const challenge = JSON.parse(PropertiesService.getUserProperties().getProperty('MAB_LOGIN_CHALLENGE') || 'null');
  if (!data || !challenge || data.token !== challenge.token || challenge.expires < Date.now() || !/^[0-9a-f]{64}$/.test(String(data.seed))) throw new Error('انتهت جلسة الإعداد. شغّل prepareMabeeatiLogin مرة أخرى.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('الإعداد مشغول. حاول بعد قليل.');
  try {
    if (!mabeeatiReadyAdmin_(ss)) throw new Error('حساب المدير غير جاهز.');
    mabeeatiSessionTable_(ss, true);
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('MAB_SESSION_SECRET')) props.setProperty('MAB_SESSION_SECRET', data.seed);
    if (!props.getProperty('MAB_DUMMY_HASH')) {
      const bytes = data.seed.slice(0,32).match(/../g).map(function(x){return parseInt(x,16);});
      props.setProperty('MAB_DUMMY_HASH', MabeeatiBcrypt_.hashSync('unusable-' + Utilities.getUuid(), '$2b$12$' + MabeeatiBcrypt_.encodeBase64(bytes,16)));
    }
    props.setProperty('MAB_LOGIN_READY','v3');
    SpreadsheetApp.flush();
    return {ok:true};
  } finally { lock.releaseLock(); }
}

function mabeeatiSessionTable_(ss, create) {
  const columns = ['session_hash','user_id','auth_version','created_at','expires_at','revoked_at','last_seen_at'];
  let sheet = ss.getSheetByName('AuthSessions');
  if (!sheet && create) sheet = ss.insertSheet('AuthSessions');
  if (!sheet) mabeeatiFail_('NOT_READY','أكمل تجهيز الربط أولاً.');
  if (sheet.getLastRow() === 0 && create) {
    sheet.getRange(1,1,1,columns.length).setValues([columns]).setBackground('#18283C').setFontColor('#FFFFFF').setFontWeight('bold');
    sheet.setFrozenRows(1);sheet.setTabColor('#18283C');
    sheet.getRange(1,1).setNote('جلسات الدخول: يخزن تجزئة الرمز فقط. الموظف لا يحصل على وصول للشيت.');
  }
  mabeeatiCheckHeaders_(sheet,columns);
  return sheet;
}

// Public, read-only service status. No data or authentication details are exposed.
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ok:true,service:'Mabeeati API',apiVersion:5,message:'Open the application from GitHub Pages.'})).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let request;
  try {
    if (!e || !e.postData || e.postData.contents.length > 16000) throw new Error('invalid');
    request = JSON.parse(e.postData.contents);
  } catch (_) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,code:'INVALID',message:'طلب غير صالح.'})).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(JSON.stringify(mabeeatiApi(request))).setMimeType(ContentService.MimeType.JSON);
}

// The only application RPC entry point. All operations are explicitly allowed.
function m77ApiCore_(request,skipCache=false) {
  const lock = LockService.getScriptLock();
  let acquired = false;
  try {
    if (!request || typeof request !== 'object' || typeof request.action !== 'string' || JSON.stringify(request).length > 16000) mabeeatiFail_('INVALID','طلب غير صالح.');
    const actions = ['auth.login','auth.me','auth.logout','auth.changePassword','users.list','users.createSales','users.setStatus','users.resetPassword','users.permissions','app.bootstrap','category.save','product.save','contact.save','settings.save','invoice.post','invoice.get','stock.history','reports.summary','operation.resume','invoice.resetPreview','invoice.reset','voucher.list','voucher.get','voucher.post','voucher.reverse','account.statement','product.archive','product.restore','product.archived','accounts.importPreview','accounts.import','accounts.resetPreview','accounts.reset','movement.read','invoice.edit','invoice.smartReturn','return.history','invoice.return','return.preview','expense.post','expense.list','audit.list','backup.create','backup.list','backup.preview','backup.start','backup.step','backup.status','backup.rollback','cash.summary','cash.opening','stock.adjust','data.version','engine.rebuild'];
    if (actions.indexOf(request.action) < 0) mabeeatiFail_('INVALID','العملية غير متاحة.');
    if (PropertiesService.getScriptProperties().getProperty('MAB_LOGIN_READY') !== 'v3') mabeeatiFail_('NOT_READY','أكمل تجهيز الربط من الشيت أولاً.');
    const lockStarted=Date.now();acquired = lock.tryLock(10000);m77Time_('lock',lockStarted);
    if (!acquired) mabeeatiFail_('BUSY','هناك عملية جارية. حاول بعد لحظات.');
    const ss = SpreadsheetApp.openById('MABEEATI_LOCAL');
    if (request.action === 'auth.login'){const t=Date.now(),r=mabeeatiLogin_(ss,request.data||{});m77Time_('auth',t);if(m77Trace_&&r?.ok&&r.user?.role==='admin')m77Trace_.admin=true;return r;}
    const authStarted=Date.now();const auth = mabeeatiAuthorize_(ss,request.token);
    auth.user.permissions=m44Read_(ss,auth.user);m77Time_('auth',authStarted);if(m77Trace_)m77Trace_.admin=auth.user.role_id==='admin';
    if (['backup.list','backup.preview','backup.start','backup.step','backup.status','backup.rollback'].includes(request.action)) { if(!M73_READ_.has(request.action)||PropertiesService.getScriptProperties().getProperty('MAB_EDIT_PENDING'))m73Invalidate_(); if(!m51Job_())m41RecoverEdit_(ss); return m51Dispatch_(ss,auth,request.action,request.data||{}); }
    m51Guard_();
    const recovering=!!PropertiesService.getScriptProperties().getProperty('MAB_EDIT_PENDING');
    if(recovering||request.action==='app.bootstrap'&&request.data?.m73Fresh===true)m73Invalidate_();else if(!M73_READ_.has(request.action))m77InvalidateAction_(request.action);
    m41RecoverEdit_(ss);
    if(request.action==='data.version')return {ok:true,revision:m73Revision_(),user:mabeeatiPublicUser_(auth.user)};
    if(request.action==='engine.rebuild'){m30Owner_(auth);m34Context_={rows:new Map(),keys:new Map(),meta:null};return m77RebuildAudit_(ss);}
    if(m34FastActions_.includes(request.action)||M73_CACHE_.has(request.action)||['invoice.edit','movement.read','invoice.smartReturn','return.history','invoice.return','return.preview','expense.post','expense.list','cash.summary','cash.opening','stock.adjust'].includes(request.action))m34Context_={rows:new Map(),keys:new Map(),meta:null};
    if(m34Context_)m34Context_.m71ReadOnly=['invoice.get','movement.read','return.history','account.statement','voucher.get','voucher.list','stock.history','reports.summary','product.archived','cash.summary','expense.list','app.bootstrap','return.preview'].includes(request.action);
    m44Gate_(ss,auth,request.action,request.data||{});
    const m73Rev=M73_CACHE_.has(request.action)?m73Revision_():null;
    if(m77Trace_){m77Trace_.snapshotRev=m73Rev||m73Revision_();m77Trace_.scopeState=m77State_();}
    const phase=request.action==='app.bootstrap'?request.data?.m76Phase:null;
    const coreKey=phase?m73ResultKey_(auth,{action:'app.bootstrap',data:{m76Phase:'core'}},m73Rev):null;
    const catalogKey=phase?m73ResultKey_(auth,{action:'app.bootstrap',data:{m76Phase:'catalog'}},m73Rev):null;
    const fullKey=phase?m73ResultKey_(auth,{action:'app.bootstrap',data:{}},m73Rev):null;
    const mismatch=phase==='catalog'&&request.data?.revision!==m73Rev;
    const m73Key=phase==='core'?coreKey:phase==='catalog'?(mismatch?fullKey:catalogKey):m73ResultKey_(auth,request,m73Rev);
    if(!skipCache&&phase&&request.data?.m73Fresh!==true){
      const full=m73ReadCache_(fullKey);if(full&&m73Rev===m73Revision_()){if(m77Trace_)m77Trace_.hit=true;return full;}
      if(phase==='core'){const first=m73ReadCache_(coreKey),second=m73ReadCache_(catalogKey);if(first&&second&&m73Rev===m73Revision_()){if(m77Trace_)m77Trace_.hit=true;return {...first,products:second.products,m76Phase:'full'};}}
    }
    // Non-bootstrap cache hits: release only after auth and recovery, then decompress outside the financial lock.
    if(!skipCache&&!phase&&m73Key&&request.data?.m73Fresh!==true){
      const head=m77CacheHeader_(m73Key);
      if(head){SpreadsheetApp.flush();lock.releaseLock();acquired=false;
        const hit=m73ReadCache_(m73Key,head);if(hit&&m73Rev===m73Revision_()){if(m77Trace_)m77Trace_.hit=true;return hit;}
        // A missing/corrupt chunk or intervening write requires full re-authorization and a fresh locked read.
        m34Context_=null;return m77ApiCore_(request,true);
      }
    }
    if(!skipCache&&phase&&m73Key&&request.data?.m73Fresh!==true){const hit=m73ReadCache_(m73Key);if(hit&&m73Rev===m73Revision_()){if(m77Trace_)m77Trace_.hit=true;return hit;}}
    const dispatchStarted=Date.now();const m73Result=(()=>{
    if(phase==='core')return {...m76Core_(ss,auth),m76Phase:'core',m76Revision:m73Rev};
    if(phase==='catalog'&&!mismatch)return {ok:true,apiVersion:5,user:mabeeatiPublicUser_(auth.user),products:m76Products_(ss,auth),m76Phase:'catalog',m76Revision:m73Rev};
    if(['cash.summary','cash.opening','stock.adjust'].includes(request.action))return m53Dispatch_(ss,auth,request.action,request.data||{});
    if(['invoice.smartReturn','return.history'].includes(request.action))return m68Dispatch_(ss,auth,request.action,request.data||{});
    if(request.action==='reports.summary')return m53Report_(ss,auth,request.data||{});
    if(['invoice.return','return.preview','expense.post','expense.list','audit.list','backup.create'].includes(request.action))return m48Dispatch_(ss,auth,request.action,request.data||{});
    if(request.action==='invoice.edit')return m41Edit_(ss,auth,request.data||{});
    if(request.action==='movement.read')return m40Read_(ss,auth,request.data||{});
    if (["voucher.list", "voucher.get", "voucher.post", "voucher.reverse", "account.statement", "product.archive", "product.restore", "product.archived", "accounts.importPreview", "accounts.import", "accounts.resetPreview", "accounts.reset"].includes(request.action)) return m30Dispatch_(ss,auth,request.action,request.data||{});
    if (["app.bootstrap", "category.save", "product.save", "contact.save", "settings.save", "invoice.post", "invoice.get", "stock.history", "reports.summary", "operation.resume", "invoice.resetPreview", "invoice.reset"].indexOf(request.action)>=0) return m4Dispatch_(ss,auth,request.action,request.data||{});
    if (request.action === 'auth.me') return {ok:true,user:mabeeatiPublicUser_(auth.user),expiresAt:auth.session.expires_at};
    if (request.action === 'auth.logout') {
      auth.session.revoked_at = new Date().toISOString();mabeeatiSaveObject_(ss.getSheetByName('AuthSessions'),auth.session);
      return {ok:true};
    }
    if (request.action === 'auth.changePassword') return mabeeatiOwnPassword_(ss,auth,request.data || {});
    if (auth.user.role_id !== 'admin') mabeeatiFail_('FORBIDDEN','هذه العملية متاحة لمدير النظام فقط.');
    if (request.action === 'users.list'){const t=ss.getSheetByName('UserPermissions'),p=t?mabeeatiRows_(t):[];return {ok:true,users:mabeeatiRows_(ss.getSheetByName('Users')).filter(u=>u.status!=='provisioning').map(u=>Object.assign(mabeeatiPublicUser_(u),{permissions:m44Read_(ss,u,p)}))};}
    if (request.action === 'users.permissions') return m44Save_(ss,auth,request.data||{});
    if (request.action === 'users.createSales') return mabeeatiCreateSales_(ss,auth,request.data || {});
    if (request.action === 'users.setStatus') return mabeeatiSetStatus_(ss,auth,request.data || {});
    if (request.action === 'users.resetPassword') return mabeeatiResetPassword_(ss,auth,request.data || {});
    })();
    m77Time_('dispatch',dispatchStarted);
    if(phase&&m73Rev!==m73Revision_())mabeeatiFail_('STALE','تغيرت البيانات أثناء التحميل، أعد المحاولة.');
    if(m73Key&&m73Result?.ok&&m73Rev===m73Revision_()){
      // Auth heartbeat/recovery may write; finish them before releasing the lock.
      SpreadsheetApp.flush();lock.releaseLock();acquired=false;
      // Compression/cache storage cannot block another invoice or read. Old revision keys are never reused after a mutation.
      m73WriteCache_(m73Key,m73Result);for(const x of m34Context_?.m77Deferred||[])m73WriteCache_(x.key,x.value);
    }
    return m73Result;
  } catch (err) {
    // A failed write can leave a recoverable journal; never reuse selective cache after that.
    if(acquired&&request&&typeof request.action==='string'&&!M73_READ_.has(request.action))try{m73Invalidate_();}catch(_){}
    return {ok:false,code:err.mabCode || 'SERVER',message:err.mabCode ? err.message : 'تعذّر إكمال العملية. أعد المحاولة بنفس البيانات؛ لا تكرر إنشاء الحساب باسم آخر.'};
  } finally {
    m34Context_=null;
    if (acquired) {try {SpreadsheetApp.flush();} finally {lock.releaseLock();}}
  }
}

function mabeeatiFail_(code,message) {const err=new Error(message);err.mabCode=code;throw err;}
function mabeeatiHash_(text) {return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text,Utilities.Charset.UTF_8)).replace(/=+$/,'');}
function mabeeatiHmac_(text) {
  const key=PropertiesService.getScriptProperties().getProperty('MAB_SESSION_SECRET');
  if (!key) mabeeatiFail_('NOT_READY','أكمل تجهيز الربط من الشيت.');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text,key,Utilities.Charset.UTF_8)).replace(/=+$/,'');
}
function mabeeatiPublicUser_(u) {return {id:u.user_id,name:u.display_name,username:u.login_name,role:u.role_id,status:u.status,permissions:u.permissions||m44Defaults_()};}
function mabeeatiSaveObject_(sheet,obj) {
  const heads=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  mabeeatiWriteRow_(sheet,obj._row,heads.map(function(h){return obj[h] === undefined ? '' : obj[h];}));
}
function mabeeatiCredential_(ss,id) {
  const found=mabeeatiRows_(ss.getSheetByName('Credentials')).filter(function(c){return c.user_id===id;});
  if(found.length!==1) mabeeatiFail_('AUTH','تعذّر التحقق من الحساب.');
  return found[0];
}
function mabeeatiPasswordCheck_(ss,credential,password) {
  const failure='اسم الحساب أو كلمة المرور غير صحيحة، أو الحساب غير متاح مؤقتاً.';
  if(Date.parse(credential.locked_until || '')>Date.now()) mabeeatiFail_('LOGIN',failure);
  if (!MabeeatiBcrypt_.compareSync(password,String(credential.password_hash))) {
    const oldLock=Date.parse(credential.locked_until || '');
    credential.failed_attempts=(oldLock && oldLock<=Date.now()?0:Number(credential.failed_attempts)||0)+1;
    if(credential.failed_attempts>=5) credential.locked_until=new Date(Date.now()+10*60000).toISOString();
    credential.updated_at=new Date().toISOString();mabeeatiSaveObject_(ss.getSheetByName('Credentials'),credential);
    mabeeatiFail_('LOGIN',failure);
  }
  credential.failed_attempts=0;credential.locked_until='';credential.updated_at=new Date().toISOString();
  mabeeatiSaveObject_(ss.getSheetByName('Credentials'),credential);
}
function mabeeatiLogin_(ss,data) {
  const props=PropertiesService.getScriptProperties(),now=Date.now();
  const window=JSON.parse(props.getProperty('MAB_LOGIN_RATE') || 'null');
  const rate=!window || now-window.start>=60000?{start:now,count:0}:window;
  if(rate.count>=30) mabeeatiFail_('RATE','محاولات دخول كثيرة. انتظر دقيقة ثم حاول.');
  rate.count++;props.setProperty('MAB_LOGIN_RATE',JSON.stringify(rate));
  const username=typeof data.username==='string'?data.username.trim().toLowerCase():'';
  const password=typeof data.password==='string'?data.password:'';
  if(!/^[a-z][a-z0-9._-]{2,29}$/.test(username) || password.length<1 || password.length>72 || MabeeatiBcrypt_.truncates(password)) mabeeatiFail_('LOGIN','اسم الحساب أو كلمة المرور غير صحيحة، أو الحساب غير متاح مؤقتاً.');
  const matches=mabeeatiRows_(ss.getSheetByName('Users')).filter(function(u){return u.login_name===username;});
  const user=matches.length===1?matches[0]:null;
  if(!user || user.status!=='active' || user.identity_provider!=='local_password' || ['admin','sales'].indexOf(user.role_id)<0) {
    MabeeatiBcrypt_.compareSync(password,props.getProperty('MAB_DUMMY_HASH'));
    mabeeatiFail_('LOGIN','اسم الحساب أو كلمة المرور غير صحيحة، أو الحساب غير متاح مؤقتاً.');
  }
  const cred=mabeeatiCredential_(ss,user.user_id);mabeeatiPasswordCheck_(ss,cred,password);
  const count=Number(props.getProperty('MAB_SESSION_COUNTER') || 0)+1;
  props.setProperty('MAB_SESSION_COUNTER',String(count));
  // HMAC PRF, keyed with 256 bits from Web Crypto during trusted setup.
  // The monotonic counter is changed while the script lock is held.
  const token=mabeeatiHmac_('session:'+count+':'+now+':'+Utilities.getUuid()+':'+Utilities.getUuid());
  const hash=mabeeatiHash_(token),table=mabeeatiSessionTable_(ss,false);
  if(mabeeatiRows_(table).some(function(s){return s.session_hash===hash;})) mabeeatiFail_('SERVER','أعد محاولة تسجيل الدخول.');
  const created=new Date(now).toISOString(),expires=new Date(now+(data.remember===true?30*24:8)*60*60000).toISOString();
  mabeeatiWriteRow_(table,table.getLastRow()+1,[hash,user.user_id,Number(cred.auth_version),created,expires,'',created]);
  user.permissions=m44Read_(ss,user);return {ok:true,token:token,user:mabeeatiPublicUser_(user),expiresAt:expires};
}
function mabeeatiAuthorize_(ss,token) {
  if(typeof token!=='string' || !/^[A-Za-z0-9_-]{43}$/.test(token)) mabeeatiFail_('AUTH','سجّل الدخول للمتابعة.');
  const sessionHash=mabeeatiHash_(token);
  const sessions=mabeeatiRows_(mabeeatiSessionTable_(ss,false)).filter(function(s){return s.session_hash===sessionHash;});
  const s=sessions.length===1?sessions[0]:null,now=Date.now();
  if(!s || s.revoked_at || !Number.isFinite(Date.parse(s.expires_at)) || Date.parse(s.expires_at)<=now || !Number.isFinite(Date.parse(s.last_seen_at)) || now-Date.parse(s.last_seen_at)>(Date.parse(s.expires_at)-Date.parse(s.created_at)>8*60*60000?30*24*60:60)*60000) mabeeatiFail_('AUTH','انتهت الجلسة؛ سجّل الدخول من جديد.');
  const users=mabeeatiRows_(ss.getSheetByName('Users')).filter(function(u){return u.user_id===s.user_id;});
  const user=users.length===1?users[0]:null;
  if(!user || user.status!=='active' || ['admin','sales'].indexOf(user.role_id)<0 || user.identity_provider!=='local_password') mabeeatiFail_('AUTH','الحساب غير متاح.');
  const credential=mabeeatiCredential_(ss,user.user_id);
  if(Number(credential.auth_version)!==Number(s.auth_version)) mabeeatiFail_('AUTH','تغيّرت بيانات الحساب؛ سجّل الدخول مجدداً.');
  if(now-Date.parse(s.last_seen_at)>(Date.parse(s.expires_at)-Date.parse(s.created_at)>8*60*60000?15:1)*60000){s.last_seen_at=new Date(now).toISOString();mabeeatiSaveObject_(ss.getSheetByName('AuthSessions'),s);}
  return {user:user,credential:credential,session:s};
}
function mabeeatiValidateNewPassword_(data) {
  const p=data.password;
  if(typeof p!=='string' || p.length<10 || p.length>72 || MabeeatiBcrypt_.truncates(p)) mabeeatiFail_('VALIDATION','كلمة المرور 10 أحرف على الأقل، وبحد أقصى 72 بايت.');
  if(!Array.isArray(data.saltBytes) || data.saltBytes.length!==16 || data.saltBytes.some(function(x){return !Number.isInteger(x)||x<0||x>255;})) mabeeatiFail_('VALIDATION','تعذّر تجهيز كلمة المرور. أعد فتح النافذة.');
  return '$2b$12$'+MabeeatiBcrypt_.encodeBase64(data.saltBytes,16);
}
function mabeeatiCreateSales_(ss,auth,data) {
  const username=typeof data.username==='string'?data.username.trim().toLowerCase():'',name=typeof data.name==='string'?data.name.trim():'';
  if(!/^[a-z][a-z0-9._-]{2,29}$/.test(username)) mabeeatiFail_('VALIDATION','اسم الحساب يبدأ بحرف إنكليزي، ومن 3 إلى 30 حرفاً أو رقماً بدون مسافات.');
  if(!name || name.length>60 || /^[=+@\-]/.test(name)) mabeeatiFail_('VALIDATION','اكتب اسماً صحيحاً حتى 60 حرفاً.');
  const salt=mabeeatiValidateNewPassword_(data);
  if(typeof data.requestId!=='string' || !/^[a-f0-9]{32}$/.test(data.requestId)) mabeeatiFail_('VALIDATION','أعد فتح نافذة إضافة الموظف.');
  const requests=ss.getSheetByName('Requests'),rows=mabeeatiRows_(requests),existingRequests=rows.filter(function(r){return r.request_id===data.requestId;});
  if(existingRequests.length>1) mabeeatiFail_('CONFLICT','طلب مكرر غير متسق؛ راجع البيانات.');
  const fingerprint=mabeeatiHmac_('create-sales:'+JSON.stringify([username,name,data.password,data.saltBytes]));
  let req=existingRequests[0],id;
  if(req){
    if(req.user_id!==auth.user.user_id || req.action!=='users.createSales' || req.payload_hash!==fingerprint) mabeeatiFail_('CONFLICT','بيانات المحاولة تغيّرت؛ افتح نافذة إضافة جديدة.');
    if(req.status==='done') return JSON.parse(req.result_json);
    id=JSON.parse(req.result_json).userId;
  }else{id=Utilities.getUuid();}
  const table=ss.getSheetByName('Users'),users=mabeeatiRows_(table),same=users.filter(function(u){return u.login_name===username||u.user_id===id;});
  if(same.some(function(u){return u.user_id!==id || u.role_id!=='sales';})) mabeeatiFail_('VALIDATION','اسم الحساب مستخدم؛ اختَر اسماً آخر.');
  if(same.length>1) mabeeatiFail_('CONFLICT','بيانات المستخدم مكررة؛ راجع الحساب.');
  const now=new Date().toISOString();
  if(!req){req={_row:requests.getLastRow()+1,request_id:data.requestId,user_id:auth.user.user_id,action:'users.createSales',payload_hash:fingerprint,status:'pending',result_json:JSON.stringify({userId:id}),created_at:now,updated_at:now};mabeeatiSaveObject_(requests,req);}
  const old=same[0];
  if(old && ['active','provisioning'].indexOf(old.status)<0) mabeeatiFail_('CONFLICT','الحساب موجود وتغيّرت حالته؛ حدّث قائمة المستخدمين.');
  let user=old || {_row:table.getLastRow()+1,user_id:id,display_name:name,login_name:username,email:'',role_id:'sales',status:'provisioning',identity_provider:'local_password',identity_subject:id,created_at:now,updated_at:now};
  if(user.status!=='active') {
    mabeeatiSaveObject_(table,user);
    const ct=ss.getSheetByName('Credentials'),cs=mabeeatiRows_(ct).filter(function(c){return c.user_id===id;});
    if(cs.length>1) mabeeatiFail_('CONFLICT','بيانات الدخول مكررة؛ راجع الحساب.');
    const hash=MabeeatiBcrypt_.hashSync(data.password,salt);
    mabeeatiWriteRow_(ct,cs.length?cs[0]._row:ct.getLastRow()+1,[id,hash,'bcrypt-12',0,'',now,1,now]);
    SpreadsheetApp.flush();
    if(mabeeatiCredential_(ss,id).password_hash!==hash) mabeeatiFail_('SERVER','لم يتأكد الحفظ؛ أعد نفس المحاولة.');
    user.status='active';user.updated_at=now;mabeeatiSaveObject_(table,user);
  }
  mabeeatiAudit_(ss,'create-sales:'+data.requestId,auth.user.user_id,'users.createSales',id);
  const result={ok:true,user:mabeeatiPublicUser_(user)};
  req.status='done';req.result_json=JSON.stringify(result);req.updated_at=now;mabeeatiSaveObject_(requests,req);
  return result;
}
function mabeeatiSalesTarget_(ss,id) {
  if(typeof id!=='string' || id.length>80) mabeeatiFail_('VALIDATION','الحساب غير صالح.');
  const users=mabeeatiRows_(ss.getSheetByName('Users')).filter(function(u){return u.user_id===id;});
  if(users.length!==1 || users[0].role_id!=='sales' || ['active','disabled'].indexOf(users[0].status)<0) mabeeatiFail_('FORBIDDEN','هذه العملية لحساب موظف المبيعات فقط.');
  return users[0];
}
function mabeeatiSetStatus_(ss,auth,data) {
  if(['active','disabled'].indexOf(data.status)<0) mabeeatiFail_('VALIDATION','حالة الحساب غير صالحة.');
  const target=mabeeatiSalesTarget_(ss,data.userId);
  if(target.status===data.status) return {ok:true,user:mabeeatiPublicUser_(target)};
  const cred=mabeeatiCredential_(ss,target.user_id);
  cred.auth_version=Number(cred.auth_version)+1;cred.failed_attempts=0;cred.locked_until='';cred.updated_at=new Date().toISOString();
  mabeeatiSaveObject_(ss.getSheetByName('Credentials'),cred);
  target.status=data.status;target.updated_at=new Date().toISOString();mabeeatiSaveObject_(ss.getSheetByName('Users'),target);
  mabeeatiAudit_(ss,Utilities.getUuid(),auth.user.user_id,'users.'+data.status,target.user_id);
  return {ok:true,user:mabeeatiPublicUser_(target)};
}
function mabeeatiResetPassword_(ss,auth,data) {
  const target=mabeeatiSalesTarget_(ss,data.userId),salt=mabeeatiValidateNewPassword_(data);
  // Reauthentication is required before an administrator changes a staff password.
  if(typeof data.adminPassword!=='string' || data.adminPassword.length>72 || MabeeatiBcrypt_.truncates(data.adminPassword)) mabeeatiFail_('VALIDATION','أدخل كلمة مرور المدير للتأكيد.');
  mabeeatiPasswordCheck_(ss,auth.credential,data.adminPassword);
  const c=mabeeatiCredential_(ss,target.user_id),now=new Date().toISOString();
  c.password_hash=MabeeatiBcrypt_.hashSync(data.password,salt);c.algorithm='bcrypt-12';c.auth_version=Number(c.auth_version)+1;c.failed_attempts=0;c.locked_until='';c.password_changed_at=now;c.updated_at=now;
  mabeeatiSaveObject_(ss.getSheetByName('Credentials'),c);mabeeatiAudit_(ss,Utilities.getUuid(),auth.user.user_id,'users.resetPassword',target.user_id);
  return {ok:true};
}
function mabeeatiOwnPassword_(ss,auth,data) {
  const salt=mabeeatiValidateNewPassword_(data);
  if(typeof data.currentPassword!=='string' || data.currentPassword.length>72 || MabeeatiBcrypt_.truncates(data.currentPassword)) mabeeatiFail_('VALIDATION','أدخل كلمة المرور الحالية.');
  mabeeatiPasswordCheck_(ss,auth.credential,data.currentPassword);
  const c=auth.credential,now=new Date().toISOString();
  c.password_hash=MabeeatiBcrypt_.hashSync(data.password,salt);c.algorithm='bcrypt-12';c.auth_version=Number(c.auth_version)+1;c.failed_attempts=0;c.locked_until='';c.password_changed_at=now;c.updated_at=now;
  mabeeatiSaveObject_(ss.getSheetByName('Credentials'),c);mabeeatiAudit_(ss,Utilities.getUuid(),auth.user.user_id,'auth.changePassword',auth.user.user_id);
  return {ok:true,signInAgain:true};
}
function mabeeatiAudit_(ss,eventId,actor,action,target) {
  const table=ss.getSheetByName('AuditLog');
  if(mabeeatiRows_(table).some(function(r){return r.event_id===eventId;})) return;
  mabeeatiWriteRow_(table,table.getLastRow()+1,[eventId,new Date().toISOString(),actor,action,'Users',target,'{}','']);
}


/* v4: catalog, contacts, purchases, sales, immutable invoice snapshots.
 * All calls enter through mabeeatiApi, under its script lock and authorization.
 * An invoice becomes visible in balances ONLY after its final posted marker.
 */
function m4Rows_(ss,name){const ctx=m34Context_;if(ctx&&ctx.rows.has(name))return ctx.rows.get(name).map(x=>Object.assign({},x));const s=ss.getSheetByName(name);if(!s)mabeeatiFail_('NOT_READY','جدول '+name+' غير موجود.');const rows=mabeeatiRows_(s);if(ctx)ctx.rows.set(name,rows.map(x=>Object.assign({},x)));return rows;}
function m4Money_(n){return Math.round((n+Number.EPSILON)*100)/100;}
function m4Text_(v,max,required){v=String(v==null?'':v).trim();if((required&&!v)||v.length>max||/^\s*=/.test(v))mabeeatiFail_('VALIDATION','تحقق من النص المدخل وطوله.');return v;}
function m4Number_(v,min,max){if(v===''||v==null||typeof v==='boolean'||!Number.isFinite(Number(v))||Number(v)<min||Number(v)>max)mabeeatiFail_('VALIDATION','تحقق من الكمية أو السعر.');return Number(v);}
function m4Put_(ss,name,obj,key){return m34PutMany_(ss,name,[obj],key);}
function m34PutMany_(ss,name,objects,key){
 const sheet=ss.getSheetByName(name),ctx=m34Context_,cacheKey=name+'|'+key;let ix=ctx?.keys.get(cacheKey);
 if(!ix){const heads=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0],col=heads.indexOf(key);if(col<0)mabeeatiFail_('NOT_READY','عمود المفتاح غير موجود.');const last=sheet.getLastRow(),map=new Map();const snapshot=ctx?.rows.get(name);if(snapshot&&snapshot.length===last-1){for(const v of snapshot){const a=map.get(v[key])||[];a.push(v._row);map.set(v[key],a);}}else if(last>1)sheet.getRange(2,col+1,last-1,1).getValues().forEach((v,i)=>{const a=map.get(v[0])||[];a.push(i+2);map.set(v[0],a);});ix={heads,map,last};if(ctx)ctx.keys.set(cacheKey,ix);}
 const groups=[];for(const obj of objects){const found=ix.map.get(obj[key])||[];if(found.length>1)mabeeatiFail_('CONFLICT','سجل مكرر في '+name);const row=found.length?found[0]:ix.last+1;if(!found.length){ix.last=row;ix.map.set(obj[key],[row]);}const values=ix.heads.map(h=>obj[h]===undefined?'':obj[h]),g=groups[groups.length-1];if(g&&g.start+g.values.length===row)g.values.push(values);else groups.push({start:row,values:[values]});}
 if(ctx){ctx.rows.delete(name);if(name==='Requests'&&ctx.meta){const byRow=new Map(ctx.meta.map(x=>[x._row,x]));for(const o of objects){const row=ix.map.get(o[key])[0],meta={_row:row};for(const k of ['request_id','user_id','action','payload_hash','status'])meta[k]=o[k]===undefined?'':o[k];byRow.set(row,meta);}ctx.meta=[...byRow.values()].sort((a,b)=>a._row-b._row);}if(ctx.m42Matches)for(const k of ctx.m42Matches.keys())if(k.startsWith(name+'|'))ctx.m42Matches.delete(k);if(name==='Products')ctx.invoiceProducts=null;for(const k of ctx.keys.keys())if(k.startsWith(name+'|')&&k!==cacheKey)ctx.keys.delete(k);}
 for(const g of groups){const end=g.start+g.values.length-1;if(end>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),end-sheet.getMaxRows());sheet.getRange(g.start,1,g.values.length,ix.heads.length).setValues(g.values);}
}
function m160Phone_(value){let v=String(value==null?'':value).trim();if(/^\+?\d+\.0+$/.test(v))v=v.replace(/\.0+$/,'');if(/^7\d{9}$/.test(v))v='0'+v;return v;}
function m4Settings_(ss){const out={};m4Rows_(ss,'Settings').forEach(r=>{if(['shop_name','shop_address','shop_phone','shop_logo_url','invoice_footer','currency','usd_iqd'].indexOf(r.key)>=0)out[r.key]=r.key==='shop_phone'?m160Phone_(r.value):String(r.value||'');});return out;}
function m4Stock_(ss,productIds){
 const ctx=m34Context_,canRead=ctx?.m71ReadOnly&&!Array.isArray(productIds),canReuse=ctx?.m77Committed&&Array.isArray(productIds);
 if(canRead)return m77ReadAggregate_('stock',()=>m77StockSource_(ss));
 if(canReuse){const v=ctx.m77Committed,old=ctx.m77StockInput;if(old&&productIds.every(id=>old.ids.has(id))&&!old.posted.has(v.id)&&!old.rows.some(x=>v.moves.some(y=>y.movement_id===x.movement_id))){const wanted=new Set(productIds),posted=new Set(old.posted);posted.add(v.id);return m36ComputeStock_(old.rows.filter(x=>wanted.has(x.product_id)).concat(v.moves.filter(x=>wanted.has(x.product_id))),posted);}}
 const posted=new Set(m4Rows_(ss,'Invoices').filter(i=>i.status==='posted').map(i=>i.invoice_id)),invoicePosted=ctx?.m77Planning?new Set(posted):null;m53AdjustmentSources_(ss).forEach(id=>posted.add(id));const rows=m36StockRows_(ss,productIds);
 if(ctx?.m77Planning&&Array.isArray(productIds))ctx.m77StockInput={ids:new Set(productIds),rows,posted,invoicePosted};
 return m36ComputeStock_(rows,posted);
}
function m76Products_(ss,auth){const admin=auth.user.role_id==='admin',stock=m4Stock_(ss),models=mabAssalModelMap_(ss);const products=m4Rows_(ss,'Products').filter(p=>p.status==='active').map(p=>{const x=stock[p.product_id]||{quantity:0,value:0,cost:0},r={id:p.product_id,name:p.name,sku:String(p.sku||''),barcode:String(p.barcode||''),categoryId:p.category_id,unit:p.unit,salePrice:Number(p.sale_price),assalPriceMissing:String(p.product_id).indexOf('assal-')===0&&!(Number(p.sale_price)>0),model:models[p.product_id]||'',minimum:Number(p.minimum_stock),quantity:x.quantity,version:Number(p.version)};if(m44Can_(auth,'cost'))r.cost=x.cost;if(m44Can_(auth,'stockValue'))r.value=x.value;return r;});return products;}
function m76Core_(ss,auth){const admin=auth.user.role_id==='admin';const contacts=m4Rows_(ss,'Contacts').filter(c=>c.status==='active'&&(c.contact_type!=='supplier'||m44Can_(auth,'purchase')||m44Can_(auth,'supplierBalance')||m44Can_(auth,'contacts'))).map(c=>({id:c.contact_id,name:c.name,type:c.contact_type,phone:String(c.phone||''),address:c.address,version:Number(c.version)}));const paidBy=Object.create(null);m4Rows_(ss,'Payments').forEach(p=>{if(p.status==='posted')paidBy[p.invoice_id]=(paidBy[p.invoice_id]||0)+Number(p.amount);});const invoices=m4Rows_(ss,'Invoices').filter(i=>i.status==='posted'&&m44VisibleInvoice_(auth,i)).map(i=>{const f=m5Financial_(i);return {id:i.invoice_id,number:i.invoice_number,type:i.invoice_type,date:String(i.invoice_date),contactId:i.contact_id,total:Number(i.total),currency:i.currency,baseTotal:f.baseTotal,paymentType:f.paymentType,paid:m4Money_(paidBy[i.invoice_id]||0)};}).reverse();const pending=m34RequestMeta_(ss).find(r=>String(r.action).indexOf('v4:')===0&&r.status==='pending');return {ok:true,apiVersion:5,isOwner:m14Owner_(auth),user:mabeeatiPublicUser_(auth.user),settings:m4Settings_(ss),products:[],categories:m4Rows_(ss,'Categories').filter(c=>c.status==='active').map(c=>({id:c.category_id,name:c.name})),contacts:contacts,invoices:invoices,balances:m44AnyBalance_(auth)?m30Balances_(ss).filter(b=>m44BalanceId_(ss,auth,b.contactId)):[],financeVersion:30,pending:admin&&pending?{requestId:pending.request_id,action:pending.action}:null};}
function m4Bootstrap_(ss,auth){const core=m76Core_(ss,auth);core.products=m76Products_(ss,auth);return core;}
function m4GetInvoice_(ss,auth,id,known){const i=known&&known.invoice_id===id&&known.status==='posted'?known:m31MatchingRows_(ss,'Invoices','invoice_id',id).find(x=>x.status==='posted');if(!i)mabeeatiFail_('NOT_FOUND','الفاتورة غير موجودة.');const admin=auth.user.role_id==='admin';if(!m44VisibleInvoice_(auth,i))mabeeatiFail_('FORBIDDEN','الفاتورة غير متاحة لهذا الحساب.');const items=m31MatchingRows_(ss,'InvoiceItems','invoice_id',id).sort((a,b)=>a.line_number-b.line_number).map(x=>{const o={productId:x.product_id,name:x.product_name_snapshot,category:x.category_name_snapshot,quantity:Number(x.quantity),price:Number(x.unit_price),discount:Number(x.invoice_discount_share||0)+Number(x.line_discount||0),total:Number(x.net_total)};if(m44Can_(auth,'cost'))o.cost=Number(x.unit_cost_snapshot);return o;});const shopSnapshot=JSON.parse(i.shop_snapshot_json||'{}'),c=!shopSnapshot.contact_name&&i.contact_id?m31MatchingRows_(ss,'Contacts','contact_id',i.contact_id)[0]:null,payments=m31MatchingRows_(ss,'Payments','invoice_id',id).filter(p=>p.status==='posted');return {ok:true,invoice:{id:id,canEdit:m44CanEdit_(ss,auth,i),createdBy:i.created_by,version:Number(i.version),contactId:i.contact_id,originalId:i.original_invoice_id||'',number:i.invoice_number,type:i.invoice_type,date:String(i.invoice_date),currency:i.currency,baseCurrency:m5Financial_(i).baseCurrency,exchangeRate:m5Financial_(i).exchangeRate,paymentType:m5Financial_(i).paymentType,subtotal:Number(i.subtotal),discount:Number(i.discount_total||0),total:Number(i.total),notes:i.notes,contact:shopSnapshot.contact_name||(c?c.name:'بيع نقدي'),reference:i.supplier_reference||'',shop:shopSnapshot,items:items,paid:m4Money_(payments.reduce((n,p)=>n+Number(p.amount),0))}};}
function m4Plan_(ss,auth,action,d,rid,requests){const now=new Date().toISOString(),uid=auth.user.user_id,admin=auth.user.role_id==='admin',plan={rows:[],result:{ok:true}};function row(table,key,obj){plan.rows.push({table:table,key:key,value:obj});}function needAdmin(){if(!admin)mabeeatiFail_('FORBIDDEN','هذه العملية لمدير النظام فقط.');}
 if(['voucher.post','voucher.reverse','product.archive','product.restore'].includes(action))return m30Plan_(ss,auth,action,d,rid,requests);
 if(action==='category.save'){m44Require_(auth,'categories');const name=m4Text_(d.name,80,true),old=m4Rows_(ss,'Categories').find(c=>String(c.name).trim().toLowerCase()===name.toLowerCase());if(old){plan.result.id=old.category_id;return plan;}const id='C-'+rid;row('Categories','category_id',{category_id:id,name:name,status:'active',created_at:now,updated_at:now});plan.result.id=id;}
 else if(action==='product.save'){m44Require_(auth,d.id?'productEdit':'productAdd');const old=d.id?m4Rows_(ss,'Products').find(p=>p.product_id===d.id):null;if(d.id&&(!old||old.status!=='active'||Number(old.version)!==Number(d.version)))mabeeatiFail_('CONFLICT','المادة تغيرت؛ حدّث القائمة وأعد المحاولة.');if(old&&!m44Can_(auth,'priceEdit')&&Number(d.salePrice)!==Number(old.sale_price))mabeeatiFail_('FORBIDDEN','لا تملك صلاحية تعديل سعر البيع.');const id=old?old.product_id:'P-'+rid,name=m4Text_(d.name,120,true),sku=m4Text_(d.sku,50,false),barcode=m4Text_(d.barcode,70,false);if(!m4Rows_(ss,'Categories').some(c=>c.category_id===d.categoryId&&c.status==='active'))mabeeatiFail_('VALIDATION','اختَر صنف المادة.');if(m4Rows_(ss,'Products').some(p=>p.product_id!==id&&((sku&&String(p.sku)===sku)||(barcode&&String(p.barcode)===barcode)||((!old||String(old.name).trim().toLowerCase()!==name.toLowerCase())&&String(p.name).trim().toLowerCase()===name.toLowerCase()))))mabeeatiFail_('VALIDATION','اسم المادة أو الرمز مستخدم مسبقاً.');if(String(id).indexOf('assal-')===0&&!(Number(d.salePrice)>0))mabeeatiFail_('VALIDATION','حدد سعر بيع موجب للمادة المستوردة.');row('Products','product_id',{product_id:id,name:name,sku:sku,barcode:barcode,category_id:d.categoryId,unit:m4Text_(d.unit,20,true),sale_price:m4Money_(m4Number_(d.salePrice,0,1e9)),minimum_stock:m4Number_(d.minimum,0,1e6),status:'active',created_at:old?old.created_at:now,updated_at:now,version:old?Number(old.version)+1:1});plan.result.id=id;}
 else if(action==='contact.save'){m44Require_(auth,'contacts');const old=d.id?m4Rows_(ss,'Contacts').find(c=>c.contact_id===d.id):null;if(d.id&&(!old||Number(old.version)!==Number(d.version)))mabeeatiFail_('CONFLICT','الحساب تغير؛ حدّث الصفحة.');if(['customer','supplier','both'].indexOf(d.type)<0)mabeeatiFail_('VALIDATION','اختَر نوع الحساب.');if(old&&!admin&&old.contact_type!==d.type)mabeeatiFail_('FORBIDDEN','تغيير نوع حساب موجود للمدير فقط.');const id=old?old.contact_id:'K-'+rid;row('Contacts','contact_id',{contact_id:id,name:m4Text_(d.name,120,true),contact_type:d.type,phone:m4Text_(d.phone,30,false),address:m4Text_(d.address,180,false),notes:'',status:'active',created_at:old?old.created_at:now,updated_at:now,version:old?Number(old.version)+1:1});plan.result.id=id;}
 else if(action==='settings.save'){needAdmin();const currency=d.currency;if(['IQD','USD'].indexOf(currency)<0)mabeeatiFail_('VALIDATION','اختَر العملة.');const current=m4Settings_(ss);if(currency!=='IQD'&&m4Rows_(ss,'Products').some(p=>String(p.product_id).indexOf('assal-')===0))mabeeatiFail_('VALIDATION','أسعار دليل عسل مستوردة بالدينار العراقي؛ لا تغيّر عملة الأساس إلى الدولار.');if(current.currency&&currency!==current.currency&&(m4Rows_(ss,'Invoices').some(i=>i.status==='posted'||i.status==='archived')||m4Rows_(ss,'StockMovements').some(m=>m.status==='posted'&&m36IsOpening_(m))))mabeeatiFail_('VALIDATION','لا يمكن تغيير عملة الأساس بعد اعتماد فواتير أو مخزون افتتاحي.');['shop_name','shop_address','shop_phone','invoice_footer'].forEach(k=>row('Settings','key',{key:k,value:m4Text_(k==='shop_phone'?m160Phone_(d[k]):d[k],k==='invoice_footer'?200:150,k==='shop_name'),description:'إعداد المحل',updated_at:now}));row('Settings','key',{key:'currency',value:currency,description:'عملة التقارير والتكلفة',updated_at:now});if(d.usd_iqd!==undefined){const rate=d.usd_iqd===''?'':m4Number_(d.usd_iqd,1,1e6);row('Settings','key',{key:'usd_iqd',value:rate,description:'عدد الدنانير لكل دولار',updated_at:now});}}
 else if(action==='invoice.post'){
  const type=d.type;if(['purchase','sale'].indexOf(type)<0)mabeeatiFail_('VALIDATION','نوع الفاتورة غير صالح.');if(type==='purchase'&&!m44Can_(auth,'purchase')&&!m44Can_(auth,'editOwn')&&!m44Can_(auth,'editOthers'))mabeeatiFail_('FORBIDDEN','المشتريات غير متاحة.');const shop=m4Settings_(ss);if(!shop.shop_name||['IQD','USD'].indexOf(shop.currency)<0)mabeeatiFail_('VALIDATION','أكمل اسم المحل والعملة من الإعدادات أولاً.');
  const docCurrency=d.currency,paymentType=d.paymentType;if(['IQD','USD'].indexOf(docCurrency)<0||['cash','credit'].indexOf(paymentType)<0)mabeeatiFail_('VALIDATION','اختَر عملة الفاتورة ونقد أو آجل.');const foreign=docCurrency!==shop.currency,exchangeRate=foreign?m4Number_(admin?d.exchangeRate:shop.usd_iqd,1,1e6):1;if(foreign&&!admin&&Number(d.exchangeRate)!==exchangeRate)mabeeatiFail_('CONFLICT','سعر الصرف تغير؛ حدّث البيانات.');const factor=foreign?(shop.currency==='IQD'?exchangeRate:1/exchangeRate):1;
  if(!Array.isArray(d.items)||!d.items.length||d.items.length>40)mabeeatiFail_('VALIDATION','الفاتورة من مادة واحدة إلى 40 مادة.');
  const contact=d.contactId?m4Rows_(ss,'Contacts').find(c=>c.contact_id===d.contactId&&c.status==='active'):null;if((type==='purchase'&&!contact)||(d.contactId&&!contact)||(contact&&contact.contact_type!=='both'&&contact.contact_type!==(type==='purchase'?'supplier':'customer')))mabeeatiFail_('VALIDATION','اختَر حساباً مناسباً للفاتورة.');
  const products=m34InvoiceProducts_(ss,d.items.map(x=>x?.productId)),cats=m4Rows_(ss,'Categories'),stock=m4Stock_(ss,d.items.map(x=>x?.productId)),id='I-'+rid,seen={},items=[],moves=[];let total=0,baseTotal=0;const discount=m48Discount_(d);
  if(discount.amount>0&&!m44Can_(auth,'priceEdit'))mabeeatiFail_('FORBIDDEN','لا تملك صلاحية الخصم.');
  d.items.forEach((v,index)=>{const p=products.find(x=>x.product_id===v.productId&&x.status==='active');if(!p||seen[v.productId])mabeeatiFail_('VALIDATION','مادة غير موجودة أو مكررة في الفاتورة.');seen[v.productId]=true;if(type==='sale'&&String(p.product_id).indexOf('assal-')===0&&!(Number(p.sale_price)>0))mabeeatiFail_('VALIDATION','حدد سعر البيع للمادة: '+p.name);const qty=m4Number_(v.quantity,0.001,1e6);if(Math.abs(qty*1000-Math.round(qty*1000))>0.00001)mabeeatiFail_('VALIDATION','الكمية تدعم ثلاث مراتب عشرية.');const price=m4Money_(m4Number_(v.price,0,1e9)),net=m4Money_(m4Money_(qty*price)-discount.shares[index]),s=stock[p.product_id]||{quantity:0,cost:0,value:0};if(net>1e12)mabeeatiFail_('VALIDATION','قيمة السطر أكبر من المسموح.');if(type==='sale'&&qty>s.quantity)mabeeatiFail_('STOCK','الرصيد غير كافٍ للمادة: '+p.name);if(!m44Can_(auth,'priceEdit')&&type==='sale'&&price!==m4Money_(Number(p.sale_price)/factor))mabeeatiFail_('FORBIDDEN','الموظف يبيع بسعر البيع المعتمد. حدّث قائمة المواد.');const baseNet=m4Money_(net*factor);if(type==='sale'&&!m44Can_(auth,'belowCost')&&baseNet+0.000001<m4Money_(qty*s.cost))mabeeatiFail_('FORBIDDEN','سعر البيع أقل من التكلفة المسموح بها.');const cost=type==='purchase'?baseNet/qty:s.cost,value=type==='purchase'?baseNet:(qty===s.quantity?s.value:m4Money_(qty*cost)),line=id+'-'+(index+1);total=m4Money_(total+net);baseTotal=m4Money_(baseTotal+baseNet);
   items.push({line_id:line,invoice_id:id,line_number:index+1,product_id:p.product_id,product_name_snapshot:p.name,category_name_snapshot:(cats.find(c=>c.category_id===p.category_id)||{}).name||'',quantity:qty,unit_price:price,line_discount:0,invoice_discount_share:discount.shares[index],net_total:net,unit_cost_snapshot:cost,notes:''});
   moves.push({movement_id:'M-'+line,product_id:p.product_id,location_id:'MAIN',movement_type:type,source_id:id,source_line_id:line,movement_date:now,quantity_delta:type==='purchase'?qty:-qty,inventory_value_delta:type==='purchase'?value:-value,unit_cost:cost,condition:'saleable',status:'posted',created_by:uid,created_at:now,request_id:rid});
  });
  const paid=m4Money_(m4Number_(d.paid,0,total));if(paymentType==='cash'&&paid!==total)mabeeatiFail_('VALIDATION','الفاتورة النقدية تُسدّد بالكامل.');if(paymentType==='credit'&&(!contact||paid>=total))mabeeatiFail_('VALIDATION','الفاتورة الآجلة تحتاج حساباً ومبلغاً متبقياً.');if(!contact&&paid!==total)mabeeatiFail_('VALIDATION','البيع الآجل يحتاج اختيار زبون.');const count=m4Rows_(ss,'Invoices').filter(i=>i.invoice_type===type).length+1,number=(type==='purchase'?'PUR-':'SAL-')+String(count).padStart(5,'0');
  const inv={invoice_id:id,invoice_number:number,invoice_type:type,invoice_date:now,contact_id:contact?contact.contact_id:'',original_invoice_id:'',supplier_reference:m4Text_(d.reference,80,false),status:'preparing',currency:docCurrency,subtotal:discount.subtotal,discount_total:discount.amount,total:total,notes:m4Text_(d.notes,300,false),shop_snapshot_json:JSON.stringify(Object.assign({},shop,{contact_name:contact?contact.name:'بيع نقدي',accounting:{version:5,base_currency:shop.currency,exchange_rate:foreign?exchangeRate:null,conversion_factor:factor,payment_type:paymentType,base_total:baseTotal}})),created_by:uid,created_at:now,posted_at:now,updated_at:now,version:1,request_id:rid};
  row('Invoices','invoice_id',inv);items.forEach(x=>row('InvoiceItems','line_id',x));moves.forEach(x=>row('StockMovements','movement_id',x));
  if(paid>0)row('Payments','payment_id',{payment_id:'PAY-'+rid,payment_number:'PAY-'+number,payment_date:now,direction:type==='purchase'?'out':'in',contact_id:contact?contact.contact_id:'',invoice_id:id,amount:paid,currency:docCurrency,method:'cash',status:'posted',notes:'دفعة الفاتورة',created_by:uid,created_at:now,request_id:rid});
  if(contact)row('AccountMovements','entry_id',{entry_id:'A-'+rid,contact_id:contact.contact_id,ledger_type:type==='purchase'?'payable':'receivable',entry_date:now,source_type:type,source_id:id,amount_delta:m4Money_(total-paid),currency:docCurrency,status:'posted',notes:'صافي الفاتورة بعد دفعتها',created_by:uid,created_at:now,request_id:rid});
  plan.commit={table:'Invoices',key:'invoice_id',value:Object.assign({},inv,{status:'posted'})};plan.result.invoiceId=id;plan.result.number=number;
 }
 else mabeeatiFail_('INVALID','العملية غير متاحة.');
 row('AuditLog','event_id',{event_id:'E-'+rid,event_date:now,user_id:uid,action:action,entity_type:'v4',entity_id:plan.result.id||plan.result.invoiceId||'settings',details_json:'{}',request_id:rid});return plan;
}
function m4Apply_(ss,req){if(['v4:accounts.import','v4:accounts.reset'].includes(req.action))return m30ApplyBatch_(ss,req);if(req.action==='v4:invoice.reset')return m14ApplyReset_(ss,req);const plan=JSON.parse(req.result_json);if(plan.commit){const current=m31MatchingRows_(ss,plan.commit.table,plan.commit.key,plan.commit.value[plan.commit.key])[0];if(current&&current.status==='posted'){req.status='done';req.updated_at=new Date().toISOString();m4Put_(ss,'Requests',req,'request_id');return plan.result;}}
 for(let i=0;i<plan.rows.length;){const first=plan.rows[i],values=[first.value];let j=i+1;while(j<plan.rows.length&&plan.rows[j].table===first.table&&plan.rows[j].key===first.key){values.push(plan.rows[j].value);j++;}m34PutMany_(ss,first.table,values,first.key);i=j;}SpreadsheetApp.flush();if(plan.commit){m4Put_(ss,plan.commit.table,plan.commit.value,plan.commit.key);SpreadsheetApp.flush();}req.status='done';req.updated_at=new Date().toISOString();m4Put_(ss,'Requests',req,'request_id');if(m34Context_&&plan.commit?.table==='Invoices')m34Context_.m77AppliedInvoice=plan.commit.value.invoice_id;return plan.result;
}
function m4Mutation_(ss,auth,action,d){const rid=String(d.requestId||'');if(!/^[a-f0-9]{32}$/.test(rid))mabeeatiFail_('VALIDATION','معرّف الحفظ غير صالح.');const requests=m34RequestMeta_(ss),oldMeta=requests.find(r=>r.request_id===rid),old=oldMeta?m31MatchingRows_(ss,'Requests','request_id',rid)[0]:null,hash=mabeeatiHmac_('v4:'+action+':'+JSON.stringify(d));if(old){if(old.user_id!==auth.user.user_id||old.action!=='v4:'+action||old.payload_hash!==hash)mabeeatiFail_('CONFLICT','تغير محتوى طلب سابق. حدّث الصفحة بعد استكماله.');const result=old.status==='done'?JSON.parse(old.result_json).result:m4Apply_(ss,old);return ['voucher.post','voucher.reverse'].includes(action)?m33ReplayVoucher_(ss,result):result;}
 if(requests.some(r=>String(r.action).indexOf('v4:')===0&&r.status==='pending'))mabeeatiFail_('PENDING','توجد عملية لم يكتمل حفظها. على المدير استكمالها من الصفحة الرئيسية أولاً.');const ctx=m34Context_;if(ctx)ctx.m77Planning=['invoice.post','invoice.smartReturn'].includes(action);const plan=m4Plan_(ss,auth,action,d,rid,requests),json=JSON.stringify(plan);if(ctx)ctx.m77Planning=false;if(json.length>45000)mabeeatiFail_('VALIDATION','الفاتورة طويلة؛ قلّل عدد الأسطر أو طول النصوص.');const now=new Date().toISOString(),req={request_id:rid,user_id:auth.user.user_id,action:'v4:'+action,payload_hash:hash,status:'pending',result_json:json,created_at:now,updated_at:now};m4Put_(ss,'Requests',req,'request_id');SpreadsheetApp.flush();const result=m4Apply_(ss,req);if(ctx&&ctx.m77AppliedInvoice===result.invoiceId&&['invoice.post','invoice.smartReturn'].includes(action)&&plan.commit?.value?.invoice_id===result.invoiceId)m77RememberCommit_(ctx,plan,result.invoiceId);return result;}
function m4Dispatch_(ss,auth,action,d){if(action==='invoice.resetPreview'||action==='invoice.reset')return m14Reset_(ss,auth,action,d);if(action==='app.bootstrap')return m4Bootstrap_(ss,auth);if(action==='invoice.get')return m4GetInvoice_(ss,auth,d.id);if(action==='operation.resume'){if(auth.user.role_id!=='admin')mabeeatiFail_('FORBIDDEN','للمدير فقط.');const req=m4Rows_(ss,'Requests').find(r=>r.request_id===d.requestId&&String(r.action).indexOf('v4:')===0&&r.status==='pending');if(!req)mabeeatiFail_('NOT_FOUND','لا توجد عملية معلقة. حدّث الصفحة.');if(['v4:invoice.reset','v4:accounts.import','v4:accounts.reset','v4:cash.opening'].includes(req.action)&&!m14Owner_(auth))mabeeatiFail_('FORBIDDEN','للمالك فقط.');return m4Apply_(ss,req);}
 if(action==='stock.history'){const product=m31MatchingRows_(ss,'Products','product_id',d.id)[0];if(!product)mabeeatiFail_('NOT_FOUND','المادة غير موجودة.');m44Require_(auth,'productHistory');const ids=Object.create(null);m53AdjustmentSources_(ss).forEach(id=>ids[id]='تسوية مخزون');m4Rows_(ss,'Invoices').filter(i=>i.status==='posted').forEach(i=>ids[i.invoice_id]=i.invoice_number);return {ok:true,movements:m31MatchingRows_(ss,'StockMovements','product_id',d.id).filter(m=>m.status==='posted'&&(ids[m.source_id]||m36IsOpening_(m))).map(m=>({date:String(m.movement_date),number:m36IsOpening_(m)?'رصيد افتتاحي تجريبي':ids[m.source_id],quantity:Number(m.quantity_delta),value:m44Can_(auth,'cost')?Number(m.inventory_value_delta):null}))};}
 if(action==='reports.summary'){m44Require_(auth,'reports');const posted=m4Rows_(ss,'Invoices').filter(i=>i.status==='posted'),sales=posted.filter(i=>['sale','sale_return'].includes(i.invoice_type)),ids=sales.map(i=>i.invoice_id),cost=-m4Rows_(ss,'StockMovements').filter(m=>m.status==='posted'&&ids.indexOf(m.source_id)>=0).reduce((n,m)=>n+Number(m.inventory_value_delta),0),revenue=sales.reduce((n,i)=>n+(i.invoice_type==='sale'?1:-1)*m5Financial_(i).baseTotal,0),stock=m4Stock_(ss),balances=m30Balances_(ss);const expenses=m48Expenses_(ss).reduce((n,e)=>n+Number(e.amount),0);return {ok:true,revenue:m4Money_(revenue),expenses:m44Can_(auth,'profit')?m4Money_(expenses):null,netProfit:m44Can_(auth,'profit')?m4Money_(revenue-cost-expenses):null,cost:m44Can_(auth,'profit')?m4Money_(cost):null,grossProfit:m44Can_(auth,'profit')?m4Money_(revenue-cost):null,stockValue:m44Can_(auth,'stockValue')?m4Money_(Object.keys(stock).reduce((n,k)=>n+stock[k].value,0)):null,balances:balances.filter(b=>m44BalanceId_(ss,auth,b.contactId))};}
 return m4Mutation_(ss,auth,action,d);
}

function m5Financial_(invoice){const shop=JSON.parse(invoice.shop_snapshot_json||'{}'),a=shop.accounting||{};return {baseCurrency:a.base_currency||invoice.currency,exchangeRate:a.exchange_rate||null,paymentType:a.payment_type||'legacy',baseTotal:a.version===5?Number(a.base_total):Number(invoice.total)};}


/* Catalogue import from ImportCategories and ImportProducts. Run previewAssalImport first, then importAssalCatalog from editor.
   Adds rows only, stable IDs, batch writes, preserves manual edits. No stock / contacts / invoices. */
/* V32 — private Google Sheets source tables, never embedded in the app or script. */
function m32ReadSource_(ss,name,columns,required){
  const sh=ss.getSheetByName(name);
  if(!sh){if(!required)return [];mabeeatiFail_('NOT_READY','ورقة '+name+' غير موجودة. أضفها إلى ملف Google Sheets الخاص بالنظام أولاً.');}
  mabeeatiCheckHeaders_(sh,columns);
  const n=sh.getLastRow()-1;if(n<=0)return [];
  const range=sh.getRange(2,1,n,columns.length),values=range.getValues();
  if(required&&range.getFormulas().some(r=>r.some(Boolean)))mabeeatiFail_('VALIDATION','ورقة '+name+' يجب أن تحتوي على قيم ثابتة فقط دون معادلات.');
  return values.filter(r=>r.some(v=>v!==''&&v!==null));
}
function m32Text_(v,max,required){return m4Text_(v,max,required);}
function m32Id_(v){const id=m32Text_(v,100,true);if(!/^[A-Za-z0-9_-]+$/.test(id)||['__proto__','constructor','prototype'].includes(id))mabeeatiFail_('VALIDATION','معرف مصدر غير صالح: '+id);return id;}
function m32Unique_(seen,key,label){if(seen.has(key))mabeeatiFail_('CONFLICT','قيمة مكررة في المصدر: '+label);seen.add(key);}
function mabAssalModelMap_(ss){
  if(m34Context_?.m73Models)return m34Context_.m73Models;
  const out=Object.create(null),seen=new Set();
  // Model lookup is optional for installations without an imported catalogue.
  for(const [rawId,rawModel] of m32ReadSource_(ss,'ProductModels',['product_id','model'],false)){
    const id=m32Id_(rawId),model=m32Text_(rawModel,500,false);m32Unique_(seen,id,id);if(model)out[id]=model;
  }
  if(m34Context_)m34Context_.m73Models=out;
  return out;
}
function mabAssalSource_(ss){
  const ids=new Set(),productIds=new Set(),skus=new Set();
  const cats=m32ReadSource_(ss,'ImportCategories',['category_id','name'],true).map(([a,b])=>{const id=m32Id_(a),name=m32Text_(b,200,true);m32Unique_(ids,id,id);return [id,name];});
  const rows=m32ReadSource_(ss,'ImportProducts',['product_id','sku','name','category_id','sale_price'],true).map(([a,b,c,d,e])=>{const id=m32Id_(a),sku=m32Text_(b,100,true),name=m32Text_(c,500,true),cat=m32Id_(d);m32Unique_(productIds,id,id);m32Unique_(skus,sku,sku);if(!ids.has(cat))mabeeatiFail_('VALIDATION','صنف غير موجود في المصدر: '+cat);const price=e===''||e===null?null:m4Number_(e,0.01,1e9);return [id,sku,name,cat,price];});
  return [cats,rows];
}
function previewAssalImport(){return mabAssalImport_(false);}
function importAssalCatalogV73Base_(){return mabAssalImport_(true);}
function mabAssalImport_(write){
  const ss=mabeeatiEditorBook_();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw new Error('توجد عملية جارية؛ أعد المحاولة.');
  try{
  m51Guard_();
    const defs=mabeeatiSchema_(),cs=ss.getSheetByName('Categories'),ps=ss.getSheetByName('Products');
    if(!cs||!ps)throw new Error('جداول المواد والأصناف غير موجودة.');
    ['Categories','Products','Requests','Settings'].forEach(n=>{const sh=ss.getSheetByName(n);if(!sh)throw new Error('جدول غير موجود: '+n);mabeeatiCheckHeaders_(sh,defs.find(d=>d.name===n).columns);});
    if(m53AdjustmentSources_(ss).size)throw Error('لا يمكن تعبئة مخزون تجريبي بعد اعتماد الجرد الحقيقي.');
  if(m4Settings_(ss).currency!=='IQD')throw new Error('اضبط عملة المحل على الدينار العراقي IQD من إعدادات مبيعاتي أولاً. لم تُعدّل أي بيانات.');
    if(m4Rows_(ss,'Requests').some(r=>String(r.action).indexOf('v4:')===0&&r.status==='pending'))throw new Error('استكمل عملية الحفظ المعلقة قبل الاستيراد.');
    const [sourceCats,sourceRows]=mabAssalSource_(ss);
    if(!sourceCats.length||!sourceRows.length)throw new Error('أوراق مصدر المواد أو الأصناف فارغة.');
    const now=new Date().toISOString(),norm=v=>String(v||'').trim().toLowerCase(), existingCats=mabeeatiRows_(cs),existingProducts=mabeeatiRows_(ps), catIds=new Map(),catNames=new Map(), productIds=new Map(),skus=new Map(),manualKeys=new Set(),sourceIds=new Set(sourceRows.map(r=>r[0]));
    existingCats.forEach(c=>{const id=String(c.category_id),name=norm(c.name);if(catIds.has(id))throw new Error('معرف صنف مكرر: '+id);catIds.set(id,c);if(!catNames.has(name))catNames.set(name,[]);catNames.get(name).push(c);});
    existingProducts.forEach(p=>{const id=String(p.product_id),sku=String(p.sku||'');if(productIds.has(id))throw new Error('معرف مادة مكرر: '+id);productIds.set(id,p);if(sku){if(!skus.has(sku))skus.set(sku,[]);skus.get(sku).push(p);}if(!sourceIds.has(id))manualKeys.add(String(p.category_id)+'|'+norm(p.name));});
    const mapping=new Map(),newCats=[],newRows=[], conflicts=[];let preserved=0,missing=0;
    sourceCats.forEach(([id,name])=>{const byId=catIds.get(id),byName=catNames.get(norm(name))||[];if(byId){if(byId.status!=='active')throw new Error('الصنف المستورد غير نشط: '+name);mapping.set(id,String(byId.category_id));}else if(byName.length===1&&byName[0].status==='active'){mapping.set(id,String(byName[0].category_id));}else if(byName.length){throw new Error('صنف موجود مكرر أو غير نشط: '+name);}else{mapping.set(id,id);newCats.push([id,name,'active',now,now]);}});
    sourceRows.forEach(([id,sku,name,cat,price])=>{
      if(!mapping.has(cat)||!name||/^\s*=/.test(name)||!(price===null||(typeof price==='number'&&price>0&&price<=1e9)))throw new Error('سطر مصدر غير صالح: '+id);
      const old=productIds.get(id),sameSku=skus.get(sku)||[];
      if(old){if(sameSku.some(p=>String(p.product_id)!==id)){conflicts.push(sku);return;}preserved++;return;}
      if(sameSku.length||manualKeys.has(mapping.get(cat)+'|'+norm(name))){conflicts.push(sku+' '+name);return;}
      if(price===null)missing++;
      newRows.push([id,sku,'',name,mapping.get(cat),'قطعة',price===null?'':price,0,'active',now,now,1]);
    });
    if(conflicts.length)throw new Error('توجد '+conflicts.length+' مادة تتعارض مع مواد سابقة. لم يتم الاستيراد. أمثلة: '+conflicts.slice(0,6).join(' | '));
    const result={mode:write?'import':'preview',sourceProducts:sourceRows.length,newCategories:newCats.length,newProducts:newRows.length,alreadyPresent:preserved,missingPriceNew:missing};
    if(write){
      mabAssalAppend_(cs,newCats);SpreadsheetApp.flush();
      mabAssalAppend_(ps,newRows);SpreadsheetApp.flush();
      const actual=new Set(mabeeatiRows_(ps).map(p=>String(p.product_id)));if(sourceRows.some(r=>!actual.has(r[0])))throw new Error('لم يكتمل التأكيد. أعد تشغيل importAssalCatalog لاستكمال الباقي دون تكرار.');
    }
    const message=(write?'تم تأكيد الاستيراد':'فحص فقط — لم تُحفظ بيانات')+' | مواد جديدة: '+newRows.length+' | موجودة مسبقاً: '+preserved+' | أصناف جديدة: '+newCats.length+' | أسعار غير محددة (جديدة): '+missing;
    console.log(message);ss.toast(message,'Mabeeati',10);return result;
  }finally{lock.releaseLock();}
}
function mabAssalAppend_(sheet,rows){if(!rows.length)return;const start=sheet.getLastRow()+1,end=start+rows.length-1;if(end>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),end-sheet.getMaxRows());for(let i=0;i<rows.length;i+=1500){const batch=rows.slice(i,i+1500);sheet.getRange(start+i,1,batch.length,batch[0].length).setValues(batch);}}


/* V14: owner-only invoice reset, recoverable and serialized by existing API lock. */
function m14Owner_(auth){const owner=PropertiesService.getScriptProperties().getProperty('MAB_ADMIN_INITIALIZED');return !!owner&&auth.user.role_id==='admin'&&String(auth.user.user_id)===String(owner);}
function m14InvoiceSnapshot_(ss){const rows=m4Rows_(ss,'Invoices').filter(i=>i.status==='posted');return {count:rows.length,sales:rows.filter(i=>i.invoice_type==='sale').length,purchases:rows.filter(i=>i.invoice_type==='purchase').length,fingerprint:mabeeatiHash_(JSON.stringify(rows.map(i=>String(i.invoice_id)).sort()))};}
function m14Reset_(ss,auth,action,d){
 if(m53AdjustmentSources_(ss).size||m53CashOpenings_(ss).size)mabeeatiFail_('DEPENDENCY','لا يمكن تصفير الفواتير بعد اعتماد الجرد أو تهيئة الصندوق.');
 if(!m14Owner_(auth))mabeeatiFail_('FORBIDDEN','تصفير الفواتير متاح لحساب المالك الأصلي فقط.');
 if(m4Rows_(ss,'Invoices').some(i=>i.status==='posted'&&['sale_return','purchase_return'].includes(i.invoice_type)))mabeeatiFail_('DEPENDENCY','يوجد مرتجع مرتبط بسجل الفواتير؛ التصفير غير متاح.');
 // Local variant: independent opening movements remain visible when invoices are archived.
 const requests=m4Rows_(ss,'Requests');
 if(m30Entries_(ss).some(x=>['opening','balance_reset','voucher_in','voucher_out','voucher_reverse'].includes(x.type)))mabeeatiFail_('VALIDATION','تصفير سجل الفواتير غير متاح بعد إضافة أرصدة افتتاحية أو سندات أو تسويات، لحماية كشف الحساب.');
 if(action==='invoice.resetPreview'){if(requests.some(r=>String(r.action).indexOf('v4:')===0&&r.status==='pending'))mabeeatiFail_('PENDING','استكمل العملية المعلقة أولاً.');return Object.assign({ok:true},m14InvoiceSnapshot_(ss));}
 const rid=String(d.requestId||'');if(!/^[a-f0-9]{32}$/.test(rid)||d.confirm!=='تصفير')mabeeatiFail_('VALIDATION','اكتب تصفير للتأكيد.');
 const hash=mabeeatiHmac_('v4:invoice.reset:'+JSON.stringify(d)),old=requests.find(r=>r.request_id===rid);
 if(old){if(old.user_id!==auth.user.user_id||old.action!=='v4:invoice.reset'||old.payload_hash!==hash)mabeeatiFail_('CONFLICT','طلب غير مطابق.');return old.status==='done'?JSON.parse(old.result_json).result:m14ApplyReset_(ss,old);}
 if(requests.some(r=>String(r.action).indexOf('v4:')===0&&r.status==='pending'))mabeeatiFail_('PENDING','استكمل العملية المعلقة أولاً.');
 const snap=m14InvoiceSnapshot_(ss);if(snap.fingerprint!==d.fingerprint)mabeeatiFail_('CONFLICT','تغيرت الفواتير منذ التأكيد. أعد فتح نافذة التصفير.');
 if(!snap.count)return {ok:true,count:0};
 const now=new Date().toISOString(),req={request_id:rid,user_id:auth.user.user_id,action:'v4:invoice.reset',payload_hash:hash,status:'pending',result_json:JSON.stringify({result:{ok:true,count:snap.count},fingerprint:snap.fingerprint}),created_at:now,updated_at:now};
 m4Put_(ss,'Requests',req,'request_id');SpreadsheetApp.flush();return m14ApplyReset_(ss,req);
}
function m14ApplyReset_(ss,req){
 const plan=JSON.parse(req.result_json);if(req.status==='done')return plan.result;
 const sh=ss.getSheetByName('Invoices'),heads=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],col=heads.indexOf('status')+1;if(!col)throw Error('Missing invoice status');
 const snap=m14InvoiceSnapshot_(ss);if(snap.count&&snap.fingerprint!==plan.fingerprint)mabeeatiFail_('CONFLICT','تغيرت الفواتير أثناء التصفير. راجع السجل قبل الاستكمال.');
 if(snap.count){const range=sh.getRange(2,col,sh.getLastRow()-1,1),values=range.getValues();range.setValues(values.map(r=>[r[0]==='posted'?'archived':r[0]]));SpreadsheetApp.flush();if(m14InvoiceSnapshot_(ss).count)throw Error('Reset not verified');}
 m4Put_(ss,'AuditLog',{event_id:'E-'+req.request_id,event_date:req.created_at,user_id:req.user_id,action:'invoice.reset',entity_type:'Invoices',entity_id:'all-posted',details_json:JSON.stringify({archived:plan.result.count}),request_id:req.request_id},'event_id');
 req.status='done';req.updated_at=new Date().toISOString();m4Put_(ss,'Requests',req,'request_id');SpreadsheetApp.flush();return plan.result;
}

/* V30 — signed account ledger; existing payable rows retain their historical unsigned storage. */
// V31 read-only helpers. Keep the existing authorization and script lock.
// For sparse matches in large sheets, scan only the key column, then read matching row blocks.
function m31MatchingRows_(ss,name,key,value){
 if(m34Context_?.rows.has(name))return m4Rows_(ss,name).filter(x=>x[key]===value);
 const sh=ss.getSheetByName(name);if(!sh)mabeeatiFail_('NOT_READY','جدول '+name+' غير موجود.');
 const ix=m34Context_?.keys.get(name+'|'+key);if(ix){const matches=ix.map.get(value)||[],groups=[];for(const row of matches){const g=groups[groups.length-1];if(g&&g[0]+g[1]===row)g[1]++;else groups.push([row,1]);}const result=[];for(const g of groups)sh.getRange(g[0],1,g[1],ix.heads.length).getValues().forEach((v,i)=>{const x={_row:g[0]+i};ix.heads.forEach((k,j)=>x[k]=v[j]);if(x[key]===value)result.push(x);});return result;}
 const last=sh.getLastRow();if(last<2)return [];if(last<=500||(m34Context_?.m71ReadOnly&&last<=2000&&last*sh.getLastColumn()<=60000))return m4Rows_(ss,name).filter(x=>x[key]===value);
 const cols=sh.getLastColumn(),heads=sh.getRange(1,1,1,cols).getValues()[0],index=heads.indexOf(key);
 if(index<0)return m4Rows_(ss,name).filter(x=>x[key]===value);
 const keys=sh.getRange(2,index+1,last-1,1).getValues(),groups=[];let count=0;
 for(let i=0;i<keys.length;i++){if(keys[i][0]!==value)continue;count++;const row=i+2,g=groups[groups.length-1];if(g&&g[0]+g[1]===row)g[1]++;else groups.push([row,1]);}
 if(!count)return [];
 if(groups.length>8||count>(last-1)*0.35)return m4Rows_(ss,name).filter(x=>x[key]===value);
 const rows=[];groups.forEach(g=>sh.getRange(g[0],1,g[1],cols).getValues().forEach((v,i)=>{const x={_row:g[0]+i};heads.forEach((h,j)=>x[h]=v[j]);if(x[key]===value)rows.push(x);}));return rows;
}
function m30Entries_(ss,contactId){
 // Global balance/mutation path retains its original calculations and visibility rules.
 if(contactId!==undefined){
  const rows=m31MatchingRows_(ss,'AccountMovements','contact_id',contactId).filter(x=>x.status==='posted');
  if(!rows.length)return [];
  // The established server IDs are I-<request>, V-<request>, or a bare request ID for opening/reset.
  // Unknown/legacy source IDs conservatively use the original full join.
  const valid=rows.every(x=>((x.source_type==='sale'||x.source_type==='purchase')&&/^I-[a-f0-9]{32}$/.test(String(x.source_id)))||(['voucher_in','voucher_out','voucher_reverse'].includes(x.source_type)&&/^V-[a-f0-9]{32}$/.test(String(x.source_id)))||(['opening','balance_reset'].includes(x.source_type)&&/^[a-f0-9]{32}$/.test(String(x.source_id))));
  if(valid){
   const ids=new Set(rows.map(x=>x.source_id)),special=['opening','balance_reset','voucher_in','voucher_out','voucher_reverse'];
   const inv=new Map(rows.some(x=>String(x.source_id).startsWith('I-'))?m4Rows_(ss,'Invoices').filter(x=>x.status==='posted'&&ids.has(x.invoice_id)).map(x=>[x.invoice_id,x.invoice_number]):[]);
   const done=new Set(rows.some(x=>special.includes(x.source_type))?m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id):[]);
   const pay=new Map(rows.some(x=>String(x.source_id).startsWith('V-'))?m4Rows_(ss,'Payments').filter(x=>x.status==='posted'&&!x.invoice_id&&done.has(x.request_id)&&ids.has(x.payment_id)).map(x=>[x.payment_id,x.payment_number]):[]);
   return rows.filter(x=>inv.has(x.source_id)||(special.includes(x.source_type)&&done.has(x.request_id))).map(x=>({id:x.entry_id,contactId:x.contact_id,currency:x.currency,date:String(x.entry_date),type:x.source_type,number:inv.get(x.source_id)||pay.get(x.source_id)||'',notes:x.notes||'',amount:m4Money_(Number(x.amount_delta)*(x.ledger_type==='payable'?-1:1))}));
  }
  return m30Entries_(ss).filter(x=>x.contactId===contactId);
 }

 const inv=new Map(m4Rows_(ss,'Invoices').filter(x=>x.status==='posted').map(x=>[x.invoice_id,x.invoice_number]));
 const done=new Set(m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id));
 const pay=new Map(m4Rows_(ss,'Payments').filter(x=>x.status==='posted'&&!x.invoice_id&&done.has(x.request_id)).map(x=>[x.payment_id,x.payment_number]));
 return m4Rows_(ss,'AccountMovements').filter(x=>x.status==='posted'&&(inv.has(x.source_id)||(['opening','balance_reset','voucher_in','voucher_out','voucher_reverse'].includes(x.source_type)&&done.has(x.request_id)))).map(x=>({id:x.entry_id,contactId:x.contact_id,currency:x.currency,date:String(x.entry_date),type:x.source_type,number:inv.get(x.source_id)||pay.get(x.source_id)||'',notes:x.notes||'',amount:m4Money_(Number(x.amount_delta)*(x.ledger_type==='payable'?-1:1))}));
}
function m77BalanceSource_(ss){const map=new Map();m30Entries_(ss).forEach(x=>{const key=x.contactId+'|'+x.currency;const b=map.get(key)||{contactId:x.contactId,currency:x.currency,amount:0};b.amount=m4Money_(b.amount+x.amount);map.set(key,b);});return [...map.values()].filter(b=>b.amount!==0).map(b=>Object.assign(b,{type:b.amount>0?'receivable':'payable'}));}
function m30Balances_(ss){return m34Context_?.m71ReadOnly?m77ReadAggregate_('balances',()=>m77BalanceSource_(ss)):m77BalanceSource_(ss);}
function m30Admin_(auth){if(auth.user.role_id!=='admin')mabeeatiFail_('FORBIDDEN','للمدير فقط.');}
function m30Owner_(auth){if(!m14Owner_(auth))mabeeatiFail_('FORBIDDEN','للمالك فقط.');}
function m30Contact_(ss,id){const c=m31MatchingRows_(ss,'Contacts','contact_id',id).find(x=>x.status==='active');if(!c)mabeeatiFail_('NOT_FOUND','الحساب غير موجود.');return c;}
function m30Amount_(ss,id,cur){return (m30Balances_(ss).find(x=>x.contactId===id&&x.currency===cur)||{amount:0}).amount;}
function m30Vouchers_(ss){const done=new Set(m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id));return m4Rows_(ss,'Payments').filter(p=>p.status==='posted'&&!p.invoice_id&&/^(REC|DIS)-/.test(p.payment_number)&&done.has(p.request_id));}
function m30PublicVoucher_(ss,p){const meta=JSON.parse(p.method||'{}');return {id:p.payment_id,number:p.payment_number,date:String(p.payment_date),direction:p.direction,contactId:p.contact_id,contact:meta.contact,amount:Number(p.amount),currency:p.currency,notes:p.notes,previous:meta.previous,balance:meta.balance,shop:meta.shop,actor:meta.actor,reversalOf:p.reversal_of||''};}
function m30Plan_(ss,auth,action,d,rid,requests){m44Gate_(ss,auth,action,d);const now=new Date().toISOString(),uid=auth.user.user_id,plan={rows:[],result:{ok:true}};const row=(table,key,value)=>plan.rows.push({table,key,value});
 if(action==='product.archive'||action==='product.restore'){
  const p=m31MatchingRows_(ss,'Products','product_id',d.id)[0];if(!p||Number(p.version)!==Number(d.version))mabeeatiFail_('CONFLICT','المادة تغيرت؛ حدّث البيانات.');
  if(action==='product.archive'&&p.status!=='active'||action==='product.restore'&&p.status!=='archived')mabeeatiFail_('CONFLICT','حالة المادة تغيرت.');
  if(action==='product.archive'&&Math.abs((m4Stock_(ss,[p.product_id])[p.product_id]||{quantity:0}).quantity)>0.000001)mabeeatiFail_('STOCK','لا يمكن حذف مادة لها رصيد مخزون. صفِّ رصيدها أولاً.');
  row('Products','product_id',Object.assign({},p,{status:action==='product.archive'?'archived':'active',version:Number(p.version)+1,updated_at:now}));plan.result.id=p.product_id;
 }else if(action==='voucher.reverse'){
  // V18: logical deletion, atomically void the standalone payment and its exact ledger entry.
  const payments=m4Rows_(ss,'Payments'),done=new Set((requests||m4Rows_(ss,'Requests')).filter(x=>x.status==='done').map(x=>x.request_id));
  const original=payments.find(p=>p.payment_id===d.id&&p.status==='posted'&&!p.invoice_id&&/^(REC|DIS)-/.test(p.payment_number)&&done.has(p.request_id));
  if(!original||original.reversal_of||payments.some(p=>p.reversal_of===original.payment_id&&p.status==='posted'&&done.has(p.request_id)))mabeeatiFail_('CONFLICT','السند غير متاح للحذف أو حُذف سابقاً.');
  const amount=Number(original.amount),delta=original.direction==='in'?-amount:amount;
  const entries=m31MatchingRows_(ss,'AccountMovements','source_id',original.payment_id).filter(e=>e.status==='posted');
  if(!['in','out'].includes(original.direction)||!['IQD','USD'].includes(original.currency)||!(amount>0)||entries.length!==1||!m180VoucherEntry_(original,entries[0],false))mabeeatiFail_('CONFLICT','تعذر مطابقة السند مع قيده المالي؛ لم يتم الحذف.');
  const previous=m33BalanceFor_(ss,original.contact_id,original.currency,done);
  row('Payments','payment_id',Object.assign({},original,{status:'void'}));
  row('AccountMovements','entry_id',Object.assign({},entries[0],{status:'void'}));
  plan.result={ok:true,id:original.payment_id,number:original.payment_number,voucher:m30PublicVoucher_(ss,original),deleted:true,currentBalance:m4Money_(previous-delta)};
  row('AuditLog','event_id',{event_id:'E-'+rid,event_date:now,user_id:uid,action,entity_type:'v30',entity_id:original.payment_id,details_json:JSON.stringify({operation:'delete',number:original.payment_number,contactId:original.contact_id,currency:original.currency,direction:original.direction,amount,previous,balance:plan.result.currentBalance}),request_id:rid});return plan;
 }else{
  const payments=m4Rows_(ss,'Payments'),done=new Set((requests||m4Rows_(ss,'Requests')).filter(x=>x.status==='done').map(x=>x.request_id));
  const direction=d.direction,cur=d.currency,amount=m4Money_(m4Number_(d.amount,0.01,1e12)),c=m30Contact_(ss,d.contactId);
  if(!['in','out'].includes(direction)||!['IQD','USD'].includes(cur))mabeeatiFail_('VALIDATION','حدد نوع السند والعملة.');
  const prev=m33BalanceFor_(ss,c.contact_id,cur,done),delta=direction==='out'?amount:-amount,balance=m4Money_(prev+delta),id='V-'+rid,prefix=direction==='in'?'REC-':'DIS-',number=prefix+String(payments.filter(p=>String(p.payment_number).startsWith(prefix)).length+1).padStart(5,'0');
  if(Number(d.expectedBalance)!==prev)mabeeatiFail_('CONFLICT','الرصيد تغير. حدّث البيانات وأعد تأكيد السند.');
  const notes=m4Text_(d.notes,300,false);
  row('Payments','payment_id',{payment_id:id,payment_number:number,payment_date:now,direction,contact_id:c.contact_id,invoice_id:'',amount,currency:cur,method:JSON.stringify({contact:c.name,previous:prev,balance,shop:m4Settings_(ss),actor:auth.user.display_name}),status:'posted',notes,created_by:uid,created_at:now,reversal_of:'',request_id:rid});
  row('AccountMovements','entry_id',{entry_id:'A-'+rid,contact_id:c.contact_id,ledger_type:'net',entry_date:now,source_type:direction==='in'?'voucher_in':'voucher_out',source_id:id,amount_delta:delta,currency:cur,status:'posted',notes,created_by:uid,created_at:now,reversal_of:'',request_id:rid});plan.result.id=id;plan.result.number=number;plan.result.voucher=m30PublicVoucher_(ss,plan.rows.find(r=>r.table==='Payments').value);plan.result.currentBalance=balance;
 }
 row('AuditLog','event_id',{event_id:'E-'+rid,event_date:now,user_id:uid,action,entity_type:'v30',entity_id:plan.result.id,details_json:'{}',request_id:rid});return plan;
}
function m30Norm_(s){return String(s||'').normalize('NFC').trim().replace(/\s+/g,' ').toLowerCase();}
function m30ImportPlan_(ss){const existing=m4Rows_(ss,'Contacts'),all=m4Rows_(ss,'AccountMovements'),used=new Set(all.map(x=>x.contact_id)),rows=[],conflicts=[],targets=new Set();let newCount=0,existingCount=0,openingCount=0,already=0;
 for(const [id,name,type,phone,amount] of m30Source_(ss)){
  const match=existing.filter(c=>c.contact_id===id||(m30Norm_(c.name)===m30Norm_(name)&&(c.contact_type===type||c.contact_type==='both')));
  if(match.length>1||match.some(c=>c.status!=='active')){conflicts.push(name);continue;}
  const c=match[0],target=c?c.contact_id:id,entry='OPEN-'+id;if((c&&c.contact_type!==type&&c.contact_type!=='both')||targets.has(target)){conflicts.push(name);continue;}targets.add(target);if(c)existingCount++;else newCount++;
  if(all.some(x=>x.entry_id===entry)){already++;continue;}
  if(c&&used.has(target)){if(amount)conflicts.push(name);continue;}
  rows.push([target,name,type,phone,amount,entry,!c]);if(amount)openingCount++;
 }
 return {rows,summary:{newCount,existingCount,openingCount,already,conflicts},fingerprint:mabeeatiHash_(JSON.stringify(rows))};
}
function m30ResetPlan_(ss,type){if(!['customer','supplier'].includes(type))mabeeatiFail_('VALIDATION','نوع الحساب غير صالح.');const ids=new Set(m4Rows_(ss,'Contacts').filter(c=>c.status==='active'&&(c.contact_type===type||c.contact_type==='both')).map(c=>c.contact_id));const rows=m30Balances_(ss).filter(b=>ids.has(b.contactId)).map(b=>[b.contactId,b.currency,b.amount]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)));return {rows,summary:{count:new Set(rows.map(x=>x[0])).size,entries:rows.length},fingerprint:mabeeatiHash_(JSON.stringify(rows))};}
function m30Batch_(ss,auth,action,d){m30Owner_(auth);const rid=String(d.requestId||''),requests=m4Rows_(ss,'Requests');if(!/^[a-f0-9]{32}$/.test(rid)||d.confirm!==(action==='accounts.import'?'استيراد':'تصفير'))mabeeatiFail_('VALIDATION','تأكيد غير صالح.');const hash=mabeeatiHmac_('v4:'+action+':'+JSON.stringify(d)),old=requests.find(x=>x.request_id===rid);if(old){if(old.user_id!==auth.user.user_id||old.action!=='v4:'+action||old.payload_hash!==hash)mabeeatiFail_('CONFLICT','طلب غير مطابق.');return old.status==='done'?JSON.parse(old.result_json).result:m30ApplyBatch_(ss,old);}
 if(requests.some(x=>String(x.action).startsWith('v4:')&&x.status==='pending'))mabeeatiFail_('PENDING','استكمل العملية المعلقة أولاً.');if(action==='accounts.import'&&m4Settings_(ss).currency!=='IQD')mabeeatiFail_('VALIDATION','أرصدة المصدر بالدينار العراقي.');const p=action==='accounts.import'?m30ImportPlan_(ss):m30ResetPlan_(ss,d.type);if(p.fingerprint!==d.fingerprint)mabeeatiFail_('CONFLICT','تغيرت البيانات؛ أعد المعاينة.');const now=new Date().toISOString(),json=JSON.stringify({rows:p.rows,result:Object.assign({ok:true},p.summary)});if(json.length>45000)mabeeatiFail_('LIMIT','عدد الحسابات أكبر من الحد الآمن للعملية.');const req={request_id:rid,user_id:auth.user.user_id,action:'v4:'+action,payload_hash:hash,status:'pending',result_json:json,created_at:now,updated_at:now};m4Put_(ss,'Requests',req,'request_id');SpreadsheetApp.flush();return m30ApplyBatch_(ss,req);}
function m30AppendMissing_(ss,name,key,objs){const sh=ss.getSheetByName(name),heads=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],ids=new Set(m4Rows_(ss,name).map(x=>x[key]));const fresh=objs.filter(x=>!ids.has(x[key]));if(name==='Contacts'&&fresh.length){const start=sh.getLastRow()+1,end=start+fresh.length-1;if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());sh.getRange(start,heads.indexOf('phone')+1,fresh.length,1).setNumberFormat('@');}mabAssalAppend_(sh,fresh.map(x=>heads.map(h=>x[h]===undefined?'':x[h])));}
function m30ApplyBatch_(ss,req){const p=JSON.parse(req.result_json),now=req.created_at,rid=req.request_id,uid=req.user_id;if(req.status==='done')return p.result;const contacts=[],entries=[];const entry=(id,contact,currency,delta,type,notes)=>entries.push({entry_id:id,contact_id:contact,ledger_type:'net',entry_date:now,source_type:type,source_id:rid,amount_delta:delta,currency,status:'posted',notes,created_by:uid,created_at:now,request_id:rid});
 if(req.action==='v4:accounts.import'){p.rows.forEach(([id,name,type,phone,amount,eid,create])=>{if(create)contacts.push({contact_id:id,name,contact_type:type,phone,address:'',notes:'ASSAL opening import',status:'active',created_at:now,updated_at:now,version:1});if(amount)entry(eid,id,'IQD',amount,'opening','رصيد افتتاحي من ملف عسل');});m30AppendMissing_(ss,'Contacts','contact_id',contacts);}else p.rows.forEach(([id,currency,amount],i)=>entry('RESET-'+rid+'-'+i,id,currency,-amount,'balance_reset','تسوية تصفير الرصيد السابق: '+amount));
 m30AppendMissing_(ss,'AccountMovements','entry_id',entries);m4Put_(ss,'AuditLog',{event_id:'E-'+rid,event_date:now,user_id:uid,action:req.action,entity_type:'Accounts',entity_id:'batch',details_json:JSON.stringify({count:entries.length,contacts:contacts.length}),request_id:rid},'event_id');SpreadsheetApp.flush();req.status='done';req.updated_at=new Date().toISOString();m4Put_(ss,'Requests',req,'request_id');SpreadsheetApp.flush();return p.result;}
function m30Dispatch_(ss,auth,action,d){m44Gate_(ss,auth,action,d);
 if(action==='voucher.list'){const list=m30Vouchers_(ss).filter(p=>m44BalanceId_(ss,auth,p.contact_id)),reversed=new Set(list.map(x=>x.reversal_of).filter(Boolean));return {ok:true,vouchers:list.map(p=>Object.assign(m30PublicVoucher_(ss,p),{reversed:reversed.has(p.payment_id)})).reverse()};}
 if(action==='voucher.get'){const p=m30Vouchers_(ss).find(x=>x.payment_id===d.id);if(!p)mabeeatiFail_('NOT_FOUND','السند غير موجود.');if(!m44BalanceId_(ss,auth,p.contact_id))mabeeatiFail_('FORBIDDEN','الحساب غير متاح.');return {ok:true,voucher:m30PublicVoucher_(ss,p)};}
 if(action==='account.statement'){const c=m30Contact_(ss,d.id);return {ok:true,contact:c.name,entries:m30Entries_(ss,d.id),shop:m4Settings_(ss)};}
 if(action==='product.archived')return {ok:true,products:m31MatchingRows_(ss,'Products','status','archived').map(x=>({id:x.product_id,name:x.name,version:Number(x.version)}))};
 if(action==='accounts.importPreview'||action==='accounts.resetPreview'){m30Owner_(auth);if(m4Rows_(ss,'Requests').some(x=>String(x.action).startsWith('v4:')&&x.status==='pending'))mabeeatiFail_('PENDING','استكمل العملية المعلقة أولاً.');const p=action==='accounts.importPreview'?m30ImportPlan_(ss):m30ResetPlan_(ss,d.type);return Object.assign({ok:true,fingerprint:p.fingerprint},p.summary);}
 if(action==='accounts.import'||action==='accounts.reset')return m30Batch_(ss,auth,action,d);
 if(['voucher.post','voucher.reverse'].includes(action)){m33VoucherWriteMode_=true;try{return m4Mutation_(ss,auth,action,d);}finally{m33VoucherWriteMode_=false;}}
 return m4Mutation_(ss,auth,action,d);
}

function m30Source_(ss){
  const seen=new Set(),names=new Set();
  const rows=m32ReadSource_(ss,'ImportContacts',['source_id','name','contact_type','phone','opening_balance_iqd'],true);
  if(!rows.length)mabeeatiFail_('VALIDATION','ورقة ImportContacts فارغة.');
  return rows.map(([a,b,c,d,e])=>{
    const name=m32Text_(b,200,true),type=String(c).trim();
    if(!['customer','supplier','both'].includes(type))mabeeatiFail_('VALIDATION','نوع الحساب غير صالح: '+name);
    // Existing imported IDs are kept verbatim. A blank source ID on a new row is deterministic.
    const id=a===''||a===null?'IMP-'+mabeeatiHash_(type+'|'+m30Norm_(name)).slice(0,30):m32Id_(a);
    m32Unique_(seen,id,id);m32Unique_(names,type+'|'+m30Norm_(name),name);
    if(d!==''&&d!==null&&typeof d!=='string')mabeeatiFail_('VALIDATION','رقم الهاتف في ImportContacts يجب أن يكون نصاً للحفاظ على الصفر: '+name);
    const phone=m32Text_(d,50,false),amount=e===''||e===null?0:m4Money_(m4Number_(e,-1e12,1e12));
    return [id,name,type,phone,amount];
  });
}

// V33 — voucher-specific speed path, no new tables or data migration.
var m33VoucherWriteMode_=false;
function m33KeyRows_(sheet,heads,key,value){
 const idx=heads.indexOf(key),last=sheet.getLastRow();if(idx<0)mabeeatiFail_('NOT_READY','عمود المفتاح غير موجود.');if(last<2)return [];
 return sheet.getRange(2,idx+1,last-1,1).getValues().map((v,i)=>v[0]===value?{_row:i+2}:null).filter(Boolean);
}
function m33BalanceFor_(ss,id,cur,done){
 const rows=m31MatchingRows_(ss,'AccountMovements','contact_id',id).filter(x=>x.status==='posted'&&x.currency===cur);
 if(!rows.length)return 0;
 // Exactly the same visibility predicate and signed rounding as m30Balances_.
 const special=['opening','balance_reset','voucher_in','voucher_out','voucher_reverse'];
 const needed=[...new Set(rows.filter(x=>!special.includes(x.source_type)||!done.has(x.request_id)).map(x=>x.source_id))],ctx=m34Context_,previous=ctx?.m77Committed&&ctx.m77StockInput?.invoicePosted,inv=previous?new Set(needed.filter(id=>previous.has(id)||id===ctx.m77Committed.id)):new Set(needed.length?m40RowsFor_(ss,'Invoices','invoice_id',needed).filter(x=>x.status==='posted').map(x=>x.invoice_id):[]);
 return rows.reduce((n,x)=>inv.has(x.source_id)||(special.includes(x.source_type)&&done.has(x.request_id))?m4Money_(n+m4Money_(Number(x.amount_delta)*(x.ledger_type==='payable'?-1:1))):n,0);
}
function m33ReplayVoucher_(ss,result){
 // Older saved requests did not contain the document. Read it only on replay.
 const v=result.voucher||m30PublicVoucher_(ss,m30Vouchers_(ss).find(p=>p.payment_id===result.id));
 const done=new Set(m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id));
 const payment=m31MatchingRows_(ss,'Payments','payment_id',v.id)[0];return Object.assign({},result,{voucher:v,deleted:!!result.deleted||payment?.status==='void',currentBalance:m33BalanceFor_(ss,v.contactId,v.currency,done)});
}

// V34: temporary per-RPC indexes and confirmed entity deltas. No persistent cache, schema or data changes.
var m34Context_=null;
var m34FastActions_=['app.bootstrap','category.save','product.save','contact.save','settings.save','invoice.post','invoice.get','stock.history','reports.summary','voucher.list','voucher.get','voucher.post','voucher.reverse','account.statement','product.archive','product.restore','product.archived'];
function m34RequestMeta_(ss){
 const ctx=m34Context_;if(ctx?.meta)return ctx.meta.map(x=>Object.assign({},x));
 const sh=ss.getSheetByName('Requests'),last=sh.getLastRow();if(last<2)return [];const values=sh.getRange(1,1,last,5).getValues(),heads=values[0],expected=['request_id','user_id','action','payload_hash','status'];
 if(expected.some((k,i)=>heads[i]!==k))return m4Rows_(ss,'Requests');
 const rows=values.slice(1).map((v,i)=>{const r={_row:i+2};heads.forEach((k,j)=>r[k]=v[j]);return r;});if(ctx)ctx.meta=rows;return rows.map(x=>Object.assign({},x));
}
function m34Product_(ss,p,stock,models,admin){const x=stock[p.product_id]||{quantity:0,value:0,cost:0},r={id:p.product_id,name:p.name,sku:String(p.sku||''),barcode:String(p.barcode||''),categoryId:p.category_id,unit:p.unit,salePrice:Number(p.sale_price),assalPriceMissing:String(p.product_id).indexOf('assal-')===0&&!(Number(p.sale_price)>0),model:models[p.product_id]||'',minimum:Number(p.minimum_stock),quantity:x.quantity,version:Number(p.version)};if(admin){r.cost=x.cost;r.value=x.value;}return r;}
function m34Delta_(ss,auth,a,d,r){
 const admin=auth.user.role_id==='admin',delta={};
 if(a==='category.save'){const c=m31MatchingRows_(ss,'Categories','category_id',r.id)[0];if(!c||c.status!=='active')return null;delta.category={id:c.category_id,name:c.name};}
 else if(a==='contact.save'){const c=m31MatchingRows_(ss,'Contacts','contact_id',r.id)[0];if(!c||c.status!=='active')return null;delta.contact={id:c.contact_id,name:c.name,type:c.contact_type,phone:String(c.phone||''),address:c.address,version:Number(c.version)};}
 else if(a==='settings.save')delta.settings=m4Settings_(ss);
 else if(a==='product.save'||a==='product.restore'||a==='product.archive'){const p=m31MatchingRows_(ss,'Products','product_id',r.id)[0];if(!p)return null;if(p.status!=='active')delta.removedProduct=r.id;else delta.products=[m44ProductDelta_(auth,m34Product_(ss,p,m4Stock_(ss,[p.product_id]),mabAssalModelMap_(ss),m44Can_(auth,'cost')))];}
 else if(a==='invoice.post'){
  const i=m31MatchingRows_(ss,'Invoices','invoice_id',r.invoiceId).find(x=>x.status==='posted');if(!i)return null;
  const document=m4GetInvoice_(ss,auth,r.invoiceId,i).invoice,financial=m5Financial_(i),ids=new Set([...document.items.map(x=>x.productId),...(r.affectedProducts||[])]),stock=m34Context_?.m42EditStock?.invoiceId===r.invoiceId?m34Context_.m42EditStock.stock:m4Stock_(ss,[...ids]),models=mabAssalModelMap_(ss);
  // Only touched products. Do not leak costs to a sales account.
  delta.products=[];delta.removedProducts=[];const source=new Map(m34InvoiceProducts_(ss,[...ids]).map(p=>[p.product_id,p]));for(const id of ids){const p=source.get(id);if(p?.status==='active')delta.products.push(m44ProductDelta_(auth,m34Product_(ss,p,stock,models,m44Can_(auth,'cost'))));else delta.removedProducts.push(id);}
  delta.invoice={id:i.invoice_id,number:i.invoice_number,type:i.invoice_type,date:String(i.invoice_date),contactId:i.contact_id,total:Number(i.total),currency:i.currency,baseTotal:financial.baseTotal,paymentType:financial.paymentType,paid:document.paid};delta.document=document;
  if(i.contact_id&&m44BalanceId_(ss,auth,i.contact_id)){const done=new Set(m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id));delta.balance={contactId:i.contact_id,currency:i.currency,amount:m33BalanceFor_(ss,i.contact_id,i.currency,done)};}
  delta.clearPending=true;if(r.originalId)delta.removedInvoice=r.originalId;
 }else return null;
 return delta;
}
var m34OriginalMutation_=m4Mutation_;
m4Mutation_=function(ss,auth,action,d){const r=m34OriginalMutation_(ss,auth,action,d);if(['category.save','contact.save','settings.save','product.save','product.archive','product.restore','invoice.post'].includes(action)){try{const delta=m34Delta_(ss,auth,action,d,r);if(delta)r.delta=delta;}catch(_){/* The write is already committed; client falls back to an explicit refresh. */}}return r;};

function m34InvoiceProducts_(ss,ids){
 const wanted=new Set(ids),ctx=m34Context_,cacheKey=JSON.stringify([...wanted].sort());if(ctx?.invoiceProducts){const covered=new Set(JSON.parse(ctx.invoiceProducts.key));if([...wanted].every(x=>covered.has(x)))return ctx.invoiceProducts.rows.filter(x=>wanted.has(x.product_id)).map(x=>Object.assign({},x));}if(wanted.size===1){const rows=m31MatchingRows_(ss,'Products','product_id',[...wanted][0]);if(ctx)ctx.invoiceProducts={key:cacheKey,rows:rows.map(x=>Object.assign({},x))};return rows;}
 const sh=ss.getSheetByName('Products'),last=sh.getLastRow(),cols=sh.getLastColumn();let rows=[];
 if(last>1){const heads=sh.getRange(1,1,1,cols).getValues()[0],index=heads.indexOf('product_id');if(index<0)mabeeatiFail_('NOT_READY','معرف المادة غير موجود.');
  const values=sh.getRange(2,index+1,last-1,1).getValues(),groups=[];let count=0;for(let i=0;i<values.length;i++){if(!wanted.has(values[i][0]))continue;count++;const r=i+2,g=groups[groups.length-1];if(g&&r-(g[0]+g[1])<=3)g[1]=r-g[0]+1;else groups.push([r,1]);}
  if(groups.length>8||count>(last-1)*.35)rows=m4Rows_(ss,'Products').filter(p=>wanted.has(p.product_id));else for(const g of groups)sh.getRange(g[0],1,g[1],cols).getValues().forEach((v,i)=>{const x={_row:g[0]+i};heads.forEach((k,j)=>x[k]=v[j]);if(wanted.has(x.product_id))rows.push(x);});
 }
 if(ctx)ctx.invoiceProducts={key:cacheKey,rows:rows.map(x=>Object.assign({},x))};return rows;
}


/* V36: explicitly labelled synthetic opening stock. No customer/vendor transactions,
 * no fabricated invoice, no sale-price edits, and no automatic seed on deployment.
 * Only the bound spreadsheet owner can explicitly run the seed through its UI.
 */
function m36IsOpening_(m){
 const base='DEMO-OPENING-V36-'+String(m.product_id),id=String(m.movement_id);
 return m.movement_type==='opening_demo' && m.source_id==='DEMO-OPENING-V36' &&
  (id===base||(id.startsWith(base+'-R-')&&/^[1-9]\d*$/.test(id.slice(base.length+3))));
}
function m36ComputeStock_(rows,posted){
 const stock=Object.create(null);
 for(const m of rows){
  if(m.status!=='posted'||(!posted.has(m.source_id)&&!m36IsOpening_(m)))continue;
  const x=stock[m.product_id]||(stock[m.product_id]={quantity:0,value:0});
  x.quantity+=Number(m.quantity_delta); x.value+=Number(m.inventory_value_delta);
 }
 for(const k of Object.keys(stock)){
  const x=stock[k];x.quantity=Math.round(x.quantity*1000)/1000;
  x.value=m4Money_(x.value);x.cost=x.quantity>0?x.value/x.quantity:0;
 }
 return stock;
}
// Invoices and individual product changes do not need every opening stock row.
function m36StockRows_(ss,productIds){
 if(!Array.isArray(productIds))return m4Rows_(ss,'StockMovements');
 const wanted=new Set(productIds);if(!wanted.size)return [];
 if(m34Context_?.rows.has('StockMovements'))return m4Rows_(ss,'StockMovements').filter(m=>wanted.has(m.product_id));
 const sh=ss.getSheetByName('StockMovements'),last=sh.getLastRow();if(last<2)return [];
 if(last<=500)return m4Rows_(ss,'StockMovements').filter(m=>wanted.has(m.product_id));
 const width=sh.getLastColumn(),heads=sh.getRange(1,1,1,width).getValues()[0],col=heads.indexOf('product_id');
 if(col<0)throw Error('Missing stock product_id');
 const groups=[];let count=0;
 sh.getRange(2,col+1,last-1,1).getValues().forEach((r,i)=>{
  if(!wanted.has(r[0]))return;count++;const row=i+2,g=groups[groups.length-1];
  if(g&&row-(g[0]+g[1])<=3)g[1]=row-g[0]+1;else groups.push([row,1]);
 });
 if(groups.length>12||count>(last-1)*.35)return m4Rows_(ss,'StockMovements').filter(m=>wanted.has(m.product_id));
 const rows=[];for(const g of groups)sh.getRange(g[0],1,g[1],width).getValues().forEach(v=>{
  const m={};heads.forEach((k,i)=>m[k]=v[i]);if(wanted.has(m.product_id))rows.push(m);
 });return rows;
}
function m36Hash_(s){let h=2166136261;for(let i=0;i<s.length;i++){h^=s.charCodeAt(i);h=Math.imul(h,16777619);}return h>>>0;}
function m36PlanOpening_(products,moves,invoices,now,uid){
 const stock=m36ComputeStock_(moves,new Set(invoices.filter(i=>i.status==='posted').map(i=>i.invoice_id)));
 const existing=new Set(moves.map(m=>String(m.movement_id))),activeDemo=new Set(moves.filter(m=>m36IsOpening_(m)&&m.status==='posted').map(m=>String(m.product_id))),ids=new Set(),categories=new Map(),rows=[];
 let skipped=0,already=0,missingPrice=0,existingWithoutCost=0;
 for(const p of products){
  const id=String(p.product_id);if(!id||ids.has(id))throw Error('معرف مادة فارغ أو مكرر.');ids.add(id);
  const price=Number(p.sale_price);if(p.status==='active'&&Number.isFinite(price)&&price>0){const a=categories.get(p.category_id)||[];a.push(price);categories.set(p.category_id,a);}
 }
 for(const a of categories.values())a.sort((x,y)=>x-y);
 for(const p of products){
  if(p.status!=='active')continue;
  const id=String(p.product_id),base='DEMO-OPENING-V36-'+id;
  if(activeDemo.has(id)){already++;continue;}
  let mid=base;for(let n=1;existing.has(mid);n++)mid=base+'-R-'+n;
  const x=stock[id];if(x&&(x.quantity!==0||x.value!==0)){skipped++;if(x.quantity>0&&!(x.cost>0))existingWithoutCost++;continue;}
  const price=Number(p.sale_price),priced=Number.isFinite(price)&&price>0;
  const a=categories.get(p.category_id)||[],reference=priced?price:(a.length?a[Math.floor(a.length/2)]:1000);
  if(!priced)missingPrice++;
  if(priced&&price<.02){skipped++;continue;}
  const quantity=5+m36Hash_(id+'|quantity')%26,ratio=.65+(m36Hash_(id+'|cost')%21)/100;
  let cost=m4Money_(reference*ratio);if(reference>=500)cost=Math.round(cost/50)*50;
  cost=Math.max(.01,cost);if(priced&&price>=.02)cost=Math.min(cost,m4Money_(price-.01));
  if(!Number.isFinite(cost)||cost<=0)throw Error('تكلفة تجريبية غير صالحة: '+id);
  rows.push({movement_id:mid,product_id:p.product_id,location_id:'MAIN',movement_type:'opening_demo',source_id:'DEMO-OPENING-V36',source_line_id:id,movement_date:now,quantity_delta:quantity,inventory_value_delta:m4Money_(quantity*cost),unit_cost:cost,condition:'saleable',status:'posted',created_by:uid,created_at:now,reversal_of:'',request_id:'DEMO-OPENING-V36'});
 }
 return {rows,skipped,already,missingPrice,existingWithoutCost,quantity:rows.reduce((n,r)=>n+r.quantity_delta,0),value:m4Money_(rows.reduce((n,r)=>n+r.inventory_value_delta,0))};
}
function m36OwnerBook_(){
 const ss=mabeeatiEditorBook_(),owner=ss.getOwner(),email=Session.getActiveUser().getEmail();
 if(!owner||!email||owner.getEmail()!==email)throw Error('التعبئة التجريبية متاحة لمالك ملف Google Sheets فقط.');
 return ss;
}
function seedMabeeatiDemoStockV73Base_(){
 const ss=m36OwnerBook_(),ui=SpreadsheetApp.getUi();
 const confirm=ui.prompt('مخزون تجريبي — ليس جرداً حقيقياً','خذ نسخة احتياطية كاملة أولاً، ولا تستخدم الأرصدة الناتجة للبيع الحقيقي. سيتم ملء المواد التي لا رصيد لها فقط. لإكمال العملية اكتب: تجربة فقط',ui.ButtonSet.OK_CANCEL);
 if(confirm.getSelectedButton()!==ui.Button.OK||confirm.getResponseText().trim()!=='تجربة فقط')return;
 const lock=LockService.getScriptLock();if(!lock.tryLock(30000))throw Error('هناك عملية حفظ جارية؛ أعد المحاولة لاحقاً.');
 let result;
 try{
  m51Guard_();
  const pending=m4Rows_(ss,'Requests').some(r=>r.status==='pending'&&String(r.action).startsWith('v4:'));
  if(pending)throw Error('توجد عملية حفظ معلقة. استكملها أولاً.');
  if(m4Settings_(ss).currency!=='IQD')throw Error('هذه التعبئة التجريبية مخصصة لعملة الأساس IQD.');
  const uid=PropertiesService.getScriptProperties().getProperty('MAB_ADMIN_INITIALIZED');if(!uid)throw Error('حساب المالك غير مهيأ.');
  const sh=ss.getSheetByName('StockMovements'),expected=mabeeatiSchema_().find(t=>t.name==='StockMovements').columns;
  if(!sh||sh.getLastColumn()!==expected.length||JSON.stringify(sh.getRange(1,1,1,expected.length).getValues()[0])!==JSON.stringify(expected))throw Error('أعمدة المخزون مختلفة؛ توقف التنفيذ بدون تعديل.');
  const now=new Date().toISOString();result=m36PlanOpening_(m4Rows_(ss,'Products'),m4Rows_(ss,'StockMovements'),m4Rows_(ss,'Invoices'),now,uid);
  if(result.rows.length){
   m34PutMany_(ss,'StockMovements',result.rows,'movement_id');SpreadsheetApp.flush();
   const rid='DEMO-OPENING-V36-'+Utilities.getUuid();
   m4Put_(ss,'AuditLog',{event_id:'E-'+rid,event_date:now,user_id:uid,action:'inventory.demo.opening',entity_type:'StockMovements',entity_id:'DEMO-OPENING-V36',details_json:JSON.stringify({synthetic:true,materials:result.rows.length,quantity:result.quantity,value:result.value,skipped:result.skipped,missingPrice:result.missingPrice}),request_id:rid},'event_id');
   SpreadsheetApp.flush();
  }
 }finally{lock.releaseLock();}
 const message='تمت تعبئة '+result.rows.length+' مادة | قطع: '+result.quantity+' | قيمة تجريبية: '+result.value.toLocaleString('en-US')+' د.ع | رصيد موجود (لم يتغير): '+result.skipped+' | معبأة سابقاً: '+result.already+' | بلا سعر بيع: '+result.missingPrice+' | مخزون موجود بلا تكلفة موجبة: '+result.existingWithoutCost;
 console.log(message);ui.alert('انتهت التعبئة التجريبية',message+'\nحدّث البيانات من التطبيق. هذه الأرقام للتجربة حصراً.',ui.ButtonSet.OK);
}


/* V37: cancel only untouched synthetic opening movements, retain original rows for audit.
 * All-or-nothing: if any seeded product has subsequent movement, do not change anything.
 * Refill creates new movement IDs; canceled entries remain archived and invisible to stock.
 */
function m37CancelPlan_(moves){
 const active=moves.filter(m=>m36IsOpening_(m)&&m.status==='posted');
 const byProduct=new Map(),seen=new Set(),blocked=new Set();
 for(const m of active){
  const id=String(m.product_id),time=new Date(m.created_at).getTime();
  if(!id||!Number.isFinite(time)||!Number.isInteger(m._row)||m._row<2||seen.has(m.movement_id)||byProduct.has(id))throw Error('سجل التعبئة غير متسق؛ لم يتم إلغاء أي رصيد.');
  if(!(Number(m.quantity_delta)>0)||!(Number(m.inventory_value_delta)>0))throw Error('قيم التعبئة غير صالحة؛ لم يتم تعديل المخزون.');
  seen.add(m.movement_id);byProduct.set(id,{row:m._row,time:time});
 }
 for(const m of moves){
  const id=String(m.product_id),seed=byProduct.get(id);if(!seed||m36IsOpening_(m))continue;
  const time=new Date(m.created_at).getTime();
  // Conservative: any subsequent non-demo movement, even an archived one, may have used the cost.
  if(!Number.isFinite(time)||!Number.isInteger(m._row)||m._row>seed.row||time>=seed.time)blocked.add(id);
 }
 return {rows:active,blocked:[...blocked],quantity:active.reduce((n,m)=>n+Number(m.quantity_delta),0),value:m4Money_(active.reduce((n,m)=>n+Number(m.inventory_value_delta),0))};
}
function cancelMabeeatiDemoStockV73Base_(){
 const ss=m36OwnerBook_(),ui=SpreadsheetApp.getUi();
 const confirm=ui.prompt('إلغاء التعبئة التجريبية','سيتم إلغاء الأعداد وتكاليف الشراء التي أضافتها التعبئة فقط، مع حفظ سجلها للأرشيف. إذا وجدت حركة بيع أو شراء لاحقة لمادة معبأة فلن يتم الإلغاء لحماية الفواتير. خذ نسخة احتياطية أولاً. للتأكيد اكتب: إلغاء التعبئة',ui.ButtonSet.OK_CANCEL);
 if(confirm.getSelectedButton()!==ui.Button.OK||confirm.getResponseText().trim()!=='إلغاء التعبئة')return;
 const lock=LockService.getScriptLock();if(!lock.tryLock(30000))throw Error('هناك عملية حفظ جارية؛ أعد المحاولة لاحقاً.');
 let message='';
 try{
  m51Guard_();
  if(m4Rows_(ss,'Requests').some(r=>r.status==='pending'&&String(r.action).startsWith('v4:')))throw Error('توجد عملية حفظ معلقة. استكملها أولاً.');
  const uid=PropertiesService.getScriptProperties().getProperty('MAB_ADMIN_INITIALIZED');if(!uid)throw Error('حساب المالك غير مهيأ.');
  const sh=ss.getSheetByName('StockMovements'),expected=mabeeatiSchema_().find(t=>t.name==='StockMovements').columns;
  if(!sh)throw Error('جدول المخزون غير موجود.');mabeeatiCheckHeaders_(sh,expected);
  const moves=m4Rows_(ss,'StockMovements'),plan=m37CancelPlan_(moves);
  if(!plan.rows.length)message='لا توجد تعبئة تجريبية نشطة للإلغاء.';
  else if(plan.blocked.length)message='توقف الإلغاء دون تعديل أي رصيد. توجد حركات لاحقة على '+plan.blocked.length+' مادة معبأة. حافظ على الفواتير أو استعد نسخة ما قبل التجربة إذا أردت التخلص من جميع نتائج التجربة.';
  else{
   const rows=new Set(plan.rows.map(m=>m._row)),col=expected.indexOf('status')+1,last=sh.getLastRow(),range=sh.getRange(2,col,last-1,1),values=range.getValues();
   for(const row of rows)if(values[row-2][0]!=='posted')throw Error('تغير سجل المخزون؛ أعد المحاولة.');
   const now=new Date().toISOString(),rid='DEMO-CANCEL-V37-'+Utilities.getUuid();
   const event={event_id:'E-'+rid,event_date:now,user_id:uid,action:'inventory.demo.cancel.intent',entity_type:'StockMovements',entity_id:'DEMO-OPENING-V36',details_json:JSON.stringify({synthetic:true,materials:rows.size,quantity:plan.quantity,value:plan.value}),request_id:rid};
   // Record intent before the single batch status update. Keep all IDs and original amounts intact.
   m4Put_(ss,'AuditLog',event,'event_id');SpreadsheetApp.flush();
   range.setValues(values.map((v,i)=>rows.has(i+2)?['archived']:v));SpreadsheetApp.flush();
   const after=m4Rows_(ss,'StockMovements');if(after.some(m=>m36IsOpening_(m)&&m.status==='posted'))throw Error('لم يتم التحقق من إلغاء كل التعبئة. راجع سجل المخزون.');
   event.action='inventory.demo.cancel';m4Put_(ss,'AuditLog',event,'event_id');SpreadsheetApp.flush();
   message='تم إلغاء التعبئة عن '+rows.size+' مادة، وإزالة '+plan.quantity+' قطعة افتراضية وقيمتها '+plan.value.toLocaleString('en-US')+' د.ع من الرصيد. أسعار البيع والحسابات والفواتير لم تتغير. حدّث بيانات التطبيق.';
  }
 }finally{lock.releaseLock();}
 ui.alert('إلغاء التعبئة التجريبية',message,ui.ButtonSet.OK);
}


// V40 — read-only movement reports. Existing tables and accounting rules remain authoritative.
function m40RowsFor_(ss,table,key,ids){
 const wanted=new Set(ids);if(!wanted.size)return [];
 if(wanted.size===1)return m31MatchingRows_(ss,table,key,[...wanted][0]);
 if(m34Context_?.rows.has(table))return m4Rows_(ss,table).filter(r=>wanted.has(r[key]));
 const sh=ss.getSheetByName(table),last=sh.getLastRow();if(last<2)return [];
 const width=sh.getLastColumn();
 if(m34Context_?.m71ReadOnly&&last<=2000&&last*width<=60000){const rows=m4Rows_(ss,table);if(rows.length&&!Object.prototype.hasOwnProperty.call(rows[0],key))throw Error('Missing report key '+key);return rows.filter(r=>wanted.has(r[key]));}
 const heads=sh.getRange(1,1,1,width).getValues()[0],col=heads.indexOf(key);
 if(col<0)throw Error('Missing report key '+key);
 if(last<=500)return m4Rows_(ss,table).filter(r=>wanted.has(r[key]));
 const groups=[];let count=0;
 sh.getRange(2,col+1,last-1,1).getValues().forEach((r,i)=>{if(!wanted.has(r[0]))return;count++;const n=i+2,g=groups[groups.length-1];if(g&&n-(g[0]+g[1])<=3)g[1]=n-g[0]+1;else groups.push([n,1]);});
 if(groups.length>12||count>(last-1)*.35)return m4Rows_(ss,table).filter(r=>wanted.has(r[key]));
 const rows=[];for(const g of groups)sh.getRange(g[0],1,g[1],width).getValues().forEach(v=>{const r={};heads.forEach((k,i)=>r[k]=v[i]);if(wanted.has(r[key]))rows.push(r);});return rows;
}
function m40InvoiceMeta_(i){
 const shop=JSON.parse(i.shop_snapshot_json||'{}'),a=shop.accounting||{};
 const f=m5Financial_(i),factor=Number(a.conversion_factor)||(f.baseCurrency===i.currency?1:(f.baseCurrency==='IQD'?Number(f.exchangeRate):1/Number(f.exchangeRate)));
 return {id:i.invoice_id,number:i.invoice_number,date:String(i.invoice_date),type:i.invoice_type,currency:i.currency,baseCurrency:f.baseCurrency,contactId:i.contact_id,contact:shop.contact_name||'',factor:Number.isFinite(factor)&&factor>0?factor:null,total:Number(i.total)};
}
function m40Item_(l,i){return {id:l.line_id,invoiceId:i.id,number:i.number,date:i.date,type:i.type,contact:i.contact,name:l.product_name_snapshot,productId:l.product_id,quantity:Number(l.quantity),price:Number(l.unit_price),total:Number(l.net_total),currency:i.currency};}
function m40Read_(ss,auth,d){
 m44Gate_(ss,auth,'movement.read',d);
 if(!['product','account'].includes(d.kind)||typeof d.id!=='string'||!d.id||d.id.length>150)mabeeatiFail_('VALIDATION','اختيار غير صالح.');
 const shop=m4Settings_(ss);
 if(d.kind==='product'){
  const p=m31MatchingRows_(ss,'Products','product_id',d.id)[0];if(!p)mabeeatiFail_('NOT_FOUND','المادة غير موجودة.');
  const moves=m36StockRows_(ss,[d.id]).filter(m=>m.status==='posted'),ids=[...new Set(moves.filter(m=>!m36IsOpening_(m)).map(m=>m.source_id))];
  const inv=new Map(m40RowsFor_(ss,'Invoices','invoice_id',ids).filter(i=>i.status==='posted').map(i=>[i.invoice_id,m40InvoiceMeta_(i)]));
  const adj=m53AdjustmentSources_(ss);const live=moves.filter(m=>m36IsOpening_(m)||inv.has(m.source_id)||adj.has(m.source_id));
  const lines=new Map(m40RowsFor_(ss,'InvoiceItems','line_id',live.filter(m=>inv.has(m.source_id)).map(m=>m.source_line_id)).filter(l=>l.product_id===d.id).map(l=>[l.line_id,l]));
  const missing=[...new Set([...inv.values()].filter(i=>!i.contact&&i.contactId).map(i=>i.contactId))];
  const names=new Map(m40RowsFor_(ss,'Contacts','contact_id',missing).map(c=>[c.contact_id,c.name]));
  const rows=live.map(m=>{const i=inv.get(m.source_id),l=lines.get(m.source_line_id),q=Number(m.quantity_delta),value=Number(m.inventory_value_delta);let profit=null;
   if(i&&['sale','sale_return'].includes(i.type)&&l&&i.factor!==null)profit=m4Money_((i.type==='sale'?1:-1)*m4Money_(Number(l.net_total)*i.factor)+value);
   return {id:m.movement_id,date:String(m.movement_date),type:i?i.type:adj.has(m.source_id)?'adjustment':'opening',number:i?.number||(adj.has(m.source_id)?'تسوية مخزون':''),invoiceId:i?.id||'',contact:i?(i.contact||names.get(i.contactId)||'بيع نقدي'):(adj.has(m.source_id)?({'adjustment_opening':'رصيد افتتاحي','adjustment_count':'فرق جرد','adjustment_damage':'تالف','adjustment_loss':'مفقود'}[m.movement_type]||'تسوية مخزون'):''),quantity:q,value,cost:Number(m.unit_cost),price:l?Number(l.unit_price):null,total:l?Number(l.net_total):null,currency:i?.currency||shop.currency,profit,demoOpening:m36IsOpening_(m)};
  });
  return {ok:true,kind:'product',name:p.name,sku:String(p.sku||p.barcode||''),unit:p.unit,shop,rows:rows.map(x=>{if(!m44Can_(auth,'cost')){x.cost=null;x.value=null;if(['purchase','purchase_return'].includes(x.type)){x.price=null;x.total=null;}}if(!m44Can_(auth,'profit'))x.profit=null;return x;})};
 }
 const c=m30Contact_(ss,d.id),invoices=m31MatchingRows_(ss,'Invoices','contact_id',d.id).filter(i=>i.status==='posted').map(m40InvoiceMeta_);
 if(!m44Can_(auth,'cost')&&invoices.some(i=>['purchase','purchase_return'].includes(i.type)))mabeeatiFail_('FORBIDDEN','يحتوي الحساب على مشتريات تحتاج صلاحية سعر الشراء.');
 const payments=m40RowsFor_(ss,'Payments','contact_id',[d.id]).filter(p=>p.status==='posted'),ledger=m41ReportLedger_(ss,d.id,invoices,payments);
 const byNumber=new Map(invoices.map(i=>[i.number,i])),entriesByNumber=new Map(),other=[];
 ledger.forEach(e=>{if(['sale','purchase','sale_return','purchase_return'].includes(e.type)&&byNumber.has(e.number)){const a=entriesByNumber.get(e.number)||[];a.push(e);entriesByNumber.set(e.number,a);}else other.push(e);});
 const paid=new Map(),vouchers=new Map();for(const p of payments){if(p.invoice_id)paid.set(p.invoice_id,m4Money_((paid.get(p.invoice_id)||0)+Number(p.amount)));else vouchers.set(p.payment_number,p);}
 const rows=invoices.map(i=>{const es=entriesByNumber.get(i.number)||[];return {id:i.id,invoiceId:i.id,date:i.date,number:i.number,type:i.type,currency:i.currency,amount:m4Money_(es.reduce((n,e)=>n+e.amount,0)),total:i.total,paid:paid.get(i.id)||0,notes:es.map(e=>e.notes).filter(Boolean).join(' · ')};});
 other.forEach(e=>{const v=vouchers.get(e.number);rows.push({...e,voucherId:v?.payment_id||'',total:v?Number(v.amount):null});});
 const invMap=new Map(invoices.map(i=>[i.id,i]));
 const items=m40RowsFor_(ss,'InvoiceItems','invoice_id',invoices.map(i=>i.id)).filter(l=>invMap.has(l.invoice_id)).map(l=>m40Item_(l,invMap.get(l.invoice_id)));
 return {ok:true,kind:'account',name:c.name,contactType:c.contact_type,phone:String(c.phone||''),shop,rows,items};
}

/* V41: bounded session persistence, targeted movement reads and journalled invoice revisions. */
function m41Matching_(ss,name,key,value){
 const ctx=m34Context_;if(ctx?.rows.has(name))return m4Rows_(ss,name).filter(x=>x[key]===value);
 const sh=ss.getSheetByName(name);if(!sh)mabeeatiFail_('NOT_READY','جدول '+name+' غير موجود.');
 const last=sh.getLastRow();if(last<2)return [];if(last<=500||(m34Context_?.m71ReadOnly&&last<=2000&&last*sh.getLastColumn()<=60000))return m4Rows_(ss,name).filter(x=>x[key]===value);
 const width=sh.getLastColumn(),heads=sh.getRange(1,1,1,width).getValues()[0],col=heads.indexOf(key);if(col<0)throw Error('Missing key '+key);
 // Exact lookup in Sheets rather than downloading the entire key column.
 const range=sh.getRange(2,col+1,last-1,1);if(typeof range.createTextFinder!=='function')return m41OldMatching_(ss,name,key,value);
 const hits=range.createTextFinder(String(value)).matchEntireCell(true).matchCase(true).useRegularExpression(false).findAll().map(r=>r.getRow()).sort((a,b)=>a-b);
 if(!hits.length)return [];const groups=[];for(const n of hits){const g=groups[groups.length-1];if(g&&g[0]+g[1]===n)g[1]++;else groups.push([n,1]);}
 if(groups.length>8||hits.length>(last-1)*.35)return m4Rows_(ss,name).filter(x=>x[key]===value);
 const rows=[];for(const g of groups)sh.getRange(g[0],1,g[1],width).getValues().forEach((v,i)=>{const x={_row:g[0]+i};heads.forEach((h,j)=>x[h]=v[j]);if(x[key]===value)rows.push(x);});return rows;
}
var m41OldMatching_=m31MatchingRows_;m31MatchingRows_=m41Matching_;
var m41OldStockRows_=m36StockRows_;m36StockRows_=function(ss,ids){return Array.isArray(ids)&&ids.length===1?m31MatchingRows_(ss,'StockMovements','product_id',ids[0]):m41OldStockRows_(ss,ids);};
function m41ReportLedger_(ss,id,invoices,payments){
 const rows=m31MatchingRows_(ss,'AccountMovements','contact_id',id).filter(x=>x.status==='posted');
 const inv=new Map(invoices.map(i=>[i.id,i.number])),special=['opening','balance_reset','voucher_in','voucher_out','voucher_reverse'];
 const done=new Set(rows.some(x=>special.includes(x.source_type))?m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id):[]);
 const pay=new Map(payments.filter(p=>!p.invoice_id&&done.has(p.request_id)).map(p=>[p.payment_id,p.payment_number]));
 return rows.filter(x=>inv.has(x.source_id)||(special.includes(x.source_type)&&done.has(x.request_id))).map(x=>({id:x.entry_id,contactId:x.contact_id,currency:x.currency,date:String(x.entry_date),type:x.source_type,number:inv.get(x.source_id)||pay.get(x.source_id)||'',notes:x.notes||'',amount:m4Money_(Number(x.amount_delta)*(x.ledger_type==='payable'?-1:1))}));
}
// Corrections use a new posted document, linked to the archived original. Later stock/account
// movements make replacement unsafe without replaying historical costing; reject those edits.
var m41OldPlan_=m4Plan_;
m4Plan_=function(ss,auth,action,d,rid,requests){
 if(action!=='invoice.edit')return m41OldPlan_(ss,auth,action,d,rid,requests);
 const old=m31MatchingRows_(ss,'Invoices','invoice_id',d.id).find(x=>x.status==='posted');if(old&&!m44CanEdit_(ss,auth,old))mabeeatiFail_('FORBIDDEN','انتهت مدة التعديل أو لا تملك صلاحية تعديل هذه الفاتورة.');
 if(!old||Number(old.version)!==Number(d.version))mabeeatiFail_('CONFLICT','الفاتورة تغيرت أو عُدلت مسبقاً. افتح السجل من جديد.');
 if(!['sale','purchase'].includes(old.invoice_type)||m4Rows_(ss,'Invoices').some(x=>x.status==='posted'&&x.original_invoice_id===old.invoice_id&&['sale_return','purchase_return'].includes(x.invoice_type)))mabeeatiFail_('DEPENDENCY','لا يمكن تعديل مرتجع أو فاتورة مرتبطة بمرتجع.');
 const f=m5Financial_(old),originalLines=m31MatchingRows_(ss,'InvoiceItems','invoice_id',old.invoice_id),originalIds=[...new Set(originalLines.map(x=>x.product_id))];
 if(!originalIds.length)mabeeatiFail_('CONFLICT','لا يمكن تعديل فاتورة بلا تفاصيل محفوظة.');
 const later=Date.parse(String(old.invoice_date));if(!Number.isFinite(later))mabeeatiFail_('CONFLICT','تاريخ الفاتورة غير صالح للتعديل.');
 const posted=new Set(m4Rows_(ss,'Invoices').filter(i=>i.status==='posted').map(i=>i.invoice_id));m53AdjustmentSources_(ss).forEach(id=>posted.add(id));
 if(!Array.isArray(d.items)||!d.items.length||d.items.length>40||d.items.some(x=>!x||typeof x.productId!=='string'))mabeeatiFail_('VALIDATION','الفاتورة من مادة واحدة إلى 40 مادة.');
 const originalSet=new Set(originalIds),affectedIds=[...new Set([...originalIds,...d.items.map(x=>x.productId)])],allMoves=m36StockRows_(ss,affectedIds),moves=allMoves.filter(m=>originalSet.has(m.product_id));if(moves.some(m=>m.status==='posted'&&m.source_id!==old.invoice_id&&(posted.has(m.source_id)||m36IsOpening_(m))&&Date.parse(String(m.movement_date))>=later))mabeeatiFail_('DEPENDENCY','لا يمكن تعديل هذه الفاتورة لأن إحدى موادها لها حركة مخزون لاحقة. يلزم تسوية منفصلة لحماية التكلفة والربح.');
 if(old.contact_id){const ledger=m30Entries_(ss,old.contact_id);if(ledger.some(x=>x.currency===old.currency&&x.number!==old.invoice_number&&Date.parse(x.date)>=later))mabeeatiFail_('DEPENDENCY','يوجد سند أو حركة حساب لاحقة. لا يمكن استبدال الفاتورة دون التأثير على الأرصدة التاريخية.');}
 const payments=m31MatchingRows_(ss,'Payments','invoice_id',old.invoice_id).filter(p=>p.status==='posted');if(payments.some(p=>p.request_id!==old.request_id))mabeeatiFail_('DEPENDENCY','توجد دفعة لاحقة مرتبطة بالفاتورة.');
 const input={type:old.invoice_type,contactId:old.contact_id,currency:old.currency,exchangeRate:f.exchangeRate||1,paymentType:d.paymentType,paid:d.paid,reference:d.reference,notes:d.notes,items:d.items,discount:d.discount===undefined?Number(old.discount_total||0):d.discount};
 if(m34Context_)m34InvoiceProducts_(ss,affectedIds);const previousStock=m4Stock_;let plan;try{m4Stock_=function(ss,ids){const visible=new Set(posted);visible.delete(old.invoice_id);const wanted=new Set(ids);return m36ComputeStock_(allMoves.filter(m=>wanted.has(m.product_id)),visible);};plan=m41OldPlan_(ss,auth,'invoice.post',input,rid,requests);}finally{m4Stock_=previousStock;}
 // Preserve prior rows for audit. New invoice number and date reflect the replacement.
 const newInvoice=plan.rows.find(x=>x.table==='Invoices');newInvoice.value.original_invoice_id=old.invoice_id;plan.commit.value.original_invoice_id=old.invoice_id;newInvoice.value.created_by=old.created_by;plan.commit.value.created_by=old.created_by;
 const audit=plan.rows.find(x=>x.table==='AuditLog');if(audit){audit.value.action='invoice.edit';audit.value.details_json=JSON.stringify({originalId:old.invoice_id,originalNumber:old.invoice_number,replacementId:plan.result.invoiceId});}
 plan.rows.push({table:'Invoices',key:'invoice_id',value:Object.assign({},old,{status:'archived',updated_at:new Date().toISOString(),version:Number(old.version)+1})});
 plan.result.originalId=old.invoice_id;plan.result.originalNumber=old.invoice_number;plan.result.affectedProducts=affectedIds;if(m34Context_){const visible=new Set(posted);visible.delete(old.invoice_id);visible.add(plan.result.invoiceId);const added=plan.rows.filter(x=>x.table==='StockMovements').map(x=>x.value);m34Context_.m42EditStock={invoiceId:plan.result.invoiceId,stock:m36ComputeStock_(allMoves.concat(added),visible)};}return plan;
};
var m41OldApply_=m4Apply_;
m4Apply_=function(ss,req){if(req.action!=='v4:invoice.edit')return m41OldApply_(ss,req);const props=PropertiesService.getScriptProperties();props.setProperty('MAB_EDIT_PENDING',req.request_id);const r=m41OldApply_(ss,req);props.deleteProperty('MAB_EDIT_PENDING');return r;};
function m41RecoverEdit_(ss){const props=PropertiesService.getScriptProperties(),id=props.getProperty('MAB_EDIT_PENDING');if(!id)return;const req=m31MatchingRows_(ss,'Requests','request_id',id)[0];if(!req||req.action!=='v4:invoice.edit')mabeeatiFail_('PENDING','توجد عملية تعديل تحتاج مراجعة المدير.');if(req.status==='done'){props.deleteProperty('MAB_EDIT_PENDING');return;}m4Apply_(ss,req);}
function m41Edit_(ss,auth,d){m44Gate_(ss,auth,'invoice.edit',d);const r=m4Mutation_(ss,auth,'invoice.edit',d);try{const delta=m34Delta_(ss,auth,'invoice.post',d,r);if(delta)r.delta=delta;}catch(_){/* Committed; client can refresh. */}return r;}

/* V42: request-local exact lookup memo. Never shared across users or requests. */
var m42OriginalMatching_=m31MatchingRows_;
m31MatchingRows_=function(ss,name,key,value){
 const ctx=m34Context_;if(!ctx)return m42OriginalMatching_(ss,name,key,value);
 if(ctx.rows.has(name)){const rows=ctx.rows.get(name),indexes=ctx.m77Indexes||(ctx.m77Indexes=new Map()),k=name+'|'+key;let ix=indexes.get(k);if(!ix||ix.rows!==rows){const map=new Map();for(const row of rows){const a=map.get(row[key])||[];a.push(row);map.set(row[key],a);}ix={rows,map};indexes.set(k,ix);}return (ix.map.get(value)||[]).map(x=>Object.assign({},x));}
 const cache=ctx.m42Matches||(ctx.m42Matches=new Map()),k=name+'|'+JSON.stringify([key,value]);
 if(cache.has(k))return cache.get(k).map(x=>Object.assign({},x));
 const rows=m42OriginalMatching_(ss,name,key,value);cache.set(k,rows.map(x=>Object.assign({},x)));return rows;
};
var m42OriginalPut_=m34PutMany_;
m34PutMany_=function(ss,name,objects,key){try{return m42OriginalPut_(ss,name,objects,key);}catch(e){const ctx=m34Context_;if(ctx){ctx.rows.clear();ctx.keys.clear();ctx.meta=null;ctx.invoiceProducts=null;ctx.m42EditStock=null;ctx.m42Matches?.clear();}throw e;}};

/* V44: explicit, server-owned employee permissions. No data migration or silent sync. */
const M44_KEYS_=['sale','purchase','editOwn','editOthers','allInvoices','print','profit','cost','priceEdit','belowCost','reports','productAdd','productEdit','archive','productHistory','stockValue','customerBalance','supplierBalance','contacts','receipt','payment','voucherReverse','statements','categories'];
function m44Defaults_(){return {sale:true,print:true,editMinutes:60};}
function m44Normalize_(v){const p={};for(const k of M44_KEYS_)p[k]=v&&v[k]===true;const n=Number(v&&v.editMinutes);p.editMinutes=[15,30,60,120,720,1440,0].includes(n)?n:60;if(p.purchase||p.profit||p.stockValue)p.cost=true;if(p.editOthers)p.allInvoices=true;return p;}
function m44Read_(ss,u,known){if(u.role_id==='admin')return Object.assign(Object.fromEntries(M44_KEYS_.map(k=>[k,true])),{editMinutes:0,version:0});const t=known?null:ss.getSheetByName('UserPermissions');const rows=(known||(t?mabeeatiRows_(t):[])).filter(r=>r.user_id===u.user_id);if(!rows.length)return Object.assign(m44Normalize_(m44Defaults_()),{version:0});if(rows.length!==1)mabeeatiFail_('FORBIDDEN','إعدادات صلاحيات الحساب غير متسقة.');let p;try{p=JSON.parse(rows[0].permissions_json);}catch(_){mabeeatiFail_('FORBIDDEN','إعدادات صلاحيات الحساب غير صالحة.');}return Object.assign(m44Normalize_(p),{version:Number(rows[0].version)||1});}
function m44Can_(auth,k){return auth.user.role_id==='admin'||(auth.user.permissions||m44Defaults_())[k]===true;}
function m44Require_(auth,k){if(!m44Can_(auth,k))mabeeatiFail_('FORBIDDEN','لا تملك الصلاحية المطلوبة لهذه العملية.');}
function m44AnyBalance_(auth){return m44Can_(auth,'customerBalance')||m44Can_(auth,'supplierBalance');}
function m44BalanceType_(auth,t){return t==='both'?m44Can_(auth,'customerBalance')&&m44Can_(auth,'supplierBalance'):m44Can_(auth,t==='supplier'?'supplierBalance':'customerBalance');}
function m44BalanceId_(ss,auth,id){if(auth.user.role_id==='admin')return true;const map=auth.m44Contacts||(auth.m44Contacts=new Map(m4Rows_(ss,'Contacts').map(x=>[x.contact_id,x]))),c=map.get(id);return !!c&&m44BalanceType_(auth,c.contact_type);}
function m44VisibleInvoice_(auth,i){return auth.user.role_id==='admin'||(['sale','sale_return'].includes(i.invoice_type)||m44Can_(auth,'cost'))&&(i.created_by===auth.user.user_id||m44Can_(auth,'allInvoices'));}
function m44CanEdit_(ss,auth,i){if(!['sale','purchase'].includes(i.invoice_type)||m31MatchingRows_(ss,'Invoices','original_invoice_id',i.invoice_id).some(x=>x.status==='posted'&&['sale_return','purchase_return'].includes(x.invoice_type)))return false;if(auth.user.role_id==='admin')return true;if(!m44VisibleInvoice_(auth,i)||!m44Can_(auth,i.created_by===auth.user.user_id?'editOwn':'editOthers'))return false;let root=i,seen=new Set();while(root.original_invoice_id){if(seen.has(root.invoice_id)||seen.size>=100)return false;seen.add(root.invoice_id);const prev=m31MatchingRows_(ss,'Invoices','invoice_id',root.original_invoice_id)[0];if(!prev||prev.created_by!==i.created_by)return false;root=prev;}const t=Date.parse(String(root.posted_at||root.created_at||root.invoice_date)),minutes=(auth.user.permissions||m44Defaults_()).editMinutes;return Number.isFinite(t)&&Date.now()>=t&&(minutes===0||Date.now()-t<=minutes*60000);}
function m44ProductDelta_(auth,p){if(!m44Can_(auth,'cost'))delete p.cost;if(!m44Can_(auth,'stockValue'))delete p.value;return p;}
function m44Gate_(ss,auth,a,d){if(auth.user.role_id==='admin')return;const simple={'category.save':'categories','product.archive':'archive','product.restore':'archive','product.archived':'archive','contact.save':'contacts','stock.history':'productHistory','reports.summary':'reports'};if(simple[a])return m44Require_(auth,simple[a]);if(a==='product.save')return m44Require_(auth,d.id?'productEdit':'productAdd');if(a==='invoice.post')return m44Require_(auth,d.type==='purchase'?'purchase':'sale');if(a==='invoice.edit'){const i=m31MatchingRows_(ss,'Invoices','invoice_id',d.id)[0];if(!i||!m44CanEdit_(ss,auth,i))mabeeatiFail_('FORBIDDEN','انتهت مدة التعديل أو لا تملك صلاحية تعديل هذه الفاتورة.');return;}if(a==='movement.read'&&d.kind==='product')return m44Require_(auth,'productHistory');if(a==='account.statement'||a==='movement.read'){m44Require_(auth,'statements');const c=m30Contact_(ss,d.id);if(!m44BalanceType_(auth,c.contact_type)||(!m44Can_(auth,'cost')&&(c.contact_type!=='customer'||m31MatchingRows_(ss,'Invoices','contact_id',c.contact_id).some(i=>i.status==='posted'&&['purchase','purchase_return'].includes(i.invoice_type)))))mabeeatiFail_('FORBIDDEN','لا تملك صلاحية كشف هذا الحساب.');return;}if(a==='voucher.post'){m44Require_(auth,d.direction==='in'?'receipt':'payment');if(!m44BalanceId_(ss,auth,d.contactId))mabeeatiFail_('FORBIDDEN','لا تملك صلاحية رصيد هذا الحساب.');return;}if(a==='voucher.list'||a==='voucher.get'||a==='voucher.reverse'){if(a==='voucher.reverse'){m44Require_(auth,'voucherReverse');const p=m31MatchingRows_(ss,'Payments','payment_id',d.id)[0];if(!p||!m44BalanceId_(ss,auth,p.contact_id))mabeeatiFail_('FORBIDDEN','السند غير متاح.');}else if(!m44AnyBalance_(auth)||!['receipt','payment','voucherReverse','statements'].some(k=>m44Can_(auth,k)))mabeeatiFail_('FORBIDDEN','السندات غير متاحة.');return;}if(['auth.me','auth.logout','auth.changePassword','app.bootstrap','invoice.get'].includes(a))return;mabeeatiFail_('FORBIDDEN','هذه العملية لمدير النظام فقط.');}
function m44Save_(ss,auth,d){if(auth.user.role_id!=='admin')mabeeatiFail_('FORBIDDEN','للمدير فقط.');const u=mabeeatiSalesTarget_(ss,d.userId),old=m44Read_(ss,u);if(Number(d.version)!==old.version)mabeeatiFail_('CONFLICT','تغيرت الصلاحيات؛ أعد فتحها.');if(!d.permissions||typeof d.permissions!=='object'||Array.isArray(d.permissions))mabeeatiFail_('VALIDATION','صلاحيات غير صالحة.');const p=m44Normalize_(d.permissions),cols=['user_id','permissions_json','version','updated_at','updated_by'];let t=ss.getSheetByName('UserPermissions');if(!t){t=ss.insertSheet('UserPermissions');t.getRange(1,1,1,cols.length).setValues([cols]);t.setFrozenRows(1);}mabeeatiCheckHeaders_(t,cols);const row=mabeeatiRows_(t).find(x=>x.user_id===u.user_id),now=new Date().toISOString();mabeeatiWriteRow_(t,row?row._row:t.getLastRow()+1,[u.user_id,JSON.stringify(p),old.version+1,now,auth.user.user_id]);const cred=mabeeatiCredential_(ss,u.user_id);cred.auth_version=Number(cred.auth_version)+1;cred.updated_at=now;mabeeatiSaveObject_(ss.getSheetByName('Credentials'),cred);mabeeatiAudit_(ss,'permissions:'+Utilities.getUuid(),auth.user.user_id,'users.permissions',u.user_id);return {ok:true,permissions:Object.assign(p,{version:old.version+1})};}

/* V48: linked returns, invoice discounts, expenses, audit and private backup. */
function m48Discount_(d){
 const gross=d.items.map(x=>Math.round(m4Money_(m4Number_(x.quantity,.001,1e6)*m4Money_(m4Number_(x.price,0,1e9)))*100));
 const sum=gross.reduce((a,b)=>a+b,0);if(!Number.isSafeInteger(sum))mabeeatiFail_('VALIDATION','إجمالي الفاتورة أكبر من المسموح.');
 const cents=Math.round(m4Money_(m4Number_(d.discount===undefined?0:d.discount,0,sum/100))*100);let cumulative=0,prev=0;
 return {subtotal:sum/100,amount:cents/100,shares:gross.map(v=>{cumulative+=v;const target=sum?Math.round(cents*(cumulative/sum)):0,share=target-prev;prev=target;return share/100;})};
}
function m48Expenses_(ss){const done=new Set(m34RequestMeta_(ss).filter(x=>x.status==='done').map(x=>x.request_id));return m4Rows_(ss,'Expenses').filter(x=>x.status==='posted'&&done.has(x.request_id));}
function m48ReturnSource_(ss,id){
 const original=m31MatchingRows_(ss,'Invoices','invoice_id',String(id||'')).find(x=>x.status==='posted'&&['sale','purchase'].includes(x.invoice_type));
 if(!original)mabeeatiFail_('NOT_FOUND','الفاتورة الأصلية غير متاحة للمرتجع.');
 const lines=m31MatchingRows_(ss,'InvoiceItems','invoice_id',original.invoice_id),returns=m31MatchingRows_(ss,'Invoices','original_invoice_id',original.invoice_id).filter(x=>x.status==='posted'&&['sale_return','purchase_return'].includes(x.invoice_type)),returned=new Map();
 const retLines=m40RowsFor_(ss,'InvoiceItems','invoice_id',returns.map(x=>x.invoice_id));
 for(const l of retLines){const a=returned.get(l.original_line_id)||{qty:0,net:0};a.qty+=Number(l.quantity);a.net=m4Money_(a.net+Number(l.net_total));returned.set(l.original_line_id,a);}
 const moves=m31MatchingRows_(ss,'StockMovements','source_id',original.invoice_id).filter(x=>x.status==='posted'),moveMap=new Map(moves.map(x=>[x.source_line_id,x]));
 const retMoves=m40RowsFor_(ss,'StockMovements','source_id',returns.map(x=>x.invoice_id)),retMoveMap=new Map(retMoves.filter(x=>x.status==='posted').map(x=>[x.source_line_id,x]));
 for(const l of retLines){const a=returned.get(l.original_line_id);a.value=m4Money_((a.value||0)+Math.abs(Number(retMoveMap.get(l.line_id)?.inventory_value_delta||0)));}
 return {original,lines,returned,moveMap};
}
function m48ReturnPlan_(ss,auth,d,rid){
 const {original:o,lines,returned,moveMap}=m48ReturnSource_(ss,d.id),purchase=o.invoice_type==='purchase',f=m40InvoiceMeta_(o),now=new Date().toISOString(),id='I-'+rid,type=purchase?'purchase_return':'sale_return',uid=auth.user.user_id,shop=JSON.parse(o.shop_snapshot_json||'{}');
 if(!f.factor||f.baseCurrency!==m4Settings_(ss).currency)mabeeatiFail_('VALIDATION','عملة الأساس أو سعر الصرف الأصلي غير متاح.');
 if(!Array.isArray(d.items)||!d.items.length||d.items.length>30)mabeeatiFail_('VALIDATION','اختر من مادة واحدة إلى 30 مادة لكل مرتجع.');
 const seen=new Set(),stock=m4Stock_(ss,lines.map(x=>x.product_id)),plan={rows:[],result:{ok:true,invoiceId:id}},add=(table,key,value)=>plan.rows.push({table,key,value});let total=0,baseTotal=0;
 const selected=[];
 for(const input of d.items){const l=lines.find(x=>x.line_id===input.lineId);if(!l||seen.has(l.line_id))mabeeatiFail_('VALIDATION','سطر غير صالح أو مكرر.');seen.add(l.line_id);const q=m4Number_(input.quantity,.001,1e6),a=returned.get(l.line_id)||{qty:0,net:0,value:0},origQ=Number(l.quantity),m=moveMap.get(l.line_id);if(Math.abs(q*1000-Math.round(q*1000))>1e-5||Math.round((a.qty+q)*1000)>Math.round(origQ*1000)||!m)mabeeatiFail_('VALIDATION','الكمية تتجاوز المتبقي من الفاتورة الأصلية أو الحركة غير موجودة.');
  const net=m4Money_(m4Money_(Number(l.net_total)*(a.qty+q)/origQ)-a.net),value=m4Money_(m4Money_(Math.abs(Number(m.inventory_value_delta))*(a.qty+q)/origQ)-(a.value||0));
  const st=stock[l.product_id]||{quantity:0,value:0};if(net<0||value<0)mabeeatiFail_('CONFLICT','راجع قيم المرتجع السابق.');
  if(purchase&&(q>st.quantity||value>st.value+.001||(Math.abs(q-st.quantity)<.0001&&Math.abs(value-st.value)>.001)))mabeeatiFail_('STOCK','لا يمكن إرجاع هذه الكمية بتكلفتها الأصلية دون اختلال قيمة المخزون: '+l.product_name_snapshot);
  if(purchase&&Math.abs(value-m4Money_(q*st.value/st.quantity))>.02)mabeeatiFail_('DEPENDENCY','تكلفة المخزون الحالية تختلف عن تكلفة الشراء الأصلية. يلزم تسوية تكلفة قبل إرجاع المادة: '+l.product_name_snapshot);
  const p=m31MatchingRows_(ss,'Products','product_id',l.product_id).find(x=>x.status==='active');if(!p)mabeeatiFail_('VALIDATION','استرجع المادة المؤرشفة أولاً: '+l.product_name_snapshot);
  const line=id+'-'+(selected.length+1),gross=m4Money_(q*Number(l.unit_price));total=m4Money_(total+net);baseTotal=m4Money_(baseTotal+m4Money_(net*f.factor));selected.push({line:{line_id:line,invoice_id:id,line_number:selected.length+1,product_id:l.product_id,product_name_snapshot:l.product_name_snapshot,category_name_snapshot:l.category_name_snapshot,quantity:q,unit_price:Number(l.unit_price),line_discount:m4Money_(gross-net),invoice_discount_share:0,net_total:net,unit_cost_snapshot:value/q,original_line_id:l.line_id,return_condition:'saleable',notes:''},move:{movement_id:'M-'+line,product_id:l.product_id,location_id:'MAIN',movement_type:type,source_id:id,source_line_id:line,movement_date:now,quantity_delta:purchase?-q:q,inventory_value_delta:purchase?-value:value,unit_cost:value/q,condition:'saleable',status:'posted',created_by:uid,created_at:now,request_id:rid}});
 }
 const paid=d.settlement==='cash'?total:0;if(!['cash','credit'].includes(d.settlement)||(!o.contact_id&&d.settlement!=='cash'))mabeeatiFail_('VALIDATION','اختر تسوية نقدية أو على حساب مرتبط.');
 const number=(purchase?'PRT-':'SRT-')+String(m4Rows_(ss,'Invoices').filter(x=>x.invoice_type===type).length+1).padStart(5,'0'),subtotal=m4Money_(selected.reduce((n,x)=>n+m4Money_(x.line.quantity*x.line.unit_price),0));
 const invoice={invoice_id:id,invoice_number:number,invoice_type:type,invoice_date:now,contact_id:o.contact_id,original_invoice_id:o.invoice_id,supplier_reference:o.invoice_number,status:'preparing',currency:o.currency,subtotal,discount_total:m4Money_(subtotal-total),total,notes:m4Text_(d.notes,300,false),shop_snapshot_json:JSON.stringify({...shop,accounting:{...shop.accounting,version:5,base_total:baseTotal,payment_type:d.settlement}}),created_by:uid,created_at:now,posted_at:now,updated_at:now,version:1,request_id:rid};
 add('Invoices','invoice_id',invoice);selected.forEach(x=>add('InvoiceItems','line_id',x.line));selected.forEach(x=>add('StockMovements','movement_id',x.move));
 if(paid>0)add('Payments','payment_id',{payment_id:'PAY-'+rid,payment_number:'PAY-'+number,payment_date:now,direction:purchase?'in':'out',contact_id:o.contact_id,invoice_id:id,amount:paid,currency:o.currency,method:'cash',status:'posted',notes:'تسوية المرتجع',created_by:uid,created_at:now,request_id:rid});
 if(o.contact_id)add('AccountMovements','entry_id',{entry_id:'A-'+rid,contact_id:o.contact_id,ledger_type:purchase?'payable':'receivable',entry_date:now,source_type:type,source_id:id,amount_delta:m4Money_(-(total-paid)),currency:o.currency,status:'posted',notes:'مرتجع '+o.invoice_number,created_by:uid,created_at:now,request_id:rid});
 add('AuditLog','event_id',{event_id:'E-'+rid,event_date:now,user_id:uid,action:'invoice.return',entity_type:'Invoices',entity_id:id,details_json:JSON.stringify({original:o.invoice_number,number,total}),request_id:rid});plan.commit={table:'Invoices',key:'invoice_id',value:{...invoice,status:'posted'}};plan.result.number=number;return plan;
}
var m48PlanBase_=m4Plan_;
m4Plan_=function(ss,auth,a,d,rid,requests){
 if(a==='invoice.return'){m30Admin_(auth);return m48ReturnPlan_(ss,auth,d,rid);}
 if(a==='expense.post'){m30Admin_(auth);const currency=m4Settings_(ss).currency;if(!['IQD','USD'].includes(currency)||d.currency!==currency)mabeeatiFail_('VALIDATION','عملة المصروف يجب أن تطابق عملة التقارير.');const now=new Date().toISOString(),id='EXP-'+rid,amount=m4Money_(m4Number_(d.amount,.01,1e12)),category=m4Text_(d.category,80,true),description=m4Text_(d.description,300,false);return {rows:[{table:'Expenses',key:'expense_id',value:{expense_id:id,expense_date:now,category,description,amount,currency,payment_id:'',status:'posted',created_by:auth.user.user_id,created_at:now,request_id:rid}},{table:'AuditLog',key:'event_id',value:{event_id:'E-'+rid,event_date:now,user_id:auth.user.user_id,action:a,entity_type:'Expenses',entity_id:id,details_json:JSON.stringify({category,amount,currency}),request_id:rid}}],result:{ok:true,id}};}
 if(a==='settings.save'&&d.currency!==m4Settings_(ss).currency&&m48Expenses_(ss).length)mabeeatiFail_('VALIDATION','لا يمكن تغيير عملة الأساس بعد تسجيل المصروفات.');
 return m48PlanBase_(ss,auth,a,d,rid,requests);
};
function m48Dispatch_(ss,auth,a,d){m30Admin_(auth);
 if(a==='return.preview'){const {original,lines,returned}=m48ReturnSource_(ss,d.id);return {ok:true,number:original.invoice_number,currency:original.currency,type:original.invoice_type,paymentType:m5Financial_(original).paymentType,contactId:original.contact_id,items:lines.map(l=>({id:l.line_id,name:l.product_name_snapshot,quantity:Number(l.quantity),remaining:Math.round((Number(l.quantity)-(returned.get(l.line_id)?.qty||0))*1000)/1000,net:Number(l.net_total),returnedNet:returned.get(l.line_id)?.net||0}))};}
 if(a==='invoice.return'){const r=m4Mutation_(ss,auth,a,d);try{r.delta=m34Delta_(ss,auth,'invoice.post',d,r);}catch(_){}return r;}
 if(a==='expense.post')return m4Mutation_(ss,auth,a,d);
 if(a==='expense.list'){const all=m48Expenses_(ss).reverse();return {ok:true,total:m4Money_(all.reduce((n,x)=>n+Number(x.amount),0)),currency:m4Settings_(ss).currency,rows:all.slice(0,200).map(x=>({id:x.expense_id,date:String(x.expense_date),category:x.category,description:x.description,amount:Number(x.amount),currency:x.currency}))};}
 if(a==='audit.list'){const users=new Map(m4Rows_(ss,'Users').map(u=>[u.user_id,u.display_name]));const sheet=ss.getSheetByName('AuditLog'),last=sheet.getLastRow(),n=Math.min(200,last-1),heads=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0],rows=n>0?sheet.getRange(last-n+1,1,n,heads.length).getValues().map(v=>Object.fromEntries(heads.map((h,j)=>[h,v[j]]))):[];return {ok:true,rows:rows.reverse().map(x=>({date:String(x.event_date),actor:users.get(x.user_id)||'حساب سابق',action:x.action,entity:x.entity_type,id:x.entity_id}))};}
 if(a==='backup.create'){m30Owner_(auth);return m50CreateBackup_(ss);}
 mabeeatiFail_('INVALID','العملية غير متاحة.');
}


/* V50: private Drive backup repair. No schema or accounting changes. */
// Run once in the Apps Script editor as the deployment owner to grant Drive access.
// This only reads Drive metadata and does not create, alter or delete any file.
function authorizeMabeeatiBackup() {
  DriveApp.getRootFolder().getId();
  console.log('Mabeeati: Google Drive authorization is ready.');
  return 'Google Drive authorization is ready.';
}
function m50BackupError_(stage,err){
  const msg=String(err&&err.message||err||'');
  console.error('Mabeeati backup ['+stage+']: '+msg);
  if(/authoriz|oauth|scope|permission to call|not have permission to call|required permissions|insufficient authentication/i.test(msg))
    mabeeatiFail_('BACKUP_AUTH','يلزم تفويض Google Drive. من محرر Apps Script شغّل authorizeMabeeatiBackup ووافق على الصلاحيات ثم أعد المحاولة.');
  if(stage==='privacy')mabeeatiFail_('BACKUP_PRIVACY','تعذر التحقق من خصوصية النسخة الاحتياطية. لم تُعتمد النسخة؛ راجع صلاحيات Google Drive.');
  if(stage==='copy')mabeeatiFail_('BACKUP_COPY','تعذر إنشاء نسخة في Google Drive. تحقق من صلاحيات الملف والمساحة المتاحة ثم أعد المحاولة.');
  mabeeatiFail_('BACKUP_DRIVE','تعذر الوصول إلى Google Drive. تحقق من تفويض السكربت وصلاحية الوصول للملف.');
}
function m50CreateBackup_(ss){
  if(m34RequestMeta_(ss).some(x=>x.status==='pending'))mabeeatiFail_('PENDING','استكمل العمليات المعلقة قبل النسخ الاحتياطي.');
  SpreadsheetApp.flush();
  let source,root,file;
  try{root=DriveApp.getRootFolder();source=DriveApp.getFileById(ss.getId());}
  catch(err){m50BackupError_('access',err);}
  try{file=source.makeCopy('Mabeeati Backup '+Utilities.formatDate(new Date(),'Asia/Baghdad','yyyy-MM-dd HH-mm-ss'),root);}
  catch(err){m50BackupError_('copy',err);}
  try{
    // A new copy in My Drive root normally has restricted access already.
    // Never use PRIVATE + NONE: Drive rejects this combination.
    if(file.getSharingAccess()!==DriveApp.Access.PRIVATE)file.setSharing(DriveApp.Access.PRIVATE,DriveApp.Permission.VIEW);
    // PRIVATE only removes general access. Check individual collaborators as well.
    if(file.getSharingAccess()!==DriveApp.Access.PRIVATE||file.getEditors().length||file.getViewers().length)throw new Error('Backup has non-private access or explicit collaborators.');
    const result={ok:true,id:file.getId(),name:file.getName(),url:file.getUrl()};
    return result;
  }catch(err){
    // Only the newly created copy can be trashed. Never modify the live file.
    try{file.setTrashed(true);}catch(cleanup){console.error('Mabeeati backup cleanup: '+String(cleanup&&cleanup.message||cleanup));}
    m50BackupError_('privacy',err);
  }
}

/* V51 — owner-only backup browser and resumable business-data restore. */
var M51_JOB_='MAB_RESTORE_JOB_V51', M51_LAST_='MAB_RESTORE_LAST_V51';
function m51Job_(){const v=PropertiesService.getScriptProperties().getProperty(M51_JOB_);return v?JSON.parse(v):null;}
function m51Guard_(){if(m51Job_())mabeeatiFail_('RESTORE_ACTIVE','استعادة نسخة احتياطية قيد التنفيذ. أوقف العمل لحين اكتمالها من حساب المالك.');}
function m51Save_(j){PropertiesService.getScriptProperties().setProperty(M51_JOB_,JSON.stringify(j));}
function m51Private_(file){return file.getSharingAccess()===DriveApp.Access.PRIVATE&&!file.getEditors().length&&!file.getViewers().length;}
function m51Named_(file){return /^Mabeeati Backup \d{4}-\d{2}-\d{2} \d{2}-\d{2}-\d{2}$/.test(file.getName());}
function m51File_(ss,id){
 if(typeof id!=='string'||!/^[A-Za-z0-9_-]{15,150}$/.test(id)||id===ss.getId())mabeeatiFail_('VALIDATION','معرّف النسخة غير صالح.');
 let f;try{f=DriveApp.getFileById(id);const root=DriveApp.getRootFolder().getId(),parents=f.getParents();let inRoot=false;while(parents.hasNext())if(parents.next().getId()===root)inRoot=true;
 if(f.isTrashed()||f.getMimeType()!==MimeType.GOOGLE_SHEETS||!m51Named_(f)||!inRoot||!m51Private_(f))mabeeatiFail_('BACKUP_INVALID','النسخة ليست ملفاً احتياطياً خاصاً في My Drive.');}catch(e){if(e.mabCode)throw e;m50BackupError_('access',e);}return f;
}
function m51List_(ss){const rows=[],root=DriveApp.getRootFolder(),files=root.getFilesByType(MimeType.GOOGLE_SHEETS);let seen=0;const started=Date.now();while(files.hasNext()&&seen<2000&&Date.now()-started<20000){const f=files.next();seen++;if(f.getId()===ss.getId()||f.isTrashed()||!m51Named_(f)||!m51Private_(f))continue;rows.push({id:f.getId(),name:f.getName(),date:f.getDateCreated().toISOString()});}const truncated=files.hasNext()||rows.length>100;return {ok:true,rows:rows.sort((a,b)=>b.date.localeCompare(a.date)).slice(0,100),truncated};}
function m51Defs_(){return mabeeatiSchema_().filter(d=>!['Roles','Users','AuditLog'].includes(d.name)).concat([{name:'ProductModels',columns:['product_id','model'],optional:true}]);}
function m51Meta_(ss,id){const f=m51File_(ss,id),book=SpreadsheetApp.openById(id),owner=PropertiesService.getScriptProperties().getProperty('MAB_ADMIN_INITIALIZED');
 const users=book.getSheetByName('Users');if(!owner||!users||!mabeeatiRows_(users).some(u=>String(u.user_id)===String(owner)&&u.role_id==='admin'))mabeeatiFail_('BACKUP_INVALID','هذه النسخة لا تنتمي إلى حساب المالك الحالي.');
 const tables=m51Defs_().map(d=>{const src=book.getSheetByName(d.name),dst=ss.getSheetByName(d.name);if(!src&&!d.optional)mabeeatiFail_('BACKUP_INVALID','النسخة تفتقد جدول '+d.name);if(!dst&&!d.optional)mabeeatiFail_('BACKUP_INVALID','الجدول الحالي غير موجود: '+d.name);try{if(src)mabeeatiCheckHeaders_(src,d.columns);if(dst)mabeeatiCheckHeaders_(dst,d.columns);}catch(_){mabeeatiFail_('BACKUP_INVALID','أعمدة جدول '+d.name+' غير مطابقة. لم تبدأ الاستعادة.');}return {name:d.name,rows:src?src.getLastRow():1,cols:d.columns.length};});
 if(m34RequestMeta_(book).some(x=>x.status==='pending'))mabeeatiFail_('PENDING','النسخة تحتوي على عمليات غير مكتملة ولا تصلح للاستعادة.');
 const stamp=f.getLastUpdated().getTime(),fingerprint=mabeeatiHmac_(JSON.stringify([id,stamp,tables]));return {name:f.getName(),id,stamp,tables,fingerprint,date:f.getDateCreated().toISOString()};
}
function m51PublicJob_(j){return {ok:true,active:true,id:j.id,name:j.name,safetyName:j.safetyName,rollback:!!j.rollback,table:j.tables[j.index]?.name||'التحقق النهائي',completed:j.index,total:j.tables.length,rowsDone:j.row||0,rowsTotal:j.tables[j.index]?.rows||0};}
function m51Start_(ss,auth,d){m30Owner_(auth);if(d.confirm!=='استعادة')mabeeatiFail_('VALIDATION','اكتب استعادة للتأكيد.');const active=m51Job_();if(active){if(active.source===d.id)return m51PublicJob_(active);mabeeatiFail_('RESTORE_ACTIVE','هناك استعادة جارية بالفعل.');}
 if(m34RequestMeta_(ss).some(x=>x.status==='pending')||PropertiesService.getScriptProperties().getProperty('MAB_EDIT_PENDING'))mabeeatiFail_('PENDING','استكمل عمليات الحفظ المعلقة أولاً.');
 const meta=m51Meta_(ss,d.id);if(meta.fingerprint!==d.fingerprint)mabeeatiFail_('CONFLICT','تغيرت النسخة منذ المعاينة؛ افتح تفاصيلها مجدداً.');
 const copy=m50CreateBackup_(ss);if(!copy.id)mabeeatiFail_('BACKUP_COPY','لم يتأكد إنشاء نسخة الأمان.');const safety=m51Meta_(ss,copy.id);
 // The journal is committed BEFORE writing any live business data.
 const j={id:Utilities.getUuid(),source:meta.id,stamp:meta.stamp,name:meta.name,safety:safety.id,safetyStamp:safety.stamp,safetyName:safety.name,tables:meta.tables,index:0,row:0,actor:auth.user.user_id,started:new Date().toISOString(),rollback:false};m51Save_(j);return m51PublicJob_(j);
}
function m51Ensure_(ss,d){let sh=ss.getSheetByName(d.name);if(!sh){sh=ss.insertSheet(d.name);sh.getRange(1,1,1,d.columns.length).setValues([d.columns]);sh.setFrozenRows(1);}return sh;}
function m51Literal_(v){return typeof v==='string'&&/^[=']/.test(v)?"'"+v:v;}
function m51Step_(ss,auth,d){m30Owner_(auth);const j=m51Job_();if(!j){const last=JSON.parse(PropertiesService.getScriptProperties().getProperty(M51_LAST_)||'null');if(last&&last.id===d.id)return last;mabeeatiFail_('NOT_FOUND','لا توجد استعادة جارية.');}if(j.id!==d.id)mabeeatiFail_('CONFLICT','معرّف الاستعادة غير مطابق.');
 const file=m51File_(ss,j.source);if(file.getLastUpdated().getTime()!==j.stamp)mabeeatiFail_('CONFLICT','تغيرت النسخة أثناء الاستعادة. استخدم التراجع إلى نسخة الأمان.');const book=SpreadsheetApp.openById(j.source);
 if(j.index<j.tables.length){const t=j.tables[j.index],def=m51Defs_().find(x=>x.name===t.name),src=book.getSheetByName(t.name);if(def.optional&&!src&&!ss.getSheetByName(t.name)){j.index++;j.row=0;m51Save_(j);return m51PublicJob_(j);}const dst=m51Ensure_(ss,def);if(src&&(src.getLastRow()!==t.rows||src.getLastColumn()!==t.cols))mabeeatiFail_('CONFLICT','تغيرت بنية النسخة أثناء الاستعادة.');if(!src&&!def.optional)mabeeatiFail_('BACKUP_INVALID','جدول مفقود: '+t.name);
  const start=j.row+1,n=Math.min(2500,t.rows-j.row);if(n>0){let values,formats;if(src){const range=src.getRange(start,1,n,t.cols);if(range.getFormulas().some(r=>r.some(Boolean)))mabeeatiFail_('BACKUP_INVALID','توجد معادلات في جدول '+t.name+'؛ لا يمكن استعادة بيانات غير ثابتة.');values=range.getValues();formats=range.getNumberFormats();}else {values=[def.columns];formats=[def.columns.map(()=> '@')];}
   if(dst.getMaxRows()<start+n-1)dst.insertRowsAfter(dst.getMaxRows(),start+n-1-dst.getMaxRows());if(dst.getMaxColumns()<t.cols)dst.insertColumnsAfter(dst.getMaxColumns(),t.cols-dst.getMaxColumns());const range=dst.getRange(start,1,n,t.cols);range.setNumberFormats(formats.map((r,i)=>r.map((f,k)=>typeof values[i][k]==='string'&&values[i][k]!==''?'@':f)));range.setValues(values.map(r=>r.map(m51Literal_)));SpreadsheetApp.flush();if(JSON.stringify(range.getValues())!==JSON.stringify(values)||range.getFormulas().some(r=>r.some(Boolean)))mabeeatiFail_('RESTORE_VERIFY','لم تتطابق البيانات بعد الكتابة في '+t.name+'؛ أعد المحاولة أو استعد نسخة الأمان.');j.row+=n;m51Save_(j);
  }
  if(j.row>=t.rows){const extra=dst.getLastRow()-t.rows;if(extra>0)dst.getRange(t.rows+1,1,extra,t.cols).clearContent();SpreadsheetApp.flush();if(dst.getLastRow()!==t.rows)mabeeatiFail_('RESTORE_VERIFY','تعذر تأكيد عدد الصفوف في '+t.name);j.index++;j.row=0;m51Save_(j);}return m51PublicJob_(j);
 }
 // Retain current employee provisioning request records (the user/credential tables are not rolled back).
 const safety=SpreadsheetApp.openById(j.safety),requests=ss.getSheetByName('Requests'),old=mabeeatiRows_(requests),byId=new Set(old.map(r=>r.request_id)),newAuth=mabeeatiRows_(safety.getSheetByName('Requests')).filter(r=>!String(r.action).startsWith('v4:')&&!byId.has(r.request_id));
 if(newAuth.length){const heads=mabeeatiSchema_().find(d=>d.name==='Requests').columns,at=requests.getLastRow()+1;if(requests.getMaxRows()<at+newAuth.length-1)requests.insertRowsAfter(requests.getMaxRows(),at+newAuth.length-1-requests.getMaxRows());requests.getRange(at,1,newAuth.length,heads.length).setValues(newAuth.map(r=>heads.map(h=>m51Literal_(r[h]??''))));}
 // Keep the live audit trail; log the historical data replacement once.
 const audit=ss.getSheetByName('AuditLog'),eid='restore:'+j.id;if(!mabeeatiRows_(audit).some(r=>r.event_id===eid))mabeeatiWriteRow_(audit,audit.getLastRow()+1,[eid,new Date().toISOString(),auth.user.user_id,j.rollback?'backup.rollback':'backup.restore','Database',j.source,JSON.stringify({safety:j.safety,started:j.started}),j.id]);
 // Revoke ALL old sessions before allowing normal APIs, to reject stale drafts on other devices.
 const sessions=ss.getSheetByName('AuthSessions');if(sessions.getLastRow()>1)sessions.getRange(2,1,sessions.getLastRow()-1,sessions.getLastColumn()).clearContent();SpreadsheetApp.flush();const result={ok:true,active:false,done:true,id:j.id,rollback:j.rollback,safetyName:j.safetyName};const props=PropertiesService.getScriptProperties();props.setProperty(M51_LAST_,JSON.stringify(result));props.deleteProperty(M51_JOB_);return result;
}
function m51Rollback_(ss,auth,d){m30Owner_(auth);const j=m51Job_();if(!j||j.id!==d.id||d.confirm!=='تراجع')mabeeatiFail_('VALIDATION','تأكد من طلب التراجع.');if(j.rollback)return m51PublicJob_(j);const meta=m51Meta_(ss,j.safety);if(meta.stamp!==j.safetyStamp)mabeeatiFail_('CONFLICT','تغيرت نسخة الأمان؛ راجع الملف قبل المتابعة.');j.source=j.safety;j.stamp=meta.stamp;j.name=meta.name;j.tables=meta.tables;j.index=0;j.row=0;j.rollback=true;m51Save_(j);return m51PublicJob_(j);}
function m51Dispatch_(ss,auth,a,d){m30Owner_(auth);if(a==='backup.status'){const j=m51Job_();return j?m51PublicJob_(j):{ok:true,active:false};}if(a==='backup.step')return m51Step_(ss,auth,d);if(a==='backup.rollback')return m51Rollback_(ss,auth,d);if(a==='backup.start')return m51Start_(ss,auth,d);m51Guard_();if(a==='backup.list')return m51List_(ss);if(a==='backup.preview'){const m=m51Meta_(ss,d.id);return {ok:true,...m};}mabeeatiFail_('INVALID','العملية غير متاحة.');}


/* V53: cash ledger, inventory counts, period analytics. No new business tables. */
function m53AdjustmentSources_(ss){return new Set(m34RequestMeta_(ss).filter(r=>r.status==='done'&&r.action==='v4:stock.adjust').map(r=>'ADJ-'+r.request_id));}
function m53CashOpenings_(ss){const out=new Map(),done=new Set(m34RequestMeta_(ss).filter(r=>r.status==='done'&&r.action==='v4:cash.opening').map(r=>r.request_id));for(const r of m4Rows_(ss,'Settings')){if(!/^cash_opening_(IQD|USD)$/.test(String(r.key)))continue;let x;try{x=JSON.parse(r.value);}catch(_){mabeeatiFail_('CONFLICT','بيانات تهيئة الصندوق غير صالحة.');}if(done.has(x.requestId)&&Number.isFinite(x.offset))out.set(r.key.slice(-3),x);}return out;}
function m53Day_(v){const d=new Date(v);if(!Number.isFinite(d.getTime()))return '';return Utilities.formatDate(d,'Asia/Baghdad','yyyy-MM-dd');}
function m53Period_(d){const from=String(d.from||''),to=String(d.to||'');for(const v of [from,to])if(v&&(!/^\d{4}-\d{2}-\d{2}$/.test(v)||!Number.isFinite(Date.parse(v))||new Date(v).toISOString().slice(0,10)!==v))mabeeatiFail_('VALIDATION','التاريخ غير صالح.');if(from&&to&&from>to)mabeeatiFail_('VALIDATION','تاريخ البداية بعد النهاية.');return {from,to,has:v=>{const day=m53Day_(v);return !!day&&(!from||day>=from)&&(!to||day<=to);}};}
function m53CashRows_(ss){const inv=new Map(m4Rows_(ss,'Invoices').filter(i=>i.status==='posted').map(i=>[i.invoice_id,i])),done=new Set(m34RequestMeta_(ss).filter(r=>r.status==='done').map(r=>r.request_id)),rows=[],paymentIds=new Set();
 for(const p of m4Rows_(ss,'Payments')){if(p.status!=='posted'||!['IQD','USD'].includes(p.currency)||!['in','out'].includes(p.direction)||!(Number(p.amount)>0))continue;const i=p.invoice_id?inv.get(p.invoice_id):null;if(p.invoice_id?!i:!done.has(p.request_id))continue;paymentIds.add(p.payment_id);rows.push({id:p.payment_id,date:String(p.payment_date),currency:p.currency,direction:p.direction,amount:Number(p.amount),number:i?i.invoice_number:p.payment_number,type:i?i.invoice_type:p.direction==='in'?'voucher_in':'voucher_out',notes:String(p.notes||'')});}
 for(const e of m48Expenses_(ss)){if(paymentIds.has(e.payment_id)||!['IQD','USD'].includes(e.currency))continue;rows.push({id:e.expense_id,date:String(e.expense_date),currency:e.currency,direction:'out',amount:Number(e.amount),number:'',type:'expense',notes:String(e.category||'')+(e.description?' · '+e.description:'')});}return rows;
}
function m53CashSummary_(ss,d){const period=m53Period_(d),rows=m53CashRows_(ss),open=m53CashOpenings_(ss);const currencies=['IQD','USD'].map(currency=>{const all=rows.filter(x=>x.currency===currency),net=xs=>m4Money_(xs.reduce((n,x)=>n+(x.direction==='in'?1:-1)*x.amount,0)),o=open.get(currency),selected=all.filter(x=>period.has(x.date)),ins=m4Money_(selected.filter(x=>x.direction==='in').reduce((n,x)=>n+x.amount,0)),outs=m4Money_(selected.filter(x=>x.direction==='out').reduce((n,x)=>n+x.amount,0));return {currency,initialized:!!o,opening:o?o.offset:null,initializedAt:o?.date||'',counted:o?.counted??null,net:net(all),current:o?m4Money_(o.offset+net(all)):null,periodIn:ins,periodOut:outs,periodNet:m4Money_(ins-outs),count:selected.length,rows:selected.sort((a,b)=>Date.parse(b.date)-Date.parse(a.date)).slice(0,200)};});return {ok:true,currencies};}
function m53Report_(ss,auth,d){m44Require_(auth,'reports');const period=m53Period_(d),profit=m44Can_(auth,'profit'),stockValue=m44Can_(auth,'stockValue'),posted=m4Rows_(ss,'Invoices').filter(i=>i.status==='posted'),chosen=posted.filter(i=>period.has(i.invoice_date)),sales=chosen.filter(i=>['sale','sale_return'].includes(i.invoice_type)),saleMap=new Map(sales.map(i=>[i.invoice_id,m40InvoiceMeta_(i)])),moves=m4Rows_(ss,'StockMovements'),adj=m53AdjustmentSources_(ss),costs=new Map(),byDay=new Map(),byProduct=new Map();let cost=0,revenue=0,purchases=0,loss=0,added=0,returnVariance=0;
 for(const i of sales){const n=(i.invoice_type==='sale'?1:-1)*m5Financial_(i).baseTotal;revenue+=n;const day=m53Day_(i.invoice_date),x=byDay.get(day)||{date:day,revenue:0,profit:0};x.revenue+=n;x.profit+=n;byDay.set(day,x);}
 for(const m of moves){if(m.status!=='posted')continue;const i=saleMap.get(m.source_id);if(i){const v=Number(m.inventory_value_delta);cost-=v;costs.set(m.source_line_id,v);byDay.get(m53Day_(i.date)).profit+=v;}if(adj.has(m.source_id)&&period.has(m.movement_date)){const v=Number(m.inventory_value_delta);if(v<0)loss-=v;else added+=v;}}
 for(const i of chosen)if(['purchase','purchase_return'].includes(i.invoice_type))purchases+=(i.invoice_type==='purchase'?1:-1)*m5Financial_(i).baseTotal;
 for(const i of chosen)if(i.invoice_type==='purchase_return'){const a=JSON.parse(i.shop_snapshot_json||'{}').accounting||{};if(a.smart_return===true)returnVariance+=Number(a.purchase_return_variance)||0;}
 if(saleMap.size){for(const l of m40RowsFor_(ss,'InvoiceItems','invoice_id',[...saleMap.keys()])){const i=saleMap.get(l.invoice_id);if(!i||!i.factor)continue;const sign=i.type==='sale'?1:-1,n=m4Money_(Number(l.net_total)*i.factor)*sign,x=byProduct.get(l.product_id)||{id:l.product_id,name:l.product_name_snapshot,quantity:0,revenue:0,profit:0};x.quantity+=sign*Number(l.quantity);x.revenue+=n;x.profit+=n+(costs.get(l.line_id)||0);byProduct.set(l.product_id,x);}}
 const expenses=m48Expenses_(ss).filter(e=>period.has(e.expense_date)).reduce((n,e)=>n+Number(e.amount),0),stock=(stockValue||auth.user.role_id==='admin')?m4Stock_(ss):{},balances=m44AnyBalance_(auth)?m30Balances_(ss).filter(b=>m44BalanceId_(ss,auth,b.contactId)):[],days=[...byDay.values()].sort((a,b)=>a.date.localeCompare(b.date)).map(x=>({date:x.date,revenue:m4Money_(x.revenue),profit:profit?m4Money_(x.profit):null})),top=[...byProduct.values()].sort((a,b)=>b.quantity-a.quantity).slice(0,10).map(x=>({...x,quantity:Math.round(x.quantity*1000)/1000,revenue:m4Money_(x.revenue),profit:profit?m4Money_(x.profit):null}));
 const debtTotals=['IQD','USD'].map(currency=>({currency,receivable:m4Money_(balances.filter(x=>x.currency===currency&&x.amount>0).reduce((n,x)=>n+x.amount,0)),payable:m4Money_(-balances.filter(x=>x.currency===currency&&x.amount<0).reduce((n,x)=>n+x.amount,0))}));
 const topProfit=profit?[...byProduct.values()].sort((a,b)=>b.profit-a.profit).slice(0,10).map(x=>({name:x.name,quantity:Math.round(x.quantity*1000)/1000,revenue:m4Money_(x.revenue),profit:m4Money_(x.profit)})):[];
 let staff=[],inactive=null;if(auth.user.role_id==='admin'){const names=new Map(m4Rows_(ss,'Users').map(x=>[x.user_id,x.display_name])),byStaff=new Map();for(const i of sales){const key=i.created_by||'',x=byStaff.get(key)||{name:names.get(key)||'حساب سابق',sales:0,returns:0,revenue:0};if(i.invoice_type==='sale')x.sales++;else x.returns++;x.revenue+=(i.invoice_type==='sale'?1:-1)*m5Financial_(i).baseTotal;byStaff.set(key,x);}staff=[...byStaff.values()].map(x=>({...x,revenue:m4Money_(x.revenue)})).sort((a,b)=>b.revenue-a.revenue);const sold=new Set();for(const m of moves){if(m.status==='posted'&&saleMap.get(m.source_id)?.type==='sale')sold.add(m.product_id);}const noSales=m4Rows_(ss,'Products').filter(p=>p.status==='active'&&stock[p.product_id]?.quantity>0&&!sold.has(p.product_id));inactive={count:noSales.length,rows:noSales.slice(0,20).map(p=>({name:p.name,quantity:stock[p.product_id].quantity}))};}
 return {ok:true,debtTotals,topProfit,staff,inactive,revenue:m4Money_(revenue),purchases:m44Can_(auth,'cost')?m4Money_(purchases):null,cost:profit?m4Money_(cost):null,grossProfit:profit?m4Money_(revenue-cost):null,expenses:profit?m4Money_(expenses):null,inventoryLoss:profit?m4Money_(loss):null,inventoryAdded:stockValue?m4Money_(added):null,purchaseReturnVariance:profit?m4Money_(returnVariance):null,netProfit:profit?m4Money_(revenue-cost-expenses-loss+returnVariance):null,stockValue:stockValue?m4Money_(Object.values(stock).reduce((n,x)=>n+x.value,0)):null,balances,days,top,saleCount:sales.filter(i=>i.invoice_type==='sale').length,returnCount:sales.filter(i=>i.invoice_type==='sale_return').length};
}
const m53PreviousPlan_=m4Plan_;
m4Plan_=function(ss,auth,a,d,rid,requests){if(a==='settings.save'&&d.currency!==m4Settings_(ss).currency&&(m53AdjustmentSources_(ss).size||m53CashOpenings_(ss).size))mabeeatiFail_('DEPENDENCY','لا يمكن تغيير عملة الأساس بعد الجرد أو تهيئة الصندوق.');if(!['stock.adjust','cash.opening'].includes(a))return m53PreviousPlan_(ss,auth,a,d,rid,requests);
 const now=new Date().toISOString(),uid=auth.user.user_id,rows=[],add=(table,key,value)=>rows.push({table,key,value}),id=(a==='stock.adjust'?'ADJ-':'CASH-')+rid;let details;
 if(a==='cash.opening'){m30Owner_(auth);if(!['IQD','USD'].includes(d.currency)||m53CashOpenings_(ss).has(d.currency))mabeeatiFail_('CONFLICT','تمت تهيئة هذا الصندوق مسبقاً أو العملة غير صالحة.');const counted=m4Money_(m4Number_(d.amount,0,1e12)),net=m53CashSummary_(ss,{}).currencies.find(x=>x.currency===d.currency).net;if(net!==Number(d.expectedNet))mabeeatiFail_('CONFLICT','تغيرت حركة الصندوق؛ حدّث البيانات وأعد المطابقة.');details={requestId:rid,date:now,counted,offset:m4Money_(counted-net)};add('Settings','key',{key:'cash_opening_'+d.currency,value:JSON.stringify(details),description:'مطابقة افتتاحية للصندوق مع الحركات السابقة',updated_at:now});}
 else {m30Admin_(auth);const p=m31MatchingRows_(ss,'Products','product_id',d.id).find(x=>x.status==='active');if(!p)mabeeatiFail_('NOT_FOUND','المادة غير موجودة.');const st=m4Stock_(ss,[p.product_id])[p.product_id]||{quantity:0,value:0,cost:0},actual=m4Number_(d.actual,0,1e6);if(Math.abs(actual*1000-Math.round(actual*1000))>1e-5)mabeeatiFail_('VALIDATION','الكمية تدعم ثلاث مراتب عشرية.');if(st.quantity!==Number(d.expectedQuantity)||st.value!==Number(d.expectedValue))mabeeatiFail_('CONFLICT','تغير رصيد المادة أو قيمتها؛ حدّث البيانات قبل الجرد.');const q=Math.round((actual-st.quantity)*1000)/1000;if(!q)mabeeatiFail_('VALIDATION','لا يوجد فرق في الجرد.');if(!['count','opening','damage','loss'].includes(d.reason)||d.reason==='opening'&&st.quantity!==0||['damage','loss'].includes(d.reason)&&q>=0)mabeeatiFail_('VALIDATION','سبب التسوية لا يطابق الحركة.');if(st.quantity<0||st.value<0)mabeeatiFail_('CONFLICT','الرصيد السابق غير صالح للتسوية الآلية.');const c=q<0?st.cost:(st.quantity>0?st.cost:m4Number_(d.cost,.01,1e9));if(q>0&&!(c>0))mabeeatiFail_('VALIDATION','يلزم تكلفة موجبة للكمية المضافة.');const value=q<0&&actual===0?-st.value:m4Money_(q*c);details={product:p.product_id,before:st.quantity,after:actual,quantity:q,value,reason:d.reason,notes:m4Text_(d.notes,300,false)};add('StockMovements','movement_id',{movement_id:'M-'+id,product_id:p.product_id,location_id:'MAIN',movement_type:'adjustment_'+d.reason,source_id:id,source_line_id:'',movement_date:now,quantity_delta:q,inventory_value_delta:value,unit_cost:c,condition:d.reason==='damage'?'damaged':'saleable',status:'posted',created_by:uid,created_at:now,reversal_of:'',request_id:rid});}
 add('AuditLog','event_id',{event_id:'E-'+rid,event_date:now,user_id:uid,action:a,entity_type:a==='stock.adjust'?'StockMovements':'Settings',entity_id:id,details_json:JSON.stringify(details),request_id:rid});return {rows,result:{ok:true,id,details}};
};
function m53Dispatch_(ss,auth,a,d){m30Admin_(auth);if(a==='cash.summary')return m53CashSummary_(ss,d);const r=m4Mutation_(ss,auth,a,d);if(a==='stock.adjust'){const p=m31MatchingRows_(ss,'Products','product_id',d.id)[0];if(p){r.delta={products:[m34Product_(ss,p,m4Stock_(ss,[d.id]),mabAssalModelMap_(ss),true)],clearPending:true};}}return r;}

/* V68 — independent account-based returns. Historical prices are references, not quantity allocations. */
function m68History_(ss,d){
 const purchase=d.type==='purchase';if(!purchase&&d.type!=='sale')mabeeatiFail_('VALIDATION','نوع المرتجع غير صالح.');
 const contact=m30Contact_(ss,d.contactId);if(![purchase?'supplier':'customer','both'].includes(contact.contact_type))mabeeatiFail_('VALIDATION','اختر حساباً مناسباً للمرتجع.');
 const shop=m4Settings_(ss),invoices=m31MatchingRows_(ss,'Invoices','contact_id',contact.contact_id).filter(i=>i.status==='posted'&&i.invoice_type===d.type);
 const map=new Map(invoices.map((i,index)=>[i.invoice_id,{...m40InvoiceMeta_(i),order:index,time:Date.parse(String(i.posted_at||i.invoice_date))}]));
 const history=new Map();for(const l of m40RowsFor_(ss,'InvoiceItems','invoice_id',[...map.keys()])){
  const i=map.get(l.invoice_id),q=Number(l.quantity),net=Number(l.net_total),cost=Number(l.unit_cost_snapshot);if(!i||!(q>0)||!Number.isFinite(net)||net<0||!i.factor||i.baseCurrency!==shop.currency)continue;
  const old=history.get(l.product_id);if(old&&(old.time>i.time||(old.time===i.time&&(old.order>i.order||(old.order===i.order&&old.lineNumber>=Number(l.line_number))))))continue;
  history.set(l.product_id,{productId:l.product_id,source:l.line_id,number:i.number,date:i.date,currency:i.currency,unit:net/q,baseUnit:net/q*i.factor,cost:Number.isFinite(cost)&&cost>0?cost:null,time:i.time,order:i.order,lineNumber:Number(l.line_number)});
 }
 return {shop,contact,history};
}
function m68Quote_(p,st,h,cur,factor,purchase){
 const price=m4Money_(h?(h.currency===cur?h.unit:h.baseUnit/factor):(purchase?st.cost:Number(p.sale_price))/factor);
 const cost=purchase?st.cost:(h?.cost>0?h.cost:st.cost>0?st.cost:null);
 return {price,source:h?.source||'',cost,number:h?.number||'',date:h?.date||''};
}
function m68Plan_(ss,auth,d,rid){
 m30Admin_(auth);const {shop,contact,history}=m68History_(ss,d),purchase=d.type==='purchase',type=d.type+'_return',cur=d.currency;
 if(!shop.shop_name||!['IQD','USD'].includes(shop.currency)||!['IQD','USD'].includes(cur)||!['cash','credit'].includes(d.paymentType))mabeeatiFail_('VALIDATION','راجع العملة وطريقة التسوية.');
 const foreign=cur!==shop.currency,rate=foreign?m4Number_(d.exchangeRate,1,1e6):1,factor=foreign?(shop.currency==='IQD'?rate:1/rate):1;
 if(!Array.isArray(d.items)||!d.items.length||d.items.length>30)mabeeatiFail_('VALIDATION','المرتجع من مادة واحدة إلى 30 مادة.');
 if(Number(d.discount||0)!==0)mabeeatiFail_('VALIDATION','عدل سعر المادة مباشرة بدلاً من خصم إضافي.');
 const ids=d.items.map(x=>x?.productId),products=new Map(m34InvoiceProducts_(ss,ids).map(p=>[p.product_id,p])),stock=m4Stock_(ss,ids),cats=new Map(m4Rows_(ss,'Categories').map(c=>[c.category_id,c.name])),seen=new Set(),now=new Date().toISOString(),id='I-'+rid,uid=auth.user.user_id,plan={rows:[],result:{ok:true,invoiceId:id}},add=(table,key,value)=>plan.rows.push({table,key,value}),refs=[];let total=0,baseTotal=0,variance=0;
 for(const v of d.items){const p=products.get(v.productId),st=stock[v.productId]||{quantity:0,value:0,cost:0};if(!p||p.status!=='active'||seen.has(v.productId))mabeeatiFail_('VALIDATION','مادة غير متاحة أو مكررة.');seen.add(v.productId);
  const q=m4Number_(v.quantity,.001,1e6);if(Math.abs(q*1000-Math.round(q*1000))>1e-5)mabeeatiFail_('VALIDATION','الكمية تدعم ثلاث مراتب عشرية.');if(purchase&&(q>st.quantity||st.value<0))mabeeatiFail_('STOCK','الرصيد غير كافٍ لإرجاع '+p.name);
  const quote=m68Quote_(p,st,history.get(v.productId),cur,factor,purchase),price=m4Money_(m4Number_(v.price,0,1e9));
  if(v.source!==quote.source||Number(v.quotedPrice)!==quote.price)mabeeatiFail_('CONFLICT','تغير السعر المرجعي للمادة '+p.name+'؛ حدّث أسعار المرتجع ثم أعد الاعتماد.');
  if(price!==quote.price&&v.manualPrice!==true)mabeeatiFail_('VALIDATION','أكد تعديل السعر اليدوي للمادة '+p.name);
  if(!quote.source&&!(quote.price>0)&&v.manualPrice!==true)mabeeatiFail_('VALIDATION','لا يوجد سعر مرجعي موجب للمادة '+p.name+'؛ حدد سعر المرتجع يدوياً.');
  let cost=quote.cost;if(!purchase&&cost===null){cost=m4Number_(v.returnCost,.000001,1e12);}else if(!purchase&&Number(v.quotedCost)!==cost)mabeeatiFail_('CONFLICT','تغيرت تكلفة المادة '+p.name+'؛ حدّث أسعار المرتجع.');
  const net=m4Money_(q*price),baseNet=m4Money_(net*factor),value=purchase&&q===st.quantity?st.value:m4Money_(q*cost);if(net>1e12||baseNet>1e12||!Number.isFinite(value)||value<0||value>1e12||purchase&&value>st.value+.001)mabeeatiFail_('VALIDATION','راجع قيمة المادة '+p.name);
  total=m4Money_(total+net);baseTotal=m4Money_(baseTotal+baseNet);if(purchase)variance=m4Money_(variance+baseNet-value);
  const line=id+'-'+seen.size,sourceNote=quote.source?'مرجع السعر: '+quote.number:'سعر حالي (لا تعامل سابق)',note=sourceNote+(v.manualPrice?' · سعر يدوي':'')+(!purchase&&quote.cost===null?' · تكلفة يدوية':'');
  refs.push({productId:p.product_id,source:quote.source,number:quote.number,quotedPrice:quote.price,price,manual:!!v.manualPrice,costSource:purchase?'average':quote.cost===null?'manual':history.get(p.product_id)?.cost>0?'historical':'average'});
  add('InvoiceItems','line_id',{line_id:line,invoice_id:id,line_number:seen.size,product_id:p.product_id,product_name_snapshot:p.name,category_name_snapshot:cats.get(p.category_id)||'',quantity:q,unit_price:price,line_discount:0,invoice_discount_share:0,net_total:net,unit_cost_snapshot:value/q,original_line_id:'',return_condition:'saleable',notes:note});
  add('StockMovements','movement_id',{movement_id:'M-'+line,product_id:p.product_id,location_id:'MAIN',movement_type:type,source_id:id,source_line_id:line,movement_date:now,quantity_delta:purchase?-q:q,inventory_value_delta:purchase?-value:value,unit_cost:value/q,condition:'saleable',status:'posted',created_by:uid,created_at:now,request_id:rid});
 }
 const paid=d.paymentType==='cash'?total:0;if(Number(d.paid)!==paid)mabeeatiFail_('VALIDATION','راجع مبلغ التسوية.');
 const number=(purchase?'PRT-':'SRT-')+String(m4Rows_(ss,'Invoices').filter(x=>x.invoice_type===type).length+1).padStart(5,'0');
 const invoice={invoice_id:id,invoice_number:number,invoice_type:type,invoice_date:now,contact_id:contact.contact_id,original_invoice_id:'',supplier_reference:m4Text_(d.reference,80,false),status:'preparing',currency:cur,subtotal:total,discount_total:0,total,notes:m4Text_(d.notes,300,false),shop_snapshot_json:JSON.stringify({...shop,contact_name:contact.name,accounting:{version:5,base_currency:shop.currency,exchange_rate:foreign?rate:null,conversion_factor:factor,payment_type:d.paymentType,base_total:baseTotal,smart_return:true,purchase_return_variance:variance}}),created_by:uid,created_at:now,posted_at:now,updated_at:now,version:1,request_id:rid};
 add('Invoices','invoice_id',invoice);
 if(paid>0)add('Payments','payment_id',{payment_id:'PAY-'+rid,payment_number:'PAY-'+number,payment_date:now,direction:purchase?'in':'out',contact_id:contact.contact_id,invoice_id:id,amount:paid,currency:cur,method:'cash',status:'posted',notes:'تسوية المرتجع',created_by:uid,created_at:now,request_id:rid});
 add('AccountMovements','entry_id',{entry_id:'A-'+rid,contact_id:contact.contact_id,ledger_type:purchase?'payable':'receivable',entry_date:now,source_type:type,source_id:id,amount_delta:m4Money_(-(total-paid)),currency:cur,status:'posted',notes:'مرتجع '+number,created_by:uid,created_at:now,request_id:rid});
 add('AuditLog','event_id',{event_id:'E-'+rid,event_date:now,user_id:uid,action:'invoice.return',entity_type:'Invoices',entity_id:id,details_json:JSON.stringify({number,total,mode:'account',references:refs,variance}),request_id:rid});const order=['Invoices','InvoiceItems','StockMovements','Payments','AccountMovements','AuditLog'];plan.rows.sort((a,b)=>order.indexOf(a.table)-order.indexOf(b.table));plan.commit={table:'Invoices',key:'invoice_id',value:{...invoice,status:'posted'}};plan.result.number=number;return plan;
}
const m68OldPlan_=m4Plan_;m4Plan_=function(ss,auth,a,d,rid,requests){return a==='invoice.smartReturn'?m68Plan_(ss,auth,d,rid):m68OldPlan_(ss,auth,a,d,rid,requests);};
function m68Dispatch_(ss,auth,a,d){m30Admin_(auth);if(a==='return.history'){const h=m68History_(ss,d);return {ok:true,rows:[...h.history.values()]};}const r=m4Mutation_(ss,auth,a,d);try{r.delta=m34Delta_(ss,auth,'invoice.post',d,r);}catch(_){}return r;}

function setupMabeeati(...args){m73Invalidate_();try{return setupMabeeatiV73Base_(...args);}finally{m73Invalidate_();}}

function setupMabeeatiAccounts(...args){m73Invalidate_();try{return setupMabeeatiAccountsV73Base_(...args);}finally{m73Invalidate_();}}

function createMabeeatiFirstAdmin(...args){m73Invalidate_();try{return createMabeeatiFirstAdminV73Base_(...args);}finally{m73Invalidate_();}}

function finishMabeeatiLoginSetup(...args){m73Invalidate_();try{return finishMabeeatiLoginSetupV73Base_(...args);}finally{m73Invalidate_();}}

function importAssalCatalog(...args){m73Invalidate_();try{return importAssalCatalogV73Base_(...args);}finally{m73Invalidate_();}}

function seedMabeeatiDemoStock(...args){m73Invalidate_();try{return seedMabeeatiDemoStockV73Base_(...args);}finally{m73Invalidate_();}}

function cancelMabeeatiDemoStock(...args){m73Invalidate_();try{return cancelMabeeatiDemoStockV73Base_(...args);}finally{m73Invalidate_();}}

/* V73: revision-scoped, authenticated, bounded response cache. Never used to plan or commit writes.
 * Manual cell edits invalidate via the bound simple trigger. Structural/external writes require explicit invalidation.
 * CacheService is best-effort; missing, partial or corrupt entries are ordinary misses. */
const M73_CACHE_=new Set(['app.bootstrap','invoice.get','movement.read','account.statement','voucher.get','voucher.list','stock.history','reports.summary','product.archived','return.history','return.preview','cash.summary','expense.list','audit.list']);
const M73_READ_=new Set([...M73_CACHE_,'auth.me','users.list','backup.list','backup.preview','backup.status','invoice.resetPreview','accounts.importPreview','accounts.resetPreview','data.version','engine.rebuild']);
const M73_REV_='MAB_V73_READ_REVISION',M73_TTL_=600;
function m73Revision_(){return m77State_().rev;}
function m73Invalidate_(){m77SetRevision_(null);}
function onEdit(e){if(e&&e.range)m73Invalidate_();}
function invalidateMabeeatiCache(){const lock=LockService.getScriptLock();lock.waitLock(30000);try{m73Invalidate_();}finally{lock.releaseLock();}SpreadsheetApp.getUi().alert('تم تحديث ذاكرة القراءة.');}
function m73ResultKey_(auth,req,rev){if(!rev||!M73_CACHE_.has(req.action))return null;
 // Employee invoice edit eligibility is clock-dependent; never reuse that response.
 if(req.action==='invoice.get'&&auth.user.role_id!=='admin')return null;
 const data={...(req.data||{})};delete data.m73Fresh;
 return 'm73:'+mabeeatiHash_(JSON.stringify([m77Scope_(req.action,rev),auth.user.user_id,auth.user.role_id,auth.credential.auth_version,auth.user.permissions,req.action,data]));}
function m73ReadCache_(key,knownHead){try{const c=CacheService.getScriptCache(),head=knownHead||c.get(key);if(!head)return null;const m=JSON.parse(head);if(!Number.isInteger(m.n)||m.n<1||m.n>16||typeof m.id!=='string')return null;const keys=Array.from({length:m.n},(_,i)=>key+':'+m.id+':'+i),parts=c.getAll(keys);if(keys.some(k=>typeof parts[k]!=='string'))return null;const encoded=keys.map(k=>parts[k]).join('');const value=JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64DecodeWebSafe(encoded))).getDataAsString('UTF-8'));return value?.ok?value:null;}catch(_){return null;}}
function m73WriteCache_(key,value){try{const c=CacheService.getScriptCache(),encoded=Utilities.base64EncodeWebSafe(Utilities.gzip(Utilities.newBlob(JSON.stringify(value),'application/json')).getBytes()),n=Math.ceil(encoded.length/80000);if(n<1||n>16)return;const id=Utilities.getUuid(),parts={};for(let i=0;i<n;i++)parts[key+':'+id+':'+i]=encoded.slice(i*80000,(i+1)*80000);c.putAll(parts,M73_TTL_);c.put(key,JSON.stringify({n,id}),M73_TTL_);}catch(_){/* Cache failure cannot break the actual operation. */}}


/* V77: confirmed read acceleration, versioned aggregate cache, measured stages.
 * The canonical ledger and all write validation/commit/recovery paths remain V76.
 * The optional owner audit tables are derived snapshots, never a source for financial writes. */
var m77Trace_=null;
const M77_STATE_='MAB_V77_SCOPES';
const M77_SCOPE_NAMES_=[...M73_CACHE_,'stock','balances'];
function m77State_(){const raw=PropertiesService.getScriptProperties().getProperty(M77_STATE_);if(raw){try{const x=JSON.parse(raw);if(typeof x.rev==='string'&&x.scopes&&typeof x.scopes==='object')return x;}catch(_){}}return {rev:'initial-v77',scopes:{}};}
function m77Scope_(name,rev){const x=m77Trace_?.scopeState?.rev===rev?m77Trace_.scopeState:m77State_();return x.rev===rev?(x.scopes[name]||rev):rev;}
function m77SetRevision_(affected){const old=affected?m77State_():null,rev=Utilities.getUuid(),scopes={};if(affected){for(const k of M77_SCOPE_NAMES_)scopes[k]=affected.has(k)?rev:(old.scopes[k]||old.rev);}const state={rev,scopes};PropertiesService.getScriptProperties().setProperties({[M77_STATE_]:JSON.stringify(state),[M73_REV_]:rev});return rev;}
function m77InvalidateAction_(a){
 // Only allowlisted, dependency-reviewed actions retain unrelated cached results. Unknown/recovery/restore changes invalidate all.
 const groups={
  'category.save':['app.bootstrap','audit.list'],
  'expense.post':['app.bootstrap','reports.summary','expense.list','audit.list','cash.summary','voucher.list','voucher.get','account.statement','movement.read'],
  'product.save':['app.bootstrap','product.archived','stock.history','movement.read','return.history','return.preview','reports.summary','audit.list'],
  'contact.save':['app.bootstrap','invoice.get','movement.read','account.statement','voucher.get','voucher.list','return.history','return.preview','cash.summary','reports.summary','audit.list']
 };const x=groups[a];return m77SetRevision_(x?new Set(x):null);
}
function m77CacheHeader_(key){try{return CacheService.getScriptCache().get(key);}catch(_){return null;}}
function m77Time_(key,start){if(m77Trace_)m77Trace_[key]=(m77Trace_[key]||0)+Math.max(0,Date.now()-start);}
function mabeeatiApi(request){const started=Date.now();m77Trace_={lock:0,auth:0,read:0,write:0,dispatch:0,cache:0,hit:false,admin:false};try{const result=m77ApiCore_(request);if(result&&typeof result==='object'){// no user data or credentials in diagnostics
 const r={...result};if(r.ok&&request?.action!=='auth.login')r._m77Revision=r.m76Revision||r.revision||m77Trace_.snapshotRev||null;if(m77Trace_.admin)r._m77Perf={total:Date.now()-started,lock:m77Trace_.lock,auth:m77Trace_.auth,read:m77Trace_.read,write:m77Trace_.write,dispatch:m77Trace_.dispatch,cache:m77Trace_.cache,hit:m77Trace_.hit};return r;}return result;}finally{m77Trace_=null;}}
const m77RowsBase_=mabeeatiRows_;mabeeatiRows_=function(...a){const t=Date.now();try{return m77RowsBase_(...a);}finally{m77Time_('read',t);}};
const m77PutBase_=m34PutMany_;m34PutMany_=function(...a){const t=Date.now();try{return m77PutBase_(...a);}finally{m77Time_('write',t);}};
const m77CacheReadBase_=m73ReadCache_;m73ReadCache_=function(...a){const t=Date.now();try{return m77CacheReadBase_(...a);}finally{m77Time_('cache',t);}};
const m77CacheWriteBase_=m73WriteCache_;m73WriteCache_=function(...a){const t=Date.now();try{return m77CacheWriteBase_(...a);}finally{m77Time_('cache',t);}};
function m77StockSource_(ss){const posted=new Set(m4Rows_(ss,'Invoices').filter(i=>i.status==='posted').map(i=>i.invoice_id));m53AdjustmentSources_(ss).forEach(id=>posted.add(id));return m36ComputeStock_(m36StockRows_(ss),posted);}
function m77ReadAggregate_(kind,build){const ctx=m34Context_;if(!ctx?.m71ReadOnly)return build();const mem=ctx.m77Aggregates||(ctx.m77Aggregates=new Map());if(mem.has(kind))return JSON.parse(JSON.stringify(mem.get(kind)));const rev=m73Revision_(),key='m77agg:'+kind+':'+m77Scope_(kind,rev);const hit=m73ReadCache_(key);if(hit&&m73Revision_()===rev&&hit.kind===kind&&hit.value&&typeof hit.value==='object'){mem.set(kind,hit.value);return JSON.parse(JSON.stringify(hit.value));}const value=build();mem.set(kind,value);if(m73Revision_()===rev){ // defer compression until after the lock is released by the API
 (ctx.m77Deferred||(ctx.m77Deferred=[])).push({key,value:{ok:true,kind,value}});
 }return JSON.parse(JSON.stringify(value));}
function m77RememberCommit_(ctx,plan,id){const invoice=plan.commit.value,items=plan.rows.filter(r=>r.table==='InvoiceItems'&&r.value.invoice_id===id).map(r=>r.value),payments=plan.rows.filter(r=>r.table==='Payments'&&r.value.invoice_id===id).map(r=>r.value),moves=plan.rows.filter(r=>r.table==='StockMovements'&&r.value.source_id===id).map(r=>r.value);if(!items.length||moves.length!==items.length)return;ctx.m77Committed={id,moves};const cache=ctx.m42Matches||(ctx.m42Matches=new Map());for(const [table,key,rows] of [['Invoices','invoice_id',[invoice]],['InvoiceItems','invoice_id',items],['Payments','invoice_id',payments]])cache.set(table+'|'+JSON.stringify([key,id]),rows.map(x=>({...x})));}
function m77RebuildAudit_(ss){
 const rev=m73Revision_(),pending=m34RequestMeta_(ss).some(r=>String(r.action).startsWith('v4:')&&r.status==='pending');if(pending)mabeeatiFail_('PENDING','استكمل العمليات المعلقة قبل بناء فهرس التدقيق.');
 const stock=m77StockSource_(ss),balances=m77BalanceSource_(ss),date=new Date().toISOString();const a=Object.keys(stock).sort().map(id=>[id,stock[id].quantity,stock[id].value,stock[id].cost]),b=balances.map(x=>[x.contactId,x.currency,x.amount]).sort((x,y)=>(x[0]+'|'+x[1]).localeCompare(y[0]+'|'+y[1]));
 const definitions=[['InventoryBalances',['product_id','quantity','inventory_value','average_cost'],a],['ContactBalances',['contact_id','currency','balance'],b],['DataVersions',['revision','generated_at','stock_rows','balance_rows','checksum','purpose'],[[rev,date,a.length,b.length,mabeeatiHash_(JSON.stringify([a,b])),'AUDIT_ONLY']]]];
 const props=PropertiesService.getScriptProperties(),owned=props.getProperty('MAB_V77_AUDIT_OWNED')==='1';for(const [name,heads] of definitions){const sh=ss.getSheetByName(name);if(sh&&(!owned||JSON.stringify(sh.getRange(1,1,1,heads.length).getValues()[0])!==JSON.stringify(heads)))mabeeatiFail_('CONFLICT','جدول '+name+' موجود وليس فهرس تدقيق مبيعاتي؛ لم يتم تعديله.');}
 if(m73Revision_()!==rev)mabeeatiFail_('STALE','تغيرت البيانات أثناء التدقيق.');props.setProperty('MAB_V77_AUDIT_OWNED','1');
 // A partial snapshot is never advertised as valid: clear manifest first, publish last.
 const manifest=ss.getSheetByName('DataVersions');if(manifest&&manifest.getLastRow()>1)manifest.getRange(2,1,manifest.getLastRow()-1,manifest.getLastColumn()).clearContent();
 for(const [name,heads,rows] of definitions){let sh=ss.getSheetByName(name);if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,heads.length).setValues([heads]);sh.setFrozenRows(1);}if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,heads.length).clearContent();if(rows.length){if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());sh.getRange(2,1,rows.length,heads.length).setValues(rows);}if(name==='ContactBalances')SpreadsheetApp.flush();}
 SpreadsheetApp.flush();return {ok:true,revision:rev,stockRows:a.length,balanceRows:b.length,date,auditOnly:true};
}

/* V11: historical invoice balance from the existing posted ledger. No mutations or schema changes. */
const m110OriginalInvoice_=m4GetInvoice_;
m4GetInvoice_=function(ss,auth,id,known){
 const result=m110OriginalInvoice_(ss,auth,id,known),i=result.invoice;
 if(!i?.contactId||!m44BalanceId_(ss,auth,i.contactId))return result;
 const sourceRows=m31MatchingRows_(ss,'AccountMovements','contact_id',i.contactId);
 const ids=new Set(sourceRows.filter(r=>r.source_id===id&&r.currency===i.currency&&r.status==='posted').map(r=>r.entry_id));
 const ledger=m30Entries_(ss,i.contactId).filter(x=>x.currency===i.currency);
 // The existing ledger is ordered by append position; chronological timestamps take precedence.
 const ordered=ledger.map((e,index)=>({e,index,t:Date.parse(e.date)}));
 if(ordered.some(x=>!Number.isFinite(x.t))||ids.size!==1){i.m110Debt={available:false};return result;}
 ordered.sort((a,b)=>a.t-b.t||a.index-b.index);
 let balance=0;
 for(const {e} of ordered){
  if(!Number.isFinite(Number(e.amount))){i.m110Debt={available:false};return result;}
  const after=m4Money_(balance+Number(e.amount));
  if(ids.has(e.id)){i.m110Debt={available:true,currency:i.currency,previous:balance,after};return result;}
  balance=after;
 }
 i.m110Debt={available:false};return result;
};

// V18 shared validation for new deletions and legacy reversal migration.
function m180VoucherEntry_(p,e,reversed){
 return e.status==='posted'&&e.source_id===p.payment_id&&e.contact_id===p.contact_id&&e.currency===p.currency&&e.request_id===p.request_id&&e.ledger_type==='net'&&e.source_type===(reversed?'voucher_reverse':p.direction==='in'?'voucher_in':'voucher_out')&&Number(e.amount_delta)===(p.direction==='in'?-Number(p.amount):Number(p.amount));
}
