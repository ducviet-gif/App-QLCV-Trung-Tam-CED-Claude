/**
 * AuthService.js - Đăng nhập phía máy chủ, phiên làm việc (token) và mật khẩu
 *
 * Quy ước: mọi hàm trình duyệt gọi qua google.script.run đều nhận token phiên ở tham số đầu tiên
 * (trình duyệt tự gắn token, xem Index.html). Hàm nội bộ kết thúc bằng dấu "_" để
 * google.script.run không gọi trực tiếp được.
 */

// Bật mã hóa mật khẩu khi đưa bản này lên link /exec chính thức.
// Khi còn thử trên link Dev (dùng chung bảng tính với link /exec bản cũ) để false:
// máy chủ vẫn nhận cả mật khẩu đã mã hóa lẫn chưa mã hóa, nhưng không ghi mật khẩu mã hóa vào bảng tính.
const PASSWORD_HASH_ENABLED_ = true;

const SESSION_PREFIX_ = 'SESS_';
const SESSION_TTL_SHORT_MS_ = 12 * 60 * 60 * 1000;     // 12 giờ
const SESSION_TTL_REMEMBER_MS_ = 7 * 24 * 60 * 60 * 1000; // 7 ngày
const SESSION_EXPIRED_MSG_ = 'Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại!';
const WEAK_PASSWORDS_ = ['', '123', 'admin@123'];
const MIN_PASSWORD_LENGTH_ = 6;
const LOGIN_MAX_FAILS_ = 5;
const LOGIN_LOCK_SECONDS_ = 600;
const STAFF_CACHE_KEY_ = 'STAFF_SAFE_V1';

/* ===================== MẬT KHẨU ===================== */

function bytesToHex_(bytes) {
  return bytes.map(function(b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function hashPassword_(plain, salt) {
  const s = salt || Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s + '|' + String(plain), Utilities.Charset.UTF_8);
  return 'sha256$' + s + '$' + bytesToHex_(digest);
}

function isHashedPassword_(stored) {
  return /^sha256\$[A-Za-z0-9]+\$[0-9a-f]{64}$/.test(String(stored || ''));
}

function verifyPassword_(plain, stored) {
  const st = String(stored === undefined || stored === null ? '' : stored).trim();
  const p = String(plain === undefined || plain === null ? '' : plain).trim();
  if (!p) return false;
  if (isHashedPassword_(st)) {
    const salt = st.split('$')[1];
    return hashPassword_(p, salt) === st;
  }
  return st !== '' && st === p;
}

function encodePasswordForStorage_(plain) {
  const p = String(plain === undefined || plain === null ? '' : plain).trim();
  return PASSWORD_HASH_ENABLED_ ? hashPassword_(p) : p;
}

function writePasswordCell_(cfgSheet, rowNumber, plain) {
  const cell = cfgSheet.getRange(rowNumber, 6);
  cell.setNumberFormat('@');
  cell.setValue(encodePasswordForStorage_(plain));
}

function validateNewPassword_(newPassword) {
  const p = String(newPassword === undefined || newPassword === null ? '' : newPassword).trim();
  if (p.length < MIN_PASSWORD_LENGTH_) return 'Mật khẩu mới phải có tối thiểu ' + MIN_PASSWORD_LENGTH_ + ' ký tự!';
  if (WEAK_PASSWORDS_.indexOf(p.toLowerCase()) !== -1) return 'Mật khẩu mới quá đơn giản, vui lòng chọn mật khẩu khác!';
  return '';
}

/* ===================== NHÂN SỰ (KHÔNG KÈM MẬT KHẨU) ===================== */

/** Dựng hồ sơ nhân sự từ một dòng của sheet Config. KHÔNG bao giờ chứa mật khẩu. */
function buildStaffFromRow_(r) {
  let readNotifs = [];
  if (r[8] && String(r[8]).trim() !== '') {
    try { readNotifs = typeof r[8] === 'string' ? JSON.parse(r[8]) : r[8]; } catch(e) { readNotifs = []; }
  }
  const sRole = String(r[2] || 'Chuyên viên').trim();
  const sDeptNormPre = normalizeDepartmentNameServer_(r[3] || '');
  const isAdminDeptHead = sRole === 'Trưởng phòng' && sDeptNormPre.toLowerCase() === 'phòng hành chính';
  const isCenterRole = ['Admin', 'Giám đốc', 'Phó Giám đốc', 'Chánh Văn phòng'].indexOf(sRole) !== -1 || isAdminDeptHead;
  let allowedMenus = isCenterRole
    ? ['dashboard', 'work', 'personal', 'stats', 'contracts', 'enrollment', 'projects']
    : ['work', 'personal', 'stats', 'contracts', 'enrollment'];
  // Menu lưu ở Cột U (index 20) hoặc Cột J (index 9)
  const rawMenu = (r[20] && String(r[20]).trim() !== '') ? r[20] : (r[9] && String(r[9]).trim() !== '' ? r[9] : '');
  if (rawMenu) {
    try {
      const parsed = typeof rawMenu === 'string' ? JSON.parse(rawMenu) : rawMenu;
      if (Array.isArray(parsed)) {
        allowedMenus = parsed.map(function(m) { return String(m).trim() === 'contract' ? 'contracts' : String(m).trim(); });
      }
    } catch(e) {}
  }

  let sEmail = String(r[18] || '').trim();
  if (!sEmail && r[9] && String(r[9]).indexOf('@') !== -1) sEmail = String(r[9]).trim();

  let managedDepts = [];
  if (r[26] && String(r[26]).trim() !== '') {
    try {
      const parsedMd = typeof r[26] === 'string' ? JSON.parse(r[26]) : r[26];
      if (Array.isArray(parsedMd)) {
        managedDepts = Array.from(new Set(parsedMd.map(function(x) { return normalizeDepartmentNameServer_(x); }).filter(Boolean)));
      }
    } catch(e) {
      managedDepts = Array.from(new Set(String(r[26]).split(',').map(function(x) { return normalizeDepartmentNameServer_(x); }).filter(Boolean)));
    }
  }

  const rawViewAll = r[28];
  const viewAllCenter = isCenterRole || String(rawViewAll || '').trim().toUpperCase() === 'TRUE' || rawViewAll === true;
  const normStaffDept = normalizeDepartmentNameServer_(r[3] || '') || (sRole === 'Chánh Văn phòng' ? 'Phòng Hành chính' : '');

  return {
    id: String(r[0]),
    name: String(r[1]).trim(),
    role: sRole,
    dept: normStaffDept,
    username: String(r[4] || '').trim().toLowerCase(),
    status: String(r[6] || 'Active').trim() === 'Inactive' ? 'Inactive' : 'Active',
    theme: String(r[7] || 'indigo').trim() || 'indigo',
    readNotifs: Array.isArray(readNotifs) ? readNotifs : [],
    email: sEmail,
    allowedMenus: allowedMenus,
    managedDepts: managedDepts,
    viewAllCenter: viewAllCenter
  };
}

/** Danh sách nhân sự an toàn (không mật khẩu), có bộ đệm ngắn hạn. */
function getSafeStaffList_() {
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get(STAFF_CACHE_KEY_);
    if (cached) return JSON.parse(cached);
  } catch(e) {}
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  const list = [];
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const rows = cfgSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] && rows[i][1]) list.push(buildStaffFromRow_(rows[i]));
    }
  }
  try {
    const json = JSON.stringify(list);
    if (json.length < 90000) cache.put(STAFF_CACHE_KEY_, json, 300);
  } catch(e) {}
  return list;
}

function clearStaffCache_() {
  try { CacheService.getScriptCache().remove(STAFF_CACHE_KEY_); } catch(e) {}
}

/* ===================== PHÂN QUYỀN DÙNG CHUNG ===================== */

function isChiefOfOfficeServer_(user) {
  if (!user) return false;
  const r = String(user.role || '').trim();
  const d = String(user.dept || '').trim().toLowerCase();
  return r === 'Chánh Văn phòng' || (r === 'Trưởng phòng' && (d === 'phòng hành chính' || d === 'phòng hành chính - tổng hợp'));
}

function canViewAllCenterServer_(user) {
  if (!user) return false;
  return isAdminRoleServer_(user) || isDirectorateRoleServer_(user) || isChiefOfOfficeServer_(user) || user.viewAllCenter === true;
}

/** Bản sao phía máy chủ của hasMenuAccess() trên trình duyệt (bỏ ngoại lệ "quản lý hợp đồng" - xử lý riêng). */
function hasMenuServer_(user, menuKey) {
  if (!user) return false;
  const uRole = String(user.role || '').trim().toLowerCase();
  const uName = String(user.username || '').trim().toLowerCase();
  if (uRole === 'admin' || uName === 'admin' || uName === 'vietnd') return true;
  const key = String(menuKey || '').trim().toLowerCase();
  const menus = Array.isArray(user.allowedMenus) ? user.allowedMenus.map(function(m) { return String(m).trim().toLowerCase(); }) : [];
  if (key === 'dashboard') {
    if (['giám đốc', 'phó giám đốc', 'chánh văn phòng'].indexOf(uRole) !== -1 || isChiefOfOfficeServer_(user)) return true;
    if (menus.length > 0) return menus.indexOf('dashboard') !== -1;
    return user.viewAllCenter === true;
  }
  if (menus.length === 0) return true;
  if (key === 'contracts') return menus.indexOf('contracts') !== -1 || menus.indexOf('contract') !== -1;
  if (key === 'enrollment') return menus.indexOf('enrollment') !== -1 || menus.indexOf('ts') !== -1;
  if (key === 'projects') return ['projects', 'project', 'cntt', 'da'].some(function(k) { return menus.indexOf(k) !== -1; });
  return menus.indexOf(key) !== -1;
}

function requireMenu_(user, menuKey, label) {
  if (!hasMenuServer_(user, menuKey)) {
    throw new Error('Bạn không có quyền truy cập phân hệ ' + (label || menuKey) + '!');
  }
}

function requireAdmin_(user, actionLabel) {
  if (!isAdminRoleServer_(user)) {
    throw new Error('Chỉ Quản trị viên (Admin) mới có quyền ' + (actionLabel || 'thực hiện thao tác này') + '!');
  }
}

/* ===================== PHIÊN ĐĂNG NHẬP ===================== */

function createSession_(userId, remember) {
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const exp = Date.now() + (remember ? SESSION_TTL_REMEMBER_MS_ : SESSION_TTL_SHORT_MS_);
  PropertiesService.getScriptProperties().setProperty(SESSION_PREFIX_ + token, JSON.stringify({ uid: String(userId), exp: exp }));
  return token;
}

function cleanupExpiredSessions_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const all = props.getProperties();
    const now = Date.now();
    Object.keys(all).forEach(function(k) {
      if (k.indexOf(SESSION_PREFIX_) !== 0) return;
      try {
        const s = JSON.parse(all[k]);
        if (!s || !s.exp || s.exp < now) props.deleteProperty(k);
      } catch(e) { props.deleteProperty(k); }
    });
  } catch(e) {
    Logger.log('cleanupExpiredSessions_ error: ' + e);
  }
}

/** Xác định người dùng từ token. Ném lỗi "Phiên đăng nhập hết hạn" nếu token không hợp lệ. */
function requireUser_(token) {
  const t = String(token || '').trim();
  if (t.length < 30 || !/^[A-Za-z0-9-]+$/.test(t)) throw new Error(SESSION_EXPIRED_MSG_);
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(SESSION_PREFIX_ + t);
  if (!raw) throw new Error(SESSION_EXPIRED_MSG_);
  let sess = null;
  try { sess = JSON.parse(raw); } catch(e) {}
  if (!sess || !sess.exp || sess.exp < Date.now()) {
    props.deleteProperty(SESSION_PREFIX_ + t);
    throw new Error(SESSION_EXPIRED_MSG_);
  }
  const user = getSafeStaffList_().find(function(s) { return String(s.id) === String(sess.uid); });
  if (!user || user.status === 'Inactive') {
    props.deleteProperty(SESSION_PREFIX_ + t);
    throw new Error(SESSION_EXPIRED_MSG_);
  }
  return user;
}

/* ===================== CÁC HÀM TRÌNH DUYỆT GỌI ===================== */

/**
 * Đăng nhập. Tham số đầu là token (trống khi chưa đăng nhập) do trình duyệt tự gắn.
 */
function login(_token, username, password, remember) {
  const u = String(username || '').trim().toLowerCase();
  const p = String(password === undefined || password === null ? '' : password).trim();
  if (!u || !p) return { success: false, message: 'Vui lòng nhập đầy đủ tên đăng nhập và mật khẩu!' };

  const cache = CacheService.getScriptCache();
  const failKey = 'LOGIN_FAIL_' + Utilities.base64EncodeWebSafe(u).slice(0, 200);
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= LOGIN_MAX_FAILS_) {
    return { success: false, message: 'Bạn đã nhập sai quá ' + LOGIN_MAX_FAILS_ + ' lần. Tài khoản tạm khóa đăng nhập 10 phút, vui lòng thử lại sau!' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  const rows = (cfgSheet && cfgSheet.getLastRow() > 1) ? cfgSheet.getDataRange().getValues() : [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || !r[1]) continue;
    if (String(r[4] || '').trim().toLowerCase() !== u) continue;
    const stored = (r[5] !== undefined && r[5] !== null) ? r[5] : '123';
    if (!verifyPassword_(p, stored)) continue;

    const user = buildStaffFromRow_(r);
    if (user.status === 'Inactive') {
      return { success: false, message: 'Tài khoản của bạn hiện đang bị tạm khóa (Inactive). Vui lòng liên hệ Quản trị viên!' };
    }

    // Nâng cấp mật khẩu cũ (chưa mã hóa) sang dạng mã hóa khi đã bật chế độ mã hóa
    if (PASSWORD_HASH_ENABLED_ && !isHashedPassword_(stored)) {
      try { writePasswordCell_(cfgSheet, i + 1, p); } catch(e) { Logger.log('Upgrade hash error: ' + e); }
    }

    cache.remove(failKey);
    cleanupExpiredSessions_();
    const token = createSession_(user.id, !!remember);
    return {
      success: true,
      token: token,
      user: user,
      mustChangePassword: WEAK_PASSWORDS_.indexOf(p.toLowerCase()) !== -1 || p.length < MIN_PASSWORD_LENGTH_
    };
  }

  cache.put(failKey, String(fails + 1), LOGIN_LOCK_SECONDS_);
  return { success: false, message: 'Tên đăng nhập hoặc mật khẩu không chính xác! Vui lòng kiểm tra lại.' };
}

/** Kiểm tra phiên đã lưu khi mở lại trang. */
function resumeSession(token) {
  const user = requireUser_(token);
  return { success: true, user: user };
}

function logout(token) {
  const t = String(token || '').trim();
  if (t) {
    try { PropertiesService.getScriptProperties().deleteProperty(SESSION_PREFIX_ + t); } catch(e) {}
  }
  return { success: true };
}

/** Người dùng tự đổi mật khẩu: bắt buộc nhập đúng mật khẩu cũ. */
function changePassword(token, oldPassword, newPassword) {
  const user = requireUser_(token);
  acquireWriteLock_();
  const errMsg = validateNewPassword_(newPassword);
  if (errMsg) return { success: false, message: errMsg };
  if (String(oldPassword || '').trim() === String(newPassword || '').trim()) {
    return { success: false, message: 'Mật khẩu mới phải khác mật khẩu hiện tại!' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  if (!cfgSheet) return { success: false, message: 'Không tìm thấy bảng cấu hình' };
  const rows = cfgSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(user.id)) {
      const stored = (rows[i][5] !== undefined && rows[i][5] !== null) ? rows[i][5] : '123';
      if (!verifyPassword_(oldPassword, stored)) {
        return { success: false, message: 'Mật khẩu hiện tại không đúng!' };
      }
      writePasswordCell_(cfgSheet, i + 1, newPassword);
      SpreadsheetApp.flush();
      try { logSystemAction_('Hệ thống', user.id, 'Đổi mật khẩu', 'Người dùng tự đổi mật khẩu', user); } catch(e) {}
      return { success: true };
    }
  }
  return { success: false, message: 'Không tìm thấy tài khoản để đổi mật khẩu' };
}

/** Admin đặt lại mật khẩu cho người khác. */
function adminResetPassword(token, userId, newPassword) {
  const admin = requireUser_(token);
  requireAdmin_(admin, 'đặt lại mật khẩu');
  acquireWriteLock_();
  const p = String(newPassword === undefined || newPassword === null ? '' : newPassword).trim();
  if (!p) return { success: false, message: 'Vui lòng nhập mật khẩu mới!' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  const rows = cfgSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(userId)) {
      writePasswordCell_(cfgSheet, i + 1, p);
      SpreadsheetApp.flush();
      try { logSystemAction_('Hệ thống', String(userId), 'Đặt lại mật khẩu', 'Admin đặt lại mật khẩu cho ' + rows[i][1], admin); } catch(e) {}
      return { success: true };
    }
  }
  return { success: false, message: 'Không tìm thấy tài khoản' };
}

/* ===================== LỌC DỮ LIỆU THEO NGƯỜI DÙNG ===================== */

function lowerTrim_(v) {
  return String(v === undefined || v === null ? '' : v).trim().toLowerCase();
}

/** Quy tắc xem ý kiến chỉ đạo (bản sao của canViewDirectionItem phía trình duyệt). */
function canViewDirectionServer_(dir, hostDept, user) {
  if (!dir || !user) return false;
  if (isAdminRoleServer_(user)) return true;
  const myName = lowerTrim_(user.name);
  const author = lowerTrim_(dir.author);
  if (isDirectorateRoleServer_(user)) return myName !== '' && author === myName;
  if (isSameDeptServer_(user.dept, hostDept)) return true;
  return myName !== '' && author === myName;
}

function filterDirectionsForUser_(list, hostDept, user) {
  if (!Array.isArray(list)) return [];
  return list.filter(function(d) { return canViewDirectionServer_(d, hostDept, user); });
}

/** Phòng chủ trì của một dòng nhiệm vụ trên sheet (Cấp 2 lấy theo phòng của nhiệm vụ cha). */
function getHostDeptFromRows_(taskRows, rowIdx) {
  const row = taskRows[rowIdx];
  const parentId = String(row[22] || '').trim();
  if (parentId) {
    for (let j = 1; j < taskRows.length; j++) {
      if (String(taskRows[j][0]) === parentId) return String(taskRows[j][1] || '').trim();
    }
  }
  return String(row[1] || '').trim();
}

/**
 * Chỉ trả về phần dữ liệu người dùng được phép xem.
 * - Nhiệm vụ Cấp 1: toàn Trung tâm (Admin, BGĐ, Chánh VP, người bật viewAllCenter) hoặc phòng mình chủ trì / phối hợp,
 *   hoặc mình là chủ trì / phối hợp / người giao / người theo dõi.
 * - Nhiệm vụ Cấp 2: phòng chủ trì (hoặc Admin, hoặc người trực tiếp tham gia). Với nhiệm vụ Cấp 2 của phòng khác
 *   mà người dùng xem được nhiệm vụ cha: chỉ gửi bản rút gọn (ẩn tên, nội dung) để số liệu thống kê không đổi.
 * - Hợp đồng/Hóa đơn, Tuyển sinh, Dự án: theo quyền phân hệ.
 */
function scopeAppDataForUser_(raw, user) {
  const isAdmin = isAdminRoleServer_(user);
  const viewAll = canViewAllCenterServer_(user);
  const uDept = lowerTrim_(user.dept);
  const uName = lowerTrim_(user.name);
  const uid = String(user.id);

  const allTasks = Array.isArray(raw.tasks) ? raw.tasks : [];
  const byId = {};
  allTasks.forEach(function(t) { byId[String(t.id)] = t; });

  const hostDeptOf = function(t) {
    if (t.parentId && byId[String(t.parentId)]) return String(byId[String(t.parentId)].department || '').trim();
    return String(t.department || '').trim();
  };
  const isInvolved = function(t) {
    if (uName) {
      if (lowerTrim_(t.lead).indexOf(uName) !== -1) return true;
      if (lowerTrim_(t.collab).indexOf(uName) !== -1) return true;
      if (lowerTrim_(t.assignedBy) === uName) return true;
    }
    return Array.isArray(t.watchers) && t.watchers.map(String).indexOf(uid) !== -1;
  };
  const isFullyVisible = function(t) {
    if (isAdmin) return true;
    const host = lowerTrim_(hostDeptOf(t));
    if (t.parentId) return (uDept !== '' && host === uDept) || isInvolved(t);
    if (viewAll) return true;
    if (uDept !== '' && host === uDept) return true;
    const collabs = Array.isArray(t.collabDepartments) ? t.collabDepartments : [];
    if (uDept !== '' && collabs.some(function(d) { return lowerTrim_(d) === uDept; })) return true;
    return isInvolved(t);
  };

  const visibleIds = {};
  allTasks.forEach(function(t) { if (isFullyVisible(t)) visibleIds[String(t.id)] = true; });

  const HIDDEN_TEXT = '(Nội dung nhiệm vụ Cấp 2 của phòng khác được ẩn)';
  const tasks = [];
  allTasks.forEach(function(t) {
    const id = String(t.id);
    if (visibleIds[id]) {
      const copy = Object.assign({}, t);
      copy.directionsList = filterDirectionsForUser_(t.directionsList, hostDeptOf(t), user);
      tasks.push(copy);
    } else if (t.parentId && visibleIds[String(t.parentId)]) {
      // Bản rút gọn: giữ số liệu thống kê, ẩn tên và nội dung
      tasks.push({
        id: t.id, parentId: t.parentId, department: t.department, workType: t.workType,
        year: t.year, month: t.month, week: t.week,
        title: 'Nhiệm vụ Cấp 2 (ẩn nội dung)',
        lead: t.lead, collab: t.collab, deadline: t.deadline, actualDate: t.actualDate,
        priority: t.priority, status: t.status,
        result: t.result ? HIDDEN_TEXT : '', product: t.product ? HIDDEN_TEXT : '',
        issues: t.issues ? HIDDEN_TEXT : '', solution: t.solution ? HIDDEN_TEXT : '',
        directionsList: [], weight: t.weight, watchers: [], checklist: [],
        createdAt: t.createdAt, assignedBy: t.assignedBy,
        collabDepartments: t.collabDepartments || [], history: [], _redacted: true
      });
    }
  });

  // Hợp đồng & Hóa đơn
  let contracts = [];
  let invoices = [];
  const allContracts = Array.isArray(raw.contracts) ? raw.contracts : [];
  const allInvoices = Array.isArray(raw.invoices) ? raw.invoices : [];
  if (hasMenuServer_(user, 'contracts')) {
    contracts = allContracts;
    invoices = allInvoices;
  } else if (uName) {
    contracts = allContracts.filter(function(c) { return lowerTrim_(c.manager) === uName; });
    const cIds = {};
    contracts.forEach(function(c) { cIds[String(c.id)] = true; });
    invoices = allInvoices.filter(function(inv) { return cIds[String(inv.contract_id)]; });
  }

  const canEnroll = hasMenuServer_(user, 'enrollment');
  const canProjects = hasMenuServer_(user, 'projects');
  const canContracts = contracts.length > 0 || hasMenuServer_(user, 'contracts');

  // Nhật ký: Admin xem toàn bộ; người khác chỉ nhật ký của đối tượng mình được xem
  let logs = Array.isArray(raw.systemActionLogs) ? raw.systemActionLogs : [];
  if (!isAdmin) {
    const fullIds = {};
    tasks.forEach(function(t) { if (!t._redacted) fullIds[String(t.id)] = true; });
    logs = logs.filter(function(l) {
      const tid = String(l.targetId || l.taskId || '');
      const mod = String(l.module || '');
      if (fullIds[tid]) return true;
      if (mod === 'Hợp đồng tuyển sinh') return canEnroll;
      if (mod === 'Dự án CNTT') return canProjects;
      if (mod === 'Hợp đồng & Hóa đơn') return canContracts;
      return false;
    });
  }

  return {
    success: true,
    tasks: tasks,
    contracts: contracts,
    invoices: invoices,
    tsContracts: canEnroll ? (raw.tsContracts || []) : [],
    tsWishes: canEnroll ? (raw.tsWishes || []) : [],
    tsAuditSummary: canEnroll ? raw.tsAuditSummary : null,
    systemActionLogs: logs,
    projectsData: canProjects ? raw.projectsData : null,
    config: raw.config,
    currentUser: user
  };
}

/* ===================== KHÓA GHI DỮ LIỆU ===================== */

/**
 * Khóa ghi dùng chung toàn hệ thống: mỗi lúc chỉ một thao tác ghi xuống Google Sheet,
 * tránh hai người lưu cùng lúc ghi đè / lệch dòng của nhau. Apps Script tự nhả khóa khi lệnh gọi kết thúc.
 */
function acquireWriteLock_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Hệ thống đang bận xử lý thao tác của người khác. Vui lòng thử lại sau ít giây!');
  }
  // Sắp ghi dữ liệu: bỏ bộ đệm dữ liệu thô để lần tải sau đọc bản mới (người đọc chỉ dựng lại bộ đệm khi đã có khóa này)
  try { clearAppCache_(RAW_APP_CACHE_KEY_); } catch (e) {}
  return lock;
}

/** Mã định danh không trùng: thời điểm + chuỗi ngẫu nhiên. */
function newUniqueId_(prefix) {
  return String(prefix || '') + Date.now() + '_' + Math.random().toString(36).slice(2, 8);
}

/* ===================== ĐO THỜI GIAN XỬ LÝ ===================== */

/** Bộ đo thời gian từng bước; kết quả ghi vào nhật ký Apps Script và trả về trình duyệt (xem F12 Console). */
function newTimer_(name) {
  const t0 = Date.now();
  let last = t0;
  const steps = {};
  return {
    mark: function(step) { const now = Date.now(); steps[step] = (steps[step] || 0) + (now - last); last = now; },
    done: function() {
      const total = Date.now() - t0;
      const out = { name: name, totalMs: total, steps: steps };
      try { console.log(name + ' ' + total + 'ms ' + JSON.stringify(steps)); } catch (e) {}
      return out;
    }
  };
}

/* ===================== HÀNG ĐỢI EMAIL THÔNG BÁO ===================== */

const MAIL_QUEUE_PREFIX_ = 'MAILQ_';

/** Đưa email thông báo nhiệm vụ vào hàng đợi (không gửi ngay để người dùng không phải chờ). */
function queueTaskEmail_(task, actor, actionTitle) {
  try {
    const job = {
      task: {
        title: task.title || '', lead: task.lead || '', collab: task.collab || '', deadline: task.deadline || '',
        weight: task.weight || 3, status: task.status || '', result: task.result || '', issues: task.issues || '',
        collabDepartments: Array.isArray(task.collabDepartments) ? task.collabDepartments : []
      },
      actor: { name: actor && actor.name || '', role: actor && actor.role || '' },
      action: String(actionTitle || ''),
      at: Date.now()
    };
    if (job.task.deadline instanceof Date) job.task.deadline = Utilities.formatDate(job.task.deadline, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    PropertiesService.getScriptProperties().setProperty(MAIL_QUEUE_PREFIX_ + Date.now() + '_' + Math.random().toString(36).slice(2, 7), JSON.stringify(job));
  } catch (e) {
    try { console.warn('Không xếp được email vào hàng đợi: ' + e); } catch (e2) {}
  }
}

/**
 * Gửi các email đang chờ. Trình duyệt tự gọi ngầm ngay sau khi lưu xong (người dùng không phải chờ).
 * Dùng khóa tài liệu riêng (không chặn các thao tác ghi dữ liệu).
 */
function flushPendingEmails(token) {
  requireUser_(token);
  const lock = LockService.getDocumentLock();
  if (!lock || !lock.tryLock(1000)) return { success: true, sent: 0, busy: true };
  let sent = 0;
  try {
    const props = PropertiesService.getScriptProperties();
    const all = props.getProperties();
    const keys = Object.keys(all).filter(k => k.indexOf(MAIL_QUEUE_PREFIX_) === 0).sort().slice(0, 20);
    keys.forEach(function(k) {
      let job = null;
      try { job = JSON.parse(all[k]); } catch (e) {}
      props.deleteProperty(k); // xóa trước để không bao giờ gửi trùng
      if (!job) return;
      if (Date.now() - Number(job.at || 0) > 3 * 24 * 3600 * 1000) return; // bỏ email quá cũ
      try { notifyTaskEmail_(job.task, job.actor, job.action); sent++; } catch (e) { try { console.warn('Lỗi gửi email: ' + e); } catch (e2) {} }
    });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
  return { success: true, sent: sent };
}
