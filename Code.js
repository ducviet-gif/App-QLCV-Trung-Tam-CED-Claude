/**
 * HỆ THỐNG QUẢN LÝ KẾ HOẠCH & NHIỆM VỤ & HỢP ĐỒNG - GOOGLE APPS SCRIPT
 */

const SHEETS = {
  TASKS: 'Tasks',
  HISTORY: 'History',
  CONFIG: 'Config',
  CONTRACTS: 'Contracts',
  INVOICES: 'Invoices'
};

/**
 * Hàm tìm kiếm Sheet thông minh:
 * Tự động nhận diện tab bất kể tiếng Anh hay tiếng Việt có/không dấu
 */
function findSheet_(ss, possibleNames, headerKeywords) {
  if (!ss) return null;
  // 1. Tìm chính xác theo tên
  for (let i = 0; i < possibleNames.length; i++) {
    const s = ss.getSheetByName(possibleNames[i]);
    if (s) return s;
  }
  
  const allSheets = ss.getSheets();
  const cleanStr = function(str) {
    return String(str || '').toLowerCase()
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9]/g, '');
  };
    
  const cleanTargets = possibleNames.map(cleanStr);
  // 2. Tìm không phân biệt hoa thường và không dấu
  for (let i = 0; i < allSheets.length; i++) {
    const sName = cleanStr(allSheets[i].getName());
    if (cleanTargets.includes(sName)) return allSheets[i];
  }
  
  // 3. Quét header nếu không tìm thấy theo tên
  if (headerKeywords && headerKeywords.length > 0) {
    const cleanKw = headerKeywords.map(cleanStr);
    for (let i = 0; i < allSheets.length; i++) {
      const sheet = allSheets[i];
      if (sheet.getLastRow() >= 1) {
        const topRow = sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn(), 25)).getValues()[0];
        const matchCount = topRow.filter(cell => {
          const cStr = cleanStr(cell);
          return cleanKw.some(kw => cStr.includes(kw));
        }).length;
        if (matchCount >= 2) return sheet;
      }
    }
  }
  return null;
}

function normalizeDepartmentNameServer_(name) {
  const raw = String(name || '').trim();
  if (!raw) return '';
  const low = raw.toLowerCase().replace(/\s+/g, ' ').replace(/[–—]/g, '-');
  if (low === 'phòng hành chính - tổng hợp' || low === 'phong hanh chinh - tong hop' || low === 'phòng hành chính tổng hợp') {
    return 'Phòng Hành chính';
  }
  return raw;
}

function getTasksSheet_(ss) {
  let s = findSheet_(ss, ['Tasks', 'NhiemVu', 'Nhiệm vụ', 'Nhiem_Vu', 'DanhSachNhiemVu'], ['department', 'phongban', 'lead', 'chutri', 'title']);
  if (!s) s = ss.getSheetByName(SHEETS.TASKS) || ss.insertSheet(SHEETS.TASKS);
  return s;
}

function getConfigSheet_(ss) {
  let s = findSheet_(ss, ['Config', 'CauHinh', 'Cấu hình', 'Cau_Hinh', 'Settings', 'ThietLap'], ['staffid', 'staffname', 'username', 'password', 'chucdanh']);
  if (!s) s = ss.getSheetByName(SHEETS.CONFIG) || ss.insertSheet(SHEETS.CONFIG);
  return s;
}

function getHistorySheet_(ss) {
  let s = findSheet_(ss, ['History', 'LichSu', 'Lịch sử', 'Lich_Su', 'NhatKy'], ['taskid', 'action', 'details', 'nhatky']);
  if (!s) s = ss.getSheetByName(SHEETS.HISTORY) || ss.insertSheet(SHEETS.HISTORY);
  return s;
}

function logSystemAction_(moduleName, targetId, action, details, user) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;
    const histSheet = getHistorySheet_(ss);
    if (!histSheet) return;

    if (histSheet.getLastRow() === 0) {
      histSheet.appendRow(['id', 'target_id', 'author', 'role', 'action', 'details', 'timestamp', 'module']);
      histSheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#1E3A8A').setFontColor('#FFFFFF');
    } else {
      if (histSheet.getLastColumn() < 8) {
        histSheet.getRange(1, 8).setValue('module').setFontWeight('bold');
      }
    }

    const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    const uName = (user && user.name) ? user.name : 'System';
    const uRole = (user && user.role) ? user.role : (user && user.dept ? user.dept : 'Thành viên');

    histSheet.appendRow([
      String(Date.now()),
      String(targetId || ''),
      uName,
      uRole,
      String(action || ''),
      String(details || ''),
      timeStr,
      String(moduleName || 'Quản lý nhiệm vụ')
    ]);
  } catch(e) {
    Logger.log('logSystemAction_ error: ' + e);
  }
}

function getContractsSheet_(ss) {
  let s = findSheet_(ss, ['Contracts', 'HopDong', 'Hợp đồng', 'Hop_Dong', 'DanhSachHopDong'], ['contract', 'hopdong', 'partner', 'doitac', 'value']);
  if (!s) s = ss.getSheetByName(SHEETS.CONTRACTS) || ss.insertSheet(SHEETS.CONTRACTS);
  return s;
}

function getInvoicesSheet_(ss) {
  let s = findSheet_(ss, ['Invoices', 'HoaDon', 'Hóa đơn', 'Hoa_Don', 'DanhSachHoaDon'], ['invoice', 'hoadon', 'symbol', 'kyhieu', 'vat']);
  if (!s) s = ss.getSheetByName(SHEETS.INVOICES) || ss.insertSheet(SHEETS.INVOICES);
  return s;
}

function getTsContractsSheet_(ss) {
  let s = findSheet_(ss, ['TS_TienDoHopDong', 'TienDoHopDong', 'TS_Contracts']);
  if (!s) {
    s = ss.insertSheet('TS_TienDoHopDong');
    const headers = [
      'id', 'stt', 'schoolCode', 'schoolName', 'groupType', 'compositeNote',
      'paidWishes', 'amountTT', 'amountVT', 'isUnder1M',
      'address', 'mst', 'stk',
      'htName', 'htPhone', 'htEmail',
      'hpName', 'hpPhone', 'hpEmail',
      'tpName', 'tpPhone', 'tpEmail',
      'cbName', 'cbPhone', 'cbEmail',
      'hdSendDate', 'hdStatus', 'hdNote', 'hdHardSent', 'hdHardReceived', 'hdFeedback',
      'plStatus', 'tlSendDate', 'tlStatus', 'tlHardReceived',
      'bkHanded', 'bkSets', 'bkNote', 'progressHistory', 'updatedAt', 'updatedBy', 'year', 'isComposite', 'childSchoolCodes', 'compositeType'
    ];
    s.appendRow(headers);
    s.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1E3A8A').setFontColor('#FFFFFF');
    s.setFrozenRows(1);

    if (typeof TS_SEED_DATA !== 'undefined' && TS_SEED_DATA.contractProgress) {
      // Ghép giá trị theo đúng tên cột (đủ toàn bộ tiêu đề), không phụ thuộc vị trí
      const nowSeed = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      const rows = TS_SEED_DATA.contractProgress.map(c => headers.map(h => {
        if (h === 'updatedAt') return nowSeed;
        if (h === 'updatedBy') return 'System';
        if (h === 'year') return Number(c.year) || 2026;
        if (h === 'isUnder1M' || h === 'bkHanded' || h === 'isComposite') return c[h] ? 'TRUE' : 'FALSE';
        if (h === 'progressHistory' || h === 'childSchoolCodes') {
          const v = c[h];
          if (Array.isArray(v)) return JSON.stringify(v);
          return (typeof v === 'string' && v) ? v : '[]';
        }
        if (h === 'compositeType') return c[h] || 'INDEPENDENT';
        const v = c[h];
        return (v === undefined || v === null) ? '' : v;
      }));
      if (rows.length > 0) {
        s.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
    }
  }
  return s;
}

function getTsWishesSheet_(ss) {
  let s = findSheet_(ss, ['TS_SoLieuGoc', 'SoLieuGoc', 'TS_Wishes']);
  if (!s) {
    s = ss.insertSheet('TS_SoLieuGoc');
    const headers = [
      'id', 'schoolCode', 'schoolName', 'groupType', 'parentCode',
      'paidWishes', 'rateTT', 'rateVT', 'amountTT', 'amountVT',
      'isUnder1M', 'note', 'updatedAt', 'updatedBy'
    ];
    s.appendRow(headers);
    s.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0D9488').setFontColor('#FFFFFF');
    s.setFrozenRows(1);

    if (typeof TS_SEED_DATA !== 'undefined' && TS_SEED_DATA.rawWishes) {
      const rows = TS_SEED_DATA.rawWishes.map(w => [
        w.id, w.schoolCode, w.schoolName, w.groupType, w.parentCode,
        w.paidWishes, w.rateTT, w.rateVT, w.amountTT, w.amountVT,
        w.isUnder1M ? 'TRUE' : 'FALSE', w.note, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'), 'System'
      ]);
      if (rows.length > 0) {
        s.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
    }
  }
  return s;
}


function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Hệ thống Quản Lý Kế Hoạch & Nhiệm Vụ - Cục / Trung Tâm')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Hàm nạp các file giao diện con (CSS, Views, Modals, Scripts)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * 1. Lấy toàn bộ dữ liệu từ Sheet (Tự động nhận diện cột linh hoạt và không báo lỗi biến)
 */
function fetchAllAppData(token, forceRefresh) {
  const user = requireUser_(token);
  const t0 = Date.now();
  // Chỉ Admin được yêu cầu đọc lại trực tiếp từ Google Sheet (bỏ qua bộ đệm)
  const force = !!forceRefresh && isAdminRoleServer_(user);
  const got = getRawAppDataCached_(force);
  const raw = got.raw;
  if (!raw || !raw.success) return raw;
  const result = scopeAppDataForUser_(raw, user);
  const ms = Date.now() - t0;
  console.log('fetchAllAppData: ' + got.cache + ' ' + ms + 'ms');
  result.loadInfo = { cache: got.cache, ms: ms };
  return result;
}

/**
 * Đọc toàn bộ dữ liệu thô (KHÔNG chứa mật khẩu). Chỉ dùng nội bộ, luôn lọc qua scopeAppDataForUser_ trước khi trả về trình duyệt.
 */
function buildRawAppData_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Đọc Tasks
    const taskSheet = getTasksSheet_(ss);
    const tasks = [];
    if (taskSheet && taskSheet.getLastRow() > 1) {
      const taskRows = taskSheet.getDataRange().getValues();
      const headers = taskRows[0].map(h => String(h).trim());
      
      for (let i = 1; i < taskRows.length; i++) {
        const row = taskRows[i];
        if (!row[0]) continue;
        let obj = {};
        headers.forEach((h, idx) => {
          let val = row[idx];
          if (val instanceof Date) {
            val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
          } else {
            val = val !== undefined && val !== null ? String(val) : '';
          }
          obj[h] = val;
        });
        
        // Chuẩn hóa và đảm bảo mapping đầy đủ các trường
        obj.id = String(row[0] || obj.id || '');
        obj.department = normalizeDepartmentNameServer_(row[1] || obj.department || '');
        obj.workType = String(row[2] || obj.workType || 'Theo kế hoạch');
        obj.year = row[3] !== undefined && row[3] !== '' ? Number(row[3]) : (Number(obj.year) || 2026);
        obj.month = row[4] !== undefined && row[4] !== '' ? Number(row[4]) : (Number(obj.month) || 10);
        obj.week = row[5] !== undefined && row[5] !== '' ? Number(row[5]) : (Number(obj.week) || 40);
        obj.title = String(row[6] || obj.title || '');
        obj.lead = String(row[7] || obj.lead || '');
        obj.collab = String(row[8] || obj.collab || '');
        obj.deadline = row[9] ? (row[9] instanceof Date ? Utilities.formatDate(row[9], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(row[9])) : (obj.deadline || '');
        obj.actualDate = row[10] ? (row[10] instanceof Date ? Utilities.formatDate(row[10], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(row[10])) : (obj.actualDate || '');
        obj.priority = String(row[11] || obj.priority || 'Trung bình');
        obj.status = String(row[12] || obj.status || 'Đang thực hiện');
        obj.result = String(row[13] !== undefined && row[13] !== null ? row[13] : (obj.result || ''));
        obj.product = String(row[14] !== undefined && row[14] !== null ? row[14] : (obj.product || ''));
        obj.issues = String(row[15] !== undefined && row[15] !== null ? row[15] : (obj.issues || ''));
        obj.solution = String(row[16] !== undefined && row[16] !== null ? row[16] : (obj.solution || ''));
        
        // Parse mảng ý kiến chỉ đạo (hỗ trợ hạn báo cáo & phản hồi thực hiện chỉ đạo)
        obj.directionsList = [];
        const rawDirections = row[17]; // Cột R
        if (rawDirections && String(rawDirections).trim() !== '') {
          try {
            obj.directionsList = typeof rawDirections === 'string' ? JSON.parse(rawDirections) : rawDirections;
            if (Array.isArray(obj.directionsList)) {
              obj.directionsList.forEach((d, dIdx) => {
                if (!d.id) d.id = 'DIR_' + (obj.id || i) + '_' + dIdx;
                if (d.deadline === undefined) d.deadline = '';
                if (d.execStatus === undefined) d.execStatus = '';
                if (d.responseText === undefined) d.responseText = '';
                if (d.responseBy === undefined) d.responseBy = '';
                if (d.responseAt === undefined) d.responseAt = '';
                if (d.verifiedBy === undefined) d.verifiedBy = '';
                if (d.verifiedAt === undefined) d.verifiedAt = '';
              });
              // Sắp xếp ý kiến chỉ đạo mới nhất lên trên cùng
              obj.directionsList.sort(function(a, b) {
                return parseDirectionTimeServer_(b) - parseDirectionTimeServer_(a);
              });
            }
          } catch(e) {
            obj.directionsList = [{ id: 'DIR_OLD_' + i, author: 'Lãnh đạo', role: 'Trưởng phòng', text: String(rawDirections), timestamp: '', deadline: '', execStatus: '', responseText: '', responseBy: '', responseAt: '', verifiedBy: '', verifiedAt: '' }];
          }
        }

        // Bổ sung các cột mới phía sau
        obj.weight = Number(row[18]) || 3; // Cột S (19)
        
        // Watchers
        obj.watchers = [];
        if (row[19] && String(row[19]).trim() !== '') {
          try { obj.watchers = JSON.parse(row[19]); } catch(e) { obj.watchers = []; }
        }

        // Checklist
        obj.checklist = [];
        if (row[20] && String(row[20]).trim() !== '') {
          try { obj.checklist = JSON.parse(row[20]); } catch(e) { obj.checklist = []; }
        }

        // Created At: Hỗ trợ Number, Date, hoặc ISO String
        let createdAtVal = Date.now() - (i * 1000);
        if (row[21]) {
          if (row[21] instanceof Date) {
            createdAtVal = row[21].getTime();
          } else if (!isNaN(Number(row[21])) && Number(row[21]) > 0) {
            createdAtVal = Number(row[21]);
          } else {
            const p = Date.parse(row[21]);
            if (!isNaN(p)) createdAtVal = p;
          }
        }
        obj.createdAt = createdAtVal;

        // Parent ID (Nhiệm vụ cấp 1 nếu rỗng, hoặc id của cấp 1 nếu là cấp 2) - Cột W (23)
        obj.parentId = String(row[22] !== undefined && row[22] !== null ? row[22] : (obj.parentId || obj.parent_id || '')).trim();

        // Người giao việc (Cột X - 24)
        obj.assignedBy = String(row[23] !== undefined && row[23] !== null ? row[23] : (obj.assigned_by || obj.assignedBy || '')).trim();

        // Các phòng phối hợp theo dõi (Cột Y - 25, JSON array)
        obj.collabDepartments = [];
        const rawCollabDepts = row[24];
        if (rawCollabDepts && String(rawCollabDepts).trim() !== '') {
          try {
            const parsedCd = typeof rawCollabDepts === 'string' ? JSON.parse(rawCollabDepts) : rawCollabDepts;
            if (Array.isArray(parsedCd)) {
              obj.collabDepartments = Array.from(new Set(parsedCd.map(x => normalizeDepartmentNameServer_(x)).filter(Boolean)));
            }
          } catch(e) {
            obj.collabDepartments = Array.from(new Set(String(rawCollabDepts).split(',').map(x => normalizeDepartmentNameServer_(x)).filter(Boolean)));
          }
        }

        obj.history = [];
        tasks.push(obj);
      }

      // Sắp xếp nhiệm vụ mặc định theo Độ ưu tiên (Cao -> Trung bình -> Thấp) rồi tới Hạn hoàn thành (sớm -> xa -> không hạn)
      const priorityScore = { 'Cao': 1, 'Trung bình': 2, 'Thấp': 3 };
      const getDeadlineTime = function(dStr) {
        if (!dStr || String(dStr).trim() === '') return Infinity;
        const s = String(dStr).trim().toLowerCase();
        if (s === 'không có hạn' || s === 'không hạn' || s === 'khong co han' || s === 'khong han') return Infinity;
        let parts = s.includes('-') ? s.split('-') : (s.includes('/') ? s.split('/') : []);
        if (parts.length >= 3) {
          let y = parseInt(parts[0].length === 4 ? parts[0] : parts[2]);
          let m = parseInt(parts[1]) - 1;
          let d = parseInt(parts[0].length === 4 ? parts[2] : parts[0]);
          let dt = new Date(y, m, d);
          if (!isNaN(dt.getTime())) return dt.getTime();
        }
        return Infinity;
      };

      tasks.sort((a, b) => {
        const pA = priorityScore[a.priority] || 2;
        const pB = priorityScore[b.priority] || 2;
        if (pA !== pB) return pA - pB;
        const tA = getDeadlineTime(a.deadline);
        const tB = getDeadlineTime(b.deadline);
        if (tA !== tB) return tA - tB;
        return Number(b.createdAt || 0) - Number(a.createdAt || 0);
      });
    }

    // Đọc History cho tất cả phân hệ
    const histSheet = getHistorySheet_(ss);
    const systemActionLogs = [];
    if (histSheet && histSheet.getLastRow() > 1) {
      const histRows = histSheet.getDataRange().getValues();
      const taskById = {};
      tasks.forEach(t => { taskById[String(t.id)] = t; });
      const LOG_LIMIT = 1000; // Nhật ký hệ thống chỉ gửi 1.000 dòng gần nhất; lịch sử từng nhiệm vụ vẫn đầy đủ
      const logStartIdx = Math.max(1, histRows.length - LOG_LIMIT);
      for (let i = 1; i < histRows.length; i++) {
        const hRow = histRows[i];
        const idVal = String(hRow[0] || '');
        const tId = String(hRow[1] || '');
        const author = String(hRow[2] || '');
        const role = String(hRow[3] || '');
        const action = String(hRow[4] || '');
        const details = String(hRow[5] || '');
        let timeVal = hRow[6];
        let moduleName = String(hRow[7] || '').trim();

        if (timeVal instanceof Date) {
          timeVal = Utilities.formatDate(timeVal, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
        }

        // Tự động nhận diện module nếu dòng cũ chưa có cột module
        if (!moduleName) {
          if (taskById[tId]) {
            moduleName = 'Quản lý nhiệm vụ';
          } else if (tId.startsWith('PRJ_') || action.toUpperCase().includes('DỰ ÁN') || action.toUpperCase().includes('GÓI THẦU') || action.toUpperCase().includes('BƯỚC')) {
            moduleName = 'Dự án CNTT';
          } else if (action.includes('Hợp đồng') || action.includes('Hóa đơn')) {
            moduleName = 'Hợp đồng & Hóa đơn';
          } else if (action.includes('tuyển sinh') || action.includes('trường')) {
            moduleName = 'Hợp đồng tuyển sinh';
          } else {
            moduleName = 'Quản lý nhiệm vụ';
          }
        }

        const logEntry = {
          id: idVal,
          taskId: tId,
          targetId: tId,
          author: author,
          role: role,
          action: action,
          details: details,
          timestamp: String(timeVal || ''),
          module: moduleName
        };

        if (i >= logStartIdx) systemActionLogs.unshift(logEntry);

        const matchedTask = taskById[tId];
        if (matchedTask) {
          matchedTask.history.unshift(logEntry);
        }
      }
    }

    // Đọc Config
    const cfgSheet = getConfigSheet_(ss);
    const staff = [];
    const departments = [];
    const roles = [];
    const workTypes = [];
    const contractPartners = [];
    const contractForms = [];
    const contractTypes = [];

    if (cfgSheet && cfgSheet.getLastRow() > 1) {
      const cfgRows = cfgSheet.getDataRange().getValues();
      for (let i = 1; i < cfgRows.length; i++) {
        const r = cfgRows[i];
        if (r[0] && r[1]) {
          staff.push(buildStaffFromRow_(r));
        }
        if (r[10] && String(r[10]).trim() !== '') {
          const normDept = normalizeDepartmentNameServer_(r[10]);
          if (normDept && !departments.some(d => String(d.name || '').toLowerCase() === normDept.toLowerCase())) {
            departments.push({ id: i, name: normDept }); // Cột K (10)
          }
        }
        if (r[12] && String(r[12]).trim() !== '') roles.push(String(r[12]).trim()); // Cột M (12)
        if (r[14] && String(r[14]).trim() !== '') workTypes.push(String(r[14]).trim()); // Cột O (14)
        if (r[16] && String(r[16]).trim() !== '') contractPartners.push(String(r[16]).trim()); // Cột Q (16)
        if (r[22] && String(r[22]).trim() !== '') contractForms.push(String(r[22]).trim()); // Cột W (22)
        if (r[24] && String(r[24]).trim() !== '') contractTypes.push(String(r[24]).trim()); // Cột Y (24)
      }
    }

    // Không còn nhân sự mặc định có mật khẩu sẵn: nếu sheet Config trống, chủ script cần thêm tài khoản Admin trực tiếp vào sheet.

    // DANH MỤC MẶC ĐỊNH CHUẨN CỦA ĐƠN VỊ (FALLBACK NẾU SHEET TRỐNG)
    const defaultDepts = [
      'Ban Giám đốc',
      'Phòng Tư vấn & Chuyển giao công nghệ',
      'Phòng Cơ sở dữ liệu & Chuyển đổi số',
      'Phòng Kế hoạch - Tài chính',
      'Phòng Hành chính'
    ];
    const defaultRoles = ['Admin', 'Giám đốc', 'Phó Giám đốc', 'Chánh Văn phòng', 'Trưởng phòng', 'Phó phòng', 'Trưởng nhóm', 'Chuyên viên'];
    const defaultWorkTypes = ['Nhiệm vụ Cục', 'Nhiệm vụ Trung tâm', 'Theo kế hoạch', 'Thường xuyên', 'Đột xuất'];
    const defaultPartners = ['Tập đoàn FPT', 'Tập đoàn Viettel', 'Tập đoàn VNPT', 'Công ty MISA', 'Trường Đại học Bách Khoa'];
    const defaultForms = ['Trọn gói', 'Dịch vụ thuê', 'Theo thời gian'];
    const defaultTypes = ['Xây dựng phần mềm', 'Tư vấn kỹ thuật số', 'Nâng cấp CSDL', 'Bảo trì hệ thống'];

    // Nếu danh mục phòng ban bị trống, quét thêm từ danh sách nhiệm vụ thực tế
    if (departments.length === 0) {
      const taskDepts = Array.from(new Set(tasks.map(t => String(t.department || '').trim()).filter(Boolean)));
      const mergedDepts = Array.from(new Set([...defaultDepts, ...taskDepts]));
      mergedDepts.forEach((d, idx) => departments.push({ id: idx + 1, name: d }));
    } else if (!departments.some(d => String(d.name || '').trim().toLowerCase() === 'ban giám đốc')) {
      departments.unshift({ id: 0, name: 'Ban Giám đốc' });
    }

    // Nếu loại nhiệm vụ bị trống, quét thêm từ nhiệm vụ thực tế
    if (workTypes.length === 0) {
      const taskWts = Array.from(new Set(tasks.map(t => String(t.workType || '').trim()).filter(Boolean)));
      const mergedWts = Array.from(new Set([...defaultWorkTypes, ...taskWts]));
      mergedWts.forEach(w => workTypes.push(w));
    }

    if (roles.length === 0) {
      defaultRoles.forEach(r => roles.push(r));
    } else {
      // Đảm bảo các chức danh cấp Trung tâm mới luôn có sẵn
      ['Phó phòng', 'Chánh Văn phòng', 'Phó Giám đốc', 'Giám đốc'].forEach(coreRole => {
        if (!roles.some(r => String(r).trim().toLowerCase() === coreRole.toLowerCase())) {
          roles.splice(1, 0, coreRole);
        }
      });
    }
    if (contractPartners.length === 0) {
      defaultPartners.forEach(p => contractPartners.push(p));
    }
    if (contractForms.length === 0) {
      defaultForms.forEach(f => contractForms.push(f));
    }
    if (contractTypes.length === 0) {
      defaultTypes.forEach(t => contractTypes.push(t));
    }

    // Đọc Contracts (Nhận diện thông minh & Chuẩn hóa 18 cột)
    let contractSheet = getContractsSheet_(ss);
    const contracts = [];
    const STANDARD_CONTRACT_HEADERS = [
      'id', 'contract_type_io', 'code', 'name', 'partner', 'form', 'category',
      'signed_date', 'duration_days', 'end_date', 'product', 'value',
      'extension_date', 'status', 'parent_contract_id', 'note', 'created_at', 'manager'
    ];

    const formatDateVal = function(val) {
      if (!val) return '';
      if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      const s = String(val).trim();
      if (s.includes('GMT') || s.includes('00:00:00')) {
        const parsed = Date.parse(s);
        if (!isNaN(parsed)) return Utilities.formatDate(new Date(parsed), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      return s;
    };

    if (contractSheet && contractSheet.getLastRow() > 0) {
      const cRows = contractSheet.getDataRange().getValues();
      let cHeaders = cRows[0].map(h => String(h || '').trim());
      
      // Tự động kiểm tra và nâng cấp dòng tiêu đề (header) của sheet Contracts nếu chưa chuẩn
      const isHeaderOutdated = cHeaders.length < 18 || 
                               !cHeaders.includes('code') || 
                               cHeaders[1] === 'name' || 
                               cHeaders[1] !== 'contract_type_io';
      if (isHeaderOutdated) {
        contractSheet.getRange(1, 1, 1, STANDARD_CONTRACT_HEADERS.length)
          .setValues([STANDARD_CONTRACT_HEADERS])
          .setFontWeight('bold')
          .setBackground('#e0e7ff');
        cHeaders = STANDARD_CONTRACT_HEADERS;
      }

      for (let i = 1; i < cRows.length; i++) {
        const cr = cRows[i];
        if (!cr || (cr[0] === '' && cr[1] === '' && cr[2] === '' && cr[3] === '')) continue;

        let cid = cr[0] ? String(cr[0]).trim() : ('CTR_' + (Date.now() + i));
        let cIo = 'OUT';
        let cCode = '';
        let cName = '';
        let cPartner = '';
        let cForm = 'Trọn gói';
        let cCat = 'Xây dựng phần mềm';
        let cSign = '';
        let cDur = 0;
        let cEnd = '';
        let cProd = '';
        let cVal = 0;
        let cExt = '';
        let cStatus = 'Đang thực hiện';
        let cParent = '';
        let cNote = '';
        let cCreatedAt = Date.now() - (i * 1000);
        let cManager = '';

        // Kiểm tra xem dòng hiện tại là dạng 17-18 cột chuẩn (mới) hay dạng 11 cột (cũ)
        const isStandard17 = String(cr[1]).toUpperCase() === 'IN' || 
                             String(cr[1]).toUpperCase() === 'OUT' || 
                             String(cr[2]).includes('HĐ') || 
                             String(cr[2]).includes('HD') || 
                             cr.length >= 14;

        if (isStandard17) {
          cIo = String(cr[1] || 'OUT').toUpperCase() === 'IN' ? 'IN' : 'OUT';
          cCode = String(cr[2] || '').trim();
          cName = String(cr[3] || '').trim();
          cPartner = String(cr[4] || '').trim();
          cForm = String(cr[5] || 'Trọn gói').trim();
          cCat = String(cr[6] || 'Xây dựng phần mềm').trim();
          cSign = formatDateVal(cr[7]);
          cDur = Number(cr[8]) || 0;
          cEnd = formatDateVal(cr[9]);
          cProd = String(cr[10] || '').trim();
          cVal = Number(cr[11]) || 0;
          cExt = formatDateVal(cr[12]);
          cStatus = String(cr[13] || 'Đang thực hiện').trim();
          cParent = String(cr[14] || '').trim();
          cNote = String(cr[15] || '').trim();
          if (cr[16]) {
            const num = Number(cr[16]);
            if (!isNaN(num) && num > 0) cCreatedAt = num;
            else {
              const p = Date.parse(cr[16]);
              if (!isNaN(p)) cCreatedAt = p;
            }
          }
          cManager = String(cr[17] || '').trim();
        } else {
          // Fallback dạng 11 cột cũ
          cName = String(cr[1] || '').trim();
          cForm = String(cr[2] || 'Trọn gói').trim();
          cCat = String(cr[3] || 'Xây dựng phần mềm').trim();
          cSign = formatDateVal(cr[4]);
          cDur = Number(cr[5]) || 0;
          cProd = String(cr[6] || '').trim();
          cVal = Number(cr[7]) || 0;
          cEnd = formatDateVal(cr[8]);
          cPartner = String(cr[9] || '').trim();
          cNote = String(cr[10] || '').trim();
        }

        // BỘ LỌC THÔNG MINH (SMART RECOVERY): Ngăn chặn triệt để hiện tượng lệch cột
        if (cName.toUpperCase() === 'IN' || cName.toUpperCase() === 'OUT') {
          cIo = cName.toUpperCase();
          cName = cCat || cForm || ('Hợp đồng ' + cIo);
        }

        if (!cCode && (cForm.includes('HĐ') || cForm.includes('HD') || cForm.includes('/'))) {
          cCode = cForm;
          cForm = 'Trọn gói';
        }

        if (cPartner.includes('GMT') || cPartner.includes('202') || cPartner.includes('00:00:00')) {
          if (!cEnd) cEnd = formatDateVal(cPartner);
          cPartner = (cSign && !cSign.includes('-') && !cSign.includes('/')) ? cSign : (contractPartners[0] || 'Đối tác');
        }

        if (cSign && !cSign.includes('-') && !cSign.includes('/') && isNaN(Date.parse(cSign))) {
          if (!cPartner || cPartner.includes('GMT') || cPartner.includes('202')) {
            cPartner = cSign;
          }
          cSign = '';
        }

        // Giá trị hợp đồng bằng 0 được giữ nguyên là 0 (không tự lấy một con số bất kỳ trong dòng)

        contracts.push({
          id: cid,
          contract_type_io: cIo,
          code: cCode,
          name: cName,
          partner: cPartner,
          form: cForm,
          category: cCat,
          signed_date: cSign,
          duration_days: cDur,
          end_date: cEnd,
          product: cProd,
          value: cVal,
          extension_date: cExt,
          status: cStatus,
          parent_contract_id: cParent,
          note: cNote,
          createdAt: cCreatedAt,
          manager: cManager
        });
      }
      contracts.sort((a, b) => Number(b.createdAt || 0) - Number(a.createdAt || 0));
    }

    // Đọc Invoices (Quản lý Hóa đơn theo Hợp đồng)
    let invoiceSheet = getInvoicesSheet_(ss);
    const invoices = [];
    const STANDARD_INVOICE_HEADERS = [
      'id', 'contract_id', 'contract_code', 'invoice_type_io', 'date',
      'symbol', 'invoice_no', 'vat_rate', 'pre_tax_amount', 'vat_amount',
      'total_amount', 'status', 'partner_name', 'note', 'created_at', 'created_by'
    ];

    if (invoiceSheet) {
      if (invoiceSheet.getLastRow() === 0) {
        invoiceSheet.getRange(1, 1, 1, STANDARD_INVOICE_HEADERS.length)
          .setValues([STANDARD_INVOICE_HEADERS])
          .setFontWeight('bold')
          .setBackground('#fef3c7');
      } else {
        const iRows = invoiceSheet.getDataRange().getValues();
        for (let i = 1; i < iRows.length; i++) {
          const ir = iRows[i];
          if (!ir || (ir[0] === '' && ir[1] === '' && ir[5] === '')) continue;

          const invId = ir[0] ? String(ir[0]).trim() : ('INV_' + (Date.now() + i));
          const contractId = String(ir[1] || '').trim();
          const contractCode = String(ir[2] || '').trim();
          const invIo = String(ir[3] || 'OUT').toUpperCase() === 'IN' ? 'IN' : 'OUT';
          const invDate = formatDateVal(ir[4]);
          const symbol = String(ir[5] || '').trim();
          const invoiceNo = String(ir[6] || '').trim();
          const vatRate = Number(ir[7]) || 0;
          const preTax = Number(ir[8]) || 0;
          const vatAmt = Number(ir[9]) || Math.round(preTax * vatRate / 100);
          const totalAmt = Number(ir[10]) || (preTax + vatAmt);
          const status = String(ir[11] || 'Chưa xuất').trim();
          const partnerName = String(ir[12] || '').trim();
          const note = String(ir[13] || '').trim();
          let invCreatedAt = Date.now() - (i * 1000);
          if (ir[14]) {
            const num = Number(ir[14]);
            if (!isNaN(num) && num > 0) invCreatedAt = num;
            else {
              const p = Date.parse(ir[14]);
              if (!isNaN(p)) invCreatedAt = p;
            }
          }
          const createdBy = String(ir[15] || '').trim();

          invoices.push({
            id: invId,
            contract_id: contractId,
            contract_code: contractCode,
            invoice_type_io: invIo,
            date: invDate,
            symbol: symbol,
            invoice_no: invoiceNo,
            vat_rate: vatRate,
            pre_tax_amount: preTax,
            vat_amount: vatAmt,
            total_amount: totalAmt,
            status: status,
            partner_name: partnerName,
            note: note,
            createdAt: invCreatedAt,
            createdBy: createdBy
          });
        }
        invoices.sort((a, b) => Number(b.createdAt || 0) - Number(a.createdAt || 0));
      }
    }

    
    // Đọc Tiến độ Hợp đồng Tuyển sinh
    let tsContracts = [];
    try {
      const tsSheet = getTsContractsSheet_(ss);
      if (tsSheet && tsSheet.getLastRow() > 1) {
        const tsRows = tsSheet.getDataRange().getValues();
        const headers = tsRows[0].map(h => String(h).trim());
        for (let i = 1; i < tsRows.length; i++) {
          const row = tsRows[i];
          if (!row[0]) continue;
          let obj = {};
          headers.forEach((h, idx) => {
            let val = row[idx];
            if (val instanceof Date) {
              val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
            } else {
              val = val !== undefined && val !== null ? val : '';
            }
            obj[h] = val;
          });
          obj.stt = Number(obj.stt || i);
          if (obj.schoolCode === 'D83') {
            obj.schoolCode = 'E27';
            obj.schoolName = 'TRƯỜNG CAO ĐẲNG Y TẾ THANH HÓA';
            obj.compositeNote = '';
          }
          if (obj.compositeNote && (obj.compositeNote.includes('triệu') || obj.compositeNote.includes('1M') || obj.compositeNote.includes('E27'))) {
            obj.compositeNote = '';
          }
          obj.year = Number(obj.year) || 2026;
          obj.paidWishes = Number(obj.paidWishes || 0);
          obj.amountTT = Number(obj.amountTT || 0);
          obj.amountVT = Number(obj.amountVT || 0);
          obj.isUnder1M = String(obj.isUnder1M).toUpperCase() === 'TRUE' || obj.isUnder1M === true;
          obj.bkHanded = String(obj.bkHanded).toUpperCase() === 'TRUE' || obj.bkHanded === true || String(obj.bkHanded).toLowerCase() === 'đã giao';
          obj.vtHanded = String(obj.vtHanded).toUpperCase() === 'TRUE' || obj.vtHanded === true || String(obj.vtHanded).toLowerCase() === 'đã giao' || obj.bkHanded;
          const rawHistory = obj.progressHistory;
          obj.progressHistory = [];
          if (Array.isArray(rawHistory)) {
            obj.progressHistory = rawHistory;
          } else if (rawHistory && String(rawHistory).trim() !== '') {
            try {
              const parsedHistory = JSON.parse(String(rawHistory));
              obj.progressHistory = Array.isArray(parsedHistory) ? parsedHistory : [];
            } catch(e) { obj.progressHistory = []; }
          }
          var rawChildCodes = obj.childSchoolCodes;
          var childArr = [];
          if (rawChildCodes && String(rawChildCodes).trim() !== '') {
            try {
              childArr = typeof rawChildCodes === 'string' ? JSON.parse(rawChildCodes) : rawChildCodes;
            } catch(e) {
              childArr = String(rawChildCodes).split(',').map(function(s) { return s.trim(); }).filter(Boolean);
            }
          }
          var cleanCode = String(obj.schoolCode || '').trim().toUpperCase();
          var filteredChildArr = (Array.isArray(childArr) ? childArr : []).filter(function(c) {
            return String(c).trim().toUpperCase() !== cleanCode;
          });
          obj.childSchoolCodes = filteredChildArr;
          
          if (!obj.compositeType) {
            if (['DT', 'DH', 'DD'].includes(cleanCode)) {
              obj.compositeType = 'REGION';
            } else if (filteredChildArr.length > 0) {
              obj.compositeType = 'BRANCH';
            } else {
              obj.compositeType = 'INDEPENDENT';
            }
          }
          obj.isComposite = obj.compositeType !== 'INDEPENDENT' && obj.childSchoolCodes.length > 0;
                    // Chuẩn hóa tự động trạng thái 3 giai đoạn nếu chưa có
          const hr = String(obj.hdHardReceived || '').toLowerCase();
          const hs = String(obj.hdStatus || '').toLowerCase();
          if (hr.includes('nhận') || hr.includes('đủ') || hr.includes('rồi') || hr.includes('ký') || hr.includes('cứng')) {
            obj.hdState = 'Đã nhận bản cứng';
          } else if (hs.includes('mềm') || hs.includes('xong') || hs.includes('gửi') || hs.includes('hoàn thiện') || hs.includes('file')) {
            obj.hdState = 'Đã gửi bản mềm';
          } else {
            obj.hdState = obj.hdState || 'Đang dự thảo';
          }

          const ps = String(obj.plStatus || '').toLowerCase();
          if (ps.includes('nhận') || ps.includes('đủ') || ps.includes('cứng')) {
            obj.plState = 'Đã nhận bản cứng';
          } else if (ps.includes('gửi') || ps.includes('xong') || ps.includes('mềm')) {
            obj.plState = 'Đã gửi bản mềm';
          } else if (ps.includes('dự thảo') || ps.includes('làm') || ps.includes('đang')) {
            obj.plState = 'Đang dự thảo';
          } else {
            obj.plState = obj.plState || 'Không';
          }

          const tr = String(obj.tlHardReceived || '').toLowerCase();
          const tStatus = String(obj.tlStatus || '').toLowerCase();
          if (tr.includes('nhận') || tr.includes('đủ') || tr.includes('rồi') || tr.includes('cứng')) {
            obj.tlState = 'Đã nhận bản cứng';
          } else if (tStatus.includes('mềm') || tStatus.includes('xong') || tStatus.includes('gửi') || tStatus.includes('file')) {
            obj.tlState = 'Đã gửi bản mềm';
          } else {
            obj.tlState = obj.tlState || 'Đang dự thảo';
          }
          tsContracts.push(obj);
        }
      }
    } catch (e) {
      Logger.log('Lỗi đọc tsContracts: ' + e);
      if (typeof TS_SEED_DATA !== 'undefined' && TS_SEED_DATA.contractProgress) {
        tsContracts = TS_SEED_DATA.contractProgress;
      }
    }

    // Đọc Số liệu gốc Nghiệm thu Tuyển sinh
    let tsWishes = [];
    try {
      const wishSheet = getTsWishesSheet_(ss);
      if (wishSheet && wishSheet.getLastRow() > 1) {
        const wishRows = wishSheet.getDataRange().getValues();
        const headers = wishRows[0].map(h => String(h).trim());
        for (let i = 1; i < wishRows.length; i++) {
          const row = wishRows[i];
          if (!row[0]) continue;
          let obj = {};
          headers.forEach((h, idx) => {
            let val = row[idx];
            if (val instanceof Date) {
              val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
            } else {
              val = val !== undefined && val !== null ? val : '';
            }
            obj[h] = val;
          });
          obj.year = Number(obj.year) || 2026;
          obj.paidWishes = Number(obj.paidWishes || 0);
          obj.rateTT = Number(obj.rateTT || 3100);
          obj.rateVT = Number(obj.rateVT || 1025);
          obj.amountTT = Number(obj.amountTT || 0);
          obj.amountVT = Number(obj.amountVT || 0);
          obj.isUnder1M = String(obj.isUnder1M).toUpperCase() === 'TRUE' || obj.isUnder1M === true;
          tsWishes.push(obj);
        }
      }
    } catch (e) {
      Logger.log('Lỗi đọc tsWishes: ' + e);
      if (typeof TS_SEED_DATA !== 'undefined' && TS_SEED_DATA.rawWishes) {
        tsWishes = TS_SEED_DATA.rawWishes;
      }
    }

    // Tự động đồng bộ trường con trực thuộc và chuẩn hóa compositeType cho 14 trường
    try {
      const REGION_CODES = ['DT', 'DH', 'DD'];
      const BRANCH_CODES = ['XDA', 'SPS', 'DTT', 'LPS', 'NLS', 'DKS', 'HCP', 'GTA', 'HTC', 'NHH', 'DMS'];

      tsContracts.forEach(c => {
        const pCode = String(c.schoolCode || '').trim().toUpperCase();
        const children = tsWishes
          .filter(w => String(w.parentCode || '').trim().toUpperCase() === pCode && String(w.schoolCode || '').trim().toUpperCase() !== pCode)
          .map(w => w.schoolCode);

        // Hợp nhất danh sách con từ hợp đồng và từ tsWishes
        const currentChildren = Array.isArray(c.childSchoolCodes) ? c.childSchoolCodes : [];
        const mergedChildren = Array.from(new Set([...currentChildren, ...children])).filter(ch => String(ch).trim().toUpperCase() !== pCode);
        c.childSchoolCodes = mergedChildren;

        // Chuẩn hóa compositeType chuẩn xác tuyệt đối
        if (REGION_CODES.includes(pCode)) {
          c.compositeType = 'REGION';
          c.isComposite = true;
        } else if (c.childSchoolCodes.length > 0 || BRANCH_CODES.includes(pCode)) {
          c.compositeType = 'BRANCH';
          c.isComposite = true;
        } else {
          c.compositeType = 'INDEPENDENT';
          c.isComposite = false;
        }
      });
    } catch(eSync) {
      Logger.log('Lỗi sync childSchoolCodes trong Code.js: ' + eSync);
    }

    return {
      success: true,
      tasks: tasks,
      contracts: contracts,
      invoices: invoices,
      tsContracts: tsContracts,
      tsWishes: tsWishes,
      systemActionLogs: (typeof systemActionLogs !== 'undefined' ? systemActionLogs.slice(0, 1000) : []),
      tsAuditSummary: (typeof TS_SEED_DATA !== "undefined" ? TS_SEED_DATA.auditSummary : null),
      projectsData: (function() {
        try {
          if (typeof fetchProjectsData_ === 'function') {
            var prjRes = fetchProjectsData_();
            if (prjRes && prjRes.success && prjRes.data) return prjRes.data;
          }
        } catch(e) {
          Logger.log('fetchProjectsData in fetchAllAppData error: ' + e);
        }
        return (typeof PROJECTS_SEED_DATA !== "undefined" ? PROJECTS_SEED_DATA : null);
      })(),
      config: {
        staff: staff,
        departments: departments,
        roles: roles,
        workTypes: workTypes,
        contractPartners: contractPartners,
        contractForms: contractForms,
        contractTypes: contractTypes
      }
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * 2. Lưu / Cập nhật nhiệm vụ và gửi Email thông báo tự động
 */

function parseDirectionTimeServer_(d) {
  if (!d) return 0;
  if (d.id && String(d.id).indexOf('DIR_') === 0) {
    var raw = String(d.id).replace('DIR_', '').split('_')[0];
    var n = Number(raw);
    if (!isNaN(n) && n > 1000000000) return n;
  }
  if (d.timestamp) {
    var s = String(d.timestamp).replace('(Đã sửa)', '').trim();
    if (s.indexOf('/') > -1) {
      var p = s.split(' ');
      var dp = p[0].split('/');
      var tp = (p[1] || '00:00:00').split(':');
      if (dp.length === 3) {
        return new Date(Number(dp[2]), Number(dp[1]) - 1, Number(dp[0]), Number(tp[0] || 0), Number(tp[1] || 0), Number(tp[2] || 0)).getTime();
      }
    } else {
      var dt = new Date(s.replace(' ', 'T')).getTime();
      if (!isNaN(dt)) return dt;
    }
  }
  if (typeof d.id === 'number' && d.id > 1000000000) return d.id;
  return 0;
}
