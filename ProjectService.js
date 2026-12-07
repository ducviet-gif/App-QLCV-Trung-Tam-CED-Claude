function cleanNumberServer_(val) {
  if (val === undefined || val === null || val === '') return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : Math.round(val);
  var digits = String(val).replace(/\D/g, '');
  if (!digits) return 0;
  var num = Number(digits);
  return isNaN(num) ? 0 : num;
}

/**
 * ProjectService.js - Phục vụ toàn bộ nghiệp vụ Module Quản Lý Dự Án & Tiến Độ CNTT
 * Căn cứ: Luật Đấu thầu (VBHN 74), NĐ 214/2025/NĐ-CP, NĐ 349/2026/NĐ-CP, TT 79/2025/TT-BTC
 */

const PROJECT_SHEETS = {
  PROJECTS: 'DM_DU_AN',
  PACKAGES: 'DM_GOI_THAU',
  CHECKLIST: 'CHECKLIST_DU_AN',
  WORKFLOWS: 'QUY_TRINH_MAU'
};

/**
 * Định dạng tiêu đề bảng đẹp mắt: Nền Indigo, chữ trắng đậm, cố định dòng 1
 */
function formatSheetHeader_(sheet, colCount) {
  try {
    const headerRange = sheet.getRange(1, 1, 1, colCount);
    headerRange.setBackground('#312E81');
    headerRange.setFontColor('#FFFFFF');
    headerRange.setFontWeight('bold');
    headerRange.setFontFamily('Roboto');
    headerRange.setFontSize(10);
    headerRange.setHorizontalAlignment('center');
    headerRange.setVerticalAlignment('middle');
    headerRange.setWrap(true);
    sheet.setRowHeight(1, 35);
    sheet.setFrozenRows(1);
    for (let c = 1; c <= Math.min(colCount, 8); c++) {
      sheet.autoResizeColumn(c);
    }
  } catch(e) {}
}

/**
 * Khởi tạo toàn bộ CSDL 4 Sheet vật lý trên Google Spreadsheet từ Seed Data
 */
function setupProjectDatabaseSheets(token, forceRecreate) {
  const currentUser = requireUser_(token);
  requireAdmin_(currentUser, 'khởi tạo / tạo lại cơ sở dữ liệu Dự án CNTT');
  acquireWriteLock_();
  return setupProjectDatabaseSheets_(forceRecreate);
}

function setupProjectDatabaseSheets_(forceRecreate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, message: 'Không tìm thấy Spreadsheet đang hoạt động' };

    let seed = null;
    if (typeof PROJECTS_SEED_DATA !== 'undefined' && PROJECTS_SEED_DATA) {
      seed = PROJECTS_SEED_DATA;
    }
    if (!seed) return { success: false, message: 'Không tìm thấy PROJECTS_SEED_DATA' };

    const results = {};
    const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    // 1. SHEET DM_DU_AN
    let sPrj = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
    if (!sPrj || forceRecreate) {
      if (!sPrj) sPrj = ss.insertSheet(PROJECT_SHEETS.PROJECTS);
      else sPrj.clear();

      const headers = ['Mã DA', 'Số TT', 'Tên dự án', 'Tên viết tắt', 'Loại hình', 'Chủ đầu tư', 'Số gói', 'Tổng ngân sách (VNĐ)', 'Giai đoạn', 'Trạng thái', 'Năm thực hiện', 'Ghi chú', 'Cập nhật lúc', 'Hạn chót DA'];
      const rows = [headers];
      (seed.projects || []).forEach(p => {
        rows.push([
          p.code || '',
          p.num || (p.code ? p.code.replace('DA', '') : ''),
          p.name || '',
          p.shortName || '',
          p.typeCode || 'LH01',
          p.investor || '',
          p.packageCount || 0,
          p.budgetTotal || 0,
          p.currentStage || 'Chuẩn bị đầu tư',
          p.status || 'Đang triển khai',
          p.years || '2026-2027',
          p.note || '',
          timeStr,
          p.deadlineDate || '2026-12-31'
        ]);
      });
      sPrj.getRange(1, 1, rows.length, headers.length).setValues(rows);
      formatSheetHeader_(sPrj, headers.length);
      results.projects = rows.length - 1;
    }

    // 2. SHEET DM_GOI_THAU
    let sPkg = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
    if (!sPkg || forceRecreate) {
      if (!sPkg) sPkg = ss.insertSheet(PROJECT_SHEETS.PACKAGES);
      else sPkg.clear();

      const headers = ['Mã gói thầu', 'Mã dự án', 'Tên gói thầu', 'Tên ngắn', 'Phân loại', 'Hình thức LCNT', 'Dự toán (VNĐ)', 'Thời gian thực hiện HĐ', 'Thời gian thực hiện gói thầu', 'Căn cứ NĐ 349', 'Ghi chú', 'Quy trình áp dụng', 'Cập nhật lúc'];
      const rows = [headers];
      (seed.packages || []).forEach(pkg => {
        rows.push([
          pkg.packageCode || '',
          pkg.projectCode || '',
          pkg.packageName || '',
          pkg.shortName || '',
          pkg.packageType || 'Tư vấn',
          pkg.methodCode || 'CDT-RG',
          pkg.budget || 0,
          pkg.duration || '',
          pkg.biddingDuration || (pkg.methodCode === 'CDT-RG' ? '30 ngày' : (pkg.methodCode === 'MS100' ? '15 ngày' : '45 ngày')),
          pkg.nd349Check || '',
          pkg.note || '',
          pkg.workflowCode || '',
          timeStr
        ]);
      });
      sPkg.getRange(1, 1, rows.length, headers.length).setValues(rows);
      formatSheetHeader_(sPkg, headers.length);
      results.packages = rows.length - 1;
    }

    // 3. SHEET CHECKLIST_DU_AN
    let sChk = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
    if (!sChk || forceRecreate) {
      if (!sChk) sChk = ss.insertSheet(PROJECT_SHEETS.CHECKLIST);
      else sChk.clear();

      const headers = ['ID', 'Mã DA', 'Mã gói', 'Giai đoạn', 'Mã bước', 'Tên bước', 'Nội dung thực tế', 'Đơn vị thực hiện', 'Chủ trì', 'Cấp ký duyệt', 'Ngày thực hiện', 'Số hiệu VB / Sản phẩm', 'Trạng thái', 'Căn cứ pháp lý', 'Mẫu VB TT79', 'Thời hạn / Ràng buộc', 'Bắt buộc', 'Đăng Hệ thống', 'Ghi chú chung', 'Áp dụng', 'Cập nhật lúc'];
      const rows = [headers];
      (seed.checklist || []).forEach(c => {
        rows.push([
          c.id || '',
          c.projectCode || '',
          c.packageCode || '',
          c.stage || '',
          c.stepCode || '',
          c.stepName || '',
          c.taskContent || '',
          c.department || '',
          c.leadPerson || '',
          c.approver || '',
          c.date || '',
          c.docNumber || '',
          c.status || 'Chưa thực hiện',
          c.legalBase || '',
          c.docForm || '',
          c.deadlineConstraint || '',
          c.isRequired || 'Bắt buộc',
          c.publishOnline || 'Không',
          c.note || '',
          c.isApplied !== false ? 'Có' : 'Không',
          timeStr
        ]);
      });
      sChk.getRange(1, 1, rows.length, headers.length).setValues(rows);
      formatSheetHeader_(sChk, headers.length);
      results.checklist = rows.length - 1;
    }

    // 4. SHEET QUY_TRINH_MAU
    let sWf = ss.getSheetByName(PROJECT_SHEETS.WORKFLOWS);
    if (!sWf || forceRecreate) {
      if (!sWf) sWf = ss.insertSheet(PROJECT_SHEETS.WORKFLOWS);
      else sWf.clear();

      const headers = ['ID', 'Mã quy trình', 'Tên quy trình', 'Loại hình DA', 'Thứ tự bước', 'Mã bước', 'Tên bước quy trình', 'Đơn vị thực hiện', 'Cấp duyệt/ký', 'Sản phẩm đầu ra', 'Mẫu VB TT79', 'Thời hạn / Ràng buộc', 'Bước trước', 'Bắt buộc', 'Đăng Hệ thống', 'Căn cứ pháp lý', 'Quy định mới NĐ349', 'Phân loại rà soát', 'Ghi chú', 'Áp dụng'];
      const rows = [headers];
      (seed.masterWorkflows || []).forEach(w => {
        rows.push([
          w.id || '',
          w.workflowCode || '',
          w.workflowName || '',
          w.typeCode || '',
          w.stepOrder || 1,
          w.stepCode || '',
          w.stepName || '',
          w.assignedTo || '',
          w.approvedBy || '',
          w.outputDoc || '',
          w.formDoc || '',
          w.deadlineConstraint || '',
          w.prevStepCode || '',
          w.isRequired || 'Bắt buộc',
          w.publishOnline || 'Không',
          w.lawRef || '',
          w.newInNd349 || '',
          w.classification || '',
          w.claudeNote || '',
          w.isApplied !== false ? 'Có' : 'Không'
        ]);
      });
      sWf.getRange(1, 1, rows.length, headers.length).setValues(rows);
      formatSheetHeader_(sWf, headers.length);
      results.workflows = rows.length - 1;
    }

    // Clear cache để client tải lại dữ liệu mới nhất
    try {
      clearAppCache_('PROJECTS_DATA');
    } catch(e) {}

    return { 
      success: true, 
      message: 'Đã khởi tạo thành công 4 bảng CSDL Module 6 trên Google Sheets!',
      details: results 
    };
  } catch(err) {
    Logger.log('setupProjectDatabaseSheets error: ' + err);
    return { success: false, message: err.toString() };
  }
}

/**
 * Lấy toàn bộ dữ liệu dự án, gói thầu, checklist và quy trình mẫu
 */
function fetchProjectsData(token) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  return fetchProjectsData_();
}

function fetchProjectsData_() {
  try {
    // 1. Kiểm tra Cache trước (nếu có cache hợp lệ)
    const cached = getAppCacheChunked_('PROJECTS_DATA');
    if (cached) {
      return { success: true, data: cached };
    }

    // 2. Tự động kiểm tra nếu Google Spreadsheet chưa có Sheet DM_DU_AN thì khởi tạo
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && !ss.getSheetByName(PROJECT_SHEETS.PROJECTS)) {
      try {
        setupProjectDatabaseSheets_(false);
      } catch(setupErr) {
        Logger.log('Auto setup sheets error: ' + setupErr);
      }
    }

    // 3. Chuẩn bị dữ liệu trả về từ Seed Data làm khung cơ sở
    let data = null;
    if (typeof PROJECTS_SEED_DATA !== 'undefined' && PROJECTS_SEED_DATA) {
      data = JSON.parse(JSON.stringify(PROJECTS_SEED_DATA));
    } else {
      data = { projects: [], packages: [], checklist: [], masterWorkflows: [], categories: {} };
    }

    if (ss) {
      // 4. Đọc các cập nhật từ DM_DU_AN nếu có
      const prjSheet = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
      if (prjSheet && prjSheet.getLastRow() > 1 && data && data.projects) {
        const rows = prjSheet.getDataRange().getValues();
        const headers = rows[0].map(h => String(h).trim().toLowerCase());
        const codeIdx = headers.indexOf('mã da');
        const nameIdx = headers.indexOf('tên dự án');
        const shortNameIdx = headers.indexOf('tên viết tắt');
        const typeIdx = headers.indexOf('loại hình');
        const invIdx = headers.indexOf('chủ đầu tư');
        const budgetIdx = headers.indexOf('tổng ngân sách (vnđ)');
        const stageIdx = headers.indexOf('giai đoạn');
        const statusIdx = headers.indexOf('trạng thái');
        const deadlineIdx = headers.indexOf('hạn chót da') >= 0 
          ? headers.indexOf('hạn chót da') 
          : (headers.indexOf('hạn chót') >= 0 ? headers.indexOf('hạn chót') : headers.indexOf('deadline'));

        if (codeIdx >= 0) {
          for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            const code = String(r[codeIdx]).trim();
            if (!code) continue;
            let p = data.projects.find(x => x.code === code);
            if (p) {
              if (nameIdx >= 0 && r[nameIdx]) p.name = r[nameIdx];
              if (shortNameIdx >= 0 && r[shortNameIdx]) p.shortName = r[shortNameIdx];
              if (typeIdx >= 0 && r[typeIdx]) p.typeCode = r[typeIdx];
              if (invIdx >= 0 && r[invIdx]) p.investor = r[invIdx];
              if (budgetIdx >= 0 && r[budgetIdx] !== '') p.budgetTotal = cleanNumberServer_(r[budgetIdx]);
              if (stageIdx >= 0 && r[stageIdx]) p.currentStage = r[stageIdx];
              if (statusIdx >= 0 && r[statusIdx]) p.status = r[statusIdx];
              if (deadlineIdx >= 0 && r[deadlineIdx]) {
                const dlVal = r[deadlineIdx];
                p.deadlineDate = (dlVal instanceof Date) 
                  ? Utilities.formatDate(dlVal, Session.getScriptTimeZone(), 'yyyy-MM-dd')
                  : String(dlVal).trim().substring(0, 10);
              }
              if (!p.deadlineDate) {
                p.deadlineDate = '2026-12-31';
              }
            }
          }
        }
      }

      // 5. Đọc các cập nhật từ DM_GOI_THAU nếu có
      const pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      if (pkgSheet && pkgSheet.getLastRow() > 1 && data && data.packages) {
        const rows = pkgSheet.getDataRange().getValues();
        const headers = rows[0].map(h => String(h).trim().toLowerCase());
        const codeIdx = headers.indexOf('mã gói thầu');
        const prjCodeIdx = headers.indexOf('mã dự án');
        const nameIdx = headers.indexOf('tên gói thầu');
        const shortNameIdx = headers.indexOf('tên ngắn');
        const typeIdx = headers.indexOf('phân loại');
        const methodIdx = headers.indexOf('hình thức lcnt');
        const budgetIdx = headers.indexOf('dự toán (vnđ)');
        const durationIdx = headers.indexOf('thời gian thực hiện hđ') >= 0 
          ? headers.indexOf('thời gian thực hiện hđ') 
          : headers.indexOf('thời gian thực hiện');
        const biddingDurationIdx = headers.indexOf('thời gian thực hiện gói thầu') >= 0 
          ? headers.indexOf('thời gian thực hiện gói thầu') 
          : (headers.indexOf('thời gian tổ chức lcnt') >= 0 ? headers.indexOf('thời gian tổ chức lcnt') : headers.indexOf('tg thực hiện gói thầu'));
        const legalBaseIdx = headers.indexOf('căn cứ pháp lý') >= 0 ? headers.indexOf('căn cứ pháp lý') : headers.indexOf('căn cứ nđ 349');
        const nd349Idx = headers.indexOf('căn cứ nđ 349') >= 0 ? headers.indexOf('căn cứ nđ 349') : headers.indexOf('đánh giá nđ 349');
        const noteIdx = headers.indexOf('ghi chú');
        const wfIdx = headers.indexOf('quy trình áp dụng');

        if (codeIdx >= 0) {
          for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            const pkgCode = String(r[codeIdx]).trim();
            if (!pkgCode) continue;
            let pkg = data.packages.find(x => x.packageCode === pkgCode);
            if (pkg) {
              if (nameIdx >= 0 && r[nameIdx]) pkg.packageName = r[nameIdx];
              if (shortNameIdx >= 0 && r[shortNameIdx]) pkg.shortName = r[shortNameIdx];
              if (typeIdx >= 0 && r[typeIdx]) pkg.packageType = r[typeIdx];
              if (methodIdx >= 0 && r[methodIdx]) pkg.methodCode = r[methodIdx];
              if (budgetIdx >= 0 && r[budgetIdx] !== '') pkg.budget = cleanNumberServer_(r[budgetIdx]);
              if (durationIdx >= 0 && r[durationIdx]) pkg.duration = r[durationIdx];
              if (biddingDurationIdx >= 0 && r[biddingDurationIdx]) pkg.biddingDuration = r[biddingDurationIdx];
              if (legalBaseIdx >= 0 && r[legalBaseIdx]) pkg.legalBase = r[legalBaseIdx];
              if (nd349Idx >= 0 && r[nd349Idx]) pkg.nd349Check = r[nd349Idx];
              if (noteIdx >= 0) pkg.note = r[noteIdx];
              if (wfIdx >= 0 && r[wfIdx]) pkg.workflowCode = r[wfIdx];
            } else if (prjCodeIdx >= 0 && r[prjCodeIdx]) {
              data.packages.push({
                packageCode: pkgCode,
                projectCode: String(r[prjCodeIdx]).trim(),
                packageName: nameIdx >= 0 ? r[nameIdx] : pkgCode,
                shortName: shortNameIdx >= 0 ? r[shortNameIdx] : '',
                packageType: typeIdx >= 0 ? r[typeIdx] : 'Tư vấn',
                methodCode: methodIdx >= 0 ? r[methodIdx] : 'CDT-RG',
                budget: budgetIdx >= 0 ? cleanNumberServer_(r[budgetIdx]) : 0,
                duration: durationIdx >= 0 ? r[durationIdx] : '',
                biddingDuration: biddingDurationIdx >= 0 ? r[biddingDurationIdx] : '',
                legalBase: legalBaseIdx >= 0 ? r[legalBaseIdx] : '',
                nd349Check: nd349Idx >= 0 ? r[nd349Idx] : '',
                note: noteIdx >= 0 ? r[noteIdx] : '',
                workflowCode: wfIdx >= 0 ? r[wfIdx] : ''
              });
            }
          }
        }
      }

      // 5b. Đồng bộ số gói thầu và hạn chót thực tế cho từng dự án
      if (data && data.projects && data.packages) {
        data.projects.forEach(p => {
          p.packageCount = data.packages.filter(pkg => pkg.projectCode === p.code).length;
          if (!p.deadlineDate) p.deadlineDate = '2026-12-31';
        });
      }

      // 6. Đọc toàn bộ các cập nhật từ CHECKLIST_DU_AN (bao gồm việc mới thêm, sửa tên/nội dung, trạng thái)
      const chkSheet = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
      if (chkSheet && chkSheet.getLastRow() > 1 && data && data.checklist) {
        const rows = chkSheet.getDataRange().getValues();
        const headers = rows[0].map(h => String(h).trim().toLowerCase());
        const idIdx = headers.indexOf('id');
        const prjCodeIdx = headers.indexOf('mã da') >= 0 ? headers.indexOf('mã da') : headers.indexOf('mã dự án');
        const pkgCodeIdx = headers.indexOf('mã gói') >= 0 ? headers.indexOf('mã gói') : headers.indexOf('mã gói thầu');
        const stageIdx = headers.indexOf('giai đoạn');
        const stepCodeIdx = headers.indexOf('mã bước');
        const stepNameIdx = headers.indexOf('tên bước') >= 0 ? headers.indexOf('tên bước') : 5;
        const taskContentIdx = headers.indexOf('nội dung thực tế') >= 0 ? headers.indexOf('nội dung thực tế') : (headers.indexOf('nội dung công việc') >= 0 ? headers.indexOf('nội dung công việc') : 6);
        const deptIdx = headers.indexOf('đơn vị thực hiện') >= 0 ? headers.indexOf('đơn vị thực hiện') : (headers.indexOf('phòng ban') >= 0 ? headers.indexOf('phòng ban') : 7);
        const leadIdx = headers.indexOf('chủ trì') >= 0 ? headers.indexOf('chủ trì') : (headers.indexOf('người thực hiện') >= 0 ? headers.indexOf('người thực hiện') : 8);
        const approverIdx = headers.indexOf('cấp ký duyệt') >= 0 ? headers.indexOf('cấp ký duyệt') : (headers.indexOf('người duyệt') >= 0 ? headers.indexOf('người duyệt') : 9);
        const dateIdx = headers.indexOf('ngày thực hiện');
        const docIdx = headers.indexOf('số hiệu vb / sản phẩm');
        const statusIdx = headers.indexOf('trạng thái');
        const legalBaseIdx = headers.indexOf('căn cứ pháp lý');
        const docFormIdx = headers.indexOf('mẫu vb tt79') >= 0 ? headers.indexOf('mẫu vb tt79') : headers.indexOf('biểu mẫu / sản phẩm');
        const deadlineConstraintIdx = headers.indexOf('thời hạn / ràng buộc') >= 0 ? headers.indexOf('thời hạn / ràng buộc') : headers.indexOf('thời hạn quy định');
        const isReqIdx = headers.indexOf('bắt buộc') >= 0 ? headers.indexOf('bắt buộc') : headers.indexOf('tính bắt buộc');
        const pubIdx = headers.indexOf('đăng hệ thống') >= 0 ? headers.indexOf('đăng hệ thống') : headers.indexOf('đăng tải');
        const noteIdx = headers.indexOf('ghi chú chung') >= 0 ? headers.indexOf('ghi chú chung') : headers.indexOf('ghi chú');
        const appliedIdx = headers.indexOf('áp dụng');

        if (idIdx >= 0) {
          const sheetMap = {};
          for (let i = 1; i < rows.length; i++) {
            const r = rows[i];
            const id = String(r[idIdx]).trim();
            if (id) {
              sheetMap[id] = {
                id: id,
                projectCode: prjCodeIdx >= 0 && r[prjCodeIdx] ? String(r[prjCodeIdx]).trim() : '',
                packageCode: pkgCodeIdx >= 0 && r[pkgCodeIdx] ? String(r[pkgCodeIdx]).trim() : '',
                stage: stageIdx >= 0 && r[stageIdx] ? String(r[stageIdx]).trim() : '',
                stepCode: stepCodeIdx >= 0 && r[stepCodeIdx] ? String(r[stepCodeIdx]).trim() : '',
                stepName: stepNameIdx >= 0 && r[stepNameIdx] ? String(r[stepNameIdx]).trim() : '',
                taskContent: taskContentIdx >= 0 && r[taskContentIdx] !== undefined ? String(r[taskContentIdx]).trim() : '',
                department: deptIdx >= 0 && r[deptIdx] ? String(r[deptIdx]).trim() : '',
                leadPerson: leadIdx >= 0 && r[leadIdx] ? String(r[leadIdx]).trim() : '',
                approver: approverIdx >= 0 && r[approverIdx] ? String(r[approverIdx]).trim() : '',
                date: dateIdx >= 0 ? (r[dateIdx] instanceof Date ? Utilities.formatDate(r[dateIdx], Session.getScriptTimeZone(), 'yyyy-MM-dd') : (r[dateIdx] ? String(r[dateIdx]).trim().substring(0, 10) : '')) : '',
                docNumber: docIdx >= 0 && r[docIdx] ? String(r[docIdx]).trim() : '',
                status: statusIdx >= 0 && r[statusIdx] ? String(r[statusIdx]).trim() : 'Chưa thực hiện',
                legalBase: legalBaseIdx >= 0 && r[legalBaseIdx] ? String(r[legalBaseIdx]).trim() : '',
                docForm: docFormIdx >= 0 && r[docFormIdx] ? String(r[docFormIdx]).trim() : '',
                deadlineConstraint: deadlineConstraintIdx >= 0 && r[deadlineConstraintIdx] ? String(r[deadlineConstraintIdx]).trim() : '',
                isRequired: isReqIdx >= 0 && r[isReqIdx] ? String(r[isReqIdx]).trim() : 'Bắt buộc',
                publishOnline: pubIdx >= 0 && r[pubIdx] ? String(r[pubIdx]).trim() : 'Không',
                note: noteIdx >= 0 && r[noteIdx] !== null && r[noteIdx] !== undefined ? String(r[noteIdx]).trim() : '',
                isApplied: appliedIdx >= 0 ? String(r[appliedIdx]).trim().toLowerCase() !== 'không' : true
              };
            }
          }

          // Sắp xếp lại checklist theo đúng thứ tự các dòng thực tế trong sheet CHECKLIST_DU_AN
          const seedMap = {};
          (data.checklist || []).forEach(c => {
            if (c.id) seedMap[c.id] = c;
          });

          const orderedChecklist = [];
          const processedIds = new Set();

          // Duyệt theo thứ tự từng dòng trong sheet
          for (let i = 1; i < rows.length; i++) {
            const rowId = idIdx >= 0 && rows[i][idIdx] ? String(rows[i][idIdx]).trim() : '';
            if (rowId && sheetMap[rowId]) {
              const sm = sheetMap[rowId];
              const base = seedMap[rowId] || {};
              const merged = Object.assign({}, base, sm);
              if (sm.status) merged.status = sm.status;
              if (sm.note !== null && sm.note !== undefined) merged.note = sm.note;
              if (sm.date !== undefined && sm.date !== null) merged.date = sm.date;
              if (sm.docNumber !== undefined) merged.docNumber = sm.docNumber;
              if (sm.stepName) merged.stepName = sm.stepName;
              if (sm.taskContent !== undefined) merged.taskContent = sm.taskContent;
              if (sm.department) merged.department = sm.department;
              if (sm.leadPerson) merged.leadPerson = sm.leadPerson;
              if (sm.approver) merged.approver = sm.approver;
              merged.isApplied = sm.isApplied;
              orderedChecklist.push(merged);
              processedIds.add(rowId);
            }
          }

          // Bổ sung các bước có trong seed mà chưa có trong sheet (nếu có)
          (data.checklist || []).forEach(c => {
            if (c.id && !processedIds.has(c.id)) {
              orderedChecklist.push(c);
            }
          });

          // Tự động kiểm tra và đưa các bước con (như CBDT-10.1) về đúng sau bước cha nếu đang bị hiển thị nhầm ở cuối
          for (let i = 0; i < orderedChecklist.length; i++) {
            const item = orderedChecklist[i];
            if (item.stepCode === 'CBDT-10.1' || (item.stepCode && item.stepCode.includes('.') && item.stage && item.stage.startsWith('A'))) {
              const baseCode = item.stepCode.split('.')[0];
              const parentIdx = orderedChecklist.findIndex(c => c.projectCode === item.projectCode && c.stepCode === baseCode && c.id !== item.id);
              if (parentIdx !== -1 && (i !== parentIdx + 1)) {
                orderedChecklist.splice(i, 1);
                const targetIdx = (parentIdx < i) ? parentIdx + 1 : parentIdx;
                orderedChecklist.splice(targetIdx, 0, item);
                if (chkSheet) {
                  try {
                    repositionStepInSheet_(chkSheet, item.id, orderedChecklist[targetIdx - 1].id);
                  } catch(e) {}
                }
                break;
              }
            }
          }

          data.checklist = orderedChecklist;
        }
      }
    }

    if (data) {
      try {
        setAppCacheChunked_('PROJECTS_DATA', data, 1800);
      } catch(e) {}
      return { success: true, data: data };
    }

    return { success: false, error: 'Không tìm thấy dữ liệu Dự án' };
  } catch (err) {
    Logger.log('fetchProjectsData error: ' + err);
    return { 
      success: true, 
      data: typeof PROJECTS_SEED_DATA !== 'undefined' ? PROJECTS_SEED_DATA : null,
      warning: err.toString()
    };
  }
}

/**
 * Cập nhật trạng thái và ghi chú chung của một bước công việc
 */
function updateChecklistStepStatus(token, stepId, newStatus, generalNote, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!stepId) return { success: false, message: 'Thiếu ID bước công việc' };

    // 1. Cập nhật Spreadsheet nếu có
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
      if (s && s.getLastRow() > 1) {
        const data = s.getDataRange().getValues();
        const headers = data[0].map(h => String(h).trim().toLowerCase());
        const idCol = headers.indexOf('id');
        const statusCol = headers.indexOf('trạng thái');
        const noteCol = headers.indexOf('ghi chú chung');
        const updateTimeCol = headers.indexOf('cập nhật lúc');

        if (idCol >= 0) {
          for (let i = 1; i < data.length; i++) {
            if (String(data[i][idCol]).trim() === String(stepId).trim()) {
              const rowNum = i + 1;
              if (statusCol >= 0 && newStatus !== undefined && newStatus !== null) {
                s.getRange(rowNum, statusCol + 1).setValue(newStatus);
              }
              if (noteCol >= 0 && generalNote !== undefined && generalNote !== null) {
                s.getRange(rowNum, noteCol + 1).setValue(generalNote);
              }
              if (updateTimeCol >= 0) {
                s.getRange(rowNum, updateTimeCol + 1).setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'));
              }
              break;
            }
          }
        }
      }
    }

    // 2. Cập nhật Cache
    try {
      let cached = getAppCacheChunked_('PROJECTS_DATA');
      if (cached && cached.checklist) {
        const itm = cached.checklist.find(c => c.id === stepId);
        if (itm) {
          if (newStatus !== undefined && newStatus !== null) itm.status = newStatus;
          if (generalNote !== undefined && generalNote !== null) itm.note = generalNote;
          clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');
        }
      }
    } catch(e) {}

    // 3. Log history
    logProjectHistory_('CHECKLIST', stepId, 'CẬP NHẬT TRẠNG THÁI', 'Trạng thái: ' + newStatus + (generalNote ? ' | Ghi chú: ' + generalNote : ''), currentUser);

    return { success: true, message: 'Đã cập nhật bước ' + stepId + ' thành công' };
  } catch(err) {
    Logger.log('updateChecklistStepStatus error: ' + err);
    return { success: false, message: err.toString() };
  }
}

/**
 * Cập nhật thuộc tính dự án vào Spreadsheet và Cache
 */
function saveProjectProperties(token, projectData) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!projectData || !projectData.code) {
      return { success: false, message: 'Thiếu thông tin mã dự án' };
    }

    // 1. Cập nhật Cache PROJECTS_DATA
    let currentData = null;
    try {
      currentData = getAppCacheChunked_('PROJECTS_DATA');
    } catch(e) {}
    if (!currentData && typeof PROJECTS_SEED_DATA !== 'undefined') {
      currentData = JSON.parse(JSON.stringify(PROJECTS_SEED_DATA));
    }

    if (currentData && currentData.projects) {
      const idx = currentData.projects.findIndex(p => p.code === projectData.code);
      if (idx !== -1) {
        currentData.projects[idx] = Object.assign({}, currentData.projects[idx], projectData);
      } else {
        currentData.projects.push(projectData);
      }
      try {
        clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');
      } catch(e) {}
    }

    // 2. Ghi nhận vào Spreadsheet DM_DU_AN nếu có kết nối
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss) {
        let prjSheet = ss.getSheetByName(PROJECT_SHEETS.PROJECTS);
        if (!prjSheet) {
          prjSheet = ss.insertSheet(PROJECT_SHEETS.PROJECTS);
          prjSheet.appendRow(['Mã DA', 'Số TT', 'Tên dự án', 'Tên viết tắt', 'Loại hình', 'Chủ đầu tư', 'Số gói', 'Tổng ngân sách (VNĐ)', 'Giai đoạn', 'Trạng thái', 'Năm thực hiện', 'Ghi chú', 'Cập nhật lúc', 'Hạn chót DA']);
          formatSheetHeader_(prjSheet, 14);
        }
        const headerRow = prjSheet.getRange(1, 1, 1, prjSheet.getLastColumn()).getValues()[0];
        const hLowerPrj = headerRow.map(h => String(h).trim().toLowerCase());
        let dlCol = hLowerPrj.indexOf('hạn chót da') + 1;
        if (dlCol === 0) dlCol = hLowerPrj.indexOf('hạn chót') + 1;
        if (dlCol === 0) {
          prjSheet.getRange(1, headerRow.length + 1).setValue('Hạn chót DA');
          headerRow.push('Hạn chót DA');
          hLowerPrj.push('hạn chót da');
        }

        const codeColIdx = hLowerPrj.indexOf('mã da') >= 0 ? hLowerPrj.indexOf('mã da') : 0;
        const rows = prjSheet.getDataRange().getValues();
        let foundRow = -1;
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][codeColIdx]).trim().toUpperCase() === String(projectData.code).trim().toUpperCase()) {
            foundRow = i + 1;
            break;
          }
        }

        const rowValues = new Array(headerRow.length).fill('');
        for (let c = 0; c < headerRow.length; c++) {
          const col = hLowerPrj[c];
          if (col === 'mã da') rowValues[c] = projectData.code || '';
          else if (col === 'số tt' || col === 'stt') rowValues[c] = projectData.num || (projectData.code ? projectData.code.replace('DA', '') : '');
          else if (col === 'tên dự án') rowValues[c] = projectData.name || '';
          else if (col === 'tên viết tắt' || col === 'tên ngắn') rowValues[c] = projectData.shortName || '';
          else if (col === 'loại hình') rowValues[c] = projectData.typeCode || 'LH01';
          else if (col === 'chủ đầu tư' || col === 'đơn vị') rowValues[c] = projectData.investor || '';
          else if (col === 'số gói' || col === 'số gói thầu') rowValues[c] = projectData.packageCount || 0;
          else if (col === 'tổng ngân sách (vnđ)' || col === 'tổng ngân sách' || col === 'tổng mức đầu tư') rowValues[c] = cleanNumberServer_(projectData.budgetTotal) || 0;
          else if (col === 'giai đoạn') rowValues[c] = projectData.currentStage || 'Chuẩn bị đầu tư';
          else if (col === 'trạng thái') rowValues[c] = projectData.status || 'Đang triển khai';
          else if (col === 'năm thực hiện' || col === 'thời gian') rowValues[c] = projectData.years || '2026-2027';
          else if (col === 'ghi chú' || col === 'căn cứ pháp lý') rowValues[c] = projectData.note || '';
          else if (col === 'cập nhật lúc') rowValues[c] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
          else if (col === 'hạn chót da' || col === 'hạn chót' || col === 'deadline') rowValues[c] = projectData.deadlineDate || '2026-12-31';
        }

        if (foundRow > 0) {
          prjSheet.getRange(foundRow, 1, 1, rowValues.length).setValues([rowValues]);
        } else {
          prjSheet.appendRow(rowValues);
        }
      }
    } catch(sheetErr) {
      Logger.log('Spreadsheet saveProjectProperties warning: ' + sheetErr);
    }

    // 3. Ghi log
    logProjectHistory_('PROPERTIES', projectData.code, 'CẬP NHẬT DỰ ÁN', 'Tên: ' + (projectData.shortName || projectData.name), currentUser);

    return { success: true, message: 'Đã lưu thuộc tính dự án thành công', data: projectData };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

/**
 * Cập nhật thông tin chi tiết một bước công việc
 */
function saveChecklistStepToSheet(token, stepData, afterStepId, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    // Nếu currentUser truyền vào tham số thứ 2
    if (typeof afterStepId === 'object' && afterStepId !== null && !_clientUser) {
      _clientUser = afterStepId;
      afterStepId = stepData.afterStepId || '';
    }
    if (!afterStepId && stepData.afterStepId) {
      afterStepId = stepData.afterStepId;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
    if (!s) {
      setupProjectDatabaseSheets_(false);
      s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST);
    }

    if (s) {
      const data = s.getDataRange().getValues();
      const headers = data[0].map(h => String(h).trim().toLowerCase());
      const idColIdx = headers.indexOf('id');
      
      let targetRow = -1;
      let afterRow = -1;
      if (idColIdx >= 0) {
        for (let i = 1; i < data.length; i++) {
          const rowId = String(data[i][idColIdx]).trim();
          if (rowId === String(stepData.id).trim()) {
            targetRow = i + 1;
          }
          if (afterStepId && rowId === String(afterStepId).trim()) {
            afterRow = i + 1;
          }
        }
      }

      const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      const rowValues = [
        stepData.id || '',
        stepData.projectCode || '',
        stepData.packageCode || '',
        stepData.stage || '',
        stepData.stepCode || '',
        stepData.stepName || '',
        stepData.taskContent || '',
        stepData.department || '',
        stepData.leadPerson || '',
        stepData.approver || '',
        stepData.date || '',
        stepData.docNumber || '',
        stepData.status || 'Chưa thực hiện',
        stepData.legalBase || '',
        stepData.docForm || '',
        stepData.deadlineConstraint || '',
        stepData.isRequired || 'Bắt buộc',
        stepData.publishOnline || 'Không',
        stepData.note || '',
        stepData.isApplied !== false ? 'Có' : 'Không',
        timeStr
      ];

      if (targetRow > 0) {
        s.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
      } else if (afterRow > 0) {
        s.insertRowAfter(afterRow);
        s.getRange(afterRow + 1, 1, 1, rowValues.length).setValues([rowValues]);
      } else {
        s.appendRow(rowValues);
      }
    }

    // Cập nhật Cache
    try {
      let cached = getAppCacheChunked_('PROJECTS_DATA');
      if (cached && cached.checklist) {
        const idx = cached.checklist.findIndex(c => c.id === stepData.id);
        if (idx !== -1) {
          cached.checklist[idx] = Object.assign({}, cached.checklist[idx], stepData);
        } else if (afterStepId) {
          const afterIdx = cached.checklist.findIndex(c => c.id === afterStepId);
          if (afterIdx !== -1) {
            cached.checklist.splice(afterIdx + 1, 0, stepData);
          } else {
            cached.checklist.push(stepData);
          }
        } else {
          cached.checklist.push(stepData);
        }
        clearAppCache_('PROJECTS_DATA');
        clearAppCache_('ALL_APP_DATA');
      }
    } catch(e) {
      clearAppCache_('ALL_APP_DATA');
    }

    logProjectHistory_('CHECKLIST', stepData.id, 'SỬA BƯỚC', stepData.stepName, currentUser);
    return { success: true, message: 'Đã lưu bước công việc thành công' };
  } catch(err) {
    Logger.log('saveChecklistStepToSheet error: ' + err);
    return { success: false, message: err.toString() };
  }
}

/**
 * Ghi log vào sheet History
 */

/**
 * Xóa một bước công việc khỏi dự án (BẢO TOÀN MẪU GỐC)
 */
function deleteChecklistStepFromSheet(token, stepId, _clientUser) {
  const currentUser = requireUser_(token);
  requireAdmin_(currentUser, 'xóa bước công việc của gói thầu');
  acquireWriteLock_();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
    let deleted = false;
    let stepName = '';

    if (s) {
      const data = s.getDataRange().getValues();
      if (data.length > 1) {
        const headers = data[0].map(h => String(h).trim().toLowerCase());
        const idColIdx = headers.indexOf('id');
        const nameColIdx = headers.indexOf('stepname') >= 0 ? headers.indexOf('stepname') : 5;
        
        if (idColIdx >= 0) {
          for (let i = 1; i < data.length; i++) {
            if (String(data[i][idColIdx]).trim() === String(stepId).trim()) {
              stepName = data[i][nameColIdx] || '';
              s.deleteRow(i + 1);
              deleted = true;
              break;
            }
          }
        }
      }
    }

    // Cập nhật Cache
    try {
      let cached = getAppCacheChunked_('PROJECTS_DATA');
      if (cached && cached.checklist) {
        cached.checklist = cached.checklist.filter(c => String(c.id).trim() !== String(stepId).trim());
        clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');
      }
    } catch(e) {}

    logProjectHistory_('CHECKLIST', stepId, 'XÓA BƯỚC', stepName || ('ID: ' + stepId), currentUser);
    return { success: true, message: 'Đã xóa bước công việc thành công' };
  } catch(err) {
    Logger.log('deleteChecklistStepFromSheet error: ' + err);
    return { success: false, message: err.toString() };
  }
}

function logProjectHistory_(moduleCode, itemId, action, details, user) {
  if (typeof logSystemAction_ === 'function') {
    logSystemAction_('Dự án CNTT', itemId, action, details, user);
  } else {
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) return;
      const historySheet = ss.getSheetByName('History') || ss.getSheetByName('LichSu');
      if (!historySheet) return;
      
      const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
      const uName = (user && user.name) ? user.name : 'Admin';
      const uRole = (user && user.role) ? user.role : (user && user.dept ? user.dept : 'CNTT');
      
      historySheet.appendRow([
        String(Date.now()),
        String(itemId || ''),
        uName,
        uRole,
        String(action || ''),
        String(details || ''),
        timeStr,
        'Dự án CNTT'
      ]);
    } catch(e) {
      Logger.log('logProjectHistory_ error: ' + e);
    }
  }
}


/**
 * Helper ghi hoặc cập nhật dòng gói thầu vào DM_GOI_THAU theo cấu trúc tiêu đề động
 */
function saveOrAppendPackageRow_(pkgSheet, pkgData, timeStr) {
  if (!pkgSheet) return;
  const numRows = pkgSheet.getLastRow();
  let headers = [];
  if (numRows >= 1) {
    headers = pkgSheet.getRange(1, 1, 1, pkgSheet.getLastColumn()).getValues()[0];
  } else {
    headers = ['Mã gói thầu', 'Mã dự án', 'Tên gói thầu', 'Tên ngắn', 'Phân loại', 'Hình thức LCNT', 'Dự toán (VNĐ)', 'Thời gian thực hiện HĐ', 'Thời gian thực hiện gói thầu', 'Căn cứ NĐ 349', 'Ghi chú', 'Quy trình áp dụng', 'Cập nhật lúc'];
    pkgSheet.appendRow(headers);
    formatSheetHeader_(pkgSheet, headers.length);
  }

  let hLower = headers.map(h => String(h).trim().toLowerCase());
  if (hLower.indexOf('thời gian thực hiện gói thầu') === -1) {
    const newCol = headers.length + 1;
    pkgSheet.getRange(1, newCol).setValue('Thời gian thực hiện gói thầu');
    headers.push('Thời gian thực hiện gói thầu');
    hLower.push('thời gian thực hiện gói thầu');
  }

  const codeIdx = hLower.indexOf('mã gói thầu');
  let targetRow = -1;
  if (numRows > 1 && codeIdx >= 0) {
    const vals = pkgSheet.getRange(1, codeIdx + 1, numRows, 1).getValues();
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === String(pkgData.packageCode).trim()) {
        targetRow = i + 1;
        break;
      }
    }
  }

  const rowValues = new Array(headers.length).fill('');
  for (let c = 0; c < headers.length; c++) {
    const col = hLower[c];
    if (col === 'mã gói thầu') rowValues[c] = pkgData.packageCode || '';
    else if (col === 'mã dự án' || col === 'mã da') rowValues[c] = pkgData.projectCode || '';
    else if (col === 'tên gói thầu') rowValues[c] = pkgData.packageName || '';
    else if (col === 'tên ngắn') rowValues[c] = pkgData.shortName || '';
    else if (col === 'phân loại') rowValues[c] = pkgData.packageType || 'Tư vấn';
    else if (col === 'hình thức lcnt') rowValues[c] = pkgData.methodCode || 'CDT-RG';
    else if (col === 'dự toán (vnđ)') rowValues[c] = cleanNumberServer_(pkgData.budget) || 0;
    else if (col === 'thời gian thực hiện hđ' || col === 'thời gian thực hiện') rowValues[c] = pkgData.duration || '';
    else if (col === 'thời gian thực hiện gói thầu' || col === 'thời gian tổ chức lcnt') rowValues[c] = pkgData.biddingDuration || '';
    else if (col === 'căn cứ nđ 349' || col === 'căn cứ pháp lý') rowValues[c] = pkgData.legalBase || pkgData.nd349Check || '';
    else if (col === 'ghi chú') rowValues[c] = pkgData.note || '';
    else if (col === 'quy trình áp dụng') rowValues[c] = pkgData.workflowCode || '';
    else if (col === 'cập nhật lúc') rowValues[c] = timeStr;
  }

  if (targetRow > 0) {
    pkgSheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    pkgSheet.appendRow(rowValues);
  }
}

/**
 * Cập nhật thông tin gói thầu và danh sách checklist (nếu đổi hình thức áp dụng)
 */
function savePackageWithChecklist(token, pkgData, newChecklist, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!pkgData || !pkgData.packageCode) {
      return { success: false, message: 'Thiếu thông tin mã gói thầu' };
    }

    const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Cập nhật Spreadsheet DM_GOI_THAU
    if (ss) {
      let pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      if (!pkgSheet) {
        setupProjectDatabaseSheets_(false);
        pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      }
      if (pkgSheet) {
        saveOrAppendPackageRow_(pkgSheet, pkgData, timeStr);
      }
    }

      // 2. Nếu có danh sách checklist mới (do đổi hình thức LCNT), cập nhật CHECKLIST_DU_AN
      if (newChecklist && Array.isArray(newChecklist) && newChecklist.length > 0) {
        let chkSheet = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
        if (chkSheet && chkSheet.getLastRow() > 1) {
          const rows = chkSheet.getDataRange().getValues();
          const headers = rows[0].map(h => String(h).trim().toLowerCase());
          const pkgColIdx = headers.indexOf('mã gói');

          // Xóa các dòng cũ của gói thầu này từ dưới lên trên
          if (pkgColIdx >= 0) {
            for (let i = rows.length - 1; i >= 1; i--) {
              if (String(rows[i][pkgColIdx]).trim() === String(pkgData.packageCode).trim()) {
                chkSheet.deleteRow(i + 1);
              }
            }
          }

          // Thêm các dòng checklist mới
          const appendRows = [];
          newChecklist.forEach(c => {
            appendRows.push([
              c.id || '',
              c.projectCode || pkgData.projectCode,
              c.packageCode || pkgData.packageCode,
              c.stage || 'Lựa chọn nhà thầu',
              c.stepCode || '',
              c.stepName || '',
              c.taskContent || c.stepName || '',
              c.department || '',
              c.leadPerson || '',
              c.approver || '',
              c.date || '',
              c.docNumber || '',
              c.status || 'Chưa thực hiện',
              c.legalBase || '',
              c.docForm || '',
              c.deadlineConstraint || '',
              c.isRequired || 'Bắt buộc',
              c.publishOnline || 'Không',
              c.note || '',
              c.isApplied !== false ? 'Có' : 'Không',
              timeStr
            ]);
          });
          if (appendRows.length > 0) {
            chkSheet.getRange(chkSheet.getLastRow() + 1, 1, appendRows.length, appendRows[0].length).setValues(appendRows);
          }
        }
      }

    // 3. Cập nhật Cache
    try {
      let cached = getAppCacheChunked_('PROJECTS_DATA');
      if (cached) {
        if (cached.packages) {
          const idx = cached.packages.findIndex(p => p.packageCode === pkgData.packageCode);
          if (idx !== -1) cached.packages[idx] = Object.assign({}, cached.packages[idx], pkgData);
          else cached.packages.push(pkgData);
        }
        if (newChecklist && Array.isArray(newChecklist) && cached.checklist) {
          // Lọc bỏ checklist cũ của gói này và nối checklist mới vào
          cached.checklist = cached.checklist.filter(c => c.packageCode !== pkgData.packageCode).concat(newChecklist);
        }
        clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');
      }
    } catch(e) {}

    // 4. Ghi log
    logProjectHistory_('PACKAGE', pkgData.packageCode, 'CẬP NHẬT GÓI THẦU', 
      'Tên: ' + (pkgData.shortName || pkgData.packageName) + ' | Hình thức: ' + pkgData.methodCode + 
      (newChecklist ? ' (Đã tạo lại ' + newChecklist.length + ' bước checklist)' : ''), 
      currentUser
    );

    return { 
      success: true, 
      message: 'Đã lưu gói thầu ' + pkgData.packageCode + (newChecklist ? ' và tạo lại ' + newChecklist.length + ' bước checklist' : '') 
    };
  } catch(err) {
    Logger.log('savePackageWithChecklist error: ' + err);
    return { success: false, message: err.toString() };
  }
}

/**
 * Cập nhật hàng loạt ngày và trạng thái của các bước checklist (Auto-fill dates)
 */
function batchUpdateChecklistDates(token, updates, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!updates || !Array.isArray(updates) || updates.length === 0) return { success: true };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
      if (s && s.getLastRow() > 1) {
        const data = s.getDataRange().getValues();
        const headers = data[0].map(h => String(h).trim().toLowerCase());
        const idCol = headers.indexOf('id');
        const dateCol = headers.indexOf('ngày thực hiện');
        const statusCol = headers.indexOf('trạng thái');

        if (idCol >= 0) {
          const map = {};
          updates.forEach(u => map[String(u.id).trim()] = u);

          for (let i = 1; i < data.length; i++) {
            const id = String(data[i][idCol]).trim();
            if (map[id]) {
              const rowNum = i + 1;
              if (dateCol >= 0) {
                s.getRange(rowNum, dateCol + 1).setValue(map[id].date || '');
              }
              if (statusCol >= 0 && map[id].status) {
                s.getRange(rowNum, statusCol + 1).setValue(map[id].status);
              }
            }
          }
        }
      }
    }

    // Cập nhật Cache
    try {
      let cached = getAppCacheChunked_('PROJECTS_DATA');
      if (cached && cached.checklist) {
        const map = {};
        updates.forEach(u => map[u.id] = u);
        cached.checklist.forEach(c => {
          if (map[c.id]) {
            c.date = map[c.id].date;
            if (map[c.id].status) c.status = map[c.id].status;
          }
        });
        clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');
      }
    } catch(e) {}

    return { success: true, count: updates.length };
  } catch(err) {
    Logger.log('batchUpdateChecklistDates error: ' + err);
    return { success: false, message: err.toString() };
  }
}


/**
 * Thêm gói thầu mới kèm checklist khởi tạo từ mẫu quy trình
 */
function addPackageWithTemplate(token, pkgData, templateWfCode, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!pkgData || !pkgData.packageCode || !pkgData.projectCode) {
      return { success: false, message: 'Thiếu thông tin gói thầu hoặc dự án' };
    }

    pkgData.budget = cleanNumberServer_(pkgData.budget);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    // 1. Thêm vào DM_GOI_THAU
    if (ss) {
      let pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      if (!pkgSheet) {
        setupProjectDatabaseSheets_(false);
        pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      }
      if (pkgSheet) {
        saveOrAppendPackageRow_(pkgSheet, pkgData, timeStr);
      }
    }

    // 2. Sinh các bước checklist từ Mẫu chuẩn masterWorkflows
    let seed = typeof PROJECTS_SEED_DATA !== 'undefined' ? PROJECTS_SEED_DATA : null;
    let templateSteps = [];
    const wfCode = templateWfCode || pkgData.workflowCode || 'QT-CDT-RG';

    if (seed && seed.masterWorkflows) {
      templateSteps = seed.masterWorkflows.filter(function(w) {
        return w.workflowCode === wfCode && w.isApplied !== false;
      });
    }

    const newChecklistSteps = [];
    if (ss && templateSteps.length > 0) {
      let chkSheet = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
      if (chkSheet) {
        const appendRows = [];
        templateSteps.forEach(function(ts, idx) {
          const stepId = 'CL_' + pkgData.packageCode.replace(/[^a-zA-Z0-9]/g, '_') + '_' + String(idx + 1).padStart(2, '0');
          const stepObj = {
            id: stepId,
            projectCode: pkgData.projectCode,
            packageCode: pkgData.packageCode,
            stage: 'B. Thực hiện dự án',
            stepCode: ts.stepCode || ('BC-' + (idx + 1)),
            stepName: ts.stepName || '',
            taskContent: ts.taskContent || ts.stepName || '',
            department: ts.department || '',
            leadPerson: '',
            approver: ts.approver || '',
            date: '',
            docNumber: '',
            status: 'Chưa thực hiện',
            legalBase: ts.legalBase || '',
            docForm: ts.docForm || '',
            deadlineConstraint: ts.deadlineConstraint || '',
            isRequired: ts.isRequired || 'Bắt buộc',
            publishOnline: ts.publishOnline || 'Không',
            note: ts.note || '',
            isApplied: true
          };
          newChecklistSteps.push(stepObj);
          appendRows.push([
            stepObj.id,
            stepObj.projectCode,
            stepObj.packageCode,
            stepObj.stage,
            stepObj.stepCode,
            stepObj.stepName,
            stepObj.taskContent,
            stepObj.department,
            stepObj.leadPerson,
            stepObj.approver,
            stepObj.date,
            stepObj.docNumber,
            stepObj.status,
            stepObj.legalBase,
            stepObj.docForm,
            stepObj.deadlineConstraint,
            stepObj.isRequired,
            stepObj.publishOnline,
            stepObj.note,
            'Có',
            timeStr
          ]);
        });

        if (appendRows.length > 0) {
          chkSheet.getRange(chkSheet.getLastRow() + 1, 1, appendRows.length, appendRows[0].length).setValues(appendRows);
        }
      }
    }

    // 3. Xóa cache để làm tươi dữ liệu
    clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');

    logProjectHistory_('PACKAGE', pkgData.packageCode, 'THÊM GÓI THẦU MỚI', pkgData.packageName + ' (' + newChecklistSteps.length + ' bước)', currentUser);

    return {
      success: true,
      message: 'Đã tạo gói thầu [' + pkgData.packageCode + '] và ' + newChecklistSteps.length + ' bước công việc thành công',
      package: pkgData,
      checklist: newChecklistSteps
    };
  } catch(err) {
    Logger.log('addPackageWithTemplate error: ' + err);
    return { success: false, message: err.toString() };
  }
}

/**
 * Sao chép 1 gói thầu và toàn bộ checklist sang một dự án khác
 */
function copyPackageToProject(token, sourcePkgCode, targetProjectCode, newPkgCode, newPkgName, newBudget, newDuration, newBiddingDuration, resetStatus, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!sourcePkgCode || !targetProjectCode || !newPkgCode) {
      return { success: false, message: 'Thiếu thông tin sao chép gói thầu' };
    }

    // Tương thích ngược nếu tham số thứ 7 là boolean resetStatus
    if (typeof newBiddingDuration === 'boolean') {
      _clientUser = resetStatus;
      resetStatus = newBiddingDuration;
      newBiddingDuration = '';
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const budgetVal = cleanNumberServer_(newBudget);

    // 1. Tìm thông tin gói thầu nguồn
    let sourcePkg = null;
    let seed = typeof PROJECTS_SEED_DATA !== 'undefined' ? PROJECTS_SEED_DATA : null;

    if (ss) {
      const pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      if (pkgSheet && pkgSheet.getLastRow() > 1) {
        const rows = pkgSheet.getDataRange().getValues();
        const headers = rows[0].map(h => String(h).trim().toLowerCase());
        const codeIdx = headers.indexOf('mã gói thầu');
        if (codeIdx >= 0) {
          for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][codeIdx]).trim() === String(sourcePkgCode).trim()) {
              const durIdx = headers.indexOf('thời gian thực hiện hđ') >= 0 ? headers.indexOf('thời gian thực hiện hđ') : headers.indexOf('thời gian thực hiện');
              const bidDurIdx = headers.indexOf('thời gian thực hiện gói thầu') >= 0 ? headers.indexOf('thời gian thực hiện gói thầu') : headers.indexOf('thời gian tổ chức lcnt');
              sourcePkg = {
                packageCode: rows[i][codeIdx],
                projectCode: rows[i][headers.indexOf('mã dự án')] || '',
                packageName: rows[i][headers.indexOf('tên gói thầu')] || '',
                shortName: rows[i][headers.indexOf('tên ngắn')] || '',
                packageType: rows[i][headers.indexOf('phân loại')] || 'Tư vấn',
                methodCode: rows[i][headers.indexOf('hình thức lcnt')] || 'CDT-RG',
                budget: cleanNumberServer_(rows[i][headers.indexOf('dự toán (vnđ)')]),
                duration: durIdx >= 0 ? rows[i][durIdx] : '',
                biddingDuration: bidDurIdx >= 0 ? rows[i][bidDurIdx] : '',
                nd349Check: rows[i][headers.indexOf('căn cứ nđ 349')] || '',
                note: rows[i][headers.indexOf('ghi chú')] || '',
                workflowCode: rows[i][headers.indexOf('quy trình áp dụng')] || ''
              };
              break;
            }
          }
        }
      }
    }

    if (!sourcePkg && seed && seed.packages) {
      sourcePkg = seed.packages.find(p => p.packageCode === sourcePkgCode);
    }

    if (!sourcePkg) {
      return { success: false, message: 'Không tìm thấy gói thầu nguồn: ' + sourcePkgCode };
    }

    // Tạo gói thầu mới
    const newPkgObj = {
      packageCode: newPkgCode,
      projectCode: targetProjectCode,
      packageName: newPkgName || sourcePkg.packageName,
      shortName: sourcePkg.shortName || '',
      packageType: sourcePkg.packageType || 'Tư vấn',
      methodCode: sourcePkg.methodCode || 'CDT-RG',
      budget: budgetVal || sourcePkg.budget || 0,
      duration: newDuration || sourcePkg.duration || '',
      biddingDuration: newBiddingDuration || sourcePkg.biddingDuration || '45 ngày',
      nd349Check: sourcePkg.nd349Check || '',
      note: 'Sao chép từ gói ' + sourcePkgCode + '. ' + (sourcePkg.note || ''),
      workflowCode: sourcePkg.workflowCode || ''
    };

    // Lưu gói mới vào DM_GOI_THAU
    if (ss) {
      let pkgSheet = ss.getSheetByName(PROJECT_SHEETS.PACKAGES);
      if (pkgSheet) {
        saveOrAppendPackageRow_(pkgSheet, newPkgObj, timeStr);
      }
    }

    // 2. Tìm và nhân bản checklist của gói nguồn
    const clonedChecklist = [];
    const appendRows = [];

    // Đọc checklist nguồn từ sheet hoặc seed
    let sourceChecklist = [];
    if (ss) {
      const chkSheet = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
      if (chkSheet && chkSheet.getLastRow() > 1) {
        const rows = chkSheet.getDataRange().getValues();
        const headers = rows[0].map(h => String(h).trim().toLowerCase());
        const pkgColIdx = headers.indexOf('mã gói');
        if (pkgColIdx >= 0) {
          for (let i = 1; i < rows.length; i++) {
            if (String(rows[i][pkgColIdx]).trim() === String(sourcePkgCode).trim()) {
              sourceChecklist.push({
                stepCode: rows[i][headers.indexOf('mã bước')] || '',
                stepName: rows[i][headers.indexOf('tên bước')] || '',
                taskContent: rows[i][headers.indexOf('nội dung thực tế')] || '',
                department: rows[i][headers.indexOf('đơn vị thực hiện')] || '',
                leadPerson: rows[i][headers.indexOf('chủ trì')] || '',
                approver: rows[i][headers.indexOf('cấp ký duyệt')] || '',
                date: rows[i][headers.indexOf('ngày thực hiện')] || '',
                docNumber: rows[i][headers.indexOf('số hiệu vb / sản phẩm')] || '',
                status: rows[i][headers.indexOf('trạng thái')] || 'Chưa thực hiện',
                legalBase: rows[i][headers.indexOf('căn cứ pháp lý')] || '',
                docForm: rows[i][headers.indexOf('mẫu vb tt79')] || '',
                deadlineConstraint: rows[i][headers.indexOf('thời hạn / ràng buộc')] || '',
                isRequired: rows[i][headers.indexOf('bắt buộc')] || 'Bắt buộc',
                publishOnline: rows[i][headers.indexOf('đăng hệ thống')] || 'Không',
                note: rows[i][headers.indexOf('ghi chú chung')] || '',
                isApplied: true
              });
            }
          }
        }
      }
    }

    if (sourceChecklist.length === 0 && seed && seed.checklist) {
      sourceChecklist = seed.checklist.filter(c => c.packageCode === sourcePkgCode);
    }

    if (sourceChecklist.length > 0) {
      let chkSheet = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
      sourceChecklist.forEach(function(sc, idx) {
        const stepId = 'CL_' + newPkgCode.replace(/[^a-zA-Z0-9]/g, '_') + '_' + String(idx + 1).padStart(2, '0');
        const isReset = resetStatus !== false;
        const stepObj = {
          id: stepId,
          projectCode: targetProjectCode,
          packageCode: newPkgCode,
          stage: 'B. Thực hiện dự án',
          stepCode: sc.stepCode || ('BC-' + (idx + 1)),
          stepName: sc.stepName || '',
          taskContent: sc.taskContent || sc.stepName || '',
          department: sc.department || '',
          leadPerson: sc.leadPerson || '',
          approver: sc.approver || '',
          date: isReset ? '' : (sc.date || ''),
          docNumber: isReset ? '' : (sc.docNumber || ''),
          status: isReset ? 'Chưa thực hiện' : (sc.status || 'Chưa thực hiện'),
          legalBase: sc.legalBase || '',
          docForm: sc.docForm || '',
          deadlineConstraint: sc.deadlineConstraint || '',
          isRequired: sc.isRequired || 'Bắt buộc',
          publishOnline: sc.publishOnline || 'Không',
          note: sc.note || '',
          isApplied: sc.isApplied !== false
        };
        clonedChecklist.push(stepObj);
        appendRows.push([
          stepObj.id,
          stepObj.projectCode,
          stepObj.packageCode,
          stepObj.stage,
          stepObj.stepCode,
          stepObj.stepName,
          stepObj.taskContent,
          stepObj.department,
          stepObj.leadPerson,
          stepObj.approver,
          stepObj.date,
          stepObj.docNumber,
          stepObj.status,
          stepObj.legalBase,
          stepObj.docForm,
          stepObj.deadlineConstraint,
          stepObj.isRequired,
          stepObj.publishOnline,
          stepObj.note,
          'Có',
          timeStr
        ]);
      });

      if (chkSheet && appendRows.length > 0) {
        chkSheet.getRange(chkSheet.getLastRow() + 1, 1, appendRows.length, appendRows[0].length).setValues(appendRows);
      }
    }

    // 3. Xóa cache
    clearAppCache_('PROJECTS_DATA');
    clearAppCache_('ALL_APP_DATA');

    logProjectHistory_('PACKAGE', newPkgCode, 'SAO CHÉP GÓI THẦU', 'Sao chép từ ' + sourcePkgCode + ' sang ' + targetProjectCode + ' (' + clonedChecklist.length + ' bước)', currentUser);

    return {
      success: true,
      message: 'Đã sao chép gói thầu sang dự án ' + targetProjectCode + ' thành công (' + clonedChecklist.length + ' bước việc)',
      newPackage: newPkgObj,
      newChecklist: clonedChecklist
    };
  } catch(err) {
    Logger.log('copyPackageToProject error: ' + err);
    return { success: false, message: err.toString() };
  }
}

/**
 * Đổi thứ tự và di chuyển vị trí các công việc trong 1 gói thầu
 * @param {string} projectCode - Mã dự án
 * @param {string} packageCode - Mã gói thầu (hoặc ''/COMMON cho thủ tục chung)
 * @param {Array<string>} orderedStepIds - Mảng ID các bước theo thứ tự mới
 * @param {Object} currentUser - Thông tin người thực hiện
 */
function reorderPackageChecklist(token, projectCode, packageCode, orderedStepIds, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'projects', 'Dự án CNTT');
  acquireWriteLock_();
  try {
    if (!orderedStepIds || !Array.isArray(orderedStepIds) || orderedStepIds.length === 0) {
      return { success: false, message: 'Danh sách thứ tự rỗng' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST) || ss.getSheetByName('CHECKLIST');
    if (!s) {
      setupProjectDatabaseSheets_(false);
      s = ss.getSheetByName(PROJECT_SHEETS.CHECKLIST);
    }

    if (s && s.getLastRow() > 1) {
      const data = s.getDataRange().getValues();
      const headers = data[0].map(h => String(h).trim().toLowerCase());
      const idColIdx = headers.indexOf('id');
      const pkgColIdx = headers.indexOf('ma goi') >= 0 ? headers.indexOf('ma goi') : (headers.indexOf('ma goi thau') >= 0 ? headers.indexOf('ma goi thau') : headers.indexOf('ma gói'));

      if (idColIdx >= 0) {
        const headerRow = data[0];
        const rows = data.slice(1);

        const idToRowMap = {};
        const packageRowIndices = [];

        for (let i = 0; i < rows.length; i++) {
          const rowId = String(rows[i][idColIdx]).trim();
          idToRowMap[rowId] = rows[i];
          const rowPkg = pkgColIdx >= 0 ? String(rows[i][pkgColIdx]).trim() : '';
          
          const isMatchingPkg = (packageCode === 'COMMON' || !packageCode)
            ? (!rowPkg || rowPkg === '')
            : (rowPkg === String(packageCode).trim());

          if (isMatchingPkg && orderedStepIds.includes(rowId)) {
            packageRowIndices.push(i);
          }
        }

        if (packageRowIndices.length > 0) {
          const newPackageRows = [];
          orderedStepIds.forEach(id => {
            if (idToRowMap[id]) {
              newPackageRows.push(idToRowMap[id]);
            }
          });

          for (let k = 0; k < packageRowIndices.length && k < newPackageRows.length; k++) {
            rows[packageRowIndices[k]] = newPackageRows[k];
          }

          s.getRange(2, 1, rows.length, headerRow.length).setValues(rows);
        }
      }
    }

    // Cập nhật Cache
    try {
      let cached = getAppCacheChunked_('PROJECTS_DATA');
      if (cached && cached.checklist) {
        const idMap = {};
        cached.checklist.forEach(c => { idMap[c.id] = c; });

        const isPkg = (c) => (packageCode === 'COMMON' || !packageCode) 
          ? (!c.packageCode || c.packageCode === '') 
          : (c.packageCode === String(packageCode).trim());

        const newPkgSteps = [];
        orderedStepIds.forEach(id => {
          if (idMap[id]) newPkgSteps.push(idMap[id]);
        });

        const newCachedChecklist = [];
        let inserted = false;
        cached.checklist.forEach(c => {
          if (isPkg(c)) {
            if (!inserted) {
              newCachedChecklist.push(...newPkgSteps);
              inserted = true;
            }
          } else {
            newCachedChecklist.push(c);
          }
        });
        if (!inserted) {
          newCachedChecklist.push(...newPkgSteps);
        }

        cached.checklist = newCachedChecklist;
        setAppCacheChunked_('PROJECTS_DATA', cached, 1800);
      }
    } catch(e) {
      clearAppCache_('ALL_APP_DATA');
    }

    logProjectHistory_('CHECKLIST', packageCode, 'DOI THU TU CONG VIEC', 'Đổi thứ tự ' + orderedStepIds.length + ' công việc trong gói ' + (packageCode || 'Chung'), currentUser);

    return { success: true, message: 'Đã lưu thứ tự công việc mới' };
  } catch (err) {
    Logger.log('reorderPackageChecklist error: ' + err);
    return { success: false, message: err.toString() };
  }
}
/**
 * Di chuyển một dòng công việc về ngay sau một dòng khác trên Sheet
 */
function repositionStepInSheet_(chkSheet, stepId, afterStepId) {
  try {
    if (!chkSheet || chkSheet.getLastRow() <= 1) return;
    const data = chkSheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim().toLowerCase());
    const idIdx = headers.indexOf('id');
    if (idIdx < 0) return;

    let stepRowIdx = -1;
    let afterRowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      const id = String(data[i][idIdx]).trim();
      if (id === String(stepId).trim()) stepRowIdx = i + 1;
      if (id === String(afterStepId).trim()) afterRowIdx = i + 1;
    }

    if (stepRowIdx > 0 && afterRowIdx > 0 && stepRowIdx !== afterRowIdx + 1) {
      const rowVals = chkSheet.getRange(stepRowIdx, 1, 1, chkSheet.getLastColumn()).getValues();
      chkSheet.deleteRow(stepRowIdx);
      const targetInsertRow = (stepRowIdx < afterRowIdx) ? afterRowIdx : afterRowIdx + 1;
      chkSheet.insertRowAfter(targetInsertRow - 1);
      chkSheet.getRange(targetInsertRow, 1, 1, rowVals[0].length).setValues(rowVals);
      clearAppCache_('PROJECTS_DATA');
    }
  } catch(e) {
    Logger.log('repositionStepInSheet_ error: ' + e);
  }
}

