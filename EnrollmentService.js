/**
 * EnrollmentService.js - Phục vụ toàn bộ nghiệp vụ Module Quản Lý Hợp Đồng Tuyển Sinh
 */

/* ===================== HÀM DÙNG CHUNG (NỘI BỘ) ===================== */

/** Giá trị ghi xuống ô: mảng/đối tượng -> JSON, boolean -> TRUE/FALSE. */
function tsCellValue_(val) {
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (val === undefined || val === null) return '';
  if (Array.isArray(val) || (typeof val === 'object' && !(val instanceof Date))) {
    try { return JSON.stringify(val); } catch(e) { return ''; }
  }
  return val;
}

function tsRowYear_(row, yearIdx) {
  if (yearIdx < 0) return 2026;
  return Number(row[yearIdx]) || 2026;
}

/**
 * Tìm dòng hợp đồng tuyển sinh: khớp theo id + năm, hoặc theo mã trường + năm.
 * KHÔNG BAO GIỜ khớp theo mã trường giữa các năm khác nhau. Trả về số dòng (1-based) hoặc -1.
 */
function findTsContractRow_(data, headers, id, schoolCode, year) {
  const idIdx = headers.indexOf('id') >= 0 ? headers.indexOf('id') : 0;
  const scIdx = headers.indexOf('schoolCode') >= 0 ? headers.indexOf('schoolCode') : 2;
  const yIdx = headers.indexOf('year');
  const y = Number(year) || 2026;
  const idStr = String(id === undefined || id === null ? '' : id).trim();
  if (idStr) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idIdx]).trim() === idStr && tsRowYear_(data[i], yIdx) === y) return i + 1;
    }
  }
  const sc = String(schoolCode || '').trim().toUpperCase();
  if (sc) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][scIdx]).trim().toUpperCase() === sc && tsRowYear_(data[i], yIdx) === y) return i + 1;
    }
  }
  return -1;
}

function clearTsCaches_() {
  try {
    clearAppCache_('TS_ENROLLMENT_DATA');
    clearAppCache_('ALL_APP_DATA');
  } catch(e) {}
}

function saveTsContractToSheet(token, contractData, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'enrollment', 'HĐ Tuyển sinh');
  acquireWriteLock_();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const s = getTsContractsSheet_(ss);
    const data = s.getDataRange().getValues();
    let headers = data[0].map(h => String(h).trim());
    if (!headers.includes('year')) {
      s.getRange(1, headers.length + 1).setValue('year');
      headers.push('year');
    }
    if (!headers.includes('isComposite')) {
      s.getRange(1, headers.length + 1).setValue('isComposite');
      headers.push('isComposite');
    }
    if (!headers.includes('childSchoolCodes')) {
      s.getRange(1, headers.length + 1).setValue('childSchoolCodes');
      headers.push('childSchoolCodes');
    }
    if (!headers.includes('compositeType')) {
      s.getRange(1, headers.length + 1).setValue('compositeType');
      headers.push('compositeType');
    }

    contractData.year = Number(contractData.year) || 2026;
    const rowIndex = findTsContractRow_(data, headers, contractData.id, contractData.schoolCode, contractData.year);
    if (!contractData.id) contractData.id = 'HD_' + String(contractData.schoolCode || '').trim() + '_' + contractData.year;

    if (contractData.progressHistory && typeof contractData.progressHistory !== 'string') {
      try {
        contractData.progressHistory = JSON.stringify(contractData.progressHistory);
      } catch(e) {}
    }

    // Xử lý childSchoolCodes, compositeType và isComposite
    const sCodeClean = String(contractData.schoolCode || '').trim().toUpperCase();
    let childCodesArr = [];
    if (contractData.childSchoolCodes) {
      if (Array.isArray(contractData.childSchoolCodes)) {
        childCodesArr = contractData.childSchoolCodes;
      } else if (typeof contractData.childSchoolCodes === 'string') {
        try {
          childCodesArr = JSON.parse(contractData.childSchoolCodes);
        } catch(e) {
          childCodesArr = contractData.childSchoolCodes.split(',').map(c => c.trim()).filter(Boolean);
        }
      }
    }
    // Loại trừ chính mã trường mẹ khỏi danh sách con
    childCodesArr = childCodesArr.filter(c => String(c).trim().toUpperCase() !== sCodeClean);

    if (!contractData.compositeType) {
      if (['DT', 'DH', 'DD'].includes(sCodeClean)) {
        contractData.compositeType = 'REGION';
      } else if (childCodesArr.length > 0) {
        contractData.compositeType = 'BRANCH';
      } else {
        contractData.compositeType = 'INDEPENDENT';
      }
    }

    contractData.isComposite = contractData.compositeType !== 'INDEPENDENT' && childCodesArr.length > 0;
    contractData.childSchoolCodes = JSON.stringify(childCodesArr);
    contractData.year = Number(contractData.year) || 2026;
    contractData.updatedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    contractData.updatedBy = (currentUser && currentUser.name) ? currentUser.name : 'System';

    const rowValues = headers.map(h => tsCellValue_(contractData[h]));

    if (rowIndex > 0) {
      s.getRange(rowIndex, 1, 1, headers.length).setValues([rowValues]);
    } else {
      s.appendRow(rowValues);
    }
    clearTsCaches_();

    // Ghi nhật ký thao tác vào Lịch sử hệ thống
    try {
      if (typeof logSystemAction_ === 'function') {
        const actName = rowIndex !== -1 ? ('Cập nhật tiến độ trường ' + contractData.schoolCode) : ('Thêm trường mới ' + contractData.schoolCode);
        const detParts = [];
        if (contractData.isComposite) detParts.push('ĐH Vùng (' + childCodesArr.length + ' đơn vị: ' + childCodesArr.join(', ') + ')');
        if (contractData.hdStatus) detParts.push('HĐ: ' + contractData.hdStatus);
        if (contractData.hdHardReceived) detParts.push('Bản cứng HĐ: ' + contractData.hdHardReceived);
        if (contractData.tlStatus) detParts.push('BBTL: ' + contractData.tlStatus);
        if (contractData.tlHardReceived) detParts.push('Bản cứng TL: ' + contractData.tlHardReceived);
        if (contractData.bkHanded) detParts.push('Đã giao ĐHBK');
        if (contractData.hdNote) detParts.push('Ghi chú: ' + contractData.hdNote);
        logSystemAction_('Hợp đồng tuyển sinh', contractData.schoolCode, actName, detParts.join(' | ') || 'Cập nhật thông tin', currentUser);
      }
    } catch(eLog) {
      Logger.log('Lỗi logSystemAction_ trong EnrollmentService: ' + eLog);
    }

    // ĐỒNG BỘ QUAN HỆ TRƯỜNG CON TRỰC THUỘC SANG TS_SoLieuGoc (tsWishes)
    try {
      const wSheet = getTsWishesSheet_(ss);
      if (wSheet && wSheet.getLastRow() > 1) {
        const wData = wSheet.getDataRange().getValues();
        const wHeaders = wData[0].map(h => String(h).trim());
        const scIdx = wHeaders.indexOf('schoolCode');
        const pcIdx = wHeaders.indexOf('parentCode');

        if (scIdx >= 0 && pcIdx >= 0) {
          const parentCode = String(contractData.schoolCode || '').trim().toUpperCase();
          const childUpperSet = new Set(contractData.isComposite ? childCodesArr.map(c => String(c).trim().toUpperCase()) : []);

          for (let i = 1; i < wData.length; i++) {
            const sc = String(wData[i][scIdx] || '').trim().toUpperCase();
            const currentPc = String(wData[i][pcIdx] || '').trim().toUpperCase();

            if (childUpperSet.has(sc)) {
              if (currentPc !== parentCode) {
                wSheet.getRange(i + 1, pcIdx + 1).setValue(contractData.schoolCode);
              }
            } else if (currentPc === parentCode) {
              // Trường con trước đó bị gỡ bỏ khỏi ĐH Vùng
              wSheet.getRange(i + 1, pcIdx + 1).setValue('');
            }
          }
        }
      }
    } catch(errWishSync) {
      Logger.log('Lỗi đồng bộ parentCode sang TS_SoLieuGoc: ' + errWishSync);
    }

    return { success: true, contract: contractData };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Lưu hoặc cập nhật một dòng số liệu gốc nguyện vọng
 */
function saveTsWishToSheet(token, wishData, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'enrollment', 'HĐ Tuyển sinh');
  acquireWriteLock_();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const s = getTsWishesSheet_(ss);
    const data = s.getDataRange().getValues();
    let headers = data[0].map(h => String(h).trim());
    if (!headers.includes('year')) {
      s.getRange(1, headers.length + 1).setValue('year');
      headers.push('year');
    }
    wishData.year = Number(wishData.year) || 2026;
    const wIdIdx = headers.indexOf('id') >= 0 ? headers.indexOf('id') : 0;
    const wScIdx = headers.indexOf('schoolCode') >= 0 ? headers.indexOf('schoolCode') : 1;
    const wPcIdx = headers.indexOf('parentCode') >= 0 ? headers.indexOf('parentCode') : 4;
    const wYIdx = headers.indexOf('year');
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (tsRowYear_(data[i], wYIdx) !== wishData.year) continue;
      if ((wishData.id && String(data[i][wIdIdx]).trim() === String(wishData.id).trim()) ||
          (String(data[i][wScIdx]).trim() === String(wishData.schoolCode).trim() && String(data[i][wPcIdx]).trim() === String(wishData.parentCode || '').trim())) {
        rowIndex = i + 1;
        break;
      }
    }

    wishData.amountTT = Number(wishData.paidWishes || 0) * Number(wishData.rateTT || 3100);
    wishData.amountVT = Number(wishData.paidWishes || 0) * Number(wishData.rateVT || 1025);
    wishData.isUnder1M = wishData.amountTT < 1000000;
    wishData.updatedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    wishData.updatedBy = (currentUser && currentUser.name) ? currentUser.name : 'System';

    const rowValues = headers.map(h => tsCellValue_(wishData[h]));

    if (rowIndex > 0) {
      s.getRange(rowIndex, 1, 1, headers.length).setValues([rowValues]);
    } else {
      s.appendRow(rowValues);
    }
    clearTsCaches_();
    return { success: true, wish: wishData };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Cập nhật trạng thái hàng loạt hợp đồng (Bàn giao Bách Khoa, ...)
 */
function batchUpdateTsContractsInSheet(token, contractsList, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'enrollment', 'HĐ Tuyển sinh');
  acquireWriteLock_();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const s = getTsContractsSheet_(ss);
    const data = s.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim());
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const uName = (currentUser && currentUser.name) ? currentUser.name : 'System';
    let count = 0;

    (Array.isArray(contractsList) ? contractsList : []).forEach(c => {
      if (!c) return;
      c.year = Number(c.year) || 2026;
      const rIdx = findTsContractRow_(data, headers, c.id, c.schoolCode, c.year);
      if (rIdx > 0) {
        c.updatedAt = nowStr;
        c.updatedBy = uName;
        const rowVals = headers.map(h => tsCellValue_(c[h]));
        s.getRange(rIdx, 1, 1, headers.length).setValues([rowVals]);
        count++;
      }
    });
    clearTsCaches_();
    return { success: true, count: count };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Xóa một trường khỏi danh mục hợp đồng tuyển sinh
 */
function deleteTsContractFromSheet(token, contractId, year) {
  const currentUser = requireUser_(token);
  requireAdmin_(currentUser, 'xóa trường khỏi danh mục hợp đồng tuyển sinh');
  acquireWriteLock_();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const s = getTsContractsSheet_(ss);
    const data = s.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim());
    const idIdx = headers.indexOf('id') >= 0 ? headers.indexOf('id') : 0;
    const yIdx = headers.indexOf('year');
    const idStr = String(contractId === undefined || contractId === null ? '' : contractId).trim();
    const yNum = (typeof year === 'number' || (typeof year === 'string' && year.trim() !== '')) ? (Number(year) || null) : null;
    if (!idStr) return { success: false, error: 'Thiếu mã bản ghi cần xóa' };
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idIdx]).trim() !== idStr) continue;
      if (yNum !== null && tsRowYear_(data[i], yIdx) !== yNum) continue;
      const info = String(data[i][headers.indexOf('schoolCode') >= 0 ? headers.indexOf('schoolCode') : 2] || '') + ' (' + tsRowYear_(data[i], yIdx) + ')';
      s.deleteRow(i + 1);
      clearTsCaches_();
      try { logSystemAction_('Hợp đồng tuyển sinh', idStr, 'Xóa trường khỏi danh mục', info, currentUser); } catch(e) {}
      return { success: true };
    }
    return { success: false, error: 'Không tìm thấy trường cần xóa' };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Tải riêng số liệu Hợp đồng Tuyển sinh phục vụ On-Demand Loading
 */
function fetchEnrollmentData(token) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'enrollment', 'HĐ Tuyển sinh');
  return fetchEnrollmentData_();
}

function fetchEnrollmentData_() {
  const cached = getAppCacheChunked_('TS_ENROLLMENT_DATA');
  if (cached) return cached;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let tsContracts = [];
  try {
    const tsSheet = getTsContractsSheet_(ss);
    if (tsSheet && tsSheet.getLastRow() > 1) {
      const rows = tsSheet.getDataRange().getValues();
      const headers = rows[0].map(h => String(h).trim());
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r[0] && !r[1]) continue;
        let obj = {};
        headers.forEach((h, idx) => {
          let val = r[idx];
          if (val instanceof Date) {
            val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
          } else {
            val = val !== undefined && val !== null ? String(val) : '';
          }
          obj[h] = val;
        });
        // Đọc theo TÊN CỘT (không theo vị trí cố định)
        const parseJsonArray = function(v, splitComma) {
          if (Array.isArray(v)) return v;
          const sv = String(v === undefined || v === null ? '' : v).trim();
          if (!sv) return [];
          try { const p = JSON.parse(sv); return Array.isArray(p) ? p : []; }
          catch(e) { return splitComma ? sv.split(',').map(function(x) { return x.trim(); }).filter(Boolean) : []; }
        };
        obj.progressHistory = parseJsonArray(obj.progressHistory, false);
        obj.childSchoolCodes = parseJsonArray(obj.childSchoolCodes, true);
        if (obj.schoolCode === 'D83') {
          obj.schoolCode = 'E27';
          obj.schoolName = 'TRƯỜNG CAO ĐẲNG Y TẾ THANH HÓA';
          obj.compositeNote = '';
        }
        if (obj.compositeNote && (obj.compositeNote.includes('triệu') || obj.compositeNote.includes('1M') || obj.compositeNote.includes('E27'))) {
          obj.compositeNote = '';
        }
        obj.year = Number(obj.year) || 2026;
        obj.paidWishes = Number(obj.paidWishes) || 0;
        obj.amountTT = Number(obj.amountTT) || 0;
        obj.amountVT = Number(obj.amountVT) || 0;
        obj.isUnder1M = obj.isUnder1M === 'true' || obj.isUnder1M === true || obj.amountTT < 1000000;
        obj.bkHanded = obj.bkHanded === 'true' || obj.bkHanded === true || String(obj.bkHanded).toLowerCase() === 'đã giao';
        obj.vtHanded = obj.vtHanded === 'true' || obj.vtHanded === true || String(obj.vtHanded).toLowerCase() === 'đã giao' || (obj.vtHanded === undefined ? obj.bkHanded : false);
        obj.isComposite = obj.isComposite === 'true' || obj.isComposite === true || (obj.childSchoolCodes && obj.childSchoolCodes.length > 0);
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
  } catch(e) {
    if (typeof TS_SEED_DATA !== 'undefined' && TS_SEED_DATA.contractProgress) {
      tsContracts = TS_SEED_DATA.contractProgress;
    }
  }

  let tsWishes = [];
  try {
    const wishSheet = getTsWishesSheet_(ss);
    if (wishSheet && wishSheet.getLastRow() > 1) {
      const rows = wishSheet.getDataRange().getValues();
      const headers = rows[0].map(h => String(h).trim());
      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        if (!r[0] && !r[1]) continue;
        let obj = {};
        headers.forEach((h, idx) => {
          let val = r[idx];
          obj[h] = val !== undefined && val !== null ? String(val) : '';
        });
        obj.year = Number(obj.year) || 2026;
        obj.paidWishes = Number(obj.paidWishes) || 0;
        obj.rateTT = Number(obj.rateTT) || 3100;
        obj.rateVT = Number(obj.rateVT) || 1025;
        obj.amountTT = Number(obj.amountTT) || (obj.paidWishes * obj.rateTT);
        obj.amountVT = Number(obj.amountVT) || (obj.paidWishes * obj.rateVT);
        obj.isUnder1M = obj.isUnder1M === 'true' || obj.isUnder1M === true || obj.amountTT < 1000000;
        tsWishes.push(obj);
      }
    }
  } catch(e) {
    if (typeof TS_SEED_DATA !== 'undefined' && TS_SEED_DATA.rawWishes) {
      tsWishes = TS_SEED_DATA.rawWishes;
    }
  }

  const result = { tsContracts: tsContracts, tsWishes: tsWishes };
  setAppCacheChunked_('TS_ENROLLMENT_DATA', result, 1800);
  return result;
}


function tsKeyPart_(v) {
  return String(v === undefined || v === null ? '' : v).trim().toUpperCase();
}

/**
 * Ghi danh sách vào sheet tuyển sinh theo kiểu cập nhật-hoặc-thêm, khóa = keyFn + năm.
 * - Dòng đã có: chỉ ghi đè các ô có giá trị mới (ô trống giữ nguyên); keepIfEmptyJson: cột JSON "[]" coi như trống.
 * - Dòng chưa có: thêm mới ở cuối.
 * Trả về số dòng thêm / cập nhật và số khóa đang bị trùng sẵn theo từng năm (không tự xóa).
 */
function upsertTsRows_(sheet, list, year, nowStr, uName, keyFn, keepIfEmptyJson) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  if (!headers.includes('year')) {
    sheet.getRange(1, headers.length + 1).setValue('year');
    headers.push('year');
  }
  const yIdx = headers.indexOf('year');
  const width = headers.length;

  // Chỉ mục dòng hiện có + đếm trùng sẵn
  const keyRow = {};
  const seen = {};
  const duplicates = {};
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    while (row.length < width) row.push('');
    const base = keyFn(null, headers, row);
    if (!base || base.split('|')[0] === '') continue;
    const y = tsRowYear_(row, yIdx);
    const k = base + '#' + y;
    if (seen[k]) {
      duplicates[y] = (duplicates[y] || 0) + 1;
    } else {
      seen[k] = true;
      keyRow[k] = i; // dòng đầu tiên của khóa
    }
  }

  const isEmptyVal = (h, v) => {
    if (v === undefined || v === null || v === '') return true;
    if (keepIfEmptyJson.indexOf(h) !== -1) {
      if (Array.isArray(v)) return v.length === 0;
      if (String(v).trim() === '[]') return true;
    }
    return false;
  };

  const changedIdx = [];
  const appendRows = [];
  list.forEach(obj => {
    if (!obj) return;
    obj.year = year;
    obj.updatedAt = nowStr;
    obj.updatedBy = uName;
    const k = keyFn(obj, headers, null) + '#' + year;
    const existingIdx = keyRow[k];
    if (existingIdx !== undefined) {
      const row = data[existingIdx];
      headers.forEach((h, c) => {
        if (h === 'id' && String(row[c] || '').trim() !== '') return; // giữ mã bản ghi đang có
        if (isEmptyVal(h, obj[h])) return;
        row[c] = tsCellValue_(obj[h]);
      });
      if (changedIdx.indexOf(existingIdx) === -1) changedIdx.push(existingIdx);
    } else {
      const newRow = headers.map(h => {
        const v = obj[h];
        if (keepIfEmptyJson.indexOf(h) !== -1 && (v === undefined || v === null || v === '')) return '[]';
        return tsCellValue_(v);
      });
      appendRows.push(newRow);
      keyRow[k] = -1; // tránh thêm trùng nếu file nhập có 2 dòng cùng khóa
    }
  });

  // Ghi các dòng cập nhật: gom thành một khối nếu vùng đó không chứa công thức, ngược lại ghi từng dòng
  if (changedIdx.length > 0) {
    const minI = Math.min.apply(null, changedIdx);
    const maxI = Math.max.apply(null, changedIdx);
    const block = sheet.getRange(minI + 1, 1, maxI - minI + 1, width);
    const hasFormula = block.getFormulas().some(r => r.some(f => f));
    if (!hasFormula) {
      block.setValues(data.slice(minI, maxI + 1).map(r => r.slice(0, width)));
    } else {
      changedIdx.forEach(i => sheet.getRange(i + 1, 1, 1, width).setValues([data[i].slice(0, width)]));
    }
  }
  if (appendRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, appendRows.length, width).setValues(appendRows);
  }
  return { inserted: appendRows.length, updated: changedIdx.length, duplicates: duplicates };
}

/**
 * Nhap du lieu dong loat cho mot nam tu Excel (Contracts & Wishes)
 */
function batchImportTsYearData(token, year, contractsList, wishesList, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'enrollment', 'HĐ Tuyển sinh');
  acquireWriteLock_();
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    year = Number(year) || 2026;
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const uName = (currentUser && currentUser.name) ? currentUser.name : 'System';

    let countContracts = 0;
    let countWishes = 0;

    // Nhập dữ liệu năm: CẬP NHẬT dòng đã có (khớp mã trường + năm), chỉ THÊM dòng chưa có.
    // Ô để trống trong file nhập không xóa dữ liệu đang có (giữ lịch sử tiến độ, danh sách trường con...).
    let updatedContracts = 0;
    let updatedWishes = 0;
    let duplicateReport = {};

    // 1. Hợp đồng
    if (contractsList && contractsList.length > 0) {
      const cSheet = getTsContractsSheet_(ss);
      const r = upsertTsRows_(cSheet, contractsList, year, nowStr, uName,
        (obj, hdr, row) => tsKeyPart_(obj ? obj.schoolCode : row[hdr.indexOf('schoolCode')]),
        ['progressHistory', 'childSchoolCodes']);
      countContracts = r.inserted;
      updatedContracts = r.updated;
      duplicateReport = r.duplicates;
    }

    // 2. Số liệu gốc nguyện vọng (khớp mã trường + đơn vị mẹ + năm)
    if (wishesList && wishesList.length > 0) {
      const wSheet = getTsWishesSheet_(ss);
      const r = upsertTsRows_(wSheet, wishesList, year, nowStr, uName,
        (obj, hdr, row) => obj
          ? tsKeyPart_(obj.schoolCode) + '|' + tsKeyPart_(obj.parentCode)
          : tsKeyPart_(row[hdr.indexOf('schoolCode')]) + '|' + tsKeyPart_(row[hdr.indexOf('parentCode')]),
        []);
      countWishes = r.inserted;
      updatedWishes = r.updated;
    }

    clearTsCaches_();
    try {
      logSystemAction_('Hợp đồng tuyển sinh', 'NAM_' + year, 'Nhập dữ liệu năm ' + year,
        'Hợp đồng: thêm ' + countContracts + ', cập nhật ' + updatedContracts + ' | Số liệu gốc: thêm ' + countWishes + ', cập nhật ' + updatedWishes, currentUser);
    } catch (eLog) {}

    return { success: true, countContracts: countContracts, countWishes: countWishes,
      updatedContracts: updatedContracts, updatedWishes: updatedWishes, existingDuplicates: duplicateReport };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}


/**
 * Lưu cập nhật trạng thái hàng loạt cho nhiều hợp đồng tuyển sinh
 */
function batchSaveTsContractsToSheet(token, contractsList, _clientUser) {
  const currentUser = requireUser_(token);
  requireMenu_(currentUser, 'enrollment', 'HĐ Tuyển sinh');
  acquireWriteLock_();
  try {
    if (!contractsList || !Array.isArray(contractsList) || contractsList.length === 0) {
      return { success: true, count: 0 };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const s = getTsContractsSheet_(ss);
    const data = s.getDataRange().getValues();
    let headers = data[0].map(h => String(h).trim());
    if (!headers.includes('year')) {
      s.getRange(1, headers.length + 1).setValue('year');
      headers.push('year');
    }

    const timeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const uName = (currentUser && currentUser.name) ? currentUser.name : 'System';

    contractsList.forEach(contractData => {
      if (contractData.progressHistory && typeof contractData.progressHistory !== 'string') {
        try {
          contractData.progressHistory = JSON.stringify(contractData.progressHistory);
        } catch(e) {}
      }
      contractData.year = Number(contractData.year) || 2026;
      contractData.updatedAt = timeStr;
      contractData.updatedBy = uName;

      const rowIndex = findTsContractRow_(data, headers, contractData.id, contractData.schoolCode, contractData.year);
      const rowValues = headers.map(h => tsCellValue_(contractData[h]));

      if (rowIndex > 0) {
        s.getRange(rowIndex, 1, 1, headers.length).setValues([rowValues]);
      } else {
        s.appendRow(rowValues);
        data.push(rowValues);
      }
    });

    clearTsCaches_();

    return { success: true, count: contractsList.length };
  } catch(err) {
    return { success: false, error: err.toString() };
  }
}
