/**
 * TaskService.js - Phục vụ toàn bộ nghiệp vụ Quản Lý Công Việc & Hợp Đồng Chung
 */

function isAdminRoleServer_(user) {
  return !!(user && String(user.role || '').trim() === 'Admin');
}

function isDirectorateRoleServer_(user) {
  const r = String((user && user.role) || '').trim();
  return r === 'Giám đốc' || r === 'Phó Giám đốc';
}

function isDeptLeadershipRoleServer_(user) {
  const r = String((user && user.role) || '').trim();
  return r === 'Trưởng phòng' || r === 'Phó phòng' || r === 'Chánh Văn phòng';
}

function isSameDeptServer_(deptA, deptB) {
  const a = String(deptA || '').trim().toLowerCase();
  const b = String(deptB || '').trim().toLowerCase();
  return a !== '' && a === b;
}

function escapeHtml_(v) {
  return String(v === undefined || v === null ? '' : v)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function safeInvalidateCacheServer_() {
  try {
    if (typeof invalidateAllAppCache_ === 'function') invalidateAllAppCache_();
    if (typeof clearStaffCache_ === 'function') clearStaffCache_();
  } catch(e) {}
}

function saveTaskToSheet(token, taskData, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let taskSheet = getTasksSheet_(ss);
  let histSheet = getHistorySheet_(ss);

  const taskRows = taskSheet.getDataRange().getValues();
  const now = new Date();
  const nowStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  
  let targetRowIndex = -1;
  let oldTask = null;

  if (taskData.id) {
    for (let i = 1; i < taskRows.length; i++) {
      if (String(taskRows[i][0]) === String(taskData.id)) {
        targetRowIndex = i + 1;
        oldTask = taskRows[i];
        break;
      }
    }
  }

  const isAdmin = isAdminRoleServer_(currentUser);
  const isDirectorate = isDirectorateRoleServer_(currentUser);

  if (targetRowIndex !== -1 && oldTask) {
    const isLead = String(oldTask[7] || '').trim().toLowerCase() === String((currentUser && currentUser.name) || '').trim().toLowerCase();
    const isHostMember = isSameDeptServer_(currentUser && currentUser.dept, oldTask[1]);
    const isDeptLead = isDeptLeadershipRoleServer_(currentUser) && isHostMember;
    const isExistingSubtask = String(oldTask[22] || '').trim() !== '';

    if (isExistingSubtask) {
      if (!isAdmin && !(isHostMember && (isDeptLead || isLead))) {
        throw new Error('Nhiệm vụ Cấp 2 thuộc nội bộ phòng chủ trì — chỉ nhân sự được phân quyền trong phòng chủ trì mới được phép sửa!');
      }
    } else {
      if (!isAdmin && !isDirectorate && !isDeptLead && !isLead) {
        throw new Error('Phòng phối hợp hoặc người theo dõi chỉ được xem. Chỉ Ban Giám đốc, Admin, Lãnh đạo phòng chủ trì hoặc Chủ trì nhiệm vụ mới được phép sửa!');
      }
    }
  } else if (taskData.parentId && String(taskData.parentId).trim() !== '') {
    // Tạo mới nhiệm vụ Cấp 2: chỉ phòng chủ trì của nhiệm vụ cha (hoặc Admin) mới được tạo
    const parentRow = taskRows.find((r, idx) => idx > 0 && String(r[0]) === String(taskData.parentId).trim());
    const parentDept = parentRow ? parentRow[1] : taskData.department;
    if (!isAdmin && !isSameDeptServer_(currentUser && currentUser.dept, parentDept)) {
      throw new Error('Chỉ nhân sự thuộc phòng chủ trì mới được tạo nhiệm vụ Cấp 2 cho nhiệm vụ này!');
    }
  }

  if (taskData && taskData._redacted) {
    throw new Error('Không thể lưu nhiệm vụ Cấp 2 đang bị ẩn nội dung!');
  }
  const taskId = taskData.id ? String(taskData.id) : String(Date.now());
  // Ý kiến chỉ đạo và người theo dõi chỉ thay đổi qua chức năng riêng: khi sửa nhiệm vụ, giữ nguyên giá trị đang có trên sheet
  // (tránh xóa mất chỉ đạo mà người sửa không được xem).
  const directionsStr = (targetRowIndex !== -1 && oldTask) ? String(oldTask[17] || '[]') : JSON.stringify(taskData.directionsList || []);
  const watchersStr = (targetRowIndex !== -1 && oldTask) ? String(oldTask[19] || '[]') : JSON.stringify(taskData.watchers || []);
  const checklistStr = JSON.stringify(taskData.checklist || []);
  const createdAtVal = taskData.createdAt || (oldTask && oldTask[21]) || Date.now();
  const assignedByVal = String(taskData.assignedBy || (oldTask && oldTask[23]) || (!oldTask && currentUser ? currentUser.name : '') || '').trim();
  const normDeptFn = (typeof normalizeDepartmentNameServer_ === 'function') ? normalizeDepartmentNameServer_ : (v => String(v || '').trim());
  const hostDeptTrim = normDeptFn(taskData.department || '');
  const rawCollabDepts = Array.isArray(taskData.collabDepartments) ? taskData.collabDepartments : [];
  const cleanCollabDepts = Array.from(new Set(
    rawCollabDepts.map(d => normDeptFn(d)).filter(d => d && d.toLowerCase() !== hostDeptTrim.toLowerCase())
  ));
  const collabDeptsStr = JSON.stringify(cleanCollabDepts);

  const rowData = [
    taskId,
    hostDeptTrim,
    taskData.workType || 'Theo kế hoạch',
    taskData.year || 2026,
    taskData.month || 10,
    taskData.week || 40,
    taskData.title || '',
    taskData.lead || '',
    taskData.collab || '',
    taskData.deadline || '',
    taskData.actualDate || '',
    taskData.priority || 'Trung bình',
    taskData.status || 'Đang thực hiện',
    taskData.result || '',
    taskData.product || '',
    taskData.issues || '',
    taskData.solution || '',
    directionsStr,
    taskData.weight || 3,
    watchersStr,
    checklistStr,
    createdAtVal,
    taskData.parentId || '',
    assignedByVal,
    collabDeptsStr
  ];

  // Đảm bảo tiêu đề các cột mở rộng ở hàng 1 (W=23, X=24, Y=25)
  try {
    if (taskSheet.getLastColumn() < 23 || !taskSheet.getRange(1, 23).getValue()) {
      taskSheet.getRange(1, 23).setValue('parent_id').setFontWeight('bold');
    }
    if (taskSheet.getLastColumn() < 24 || !taskSheet.getRange(1, 24).getValue()) {
      taskSheet.getRange(1, 24).setValue('assigned_by').setFontWeight('bold');
    }
    if (taskSheet.getLastColumn() < 25 || !taskSheet.getRange(1, 25).getValue()) {
      taskSheet.getRange(1, 25).setValue('collab_departments').setFontWeight('bold');
    }
  } catch(e) {}

  let logAction = '';
  let logDetails = '';
  const formatVNDate = function(dStr) {
    if (!dStr || String(dStr).trim() === '') return 'Không có hạn';
    const s = String(dStr).trim();
    if (s.includes('-')) {
      const p = s.split('-');
      if (p.length === 3) return p[0].length === 4 ? `${p[2]}/${p[1]}/${p[0]}` : `${p[0]}/${p[1]}/${p[2]}`;
    }
    return s;
  };

  if (targetRowIndex !== -1) {
    const changes = [];
    if (String(oldTask[1]) !== String(hostDeptTrim)) changes.push(`Phòng chủ trì: "${oldTask[1]}" -> "${hostDeptTrim}"`);
    if (String(oldTask[6]) !== String(taskData.title)) changes.push(`Nội dung: "${oldTask[6]}" -> "${taskData.title}"`);
    if (String(oldTask[7]) !== String(taskData.lead)) changes.push(`Chủ trì: [${oldTask[7]}] -> [${taskData.lead}]`);
    if (String(oldTask[12]) !== String(taskData.status)) changes.push(`Trạng thái: [${oldTask[12]}] -> [${taskData.status}]`);
    const oldCollabStr = String(oldTask[24] || '[]');
    if (oldCollabStr !== collabDeptsStr) changes.push(`Phòng phối hợp: ${cleanCollabDepts.length > 0 ? cleanCollabDepts.join(', ') : 'Không'}`);

    taskSheet.getRange(targetRowIndex, 1, 1, rowData.length).setValues([rowData]);
    logAction = 'Chỉnh sửa chi tiết nhiệm vụ';
    logDetails = changes.length > 0 ? changes.join(' | ') : 'Cập nhật lại thông tin nhiệm vụ';
  } else {
    taskSheet.appendRow(rowData);
    logAction = isDirectorate ? 'Ban Giám đốc giao nhiệm vụ mới' : 'Khởi tạo nhiệm vụ mới';
    logDetails = `Tạo mới: "${taskData.title}" (Phòng chủ trì: ${hostDeptTrim}, Chủ trì: ${taskData.lead}${cleanCollabDepts.length ? ', Phối hợp: ' + cleanCollabDepts.join(', ') : ''}, Hạn: ${formatVNDate(taskData.deadline)})`;
  }

  histSheet.appendRow([
    String(Date.now()),
    taskId,
    currentUser.name,
    currentUser.role,
    logAction,
    logDetails,
    nowStr,
    'Quản lý nhiệm vụ'
  ]);

  safeInvalidateCacheServer_();

  try {
    notifyTaskEmail_(Object.assign({}, taskData, { collabDepartments: cleanCollabDepts }), currentUser, logAction);
  } catch(e) {
    console.warn('Lỗi khi gửi email:', e);
  }

  return { success: true, taskId: taskId };
}

/**
 * Gửi email thông báo tự động khi thay đổi nhiệm vụ hoặc có chỉ đạo
 */
function notifyTaskEmail_(task, actor, actionTitle) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  if (!cfgSheet) return;

  const cfgRows = cfgSheet.getDataRange().getValues();
  const targetNames = [String(task.lead || '').trim().toLowerCase()];
  if (task.collab) {
    String(task.collab).split(',').forEach(c => targetNames.push(c.trim().toLowerCase()));
  }

  const collabDeptsLower = Array.isArray(task.collabDepartments)
    ? task.collabDepartments.map(d => String(d || '').trim().toLowerCase()).filter(Boolean)
    : [];

  const emails = [];
  for (let i = 1; i < cfgRows.length; i++) {
    const sName = String(cfgRows[i][1] || '').trim().toLowerCase();
    const sRole = String(cfgRows[i][2] || '').trim();
    const sDept = String(cfgRows[i][3] || '').trim().toLowerCase();
    const sEmail = String(cfgRows[i][18] || '').trim(); // Cột S (18)
    if (!sEmail || sName === String((actor && actor.name) || '').trim().toLowerCase()) continue;
    const isDirectTarget = targetNames.includes(sName);
    const isCollabDeptLeader = collabDeptsLower.length > 0 && collabDeptsLower.includes(sDept) && (sRole === 'Trưởng phòng' || sRole === 'Phó phòng' || sRole === 'Chánh Văn phòng');
    if ((isDirectTarget || isCollabDeptLeader) && !emails.includes(sEmail)) {
      emails.push(sEmail);
    }
  }

  if (emails.length > 0) {
    const formatDeadlineStr = function(dStr) {
      if (!dStr || String(dStr).trim() === '') return 'Không có hạn';
      const s = String(dStr).trim();
      if (s.includes('-')) {
        const p = s.split('-');
        if (p.length === 3) return p[0].length === 4 ? `${p[2]}/${p[1]}/${p[0]}` : `${p[0]}/${p[1]}/${p[2]}`;
      }
      return s;
    };
    const esc = escapeHtml_;
    const subject = `[Hệ Thống Nhiệm Vụ] ${String(actionTitle || '')}: ${String(task.title || '')}`.replace(/[\r\n]+/g, ' ').slice(0, 250);
    const htmlBody = `
      <div style="font-family: Arial, sans-serif; line-height: 1.6; color: #1e293b;">
        <h2 style="color: #4338ca;">Thông Báo Nhiệm Vụ & Tiến Độ</h2>
        <p><strong>Người thực hiện:</strong> ${esc(actor.name)} (${esc(actor.role)})</p>
        <p><strong>Nhiệm vụ:</strong> <span style="font-size: 15px; color: #0f172a; font-weight: bold;">${esc(task.title)}</span></p>
        <p><strong>Chủ trì:</strong> ${esc(task.lead)} | <strong>Hạn hoàn thành:</strong> ${esc(formatDeadlineStr(task.deadline))}</p>
        <p><strong>Trọng số KPI:</strong> ${esc(task.weight || 3)} ⭐ | <strong>Trạng thái:</strong> ${esc(task.status)}</p>
        <p><strong>Kết quả / Tiến độ:</strong> ${esc(task.result || 'Chưa có')}</p>
        ${task.issues ? `<p style="color: #b91c1c;"><strong>Khó khăn vướng mắc:</strong> ${esc(task.issues)}</p>` : ''}
        <hr style="border: 0; border-top: 1px solid #e2e8f0; margin: 15px 0;">
        <p style="font-size: 12px; color: #64748b;">Hệ thống gửi thông báo tự động từ Quản Lý Kế Hoạch & Tiến Độ Nhiệm Vụ.</p>
      </div>
    `;
    MailApp.sendEmail({
      to: emails.join(','),
      subject: subject,
      htmlBody: htmlBody
    });
  }
}

/**
 * 3. Thêm hoặc Chỉnh sửa ý kiến chỉ đạo
 */
function addOrUpdateDirection(token, taskId, directionId, directionText, _clientUser, directionDeadline) {
  const currentUser = requireUser_(token);
  directionText = String(directionText || '');
  const isAdmin = isAdminRoleServer_(currentUser);
  const isDirectorate = isDirectorateRoleServer_(currentUser);
  const isDeptLeadRole = isDeptLeadershipRoleServer_(currentUser);

  if (!isAdmin && !isDirectorate && !isDeptLeadRole) {
    throw new Error('Chỉ Ban Giám đốc, Lãnh đạo phòng chủ trì hoặc Quản trị viên mới có quyền ghi ý kiến chỉ đạo!');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  let histSheet = getHistorySheet_(ss);

  const taskRows = taskSheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  const cleanDeadline = String(directionDeadline || '').trim();
  
  for (let i = 1; i < taskRows.length; i++) {
    if (String(taskRows[i][0]) === String(taskId)) {
      if (!isAdmin && !isDirectorate && !isSameDeptServer_(currentUser.dept, taskRows[i][1])) {
        throw new Error('Trưởng phòng / Phó phòng chỉ được ghi ý kiến chỉ đạo trên nhiệm vụ do phòng mình chủ trì!');
      }

      let currentDirections = [];
      const rawDirections = taskRows[i][17];
      if (rawDirections && String(rawDirections).trim() !== '') {
        try {
          currentDirections = JSON.parse(rawDirections);
        } catch(e) {
          currentDirections = [];
        }
      }

      let isEdit = false;
      if (directionId) {
        const idx = currentDirections.findIndex(d => String(d.id) === String(directionId));
        if (idx !== -1) {
          if (!isAdmin && String(currentDirections[idx].author || '').trim().toLowerCase() !== String(currentUser.name || '').trim().toLowerCase()) {
            throw new Error('Chỉ Admin hoặc chính người ghi ý kiến chỉ đạo mới được phép sửa!');
          }
          currentDirections[idx].text = directionText.trim();
          currentDirections[idx].deadline = cleanDeadline;
          currentDirections[idx].timestamp = nowStr + ' (Đã sửa)';
          isEdit = true;
        }
      }

      if (!isEdit) {
        currentDirections.unshift({
          id: 'DIR_' + Date.now(),
          author: currentUser.name,
          role: currentUser.role,
          text: directionText.trim(),
          timestamp: nowStr,
          deadline: cleanDeadline,
          execStatus: 'Chưa phản hồi',
          responseText: '',
          responseBy: '',
          responseAt: '',
          verifiedBy: '',
          verifiedAt: ''
        });
      }

      taskSheet.getRange(i + 1, 18).setValue(JSON.stringify(currentDirections));

      histSheet.appendRow([
        String(Date.now()),
        String(taskId),
        currentUser.name,
        currentUser.role,
        isEdit ? 'Chỉnh sửa ý kiến chỉ đạo' : (isDirectorate ? 'Chỉ đạo của Ban Giám đốc' : 'Ý kiến chỉ đạo'),
        `Chỉ đạo: "${directionText.trim()}"${cleanDeadline ? ' (Hạn báo cáo: ' + cleanDeadline + ')' : ''}`,
        nowStr,
        'Quản lý nhiệm vụ'
      ]);

      safeInvalidateCacheServer_();

      try {
        const dummyTask = {
          title: taskRows[i][6],
          lead: taskRows[i][7],
          collab: taskRows[i][8],
          deadline: taskRows[i][9],
          weight: taskRows[i][18],
          status: taskRows[i][12],
          result: `CHỈ ĐẠO TỪ ${String(currentUser.role || 'LÃNH ĐẠO').toUpperCase()}: "${directionText.trim()}"`
        };
        notifyTaskEmail_(dummyTask, currentUser, isEdit ? 'Đã chỉnh sửa ý kiến chỉ đạo' : 'Ý kiến chỉ đạo mới từ Lãnh đạo');
      } catch(e) {}

      return { success: true, directionsList: filterDirectionsForUser_(currentDirections, getHostDeptFromRows_(taskRows, i), currentUser) };
    }
  }
  return { success: false, message: 'Không tìm thấy nhiệm vụ!' };
}

/**
 * 3.1. Phòng chủ trì báo cáo phản hồi thực hiện Ý kiến chỉ đạo / Ban Giám đốc xác nhận hoàn thành
 */
function respondToDirectionInSheet(token, taskId, directionId, payload, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const histSheet = getHistorySheet_(ss);
  const taskRows = taskSheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');

  const isAdmin = isAdminRoleServer_(currentUser);
  const isDirectorate = isDirectorateRoleServer_(currentUser);

  for (let i = 1; i < taskRows.length; i++) {
    if (String(taskRows[i][0]) === String(taskId)) {
      const hostDept = taskRows[i][1];
      const taskLead = String(taskRows[i][7] || '').trim().toLowerCase();
      const uName = String((currentUser && currentUser.name) || '').trim().toLowerCase();
      const isHostLeader = isDeptLeadershipRoleServer_(currentUser) && isSameDeptServer_(currentUser && currentUser.dept, hostDept);
      const isLead = uName !== '' && taskLead === uName;

      if (!isAdmin && !isDirectorate && !isHostLeader && !isLead) {
        throw new Error('Chỉ Phòng chủ trì (Trưởng/Phó phòng, Người chủ trì) hoặc Ban Giám đốc mới có quyền phản hồi/xác nhận thực hiện chỉ đạo!');
      }

      let currentDirections = [];
      const rawDirections = taskRows[i][17];
      if (rawDirections && String(rawDirections).trim() !== '') {
        try { currentDirections = JSON.parse(rawDirections); } catch(e) { currentDirections = []; }
      }

      const idx = currentDirections.findIndex(d => String(d.id) === String(directionId));
      if (idx === -1) return { success: false, message: 'Không tìm thấy ý kiến chỉ đạo cần cập nhật!' };

      const targetDir = currentDirections[idx];
      let actionLabel = 'Báo cáo thực hiện chỉ đạo';
      let logDet = '';

      if (payload && payload.verifyDone) {
        if (!isAdmin && !isDirectorate && String(targetDir.author || '').trim().toLowerCase() !== uName) {
          throw new Error('Chỉ Ban Giám đốc, Admin hoặc người ra chỉ đạo mới có quyền xác nhận hoàn thành chỉ đạo!');
        }
        targetDir.execStatus = 'Đã hoàn thành';
        targetDir.verifiedBy = currentUser.name;
        targetDir.verifiedAt = nowStr;
        actionLabel = 'Xác nhận hoàn thành chỉ đạo';
        logDet = `Xác nhận hoàn thành chỉ đạo: "${targetDir.text}"`;
      } else {
        const nextStatus = (payload && payload.execStatus) ? String(payload.execStatus).trim() : 'Đang thực hiện';
        const respText = (payload && payload.responseText !== undefined) ? String(payload.responseText).trim() : '';
        targetDir.execStatus = nextStatus;
        targetDir.responseText = respText;
        targetDir.responseBy = currentUser.name;
        targetDir.responseAt = nowStr;
        if (nextStatus !== 'Đã hoàn thành') {
          targetDir.verifiedBy = '';
          targetDir.verifiedAt = '';
        }
        logDet = `[${nextStatus}] Phản hồi chỉ đạo "${targetDir.text}": ${respText || '(Không kèm ghi chú)'}`;
      }

      taskSheet.getRange(i + 1, 18).setValue(JSON.stringify(currentDirections));

      histSheet.appendRow([
        String(Date.now()),
        String(taskId),
        currentUser.name,
        currentUser.role,
        actionLabel,
        logDet,
        nowStr,
        'Quản lý nhiệm vụ'
      ]);

      safeInvalidateCacheServer_();

      try {
        const notifyTarget = {
          title: taskRows[i][6],
          lead: targetDir.author || taskRows[i][7],
          collab: taskRows[i][7],
          deadline: taskRows[i][9],
          weight: taskRows[i][18],
          status: targetDir.execStatus,
          result: logDet
        };
        notifyTaskEmail_(notifyTarget, currentUser, actionLabel);
      } catch(e) {}

      return { success: true, directionsList: filterDirectionsForUser_(currentDirections, getHostDeptFromRows_(taskRows, i), currentUser) };
    }
  }
  return { success: false, message: 'Không tìm thấy nhiệm vụ!' };
}

/**
 * 3.2. Xóa Ý kiến chỉ đạo (Chỉ người tạo chỉ đạo hoặc Admin mới được phép xóa)
 */
function deleteDirectionFromSheet(token, taskId, directionId, _clientUser) {
  const currentUser = requireUser_(token);
  if (!currentUser || !currentUser.name) {
    throw new Error('Không xác định được tài khoản thực hiện xóa chỉ đạo!');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const histSheet = getHistorySheet_(ss);
  const taskRows = taskSheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  const isAdmin = isAdminRoleServer_(currentUser);
  const uNameLower = String(currentUser.name || '').trim().toLowerCase();

  for (let i = 1; i < taskRows.length; i++) {
    if (String(taskRows[i][0]) === String(taskId)) {
      let currentDirections = [];
      const rawDirections = taskRows[i][17];
      if (rawDirections && String(rawDirections).trim() !== '') {
        try { currentDirections = JSON.parse(rawDirections); } catch(e) { currentDirections = []; }
      }

      const idx = currentDirections.findIndex(d => String(d.id) === String(directionId));
      if (idx === -1) {
        return { success: false, message: 'Không tìm thấy ý kiến chỉ đạo cần xóa!' };
      }

      const targetDir = currentDirections[idx];
      const authorLower = String(targetDir.author || '').trim().toLowerCase();
      if (!isAdmin && authorLower !== uNameLower) {
        throw new Error('Chỉ người đã tạo ý kiến chỉ đạo này (hoặc Quản trị viên) mới có quyền xóa!');
      }

      currentDirections.splice(idx, 1);
      taskSheet.getRange(i + 1, 18).setValue(JSON.stringify(currentDirections));

      histSheet.appendRow([
        String(Date.now()),
        String(taskId),
        currentUser.name,
        currentUser.role,
        'Xóa ý kiến chỉ đạo',
        `Đã xóa chỉ đạo của ${targetDir.author || 'Lãnh đạo'}: "${targetDir.text || ''}"`,
        nowStr,
        'Quản lý nhiệm vụ'
      ]);

      SpreadsheetApp.flush();
      safeInvalidateCacheServer_();
      return { success: true, directionsList: filterDirectionsForUser_(currentDirections, getHostDeptFromRows_(taskRows, i), currentUser) };
    }
  }
  return { success: false, message: 'Không tìm thấy nhiệm vụ!' };
}

/**
 * 4. Bật / Tắt theo dõi nhiệm vụ
 */
function toggleWatchTaskInSheet(token, taskId, _clientUserId) {
  const currentUser = requireUser_(token);
  const userId = String(currentUser.id);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const rows = taskSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(taskId)) {
      let watchers = [];
      if (rows[i][19] && String(rows[i][19]).trim() !== '') {
        try { watchers = JSON.parse(rows[i][19]); } catch(e) {}
      }
      const idx = watchers.indexOf(String(userId));
      let isWatching = false;
      if (idx !== -1) {
        watchers.splice(idx, 1);
      } else {
        watchers.push(String(userId));
        isWatching = true;
      }
      taskSheet.getRange(i + 1, 20).setValue(JSON.stringify(watchers));
      return { success: true, isWatching: isWatching, watchers: watchers };
    }
  }
  return { success: false };
}

/**
 * 5. Cập nhật Checklist công việc con
 */
function updateChecklistInSheet(token, taskId, checklistItems, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const rows = taskSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(taskId)) {
      if (currentUser && !isAdminRoleServer_(currentUser) && !isSameDeptServer_(currentUser.dept, rows[i][1])) {
        throw new Error('Checklist thuộc nội bộ phòng chủ trì — bạn không có quyền cập nhật checklist của phòng khác!');
      }
      taskSheet.getRange(i + 1, 21).setValue(JSON.stringify(checklistItems || []));
      safeInvalidateCacheServer_();
      return { success: true };
    }
  }
  return { success: false };
}

/**
 * 6. Lưu / Cập nhật Hợp đồng (Hỗ trợ phân quyền Cán bộ quản lý HĐ)
 */
function saveContractToSheet(token, cData, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let contractSheet = getContractsSheet_(ss);

  const STANDARD_CONTRACT_HEADERS = [
    'id', 'contract_type_io', 'code', 'name', 'partner', 'form', 'category',
    'signed_date', 'duration_days', 'end_date', 'product', 'value',
    'extension_date', 'status', 'parent_contract_id', 'note', 'created_at', 'manager'
  ];
  if (contractSheet.getLastRow() === 0) {
    contractSheet.getRange(1, 1, 1, STANDARD_CONTRACT_HEADERS.length)
      .setValues([STANDARD_CONTRACT_HEADERS])
      .setFontWeight('bold')
      .setBackground('#e0e7ff');
  }

  const cRows = contractSheet.getDataRange().getValues();
  const cid = cData.id ? String(cData.id) : ('CTR_' + Date.now());
  const createdAt = cData.createdAt || Date.now();

  let targetRow = -1;
  let existingManager = '';
  if (cData.id) {
    for (let i = 1; i < cRows.length; i++) {
      if (String(cRows[i][0]) === String(cData.id)) {
        targetRow = i + 1;
        existingManager = String(cRows[i][17] || '').trim();
        break;
      }
    }
  }

  const uName = String((currentUser && currentUser.name) || '').trim().toLowerCase();
  const hasContractMenu = hasMenuServer_(currentUser, 'contracts');
  const isExistingManager = uName !== '' && existingManager.toLowerCase() === uName;
  const isLeaderRole = isAdminRoleServer_(currentUser) || isDirectorateRoleServer_(currentUser) || isDeptLeadershipRoleServer_(currentUser);
  const hasAccess = targetRow !== -1
    ? ((hasContractMenu || isExistingManager) && (isLeaderRole || isExistingManager))
    : (hasContractMenu || isAdminRoleServer_(currentUser));
  if (!hasAccess) {
    throw new Error(targetRow !== -1
      ? 'Chỉ Admin, Ban Giám đốc, Lãnh đạo phòng hoặc Cán bộ quản lý hợp đồng mới được sửa hợp đồng này!'
      : 'Bạn không có quyền tạo hợp đồng mới (cần được cấp phân hệ Hợp đồng)!');
  }

  const row = [
    cid,
    cData.contract_type_io || 'OUT',
    cData.code || '',
    cData.name || '',
    cData.partner || '',
    cData.form || 'Trọn gói',
    cData.category || 'Xây dựng phần mềm',
    cData.signed_date || '',
    cData.duration_days || 0,
    cData.end_date || '',
    cData.product || '',
    cData.value || 0,
    cData.extension_date || '',
    cData.status || 'Đang thực hiện',
    cData.parent_contract_id || '',
    cData.note || '',
    createdAt,
    cData.manager || currentUser.name || ''
  ];

  if (targetRow !== -1) {
    contractSheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
  } else {
    contractSheet.appendRow(row);
  }

  SpreadsheetApp.flush();
  try {
    if (typeof logSystemAction_ === 'function') {
      const act = targetRow !== -1 ? 'Chỉnh sửa hợp đồng' : 'Tạo hợp đồng mới';
      const det = `[${cData.code || cid}] ${cData.name || ''} (Đối tác: ${cData.partner || ''}, Giá trị: ${cleanNumberServer_(cData.value || 0)} đ)`;
      logSystemAction_('Hợp đồng & Hóa đơn', cid, act, det, currentUser);
    }
  } catch(e) {}

  return { success: true, contractId: cid };
}

/**
 * 7. Xóa hợp đồng
 */
function deleteContractFromSheet(token, cid, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cSheet = getContractsSheet_(ss);
  const rows = cSheet.getDataRange().getValues();
  const uName = String((currentUser && currentUser.name) || '').trim().toLowerCase();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(cid)) {
      const existingManager = String(rows[i][17] || '').trim().toLowerCase();
      const isManager = uName !== '' && existingManager === uName;
      const isLeaderRole = isAdminRoleServer_(currentUser) || isDirectorateRoleServer_(currentUser) || isDeptLeadershipRoleServer_(currentUser);
      const hasAccess = isManager || (isLeaderRole && hasMenuServer_(currentUser, 'contracts'));
      if (!hasAccess) {
        throw new Error('Chỉ Admin, Ban Giám đốc, Lãnh đạo phòng hoặc Cán bộ quản lý hợp đồng mới được xóa hợp đồng này!');
      }
      const delInfo = '[' + String(rows[i][2] || cid) + '] ' + String(rows[i][3] || '');
      cSheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      try { logSystemAction_('Hợp đồng & Hóa đơn', String(cid), 'Xóa hợp đồng', delInfo, currentUser); } catch(e) {}
      return { success: true };
    }
  }
  return { success: false };
}

/**
 * 7.0.1. Lưu / Cập nhật Hóa đơn & Kiểm soát điều kiện xuất hóa đơn đầu ra
 */
function saveInvoiceToSheet(token, invData, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const contractSheet = getContractsSheet_(ss);
  const invoiceSheet = getInvoicesSheet_(ss);

  const STANDARD_INVOICE_HEADERS = [
    'id', 'contract_id', 'contract_code', 'invoice_type_io', 'date',
    'symbol', 'invoice_no', 'vat_rate', 'pre_tax_amount', 'vat_amount',
    'total_amount', 'status', 'partner_name', 'note', 'created_at', 'created_by'
  ];
  if (invoiceSheet.getLastRow() === 0) {
    invoiceSheet.getRange(1, 1, 1, STANDARD_INVOICE_HEADERS.length)
      .setValues([STANDARD_INVOICE_HEADERS])
      .setFontWeight('bold')
      .setBackground('#fef3c7');
  }

  const cRows = contractSheet.getLastRow() > 1 ? contractSheet.getDataRange().getValues() : [];
  const iRows = invoiceSheet.getLastRow() > 0 ? invoiceSheet.getDataRange().getValues() : [];

  const contractId = String(invData.contract_id || '').trim();
  let linkedContract = null;
  const childInputContractIds = [];

  for (let i = 1; i < cRows.length; i++) {
    const rId = String(cRows[i][0] || '').trim();
    const rIo = String(cRows[i][1] || 'OUT').toUpperCase();
    const rCode = String(cRows[i][2] || '').trim();
    const rParent = String(cRows[i][14] || '').trim();
    const rManager = String(cRows[i][17] || '').trim();

    if (rId === contractId) {
      linkedContract = { id: rId, io: rIo, code: rCode, partner: String(cRows[i][4] || '').trim(), manager: rManager };
    }
    if (rIo === 'IN' && rParent && (rParent === contractId || (invData.contract_code && rParent === invData.contract_code))) {
      childInputContractIds.push(rId);
    }
  }

  // Kiểm tra phân quyền: Admin, Trưởng phòng, có menu Hợp đồng, hoặc là Cán bộ quản lý HĐ
  const uName = String((currentUser && currentUser.name) || '').trim().toLowerCase();
  const isContractManager = uName !== '' && linkedContract && String(linkedContract.manager || '').trim().toLowerCase() === uName;
  const isLeaderRole = isAdminRoleServer_(currentUser) || isDirectorateRoleServer_(currentUser) || isDeptLeadershipRoleServer_(currentUser);
  let existingInvCreator = null;
  let existingInvCreatorRaw = '';
  if (invData.id) {
    for (let i = 1; i < iRows.length; i++) {
      if (String(iRows[i][0]).trim() === String(invData.id).trim()) {
        existingInvCreatorRaw = String(iRows[i][15] || '').trim();
        existingInvCreator = existingInvCreatorRaw.toLowerCase();
        break;
      }
    }
  }
  const isNewInvoice = existingInvCreator === null;
  const isOwnInvoice = !isNewInvoice && uName !== '' && existingInvCreator === uName;
  const hasAccess = isContractManager ||
                    (hasMenuServer_(currentUser, 'contracts') && (isLeaderRole || isNewInvoice || isOwnInvoice));
  if (!hasAccess) {
    return { success: false, message: 'Bạn không có quyền quản lý hóa đơn của hợp đồng này!' };
  }

  const invIo = String(invData.invoice_type_io || 'OUT').toUpperCase() === 'IN' ? 'IN' : 'OUT';
  const status = String(invData.status || 'Chưa xuất').trim();
  const invId = invData.id ? String(invData.id).trim() : ('INV_' + Date.now());

  // KIỂM SOÁT NGHIỆP VỤ: Khi chuyển hóa đơn Đầu Ra sang "Đã xuất", bắt buộc phải có ít nhất 1 hóa đơn đầu vào
  if (invIo === 'OUT' && status === 'Đã xuất') {
    const validTargetIds = [contractId, ...childInputContractIds].filter(Boolean);
    let hasInputInvoice = false;

    for (let i = 1; i < iRows.length; i++) {
      const rowInvId = String(iRows[i][0] || '').trim();
      const rowCid = String(iRows[i][1] || '').trim();
      const rowCcode = String(iRows[i][2] || '').trim();
      const rowIo = String(iRows[i][3] || '').toUpperCase();

      if (rowInvId === invId) continue; // Bỏ qua chính nó nếu đang sửa
      if (rowIo === 'IN') {
        if (validTargetIds.includes(rowCid) || (linkedContract && linkedContract.code && rowCcode === linkedContract.code)) {
          hasInputInvoice = true;
          break;
        }
      }
    }

    if (!hasInputInvoice) {
      return {
        success: false,
        message: 'CHẶN XUẤT HÓA ĐƠN: Hợp đồng đầu ra "' + (linkedContract ? (linkedContract.code || linkedContract.id) : contractId) + '" chưa có ít nhất 01 hóa đơn đầu vào tương ứng! Vui lòng cập nhật hóa đơn đầu vào trước khi chuyển sang trạng thái "Đã xuất".'
      };
    }
  }

  let targetRow = -1;
  if (invData.id) {
    for (let i = 1; i < iRows.length; i++) {
      if (String(iRows[i][0]) === invId) {
        targetRow = i + 1;
        break;
      }
    }
  }

  const preTax = Number(invData.pre_tax_amount) || 0;
  const vatRate = Number(invData.vat_rate) || 0;
  const vatAmt = invData.vat_amount !== undefined && invData.vat_amount !== '' ? Number(invData.vat_amount) : Math.round(preTax * vatRate / 100);
  const totalAmt = invData.total_amount !== undefined && invData.total_amount !== '' ? Number(invData.total_amount) : (preTax + vatAmt);
  const createdAt = invData.createdAt || Date.now();
  const createdBy = isNewInvoice ? currentUser.name : (existingInvCreatorRaw || currentUser.name);

  const row = [
    invId,
    contractId,
    invData.contract_code || (linkedContract ? linkedContract.code : ''),
    invIo,
    invData.date || '',
    invData.symbol || '',
    invData.invoice_no || '',
    vatRate,
    preTax,
    vatAmt,
    totalAmt,
    status,
    invData.partner_name || (linkedContract ? linkedContract.partner : ''),
    invData.note || '',
    createdAt,
    createdBy
  ];

  if (targetRow !== -1) {
    invoiceSheet.getRange(targetRow, 1, 1, row.length).setValues([row]);
  } else {
    invoiceSheet.appendRow(row);
  }

  SpreadsheetApp.flush();
  return { success: true, invoiceId: invId };
}

/**
 * 7.0.2. Xóa Hóa đơn
 */
function deleteInvoiceFromSheet(token, invId, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invoiceSheet = getInvoicesSheet_(ss);
  const contractSheet = getContractsSheet_(ss);
  const iRows = invoiceSheet.getDataRange().getValues();
  const cRows = contractSheet.getLastRow() > 1 ? contractSheet.getDataRange().getValues() : [];

  const uName = String((currentUser && currentUser.name) || '').trim().toLowerCase();

  for (let i = 1; i < iRows.length; i++) {
    if (String(iRows[i][0]) === String(invId)) {
      const cId = String(iRows[i][1] || '').trim();
      const createdBy = String(iRows[i][15] || '').trim().toLowerCase();
      let isContractManager = false;
      for (let j = 1; j < cRows.length; j++) {
        if (String(cRows[j][0] || '').trim() === cId) {
          if (String(cRows[j][17] || '').trim().toLowerCase() === uName) {
            isContractManager = true;
          }
          break;
        }
      }

      const isLeaderRole = isAdminRoleServer_(currentUser) || isDirectorateRoleServer_(currentUser) || isDeptLeadershipRoleServer_(currentUser);
      const hasAccess = isContractManager ||
                        (hasMenuServer_(currentUser, 'contracts') && (isLeaderRole || (uName !== '' && createdBy === uName)));
      if (!hasAccess) {
        return { success: false, message: 'Bạn không có quyền xóa hóa đơn này!' };
      }

      invoiceSheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  return { success: false, message: 'Không tìm thấy hóa đơn cần xóa!' };
}

/**
 * 7.1. Cập nhật Đơn vị ký kết (Đối tác) trực tiếp từ Module Hợp đồng
 */
function saveContractPartnersInSheet(token, partnersList) {
  const currentUser = requireUser_(token);
  // Danh mục đơn vị ký kết được cập nhật ngay trong phân hệ Hợp đồng: cần quyền phân hệ Hợp đồng (Admin luôn được)
  requireMenu_(currentUser, 'contracts', 'Quản lý Hợp đồng');
  if (!Array.isArray(partnersList)) partnersList = [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  if (!cfgSheet) throw new Error('Không tìm thấy bảng cấu hình!');

  const maxRow = Math.max(cfgSheet.getLastRow(), 2);
  cfgSheet.getRange(2, 17, maxRow, 1).clearContent();

  if (partnersList && partnersList.length > 0) {
    const cpArr = partnersList.map(p => [typeof p === 'object' && p ? (p.name || p) : String(p).trim()]).filter(r => r[0] !== '');
    if (cpArr.length > 0) {
      cfgSheet.getRange(2, 17, cpArr.length, 1).setValues(cpArr);
    }
  }

  // Đồng bộ sang sheet Partners nếu sheet này tồn tại
  let partnerSheet = ss.getSheetByName('Partners');
  if (partnerSheet) {
    const pMax = Math.max(partnerSheet.getLastRow(), 2);
    partnerSheet.getRange(2, 1, pMax, 5).clearContent();
    if (partnersList && partnersList.length > 0) {
      const pArr = partnersList.map((p, idx) => {
        const pName = typeof p === 'object' && p ? (p.name || p) : String(p).trim();
        return [idx + 1, pName, '', '', ''];
      });
      partnerSheet.getRange(2, 1, pArr.length, 5).setValues(pArr);
    }
  }

  SpreadsheetApp.flush();
  return { success: true, partners: partnersList };
}


/**
 * 9. Các hàm đồng bộ hệ thống khác
 */
function updateReadNotificationsInSheet(token, _clientUserId, readNotifsList) {
  const currentUser = requireUser_(token);
  const userId = String(currentUser.id);
  if (!Array.isArray(readNotifsList)) readNotifsList = [];
  readNotifsList = readNotifsList.map(String).slice(-500);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  if (!cfgSheet) return { success: false };

  const rows = cfgSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(userId)) {
      cfgSheet.getRange(i + 1, 9).setValue(JSON.stringify(readNotifsList || []));
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  return { success: false };
}

function updateUserThemeInSheet(token, _clientUserId, themeKey) {
  const currentUser = requireUser_(token);
  const userId = String(currentUser.id);
  themeKey = String(themeKey || 'indigo').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 30) || 'indigo';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = getConfigSheet_(ss);
  if (!cfgSheet) return { success: false };

  const rows = cfgSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(userId)) {
      cfgSheet.getRange(i + 1, 8).setValue(themeKey);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  return { success: false };
}

function saveConfigToSheet(token, configData, _clientUser) {
  const currentUser = requireUser_(token);
  if (currentUser.role !== 'Admin') {
    throw new Error('Chỉ Admin mới có quyền cập nhật cấu hình hệ thống!');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let cfgSheet = getConfigSheet_(ss);

  // Giữ lại mật khẩu đang lưu của từng nhân sự (trình duyệt không bao giờ nhận/gửi lại mật khẩu cũ)
  const existingPasswords = {};
  if (cfgSheet.getLastRow() > 1) {
    cfgSheet.getDataRange().getValues().slice(1).forEach(function(r) {
      if (r[0] !== '' && r[0] !== null && r[0] !== undefined) existingPasswords[String(r[0])] = (r[5] !== undefined && r[5] !== null) ? r[5] : '';
    });
  }
  const resolvePasswordCell = function(s) {
    const typed = String(s.password === undefined || s.password === null ? '' : s.password).trim();
    if (typed) return encodePasswordForStorage_(typed);
    if (Object.prototype.hasOwnProperty.call(existingPasswords, String(s.id))) return existingPasswords[String(s.id)];
    return encodePasswordForStorage_('123');
  };

  cfgSheet.clear();

  // Tiêu đề các cột chuẩn
  cfgSheet.getRange('A1:I1').setValues([['staff_id', 'staff_name', 'staff_role', 'staff_dept', 'staff_username', 'staff_password', 'staff_status', 'staff_theme', 'staff_read_notifs']]).setFontWeight('bold').setBackground('#e0e7ff');
  cfgSheet.getRange('K1').setValue('department_name').setFontWeight('bold').setBackground('#ccfbf1');
  cfgSheet.getRange('M1').setValue('role_name').setFontWeight('bold').setBackground('#fef3c7');
  cfgSheet.getRange('O1').setValue('work_type_name').setFontWeight('bold').setBackground('#f3e8ff');
  cfgSheet.getRange('Q1').setValue('contract_partners').setFontWeight('bold').setBackground('#e0f2fe');
  cfgSheet.getRange('S1').setValue('staff_email').setFontWeight('bold').setBackground('#fef9c3');
  cfgSheet.getRange('U1').setValue('staff_menus').setFontWeight('bold').setBackground('#f1f5f9');
  cfgSheet.getRange('W1').setValue('contract_forms').setFontWeight('bold').setBackground('#f0fdf4');
  cfgSheet.getRange('Y1').setValue('contract_types').setFontWeight('bold').setBackground('#fdf2f8');
  cfgSheet.getRange('AA1').setValue('staff_managed_depts').setFontWeight('bold').setBackground('#ede9fe');
  cfgSheet.getRange('AC1').setValue('staff_view_all_center').setFontWeight('bold').setBackground('#e0f2fe');

  if (configData.staff && configData.staff.length > 0) {
    const normDeptFn = (typeof normalizeDepartmentNameServer_ === 'function') ? normalizeDepartmentNameServer_ : (v => String(v || '').trim());
    const staffArr = configData.staff.map(s => [
      s.id,
      s.name,
      s.role,
      normDeptFn(s.dept || ''),
      s.username,
      resolvePasswordCell(s),
      s.status || 'Active',
      s.theme || 'indigo',
      JSON.stringify(s.readNotifs || [])
    ]);
    cfgSheet.getRange(2, 6, staffArr.length, 1).setNumberFormat('@');
    cfgSheet.getRange(2, 1, staffArr.length, 9).setValues(staffArr);

    // Ghi email và menu ở cột S (19) và U (21)
    const emailArr = configData.staff.map(s => [s.email || '']);
    cfgSheet.getRange(2, 19, emailArr.length, 1).setValues(emailArr);

    const menuArr = configData.staff.map(s => [JSON.stringify(Array.isArray(s.allowedMenus) ? s.allowedMenus : ['work', 'personal', 'stats', 'enrollment'])]);
    cfgSheet.getRange(2, 21, menuArr.length, 1).setValues(menuArr);

    // Ghi phòng phụ trách (AA=27) và quyền theo dõi toàn Trung tâm (AC=29)
    const managedArr = configData.staff.map(s => [JSON.stringify(Array.isArray(s.managedDepts) ? s.managedDepts : [])]);
    cfgSheet.getRange(2, 27, managedArr.length, 1).setValues(managedArr);

    const viewAllArr = configData.staff.map(s => {
      const rTrim = String(s.role || '').trim();
      const dNorm = normDeptFn(s.dept || '').toLowerCase();
      const isCoreCenter = ['Admin', 'Giám đốc', 'Phó Giám đốc', 'Chánh Văn phòng'].includes(rTrim) || (rTrim === 'Trưởng phòng' && dNorm === 'phòng hành chính');
      return [(isCoreCenter || s.viewAllCenter === true) ? 'TRUE' : 'FALSE'];
    });
    cfgSheet.getRange(2, 29, viewAllArr.length, 1).setValues(viewAllArr);
  }

  if (configData.departments && configData.departments.length > 0) {
    const normDeptFn = (typeof normalizeDepartmentNameServer_ === 'function') ? normalizeDepartmentNameServer_ : (v => String(v || '').trim());
    const uniqueDepts = Array.from(new Set(configData.departments.map(d => normDeptFn(typeof d === 'object' && d ? (d.name || '') : String(d))).filter(Boolean)));
    const deptArr = uniqueDepts.map(name => [name]);
    if (deptArr.length > 0) cfgSheet.getRange(2, 11, deptArr.length, 1).setValues(deptArr);
  }

  if (configData.roles && configData.roles.length > 0) {
    const roleArr = configData.roles.map(r => [typeof r === 'object' && r ? (r.name || r) : String(r)]);
    cfgSheet.getRange(2, 13, roleArr.length, 1).setValues(roleArr);
  }

  if (configData.workTypes && configData.workTypes.length > 0) {
    const wtArr = configData.workTypes.map(w => [typeof w === 'object' && w ? (w.name || w) : String(w)]);
    cfgSheet.getRange(2, 15, wtArr.length, 1).setValues(wtArr);
  }

  if (configData.contractPartners && configData.contractPartners.length > 0) {
    const cpArr = configData.contractPartners.map(p => [typeof p === 'object' && p ? (p.name || p) : String(p)]);
    cfgSheet.getRange(2, 17, cpArr.length, 1).setValues(cpArr);
  }

  if (configData.contractForms && configData.contractForms.length > 0) {
    const cfArr = configData.contractForms.map(f => [typeof f === 'object' && f ? (f.name || f) : String(f)]);
    cfgSheet.getRange(2, 23, cfArr.length, 1).setValues(cfArr);
  }

  if (configData.contractTypes && configData.contractTypes.length > 0) {
    const ctArr = configData.contractTypes.map(t => [typeof t === 'object' && t ? (t.name || t) : String(t)]);
    cfgSheet.getRange(2, 25, ctArr.length, 1).setValues(ctArr);
  }

  SpreadsheetApp.flush();
  safeInvalidateCacheServer_();
  return { success: true };
}

function importTasksBatch(token, tasksList, _clientUser) {
  const currentUser = requireUser_(token);
  if (!isAdminRoleServer_(currentUser) && !isDirectorateRoleServer_(currentUser) && !isDeptLeadershipRoleServer_(currentUser)) {
    throw new Error('Chỉ Admin, Ban Giám đốc hoặc Trưởng/Phó phòng mới có quyền nhập dữ liệu từ Excel!');
  }
  if (!tasksList || tasksList.length === 0) return { success: false, message: 'Danh sách rỗng' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  let histSheet = getHistorySheet_(ss);

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  const rows = [];
  const logs = [];

  const normDeptFn = (typeof normalizeDepartmentNameServer_ === 'function') ? normalizeDepartmentNameServer_ : (v => String(v || '').trim());

  // Đảm bảo tiêu đề các cột mở rộng ở hàng 1 (W=23, X=24, Y=25)
  try {
    if (taskSheet.getLastColumn() < 23 || !taskSheet.getRange(1, 23).getValue()) taskSheet.getRange(1, 23).setValue('parent_id').setFontWeight('bold');
    if (taskSheet.getLastColumn() < 24 || !taskSheet.getRange(1, 24).getValue()) taskSheet.getRange(1, 24).setValue('assigned_by').setFontWeight('bold');
    if (taskSheet.getLastColumn() < 25 || !taskSheet.getRange(1, 25).getValue()) taskSheet.getRange(1, 25).setValue('collab_departments').setFontWeight('bold');
  } catch(e) {}

  tasksList.forEach((t, idx) => {
    const taskId = String(Date.now() + idx);
    const hostDept = normDeptFn(t.department || '');
    const cleanCollabDepts = Array.from(new Set(
      (Array.isArray(t.collabDepartments) ? t.collabDepartments : [])
        .map(d => normDeptFn(d))
        .filter(d => d && d.toLowerCase() !== hostDept.toLowerCase())
    ));
    rows.push([
      taskId,
      hostDept,
      t.workType || 'Theo kế hoạch',
      t.year || 2026,
      t.month || 10,
      t.week || 40,
      t.title || '',
      t.lead || currentUser.name,
      t.collab || '',
      t.deadline || '',
      t.actualDate || '',
      t.priority || 'Trung bình',
      t.status || 'Đang thực hiện',
      t.result || '',
      t.product || '',
      t.issues || '',
      t.solution || '',
      '[]',
      t.weight || 3,
      '[]',
      '[]',
      Date.now() + idx,
      t.parentId || '',
      t.assignedBy || currentUser.name || '',
      JSON.stringify(cleanCollabDepts)
    ]);

    logs.push([
      String(Date.now() + idx),
      taskId,
      currentUser.name,
      currentUser.role,
      'Nhập từ file Excel',
      `Import nhiệm vụ: "${t.title}" (${hostDept})`,
      nowStr,
      'Quản lý nhiệm vụ'
    ]);
  });

  if (rows.length > 0) {
    taskSheet.getRange(taskSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    histSheet.getRange(histSheet.getLastRow() + 1, 1, logs.length, logs[0].length).setValues(logs);
  }

  safeInvalidateCacheServer_();
  return { success: true, count: rows.length };
}

/**
 * Lưu hàng loạt dữ liệu mẫu đủ các phòng ban lên Google Sheets (Chỉ Admin)
 */
function generateSampleTasksInSheet(token, tasksList, _clientUser, replaceOldSamples) {
  const currentUser = requireUser_(token);
  if (!isAdminRoleServer_(currentUser)) {
    throw new Error('Chỉ Admin mới có quyền tạo dữ liệu mẫu trên hệ thống!');
  }
  if (!tasksList || !Array.isArray(tasksList) || tasksList.length === 0) {
    return { success: false, message: 'Danh sách dữ liệu mẫu rỗng!' };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const histSheet = getHistorySheet_(ss);
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  const normDeptFn = (typeof normalizeDepartmentNameServer_ === 'function') ? normalizeDepartmentNameServer_ : (v => String(v || '').trim());

  // Nếu bật thay mới dữ liệu mẫu: xóa sạch các bản ghi SAMPLE_ cũ trước (giữ nguyên 100% nhiệm vụ thật)
  if (replaceOldSamples !== false && taskSheet.getLastRow() > 1) {
    const existingIds = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 1).getValues();
    for (let i = existingIds.length - 1; i >= 0; i--) {
      if (String(existingIds[i][0] || '').indexOf('SAMPLE_') === 0) {
        taskSheet.deleteRow(i + 2);
      }
    }
  }

  try {
    if (taskSheet.getLastColumn() < 23 || !taskSheet.getRange(1, 23).getValue()) taskSheet.getRange(1, 23).setValue('parent_id').setFontWeight('bold');
    if (taskSheet.getLastColumn() < 24 || !taskSheet.getRange(1, 24).getValue()) taskSheet.getRange(1, 24).setValue('assigned_by').setFontWeight('bold');
    if (taskSheet.getLastColumn() < 25 || !taskSheet.getRange(1, 25).getValue()) taskSheet.getRange(1, 25).setValue('collab_departments').setFontWeight('bold');
  } catch(e) {}

  const rows = tasksList.map((t, idx) => {
    const hostDept = normDeptFn(t.department || '');
    const cleanCollabDepts = Array.from(new Set(
      (Array.isArray(t.collabDepartments) ? t.collabDepartments : [])
        .map(d => normDeptFn(d))
        .filter(d => d && d.toLowerCase() !== hostDept.toLowerCase())
    ));
    return [
      String(t.id || ('SAMPLE_' + (Date.now() + idx))),
      hostDept,
      t.workType || 'Theo kế hoạch',
      t.year || 2026,
      t.month || 12,
      t.week || 49,
      t.title || '',
      t.lead || '',
      t.collab || '',
      t.deadline || '',
      t.actualDate || '',
      t.priority || 'Trung bình',
      t.status || 'Đang thực hiện',
      t.result || '',
      t.product || '',
      t.issues || '',
      t.solution || '',
      JSON.stringify(Array.isArray(t.directionsList) ? t.directionsList : []),
      t.weight || 3,
      JSON.stringify(Array.isArray(t.watchers) ? t.watchers : []),
      JSON.stringify(Array.isArray(t.checklist) ? t.checklist : []),
      t.createdAt || (Date.now() + idx),
      t.parentId || '',
      t.assignedBy || '',
      JSON.stringify(cleanCollabDepts)
    ];
  });

  if (rows.length > 0) {
    taskSheet.getRange(taskSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    histSheet.appendRow([
      String(Date.now()),
      'SAMPLE_BATCH',
      currentUser.name,
      currentUser.role,
      'Khởi tạo dữ liệu mẫu đa phòng ban',
      `Đã tạo ${rows.length} nhiệm vụ mẫu đầy đủ các phòng ban lên Google Sheets`,
      nowStr,
      'Quản lý nhiệm vụ'
    ]);
  }
  SpreadsheetApp.flush();
  safeInvalidateCacheServer_();
  return { success: true, count: rows.length };
}

/**
 * Xóa dữ liệu mẫu (mode='sample' chỉ xóa bản ghi SAMPLE_, mode='all' xóa toàn bộ nhiệm vụ để chạy thật) - Chỉ Admin
 */
function clearSampleTasksInSheet(token, _clientUser, mode) {
  const currentUser = requireUser_(token);
  if (!isAdminRoleServer_(currentUser)) {
    throw new Error('Chỉ Admin mới có quyền xóa dữ liệu mẫu!');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const lastRow = taskSheet.getLastRow();
  if (lastRow <= 1) return { success: true, deletedCount: 0 };

  let deletedCount = 0;
  if (mode === 'all') {
    deletedCount = lastRow - 1;
    taskSheet.deleteRows(2, deletedCount);
  } else {
    const vals = taskSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').indexOf('SAMPLE_') === 0) {
        taskSheet.deleteRow(i + 2);
        deletedCount++;
      }
    }
  }
  SpreadsheetApp.flush();
  safeInvalidateCacheServer_();
  return { success: true, deletedCount: deletedCount };
}

function deleteTaskFromSheet(token, taskId, _clientUser) {
  const currentUser = requireUser_(token);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taskSheet = getTasksSheet_(ss);
  const taskRows = taskSheet.getDataRange().getValues();

  for (let i = 1; i < taskRows.length; i++) {
    if (String(taskRows[i][0]) === String(taskId)) {
      const task = taskRows[i];
      const isLead = String(task[7] || '').trim().toLowerCase() === String((currentUser && currentUser.name) || '').trim().toLowerCase();
      const isAdmin = isAdminRoleServer_(currentUser);
      const isDirectorate = isDirectorateRoleServer_(currentUser);
      const isHostMember = isSameDeptServer_(currentUser && currentUser.dept, task[1]);
      const isDeptLead = isDeptLeadershipRoleServer_(currentUser) && isHostMember;
      const isSubtask = String(task[22] || '').trim() !== '';

      const canDelete = isSubtask
        ? (isAdmin || (isHostMember && (isDeptLead || isLead)))
        : (isAdmin || isDirectorate || isDeptLead || isLead);

      if (!canDelete) {
        throw new Error('Bạn không có quyền xóa nhiệm vụ này!');
      }

      // Xóa cả các nhiệm vụ Cấp 2 trực thuộc (từ dưới lên để không lệch chỉ số dòng)
      for (let j = taskRows.length - 1; j >= 1; j--) {
        if (String(taskRows[j][0]) === String(taskId) || String(taskRows[j][22] || '').trim() === String(taskId)) {
          taskSheet.deleteRow(j + 1);
        }
      }
      safeInvalidateCacheServer_();
      return { success: true };
    }
  }
  return { success: false, message: 'Không tìm thấy dòng nhiệm vụ' };
}

/**
 * ========================================================
 * MODULE QUẢN LÝ HỢP ĐỒNG TUYỂN SINH
 * ========================================================
 */

/**
 * Lưu hoặc cập nhật một hợp đồng trường tuyển sinh
 */
