/**
 * Finance Report Tracking System - Google Apps Script Backend
 * เชื่อมต่อ Google Spreadsheet ฐานข้อมูลรายงานงบการเงิน
 */

const SPREADSHEET_ID = '1BFzdwv5j7nRqvnzjFUHZpxScs2hZz80ZrBRYkipLBdM';

// ชื่อชีทที่ใช้ในระบบ
const SHEETS = {
  DEPARTMENTS: 'ส่วนงาน',
  AUDITORS: 'ผู้ตรวจสอบ',
  TRACKING: 'Tracking',
  EDIT: 'Edit',
  CONFIG: 'Config',
  SYSTEM_LOG: 'SystemLog',
  OFFICE: 'Office',
  HOLIDAY: 'Holiday',
  BUDGET: 'Budget',
  EXPENSE: 'Expense',
  VAT: 'VAT',
  ACCOUNT_3D: 'รหัส 3 มิติ',
  COURSE: 'Course',
  COURSEDETAIL: 'CourseDetail',
  HRREC: 'HRRec',
  TRAINING: 'Training'
};

/**
 * ดึง Spreadsheet Object
 */
function getSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Web App Entry Point (doGet)
 * รองรับทั้งการแสดงผลเว็บ HTML (HtmlService) และการเรียก API ผ่าน JSON (CORS/REST)
 */
function doGet(e) {
  e = e || {};
  const params = e.parameter || {};
  const action = params.action;

  // ถ้าเป็นการเรียก API ขอข้อมูลแบบ JSON
  if (action) {
    try {
      const result = handleApiRequest(action, params);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: err.toString()
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // ถ้าเปิดหน้าเว็บโดยตรง
  const template = HtmlService.createTemplateFromFile('Index');
  template.email = Session.getActiveUser().getEmail() || '';
  
  return template.evaluate()
    .setTitle('ระบบติดตามงานตรวจสอบงบการเงิน - Finance Report Tracking')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Web App Entry Point (doPost)
 * รองรับการบันทึกข้อมูลผ่าน HTTP POST (REST API)
 */
function doPost(e) {
  try {
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      try {
        payload = JSON.parse(e.postData.contents);
      } catch (pErr) {
        payload = e.parameter || {};
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    // ถอดรหัสกรณีส่งแบบ Form Parameter
    if (typeof payload.postData === 'string') {
      try {
        const parsedPost = JSON.parse(payload.postData);
        if (parsedPost && typeof parsedPost === 'object') payload = parsedPost;
      } catch (e) {}
    }
    if (typeof payload.trackingData === 'string') {
      try { payload.trackingData = JSON.parse(payload.trackingData); } catch (e) {}
    }
    if (typeof payload.officeData === 'string') {
      try { payload.officeData = JSON.parse(payload.officeData); } catch (e) {}
    }
    if (typeof payload.editData === 'string') {
      try { payload.editData = JSON.parse(payload.editData); } catch (e) {}
    }
    if (typeof payload.configs === 'string') {
      try { payload.configs = JSON.parse(payload.configs); } catch (e) {}
    }
    if (typeof payload.expenseData === 'string') {
      try { payload.expenseData = JSON.parse(payload.expenseData); } catch (e) {}
    }
    if (typeof payload.trainingData === 'string') {
      try { payload.trainingData = JSON.parse(payload.trainingData); } catch (e) {}
    }
    if (typeof payload.courseData === 'string') {
      try { payload.courseData = JSON.parse(payload.courseData); } catch (e) {}
    }
    if (typeof payload.courseDetailData === 'string') {
      try { payload.courseDetailData = JSON.parse(payload.courseDetailData); } catch (e) {}
    }
    if (typeof payload.hrData === 'string') {
      try { payload.hrData = JSON.parse(payload.hrData); } catch (e) {}
    }
    if (typeof payload.account3dData === 'string') {
      try { payload.account3dData = JSON.parse(payload.account3dData); } catch (e) {}
    }
    if (typeof payload.orderData === 'string') {
      try { payload.orderData = JSON.parse(payload.orderData); } catch (e) {}
    }
    
    const action = payload.action;
    const result = handleApiRequest(action, payload);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Helper function สำหรับ Include ไฟล์ HTML ย่อยใน Apps Script (เช่น CSS, JS)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * API Router
 */
function handleApiRequest(action, data) {
  switch (action) {
    case 'getInitialData':
      return getInitialData(data.email);
    case 'getUserProfile':
      return getUserProfile(data.email);
    case 'getTrackingList':
      return getTrackingList(data.filters, data.email);
    case 'getTrackingDetail':
      return getTrackingDetail(data.trackingId, data.email);
    case 'saveTracking':
      return saveTracking(data.trackingData, data.email);
    case 'saveEditRound':
      return saveEditRound(data.editData, data.email);
    case 'approveByDean':
      return approveByDean(data.trackingId, data.approveDate, data.email);
    case 'completeAndSubmit':
      return completeAndSubmit(data.trackingId, data.email);
    case 'cancelCompletion':
      return cancelCompletion(data.trackingId, data.reason, data.email);
    case 'changeAuditor':
      return changeDepartmentAuditor(data.deptCode, data.newAuditor, data.startDate, data.email);
    case 'updateConfig':
      return updateConfig(data.key, data.value, data.email, data.description);
    case 'updateConfigs':
      return updateConfigs(data.configs, data.email);
    case 'saveOfficeAttendance':
      return saveOfficeAttendance(data.officeData, data.email);
    case 'getOfficeAttendance':
      return getOfficeAttendance(data.date, data.email);
    case 'getSystemLogs':
      return getSystemLogs(data.limit, data.email);
    case 'repairAllSheetDates':
      return repairAllSheetDates();
    case 'saveExpense':
      return saveExpense(data.expenseData, data.email);
    case 'deleteExpense':
      return deleteExpense(data.expenseData, data.email);
    case 'saveAccount3D':
      return saveAccount3D(data.account3dData, data.email);
    case 'deleteAccount3D':
      return deleteAccount3D(data.account3dData, data.email);
    case 'saveAccount3DOrder':
      return saveAccount3DOrder(data.orderData, data.email);
    case 'saveCourse':
      return saveCourse(data.courseData, data.email);
    case 'deleteCourse':
      return deleteCourse(data.courseData, data.email);
    case 'saveCourseDetail':
      return saveCourseDetail(data.courseDetailData, data.email);
    case 'deleteCourseDetail':
      return deleteCourseDetail(data.courseDetailData, data.email);
    case 'saveHRRec':
      return saveHRRec(data.hrData, data.email);
    case 'deleteHRRec':
      return deleteHRRec(data.hrData, data.email);
    case 'saveTraining':
      return saveTraining(data.trainingData, data.email);
    case 'deleteTraining':
      return deleteTraining(data.trainingData, data.email);
    default:
      throw new Error('ไม่พบ Action ที่ระบุ: ' + action);
  }
}

/* =========================================================================
 * 1. ระบบยืนยันตัวตนและการตรวจสอบสิทธิ์ (Authentication & RBAC)
 * ========================================================================= */

/**
 * ค้นหาข้อมูลผู้ใช้งานจาก Email
 */
function getUserProfile(email) {
  email = (email || Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.AUDITORS);
  if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.AUDITORS);

  const data = sheet.getDataRange().getValues();
  // Headers: A:รหัส, B:ชื่อ-สกุล, C:ชื่อเล่น, D:ตำแหน่ง, E:กลุ่มงาน, F:Role, G:e-mail, H:สถานะ
  let foundUser = null;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowEmail = (row[6] || '').toString().trim().toLowerCase();
    if (email && rowEmail === email) {
      foundUser = {
        code: row[0],
        name: row[1],
        nickname: row[2],
        position: row[3],
        group: row[4],
        role: row[5],
        email: row[6],
        status: row[7]
      };
      break;
    }
  }

  // หากไม่พบ email ตรงเป๊ะ ให้ส่งข้อมูลเบื้องต้นเพื่อแจ้งเตือน
  if (!foundUser) {
    return {
      authenticated: false,
      email: email,
      role: 'Guest',
      message: 'อีเมลนี้ (' + (email || 'ไม่ระบุ') + ') ยังไม่ได้รับสิทธิ์เข้าใช้งาน กรุณาติดต่อผู้ดูแลระบบ (Admin)'
    };
  }

  foundUser.authenticated = true;
  return foundUser;
}

/**
 * ตรวจสอบสิทธิ์ที่จำเป็น (Enforce Permission)
 */
function assertPermission(email, allowedRoles) {
  const profile = getUserProfile(email);
  if (!profile.authenticated) {
    throw new Error('ไม่ได้รับอนุญาต: บัญชีผู้ใช้นี้ไม่มีสิทธิ์เข้าถึงระบบ');
  }
  if (profile.status && profile.status.toLowerCase() !== 'active' && profile.status !== 'ใช้งาน') {
    throw new Error('บัญชีผู้ใช้งานนี้ถูกระงับการใช้งาน');
  }
  if (allowedRoles && allowedRoles.length > 0) {
    const hasRole = allowedRoles.some(r => r.toLowerCase() === profile.role.toLowerCase());
    if (!hasRole) {
      throw new Error('ท่านไม่มีสิทธิ์ดำเนินการในส่วนนี้ (ต้องการสิทธิ์: ' + allowedRoles.join(', ') + ')');
    }
  }
  return profile;
}

/* =========================================================================
 * 2. การดึงข้อมูลเริ่มต้นและ Dashboard (Data Aggregation)
 * ========================================================================= */

/**
 * ดึงข้อมูลตั้งค่าทั้งหมด (Config)
 */
function getConfigMap() {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.CONFIG);
  const configs = {
    KPI_DAYS: 20
  };
  if (!sheet) return configs;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const key = (data[i][0] || '').toString().trim();
    const val = data[i][1];
    if (key) {
      configs[key] = val;
    }
  }
  return configs;
}

/**
 * ดึงข้อมูลเริ่มต้นทั้งหมด (Departments, Auditors, Config, UserProfile)
 */
function getInitialData(email) {
  const profile = getUserProfile(email);
  const ss = getSpreadsheet();
  
  // 1. ส่วนงาน
  const deptSheet = ss.getSheetByName(SHEETS.DEPARTMENTS);
  const deptData = deptSheet ? deptSheet.getDataRange().getValues() : [];
  const departments = [];
  for (let i = 1; i < deptData.length; i++) {
    const r = deptData[i];
    if (r[0]) {
      departments.push({
        code: r[0],
        name: r[1],
        auditor: r[2],
        startDate: formatDateDisplay(r[3]),
        cycle: r[4] || 'รายเดือน',
        status: r[5] || 'ใช้งาน'
      });
    }
  }

  // 2. ผู้ตรวจสอบ
  const audSheet = ss.getSheetByName(SHEETS.AUDITORS);
  const audData = audSheet ? audSheet.getDataRange().getValues() : [];
  const auditors = [];
  for (let i = 1; i < audData.length; i++) {
    const r = audData[i];
    if (r[0]) {
      auditors.push({
        code: r[0],
        name: r[1],
        nickname: r[2],
        position: r[3],
        group: r[4],
        role: r[5],
        email: r[6],
        status: r[7]
      });
    }
  }

  // 3. Config
  const configs = getConfigMap();

  return {
    success: true,
    user: profile,
    departments: departments,
    auditors: auditors,
    configs: configs
  };
}

/* =========================================================================
 * 3. ข้อมูลงานตรวจสอบ (Tracking CRUD & Workflow)
 * ========================================================================= */

/**
 * ดึงรายการงานตรวจสอบ พร้อมคำนวณ KPI และสถานะตามเงื่อนไข
 */
function getTrackingList(filters, email) {
  filters = filters || {};
  const profile = getUserProfile(email);
  const ss = getSpreadsheet();
  const trackSheet = ss.getSheetByName(SHEETS.TRACKING);
  const editSheet = ss.getSheetByName(SHEETS.EDIT);
  const configs = getConfigMap();
  const kpiStandardDays = parseInt(configs.KPI_DAYS, 10) || 20;

  if (!trackSheet) return { success: true, data: [] };

  const trackData = trackSheet.getDataRange().getValues();
  if (trackData.length <= 1) return { success: true, data: [] };

  // อ่านข้อมูลการแก้ไขทั้งหมดเพื่อ Map รวดเร็ว
  const editMap = {};
  if (editSheet && editSheet.getLastRow() > 1) {
    const editData = editSheet.getDataRange().getValues();
    // A:รหัสรายการแก้ไข, B:รหัสงานตรวจสอบ, C:ครั้งที่แก้ไข, D:ส่งกลับแก้ไข, E:แก้ไขส่งกลับผอ., F:จำนวนวันที่ใช้, G:หมายเหตุ, H:รหัสผู้บันทึก, I:วันเวลาบันทึก, J:สถานะ
    for (let i = 1; i < editData.length; i++) {
      const r = editData[i];
      const tid = (r[1] || '').toString().trim();
      if (!tid) continue;
      if (!editMap[tid]) {
        editMap[tid] = {
          rounds: [],
          totalDays: 0,
          pendingEdit: false,
          count: 0
        };
      }
      const days = parseFloat(r[5]) || 0;
      const isPending = (r[9] === 'รอแก้ไข' || (!r[4] && r[3]));
      editMap[tid].count++;
      editMap[tid].totalDays += days;
      if (isPending) editMap[tid].pendingEdit = true;
      editMap[tid].rounds.push({
        editId: r[0],
        round: r[2],
        dateReturned: formatDateDisplay(r[3]),
        dateResubmitted: formatDateDisplay(r[4]),
        daysUsed: days,
        note: r[6],
        recorder: r[7],
        recordedAt: formatDateDisplay(r[8]),
        status: r[9] || (isPending ? 'รอแก้ไข' : 'ส่งคืนแล้ว')
      });
    }
  }

  // อ่านผู้ตรวจสอบเพื่อ map กับกลุ่มงาน
  const audSheet = ss.getSheetByName(SHEETS.AUDITORS);
  const audData = audSheet ? audSheet.getDataRange().getValues() : [];
  const auditorGroupMap = {};
  for (let i = 1; i < audData.length; i++) {
    const name = (audData[i][1] || '').toString().trim();
    const grp = (audData[i][4] || '').toString().trim();
    if (name) auditorGroupMap[name] = grp;
  }

  const result = [];
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  for (let i = 1; i < trackData.length; i++) {
    const row = trackData[i];
    const trackingId = (row[0] || '').toString().trim();
    if (!trackingId) continue;

    const cycle = row[1];
    const period = row[2];
    const fiscalYear = row[3];
    const department = row[4];
    const auditor = row[5];
    const dateReceivedFromDept = row[6];
    const dateAuditorReceived = row[7];
    const dateSubmittedToLeader = row[8];
    const dateSubmittedToDean = row[9];
    const dateSubmittedToPresident = row[10];
    const dateDeanApproved = row[11];
    const periodKey = row[12];

    const auditorGroup = auditorGroupMap[auditor] || '';

    // การกรองสิทธิ์ระดับ Backend
    if (profile.role === 'User') {
      // User เห็นเฉพาะงานที่ตนเองรับผิดชอบ หรืออยู่ในกลุ่มงานตนเอง
      const isOwner = (auditor === profile.name || auditor === profile.code);
      const isSameGroup = (auditorGroup && auditorGroup === profile.group);
      if (!isOwner && !isSameGroup) {
        continue;
      }
    } else if (profile.role === 'Leader') {
      // Leader เห็นเฉพาะงานของกลุ่มงานตนเอง
      if (auditorGroup && auditorGroup !== profile.group) {
        continue;
      }
    }

    // ตัวกรองจาก Frontend
    if (filters.fiscalYear && filters.fiscalYear.toString() !== fiscalYear.toString()) continue;
    if (filters.cycle && filters.cycle !== cycle) continue;
    if (filters.group && auditorGroup !== filters.group) continue;
    if (filters.auditor && auditor !== filters.auditor) continue;
    if (filters.department && department !== filters.department) continue;

    // คำนวณ KPI 20 วัน
    let kpiDays = null;
    let kpiStatus = 'ยังไม่เริ่มนับ'; // ยังไม่ได้รับงบ
    let dueDate = null;
    let daysRemaining = null;

    const dtAudRec = parseDateObj(dateAuditorReceived);
    if (dtAudRec) {
      dtAudRec.setHours(0, 0, 0, 0);

      dueDate = new Date(dtAudRec.getTime() + (kpiStandardDays * 24 * 60 * 60 * 1000));

      const dtDean = parseDateObj(dateSubmittedToDean);
      if (dtDean) {
        dtDean.setHours(0, 0, 0, 0);
        kpiDays = Math.round((dtDean.getTime() - dtAudRec.getTime()) / (24 * 60 * 60 * 1000));
        kpiStatus = kpiDays <= kpiStandardDays ? 'ทันกำหนด' : 'เกินกำหนด';
      } else {
        // ยังไม่ได้เสนอ ผอ. คำนวณจากปัจจุบัน
        const daysPassed = Math.round((today.getTime() - dtAudRec.getTime()) / (24 * 60 * 60 * 1000));
        daysRemaining = Math.round((dueDate.getTime() - today.getTime()) / (24 * 60 * 60 * 1000));
        if (daysRemaining < 0) {
          kpiStatus = 'เกินกำหนด';
        } else if (daysRemaining <= 5) {
          kpiStatus = 'ใกล้ครบกำหนด';
        } else {
          kpiStatus = 'อยู่ระหว่างตรวจสอบ';
        }
        kpiDays = daysPassed;
      }
    }

    // คำนวณสถานะงานแบบ Dynamic
    const editInfo = editMap[trackingId] || { count: 0, totalDays: 0, pendingEdit: false, rounds: [] };
    let status = 'รอส่วนงานส่งงบ';

    if (parseDateObj(dateSubmittedToPresident)) {
      status = 'เสนออธิการบดีแล้ว';
    } else if (parseDateObj(dateDeanApproved)) {
      status = 'ผู้อำนวยการเห็นชอบแล้ว';
    } else if (editInfo.pendingEdit) {
      status = 'ผู้อำนวยการส่งกลับแก้ไข';
    } else if (parseDateObj(dateSubmittedToDean)) {
      status = 'เสนอผู้อำนวยการแล้ว';
    } else if (parseDateObj(dateSubmittedToLeader)) {
      status = 'เสนอหัวหน้ากลุ่มงานแล้ว';
    } else if (parseDateObj(dateAuditorReceived)) {
      status = 'ผู้ตรวจสอบกำลังตรวจสอบ';
    } else if (parseDateObj(dateReceivedFromDept)) {
      status = 'ได้รับงบแล้ว รอสารบรรณส่งมอบ';
    }

    if (filters.status && filters.status !== status) continue;

    result.push({
      rowIndex: i + 1,
      trackingId: trackingId,
      cycle: cycle,
      period: period,
      fiscalYear: fiscalYear,
      department: department,
      auditor: auditor,
      auditorGroup: auditorGroup,
      dateReceivedFromDept: formatDateDisplay(dateReceivedFromDept),
      dateAuditorReceived: formatDateDisplay(dateAuditorReceived),
      dateSubmittedToLeader: formatDateDisplay(dateSubmittedToLeader),
      dateSubmittedToDean: formatDateDisplay(dateSubmittedToDean),
      dateSubmittedToPresident: formatDateDisplay(dateSubmittedToPresident),
      dateDeanApproved: formatDateDisplay(dateDeanApproved),
      periodKey: periodKey,
      kpiDays: kpiDays,
      kpiStandardDays: kpiStandardDays,
      kpiStatus: kpiStatus,
      dueDate: formatDateDisplay(dueDate),
      daysRemaining: daysRemaining,
      status: status,
      editCount: editInfo.count,
      editTotalDays: editInfo.totalDays,
      hasPendingEdit: editInfo.pendingEdit
    });
  }

  return {
    success: true,
    data: result,
    userRole: profile.role,
    userGroup: profile.group
  };
}

/**
 * บันทึก/แก้ไขข้อมูลงานตรวจสอบ
 */
function saveTracking(item, email) {
  const profile = assertPermission(email, ['User', 'Leader', 'Dean', 'Admin']);
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.TRACKING);
  if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.TRACKING);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;
    let oldDataStr = '';

    // หากมี trackingId ให้หาแถวเดิม หรือค้นหาจาก ส่วนงาน + งวด + ปีงบประมาณ
    if (item.trackingId) {
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] && data[i][0].toString().trim() === item.trackingId.trim()) {
          rowIndex = i + 1;
          oldDataStr = JSON.stringify(data[i]);
          break;
        }
      }
    }
    if (rowIndex === -1 && item.department && item.period && item.fiscalYear) {
      for (let i = 1; i < data.length; i++) {
        if (data[i][4] && data[i][4].toString().trim() === item.department.trim() &&
            data[i][2] && data[i][2].toString().trim() === item.period.trim() &&
            data[i][3] && data[i][3].toString().trim() === item.fiscalYear.toString().trim()) {
          rowIndex = i + 1;
          item.trackingId = data[i][0];
          oldDataStr = JSON.stringify(data[i]);
          break;
        }
      }
    }

    // ปรับคอลัมน์วันที่ (G-L) ให้เป็น Plain Text (@) ป้องกัน Google Sheets สลับวัน/เดือนหรือเปลี่ยนปี พ.ศ.
    ensurePlainTextDateColumns(sheet, [7, 8, 9, 10, 11, 12]);

    // สร้าง ID อัตโนมัติถ้าเป็นรายการใหม่
    const fy = item.fiscalYear || '2570';
    if (rowIndex === -1) {
      const newId = generateTrackingId(data, fy);
      item.trackingId = newId;

      const newRow = [
        item.trackingId,
        item.cycle || 'รายเดือน',
        item.period || '',
        item.fiscalYear || fy,
        item.department || '',
        item.auditor || '',
        normalizeDateBE(item.dateReceivedFromDept),
        normalizeDateBE(item.dateAuditorReceived),
        normalizeDateBE(item.dateSubmittedToLeader),
        normalizeDateBE(item.dateSubmittedToDean),
        normalizeDateBE(item.dateSubmittedToPresident),
        normalizeDateBE(item.dateDeanApproved),
        item.periodKey || (fy + '-' + item.period)
      ];

      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 7, 1, 6).setNumberFormat('@');
      sheet.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);

      logAction(
        profile.email,
        'สร้างงานตรวจสอบใหม่',
        item.trackingId,
        '-',
        JSON.stringify(newRow),
        'เพิ่มงวดงาน ' + item.period + ' ส่วนงาน ' + item.department
      );

      return { success: true, trackingId: item.trackingId, isNew: true };
    } else {
      // อัปเดตแถวเดิม
      const rowValues = [
        item.trackingId,
        item.cycle || data[rowIndex - 1][1],
        item.period || data[rowIndex - 1][2],
        item.fiscalYear || data[rowIndex - 1][3],
        item.department || data[rowIndex - 1][4],
        item.auditor || data[rowIndex - 1][5],
        normalizeDateBE(item.dateReceivedFromDept),
        normalizeDateBE(item.dateAuditorReceived),
        normalizeDateBE(item.dateSubmittedToLeader),
        normalizeDateBE(item.dateSubmittedToDean),
        normalizeDateBE(item.dateSubmittedToPresident),
        normalizeDateBE(item.dateDeanApproved),
        item.periodKey || data[rowIndex - 1][12]
      ];

      sheet.getRange(rowIndex, 7, 1, 6).setNumberFormat('@');
      sheet.getRange(rowIndex, 1, 1, rowValues.length).setValues([rowValues]);

      logAction(
        profile.email,
        'แก้ไขข้อมูลงานตรวจสอบ',
        item.trackingId,
        oldDataStr,
        JSON.stringify(rowValues),
        'อัปเดตวันที่ดำเนินงาน'
      );

      return { success: true, trackingId: item.trackingId, isNew: false };
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * สร้าง Tracking ID ใหม่ ไม่ซ้ำกัน เช่น FR-2570-001
 */
function generateTrackingId(existingData, fiscalYear) {
  let maxNum = 0;
  const prefix = 'FR-' + fiscalYear + '-';

  for (let i = 1; i < existingData.length; i++) {
    const id = (existingData[i][0] || '').toString().trim();
    if (id.startsWith(prefix)) {
      const numPart = parseInt(id.replace(prefix, ''), 10);
      if (!isNaN(numPart) && numPart > maxNum) {
        maxNum = numPart;
      }
    }
  }

  const nextNum = maxNum + 1;
  const padded = ('000' + nextNum).slice(-3);
  return prefix + padded;
}

/* =========================================================================
 * 4. ระบบประวัติการส่งกลับแก้ไข (Edit History & Tracking)
 * ========================================================================= */

/**
 * บันทึกรอบการส่งกลับแก้ไข (Edit Round)
 */
function saveEditRound(editData, email) {
  const profile = assertPermission(email, ['Dean', 'Admin', 'Leader', 'User']);
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.EDIT);
  if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.EDIT);

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    ensurePlainTextDateColumns(sheet, [4, 5]);
    const data = sheet.getDataRange().getValues();
    let tid = (editData.trackingId || '').toString().trim();

    // ตรวจสอบ trackingId กับชีท Tracking (กรณีสร้าง Tracking ใหม่และ frontend ยังไม่รู้เลข FR-XXXX-XXX)
    if (editData.department && editData.period && editData.fiscalYear) {
      const trackSheet = ss.getSheetByName(SHEETS.TRACKING);
      if (trackSheet && trackSheet.getLastRow() > 1) {
        const tData = trackSheet.getDataRange().getValues();
        const exactMatch = tid ? tData.some((r, idx) => idx > 0 && (r[0] || '').toString().trim() === tid) : false;
        if (!exactMatch) {
          for (let j = 1; j < tData.length; j++) {
            if ((tData[j][4] || '').toString().trim() === editData.department.trim() &&
                (tData[j][2] || '').toString().trim() === editData.period.trim() &&
                (tData[j][3] || '').toString().trim() === editData.fiscalYear.toString().trim()) {
              tid = (tData[j][0] || '').toString().trim();
              break;
            }
          }
        }
      }
    }
    if (!tid) throw new Error('ไม่พบรหัสงานตรวจสอบ (trackingId)');

    // หาจำนวนรอบเดิมของ trackingId นี้
    let maxRound = 0;
    let editRowIndex = -1;
    const reqRound = parseInt(editData.round, 10);

    for (let i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().trim() === tid) {
        const rnd = parseInt(data[i][2], 10);
        if (!isNaN(rnd) && rnd > maxRound) maxRound = rnd;
        if (editData.editId && data[i][0] && data[i][0].toString().trim() === editData.editId.trim()) {
          editRowIndex = i + 1;
        } else if (editRowIndex === -1 && !isNaN(reqRound) && rnd === reqRound) {
          editRowIndex = i + 1;
        }
      }
    }

    // คำนวณจำนวนวัน
    let days = '';
    const dateReturned = normalizeDateBE(editData.dateReturned);
    const dateResubmitted = normalizeDateBE(editData.dateResubmitted);

    if (dateReturned && dateResubmitted) {
      const dtRet = parseDateObj(dateReturned);
      const dtRes = parseDateObj(dateResubmitted);
      if (dtRet && dtRes) {
        days = Math.max(0, Math.round((dtRes.getTime() - dtRet.getTime()) / (24 * 60 * 60 * 1000)));
      }
    }

    const status = (dateResubmitted && dateResubmitted !== '') ? 'ส่งคืนแล้ว' : 'รอแก้ไข';

    if (editRowIndex === -1) {
      // สร้างรอบใหม่
      const nextRound = !isNaN(reqRound) && reqRound > maxRound ? reqRound : maxRound + 1;
      const editId = 'ED-' + tid.replace('FR-', '') + '-' + ('0' + nextRound).slice(-2);
      const nowStr = new Date();

      const newRow = [
        editId,
        tid,
        nextRound,
        dateReturned,
        dateResubmitted,
        days,
        editData.note || '',
        profile.code || profile.name,
        nowStr,
        status
      ];

      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 4, 1, 2).setNumberFormat('@');
      sheet.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);

      logAction(
        profile.email,
        'ส่งกลับแก้ไขรายงาน',
        tid,
        '-',
        JSON.stringify(newRow),
        'รอบที่ ' + nextRound + ' หมายเหตุ: ' + (editData.note || '-')
      );

      return { success: true, editId: editId, round: nextRound, trackingId: tid };
    } else {
      // อัปเดตข้อมูลรอบเดิม (เช่น ผู้ตรวจสอบบันทึกวันที่ส่งคืน)
      const oldRow = data[editRowIndex - 1];
      const updatedRow = [
        oldRow[0],
        oldRow[1],
        oldRow[2],
        dateReturned || normalizeDateBE(oldRow[3]),
        dateResubmitted,
        days !== '' ? days : oldRow[5],
        editData.note !== undefined ? editData.note : oldRow[6],
        profile.code || profile.name,
        new Date(),
        status
      ];

      sheet.getRange(editRowIndex, 4, 1, 2).setNumberFormat('@');
      sheet.getRange(editRowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);

      logAction(
        profile.email,
        'อัปเดตผลการส่งคืนแก้ไข',
        tid,
        JSON.stringify(oldRow),
        JSON.stringify(updatedRow),
        'แก้ไขส่งคืนรอบที่ ' + oldRow[2]
      );

      return { success: true, editId: oldRow[0], round: oldRow[2], trackingId: tid };
    }
  } finally {
    lock.releaseLock();
  }
}

/* =========================================================================
 * 5. การพิจารณาของผู้อำนวยการ และการเสนออธิการบดี (Dean Actions)
 * ========================================================================= */

/**
 * ผู้อำนวยการเห็นชอบรายงานฉบับสมบูรณ์ (บันทึกลงคอลัมน์ L)
 */
function approveByDean(trackingId, approveDate, email) {
  const profile = assertPermission(email, ['Dean', 'Admin']);
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.TRACKING);
  if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.TRACKING);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === trackingId.trim()) {
        const appDateVal = approveDate ? normalizeDateBE(approveDate) : normalizeDateBE(new Date());
        ensurePlainTextDateColumns(sheet, [7, 8, 9, 10, 11, 12]);
        sheet.getRange(i + 1, 12).setNumberFormat('@').setValue(appDateVal); // Col L

        logAction(
          profile.email,
          'ผู้อำนวยการเห็นชอบรายงาน',
          trackingId,
          data[i][11] ? formatDateDisplay(data[i][11]) : '-',
          formatDateDisplay(appDateVal),
          'ผอ. ให้ความเห็นชอบรายงานฉบับสมบูรณ์'
        );

        return { success: true, dateDeanApproved: formatDateDisplay(appDateVal) };
      }
    }
    throw new Error('ไม่พบรหัสงานตรวจสอบ: ' + trackingId);
  } finally {
    lock.releaseLock();
  }
}

/**
 * เสร็จสิ้นและเสนออธิการบดี (บันทึก Col K อัตโนมัติ)
 */
function completeAndSubmit(trackingId, email) {
  const profile = assertPermission(email, ['Dean', 'Admin']);
  const ss = getSpreadsheet();
  const trackSheet = ss.getSheetByName(SHEETS.TRACKING);
  const editSheet = ss.getSheetByName(SHEETS.EDIT);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    // 1. ตรวจสอบเงื่อนไขใน Tracking
    const trackData = trackSheet.getDataRange().getValues();
    let rowIndex = -1;
    let trackRow = null;

    for (let i = 1; i < trackData.length; i++) {
      if (trackData[i][0] && trackData[i][0].toString().trim() === trackingId.trim()) {
        rowIndex = i + 1;
        trackRow = trackData[i];
        break;
      }
    }

    if (rowIndex === -1) throw new Error('ไม่พบรหัสงาน ' + trackingId);

    // เงื่อนไข 1: ต้องมีวันที่ ผอ. เห็นชอบรายงาน (Col L)
    if (!trackRow[11] || trackRow[11] === '') {
      throw new Error('ไม่สามารถเสนออธิการบดีได้: รายงานนี้ยังไม่ได้รับการเห็นชอบรายงานฉบับสมบูรณ์จากผู้อำนวยการ');
    }

    // เงื่อนไข 2: ยังไม่ถูกเสนออธิการบดี (Col K ว่าง)
    if (trackRow[10] && trackRow[10] !== '') {
      throw new Error('รายงานนี้ได้ถูกเสนออธิการบดีไปแล้วเมื่อวันที่ ' + formatDateDisplay(trackRow[10]));
    }

    // เงื่อนไข 3: ต้องไม่มีการส่งกลับแก้ไขที่ยังค้างอยู่
    if (editSheet && editSheet.getLastRow() > 1) {
      const editData = editSheet.getDataRange().getValues();
      for (let j = 1; j < editData.length; j++) {
        if (editData[j][1] && editData[j][1].toString().trim() === trackingId.trim()) {
          if (editData[j][9] === 'รอแก้ไข' || (!editData[j][4] && editData[j][3])) {
            throw new Error('ไม่สามารถเสนออธิการบดีได้: ยังมีรายการแก้ไขรอบที่ ' + editData[j][2] + ' ที่อยู่ระหว่างแก้ไข');
          }
        }
      }
    }

    const todayDate = normalizeDateBE(new Date());
    ensurePlainTextDateColumns(trackSheet, [7, 8, 9, 10, 11, 12]);
    trackSheet.getRange(rowIndex, 11).setNumberFormat('@').setValue(todayDate); // Col K

    logAction(
      profile.email,
      'เสร็จสิ้นและเสนออธิการบดี',
      trackingId,
      '-',
      formatDateDisplay(todayDate),
      'บันทึกวันที่เสนออธิการบดีเรียบร้อย'
    );

    return {
      success: true,
      submittedDate: formatDateDisplay(todayDate)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ยกเลิกการเสร็จสิ้น (Cancel Completion)
 */
function cancelCompletion(trackingId, reason, email) {
  const profile = assertPermission(email, ['Dean', 'Admin']);
  if (!reason || reason.trim() === '') {
    throw new Error('กรุณาระบุเหตุผลในการยกเลิกการเสนออธิการบดี');
  }

  const ss = getSpreadsheet();
  const trackSheet = ss.getSheetByName(SHEETS.TRACKING);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const data = trackSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === trackingId.trim()) {
        const oldVal = data[i][10];
        trackSheet.getRange(i + 1, 11).setValue(''); // เคลียร์ Col K

        logAction(
          profile.email,
          'ยกเลิกการเสนออธิการบดี',
          trackingId,
          formatDateDisplay(oldVal),
          'ยกเลิกสถานะ',
          reason
        );

        return { success: true };
      }
    }
    throw new Error('ไม่พบรหัสงาน: ' + trackingId);
  } finally {
    lock.releaseLock();
  }
}

/* =========================================================================
 * 6. การจัดการส่วนงานและเปลี่ยนตัวผู้ตรวจสอบ (Department Management)
 * ========================================================================= */

/**
 * เปลี่ยนผู้ตรวจสอบที่รับผิดชอบส่วนงาน
 * ตามโจทย์: หากมีการเปลี่ยนผู้ตรวจสอบใหม่ ให้กรอกเปลี่ยนชื่อกับวันที่เริ่ม แล้วสถานะของผู้เดิมให้เปลี่ยนเป็น ยกเลิก
 */
function changeDepartmentAuditor(deptCode, newAuditor, startDate, email) {
  const profile = assertPermission(email, ['Admin', 'Leader']);
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.DEPARTMENTS);
  if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.DEPARTMENTS);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const data = sheet.getDataRange().getValues();
    let found = false;

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === deptCode.trim() && data[i][5] === 'ใช้งาน') {
        const oldAuditor = data[i][2];
        const deptName = data[i][1];
        const cycle = data[i][4];

        // เปลี่ยนแถวเดิมเป็น 'ยกเลิก'
        sheet.getRange(i + 1, 6).setValue('ยกเลิก');

        // เพิ่มแถวใหม่สถานะ 'ใช้งาน'
        const newRow = [
          deptCode,
          deptName,
          newAuditor,
          parseDateInput(startDate) || new Date(),
          cycle,
          'ใช้งาน'
        ];
        sheet.appendRow(newRow);

        logAction(
          profile.email,
          'เปลี่ยนผู้รับผิดชอบส่วนงาน',
          deptCode,
          oldAuditor,
          newAuditor,
          'เปลี่ยนผู้รับผิดชอบ ' + deptName + ' เริ่ม ' + startDate
        );

        found = true;
        break;
      }
    }

    if (!found) throw new Error('ไม่พบส่วนงานที่ใช้งานอยู่: ' + deptCode);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

/* =========================================================================
 * 7. การตั้งค่าระบบ และ SystemLog (Config & Audit Log)
 * ========================================================================= */

/**
 * อัปเดตค่า Config (Admin เท่านั้น)
 */
function updateConfig(key, value, email, description) {
  const profile = assertPermission(email, ['Admin']);
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.CONFIG);
  if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.CONFIG);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const data = sheet.getDataRange().getValues();
    let updated = false;

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === key.trim()) {
        const oldVal = data[i][1];
        sheet.getRange(i + 1, 2).setValue(value);
        sheet.getRange(i + 1, 4).setValue(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') + ' โดย ' + profile.name);

        logAction(
          profile.email,
          'แก้ไขการตั้งค่าระบบ',
          key,
          oldVal.toString(),
          value.toString(),
          'ปรับปรุงค่า ' + key
        );

        updated = true;
        break;
      }
    }

    if (!updated) {
      const descText = description || (key === 'ALERT_DAYS' ? 'จำนวนวันแจ้งเตือนก่อนครบกำหนด' : 'การตั้งค่าระบบ');
      sheet.appendRow([key, value, descText, Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') + ' โดย ' + profile.name]);
      logAction(profile.email, 'เพิ่มการตั้งค่าระบบ', key, '-', value.toString(), 'สร้าง Key ใหม่');
    }

    return { success: true, key: key, value: value };
  } finally {
    lock.releaseLock();
  }
}

/**
 * อัปเดตค่า Config หลายรายการพร้อมกัน (Admin เท่านั้น)
 */
function updateConfigs(configs, email) {
  const profile = assertPermission(email, ['Admin']);
  if (!configs || typeof configs !== 'object') throw new Error('ไม่พบข้อมูล Config');

  const results = [];
  if (configs.KPI_DAYS !== undefined) {
    results.push(updateConfig('KPI_DAYS', configs.KPI_DAYS, profile.email, 'เกณฑ์มาตรฐานระยะเวลาตรวจงบการเงิน (วัน)'));
  }
  if (configs.ALERT_DAYS !== undefined) {
    results.push(updateConfig('ALERT_DAYS', configs.ALERT_DAYS, profile.email, 'ระยะเวลาแจ้งเตือนเมื่อยังไม่เสนอ ผอ. (วัน)'));
  }
  return { success: true, updated: results };
}

/**
 * บันทึก SystemLog
 */
function logAction(userEmail, action, trackingId, oldVal, newVal, reason) {
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.SYSTEM_LOG);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.SYSTEM_LOG);
      sheet.appendRow(['Log ID', 'วันและเวลา', 'ผู้ใช้งาน', 'การกระทำ', 'รหัสงานตรวจสอบ', 'ข้อมูลเดิม', 'ข้อมูลใหม่', 'เหตุผลประกอบ']);
    }

    const logId = 'LOG-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
    const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm:ss');

    sheet.appendRow([
      logId,
      now,
      userEmail || 'System',
      action || '',
      trackingId || '',
      typeof oldVal === 'object' ? JSON.stringify(oldVal) : (oldVal || ''),
      typeof newVal === 'object' ? JSON.stringify(newVal) : (newVal || ''),
      reason || ''
    ]);
  } catch (err) {
    Logger.log('Error writing log: ' + err.toString());
  }
}

/**
 * ดึง SystemLogs ล่าสุด
 */
function getSystemLogs(limit, email) {
  assertPermission(email, ['Dean', 'Admin']);
  limit = limit || 50;
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.SYSTEM_LOG);
  if (!sheet) return { success: true, logs: [] };

  const data = sheet.getDataRange().getValues();
  const logs = [];
  const start = Math.max(1, data.length - limit);

  for (let i = data.length - 1; i >= start; i--) {
    const r = data[i];
    if (r[0]) {
      logs.push({
        id: r[0],
        timestamp: r[1],
        user: r[2],
        action: r[3],
        trackingId: r[4],
        oldValue: r[5],
        newValue: r[6],
        reason: r[7]
      });
    }
  }

  return { success: true, logs: logs };
}

/* =========================================================================
 * 8. Date Helpers & Formatter (รองรับ พ.ศ. DD/MM/YYYY สมบูรณ์แบบ)
 * ========================================================================= */

/**
 * แปลง Date object หรือ Display String ที่เพี้ยนจาก Locale (เช่น US MM/DD/YYYY หรือปี 3112) ให้เป็นสตริง "DD/MM/YYYY" (พ.ศ.)
 */
function repairSingleDateCell(rawVal, displayVal) {
  if (rawVal === null || rawVal === undefined || rawVal === '') return '';

  if (rawVal instanceof Date) {
    if (isNaN(rawVal.getTime())) return displayVal ? displayVal.toString().trim() : '';
    let y = rawVal.getFullYear();
    let m = rawVal.getMonth() + 1;
    let d = rawVal.getDate();

    // กรณีปีเกิน 3000 (เช่น 2569 + 543 = 3112) -> getMonth/getDate ถูกต้องอยู่แล้ว แค่ลบ 543
    if (y > 3000) {
      y -= 543;
      return ('0' + d).slice(-2) + '/' + ('0' + m).slice(-2) + '/' + y;
    }

    // กรณีปี พ.ศ. (2400-3000) ที่ Google Sheets (Locale US) แปลงสตริงเป็น Date (เช่น 09/11/2569 -> Sep 11 2569)
    if (y >= 2400 && y <= 3000 && displayVal) {
      const disp = displayVal.toString().trim();
      const slashMatch = disp.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (slashMatch) {
        return ('0' + parseInt(slashMatch[1], 10)).slice(-2) + '/' +
               ('0' + parseInt(slashMatch[2], 10)).slice(-2) + '/' +
               slashMatch[3];
      }
      return ('0' + d).slice(-2) + '/' + ('0' + m).slice(-2) + '/' + y;
    }

    // กรณีปี ค.ศ. ปกติ (1950-2399) -> แปลงเป็น พ.ศ.
    if (y >= 1950 && y < 2400) {
      y += 543;
      return ('0' + d).slice(-2) + '/' + ('0' + m).slice(-2) + '/' + y;
    }

    // กรณีข้อมูลทดสอบเก่ามากที่ปีเพี้ยน (< 1950 เช่น 1908) ให้คงเป็นสตริง DD/MM/YYYY
    return ('0' + d).slice(-2) + '/' + ('0' + m).slice(-2) + '/' + y;
  }

  return normalizeDateBE(rawVal);
}

/**
 * บังคับให้คอลัมน์วันที่ทั้งหมดเป็น Plain Text (@) และซ่อมแซมเซลล์ที่เป็น Date Object อัตโนมัติ
 * ป้องกัน Google Sheets สลับวัน/เดือน (US Locale) หรือทำให้ GVIZ คืนค่า null เมื่อประเภทข้อมูลปนกัน
 */
function ensurePlainTextDateColumns(sheet, colIndices) {
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const numRows = sheet.getLastRow() - 1;
  let repairedCount = 0;

  colIndices.forEach(function(colIdx) {
    const range = sheet.getRange(2, colIdx, numRows, 1);
    const values = range.getValues();
    const displayValues = range.getDisplayValues();
    const formats = range.getNumberFormats();
    let needsUpdate = false;

    for (let i = 0; i < values.length; i++) {
      const rawVal = values[i][0];
      if (formats[i][0] !== '@') needsUpdate = true;
      if (rawVal === '' || rawVal === null || rawVal === undefined) continue;

      if (rawVal instanceof Date) {
        values[i][0] = repairSingleDateCell(rawVal, displayValues[i][0]);
        needsUpdate = true;
        repairedCount++;
      } else {
        const strVal = rawVal.toString().trim();
        const norm = normalizeDateBE(strVal);
        if (norm && norm !== strVal) {
          values[i][0] = norm;
          needsUpdate = true;
          repairedCount++;
        } else if (typeof rawVal !== 'string') {
          values[i][0] = norm || strVal;
          needsUpdate = true;
        }
      }
    }

    if (needsUpdate) {
      range.setNumberFormat('@');
      range.setValues(values);
    }
  });

  return repairedCount;
}

/**
 * แปลง/ปรับวันที่ให้เป็นสตริง วัน/เดือน/ปี (พ.ศ.) มาตรฐาน เช่น "11/11/2569"
 * ป้องกันการแปลง พ.ศ. ซ้ำซ้อน (เช่น 2569 -> 3112) และซ่อมแซมค่าปี > 3000 อัตโนมัติ
 */
function normalizeDateBE(val) {
  if (!val) return '';
  if (typeof val === 'string') {
    val = val.trim();
    if (!val) return '';

    // GVIZ Date(y,m,d) format
    const gvizMatch = val.match(/Date\((\d+),(\d+),(\d+)\)/);
    if (gvizMatch) {
      let y = parseInt(gvizMatch[1], 10);
      let m = ('0' + (parseInt(gvizMatch[2], 10) + 1)).slice(-2);
      let d = ('0' + parseInt(gvizMatch[3], 10)).slice(-2);
      if (y >= 1950 && y < 2400) y += 543;
      if (y > 3000) y -= 543;
      return d + '/' + m + '/' + y;
    }

    const parts = val.split(/[\/\-]/);
    if (parts.length === 3) {
      if (parts[2].length === 4) { // DD/MM/YYYY
        let d = ('0' + parseInt(parts[0], 10)).slice(-2);
        let m = ('0' + parseInt(parts[1], 10)).slice(-2);
        let y = parseInt(parts[2], 10);
        if (y >= 1950 && y < 2400) y += 543;
        if (y > 3000) y -= 543;
        return d + '/' + m + '/' + y;
      } else if (parts[0].length === 4) { // YYYY/MM/DD หรือ YYYY-MM-DD
        let y = parseInt(parts[0], 10);
        let m = ('0' + parseInt(parts[1], 10)).slice(-2);
        let d = ('0' + parseInt(parts[2], 10)).slice(-2);
        if (y >= 1950 && y < 2400) y += 543;
        if (y > 3000) y -= 543;
        return d + '/' + m + '/' + y;
      }
    }
  }

  let d = val;
  if (!(d instanceof Date)) d = new Date(val);
  if (isNaN(d.getTime())) return val.toString();

  const day = ('0' + d.getDate()).slice(-2);
  const month = ('0' + (d.getMonth() + 1)).slice(-2);
  let year = d.getFullYear();
  if (year >= 1950 && year < 2400) year += 543;
  if (year > 3000) year -= 543;

  return day + '/' + month + '/' + year;
}

/**
 * แปลงวันที่เป็น JavaScript Date object (ค.ศ.) สำหรับการคำนวณระยะเวลา / KPI
 */
function parseDateObj(val) {
  if (!val) return null;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    let y = val.getFullYear();
    if (y > 3000) y -= 1086;
    else if (y > 2400) y -= 543;
    return new Date(y, val.getMonth(), val.getDate());
  }
  const str = val.toString().trim();
  if (!str) return null;

  const gvizMatch = str.match(/Date\((\d+),(\d+),(\d+)\)/);
  if (gvizMatch) {
    let y = parseInt(gvizMatch[1], 10);
    let m = parseInt(gvizMatch[2], 10);
    let d = parseInt(gvizMatch[3], 10);
    if (y > 3000) y -= 1086;
    else if (y > 2400) y -= 543;
    return new Date(y, m, d);
  }

  const parts = str.split(/[\/\-]/);
  if (parts.length === 3) {
    let d, m, y;
    if (parts[0].length === 4) { // YYYY-MM-DD
      y = parseInt(parts[0], 10);
      m = parseInt(parts[1], 10) - 1;
      d = parseInt(parts[2], 10);
    } else { // DD/MM/YYYY
      d = parseInt(parts[0], 10);
      m = parseInt(parts[1], 10) - 1;
      y = parseInt(parts[2], 10);
    }
    if (y > 3000) y -= 1086;
    else if (y > 2400) y -= 543;
    const dt = new Date(y, m, d);
    return isNaN(dt.getTime()) ? null : dt;
  }

  const dt = new Date(str);
  return isNaN(dt.getTime()) ? null : dt;
}

function isValidDate(d) {
  return parseDateObj(d) !== null;
}

function formatDateDisplay(val) {
  return normalizeDateBE(val);
}

function parseDateInput(str) {
  return normalizeDateBE(str);
}

/* =========================================================================
 * 9. ระบบบันทึกข้อมูลการปฏิบัติงาน (Office Attendance)
 * ========================================================================= */

/**
 * บันทึกการเข้างานลงชีท Office
 * Cols: A:รหัส, B:วัน/เดือน/ปี, C:ภาค, D:การทำงาน
 * รองรับทั้งการส่งพร้อมกัน (workAm + workPm) และการส่งทีละภาค (session + workType)
 */
function saveOfficeAttendance(officeData, email) {
  const profile = getUserProfile(email);
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SHEETS.OFFICE);
  if (!sheet) {
    sheet = ss.insertSheet(SHEETS.OFFICE);
    sheet.appendRow(['รหัส', 'วัน/เดือน/ปี', 'ภาค', 'การทำงาน']);
  }

  const userCode = officeData.userCode || profile.code || profile.nickname || 'Unknown';
  const dateStr = normalizeDateBE(officeData.date) || officeData.date;

  const entries = [];
  if (officeData.workAm !== undefined || officeData.workPm !== undefined) {
    if (officeData.workAm) entries.push({ session: 'เช้า', workType: officeData.workAm.trim() });
    if (officeData.workPm) entries.push({ session: 'บ่าย', workType: officeData.workPm.trim() });
  } else {
    entries.push({
      session: (officeData.session || 'เช้า').trim(),
      workType: (officeData.workType || 'เข้า Office').trim()
    });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    // ปรับคอลัมน์ B (วัน/เดือน/ปี) ทั้งหมดให้เป็น Plain Text (@) ก่อนอ่านและบันทึก
    ensurePlainTextDateColumns(sheet, [2]);

    const data = sheet.getDataRange().getValues();

    entries.forEach(function(entry) {
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        const rowCode = (data[i][0] || '').toString().trim();
        const rowDate = normalizeDateBE(data[i][1]);
        const rowSession = (data[i][2] || '').toString().trim();
        if (rowCode === userCode && rowDate === dateStr && rowSession === entry.session) {
          foundRow = i + 1;
          break;
        }
      }

      if (foundRow !== -1) {
        sheet.getRange(foundRow, 2).setNumberFormat('@').setValue(dateStr);
        sheet.getRange(foundRow, 4).setValue(entry.workType);
        data[foundRow - 1][1] = dateStr;
        data[foundRow - 1][3] = entry.workType;
      } else {
        const nextRow = sheet.getLastRow() + 1;
        sheet.getRange(nextRow, 2).setNumberFormat('@');
        sheet.getRange(nextRow, 1, 1, 4).setValues([[userCode, dateStr, entry.session, entry.workType]]);
        data.push([userCode, dateStr, entry.session, entry.workType]);
      }
    });

    return {
      success: true,
      userCode: userCode,
      date: dateStr,
      entries: entries
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ดึงข้อมูลการเข้างานจากชีท Office
 */
function getOfficeAttendance(dateStr, email) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.OFFICE);
  if (!sheet) return { success: true, data: [] };

  const data = sheet.getDataRange().getValues();
  const list = [];
  const targetDate = dateStr ? normalizeDateBE(dateStr) : '';

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dStr = normalizeDateBE(row[1]);
    if (!targetDate || dStr === targetDate) {
      list.push({
        code: row[0],
        date: dStr,
        session: row[2],
        workType: row[3]
      });
    }
  }

  return { success: true, data: list };
}

/**
 * ซ่อมแซมวันที่ที่ผิดพลาด (เช่น ปี 3112 หรือสลับวันเดือน) ในชีท Office, Tracking, Edit ทั้งหมด
 */
function repairAllSheetDates() {
  const ss = getSpreadsheet();
  let repairedCount = 0;

  const offSheet = ss.getSheetByName(SHEETS.OFFICE);
  if (offSheet) repairedCount += ensurePlainTextDateColumns(offSheet, [2]);

  const trackSheet = ss.getSheetByName(SHEETS.TRACKING);
  if (trackSheet) repairedCount += ensurePlainTextDateColumns(trackSheet, [7, 8, 9, 10, 11, 12]);

  const editSheet = ss.getSheetByName(SHEETS.EDIT);
  if (editSheet) repairedCount += ensurePlainTextDateColumns(editSheet, [4, 5]);

  return { success: true, repairedCount: repairedCount };
}

/* =========================================================================
 * 7. ระบบจัดการค่าใช้จ่ายและถอด VAT 7% (ชีท Expense & VAT)
 * ========================================================================= */

/**
 * ปัดเศษทศนิยม 2 ตำแหน่งอย่างแม่นยำ
 */
function roundMoney2_(num) {
  const n = parseFloat(num);
  if (!isFinite(n)) return 0;
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

/**
 * สร้าง Expense_ID อัตโนมัติรูปแบบ <ปี พ.ศ.>-<ลำดับ 4 หลัก> เช่น 2570-0017
 */
function generateNextExpenseId_(sheet, fiscalYear) {
  const nowBE = (new Date().getFullYear() + 543).toString();
  const prefix = (fiscalYear || nowBE).toString().trim();
  const lastRow = sheet.getLastRow();
  let maxSeq = 0;

  if (lastRow >= 2) {
    const ids = sheet.getRange(2, 14, lastRow - 1, 1).getValues();
    const re = new RegExp('^' + prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '-(\\d+)$');
    for (let i = 0; i < ids.length; i++) {
      const val = (ids[i][0] || '').toString().trim();
      const m = val.match(re);
      if (m) {
        const seq = parseInt(m[1], 10);
        if (isFinite(seq) && seq > maxSeq) maxSeq = seq;
      }
    }
  }
  return prefix + '-' + String(maxSeq + 1).padStart(4, '0');
}

/**
 * ค้นหาแถวเป้าหมายในชีท Expense โดยตรวจสอบ Expense_ID และ rowNumber ร่วมกับข้อมูลอ้างอิงเดิม
 */
function findExpenseTargetRow_(sheet, expenseData) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  const rowNum = parseInt(expenseData.rowNumber, 10);
  const orig = expenseData.original || {};
  const origExpId = (orig.expenseId || expenseData.expenseId || '').toString().trim();
  const origCode = (orig.code || '').toString().trim();
  const origYear = (orig.fiscalYear || '').toString().trim();
  const origItem = (orig.item || '').toString().trim();

  // ตรวจสอบด้วย rowNumber ก่อน
  if (rowNum >= 2 && rowNum <= lastRow) {
    const rowVals = sheet.getRange(rowNum, 1, 1, 14).getValues()[0];
    const rCode = (rowVals[0] || '').toString().trim();
    const rYear = (rowVals[1] || '').toString().trim();
    const rItem = (rowVals[5] || '').toString().trim();
    const rExpId = (rowVals[13] || '').toString().trim();
    if (origExpId && rExpId === origExpId) {
      return rowNum;
    }
    if (!origCode || (rCode === origCode && (!origYear || rYear === origYear) && (!origItem || rItem === origItem))) {
      return rowNum;
    }
  }

  // Fallback 1: ค้นหาจาก Expense_ID (Col N)
  if (origExpId) {
    const allIds = sheet.getRange(2, 14, lastRow - 1, 1).getValues();
    for (let i = 0; i < allIds.length; i++) {
      if ((allIds[i][0] || '').toString().trim() === origExpId) {
        return i + 2;
      }
    }
  }

  // Fallback 2: ค้นหาจากข้อมูลเดิมกรณีมีคนแทรก/ลบแถวก่อนหน้า
  if (origCode) {
    const all = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    for (let i = 0; i < all.length; i++) {
      const rCode = (all[i][0] || '').toString().trim();
      const rYear = (all[i][1] || '').toString().trim();
      const rItem = (all[i][5] || '').toString().trim();
      if (rCode === origCode && (!origYear || rYear === origYear) && (!origItem || rItem === origItem)) {
        return i + 2;
      }
    }
  }
  return -1;
}

/**
 * บันทึก/อัปเดตรายการสินค้าถอด VAT 7% ลงชีท VAT ตาม Expense_ID
 * Cols: A:Expense_ID, B:รายการสินค้า, C:ราคาต่อหน่วย, D:ปริมาณ,
 *       E:ยอดซื้อไม่รวม VAT ต่อหน่วย, F:VAT ต่อหน่วย,
 *       G:ยอดซื้อไม่รวม VAT รวม, H:VAT รวม, I:ราคารวมทั้งหมด
 */
function syncVatRowsForExpense_(ss, expenseId, vatEnabled, vatItems) {
  if (!expenseId) return 0;
  let vatSheet = ss.getSheetByName(SHEETS.VAT);
  if (!vatSheet) {
    if (!vatEnabled || !vatItems || vatItems.length === 0) return 0;
    vatSheet = ss.insertSheet(SHEETS.VAT);
    vatSheet.appendRow([
      'Expense_ID',
      'รายการสินค้า',
      'ราคาต่อหน่วย',
      'ปริมาณ',
      'ยอดซื้อไม่รวม VAT ต่อหน่วย',
      'VAT ต่อหน่วย',
      'ยอดซื้อไม่รวม VAT รวม',
      'VAT รวม',
      'ราคารวมทั้งหมด'
    ]);
  }

  // ลบแถวเดิมของ Expense_ID นี้ (ไล่จากล่างขึ้นบน)
  const lastRow = vatSheet.getLastRow();
  if (lastRow >= 2) {
    const ids = vatSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if ((ids[i][0] || '').toString().trim() === expenseId) {
        vatSheet.deleteRow(i + 2);
      }
    }
  }

  if (!vatEnabled || !Array.isArray(vatItems) || vatItems.length === 0) {
    return 0;
  }

  const rowsToInsert = [];
  for (let i = 0; i < vatItems.length; i++) {
    const it = vatItems[i] || {};
    const itemName = (it.itemName || '').toString().trim();
    const unitPrice = roundMoney2_(parseFloat((it.unitPrice || '0').toString().replace(/,/g, '')) || 0);
    const qty = parseFloat((it.qty || '0').toString().replace(/,/g, '')) || 0;
    if (!itemName && unitPrice <= 0) continue;

    // คำนวณถอด VAT 7% อัตโนมัติ (E + F = C, G = E*D, H = F*D, I = G + H)
    const exVatUnit = roundMoney2_(unitPrice * 100 / 107);
    const vatUnit = roundMoney2_(unitPrice - exVatUnit);
    const exVatTotal = roundMoney2_(exVatUnit * qty);
    const vatTotal = roundMoney2_(vatUnit * qty);
    const grandTotal = roundMoney2_(exVatTotal + vatTotal);

    rowsToInsert.push([
      expenseId,
      itemName,
      unitPrice,
      qty,
      exVatUnit,
      vatUnit,
      exVatTotal,
      vatTotal,
      grandTotal
    ]);
  }

  if (rowsToInsert.length > 0) {
    const startRow = vatSheet.getLastRow() + 1;
    vatSheet.getRange(startRow, 1, rowsToInsert.length, 1).setNumberFormat('@');
    vatSheet.getRange(startRow, 1, rowsToInsert.length, 9).setValues(rowsToInsert);
    vatSheet.getRange(startRow, 3, rowsToInsert.length, 1).setNumberFormat('#,##0.00');
    vatSheet.getRange(startRow, 5, rowsToInsert.length, 5).setNumberFormat('#,##0.00');
  }
  return rowsToInsert.length;
}

/**
 * เพิ่มหรือแก้ไขรายการค่าใช้จ่ายลงในชีท Expense (+ บันทึกชีท VAT หากเลือกถอด VAT)
 * Cols: A:รหัสงบประมาณ, B:ปีงบประมาณ, C:วันที่เบิกจ่าย, D:เลขที่หนังสือ, E:เลขที่ใบตั้งหนี้,
 *       F:รายการ, G:หมวดงบ, H:หมวดย่อย, I:จำนวนเงิน, J:รายละเอียด, K:อ้างถึงหนังสือ, L:หนังสือลงวันที่, M:หมายเหตุ, N:Expense_ID
 */
function saveExpense(expenseData, email) {
  if (!expenseData) throw new Error('ไม่พบข้อมูลค่าใช้จ่าย (expenseData)');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.EXPENSE);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.EXPENSE);

    const code = (expenseData.code || '').toString().trim();
    const fiscalYear = parseInt(expenseData.fiscalYear, 10) || (expenseData.fiscalYear || '').toString().trim();
    if (!code || !fiscalYear) throw new Error('กรุณาระบุรหัสงบประมาณและปีงบประมาณ');

    const dateStr = expenseData.date ? normalizeDateBE(expenseData.date) : '';
    const docDateStr = expenseData.docDate ? normalizeDateBE(expenseData.docDate) : '';
    const amountNum = parseFloat((expenseData.amount || '0').toString().replace(/,/g, '')) || 0;

    let targetRow = -1;
    let expenseId = '';

    if (expenseData.mode === 'edit') {
      targetRow = findExpenseTargetRow_(sheet, expenseData);
      if (targetRow < 2) throw new Error('ไม่พบแถวรายการค่าใช้จ่ายที่ต้องการแก้ไขในชีท Expense');
      const existingId = (sheet.getRange(targetRow, 14).getValue() || '').toString().trim();
      expenseId = existingId || (expenseData.expenseId || '').toString().trim() || generateNextExpenseId_(sheet, fiscalYear);
    } else {
      targetRow = sheet.getLastRow() + 1;
      expenseId = generateNextExpenseId_(sheet, fiscalYear);
    }

    // ตรวจสอบหัวคอลัมน์ N หากยังไม่มี
    if (!sheet.getRange(1, 14).getValue()) {
      sheet.getRange(1, 14).setValue('Expense_ID');
    }

    const rowValues = [
      code,
      fiscalYear,
      dateStr,
      (expenseData.docNo || '').toString().trim(),
      (expenseData.debtNo || '').toString().trim(),
      (expenseData.item || '').toString().trim(),
      (expenseData.category || '').toString().trim(),
      (expenseData.subCategory || '').toString().trim(),
      amountNum,
      (expenseData.detail || '').toString().trim(),
      (expenseData.refDoc || '').toString().trim(),
      docDateStr,
      (expenseData.note || '').toString().trim(),
      expenseId
    ];

    // ตั้งค่า Plain Text สำหรับคอลัมน์รหัส เลขที่ วันที่ และ Expense_ID
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 3).setNumberFormat('@');
    sheet.getRange(targetRow, 4).setNumberFormat('@');
    sheet.getRange(targetRow, 5).setNumberFormat('@');
    sheet.getRange(targetRow, 11).setNumberFormat('@');
    sheet.getRange(targetRow, 12).setNumberFormat('@');
    sheet.getRange(targetRow, 14).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, 14).setValues([rowValues]);

    // บันทึก/อัปเดตรายการถอด VAT (หากมีการส่งข้อมูล vatEnabled มาด้วย)
    let vatSavedCount = 0;
    if (expenseData.vatEnabled !== undefined) {
      vatSavedCount = syncVatRowsForExpense_(ss, expenseId, !!expenseData.vatEnabled, expenseData.vatItems || []);
    }

    return {
      success: true,
      mode: expenseData.mode === 'edit' ? 'edit' : 'add',
      rowNumber: targetRow,
      code: code,
      expenseId: expenseId,
      vatSavedCount: vatSavedCount
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบรายการค่าใช้จ่ายจากชีท Expense (พร้อมลบรายการถอด VAT ที่เชื่อมโยงกัน)
 */
function deleteExpense(expenseData, email) {
  if (!expenseData) throw new Error('ไม่พบข้อมูลสำหรับลบ (expenseData)');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.EXPENSE);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.EXPENSE);

    const targetRow = findExpenseTargetRow_(sheet, expenseData);
    if (targetRow < 2) throw new Error('ไม่พบรายการค่าใช้จ่ายที่ต้องการลบในชีท Expense');

    const expenseId = (sheet.getRange(targetRow, 14).getValue() || '').toString().trim();
    sheet.deleteRow(targetRow);

    if (expenseId) {
      syncVatRowsForExpense_(ss, expenseId, false, []);
    }

    return {
      success: true,
      deletedRow: targetRow,
      deletedExpenseId: expenseId
    };
  } finally {
    lock.releaseLock();
  }
}

/* =========================================================================
 * 8. ระบบจัดการผังบัญชี 3 มิติ (ชีท รหัส 3 มิติ)
 * ========================================================================= */

/**
 * ค้นหาแถวสุดท้ายที่มีข้อมูลจริงในคอลัมน์ A-D ของชีท รหัส 3 มิติ
 */
function findLastAccount3DRow_(sheet) {
  const maxRow = sheet.getLastRow();
  if (maxRow < 2) return 1;
  const vals = sheet.getRange(2, 1, maxRow - 1, 4).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    const hasAny = vals[i].some(function(c) { return (c || '').toString().trim() !== ''; });
    if (hasAny) return i + 2;
  }
  return 1;
}

/**
 * ค้นหาแถวเป้าหมายในชีท รหัส 3 มิติ
 */
function findAccount3DTargetRow_(sheet, account3dData) {
  const lastRow = findLastAccount3DRow_(sheet);
  if (lastRow < 2) return -1;

  const rowNum = parseInt(account3dData.rowNumber, 10);
  const orig = account3dData.original || {};
  const origYear = (orig.fiscalYear || '').toString().trim();
  const origSub = (orig.subCategory || '').toString().trim();
  const origItem = (orig.item || '').toString().trim();
  const origCode = (orig.accountCode || '').toString().trim();

  if (rowNum >= 2 && rowNum <= lastRow) {
    const rowVals = sheet.getRange(rowNum, 1, 1, 4).getValues()[0];
    const rYear = (rowVals[0] || '').toString().trim();
    const rSub = (rowVals[1] || '').toString().trim();
    const rItem = (rowVals[2] || '').toString().trim();
    const rCode = (rowVals[3] || '').toString().trim();
    if (!origItem || (rYear === origYear && rSub === origSub && rItem === origItem && (!origCode || rCode === origCode))) {
      return rowNum;
    }
  }

  if (origItem || origCode) {
    const all = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
    for (let i = 0; i < all.length; i++) {
      const rYear = (all[i][0] || '').toString().trim();
      const rSub = (all[i][1] || '').toString().trim();
      const rItem = (all[i][2] || '').toString().trim();
      const rCode = (all[i][3] || '').toString().trim();
      if ((!origYear || rYear === origYear) && (!origSub || rSub === origSub) && rItem === origItem && (!origCode || rCode === origCode)) {
        return i + 2;
      }
    }
  }
  return -1;
}

/**
 * เพิ่มหรือแก้ไขรายการผังบัญชี 3 มิติ (ชีท รหัส 3 มิติ)
 * Cols: A:ปีงบประมาณ, B:หมวดย่อย, C:รายการ, D:รหัส 3 มิติ
 */
function saveAccount3D(account3dData, email) {
  if (!account3dData) throw new Error('ไม่พบข้อมูลผังบัญชี 3 มิติ (account3dData)');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.ACCOUNT_3D);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.ACCOUNT_3D);
      sheet.appendRow(['ปีงบประมาณ', 'หมวดย่อย', 'รายการ', 'รหัส 3 มิติ']);
    }

    const fiscalYear = (account3dData.fiscalYear || '').toString().trim();
    const subCategory = (account3dData.subCategory || '').toString().trim();
    const item = (account3dData.item || '').toString().trim();
    const accountCode = (account3dData.accountCode || '').toString().trim();

    if (!fiscalYear || !subCategory || !item || !accountCode) {
      throw new Error('กรุณากรอกปีงบประมาณ หมวดย่อย รายการ และรหัสผังบัญชี 3 มิติให้ครบถ้วน');
    }

    let targetRow = -1;
    if (account3dData.mode === 'edit') {
      targetRow = findAccount3DTargetRow_(sheet, account3dData);
      if (targetRow < 2) throw new Error('ไม่พบแถวผังบัญชี 3 มิติที่ต้องการแก้ไข');
    } else {
      targetRow = findLastAccount3DRow_(sheet) + 1;
    }

    sheet.getRange(targetRow, 1, 1, 4).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, 4).setValues([[fiscalYear, subCategory, item, accountCode]]);

    return {
      success: true,
      mode: account3dData.mode === 'edit' ? 'edit' : 'add',
      rowNumber: targetRow
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบรายการผังบัญชี 3 มิติ (เลื่อนเฉพาะคอลัมน์ A-D เพื่อไม่กระทบโน้ตคอลัมน์อื่น)
 */
function deleteAccount3D(account3dData, email) {
  if (!account3dData) throw new Error('ไม่พบข้อมูลผังบัญชี 3 มิติที่ต้องการลบ');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.ACCOUNT_3D);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.ACCOUNT_3D);

    const targetRow = findAccount3DTargetRow_(sheet, account3dData);
    if (targetRow < 2) throw new Error('ไม่พบรายการผังบัญชี 3 มิติที่ต้องการลบ');

    sheet.getRange(targetRow, 1, 1, 4).deleteCells(SpreadsheetApp.Dimension.ROWS);

    return {
      success: true,
      deletedRow: targetRow
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกลำดับการแสดงผลหมวดย่อยของผังบัญชี 3 มิติ ลงชีท Config
 */
function saveAccount3DOrder(orderData, email) {
  const orderList = Array.isArray(orderData) ? orderData : (orderData && Array.isArray(orderData.order) ? orderData.order : null);
  if (!orderList) throw new Error('ข้อมูลลำดับหมวดย่อยไม่ถูกต้อง');

  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SHEETS.CONFIG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEETS.CONFIG);
    sheet.appendRow(['Key', 'Value', 'Description', 'UpdatedAt']);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const key = 'ACCOUNT_3D_SUBCAT_ORDER';
    const valStr = JSON.stringify(orderList);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') + (email ? ' โดย ' + email : '');
    const data = sheet.getDataRange().getValues();
    let updated = false;

    for (let i = 1; i < data.length; i++) {
      if ((data[i][0] || '').toString().trim() === key) {
        sheet.getRange(i + 1, 2).setNumberFormat('@').setValue(valStr);
        sheet.getRange(i + 1, 4).setValue(nowStr);
        updated = true;
        break;
      }
    }

    if (!updated) {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 2).setNumberFormat('@');
      sheet.getRange(nextRow, 1, 1, 4).setValues([[key, valStr, 'ลำดับการแสดงผลหมวดย่อยในหน้าผังบัญชี 3 มิติ', nowStr]]);
    }

    return { success: true, key: key, order: orderList };
  } finally {
    lock.releaseLock();
  }
}


/* =========================================================================
 * 9. ระบบการอบรมและพัฒนาบุคลากร (Training & Development)
 * ========================================================================= */

/**
 * บันทึก / แก้ไขข้อมูลหลักสูตร (Sheet: Course)
 * Cols: A:Course_ID, B:หลักสูตร, C:สถาบันรับรอง, D:ระดับ
 */
function saveCourse(courseData, email) {
  if (!courseData) throw new Error('ไม่พบข้อมูลหลักสูตร (courseData)');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.COURSE);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.COURSE);
      sheet.appendRow(['Course_ID', 'หลักสูตร', 'สถาบันรับรอง', 'ระดับ']);
    }

    const courseId = (courseData.courseId || '').toString().trim();
    const courseName = (courseData.name || '').toString().trim();
    const institute = (courseData.institute || 'CGIA').toString().trim();
    const level = (courseData.level || '1').toString().trim();

    if (!courseName) throw new Error('กรุณาระบุชื่อหลักสูตร');

    let targetRow = -1;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2 && courseId) {
      const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < data.length; i++) {
        if ((data[i][0] || '').toString().trim() === courseId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    const finalCourseId = courseId || ('T' + (new Date().getFullYear() + 543) + '-' + String(lastRow >= 2 ? lastRow : 1).padStart(4, '0'));
    const rowValues = [finalCourseId, courseName, institute, level];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, 4).setValues([rowValues]);
    } else {
      targetRow = lastRow + 1;
      sheet.getRange(targetRow, 1, 1, 4).setValues([rowValues]);
    }

    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 4).setNumberFormat('@');

    return { success: true, courseId: finalCourseId, rowNumber: targetRow };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบหลักสูตร (Sheet: Course)
 */
function deleteCourse(courseData, email) {
  if (!courseData || !courseData.courseId) throw new Error('ไม่พบรหัสหลักสูตรที่ต้องการลบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.COURSE);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.COURSE);

    const courseId = courseData.courseId.toString().trim();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < data.length; i++) {
        if ((data[i][0] || '').toString().trim() === courseId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow < 2) throw new Error('ไม่พบหลักสูตร ' + courseId + ' ในชีท Course');
    sheet.deleteRow(targetRow);
    return { success: true, deletedCourseId: courseId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึก / แก้ไขรอบการอบรม (Sheet: CourseDetail)
 * Cols: A:Schedule_ID, B:Course_ID, C:ปีที่จัดอบรม, D:วันรับสมัคร, E:วันเดือนปีที่จัดอบรม, F:วันสอบ, G:สถานที่จัดอบรม, H:ค่าลงทะเบียน
 */
function saveCourseDetail(detailData, email) {
  if (!detailData) throw new Error('ไม่พบข้อมูลรอบการอบรม (detailData)');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.COURSEDETAIL);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.COURSEDETAIL);
      sheet.appendRow(['Schedule_ID', 'Course_ID', 'ปีที่จัดอบรม', 'วันรับสมัคร', 'วันเดือนปีที่จัดอบรม', 'วันสอบ', 'สถานที่จัดอบรม', 'ค่าลงทะเบียน']);
    }

    const scheduleId = (detailData.scheduleId || '').toString().trim();
    const courseId = (detailData.courseId || '').toString().trim();
    const fiscalYear = (detailData.fiscalYear || '').toString().trim();
    const applyDate = (detailData.applyDate || '').toString().trim();
    const trainDate = (detailData.trainDate || '').toString().trim();
    const examDate = (detailData.examDate || '').toString().trim();
    const location = (detailData.location || '').toString().trim();
    const fee = (detailData.fee || '').toString().trim();

    if (!courseId) throw new Error('กรุณาระบุหลักสูตร');

    let targetRow = -1;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2 && scheduleId) {
      const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < data.length; i++) {
        if ((data[i][0] || '').toString().trim() === scheduleId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    const finalScheduleId = scheduleId || ('SCH-' + Date.now().toString().slice(-6));
    const rowValues = [finalScheduleId, courseId, fiscalYear, applyDate, trainDate, examDate, location, fee];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, 8).setValues([rowValues]);
    } else {
      targetRow = lastRow + 1;
      sheet.getRange(targetRow, 1, 1, 8).setValues([rowValues]);
    }

    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 2).setNumberFormat('@');
    sheet.getRange(targetRow, 3).setNumberFormat('@');

    return { success: true, scheduleId: finalScheduleId, rowNumber: targetRow };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบรอบการอบรม (Sheet: CourseDetail)
 */
function deleteCourseDetail(detailData, email) {
  if (!detailData || !detailData.scheduleId) throw new Error('ไม่พบ Schedule_ID ที่ต้องการลบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.COURSEDETAIL);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.COURSEDETAIL);

    const scheduleId = detailData.scheduleId.toString().trim();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < data.length; i++) {
        if ((data[i][0] || '').toString().trim() === scheduleId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow < 2) throw new Error('ไม่พบ Schedule ' + scheduleId + ' ในชีท CourseDetail');
    sheet.deleteRow(targetRow);
    return { success: true, deletedScheduleId: scheduleId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึก / แก้ไขคำแนะนำหลักสูตรจาก HR (Sheet: HRRec)
 * Cols: A:Rec_ID, B:รหัสบุคลากร, C:Course_ID, D:ปีงบประมาณ, E:หมายเหตุ/เหตุผลจาก HR
 */
function saveHRRec(hrData, email) {
  if (!hrData) throw new Error('ไม่พบข้อมูลคำแนะนำ HR (hrData)');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.HRREC);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.HRREC);
      sheet.appendRow(['Rec_ID', 'รหัสบุคลากร', 'Course_ID', 'ปีงบประมาณ', 'หมายเหตุ/เหตุผลจาก HR']);
    }

    const recId = (hrData.recId || '').toString().trim();
    const userCode = (hrData.userCode || '').toString().trim();
    const courseId = (hrData.courseId || '').toString().trim();
    const fiscalYear = (hrData.fiscalYear || '').toString().trim();
    const note = (hrData.note || '').toString().trim();

    if (!userCode || !courseId) throw new Error('กรุณาระบุบุคลากรและหลักสูตร');

    let targetRow = -1;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
      // 1. ค้นหาจาก Rec_ID ก่อน (ถ้ามีการส่งมา)
      if (recId) {
        for (let i = 0; i < data.length; i++) {
          if ((data[i][0] || '').toString().trim().toLowerCase() === recId.toLowerCase()) {
            targetRow = i + 2;
            break;
          }
        }
      }
      // 2. ถ้าไม่พบจาก Rec_ID ให้ค้นหาจาก รหัสบุคลากร + ปีงบประมาณ (คนเดียวกันในปีงบเดียวกัน มีคำแนะนำได้ 1 รายการ)
      if (targetRow <= 1 && userCode && fiscalYear) {
        for (let i = 0; i < data.length; i++) {
          const rowUser = (data[i][1] || '').toString().trim();
          const rowYear = (data[i][3] || '').toString().trim();
          if (rowUser === userCode && rowYear === fiscalYear) {
            targetRow = i + 2;
            break;
          }
        }
      }
    }

    const existingRecId = (targetRow > 1) ? (sheet.getRange(targetRow, 1).getValue() || '').toString().trim() : '';
    const finalRecId = recId || existingRecId || ('REC-' + Date.now().toString().slice(-6));
    const rowValues = [finalRecId, userCode, courseId, fiscalYear, note];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, 5).setValues([rowValues]);
    } else {
      targetRow = lastRow + 1;
      sheet.getRange(targetRow, 1, 1, 5).setValues([rowValues]);
    }

    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 2).setNumberFormat('@');
    sheet.getRange(targetRow, 3).setNumberFormat('@');
    sheet.getRange(targetRow, 4).setNumberFormat('@');

    return { success: true, recId: finalRecId, rowNumber: targetRow };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบคำแนะนำหลักสูตรจาก HR (Sheet: HRRec)
 */
function deleteHRRec(hrData, email) {
  if (!hrData || (!hrData.recId && !hrData.userCode)) throw new Error('ไม่พบข้อมูลคำแนะนำที่ต้องการลบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.HRREC);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.HRREC);

    const recId = (hrData.recId || '').toString().trim();
    const userCode = (hrData.userCode || '').toString().trim();
    const fiscalYear = (hrData.fiscalYear || '').toString().trim();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
      if (recId) {
        for (let i = 0; i < data.length; i++) {
          if ((data[i][0] || '').toString().trim().toLowerCase() === recId.toLowerCase()) {
            targetRow = i + 2;
            break;
          }
        }
      }
      if (targetRow <= 1 && userCode) {
        for (let i = 0; i < data.length; i++) {
          const rowUser = (data[i][1] || '').toString().trim();
          const rowYear = (data[i][3] || '').toString().trim();
          if (rowUser === userCode && (!fiscalYear || rowYear === fiscalYear)) {
            targetRow = i + 2;
            break;
          }
        }
      }
    }

    if (targetRow < 2) throw new Error('ไม่พบรายการคำแนะนำ ' + (recId || userCode) + ' ในชีท HRRec');
    sheet.deleteRow(targetRow);
    return { success: true, deletedRow: targetRow, deletedRecId: recId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึก / แก้ไขประวัติการอบรม (Sheet: Training)
 * Cols: A:Record_ID, B:รหัสบุคลากร, C:Course_ID, D:Schedule_ID, E:วันเดือนปีที่จัดอบรม, F:ปีที่จัดอบรม, G:สถานที่จัดอบรม, H:ค่าใช้จ่ายอื่นๆ, I:ผลการอบรม, J:ลิงก์ใบประกาศนียบัตร
 */
function saveTraining(trainingData, email) {
  if (!trainingData) throw new Error('ไม่พบข้อมูลประวัติการอบรม (trainingData)');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.TRAINING);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.TRAINING);
      sheet.appendRow(['Record_ID', 'รหัสบุคลากร', 'Course_ID', 'Schedule_ID', 'วันเดือนปีที่จัดอบรม', 'ปีที่จัดอบรม', 'สถานที่จัดอบรม', 'ค่าใช้จ่ายอื่นๆ', 'ผลการอบรม', 'ลิงก์ใบประกาศนียบัตร']);
    }

    const recordId = (trainingData.recordId || '').toString().trim();
    const userCode = (trainingData.userCode || '').toString().trim();
    const courseId = (trainingData.courseId || '').toString().trim();
    const scheduleId = (trainingData.scheduleId || '').toString().trim();
    const trainDate = (trainingData.trainDate || '').toString().trim();
    const fiscalYear = (trainingData.fiscalYear || '').toString().trim();
    const location = (trainingData.location || '').toString().trim();
    const otherExpense = (trainingData.otherExpense || '').toString().trim();
    const result = (trainingData.result || 'ผ่าน').toString().trim();
    const certUrl = (trainingData.certUrl || '').toString().trim();

    if (!userCode || !courseId) throw new Error('กรุณาระบุบุคลากรและหลักสูตร');

    let targetRow = -1;
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2 && recordId) {
      const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < data.length; i++) {
        if ((data[i][0] || '').toString().trim() === recordId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    const finalRecordId = recordId || ('TRN-' + Date.now().toString().slice(-6));
    const rowValues = [finalRecordId, userCode, courseId, scheduleId, trainDate, fiscalYear, location, otherExpense, result, certUrl];

    if (targetRow > 1) {
      sheet.getRange(targetRow, 1, 1, 10).setValues([rowValues]);
    } else {
      targetRow = lastRow + 1;
      sheet.getRange(targetRow, 1, 1, 10).setValues([rowValues]);
    }

    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 2).setNumberFormat('@');
    sheet.getRange(targetRow, 3).setNumberFormat('@');
    sheet.getRange(targetRow, 4).setNumberFormat('@');
    sheet.getRange(targetRow, 6).setNumberFormat('@');
    sheet.getRange(targetRow, 10).setNumberFormat('@');

    return { success: true, recordId: finalRecordId, rowNumber: targetRow };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบประวัติการอบรม (Sheet: Training)
 */
function deleteTraining(trainingData, email) {
  if (!trainingData || !trainingData.recordId) throw new Error('ไม่พบ Record_ID ที่ต้องการลบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.TRAINING);
    if (!sheet) throw new Error('ไม่พบชีท ' + SHEETS.TRAINING);

    const recordId = trainingData.recordId.toString().trim();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < data.length; i++) {
        if ((data[i][0] || '').toString().trim() === recordId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow < 2) throw new Error('ไม่พบรายการประวัติ ' + recordId + ' ในชีท Training');
    sheet.deleteRow(targetRow);
    return { success: true, deletedRecordId: recordId };
  } finally {
    lock.releaseLock();
  }
}
