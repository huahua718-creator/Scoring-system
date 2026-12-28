// =========================================================================
// MakerFlow 自評互評與分組評分模組 - 後端服務 (MakerFlowService.gs)
// 整併於成績系統 GAS 中，教師免建第二份 GSheet / GAS 即可完整使用！
// 所有內部輔助函式皆使用 mf_ 前綴，避免與 Code.gs / ScannerService.gs 撞名。
// =========================================================================

const MF_SHEET_NAMES = {
  CONFIG: '[MF_Config]',
  STUDENTS: '[MF_Students]',
  TEAMS: '[MF_Teams]',
  POINT_LOGS: '[MF_PointLogs]',
  REVIEWS: '[MF_Reviews]',
  PEER_CONTRIB: '[MF_PeerContrib]',
};

const MF_HEADERS = {
  '[MF_Config]': ['Key', 'Value', 'Description'],
  '[MF_Students]': [
    'StudentID',
    'StudentCode',
    'ClassID',
    'SeatNo',
    'Name',
    'TeamID',
    'PersonalBonus',
    'PeerWeight',
    'ReviewCount',
    'UpdatedAt',
  ],
  '[MF_Teams]': [
    'TeamID',
    'ClassID',
    'TeamName',
    'ProjectTitle',
    'Intro',
    'CoverPhotoID',
    'CoverPhotoURL',
    'Passcode',
    'TeamPoints',
    'TeacherScore',
    'MilestonesJSON',
    'DriveFolderID',
    'CreatedAt',
    'UnitID',
  ],
  '[MF_PointLogs]': [
    'LogID',
    'Timestamp',
    'ClassID',
    'TargetType',
    'TargetID',
    'Tag',
    'Delta',
    'Note',
    'IsReverted',
    'UnitID',
  ],
  '[MF_Reviews]': [
    'ReviewID',
    'Timestamp',
    'ClassID',
    'TeamID',
    'ReviewerName',
    'Type',
    'ScoresJSON',
    'TotalScore',
    'Praise',
    'Suggestion',
    'PhotoID',
    'PhotoURL',
    'DeviceHash',
    'UnitID',
    'ReviewerStudentID',
    'ReviewerCode',
  ],
  '[MF_PeerContrib]': [
    'EntryID',
    'Timestamp',
    'ClassID',
    'UnitID',
    'TeamID',
    'RaterStudentID',
    'RaterName',
    'TargetStudentID',
    'TargetName',
    'Score',
    'Comment',
    'DeviceHash',
  ],
};

const MF_DEFAULT_GRADE_WEIGHTS = {
  teamPoints: 0.2,
  personalBonus: 0.1,
  marketPeer: 0.35,
  marketSelf: 0.1,
  teacherEval: 0.25,
};

const MF_DEFAULT_SCORE_CONFIG = {
  normalizationMode: 'relative',
  teamThreshold: 20,
  personalThreshold: 10,
  baselineScore: 80,
  baselineTeamFactor: 1.0,
  baselinePersonalFactor: 2.0,
  autoSyncTeacherScore: true,
};

const MF_DEFAULT_UNITS = [{ id: 'U1', name: '第一單元專題' }];
const MF_DEFAULT_CODE_HINT = '班級+座號（例：101-05 或 10105），單班可直接填座號';

const MF_DEFAULT_CONFIG_ROWS = [
  ['CLASSES', JSON.stringify(['多元選修A']), '班級／課程清單（JSON 陣列）'],
  ['UNITS', JSON.stringify(MF_DEFAULT_UNITS), '專題／單元清單（JSON 陣列）'],
  ['CODE_FORMAT_HINT', MF_DEFAULT_CODE_HINT, '跨班學生代碼規範提示文字'],
  [
    'POINT_TAGS',
    JSON.stringify([
      { label: '安全操作', delta: 2 },
      { label: '進度達標', delta: 3 },
      { label: '創意突破', delta: 3 },
      { label: '協助他組', delta: 2 },
      { label: '環境整潔', delta: 1 },
      { label: '未守規範', delta: -2 },
    ]),
    '課堂即時加扣分預設標籤（JSON 陣列）',
  ],
  [
    'MARKET_RUBRIC',
    JSON.stringify([
      { id: 'creativity', label: '創意發想', min: 1, max: 10 },
      { id: 'craft', label: '作品完成度', min: 1, max: 10 },
      { id: 'pitch', label: '現場解說與互動', min: 1, max: 10 },
    ]),
    '創客市集評分規準與量尺（JSON 陣列）',
  ],
  ['GRADE_WEIGHTS', JSON.stringify(MF_DEFAULT_GRADE_WEIGHTS), '學期成績預設權重'],
  ['SCORE_CONFIG', JSON.stringify(MF_DEFAULT_SCORE_CONFIG), '平時分數換算模式設定'],
];

/**
 * 供 Code.gs doPost() 呼叫的主進入點（data.module === "makerflow"）
 */
function handleMakerFlowApiPost_(body) {
  try {
    const action = body.action;
    const auth = body.auth || {};
    const payload = body.payload || {};

    switch (action) {
      case 'getPublicConfig':
        return mf_ok_(mf_handleGetPublicConfig_());
      case 'verifyTeacher':
        return mf_ok_(mf_handleVerifyTeacher_(payload));
      case 'saveCourseConfig':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleSaveCourseConfig_(payload));
      case 'verifyTeam':
        return mf_ok_(mf_handleVerifyTeam_(payload));
      case 'saveClassGrouping':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleSaveClassGrouping_(payload));
      case 'getClassBoard':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleGetClassBoard_(payload));
      case 'addPointLog':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleAddPointLog_(payload));
      case 'revertPointLog':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleRevertPointLog_(payload));
      case 'uploadMilestone':
        mf_requireTeamOrTeacher_(auth, payload.teamId);
        return mf_ok_(mf_handleUploadMilestone_(payload));
      case 'updateTeamProfile':
        mf_requireTeamOrTeacher_(auth, payload.teamId);
        return mf_ok_(mf_handleUpdateTeamProfile_(payload));
      case 'getTeamPublic':
        return mf_ok_(mf_handleGetTeamPublic_(payload));
      case 'submitMarketReview':
        return mf_ok_(mf_handleSubmitMarketReview_(payload, auth));
      case 'getTeamContribForm':
        return mf_ok_(mf_handleGetTeamContribForm_(payload));
      case 'submitPeerContrib':
        return mf_ok_(mf_handleSubmitPeerContrib_(payload));
      case 'getTeamReport':
        mf_requireTeamOrTeacher_(auth, payload.teamId);
        return mf_ok_(mf_handleGetTeamReport_(payload));
      case 'getSemesterSummary':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleGetSemesterSummary_(payload));
      case 'updatePeerWeights':
        mf_requireTeacher_(auth);
        return mf_ok_(mf_handleUpdatePeerWeights_(payload));
      default:
        return mf_err_('ERR_UNKNOWN_ACTION', '未知的 MakerFlow API action: ' + action);
    }
  } catch (err) {
    if (err && err.code) return mf_err_(err.code, err.message);
    return mf_err_('ERR_INTERNAL', (err && err.message) || String(err));
  }
}

function mf_ok_(data) {
  return ContentService.createTextOutput(
    JSON.stringify({ ok: true, data: data, error: null })
  ).setMimeType(ContentService.MimeType.JSON);
}

function mf_err_(code, message) {
  return ContentService.createTextOutput(
    JSON.stringify({ ok: false, data: null, error: { code: code, message: message } })
  ).setMimeType(ContentService.MimeType.JSON);
}

function mf_throw_(code, message) {
  const err = new Error(message);
  err.code = code;
  throw err;
}

function mf_isValidTeacher_(auth) {
  if (!auth || auth.role !== 'teacher') return false;
  const pin = String(auth.token || '').trim();
  if (!pin) return false;
  const res = verifyTeacherPin(pin);
  return Boolean(res && res.success);
}

function mf_requireTeacher_(auth) {
  if (!mf_isValidTeacher_(auth)) {
    mf_throw_('ERR_UNAUTHORIZED', '教師權限驗證失敗，請輸入正確的成績系統 TEACHER_PIN');
  }
}

function mf_requireTeamOrTeacher_(auth, teamId) {
  if (mf_isValidTeacher_(auth)) return;
  if (!auth || auth.role !== 'team') {
    mf_throw_('ERR_UNAUTHORIZED', '請先登入小組或教師帳號');
  }
  const targetTeamId = String(teamId || auth.teamId || '').trim().toUpperCase();
  const passcode = String(auth.token || '').trim();
  if (!targetTeamId || !passcode) {
    mf_throw_('ERR_UNAUTHORIZED', '缺少小組編號或密碼');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
  const teams = mf_sheetToObjects_(teamsSheet);
  const team = teams.find((t) => String(t.TeamID).trim().toUpperCase() === targetTeamId);
  if (!team || String(team.Passcode).trim() !== passcode) {
    mf_throw_('ERR_UNAUTHORIZED', '小組編號或密碼錯誤');
  }
}

function mf_ensureSheet_(ss, sheetName) {
  const cols = MF_HEADERS[sheetName];
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, cols.length).setValues([cols]);
    sheet
      .getRange(1, 1, 1, cols.length)
      .setBackground('#0f766e')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.hideSheet();
    if (sheetName === MF_SHEET_NAMES.CONFIG) {
      sheet.getRange('A:B').setNumberFormat('@');
      MF_DEFAULT_CONFIG_ROWS.forEach((row) => sheet.appendRow(row));
    } else if (sheetName === MF_SHEET_NAMES.STUDENTS) {
      sheet.getRange('A:C').setNumberFormat('@');
      sheet.getRange('F:F').setNumberFormat('@');
    } else if (sheetName === MF_SHEET_NAMES.TEAMS) {
      sheet.getRange('A:B').setNumberFormat('@');
      sheet.getRange('H:H').setNumberFormat('@');
      sheet.getRange('N:N').setNumberFormat('@');
    } else if (sheetName === MF_SHEET_NAMES.REVIEWS) {
      sheet.getRange('O:P').setNumberFormat('@');
    }
  } else {
    mf_ensureHeaders_(sheet, cols);
    if (sheetName === MF_SHEET_NAMES.CONFIG) {
      const existing = mf_getConfigMap_(sheet);
      MF_DEFAULT_CONFIG_ROWS.forEach((row) => {
        if (!(row[0] in existing)) sheet.appendRow(row);
      });
    }
  }
  return sheet;
}

function mf_ensureHeaders_(sheet, requiredHeaders) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const existing = sheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map((h) => String(h || '').trim());
  let nextCol = existing.length;
  requiredHeaders.forEach((h) => {
    if (existing.indexOf(h) === -1) {
      nextCol++;
      sheet.getRange(1, nextCol).setValue(h).setFontWeight('bold');
      existing.push(h);
    }
  });
}

function mf_normalizeUnitId_(raw) {
  return String(raw || '').trim() || 'U1';
}

function mf_getFullConfig_(ss) {
  const cfgSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.CONFIG);
  const cfg = mf_getConfigMap_(cfgSheet);
  return {
    classes: mf_safeJson_(cfg.CLASSES, ['多元選修A']),
    units: mf_safeJson_(cfg.UNITS, MF_DEFAULT_UNITS),
    codeFormatHint: String(cfg.CODE_FORMAT_HINT || MF_DEFAULT_CODE_HINT).trim(),
    pointTags: mf_safeJson_(cfg.POINT_TAGS, []),
    marketRubric: mf_safeJson_(cfg.MARKET_RUBRIC, []),
    gradeWeights: Object.assign({}, MF_DEFAULT_GRADE_WEIGHTS, mf_safeJson_(cfg.GRADE_WEIGHTS, {})),
    scoreConfig: Object.assign({}, MF_DEFAULT_SCORE_CONFIG, mf_safeJson_(cfg.SCORE_CONFIG, {})),
  };
}

function mf_handleGetPublicConfig_() {
  const full = mf_getFullConfig_(SpreadsheetApp.getActiveSpreadsheet());
  return {
    classes: full.classes,
    units: full.units,
    codeFormatHint: full.codeFormatHint,
    pointTags: full.pointTags,
    marketRubric: full.marketRubric,
  };
}

function mf_handleVerifyTeacher_(payload) {
  const pin = String((payload && payload.pin) || '').trim();
  const check = verifyTeacherPin(pin);
  if (!check || !check.success) {
    mf_throw_('ERR_INVALID_PIN', (check && check.message) || '教師 PIN 碼錯誤');
  }
  const full = mf_getFullConfig_(SpreadsheetApp.getActiveSpreadsheet());
  return Object.assign({ verified: true }, full);
}

function mf_handleSaveCourseConfig_(payload) {
  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfgSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.CONFIG);
    const updates = {};

    if (Array.isArray(payload.classes)) {
      const cleaned = payload.classes.map((c) => String(c || '').trim()).filter(Boolean);
      if (!cleaned.length) mf_throw_('ERR_INVALID_INPUT', '至少需保留一個班級／課程');
      updates.CLASSES = JSON.stringify(Array.from(new Set(cleaned)));
    }
    if (Array.isArray(payload.units)) {
      const cleaned = payload.units
        .map((u, idx) => ({
          id: String((u && u.id) || 'U' + (idx + 1)).trim().replace(/\s+/g, '_'),
          name: String((u && u.name) || '單元 ' + (idx + 1)).trim(),
        }))
        .filter((u) => u.id && u.name);
      if (!cleaned.length) mf_throw_('ERR_INVALID_INPUT', '至少需保留一個專題單元');
      updates.UNITS = JSON.stringify(cleaned);
    }
    if (payload.codeFormatHint !== undefined) {
      updates.CODE_FORMAT_HINT = String(payload.codeFormatHint || '').trim() || MF_DEFAULT_CODE_HINT;
    }
    if (Array.isArray(payload.pointTags)) {
      const cleaned = payload.pointTags
        .map((t) => ({ label: String((t && t.label) || '').trim(), delta: Number(t && t.delta) }))
        .filter((t) => t.label && !isNaN(t.delta) && t.delta !== 0);
      updates.POINT_TAGS = JSON.stringify(cleaned);
    }
    if (Array.isArray(payload.marketRubric)) {
      const cleaned = payload.marketRubric
        .map((r, idx) => ({
          id: String((r && r.id) || 'c' + (idx + 1)).trim().replace(/[^a-zA-Z0-9_]/g, '') || 'c' + (idx + 1),
          label: String((r && r.label) || '').trim(),
          min: Number(r && r.min) || 1,
          max: Math.max(2, Number(r && r.max) || 10),
        }))
        .filter((r) => r.label);
      if (!cleaned.length) mf_throw_('ERR_INVALID_INPUT', '至少需保留一個評分規準');
      updates.MARKET_RUBRIC = JSON.stringify(cleaned);
    }
    if (payload.gradeWeights && typeof payload.gradeWeights === 'object') {
      updates.GRADE_WEIGHTS = JSON.stringify(payload.gradeWeights);
    }
    if (payload.scoreConfig && typeof payload.scoreConfig === 'object') {
      updates.SCORE_CONFIG = JSON.stringify(
        Object.assign({}, MF_DEFAULT_SCORE_CONFIG, payload.scoreConfig)
      );
    }
    mf_upsertConfigKeys_(cfgSheet, updates);
    return mf_getFullConfig_(ss);
  });
}

function mf_handleVerifyTeam_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  const passcode = String((payload && payload.passcode) || '').trim();
  if (!teamId || !passcode) mf_throw_('ERR_INVALID_INPUT', '請輸入小組編號與 4 碼密碼');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teams = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS));
  const team = teams.find((t) => String(t.TeamID).trim().toUpperCase() === teamId);
  if (!team || String(team.Passcode).trim() !== passcode) {
    mf_throw_('ERR_INVALID_PASSCODE', '小組編號或 4 碼密碼錯誤');
  }
  return mf_buildTeamReportData_(ss, team);
}

function mf_handleSaveClassGrouping_(payload) {
  const classId = String((payload && payload.classId) || '').trim();
  const unitId = mf_normalizeUnitId_(payload && payload.unitId);
  const inputTeams = (payload && payload.teams) || [];
  const inputStudents = (payload && payload.students) || [];

  if (!classId) mf_throw_('ERR_INVALID_INPUT', '缺少班級／課程代碼 classId');
  if (!Array.isArray(inputTeams) || !inputTeams.length) {
    mf_throw_('ERR_INVALID_INPUT', '至少需要一個組別');
  }

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
    const studentsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS);

    const existingTeams = mf_sheetToObjects_(teamsSheet);
    const existingStudents = mf_sheetToObjects_(studentsSheet);

    const otherTeams = existingTeams.filter(
      (t) => !(String(t.ClassID) === classId && mf_normalizeUnitId_(t.UnitID) === unitId)
    );
    const classTeamMap = {};
    existingTeams
      .filter((t) => String(t.ClassID) === classId && mf_normalizeUnitId_(t.UnitID) === unitId)
      .forEach((t) => {
        classTeamMap[String(t.TeamID).trim().toUpperCase()] = t;
      });

    const otherStudents = existingStudents.filter((s) => String(s.ClassID) !== classId);
    const classStudentMap = {};
    existingStudents
      .filter((s) => String(s.ClassID) === classId)
      .forEach((s) => {
        classStudentMap[String(s.StudentID).trim().toUpperCase()] = s;
      });

    const now = new Date().toISOString();
    const savedTeams = [];
    const rootFolder = mf_ensureRootDriveFolder_();
    const classFolder = rootFolder ? mf_getOrCreateSubfolder_(rootFolder, classId) : null;

    inputTeams.forEach((t, idx) => {
      const defaultTid =
        unitId === 'U1'
          ? classId + '-G' + String(idx + 1).padStart(2, '0')
          : classId + '-' + unitId + '-G' + String(idx + 1).padStart(2, '0');
      const teamId = String(t.teamId || defaultTid).trim().toUpperCase();
      const prev = classTeamMap[teamId];
      const passcode =
        prev && String(prev.Passcode).trim()
          ? String(prev.Passcode).trim()
          : String(Math.floor(1000 + Math.random() * 9000));

      let driveFolderId = prev ? String(prev.DriveFolderID || '') : '';
      if (!driveFolderId && classFolder) {
        driveFolderId = mf_getOrCreateSubfolder_(classFolder, teamId).getId();
      }

      savedTeams.push({
        TeamID: teamId,
        ClassID: classId,
        TeamName: String(t.teamName || '第 ' + (idx + 1) + ' 組').trim(),
        ProjectTitle: prev ? String(prev.ProjectTitle || '') : '',
        Intro: prev ? String(prev.Intro || '') : '',
        CoverPhotoID: prev ? String(prev.CoverPhotoID || '') : '',
        CoverPhotoURL: prev ? String(prev.CoverPhotoURL || '') : '',
        Passcode: passcode,
        TeamPoints: prev ? Number(prev.TeamPoints || 0) : 0,
        TeacherScore: prev && prev.TeacherScore !== '' ? Number(prev.TeacherScore) : '',
        MilestonesJSON: prev && prev.MilestonesJSON ? String(prev.MilestonesJSON) : '[]',
        DriveFolderID: driveFolderId,
        CreatedAt: prev && prev.CreatedAt ? String(prev.CreatedAt) : now,
        UnitID: unitId,
      });
    });

    const savedStudents = inputStudents.map((s) => {
      const rawCode = String(s.studentCode || s.code || s.seatNo || '').trim();
      const seatNo = Number.isFinite(Number(s.seatNo)) && Number(s.seatNo) > 0
        ? Number(s.seatNo)
        : (parseInt(rawCode.replace(/^\D+/, ''), 10) || 0);
      const studentCode = rawCode || String(seatNo);
      const studentId = String(s.studentId || classId + '::' + studentCode).trim();
      const prev = classStudentMap[studentId.toUpperCase()];

      return {
        StudentID: studentId,
        StudentCode: studentCode,
        ClassID: classId,
        SeatNo: seatNo,
        Name: String(s.name || '').trim(),
        TeamID: String(s.teamId || '').trim().toUpperCase(),
        PersonalBonus: prev ? Number(prev.PersonalBonus || 0) : 0,
        PeerWeight: prev && prev.PeerWeight !== '' ? Number(prev.PeerWeight) : 1.0,
        ReviewCount: prev ? Number(prev.ReviewCount || 0) : 0,
        UpdatedAt: now,
      };
    });

    mf_replaceRows_(teamsSheet, MF_HEADERS[MF_SHEET_NAMES.TEAMS], otherTeams.concat(savedTeams));
    mf_replaceRows_(studentsSheet, MF_HEADERS[MF_SHEET_NAMES.STUDENTS], otherStudents.concat(savedStudents));

    return {
      classId: classId,
      unitId: unitId,
      teams: savedTeams.map(mf_normTeam_),
      students: savedStudents.map(mf_normStudent_),
    };
  });
}

function mf_handleGetClassBoard_(payload) {
  const classId = String((payload && payload.classId) || '').trim();
  const unitId = mf_normalizeUnitId_(payload && payload.unitId);
  if (!classId) mf_throw_('ERR_INVALID_INPUT', '缺少 classId');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teams = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS))
    .filter((t) => String(t.ClassID) === classId && mf_normalizeUnitId_(t.UnitID) === unitId)
    .map(mf_normTeam_);
  const students = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS))
    .filter((s) => String(s.ClassID) === classId)
    .map(mf_normStudent_)
    .sort((a, b) => mf_naturalCmp_(a.studentCode, b.studentCode));
  const logs = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.POINT_LOGS))
    .filter((l) => String(l.ClassID) === classId && mf_normalizeUnitId_(l.UnitID) === unitId)
    .slice(-25)
    .reverse()
    .map(mf_normLog_);
  const reviews = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.REVIEWS))
    .filter((r) => String(r.ClassID) === classId && mf_normalizeUnitId_(r.UnitID) === unitId)
    .map(mf_normReview_);

  return { classId, unitId, teams, students, recentLogs: logs, reviews };
}

function mf_handleAddPointLog_(payload) {
  const classId = String((payload && payload.classId) || '').trim();
  const unitId = mf_normalizeUnitId_(payload && payload.unitId);
  const targetType = String((payload && payload.targetType) || '').trim().toUpperCase();
  const targetId = String((payload && payload.targetId) || '').trim();
  const tag = String((payload && payload.tag) || '課堂表現').trim();
  const delta = Number(payload && payload.delta);
  const note = String((payload && payload.note) || '').trim();

  if (!classId || !targetId || (targetType !== 'TEAM' && targetType !== 'STUDENT') || isNaN(delta)) {
    mf_throw_('ERR_INVALID_INPUT', '加扣分參數格式不正確');
  }

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date().toISOString();
    const logId = mf_genId_('LOG');
    let newScore = 0;

    if (targetType === 'TEAM') {
      const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
      const found = mf_findRow_(teamsSheet, 'TeamID', targetId);
      if (!found) mf_throw_('ERR_NOT_FOUND', '找不到組別: ' + targetId);
      newScore = Number(found.obj.TeamPoints || 0) + delta;
      mf_setCell_(teamsSheet, found.rowIndex, 'TeamPoints', newScore);
    } else {
      const studentsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS);
      const found = mf_findRow_(studentsSheet, 'StudentID', targetId);
      if (!found) mf_throw_('ERR_NOT_FOUND', '找不到學生: ' + targetId);
      newScore = Number(found.obj.PersonalBonus || 0) + delta;
      mf_setCell_(studentsSheet, found.rowIndex, 'PersonalBonus', newScore);
      mf_setCell_(studentsSheet, found.rowIndex, 'UpdatedAt', now);
    }

    const logSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.POINT_LOGS);
    mf_appendRow_(logSheet, {
      LogID: logId,
      Timestamp: now,
      ClassID: classId,
      TargetType: targetType,
      TargetID: targetId,
      Tag: tag,
      Delta: delta,
      Note: note,
      IsReverted: false,
      UnitID: unitId,
    });

    return {
      log: { logId, timestamp: now, classId, unitId, targetType, targetId, tag, delta, note, isReverted: false },
      newScore,
    };
  });
}

function mf_handleRevertPointLog_(payload) {
  const logId = String((payload && payload.logId) || '').trim();
  if (!logId) mf_throw_('ERR_INVALID_INPUT', '缺少 logId');

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.POINT_LOGS);
    const foundLog = mf_findRow_(logSheet, 'LogID', logId);
    if (!foundLog) mf_throw_('ERR_NOT_FOUND', '找不到該筆紀錄');
    if (String(foundLog.obj.IsReverted).toUpperCase() === 'TRUE') {
      mf_throw_('ERR_ALREADY_REVERTED', '此紀錄已經撤銷過了');
    }

    const delta = Number(foundLog.obj.Delta || 0);
    const targetType = String(foundLog.obj.TargetType);
    const targetId = String(foundLog.obj.TargetID);
    const now = new Date().toISOString();
    let newScore = 0;

    if (targetType === 'TEAM') {
      const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
      const foundTeam = mf_findRow_(teamsSheet, 'TeamID', targetId);
      if (foundTeam) {
        newScore = Number(foundTeam.obj.TeamPoints || 0) - delta;
        mf_setCell_(teamsSheet, foundTeam.rowIndex, 'TeamPoints', newScore);
      }
    } else {
      const studentsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS);
      const foundStu = mf_findRow_(studentsSheet, 'StudentID', targetId);
      if (foundStu) {
        newScore = Number(foundStu.obj.PersonalBonus || 0) - delta;
        mf_setCell_(studentsSheet, foundStu.rowIndex, 'PersonalBonus', newScore);
        mf_setCell_(studentsSheet, foundStu.rowIndex, 'UpdatedAt', now);
      }
    }
    mf_setCell_(logSheet, foundLog.rowIndex, 'IsReverted', true);
    return { logId, targetType, targetId, revertedDelta: -delta, newScore };
  });
}

function mf_handleUploadMilestone_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  const caption = String((payload && payload.caption) || '').trim();
  const imageBase64 = String((payload && payload.imageBase64) || '').trim();
  if (!teamId || !imageBase64) mf_throw_('ERR_INVALID_INPUT', '請提供小組編號與進度照片');

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
    const found = mf_findRow_(teamsSheet, 'TeamID', teamId);
    if (!found) mf_throw_('ERR_NOT_FOUND', '找不到組別: ' + teamId);

    const folder = mf_ensureTeamDriveFolder_(teamsSheet, found);
    const upload = mf_saveBase64Image_(folder, imageBase64, teamId + '_milestone_' + Date.now() + '.jpg');
    const milestones = mf_safeJson_(found.obj.MilestonesJSON, []);
    const newItem = { date: new Date().toISOString(), caption: caption || '開發進度紀錄', photoId: upload.fileId, photoUrl: upload.url };
    milestones.push(newItem);
    mf_setCell_(teamsSheet, found.rowIndex, 'MilestonesJSON', JSON.stringify(milestones));
    return { teamId, milestone: newItem, milestones };
  });
}

function mf_handleUpdateTeamProfile_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  const teamName = String((payload && payload.teamName) || '').trim();
  const projectTitle = String((payload && payload.projectTitle) || '').trim();
  const intro = String((payload && payload.intro) || '').trim().slice(0, 300);
  const coverBase64 = String((payload && payload.coverBase64) || '').trim();
  if (!teamId) mf_throw_('ERR_INVALID_INPUT', '缺少 teamId');

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
    const found = mf_findRow_(teamsSheet, 'TeamID', teamId);
    if (!found) mf_throw_('ERR_NOT_FOUND', '找不到組別: ' + teamId);

    if (teamName) mf_setCell_(teamsSheet, found.rowIndex, 'TeamName', teamName);
    mf_setCell_(teamsSheet, found.rowIndex, 'ProjectTitle', projectTitle);
    mf_setCell_(teamsSheet, found.rowIndex, 'Intro', intro);

    if (coverBase64) {
      const oldCoverId = String(found.obj.CoverPhotoID || '').trim();
      const folder = mf_ensureTeamDriveFolder_(teamsSheet, found);
      const upload = mf_saveBase64Image_(folder, coverBase64, teamId + '_cover_' + Date.now() + '.jpg');
      mf_setCell_(teamsSheet, found.rowIndex, 'CoverPhotoID', upload.fileId);
      mf_setCell_(teamsSheet, found.rowIndex, 'CoverPhotoURL', upload.url);
      if (oldCoverId && oldCoverId !== upload.fileId) {
        try { DriveApp.getFileById(oldCoverId).setTrashed(true); } catch (e) {}
      }
    }
    const refreshed = mf_findRow_(teamsSheet, 'TeamID', teamId);
    return { team: mf_normTeam_(refreshed.obj) };
  });
}

function mf_handleGetTeamPublic_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  if (!teamId) mf_throw_('ERR_INVALID_INPUT', '缺少組別編號 teamId');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teams = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS));
  const team = teams.find((t) => String(t.TeamID).trim().toUpperCase() === teamId);
  if (!team) mf_throw_('ERR_NOT_FOUND', '找不到攤位：' + teamId);

  const classId = String(team.ClassID);
  const fullCfg = mf_getFullConfig_(ss);
  const classRoster = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS))
    .filter((s) => String(s.ClassID) === classId)
    .map((s) => ({
      studentId: String(s.StudentID || ''),
      studentCode: String(s.StudentCode || s.SeatNo || '').trim(),
      seatNo: Number(s.SeatNo || 0),
      name: String(s.Name || ''),
      teamId: String(s.TeamID || '').trim().toUpperCase(),
    }))
    .sort((a, b) => mf_naturalCmp_(a.studentCode, b.studentCode));

  return {
    teamId: String(team.TeamID),
    classId: classId,
    unitId: mf_normalizeUnitId_(team.UnitID),
    teamName: String(team.TeamName || ''),
    projectTitle: String(team.ProjectTitle || ''),
    intro: String(team.Intro || ''),
    coverPhotoUrl: String(team.CoverPhotoURL || ''),
    codeFormatHint: fullCfg.codeFormatHint,
    marketRubric: fullCfg.marketRubric,
    classRoster: classRoster,
    members: classRoster.filter((s) => s.teamId === teamId),
  };
}

function mf_handleSubmitMarketReview_(payload, auth) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  const reviewerStudentId = String((payload && payload.reviewerStudentId) || '').trim();
  const reviewerCodeInput = String((payload && payload.reviewerCode) || '').trim();
  let reviewerName = String((payload && payload.reviewerName) || '').trim();
  let type = String((payload && payload.type) || 'PEER').trim().toUpperCase();
  const scores = (payload && payload.scores) || {};
  const praise = String((payload && payload.praise) || '').trim();
  const suggestion = String((payload && payload.suggestion) || '').trim();
  const photoBase64 = String((payload && payload.photoBase64) || '').trim();
  const deviceHash = String((payload && payload.deviceHash) || '').trim();
  const isTeacherCaller = mf_isValidTeacher_(auth);

  if (!teamId) mf_throw_('ERR_INVALID_INPUT', '缺少組別編號 teamId');
  if (type === 'TEACHER' && !isTeacherCaller) {
    mf_throw_('ERR_UNAUTHORIZED', '教師評分模式需先驗證成績系統 TEACHER_PIN');
  }
  if (!['SELF', 'PEER', 'TEACHER'].includes(type)) {
    mf_throw_('ERR_INVALID_INPUT', '評分類型必須為 SELF、PEER 或 TEACHER');
  }
  if (praise.length < 5) mf_throw_('ERR_INVALID_INPUT', '讚美與亮點回饋至少需填寫 5 個字');

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
    const studentsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS);
    const reviewSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.REVIEWS);

    const foundTeam = mf_findRow_(teamsSheet, 'TeamID', teamId);
    if (!foundTeam) mf_throw_('ERR_NOT_FOUND', '找不到被評組別: ' + teamId);

    const classId = String(foundTeam.obj.ClassID);
    const unitId = mf_normalizeUnitId_((payload && payload.unitId) || foundTeam.obj.UnitID);

    // 依 studentId 或跨班 studentCode 反查名冊，自動鎖定 SELF / PEER
    let lockedStudentId = '';
    let lockedCode = reviewerCodeInput;
    if (type !== 'TEACHER') {
      const classStudents = mf_sheetToObjects_(studentsSheet).filter((s) => String(s.ClassID) === classId);
      let matched = null;
      if (reviewerStudentId) {
        matched = classStudents.find((s) => String(s.StudentID).trim() === reviewerStudentId);
      } else if (reviewerCodeInput) {
        const needle = reviewerCodeInput.toUpperCase();
        matched = classStudents.find(
          (s) => String(s.StudentCode || s.SeatNo || '').trim().toUpperCase() === needle
        );
      }
      if (matched) {
        lockedStudentId = String(matched.StudentID);
        lockedCode = String(matched.StudentCode || matched.SeatNo || '').trim();
        type = String(matched.TeamID || '').trim().toUpperCase() === teamId ? 'SELF' : 'PEER';
        reviewerName = lockedCode + ' ' + String(matched.Name);
      }
    }

    if (!reviewerName && type === 'TEACHER') reviewerName = '教師評分';
    if (!reviewerName && lockedCode) reviewerName = lockedCode;
    if (!reviewerName) mf_throw_('ERR_INVALID_INPUT', '請輸入學生代碼或姓名');

    const fullCfg = mf_getFullConfig_(ss);
    const rubric = fullCfg.marketRubric;
    let sumScore = 0;
    let sumMax = 0;
    const sanitizedScores = {};
    rubric.forEach((item) => {
      const min = Number(item.min || 1);
      const max = Number(item.max || 10);
      const raw = Number(scores[item.id]);
      const clamped = isNaN(raw) ? min : Math.max(min, Math.min(max, raw));
      sanitizedScores[item.id] = clamped;
      sumScore += clamped;
      sumMax += max;
    });
    const totalScore = sumMax > 0 ? Math.round((sumScore / sumMax) * 1000) / 10 : 0;

    let photoId = '';
    let photoUrl = '';
    if (photoBase64) {
      const folder = mf_ensureTeamDriveFolder_(teamsSheet, foundTeam);
      const upload = mf_saveBase64Image_(folder, photoBase64, teamId + '_review_' + Date.now() + '.jpg');
      photoId = upload.fileId;
      photoUrl = upload.url;
    }

    const now = new Date().toISOString();
    const reviewerKey = (lockedStudentId || lockedCode || reviewerName).trim().toUpperCase();
    const headers = mf_getHeaders_(reviewSheet);
    const lastRow = reviewSheet.getLastRow();
    let existingRowIndex = -1;
    let existingObj = null;

    if (lastRow >= 2) {
      const values = reviewSheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
      for (let i = 0; i < values.length; i++) {
        const obj = mf_rowToObj_(headers, values[i]);
        const rUnit = mf_normalizeUnitId_(obj.UnitID);
        const rTeam = String(obj.TeamID || '').trim().toUpperCase();
        const rType = String(obj.Type || 'PEER').trim().toUpperCase();
        const rKey = String(obj.ReviewerStudentID || obj.ReviewerCode || obj.ReviewerName || '').trim().toUpperCase();
        if (rUnit === unitId && rTeam === teamId && rType === type && rKey === reviewerKey) {
          existingRowIndex = i + 2;
          existingObj = obj;
          break;
        }
      }
    }

    let reviewId = mf_genId_('REV');
    let isUpdated = false;
    const rowData = {
      ReviewID: reviewId,
      Timestamp: now,
      ClassID: classId,
      TeamID: teamId,
      ReviewerName: reviewerName,
      Type: type,
      ScoresJSON: JSON.stringify(sanitizedScores),
      TotalScore: totalScore,
      Praise: praise,
      Suggestion: suggestion,
      PhotoID: photoId,
      PhotoURL: photoUrl,
      DeviceHash: deviceHash,
      UnitID: unitId,
      ReviewerStudentID: lockedStudentId,
      ReviewerCode: lockedCode,
    };

    if (existingRowIndex !== -1) {
      rowData.ReviewID = String(existingObj.ReviewID || reviewId);
      reviewId = rowData.ReviewID;
      if (!photoUrl) {
        rowData.PhotoID = String(existingObj.PhotoID || '');
        rowData.PhotoURL = String(existingObj.PhotoURL || '');
      }
      isUpdated = true;
      mf_writeRow_(reviewSheet, existingRowIndex, rowData);
    } else {
      mf_appendRow_(reviewSheet, rowData);
    }

    let syncedTeacherScore = null;
    if (type === 'TEACHER' && fullCfg.scoreConfig.autoSyncTeacherScore !== false) {
      const tRevs = mf_sheetToObjects_(reviewSheet).filter(
        (r) =>
          mf_normalizeUnitId_(r.UnitID) === unitId &&
          String(r.TeamID || '').trim().toUpperCase() === teamId &&
          String(r.Type || '').trim().toUpperCase() === 'TEACHER'
      );
      if (tRevs.length) {
        syncedTeacherScore = Math.round((tRevs.reduce((s, r) => s + Number(r.TotalScore || 0), 0) / tRevs.length) * 10) / 10;
        mf_setCell_(teamsSheet, foundTeam.rowIndex, 'TeacherScore', syncedTeacherScore);
      }
    }

    if (type === 'PEER') mf_recalcReviewCounts_(ss, classId, unitId);

    return {
      reviewId,
      timestamp: now,
      teamId,
      unitId,
      type,
      reviewerName,
      reviewerCode: lockedCode,
      totalScore,
      photoUrl: rowData.PhotoURL,
      isUpdated,
      syncedTeacherScore,
    };
  });
}

function mf_handleGetTeamContribForm_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  if (!teamId) mf_throw_('ERR_INVALID_INPUT', '缺少 teamId');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const team = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS))
    .find((t) => String(t.TeamID).trim().toUpperCase() === teamId);
  if (!team) mf_throw_('ERR_NOT_FOUND', '找不到組別');
  const unitId = mf_normalizeUnitId_((payload && payload.unitId) || team.UnitID);
  const members = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS))
    .filter((s) => String(s.TeamID).trim().toUpperCase() === teamId)
    .map((s) => ({
      studentId: String(s.StudentID || ''),
      studentCode: String(s.StudentCode || s.SeatNo || '').trim(),
      seatNo: Number(s.SeatNo || 0),
      name: String(s.Name || ''),
      teamId,
    }))
    .sort((a, b) => mf_naturalCmp_(a.studentCode, b.studentCode));
  const entries = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.PEER_CONTRIB))
    .filter((e) => mf_normalizeUnitId_(e.UnitID) === unitId && String(e.TeamID).trim().toUpperCase() === teamId)
    .map(mf_normContrib_);
  return { team: mf_normTeam_(team), unitId, members, entries };
}

function mf_handleSubmitPeerContrib_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  const raterStudentId = String((payload && payload.raterStudentId) || '').trim();
  const ratings = (payload && payload.ratings) || [];
  const deviceHash = String((payload && payload.deviceHash) || '').trim();
  if (!teamId || !raterStudentId || !Array.isArray(ratings) || !ratings.length) {
    mf_throw_('ERR_INVALID_INPUT', '請選擇你的代碼姓名並填寫組內貢獻評分');
  }

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const contribSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.PEER_CONTRIB);
    const team = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS))
      .find((t) => String(t.TeamID).trim().toUpperCase() === teamId);
    if (!team) mf_throw_('ERR_NOT_FOUND', '找不到組別');
    const classId = String(team.ClassID);
    const unitId = mf_normalizeUnitId_((payload && payload.unitId) || team.UnitID);
    const students = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS));
    const map = {};
    students.filter((s) => String(s.TeamID).trim().toUpperCase() === teamId).forEach((s) => (map[String(s.StudentID)] = s));
    const rater = map[raterStudentId];
    if (!rater) mf_throw_('ERR_INVALID_INPUT', '評分者不屬於此組別');

    const now = new Date().toISOString();
    const otherRows = mf_sheetToObjects_(contribSheet).filter(
      (r) => !(mf_normalizeUnitId_(r.UnitID) === unitId && String(r.TeamID).trim().toUpperCase() === teamId && String(r.RaterStudentID).trim() === raterStudentId)
    );
    const saved = [];
    ratings.forEach((item) => {
      const target = map[String((item && item.targetStudentId) || '').trim()];
      if (!target) return;
      const rCode = String(rater.StudentCode || rater.SeatNo || '').trim();
      const tCode = String(target.StudentCode || target.SeatNo || '').trim();
      saved.push({
        EntryID: mf_genId_('PC'),
        Timestamp: now,
        ClassID: classId,
        UnitID: unitId,
        TeamID: teamId,
        RaterStudentID: raterStudentId,
        RaterName: rCode + ' ' + String(rater.Name),
        TargetStudentID: String(target.StudentID),
        TargetName: tCode + ' ' + String(target.Name),
        Score: Math.max(1, Math.min(5, Math.round(Number(item.score) * 2) / 2 || 3)),
        Comment: String((item && item.comment) || '').trim().slice(0, 200),
        DeviceHash: deviceHash,
      });
    });
    if (!saved.length) mf_throw_('ERR_INVALID_INPUT', '沒有有效的隊友評分紀錄');
    mf_replaceRows_(contribSheet, MF_HEADERS[MF_SHEET_NAMES.PEER_CONTRIB], otherRows.concat(saved));
    return { teamId, unitId, raterStudentId, savedCount: saved.length, entries: saved.map(mf_normContrib_) };
  });
}

function mf_handleGetTeamReport_(payload) {
  const teamId = String((payload && payload.teamId) || '').trim().toUpperCase();
  if (!teamId) mf_throw_('ERR_INVALID_INPUT', '缺少 teamId');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const team = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS))
    .find((t) => String(t.TeamID).trim().toUpperCase() === teamId);
  if (!team) mf_throw_('ERR_NOT_FOUND', '找不到組別: ' + teamId);
  return mf_buildTeamReportData_(ss, team);
}

function mf_buildTeamReportData_(ss, teamObj) {
  const team = mf_normTeam_(teamObj);
  const unitId = team.unitId || 'U1';
  const fullCfg = mf_getFullConfig_(ss);
  const rubric = fullCfg.marketRubric;

  const members = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS))
    .filter((s) => String(s.TeamID).trim().toUpperCase() === team.teamId)
    .map(mf_normStudent_)
    .sort((a, b) => mf_naturalCmp_(a.studentCode, b.studentCode));

  const memberIds = {};
  members.forEach((s) => (memberIds[s.studentId] = true));

  const pointLogs = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.POINT_LOGS))
    .filter(
      (l) =>
        mf_normalizeUnitId_(l.UnitID) === unitId &&
        ((String(l.TargetType) === 'TEAM' && String(l.TargetID).toUpperCase() === team.teamId) ||
          (String(l.TargetType) === 'STUDENT' && memberIds[String(l.TargetID)]))
    )
    .reverse()
    .map(mf_normLog_);

  const reviews = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.REVIEWS))
    .filter((r) => mf_normalizeUnitId_(r.UnitID) === unitId && String(r.TeamID).trim().toUpperCase() === team.teamId)
    .reverse()
    .map(mf_normReview_);

  const contribEntries = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.PEER_CONTRIB))
    .filter((e) => mf_normalizeUnitId_(e.UnitID) === unitId && String(e.TeamID).trim().toUpperCase() === team.teamId)
    .map(mf_normContrib_);

  const selfReviews = reviews.filter((r) => r.type === 'SELF');
  const peerReviews = reviews.filter((r) => r.type === 'PEER');
  const teacherReviews = reviews.filter((r) => r.type === 'TEACHER');
  const calcAvg = (list) => {
    const out = {};
    rubric.forEach((item) => {
      out[item.id] = list.length
        ? Math.round((list.reduce((s, r) => s + Number((r.scores && r.scores[item.id]) || 0), 0) / list.length) * 100) / 100
        : 0;
    });
    return out;
  };
  const avgTot = (list) => (list.length ? Math.round((list.reduce((s, r) => s + Number(r.totalScore || 0), 0) / list.length) * 10) / 10 : 0);

  return {
    team,
    members,
    pointLogs,
    marketRubric: rubric,
    reviews,
    contribEntries,
    stats: {
      selfCount: selfReviews.length,
      peerCount: peerReviews.length,
      teacherCount: teacherReviews.length,
      selfTotalAvg: avgTot(selfReviews),
      peerTotalAvg: avgTot(peerReviews),
      teacherTotalAvg: avgTot(teacherReviews),
      selfRubricAvg: calcAvg(selfReviews),
      peerRubricAvg: calcAvg(peerReviews),
      teacherRubricAvg: calcAvg(teacherReviews),
    },
  };
}

function mf_handleGetSemesterSummary_(payload) {
  const classId = String((payload && payload.classId) || '').trim();
  const unitId = mf_normalizeUnitId_(payload && payload.unitId);
  if (!classId) mf_throw_('ERR_INVALID_INPUT', '缺少 classId');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fullCfg = mf_getFullConfig_(ss);
  const teams = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS))
    .filter((t) => String(t.ClassID) === classId && mf_normalizeUnitId_(t.UnitID) === unitId)
    .map(mf_normTeam_);
  const students = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS))
    .filter((s) => String(s.ClassID) === classId)
    .map(mf_normStudent_)
    .sort((a, b) => mf_naturalCmp_(a.studentCode, b.studentCode));
  const reviews = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.REVIEWS))
    .filter((r) => String(r.ClassID) === classId && mf_normalizeUnitId_(r.UnitID) === unitId)
    .map(mf_normReview_);
  const contribEntries = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.PEER_CONTRIB))
    .filter((e) => String(e.ClassID) === classId && mf_normalizeUnitId_(e.UnitID) === unitId)
    .map(mf_normContrib_);

  const teamReviewStats = {};
  teams.forEach((t) => {
    const tr = reviews.filter((r) => r.teamId === t.teamId);
    const peer = tr.filter((r) => r.type === 'PEER');
    const self = tr.filter((r) => r.type === 'SELF');
    const teacher = tr.filter((r) => r.type === 'TEACHER');
    const avg = (a) => (a.length ? Math.round((a.reduce((s, r) => s + r.totalScore, 0) / a.length) * 10) / 10 : 0);
    teamReviewStats[t.teamId] = {
      peerCount: peer.length,
      selfCount: self.length,
      teacherCount: teacher.length,
      peerAvg: avg(peer),
      selfAvg: avg(self),
      teacherReviewAvg: avg(teacher),
    };
  });

  const contribAvgMap = {};
  const suggestedPeerWeightMap = {};
  const contribRaters = {};
  contribEntries.forEach((e) => (contribRaters[e.raterStudentId] = true));

  teams.forEach((t) => {
    const members = students.filter((s) => s.teamId === t.teamId);
    const tEntries = contribEntries.filter((e) => e.teamId === t.teamId);
    const perStu = {};
    const vals = [];
    members.forEach((m) => {
      const rec = tEntries.filter((e) => e.targetStudentId === m.studentId);
      if (rec.length) {
        const a = rec.reduce((s, e) => s + Number(e.score || 0), 0) / rec.length;
        perStu[m.studentId] = Math.round(a * 100) / 100;
        contribAvgMap[m.studentId] = perStu[m.studentId];
        vals.push(a);
      }
    });
    if (vals.length) {
      const mean = vals.reduce((s, v) => s + v, 0) / vals.length;
      members.forEach((m) => {
        if (perStu[m.studentId] !== undefined && mean > 0) {
          suggestedPeerWeightMap[m.studentId] = Math.max(0.6, Math.min(1.2, Math.round((perStu[m.studentId] / mean) * 20) / 20));
        }
      });
    }
  });

  const peerByStu = {};
  reviews.filter((r) => r.type === 'PEER' && r.reviewerStudentId).forEach((r) => {
    peerByStu[r.reviewerStudentId] = (peerByStu[r.reviewerStudentId] || 0) + 1;
  });

  return {
    classId,
    unitId,
    gradeWeights: fullCfg.gradeWeights,
    scoreConfig: fullCfg.scoreConfig,
    marketRubric: fullCfg.marketRubric,
    codeFormatHint: fullCfg.codeFormatHint,
    teams,
    students,
    reviews,
    teamReviewStats,
    contribEntries,
    contribAvgMap,
    suggestedPeerWeightMap,
    unreviewedStudents: students.filter((s) => (peerByStu[s.studentId] !== undefined ? peerByStu[s.studentId] === 0 : s.reviewCount === 0)),
    uncontribStudents: students.filter((s) => !contribRaters[s.studentId]),
  };
}

function mf_handleUpdatePeerWeights_(payload) {
  const updates = (payload && payload.updates) || [];
  const teamUpdates = (payload && payload.teamUpdates) || [];
  const gradeWeights = payload && payload.gradeWeights;
  const scoreConfig = payload && payload.scoreConfig;

  return mf_withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const studentsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS);
    const teamsSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.TEAMS);
    const cfgSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.CONFIG);
    const now = new Date().toISOString();

    const stuMap = {};
    const teamMap = {};
    teamUpdates.forEach((tu) => {
      if (tu.teamId && tu.teacherScore !== undefined && tu.teacherScore !== '') {
        teamMap[String(tu.teamId).trim().toUpperCase()] = Math.max(0, Math.min(100, Math.round(Number(tu.teacherScore) * 10) / 10));
      }
    });
    updates.forEach((u) => {
      const sid = String(u.studentId || '').trim().toUpperCase();
      if (!sid) return;
      if (u.peerWeight !== undefined && u.peerWeight !== '') {
        stuMap[sid] = Math.round(Math.max(0.5, Math.min(1.2, Number(u.peerWeight))) * 100) / 100;
      }
    });

    let updatedStudents = 0;
    if (Object.keys(stuMap).length && studentsSheet.getLastRow() >= 2) {
      const sh = mf_getHeaders_(studentsSheet);
      const idIdx = sh.indexOf('StudentID');
      const pwIdx = sh.indexOf('PeerWeight');
      const upIdx = sh.indexOf('UpdatedAt');
      const range = studentsSheet.getRange(2, 1, studentsSheet.getLastRow() - 1, sh.length);
      const vals = range.getValues();
      for (let i = 0; i < vals.length; i++) {
        const sid = String(vals[i][idIdx] || '').trim().toUpperCase();
        if (sid in stuMap) {
          vals[i][pwIdx] = stuMap[sid];
          if (upIdx !== -1) vals[i][upIdx] = now;
          updatedStudents++;
        }
      }
      range.setValues(vals);
    }

    let updatedTeams = 0;
    if (Object.keys(teamMap).length && teamsSheet.getLastRow() >= 2) {
      const th = mf_getHeaders_(teamsSheet);
      const idIdx = th.indexOf('TeamID');
      const tsIdx = th.indexOf('TeacherScore');
      const range = teamsSheet.getRange(2, 1, teamsSheet.getLastRow() - 1, th.length);
      const vals = range.getValues();
      for (let i = 0; i < vals.length; i++) {
        const tid = String(vals[i][idIdx] || '').trim().toUpperCase();
        if (tid in teamMap) {
          vals[i][tsIdx] = teamMap[tid];
          updatedTeams++;
        }
      }
      range.setValues(vals);
    }

    const cfgUpdates = {};
    if (gradeWeights && typeof gradeWeights === 'object') cfgUpdates.GRADE_WEIGHTS = JSON.stringify(gradeWeights);
    if (scoreConfig && typeof scoreConfig === 'object') {
      cfgUpdates.SCORE_CONFIG = JSON.stringify(Object.assign({}, MF_DEFAULT_SCORE_CONFIG, scoreConfig));
    }
    if (Object.keys(cfgUpdates).length) mf_upsertConfigKeys_(cfgSheet, cfgUpdates);

    return { updatedStudents, updatedTeams };
  });
}

// ---------- Drive 與底層工具 ----------

function mf_ensureRootDriveFolder_() {
  try {
    const base = getExamStorageFolder_().folder;
    return mf_getOrCreateSubfolder_(base, 'MakerFlow_Photos');
  } catch (e) {
    const existing = DriveApp.getRootFolder().getFoldersByName('MakerFlow_Photos');
    return existing.hasNext() ? existing.next() : DriveApp.getRootFolder().createFolder('MakerFlow_Photos');
  }
}

function mf_ensureTeamDriveFolder_(teamsSheet, foundTeam) {
  const existingId = String(foundTeam.obj.DriveFolderID || '').trim();
  if (existingId) {
    try { return DriveApp.getFolderById(existingId); } catch (e) {}
  }
  const root = mf_ensureRootDriveFolder_();
  const classFolder = mf_getOrCreateSubfolder_(root, String(foundTeam.obj.ClassID));
  const teamFolder = mf_getOrCreateSubfolder_(classFolder, String(foundTeam.obj.TeamID));
  mf_setCell_(teamsSheet, foundTeam.rowIndex, 'DriveFolderID', teamFolder.getId());
  return teamFolder;
}

function mf_getOrCreateSubfolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function mf_saveBase64Image_(folder, base64Input, fileName) {
  let mimeType = 'image/jpeg';
  let pure = base64Input;
  const m = base64Input.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (m) { mimeType = m[1]; pure = m[2]; }
  const blob = Utilities.newBlob(Utilities.base64Decode(pure), mimeType, fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const id = file.getId();
  return { fileId: id, url: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1000' };
}

function mf_recalcReviewCounts_(ss, classId, unitId) {
  const stuSheet = mf_ensureSheet_(ss, MF_SHEET_NAMES.STUDENTS);
  if (stuSheet.getLastRow() < 2) return;
  const reviews = mf_sheetToObjects_(mf_ensureSheet_(ss, MF_SHEET_NAMES.REVIEWS)).filter(
    (r) => String(r.ClassID) === classId && mf_normalizeUnitId_(r.UnitID) === unitId && String(r.Type || '').toUpperCase() === 'PEER'
  );
  const countById = {};
  reviews.forEach((r) => {
    const sid = String(r.ReviewerStudentID || '').trim();
    if (sid) countById[sid] = (countById[sid] || 0) + 1;
  });
  const sh = mf_getHeaders_(stuSheet);
  const classIdx = sh.indexOf('ClassID');
  const idIdx = sh.indexOf('StudentID');
  const cntIdx = sh.indexOf('ReviewCount');
  const range = stuSheet.getRange(2, 1, stuSheet.getLastRow() - 1, sh.length);
  const vals = range.getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][classIdx]) !== classId) continue;
    vals[i][cntIdx] = countById[String(vals[i][idIdx] || '').trim()] || 0;
  }
  range.setValues(vals);
}

function mf_withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) mf_throw_('ERR_LOCK_TIMEOUT', '目前寫入人數較多，請稍後重試');
  try { return fn(); } finally { lock.releaseLock(); }
}

function mf_getConfigMap_(sheet) {
  const map = {};
  mf_sheetToObjects_(sheet).forEach((r) => { if (r.Key) map[String(r.Key).trim()] = r.Value; });
  return map;
}

function mf_upsertConfigKeys_(sheet, keyValMap) {
  const lastRow = sheet.getLastRow();
  const keysMap = {};
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach((r, idx) => {
      const k = String(r[0] || '').trim();
      if (k) keysMap[k] = idx + 2;
    });
  }
  Object.keys(keyValMap).forEach((k) => {
    const v = String(keyValMap[k]);
    if (keysMap[k]) sheet.getRange(keysMap[k], 2).setNumberFormat('@').setValue(v);
    else sheet.appendRow([k, v, '']);
  });
}

function mf_getHeaders_(sheet) {
  return sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map((h) => String(h || '').trim());
}

function mf_rowToObj_(headers, row) {
  const o = {};
  headers.forEach((h, c) => (o[h] = row[c]));
  return o;
}

function mf_setCell_(sheet, rowIdx, header, value) {
  const idx = mf_getHeaders_(sheet).indexOf(header);
  if (idx !== -1) sheet.getRange(rowIdx, idx + 1).setValue(value);
}

function mf_appendRow_(sheet, obj) {
  const h = mf_getHeaders_(sheet);
  sheet.appendRow(h.map((k) => (obj[k] !== undefined && obj[k] !== null ? obj[k] : '')));
}

function mf_writeRow_(sheet, rowIdx, obj) {
  const h = mf_getHeaders_(sheet);
  sheet.getRange(rowIdx, 1, 1, h.length).setValues([h.map((k) => (obj[k] !== undefined && obj[k] !== null ? obj[k] : ''))]);
}

function mf_sheetToObjects_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const vals = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const h = vals[0].map((x) => String(x || '').trim());
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    if (vals[r].every((c) => c === '' || c === null)) continue;
    out.push(mf_rowToObj_(h, vals[r]));
  }
  return out;
}

function mf_findRow_(sheet, keyCol, keyVal) {
  if (!sheet || sheet.getLastRow() < 2) return null;
  const vals = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const h = vals[0].map((x) => String(x || '').trim());
  const idx = h.indexOf(keyCol);
  if (idx === -1) return null;
  const target = String(keyVal).trim().toUpperCase();
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][idx]).trim().toUpperCase() === target) {
      return { rowIndex: r + 1, obj: mf_rowToObj_(h, vals[r]) };
    }
  }
  return null;
}

function mf_replaceRows_(sheet, headers, objRows) {
  mf_ensureHeaders_(sheet, headers);
  const active = mf_getHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, active.length).clearContent();
  if (!objRows.length) return;
  const matrix = objRows.map((o) => active.map((k) => (o[k] !== undefined && o[k] !== null ? o[k] : '')));
  sheet.getRange(2, 1, matrix.length, active.length).setValues(matrix);
}

function mf_naturalCmp_(a, b) {
  return String(a || '').localeCompare(String(b || ''), 'zh-Hant', { numeric: true, sensitivity: 'base' });
}

function mf_genId_(prefix) {
  return prefix + '-' + Date.now() + '-' + Math.random().toString(36).substring(2, 7).toUpperCase();
}

function mf_safeJson_(str, fallback) {
  if (typeof str !== 'string') return str || fallback;
  if (!str.trim()) return fallback;
  try { return JSON.parse(str); } catch (e) { return fallback; }
}

function mf_normTeam_(t) {
  return {
    teamId: String(t.TeamID || ''),
    classId: String(t.ClassID || ''),
    unitId: mf_normalizeUnitId_(t.UnitID),
    teamName: String(t.TeamName || ''),
    projectTitle: String(t.ProjectTitle || ''),
    intro: String(t.Intro || ''),
    coverPhotoId: String(t.CoverPhotoID || ''),
    coverPhotoUrl: String(t.CoverPhotoURL || ''),
    passcode: String(t.Passcode || ''),
    teamPoints: Number(t.TeamPoints || 0),
    teacherScore: t.TeacherScore === '' || t.TeacherScore === null ? '' : Number(t.TeacherScore),
    milestones: mf_safeJson_(t.MilestonesJSON, []),
    driveFolderId: String(t.DriveFolderID || ''),
    createdAt: String(t.CreatedAt || ''),
  };
}

function mf_normStudent_(s) {
  return {
    studentId: String(s.StudentID || ''),
    studentCode: String(s.StudentCode || s.SeatNo || '').trim(),
    classId: String(s.ClassID || ''),
    seatNo: Number(s.SeatNo || 0),
    name: String(s.Name || ''),
    teamId: String(s.TeamID || ''),
    personalBonus: Number(s.PersonalBonus || 0),
    peerWeight: s.PeerWeight === '' || s.PeerWeight === null ? 1.0 : Number(s.PeerWeight),
    reviewCount: Number(s.ReviewCount || 0),
    updatedAt: String(s.UpdatedAt || ''),
  };
}

function mf_normLog_(l) {
  return {
    logId: String(l.LogID || ''),
    timestamp: String(l.Timestamp || ''),
    classId: String(l.ClassID || ''),
    unitId: mf_normalizeUnitId_(l.UnitID),
    targetType: String(l.TargetType || ''),
    targetId: String(l.TargetID || ''),
    tag: String(l.Tag || ''),
    delta: Number(l.Delta || 0),
    note: String(l.Note || ''),
    isReverted: String(l.IsReverted).toUpperCase() === 'TRUE',
  };
}

function mf_normReview_(r) {
  return {
    reviewId: String(r.ReviewID || ''),
    timestamp: String(r.Timestamp || ''),
    classId: String(r.ClassID || ''),
    unitId: mf_normalizeUnitId_(r.UnitID),
    teamId: String(r.TeamID || ''),
    reviewerName: String(r.ReviewerName || ''),
    reviewerStudentId: String(r.ReviewerStudentID || ''),
    reviewerCode: String(r.ReviewerCode || ''),
    type: String(r.Type || 'PEER'),
    scores: mf_safeJson_(r.ScoresJSON, {}),
    totalScore: Number(r.TotalScore || 0),
    praise: String(r.Praise || ''),
    suggestion: String(r.Suggestion || ''),
    photoId: String(r.PhotoID || ''),
    photoUrl: String(r.PhotoURL || ''),
    deviceHash: String(r.DeviceHash || ''),
  };
}

function mf_normContrib_(e) {
  return {
    entryId: String(e.EntryID || ''),
    timestamp: String(e.Timestamp || ''),
    classId: String(e.ClassID || ''),
    unitId: mf_normalizeUnitId_(e.UnitID),
    teamId: String(e.TeamID || ''),
    raterStudentId: String(e.RaterStudentID || ''),
    raterName: String(e.RaterName || ''),
    targetStudentId: String(e.TargetStudentID || ''),
    targetName: String(e.TargetName || ''),
    score: Number(e.Score || 0),
    comment: String(e.Comment || ''),
    deviceHash: String(e.DeviceHash || ''),
  };
}
