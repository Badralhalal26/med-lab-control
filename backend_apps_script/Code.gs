// ============================================================================
// منظومة كنترول المعامل السحابية - المحرك الأساسي المعتمد (Code.gs)
// ============================================================================

function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) ? String(e.parameter.page).trim().toLowerCase() : '';
  if (page === 'student') {
    return HtmlService.createHtmlOutputFromFile('StudentPortal')
      .setTitle('بوابة استعلام الطلاب - كلية الطب')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('منظومة كنترول المعامل - كلية الطب')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// The external gateway exposes only the operations used by the control UI.
var ALLOWED_API_ACTIONS = Object.freeze({
  loginUser: loginUser,
  saveSecurityPins: saveSecurityPins,
  saveBlockSettingsAndCourses: saveBlockSettingsAndCourses,
  searchStudentReportInControl: searchStudentReportInControl,
  getGroupSession: getGroupSession,
  saveAsDraft: saveAsDraft,
  submitAttendanceFinal: submitAttendanceFinal,
  submitParticipationFinal: submitParticipationFinal,
  addOrUpdateDemonstrator: addOrUpdateDemonstrator,
  toggleDemonstratorStatus: toggleDemonstratorStatus,
  getOspeGroupStudents: getOspeGroupStudents,
  saveOspeGroupScores: saveOspeGroupScores,
  bulkImportStudents: bulkImportStudents,
  bulkImportDemonstrators: bulkImportDemonstrators,
  refreshTrackingData: refreshTrackingData,
  getDemoLabStatuses: getDemoLabStatuses,
  generateCustomControlReport: generateCustomControlReport,
  getPrintablePaperRoster: getPrintablePaperRoster,
  getPreflightAudit: getPreflightAudit,
  getFinalApprovalReport: getFinalApprovalReport,
  getBatchWarningNotices: getBatchWarningNotices,
  archiveCurrentBlockToDrive: archiveCurrentBlockToDrive,
  getAuditLogsList: getAuditLogsList,
  reopenSubmittedLab: reopenSubmittedLab,
  reopenSubmittedParticipation: reopenSubmittedParticipation,
  excuseStudentAbsence: excuseStudentAbsence,
  resetRecordsForNewBlock: resetRecordsForNewBlock,
  getWeeklyBackupStatus: getWeeklyBackupStatus,
  toggleWeeklyBackupTrigger: toggleWeeklyBackupTrigger,
  runManualBackupNow: runManualBackupNow
});

function doPost(e) {
  try {
    if (!e || !e.postData || typeof e.postData.contents !== 'string') throw new Error('طلب غير صالح.');
    var request = JSON.parse(e.postData.contents);
    if (!request || typeof request !== 'object' || Array.isArray(request) || typeof request.action !== 'string' || !Array.isArray(request.args)) throw new Error('صيغة الطلب غير صالحة.');
    var action = request.action;
    if (/_$/.test(action) || !Object.prototype.hasOwnProperty.call(ALLOWED_API_ACTIONS, action)) throw new Error('العملية المطلوبة غير مسموحة.');
    var result = ALLOWED_API_ACTIONS[action].apply(null, request.args);
    return ContentService.createTextOutput(JSON.stringify({ok:true, result:result === undefined ? null : result})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false, error:String(err && err.message || 'تعذر تنفيذ الطلب.')})).setMimeType(ContentService.MimeType.JSON);
  }
}

function parseNum_(val, fallback) {
  if (val === undefined || val === null || val === '') return fallback;
  var clean = String(val).replace(',', '.').replace(/[^0-9.-]/g, '');
  var n = Number(clean);
  return isNaN(n) ? fallback : n;
}

function getOrCreateSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) sh.appendRow(headers);
  }
  return sh;
}

function setSettingKeyValue_(sh, key, val, desc) {
  var data = sh.getDataRange().getDisplayValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) {
      sh.getRange(i + 1, 2).setValue(val);
      return;
    }
  }
  sh.appendRow([key, val, desc || '']);
}

function getBlockSettingsObj_(ss) {
  var sh = getOrCreateSheet_(ss, 'Block_Settings', ['Setting_Key','Setting_Value','Description']);
  var data = sh.getDataRange().getDisplayValues();
  var map = {};
  for (var i = 1; i < data.length; i++) {
    map[String(data[i][0]).trim()] = data[i][1];
  }
  return {
    levelName: String(map['LEVEL_NAME'] || 'المستوى الثاني - الدفعة 43'),
    blockName: String(map['BLOCK_NAME'] || 'بلوك القلب والجهاز الدوري'),
    attendanceMax: parseNum_(map['ATTENDANCE_MAX'], 10),
    practicalMax: parseNum_(map['PRACTICAL_MAX'], 10),
    ospeMax: parseNum_(map['OSPE_MAX'], 20),
    warn1Pct: parseNum_(map['WARN1_PCT'], 10),
    warn2Pct: parseNum_(map['WARN2_PCT'], 15),
    warnFinalPct: parseNum_(map['WARN_FINAL_PCT'], 20),
    barredPct: parseNum_(map['BARRED_PCT'], 25),
    controlPin: String(map['CONTROL_PIN'] || '').trim(),
    assistantEditPin: String(map['ASSISTANT_EDIT_PIN'] || '').trim(),
    assistantViewPin: String(map['ASSISTANT_VIEW_PIN'] || '').trim()
  };
}

function evaluateWarningState_(absPct, settings) {
  var b = parseNum_(settings.barredPct, 25);
  var wf = parseNum_(settings.warnFinalPct, 20);
  var w2 = parseNum_(settings.warn2Pct, 15);
  var w1 = parseNum_(settings.warn1Pct, 10);

  if (absPct >= b) return { label: 'محروم', fullLabel: 'محروم (تجاوز ' + b + '%)', color: '#dc2626', code: 'BARRED' };
  if (absPct >= wf) return { label: 'إنذار نهائي', fullLabel: 'إنذار نهائي (' + wf + '%)', color: '#dc2626', code: 'W3' };
  if (absPct >= w2) return { label: 'إنذار ثاني', fullLabel: 'إنذار ثاني (' + w2 + '%)', color: '#ea580c', code: 'W2' };
  if (absPct >= w1) return { label: 'إنذار أول', fullLabel: 'إنذار أول (' + w1 + '%)', color: '#d97706', code: 'W1' };
  return { label: 'منتظم', fullLabel: 'منتظم (لا يوجد إنذار)', color: '#16a34a', code: 'OK' };
}

function withoutSecretSettings_(settings) {
  var copy = {};
  Object.keys(settings).forEach(function(key) {
    if (key !== 'controlPin' && key !== 'assistantEditPin' && key !== 'assistantViewPin') copy[key] = settings[key];
  });
  return copy;
}

// 1. تسجيل الدخول الآمن

function getDistinctStudentLevels_(ss) {
  var stSh = getOrCreateSheet_(ss, 'Students', ['Student_ID','Full_Name','Gender','Group_No','Level_Name']);
  var data = stSh.getDataRange().getDisplayValues();
  var seen = {};
  var levels = [];
  for (var i = 1; i < data.length; i++) {
    var lvl = String(data[i][4] || '').trim();
    if (lvl && !seen[lvl]) {
      seen[lvl] = true;
      levels.push(lvl);
    }
  }
  return levels;
}

// Private helpers cannot be called through google.script.run.
function createAuthSession_(sessionData) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  sessionData.createdAt = Date.now();
  CacheService.getScriptCache().put('auth:' + token, JSON.stringify(sessionData), 21600);
  return token;
}

function requireAuth_(authToken, allowedRoles) {
  var token = typeof authToken === 'string' ? authToken : '';
  var raw = token && token.length <= 200 ? CacheService.getScriptCache().get('auth:' + token) : null;
  if (!raw) return { success: false, sessionExpired: true, message: 'انتهت الجلسة أو لم تعد صالحة. يرجى تسجيل الدخول مجدداً.' };
  var session;
  try { session = JSON.parse(raw); } catch (e) {
    return { success: false, sessionExpired: true, message: 'تعذّر التحقق من الجلسة. يرجى تسجيل الدخول مجدداً.' };
  }
  var versionKey = session.role === 'DEMO' ? 'AUTH_VERSION_DEMO' : 'AUTH_VERSION_CONTROL';
  var currentVersion = PropertiesService.getScriptProperties().getProperty(versionKey) || '';
  if (typeof session.authVersion !== 'string' || session.authVersion !== currentVersion || !session.createdAt) {
    return { success: false, sessionExpired: true, message: 'تغيرت صلاحيات الدخول. يرجى تسجيل الدخول مجدداً.' };
  }
  var role = session.role === 'CONTROL' ? session.subRole : session.role;
  if (allowedRoles.indexOf(role) === -1) return { success: false, message: 'ليس لديك صلاحية لتنفيذ هذا الإجراء.' };
  return { success: true, session: session };
}

function loginUser(pinCode) {
  var loginLock = LockService.getScriptLock();
  if (!loginLock.tryLock(30000)) return { success: false, message: 'النظام مشغول، يرجى المحاولة مجدداً.' };
  try {
    var loginCache = CacheService.getScriptCache();
    var now = Date.now();
    var attempts = JSON.parse(loginCache.get('login_attempts') || '{"count":0,"started":0,"lockedUntil":0}');
    var auditSheet = SpreadsheetApp.getActiveSpreadsheet();
    if (attempts.lockedUntil > now) {
      writeAuditLog_(auditSheet, 'UNKNOWN', 'LOGIN_LOCKED_ATTEMPT', 'محاولة دخول أثناء القفل المؤقت');
      return { success: false, message: 'تسجيل الدخول مقفل مؤقتاً. يرجى المحاولة بعد خمس دقائق.' };
    }
    if (attempts.lockedUntil || now - attempts.started >= 300000) attempts = { count: 0, started: now, lockedUntil: 0 };
    var props = PropertiesService.getScriptProperties();
    var controlVersion = props.getProperty('AUTH_VERSION_CONTROL') || '';
    var demoVersion = props.getProperty('AUTH_VERSION_DEMO') || '';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var cleanPin = String(pinCode || '').trim();
    if (!cleanPin) { Utilities.sleep(800); return { success: false, message: 'يرجى إدخال الرمز السري!' }; }

    var settings = getBlockSettingsObj_(ss);
    var courses = getCoursesList_(ss);

    var adminRole = null;
    if (settings.controlPin && cleanPin === settings.controlPin) adminRole = 'ADMIN';
    else if (settings.assistantEditPin && cleanPin === settings.assistantEditPin) adminRole = 'ASSISTANT_EDIT';
    else if (settings.assistantViewPin && cleanPin === settings.assistantViewPin) adminRole = 'ASSISTANT_VIEW';

    if (adminRole) {
      loginCache.remove('login_attempts');
      var visibleDemos = getDemonstratorsList_(ss);
      if (adminRole === 'ASSISTANT_VIEW') {
        visibleDemos.forEach(function(demo) { demo.pin = '••••'; });
      }
      return {
        success: true,
        authToken: createAuthSession_({ role: 'CONTROL', subRole: adminRole, authVersion: controlVersion }),
        role: 'CONTROL',
        subRole: adminRole,
        settings: adminRole === 'ADMIN' ? settings : withoutSecretSettings_(settings),
        courses: courses,
        demonstrators: visibleDemos,
        levelsList: getDistinctStudentLevels_(ss),
        summaryStats: getControlDashboardStats_(ss, settings, courses),
        trackingList: getLabTrackingStatus_(ss, courses)
      };
    }

    var demSheet = getOrCreateSheet_(ss, 'Demonstrators', ['Demo_ID','Demo_Name','Course_Code','Level_Name','Gender','Groups_List','Pin_Code','Status','Phone']);
    var demData = demSheet.getDataRange().getDisplayValues();

    for (var i = 1; i < demData.length; i++) {
      if (String(demData[i][6]).trim() === cleanPin) {
        var st = String(demData[i][7]).trim();
        if (st !== 'نشط' && st !== '') {
          Utilities.sleep(800);
          return { success: false, message: 'تم إيقاف صلاحية هذا الرمز مؤقتاً من قبل إدارة الكنترول.' };
        }
        var cCode = String(demData[i][2]).trim();
        var courseObj = { code: cCode, name: cCode, labsCount: 5, maxScore: 10 };
        for (var c = 0; c < courses.length; c++) {
          if (courses[c].code === cCode) { courseObj = courses[c]; break; }
        }
        var grpArr = String(demData[i][5] || '').split(/[,،]/);
        var cleanGroups = [];
        for (var g = 0; g < grpArr.length; g++) {
          var gt = grpArr[g].trim();
          if (/^[1-9]$/.test(gt) && cleanGroups.indexOf(gt) === -1) cleanGroups.push(gt);
        }
        var rules = parseAssignmentRules_(String(demData[i][4] || 'الكل').trim(), demData[i][5]);
        cleanGroups = [].concat.apply([], rules.map(function(r) { return r.groups; })).filter(function(g,i,a) { return a.indexOf(g) === i; });
        var demo = {
            id: String(demData[i][0]),
            name: String(demData[i][1]),
            courseCode: cCode,
            courseName: String(courseObj.name),
            requiredLabs: parseNum_(courseObj.labsCount, 5),
            courseMaxPartScore: parseNum_(courseObj.maxScore, 10),
            levelName: String(demData[i][3] || settings.levelName),
            gender: String(demData[i][4] || 'الكل').trim(),
            groups: cleanGroups, rules: rules
          };
        loginCache.remove('login_attempts');
        return {
          success: true,
          authToken: createAuthSession_({ role: 'DEMO', subRole: null, demo: demo, authVersion: demoVersion }),
          role: 'DEMO',
          settings: withoutSecretSettings_(settings),
          levelsList: getDistinctStudentLevels_(ss),
          demo: demo
        };
      }
    }
    attempts.count++;
    if (attempts.count >= 5) attempts.lockedUntil = Date.now() + 300000;
    loginCache.put('login_attempts', JSON.stringify(attempts), 600);
    writeAuditLog_(ss, 'UNKNOWN', attempts.lockedUntil ? 'LOGIN_LOCKED' : 'LOGIN_FAILED', attempts.lockedUntil ? 'قفل مؤقت بعد خمس محاولات فاشلة' : 'محاولة دخول غير صحيحة');
    Utilities.sleep(800);
    return { success: false, message: attempts.lockedUntil ? 'تسجيل الدخول مقفل مؤقتاً لمدة خمس دقائق.' : 'الرمز السري غير صحيح! يرجى التأكد والمحاولة مرة أخرى.' };
  } catch (e) {
    return { success: false, message: 'خطأ في قراءة البيانات: ' + e.message };
  } finally {
    loginLock.releaseLock();
  }
}

// 2. حفظ كلمات السر
function saveSecurityPins(adminPin, editAssPin, viewAssPin, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var cleanAdmin = String(adminPin || '').trim();
    if (!cleanAdmin) return { success: false, message: 'لا يمكن ترك الرمز السري للمدير العام فارغاً!' };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = getOrCreateSheet_(ss, 'Block_Settings', ['Setting_Key','Setting_Value','Description']);
    PropertiesService.getScriptProperties().setProperty('AUTH_VERSION_CONTROL', Utilities.getUuid());
    setSettingKeyValue_(sh, 'CONTROL_PIN', cleanAdmin, 'الرمز السري للمدير العام');
    setSettingKeyValue_(sh, 'ASSISTANT_EDIT_PIN', String(editAssPin || '').trim(), 'رمز مساعد المدير (تعديل)');
    setSettingKeyValue_(sh, 'ASSISTANT_VIEW_PIN', String(viewAssPin || '').trim(), 'رمز مساعد المدير (مشاهدة)');
    writeAuditLog_(ss, 'ADMIN', 'UPDATE_PINS', 'تم تحديث رموز الدخول السرية للمدير والمساعدين');
    return {
      success: true,
      message: 'تم تحديث رموز الدخول للمدير والمساعدين بنجاح!',
      settings: getBlockSettingsObj_(ss)
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء حفظ كلمات السر: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// 3. حفظ إعدادات البلوك ونسب الإنذارات اليدوية والمقررات
function saveBlockSettingsAndCourses(settingsObj, coursesArr, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var setSheet = getOrCreateSheet_(ss, 'Block_Settings', ['Setting_Key','Setting_Value','Description']);
    setSettingKeyValue_(setSheet, 'LEVEL_NAME', settingsObj.levelName);
    setSettingKeyValue_(setSheet, 'BLOCK_NAME', settingsObj.blockName);
    setSettingKeyValue_(setSheet, 'ATTENDANCE_MAX', parseNum_(settingsObj.attendanceMax, 10));
    setSettingKeyValue_(setSheet, 'PRACTICAL_MAX', parseNum_(settingsObj.practicalMax, 10));
    setSettingKeyValue_(setSheet, 'OSPE_MAX', parseNum_(settingsObj.ospeMax, 20));
    setSettingKeyValue_(setSheet, 'WARN1_PCT', parseNum_(settingsObj.warn1Pct, 10));
    setSettingKeyValue_(setSheet, 'WARN2_PCT', parseNum_(settingsObj.warn2Pct, 15));
    setSettingKeyValue_(setSheet, 'WARN_FINAL_PCT', parseNum_(settingsObj.warnFinalPct, 20));
    setSettingKeyValue_(setSheet, 'BARRED_PCT', parseNum_(settingsObj.barredPct, 25));

    var crsSheet = getOrCreateSheet_(ss, 'Courses', ['Course_Code','Course_Name','Labs_Count','Max_Score']);
    if (crsSheet.getLastRow() > 1) {
      crsSheet.getRange(2, 1, crsSheet.getLastRow() - 1, crsSheet.getLastColumn()).clearContent();
    }

    for (var idx = 0; idx < coursesArr.length; idx++) {
      var c = coursesArr[idx];
      crsSheet.getRange(idx + 2, 1, 1, 4).setValues([[
        String(c.code).trim(),
        String(c.name).trim(),
        parseNum_(c.labsCount, 1),
        parseNum_(c.maxScore, 10)
      ]]);
    }

    writeAuditLog_(ss, 'CONTROL', 'UPDATE_SETTINGS', 'تحديث إعدادات البلوك ونسب الإنذار وجدول المقررات');

    var newSettings = getBlockSettingsObj_(ss);
    var updatedCourses = getCoursesList_(ss);
    return {
      success: true,
      message: 'تم حفظ إعدادات البلوك ونسب الإنذارات ودرجات المقررات بنجاح!',
      settings: withoutSecretSettings_(newSettings),
      courses: updatedCourses,
      summaryStats: getControlDashboardStats_(ss, newSettings, updatedCourses),
      trackingList: getLabTrackingStatus_(ss, updatedCourses)
    };
  } catch (e) {
    return { success: false, message: 'خطأ في الحفظ: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// 4. استعلام الطالب الفردي (للكونترول وبوابة الطلاب)
function searchStudentReportInControl(queryText, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  return searchStudentReportInternal_(queryText);
}

function searchStudentReportInternal_(queryText, exactIdOnly, groupNo) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var q = String(queryText || '').trim();
    if (!q) return { success: false, message: 'يرجى كتابة الرقم الأكاديمي أو اسم الطالب للبحث!' };

    var settings = getBlockSettingsObj_(ss);
    var courses = getCoursesList_(ss);
    var totalLabs = 0;
    for (var c = 0; c < courses.length; c++) totalLabs += parseNum_(courses[c].labsCount, 0);
    if (totalLabs <= 0) totalLabs = 22;

    var stData = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
    var student = null;

    for (var i = 1; i < stData.length; i++) {
      var sid = String(stData[i][0]).trim();
      var sname = String(stData[i][1]).trim();
      if ((sid === q || (!exactIdOnly && (sid.slice(-q.length) === q || sname.indexOf(q) !== -1))) && (!groupNo || String(stData[i][3]).trim() === String(groupNo))) {
        student = { id: sid, name: sname, gender: stData[i][2], group: stData[i][3], level: stData[i][4] || settings.levelName };
        break;
      }
    }

    if (!student) return { success: false, message: 'لم يتم العثور على طالب مطابق لهذا البحث.' };

    var afData = getOrCreateSheet_(ss, 'Attendance_Final', []).getDataRange().getDisplayValues();
    var pfData = getOrCreateSheet_(ss, 'Participation_Final', []).getDataRange().getDisplayValues();
    var ospeData = getOrCreateSheet_(ss, 'OSPE_Scores', []).getDataRange().getDisplayValues();

    var attendedLabsDetails = [];
    var absentLabsDetails = [];
    for (var j = 1; j < afData.length; j++) {
      if (String(afData[j][3]).trim() === student.id) {
        var cCode = String(afData[j][1]).trim();
        var lNo = String(afData[j][2]).trim();
        var item = { courseCode: cCode, labNo: lNo, label: cCode + ' (معمل ' + lNo + ')' };
        if (parseNum_(afData[j][4], 0) === 1) attendedLabsDetails.push(item);
        else absentLabsDetails.push(item);
      }
    }

    var partScores = {};
    for (var k = 1; k < pfData.length; k++) {
      if (String(pfData[k][2]).trim() === student.id) {
        partScores[String(pfData[k][1]).trim()] = pfData[k][3];
      }
    }

    var ospeScore = 'لم يُرصد';
    for (var m = 1; m < ospeData.length; m++) {
      if (String(ospeData[m][1]).trim() === student.id) {
        ospeScore = ospeData[m][4];
        break;
      }
    }

    var absentCount = absentLabsDetails.length;
    var absPct = totalLabs > 0 ? (absentCount / totalLabs) * 100 : 0;
    var warnObj = evaluateWarningState_(absPct, settings);
    var attScore = totalLabs > 0 ? Math.ceil(((totalLabs - absentCount) / totalLabs) * settings.attendanceMax) : settings.attendanceMax;

    var coursePartBreakdown = [];
    for (var ci = 0; ci < courses.length; ci++) {
      var cr = courses[ci];
      coursePartBreakdown.push({
        courseCode: cr.code,
        courseName: cr.name,
        maxScore: cr.maxScore,
        score: partScores[cr.code] !== undefined ? partScores[cr.code] : 'لم يُرصد'
      });
    }

    return {
      success: true,
      blockName: settings.blockName,
      levelName: settings.levelName,
      student: student,
      stats: {
        totalBlockLabs: totalLabs,
        attendedLabs: attendedLabsDetails.length,
        absentLabs: absentCount,
        attendedListText: attendedLabsDetails.length ? attendedLabsDetails.map(function(x){ return x.label; }).join(' ، ') : 'لا يوجد',
        absentListText: absentLabsDetails.length ? absentLabsDetails.map(function(x){ return x.label; }).join(' ، ') : 'لا يوجد غياب',
        absentItems: absentLabsDetails,
        absencePct: absPct.toFixed(1),
        warningStatus: warnObj.fullLabel,
        warningColor: warnObj.color,
        attScore: attScore,
        attMax: settings.attendanceMax,
        ospeScore: ospeScore,
        ospeMax: settings.ospeMax,
        coursePartBreakdown: coursePartBreakdown
      }
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء البحث: ' + e.message };
  }
}

// استعلام آمن بالرقم الأكاديمي الدقيق لبوابة الطلاب المستقلة
function studentSelfQueryByExactId(studentId, groupNo) {
  var cleanId = String(studentId || '').trim();
  var group = String(groupNo || '').trim();
  if (!cleanId || cleanId.length < 4 || !/^[1-9]$/.test(group)) {
    return { success: false, message: 'يرجى إدخال الرقم الأكاديمي الصحيح بالكامل!' };
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stData = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
  var foundExact = false;
  for (var i = 1; i < stData.length; i++) {
    if (String(stData[i][0]).trim() === cleanId && String(stData[i][3]).trim() === group) {
      foundExact = true;
      break;
    }
  }
  if (!foundExact) {
    return { success: false, message: 'الرقم الأكاديمي أو رقم المجموعة غير مطابق.' };
  }
  return searchStudentReportInternal_(cleanId, true, group);
}

// 5. دوال بوابة المعيد
function buildSessionKey_(courseCode, levelName, labNo, gender, groupNo) {
  return courseCode + (levelName ? '_' + encodeURIComponent(String(levelName).trim()) : '') + '_L' + labNo + '_' + gender + '_G' + groupNo;
}

function parseAssignmentRules_(gender, value) {
  var rules;
  try { rules = JSON.parse(String(value)); } catch (e) { rules = null; }
  if (!Array.isArray(rules)) rules = [{gender:gender, groups:String(value || '').split(/[,،]/)}];
  var out = [];
  rules.forEach(function(r) {
    if (!r || ['طلاب','طالبات','الكل'].indexOf(r.gender) < 0 || !Array.isArray(r.groups)) return;
    var groups = r.groups.map(function(g) { return String(g).trim(); }).filter(function(g, i, arr) { return /^[1-9]$/.test(g) && arr.indexOf(g) === i; });
    if (groups.length) out.push({gender:r.gender, groups:groups});
  });
  return out;
}

function validateDemoScope_(demo, courseCode, gender, groupNo, labNo) {
  var group = String(groupNo || '').trim();
  var lab = Number(labNo);
  return !!demo && !!String(demo.levelName || '').trim() && String(courseCode) === String(demo.courseCode) &&
    (gender === 'طلاب' || gender === 'طالبات') && /^[1-9]$/.test(group) &&
    (demo.rules || parseAssignmentRules_(demo.gender, (demo.groups || []).join(','))).some(function(r) { return (r.gender === 'الكل' || r.gender === gender) && r.groups.indexOf(group) !== -1; }) &&
    (labNo == null || (Number.isInteger(lab) && lab >= 1 && lab <= Number(demo.requiredLabs)));
}

// Old keys contain no level. Accept them only when their student IDs prove their level,
// or the group exists in exactly one level; otherwise preserve them for manual review.
function legacyDraftMatchesLevel_(ss, row, levelName) {
  if (!levelName) return true;
  var students = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
  var levels = {}, ids = {};
  for (var i = 1; i < students.length; i++) {
    if (String(students[i][2]).trim() === String(row[3]).trim() && String(students[i][3]).trim() === String(row[4]).trim()) {
      var level = String(students[i][4] || '').trim();
      levels[level] = true;
      ids[String(students[i][0]).trim()] = level;
    }
  }
  var records;
  try { records = Object.keys(JSON.parse(row[8] || '{}')); } catch (e) { return false; }
  if (!records.length) return Object.keys(levels).length === 1 && !!levels[levelName];
  return records.every(function(id) { return ids[id] === levelName; });
}

function findDraftRow_(ss, data, courseCode, levelName, labNo, gender, groupNo) {
  var current = buildSessionKey_(courseCode, levelName, labNo, gender, groupNo);
  var legacy = buildSessionKey_(courseCode, '', labNo, gender, groupNo);
  var oldRow = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === current) return i;
    if (levelName && String(data[i][0]) === legacy && legacyDraftMatchesLevel_(ss, data[i], levelName)) oldRow = i;
  }
  return oldRow;
}

function getGroupSession(courseCode, labNo, gender, groupNo, requiredLabs, authToken) {
  var auth = requireAuth_(authToken, ['DEMO']);
  if (!auth.success) return auth;
  var demo = auth.session.demo;
  if (!validateDemoScope_(demo, courseCode, gender, groupNo, labNo)) return { success: false, message: 'الجلسة المطلوبة خارج تكليف المعيد.' };
  courseCode = demo.courseCode;
  requiredLabs = demo.requiredLabs;
  var levelName = String(demo.levelName).trim();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stSheet = getOrCreateSheet_(ss, 'Students', ['Student_ID','Full_Name','Gender','Group_No','Level_Name']);
  var drSheet = getOrCreateSheet_(ss, 'Attendance_Drafts', ['Session_Key','Course_Code','Lab_No','Gender','Group_No','Created_At','Status','Demo_Name','JSON_Data']);
  var pfSheet = getOrCreateSheet_(ss, 'Participation_Final', ['Submitted_At','Course_Code','Student_ID','Score','Demo_Name']);

  var stData = stSheet.getDataRange().getDisplayValues();
  var drData = drSheet.getDataRange().getValues();
  var pfData = pfSheet.getDataRange().getDisplayValues();
  var rowMatch = findDraftRow_(ss, drData, courseCode, levelName, labNo, gender, groupNo);
  var sessionKey = rowMatch >= 0 ? String(drData[rowMatch][0]) : buildSessionKey_(courseCode, levelName, labNo, gender, groupNo);

  var students = [];
  var studentIdsMap = {};
  for (var i = 1; i < stData.length; i++) {
    if (String(stData[i][2]).trim() === String(gender).trim() && String(stData[i][3]).trim() === String(groupNo).trim() && String(stData[i][4] || '').trim() === levelName) {
      var sid = String(stData[i][0]).trim();
      studentIdsMap[sid] = true;
      students.push({
        id: sid,
        name: String(stData[i][1]).trim(),
        present: 1,
        partScore: ''
      });
    }
  }

  var sessionStatus = 'NEW';
  var remainingHours = 72;
  var savedMap = {};

  for (var j = 1; j < drData.length; j++) {
    if (String(drData[j][0]) === sessionKey) {
      sessionStatus = String(drData[j][6] || 'DRAFT');
      var createdAt = new Date(drData[j][5]);
      var elapsedHours = isNaN(createdAt.getTime()) ? 0 : (new Date() - createdAt) / (1000 * 60 * 60);
      remainingHours = Math.max(0, Math.round(72 - elapsedHours));
      try { savedMap = JSON.parse(drData[j][8] || '{}'); } catch (err) { savedMap = {}; }
      break;
    }
  }

  var partMap = getCourseParticipationDraft_(ss, courseCode, gender, groupNo, levelName);
  var partSubmitted = false;

  for (var k = 1; k < pfData.length; k++) {
    var pSid = String(pfData[k][2]).trim();
    if (String(pfData[k][1]).trim() === courseCode && studentIdsMap[pSid]) {
      partSubmitted = true;
      partMap[pSid] = pfData[k][3];
    }
  }

  for (var s = 0; s < students.length; s++) {
    var stObj = students[s];
    if (savedMap[stObj.id] !== undefined) stObj.present = savedMap[stObj.id].present;
    if (partMap[stObj.id] !== undefined) stObj.partScore = partMap[stObj.id];
  }

  var submittedLabsCount = countCourseSubmittedLabs_(ss, courseCode, gender, groupNo, levelName);

  return {
    sessionKey: sessionKey,
    status: sessionStatus,
    remainingHours: remainingHours,
    submittedLabsCount: submittedLabsCount,
    requiredLabs: parseNum_(requiredLabs, 5),
    partSubmitted: partSubmitted,
    students: students
  };
}

function saveAsDraft(payload, authToken) {
  var auth = requireAuth_(authToken, ['DEMO']);
  if (!auth.success) return auth;
  var demo = auth.session.demo;
  if (!payload || !validateDemoScope_(demo, payload.courseCode, payload.gender, payload.groupNo, payload.labNo)) return { success: false, message: 'الجلسة المطلوبة خارج تكليف المعيد.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var drSheet = getOrCreateSheet_(ss, 'Attendance_Drafts', ['Session_Key','Course_Code','Lab_No','Gender','Group_No','Created_At','Status','Demo_Name','JSON_Data']);
    var drData = drSheet.getDataRange().getValues();
    var levelName = String(demo.levelName).trim();
    var match = findDraftRow_(ss, drData, demo.courseCode, levelName, payload.labNo, payload.gender, payload.groupNo);
    var sessionKey = match >= 0 ? String(drData[match][0]) : buildSessionKey_(demo.courseCode, levelName, payload.labNo, payload.gender, payload.groupNo);

    var rowIndex = -1, attendanceSubmitted = false;
    for (var i = 1; i < drData.length; i++) {
      if (String(drData[i][0]) === sessionKey) {
        attendanceSubmitted = String(drData[i][6]) === 'SUBMITTED';
        rowIndex = i + 1;
        break;
      }
    }

    var students = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
    var allowedIds = {}, seenIds = {};
    for (var s = 1; s < students.length; s++) {
      if (String(students[s][2]).trim() === String(payload.gender) && String(students[s][3]).trim() === String(payload.groupNo) && String(students[s][4] || '').trim() === levelName) allowedIds[String(students[s][0]).trim()] = true;
    }
    if (!Array.isArray(payload.records) || payload.records.length !== Object.keys(allowedIds).length || !payload.records.length) return { success: false, message: 'قائمة الطلاب لا تطابق المجموعة المكلف بها المعيد.' };
    var jsonMap = {};
    for (var r = 0; r < payload.records.length; r++) {
      var rec = payload.records[r];
      var id = String(rec.id || '').trim();
      var scoreText = String(rec.partScore == null ? '' : rec.partScore).trim();
      var score = scoreText === '' ? '' : (/^(?:\d+(?:[.,]\d+)?|[.,]\d+)$/.test(scoreText) ? Number(scoreText.replace(',', '.')) : NaN);
      if (!allowedIds[id] || seenIds[id] || (Number(rec.present) !== 0 && Number(rec.present) !== 1) || (score !== '' && (!isFinite(score) || score < 0 || score > Number(demo.courseMaxPartScore)))) return { success: false, message: 'بيانات الطلاب أو الدرجات غير صالحة.' };
      seenIds[id] = true;
      jsonMap[id] = { present: Number(rec.present), partScore: score };
    }

    var now = new Date();
    if (rowIndex > 0) {
      drSheet.getRange(rowIndex, 7).setValue(attendanceSubmitted ? 'SUBMITTED' : 'DRAFT');
      drSheet.getRange(rowIndex, 8).setValue(demo.name);
      drSheet.getRange(rowIndex, 9).setValue(JSON.stringify(jsonMap));
      drSheet.getRange(rowIndex, 10).setValue(now);
    } else {
      drSheet.appendRow([sessionKey, demo.courseCode, payload.labNo, payload.gender, payload.groupNo, now, 'DRAFT', demo.name, JSON.stringify(jsonMap), now]);
    }

    return { success: true, message: attendanceSubmitted ? 'تم حفظ مسودة المشاركة ويبقى التحضير معتمداً.' : 'تم حفظ التحضير والمشاركة كمسودة بنجاح.' };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء الحفظ: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function submitAttendanceFinal(sessionKey, submitType, authToken) {
  var auth = requireAuth_(authToken, ['DEMO']);
  if (!auth.success) return auth;
  var demo = auth.session.demo;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Attendance_Drafts');
  if (!sheet) return { success: false, message: 'لم يتم العثور على المسودة.' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[0]) !== String(sessionKey)) continue;
    if (!validateDemoScope_(demo, String(row[1]), String(row[3]), String(row[4]), row[2])) break;
    var match = findDraftRow_(ss, data, demo.courseCode, String(demo.levelName).trim(), row[2], row[3], row[4]);
    if (match !== i) break;
    return submitAttendanceFinalInternal_(String(row[0]), 'MANUAL', demo);
  }
  return { success: false, message: 'المسودة غير موجودة أو خارج تكليف المعيد.' };
}

function submitAttendanceFinalInternal_(sessionKey, submitType, demoScope, lockAlreadyHeld) {
  var lock = lockAlreadyHeld ? null : LockService.getScriptLock();
  if (lock) lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var drSheet = getOrCreateSheet_(ss, 'Attendance_Drafts', []);
    var finSheet = getOrCreateSheet_(ss, 'Attendance_Final', ['Submitted_At','Course_Code','Lab_No','Student_ID','Present','Submit_Type','Demo_Name']);
    var drData = drSheet.getDataRange().getValues();

    var rowIndex = -1, rowRecord = null;
    for (var i = 1; i < drData.length; i++) {
      if (String(drData[i][0]) === sessionKey) {
        rowIndex = i + 1;
        rowRecord = drData[i];
        break;
      }
    }

    if (!rowRecord) return { success: false, message: 'يرجى حفظ المسودة أولاً قبل الإرسال النهائي!' };
    if (String(rowRecord[6]) === 'SUBMITTED') return { success: false, message: 'تم إرسال هذا المعمل مسبقاً.' };
    if (demoScope && (!validateDemoScope_(demoScope, String(rowRecord[1]), String(rowRecord[3]), String(rowRecord[4]), rowRecord[2]) ||
        findDraftRow_(ss, drData, demoScope.courseCode, String(demoScope.levelName).trim(), rowRecord[2], rowRecord[3], rowRecord[4]) !== rowIndex - 1)) {
      return { success: false, message: 'المسودة خارج تكليف المعيد.' };
    }

    var courseCode = rowRecord[1];
    var labNo = rowRecord[2];
    var demoName = rowRecord[7];
    var jsonMap = JSON.parse(rowRecord[8] || '{}');
    var now = new Date();

    var rowsToAppend = [];
    var stIds = Object.keys(jsonMap);
    for (var k = 0; k < stIds.length; k++) {
      var stId = stIds[k];
      rowsToAppend.push([now, courseCode, labNo, stId, jsonMap[stId].present, submitType || 'MANUAL', demoName]);
    }

    if (rowsToAppend.length > 0) {
      finSheet.getRange(finSheet.getLastRow() + 1, 1, rowsToAppend.length, 7).setValues(rowsToAppend);
    }

    drSheet.getRange(rowIndex, 7).setValue('SUBMITTED');
    return { success: true, message: 'تم اعتماد وإرسال التحضير نهائياً إلى سجل الكنترول!' };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء الإرسال: ' + e.message };
  } finally {
    if (lock) lock.releaseLock();
  }
}

function submitParticipationFinal(courseCode, gender, groupNo, demoName, requiredLabs, maxPartScore, authToken) {
  var auth = requireAuth_(authToken, ['DEMO']);
  if (!auth.success) return auth;
  var demo = auth.session.demo;
  if (!validateDemoScope_(demo, courseCode, gender, groupNo, null)) return { success: false, message: 'المجموعة المطلوبة خارج تكليف المعيد.' };
  courseCode = demo.courseCode; demoName = demo.name; requiredLabs = demo.requiredLabs; maxPartScore = demo.courseMaxPartScore;
  var levelName = String(demo.levelName).trim();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var submittedCount = countCourseSubmittedLabs_(ss, courseCode, gender, groupNo, levelName);
    var req = parseNum_(requiredLabs, 5);
    var maxScore = parseNum_(maxPartScore, 10);

    if (submittedCount < req) {
      return {
        success: false,
        message: 'لا يمكن إرسال درجات المشاركة بعد! تم إرسال (' + submittedCount + ' من ' + req + ') معامل لهذا المقرر.'
      };
    }

    var partMap = getCourseParticipationDraft_(ss, courseCode, gender, groupNo, levelName);
    var stData = ss.getSheetByName('Students').getDataRange().getDisplayValues();
    var partSheet = getOrCreateSheet_(ss, 'Participation_Final', ['Submitted_At','Course_Code','Student_ID','Score','Demo_Name']);
    var existingParticipation = partSheet.getDataRange().getDisplayValues();
    var alreadySubmitted = {};
    for (var p = 1; p < existingParticipation.length; p++) {
      if (String(existingParticipation[p][1]).trim() === String(courseCode)) alreadySubmitted[String(existingParticipation[p][2]).trim()] = true;
    }
    var now = new Date();
    var rowsToAppend = [];

    for (var i = 1; i < stData.length; i++) {
      if (String(stData[i][2]).trim() === String(gender).trim() && String(stData[i][3]).trim() === String(groupNo).trim() && String(stData[i][4] || '').trim() === levelName) {
        var stId = String(stData[i][0]).trim();
        if (alreadySubmitted[stId]) return { success: false, message: 'درجات المشاركة لهذه المجموعة معتمدة مسبقاً.' };
        var rawVal = partMap[stId];
        if (rawVal === '' || rawVal === undefined || rawVal === null) {
          return { success: false, message: 'يرجى إكمال رصد درجة المشاركة للطالب: ' + stData[i][1] + ' (' + stId + ')' };
        }
        var numVal = parseNum_(rawVal, -1);
        if (numVal < 0 || numVal > maxScore) {
          return { success: false, message: 'درجة غير صالحة للطالب ' + stData[i][1] + ': يجب أن تكون بين 0 و ' + maxScore };
        }
        rowsToAppend.push([now, courseCode, stId, numVal, demoName]);
      }
    }

    if (rowsToAppend.length > 0) {
      partSheet.getRange(partSheet.getLastRow() + 1, 1, rowsToAppend.length, 5).setValues(rowsToAppend);
    }

    notifyControlAdminEmail_(
      ss,
      'اعتماد درجات مشاركة نهائية - ' + courseCode,
      'تم اعتماد وإرسال درجات مشاركة المقرر (' + courseCode + ') لـ (' + gender + ' - مجموعة ' + groupNo + ') بواسطة: ' + demoName + ' في ' + now.toLocaleString('ar-YE')
    );

    return { success: true, message: 'تم اعتماد وإرسال درجات مشاركة المقرر نهائياً إلى الكنترول!' };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء إرسال المشاركة: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// 6. إدارة المعيدين والأوسبي والاستيراد
function addOrUpdateDemonstrator(demoObj, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var demSheet = getOrCreateSheet_(ss, 'Demonstrators', ['Demo_ID','Demo_Name','Course_Code','Level_Name','Gender','Groups_List','Pin_Code','Status','Phone']);
    var data = demSheet.getDataRange().getDisplayValues();
    if (demoObj.rules) { var validatedRules = parseAssignmentRules_('', JSON.stringify(demoObj.rules)); if (!validatedRules.length || validatedRules.length !== demoObj.rules.length) return {success:false, message:'قواعد التكليف غير صالحة.'}; demoObj.groups = JSON.stringify(validatedRules); demoObj.gender = 'الكل'; }
    var pin = demoObj.pin ? String(demoObj.pin).trim() : String(Math.floor(100000 + Math.random() * 900000));

    for (var p = 1; p < data.length; p++) {
      if (String(data[p][6]).trim() === pin && String(data[p][0]).trim() !== String(demoObj.id || '').trim()) {
        return { success: false, message: 'هذا الرمز السري (' + pin + ') مستخدم مسبقاً لمعيد آخر! يرجى اختيار رمز مختلف أو تركه للتوليد التلقائي.' };
      }
    }

    if (demoObj.id) {
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(demoObj.id).trim()) {
          var currentStatus = String(data[i][7] || 'نشط');
          PropertiesService.getScriptProperties().setProperty('AUTH_VERSION_DEMO', Utilities.getUuid());
          demSheet.getRange(i + 1, 2, 1, 8).setValues([[
            demoObj.name, demoObj.courseCode, demoObj.levelName, demoObj.gender, demoObj.groups, pin, currentStatus, demoObj.phone || ''
          ]]);
          writeAuditLog_(ss, 'CONTROL', 'UPDATE_DEMO', 'تحديث تكليف المعيد: ' + demoObj.name);
          var courses = getCoursesList_(ss);
          return {
            success: true,
            message: 'تم تحديث بيانات تكليف المعيد بنجاح!',
            demonstrators: getDemonstratorsList_(ss),
            trackingList: getLabTrackingStatus_(ss, courses)
          };
        }
      }
    }

    var newId = 'D' + ('0' + data.length).slice(-2) + '_' + Math.floor(10 + Math.random() * 89);
    PropertiesService.getScriptProperties().setProperty('AUTH_VERSION_DEMO', Utilities.getUuid());
    demSheet.appendRow([newId, demoObj.name, demoObj.courseCode, demoObj.levelName, demoObj.gender, demoObj.groups, pin, 'نشط', demoObj.phone || '']);
    writeAuditLog_(ss, 'CONTROL', 'ADD_DEMO', 'إضافة تكليف المعيد: ' + demoObj.name);
    var courses2 = getCoursesList_(ss);
    return {
      success: true,
      message: 'تم إضافة المعيد وتوليد الرمز السري: ' + pin,
      demonstrators: getDemonstratorsList_(ss),
      trackingList: getLabTrackingStatus_(ss, courses2)
    };
  } catch (e) {
    return { success: false, message: 'خطأ في الحفظ: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function toggleDemonstratorStatus(demoId, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var demSheet = ss.getSheetByName('Demonstrators');
    var data = demSheet.getDataRange().getDisplayValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(demoId).trim()) {
        var cur = String(data[i][7]).trim();
        var nextStatus = (cur === 'نشط') ? 'موقوف' : 'نشط';
        PropertiesService.getScriptProperties().setProperty('AUTH_VERSION_DEMO', Utilities.getUuid());
        demSheet.getRange(i + 1, 8).setValue(nextStatus);
        writeAuditLog_(ss, 'CONTROL', 'TOGGLE_DEMO', 'تغيير حالة المعيد (' + data[i][1] + ') إلى: ' + nextStatus);
        var courses = getCoursesList_(ss);
        return {
          success: true,
          message: 'تم تغيير حالة المعيد (' + data[i][1] + ') إلى: ' + nextStatus,
          demonstrators: getDemonstratorsList_(ss),
          trackingList: getLabTrackingStatus_(ss, courses)
        };
      }
    }
    return { success: false, message: 'لم يتم العثور على المعيد.' };
  } catch (e) {
    return { success: false, message: 'خطأ: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function getOspeGroupStudents(gender, groupNo, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = getBlockSettingsObj_(ss);
    var stSheet = getOrCreateSheet_(ss, 'Students', []);
    var ospeSheet = getOrCreateSheet_(ss, 'OSPE_Scores', ['Updated_At','Student_ID','OSPE1_Score','OSPE2_Score','Total_OSPE']);

    var stData = stSheet.getDataRange().getDisplayValues();
    var ospeData = ospeSheet.getDataRange().getDisplayValues();
    var ospeMap = {};

    for (var j = 1; j < ospeData.length; j++) {
      var sid = String(ospeData[j][1]).trim();
      if (sid) ospeMap[sid] = { s1: ospeData[j][2] || '', s2: ospeData[j][3] || '', tot: ospeData[j][4] || '' };
    }

    var list = [];
    for (var i = 1; i < stData.length; i++) {
      if (String(stData[i][2]).trim() === String(gender).trim() && String(stData[i][3]).trim() === String(groupNo).trim()) {
        var sId = String(stData[i][0]).trim();
        var sc = ospeMap[sId] || { s1: '', s2: '', tot: '' };
        list.push({ id: sId, name: stData[i][1], ospe1: sc.s1, ospe2: sc.s2, totalOspe: sc.tot });
      }
    }

    return { success: true, ospeMax: settings.ospeMax, students: list };
  } catch (e) {
    return { success: false, message: 'تعذر جلب بيانات الأوسبي: ' + e.message };
  }
}

function saveOspeGroupScores(records, ospeMax, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ospeSheet = getOrCreateSheet_(ss, 'OSPE_Scores', ['Updated_At','Student_ID','OSPE1_Score','OSPE2_Score','Total_OSPE']);
    var data = ospeSheet.getDataRange().getDisplayValues();
    var rowMap = {};
    for (var i = 1; i < data.length; i++) rowMap[String(data[i][1]).trim()] = i + 1;

    var now = new Date();
    var maxAllowed = parseNum_(ospeMax, 20);

    for (var k = 0; k < records.length; k++) {
      var r = records[k];
      if (r.ospe1 === '' && r.ospe2 === '' && r.totalOspe === '') continue;
      var v1 = parseNum_(r.ospe1, 0);
      var v2 = parseNum_(r.ospe2, 0);
      var tot = (r.ospe1 !== '' || r.ospe2 !== '') ? Math.round((v1 + v2) * 100) / 100 : parseNum_(r.totalOspe, 0);

      if (tot < 0 || tot > maxAllowed) {
        return { success: false, message: 'الدرجة الكلية للطالب (' + r.name + ') تتجاوز الدرجة العظمى للأوسبي (' + maxAllowed + ')!' };
      }

      if (rowMap[r.id]) ospeSheet.getRange(rowMap[r.id], 1, 1, 5).setValues([[now, r.id, r.ospe1, r.ospe2, tot]]);
      else ospeSheet.appendRow([now, r.id, r.ospe1, r.ospe2, tot]);
    }

    writeAuditLog_(ss, 'CONTROL', 'SAVE_OSPE', 'حفظ وتحديث درجات OSPE لعدد (' + records.length + ') طالب/ة');

    return { success: true, message: 'تم حفظ واعتماد درجات امتحان الأوسبي (OSPE) للمجموعة بنجاح!' };
  } catch (e) {
    return { success: false, message: 'خطأ في حفظ الأوسبي: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function bulkImportStudents(rows, replaceAll, authToken, importOptions) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var stSheet = getOrCreateSheet_(ss, 'Students', ['Student_ID','Full_Name','Gender','Group_No','Level_Name']);
    var settings = getBlockSettingsObj_(ss);
    if (!Array.isArray(rows) || !rows.length || rows.length > 250) return {success:false, message:'يجب إرسال دفعة من 1 إلى 250 صفاً.'};
    var stage, stageData, staged = [], seen = {}, options = importOptions || {};
    if (replaceAll) {
      if (!/^[a-zA-Z0-9_-]{16,100}$/.test(String(options.importId || '')) || !Number.isInteger(options.offset) || options.offset < 0 || !Number.isInteger(options.totalCount) || options.totalCount < 1 || typeof options.isFinalBatch !== 'boolean') return {success:false, message:'بيانات عملية الاستبدال غير صالحة.'};
      stage = getOrCreateSheet_(ss, 'Students_Staging', ['Import_ID','Student_ID','Full_Name','Gender','Group_No','Level_Name']);
      stageData = stage.getDataRange().getDisplayValues();
      for (var x = 1; x < stageData.length; x++) if (String(stageData[x][0]) === options.importId) { staged.push(stageData[x].slice(1,6)); seen[String(stageData[x][1])] = true; }
      if (staged.length !== options.offset || options.offset + rows.length > options.totalCount || options.isFinalBatch !== (options.offset + rows.length === options.totalCount)) return {success:false, message:'ترتيب الدفعات أو العدد المتوقع غير متطابق؛ لم تتغير القائمة الحالية.'};
    } else {
      var existing = stSheet.getDataRange().getDisplayValues();
      for (var j = 1; j < existing.length; j++) seen[String(existing[j][0]).trim()] = true;
    }
    var cleanRows = [], skipped = 0;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i] || [], id = String(r[0] == null ? '' : r[0]).trim(), name = String(r[1] == null ? '' : r[1]).trim();
      if (id && name && id !== 'Student_ID' && id !== 'الرقم الأكاديمي' && !seen[id]) {
        cleanRows.push([id, name, String(r[2] || 'طلاب').trim(), String(r[3] || '1').trim(), String(r[4] || settings.levelName).trim()]); seen[id] = true;
      } else skipped++;
    }
    if (replaceAll && skipped) return {success:false, message:'تحتوي الدفعة على صف فارغ أو مكرر؛ لم تتغير القائمة الحالية.', invalidRows:skipped};
    if (!replaceAll) {
      if (cleanRows.length) {
        var start = stSheet.getLastRow() + 1;
        var needed = start + cleanRows.length - 1;
        if (stSheet.getMaxRows() < needed) stSheet.insertRowsAfter(stSheet.getMaxRows(), needed - stSheet.getMaxRows());
        stSheet.getRange(start, 1, cleanRows.length, 1).setNumberFormat('@');
        stSheet.getRange(start, 1, cleanRows.length, 5).setValues(cleanRows);
      }
      return {success:true, imported:cleanRows.length, skipped:skipped, message:'تم استيراد الدفعة.', summaryStats:getControlDashboardStats_(ss, settings, getCoursesList_(ss))};
    }
    var stagedRows = cleanRows.map(function(r) { return [options.importId].concat(r); });
    var stageStart = stage.getLastRow() + 1;
    var stageRequired = stageStart + stagedRows.length - 1;
    if (stage.getMaxRows() < stageRequired) stage.insertRowsAfter(stage.getMaxRows(), stageRequired - stage.getMaxRows());
    stage.getRange(stageStart, 2, stagedRows.length, 1).setNumberFormat('@');
    stage.getRange(stageStart, 1, stagedRows.length, 6).setValues(stagedRows);
    if (!options.isFinalBatch) return {success:true, imported:cleanRows.length, skipped:0, staged:options.offset + cleanRows.length, committed:false, message:'تم تجهيز الدفعة دون تغيير القائمة الحالية.'};
    var allRows = staged.concat(cleanRows);
    if (allRows.length !== options.totalCount) return {success:false, message:'عدد السجلات المجهزة لا يطابق العدد المتوقع؛ لم تتغير القائمة الحالية.'};
    var previousBackup = ss.getSheetByName('Students_Backup');
    var backup = stSheet.copyTo(ss);
    try {
      if (previousBackup) previousBackup.setName('Students_Backup_old_' + Utilities.getUuid().replace(/-/g, ''));
      backup.setName('Students_Backup');
    } catch (backupError) {
      if (previousBackup) { try { previousBackup.setName('Students_Backup'); } catch (ignored) {} }
      try { ss.deleteSheet(backup); } catch (ignored2) {}
      throw backupError;
    }
    var oldCount = Math.max(0, stSheet.getLastRow() - 1), writeCount = Math.max(oldCount, allRows.length);
    var replacement = allRows.slice();
    while (replacement.length < writeCount) replacement.push(['','','','','']);
    try {
      if (stSheet.getMaxRows() < writeCount + 1) stSheet.insertRowsAfter(stSheet.getMaxRows(), writeCount + 1 - stSheet.getMaxRows());
      stSheet.getRange(2, 1, writeCount, 1).setNumberFormat('@');
      stSheet.getRange(2, 1, writeCount, 5).setValues(replacement);
      SpreadsheetApp.flush();
    } catch (swapError) {
      try {
        var original = backup.getDataRange().getDisplayValues().slice(1).map(function(r) { return [r[0] || '',r[1] || '',r[2] || '',r[3] || '',r[4] || '']; });
        while (original.length < writeCount) original.push(['','','','','']);
        stSheet.getRange(2, 1, original.length, 5).setValues(original);
        SpreadsheetApp.flush();
      } catch (restoreError) { return {success:false, message:'فشل الاستبدال والاستعادة التلقائية. استعد القائمة من Students_Backup: ' + restoreError.message}; }
      return {success:false, message:'فشل الاستبدال وأُعيدت القائمة من النسخة الاحتياطية: ' + swapError.message};
    }
    // Preserve rows belonging to concurrent imports.
    var cleanupWarning = '';
    try {
      var cleanupRows = stage.getDataRange().getDisplayValues();
      for (var k = cleanupRows.length - 1; k >= 1;) {
        if (String(cleanupRows[k][0]) !== options.importId) { k--; continue; }
        var end = k;
        while (k >= 1 && String(cleanupRows[k][0]) === options.importId) k--;
        stage.getRange(k + 2, 1, end - k, 6).clearContent();
      }
    } catch (cleanupError) { cleanupWarning = 'تم الاستبدال لكن تعذر تنظيف التجهيز: ' + cleanupError.message; }
    try { if (previousBackup) ss.deleteSheet(previousBackup); } catch (ignored3) {}
    try { writeAuditLog_(ss, 'CONTROL', 'REPLACE_STUDENTS', options.importId + ': ' + allRows.length); } catch (ignored4) {}
    var stats = null; try { stats = getControlDashboardStats_(ss, settings, getCoursesList_(ss)); } catch (ignored5) {}
    return {success:true, imported:cleanRows.length, skipped:0, committed:true, totalImported:allRows.length, summaryStats:stats, cleanupWarning:cleanupWarning, message:'تم استبدال القائمة وحفظ النسخة الاحتياطية.'};
  } catch (e) {
    return { success: false, message: 'خطأ أثناء استيراد الطلاب: ' + e.message };
  } finally { lock.releaseLock(); }
}

function bulkImportDemonstrators(rows, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var demSheet = getOrCreateSheet_(ss, 'Demonstrators', ['Demo_ID','Demo_Name','Course_Code','Level_Name','Gender','Groups_List','Pin_Code','Status','Phone']);
    var settings = getBlockSettingsObj_(ss);
    var existingCount = demSheet.getLastRow();
    var added = [];

    for (var idx = 0; idx < rows.length; idx++) {
      var r = rows[idx];
      var name = String(r[0] || '').trim();
      var courseCode = String(r[1] || '').trim().toUpperCase();
      if (name && courseCode && name !== 'Demo_Name' && name !== 'اسم المعيد') {
        var gender = String(r[2] || 'الكل').trim();
        var groups = String(r[3] || '1,2,3,4,5,6,7,8').trim();
        var phone = String(r[4] || '').trim();
        var pin = String(r[5] || '').trim() || String(Math.floor(100000 + Math.random() * 900000));
        var newId = 'D' + ('0' + (existingCount + idx)).slice(-2);
        added.push([newId, name, courseCode, settings.levelName, gender, groups, pin, 'نشط', phone]);
      }
    }

    if (added.length === 0) return { success: false, message: 'لم يتم العثور على صفوف معيدين صالحة في الملف!' };

    demSheet.getRange(demSheet.getLastRow() + 1, 1, added.length, 9).setValues(added);
    writeAuditLog_(ss, 'CONTROL', 'IMPORT_DEMOS', 'استيراد (' + added.length + ') معيد/ة');

    var courses = getCoursesList_(ss);
    return {
      success: true,
      message: 'تم استيراد (' + added.length + ') معيد/ة وتوليد رموزهم السرية بنجاح!',
      demonstrators: getDemonstratorsList_(ss),
      trackingList: getLabTrackingStatus_(ss, courses)
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء استيراد المعيدين: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function getLabTrackingStatus_(ss, courses) {
  var demSheet = getOrCreateSheet_(ss, 'Demonstrators', []);
  var drSheet = getOrCreateSheet_(ss, 'Attendance_Drafts', []);
  var pfSheet = getOrCreateSheet_(ss, 'Participation_Final', []);
  var stSheet = getOrCreateSheet_(ss, 'Students', []);

  var demData = demSheet.getDataRange().getDisplayValues();
  var drData = drSheet.getDataRange().getValues();
  var pfData = pfSheet.getDataRange().getDisplayValues();
  var stData = stSheet.getDataRange().getDisplayValues();

  var studentGroupMap = {};
  for (var s = 1; s < stData.length; s++) {
    studentGroupMap[String(stData[s][0]).trim()] = String(stData[s][2]).trim() + '_G' + String(stData[s][3]).trim();
  }

  var partDoneMap = {};
  for (var p = 1; p < pfData.length; p++) {
    var cCode = String(pfData[p][1]).trim();
    var sid = String(pfData[p][2]).trim();
    if (studentGroupMap[sid]) partDoneMap[cCode + '_' + studentGroupMap[sid]] = true;
  }

  var sessionMap = {};
  var now = new Date();
  for (var j = 1; j < drData.length; j++) {
    var sKey = String(drData[j][0]).trim();
    var status = String(drData[j][6]).trim();
    var createdAt = new Date(drData[j][5]);
    var remHours = isNaN(createdAt.getTime()) ? 72 : Math.max(0, Math.round(72 - (now - createdAt) / 3600000));
    sessionMap[sKey] = { status: status, remHours: remHours };
  }

  var courseLabsMap = {};
  for (var c = 0; c < courses.length; c++) {
    courseLabsMap[courses[c].code] = parseNum_(courses[c].labsCount, 5);
  }

  var report = [];
  for (var i = 1; i < demData.length; i++) {
    if (!String(demData[i][0]).trim() || String(demData[i][7]).trim() === 'موقوف') continue;
    var dName = demData[i][1];
    var dCourse = demData[i][2];
    var genderRaw = String(demData[i][4]).trim();
    var assignmentRules = parseAssignmentRules_(genderRaw, demData[i][5]);
    var genders = ['طالبات', 'طلاب'];
    var reqLabs = courseLabsMap[dCourse] || 5;

    for (var gi = 0; gi < genders.length; gi++) {
      var gnd = genders[gi];
      var rawGroups = [].concat.apply([], assignmentRules.filter(function(r) { return r.gender === 'الكل' || r.gender === gnd; }).map(function(r) { return r.groups; })).filter(function(g, i, a) { return a.indexOf(g) === i; });
      for (var gr = 0; gr < rawGroups.length; gr++) {
        var grp = rawGroups[gr].trim();
        if (!grp) continue;
        var submittedList = [], draftList = [], missingList = [];
        for (var l = 1; l <= reqLabs; l++) {
          var key = dCourse + '_L' + l + '_' + gnd + '_G' + grp;
          if (!sessionMap[key]) missingList.push('معمل ' + l);
          else if (sessionMap[key].status === 'SUBMITTED') submittedList.push('معمل ' + l);
          else draftList.push('معمل ' + l + ' (' + sessionMap[key].remHours + ' س)');
        }

        var isPartSubmitted = Boolean(partDoneMap[dCourse + '_' + gnd + '_G' + grp]);
        report.push({
          demoName: dName,
          courseCode: dCourse,
          genderGroup: gnd + ' - م' + grp,
          progressText: submittedList.length + ' من ' + reqLabs,
          draftLabs: draftList.length ? draftList.join('، ') : 'لا يوجد',
          missingLabs: missingList.length ? missingList.join('، ') : 'مكتمل ✅',
          partStatus: isPartSubmitted ? 'تم الرصد ✅' : 'لم يرصد ❌',
          isPartDone: isPartSubmitted,
          isComplete: (missingList.length === 0 && draftList.length === 0 && isPartSubmitted)
        });
      }
    }
  }
  return report;
}

function refreshTrackingData(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = getBlockSettingsObj_(ss);
  var courses = getCoursesList_(ss);
  return {
    success: true,
    trackingList: getLabTrackingStatus_(ss, courses),
    summaryStats: getControlDashboardStats_(ss, settings, courses)
  };
}

function getCoursesList_(ss) {
  var sh = getOrCreateSheet_(ss, 'Courses', ['Course_Code','Course_Name','Labs_Count','Max_Score']);
  var data = sh.getDataRange().getDisplayValues();
  var rawData = sh.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim()) {
      var rawScore = (data[i].length >= 5 && String(data[i][3]).indexOf('%') !== -1) ? rawData[i][4] : rawData[i][3];
      list.push({
        code: String(data[i][0]).trim(),
        name: String(data[i][1]).trim(),
        labsCount: parseNum_(data[i][2], 5),
        maxScore: parseNum_(rawScore, 10)
      });
    }
  }
  return list;
}

function getDemonstratorsList_(ss) {
  var sh = getOrCreateSheet_(ss, 'Demonstrators', []);
  var data = sh.getDataRange().getDisplayValues();
  var list = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim()) {
      list.push({
        id: String(data[i][0]), name: String(data[i][1]), courseCode: String(data[i][2]),
        levelName: String(data[i][3]), gender: String(data[i][4]), groups: String(data[i][5]), rules: parseAssignmentRules_(String(data[i][4]), data[i][5]),
        pin: String(data[i][6]), status: String(data[i][7] || 'نشط'), phone: String(data[i][8] || '')
      });
    }
  }
  return list;
}

function getControlDashboardStats_(ss, settingsObj, coursesList) {
  var settings = settingsObj || getBlockSettingsObj_(ss);
  var courses = coursesList || getCoursesList_(ss);
  var totalLabs = 0;
  for (var c = 0; c < courses.length; c++) totalLabs += parseNum_(courses[c].labsCount, 0);
  if (totalLabs <= 0) totalLabs = 22;

  var stSh = ss.getSheetByName('Students');
  var afSh = ss.getSheetByName('Attendance_Final');
  var total = stSh ? Math.max(0, stSh.getLastRow() - 1) : 0;
  var w1 = 0, w2 = 0, w3 = 0;

  if (afSh && afSh.getLastRow() > 1) {
    var afData = afSh.getDataRange().getDisplayValues();
    var absMap = {};
    for (var i = 1; i < afData.length; i++) {
      var sid = String(afData[i][3]).trim();
      if (sid && parseNum_(afData[i][4], 1) === 0) absMap[sid] = (absMap[sid] || 0) + 1;
    }
    var sids = Object.keys(absMap);
    for (var k = 0; k < sids.length; k++) {
      var pct = (absMap[sids[k]] / totalLabs) * 100;
      var st = evaluateWarningState_(pct, settings);
      if (st.code === 'BARRED' || st.code === 'W3') w3++;
      else if (st.code === 'W2') w2++;
      else if (st.code === 'W1') w1++;
    }
  }
  return { totalStudents: total, w1: w1, w2: w2, w3: w3 };
}

function countCourseSubmittedLabs_(ss, courseCode, gender, groupNo, levelName) {
  var sh = ss.getSheetByName('Attendance_Drafts');
  if (!sh) return 0;
  var drData = sh.getDataRange().getDisplayValues();
  var count = 0;
  for (var i = 1; i < drData.length; i++) {
    if (drData[i][1] === courseCode && drData[i][3] === gender && String(drData[i][4]) === String(groupNo) && drData[i][6] === 'SUBMITTED' && (!levelName || findDraftRow_(ss, drData, courseCode, levelName, drData[i][2], gender, groupNo) === i)) {
      count++;
    }
  }
  return count;
}

function getCourseParticipationDraft_(ss, courseCode, gender, groupNo, levelName) {
  var sh = ss.getSheetByName('Attendance_Drafts');
  if (!sh) return {};
  var drData = sh.getDataRange().getValues();
  var merged = {}, updated = {};
  for (var i = 1; i < drData.length; i++) {
    if (String(drData[i][1]) === courseCode && String(drData[i][3]) === gender && String(drData[i][4]) === String(groupNo) && (!levelName || findDraftRow_(ss, drData, courseCode, levelName, drData[i][2], gender, groupNo) === i)) {
      try {
        var jsonMap = JSON.parse(drData[i][8] || '{}');
        var stIds = Object.keys(jsonMap);
        for (var k = 0; k < stIds.length; k++) {
          var stId = stIds[k];
          var changed = new Date(drData[i][9] || drData[i][5]).getTime() || 0;
          if (jsonMap[stId].partScore !== undefined && (updated[stId] === undefined || changed >= updated[stId])) {
            merged[stId] = jsonMap[stId].partScore; updated[stId] = changed;
          }
        }
      } catch (e) {}
    }
  }
  return merged;
}


function getDemoLabStatuses(levelName, gender, groupNo, authToken) {
  var auth = requireAuth_(authToken, ['DEMO']);
  if (!auth.success) return auth;
  var demo = auth.session.demo;
  if (!demo || String(levelName) !== String(demo.levelName) || !validateDemoScope_(demo, demo.courseCode, gender, groupNo, null)) return {success:false, message:'المجموعة أو المستوى خارج نطاق التكليف.'};
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('Attendance_Drafts');
    var rows = sh ? sh.getDataRange().getDisplayValues() : [], statuses = [];
    for (var lab = 1; lab <= Number(demo.requiredLabs); lab++) {
      var row = findDraftRow_(ss, rows, demo.courseCode, demo.levelName, lab, gender, groupNo);
      var status = row < 0 ? 'NEW' : String(rows[row][6] || 'DRAFT').trim();
      statuses.push({labNo:lab, status:status === 'SUBMITTED' ? 'SUBMITTED' : status === 'DRAFT' ? 'DRAFT' : status === 'NEW' ? 'NEW' : 'UNKNOWN'});
    }
    return {success:true, statuses:statuses};
  } catch (e) { return {success:false, message:'تعذر جلب حالات المعامل: ' + e.message}; }
}
