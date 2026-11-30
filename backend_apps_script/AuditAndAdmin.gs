// ============================================================================
// ملف الرقابة والأرشفة والإدارة المتقدمة - منظومة كنترول المعامل (AuditAndAdmin.gs)
// ============================================================================

function writeAuditLog_(ss, actorRole, actionType, details) {
  try {
    var sh = getOrCreateSheet_(ss, 'Audit_Log', ['Timestamp', 'Role', 'Action', 'Details']);
    sh.appendRow([new Date(), actorRole || 'CONTROL', actionType || '', details || '']);
  } catch (e) {}
}

function notifyControlAdminEmail_(ss, subject, bodyText) {
  try {
    var email = Session.getEffectiveUser().getEmail();
    if (!email) return;
    var settings = getBlockSettingsObj_(ss);
    var fullSubject = '[' + settings.blockName + '] ' + subject;
    var fullBody = bodyText + '\n\nالنظام: ' + settings.blockName + ' (' + settings.levelName + ')';
    MailApp.sendEmail(email, fullSubject, fullBody);
  } catch (e) {}
}

// مشغل زمني كل ساعة لتسليم المسودات التي تجاوزت 72 ساعة تلقائياً
function autoSubmitExpiredDrafts() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var drSheet = ss.getSheetByName('Attendance_Drafts');
  if (!drSheet) return;
  var drData = drSheet.getDataRange().getValues();
  var now = new Date();

  for (var i = 1; i < drData.length; i++) {
    if (String(drData[i][6]).trim() === 'DRAFT') {
      var createdAt = new Date(drData[i][5]);
      if (!isNaN(createdAt.getTime())) {
        var diffHours = (now - createdAt) / (1000 * 60 * 60);
        if (diffHours >= 72) {
          var result = submitAttendanceFinalInternal_(String(drData[i][0]), 'AUTO_3DAYS', null, true);
          if (result && result.success) {
            writeAuditLog_(ss, 'SYSTEM_TRIGGER', 'AUTO_SUBMIT_72H', 'تسليم تلقائي للجلسة: ' + drData[i][0]);
            notifyControlAdminEmail_(ss, 'إرسال تلقائي لمسودة بعد 72 ساعة', 'تم اعتماد مسودة التحضير تلقائياً لمرور 72 ساعة على الجلسة: ' + drData[i][0]);
          }
        }
      }
    }
  }
  } finally {
    lock.releaseLock();
  }
}

// أرشفة نسخة كاملة من قاعدة البيانات في Google Drive قبل التصفير
function archiveCurrentBlockToDrive(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = getBlockSettingsObj_(ss);
    var folderName = 'أرشيف_كنترول_المعامل';
    var folders = DriveApp.getFoldersByName(folderName);
    var archiveFolder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    var dateStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var copyName = 'أرشيف_' + settings.blockName + '_' + settings.levelName + '_' + dateStamp;
    var file = DriveApp.getFileById(ss.getId());
    file.makeCopy(copyName, archiveFolder);

    writeAuditLog_(ss, 'ADMIN', 'ARCHIVE_BLOCK', 'تم إنشاء نسخة أرشيف في Drive باسم: ' + copyName);
    notifyControlAdminEmail_(
      ss,
      'أرشفة نسخة البلوك في Google Drive',
      'تم حفظ نسخة أرشيف للبلوك في مجلد (' + folderName + ') باسم:\n' + copyName
    );

    return {
      success: true,
      message: 'تم حفظ نسخة الأرشيف بنجاح في Google Drive داخل مجلد (' + folderName + ') باسم: ' + copyName
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء الأرشفة في Drive: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

// جلب آخر 30 حركة من سجل الرقابة Audit_Log للمدير العام
function getAuditLogsList(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('Audit_Log');
    if (!sh || sh.getLastRow() <= 1) return { success: true, logs: [] };
    var data = sh.getDataRange().getDisplayValues();
    var logs = [];
    for (var i = data.length - 1; i >= 1 && logs.length < 30; i--) {
      logs.push({
        time: data[i][0],
        role: data[i][1],
        action: data[i][2],
        details: data[i][3]
      });
    }
    return { success: true, logs: logs };
  } catch (e) {
    return { success: false, message: 'تعذر قراءة سجل الرقابة: ' + e.message };
  }
}

function resolveReopenLevel_(ss, gender, groupNo, levelName) {
  if (levelName) return String(levelName).trim();
  var rows = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
  var levels = {};
  for (var i = 1; i < rows.length; i++) if (String(rows[i][2]).trim() === String(gender).trim() && String(rows[i][3]).trim() === String(groupNo).trim()) levels[String(rows[i][4] || '').trim()] = true;
  var keys = Object.keys(levels);
  return keys.length === 1 && keys[0] ? keys[0] : '';
}

function reopenSubmittedLab(courseCode, labNo, gender, groupNo, levelName, authToken) {
  if (authToken === undefined) { authToken = levelName; levelName = ''; }
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = getBlockSettingsObj_(ss);
    var courses = getCoursesList_(ss);
    var drSheet = getOrCreateSheet_(ss, 'Attendance_Drafts', []);
    var finSheet = getOrCreateSheet_(ss, 'Attendance_Final', []);
    levelName = resolveReopenLevel_(ss, gender, groupNo, levelName);
    if (!levelName) return { success: false, message: 'يرجى تحديد المستوى الدراسي للمجموعة قبل إعادة الفتح.' };

    var drData = drSheet.getDataRange().getValues();
    var targetRow = findDraftRow_(ss, drData, courseCode, levelName, labNo, gender, groupNo);
    var foundDraft = false;
    for (var i = 1; i < drData.length; i++) {
      if (i === targetRow) {
        if (String(drData[i][6]).trim() !== 'SUBMITTED') {
          return { success: false, message: 'هذا المعمل مفتوح بالفعل كمسودة أو لم يتم إرساله بعد!' };
        }
        drSheet.getRange(i + 1, 6).setValue(new Date());
        drSheet.getRange(i + 1, 7).setValue('DRAFT');
        foundDraft = true;
        break;
      }
    }

    if (!foundDraft) return { success: false, message: 'لم يتم العثور على سجل مرسل لهذا المعمل!' };

    var stData = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
    var groupStudentIds = {};
    for (var s = 1; s < stData.length; s++) {
      if (String(stData[s][2]).trim() === String(gender).trim() && String(stData[s][3]).trim() === String(groupNo).trim() && String(stData[s][4] || '').trim() === levelName) {
        groupStudentIds[String(stData[s][0]).trim()] = true;
      }
    }

    if (finSheet.getLastRow() > 1) {
      var finData = finSheet.getDataRange().getValues();
      var keptRows = [finData[0]];
      for (var j = 1; j < finData.length; j++) {
        var rCourse = String(finData[j][1]).trim();
        var rLab = String(finData[j][2]).trim();
        var rSid = String(finData[j][3]).trim();
        var isTarget = (rCourse === String(courseCode).trim() && rLab === String(labNo).trim() && groupStudentIds[rSid]);
        if (!isTarget) keptRows.push(finData[j]);
      }
      finSheet.clearContents();
      finSheet.getRange(1, 1, keptRows.length, keptRows[0].length).setValues(keptRows);
    }

    writeAuditLog_(ss, 'CONTROL', 'REOPEN_LAB', courseCode + ' - معمل ' + labNo + ' (' + gender + ' م' + groupNo + ')');

    return {
      success: true,
      message: 'تم فك قفل (المعمل ' + labNo + ' - مقرر ' + courseCode + ') لـ (' + gender + ' - مجموعة ' + groupNo + ') بنجاح!',
      trackingList: getLabTrackingStatus_(ss, courses),
      summaryStats: getControlDashboardStats_(ss, settings, courses)
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء فك القفل: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function reopenSubmittedParticipation(courseCode, gender, groupNo, levelName, authToken) {
  if (authToken === undefined) { authToken = levelName; levelName = ''; }
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    levelName = resolveReopenLevel_(ss, gender, groupNo, levelName);
    if (!levelName) return { success: false, message: 'يرجى تحديد المستوى الدراسي للمجموعة قبل إعادة الفتح.' };
    var pfSheet = getOrCreateSheet_(ss, 'Participation_Final', []);
    var stData = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();

    var groupStudentIds = {};
    for (var s = 1; s < stData.length; s++) {
      if (String(stData[s][2]).trim() === String(gender).trim() && String(stData[s][3]).trim() === String(groupNo).trim() && String(stData[s][4] || '').trim() === levelName) {
        groupStudentIds[String(stData[s][0]).trim()] = true;
      }
    }

    if (pfSheet.getLastRow() <= 1) return { success: false, message: 'لا توجد درجات مشاركة مرسلة لهذا المقرر بعد!' };

    var pfData = pfSheet.getDataRange().getValues();
    var keptRows = [pfData[0]];
    var removedCount = 0;

    for (var j = 1; j < pfData.length; j++) {
      var rCourse = String(pfData[j][1]).trim();
      var rSid = String(pfData[j][2]).trim();
      if (rCourse === String(courseCode).trim() && groupStudentIds[rSid]) removedCount++;
      else keptRows.push(pfData[j]);
    }

    if (removedCount === 0) return { success: false, message: 'لم يتم إرسال درجات المشاركة لهذه المجموعة بعد!' };

    pfSheet.clearContents();
    pfSheet.getRange(1, 1, keptRows.length, keptRows[0].length).setValues(keptRows);

    writeAuditLog_(ss, 'CONTROL', 'REOPEN_PARTICIPATION', courseCode + ' (' + gender + ' م' + groupNo + ')');

    var courses = getCoursesList_(ss);
    return {
      success: true,
      message: 'تم إعادة فتح رصد درجات المشاركة لمقرر (' + courseCode + ') - (' + gender + ' مجموعة ' + groupNo + ') بنجاح!',
      trackingList: getLabTrackingStatus_(ss, courses)
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء فتح المشاركة: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function excuseStudentAbsence(studentId, courseCode, labNo, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var afSheet = getOrCreateSheet_(ss, 'Attendance_Final', []);
    var afData = afSheet.getDataRange().getValues();
    var updated = false;

    for (var i = 1; i < afData.length; i++) {
      if (String(afData[i][1]).trim() === String(courseCode).trim() &&
          String(afData[i][2]).trim() === String(labNo).trim() &&
          String(afData[i][3]).trim() === String(studentId).trim()) {
        afSheet.getRange(i + 1, 5).setValue(1);
        afSheet.getRange(i + 1, 6).setValue('EXCUSED_BY_CONTROL');
        updated = true;
      }
    }

    if (!updated) return { success: false, message: 'لم يتم العثور على سجل الغياب المحدد.' };
    writeAuditLog_(ss, 'CONTROL', 'EXCUSE_ABSENCE', 'الطالب ' + studentId + ' في ' + courseCode + ' معمل ' + labNo);

    return {
      success: true,
      message: 'تم قبول العذر وتحويل غياب الطالب في (' + courseCode + ' - معمل ' + labNo + ') إلى حاضر!',
      updatedReport: searchStudentReportInternal_(studentId, true)
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء تعديل الغياب: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function resetRecordsForNewBlock(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ['Attendance_Drafts', 'Attendance_Final', 'Participation_Final', 'OSPE_Scores'];
    for (var i = 0; i < sheets.length; i++) {
      var sh = ss.getSheetByName(sheets[i]);
      if (sh && sh.getLastRow() > 1) {
        sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
      }
    }
    writeAuditLog_(ss, 'ADMIN', 'RESET_NEW_BLOCK', 'تصفير سجلات المعامل والدرجات لبدء بلوك جديد');
    var settings = getBlockSettingsObj_(ss);
    var courses = getCoursesList_(ss);
    return {
      success: true,
      message: 'تم تصفير سجلات المعامل والدرجات بنجاح مع الاحتفاظ بكشف الطلاب!',
      trackingList: getLabTrackingStatus_(ss, courses),
      summaryStats: getControlDashboardStats_(ss, settings, courses)
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء التصفير: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}


// Trigger entry point is private to prevent unauthenticated google.script.run calls.
function runScheduledWeeklyBackup_() {
  return performWeeklyBackup_('SYSTEM_TRIGGER', 'نسخ مجدول');
}

// The public name is retained, but browser calls must authenticate as ADMIN.
function runScheduledWeeklyBackup(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  return performWeeklyBackup_('ADMIN', backupActor_());
}

function backupActor_() {
  var email = '';
  try { email = Session.getActiveUser().getEmail(); } catch (e) {}
  return email ? 'جلسة مدير؛ حساب Google الظاهر: ' + email : 'المدير (الهوية الاسمية غير متاحة في الجلسة)';
}

function performWeeklyBackup_(actor, actorName) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return {success:false, message:'توجد عملية أخرى قيد التنفيذ؛ حاول لاحقاً.'};
  var ss;
  try {
    var props = PropertiesService.getScriptProperties();
    var sheetId = props.getProperty('WEEKLY_BACKUP_SHEET_ID');
    ss = sheetId ? SpreadsheetApp.openById(sheetId) : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) throw new Error('تعذر تحديد ملف جدول البيانات.');
    var folder = null, folderId = props.getProperty('WEEKLY_BACKUP_FOLDER_ID');
    if (folderId) { try { folder = DriveApp.getFolderById(folderId); } catch (ignored) {} }
    if (!folder) { var folders = DriveApp.getFoldersByName('نسخ_احتياطي_كنترول_المعامل'); folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('نسخ_احتياطي_كنترول_المعامل'); }
    var now = new Date(), stamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
    var name = 'Backup_LabControl_' + stamp;
    var copy = DriveApp.getFileById(ss.getId()).makeCopy(name, folder);
    props.setProperty('WEEKLY_BACKUP_FOLDER_ID', folder.getId());
    props.setProperty('WEEKLY_BACKUP_LAST_AT', now.toISOString());
    props.setProperty('WEEKLY_BACKUP_SHEET_ID', ss.getId());
    writeAuditLog_(ss, actor, 'WEEKLY_BACKUP_SUCCESS', actorName + ' — ' + name);
    var cleanupErrors = 0;
    try {
      var backups = [], files = folder.getFiles();
      while (files.hasNext()) {
        var f = files.next();
        if (/^Backup_LabControl_\d{4}-\d{2}-\d{2}_\d{4}$/.test(f.getName())) backups.push(f);
      }
      backups.sort(function(a,b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime() || (a.getId() === copy.getId() ? -1 : b.getId() === copy.getId() ? 1 : 0); });
      for (var i=12; i<backups.length; i++) { try { backups[i].setTrashed(true); } catch (err) { cleanupErrors++; } }
    } catch (err) { cleanupErrors++; }
    if (cleanupErrors) writeAuditLog_(ss, actor, 'WEEKLY_BACKUP_CLEANUP_FAILED', 'تعذر حذف ' + cleanupErrors + ' من النسخ القديمة');
    return {success:true, message:'تم إنشاء النسخة ' + name + (cleanupErrors ? '؛ تعذر حذف بعض النسخ القديمة.' : ''), cleanupErrors:cleanupErrors};
  } catch(e) {
    if (!ss) { try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (ignored) {} }
    if (ss) writeAuditLog_(ss, actor, 'WEEKLY_BACKUP_FAILED', actorName + ' — ' + e.message);
    return {success:false, message:'تعذر إنشاء النسخة الاحتياطية: ' + e.message};
  } finally { lock.releaseLock(); }
}

function getWeeklyBackupStatus(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  try {
    var triggers;
    try { triggers = ScriptApp.getProjectTriggers(); } catch (err) { return {success:false, message:backupTriggerErrorMessage_(err, 'تعذر قراءة المشغّلات: ', true)}; }
    var enabled = false;
    for (var i=0; i<triggers.length; i++) if (triggers[i].getHandlerFunction() === 'runScheduledWeeklyBackup_') enabled = true;
    var props = PropertiesService.getScriptProperties(), folderId = props.getProperty('WEEKLY_BACKUP_FOLDER_ID'), folder = null;
    if (folderId) { try { folder = DriveApp.getFolderById(folderId); } catch (ignored) {} }
    if (!folder) { var folders = DriveApp.getFoldersByName('نسخ_احتياطي_كنترول_المعامل'); if (folders.hasNext()) folder = folders.next(); }
    return {success:true, enabled:enabled, lastBackup:props.getProperty('WEEKLY_BACKUP_LAST_AT') || '', folderUrl:folder ? folder.getUrl() : ''};
  } catch(e) { return {success:false, message:backupTriggerErrorMessage_(e, 'تعذر قراءة حالة النسخ الاحتياطي: ')}; }
}

function toggleWeeklyBackupTrigger(authToken, enable) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  if (typeof enable !== 'boolean') return {success:false, message:'قيمة التفعيل غير صالحة.'};
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return {success:false, message:'النظام مشغول؛ حاول لاحقاً.'};
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    PropertiesService.getScriptProperties().setProperty('WEEKLY_BACKUP_SHEET_ID', ss.getId());
    try {
      var triggers = ScriptApp.getProjectTriggers();
      for (var i=0; i<triggers.length; i++) if (['runScheduledWeeklyBackup_', 'runScheduledWeeklyBackup'].indexOf(triggers[i].getHandlerFunction()) !== -1) ScriptApp.deleteTrigger(triggers[i]);
      if (enable) ScriptApp.newTrigger('runScheduledWeeklyBackup_').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(2).everyWeeks(1).create();
    } catch (err) { return {success:false, message:backupTriggerErrorMessage_(err, 'تعذر تعديل المشغّل: ', true)}; }
    writeAuditLog_(ss, 'ADMIN', 'WEEKLY_BACKUP_TRIGGER', backupActor_() + (enable ? ' — تفعيل النسخ الأسبوعي' : ' — إيقاف النسخ الأسبوعي'));
    return {success:true, message:enable ? 'تم تفعيل النسخ الأسبوعي.' : 'تم إيقاف النسخ الأسبوعي.'};
  } catch(e) { return {success:false, message:backupTriggerErrorMessage_(e, 'تعذر تعديل المشغّل: ')}; }
  finally { lock.releaseLock(); }
}

function runManualBackupNow(authToken) {
  var auth = requireAuth_(authToken, ['ADMIN']);
  if (!auth.success) return auth;
  return performWeeklyBackup_('ADMIN', backupActor_());
}


// Run once in the Apps Script editor to grant project and Drive permissions.
function authorizeBackupTriggers() {
  ScriptApp.getProjectTriggers();
  DriveApp.getRootFolder();
}

function backupTriggerErrorMessage_(error, prefix, triggerOperation) {
  var message = String(error && error.message || error || '');
  if ((triggerOperation || /scriptapp|script\.scriptapp|script service|المشغّل|المشغلات/i.test(message)) && /permission|authoriz|scope|access|صلاح|تفويض|إذن/i.test(message)) {
    return 'يلزم تفويض المشغّلات: شغّل الدالة authorizeBackupTriggers من محرر Apps Script مرة واحدة، ووافق على الأذونات، ثم حدّث الصفحة.';
  }
  return prefix + message;
}
