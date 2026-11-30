// ============================================================================
// ملف التقارير والكشوفات التفصيلية - منظومة كنترول المعامل (Reports.gs)
// ============================================================================

function generateCustomControlReport(options, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = getBlockSettingsObj_(ss);
    var courses = getCoursesList_(ss);
    var totalBlockLabs = 0;
    for (var c = 0; c < courses.length; c++) totalBlockLabs += parseNum_(courses[c].labsCount, 0);
    if (totalBlockLabs <= 0) totalBlockLabs = 22;

    var reportType = options.reportType || 'MASTER_40';
    var genderFilter = options.genderFilter || 'ALL';
    var groupFilter = options.groupFilter || 'ALL';
    var courseFilter = options.courseFilter || 'ALL';

    var stData = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
    var afData = getOrCreateSheet_(ss, 'Attendance_Final', []).getDataRange().getDisplayValues();
    var pfData = getOrCreateSheet_(ss, 'Participation_Final', []).getDataRange().getDisplayValues();
    var ospeData = getOrCreateSheet_(ss, 'OSPE_Scores', []).getDataRange().getDisplayValues();

    var students = [];
    for (var i = 1; i < stData.length; i++) {
      var sid = String(stData[i][0]).trim();
      if (!sid) continue;
      var gnd = String(stData[i][2]).trim();
      var grp = String(stData[i][3]).trim();
      if (genderFilter !== 'ALL' && gnd !== genderFilter) continue;
      if (groupFilter !== 'ALL' && grp !== String(groupFilter).trim()) continue;
      students.push({ id: sid, name: stData[i][1], gender: gnd, group: grp });
    }

    var labStatusMap = {};
    var totalAttMap = {}, totalAbsMap = {};
    for (var j = 1; j < afData.length; j++) {
      var cCode = String(afData[j][1]).trim();
      var lNo = String(afData[j][2]).trim();
      var stId = String(afData[j][3]).trim();
      var pres = parseNum_(afData[j][4], 0);
      if (!stId) continue;
      if (!labStatusMap[stId]) labStatusMap[stId] = {};
      labStatusMap[stId][cCode + '_L' + lNo] = pres;
      if (pres === 1) totalAttMap[stId] = (totalAttMap[stId] || 0) + 1;
      else totalAbsMap[stId] = (totalAbsMap[stId] || 0) + 1;
    }

    var partMap = {};
    for (var k = 1; k < pfData.length; k++) {
      var pCourse = String(pfData[k][1]).trim();
      var pSid = String(pfData[k][2]).trim();
      if (pSid && pCourse) {
        if (!partMap[pSid]) partMap[pSid] = {};
        partMap[pSid][pCourse] = parseNum_(pfData[k][3], 0);
      }
    }

    var ospeMap = {};
    for (var m = 1; m < ospeData.length; m++) {
      var oSid = String(ospeData[m][1]).trim();
      if (oSid) ospeMap[oSid] = parseNum_(ospeData[m][4], 0);
    }

    var scopeLabel = (genderFilter === 'ALL' ? 'جميع الطلاب والطالبات' : genderFilter) +
                     (groupFilter === 'ALL' ? ' - كل المجموعات' : ' - المجموعة ' + groupFilter);

    var targetCourses = [];
    for (var tc = 0; tc < courses.length; tc++) {
      if (courseFilter === 'ALL' || courses[tc].code === courseFilter) targetCourses.push(courses[tc]);
    }

    // 1. كشف الحضور والغياب التفصيلي بالمعامل
    if (reportType === 'ATTENDANCE_MATRIX') {
      var headers = ['م', 'الرقم الأكاديمي', 'اسم الطالب الكامل', 'النوع', 'المجموعة'];
      var labKeys = [];
      for (var t1 = 0; t1 < targetCourses.length; t1++) {
        var cr1 = targetCourses[t1];
        for (var l = 1; l <= cr1.labsCount; l++) {
          headers.push(cr1.code + '-م' + l);
          labKeys.push(cr1.code + '_L' + l);
        }
      }
      headers.push('حضور', 'غياب', 'نسبة الغياب %', 'حالة الإنذار', 'درجة الحضور (' + settings.attendanceMax + ')');

      var rows = [headers];
      for (var s1 = 0; s1 < students.length; s1++) {
        var st1 = students[s1];
        var r1 = [s1 + 1, st1.id, st1.name, st1.gender, st1.group];
        var sAtt = 0, sAbs = 0;
        for (var lk = 0; lk < labKeys.length; lk++) {
          var kKey = labKeys[lk];
          var val = (labStatusMap[st1.id] && labStatusMap[st1.id][kKey] !== undefined) ? labStatusMap[st1.id][kKey] : null;
          if (val === 1) { r1.push('✓ حاضر'); sAtt++; }
          else if (val === 0) { r1.push('✗ غائب'); sAbs++; }
          else { r1.push('-'); }
        }
        var allAbs = totalAbsMap[st1.id] || 0;
        var absPct = totalBlockLabs > 0 ? (allAbs / totalBlockLabs) * 100 : 0;
        var warnObj = evaluateWarningState_(absPct, settings);
        var attScore = totalBlockLabs > 0 ? Math.ceil(((totalBlockLabs - allAbs) / totalBlockLabs) * settings.attendanceMax) : settings.attendanceMax;

        r1.push(sAtt, sAbs, absPct.toFixed(1) + '%', warnObj.label, attScore);
        rows.push(r1);
      }

      var crsTitle = courseFilter === 'ALL' ? 'جميع المقررات' : courseFilter;
      return {
        success: true,
        title: 'كشف الحضور والغياب التفصيلي بالمعامل (' + crsTitle + ') - ' + scopeLabel,
        fileName: 'كشف_الحضور_التفصيلي_' + crsTitle + '.csv',
        rows: rows
      };
    }

    // 2. كشف درجات المشاركة التفصيلي
    if (reportType === 'PARTICIPATION_REPORT') {
      var headers2 = ['م', 'الرقم الأكاديمي', 'اسم الطالب الكامل', 'النوع', 'المجموعة'];
      var totMax = 0;
      for (var t2 = 0; t2 < targetCourses.length; t2++) {
        headers2.push(targetCourses[t2].name + ' (' + targetCourses[t2].maxScore + ')');
        totMax += parseNum_(targetCourses[t2].maxScore, 0);
      }
      headers2.push('مجموع المشاركة (' + totMax + ')');

      var rows2 = [headers2];
      for (var s2 = 0; s2 < students.length; s2++) {
        var st2 = students[s2];
        var r2 = [s2 + 1, st2.id, st2.name, st2.gender, st2.group];
        var sumP = 0;
        for (var tc2 = 0; tc2 < targetCourses.length; tc2++) {
          var cObj = targetCourses[tc2];
          var hasVal = (partMap[st2.id] && partMap[st2.id][cObj.code] !== undefined);
          if (hasVal) {
            var sc = parseNum_(partMap[st2.id][cObj.code], 0);
            sumP += sc;
            r2.push(sc);
          } else {
            r2.push('لم يُرصد');
          }
        }
        r2.push(Math.round(sumP * 100) / 100);
        rows2.push(r2);
      }

      var crsTitle2 = courseFilter === 'ALL' ? 'جميع المقررات' : courseFilter;
      return {
        success: true,
        title: 'كشف درجات المشاركة العملي (' + crsTitle2 + ') - ' + scopeLabel,
        fileName: 'كشف_درجات_المشاركة_' + crsTitle2 + '.csv',
        rows: rows2
      };
    }

    // 3. كشف المنذرين والمحرومين فقط
    if (reportType === 'WARNINGS_ONLY') {
      var headers3 = ['م', 'الرقم الأكاديمي', 'اسم الطالب الكامل', 'النوع', 'المجموعة', 'الحضور المرصود', 'الغياب المرصود', 'نسبة الغياب %', 'حالة الإنذار / الحرمان'];
      var rows3 = [headers3];
      var counter = 1;
      for (var s3 = 0; s3 < students.length; s3++) {
        var st3 = students[s3];
        var att3 = totalAttMap[st3.id] || 0;
        var abs3 = totalAbsMap[st3.id] || 0;
        var absPct3 = totalBlockLabs > 0 ? (abs3 / totalBlockLabs) * 100 : 0;
        var warnObj3 = evaluateWarningState_(absPct3, settings);
        if (warnObj3.code !== 'OK') {
          rows3.push([counter++, st3.id, st3.name, st3.gender, st3.group, att3, abs3, absPct3.toFixed(1) + '%', warnObj3.fullLabel]);
        }
      }
      return {
        success: true,
        title: 'كشف الطلاب المنذرين والمحرومين - ' + scopeLabel,
        fileName: 'كشف_الإنذارات_والحرمان.csv',
        rows: rows3
      };
    }

    // 4. الكشف الشامل النهائي
    var grandMax = settings.attendanceMax + settings.practicalMax + settings.ospeMax;
    var headers4 = ['م', 'الرقم الأكاديمي', 'اسم الطالب الكامل', 'النوع', 'المجموعة', 'حضور', 'غياب', 'نسبة الغياب %', 'حالة الإنذار', 'درجة الحضور (' + settings.attendanceMax + ')'];
    for (var c4 = 0; c4 < courses.length; c4++) {
      headers4.push('مشاركة ' + courses[c4].name + ' (' + courses[c4].maxScore + ')');
    }
    headers4.push('إجمالي المشاركة (' + settings.practicalMax + ')', 'امتحان OSPE (' + settings.ospeMax + ')', 'المجموع النهائي (' + grandMax + ')');

    var rows4 = [headers4];
    for (var s4 = 0; s4 < students.length; s4++) {
      var st4 = students[s4];
      var att4 = totalAttMap[st4.id] || 0;
      var abs4 = totalAbsMap[st4.id] || 0;
      var absPct4 = totalBlockLabs > 0 ? (abs4 / totalBlockLabs) * 100 : 0;
      var warnObj4 = evaluateWarningState_(absPct4, settings);
      var attScore4 = totalBlockLabs > 0 ? Math.ceil(((totalBlockLabs - abs4) / totalBlockLabs) * settings.attendanceMax) : settings.attendanceMax;

      var r4 = [s4 + 1, st4.id, st4.name, st4.gender, st4.group, att4, abs4, absPct4.toFixed(1) + '%', warnObj4.label, attScore4];
      var sumPart4 = 0;
      for (var cp = 0; cp < courses.length; cp++) {
        var cCode4 = courses[cp].code;
        var sc4 = (partMap[st4.id] && partMap[st4.id][cCode4] !== undefined) ? parseNum_(partMap[st4.id][cCode4], 0) : 0;
        sumPart4 += sc4;
        r4.push(sc4);
      }
      var ospeScore4 = ospeMap[st4.id] || 0;
      var finalTotal4 = Math.round((attScore4 + sumPart4 + ospeScore4) * 100) / 100;
      r4.push(Math.round(sumPart4 * 100) / 100, ospeScore4, finalTotal4);
      rows4.push(r4);
    }

    return {
      success: true,
      title: 'الكشف النهائي الشامل (' + grandMax + ' درجة) والإنذارات - ' + scopeLabel,
      fileName: 'الكشف_الشامل.csv',
      rows: rows4
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء تجهيز الكشف: ' + e.message };
  }
}


// ============================================================================
// توليد كشوفات التحضير الورقية الرسمية (نموذج التيمب A4) للكنترول وللمعيدين
// ============================================================================
function getPrintablePaperRoster(options, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW', 'DEMO']);
  if (!auth.success) return auth;
  options = options || {};
  if (auth.session.role === 'DEMO') {
    var demo = auth.session.demo;
    var requestedGroup = String(options.groupNo || '').trim();
    var isAll = requestedGroup === 'ALL_ASSIGNED';
    var probeGroup = isAll && demo && demo.groups && demo.groups.length ? demo.groups[0] : requestedGroup;
    if (!validateDemoScope_(demo, options.courseCode, options.gender, probeGroup, null) ||
        (!isAll && demo.groups.map(String).indexOf(requestedGroup) === -1) ||
        (options.levelFilter && options.levelFilter !== 'ALL' && String(options.levelFilter).trim() !== String(demo.levelName).trim())) {
      return { success: false, message: 'فلاتر الطباعة خارج تكليف المعيد.' };
    }
    options = { courseCode: demo.courseCode, demoName: demo.name, levelFilter: String(demo.levelName).trim(), gender: options.gender,
      groupNo: requestedGroup, groupsList: demo.groups.filter(function(g) { return /^[1-9]$/.test(String(g)); }).join(','), includeRecorded: options.includeRecorded };
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = getBlockSettingsObj_(ss);
    var courses = getCoursesList_(ss);

    var courseCode = String(options.courseCode || '').trim();
    var demoName = String(options.demoName || '').trim();
    var levelFilter = String(options.levelFilter || 'ALL').trim();
    var gender = String(options.gender || '').trim();
    var groupNo = String(options.groupNo || '').trim();
    var includeRecorded = Boolean(options.includeRecorded);

    if (!courseCode) return { success: false, message: 'يرجى اختيار القسم / المقرر أولاً.' };
    if (!gender) return { success: false, message: 'يرجى تحديد نوع الطلاب (طلاب / طالبات).' };

    var courseObj = { code: courseCode, name: courseCode, labsCount: 5, maxScore: 10 };
    for (var c = 0; c < courses.length; c++) {
      if (courses[c].code === courseCode) {
        courseObj = courses[c];
        break;
      }
    }

    var stData = getOrCreateSheet_(ss, 'Students', []).getDataRange().getDisplayValues();
    var afMap = {};
    var pfMap = {};

    if (includeRecorded) {
      var afData = getOrCreateSheet_(ss, 'Attendance_Final', []).getDataRange().getDisplayValues();
      for (var j = 1; j < afData.length; j++) {
        if (String(afData[j][1]).trim() === courseCode) {
          var lNo = String(afData[j][2]).trim();
          var sid = String(afData[j][3]).trim();
          var pres = parseNum_(afData[j][4], 0);
          afMap[sid + '_L' + lNo] = (pres === 1) ? '✓' : '✗';
        }
      }
      var pfData = getOrCreateSheet_(ss, 'Participation_Final', []).getDataRange().getDisplayValues();
      for (var k = 1; k < pfData.length; k++) {
        if (String(pfData[k][1]).trim() === courseCode) {
          pfMap[String(pfData[k][2]).trim()] = pfData[k][3];
        }
      }
    }

    // تحديد المجموعات المطلوبة (مجموعة واحدة أو عدة مجموعات مفصولة بفاصلة)
    var targetGroups = [];
    if (groupNo === 'ALL_ASSIGNED' && options.groupsList) {
      var arr = String(options.groupsList).split(',');
      for (var g = 0; g < arr.length; g++) {
        var gt = arr[g].trim();
        if (gt) targetGroups.push(gt);
      }
    } else if (groupNo) {
      targetGroups.push(groupNo);
    }

    if (targetGroups.length === 0) {
      return { success: false, message: 'يرجى تحديد رقم المجموعة المطلوبة.' };
    }

    var sheets = [];
    for (var gi = 0; gi < targetGroups.length; gi++) {
      var grp = targetGroups[gi];
      var students = [];
      for (var i = 1; i < stData.length; i++) {
        var sId = String(stData[i][0]).trim();
        if (!sId) continue;
        var sName = String(stData[i][1]).trim();
        var sGender = String(stData[i][2]).trim();
        var sGroup = String(stData[i][3]).trim();
        var sLevel = String(stData[i][4] || '').trim();

        if (sGender !== gender) continue;
        if (sGroup !== grp) continue;
        if (levelFilter !== 'ALL' && levelFilter !== '' && sLevel !== levelFilter) continue;

        var labCells = [];
        for (var l = 1; l <= courseObj.labsCount; l++) {
          labCells.push(includeRecorded ? (afMap[sId + '_L' + l] || '') : '');
        }
        var pScore = includeRecorded ? (pfMap[sId] !== undefined ? pfMap[sId] : '') : '';
        students.push({
          id: sId,
          name: sName,
          level: sLevel || settings.levelName,
          labs: labCells,
          partScore: pScore
        });
      }

      if (students.length > 0 || targetGroups.length === 1) {
        sheets.push({
          courseCode: courseObj.code,
          courseName: courseObj.name,
          labsCount: courseObj.labsCount,
          maxScore: courseObj.maxScore,
          demoName: demoName || 'غير محدد',
          gender: gender,
          levelLabel: (levelFilter === 'ALL' || !levelFilter) ? (students.length ? students[0].level : settings.levelName) : levelFilter,
          groupNo: grp,
          studentsCount: students.length,
          students: students
        });
      }
    }

    if (sheets.length === 0 || (sheets.length === 1 && sheets[0].studentsCount === 0)) {
      return {
        success: false,
        message: 'لا يوجد طلاب مطابقون للفلاتر المحددة (النوع: ' + gender + '، المجموعة: ' + groupNo + '، المستوى: ' + levelFilter + ').'
      };
    }

    return {
      success: true,
      blockName: settings.blockName,
      includeRecorded: includeRecorded,
      sheets: sheets
    };
  } catch (e) {
    return { success: false, message: 'خطأ أثناء تجهيز الكشف الورقي: ' + e.message };
  }
}


// بيانات مشتركة للفحص والكشف المختصر. مخطط الطلاب الحالي لا يتضمن حالة نشاط.
function buildFinalAuditData_(ss, levelFilter, genderFilter) {
  var settings = getBlockSettingsObj_(ss), courses = getCoursesList_(ss);
  function data(name) { var sh = ss.getSheetByName(name); return sh ? sh.getDataRange().getDisplayValues() : []; }
  var rawStudents = data('Students'), attendance = data('Attendance_Final'), participation = data('Participation_Final'), ospe = data('OSPE_Scores'), drafts = data('Attendance_Drafts');
  var students = [], groups = {}, att = {}, parts = {}, exams = {}, issues = [];
  var totalLabs = courses.reduce(function(n, c) { return n + parseNum_(c.labsCount, 0); }, 0);
  function issue(st, type, detail) { issues.push({level: st.level || '', gender: st.gender || '', group: st.group || '', type: type, studentId: st.id || '', studentName: st.name || '', detail: detail}); }
  function empty(v) { return v === undefined || v === null || String(v).trim() === ''; }
  for (var i = 1; i < rawStudents.length; i++) {
    var r = rawStudents[i], id = String(r[0] || '').trim();
    if (!id) continue;
    var st = {id:id, name:String(r[1] || ''), gender:String(r[2] || '').trim(), group:String(r[3] || '').trim(), level:String(r[4] || settings.levelName || '').trim()};
    if (levelFilter !== 'ALL' && st.level !== levelFilter) continue;
    if (genderFilter !== 'ALL' && st.gender !== genderFilter) continue;
    students.push(st); groups[JSON.stringify([st.level, st.gender, st.group])] = st;
  }
  for (var a = 1; a < attendance.length; a++) {
    var aid = String(attendance[a][3] || '').trim(); if (!att[aid]) att[aid] = [];
    att[aid].push(attendance[a]);
  }
  for (var p = 1; p < participation.length; p++) {
    var pid = String(participation[p][2] || '').trim(), pc = String(participation[p][1] || '').trim();
    if (!parts[pid]) parts[pid] = {}; parts[pid][pc] = participation[p][3];
  }
  for (var o = 1; o < ospe.length; o++) exams[String(ospe[o][1] || '').trim()] = ospe[o][4];
  if (!students.length) issue({}, 'نطاق فارغ', 'لا يوجد طلاب في النطاق المحدد؛ لا يمكن اعتباره جاهزاً للاعتماد.');
  if (!courses.length || totalLabs <= 0) issue({}, 'إعدادات ناقصة', 'لا توجد مقررات أو معاملات معتمدة للبلوك.');
  Object.keys(groups).forEach(function(key) {
    var g = groups[key];
    if (!/^[1-9]$/.test(g.group)) issue(g, 'مجموعة غير صالحة', 'رقم المجموعة خارج النطاق 1–9.');
    courses.forEach(function(c) {
      for (var lab = 1; lab <= Number(c.labsCount); lab++) {
        var row = findDraftRow_(ss, drafts, c.code, g.level, lab, g.gender, g.group);
        var status = row < 0 ? 'NEW' : String(drafts[row][6] || 'DRAFT').trim();
        if (status !== 'SUBMITTED') issue(g, 'المعامل', c.name + ' — المعمل ' + lab + ': ' + (status === 'DRAFT' ? 'مسودة' : status === 'NEW' ? 'غير مرسل' : 'حالة غير معروفة: ' + status));
      }
    });
  });
  var rows = [['م', 'الرقم الأكاديمي', 'اسم الطالب', 'الحضور', 'المشاركة', 'OSPE', 'المجموع النهائي', 'الحالة/الحرمان']];
  students.sort(function(a,b) { return a.id.localeCompare(b.id, 'en', {numeric:true}); });
  students.forEach(function(st, index) {
    var records = att[st.id] || [], absent = 0, recordedLabs = {};
    records.forEach(function(r) {
      var key = String(r[1]).trim() + '|' + String(r[2]).trim(), value = String(r[4] == null ? '' : r[4]).trim();
      if (value !== '0' && value !== '1') { issue(st, 'تضارب حضور', 'قيمة الحضور فارغة أو غير صالحة للمعمل ' + key); return; }
      if (recordedLabs[key]) { issue(st, 'تضارب حضور', 'سجل حضور مكرر للمعمل ' + key); return; }
      recordedLabs[key] = true;
      if (value === '0') absent++;
    });
    var attendanceComplete = totalLabs > 0;
    courses.forEach(function(c) { for (var lab = 1; lab <= Number(c.labsCount); lab++) if (!recordedLabs[c.code + '|' + lab]) attendanceComplete = false; });
    if (!attendanceComplete) issue(st, 'حضور ناقص', 'توجد سجلات حضور نهائية ناقصة للطالب.');
    var warn = evaluateWarningState_(totalLabs ? absent / totalLabs * 100 : 0, settings);
    var attendanceScore = totalLabs ? Math.ceil((totalLabs - absent) / totalLabs * settings.attendanceMax) : null;
    var sum = 0, complete = courses.length > 0, hasPart = false;
    courses.forEach(function(c) {
      var value = parts[st.id] && parts[st.id][c.code];
      if (empty(value)) { complete = false; issue(st, 'مشاركة ناقصة', 'لم تُرصد درجة المشاركة في ' + c.name); return; }
      hasPart = true;
      var n = Number(value);
      if (!isFinite(n) || n < 0 || n > Number(c.maxScore)) issue(st, 'تضارب درجات', 'درجة المشاركة في ' + c.name + ' خارج الحد المعتمد (' + value + ' / ' + c.maxScore + ')');
      if (isFinite(n)) sum += n; else complete = false;
    });
    if (sum > Number(settings.practicalMax)) issue(st, 'تضارب درجات', 'مجموع المشاركة يتجاوز الحد المعتمد (' + sum + ' / ' + settings.practicalMax + ')');
    var exam = exams[st.id], hasExam = !empty(exam), examNum = Number(exam);
    if (!hasExam) issue(st, 'OSPE ناقص', 'لم تُرصد درجة OSPE');
    else if (!isFinite(examNum) || examNum < 0 || examNum > Number(settings.ospeMax)) { issue(st, 'تضارب درجات', 'درجة OSPE خارج الحد المعتمد (' + exam + ' / ' + settings.ospeMax + ')'); if (!isFinite(examNum)) hasExam = false; }
    if (attendanceScore !== null && (attendanceScore < 0 || attendanceScore > Number(settings.attendanceMax))) issue(st, 'تضارب درجات', 'درجة الحضور المحسوبة خارج الحد المعتمد');
    if (warn.code === 'BARRED' && (hasPart || hasExam)) issue(st, 'درجات طالب محروم', 'توجد درجة مشاركة أو OSPE لطالب محروم؛ يلزم التحقق.');
    rows.push([index + 1, st.id, st.name, attendanceScore === null || !attendanceComplete ? '' : attendanceScore, complete ? Math.round(sum * 100) / 100 : '', hasExam ? exam : '', complete && hasExam && attendanceScore !== null && attendanceComplete ? Math.round((attendanceScore + sum + examNum) * 100) / 100 : '', warn.fullLabel]);
  });
  issues.sort(function(a,b) { return (a.level+'|'+a.gender+'|'+a.group+'|'+a.type).localeCompare(b.level+'|'+b.gender+'|'+b.group+'|'+b.type, 'ar', {numeric:true}); });
  return {issues:issues, rows:rows, count:students.length};
}

function getPreflightAudit(levelFilter, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  try { var data = buildFinalAuditData_(SpreadsheetApp.getActiveSpreadsheet(), String(levelFilter || 'ALL'), 'ALL'); return {success:true, ready:data.issues.length === 0, studentCount:data.count, issues:data.issues}; }
  catch (e) { return {success:false, message:'تعذر فحص سلامة البيانات: ' + e.message}; }
}

function getFinalApprovalReport(levelFilter, genderFilter, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  try {
    var level = String(levelFilter || 'ALL'), gender = String(genderFilter || 'ALL');
    if (['ALL', 'طلاب', 'طالبات'].indexOf(gender) < 0) return {success:false, message:'نوع الطلاب غير صالح.'};
    var data = buildFinalAuditData_(SpreadsheetApp.getActiveSpreadsheet(), level, gender);
    return {success:true, rows:data.rows, title:'كشف الكنترول المختصر للاعتماد النهائي — ' + (level === 'ALL' ? 'جميع المستويات' : level) + ' — ' + (gender === 'ALL' ? 'الكل' : gender), fileName:'كشف_الاعتماد_النهائي.csv'};
  } catch (e) { return {success:false, message:'تعذر تجهيز كشف الاعتماد: ' + e.message}; }
}


function getBatchWarningNotices(levelFilter, genderFilter, noticeType, authToken) {
  var auth = requireAuth_(authToken, ['ADMIN', 'ASSISTANT_EDIT', 'ASSISTANT_VIEW']);
  if (!auth.success) return auth;
  try {
    var level = String(levelFilter || 'ALL'), gender = String(genderFilter || 'ALL'), type = String(noticeType || 'ALL');
    if (['ALL','طلاب','طالبات'].indexOf(gender) < 0 || ['ALL','W1','W2','W3','BARRED'].indexOf(type) < 0) return {success:false, message:'مرشحات الإشعارات غير صالحة.'};
    var ss = SpreadsheetApp.getActiveSpreadsheet(), settings = getBlockSettingsObj_(ss), courses = getCoursesList_(ss);
    var total = courses.reduce(function(n, c) { return n + parseNum_(c.labsCount, 0); }, 0);
    if (total <= 0) return {success:false, message:'يرجى تحديد عدد معامل البلوك أولاً.'};
    var studentSheet = ss.getSheetByName('Students'), attendanceSheet = ss.getSheetByName('Attendance_Final');
    var students = studentSheet ? studentSheet.getDataRange().getDisplayValues() : [];
    var records = attendanceSheet ? attendanceSheet.getDataRange().getDisplayValues() : [];
    var absences = Object.create(null);
    for (var i=1; i<records.length; i++) {
      var sid = String(records[i][3] || '').trim();
      if (sid && String(records[i][4]).trim() === '0') absences[sid] = (absences[sid] || 0) + 1;
    }
    var notices = [];
    for (var j=1; j<students.length; j++) {
      var row = students[j], id = String(row[0] || '').trim(), studentLevel = String(row[4] || settings.levelName || '').trim(), studentGender = String(row[2] || '').trim();
      if (!id || (level !== 'ALL' && level !== studentLevel) || (gender !== 'ALL' && gender !== studentGender)) continue;
      var count = absences[id] || 0, warning = evaluateWarningState_(count / total * 100, settings);
      if (warning.code === 'OK' || (type !== 'ALL' && type !== warning.code)) continue;
      notices.push({id:id, name:String(row[1] || ''), level:studentLevel, gender:studentGender, group:String(row[3] || ''), absenceCount:count, label:warning.label, code:warning.code});
    }
    notices.sort(function(a,b) { return a.id.localeCompare(b.id, 'en', {numeric:true}); });
    return {success:true, notices:notices, issuedAt:Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')};
  } catch(e) { return {success:false, message:'تعذر تجهيز الإشعارات: ' + e.message}; }
}
