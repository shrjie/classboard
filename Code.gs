// ============================================================
// 教室大屏顯示系統 - 後端 Code.gs
// 程式設計：黃世杰
// ============================================================

// ⚠️ 不在頂層呼叫 SpreadsheetApp，改用 _ss() 函式
const ADMIN_PASSWORD = 'fsjh1421!';
const SHEET_SCHEDULE = '作息時間';
const SHEET_SUBJECTS = '科目表';
const SHEET_ANNOUNCE = '公告便利貼';
const SHEET_SETTINGS = '系統設定';
const SHEET_EXAMS    = '考試倒數';
const SHEET_STUDENTS = '學生名單';
const SHEET_HOMEWORK = '聯絡簿';

function _ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

// ── 入口 ──────────────────────────────────────────────────
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('教室大屏顯示系統')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ── 取得全部資料（自動初始化） ─────────────────────────────
function getAllData() {
  try {
    _ensureAllSheets();
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var hw = _readHomeworkToday(today);
    return {
      ok       : true,
      schedule : _readSchedule(),
      subjects : _readSubjects(),
      announces: _readAnnounces(),
      settings : _readSettings(),
      students : _readStudents(),
      exams    : _readExams(),
      homework : hw,
      hwDebug  : { today: today, count: hw.length },
    };
  } catch(e) {
    return { ok: false, error: e.toString(), stack: e.stack };
  }
}

// ── 確保工作表存在 ─────────────────────────────────────────
function _ensureAllSheets() {
  var ss = _ss();
  var init = false;
  [SHEET_SCHEDULE, SHEET_SUBJECTS, SHEET_ANNOUNCE, SHEET_SETTINGS, SHEET_STUDENTS, SHEET_EXAMS, SHEET_HOMEWORK].forEach(function(n) {
    if (!ss.getSheetByName(n)) init = true;
  });
  if (init) initSpreadsheet();
}

function _getOrCreateSheet(name) {
  var ss = _ss();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

// ── 初始化（可手動執行一次） ──────────────────────────────
function initSpreadsheet() {
  _initScheduleSheet();
  _initSubjectsSheet();
  _initAnnounceSheet();
  _initSettingsSheet();
  _initStudentsSheet();
  _initExamsSheet();
  _initHomeworkSheet();
  return { ok: true };
}

function _initScheduleSheet() {
  var sh = _getOrCreateSheet(SHEET_SCHEDULE);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1,1,5).setValues([['節次代碼','節次名稱','開始時間','結束時間','顏色']]).setFontWeight('bold');
  sh.getRange(2,1,10,5).setValues([
    ['morning','早自修','07:30','08:10','#4CAF50'],
    ['p1','第一節','08:20','09:05','#2196F3'],
    ['p2','第二節','09:15','10:00','#2196F3'],
    ['p3','第三節','10:10','11:00','#2196F3'],
    ['p4','第四節','11:10','12:00','#2196F3'],
    ['lunch','午休','12:00','13:00','#FF9800'],
    ['p5','第五節','13:10','14:00','#2196F3'],
    ['p6','第六節','14:10','15:00','#2196F3'],
    ['p7','第七節','15:10','16:00','#2196F3'],
    ['after','課後','16:00','17:00','#9C27B0'],
  ]);
}

function _initSubjectsSheet() {
  var sh = _getOrCreateSheet(SHEET_SUBJECTS);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1,1,6).setValues([['節次代碼','週一','週二','週三','週四','週五']]).setFontWeight('bold');
  sh.getRange(2,1,10,6).setValues([
    ['morning','早自修','早自修','早自修','早自修','早自修'],
    ['p1','數學','數學','國文','數學','英文'],
    ['p2','英文','英文','數學','英文','數學'],
    ['p3','國文','自然','英文','國文','自然'],
    ['p4','社會','國文','社會','自然','國文'],
    ['lunch','午休','午休','午休','午休','午休'],
    ['p5','體育','美術','音樂','體育','美術'],
    ['p6','健康','電腦','體育','音樂','電腦'],
    ['p7','閱讀指導','表演藝術','彈性課程','閱讀指導','班會'],
    ['after','','','','',''],
  ]);
}

function _initAnnounceSheet() {
  var sh = _getOrCreateSheet(SHEET_ANNOUNCE);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1,1,3).setValues([['標題','內容','顯示']]).setFontWeight('bold');
  sh.getRange(2,1,3,3).setValues([
    ['歡迎','歡迎使用教室大屏顯示系統！','TRUE'],
    ['提醒','請保持教室整潔，愛護公物。','TRUE'],
    ['注意','上課請準時，手機收起。','TRUE'],
  ]);
}

function _initSettingsSheet() {
  var sh = _getOrCreateSheet(SHEET_SETTINGS);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1,1,2).setValues([['設定項目','值']]).setFontWeight('bold');
  sh.getRange(2,1,12,2).setValues([
    ['班級名稱','121班'],
    ['學校名稱','鳳山高中'],
    ['教師姓名','黃老師'],
    ['顯示天氣','TRUE'],
    ['管理密碼','fsjh1421!'],
    ['學生密碼','student123'],
    ['主題色夜間','#4d9eff'],
    ['主題色日間','#1769d4'],
    ['暗化透明度','20'],
    ['暗化延遲秒','30'],
    ['暗化喚醒秒','60'],
    ['暗化跳過節次','早自修\n午休\n午餐\n打掃\n整潔\n課後'],
  ]);
}

// ── 讀取 ──────────────────────────────────────────────────
// Google Sheets 時間欄位可能回傳 Date 物件，轉為 "HH:MM" 字串
function _fmtTime(v) {
  if (!v && v !== 0) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
  }
  var s = String(v).trim();
  // 已是 HH:MM 或 H:MM
  if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) return s.substring(0,5);
  return s;
}

function _readSchedule() {
  var sh = _ss().getSheetByName(SHEET_SCHEDULE);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,5).getValues()
    .filter(function(r){ return String(r[0]).trim() !== ''; })
    .map(function(r){ return {
      code:  String(r[0]).trim(),
      name:  String(r[1]).trim(),
      start: _fmtTime(r[2]),
      end:   _fmtTime(r[3]),
      color: String(r[4]).trim()
    }; });
}

function _readSubjects() {
  var sh = _ss().getSheetByName(SHEET_SUBJECTS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,6).getValues()
    .filter(function(r){ return String(r[0]).trim() !== ''; })
    .map(function(r){ return {
      code: String(r[0]).trim(), mon: String(r[1]).trim(), tue: String(r[2]).trim(),
      wed: String(r[3]).trim(), thu: String(r[4]).trim(), fri: String(r[5]).trim()
    }; });
}

function _readAnnounces() {
  var sh = _ss().getSheetByName(SHEET_ANNOUNCE);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,3).getValues()
    .filter(function(r){ return String(r[2]).toUpperCase() === 'TRUE'; })
    .map(function(r){ return { title: String(r[0]).trim(), content: String(r[1]).trim() }; });
}

function _readSettings() {
  var sh = _ss().getSheetByName(SHEET_SETTINGS);
  if (!sh || sh.getLastRow() < 2) return {};
  var obj = {};
  sh.getRange(2,1,sh.getLastRow()-1,2).getValues()
    .forEach(function(r){ if(String(r[0]).trim()) obj[String(r[0]).trim()] = String(r[1]).trim(); });
  return obj;
}

// ── 管理儲存 ──────────────────────────────────────────────
function _getAdminPassword() {
  try {
    var sh = _ss().getSheetByName(SHEET_SETTINGS);
    if (!sh || sh.getLastRow() < 2) return ADMIN_PASSWORD;
    var rows = sh.getRange(2,1,sh.getLastRow()-1,2).getValues();
    for (var i=0; i<rows.length; i++) {
      if (String(rows[i][0]).trim() === '管理密碼') {
        var pw = String(rows[i][1]).trim();
        return pw || ADMIN_PASSWORD;
      }
    }
  } catch(e) {}
  return ADMIN_PASSWORD;
}

function verifyAdmin(password) {
  return password === _getAdminPassword();
}

function saveSchedule(password, arr) {
  if (!verifyAdmin(password)) return {ok:false,msg:'密碼錯誤'};
  try {
    var sh = _getOrCreateSheet(SHEET_SCHEDULE); sh.clearContents();
    sh.getRange(1,1,1,5).setValues([['節次代碼','節次名稱','開始時間','結束時間','顏色']]).setFontWeight('bold');
    if (arr.length) sh.getRange(2,1,arr.length,5).setValues(arr.map(function(s){return[s.code,s.name,String(s.start),String(s.end),s.color];}));
    return {ok:true};
  } catch(e){return{ok:false,msg:e.toString()};}
}

function saveSubjects(password, arr) {
  if (!verifyAdmin(password)) return {ok:false,msg:'密碼錯誤'};
  try {
    var sh = _getOrCreateSheet(SHEET_SUBJECTS); sh.clearContents();
    sh.getRange(1,1,1,6).setValues([['節次代碼','週一','週二','週三','週四','週五']]).setFontWeight('bold');
    if (arr.length) sh.getRange(2,1,arr.length,6).setValues(arr.map(function(s){return[s.code,s.mon,s.tue,s.wed,s.thu,s.fri];}));
    return {ok:true};
  } catch(e){return{ok:false,msg:e.toString()};}
}

function saveAnnounces(password, arr) {
  if (!verifyAdmin(password)) return {ok:false,msg:'密碼錯誤'};
  try {
    var sh = _getOrCreateSheet(SHEET_ANNOUNCE); sh.clearContents();
    sh.getRange(1,1,1,3).setValues([['標題','內容','顯示']]).setFontWeight('bold');
    if (arr.length) sh.getRange(2,1,arr.length,3).setValues(arr.map(function(a){return[a.title,a.content,a.show?'TRUE':'FALSE'];}));
    return {ok:true};
  } catch(e){return{ok:false,msg:e.toString()};}
}

function saveSettings(password, obj) {
  if (!verifyAdmin(password)) return {ok:false,msg:'密碼錯誤'};
  try {
    var sh = _getOrCreateSheet(SHEET_SETTINGS); sh.clearContents();
    sh.getRange(1,1,1,2).setValues([['設定項目','值']]).setFontWeight('bold');
    var entries = Object.keys(obj).map(function(k){return[k,obj[k]];});
    if (entries.length) sh.getRange(2,1,entries.length,2).setValues(entries);
    return {ok:true};
  } catch(e){return{ok:false,msg:e.toString()};}
}

// ============================================================
// 學生名單工作表
// ============================================================

function _initStudentsSheet() {
  var sh = _getOrCreateSheet(SHEET_STUDENTS);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1).setValue('姓名').setFontWeight('bold');
  sh.getRange(2,1,10,1).setValues([
    ['王小明'],['李小華'],['張小美'],['陳大偉'],['林志豪'],
    ['吳雅婷'],['黃建國'],['劉淑芬'],['許文哲'],['周佳儀']
  ]);
}

function _readStudents() {
  var sh = _ss().getSheetByName(SHEET_STUDENTS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow()-1, 1).getValues()
    .map(function(r){ return String(r[0]).trim(); })
    .filter(function(n){ return n !== ''; });
}


// 輕量版：只取學生名單（供抽籤功能即時刷新用）
function getStudentsOnly() {
  try {
    _ensureAllSheets();
    return _readStudents();
  } catch(e) {
    return [];
  }
}
function saveStudents(password, arr) {
  if (!verifyAdmin(password)) return { ok:false, msg:'密碼錯誤' };
  try {
    var sh = _getOrCreateSheet(SHEET_STUDENTS);
    sh.clearContents();
    sh.getRange(1,1).setValue('姓名').setFontWeight('bold');
    if (arr.length > 0) {
      sh.getRange(2, 1, arr.length, 1).setValues(arr.map(function(n){ return [n]; }));
    }
    return { ok:true };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// ============================================================
// 考試倒數工作表
// ============================================================
function _initExamsSheet() {
  var sh = _getOrCreateSheet(SHEET_EXAMS);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1,1,3).setValues([['考試名稱','日期','備註']]).setFontWeight('bold');
}

function _readExams() {
  var sh = _ss().getSheetByName(SHEET_EXAMS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,3).getValues()
    .filter(function(r){ return String(r[0]).trim() !== ''; })
    .map(function(r){
      var dateVal = r[1];
      var dateStr = '';
      if (dateVal instanceof Date) {
        dateStr = Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        dateStr = String(dateVal).trim().substring(0,10);
      }
      return { name: String(r[0]).trim(), date: dateStr, note: String(r[2]).trim() };
    });
}

function saveExams(password, arr) {
  if (!verifyAdmin(password)) return { ok:false, msg:'密碼錯誤' };
  try {
    var sh = _getOrCreateSheet(SHEET_EXAMS);
    sh.clearContents();
    sh.getRange(1,1,1,3).setValues([['考試名稱','日期','備註']]).setFontWeight('bold');
    if (arr.length > 0) {
      sh.getRange(2,1,arr.length,3).setValues(
        arr.map(function(e){ return [e.name, e.date, e.note||'']; })
      );
    }
    return { ok:true };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// ============================================================
// 聯絡簿工作表
// ============================================================

function _initHomeworkSheet() {
  var sh = _getOrCreateSheet(SHEET_HOMEWORK);
  if (sh.getLastRow() > 0) return;
  sh.getRange(1,1,1,3).setValues([['日期','科目項目','內容']]).setFontWeight('bold');
}

// 讀取今日聯絡簿（供 getAllData 內部使用）
function _readHomeworkToday(dateStr) {
  try {
    var sh = _ss().getSheetByName(SHEET_HOMEWORK);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2,1,sh.getLastRow()-1,3).getValues()
      .filter(function(r){
        var v = r[0];
        var s = (v instanceof Date)
          ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
          : String(v).trim().substring(0,10);
        return s === dateStr;
      })
      .map(function(r){ return { subject: String(r[1]).trim(), content: String(r[2]).trim() }; });
  } catch(e) { return []; }
}

// 取得指定日期聯絡簿（回傳 [{subject, content}]）
function getHomework(dateStr) {
  try {
    _ensureAllSheets();
    var sh = _ss().getSheetByName(SHEET_HOMEWORK);
    if (!sh || sh.getLastRow() < 2) return { ok:true, items:[] };
    var rows = sh.getRange(2,1,sh.getLastRow()-1,3).getValues();
    var items = rows
      .filter(function(r){
        var v = r[0];
        var s = (v instanceof Date)
          ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
          : String(v).trim().substring(0,10);
        return s === dateStr;
      })
      .map(function(r){ return { subject: String(r[1]).trim(), content: String(r[2]).trim() }; });
    return { ok:true, items:items };
  } catch(e) { return { ok:false, error:e.toString() }; }
}

// 儲存指定日期聯絡簿（只保留今日，清除其他日期）
function saveHomework(studentPassword, dateStr, items) {
  if (!verifyStudent(studentPassword)) return { ok:false, msg:'學生密碼錯誤' };
  try {
    var sh = _getOrCreateSheet(SHEET_HOMEWORK);
    sh.clearContents();
    sh.getRange(1,1,1,3).setValues([['日期','科目項目','內容']]).setFontWeight('bold');
    var newRows = items
      .filter(function(it){ return it.subject || it.content; })
      .map(function(it){ return [dateStr, String(it.subject).trim(), String(it.content).trim()]; });
    if (newRows.length > 0) sh.getRange(2,1,newRows.length,3).setValues(newRows);
    return { ok:true, count: newRows.length };
  } catch(e) { return { ok:false, msg:e.toString() }; }
}

// 驗證學生密碼
function verifyStudent(password) {
  try {
    var sh = _ss().getSheetByName(SHEET_SETTINGS);
    if (!sh || sh.getLastRow() < 2) return false;
    var rows = sh.getRange(2,1,sh.getLastRow()-1,2).getValues();
    for (var i=0; i<rows.length; i++) {
      if (String(rows[i][0]).trim() === '學生密碼') {
        return password === String(rows[i][1]).trim();
      }
    }
  } catch(e) {}
  return false;
}

// ── 更改管理密碼 ───────────────────────────────────────────
function changePassword(oldPassword, newPassword) {
  if (!verifyAdmin(oldPassword)) return { ok:false, msg:'舊密碼錯誤' };
  if (!newPassword || newPassword.length < 4) return { ok:false, msg:'新密碼至少需要4個字元' };
  try {
    var sh = _getOrCreateSheet(SHEET_SETTINGS);
    var lastRow = sh.getLastRow();
    if (lastRow < 2) return { ok:false, msg:'系統設定工作表異常' };
    var rows = sh.getRange(2,1,lastRow-1,2).getValues();
    for (var i=0; i<rows.length; i++) {
      if (String(rows[i][0]).trim() === '管理密碼') {
        sh.getRange(i+2, 2).setValue(newPassword);
        return { ok:true };
      }
    }
    // 沒有找到「管理密碼」列，新增一列
    sh.getRange(lastRow+1, 1, 1, 2).setValues([['管理密碼', newPassword]]);
    return { ok:true };
  } catch(e) {
    return { ok:false, msg:e.toString() };
  }
}
