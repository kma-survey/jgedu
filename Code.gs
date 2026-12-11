/**
 * 전남광주통합특별시교육청 직무조사 — 응답 저장용 Apps Script
 *
 * 쓰는 법(자세한 화면 순서는 설정안내서 참고)
 *  1) 응답을 받을 구글 시트를 만들고 [확장 프로그램] → [Apps Script]를 연다.
 *  2) 이 파일 내용을 Code.gs 에 통째로 붙여 넣는다.
 *  3) [+] → [HTML] 로 파일을 하나 만들고 이름을 index 로 한 뒤, index.html 내용을 붙여 넣는다.
 *  4) 함수 목록에서 setup 을 골라 한 번 실행한다(시트 2개와 머리글이 생긴다).
 *  5) [배포] → [새 배포] → 유형 '웹 앱' → 실행 사용자 '나', 액세스 '모든 사용자'로 배포한다.
 *
 * 시트 구성
 *  - 응답     : 응답자 1명당 1줄
 *  - 과업응답 : 응답자가 비중을 적은 업무 1개당 1줄 (응답ID로 '응답' 시트와 연결)
 */

var SHEET_RESP = '응답';
var SHEET_TASK = '과업응답';

var HEAD_RESP = ['응답ID', '제출시각', '유형', '기관', '부서', '팀', '직종', '직급',
  '입력 업무 수', '비율 합계(%)', '업무 집중 시기', '가장 큰 어려움', '어려움(기타)',
  '새로 필요한 업무', '기타 의견', '작성 시간(분)', '조사지 버전'];
var HEAD_TASK = ['응답ID', '유형', '기관', '부서', '팀', '직급', '구분', '직무', '주요업무',
  '세부업무', '업무수행비율(%)', '중요도', '향후 업무량', '목록상 위치'];

/** 웹 앱 주소로 들어오면 조사 화면을 보여 준다. ?ping=1 이면 연결 확인용 응답. */
function doGet(e) {
  if (e && e.parameter && e.parameter.ping) {
    return json_({ ok: true, message: '연결되었습니다.' });
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('전남광주통합특별시교육청 직무조사')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 다른 곳(GitHub Pages 등)에 올린 화면에서 보낸 응답을 받는다. */
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    return json_(submitSurvey(data));
  } catch (err) {
    return json_({ ok: false, error: '응답을 읽지 못했습니다: ' + err });
  }
}

/** Apps Script 화면(google.script.run)과 doPost 가 함께 쓰는 저장 함수. */
function submitSurvey(d) {
  var problem = check_(d);
  if (problem) return { ok: false, error: problem };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: '접속이 몰려 저장하지 못했습니다. 잠시 뒤 다시 눌러 주세요.' };
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sr = sheet_(ss, SHEET_RESP, HEAD_RESP);
    var stt = sheet_(ss, SHEET_TASK, HEAD_TASK);

    // 같은 접수번호가 이미 있으면(두 번 누름 등) 다시 쓰지 않는다
    if (sr.getLastRow() > 1) {
      var hit = sr.getRange(2, 1, sr.getLastRow() - 1, 1).createTextFinder(String(d.id)).matchEntireCell(true).findNext();
      if (hit) return { ok: true, duplicate: true, id: d.id };
    }

    var sum = 0;
    d.tasks.forEach(function (t) { sum += Number(t.p) || 0; });
    sr.appendRow([
      d.id, new Date(), d.type, d.inst, d.dept, d.team, d.jobType, d.grade,
      d.tasks.length, sum, d.months, d.diff, d.diffEtc, d.newTask, d.comment, d.minutes, d.version
    ].map(safe_));

    var rows = d.tasks.map(function (t) {
      return [d.id, d.type, d.inst, d.dept, d.team, d.grade, t.kind, t.job, t.major, t.task,
        Number(t.p) || 0, t.imp, t.out, t.scope].map(safe_);
    });
    if (rows.length) stt.getRange(stt.getLastRow() + 1, 1, rows.length, HEAD_TASK.length).setValues(rows);
    return { ok: true, id: d.id };
  } finally {
    lock.releaseLock();
  }
}

/** 처음 한 번 실행: 시트 2개와 머리글을 만든다. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  sheet_(ss, SHEET_RESP, HEAD_RESP);
  sheet_(ss, SHEET_TASK, HEAD_TASK);
  SpreadsheetApp.getUi().alert('준비가 끝났습니다. 이제 [배포] → [새 배포]로 웹 앱을 배포하세요.');
}

/* ---------------- 내부 함수 ---------------- */

function check_(d) {
  if (!d || typeof d !== 'object') return '응답 형식이 올바르지 않습니다.';
  var need = ['id', 'inst', 'dept', 'team', 'jobType', 'grade'];
  for (var i = 0; i < need.length; i++) if (!d[need[i]]) return '필수 항목이 비어 있습니다: ' + need[i];
  if (!Array.isArray(d.tasks) || !d.tasks.length) return '업무 비중이 없습니다.';
  if (d.tasks.length > 300) return '업무 수가 너무 많습니다.';
  var sum = 0;
  for (var j = 0; j < d.tasks.length; j++) {
    var p = Number(d.tasks[j].p);
    if (!(p > 0 && p <= 100)) return '업무수행비율 값이 올바르지 않습니다.';
    sum += p;
  }
  if (Math.abs(sum - 100) > 0.5) return '업무수행비율 합계가 100%가 아닙니다(' + sum + '%).';
  return '';
}

/** 글자 길이를 제한하고, =·+·-·@ 로 시작하는 값은 수식으로 실행되지 않게 막는다. */
function safe_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number' || v instanceof Date) return v;
  var s = String(v).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function sheet_(ss, name, head) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
