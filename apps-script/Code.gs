/**
 * My routine → 구글 시트 기록용 Apps Script
 *
 * 쓰는 법 (자세한 건 apps-script/README.md)
 * 1. 기록할 구글 시트에서 [확장 프로그램 → Apps Script]를 열어요.
 * 2. 이 파일 내용을 Code.gs에 통째로 붙여넣고 저장해요.
 * 3. [배포 → 새 배포 → 웹 앱]
 *    - 다음 사용자 인증 정보로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 4. 나온 웹 앱 주소(…/exec)를 앱의 [설정 → 구글 시트] 칸에 넣어요.
 *
 * 앱에서 "구글 시트로 보내기"를 누르면 새 탭으로 이 주소가 열리고,
 * 달마다 탭 하나(예: 2026-12)에 루틴별 주차 × 요일 표를 O/X로 다시 써요.
 *   O = 체크함, X = 지난 날인데 체크 안 함, 빈칸 = 오늘(아직 안 함)·미래·기록 시작 전
 */

var DAYS = ['M', 'T', 'W', 'T', 'F', 'S', 'S']; // 월요일부터 (앱의 월간 표와 같은 순서)
var WIDTH = 9; // A: 비움, B: 루틴 이름/주차, C~I: 요일

function doGet(e) {
  var raw = e && e.parameter && e.parameter.d;
  if (!raw) {
    return page_('연결됐어요', '앱의 [설정 → 구글 시트]에서 "구글 시트로 보내기"를 누르면 이 시트에 기록돼요.');
  }
  var o;
  try {
    o = check_(JSON.parse(raw));
  } catch (err) {
    return page_('기록을 읽지 못했어요', '앱에서 다시 보내 주세요. (' + err.message + ')');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var months = Object.keys(o.m).sort();
    months.forEach(function (ym) { writeMonth_(ss, ym, o); });
    SpreadsheetApp.flush();
    var label = months.map(function (ym) { return Number(ym.slice(5)) + '월'; }).join(', ');
    return page_('시트에 저장했어요', label + ' 기록을 저장했어요. 이 탭을 닫고 앱으로 돌아가면 돼요.');
  } finally {
    lock.releaseLock();
  }
}

/** 앱에서 온 데이터를 검사해요. 형식이 틀리면 오류를 던져요. */
function check_(o) {
  if (!o || o.v !== 1) throw new Error('버전이 맞지 않아요');
  if (!Array.isArray(o.r) || o.r.length > 30) throw new Error('루틴 목록이 이상해요');
  o.r.forEach(function (n) { if (typeof n !== 'string' || n.length > 30) throw new Error('루틴 이름이 이상해요'); });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(o.t)) throw new Error('오늘 날짜가 없어요');
  if (o.s && !/^\d{4}-\d{2}-\d{2}$/.test(o.s)) throw new Error('시작 날짜가 이상해요');
  if (!o.m || typeof o.m !== 'object') throw new Error('달 기록이 없어요');
  var keys = Object.keys(o.m);
  if (!keys.length || keys.length > 60) throw new Error('달 기록 개수가 이상해요');
  keys.forEach(function (ym) {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(ym)) throw new Error('달 이름이 이상해요: ' + ym);
    var rows = o.m[ym], dim = daysIn_(ym);
    if (!Array.isArray(rows) || rows.length !== o.r.length) throw new Error(ym + ' 루틴 수가 안 맞아요');
    rows.forEach(function (bits) {
      if (typeof bits !== 'string' || bits.length !== dim || !/^[01]*$/.test(bits)) throw new Error(ym + ' 체크 기록이 이상해요');
    });
  });
  return o;
}

function daysIn_(ym) {
  return new Date(Number(ym.slice(0, 4)), Number(ym.slice(5)), 0).getDate();
}

function pad_(n) { return (n < 10 ? '0' : '') + n; }

/** 한 달을 탭 하나에 통째로 다시 써요. */
function writeMonth_(ss, ym, o) {
  var y = Number(ym.slice(0, 4)), m = Number(ym.slice(5));
  var dim = daysIn_(ym);
  var off = (new Date(y, m - 1, 1).getDay() + 6) % 7; // 월요일 시작
  var weeks = Math.ceil((off + dim) / 7);
  var tz = Session.getScriptTimeZone();

  var rows = [];
  var top = blank_();
  top[0] = m + '월';
  top[WIDTH - 1] = '보낸 시각 ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  rows.push(top);

  var heads = [], weekRows = [];
  o.r.forEach(function (name, ri) {
    var bits = o.m[ym][ri];
    rows.push(blank_());
    var h = blank_();
    h[1] = safe_(name);
    for (var c = 0; c < 7; c++) h[2 + c] = DAYS[c];
    heads.push(rows.length + 1);
    rows.push(h);
    for (var w = 0; w < weeks; w++) {
      var r = blank_();
      r[1] = w + 1;
      for (var c2 = 0; c2 < 7; c2++) {
        var day = w * 7 + c2 - off + 1;
        if (day < 1 || day > dim) continue;
        var k = ym + '-' + pad_(day);
        if (bits.charAt(day - 1) === '1') r[2 + c2] = 'O';
        else if (k < o.t && (!o.s || k >= o.s)) r[2 + c2] = 'X';
      }
      weekRows.push(rows.length + 1);
      rows.push(r);
    }
  });

  var sh = ss.getSheetByName(ym) || ss.insertSheet(ym);
  sh.clear();
  sh.getRange(1, 1, rows.length, WIDTH).setValues(rows);
  sh.getRange(1, 3, rows.length, 7).setHorizontalAlignment('center');
  sh.getRange(1, 1).setFontWeight('bold');
  sh.getRange(1, WIDTH).setFontColor('#888888').setHorizontalAlignment('right');
  heads.forEach(function (r) { sh.getRange(r, 2, 1, 8).setFontWeight('bold'); });
}

function blank_() {
  var a = [];
  for (var i = 0; i < WIDTH; i++) a.push('');
  return a;
}

/** =, +, -, @ 로 시작하는 이름이 수식으로 바뀌지 않게 막아요. */
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function page_(title, msg) {
  var esc = function (s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  };
  var html = '<div style="font:17px/1.6 system-ui,sans-serif;max-width:480px;margin:48px auto;padding:0 20px">' +
    '<h1 style="font-size:26px;margin:0 0 12px">' + esc(title) + '</h1><p>' + esc(msg) + '</p></div>';
  return HtmlService.createHtmlOutput(html)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
