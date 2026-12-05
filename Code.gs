/**
 * [My routine - 매일 하는 루틴을 그림으로 체크하는 습관 트래커]
 * 이 파일 하나만 Apps Script 편집기에 붙여넣으면 된다. 화면은 맨 아래 getHtmlContent에 있다.
 * 기록은 구글 시트에 저장된다.
 *  - '루틴' 탭: 이름 | 그림 | 색 | 추가한 날 | ID. 행 순서가 곧 화면 순서다.
 *  - 달마다 탭 하나(예: 2026-12): 루틴마다 '이름 | M T W T F S S' 머리줄과 주차 줄. 체크한 날은 O, 지났는데 안 한 날은 X.
 * 칸의 O가 곧 기록이다. 시트에서 O를 적거나 지워도 앱을 다시 열면 반영된다.
 * 이름이 _로 끝나는 함수는 google.script.run으로 부를 수 없는 내부 함수다.
 */

const PAGE_TITLE = 'My routine';
const TIME_ZONE = 'Asia/Seoul';

// 이미 쓰는 구글 시트에 저장하려면 그 시트 주소의 /d/와 /edit 사이 값을 넣는다.
// 비워 두면: 시트에서 [확장 프로그램 → Apps Script]로 만든 스크립트는 그 시트에,
// script.google.com에서 따로 만든 스크립트는 내 드라이브에 새로 만든 'My routine 기록' 시트에 저장한다.
const SHEET_ID = '';
const SPREADSHEET_NAME = 'My routine 기록';
const SHEET_ID_KEY = 'SHEET_ID'; // 자동으로 만든 시트의 ID를 기억하는 스크립트 속성

const ROUTINE_SHEET = '루틴';
const ROUTINE_HEADERS = ['이름', '그림', '색', '추가한 날', 'ID'];
const MONTH_NAME = /^\d{4}-(0[1-9]|1[0-2])$/;
const DAY_HEADERS = ['M', 'T', 'W', 'T', 'F', 'S', 'S']; // 월요일부터 (화면의 월간 표와 같은 순서)
const WIDTH = 10; // A: 달 | B: 루틴 이름·주차 | C~I: 요일 | J: 루틴 ID (이름을 바꿔도 기록을 찾게)
const ID_COLUMN = 9; // J열 (0부터 센 자리)
const CHECK_MARKS = ['O', 'Ｏ', '○', '◯', 'V', '✓', '✔', '1', 'TRUE']; // 시트에서 직접 적을 때 O 대신 써도 되는 표시
const MAX_ROUTINES = 30;
const MAX_NAME_LENGTH = 30;

// 그림: n은 이름, s는 색이 채워지는 외곽선, d는 채우지 않는 선이다.
const ICONS = {
  circle: { n: '동그라미', s: 'M12 3a9 9 0 1 0 0 18a9 9 0 1 0 0-18z' },
  apple: { n: '사과', s: 'M12 7.5c-1.6-1.5-4.6-1.6-6.2.4-1.9 2.4-1.2 6.5.7 9.2 1.3 1.9 2.8 3.2 4.1 2.5.9-.4 1.9-.4 2.8 0 1.3.7 2.8-.6 4.1-2.5 1.9-2.7 2.6-6.8.7-9.2-1.6-2-4.6-1.9-6.2-.4z', d: 'M12 7.5c0-2 .6-3.4 2.3-4.3' },
  book: { n: '책', s: 'M3 5.6c3-1.2 6-1 9 1 3-2 6-2.2 9-1v13c-3-1.2-6-1-9 1-3-2-6-2.2-9-1z', d: 'M12 6.6v13' },
  sun: { n: '해', s: 'M12 6a6 6 0 1 0 0 12a6 6 0 1 0 0-12z', d: 'M12 1.5v2M12 20.5v2M1.5 12h2M20.5 12h2M4.6 4.6l1.4 1.4M18 18l1.4 1.4M4.6 19.4L6 18M18 6l1.4-1.4' },
  heart: { n: '하트', s: 'M12 20s-7.5-4.6-7.5-10A4.2 4.2 0 0 1 12 7.4 4.2 4.2 0 0 1 19.5 10c0 5.4-7.5 10-7.5 10z' },
  pencil: { n: '연필', s: 'M15.5 3.5l5 5L9 20H4v-5z', d: 'M13 6l5 5' },
  dumbbell: { n: '아령', s: 'M2.5 9.5h2.5v5H2.5zM5 7h3.2v10H5zM15.8 7H19v10h-3.2zM19 9.5h2.5v5H19zM8.2 11h7.6v2H8.2z' },
  shoe: { n: '운동화', s: 'M3 17.5V8.5l3.8.6 2.4 2.6 4.6 1.6 5.6 1.2c1.3.3 1.6 1.3 1.6 2.3v.7z', d: 'M9.5 12l1.2-1.4M11.6 12.9l1.2-1.4' },
  cup: { n: '물컵', s: 'M6 4h12l-1.6 15.2a1.5 1.5 0 0 1-1.5 1.3H9.1a1.5 1.5 0 0 1-1.5-1.3z', d: 'M6.6 9.2h10.8' },
  leaf: { n: '잎', s: 'M5 19.5C4 11.5 9 4.5 20 4c-.4 11-7 16.2-15 15.5z', d: 'M5 19.5l9-9' },
  moon: { n: '달', s: 'M20 14.5A8 8 0 1 1 9.5 4a6.5 6.5 0 0 0 10.5 10.5z' },
  star: { n: '별', s: 'M12 3l2.7 5.6 6.1.8-4.5 4.2 1.1 6.1L12 16.8l-5.4 2.9 1.1-6.1-4.5-4.2 6.1-.8z' },
  phones: { n: '헤드폰', s: 'M3.8 13.5h3.7v6.5H3.8zM16.5 13.5h3.7v6.5h-3.7z', d: 'M3.8 15.5V12a8.2 8.2 0 0 1 16.4 0v3.5' }
};
const COLORS = ['#f2d43a', '#bfe04a', '#7fc4e6', '#9db4cc', '#f59ab2', '#f6ad5c', '#b39ddb', '#7fd3ab'];

// 시트를 처음 만들 때 한 번 채워 넣는 기본 루틴이다. 그 뒤로는 '루틴' 탭이 기준이다.
const DEFAULT_ROUTINES = [
  { id: 'r1', name: '아침예배 듣기', icon: 'sun', color: '#f2d43a' },
  { id: 'r2', name: '성경통독 & 감사일기', icon: 'book', color: '#bfe04a' },
  { id: 'r3', name: '영어공부', icon: 'pencil', color: '#7fc4e6' },
  { id: 'r4', name: '운동 & 스트레칭', icon: 'dumbbell', color: '#9db4cc' }
];

function doGet(e) {
  return HtmlService.createHtmlOutput(getHtmlContent())
    .setTitle(PAGE_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// ==============================================
// 화면에서 부르는 함수 (google.script.run)
// ==============================================

/** 루틴 목록과, months(['2026-12', …])에 든 달의 체크 기록을 돌려준다. */
function getState(months) {
  const list = (Array.isArray(months) ? months : []).filter(ym => MONTH_NAME.test(ym)).slice(0, 3);
  return withLock_(() => state_(getSpreadsheet_(), list));
}

/** date(yyyy-MM-dd)의 루틴 id를 체크(on = true)하거나 지운다. 그 달 탭을 다시 쓴다. */
function setCheck(date, id, on) {
  checkDate_(date);
  if (typeof on !== 'boolean') throw new Error('체크 값이 이상해요. 새로 고쳐 주세요.');
  withLock_(() => {
    const ss = getSpreadsheet_();
    const routines = readRoutines_(getRoutineSheet_(ss));
    if (!routines.some(r => r.id === id)) throw new Error('없는 루틴이에요. 새로 고쳐 주세요.');
    const ym = date.slice(0, 7);
    const sheet = ss.getSheetByName(ym);
    const checks = sheet ? readMonth_(sheet, ym, routines, {}) : {};
    if (on) (checks[date] = checks[date] || {})[id] = true;
    else if (checks[date]) delete checks[date][id];
    writeMonth_(ss, ym, routines, checks, today_());
    SpreadsheetApp.flush();
  });
}

/** 루틴을 추가하거나(처음 보는 id) 이름·그림·색을 고친다. */
function saveRoutine(input) {
  const routine = routineInput_(input);
  return changeRoutines_(list => {
    if (list.some(r => r.name === routine.name && r.id !== routine.id)) throw new Error('같은 이름의 루틴이 이미 있어요.');
    const current = list.find(r => r.id === routine.id);
    if (current) {
      current.name = routine.name;
      current.icon = routine.icon;
      current.color = routine.color;
    } else {
      if (list.length >= MAX_ROUTINES) throw new Error('루틴은 ' + MAX_ROUTINES + '개까지 만들 수 있어요.');
      routine.added = today_();
      list.push(routine);
    }
    return list;
  });
}

/** 루틴과 그 체크 기록을 모든 달 탭에서 지운다. */
function deleteRoutine(id) {
  return changeRoutines_(list => list.filter(r => r.id !== id));
}

/** 루틴을 위(delta = -1)나 아래(+1)로 한 칸 옮긴다. 달 탭의 순서도 함께 바뀐다. */
/** 루틴을 delta칸 옮긴다(음수는 위로). 끌어서 옮기면 여러 칸을 한 번에 옮긴다. */
function moveRoutine(id, delta) {
  if (typeof delta !== 'number' || !isFinite(delta) || Math.floor(delta) !== delta) throw new Error('옮길 칸 수가 이상해요.');
  return changeRoutines_(list => {
    const from = list.findIndex(r => r.id === id);
    const to = Math.max(0, Math.min(list.length - 1, from + delta));
    if (from < 0 || to === from) return list;
    const moved = list.splice(from, 1)[0];
    list.splice(to, 0, moved);
    return list;
  });
}

// ==============================================
// 시트
// ==============================================

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function today_() {
  return Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
}

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = SHEET_ID || props.getProperty(SHEET_ID_KEY);
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet(); // 시트에 붙은 스크립트면 그 시트
  if (active) return active;
  const ss = SpreadsheetApp.create(SPREADSHEET_NAME);
  props.setProperty(SHEET_ID_KEY, ss.getId());
  ss.getSheets()[0].setName(ROUTINE_SHEET);
  return ss;
}

/** '루틴' 탭을 연다. 비어 있으면 머리글과 기본 루틴을 채운다. */
function getRoutineSheet_(ss) {
  const sheet = ss.getSheetByName(ROUTINE_SHEET) || ss.insertSheet(ROUTINE_SHEET, 0);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, ROUTINE_HEADERS.length).setValues([ROUTINE_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    const added = today_();
    writeRoutines_(sheet, DEFAULT_ROUTINES.map(r => Object.assign({ added: added }, r)));
  }
  return sheet;
}

/** '루틴' 탭을 읽는다. 시트에서 직접 넣어 ID가 빈 줄에는 ID를 채워 둔다. */
function readRoutines_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const rows = sheet.getRange(2, 1, last - 1, ROUTINE_HEADERS.length).getValues();
  const ids = {}, names = {}, list = [];
  let filled = false;
  rows.forEach(row => {
    const name = cleanName_(row[0]);
    if (!name || names[name] || list.length >= MAX_ROUTINES) return;
    let id = String(row[4] || '').trim();
    if (!/^[\w-]{1,40}$/.test(id) || ids[id]) {
      id = newId_();
      row[4] = id;
      filled = true;
    }
    ids[id] = names[name] = true;
    list.push({ id: id, name: name, icon: iconKey_(row[1]), color: colorOf_(row[2], list.length), added: dateText_(row[3]) });
  });
  if (filled) sheet.getRange(2, 5, rows.length, 1).setValues(rows.map(row => [row[4]]));
  return list;
}

function writeRoutines_(sheet, list) {
  const last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 1, last - 1, ROUTINE_HEADERS.length).clearContent().setBackground(null);
  if (!list.length) return;
  const range = sheet.getRange(2, 1, list.length, ROUTINE_HEADERS.length);
  sheet.getRange(2, 4, list.length, 1).setNumberFormat('@'); // 날짜가 시간대에 따라 하루 밀리지 않게 글자로 둔다
  range.setValues(list.map(r => [safeCell_(r.name), ICONS[r.icon].n, r.color, r.added || '', r.id]));
  sheet.getRange(2, 3, list.length, 1).setBackgrounds(list.map(r => [r.color]));
}

/** 루틴 목록을 바꾸고(fn), 바뀐 목록으로 '루틴' 탭과 모든 달 탭을 다시 쓴다. */
function changeRoutines_(fn) {
  return withLock_(() => {
    const ss = getSpreadsheet_();
    const sheet = getRoutineSheet_(ss);
    const before = readRoutines_(sheet);
    const checks = readAllChecks_(ss, before);
    const after = fn(before.slice(), checks) || before;
    writeRoutines_(sheet, after);
    const months = {};
    ss.getSheets().forEach(s => { if (MONTH_NAME.test(s.getName())) months[s.getName()] = true; });
    Object.keys(checks).forEach(date => { if (Object.keys(checks[date]).length) months[date.slice(0, 7)] = true; });
    const today = today_();
    Object.keys(months).sort().forEach(ym => writeMonth_(ss, ym, after, checks, today));
    SpreadsheetApp.flush();
    return { routines: after };
  });
}

function state_(ss, months) {
  const sheet = getRoutineSheet_(ss);
  const routines = readRoutines_(sheet);
  const checks = {};
  months.forEach(ym => {
    const tab = ss.getSheetByName(ym);
    if (tab) readMonth_(tab, ym, routines, checks);
  });
  const current = ss.getSheetByName(today_().slice(0, 7)) || sheet;
  return {
    routines: routines,
    checks: checks,
    months: months,
    sheetUrl: ss.getUrl() + '#gid=' + current.getSheetId()
  };
}

function readAllChecks_(ss, routines) {
  const checks = {};
  ss.getSheets().forEach(sheet => {
    if (MONTH_NAME.test(sheet.getName())) readMonth_(sheet, sheet.getName(), routines, checks);
  });
  return checks;
}

/**
 * 달 탭에서 O가 적힌 칸을 읽어 into[날짜][루틴 id] = true로 모은다.
 * 머리줄(C열이 M)의 J열 ID로 루틴을 찾고, 없으면 B열 이름으로 찾는다. 머리줄 아래 주차 줄을 차례로 읽는다.
 */
function readMonth_(sheet, ym, routines, into) {
  const info = monthInfo_(ym);
  const values = sheet.getDataRange().getValues();
  const byId = {}, byName = {};
  routines.forEach(r => { byId[r.id] = r; byName[r.name] = r; });
  for (let r = 0; r < values.length; r++) {
    const head = values[r];
    if (String(head[2]).trim().toUpperCase() !== 'M') continue;
    const routine = byId[String(head[ID_COLUMN] || '').trim()] || byName[cleanName_(head[1])];
    if (!routine) continue;
    for (let w = 0; w < info.weeks; w++) {
      const week = values[r + 1 + w];
      if (!week) break;
      for (let c = 0; c < 7; c++) {
        const day = w * 7 + c - info.off + 1;
        if (day < 1 || day > info.dim || !isMark_(week[2 + c])) continue;
        const date = ym + '-' + pad_(day);
        (into[date] = into[date] || {})[routine.id] = true;
      }
    }
  }
  return into;
}

/** 한 달을 탭 하나에 통째로 다시 쓴다. 체크한 날은 O, 지났는데 안 한 날은 X, 오늘과 미래는 빈칸. 칸 색은 넣지 않는다. */
function writeMonth_(ss, ym, routines, checks, today) {
  const info = monthInfo_(ym);
  const rows = [], heads = [];
  const top = blank_('');
  top[0] = info.month + '월';
  rows.push(top);

  routines.forEach(routine => {
    rows.push(blank_(''));
    const head = blank_('');
    head[1] = safeCell_(routine.name);
    DAY_HEADERS.forEach((label, c) => { head[2 + c] = label; });
    head[ID_COLUMN] = routine.id;
    heads.push(rows.length + 1);
    rows.push(head);
    for (let w = 0; w < info.weeks; w++) {
      const row = blank_('');
      row[1] = w + 1;
      for (let c = 0; c < 7; c++) {
        const day = w * 7 + c - info.off + 1;
        if (day < 1 || day > info.dim) continue;
        const date = ym + '-' + pad_(day);
        if (checks[date] && checks[date][routine.id]) {
          row[2 + c] = 'O';
        } else if (date < today) {
          row[2 + c] = 'X';
        }
      }
      rows.push(row);
    }
  });

  const sheet = ss.getSheetByName(ym) || ss.insertSheet(ym, monthIndex_(ss, ym));
  sheet.clear();
  sheet.getRange(1, 1, rows.length, WIDTH).setValues(rows);
  sheet.getRange(1, 3, rows.length, 7).setHorizontalAlignment('center');
  sheet.getRange(1, ID_COLUMN + 1, rows.length, 1).setFontColor('#bbbbbb');
  sheet.getRange(1, 1).setFontWeight('bold');
  if (heads.length) sheet.getRangeList(heads.map(r => 'B' + r + ':I' + r)).setFontWeight('bold');
}

/** 새 달 탭을 놓을 자리: '루틴' 탭 바로 뒤에 최근 달부터. */
function monthIndex_(ss, ym) {
  const sheets = ss.getSheets();
  let after = -1;
  for (let i = 0; i < sheets.length; i++) {
    const name = sheets[i].getName();
    if (name === ROUTINE_SHEET && after < 0) after = i;
    if (MONTH_NAME.test(name)) {
      if (name < ym) return i;
      after = i;
    }
  }
  return after + 1;
}

// ==============================================
// 작은 도우미
// ==============================================

/** 달의 날 수(dim), 1일 앞의 빈칸 수(off, 월요일 시작), 주 수(weeks). 화면의 월간 표와 같은 계산이다. */
function monthInfo_(ym) {
  const year = Number(ym.slice(0, 4)), month = Number(ym.slice(5, 7));
  const dim = new Date(year, month, 0).getDate();
  const off = (new Date(year, month - 1, 1).getDay() + 6) % 7;
  return { year: year, month: month, dim: dim, off: off, weeks: Math.ceil((off + dim) / 7) };
}

function isRealDate_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) return false;
  const ym = date.slice(0, 7), day = Number(date.slice(8));
  return MONTH_NAME.test(ym) && day >= 1 && day <= monthInfo_(ym).dim;
}

function checkDate_(date) {
  if (!isRealDate_(date)) throw new Error('날짜가 이상해요: ' + date);
  // 폰 시간대가 조금 달라도 되게 하루 여유를 둔다.
  const tomorrow = Utilities.formatDate(new Date(Date.now() + 864e5), TIME_ZONE, 'yyyy-MM-dd');
  if (date > tomorrow) throw new Error('아직 오지 않은 날은 체크할 수 없어요.');
}

function routineInput_(value) {
  const v = value && typeof value === 'object' ? value : {};
  const name = cleanName_(v.name);
  if (!name) throw new Error('루틴 이름을 적어 주세요.');
  return {
    id: typeof v.id === 'string' && /^[\w-]{1,40}$/.test(v.id) ? v.id : newId_(),
    name: name,
    icon: ICONS[v.icon] ? v.icon : 'circle',
    color: colorOf_(v.color, 0)
  };
}

function cleanName_(value) {
  return String(value == null ? '' : value).replace(/^'/, '').trim().slice(0, MAX_NAME_LENGTH);
}

/** 시트에는 그림 이름(해, 책)이 들어 있다. 영어 키(sun)로 적어도 알아본다. */
function iconKey_(value) {
  const text = String(value || '').trim();
  if (ICONS[text]) return text;
  return Object.keys(ICONS).find(k => ICONS[k].n === text) || 'circle';
}

function colorOf_(value, index) {
  const text = String(value || '').trim();
  return /^#[0-9a-f]{6}$/i.test(text) ? text.toLowerCase() : COLORS[index % COLORS.length];
}

function dateText_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]') return Utilities.formatDate(value, TIME_ZONE, 'yyyy-MM-dd');
  const text = String(value || '').trim().slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(text) ? text : '';
}

function isMark_(value) {
  return value === true || CHECK_MARKS.indexOf(String(value).trim().toUpperCase()) >= 0;
}

/** =, +, -, @로 시작하면 시트가 수식으로 읽지 않도록 앞에 '를 붙인다. */
function safeCell_(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function newId_() {
  return 'r' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);
}

function pad_(n) {
  return (n < 10 ? '0' : '') + n;
}

function blank_(fill) {
  const row = [];
  for (let i = 0; i < WIDTH; i++) row.push(fill);
  return row;
}

// ==============================================
// 화면
// ==============================================

function getHtmlContent() {
  const state = getState([today_().slice(0, 7)]);
  // </script> 같은 문자열이 스크립트 태그를 끊지 않도록 <를 이스케이프한다.
  const json = value => JSON.stringify(value).replace(/</g, '\\u003c');

  return String.raw`<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<!-- 웹앱 화면은 iframe 안에서 열리므로, 링크가 iframe이 아니라 창 전체를 이동시키게 한다. -->
<base target="_top">
<title>${PAGE_TITLE}</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Gaegu:wght@400;700&family=Gowun+Dodum&display=swap" rel="stylesheet">
<style>
/* VOICE everyday, calm and personal
   IDEA a bullet-journal habit page: pen-drawn icons on ruled paper, highlighter titles
   PICTURE today's big outline icons filling with colour, then each month grid filling into ribbons
   COLOUR paper white ground, black pen ink, lime highlighter band; each routine its own highlighter
   TYPE Gaegu (handwriting) for titles and numbers + Gowun Dodum for text
   LAYOUT lime band with date and today tiles; month cards below, 1 column on phone, 2 when wide */
:root{color-scheme:light;--bg:#fdfdf9;--ink:#1b1c1a;--mute:#696a63;--rule:#e0e0d6;--band:#e4f36a;--bandink:#1b1c1a;--card:#fff;--tile:#fffff6;--line:#1b1c1a;--soft:#f3f3ec;--warn:#b3261e}
@media (prefers-color-scheme:dark){:root:not([data-theme=light]){color-scheme:dark;--bg:#141513;--ink:#ecece6;--mute:#a4a59d;--rule:#2e2f2b;--band:#2b3113;--bandink:#eef6c4;--card:#1c1d1a;--tile:#20241a;--line:#e6e6df;--soft:#262722;--warn:#ff8a80}}
:root[data-theme=dark]{color-scheme:dark;--bg:#141513;--ink:#ecece6;--mute:#a4a59d;--rule:#2e2f2b;--band:#2b3113;--bandink:#eef6c4;--card:#1c1d1a;--tile:#20241a;--line:#e6e6df;--soft:#262722;--warn:#ff8a80}
*{box-sizing:border-box;min-width:0}
html,body{margin:0}
body{background:var(--bg);color:var(--ink);font:16px/1.55 "Gowun Dodum",system-ui,sans-serif;overflow-x:clip;-webkit-tap-highlight-color:transparent}
body.lock{overflow:hidden}
button,input{font:inherit;color:inherit}
button{cursor:pointer}
.wrap{max-width:1040px;margin:0 auto;padding-left:max(16px,env(safe-area-inset-left,0px));padding-right:max(16px,env(safe-area-inset-right,0px))}
.band{background:var(--band);color:var(--bandink);padding:22px 0 26px}
.top{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}
h1{font:700 40px/1.05 Gaegu,"Gowun Dodum",sans-serif;margin:0;letter-spacing:-.01em}
.date{margin:6px 0 0;font-size:17px}
.gear{flex:none;width:44px;height:44px;border-radius:50%;border:1.5px solid var(--bandink);background:transparent;display:grid;place-items:center}
.gear svg{width:22px;height:22px;fill:none;stroke:currentColor;stroke-width:1.7;stroke-linecap:round;stroke-linejoin:round}
.nudge{margin:10px 0 0;display:inline-flex;gap:8px;align-items:center;flex-wrap:wrap;background:var(--tile);color:var(--ink);border-radius:999px;padding:6px 14px;font-size:14px}
.nudge.err{color:var(--warn);border-radius:14px}
.nudge .sm{height:32px;color:var(--ink)}
.tbtn{margin-top:14px;display:inline-flex;align-items:center;gap:6px;height:38px;padding:0 16px;border-radius:999px;border:1.5px solid var(--bandink);background:transparent;color:var(--bandink);font-size:15px}
.tbtn .ar{display:inline-block;font-size:12px;transition:transform .2s}
.tbtn[aria-expanded=true] .ar{transform:rotate(180deg)}
.today{display:grid;grid-template-columns:repeat(auto-fill,minmax(100px,1fr));gap:10px;margin-top:16px}
.tile{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:4px;padding:10px 6px 9px;border-radius:14px;border:1.5px solid var(--line);background:var(--tile);color:var(--ink);text-align:center;min-height:92px;transition:background .2s}
.tile .ic{width:42px;height:42px}
.tile .nm{font-size:14px;line-height:1.3;word-break:keep-all}
.tile.on{background:#dcdcd6;color:#1b1c1a;--line:#1b1c1a}.tile.on .ic .s{fill:none}
.ld{opacity:.35}
.ic{display:block;overflow:visible}
.ic .s{fill:transparent;stroke:var(--line);stroke-width:1.5;stroke-linejoin:round;transition:fill .2s}
.ic .d{fill:none;stroke:var(--line);stroke-width:1.5;stroke-linecap:round;stroke-linejoin:round}
.on .ic .s{fill:var(--c)}
.pop .ic{animation:pop .35s ease-out}
@keyframes pop{0%{transform:scale(.7)}60%{transform:scale(1.15)}100%{transform:scale(1)}}
@media (prefers-reduced-motion:reduce){.pop .ic{animation:none}.ic .s{transition:none}}
.empty{margin-top:18px;padding:18px;border-radius:18px;background:var(--tile);color:var(--ink)}
.month{padding:26px 0 48px}
.mnav{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:16px}
.mnav h2{font:700 32px/1.05 Gaegu,sans-serif;margin:0 6px;white-space:nowrap}
.nb{width:44px;height:44px;border-radius:50%;border:1.5px solid var(--rule);background:var(--card);font-size:22px;line-height:1}
.chip{height:36px;padding:0 14px;border-radius:999px;border:1.5px solid var(--rule);background:var(--card);font-size:14px}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(100%,260px),1fr));gap:12px}
.card{background:var(--card);border:1px solid var(--rule);border-radius:16px;padding:12px 12px 8px}
.ch{margin-bottom:4px}
.ch h3{margin:0;font:700 20px/1.2 Gaegu,sans-serif}
.hl{background:linear-gradient(transparent 52%,color-mix(in srgb,var(--c) 75%,transparent) 52%);padding:0 3px}
.gr{display:grid;grid-template-columns:18px repeat(7,minmax(0,1fr));align-items:center;border-top:1px solid var(--rule)}
.gr.hd{border-top:0;font-size:12px;color:var(--mute);text-align:center;padding-bottom:2px}
.wk{font:700 15px Gaegu,sans-serif;color:var(--mute)}
.cell{display:grid;place-items:center;aspect-ratio:1;max-height:36px;width:100%;border:0;background:none;padding:4px;border-radius:8px}
.cell .ic{width:100%;max-width:22px;height:auto;aspect-ratio:1}
.cell.on{background:color-mix(in srgb,var(--c) 28%,transparent)}
.cell.now{outline:2px solid var(--ink);outline-offset:-3px}
.cell:disabled{opacity:.28;cursor:default}
button:focus-visible,input:focus-visible,.btn:focus-within,a.btn:focus-visible{outline:2.5px solid #2f6fdb;outline-offset:2px}
.sheet{position:fixed;inset:0;background:rgba(10,10,8,.45);display:flex;align-items:flex-end;justify-content:center;z-index:10}
.sheet[hidden],.today[hidden],.tbtn[hidden]{display:none}
.panel{background:var(--bg);color:var(--ink);width:100%;max-width:560px;max-height:92vh;overflow-y:auto;border-radius:22px 22px 0 0;padding:18px max(16px,env(safe-area-inset-left,0px)) calc(24px + env(safe-area-inset-bottom,0px))}
@media (min-width:640px){.sheet{align-items:center}.panel{border-radius:22px}}
.phead{display:flex;justify-content:space-between;align-items:center}
.phead h2{font:700 30px Gaegu,sans-serif;margin:0}
.x{width:44px;height:44px;border-radius:50%;border:1.5px solid var(--rule);background:var(--card);font-size:22px}
.panel section{border-top:1px solid var(--rule);padding:14px 0 6px;margin-top:12px}
.panel h3{margin:0 0 10px;font:700 22px Gaegu,sans-serif}
.rlist{list-style:none;margin:0;padding:0}
.rlist li{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:8px 0;border-bottom:1px solid var(--rule);background:var(--bg);transition:transform .15s}
.rlist li.drag{position:relative;z-index:2;transition:none;border-radius:12px;box-shadow:0 8px 20px rgba(0,0,0,.18)}
.grip{flex:none;width:32px;height:40px;margin-right:-6px;border:0;border-radius:8px;background:none;color:var(--mute);display:grid;place-items:center;cursor:grab;touch-action:none}
.grip svg{width:14px;height:22px;fill:currentColor}
.drag .grip{cursor:grabbing;color:var(--ink)}
.rlist .ic{width:30px;height:30px}
.rn{flex:1 1 0;line-height:1.3}
.ra{display:flex;gap:4px}
.sm{min-width:40px;height:40px;border-radius:10px;border:1px solid var(--rule);background:var(--card);font-size:14px;padding:0 8px}
.sm.dg{color:var(--warn)}
.confirm{width:100%;display:flex;gap:8px;align-items:center;flex-wrap:wrap;background:var(--soft);border-radius:12px;padding:8px 10px;font-size:14px}
.confirm span{flex:1 1 160px}
label,.lab{display:block;font-size:14px;color:var(--mute);margin:10px 0 6px}
input[type=text]{width:100%;font-size:16px;padding:10px 12px;border-radius:12px;border:1.5px solid var(--rule);background:var(--card)}
.ipick{display:grid;grid-template-columns:repeat(auto-fill,minmax(48px,1fr));gap:6px}
.ipick button{height:48px;border-radius:12px;border:1.5px solid var(--rule);background:var(--card);display:grid;place-items:center;padding:0}
.ipick .ic{width:28px;height:28px}
.ipick button[aria-pressed=true]{border-color:var(--ink);border-width:2.5px}
.cpick{display:flex;flex-wrap:wrap;gap:8px}
.cpick button{width:40px;height:40px;border-radius:50%;border:2px solid var(--rule);background:var(--c)}
.cpick button[aria-pressed=true]{border-color:var(--ink);box-shadow:0 0 0 3px var(--bg) inset}
.row{display:flex;gap:8px;flex-wrap:wrap;margin:12px 0}
.btn{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:0 16px;border-radius:12px;border:1.5px solid var(--ink);background:var(--card);font-size:15px;margin:0;color:var(--ink);cursor:pointer;text-decoration:none}
.btn.pri{background:var(--ink);color:var(--bg)}
.note{font-size:14px;color:var(--mute);margin:6px 0}
.note.err{color:var(--warn)}
.note:empty{display:none}
</style>
</head>
<body>
<header class="band">
  <div class="wrap">
    <div class="top">
      <div>
        <h1>My routine</h1>
        <p class="date" id="date"></p>
      </div>
      <button class="gear" data-act="open" aria-label="설정 열기"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg></button>
    </div>
    <div id="nudge"></div>
    <button class="tbtn" id="tbtn" data-act="tt" aria-expanded="false" aria-controls="today">오늘 체크 <span class="ar" aria-hidden="true">▾</span></button>
    <div id="today" class="today" hidden></div>
  </div>
</header>
<main class="month">
  <div class="wrap">
    <div class="mnav">
      <button class="nb" data-act="prev" aria-label="이전 달">‹</button>
      <h2 id="mlabel"></h2>
      <button class="nb" data-act="next" aria-label="다음 달">›</button>
      <button class="chip" data-act="now" id="nowbtn" hidden>이번 달로</button>
    </div>
    <div id="cards" class="cards"></div>
  </div>
</main>

<div class="sheet" id="sheet" hidden>
  <div class="panel" role="dialog" aria-modal="true" aria-labelledby="st">
    <div class="phead"><h2 id="st">설정</h2><button class="x" data-act="close" aria-label="닫기">×</button></div>
    <p id="pmsg" class="note err" role="alert"></p>
    <section>
      <h3>내 루틴</h3>
      <ul id="rlist" class="rlist"></ul>
    </section>
    <section>
      <h3 id="ftitle">새 루틴 추가</h3>
      <form id="rform">
        <label for="rname">이름</label>
        <input type="text" id="rname" maxlength="30" autocomplete="off" placeholder="예: 물 2L 마시기">
        <p class="lab">그림</p>
        <div id="ipick" class="ipick"></div>
        <p class="lab">색</p>
        <div id="cpick" class="cpick"></div>
        <div class="row"><button type="submit" class="btn pri" id="fsave">추가</button><button type="button" class="btn" id="fcancel" data-act="fcancel" hidden>취소</button></div>
        <p id="fmsg" class="note" role="status"></p>
      </form>
    </section>
    <section>
      <h3>구글 시트</h3>
      <p class="note">루틴과 체크 기록은 구글 시트에 저장돼요. 달마다 탭이 하나씩 있고, 체크한 날은 O로 적혀요. 시트에서 O를 적거나 지워도 앱을 다시 열면 반영돼요.</p>
      <div class="row"><a class="btn" id="sheetlink" href="#" target="_blank" rel="noopener">시트 열기 ↗</a></div>
    </section>
  </div>
</div>

<script>
{
const ICONS=${json(ICONS)};
const COLORS=${json(COLORS)};
const MAXR=${MAX_ROUTINES};
const S=${json(state)};
const WD=['일','월','화','수','목','금','토'];
const $=id=>document.getElementById(id);
const pad=n=>String(n).padStart(2,'0');
const key=(y,m,d)=>y+'-'+pad(m+1)+'-'+pad(d);
const dkey=d=>key(d.getFullYear(),d.getMonth(),d.getDate());
const tk=()=>dkey(new Date());
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

const loaded={},loading={};
S.months.forEach(m=>{loaded[m]=true});
const now=new Date();
let vy=now.getFullYear(),vm=now.getMonth(),pop='',lastToday=tk(),showToday=false,pendDel=null,errMsg='',savingOn=false;
const F={edit:null,icon:'circle',color:COLORS[4]};
const has=(d,id)=>!!(S.checks[d]&&S.checks[d][id]);

// ---------- 서버(시트)와 주고받기 ----------
// 바꾼 내용은 화면에 먼저 보여 주고, 한 줄로 세워 차례대로 시트에 저장한다(체크 순서가 뒤바뀌지 않게).
const Q=[];let busy=false,slowT=null;
function call(fn,args,ok,bad){const r=google.script.run.withSuccessHandler(ok).withFailureHandler(bad);r[fn].apply(r,args)}
function run(fn,args,ok){Q.push({fn,args,ok});pump()}
function pump(){
  if(busy)return;
  const job=Q.shift();
  if(!job){clearTimeout(slowT);slowT=null;if(savingOn){savingOn=false;renderNudge()}return}
  busy=true;
  if(!slowT)slowT=setTimeout(()=>{savingOn=true;renderNudge()},700);
  call(job.fn,job.args,res=>{busy=false;if(job.ok)job.ok(res);pump()},err=>{
    busy=false;Q.length=0;clearTimeout(slowT);slowT=null;savingOn=false;
    showErr('저장하지 못했어요. 시트에 있는 기록을 다시 불러왔어요.',err);
    reload();
  });
}
const idle=()=>!busy&&!Q.length;
function showErr(m,err){errMsg=m+(err&&err.message?' ('+err.message+')':'');renderNudge()}
function renderNudge(){
  $('nudge').innerHTML=errMsg?'<p class="nudge err" role="alert"><span>'+esc(errMsg)+'</span><button class="sm" data-act="dismiss">닫기</button></p>':(savingOn?'<p class="nudge">저장 중…</p>':'');
  $('pmsg').textContent=errMsg;
}
// 시트에서 받은 달의 기록으로 바꾼다.
function merge(st){
  st.months.forEach(m=>{
    for(const d of Object.keys(S.checks))if(d.slice(0,7)===m)delete S.checks[d];
    loaded[m]=true;delete loading[m];
  });
  for(const [d,v] of Object.entries(st.checks))S.checks[d]=v;
}
function apply(st){S.routines=st.routines;S.sheetUrl=st.sheetUrl;merge(st);render();if(!$('sheet').hidden)renderSheet()}
function setRoutines(res){if(idle()){S.routines=res.routines;render();if(!$('sheet').hidden)renderSheet()}}
// 앱을 다시 열거나 저장에 실패하면, 보낼 변경이 없을 때 시트를 다시 읽는다(시트에서 직접 고친 것도 반영).
function reload(){
  call('getState',[Object.keys(loaded)],st=>{if(idle())apply(st)},err=>showErr('시트를 불러오지 못했어요. 인터넷 연결을 확인해 주세요.',err));
}
// 아직 안 불러온 달은 볼 때 불러온다.
function need(ym){
  if(loaded[ym]||loading[ym])return;
  loading[ym]=true;
  call('getState',[[ym]],st=>{merge(st);render()},err=>{delete loading[ym];showErr('기록을 불러오지 못했어요.',err)});
}

// ---------- 화면 ----------
function toggle(d,id){
  if(!loaded[d.slice(0,7)])return;
  const on=!has(d,id);
  if(on){(S.checks[d]=S.checks[d]||{})[id]=true;pop=d+'|'+id}
  else{delete S.checks[d][id];if(!Object.keys(S.checks[d]).length)delete S.checks[d];pop=''}
  errMsg='';renderNudge();render();
  run('setCheck',[d,id,on]);
}
function icon(name){
  const I=ICONS[name]||ICONS.circle;
  return '<svg class="ic" viewBox="0 0 24 24" aria-hidden="true"><path class="s" d="'+I.s+'"/>'+(I.d?'<path class="d" d="'+I.d+'"/>':'')+'</svg>';
}

function render(){
  const t=tk(),d=new Date(),R=S.routines,tready=!!loaded[t.slice(0,7)];
  lastToday=t;
  if(!tready)need(t.slice(0,7));
  $('date').textContent=(d.getMonth()+1)+'월 '+d.getDate()+'일 '+WD[d.getDay()]+'요일';
  $('today').innerHTML=R.length?R.map(r=>{
    const on=has(t,r.id);
    return '<button class="tile'+(on?' on':'')+(tready?'':' ld')+(pop===t+'|'+r.id?' pop':'')+'" style="--c:'+r.color+'" data-act="t" data-d="'+t+'" data-id="'+r.id+'" aria-pressed="'+on+'"'+(tready?'':' disabled')+'>'+icon(r.icon)+'<span class="nm">'+esc(r.name)+'</span></button>';
  }).join(''):'';
  $('today').hidden=!R.length||!showToday;
  $('tbtn').hidden=!R.length;
  $('tbtn').setAttribute('aria-expanded',showToday);
  $('mlabel').textContent=vy+'년 '+(vm+1)+'월';
  $('nowbtn').hidden=(vy===d.getFullYear()&&vm===d.getMonth());
  const ym=vy+'-'+pad(vm+1),ready=!!loaded[ym];
  if(!ready)need(ym);
  const first=new Date(vy,vm,1),off=(first.getDay()+6)%7,dim=new Date(vy,vm+1,0).getDate(),rows=Math.ceil((off+dim)/7);
  const head='<div class="gr hd"><span></span>'+['월','화','수','목','금','토','일'].map(w=>'<span>'+w+'</span>').join('')+'</div>';
  $('cards').innerHTML=R.length?R.map(r=>{
    let body='';
    for(let w=0;w<rows;w++){
      body+='<div class="gr"><span class="wk">'+(w+1)+'</span>';
      for(let c=0;c<7;c++){
        const day=w*7+c-off+1;
        if(day<1||day>dim){body+='<span></span>';continue}
        const k=key(vy,vm,day),on=has(k,r.id),fut=k>t;
        body+='<button class="cell'+(on?' on':'')+(k===t?' now':'')+(pop===k+'|'+r.id?' pop':'')+'" data-act="t" data-d="'+k+'" data-id="'+r.id+'"'+(fut||!ready?' disabled':'')+' aria-pressed="'+on+'" aria-label="'+(vm+1)+'월 '+day+'일 '+esc(r.name)+'">'+icon(r.icon)+'</button>';
      }
      body+='</div>';
    }
    return '<article class="card'+(ready?'':' ld')+'" style="--c:'+r.color+'"><div class="ch"><h3><span class="hl">'+esc(r.name)+'</span></h3></div>'+head+body+'</article>';
  }).join(''):'<div class="empty">루틴이 없어요. 오른쪽 위 설정에서 루틴을 추가해 주세요.</div>';
  pop='';
}

function renderSheet(){
  if(drag){drag.dirty=true;return}
  const R=S.routines,fg=document.activeElement&&document.activeElement.closest('.grip'),fid=fg&&fg.dataset.id;
  $('rlist').innerHTML=R.length?R.map((r,i)=>{
    let h='<li data-id="'+r.id+'" style="--c:'+r.color+'"><button class="grip" data-id="'+r.id+'" aria-label="'+esc(r.name)+' 순서 바꾸기: 끌거나 위아래 화살표 키">'+GRIP+'</button><span class="on">'+icon(r.icon)+'</span><span class="rn">'+esc(r.name)+'</span><span class="ra">'+
      '<button class="sm" data-act="edit" data-id="'+r.id+'">수정</button>'+
      '<button class="sm dg" data-act="del" data-id="'+r.id+'">삭제</button></span>';
    if(pendDel===r.id)h+='<div class="confirm"><span>"'+esc(r.name)+'"와 체크 기록을 시트에서도 모두 지울까요?</span><button class="sm dg" data-act="delYes" data-id="'+r.id+'">삭제</button><button class="sm" data-act="delNo">취소</button></div>';
    return h+'</li>';
  }).join(''):'<li>아직 루틴이 없어요.</li>';
  if(fid){const again=$('rlist').querySelector('.grip[data-id="'+fid+'"]');if(again)again.focus()}
  renderPick();
  $('sheetlink').href=S.sheetUrl;
}
function renderPick(){
  $('ipick').innerHTML=Object.entries(ICONS).map(([k,v])=>'<button type="button" class="'+(F.icon===k?'on':'')+'" style="--c:'+F.color+'" data-act="pi" data-v="'+k+'" aria-pressed="'+(F.icon===k)+'" aria-label="'+v.n+'">'+icon(k)+'</button>').join('');
  $('cpick').innerHTML=COLORS.map(c=>'<button type="button" style="--c:'+c+'" data-act="pc" data-v="'+c+'" aria-pressed="'+(F.color===c)+'" aria-label="색 '+c+'"></button>').join('');
}
function resetForm(){
  F.edit=null;F.icon='circle';F.color=COLORS[S.routines.length%COLORS.length];
  $('rname').value='';$('ftitle').textContent='새 루틴 추가';$('fsave').textContent='추가';$('fcancel').hidden=true;$('fmsg').textContent='';
}
function openSheet(){resetForm();pendDel=null;$('sheet').hidden=false;document.body.classList.add('lock');renderSheet()}
function closeSheet(){$('sheet').hidden=true;document.body.classList.remove('lock')}

document.addEventListener('click',e=>{
  const b=e.target.closest('[data-act]');
  if(!b){if(e.target===$('sheet'))closeSheet();return}
  const a=b.dataset.act,id=b.dataset.id,R=S.routines,i=R.findIndex(r=>r.id===id);
  if(a==='t')toggle(b.dataset.d,id);
  else if(a==='prev'){vm--;if(vm<0){vm=11;vy--}render()}
  else if(a==='next'){vm++;if(vm>11){vm=0;vy++}render()}
  else if(a==='now'){const d=new Date();vy=d.getFullYear();vm=d.getMonth();render()}
  else if(a==='tt'){showToday=!showToday;render()}
  else if(a==='open')openSheet();
  else if(a==='close')closeSheet();
  else if(a==='dismiss'){errMsg='';renderNudge()}
  else if(a==='del'){pendDel=id;renderSheet()}
  else if(a==='delNo'){pendDel=null;renderSheet()}
  else if(a==='delYes'&&i>=0){
    R.splice(i,1);
    for(const d of Object.keys(S.checks)){delete S.checks[d][id];if(!Object.keys(S.checks[d]).length)delete S.checks[d]}
    if(F.edit===id)resetForm();
    pendDel=null;render();renderSheet();run('deleteRoutine',[id],setRoutines);
  }
  else if(a==='edit'&&i>=0){
    const r=R[i];F.edit=id;F.icon=r.icon;F.color=r.color;
    $('rname').value=r.name;$('ftitle').textContent='루틴 수정';$('fsave').textContent='저장';$('fcancel').hidden=false;$('fmsg').textContent='';
    renderPick();$('rform').scrollIntoView({behavior:'smooth',block:'start'});
  }
  else if(a==='fcancel'){resetForm();renderPick()}
  else if(a==='pi'){F.icon=b.dataset.v;renderPick()}
  else if(a==='pc'){F.color=b.dataset.v;renderPick()}
});

$('rform').addEventListener('submit',e=>{
  e.preventDefault();
  const name=$('rname').value.trim().slice(0,30);
  if(!name){$('fmsg').textContent='이름을 적어 주세요.';$('rname').focus();return}
  if(S.routines.some(r=>r.name===name&&r.id!==F.edit)){$('fmsg').textContent='같은 이름의 루틴이 이미 있어요.';return}
  let r;
  if(F.edit){r=S.routines.find(x=>x.id===F.edit);if(!r)return;r.name=name;r.icon=F.icon;r.color=F.color}
  else{
    if(S.routines.length>=MAXR){$('fmsg').textContent='루틴은 '+MAXR+'개까지 만들 수 있어요.';return}
    r={id:'r'+Date.now().toString(36),name,icon:F.icon,color:F.color};S.routines.push(r);
  }
  const was=F.edit;
  resetForm();render();renderSheet();
  $('fmsg').textContent=was?'수정했어요.':'"'+name+'"을(를) 추가했어요.';
  run('saveRoutine',[{id:r.id,name:r.name,icon:r.icon,color:r.color}],setRoutines);
});
// ---------- 설정: 루틴 순서를 끌어서 바꾸기 ----------
// 손잡이(⋮⋮)를 누른 채 위아래로 끌면 다른 줄이 비켜 주고, 놓으면 그 자리로 옮겨 시트에 저장한다.
const GRIP='<svg viewBox="0 0 14 22" aria-hidden="true"><circle cx="4" cy="4" r="1.8"/><circle cx="10" cy="4" r="1.8"/><circle cx="4" cy="11" r="1.8"/><circle cx="10" cy="11" r="1.8"/><circle cx="4" cy="18" r="1.8"/><circle cx="10" cy="18" r="1.8"/></svg>';
let drag=null;
function moveTo(id,from,to){
  if(to===from)return;
  const R=S.routines;R.splice(to,0,R.splice(from,1)[0]);
  render();renderSheet();run('moveRoutine',[id,to-from],setRoutines);
}
$('rlist').addEventListener('pointerdown',e=>{
  const g=e.target.closest('.grip');
  if(!g||drag||e.button>0)return;
  e.preventDefault();
  const items=[...$('rlist').children],li=g.closest('li'),from=items.indexOf(li);
  g.setPointerCapture(e.pointerId);
  drag={g,li,id:g.dataset.id,items,from,to:from,y0:e.clientY,rects:items.map(x=>x.getBoundingClientRect()),dirty:false};
  li.classList.add('drag');
});
$('rlist').addEventListener('pointermove',e=>{
  if(!drag)return;
  const {li,items,rects,from}=drag,dy=e.clientY-drag.y0,mid=rects[from].top+rects[from].height/2+dy,hgt=rects[from].height;
  let to=from;
  for(let k=from+1;k<items.length;k++)if(mid>rects[k].top+rects[k].height/2)to=k;
  for(let k=from-1;k>=0;k--)if(mid<rects[k].top+rects[k].height/2)to=k;
  drag.to=to;
  li.style.transform='translateY('+dy+'px)';
  items.forEach((x,k)=>{if(x!==li)x.style.transform=(k>from&&k<=to)?'translateY(-'+hgt+'px)':(k<from&&k>=to)?'translateY('+hgt+'px)':''});
});
function endDrag(){
  if(!drag)return;
  const {li,items,id,from,to}=drag;
  items.forEach(x=>{x.style.transform=''});li.classList.remove('drag');
  drag=null;
  if(to!==from)moveTo(id,from,to);else renderSheet();
}
$('rlist').addEventListener('pointerup',endDrag);
$('rlist').addEventListener('pointercancel',endDrag);
$('rlist').addEventListener('keydown',e=>{
  const g=e.target.closest('.grip');
  if(!g||(e.key!=='ArrowUp'&&e.key!=='ArrowDown'))return;
  e.preventDefault();
  const id=g.dataset.id,from=S.routines.findIndex(r=>r.id===id),to=from+(e.key==='ArrowUp'?-1:1);
  if(from<0||to<0||to>=S.routines.length)return;
  moveTo(id,from,to);
});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!$('sheet').hidden)closeSheet()});
const tick=()=>{if(tk()!==lastToday){const d=new Date();vy=d.getFullYear();vm=d.getMonth();render()}};
document.addEventListener('visibilitychange',()=>{if(document.hidden)return;tick();if(idle())reload()});
setInterval(tick,60000);

render();
}
</script>
</body>
</html>`;
}
