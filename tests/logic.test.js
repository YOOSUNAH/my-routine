// 실행: node --test tests/logic.test.js
// Code.gs를 가짜 구글 시트(fake-sheets.js) 위에서 돌려 시트에 어떻게 적히는지 확인한다.
// 오늘은 2026-12-05(토, 한국 시간)로 고정한다.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { makeEnv } = require('./fake-sheets');

const source = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
const plain = value => JSON.parse(JSON.stringify(value));

function load(opts) {
  opts = opts || {};
  const env = makeEnv(opts);
  const fixed = Date.parse(opts.now || '2026-12-05T12:00:00+09:00');
  class FixedDate extends Date {
    constructor(...args) { if (args.length) super(...args); else super(fixed); }
    static now() { return fixed; }
  }
  const ctx = vm.createContext(Object.assign({ Date: FixedDate }, env.services));
  vm.runInContext(source, ctx);
  const ss = () => env.active || env.spreadsheets()[0];
  return { env, gs: ctx, ss, tab: name => ss().getSheetByName(name) };
}

// 2026년 12월: 1일이 화요일이라 첫 주 월요일 칸은 비고, 5주다.
// 탭 줄: 1 '12월' | 2 빈 줄 | 3 첫 루틴 머리줄 | 4~8 주차 | 9 빈 줄 | 10 둘째 루틴 머리줄 | 11~15 주차 …
// 칸: B 이름·주차, C 월 … I 일, J 루틴 ID

test('처음 열면 새 시트를 만들고 기본 루틴 4개를 채운다', () => {
  const { env, gs, ss } = load();
  const state = plain(gs.getState(['2026-12']));
  assert.equal(env.props.SHEET_ID, ss().getId());
  assert.deepEqual(ss().names(), ['루틴']);
  assert.deepEqual(state.routines.map(r => r.name), ['아침예배 듣기', '성경통독 & 감사일기', '영어공부', '운동 & 스트레칭']);
  assert.deepEqual(state.routines[0], { id: 'r1', name: '아침예배 듣기', icon: 'sun', color: '#f2d43a', added: '2026-12-05' });
  assert.deepEqual(state.checks, {});
  assert.deepEqual(state.months, ['2026-12']);
  const sheet = ss().getSheetByName('루틴');
  assert.equal(sheet.dump().split('\n')[0], '이름|그림|색|추가한 날|ID');
  assert.equal(sheet.dump().split('\n')[1], '아침예배 듣기|해|#f2d43a|2026-12-05|r1');
  // 다시 열어도 새 시트를 또 만들지 않는다.
  gs.getState([]);
  assert.equal(env.spreadsheets().length, 1);
});

test('시트에 붙은 스크립트는 그 시트에 저장하고, 루틴 탭을 맨 앞에 둔다', () => {
  const { env, gs } = load({ bound: true });
  gs.getState([]);
  assert.equal(env.spreadsheets().length, 1);
  assert.deepEqual(env.active.names(), ['루틴', '시트1']);
  assert.equal(env.props.SHEET_ID, undefined);
});

test('체크하면 그 달 탭에 O가 적히고, 칸 색은 넣지 않는다', () => {
  const { gs, tab } = load();
  gs.setCheck('2026-12-01', 'r1', true);
  gs.setCheck('2026-12-05', 'r1', true);
  const sheet = tab('2026-12');
  assert.equal(sheet.cell('A1'), '12월');
  assert.deepEqual(sheet.getRange('B3:J3').getValues()[0], ['아침예배 듣기', 'M', 'T', 'W', 'T', 'F', 'S', 'S', 'r1']);
  assert.equal(sheet.cell('B4'), 1);
  assert.equal(sheet.cell('C4'), ''); // 11월 30일 자리
  assert.equal(sheet.cell('D4'), 'O'); // 12월 1일(화)
  assert.equal(sheet.cell('H4'), 'O'); // 12월 5일(토) = 오늘
  assert.equal(sheet.cell('E4'), 'X'); // 12월 2일: 지났는데 안 함
  assert.equal(sheet.cell('I4'), ''); // 12월 6일은 아직 안 옴
  assert.equal(sheet.getRange('D4').getBackgrounds()[0][0], null);
  assert.equal(sheet.cell('B8'), 5);
  assert.deepEqual(sheet.getRange('B10:C10').getValues()[0], ['성경통독 & 감사일기', 'M']);

  gs.setCheck('2026-12-01', 'r1', false);
  assert.equal(tab('2026-12').cell('D4'), 'X'); // 체크를 풀면 지난 날이라 X
  assert.deepEqual(plain(gs.getState(['2026-12']).checks), { '2026-12-05': { r1: true } });
});

test('지났는데 체크 안 한 날은 X, 오늘과 미래는 빈칸 (루틴을 추가한 날과 상관없이)', () => {
  const { gs, tab } = load();
  gs.setCheck('2026-12-02', 'r1', true);
  const sheet = tab('2026-12');
  assert.deepEqual(sheet.getRange('C4:I4').getValues()[0], ['', 'X', 'O', 'X', 'X', '', '']);
  assert.deepEqual(sheet.getRange('C5:I5').getValues()[0], ['', '', '', '', '', '', '']);
});

test('시트에서 직접 적은 O(소문자, ○도)를 기록으로 읽는다', () => {
  const { gs, tab } = load();
  gs.setCheck('2026-12-05', 'r1', true);
  tab('2026-12').cell('F11', 'o'); // 성경통독 12월 3일(목)
  tab('2026-12').cell('G4', '○'); // 아침예배 12월 4일(금)
  tab('2026-12').cell('H4', ''); // 아침예배 12월 5일을 지움
  assert.deepEqual(plain(gs.getState(['2026-12']).checks), {
    '2026-12-03': { r2: true },
    '2026-12-04': { r1: true }
  });
});

test('루틴 이름을 바꿔도 기록이 남는다 (앱에서 / 시트의 루틴 탭에서)', () => {
  const { gs, tab } = load();
  gs.setCheck('2026-12-05', 'r2', true);
  const saved = plain(gs.saveRoutine({ id: 'r2', name: '성경통독', icon: 'book', color: '#bfe04a' }));
  assert.equal(saved.routines[1].name, '성경통독');
  assert.equal(tab('2026-12').cell('B10'), '성경통독');
  assert.deepEqual(plain(gs.getState(['2026-12']).checks), { '2026-12-05': { r2: true } });

  tab('루틴').cell('A3', '말씀 읽기'); // 시트에서 직접 이름을 바꿈 (달 탭은 아직 예전 이름)
  const state = plain(gs.getState(['2026-12']));
  assert.equal(state.routines[1].name, '말씀 읽기');
  assert.deepEqual(state.checks, { '2026-12-05': { r2: true } });
});

test('루틴 추가, 순서 바꾸기, 삭제가 루틴 탭과 달 탭에 반영된다', () => {
  const { gs, tab } = load();
  gs.setCheck('2026-12-05', 'r1', true);
  gs.setCheck('2026-12-05', 'r3', true);

  const added = plain(gs.saveRoutine({ id: 'rnew', name: '물 2L', icon: 'cup', color: '#7fc4e6' }));
  assert.equal(added.routines.length, 5);
  assert.equal(added.routines[4].added, '2026-12-05');
  assert.equal(tab('루틴').cell('B6'), '물컵');

  gs.moveRoutine('r3', -1);
  assert.deepEqual(plain(gs.getState([]).routines.map(r => r.id)), ['r1', 'r3', 'r2', 'r4', 'rnew']);
  assert.equal(tab('2026-12').cell('J10'), 'r3');

  // 끌어서 여러 칸을 한 번에 옮긴다. 범위를 넘으면 맨 위/맨 아래에서 멈춘다.
  gs.moveRoutine('rnew', -3);
  assert.deepEqual(plain(gs.getState([]).routines.map(r => r.id)), ['r1', 'rnew', 'r3', 'r2', 'r4']);
  gs.moveRoutine('rnew', 9);
  assert.deepEqual(plain(gs.getState([]).routines.map(r => r.id)), ['r1', 'r3', 'r2', 'r4', 'rnew']);
  assert.throws(() => gs.moveRoutine('r1', 1.5), /옮길 칸 수/);

  gs.deleteRoutine('r1');
  const state = plain(gs.getState(['2026-12']));
  assert.deepEqual(state.routines.map(r => r.id), ['r3', 'r2', 'r4', 'rnew']);
  assert.deepEqual(state.checks, { '2026-12-05': { r3: true } });
  assert.equal(tab('2026-12').cell('J3'), 'r3');
  assert.ok(!tab('2026-12').dump().includes('r1'));
});

test('잘못된 요청은 거절한다', () => {
  const { gs } = load();
  assert.throws(() => gs.setCheck('2026-12-07', 'r1', true), /아직 오지 않은 날/);
  assert.throws(() => gs.setCheck('2026-02-30', 'r1', true), /날짜가 이상해요/);
  assert.throws(() => gs.setCheck('2026-12-01', 'nope', true), /없는 루틴/);
  assert.throws(() => gs.setCheck('2026-12-01', 'r1', 'yes'), /체크 값/);
  assert.throws(() => gs.saveRoutine({ id: 'x1', name: '영어공부' }), /같은 이름/);
  assert.throws(() => gs.saveRoutine({ name: '   ' }), /이름을 적어/);
  // 하루 여유: 폰 시간대가 달라도 내일 날짜는 받는다.
  gs.setCheck('2026-12-06', 'r1', true);
});

test('새 달 탭은 루틴 탭 바로 뒤에 최근 달부터 놓인다', () => {
  const { gs, ss } = load({ bound: true, now: '2027-01-10T09:00:00+09:00' });
  gs.setCheck('2026-12-31', 'r1', true);
  gs.setCheck('2027-01-02', 'r1', true);
  gs.setCheck('2026-11-30', 'r1', true);
  assert.deepEqual(ss().names(), ['루틴', '2027-01', '2026-12', '2026-11', '시트1']);
});

test('달 계산은 화면의 월간 표와 같다 (월요일 시작)', () => {
  const { gs } = load();
  assert.deepEqual(plain(gs.monthInfo_('2026-12')), { year: 2026, month: 12, dim: 31, off: 1, weeks: 5 });
  assert.deepEqual(plain(gs.monthInfo_('2026-11')), { year: 2026, month: 11, dim: 30, off: 6, weeks: 6 });
  assert.deepEqual(plain(gs.monthInfo_('2026-02')), { year: 2026, month: 2, dim: 28, off: 6, weeks: 5 });
});

test('수식처럼 보이는 이름은 글자로 저장한다', () => {
  const { gs } = load();
  assert.equal(gs.safeCell_('=1+1'), "'=1+1");
  assert.equal(gs.safeCell_('운동'), '운동');
});

test('화면 HTML에 처음 상태가 들어가고, 스크립트가 문법 오류 없이 읽힌다', () => {
  const { gs } = load();
  gs.setCheck('2026-12-05', 'r1', true);
  const html = gs.doGet().html;
  assert.ok(html.includes('"2026-12-05":{"r1":true}'));
  assert.ok(!html.includes('${'));
  const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
  assert.equal(scripts.length, 1);
  assert.doesNotThrow(() => new vm.Script(scripts[0]));
});

test('이름에 </script>가 있어도 화면 스크립트가 끊기지 않는다', () => {
  const { gs } = load();
  gs.saveRoutine({ id: 'rx', name: '</script><b>', icon: 'star', color: '#f59ab2' });
  const html = gs.getHtmlContent();
  assert.equal(html.match(/<\/script>/g).length, 1);
});
