// Logic test for pass-deduct.gs together with booking-auto-confirm.gs in one mocked project
// (mocked Google services, not a live Apps Script run). Run: node test/pass.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

function makeEnv(today, bookingFile = 'booking-auto-confirm.gs') {
  const sheets = {};
  const mails = [];
  const triggers = [];
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: { sendEmail: (to, subject, body) => mails.push({ to, subject, body }) },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => ({
        forSpreadsheet: () => ({ onFormSubmit: () => ({ create: () => triggers.push({ getHandlerFunction: () => fn }) }) }),
        timeBased: () => ({ everyDays: () => ({ atHour: (h) => ({ create: () => triggers.push({ getHandlerFunction: () => fn, hour: h }) }) }) }),
      }),
    },
    Utilities: { formatDate: () => today },
    Session: { getScriptTimeZone: () => 'Asia/Seoul' },
    Date,
  };
  vm.createContext(ctx);
  // both files in one project, like Apps Script: a name clash would throw here
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/' + bookingFile), 'utf8'), ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/pass-deduct.gs'), 'utf8'), ctx);
  return { ctx, sheets, mails, triggers };
}

const answer = (o) => ({ namedValues: Object.fromEntries(Object.entries(o).map(([k, v]) => [k, [v]])) });
const base = { 이름: '김손님', 연락처: '010-1111-2222', 이메일: 'kim@example.com', '희망 날짜': '2026-12-05', '희망 시간': '14:00', 인원: '1' };
function addPass(env, row) {
  env.ctx.passSheet_(env.ctx.SpreadsheetApp.getActive());
  env.sheets['수강권'].appendRow(row);
}

let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('지난 확정 수업은 1회 차감, 손님 메일, 예약목록에 기록', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer(base));
  addPass(env, ['김손님', '01011112222', 'kim@example.com', 10, 3, 7, '2027-03-31', '']);
  env.mails.length = 0;
  assert.strictEqual(env.ctx.deductPasses(), 1);
  const p = env.sheets['수강권'].rows[1];
  assert.strictEqual(p[4], 4);
  assert.strictEqual(p[5], 6);
  assert.strictEqual(env.sheets['예약목록'].rows[0][8], '차감');
  assert.strictEqual(env.sheets['예약목록'].rows[1][8], '1회 차감(남은 6회)');
  assert.strictEqual(env.mails.length, 1);
  assert.strictEqual(env.mails[0].to, 'kim@example.com');
  assert.ok(env.mails[0].subject.includes('6회'));
});

test('두 번 돌려도 한 번만 차감', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer(base));
  addPass(env, ['김손님', '010-1111-2222', 'kim@example.com', 10, 0, 10, '', '']);
  env.ctx.deductPasses();
  assert.strictEqual(env.ctx.deductPasses(), 0);
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 9);
});

test('오늘·앞으로의 수업, 대기·취소는 차감하지 않음', () => {
  const env = makeEnv('2026-12-05');
  env.ctx.onFormSubmit(answer(base));                                        // 오늘 수업
  env.ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-01', 인원: '4' }));  // 지난 날짜 → 4명이면 정원 4 안이라 확정
  env.ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-01' }));           // 같은 시간 정원 초과 → 대기
  addPass(env, ['김손님', '01011112222', '', 10, 0, 10, '', '']);
  assert.strictEqual(env.ctx.deductPasses(), 1);                             // 12/1 확정 1건만
  const book = env.sheets['예약목록'].rows;
  assert.strictEqual(book[1][8], undefined);
  assert.strictEqual(book[3][7], '대기');
  assert.strictEqual(book[3][8], undefined);
});

test('남은 1회 → 마지막 회차 안내, 0회 → 사장님 재등록 알림', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer(base));
  addPass(env, ['김손님', '01011112222', 'kim@example.com', 10, 9, 1, '', '']);
  env.mails.length = 0;
  env.ctx.deductPasses();
  assert.ok(env.mails[0].body.includes('모두 사용'));
  assert.strictEqual(env.mails[1].to, 'owner@example.com');
  assert.ok(env.mails[1].body.includes('재등록'));
});

test('남은 횟수 부족·만료·수강권 없음은 차감 없이 기록하고 사장님에게 알림', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer(base));
  env.ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 연락처: '010-3333-4444' }));
  env.ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 연락처: '010-5555-6666' }));
  addPass(env, ['김손님', '01011112222', '', 10, 10, 0, '', '']);
  env.sheets['수강권'].appendRow(['이손님', '01033334444', '', 10, 2, 8, '2026-11-30', '']);
  env.mails.length = 0;
  assert.strictEqual(env.ctx.deductPasses(), 3);
  const book = env.sheets['예약목록'].rows;
  assert.strictEqual(book[1][8], '남은 횟수 부족(0회)');
  assert.strictEqual(book[2][8], '만료된 수강권');
  assert.strictEqual(book[3][8], '수강권 없음');
  assert.strictEqual(env.sheets['수강권'].rows[2][5], 8);
  assert.strictEqual(env.mails.filter((m) => m.to === 'owner@example.com').length, 2);
});

test('PER_PERSON이면 인원만큼 차감', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer({ ...base, 인원: '2' }));
  addPass(env, ['김손님', '01011112222', '', 10, 0, 10, '', '']);
  vm.runInContext('PASS_CONFIG.PER_PERSON = true', env.ctx);
  env.ctx.deductPasses();
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 8);
});

test('트리거: 매일 23시 하나만', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.setupPassTrigger();
  env.ctx.setupPassTrigger();
  const t = env.triggers.filter((x) => x.getHandlerFunction() === 'deductPasses');
  assert.strictEqual(t.length, 1);
  assert.strictEqual(t[0].hour, 23);
});

test('2편(캘린더) 버전과 함께: 일정ID 열은 그대로, 차감은 새 열에', () => {
  const env = makeEnv('2026-12-06', 'booking-with-calendar.gs');
  env.ctx.CalendarApp = { getDefaultCalendar: () => ({ createEvent: () => ({ getId: () => 'EVT1' }) }), getCalendarById: () => null };
  env.sheets['예약목록'] = require('./sheetmock').makeSheet();
  env.sheets['예약목록'].appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태', '일정ID']);
  env.sheets['예약목록'].appendRow([new Date(), '김손님', '010-1111-2222', '', '2026-12-05', '14:00', 1, '확정', 'EVT1']);
  addPass(env, ['김손님', '01011112222', '', 10, 0, 10, '', '']);
  assert.strictEqual(env.ctx.deductPasses(), 1);
  const rows = env.sheets['예약목록'].rows;
  assert.strictEqual(rows[0][9], '차감');
  assert.strictEqual(rows[1][8], 'EVT1');
  assert.strictEqual(rows[1][9], '1회 차감(남은 9회)');
  assert.strictEqual(env.ctx.deductPasses(), 0);
});

console.log(`${n} passed`);
