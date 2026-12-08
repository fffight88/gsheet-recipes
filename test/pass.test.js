// Logic test for pass-deduct.gs together with booking-auto-confirm.gs in one mocked project
// (mocked Google services, not a live Apps Script run). Run: node test/pass.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// 시계: 예약은 BOOKED(2026-12-01 09:00 서울)에 받고, deductPasses는 today 밤 11시(서울)에 돕니다.
// (지난 날짜 예약은 자동으로 확정하지 않고, 수업 날짜가 지난 뒤에 들어온 예약은 차감하지 않기 때문에 두 시각이 달라야 합니다.)
const BOOKED = '2026-12-01T00:00:00Z';
function makeEnv(today, bookingFile = 'booking-auto-confirm.gs', { quota = 100, fail = [] } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  let now = BOOKED;
  let left = quota;
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } static now() { return Date.parse(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: {
      sendEmail: (to, subject, body) => {
        if (fail.includes(to)) throw new Error('Invalid email: ' + to);
        if (left < 1) throw new Error('Service invoked too many times for one day: email.');
        left--; mails.push({ to, subject, body });
      },
      getRemainingDailyQuota: () => left,
    },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => ({
        forSpreadsheet: () => ({ onFormSubmit: () => ({ create: () => triggers.push({ getHandlerFunction: () => fn }) }) }),
        timeBased: () => ({ everyDays: () => ({ atHour: (h) => ({ create: () => triggers.push({ getHandlerFunction: () => fn, hour: h }) }) }) }),
      }),
    },
    Utilities: { formatDate: (d, tz) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz }).format(d) },   // 'yyyy-MM-dd'만 씀
    Session: { getScriptTimeZone: () => 'Asia/Seoul' },
    Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  // both files in one project, like Apps Script: a name clash would throw here
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/' + bookingFile), 'utf8'), ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/pass-deduct.gs'), 'utf8'), ctx);
  const deduct = ctx.deductPasses;
  ctx.deductPasses = () => { now = today + 'T14:00:00Z'; return deduct(); };   // today 밤 11시(서울)
  return { ctx, sheets, mails, triggers, setQuota: (n) => { left = n; }, setToday: (d) => { today = d; } };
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
  env.ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-01', 인원: '4' }));  // 받는 날(12/01) 당일 수업 → 4명이면 정원 4 안이라 확정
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
  env.sheets['예약목록'].appendRow([new Date(BOOKED), '김손님', '010-1111-2222', '', '2026-12-05', '14:00', 1, '확정', 'EVT1']);
  addPass(env, ['김손님', '01011112222', '', 10, 0, 10, '', '']);
  assert.strictEqual(env.ctx.deductPasses(), 1);
  const rows = env.sheets['예약목록'].rows;
  assert.strictEqual(rows[0][9], '차감');
  assert.strictEqual(rows[1][8], 'EVT1');
  assert.strictEqual(rows[1][9], '1회 차감(남은 9회)');
  assert.strictEqual(env.ctx.deductPasses(), 0);
});

// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test('보안 F3: 손님 메일이 실패해도(하루 한도 소진) 한 번만 차감하고, 표시가 먼저 남아 다음 날 밤에 또 차감하지 않음', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer(base));
  addPass(env, ['김손님', '010-1111-2222', 'kim@example.com', 10, 0, 10, '', '']);
  env.setQuota(0);
  assert.strictEqual(env.ctx.deductPasses(), 1);                       // 예전에는 여기서 오류로 끝나고 표시가 남지 않았음
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 9);
  assert.strictEqual(env.sheets['예약목록'].rows[1][8], '1회 차감(남은 9회), 메일은 보내지 못함');
  for (const day of ['2026-12-07', '2026-12-08']) { env.setToday(day); assert.strictEqual(env.ctx.deductPasses(), 0); }
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 9);
});

test('보안 F3: 수강권 탭의 메일 주소가 잘못돼도 그 줄에서 멈추지 않고 아래 예약까지 처리, 재등록 알림이 실패해도 표시는 남음', () => {
  const env = makeEnv('2026-12-06', 'booking-auto-confirm.gs', { fail: ['kim@@example'] });
  env.ctx.onFormSubmit(answer(base));
  env.ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 연락처: '010-3333-4444', '희망 시간': '16:00' }));
  env.ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 연락처: '010-5555-6666', '희망 시간': '10:00' }));
  addPass(env, ['김손님', '010-1111-2222', 'kim@@example', 10, 0, 10, '', '']);
  env.sheets['수강권'].appendRow(['이손님', '010-3333-4444', 'lee@example.com', 10, 0, 10, '', '']);
  env.sheets['수강권'].appendRow(['박손님', '010-5555-6666', '', 10, 2, 8, '2026-11-30', '']);   // 만료
  env.mails.length = 0;
  env.setQuota(1);                                                    // 이손님 메일 한 통만 나가고, 박손님 만료 알림은 실패
  assert.strictEqual(env.ctx.deductPasses(), 3);
  const book = env.sheets['예약목록'].rows;
  assert.strictEqual(JSON.stringify([book[1][8], book[2][8], book[3][8]]), JSON.stringify(['1회 차감(남은 9회), 메일은 보내지 못함', '1회 차감(남은 9회)', '만료된 수강권, 알림 메일은 보내지 못함']));
  assert.strictEqual(JSON.stringify(env.mails.map((m) => m.to)), JSON.stringify(['lee@example.com']));
  assert.strictEqual(env.ctx.deductPasses(), 0);
});

test("보안 F3: 수업 날짜가 지난 뒤에 들어온 예약과 날짜를 읽지 못한 줄은 차감하지 않고 '확인 필요'로 남기고, 접수 시각이 빈(손으로 적은) 줄은 차감", () => {
  const env = makeEnv('2026-12-07');
  const sh = (env.sheets['예약목록'] = makeSheet());
  sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']);
  sh.appendRow([new Date('2026-12-06T03:00:00Z'), '김손님', '010-1111-2222', '', "'2026-12-05", "'14:00", 1, '확정']);   // 12/05 수업을 12/06에 접수
  sh.appendRow([new Date('2026-12-05T13:00:00Z'), '김손님', '010-1111-2222', '', "'2026-12-05", "'23:00", 1, '확정']);   // 수업 당일(서울 22시) 접수
  sh.appendRow(['', '김손님', '010-1111-2222', '', "'2026-12-04", "'14:00", 1, '확정']);                                 // 사장님이 손으로 적은 줄
  sh.appendRow([new Date(BOOKED), '김손님', '010-1111-2222', '', "'12월 5일", "'14:00", 1, '확정']);                      // 읽지 못한 날짜
  addPass(env, ['김손님', '010-1111-2222', '', 10, 0, 10, '', '']);
  assert.strictEqual(env.ctx.deductPasses(), 4);
  const notes = sh.rows.slice(1).map((r) => r[8]);
  assert.ok(notes[0].startsWith('확인 필요(수업 날짜가 지난 뒤에 들어온 예약'), notes[0]);
  assert.strictEqual(notes[1], '1회 차감(남은 9회)');
  assert.strictEqual(notes[2], '1회 차감(남은 8회)');
  assert.ok(notes[3].startsWith('확인 필요(날짜를 읽지 못함'), notes[3]);
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 8);
  assert.strictEqual(env.ctx.deductPasses(), 0);                       // 확인 필요로 남긴 줄을 다시 건드리지 않음
});

test("보안 F3·F4: 폼으로 넣은 지난 날짜 예약은 '확인 필요'라 차감 대상이 아님", () => {
  const env = makeEnv('2026-12-06');
  assert.strictEqual(env.ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-11-28' })), '확인 필요');
  addPass(env, ['김손님', '010-1111-2222', '', 10, 0, 10, '', '']);
  assert.strictEqual(env.ctx.deductPasses(), 0);
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 10);
});

test("DEDUCT_STATUS: 기본은 '확정'(예전과 같음), '출석'으로 바꾸면 사장님이 '출석'으로 고친 줄만 차감", () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer(base));
  env.ctx.onFormSubmit(answer({ ...base, '희망 시간': '16:00' }));
  addPass(env, ['김손님', '010-1111-2222', '', 10, 0, 10, '', '']);
  vm.runInContext("PASS_CONFIG.DEDUCT_STATUS = '출석'", env.ctx);
  assert.strictEqual(env.ctx.deductPasses(), 0);
  env.sheets['예약목록'].rows[2][7] = '출석';
  assert.strictEqual(env.ctx.deductPasses(), 1);
  assert.strictEqual(env.sheets['수강권'].rows[1][5], 9);
  assert.strictEqual(env.sheets['예약목록'].rows[1][8], undefined);
});

test('연락처 짝 맞추기: 숫자만 적어 시트에서 앞자리 0이 사라진 쪽(1011112222)과 글자로 남은 쪽(010-1111-2222, 01011112222)을 같은 사람으로 봄', () => {
  const env = makeEnv('2026-12-06');
  env.ctx.onFormSubmit(answer({ ...base, 연락처: '01011112222' }));     // 예약목록에는 글자 '01011112222'
  assert.strictEqual(env.sheets['예약목록'].rows[1][2], '01011112222');
  addPass(env, ['김손님', '01011112222', '', 10, 0, 10, '', '']);       // 사장님이 숫자만 적으면 시트가 1011112222로 바꿈
  assert.strictEqual(env.sheets['수강권'].rows[1][1], 1011112222);
  assert.strictEqual(env.ctx.deductPasses(), 1);
  assert.strictEqual(env.sheets['예약목록'].rows[1][8], '1회 차감(남은 9회)');
});

console.log(`${n} passed`);
