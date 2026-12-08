// Logic test for booking-with-calendar.gs with mocked Google services (not a live Apps Script run).
// Run: node test/calendar.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// 시계는 2026-12-01 09:00(서울)에 멈춰 둡니다(지난 날짜 예약은 자동으로 확정하지 않습니다). quota: 오늘 더 보낼 수 있는 받는 사람 수.
function makeEnv({ now = '2026-12-01T00:00:00Z', quota = 100 } = {}) {
  const sheets = {};
  const mails = [];
  const events = new Map();
  let seq = 0;
  let left = quota;
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } static now() { return Date.parse(now); } }
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  const cal = {
    createEvent: (title, start, end, opts) => {
      const id = 'ev' + ++seq;
      events.set(id, { title, start, end, opts, deleteEvent: () => events.delete(id) });
      return { getId: () => id };
    },
    getEventById: (id) => events.get(id) || null,
  };
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: {
      sendEmail: (to, subject, body) => { const count = String(to).split(',').length; if (count > left) throw new Error('Service invoked too many times for one day: email.'); left -= count; mails.push({ to, subject, body }); },
      getRemainingDailyQuota: () => left,
    },
    CalendarApp: { getDefaultCalendar: () => cal, getCalendarById: () => cal },
    ScriptApp: { getProjectTriggers: () => [], deleteTrigger: () => {}, newTrigger: () => ({ forSpreadsheet: () => ({ onFormSubmit: () => ({ create: () => {} }) }) }) },
    Date: FakeDate,
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/booking-with-calendar.gs'), 'utf8'), ctx);
  return { ctx, sheets, mails, events };
}

const answer = (o) => ({ namedValues: Object.fromEntries(Object.entries(o).map(([k, v]) => [k, [v]])) });
const base = { 이름: '김손님', 연락처: '010-0000-0000', 이메일: 'guest@example.com', '희망 날짜': '2026-12-05', '희망 시간': '14:00', 인원: '2' };

let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('확정 예약은 캘린더에 2시간 일정 생성, 시트에 일정ID 기록', () => {
  const { ctx, sheets, events } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer(base)), '확정');
  assert.strictEqual(events.size, 1);
  const ev = [...events.values()][0];
  assert.strictEqual(ev.title, '김손님 2명');
  assert.strictEqual(ev.start.getFullYear(), 2026);
  assert.strictEqual(ev.start.getMonth(), 11);
  assert.strictEqual(ev.start.getDate(), 5);
  assert.strictEqual(ev.start.getHours(), 14);
  assert.strictEqual((ev.end - ev.start) / 60000, 120);
  assert.strictEqual(sheets['예약목록'].rows[1][8], 'ev1');
});

test('대기 예약은 일정을 만들지 않음', () => {
  const { ctx, events } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '4' }));
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '1' })), '대기');
  assert.strictEqual(events.size, 1);
});

test('날짜·시간 여러 표기 읽기', () => {
  const { ctx } = makeEnv();
  const cases = [
    ['2026. 12. 5', '오후 2:00', 14, 0],
    ['2026/12/05', '14시', 14, 0],
    ['2026-12-05', '오전 9:30', 9, 30],
    ['2026-12-05', '오후 12:00', 12, 0],
    ['2026-12-05', '오전 12:00', 0, 0],
  ];
  for (const [d, t, h, m] of cases) {
    const dt = ctx.parseDateTime_(d, t);
    assert.ok(dt, `${d} ${t}`);
    assert.strictEqual(dt.getDate(), 5);
    assert.strictEqual(dt.getHours(), h, `${t}`);
    assert.strictEqual(dt.getMinutes(), m, `${t}`);
  }
  assert.strictEqual(ctx.parseDateTime_('다음주', '14:00'), null);
});

test("날짜를 못 읽으면 일정 없이 예약만 기록 (2026-12-08부터는 '확인 필요'로 적음)", () => {
  const { ctx, sheets, events } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '다음주 토요일' })), '확인 필요');
  assert.strictEqual(events.size, 0);
  assert.strictEqual(sheets['예약목록'].rows[1][8], '');
});

test('syncCalendar: 취소로 바꾼 예약의 일정 삭제, 확정인데 일정 없으면 생성', () => {
  const { ctx, sheets, events } = makeEnv();
  ctx.onFormSubmit(answer(base));                                   // ev1
  ctx.onFormSubmit(answer({ ...base, '희망 시간': '16:00' }));       // ev2
  const rows = sheets['예약목록'].rows;
  rows[1][7] = '취소';                                              // 사장님이 손으로 취소
  rows.push([new Date(), '박손님', '010', '', '2026-12-06', '10:00', 1, '확정', '']); // 손으로 추가
  const r = ctx.syncCalendar();
  assert.strictEqual(r.created, 1);
  assert.strictEqual(r.removed, 1);
  assert.ok(!events.has('ev1'));
  assert.ok(events.has('ev2'));
  assert.strictEqual(rows[1][8], '');
  assert.strictEqual(rows[3][8], 'ev3');
});

test('syncCalendar를 두 번 돌려도 일정이 늘지 않음', () => {
  const { ctx, events } = makeEnv();
  ctx.onFormSubmit(answer(base));
  ctx.syncCalendar(); ctx.syncCalendar();
  assert.strictEqual(events.size, 1);
});

test('취소된 인원은 정원 계산에서 빠짐', () => {
  const { ctx, sheets } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '4' }));
  sheets['예약목록'].rows[1][7] = '취소';
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '4' })), '확정');
});

test('실제 시트처럼 날짜·시간이 변환돼도 syncCalendar가 제 시각에 일정 생성 (2026-11-26 실계정 버그 재현)', () => {
  const { ctx, sheets, events } = makeEnv();
  const sh = (sheets['예약목록'] = makeSheet());           // 고치기 전 코드로 쌓인 시트: 서식 없음
  sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태', '일정ID']);
  sh.appendRow([new Date(), '김하늘', '010', 'a@x.com', '2026. 12. 5', '14:00', 2, '확정', '']);
  assert.ok(sh.rows[1][4] instanceof Date);
  const r = ctx.syncCalendar();
  assert.strictEqual(r.created, 1);
  const ev = [...events.values()][0];
  assert.strictEqual(ev.start.getFullYear(), 2026); assert.strictEqual(ev.start.getMonth(), 11);
  assert.strictEqual(ev.start.getDate(), 5); assert.strictEqual(ev.start.getHours(), 14); assert.strictEqual(ev.start.getMinutes(), 0);
});

test('변환된 기존 줄이 있어도 정원 계산 (2+3 > 4 → 대기)', () => {
  const { ctx, sheets } = makeEnv();
  const sh = (sheets['예약목록'] = makeSheet());
  sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태', '일정ID']);
  sh.appendRow([new Date(), '김하늘', '010', 'a@x.com', '2026. 12. 5', '14:00', 2, '확정', 'evX']);
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026. 12. 5', 인원: '3' })), '대기');
});

test("인원을 읽지 못한 예약은 '확인 필요'로 적고 일정을 만들지 않음(syncCalendar를 돌려도 만들거나 지우지 않음), 손님 메일 없이 사장님에게만 알림", () => {
  const { ctx, sheets, mails, events } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '2~3명' })), '확인 필요');
  assert.strictEqual(JSON.stringify(sheets['예약목록'].rows[1].slice(1)), JSON.stringify(['김손님', '010-0000-0000', 'guest@example.com', '2026-12-05', '14:00', '2~3명', '확인 필요', '']));
  assert.strictEqual(events.size, 0);
  assert.strictEqual(JSON.stringify(ctx.syncCalendar()), JSON.stringify({ created: 0, removed: 0 }));
  assert.strictEqual(events.size, 0);
  assert.strictEqual(JSON.stringify(mails.map((m) => [m.to, m.subject])), JSON.stringify([['owner@example.com', '[새 예약·확인 필요] 2026-12-05 14:00 김손님']]));
  assert.ok(mails[0].body.includes("인원 칸을 읽지 못한 예약: '2~3명'"));
});

test("'확인 필요' 줄은 정원 계산에 넣지 않고, 사장님이 숫자와 '확정'으로 고치면 syncCalendar가 일정을 만듦", () => {
  const { ctx, sheets, events } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '두 명' }));                          // 확인 필요 (예전에는 1명으로 확정되고 일정까지 생김)
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 인원: '4' })), '확정'); // 0 + 4 <= 4
  assert.strictEqual(events.size, 1);
  const rows = sheets['예약목록'].rows;
  rows[2][7] = '취소'; rows[1][6] = 2; rows[1][7] = '확정';                    // 이손님 취소, 김손님은 2명 확정으로 고침
  assert.strictEqual(JSON.stringify(ctx.syncCalendar()), JSON.stringify({ created: 1, removed: 1 }));
  assert.strictEqual([...events.values()][0].title, '김손님 2명');
});

test("확정 줄의 인원 칸이 '3명'이면 3명으로 세고 일정 제목도 '3명', 끝내 읽지 못하는 칸은 'NaN명' 대신 '?명' (독립 검토 재현)", () => {
  const { ctx, sheets, mails, events } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '2~3명' }));                                        // 확인 필요 (시트 2번째 줄)
  const rows = sheets['예약목록'].rows;
  rows[1][6] = '3명'; rows[1][7] = '확정';                                                    // 사장님이 손으로 고침
  rows.push([new Date(), '최손님', '010', '', '2026-12-06', '10:00', '어른 2 아이 1', '확정', '']); // 손으로 추가한 줄
  assert.strictEqual(JSON.stringify(ctx.syncCalendar()), JSON.stringify({ created: 2, removed: 0 }));
  assert.strictEqual(JSON.stringify([...events.values()].map((e) => e.title)), JSON.stringify(['김손님 3명', '최손님 ?명']));
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 인원: '1' })), '확정'); // 3 + 1 <= 4 (예전에는 NaN이라 대기)
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 인원: '1' })), '대기'); // 4 + 1 > 4
  assert.ok(!mails.some((m) => /NaN/.test(m.subject + m.body)));
});

test("확정 줄의 인원 칸을 끝내 읽지 못한 시간의 새 예약은 대기로 받고 일정을 만들지 않으며, 사장님 알림에 어느 줄인지 적음", () => {
  const { ctx, sheets, mails, events } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '2~3명' }));                                        // 확인 필요 (시트 2번째 줄)
  sheets['예약목록'].rows[1][7] = '확정';                                                      // 인원 칸은 그대로 두고 상태만 확정으로
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 인원: '1' })), '대기');
  assert.strictEqual(events.size, 0);
  const body = mails[mails.length - 1].body;
  assert.ok(body.endsWith("상태: 대기\n확정 줄의 인원 칸을 읽지 못함: 2번째 줄 '2~3명'\n그 줄의 인원을 알 수 없어 이 예약은 대기로 받았어요. 인원 칸을 숫자로 고쳐 주세요."), body);
  assert.ok(!mails.some((m) => /NaN/.test(m.subject + m.body)));
});

// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test("보안 F1: 이름·연락처·이메일이 '='로 시작해도 수식이 되지 않고 앞자리 0이 남음(확정 줄, 확인 필요 줄 모두)", () => {
  const { ctx, sheets } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 이름: '=TEXTJOIN(",",1,C2:D50)', 연락처: '01012345678', 이메일: 'a@example.org' }));
  ctx.onFormSubmit(answer({ ...base, 이름: '=1+1', 연락처: '=2+2', 인원: '두 명' }));
  const rows = sheets['예약목록'].rows;
  assert.ok(!rows.some((r) => r.some((c) => c && typeof c === 'object' && c.formula)));
  assert.strictEqual(JSON.stringify([rows[1][1], rows[1][2], rows[2][1], rows[2][2]]), JSON.stringify(['=TEXTJOIN(",",1,C2:D50)', '01012345678', '=1+1', '=2+2']));
  assert.strictEqual(rows[1][8], 'ev1');                               // 일정ID 열은 그대로
});

test("보안 F2·F4: 주소가 여러 개인 메일 칸, 지난 날짜, 달력에 없는 날짜, 25시는 '확인 필요'로 적고 일정을 만들지 않으며 사장님에게만 알림", () => {
  for (const o of [{ 이메일: 'a@example.org,b@example.org' }, { '희망 날짜': '2026-11-30' }, { '희망 날짜': '2026-13-45' }, { '희망 시간': '25:99' }, { '희망 날짜': '9999-12-31' }]) {
    const { ctx, sheets, mails, events } = makeEnv();
    assert.strictEqual(ctx.onFormSubmit(answer({ ...base, ...o })), '확인 필요', JSON.stringify(o));
    assert.strictEqual(events.size, 0);
    assert.strictEqual(sheets['예약목록'].rows[1].length, 9);
    assert.strictEqual(JSON.stringify(mails.map((m) => m.to)), JSON.stringify(['owner@example.com']));
    assert.ok(mails[0].body.includes('자동으로 확정하지 않은 까닭: '), mails[0].body);
  }
});

test('보안 F2: 한도가 한 통 남으면 일정은 만들고 사장님 알림만 보내며, 상태 칸(8열)에 메모를 남김', () => {
  const { ctx, sheets, mails, events } = makeEnv({ quota: 1 });
  assert.strictEqual(ctx.onFormSubmit(answer(base)), '확정');
  assert.strictEqual(events.size, 1);
  assert.strictEqual(JSON.stringify(mails.map((m) => m.to)), JSON.stringify(['owner@example.com']));
  assert.ok(mails[0].body.endsWith('상태: 확정\n손님 메일: 오늘 보낼 수 있는 메일 수가 모자라 보내지 못함'), mails[0].body);
  assert.ok(sheets['예약목록'].notes['2,8'].startsWith('손님 메일을 보내지 못했어요'));
});

test('보안 F5: 확정 줄을 복사해 붙인 줄(같은 일정ID)은 자기 일정을 새로 받고, 그 줄을 취소해도 원래 예약의 일정은 지워지지 않음', () => {
  const { ctx, sheets, events } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 이름: '원래손님' }));             // ev1
  const rows = sheets['예약목록'].rows;
  const copy = rows[1].slice(); copy[1] = '복사손님'; copy[4] = '2026-12-06'; rows.push(copy);   // 사장님이 줄을 복사해 이름·날짜만 고침
  assert.strictEqual(JSON.stringify(ctx.syncCalendar()), JSON.stringify({ created: 1, removed: 0 }));
  assert.strictEqual(rows[1][8], 'ev1');
  assert.strictEqual(rows[2][8], 'ev2');
  assert.strictEqual(events.get('ev2').title, '복사손님 2명');
  rows[2][7] = '취소';
  assert.strictEqual(JSON.stringify(ctx.syncCalendar()), JSON.stringify({ created: 0, removed: 1 }));
  assert.ok(events.has('ev1') && !events.has('ev2'));
  // 일정을 받기 전에 바로 취소한 복사 줄: 남의 일정은 그대로 두고 칸만 비움
  const copy2 = rows[1].slice(); copy2[1] = '또복사'; copy2[7] = '취소'; rows.push(copy2);
  assert.strictEqual(JSON.stringify(ctx.syncCalendar()), JSON.stringify({ created: 0, removed: 0 }));
  assert.ok(events.has('ev1'));
  assert.strictEqual(rows[3][8], '');
  assert.strictEqual(rows[1][8], 'ev1');
});

console.log(`${n} passed`);
