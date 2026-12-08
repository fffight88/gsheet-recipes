// Logic test for booking-waitlist.gs with mocked Google services (not a live Apps Script run).
// Run: node test/waitlist.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// now = 2026-12-10 10:00 KST
function makeEnv({ now = '2026-12-10T01:00:00Z', quota = 100, fail = [], also = [], patch = (c) => c, noSheet = false } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  const lock = { waits: 0, releases: 0, held: false };
  let flushes = 0;
  let left = quota;
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss, flush: () => { assert.ok(lock.held, 'flush before the lock is released'); flushes++; } },
    MailApp: {
      sendEmail: (to, subject, body) => { if (fail.includes(to)) throw new Error('Invalid email'); assert.ok(left > 0, 'mail sent with no quota left'); left--; mails.push({ to, subject, body }); },
      getRemainingDailyQuota: () => left,
    },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'installer@example.com' }) },
    LockService: { getScriptLock: () => ({
      waitLock: (ms) => { assert.ok(ms > 0); assert.ok(!lock.held, 'lock taken twice'); lock.held = true; lock.waits++; },
      releaseLock: () => { lock.held = false; lock.releases++; },
    }) },
    Utilities: { formatDate: (d, tz) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz }).format(d) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => {
        const t = { fn, getHandlerFunction: () => fn };
        const b = {
          forSpreadsheet: (s) => { t.ss = s; return b; }, onEdit: () => { t.type = 'edit'; return b; }, onFormSubmit: () => { t.type = 'form'; return b; },
          timeBased: () => b, everyDays: () => b, atHour: () => b, inTimezone: () => b, create: () => triggers.push(t),
        };
        return b;
      },
    },
    CalendarApp: {}, Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  for (const f of also) vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/' + f), 'utf8'), ctx);
  vm.runInContext(patch(fs.readFileSync(path.join(__dirname, '../_includes/code/booking-waitlist.gs'), 'utf8')), ctx);
  let sh = null;
  if (!noSheet) {
    sh = sheets['예약목록'] = makeSheet();
    sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']);
  }
  // 1편처럼 날짜·시간을 글자로 적습니다(앞의 '). date/time을 직접 주면 그 값 그대로 넣습니다.
  const add = (name, people, status, o = {}) => sheets['예약목록'].appendRow(['접수', name, o.phone || '010-1111-2222',
    o.email === undefined ? `${name}@example.com` : o.email, o.date || "'2026-12-20", o.time || "'14:00", people, status]);
  const status = () => sheets['예약목록'].rows.slice(1).map((r) => r[7]);
  return { ctx, ss, sheets, sh, mails, triggers, lock, add, status, flushes: () => flushes, left: () => left };
}
const editOn = (name) => ({ range: { getSheet: () => ({ getName: () => name }) } });
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b));
let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('취소로 자리가 나면 대기 1순위를 확정으로 올리고 손님 메일과 사장님 알림을 보냄', () => {
  const e = makeEnv();
  e.add('가', 2, '취소'); e.add('나', 2, '확정'); e.add('다', 2, '대기'); e.add('라', 2, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false });
  same(e.status(), ['취소', '확정', '확정', '대기']);
  assert.strictEqual(e.mails.length, 2);
  assert.strictEqual(e.mails[0].to, '다@example.com');
  assert.strictEqual(e.mails[0].subject, '[○○공방] 자리가 나서 예약이 확정됐어요');
  assert.ok(e.mails[0].body.includes('다님, ○○공방입니다.') && e.mails[0].body.includes('날짜: 2026-12-20\n시간: 14:00\n인원: 2명'));
  assert.strictEqual(e.mails[1].to, 'installer@example.com');
  assert.strictEqual(e.mails[1].subject, '[○○공방] 대기 → 확정 1건');
  assert.ok(e.mails[1].body.includes('- 2026-12-20 14:00 다님 2명 (010-1111-2222): 확정 메일 보냄'));
});
test('자리가 없으면 아무것도 바꾸지 않고 메일도 없음', () => {
  const e = makeEnv();
  e.add('가', 2, '확정'); e.add('나', 2, '확정'); e.add('다', 1, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 0, stopped: false });
  same(e.status(), ['확정', '확정', '대기']); assert.strictEqual(e.mails.length, 0);
});
test('인원이 안 맞는 앞 순번은 건너뛰고 들어갈 수 있는 뒤 순번을 올림', () => {
  const e = makeEnv();
  e.add('가', 2, '확정'); e.add('나', 2, '취소'); e.add('셋', 3, '대기'); e.add('둘', 2, '대기');
  e.ctx.promoteWaitlist();
  same(e.status(), ['확정', '취소', '대기', '확정']);
});
test('KEEP_ORDER가 true면 앞 순번이 못 들어갈 때 뒤 순번도 올리지 않음', () => {
  const e = makeEnv({ patch: (c) => c.replace('KEEP_ORDER: false', 'KEEP_ORDER: true') });
  e.add('가', 2, '확정'); e.add('나', 2, '취소'); e.add('셋', 3, '대기'); e.add('둘', 2, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 0, stopped: false });
  same(e.status(), ['확정', '취소', '대기', '대기']);
});
test('4명이 한꺼번에 취소되면 접수 순서대로 정원까지 여러 명을 올리고 알림은 한 통', () => {
  const e = makeEnv();
  e.add('가', 4, '취소'); e.add('나', 2, '대기'); e.add('다', '2명', '대기'); e.add('라', 1, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 2, stopped: false });
  same(e.status(), ['취소', '확정', '확정', '대기']);
  same(e.mails.map((m) => m.to), ['나@example.com', '다@example.com', 'installer@example.com']);
  assert.strictEqual(e.mails[2].subject, '[○○공방] 대기 → 확정 2건');
});
test('다른 날짜·다른 시간의 확정 인원은 섞지 않음', () => {
  const e = makeEnv();
  e.add('가', 4, '확정'); e.add('나', 1, '대기');                                   // 12/20 14:00 꽉 참
  e.add('다', 2, '확정', { time: "'16:00" }); e.add('라', 4, '취소', { date: "'2026-12-21" }); e.add('마', 3, '대기', { date: "'2026-12-21" });
  e.add('바', 2, '대기', { time: "'16:00" });                                        // 12/20 16:00은 2명 남음
  e.ctx.promoteWaitlist();
  same(e.status(), ['확정', '대기', '확정', '취소', '확정', '확정']);
});
test('지난 날짜의 대기는 올리지 않고, 오늘 날짜는 올림', () => {
  const e = makeEnv();
  e.add('어제', 1, '대기', { date: "'2026-12-09" }); e.add('오늘', 1, '대기', { date: "'2026-12-10" }); e.add('미정', 1, '대기', { date: "'미정" });
  e.ctx.promoteWaitlist();
  same(e.status(), ['대기', '확정', '대기']);
});
test('시트가 날짜·시간을 값으로 바꿔 저장한 줄("2026. 12. 20", "14:00")도 같은 회차로 셈', () => {
  const e = makeEnv();
  e.add('가', 3, '확정', { date: '2026-12-20', time: '14:00' });   // 날짜 값으로 저장 → 화면에는 '2026. 12. 20'
  e.add('나', 2, '대기'); e.add('다', 1, '대기', { date: '2026. 12. 20', time: "'오후 2:00" });
  assert.ok(e.sh.rows[1][4] instanceof Date);
  e.ctx.promoteWaitlist();
  same(e.status(), ['확정', '대기', '확정']);
});
test('메일 주소가 없는 대기 손님도 올리고, 사장님 알림에 직접 연락하라고 적음', () => {
  const e = makeEnv();
  e.add('가', 1, '대기', { email: '', phone: '010-9999-0000' });
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false });
  same(e.status(), ['확정']);
  assert.strictEqual(e.mails.length, 1);
  assert.ok(e.mails[0].body.includes('가님 1명 (010-9999-0000): 메일 주소가 없어요. 직접 연락해 주세요'));
});
test('손님 메일이 실패해도 확정은 유지하고 사장님 알림에 적음', () => {
  const e = makeEnv({ fail: ['가@example.com'] });
  e.add('가', 1, '대기');
  e.ctx.promoteWaitlist();
  same(e.status(), ['확정']);
  assert.strictEqual(e.mails.length, 1);
  assert.ok(e.mails[0].body.includes('확정 메일을 보내지 못했어요(메일 주소 확인). 직접 연락해 주세요'));
});
test('메일 한도가 1통뿐이면 올리지 않고(알리지 못할 확정은 만들지 않음) 사장님에게 알림', () => {
  const e = makeEnv({ quota: 1 });
  e.add('가', 1, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 0, stopped: true });
  same(e.status(), ['대기']);
  assert.strictEqual(e.mails.length, 1);
  assert.strictEqual(e.mails[0].to, 'installer@example.com');
  assert.ok(e.mails[0].body.includes('내일 promoteWaitlist를 실행해 주세요'));
});
test('메일 한도가 2통이면 한 명만 올리고(손님 1 + 사장님 1) 나머지는 대기로 남김, 한도 0이면 아무것도 안 함', () => {
  const e = makeEnv({ quota: 2 });
  e.add('가', 1, '대기'); e.add('나', 1, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: true });
  same(e.status(), ['확정', '대기']);
  same(e.mails.map((m) => m.to), ['가@example.com', 'installer@example.com']);
  assert.ok(e.mails[1].body.includes('가님 1명') && e.mails[1].body.includes('올리지 않은 대기 손님이 있어요'));
  assert.strictEqual(e.left(), 0);
  const z = makeEnv({ quota: 0 }); z.add('가', 1, '대기');
  same(z.ctx.promoteWaitlist(), { promoted: 0, stopped: true });
  same(z.status(), ['대기']); assert.strictEqual(z.mails.length, 0);
});
test('두 번 실행해도 다시 올리거나 메일을 또 보내지 않음', () => {
  const e = makeEnv();
  e.add('가', 3, '확정'); e.add('나', 1, '대기'); e.add('다', 1, '대기');
  e.ctx.promoteWaitlist();
  same(e.ctx.promoteWaitlist(), { promoted: 0, stopped: false });
  same(e.status(), ['확정', '확정', '대기']); assert.strictEqual(e.mails.length, 2);
});
test('onWaitlistEdit: 예약목록을 고쳤을 때만 돌고, 다른 탭을 고치면 넘어감', () => {
  const e = makeEnv();
  e.add('가', 1, '대기');
  assert.strictEqual(e.ctx.onWaitlistEdit(editOn('메모')), null);
  same(e.status(), ['대기']); assert.strictEqual(e.lock.waits, 0);
  same(e.ctx.onWaitlistEdit(editOn('예약목록')), { promoted: 1, stopped: false });
  same(e.status(), ['확정']);
});
test('잠금을 잡고 끝나면 풀고, 중간에 멈춰도 풂', () => {
  const e = makeEnv(); e.add('가', 1, '대기');
  e.ctx.promoteWaitlist();
  same([e.lock.waits, e.lock.releases, e.lock.held, e.flushes()], [1, 1, false, 1]);
  const x = makeEnv({ noSheet: true });
  assert.throws(() => x.ctx.promoteWaitlist(), /'예약목록' 탭이 없어요/);
  same([x.lock.waits, x.lock.releases, x.lock.held], [1, 1, false]);
});
test('OWNER_EMAIL을 적으면 그 주소로 알림', () => {
  const e = makeEnv({ patch: (c) => c.replace("OWNER_EMAIL: ''", "OWNER_EMAIL: 'boss@example.com'") });
  e.add('가', 1, '대기'); e.ctx.promoteWaitlist();
  assert.strictEqual(e.mails[1].to, 'boss@example.com');
});
test('setupWaitlistTrigger: 여러 번 눌러도 이 시트의 수정 트리거 하나', () => {
  const e = makeEnv();
  e.ctx.setupWaitlistTrigger(); e.ctx.setupWaitlistTrigger();
  assert.strictEqual(e.triggers.length, 1);
  same([e.triggers[0].fn, e.triggers[0].type], ['onWaitlistEdit', 'edit']);
  assert.strictEqual(e.triggers[0].ss, e.ss);
});
test('1편 코드와 함께: 폼으로 찬 회차에서 취소가 나면 대기가 올라가고, 그 뒤 새 신청은 다시 대기', () => {
  const e = makeEnv({ also: ['booking-auto-confirm.gs'], noSheet: true });
  const answer = (o) => ({ namedValues: Object.fromEntries(Object.entries(o).map(([k, v]) => [k, [v]])) });
  const base = { 이름: '김손님', 연락처: '010-0000-0000', 이메일: 'kim@example.com', '희망 날짜': '2026-12-20', '희망 시간': '14:00', 인원: '2' };
  assert.strictEqual(e.ctx.onFormSubmit(answer(base)), '확정');
  assert.strictEqual(e.ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 이메일: 'lee@example.com' })), '확정');
  assert.strictEqual(e.ctx.onFormSubmit(answer({ ...base, 이름: '박대기', 이메일: 'park@example.com' })), '대기');
  e.ctx.setupTrigger(); e.ctx.setupWaitlistTrigger();
  same(e.triggers.map((t) => [t.fn, t.type]), [['onFormSubmit', 'form'], ['onWaitlistEdit', 'edit']]);   // 서로 지우지 않음
  const before = e.mails.length;
  e.sheets['예약목록'].getRange(2, 8).setValue('취소');                // 사장님이 김손님 줄을 취소로 바꿈
  same(e.ctx.onWaitlistEdit(editOn('예약목록')), { promoted: 1, stopped: false });
  same(e.status(), ['취소', '확정', '확정']);
  same(e.mails.slice(before).map((m) => m.to), ['park@example.com', 'installer@example.com']);
  assert.strictEqual(e.ctx.onFormSubmit(answer({ ...base, 이름: '최손님', 인원: '1' })), '대기');   // 1편이 센 확정 인원도 4명
});
test('다른 레시피 코드와 함수·상수 이름이 겹치지 않음(캘린더·알림·수강권·월별 현황과 같이 넣어도 실행됨)', () => {
  const e = makeEnv({ also: ['booking-with-calendar.gs', 'pass-deduct.gs', 'booking-reminder.gs', 'booking-monthly-status.gs'] });
  e.add('가', 1, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false });
  const dir = path.join(__dirname, '../_includes/code');
  const names = (f) => [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|const)\s+([A-Za-z_]+)/gm)].map((m) => m[1]);
  const mine = new Set(names('booking-waitlist.gs'));
  for (const f of fs.readdirSync(dir).filter((f) => f !== 'booking-waitlist.gs')) for (const x of names(f)) assert.ok(!mine.has(x), `${x} also in ${f}`);
});

test("waitlistPeople_: 1편과 같은 기준(정수나 '정수 + 명·인·분·사람'만, 빈칸은 1, 읽지 못하면 null)", () => {
  const f = makeEnv().ctx.waitlistPeople_;
  const cases = [['2', 2], ['3명', 3], ['3 명', 3], ['4인', 4], ['2분', 2], ['2사람', 2], ['', 1], [' ', 1],
    ['2~3명', null], ['1.5', null], ['품절(12/9 입고)', null], ['두 명', null], ['어른 2 아이 1', null], ['0', null], ['２', null], ['2명 3명', null], ['3시', null]];
  same(cases.map(([v]) => f(v)), cases.map(([, want]) => want));
});
test("1편이 '확인 필요'로 적은 줄은 올리지도 않고 확정 인원으로 세지도 않음", () => {
  const e = makeEnv();
  e.add('가', 2, '확정'); e.add('나', '2~3명', '확인 필요'); e.add('다', 2, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false });
  same(e.status(), ['확정', '확인 필요', '확정']);
  assert.ok(!e.mails.some((m) => m.to === '나@example.com'));
});
test("인원 칸을 읽지 못한 대기 줄은 올리지 않고 다음 순번을 보며, 사장님 알림에 어느 줄인지 적음", () => {
  const e = makeEnv();
  e.add('가', 2, '확정'); e.add('나', '두 명', '대기'); e.add('다', 2, '대기');   // 예전에는 나를 1명으로 올림
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false, unread: 1 });
  same(e.status(), ['확정', '대기', '확정']);
  same(e.mails.map((m) => m.to), ['다@example.com', 'installer@example.com']);
  assert.ok(e.mails[1].body.endsWith("\n\n인원 칸을 숫자로 읽지 못한 줄이 있어요. 그 줄은 올리지 않았고, 확정 줄을 읽지 못한 회차는 자리를 셀 수 없어 아무도 올리지 않았어요. 인원 칸을 숫자로 고쳐 주세요.\n- 시트 3번째 줄 나님 (대기): '두 명'"), e.mails[1].body);
});
test("확정 줄의 인원 칸을 읽지 못한 회차는 아무도 올리지 않음(자리를 셀 수 없음), 다른 회차는 그대로 올림", () => {
  const e = makeEnv();
  e.add('가', '두 명', '확정'); e.add('나', 3, '대기');                          // 예전에는 가를 1명으로 세어 나를 올림(실제로는 2 + 3 > 4)
  e.add('라', 4, '취소', { time: "'16:00" }); e.add('마', 2, '대기', { time: "'16:00" });
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false, unread: 1 });
  same(e.status(), ['확정', '대기', '취소', '확정']);
  assert.ok(e.mails[1].body.includes("- 시트 2번째 줄 가님 (확정): '두 명'"));
  same(e.ctx.promoteWaitlist(), { promoted: 0, stopped: false, unread: 1 });      // 올릴 손님이 없으면 메일도 없음
  assert.strictEqual(e.mails.length, 2);
});
test('KEEP_ORDER가 true면 읽지 못한 앞 순번 뒤의 손님도 올리지 않음', () => {
  const e = makeEnv({ patch: (c) => c.replace('KEEP_ORDER: false', 'KEEP_ORDER: true') });
  e.add('가', '2~3명', '대기'); e.add('나', 1, '대기');
  same(e.ctx.promoteWaitlist(), { promoted: 0, stopped: false, unread: 1 });
  same(e.status(), ['대기', '대기']);
});
// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test("보안 F2: 대기 손님의 메일 칸에 주소가 여러 개면 확정으로는 올리되 메일은 보내지 않고 사장님 알림에 '직접 연락'으로 적음", () => {
  const e = makeEnv();
  e.add('가', 2, '취소'); e.add('나', 2, '대기', { email: 'a@example.org,b@example.org' });
  same(e.ctx.promoteWaitlist(), { promoted: 1, stopped: false });
  same(e.mails.map((m) => m.to), ['installer@example.com']);
  assert.ok(e.mails[0].body.includes('나님 2명 (010-1111-2222): 확정 메일을 보내지 못했어요(메일 주소 확인). 직접 연락해 주세요'), e.mails[0].body);
});

test('보안 F2: 확정 메일과 사장님 알림에 넣는 손님 글은 한 줄로, 손님 메일에는 30자까지·주소처럼 보이는 글은 싣지 않음', () => {
  const e = makeEnv();
  e.add('가', 2, '취소'); e.add('당첨 안내 http://example.net/x\n둘째 줄', 2, '대기', { email: 'w@example.com', phone: '010\n1111' });
  e.ctx.promoteWaitlist();
  assert.ok(e.mails[0].body.startsWith('고객님, ○○공방입니다.') && !/example\.net/.test(e.mails[0].body), e.mails[0].body);
  const line = e.mails[1].body.split('\n').find((l) => l.startsWith('- 2026-12-20'));
  assert.strictEqual(line, '- 2026-12-20 14:00 당첨 안내 http://example.net/x 둘째 줄님 2명 (010 1111): 확정 메일 보냄');
});

console.log(`${n} tests passed`);
