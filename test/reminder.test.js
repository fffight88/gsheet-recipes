// Logic test for booking-reminder.gs with mocked Google services (not a live Apps Script run).
// Run: node test/reminder.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

function makeEnv({ now = '2026-12-04T09:30:00Z', quota = 100, header, withBooking, fail = [] } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  let left = quota;
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: {
      sendEmail: (to, subject, body) => { if (fail.includes(to)) throw new Error('Invalid email'); left--; mails.push({ to, subject, body }); },
      getRemainingDailyQuota: () => left,
    },
    Utilities: { formatDate: (d, tz) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz }).format(d) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => {
        const t = { fn, getHandlerFunction: () => fn };
        const b = { timeBased: () => b, everyDays: (n) => { t.days = n; return b; }, atHour: (h) => { t.hour = h; return b; }, inTimezone: (z) => { t.tz = z; return b; }, create: () => triggers.push(t) };
        return b;
      },
    },
    CalendarApp: {}, Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  if (withBooking) vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/' + withBooking), 'utf8'), ctx);
  if (withBooking === 'booking-auto-confirm.gs' || withBooking === 'booking-with-calendar.gs') vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/pass-deduct.gs'), 'utf8'), ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/booking-reminder.gs'), 'utf8'), ctx);
  const sh = (sheets['예약목록'] = makeSheet());
  sh.appendRow(header || ['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']);
  const add = (o = {}) => sh.appendRow(['접수', o.name || '김손님', '010-0000-0000', o.email === undefined ? 'guest@example.com' : o.email, o.date || "'2026-12-05", o.time || "'14:00", 2, o.status || '확정', ...(o.more || [])]);
  return { ctx, sh, mails, triggers, add };
}

let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('내일 확정 예약에만 보내고 전날알림 칸에 적음', () => {
  const { ctx, sh, mails, add } = makeEnv();
  add(); add({ name: '모레', date: "'2026-12-06" }); add({ name: '오늘', date: "'2026-12-04" });
  assert.strictEqual(ctx.sendReminders().sent, 1);
  assert.strictEqual(mails.length, 1);
  assert.strictEqual(sh.rows[0][8], '전날알림');
  assert.strictEqual(sh.rows[1][8], '보냄');
  assert.ok(!sh.rows[2][8] && !sh.rows[3][8]);
});
test('대기·취소는 보내지 않음', () => {
  const { ctx, mails, add } = makeEnv();
  add({ status: '대기' }); add({ status: '취소' });
  ctx.sendReminders(); assert.strictEqual(mails.length, 0);
});
test('두 번 돌려도 한 번만 보냄', () => {
  const { ctx, mails, add } = makeEnv(); add();
  ctx.sendReminders(); ctx.sendReminders(); assert.strictEqual(mails.length, 1);
});
test('시트가 날짜 값으로 바꿔 저장한 줄도 찾음', () => {
  const { ctx, mails, add } = makeEnv(); add({ date: '2026-12-05', time: '14:00' });
  ctx.sendReminders(); assert.strictEqual(mails.length, 1); assert.ok(mails[0].body.includes('2026. 12. 5'));
});
test('메일 주소가 없으면 표시만 하고 넘어감', () => {
  const { ctx, sh, mails, add } = makeEnv(); add({ email: '' }); add({ name: '이손님', email: 'b@example.com' });
  const r = ctx.sendReminders(); assert.strictEqual(r.sent, 1); assert.strictEqual(r.failed, 1);
  assert.strictEqual(sh.rows[1][8], '메일 주소 없음'); assert.strictEqual(mails[0].to, 'b@example.com');
});
test('주소가 잘못돼 실패해도 다음 손님에게 보냄', () => {
  const { ctx, sh, mails, add } = makeEnv({ fail: ['bad'] }); add({ email: 'bad' }); add({ email: 'b@example.com' });
  const r = ctx.sendReminders(); assert.strictEqual(r.failed, 1); assert.strictEqual(mails.length, 1);
  assert.ok(sh.rows[1][8].startsWith('보내지 못함'));
});
test('하루 한도를 다 쓰면 남은 줄은 비워 둠', () => {
  const { ctx, sh, mails, add } = makeEnv({ quota: 1 }); add(); add({ email: 'b@example.com' });
  ctx.sendReminders(); assert.strictEqual(mails.length, 1); assert.ok(!sh.rows[2][8]);
});
test('2편(일정ID)·3편(차감) 열이 있어도 덮어쓰지 않음', () => {
  const { ctx, sh, add } = makeEnv({ header: ['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태', '일정ID', '차감'] });
  add({ more: ['ev1', ''] }); ctx.sendReminders();
  assert.strictEqual(sh.rows[0][10], '전날알림'); assert.strictEqual(sh.rows[1][10], '보냄'); assert.strictEqual(sh.rows[1][8], 'ev1');
});
test('서울 자정 전후: UTC 15시(서울 0시)가 지나면 내일이 바뀜', () => {
  const a = makeEnv({ now: '2026-12-04T14:59:00Z' }); a.add(); a.ctx.sendReminders(); assert.strictEqual(a.mails.length, 1);
  const b = makeEnv({ now: '2026-12-04T15:01:00Z' }); b.add(); b.ctx.sendReminders(); assert.strictEqual(b.mails.length, 0);
});
test('연말: 12월 31일에 1월 1일 예약을 찾음', () => {
  const { ctx, mails, add } = makeEnv({ now: '2026-12-31T09:30:00Z' }); add({ date: "'2027-01-01" });
  ctx.sendReminders(); assert.strictEqual(mails.length, 1);
});
test('안내 문구가 비어 있어도 메일이 나감', () => {
  const { ctx, mails, add } = makeEnv(); vm.runInContext("REMIND_CONFIG.GUIDE = ''", ctx); add();
  ctx.sendReminders(); assert.ok(!mails[0].body.includes('오시는 길'));
});
test('트리거: 매일 18시 서울, 여러 번 눌러도 하나', () => {
  const { ctx, triggers } = makeEnv(); ctx.setupReminderTrigger(); ctx.setupReminderTrigger();
  assert.strictEqual(triggers.length, 1); assert.strictEqual(triggers[0].hour, 18); assert.strictEqual(triggers[0].tz, 'Asia/Seoul'); assert.strictEqual(triggers[0].days, 1);
});
for (const f of ['booking-auto-confirm.gs', 'booking-with-calendar.gs']) test(`${f}·pass-deduct.gs와 같은 프로젝트에 넣어도 이름이 겹치지 않음`, () => {
  const { ctx, mails, add } = makeEnv({ withBooking: f }); add(); ctx.sendReminders(); assert.strictEqual(mails.length, 1);
});
// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test("보안 F2: 메일 칸에 주소가 여러 개거나 주소가 아닌 글이면 보내지 않고 '보내지 못함(메일 주소 확인)'으로 적음", () => {
  const { ctx, sh, mails, add } = makeEnv();
  add({ email: 'a@example.org,b@example.org' }); add({ email: 'a@example.org; b@example.org' }); add({ email: '없음' }); add({ name: '이손님', email: 'lee@example.com' });
  const r = ctx.sendReminders();
  assert.strictEqual(JSON.stringify(r), JSON.stringify({ sent: 1, failed: 3 }));
  assert.strictEqual(JSON.stringify(mails.map((m) => m.to)), JSON.stringify(['lee@example.com']));
  assert.strictEqual(JSON.stringify(sh.rows.slice(1).map((x) => x[8])), JSON.stringify(['보내지 못함(메일 주소 확인)', '보내지 못함(메일 주소 확인)', '보내지 못함(메일 주소 확인)', '보냄']));
});

test('보안 F2: 알림 메일에 넣는 손님 글은 한 줄 30자까지, 주소처럼 보이는 글은 싣지 않음(평범한 글은 그대로)', () => {
  const { ctx, mails, add } = makeEnv();
  add({ name: '당첨 안내 http://example.net/x' }); add({ name: '가'.repeat(80) }); add({ name: '김손님\n둘째 줄' }); add({ name: 'J. Kim', date: "'2026. 12. 5", time: "'오후 2:00" });
  ctx.sendReminders();
  assert.ok(mails[0].body.startsWith('고객님, ○○공방입니다.') && !/example\.net/.test(mails[0].body), mails[0].body);
  assert.ok(mails[1].body.startsWith('고객님, ○○공방입니다.'), mails[1].body);
  assert.ok(mails[2].body.startsWith('김손님 둘째 줄님, ○○공방입니다.'), mails[2].body);
  assert.ok(mails[3].body.startsWith('J. Kim님, ○○공방입니다.\n내일 예약을 알려 드려요.\n\n날짜: 2026. 12. 5\n시간: 오후 2:00\n인원: 2명\n'), mails[3].body);
});

console.log(n + ' tests passed');
