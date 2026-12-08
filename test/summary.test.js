// Logic test for order-daily-summary.gs with mocked Google services (not a live Apps Script run).
// Run: node test/summary.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// now = 2026-12-02 08:30 KST (23:30Z the day before)
function makeEnv({ now = '2026-12-01T23:30:00Z', quota = 100, header, owner = '', noResponses = false } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  let left = quota;
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  FakeDate.now = () => Date.parse(now);
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: {
      sendEmail: (to, subject, body) => { left--; mails.push({ to, subject, body }); },
      getRemainingDailyQuota: () => left,
    },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) },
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
    Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  let code = fs.readFileSync(path.join(__dirname, '../_includes/code/order-daily-summary.gs'), 'utf8');
  if (owner) code = code.replace("ownerEmail: ''", `ownerEmail: '${owner}'`);
  vm.runInContext(code, ctx);
  if (!noResponses) {
    const src = (sheets['설문지 응답 시트1'] = makeSheet());
    src.appendRow(header || ['타임스탬프', '이름', '품목', '수량']);
  }
  // t is a KST wall-clock string like '2026-12-01 10:00'
  const add = (t, item, qty, name = '김손님') => sheets['설문지 응답 시트1'].appendRow([new Date(t.replace(' ', 'T') + ':00+09:00'), name, item, qty]);
  return { ctx, sheets, mails, triggers, add };
}

let n = 0;
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b)); // arrays from the vm realm
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('어제(KST) 주문만 모아 품목별로 많은 순서대로 보냄', () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-12-01 09:10', '드립백', 10); add('2026-12-01 13:00', '원두 1kg', 3); add('2026-12-01 20:00', '드립백', 5);
  add('2026-11-30 22:00', '원두 1kg', 9); add('2026-12-02 07:00', '원두 1kg', 9);
  const r = ctx.summarizeYesterday();
  assert.strictEqual(r.day, '2026-12-01'); assert.strictEqual(r.orders, 3); assert.strictEqual(r.total, 18);
  assert.strictEqual(mails.length, 1);
  assert.strictEqual(mails[0].subject, '[○○상회] 2026-12-01 주문 3건 집계');
  assert.ok(mails[0].body.indexOf('- 드립백: 15') < mails[0].body.indexOf('- 원두 1kg: 3'));
  const out = sheets['일별집계'].rows;
  same(out[0], ['날짜', '주문 수', '수량 합계', '품목별', '메일']);
  same(out[1], ['2026-12-01', 3, 18, '드립백 15, 원두 1kg 3', '보냄']);
});
test('같은 날 두 번 실행해도 메일은 한 번(날짜가 글자로 남아 비교됨)', () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-12-01 10:00', '드립백', 2);
  ctx.summarizeYesterday();
  assert.strictEqual(ctx.summarizeYesterday().skipped, true);
  assert.strictEqual(mails.length, 1); assert.strictEqual(sheets['일별집계'].rows.length, 2);
  assert.strictEqual(typeof sheets['일별집계'].rows[1][0], 'string');
});
test('자정 경계: 12/2 00:30 KST(12/1 15:30Z) 주문은 12/1 집계에 안 들어감', () => {
  const { ctx, add } = makeEnv({ now: '2026-12-02T23:30:00Z' }); // 12/3 08:30 KST → 어제 = 12/2
  add('2026-12-01 23:50', '원두 1kg', 1); add('2026-12-02 00:30', '드립백', 4);
  const r = ctx.summarizeYesterday();
  assert.strictEqual(r.day, '2026-12-02'); assert.strictEqual(r.orders, 1); assert.strictEqual(r.items['드립백'], 4);
});
test('수량 칸: "2개"→2, 빈칸→1, 0이나 글자만→1', () => {
  const { ctx, add } = makeEnv();
  add('2026-12-01 10:00', '드립백', '2개'); add('2026-12-01 11:00', '드립백', ''); add('2026-12-01 12:00', '드립백', 0); add('2026-12-01 13:00', '드립백', '많이');
  assert.strictEqual(ctx.summarizeYesterday().total, 5);
});
test("summaryQty_: 숫자와 '숫자 + 짧은 단위'만 읽고, 글 속의 아무 숫자나 집지 않음(빈칸은 1, 읽지 못하면 null)", () => {
  const f = makeEnv().ctx.summaryQty_;
  const day = new Date('2026-12-09T00:00:00+09:00'); // 시트가 '12/9'를 날짜 값으로 바꿔 둔 칸
  const cases = [[3, 3], ['2개', 2], ['3개', 3], ['1,200', 1200], ['1.5kg', 1.5], ['', 1], [' ', 1], [null, 1],
    ['#DIV/0!', null], ['#N/A', null], ['품절(12/9 입고)', null], [day, null], ['-2', null], [-2, null], [0, null], ['약 10개', null], ['３개', null], ['１２', null], ['많이', null], ['3~5', null], ['12/9', null], ['2개 주세요', null]];
  same(cases.map(([v]) => f(v)), cases.map(([, want]) => want));
});
test("수량 칸의 오류 값·'품절(12/9 입고)'·날짜 값은 1개로 세고, 메일과 일별집계에 어느 줄인지 알림", () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-12-01 09:00', '드립백', 3); add('2026-12-01 10:00', '드립백', '품절(12/9 입고)'); add('2026-12-01 11:00', '원두 1kg', '#DIV/0!');
  add('2026-12-01 12:00', '원두 1kg', new Date('2026-12-09T00:00:00+09:00')); add('2026-12-01 13:00', '원두 1kg', '1,200');
  const r = ctx.summarizeYesterday();
  assert.strictEqual(r.orders, 5); assert.strictEqual(r.total, 3 + 1 + 1 + 1 + 1200); assert.strictEqual(r.unread, 3);
  same(r.items, { 드립백: 4, '원두 1kg': 1202 });
  const body = mails[0].body;
  assert.ok(body.includes("\n\n수량 칸을 숫자로 읽지 못해 1개로 센 주문 3건 (응답 시트에서 확인해 주세요)\n- 3번째 줄 드립백: '품절(12/9 입고)'\n- 4번째 줄 원두 1kg: '#DIV/0!'\n- 5번째 줄 원두 1kg: 날짜 값\n\n시트의 '일별집계' 탭에"), body);
  same(sheets['일별집계'].rows[1], ['2026-12-01', 5, 1206, '원두 1kg 1202, 드립백 4', '보냄 (수량 확인 3건)']);
});
test('수량을 모두 읽은 날은 메일과 일별집계가 예전과 같은 모양', () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-12-01 09:00', '드립백', '2개'); add('2026-12-01 10:00', '드립백', '');
  assert.strictEqual(ctx.summarizeYesterday().unread, 0);
  assert.strictEqual(mails[0].body, "○○상회 2026-12-01 주문을 정리했어요.\n\n주문 2건 · 수량 합계 3\n\n품목별 수량\n- 드립백: 3\n\n시트의 '일별집계' 탭에 날짜별로 쌓여요.");
  assert.strictEqual(sheets['일별집계'].rows[1][4], '보냄');
});
test('품목 칸이 비면 따로 묶어 보여 줌', () => {
  const { ctx, mails, add } = makeEnv();
  add('2026-12-01 10:00', '', 1);
  ctx.summarizeYesterday();
  assert.ok(mails[0].body.includes('(품목 칸 비어 있음): 1'));
});
test('주문이 없는 날도 "0건" 메일을 보내고 기록함', () => {
  const { ctx, sheets, mails } = makeEnv();
  const r = ctx.summarizeYesterday();
  assert.strictEqual(r.orders, 0); assert.ok(mails[0].body.includes('이날 들어온 주문은 없어요.'));
  assert.strictEqual(sheets['일별집계'].rows[1][1], 0);
});
test('열 이름이 다르면 어떤 이름을 못 찾았는지 알려 줌', () => {
  const { ctx } = makeEnv({ header: ['타임스탬프', '이름', '상품', '수량'] });
  assert.throws(() => ctx.summarizeYesterday(), /열 이름을 찾지 못했어요: 품목/);
});
test('응답 탭 이름이 다르면 알려 줌', () => {
  const { ctx } = makeEnv({ noResponses: true });
  assert.throws(() => ctx.summarizeYesterday(), /응답 탭을 찾지 못했어요/);
});
test('메일 한도가 0이면 기록하지 않고 멈춤(다음 날 그날 것은 다시 안 감)', () => {
  const { ctx, sheets, mails, add } = makeEnv({ quota: 0 });
  add('2026-12-01 10:00', '드립백', 2);
  assert.throws(() => ctx.summarizeYesterday(), /메일 수를 다 썼어요/);
  assert.strictEqual(mails.length, 0); assert.strictEqual(sheets['일별집계'].rows.length, 1);
});
test('ownerEmail을 적으면 그 주소로, 비우면 설치한 계정으로', () => {
  const a = makeEnv(); a.ctx.summarizeYesterday(); assert.strictEqual(a.mails[0].to, 'owner@example.com');
  const b = makeEnv({ owner: 'boss@example.com' }); b.ctx.summarizeYesterday(); assert.strictEqual(b.mails[0].to, 'boss@example.com');
});
test('testSummaryToday: 오늘 주문으로 메일만 보내고 일별집계에는 안 적음', () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-12-02 07:00', '원두 1kg', 2);
  const r = ctx.testSummaryToday();
  assert.strictEqual(r.day, '2026-12-02'); assert.strictEqual(r.orders, 1); assert.strictEqual(mails.length, 1);
  assert.strictEqual(sheets['일별집계'].rows.length, 1);
  assert.strictEqual(ctx.summarizeYesterday().day, '2026-12-01'); // 아침 실행은 막히지 않음
});
test('setupSummaryTrigger: 여러 번 눌러도 매일 8시(서울) 트리거 하나', () => {
  const { ctx, triggers } = makeEnv();
  ctx.setupSummaryTrigger(); ctx.setupSummaryTrigger();
  assert.strictEqual(triggers.length, 1);
  assert.deepStrictEqual([triggers[0].fn, triggers[0].days, triggers[0].hour, triggers[0].tz], ['summarizeYesterday', 1, 8, 'Asia/Seoul']);
});
test('다른 레시피 코드와 함수·상수 이름이 겹치지 않음', () => {
  const dir = path.join(__dirname, '../_includes/code');
  const names = (f) => [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|const)\s+([A-Za-z_]+)/gm)].map((m) => m[1]);
  const mine = new Set(names('order-daily-summary.gs'));
  for (const f of fs.readdirSync(dir).filter((f) => f !== 'order-daily-summary.gs')) for (const x of names(f)) assert.ok(!mine.has(x), `${x} also in ${f}`);
});

// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test("보안 F1: 품목 칸에 '='로 시작하는 글이 있어도 일별집계의 품목별 칸은 수식이 되지 않음", () => {
  const e = makeEnv();
  e.add('2026-12-01 10:00', "'=HYPERLINK(\"https://example.net\",\"눌러 보세요\")&", 9); e.add('2026-12-01 11:00', '원두', 2);
  e.ctx.summarizeYesterday();
  const row = e.sheets['일별집계'].rows[1];
  assert.strictEqual(row[3], '=HYPERLINK("https://example.net","눌러 보세요")& 9, 원두 2');   // 글자 그대로
  assert.strictEqual(typeof row[3], 'string');
});

console.log(`${n} tests passed`);
