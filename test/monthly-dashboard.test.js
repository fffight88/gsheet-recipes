// Logic test for the chart / price additions in booking-monthly-status.gs with mocked Google services
// (not a live Apps Script run). The table-only behaviour is covered by test/monthly.test.js.
// Run: node test/monthly-dashboard.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// Output tab with charts. A chart is recorded as { type, ranges: [[row, col, numRows, numCols]], numHeaders, options, pos }.
function outTab() {
  let data = [];
  const charts = [];
  return {
    charts,
    get data() { return data; },
    widths: {}, formats: [],
    setColumnWidth(col, w) { this.widths[col] = w; },
    clearContents: () => { data = []; },
    getRange(r, c, nr, nc) { const tab = this; return {
      spec: [r, c, nr, nc],
      setNumberFormat: (f) => { tab.formats.push([r, c, nr, nc, f]); },
      setValues: (v) => { assert.strictEqual(v.length, nr); v.forEach((row) => assert.strictEqual(row.length, nc)); data = v.map((x) => x.slice()); },
    }; },
    getDataRange: () => ({ getDisplayValues: () => data.map((row) => row.map((x) => String(x))) }),
    getCharts: () => charts.slice(),
    removeChart: (ch) => { const i = charts.indexOf(ch); assert.ok(i >= 0, 'removeChart: unknown chart'); charts.splice(i, 1); },
    insertChart: (ch) => { assert.ok(ch.built, 'insertChart needs build()'); charts.push(ch); },
    newChart: () => {
      const ch = { type: null, ranges: [], numHeaders: null, options: {}, pos: null, built: false };
      const b = {
        asColumnChart: () => { ch.type = 'column'; return b; },
        addRange: (rg) => { ch.ranges.push(rg.spec); return b; },
        setNumHeaders: (k) => { ch.numHeaders = k; return b; },
        setOption: (k, v) => { ch.options[k] = v; return b; },
        setPosition: (row, col, ox, oy) => { ch.pos = [row, col, ox, oy]; return b; },
        build: () => { ch.built = true; return ch; },
      };
      return b;
    },
  };
}
function makeEnv({ now = '2026-12-05T00:30:00Z', also = [], patch = (c) => c } = {}) {
  const sheets = {};
  const triggers = [];
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = outTab()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    Utilities: { formatDate: (d, tz, f) => { const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).formatToParts(d).map((x) => [x.type, x.value])); return f.replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour).replace('mm', p.minute); } },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => { const t = { fn, getHandlerFunction: () => fn }; const b = { timeBased: () => b, everyDays: (n) => { t.days = n; return b; }, atHour: (h) => { t.hour = h; return b; }, inTimezone: (z) => { t.tz = z; return b; }, create: () => triggers.push(t) }; return b; },
    },
    MailApp: {}, CalendarApp: {}, Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  for (const f of also) vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/' + f), 'utf8'), ctx);
  vm.runInContext(patch(fs.readFileSync(path.join(__dirname, '../_includes/code/booking-monthly-status.gs'), 'utf8')), ctx);
  const sh = (sheets['예약목록'] = makeSheet());
  sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']);
  const add = (date, time, people, status) => sh.appendRow(['접수', '손님', '010', 'g@example.com', date, time, people, status]);
  return { ctx, sheets, triggers, add, out: () => sheets['월별현황'].data, charts: () => sheets['월별현황'].charts };
}
let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b));
const withPrice = (c) => { assert.ok(c.includes('PRICE_PER_PERSON: 0,')); return c.replace('PRICE_PER_PERSON: 0,', 'PRICE_PER_PERSON: 30000,'); };

test('updateMonthlyDashboard: 표를 쓰고 월별 차트와 이번 달 시간대 차트를 표 범위에 맞춰 그림', () => {
  const e = makeEnv();
  e.add('2026-10-02', '10:00', 1, '확정'); e.add('2026-11-20', '14:00', 2, '확정'); e.add('2026-11-21', '14:00', 1, '취소');
  e.add('2026-12-06', '10:00', 2, '확정'); e.add('2026-12-07', '14:00', 3, '확정'); e.add('2026-12-08', '14:00', 1, '확정');
  assert.strictEqual(e.ctx.updateMonthlyDashboard(), 3);
  same(e.out()[0], ['월', '확정', '확정 인원', '대기', '취소', '취소 비율']);
  const c = e.charts();
  assert.strictEqual(c.length, 2);
  // 월별: 제목 줄 + 3달, 앞 3열(월·확정·확정 인원)
  same(c[0].ranges, [[1, 1, 4, 3]]);
  assert.strictEqual(c[0].type, 'column'); assert.strictEqual(c[0].numHeaders, 1);
  assert.strictEqual(c[0].options.title, '월별 확정 건수와 인원'); same(c[0].pos, [1, 9, 0, 0]);
  // 시간대: 표(4줄) + 빈 줄 다음인 6번째 줄이 제목 줄, 그 아래 10:00·14:00 두 줄
  same(e.out()[5].slice(0, 2), ['2026-12 시간대별 확정', '건수']);
  same(c[1].ranges, [[6, 1, 3, 2]]);
  assert.strictEqual(c[1].options.title, '2026-12 시간대별 확정'); same(c[1].pos, [16, 9, 0, 0]); assert.strictEqual(c[0].options.height, 300); assert.strictEqual(c[1].options.height, 300); // 2026-12-17 실제 화면: 높이 371·20행이면 100% 배율에서 아래 차트가 잘렸다
  assert.strictEqual(c[1].type, 'column'); assert.strictEqual(c[1].numHeaders, 1);
});
test('두 번 돌려도 차트는 두 개(지우고 새로 그림), 이 탭에 있던 다른 차트도 지워짐', () => {
  const e = makeEnv(); e.add('2026-12-06', '10:00', 2, '확정');
  e.ctx.updateMonthlyDashboard();
  e.sheets['월별현황'].charts.push({ built: true, manual: true });
  e.ctx.updateMonthlyDashboard();
  assert.strictEqual(e.charts().length, 2);
  assert.ok(!e.charts().some((c) => c.manual));
});
test('달이 늘면 다음 실행에서 차트 범위가 따라 늘고 시간대 차트 위치도 내려감', () => {
  const e = makeEnv(); e.add('2026-12-06', '10:00', 2, '확정');
  e.ctx.updateMonthlyDashboard();
  same(e.charts().map((c) => c.ranges[0]), [[1, 1, 2, 3], [4, 1, 2, 2]]);
  e.add('2026-11-06', '10:00', 2, '확정'); e.add('2026-12-09', '16:00', 1, '확정');
  e.ctx.updateMonthlyDashboard();
  same(e.charts().map((c) => c.ranges[0]), [[1, 1, 3, 3], [5, 1, 3, 2]]);
});
test('이번 달 확정이 없으면 시간대 차트는 그리지 않음', () => {
  const e = makeEnv(); e.add('2026-11-01', '10:00', 1, '확정'); e.add('2026-12-06', '10:00', 1, '대기');
  e.ctx.updateMonthlyDashboard();
  assert.strictEqual(e.charts().length, 1);
  same(e.charts()[0].ranges, [[1, 1, 3, 3]]);
});
test('예약이 하나도 없으면 차트를 그리지 않고 멈추지도 않음', () => {
  const e = makeEnv();
  assert.strictEqual(e.ctx.updateMonthlyDashboard(), 0);
  assert.strictEqual(e.charts().length, 0);
  assert.ok(e.out().some((r) => r[0] === '(아직 없음)'));
});
test('PRICE_PER_PERSON을 적으면 예상 매출 열(확정 인원 × 1인 금액)이 생기고 차트 범위는 그대로', () => {
  const e = makeEnv({ patch: withPrice });
  e.add('2026-11-20', '14:00', 2, '확정'); e.add('2026-11-21', '14:00', 3, '확정'); e.add('2026-11-21', '14:00', 4, '취소'); e.add('2026-11-22', '10:00', 5, '대기');
  e.add('2026-12-06', '10:00', '2명', '확정');
  e.ctx.updateMonthlyDashboard();
  same(e.out().slice(0, 3), [['월', '확정', '확정 인원', '대기', '취소', '취소 비율', '예상 매출'], ['2026-11', 2, 5, 1, 1, '25%', 150000], ['2026-12', 1, 2, 0, 0, '0%', 60000]]);
  e.out().forEach((r) => assert.strictEqual(r.length, 7));
  same(e.charts()[0].ranges, [[1, 1, 3, 3]]);
});
test('PRICE_PER_PERSON이 0이면 여섯 열 그대로', () => {
  const e = makeEnv(); e.add('2026-12-06', '10:00', 2, '확정');
  e.ctx.updateMonthlyDashboard();
  e.out().forEach((r) => assert.strictEqual(r.length, 6));
});
test('첫 열 너비를 넓히고, 1인 금액이 있을 때만 예상 매출 칸에 쉼표 서식을 줌(2026-12-17 실제 화면에서 본 것)', () => {
  const e = makeEnv({ patch: withPrice });
  e.add('2026-11-20', '14:00', 2, '확정'); e.add('2026-12-06', '10:00', 2, '확정'); e.add('2026-12-07', '14:00', 3, '확정');
  e.ctx.updateMonthlyDashboard();
  const tab = e.sheets['월별현황'];
  assert.strictEqual(tab.widths[1], 170);
  same(tab.formats, [[2, 7, 2, 1, '#,##0']]);            // 달 2줄, 일곱째 열(예상 매출)
  assert.strictEqual(e.out()[1][6], 60000);               // 값은 숫자 그대로(서식만 바꿈)
  const f = makeEnv();                                    // 1인 금액 0: 예상 매출 열이 없고 서식도 주지 않음
  f.add('2026-12-06', '10:00', 2, '확정');
  f.ctx.updateMonthlyDashboard();
  assert.strictEqual(f.sheets['월별현황'].widths[1], 170);
  same(f.sheets['월별현황'].formats, []);
});

test('updateMonthlyStatus만 돌리면 차트를 건드리지 않음(표만 쓰는 설치)', () => {
  const e = makeEnv(); e.add('2026-12-06', '10:00', 2, '확정');
  e.ctx.updateMonthlyDashboard();
  const before = e.charts().slice();
  e.ctx.updateMonthlyStatus();
  assert.strictEqual(e.charts().length, 2);
  e.charts().forEach((c, i) => assert.strictEqual(c, before[i]));
});
test('트리거: 차트용을 누르면 표용을 지우고 하나, 표용을 다시 누르면 차트용을 지우고 하나', () => {
  const e = makeEnv();
  e.ctx.setupMonthlyStatusTrigger(); e.ctx.setupMonthlyDashboardTrigger(); e.ctx.setupMonthlyDashboardTrigger();
  same(e.triggers.map((t) => [t.fn, t.days, t.hour, t.tz]), [['updateMonthlyDashboard', 1, 6, 'Asia/Seoul']]);
  e.ctx.setupMonthlyStatusTrigger();
  same(e.triggers.map((t) => [t.fn, t.days, t.hour, t.tz]), [['updateMonthlyStatus', 1, 6, 'Asia/Seoul']]);
});
test('다른 트리거(전날 알림 등)는 지우지 않음', () => {
  const e = makeEnv({ also: ['booking-reminder.gs'] });
  e.ctx.setupReminderTrigger(); e.ctx.setupMonthlyDashboardTrigger();
  same(e.triggers.map((t) => t.fn).sort(), ['sendReminders', 'updateMonthlyDashboard']);
});
test('예약 1편·수강권·전날 알림 코드와 한 프로젝트에 같이 들어가도 차트까지 돌고 이름 충돌 없음', () => {
  const e = makeEnv({ also: ['booking-auto-confirm.gs', 'pass-deduct.gs', 'booking-reminder.gs'] });
  e.add('2026-12-10', '10:00', 1, '확정');
  assert.strictEqual(e.ctx.updateMonthlyDashboard(), 1);
  assert.strictEqual(e.charts().length, 2);
  const dir = path.join(__dirname, '../_includes/code');
  const names = (f) => [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|const)\s+([A-Za-z_]+)/gm)].map((m) => m[1]);
  const mine = new Set(names('booking-monthly-status.gs'));
  for (const f of fs.readdirSync(dir).filter((f) => f !== 'booking-monthly-status.gs')) for (const x of names(f)) assert.ok(!mine.has(x), `${x} also in ${f}`);
});
test("읽지 못한 인원 칸을 알리는 줄이 표 아래에 붙어도 차트 범위는 그대로", () => {
  const e = makeEnv();
  e.add('2026-11-20', '14:00', 2, '확정'); e.add('2026-12-06', '10:00', '2~3명', '확정'); e.add('2026-12-07', '14:00', 3, '확정');
  assert.strictEqual(e.ctx.updateMonthlyDashboard(), 2);
  same(e.out()[2].slice(0, 3), ['2026-12', 2, 3]);
  assert.ok(e.out()[e.out().length - 1][0].startsWith('인원 칸을 읽지 못한 확정 예약 1건'));
  same(e.charts().map((c) => c.ranges), [[[1, 1, 3, 3]], [[5, 1, 3, 2]]]);
});
console.log(`${n} tests passed`);
