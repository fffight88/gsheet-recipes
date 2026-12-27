// The generator must produce code that still runs and uses the entered values (mocked Google services).
// Run: node test/generator.test.js
const fs = require('fs'), vm = require('vm'), assert = require('assert'), path = require('path');
const { makeSheet } = require('./sheetmock');
const { buildBookingCode, buildReminderCode, buildWaitlistCode } = require('../assets/js/booking-generator.js');
const read = (f) => fs.readFileSync(path.join(__dirname, '../_includes/code', f), 'utf8');

function run(code) {
  const sheets = {}, mails = [], events = [];
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  const cal = { createEvent: (t, s, e, o) => { events.push({ t, s, e }); return { getId: () => 'ev' + events.length }; }, getEventById: () => null };
  // 시계는 2026-12-01 09:00(서울): 지난 날짜 예약은 자동으로 확정하지 않으므로 예시 날짜(12/05)보다 앞에 둡니다.
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super('2026-12-01T00:00:00Z'); } static now() { return Date.parse('2026-12-01T00:00:00Z'); } }
  const ctx = { SpreadsheetApp: { getActive: () => ss }, MailApp: { sendEmail: (to, subject, body) => mails.push({ to, subject, body }), getRemainingDailyQuota: () => 100 },
    CalendarApp: { getDefaultCalendar: () => cal, getCalendarById: () => cal },
    ScriptApp: { getProjectTriggers: () => [], deleteTrigger() {}, newTrigger: () => ({ forSpreadsheet: () => ({ onFormSubmit: () => ({ create() {} }) }) }) },
    Session: { getScriptTimeZone: () => 'Asia/Seoul' }, Utilities: { formatDate: (d) => String(d) }, Logger: { log() {} }, console, Date: FakeDate };
  vm.createContext(ctx); vm.runInContext(code, ctx);
  return { ctx, sheets, mails, events };
}
const cfg = { shopName: "냥이's 미용실", ownerEmail: 'boss@example.com', sheetName: '예약 정리', capacity: 2, slotMinutes: 60,
  fields: { name: '성함', phone: '전화', email: '메일 주소', date: '날짜', time: '시간', people: '인원수' } };
const answers = (name, people) => ({ namedValues: { '성함': [name], '전화': ['-'], '메일 주소': [name + '@example.com'], '날짜': ['2026. 12. 5'], '시간': ['14:00'], '인원수': [String(people)] } });

let n = 0;
for (const file of ['booking-auto-confirm.gs', 'booking-with-calendar.gs']) {
  const tpl = read(file), code = buildBookingCode(tpl, cfg);
  assert.ok(code.includes("SHOP_NAME: '냥이\\'s 미용실'"), 'shop name escaped'); n++;
  assert.ok(/CAPACITY_PER_SLOT: 2\b/.test(code)); n++;
  assert.ok(code.includes("name: '성함'") && code.includes("people: '인원수'")); n++;
  assert.strictEqual(code.split('\n').length, tpl.split('\n').length, 'line count unchanged'); n++;
  const env = run(code);
  env.ctx.onFormSubmit(answers('가', 2));
  env.ctx.onFormSubmit(answers('나', 1));
  assert.ok(env.sheets['예약 정리'], 'custom sheet name used'); n++;
  const toGuest = env.mails.filter((m) => m.to.endsWith('@example.com') && m.to !== 'boss@example.com');
  assert.ok(toGuest[0].subject.includes("냥이's 미용실") && toGuest[0].subject.includes('확정'), toGuest[0].subject); n++;
  assert.ok(toGuest[1].subject.includes('대기'), 'capacity 2: second booking waits'); n++;
  assert.ok(env.mails.some((m) => m.to === 'boss@example.com'), 'owner notified'); n++;
}
assert.throws(() => buildBookingCode(read('booking-auto-confirm.gs'), Object.assign({}, cfg, { capacity: 0 }))); n++;
const evil = buildBookingCode(read('booking-auto-confirm.gs'), Object.assign({}, cfg, { shopName: "x'; MailApp.sendEmail('a','b','c'); '" }));
const e2 = run(evil); assert.strictEqual(e2.mails.length, 0, 'injected text stays a string'); n++;
// reminder block added after the booking code (one paste)
const rtpl = read('booking-reminder.gs'), guide = "오시는 길: 2번 출구\n\n준비물: 편한 옷 ('앞치마'는 드려요)";
for (const file of ['booking-auto-confirm.gs', 'booking-with-calendar.gs']) {
  const both = buildBookingCode(read(file), cfg) + '\n\n' + buildReminderCode(rtpl, { shopName: cfg.shopName, sheetName: cfg.sheetName, hour: '17', guide });
  const env = run(both); n++;
  const rc = vm.runInContext('REMIND_CONFIG', env.ctx);
  assert.strictEqual(rc.SHOP_NAME, "냥이's 미용실"); assert.strictEqual(rc.BOOKING_SHEET, '예약 정리'); assert.strictEqual(rc.HOUR, 17); n++;
  assert.strictEqual(rc.GUIDE, "오시는 길: 2번 출구\n준비물: 편한 옷 ('앞치마'는 드려요)", 'lines kept, blank lines dropped'); n++;
  env.ctx.onFormSubmit(answers('가', 1)); // booking day 2026-12-05
  Object.assign(env.ctx.MailApp, { getRemainingDailyQuota: () => 50 });
  env.ctx.Utilities.formatDate = () => '2026-12-04';
  const before = env.mails.length; assert.strictEqual(env.ctx.sendReminders().sent, 1); n++;
  const m = env.mails[before]; assert.ok(m.subject.includes("냥이's 미용실") && m.body.includes('준비물: 편한 옷')); n++;
}
assert.strictEqual(vm.runInNewContext(buildReminderCode(rtpl, { shopName: '가', hour: 0, guide: '' }) + ';REMIND_CONFIG.GUIDE'), '', 'empty guide'); n++;
for (const h of [24, -1, '']) { assert.throws(() => buildReminderCode(rtpl, { shopName: '가', hour: h, guide: '' })); n++; }
const re = run(buildReminderCode(rtpl, { shopName: 'x', hour: 18, guide: "'; MailApp.sendEmail('a','b','c'); '\\" })); assert.strictEqual(re.mails.length, 0, 'injected guide stays a string'); n++;
// ---------- 2026-12-08 보안 점검 F10: 입력 글에 설정 칸 이름이 들어 있어도 값이 제자리에만 들어감 ----------
const conf = (code) => { const c = {}; vm.createContext(c); vm.runInContext(code + ';globalThis.__C = typeof CONFIG === "undefined" ? null : CONFIG; globalThis.__F = typeof FIELDS === "undefined" ? null : FIELDS; globalThis.__R = typeof REMIND_CONFIG === "undefined" ? null : REMIND_CONFIG;', c); return c; };
for (const file of ['booking-auto-confirm.gs', 'booking-with-calendar.gs']) {
  const tricky = "우리가게 CAPACITY_PER_SLOT: 9 SLOT_MINUTES: 5 OWNER_EMAIL: 'x@example.net' name: '가짜'";
  const c = conf(buildBookingCode(read(file), Object.assign({}, cfg, { shopName: tricky, sheetName: "예약 SHOP_NAME: 'y' CAPACITY_PER_SLOT: 7" })));
  assert.strictEqual(c.__C.SHOP_NAME, tricky, 'shop name kept as typed'); n++;
  assert.strictEqual(c.__C.CAPACITY_PER_SLOT, 2, 'capacity goes to its own line'); n++;
  assert.strictEqual(c.__C.OWNER_EMAIL, 'boss@example.com'); assert.strictEqual(c.__C.SHEET_NAME, "예약 SHOP_NAME: 'y' CAPACITY_PER_SLOT: 7"); assert.strictEqual(c.__F.name, '성함'); n++;
  if (file === 'booking-with-calendar.gs') { assert.strictEqual(c.__C.SLOT_MINUTES, 60, 'slot minutes go to their own line'); n++; }
}
{
  const c = conf(buildReminderCode(rtpl, { shopName: "가게 HOUR: 3 GUIDE: 'x' BOOKING_SHEET: 'z'", sheetName: '예약 HOUR: 4', hour: 17, guide: '오시는 길' }));
  assert.strictEqual(c.__R.SHOP_NAME, "가게 HOUR: 3 GUIDE: 'x' BOOKING_SHEET: 'z'"); assert.strictEqual(c.__R.BOOKING_SHEET, '예약 HOUR: 4'); n++;
  assert.strictEqual(c.__R.HOUR, 17); assert.strictEqual(c.__R.GUIDE, '오시는 길'); n++;
}
{ // 주석에 따옴표가 있는 틀에서도(앞으로 주석을 고칠 때를 대비) 앞 칸에 넣은 글 속의 설정 칸 이름을 건드리지 않음
  const tpl = "const CONFIG = {\n  SHOP_NAME: '가',   // '가게' 이름\n  OWNER_EMAIL: 'o@example.com',\n  SHEET_NAME: '예약목록',\n  CAPACITY_PER_SLOT: 4,\n};\nconst FIELDS = {\n  name: '이름',\n  phone: '연락처',\n  email: '이메일',\n  date: '희망 날짜',\n  time: '희망 시간',\n  people: '인원',\n};\n";
  const c = conf(buildBookingCode(tpl, Object.assign({}, cfg, { shopName: '우리 OWNER_EMAIL:' })));
  assert.strictEqual(c.__C.SHOP_NAME, '우리 OWNER_EMAIL:'); assert.strictEqual(c.__C.OWNER_EMAIL, 'boss@example.com'); n++;
}
// ---------- 2026-12-28 취소가 나면 대기 손님 올리기: 예약·전날 알림 코드와 한 번에 붙여 넣어도 돌아가는지 ----------
const wtpl = read('booking-waitlist.gs'), wcfg = { shopName: cfg.shopName, ownerEmail: cfg.ownerEmail, sheetName: cfg.sheetName, capacity: cfg.capacity };
for (const file of ['booking-auto-confirm.gs', 'booking-with-calendar.gs']) {
  const all = [buildBookingCode(read(file), cfg), buildReminderCode(rtpl, { shopName: cfg.shopName, sheetName: cfg.sheetName, hour: 18, guide: '' }), buildWaitlistCode(wtpl, wcfg)].join('\n\n');
  const env = run(all); n++;
  const wc = vm.runInContext('WAITLIST_CONFIG', env.ctx);
  assert.strictEqual(wc.SHOP_NAME, "냥이's 미용실"); assert.strictEqual(wc.OWNER_EMAIL, 'boss@example.com'); assert.strictEqual(wc.BOOKING_SHEET, '예약 정리'); n++;
  assert.strictEqual(wc.CAPACITY_PER_SLOT, vm.runInContext('CONFIG.CAPACITY_PER_SLOT', env.ctx), 'same capacity in both blocks'); n++;
  env.ctx.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) }; env.ctx.SpreadsheetApp.flush = () => {};
  env.ctx.Utilities.formatDate = () => '2026-12-01';
  env.ctx.onFormSubmit(answers('가', 2)); env.ctx.onFormSubmit(answers('나', 1));
  const sh = env.sheets['예약 정리'], st = () => sh.rows.slice(1).map((r) => r[7]);
  assert.deepStrictEqual(st(), ['확정', '대기']); n++;
  sh.getRange(2, 8).setValue('취소');
  const before = env.mails.length, edit = (name) => env.ctx.onWaitlistEdit({ range: { getSheet: () => ({ getName: () => name }) } });
  assert.strictEqual(edit('다른 탭'), null); assert.deepStrictEqual(st(), ['취소', '대기'], 'other tab ignored'); n++;
  assert.strictEqual(edit('예약 정리').promoted, 1); assert.deepStrictEqual(st(), ['취소', '확정']); n++;
  const sent = env.mails.slice(before); assert.deepStrictEqual(sent.map((m) => m.to), ['나@example.com', 'boss@example.com']); assert.ok(sent[0].subject.includes("냥이's 미용실")); n++;
}
assert.throws(() => buildWaitlistCode(wtpl, Object.assign({}, wcfg, { capacity: 0 }))); n++;
{
  const c = {}; vm.createContext(c); const tricky = "가게 CAPACITY_PER_SLOT: 9 BOOKING_SHEET: 'z'";
  vm.runInContext(buildWaitlistCode(wtpl, Object.assign({}, wcfg, { shopName: tricky })) + ';globalThis.__W = WAITLIST_CONFIG;', c);
  assert.strictEqual(c.__W.SHOP_NAME, tricky); assert.strictEqual(c.__W.CAPACITY_PER_SLOT, 2); assert.strictEqual(c.__W.BOOKING_SHEET, '예약 정리'); n++;
}
console.log('generator tests passed:', n);
