// Logic test for member-expiry-mail.gs with mocked Google services (not a live Apps Script run).
// Run: TZ=Asia/Seoul node test/member.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

const HEAD = ['번호', '이름', '연락처', '시작일', '기간(개월)', '쉰 날', '만료일', '총 횟수', '쓴 횟수', '남은 횟수', '남은 날', '상태', '메모'];
const day = (s) => new Date(s + 'T00:00:00+09:00');
// 실제 시트처럼: 사람이 친 '2026-12-05'·'2026. 12. 5'는 날짜 값이 되고, 그 밖의 글은 글자로 남는다.
const typed = (v) => { const m = typeof v === 'string' && v.match(/^(\d{4})\D{1,2}(\d{1,2})\D{1,2}(\d{1,2})\.?$/); return m ? day(`${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`) : v; };

// now = 2026-12-30 09:20 KST
function makeEnv({ now = '2026-12-30T00:20:00Z', quota = 100, edit = (c) => c, noSheet = false, noVisits = false, tz } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  const plain = () => { const s = makeSheet(); s.appendRow = (r) => s.rows.push(r.slice()); return s; };   // 열마다 다른 변환은 typed()가 대신한다
  const ctx = {
    SpreadsheetApp: { getActive: () => ({ getSheetByName: (n) => sheets[n] || null }) },
    MailApp: { sendEmail: (to, subject, body) => mails.push({ to, subject, body }), getRemainingDailyQuota: () => quota },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) },
    Utilities: { formatDate: (d, z) => new Intl.DateTimeFormat('sv-SE', { timeZone: z }).format(d) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(), deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => { const t = { getHandlerFunction: () => fn }; const b = { timeBased: () => b, everyDays: (n) => { t.days = n; return b; }, atHour: (h) => { t.hour = h; return b; }, inTimezone: (z) => { t.tz = z; return b; }, create: () => triggers.push(t) }; return b; },
    },
    Date: FakeDate,
  };
  vm.createContext(ctx);
  vm.runInContext(edit(fs.readFileSync(path.join(__dirname, '../_includes/code/member-expiry-mail.gs'), 'utf8')), ctx);
  if (!noSheet) { const s = (sheets['회원'] = plain()); [['회원 관리'], ['노란 칸만 적습니다.'], ['곧 끝남 기준'], ['이용 중 0장'], ['']].forEach((r) => s.appendRow(HEAD.map((_, i) => r[i] || ''))); s.appendRow(HEAD); }
  if (!noVisits) { const v = (sheets['출석'] = plain()); [['출석'], [''], [''], ['날짜', '번호', '이름', '확인']].forEach((r) => v.appendRow([0, 1, 2, 3].map((i) => r[i] || ''))); }
  // end·left는 시트 수식이 계산해 둔 값(수식 자체는 media/recipes/member/tools/check.py에서 따로 확인)
  const add = (no, name, start, { months = '', end = '', total = '', left = '' } = {}) => sheets['회원'].appendRow([no, name, name ? '010-0000-0000' : '', typed(start), months, '', typed(end), total, left === '' ? '' : total - left, left, '', '', '']);
  const visit = (d, no) => sheets['출석'].appendRow([typed(d), no, '', '']);
  return { ctx, sheets, mails, triggers, add, visit, run: () => JSON.parse(JSON.stringify(ctx.mailEndingMembers())) };
}

let n = 0;
const nos = (l) => l.map((m) => m.no);
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('만료 7일 전부터 알림: 7일·오늘은 넣고 8일은 뺌', () => {
  const e = makeEnv(); e.add(1, '칠일', '2026-12-07', { months: 1, end: '2027-01-06' }); e.add(2, '팔일', '2026-12-08', { months: 1, end: '2027-01-07' }); e.add(3, '오늘', '2026-12-01', { months: 1, end: '2026-12-30' });
  const r = e.run(); assert.deepStrictEqual(nos(r.soon), [3, 1]); assert.strictEqual(e.mails.length, 1);
  assert.ok(e.mails[0].body.includes('- 3번 오늘: 오늘까지')); assert.ok(e.mails[0].body.includes('- 1번 칠일: 7일 남음')); assert.strictEqual(e.mails[0].to, 'owner@example.com');
});
test('남은 횟수 2회부터 알림, 3회는 뺌', () => {
  const e = makeEnv(); e.add(1, '둘', '2026-11-01', { total: 10, left: 2 }); e.add(2, '셋', '2026-11-01', { total: 10, left: 3 });
  const r = e.run(); assert.deepStrictEqual(nos(r.soon), [1]); assert.ok(e.mails[0].body.includes('- 1번 둘: 2회 남음'));
});
test('기간과 횟수가 둘 다 있으면 하나만 가까워도 알리고 둘 다 적음', () => {
  const e = makeEnv(); e.add(1, '둘다', '2026-07-01', { months: 6, end: '2027-01-02', total: 20, left: 9 });
  e.run(); assert.ok(e.mails[0].body.includes('- 1번 둘다: 3일 남음, 9회 남음'));
});
test('알릴 회원이 없는 날은 메일을 보내지 않음', () => {
  const e = makeEnv(); e.add(1, '넉넉', '2026-12-01', { months: 6, end: '2027-05-31' }); for (let i = 2; i < 300; i++) e.add(i, '', '');
  const r = e.run(); assert.strictEqual(r.sent, false); assert.strictEqual(e.mails.length, 0);
});
test('아직 시작 안 한 회원권은 알리지 않음', () => { const e = makeEnv(); e.add(1, '예약', '2027-01-02', { total: 1, left: 1 }); assert.strictEqual(e.run().sent, false); });
test('끝난 지 7일 안이면 따로 적고, 8일이면 뺌', () => {
  const e = makeEnv(); e.add(1, '어제끝', '2026-11-30', { months: 1, end: '2026-12-29' }); e.add(2, '칠일전', '2026-11-24', { months: 1, end: '2026-12-23' }); e.add(3, '팔일전', '2026-11-23', { months: 1, end: '2026-12-22' });
  const r = e.run(); assert.deepStrictEqual(nos(r.ended), [1, 2]); assert.ok(e.mails[0].body.includes('- 1번 어제끝: 기한이 1일 전에 끝남'));
});
test('횟수를 다 쓴 회원은 마지막 출석 날부터 셈', () => {
  const e = makeEnv(); e.add(1, '방금', '2026-10-01', { total: 10, left: 0 }); e.add(2, '오래전', '2026-05-01', { total: 10, left: 0 }); e.add(3, '넘김', '2026-10-01', { total: 10, left: -1 });
  e.visit('2026-12-20', 1); e.visit('2026-12-28', 1); e.visit('2026-08-01', 2); e.visit('2026-12-30', 3);
  const r = e.run(); assert.deepStrictEqual(nos(r.ended), [1, 3]); assert.ok(e.mails[0].body.includes('- 1번 방금: 횟수를 다 씀'));
});
test('기한이 오래전에 끝난 회원권은 최근 출석이 있어도 다시 알리지 않음', () => {
  const e = makeEnv(); e.add(1, '지난회원', '2026-01-01', { months: 3, end: '2026-03-31', total: 10, left: 0 }); e.visit('2026-12-29', 1); assert.strictEqual(e.run().sent, false);
});
test('읽지 못한 줄은 넘기지 않고 줄 번호를 적음', () => {
  const e = makeEnv(); e.add(1, '글자날짜', '12월에 옴', { months: 1 }); e.add(2, '', '2026-12-01', { months: 1, end: '2026-12-31' }); e.add(3, '글자기간', '2026-12-01', { months: '1개월', total: 10, left: 9 }); e.add(4, '빈것', '2026-12-01');
  const r = e.run(); assert.deepStrictEqual(r.unread, [7, 8, 9, 10]); assert.ok(e.mails[0].body.includes('- 7번째 줄'));
});
test('급한 순서대로 적음', () => {
  const e = makeEnv(); e.add(1, '가', '2026-12-05', { months: 1, end: '2027-01-04' }); e.add(2, '나', '2026-11-01', { total: 10, left: 1 }); e.add(3, '다', '2026-12-04', { months: 1, end: '2027-01-02' });
  assert.deepStrictEqual(nos(e.run().soon), [2, 3, 1]);
});
test('자정 바로 뒤에도 서울 날짜로 셈', () => {
  const e = makeEnv({ now: '2026-12-29T15:05:00Z' }); e.add(1, '오늘', '2026-12-01', { months: 1, end: '2026. 12. 30' }); e.run(); assert.ok(e.mails[0].body.includes('오늘까지'));
});
test('표를 정렬해도 번호로 출석을 찾음', () => {
  const e = makeEnv(); e.add(6, '나중', '2026-10-01', { total: 5, left: 0 }); e.add(2, '먼저', '2026-10-01', { total: 5, left: 0 }); e.visit('2026-12-29', 6); assert.deepStrictEqual(nos(e.run().ended), [6]);
});
test('출석 탭이 없어도 기간은 알림', () => { const e = makeEnv({ noVisits: true }); e.add(1, '가', '2026-12-05', { months: 1, end: '2027-01-04' }); assert.strictEqual(e.run().sent, true); });
test('탭·제목이 없으면 까닭을 말하고 멈춤', () => {
  assert.throws(() => makeEnv({ noSheet: true }).ctx.mailEndingMembers(), /탭을 찾지 못했어요/);
  const e = makeEnv(); e.sheets['회원'].rows[5][6] = '종료일'; assert.throws(() => e.ctx.mailEndingMembers(), /만료일/);
});
test('메일 한도를 다 쓴 날은 오류로 남김', () => { const e = makeEnv({ quota: 0 }); e.add(1, '가', '2026-12-05', { months: 1, end: '2027-01-04' }); assert.throws(() => e.ctx.mailEndingMembers(), /메일 수를 다 썼어요/); });
test('받을 주소를 적으면 그 주소로 보냄', () => { const e = makeEnv({ edit: (c) => c.replace("ownerEmail: ''", "ownerEmail: 'shop@example.com'") }); e.add(1, '가', '2026-12-05', { months: 1, end: '2027-01-04' }); e.run(); assert.strictEqual(e.mails[0].to, 'shop@example.com'); });
test('트리거는 여러 번 눌러도 하나, 매일 9시 서울', () => { const e = makeEnv(); e.ctx.setupMemberMail(); e.ctx.setupMemberMail(); assert.strictEqual(e.triggers.length, 1); assert.deepStrictEqual([e.triggers[0].days, e.triggers[0].hour, e.triggers[0].tz], [1, 9, 'Asia/Seoul']); });
console.log(`${n} tests passed`);
