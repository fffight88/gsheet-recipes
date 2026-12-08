// Logic test for booking-auto-confirm.gs with mocked Google services (not a live Apps Script run).
// Run: node test/booking.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// 시계는 2026-12-01 09:00(서울)에 멈춰 둡니다: 지난 날짜 예약은 자동으로 확정하지 않으므로 예시 날짜(12/05)가 '앞으로의 날짜'여야 합니다.
// quota: 오늘 더 보낼 수 있는 받는 사람 수(구글 문서의 규칙: 받는 사람 수로 세고, 넘으면 예외). fail: 이 주소로 보내면 예외.
function makeEnv({ now = '2026-12-01T00:00:00Z', quota = 100, fail = [], patch = (c) => c } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  const raw = [];                                   // appendRow에 넘어온 값 그대로(시트가 바꾸기 전)
  let left = quota;
  const ss = {
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n) => { const sh = makeSheet(); const add = sh.appendRow; sh.appendRow = (r) => { raw.push(r.slice()); return add(r); }; return (sheets[n] = sh); },
  };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } static now() { return Date.parse(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: {
      sendEmail: (to, subject, body) => {
        const count = String(to).split(',').length;
        if (fail.includes(to)) throw new Error('Invalid email: ' + to);
        if (count > left) throw new Error('Service invoked too many times for one day: email.');
        left -= count; mails.push({ to, subject, body });
      },
      getRemainingDailyQuota: () => left,
    },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => ({ forSpreadsheet: () => ({ onFormSubmit: () => ({ create: () => triggers.push({ getHandlerFunction: () => fn }) }) }) }),
    },
    Date: FakeDate,
  };
  vm.createContext(ctx);
  vm.runInContext(patch(fs.readFileSync(path.join(__dirname, '../_includes/code/booking-auto-confirm.gs'), 'utf8')), ctx);
  return { ctx, sheets, mails, triggers, raw, left: () => left };
}

const answer = (o) => ({ namedValues: Object.fromEntries(Object.entries(o).map(([k, v]) => [k, [v]])) });
const base = { 이름: '김손님', 연락처: '010-0000-0000', 이메일: 'guest@example.com', '희망 날짜': '2026-12-05', '희망 시간': '14:00', 인원: '2' };

let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('첫 예약은 확정, 시트 생성 + 헤더', () => {
  const { ctx, sheets, mails } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer(base)), '확정');
  const rows = sheets['예약목록'].rows;
  assert.strictEqual(JSON.stringify(rows[0]), JSON.stringify(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']));
  assert.strictEqual(rows[1][7], '확정');
  assert.strictEqual(mails.length, 2);
  assert.ok(mails[0].subject.includes('확정'));
  assert.strictEqual(mails[1].to, 'owner@example.com');
});

test('정원 4명: 2+2는 확정, 그다음 1명은 대기', () => {
  const { ctx } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer(base)), '확정');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '이손님' })), '확정');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 인원: '1' })), '대기');
});

test('대기 인원은 정원 계산에 들어가지 않음', () => {
  const { ctx } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '4' }));                 // 확정 4
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '3' })), '대기');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '1' })), '대기'); // 대기 3명은 안 셈 → 4+1>4
});

test('다른 시간은 따로 계산', () => {
  const { ctx } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '4' }));
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 시간': '16:00', 인원: '4' })), '확정');
});

test('인원 "3명" 같은 글자도 숫자로 읽고, 비어 있으면 1명', () => {
  const { ctx, sheets } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '3명' }));
  ctx.onFormSubmit(answer({ ...base, '희망 시간': '10:00', 인원: '' }));
  assert.strictEqual(sheets['예약목록'].rows[1][6], 3);
  assert.strictEqual(sheets['예약목록'].rows[2][6], 1);
});

test('이메일이 없으면 손님 메일은 건너뛰고 사장님 알림만', () => {
  const { ctx, mails } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 이메일: '' }));
  assert.strictEqual(mails.length, 1);
  assert.strictEqual(mails[0].to, 'owner@example.com');
});

test('setupTrigger는 여러 번 실행해도 트리거 1개', () => {
  const { ctx, triggers } = makeEnv();
  ctx.setupTrigger(); ctx.setupTrigger();
  assert.strictEqual(triggers.length, 1);
});

test('실제 시트처럼 날짜·시간이 자동 변환된 기존 줄도 정원 계산 (2026-11-26 실계정 버그 재현)', () => {
  const { ctx, sheets } = makeEnv();
  const sh = (sheets['예약목록'] = makeSheet());           // 고치기 전 코드로 쌓인 시트: 서식 없음
  sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']);
  sh.appendRow([new Date(), '김하늘', '010', 'a@x.com', '2026. 12. 5', '14:00', 2, '확정']);
  assert.ok(sh.rows[1][4] instanceof Date && sh.rows[1][5] instanceof Date); // 변환돼 저장됨
  // 폼은 '2026. 12. 5' 모양으로 보냄(실계정 확인). 2+3 > 4 → 대기
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026. 12. 5', 인원: '3' })), '대기');
});

test('날짜·시간은 글자 그대로 저장되고, 날짜 모양이 달라도 같은 예약으로 셈', () => {
  const { ctx, sheets } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026. 12. 5', '희망 시간': '14:00', 인원: '3' }));
  assert.strictEqual(sheets['예약목록'].rows[1][4], '2026. 12. 5');
  assert.strictEqual(sheets['예약목록'].rows[1][5], '14:00');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-05', '희망 시간': '오후 2:00', 인원: '2' })), '대기');
});

test("readAnswers_: 인원은 정수나 '정수 + 명·인·분·사람'만 읽고, 글 속 숫자를 이어 붙이지 않음(빈칸은 1, 읽지 못하면 null)", () => {
  const { ctx } = makeEnv();
  const cases = [['2', 2], ['3명', 3], ['3 명', 3], ['4인', 4], ['2분', 2], ['2사람', 2], ['10', 10], ['', 1],
    ['2~3명', null], ['1.5', null], ['품절(12/9 입고)', null], ['두 명', null], ['어른 2 아이 1', null], ['0', null], ['２', null], ['2명 3명', null], ['3시', null]];
  const got = cases.map(([text]) => ctx.readAnswers_(answer({ ...base, 인원: text }).namedValues));
  assert.strictEqual(JSON.stringify(got.map((v) => v.people)), JSON.stringify(cases.map(([, want]) => want)));
  assert.strictEqual(JSON.stringify(got.map((v) => v.peopleText)), JSON.stringify(cases.map(([text]) => text)));
});

test("인원을 읽지 못한 예약('2~3명', '두 명')은 확정·대기를 정하지 않고 '확인 필요'로 적고, 손님 메일 없이 사장님에게만 알림", () => {
  const { ctx, sheets, mails } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '2~3명' })), '확인 필요');
  const row = sheets['예약목록'].rows[1];
  assert.strictEqual(JSON.stringify(row.slice(1)), JSON.stringify(['김손님', '010-0000-0000', 'guest@example.com', '2026-12-05', '14:00', '2~3명', '확인 필요'].concat(row.length > 8 ? [''] : [])));
  assert.strictEqual(mails.length, 1);
  assert.strictEqual(mails[0].to, 'owner@example.com');
  assert.strictEqual(mails[0].subject, '[새 예약·확인 필요] 2026-12-05 14:00 김손님');
  assert.strictEqual(mails[0].body, "김손님님 (010-0000-0000, guest@example.com)\n2026-12-05 14:00\n상태: 확인 필요\n인원 칸을 읽지 못한 예약: '2~3명'\n" +
    "자동으로 확정하지 않았고 손님에게 메일도 보내지 않았어요. 손님에게 인원을 확인한 뒤 시트의 인원 칸을 숫자로, 상태를 '확정'이나 '대기'로 고쳐 주세요.");
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 이메일: '', 인원: '두 명' })), '확인 필요'); // 예전에는 1명으로 확정
  assert.strictEqual(mails.length, 2);
  assert.ok(mails[1].body.startsWith("이손님님 (010-0000-0000)\n") && mails[1].body.includes("인원 칸을 읽지 못한 예약: '두 명'"));
});

test("'확인 필요' 줄은 정원 계산에 넣지 않고, 사장님이 숫자와 '확정'으로 고친 뒤에는 넣음", () => {
  const { ctx, sheets } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '두 명' }));                         // 확인 필요 (예전에는 1명으로 확정)
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '4' })), '확정');  // 0 + 4 <= 4
  const rows = sheets['예약목록'].rows;
  rows[2][7] = '취소'; rows[1][6] = 2; rows[1][7] = '확정';                    // 4명 예약은 취소, 첫 줄은 2명·확정으로 고침
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '3' })), '대기');  // 2 + 3 > 4
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '2' })), '확정');  // 2 + 2 <= 4
});

test("사장님이 '확인 필요' 줄의 인원 칸에 '3명'이라고 적고 '확정'으로 바꿔도 3명으로 세고, 알림에 NaN이 찍히지 않음 (독립 검토 재현)", () => {
  const { ctx, sheets, mails } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 인원: '2~3명' }));                                        // 확인 필요
  const rows = sheets['예약목록'].rows;
  rows[1][6] = '3명'; rows[1][7] = '확정';                                                    // 사장님이 손으로 고침
  rows.push([new Date(), '손수기', '010', '', '2026-12-05', '14:00', '', '확정']);            // 인원 칸이 빈 확정 줄은 예전처럼 0명, 알림 없음
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 인원: '1' })), '확정'); // 3 + 0 + 1 <= 4 (예전에는 NaN이라 대기)
  assert.ok(mails[mails.length - 1].body.endsWith('같은 시간 확정 인원: 4/4'), mails[mails.length - 1].body);
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 인원: '1' })), '대기'); // 4 + 1 > 4
  assert.ok(mails[mails.length - 1].body.endsWith('같은 시간 확정 인원: 4/4'), mails[mails.length - 1].body);
  assert.ok(!mails.some((m) => /NaN/.test(m.subject + m.body)));
});

test("확정 줄의 인원 칸을 끝내 읽지 못하면('2~3명') 0으로 세어 NaN을 막고, 그 시간의 새 예약은 대기로 받으며 사장님 알림에 어느 줄인지 적음", () => {
  const { ctx, sheets, mails } = makeEnv();
  ctx.onFormSubmit(answer(base));                                                             // 2명 확정 (시트 2번째 줄)
  ctx.onFormSubmit(answer({ ...base, 이름: '이손님', 인원: '2~3명' }));                         // 확인 필요 (3번째 줄)
  const rows = sheets['예약목록'].rows;
  rows[2][7] = '확정';                                                                        // 인원 칸은 그대로 두고 상태만 확정으로
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '박손님', 인원: '1' })), '대기');
  const body = mails[mails.length - 1].body;
  assert.ok(body.includes('같은 시간 확정 인원: 2/4'), body);
  assert.ok(body.endsWith("\n확정 줄의 인원 칸을 읽지 못함: 3번째 줄 '2~3명'\n그 줄의 인원을 알 수 없어 이 예약은 대기로 받았어요. 인원 칸을 숫자로 고쳐 주세요."), body);
  assert.ok(!mails.some((m) => /NaN/.test(m.subject + m.body)));
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 시간': '16:00', 인원: '4' })), '확정'); // 다른 시간은 그대로
  rows[2][6] = 1;                                                                             // 인원 칸을 숫자로 고침
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '최손님', 인원: '1' })), '확정'); // 2 + 1 + 1 <= 4
  assert.ok(!mails[mails.length - 1].body.includes('읽지 못함'));
});

// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
const last = (a) => a[a.length - 1];
const isFormula = (c) => !!(c && typeof c === 'object' && c.formula);

test("보안 F1: 이름·연락처·이메일이 '='로 시작해도 수식이 되지 않고, 숫자뿐인 연락처의 앞자리 0이 남음", () => {
  const { ctx, sheets } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '=TEXTJOIN(" / ",TRUE,C2:D500)', 연락처: '01012345678' })), '확정');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '=HYPERLINK("https://example.com","눌러 보세요")', 연락처: '=1+1', 인원: '2~3명' })), '확인 필요');
  const rows = sheets['예약목록'].rows;
  assert.ok(!rows.some((r) => r.some(isFormula)), '수식으로 저장된 칸이 있음');
  assert.strictEqual(rows[1][1], '=TEXTJOIN(" / ",TRUE,C2:D500)');
  assert.strictEqual(rows[1][2], '01012345678');                       // 숫자 1012345678이 아님
  assert.strictEqual(rows[2][1], '=HYPERLINK("https://example.com","눌러 보세요")');
  assert.strictEqual(rows[2][2], '=1+1');
});

test("보안 F1: 앞 공백·탭·전각 '＝'·'+'·'-'·'@'로 시작하는 글도 모두 같은 방식(앞에 ')으로 글자로 적음", () => {
  const { ctx, raw } = makeEnv();
  const texts = ['\t=1+1', '  =1+1', '＝1+1', '+1+1', '-1+1', '@SUM(1)', "'=1+1"];
  texts.forEach((t, i) => ctx.onFormSubmit(answer({ ...base, 이름: t, 연락처: t, '희망 시간': `${10 + i}:00` })));
  texts.forEach((t, i) => {
    const row = raw[i + 1];                                            // raw[0]은 머리글
    assert.strictEqual(row[1], "'" + t.trim(), JSON.stringify(t));
    assert.strictEqual(row[2], "'" + t.trim(), JSON.stringify(t));
  });
});

test("의도된 차이(2026-12-08): 평범한 예약도 글자 칸 다섯 개(이름·연락처·이메일·날짜·시간)는 앞에 '를 붙여 적고, 시트에 보이는 값은 그대로", () => {
  const { ctx, sheets, raw } = makeEnv();
  ctx.onFormSubmit(answer(base));
  assert.strictEqual(JSON.stringify(raw[1].slice(1)), JSON.stringify(["'김손님", "'010-0000-0000", "'guest@example.com", "'2026-12-05", "'14:00", 2, '확정']));
  assert.strictEqual(JSON.stringify(sheets['예약목록'].rows[1].slice(1)), JSON.stringify(['김손님', '010-0000-0000', 'guest@example.com', '2026-12-05', '14:00', 2, '확정']));
  ctx.onFormSubmit(answer({ ...base, 이메일: '', '희망 시간': '16:00' }));
  assert.strictEqual(raw[2][3], '');                                   // 빈칸에는 '만 넣지 않음
});

test("보안 F2: 받는 주소가 하나가 아니면(쉼표·세미콜론·빈칸·줄바꿈·주소가 아닌 글) '확인 필요'로 적고 사장님에게만 알림", () => {
  for (const bad of ['a@example.org,b@example.org', 'a@example.org;b@example.org', 'a@example.org b@example.org', 'a@example.org\nb@example.org', 'a@example.org, b@example.org', '없음', 'a@b', '김손님 <a@example.org>', 'a@@example.org']) {
    const { ctx, sheets, mails } = makeEnv();
    assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이메일: bad })), '확인 필요', bad);
    assert.strictEqual(sheets['예약목록'].rows[1][7], '확인 필요');
    assert.strictEqual(JSON.stringify(mails.map((m) => m.to)), JSON.stringify(['owner@example.com']), bad);
    assert.ok(mails[0].body.includes('자동으로 확정하지 않은 까닭: 메일 주소를 읽지 못했어요'), mails[0].body);
    assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이름: '다음손님', 인원: '4' })), '확정');   // 확인 필요 줄은 자리를 차지하지 않음
  }
  for (const good of ['guest@example.com', 'kim.son+shop@mail.example.co.kr', 'A_b-c@example.org']) {
    const { ctx, mails } = makeEnv();
    assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 이메일: good })), '확정', good);
    assert.strictEqual(mails[0].to, good);
  }
});

test('보안 F2: 하루 한도가 한 통만 남으면 사장님 알림에 쓰고, 손님 메일은 보내지 않은 것을 상태 칸 메모와 알림에 적음', () => {
  const { ctx, sheets, mails, left } = makeEnv({ quota: 1 });
  assert.strictEqual(ctx.onFormSubmit(answer(base)), '확정');
  assert.strictEqual(JSON.stringify(mails.map((m) => m.to)), JSON.stringify(['owner@example.com']));
  assert.ok(mails[0].body.endsWith('\n손님 메일: 오늘 보낼 수 있는 메일 수가 모자라 보내지 못함'), mails[0].body);
  assert.strictEqual(sheets['예약목록'].notes['2,8'], '손님 메일을 보내지 못했어요: 오늘 보낼 수 있는 메일 수가 모자라 보내지 못함');
  assert.strictEqual(left(), 0);
});

test('보안 F2: 한도가 0이면 예약 줄과 메모는 남기고 실행은 오류로 끝남(구글이 실패 알림을 보냄), 손님 메일이 실패해도 사장님 알림은 감', () => {
  const a = makeEnv({ quota: 0 });
  assert.throws(() => a.ctx.onFormSubmit(answer(base)), /too many times/);
  assert.strictEqual(a.sheets['예약목록'].rows[1][7], '확정');
  assert.ok(a.sheets['예약목록'].notes['2,8'].startsWith('손님 메일을 보내지 못했어요'));
  assert.strictEqual(a.mails.length, 0);
  const b = makeEnv({ fail: ['guest@example.com'] });
  assert.strictEqual(b.ctx.onFormSubmit(answer(base)), '확정');
  assert.strictEqual(JSON.stringify(b.mails.map((m) => m.to)), JSON.stringify(['owner@example.com']));
  assert.ok(b.mails[0].body.endsWith('\n손님 메일: 보내지 못함(메일 주소 확인)'), b.mails[0].body);
  assert.strictEqual(b.sheets['예약목록'].notes['2,8'], '손님 메일을 보내지 못했어요: 보내지 못함(메일 주소 확인)');
  const c = makeEnv();                                                 // 평범한 예약에는 메모도, 알림의 덧붙는 줄도 없음
  c.ctx.onFormSubmit(answer(base));
  assert.strictEqual(Object.keys(c.sheets['예약목록'].notes).length, 0);
  assert.ok(!c.mails[1].body.includes('손님 메일'));
});

test('보안 F2: 메일 제목·본문에 넣는 손님 글은 줄바꿈 없이 60자까지, 주소처럼 보이거나 30자를 넘는 글은 손님 메일에 싣지 않음', () => {
  const long = '가'.repeat(200);
  const { ctx, sheets, mails } = makeEnv();
  ctx.onFormSubmit(answer({ ...base, 이름: `김손님\n당첨 안내\t${long}`, 연락처: `010\n${long}` }));
  const [guest, owner] = mails;
  assert.ok(!/[\r\n\t]/.test(owner.subject) && owner.subject.length <= 110, owner.subject);
  assert.ok(owner.body.startsWith('김손님 당첨 안내 ' + '가'.repeat(50) + '님 (010 ' + '가'.repeat(56) + ')\n'), owner.body);
  assert.ok(guest.body.startsWith('고객님, ○○공방입니다.'), guest.body);          // 30자를 넘는 이름은 싣지 않음
  assert.strictEqual(sheets['예약목록'].rows[1][1], `김손님\n당첨 안내\t${long}`);  // 시트에는 적힌 그대로
  const e2 = makeEnv();
  e2.ctx.onFormSubmit(answer({ ...base, 이름: '당첨! http://example.net/x' }));
  const body = e2.mails[0].body;
  assert.ok(body.startsWith('고객님, ○○공방입니다.') && body.includes('날짜: 2026-12-05\n시간: 14:00\n') && !/example\.net/.test(body), body);
  const e3 = makeEnv();                                                // 평범한 글은 적은 그대로
  e3.ctx.onFormSubmit(answer({ ...base, 이름: 'J. Kim', '희망 날짜': '2026. 12. 5', '희망 시간': '오후 2:00' }));
  assert.ok(e3.mails[0].body.startsWith('J. Kim님, ○○공방입니다.\n\n예약이 확정됐어요.\n\n날짜: 2026. 12. 5\n시간: 오후 2:00\n인원: 2명'), e3.mails[0].body);
});

test("보안 F4: 지난 날짜, 달력에 없는 날짜, 읽지 못한 날짜, 너무 먼 날짜, 하루를 넘는 시간은 자동으로 확정하지 않고 '확인 필요'", () => {
  const cases = [['2026-11-30', '14:00', '지난 날짜예요'], ['2020-01-01', '14:00', '지난 날짜예요'], ['2026-13-45', '14:00', '달력에 없는 날짜예요'], ['2026-02-30', '14:00', '달력에 없는 날짜예요'],
    ['다음주 토요일', '14:00', '날짜를 읽지 못했어요'], ['', '14:00', '날짜를 읽지 못했어요'], ['9999-12-31', '14:00', '너무 먼 날짜예요'], ['2027-12-02', '14:00', '너무 먼 날짜예요'],
    ['2026-12-05', '25:99', '시간을 읽지 못했어요'], ['2026-12-05', '14:75', '시간을 읽지 못했어요'],
    ['2026-12-05 www.example.net 접속', '14:00', '날짜를 읽지 못했어요'], ['2026-12-05 ' + '가'.repeat(30), '14:00', '날짜를 읽지 못했어요'],
    ['2026-12-05', '14:00 https://example.net', '시간을 읽지 못했어요'], ['2026-12-05', '=IMPORTDATA("x")', '시간을 읽지 못했어요'], ['2026-12-05', '아무 때나 ' + '가'.repeat(30), '시간을 읽지 못했어요']];
  for (const [date, time, why] of cases) {
    const { ctx, sheets, mails } = makeEnv();
    assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': date, '희망 시간': time })), '확인 필요', `${date} ${time}`);
    assert.strictEqual(JSON.stringify(sheets['예약목록'].rows[1].slice(4)), JSON.stringify([date, time, 2, '확인 필요']));   // 인원은 숫자 그대로
    assert.strictEqual(JSON.stringify(mails.map((m) => m.to)), JSON.stringify(['owner@example.com']));
    assert.ok(mails[0].body.includes(`자동으로 확정하지 않은 까닭: ${why}`), mails[0].body);
  }
});

test('보안 F4: 오늘 날짜, 365일 뒤까지, 숫자가 없는 시간 글(오전반)은 예전처럼 받음', () => {
  const { ctx, sheets } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-01' })), '확정');   // 오늘
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2027-12-01' })), '확정');   // 365일 뒤
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-05 (토)', '희망 시간': '10:00~12:00 (2시간)', 인원: '4' })), '확정');   // 보기 글에 요일·끝 시각이 붙은 경우
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026. 12. 5', '희망 시간': '오전반', 인원: '3' })), '확정');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2026-12-05', '희망 시간': '오전반', 인원: '2' })), '대기');   // 같은 글자끼리 묶음
  assert.strictEqual(sheets['예약목록'].rows.length, 6);
  const far = makeEnv({ patch: (c) => c.replace('MAX_DAYS_AHEAD: 365', 'MAX_DAYS_AHEAD: 30') });
  assert.strictEqual(far.ctx.onFormSubmit(answer({ ...base, '희망 날짜': '2027-01-05' })), '확인 필요');
});

test("보안 F4: 인원이 네 자리 이상이면('1000', '999999999') 숫자로 읽지 않고 '확인 필요'", () => {
  const { ctx, sheets } = makeEnv();
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '999' })), '대기');             // 읽기는 하지만 정원을 넘음
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '1000' })), '확인 필요');
  assert.strictEqual(ctx.onFormSubmit(answer({ ...base, 인원: '9'.repeat(400) })), '확인 필요');
  assert.strictEqual(sheets['예약목록'].rows[2][6], '1000');
});

test('MAX_SEATS_PER_CONTACT: 기본(0)은 검사하지 않고, 숫자를 적으면 같은 연락처·메일로 확정된 앞으로의 자리가 그 수를 넘는 예약은 확인 필요', () => {
  const off = makeEnv();
  for (const t of ['10:00', '11:00', '14:00']) assert.strictEqual(off.ctx.onFormSubmit(answer({ ...base, '희망 시간': t, 인원: '4' })), '확정');
  const on = makeEnv({ patch: (c) => c.replace('MAX_SEATS_PER_CONTACT: 0', 'MAX_SEATS_PER_CONTACT: 4') });
  assert.strictEqual(on.ctx.onFormSubmit(answer({ ...base, '희망 시간': '10:00', 인원: '4' })), '확정');
  assert.strictEqual(on.ctx.onFormSubmit(answer({ ...base, '희망 시간': '11:00', 인원: '1' })), '확인 필요');                       // 같은 연락처
  assert.strictEqual(on.ctx.onFormSubmit(answer({ ...base, 연락처: '01099998888', '희망 시간': '11:00', 인원: '1' })), '확인 필요');  // 연락처는 달라도 같은 메일
  assert.ok(last(on.mails).body.includes('같은 연락처·메일 주소로 확정된 자리가 이미 4명이에요'), last(on.mails).body);
  assert.strictEqual(on.ctx.onFormSubmit(answer({ ...base, 연락처: '010-9999-8888', 이메일: 'other@example.com', '희망 시간': '11:00', 인원: '4' })), '확정');
});

test('GUEST_MAILS_PER_ADDRESS: 기본(0)은 검사하지 않고, 숫자를 적으면 같은 주소로 24시간 안에 그 수를 넘는 손님 메일은 보내지 않고 메모에 남김', () => {
  const off = makeEnv();
  for (const t of ['10:00', '11:00', '14:00', '16:00']) off.ctx.onFormSubmit(answer({ ...base, '희망 시간': t }));
  assert.strictEqual(off.mails.filter((m) => m.to === 'guest@example.com').length, 4);
  const on = makeEnv({ patch: (c) => c.replace('GUEST_MAILS_PER_ADDRESS: 0', 'GUEST_MAILS_PER_ADDRESS: 2') });
  for (const t of ['10:00', '11:00', '14:00']) assert.strictEqual(on.ctx.onFormSubmit(answer({ ...base, '희망 시간': t })), '확정');
  assert.strictEqual(on.mails.filter((m) => m.to === 'guest@example.com').length, 2);
  assert.ok(last(on.mails).body.endsWith('\n손님 메일: 같은 주소로 24시간 안에 2통을 넘어 보내지 않음'), last(on.mails).body);
  assert.ok(on.sheets['예약목록'].notes['4,8'].includes('2통을 넘어'));
});

console.log(`${n} passed`);
