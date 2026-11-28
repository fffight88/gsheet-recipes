/**
 * 수강권·회원권 횟수 자동 차감 (1편 '예약 확정 메일' 코드에 덧붙이는 파일)
 * 레시피: https://dahae.superblog.kr/
 *
 * - '수강권' 시트에 손님별 총 횟수·만료일을 적어 두면,
 * - 매일 밤 날짜가 지난 '확정' 예약을 찾아 1회씩 차감하고,
 * - 손님에게 남은 횟수를, 다 쓰거나 만료되면 사장님에게 재등록 알림을 보냅니다.
 * 같은 프로젝트의 1편 코드와 이름이 겹치지 않게 PASS_ 로 시작합니다.
 */
const PASS_CONFIG = {
  SHOP_NAME: '○○공방',              // 메일에 들어갈 가게 이름
  OWNER_EMAIL: 'owner@example.com',  // 재등록 알림을 받을 사장님 메일
  BOOKING_SHEET: '예약목록',          // 1편 코드가 쓰는 시트
  PASS_SHEET: '수강권',               // 수강권 시트 (없으면 자동으로 만듭니다)
  PER_PERSON: false,                  // true면 예약 인원만큼 차감 (가족이 한 수강권을 같이 쓸 때)
};

const PASS_HEADER = ['이름', '연락처', '이메일', '총 횟수', '사용', '남은 횟수', '만료일', '메모'];
// 예약목록 앞 8열은 1편·2편 공통: 접수 시각, 이름, 연락처, 이메일, 날짜, 시간, 인원, 상태.
// 차감 결과는 '차감' 머리글 열에 씁니다 (없으면 맨 끝에 만듭니다 — 2편의 '일정ID' 열은 건드리지 않음).
const PASS_COL = { name: 1, phone: 2, email: 3, date: 4, time: 5, people: 6, status: 7 };

/** 매일 밤 실행됩니다 (setupPassTrigger로 한 번 연결). 처리한 예약 수를 돌려줍니다. */
function deductPasses() {
  const ss = SpreadsheetApp.getActive();
  const book = ss.getSheetByName(PASS_CONFIG.BOOKING_SHEET);
  if (!book) return 0;
  const passSheet = passSheet_(ss);
  const today = passToday_();
  const rows = book.getDataRange().getDisplayValues();
  let done = rows[0].indexOf('차감');
  if (done < 0) {
    done = rows[0].filter((h) => h !== '').length;
    book.getRange(1, done + 1).setValue('차감');
  }
  const passes = passSheet.getDataRange().getDisplayValues();
  let handled = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (r[PASS_COL.status] !== '확정' || (r[done] || '') !== '') continue;
    if (passDateKey_(r[PASS_COL.date]) >= today) continue;          // 오늘 이후 수업은 아직

    const p = passes.findIndex((x, k) => k > 0 && passPhone_(x[1]) === passPhone_(r[PASS_COL.phone]) && passPhone_(x[1]) !== '');
    let note;
    if (p < 0) {
      note = '수강권 없음';
    } else {
      const pass = passes[p];
      const expired = pass[6] && passDateKey_(pass[6]) < passDateKey_(r[PASS_COL.date]);
      const left = Number(pass[5] || 0);
      const use = PASS_CONFIG.PER_PERSON ? Math.max(1, Number(r[PASS_COL.people] || 1)) : 1;
      if (expired) {
        note = '만료된 수강권';
        passNotifyOwner_(`${pass[0]}님 수강권이 ${pass[6]}에 만료됐는데 ${r[PASS_COL.date]} 수업에 오셨어요. 재등록 안내가 필요해요.`);
      } else if (left < use) {
        note = `남은 횟수 부족(${left}회)`;
        passNotifyOwner_(`${pass[0]}님 남은 횟수가 ${left}회라 ${r[PASS_COL.date]} 수업을 차감하지 못했어요. 재등록 안내가 필요해요.`);
      } else {
        const used = Number(pass[4] || 0) + use;
        const remain = left - use;
        passSheet.getRange(p + 1, 5).setValue(used);
        passSheet.getRange(p + 1, 6).setValue(remain);
        pass[4] = String(used); pass[5] = String(remain);
        note = `${use}회 차감(남은 ${remain}회)`;
        if (pass[2]) MailApp.sendEmail(pass[2], `[${PASS_CONFIG.SHOP_NAME}] 수강권 ${remain}회 남았어요`, passBody_(pass[0], r[PASS_COL.date], use, remain, pass[6]));
        if (remain === 0) passNotifyOwner_(`${pass[0]}님 수강권을 다 쓰셨어요(${pass[3]}회). 재등록 안내가 필요해요.`);
      }
    }
    book.getRange(i + 1, done + 1).setValue(note);
    handled++;
  }
  return handled;
}

/** 처음 한 번만 실행: 매일 밤 11시에 deductPasses가 돌게 연결합니다. */
function setupPassTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'deductPasses')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('deductPasses').timeBased().everyDays(1).atHour(23).create();
}

function passSheet_(ss) {
  let s = ss.getSheetByName(PASS_CONFIG.PASS_SHEET);
  if (!s) {
    s = ss.insertSheet(PASS_CONFIG.PASS_SHEET);
    s.appendRow(PASS_HEADER);
  }
  return s;
}

function passBody_(name, date, use, remain, until) {
  let msg = `${name}님, ${PASS_CONFIG.SHOP_NAME}입니다.\n\n${date} 수업으로 수강권 ${use}회를 차감했어요.\n남은 횟수: ${remain}회\n`;
  if (until) msg += `사용 기한: ${until}\n`;
  if (remain === 1) msg += '\n다음 수업이 마지막 회차예요. 재등록을 원하시면 이 메일로 답장 주세요.\n';
  if (remain === 0) msg += '\n수강권을 모두 사용하셨어요. 재등록을 원하시면 이 메일로 답장 주세요.\n';
  return msg;
}

function passNotifyOwner_(text) {
  MailApp.sendEmail(PASS_CONFIG.OWNER_EMAIL, `[수강권 알림] ${PASS_CONFIG.SHOP_NAME}`, text);
}

/** 연락처는 숫자만 남겨 비교합니다 (010-1234-5678 = 01012345678) */
function passPhone_(s) {
  return String(s || '').replace(/[^0-9]/g, '');
}

/** 오늘 날짜 'YYYY-MM-DD' (스크립트 시간대 기준) */
function passToday_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/** '2026. 12. 5', '2026-12-05', '12/5/2026'을 'YYYY-MM-DD'로 맞춥니다 (시트가 날짜로 바꿔 보여 줘도 비교되게) */
function passDateKey_(s) {
  const str = String(s);
  let m = str.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = str.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  return str.trim();
}
