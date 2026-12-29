/**
 * 수강권·회원권 횟수 자동 차감 (1편 '예약 확정 메일' 코드에 덧붙이는 파일)
 * 만드는 방법: https://dahae.superblog.kr/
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
  DEDUCT_STATUS: '확정',              // 이 상태인 지난 예약만 차감합니다. '출석'으로 바꾸면 사장님이 상태를 '출석'으로 고친 줄만 차감해요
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
  const got = book.getDataRange().getValues();                      // 접수 시각(첫 열)은 날짜 값으로 읽습니다
  let done = rows[0].indexOf('차감');
  if (done < 0) {
    done = rows[0].filter((h) => h !== '').length;
    book.getRange(1, done + 1).setValue('차감');
  }
  const passes = passSheet.getDataRange().getDisplayValues();
  let handled = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (r[PASS_COL.status] !== (PASS_CONFIG.DEDUCT_STATUS || '확정') || (r[done] || '') !== '') continue;
    const day = passDateKey_(r[PASS_COL.date]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) {                         // 날짜를 읽지 못한 줄은 지난 수업인지 알 수 없어 차감하지 않습니다
      book.getRange(i + 1, done + 1).setValue('확인 필요(날짜를 읽지 못함. 날짜 칸을 고친 뒤 이 칸을 지워 주세요)');
      handled++;
      continue;
    }
    if (day >= today) continue;                                     // 오늘 이후 수업은 아직
    if (passLate_(got[i][0], day)) {                                // 수업 날짜가 지난 뒤에 폼으로 들어온 예약은 차감하지 않습니다
      book.getRange(i + 1, done + 1).setValue('확인 필요(수업 날짜가 지난 뒤에 들어온 예약. 차감하려면 접수 시각 칸과 이 칸을 지워 주세요)');
      handled++;
      continue;
    }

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
        if (!passNotifyOwner_(`${pass[0]}님 수강권이 ${pass[6]}에 만료됐는데 ${r[PASS_COL.date]} 수업에 오셨어요. 재등록 안내가 필요해요.`)) note += ', 알림 메일은 보내지 못함';
      } else if (left < use) {
        note = `남은 횟수 부족(${left}회)`;
        if (!passNotifyOwner_(`${pass[0]}님 남은 횟수가 ${left}회라 ${r[PASS_COL.date]} 수업을 차감하지 못했어요. 재등록 안내가 필요해요.`)) note += ', 알림 메일은 보내지 못함';
      } else {
        const used = Number(pass[4] || 0) + use;
        const remain = left - use;
        note = `${use}회 차감(남은 ${remain}회)`;
        book.getRange(i + 1, done + 1).setValue(note);              // 차감 표시를 먼저 적습니다. 그래야 메일이 실패해도 다음 날 같은 예약으로 또 차감하지 않습니다
        passSheet.getRange(p + 1, 5).setValue(used);
        passSheet.getRange(p + 1, 6).setValue(remain);
        pass[4] = String(used); pass[5] = String(remain);
        let mailed = true;
        if (pass[2]) {
          try {
            MailApp.sendEmail(pass[2], `[${PASS_CONFIG.SHOP_NAME}] 수강권 ${remain}회 남았어요`, passBody_(pass[0], r[PASS_COL.date], use, remain, pass[6]));
          } catch (err) {
            mailed = false;                                         // 하루 한도를 다 썼거나 주소가 잘못된 경우
          }
        }
        if (remain === 0 && !passNotifyOwner_(`${pass[0]}님 수강권을 다 쓰셨어요(${pass[3]}회). 재등록 안내가 필요해요.`)) mailed = false;
        if (!mailed) note += ', 메일은 보내지 못함';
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

/** 사장님 알림을 보냅니다. 보냈으면 true, 못 보냈으면(하루 한도 등) false. 못 보내도 차감 기록은 그대로 남깁니다. */
function passNotifyOwner_(text) {
  try {
    MailApp.sendEmail(PASS_CONFIG.OWNER_EMAIL, `[수강권 알림] ${PASS_CONFIG.SHOP_NAME}`, text);
    return true;
  } catch (err) {
    return false;
  }
}

/** 접수 시각이 수업 날짜보다 뒤(다음 날 이후)면 true. 접수 시각이 비었거나 날짜 값이 아니면(사장님이 손으로 적은 줄) false. */
function passLate_(received, day) {
  if (!received || typeof received.getTime !== 'function') return false;
  return Utilities.formatDate(received, Session.getScriptTimeZone(), 'yyyy-MM-dd') > day;
}

/** 연락처는 숫자만 남기고 맨 앞 0을 떼어 비교합니다 (010-1234-5678 = 01012345678 = 시트가 숫자로 바꾼 1012345678) */
function passPhone_(s) {
  return String(s || '').replace(/[^0-9]/g, '').replace(/^0+/, '');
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
