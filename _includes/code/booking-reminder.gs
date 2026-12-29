/**
 * 예약 전날 저녁, 손님에게 알림 메일 (1편 '예약 확정 메일' 코드에 덧붙이는 파일)
 * 만드는 방법: https://dahae.superblog.kr/
 *
 * - 매일 저녁 '예약목록'에서 내일 날짜의 '확정' 예약을 찾아,
 * - 손님에게 내일 예약 알림 메일을 한 번만 보내고,
 * - '전날알림' 칸에 결과를 적습니다.
 * 같은 프로젝트의 다른 코드와 이름이 겹치지 않게 REMIND_ 로 시작합니다.
 */
const REMIND_CONFIG = {
  SHOP_NAME: '○○공방',           // 메일에 들어갈 가게 이름
  BOOKING_SHEET: '예약목록',       // 1편 코드가 쓰는 시트
  HOUR: 18,                        // 매일 몇 시대에 보낼지 (18이면 저녁 6~7시 사이)
  TIMEZONE: 'Asia/Seoul',
  GUIDE: '오시는 길: ○○역 2번 출구에서 걸어서 5분\n준비물: 편한 옷', // 손님에게 알려 줄 말 (필요 없으면 '')
};

// 예약목록 앞 8열은 1편·2편 공통: 접수 시각, 이름, 연락처, 이메일, 날짜, 시간, 인원, 상태.
const REMIND_COL = { name: 1, email: 3, date: 4, time: 5, people: 6, status: 7 };
const REMIND_HEADER = '전날알림';

/** 매일 저녁 실행됩니다 (setupReminderTrigger로 한 번 연결). 보낸 수와 못 보낸 수를 돌려줍니다. */
function sendReminders() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(REMIND_CONFIG.BOOKING_SHEET);
  if (!sheet) return { sent: 0, failed: 0 };
  const rows = sheet.getDataRange().getDisplayValues(); // 시트에 보이는 글자 그대로 읽기
  let col = rows[0].indexOf(REMIND_HEADER);
  if (col < 0) {
    col = rows[0].filter((h) => h !== '').length;
    sheet.getRange(1, col + 1).setValue(REMIND_HEADER);
  }
  const tomorrow = remindTomorrow_();
  let sent = 0;
  let failed = 0;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (r[REMIND_COL.status] !== '확정') continue;               // 대기·취소는 보내지 않음
    if (remindDateKey_(r[REMIND_COL.date]) !== tomorrow) continue;
    if ((r[col] || '') !== '') continue;                         // 이미 보냈거나 처리한 줄
    const email = (r[REMIND_COL.email] || '').trim();
    let note;
    if (!email) {
      note = '메일 주소 없음';
      failed++;
    } else if (email.length > 254 || !/^[^\s@,;<>"']+@[^\s@,;<>"']+\.[^\s@,;<>"']+$/.test(email)) {
      note = '보내지 못함(메일 주소 확인)';                          // 주소는 하나만: 쉼표·세미콜론·빈칸이 있거나 주소 모양이 아니면 보내지 않음
      failed++;
    } else if (MailApp.getRemainingDailyQuota() < 1) {
      break;                                                     // 오늘 보낼 수 있는 메일을 다 씀: 칸을 비워 둠
    } else {
      try {
        MailApp.sendEmail(email, `[${REMIND_CONFIG.SHOP_NAME}] 내일 예약을 알려 드려요`, remindBody_(r));
        note = '보냄';
        sent++;
      } catch (err) {
        note = '보내지 못함(메일 주소 확인)';
        failed++;
      }
    }
    sheet.getRange(i + 1, col + 1).setValue(note);
  }
  return { sent, failed };
}

/** 처음 한 번 실행하세요. 여러 번 눌러도 트리거는 하나만 남습니다. */
function setupReminderTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'sendReminders')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminders').timeBased().everyDays(1).atHour(REMIND_CONFIG.HOUR).inTimezone(REMIND_CONFIG.TIMEZONE).create();
}

function remindBody_(r) {
  const guide = REMIND_CONFIG.GUIDE ? `\n${REMIND_CONFIG.GUIDE}\n` : '';
  return `${remindText_(r[REMIND_COL.name], '고객')}님, ${REMIND_CONFIG.SHOP_NAME}입니다.\n내일 예약을 알려 드려요.\n\n` +
    `날짜: ${remindText_(r[REMIND_COL.date], remindDateKey_(r[REMIND_COL.date]))}\n시간: ${remindText_(r[REMIND_COL.time], '')}\n인원: ${remindText_(r[REMIND_COL.people], '')}명\n${guide}\n` +
    '못 오시게 되면 이 메일로 답장 주세요.';
}

/** 메일에 넣을 시트 글: 줄바꿈·탭은 빈칸으로. 30자를 넘거나 주소처럼 보이는 글(http, www, ://, @)은 싣지 않고 fallback을 씁니다. */
function remindText_(s, fallback) {
  const t = String(s === undefined || s === null ? '' : s).replace(/[\r\n\t\u2028\u2029]+/g, ' ').trim();
  return t.length <= 30 && !/https?:|www\.|:\/\/|@/i.test(t) ? t : fallback;
}

/** 서울 시각으로 내일 날짜 (YYYY-MM-DD) */
function remindTomorrow_() {
  const today = Utilities.formatDate(new Date(), REMIND_CONFIG.TIMEZONE, 'yyyy-MM-dd').split('-').map(Number);
  const d = new Date(Date.UTC(today[0], today[1] - 1, today[2] + 1));
  return d.toISOString().slice(0, 10);
}

/** '2026-12-05', '2026. 12. 5', '12/5/2026' 모양을 'YYYY-MM-DD'로 맞춥니다. */
function remindDateKey_(s) {
  const str = String(s);
  let m = str.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = str.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  return str.trim();
}
