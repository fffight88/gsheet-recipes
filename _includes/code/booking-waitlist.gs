/**
 * 예약 취소가 나면 대기 손님을 자동으로 확정으로 올리기 (1편 '예약 확정 메일' 코드에 덧붙이는 파일)
 * 만드는 방법: https://dahae.superblog.kr/
 *
 * - '예약목록'에서 상태를 '취소'로 바꾸면(또는 인원을 줄이면),
 * - 같은 날짜·시간의 '대기' 손님을 접수 순서대로 살펴 자리가 되는 손님을 '확정'으로 바꾸고,
 * - 그 손님에게 확정 메일을, 사장님에게 누가 올라갔는지 알림 메일을 보냅니다.
 * 같은 프로젝트의 다른 코드와 이름이 겹치지 않게 WAITLIST_ 로 시작합니다.
 */
const WAITLIST_CONFIG = {
  SHOP_NAME: '○○공방',           // 메일에 들어갈 가게 이름
  OWNER_EMAIL: '',                 // 비워 두면 이 스크립트를 설치한 구글 계정으로 알림을 보냅니다
  BOOKING_SHEET: '예약목록',       // 1편 코드가 쓰는 시트
  CAPACITY_PER_SLOT: 4,            // 같은 날짜·시간에 받는 최대 인원. 1편 CONFIG의 숫자와 똑같이 적으세요
  KEEP_ORDER: false,               // true면 앞 순번이 인원 때문에 못 들어갈 때 뒤 순번도 올리지 않습니다
  TIMEZONE: 'Asia/Seoul',
};

// 예약목록 앞 8열은 1편·2편 공통: 접수 시각, 이름, 연락처, 이메일, 날짜, 시간, 인원, 상태.
const WAITLIST_COL = { name: 1, phone: 2, email: 3, date: 4, time: 5, people: 6, status: 7 };

/** 예약목록을 고칠 때마다 실행됩니다 (setupWaitlistTrigger로 한 번 연결). 다른 탭을 고친 것은 넘어갑니다. */
function onWaitlistEdit(e) {
  if (e && e.range && e.range.getSheet().getName() !== WAITLIST_CONFIG.BOOKING_SHEET) return null;
  return promoteWaitlist();
}

/** 대기 손님 가운데 자리가 되는 손님을 확정으로 올립니다. 직접 실행해도 됩니다. 올린 수를 돌려줍니다. */
function promoteWaitlist() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);                                          // 연달아 고쳐도 한 번에 하나씩만 처리
  try {
    return waitlistRun_();
  } finally {
    SpreadsheetApp.flush();                                      // 바꾼 상태를 시트에 다 적은 뒤 잠금을 풉니다
    lock.releaseLock();
  }
}

function waitlistRun_() {
  const cfg = WAITLIST_CONFIG;
  const sheet = SpreadsheetApp.getActive().getSheetByName(cfg.BOOKING_SHEET);
  if (!sheet) throw new Error(`'${cfg.BOOKING_SHEET}' 탭이 없어요.`);
  const rows = sheet.getDataRange().getDisplayValues();          // 시트에 보이는 글자 그대로 읽기
  const today = Utilities.formatDate(new Date(), cfg.TIMEZONE, 'yyyy-MM-dd');

  // 날짜·시간(회차)마다 확정 인원과 대기 줄을 모읍니다. 대기 줄은 시트 순서(접수 순서)대로입니다.
  const slots = {};
  const unread = [];                                             // 인원 칸을 숫자로 읽지 못한 줄(올리지 않고 사장님 알림에 적음)
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const status = String(r[WAITLIST_COL.status]).trim();
    if (status !== '확정' && status !== '대기') continue;
    const date = waitlistDateKey_(r[WAITLIST_COL.date]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date < today) continue; // 지난 날짜, 못 읽은 날짜는 건드리지 않음
    const key = `${date} ${waitlistTimeKey_(r[WAITLIST_COL.time])}`;
    const s = slots[key] || (slots[key] = { confirmed: 0, waiting: [] });
    const people = waitlistPeople_(r[WAITLIST_COL.people]);
    if (people === null) unread.push(`- 시트 ${i + 1}번째 줄 ${waitlistText_(r[WAITLIST_COL.name])}님 (${status}): '${waitlistText_(r[WAITLIST_COL.people])}'`);
    if (status === '대기') s.waiting.push(i);
    else if (people === null) s.blocked = true;                  // 확정 인원을 셀 수 없는 회차는 아무도 올리지 않음
    else s.confirmed += people;
  }

  const lines = [];
  let promoted = 0;
  let stopped = false;
  Object.keys(slots).sort().forEach((key) => {
    const s = slots[key];
    if (s.blocked) return;
    for (const i of s.waiting) {
      const r = rows[i];
      const people = waitlistPeople_(r[WAITLIST_COL.people]);
      if (people === null || s.confirmed + people > cfg.CAPACITY_PER_SLOT) { // 인원을 읽지 못했거나 이 손님이 들어갈 자리는 없음
        if (cfg.KEEP_ORDER) break;
        continue;
      }
      const email = String(r[WAITLIST_COL.email] || '').trim();
      // 손님 메일과 사장님 알림을 보낼 몫이 남아 있을 때만 올립니다(알리지 못할 확정은 만들지 않음).
      if (MailApp.getRemainingDailyQuota() < (email ? 2 : 1)) { stopped = true; break; }
      sheet.getRange(i + 1, WAITLIST_COL.status + 1).setValue('확정');
      s.confirmed += people;
      promoted++;
      let note;
      if (!email) {
        note = '메일 주소가 없어요. 직접 연락해 주세요';
      } else if (email.length > 254 || !/^[^\s@,;<>"']+@[^\s@,;<>"']+\.[^\s@,;<>"']+$/.test(email)) {
        note = '확정 메일을 보내지 못했어요(메일 주소 확인). 직접 연락해 주세요'; // 주소는 하나만: 쉼표·세미콜론·빈칸이 있으면 보내지 않음
      } else {
        try {
          MailApp.sendEmail(email, `[${cfg.SHOP_NAME}] 자리가 나서 예약이 확정됐어요`, waitlistBody_(r, people));
          note = '확정 메일 보냄';
        } catch (err) {
          note = '확정 메일을 보내지 못했어요(메일 주소 확인). 직접 연락해 주세요';
        }
      }
      lines.push(`- ${waitlistText_(r[WAITLIST_COL.date])} ${waitlistText_(r[WAITLIST_COL.time])} ${waitlistText_(r[WAITLIST_COL.name])}님 ${people}명 (${waitlistText_(r[WAITLIST_COL.phone])}): ${note}`);
    }
  });

  if ((promoted || stopped) && MailApp.getRemainingDailyQuota() >= 1) {
    const body = [];
    if (promoted) body.push('취소로 난 자리에 대기 손님을 확정으로 올렸어요.', '', ...lines);
    if (stopped) body.push(promoted ? '' : '자리가 난 대기 손님이 있어요.', '오늘 보낼 수 있는 메일 수가 모자라 올리지 않은 대기 손님이 있어요. 내일 promoteWaitlist를 실행해 주세요.');
    if (unread.length) body.push('', '인원 칸을 숫자로 읽지 못한 줄이 있어요. 그 줄은 올리지 않았고, 확정 줄을 읽지 못한 회차는 자리를 셀 수 없어 아무도 올리지 않았어요. 인원 칸을 숫자로 고쳐 주세요.', ...unread);
    MailApp.sendEmail(cfg.OWNER_EMAIL || Session.getEffectiveUser().getEmail(), `[${cfg.SHOP_NAME}] 대기 → 확정 ${promoted}건`, body.join('\n'));
  }
  const result = { promoted, stopped };
  if (unread.length) result.unread = unread.length;
  return result;
}

/** 처음 한 번 실행하세요. 여러 번 눌러도 트리거는 하나만 남습니다. */
function setupWaitlistTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'onWaitlistEdit')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onWaitlistEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
}

function waitlistBody_(r, people) {
  const guest = (s, fallback) => { const t = waitlistText_(s); return t.length <= 30 && !/https?:|www\.|:\/\/|@/i.test(t) ? t : fallback; }; // 긴 글, 주소처럼 보이는 글은 손님 메일에 싣지 않음
  return `${guest(r[WAITLIST_COL.name], '고객')}님, ${WAITLIST_CONFIG.SHOP_NAME}입니다.\n\n` +
    '기다려 주셔서 고맙습니다. 자리가 나서 예약이 확정됐어요.\n\n' +
    `날짜: ${guest(r[WAITLIST_COL.date], waitlistDateKey_(r[WAITLIST_COL.date]))}\n시간: ${guest(r[WAITLIST_COL.time], waitlistTimeKey_(r[WAITLIST_COL.time]))}\n인원: ${people}명\n\n` +
    '못 오시게 되면 이 메일로 답장 주세요.';
}

/** 메일에 넣을 시트 글: 줄바꿈·탭을 빈칸으로 바꾸고 60자까지만 씁니다. */
function waitlistText_(s) {
  return String(s === undefined || s === null ? '' : s).replace(/[\r\n\t\u2028\u2029]+/g, ' ').trim().slice(0, 60);
}

/** 인원 칸(1편과 같은 기준): 비었으면 1명, '3'·'3명'처럼 정수(+ 명·인·분·사람)면 그 수. '2~3명', '두 명' 같은 그 밖의 글은 숫자를 이어 붙이지 않고 null(읽지 못함). */
function waitlistPeople_(v) {
  const text = String(v === undefined || v === null ? '' : v).trim();
  const m = text.match(/^(\d+)\s*(?:명|인|분|사람)?$/);
  return text === '' ? 1 : m && Number(m[1]) >= 1 ? Number(m[1]) : null;
}

/** '2026-12-05', '2026. 12. 5', '12/5/2026' 모양을 'YYYY-MM-DD'로 맞춥니다. */
function waitlistDateKey_(s) {
  const str = String(s);
  let m = str.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = str.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  return str.trim();
}

/** '14:00', '오후 2:00', '14시'를 'HH:MM'으로 맞춥니다(1편과 같은 기준). */
function waitlistTimeKey_(s) {
  const str = String(s);
  const t = str.match(/(\d{1,2})(?:\s*[:시]\s*(\d{1,2}))?/);
  if (!t) return str.trim();
  let h = Number(t[1]);
  if (/오후|PM/i.test(str) && h < 12) h += 12;
  if (/오전|AM/i.test(str) && h === 12) h = 0;
  return `${String(h).padStart(2, '0')}:${String(t[2] || 0).padStart(2, '0')}`;
}
