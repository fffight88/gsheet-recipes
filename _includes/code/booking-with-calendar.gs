/**
 * 구글폼 예약 → 확정/대기 메일 + 확정 예약을 구글 캘린더에 자동 등록
 * 만드는 방법: https://dahae.superblog.kr/
 *
 * 1편(예약 확인 메일)의 코드를 이 코드로 통째로 바꾸면 됩니다.
 * 폼 질문 제목은 FIELDS와 똑같아야 합니다.
 */
const CONFIG = {
  SHOP_NAME: '○○공방',
  OWNER_EMAIL: 'owner@example.com',
  SHEET_NAME: '예약목록',
  CAPACITY_PER_SLOT: 4,
  CALENDAR_ID: '',          // 비워 두면 내 기본 캘린더. 따로 만든 캘린더면 설정의 '캘린더 ID'를 넣으세요
  SLOT_MINUTES: 120,        // 수업 한 타임 길이(분)
  MAX_DAYS_AHEAD: 365,                  // 오늘부터 며칠 뒤 날짜까지 자동으로 받을지. 더 먼 날짜와 지난 날짜는 '확인 필요'로 두고 사장님에게만 알립니다
  MAX_SEATS_PER_CONTACT: 0,             // 같은 연락처·메일 주소로 확정해 둘 수 있는 앞으로의 자리 수. 넘는 예약은 '확인 필요'. 0이면 검사하지 않습니다
  GUEST_MAILS_PER_ADDRESS: 0,           // 같은 메일 주소로 24시간 안에 보내는 손님 메일 수. 넘으면 보내지 않고 사장님에게 알립니다. 0이면 검사하지 않습니다
};

const FIELDS = {
  name: '이름',
  phone: '연락처',
  email: '이메일',
  date: '희망 날짜',
  time: '희망 시간',
  people: '인원',
};

const HEADER = ['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태', '일정ID'];
const COL = { date: 5, time: 6, people: 7, status: 8, eventId: 9 }; // 1부터 센 열 번호

function onFormSubmit(e) {
  const v = readAnswers_(e.namedValues);
  const sheet = getSheet_();
  if (v.people === null) return needsCheck_(sheet, v); // 인원 칸을 읽지 못한 예약은 자동으로 확정하지 않습니다
  const why = notBookable_(v) || tooManySeats_(sheet, v);
  if (why) return needsCheck_(sheet, v, why);          // 주소가 하나가 아닌 메일 칸, 지난 날짜, 읽지 못한 날짜·시간도 자동으로 확정하지 않습니다
  const unread = []; // 같은 시간 확정 줄 가운데 인원 칸을 읽지 못한 줄
  const booked = countPeople_(sheet, v.date, v.time, unread);
  const status = !unread.length && booked + v.people <= CONFIG.CAPACITY_PER_SLOT ? '확정' : '대기';

  // 글자 칸은 text_로 앞에 ' 를 붙여 적습니다: 날짜·시간이 날짜 값으로 바뀌지 않고, 손님이 적은 글이 수식으로 실행되지 않습니다 (' 는 시트에 안 보임)
  sheet.appendRow([new Date(), text_(v.name), text_(v.phone), text_(v.email), text_(v.date), text_(v.time), v.people, status, '']);
  const row = sheet.getLastRow();

  if (status === '확정') {
    const id = createEvent_(v);
    if (id) sheet.getRange(row, COL.eventId).setValue(id);
  }

  const m = forMail_(v);
  const guest = sendGuestMail_(sheet, v, status);      // 보내지 못했으면 그 까닭(보냈거나 주소가 없으면 '')
  if (guest) noteMailFail_(sheet, guest);
  MailApp.sendEmail(
    CONFIG.OWNER_EMAIL,
    `[새 예약·${status}] ${m.date} ${m.time} ${m.name} ${v.people}명`,
    `${m.name}님 (${m.phone})\n${m.date} ${m.time}, ${v.people}명\n상태: ${status}` +
      (unread.length ? `\n확정 줄의 인원 칸을 읽지 못함: ${unread.join(', ')}\n그 줄의 인원을 알 수 없어 이 예약은 대기로 받았어요. 인원 칸을 숫자로 고쳐 주세요.` : '') +
      (guest ? `\n손님 메일: ${guest}` : '')
  );
  return status;
}

/**
 * 시트를 손으로 고친 뒤 실행하세요 (또는 하루 한 번 시간 트리거로).
 * - 상태가 '확정'인데 일정이 없으면 만들고
 * - 상태가 '취소'인데 일정이 남아 있으면 지웁니다.
 */
function syncCalendar() {
  const sheet = getSheet_();
  const rows = sheet.getDataRange().getDisplayValues(); // 시트에 보이는 글자 그대로 읽기
  let created = 0;
  let removed = 0;
  const seen = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const status = r[COL.status - 1];
    let id = r[COL.eventId - 1];
    const copied = id !== '' && seen[id] === true;        // 위 줄과 같은 일정ID: 줄을 복사해 붙인 것이라 이 줄의 일정이 아닙니다
    if (id !== '') seen[id] = true;
    if (copied) id = '';
    if (status === '확정' && !id) {
      const newId = createEvent_({ name: r[1], phone: r[2], date: r[COL.date - 1], time: r[COL.time - 1], people: peopleCell_(r[COL.people - 1]) === null ? '?' : peopleCell_(r[COL.people - 1]) }); // 인원 칸을 읽지 못하면 제목에 '?명'
      if (newId) {
        sheet.getRange(i + 1, COL.eventId).setValue(newId);
        created++;
      }
    } else if (status === '취소' && copied) {
      sheet.getRange(i + 1, COL.eventId).setValue('');      // 남의 일정은 지우지 않고 칸만 비웁니다
    } else if (status === '취소' && id) {
      const ev = getCalendar_().getEventById(id);
      if (ev) ev.deleteEvent();
      sheet.getRange(i + 1, COL.eventId).setValue('');
      removed++;
    }
  }
  return { created, removed };
}

function setupTrigger() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'onFormSubmit')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
}

function createEvent_(v) {
  const start = parseDateTime_(v.date, v.time);
  if (!start) return '';
  const end = new Date(start.getTime() + CONFIG.SLOT_MINUTES * 60 * 1000);
  const ev = getCalendar_().createEvent(`${v.name} ${v.people}명`, start, end, {
    description: `연락처: ${v.phone}\n예약 시트에서 자동 등록`,
  });
  return ev.getId();
}

function getCalendar_() {
  return CONFIG.CALENDAR_ID ? CalendarApp.getCalendarById(CONFIG.CALENDAR_ID) : CalendarApp.getDefaultCalendar();
}

/** 날짜·시간 글자를 Date로 바꿉니다. 읽는 모양은 dateKey_, timeKey_ 설명 참고. */
function parseDateTime_(date, time) {
  const d = dateKey_(date).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const t = timeKey_(time).match(/^(\d{2}):(\d{2})$/);
  if (!d || !t) return null;
  return new Date(Number(d[1]), Number(d[2]) - 1, Number(d[3]), Number(t[1]), Number(t[2]));
}

/**
 * 손님이 적은 글자를 시트에 글자 그대로 적습니다. 앞에 ' 를 붙이면 '=', '+', '-', '@'로 시작하는 글이 수식으로 실행되지 않고
 * '010…'의 앞자리 0도 남습니다(' 는 시트에 안 보임). 빈칸에는 아무것도 넣지 않습니다.
 */
function text_(s) {
  const t = String(s === undefined || s === null ? '' : s);
  return t === '' ? '' : "'" + t;
}

/** 메일 제목·본문에 넣을 손님 글: 줄바꿈·탭을 빈칸으로 바꾸고 60자까지만 씁니다. 시트에는 적힌 그대로 남습니다. */
function forMail_(v) {
  const cut = (s) => String(s === undefined || s === null ? '' : s).replace(/[\r\n\t\u2028\u2029]+/g, ' ').trim().slice(0, 60);
  return { name: cut(v.name), phone: cut(v.phone), email: cut(v.email), date: cut(v.date), time: cut(v.time), people: v.people, peopleText: cut(v.peopleText) };
}

/** 손님 메일에만 쓰는 글: 30자를 넘거나 주소처럼 보이는 글(http, www, ://, @)은 싣지 않고 fallback을 씁니다(가게 이름으로 광고·피싱 문구가 나가지 않게). */
function forGuest_(text, fallback) {
  return text.length <= 30 && !/https?:|www\.|:\/\/|@/i.test(text) ? text : fallback;
}

/** 받는 주소는 하나만: 쉼표·세미콜론·빈칸·줄바꿈·꺾쇠·따옴표가 있거나 @가 하나가 아니면 주소로 보지 않습니다. */
function oneAddress_(s) {
  return s.length <= 254 && /^[^\s@,;<>"']+@[^\s@,;<>"']+\.[^\s@,;<>"']+$/.test(s);
}

/**
 * 자동으로 확정하면 안 되는 예약이면 그 까닭을, 받아도 되면 ''을 돌려줍니다.
 * 주소가 하나가 아닌 메일 칸, 읽지 못한 날짜, 달력에 없는 날짜, 지난 날짜, MAX_DAYS_AHEAD보다 먼 날짜, 24시·60분을 넘는 시간,
 * 날짜·시간 칸에 적힌 긴 글(30자 초과)이나 주소처럼 보이는 글, '=', '+', '-', '@'로 시작하는 시간 글.
 * 숫자가 없는 짧은 시간 글('오전반')은 예전처럼 같은 글자끼리 묶어 받습니다.
 */
function notBookable_(v) {
  if (v.email !== '' && !oneAddress_(v.email)) return '메일 주소를 읽지 못했어요(주소는 하나만 적을 수 있어요)';
  const junk = (s) => s.length > 30 || /https?:|www\.|:\/\/|@/i.test(s);
  const d = dateKey_(v.date).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!d || junk(v.date)) return '날짜를 읽지 못했어요';
  const day = new Date(Number(d[1]), Number(d[2]) - 1, Number(d[3]));
  if (day.getMonth() !== Number(d[2]) - 1 || day.getDate() !== Number(d[3])) return '달력에 없는 날짜예요';
  const t = timeKey_(v.time).match(/^(\d{2}):(\d{2})$/);
  if (junk(v.time) || /^[=+\-@]/.test(v.time) || (t && (Number(t[1]) > 23 || Number(t[2]) > 59))) return '시간을 읽지 못했어요';
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  if (day.getTime() < today.getTime()) return '지난 날짜예요';
  if (Math.round((day.getTime() - today.getTime()) / 86400000) > (CONFIG.MAX_DAYS_AHEAD || 365)) return '너무 먼 날짜예요';
  return '';
}

/** 같은 연락처나 메일 주소로 이미 확정된 앞으로의 자리와 이번 인원의 합이 MAX_SEATS_PER_CONTACT를 넘으면 그 까닭을 돌려줍니다(0이면 검사하지 않음). */
function tooManySeats_(sheet, v) {
  const max = CONFIG.MAX_SEATS_PER_CONTACT || 0;
  if (!max) return '';
  const digits = (s) => String(s).replace(/[^0-9]/g, '').replace(/^0+/, '');
  const n = new Date();
  const today = `${n.getFullYear()}-${String(n.getMonth() + 1).padStart(2, '0')}-${String(n.getDate()).padStart(2, '0')}`;
  const col = { phone: HEADER.indexOf('연락처'), email: HEADER.indexOf('이메일'), date: HEADER.indexOf('날짜'), people: HEADER.indexOf('인원'), status: HEADER.indexOf('상태') };
  const held = sheet.getDataRange().getDisplayValues().slice(1)
    .filter((r) => r[col.status] === '확정' && dateKey_(r[col.date]) >= today &&
      ((digits(v.phone) !== '' && digits(r[col.phone]) === digits(v.phone)) || (v.email !== '' && String(r[col.email]).toLowerCase() === v.email.toLowerCase())))
    .reduce((sum, r) => sum + (peopleCell_(r[col.people]) || 0), 0);
  return held + v.people > max ? `같은 연락처·메일 주소로 확정된 자리가 이미 ${held}명이에요` : '';
}

/**
 * 손님 메일을 보냅니다. 보냈거나 주소를 적지 않았으면 ''을, 보내지 못했으면 그 까닭을 돌려줍니다(시트 메모와 사장님 알림에 적음).
 * 하루 한도가 한 통만 남았으면 사장님 알림 몫으로 남깁니다. 보내지 못해도 예약은 시트에 그대로 있습니다.
 */
function sendGuestMail_(sheet, v, status) {
  if (!v.email) return '';
  const limit = CONFIG.GUEST_MAILS_PER_ADDRESS || 0;
  if (limit) {
    const since = Date.now() - 24 * 60 * 60 * 1000;
    const col = HEADER.indexOf('이메일');
    const same = sheet.getDataRange().getValues().slice(1).filter((r) =>
      String(r[col]).toLowerCase() === v.email.toLowerCase() && r[0] && typeof r[0].getTime === 'function' && r[0].getTime() >= since).length;
    if (same > limit) return `같은 주소로 24시간 안에 ${limit}통을 넘어 보내지 않음`;
  }
  if (MailApp.getRemainingDailyQuota() < 2) return '오늘 보낼 수 있는 메일 수가 모자라 보내지 못함';
  try {
    MailApp.sendEmail(v.email, subjectFor_(status), bodyFor_(status, v));
    return '';
  } catch (err) {
    return '보내지 못함(메일 주소 확인)';
  }
}

/** 손님 메일을 보내지 못한 예약: 방금 적은 줄의 상태 칸에 메모(칸 귀퉁이의 세모)를 남깁니다. */
function noteMailFail_(sheet, why) {
  sheet.getRange(sheet.getLastRow(), HEADER.indexOf('상태') + 1).setNote(`손님 메일을 보내지 못했어요: ${why}`);
}

function readAnswers_(nv) {
  const get = (key) => ((nv[FIELDS[key]] || [''])[0] || '').toString().trim();
  // 인원: 비어 있으면 1명, '3'·'3명'·'3 인'처럼 정수(+ 명·인·분·사람)면 그 수.
  // '2~3명', '어른 2 아이 1', '두 명' 같은 그 밖의 글은 숫자를 이어 붙이지 않고 null로 둡니다(→ '확인 필요').
  const text = get('people');
  const m = text.match(/^(\d+)\s*(?:명|인|분|사람)?$/);
  return {
    name: get('name'),
    phone: get('phone'),
    email: get('email'),
    date: get('date'),
    time: get('time'),
    people: text === '' ? 1 : m && m[1].length <= 3 && Number(m[1]) >= 1 ? Number(m[1]) : null, // 1~999명만 숫자로 읽습니다
    peopleText: text,
  };
}

/**
 * 인원 칸을 읽지 못한 예약: 확정·대기를 정하지 않고 상태를 '확인 필요'로 적은 뒤 사장님에게만 알립니다.
 * 손님에게는 메일을 보내지 않고, '확정'이 아니라서 정원 계산에도 들어가지 않습니다.
 * why가 있으면(메일 주소, 날짜·시간, 한 연락처의 자리 수) 인원은 읽은 숫자로 적고 알림에 그 까닭을 적습니다.
 */
function needsCheck_(sheet, v, why) {
  const status = '확인 필요';
  const m = forMail_(v);
  const row = [new Date(), text_(v.name), text_(v.phone), text_(v.email), text_(v.date), text_(v.time), why ? v.people : text_(v.peopleText), status];
  while (row.length < HEADER.length) row.push('');
  sheet.appendRow(row);
  MailApp.sendEmail(
    CONFIG.OWNER_EMAIL,
    `[새 예약·${status}] ${m.date} ${m.time} ${m.name}`,
    `${m.name}님 (${m.phone}${m.email ? ', ' + m.email : ''})\n${m.date} ${m.time}\n상태: ${status}\n` +
      (why ? `자동으로 확정하지 않은 까닭: ${why}\n손님에게 메일도 보내지 않았어요. 손님에게 확인한 뒤 시트에서 고치고 상태를 '확정'이나 '대기'로 바꿔 주세요.`
        : `인원 칸을 읽지 못한 예약: '${m.peopleText}'\n` +
        "자동으로 확정하지 않았고 손님에게 메일도 보내지 않았어요. 손님에게 인원을 확인한 뒤 시트의 인원 칸을 숫자로, 상태를 '확정'이나 '대기'로 고쳐 주세요.")
  );
  return status;
}

function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    sheet.appendRow(HEADER);
  }
  return sheet;
}

/**
 * 같은 날짜·시간에 이미 '확정'된 인원 합계 (시트에 보이는 값으로 비교).
 * 인원 칸을 읽지 못한 확정 줄은 0으로 세고(합계가 NaN이 되지 않게) unread에 '몇 번째 줄 '적힌 글''로 적습니다.
 */
function countPeople_(sheet, date, time, unread) {
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  return rows.reduce((sum, r, i) => {
    if (dateKey_(r[COL.date - 1]) !== dateKey_(date) || timeKey_(r[COL.time - 1]) !== timeKey_(time) || r[COL.status - 1] !== '확정') return sum;
    const n = peopleCell_(r[COL.people - 1]);
    if (n === null && unread) unread.push(`${i + 2}번째 줄 '${r[COL.people - 1]}'`);
    return sum + (n === null ? 0 : n);
  }, 0);
}

/** 시트의 인원 칸 읽기: 숫자면 그 수(빈칸은 0), '3명'처럼 정수 + 명·인·분·사람이면 그 수, 그 밖의 글('2~3명')은 null. */
function peopleCell_(text) {
  const s = String(text === undefined || text === null ? '' : text).trim();
  if (isFinite(Number(s))) return Number(s);
  const m = s.match(/^(\d+)\s*(?:명|인|분|사람)?$/);
  return m ? Number(m[1]) : null;
}

/**
 * 구글 시트는 '2026. 12. 5', '14:00' 같은 글자를 날짜·시간 값으로 바꿔 저장합니다.
 * 그래도 같은 예약끼리 비교되도록 'YYYY-MM-DD', 'HH:MM' 모양으로 맞춥니다.
 * 날짜는 '2026-12-05', '2026. 12. 5', '12/5/2026', 시간은 '14:00', '오후 2:00', '14시'를 읽습니다.
 */
function dateKey_(s) {
  const str = String(s);
  let m = str.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = str.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  return str.trim();
}

function timeKey_(s) {
  const str = String(s);
  const t = str.match(/(\d{1,2})(?:\s*[:시]\s*(\d{1,2}))?/);
  if (!t) return str.trim();
  let h = Number(t[1]);
  if (/오후|PM/i.test(str) && h < 12) h += 12;
  if (/오전|AM/i.test(str) && h === 12) h = 0;
  return `${String(h).padStart(2, '0')}:${String(t[2] || 0).padStart(2, '0')}`;
}

function subjectFor_(status) {
  return status === '확정'
    ? `[${CONFIG.SHOP_NAME}] 예약이 확정됐어요`
    : `[${CONFIG.SHOP_NAME}] 예약 대기로 접수됐어요`;
}

function bodyFor_(status, v) {
  const m = forMail_(v);
  const head = `${forGuest_(m.name, '고객')}님, ${CONFIG.SHOP_NAME}입니다.\n\n`;
  const detail = `날짜: ${forGuest_(m.date, dateKey_(v.date))}\n시간: ${forGuest_(m.time, timeKey_(v.time))}\n인원: ${v.people}명\n\n`;
  if (status === '확정') {
    return head + '예약이 확정됐어요.\n\n' + detail + '일정이 바뀌면 이 메일로 답장 주세요.';
  }
  return head + '말씀하신 시간은 자리가 다 찼어요. 대기로 접수해 두었고, 자리가 나면 먼저 연락드릴게요.\n\n' + detail;
}
