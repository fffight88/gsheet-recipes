// 회원 관리 시트에서 곧 끝나는 회원을 찾아 아침마다 사장님께 메일로 보내기 (AI다해드림)
// 설치: 회원 관리 시트 → 확장 프로그램 → Apps Script → 붙여 넣기 → 저장 → setupMemberMail 한 번 실행
const MEMBER_CONFIG = {
  shopName: '○○짐',
  ownerEmail: '',          // 비워 두면 이 스크립트를 설치한 구글 계정으로 보냅니다
  memberSheet: '회원',
  visitSheet: '출석',
  daysLeft: 7,             // 만료일까지 이 날 수 이하로 남으면 알립니다
  timesLeft: 2,            // 남은 횟수가 이만큼 이하면 알립니다
  endedWithin: 7,          // 끝난 지 이 날 수 안인 회원도 따로 적습니다(0이면 안 적음)
  hour: 9,                 // 매일 이 시각부터 한 시간 안에 실행됩니다
  timeZone: 'Asia/Seoul',
};

// 매일 아침 트리거가 부르는 함수: 알릴 회원이 있는 날만 메일을 한 통 보냅니다.
function mailEndingMembers() {
  const cfg = MEMBER_CONFIG;
  const found = findEndingMembers_();
  if (!found.soon.length && !found.ended.length && !found.unread.length) return { sent: false, ...found };
  if (MailApp.getRemainingDailyQuota() < 1) throw new Error('오늘 보낼 수 있는 메일 수를 다 썼어요. 내일 다시 실행돼요.');
  const lines = [];
  if (found.soon.length) lines.push('곧 끝나는 회원권 ' + found.soon.length + '장', ...found.soon.map(memberLine_), '');
  if (found.ended.length) lines.push('지난 ' + cfg.endedWithin + '일 안에 끝난 회원권 ' + found.ended.length + '장', ...found.ended.map(memberLine_), '');
  if (found.unread.length) lines.push('읽지 못한 줄 (시트에서 확인해 주세요)', ...found.unread.map((r) => '- ' + r + '번째 줄'), '');
  lines.push("다시 등록하면 '" + cfg.memberSheet + "' 탭의 새 줄에 적어 주세요.");
  const to = cfg.ownerEmail || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, '[' + cfg.shopName + '] 곧 끝나는 회원권 ' + found.soon.length + '장', lines.join('\n'));
  return { sent: true, ...found };
}

function findEndingMembers_() {
  const cfg = MEMBER_CONFIG;
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(cfg.memberSheet);
  if (!sheet) throw new Error('탭을 찾지 못했어요: ' + cfg.memberSheet);
  const rows = sheet.getDataRange().getValues();
  const top = rows.findIndex((r) => String(r[0]).trim() === '번호');
  if (top < 0) throw new Error("'" + cfg.memberSheet + "' 탭 A열에서 '번호' 제목을 찾지 못했어요.");
  const head = rows[top].map((h) => String(h).trim());
  const ix = {};
  ['번호', '이름', '연락처', '시작일', '기간(개월)', '만료일', '총 횟수', '남은 횟수'].forEach((h) => {
    ix[h] = head.indexOf(h);
    if (ix[h] < 0) throw new Error("'" + cfg.memberSheet + "' 탭에서 제목을 찾지 못했어요: " + h);
  });
  const today = memberDay_(new Date());
  const last = lastVisits_(ss);
  const soon = [];
  const ended = [];
  const unread = [];
  rows.slice(top + 1).forEach((r, i) => {
    const blank = (h) => r[ix[h]] === '' || r[ix[h]] === null || r[ix[h]] === undefined;
    if (blank('이름') && blank('연락처') && blank('시작일') && blank('기간(개월)') && blank('총 횟수')) return; // 아직 안 쓴 줄
    const start = memberDay_(r[ix['시작일']]);
    const end = memberDay_(r[ix['만료일']]);
    const left = typeof r[ix['남은 횟수']] === 'number' ? r[ix['남은 횟수']] : null;
    // 이름·시작일이 없거나, 기간·횟수를 적었는데 계산이 안 된 줄은 조용히 넘기지 않고 메일에 적습니다.
    if (blank('이름') || start === null || (end === null && left === null)
      || (!blank('기간(개월)') && end === null) || (!blank('총 횟수') && left === null)) { unread.push(top + 2 + i); return; }
    if (start > today) return; // 아직 시작 전
    const m = { no: r[ix['번호']], name: String(r[ix['이름']]).trim(), days: end === null ? null : end - today, left };
    const overDays = m.days !== null && m.days < 0 ? -m.days : null;
    const usedUp = left !== null && left <= 0;
    if (overDays !== null || usedUp) {
      // 횟수를 다 쓴 회원은 마지막으로 온 날부터 셉니다. 둘 다 해당하면 먼저 끝난 쪽입니다.
      const seen = last[String(m.no)];
      const ago = Math.max(overDays === null ? -1 : overDays, usedUp && seen !== undefined ? today - seen : -1);
      if (cfg.endedWithin > 0 && ago >= 0 && ago <= cfg.endedWithin) ended.push(m);
    } else if ((m.days !== null && m.days <= cfg.daysLeft) || (left !== null && left <= cfg.timesLeft)) soon.push(m);
  });
  const urgent = (m) => Math.min(m.days === null ? 999 : m.days, m.left === null ? 999 : m.left);
  soon.sort((a, b) => urgent(a) - urgent(b));
  return { soon, ended, unread };
}

// 출석 탭에서 번호마다 마지막으로 온 날을 찾습니다.
function lastVisits_(ss) {
  const sheet = ss.getSheetByName(MEMBER_CONFIG.visitSheet);
  const last = {};
  if (!sheet) return last;
  sheet.getDataRange().getValues().forEach((r) => {
    const d = memberDay_(r[0]);
    const no = String(r[1]);
    if (d !== null && no !== '' && (last[no] === undefined || last[no] < d)) last[no] = d;
  });
  return last;
}

// 날짜 값을 서울 날짜로 바꿔 '며칠째 날'인지 숫자로 돌려줍니다. 날짜가 아니면 null.
function memberDay_(v) {
  if (!v || typeof v.getTime !== 'function' || isNaN(v.getTime())) return null;
  const p = Utilities.formatDate(v, MEMBER_CONFIG.timeZone, 'yyyy-MM-dd').split('-').map(Number);
  return Math.round(Date.UTC(p[0], p[1] - 1, p[2]) / 86400000);
}

function memberLine_(m) {
  const what = [];
  if (m.days !== null) what.push(m.days < 0 ? '기한이 ' + -m.days + '일 전에 끝남' : m.days === 0 ? '오늘까지' : m.days + '일 남음');
  if (m.left !== null) what.push(m.left <= 0 ? '횟수를 다 씀' : m.left + '회 남음');
  return '- ' + m.no + '번 ' + m.name + ': ' + what.join(', ');
}

// 처음 한 번만 실행: 매일 아침 mailEndingMembers가 돌도록 트리거를 하나 만듭니다(여러 번 눌러도 하나만 남아요).
function setupMemberMail() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'mailEndingMembers')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('mailEndingMembers').timeBased().everyDays(1).atHour(MEMBER_CONFIG.hour).inTimezone(MEMBER_CONFIG.timeZone).create();
}
