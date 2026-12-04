/**
 * 월별 예약 현황 시트 (예약 세트 PREMIUM용, 1편 '예약 확정 메일' 코드에 덧붙이는 파일)
 *
 * - '예약목록'을 읽어 '월별현황' 탭에 달마다 확정·대기·취소 건수와 확정 인원, 취소 비율을 적고,
 * - 아래에 이번 달 시간대별 확정 건수(어느 시간이 잘 차는지)를 적습니다.
 * - 매일 아침 저절로 새로 씁니다. '월별현황' 탭은 실행할 때마다 다시 쓰니 메모는 다른 탭에 적어 주세요.
 * 같은 프로젝트의 다른 코드와 이름이 겹치지 않게 MONTHLY_ 로 시작합니다.
 */
const MONTHLY_CONFIG = {
  BOOKING_SHEET: '예약목록',   // 1편 코드가 쓰는 시트
  STATUS_SHEET: '월별현황',    // 현황을 적을 탭 (없으면 만듭니다)
  HOUR: 6,                     // 매일 몇 시대에 새로 쓸지
  TIMEZONE: 'Asia/Seoul',
};
// 예약목록 앞 8열은 1편·2편 공통: 접수 시각, 이름, 연락처, 이메일, 날짜, 시간, 인원, 상태.
const MONTHLY_COL = { date: 4, time: 5, people: 6, status: 7 };

/** 현황을 새로 씁니다. 적은 달 수를 돌려줍니다. */
function updateMonthlyStatus() {
  const ss = SpreadsheetApp.getActive();
  const src = ss.getSheetByName(MONTHLY_CONFIG.BOOKING_SHEET);
  if (!src) throw new Error(`'${MONTHLY_CONFIG.BOOKING_SHEET}' 탭이 없어요.`);
  const rows = src.getDataRange().getDisplayValues().slice(1); // 시트에 보이는 글자 그대로
  const thisMonth = Utilities.formatDate(new Date(), MONTHLY_CONFIG.TIMEZONE, 'yyyy-MM');

  const months = {};
  const slots = {};
  rows.forEach((r) => {
    const key = monthlyDateKey_(r[MONTHLY_COL.date]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) return;               // 날짜를 못 읽은 줄은 건너뜀
    const m = key.slice(0, 7);
    const st = String(r[MONTHLY_COL.status]).trim();
    const o = months[m] || (months[m] = { 확정: 0, 대기: 0, 취소: 0, people: 0 });
    if (!(st in o)) return;                                    // 확정·대기·취소 말고는 세지 않음
    o[st] += 1;
    if (st === '확정') {
      o.people += Number(String(r[MONTHLY_COL.people]).replace(/[^\d]/g, '')) || 0;
      if (m === thisMonth) {
        const t = monthlyTimeKey_(r[MONTHLY_COL.time]);
        slots[t] = (slots[t] || 0) + 1;
      }
    }
  });

  const out = [['월', '확정', '확정 인원', '대기', '취소', '취소 비율']];
  Object.keys(months).sort().forEach((m) => {
    const o = months[m];
    const all = o.확정 + o.대기 + o.취소;
    out.push([m, o.확정, o.people, o.대기, o.취소, all ? `${Math.round((o.취소 / all) * 100)}%` : '0%']);
  });
  out.push(['', '', '', '', '', '']);
  out.push([`${thisMonth} 시간대별 확정`, '건수', '', '', '', '']);
  const times = Object.keys(slots).sort();
  if (!times.length) out.push(['(아직 없음)', '', '', '', '', '']);
  times.forEach((t) => out.push([t, slots[t], '', '', '', '']));
  out.push(['', '', '', '', '', '']);
  out.push([`새로 쓴 시각: ${Utilities.formatDate(new Date(), MONTHLY_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm')}`, '', '', '', '', '']);

  const sh = ss.getSheetByName(MONTHLY_CONFIG.STATUS_SHEET) || ss.insertSheet(MONTHLY_CONFIG.STATUS_SHEET);
  sh.clearContents();
  sh.getRange(1, 1, out.length, 6).setValues(out);
  return Object.keys(months).length;
}

/** 처음 한 번 실행하세요. 여러 번 눌러도 트리거는 하나만 남습니다. */
function setupMonthlyStatusTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'updateMonthlyStatus')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('updateMonthlyStatus').timeBased().everyDays(1).atHour(MONTHLY_CONFIG.HOUR).inTimezone(MONTHLY_CONFIG.TIMEZONE).create();
}

/** '2026-12-05', '2026. 12. 5', '12/5/2026' 모양을 'YYYY-MM-DD'로 맞춥니다. */
function monthlyDateKey_(s) {
  const str = String(s);
  let m = str.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = str.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  return str.trim();
}

/** '9:00', '09:00', '오후 2:00' 모양을 'HH:MM'으로 맞춥니다. */
function monthlyTimeKey_(s) {
  const str = String(s);
  const m = str.match(/(\d{1,2}):(\d{2})/);
  if (!m) return str.trim();
  let h = +m[1];
  if (/오후|PM/i.test(str) && h < 12) h += 12;
  if (/오전|AM/i.test(str) && h === 12) h = 0;
  return `${String(h).padStart(2, '0')}:${m[2]}`;
}
