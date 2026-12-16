/**
 * 월별 예약 현황 시트 (1편 '예약 확정 메일' 코드에 덧붙이는 파일)
 *
 * - '예약목록'을 읽어 '월별현황' 탭에 달마다 확정·대기·취소 건수와 확정 인원, 취소 비율을 적고,
 * - 아래에 이번 달 시간대별 확정 건수(어느 시간이 잘 차는지)를 적습니다.
 * - 매일 아침 저절로 새로 씁니다. '월별현황' 탭은 실행할 때마다 다시 쓰니 메모는 다른 탭에 적어 주세요.
 * - 차트까지 쓰려면 updateMonthlyDashboard / setupMonthlyDashboardTrigger 를 씁니다(표 옆에 막대 차트 두 개를 매번 새로 그립니다).
 * 같은 프로젝트의 다른 코드와 이름이 겹치지 않게 MONTHLY_ 로 시작합니다.
 */
const MONTHLY_CONFIG = {
  BOOKING_SHEET: '예약목록',   // 1편 코드가 쓰는 시트
  STATUS_SHEET: '월별현황',    // 현황을 적을 탭 (없으면 만듭니다)
  HOUR: 6,                     // 매일 몇 시대에 새로 쓸지
  PRICE_PER_PERSON: 0,         // 1인 금액(원). 적으면 '예상 매출'(확정 인원 × 1인 금액) 열이 생깁니다. 0이면 적지 않습니다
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
  const unread = [];                                             // 확정 줄 가운데 인원 칸을 숫자로 읽지 못한 글
  rows.forEach((r) => {
    const key = monthlyDateKey_(r[MONTHLY_COL.date]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) return;               // 날짜를 못 읽은 줄은 건너뜀
    const m = key.slice(0, 7);
    const st = String(r[MONTHLY_COL.status]).trim();
    const o = months[m] || (months[m] = { 확정: 0, 대기: 0, 취소: 0, people: 0 });
    if (!(st in o)) return;                                    // 확정·대기·취소 말고는 세지 않음
    o[st] += 1;
    if (st === '확정') {
      // 인원: '3'·'3명'처럼 정수(+ 명·인·분·사람)만 읽습니다. '2~3명' 같은 글은 숫자를 이어 붙이지 않고 표 아래에 따로 적습니다(빈칸은 0).
      const text = String(r[MONTHLY_COL.people]).trim();
      const pm = text.match(/^(\d+)\s*(?:명|인|분|사람)?$/);
      if (pm) o.people += Number(pm[1]);
      else if (text !== '') unread.push(text);
      if (m === thisMonth) {
        const t = monthlyTimeKey_(r[MONTHLY_COL.time]);
        slots[t] = (slots[t] || 0) + 1;
      }
    }
  });

  const price = Number(MONTHLY_CONFIG.PRICE_PER_PERSON) || 0;
  const head = ['월', '확정', '확정 인원', '대기', '취소', '취소 비율'];
  if (price) head.push('예상 매출');
  const line = (a, b) => [a, b].concat(Array(head.length - 2).fill(''));  // 표 아래 줄은 앞 두 칸만 씁니다
  const out = [head];
  Object.keys(months).sort().forEach((m) => {
    const o = months[m];
    const all = o.확정 + o.대기 + o.취소;
    const row = [m, o.확정, o.people, o.대기, o.취소, all ? `${Math.round((o.취소 / all) * 100)}%` : '0%'];
    if (price) row.push(o.people * price);
    out.push(row);
  });
  out.push(line('', ''));
  out.push(line(`${thisMonth} 시간대별 확정`, '건수'));
  const times = Object.keys(slots).sort();
  if (!times.length) out.push(line('(아직 없음)', ''));
  times.forEach((t) => out.push(line(/^\d{2}:\d{2}$/.test(t) ? t : "'" + t, slots[t]))); // HH:MM이 아닌 글(손님이 적은 글일 수 있음)은 앞에 ' 를 붙여 글자로 적습니다(수식으로 실행되지 않게)
  out.push(line('', ''));
  out.push(line(`새로 쓴 시각: ${Utilities.formatDate(new Date(), MONTHLY_CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm')}`, ''));
  if (unread.length) out.push(line(`인원 칸을 읽지 못한 확정 예약 ${unread.length}건은 확정 인원에 넣지 않았어요 (예: '${unread[0]}')`, ''));

  const sh = ss.getSheetByName(MONTHLY_CONFIG.STATUS_SHEET) || ss.insertSheet(MONTHLY_CONFIG.STATUS_SHEET);
  sh.clearContents();
  sh.getRange(1, 1, out.length, head.length).setValues(out);
  sh.setColumnWidth(1, 170);                                          // 첫 열을 넓혀 '2026-12 시간대별 확정' 같은 긴 글자가 잘리지 않게
  const monthCount = Object.keys(months).length;
  if (price && monthCount) sh.getRange(2, head.length, monthCount, 1).setNumberFormat('#,##0'); // 예상 매출에 쉼표
  return monthCount;
}

/** 표를 새로 쓰고 차트도 다시 그립니다(차트까지 쓰는 경우 매일 아침 트리거가 부르는 함수). 적은 달 수를 돌려줍니다. */
function updateMonthlyDashboard() {
  const n = updateMonthlyStatus();
  monthlyDrawCharts_();
  return n;
}

/**
 * '월별현황' 탭의 차트를 모두 지우고 표에 맞춰 새로 그립니다. 그린 차트 수를 돌려줍니다.
 * 달이 늘면 표 길이가 바뀌어서 매번 새로 그립니다. 이 탭에 직접 만든 차트도 지워지니 다른 탭에 두세요.
 */
function monthlyDrawCharts_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(MONTHLY_CONFIG.STATUS_SHEET);
  sh.getCharts().forEach((c) => sh.removeChart(c));
  const col = sh.getDataRange().getDisplayValues().map((r) => r[0]);  // A열에 보이는 글자
  let months = 0;
  while (col[months + 1]) months++;                                   // 둘째 줄부터 빈 줄 전까지가 달
  const slotHead = col.findIndex((c) => /시간대별 확정$/.test(c));
  let slots = 0;
  if (slotHead > 0) while (col[slotHead + 1 + slots] && col[slotHead + 1 + slots] !== '(아직 없음)') slots++;
  let drawn = 0;
  if (months) {                                                       // 월, 확정, 확정 인원 세 열
    monthlyInsertChart_(sh, sh.getRange(1, 1, months + 1, 3), '월별 확정 건수와 인원', 1);
    drawn++;
  }
  if (slots) {                                                        // 이번 달 시간대, 건수 두 열
    monthlyInsertChart_(sh, sh.getRange(slotHead + 1, 1, slots + 1, 2), col[slotHead], 16); // 위 차트(높이 300) 바로 아래 줄
    drawn++;
  }
  return drawn;
}

/** 표 오른쪽(I열)에 막대 차트 하나를 넣습니다. 범위의 첫 줄은 제목 줄입니다. 높이를 300으로 줄여 두 차트가 한 화면에 들어오게 합니다. */
function monthlyInsertChart_(sh, range, title, row) {
  sh.insertChart(sh.newChart().asColumnChart().addRange(range).setNumHeaders(1)
    .setOption('title', title).setOption('width', 600).setOption('height', 300).setPosition(row, 9, 0, 0).build());
}

/** 표만 쓸 때: 처음 한 번 실행하세요. 여러 번 눌러도 트리거는 하나만 남습니다. */
function setupMonthlyStatusTrigger() {
  monthlySetTrigger_('updateMonthlyStatus');
}

/** 차트까지 쓸 때: 처음 한 번 실행하세요. 표만 쓰는 트리거가 있으면 지우고 하나만 남깁니다. */
function setupMonthlyDashboardTrigger() {
  monthlySetTrigger_('updateMonthlyDashboard');
}

function monthlySetTrigger_(fn) {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'updateMonthlyStatus' || t.getHandlerFunction() === 'updateMonthlyDashboard')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(MONTHLY_CONFIG.HOUR).inTimezone(MONTHLY_CONFIG.TIMEZONE).create();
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
