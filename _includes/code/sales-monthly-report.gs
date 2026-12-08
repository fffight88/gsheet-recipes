// 매출 장부 시트를 매월 1일 아침, 지난달 요약 메일로 받기 (AI다해드림 레시피)
// 설치: 장부 시트 → 확장 프로그램 → Apps Script → 새 스크립트 파일에 붙여 넣기 → setupSalesReportTrigger 한 번 실행
const SALESREPORT_CONFIG = {
  shopName: '○○상회',
  ownerEmail: '',                       // 비워 두면 이 스크립트를 설치한 구글 계정으로 보냅니다
  ledgerSheet: '매출장부',               // 매출을 한 줄씩 적는 탭 이름
  reportSheet: '월별요약',               // 요약을 달마다 한 줄씩 남길 탭 (없으면 새로 만듭니다)
  columns: { date: '날짜', item: '품목', amount: '금액' }, // 장부 첫 줄의 열 이름
  topN: 5,                              // 품목 순위를 몇 위까지 보여 줄지
  hour: 8,                              // 매월 1일 이 시각부터 한 시간 안에 실행됩니다
  timeZone: 'Asia/Seoul',
};
const SALESREPORT_HEADER = ['월', '매출 합계', '건수', '전월 대비', '품목 순위', '메일'];

// 매월 1일 트리거가 부르는 함수: 지난달 매출을 모아 한 번만 보냅니다.
function reportLastMonth() {
  return salesReportMonth_(salesMonthShift_(salesThisMonth_(), -1), true);
}

// 시험용: 이번 달에 지금까지 적힌 매출로 메일만 보내 봅니다(월별요약에는 적지 않아 다음 달 1일 실행을 막지 않습니다).
function testReportThisMonth() {
  return salesReportMonth_(salesThisMonth_(), false);
}

function salesReportMonth_(month, record) {
  const cfg = SALESREPORT_CONFIG;
  const ss = SpreadsheetApp.getActive();
  const src = ss.getSheetByName(cfg.ledgerSheet);
  if (!src) throw new Error('장부 탭을 찾지 못했어요: ' + cfg.ledgerSheet);
  const out = ss.getSheetByName(cfg.reportSheet) || ss.insertSheet(cfg.reportSheet);
  if (out.getLastRow() === 0) out.appendRow(SALESREPORT_HEADER);
  if (record && out.getDataRange().getDisplayValues().slice(1).some((r) => r[0] === month)) return { month, skipped: true };

  const rows = src.getDataRange().getValues();
  const head = (rows[0] || []).map((h) => String(h).trim());
  const ix = {};
  Object.keys(cfg.columns).forEach((k) => {
    ix[k] = head.indexOf(cfg.columns[k]);
    if (ix[k] < 0) throw new Error('장부 탭 첫 줄에서 열 이름을 찾지 못했어요: ' + cfg.columns[k]);
  });

  const prevMonth = salesMonthShift_(month, -1);
  const cur = { total: 0, count: 0, items: {}, days: {} };
  const prev = { total: 0, count: 0 };
  const unread = []; // 이 달 줄 가운데 금액 칸을 숫자로 읽지 못해 합계에서 뺀 줄(메일에 따로 적음)
  rows.slice(1).forEach((r, i) => {
    const day = salesDayKey_(r[ix.date]);
    const m = day.slice(0, 7);
    if (m !== month && m !== prevMonth) return;       // 날짜를 못 읽은 줄, 다른 달 줄은 건너뜀
    const amount = salesNumber_(r[ix.amount]);
    const name = String(r[ix.item] === undefined || r[ix.item] === null ? '' : r[ix.item]).trim() || '(품목 칸 비어 있음)';
    if (amount === null) {                            // 금액 칸이 비었거나 숫자로 읽지 못한 줄은 세지 않음
      const raw = r[ix.amount];
      const blank = raw === undefined || raw === null || (typeof raw === 'string' && raw.trim() === '');
      if (m === month && !blank) unread.push('- ' + (i + 2) + '번째 줄 ' + name + ': ' + (typeof raw.getTime === 'function' ? '날짜 값' : "'" + raw + "'"));
      return;
    }
    if (m === prevMonth) { prev.total += amount; prev.count += 1; return; }
    cur.total += amount;
    cur.count += 1;
    cur.items[name] = (cur.items[name] || 0) + amount;
    cur.days[day] = (cur.days[day] || 0) + amount;
  });
  const names = Object.keys(cur.items).sort((a, b) => cur.items[b] - cur.items[a] || a.localeCompare(b));
  const top = names.slice(0, cfg.topN);
  const rest = names.slice(cfg.topN);
  const bestDay = Object.keys(cur.days).sort((a, b) => cur.days[b] - cur.days[a] || a.localeCompare(b))[0];
  const compare = salesCompare_(cur, prev, prevMonth);

  if (MailApp.getRemainingDailyQuota() < 1) throw new Error('오늘 보낼 수 있는 메일 수를 다 썼어요. 내일 reportLastMonth를 직접 실행해 주세요.');
  const to = cfg.ownerEmail || Session.getEffectiveUser().getEmail();
  const lines = [cfg.shopName + ' ' + month + ' 매출을 정리했어요.', ''];
  if (cur.count) {
    lines.push('매출 합계 ' + salesWon_(cur.total) + ' · ' + cur.count + '건 (한 건 평균 ' + salesWon_(cur.total / cur.count) + ')');
    lines.push(compare);
    lines.push('가장 많이 판 날: ' + bestDay + ' (' + salesWon_(cur.days[bestDay]) + ')');
    lines.push('', '품목 순위');
    top.forEach((n, i) => lines.push((i + 1) + '. ' + n + ': ' + salesWon_(cur.items[n]) + salesShare_(cur.items[n], cur.total)));
    if (rest.length) lines.push('그 밖 ' + rest.length + '개 품목: ' + salesWon_(rest.reduce((a, n) => a + cur.items[n], 0)));
  } else {
    lines.push('이 달에 적힌 매출이 없어요.', compare);
  }
  if (unread.length) lines.push('', cfg.columns.amount + ' 칸을 숫자로 읽지 못해 합계에서 뺀 줄 ' + unread.length + '개 (장부에서 확인해 주세요)', ...unread);
  lines.push('', "시트의 '" + cfg.reportSheet + "' 탭에 달마다 쌓여요.");
  MailApp.sendEmail(to, '[' + cfg.shopName + '] ' + month + ' 매출 요약: ' + salesWon_(cur.total), lines.join('\n'));

  // 월 앞의 ' 는 시트가 '2026-11'을 날짜로 바꾸지 않게 글자로 남기는 표시입니다(같은 달을 두 번 보내지 않으려고 씁니다).
  // 품목 순위 칸도 ' 를 붙여 글자로 적습니다(품목 이름이 '='로 시작해도 수식으로 실행되지 않게).
  if (record) out.appendRow(["'" + month, cur.total, cur.count, compare, top.length ? "'" + top.map((n) => n + ' ' + salesWon_(cur.items[n])).join(', ') : '', unread.length ? '보냄 (금액 확인 ' + unread.length + '줄)' : '보냄']);
  return { month, total: cur.total, count: cur.count, items: cur.items, prevTotal: prev.total, compare, unread: unread.length };
}

// 전월 대비 한 줄: 전월 기록이 없으면 비교하지 않습니다.
function salesCompare_(cur, prev, prevMonth) {
  if (!prev.count) return '전월(' + prevMonth + ') 기록이 없어 비교하지 않았어요.';
  const diff = cur.total - prev.total;
  if (diff === 0) return '전월(' + prevMonth + ')과 같아요.';
  const pct = prev.total > 0 ? ' (' + (diff > 0 ? '+' : '') + Math.round((diff / prev.total) * 1000) / 10 + '%)' : '';
  return '전월(' + prevMonth + ')보다 ' + salesWon_(Math.abs(diff)) + (diff > 0 ? ' 늘었어요' : ' 줄었어요') + pct;
}

// 날짜 칸을 'YYYY-MM-DD'로: 날짜 값은 timeZone 기준으로, 글자는 '2026-11-03', '2026. 11. 3', '11/3/2026' 모양을 읽습니다. 못 읽으면 ''.
function salesDayKey_(v) {
  if (v && typeof v.getTime === 'function') return Utilities.formatDate(v, SALESREPORT_CONFIG.timeZone, 'yyyy-MM-dd');
  const str = String(v === undefined || v === null ? '' : v);
  let m = str.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0');
  m = str.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + m[1].padStart(2, '0') + '-' + m[2].padStart(2, '0');
  return '';
}

// 금액 칸: 숫자면 그대로, "12,000원"처럼 '숫자 + 짧은 단위'면 그 숫자(환불은 -5000처럼 적으면 빠집니다).
// 빈칸, 그 밖의 글("미정", "품절(12/9 입고)", "#DIV/0!"), 날짜 값은 글 속의 숫자를 집어 오지 않고 null(세지 않음)로 둡니다.
function salesNumber_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (typeof v !== 'string') return null;
  const m = v.trim().match(/^(-?\d[\d,]*(?:\.\d+)?)\s*[A-Za-z가-힣]{0,4}$/);
  return m ? +m[1].replace(/,/g, '') : null;
}

// 1250000 → '1,250,000원'
function salesWon_(n) {
  const r = Math.round(n);
  return (r < 0 ? '-' : '') + String(Math.abs(r)).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '원';
}

function salesShare_(part, total) {
  return total > 0 ? ' (' + Math.round((part / total) * 1000) / 10 + '%)' : '';
}

// timeZone 기준 이번 달 'YYYY-MM'
function salesThisMonth_() {
  return Utilities.formatDate(new Date(), SALESREPORT_CONFIG.timeZone, 'yyyy-MM');
}

// 'YYYY-MM'에서 n달 옮긴 달 (1월의 전월은 작년 12월)
function salesMonthShift_(month, n) {
  const p = month.split('-').map(Number);
  const k = p[0] * 12 + (p[1] - 1) + n;
  return Math.floor(k / 12) + '-' + String((k % 12) + 1).padStart(2, '0');
}

// 처음 한 번만 실행: 매월 1일 아침 reportLastMonth가 돌도록 트리거를 하나 만듭니다(여러 번 눌러도 하나만 남아요).
function setupSalesReportTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'reportLastMonth')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('reportLastMonth').timeBased().onMonthDay(1).atHour(SALESREPORT_CONFIG.hour).inTimezone(SALESREPORT_CONFIG.timeZone).create();
}
