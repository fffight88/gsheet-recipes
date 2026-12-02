// 주문 폼 응답을 매일 아침 품목별로 모아 사장님께 메일로 보내기 (AI다해드림 레시피)
// 설치: 응답 시트 → 확장 프로그램 → Apps Script → 새 스크립트 파일에 붙여 넣기 → setupSummaryTrigger 한 번 실행
const SUMMARY_CONFIG = {
  shopName: '○○상회',
  ownerEmail: '',                       // 비워 두면 이 스크립트를 설치한 구글 계정으로 보냅니다
  responseSheet: '설문지 응답 시트1',     // 구글폼 응답이 쌓이는 탭 이름
  summarySheet: '일별집계',               // 집계를 한 줄씩 남길 탭 (없으면 새로 만듭니다)
  columns: { time: '타임스탬프', item: '품목', qty: '수량' }, // 응답 시트 첫 줄의 열 이름
  hour: 8,                              // 매일 이 시각부터 한 시간 안에 실행됩니다
  timeZone: 'Asia/Seoul',
};
const SUMMARY_HEADER = ['날짜', '주문 수', '수량 합계', '품목별', '메일'];

// 매일 아침 트리거가 부르는 함수: 어제 하루치 주문을 모아 한 번만 보냅니다.
function summarizeYesterday() {
  const day = Utilities.formatDate(new Date(Date.now() - 24 * 60 * 60 * 1000), SUMMARY_CONFIG.timeZone, 'yyyy-MM-dd');
  return summarizeDay_(day, true);
}

// 시험용: 오늘 들어온 주문으로 메일만 보내 봅니다(일별집계에는 적지 않아 내일 아침 실행을 막지 않습니다).
function testSummaryToday() {
  const day = Utilities.formatDate(new Date(), SUMMARY_CONFIG.timeZone, 'yyyy-MM-dd');
  return summarizeDay_(day, false);
}

function summarizeDay_(day, record) {
  const cfg = SUMMARY_CONFIG;
  const ss = SpreadsheetApp.getActive();
  const src = ss.getSheetByName(cfg.responseSheet);
  if (!src) throw new Error('응답 탭을 찾지 못했어요: ' + cfg.responseSheet);
  const out = ss.getSheetByName(cfg.summarySheet) || ss.insertSheet(cfg.summarySheet);
  if (out.getLastRow() === 0) out.appendRow(SUMMARY_HEADER);
  if (record && out.getDataRange().getDisplayValues().slice(1).some((r) => r[0] === day)) return { day, skipped: true };

  const rows = src.getDataRange().getValues();
  const head = rows[0].map((h) => String(h).trim());
  const ix = {};
  Object.keys(cfg.columns).forEach((k) => {
    ix[k] = head.indexOf(cfg.columns[k]);
    if (ix[k] < 0) throw new Error('응답 탭 첫 줄에서 열 이름을 찾지 못했어요: ' + cfg.columns[k]);
  });

  const items = {};
  let orders = 0;
  let total = 0;
  rows.slice(1).forEach((r) => {
    const t = r[ix.time];
    if (!t || typeof t.getTime !== 'function' || Utilities.formatDate(t, cfg.timeZone, 'yyyy-MM-dd') !== day) return; // 날짜가 아닌 줄은 건너뜀
    const name = String(r[ix.item] === undefined ? '' : r[ix.item]).trim() || '(품목 칸 비어 있음)';
    const q = summaryQty_(r[ix.qty]);
    orders += 1;
    total += q;
    items[name] = (items[name] || 0) + q;
  });
  const names = Object.keys(items).sort((a, b) => items[b] - items[a] || a.localeCompare(b));

  if (MailApp.getRemainingDailyQuota() < 1) throw new Error('오늘 보낼 수 있는 메일 수를 다 썼어요. 내일 다시 실행돼요.');
  const to = cfg.ownerEmail || Session.getEffectiveUser().getEmail();
  const lines = [
    cfg.shopName + ' ' + day + ' 주문을 정리했어요.',
    '',
    '주문 ' + orders + '건 · 수량 합계 ' + total,
  ];
  if (names.length) lines.push('', '품목별 수량', ...names.map((n) => '- ' + n + ': ' + items[n]));
  else lines.push('', '이날 들어온 주문은 없어요.');
  lines.push('', "시트의 '" + cfg.summarySheet + "' 탭에 날짜별로 쌓여요.");
  MailApp.sendEmail(to, '[' + cfg.shopName + '] ' + day + ' 주문 ' + orders + '건 집계', lines.join('\n'));

  // 날짜 앞의 ' 는 시트가 날짜를 다른 모양으로 바꾸지 않게 글자로 남기는 표시입니다(같은 날 두 번 보내지 않으려고 씁니다).
  if (record) out.appendRow(["'" + day, orders, total, names.map((n) => n + ' ' + items[n]).join(', '), '보냄']);
  return { day, orders, total, items };
}

// 수량 칸: 숫자면 그대로, "2개"처럼 글자가 섞이면 앞의 숫자, 비어 있거나 숫자가 없으면 1로 셉니다.
function summaryQty_(v) {
  if (typeof v === 'number' && v > 0) return v;
  const m = String(v === undefined || v === null ? '' : v).match(/\d+(\.\d+)?/);
  return m && +m[0] > 0 ? +m[0] : 1;
}

// 처음 한 번만 실행: 매일 아침 summarizeYesterday가 돌도록 트리거를 하나 만듭니다(여러 번 눌러도 하나만 남아요).
function setupSummaryTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'summarizeYesterday')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('summarizeYesterday').timeBased().everyDays(1).atHour(SUMMARY_CONFIG.hour).inTimezone(SUMMARY_CONFIG.timeZone).create();
}
