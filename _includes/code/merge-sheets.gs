// 지점·담당자별 시트를 한 시트로 모으고 합계 내기 (AI다해드림 레시피)
// 설치: 시트 → 확장 프로그램 → Apps Script → 새 스크립트 파일에 붙여 넣기 → mergeSheets 한 번 실행 → 매일 자동이면 setupMergeTrigger 한 번 실행
const MERGE_CONFIG = {
  prefix: '지점_',              // 이 글자로 시작하는 탭을 모두 모읍니다 (새 지점 탭도 이름만 맞으면 저절로 들어갑니다)
  mergedSheet: '전체',          // 모은 줄을 적는 탭 (실행할 때마다 새로 씁니다)
  totalSheet: '전체합계',       // 탭별 합계를 적는 탭 (실행할 때마다 새로 씁니다)
  sumColumns: ['수량', '금액'], // 합계를 낼 열 이름 (모든 탭의 첫 줄 열 이름과 같아야 합니다)
  hour: 7,                      // 매일 이 시각부터 한 시간 안에 실행
  timeZone: 'Asia/Seoul',
};

function mergeSheets() {
  const cfg = MERGE_CONFIG;
  const ss = SpreadsheetApp.getActive();
  const sources = ss.getSheets().filter((sh) => {
    const n = sh.getName();
    return n.indexOf(cfg.prefix) === 0 && n !== cfg.mergedSheet && n !== cfg.totalSheet;
  });
  if (!sources.length) throw new Error("'" + cfg.prefix + "'로 시작하는 탭이 없어요.");

  // 열 이름을 모든 탭에서 모아 순서대로 합칩니다(첫 탭 순서 먼저). 어떤 탭에 없는 열은 그 탭 줄에서 빈칸이 됩니다.
  const header = [];
  const tables = sources.map((sh) => {
    const v = sh.getDataRange().getValues();
    const head = (v[0] || []).map((h) => String(h).trim());
    head.forEach((h) => { if (h && header.indexOf(h) < 0) header.push(h); });
    return { name: sh.getName(), head: head, rows: v.slice(1) };
  });

  const out = [];
  const totals = [];
  const notes = []; // 탭마다: 숫자로 읽지 못해 합계에서 뺀 칸(없으면 빈칸)
  let unread = 0;
  tables.forEach((t) => {
    const sum = cfg.sumColumns.map(() => 0);
    const skipped = cfg.sumColumns.map(() => ({ count: 0, sample: '' }));
    let count = 0;
    t.rows.forEach((r) => {
      if (r.every((c) => c === '' || c === null)) return; // 빈 줄은 건너뜀
      out.push([t.name].concat(header.map((h) => { const i = t.head.indexOf(h); return i < 0 ? '' : r[i]; })));
      cfg.sumColumns.forEach((h, k) => {
        const i = t.head.indexOf(h);
        if (i < 0) return;
        const num = mergeNumber_(r[i]);
        if (num !== null) { sum[k] += num; return; }
        if (!skipped[k].count) skipped[k].sample = typeof r[i].getTime === 'function' ? '날짜 값' : "'" + r[i] + "'";
        skipped[k].count += 1;
        unread += 1;
      });
      count += 1;
    });
    totals.push([t.name, count].concat(sum));
    const bad = cfg.sumColumns.map((h, k) => h + ' ' + skipped[k].count + '칸(예: ' + skipped[k].sample + ')').filter((x, k) => skipped[k].count);
    notes.push(bad.length ? '숫자로 읽지 못해 합계에서 뺀 칸: ' + bad.join(', ') : '');
  });
  const grand = ['전체', totals.reduce((a, t) => a + t[1], 0)].concat(cfg.sumColumns.map((_, k) => totals.reduce((a, t) => a + t[2 + k], 0)));

  writeTab_(ss, cfg.mergedSheet, [['출처'].concat(header)].concat(out));
  // 숫자로 읽지 못한 칸이 있는 날에만 전체합계 맨 오른쪽에 '확인 필요' 열을 붙입니다(없으면 예전과 같은 모양).
  const note = (row, text) => (unread ? row.concat([text]) : row);
  writeTab_(ss, cfg.totalSheet, [note(['탭', '줄 수'].concat(cfg.sumColumns), '확인 필요')].concat(
    totals.map((t, k) => note(t, notes[k])), [note(grand, '합계에서 뺀 칸이 모두 ' + unread + '칸이에요. 지점 탭에서 고친 뒤 다시 실행해 주세요')]));
  return { tabs: totals.length, rows: out.length, grand: grand, unread: unread };
}

// 탭을 비우고 처음부터 다시 씁니다(없으면 만듭니다). 다른 탭은 건드리지 않습니다.
// 글자 칸은 앞에 ' 를 붙여 적습니다: 지점 탭에 글자로 적힌 '=…'이 수식으로, '010…'이 숫자로 바뀌지 않습니다(' 는 시트에 안 보임). 숫자·날짜 값은 그대로 옮깁니다.
function writeTab_(ss, name, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  const w = Math.max.apply(null, rows.map((r) => r.length));
  sh.getRange(1, 1, rows.length, w).setValues(rows.map((r) => r.concat(Array(w - r.length).fill('')).map((c) => (typeof c === 'string' && c !== '' ? "'" + c : c))));
}

// 숫자 칸: 숫자면 그대로, 빈칸은 0, "12,000원"·"10개"처럼 '숫자 + 짧은 단위'면 그 숫자.
// 그 밖의 글("품절(12/9 입고)", "#DIV/0!")과 날짜 값은 글 속의 숫자를 집어 오지 않고 null(합계에서 빼고 '확인 필요'에 적음)로 둡니다.
function mergeNumber_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (v === undefined || v === null || (typeof v === 'string' && v.trim() === '')) return 0;
  if (typeof v !== 'string') return null;
  const m = v.trim().match(/^(-?\d[\d,]*(?:\.\d+)?)\s*[A-Za-z가-힣]{0,4}$/);
  return m ? +m[1].replace(/,/g, '') : null;
}

// 처음 한 번만: 매일 아침 mergeSheets가 돌도록 트리거 하나(여러 번 눌러도 하나만 남아요)
function setupMergeTrigger() {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'mergeSheets').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('mergeSheets').timeBased().everyDays(1).atHour(MERGE_CONFIG.hour).inTimezone(MERGE_CONFIG.timeZone).create();
}
