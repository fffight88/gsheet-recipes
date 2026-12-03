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
  tables.forEach((t) => {
    const sum = cfg.sumColumns.map(() => 0);
    let count = 0;
    t.rows.forEach((r) => {
      if (r.every((c) => c === '' || c === null)) return; // 빈 줄은 건너뜀
      out.push([t.name].concat(header.map((h) => { const i = t.head.indexOf(h); return i < 0 ? '' : r[i]; })));
      cfg.sumColumns.forEach((h, k) => { const i = t.head.indexOf(h); if (i >= 0) sum[k] += mergeNumber_(r[i]); });
      count += 1;
    });
    totals.push([t.name, count].concat(sum));
  });
  const grand = ['전체', totals.reduce((a, t) => a + t[1], 0)].concat(cfg.sumColumns.map((_, k) => totals.reduce((a, t) => a + t[2 + k], 0)));

  writeTab_(ss, cfg.mergedSheet, [['출처'].concat(header)].concat(out));
  writeTab_(ss, cfg.totalSheet, [['탭', '줄 수'].concat(cfg.sumColumns)].concat(totals, [grand]));
  return { tabs: totals.length, rows: out.length, grand: grand };
}

// 탭을 비우고 처음부터 다시 씁니다(없으면 만듭니다). 다른 탭은 건드리지 않습니다.
function writeTab_(ss, name, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  const w = Math.max.apply(null, rows.map((r) => r.length));
  sh.getRange(1, 1, rows.length, w).setValues(rows.map((r) => r.concat(Array(w - r.length).fill(''))));
}

// 숫자 칸: 숫자면 그대로, "12,000원"처럼 글자가 섞이면 숫자만 읽고, 없으면 0
function mergeNumber_(v) {
  if (typeof v === 'number') return v;
  const m = String(v === undefined || v === null ? '' : v).replace(/,/g, '').match(/-?\d+(\.\d+)?/);
  return m ? +m[0] : 0;
}

// 처음 한 번만: 매일 아침 mergeSheets가 돌도록 트리거 하나(여러 번 눌러도 하나만 남아요)
function setupMergeTrigger() {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'mergeSheets').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('mergeSheets').timeBased().everyDays(1).atHour(MERGE_CONFIG.hour).inTimezone(MERGE_CONFIG.timeZone).create();
}
