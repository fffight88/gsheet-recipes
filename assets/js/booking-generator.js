// 예약 자동화 코드 만들기 — 입력값을 레시피 코드의 CONFIG·FIELDS에 넣어 돌려준다. 브라우저 안에서만 동작한다.
(function (root) {
  function q(s) { // 작은따옴표 문자열 안에 안전하게 넣기
    return String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/[\r\n]+/g, ' ').trim();
  }
  // 설정 칸 이름은 줄 맨 앞(들여쓰기 뒤)에 있을 때만 찾는다. 앞에서 넣은 값(가게 이름 등)에 'CAPACITY_PER_SLOT: 9' 같은 글이 있어도 그 글을 고치지 않는다.
  function setStr(code, block, key, value) {
    var re = new RegExp('(const ' + block + ' = \\{[\\s\\S]*?\\n[ \\t]*' + key + ":\\s*)'[^'\\n]*'");
    if (!re.test(code)) throw new Error(block + '.' + key + ' 자리를 찾지 못했어요');
    return code.replace(re, function (m, head) { return head + "'" + q(value) + "'"; });
  }
  function setNum(code, block, key, value) {
    var n = parseInt(value, 10);
    if (!(n > 0)) throw new Error(key + ' 값은 1 이상의 숫자여야 해요');
    var re = new RegExp('(const ' + block + ' = \\{[\\s\\S]*?\\n[ \\t]*' + key + ':\\s*)\\d+');
    if (!re.test(code)) throw new Error(block + '.' + key + ' 자리를 찾지 못했어요');
    return code.replace(re, function (m, head) { return head + n; });
  }
  function buildBookingCode(template, cfg) {
    var c = template;
    c = setStr(c, 'CONFIG', 'SHOP_NAME', cfg.shopName);
    c = setStr(c, 'CONFIG', 'OWNER_EMAIL', cfg.ownerEmail);
    c = setStr(c, 'CONFIG', 'SHEET_NAME', cfg.sheetName || '예약목록');
    c = setNum(c, 'CONFIG', 'CAPACITY_PER_SLOT', cfg.capacity);
    if (/\n[ \t]*SLOT_MINUTES:/.test(template) && cfg.slotMinutes) c = setNum(c, 'CONFIG', 'SLOT_MINUTES', cfg.slotMinutes);
    var f = cfg.fields || {};
    ['name', 'phone', 'email', 'date', 'time', 'people'].forEach(function (k) {
      if (f[k]) c = setStr(c, 'FIELDS', k, f[k]);
    });
    return c;
  }
  function buildReminderCode(template, cfg) { // 4편 전날 알림 코드에 값을 넣는다 (안내 문구는 여러 줄 가능)
    var c = template, hour = parseInt(cfg.hour, 10);
    if (!(hour >= 0 && hour <= 23)) throw new Error('알림 시각은 0~23 사이 숫자여야 해요');
    c = setStr(c, 'REMIND_CONFIG', 'SHOP_NAME', cfg.shopName);
    c = setStr(c, 'REMIND_CONFIG', 'BOOKING_SHEET', cfg.sheetName || '예약목록');
    c = c.replace(/(const REMIND_CONFIG = \{[\s\S]*?\n[ \t]*HOUR:\s*)\d+/, function (m, head) { return head + hour; });
    var guide = String(cfg.guide || '').split(/\r?\n/).map(q).filter(Boolean).join('\\n');
    return c.replace(/(const REMIND_CONFIG = \{[\s\S]*?\n[ \t]*GUIDE:\s*)'(?:[^'\\\n]|\\.)*'/, function (m, head) { return head + "'" + guide + "'"; });
  }
  function buildWaitlistCode(template, cfg) { // 취소가 나면 대기 손님을 올리는 코드에 값을 넣는다. 정원은 예약 코드와 같은 숫자여야 한다
    var c = template;
    c = setStr(c, 'WAITLIST_CONFIG', 'SHOP_NAME', cfg.shopName);
    c = setStr(c, 'WAITLIST_CONFIG', 'OWNER_EMAIL', cfg.ownerEmail);
    c = setStr(c, 'WAITLIST_CONFIG', 'BOOKING_SHEET', cfg.sheetName || '예약목록');
    return setNum(c, 'WAITLIST_CONFIG', 'CAPACITY_PER_SLOT', cfg.capacity);
  }
  root.buildBookingCode = buildBookingCode; root.buildReminderCode = buildReminderCode; root.buildWaitlistCode = buildWaitlistCode;
  if (typeof module !== 'undefined' && module.exports) module.exports = { buildBookingCode: buildBookingCode, buildReminderCode: buildReminderCode, buildWaitlistCode: buildWaitlistCode };
})(typeof window !== 'undefined' ? window : globalThis);
