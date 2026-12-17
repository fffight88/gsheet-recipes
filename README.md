# AI다해드림 · 업무 자동화 레시피

https://dahae.superblog.kr/

구글폼·구글시트·앱스스크립트 레시피 모음. 글과 코드는 AI(Claude)가 작성하고, `test/`의 테스트로 로직을 확인한다.

- 테스트: **`bash test/run_all.sh`로 전부 한 번에**(2026-12-18). 하나씩은 `node test/booking.test.js`, `TZ=Asia/Seoul node test/calendar.test.js`, `node test/reminder.test.js`, `node test/summary.test.js`, `node test/merge.test.js`, `node test/monthly.test.js`(예약 세트 PREMIUM 월별 현황, 사이트 글 없음), `node test/monthly-dashboard.test.js`, `node test/salesreport.test.js`, `node test/waitlist.test.js`, `node test/pass.test.js`, `node test/generator.test.js`
