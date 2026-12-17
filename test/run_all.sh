#!/bin/bash
# 사이트 레시피 테스트를 한 번에 돌린다(2026-12-18). 하나라도 실패하면 끝 코드 1.
cd "$(dirname "$0")/.." || exit 1
fail=0
for f in test/*.test.js; do
  out=$(TZ=Asia/Seoul node "$f" 2>&1); code=$?
  printf '%-34s %s\n' "$f" "$(echo "$out" | tail -1)"
  [ $code -ne 0 ] && { fail=1; echo "$out" | tail -15; }
done
exit $fail
