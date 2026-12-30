---
layout: single
title: "가게에서 쓰는 엑셀·구글 시트 무료 양식 5가지: 알바 급여, 회원 관리, 재고, 견적서, 부가세"
permalink: /sheets/
description: "알바 급여, 회원 관리, 재고관리, 견적서, 간이과세자 부가세를 계산해 주는 빈 양식 5가지를 무료로 내려받을 수 있습니다. 엑셀과 구글 시트에서 모두 열리고, 가입이나 매크로가 없습니다."
excerpt: "알바 급여, 회원 관리, 재고, 견적서, 간이과세자 부가세. 노란 칸만 채우면 나머지를 계산해 주는 빈 양식을 모았습니다. 가입 없이 바로 내려받습니다."
---
{%- comment -%} 양식을 새로 내면 forms 에 한 줄, 아래 고르는 표에 한 줄을 더하고 제목·설명의 '5가지'를 고친다 (2026-12-31) {%- endcomment -%}

가게에서 자주 손으로 계산하는 다섯 가지를 빈 양식으로 만들어 두었습니다. 파일을 받아 **노란 칸만 채우면** 나머지는 수식이 계산해요. 가입할 것도, 돈 낼 것도 없습니다.

| 이런 일이 번거롭다면 | 이 양식을 받으세요 |
|---|---|
| 알바마다 일한 시간과 줄 돈을 따로 두드려 본다 | [알바 급여](#alba) |
| 누구 회원권이 이번 주에 끝나는지 명단을 훑는다 | [회원 관리](#member) |
| 재료가 떨어진 걸 주문이 들어온 뒤에 안다 | [재고관리](#stock) |
| 견적서의 부가세와 한글 금액을 손으로 적는다 | [견적서](#quote) |
| 1월에 낼 부가세가 얼마일지 모른다(간이과세자) | [부가세 어림](#vat) |

## 알바 급여 {#alba}

날짜와 출근·퇴근 시간을 적으면 그날에 맞는 시급을 골라 알바마다 급여를 더해 줍니다. 2026년 12월 31일까지는 10,320원, 2027년 1월 1일부터는 10,700원으로 계산하고, 쉰 시간도 빼요. 주휴수당은 들어 있지 않습니다.

<img src="{{ '/assets/images/alba-pay-2027/04-form-hours.webp' | relative_url }}" alt="알바 급여 양식의 예시 탭. 이름, 날짜, 출근, 퇴근을 적으면 근무시간, 시급, 하루 급여가 나오고 오른쪽에 사람별 합계가 있다" width="760" height="116" loading="lazy">

<p><a class="btn btn--primary" href="{{ '/assets/files/alba-pay-2027.xlsx' | relative_url }}" download>알바 급여 양식 내려받기 (xlsx, 36KB)</a></p>

쓰는 방법과 수식 설명: [알바 급여 계산하기]({{ '/alba-pay-2027/' | relative_url }})

## 회원 관리 {#member}

헬스장·PT·레슨처럼 회원권을 파는 곳에서 씁니다. 시작일과 개월 수를 적으면 만료일이, 출석 날짜를 적으면 남은 횟수가 나와요. 곧 끝나는 회원은 줄 색이 바뀝니다.

<img src="{{ '/assets/images/member-sheet/00-result.webp' | relative_url }}" alt="회원 관리 양식의 회원 표. 만료일과 남은 횟수, 상태가 있고 곧 끝나는 줄은 주황색이다" width="760" height="188" loading="lazy">

<p><a class="btn btn--primary" href="{{ '/assets/files/member-sheet.xlsx' | relative_url }}" download>회원 관리 양식 내려받기 (xlsx, 약 390KB)</a></p>

쓰는 방법과 아침마다 메일로 알림 받기: [회원 관리 양식]({{ '/member-sheet/' | relative_url }})

## 재고관리 {#stock}

들어온 수량과 나간 수량을 적으면 지금 수량을 계산하고, 정해 둔 수량보다 적어진 재료를 빨갛게 칠해 줍니다. 모자란 수량도 함께 나와요.

<img src="{{ '/assets/images/low-stock/00-result.webp' | relative_url }}" alt="카페 재고표. 기준보다 적게 남은 원두, 종이컵, 초코 소스 세 줄만 빨갛게 칠해져 있다" width="760" height="454" loading="lazy">

<p><a class="btn btn--primary" href="{{ '/assets/files/stock-sheet.xlsx' | relative_url }}" download>재고관리 양식 내려받기 (xlsx, 103KB)</a></p>

쓰는 방법과 직접 만드는 법: [재고관리 양식]({{ '/low-stock-highlight/' | relative_url }})

## 견적서 {#quote}

품목을 고르고 수량을 적으면 공급가액, 세액, 합계와 '일금 …원정' 한글 금액까지 나옵니다. 부가세는 따로·포함·없음 가운데 고르고, A4 한 장으로 인쇄돼요.

<img src="{{ '/assets/images/quote-form/00-result.webp' | relative_url }}" alt="견적서 양식. 합계 금액 줄에 한글 금액과 숫자가 함께 적혀 있고 아래에 품목 다섯 줄과 세액이 있다" width="760" height="270" loading="lazy">

<p><a class="btn btn--primary" href="{{ '/assets/files/quote-sheet.xlsx' | relative_url }}" download>견적서 양식 내려받기 (xlsx, 28KB)</a></p>

쓰는 방법과 1원이 어긋나는 까닭: [견적서 양식]({{ '/quote-form/' | relative_url }})

## 부가세 어림(간이과세자) {#vat}

간이과세자가 2027년 1월 25일까지 낼 부가세를 미리 어림합니다. 업종을 고르고 2026년 매출을 달마다 적으면 카드 매출 공제와 납부 면제까지 계산해요. 신고서가 아니라 어림값이니, 신고할 금액은 홈택스나 세무사에게 확인하세요.

<img src="{{ '/assets/images/simple-vat-2027/00-result.webp' | relative_url }}" alt="부가세 어림 양식. 1년 매출과 매출에 붙는 세금, 빼 주는 돈, 낼 돈이 차례로 나온다" width="760" height="359" loading="lazy">

<p><a class="btn btn--primary" href="{{ '/assets/files/simple-vat-2027.xlsx' | relative_url }}" download>부가세 어림 양식 내려받기 (xlsx, 13KB)</a></p>

쓰는 방법과 어느 칸에 적는지: [부가세 어림 양식]({{ '/simple-vat-2027/' | relative_url }})

## 받은 파일 여는 법

- **엑셀:** 받은 파일을 그대로 엽니다. '제한된 보기'라고 나오면 `편집 사용`을 누르세요.
- **구글 시트:** 새 시트를 만들고 **파일 → 가져오기 → 업로드**에서 받은 파일을 고르세요.
- 양식마다 '예시' 탭이 있어서, 어떻게 적는지 보고 빈 탭에 적으면 됩니다.

그림 속 이름과 숫자는 모두 지어낸 예시입니다. 양식과 글은 AI(Claude)가 만들었고, 무엇을 확인했는지는 각 글 끝에 적어 두었습니다.
{: .notice--ai}
