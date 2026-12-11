---
layout: single
title: 개인정보처리방침
permalink: /privacy/
excerpt: AI다해드림 사이트(dahae.superblog.kr)와 유튜브 업로드 도구, 스레드 게시 도구의 개인정보처리방침입니다. 이 사이트는 회원 가입·문의 양식이 없어 이름이나 연락처를 받지 않고, 방문 통계는 Google 애널리틱스로 봅니다. 데이터 삭제를 요청하는 방법도 적어 두었습니다.
---

이 방침은 **AI다해드림**이 운영하는 이 사이트(dahae.superblog.kr), AI다해드림 유튜브 채널에 영상을 올리는 내부 업로드 도구("AI다해드림 업로더"), 스레드 계정을 운영하는 내부 도구("AI다해드림 게시 도구")에 적용됩니다.

## 이 사이트

- 회원 가입, 댓글, 문의 양식이 없어 이름·연락처·이메일 같은 정보를 받지 않습니다.
- 2026년 12월 11일부터 방문 통계를 보려고 Google 애널리틱스를 씁니다. 어떤 글을 몇 번 봤는지, 어디에서 들어왔는지, 어떤 기기인지 같은 정보가 쿠키와 함께 Google로 가고, Google이 자체 방침에 따라 처리합니다. 저희는 누가 방문했는지 알 수 없는 모인 숫자만 봅니다. 원하지 않으면 브라우저의 쿠키 차단이나 [Google 애널리틱스 차단 부가 기능](https://tools.google.com/dlpage/gaoptout)으로 끌 수 있습니다.
- 사이트는 GitHub Pages로 제공되며, 접속 기록은 GitHub가 자체 방침에 따라 처리할 수 있습니다.
- 일부 글에는 YouTube 영상이 개인정보 보호 강화 모드(youtube-nocookie.com)로 들어가 있습니다. 영상을 재생하면 YouTube(Google)가 자체 방침에 따라 정보를 처리할 수 있습니다.

## AI다해드림 업로더 (YouTube Data API 사용)

- 이 도구는 AI다해드림이 **자기 채널에 영상을 올리고 제목·설명을 관리**하는 데만 씁니다. 다른 사람의 구글 계정으로 로그인하게 하거나 그 데이터를 모으지 않습니다.
- 받는 권한: YouTube 영상 업로드와 내 채널 영상 관리(YouTube Data API). 이 권한으로 얻은 정보는 업로드 결과(영상 ID, 처리 상태) 확인에만 쓰고, 제3자에게 제공·판매하지 않습니다.
- 인증 토큰은 운영 서버의 관리자 전용 파일에만 저장하며, 필요 없어지면 삭제합니다. 사용자는 언제든지 [Google 계정 권한 설정](https://myaccount.google.com/permissions)에서 접근 권한을 철회할 수 있습니다.
- YouTube 이용에는 [YouTube 서비스 약관](https://www.youtube.com/t/terms)과 [Google 개인정보처리방침](https://policies.google.com/privacy)이 함께 적용됩니다.
- Google API에서 받은 정보의 사용은 [Google API 서비스 사용자 데이터 정책](https://developers.google.com/terms/api-services-user-data-policy)(제한적 사용 요건 포함)을 따릅니다.

## AI다해드림 게시 도구 (Threads API 사용)

- 이 도구는 AI다해드림의 스레드 계정(@ai.dahae) **한 개에서만** 씁니다. 다른 사람이 이 도구로 로그인하지 않습니다.
- 하는 일: 우리 계정에 글 올리기, 우리 글에 달린 답글 읽고 답하기, 공개 글을 키워드로 찾아 보고 관련 있는 글에 사람이 고른 답글 하나를 달기, 우리 글 조회수 보기.
- 키워드 검색으로 본 다른 사람의 공개 글과 계정 이름은 그 자리에서 답글을 고르는 데만 쓰고, 따로 모으거나 저장하거나 제3자에게 제공·판매하지 않습니다(검색 결과는 7일 안에 서버에서 지웁니다).
- 인증 토큰은 운영 서버의 관리자 전용 파일에만 저장합니다. 연결은 Threads 앱의 설정 → 계정 → 웹사이트 권한에서 언제든 끊을 수 있습니다.

## 데이터 삭제 요청 {#data-deletion}

이 사이트와 위 도구가 갖고 있는 정보를 지우고 싶으면 [GitHub 이슈](https://github.com/fffight88/gsheet-recipes/issues)에 "데이터 삭제 요청"과 계정 이름(예: 스레드 @아이디)을 남겨 주세요. 7일 안에 서버에 남은 관련 기록(검색 결과·답글 기록)을 지우고 이슈에 처리 결과를 답합니다. 우리가 단 답글을 지워 달라는 요청도 같은 방법으로 받습니다.

## English summary

This site (dahae.superblog.kr) has no sign-up, comment or contact form and does not ask for names or contact details. Since 2026-12-11 it uses Google Analytics to see aggregate visit statistics (pages viewed, referrers, device type); this uses cookies and the data is processed by Google under its own policy. Visitors can opt out with browser cookie settings or the Google Analytics opt-out add-on.

AI다해드림 Uploader is an internal tool that uploads videos to AI다해드림's own YouTube channel via the YouTube Data API. It does not collect data from other users, does not share or sell any data, and stores its OAuth token only on the operator's server. Access can be revoked at any time at https://myaccount.google.com/permissions. Use of information received from Google APIs adheres to the Google API Services User Data Policy, including the Limited Use requirements.

AI다해드림 Posting Tool uses the Threads API only for AI다해드림's own Threads account (@ai.dahae): publishing our posts, reading and replying to replies on our posts, searching public posts by keyword and posting one human-selected reply to a relevant post, and reading insights for our posts. Public posts and usernames seen through keyword search are used only to choose a reply at that moment; they are not collected, stored long-term, shared or sold (search results are deleted from our server within 7 days). The token is stored only on the operator's server. **Data deletion:** open an issue at https://github.com/fffight88/gsheet-recipes/issues titled "Data deletion request" with your account name; we delete related records within 7 days and reply on the issue.

## 문의

[GitHub 이슈](https://github.com/fffight88/gsheet-recipes/issues)로 알려 주세요.

시행일: 2026년 11월 26일 (스레드 도구·데이터 삭제 항목 추가: 2026년 12월 7일)
