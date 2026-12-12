---
inclusion: always
---

# 프로젝트 기록 허브 (Project Hub)

이 프로젝트는 작업 맥락을 Notion의 "프로젝트 기록 허브" 페이지에 기록합니다.
새 대화나 작업을 시작하기 전에, 아래 허브 페이지를 Notion MCP로 먼저 읽고
목표·현재 상태·결정과 이유·다음 작업을 복원한 뒤 이어서 진행하세요.

## 허브 페이지 위치
- 제목: 프로젝트 기록 허브 — jiyong0729 개인 홈페이지
- Notion URL: https://app.notion.com/p/40929c5f23a081d8a625f9405b834528
- 페이지 ID: 40929c5f-23a0-81d8-a625-f9405b834528

## 작업 규칙
- 작업을 시작할 때: 위 허브를 `notion.fetch`로 읽어 현재 상태와 다음 작업을 파악한다.
- 의미 있는 작업을 마쳤을 때: 허브에 완료한 것 / 막힌 점 / 다음 작업을 간단히 기록(update_page)한다.
- 다른 사람의 Notion 페이지를 추측해서 사용하지 않는다. 반드시 위 페이지만 사용한다.

## 프로젝트 기본 정보 (개인 홈페이지)
- 로컬 폴더: c:\Users\PC2601\jiyong0729-del.github.io
- GitHub 저장소: https://github.com/jiyong0729-del/jiyong0729-del.github.io
- 배포(Netlify): https://dashing-hotteok-73d994.netlify.app
- 배포(GitHub Pages): https://jiyong0729-del.github.io
- 데이터 저장소: Supabase (방명록 guestbook 테이블)

## 팀 프로젝트 (제육) — 현재 메인 작업
- 팀명: 제육 · 팀원: 이경민(20245245), 정지용(20262089)
- 현재 주제: "뭔데 이거? — 설명 없는 자료 해독기" (이미지를 넣으면 AI가 해설 + 놓치기 쉬운 포인트를 짚어줌)
- 이전 주제: "학식 줄서서"(실시간 줄·한줄평). Sprint 1에서 AWS로 배포·검증 완료했으나, 빈 사이트 함정 때문에 주제 전환. 기존 자원·기록은 증빙으로 보존.
- AWS 리전: ap-southeast-2 (시드니) — 학교 조직 SCP로 us-east-1은 Lambda/DynamoDB/API/EC2 차단됨, 시드니는 전부 가능
- AWS 계정: 498770769124

### 자료 해독기 자원 (시드니)
- 배포 URL: https://qdeyped8hc.execute-api.ap-southeast-2.amazonaws.com/
- Lambda: jaryo-app (python3.12, handler=lambda_function.handler, timeout 30s, mem 256MB)
- API Gateway: jaryo-api (ID qdeyped8hc, HTTP API, $default → Lambda)
- DynamoDB: jaryo-history (키 id HASH, PAY_PER_REQUEST) — 분석 기록 저장
- Bedrock: apac.amazon.nova-lite-v1:0 (멀티모달 비전, 이미지 해설). 역할 haksik-lambda-role에 bedrock:InvokeModel 권한 추가함
- S3: haksik-media-498770769124 (테스트용, 현재 미사용)
- 로컬 작업 폴더: c:\Users\PC2601\jaryo-team (lambda_function.py, page.html, function.zip)

### 학식 줄서서 자원 (시드니, 보존)
- 배포 URL: https://zoah7jqt5h.execute-api.ap-southeast-2.amazonaws.com
- Lambda: haksik-app · API Gateway: haksik-api(zoah7jqt5h) · DynamoDB: haksik-status
- 로컬: c:\Users\PC2601\haksik-team

### 팀 Notion 페이지
- 자료 해독기 팀 페이지: https://app.notion.com/p/42929c5f23a081afaddcd3382fd6074f (ID 42929c5f-23a0-81af-addc-d3382fd6074f)
- 학식 줄서서 Sprint 1 페이지(보존): https://app.notion.com/p/42529c5f23a081a38689f6d18d2079f5

## 공통 규칙 (팀 프로젝트)
- AWS는 반드시 ap-southeast-2(시드니) 사용. CLI 명령마다 --region ap-southeast-2 명시.
- 비밀값(키·토큰·자격증명)은 기록하지 않는다.
- 파괴적 작업(자원 삭제 등) 금지. 기존 학식 자원은 증빙으로 남긴다.
- 실제 수행·검증한 결과만 정직하게 기록한다.
