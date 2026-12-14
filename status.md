# Status

## 현재 단계
**전체 계획 완료 + 추가 작업 A(그래프 인터랙티브화) 완료**

공개 주소: https://eunbinnn8.github.io/hot-rolling-dashboard/

## 진행 기록
### 2026-12-14
- **1단계** 데이터/ 5개 파일 구조·이상값 조사 (prd.md 3·6절). `차주계획_위험.xlsx` 는 사용 안 함
- 환경: Python 3.13, openpyxl 3.1.5, pandas 없음
- 지표 정의 확정 (prd.md 4·6·7절): 이상값 합계 제외, 불량률 = 불량중량÷생산량, 합격·불량은 생산일자 기준 로트 연결
- 데이터/ 는 가상 데이터로 확인됨 → docs/ 결과 공개 가능
- **2단계** `도구/make_dashboard.py` 집계 부분 작성. 현재는 콘솔 출력만 함
  - 2026-11-24 결과: 생산량 354.2톤, 달성률 96.7%, 합격률 100.0%, 불량률 2.0%, 합계 제외 3로트
  - 라인별 달성률 1라인 97.7 / 2라인 95.8 / 3라인 96.9, 불량률 1.0 / 4.3 / 0.0
  - 관리기준 이탈 3건: 2라인 달성률, 3라인 달성률, HR2611-0431 비가동사유 누락
  - 데이터 확인 필요 6행 (0415, 0416, 0427×2, 0432, 1420)
  - 오류 처리 확인: 없는 날짜(11-30), 날짜 형식 오류(abc) 모두 메시지 내고 종료
  - 정정: HR2611-1420 발생일을 11-14로 잘못 적었음 → 실제 11-24 15:20. prd 수정
- **3단계** 같은 스크립트에 HTML 출력 추가 → `docs/index.html` (약 14KB, 단일 파일)
  - 구성: 경고 배너, 카드 4개, 라인별 표, 달성률·불량률 가로 막대(인라인 SVG, 기준선 점선), 관리기준 이탈, 데이터 확인 필요
  - 기준 이탈 값은 빨간색 + ⚠ 글자, 데이터 확인 필요 행은 노란 배경 + 배지
  - 막대에 마우스를 올리면 값·기준 툴팁(SVG title)
  - 외부 참조(http, script, link, src) 0건 확인
  - Edge headless 스크린샷으로 확인 후 수정: 차트 글자 확대, 값 라벨이 기준선과 겹치는 것 해소, 카드 문구 정리
  - 다크 모드 CSS는 넣었으나 화면으로는 확인하지 않음

- **4단계** `도구/verify_dashboard.py` 작성 (make_dashboard 를 import 하지 않고 prd 정의로 독립 재계산)
  - 대조 항목: 기준일, 카드 4개, 라인별 표 전 칸(4행×10열), 관리기준 이탈, 데이터 확인 필요 로트, 차트 값 라벨 6개, 외부 참조
  - 결과: 51개 중 실패 0개
  - 검산기 자체 확인: HTML 숫자 3곳을 고의로 바꾸자 3개 모두 FAIL → 재생성 후 0개
  - 참고: 제외 전 기준일 생산량 24,464.77톤 = 제외 후 354.19 + 24070(0415) + 20.29×2(0427 중복)

- **5단계(진행 중)** git 2.56.0, gh 2.102.0 설치 확인
  - `.gitignore` 작성 (데이터/, .env, *.pem, *.key, __pycache__, .claude/settings.local.json), `git init -b main`, 8개 파일 스테이징
  - 데이터/ 무시 확인, .env 류 파일 없음, 비밀값 패턴(AIza, sk-, ghp_, password=, api_key=, 개인키) 0건
  - gh 로그인(eunbinnn8, 웹 방식, HTTPS), `gh auth setup-git`
  - git 전역 설정: user.name eunbinnn8, user.email GitHub noreply 주소
  - 첫 커밋 519261d, `gh repo create hot-rolling-dashboard --public` 후 push
  - 저장소: https://github.com/eunbinnn8/hot-rolling-dashboard (PUBLIC, main), 원격 파일 8개 확인, 데이터/ 없음
- **5단계 완료**
- **6단계** `gh api POST repos/.../pages` 로 Pages 활성화 (main 브랜치 /docs)
  - 빌드 상태 built, https://eunbinnn8.github.io/hot-rolling-dashboard/ HTTP 200
  - 공개본과 로컬 docs/index.html 비교: 줄바꿈(CRLF↔LF)만 다르고 내용 동일
- **6단계 완료 — plan 전체 완료**
- **추가 작업 A: 그래프 인터랙티브화**
  - 라인 선택 버튼 + 막대 클릭 → 카드(범위별 값), 표 행 강조, 막대 흐림, 로트·불량 차트, 이탈·확인 목록 연동
  - 즉시 툴팁(마우스·Tab 포커스, Esc 닫기). 문구는 모두 파이썬에서 만들고 스크립트는 textContent 로 표시만
  - 새 차트: 로트별 계획 대비 생산(이상값 로트는 원래 값 + 경고), 불량유형별 불량중량(11-24 는 스크래치 7.08톤 5건)
  - 검산 51 → 173개 항목, 실패 0. 고의 오류 4개(로트 값·카드 JSON·불량유형·외부 script src) 모두 검출 확인
  - 스크린샷 확인: 기본, 2라인 선택+툴팁, 다크 모드(이번에 처음 확인, 이상 없음)
  - HTML 줄바꿈을 LF 로 고정(write_text newline="\n")

## 미결 질문
없음

## 다음 할 일
- 다른 날짜로 갱신할 때: `python 도구/make_dashboard.py YYYY-MM-DD` → `python 도구/verify_dashboard.py YYYY-MM-DD` → 커밋·push
- 제약: 파일 이름 `_2026-11` 이 코드에 고정 → 11월 날짜만 처리
