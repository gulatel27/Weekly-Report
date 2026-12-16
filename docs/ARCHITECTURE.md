# 소스 구성과 동작 프로세스

## 전체 흐름

```text
run-final.bat
  -> scripts/read-report-dates.py
  -> npm run download
     -> scripts/download-rockpaper-weekly.js
  -> scripts/build-weekly-report.py
  -> 선택: scripts/apply-to-sharepoint-workbook.py
```

## 1. 실행 입력 처리

`run-final.bat`이 `scripts/read-report-dates.py`를 실행합니다.

`read-report-dates.py`는 사용자에게 아래 값을 입력받습니다.

- 조회 시작일 (엔터만 누르면 이번 주 월요일)
- 조회 종료일 (엔터만 누르면 시작일 + 6일)
- 요약 방식: LLM 또는 로컬

입력값은 `logs\report-dates.cmd`에 저장되고, `run-final.bat`은 이 파일을 `call`해서 환경 변수로 불러옵니다.

```text
REPORT_START_DATE=YYYY-MM-DD
REPORT_END_DATE=YYYY-MM-DD
REPORT_SUMMARY_MODE=llm|local
```

## 2. Rockpaper 다운로드

`scripts/download-rockpaper-weekly.js`는 Playwright로 Rockpaper에 접속합니다.

기본 동작:

1. `https://rockpaper.rockplace.com/` 접속
2. 좌측 `통계` 클릭
3. `주간업무보고` 클릭
4. 작업일 시작일/종료일 입력
5. 부서명에서 `DS G` 선택
6. 검색
7. 엑셀 다운로드
8. 다운로드 파일을 `downloads`에 저장

브라우저 프로필은 `.rockpaper-browser-profile`에 저장되어 로그인 상태를 재사용합니다.

## 3. 다운로드 데이터 정리

`scripts/build-weekly-report.py`는 `downloads`에서 최신 `주간업무보고*.xlsx`를 찾습니다.

처리 내용:

- `부서명`이 `DS 2T`인 행만 유지
- 요청 시작일/종료일 밖의 작업일시가 있으면 오류 처리
- `지원내역` 텍스트에서 `종류`, `지원내용`, `상세내용`, `이슈` 값을 추출
- `이슈 : "Yes"`인 행을 주간 주요 이슈 대상으로 분류

## 4. 최종 보고서 생성

최종 보고서 템플릿은 프로젝트의 `Template` 폴더의 최신 `락플레이스-지원부문_주간보고_*.xlsx`를 사용합니다.

생성 로직:

- `DS-2팀` 시트만 유지
- 보고서 화면 확대를 100%로 설정
- `2. 주간 주요 이슈` 작성
- `3. 주간 지원 요약` 작성
- `4. Presales 지원사항` 작성
- 전체 세로 정렬을 가운데 맞춤으로 정리
- 불필요한 중간 가로선 제거
- 우측 외곽선 유지
- 병합 셀 겹침 검증
- 저장 대상 파일이 열려 있으면 타임스탬프 파일명으로 자동 저장

## 5. 주간 주요 이슈 작성

대상 조건:

```text
지원내역 안에 이슈 : "Yes"   (대소문자 구분 없음)
```

그룹 기준: 고객사명 + 지원내용(없으면 상세내용 일부)

출력 형식:

2026-12 부서장 주간보고 작성 가이드(현황·리스크·향후 계획·의사결정 중심)를 따릅니다.

```text
고객사 지원 업무 - 핵심 진행 현황 (엔지니어1, 엔지니어2 / 12/2, 12/3)
     - 이번주 : 금주 수행 업무 및 주요 결과
     - 상태 : 누적 진행 현황, 주요 문제, 조치 결과 및 리스크
     - 향후 계획 : 잔여 업무, 조치 담당 및 목표 일정
     - 요청 : 부서장의 의사결정 및 지원 필요 사항
```

- 향후 계획과 요청이 모두 없으면 `- 향후 계획 및 요청 : 없음` 한 줄로 씁니다. 하나만 있으면 다른 쪽은 `없음`
- 상태가 비면 `특이사항 없음`
- 제목 줄은 검은색 굵게, 항목 줄은 빨간색 굵게
- 제목은 `지원내용` 값에서 `(파견)`을 빼고 `고객사_제품`의 `_`를 공백으로 바꿉니다. 제목에 고객사명이 없으면 앞에 붙입니다(`(주)` 제외)
- 날짜는 작업일 `월/일` 오름차순. 그룹의 모든 건이 `파견`이면 `상주지원`

### LLM 미사용 (상세내용 기반)

Rockpaper `상세내용` 원문을 줄 단위 항목으로 바꾼 뒤(라벨·`구성`·`N/A`·제목 반복 줄 제거, `:`/`ㄴ`/번호/SQL 줄은 위 항목의 하위로 묶음) 키워드로 칸을 나눕니다.

| 칸 | 기준 (위에서부터 먼저 맞는 것) |
| --- | --- |
| 요청 | `의사결정`, `결정 필요`, `인력 추가/배정`, `구매/승인 필요` 등 |
| 향후 계획 | `예정`, `계획`, `추후`, `차주`, `향후`, `재방문`, `재지원`, `하기로 함` |
| 상태 | `원인`/`기타 특이사항`/`이슈` 라벨, `장애`, `오류`, `지연`, `취소`, `연기`, `미완료`, `잔여`, `N/M`, `%`, `정상`, `복구` 등 |
| 이번주 | 나머지. 비면 지원내용 제목 |

하위 항목은 `상위: 하위1, 하위2`로 한 줄에 붙이고, 같은 칸의 항목은 `. `로 잇습니다. 핵심 진행 현황은 `N/M` 진행률 → `미완료 사항 있음` → `진행 중`(향후 계획 있음) → `상주지원 진행 중`(파견) → `지원 완료` 순서로 정합니다.

### LLM 사용

OpenAI 호환 Chat Completions API에 그룹의 원문과 예시 3건(장애 조치 완료, 업그레이드 진행 중, 정상 점검)을 보내고 JSON으로 받습니다(`json_mode`).

```json
{"title": "", "headline": "", "this_week": "", "status": "", "plan": "", "request": ""}
```

- 입력에 없는 계획·일정·리스크·요청은 만들지 않음. 요청은 부서장 결정·조직 지원이 필요하다고 드러난 경우만
- 특이사항 없이 끝난 업무는 짧게, 장애·미완료·지연·리스크는 상태와 향후 계획에 분명하게
- 버전·설정 변경은 `A → B`, SQL은 의미로 요약, 명사형 종결
- 코드 후처리: `~ 예정`으로 끝나는 문장은 향후 계획으로 옮기고, 상태에 문제가 적혀 있으면 `특이사항 없음`을 뺍니다
- 원문 대조: 제목에 원문(고객사명·제품명·지원내역)에 없는 단어가 있으면 프로그램 제목을 씁니다. 원문에 예정·계획 표현이 없으면 LLM의 향후 계획은 버리고, 핵심 현황·이번주·상태의 `예정`/`준비 중` 표현도 지웁니다
- 입력된 지원건은 이미 수행한 업무로 보고 쓰도록 지시합니다(미리 등록된 주말 일정이 `지원 예정`으로 나오지 않게)

API 오류가 나면 이번 실행의 나머지 이슈 전체를, 응답 형식이 잘못되면 해당 이슈만 상세내용 기반 출력으로 전환합니다.

## 6. 주간 지원 요약 집계

시간대 집계:

| 항목 | 기준 |
| --- | --- |
| 주간 | 평일 06:00 이상 18:00 미만 |
| 야간 | 평일 18:00 이상 22:00 미만 |
| 심야 | 평일 22:00 이상 또는 06:00 미만 |
| 휴일 | 토요일, 일요일 전체 |

종류 집계:

- 설치
- 지원
- 점검
- Presales
- 파견

본문의 `종류`가 `미팅`이면 `지원`으로 합산합니다. 본문에 종류가 없는 건은 집계에서 제외합니다.

시간대 총합과 종류 총합이 다르면 집계 오류로 보고 중단합니다.

## 7. Presales 지원사항 작성

`종류`가 `Presales`인 행을 대상으로 작성합니다.

| 보고서 컬럼 | 원본 컬럼 |
| --- | --- |
| 일시 | 작업시작일시의 월/일 |
| 엔드유저 | 고객사명 |
| 종류 | Presales |
| 지원 내용 | 지원내역의 지원내용 |
| 담당 | 엔지니어 |
| 영업 | 담당영업 |
| 영업부서 | 공란 |
| 제품 | 제품명 |

기본 3행보다 Presales 건수가 많으면 행을 추가해서 작성합니다.

## 8. SharePoint 반영

`scripts/apply-to-sharepoint-workbook.py`는 생성된 DS-2팀 보고서 시트를 SharePoint 원본 엑셀 파일에 복사합니다.

Excel Online에 직접 붙여넣을 때 열 너비, 병합, 행 높이, 테두리가 깨지는 문제를 피하기 위한 방식입니다.

기본은 원본 파일을 직접 덮어쓰지 않고 `_DS2업데이트.xlsx` 사본을 생성합니다.

## 9. 파일 구성

```text
.
├─ run-final.bat
├─ run-download.bat
├─ run-download-headless.bat
├─ run-weekly-report.bat
├─ run-weekly-report-headless.bat
├─ run-weekly-report-lastweek-test.bat
├─ run-create-form.bat
├─ run-apply-to-sharepoint.bat
├─ package.json
├─ package-lock.json
├─ config
│  └─ llm.example.json
├─ scripts
│  ├─ read-report-dates.py
│  ├─ download-rockpaper-weekly.js
│  ├─ build-weekly-report.py
│  ├─ create-weekly-report-form.py
│  └─ apply-to-sharepoint-workbook.py
└─ docs
   ├─ USAGE.md
   └─ ARCHITECTURE.md
```

## 10. 커밋 제외 대상

아래 파일은 실행 환경 또는 개인정보가 포함될 수 있어 저장소에 올리지 않습니다.

- `config/llm.local.json`
- `.rockpaper-browser-profile`
- `node_modules`
- `logs`
- `outputs`
- `backups`
- 엑셀 산출물
- Python 캐시 파일
