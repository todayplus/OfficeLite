# 오피스 라이트 (OfficeLite) v1.0.5

문서(.docx)·스프레드시트(.xlsx)·프레젠테이션(.pptx)을 **열고, 작성하고, 고치고, 저장하는** 가벼운 사무용 앱입니다.
같은 코드로 **웹앱(PWA)** 과 **윈도우 앱(Electron)** 두 가지로 씁니다.

© 2026 jkwoo. All rights reserved.

## 주요 기능

| 구분 | 기능 |
|---|---|
| 공통 | 탭으로 여러 파일 동시 작업(끌어서 순서 바꾸기·새 창으로 꺼내기) · 원본에 바로 저장 · 복구용 자동 백업 · 최근 파일 · 찾기/바꾸기 · 인쇄 미리보기·PDF 저장 · 다크 모드 · 화면 크기 조절 · 업무 서식 11종 |
| 문서 | 글자·문단 서식, 제목 스타일, 목록, 표(병합·음영·테두리), 그림, 링크, 머리글/바닥글·쪽 번호, 용지·여백, 탐색 창, 글자 수, **문서 비교(변경 추적 .docx 저장)** |
| 스프레드시트 | 수식(300여 개 함수: VLOOKUP·XLOOKUP·SUMIFS·COUNTIF 등), 자동 합계, 채우기 핸들, 셀 서식, 병합, 정렬, 필터, 틀 고정, 조건부 서식(데이터 막대·색조 포함), 드롭다운 목록, 중복 제거, 메모·링크, 차트 7종, 그림, CSV |
| 프레젠테이션 | 슬라이드 레이아웃 7종, 테마 7종, 도형 24종, 텍스트 상자·그림·표, 맞춤 안내선·정렬·배분·회전, 발표자 노트, 슬라이드 쇼(발표자 노트·검은 화면), 유인물 인쇄 |
| 앱 간 연계 | 시트 범위/차트 → 문서·슬라이드, 문서 제목 구조 → 슬라이드, 문서 표 → 시트, 슬라이드 개요 → 문서 |

## 폴더 구성

```
OfficeLite/
├─ web/                  웹앱 (GitHub Pages에 그대로 올리는 폴더)
│  ├─ index.html         앱 화면
│  ├─ manual.html        사용 설명서 (manual/ 에 화면 캡처)
│  ├─ js/                앱 코드 (core·fileio·ui·print·word·compare·formula·excel*·ppt*·bridge·templates·shell)
│  ├─ vendor/            오픈소스 라이브러리 (필요할 때만 불러옴)
│  ├─ css/ icons/        스타일·아이콘
│  ├─ manifest.webmanifest, sw.js   PWA 설치·오프라인
│  └─ THIRD_PARTY_NOTICES.txt
├─ electron/             윈도우 앱 (main.js, preload.js)
├─ build/                앱 아이콘 (icon.ico, icon.png)
├─ .github/workflows/    pages.yml (웹 배포), windows.yml (설치 파일 빌드)
├─ package.json          Electron·electron-builder 설정 (파일 연결 docx/xlsx/pptx/csv)
└─ THIRD_PARTY_NOTICES.txt
```

## 실행

### 웹앱
빌드가 필요 없습니다. `web` 폴더를 아무 정적 서버로 열면 됩니다.

```bash
npx http-server web -p 8080 -c-1   # 또는 npm run web
```

크롬·엣지에서는 연 파일에 바로 저장되고, 주소창의 설치 버튼으로 PC 앱처럼 설치할 수 있습니다(설치하면 .docx·.xlsx·.pptx 파일 연결도 됩니다).

### 윈도우 앱 (개발 중 실행)

```bash
npm install
npm start                       # 개발 실행
npm start -- "C:\경로\보고서.docx"   # 파일을 열면서 실행
```

### 윈도우 설치 파일 만들기

```bash
npm run dist     # dist/OfficeLite-Setup-1.0.5.exe, dist/OfficeLite-Portable-1.0.5.exe
```

또는 GitHub에 `v1.0.0` 같은 태그를 올리면 **윈도우 앱 빌드** 워크플로가 설치 파일을 만들어 릴리스에 첨부합니다. Actions 탭에서 수동 실행하면 아티팩트로 내려받을 수 있습니다.

## GitHub 배포

1. 저장소(예: `todayplus/OfficeLite`)에 이 폴더를 올립니다.
2. Settings → Pages → Source를 **GitHub Actions**로 바꿉니다.
3. `main`에 올리면 **웹앱 배포** 워크플로가 `web` 폴더를 Pages에 배포합니다. (`web/_samples`는 제외)

## 버전 올리기

`package.json`의 `version`, `web/js/core.js`의 `OL.VERSION`, `web/sw.js`의 `CACHE` 이름, `web/manual.html`의 버전 표기를 함께 바꿉니다. `sw.js`의 `CACHE` 이름을 바꿔야 설치된 웹앱이 새 파일을 받습니다.

## 알아 둘 점

- .doc·.xls·.ppt(예전 형식)와 .hwp는 열지 않습니다.
- MS 엑셀에서 만든 차트·피벗·매크로, 파워포인트의 SmartArt·차트·애니메이션은 불러오지 못하며, 저장하면 빠질 수 있습니다. 해당 파일은 열 때 안내가 나옵니다.
- 이 앱에서 만든 차트는 .xlsx에 그림으로 저장되고, 이 앱으로 다시 열면 편집 가능한 차트로 복원됩니다.
- 코드 서명이 없는 설치 파일은 처음 실행할 때 윈도우 SmartScreen 경고가 나올 수 있습니다(추가 정보 → 실행).

## 변경 내역

- **v1.0.5** (2026-12-17): 문서 첫 줄이 위 여백이 있는 제목일 때 쪽 구분선이 그만큼 위로 어긋나 글자와 겹치던 문제 수정 (쪽 계산 기준을 본문 영역 맨 위로)
- **v1.0.4** (2026-12-17): 탭 끌기 추가 — 탭 줄에서 순서 바꾸기, 창 밖(또는 탭 줄 아래)으로 끌어 놓으면 새 창에서 열기(저장 안 한 변경·저장 위치 유지), 윈도우 앱에서는 다른 창 위에 놓아 합치기. 창이 여러 개일 때 다른 창에 열린 문서를 '복구할 문서'로 잘못 보여 주지 않게 함
- **v1.0.3** (2026-12-16): 문서의 쪽 구분선이 문장 한가운데를 가로지르던 문제 수정. 줄은 나누지 않고 다음 쪽으로 넘기며, 직접 넣은 페이지 나누기, 문단 첫·끝 줄 홀로 남기지 않기, 제목은 다음 문단과 함께 두기를 반영해 쪽 수를 계산
- **v1.0.2** (2026-12-16)
  - 탭의 닫기(×) 단추가 눌리지 않던 문제 수정
  - 머리글(로고·주소 등)이 위 여백보다 크면 Word처럼 본문을 아래로 밀어 겹치지 않게 함
  - 문서의 표·행 크기가 실제의 75%로 작게 보이던 문제(pt 단위 환산) 수정, 세로로 병합한 칸 옆에 빈칸이 하나 더 생기던 문제 수정
  - Word의 "첫 페이지를 다르게" 지원: 첫 쪽 머리글(레터헤드 등)은 첫 쪽에만, 둘째 쪽부터는 원래 머리글로 표시·인쇄·저장 (전에는 저장하면 레터헤드가 모든 쪽에 들어갔음). [삽입] → [첫 페이지만] 단추 추가
  - 머리글·바닥글 위치(가장자리에서의 거리)를 원본 그대로 유지
- **v1.0.1** (2026-12-16): 파일을 창으로 끌어다 놓아도 열리지 않던 문제 수정. 읽지 못한 파일은 안내 메시지 표시.
- **v1.0.0** (2026-12-16): 첫 공개.

## 라이선스

앱 코드: © 2026 jkwoo. All rights reserved. (오픈소스 라이선스가 아닙니다)

포함된 오픈소스 라이브러리: JSZip(MIT), docx-preview(Apache-2.0), docx(MIT), ExcelJS(MIT), formula.js(MIT), SSF(Apache-2.0), Chart.js(MIT), PptxGenJS(MIT), jsdiff(BSD-3-Clause), Electron(MIT). 전문은 `THIRD_PARTY_NOTICES.txt`에 있습니다.

Microsoft, Word, Excel, PowerPoint, Microsoft 365는 Microsoft Corporation의 상표이며, 이 앱은 Microsoft와 관련이 없습니다.
