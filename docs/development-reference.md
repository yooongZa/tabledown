# TableDown 개발 참고: 상세 검증 절차와 결정 기록

현재 세션의 공통 작업 규칙과 작업별 읽기 순서는 [AGENTS.md](../AGENTS.md)를 따른다. 아래에는 기존 상세 절차, 회귀 사례와 결정 근거를 보존한다.

Tabledown 은 macOS 메뉴바 앱으로, 클립보드를 감시하며 **Excel/Sheets ↔ Markdown 표**를
양방향 변환한다. 핵심 로직은 `tablemark/app.py` 의 `TabledownApp._converted_clipboard` 와
`tablemark/converter/` 에 있다.

개인프로젝트로 브런치를 새로 만들 필요는 없다. 다만 작업사항 및 히스토리를 커밋단위로 잘 정리하도록 한다.


## 막 진입했다면 (30초 오리엔테이션)

1. `CHANGELOG.md` 맨 위(`[Unreleased]`·최신 버전) → 지금 어디까지 왔고 뭐가 검증됐나
2. vault 백로그 `~/Documents/wiki-yongza/wiki/projects/tabledown.md` § 📥 → 다음 할 일
3. 아래 리포 지도 (신규 세션 필독) → 코드 어디부터 볼지

## 규칙

- 계획·백로그는 vault 노트가 단일 진실 — 이 repo 에 TODO 파일을 두지 않는다
- **새 .md 문서는 만들기 전에 사용자 컨펌** — 기본은 이 파일·CHANGELOG·기존 docs 갱신
- 변경마다 검증 방법을 CHANGELOG 에 남긴다 (테스트/실제 Windows 검증 구분)

(표준: vault `wiki/meta/project-kickoff.md`)

## 리포 지도 (신규 세션 필독)

### 두 플랫폼 구조
- **macOS 앱**: `tablemark/` (진입점 `run.py` → `tablemark.app.main`). rumps 메뉴바 앱.
- **Windows 트레이 포트**: `windows/tabledown_windows/` (진입점 `windows/run_windows.py` → `tabledown_windows.app.main`). pystray 트레이 앱.
- **이름 유래(헷갈림 주의)**: 앱 이름은 **Tabledown**, 파이썬 패키지명은 **`tablemark`**(옛 이름 TableMark 잔재 — 에셋에도 남음, 예 `assets/TableMark.icns`), 리포 폴더명은 **`t2m`**. 셋 다 같은 앱을 가리킨다.

### 변환 코드 — 공유 vs 중복 (수정 시 동기화 판단)
- **순수 변환 로직은 공유**: `windows/tabledown_windows/conversion.py` 는 `tablemark.converter`(`html_to_md`·`md_to_tsv` 등)를 **import 해서 쓴다**(로직 복제 아님). 따라서 `tablemark/converter/` 를 고치면 **양쪽에 자동 반영**된다.
- 두 플랫폼은 `tablemark/converter/clipboard.py`의 `convert_clipboard`에서 일반 텍스트·HTML·브라우저용 Markdown을 언제 보강할지 결정한다. macOS와 Windows의 호출부는 각 운영체제의 클립보드 형식 이름과 제거할 이미지 형식을 전달한다. 불변식 0~5를 바꾸면 양쪽 클립보드 기록기와 실제 붙여넣기를 확인한다.

### 버전은 플랫폼별 2-트랙 (독립 버저닝)
- macOS: `tablemark/__init__.py` (`__version__`, 현재 **0.6.x** 트랙).
- Windows: `windows/tabledown_windows/__init__.py` (`__version__`, 현재 **0.3.x** 트랙). Windows 는 macOS 버전을 일부러 안 따른다(MSIX PackageVersion 소스이므로 공유하면 오기록 — 그 파일 주석 참조).
- 문서·커밋에서 버전을 말할 땐 **어느 플랫폼인지 반드시 명시**.

### 테스트 지도
- **전체 매트릭스**(`scripts/run_test_matrix.py`) — 7개 그룹: `run_converter_tests`, `run_i18n_tests`, `run_diagnostics_tests`, `run_login_item_tests`, `run_hotkey_tests`, `run_clipboard_direct_tests`, `run_watcher_tests`.
  ```bash
  .venv/bin/python scripts/run_test_matrix.py            # 기본 6개 그룹 (watcher 제외)
  .venv/bin/python scripts/run_test_matrix.py --watcher  # + watcher (실행 중인 앱 필요)
  ```
  ⚠️ `clipboard_direct`(및 `watcher`) 그룹은 **시스템 클립보드를 읽고 쓴다** — 실행 중 클립보드 내용이 잠깐 바뀐다. 산출물(fixture·`report.json`)은 gitignore 된 `outputs/tabledown_test_envs/` 로 나간다.
- **Windows 포트 테스트**. 두 Windows 빌드 워크플로에서 `windows/tests`의 전체 검사를 자동으로 찾는다. Windows의 실행 순서는 [개발 명령](../windows/README.md#개발)을 따른다. Mac에서는 다음과 같이 실행한다. 트레이·`winsdk` 등 Windows 전용 검사는 건너뛴다.
  ```bash
  (cd windows/tests && ../../.venv/bin/python -m unittest discover -v)
  ```
  2026-09-09에는 두 모듈(`test_windows_port`, `test_windows_table`)만 실행해 Mac에서 114개 중 87개가 통과하고 27개를 건너뛰었다.
- converter만 빠르게(클립보드 안 건드림)는 이 파일 **불변식 섹션 끝의 원라이너**(51/51) 참조.

- **과거 버그의 속성 테스트**는 수정 커밋을 각 테스트 설명에 적는다. 저장소 루트에서 아래 명령으로 실행한다. Hypothesis가 실패하면 같은 오류를 일으키는 작은 입력을 출력한다.
  ```bash
  .venv/bin/python -m pip install -r requirements-test.txt
  .venv/bin/python -m unittest discover -s tests -p 'test_*_properties.py' -v
  (cd windows/tests && ../../.venv/bin/python -m unittest test_windows_properties -v)
  ```
  Windows에서는 기존 테스트 가상환경에 같은 의존성을 설치한다. 두 Windows 패키지 워크플로에서도 속성 테스트를 실행한다.
  공개 다운로드 링크 검사까지 포함하려면 저장소 루트에서 다음 명령을 실행한다.
  ```bash
  TABLEDOWN_TEST_PUBLIC_RELEASE=1 .venv/bin/python -m unittest discover -s tests -p 'test_*_properties.py' -v
  ```

- **2026-09-09 추가 회귀 테스트**: `tests/test_formula_ai_export.py`(간결 출력·핵심 정보 보존),
  `tests/test_ai_formula_action_macos.py`(실패·취소·재시도),
  `tests/test_markdown_html_encoding_macos.py`(Apple 메모 한글 인코딩).
- **2026-09-10 메뉴 통합 회귀 테스트**: `tests/test_copy_as_markdown_macos.py`(선택 모양·세 메뉴 실행 제한·
  실패/취소/재시도), `tests/test_markdown_roundtrip.py`(escape·문자참조·줄바꿈의 왕복 복원).
  `test_ai_formula_action_macos.py`는 주 수식 메뉴의 간결 출력 통합을, `test_markdown_html_encoding_macos.py`는
  독립 pasteboard에서 새 text+HTML 기록기 및 UTF-8 AppKit 가져오기까지 확인한다.

### 실기기 검증 판정 규칙 (2026-10-08 재시험)

- 검증 대상을 먼저 고정한다: GitHub 공개 asset의 URL·SHA-256·태그와 실행 중인 앱의 절대 경로·버전/PID를 함께 기록한다. QA 앱·소스 실행·CI·최종 다운로드 파일의 결과는 각각 구분한다. 이전 설치본이나 같은 소스의 다른 빌드 결과를 새 배포본의 통과 근거로 대신하지 않는다.
- 실제 사용자 세션에서 일반 실행 → 메뉴/트레이 → Excel의 실제 복사 → 대상 앱의 일반 붙여넣기 → 저장된 내용과 렌더링 화면 → 종료/재실행까지 확인한다. 3행×2열 한글·이모지·셀 줄바꿈을 기본 입력으로 쓰고 특수문자 입력을 추가한다. 준비 단계·성능 측정·단위 테스트 수를 기능 통과 수와 합산하지 않는다.
- **변환 완료를 기다리는 경로와 바로 붙여넣는 경로를 따로 검증한다.** 후자는 실제 Excel 복사 완료까지만 확인하고 생성 marker나 `text/markdown`을 기다리지 않는다. 복사·붙여넣기 전후의 generation, 형식 목록, 시각을 기록한다. 두 플랫폼의 0.1초 polling과 변환/기록은 비동기이므로, 나중에 정상 Markdown이 생겼다는 사실만으로 앞선 붙여넣기를 성공 처리하지 않는다.
- 판정 기준은 원래 셀 값·행열 구조와 대상 앱의 실제 결과다. Markdown의 선행 개행·정상 entity escape는 오류로 세지 않는다. 앱 포커스/편집 모드, 실제 복사 여부, Obsidian 저장 완료를 확인하고 관찰 도구 오류는 제품 오류와 분리한다. 형식 존재만 조사할 때 지연 렌더링된 모든 native/GDI 데이터를 강제로 읽지 않는다.
- 실패한 최초 실행·관찰 도구 보정·최종 재시험을 각각 보존한다. 기능 실패가 남으면 전체 실기기 통과라고 쓰지 않는다. 시험하지 않은 OS/앱/Store 설치·재로그인·사용자 원본 입력은 미검증으로 표시한다. 관련 재현 근거는 CHANGELOG의 2026-10-08 GitHub 배포본 재시험 기록을 따른다.
- **Windows 원격 시험 주의 (2026-11-03)**: 로그인 사용자 세션의 예약 작업은 **일반 권한(Limited)** 으로 실행한다. 관리자 권한 작업이 COM으로 띄운 Excel은 일반 권한 Tabledown이 찾지 못한다("실행 중인 Excel을 찾을 수 없습니다"). 창 전환용 Alt 입력이 Excel 리본 KeyTips를 켜므로 Excel에 키를 보내기 전 Escape를 누른다. Windows 전용(tray) 테스트는 macOS에서 skip되므로 Windows 실행 결과를 따로 확인한다.

### 자주 쓰는 명령 포인터
- 로컬 실행: `.venv/bin/python run.py` (Windows 포트는 `windows/run_windows.py`).
- 빌드·배포(App Store·DMG·Windows MSIX): 아래 **‘빌드 / 실행’** 섹션 참조.


## ⚠️ 클립보드 변환 불변식 (회귀 금지)

아래는 **실제 사용자가 깨진 걸 겪은 회귀**에서 도출한 규칙이다. 변환 로직을 수정할 때
반드시 지키고, 끝에 적힌 회귀 방지 테스트를 통과시킬 것. "코드가 더 깔끔해 보여서"
이 규칙을 건드리면 과거 회귀가 그대로 재발한다.

### Excel 기본 복사와 잘라내기 보호

2026-12-20 개발판에서는 Excel이 만든 복사본을 식별하면 워처가 쓰기 전에 중단한다. iMac에서 Excel의 원래 HTML과 모든 형식을 보존해 다시 써도 수식과 잘라내기 상태가 사라졌다. 앱을 바꾼 뒤에도 복사본 자체를 판별해야 한다. Mac에서는 `com.microsoft.appbundleid`와 Excel BIFF 형식을, Windows에서는 BIFF 형식을 먼저 확인한다. HTML 머리말의 `Excel.Sheet`와 `Microsoft Excel`도 확인한다. Word도 Excel 네임스페이스를 선언하므로 네임스페이스만으로 차단하지 않는다.

아래 자동 변환 규칙은 이 검사를 통과한 입력에 적용한다. 과거 Excel 클립보드 사례는 당시 동작과 HTML 파서의 회귀 검사로 보존한다. 현재 Excel에서 Obsidian으로 전달하는 경로는 4-M의 명시적 복사다.

### 0. 멀티포맷 클립보드 — 도착지가 슬롯을 고른다
macOS·Windows 클립보드는 **text(일반 텍스트)·HTML·앱별 사용자 정의 형식을 함께** 담는다.
붙여넣는 앱이 사용할 형식을 고른다. Excel·Word·메모는 HTML 표를 사용할 수 있고,
Markdown 에디터도 HTML을 우선할 수 있다. Obsidian 1.13.7에서는 `text/markdown` → HTML →
일반 텍스트 순서의 선택을 확인했다. **Tabledown은 복사 시점에 도착지를 알 수 없다.**
일반 텍스트의 Markdown·원본 HTML을 함께 유지하고, 자동 변환에서는 브라우저용
`text/markdown`도 보강한다(불변식 3-M). 일반 텍스트만 검사해 붙여넣기 성공으로 판정하지 말 것.

### 0-W. Windows CF_HTML — Excel fragment 는 `<table>` 래퍼를 뺀다 (회귀 금지)
- Windows 의 html 슬롯은 **CF_HTML**("HTML Format") 포맷이다. 헤더에 `StartFragment`/`EndFragment`
  바이트 오프셋이 있고, `extract_cf_html`(`windows/tabledown_windows/html_clipboard.py`)이 그 구간을 잘라 쓴다.
- **함정**: Excel·Google Sheets 는 `StartFragment`/`EndFragment` 마커를 **`<table>` 엘리먼트 *안쪽*** 에
  둔다. 그래서 잘라낸 fragment 는 표 내부(`<col>`/`<tr>`/`<td>`)뿐이고 **`<table>` 여닫는 태그가 빠진다.**
  표 감지(`has_html_table` = `"<table" in html`)가 실패 → 진짜 Excel 표가 "표 아님"으로 판정 →
  변환 없이 **원본 TSV 가 그대로 남는다**(`converted_clipboard` 가 None). 이게 0.2.4~0.2.5 초기에
  "Excel 표가 마크다운으로 변환 안 됨"의 원인이었다. (웹·채팅 표는 fragment 에 `<table>` 이 들어있어
  영향 없음 — 그래서 일부만 동작해 보임.)
- **수정/불변식**: `extract_cf_html` 은 행(`<tr>`)이 있는데 `<table>` 래퍼가 없으면 `<table>…</table>` 로
  **감싼다**(`_ensure_table_wrapper`). 비-표 HTML 은 절대 건드리지 말 것(`<tr>` 없으면 그대로). **이 래핑을
  지우면 행만 있는 CF_HTML 표 조각을 해석할 수 없다.** 회귀 테스트(windows/tests/test_windows_port.py): `real_excel_table_converts_to_markdown`,
  `excel_cf_html_fragment_without_table_tag_is_wrapped`(Excel 형식 CF_HTML — 마커가 `<table>` 뒤를 가리킴 — 을 재현).
- **테스트는 실제 클립보드 형식으로**: `<table>` 을 포함한 *이상적* HTML 로만 테스트하면 이 버그를 못 잡는다.
  실제 Excel CF_HTML(또는 그 형식을 흉내낸 fixture)로 검증할 것.

### 1. text 에 마크다운 표 + html 에 `<table>` → 원본 유지 (셀개수 검사 금지)
- 웹·채팅(Codex·Claude 등)에서 복사한 표는 clipboard 에 **마크다운 text 와 html `<table>` 을 함께** 싣는다.
- 이때는 **칸수(셀 개수)를 따지지 말고 원본 clipboard 를 그대로 둔다.**
  html `<table>` 의 존재 자체가 "진짜 표"라는 독립적 증거다.
- 구현: `is_markdown_table(text, strict=...)` 호출 시 html `<table>` 이 동반되면
  `strict=False` (셀개수 검사 끔). → `_converted_clipboard` 의 `has_html_table` 분기.
- **회귀 이력**: 0.1.0 은 이 동작(관대)이었다 → 0.2.0 이 셀개수 검사를 **무조건** 적용하면서
  칸수가 어긋난 진짜 표가 "표 아님"으로 판정됨 → html 이 제거되고 마크다운으로 변환됨 →
  **Excel 붙여넣기에 마크다운 원문이 한 셀에 박힘** → 0.2.1 에서 복원.

### 2. 셀개수 검사(strict)는 html `<table>` 이 없을 때의 text(= 마크다운 표 후보)에만
- **배경**: html `<table>` 이 없고 text 가 마크다운 표 모양(`| a | b |` + `| --- | --- |`)이면,
  그건 보통 "마크다운 에디터에서 마크다운 표를 복사한" 경우다. 이때 TableDown 은 그 text 를
  Excel 이 셀로 받을 수 있게 html `<table>` 을 **생성**해 붙인다 (`markdown_table_to_html`,
  `_converted_clipboard` 의 첫 분기). ← "표가 없는데 왜 검사하나"가 아니라, **이 text 가
  진짜 마크다운 표라서 Excel 용 html 표로 변환할 가치가 있는지** 판정하는 것.
- 셀개수 일치 검사의 목적은 그 변환 직전의 **false positive(거짓양성) 차단** — 셸 출력·ASCII
  박스처럼 우연히 `| ... |` 모양이고 둘째 줄이 `-` 인 일반 텍스트를 표로 오인해, 멀쩡한
  텍스트에 html 표를 멋대로 만들어 클립보드를 오염시키는 것 방지.
- html `<table>` 이 있으면 이 판정이 불필요(이미 진짜 표 증거)하므로 검사를 끈다(불변식 1).
- 즉 셀개수 검사를 **삭제하지도, 무조건 적용하지도 말 것.** 적용 범위가 핵심이다.

### 3. html 슬롯은 어떤 표 변환에서도 제거하지 않는다 (0.2.4 에서 통일)
- text 슬롯에 마크다운을 넣는 것과 html 슬롯을 지우는 것은 **완전히 별개**의 조작이다.
  html 이 사라지는 건 오직 `write_clipboard(..., drop_types=세트에 HTML_TYPES 포함)` 일 때뿐.
- **모든 표 케이스(웹표·문서·순수 Excel/Sheets 표)에서 html `<table>` 을 유지한다.**
  text 슬롯엔 마크다운을 보강하고 html 은 원본 그대로 둔다. 그래야 한 번 복사로 Excel·Word 는
  표 형식을, 마크다운 에디터는 마크다운을 받는다. `_converted_clipboard` 의 모든 분기는
  `drop_types` 에 `RENDERED_TABLE_TYPES`(PNG/PDF/RTF 등 이미지)만 넣고
  **`HTML_TYPES` 는 절대 넣지 않는다.**
- **이력**: 0.2.3 까지는 "순수 Excel 표 → 마크다운 에디터" 한 경우만 html 을 제거했다
  (Obsidian 이 html 을 우선해 마크다운이 안 되는 것 회피 — 커밋 `7c677b8`). 그러나 그 표를
  다시 Excel·Word 에 붙이면 표가 깨지는 손실이 있어(불변식 1 과 같은 문제), 0.2.4 에서 다른
  표 케이스와 동일하게 **html 유지로 통일**했다.
- **도착지 호환성**: 형식 선택은 앱·버전에 따라 달라진다. Obsidian의 HTML 재변환 문제는
  불변식 3-M의 `text/markdown` 보강으로 처리한다. 이 형식을 지원하지 않는 앱의 동작은
  원본 HTML과 일반 텍스트를 함께 둔 상태에서 실제 붙여넣기로 확인한다.
- **자동 변환 최소 크기**: 본문 없이 복사한 HTML의 최상위 표가 하나일 때만 변환 결과에
  **2행 이상·2열 이상** 조건을 적용한다(`is_auto_table_markdown`). Excel 한 칸·한 행·한 열은
  검색창·터미널·메신저 등에 값으로 붙여넣을 수 있도록 원본 클립보드를 유지한다.
  최상위 표가 여러 개면 한 칸짜리도 포함해 원래 순서대로 변환하고 표 사이에 빈 줄을 넣는다.
  변환할 수 없는 표가 하나라도 있으면 원본 클립보드를 유지한다(`bare_tables_to_markdown`).
  문서 분기와 Markdown 텍스트 분기에는 이 최소 크기 조건을 적용하지 않는다.

- **Markdown에서 생성하는 HTML의 UTF-8 선언 유지 (2026-09-09)**: `markdown_table_to_html`의
  `<meta charset="utf-8">`는 Apple 메모가 한글 인코딩을 잘못 추측하지 않도록 한다. Markdown 원문과
  기존 Excel·웹 HTML은 보존한다. `tests/test_markdown_html_encoding_macos.py`는 실제 clipboard
  writer(클립보드 기록기)와 독립 pasteboard(클립보드)를 거쳐 AppKit HTML importer(가져오기 기능)로
  한글·이모지·특수문자를 확인한다. 단순 HTML 문자열 비교만으로 이 검증을 대체하지 말 것.

### 3-M. Excel → Obsidian: HTML 보존과 Markdown 전달을 함께 검증 (2026-10-08)

- **원인**: 일반 텍스트에는 정상 Markdown이 있어도 Obsidian 1.13.7이 원본 Excel HTML을 먼저
  읽어 다시 변환했다. `<col>`과 태그 사이 CRLF·들여쓰기가 있는 HTML로 빈 헤더 표 뒤에 빈 줄과
  `|…|` 본문이 생기는 현상을 재현했다. 변환 문자열·HTML 존재 검사만으로는 이 경로를 놓친다.
- **해결 경로**: 두 플랫폼 `app.py`의 `_augment_clipboard`가 변환 결과의 `markdown` 값을
  `write_clipboard`에 전달한다. 공유 `tablemark/web_clipboard.py::with_markdown`이
  Chromium DataTransfer(붙여넣기 데이터)의 `text/markdown`을 생성해 Obsidian에 직접 전달한다.
  macOS 기록기는 `tablemark/clipboard.py`, Windows 기록기는 `windows/tabledown_windows/win_clipboard.py`다.
- **주입 범위 (2026-11-03, 0.6.3/0.3.3 회귀 수정)**: `markdown` 값은 **순수 표**(Excel·Sheets·웹
  bare table) 분기와 **Markdown 텍스트 → HTML** 분기에서 넣는다. 표가 섞인 **문서** 분기는 넣지 않는다 —
  Obsidian이 `text/markdown`을 HTML보다 먼저 읽어서, 문서의 제목·목록·링크·코드를 Tabledown 평탄화본으로
  덮었기 때문이다(예외: 불변식 4의 Office 문서, `office_document_markdown`이 값을 줄 때만).
  **셀 링크**: 자동 Markdown은 셀의 `<a href>`(http/https/mailto)를 `[텍스트](URL)`(글자=주소면 `<URL>`)로
  쓴다(`_markdown_cell`). URL의 공백·`|`·`<>`·`()`는 퍼센트 인코딩해 표 행이 깨지지 않게 한다. 링크 셀 표를
  주입에서 빼면 Excel·Sheets처럼 header 셀이 없는 표가 Obsidian에서 빈 헤더 행을 갖고, 0.6.3처럼 링크 없이
  주입하면 URL이 사라진다 — 둘 다 실기기로 확인한 손실이라 이 방식을 택했다(2026-11-03). XML 경로의
  셀 텍스트(`_cell_text_plain`)는 바꾸지 않는다. 주입을 문서 분기 전체로 넓히지 말 것.
- **형식 계약**: macOS는 `org.chromium.web-custom-data`, Windows는
  `Chromium Web Custom MIME Data Format`에 Chromium `base::Pickle`을 기록한다.
  UTF-16LE 길이는 code unit(코드 단위), 정렬은 4바이트다. 이모지를 Python 문자 수로 세거나
  UTF-8 문자열을 그대로 넣지 말 것. Python `pickle`과는 별개이며 실행 객체를 역직렬화하지 않는다.
- **보존 계약**: 사용자 정의 형식의 Markdown은 일반 텍스트와 같아야 한다. 원본 HTML과 복원 가능한
  Excel native(고유) 데이터, 다른 MIME 항목을 보존한다. HTML 삭제·공백 제거·표 재생성으로
  우회하면 다른 앱의 서식·병합이 손실될 수 있다. 알 수 없거나 손상된 사용자 정의 데이터,
  16 MiB 한도 초과는 덮어쓰지 않는다. 이때 Markdown 보강이 생략될 수 있으므로 모든 입력의
  Obsidian 호환을 보장한다고 쓰지 말 것.
- **기존 경계**: 병합은 클립보드를 비우기 전 generation(변경 세대) 검사 안에서 수행한다.
  새 복사본 보호, 기존 Markdown+HTML의 원본 유지, 명시적 XML의 text-only(일반 텍스트 전용)
  기록을 유지한다. 이 보강을 XML에 추가하거나 HTML 유지 규칙을 제거하지 말 것.
- **자동 회귀 검증**: `tests/test_markdown_roundtrip.py`의 `test_chromium_*` 3개는 이모지의
  UTF-16 길이·정렬, 다른 MIME 보존·재복사, 손상·과대 입력을 확인한다.
  `tests/test_markdown_html_encoding_macos.py`의
  `test_browser_markdown_keeps_original_html_and_native_formats`는 독립 pasteboard(클립보드)에서
  HTML 바이트·native 데이터·Markdown 형식의 공존과 오래된 generation 거부를 확인한다.
  주입 범위는 converter 매트릭스의 `html_bare_table_injects_browser_markdown`·
  `html_document_does_not_inject_browser_markdown`·`html_link_table_keeps_cell_links_and_injects`과
  Windows `test_browser_markdown_is_injected_for_tables_and_markdown_text`가, 최소 크기는
  `html_single_cell_row_or_column_left_untouched`·`test_single_excel_cell_row_or_column_is_left_untouched`가 지킨다.
  macOS에서 실행: `.venv/bin/python -m unittest tests.test_markdown_roundtrip tests.test_markdown_html_encoding_macos -v`.
  Windows는 기존 두 빌드 CI의 `windows/tools/verify_release.py`에서 패키징한 EXE의
  `native_browser_markdown_format` 검사와 HTML·값·줄바꿈 보존 검사를 함께 통과해야 한다.
- **실제 붙여넣기 완료 조건**: 자동 변환·writer·Chromium 형식을 수정할 때 실제 Excel 복사본 또는
  같은 형식의 합성 입력으로 Obsidian 일반 붙여넣기와 Notion/Excel의 표 붙여넣기를 확인한다.
  최소 3행×2열의 값·한글·이모지·셀 안 줄바꿈, 빈 표와 본문 분리 없음, HTML 보존을 비교한다.
  실제 Excel 복사/합성 입력, OS·앱 버전, UI 검증/CI 검증을 구분해 기록한다. 미실시 항목을
  완료로 간주하지 않는다. 이번 재현 예시·확인 범위는 `CHANGELOG.md`의 0.6.3/0.3.3 사고 기록 참조.

### 4. 표가 포함된 "문서" → text 에 마크다운 표 보강 + html 유지 (0.2.3)
- 문단·헤딩·리스트 사이에 표가 섞인 문서(`html_has_content_outside_table` 가 True)는
  **표만 추출하면 안 된다** (나머지 텍스트가 통째로 소실됨 — 0.2.2 이전 버그).
- text 슬롯: `convert_document_tables` 로 **표 부분만 마크다운 표**로, 나머지는 plain text 로 보강.
- html 슬롯: **원본 유지** (PNG/PDF/RTF 등 RENDERED 이미지 형식만 drop, html 은 절대 drop 금지).
- 결과: 마크다운 에디터는 마크다운 표를, Word·Excel 은 원본 표 형식을 받는다. **양쪽 동시 만족.**
- **Office 문서 예외 (2026-11-03)**: Word·Outlook HTML(`urn:schemas-microsoft-com:office` 네임스페이스)은
  `office_document_markdown`이 제목(`#`)·목록(`-`/`1.`)·문단 링크(`[텍스트](URL)`)까지 **최소 Markdown**으로 쓰고,
  같은 값을 text와 `text/markdown`에 함께 넣는다. Word 표에는 header 셀이 없어 Obsidian이 HTML을 직접 변환하면
  표마다 빈 헤더 행이 생기기 때문이다(실기기 확인). 표 셀 링크는 위 3-M의 셀 링크 규칙대로 유지된다.
  **Windows 판별**: CF_HTML fragment에는 `<html>`의 네임스페이스 선언이 빠지므로 Office의 `<o:p>` 태그로도
  판별한다(2026-11-03 Windows Word 실기기에서 발견 — 네임스페이스만 보면 Windows에선 이 예외가 동작하지 않음).
  Office 문서의 일반 텍스트는 HTML 공백 규칙대로 줄바꿈·연속 공백을 한 칸으로 합친다(`<pre>` 제외) — Word가
  긴 소스 줄을 문장 중간에서 꺾어 `- 첫\n항목`처럼 깨지던 문제다. 회귀 테스트:
  `windows/tests/test_windows_port.py`의 `test_word_cf_html_fragment_is_an_office_document`(실제 Word CF_HTML 형식).
  다른 문서는 바꾸지 않는다(대상 앱의 변환기가 강조·코드·이미지까지 처리).
  강조·코드 블록·중첩 목록 들여쓰기는 일부러 다루지 않는다 — 범위를 넓히려면 Obsidian 결과와 비교 검증부터.

### 4-M. Excel 선택 영역의 마크다운 복사

- 2026-10-08에 제외한 명령을 macOS 0.6.7의 메뉴바와 Windows 0.3.7의 트레이에 추가했다. Excel 기본 복사와 구분하며 별도 단축키는 두지 않는다. 자동 변환을 일시 정지해도 쓸 수 있다.
- `copy_as_markdown`은 일반 XML과 같은 방식으로 Excel 선택이 안정됐는지 확인하고 `excel_table_selection_to_markdown`에서
  Markdown과 UTF-8 HTML을 함께 만든다. `Cmd+C`나 과거 clipboard로 대체하지 않는다.
- `html_table_to_markdown(..., preserve_layout=True)`에서만 선택한 빈 마지막 열·병합으로 덮인 빈 행·
  원문 공백·표시값·줄바꿈을 보존한다. 기본값 False인 자동 변환의 평면 구조와 빈 마지막 열 정리는 유지한다.
  Markdown은 병합·색·글꼴·열 너비를 직접 표현할 수 없다. 문자 그대로의 `<br>`는 entity(문자참조)로,
  실제 줄바꿈은 `<br>`로 기록한다. 역변환은 escape·entity를 한 번만 풀어 특수문자가 값에 남지 않게 하며,
  실제 `<br>`만 줄바꿈으로 바꾸고 생성 HTML에서도 줄바꿈을 보존한다. strict 표 판정은 유지한다.
- `write_table_clipboard`는 같은 선택의 Markdown, HTML, 생성 표식과 크기 한도 안의 브라우저용 `text/markdown`을 기록하고 다시 읽어 검증한다. 과거 형식은 섞지 않는다. Windows는 CF_HTML의 조각 경계를 중복 생성하지 않는다.
  자동 변환의 기존 HTML 유지 및 두 XML 명령의 text-only 계약은 그대로다. 기존 실행 gate·설정 snapshot·
  generation 확인·검증 기록·실패/종료/재시도 경로를 공유한다. 새 내용을 복사한 뒤 자동 재시도하거나
  OS clear 이후 쓰기 실패를 복구했다고 주장하지 않는다. Markdown+HTML 합계 UTF-8 10MB 상한을 쓰기 전에
  검사하고 Excel 선택 10,000셀·값 5,000,000자·표시 overflow 차단은 기존 reader의 한도를 유지한다.

### 4-W. Windows 일반 XML 직접 선택 (개발판 0.3.2, 2026-10-08)
- `windows/tabledown_windows/excel_table.py`는 COM으로 현재 선택의 `.Text`·원시 타입·병합 영역을 읽고 두 번 연속 같은 snapshot만 반환한다. macOS의 `ExcelTableSelection`·표 구조·출처 metadata·bounded XML serializer를 공유한다. macOS 전용 AppKit/Foundation import는 해당 플랫폼에서만 수행한다.
- Ctrl+Alt+X·일반 XML 메뉴는 수식 XML과 같은 실행 lock·설정 snapshot·clipboard generation 검증·text-only writer를 쓴다. 최대 10,000셀·5,000,000자·XML 10MB, 부분 병합·표시 overflow 거부, 새 복사 취소를 보존한다. 옛 clipboard fallback을 되살리지 말 것.
- ‘그룹·분류 빈칸 채우기’는 두 플랫폼에서 자동 Markdown의 열 그룹 제목·왼쪽 분류 열과 일반 XML의 왼쪽 분류 열에 적용한다. 수식 XML·원본 Excel·원본 HTML에는 적용하지 않는다. 분류 열은 빈칸 없는 첫 본문 열 앞까지로 추정하며 기존 설정 키·기본 OFF를 유지한다.

### 5. XML 표 변환 — 메뉴 또는 지원 단축키로 내보내기, 자동 역변환 없음
- **형식 (v2 — 다단 헤더 중첩, 방안1: 일반 태그)**: LLM 친화 XML. 다단 헤더(가로·세로 양방향)를
  XML **중첩 계층**으로 보존한다(flatten 금지). 루트 `<표>`, 세로 상위그룹 `<{헤더}그룹 이름="값">`,
  행 `<행 {헤더}="값">`, 가로 상위그룹 `<열그룹 이름="값">`, 가로 리프(셀) `<열 n="헤더값">셀값</열>`.
  로직은 `converter/table_xml.py`(`model_to_xml`/`table_xml_to_model`), 입력 모델은
  `converter/html_to_md.py` 의 `html_table_to_model`(헤더 레벨들 + 데이터 행).
  ```xml
  <표>
    <직급그룹 이름="부장">
      <행 직책="대족장">
        <열그룹 이름="1분기"><열 n="1">동</열><열 n="2">해</열><열 n="3">물</열></열그룹>
        <열그룹 이름="2분기"><열 n="4">과</열><열 n="5">백</열><열 n="6">두</열></열그룹>
      </행>
    </직급그룹>
  </표>
  ```
- **일반 XML의 source metadata(출처 메타데이터)는 additive(추가형) root attribute로만 기록**:
  Excel 직접 선택 export는 기존 v2 계층을 바꾸지 않고 루트에 `형식버전="2"`·`통합문서`·`시트`·
  `주소`·`행수`·`열수`·`헤더행수`·`헤더기준="추정"`·`병합범위`·`제목수`·`제목N주소/값`·
  `빈칸채움`·`빈칸채움기준`·`빈칸채움수`·`빈칸채움셀`을 추가한다.
  값과 같은 immutable snapshot(불변 스냅샷)에서 만들고 metadata 때문에 Excel을 다시 읽지 말 것.
  중첩 계층은 structural inference(구조 추론)이며 정확한 merge topology(병합 위상)의 source of
  truth(진실의 원천)는 정렬된 `병합범위`다. 2열 이상에서만 선두 전체 폭 병합 제목을 계층에서 제외하고
  제목 metadata로 보존하며, 1열의 세로 병합은 제목으로 보지 않는다. 헤더 없는 범위를 값 heuristic
  (휴리스틱)으로 단정하지 말고 사용자가 헤더 행을 포함해 선택한다는 전제와 `헤더기준="추정"`을 유지한다.
  빈·공백·중복 **가로 leaf(리프)** 헤더는 임의의 `colN`으로 바꾸지 않고 원문 `n`을 보존하며 모호한
  열에만 1-based `i`를 추가한다. 빈칸 채움이 켜지면 적용 기준과 실제 생성값의 원본 단일 셀 A1 주소를
  같은 root metadata에 남겨 원본값처럼 보이지 않게 하고, 꺼짐이면 수 0·빈 주소를 유지한다. `<메타>`
  child(자식) 노드는 기존 표 XML 가드를 깨므로 넣지 말 것. 일반 XML도 셀 값 합계 5,000,000자·UTF-8
  10MB 상한을 bounded serializer(제한 직렬화기)로 생성 중 적용하고, 초과 시 clipboard writer 전에
  실패할 것.
- **루트는 한글 `<표>`, 절대 `<table>`/`<tr>` 금지**: `<table>`(영문) 은 진짜 HTML 태그라, 이 XML
  텍스트가 HTML 로 렌더링되는 곳(브라우저·Obsidian 미리보기·리치텍스트)에 가면 HTML 표 파싱이
  걸려 비-table 자식을 **표 밖으로 쫓아내(foster-parenting)** 표가 텅 빈다. 한글 `표`/`행`/`열`/
  `열그룹`/`{X}그룹` 은 HTML 에 없는 이름이라 트리가 보존된다(v1 이 `<dataset>` 을 쓴 것과 같은
  이유). (이력: 초기 0.3.0 은 루트가 `<table>` 이라 대화창·Obsidian 등에서 셀이 사라지는 듯
  보였다 — html5lib 로 재현·확인.)
- **가로축 태그(`열그룹`/`열`)는 고정 일반 태그, 헤더는 속성값(`이름`/`n`)**: 헤더는 *데이터*라
  공백·앞자리 숫자·기호(`( ) % /`)·중복·예약어 `xml` 등 XML 이름 규칙에 안 맞는 게 흔하다. 가로는
  헤더를 속성값(escape 만 하면 무엇이든 OK)에 넣어 정규화·이름충돌·백업속성 같은 군더더기를
  없앤다. 가로 차원 이름(`분기`,`월`) 은 표에 없으므로 만들지 않는다(방안1). **가로 헤더를 태그로
  돌리지 말 것.** (이력: 초기 0.3.0 은 `<Q1_2024 header="Q1 2024">` 식으로 헤더를 태그로 써서
  지저분한 헤더에선 태그가 뭉개지고 이름이 두 번 적혔다 — 분석 후 폐기.)
- **세로 키 헤더만 태그에 노출 → 항상 유효 XML 이름 보장**: 세로 상위그룹은 `<{헤더}그룹>`(접미사
  `그룹`), 행 최하위 키는 `<행 {헤더}="값">` 의 속성 key 로 헤더를 쓴다. 그래서 세로 키 열은
  **헤더가 유효 XML 이름인 동안만** 키로 인정한다 — 왼쪽부터 첫 가로 group 앞까지의 leaf 중,
  XML 이름 규칙 위반(공백·기호·숫자시작·`xml` 접두) 열을 만나면 거기서 키 종료(그 열부터 데이터).
  이름은 XML 1.0 5판 범위 검사와 **expat 시험 파싱을 함께** 통과해야 한다 — expat(앱 자신의 파서)은 4판 규칙이라
  전각 괄호·`㈜`·`ㆍ`·전각 영문·이모지를 거부하므로, 범위 검사만 남기면 앱이 자기 출력을 못 읽는다(2026-11-03).
  → **정규화 불필요, 무손실 roundtrip 유지.** 가로 group 이 하나도 없으면(단순 표) 세로 키 0개 →
  모든 열이 데이터, 행은 `<행>`(키 속성 없음). 키 1개면 `<행 {헤더}="값">`(세로 그룹 없음).
- **가로도 세로도 중첩 (v2 의 핵심 변경: 세로 forward-fill → 세로 중첩)**: 가로 그룹 헤더(병합으로
  그린 1분기>1,2,3)는 `<열그룹>` 으로 중첩한다(종전과 동일). v1 은 세로 병합(직급 부장/차장)을
  계층이 아니라 "같은 값 반복"으로 보고 **각 행에 forward-fill 해 자기완결 레코드**로 만들었으나,
  v2 는 세로 그룹도 부모 노드 `<{헤더}그룹 이름="값">` 로 **중첩**한다(인접 행의 동일 그룹값을
  연속 런으로 묶고, 다단계면 다단 중첩). **트레이드오프(의도된 변경)**: 세로 중첩이라 **행이
  자기완결이 아니다** — 직급 값이 부모(`<직급그룹>`)에만 있어 행 하나만 떼면 직급을 모른다. v1 의
  자기완결성을 포기하고 계층 보존을 택한 **사용자 확정 형식**이다(spec = `docs/xml-format-spec.md`, §7). **세로를 다시 매 행
  forward-fill 로 평면화하지 말 것.**
- **자동 XML→표 역변환은 없다 (의도적)**: 워처(`_converted_clipboard`)는 클립보드의 XML 을
  표로 되돌리지 **않는다**. 일반 XML은 메뉴 또는 지원 단축키로 명시적으로 내보낼 때만 생성한다.
  현재 플랫폼별 키는 [README의 사용법](../README.md)을 따른다. (초기 0.3.0
  엔 자동 역변환 분기가 있었으나 사용자 요청으로 제거 — 일반·설정 XML 을 자동으로 건드릴 위험
  회피 + 메뉴 단순화["XML 변환 사용" 토글도 함께 삭제]. 되살리려면 `_converted_clipboard` 에
  `is_table_xml`/`table_xml_to_markdown` 분기를 다시 넣으면 된다.) `is_table_xml` 은 converter의
  roundtrip·호환 helper에서 계속 쓰므로 여전히 **보수적**이어야 한다 — config/문서/임의 XML 오인
  금지. 가드(spec §6):
  루트의 직접 자식이 모두 `행` 또는 `{X}그룹`(재귀적으로 `행` 포함) + `행` 의 자식은 `열`
  또는 `열그룹`(재귀)만이고 `열` 은 leaf(자식 없음) + (`행` 2개 이상 **또는** 루트가 알려진
  표 루트(`표`,`dataset`,`table`…)·행 태그가 알려진 것). **이 가드를 느슨하게 풀지 말 것.**
- **수식 XML의 직접 참조값은 같은 통합문서 static A1 reference만 보강한다 (2026-07-21)**:
  `formula_export.py`의 formula cell(수식 셀)은 현재 결과·A1/R1C1에 더해, formula text에 명시된
  같은 시트·다른 시트 A1 셀/범위의 현재 값을 `<참조범위><참조셀>`로 중첩한다. 연결값도 선택값·수식과
  같은 immutable snapshot(불변 스냅샷)에 들어가 두 번 연속 같아야 성공한다. Excel
  `DirectPrecedents`는 다른 시트를 못 따라가고 `NavigateArrow`는 사용자 선택을 바꾸므로 쓰지 말 것 —
  UI를 건드리지 않는 보수적 A1 parser(파서)+range batch(범위 일괄 읽기)를 유지한다. `INDIRECT`·
  `OFFSET`·defined name(정의된 이름)·structured/3-D/external reference(구조화/3차원/외부 참조)는
  추측하지 않고 수식·결과를 보존한 채 `참조상태="일부"`로 표시한다. 참조 한도는 최대 256범위·총
  10,000셀·범위당 2,048셀이고, 초과/읽기 실패도 기존 수식 export를 막지 않고 일부 표시로 degrade한다.
  수식의 정적 참조값은 선택 영역 밖·다른 시트에서도 읽혀 clipboard XML에 들어간다는 privacy scope(개인정보 범위)를
  README·Windows PRIVACY와 동기화할 것. 외부 통합문서를 자동으로 열거나 참조를 재귀 추적하지 말 것.
  지원하지 않는 참조(3-D·전체 행/열·spill `E2#`)는 **시트 이름까지 가린 뒤** 이름 검사를 하므로 그 조각이
  `defined_name_or_unsupported_syntax`로 중복 보고되지 않는다. spill은 `spill_reference` 사유로 일부 표시한다.
  LET/LAMBDA가 선언한 지역 이름(`_xlpm.` 접두 포함)은 그 호출 범위 안에서는 정의된 이름이 아니다(2026-11-03).
- **수식 XML의 해석 보조 metadata는 기존 core(핵심) 필드에 additive로만 추가**:
  선택·참조 셀은 native type을 `값종류=blank|number|text|boolean|error`로 보존하고, 루트는
  `계산모드`·`계산상태`·`계산결과상태`·`값기준="Excel현재원시값"`을 기록한다. Windows는
  `Application.Calculation/CalculationState`, macOS는 calculation mode만 읽고 state는
  `unavailable`로 둘 것. Windows의 `done`은 `snapshot_stable`, `calculating/pending`은
  `calculation_incomplete`, `unknown`과 macOS `unavailable`은 `freshness_unverified`로 표시한다.
  재계산을 호출하거나 freshness(최신성)를 추측하지 말 것. 표시값·숫자 서식·
  병합 계층은 성능·정확성을 검증하기 전까지 수식 경로에서 만들지 않고 `표시정보상태="미포함"`·
  `병합정보상태="미포함"`으로 명시한다. `값대입수식`은 설명식이므로
  `값대입수식동등성="보장안함"`을 함께 기록한다. 부분 참조는 `참조상태="일부"`를 유지하면서
  `참조누락이유`에 parser/read/limit 사유를 기록한다. 같은 exact target(정확히 같은 대상)은 export
  호출 내부에서 `(sheet,address,row_count,column_count)`로 한 번만 읽고 256범위·10,000셀 한도도
  unique target(고유 대상) 기준으로 계산한 뒤 모든 owner(소유 수식 셀)에 같은 immutable reference를
  연결하되, XML에는 **각 owner 수식에 참조가 나타난 순서**로 배치한다. owner 수집에 list membership
  scan(목록 포함 검사)을 써 10,000셀에서 O(n²)가 되지 않게 set을 병행하고, 겹치지만 다른 범위는
  합치지 말며 전역 cache도 두지 말 것. macOS 원시값은 Excel `value2`로 읽어야 한다(`value`로
  되돌리면 날짜·통화가 지역화된 표시값처럼 분류될 수 있음). 파생식 1,000,000자 한도 때문에 한 셀의
  설명식을 생략하면 해당 `<셀>`에 `값대입수식상태="omitted_character_limit"`을 기록한다. 최종 XML
  10MB는 tree(트리)를 전부 만든 뒤 검사하지 말고 bounded serializer(제한 직렬화기)로 생성 중 차단한다.
  XML byte 한도 재시도에서 설명용 `값대입수식`만 생략할 수 있고 이때 루트에
  `값대입수식상태="omitted_xml_size_limit"`을 반드시 기록한다. `값종류`·계산 상태·참조 누락 사유를
  조용히 제거해 성공시키지 말 것.
- **macOS 수식 XML에 AI용 간결 출력을 통합 (2026-09-10)**:
  macOS 0.6.2 개발판의 복사 메뉴는 ‘XML 변환 복사’·‘수식 포함 XML 변환 복사’ 2개다. 별도
  ‘AI용 간결 복사’ 메뉴는 제거하고 기존 수식 메뉴·⌘⌃E에서 `formula_selection_to_ai_xml`을 호출한다.
  일반 XML은 기존 v2 계층을 유지하고 두 XML 모두 AI에게 표를 전달하는 목적이다.
  `formula_selection_to_ai_xml`은 `<표범위 형식="AI간결수식" 형식버전="1">`을 생성한다. 공유 API인
  `formula_selection_to_xml`의 출력과 Windows 메뉴, 단축키·기본 설정·읽기/크기 한도는 유지한다.
  원본 선택 셀·값·
  A1/R1C1·값 타입·계산 상태·부분 참조 사유를 보존하고, 정확히 같은 `(sheet,address)` 참조만
  `<참조목록>`에 한 번 기록해 각 수식의 `<참조 ref="rN">`로 연결한다. 겹치지만 다른 주소인 범위와
  수식별 참조 순서는 유지한다. 선택 안의 단순한 제목·항목을 `<맥락>`의 원본 셀 주소로 연결하고
  `추정`/`미확인`을 표시한다. 맥락을 위해 주변 셀을 추가로 읽거나 재계산하지 않는다. 기존 export
  gate(내보내기 실행 제한)와 새 복사 취소·쓰기 실패·종료·재시도 경로를 공유한다. 작은 표는 맥락 정보로
  더 길어질 수 있으며 AI 정확도 향상을 보장하지 않는다.
- **표 → XML (메뉴 `copy_as_xml` 또는 지원 단축키)은 Excel 직접 선택 방식 — `Cmd+C` 금지 전제**: 수식 XML 메뉴와
  동일하게 Excel desktop app의 현재 **단일 사각형 선택 영역**을 직접 읽는다. `excel_table.py`가
  서식 적용값(데이터 셀 원문 text의 유의미한 공백과 숫자·날짜·퍼센트·통화·사용자 지정 서식·오류값을 모두
  보존하는 Excel range의 `string value`)·빈칸·병합 영역을 읽고, 같은 immutable snapshot(불변 스냅샷) 두 개가 연속될 때만 변환한다
  (최대 3회). **clipboard의 Excel/Sheets/Markdown/XML 표로 fallback하지 말 것** — 오래된 clipboard가
  변환되는 현재 UX 회귀가 그대로 재발한다. Excel 미실행·권한 거부·다중 영역·10,000셀 초과·선택
  경계를 걸친 병합·선택/값/병합 변경·읽기 실패는 clipboard를 전혀 쓰지 않고 안내한다. 일반 XML도
  수식 XML과 같은 **10,000셀 제한**(`MAX_TABLE_SELECTION_CELLS = MAX_SELECTION_CELLS`)을 쓴다.
  병합 여부 scalar(스칼라)는 혼합 범위에서 거짓이므로 쓰지 말고, 모든 셀의 `merge area`와 그 주소를
  각각 batch(일괄)로 읽는다. AppleScript는 단일 셀 주소만 버리고, 실제 병합 주소 중복은 Python
  set으로 제거한다. 값은 충돌 방지 escape가 있는 compact blob(압축 문자열) 하나로 반환한다. 다시 셀별 Apple
  Event로 바꾸면 4,008셀 안정 스냅샷이 1분을 넘는 성능 회귀가 생긴다. 단, Excel `string value`가
  좁은 숫자·날짜 열을 hash-only `##`로 축약하면 raw scalar와 대조한다. literal `##` text면 보존하고,
  실제 display overflow면 **손상된 값 대신 `display_overflow`로 fail-closed**해 열 너비를 늘리도록 안내한다.
  hash 후보의 raw value도 **range-level batch 1회**로 읽는다. Excel 오류가 섞여 batch shape가 깨질 때만
  최대 32개 후보를 개별 확인하고 그보다 많으면 fail-closed한다 — 다시 후보마다 무제한 Apple Event를
  보내지 말 것. 이 가드를 지우거나 숫자/날짜의 `##`를 그대로 XML로 내보내지 말 것.
- **명시적 XML 성공은 text-only clipboard 교체**: `copy_as_xml` 성공 시 기존 clipboard format을
  모두 비우고 plain text XML+생성 marker만 기록한다(`write_text_only_clipboard`). macOS 명시적 export의
  marker는 `com.tabledown.generated` 하나뿐이다(`EXPLICIT_EXPORT_MARKER_TYPES`, 2026-11-03) — 사용자가 요청한
  결과이므로 클립보드 기록 앱이 건너뛰는 `org.nspasteboard.AutoGeneratedType`은 자동 변환에만 쓴다. 그래야 Excel의
  OLE/native format이 XML보다 우선되지 않는다. 이는 불변식 3의 **자동 변환** HTML 유지와 의도적으로
  다르다. Excel 읽기·검증·변환이 writer 호출 전에 실패하면 기존 clipboard를 보존하고 성공 flash를
  표시하지 않는다. writer 자체 실패는 성공으로 보고하지 않고 내용도 log에 남기지 않지만,
  `NSPasteboard.clearContents()` 뒤의 OS 쓰기 실패까지 atomic(원자적) 복구한다고 주장하지 말 것.
  이 동작을 HTML 유지로 되돌리지 말 것.
- **명시적 export와 watcher는 같은 clipboard generation(클립보드 세대)을 경쟁 소비하지 않음**:
  export active flag(활성 플래그)는 clipboard operation lock 안에서 시작하고, watcher는 외부 검사뿐
  아니라 lock 획득 뒤에도 다시 확인해 active면 아무 형식도 읽거나 쓰지 않고 change count를 advance
  (진행)하지 않는다. export가 새 clipboard 때문에 취소되면 다음 watcher tick이 그 generation을 정상
  처리한다. 출력 초과·verified writer failure(검증 쓰기 실패)·사용자 clipboard 변경은 서로 다른
  content-free(내용 비노출) 오류로 안내하고, clear 뒤 실패를 자동 재시도해 새 clipboard를 덮지 말 것.
  watcher 자체도 source generation을 읽기 직전에 잡고 preserving writer에 expected change
  count/sequence로 넘겨, 변환 중 도착한 더 새 외부 복사본을 이전 변환 결과로 덮거나 섞지 말 것.
  macOS pasteboard에는 atomic compare-and-swap(원자적 비교 후 쓰기)이 없어 마지막 check→clear 사이의
  극소 TOCTOU window(검사-비우기 창)는 남지만, 확인을 없애거나 generation을 실패 시 소비하지 말 것.
- **병합 셀의 계층/다단 헤더 *구조* 보존은 `excel_table.py`→`html_table_to_model` 경로가 한다**:
  직접 읽은 Excel merge area(병합 영역)를 `rowspan`/`colspan` HTML로 합성한 뒤 기존 XML model parser에
  넣는다. 마크다운은 병합·계층을 *그릴* 수 없어, 다단 헤더는 리프 헤더 행이 본문으로 내려가는 평면 구조로 둔다 —
  **의도된 동작, 이 구조는 건드리지 말 것**. 단 마크다운도 병합이 남긴 *빈칸은 채울 수 있다* —
  ‘그룹·분류 빈칸 채우기’ 옵션이 켜지면 `_fill_header_frame` 이 헤더 프레임만 forward-fill 한다(값
  영역 보존, 아래 옵션 항목 참조). 그래도 리프-본문 강등 구조 자체는 그대로다. XML 경로는: ① rowspan 값을 아래로
  채우고(forward-fill), ② 전체 열 병합 제목 행(단일 cell colspan=전체)은 건너뛰고, ③ 다단
  그룹 헤더는 `<th>`/`<thead>` 가 있으면 그걸로, 없으면(=실제 Excel 은 전부 `<td>`) **colspan 으로
  추론**해(상단의 가로병합 있는 행들 + 그 아래 leaf 한 줄) **헤더 레벨들을 분리 보존**한다 →
  `model_to_xml` 이 `<열그룹>` 으로 중첩(평면 결합 금지). 실제 Excel 은 `th` 를 안 쓰므로 **colspan
  기반 헤더 추론을 제거하면 다단 헤더가 다시 깨진다.** (`html_table_to_rows` 는 이 모델을 한 줄
  헤더로 평면 결합한 뷰 — 마크다운·빈칸 채우기용.)
- **‘그룹·분류 빈칸 채우기’ 옵션(`fill_blanks`, 기본 꺼짐, `settings.py`/NSUserDefaults 영속)**: 병합을
  안 하고 빈칸으로 그룹을 표현한 표(직급을 그룹 첫 행에만 쓰고 아래는 비움 — 현실에서 흔함)를
  위해 빈칸을 채운다. **하나의 토글이 XML·마크다운 두 경로 공통**(2026-06-30 통합 — 옛 라벨 "XML:
  빈칸을 자동 채우기"에서 "XML:" 제거). 공통 가드: 열을 왼쪽→오른쪽으로 보다 **빈칸 없는(꽉 찬)
  열을 만나면 멈춤** — 그 오른쪽 값 열의 빈칸은 "진짜 없음"일 수 있어 건드리지 않는다(pandas·Power
  Query 관례: 그룹 열만 채우고 값 열은 보존). **이 가드를 빼고 전체를 채우면 값 열 빈값이 왜곡된다.**
  기본 꺼짐도 같은 이유(안전 — 데이터를 임의 생성하지 않음).
  - **XML 경로(`copy_as_xml`→`excel_table_selection_to_model`→`forward_fill_key_columns`)**: **왼쪽 키 열의
    빈칸만** 채운다 — ① 먼저 **위(세로)** 값으로, ② 그래도 빈 칸은 **좌측(가로)** 값으로(병합의
    rowspan→위·colspan→좌측 origin 과 같은 원리). 가로 다단 헤더는 `<열그룹>` 중첩이 처리하므로 여기선 안 채움.
  - **마크다운 경로(`_converted_clipboard`→`html_table_to_markdown`/`convert_document_tables`→`_fill_header_frame`)**:
    마크다운 그리드의 **헤더 프레임만** forward-fill 한다 — ① **그룹 헤더 밴드**(colspan 라벨)를 가로로
    펴고(`1분기`→`1분기 1분기 1분기`; 전체폭 단일 *제목* 행은 제외), ② **왼쪽 키 열**(rowspan/그룹)을
    세로로 편다(`부장`→아래로). 값 영역은 그대로(빈 값 보존 — 회귀 테스트 `markdown_fill_keeps_value_blank`).
    **B·C 의 리프-헤더-본문 강등 구조는 의도된 동작이라 그대로 두고 밴드의 빈칸만 채운다**(불변식 5 의
    구조 보존과 충돌 아님 — 채우는 건 빈칸뿐). **이 마크다운 채우기를 "회귀"로 보고 되돌리지 말 것**
    (2026-06-30 사용자 요청으로 추가, 토글 OFF 면 종전과 100% 동일).

### 다른 시트의 참조값과 Excel 응답 확인

- 2026-12-20 iMac 재현 사례에서 다른 시트의 `E2:E5`에 오류가 섞이면 Mac Excel이 `every cell of targetRange`를 활성 시트 기준으로 읽었다. 값이 2,400, 9,600, `#NAME?`, 1,200인 범위에 2, 1, 3, 빈칸이 기록됐다. `get cell`로 셀을 꺼내 별도 변수로 둬도 시트 정보가 빠질 수 있다.
- `tablemark/excel_formula.py`에서 다른 시트의 범위는 먼저 `value2 of targetRange`로 읽는다. 결과 수가 맞지 않으면 참조 누락으로 처리한다. 빈칸·오류·빈 문자열이 모호한 위치는 `cell i of targetRange`까지 한 식에 담아 값과 수식 유무를 확인한다. 오류 종류는 시트가 포함된 전체 주소로 읽는다. 모호한 위치가 16곳을 넘으면 같은 범위의 `COUNTA`가 실제 빈칸의 수를 뒷받침할 때만 개별 읽기를 생략한다.
- Mac에서 처음 선택을 요청할 때만 15초의 응답 제한을 둔다. 자동화 시간 초과(`-1712`)와 권한 거부(`-1743`)는 각각 사용자에게 알린다. 선택 없음이나 참조 일부 누락으로 처리하지 않는다. 권한 응답을 기다리는 동안 새 복사가 들어오면 이전 결과를 쓰지 않는다. Windows에서는 기존 COM 선택 읽기를 유지한다.
- `tests/test_excel_formula_macos.py`와 `tests/test_macos_properties.py`로 범위 주소와 오류 처리를 확인한다. 실제 Excel에서 참조하는 쪽과 참조받는 쪽을 각각 수식 XML로 복사해 같은 주소의 값·종류가 일치하는지도 대조한다. 단일 내보내기의 값이 두 번 같아도 잘못된 시트에서 읽었을 수 있다.

### Codex용 Excel 분석 스킬의 설치와 검증

[Tabledown Excel 분석](../skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown/SKILL.md)은 Codex가 사용자의 질문에 맞는 셀을 고를 때 쓴다. [README의 설치 안내](../README.md#codex-excel)대로 GitHub에서 폴더를 설치한 뒤, 그 안의 `scripts/setup.py`를 Python 3.10 이상으로 실행한다. 기본 Python이나 Codex의 내장 Python에 필요한 패키지가 모두 있다고 가정하지 않는다. 2026년 12월 27일 시험에서 한쪽에는 openpyxl이, 다른 쪽에는 defusedxml이 없었다. 설치된 스킬의 `.venv`를 사용해 이 문제를 해결했다.

[Codex CLI의 스킬 선택 방식](https://developers.openai.com/codex/skills/#skill-descriptions-in-codex-cli)에 따르면 0.176.0부터 기본 설정에서 모델이 처음 받는 목록에 스킬 이름과 경로만 들어간다. `codex --version`과 `codex features list`에서 버전과 `omit_skill_descriptions` 설정을 확인한다. 이 설정이 켜진 경우 이름에서 작업과 파일 형식을 알아볼 수 있어야 한다. 이름을 변경할 때는 폴더, `SKILL.md`의 `name`, `agents/openai.yaml`의 예시, 두 언어의 설치 주소와 검사 경로를 함께 갱신한다.

1. 저장소에서 `python -m unittest discover -s tests -p 'test_tabledown_export_skill.py' -v`를 실행한다. `NativeSetupTests`는 기존 환경 보호, 설치 중단 후 정리, 재실행 시 패키지 재설치 방지를 검사한다. 패키지 다운로드와 실제 파일 읽기는 별도로 확인한다.
2. 설치된 `scripts/export.py`와 검증 대상의 해시를 비교한다. 설치한 폴더의 Python으로 `sheets`, `headers`, `markdown`, `xml`을 실행한다. 선택한 셀 주소와 저장값, 저장 결과가 없는 수식, 원본 보존을 확인한다.
3. 자동 선택 여부는 새 대화에서 검증한다. 기존 스프레드시트 스킬을 켜 두고, 설치된 스킬이 목록에 표시되는지 확인한다. 프로젝트와 분리된 폴더에 시험용 파일 한 개를 두고 파일명과 질문만 전달한다. 설치 시 사용한 문장이나 예상 답을 대화에 넣지 않는다.
4. 실행 기록에서 스킬 선택, 시트와 머리글 조회, 실제 범위 읽기와 정답을 따로 판정한다. 다른 스킬이 함께 실행될 수 있다. `tabledown-formula-trace`만 실행하거나 직접 파일을 풀어 답한 사례는 `analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown` 실행으로 세지 않는다. 비교할 때는 같은 질문과 원본 파일을 사용한다.
5. 재고 부족분과 수식의 저장 여부는 같은 질문을 새 대화에서 반복한다. 재고와 기준값이 떨어진 열에 있을 때 중간 열의 메모가 출력됐는지 확인한다. 수식의 경우 저장된 0과 저장값이 없는 셀을 구분한다. 스킬이 읽은 범위와 모델이 추가로 실행한 검사 결과를 따로 기록한다.

일반 탭 구분 텍스트를 CSV의 따옴표 규칙으로 읽으면 서로 다른 행의 따옴표가 한 필드의 양끝으로 처리될 수 있다. `test_pasted_quotes_cannot_merge_rows_or_shift_a_selection`으로 행 번호를 확인하고, 파일의 따옴표 처리는 `test_tsv_file_supports_spreadsheet_quoting_and_explicit_literal_text`로 따로 확인한다. 범위 검사는 열을 자르기 전의 너비를 쓴다. 필요한 너비를 확인하고 마지막 요청 행을 읽었으면 뒤의 레코드는 읽지 않는다. 짧은 행만 골랐다면 표 너비를 확인하려고 뒤쪽 레코드까지 살펴볼 수 있다.

Markdown 셀의 양끝 공백은 `markdown_table_to_rows`가 칸을 나눈 뒤 패딩을 지울 때 사라진다. `test_markdown_roundtrip_preserves_significant_whitespace`로 원래 셀과 다시 읽은 값을 비교한다. 제어문자 거부, 선택 밖의 데이터 보호, 실패 시 파일이 생기지 않는지도 검사한다. Agensi에 새 버전을 공개한 뒤에는 `get_skill`로 문서와 실행 파일의 모든 조각을 다시 받아 제출 파일과 SHA-256을 비교하고 같은 입력으로 재검사한다.

별도 수식 추적 스킬과 함께 실행할 때 `export.py`의 `-I` 옵션을 `trace.py`에도 적용하면 같은 폴더의 `graph.py`를 찾지 못한다. 수식 추적 스킬의 실행 예시를 따르거나 전용 Python에서 `-E -s`로 `trace.py`를 실행한다.

### 별도 수식 분석 스킬의 검증

[수식 추적 스킬](../skills/tabledown-formula-trace/SKILL.md)의 실행 파일은 앱에 포함하지 않는다. `requirements-test.txt`를 설치한 환경에서 `python -m unittest discover -s tests -p 'test_formula_trace_skill.py'`로 원본 불변, 두 수식 XML 형식, 시트 간 조회와 집계, 오류 경로, 수식이 빠진 셀, 한도와 HTML 출력을 확인한다. XML의 수식 소유 셀과 참조값만 있는 셀을 구분한다. 동일 주소의 값이 충돌하면 병합을 중단한다.

2026-12-20에 iMac의 간결 XML과 Windows의 셀별 XML을 합칠 때 같은 `'세금 표'!C3`을 `false`와 `False`로 읽어 분석이 중단됐다. 두 형식 모두 원본 XML 표기는 유지한다. 스킬에서 `값종류="boolean"`에 한해 대소문자와 수식 대입에 쓰이는 논리값 표기(`1`·`-1`·`0`)를 통일한다. 같은 글자의 텍스트나 숫자와 합치지 않는다. `test_mac_and_windows_xml_match_boolean_references_to_selected_cells`는 참조만 있는 셀과 수식이 있는 셀을 입력 순서에 관계없이 연결하는지 확인한다.

한국어 Windows PowerShell 5.1에서 `>`로 저장하니 스킬의 종료 코드는 0이었지만 한글 시트명이 깨졌다. PowerShell 7.7.1에서는 같은 문제가 없었다. 스킬에 `--output`을 지정하면 파일을 UTF-8로 직접 저장한다. `test_direct_output_uses_utf8_and_never_overwrites`에서 한글·이모지와 기존 출력 파일, 입력 파일 보존을 확인한다. 실제 PC에서는 두 셸의 결과를 바이트 단위로 대조했다.

### Windows에서 Excel과 Obsidian을 대조하는 방법

- 공개판과 개발판의 버전 표기가 같을 수 있다. ZIP과 내부 EXE의 SHA-256, 실행 경로와 PID를 먼저 확인한다. HTML 표를 Markdown으로 변환하는지 전후에 확인해 자동 변환을 끈 상태에서 우연히 통과한 경우를 제외한다.
- Excel의 일반 복사와 잘라내기는 실제 클립보드를 사용한다. `Range.Copy`에 대상 범위를 직접 주지 않는다. 원본을 복사하고 기다린 뒤 `CutCopyMode`가 복사는 1, 잘라내기는 2인지, 클립보드 변경 번호가 유지되는지 확인한다. 별도로 지연 없이 붙여넣는다. `Worksheet.Paste` 후 수량을 바꾸고 저장해 다시 열어 수식, 금액, 코드와 원래 자리를 대조한다. 붙이기 전 상태 해제와 붙이기 후 수식 손실은 구분한다.
- 2026-12-20 비대화형 세션(Session 0)에서는 전역 단축키를 등록하지 못했고 보이는 Excel 창도 없었다. 원래의 창 검사에서는 명령이 중단되고 클립보드가 유지됐다. 별도 소스 시험에서는 현재 시험 프로세스만 보이는 창으로 취급해서 메뉴 항목의 동작을 호출하고 대화상자 문구를 수집했다. 이 결과로 로그인한 사용자의 트레이 조작과 배포 패키지의 단축키를 판정할 수 없다.
- Obsidian 원문 보기에서 복사한 Markdown 표에 HTML까지 있으면 원본을 유지한다. Windows Excel이 일반 `<br>`을 새 행으로 해석한 사례가 있다. 같은 표를 메모장에 붙여 다시 복사하면 Tabledown이 셀 내부 줄바꿈 표시를 추가한다. 두 경우 모두 Excel에서 저장된 행 수와 다음 행의 위치를 비교한다.

### 회귀 방지 테스트 (변환 로직 수정 후 반드시 통과)
`tests/test_native_excel_clipboard.py`, `tests/test_copy_as_markdown_macos.py`, `windows/tests/test_excel_markdown.py`에서 Excel 원본을 쓰지 않는 경로와 명시적 Markdown 복사를 따로 검사한다. Windows 네이티브 클립보드와 트레이는 Windows에서 검증한다.

`scripts/run_test_matrix.py` 의 converter 테스트군:
- `html_table_with_markdown_text_preserved` → 불변식 1
- `html_clipboard_keeps_html` → 불변식 3 (순수 Excel 표도 html 유지)
- `html_table_in_document_augments_text`, `html_table_in_document_keeps_html` → 불변식 4
- `is_table_xml_rejects_config`, `config_xml_left_untouched` → 불변식 5 (XML false positive 차단)
- `table_xml_not_auto_converted` → 불변식 5 (워처가 XML 을 표로 자동 변환하지 않음)
- `model_to_xml_roundtrip` → 불변식 5 (모델↔XML 무손실 — 세로 중첩 포함)
- `model_to_xml_header_in_attribute` → 불변식 5 (가로 헤더는 `n=`/`이름=` 속성, 가로 header→tag 금지)
- `model_to_xml_key_header_survives_own_parser` → 불변식 5 (expat이 거부하는 세로 키 헤더는 데이터로 강등, 자기 출력 왕복)
- `merged_excel_to_xml_nests_group_header`, `merged_excel_to_xml_keeps_subheader_cell` → 불변식 5
  (가로 다단 헤더를 `<열그룹>` 으로 중첩 보존)
- `forward_fill_fills_left_key_column`, `forward_fill_stops_at_data_column` → 불변식 5
  (XML 빈 칸 채우기: 키 열만 채우고 값 열은 보존)
- `forward_fill_horizontal_left` → 불변식 5 (위가 비면 좌측 값으로 가로 채움)
- `markdown_fill_vertical_key_column`, `markdown_fill_horizontal_band_and_key` → 불변식 5
  (마크다운 헤더 프레임 채우기: 세로 키 열 + 가로 그룹 밴드)
- `markdown_fill_keeps_value_blank` → 불변식 5 (마크다운 채우기도 값 영역 빈칸은 보존)
- `markdown_fill_off_keeps_blanks` → 불변식 5 (토글 OFF 면 병합 빈칸 유지 — 종전 동작 무회귀)

실행 (시스템 클립보드 안 건드리는 순수 변환 테스트만):
```bash
.venv/bin/python -c "import sys; sys.path.insert(0,'scripts'); \
from run_test_matrix import run_converter_tests; \
r=run_converter_tests(); print(sum(x.ok for x in r),'/',len(r),'passed'); \
[print('FAIL',x.name,x.detail) for x in r if not x.ok]"
```

---

## 설정 영속성 정책 (UX 결정 — 2026-06-10 확정)

| 상태 | 영속 | 근거 |
|------|------|------|
| 변환 토글(`enabled`) | **비영속** (매 실행 켜짐) | 토글은 "일시정지" 용도. 영속화하면 "몇 주 전에 꺼둔 걸 잊고 고장으로 오인"하는 사고가 더 흔함. macOS·Windows 동일. |
| `fill_blanks`, 언어 | 영속 (NSUserDefaults / `%APPDATA%` JSON) | 명시적 환경설정. |
| `welcome_shown` (첫 실행 안내 1회) | 영속 | 알럿 표시 **전에** 마킹 — 실패해도 매 실행 반복 금지. |
| 로그인 시 자동 실행 | 영속 — **OS 가 보관**, 우리 설정 파일엔 안 씀 | macOS: SMAppService(시스템 로그인 항목). Windows: MSIX StartupTask(설정 ▸ 앱 ▸ 시작 프로그램). 둘 다 OS 가 진실의 원천이라 JSON/NSUserDefaults 그림자를 두지 말 것(드리프트 발생). |

- `enabled` 를 영속화하자는 제안이 다시 나오면 위 근거와 함께 재논의할 것 (실수로 "정리"하지 말 것).
- **재개는 새 복사부터 (2026-11-03)**: 일시정지 중 복사한 내용은 다시 켤 때 변환하지 않는다(앱 시작 때와 같은
  동작). 켜는 순간 `_last_change_count`를 현재 세대로 맞춘 뒤 `enabled`를 뒤집는다(macOS `toggle`, Windows
  `_set_enabled`). 원본 TSV가 필요해 끄고 복사한 클립보드가 재개 시 Markdown으로 바뀌던 문제다.
- Windows 설정 저장은 `tabledown_windows/settings.py` 의 **read-modify-write** 만 사용 — 통째로 덮어쓰면 다른 키가 소실된다(과거 i18n 저장기가 그랬음).

### 로그인 시 자동 실행 (macOS `login_item` ↔ Windows `startup_task`)
- **macOS**: `tablemark/login_item.py`(SMAppService). **Windows**: `windows/tabledown_windows/startup_task.py`
  (WinRT `StartupTask`, `winsdk`). 둘 다 `is_supported()`/`is_enabled()`/`set_enabled()` 형태로,
  미지원 환경에선 `is_supported()` False → 메뉴에서 항목 숨김(graceful fallback). 동형 유지할 것.
- **Windows TaskId 는 매니페스트와 일치해야 함**: `startup_task.TASK_ID = "TabledownStartup"` 은
  `windows/packaging/AppxManifest.xml` 의 `<uap5:StartupTask TaskId="TabledownStartup" Enabled="false">`
  와 정확히 같아야 한다. 매니페스트는 `Enabled="false"`(기본 꺼짐) — 토글/설정으로만 켜짐.
- **한 operation = 한 전용 스레드**(`_run` → `asyncio.run`): 각 공개 함수(`current_state`/`set_enabled`)는
  get→토글→read-back 을 **하나의 코루틴**으로 묶어 **하나의 워커 스레드**에서 실행한다. 이유 ①: pystray 펌프
  스레드는 Windows 메시지 루프를 돌리는데 거기서 직접 WinRT async 를 await 하면 COM apartment/메시지 펌프와
  얽혀 교착될 수 있다(호출자는 `join()` 으로 잠깐 블록만). 이유 ②: 한 스레드(한 apartment 수명) 안에서 task
  프록시를 만들고 쓰므로 **WinRT 객체를 스레드 간 공유하지 않는다**. **enable 은 워커, disable 은 호출자 스레드**
  식으로 나누지 말 것 — `disable()` 도 코루틴 안에 둬 같은 스레드에서 호출한다(과거 리뷰 지적).
- **`asyncio.run` 은 코루틴만 받는다**: winsdk `IAsyncOperation` 은 awaitable 이지만 코루틴이 아니라 바로
  넘기면 `ValueError`. 작업을 `async def`(`_read_state_coro`/`_set_enabled_coro`) 안에 둬 워커 스레드에서 생성·await 한다.
- **거짓 비활성(false-disable) 감지**: Windows 는 사용자가 작업 관리자에서 끈 항목(`disabled_by_user`)·
  정책 제어(`disabled_by_policy`)는 `request_enable_async()` 로도 못 켠다. `set_enabled()` 가 read-back
  상태명을 돌려주므로 체크마크가 거짓으로 켜지지 않고, 앱이 안내 알림을 띄운다. **enable 결과를 무조건
  성공으로 가정하지 말 것.**

### 단일 인스턴스 (Windows 전용 — `single_instance.py`)
- **왜 Windows 만**: macOS 는 LaunchServices 가 `.app` 두 번째 실행을 막아 공짜로 단일 인스턴스다.
  Windows 는 아무 것도 안 막아서 **수동 실행 + StartupTask(로그인 자동실행), 더블클릭 중복, 크래시가
  남긴 유령 프로세스**가 각각 트레이 아이콘 + 클립보드 워처를 하나씩 더 띄운다. **워처가 둘이면 클립보드를
  서로 덮어써 변환 불변식(0~4)이 깨질 수 있다** → `main()` 은 두 번째 인스턴스를 거부한다.
- **가드**: named mutex `CreateMutexW("Local\\TabledownSingleInstance")`. 첫 프로세스가 만들고, 이후
  프로세스는 `ERROR_ALREADY_EXISTS` 를 보고 `main()` 에서 조용히 빠진다(`acquire_single_instance()` → False).
  핸들은 **모듈 전역(`_held_handle`)에 잡아둬 프로세스 수명 내내 안 닫는다** — 닫으면 mutex 가 풀려 세 번째가
  들어온다. **이 보유를 "안 쓰는 변수"로 보고 지우지 말 것.**
- **`Local\` 네임스페이스(세션 한정)**, `Global\` 아님 — 빠른 사용자 전환 시 사용자별 1개 허용이 의도다.
- **이식성**: kernel32 접근은 함수 안으로 미뤄(`_create_mutex`) **비-Windows(테스트 러너)에서 import 가
  안 깨지게** 한다. 거기선 `(None, False)` → "형제 없음, 실행 허용"으로 degrade(가드 없다고 시작 거부 금지).
  테스트는 `_create_mutex` 를 stub 해 first/second/no-kernel 3경로를 검증(windows/tests/test_windows_port.py `SingleInstanceTests` 3개).

## UI 관례 (메뉴·피드백)

- 메뉴 순서: 동작(토글·XML) → 설정 → 도움말·종료. 첫인상은 유틸리티.
- 시스템 알림(UNUserNotification)은 쓰지 않는다 — 권한 프롬프트가 떠서 "권한 0개" 셀링포인트가 깨짐.
  성공 피드백은 **메뉴바 아이콘 1초 체크 플래시**(`_flash_icon_success`, 에셋은 `scripts/make_menu_icons.py` 생성).
- **유료화 없음(2026-06-24 제거, 0.4.0)**: 앱은 완전 무료다. 구독·기부(IAP)·‘구매 복원’·Pro 잠금은 모두 제거됐다
  (`store.py` 삭제, `copy_as_xml` 게이팅 해제). XML 변환·⌘⌃X 단축키는 무료 기능. 유료화를 다시 넣자는
  제안이 나오면 [project_distribution_strategy] 의 "무료 배포·예산 0" 결정과 함께 재논의할 것 — 실수로
  되살리지 말 것.
- **‘후원하기’ 외부 링크 없음(2026-06-26 제거 — 출시된 적 없음)**: 0.4.0 개발 중 잠깐 넣었던 ‘후원하기’
  외부 링크 메뉴(`DONATE_URL` 상수 + `open_donate` 핸들러, macOS `NSWorkspace`·Windows `ShellExecuteW`)는
  **미출시 상태에서 제거**됐다(당시 2026-06-26 GitHub 최신 릴리스 v0.2.4 엔 들어간 적 없고, `DONATE_URL=""` 라 사용자에게 노출된
  적도 없음). 앱은 완전 무료라 후원·결제·게이팅 UI 를 두지 않는다. 외부 후원 링크(또는 IAP)를 다시 넣자는
  제안이 나오면 [project_distribution_strategy] 의 "무료 배포·예산 0" 방향과 함께 재논의할 것 — 실수로
  되살리지 말 것. (스토어 심사: Mac App Store·Windows Store 는 개발자 후원 외부 링크가 정책상 회색지대일 수
  있어 굳이 다시 넣지 않는 편이 안전.)

## 전역 단축키 (글로벌 핫키 — 2026-06-24)

권한 0개 원칙 유지: macOS 는 Carbon `RegisterEventHotKey`, Windows 는 user32
`RegisterHotKey` — **둘 다 Accessibility/Input Monitoring 권한이 필요 없다.** 핫키는
항상 **액셀러레이터일 뿐** — 등록 실패해도 메뉴 항목은 그대로 동작하게 두는 graceful
fallback 을 지킬 것(`register()`/`start()` 가 False 를 돌려줄 뿐 예외를 던지지 않음).

**XML·수식 단축키는 Excel이 앞에 있을 때만 읽는다 (2026-11-03)**: macOS `_start_hotkey_export`
(NSWorkspace frontmost bundle id), Windows `_excel_in_front_for_hotkey`(foreground 창의 root owner 클래스
`XLMAIN`). 다른 앱이 앞이면 Excel을 읽지 않고 클립보드도 그대로 둔 채 안내한다 — Sheets·채팅 창에서 누른
단축키가 백그라운드 통합문서의 마지막 선택을 복사하던 개인정보 문제다. 확인할 수 없으면(None) 예전처럼 실행한다.
메뉴 항목에는 적용하지 않는다(명시적 선택이고, Windows는 트레이 클릭 때 foreground가 트레이 창이 됨). 권한은 필요 없다.

macOS 개발판의 수식 XML 복사 단축키는 Control과 쉼표(`,`)다(2026-12-02). 메뉴 막대에 `⌃,`를 표시한다. macOS 0.6.5 배포판은 `⌃⌘E`를 쓴다.

**초기 키 배정 기록(2026-06-24 확정, XML 키는 2026-06-29 ⌘⌃C→⌘⌃X 로 변경)**: 아래 표는 당시 상태다. 현재 배정은 [README](../README.md)를 따른다.
| 동작 | macOS | Windows |
|------|-------|---------|
| 자동변환 켜기/끄기(토글) | `⌘⌃T` (신규) | `Ctrl+Alt+T` (신규, 유일한 핫키) |
| 표→XML 복사 | `⌘⌃X` (`X`=XML mnemonic) | — (XML 기능 자체가 Windows 엔 아직 없음) |
- 선택 근거: `⌘⌃` 조합은 앱 충돌이 드물고 시스템 단축키(`⌃⌘F` 전체화면·`⌃⌘D` 사전·
  `⌃⌘Space` 이모지·`⌃⌘Q` 잠금)와 안 겹침. X↔T 는 키보드상 멀리 떨어져 오발 위험 낮음. Windows 는
  `Ctrl+Alt`(≈⌘⌃) 관례를 따르되 `Ctrl+Shift+T`(탭 복원)·시스템 예약 조합을 피함. macOS·
  Windows 모두 토글 글자를 **T 로 통일**.
- **XML 키 변경 이력(2026-06-29)**: 0.4.0 까진 `⌘⌃C`(C=Copy — XML 동작이 복사라 동작과 일치)였으나,
  사용자 요청으로 `⌘⌃X`(X=XML — 기능명 직관) 로 변경(0.4.1). `⌘⌃X` 도 macOS 기본·앱 단축키와
  충돌 없음(`⌘X` 잘라내기는 Ctrl 이 빠진 별개 조합). 키코드 `KEY_X = 7`(kVK_ANSI_X), 회귀 테스트
  이름도 `hotkey_keycodes_are_ansi_x_and_t` 로 갱신. **다시 C 로 되돌리자는 제안이 나오면 이
  사용자 확정 변경과 함께 재논의할 것.**
- **Windows XML 핫키 이력**: 초기에는 XML 수동 변환이 macOS 전용이어서 Windows에서 쓸 수 없었다.
  Windows에 일반·수식 XML 내보내기가 추가됐다. 현재 메뉴와 단축키는 [README](../README.md)를 따르고,
  일반 XML의 Excel 직접 선택 동작과 검증 조건은 위의 4-W를 참조한다.

### macOS — `tablemark/hotkey.py` (`GlobalHotkeys`)
- **⚠️ 하나의 핸들러가 핫키 ID 로 분기 (회귀 금지)**: Carbon 은 모든 `kEventHotKeyPressed` 를
  애플리케이션 이벤트 타겟에 설치된 핸들러들에 전달한다. 무조건 `noErr` 를 돌려주는 핸들러는
  이벤트를 **소비**하므로, 핫키마다 핸들러를 따로 설치하면 가장 나중에 설치된 핸들러 하나만
  (두 핫키 모두에 대해) 호출돼 **엉뚱한 콜백이 발화**한다. 그래서 핸들러는 **딱 하나**만 설치하고,
  이벤트에서 발화된 핫키 ID 를 읽어(`GetEventParameter` → `EventHotKeyID`) 맞는 콜백을 고른다.
  **이 구조를 "핫키별 핸들러"로 단순화하지 말 것.** (초기 단일핫키 설계는 핸들러 1개·핫키 1개라
  이 문제가 없었음 — 두 번째 핫키를 더하며 매니저로 전환.)
- `GetEventParameter` 의 `inBufferSize`/`outActualSize` 는 `ByteCount`=`unsigned long`(64비트
  macOS 8바이트) → ctypes `c_ulong`. (SDK `MacTypes.h` 확인.) 잘못된 폭을 쓰면 호출 시 인자가
  어긋난다.
- CFUNCTYPE 트램펄린(`_handler_func`)과 그 void* 캐스트는 **강한 참조로 살려둘 것** — GC 되면
  키 입력 시 해제된 메모리를 호출한다. 콜백은 메인 런루프 스레드에서 실행되므로 UI/클립보드 접근 안전.
- 메뉴를 열면 각 동작의 단축키가 보인다. 메뉴 항목의 키와 보조 키는 Carbon에 등록한 전역 단축키와 일치시킨다.

### Windows — `windows/tabledown_windows/hotkey.py` (`GlobalHotkey`)
- **NULL hwnd → 등록 스레드 큐로 WM_HOTKEY**: `RegisterHotKey(NULL, …)` 는 WM_HOTKEY 를 **등록한
  스레드의 메시지 큐**에 넣는다. 그래서 등록과 `GetMessageW` 펌프는 **같은 전용 스레드**에서 돈다.
  pystray 가 자기 메시지 루프를 다른 스레드에서 돌리므로 그 큐를 공유/블록하면 안 된다.
- `MOD_NOREPEAT` 로 누르고 있어도 한 번만 토글. `GetMessageW` 는 에러 시 -1 을 돌려주므로 restype 을
  **부호 있는** `c_int` 로(BOOL 로 두면 -1 을 못 읽음).
- **비-Windows degrade**: `_load_user32()` 는 `ctypes.WinDLL` 부재 시 None → `start()` False(스레드
  안 띄움). `single_instance.py` 와 동일 패턴이라 테스트 러너(macOS/Linux)에서 import·테스트가 안 깨짐.
- **bool 플립이 진실의 원천**: 토글은 `self.enabled` 플립이 본질(워처가 매 루프 읽음, GIL 원자적).
  핫키 스레드에서 호출돼도 변환 동작은 즉시 반영된다. 메뉴 체크마크는 `checked=lambda: self.enabled`
  라 다음에 메뉴 열 때 재평가되므로 **핫키 경로는 `_refresh_menu()` 를 건너뛴다**(펌프 스레드 밖에서
  Win32 HMENU 재구성은 불안전).
- **아이콘 리페인트 트레이드오프(의도된 결정 — 회귀 금지)**: 핫키 경로(`_set_enabled`)는 macOS 처럼
  즉시 슬래시를 보여주려고 `self.icon.icon=` 로 아이콘을 다시 그린다. 이건 pystray **공개** setter지만
  win32 구현이 호출 스레드에서 락 없이 `DestroyIcon→LoadImage→Shell_NotifyIcon` 을 한다 — 핫키
  스레드에서 호출하면 pystray 자신의 펌프-스레드 아이콘 쓰기(explorer 재시작 `WM_TASKBARCREATED`·
  해상도 변경)와 **이론상 경쟁**한다. 다만 한 사용자가 트레이 메뉴 클릭과 키 조합을 같은 마이크로초에
  못 누르고 explorer 재시작도 드물어 **사실상 도달 불가**, 최악도 일시적 잘못된/빈 아이콘(다음 리페인트
  때 자동 교정, GDI 핸들 오용일 뿐 크래시 아님)이다. 대안이 더 나빠 이 트레이드오프를 택함 — ① 리페인트
  생략 시 **아이콘이 영구 stale**("토글이 안 먹은 듯") ② 펌프 스레드로 마샬링하면 Windows 밖에서 검증
  불가한 pystray 내부(`_hwnd`/`_message_handlers`)에 결합. **기능 토글(bool 플립)은 이 리페인트에 절대
  의존하지 않는다.** (리뷰에서 medium 으로 지적된 race — 위 근거로 수용. "그냥 race 니까 고쳐"로 되돌려
  내부 결합이나 stale 아이콘을 도입하지 말 것.)
- 워커는 데몬 스레드라 강제 종료에도 안 매달림. `stop()` 은 `PostThreadMessageW(WM_QUIT)` 로
  `GetMessageW` 를 깨워 깔끔히 UnregisterHotKey. **ctypes 만 쓰므로 PyInstaller hidden import 불필요**
  (startup_task 의 `--collect-all winsdk` 같은 처리 없음).

### 회귀 방지 테스트
- macOS(`scripts/run_test_matrix.py` `run_hotkey_tests`): `hotkey_dispatch_routes_by_id`(ID 로 분기),
  `hotkey_single_binding_fallback`(ID 읽기 실패+1개면 그래도 발화), `hotkey_unknown_id_does_not_misfire`
  (2개+미상 ID 면 추측 금지), `hotkey_keycodes_are_x_t_and_comma`.
- Windows(`windows/tests/test_windows_port.py` `HotkeyTests`): `start_degrades_without_user32`,
  `register_calls_registerhotkey_with_combo`, `register_fails_when_combo_busy`,
  `handle_message_fires_on_matching_hotkey`/`ignores_other_messages`, `stop_before_start_is_safe`.

## 빌드 / 실행

- **로컬 테스트**: 소스 직접 실행 `.venv/bin/python run.py`
  (iCloud Drive 폴더라 `build_release.sh` 의 ad-hoc 빌드는 `com.apple.FinderInfo`
  xattr 때문에 codesign 검증이 실패함 — 로컬 동작 확인엔 소스 실행이 가장 확실.)
- **App Store(.pkg)**: `TABLEDOWN_BUILD=<build> bash scripts/build_app_store.sh`
  (build number 는 marketing version 과 무관하게 **직전 업로드보다 높아야** 함.
  자동 탐지된 MAS provisioning profile 사용.)
- **GitHub 배포(DMG)**: `NOTARY_PROFILE=tabledown-notary bash scripts/build_dmg.sh`
  (Developer ID 서명 + Apple 공증 + staple. 앱과 DMG **둘 다** 공증해야 함 — DMG 만
  staple 하면 "Record not found" 로 실패.)
- **DMG 자체 서명·최종 검증 (2026-10-07 보완)**: `scripts/build_dmg.sh`는 DMG 생성 → Developer ID 서명·검증 → DMG 공증 → staple → stapler/Gatekeeper 검증 순서로 실행하며 검증 실패 시 종료한다. 배포 담당자는 ZIP 재추출본과 DMG 내부 앱도 동기화 폴더 밖에서 `codesign --verify --deep --strict`와 Gatekeeper로 검증한다.
- **Windows 빌드는 `--collect-all winsdk` 필수**(`windows/build_windows.ps1`): `startup_task` 가 쓰는
  `winsdk` 는 namespace 모듈을 lazy import 하고 코드가 native `_winrt.pyd` 에 있어 PyInstaller 정적 분석이
  둘 다 놓친다. 빠지면 빌드는 통과하지만 **로그인 토글이 패키지 빌드에서 조용히 사라진다**(import 실패 →
  `is_supported()` False). 검증: frozen exe 에서 `winsdk.windows.applicationmodel.StartupTask` import 가 되고
  미패키지 실행 시 `OSError(ERROR_NOT_FOUND, -2147023728)` 로 깨끗이 떨어지면 OK.
- **Windows MSIX 패키징**: `windows/build_msix.ps1` — **pwsh 7 필수**. PowerShell 5.1(`powershell`)은 파서·
  UTF-8 인코딩 문제로 실패한다(커밋 `7be5ba5` 참조). 자체서명 테스트 패키지는 `pwsh -File windows/build_msix.ps1 -SelfSign`.
- **macOS 에서 Windows 테스트 빌드 얻기**: PyInstaller 는 크로스컴파일이 안 된다 → GitHub Actions
  `.github/workflows/windows-build.yml`(**`workflow_dispatch` 수동 트리거**)을 돌려 windows-latest 러너에서
  포터블 zip + 자체서명 MSIX(+공개 인증서) 아티팩트를 받는다.

## 버전 / 릴리스 관례
- **Windows는 Microsoft Store 출시 앱**: Store ID `9NGS4C0N2Z6L`, identity `LIMOD.Tabledown`(정확한 공개 값은 `windows/packaging/store-identity.json`). GitHub 공개와 Store 업데이트 제출을 각각 확인한다. Store용 빌드는 `windows-store.yml`, 자체서명 시험용은 `windows-build.yml`이며, `Tabledown.Dev` 패키지를 Store에 제출하지 않는다.
- **버전은 플랫폼별 2-트랙 (독립 SemVer)**: macOS = `tablemark/__init__.py` 의 `__version__`(현재 0.6.x 트랙),
  Windows = `windows/tabledown_windows/__init__.py` 의 `__version__`(현재 0.3.x 트랙). Windows 는 macOS 버전을
  **따르지 않는다** — MSIX PackageVersion 이 이 값을 읽으므로 공유하면 잘못 찍힌다(그 파일 주석 참조). 버전
  언급 시 어느 플랫폼인지 명시.
- 상세 변경 이력·검증·심사 상태는 `CHANGELOG.md`에 기록한다. README(한 `README.md` / 영 `README.en.md`)는 다운로드·현재 사용법을 동기화하고, 변경 이력이나 테스트 로그를 중복해 쌓지 않는다.
- **macOS 릴리스는 App Store 와 GitHub Release 에 같은 버전으로 동시 배포**(사용자 확정 2026-07-12):
  git 태그 `vX.Y.Z` + GitHub Release DMG(Latest) + App Store(.pkg) 업로드가 **한 세트**다. 셋 중 하나만
  올려 버전이 어긋나지 않게 할 것.
- 배포 상태는 확인 시점과 함께 구분한다. TestFlight 내부 배포·App Store 심사 제출·App Store 사용자
  공개·GitHub 공개를 각각 기록하며, 심사 승인 후 자동 공개 설정만으로 App Store 출시 완료라 쓰지 않는다.
  태그 소스와 검증 후보의 일치, 공개 DMG·ZIP 재다운로드의 SHA-256, Latest 고정 링크를 확인한다.
- git 태그 `vX.Y.Z`, GitHub Release 는 최신 버전을 Latest 로.
- README 의 DMG 다운로드 링크는 `releases/latest/download/Tabledown.dmg` —
  **Latest 릴리스에 DMG 에셋이 반드시 있어야** 404 가 안 난다.
