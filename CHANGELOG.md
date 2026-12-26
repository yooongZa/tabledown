# Changelog

이 프로젝트의 모든 주요 변경 사항은 이 파일에 기록됩니다.

형식은 [Keep a Changelog](https://keepachangelog.com/ko/1.1.0/) 를 따르며,
버전 번호는 [Semantic Versioning](https://semver.org/lang/ko/) 을 사용합니다.

## [Unreleased]

## Tabledown Export 1.1.1 · Codex용 Excel 분석 1.3.1 (2026-12-27)

- [Agensi 공개본](https://www.agensi.io/skills/tabledown-excel-to-markdown-and-formula-xml) 1.1.0과 [Codex 설치본](skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown/SKILL.md) 1.3.0에서 같은 결함을 재현하고 두 스킬의 변환 코드를 함께 수정했다. 데스크톱 앱과 수식 XML 형식은 변경하지 않았다.
- 탭으로 나눈 표를 붙여넣을 때 셀 양끝의 큰따옴표가 사라지거나 서로 다른 행이 한 셀로 합쳐지던 문제를 고쳤다. 따옴표로 여러 줄을 감싼 TSV를 표준입력으로 보내면 `--delimiter quoted-tsv`를 쓴다. CSV와 TSV 파일은 기존 따옴표 규칙을 유지한다.
- CSV와 TSV의 범위는 열을 자르기 전의 표 너비로 검사한다. 표 밖의 열을 요청하면 빈 열을 만들지 않고 오류를 알린다. 짧은 행의 빈칸과 마지막 구분자 뒤의 빈 셀은 보존한다.
- Markdown에서 각 줄 양끝의 공백, 연속 공백과 탭이 다시 읽을 때 유지되도록 숫자 문자 참조를 쓴다. 독립 검토에서 발견한 공백 제어문자 6종은 복원할 때 사라지거나 다른 글자가 되므로 선택한 셀에 있을 때만 문자 코드를 표시하고 출력을 중단한다.
- Python 3.10~3.14에서 스킬 검사 33개를 각각 통과했다. macOS 전체 검사 399개와 공통 변환 검사 60개를 통과했다. macOS에서 Windows용 검사 133개를 통과하고 32개를 건너뛰었다. Windows 실기기는 확인하지 않았다.
- 한국 시각 08시 01분에 Agensi에 두 파일을 제출하고 무료 공개와 보안 검사 승인을 확인했다. `get_skill`로 다시 받은 문서와 실행 파일의 SHA-256이 각각 제출본과 일치했다. 공개본의 변환 검사 30개와 명령 98건을 확인했다. 명령 검사에는 임의 범위 72건, 오류 처리 10건, 기존 통합문서 2개의 합계 수식과 저장값 확인이 포함된다. Markdown은 Tabledown과 로컬 cmark-gfm, markdown-it-py로 다시 읽어 셀 값을 대조했다.

## Tabledown Excel 분석 1.3.0 · Codex 자동 선택 (2026-12-27)

- [Codex용 스킬](skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown/SKILL.md)의 이름과 설치 폴더를 `analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown`으로 바꿨다. [설치 안내](README.md#codex-excel)에 이전 버전 사용자를 위한 절차와 재고·수식 질문 예시를 추가했다. Agensi 1.1.0과 같은 `scripts/export.py`를 사용한다.
- 재고가 기준에 못 미치는 지점별 부족분을 합산하고, 합계 셀의 수식과 저장값을 구분하도록 안내했다. 떨어진 열을 읽을 때 중간 열의 메모가 출력되지 않는지, 저장된 0과 저장값이 없는 수식을 구분하는지 검사한다.
- Codex CLI 0.180.0-alpha.5.1은 `omit_skill_descriptions`가 켜져 있었다. 설명만 바꿔 시험한 두 질문에서는 기존처럼 다른 도구가 선택됐다. 이름을 바꾼 중간 후보도 같은 재고 질문을 반복하자 결과가 달라졌다.
- 최종 후보를 macOS의 Codex `gpt-6.3-astra`에서 시험했다. Agensi와 기본 스프레드시트, 수식 추적 스킬을 켜 둔 채 파일명과 질문만 전달했다. 같은 6문항에서 1.2.0은 4건, 새 후보는 6건 모두 분석 스크립트로 범위를 읽었다. 첫 시험을 포함해 재고와 수식 저장 여부는 각각 3회 모두 실행됐고, 별도 파일 2건에서도 실행됐다. 총 12개 대화에서 원본은 유지됐다. 주문표를 변환한 뒤 모델의 별도 XML 검산이 한 번 실패했으나 재검산과 출력물 대조를 통과했다. 한 모델에서 관찰한 결과다.
- macOS에서 공개 다운로드 검사 포함 390개와 공통 변환 검사 60개를 통과했다. Windows용 검사는 macOS에서 133개를 통과하고 32개를 건너뛰었다. Windows 실기기 설치와 실행은 확인하지 않았다.

### GitHub에서 다시 설치한 1.3.0의 자동 선택

[공개 커밋 26766a2](https://github.com/yooongZa/tabledown/commit/26766a25e518888acaa6c492d71c64141db42978)를 README 주소에서 다시 설치했다. 설치한 네 파일의 SHA-256은 위 후보와 일치했고 설치본으로 실행한 검사 24개를 통과했다. 새 대화마다 엑셀 파일 하나와 질문만 제공했다. 스킬 지침을 열고 `scripts/export.py`로 시트와 머리글을 조회한 뒤 필요한 범위를 읽은 횟수다.

| 설치본과 첫 목록에 표시한 정보 | 기존 6문항 | 재고 부족분 | 수식 결과 저장 여부 | 새 파일 2건 | 전체 대화 |
|---|---:|---:|---:|---:|---:|
| 로컬 후보, 이름과 경로 | 6/6 | 3/3 | 3/3 | 2/2 | 12/12 |
| GitHub에서 다시 설치, 이름과 경로 | 4/6 | 2/3 | 2/3 | 1/2 | 9/12 |
| GitHub에서 다시 설치, 설명도 표시 | 6/6 | 3/3 | 3/3 | 2/2 | 12/12 |

재고와 수식 결과는 기존 6문항에 포함된 첫 시험과 각각 두 번의 반복을 합쳐 집계했다. 기본 설정에서는 두 설치본을 합쳐 재고와 수식 결과가 각각 6회 중 5회 자동으로 선택됐다. 다른 도구로 처리한 3건도 답은 맞았지만 중간 출력에 질문과 무관한 시험용 셀이 포함됐다. 주문표 변환 후 별도 XML 검산은 재시도해 통과했다. 모든 원본 파일은 유지됐다.

설명 표시는 해당 세션에만 `features.omit_skill_descriptions=false`를 적용했다. 이 조건에서는 중간 출력에 제외 대상 셀의 표식이 없었다. 한 모델에서 적은 횟수로 시험했고 같은 설정에서도 선택이 달라졌다. 다른 대화의 자동 선택률을 예측할 수는 없다.

## Tabledown Excel 분석 1.2.0 · Codex 직접 설치 (2026-12-27)

- [1.2.0 스킬 폴더](https://github.com/yooongZa/tabledown/tree/cee981d15187f0e85a1af66b200a2a13f3da81a4/skills/tabledown-excel-analysis)를 Codex에 직접 설치할 수 있게 했다. 설치 방법은 [한국어](README.md#codex-excel)와 [영어](README.en.md#codex-excel)로 안내한다. 모델은 파일과 질문을 보고 이 스킬을 선택할 수 있다. 특정 실행이 필요하면 `$tabledown-excel-analysis`를 지정한다.
- Codex용 폴더 이름을 `tabledown-export`에서 `tabledown-excel-analysis`로 바꿨다. `scripts/setup.py`가 설치된 스킬의 전용 Python 환경을 준비한다. Agensi 1.1.0의 공개 상태와 데스크톱 앱은 그대로 유지했다. Agensi에서 직접 불러온 1.1.0과 Codex용 1.2.0의 `scripts/export.py`는 바이트 단위로 일치한다.
- Python 3.10~3.14에서 한글과 공백이 있는 경로에 설치하고 스킬 검사 22개를 각각 통과했다. macOS에서 공개 다운로드 검사 포함 388개와 공통 변환 검사 60개를 통과했다. macOS에서 실행한 Windows용 검사 165개 중 133개가 통과했고 32개는 건너뛰었다. Windows 실기기 설치는 확인하지 않았다.
- 배포 전 Codex에서 자동 선택을 시험했다. Agensi만 연결한 상태에서 기존 질문 4건의 자동 호출은 0건이었다. 같은 네 질문으로 GitHub의 기존 `tabledown-export`를 직접 설치해 시험했을 때는 1건이었다. 새 이름의 후보는 기존 4건 모두 시트와 머리글을 조회하고 범위를 읽었다. 추가한 재고 계산과 수식 결과 저장 여부 질문에서는 다른 도구를 사용했다. 한 모델에서 질문별로 한 번씩 시험한 결과다.
- 다른 수식 추적 도구를 함께 실행할 때 `-I`를 그대로 적용하면 같은 폴더의 모듈을 찾지 못한 사례가 있었다. 전용 Python으로 `trace.py`를 `-E -s`와 함께 실행해 확인하고 스킬 지침에 반영했다.
- [공개 커밋 cee981d](https://github.com/yooongZa/tabledown/commit/cee981d15187f0e85a1af66b200a2a13f3da81a4)의 스킬을 README의 GitHub 주소에서 다시 설치했다. 네 파일의 SHA-256이 모두 일치했고, 합성 통합문서 4개에서 직접 실행한 17개 검사가 통과했다.
- 공개 설치본은 macOS의 Codex `gpt-6.3-astra`에서 질문 6건 중 4건에 자동으로 선택됐다. 기존 질문 4건에서는 모두 시트와 머리글을 조회하고 Markdown과 XML로 범위를 읽었다. 매출 비교에서 목표 합계 셀도 하나 더 읽었다. 재고와 수식 저장값에 관한 추가 질문 2건은 다른 도구를 사용했다. 질문별로 한 번씩 실행했고 원본은 모두 유지됐다. 모델의 보조 검사 두 건은 재시도 후 완료됐다. 생성된 Markdown 파일과 XML 파일에서 합계 73과 수식 `=SUM(D2:D4)`를 확인했다. 기록은 `outputs/codex-native-20261227-001101/`에 보관했다.

## Tabledown Export 1.1.0 · Excel 분석 범위 선택 (2026-12-26)

- 질문과 저장한 Excel 파일만 전달해도 AI가 `sheets`로 표시된 시트를 살펴보고 `headers`로 머리글 후보를 확인한다. 필요한 값은 Markdown으로, 계산식과 저장값은 XML로 읽고 답변에 근거 범위를 밝힌다. 시트와 범위를 지정한 요청은 탐색을 생략한다. 데스크톱 앱과 별도 수식 추적 스킬은 그대로 유지했다.
- 첫 검토에서 머리글 중간에 빈칸이 있으면 다음 행의 본문까지 후보에 포함되고, 시트에서 기본으로 숨긴 행이 표시되는 사례를 확인했다. 미리보기를 한 행으로 제한하고, 제목과 본문 구분이 모호하면 주소만 안내하도록 수정했다. 숨긴 행과 열, 기본 숨김 행을 제외했다. 독립 검토에서 빈칸이 있는 머리글, 한 칸짜리 머리글, 기본 숨김 행을 최종 ZIP으로 다시 확인했다. 실제 Markdown·XML 내보내기는 범위 안의 숨긴 셀을 포함한다.
- macOS에서 스킬 검사 19개를 Python 3.10·3.11·3.13·3.14에서 각각 통과했다. 공개 다운로드 링크 검사를 포함한 전체 검사 385개와 공통 변환 검사 60개가 통과했다. macOS에서 실행한 Windows용 검사 165개 중 133개가 통과했고 32개는 건너뛰었다. Windows 실기기에서는 실행하지 않았다.
- ZIP의 스크립트로 두 통합문서에서 10회 실행해 결과와 원본 보존을 확인했다. 별도 에이전트에 ZIP에서 꺼낸 스킬과 시험 파일, 시트 주소가 없는 질문을 제공했다. 에이전트가 ‘품목별 매출’ 시트의 B5:B10과 E5:F10을 읽어 도자기 컵의 증가액 51,000원을 찾고, F10의 `=SUM(F6:F9)`와 저장값 403,000원을 확인했다. 6,003행인 주문 이력 시트의 본문과 담당자 열은 선택하지 않았다.
- 한국 시각 23시 41분에 [Agensi](https://www.agensi.io/skills/tabledown-excel-to-markdown-and-formula-xml)에 무료 업데이트를 제출했다. 23시 43분에 공개 페이지의 보안 검사 통과 표시와 1.1.0, `SKILL.md`와 `scripts/export.py`, 소개글과 주문표 분석 예시를 확인했다. 제출한 `tabledown-export-1.1.0.zip`의 SHA-256은 `ffe5a451d58d4cb176ce539071f1d0607d402b282bdaf01907d4a6bd92854ed7`이다. 검증 기록은 `outputs/agensi-1.1.0/`에 보관했다. Agensi에서 내려받은 설치본의 실행은 확인하지 않았다.

## Tabledown Export 1.0.0 · 무료 에이전트 스킬 (2026-12-26)

- 2026년 12월 26일 ‘Tabledown — Excel to Markdown and Formula XML’을 무료로 제출했다. 유료 도구는 연결하지 않았다. 한국 시각 20시 43분에 [Agensi 판매자 화면](https://www.agensi.io/dashboard#my-skills)에서 심사 대기를 확인했고 23시 15분에 1.0.0 무료 공개를 확인했다. 제출한 `tabledown-export-1.0.0.zip`의 SHA-256은 `4cd2c85b85ba98b61dd8d3bcaf35e936b20b3a0c50d2e1d75dea40350236396b`이다.
- [Tabledown Export](https://github.com/yooongZa/tabledown/blob/12b2da349434867f1fb568c7283ce04d48293580/skills/tabledown-export/SKILL.md)가 Excel 저장본과 Google Sheets에서 내보낸 CSV·TSV, 대화에 붙여넣은 표를 Markdown으로 변환한다. Excel 시트와 범위를 지정하면 수식과 저장값을 셀별 XML로 내보낸다. 저장 결과가 없는 수식은 따로 표시한다. 데스크톱 앱과 기존 수식 추적 스킬은 변경하지 않았다.
- macOS에서 새 스킬 9개, Markdown 왕복 18개, 공통 변환 60개, 기존 수식 추적 19개 검사를 통과했다. ZIP에서 꺼낸 스크립트만으로 주문표의 줄바꿈·빈칸·세로줄과 D5 수식의 저장값 73을 확인했다. 원본과 기존 출력은 유지됐고 선택 밖의 메모는 출력되지 않았다. Windows 실행과 Agensi에서의 실제 호출은 확인하지 않았다.

## [0.6.7] (macOS) · [0.3.7] (Windows) - 2026-12-20

### 배포 현황과 공개본 검증

- [macOS 0.6.7](https://github.com/yooongZa/tabledown/releases/tag/v0.6.7)과 [Windows 0.3.7](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.7)을 12월 20일 19시 46분(한국 시각)에 공개했다. 두 태그는 구현과 제품 명세를 포함한 커밋 `a60a64c`을 가리킨다. GitHub Latest는 Mac 버전이다. 두 언어 README와 Windows 안내의 다운로드 링크를 갱신했다.
- GitHub 공개 파일 8개를 다시 내려받아 모두 배포 전 파일과 SHA-256이 일치하는지 확인했다. [최신 Mac DMG](https://github.com/yooongZa/tabledown/releases/latest/download/Tabledown.dmg)도 같은 파일이다. 공개 후 다운로드 링크 검사를 포함해 Mac 검사 366개가 모두 통과했다.
- **Mac App Store**에 0.6.7(빌드 0.6.13)과 한국어·영어 소개, 업데이트 안내를 제출했다. 19시 55분 기준 심사 대기(`WAITING_FOR_REVIEW`)이며 승인 후 자동 공개된다. 한국과 미국의 스토어 공개 버전은 0.6.6이었다. TestFlight는 내부 그룹에서 0.6.13이 테스트 중임을 확인했다.
- **Microsoft Store**용으로 `LIMOD.Tabledown` 0.3.7.0의 무서명 MSIX를 빌드해 검증했다. Partner Center에 한국어·영어로 소개와 변경 내용을 갱신하고 심사용 테스트 절차를 저장했다. 새 패키지만 남은 것을 확인하고 제출했다. 19시 55분 기준 제출 11은 인증 중(`In certification`)이며, 통과 후 자동 공개된다. 가격과 판매 지역은 유지했다. GitHub의 자체 서명 MSIX는 `Tabledown.Dev` 설치 시험용이다.

| 배포 파일 | SHA-256 |
| --- | --- |
| Mac DMG | `4b7dfcbcc443cc55277f62edb7d5134522534e69a2a61e6c769e0e5717a920cb` |
| Mac 공증 ZIP | `473ab1fee87e66ff94153950ea7b02250a1903213bd990e0373cd3e786b6c7d3` |
| Mac App Store PKG | `8e526c4ba8b985d4a6705c2fccd4aaff9259abff03a8b55360ac258d722dba23` |
| Windows 휴대용 ZIP | `3e08d29f2045ef1d757fab5faa49c89092f9f949b8f17f1074d88d33d8d5bdfd` |
| Windows 설치 시험용 MSIX | `01efca4c4ad3552e2b733b7743f20cb1be272aaad5ada48d9897e7ec1a7a12e8` |
| Microsoft Store 제출용 MSIX | `865f3fc0e9665f54cff5cd568607efde28d9ce6ec23bc07b6e59448419023b17` |

- Mac 앱과 DMG는 서명·공증과 공증 티켓 첨부를 확인했다. DMG에서 꺼낸 앱과 ZIP을 다시 푼 앱 모두 Gatekeeper 검사를 통과했다. App Store PKG는 서명·샌드박스·Excel 자동화 권한과 Apple 유효성 검사를 통과했다. 세 경로에서 앱 소스 21개가 빌드 커밋과 일치했다.
- 잠긴 iMac에서 공개 ZIP을 직접 받아 해시·서명·공증 티켓과 Gatekeeper 판정을 확인했다. 임시 경로의 `Tabledown.app/Contents/MacOS/Tabledown` 0.6.7(0.6.13)을 두 번 실행했다. 매번 단축키 3개가 등록되고 클립보드 감시가 시작됐다. 클립보드 변경 번호는 같았다. 설치본은 교체하지 않았으며 이 공개본으로 메뉴와 Excel 붙여넣기를 다시 시험하지 않았다.
- GitHub Actions [Windows 공개용](https://github.com/yooongZa/tabledown/actions/runs/50614779173)과 [Store용](https://github.com/yooongZa/tabledown/actions/runs/50614781526) 실행에서 각각 297개 검사가 통과했고 20개는 건너뛰었다. 두 실행 모두 MSIX와 해당 휴대용 ZIP의 파일 715개가 일치했다. 패키지에서 추출한 EXE의 실행, 중복 실행 차단, 단축키 3개 등록과 변환 켜기·끄기를 확인했다.
- Windows 실기기의 비대화형 세션에서 공개 ZIP과 해시가 같은 파일을 풀어 `Tabledown-Windows/Tabledown-Windows.exe`를 실행했다. 첫 검사에서 PowerShell의 복사 상태 설정 오류와 잘라낸 범위의 원래 위치를 잘못 읽는 오류가 있었다. 시험 도구를 고쳐 원래 주소를 직접 확인하고 17건을 모두 다시 실행했다.
- Excel에서 대기 후 붙여넣기 5회, 즉시 붙여넣기 3회, 잘라내기 5회, 다른 시트·다른 통합문서에 붙여넣기 각 2회 모두 수량을 바꾸면 2,400이 6,000으로 바뀌었다. 새 Excel 프로세스로 저장한 파일 17개를 다시 열어 수식 51개, 코드와 우편번호의 앞자리 0, 잘라낸 자리의 빈칸을 확인했다. 이 세션에서는 단축키 3개가 등록되지 않았다. 로그인한 사용자의 트레이·단축키, MSIX 설치와 Store 업데이트는 미검증이다.
- 배포 검증 기록은 `outputs/releases/20261220-mac067-win037/`에 보관했다. 아래 실기기 비교는 개발 중 시험한 빌드의 결과다.

### Excel 수식 보존과 여러 시트 분석 (2026-12-20)

- Mac·Windows에서 Excel 기본 복사와 잘라내기를 식별하면 자동 변환이 클립보드를 다시 쓰지 않는다. 노트용 표는 범위를 선택하고 메뉴바·트레이의 ‘마크다운 복사’를 누른다. 별도 단축키는 추가하지 않았다. Google Sheets와 웹 표의 자동 변환, 일반·수식 XML 단축키는 유지했다.
- Mac에서 다른 시트의 범위에 오류나 빈칸이 섞이면 현재 시트의 같은 주소에서 값을 읽을 수 있었다. 수식 XML이 참조한 시트의 주소를 끝까지 유지하도록 수정했다. Excel의 첫 선택 응답 시간 초과와 자동화 권한 거부도 선택 범위 오류와 구분한다.
- 별도 [수식 추적 스킬](skills/tabledown-formula-trace/SKILL.md)을 추가했다. 지정한 통합문서나 여러 수식 XML에서 원가와 요율, 조회·집계에 기여한 행, 변경의 영향, 오류 경로와 순환을 찾는다. 지정 범위에서 이웃한 수식과 다른 고정값·빈칸·수식을 표시한다. JSON과 로컬 HTML 보고서를 제공한다. 앱의 수식 XML은 기존처럼 직접 참조값까지만 포함한다.

### iMac 사용 흐름 검증 (2026-12-20)

- 공개 Mac 0.6.6에서 자동 변환을 켜고 같은 시트에 붙이면 6회 모두 사본의 수식이 고정값으로 바뀌었다. 수정 후 소스 실행과 시험용 앱을 합쳐 대기 후 복사·붙여넣기 5회, 별도 대기 없는 붙여넣기 3회, 다른 시트·다른 통합문서로 복사 각 2회, 잘라내기 5회에서 수식과 앞자리 0이 유지됐다. 잘라낸 자리도 비었다. 수량 변경 7회 모두 금액이 2,400에서 6,000으로 바뀌었다.
- 잠긴 상태에서 첫 시험용 앱은 자동화 요청에 대한 응답을 기다린 뒤 선택 없음으로 표시했다. 수정한 앱은 15.79초 만에 시간 초과를 알리고 클립보드를 유지했다. 잠금 해제와 권한 허용 후 메뉴에서 마크다운 복사 4회, 일반·수식 XML 단축키, 앱 재실행 뒤 수식 XML을 확인했다. 실제 Excel 메뉴와 소프트웨어 키 입력을 사용했다. 물리 키보드 입력은 시험하지 않았다.
- Obsidian에 붙여 저장한 Markdown을 복사한 원문과 대조했다. 병합 제목 ‘상반기 매출’은 저장된 표와 화면을 직접 비교했다. 소스로 실행한 시험에서는 Obsidian을 다시 열어 주문표의 내용이 같은지도 확인했다. Excel 저장 메뉴가 비활성화되어 붙인 통합문서의 저장 후 재열기는 확인하지 못했다.
- Excel 16.118에서 수식 XML에 잘못 들어가던 주문 금액 2, 1, 3, 빈칸이 원본 2,400, 9,600, `#NAME?`, 1,200과 일치했다. 이 예제에서 오류는 주문 내역 C4의 XLOOKUP까지 이어졌다. INDEX/MATCH 예제에서는 취소 건을 제외한 주문 3건의 합계가 9,000이었다. 7개 시트 예제는 통합문서와 수식 XML 3개의 셀 11개를 대조했다. Excel에서 요율을 20%에서 30%로 바꾸자 추적한 수식 5개의 결과가 바뀌고 정산액은 7,500에서 8,150이 됐다.
- iMac(macOS 27.2.1)에서 별도 식별자로 서명한 시험용 ZIP의 SHA-256은 `7f0358e003a4ebd3a61ae95edd47bf7d654cc9d7fe753a3352c36ef6693bfb02`였다. 공개 설치본을 교체하지 않았다. 시험 파일과 임시 앱을 정리하고 클립보드 복원 또는 변경 없음 19건을 확인했다.

### Windows 실기기 비교 (2026-12-20)

- Windows 11 Pro x64(10.0.26300.10251), Excel 16.0.20625.20232에서 별도 시험 계정의 비대화형 세션을 사용했다. 공개 [Windows 0.3.6 ZIP](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.6)의 SHA-256은 `552716b59900fe85a84e7a078651bfb8de691fbc630f726271ccd170dd5d2e89`다. 변경한 소스로 만든 시험용 ZIP은 `434408c09d355386bc0d3740c30e9e5d72aca3274636489fac708c07f98f7417`이다. 같은 버전 표기를 쓰지만 실행 파일이 다르다.
- 공개판에서 Excel 복사 5회와 잘라내기 5회 모두 2.1초 또는 4.8초 뒤 복사 상태가 풀렸다. 별도 대기 후 붙여넣기 2회에서는 Excel 호출이 끝나지 않아 시험용 Excel만 종료했다. 수식 손실 여부는 확인할 수 없었다. 즉시 붙여넣기 3회와 Tabledown을 실행하지 않은 대조 시험 5회는 저장 후에도 수식이 유지됐다.
- 시험용 ZIP에서는 복사·잘라내기 상태가 10회 모두 유지됐다. 별도 붙여넣기 시험은 대기 후 5회, 즉시 3회, 다른 시트·다른 파일 각 2회, 잘라내기 5회가 통과했다. 수량을 바꾸면 2,400이 6,000이 됐다. 저장 후 새 Excel 프로세스로 17개 파일을 다시 열어 수식 51개, 코드·우편번호의 앞자리 0과 잘라낸 자리를 확인했다. Tabledown 재실행, 중복 실행 방지, HTML 표와 Markdown 상호 변환도 확인했다.
- 7개 시트의 정산표에서 iMac과 Windows의 간결·셀별 수식 XML을 섞어도 11개 셀과 영향받는 수식 5개가 일치했다. 별도 시험에서 정산 수식을 다른 시트에 복사하고 요율 셀을 잘라 옮기자 새 위치를 참조하는 수식 6개를 찾았다. 요율을 바꾼 결과 원본·사본 모두 7,500에서 8,150으로 바뀌었다. Windows의 XLOOKUP과 INDEX/MATCH 예제에서 취소 주문을 제외한 3건의 합계는 9,000이었다.
- 명시적 복사는 소스에서 창 확인 대상을 시험용 Excel로 지정하고 메뉴 동작을 호출했다. Markdown·일반 XML·두 수식 XML을 만드는 중 다른 Excel 표를 복사하면 4회 모두 새 복사본을 보호했다. 실제 Obsidian에 소프트웨어 키 입력으로 붙인 표 3개의 저장 내용과 화면을 대조하고, 재실행 후 주문표도 확인했다. Obsidian에서 Excel로 다시 복사하면 셀 안 줄바꿈이 새 행이 되는 경우가 있었다. 메모장을 거치면 4행 3열이 유지됐다.
- Session 0에서 세 전역 단축키 등록은 실패했다. 기본 창 검사에서는 보이지 않는 Excel을 거부했다. 실제 로그인 환경의 트레이 클릭·단축키, 시험용 EXE에서 메뉴로 내보내기, MSIX·Store 설치와 로그인 시 자동 실행은 확인하지 못했다.

### 자동 검사와 배포 범위 (2026-12-20)

- Mac에서 기본 실행은 365개 통과, 공개 링크 검사 1개 건너뜀이었다. `TABLEDOWN_TEST_PUBLIC_RELEASE=1`로 다시 실행해 두 언어 안내문의 공개 배포물 링크를 포함한 366개가 모두 통과했다. 전용 클립보드로 실행한 추가 검사 91개가 통과했다. Windows 테스트 165개 중 Mac에서는 133개가 통과하고 32개를 건너뛰었다.
- Windows에서는 전용 검사 165개, 공통 검사 104개, 속성 검사 28개가 통과했다. Mac·POSIX 환경이나 별도 공개 검사가 필요한 20개는 건너뛰었다. 추가로 Mac용 검사 도구를 Windows에서 실행해 보았으나 AppKit을 읽지 못해 중단됐다. Windows 빌드 워크플로 두 곳에 누락된 Markdown·수식 스킬·Excel 복사 보호 검사를 추가했다. 이 단계의 수치는 실기기에서 실행한 결과이며, 이후 GitHub Actions 결과는 위에 따로 기록했다.
- 스킬은 두 플랫폼의 논리값 표기 차이를 구분하지 않고, 실제 값이나 자료형이 다르면 충돌을 보고한다. iMac과 Windows의 XML을 합쳐 538개 셀을 확인했다. 한국어 Windows PowerShell 5.1에서 `>`로 저장할 때 한글이 깨지는 문제를 확인해 `--output`을 추가했다. 새 파일에 직접 저장한 HTML과 JSON은 PowerShell 5.1과 7.7.1에서 바이트까지 일치했다.
- 두 플랫폼에서 수식 스킬 검사 19개가 모두 통과했다. 이 수치는 위 검사에 포함된다. 설치한 스킬과 ZIP 추출본으로 예제 파일을 분석했다. 브라우저에서 셀 검색·이동, 오류 경로, 계산 중·대기 경고, 고정값과 다른 수식 비교를 확인했다. 화면 너비 320·390·768·1,280픽셀에서 보고서와 예제 목록을 확인했다.
- Mac 기록은 `outputs/formula-review-20261220.Seq5EDH7/`에, Windows 시험과 후속 확인 기록은 `outputs/windows-formula-20261220.kMU9ryEP/`의 `evidence/`, `crosschecked.json`, `evidence-sha256.json`, `mac-with-download-links.log`에 남겼다. `review/index.html`에서 실제 시험 수식과 캡처를 볼 수 있다. 시험용 앱을 종료하고 Windows 임시 폴더를 정리했다. 위 실기기 기록은 배포 전 시험용 빌드에 해당한다.

## [0.6.6] (macOS) - 2026-12-04

- Excel 수식 복사 단축키를 `Control + 쉼표(,)`로 바꿨다. DiskOUT과 함께 실행해도 선택한 범위의 수식·계산값·참조값을 XML로 복사할 수 있다.
- [GitHub 릴리스 v0.6.6](https://github.com/yooongZa/tabledown/releases/tag/v0.6.6)을 최신 macOS 배포판으로 공개했다. 태그는 빌드 소스 `53e300c`를 가리킨다. 공개 DMG·ZIP·체크섬 파일과 README의 최신 DMG 링크에서 파일을 다시 내려받아 SHA-256이 배포 전 값과 일치하는지 확인했다.
- Mac App Store에 빌드 `0.6.12`와 한국어·영어 업데이트 안내를 제출했다. 12월 4일 17시 31분(한국 시각) 기준 심사 대기(`WAITING_FOR_REVIEW`)이며, Apple이 승인하면 자동 공개된다.

### 빌드와 실기기 검증

- 소스 `53e300c`로 macOS용 DMG·ZIP과 App Store용 PKG를 만들었다. 단위 테스트 340개와 추가 검사 86개가 통과했다. Apple이 앱과 DMG를 공증했고, DMG·ZIP에서 꺼낸 앱은 서명·Gatekeeper 검사를 통과했다. PKG도 Apple의 업로드 전 유효성 검사를 통과했다. 세 패키지에 들어 있는 앱 소스 21개가 모두 일치했다.
- iMac(macOS 27.2.1)에서 배포용 ZIP의 SHA-256과 앱 서명·공증을 확인한 뒤 0.6.6을 실행했다. DiskOUT 0.6.10을 켜고 Excel 16.115.2에서 `A1:B3`을 선택한 뒤 실제 키보드로 `Control + 쉼표(,)`를 눌렀다. Tabledown이 복사한 XML에서 `B2`의 수식 `=D1+5`, 계산값 `12`, 참조 셀 `D1`의 값 `7`이 Excel과 일치했다. 검증 결과는 `outputs/releases/20261204-macos-0.6.6/imac-keyboard-xml.json`에 기록했다.

### macOS 수식 XML 복사 단축키 변경 (2026-12-02)

- Excel에서 범위를 선택한 뒤 Control을 누른 채 쉼표(`,`)를 누르면 수식 XML을 복사한다. 메뉴와 도움말에 새 조합을 표시하고, 키를 받으면 메뉴 막대 아이콘 옆에 `⌃,`가 나타난다. 이전 조합 `⌃⌘E`는 DiskOUT의 ‘모두 마운트’와 겹쳤다.
- iMac(macOS 27.2.1)에서 DiskOUT 0.6.10과 Tabledown 시험 빌드를 함께 실행했다. Excel 16.115.2에서 같은 범위에 새 단축키를 다섯 가지 방식으로 보내자 다섯 번 모두 `⌃,`가 표시됐고, 복사한 XML에 B2의 수식 `=D1+5`, 결과 12, 참조 셀 D1의 값 7이 들어 있었다. 일반 XML 단축키 두 번과 수식 복사 메뉴 한 번도 통과했다. 비교한 Control+Esc는 같은 iMac에서 일부 자동 입력에 반응하지 않았다.
- 단위 테스트 340개와 추가 검사 86개가 통과했다. 실기기 시험은 소프트웨어로 키를 보냈으며, 시험 후 클립보드를 복원했다. 결과는 `outputs/ctrl-comma-imac-20261202/both-running.json`에 기록했다.

### macOS 단축키 입력 표시 (2026-12-02)

- Tabledown이 전역 단축키를 받으면 메뉴 막대 아이콘 옆에 `⌃⌘X`(표 복사), `⌃⌘E`(수식 포함 복사), `⌃⌘T`(자동 변환 켜기·끄기) 중 누른 키를 약 1초간 표시한다. 복사가 끝나면 체크 아이콘이 나타난다.
- macOS 27.2.1에서 단위 테스트 340개와 추가 검사 86개가 통과했다. 별도 시험 프로세스에서 단축키 처리 함수를 호출해 실제 메뉴 막대에 세 키 조합과 진행 표시가 나타나고, 완료 체크가 사라진 뒤 일시정지 아이콘으로 돌아오는 것을 확인했다. 실제 키보드로 누르는 시험은 미실시했다.

- iMac(macOS 27.2.1, Excel 16.115.2)에서 수식 복사 단축키가 DiskOUT 0.6.10의 ‘모두 마운트’와 겹치는 것을 확인했다. DiskOUT 실행 중 Tabledown의 단축키 등록은 세 개 모두 성공했으나, 세 방식으로 보낸 `⌃⌘E`는 Tabledown의 입력 처리기에 한 번도 도착하지 않았다. 같은 표에서 `⌃⌘X`와 수식 복사 메뉴는 동작했다. DiskOUT 로그에는 시험 시각에 마운트 명령을 처리한 기록이 남았다.
- DiskOUT을 잠시 종료하고 같은 키 입력을 보내자, `a9e6bcb`로 빌드한 앱은 두 번 모두 아이콘 옆에 `⌃⌘E`를 표시하고 정확한 수식 XML(`B2 = D1+5`, 결과 12, 참조 셀 D1 값 7)을 복사했다. 입력 표시를 추가하기 전 앱도 한 번 통과했다. Tabledown을 종료한 상태에서 같은 키의 독점 등록은 DiskOUT 실행 중 `-9878`, 종료 후 성공, 재실행 후 다시 `-9878`이었다. 첫 비교 시도는 Excel이 앞에 오지 않아 키를 보내기 전에 중단했고, Excel을 활성화한 뒤 재시험했다. 시험은 소프트웨어로 키를 보냈으며, 종료 후 DiskOUT을 다시 실행하고 클립보드를 복원했다. 결과는 `outputs/hotkey-imac-20261202/`의 `traced.json`, `comparison.json`, `current-free.json`, `prior-free.json`에 기록했다.

### 과거 버그를 재현하는 속성 테스트 (2026-12-01)

- `f731272`까지의 Git 기록 157개, 이 변경 이력과 프로젝트 이슈 일지를 대조했다. GitHub의 닫힌 이슈는 0건이었다. 같은 버그가 여러 버전에서 수정된 경우에는 현재 지원하는 동작을 기준으로 묶었다. 속성 테스트 55개에 각각 수정 커밋과 기대 결과를 적었다. [테스트를 추가한 커밋 `370535e`](https://github.com/yooongZa/tabledown/commit/370535e92e289b3bcdd429f5edcaab2ddfc12036)

| 수정한 문제 | 바꿔 가며 검사하는 입력과 결과 | 테스트 파일 |
| --- | --- | --- |
| 표 붙여넣기, 셀 문자 손실, Word 문서와 연속 표 누락 | 셀 수·문자·줄바꿈·링크·Office 공백·표 사이 문단·CF_HTML 바이트 경계를 바꿔 셀 값과 순서를 비교한다. Chromium 형식에 다른 앱이 추가한 데이터도 확인한다. | `tests/test_conversion_properties.py` |
| XML 헤더·병합·빈칸 손실, 수식 참조 오인, 불안정한 선택 읽기 | 헤더 문자와 병합 크기, 시트 좌표, 수식과 참조 읽기 순서, 중간 오류를 바꿔 XML의 값·위치·누락 사유와 출력 한도를 확인한다. | `tests/test_excel_properties.py` |
| macOS의 새 복사 덮어쓰기, 클립보드 기록 누락, 한글 깨짐, Excel 읽기·취소 오류 | 독립 클립보드와 가짜 기록기로 형식별 기록 실패를 검사한다. AppKit이 읽은 문자열, Excel 용어 사전으로 실행한 AppleScript 결과, 취소 뒤의 추가 호출 수를 확인한다. | `tests/test_macos_properties.py` |
| Windows의 지연된 HTML 읽기, 중복 실행·도움말 창, 트레이 메뉴 오류, 동시 XML 요청 | 새 복사·일시정지·실패·재개의 순서를 바꿔 각 복사본의 재시도 횟수와 최종 기록을 비교한다. 실제 pystray 메뉴와 pywin32 예외도 검사한다. | `windows/tests/test_windows_properties.py` |
| 진단 보고서의 개인 정보 노출, 언어 변경 시 다른 설정 손실, 도움말의 옛 메뉴명 | 합성 로그와 설정 변경 순서를 생성해 내보낸 보고서·저장한 설정·언어별 메뉴명을 확인한다. | `tests/test_diagnostics_properties.py` |
| 빌드 번호, 하위 실행 파일 서명, 배포 파일 누락, 오래된 실행 파일과 패키지 검사 오류 | 임시 폴더에서 버전·빌드 실패 단계·패키지 종류를 바꾼다. 서명에 전달한 권한, 빌드 중단, 패키지 안의 코드, 제출용 파일 목록을 확인한다. 공개 다운로드 링크 검사도 별도로 실행할 수 있다. | `tests/test_packaging_properties.py` |

- macOS 27.2.1에서 공개 링크 검사를 포함한 단위 테스트 337개와 시스템 클립보드를 사용하지 않는 기존 매트릭스 86개가 통과했다. Windows 11 빌드 26300.9974에서는 Windows 포트와 공통 테스트 268개가 통과했고, macOS·POSIX 전용 검사와 선택적 공개 링크 검사 17개를 건너뛰었다.
- 임시 복제본에서 다중 표 누락, HTML 동반 표의 열 수 오판, Office 공백 줄바꿈, XML 이름 파싱 실패, 연속 읽기 조건 누락, 명시적 복사의 기록 숨김, Windows HTML 재시도 누락을 각각 되살렸다. 새 테스트가 7건 모두 잡았다.
- 실제 Excel에서 복사 직후 Obsidian이 변환 전 HTML을 먼저 읽는 시간차는 기존 미해결 항목이다. 이번 검증에서는 실제 붙여넣기, Apple 심사, 설치 패키지 서명·공증을 재시험하지 않았다. 테스트 실행 명령은 `AGENTS.md`의 테스트 지도에 있다.


- macOS·Windows가 자동 클립보드 형식 선택, Excel 수식 참조 순서와 한도 계산, XML 작성, 공통 번역 문구를 공유한다. 두 진입점과 실행 패키지 전체를 기준으로 소스가 11,662줄에서 5,748줄로 줄었다(5,914줄, 50.71%). 테스트·빌드 도구·문서는 집계에서 제외했다.
- macOS 단위 테스트 292개와 변환·클립보드 등 91개 검사, Windows 11 포트 테스트 143개와 공통 테스트 82개가 통과했다. 변환 입력 3,612건에서 변경 전후 반환값과 예외가 일치했다. 두 플랫폼의 한국어·영어 문구 250개도 일치했다. macOS 앱과 Windows 실행 파일을 각각 빌드했다.
- Excel의 용어 사전이 AppleScript 지역 변수를 통합문서 속성으로 해석하던 문제를 실기기 검사에서 찾아 수정했다. 같은 Excel 범위에서 일반 셀 값·수식·참조 셀 값을 변경 전과 대조했고, 용어 사전을 적용한 문자열 처리와 Windows의 참조 읽기·한도 오류 순서를 회귀 테스트에 추가했다.
- iMac(macOS 27.2.1)과 Windows 11(빌드 26300)에서 변경 전 커밋 `424af42`와 비교했다. iMac 앱은 변환이 끝난 뒤 Obsidian에 붙인 한글·이모지·셀 줄바꿈과 Excel에 다시 붙인 셀 값을 보존했다. 특수문자·셀 링크·연속 표와 한 칸·한 행·한 열도 확인했다. 두 플랫폼 모두 실제 Excel 범위에서 일반 XML과 참조 값을 포함한 수식 XML을 복사했다.
- Windows에서는 Excel의 CF_HTML(클립보드 HTML)을 직접 읽어 변환·기록한 뒤 Obsidian에 붙였을 때 두 버전 모두 저장한 Markdown과 화면의 셀 값이 일치했다. 실제 Excel의 Range.Copy(범위 복사) 뒤 자동 감시만 사용한 시험에서는 네 번 모두 변환 완료를 확인하지 못했다. 변경 전후의 결과가 같았다. Excel 리본 복사를 추가로 검사한 새 버전에서는 HTML을 읽는 `GetClipboardData`가 실패한 기록도 확인했다. 자동 감시 비교 결과는 `outputs/refactor-20261201/windows/runs/{20261201-192309-7ca0fff2,20261201-192621-ac127ec4}/evidence/live.json`에 있다.
- 양쪽 OS에서 Excel 복사 직후 변환을 기다리지 않고 Obsidian에 붙이면 변경 전후 모두 빈 헤더 행이 생겼다. iMac에서는 두 빌드 모두 자동으로 보낸 ⌘⌃E에 응답하지 않아 실제 메뉴를 눌러 수식 XML과 참조 값을 확인했다. 근거는 `outputs/refactor-20261201/macos/{baseline,retest}-result.json`과 `outputs/refactor-20261201/windows/runs/{20261201-192123-6f86378f,20261201-192218-763b5bda}/evidence/live.json`에 있다.

- macOS와 Windows가 일반 XML의 빈칸 채움·출처 기록, XML 출력 크기 검사, 진단 로그 작성을 공유한다. macOS에서는 선택한 수식과 참조 셀의 값을 읽는 AppleScript 핸들러를 합쳤다.
- macOS 단위 테스트 291개, Windows 11 포트 테스트 142개와 공통 변환 테스트 82개가 통과했다. 변경 전후의 AppleScript 명령, XML 출력, 진단 보고서를 18가지 조건에서 비교해 일치함을 확인했다. AppleScript 비교에서 참조 셀 읽기 경로의 주석은 제외했다.

## [0.3.6] (Windows) - 2026-12-01

- Windows에서 Excel이 클립보드에 HTML 표를 제공했다고 알린 뒤 실제 데이터를 읽는 데 실패하면, 같은 복사본을 0.1·0.2·0.4·0.8초 간격으로 최대 네 번 다시 읽는다. 새 복사본이 들어오면 그 복사본을 먼저 처리한다. 재시도를 모두 소진하면 마지막 Windows 함수명과 오류 코드를 한 번 기록한다.
- Windows 11에서 포트 테스트 148개와 공통 테스트 82개가 통과했다. 실제 Excel 범위 복사 네 건에서 자동 감시가 기록한 표를 Obsidian과 Excel에 각각 두 번 붙여 확인했다. 별도 시험에서 같은 복사본의 HTML 읽기를 두 번 실패시켰을 때 수정한 감시기가 한 번만 기록했고, Obsidian에 저장한 표와 읽기 화면의 값이 원본과 일치했다. 새 복사본 우선 처리, 재시도 소진, 쓰기 실패 시 추가 기록 방지는 단위 테스트로 확인했다. 실기기 기록은 `outputs/windows-read-retry/windows/runs/`의 `20261201-193638-ab07140a`와 `20261201-193834-867e9243`에 있다.

- [Windows 0.3.6](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.6)을 GitHub에 공개하고, 공개 파일 5개를 다시 내려받아 SHA-256이 빌드 결과와 일치하는지 확인했다. Windows 러너에서 [GitHub 배포용](https://github.com/yooongZa/tabledown/actions/runs/46632329343)과 [Microsoft Store 제출용](https://github.com/yooongZa/tabledown/actions/runs/46632328809) 패키지를 각각 실행해 검사했다. 두 빌드의 앱 소스는 태그 `21058cc`와 같고, 빌드 커밋 `5dbf85a`에는 패키지 검사 스크립트 수정이 포함됐다.
- Microsoft Store에 Windows x64 패키지 `0.3.6.0`과 한국어·영어 업데이트 안내를 제출했다. Partner Center에서 제출 10의 상태 `In certification`를 확인했다.

## [0.6.5] (macOS) · [0.3.5] (Windows) - 2026-11-28

- macOS·Windows에서 표 두 개 이상을 함께 복사할 때 첫 표만 Markdown에 남던 문제를 고쳤다. 표 사이에 글이 없어도 빈 줄로 구분해 원래 순서대로 변환한다. Excel에서 한 칸·한 행·한 열만 복사하면 원래 값을 유지한다.
- iMac(macOS 27.2.1)에서 수정한 소스로 Word 형식의 시험용 HTML을 변환했다. 붙어 있는 표와 빈 문단으로 나뉜 표를 각각 Obsidian 시험 보관함에 ⌘V로 붙여넣었다. 두 경우 모두 저장된 Markdown과 읽기 화면에서 표 두 개의 셀 값·줄바꿈·링크를 확인했다. 원본 HTML도 보존됐고 Excel 16.115.2에 붙여넣었을 때 두 표의 값이 들어갔다. macOS 단위 테스트 291개와 변환 검사 60개를 통과했다. Windows 포트 테스트는 Mac에서 113개 통과, Windows 전용 등 29개 건너뜀. 이번 Windows 실기기 붙여넣기는 미검증이다.
- GitHub에 macOS `v0.6.5`와 Windows `windows-v0.3.5`를 공개했다. 두 태그의 소스는 `8ea323c`다. 공개 파일을 다시 내려받아 SHA-256을 대조했고, 최신 DMG 고정 링크에서도 같은 파일을 확인했다.
- macOS 빌드 `0.6.11`의 앱과 DMG는 Apple 공증을 통과했다. iMac에서 공개 DMG로 연속 표, 기본 표, 특수문자 표, 셀 링크, 한 칸·한 행·한 열 등 7개 검사를 통과했다. Mac App Store는 0.6.4 심사를 취소하고 0.6.5를 제출해 `WAITING_FOR_REVIEW`를 확인했다. TestFlight 내부 그룹 22에도 같은 빌드를 배포했다.
- Windows 빌드와 Store 빌드는 Windows 러너에서 포트 테스트 142개와 공유 테스트 82개, 패키지 검사를 통과했다. Microsoft Store에 `0.3.5.0`과 한·영 업데이트 안내를 제출했고, Partner Center에서 제출 9의 인증 전처리 상태와 승인 후 자동 공개 설정을 확인했다.

## [0.6.4] - 2026-11-28 (macOS)

- Excel 표를 Markdown으로 복사할 때 셀 링크를 보존한다. Word 문서의 제목·목록·링크·표를 Obsidian에 붙여넣을 때 구조를 유지한다.
- Excel 한 칸·한 행·한 열은 자동 변환을 건너뛰고 클립보드의 원본 값을 유지한다.
- Excel에서 복사 직후 Obsidian에 붙여넣으면 빈 헤더 행이 생길 수 있다. 메뉴바에 변환 완료 체크 표시가 뜬 뒤 붙여넣으면 된다.
- GitHub에 태그 `v0.6.4`(소스 `5ed8ead`)로 macOS 빌드 0.6.10를 공개했다. Developer ID 서명·Apple 공증을 마친 DMG와 ZIP, SHA-256 목록을 공개 URL에서 다시 받아 검증했다. Latest DMG 고정 링크도 같은 파일을 제공한다.
- Mac App Store 패키지의 서명·프로비저닝·앱 모듈 17개와 Apple 업로드 검증을 통과했다. 빌드 0.6.10의 처리 상태는 VALID이며 TestFlight 내부 그룹 22에서 확인했다. 한·영 업데이트 안내를 등록하고 심사 제출을 확인했다. 제출 직후 상태는 `WAITING_FOR_REVIEW`이고 승인 후 자동 공개다. 제출 중 Apple이 요구한 연령 등급 항목에서 소셜 미디어·연령 제한 소셜 미디어·위치 공유·데이트 기능은 모두 없음으로 등록하고 기존 응답도 다시 확인했다.
- 배포 소스에서 macOS 단위 테스트 290개와 변환·설정 검사 86개를 통과했다. iMac에서 GitHub 공개 DMG를 내려받아 Excel·Obsidian으로 검사했다. 변환 완료 후 기본 표·특수문자 표·링크 표의 저장 내용과 읽기 화면이 일치했고, 한 칸·한 행·한 열은 클립보드의 원래 값을 유지했다. 기본 표를 43ms 뒤에 바로 붙인 1회는 원본 HTML에서 빈 헤더가 생겼다. Obsidian 플러그인은 사용하지 않았다.
- 근거 파일은 `outputs/releases/20261128-macos-0.6.4/`의 `public-verification.json`, `app-store-submitted.json`, `imac-public.json`, `release064-rendered.json`에 있다.

### 2026-11-28 — iMac에서 Excel 표를 복사 직후 Obsidian에 붙여넣기

- macOS 27.2.1 iMac, Excel 16.115.2, Obsidian 1.14.4의 별도 시험 보관함에서 실제 ⌘C·⌘V로 검사했다. 시험 앱은 `ed4fc67`로 빌드했고 ZIP SHA-256은 `7f918454a543c34d7ad69d8671642eae96796e0b3946c20467aa4abb416b6dcf`다.
- 앱만 사용했을 때 3×2 기본 표 5회와 13×2 특수문자 표 2회 모두 Obsidian이 원본 HTML을 먼저 받아 빈 헤더가 생겼다. 10ms 간격으로 클립보드를 확인한 계측 빌드에서도 7회 모두 재현됐다. 이때 Excel 원본 형식을 보존하기 위한 읽기에 67~164ms가 걸렸다. 두 프로세스가 별도 AppKit 클립보드를 사용한 검사에서 소유자가 아닌 프로세스의 `addTypes:owner:`는 -1을 반환했고, 비운 뒤에는 이전 항목의 데이터를 읽을 수 없었다.
- 시험 플러그인은 붙여넣기 이벤트의 Excel HTML을 같은 소스의 변환 함수에 전달했다. 기본 표는 5회 중 4회, 특수문자 표와 링크 표는 각각 2회 중 2회 저장된 Markdown이 기대값과 일치했다. 기본 표 1회는 붙여넣기 이벤트를 관찰하지 못했고 노트가 비었다. 원인은 미확인이다. 같은 빌드·시험 플러그인으로 기본 표의 즉시 붙여넣기를 별도 재시험해 5/5회를 확인했다. 첫 9회 중 저장을 확인한 8회 모두 이벤트에 `text/markdown`이 없었고, 복사 반영부터 붙여넣기 키 입력까지 10.1~46.4ms였다. 읽기 화면에서 기본·특수문자 표의 셀 값과 링크 표의 두 주소를 확인했다. 주소 자체가 글자인 링크의 괄호는 퍼센트 인코딩되어 보인다.
- 변환을 기다린 대조군 3회는 기존 Markdown을 그대로 붙였다. 한 칸·한 행·한 열은 Excel의 일반 텍스트를 넣어 값·탭·줄바꿈이 그대로 저장됐고 읽기 화면에도 표가 생기지 않았다. 설치판의 원래 동작은 이 범위를 복사한 클립보드를 보존하지만, 플러그인이 없으면 Obsidian이 원본 HTML로 표를 만든다.
- 외부 Python 프로세스를 호출하는 시험 구현에서 표 변환 호출은 93.2~135.1ms(중앙값 104.0ms)가 걸렸다. 범위는 일반 Excel 표, 기본 빈칸 채우기 설정, 데스크톱 시험 보관함이다. iMac Word의 직접 복사는 확인하지 못했다. 시험 후 플러그인을 끄고 사용자 설치판 0.6.3을 다시 실행했다. macOS 단독 앱의 배포는 보류했다.
- 로컬 근거는 `outputs/device_check/imac-20261128/`의 `baseline.json`, `fast-result.json`, `appkit-probes.txt`, `final-proof.json`, `final-rendered.json`, `basic-recheck.json`, `cleanup-final.json` 및 읽기 화면 캡처에 있다.

## [0.3.4] - 2026-11-03 (Windows)

Windows 독립 버전 0.3.4(MSIX 0.3.4.0)다. 아래 2026-11-03 항목의 공유 converter·Windows 분기 변경을 담는다. macOS는 같은 소스를 아직 배포하지 않았다(최신 0.6.3).

- 표 셀의 링크를 `[텍스트](URL)`로 유지한다. 링크가 있는 표도 Obsidian에 정상 헤더 표로 붙는다.
- Word 문서는 제목·목록·문단 링크·헤더가 있는 표로 변환한다(Windows CF_HTML fragment 판별 포함).
- Excel 한 칸·한 행·한 열은 값 그대로 둔다. 웹 문서는 Obsidian이 직접 변환하도록 `text/markdown`을 넣지 않는다(0.3.3 회귀 수정).
- Ctrl+Alt+X/E는 Excel 창이 앞에 있을 때만 Excel을 읽는다. 일시정지 중 복사한 내용은 다시 켜도 변환하지 않는다.
- XML: expat이 거부하는 전각·특수 문자 키 헤더는 값으로 남겨 앱 자신의 파서로 읽힌다. 수식 XML의 참조 누락 사유(전체 행·열, 3-D, spill, LET/LAMBDA)를 바로잡았다.
- **GitHub 공개 완료:** 태그 `windows-v0.3.4`(소스 `2dc6aab`)로 [portable ZIP·자체서명 MSIX 0.3.4.0](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.4)을 공개했다. Latest는 macOS `v0.6.3`을 유지했고 고정 DMG 링크가 `v0.6.3`으로 연결되는 것을 확인했다. 공개 파일 5개를 인증 없이 다시 받아 SHA-256과 CI 산출물과의 바이트 일치를 확인했다. README 3개의 Windows 링크를 새 태그로 바꿨다.
- **패키지 검증:** [GitHub용 CI](https://github.com/yooongZa/tabledown/actions/runs/41587505952)와 [Store용 CI](https://github.com/yooongZa/tabledown/actions/runs/41587509372)가 모두 성공했다. 각각 Windows 포트 141개·공용 82개 테스트를 통과했고, `verify_release.py` 11개 검사를 통과했다. identity는 `Tabledown.Dev`·`LIMOD.Tabledown` 0.3.4.0이고, 두 패키지의 앱 모듈 22개 해시가 같다. Store MSIX SHA-256은 `2d55595a…`다.
- **공개 파일 실기기 확인:** Windows PC(`ssh siyong`)가 GitHub에서 직접 받은 MSIX의 SHA-256 일치·서명 `Valid`를 확인하고 설치했다(Tabledown.Dev 0.3.3.2 QA → 0.3.4.0). 설치된 EXE(`d8549198…`)는 공개 ZIP 안의 EXE와 같다. 같은 13개 시나리오(위 2026-11-03 Windows 항목)를 모두 통과했다.
  - 첫 실행은 화면 보호기(`scrnsave.scr`, 해제 시 잠금 없음)가 켜져 창 전환이 거부돼 첫 단계에서 멈췄다. 화면 보호기를 끄고 다시 실행했다. 실패 기록은 보존했다.
- **Microsoft Store 심사 접수:** 기존 앱 `9NGS4C0N2Z6L`에 `LIMOD.Tabledown` 0.3.4.0(SHA-256 `2d55595a…`)을 Submission 8(`1152921505702302722`)로 제출했다. 상태는 `In certification / Pre-processing`이고 승인 후 자동 공개다. 승인과 사용자 설치는 아직 확인하지 않았다.
  - 제출 전 확인: 직전 Submission 7(0.3.3.0)이 Store에 공개된 상태였다.
  - 바꾼 것은 패키지(0.3.4.0 추가, 0.3.3.0 제거)와 한·영 "What's new" 문구뿐이다. 가격·속성·연령 등급·제출 옵션·소개·스크린샷·키워드는 그대로다.
  - 제출은 Windows PC(`ssh siyong`)의 로그인된 Chrome Partner Center에서 했다. 로그인 사용자 세션의 예약 작업으로 클릭·붙여넣기를 하고, 매 단계 화면을 캡처했다. 패키지는 Windows 파일 선택 창으로 올렸다.
  - 제출 후 만족도 설문은 응답 없이 닫았다. 작업용 Chrome 탭을 닫고, 붙여넣기에 쓴 클립보드를 원래대로 비웠다.
  - 근거: `outputs/releases/20261103-windows-store-0.3.4/`(CI 산출물, `submission-result.json`, `store-submitted.png`).

### 2026-11-03 — Windows SSH 실기기 확인과 Word 판별 수정 (`f4a40d8` QA MSIX, 미배포)

- **대상:**
  - `ssh siyong`(Windows 11 Pro build 26300)에 설치돼 있던 Tabledown.Dev 0.3.3.0(GitHub 시험용 MSIX)을 QA 빌드로 업데이트했다.
  - 1차는 `6b637f3` 소스로 만든 0.3.3.1(EXE SHA-256 `ac05426f…`)이다. 최종은 `f4a40d8` 소스로 만든 0.3.3.2(EXE SHA-256 `cd7661a9…`, 설치본과 일치, PID 17720)다.
  - 빌드는 그 PC의 Python 3.12.10·PyInstaller 6.21(`--collect-all winsdk` 포함)·makeappx로 했다. 묶인 converter·Windows 모듈 소스가 빌드한 소스와 같은 것을 확인했고, 기존 `CN=Tabledown.Dev` 시험 인증서로 서명했다.
  - 네 번째 자리(.1/.2)는 QA 빌드 구분용이다. 앱 버전(`__version__`)은 0.3.3 그대로다.
- **환경:** Excel 16.0(build 20527), Word 16.0, Obsidian 1.14.4 portable(사용자 vault와 분리된 프로필)을 썼다. 시험은 로그인 사용자 세션의 예약 작업(Interactive)으로 실행했다. 키 입력은 실제 키 이벤트(`keybd_event`)로 보냈다.
- **Windows 단위 테스트(실제 Windows, skip 0):**
  - 처음 222개 중 3개가 실패했다. Ctrl+Alt+E 연결 테스트 2종이 Excel 앞 창 확인(2-E)을 stub하지 않아서, Excel이 앞에 없으면 내보내기를 부르지 않았다.
  - macOS에서는 이 테스트들이 skip돼 드러나지 않았다. CI에서도 실패했을 것이다. 테스트만 고쳤다(`cebb07c`). 이후 222/222, Word 수정 뒤 223/223이다.
  - converter 매트릭스는 AppKit을 import해 Windows에서 실행되지 않는다(macOS 60/60).
- **발견·수정: Windows Word 문서가 Office 문서로 판별되지 않음 (`f4a40d8`, 공유 converter):**
  - Windows CF_HTML은 fragment만 넘긴다. Word는 Office 네임스페이스를 fragment 밖 `<html>`에 선언한다. 그래서 1단계의 Office Markdown(제목·목록·링크·헤더 있는 표)이 Windows에서는 동작하지 않았다.
  - 실제 결과: `QA 제목` / `l 첫` / `항목` 같은 평문이 나왔고, `text/markdown`도 넣지 않았다. 그러면 Obsidian이 HTML로 표를 다시 만들어 빈 헤더 행이 생긴다.
  - Office의 `<o:p>` 태그로도 판별하게 했다. Office 문서의 일반 텍스트는 HTML 공백 규칙대로 줄바꿈을 한 칸으로 합친다(`<pre>` 제외). Word가 긴 소스 줄을 문장 중간에서 꺾기 때문이다.
  - 이 공백 처리는 macOS Office 출력에도 적용된다. macOS는 단위 테스트(290/290, converter 60/60)로만 확인했고 실기기는 미검증이다.
  - 회귀 테스트 `test_word_cf_html_fragment_is_an_office_document`는 실제 Word CF_HTML 모양(네임스페이스가 fragment 밖)을 쓴다.
- **최종 실기기 결과(0.3.3.2): 13/13 통과.**
  - Excel 3×2(한글·이모지·셀 줄바꿈)를 Ctrl+C로 복사하면 Markdown·HTML 유지·`text/markdown`이 text와 같았다. Obsidian 일반 붙여넣기 노트가 생성 Markdown과 같았고, 헤더 행도 정상이었다.
  - 링크 표(`문서A`, 주소 자체가 글자인 링크): `[문서A](…)`와 `<…%28bar%29>`로 변환됐다. Obsidian 결과는 정상 헤더 표였다. Excel에 다시 붙이면 값과 하이퍼링크 2개가 유지됐다.
  - 한 칸(`1,234`)·한 행·한 열을 복사하면 클립보드를 건드리지 않았다(생성 marker·`text/markdown` 없음).
  - 일시정지 중 복사한 뒤 다시 켜도 변환하지 않았다. 다음 복사는 변환됐다.
  - Obsidian이 앞일 때 Ctrl+Alt+X/E를 누르면 안내만 뜨고 클립보드는 그대로였다. Excel이 앞일 때는 일반 XML(`$A$1:$B$3`)과 수식 XML(`=R2*S2`, 결과 24)이 text-only로 나왔다.
  - 전각 괄호 키 헤더 `구분（가）`가 있는 병합 표의 XML을 Python expat으로 파싱했다. 헤더는 값으로 남았다.
  - Word 문서(제목·글머리표 2개·링크·3×2 표)는 `# QA 제목`·`- 첫 항목`·`[참고 링크](…)`·헤더 있는 표가 됐다. text와 `text/markdown`이 같았고, Obsidian 노트도 같았다.
  - 화면 확인 중 관찰: 주소 자체가 글자인 링크는 Obsidian에 `…Foo_%28bar%29`처럼 인코딩된 모양으로 보인다. 링크 동작은 정상이다.
- **바로 붙여넣기(참고, 통과 수에 넣지 않음):** 3회 모두 복사→붙여넣기 간격 0.156~0.157초 시점에 이미 변환돼 있었고, 노트는 생성 Markdown과 같았다. 경쟁 구간(변환 전 붙여넣기)은 재현되지 않았다.
- **관찰 도구 오류(최초 실패 보존):**
  - 1차 13개 중 4개 실패: 그중 3개가 도구 오류, 1개가 위 Word 문제다.
    - 창 전환에 쓴 Alt 키가 Excel 리본 KeyTips를 켜서 Ctrl+V가 들어가지 않았다(Escape로 보정).
    - 예약 작업을 관리자 권한으로 돌려 Excel도 관리자 권한으로 떴다. 일반 권한으로 도는 Tabledown이 그 Excel을 찾지 못해 "실행 중인 Excel을 찾을 수 없습니다"가 떴다(일반 권한으로 재실행).
  - 2차는 12/13이었고, 남은 실패는 Word 문제였다. 이때 시험 문서의 링크 글자 지정(`TextToDisplay`)이 무시돼 문서를 고쳐 만들었다.
- **정리:**
  - 시험 통합문서·Word 문서는 저장하지 않고 닫았다. 시험 Obsidian을 종료하고 예약 작업도 지웠다.
  - 1·2차에서 남은 자동화용 Excel 프로세스 2개(`/automation`, 창 없음)를 종료했다.
  - 시작 시 클립보드에는 복원할 데이터가 없어 비워 두었다.
  - 설치본은 0.3.3.2 QA 빌드로 실행 중이다. 되돌리려면 `C:\Users\Public\Tabledown-Release-Retest-20261008\Tabledown-0.3.3.0.msix`를 `-ForceUpdateFromAnyVersion`으로 설치한다.
  - 사용자 설정의 빈칸 채우기 ON은 그대로 두었다.
- **Windows CI (`windows-build.yml`, run 41586779789, `b37b498`): 성공(1분 26초).**
  - windows-latest 러너에서 Windows 포트 테스트 141개와 공용 변환·수식 테스트 82개가 모두 통과했다. 위 PC의 223개와 같은 묶음이다.
  - MSIX·포터블 zip을 빌드하고 서명을 검증했다. `verify_release.py`는 11개 검사를 통과했다. 패키지 내용 일치, 묶인 소스, 앱 시작·중복 실행 차단, HTML→Markdown·`text/markdown`·Markdown→HTML 기록, 일반 텍스트·XML 미변경, 일시정지·재개 단축키다.
  - 이 실행은 `cebb07c`의 테스트 보정 이후다. 보정 전 소스였다면 Windows 테스트 단계에서 3개가 실패했을 것이다(PC에서 재현).
  - 알림: GitHub이 Node.js 20 기반 action(checkout·setup-python·upload-artifact v4) 지원 종료를 경고했다. 지금은 Node.js 24로 강제 실행돼 동작한다.
- **미검증:** Store 패키지(`windows-store.yml`), Notion, 사용자 원본 문서, 재로그인, macOS Word 실기기(공백 처리 변경 후).
- **근거:** gitignore된 `outputs/windows_qa_20261103/`(스크립트, `evidence/`의 1·2차·최종 JSON, 단위 로그, 빌드·설치 결과, 캡처한 Word CF_HTML, Obsidian 화면)와 Windows `C:\Users\Public\Tabledown-QA-20261103`.

### 2026-11-03 — Excel·Sheets 표의 셀 링크를 `[텍스트](URL)`로 유지 (소스, 미배포)

- **문제(실기기 확인):** 1-C 이후 링크 셀이 있는 표는 `text/markdown`을 넣지 않았다. Excel·Sheets 표처럼 header 셀이 없는 표는 Obsidian이 직접 변환하면서 빈 헤더 행을 만들고, 실제 헤더를 본문 첫 행으로 내렸다. 0.6.3처럼 링크 없이 주입하면 표는 맞지만 URL이 사라진다.
  - 실제 Excel 하이퍼링크 표로 두 손실을 모두 재현했다.
  - 셀 링크를 Markdown 링크로 넣으면 표와 링크가 모두 유지되는 것도 확인했다.
- **수정 (공유 converter, macOS·Windows 분기 미러):**
  - 자동 Markdown은 셀의 `<a href>`(http/https/mailto)를 `[텍스트](URL)`로 쓴다. 보이는 글자가 주소와 같으면 `<URL>`로 쓴다.
  - URL의 공백·`|`·`<>`·`()`는 퍼센트 인코딩해 표 행이 깨지지 않게 했다.
  - 모든 순수 표에 `text/markdown`을 넣고, 링크 예외(`html_has_links`)는 지웠다. Office 문서의 링크 셀 예외도 함께 지웠다.
  - XML 경로의 셀 텍스트와 원본 HTML·Excel 고유 데이터는 바꾸지 않았다.
  - **알아 둘 점:** 일반 텍스트로 붙이는 곳에도 링크 셀이 `[텍스트](URL)`로 보인다. 그 Markdown을 다시 Excel에 붙이면 셀에 이 문자열이 들어간다.
- **검증 (자동 테스트):** 비클립보드 매트릭스 86/86(converter 60/60), macOS 단위 290/290, Windows 포트 140건 중 111 pass + 29 skip, `compileall`, `git diff --check`를 통과했다.
  - 링크 예외를 전제로 한 테스트 3개를 새 계약에 맞게 바꿨다: `html_link_table_keeps_cell_links_and_injects`, `html_office_document_keeps_link_cells`, Windows `test_browser_markdown_is_injected_for_tables_and_markdown_text`.
- **검증 (macOS 실기기):** 이 Mac에서 소스 실행·Excel 16.114.3·Obsidian 1.15.0(분리 인스턴스)으로 확인했다. 키 입력은 쓰지 않았다.
  - 하이퍼링크 2개(`문서A`, 주소 자체가 글자인 링크)가 있는 3×3 표를 Excel 자체 복사 명령으로 복사했다. text와 `text/markdown`이 같았고 HTML은 유지됐다.
  - Obsidian 붙여넣기 결과는 정상 헤더 표에 `[문서A](…)`·`<…%28bar%29>` 링크가 들어간 형태였다.
  - 같은 통합문서에 다시 붙이면 값과 하이퍼링크 2개가 유지됐다.
  - 수정 전 비교(현재·0.6.3 방식·셀 링크안)와 Sheets 형식 합성 표 결과도 함께 보존했다.
  - 클립보드는 바이트 단위로 같게 복원했고, Excel과 시험용 Obsidian은 저장하지 않고 종료했다.
  - 근거는 gitignore된 `outputs/device_check/link-cells-20261103/`에 있다.
  - Windows 실기기는 미검증이다.

### 2026-11-03 — iMac SSH 실기기 확인 (`f297717` QA 앱)

- **대상:** `f297717`로 만든 ad-hoc QA 앱이다(`build_release.sh`, ZIP SHA-256 `2d5ad4a4…`, deep strict 서명 검증). `ssh imac`(macOS 27.2 arm64)의 `~/Tabledown-QA-20261103`에 설치해 실행했다. 사용자 설치본 0.6.3은 시험 동안 종료했다가 다시 실행했다.
- **환경:**
  - Excel 16.114.1이다. 화면에는 Microsoft 365 구독 안내 배너가 떠 있었지만 값 입력·붙여넣기는 동작했다.
  - Obsidian은 사용자 vault와 분리된 1.14.4 인스턴스를 썼고, Maccy는 실행 중이었다.
- **방법:**
  - 키 입력은 System Events key code(사용자 세션의 실제 키 이벤트)로 보냈다. 보내기 직전마다 맨 앞 앱의 PID를 확인했다.
  - Obsidian 노트 준비와 읽기는 CDP로 했고, 붙여넣기는 실제 `⌘V`였다.
- **결과 (Word 제외 전부 통과):**
  - **자동 변환:** Excel 1칸·1행·1열은 원본이 그대로 남았다. 3×2 표는 변환됐고, text와 `text/markdown`이 같았으며 HTML도 유지됐다.
  - **붙여넣기:** Obsidian에 `⌘V`한 결과가 변환된 Markdown과 같았다. Excel에 다시 붙인 값도 원본과 같았다.
  - **바로 붙여넣기:** 7/7 통과했다. 다만 SSH 경유 키 입력 지연으로 복사→붙여넣기 간격이 0.70~0.76초여서, 매번 변환이 먼저 끝났다. 경쟁 구간은 시험되지 않았다.
  - **변환 지연(8회):** Excel 복사가 반영된 뒤 변환 완료까지 최소 0.058초·중앙값 0.072초·최대 0.169초였다. 기록 중 text가 빈 순간이 8회 중 2회 관찰됐다. 기존 3-A 기록 구간이며 이번 수정 범위가 아니다.
  - **웹 문서·링크 표:** `text/markdown`이 주입되지 않았다. Obsidian이 `##` 제목·링크·목록·코드 블록·표와 셀 링크를 유지했다.
  - **단축키:**
    - 다른 앱이 앞에 있을 때 `⌘⌃X`·`⌘⌃E`는 안내만 띄웠고 클립보드는 그대로였다.
    - Excel이 앞에 있을 때 `⌘⌃X`는 XML을 기록했다. marker는 private 하나뿐이었다.
  - **Maccy:** 새 명시적 XML은 기록됐다(1건). 0.6.3 방식 대조군은 기록되지 않았다(0건).
  - **`구분ㆍ항목` 세로 키 헤더:** XML이 expat으로 파싱됐고, 행에 키 속성이 붙지 않았다.
  - **수식 XML `⌘⌃E`:**
    - `=SUM(L:L)`의 누락 사유는 `whole_row_or_column_reference` 하나뿐이었다.
    - `=LET(x,L2*2,x+L3)`은 ‘일부’ 표시가 없었다. 이 iMac Excel에서는 LET 결과가 `#NAME?`였지만 참조 분석은 정상이었다.
  - **일시정지·재개:** 일시정지 중 복사한 내용은 재개 뒤에도 TSV로 남았고, 다음 복사는 0.153초에 변환됐다.
- **Word는 시험할 수 없었다:**
  - iMac Word가 구독 미활성의 보기 전용 상태였다.
  - SSH에서 Word를 제어하려 하자 macOS 권한 창(`sshd-keygen-wrapper`가 Word 제어)이 떴다. 보안 설정이라 누르지 않았고, 정리 후에도 화면에 남아 있다.
  - 키보드로 한 Word 문서 복사는 클립보드가 바뀌지 않아 FAIL(환경 원인)로 기록했다.
  - Excel→Word 붙여넣기 검사는 처음에 PASS가 나왔지만 무효로 처리했다. Word가 편집을 받지 않았고, 이전 클립보드를 읽은 결과였기 때문이다.
  - Word 문서 → Obsidian은 이 Mac 실기기에서 확인한 결과(위 항목)로만 남는다.
- **정리:**
  - 시험 통합문서는 저장하지 않고 닫았고, 시험 전에 꺼져 있던 Excel·Word는 종료했다. 시험용 Obsidian은 종료했다.
  - QA 앱은 종료한 뒤 삭제했다. 릴리스와 bundle id가 같기 때문이다.
  - 클립보드는 바이트 단위로 같게 복원했고, 설치본 0.6.3은 다시 실행했다.
  - iMac에는 `~/Tabledown-QA-20261103`(도구 venv·스크립트·결과 JSON)이 남아 있다. 로컬 근거는 gitignore된 `outputs/device_check/imac-20261103/`에 있다.

### 2026-11-03 — Word 문서의 표를 Obsidian에 붙일 때 생기던 빈 헤더 행 수정 (소스, 미배포)

- **원인:** 1단계 1-C 이후 문서에는 `text/markdown`을 넣지 않아 Obsidian이 HTML을 직접 변환한다. Word·Outlook 표에는 header 셀(`<th>`)이 없어서, Obsidian 변환이 표마다 빈 헤더 행을 만들고 원래 헤더를 본문 첫 행으로 내렸다. 2차 실기기 확인에서 발견했다.
- **수정 (공유 converter, macOS·Windows 분기 미러):** Office HTML(`urn:schemas-microsoft-com:office` 네임스페이스)이면 `office_document_markdown`이 최소 Markdown을 만든다. 제목은 `#`, 목록은 `-`/`1.`, 문단 링크는 `[텍스트](URL)`로 쓰고, 그 옆에 정상 Markdown 표를 둔다. 이 값을 text와 `text/markdown`에 똑같이 넣는다.
  - 표 셀에 링크가 있으면 Markdown 표에서 셀 URL이 사라지므로 기존 평탄화·미주입을 유지한다.
  - Office가 아닌 문서는 바꾸지 않는다.
  - Word 기호 글머리표(`·` 등)는 `- `로 바꾸고, 원본 줄바꿈으로 나뉜 제목은 한 줄로 합친다.
  - 강조·코드 블록·중첩 목록 들여쓰기는 복잡도를 늘리지 않으려고 일부러 다루지 않았다.
- **검증 (자동 테스트):** 비클립보드 매트릭스 86/86(converter 60/60), macOS 단위 290/290, Windows 포트 140건 중 111 pass + 29 skip, `compileall`, `git diff --check`를 통과했다. 새 테스트는 `html_office_document_offers_structured_markdown`, `html_office_document_with_link_cell_left_to_destination`, Windows `test_office_document_offers_structured_markdown`이다.
- **검증 (macOS 실기기):** 환경은 소스 실행·Word 16.114.3·Obsidian 1.15.0(분리 인스턴스)이다. 키 입력 없이 Word 자체 복사(AppleScript `copy object`)와 CDP `paste` 명령으로 확인했다.
  - Word 클립보드 HTML에 Office 네임스페이스가 있었다.
  - text와 `text/markdown`이 같았다.
  - Obsidian 결과는 `# 회의 안건`·번호 목록·`[회의록 링크](…)`·**정상 헤더 행을 가진 표**였다.
  - Word 문서에서 만든 기본 목록 문단(`MsoListParagraph`)과 Windows 실기기는 확인하지 못했다.
  - 클립보드는 바이트 단위로 같게 복원했고, Word와 시험용 Obsidian은 저장하지 않고 종료했다.
  - 근거는 gitignore된 `outputs/device_check/round3/`에 있다.

### 2026-11-03 — 기능 점검 1단계: 자동 변환 범위·문서 주석·수식 사유·단축키 보호 (소스, 미배포)

- **한 칸·한 행·한 열은 자동 변환하지 않음 (macOS·Windows):** Excel에서 주문번호·금액 한 칸이나 이메일 한 열을 복사하면 `| 1,234 |` 같은 Markdown 표가 검색창·터미널·메신저에 들어갔다. 순수 표 분기는 결과가 2행 이상·2열 이상일 때만 클립보드를 바꾼다(`is_auto_table_markdown`, 빈 마지막 열 정리 후 기준). 문서·Markdown 텍스트 분기는 바꾸지 않았다.
- **`text/markdown` 주입 범위 축소 — 0.6.3/0.3.3 회귀 수정 (macOS·Windows):** Obsidian은 `text/markdown`을 HTML보다 먼저 읽는데, 모든 변환 분기에 주입하던 탓에 웹 문서의 제목·목록·링크·코드가 Tabledown 평탄화본으로 바뀌었다. 변환 결과가 `markdown` 값을 직접 갖고, 링크 없는 순수 표와 Markdown 텍스트 분기만 주입한다. 문서와 링크 셀이 있는 표는 Obsidian이 원본 HTML을 직접 변환한다. 링크 셀이 있는 Excel 표는 3-M 증상이 다시 날 수 있는 의도된 trade-off(절충)이며, 링크를 `[텍스트](URL)`로 직렬화하는 안은 escape 왕복 검증 뒤 따로 검토한다.
- **문서 변환에서 HTML 주석 제거 (공유 converter):** Word의 `StartFragment`·`[if !supportLists]1. [endif]`, Vue/Angular의 `v-if` 자리표시가 본문에 섞였다. 주석·선언·doctype·PI(처리 지시문)를 건너뛰고, Word 목록 번호 span(`mso-list:Ignore`)은 `1. `로 정리한다.
- **수식 참조 누락 사유 정리 (공유):** 전체 열 참조(`A:C`, `코드표!A:C`)의 열 문자·시트 이름이 이름 검사로 넘어가, 정의된 이름이 없어도 `defined_name_or_unsupported_syntax`가 붙었다. 3-D·전체 행/열·spill 참조를 시트 이름까지 가린 뒤 이름 검사를 한다. spill(`E2#`)은 `spill_reference`로 구분하고, LET/LAMBDA 지역 이름은 선언한 호출 안에서 정의된 이름으로 보지 않는다. 그래서 `=LET(x,A1*2,x+B1)`은 이제 완전한 참조다. 전체 열 참조의 ‘일부’ 표시 자체와 macOS 알림 빈도는 바꾸지 않았다.
- **XML 세로 키 헤더 이름 검사 (공유):** `매출액（원）`·`㈜거래처`·`구분ㆍ항목`·`Ａ사`·이모지 헤더가 태그/속성 이름이 되어, 앱 자신의 파서(expat 2.7.4)가 출력을 읽지 못했다. 이름 검사는 XML 1.0 5판 범위였고 expat은 4판 규칙이라 생긴 차이다. 이름 후보가 expat 시험 파싱도 통과해야 세로 키가 되고, 아니면 데이터 열로 내린다(spec §3-1 보완).
- **일시정지 중 복사한 내용은 재개 시 변환하지 않음 (macOS·Windows):** 켜는 순간 현재 클립보드 세대를 처리한 것으로 기록한다. 앱 시작 때와 같은 동작이다.
- **명시적 export 결과를 클립보드 기록 앱에 남김 (macOS):** XML·Markdown 메뉴 결과에서 `org.nspasteboard.AutoGeneratedType`을 빼고 `com.tabledown.generated`만 기록한다. Maccy 같은 기록 앱이 사용자가 요청한 XML을 건너뛰지 않는다. 자동 변환은 두 marker를 유지한다. Windows는 원래 private marker만 써서 변경이 없다.
- **XML·수식 단축키는 Excel이 앞에 있을 때만 읽음 (macOS·Windows):** ⌘⌃X·⌘⌃E / Ctrl+Alt+X·Ctrl+Alt+E가 다른 앱이 앞에 있어도 백그라운드 통합문서의 마지막 선택 영역을 복사했다. 앞 앱이 Excel이 아니면 Excel을 읽지 않고 클립보드도 그대로 둔 채 안내한다(macOS NSWorkspace bundle id, Windows foreground 창의 root owner 클래스 `XLMAIN`, 권한 불필요). 확인할 수 없으면 예전처럼 실행하고, 메뉴 항목은 어느 앱에서든 동작한다. README의 단축키 안내는 배포 때 갱신한다.
- **2026-11-03 검증 (자동 테스트만):** 시스템 클립보드를 쓰지 않는 매트릭스 84/84(converter 58/58 포함), macOS 단위 290/290, Windows 포트 139건 중 110 pass + 29 skip(macOS에서 tray·WinRT 전용 제외. 새 `_augment_clipboard` 주입값·재개 테스트 2건은 Windows CI에서만 실행), 변경 Python `compileall`, `git diff --check`를 통과했다. 새 회귀 테스트는 converter 매트릭스의 `html_single_cell_row_or_column_left_untouched`·`html_*_browser_markdown` 3개·`html_document_drops_*_comments` 2개·`model_to_xml_key_header_survives_own_parser`, `tests/test_formula_export.py`의 미지원 참조·LET/LAMBDA 테스트, macOS 재개·단축키·명시적 marker 테스트, Windows의 한 칸/주입 범위·단축키·foreground 판정 테스트다. 전각 헤더 테스트는 수정 전 코드에서 실패함을 확인했고, 감사 때 만든 한 칸 재현 스크립트(Mac·Windows 1×1, 1행, 1열, Sheets 1칸)도 모두 원본 유지로 바뀐 것을 확인했다. 실제 NSWorkspace에서 다른 앱이 앞일 때 `excel_is_frontmost()`가 False를 돌려줬다. 시스템 클립보드를 쓰는 `clipboard_direct`·`watcher` 그룹은 실행하지 않았다. **실기기 미검증:** Obsidian 일반 붙여넣기(웹 문서 구간·실제 Excel 표), Excel 한 칸 붙여넣기, Word 문서 복사, 실제 Excel 앞/뒤에서의 단축키, Windows Excel 대화상자의 root owner 판정, 클립보드 기록 앱 표시. 버전 번호는 올리지 않았다.
- **2026-11-03 macOS 실기기 확인 (이 Mac, 소스 실행):** 검증 대상은 커밋 `9961607`의 소스 실행(`.venv/bin/python run.py`, PID 43893)이다. 설치된 Tabledown 0.6.3은 시험 동안 종료했다가 다시 실행했다. 환경은 macOS 27.2(26B123)·Excel 16.114.3·Obsidian 1.15.0이다. Obsidian은 사용자 vault와 분리된 `--user-data-dir` 인스턴스와 시험 vault를 썼다. 방법은 다음과 같이 구분한다. Excel 복사는 Excel 자체의 AppleScript `copy range`를 썼고 `Cmd+C` 키 입력이 아니다. Obsidian 붙여넣기는 CDP로 Chromium `paste` 편집 명령을 실행했고 OS 키 입력이 아니다. 웹 문서·링크 표는 Chrome 형식의 합성 입력(`public.html`+텍스트)이다. 단축키는 CGEventPost로 실제 Carbon 단축키를 눌렀다. **결과(변환 완료를 기다리는 경로):**
  - Excel 1칸(`A-001`)·1행·1열은 marker 없이 Excel 원본 그대로 남았다.
  - 3행×2열(한글·이모지·셀 줄바꿈·`|`·`<b>`·역슬래시)은 0.05~0.4초 안에 변환됐다. text와 `text/markdown`이 같고 HTML은 유지됐으며, 같은 통합문서에 다시 붙인 값도 원본과 같았다.
  - Obsidian 붙여넣기 결과는 `text/markdown`과 같았고 빈 헤더 표가 생기지 않았다.
  - 웹 문서와 링크 표에는 `text/markdown`이 주입되지 않았다. Obsidian이 HTML을 직접 변환해 `## 주간 보고`·`[보고서 링크](…)`·목록·표·코드 블록·셀 링크를 유지했다.
  - 대조군으로 0.6.3처럼 평탄화 텍스트를 `text/markdown`에 넣으면 제목·링크·목록·코드가 사라지는 회귀를 Obsidian 1.15.0에서 재현했다.
  - 다른 앱이 앞에 있을 때 `⌘⌃X`·`⌘⌃E`를 누르면 무시 로그와 안내창이 떴고 클립보드 세대는 그대로였다.
  - Excel이 앞에 있을 때 `⌘⌃X`는 XML을 기록했다. marker는 `com.tabledown.generated`만 있고 `AutoGeneratedType`은 없었다.
  - `⌘⌃T`로 끈 뒤 복사하고 다시 켜면 TSV가 그대로 남았고, 그다음 복사부터 변환됐다.

  **관찰 도구 실패(제품 결함 아님):**
  - 내장 브라우저 창의 복사는 시스템 클립보드에 닿지 않았다(`execCommand` false).
  - System Events 키 입력으로 Chrome에서 복사하려던 시도는 키가 전달되지 않았다. Chrome의 앞 창이 사용자의 Jupyter 탭이어서 즉시 중단했고, 시험 탭만 닫았다.

  **정리:** 클립보드를 시험 전과 바이트 단위로 같게 복원했다. 시험 통합문서는 저장하지 않고 닫았고, 시험 전 실행 중이 아니던 Excel은 종료했다. 시험용 Obsidian은 종료했다.

  **미검증:** 변환 전에 바로 붙여넣는 경로, 실제 `Cmd+C`/`Cmd+V` 키보드 경로, Word 문서 복사, Maccy 기록 표시(사용자 기록 DB는 읽지 않음), Windows 전체.

  근거: gitignore된 `outputs/device_check/RESULT-20261103.json`·`excel_copy-20261103.json`과 시험 스크립트.
- **2026-11-03 macOS 실기기 2차 확인 (실제 키보드·바로 붙여넣기·Word·Maccy):** 커밋 `f4ae098`을 소스로 실행해 확인했다. 환경은 macOS 27.2·Excel/Word 16.114.3·Obsidian 1.15.0(분리 인스턴스)·Maccy 2.8.0이다. 키는 CGEventPost로 보낸 실제 HID 키 입력(`⌘A`·`⌘C`·`⌘V`·`⌘⌃X`)이고, 매번 보내기 직전에 LaunchServices에서 맨 앞 앱의 PID가 시험 앱인지 확인한 뒤에만 보냈다.
  - **실제 키보드, 변환 대기 경로:** Excel 3×2 `⌘C`는 0.03초에 변환됐고, Obsidian에 `⌘V`한 결과가 그 Markdown과 같았다. Excel 한 칸을 일반 텍스트 TextEdit에 붙이면 `A-001`, 3×2 표는 Markdown이 들어갔다.
  - **바로 붙여넣기(Excel 복사가 반영되는 것만 기다리고 변환은 기다리지 않음):**
    - Obsidian 5/5, Excel→Excel 3/3(값 동일)을 통과했다.
    - TextEdit은 2/3이다. 앱 시작 후 첫 변환이 끝나기 전인 0.428초에 붙인 1회는 Excel 원본 TSV가 들어갔다. 이는 기존 3-A 경쟁이며 이번 수정 범위가 아니다.
    - 이 Mac에서는 앱 전환에 약 0.3초가 걸려 대부분 변환이 먼저 끝났다. 따라서 경쟁 구간은 드물게만 재현됐다.
  - **Word:**
    - 문서 `⌘A`/`⌘C`에서 Word HTML의 `StartFragment` 주석이 text에 섞이지 않았다(2-D).
    - 이 Word 버전 HTML에는 `supportLists` 조건부 주석이 없어서, 목록 번호 정리 경로는 실기기로 확인하지 못했다. text 슬롯에는 목록 번호가 없다.
    - `text/markdown`은 주입되지 않았다. Obsidian이 `#` 제목·번호 목록·링크를 유지했다.
    - **새로 확인한 한계:** Word 문서 안의 표는 Obsidian 자체 변환에서 빈 헤더 행 아래에 원래 헤더가 본문으로 내려갔다. 1-C의 trade-off(절충)가 Office 문서 표에서 실제로 나타나는 것이므로 후속 과제로 둔다.
    - Excel 3×2를 빈 Word 문서에 `⌘V`하면 실제 표 1개가 생기고 셀 값·셀 안 줄바꿈이 유지됐다.
  - **Maccy(사용자 기록 DB는 시험용 고유 문자열 포함 행 수만 읽기 전용으로 셈):**
    - 새 명시적 XML(private marker만)은 기록됐다(1건). 0.6.3 방식(두 marker) 대조군은 기록되지 않았다(0건). 3-C 수정의 효과다.
    - **추가 발견(1단계 이전부터의 동작):** 자동 변환된 Excel 표 복사는 원본 TSV도 변환본도 Maccy에 남지 않았다(0건). Tabledown이 Maccy가 확인하기 전에 `AutoGeneratedType` marker를 붙여 덮어쓰기 때문으로 보인다. 후속 과제다.

  **중단과 재개:** 첫 바로 붙여넣기 시험 중 사용자 입력을 감지했다(시험 Excel 셀에 다른 입력, 클립보드에 새 내용). 그래서 자동 키 입력을 멈추고 정리했으며, 사용자가 자리를 비웠다고 확인한 뒤 재개했다. 중단 전 결과 없이 건너뛴 6회와 무효 시도는 근거 파일에 보존했다.

  **관찰 도구 보정:** NSWorkspace의 맨 앞 앱 정보가 run loop 없이는 갱신되지 않아 LaunchServices(`lsappinfo`)로 바꿨다. 직접 앱을 활성화할 수 없어서 System Events를 썼다.

  **정리:** 클립보드는 재개 시점에 만든 백업과 바이트 단위로 같게 복원했다. Word·Excel·TextEdit는 저장하지 않고 닫고 종료했고, 시험용 Obsidian도 종료했으며, 설치 앱은 다시 실행했다.

  **미검증:** Windows 전체.

  근거: gitignore된 `outputs/device_check/round2/`의 `RESULT-20261103-round2.json`·결과 JSON·시험 스크립트·중단 당시 화면.

### 2026-10-08 — GitHub 최종 배포본 실기기 재시험: iMac 빠른 붙여넣기 실패

- **이전 판정 정정:** 이전 대화의 iMac QA 0.6.2·Windows Dev 0.3.2 시험, CI/공증 검증, 새 GitHub 최종 파일의 실제 붙여넣기는 서로 다른 범위였다. 최신 긴급 수정판의 Windows Obsidian 실기기 재시험도 빠져 있었다. 준비·함수/클립보드 검사 통과를 사용자 붙여넣기 전체의 성공으로 확대하지 않는다.
- **고정 대상과 설치:** GitHub 공개 `v0.6.3` DMG와 `windows-v0.3.3` portable ZIP·MSIX(소스 `fe6b32e`)를 기기에서 직접 내려받아 공개 SHA-256과 비교했다. iMac(macOS 27.0.1/arm64)은 기존 시스템 앱 0.6.1을 보존하고 사용자 Applications에 원본 0.6.3을 설치했다(시스템 앱 교체 권한 없음). 서명·Gatekeeper·일반 실행·실행 경로를 확인했다. Windows 11 build 26200은 portable 실제 사용자 세션 시험 후 기존 `Tabledown.Dev`를 공개 MSIX 0.3.3.0으로 업데이트했다. 첨부 공개 인증서 신뢰·서명 Valid·설치 EXE/ZIP SHA-256 일치·AppsFolder 실행을 확인했다.
- **확인한 기본 경로:** 실제 Excel Ctrl/Cmd+C와 일반 붙여넣기로 3행×2열 한글·이모지·셀 줄바꿈을 Obsidian에 전달하고 저장된 Markdown·렌더링 화면을 확인했다. Excel 원본 재붙여넣기, 일반 XML 메뉴/단축키, 수식 XML, 종료/재실행도 확인했다. Windows에서는 Markdown→Excel·일시정지/재개·중복 실행도 확인했다. 대기 경로의 기록된 단계는 iMac 9/9, 설치 Windows 12/12이며 준비 단계가 포함되어 기능 개수나 전체 호환성 통과 수로 쓰지 않는다.
- **남은 실제 실패:** 변환 marker/`text/markdown`을 기다리지 않는 iMac 연속 붙여넣기는 최종 **7회 중 2회 실패**했다(기본 3×2 표 5회 중 1회, 특수문자 13×2 표 2회 중 1회). 일반 텍스트는 나중에 정상 Markdown이 됐으나 Obsidian이 먼저 받은 Excel HTML로 빈 헤더·다른 escape/문자참조 결과를 만들었다. 기본 표 실패에서는 복사 후 0.484초의 붙여넣기 직전과 0.651초의 키 입력 반환 때 Chromium 형식이 없었고 후속 관찰에는 생겼다. 코드의 0.1초 polling과 비동기 변환/기록 사이에 도착지가 원본 형식을 먼저 읽을 수 있음을 실제 화면·저장 노트·형식 시점으로 확인했다. **macOS 0.6.3의 실기기 완료 조건은 미충족**이다. Windows 설치본의 같은 기본 표 즉시 붙여넣기 5회는 통과했으며 모든 속도·입력의 보장을 뜻하지 않는다.
- **대조군·관찰 도구:** 기존 iMac 0.6.1도 같은 실제 Excel 입력에서 빈 헤더를 추가했다. 최신판 초기 시험의 선행 개행·`&amp;` 기대값, Windows 포커스/도움말 버전 가정, Obsidian 읽기 모드·저장 지연, raw GDI snapshot 오류는 시험 도구 문제로 분리하고 수정 후 재시험했다. 첫 실패와 최종 기록을 모두 보존했으며 위 2/7은 보정 후 저장 완료·실제 입력·화면까지 확인한 제품 실패다.
- **환경·근거·한계:** Excel Mac 16.113.3 / Windows 16.0.20430.20146. iMac Obsidian 런처 Info.plist는 1.12.7, 로컬 업데이트 패키지는 1.14.4이며 실행 UI의 버전 표시는 별도 확인하지 않았다. Windows는 공식 Obsidian 1.14.4를 시험 폴더·별도 profile로 실행했다. 사용자 원본 표·이번 Notion·Store 설치·재로그인은 미시험. 사용자 문서·시험 노트와 초기 iMac 클립보드를 복원하고 최신 Tabledown을 실행 상태로 남겼으며 Windows 임시 예약 작업을 제거했다. 원본 시스템 Mac 앱도 서명이 유효하다.
- **실행/기록:** `ssh imac`의 `mac_e2e3.py`·`mac_direct_timing_final.py`, Windows Interactive ScheduledTask의 `windows_msix_e2e.py`·`windows_direct_paste_verified.py`, `codesign`·`spctl`·`Add-AppxPackage`·`Get-FileHash`를 사용했다. `outputs/release_retest_20261008/REPORT.html`, `RESULT.json`, 각 JSON·화면·시험 스크립트에 근거를 보관했다. `AGENTS.md`·`CLAUDE.md`에 최종 asset/PID 고정, 실제 붙여넣기·빠른 경로·관찰 도구 오류 분리 규칙을 추가했다. 앱 코드·버전·공개 릴리스는 바꾸지 않았다.

### 2026-10-08 — README 간소화

- 한글·영문 README를 각각 389/387줄에서 90줄로, Windows 안내를 173줄에서 77줄로 줄였다. 다운로드·기본 사용법·XML 단축키·설정을 중심으로 정리하고 긴 XML 예시·구현 설명·과거 변경 이력을 기존 상세 문서로 연결했다. 개발 명령과 빈칸 채우기 세부 기준은 접기 영역에 두었다.
- 다운로드 주소·플랫폼 조건·현재 메뉴 이름·내보내기 한도·선택 밖/다른 시트 참조값의 개인정보 범위와 기존 개인정보 제목을 보존했다. 오래된 줄바꿈 제한 설명을 제거하고, 개발 지침의 README 갱신 규칙과 XML 문서의 링크 설명을 맞췄다. 앱 코드는 변경하지 않았다.
- 검증: Python으로 상대 링크/앵커 28개·Markdown fence/details 짝·다운로드/단축키/한도/개인정보 항목을 확인하고 `git diff --check`를 통과했다. 문서만 수정해 앱·실기기 테스트는 다시 실행하지 않았다. 기존 CHANGELOG 초안과 Word 문서 2개는 보존했다.

## [0.6.3] / [0.3.3] - 2026-10-08 (macOS / Windows)

- Excel 표를 Obsidian에 붙여넣으면 빈 표 아래로 데이터 행이 풀리는 문제를 수정했다. 자동 변환 시 Chromium/Electron의 `text/markdown` 형식을 함께 기록해 Obsidian이 생성된 Markdown을 직접 읽게 한다.
- 원본 HTML·Excel native 형식·다른 앱의 사용자 정의 형식을 보존한다. 일반 텍스트·XML과 기존 Markdown+HTML 복사본 처리, 클립보드 변경 감지는 유지한다.
- 검증: macOS에서 실제 Obsidian 1.13.7에 Excel 형식 HTML을 붙여넣어 수정 전 오류와 수정 후 3행×2열·한글·이모지·셀 줄바꿈을 확인했다. macOS 회귀 286개, Windows 포트 104개(27 skip), 변환·기타 매트릭스 77개 통과. 패키지 검증·배포 결과는 아래에 기록했다.

- **GitHub 공개 완료:** 수정 소스 `fe6b32e`의 macOS **0.6.3** [DMG·ZIP](https://github.com/yooongZa/tabledown/releases/tag/v0.6.3)과 Windows **0.3.3 / MSIX 0.3.3.0** [ZIP·자체서명 MSIX](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.3)을 먼저 공개했다. 두 태그의 소스 일치, 인증 없는 전체 재다운로드 SHA-256, macOS Latest와 DMG 고정 링크를 확인한 뒤 스토어 빌드·제출을 시작했다. README 3개의 Windows 다운로드 링크도 새 버전으로 갱신했다.
- **스토어 심사 접수:** App Store **0.6.3/build 0.6.9**의 처리 `VALID`, 내부 TestFlight 그룹 `22`의 `IN_BETA_TESTING`, 심사 `WAITING_FOR_REVIEW`를 확인했다. 대기 중이던 macOS 0.6.2 제출을 취소한 후 새 빌드로 제출했다. Microsoft Store **0.3.3.0**은 Submission 7(`1152921505702072550`)의 `In certification / Pre-processing`을 확인했다. 직전 Windows 0.3.2의 Store 공개도 확인했다. 두 새 버전 모두 승인 후 자동 공개이며 승인·사용자 설치는 아직 확인하지 않았다. 기존 소개·가격·시장·속성을 보존하고 한·영 변경 안내의 저장값을 확인했다.
- **배포·붙여넣기 검증:** macOS 회귀 **286개**, 매트릭스 **77개**, 실제 Windows GitHub/Store CI 각각 **211개**와 패키징한 EXE의 native clipboard `text/markdown` 검사 통과. Windows 두 패키지의 앱 모듈 **22개**가 일치했다. Apple Silicon macOS 앱·DMG 서명, 앱/DMG 공증 `Accepted`, staple·Gatekeeper, 원본 모듈 **17개** 일치, Store PKG 서명·Apple validate/upload를 확인했다. Mac의 실제 Obsidian과 Notion에서 **3행×2열·한글·이모지·셀 줄바꿈**을 확인했다. 이번 긴급 수정의 Windows PC Obsidian 실기기 붙여넣기는 재시험하지 않았다.
- **주요 실행/근거:** `python -m unittest discover -s tests -v`, 기존 매트릭스 함수, `TABLEDOWN_BUILD=0.6.9 bash scripts/build_app_store.sh`, DMG 빌드·`xcrun notarytool`·`stapler`, `xcrun altool --validate-app/--upload-package`, `gh workflow run windows-build.yml/windows-store.yml`, `python windows/tools/verify_release.py [--store]`, `gh release create/edit`, `git push origin main`. 근거는 `outputs/obsidian_hotfix_20261008/`, `outputs/releases/20261008-0.6.3/`, `20261008-windows-0.3.3/`, `20261008-windows-store-0.3.3/`에 보관했다.

### 2026-10-08 — Obsidian 붙여넣기 오류 원인·재발 방지 기록

- **증상과 원인:** Excel 표를 붙이면 빈 2열 표만 렌더링되고 `|항목|내용|` 같은 데이터 행은 그 아래 문단으로 남았다. 클립보드의 일반 텍스트에는 정상 Markdown이 있었지만, Obsidian 1.13.7은 함께 있던 Excel HTML을 우선 선택해 자체 변환했다. `<col>`과 태그 사이 CRLF·들여쓰기가 있는 입력에서 빈 헤더와 구분선 다음에 빈 줄이 생겨 본문이 표에서 분리됐다. 셀 안 줄바꿈도 이 HTML 재변환 경로를 거쳤다.
- **검증의 빈틈:** 변환 함수의 문자열, HTML 보존, 배포 파일 검증만으로는 도착지 앱이 어느 형식을 선택하고 어떻게 다시 변환하는지 확인할 수 없었다. “Markdown 에디터는 일반 텍스트를 읽는다”는 개발 지침의 단정도 바로잡았다. 앱·버전별 형식 선택과 실제 붙여넣기 결과를 별도로 확인한다.
- **최소 재현:** 아래 HTML의 태그 사이 줄바꿈을 CRLF로 만든 합성 입력과 정상 Markdown을 같은 클립보드에 넣고 Obsidian에서 일반 붙여넣기한다. 수정 전에는 빈 표와 본문이 분리됐고, 수정 후에는 헤더 포함 3행×2열과 셀 줄바꿈이 유지됐다. 사용자 원문 대신 합성 값으로 재현한다.

  ```html
  <meta charset="utf-8"><table>
   <col width=80>
   <col width=240>
   <tr>
    <td>항목</td>
    <td>내용</td>
   </tr>
   <tr>
    <td>Q.1</td>
    <td>한글 테스트 🙂</td>
   </tr>
   <tr>
    <td>A-1</td>
    <td>줄바꿈<br>둘째 &amp; 값</td>
   </tr>
  </table>
  ```

- **해결:** `fe6b32e`에서 macOS·Windows 자동 변환 기록기에 같은 Markdown의 Chromium `text/markdown` 형식을 보강했다. Obsidian이 이 형식을 우선 읽도록 하고 원본 HTML·복원 가능한 Excel native 형식은 보존했다. `tablemark/web_clipboard.py`의 공용 직렬화기를 두 플랫폼이 함께 쓰며, macOS 0.6.3·Windows 0.3.3에 배포했다. 손상되거나 한도를 넘는 사용자 정의 데이터는 원본을 보존하고 보강을 생략할 수 있다. 기존 노트는 자동 복구되지 않으므로 업데이트 후 Excel에서 다시 복사해 붙여넣는다.
- **재발 방지:** `AGENTS.md`와 `CLAUDE.md`의 불변식 0·3·3-M에 형식 선택, 두 플랫폼의 호출 경로, UTF-16 길이·4바이트 정렬, 다른 MIME 보존, 새 복사 보호, XML 적용 제외를 기록했다. 해당 경로 수정 시 공용 직렬화·macOS 실제 기록기·Windows 패키지 검사와 도착지 앱 붙여넣기를 함께 확인한다. HTML 제거·공백 정리·재생성으로 이 문제를 우회하지 않는다.
- **검증 범위:** 긴급 수정 당시 Mac Obsidian·Notion의 실제 붙여넣기와 Windows CI의 패키징 EXE 검증을 통과했다. Windows PC Obsidian 실기기 재시험은 미실시다. 이번 기록 작업에서는 앱 코드·버전을 유지하고 `.venv/bin/python -m unittest tests.test_markdown_roundtrip tests.test_markdown_html_encoding_macos -v`의 **28/28** 통과, 두 지침의 수정 구간 일치, 문서/코드 대응, `git diff --check`를 확인했다. 실제 앱 붙여넣기·Windows CI·배포를 다시 실행하지 않았다.

## [0.6.2] / [0.3.2] - 2026-10-08 (macOS / Windows)

- **GitHub 공개 완료:** macOS **0.6.2 / build 0.6.8**의 [DMG·ZIP](https://github.com/yooongZa/tabledown/releases/tag/v0.6.2)과 Windows **0.3.2 / MSIX 0.3.2.0**의 [portable ZIP·자체서명 MSIX](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.2)을 공개했다. 태그 `v0.6.2`·`windows-v0.3.2`는 검증 후보 `4533696`을 가리킨다. 두 플랫폼 공개 파일의 인증 없는 재다운로드 크기·SHA-256, macOS Latest `v0.6.2`와 고정 DMG 링크를 확인했다.
- **스토어 심사 접수:** App Store 0.6.2/build 0.6.8의 처리 `VALID`, 내부 TestFlight 그룹 `22`의 `IN_BETA_TESTING`, 심사 `WAITING_FOR_REVIEW`를 확인했다. Microsoft Store 기존 앱 `9NGS4C0N2Z6L`에 `LIMOD.Tabledown` 패키지 0.3.2.0을 Submission 6(`1152921505702071549`)으로 제출했고 `In certification / Pre-processing`을 확인했다. 모두 승인 후 자동 공개이며 새 스토어 버전의 사용자 공개는 아직 확인되지 않았다. 기존 앱 소개·가격·시장·속성은 보존하고 한·영 변경 안내 저장값을 재확인했다. 이전 macOS 0.6.1·Windows 0.2.8.0의 스토어 공개 완료도 확인했다.
- **배포 검증:** macOS 후보 **463 pass + 27 Windows 전용 skip**(단위 282, Windows 포트 104+27, 변환/설정 매트릭스 77). Apple 앱·설치자·DMG 서명, 앱/DMG 공증 `Accepted`, staple·Gatekeeper, ZIP 추출본·DMG 내부 앱의 소스 16개 일치, Apple validate/upload를 확인했다. Mac 파일은 **Apple Silicon 전용**이다. Windows GitHub/Store CI 각각 **208/208**, 실제 EXE 자동 변환·단축키·중복 실행·WinRT, x64·identity·서명/unsigned 계약·ZIP/MSIX payload·모듈 21개 검증을 통과했다. Store 재빌드 소스 `9933e5b`는 테스트 리소스 격리만 다르고 앱 21개 모듈 해시는 GitHub 패키지와 같다.
- **실기기 근거와 한계:** 아래 0.6.2 QA/0.3.2 Dev 기록의 실제 Windows 30개·iMac 31개 시나리오와 동일한 앱 소스를 배포했다(준비·성능 포함). 최종 배포 파일은 CI/공증 파이프라인에서 별도로 생성했으며, 그 파일 자체로 실제 Excel 시험·Store 설치를 다시 수행했다고 주장하지 않는다. 부분 병합 거부의 실제 오류 재현과 iMac 큰 표 대기(10,000셀 약 39~41초)는 남는다.
- **주요 실행:** `TABLEDOWN_BUILD=0.6.8 bash scripts/build_app_store.sh`, `TABLEDOWN_BUILD=0.6.8 NOTARY_PROFILE=tabledown-notary bash scripts/build_dmg.sh`, `xcrun altool --validate-app/--upload-package`, `gh workflow run windows-build.yml/windows-store.yml --ref main`, `python windows/tools/verify_release.py [--store]`, `gh release create/edit`, 태그·main push. 근거: `outputs/releases/20261008-0.6.2/`, `20261008-windows-0.3.2/`, `20261008-windows-store-0.3.2/`.

### 2026-10-08 — Windows 릴리스 테스트의 트레이 리소스 격리

- Store CI의 메뉴 단위 테스트에서 실행하지 않은 pystray Icon이 Win32 class를 남겨 `WinError 1410`이 간헐적으로 발생했다. 메뉴/행동 테스트에서는 native Icon만 대역으로 만들고 실제 Menu와 앱 로직을 유지했다. 제품 코드에는 변경이 없으며 패키지 실행 검증은 실제 트레이를 계속 사용한다.
- 첫 GitHub용 CI는 208개 테스트·패키지 검증을 통과했다. Store용 CI는 이 테스트 격리를 반영해 재실행하며 결과를 릴리스 기록에 남긴다.

### 2026-10-08 — macOS 0.6.2 / Windows 0.3.2 릴리스 준비

- 실기기 검증 소스를 macOS **0.6.2 / build 0.6.8**, Windows **0.3.2 / MSIX 0.3.2.0**으로 패키징한다. 공개 파일·서명·스토어 제출 결과는 완료 후 아래에 기록한다.
- 설치 안내와 영문 기능 설명에서 제거한 Markdown 메뉴를 정리하고 ‘그룹·분류 빈칸 채우기’의 실제 적용 범위, Windows 일반 XML의 현재 선택 읽기와 새 버전 다운로드 경로를 반영했다. 앱 코드·설정 기본값·원본값 보존 동작은 실기기 검증 소스와 같다.
- 사전 확인: Apple 서버의 최신 build 0.6.7, macOS 0.6.1 `READY_FOR_SALE`; Microsoft Store Submission 5 공개 완료. `git diff --check`와 릴리스 후보 테스트·패키지 검증을 이어 실행한다.

### 2026-10-08 — 복사 메뉴 정리·Windows 개발판 수정 및 양쪽 실기기 검증

- **메뉴·설명:** macOS의 명시적 ‘마크다운 복사’ 메뉴를 제거하고 Windows에도 해당 메뉴가 없는 것을 확인했다. 자동 Excel/Sheets ↔ Markdown은 유지한다. 두 플랫폼의 설정 이름을 **‘그룹·분류 빈칸 채우기’**로 바꾸고 한·영 도움말·macOS tooltip에 자동 Markdown의 열 그룹 제목/왼쪽 분류 열, 일반 XML의 왼쪽 분류 열, 본문 열의 추정 기준과 적용 제외 범위를 설명했다. 기존 `fill_blanks` 키·기본 OFF·원본 Excel/HTML·수식 XML을 보존했다.
- **Windows 일반 XML:** `excel_table.py`에서 현재 Excel 선택의 표시값·빈칸·병합을 COM으로 읽고 두 번 연속 같은 snapshot만 공유 v2 XML model/serializer로 변환한다. Ctrl+Alt+X·일반 XML 메뉴를 추가했다. 기존 clipboard를 입력으로 쓰지 않으며, 세 XML 명령이 실행 lock·설정 snapshot·generation 검증·text-only writer를 공유한다. 10,000셀·5,000,000자·XML 10MB 상한, 표시 overflow·부분 병합 거부, 새 복사 보호를 적용했다. macOS 전용 framework import는 플랫폼 조건 안으로 한정했다.
- **개발판 설치:** 이전 Windows 설치 0.3.0에 빠졌던 현재 소스의 문자/줄바꿈 왕복·수식 참조/값 타입/계산 상태·안정 읽기·새 복사 보호를 포함해 새 개발판을 만들었다. 최초 후보 0.3.1 기능 시험 후 본문 빈칸 설명을 명확히 한 **Tabledown.Dev 0.3.2.0**을 최종 설치했다. 변환 코드 일치를 확인하고 마지막 메뉴/도움말/빈칸 설정/두 XML을 재시험했다. iMac은 **macOS 0.6.2 QA** 앱을 갱신했다. 공개 릴리스·Store 제출은 하지 않았다.
- **자동 검증:** 로컬 Mac·iMac 단위 각 **282/282**, 실제 Windows PC **208/208**(새 일반 XML 테스트 15개 포함), converter/i18n **62/62**. Windows CI 테스트와 번들 소스 검사 대상에 새 경로를 포함했다. 주요 명령은 `python -m unittest discover -s tests -v`, Windows `python windows_unit.py`, `run_converter_tests()/run_i18n_tests()`다.
- **실기기:** SSH 사용자 데스크톱의 설치 EXE·iMac QA 앱으로 최종 시나리오 Windows **30개**, iMac **31개**를 통과했다(준비·성능 포함, 마지막 문구 빌드의 추가 smoke 검증은 별도 기록). 실제 Excel ↔ Markdown 문자/줄바꿈·네이티브 병합 재붙여넣기·표시 서식·일반 XML 현재 선택·수식 타입/참조·빈칸 OFF/ON·새 복사 취소/재시도·10,000셀 경계와 초과 거부를 확인했다. 잘못된 관찰 도구 가정은 보정 후 재시험했으며 초기 실패 기록을 보존했다.
- **성능:** 동일 참조를 공유하는 88/808/4,008셀(10/100/500수식)을 각 3회 실제 단축키→clipboard로 측정했다. Windows 중앙값 **0.30/1.37/6.13초**, iMac **2.38/3.51/17.52초**이며 숫자 표현을 정규화한 선택값·A1/R1C1 수식이 일치했다. 같은 4,008셀 일반 XML은 **7.85/9.93초**다. CPU·Excel·Python·COM/Apple Events와 입력 전달 비용을 포함한다. XML 전체·계산 상태·기본 수식 메뉴 형식까지 동일하다는 뜻은 아니다.
- **한계·복원:** Windows Excel이 부분 병합 선택을 전체 병합 범위로 확장해, 실제 부분 병합 거부는 미재현(단위 검증 통과)이다. 선택이 바뀐 뒤 두 snapshot이 같아지면 안정된 새 선택을 내보내는 기존 bounded retry 동작도 확인했다. iMac의 별도 500개 다른 참조 표는 40.04초, 10,000셀 일반/수식 XML은 38.88/40.51초로 큰 표의 대기가 남는다. 시험 문서·클립보드·설정·Flow를 복원하고 Windows 임시 작업을 제거했다. Windows 번들 21개 모듈/설치 EXE 해시, iMac 16개 소스/재실행 후 서명을 확인했다. 근거: `outputs/cross_platform_fix_20261008/REPORT.html`·`FINAL-RESULT.json`.

### 2026-10-08 — 설치 개발판 0.3.0 실제 Excel 재검증

- **검증 대상 정정:** 사용자가 지정한 개발판을 확인하기 위해 실제 실행 중인 `Tabledown.Dev 0.3.0.0`을 그대로 시험했다. 앞선 공개판 0.2.8/현재 소스의 통과·속도 결과는 이 개발판에 적용되지 않는다. 실행 파일 SHA-256은 `b4f3e631139666e0862708b8bbe8db5fb2138a0b45438043d9d4a332611d0557`; 현재 소스 reader를 대신 호출하지 않고 개발판 Ctrl+Alt+E/X·출력·로그와 실제 Excel Copy/Paste를 확인했다.
- **결과:** 준비 1개 통과, 기능 시나리오 **17개 중 11 통과·6 동등성 기준 미충족**. 원본 Excel 16셀 재붙여넣기·가로/세로 병합·44셀/9수식 기본 export·10,000셀 허용·초과/비연속/수식 없음 거부·후속 export는 통과했다. 미충족은 Excel→Markdown 문자/줄바꿈 보존, Markdown→Excel 줄바꿈 복원, 수식 값 타입, 참조값/일부 표시, 새 복사 취소, 일반 XML의 직접 선택 입력이다. 이는 기능 차이를 포함한 시나리오 수이며 독립 결함 6건이라는 뜻은 아니다.
- **새 복사본 덮어쓰기 재현:** 500수식 내보내기 시작 0.2초 뒤 새 text를 복사하자 개발판이 취소 없이 XML로 교체하고 성공을 기록했다. 두 번 재현했다. 실제 Markdown 왕복에서는 줄바꿈이 두 배로 늘거나 literal `<br>` 문자열로 붙었다. 수식 XML에는 참조범위·값 타입·계산 상태가 없고 일반 XML은 선택 영역 대신 clipboard 표를 읽는 기존 계약임을 실행과 번들 코드에서 확인했다.
- **속도:** 실제 개발판 단축키→XML 기록은 10/100/500수식(88/808/4,008셀) 각 3회 중앙값 **0.125/0.670/3.156초**, 자동 변환 100/1,000/4,008/10,000셀 각 5회는 **113/141/265/488ms**. 기본 값·A1/R1C1은 숫자 표기를 정규화하면 세 크기 모두 일치했다. 참조 보강·안정 snapshot 2회 비교가 없는 개발판과 현재 Mac reader의 시간을 같은 기능의 속도로 비교하지 않는다.
- **실행/정리:** SSH 사용자 세션의 `dev_excel_suite.py`·`dev_focused_suite.py`, 번들 코드 읽기, 실제 XML·기본 값/수식 모델 대조. 숫자 `120.0`/`120` 및 대화상자 처리의 검사 도구 오류는 별도 기록하고 보정 후 확인했다. 시험 문서 닫기·사용자 통합문서 수·클립보드·설정 복원, 기존 개발판 프로세스 유지·임시 예약 작업 제거를 확인했다. 제품/설치 변경 없음. 근거는 기존 `outputs/windows_parity_20261008/REPORT.html`·`FINAL-RESULT.json`과 `DEV-FINAL-RESULT.json`.

### 2026-10-08 — Windows 실기기와 macOS 비교 검증

- **Windows 실기기:** SSH로 Windows 11/i5-12400F/16GB PC를 점검했다. 현재 소스 67개 해시를 확인하고 Windows 포트 116/116·공용 77/77, macOS 단위 282/282·converter 매트릭스 51/51을 통과했다. 17가지 입력의 빈칸 채움 OFF/ON **34개 결정 결과**와 14종 벤치마크의 입력·출력 SHA-256이 두 플랫폼에서 일치했다.
- **공개 Windows 0.2.8 EXE:** 배포 ZIP과 실행 파일 해시 일치, 실제 사용자 데스크톱에서 **12/12 시나리오**(32회 연속 복사 포함)를 통과했다. 한글/이모지/literal 20종·Office 공백/줄바꿈·Excel 형식 CF_HTML 모사·문서 본문·원본 HTML/native 형식 유지·RTF 제거·중복 실행·단축키 일시정지/재개·재시작/설정 보존을 확인했다. 100/1,000/4,008/10,000셀 자동 변환 중앙값은 **106/155/308/761ms**다. 초기 관찰 도구의 NULL 소유 창/메시지 처리 오류 및 실험용 Python 충돌은 제품 결함으로 집계하지 않았고, 별도 메시지 루프와 유효 소유 창을 갖춘 관찰 프로세스로 최종 재시험했다.
- **설치 개발판 차이:** PC의 `Tabledown.Dev 0.3.0.0`(앱 0.3.0)은 현재 소스와 다른 빌드다. 같은 관찰 조건의 재시험에서 Office 공백·줄바꿈 손상과 역슬래시/문자참조/literal `<br>` 손상 **2건**을 재현했다(본문 보존 1건 통과). 공개판 0.2.8은 해당 입력을 통과했다. 현재 Windows 공개판에는 macOS의 Excel 직접 선택 Markdown/일반 XML 메뉴가 없고, 수식 XML과 AI 간결 XML도 별도 메뉴다. 설치 패키지·제품 코드는 변경하지 않았다.
- **초기 속도 측정과 당시 제한:** Python 3.12.10/3.12.9·BeautifulSoup 4.14.3에서 동일 입력을 9회씩 측정했다. Windows i5와 Mac M4 Max 비교에서 순수 변환은 약 1.7~2.3배 차이이며 하드웨어 영향을 포함한다(1만 셀 HTML→Markdown **279ms/160ms**). 초기 Windows Excel 시험은 라이선스 만료로 문서 생성/선택이 차단됐다. 이후 활성화 후 해당 시험을 완료했으며 결과는 아래에 기록했다. 별도 iMac M1에서는 같은 참조 2개를 반복하는 4,008셀·500수식 안정 읽기를 3회 측정해 중앙값 **17.45초**를 확인했으며 Windows 값이 없어 플랫폼 비교에는 사용하지 않았다. 최종 클립보드 복원·기존 앱 재실행·설정 보존과 iMac 임시 문서/Excel 정리를 확인했다.
- **Excel 활성화 후 추가 검증:** Windows Excel 16.0/build 20430에서 공개판 0.2.8의 실제 Excel↔Markdown 왕복(한글·이모지·문자참조·literal `<br>`·역슬래시·셀 줄바꿈/빈 줄·공백 16셀 전수 비교), 가로/세로 병합 재붙여넣기, 수식 9개의 값 타입·같은/다른 시트 참조·INDIRECT/범위 한도 일부 표시를 확인했다. 10,000셀 허용·10,001셀/비연속 선택/수식 없음 거부, 실제 Ctrl+Alt+E text-only XML, 읽는 중 새 복사 보존·취소·재시도까지 **기능 시나리오 10/10, 준비 포함 13/13**을 통과했다.
- **실제 수식 읽기 비교:** 같은 참조 두 개를 공유하는 10/100/500수식(88/808/4,008셀)을 각 3회 측정해 Windows i5 중앙값 **0.253/1.338/6.032초**, iMac M1 **2.075/3.131/17.447초**를 확인했다. 플랫폼별 계산 모드·상태를 제외한 값·수식·참조 모델 SHA-256이 세 크기 모두 일치했다. 이번 수식 읽기는 Windows가 빠르며, CPU·Excel/Python 버전과 COM/Apple Events 경로 차이를 포함한 결과다. 위 순수 변환 비교의 Mac M4 Max와 구분한다.
- **추가 시험 정리/한계:** 초기 관찰 도구의 재사용 COM 연결이 끊겨 후속 7개와 정리가 실패했다. 앱과 같은 별도 reader 스레드·새 관찰 연결로 재시험했고 시험 문서 닫기·통합문서 수/선택·설정 보존·기존 설치 앱 재실행·임시 예약 작업 제거를 확인했다. 시험 클립보드는 비웠으나 최초 검사 전 클립보드의 정확한 복원은 검증하지 못했다. 제품/설치 변경은 없다. 주요 실행은 SSH 사용자 세션의 `activated_suite.py`; `activated-result.json`·`activated-initial-result.json`·Windows 모델 3개와 iMac 모델 해시를 기존 `REPORT.html`·`FINAL-RESULT.json`에 통합했다.
- **주요 실행/근거:** `.venv/bin/python -m unittest discover -s tests -v`, converter 매트릭스, Windows `C:\py312\python.exe …\run_qa.py unit/bench`, SSH로 생성한 임시 사용자 데스크톱 작업의 `portable_retest_final.py`·`installed_retest_final.py`. `outputs/windows_parity_20261008/REPORT.html`·`FINAL-RESULT.json`에 버전별 결과, 원시 시간, 제외한 검사 도구 실패와 남은 범위를 기록했다.

## [0.2.8] - 2026-10-07 (Windows)

- **Microsoft Store 0.2.8.0 업데이트 심사 접수 완료:** 기존 출시 앱 [`9NGS4C0N2Z6L`](https://apps.microsoft.com/detail/9NGS4C0N2Z6L)의 공개 0.2.7.0을 잇는 Submission 5(`1152921505702064353`)를 제출했다. 2026-10-07 확인 상태는 **In certification / Pre-processing**, 승인 후 자동 공개다. 새 0.2.8.0의 사용자 공개는 아직 확인되지 않았다. Partner Center 패키지 Validated, 한·영 변경 안내 저장 원문 일치, 기존 소개·가격·시장·속성 보존을 확인했다.
- **Store 제출용 검증:** `LIMOD.Tabledown` identity의 unsigned MSIX를 Windows에서 새로 빌드했다. [Store CI](https://github.com/yooongZa/tabledown/actions/runs/37618532993)의 테스트 **193/193**, EXE 자동 변환·단축키·중복 실행·WinRT, x64·MSIX/ZIP 내용·17개 원본 모듈 일치 검사 모두 통과했다. 17개 앱 모듈은 GitHub Windows 0.2.8과 동일하다. MSIX SHA-256 `fa886a644e34b9e798ae30de76a30766015c5fb6f0b240f675a7d52a5458dfcb`. 주요 명령: `gh workflow run windows-store.yml --ref main`, `python windows/tools/verify_release.py --store`; 실제 Excel PC·Store 설치·재로그인 시험은 미실시다. 근거 `outputs/releases/20261007-windows-store-0.2.8/`.

- **2026-10-07 Microsoft Store 업데이트 준비:** Partner Center에서 기존 앱 `9NGS4C0N2Z6L`의 공개 패키지 **0.2.7.0**과 `LIMOD.Tabledown` identity를 확인했다. 기존 Microsoft Store 출시는 완료된 상태였으며, 앞선 GitHub 0.2.8 공개와 Store 업데이트 제출은 별개다. 기존 앱을 업데이트하는 unsigned MSIX 전용 CI와 identity 설정을 추가하고 기존 패키지·EXE 검사기를 Store 모드로 재사용한다. 앱 기능·기존 자체서명 CI는 보존한다. 로컬 Python AST/JSON 검증과 첫 Windows CI의 193개 테스트·Store identity·EXE 검사는 통과했다. 마지막 산출물 기록에서 불필요한 개발용 인증서를 요구한 검사기 오류를 수정하고 전체 CI를 다시 실행한다. Partner Center 결과는 별도로 기록한다.

- Windows x64 **0.2.8**를 태그 `windows-v0.2.8`(소스 `f3a2b67`)로 GitHub에 공개했다. portable ZIP, 자체 서명 sideload MSIX **0.2.8.0**, 공개 인증서, 설치 안내, SHA-256 목록을 제공한다. 개인키는 배포하지 않았으며 Microsoft Store 제출은 하지 않았다. macOS Latest `v0.6.1`과 DMG 고정 링크를 유지했다.
- 공유 converter의 특수문자·Office 공백/줄바꿈 왕복 수정과 현재 Windows 수식 XML·AI용 간결 XML, 설정·단축키 기능을 포함한다. macOS의 직접 Markdown/일반 XML 메뉴와 수식 reader 속도 개선을 Windows에도 적용했다고 주장하지 않는다.
- Windows 실행기에서 **포트 116/116 + 공용 77/77 = 193/193**, 실제 배포 EXE의 시작·WinRT 로드·HTML↔Markdown·한글/이모지/파이프/연속 줄바꿈·원본 HTML 보존·일반 text/XML 무변환·Ctrl+Alt+T 일시정지/재개·중복 실행 방지를 확인했다. 소스 17개 bytecode 일치, x64 PE, MSIX manifest/서명, ZIP과 MSIX의 716개 파일 동일성, 공개 파일 5개의 인증 없는 재다운로드 크기·SHA-256도 통과했다. 첫 검사 도구의 미사용 모듈 요구 실패는 보정 후 재실행했고 제품 변경은 없었다.
- 검증은 GitHub Windows 실행기에서 수행했다. Excel 설치 PC에서의 실제 붙여넣기·MSIX 설치·실제 로그인 시작은 미검증이다. portable EXE는 상용 코드 서명이 없고 MSIX 인증서는 자체 서명이며 설치 시 공개 인증서 신뢰가 필요하다.
- 주요 명령: `gh workflow run windows-build.yml --ref main`, Windows `python -m unittest test_windows_port -v` 및 공용 3모듈, `pwsh -File windows/build_msix.ps1 -SelfSign`, `python windows/tools/verify_release.py`, `signtool verify /pa /v`, `git push origin main`, `git push origin windows-v0.2.8`, `gh release create/edit --latest=false`. [Windows CI](https://github.com/yooongZa/tabledown/actions/runs/37614087458), 근거 `outputs/releases/20261007-windows-0.2.8/`.

- **Windows 패키지 검사 보정:** 첫 Windows CI에서 포트 116/116·공용 77/77·빌드·MSIX 서명 검증은 통과했으나, 검사 도구가 Windows에서 import하지 않는 일반 XML `table_xml` 모듈을 필수로 요구해 실패했다. 해당 macOS 전용 모듈만 원본 일치 검사 대상에서 제외하고 실제 Windows 모듈 검사를 유지한다. 제품 기능 변경은 없으며 전체 CI를 재실행한다.

- **2026-10-07 Windows 0.2.8 배포 준비:** Windows 독립 버전을 올리고 공유 Markdown 문자·Office 줄바꿈 수정과 현재 수식 XML 구현을 패키징한다. PyInstaller·아이콘·MSIX 에셋·버전 읽기 실패를 즉시 전파해 이전 실행 파일을 재포장하는 경로를 차단했다. Windows CI에 공용 변환/수식 테스트, EXE의 원본 bytecode(바이트코드)·동적 COM/WinRT 의존성·MSIX/ZIP payload(내용) 일치, 실제 EXE 시작·클립보드 변환·단축키 일시정지/재개·중복 실행, MSIX 서명 및 SHA-256 검증을 추가했다. macOS에서 공용 77/77, Windows 포트 89 pass + 27 skip과 Python AST를 통과했다. Windows 실행기 결과·공개 배포 여부는 완료 후 별도로 기록한다. Microsoft Store identity는 미설정이며 MSIX는 공개 인증서를 동봉한 자체 서명 설치 시험용이다.

## [0.6.1] - 2026-10-07 (macOS)

macOS 0.6.1/build 0.6.7. 검증한 소스 `5488380`에 태그 `v0.6.1`을 연결했다. GitHub Latest의 DMG·ZIP을 공개하고 인증 없는 재다운로드 SHA-256·크기와 고정 DMG 링크를 확인했다. App Store 업로드·처리 VALID, 내부 그룹 `22`의 IN_BETA_TESTING, 한·영 변경 안내 저장, 심사 제출을 확인했다. 2026-10-07 확인 시 App Store 상태는 `WAITING_FOR_REVIEW`이며 승인 후 자동 공개다. 기존 앱 소개를 보존했다.

- 배포 후보: Python 3.13.2, macOS 단위 282/282·기본 매트릭스 77/77·macOS에서 Windows 포트 89 pass + 27 skip. 앱/설치자/DMG 서명, 앱·DMG Apple 공증, stapler·Gatekeeper, ZIP 재추출본·DMG 내부 앱과 소스 16개 일치 및 Apple validate/upload를 검증했다. DMG 서명 누락과 검증 실패 무시도 빌드 스크립트에서 수정했다.
- 실제 사용: iMac 58 pass·0 fail·부분 병합 거부 1 unexercised. 특수문자·셀 줄바꿈·공백 왕복과 세 복사 메뉴를 확인했으며 4,008셀·500수식은 약 92→42초, 출력 XML은 동일하다. Word 구독 차단, 실제 재로그인·Sheets 계정·VoiceOver·절전 복귀·Windows 실기기는 미검증이다. Windows 버전과 설치 파일은 이번에 배포하지 않았다.
- 주요 실행: `TABLEDOWN_BUILD=0.6.7 bash scripts/build_app_store.sh`, `TABLEDOWN_BUILD=0.6.7 NOTARY_PROFILE=tabledown-notary bash scripts/build_dmg.sh`, 후보 단위/매트릭스, `xcrun altool --validate-app/--upload-package`, `git push origin main`, `git push origin v0.6.1`, `gh release create/edit`. 상세 근거: `outputs/releases/20261007-0.6.1/`.

- **2026-10-07 macOS 0.6.1/build 0.6.7 릴리즈 준비:** iMac 재시험 수정과 원격 TestFlight 이력을 병합했다. 제품 소스는 재시험 커밋 `e9afd21`과 동일하며, 이전 공개본과 같은 Python 3.13.2 환경에서 별도 후보를 만든다. `scripts/build_dmg.sh`에 DMG 자체 Developer ID 서명·검증과 stapler 검증을 추가하고 Gatekeeper 실패 무시를 제거했다. 검증은 `bash -n` 및 실제 서명·공증된 DMG/ZIP과 App Store 패키지 확인으로 수행하며 최종 배포 상태는 완료 후 기록한다.

- **2026-10-07 iMac 추가 재시험·공통 converter 수정 (macOS QA 반영):** 실제 Excel 자동 복사에서 `mso-spacerun:yes` 공백 구간 안의 HTML 정리용 줄바꿈이 셀 줄바꿈으로 바뀌어 `앞 공백`이 `앞↵공백`으로 손상되는 결함을 추가 확인했다. `tablemark/converter/html_to_md.py`에서 공백만 포함한 Office span의 정리용 줄바꿈만 공백으로 보정했다. 실제 `<br>`·연속 빈 줄·일반/비공백 span의 원래 줄바꿈·자동 공백 정리·원본 HTML 공존·명시적 선택과 XML·설정·한도·취소 보호를 보존했다. 공유 converter이므로 Windows에도 적용되며 별도 슬롯 결정 로직은 변경하지 않았다. 재현 회귀와 일반 HTML 보존, Excel 형식 CF_HTML 회귀 3개를 추가했다.
- **검증:** Excel·TextEdit·Notes·Chrome·Obsidian에서 실제 복사/붙여넣기/재복사, 세 메뉴·단축키·설정·수식/참조·오류값·10,000셀 경계·취소/재시도·첫 실행/재시작을 다시 시험했다. 최종 **59건 중 58 pass·0 fail·부분 병합 1 unexercised**다. 새 결함은 동일 실제 셀 12개의 명시적/자동 왕복과 문자 26셀 왕복으로 재검증했다. Notes는 RTF/RTFD의 한글·일본어·이모지·literal `<br>`·문자참조·연속 빈 줄을, Obsidian은 저장 후 셀 전체 동일성과 재복사를 확인했다. `.venv/bin/python -B -m unittest` 관련 12모듈은 로컬/iMac 각 **282/282**, `scripts/run_test_matrix.py --watcher --require-watcher`는 **85/85**, macOS에서 Windows 포트는 **89 pass + 27 skip**다. 4,008셀·500수식 **42.079초**·기존 XML 동일, Python 컴파일·`git diff --check`를 확인했다. `/Applications/Tabledown QA.app` 모듈을 백업/교체하고 소스 16개 일치·실행 후 서명을 검증했다. 초기 클립보드 1항목·3형식·696바이트와 설정·Flow·Obsidian 등록/시험 노트를 복원하고 임시 문서를 정리했다. Chrome·Notes 시험용 제어 권한 창을 허용했다. 기록: `outputs/imac_retest_20261007_2/REPORT.html`·`FINAL-RESULT.json`.
- **남은 범위:** 큰 수식 표의 약 42초 대기와 부분 병합 거부 미재현이 남는다. Word는 앞선 시험에서 구독 미활성화로 편집이 차단됐으며 이번 붙여넣기는 미검증이다. 실제 재로그인·Sheets 계정·VoiceOver·절전 복귀·Windows 실기기·상용 패키지/공개 배포는 미검증이다. macOS·Windows 버전과 공개 앱, 기존 CHANGELOG/Word 초안 변경은 보존했다.

- **2026-10-07 iMac 실기기 결함 수정 (macOS 소스·QA 설치본):** 설치본의 Excel 붙여넣기 공백/병합 보정과 구간별 취소 보호를 저장소에 통합하고, 기존 자동 문자 escape 수정을 QA 앱에 반영했다. Office HTML의 `<br>` 뒤 정리용 줄바꿈을 한 번만 제거해 실제 셀 줄바꿈 중복을 수정했으며, Markdown→HTML은 `mso-data-placement:same-cell`로 Excel의 다음 행 밀림을 막는다. 범위 `Value2`·bounded `ISFORMULA` Boolean 배열·참조 object specifier로 수식 읽기의 Apple Events를 줄이고, 오류/빈 문자열 수식이 모호한 구간만 기존 셀 일괄 읽기로 확인한다. 메인 스레드·동일 snapshot 2회·참조/문자/셀/10MB 한도·생성 형식·새 클립보드 취소 보호를 보존했다.
- **수정 후 검증:** 실제 Excel·TextEdit·Notes 입력/재복사, 표시값/병합·빈칸·수식 타입/다른 시트/참조 한도·300열 sparse 수식·10,000셀 경계·세 메뉴 새 복사 취소/재시도·언어/로그인 항목·재시작/첫 실행/Excel 미실행을 포함한 최종 **55건 중 54 pass·0 fail·1 unexercised**다. 4,008셀·500수식은 **92.221→41.826초(54.6% 감소)**이며 기존 XML과 동일하다. 로컬/iMac 관련 단위 테스트 각 **280/280**, iMac `scripts/run_test_matrix.py --watcher --require-watcher` **85/85**, converter **51/51**, macOS에서 Windows 포트 **88 pass + 27 skip**, Python 컴파일·`git diff --check`를 통과했다. 원래 앱을 백업하고 QA용 ad-hoc 서명 후보를 `/Applications/Tabledown QA.app`에 반영해 소스 16개 일치·실행 경로·실행 후 서명을 확인했다. 초기 클립보드 1항목·3형식·696바이트와 설정·Flow·임시 문서를 복원했다. 상세 기록: `outputs/imac_fix_20261007/REPORT.html`·`FINAL-RESULT.json`.
- **남은 범위:** 큰 수식 표는 약 42초의 대기가 남는다. 부분 병합 거부는 Excel의 선택 자동 확장으로 실기기 미재현이며, Word 구독 미활성화·실제 재로그인·Sheets 계정·VoiceOver·절전 복귀·Windows 실기기·상용 패키지/공개 배포는 미검증이다. macOS·Windows 버전과 공개 `/Applications/Tabledown.app`, 사용자 Word 문서 및 기존 CHANGELOG 변경을 보존했다.

- **2026-10-07 iMac 실기기 점검 (macOS 0.6.1 / build 0.6.5 QA 설치본):** macOS 27.0.1·Excel 16.113.3에서 메뉴 3종·단축키·자동 변환·HTML 보존·한글/이모지·표시값·병합/다단 헤더·빈칸 설정·수식/다른 시트 참조·중복 참조·실행 제한·취소/재시도·10,000셀 경계·재시작·첫 실행·진단 내보내기·언어·로그인 항목 토글을 점검했다. 실제 Excel·TextEdit·Notes·Obsidian·Chrome 입력/붙여넣기/재복사를 포함한 최종 57개 시나리오는 **53 pass·2 fail·2 unexercised**다. Word는 이 기기의 Microsoft 365 구독 미활성화로 편집이 차단됐고, 부분 병합 선택은 Excel이 전체 병합 영역으로 확장해 오류 경로를 재현하지 못했다. 실제 재로그인 자동 실행·Google Sheets 계정·VoiceOver·절전 복귀·상용 설치 패키지·Windows 실기기는 미검증이다.
- **확인한 사용자 영향:** 설치본의 자동 Excel→Markdown→일반 텍스트 재복사→Excel에서 백슬래시/파이프·문자참조·literal `<br>`가 손상됐다. 설치본에는 저장소의 10월 2일 `bb7c2bd` 수정이 없으며, 설치본에만 있는 9월 10일 후속 개선도 있어 전체 소스 교체 전 별도 통합이 필요하다. Markdown의 실제 셀 줄바꿈을 자동 생성 HTML로 Excel에 붙이면 별도 행으로 나뉘는 문제도 재현했다. 4,008셀·500수식 내보내기는 단독 실행 **92.221초**, 같은 크기 Markdown/일반 XML은 약 12초였다. 제품 소스·버전·설치 앱은 변경하지 않았다.
- **검증 도구와 복원:** `scripts/run_test_matrix.py`의 watcher(클립보드 감시) 기대값을 원본 HTML 유지 계약에 맞추고 이름에 QA가 붙은 실행 앱도 감지하도록 수정했다. iMac 설치본과 맞는 단위 테스트 **273/273**, 최신 `run_test_matrix.py --watcher --require-watcher` **84/85**(문자 escape 수정 미반영 1건), 실제 클립보드 직접 쓰기/읽기 **5/5**·실행 앱 watcher **3/3**을 확인했다. 현재 로컬 converter **51/51**·Python 컴파일·`git diff --check`도 통과했다. 사용자 승인으로 Logi agent를 임시 정지한 뒤 같은 프로세스를 재개했고, 초기 클립보드 1항목·3형식·696바이트 복원/재시작 후 동일성·기존 메뉴 설정·Obsidian 설정을 확인했다. 임시 Excel/TextEdit 문서는 닫고 Notes 메모는 활성 목록에서 제거했다. 상세 기록: `outputs/imac_qa_20261007/REPORT.html`·`FINAL-RESULT.json`; 원래 클립보드/설정 백업은 iMac의 비공개 QA 폴더에 보존한다.

- **2026-10-02 자동 Markdown 재복사 시 문자 복원 수정 (macOS·Windows 공유 소스, 미배포):** HTML→Markdown 자동 출력도 기존 명시적 복사와 같은 문자 인코딩을 사용한다. 백슬래시를 먼저 escape(이스케이프)해 파이프가 열 구분자로 바뀌는 것을 막고, 문자참조와 문자 그대로의 `<br>`·HTML·Markdown 문법을 원래 셀 값으로 복원한다. 실제 줄바꿈은 `<br>`로 유지하며 기존 공백 정리·빈 마지막 열 제거·병합 처리·strict(엄격) 표 판정·원본 HTML 보존은 유지한다. 역변환 파서·클립보드 실행 제한·XML·설정·버전은 변경하지 않았다.
- **2026-10-02 검증:** 수정 전 헤더/본문 파이프 앞 백슬래시 1~5개에서 표 판정 실패·열 분리·문자 소실을 재현했다. 수정 후 `.venv/bin/python -B -m unittest tests.test_markdown_roundtrip tests.test_markdown_html_encoding_macos tests.test_copy_as_markdown_macos -q` **35/35**, `run_converter_tests()` **51/51**, Windows `test_windows_port` **88 pass + 27 skip**(macOS에서 Windows 전용 제외)을 통과했다. 다중 열·문자참조·실제 줄바꿈/literal `<br>`·기존 공백/빈 열 처리와 macOS 독립 pasteboard/AppKit 가져오기, Excel 형식 CF_HTML→자동 Markdown→text-only 재복사→CF_HTML을 검증했다. 실제 Excel 붙여넣기·Windows 실기기·설치/배포는 실행하지 않았다.

- **2026-09-10 TestFlight 후속 배포 완료 (macOS 0.6.1 / build 0.6.6):** 커밋 `e07dcfa`의 iMac 검증 앱을 현재 Mac으로 가져와 기존 Mac App Store 인증서로 서명했다. 350개 자동 테스트와 실제 Excel 붙여넣기·취소·재시도를 통과한 제품 소스 16개가 최종 패키지와 일치하며, 오래된 제품 bytecode(바이트코드)와 중복 ZIP 코드는 없다. 앱·설치자 서명, App Sandbox/Excel Automation 권한, 중첩 Python의 권한 상속 및 Apple 사전 검증을 통과했다. Apple 업로드와 처리 `VALID`, 내부 그룹 `22` 연결 및 `IN_BETA_TESTING`, 한국어·영어 빌드 변경 안내 저장을 재조회했다. 기존 앱 소개와 Windows 버전은 유지했다. 업로드한 PKG의 SHA-256은 `e69e8cb155d101ccd9c5bae2299cf1d93154add68088e550cabae2c9c0ee81ed`다. 근거: `outputs/testflight/20260910-imac-fixes-0.6.6/` 및 iMac `release-20260910/testflight-0.6.6/`.

- **2026-09-10 iMac 실사용 후 macOS 복사 수정:** 명시적 Markdown HTML에 Excel용 셀 내부 줄바꿈과 조건부 공백 표현, 표 범위 표식을 추가했다. 실제 Excel에서 줄바꿈이 새 행으로 늘어나고 앞뒤·연속 공백이 축약되던 문제, 병합 셀을 붙일 때 열 배치가 틀어지던 기존 문제를 수정했다. 일반 HTML 읽기는 원래 ASCII 공백을 받고, Markdown 원문·일반 XML v2·자동 변환의 원본 HTML 유지·숫자 해석 및 기본 설정은 보존했다. 기존 Markdown+HTML 합계 UTF-8 10MB 한도를 HTML 생성 중에도 적용해 공백 표현이 커지는 단일 셀·여러 셀을 쓰기 전에 차단한다.
- **수식 읽기 취소 응답 개선:** 마스크·값·수식·참조 읽기 전후에 새 클립보드와 종료를 확인한다. 큰 선택은 기존 2,048셀 값·수식 chunk(묶음)를 나눠 호출하고 참조는 16대상·2,048셀씩 읽는다. 기존 선택·참조·문자 한도, 참조 순서, 두 연속 완전 snapshot(스냅샷) 검증을 유지하고 누적 한도를 묶음마다 초기화하지 않는다. 취소는 부분 참조 성공이나 자동 재시도로 바뀌지 않으며 수동 재시도와 마지막 쓰기 직전 세대 검증을 유지한다. 진행 중인 동기 Excel 호출은 반환 후 취소를 확인하므로 모든 환경에서 즉시 중단을 보장하지 않는다.
- **수정 검증:** iMac Python 3.13에서 격리 테스트 **273/273** 및 비-시스템-클립보드 매트릭스 **77/77** 통과(총 **350**, 시스템 클립보드 접근 0). 실제 설치 앱에서 특수문자·병합·다단 헤더 표 65셀의 공백·줄바꿈·빈열·병합 위치를 재확인했다. 4,008셀 선택 중 서로 다른 시점에 새 내용을 복사한 5회 모두 취소·새 클립보드 보존·수동 재시도가 성공했고, 취소 대기는 기존 재현 **80.804초**에서 최종 **1.700~3.885초**로 줄었다. Excel의 기존 숫자 표시 처리(예: 12.5% → 12.50%)는 유지한다. 4,008셀·수식 500개 정상 완료에서도 참조 256개와 모든 연결을 확인했다(88.722초). 테스트용 ad-hoc(임시 서명) 앱을 iMac의 Tabledown QA.app에 설치했으며 macOS 0.6.1/build 0.6.5, Windows 버전은 변경하지 않았다. 이 작업에서 TestFlight·공개 배포·커밋·푸시는 하지 않았다. 근거: iMac /Users/skynet/Tabledown-QA-20260910-menu/fix-20260910/evidence/.

- **2026-09-10 TestFlight 배포 완료 (macOS 0.6.1 / build 0.6.5):** 공개 완료된 0.6.0 다음 버전으로 세 복사 메뉴 통합을 내부 그룹 `22`에 제공했다. 커밋 `013e8ec`의 별도 Python 3.13.2 후보에서 관련 테스트 211/211·비-시스템-클립보드 매트릭스 77/77·Windows 87 pass + 27 skip을 통과했다. 초기 Windows 테스트의 Pillow 누락과 검증 도구의 결과 필드 이름 오류를 해결한 뒤 재실행했으며 제품 코드 변경은 없었다. 서명 패키지의 원본 소스 일치·버전·App Sandbox/Excel Automation 권한·중첩 실행 파일 권한·앱/설치자 서명·Apple validate-app을 확인했다. 패키지 검증 도구의 codesign 출력 읽기 방식도 보정해 재검증했다. Apple 업로드 성공 후 처리 `VALID`, 빌드의 기존 내부 그룹 연결 및 `IN_BETA_TESTING`, 한국어·영어 변경 안내 저장을 직접 재조회했다. 이전에 확정한 앱 소개는 변경하지 않았다. 세 메뉴를 어떤 작업에 쓰는지 중심으로 변경 안내를 작성했다. 실제 Excel/노트 붙여넣기·로컬 설치는 이번 배포 작업에서 실행하지 않았고 App Store 심사 제출·GitHub 공개 배포는 진행하지 않았다. 검증 근거: `outputs/testflight/20260910-143443-menu-integration/`.

- **2026-09-10 macOS 복사 메뉴 통합:** 메뉴를 ‘마크다운 복사’·‘XML 변환 복사’·‘수식 포함 XML 변환 복사’로 맞췄다. 세 명령 모두 Excel 선택 영역을 직접 읽는다. Markdown은 문서의 표 배치·표시값·줄바꿈을, 두 XML은 AI에 전달할 구조·맥락을 중심으로 정리한다. 별도 ‘AI용 간결 복사’ 메뉴를 제거하고 제목·항목의 추정 맥락과 중복 참조 정리를 기존 수식 메뉴·⌘⌃E에 통합했다. 일반 XML v2와 공유 legacy(기존) 수식 serializer(직렬화기), Windows 메뉴, 기본 설정·기존 단축키를 보존했다. 버전·설치·배포 변경은 없다.
- **Markdown 직접 복사와 왕복 보존:** 선택한 빈 마지막 열·병합이 덮는 빈 행·표시 문자열·원문 공백·특수문자·실제 줄바꿈을 보존하는 명시적 출력 옵션을 추가했다. Markdown과 UTF-8 HTML은 같은 안정된 선택에서 만들며, 과거 Excel 전용 형식 대신 두 형식과 생성 marker(표식)만 검증 후 기록한다. 기존 실행 제한·새 복사 취소·종료·실패/재시도 경로와 10,000셀·값 5,000,000자 한도를 재사용하고 두 출력 합계 10MB를 쓰기 전에 검사한다. 검토 중 발견한 병합 빈 행 누락과 특수문자 escape(이스케이프)가 역변환 값에 남는 문제를 수정했다. 자동 Excel→Markdown 출력은 유지하며 공유 Markdown→표 파서는 escape·문자참조를 한 번만 복원하고 실제 줄바꿈을 HTML까지 유지한다. Markdown의 색·글꼴·열 너비·병합 모양 표현 한계와 XML 전체 붙여넣기는 기존 한·영 도움말/README/XML 스펙/개발 지침에 반영했다.
- **2026-09-10 검증:** `.venv/bin/python -B -m unittest`로 일반 XML·수식 메뉴/reader·두 수식 serializer·Markdown 메뉴/왕복·독립 AppKit HTML importer(가져오기) 9개 모듈 **211/211**을 통과했다. 기존 비-시스템-클립보드 매트릭스 **77/77**(converter 51, i18n 11, diagnostics 9, login item 2, hotkey 4), Windows `test_windows_port` **87 pass + 27 skip**(macOS의 Windows 전용 제외), Python AST·README 실제 수식 XML 예시/참조 연결·지침 동기화·`git diff --check`도 통과했다. 특수문자 왕복과 병합 빈 행 회귀를 수정한 뒤 관련 211개 전체·converter·Windows를 재검증했다. 실제 독립 pasteboard(클립보드)에서 한글/이모지·HTML 가져오기를 확인하고 기록 실패는 대역으로 검증했으며 사용자 시스템 클립보드와 실행 중인 Excel은 조작하지 않았다. 실제 앱 메뉴 클릭·노트/Excel 붙여넣기 및 Windows 실기기 검증은 이번 작업에서 실행하지 않았다. 기존 Word 초안 2개는 해시 동일하게 보존했다.

- **2026-09-09 배포 후 기존 문서 동기화:** AGENTS·CLAUDE에 일반/수식 XML metadata(메타데이터)·클립보드 경쟁 보호의 기존 변경을 기록하고, AI용 간결 출력·UTF-8 한글 붙여넣기 보존 규칙·추가 회귀 테스트·DMG 자체 서명과 최종 검증 절차를 보완했다. README 한·영에는 GitHub Latest와 공개 다운로드 검증, App Store 상태의 확인 날짜를 명시했다. XML 스펙은 일반 XML v2의 범위를 명확히 하고 수식·간결 출력 안내로 연결했다. 새 문서·앱 코드·버전 변경은 없으며, 기존 Word 검토 초안과 주석을 보존했다. 문서 내용·로컬 링크·개발 지침 동기화·`git diff --check` 검사를 통과했다. 이번 문서 전용 작업에서는 제품 테스트를 재실행하지 않았다.

## [0.6.0] - 2026-09-09 (macOS)

macOS 배포 버전은 0.6.0, 빌드는 0.6.4다. 아래 Windows 대응 변경은 소스에 포함되며 Windows 설치 파일은 이번에 배포하지 않는다.

### Added
- **2026-09-09 AI용 간결 복사 추가 (macOS·Windows):** 기존 수식 XML 메뉴 옆에 별도 메뉴를 추가했다. 같은 안정 snapshot(스냅샷)의 선택 셀·현재 값·A1/R1C1·설명식·값 타입·계산 상태·참조 누락 사유를 보존하고, 정확히 같은 시트/주소의 참조값만 `<참조목록>`에 한 번 기록해 각 수식의 `<참조 ref="…">`로 연결한다. 선택 안의 단순한 열 제목·행 항목을 원본 주소로 연결해 `추정`으로 표시하며, 모호한 제목·다단 구조·일반 텍스트 데이터는 `미확인`으로 남을 수 있다. 기존 출력·단축키·기본 설정·선택/참조/문자/10MB 한도와 실패·새 복사 취소·종료·재시도 경로를 보존했다. 추가 Excel 읽기·재계산·네트워크 전송은 없고 작은 표는 맥락 정보 때문에 더 길어질 수 있다.
- **수식 복사 결과를 간단히 구분해 안내 (macOS·Windows).** 원본 수식과 현재 결과를 정상적으로 기록한 뒤, 일부 참조값을 가져오지 못했거나 Excel이 계산 중일 때만 짧은 완료 안내를 표시한다. 정상 macOS 복사는 기존 체크 아이콘, Windows 복사는 기존 한 번의 완료 안내를 유지한다. 계산 상태를 알 수 없다는 이유만으로 매번 안내하지 않으며, 쓰기 실패·새 복사로 취소·종료 시에는 완료 안내를 표시하지 않는다.
- **일반 표 XML에 출처·실제 병합·제목·헤더 판정 metadata(메타데이터)를 추가 (macOS).** 기존 v2 중첩 계층은 그대로 두고 `<표>` 루트에 `형식버전`·`통합문서`·`시트`·`주소`·`행수`·`열수`·`헤더행수`·`헤더기준="추정"`·`병합범위`·`제목N주소/값`을 additive attribute(추가 속성)로 기록한다. 계층은 LLM이 읽기 쉬운 structural inference(구조 추론), `병합범위`는 같은 안정 snapshot에서 얻은 실제 Excel merge topology(병합 위상)로 분리해, 같은 값이 반복된 표와 실제 병합 표를 구별한다. 2열 이상 선두 전체 폭 제목만 계층에서 제외해 metadata에 남기고 1열 세로 병합은 제목으로 오인하지 않는다. 빈·공백·중복 가로 leaf(리프) 헤더는 임의 이름 대신 원문 `n`과 보조 열 번호 `i`로 구별한다. 헤더 없는 범위를 근거 없이 자동 판정하지 않고 `헤더기준="추정"`과 “헤더 행 포함 선택” 안내로 사실성을 유지한다. `fill_blanks`가 켜지면 `빈칸채움`·`빈칸채움기준`·`빈칸채움수`·`빈칸채움셀`에 실제 생성값의 원본 A1 주소까지 기록해 보정값과 원본값을 구분한다.
- **수식 XML에 값 타입·계산 상태·정보 범위·부분 참조 사유를 추가 (macOS·Windows).** 선택 셀과 참조 셀은 `값종류=blank|number|text|boolean|error`를 기록해 실제 빈칸·빈 문자열·숫자처럼 보이는 text를 구분한다. 루트는 `계산모드`·`계산상태`·`계산결과상태`·`값기준="Excel현재원시값"`을 기록하고, 표시 문자열·숫자 서식·병합 계층을 포함하지 않는 사실도 `표시정보상태="미포함"`·`병합정보상태="미포함"`으로 자체 설명한다. Windows는 Excel의 `done/calculating/pending/unknown`, macOS는 API 한계에 맞춰 `unavailable`을 기록하며 재계산은 실행하지 않는다. 미지원·한도 초과·읽기 실패 참조에는 기존 `참조상태="일부"`와 함께 `참조포함범위수`·`참조누락이유`를 추가하고, 설명용 `값대입수식`에는 `값대입수식동등성="보장안함"`을 명시한다.
- **수식 XML에 direct reference(직접 참조) 값을 대입한 설명식을 추가 (macOS·Windows).** 원본 `수식`·`수식R1C1`·현재 결과 `값`을 그대로 유지하면서, 모든 static A1 reference(정적 A1 참조)가 안정된 snapshot(스냅샷)에서 읽힌 경우 `값대입수식` 속성으로 현재 값을 치환한 LLM용 표현을 함께 기록한다. 단일 셀은 scalar(스칼라), 범위는 행 우선 `{열,열;다음행}` 배열로 표시하고 text·boolean·오류·실제 빈칸(`BLANK()`)을 구분한다. 이는 Excel에서 재실행할 수 있거나 모든 연산에 계산 동등한 수식이라고 주장하지 않으며, 미지원·부분 참조 또는 파생식 합계 1,000,000자 초과 시 원본 export를 유지하고 속성만 생략한다. 파생식 글자 한도로 생략된 셀은 `값대입수식상태="omitted_character_limit"`을 기록해 조용한 누락을 피한다. 추가 Excel read나 recursive reference(재귀 참조)는 만들지 않는다.
- **표의 값과 수식을 함께 LLM 친화 XML로 복사하는 수동 메뉴·전역 단축키 추가 (macOS·Windows).** Excel desktop app에서 단일 사각형 영역을 선택한 뒤 ‘셀 값·수식·참조를 XML로 복사’를 실행하거나 macOS **⌘⌃E** / Windows **Ctrl+Alt+E** 를 누르면, 모든 셀의 값·빈칸·주소와 수식 셀의 현재 결과·A1/Formula2·R1C1 표현을 행·열 구조 그대로 XML text에 기록한다. Tabledown은 수식을 실행하지 않고 Excel의 현재 값을 읽으며, 자동 clipboard watcher의 기존 Excel↔Markdown 동작은 변경하지 않는다. macOS는 Excel Apple Events Automation, Windows는 실행 중인 Excel COM을 사용하고, 결과 clipboard는 명시적 text-only export로 교체한다.
- **수식 XML에 실제 계산 입력값을 direct reference(직접 참조)로 연결 (macOS·Windows).** `=C6*D6` 같은 같은 시트 참조뿐 아니라 `='단가 표'!B2*C6` 같은 같은 통합문서의 다른 시트 static A1 reference(정적 A1 참조)를 찾아, 각 수식 셀 아래 `<참조범위 시트="…" 주소="…"><참조셀 주소="…" 값="…" /></참조범위>`로 현재 값을 함께 기록한다. 참조 범위 값도 선택값·수식과 같은 immutable snapshot(불변 스냅샷)에 포함되어 두 번 일치할 때만 성공하며, 연결값만 바뀌어도 기존 최대 3회 bounded retry(제한 재시도)가 작동한다. `INDIRECT`·`OFFSET`·defined name(정의된 이름)·structured reference(구조화 참조)·3-D·외부 통합문서·한도 초과 참조는 추측하지 않고 기존 수식과 결과를 보존하면서 해당 셀에 `참조상태="일부"`를 표시한다. Excel의 다른 시트를 못 따라가는 `DirectPrecedents`와 사용자 선택을 바꾸는 `NavigateArrow`는 사용하지 않고, Formula2 A1 text를 보수적으로 해석해 UI 상태를 유지한다. 참조는 수식당 명시된 범위를 유지하면서 최대 256범위·총 10,000셀·범위당 2,048셀로 제한하고, 기존 선택 10,000셀·값 5,000,000자·XML 10MB·text-only clipboard·자동 변환 불변식은 유지한다.

### Changed
- **공유 수식 참조를 고유 대상 기준으로 한 번만 읽도록 변경 (macOS·Windows).** 여러 수식 셀이 같은 `(sheet,address,row_count,column_count)` static A1 target(정적 A1 대상)을 참조하면 Excel read는 한 번만 수행하고 같은 immutable reference(불변 참조)를 모든 수식 셀에 연결한다. 256범위·10,000셀 한도도 고유 대상에만 적용해, 동일 참조 수백 개가 불필요하게 한도를 소진하거나 Apple Event/COM round-trip(왕복)을 반복하지 않는다. owner 수집은 set 기반이라 10,000 수식 셀에서도 O(n²)로 느려지지 않고, XML에는 각 수식에 참조가 나타난 순서를 유지한다. 겹치지만 주소가 다른 범위는 합치지 않으며, 공유 대상 읽기 실패는 모든 owner cell(소유 수식 셀)에 동일한 사유로 표시한다.
- **수식 XML 10MB 상한도 생성 중 적용.** 공유 참조가 많은 선택에서 동일 `<참조범위>`가 owner마다 출력되더라도 완성된 ElementTree(요소 트리)를 먼저 만들지 않고 bounded serializer(제한 직렬화기)가 각 줄을 추가하기 전에 UTF-8 byte를 검사한다. 한도 초과 시 설명용 `값대입수식`만 제외해 한 번 재시도하고 루트에 `값대입수식상태="omitted_xml_size_limit"`을 기록한다. 그래도 크면 `값종류`·계산 상태·참조 누락 사유를 조용히 삭제하지 않고 clipboard writer 전에 실패한다.
- **일반 XML도 UTF-8 10MB 상한을 생성 중 적용.** 헤더가 데이터 행마다 반복되는 형식에서 완성 후 크기만 검사해 거대한 문자열을 먼저 만들던 위험을 없애고, bounded serializer(제한 직렬화기)가 각 줄을 추가할 때 byte(바이트)를 계산해 즉시 중단한다. 한도 초과는 clipboard writer 전에 전용 안내로 끝나며 기존 clipboard를 보존하고 성공 표시 없이 실패한다.
- **macOS XML 내보내기의 진행 상태와 single-flight(단일 실행) 제어를 추가.** 메뉴 callback(콜백)은 먼저 ‘복사 중…’ 상태를 적용하고 두 XML 항목을 잠시 비활성화한 뒤, 다음 main run loop(메인 실행 루프) turn에 Excel 읽기를 시작한다. 두 명령은 하나의 gate를 공유해 중복 요청을 안내하고, 종료 전에 예약된 작업은 clipboard와 UI를 쓰지 않는다. `NSAppleScript`는 macOS에서 main-thread-only(메인 스레드 전용)이므로 Excel 읽기 자체를 background thread로 옮기지 않았으며, 큰 범위를 읽는 동안 메뉴가 잠시 기다릴 수 있다는 제한을 도움말에 명시했다. 자동 변환 불변식과 기존 단축키는 유지한다.
- **두 XML 메뉴의 입력·출력 차이를 이름과 도움말에 명시 (macOS·Windows).** 일반 명령은 ‘표 구조·표시값을 XML로 복사’, 수식 명령은 ‘셀 값·수식·참조를 XML로 복사’로 바꿨다. 전자는 표시값·빈칸·병합 계층을 보존하지만 수식 text를 포함하지 않고, 후자는 셀 주소·값·수식·직접 참조를 보존하지만 병합 계층·표시 서식을 포함하지 않는 차이를 앱 도움말과 README에 동기화했다.

### Fixed
- **Markdown 표를 Apple 메모에 붙일 때 한글이 깨지던 문제 수정 (macOS·공유 변환기).** 새로 만드는 HTML에 `<meta charset="utf-8">`을 선언해 메모의 문자 인코딩 추측을 방지한다. Markdown 원문·셀 값·특수문자 escape(이스케이프)와 기존 Excel·웹 HTML 보존 동작은 유지한다. Windows도 같은 변환기를 사용한다.
- **macOS 일반 XML: 선택 이동 중 읽기 실패 복구.** 값·병합을 읽다가 실패하더라도 처음 기록한 통합문서·시트·주소와 현재 선택을 확인한다. 선택 변경이 확인되면 기존 최대 3회·연속 두 스냅샷 일치 절차로 재시도한다. 같은 선택의 읽기 실패·확인 불가·권한 거부는 기존 오류를 유지하고, 정상 조회 수·표시값·병합·출력 형식·상한·클립보드 보존 동작을 바꾸지 않는다.
- **macOS Excel 실행 감지 보강.** iMac 실제 단축키 검사에서 Excel 프로세스가 유지되는 동안 bundle ID 조회가 비어 미실행 안내가 나온 사례 2회를 확인했다. 첫 조회가 비면 `NSWorkspace.runningApplications`에서 정확한 Excel 식별자와 미종료 상태를 추가 확인한다. 정상 첫 조회·실제 미실행 차단을 유지하며 Excel 자동 실행·추가 AppleScript·대기·전역 캐시는 넣지 않는다. 최초 조회가 비었던 macOS 내부 원인은 확인하지 못했다.
- **빈 상위 헤더 아래의 중간 제목 보존.** 일반 XML에서 빈 병합 헤더 아래의 ‘1분기·2분기’ 같은 중간 그룹 이름이 사라지던 문제를 수정했다. 빈 레벨 아래를 같은 열 묶음으로 탐색하며, 기존 leaf(리프) 헤더 원문·중복 열 번호·중첩 형식·실제 병합 metadata(메타데이터)는 유지한다.
- **수식 참조 오인과 누락 판정 수정.** 한글을 포함한 정의 이름 내부의 `A1`을 독립된 셀 주소로 읽지 않는다. `A1:INDEX(...)`처럼 계산된 범위 끝점은 추측하지 않고 일부 참조로 표시하며 설명용 값대입수식을 생략한다. 원본 수식·현재 결과와 일반 `INDEX` 조회·정적 A1 참조는 보존한다.
- **Windows 참조 좌표 읽기 실패 복구.** 참조 범위의 행·열 좌표를 읽지 못해도 선택한 원본 수식과 결과는 유지하고, 해당 참조만 `read_failed`로 기록해 일부 복사로 처리한다.
- **자동 변환 중 도착한 더 새 clipboard를 이전 결과로 덮거나 섞던 경쟁 상태 수정 (macOS·Windows).** watcher가 source change count/sequence(원본 변경 번호)를 읽기 직전에 잡아 preserving writer(형식 보존 기록기)에 전달한다. 변환 중 새 복사가 들어오면 이전 변환을 쓰지 않고 해당 generation을 소비하지 않아 다음 tick이 최신 복사본을 처리한다. Windows는 열린 clipboard 안에서 비교해 writer와 배타적으로 처리하고, macOS는 `clearContents` 직전까지 한 번 더 확인해 OS API가 허용하는 범위에서 TOCTOU window(검사-사용 창)를 줄였다.
- **명시적 XML export와 자동 clipboard watcher의 TOCTOU race condition(검사-사용 경쟁 상태) 수정 (macOS·Windows).** export 시작 신호를 clipboard operation lock(클립보드 작업 잠금) 안에서 게시하고 watcher가 잠금 획득 뒤에도 다시 확인한다. export 중 들어온 새 clipboard generation(세대)은 watcher가 미리 소비하지 않으므로, export가 새 복사본 보호를 위해 취소된 뒤 다음 tick에서 정상 자동 변환된다. 새 clipboard 취소·10MB 출력 초과·검증된 clipboard 쓰기 실패는 서로 다른 내용 비노출 안내로 분리하고, clear 이후 실패를 자동 재시도해 더 새 내용을 덮지 않는다.
- **느린 Excel XML 내보내기가 사용자가 새로 복사한 clipboard를 덮어쓰거나 실패를 성공으로 표시할 수 있던 경로 수정 (macOS·Windows).** 작업 시작 시 clipboard change count/sequence(변경 번호)를 snapshot하고 text-only writer가 비우기 직전에 같은지 확인해, 중간에 새 내용이 복사되면 writer를 호출하지 않고 취소 안내를 표시한다. 성공은 plain text XML과 생성 marker(마커)를 정확히 read-back(재확인)한 뒤에만 보고한다. OS clipboard는 clear/empty 뒤 transaction(트랜잭션)이나 atomic rollback(원자적 되돌리기)을 제공하지 않으므로, 부분 쓰기 실패는 재시도·복구로 새 내용을 덮지 않고 내용 없는 오류로 처리한다. 자동 Excel↔Markdown watcher의 기존 format 보존 동작은 변경하지 않았다.
- **Windows 수식 XML 명령을 실행 중 다시 눌러도 아무 반응이 없던 문제 수정.** 기존 single-flight lock(단일 실행 잠금)은 유지하면서 진행 중임을 명확히 안내한다. 명시적 export가 Excel을 읽는 동안 watcher가 새 clipboard generation(세대)을 먼저 소비하지 않게 해, 새 복사는 export 취소 후 다음 watcher tick(감시 주기)에 정상 처리된다.
- **macOS 단일 수식 셀의 현재 결과와 직접 참조값이 빠지거나 다른 셀 값으로 읽히던 문제 수정.** Excel AppleScript가 명시적 1-cell Range에 `value2/has formula of every cell`을 호출하면 실제 값·`true` 대신 빈 값·`false` 또는 인접 셀 값을 반환하는 동작을 실제 Excel `수식_스냅샷!F10`에서 재현했다. 1셀일 때만 Range scalar(스칼라) `value2`·`has formula`를 읽어 1-item list로 만들고, 2셀 이상은 기존 batch(일괄) 경로를 보존했다. 선택값·직접 참조값 모두 `value`가 아닌 `value2`를 사용해 날짜·통화를 지역화된 표시 text가 아니라 raw numeric value(원시 숫자값)로 분류한다. serializer도 수식 셀 결과가 `None`이면 조용히 불완전 XML을 만들지 않고 writer 호출 전에 fail-closed(실패 시 차단)한다.
- **수식 XML 숫자의 scientific notation(지수 표기)을 일반 십진수로 수정 (macOS·Windows).** macOS AppleScript `as text`는 `315000`을 `3.15E+5`로 축약했고, Windows `str(float)`는 극대·극소값을 지수로 쓰거나 정수형 값에 불필요한 `.0`을 남길 수 있었다. 이제 Excel native numeric type(네이티브 숫자 타입)만 `Decimal` 기반으로 `315000`·`0.00000012`처럼 펼치고 불필요한 `.0`을 제거한다. literal `3.15E+5` text는 타입을 구분해 원문 그대로 보존하며, 선택값·수식 결과·같은/다른 시트 직접 참조값에 동일하게 적용한다.
- **A1 reference parser(참조 파서)의 공백 포함 3-D 범위·지수 상수·Excel 오류 리터럴 오인 수정.** `Sheet1:Sheet3!A1 : B2`의 뒤쪽 `B2`를 현재 시트 직접 참조로 잘못 읽던 경로를 전체 3-D 표현 masking(마스킹)으로 차단해 불필요한 셀 읽기를 막았다. `1E+5`·`1.2E-7` 같은 유효 numeric literal(숫자 리터럴)과 `#N/A`·`#DIV/0!`·`#NAME?` 같은 오류 리터럴을 defined name(정의된 이름)으로 오인하지 않아, 함께 있는 static A1 reference의 완전한 값대입 표현을 유지한다.
- **일반 표→XML을 clipboard 사전 복사 방식에서 Excel 직접 선택 방식으로 수정 (macOS).** 이제 Excel에서 단일 사각형 표 범위를 선택하고 ‘표 구조·표시값을 XML로 복사’ 또는 **⌘⌃X** 를 실행하면 `Cmd+C` 없이 Excel range의 `string value`로 데이터 셀 text의 유의미한 공백과 숫자·날짜·퍼센트·통화·사용자 지정 표시값, 빈칸·오류값·병합 구조를 직접 읽는다. clipboard 표 fallback을 제거해 오래된 복사본을 변환하던 UX를 차단했다. 선택·값·병합 영역이 같은 immutable snapshot(불변 스냅샷) 두 개가 연속될 때만 내보내며(최대 3회), Excel 미실행·Automation 거부·다중 영역·**10,000셀 초과**·선택 경계를 걸친 병합·읽는 중 변경은 fail-closed(실패 시 차단)로 writer 호출 전 기존 clipboard를 보존한다. 혼합 범위에서 거짓을 돌려주는 Excel의 merge scalar(병합 스칼라) 대신 모든 셀의 merge area 주소를 batch(일괄)로 읽어, 정확한 병합 구조와 수식 XML 명령과 같은 10,000셀 한도를 유지한다. HTML 구조 추론에는 opaque token(불투명 토큰)을 써 데이터 셀의 앞뒤·연속 공백과 literal `<br>`를 보존하고, XML 1.0 금지문자는 clipboard 쓰기 전에 차단한다. 기존 자동 Excel/Sheets↔Markdown watcher는 변경하지 않았다.
- **수동 일반 표→XML이 Excel에 원본 표로 다시 붙던 문제 수정 (macOS).** HTML slot(슬롯)만 제거해도 Excel이 만든 `com.microsoft.Embed-Source`·`DataObject`·OLE native format(네이티브 형식)이 clipboard에 남아, Excel이 XML text보다 원본 표를 우선 선택했다. 이제 명시적 `copy_as_xml` 성공 경로가 기존 형식을 모두 비우고 plain text(일반 텍스트) XML+생성 marker만 기록한다. Excel 선택 읽기·검증 실패는 writer 호출 전에 clipboard를 보존하며, writer 실패도 성공 flash(플래시) 없이 내용 비노출 오류로 처리한다. 자동 Excel↔Markdown 변환의 HTML 유지 불변식은 변경하지 않았다.
- **Excel의 `##` 표시를 실제 값으로 내보내던 데이터 손실 차단 (macOS).** Excel `string value`는 날짜·통화·퍼센트·사용자 지정 숫자가 열 너비를 넘거나 날짜·시간을 표시할 수 없으면 원문 대신 `##`만 반환한다. 직접 선택 reader가 hash-only 표시를 발견하면 raw scalar(원시값)와 대조해 사용자가 입력한 literal `##`는 보존하고, 숫자/날짜 display overflow(표시 넘침)는 writer 호출 전에 `display_overflow`로 중단해 전체 값이 보이도록 수정할 것을 안내한다. hash 후보는 range-level batch 1회로 판별하고, Excel 오류 때문에 batch shape가 깨질 때만 최대 32셀의 bounded fallback을 써 대량 literal `##`에서도 cell-wise Apple Event 성능 회귀를 막는다. 실패 시 기존 clipboard와 성공 flash는 그대로 보존된다.
- **일반 표→XML 변환의 조용한 데이터 손실 방지.** 1열 표의 모든 행을 전체폭 제목으로 오인해 비우던 문제, 본문의 `colspan` 전체폭 행을 삭제하던 문제, 명시적으로 존재하는 오른쪽 끝 빈 열을 잘라내던 문제를 수정했다. 현 직접 선택 경로가 쓰는 구조 parser와 내부 호환 helper에서 다중·중첩 HTML 표를 첫 표만 조용히 내보내지 않으며, Markdown 호환 parser는 둘째 줄의 header separator(헤더 구분선)만 제거해 뒤쪽의 `-`·`--` 값 행을 데이터로 보존한다. 이 helper들은 clipboard fallback으로 노출하지 않는다. XML v2 계층·다단 헤더·선두 전체폭 제목 제거·빈칸 채우기 기본 OFF·자동 변환 clipboard 불변식은 유지한다.
- **수식 XML export의 일관된 snapshot(스냅샷) 보장 (macOS·Windows).** Excel에는 값과 A1/R1C1 수식을 한 transaction(트랜잭션)으로 읽는 API가 없으므로, 선택 범위 전체의 immutable snapshot(불변 스냅샷)을 두 번 연속 비교하고 불일치나 일시적 selection 변경 때 한 번만 재시도한다(최대 3회 읽기). 같은 주소에서 수식·계산 결과만 바뀌는 경우도 감지하며, 안정된 두 snapshot을 얻지 못하면 내용 없는 오류만 표시하고 clipboard는 쓰지 않는다. 권한·Excel 미실행·COM/Automation 실패는 재시도하지 않는다.

### Verification
- **2026-09-09 정식 macOS 설치 파일 검증:** TestFlight와 같은 소스 91개 및 번들 Python 소스 16개 일치를 확인했다. 앱과 DMG의 Developer ID 서명·Apple 공증 Accepted·stapled ticket(부착된 공증 티켓)·Gatekeeper 검증을 통과했다. ZIP을 동기화 폴더 밖에 새로 풀고 DMG를 읽기 전용으로 마운트해 내부 앱 서명·소스·버전 0.6.0/build 0.6.4도 확인했다. 배포 대상은 Apple Silicon이다. 기존 빌드 스크립트가 DMG 자체 서명을 생략해 이번 DMG 산출물에 서명을 추가한 후 재공증했다. 원본 빌드 스크립트의 자동화 보완은 후속 항목이며 이번 최종 DMG 검증은 통과했다.
- **2026-09-09 TestFlight 배포 후보 검증:** 별도 소스 복사본과 Python 3.13.2 환경에서 macOS/shared 단위 146/146 및 converter·i18n·diagnostics·login item·hotkey 77/77(총 223개)을 통과했다. 원본 소스 91개 해시, 번들 소스 16개 일치·오래된 bytecode 없음·tests 패키지 제외·버전/권한/프로파일·앱 및 설치자 서명을 확인했다. 같은 원본 패키지를 동기화 폴더 밖에서 다시 풀어 속성 제거 없이 deep strict 서명을 검증했고 Apple validate-app도 오류 없이 통과했다. Documents 안에서 해제할 때 추가된 FinderInfo 문제는 별도 증거로 보존했다. Excel 접근 허용 문구는 선택한 표와 계산을 복사하는 사용 목적 중심으로 보정했다. 기능·기본 설정·기존 설치 및 Windows 버전은 변경하지 않았다.
- **2026-09-09 AI용 간결 복사 검증:** 공용 변환·macOS 동작/한글 인코딩 단위 테스트 146/146, converter 51/51, i18n 11/11, Windows 포트 114건 중 87 pass + 27 skip(macOS에서 플랫폼 전용 제외)을 통과했다. 기존 수식 XML은 정상 252개·크기 경계 80개 비교에서 출력 또는 오류가 동일했고, 새 XML에서 기존 선택 셀의 모든 속성과 수식별 참조를 재구성했다. 중복 실행·읽기/변환/쓰기 실패·새 복사 취소·종료·재시도·크기 제한·추정 실패 경로도 검증했다. 실제 로컬 Excel의 가상 통합문서를 설치된 앱의 읽기/변환 소스로 검증해 16셀·3개 수식의 한글/이모지·결과 300/400/150·맥락 연결과, 다른 시트 동일 범위를 공유하는 8개 수식의 결과 850·공통 범위 1개·참조 셀 3개·연결 8개를 확인했다. 두 출력의 핵심 정보는 같고 후자는 4,562→3,693 UTF-8 byte(약 19.0% 감소)였다. 실제 메뉴 클릭은 메뉴바 앱에 접근하지 못한 CUA 도구 제약으로 미검증이며 Windows 실기기도 미검증이다. 별도 가상 6사례·고정 24문항의 같은 모델/설정 단회 AI 비교에서는 기존/간결 출력 모두 24/24로, 일반적인 정확도 향상을 입증한 결과로 해석하지 않는다. 100개 수식이 같은 100셀을 참조하는 가상 사례는 706,103→58,540 byte(91.7% 감소)였다.
- **2026-09-09 한글 붙여넣기 수정 검증:** 실제 clipboard writer(클립보드 쓰기 함수)와 독립 pasteboard(클립보드)의 두 HTML 형식을 AppKit으로 읽는 회귀 테스트를 추가했다. 수정 전 두 형식 모두 한글 깨짐을 재현했고 수정 후 1개 테스트가 통과했다. converter 51/51, Windows 포트 107개 중 80 pass·27 skip(macOS 실행)이 통과했다. 재설치한 macOS 앱에서 TextEdit 원문 복사 → Apple 메모·Excel 붙여넣기로 한글·이모지·특수문자 4행 2열의 8개 셀을 확인했고, Excel → Markdown 재복사도 확인했다. Windows 실기기는 이번 변경에서 검증하지 않았다.
- **2026-09-07 Microsoft 365 활성화 후 추가 실기기 검증:** iMac의 기존 Excel 프로세스를 정상 재시작한 뒤 셀 편집·붙여넣기를 확인했다. 최종 0.6.0 QA 앱 재빌드·설치와 앱/ZIP 서명 검증, 단위 **154/154**·비클립보드 매트릭스 **77/77**을 통과했다. 실제 복사·붙여넣기 7항목과 Excel 25셀·Markdown 6셀 전수 값/타입 비교, 일반 XML 714자·31줄 및 수식 XML 3817자·99줄의 Excel/TextEdit 보존을 확인했다. 4,008셀·1,000수식 읽기 중 J2를 2→3으로 바꿔 전체 수식·값·참조의 일관성과 2 복구를 확인했다. 선택 이동 중 최초 일반 읽기 오류는 새 빌드에서 정확한 선택 변경 안내·클립보드 보존으로 개선됐고 재시도도 성공했다. 두 경합은 실제 AppleScript 실행 스택·변경 ACK·완료 시각으로 확인했다. Excel 미실행·재실행·Tabledown 재실행 7항목, 일시정지 후 재실행 시 자동 변환 복구, 최종 병합/서식 출력 일치·표시 넘침 거부도 통과했다. 활성화 전 미완료 기록과 검증 도구의 실패/경합 미관측 이력은 별도 보존했다. 남은 설치 항목은 기존 0.5.0 앱 제거의 관리자 인증이며, 부분 병합 거부 재현·Windows 실기기는 이번 범위에서 미확인이다. 근거: iMac QA evidence의 `FINAL-RESULT.json`·`REPORT.html`.
- **2026-09-07 iMac SSH 실기기 검증:** macOS 26.6.2 arm64·Excel 16.112.3에서 최신 0.6.0 ad-hoc QA 앱을 빌드·설치했다. 단위 148/148, 비클립보드 matrix 77/77, 앱·ZIP 재추출본 deep strict 서명, bundled source/bytecode 16/16 일치 검증을 통과했다. 일반/수식 XML 최신 출력 22개(초기 실행 감지 실패 2개와 성공한 재시도 이력 별도 보존), 감지 보강 후 시트를 바꾸는 단축키 20회, 표시 넘침·수식 없음·일반/수식 10,001셀·비연속 선택의 클립보드 보존 5경로를 실제 메뉴·키보드로 확인했다. 4,008셀은 표 약 12초·수식 약 21초였고, 표 읽기 시작 약 2.16초 뒤 TextEdit에서 새 내용을 실제 복사하자 새 내용을 유지하고 약 12.65초에 취소 안내했다. 자동 복사의 Markdown+HTML 공존, Markdown에서 HTML 보강, XML→TextEdit 714자 일치도 확인했다. **남은 검증/설치:** 기존 `/Applications/Tabledown.app` 0.5.0 제거에는 관리자 인증이 필요해 새 앱은 `/Applications/Tabledown QA.app`에서 실행 중이다. Excel은 Microsoft 365 활성화/읽기 전용 안내로 셀 쓰기를 받지 않아 Excel 대상 붙여넣기는 완료로 처리하지 않았다. 부분 병합 선택은 Excel이 전체 병합으로 확장해 실제 거부를 재현하지 못했고, 값 변경 중 스냅샷·Windows 실기기는 미검증이다. 근거는 iMac QA evidence의 `FINAL-RESULT.json`·`REPORT.html`에 기록했다.
- **2026-09-07 XML·수식 복사 완성도 보강 검증:** macOS 관련 단위 테스트 **143/143**, 시스템 clipboard를 사용하지 않는 converter·i18n·diagnostics·login item·hotkey 매트릭스 **77/77**(converter **51/51** 포함), Windows 포트 **106건 중 79 pass + 27 skip**을 통과했다. 빈 상위/중간 헤더의 그룹 이름·원문 값·이웃 그룹 경계, 한글 정의 이름과 정상 시트명, 함수·괄호·깨진 참조로 정해지는 범위 끝점, 오류값과 나눗셈, 부분 복사/계산 중 안내의 한국어·영어 문구, Windows 참조 좌표 오류 복구, 새 복사 취소·쓰기 실패·종료 시 완료 안내 억제·실패 후 재시도를 검증했다. 실제 동작 메서드에 Excel/clipboard 대역을 연결한 경로로 확인했으며, 현재 실행 중인 Excel·실제 clipboard와 Windows 기기는 조작하지 않았다. 변경 Python AST(구문) 검사와 `git diff --check`도 통과했다. 기존 미커밋 변경·버전·단축키·설정 기본값·출력 한도는 보존했다.
- **2026-08-08 앱 사양서 검증:** `쉽게 말하면` 주석 mapping(대응) 55/55와 요구사항 바로 아래 배치를 기계적으로 확인했다. Microsoft Word 실제 렌더 45쪽을 전수 확인해 한글 font(글꼴)·설명 상자·표·페이지 분할·6개 comment anchor(주석 앵커)의 잘림/겹침이 없음을 확인했다. DOCX 14개 표는 `tblW`·`tblInd`·`tblGrid`·`tcW`가 모두 일치했고, comment 6/6, accessibility audit(접근성 검사) high/medium/low 0/0/0, heading hierarchy(제목 계층), ZIP 무결성을 통과했다. 앱 회귀는 사양서 최초 작성 때 converter 51/51, macOS unit 128/128, Windows port 100건 중 73 pass + 27 skip(macOS host의 Windows tray·WinRT 전용)을 통과했으며, 이번 후속 작업은 문서만 수정해 앱 테스트를 다시 실행하지 않았다. 실제 Windows Excel/COM 및 최신 실제 macOS Excel 메뉴 수동 검증은 문서 작성 범위에서 실행하지 않았다.
- **2026-07-30 사용자 관점 XML 내보내기 개선 검증:** 공용 formula serializer(수식 직렬화기)·macOS Excel table/formula reader·메뉴 orchestration(오케스트레이션)·text-only clipboard writer 집중 테스트 128/128, converter 불변식 51/51, 기본 test matrix 82/82, Windows 포트 100건 중 73 pass + 27 skip(macOS에서 Windows tray·WinRT 전용 제외), 변경 Python `compileall`, `git diff --check`를 통과했다. 정상 쓰기·빈칸 보정 provenance(출처)·병합 source address(원본 주소) deduplication(중복 제거)·메뉴 예약·설정 snapshot·중복 실행·selection 재시도·새 clipboard 취소·write/read-back 실패·종료 전 취소·두 종류의 파생 수식 생략 상태를 검증했다. 4,990,000자 단일 참조를 10,000개 수식이 공유하는 적대적 모델은 0.21초에 10MB 초과를 bounded fail(제한 실패)했고 maximum resident set size(최대 상주 메모리)는 85,360,640byte였다. `NSAppleScript`의 main-thread-only(메인 스레드 전용) 제약 때문에 macOS Excel read를 위험한 background thread로 옮기지 않았다. 실제 Windows Excel/COM과 실제 macOS 메뉴의 대용량 선택 수동 검증은 실행하지 않았다.
- **2026-07-21 숫자 원문·값대입수식 최종 검증:** 공용 formula serializer(수식 직렬화기)·macOS formula reader(수식 판독기)·기존 일반 Excel→XML 회귀 86/86, 기본 test matrix 82/82, Windows 포트 89건 중 68 pass + 21 skip(macOS에서 Windows tray·WinRT 제외), 변경 Python compile(컴파일), `git diff --check`를 통과했다. 실제 macOS Excel에서 `수식_스냅샷!F10`의 `=SUM(F4:F9)`을 연속 두 snapshot으로 다시 읽어 현재 결과 `862300`, 참조값 `75000·136800·315000·72000·263500·0`, `값대입수식="=SUM({75000;136800;315000;72000;263500;0})"`가 지수 표기 없이 생성되고 clipboard text-only roundtrip(왕복)이 일치함을 확인했다. 실제 Windows Excel/COM 기기 검증은 실행하지 않았다.
- **2026-07-21 자동 검증 — 수식 direct reference(직접 참조) 값 보강:** 공용 serializer/A1 parser + macOS Excel formula reader/AppKit/AppleScript compile 55/55, 일반 Excel→XML macOS 회귀 19/19(합계 74/74), 기본 test matrix 82/82, Windows 포트 88건 중 67 pass + 21 skip(macOS에서 Windows tray·WinRT 제외), Python `compileall`, `git diff --check`를 통과했다. 같은 시트 `=C6*D6`, 다른 시트 `=C6*'단가 표'!D6`, 범위·문자열 속 가짜 주소·structured/external/dynamic/3-D reference 오인 차단, 미해결/한도 초과 partial marker(일부 표시), 참조값-only race 재시도, 참조 오류값 이름, XML escape/빈값과 기존 수식 export 출력을 검증했다. 실제 macOS Excel의 다른 시트 참조와 실제 Windows Excel/COM 수동 검증은 이번 자동 테스트 범위에서 실행하지 않았다.
- **2026-07-17 출시 후보 실기기 재검증:** 권한 허용 뒤 OS-level key event로 macOS 전역 단축키 **⌘⌃E**(수식 XML)·**⌘⌃X**(일반 XML)·**⌘⌃T**(자동 변환 토글)가 하나의 Carbon handler에서 각각 올바른 callback으로 분기하는 것을 확인했다. 실제 Excel `A3:H10` 64셀은 수식 27개·R1C1 27개·다른 시트 참조 6개를 text-only `<표범위>` XML로 보존했고, 일반 XML은 plain text+생성 marker만 남겼다. 실제 `Cmd+C` 자동 변환은 Markdown text를 보강하면서 Excel HTML·OLE 형식을 유지했다. 수식 없음·헤더만·10,001셀 초과 경로는 기존 clipboard를 보존했다. macOS 0.6.0 / build 0.6.3 App Store 후보 패키지(16MB)는 deep codesign·installer signature·sandbox/Excel Automation entitlement·bundle metadata 검증을 통과했다. Apple Distribution 서명본은 App Store 처리 전 로컬 실행할 수 없으므로 동일 build의 최종 runtime smoke test는 TestFlight 처리 후 수행한다.
- **2026-07-17 자동 검증:** macOS 전체 단위/AppKit/AppleScript compile 70/70, converter 51/51을 포함한 기본 test matrix 82/82, Windows 포트 85건 중 64 pass + 21 skip(macOS에서 Windows 전용 tray·WinRT 제외), Python `compileall`, `git diff --check`를 통과했다. 테스트 workbook도 export→re-import 후 8개 sheet·17개 사용자 시나리오·수식 보존·formula error 0건과 preview layout을 확인했다.
- **2026-07-17 실제 macOS Excel 사용자 흐름:** `Cmd+C` 없이 현재 선택을 일반 XML로 복사해 stale clipboard 대신 선택값이 들어가고, 성공 clipboard에는 plain text XML+marker만 남는 것을 확인했다. 기본·8개 병합/다단 헤더·빈칸 채우기 OFF/ON(값 빈칸 보존)·날짜/퍼센트/통화/사용자 지정 서식·앞뒤/연속 공백·literal `<br>`/실제 줄바꿈·`#DIV/0!`/`#N/A`/`#CALC!`/`#분산!` 오류·4,008셀 stable export·선택 변경 race(혼합 snapshot 없음)·10,521셀 fail-fast/clipboard 보존을 검증했다. 정확히 **10,000셀**은 두 snapshot+302,392-byte XML을 31.94초에 생성했고, 좁은 열의 `##`는 `display_overflow`로 차단했다. 별도 10,000셀 literal `##` scratch 표는 batch 경로로 두 snapshot을 45.77초에 읽고 모든 값을 보존했다. 실제 Windows 기기 검증은 이번 macOS 작업 범위에서 실행하지 않았다.
- **2026-07-16 자동 검증:** converter 49/49, macOS XML action(동작)+formula 단위 테스트 49/49, 기본 test matrix 80/80, Windows 포트 85건 중 64 pass + 21 skip(macOS에서 Windows 전용 tray·WinRT 테스트 제외), Python `compileall` 통과.
- **2026-07-16 실제 macOS Excel 사용자 흐름:** 원본 `A1:F5` 표 복사 시 HTML·OLE·DataObject가 공존하는 실제 clipboard를 재현했다. 일반 XML 변환 후에는 plain text+marker만 남았고, 새 Excel 문서 붙여넣기는 원본 표가 아닌 XML text `A1:A34`로 들어갔다. 자동 변환 직후 HTML slot이 유지되는 것도 함께 확인했다. 실제 Windows Excel/COM 수동 검증은 이번 환경에서 실행하지 못했다.
- **2026-07-16 수정 commit `ad9742f` 재검증:** macOS XML action+formula 49/49, 기본 test matrix 80/80, Windows 포트 64 pass + 21 skip, Python `compileall`을 다시 통과했다. 실제 macOS Excel에서도 native clipboard format(네이티브 클립보드 형식)이 text+marker로 교체되고, 새 문서에 원본 표 대신 XML `A1:A34`가 붙는 것을 두 번째로 확인했다. 테스트 중 코드 변경은 없었다.

### Distribution
- **2026-09-09 macOS 0.6.0 공개 배포 완료:** [GitHub v0.6.0](https://github.com/yooongZa/tabledown/releases/tag/v0.6.0)을 Latest로 공개했다. 인증 없는 공개 API와 실제 DMG·ZIP 다운로드에서 크기·SHA-256이 검증 원본과 일치했고, README 고정 다운로드 링크가 새 DMG로 연결됨을 확인했다. 기존 v0.5.0 자산은 유지됐다. App Store build 0.6.4는 최종 재조회에서도 심사 대기(`WAITING_FOR_REVIEW`)·승인 후 자동 공개(`AFTER_APPROVAL`)이며, 한국어 설명·변경 안내가 확정 원문과 일치했다. 검증 근거는 `outputs/releases/20260909-0.6.0-160512/`에 보존했다.
- **2026-09-09 macOS 0.6.0 정식 배포 준비 및 App Store 심사 제출:** 검증된 build 0.6.4를 정식 버전에 연결하고, 확정된 한국어 원문과 영어 설명을 저장·재조회했다. App Store Connect에서 `WAITING_FOR_REVIEW`와 승인 후 자동 공개(`AFTER_APPROVAL`)를 확인했다. GitHub `v0.6.0`용으로 서명·공증된 `Tabledown.dmg`(SHA-256 `7960ff780c109e65dba556e5d1eaaf3d9ed24fcdf085aa28538152036c05bb6c`)와 `Tabledown-notarized.zip`(`c4b05952f120b369e204de092691e2a28b3451de90f6638fe4ea2ffa61b2bc19`)를 준비했다. App Store 사용자 공개는 Apple 심사 승인 이후 진행된다.
- **2026-09-09 macOS 0.6.0 / TestFlight build 0.6.4 업로드:** Apple이 15:29:47 KST에 15,150,033-byte 패키지를 오류 없이 수신했다(delivery `a97de734-8627-4f4a-b278-43bace7dc10e`, SHA-256 `09b0a9819ba2ef64cd4fe121ebec4833c5d4fb438b2cc6f639816c1e06326f15`). 한국어·영어 베타 앱 설명을 값/계산을 따로 모으는 수고와 표 재정리 시간을 줄이는 편의 중심으로 저장·재조회했다. 15:35 KST에 처리 `VALID`·기존 내부 그룹 `22` 연결·`IN_BETA_TESTING`을 확인했다. 한국어·영어 변경 안내도 새 빌드에 저장한 뒤 원문과 정확히 일치함을 재조회했다. 한국어·영어 베타 설명과 변경 안내는 앱 전체의 편의를 소개한다: Excel/Sheets 표를 노트·문서로 옮기기, 마크다운 표를 Excel에서 이어서 편집하기, 복잡한 표의 제목·묶인 항목·표시값을 설명 자료로 준비하기, 평소 복사·붙여넣기를 유지하기. 수식 복사는 보조 기능으로 포함하고 한글 메모 개선은 이번 버전 소식으로 구분했다. 수정한 4개 설명 필드는 저장 뒤 원문 일치를 재확인했으며 빌드는 변경하지 않았다. 한국어 최종 설명과 변경 안내는 사용자가 확정한 “당신의 AI를 더 스마트하게 사용하세요.” 원문으로 교체했다. 단어·표기·표현을 수정하거나 추가 안내를 붙이지 않았으며, TestFlight 일반 텍스트에 맞춰 목록과 줄바꿈만 적용했다. 한국어 2개 필드의 저장값 일치를 재확인했고 영어와 build 0.6.4는 유지했다. 공개 App Store 심사 제출·GitHub Release·기존 설치 교체는 수행하지 않았다. 근거: `outputs/testflight/20260909-0.6.4-151436/`.
- **2026-09-09 AI용 간결 복사 로컬 설치 (macOS 0.6.0):** 기존 설치본과 설정을 백업하고 `app.py`·`i18n.py`·`converter/formula_export.py` 3개 소스만 반영한 후보로 `/Applications/Tabledown.app`을 교체·실행했다. Python 3.13 실행 환경·의존성·버전·기존 설정을 보존했으며, 파일 비교에서 3개 소스와 서명 파일만 변경됨을 확인했다. `codesign --verify --deep --strict`와 설치 소스 일치·실행 프로세스 확인을 통과했다. 전체 재빌드·공개 배포·원격 iMac 설치는 수행하지 않았다.
- **2026-09-09 로컬 macOS 재설치:** 기존 iMac 검증 ZIP의 Python 3.13 실행 환경·의존성·macOS 버전 0.6.0을 보존하고 `md_to_tsv.py`만 교체한 뒤 앱 서명을 갱신했다. ZIP 재추출과 설치 후 `codesign --verify --deep --strict`를 통과했으며 기존 앱·설정을 백업하고 `/Applications/Tabledown.app`을 교체·실행했다. 전체 소스 재빌드나 공개 배포는 수행하지 않았다.
- **2026-07-17: commit `2b19bf5`의 macOS 0.6.0을 TestFlight build 0.6.3으로 업로드.** 15:10에 Apple ID `6768205551`로 전송됐고 Transporter의 “앱 처리가 완료되었습니다” 상태를 통과했다. 동일 내부 tester 계정의 TestFlight 앱에도 **버전 0.6.0 / 빌드 0.6.3**과 업데이트 버튼이 노출되는 것을 확인했다. 기본 test matrix 82/82, macOS XML 집중 테스트 70/70, Windows 포트 64 pass + 21 skip, Python `compileall`, `git diff --check`를 통과했다. 16MB 패키지(SHA-256 `19ee511b9d1dd2c93195b2923289636d31d5f42dae2f801f6be8d15c02fc5e6f`)는 deep codesign·installer signature·sandbox/Excel Automation entitlement·nested Python sandbox inheritance·테스트 package 제외를 검증했다. `TABLEDOWN_BUILD=0.6.3`만 재정의했으며 macOS marketing version은 0.6.0으로 유지했다.
- **2026-07-16: macOS 0.6.0을 TestFlight build 0.6.2로 업로드.** Apple Transporter가 `6768205551` delivery를 16:53에 수신했으며 현재 App Store Connect processing(처리 중) 상태다. macOS XML action+formula 49/49와 기본 test matrix 80/80을 통과했고, 16MB App Store package의 deep codesign(심층 코드 서명)·installer signature(설치 프로그램 서명)·sandbox/Excel Automation entitlement·nested Python sandbox inheritance·테스트 package 제외·export compliance 선언을 검증했다. build number만 `TABLEDOWN_BUILD=0.6.2`로 재정의했으며 macOS marketing version 0.6.0과 Windows version은 변경하지 않았다. **이 build는 2026-07-17 일반 XML 직접 선택 수정 전 산출물이라 현재 build 0.6.3으로 대체됐다.**
- **2026-07-13: macOS 0.6.0을 TestFlight build 0.6.1로 업로드.** App Store Connect 처리와 Mac App Store signing(서명)·sandbox entitlement(샌드박스 권한) 검증을 통과했으며, 내부 테스트 그룹 `22`에 연결되어 ‘제출 준비 완료’ 상태다. 기능 단위 테스트 39건과 전체 test matrix(테스트 매트릭스) 75건을 통과했다.

## [0.5.0] - 2026-07-01

### Added
- **마크다운 자동 변환에도 ‘빈칸을 자동 채우기’ 적용 — 병합 헤더가 남긴 빈칸을 채운다.** 지금까지 Excel/Sheets 표를 마크다운으로 자동 변환할 때 병합 셀은 무조건 빈칸으로 남았다(세로 병합 `부장` 아래는 공백, 가로 병합 그룹 헤더 `1분기`는 한 칸에만). 이제 설정 ‘빈칸을 자동 채우기’(기본 꺼짐)가 켜져 있으면 마크다운 경로도 **헤더 프레임만** forward-fill 한다 — ① 그룹 헤더 밴드(colspan 라벨)를 가로로 펴고(`1분기`→`1분기 1분기 1분기`), ② 왼쪽 키 열(rowspan/그룹)을 세로로 편다(`부장`→아래로). **값(데이터) 영역의 빈칸은 그대로 보존**(전체폭 단일 *제목* 행도 제외) — XML 경로의 `forward_fill_key_columns` 와 동일한 "그룹 열만 채우고 값 열은 보존" 가드. 다단 헤더에서 리프 헤더 행이 본문으로 내려가는 평면 구조는 마크다운 표 문법상 그대로 두고(의도된 동작), **밴드의 빈칸만** 채운다. 신규 `converter/html_to_md.py:_fill_header_frame`, 회귀 테스트 4개(`markdown_fill_vertical_key_column`·`markdown_fill_horizontal_band_and_key`·`markdown_fill_keeps_value_blank`·`markdown_fill_off_keeps_blanks`). 토글 OFF(기본)면 종전과 100% 동일.
- **Windows: macOS 0.5.0 의 ‘빈칸을 자동 채우기’ 토글 포팅 (0.2.7 — macOS 패리티)**: 병합 헤더 빈칸을 채우는 로직 자체는 Windows 가 import 하는 공용 `tablemark.converter.html_to_md` 에 이미 있었고, 빠진 건 토글·설정·배선뿐이었다(Windows 엔 `fill_blanks` 옵션이 아예 없었음 — macOS 는 XML 경로에만 있었고 XML 은 macOS 전용). 이제 `conversion.py` 의 `converted_clipboard(content, fill_blanks=False)` 가 플래그를 `html_table_to_markdown`/`convert_document_tables` 로 넘기고(기본 꺼짐 → 동작 무변화, HTML 슬롯 유지 — 불변식 3), `app.py` 에 `FILL_BLANKS_KEY` + 영속 설정 `self.fill_blanks` + 체크 가능한 ‘빈칸을 자동 채우기’ 메뉴 항목(토글 뒤·언어 앞 — macOS 설정 순서와 동일) + `toggle_fill_blanks`(플립+영속+메뉴 갱신)를 추가하고, 워처가 `self.fill_blanks` 를 전달한다. `i18n.py` 에 `menu.fill_blanks`(한 "빈칸을 자동 채우기" / 영 "Auto-fill blank cells") 추가 — Windows 엔 XML 경로가 없어 "XML:" 접두 없음, 트레이 메뉴라 툴팁도 없음. 회귀 테스트: 토글 OFF 면 빈칸 유지·ON 이면 병합 키 열 채움(+HTML 유지)·라벨 번역·메뉴 포함·토글 영속.

### Changed
- **‘빈칸을 자동 채우기’ 토글을 XML·마크다운 두 경로 공통으로 통합.** 옛 라벨 "XML: 빈칸을 자동 채우기"에서 **"XML:" 을 제거**(한·영 `i18n.py`) — 하나의 설정(`fill_blanks`, `settings.py`/NSUserDefaults 영속, 기본 꺼짐)이 이제 XML 변환과 마크다운 자동 변환 양쪽의 빈칸 채우기를 함께 제어한다. 툴팁도 두 경로를 모두 언급하도록 갱신.

## [0.4.2] - 2026-06-30

### Changed
- **XML 메뉴 라벨을 ‘표를 XML로 복사’ → ‘복사한 표를 XML로 변환’ (EN: Copy table as XML → Convert copied table to XML).** 동작은 그대로(클립보드의 표를 XML 로 바꿔 클립보드에 둠)지만, ① 동사를 **‘변환’**으로 바꿔 실제 동작(표→XML 변환)을 정확히 표현하고 앱 도움말의 기존 어휘(“XML로 변환됩니다”)와 맞췄으며, ② **‘복사한 표’**로 전제조건(먼저 표를 복사해야 함 — 첫 사용자 최다 혼란)을 명시. 능동형 ‘복사**한**’은 수동형 ‘복사된’(앱이 복사한 듯 읽힘)보다 사용자의 사전 동작을 직접 가리켜 더 자연스러움. 라이브 라벨(`i18n.py` 한·영) + 도움말·빈칸채우기 툴팁의 어휘(복사→변환) + README 사용법(한·영) 일관 갱신. 4관점 카피 리뷰(한국어 문구·발견성·동작정확성·일관성) 중 3관점이 ‘변환’ 지지, 2관점이 ‘복사한’ 표현에 독립 수렴.

## [0.4.1] - 2026-06-29

### Changed
- **표→XML 전역 단축키를 ⌘⌃C → ⌘⌃X 로 변경.** X = **X**ML mnemonic 으로 더 직관적. macOS 기본 단축키(`⌃⌘Space`·`⌃⌘F`·`⌃⌘Q`·`⌃⌘D` 등)·앱 단축키와 안 겹치고, 토글 `⌘⌃T` 와도 키보드상 멀리 떨어져 오발 위험 낮음. 변환 동작 자체는 그대로(클립보드의 표→XML 복사, HTML drop). `hotkey.py`(`KEY_X = 7`, kVK_ANSI_X)·`app.py`(핫키 등록 + 메뉴 key)·도움말·회귀 테스트(`hotkey_keycodes_are_ansi_x_and_t`) 갱신. 변환·핫키 테스트 영향 없음(converter 40/40, hotkey 4/4).

## [0.4.0] - 2026-06-26

### Removed
- **유료화 전면 제거 — 앱을 완전 무료로 전환.** StoreKit IAP 래퍼(`store.py`)를 삭제하고 XML 변환의 Pro 구독 게이팅을 해제 — 이제 누구나 ‘표를 XML로 복사’와 전역 단축키 ⌘⌃C 를 제한 없이 쓴다. 기부(Consumable 3종) 메뉴·‘구매 복원’ 항목·구독 시트·구매/복원 알럿을 모두 제거하고, `settings.py` 의 `pro_active`/`pro_expires` 캐시, `i18n` 의 결제·후원·Pro 문자열, `setup.py` 의 `StoreKit` include, `app.py` 의 관련 콜백·잠금(🔒) 표시도 함께 정리. 전역 단축키(`hotkey.py`)와 XML 변환 로직 자체는 그대로 — 게이팅만 사라졌다. 클립보드 변환 불변식·테스트 영향 없음(변환 테스트 38/38).

### Changed
- **XML 표 변환 형식을 중첩 계층(v2)으로 재설계.** 0.3.0 의 평면형(`<dataset><row><cell name="…">`, 가로 그룹만 `<group>` 중첩)을 대체. 이제 **가로·세로 양방향 다단 헤더를 모두 중첩**으로 보존한다: 루트 `<표>`, 세로 상위 그룹 `<직급그룹 이름="부장">`, 행 `<행 직책="대족장">`, 가로 상위 그룹 `<열그룹 이름="1분기">`, 리프 `<열 n="1">동</열>`. 세로 키는 v1 처럼 매 행에 반복(forward-fill)하지 않고 **부모 노드로 묶는다**(트레이드오프: 행이 자기완결 레코드가 아님 — 그룹 값이 부모에만 있음). 가로 차원 이름이 표에 없으면 지어내지 않고 일반 태그(`열그룹`/`열`)로 보존. 헤더가 XML 이름 규칙에 안 맞는 열은 세로 키로 승격하지 않아 정규화 없이 무손실 roundtrip 유지. `model_to_xml`·`table_xml_to_model`·`is_table_xml` 재작성, 변환 테스트 38/38.
- **메뉴 구조 정리 (UX P2)**: 메뉴 순서를 동작(토글·XML) → ‘설정 ▸’ → 도움말·종료로 정리(첫인상은 유틸리티). 변환 토글(`enabled`)은 **의도적으로 비영속**(매 실행 켜짐 — "꺼둔 걸 잊고 고장 오인" 방지) — 정책을 CLAUDE.md "설정 영속성 정책" 에 명문화.

### Added
- **로컬 진단 — 로컬 전용 크래시 캡처 + ‘문제 신고용 로그’ (외부 전송 0줄).** 직배포 환경에서 안 보이던 실패를 **로컬 로그**로 끌어온다. 외부로 보내는 코드는 한 줄도 없어 `windows/PRIVACY.md` 의 "no network connections, no telemetry … nothing is sent to any external server" 약속을 그대로 지킨다 (DiskOUT 식 *원격* 수집은 이 약속과 충돌해 의도적으로 채택하지 않음). 신규 `tablemark/diagnostics.py`·`windows/tabledown_windows/diagnostics.py`(동형): ① `install_crash_hooks()` — `sys.excepthook` + **`threading.excepthook`**(지금까지 무음으로 사라지던 **클립보드 워처 데몬 스레드의 미포착 예외**를 포착 — 가장 핫한 실패면) + `faulthandler`(네이티브 폴트 — `enable()` 가 덤프 후 기본 핸들러로 넘겨 OS 크래시리포터(.ips)도 그대로 동작), 전부 `Tabledown.log`/`Tabledown.crash` 에만 기록. **크래시 기록은 예외 타입+프레임 위치만 남기고 예외 메시지·페이로드는 기록하지 않는다**(공유 로그 안전성). ② 메뉴 ‘문제 신고용 로그 열기’(mac·Windows) → **스크럽된**(홈경로·유저명·볼륨/드라이브명·secret 제거) `Tabledown-diagnostics.txt` 생성 후 Finder/Explorer 로 열기 — 사용자가 직접 버그리포트에 첨부, 클립보드 미접촉(워처 레이스 없음). ③ **로그 누출 하드닝**: 클립보드 변환 catch 사이트(`copy as xml failed`/`clipboard update failed`)의 `{exc}` → `{type(exc).__name__}`, `converter/table_xml.py` 의 에러 메시지에서 클립보드 파생 텍스트(파서 detail·헤더 태그명) 제거 — 공유 로그에 표 데이터가 새지 않게. 회귀 테스트 추가: converter 누출 메시지 2 + diagnostics(scrub 3·threading.excepthook 1) + i18n 키 1.
- **자동 변환 피드백 — 무반응 제거 (P0 후속).** 그동안 클립보드 자동 변환(Excel↔Markdown)은 **아무 표시 없이** 백그라운드에서 일어나, 사용자가 "변환됐다"는 걸 알 수 없고 붙여넣기 결과가 예상과 다를 때 원인이 Tabledown 인지조차 몰랐다(UX 리뷰 최상위 이슈). 이제 워처가 실제로 표를 변환하면 **메뉴바 아이콘이 0.5초간 체크 표시로 깜빡**인다(수동 XML 의 1초 플래시보다 짧게 — 매 복사마다 떠도 거슬리지 않게). 워처는 백그라운드 스레드라 `AppHelper.callAfter` 로 메인 스레드에 넘겨 아이콘을 건드린다. 변환 결과엔 `mark_generated` 가 찍혀 다음 워처 틱이 no-op 이 되므로 플래시가 무한 반복되지 않는다. 팝업·소리·시스템 알림 없음("권한 0개" 유지).
- **전역 단축키 ⌘⌃C (`hotkey.py`)**: Carbon `RegisterEventHotKey` 로 클립보드의 표를 XML 로 바로 변환 — Accessibility·Input Monitoring 등 권한 불필요("권한 0개" 유지). 등록 실패해도 메뉴 항목은 그대로 동작(graceful). (유료 게이팅 없이 누구나 사용.)
- **전역 단축키 — 자동변환 켜기/끄기 토글 (macOS ⌘⌃T · Windows Ctrl+Alt+T)**: 클립보드 자동 변환을 어느 앱에서든 키 하나로 일시정지/재개. 권한 불필요·등록 실패 시 메뉴로 graceful fallback(핫키는 액셀러레이터일 뿐). macOS 는 기존 단일 핫키(`tablemark/hotkey.py`)를 다중 핫키 매니저(`GlobalHotkeys`)로 일반화 — Carbon 핸들러 하나가 발화된 핫키 ID(`GetEventParameter`)로 ⌘⌃C/⌘⌃T 를 분기(핫키별 핸들러는 서로 이벤트를 삼키므로 금지). Windows 는 신규 `tabledown_windows/hotkey.py` — user32 `RegisterHotKey`(NULL hwnd) + 전용 메시지 루프 스레드(`MOD_NOREPEAT`), 비-Windows 에선 우아하게 degrade. 키 선택: ⌘⌃ 조합·`Ctrl+Alt` 은 흔한 시스템/앱 단축키와 안 겹치고 토글 글자는 양 플랫폼 T 로 통일. 회귀 테스트: macOS `run_hotkey_tests`(ID 분기·단일 fallback·오발 방지) + Windows `HotkeyTests`(등록/디스패치/degrade). 도움말·CLAUDE.md 갱신.
- **UX 정리 1차 — 무반응 제거 (P0, `outputs/tabledown-uxui-plan.md`):**
  - **XML 변환 성공 플래시**: ‘표를 XML로 복사’(메뉴·⌘⌃C) 성공 시 메뉴바 아이콘이 1초간 체크 표시로 바뀜 — 전역 단축키의 "성공했는지 알 수 없음" 해소. 시스템 알림 대신 아이콘 플래시인 이유: 권한 프롬프트 없이("권한 0개" 유지). (에셋 `tablemark_menu_40_check.png`, 생성기 `scripts/make_menu_icons.py`)
- **UX 정리 2차 — 첫인상 (P1):**
  - **첫 실행 환영 안내 (macOS·Windows)**: 메뉴바/트레이 전용 앱이라 설치 후 "아무 일도 안 일어난 것처럼" 보이던 문제 — 1회만 아이콘 위치 + 사용법 알럿 표시(표시 전 플래그 마킹으로 반복 방지).
  - **도움말 개선**: 타이틀에 실행 중 버전 표기(버그 제보용 — 앱에서 버전 볼 곳이 없었음), ⌘⌃C 단축키·체크 플래시 설명 추가, "GitHub 열기" 버튼.
  - **Windows 토글 명확화**: "활성화 ✓/비활성화" 라벨 교체 방식(현재 상태인지 누를 동작인지 모호) → macOS 와 같은 고정 라벨 "Tabledown 사용" + 체크마크.
  - **Windows 끔 상태 아이콘**: 변환 꺼짐을 트레이 아이콘 자체에 표시(빨간 사선 + 펀치 — macOS off 관례 이식).
  - **Windows 트레이 아이콘 선명도**: 고정 64px 소스를 Windows 가 재축소해 흐릿하던 것 → `SM_CXSMICON`(DPI 반영) 정확한 크기로 직접 렌더.
  - Windows 설정 저장을 read-modify-write JSON(`tabledown_windows/settings.py`)으로 분리 — 기존 언어 저장기는 파일 전체를 덮어써 다른 키를 소실시킬 구조였음.
- **Windows Store(MSIX) 출시 문서**: `windows/PRIVACY.md`(개인정보 처리방침 — 호스팅용 EN/KO)와 `windows/STORE_LISTING.md`(Partner Center 제출 문구 — 짧은/긴 설명·검색 키워드·`runFullTrust` 사유·심사 노트·스크린샷 가이드) 추가. 패키징 절차 자체는 기존 `windows/PACKAGING.md`. (실제 Windows 에서 full-trust MSIX 빌드 — PyInstaller → makeappx → 자체서명 — 와 frozen 앱 트레이·클립보드 변환을 검증.)
- **Windows ‘로그인 시 자동 실행’ 토글 (0.2.5 — macOS 패리티)**: 트레이 메뉴에 ‘로그인 시 자동 실행’ 체크 항목 추가(`windows/tabledown_windows/startup_task.py`). MSIX 매니페스트에 이미 선언된 `windows.startupTask`(`TaskId="TabledownStartup"`, 기본 꺼짐)를 WinRT `StartupTask` API(`winsdk`)로 켜고 끈다. 상태는 OS 의 **설정 ▸ 앱 ▸ 시작 프로그램** 에 저장(별도 JSON 그림자 없음 — macOS `login_item` 의 SMAppService 와 동형). 모든 WinRT 호출은 모듈 내부의 짧은 전용 스레드에서 돌려(`asyncio.run`) 호출자(특히 pystray 펌프 스레드)의 COM apartment·메시지 루프와 분리. 패키지 ID 가 없는 소스/개발 실행과 비-MSIX exe 에서는 `is_supported()` 가 False → 메뉴에서 항목을 숨김(graceful fallback). 사용자가 작업 관리자에서 꺼둔 경우(`disabled_by_user`)·정책 제어(`disabled_by_policy`)는 read-back 상태로 감지해 체크를 켜지 않고 안내 알림을 띄움. `winsdk` 의존성 추가 + `build_windows.ps1` 에 `--collect-all winsdk`(lazy import·native `_winrt.pyd` 라 정적 분석으로 안 잡힘 — 빠지면 토글이 조용히 사라짐).

### Fixed
- **Windows: 트레이 앱이 여러 개 실행되던 문제 — 단일 인스턴스 가드 추가 (0.2.6)**: macOS 는 LaunchServices 가 `.app` 두 번째 실행을 막아 단일 인스턴스가 공짜지만, Windows 는 아무 것도 막지 않아 **수동 실행 + 로그인 자동 실행(StartupTask), 더블클릭 중복, 크래시가 남긴 유령 프로세스**가 각각 트레이 아이콘 + 클립보드 워처를 하나씩 더 띄웠다. 워처가 둘이면 클립보드를 서로 덮어써 변환 불변식(0~4)이 깨질 수 있다. 수정: `main()` 이 앱을 만들기 전 named mutex(`CreateMutexW("Local\\TabledownSingleInstance")`)로 가드 — 첫 프로세스가 만들고, 이후 프로세스는 `ERROR_ALREADY_EXISTS` 를 보고 조용히 종료(`windows/tabledown_windows/single_instance.py`). 세션 한정(`Local\`) 이라 빠른 사용자 전환 시 사용자별 1개 허용. kernel32 접근은 함수 안으로 미뤄 비-Windows 테스트 러너에서 import 가 안 깨지게 했고(거기선 가드 없이 실행 허용), 회귀 테스트로 first/second/no-kernel 3경로 + `main()` 단축 동작 검증.
- **Windows: Excel/Sheets 표가 마크다운으로 변환 안 되던 핵심 버그 수정 (0.2.5)**: Excel·Google Sheets 는 CF_HTML 의 `StartFragment`/`EndFragment` 마커를 **`<table>` 엘리먼트 *안쪽*** 에 둔다 — 그래서 `extract_cf_html` 이 뽑은 fragment 는 표 내부(`<col>`/`<tr>`/`<td>`)뿐이고 `<table>` 여는/닫는 태그가 빠진다. 표 감지(`has_html_table`)는 `<table>` 문자열을 보므로, **실제 Excel 표를 복사하면 "표 아님"으로 판정 → 변환 없이 원본 TSV 가 그대로** 남았다(`converted_clipboard` 가 None). 웹·채팅 표(fragment 에 `<table>` 포함)와 마크다운→Excel 방향은 영향이 없어 일부만 동작해 보였고, 기존 테스트는 `<table>` 을 포함한 *이상적* HTML 만 써서 잡지 못했다. 수정: `extract_cf_html` 이 행(`<tr>`)은 있는데 `<table>` 래퍼가 없으면 `<table>…</table>` 로 감싼다(비-표 HTML 은 건드리지 않음). 실제 Windows 클립보드를 떠서 원인 확인·수정·검증, 회귀 테스트는 Excel 형식 CF_HTML(마커가 `<table>` 뒤를 가리킴)을 재현.
- **Windows 트레이 앱 시작 크래시 수정**: 언어 서브메뉴를 `lambda _icon, _item, language=code` 로 만들던 코드가 기본 인자(`language=code`)까지 포함해 인자 3개가 되어, 0/1/2 인자만 허용하는 pystray `_assert_action` 에 걸려 **매 실행 시작 즉시 `ValueError` 로 크래시**하던 문제(`windows/tabledown_windows/app.py`). 인자 2개 클로저를 돌려주는 `_language_action(code)` 팩토리로 교체. 실제 Windows 에서 트레이 앱을 처음 구동하며 발견 — 기존 테스트는 크로스플랫폼 변환 계층만 검증해 잡지 못했음.
- **Windows 도움말 창이 안 닫히던 문제 수정 (0.2.5)**: 도움말/환영 알림이 쓰는 모달 `MessageBox` 가 ① pystray 펌프 스레드에서 동기 실행돼 트레이를 막고, ② owner=NULL·foreground 권한 없음이라 활성 창 뒤로 떠서 안 보이고, 그래서 사용자가 다시 클릭하면 박스가 쌓여 “안 꺼지는” 것처럼 보이던 문제(`windows/tabledown_windows/app.py`). 전용 데몬 스레드(`_show_message_box_async`) + 단일 인스턴스 락(중복 클릭이 한 창으로 합쳐짐) + `MB_SETFOREGROUND | MB_TOPMOST`(항상 앞으로) 로 해결.

## [0.3.0] - 2026-06-08

### Added
- XML 표 변환 추가 — LLM 프롬프트에 넣기 좋은 **레코드형 + 구조 태그 XML**. 루트 `<dataset>`, 데이터 행마다 `<row>`, 값마다 `<cell name="컬럼명">값</cell>`. 다단(그룹) 헤더는 `<group name="…">` 로 **중첩**해 표의 계층을 그대로 보존. 각 값이 컬럼명을 달고 있어 모델이 잘 인식하면서, 헤더의 공백·기호·숫자에 영향받지 않고 어떤 표준 XML 파서로도 안전.
  - **표 → XML (메뉴 ‘표를 XML로 복사’)**: 현재 clipboard 의 표(HTML 표·마크다운 표·XML)를 XML 로 변환. 사용자의 **명시적 클릭** 동작이므로 text 슬롯에 XML 을 넣고 HTML 은 제거 — 어디에 붙여도 의도한 XML 이 나옴. **자동 XML→표 역변환은 두지 않음**(워처가 일반·설정 XML 을 표로 오인해 클립보드를 건드릴 위험 회피).
  - **이름은 태그가 아니라 `name=` 속성에**: 헤더는 데이터라 공백·앞자리 숫자·기호(`( ) % /`)·중복·예약어 `xml` 등 XML 이름 규칙에 안 맞는 게 흔하다. 현실의 표 표준(OOXML SpreadsheetML·HTML `<td>`·ODF) 처럼 **고정 구조 태그 + 헤더는 속성**으로 두어 태그 변형·이름충돌을 원천 제거. 한국어/CJK 도 그대로.
  - **루트는 `<dataset>`(HTML 비충돌)**: `<table>`/`<tr>` 은 진짜 HTML 태그라, 이 XML 이 HTML 로 렌더링되는 곳(브라우저·Obsidian 미리보기·리치텍스트)에 가면 표 파싱이 걸려 셀이 표 밖으로 밀려나며 **비어 보이는** 문제가 있다. `dataset`/`row`/`cell`/`group` 은 HTML 에 없는 이름이라 트리가 보존됨.
  - **병합 셀 인식 (Excel→XML 전용 `html_table_to_model`)**: Excel 의 병합 표를 XML 로 바꿀 때 마크다운을 거치지 않고 병합을 직접 처리. ① 세로 병합(rowspan) 값을 아래 행에 채워(forward-fill) 모든 행이 완전한 레코드가 되게 하고, ② 전체 열을 차지하는 상단 제목 행은 건너뛰며, ③ 2단 그룹 헤더(colspan, `<th>` 없는 실제 Excel 포함)를 평면화하지 않고 **`<group>` 으로 중첩 보존**(가로 계층). 세로 병합은 계층이 아니므로 중첩하지 않고 값만 채움. (마크다운 변환 경로는 그대로 — 병합/계층은 XML 경로에서만.)
  - **‘XML: 빈칸을 자동 채우기’ 옵션 (설정 ▸, 기본 꺼짐, `NSUserDefaults` 영속)**: 병합을 안 하고 빈칸으로 그룹을 표현한 표(직급을 그룹 첫 행에만 쓰고 아래는 비움 — 현실에서 흔함)를 표 → XML 변환할 때, **왼쪽 키 열의 빈칸만** 바로 위(세로) → 좌측(가로) 값으로 채움(병합의 rowspan→위·colspan→좌측 origin 과 같은 원리). 데이터(값) 열의 빈칸은 “진짜 없음”일 수 있어 보존(pandas·Power Query 관례). 메뉴 항목에 설명 tooltip.
  - **설정 서브메뉴**: ‘빈칸 채우기’·언어·로그인 항목을 ‘설정 ▸’ 하위로 묶어 메인 메뉴 정리.

## [0.2.4] - 2026-05-29

### Changed
- 순수 Excel/Sheets 표를 마크다운으로 변환할 때도 HTML `<table>` 슬롯을 유지하도록 통일 — 0.2.3 까지는 이 경우(Excel 표 → 마크다운 에디터)만 HTML 을 제거했으나, 그 표를 다시 Excel·Word 에 붙이면 표 형식이 깨지는 손실이 있었음. 이제 모든 표 케이스(웹표·문서·Excel 표)에서 **HTML 유지 + text 슬롯 마크다운 보강**으로 동작해, 한 번 복사로 Excel·Word 는 표 형식을, 마크다운 에디터는 마크다운을 받음. PNG/PDF/RTF 등 rendered format(렌더링 형식) 만 제거. (트레이드오프: HTML 자동변환이 켜진 마크다운 에디터는 HTML 을 우선해 리치 표로 붙일 수 있음 — 도착지 앱 정책)

## [0.2.3] - 2026-05-29

### Changed
- 표가 일부 포함된 문서(웹·채팅·Word 등) 를 붙여넣을 때, 0.2.2 의 "원본 그대로 보존" 대신 **text(일반 텍스트) 슬롯의 표 부분만 마크다운 표로 보강**하고 HTML `<table>` 슬롯은 그대로 유지하도록 변경 (`convert_document_tables`). 마크다운 에디터(Obsidian 등) 는 text 를 받아 표가 마크다운 표로 들어가고, Word·Excel 등 리치 에디터는 HTML 슬롯의 원본 `<table>` 을 받아 표 형식으로 그대로 붙음 — 양쪽 도착지를 동시에 만족. 표 외 헤딩·문단·리스트는 plain text 로 유지(마크다운 `#`·`-` 문법은 추가하지 않음). PNG/PDF/RTF 등 rendered format(렌더링 형식) 만 제거하고 HTML 은 절대 제거하지 않음

## [0.2.2] - 2026-05-29

### Fixed
- 표가 일부만 포함된 문서(웹·채팅·Word 등) 를 복사·붙여넣을 때 표만 남고 나머지 텍스트(헤딩·문단·리스트) 가 사라지던 문제 수정 — clipboard HTML 에 `<table>` 외 의미있는 콘텐츠가 있으면 '문서' 로 보고 변환을 건너뛰어 원본을 그대로 보존. Excel/Sheets 의 순수 표(표 외 콘텐츠 없음) 만 마크다운으로 변환 (`html_has_content_outside_table`)

## [0.2.1] - 2026-05-29

### Fixed
- 웹·채팅(Claude 등) 에서 복사한 표를 Excel 에 붙여넣을 때 마크다운 원문이 한 셀에 박히던 회귀 수정 — 이런 표는 clipboard 에 마크다운 text 와 HTML `<table>` 이 함께 실려오는데, 0.2.0 에서 추가된 `is_markdown_table` 의 cell count(셀 개수) 일치 검사 때문에 칸수가 어긋나면 markdown 표로 인정되지 않아 HTML 이 제거되고 마크다운으로 변환되던 문제. HTML `<table>` 이 동반된 경우 cell count 검사를 건너뛰고(`strict` 파라미터) 원본 clipboard 를 보존하도록 수정. cell count 검사는 HTML `<table>` 이 없는 순수 텍스트의 false positive 차단 용도로 유지

## [0.2.0] - 2026-05-28

### Added
- 메뉴바 아이콘에 disabled state(상태) 시각화 — 변환 OFF 시 사선(slash) 오버레이된 아이콘으로 전환되어 메뉴를 열지 않아도 ON/OFF 를 식별 가능

### Changed
- 토글 메뉴 라벨을 macOS HIG(휴먼 인터페이스 가이드라인) 컨벤션에 맞게 단일화 — "활성화 ✓" / "비활성화" 두 라벨 대신 항상 "Tabledown 사용" (en: "Use Tabledown") 한 라벨을 쓰고 NSMenuItem `state` 의 체크마크로 ON/OFF 표현. 로그인 자동 실행 항목과 언어 선택 항목도 동일 방식으로 통일
- Excel/Sheets 셀 내부 줄바꿈(Alt+Enter) 을 공백 대신 `<br>` 로 보존 — Obsidian / GitHub Flavored Markdown 에서 셀 안 줄바꿈이 그대로 렌더링됨

### Fixed
- `is_markdown_table` heuristic(휴리스틱) 의 false positive(거짓양성) 감소 — 헤더와 separator(구분선) 의 cell count(셀 개수) 가 일치할 때만 markdown 표로 판정. 두 번째 줄이 우연히 `-` 로 시작하는 일반 텍스트(예: shell 출력) 가 표로 오인되어 변환되던 케이스 차단
- Mac App Store 빌드의 nested executable(중첩 실행파일) 서명 수정 — py2app 이 번들에 넣는 `Contents/MacOS/python` 에 `application-identifier` 대신 sandbox `inherit` entitlements 를 적용. 메인 실행파일만 full entitlements 를 유지해 App Store Connect error 90885(중첩 실행파일이 application-identifier 를 가졌으나 provisioning profile 이 없음) 해결
- 동일 marketing version 재업로드 시 build number 충돌(App Store Connect error -19232) 회피 — `CFBundleVersion` 을 `TABLEDOWN_BUILD` 환경변수로 분리해, marketing version(`CFBundleShortVersionString`, `0.2.0`) 은 유지하면서 build number 만 증가 가능
- `CFBundleVersion` 형식 오류(App Store Connect error 236550) 수정 — build number 는 period(점)로 구분된 정수 최대 3개만 허용되므로 `0.2.0.1`(4개) 대신 `0.2.1`(3개) 형식 사용

## [0.1.1] - 2026-05-19

### Added
- macOS 로그인 시 자동 실행 toggle(토글)
- 메뉴 UI 한국어 / 영어 localization(로컬라이제이션)
- Mac App Store 배포용 packaging(패키징) script(스크립트) 와 privacy policy(개인정보 처리방침)
- English README
- 앱 시작 시 `NSUserDefaults` 의 stale `NSStatusItem Visible*` 키 정리 — 이전 빌드에서 아이콘 숨김 상태가 `NSUserDefaults` 에 저장되어 메뉴바에 돌아오지 않는 사용자 자동 복구
- App Store screenshot resize 유틸리티 `scripts/resize_screenshots.py` — raw screenshot 을 Mac App Store 표준 2880×1800 canvas 에 padding 처리로 맞춤

### Changed
- Mac App Store screenshot 을 실제 앱 UI capture(캡처) 로 교체 — 1차 거절(Guideline 2.3.3) 에 대응해 marketing/promotional 머티리얼을 제거하고 메뉴 드롭다운·언어 서브메뉴·변환 결과(Numbers + TextEdit) capture 로 교체

### Removed
- 메뉴바 아이콘 숨기기 메뉴 항목 — `LSUIElement` 앱에서 숨기면 종료 UI 자체가 사라지고 NSStatusItem autosave 가 visibility 를 영구 저장해 재실행으로도 복구 불가능했음

### Fixed
- Mac App Store package(패키지) validation(검증) 오류

## [0.1.0] - 2026-05-11

최초 공개 release(릴리스). Developer ID signing(개발자 ID 서명) 과 Apple notarization(애플 공증) 을 통과한 DMG 배포 시작.

### Added
- macOS menu bar 앱으로 동작하는 Tabledown 초기 버전
- Clipboard(클립보드) 감시를 통한 Excel / Google Sheets ↔ Markdown 표 자동 변환
  - Excel 표 복사 → Markdown source(마크다운 원문) 로 paste(붙여넣기)
  - Markdown 표 복사 → Excel 셀 단위로 paste
- Release hardening(릴리스 안정화): 서명·공증 빌드 파이프라인 구성
- Clipboard history(클립보드 히스토리) 앱 호환성 문서화
- Obsidian paste troubleshooting(붙여넣기 문제 해결) 가이드
- Markdown source paste 동작 문서

### Fixed
- Obsidian 에서 표 paste 시 발생하던 공백 처리 문제
- Excel 로 Markdown paste 시 HTML clipboard format(클립보드 형식) 충돌 — HTML format 을 제거하여 plain text 만 사용

[Unreleased]: https://github.com/yooongZa/tabledown/compare/v0.5.0...HEAD
[0.5.0]: https://github.com/yooongZa/tabledown/compare/v0.4.2...v0.5.0
[0.4.2]: https://github.com/yooongZa/tabledown/compare/v0.4.1...v0.4.2
[0.4.1]: https://github.com/yooongZa/tabledown/compare/v0.4.0...v0.4.1
[0.4.0]: https://github.com/yooongZa/tabledown/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/yooongZa/tabledown/compare/v0.2.4...v0.3.0
[0.2.4]: https://github.com/yooongZa/tabledown/compare/v0.2.3...v0.2.4
[0.2.3]: https://github.com/yooongZa/tabledown/compare/v0.2.2...v0.2.3
[0.2.2]: https://github.com/yooongZa/tabledown/compare/v0.2.1...v0.2.2
[0.2.1]: https://github.com/yooongZa/tabledown/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/yooongZa/tabledown/compare/v0.1.1...v0.2.0
[0.1.1]: https://github.com/yooongZa/tabledown/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/yooongZa/tabledown/releases/tag/v0.1.0
