# Tabledown

<img src="assets/generated/tablemark_app_1024.png" width="80" alt="Tabledown 아이콘">

**Mac 0.6.9에서는 Excel 표를 ⌘C로 복사하면 Markdown으로 자동 변환됩니다.** 메뉴바에 체크 표시가 뜨면 Obsidian이나 AI 대화창에 ⌘V로 붙여넣으세요. Obsidian 플러그인은 필요 없습니다.

**Excel에 다시 붙여넣을 때는 복사하거나 잘라내기 전에 ‘Tabledown 사용’(`⌘⌃T`)을 끄세요.** Mac 0.6.9에서 자동 변환 후에는 수식 대신 값만 붙거나 코드의 앞자리 0이 사라질 수 있고, 잘라내기가 취소될 수 있습니다.

Mac 0.6.7·0.6.8과 Windows 0.3.9에서는 Excel 표를 노트로 보낼 때 범위를 선택하고 **마크다운 복사**를 누르세요. Google Sheets와 웹 표는 두 플랫폼 모두 자동 변환할 수 있습니다.

**합계가 어떻게 나왔는지 궁금할 때** Mac 0.6.8·0.6.9 또는 Windows 0.3.9에서 Excel의 합계 셀을 선택하고 **수식과 계산 근거를 XML로 복사**를 누르세요. 같은 통합문서의 다른 시트까지 최대 5단계를 따라가며 수식과 참조값을 담습니다. 선택 범위 밖이나 숨긴 시트의 내용도 포함될 수 있으니 공유 전에 확인하세요.

한국어 · [English](README.en.md) · [홈페이지](https://tabledown.lazinessisthemotherof.dev/) · [Excel 사용 가이드](https://tabledown.lazinessisthemotherof.dev/guides/excel-table-to-markdown/) · [Codex용 Excel 분석 스킬 설치](#codex-excel)

[제품 명세](docs/APP_SPEC.md)에서 제품 컨셉, 사용자 흐름과 구현 조건을 확인할 수 있습니다. 8월과 9월의 Word 사양서는 당시 버전의 검토 기록입니다.

## 다운로드

아래 DMG 링크에서 [GitHub에 공개된 최신 Mac 버전](https://github.com/yooongZa/tabledown/releases/latest)을 받을 수 있습니다. 스토어와 GitHub의 버전이 다를 수 있으니 Excel 자동 변환을 사용하려면 Mac 버전이 **0.6.9**인지 확인하세요. [Windows 0.3.9](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.9)는 Excel 기본 복사와 잘라내기를 그대로 유지합니다.

| 플랫폼 | 스토어 | 직접 다운로드 |
| --- | --- | --- |
| macOS 15 이상 · Apple Silicon | [Mac App Store](https://apps.apple.com/app/id6768205551) | [DMG](https://github.com/yooongZa/tabledown/releases/latest/download/Tabledown.dmg) |
| Windows 10/11 · x64 | [Microsoft Store](https://apps.microsoft.com/detail/9NGS4C0N2Z6L) | [Windows ZIP](https://github.com/yooongZa/tabledown/releases/download/windows-v0.3.9/Tabledown-Windows-portable-0.3.9.zip) |

macOS 12~14에서는 [Mac 0.6.7](https://github.com/yooongZa/tabledown/releases/tag/v0.6.7)을 받으세요. macOS 15 이상에서 Excel 기본 복사를 자동 변환 대상에서 제외하려면 [Mac 0.6.8](https://github.com/yooongZa/tabledown/releases/tag/v0.6.8)을 선택할 수 있습니다.

Mac은 DMG를 열고 앱을 Applications(응용 프로그램)에 옮기세요. 버전별 서명·공증 및 배포 상태는 [변경 이력](CHANGELOG.md)에서 확인하세요.

Windows는 실행 중인 Tabledown을 종료한 뒤 ZIP을 풀고 `Tabledown-Windows.exe`를 실행하세요. Python이나 인증서를 따로 설치할 필요는 없습니다. 실행 파일에 상용 코드 서명이 없어 Windows에서 게시자 확인 안내가 뜰 수 있습니다. 자체 서명 MSIX 설치는 [Windows 안내](windows/README.md)를 참고하세요.

## 표를 복사하는 방법

Mac에서 자동 변환할 때는 메뉴바의 **체크 표시**를 기다리세요. 메뉴나 단축키로 마크다운이나 XML을 복사할 때는 **복사 완료**가 뜬 뒤 붙여넣으세요. 명령이 끝나기 전에 붙이면 이전 클립보드 내용이 들어갈 수 있습니다.

| 용도 | 복사 방법 |
| --- | --- |
| Excel 표 자동 변환(Mac 0.6.9) | ‘Tabledown 사용’을 켜고 2행·2열 이상인 표 하나를 복사하세요. 체크 표시가 뜨면 붙여넣으세요. |
| Excel 안에서 복사·잘라내기(Mac 0.6.9) | `⌘⌃T`로 자동 변환을 끄고 아이콘에 사선이 보이면 원본에서 복사하거나 잘라내세요. 이미 변환했다면 원본에서 다시 복사하세요. Excel에 붙여넣은 뒤 같은 단축키로 다시 켤 수 있습니다. |
| Excel 안에서 복사·잘라내기(Mac 0.6.7·0.6.8, Windows 0.3.9) | 평소처럼 복사하거나 잘라내세요. Tabledown은 Excel 복사본을 식별하면 클립보드를 그대로 둡니다. |
| Excel 표를 메뉴에서 마크다운으로 복사 | 범위를 선택하고 Mac 메뉴바 또는 Windows 트레이에서 **마크다운 복사**를 누르세요. 미리 복사할 필요가 없습니다. 자동 변환을 꺼도 사용할 수 있습니다. |
| Google Sheets·웹 표를 Markdown으로 전달 | 표를 복사한 뒤 변환되면 붙여넣으세요. 대상 앱이 HTML을 우선하면 일반 텍스트로 붙여넣으세요. |
| Markdown을 Excel로 가져오기 | Markdown 표 원문을 복사하고 잠시 기다린 뒤 Excel의 첫 셀에 붙여넣으세요. |

**이전 버전 사용 시** Mac 0.6.6과 Windows 0.3.6에서는 자동 변환이 Excel의 복사·잘라내기를 취소하거나 수식을 고정값으로 바꿀 수 있습니다. 셀을 옮기기 전에 ‘Tabledown 사용’을 끄고 원본에서 다시 복사하세요.

**Windows에서 Obsidian 표를 Excel로 다시 옮길 때** 셀 안의 줄바꿈이 새 행으로 붙을 수 있습니다. 자동 변환을 켠 뒤 Obsidian의 Markdown 표 원문을 빈 메모장에 붙이세요. 메모장에서 표 전체를 다시 복사하고 잠시 기다린 뒤 Excel에 붙여넣으세요.

## Excel 표를 AI에 전달하기

Excel 데스크톱 앱에서 **제목 행과 항목명을 포함한 사각형 영역**을 선택한 뒤 XML 복사 메뉴나 단축키를 사용하세요. 자동 변환을 꺼도 되고 미리 복사할 필요가 없습니다. 생성된 XML 전체를 원하는 AI에 직접 붙여넣습니다.

예를 들어 정산 시트의 수식이 매출 시트의 `B2`를 직접 참조하면, 수식 XML에 매출 시트의 `B2` 값도 담깁니다. AI에 붙여넣기 전에 참조값을 확인하세요.

| 복사할 정보 | 포함되는 내용 | Mac | Windows |
| --- | --- | --- | --- |
| 일반 XML | 화면에 표시된 값·빈칸·병합 구조·출처 | `⌘⌃X` | `Ctrl+Alt+X` |
| 수식 XML | 현재 값·수식·참조값·계산 상태·계산 근거 | `⌃,` (Control과 쉼표) | `Ctrl+Alt+E` |

Mac 0.6.8·0.6.9와 Windows 0.3.9는 [수식과 계산 근거를 함께 복사](#계산-근거가-담긴-xml-복사-방법)합니다. 같은 통합문서에서 최대 5단계까지 추적합니다. Mac 0.6.7의 **수식 포함 XML 변환 복사**는 수식이 직접 참조한 값까지만 복사합니다. 선택 범위 밖이나 숨긴 시트의 값·수식·제목이 포함될 수 있으니 공유 전에 확인하세요.

XML 복사는 최대 **10,000셀**, 셀 값 합계 **5,000,000자**, 출력 **10MB**까지 지원합니다. 수식 XML은 Excel의 현재 값을 읽으며 재계산하지 않습니다. 표시 서식·병합 구조가 필요하면 일반 XML을 사용하세요. 지원하지 않거나 읽지 못한 참조는 결과에 ‘일부’로 표시합니다.

<a id="codex-excel"></a>

### Codex용 Excel 분석 스킬 설치

Codex에 아래 문장을 한 번 보내세요. Python 3.10 이상이 필요합니다. 설치할 때 스킬 폴더 안에 전용 Python 환경을 만듭니다. 데스크톱 앱과 Agensi 계정은 필요 없습니다.

```text
$skill-installer 스킬로 아래 주소의 스킬을 설치하고, 설치된 폴더의 scripts/setup.py를 Python 3.10 이상으로 실행해 줘.
https://github.com/yooongZa/tabledown/tree/main/skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown
```

이미 설치했다면 버전에 따라 업데이트하세요.

- 1.3.0과 1.3.1은 폴더 이름이 그대로입니다. Codex에 “위 주소의 1.3.2와 설치본을 비교하고, 직접 수정한 부분과 `.venv`는 보존하면서 `SKILL.md`와 `scripts/export.py`를 업데이트해 줘”라고 요청하세요.
- 1.2.0은 위 주소로 새 스킬을 설치하세요. 이전 스킬은 `tabledown-excel-analysis`라는 이름으로 남습니다. 새 스킬만 쓰려면 설치를 확인한 뒤 Codex에서 이전 스킬을 끄세요.

새 대화에 `.xlsx`나 `.xlsm` 파일을 첨부하고 궁금한 내용을 물어보세요.

- 작년보다 매출이 가장 많이 늘어난 품목은 뭐야? 올해 합계는 어떻게 계산했어?
- 안전 재고에 못 미치는 지점별로 몇 개씩 더 보내야 해? 모두 몇 개야?
- 디자인팀 근무시간 합계는 어떤 수식으로 계산해? 결과도 파일에 저장돼 있어?

Codex가 이 스킬을 선택하면 시트 목록과 머리글에서 필요한 범위를 찾습니다. 값은 Markdown 표로 읽고 수식과 저장값은 XML로 확인합니다. 답변에서 근거가 된 시트와 범위를 확인할 수 있습니다.

Codex가 다른 도구를 선택할 수도 있습니다. 이 스킬을 지정하려면 질문 앞에 `$analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown`를 붙이세요. Agensi를 연결한 에이전트에서는 [무료 Tabledown Export](https://www.agensi.io/skills/tabledown-excel-to-markdown-and-formula-xml)를 불러와 사용할 수 있습니다.

Codex CLI에서 다른 도구가 자주 선택되면 `codex -c features.omit_skill_descriptions=false`로 새 세션을 시작해 보세요. [Codex CLI의 기본 설정](https://developers.openai.com/codex/skills/#skill-descriptions-in-codex-cli)에서는 모델이 먼저 스킬 이름과 경로만 봅니다. 이 옵션은 해당 세션에서 다른 스킬의 설명도 함께 보여 줍니다. 모델의 선택은 달라질 수 있습니다.

시트와 범위를 지정하면 해당 범위의 결과만 모델에 전달합니다. 예를 들어 “주문.xlsx의 매출 시트 A1:D5를 Markdown 표로 바꾸고 D5의 수식은 XML로 내보내 줘”라고 요청하세요. Google Sheets는 행을 붙여넣거나 CSV·TSV로 내보내 전달하세요.

탭으로 나눈 표를 대화에 붙여넣으면 따옴표와 행 구분을 그대로 유지합니다. 따옴표 안의 줄바꿈이 한 셀에 속한다면 “따옴표로 묶은 여러 줄을 한 셀로 읽어 줘”라고 알려 주세요. Markdown에 보이는 `&#32;`는 셀의 공백을 보존하는 표시입니다.

스크립트는 에이전트의 실행 환경에서 파일을 엽니다. 모델이 표 전체를 대화에 넣지 않고도 분석할 수 있습니다. 선택한 범위에는 숨긴 셀이 포함되며 XML에는 파일명과 수식이 남습니다. 수식을 다시 계산하지 않으므로 저장값이 오래됐거나 없을 수 있습니다. [스킬 사용 지침](skills/analyze-xlsx-spreadsheet-data-and-formulas-with-tabledown/SKILL.md)과 [지원 범위 및 실행 환경](docs/APP_SPEC.md#ai-에이전트의-excel-분석과-표-변환)을 참고하세요.

### 여러 시트의 계산 근거 추적

별도 [Codex 스킬](skills/tabledown-formula-trace/SKILL.md)에 저장된 `.xlsx`·`.xlsm` 파일을 지정하고 “최종 정산!D5 금액이 나온 과정을 입력 셀까지 설명해 줘”처럼 요청하세요. “요율!B2를 바꾸면 어떤 셀이 영향을 받아?”처럼 반대로도 추적할 수 있습니다.

복사한 뒤 이상한 행이 있다면 “매출!D2:D7에서 수식이 빠졌거나 다른 행을 참조하는 곳을 찾아 줘”라고 요청하세요. 앞뒤 수식과 비교할 수 있는 셀을 표시합니다. HTML 보고서에서는 셀을 눌러 수식과 입력값을 따라갈 수 있습니다.

파일 대신 수식 XML을 전달할 수도 있습니다. 직접 참조값에서 경로가 끊기면 해당 셀의 수식 XML을 같은 통합문서에서 추가로 내보내세요. 값이 충돌하는 XML은 합치지 않습니다. 스킬은 앱과 별도로 설치합니다.

### 계산 근거가 담긴 XML 복사 방법

Mac 0.6.8·0.6.9와 Windows 0.3.9의 복사 메뉴는 ‘마크다운 복사’, ‘XML 변환 복사’, ‘수식과 계산 근거를 XML로 복사’ 세 가지입니다. 수식 복사는 직접 참조값과 그 값을 계산한 과정을 함께 담습니다.

1. Excel에서 계산이 끝나면 결과 수식이 있는 셀이나 범위를 선택하세요. 계산 근거는 한 번만 추적하므로 복사가 끝날 때까지 파일을 편집하지 마세요.
2. Mac 메뉴바 또는 Windows 트레이에서 ‘수식과 계산 근거를 XML로 복사’를 선택하세요. Excel이 앞에 있으면 Mac은 `⌃,`, Windows는 `Ctrl+Alt+E`로 같은 결과를 얻을 수 있습니다.
3. Mac과 Windows 모두 **복사 완료**가 뜰 때까지 기다리세요. 다른 앱으로 옮겨도 안내창을 닫을 필요가 없습니다. 복사 중에 붙여넣으면 이전 내용이 들어갈 수 있습니다. 일부 값이 빠졌다는 안내가 뜨면 해당 범위를 확인하세요.
4. 텍스트 편집기나 AI 입력창에 붙여넣으세요. XML 끝의 `계산흐름`에서 수식과 입력 셀을 확인할 수 있습니다.

같은 파일에서 최대 5단계, 기준 셀을 포함해 200셀까지 추적합니다. 기간·항목·단위는 주변 셀에서 추정하고 출처 주소를 남깁니다. 다른 월을 참조하면 확인할 두 셀을 표시합니다.

Windows 0.3.9에서 `Ctrl+Alt+E`를 누르면 공통 참조 목록과 `계산흐름`을 담은 간결 XML이 복사됩니다. 셀별 XML을 읽는 프로그램에 전달한다면 형식을 먼저 확인하세요.

금액과 비율이 나란히 있으면 Excel에서 확인한 백분율 서식을 별도로 기록합니다. 25%는 `값="0.25" 표시단위="%"`로 전달합니다.

별도 스킬에는 “`$tabledown-formula-trace`로 이 파일에서 외부몰 7월 예산을 찾아 수량과 단가가 어느 셀에서 왔는지 설명해 줘”라고 요청하세요. 파일 대신 위 XML을 전달해도 됩니다. 큰 XLSX·XLSM에서는 필요한 시트를 읽습니다. XLSB에는 [추가 설정](skills/tabledown-formula-trace/SKILL.md)이 필요합니다. 저장된 수식 결과가 최신인지는 Excel에서 확인하세요.

앱에서 선택한 범위를 그대로 조사하려면 “보고!B2:D7에서 수식의 계산 근거를 추적해 줘”라고 요청하세요. 스킬은 `--selection '보고!B2:D7' --xml`로 수식만 골라 추적합니다. 수식이 참조한 숫자는 입력값으로 남습니다.

## 설정

- **변환 켜기·끄기** — Mac `⌘⌃T`, Windows `Ctrl+Alt+T`. 아이콘에 사선이 보이면 꺼진 상태입니다. 앱을 다시 실행하면 자동 변환이 켜집니다.
- **그룹·분류 빈칸 채우기:** 기본값은 꺼짐입니다. 자동 Markdown에서는 병합된 열 그룹 제목과 왼쪽 분류 열을, 일반 XML에서는 왼쪽 분류 열을 채웁니다. 원본 Excel·HTML과 수식 XML은 바꾸지 않습니다.
- **언어·자동 실행:** 한국어/영어와 로그인 시 실행을 설정할 수 있습니다. Windows 자동 실행은 설치형 MSIX에서 지원합니다.

<details>
<summary>빈칸 채우기의 적용 기준</summary>

분류 열은 왼쪽부터 처음으로 빈칸 없는 본문 열의 앞까지로 추정합니다. 자동 Markdown은 열 그룹 제목을 가로로, 분류 열을 세로로 채웁니다. 일반 XML은 분류 열을 위쪽 값으로 채운 뒤 남은 빈칸을 왼쪽 값으로 채웁니다. 본문에서 그 열과 오른쪽 열의 빈칸은 유지하며, 일반 XML에는 채운 셀의 원본 A1 주소를 기록합니다.

</details>

## 문제가 생기면

- **Obsidian에 빈 표와 본문이 따로 붙는 경우** — Mac 0.6.9에서 체크 표시 전에 붙여넣으면 Excel의 원본 표가 들어갈 수 있습니다. 붙여넣기를 취소하고 체크 표시가 뜬 뒤 다시 붙여넣으세요. 체크 표시가 뜨지 않으면 Excel에서 범위를 선택하고 **마크다운 복사**를 사용하세요.
- **XML을 복사할 수 없는 경우:** Excel의 단일 사각형 범위를 선택하세요. Mac에서 권한 요청이 나오면 Automation(자동화) 설정에서 Tabledown의 Excel 접근을 허용하세요. 기본 표 변환에는 손쉬운 사용·입력 모니터링 권한이 필요 없습니다.
- **큰 표가 오래 걸리거나 `###`가 보이는 경우:** 범위를 나누거나 Excel 열 너비를 늘리세요. Mac의 큰 선택 영역은 수십 초가 걸릴 수 있습니다.

Markdown은 색상·글꼴·병합 모양을 표현하지 못합니다. XML 복사는 Excel 데스크톱 전용이며 Google Sheets·LibreOffice에서는 사용할 수 없습니다.

### Mac에서 Excel을 열어도 연결되지 않을 때

Mac 0.6.8·0.6.9에서 메뉴나 단축키로 복사할 때 Excel에 연결되지 않으면 처음 한 번만 연결을 승인하세요. 별도로 스크립트를 내려받거나 폴더에 넣을 필요가 없습니다. Mac 0.6.7에는 이 메뉴가 없습니다. 자동 변환에는 이 설정이 필요 없습니다.

1. Excel이 열려 있는데 직접 연결할 수 없다는 안내가 뜨면 **Excel 연결 설정…**을 누르세요. 메뉴 막대의 **Tabledown → 설정 → Excel 연결…**에서도 같은 창을 열 수 있습니다.
2. 파일 이름과 위치를 그대로 두고 **승인 및 저장**을 누르세요. 이 Mac에 Excel 읽기용 AppleScript 파일 한 개가 저장됩니다. **스크립트 원문 보기**로 내용을 먼저 확인할 수 있습니다. macOS가 Excel 접근을 요청하면 내용을 확인하고 허용하세요.
3. 메뉴 막대에 **Excel 연결됨**이 보이면 Excel에서 셀을 선택하고 평소 쓰던 메뉴나 단축키로 복사하세요.

이미 저장한 파일로 다시 연결하려면 파일을 확인하고 **확인 후 연결**을 누르세요. 파일이 미리 선택되지 않았다면 목록에서 직접 고르세요. 내용이 바뀐 파일은 신뢰할 수 있을 때만 선택하세요. **기본 연결로 복귀**를 누르면 파일은 남고 연결 설정만 지워집니다. [기존 읽기 파일의 호환 조건](docs/development-reference.md#excel-reader)

메뉴의 **문제 신고용 로그 열기**에서 진단 정보를 확인할 수 있습니다. [문제 제보](https://github.com/yooongZa/tabledown/issues) · [변경 이력과 검증 기록](CHANGELOG.md)

## 개인정보 처리방침

모든 변환은 기기 안에서 처리합니다. Tabledown은 개인정보를 수집·판매·공유하지 않으며 계정, 광고, 사용량 추적, 외부 서버 전송 기능이 없습니다.

Mac에서 승인한 스크립트는 앱의 샌드박스 밖에서 사용자 권한으로 실행됩니다. 연결을 확인하거나 Tabledown 메뉴·단축키로 복사를 요청할 때만 실행됩니다. Tabledown에서 저장하는 스크립트에는 통합문서 내용이 들어 있지 않습니다. 다른 시트의 값도 읽을 수 있지만 통합문서를 수정하거나 데이터를 전송하지 않습니다. 앱은 승인한 파일 이름과 변경 확인용 지문(SHA-256)을 Mac에 저장합니다. 별도로 준비한 스크립트는 실행 전에 내용을 확인하세요.

자동 변환은 현재 클립보드를 읽고 같은 클립보드에 결과를 기록합니다. XML 복사와 ‘마크다운 복사’는 선택한 Excel 셀을 읽습니다. 수식 복사는 선택 밖이나 다른 시트에서 직접 참조한 값도 담습니다. 수식 메뉴와 단축키 모두 선택 밖과 숨긴 시트의 중간 수식·값·제목도 포함될 수 있습니다. 공유 전에 내용을 확인하세요. 앱은 외부 통합문서를 열지 않습니다.

별도 스킬의 분석 도구는 지정한 파일을 로컬에서 읽습니다. 분석 결과에는 셀 값과 수식이 들어갈 수 있습니다. AI 대화에 공유할 범위를 먼저 확인하세요.

셀 값과 수식은 진단 로그에 기록하지 않습니다. Mac의 로컬 로그는 `~/Library/Logs/Tabledown.log`에 저장되며 직접 삭제할 수 있습니다. [Windows 개인정보 처리방침](windows/PRIVACY.md)

<details>
<summary>개발자 안내</summary>

Mac에서 Python 3.10 이상으로 저장소 루트에서 실행합니다.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python run.py
```

앱 코드는 `tablemark/`, 공유 변환 로직은 `tablemark/converter/`, Windows 앱은 `windows/`에 있습니다.

[XML 형식](docs/xml-format-spec.md) · [개발·테스트·배포 지침](AGENTS.md) · [Mac 빌드](scripts/build_release.sh) · [Windows 개발·빌드](windows/README.md#개발)

</details>

[MIT License](LICENSE)
