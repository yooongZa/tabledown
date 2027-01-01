# Tabledown for Windows

Excel·Google Sheets ↔ Markdown(마크다운) 표를 복사·붙여넣기로 변환하는 Windows 트레이 앱입니다.

[프로젝트 소개](../README.md) · [English](../README.en.md) · [변경 이력](../CHANGELOG.md)

## 설치

**Windows 10/11 · x64**

[Microsoft Store](https://apps.microsoft.com/detail/9NGS4C0N2Z6L) 또는 [GitHub Windows 릴리스](https://github.com/yooongZa/tabledown/releases/tag/windows-v0.3.7)에서 받으세요.

- **ZIP:** 압축을 풀고 `Tabledown-Windows.exe`를 실행합니다. Python 설치가 필요 없습니다. EXE에는 상용 코드 서명이 없어 게시자 확인 안내가 나타날 수 있습니다.
- **자체 서명 MSIX:** 설치 시험용입니다. 릴리스의 `Tabledown-dev.cer`와 `INSTALL.txt` 안내에 따라 설치하세요. Microsoft Store 제출 패키지는 별도로 빌드합니다.

다운로드 파일은 릴리스의 `SHA256SUMS.txt`로 확인할 수 있습니다.

## Windows 0.3.7에서 표를 옮기는 방법

- **Excel 안에서 옮길 때**는 평소처럼 복사하거나 잘라내세요. Tabledown이 Excel 형식을 식별하면 클립보드를 그대로 둡니다.
- **Excel에서 노트로 보낼 때**는 범위를 선택한 뒤 트레이에서 **마크다운 복사**를 누르고 노트에 붙여넣으세요. 미리 `Ctrl+C`를 누를 필요가 없습니다. 자동 변환이 꺼져 있어도 쓸 수 있습니다.
- **Google Sheets와 웹 표**는 평소처럼 복사하면 자동으로 변환됩니다. Markdown 표 원문도 복사한 뒤 Excel에 붙여넣을 수 있습니다.

이전 버전인 0.3.6에서는 자동 변환이 Excel의 복사나 잘라내기를 취소할 수 있습니다. Excel에서 셀을 옮기기 전에 트레이의 **Tabledown 사용**을 끄고 원본에서 다시 복사하세요.

**표를 AI에 전달할 때**는 Excel 데스크톱 앱에서 제목 행과 항목명을 포함한 사각형 범위를 선택하고 아래 메뉴를 사용하세요. 먼저 `Ctrl+C`를 누를 필요가 없습니다. XML 전체를 원하는 AI에 직접 붙여넣습니다.

| 공개판 0.3.7 메뉴 | 포함되는 내용 | 단축키 |
| --- | --- | --- |
| XML 변환 복사 | 표시값·빈칸·병합 구조·출처 | `Ctrl+Alt+X` |
| 셀 값·수식·참조를 XML로 복사 | 현재 값·수식·직접 참조값·계산 상태 | `Ctrl+Alt+E` |
| AI용 간결 복사 | 수식 XML 정보를 공통 참조 목록과 추정 맥락으로 정리 | 메뉴에서 실행 |

XML 복사는 최대 **10,000셀**, 셀 값 합계 **5,000,000자**, 출력 **10MB**까지 지원합니다. 원본 셀을 수정하거나 재계산하지 않습니다. 읽는 동안 다른 내용을 복사하면 진행 중인 XML 쓰기를 취소합니다. 단축키는 Excel 창이 앞에 있을 때만 동작하며, 다른 앱이 앞에 있으면 안내만 하고 클립보드를 바꾸지 않습니다.

## Windows 0.3.9 개발판의 수식 복사 방법

마크다운과 XML을 복사할 때는 **복사 완료**가 뜬 뒤 `Ctrl+V`를 누르세요. 큰 표는 읽는 동안 진행 안내가 표시됩니다. 이때 붙여넣으면 이전 내용이 들어갈 수 있습니다. 진행·완료 안내는 편집기의 입력을 가로채지 않습니다. 일부 결과나 오류에 대한 경고가 뜨면 내용을 확인하세요.

개발판의 복사 메뉴는 ‘마크다운 복사’, ‘XML 변환 복사’, ‘수식과 계산 근거를 XML로 복사’ 세 가지입니다. Excel에서 결과 수식을 선택하고 `Ctrl+Alt+E`를 누르거나 트레이에서 ‘수식과 계산 근거를 XML로 복사’를 선택하세요. 복사가 끝나면 붙여넣은 XML 끝의 `계산흐름`에서 중간 수식, 입력값과 제목을 확인할 수 있습니다. 선택 밖이나 숨긴 시트의 내용도 들어갈 수 있으므로 공유 전에 확인하세요.

메뉴와 단축키 모두 반복 참조를 공통 목록에 한 번만 기록하는 간결 XML을 사용합니다. 공개판의 셀별 XML과 형식이 다릅니다. [계산 근거의 범위와 한도](../README.md#계산-근거가-담긴-xml-복사-방법)를 참고하세요.

## 설정과 문제 해결

Obsidian의 Markdown 표를 Excel에 붙였을 때 **셀 안의 줄바꿈이 새 행으로 나뉘면** 자동 변환을 켜고 다음 순서로 복사하세요.

1. Obsidian에서 Markdown 표 원문을 복사해 빈 메모장에 붙여넣습니다.
2. 메모장에서 표 전체를 다시 복사합니다.
3. Tabledown이 표를 변환할 때까지 잠시 기다린 뒤 Excel에 붙여넣습니다.

- **변환 켜기·끄기:** `Ctrl+Alt+T`. 아이콘에 사선이 있으면 꺼진 상태입니다. 꺼 둔 동안 복사한 내용은 다시 켜도 변환하지 않습니다.
- **그룹·분류 빈칸 채우기:** 기본 꺼짐. 자동 Markdown의 열 그룹 제목·왼쪽 분류 열과 일반 XML의 왼쪽 분류 열에 적용합니다. [자세한 적용 기준](../README.md#설정)
- **언어·로그인 시 실행:** 한국어/영어를 지원합니다. 로그인 시 실행은 설치형 MSIX에서 설정할 수 있습니다.
- **XML 복사 실패:** Excel을 하나만 실행하고 단일 사각형 범위를 선택하세요. 숫자나 날짜가 `###`로 보이면 열 너비를 늘리세요.
- **진단 로그:** 트레이의 **문제 신고용 로그 열기**를 사용하세요. 로그는 `%LOCALAPPDATA%\Tabledown\Tabledown.log`에 있습니다.

수식 XML에는 표시 서식·병합 구조를 넣지 않습니다. 현재 계산 결과를 읽으므로 Excel이 계산 중이면 결과가 달라질 수 있습니다. 지원하지 않거나 읽지 못한 참조는 ‘일부’로 표시합니다. XML 복사는 Google Sheets·LibreOffice에서 지원하지 않습니다.

## 개인정보

모든 처리는 PC 안에서 이루어지며 Tabledown이 AI 서비스나 외부 서버로 내용을 보내지 않습니다. **수식 복사에는 선택 영역 밖이나 같은 통합문서의 다른 시트에 있는 직접 A1 참조 셀 값도 포함될 수 있습니다.** 셀 값과 수식은 로그에 기록하지 않습니다.

[개인정보 처리방침](PRIVACY.md) · [문제 제보](https://github.com/yooongZa/tabledown/issues)

## 개발

<details>
<summary>실행·테스트·빌드 명령</summary>

Windows에서 Python 3.10 이상을 사용합니다. 아래는 두 빌드 워크플로와 같은 Python 3.11 예시입니다. 저장소 루트에서 시작하세요. 빌드 스크립트에는 **PowerShell 7**이 필요합니다.

```powershell
cd windows
py -3.11 -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt -r ..\requirements-test.txt
.\.venv\Scripts\python run_windows.py
```

앱을 종료한 뒤 같은 `windows` 폴더에서 Windows 전용 검사와 공통 검사를 차례로 실행합니다. 검사가 끝나면 빌드합니다.

```powershell
cd tests
..\.venv\Scripts\python -m unittest discover -v
cd ..\..
windows\.venv\Scripts\python -m unittest tests.test_markdown_roundtrip tests.test_formula_export tests.test_formula_ai_export tests.test_formula_trace_skill tests.test_native_excel_clipboard -v
windows\.venv\Scripts\python -m unittest discover -s tests -p "test_*_properties.py" -v
pwsh -File windows\build_windows.ps1
```

결과는 `windows\dist\Tabledown-Windows\`에 생성됩니다. 폴더 전체를 배포하세요. Mac에서는 [Windows 빌드 워크플로](../.github/workflows/windows-build.yml)를 실행해 산출물을 받을 수 있습니다.

[MSIX·Microsoft Store 패키징](PACKAGING.md) · [개발 지침](../AGENTS.md)

</details>
