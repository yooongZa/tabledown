# Tabledown — Microsoft Store Listing (Partner Center 제출용 문구)

Tabledown 0.3.9의 한국어와 영어 소개, 업데이트 내용, 심사용 테스트 안내를 아래에 정리했다. 다음 버전에서는 바뀐 사용자 흐름과 두 언어의 메뉴 이름을 확인한 후 해당 항목을 갱신한다.

---

## Product name
`Tabledown`

## Category
Productivity (생산성)

## Age rating
3+ / Everyone — 사용자 생성 콘텐츠 없음, 네트워크 없음, 광고 없음.

---

## Short description (≤ ~100 chars)

**EN** Copy Excel selections as Markdown or XML. Convert Google Sheets tables automatically.

**KO** Excel에서 선택한 표를 마크다운이나 XML로 복사하고 구글 시트 표를 자동으로 변환하세요.

---

## Description

**EN**
```
Tabledown runs in the Windows system tray. Select a range in desktop Excel and choose a command without pressing Ctrl+C first.

• Copy Markdown puts the displayed values and line breaks in a table for your notes or chat.
• Copy as XML (Ctrl+Alt+X) includes blank cells, merged ranges and source addresses.
• Copy formulas and inputs as XML (Ctrl+Alt+E) follows up to five levels of inputs in the same workbook. Review the XML before sharing. It may include values, formulas and headings outside the selection, even on hidden sheets.

Wait for Copied before pasting. You can still copy and cut cells normally within Excel. Tables from Google Sheets and the web convert automatically. Copy a Markdown table as plain text to paste it back into a spreadsheet.

Switch between English and Korean from the tray. Conversion runs on your PC. No account, ads or telemetry.
```

**KO**
```
Tabledown은 Windows 트레이에서 실행됩니다. 데스크톱 Excel에서 범위를 선택하고 트레이 메뉴에서 원하는 방식으로 복사하세요. 미리 Ctrl+C를 누를 필요가 없습니다.

• 마크다운 복사로 셀에 보이는 값과 줄바꿈을 노트나 대화창에 옮길 수 있습니다.
• XML 변환 복사(Ctrl+Alt+X)는 빈칸, 병합 범위와 셀 주소까지 담습니다.
• 수식과 계산 근거를 XML로 복사(Ctrl+Alt+E)는 같은 통합문서에서 계산에 쓰인 값을 최대 5단계까지 추적합니다. 선택 범위 밖이나 숨긴 시트의 값, 수식, 제목도 포함될 수 있으니 공유 전에 확인하세요.

‘복사 완료’가 뜨면 붙여넣으세요. Excel 안에서는 평소처럼 복사하거나 잘라내면 됩니다. Google Sheets와 웹 표는 복사하면 자동으로 변환됩니다. 마크다운 표 원문을 복사해 스프레드시트에 붙여넣을 수도 있습니다.

한국어와 영어를 지원합니다. 변환은 PC에서 처리하며 로그인, 광고, 사용 추적이 없습니다.
```

---

## Search terms / keywords
`excel to markdown`, `csv to markdown`, `markdown table`, `clipboard`, `tray`,
`obsidian`, `google sheets`, `paste table`, `convert table`

---

## What's new (0.3.9)

**EN** Copy formulas and inputs as XML now traces up to five levels in the same workbook. Large tables copy faster. The progress and Copied messages leave your editor in focus. Wait for Copied before you paste.

**KO** ‘수식과 계산 근거를 XML로 복사’로 같은 통합문서에서 계산에 쓰인 값을 최대 5단계까지 확인할 수 있습니다. 큰 표를 더 빠르게 복사하고, 복사 중에도 편집기에서 계속 입력할 수 있습니다. ‘복사 완료’가 뜨면 붙여넣으세요.

---

## 심사용 테스트 안내

Partner Center의 **Additional Testing Information → Notes for Certification**에 아래 내용을 입력하고 **Save description**을 선택한다.

```
Tabledown is a Windows tray utility. It needs full trust to monitor and update the clipboard using Win32 APIs, register hotkeys and read the active desktop Excel selection via COM. Conversion is local. No account, telemetry or network access is required.

1. Launch Tabledown and find its table icon in the notification area. If Excel is unavailable, copy a web table with at least two rows and two columns and paste into Notepad to test automatic Markdown conversion.
2. In desktop Microsoft Excel enter Quantity, Subtotal and Total in A1, B1 and C1. Enter 2 in A2, =A2*3 in B2 and =B2+1 in C2. Select A1:C2. Right-click the tray icon and choose Copy Markdown. Wait for Copied, then paste into Notepad. No Ctrl+C is needed.
3. Select A1:C2 and choose Copy as XML (Ctrl+Alt+X in Excel). Wait for Copied and paste into Notepad to see displayed values and addresses.
4. Select C2 and choose Copy formulas and inputs as XML (Ctrl+Alt+E in Excel). Wait for Copied and paste into Notepad. The XML contains the formula and its inputs. References may include cells on other sheets of the same workbook.
5. Normal Excel copy and cut preserve formulas within Excel. The tray menu lets you switch between English and Korean and pause automatic conversion.
```

## restricted capability 사유 (runFullTrust)
위 Notes 의 첫 문단을 그대로 사용. `runFullTrust` 는 거절 사유가 아니지만 심사가
길어질 수 있으므로 사유를 명확히 적는다.

---

## Privacy policy URL (필수)
클립보드를 읽는 앱이라 **필수**. 다음 중 하나를 사용:
- `https://github.com/yooongZa/tabledown/blob/main/windows/PRIVACY.md` (저장소에 추가한 파일)
- 또는 GitHub Pages 로 호스팅한 URL

> ⚠️ 제출 전 `windows/PRIVACY.md` 를 `main` 에 push 해서 위 링크가 실제로 열려야 한다.

---

## Screenshots (1~9장, 권장 1366×768 이상)
- 트레이 아이콘 + 우클릭 메뉴(Tabledown 사용 / 언어 / 도움말 / 종료)
- Excel 표 복사 → 마크다운 에디터에 마크다운 표로 붙은 화면 (before/after)
- 마크다운 표 복사 → Excel 셀에 분리되어 붙은 화면
- (참고) macOS 판 비교 스크린샷 `assets/tabledown-paste-comparison.png` 의 구도를 재활용 가능
