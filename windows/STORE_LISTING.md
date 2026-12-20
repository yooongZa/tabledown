# Tabledown — Microsoft Store Listing (Partner Center 제출용 문구)

Tabledown 0.3.7의 한국어와 영어 소개, 업데이트 내용, 심사용 테스트 안내를 아래에 정리했다. 다음 버전에서는 바뀐 사용자 흐름과 두 언어의 메뉴 이름을 확인한 후 해당 항목을 갱신한다.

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
Tabledown runs in the Windows system tray. Choose what you want to share from Excel or copy tables from Google Sheets and the web.

• To keep formulas when moving cells in Excel, copy and cut as usual.
• To paste displayed values into notes or a chat, select a range in Excel and choose Copy Markdown from the tray. You can use this command even when automatic conversion is paused.
• To share calculations, select a range with formulas and choose Copy cell values, formulas, and references as XML or Copy compact XML for AI. The XML can include directly referenced values outside the selection and on other sheets in the same workbook. Review the contents before sharing.
• Copy a Google Sheets or web table to convert it automatically. Copy Markdown source to paste a table back into a spreadsheet.

Switch between English and Korean from the tray. Conversion runs on your PC. No account, ads or telemetry.
```

**KO**
```
Tabledown은 Windows 트레이에서 실행됩니다. Excel 표를 옮길 때는 수식을 그대로 유지하고, 노트나 AI에 보낼 때는 필요한 정보를 골라 복사할 수 있습니다.

• Excel에서 셀을 옮길 때는 평소처럼 복사하거나 잘라내세요.
• 노트나 대화창에 표를 보낼 때는 Excel에서 범위를 선택하고 트레이에서 ‘마크다운 복사’를 누르세요. 자동 변환을 꺼도 쓸 수 있습니다.
• 계산 근거가 필요하면 수식이 있는 범위를 선택하고 ‘셀 값·수식·참조를 XML로 복사’ 또는 ‘AI용 간결 복사’를 누르세요. 선택 밖이나 같은 파일의 다른 시트에서 직접 참조한 값도 포함될 수 있으므로 공유 전에 내용을 확인하세요.
• 구글 시트와 웹 표는 복사하면 자동으로 변환됩니다. 마크다운 표 원문을 복사해서 스프레드시트로 다시 옮길 수도 있습니다.

한국어와 영어를 지원합니다. 변환은 PC에서 처리하며 로그인, 광고, 사용 추적이 없습니다.
```

---

## Search terms / keywords
`excel to markdown`, `csv to markdown`, `markdown table`, `clipboard`, `tray`,
`obsidian`, `google sheets`, `paste table`, `convert table`

---

## What's new (0.3.7)

**EN** Excel copy and cut now keep formulas intact. To paste displayed values into a note or chat, select the range in Excel and choose Copy Markdown in the tray. Google Sheets and web tables still convert automatically.

**KO** Excel에서 복사하거나 잘라낼 때 수식이 유지되도록 개선했습니다. 노트나 대화창에 표를 보낼 때는 Excel에서 범위를 선택한 뒤 트레이에서 ‘마크다운 복사’를 누르세요. 구글 시트와 웹 표는 계속 자동으로 변환됩니다.

---

## 심사용 테스트 안내

Partner Center의 **Additional Testing Information → Notes for Certification**에 아래 내용을 입력하고 **Save description**을 선택한다.

```
Tabledown is a Windows tray utility. It needs full trust to read and write the system clipboard with Win32 APIs while another application has focus. Conversion is local, with no telemetry or network calls. No account is required.

1. Launch Tabledown and locate its table icon in the notification area.
2. In desktop Microsoft Excel, select a rectangular range with headers and data. Right-click the Tabledown tray icon, choose Copy Markdown, and paste into Notepad. You do not need to press Ctrl+C first. Regular Excel copy and cut should preserve formulas when pasting within Excel.
3. Select a range containing a formula and choose Copy cell values, formulas, and references as XML in the tray. Paste into Notepad. The XML can include values referenced on other sheets of the same workbook.
4. To check automatic conversion, copy a table with at least two rows and two columns from a web page and paste into Notepad. The tray menu lets you turn conversion on or off and switch languages.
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
