# Tabledown — Privacy Policy / 개인정보 처리방침

_Last updated: 2026-12-28_

Tabledown is a Windows tray utility that converts spreadsheet tables (Excel /
Google Sheets) to Markdown — and Markdown tables back into a
spreadsheet-pasteable format — by watching the system clipboard.

## English

**Tabledown does not collect, store, sell, or share any personal data.**

- The app reads the current contents of the Windows clipboard locally and, when
  it detects a table, writes the converted text/HTML formats back to the **same
  clipboard**. All conversion happens **on your PC**; nothing is sent to any
  external server.
- Tabledown 0.3.7 and later leave recognized native Excel copies and cuts untouched. **Copy Markdown** reads the displayed values and merges of the selected Excel range on your PC and writes Markdown and HTML to the clipboard.
- When you choose **Copy as XML**, the app reads the current Excel selection's displayed values, blank cells, merge ranges and source addresses locally, then writes XML to the clipboard. It does not read a previously copied table as a substitute.
- In the public 0.3.7 release, when you choose Copy cell values, formulas, and references as XML or Copy compact XML for AI, the app locally
  reads cell values, blanks, formula text, and addresses from the current
  Microsoft Excel selection, plus current values from direct static A1 references
  in the same workbook, and writes XML to the same clipboard. Cell values and
  formulas are never written to the diagnostic log or sent to any server.
- In the 0.3.9 development build, both Copy formulas and inputs as XML and Ctrl+Alt+E copy the selected values, formulas and direct references and trace up to five levels of inputs in the same workbook. The app examines nearby rows and columns for headings. The XML can include intermediate values, formulas, headings and their addresses outside the selection, including hidden sheets. Review the XML before sharing it.
- Tabledown has **no network connections, no telemetry, no analytics, no ads, no
  account sign-in, and no access** to your location, contacts or photos.
- The separate formula analysis skill is not bundled with the tray app. Its local script reads the workbook or XML you specify. Saved reports may include cell values and formulas.
- A local diagnostic log is written only to
  `%LOCALAPPDATA%\Tabledown\Tabledown.log` to help confirm the app is working.
  It records short status messages (e.g. "clipboard formats updated") — **not**
  the full clipboard contents — never leaves your device, and you can delete it
  at any time.
- User settings (language, first-run flag and blank filling) are
  stored locally in `%APPDATA%\Tabledown\settings.json`.

Because clipboard conversion must run in the background, the app uses the
`runFullTrust` capability and the Win32 clipboard APIs. This is required for
passive background conversion; the UWP clipboard API only permits clipboard
access while the app window has focus. No clipboard data is transmitted off the
device under any circumstance.

Contact: <sukmack@gmail.com>

## 한국어

**Tabledown은 사용자의 개인정보를 수집·저장·판매·공유하지 않습니다.**

- 앱은 Windows 클립보드의 현재 내용을 로컬에서 읽고, 표를 감지하면 변환한
  text/HTML 형식을 **같은 클립보드**에 다시 기록합니다. 모든 변환은 **사용자의 PC
  안에서만** 처리되며 외부 서버로 전송되지 않습니다.
- 0.3.7부터는 Excel의 일반 복사·잘라내기를 식별하면 클립보드를 그대로 둡니다. **‘마크다운 복사’**를 선택하면 현재 Excel 선택 영역의 표시값과 병합 범위를 PC에서 읽어 Markdown과 HTML을 클립보드에 씁니다.
- **‘XML 변환 복사’** 를 실행하면 현재 Excel 선택 영역의 표시값·빈칸·병합 범위·출처 주소를 로컬에서 읽어 클립보드에 XML로 기록합니다. 과거에 복사한 표를 대신 읽지 않습니다.
- 공개판 0.3.7에서 ‘셀 값·수식·참조를 XML로 복사’ 또는 ‘AI용 간결 복사’를 실행하면 현재 Microsoft
  Excel 선택 영역의 셀 값·빈칸·수식·주소와 수식에 직접 적힌 같은 통합문서의 정적 A1
  참조값을 로컬에서 읽어 같은 클립보드에 XML을 기록합니다. 셀 값과 수식 내용은 진단
  로그에 기록되거나 외부 서버로 전송되지 않습니다.
- 0.3.9 개발판에서 ‘수식과 계산 근거를 XML로 복사’를 선택하거나 Ctrl+Alt+E를 누르면 선택한 값·수식·직접 참조값을 복사하고 같은 통합문서에서 최대 5단계까지 계산 근거를 추적합니다. 주변 행과 열을 살펴 제목을 찾습니다. 선택 밖과 숨긴 시트의 중간값·수식·제목과 출처 주소까지 XML에 포함될 수 있습니다. 공유 전에 내용을 확인하세요.
- Tabledown은 **네트워크 연결, 텔레메트리, 분석, 광고, 계정 로그인이 전혀 없으며**,
  위치·연락처·사진에 접근하지 않습니다.
- 수식 분석 스킬은 트레이 앱에 포함되지 않습니다. 스킬의 로컬 스크립트는 지정한 통합문서나 XML을 읽으며, 저장한 보고서에는 셀 값과 수식이 들어갈 수 있습니다.
- 진단 로그는 앱 동작 확인용으로 `%LOCALAPPDATA%\Tabledown\Tabledown.log` 에만
  저장됩니다. 짧은 상태 메시지(예: "clipboard formats updated")만 기록하고 클립보드
  원문 전체는 기록하지 않으며, 외부로 전송되지 않고 사용자가 직접 삭제할 수 있습니다.
- 사용자 설정(언어, 첫 실행 여부, 빈칸 채우기)은
  `%APPDATA%\Tabledown\settings.json` 에 로컬로 저장됩니다.

클립보드 변환은 백그라운드에서 동작해야 하므로 앱은 `runFullTrust` 권한과 Win32
클립보드 API를 사용합니다. UWP 클립보드 API는 앱 창이 포커스를 가졌을 때만 접근이
가능해 백그라운드 상시 변환이 불가능하기 때문입니다. 어떤 경우에도 클립보드 데이터가
기기 밖으로 전송되지 않습니다.

문의: <sukmack@gmail.com>
