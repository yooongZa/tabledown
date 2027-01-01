"""macOS menu messages and the NSUserDefaults language preference."""
from contextlib import suppress
from Foundation import NSLocale, NSUserDefaults
from .translations import FLOW_HELP_EN, FLOW_HELP_KO, FLOW_PARTIAL, FLOW_PARTIAL_CALC

from .translations import DEFAULT_LANGUAGE, EXCEL_FOREGROUND, FILL_HELP_EN, FILL_HELP_KO, SUPPORTED_LANGUAGES, catalog, match_language

LANGUAGE_KEY = "com.tabledown.app.language"

TRANSLATIONS, t = catalog({
    "menu.excel_connection": ("Excel 연결…", "Excel Connection…"),
    "connection.title": ("Excel 연결", "Excel Connection"),
    "connection.unreachable": ("Excel에 직접 연결할 수 없습니다", "Couldn’t connect directly to Excel"),
    "connection.retry_hint": (
        "Excel 읽기 스크립트를 승인한 뒤 다시 복사하세요. 클립보드는 변경하지 않았습니다.",
        "Approve the Excel reader script, then copy again. Your clipboard is unchanged."),
    "connection.setup": ("Excel 연결 설정…", "Set Up Excel Connection…"),
    "connection.status": ("Excel 연결됨", "Excel connected"),
    "connection.save": ("승인 및 저장", "Approve and Save"),
    "connection.filename": ("연결 파일", "Reader file"),
    "connection.save_message": (
        "이 Mac에 Excel 읽기용 AppleScript를 저장합니다. 파일 이름과 위치는 그대로 두세요.\n\n"
        "연결을 확인하거나 Tabledown에서 복사를 요청할 때만 사용자 권한으로 실행합니다. 선택한 셀과 다른 시트의 참조값을 읽고, 통합문서를 수정하거나 데이터를 전송하지 않습니다.",
        "Save an Excel reader AppleScript on this Mac. Keep the suggested name and location.\n\n"
        "It runs with your permissions only to check the connection or when you request a copy. It can read selected cells and references on other sheets. It does not edit workbooks or send data elsewhere."),
    "connection.preview": ("스크립트 원문 보기", "View Script"),
    "connection.source": ("Excel 읽기 스크립트", "Excel Reader Script"),
    "connection.scope": (
        "이 스크립트는 앱의 샌드박스 밖에서 실행됩니다. 통합문서를 수정하거나 데이터를 외부로 보내지 않습니다.",
        "This script runs outside the app sandbox. It does not edit workbooks or send data to external services."),
    "connection.back": ("돌아가기", "Back"),
    "connection.new": ("새 연결 만들기…", "Create New Connection…"),
    "connection.not_saved": (
        "읽기 파일을 저장하지 못해 연결하지 않았습니다. Excel 연결을 다시 열고 제안된 파일 이름과 위치를 그대로 사용하세요.",
        "Couldn’t save the reader. Open Excel Connection again and use the suggested name and location."),
    "connection.saved_failed": (
        "파일을 저장했지만 Excel 연결을 확인하지 못했습니다. Excel을 열고 설정 > Excel 연결에서 방금 저장한 파일을 선택한 뒤 ‘확인 후 연결’을 누르세요.",
        "The reader was saved, but Excel did not respond as expected. Open Excel, select the file you just saved in Settings > Excel Connection, then choose Test and Connect."),
    "connection.saved_denied": (
        "파일을 저장했지만 Excel 접근이 허용되지 않았습니다. 시스템 설정 > 개인정보 보호 및 보안 > 자동화에서 Excel 접근을 허용하세요. 설정 > Excel 연결에서 방금 저장한 파일을 선택한 뒤 ‘확인 후 연결’을 누르세요.",
        "The reader was saved, but access to Excel was denied. Allow Excel access in System Settings > Privacy & Security > Automation. In Settings > Excel Connection, select the file you just saved, then choose Test and Connect."),
    "connection.direct": ("현재 설정은 Excel 직접 연결입니다.", "Direct connection is selected."),
    "connection.saved": (
        "저장한 Excel 읽기 파일이 있습니다. ‘확인 후 연결’을 누르면 이 파일로 다시 연결합니다.",
        "An identical Excel reader is already saved. Choose Test and Connect to use it again."),
    "connection.current": ("‘{name}’을 사용 중입니다.", "Using “{name}”."),
    "connection.changed": ("연결한 스크립트가 바뀌었거나 사라졌습니다.", "The connected script changed or is missing."),
    "connection.empty": (
        "Excel을 열고 ‘새 연결 만들기’를 선택하세요. 읽기 파일을 저장하면 다시 연결할 수 있습니다.",
        "Open Excel and choose Create New Connection. Save a new reader to reconnect."),
    "connection.approve": (
        "Excel을 열고 신뢰하는 스크립트만 선택하세요. 연결할 때 한 번, 이후에는 메뉴나 단축키로 복사할 때만 실행합니다.\n\n"
        "스크립트는 앱의 샌드박스 밖에서 사용자 권한으로 실행되며 선택 범위와 다른 시트의 참조값을 읽을 수 있습니다.",
        "Open Excel and choose only a script you trust. It runs once to check the connection, then only when you copy via a menu or shortcut.\n\n"
        "It runs outside the app sandbox with your permissions and can read the selection and references on other sheets."),
    "connection.picker": ("Excel 읽기 스크립트", "Excel reader script"),
    "connection.choose": ("사용할 스크립트 선택…", "Choose a script…"),
    "connection.connect": ("확인 후 연결", "Test and Connect"),
    "connection.folder": ("스크립트 폴더 열기", "Open Scripts Folder"),
    "connection.disconnect": ("기본 연결로 복귀", "Use Direct Connection"),
    "connection.cancel": ("취소", "Cancel"),
    "connection.failed": (
        "연결을 확인하지 못해 기존 설정을 유지했습니다. Excel을 열고 설정에서 Excel 연결을 다시 시도하세요. 파일이 이미 저장됐다면 ‘확인 후 연결’을 누르세요.",
        "Couldn’t verify the connection. Your settings are unchanged. Open Excel and try Excel Connection again. If the file is already saved, choose Test and Connect."),
    "connection.connected": (
        "Excel 연결을 확인했습니다. 셀을 선택한 뒤 기존 메뉴나 단축키로 복사하세요.",
        "Connected to Excel. Select cells and copy with the usual menu commands or shortcuts."),
    "connection.disconnected": ("기본 연결로 돌아왔습니다. 스크립트 파일은 그대로 둡니다.",
                                "Direct connection restored. The script file was left in place."),
    ("menu.copy_markdown_busy", "markdown_pending.title"): ("마크다운 복사 중…", "Copying Markdown…"),
    "menu.copy_markdown_tooltip": ("Excel에서 표를 선택한 뒤 누르세요. 열 배치·표시값·줄바꿈을 살려 노트와 문서에 붙여넣습니다.",
                                   "Select a table in Excel, then click to copy its column layout, displayed values, and line breaks into notes and documents."),
    "menu.copy_xml_tooltip": ("Excel에서 제목을 포함한 표를 선택한 뒤 누르세요. 표의 값과 그룹 구조를 AI에 전달하기 좋게 복사합니다.",
                              "Select a table including its headers in Excel. Copy its values and grouped structure to share with AI."),
    "markdown.error.no_selection": ("Excel 워크시트에서 마크다운으로 복사할 셀 범위를 선택한 뒤 다시 시도하세요.",
                                    "Select the Excel cell range you want to copy as Markdown, then try again."),
    "markdown.error.clipboard_changed": ("표를 준비하는 동안 새 내용이 복사되어 보호를 위해 복사를 취소했습니다. 필요하면 마크다운 복사를 다시 실행하세요.",
                                         "New content was copied while the table was being prepared, so copying was cancelled to protect it. Run Copy Markdown again if needed."),
    "markdown.error.clipboard_write_failed": ("표는 준비했지만 클립보드에 기록하지 못했습니다. 클립보드 내용이 완전하지 않을 수 있으니 마크다운 복사를 다시 실행하세요.",
                                              "The table was prepared but could not be written to the clipboard. The clipboard may be incomplete; run Copy Markdown again."),
    "markdown.error.output_too_large": ("복사할 표가 10MB를 넘습니다. 더 작은 범위를 선택하세요.",
                                        "The copied table would exceed 10 MB. Select a smaller range."),
    ("menu.copy_xml_busy", "xml_pending.title"): ("XML 복사 중…", "Copying XML…"),
    "menu.copy_excel_flow_busy": ("계산 근거 추적 중…", "Tracing formula inputs…"),
    "copy_pending.title": ("수식과 계산 근거 복사 중…", "Copying formulas and inputs…"),
    ("copy_pending.detail", "xml_pending.detail", "markdown_pending.detail"): (
        "복사가 끝나면 붙여넣으세요.", "Wait for the copy to finish before pasting."),
    "copy_ready.title": ("복사 완료", "Copied"),
    "copy_ready.detail": ("이제 ⌘V로 붙여넣으세요.", "Press ⌘V to paste."),
    "analysis.title": ("Excel 파일을 분석하고 있습니다…", "Analyzing the Excel workbook…"),
    "analysis.detail": ("첫 분석에는 몇 초가 걸릴 수 있습니다.", "The first scan may take a few seconds."),
    "menu.copy_excel_flow_tooltip": (FLOW_HELP_KO, FLOW_HELP_EN),
    "formula.copy_notice.partial_flow": FLOW_PARTIAL,
    "formula.copy_notice.partial_flow_and_calculation": FLOW_PARTIAL_CALC,
    ("export.error_title", "table.error_title", "formula.error_title"): ("Tabledown", "Tabledown"),
    "export.error.in_progress": ("복사가 이미 진행 중입니다. 완료될 때까지 기다려 주세요.",
                                 "A copy is already in progress. Wait for it to finish."),
    ("table.error.excel_not_running", "formula.error.excel_not_running"): ("Microsoft Excel이 실행 중이 아닙니다.",
                                                                           "Microsoft Excel isn't running."),
    ("table.error.excel_unreachable", "formula.error.excel_unreachable"): (
        "Excel에 연결할 수 없습니다. Excel에 파일이 열려 있는데도 계속되면 설정 > Excel 연결에서 연결 방법을 확인하세요. 클립보드는 변경하지 않았습니다.",
        "Couldn’t reach Excel. If the workbook is already open, check Settings > Excel Connection. Your clipboard was left unchanged."),
    ("table.error.connection_failed", "formula.error.connection_failed"): (
        "Excel 읽기 스크립트를 확인할 수 없습니다. 설정 > Excel 연결에서 파일을 다시 선택하거나 기본 연결로 돌아가세요. 클립보드는 변경하지 않았습니다.",
        "Couldn’t verify the Excel reader. Choose the script again or restore the direct connection in Settings > Excel Connection. Your clipboard was left unchanged."),
    ("table.error.excel_not_frontmost", "formula.error.excel_not_frontmost"): EXCEL_FOREGROUND,
    "table.error.no_selection": ("Excel 워크시트에서 XML로 복사할 셀 범위를 선택한 뒤 다시 시도하세요.",
                                 "Select the Excel cell range you want to copy as XML, then try again."),
    ("table.error.multiple_areas", "formula.error.multiple_areas"): ("서로 떨어진 여러 범위는 복사할 수 없습니다. 하나의 직사각형 범위를 선택하세요.",
                                                                     "Disjoint ranges aren't supported. Select one rectangular range."),
    ("table.error.too_many_cells", "formula.error.too_many_cells"): ("선택 범위가 너무 큽니다. 10,000개 이하의 셀을 선택하세요.",
                                                                     "The selection is too large. Select 10,000 cells or fewer."),
    "table.error.too_much_text": ("셀 내용이 너무 큽니다. 더 작은 범위를 선택하세요.",
                                  "The cell content is too large. Select a smaller range."),
    "table.error.selection_changed": ("표를 읽는 동안 Excel 선택 영역이나 셀 값·병합 구조가 변경되었습니다. 범위를 다시 선택해 재시도하세요.",
                                      "The Excel selection, cell values, or merge structure changed while the table was being read. Select the range again and retry."),
    ("table.error.automation_timeout", "formula.error.automation_timeout"): (
        "Excel이 시간 안에 응답하지 않았습니다. Excel과 macOS에서 확인을 기다리는 창이 있는지 살펴보고 다시 복사하세요. 클립보드는 변경하지 않았습니다.",
        "Excel did not respond in time. Check for pending dialogs in Excel or macOS, then copy again. Your clipboard was left unchanged."),
    ("table.error.automation_denied", "formula.error.automation_denied"): ("Excel Automation(자동화) 권한이 필요합니다. 시스템 설정 > 개인정보 보호 및 보안 > 자동화에서 Tabledown의 Microsoft Excel 접근을 허용하세요.",
                                                                           "Excel Automation permission is required. In System Settings > Privacy & Security > Automation, allow Tabledown to access Microsoft Excel."),
    "table.error.partial_merge": ("병합 셀 전체가 선택 범위에 포함되도록 표를 다시 선택하세요.",
                                  "Select the table again so every merged cell is fully inside the selection."),
    "table.error.display_overflow": ("일부 값이 ##로 표시됩니다. Excel에서 전체 값이 보이도록 열 너비나 날짜·시간 값/서식을 확인한 뒤 다시 시도하세요.",
                                     "Some values appear as ## in Excel. Widen the columns or fix the date/time values or formats until the full values are visible, then try again."),
    "table.error.clipboard_changed": ("XML을 준비하는 동안 새 내용이 복사되어 보호를 위해 내보내기를 취소했습니다. 필요하면 XML 복사 명령을 다시 실행하세요.",
                                      "New content was copied while the XML was being prepared, so the export was cancelled to protect it. Run the XML command again if needed."),
    "table.error.clipboard_write_failed": ("XML은 준비했지만 클립보드에 기록하지 못했습니다. 클립보드 내용이 완전하지 않을 수 있으니 XML 복사 명령을 다시 실행하세요.",
                                           "The XML was prepared but could not be written to the clipboard. The clipboard may be incomplete; run the XML command again."),
    "table.error.output_too_large": ("생성될 XML이 10MB를 넘습니다. 헤더를 줄이거나 더 작은 범위를 선택하세요.",
                                     "The generated XML would exceed 10 MB. Shorten the headers or select a smaller range."),
    ("table.error.execution_failed", "table.error.invalid_response"): ("Excel에서 선택한 표를 읽지 못했습니다. 셀 범위를 다시 선택한 뒤 재시도하세요.",
                                                                       "Couldn't read the selected Excel table. Select the cell range again and retry."),
    "table.error.no_table": ("헤더와 데이터 행이 포함된 Excel 표 범위를 선택한 뒤 다시 시도하세요.",
                             "Select an Excel table range containing a header and at least one data row, then try again."),
    "formula.copy_notice_title": ("수식 복사 완료", "Formulas copied"),
    "formula.copy_notice.partial_references": ("수식과 현재 결과를 복사했습니다. 일부 참조값을 가져오지 못한 부분은 복사한 내용에 표시했습니다.",
                                               "Copied formulas and current results. Some reference values could not be included; the affected formulas are marked in the copied content."),
    "formula.copy_notice.calculation_incomplete": ("수식과 현재 결과를 복사했습니다. Excel이 계산 중이어서 결과가 달라질 수 있습니다. 최신 결과가 필요하면 계산이 끝난 뒤 다시 복사하세요.",
                                                   "Copied formulas and current results. Excel is still calculating, so the results may change. For updated results, copy again after calculation finishes."),
    "formula.copy_notice.partial_references_and_calculation": ("수식과 현재 결과를 복사했습니다. 일부 참조값이 빠져 있고 Excel도 계산 중입니다. 최신 결과가 필요하면 계산이 끝난 뒤 다시 복사하세요.",
                                                               "Copied formulas and current results. Some reference values are missing, and Excel is still calculating. For updated results, copy again after calculation finishes."),
    "formula.error.no_selection": ("Excel 워크시트에서 셀 범위를 선택한 뒤 다시 시도하세요.",
                                   "Select a cell range in an Excel worksheet, then try again."),
    "formula.error.too_fragmented": ("수식 셀이 너무 많이 흩어져 있습니다. 더 작거나 연속된 범위를 선택하세요.",
                                     "The formula cells are too fragmented. Select a smaller or more contiguous range."),
    "formula.error.too_much_text": ("셀 값과 수식 내용이 너무 큽니다. 더 작은 범위를 선택하세요.",
                                    "The cell values and formulas are too large. Select a smaller range."),
    "formula.error.no_formulas": ("선택한 범위에 수식이 없습니다.",
                                  "The selected range contains no formulas."),
    "formula.error.selection_changed": ("표 값과 수식을 읽는 동안 Excel 선택 영역이나 셀 값·수식·참조값이 변경되었습니다. 범위를 다시 선택해 재시도하세요.",
                                        "The Excel selection, cell values, formulas, or reference values changed while being read. Select the range again and retry."),
    "formula.error.clipboard_changed": ("XML을 준비하는 동안 새 내용이 복사되어 보호를 위해 내보내기를 취소했습니다. 필요하면 수식 XML 복사 명령을 다시 실행하세요.",
                                        "New content was copied while the XML was being prepared, so the export was cancelled to protect it. Run the formula XML command again if needed."),
    "formula.error.clipboard_write_failed": ("수식 XML은 준비했지만 클립보드에 기록하지 못했습니다. 클립보드 내용이 완전하지 않을 수 있으니 명령을 다시 실행하세요.",
                                             "The formula XML was prepared but could not be written to the clipboard. The clipboard may be incomplete; run the command again."),
    "formula.error.output_too_large": ("생성될 수식 XML이 10MB를 넘습니다. 더 작은 범위를 선택하세요.",
                                       "The generated formula XML would exceed 10 MB. Select a smaller range."),
    ("formula.error.execution_failed", "formula.error.invalid_response"): ("Excel에서 표 값과 수식을 읽지 못했습니다. 셀 범위를 다시 선택한 뒤 재시도하세요.",
                                                                           "Couldn't read table values and formulas from Excel. Select the cell range again and retry."),
    "menu.fill_blanks_tooltip": (FILL_HELP_KO, FILL_HELP_EN),
    "menu.settings": ("설정", "Settings"),
    "help.open_github": ("GitHub 열기", "Open GitHub"),
    "welcome.intro": ("Tabledown 이 메뉴바에서 실행 중입니다 — 화면 오른쪽 위의 표 모양 아이콘을 찾아보세요.",
                      "Tabledown is running in your menu bar — look for the table icon near the top-right of your screen."),
    "help.message": (
        "Excel·Google Sheets·웹 표를 ⌘C로 복사하고 메뉴바에 체크 표시가 뜨면 ⌘V로 붙여넣으세요.\n"
        "Excel 안에서 수식이나 앞자리 0을 유지하거나 셀을 옮길 때는 복사 전에 ‘Tabledown 사용’(⌘⌃T)을 끄세요. 변환 후에는 값만 붙거나 잘라내기가 취소될 수 있습니다.\n\n"
        "• Excel에서 범위만 선택하고 ‘마크다운 복사’를 눌러도 됩니다.\n"
        "• XML 변환 복사(⌘⌃X)는 표시값, 빈칸, 병합 구조와 출처를 담습니다.\n"
        "• 수식과 계산 근거를 XML로 복사(⌃,)는 현재 값, 수식, 직접 참조값과 계산 상태를 담습니다. "
        f"{FLOW_HELP_KO}\n\n"
        "큰 표는 수십 초 걸릴 수 있습니다. 체크 표시가 뜨면 XML 전체를 붙여넣으세요. 복사 중 새 클립보드 내용은 보호됩니다.\n\n"
        "‘그룹·분류 빈칸 채우기’는 자동 Markdown과 일반 XML에 적용됩니다. "
        "아이콘에 사선이 보이면 자동 변환이 꺼진 상태입니다.",
        "Copy a table from Excel, Google Sheets or the web with ⌘C. Paste with ⌘V when the menu bar checkmark appears.\n"
        "To keep formulas or leading zeros, or to move cells in Excel, turn off Use Tabledown (⌘⌃T) before copying or cutting. Conversion can turn formulas into values or cancel a cut.\n\n"
        "• You can also select an Excel range and choose Copy Markdown without pressing ⌘C.\n"
        "• Copy as XML (⌘⌃X) includes displayed values, blanks, merges and source addresses.\n"
        "• Copy formulas and inputs as XML (⌃,) includes current values, formulas, direct inputs and calculation status. "
        f"{FLOW_HELP_EN}\n\n"
        "Large ranges can take tens of seconds. Paste the full XML after the checkmark appears. A newer copy cancels the export.\n\n"
        "Fill group and category blanks applies to automatic Markdown conversion and regular XML. "
        "A slash on the icon means conversion is paused.",
    ),
})


def detect_system_language() -> str:
    with suppress(Exception):
        return match_language(NSLocale.preferredLanguages())
    return DEFAULT_LANGUAGE


def load_preferred_language() -> str | None:
    with suppress(Exception):
        value = str(NSUserDefaults.standardUserDefaults().stringForKey_(LANGUAGE_KEY))
        if value in SUPPORTED_LANGUAGES:
            return value


def save_preferred_language(lang: str) -> None:
    if lang in SUPPORTED_LANGUAGES:
        with suppress(Exception):
            NSUserDefaults.standardUserDefaults().setObject_forKey_(lang, LANGUAGE_KEY)


def resolve_language() -> str:
    return load_preferred_language() or detect_system_language()
