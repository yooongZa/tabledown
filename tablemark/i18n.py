"""macOS menu messages and the NSUserDefaults language preference."""
from contextlib import suppress
from Foundation import NSLocale, NSUserDefaults

from .translations import DEFAULT_LANGUAGE, EXCEL_FOREGROUND, FILL_HELP_EN, FILL_HELP_KO, SUPPORTED_LANGUAGES, catalog, match_language

LANGUAGE_KEY = "com.tabledown.app.language"

TRANSLATIONS, t = catalog({
    "menu.copy_markdown_busy": ("마크다운 복사 중…", "Copying Markdown…"),
    "menu.copy_markdown_tooltip": ("Excel에서 표를 선택한 뒤 누르세요. 열 배치·표시값·줄바꿈을 살려 노트와 문서에 붙여넣습니다.",
                                   "Select a table in Excel, then click to copy its column layout, displayed values, and line breaks into notes and documents."),
    "menu.copy_xml_tooltip": ("Excel에서 제목을 포함한 표를 선택한 뒤 누르세요. 표의 값과 그룹 구조를 AI에 전달하기 좋게 복사합니다.",
                              "Select a table including its headers in Excel. Copy its values and grouped structure to share with AI."),
    "menu.copy_excel_formulas_tooltip": ("Excel에서 제목·항목명과 수식이 포함된 영역을 선택하세요. 현재 값·수식·연결된 값을 함께 담고 반복 참조는 묶어 AI에 전달합니다.",
                                         "Select headers, item names, and formula cells in Excel. Share current values, formulas, and their inputs with AI, with repeated references grouped together."),
    "markdown.error.no_selection": ("Excel 워크시트에서 마크다운으로 복사할 셀 범위를 선택한 뒤 다시 시도하세요.",
                                    "Select the Excel cell range you want to copy as Markdown, then try again."),
    "markdown.error.clipboard_changed": ("표를 준비하는 동안 새 내용이 복사되어 보호를 위해 복사를 취소했습니다. 필요하면 마크다운 복사를 다시 실행하세요.",
                                         "New content was copied while the table was being prepared, so copying was cancelled to protect it. Run Copy Markdown again if needed."),
    "markdown.error.clipboard_write_failed": ("표는 준비했지만 클립보드에 기록하지 못했습니다. 클립보드 내용이 완전하지 않을 수 있으니 마크다운 복사를 다시 실행하세요.",
                                              "The table was prepared but could not be written to the clipboard. The clipboard may be incomplete; run Copy Markdown again."),
    "markdown.error.output_too_large": ("복사할 표가 10MB를 넘습니다. 더 작은 범위를 선택하세요.",
                                        "The copied table would exceed 10 MB. Select a smaller range."),
    "menu.copy_xml_busy": ("XML 복사 중…", "Copying XML…"),
    "menu.copy_excel_formulas": ("수식 포함 XML 변환 복사", "Copy as XML with Formulas"),
    "menu.copy_excel_formulas_busy": ("수식 포함 XML 복사 중…", "Copying XML with Formulas…"),
    ("export.error_title", "table.error_title", "formula.error_title"): ("Tabledown", "Tabledown"),
    "export.error.in_progress": ("복사가 이미 진행 중입니다. 완료될 때까지 기다려 주세요.",
                                 "A copy is already in progress. Wait for it to finish."),
    ("table.error.excel_not_running", "formula.error.excel_not_running"): ("Microsoft Excel이 실행 중이 아닙니다.",
                                                                           "Microsoft Excel isn't running."),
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
        "Excel ↔ Markdown 표 변환기\n\n"
        "Excel에서 복사\n"
        "일반 복사와 잘라내기는 Excel에서 그대로 사용하세요. 표를 내보낼 때는 범위 하나를 선택하고 Cmd+C 없이 메뉴에서 원하는 형식을 고르세요.\n\n"
        "• 마크다운 복사: 셀에 표시된 값과 줄바꿈을 표로 복사합니다. 노트에 Cmd+V로 붙여넣으세요.\n"
        "• XML 변환 복사 (⌘⌃X): AI가 표를 읽기 좋게 표시값·빈칸·그룹 구조·실제 병합 범위·출처를 담습니다. 수식 자체는 포함하지 않습니다.\n"
        "• 수식 포함 XML 변환 복사 (⌃,): AI가 계산을 설명할 수 있도록 현재 값·값 타입·계산 상태·A1/R1C1 수식·직접 A1 참조값을 담습니다. 선택 안의 제목·항목 후보를 추정으로 연결하고 반복 참조는 한 번 기록합니다. 병합 계층·표시 서식은 포함하지 않습니다. 연결된 값을 읽을 수 있도록 XML 전체를 붙여넣으세요.\n\n"
        "자동 변환을 켜면 Google Sheets나 웹에서 복사한 표는 Markdown으로, Markdown 표는 Excel에서 붙여넣을 수 있는 셀로 변환합니다.\n\n"
        f"‘그룹·분류 빈칸 채우기’: {FILL_HELP_KO}\n"
        "복사 중에는 세 메뉴가 잠시 비활성화됩니다. 큰 범위는 수십 초 걸릴 수 있습니다. 그사이 다른 내용을 복사하면 새 클립보드를 보호합니다.\n"
        "복사가 완료되면 메뉴바 아이콘이 잠깐 체크 표시로 바뀝니다.\n\n"
        "‘Tabledown 사용’의 체크는 자동 변환 상태입니다. 사선 아이콘이면 일시정지 상태이며 ⌘⌃T로 켜고 끌 수 있습니다.",
        "Excel ↔ Markdown table converter\n\n"
        "Copy from Excel\n"
        "Use normal copy and cut in Excel as usual. To export a table, select a single range and choose a command from the menu without pressing Cmd+C.\n\n"
        "• Copy Markdown converts displayed values and line breaks to a table. Paste it into your notes with Cmd+V.\n"
        "• Copy as XML (⌘⌃X): share displayed values, blanks, grouped structure, exact merge ranges, and source information with AI. Formula text is not included.\n"
        "• Copy as XML with Formulas (⌃,): share current values, value types, calculation state, A1/R1C1 formulas, and direct A1 reference values with AI. Headers and item names within the selection are linked as inferred context; repeated references are listed once. Merge hierarchy and display formatting are not included. Paste the complete XML so the reference values remain available.\n\n"
        "Automatic conversion turns copied tables from Google Sheets and the web into Markdown and lets you paste copied Markdown tables into Excel cells.\n\n"
        f"Fill group and category blanks: {FILL_HELP_EN}\n"
        "All three commands pause while copying. Large selections can take tens of seconds. New clipboard content copied during this time is protected.\n"
        "The menu bar icon briefly shows a checkmark after successful copying.\n\n"
        "The checkmark next to ‘Use Tabledown’ shows automatic conversion state. A slash means it is paused. Toggle it with ⌘⌃T.",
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
