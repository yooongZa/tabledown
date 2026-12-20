"""Windows tray messages and the language preference in settings.json."""
import locale
import os

from tablemark.translations import DEFAULT_LANGUAGE, EXCEL_FOREGROUND, FILL_HELP_EN, FILL_HELP_KO, SUPPORTED_LANGUAGES, catalog, match_language
from .settings import load_settings, save_setting

LANGUAGE_KEY = "language"

TRANSLATIONS, t = catalog({
    "table_export.success": ("선택한 표의 표시값·병합 구조를 XML로 복사했습니다.",
                             "Copied the selected table’s displayed values and merge structure as XML."),
    "markdown_export.success": ("선택한 표를 마크다운으로 복사했습니다.", "Copied the selection as Markdown."),
    "markdown_export.error.clipboard_changed": ("다른 내용이 복사되어 마크다운 복사를 중단했습니다. 새 클립보드는 유지됩니다.",
                                               "Stopped copying Markdown to keep your newer clipboard contents."),
    "markdown_export.error.clipboard_write_failed": ("마크다운 표가 온전히 기록되지 않았을 수 있습니다. 다시 복사하세요.",
                                                    "The Markdown table may be incomplete. Copy it again."),
    "markdown_export.error.output_too_large": ("복사할 표가 10MB를 넘습니다. 더 작은 범위를 선택하세요.",
                                              "The table exceeds 10 MB. Select a smaller range."),
    "markdown_export.error.export_failed": ("선택한 표를 마크다운으로 복사하지 못했습니다.",
                                           "Could not copy the selection as Markdown."),
    ("markdown_export.error.in_progress", "table_export.error.in_progress", "formula_export.error.in_progress"): (
        "복사가 이미 진행 중입니다. 완료될 때까지 기다려 주세요.", "A copy is already in progress. Wait for it to finish."),
    "table_export.error.clipboard_changed": ("표를 읽는 동안 새 내용이 복사되어 XML 복사를 취소했습니다. 새 클립보드는 유지됩니다.",
                                             "New content was copied while the table was being read. XML copying was cancelled and the newer clipboard is preserved."),
    "table_export.error.clipboard_write_failed": ("XML을 클립보드에 기록하지 못했습니다. 클립보드 내용이 완전하지 않을 수 있으니 다시 복사하세요.",
                                                  "Could not write XML to the clipboard. The clipboard may be incomplete; copy again."),
    "table_export.error.output_too_large": ("생성될 XML이 10MB를 넘습니다. 더 작은 범위를 선택하세요.",
                                            "The generated XML would exceed 10 MB. Select a smaller range."),
    "table_export.error.excel_not_running": ("실행 중인 Excel을 찾을 수 없습니다.",
                                             "Could not find a running Excel application."),
    ("table_export.error.excel_not_foreground", "formula_export.error.excel_not_foreground"): EXCEL_FOREGROUND,
    "table_export.error.selection_not_range": ("Excel에서 제목 행을 포함한 셀 범위를 선택하세요.",
                                               "Select a cell range including its header row in Excel."),
    "table_export.error.multiple_areas": ("서로 떨어진 여러 범위는 지원하지 않습니다. 하나의 연속된 범위를 선택하세요.",
                                          "Separate ranges are not supported. Select one contiguous range."),
    "table_export.error.too_large": ("선택 범위가 너무 큽니다. 10,000개 이하의 셀을 선택하세요.",
                                     "Select 10,000 cells or fewer."),
    "table_export.error.multiple_instances": ("여러 Excel 프로세스가 실행 중입니다. 다른 Excel 창을 닫고 다시 시도하세요.",
                                              "Multiple Excel processes are running. Close the other Excel windows and try again."),
    "table_export.error.too_much_text": ("선택한 셀 값이 너무 큽니다. 더 작은 범위를 선택하세요.",
                                         "The selected values contain too much text. Select a smaller range."),
    "table_export.error.selection_changed": ("읽는 동안 선택 영역·표시값·병합이 바뀌었습니다. 범위를 다시 선택해 복사하세요.",
                                             "The selection, displayed values, or merges changed during reading. Select the range again and retry."),
    "table_export.error.com_failure": ("Excel의 표시값·병합 정보를 읽지 못했습니다. 셀 범위를 다시 선택해 복사하세요.",
                                       "Could not read Excel’s displayed values and merges. Select the range again and retry."),
    "table_export.error.export_failed": ("선택한 표를 XML로 복사하지 못했습니다.",
                                         "Could not copy the selected table as XML."),
    "table_export.error.partial_merge": ("선택 경계를 걸친 병합 셀이 있습니다. 병합 영역 전체를 포함해 선택하세요.",
                                         "A merged cell crosses the selection boundary. Include the entire merged area."),
    "table_export.error.display_overflow": ("열이 좁아 숫자나 날짜가 ###로 표시됩니다. Excel 열 너비를 늘린 뒤 다시 복사하세요.",
                                            "A narrow column displays a number or date as ###. Widen the Excel column and copy again."),
    "table_export.error.no_table": ("제목 행과 데이터 행을 함께 선택하세요.",
                                    "Select both a header row and data rows."),
    "menu.copy_excel_formulas": ("셀 값·수식·참조를 XML로 복사",
                                 "Copy cell values, formulas, and references as XML"),
    "menu.copy_excel_formulas_ai": ("AI용 간결 복사", "Copy compact XML for AI"),
    "formula_export.success": ("셀 값·수식·참조를 XML로 복사했습니다.",
                               "Copied cell values, formulas, and references as XML."),
    "formula_export.success.ai": ("AI용 간결 XML로 복사했습니다.", "Copied compact XML for AI."),
    "formula_export.success.partial_references": ("수식과 현재 결과를 복사했습니다. 일부 참조값을 가져오지 못한 부분은 복사한 내용에 표시했습니다.",
                                                  "Copied the formulas and current results. Missing referenced values are marked in the copied content."),
    "formula_export.success.calculation_incomplete": ("수식과 현재 결과를 복사했습니다. Excel이 계산 중이어서 결과가 달라질 수 있습니다. 최신 결과가 필요하면 계산이 끝난 뒤 다시 복사하세요.",
                                                      "Copied the formulas and current results. Excel is still calculating, so results may change. For the latest results, copy again after calculation finishes."),
    "formula_export.success.partial_references_and_calculation": ("수식과 현재 결과를 복사했습니다. 일부 참조값이 빠져 있고 Excel도 계산 중입니다. 최신 결과가 필요하면 계산이 끝난 뒤 다시 복사하세요.",
                                                                  "Copied the formulas and current results. Some referenced values are missing and Excel is still calculating. For the latest results, copy again after calculation finishes."),
    "formula_export.error.clipboard_changed": ("XML을 준비하는 동안 새 내용이 복사되어 보호를 위해 내보내기를 취소했습니다. 필요하면 수식 XML 복사 명령을 다시 실행해 주세요.",
                                               "New content was copied while the XML was being prepared, so the export was cancelled to protect it. Run the formula XML command again if needed."),
    "formula_export.error.clipboard_write_failed": ("수식 XML은 준비했지만 클립보드에 기록하지 못했습니다. 클립보드 내용이 완전하지 않을 수 있으니 명령을 다시 실행해 주세요.",
                                                    "The formula XML was prepared but could not be written to the clipboard. The clipboard may be incomplete; run the command again."),
    "formula_export.error.output_too_large": ("생성될 수식 XML이 10MB를 넘습니다. 더 작은 범위를 선택해 주세요.",
                                              "The generated formula XML would exceed 10 MB. Select a smaller range."),
    "formula_export.error.excel_not_running": ("실행 중인 Excel을 찾을 수 없습니다.",
                                               "Couldn't find a running Excel application."),
    "formula_export.error.selection_not_range": ("Excel에서 셀 범위를 선택한 뒤 다시 시도해 주세요.",
                                                 "Select a cell range in Excel, then try again."),
    "formula_export.error.multiple_areas": ("서로 떨어진 여러 범위는 지원하지 않습니다. 하나의 연속된 범위를 선택해 주세요.",
                                            "Separate ranges aren't supported. Select one contiguous range."),
    "formula_export.error.no_formulas": ("선택한 범위에 수식이 없습니다.",
                                         "The selected range doesn't contain formulas."),
    "formula_export.error.too_large": ("선택 범위가 너무 큽니다. 10,000개 이하의 셀을 선택해 주세요.",
                                       "The selected range is too large. Select 10,000 cells or fewer."),
    "formula_export.error.multiple_instances": ("여러 Excel 프로세스가 실행 중입니다. 다른 Excel 창을 닫고 다시 시도해 주세요.",
                                                "Multiple Excel processes are running. Close the other Excel windows and try again."),
    "formula_export.error.too_much_text": ("선택한 셀 값과 수식 내용이 너무 큽니다. 더 작은 범위를 선택해 주세요.",
                                           "The selected cell values and formulas contain too much text. Select a smaller range."),
    "formula_export.error.selection_changed": ("표 값과 수식을 읽는 동안 Excel 선택 영역이나 셀 내용이 변경되었습니다. 범위를 다시 선택해 재시도해 주세요.",
                                               "The Excel selection or cell contents changed while values and formulas were being read. Select the range again, then retry."),
    "formula_export.error.com_failure": ("Excel 표 값과 수식을 읽지 못했습니다. 셀 범위를 다시 선택한 뒤 시도해 주세요.",
                                         "Couldn't read the Excel table values and formulas. Select the cell range again, then retry."),
    "formula_export.error.export_failed": ("Excel 표 값과 수식을 클립보드에 복사하지 못했습니다.",
                                           "Couldn't copy the Excel table values and formulas to the clipboard."),
    "help.title": ("Tabledown", "Tabledown"),
    "login_item.blocked_by_user": ("자동 실행이 작업 관리자에서 꺼져 있어 앱에서 켤 수 없습니다.\n\n작업 관리자 → ‘시작 프로그램 앱’ 탭에서 Tabledown 을 ‘사용’으로 바꿔 주세요.",
                                   "Launch at login was turned off in Task Manager, so the app can’t enable it.\n\nOpen Task Manager → “Startup apps” and set Tabledown to “Enabled”."),
    "login_item.blocked_by_policy": ("시스템 정책이 자동 실행을 제어하고 있어 여기서 변경할 수 없습니다.\n\n관리자에게 문의해 주세요.",
                                     "A system policy controls launch at login, so it can’t be changed here.\n\nPlease contact your administrator."),
    "welcome.intro": ("Tabledown 이 작업 표시줄 알림 영역(트레이)에서 실행 중입니다 — 표 모양 아이콘을 찾아보세요.",
                      "Tabledown is running in your notification area (system tray) — look for the table icon."),
    "help.message": (
        "Excel ↔ Markdown 표 변환기\n\n"
        f"그룹·분류 빈칸 채우기: {FILL_HELP_KO}\n\n"
        "Excel에서 일반 복사와 잘라내기는 그대로 사용하세요. Markdown 표가 필요하면 범위 하나를 선택한 뒤 Ctrl+C 없이 트레이의 ‘마크다운 복사’를 누르세요. 셀에 표시된 값과 줄바꿈을 담은 표를 Ctrl+V로 붙여넣을 수 있습니다.\n\n"
        "자동 변환을 켜면 Google Sheets나 웹에서 복사한 표는 Markdown으로, Markdown 표는 Excel에서 붙여넣을 수 있는 셀로 변환합니다.\n\n"
        "일반 XML: Excel에서 제목 행과 데이터를 선택하고 ‘XML 변환 복사’ 또는 Ctrl+Alt+X를 누릅니다. 표시값·빈칸·병합 계층·출처를 담으며 먼저 복사할 필요가 없습니다.\n"
        "Excel 수식이 포함된 한 영역을 선택한 뒤 트레이 메뉴의\n"
        "‘셀 값·수식·참조를 XML로 복사’ 를 누르거나 Ctrl+Alt+E 를 누르면 모든 셀의 주소·값 타입·원시값·계산 상태·A1/R1C1 수식과 직접 A1 참조값이 셀 그리드 XML로 복사됩니다. 병합 계층·표시 서식은 포함하지 않으며 XML에 그 제한을 표시합니다.\n"
        "‘AI용 간결 복사’는 제목·항목명을 함께 선택하면 추정한 맥락을 표시하고, 같은 참조범위의 값은 한 번만 기록해 수식에 연결합니다.\n"
        "XML을 읽는 동안 다른 내용을 복사하면 새 클립보드를 보호하기 위해 XML 쓰기를 취소합니다.\n\n"
        "트레이 메뉴의 ‘Tabledown 사용’ 체크 표시가 현재 상태입니다.\n"
        "아이콘에 사선이 그어져 있으면 변환이 꺼져 있는 상태입니다.\n"
        "단축키 Ctrl+Alt+T 로 변환을 켜고 끌 수 있습니다.",
        "Excel ↔ Markdown table converter\n\n"
        f"Fill group and category blanks: {FILL_HELP_EN}\n\n"
        "Use normal copy and cut in Excel as usual. For Markdown, select one range and choose Copy Markdown from the tray without pressing Ctrl+C. Press Ctrl+V to paste the displayed values and line breaks.\n\n"
        "Automatic conversion turns copied tables from Google Sheets and the web into Markdown and lets you paste copied Markdown tables into Excel cells.\n\n"
        "General XML: select headers and data in Excel, then choose Copy as XML or press Ctrl+Alt+X. It includes displayed values, blanks, merges and source metadata. No prior clipboard copy is needed.\n"
        "Select one formula range in Excel, then click ‘Copy cell values, formulas, and references as XML’\n"
        "in the tray menu or press Ctrl+Alt+E to copy every cell address, value type, raw value, calculation state, A1/R1C1 formula, and direct A1 reference value as cell-grid XML. The XML explicitly says that merge hierarchy and display formatting are not included.\n"
        "For ‘Copy compact XML for AI’, include headers and item names to add inferred context; identical reference ranges are written once and linked to each formula.\n"
        "If you copy something else while Excel is being read, Tabledown cancels the XML write to protect the newer clipboard content.\n\n"
        "The checkmark next to 'Use Tabledown' in the tray menu shows the current state.\n"
        "A slash through the tray icon means conversion is off.\n"
        "The global shortcut Ctrl+Alt+T toggles conversion on and off.",
    ),
})


def detect_system_language() -> str:
    try:
        system_locale = locale.getlocale()[0]
    except (TypeError, ValueError):
        system_locale = None
    return match_language((system_locale, os.getenv("LANG"), os.getenv("LANGUAGE")))


def load_preferred_language() -> str | None:
    value = load_settings().get(LANGUAGE_KEY)
    return value if value in SUPPORTED_LANGUAGES else None


def save_preferred_language(lang: str) -> None:
    if lang in SUPPORTED_LANGUAGES:
        save_setting(LANGUAGE_KEY, lang)


def resolve_language() -> str:
    return load_preferred_language() or detect_system_language()
