"""Bilingual messages shared by both desktop apps. Each pair is Korean, English."""

DEFAULT_LANGUAGE = "en"
SUPPORTED_LANGUAGES = ("ko", "en")
FLOW_HELP_KO = ("선택한 수식에서 최대 5단계의 계산 근거를 찾습니다. 선택 밖과 다른 시트(숨긴 시트 포함)의 중간값·수식·제목도 "
                "포함될 수 있습니다. 제목은 추정이므로 공유 전에 출처와 내용을 확인하세요.")
FLOW_HELP_EN = ("Trace up to five levels of inputs. Values, formulas, and inferred labels outside the selection "
                "and on other sheets, including hidden sheets, may be included. Review before sharing.")
FLOW_PARTIAL = ("수식을 복사했습니다. 확인하지 못한 계산 근거는 XML에 표시했습니다.",
                "Copied the formulas. Gaps in the calculation are marked in the XML.")
FLOW_PARTIAL_CALC = ("일부 계산 근거가 빠진 상태로 복사했습니다. Excel이 계산 중이므로 값이 달라질 수 있습니다.",
                     "Some inputs are missing. Values may change while Excel finishes calculating.")
_COMMON = {
    "menu.toggle": ("Tabledown 사용", "Use Tabledown"),
    "menu.copy_markdown": ("마크다운 복사", "Copy Markdown"),
    "menu.copy_xml": ("XML 변환 복사", "Copy as XML"),
    "menu.fill_blanks": ("그룹·분류 빈칸 채우기", "Fill group and category blanks"),
    "menu.copy_excel_flow": ("수식과 계산 근거를 XML로 복사", "Copy formulas and inputs as XML"),
    "menu.language": ("언어", "Language"),
    "menu.language.ko": ("한국어", "한국어"),
    "menu.language.en": ("English", "English"),
    "menu.login_item": ("로그인 시 자동 실행", "Open at Login"),
    "menu.diagnostics": ("문제 신고용 로그 열기", "Open logs for bug report"),
    "diagnostics.export_failed": ("진단 로그를 준비하지 못했습니다. 디스크 여유 공간을 확인하고 다시 시도해 주세요.",
                                  "Couldn't prepare the diagnostics log. Check free disk space and try again."),
    "menu.help": ("도움말", "Help"),
    "menu.quit": ("종료", "Quit"),
    "welcome.title": ("Tabledown 에 오신 것을 환영합니다!", "Welcome to Tabledown!"),
}

FILL_HELP_KO = "자동 Markdown 변환에서는 병합된 열 그룹 제목과 왼쪽 분류 열의 빈칸을 채웁니다. 일반 XML에서는 왼쪽 분류 열의 빈칸을 위쪽 값으로 채운 뒤, 남은 빈칸을 왼쪽 값으로 채웁니다. 분류 열은 왼쪽부터 처음으로 빈칸 없는 본문 열의 앞까지로 추정합니다. 본문에서 그 열과 오른쪽 열의 빈칸, 수식 XML, 원본 Excel·HTML은 그대로 둡니다."
FILL_HELP_EN = "Automatic Markdown conversion fills merged column-group headings and blanks in the left grouping columns. General XML fills the left grouping columns from above, then from the left. Grouping columns are inferred as those before the first body column with no blanks, starting from the left. Body blanks in that column and to its right, formula XML, and the original Excel cells and HTML are unchanged."
EXCEL_FOREGROUND = (
    "Excel 창을 앞에 둔 상태에서 단축키를 눌러 주세요. 다른 앱이 앞에 있을 때는 Excel 표를 읽지 않으며 클립보드도 바뀌지 않습니다.",
    "Press the shortcut while an Excel window is in front. Tabledown doesn't read Excel while another app is active, and your clipboard was not changed.",
)


def catalog(local):
    """Allow several public keys to name the same bilingual message."""
    translations = {lang: {} for lang in SUPPORTED_LANGUAGES}
    for keys, (ko, en) in (_COMMON | local).items():
        for key in (keys,) if isinstance(keys, str) else keys:
            translations["ko"][key], translations["en"][key] = ko, en

    def translate(key: str, lang: str) -> str:
        return translations.get(lang, {}).get(key, translations[DEFAULT_LANGUAGE].get(key, key))

    return translations, translate


def match_language(candidates) -> str:
    for candidate in candidates:
        code = str(candidate).lower()[:2]
        if code in SUPPORTED_LANGUAGES:
            return code
    return DEFAULT_LANGUAGE
