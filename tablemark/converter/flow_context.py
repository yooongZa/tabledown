"""Portable calculation context shared by the desktop exporters and trace skill.

The skill ships a standalone copy. Keep both files identical (see test_formula_flow).
Only a bounded set of axis labels, not the inspected rectangles, leaves the reader.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Callable
from xml.etree import ElementTree as ET

Key = tuple[str, str]  # actual sheet name, unqualified A1 coordinate without $
TOP, LEFT, NEAR, SECTION_ROWS = 16, 12, 8, 32
MONTH_COLUMNS = 96
MAX_LABEL = 64
MAX_FLOW_BYTES = 2_000_000
_INVALID = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_MONTH = re.compile(r"(?<!\d)(0?[1-9]|1[0-2])\s*월")
_EN_MONTHS = {
    spelling: i
    for i, name in enumerate(
        "january february march april may june july august september october november december".split(), 1
    )
    for spelling in (name, name[:3])
}
_EN_MONTHS["sept"] = 9
_SETTLEMENT_METRIC = re.compile(
    r"(?:(?:net|gross|approved|expected|online|offline) )?(?:payouts?|settlements?|commissions?)", re.I
)
_EN_METRIC = r"sales|cost|revenue|profit|income|price|quantity|amount|margin|total|units|tax|rate|expense|fee"
_EN_COUNT_OR_RATIO = r"ratio|margin rate|percentage|quantity|qty|units|headcount|count"
# A month prefix alone can also start a person's name or a message.
_EN_MONTH_HEADING = re.compile(
    r"(?:(?P<year>(?:19|20)\d{2})[ ./-]+)?(?P<month>[a-z]{3,9})\.?"
    r"(?(year)|(?:[ ./-]+(?:19|20)\d{2})?)"
    r"(?:\s+(?:actuals?|budget|forecast|plan|estimate|target|variance|ytd))?"
    rf"(?:\s+(?:{_SETTLEMENT_METRIC.pattern}|{_EN_COUNT_OR_RATIO}|"
    rf"(?:(?:net|gross|approved|total|operating) )?(?:{_EN_METRIC})(?: rate| amount)?))?",
    re.I | re.ASCII,
)
_DATE_MONTH = re.compile(r"^(?:19|20)\d{2}[-./](0?[1-9]|1[0-2])(?:[-./]\d{1,2})?(?:[T ]\d{2}:\d{2}.*)?$")
_YEAR_CODE = re.compile(r"Y\.(?:(?:19|20)?\d{2})", re.I)
_MONTH_HEADING = re.compile(
    r"^(?:[Yy]?\d{2,4}\s*(?:년|[./-])\s*)?(?:0?[1-9]|1[0-2])\s*월"
    r"(?:\s*[\(\[._/-]?\s*(?:실적|예산|계획|추정|추정치|수정|전망|마감|가마감|확정|누계|달성률?|매출액?|금액|합계|"
    r"전년|전월|누적|목표|잔액|금액|지출|당월|총계|대비|[A-Z])\s*[)\]]?){0,3}$"
)
_PERIOD = re.compile(
    r"(?<!\d)(?:\d{2,4}\s*년|[1-4]\s*분기|[1-4]Q\b|Q[1-4]\b|20\d\d[-./]\d{1,2}\b)"
    r"|^(?:상반기|하반기|연간|당월|전월|누계)\b",
    re.I,
)
_BASIS = re.compile(
    r"예산|계획|실적|추정|가마감|확정|전망|전년|증감|차이|달성|목표|누적|누계|전기|당기"
    r"|forecast|actual|budget|estimate|plan|target|variance|ytd",
    re.I,
)
_COMPARISON = re.compile(r"(?:전년|전월|전기|계획|예산|목표)\s*대비")
_UNIT_MARKER = re.compile(r"^\s*[\[(]?\s*(?:단위|units?\s*[:：])", re.I)
_UNIT_NAME = r"(?:(?:억|백만|천|만)?원|억|KRW|USD|%|개|건|명|kg|EA)"
_UNIT = re.compile(
    r"^[\[(]?\s*(?:(?:단위\s*[:：]?|units?\s*[:：])\s*)?"
    rf"({_UNIT_NAME})\s*[\])]?$",
    re.I,
)
_INLINE_UNIT = re.compile(rf"[\[(（]\s*(?:{_UNIT_NAME}|％)\s*[\])）]$|[%％]$", re.I)
_NON_MONEY = re.compile(
    r"[률율](?:$|[\s(/（%％])|비중|구성비|수량|건수|판매량|출고량|주문량|"
    r"(?:주문|거래|고객|구매자|회원|가입자|방문자?|이용자|사용자|인원|직원|매장|점포|"
    r"거래처|상품|제품|계약|클릭|횟|건|일)\s*수(?:$|[\s(/（])|"
    rf"\b(?:{_EN_COUNT_OR_RATIO})\b",
    re.I,
)
_MONEY = re.compile(r"(?:억|백만|천|만)?원|억|KRW|USD", re.I)
_AXIS = re.compile(
    r"^(?:구분|[대중소]?분류|세부(?:분류|항목)?|항목|계정|구분명|구분\d|품명|유형|기간|월|"
    r"(?:채널|부서|법인|브랜드|부문|권역|지역|사업부|사업|상품|제품|품목|제품군)명?|"
    r"category|channel|region|product|item|metric|department|month)$",
    re.I,
)
_CHANNEL = re.compile(r"외부몰|자사몰|브랜드몰|온라인|오프라인|홈쇼핑|백화점|전사|전체|channel", re.I)
_CHANNEL_TITLE = re.compile(rf"채널별\s*(?:매출액?|손익)\s*[-:：–—]\s*({_CHANNEL.pattern})", re.I)
_SECTION = re.compile(r"^(?:[0-9]{1,2}[.)](?![0-9])|[①-⑳]|[Ⅰ-Ⅹ]\.)\s*\S")
_BLOCK_LABEL = re.compile(
    r"^(?:※|■|▣|◆|▶)\s*([가-힣A-Za-z0-9_&+/.()-]{1,20}(?: [가-힣A-Za-z0-9_&+/.()-]{1,10})?)$"
)
_BLOCK_HEADER = re.compile(r"^(?:전체|합계|총계|구분|항목|계정|분류|total|category|metric|item)$", re.I)
_SALES_TOTAL = re.compile(r"(?:총|순)?매출(?:액|합계)?|sales|revenue", re.I)
_SEGMENT_NAME = re.compile(r"[가-힣]{5,16}|(?:제품|상품|브랜드|사업부|채널)[A-Za-z가-힣]{1,10}")
_SEGMENT_NOTE = re.compile(
    r"비밀|내부|대외|공지|참고|확인|금지|상담|문의|메시지|사유|요청|개인|공유|연락|전달|특이|유의|사항|내역|"
    r"입사|퇴사|퇴직|휴직|병가|연차|휴가|복직|출근|결근|직원|인사|고객|담당|대표|과장|차장|부장|팀장|대리|"
    r"예정|검토|자료|변경|예외|보고|기록|완료|보류|작성|별도|대상|님$|니다$|있음$|없음$"
)
_NOTES = re.compile(
    r"^(?:기타|상세)?(?:설명|의견|사유|메시지|내용|사항|기타|비고|특이사항|참고|remarks?|description|other|details?)$",
    re.I,
)
_METRIC = re.compile(
    r"매출|비용|영업|이익|손익|금액|원가|세금|공급|대금|수량|단가|가격|합계|정산|조정|보관|관리|판촉|수수료"
    r"|수익|총계|합산|운임|요율|마진|할인|물류|판매|광고|자재|재료|잔액|재고|기여|공헌|비중|인건비|경비|이자|청구|차감"
    r"|판관비|통신비|개발비|연구비|마케팅비|프로모션|비율|건수|판매량|점유율|구성비|인원수"
    r"|외부몰|자사몰|온라인|오프라인|홈쇼핑|백화점|전사|합산|합계|소계|전체|총액"
    rf"|{_EN_METRIC}",
    re.I,
)
_PRIVATE = re.compile(
    r"@|://|\d{3}[- .]?\d{3,4}[- .]?\d{4}|비고|메모|이메일|연락처|전화번호|주민번호|담당자|성명|고객명|사번|주소|비밀번호|notes?|comments?|e-?mail|phone|password|customer\s*name",
    re.I,
)
_PERSONAL = re.compile(
    r"생년|생일|개인정보|주민등록|휴대폰|휴대전화|핸드폰|계좌번호|카드번호|여권번호|"
    r"급여|연봉|인사평가|직원명|이름|birth|^dob$|^ssn$|passport|accountnumber|cardnumber|salary|payroll",
    re.I,
)
_PRIVATE_NOTE = re.compile(
    r"비밀|기밀|대외비|금지|특이사항|유의사항|휴직|퇴직|퇴사|병가|결근|"
    r"(?:입원|퇴원|진단|진료|치료)(?:중|예정|기간|확인|기록|$)|"
    r"인사기록|징계|출산휴가|민감정보|confidential|donotshare",
    re.I,
)


def address(row: int, col: int) -> str:
    if not (1 <= row <= 1048576 and 1 <= col <= 16384):
        raise ValueError("invalid_address")
    letters = ""
    while col:
        col, v = divmod(col - 1, 26)
        letters = chr(65 + v) + letters
    return f"{letters}{row}"


def point(addr: str) -> tuple[int, int]:
    match = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})", addr, re.ASCII)
    if not match:
        raise ValueError("invalid_address")
    col = 0
    for c in match[1].upper():
        col = col * 26 + ord(c) - 64
    row = int(match[2])
    if row > 1048576 or col > 16384:
        raise ValueError("invalid_address")
    return row, col


@dataclass(frozen=True)
class Label:
    role: str
    address: str
    text: str


@dataclass(frozen=True)
class Step:
    key: Key
    depth: int
    kind: str
    value: str | None
    formula: str | None = None
    inputs: tuple[Key, ...] = ()
    labels: tuple[Label, ...] = ()
    issues: tuple[str, ...] = ()
    # Static reference tokens and the corresponding resolved ranges.
    ranges: tuple[tuple[str, Key], ...] = ()
    matched: tuple[Key, ...] = ()
    check: str | None = None
    scope: str | None = None
    searched: int | None = None
    matches: int | None = None
    match_status: str | None = None
    computed: str | None = None
    hidden: bool = False
    percent: bool = False


@dataclass(frozen=True)
class Flow:
    steps: tuple[Step, ...]
    issues: tuple[str, ...] = ()
    cycles: tuple[Key, ...] = ()


def _label(value: object) -> str:
    if not isinstance(value, str) or not 0 < len(value) <= MAX_LABEL:
        return ""
    if _INVALID.search(value) or any(unicodedata.category(ch) == "Cf" for ch in value):
        return ""
    text = unicodedata.normalize("NFC", " ".join(value.split()))
    compact = "".join(text.split())
    if (
        not text
        or _PRIVATE.search(compact)
        or _PERSONAL.search(compact)
        or _PRIVATE_NOTE.search(compact)
        or text[0] in "=#+"
        or len(text.split()) > 4
        or re.search(r"\d[\d,]*\s*(?:만원|억원|원)\b", text)
    ):
        return ""
    return text


def _english_month(text):
    heading = _EN_MONTH_HEADING.fullmatch(text)
    return _EN_MONTHS.get(heading["month"].lower()) if heading else None


def _period(text):
    if _MONTH.search(text):
        return bool(_MONTH_HEADING.fullmatch(text))
    return bool(_PERIOD.search(text) or _YEAR_CODE.fullmatch(text) or _english_month(text))


def _column_role(text):
    if _MONTH.search(text) and not _period(text):
        return ""
    if _period(text):
        return "기간"
    if _BASIS.search(text):
        return "구분"
    if _UNIT.search(text):
        return "단위"
    compact = text.replace(" ", "")
    if _CHANNEL.fullmatch(compact):
        return "그룹"
    if _SETTLEMENT_METRIC.fullmatch(text):
        return "항목"
    if _METRIC.search(compact) or _NON_MONEY.search(text) or re.fullmatch("PPL발생액", compact, re.I):
        return "항목"
    return ""


def percent_format(code: str | None, value: str | None) -> bool | None:
    """Read an Excel percent token for this number without scaling its raw value.

    Quoted/escaped signs and spacing directives are literals. Excel selects
    one of up to three numeric sections by sign. When conditions could choose
    different units, withhold the table-wide currency rather than guessing.
    """
    if not isinstance(code, str) or not code or len(code) > 512:
        return None
    if "%" not in code:
        return False
    stripped = re.sub(r'"[^"]*"|[\\_*].', "", code)
    if '"' in stripped:
        return None
    conditional = re.search(r"\[\s*[<>=]", stripped)
    parts = re.sub(r"\[[^\]]*\]", "", stripped).split(";")[:3]
    used = ["%" in part for part in parts]
    if len(set(used)) == 1:
        return used[0]
    if conditional or value is None:
        return None
    try:
        number = Decimal(value)
        if not number.is_finite():
            return None
        index = 1 if number < 0 else 2 if not number and len(parts) == 3 else 0
    except (InvalidOperation, ValueError, TypeError):
        return None
    # A dash-only zero section does not establish a monetary value.
    return used[index] if re.search(r"[0#?%]", parts[index]) else None


def month_band(row: int, col: int) -> range:
    """Additional columns inspected only for a second annual table's axis."""
    if row > SECTION_ROWS:
        return range(0)
    # A template can leave many empty or hidden columns between quarters.
    # Fit the whole top band for a single target in one 2,048-position read.
    width = min(MONTH_COLUMNS, 2048 // row - LEFT - 1)
    return range(max(LEFT + 1, col - width), col - NEAR)


def infer_labels(
    row: int, col: int, get: Callable[[int, int], object], *, percent: bool | None = False,
    text_cache: dict[tuple[int, int], str] | None = None,
) -> tuple[Label, ...]:
    """Look only for short, attributable captions. A missing caption is not a zero.

    Top bands and local bands cover both a single financial statement and a
    repeating report. Do not carry a group through another intervening heading.
    """
    labels = []
    seen = set()

    def add(role, r, c, s):
        if s and role and (r, c) not in seen and (r, c) != (row, col):
            seen.add((r, c))
            labels.append(Label(role, address(r, c), s))

    # The live reader shares normalized text within one sheet of one copy.
    # Which title or unit applies still depends on the target and its format.
    cache = {} if text_cache is None else text_cache

    def at(r, c):
        if (r, c) not in cache:
            cache[r, c] = _label(get(r, c))
        return cache[r, c]

    def axis(c):
        return any(_AXIS.fullmatch(at(r, c).replace(" ", "")) for r in rows)

    protected = {}

    def note_heading(r, c, text):
        if not _NOTES.fullmatch(text):
            return False
        # 기타 is also a line item in P&L statements. Only allow that
        # interpretation inside a run of recognized financial line items.
        if text == "기타" and r >= 3:
            return not all(
                prev in inspected and _METRIC.search(at(prev, c).replace(" ", "")) for prev in (r - 2, r - 1)
            )
        return True

    def restricted(c):
        if c not in protected:
            protected[c] = any(
                isinstance(v := get(r, c), str)
                and (
                    _PRIVATE.search(compact := unicodedata.normalize("NFC", "".join(v.split())))
                    or _PERSONAL.search(compact)
                    or note_heading(r, c, compact)
                )
                for r in inspected
            )
        return protected[c]

    rows = sorted(set(range(1, min(row, TOP + 1))) | set(range(max(1, row - NEAR), row)))
    cols = sorted(set(range(1, min(col, LEFT + 1))) | set(range(max(1, col - NEAR), col)))
    inspected = sorted(set(rows) | set(range(max(1, row - SECTION_ROWS), row)))

    # Resolve the two axes before looking for merged headers, group boundaries
    # or units outside them. Neighboring targets reuse the same axis text.
    entry = at(row, col)
    for x in cols:
        at(row, x)
    for y in rows:
        at(y, col)

    def sales_header(y, x):
        raw = get(y, x)
        return (
            isinstance(raw, str)
            and bool(_UNIT_MARKER.match(raw))
            and bool(_SALES_TOTAL.fullmatch(at(y + 1, x)))
            and _period(at(y, x + 1))
        )

    # Consecutive yearly tables can repeat the very same months. Look only
    # for another scale/sales/period axis in the gap, never arbitrary notes.
    # Keep other columns out of row keys and caption carry-over.
    extra = set()
    for x in month_band(row, col):
        if any(sales_header(y, x) for y in inspected):
            extra.update((x, x + 1))
    if extra:
        cols = sorted(set(cols) | extra)

    def block_axes(y):
        headers = []
        for x in cols:
            raw = get(y, x)
            if isinstance(raw, str) and len(raw) <= MAX_LABEL:
                title = "".join(raw.split())
                if (
                    _BLOCK_HEADER.fullmatch(title)
                    or _AXIS.fullmatch(title)
                    or ((x + 1 in cols or x + 1 == col) and sales_header(y, x))
                ):
                    headers.append(x)
        if not headers:
            return None
        periods = [x for x in (*cols, col) if _period(at(y, x))]
        anchors = [x for x in headers if periods and x < periods[-1]]
        if not anchors:
            return None
        # A preceding run of months separates side-by-side tables.
        previous = max((x for x in periods if x < anchors[-1]), default=0)
        bases = [x for x in anchors if x > previous]
        return bases[0] if previous else 1, bases

    def repeated_block():
        # A P&L may repeat a full set of months under each product/channel.
        # Require a genuine table boundary. A freestanding note beginning
        # with a symbol must not become the name of the next thirty rows.
        for y in range(row - 1, max(0, row - SECTION_ROWS - 1), -1):
            axes = block_axes(y)
            if not axes:
                continue
            start, bases = axes
            for x in reversed(bases):
                if y - 1 not in inspected:
                    break
                s = at(y - 1, x)
                # The channel often precedes the period band by a spacer
                # or a numeric date. Only retain a full, known channel title.
                if not restricted(x):
                    if _CHANNEL_TITLE.fullmatch(s):
                        return y, start, x, s, y - 1
                    if y - 2 in inspected and get(y - 1, x) in (None, False, ""):
                        title = at(y - 2, x)
                        if _CHANNEL_TITLE.fullmatch(title):
                            return y, start, x, title, y - 2
                if (
                    (_BLOCK_LABEL.fullmatch(s) or (_SECTION.match(s) and _column_role(s)))
                    and not restricted(x)
                    and not re.search(
                        r"주의|금지|민감|참고|설명|참조|문의|사유|연락|내용|공지|확인|confidential|private",
                        s,
                        re.I,
                    )
                ):
                    return y, start, x, s, y - 1
            # A boundary is independent of whether a name can be disclosed.
            return y, start, bases[0], "", y - 1
        return None

    block = repeated_block()
    start = 1
    sales_axis = None
    separator = 0
    if block:
        y, start, x, s, title_row = block
        if (x + 1 in cols or x + 1 == col) and sales_header(y, x):
            sales_axis = x
            # A later table may lack its own period heading. Two empty
            # rows across the item, first month and target break the carry.
            empty = 0
            for r in range(y + 2, row):
                empty = empty + 1 if all(get(r, c) is None for c in (x, x + 1, col)) else 0
                if empty >= 2:
                    separator = r
        if not separator:
            add("그룹", title_row, x, s)
            if sales_axis and y - 1 in inspected and _YEAR_CODE.fullmatch(at(y, x + 1)):
                # Parallel year comparisons may have one merged channel
                # per group. Stop at the first occupied cell to the left.
                for c in range(col, max(x, col - NEAR - 1), -1):
                    if get(y - 1, c) is None:
                        continue
                    channel = at(y - 1, c)
                    if not restricted(c) and _CHANNEL.fullmatch(channel) and _YEAR_CODE.fullmatch(at(y, c)):
                        add("그룹", y - 1, c, channel)
                    break
        cols = [c for c in cols if c >= start]
        rows = sorted({r for r in rows if r >= y} | set(range(y, min(row, y + 3))))
        rows = [r for r in rows if r > separator]
    # Only use short numbered section titles and known category headings.
    # Do not copy arbitrary prose or the surrounding table into the graph.
    for r in () if block else reversed(rows):
        section = next(
            (
                (c, s)
                for c in cols
                if c <= LEFT
                and (s := at(r, c))
                and _SECTION.match(s)
                and _column_role(s)
                and not restricted(c)
            ),
            None,
        )
        if section:
            add("그룹", r, *section)
            break
    # A protected/invalid unit near the target must never make us fall
    # back to a different unit used by another table farther to the left.
    unit_rows = list(range(min(row - 1, 6), 0, -1))
    if block:
        # A repeated table can change scale. Never carry the sheet's first
        # unit through a preceding table, even if the new unit is withheld.
        header = block[0]
        prior = next((r for r in reversed(inspected) if r < header and block_axes(r)), 0)
        nearby = [r for r in inspected if max(prior + 1, header - 3) <= r <= header + 2]
        unit_rows = list(reversed(nearby)) + ([] if prior else [r for r in unit_rows if r < header - 3])
    unit = None
    for r in unit_rows:
        if r <= separator:
            continue
        for c in reversed((*cols, col)):
            raw = get(r, c)
            if isinstance(raw, str) and _UNIT_MARKER.match(raw):
                unit = r, c, at(r, c)
                break
        if unit:
            break

    # A text criterion in a column of records (for example "July") must
    # never inherit the previous record's month or channel as its heading.
    headers = []
    field = next(
        ((r, s) for r in reversed(rows) if (s := at(r, col)) and _AXIS.fullmatch(s.replace(" ", ""))), None
    )
    if field and not restricted(col):
        add("열", field[0], col, field[1])
    for r in () if field or entry or restricted(col) else rows:
        s = at(r, col)
        if s:
            role = _column_role(s)
            if role:
                headers.append((role, r, col, s))
            elif (
                r <= TOP
                and col > 1
                and re.fullmatch(r"\d{2}", s)
                and re.fullmatch(r"\d{2}", prev := at(r, col - 1))
                and int(prev) + 1 == int(s)
            ):
                # Keep the literal code without guessing that "04" means April.
                headers.append(("열", r, col, s))
            continue
        # A blank under a merged month can inherit the nearest left anchor.
        # A number, formula, or unrelated label in between is a hard boundary.
        if get(r, col) is not None:
            continue
        for c in range(col - 1, max(start - 1, col - NEAR - 1), -1):
            raw = get(r, c)
            if raw is None:
                continue
            s = _label(raw)
            # Preserve the sheet's comparison heading even when the
            # underlying formula uses a different comparison base.
            basis = _BASIS.fullmatch(s) or _COMPARISON.fullmatch(s)
            if not restricted(c) and not axis(c) and (_period(s) or (basis and c > 1)):
                headers.append(("기간" if _period(s) else "구분", r, c, s))
            break

    used = set()
    chosen = []
    if headers:
        # A later table can reuse the same columns. Do not bring a caption
        # forward across data rows into the next header block.
        boundary = max((r for r in rows if r < headers[-1][1] and get(r, col) is False), default=0)
        headers = [h for h in headers if h[1] > boundary]
    # Direct headings outrank a possible carry from the preceding column.
    for role, r, c, s in sorted(headers, key=lambda item: (item[2] == col, item[1]), reverse=True):
        # Keep the nearest period, with its year where separately present.
        category = "연도" if role == "기간" and re.fullmatch(r"\d{2,4}\s*년", s) else role
        if category not in used:
            chosen.append((role, r, c, s))
            used.add(category)
            if role == "기간" and _BASIS.search(s):
                used.add("구분")
    # Prefer explicit row keys and short metric captions. Do not export free
    # text from notes columns or the rest of a neighbouring record.
    def sales_line(c, text):
        # Some P&Ls use the scale itself in place of an "item" heading.
        # Accept only the current row's short name within a continuous run
        # immediately below sales. Never infer a parent or a contribution.
        if not unit or unit[1] != c or c != sales_axis or percent is None or not _SEGMENT_NAME.fullmatch(text):
            return False
        header, _, scale = unit
        m = _UNIT.fullmatch(scale)
        if not m or not _MONEY.fullmatch(m[1]) or not 2 <= row - header <= NEAR:
            return False
        if not any(role in ("기간", "구분") and r == header for role, r, _, _ in chosen):
            return False
        for y in range(header + 1, row + 1):
            caption = at(y, c)
            if not caption or _SEGMENT_NOTE.search(caption) or get(y, c + 1) is not False:
                return False
            if y > header + 1 and not _SEGMENT_NAME.fullmatch(caption):
                return False
        return True

    keys = []
    for c in cols:
        s = at(row, c)
        if not s:
            continue
        if restricted(c):
            continue
        role = _column_role(s)
        if c == sales_axis and re.fullmatch(r"(?:실제\s*)?PPL", s, re.I):
            role = "항목"
        if sales_axis and c > sales_axis and role != "단위":
            continue
        if role or axis(c):
            keys.append((role or "그룹", row, c, s))
        elif sales_line(c, s):
            keys.append(("항목", row, c, s))
    # A local unit may appear in the column head or directly on the row.
    # Do not also attach the table's default (e.g. 억) to a percentage or
    # a quantity. Keep the actual unit's address, never invent a title.
    captions = [t for role, _, _, t in (*chosen, *keys) if role != "단위"]
    inline = any(_INLINE_UNIT.search(t) for t in captions)
    non_money = any(_NON_MONEY.search(t) for t in captions)

    def compatible(text):
        match = _UNIT.fullmatch(text)
        if not match or percent is None:
            return False
        if percent:
            return match[1] == "%"
        if _MONEY.fullmatch(match[1]) and (non_money or inline):
            return False
        return not (inline and _UNIT_MARKER.match(text))

    # "단위: 천원" can sit over the numeric column itself. It remains a
    # default and cannot outrank a row-specific unit or a rate caption.
    candidates = [v for v in (*chosen, *reversed(keys)) if v[0] == "단위" and compatible(v[3])]
    local = min(candidates, key=lambda v: bool(_UNIT_MARKER.match(v[3])), default=None)
    chosen = [v for v in chosen if v[0] != "단위" or v == local]
    keys = [v for v in keys if v[0] != "단위" or v == local]
    if unit and not local and percent is not None:
        r, c, s = unit
        if compatible(s) and not restricted(c) and len(s) <= 24:
            add("단위", r, c, s)
    for caption in reversed(chosen):
        add(*caption)
    if keys:
        # Within a group, repeat the outer heading only if a row label is
        # present at the same column on both the current and anchor rows.
        first = keys[0][2]
        if first > start and not restricted(first - 1) and get(row, first - 1) is None:
            for r in range(row - 1, max(0, row - NEAR - 1), -1):
                if get(r, first - 1) is None:
                    if not at(r, first):
                        break
                    continue
                outer = at(r, first - 1)
                if (
                    outer
                    and at(r, first)
                    and not _AXIS.fullmatch(outer)
                    and (_METRIC.search(outer) or axis(first - 1))
                ):
                    add("그룹", r, first - 1, outer)
                break
        for info in keys[-4:]:
            add(*info)
    return tuple(labels)


def cycle_keys(steps):
    """Find actual back edges without confusing shared inputs with circular links."""
    edges = {s.key: s.inputs for s in steps}
    seen, active, cycles = set(), set(), []
    for root in edges:
        if root in seen:
            continue
        stack = [(root, False)]
        while stack:
            key, closing = stack.pop()
            if closing:
                active.discard(key)
            elif key in active:
                if key not in cycles:
                    cycles.append(key)
            elif key not in seen:
                seen.add(key)
                active.add(key)
                stack.append((key, True))
                stack.extend((v, False) for v in reversed(edges.get(key, ())))
    return tuple(cycles)


def months(text):
    if number := _english_month(text):
        return {number}
    match = _DATE_MONTH.fullmatch(text)
    return {int(match[1])} if match else {int(m) for m in _MONTH.findall(text)}


def _month(step):
    values = {m for label in step.labels if label.role == "기간" for m in months(label.text)}
    return next(iter(values)) if len(values) == 1 else None


def flow_xml(
    flow: Flow,
    workbook: str,
    source: str,
    status: str,
    *,
    mode="unknown",
    calc="unavailable",
    recalc=False,
    binary=False,
    max_bytes=MAX_FLOW_BYTES,
) -> str:
    """Compact, non-executable graph. Each address and each heading is written once."""
    ids = {step.key: f"c{i}" for i, step in enumerate(flow.steps, 1)}
    if len(ids) != len(flow.steps):
        raise ValueError("duplicate_flow_cell")
    headings = {}
    for s in flow.steps:
        for label in s.labels:
            headings.setdefault((s.key[0], label), f"h{len(headings) + 1}")

    def joined(keys):
        return " ".join(ids[k] for k in keys) or None

    # Encode one element at a time, bounding the total instead of first
    # materializing a multi-megabyte tree. Never interpolate workbook text.
    parts = []

    def emit(tag, fields, opening=False):
        nonlocal max_bytes
        attrs = {k: str(v) for k, v in fields.items() if v is not None}
        if any(_INVALID.search(v) for v in attrs.values()):
            raise ValueError("invalid_flow_character")
        part = ET.tostring(ET.Element(tag, attrs), encoding="unicode")
        if opening:
            part = part.removesuffix(" />") + ">"
        max_bytes -= len(part.encode("utf-8")) + 1
        if max_bytes < 0:
            raise ValueError("flow_size_limit")
        parts.append(part)

    partial = flow.issues or flow.cycles or any(s.issues for s in flow.steps)
    filtered = any(s.scope == "일치행만" for s in flow.steps)
    emit(
        "계산흐름",
        dict(
            버전="1",
            통합문서=workbook,
            값기준=source,
            계산결과상태=status,
            계산모드=mode,
            계산상태=calc,
            기준=joined(s.key for s in flow.steps if not s.depth),
            재계산요청="저장파일에서확인" if recalc else None,
            수식기준="XLSB토큰에서복원" if binary else None,
            셀수=len(ids),
            추적상태="일부" if partial else "일치행선별" if filtered else "정적참조확인",
            누락=",".join(flow.issues) or None,
            순환=joined(flow.cycles),
            제목기준="주변 셀에서 추정",
            연결기준="정적 참조. 실제 기여 여부는 별도 확인",
        ),
        True,
    )
    for (sheet, label), hid in headings.items():
        emit("제목", dict(id=hid, 시트=sheet, 주소=label.address, 종류=label.role, 값=label.text))
    months = {s.key: _month(s) for s in flow.steps}
    for s in flow.steps:
        sheet, coord = s.key
        refs = " ".join(headings[sheet, h] for h in s.labels)
        emit(
            "셀",
            dict(
                id=ids[s.key],
                시트=sheet,
                주소=coord,
                단계=s.depth,
                값종류=s.kind,
                값=s.value,
                표시단위="%" if s.percent else None,
                수식=s.formula,
                제목=refs or None,
                제목상태=None if refs else "미확인",
                입력=joined(s.inputs),
                일치입력=joined(s.matched),
                입력범위=s.scope,
                검색행수=s.searched,
                일치행수=s.matches,
                조회상태=s.match_status,
                검산=s.check,
                검산값=s.computed,
                숨긴시트="예" if s.hidden else None,
                누락=",".join(s.issues) or None,
            ),
        )
        for token, (target_sheet, area) in s.ranges:
            emit("이름참조", dict(셀=ids[s.key], 이름=token, 시트=target_sheet, 주소=area))
        if months[s.key] is not None:
            different = [k for k in s.inputs if months[k] and months[k] != months[s.key]]
            if different:
                emit("참조월차이", dict(결과=ids[s.key], 입력=joined(different), 판정="확인필요"))
    parts.append("</계산흐름>")
    if max_bytes < len(parts[-1].encode("utf-8")):
        raise ValueError("flow_size_limit")
    return "\n".join(parts)
