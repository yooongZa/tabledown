"""Render and read nested v2 tables and read legacy v1 group/cell XML."""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from itertools import chain, groupby
import re
import xml.etree.ElementTree as ET

from .formula_export import MAX_XML_BYTES, validate_xml_text
from .xml_lines import BoundedXmlLines

MAX_TABLE_XML_BYTES = MAX_XML_BYTES
_ROW_NAMES = {"행", "row", "record", "item", "entry", "tr"}
_GROUP_NAMES = {"열그룹", "group"}


class TableXmlTooLargeError(ValueError):
    """Table XML exceeded its UTF-8 byte budget."""


@dataclass(frozen=True)
class TableXmlTitle:
    address: str
    value: str


@dataclass(frozen=True)
class TableXmlMetadata:
    workbook: str
    sheet: str
    address: str
    row_count: int
    column_count: int
    header_row_count: int
    merge_areas: tuple[str, ...] = ()
    title_rows: tuple[TableXmlTitle, ...] = ()
    header_basis: str = "추정"
    blank_fill_enabled: bool = False
    blank_fill_cells: tuple[str, ...] = ()
    blank_fill_basis: str = "왼쪽키열_위우선_좌측보완"


def _metadata_attributes(meta):
    if meta is None:
        return {}
    counts = (meta.row_count, meta.column_count, meta.header_row_count)
    fills = meta.blank_fill_cells
    attrs = {
        "형식버전": "2", "통합문서": meta.workbook, "시트": meta.sheet, "주소": meta.address,
        "행수": str(meta.row_count), "열수": str(meta.column_count), "헤더행수": str(meta.header_row_count),
        "헤더기준": meta.header_basis, "병합범위": " ".join(meta.merge_areas), "제목수": str(len(meta.title_rows)),
    }
    for index, title in enumerate(meta.title_rows, 1):
        attrs[f"제목{index}주소"] = title.address
        attrs[f"제목{index}값"] = title.value
    attrs.update(빈칸채움="적용" if meta.blank_fill_enabled else "미적용",
                 빈칸채움기준=meta.blank_fill_basis, 빈칸채움수=str(len(fills)), 빈칸채움셀=" ".join(fills))
    for value in attrs.values():
        validate_xml_text(value)
    if any(type(n) is not int or n <= 0 for n in counts) or meta.header_row_count > meta.row_count:
        raise ValueError("표 원본 메타데이터가 올바르지 않습니다")
    if (type(meta.blank_fill_enabled) is not bool or (fills and not meta.blank_fill_enabled)
            or not all(fills) or len(set(fills)) != len(fills)):
        raise ValueError("빈칸 채움 메타데이터가 올바르지 않습니다")
    return attrs


# Expat applies a narrower Name production than XML 1.0 (5th edition).
_NAME_START = ("A-Za-z_\u00c0-\u00d6\u00d8-\u00f6\u00f8-\u02ff\u0370-\u037d\u037f-\u1fff"
               "\u200c-\u200d\u2070-\u218f\u2c00-\u2fef\u3001-\ud7ff\uf900-\ufdcf\ufdf0-\ufffd\U00010000-\U000effff")
_XML_NAME = re.compile(f"[{_NAME_START}][{_NAME_START}0-9.\u00b7\u0300-\u036f\u203f-\u2040-]*")


def _valid_xml_name(name):
    if name.lower().startswith("xml") or not _XML_NAME.fullmatch(name):
        return False
    try:
        ET.fromstring(f"<{name}/>")
    except ET.ParseError:
        return False
    return True


def _cell(row, col):
    return row[col] if col < len(row) else ""


def _ungrouped(headers, col, start):
    leaf = headers[-1][col]
    return all(not level[col].strip() or level[col] == leaf for level in headers[start:-1])


def _columns(headers, cols, level=0):
    """Each node is a source column index or a named group of nodes."""
    if level == len(headers) - 1:
        return list(cols)
    nodes = []
    labels = headers[level]
    for label, run in groupby(cols, lambda c: labels[c] if labels[c].strip() else ""):
        columns = list(run)
        if label:
            nodes.append((label, _columns(headers, columns, level + 1)))
        elif all(_ungrouped(headers, c, level + 1) for c in columns):
            nodes.extend(columns)
        else:
            nodes.extend(_columns(headers, columns, level + 1))
    return nodes


def model_to_xml(header_rows: list[list[str]], data_rows: list[list[str]], *,
                 indent: str = "  ", max_bytes: int | None = None,
                 metadata: TableXmlMetadata | None = None) -> str:
    if not header_rows or not header_rows[0]:
        raise ValueError("헤더가 없습니다")
    if not data_rows:
        raise ValueError("데이터 행이 없습니다")
    for row in chain(header_rows, data_rows):
        for value in row:
            validate_xml_text(value)
    root = _metadata_attributes(metadata)
    width = max(map(len, header_rows))
    headers = [row + [""] * (width - len(row)) for row in header_rows]
    leaves = headers[-1]
    key_count = next((col for col in range(width)
                      if not _ungrouped(headers, col, 0) or not _valid_xml_name(leaves[col])), width)
    columns = _columns(headers, range(key_count, width))
    if key_count and not any(isinstance(node, tuple) for node in columns):
        key_count = 0
        columns = _columns(headers, range(width))
    counts = Counter(leaves[key_count:])
    if max_bytes is None:
        max_bytes = MAX_TABLE_XML_BYTES
    if type(max_bytes) is not int or max_bytes <= 0:
        raise ValueError("XML 최대 크기는 양의 정수여야 합니다")
    lines = BoundedXmlLines(max_bytes, TableXmlTooLargeError, indent)

    def write_columns(nodes, row, depth):
        for node in nodes:
            if isinstance(node, int):
                name = leaves[node]
                index = str(node + 1) if not name.strip() or counts[name] > 1 else None
                lines.element(depth, "열", {"i": index, "n": name}, text=_cell(row, node))
            else:
                name, children = node
                lines.element(depth, "열그룹", {"이름": name}, opening=True)
                write_columns(children, row, depth + 1)
                lines.close(depth, "열그룹")

    def write_rows(rows, key=0):
        depth = key + 1
        if key + 1 < key_count:
            tag = leaves[key] + "그룹"
            for value, run in groupby(rows, lambda row: _cell(row, key)):
                lines.element(depth, tag, {"이름": value}, opening=True)
                write_rows(run, key + 1)
                lines.close(depth, tag)
        else:
            for row in rows:
                attrs = {leaves[key]: _cell(row, key)} if key_count else {}
                lines.element(depth, "행", attrs, opening=True)
                write_columns(columns, row, depth + 1)
                lines.close(depth, "행")

    lines.element(0, "표", root, opening=True)
    write_rows(data_rows)
    lines.close(0, "표")
    return lines.render()


def _local_name(tag):
    return tag.split("}", 1)[1] if tag.startswith("{") else tag


def _rows(node, keys=()):
    for child in node:
        tag = _local_name(child.tag)
        if tag.lower() in _ROW_NAMES:
            attrs = tuple((_local_name(k), v) for k, v in child.attrib.items())
            yield keys + attrs, child
        elif tag.endswith("그룹") and tag != "그룹":
            if not len(child):
                raise ValueError("empty vertical group")
            yield from _rows(child, keys + ((tag[:-2], child.get("이름", "")),))
        else:
            raise ValueError("unexpected node under table")


def _leaves(node, path=()):
    """Yield labels and values together, checking every v1/v2 column node."""
    for child in node:
        tag = _local_name(child.tag)
        if tag.lower() in _GROUP_NAMES:
            if not len(child):
                raise ValueError("empty group")
            label = child.get("이름") or child.get("name") or tag
            children = _leaves(child, path + (label,))
            if tag in _GROUP_NAMES:
                yield from children
                continue
            # Legacy uppercase group tags pass validation but read as one leaf.
            for _ in children:
                pass
        elif tag.lower() not in {"열", "cell"}:
            raise ValueError("unexpected node")
        elif len(child):
            raise ValueError("nested cell")
        yield path + (child.get("n", child.get("name", tag)),), child.text or ""


def _read_rows(xml):
    xml = xml.strip()
    if not xml.startswith("<"):
        raise ValueError("not xml")
    try:
        rows = list(_rows(ET.fromstring(xml)))
    except ET.ParseError as exc:
        raise ValueError("xml parse error") from exc
    if not rows:
        raise ValueError("no rows")
    if len({_local_name(row.tag) for _, row in rows}) != 1:
        raise ValueError("inconsistent row tags")
    for keys, row in rows:
        if not len(row):
            raise ValueError("row without cells")
        yield keys, _leaves(row)


def is_table_xml(text: str) -> bool:
    try:
        for _, leaves in _read_rows(text):
            for _ in leaves:
                pass
    except ValueError:
        return False
    return True


def table_xml_to_model(xml: str) -> tuple[list[list[str]], list[list[str]]]:
    rows = _read_rows(xml)
    keys, first = next(rows)
    paths, values = zip(*first)
    depth = max(map(len, paths))
    # Leaf names are bottom-aligned, ancestor groups are top-aligned.
    columns = [path[:-1] + ("",) * (depth - len(path)) + path[-1:] for path in paths]
    headers = [[name for name, _ in keys] + list(level) for level in zip(*columns)]
    data = [[value for _, value in keys] + list(values)]
    for keys, leaves in rows:
        data.append([value for _, value in keys] + [value for _, value in leaves])
    return headers, data


def table_xml_to_rows(xml: str) -> list[list[str]]:
    headers, data = table_xml_to_model(xml)
    names = []
    for column in zip(*headers):
        labels = filter(None, (label.strip() for label in column))
        names.append(" ".join(label for label, _ in groupby(labels)))
    return [names, *data]


def table_xml_to_markdown(xml: str) -> str:
    rows = table_xml_to_rows(xml)
    width = max(map(len, rows))
    rows.insert(1, ["---"] * width)

    def markdown_cell(value):
        value = value.replace("\r\n", "\n").replace("\r", "\n").replace("|", "\\|")
        return "<br>".join(" ".join(line.split()) for line in value.split("\n")) or " "

    return "\n".join("| " + " | ".join(markdown_cell(_cell(row, col)) for col in range(width)) + " |"
                     for row in rows)
