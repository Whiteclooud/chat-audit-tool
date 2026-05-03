from __future__ import annotations

import argparse
import csv
import math
import posixpath
import re
import unicodedata
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from functools import lru_cache
from pathlib import Path
from typing import Callable, Iterable
from xml.etree import ElementTree as ET

from default_rule_data import DEFAULT_RULE_ROWS

SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

DEFAULT_CHAT_FILE = "灯塔5.3 22-8.xlsx"
DEFAULT_RULE_FILE = "拉人.xlsx"
DEFAULT_HIGH_CONFIDENCE_SCORE = 10

URL_RE = re.compile(r"(https?://\S+|discord\.gg/\S+|t\.me/\S+|wa\.me/\S+|line\.me/\S+)", re.IGNORECASE)
PHONE_RE = re.compile(r"(?:\+?\d[\s().-]*){7,}")
AT_HANDLE_RE = re.compile(r"@\s*[a-z0-9][a-z0-9_]{2,20}", re.IGNORECASE)
LETTER_DIGIT_TOKEN_RE = re.compile(r"^[a-z0-9_@+]{4,20}$", re.IGNORECASE)
TOKEN_RE = re.compile(r"[a-z0-9\u4e00-\u9fff@+]+", re.IGNORECASE)
MULTI_STAR_RE = re.compile(r"\*{3,}")
CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")
GAME_TAG_RE = re.compile(r"\[[0-9A-Za-z&_\-]{3,}\]")

STRONG_ROOTS = {
    "discord",
    "telegram",
    "whatsapp",
    "wechat",
    "weixin",
    "instagram",
    "snapchat",
    "freefire",
}
MEDIUM_ROOTS = {
    "line",
    "dc",
    "tg",
    "ig",
    "whatapp",
    "whatisapp",
    "whatpp",
    "wechatid",
}
CHINESE_STRONG_TERMS = {
    "微信",
    "薇信",
    "威信",
    "徵信",
    "微訊",
    "电报",
    "紙飛機",
    "纸飞机",
    "飞机",
}
CHINESE_MEDIUM_TERMS = {
    "賴",
    "赖",
    "濑",
    "籁",
}
CONTACT_VERBS = {
    "add",
    "search",
    "join",
    "contact",
    "message",
    "group",
    "server",
    "link",
    "invite",
}

LEET_TRANSLATION = str.maketrans(
    {
        "0": "o",
        "1": "i",
        "3": "e",
        "4": "a",
        "5": "s",
        "6": "g",
        "7": "t",
        "8": "b",
    }
)

CONFUSABLE_REPLACEMENTS = {
    "Ꭰ": "d",
    "Ⅾ": "d",
    "ⅾ": "d",
    "ɪ": "i",
    "ı": "i",
    "Ι": "i",
    "І": "i",
    "ⅼ": "l",
    "ⵏ": "n",
    "•": ".",
    "·": ".",
    "・": ".",
    "‧": ".",
    "∙": ".",
    "⋅": ".",
    "．": ".",
    "。": ".",
    "﹒": ".",
    "＿": "_",
    "－": "-",
    "—": "-",
    "–": "-",
    "＋": "+",
    "＠": "@",
}

ET.register_namespace("", SPREADSHEET_NS)
ET.register_namespace("r", REL_NS)


@dataclass
class ChatRow:
    row_number: int
    sender: str
    record_time_raw: str
    record_time_text: str
    original_text: str
    masked_text: str
    senderid: str


@dataclass
class ChatColumnMapping:
    sender_col: str
    record_time_col: str
    original_text_col: str
    masked_text_col: str
    senderid_col: str
    layout_name: str


@dataclass
class RuleBook:
    bait_phrases: set[str] = field(default_factory=set)
    bait_collapsed: set[str] = field(default_factory=set)
    keyword_terms: set[str] = field(default_factory=set)
    keyword_collapsed: set[str] = field(default_factory=set)
    strong_terms: set[str] = field(default_factory=set)
    strong_collapsed: set[str] = field(default_factory=set)
    medium_terms: set[str] = field(default_factory=set)
    medium_collapsed: set[str] = field(default_factory=set)
    known_handles: set[str] = field(default_factory=set)
    known_handle_collapsed: set[str] = field(default_factory=set)


@dataclass
class RowEvidence:
    row: ChatRow
    score: int
    severity: str
    reasons: list[str]
    flags: set[str]


@dataclass
class SenderProfile:
    sender: str
    senderid: str
    total_score: int = 0
    max_score: int = 0
    suspicious_rows: list[int] = field(default_factory=list)
    reason_counter: dict[str, int] = field(default_factory=lambda: defaultdict(int))
    has_bait: bool = False
    has_handle: bool = False
    has_masked: bool = False
    has_contact_keyword: bool = False
    has_strong_contact: bool = False


@dataclass
class NormalizedText:
    original: str
    base: str
    loose: str
    collapsed: str
    leet_collapsed: str
    tokens: list[str]


@dataclass
class DetectionRun:
    chat_path: Path
    rulebook_path: Path
    rule_source: str
    layout: ChatColumnMapping
    chat_rows: list[ChatRow]
    evidences: list[RowEvidence]
    suspicious_rows: list[RowEvidence]
    suspicious_profiles: list[SenderProfile]


def qn(namespace: str, tag: str) -> str:
    return f"{{{namespace}}}{tag}"


def runtime_directory() -> Path:
    import sys

    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def find_default_rulebook_path() -> Path | None:
    candidate = runtime_directory() / DEFAULT_RULE_FILE
    if candidate.exists():
        return candidate
    return None


def normalize_sheet_path(target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))


def split_cell_ref(cell_ref: str) -> tuple[str, int]:
    match = CELL_REF_RE.match(cell_ref.upper())
    if not match:
        raise ValueError(f"Unsupported cell reference: {cell_ref}")
    return match.group(1), int(match.group(2))


def parse_shared_strings(workbook_zip: zipfile.ZipFile) -> list[str]:
    try:
        raw_xml = workbook_zip.read("xl/sharedStrings.xml")
    except KeyError:
        return []

    root = ET.fromstring(raw_xml)
    values: list[str] = []
    for si in root.findall(qn(SPREADSHEET_NS, "si")):
        values.append("".join(node.text or "" for node in si.findall(f".//{qn(SPREADSHEET_NS, 't')}")))
    return values


def parse_sheet_manifest(workbook_zip: zipfile.ZipFile) -> list[tuple[str, str]]:
    workbook_root = ET.fromstring(workbook_zip.read("xl/workbook.xml"))
    rels_root = ET.fromstring(workbook_zip.read("xl/_rels/workbook.xml.rels"))
    relationship_map = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rels_root.findall(qn(PACKAGE_REL_NS, "Relationship"))
    }

    sheets_parent = workbook_root.find(qn(SPREADSHEET_NS, "sheets"))
    if sheets_parent is None:
        return []

    sheets: list[tuple[str, str]] = []
    for sheet in sheets_parent.findall(qn(SPREADSHEET_NS, "sheet")):
        rel_id = sheet.attrib.get(qn(REL_NS, "id"))
        if not rel_id:
            continue
        target = relationship_map.get(rel_id)
        if not target:
            continue
        sheets.append((sheet.attrib.get("name", "Sheet1"), normalize_sheet_path(target)))
    return sheets


def read_inline_string(cell: ET.Element) -> str:
    return "".join(node.text or "" for node in cell.findall(f".//{qn(SPREADSHEET_NS, 't')}"))


def read_cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return read_inline_string(cell)

    value_node = cell.find(qn(SPREADSHEET_NS, "v"))
    if value_node is None or value_node.text is None:
        return ""

    value = value_node.text
    if cell_type == "s":
        index = int(value)
        return shared_strings[index] if 0 <= index < len(shared_strings) else ""
    return value


def iter_first_sheet_rows(workbook_path: str) -> Iterable[tuple[int, dict[str, str]]]:
    with zipfile.ZipFile(workbook_path, "r") as workbook_zip:
        shared_strings = parse_shared_strings(workbook_zip)
        sheet_manifest = parse_sheet_manifest(workbook_zip)
        if not sheet_manifest:
            return
        _, sheet_path = sheet_manifest[0]
        root = ET.fromstring(workbook_zip.read(sheet_path))
        sheet_data = root.find(qn(SPREADSHEET_NS, "sheetData"))
        if sheet_data is None:
            return

        for row_element in sheet_data.findall(qn(SPREADSHEET_NS, "row")):
            row_number = int(row_element.attrib.get("r", "0"))
            row_values: dict[str, str] = {}
            for cell in row_element.findall(qn(SPREADSHEET_NS, "c")):
                cell_ref = cell.attrib.get("r")
                if not cell_ref:
                    continue
                column_letter, _ = split_cell_ref(cell_ref)
                row_values[column_letter] = read_cell_value(cell, shared_strings)
            yield row_number, row_values


def normalize_header_text(text: str) -> str:
    return normalize_text(text).collapsed


def detect_chat_column_mapping(chat_path: str) -> ChatColumnMapping:
    header_row: dict[str, str] | None = None
    for row_number, row_values in iter_first_sheet_rows(chat_path):
        if row_number == 1:
            header_row = row_values
            break

    if not header_row:
        raise ValueError("聊天记录 Excel 缺少表头，无法识别列结构。")

    normalized_headers = {column: normalize_header_text(value) for column, value in header_row.items()}

    extracted_layout = {
        "A": "发送者",
        "B": "记录时间",
        "C": "原文内容",
        "D": "替换后内容",
        "E": "senderid",
    }
    source_layout = {
        "A": "发送者",
        "B": "记录时间",
        "R": "原文内容",
        "S": "替换后内容",
        "X": "senderid",
    }

    def layout_matches(layout: dict[str, str]) -> bool:
        for column, expected in layout.items():
            actual = normalized_headers.get(column, "")
            if actual != normalize_header_text(expected):
                return False
        return True

    if layout_matches(extracted_layout):
        return ChatColumnMapping(
            sender_col="A",
            record_time_col="B",
            original_text_col="C",
            masked_text_col="D",
            senderid_col="E",
            layout_name="extracted",
        )

    if layout_matches(source_layout):
        return ChatColumnMapping(
            sender_col="A",
            record_time_col="B",
            original_text_col="R",
            masked_text_col="S",
            senderid_col="X",
            layout_name="source",
        )

    raise ValueError(
        "无法识别聊天记录 Excel 的列结构。支持两种格式："
        "提取副本 A/B/C/D/E，或原始总表 A/B/R/S/X。"
    )


def excel_serial_to_text(serial_text: str) -> str:
    try:
        serial_value = float(serial_text)
    except (TypeError, ValueError):
        return serial_text

    if math.isnan(serial_value) or math.isinf(serial_value):
        return serial_text

    base = datetime(1899, 12, 30)
    converted = base + timedelta(days=serial_value)
    return converted.strftime("%Y-%m-%d %H:%M:%S")


@lru_cache(maxsize=32768)
def normalize_base_text(text: str) -> str:
    text = GAME_TAG_RE.sub(" ", text)
    normalized = unicodedata.normalize("NFKC", text)
    normalized = "".join(CONFUSABLE_REPLACEMENTS.get(ch, ch) for ch in normalized)
    normalized = "".join(
        ch for ch in unicodedata.normalize("NFKD", normalized) if not unicodedata.combining(ch)
    )
    return normalized.casefold()


@lru_cache(maxsize=32768)
def normalize_text(text: str) -> NormalizedText:
    base = normalize_base_text(text)
    loose_chars: list[str] = []
    for char in base:
        if char.isalnum() or "\u4e00" <= char <= "\u9fff" or char in {"@", "+"}:
            loose_chars.append(char)
        else:
            loose_chars.append(" ")
    loose = re.sub(r"\s+", " ", "".join(loose_chars)).strip()
    collapsed = "".join(char for char in loose if not char.isspace())
    leet_collapsed = collapsed.translate(LEET_TRANSLATION)
    tokens = TOKEN_RE.findall(loose)
    return NormalizedText(
        original=text,
        base=base,
        loose=loose,
        collapsed=collapsed,
        leet_collapsed=leet_collapsed,
        tokens=tokens,
    )


def levenshtein_at_most(source: str, target: str, limit: int) -> int:
    if abs(len(source) - len(target)) > limit:
        return limit + 1

    previous = list(range(len(target) + 1))
    for row_index, source_char in enumerate(source, start=1):
        current = [row_index]
        row_min = current[0]
        for col_index, target_char in enumerate(target, start=1):
            cost = 0 if source_char == target_char else 1
            value = min(
                previous[col_index] + 1,
                current[col_index - 1] + 1,
                previous[col_index - 1] + cost,
            )
            current.append(value)
            if value < row_min:
                row_min = value
        if row_min > limit:
            return limit + 1
        previous = current
    return previous[-1]


def canonical_contact_match(token: str) -> tuple[str | None, str | None]:
    if not token:
        return None, None

    if token in CHINESE_STRONG_TERMS:
        return token, "strong"
    if token in CHINESE_MEDIUM_TERMS:
        return token, "medium"

    for root in STRONG_ROOTS:
        if token == root:
            return root, "strong"
        if len(token) >= max(6, len(root) - 1) and root in token:
            return root, "strong"
        if len(token) >= max(5, len(root) - 2) and levenshtein_at_most(token, root, 2) <= 2:
            return root, "strong"

    for root in MEDIUM_ROOTS:
        if token == root:
            return root, "medium"
        if len(root) >= 4 and len(token) >= len(root) and root in token:
            return root, "medium"
        if len(root) >= 4 and len(token) >= len(root) - 1 and levenshtein_at_most(token, root, 1) <= 1:
            return root, "medium"

    return None, None


def looks_like_handle(term: str) -> bool:
    collapsed = normalize_text(term).collapsed
    if not collapsed:
        return False
    if collapsed.startswith("@"):
        collapsed = collapsed[1:]
    if not (4 <= len(collapsed) <= 20):
        return False
    return any(ch.isalpha() for ch in collapsed) and any(ch.isdigit() for ch in collapsed)


def split_multiline_cell(text: str) -> list[str]:
    return [item.strip() for item in re.split(r"[\r\n]+", text) if item.strip()]


def build_rulebook_from_rows(rows: Iterable[tuple[str, str, str]]) -> RuleBook:
    rulebook = RuleBook()
    for bait_raw, keyword_raw, variants_raw in rows:
        bait_phrase = bait_raw.strip()
        keyword_term = keyword_raw.strip()
        variant_terms = split_multiline_cell(variants_raw)

        if bait_phrase:
            bait_normalized = normalize_text(bait_phrase)
            rulebook.bait_phrases.add(bait_normalized.loose)
            rulebook.bait_collapsed.add(bait_normalized.collapsed)

        for raw_term in [keyword_term, *variant_terms]:
            term = raw_term.strip()
            if not term:
                continue

            normalized = normalize_text(term)
            collapsed_length = len(normalized.collapsed)
            if not normalized.collapsed:
                continue
            rulebook.keyword_terms.add(normalized.loose)
            rulebook.keyword_collapsed.add(normalized.collapsed)

            canonical, strength = canonical_contact_match(normalized.leet_collapsed or normalized.collapsed)
            if canonical:
                if strength == "strong":
                    rulebook.strong_terms.add(normalized.loose)
                    rulebook.strong_collapsed.add(normalized.leet_collapsed or normalized.collapsed)
                else:
                    rulebook.medium_terms.add(normalized.loose)
                    rulebook.medium_collapsed.add(normalized.leet_collapsed or normalized.collapsed)
                continue

            if collapsed_length >= 4 and looks_like_handle(term):
                rulebook.known_handles.add(normalized.loose)
                rulebook.known_handle_collapsed.add(normalized.collapsed)

    for term in CHINESE_STRONG_TERMS:
        normalized = normalize_text(term)
        rulebook.strong_terms.add(normalized.loose)
        rulebook.strong_collapsed.add(normalized.collapsed)

    for term in CHINESE_MEDIUM_TERMS:
        normalized = normalize_text(term)
        rulebook.medium_terms.add(normalized.loose)
        rulebook.medium_collapsed.add(normalized.collapsed)

    for term in STRONG_ROOTS:
        normalized = normalize_text(term)
        rulebook.strong_terms.add(normalized.loose)
        rulebook.strong_collapsed.add(normalized.collapsed)

    for term in MEDIUM_ROOTS:
        normalized = normalize_text(term)
        rulebook.medium_terms.add(normalized.loose)
        rulebook.medium_collapsed.add(normalized.collapsed)

    return rulebook


def load_rulebook(rulebook_path: str | None = None) -> tuple[RuleBook, str, Path]:
    if rulebook_path:
        candidate = Path(rulebook_path).expanduser().resolve()
        if not candidate.exists():
            raise FileNotFoundError(f"规则 Excel 不存在: {candidate}")
        rows: list[tuple[str, str, str]] = []
        for row_number, row_values in iter_first_sheet_rows(str(candidate)):
            if row_number == 1:
                continue
            rows.append(
                (
                    row_values.get("A", ""),
                    row_values.get("B", ""),
                    row_values.get("C", ""),
                )
            )
        return build_rulebook_from_rows(rows), f"external:{candidate}", candidate

    default_rulebook = find_default_rulebook_path()
    if default_rulebook is not None:
        return load_rulebook(str(default_rulebook))

    return (
        build_rulebook_from_rows(DEFAULT_RULE_ROWS),
        "embedded_default_rules",
        runtime_directory() / DEFAULT_RULE_FILE,
    )


def load_chat_rows(chat_path: str, mapping: ChatColumnMapping | None = None) -> list[ChatRow]:
    if mapping is None:
        mapping = detect_chat_column_mapping(chat_path)

    rows: list[ChatRow] = []
    for row_number, row_values in iter_first_sheet_rows(chat_path):
        if row_number == 1:
            continue
        rows.append(
            ChatRow(
                row_number=row_number,
                sender=row_values.get(mapping.sender_col, "").strip(),
                record_time_raw=row_values.get(mapping.record_time_col, "").strip(),
                record_time_text=excel_serial_to_text(row_values.get(mapping.record_time_col, "").strip()),
                original_text=row_values.get(mapping.original_text_col, "").strip(),
                masked_text=row_values.get(mapping.masked_text_col, "").strip(),
                senderid=row_values.get(mapping.senderid_col, "").strip(),
            )
        )
    return rows


def contains_any_term(message: NormalizedText, loose_terms: set[str], collapsed_terms: set[str]) -> list[str]:
    hits: list[str] = []
    for loose_term in loose_terms:
        collapsed_term = collapsed_from_loose_term(loose_term)
        if term_matches(message, loose_term, collapsed_term):
            hits.append(loose_term)
    for collapsed_term in collapsed_terms:
        if term_matches(message, "", collapsed_term):
            hits.append(collapsed_term)
    return sorted(set(hits))


def contains_cjk(text: str) -> bool:
    return any("\u4e00" <= char <= "\u9fff" for char in text)


@lru_cache(maxsize=4096)
def collapsed_from_loose_term(loose_term: str) -> str:
    return normalize_text(loose_term).collapsed


def term_matches(message: NormalizedText, loose_term: str, collapsed_term: str) -> bool:
    token = collapsed_term or collapsed_from_loose_term(loose_term)
    if not token:
        return False

    if contains_cjk(loose_term) or contains_cjk(token):
        return (
            (bool(loose_term) and loose_term in message.loose)
            or token in message.collapsed
            or token in message.leet_collapsed
        )

    if " " in loose_term:
        return (
            (bool(loose_term) and loose_term in message.loose)
            or token in message.collapsed
            or token in message.leet_collapsed
        )

    if token.startswith("@") or token.startswith("+"):
        return token in message.collapsed or token in message.leet_collapsed

    if len(token) <= 3:
        return token in message.tokens

    if token in message.tokens:
        return True

    if token == message.collapsed or token == message.leet_collapsed:
        return True

    if len(token) >= 6 and (token in message.collapsed or token in message.leet_collapsed):
        return True

    return False


def find_canonical_hits(message: NormalizedText) -> tuple[list[str], list[str]]:
    strong_hits: set[str] = set()
    medium_hits: set[str] = set()

    candidates = set(message.tokens)
    if 1 <= len(message.collapsed) <= 30:
        candidates.add(message.collapsed)
    if 1 <= len(message.leet_collapsed) <= 30:
        candidates.add(message.leet_collapsed)

    for candidate in candidates:
        canonical, strength = canonical_contact_match(candidate)
        if not canonical:
            continue
        if strength == "strong":
            strong_hits.add(canonical)
        else:
            medium_hits.add(canonical)

    return sorted(strong_hits), sorted(medium_hits)


def short_handle_candidate(message: NormalizedText) -> bool:
    if not message.original or len(message.original) > 24:
        return False

    collapsed = message.collapsed
    if collapsed.startswith("@"):
        collapsed = collapsed[1:]

    if not (4 <= len(collapsed) <= 20):
        return False
    if collapsed in STRONG_ROOTS or collapsed in MEDIUM_ROOTS:
        return False
    if not LETTER_DIGIT_TOKEN_RE.match(collapsed):
        return False
    return any(ch.isalpha() for ch in collapsed) and any(ch.isdigit() for ch in collapsed)


def masked_diff_suspicious(row: ChatRow) -> bool:
    if not row.masked_text or row.masked_text == row.original_text:
        return False
    if "*" in row.masked_text or MULTI_STAR_RE.search(row.masked_text):
        return True
    return normalize_text(row.masked_text).collapsed != normalize_text(row.original_text).collapsed


def extract_phone_candidates(text: str) -> list[str]:
    results: list[str] = []
    for match in PHONE_RE.finditer(text):
        digits = re.sub(r"\D", "", match.group(0))
        if len(digits) >= 10 or match.group(0).strip().startswith("+"):
            results.append(match.group(0).strip())
    return results


def analyze_row(row: ChatRow, rulebook: RuleBook) -> RowEvidence:
    original = normalize_text(row.original_text)
    masked = normalize_text(row.masked_text)

    score = 0
    reasons: list[str] = []
    flags: set[str] = set()

    phone_candidates = extract_phone_candidates(row.original_text)
    if phone_candidates:
        score += 5
        flags.add("phone")
        reasons.append(f"包含疑似手机号/外部联系号码: {phone_candidates[0]}")

    if URL_RE.search(row.original_text):
        score += 6
        flags.add("link")
        reasons.append("包含外部联系链接")

    strong_term_hits = contains_any_term(original, rulebook.strong_terms, rulebook.strong_collapsed)
    medium_term_hits = contains_any_term(original, rulebook.medium_terms, rulebook.medium_collapsed)
    strong_canonical_hits, medium_canonical_hits = find_canonical_hits(original)

    strong_hits = sorted(set(strong_term_hits + strong_canonical_hits))
    medium_hits = sorted(set(medium_term_hits + medium_canonical_hits))

    if strong_hits:
        score += 4
        flags.add("strong_contact")
        sample = ", ".join(strong_hits[:3])
        reasons.append(f"命中强联系方式关键词: {sample}")

    if medium_hits:
        score += 2
        flags.add("medium_contact")
        sample = ", ".join(medium_hits[:3])
        reasons.append(f"命中中等风险关键词: {sample}")

    bait_hits = contains_any_term(original, rulebook.bait_phrases, rulebook.bait_collapsed)
    if bait_hits:
        score += 1
        flags.add("bait")
        reasons.append("命中拉人常用搭话/引导语")

    keyword_hits = contains_any_term(original, rulebook.keyword_terms, rulebook.keyword_collapsed)
    if keyword_hits and not strong_hits:
        score += 1
        flags.add("keyword")
        reasons.append("命中规则表中的可疑关键词变体")

    known_handle_hits = contains_any_term(original, rulebook.known_handles, rulebook.known_handle_collapsed)
    if known_handle_hits:
        score += 3
        flags.add("known_handle")
        reasons.append(f"命中已知外部联系ID样式: {known_handle_hits[0]}")

    if AT_HANDLE_RE.search(original.loose):
        score += 2
        flags.add("at_handle")
        reasons.append("包含疑似 @ 联系ID")

    if short_handle_candidate(original):
        score += 2
        flags.add("short_handle")
        reasons.append("消息本身像一个短联系ID/账号")

    if masked_diff_suspicious(row):
        score += 2
        flags.add("masked")
        reasons.append("原文与屏蔽后文本差异明显")
        if strong_hits or medium_hits or phone_candidates:
            score += 1

    if row.original_text and row.original_text != row.masked_text and masked.collapsed and masked.collapsed != original.collapsed:
        flags.add("replacement_changed")

    if any(verb in original.tokens for verb in CONTACT_VERBS) and (strong_hits or medium_hits):
        score += 1
        flags.add("invite_action")
        reasons.append("出现邀请/添加类动作词")

    if len(set(reasons)) != len(reasons):
        reasons = list(dict.fromkeys(reasons))

    if score >= 7:
        severity = "high"
    elif score >= 4:
        severity = "medium"
    elif score >= 1:
        severity = "low"
    else:
        severity = "none"

    return RowEvidence(row=row, score=score, severity=severity, reasons=reasons, flags=flags)


def build_sender_profiles(evidences: list[RowEvidence]) -> dict[str, SenderProfile]:
    profiles: dict[str, SenderProfile] = {}
    for evidence in evidences:
        senderid = evidence.row.senderid or evidence.row.sender
        profile = profiles.setdefault(
            senderid,
            SenderProfile(sender=evidence.row.sender, senderid=senderid),
        )
        profile.total_score += evidence.score
        profile.max_score = max(profile.max_score, evidence.score)
        if evidence.score > 0:
            profile.suspicious_rows.append(evidence.row.row_number)
        for reason in evidence.reasons:
            profile.reason_counter[reason] += 1
        if "bait" in evidence.flags:
            profile.has_bait = True
        if {"short_handle", "at_handle", "known_handle", "phone"} & evidence.flags:
            profile.has_handle = True
        if "masked" in evidence.flags:
            profile.has_masked = True
        if {"medium_contact", "strong_contact"} & evidence.flags:
            profile.has_contact_keyword = True
        if "strong_contact" in evidence.flags or "link" in evidence.flags or "phone" in evidence.flags:
            profile.has_strong_contact = True
    return profiles


def is_suspicious_sender(profile: SenderProfile) -> bool:
    if profile.has_strong_contact:
        return True
    if profile.max_score >= 4:
        return True
    if profile.total_score >= 6:
        return True
    if profile.has_bait and profile.has_handle and (profile.has_masked or profile.has_contact_keyword):
        return True
    return False


def write_row_report(output_path: str, rows: list[RowEvidence]) -> None:
    with open(output_path, "w", encoding="utf-8-sig", newline="") as file_obj:
        writer = csv.writer(file_obj)
        writer.writerow(
            [
                "row_number",
                "sender",
                "senderid",
                "record_time",
                "score",
                "severity",
                "reasons",
                "original_text",
                "masked_text",
            ]
        )
        for evidence in rows:
            writer.writerow(
                [
                    evidence.row.row_number,
                    evidence.row.sender,
                    evidence.row.senderid,
                    evidence.row.record_time_text,
                    evidence.score,
                    evidence.severity,
                    "；".join(evidence.reasons),
                    evidence.row.original_text,
                    evidence.row.masked_text,
                ]
            )


def write_sender_report(output_path: str, profiles: list[SenderProfile]) -> None:
    with open(output_path, "w", encoding="utf-8-sig", newline="") as file_obj:
        writer = csv.writer(file_obj)
        writer.writerow(
            [
                "senderid",
                "sender",
                "total_score",
                "max_score",
                "suspicious_row_count",
                "suspicious_rows",
                "top_reasons",
            ]
        )
        for profile in profiles:
            sorted_reasons = sorted(profile.reason_counter.items(), key=lambda item: (-item[1], item[0]))
            top_reasons = "；".join(f"{reason} x{count}" for reason, count in sorted_reasons[:5])
            writer.writerow(
                [
                    profile.senderid,
                    profile.sender,
                    profile.total_score,
                    profile.max_score,
                    len(profile.suspicious_rows),
                    ",".join(str(row_number) for row_number in sorted(set(profile.suspicious_rows))),
                    top_reasons,
                ]
            )


def default_output_paths(chat_path: str, output_dir: str | None = None) -> tuple[str, str]:
    source = Path(chat_path)
    base_dir = Path(output_dir).resolve() if output_dir else runtime_directory()
    row_path = base_dir / f"{source.stem}_异常对话.csv"
    sender_path = base_dir / f"{source.stem}_异常玩家.csv"
    return str(row_path), str(sender_path)


def default_high_confidence_output_paths(chat_path: str, output_dir: str | None = None) -> tuple[str, str]:
    source = Path(chat_path)
    base_dir = Path(output_dir).resolve() if output_dir else runtime_directory()
    row_path = base_dir / f"{source.stem}_高置信异常对话.csv"
    sender_path = base_dir / f"{source.stem}_高置信异常玩家.csv"
    return str(row_path), str(sender_path)


def build_high_confidence_reports(
    suspicious_rows: list[RowEvidence],
    suspicious_profiles: list[SenderProfile],
    threshold: int,
) -> tuple[list[RowEvidence], list[SenderProfile]]:
    high_rows = [row for row in suspicious_rows if row.score >= threshold]
    sender_ids = {row.row.senderid or row.row.sender for row in high_rows}
    high_profiles = [profile for profile in suspicious_profiles if profile.senderid in sender_ids]
    high_profiles.sort(key=lambda item: (-item.max_score, -item.total_score, item.senderid))
    return high_rows, high_profiles


def run_detection_pipeline(
    chat_file: str,
    rulebook_file: str | None,
    progress_callback: Callable[[str], None] | None = None,
) -> DetectionRun:
    chat_path = Path(chat_file).expanduser().resolve()

    if not chat_path.exists():
        raise FileNotFoundError(f"聊天记录 Excel 不存在: {chat_path}")

    def emit(message: str) -> None:
        if progress_callback is not None:
            progress_callback(message)

    emit("正在识别聊天记录列结构...")
    layout = detect_chat_column_mapping(str(chat_path))
    emit(f"已识别聊天记录布局: {layout.layout_name}")

    emit("正在读取规则表...")
    rulebook, rule_source, rulebook_path = load_rulebook(rulebook_file)
    if rule_source == "embedded_default_rules":
        emit("未提供可用规则文件，正在使用程序内置默认规则。")
    else:
        emit(f"已加载规则来源: {rulebook_path}")

    emit("正在读取聊天记录...")
    chat_rows = load_chat_rows(str(chat_path), mapping=layout)
    total_rows = len(chat_rows)
    emit(f"已读取 {total_rows} 行聊天记录。")

    emit("正在分析可疑对话...")
    evidences: list[RowEvidence] = []
    notify_step = max(1, total_rows // 20) if total_rows else 1
    for index, row in enumerate(chat_rows, start=1):
        evidences.append(analyze_row(row, rulebook))
        if index == total_rows or index % notify_step == 0:
            emit(f"已分析 {index}/{total_rows} 行。")

    emit("正在聚合异常发送者...")
    profiles = build_sender_profiles(evidences)

    suspicious_sender_ids = {
        senderid for senderid, profile in profiles.items() if is_suspicious_sender(profile)
    }
    suspicious_rows = [
        evidence
        for evidence in evidences
        if (evidence.row.senderid or evidence.row.sender) in suspicious_sender_ids and evidence.score >= 1
    ]
    suspicious_rows.sort(key=lambda item: (-item.score, item.row.row_number))

    suspicious_profiles = [profiles[senderid] for senderid in suspicious_sender_ids]
    suspicious_profiles.sort(key=lambda item: (-item.max_score, -item.total_score, item.senderid))

    return DetectionRun(
        chat_path=chat_path,
        rulebook_path=rulebook_path,
        rule_source=rule_source,
        layout=layout,
        chat_rows=chat_rows,
        evidences=evidences,
        suspicious_rows=suspicious_rows,
        suspicious_profiles=suspicious_profiles,
    )


def export_detection_run(
    detection_run: DetectionRun,
    rows_output: str,
    senders_output: str,
    high_rows_output: str | None = None,
    high_senders_output: str | None = None,
    high_confidence_score: int = DEFAULT_HIGH_CONFIDENCE_SCORE,
) -> tuple[list[RowEvidence], list[SenderProfile]]:
    write_row_report(rows_output, detection_run.suspicious_rows)
    write_sender_report(senders_output, detection_run.suspicious_profiles)

    high_rows: list[RowEvidence] = []
    high_profiles: list[SenderProfile] = []
    if high_rows_output and high_senders_output:
        high_rows, high_profiles = build_high_confidence_reports(
            detection_run.suspicious_rows,
            detection_run.suspicious_profiles,
            high_confidence_score,
        )
        write_row_report(high_rows_output, high_rows)
        write_sender_report(high_senders_output, high_profiles)

    return high_rows, high_profiles


def build_parser() -> argparse.ArgumentParser:
    default_rulebook = find_default_rulebook_path()
    parser = argparse.ArgumentParser(
        description="Find suspicious chat rows and sender IDs that may be inviting players to external contact channels."
    )
    parser.add_argument("chat_file", nargs="?", default=DEFAULT_CHAT_FILE, help=f"Chat workbook path. Default: {DEFAULT_CHAT_FILE}")
    parser.add_argument(
        "--rulebook",
        default=str(default_rulebook) if default_rulebook is not None else "",
        help="Rule workbook path. Leave empty to use the program's built-in default rules.",
    )
    parser.add_argument(
        "--output-dir",
        default=str(runtime_directory()),
        help="Directory for output CSV files. Default: executable directory.",
    )
    parser.add_argument("--rows-output", help="CSV path for suspicious row output.")
    parser.add_argument("--senders-output", help="CSV path for suspicious sender summary.")
    parser.add_argument("--high-rows-output", help="CSV path for high-confidence suspicious row output.")
    parser.add_argument("--high-senders-output", help="CSV path for high-confidence suspicious sender output.")
    parser.add_argument(
        "--high-confidence-score",
        type=int,
        default=DEFAULT_HIGH_CONFIDENCE_SCORE,
        help=f"Minimum score for high-confidence outputs. Default: {DEFAULT_HIGH_CONFIDENCE_SCORE}",
    )
    return parser


def main() -> None:
    args = build_parser().parse_args()
    output_dir = args.output_dir or str(runtime_directory())
    rows_output, senders_output = default_output_paths(args.chat_file, output_dir)
    high_rows_output, high_senders_output = default_high_confidence_output_paths(args.chat_file, output_dir)
    if args.rows_output:
        rows_output = args.rows_output
    if args.senders_output:
        senders_output = args.senders_output
    if args.high_rows_output:
        high_rows_output = args.high_rows_output
    if args.high_senders_output:
        high_senders_output = args.high_senders_output

    detection_run = run_detection_pipeline(
        chat_file=args.chat_file,
        rulebook_file=args.rulebook.strip() or None,
    )
    high_rows, high_profiles = export_detection_run(
        detection_run=detection_run,
        rows_output=rows_output,
        senders_output=senders_output,
        high_rows_output=high_rows_output,
        high_senders_output=high_senders_output,
        high_confidence_score=args.high_confidence_score,
    )

    print(f"Detected layout: {detection_run.layout.layout_name}")
    print(f"Rule source: {detection_run.rule_source}")
    print(f"Suspicious sender count: {len(detection_run.suspicious_profiles)}")
    print(f"Suspicious row count: {len(detection_run.suspicious_rows)}")
    print(f"High-confidence sender count: {len(high_profiles)}")
    print(f"High-confidence row count: {len(high_rows)}")
    print(f"Row report: {Path(rows_output).resolve()}")
    print(f"Sender report: {Path(senders_output).resolve()}")
    print(f"High-confidence row report: {Path(high_rows_output).resolve()}")
    print(f"High-confidence sender report: {Path(high_senders_output).resolve()}")


if __name__ == "__main__":
    main()
