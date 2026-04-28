# -*- coding: utf-8 -*-
"""
从 Word 财务报表附注中提取"财务报表重要项目的说明"整章内容，
连同序号、标题、表格结构、层级格式，一并写入 Excel 新 sheet 中。

依赖库：
    pip install python-docx openpyxl pywin32
    （pywin32 仅在处理 .doc / .xls 格式时需要，仅限 Windows）
"""

from __future__ import annotations

import os
import re
import shutil
import sys
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from datetime import datetime
from pathlib import Path


# ╔══════════════════════════════════════════════════════════════╗
# ║  文件自动定位（无需手动修改路径）                              ║
# ╚══════════════════════════════════════════════════════════════╝


# ============================ 全局配置 ============================
TARGET_KEYWORD_SINGLE = "财务报表重要项目的说明"
TARGET_KEYWORD_CONSOLIDATED = "合并财务报表重要项目的说明"
TARGET_KEYWORD_PARENT_COMPANY = "母公司财务报表主要项目注释"
TARGET_KEYWORD = TARGET_KEYWORD_SINGLE
REPORT_MODE = "auto"  # auto / single / consolidated
CONSOLIDATED_PREFIX = "合并"
SHEET_BASE_NAME = "复核记录x"
START_COL = 3
START_ROW = 5
BLOCK_GAP_ROWS = 3
_NUMBER_RE = re.compile(r"-?\d+(\.\d+)?$")
_SPECIAL_NO_GAP_TITLE = "其他应收款项坏账准备计提情况"
_SPECIAL_NO_NUMBER_TITLE = "其他应收款项"
_SPECIAL_PARENT_TITLE = "其他应收款"
_SPECIAL_FINANCE_TITLE = "财务费用"
_GOODWILL_TITLE = "商誉"
_GOODWILL_SUBTABLE_ORIGINAL = "商誉账面原值"
_GOODWILL_SUBTABLE_IMPAIRMENT = "商誉减值准备"
_BELOW_ANCHOR_DIRECT_SUBJECTS = {"其他应付款", "应付债券", "股本", "资本公积"}
_RETAINED_EARNINGS_TITLE = "未分配利润"
_CASHFLOW_STATEMENT_TITLE = "现金流量表"
_INTERNAL_ARITHMETIC_RESULT_MODE = "below_internal_arithmetic"
_INTERNAL_TOTAL_KEYWORDS = ("合计", "总计")
_INTERNAL_SUBTOTAL_KEYWORD = "小计"
_INTERNAL_QIZHONG_KEYWORD = "其中"
_INTERNAL_DEDUCTION_RE = re.compile(r"减\s*[：:]")
_INTERNAL_NUMBERED_ITEM_RE = re.compile(
    r"^\s*(?:[一二三四五六七八九十百]+|\d+)\s*(?:、|[.．])\s*\S+"
)
_INTERNAL_NUMBERED_BRACKET_RE = re.compile(
    r"^\s*[（(]\s*(?:[一二三四五六七八九十百]+|\d+)\s*[)）]\s*\S+"
)
_INTERNAL_GROUP_SUMMARY_RE = re.compile(r"^\s*合\s*[:：]\s*\S+")
_INTERNAL_CHINESE_GROUP_TITLE_RE = re.compile(
    r"^\s*[一二三四五六七八九十百零壹贰叁肆伍陆柒捌玖拾]+\s*、\s*\S+"
)

END_VALUE_ALIASES = {
    "年末余额", "期末余额", "本年金额", "本期金额", "本期数", "本年数", "年末数",
    "年末账面价值", "期末账面价值", "本年发生额",
    "年末公允价值", "期末公允价值",
}
BEGIN_VALUE_ALIASES = {
    "年初余额", "期初余额", "上年金额", "上期金额", "上年数", "期初数", "年初数",
    "年初账面价值", "期初账面价值", "上年发生额",
    "年初公允价值", "期初公允价值",
}
TOTAL_LIKE_KEYWORDS = (
    "合计", "小计", "总计", "年末合计", "年初合计",
    "期末余额合计", "期初余额合计",
    "账面价值合计", "账面净值合计", "账面原值合计",
    "累计折旧合计", "减值准备合计",
)
STATEMENT_SHEET_TARGETS = ["资产表", "负债表", "利润表", "现金流量表"]
CONSOLIDATED_STATEMENT_SHEET_TARGETS = [f"{CONSOLIDATED_PREFIX}{name}" for name in STATEMENT_SHEET_TARGETS]


# ============================ 标题/模式 ============================
CHINESE_NUM = r"[一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百]+"
ARABIC_NUM = r"\d+"

LEVEL1_TEXT_PATTERN = re.compile(
    r"^\s*(?:" + CHINESE_NUM + r"|" + ARABIC_NUM + r")\s*[、，,.．。\s]\s*(.+)",
    re.UNICODE,
)
CHINESE_LEVEL1_TEXT_PATTERN = re.compile(
    r"^\s*" + CHINESE_NUM + r"\s*[、，,.．。\s]\s*(.+)",
    re.UNICODE,
)
ARABIC_LEVEL1_TEXT_PATTERN = re.compile(
    r"^\s*" + ARABIC_NUM + r"\s*[、，,.．。\s]\s*(.+)",
    re.UNICODE,
)
LEVEL2_TEXT_PATTERN = re.compile(
    r"^\s*[（(]\s*(?:" + CHINESE_NUM + r"|" + ARABIC_NUM + r")\s*[）)]\s*(.+)",
    re.UNICODE,
)
LEVEL3_TEXT_PATTERN = re.compile(r"^\s*\d+\s*[.、．]\s*(.+)", re.UNICODE)
COMBO_PATTERN = re.compile(r"^\s*组合\s*\d+\s*[：:]\s*(.+)", re.UNICODE)

HEADING1_STYLE_IDS = {"1", "heading1", "heading 1", "标题1", "标题 1"}

_EXISTING_PREFIX_PATTERN = re.compile(
    r"^[（(]\s*(?:[一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百]+|\d+)\s*[）)]\s*",
    re.UNICODE,
)

_SUB_BLOCK_TIME_TITLE_PATTERN = re.compile(
    r"^\s*(?:年末|年初|期末|期初|上年|本年|上期|本期)(?:余额|数|金额|发生额|情况|明细)?\s*$",
    re.UNICODE,
)
_CIRCLED_NUM_TITLE_PATTERN = re.compile(
    r"^\s*[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]\s*\S+", re.UNICODE
)
_ARABIC_BRACKET_TITLE_PATTERN = re.compile(r"^\s*\d+\s*[)）]\s*\S+", re.UNICODE)
_ARABIC_PAREN_TITLE_PATTERN = re.compile(r"^\s*[（(]\s*\d+\s*[）)]\s*\S+", re.UNICODE)

_SUB_BLOCK_DESCRIPTIVE_PATTERNS = [
    re.compile(r"^按.+(?:列示|披露|分类|分析|汇总|情况).*$", re.UNICODE),
    re.compile(r"^按.+归集.+前五名.+情况$", re.UNICODE),
    re.compile(r"^.+坏账准备.+(?:计提|变动).+情况$", re.UNICODE),
    re.compile(r"^.+账龄.+(?:列示|情况|分析|结构).*$", re.UNICODE),
]
_SUB_BLOCK_TITLE_KEYWORDS = [
    "基本情况", "披露", "账龄", "坏账准备", "减值准备", "组合", "分类", "变动情况", "账面余额",
    "账面价值", "明细", "前五名", "欠款方", "计提情况", "按账龄列示", "按组合披露",
    "坏账准备计提情况", "坏账准备变动情况", "按欠款方归集",
]
_FORCED_SUB_BLOCK_SHORT_KEYWORDS = [
    "基本情况", "情况", "披露", "前五名", "坏账准备", "变动情况", "账龄", "计提情况",
]
_FORCED_SUB_BLOCK_TIME_TITLES = {"年初数", "年末数", "本年数", "上年数", "期初数", "期末数"}
_FORCED_SUB_BLOCK_PHRASE_PREFIXES = [
    "按欠款方归集的年末余额前五名的预付款项情况",
    "按欠款方归集的年末余额前五名的其他应收款项情况",
    "现金和现金等价物的构成",
    "其他应收款项坏账准备计提情况",
    "按账龄披露",
    "按组合披露",
]

_FIXED_ASSET_FULL_TABLE_TITLE = "固定资产情况"
_FIXED_ASSET_FULL_TABLE_GROUP_PREFIX = "fixed_asset_full_table"

_NON_MAIN_TITLE_KEYWORDS = [
    "基本情况", "组合", "其中", "账龄", "坏账准备", "账面余额", "合计", "小计", "总计", "期初余额", "期末余额",
    "年以内", "年以上", "无到期日", "减值准备", "减值测试", "变动情况", "分类", "按类别", "按账龄", "按风险", "按性质",
    "明细", "构成", "增减变动",
]

_TABLE_SECTION_SPLIT_MARKERS = {
    "年初余额", "年末余额", "年初数", "年末数", "本年数", "上年数", "期初余额", "期末余额", "本年金额", "上年金额",
}
_TABLE_HEADER_HINTS = {
    "项目", "名称", "类别", "内容", "金额", "比例", "账面", "余额", "期末", "期初", "本年", "上年", "账龄", "减值", "准备", "变动",
}
_SUB_TITLE_PATTERNS = (
    COMBO_PATTERN,
    _CIRCLED_NUM_TITLE_PATTERN,
    _ARABIC_BRACKET_TITLE_PATTERN,
    _ARABIC_PAREN_TITLE_PATTERN,
    _SUB_BLOCK_TIME_TITLE_PATTERN,
)


def _qn(tag: str):
    import importlib

    return importlib.import_module("docx.oxml.ns").qn(tag)


def _load_docx_document(docx_path: str):
    import importlib

    return importlib.import_module("docx").Document(docx_path)


# ============================ 通用工具 ============================
def _strip_existing_prefix(text: str) -> str:
    return _EXISTING_PREFIX_PATTERN.sub("", (text or "").strip())


def _normalize_no_space(text: str) -> str:
    return re.sub(r"\s+", "", text or "")


def _normalize_special_title(text: str) -> str:
    normalized = _normalize_no_space(_strip_existing_prefix(text))
    normalized = re.sub(r"^[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]+", "", normalized)
    normalized = re.sub(r"^[一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百]+、", "", normalized)
    return normalized


def _matches_any_pattern(text: str, patterns: tuple[re.Pattern, ...]) -> bool:
    return any(pattern.match(text) for pattern in patterns)


def _int_to_chinese_num(n: int) -> str:
    digits = "零一二三四五六七八九"
    if n <= 0:
        return str(n)
    if n < 10:
        return digits[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + digits[n - 10]
    if n < 100:
        tens, ones = divmod(n, 10)
        prefix = digits[tens] + "十"
        return prefix if ones == 0 else prefix + digits[ones]
    return str(n)


def get_heading_level(text: str, style_id: str = "") -> int:
    text = (text or "").strip()
    sid = (style_id or "").strip().lower()
    if not text:
        return -1
    if sid in HEADING1_STYLE_IDS:
        return 0
    if LEVEL1_TEXT_PATTERN.match(text):
        return 0
    if LEVEL2_TEXT_PATTERN.match(text):
        return 1
    if COMBO_PATTERN.match(text):
        return 3
    if LEVEL3_TEXT_PATTERN.match(text):
        return 2
    return -1


def is_level1_heading_by_text(text: str) -> bool:
    return bool(LEVEL1_TEXT_PATTERN.match((text or "").strip()))


def is_chinese_level1_heading(text: str) -> bool:
    return bool(CHINESE_LEVEL1_TEXT_PATTERN.match((text or "").strip()))


def is_arabic_level1_heading(text: str) -> bool:
    return bool(ARABIC_LEVEL1_TEXT_PATTERN.match((text or "").strip()))


def is_level1_heading_by_style(style_id: str) -> bool:
    return (style_id or "").strip().lower() in HEADING1_STYLE_IDS


def _normalize_report_mode(mode: str = "") -> str:
    raw = str(mode or REPORT_MODE).strip().lower()
    if raw in ("single", "consolidated", "auto"):
        return raw
    if raw == "单体":
        return "single"
    if raw == "合并":
        return "consolidated"
    return "auto"


def _target_heading_keywords_for_mode(mode: str = "") -> tuple[str, ...]:
    mode_norm = _normalize_report_mode(mode)
    if mode_norm == "single":
        return (TARGET_KEYWORD_SINGLE,)
    if mode_norm == "consolidated":
        return (TARGET_KEYWORD_CONSOLIDATED,)
    return (TARGET_KEYWORD_CONSOLIDATED, TARGET_KEYWORD_SINGLE)


def contains_target_keyword(text: str, target_keywords: tuple[str, ...] | None = None) -> bool:
    text_norm = _normalize_no_space(text)
    if not text_norm:
        return False
    keywords = target_keywords or _target_heading_keywords_for_mode(REPORT_MODE)
    return any(_normalize_no_space(keyword) in text_norm for keyword in keywords if keyword)


def is_target_heading(text: str, style_id: str = "", target_keywords: tuple[str, ...] | None = None) -> bool:
    _ = style_id
    return bool((text or "").strip()) and contains_target_keyword(text, target_keywords)


def should_stop_after_target_heading(
    display_text: str,
    style_id: str,
    target_heading_text: str,
    target_style_id: str,
    target_keywords: tuple[str, ...] | None = None,
) -> bool:
    text = (display_text or "").strip()
    if not text:
        return False
    if contains_target_keyword(text, target_keywords):
        return False

    if is_arabic_level1_heading(text):
        return False

    is_h1_by_style = is_level1_heading_by_style(style_id)
    is_h1_by_text = is_level1_heading_by_text(text)

    if not (is_h1_by_style or is_h1_by_text):
        return False

    target_text = (target_heading_text or "").strip()
    target_is_chinese_level1 = is_chinese_level1_heading(target_text)
    target_is_h1_by_style = is_level1_heading_by_style(target_style_id)

    if target_is_chinese_level1 or target_is_h1_by_style:
        return is_chinese_level1_heading(text) or (is_h1_by_style and not is_arabic_level1_heading(text))

    return is_h1_by_style and not is_arabic_level1_heading(text)


def get_unique_sheet_name(wb, base_name: str) -> str:
    existing = set(wb.sheetnames)
    if base_name not in existing:
        return base_name
    idx = 1
    while f"{base_name}_{idx}" in existing:
        idx += 1
    return f"{base_name}_{idx}"


def _is_summary_or_label_row(row_data: list) -> bool:
    combined = "".join(str(c) for c in row_data if c).strip()
    for kw in ("合计", "小计", "其中", "总计", "期初余额", "期末余额"):
        if combined.startswith(kw) or kw in combined[:10]:
            return True
    return False


def _is_goodwill_subtable_title(section_title: str) -> bool:
    sec_norm = normalize_subject_name(section_title or "")
    return sec_norm in {
        normalize_subject_name(_GOODWILL_SUBTABLE_ORIGINAL),
        normalize_subject_name(_GOODWILL_SUBTABLE_IMPAIRMENT),
    }


def _goodwill_subtable_group_key(section_title: str) -> str:
    sec_norm = normalize_subject_name(section_title or "")
    if sec_norm == normalize_subject_name(_GOODWILL_SUBTABLE_ORIGINAL):
        return "goodwill_original"
    if sec_norm == normalize_subject_name(_GOODWILL_SUBTABLE_IMPAIRMENT):
        return "goodwill_impairment"
    return ""


def normalize_subject_name(text) -> str:
    """标准化科目名称：去空白、统一括号与冒号、去常见序号前缀。"""
    if text is None:
        return ""
    s = str(text).strip()
    if not s:
        return ""

    trans = str.maketrans({
        "（": "(",
        "）": ")",
        "【": "[",
        "】": "]",
        "：": ":",
        "﹕": ":",
        "　": " ",
    })
    s = s.translate(trans)
    s = re.sub(r"\s+", " ", s).strip()
    s = s.strip(":：")

    # 去除常见标题序号（如“一、”“(一)”“1.”“①”）
    s = re.sub(
        r"^\s*(?:[（(]?[一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百\d]+[）)]?[\.\．、:：]?\s*|[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]\s*)",
        "",
        s,
    )
    s = re.sub(r"^\s*第[一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百\d]+[章节项]\s*", "", s)

    # 忽略“加：/减：/其中：”前缀（仅前缀，不删除主体）
    while True:
        new_s = re.sub(r"^\s*(?:加|减|其中)\s*[:：]\s*", "", s)
        if new_s == s:
            break
        s = new_s

    # 去掉末尾括号备注（如：信用减值损失（损失以“-”号填列））
    s = re.sub(r"\s*[（(][^（）()]*[）)]\s*$", "", s)

    s = s.strip(":：")
    s = re.sub(r"\s+", "", s)
    return s


def normalize_numeric_value(value):
    """将单元格值标准化为 Decimal；无法识别则返回 None。"""
    if value is None:
        return None

    if isinstance(value, bool):
        return Decimal(int(value))

    if isinstance(value, Decimal):
        num = value
    elif isinstance(value, (int, float)):
        try:
            num = Decimal(str(value))
        except (InvalidOperation, ValueError):
            return None
    else:
        text = str(value).strip()
        if not text:
            return None
        text = text.replace(",", "").replace("，", "").replace(" ", "")
        if text in {"-", "--", "/"} or text.startswith("="):
            return None
        try:
            num = Decimal(text)
        except (InvalidOperation, ValueError):
            return None

    if num.is_nan() or num.is_infinite():
        return None
    return num


def _numeric_equal(a, b, tol: Decimal = Decimal("0.0001")) -> bool:
    if a is None or b is None:
        return False
    return abs(a - b) <= tol


def _to_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _col_to_letter(col: int) -> str:
    letters = []
    c = int(col)
    while c > 0:
        c, rem = divmod(c - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _a1(row: int, col: int) -> str:
    return f"{_col_to_letter(col)}{int(row)}"


def _sheet_ref_for_formula(sheet_name: str) -> str:
    safe_name = str(sheet_name).replace("'", "''")
    return f"'{safe_name}'!"


def _get_used_range_bounds(ws):
    used = ws.UsedRange
    start_row = int(used.Row)
    start_col = int(used.Column)
    row_count = int(used.Rows.Count)
    col_count = int(used.Columns.Count)
    end_row = start_row + row_count - 1
    end_col = start_col + col_count - 1
    return start_row, end_row, start_col, end_col


def _normalized_alias_set(values: set[str]) -> set[str]:
    return {normalize_subject_name(v) for v in values}


def _collect_header_alias_positions(ws, row: int, start_col: int, end_col: int):
    end_aliases = _normalized_alias_set(END_VALUE_ALIASES)
    begin_aliases = _normalized_alias_set(BEGIN_VALUE_ALIASES)
    positions = []
    for c in range(start_col, end_col + 1):
        key = normalize_subject_name(_to_text(ws.Cells(row, c).Value))
        if not key:
            continue
        if key in end_aliases:
            positions.append((c, "end", key))
        if key in begin_aliases:
            positions.append((c, "begin", key))
    positions.sort(key=lambda x: x[0])
    return positions


def _is_preferred_deferred_tax_sub_header(text_norm: str) -> bool:
    if not text_norm:
        return False
    return ("递延所得税资产" in text_norm) or ("递延所得税负债" in text_norm)


def _is_non_preferred_deferred_tax_sub_header(text_norm: str) -> bool:
    if not text_norm:
        return False
    return ("暂时性差异" in text_norm) or ("可抵扣" in text_norm) or ("应纳税" in text_norm)


def detect_two_level_header_columns(ws, header_row: int, start_col: int, end_col: int):
    """
    两层表头识别（定向增强）：
    当首层是“年末/年初”等大类，次层含“递延所得税资产/负债、可抵扣/应纳税暂时性差异”时，
    优先锁定“递延所得税资产/负债”列。
    """
    alias_positions = _collect_header_alias_positions(ws, header_row, start_col, end_col)
    if not alias_positions:
        return {}

    try:
        _, used_end_row, _, _ = _get_used_range_bounds(ws)
    except Exception:
        return {}
    sub_row = header_row + 1
    if sub_row > used_end_row:
        return {}

    sub_has_deferred = False
    for c in range(start_col, end_col + 1):
        t_norm = normalize_subject_name(_to_text(ws.Cells(sub_row, c).Value))
        if _is_preferred_deferred_tax_sub_header(t_norm):
            sub_has_deferred = True
            break
    if not sub_has_deferred:
        return {}

    all_alias_cols = [c for c, _, _ in alias_positions]
    end_candidates = []
    begin_candidates = []

    def _pick_preferred_col(left: int, right: int) -> int:
        preferred = 0
        fallback = 0
        for cc in range(left, right + 1):
            sub_norm = normalize_subject_name(_to_text(ws.Cells(sub_row, cc).Value))
            if not sub_norm:
                continue
            if _is_preferred_deferred_tax_sub_header(sub_norm):
                preferred = cc
                break
            if not fallback and not _is_non_preferred_deferred_tax_sub_header(sub_norm):
                fallback = cc
        return preferred or fallback

    for idx, (base_col, col_type, _) in enumerate(alias_positions):
        right_bound = end_col
        if idx + 1 < len(all_alias_cols):
            right_bound = min(end_col, all_alias_cols[idx + 1] - 1)
        chosen = _pick_preferred_col(base_col, right_bound)
        if col_type == "end":
            end_candidates.append(chosen or base_col)
        else:
            begin_candidates.append(chosen or base_col)

    end_col = min(end_candidates) if end_candidates else 0
    begin_col = min(begin_candidates) if begin_candidates else 0
    if not end_col and not begin_col:
        return {}

    return {
        "end_col": end_col,
        "begin_col": begin_col,
        "is_two_level": True,
    }


def detect_statement_columns(ws):
    """
    识别报表中的“科目列 / 当前期列 / 上期列”。
    返回：
    {
      "header_row": int,
      "subject_col": int,
      "end_col": int,
      "begin_col": int,
      "start_row": int,
      "end_row": int,
      "start_col": int,
      "end_col_used": int,
    }
    """
    try:
        start_row, end_row, start_col, end_col = _get_used_range_bounds(ws)
    except Exception:
        return {}

    scan_end = min(end_row, start_row + 40)
    subject_aliases = _normalized_alias_set({"项目", "科目", "项目名称", "报表项目", "名称"})

    best = {
        "score": -1,
        "header_row": 0,
        "subject_col": 0,
        "end_col": 0,
        "begin_col": 0,
    }

    for r in range(start_row, scan_end + 1):
        end_col_candidate, begin_col_candidate = _detect_value_columns_in_row(ws, r, start_col, end_col)
        if not end_col_candidate and not begin_col_candidate:
            continue

        subject_col = 0
        first_non_empty_col = 0

        for c in range(start_col, end_col + 1):
            key = normalize_subject_name(_to_text(ws.Cells(r, c).Value))
            if not key:
                continue
            if not first_non_empty_col:
                first_non_empty_col = c
            if key in subject_aliases and not subject_col:
                subject_col = c

        if not subject_col:
            subject_col = first_non_empty_col or start_col

        two_level_info = detect_two_level_header_columns(ws, r, start_col, end_col)
        score = (
            (3 if end_col_candidate else 0)
            + (3 if begin_col_candidate else 0)
            + (1 if subject_col else 0)
            + (2 if two_level_info else 0)
        )
        if score > best["score"]:
            best = {
                "score": score,
                "header_row": r,
                "subject_col": subject_col,
                "end_col": end_col_candidate,
                "begin_col": begin_col_candidate,
            }

    if best["score"] < 0:
        return {}

    return {
        "header_row": best["header_row"],
        "subject_col": best["subject_col"],
        "end_col": best["end_col"],
        "begin_col": best["begin_col"],
        "start_row": start_row,
        "end_row": end_row,
        "start_col": start_col,
        "end_col_used": end_col,
    }


def extract_statement_rows_from_sheet(ws, sheet_name):
    """
    从单张主表提取科目及期末/期初金额与来源单元格地址。
    """
    col_meta = detect_statement_columns(ws)
    if not col_meta:
        return []

    header_row = col_meta["header_row"]
    subject_col = col_meta["subject_col"]
    end_col = col_meta["end_col"]
    begin_col = col_meta["begin_col"]
    end_row = col_meta["end_row"]

    if not subject_col or (not end_col and not begin_col):
        return []

    rows = []
    for r in range(header_row + 1, end_row + 1):
        subject_raw = _to_text(ws.Cells(r, subject_col).Value)
        subject_norm = normalize_subject_name(subject_raw)
        if not subject_norm:
            continue

        end_value = normalize_numeric_value(ws.Cells(r, end_col).Value) if end_col else None
        begin_value = normalize_numeric_value(ws.Cells(r, begin_col).Value) if begin_col else None
        if end_value is None and begin_value is None:
            continue

        rows.append({
            "sheet_name": sheet_name,
            "row": r,
            "subject_raw": subject_raw,
            "subject_norm": subject_norm,
            "end_value": end_value,
            "begin_value": begin_value,
            "end_col": end_col,
            "begin_col": begin_col,
            "end_cell": _a1(r, end_col) if end_col else "",
            "begin_cell": _a1(r, begin_col) if begin_col else "",
        })

    return rows


def _is_consolidated_sheet_name(sheet_name: str) -> bool:
    return _normalize_no_space(sheet_name).startswith(_normalize_no_space(CONSOLIDATED_PREFIX))


def _has_any_consolidated_statement_sheet(workbook) -> bool:
    targets_norm = [normalize_subject_name(name) for name in CONSOLIDATED_STATEMENT_SHEET_TARGETS]
    for i in range(1, workbook.Sheets.Count + 1):
        ws = workbook.Sheets(i)
        ws_norm = normalize_subject_name(ws.Name)
        if not _is_consolidated_sheet_name(ws.Name):
            continue
        for target_norm in targets_norm:
            if ws_norm == target_norm or target_norm in ws_norm:
                return True
    return False


def _statement_sheet_targets_for_mode(workbook, report_mode: str = "") -> tuple[list[str], bool]:
    mode = _normalize_report_mode(report_mode or REPORT_MODE)
    if mode == "single":
        return STATEMENT_SHEET_TARGETS[:], False
    if mode == "consolidated":
        return CONSOLIDATED_STATEMENT_SHEET_TARGETS[:], True

    use_consolidated = _has_any_consolidated_statement_sheet(workbook)
    if use_consolidated:
        return CONSOLIDATED_STATEMENT_SHEET_TARGETS[:], True
    return STATEMENT_SHEET_TARGETS[:], False


def _find_sheet_by_target_name(workbook, target_name: str, require_consolidated: bool | None = None):
    target_norm = normalize_subject_name(target_name)
    exact = None
    contains = None
    for i in range(1, workbook.Sheets.Count + 1):
        ws = workbook.Sheets(i)
        is_consolidated = _is_consolidated_sheet_name(ws.Name)
        if require_consolidated is True and not is_consolidated:
            continue
        if require_consolidated is False and is_consolidated:
            continue
        ws_norm = normalize_subject_name(ws.Name)
        if ws_norm == target_norm:
            exact = ws
            break
        if target_norm and target_norm in ws_norm and contains is None:
            contains = ws
    return exact or contains


def collect_statement_subjects(workbook, report_mode: str = ""):
    """
    汇总四张主表中的科目索引，返回：
    {
      "sheet_order": [sheet_name...],
      "rows_by_sheet": {sheet_name: [rows...]},
      "subject_index": {subject_norm: [row_info...]},
    }
    """
    rows_by_sheet = {}
    subject_index = {}
    sheet_order = []

    target_names, require_consolidated = _statement_sheet_targets_for_mode(workbook, report_mode=report_mode)
    for target_name in target_names:
        ws = _find_sheet_by_target_name(workbook, target_name, require_consolidated=require_consolidated)
        if ws is None:
            continue
        rows = extract_statement_rows_from_sheet(ws, ws.Name)
        rows_by_sheet[ws.Name] = rows
        sheet_order.append(ws.Name)
        for row in rows:
            subject_index.setdefault(row["subject_norm"], []).append(row)

    return {
        "sheet_order": sheet_order,
        "rows_by_sheet": rows_by_sheet,
        "subject_index": subject_index,
    }


def is_total_like_subject(text) -> bool:
    norm = normalize_subject_name(text)
    if not norm:
        return False
    for kw in TOTAL_LIKE_KEYWORDS:
        k = normalize_subject_name(kw)
        if norm == k or norm.startswith(k) or k in norm:
            return True
    return False


def _extract_subject_from_heading_text(text: str) -> str:
    if not text:
        return ""
    s = str(text).strip()
    s = re.sub(r"^\s*[（(]?[一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百\d]+[）)]?[、.．:：]\s*", "", s)
    s = re.sub(r"^\s*[（(][一二三四五六七八九十零壹贰叁肆伍陆柒捌玖拾百\d]+[）)]\s*", "", s)
    s = s.strip()
    return s


def _detect_value_columns_in_row(ws, row: int, start_col: int, end_col: int):
    alias_positions = _collect_header_alias_positions(ws, row, start_col, end_col)
    if not alias_positions:
        return 0, 0

    end_cols = [c for c, t, _ in alias_positions if t == "end"]
    begin_cols = [c for c, t, _ in alias_positions if t == "begin"]
    end_col_idx = min(end_cols) if end_cols else 0
    begin_col_idx = min(begin_cols) if begin_cols else 0

    # 两层表头优先修正（递延所得税资产/负债场景）
    two_level = detect_two_level_header_columns(ws, row, start_col, end_col)
    if two_level:
        end_col_idx = int(two_level.get("end_col") or end_col_idx)
        begin_col_idx = int(two_level.get("begin_col") or begin_col_idx)

    return end_col_idx, begin_col_idx


def _pick_total_label_in_row(ws, row: int, start_col: int, end_col: int):
    for c in range(start_col, end_col + 1):
        text = _to_text(ws.Cells(row, c).Value)
        if text and is_total_like_subject(text):
            return c, text
    return 0, ""


def pick_priority_total_target_for_fixed_asset_detail(total_targets: list):
    """
    固定资产情况优先级：
    1) 账面价值合计
    2) 账面净值合计
    3) 其他合计类
    """
    def _rank(item):
        label = item.get("total_label_norm", "")
        value_kw = normalize_subject_name("账面价值合计")
        net_kw = normalize_subject_name("账面净值合计")
        if label == value_kw or value_kw in label:
            return 0
        if label == net_kw or net_kw in label:
            return 1
        return 2

    return sorted(total_targets, key=_rank)


def _sort_total_targets_by_table_rule(table_title_norm: str, total_targets: list):
    fixed_asset_norm = normalize_subject_name("固定资产")
    fixed_asset_detail_norm = normalize_subject_name("固定资产情况")
    title = table_title_norm or ""

    if title == fixed_asset_detail_norm:
        return pick_priority_total_target_for_fixed_asset_detail(total_targets)

    if title == fixed_asset_norm:
        # 固定资产优先账面价值相关，再到其他合计
        value_kw = normalize_subject_name("账面价值")
        return sorted(
            total_targets,
            key=lambda x: 0 if value_kw in (x.get("total_label_norm", "")) else 1
        )

    return total_targets


def _find_heading_above_row(ws_review, row: int, start_col: int, lookback: int = 12):
    for r in range(max(1, row - lookback), row)[::-1]:
        text = _to_text(ws_review.Cells(r, start_col).Value)
        if not text:
            continue
        candidate = _extract_subject_from_heading_text(text)
        norm = normalize_subject_name(candidate)
        if not norm:
            continue
        if is_total_like_subject(candidate):
            continue
        if len(norm) > 40:
            continue
        if any(p in text for p in ("。", "；", ";")):
            continue
        return candidate
    return ""


def _row_has_any_value(ws, row: int, c1: int, c2: int) -> bool:
    for c in range(c1, c2 + 1):
        if _to_text(ws.Cells(row, c).Value):
            return True
    return False


def _is_cell_blank_and_unmerged(ws, row: int, col: int) -> bool:
    cell = ws.Cells(row, col)
    try:
        if bool(cell.MergeCells):
            return False
    except Exception:
        pass
    val = cell.Value
    return val is None or (isinstance(val, str) and not val.strip())


def _row_blank_in_range(ws, row: int, c1: int, c2: int) -> bool:
    for c in range(c1, c2 + 1):
        if not _is_cell_blank_and_unmerged(ws, row, c):
            return False
    return True


def extract_review_table_blocks(ws_review, table_regions=None):
    """
    提取复核记录x中的表块范围：
    - 表标题
    - 表头行
    - 数据起止行
    - 当前期列/上期列
    - 表结束行
    """
    blocks = []
    try:
        start_row, end_row, start_col, end_col = _get_used_range_bounds(ws_review)
    except Exception:
        return blocks

    if table_regions:
        regions = sorted(table_regions, key=lambda x: x.start_row)
        for idx, tr in enumerate(regions):
            header_row = int(tr.start_row)
            data_start_row = header_row + 1
            table_end_row = int(tr.end_row)
            table_start_col = int(tr.start_col)
            table_end_col = int(tr.end_col)

            end_col_idx, begin_col_idx = _detect_value_columns_in_row(
                ws_review, header_row, table_start_col, table_end_col
            )
            if not end_col_idx and not begin_col_idx:
                end_col_idx, begin_col_idx = _detect_value_columns_in_row(
                    ws_review, header_row, start_col, end_col
                )

            title_raw = getattr(tr, "section_title", "") or _find_heading_above_row(ws_review, header_row, table_start_col)
            title_norm = normalize_subject_name(title_raw)
            main_title_norm = normalize_subject_name(getattr(tr, "main_title_norm", ""))
            next_start = int(regions[idx + 1].start_row) if idx + 1 < len(regions) else 0

            blocks.append({
                "block_idx": idx,
                "table_title_raw": title_raw,
                "table_title_norm": title_norm,
                "main_title_norm": main_title_norm,
                "report_mode": _normalize_report_mode(getattr(tr, "report_mode", "")),
                "header_row": header_row,
                "data_start_row": data_start_row,
                "table_end_row": table_end_row,
                "start_col": table_start_col,
                "end_col": table_end_col,
                "end_col_idx": end_col_idx,
                "begin_col_idx": begin_col_idx,
                "next_table_start_row": next_start,
                "ws": ws_review,
            })
        return blocks

    # 回退：仅基于表头关键列识别
    header_rows = []
    for r in range(start_row, end_row + 1):
        end_col_idx, begin_col_idx = _detect_value_columns_in_row(ws_review, r, start_col, end_col)
        if end_col_idx or begin_col_idx:
            header_rows.append((r, end_col_idx, begin_col_idx))

    for idx, (header_row, end_col_idx, begin_col_idx) in enumerate(header_rows):
        next_header_row = header_rows[idx + 1][0] if idx + 1 < len(header_rows) else end_row + 1
        table_end_row = next_header_row - 1
        # 去掉表尾空白
        while table_end_row > header_row and not _row_has_any_value(ws_review, table_end_row, start_col, end_col):
            table_end_row -= 1

        title_raw = _find_heading_above_row(ws_review, header_row, start_col)
        blocks.append({
            "block_idx": idx,
            "table_title_raw": title_raw,
            "table_title_norm": normalize_subject_name(title_raw),
            "main_title_norm": "",
            "report_mode": "",
            "header_row": header_row,
            "data_start_row": header_row + 1,
            "table_end_row": table_end_row,
            "start_col": start_col,
            "end_col": end_col,
            "end_col_idx": end_col_idx,
            "begin_col_idx": begin_col_idx,
            "next_table_start_row": next_header_row if next_header_row <= end_row else 0,
            "ws": ws_review,
        })

    return blocks


def extract_review_check_targets(ws_review, table_blocks):
    """
    从表块中提取复核目标：
    1) 优先提取合计类行
    2) 若无合计类行，记录该表需启用数值兜底匹配
    """
    results = []
    for block in table_blocks:
        table_title_norm = block.get("table_title_norm", "")
        start_col = int(block.get("start_col", 1))
        end_col = int(block.get("end_col", start_col))
        end_col_idx = int(block.get("end_col_idx", 0))
        begin_col_idx = int(block.get("begin_col_idx", 0))
        data_start = int(block.get("data_start_row", 0))
        data_end = int(block.get("table_end_row", 0))

        total_targets = []
        for r in range(data_start, data_end + 1):
            _, total_label = _pick_total_label_in_row(ws_review, r, start_col, end_col)
            if not total_label:
                continue
            end_value = normalize_numeric_value(ws_review.Cells(r, end_col_idx).Value) if end_col_idx else None
            begin_value = normalize_numeric_value(ws_review.Cells(r, begin_col_idx).Value) if begin_col_idx else None
            total_targets.append({
                "row": r,
                "total_label_raw": total_label,
                "total_label_norm": normalize_subject_name(total_label),
                "end_col": end_col_idx,
                "begin_col": begin_col_idx,
                "end_value": end_value,
                "begin_value": begin_value,
                "end_cell": _a1(r, end_col_idx) if end_col_idx else "",
                "begin_cell": _a1(r, begin_col_idx) if begin_col_idx else "",
            })

        total_targets = _sort_total_targets_by_table_rule(table_title_norm, total_targets)

        results.append({
            "table_block": block,
            "table_title_raw": block.get("table_title_raw", ""),
            "table_title_norm": table_title_norm,
            "total_targets": total_targets,
            "has_total_targets": bool(total_targets),
        })

    return results


def _build_internal_arithmetic_row_metas(table_block: dict) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    start_col = int(table_block.get("start_col", 1) or 1)
    end_col = int(table_block.get("end_col", start_col) or start_col)
    if data_start <= 0 or data_end <= 0 or data_end < data_start:
        return []

    row_metas = []
    for r in range(data_start, data_end + 1):
        row_texts = []
        first_text_no_space = ""
        for c in range(start_col, end_col + 1):
            txt = _to_text(ws.Cells(r, c).Value)
            if txt:
                row_texts.append(txt)
                if not first_text_no_space:
                    first_text_no_space = _normalize_no_space(txt)
        row_text_no_space = _normalize_no_space("".join(row_texts))
        is_subtotal = _INTERNAL_SUBTOTAL_KEYWORD in row_text_no_space
        is_total_main = (
            any(k in row_text_no_space for k in _INTERNAL_TOTAL_KEYWORDS)
            and (not is_subtotal)
        )
        is_total_like = is_total_main or is_subtotal
        is_deduction = bool(_INTERNAL_DEDUCTION_RE.search(row_text_no_space)) or row_text_no_space.startswith("减")
        has_qizhong = _INTERNAL_QIZHONG_KEYWORD in row_text_no_space
        row_metas.append({
            "row": r,
            "row_text_no_space": row_text_no_space,
            "is_blank": not bool(row_text_no_space),
            "is_subtotal": is_subtotal,
            "is_total_main": is_total_main,
            "is_total_like": is_total_like,
            "is_deduction": is_deduction,
            "has_qizhong": has_qizhong,
            "first_text_no_space": first_text_no_space,
        })
    return row_metas


def _internal_table_title_norm(table_block: dict) -> str:
    return normalize_subject_name(table_block.get("table_title_norm", "") or table_block.get("table_title_raw", ""))


def _internal_title_matches_all(table_block: dict, keywords: tuple[str, ...]) -> bool:
    title_norm = _internal_table_title_norm(table_block)
    if not title_norm:
        return False
    for kw in keywords:
        kw_norm = normalize_subject_name(kw)
        if kw_norm and kw_norm not in title_norm:
            return False
    return True


def _internal_title_or_parent_matches_all(table_block: dict, keywords: tuple[str, ...]) -> bool:
    title_norm = _internal_table_title_norm(table_block)
    parent_norm = normalize_subject_name(table_block.get("main_title_norm", ""))
    merged = f"{title_norm}{parent_norm}"
    if not merged:
        return False
    for kw in keywords:
        kw_norm = normalize_subject_name(kw)
        if kw_norm and kw_norm not in merged:
            return False
    return True


def _internal_total_main_rows(row_metas: list[dict]) -> list[int]:
    rows = [int(m.get("row", 0)) for m in row_metas if m.get("is_total_main", False)]
    return sorted([r for r in rows if r > 0])


def _internal_pick_last_total_main_row(row_metas: list[dict]) -> int:
    total_rows = _internal_total_main_rows(row_metas)
    return total_rows[-1] if total_rows else 0


def _internal_find_row_by_keywords(
    row_metas: list[dict],
    include_keywords: tuple[str, ...],
    exclude_keywords: tuple[str, ...] = (),
    row_min: int = 0,
    row_max: int = 0,
    prefer_last: bool = False,
) -> int:
    include_norm = [normalize_subject_name(x) for x in include_keywords if x]
    exclude_norm = [normalize_subject_name(x) for x in exclude_keywords if x]
    if not include_norm:
        return 0

    ordered = list(row_metas)
    if prefer_last:
        ordered = list(reversed(ordered))

    for meta in ordered:
        row = int(meta.get("row", 0))
        if row <= 0:
            continue
        if row_min > 0 and row < row_min:
            continue
        if row_max > 0 and row > row_max:
            continue
        row_text = str(meta.get("row_text_no_space", "") or "")
        if not row_text:
            continue
        if any(k not in row_text for k in include_norm):
            continue
        if any(k and k in row_text for k in exclude_norm):
            continue
        return row
    return 0


def _collect_internal_rows_in_range(
    row_metas: list[dict],
    row_start: int,
    row_end: int,
    predicate=None,
) -> list[int]:
    if row_start <= 0 or row_end <= 0 or row_end < row_start:
        return []
    ignore_qizhong_tail = False
    rows = []
    for meta in row_metas:
        row = int(meta.get("row", 0))
        if row < row_start or row > row_end:
            continue
        if meta.get("is_blank", False):
            continue
        if meta.get("is_total_like", False):
            continue
        if meta.get("has_qizhong", False):
            ignore_qizhong_tail = True
            continue
        if ignore_qizhong_tail:
            continue
        if callable(predicate) and not predicate(meta):
            continue
        rows.append(row)
    return rows


def _collect_internal_rows_for_total(
    row_metas: list[dict],
    total_row: int,
    predicate=None,
) -> list[int]:
    if total_row <= 0:
        return []
    total_rows = _internal_total_main_rows(row_metas)
    if not total_rows:
        return []
    all_rows = [int(m.get("row", 0)) for m in row_metas if int(m.get("row", 0)) > 0]
    if not all_rows:
        return []
    min_row = min(all_rows)
    max_row = max(all_rows)

    prev_total = 0
    for r in total_rows:
        if r < total_row:
            prev_total = r
    next_total = 0
    for r in total_rows:
        if r > total_row:
            next_total = r
            break

    before_start = prev_total + 1 if prev_total > 0 else min_row
    before_end = total_row - 1
    before_rows = _collect_internal_rows_in_range(
        row_metas,
        before_start,
        before_end,
        predicate=predicate,
    )
    if before_rows:
        return before_rows

    after_start = total_row + 1
    after_end = (next_total - 1) if next_total > 0 else max_row
    return _collect_internal_rows_in_range(
        row_metas,
        after_start,
        after_end,
        predicate=predicate,
    )


def _find_internal_rule2_pattern(row_metas: list[dict]) -> dict:
    best_match = {}
    subtotal_rows = [int(m.get("row", 0)) for m in row_metas if m.get("is_subtotal", False)]
    total_rows = _internal_total_main_rows(row_metas)
    if not subtotal_rows:
        return best_match

    for total_row in total_rows:
        subtotal_row = 0
        for r in subtotal_rows:
            if r < total_row:
                subtotal_row = r
        if subtotal_row <= 0:
            continue
        deduction_rows = [
            int(m.get("row", 0))
            for m in row_metas
            if subtotal_row < int(m.get("row", 0)) < total_row and m.get("is_deduction", False)
        ]
        deduction_rows = [r for r in deduction_rows if r > 0]
        if not deduction_rows:
            continue
        best_match = {
            "subtotal_row": subtotal_row,
            "deduction_rows": deduction_rows,
            "total_row": total_row,
        }
    return best_match


def _iter_internal_numeric_columns(table_block: dict, row_start: int, row_end: int) -> list[int]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    start_col = int(table_block.get("start_col", 1) or 1)
    end_col = int(table_block.get("end_col", start_col) or start_col)
    row_start = int(row_start or 0)
    row_end = int(row_end or 0)
    if row_start <= 0 or row_end <= 0 or row_end < row_start:
        return []

    numeric_cols = []
    for c in range(start_col + 1, end_col + 1):
        has_numeric = False
        for r in range(row_start, row_end + 1):
            if normalize_numeric_value(ws.Cells(r, c).Value) is not None:
                has_numeric = True
                break
        if has_numeric:
            numeric_cols.append(c)
    return numeric_cols


def _build_internal_formula_items_from_row_ops(
    table_block: dict,
    row_ops: list[tuple[int, str]],
    review_row: int,
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    review_row = int(review_row or 0)
    row_ops = [(int(r), str(op)) for r, op in row_ops if int(r) > 0 and str(op) in {"+", "-"}]
    if data_start <= 0 or data_end <= 0 or data_end < data_start or not row_ops:
        return []

    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, data_end)
    formula_items = []
    for col in numeric_cols:
        expr = ""
        all_numeric = True
        for idx, (row, op) in enumerate(row_ops):
            if normalize_numeric_value(ws.Cells(row, col).Value) is None:
                all_numeric = False
                break
            ref = _a1(row, col)
            if idx == 0:
                expr = ref if op == "+" else f"-{ref}"
            else:
                expr = f"{expr}{op}{ref}"
        if not all_numeric or not expr:
            continue
        anchor_row = review_row if review_row > 0 else row_ops[0][0]
        formula_items.append({
            "review_row": anchor_row,
            "review_col": int(col),
            "review_cell": _a1(anchor_row, col),
            "direct_formula": f"={expr}",
        })
    return formula_items


def _build_internal_rule2_formula_items(table_block: dict, rule2_pattern: dict) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    subtotal_row = int(rule2_pattern.get("subtotal_row", 0) or 0)
    total_row = int(rule2_pattern.get("total_row", 0) or 0)
    deduction_rows = [int(x) for x in (rule2_pattern.get("deduction_rows", []) or []) if int(x) > 0]
    if data_start <= 0 or subtotal_row <= 0 or total_row <= 0 or total_row <= subtotal_row:
        return []

    formula_items = []
    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, total_row)
    for col in numeric_cols:
        subtotal_value = normalize_numeric_value(ws.Cells(subtotal_row, col).Value)
        total_value = normalize_numeric_value(ws.Cells(total_row, col).Value)
        if subtotal_value is None or total_value is None:
            continue
        subtotal_cell = _a1(subtotal_row, col)
        total_cell = _a1(total_row, col)
        deduction_cells = [_a1(r, col) for r in deduction_rows]
        if deduction_cells:
            deduct_expr = "+".join(deduction_cells)
            direct_formula = f"={subtotal_cell}-({deduct_expr})-{total_cell}"
        else:
            direct_formula = f"={subtotal_cell}-{total_cell}"
        formula_items.append({
            "review_row": subtotal_row,
            "review_col": int(col),
            "review_cell": subtotal_cell,
            "direct_formula": direct_formula,
        })
    return formula_items


def _build_internal_total_minus_rows_formula_items(
    table_block: dict,
    total_row: int,
    project_rows: list[int],
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    total_row = int(total_row or 0)
    project_rows = [int(r) for r in (project_rows or []) if int(r) > 0]
    if data_start <= 0 or data_end <= 0 or data_end < data_start or total_row <= 0 or not project_rows:
        return []

    formula_items = []
    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, data_end)
    for col in numeric_cols:
        total_value = normalize_numeric_value(ws.Cells(total_row, col).Value)
        if total_value is None:
            continue
        total_cell = _a1(total_row, col)
        project_cells = []
        for row in project_rows:
            if normalize_numeric_value(ws.Cells(row, col).Value) is not None:
                project_cells.append(_a1(row, col))
        if not project_cells:
            continue
        if len(project_cells) == 1:
            direct_formula = f"={total_cell}-{project_cells[0]}"
        else:
            direct_formula = f"={total_cell}-({'+'.join(project_cells)})"
        formula_items.append({
            "review_row": total_row,
            "review_col": int(col),
            "review_cell": total_cell,
            "direct_formula": direct_formula,
        })
    return formula_items


def _build_internal_rule1_formula_items(table_block: dict, row_metas: list[dict]) -> list[dict]:
    total_rows = _internal_total_main_rows(row_metas)
    if not total_rows:
        return []
    for total_row in reversed(total_rows):
        project_rows = _collect_internal_rows_for_total(row_metas, total_row)
        if not project_rows:
            continue
        formula_items = _build_internal_total_minus_rows_formula_items(
            table_block,
            total_row,
            project_rows,
        )
        if formula_items:
            return formula_items
    return []


def _is_internal_numbered_main_row(meta: dict) -> bool:
    text_no_space = str(meta.get("first_text_no_space", "") or meta.get("row_text_no_space", ""))
    if not text_no_space:
        return False
    if _INTERNAL_QIZHONG_KEYWORD in text_no_space:
        return False
    return bool(_INTERNAL_NUMBERED_ITEM_RE.match(text_no_space) or _INTERNAL_NUMBERED_BRACKET_RE.match(text_no_space))


def _is_internal_short_term_salary_main_row(meta: dict) -> bool:
    if not _is_internal_numbered_main_row(meta):
        return False
    text_no_space = str(meta.get("first_text_no_space", "") or meta.get("row_text_no_space", ""))
    text_norm = normalize_subject_name(text_no_space)
    if not text_norm:
        return False
    main_items = (
        "工资、奖金、津贴和补贴",
        "职工福利费",
        "社会保险费",
        "住房公积金",
        "工会经费和职工教育经费",
        "短期带薪缺勤",
        "短期利润分享计划",
        "其他短期薪酬",
    )
    for item in main_items:
        if normalize_subject_name(item) in text_norm:
            return True
    return False


def _build_internal_short_term_salary_formula_items(table_block: dict, row_metas: list[dict]) -> list[dict]:
    total_rows = _internal_total_main_rows(row_metas)
    if not total_rows:
        return []
    for total_row in reversed(total_rows):
        project_rows = _collect_internal_rows_for_total(
            row_metas,
            total_row,
            predicate=_is_internal_short_term_salary_main_row,
        )
        if not project_rows:
            continue
        formula_items = _build_internal_total_minus_rows_formula_items(
            table_block,
            total_row,
            project_rows,
        )
        if formula_items:
            return formula_items
    return []


def _is_internal_long_term_equity_detail_table(table_block: dict) -> bool:
    return _internal_title_matches_all(table_block, ("长期股权投资明细",))


def _is_internal_retained_earnings_table(table_block: dict) -> bool:
    return _internal_title_or_parent_matches_all(table_block, ("未分配利润",))


def _is_internal_deferred_tax_asset_liability_table(table_block: dict) -> bool:
    return _internal_title_or_parent_matches_all(table_block, ("递延所得税资产", "递延所得税负债"))


def _is_internal_consolidated_cashflow_table(table_block: dict) -> bool:
    title_norm = _internal_table_title_norm(table_block)
    parent_norm = normalize_subject_name(table_block.get("main_title_norm", ""))
    merged = f"{title_norm}{parent_norm}"
    cashflow_norm = normalize_subject_name("现金流量表")
    if not merged or not cashflow_norm:
        return False
    return cashflow_norm in merged


def _internal_find_top_group_summary_row(row_metas: list[dict]) -> int:
    first_total_main_row = 0
    for meta in row_metas:
        row = int(meta.get("row", 0) or 0)
        if row <= 0:
            continue
        label_text = str(meta.get("first_text_no_space", "") or meta.get("row_text_no_space", "") or "")
        if _INTERNAL_GROUP_SUMMARY_RE.match(label_text):
            return row
        if first_total_main_row <= 0 and meta.get("is_total_main", False):
            if ("合计" in label_text) or (normalize_subject_name(label_text) == normalize_subject_name("合计")):
                first_total_main_row = row
    if first_total_main_row > 0:
        return first_total_main_row
    return 0


def _internal_collect_detail_rows_after_group_summary(row_metas: list[dict], summary_row: int) -> list[int]:
    if summary_row <= 0:
        return []
    detail_rows = []
    for meta in row_metas:
        row = int(meta.get("row", 0) or 0)
        if row <= summary_row:
            continue
        if meta.get("is_blank", False):
            continue

        label_text = str(meta.get("first_text_no_space", "") or meta.get("row_text_no_space", "") or "")
        if _INTERNAL_GROUP_SUMMARY_RE.match(label_text):
            continue
        if _INTERNAL_CHINESE_GROUP_TITLE_RE.match(label_text):
            continue
        if meta.get("is_total_like", False):
            continue
        if meta.get("has_qizhong", False):
            continue
        detail_rows.append(row)
    return detail_rows


def _build_internal_long_term_equity_detail_formula_items(
    table_block: dict,
    row_metas: list[dict],
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    if data_start <= 0 or data_end <= 0 or data_end < data_start:
        return []

    summary_row = _internal_find_top_group_summary_row(row_metas)
    if summary_row <= 0:
        return []
    detail_rows = _internal_collect_detail_rows_after_group_summary(row_metas, summary_row)
    if not detail_rows:
        return []

    formula_items = []
    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, data_end)
    for col in numeric_cols:
        total_value = normalize_numeric_value(ws.Cells(summary_row, col).Value)
        if total_value is None:
            continue
        detail_cells = []
        for row in detail_rows:
            if normalize_numeric_value(ws.Cells(row, col).Value) is None:
                continue
            detail_cells.append(_a1(row, col))
        if not detail_cells:
            continue
        total_cell = _a1(summary_row, col)
        sum_expr = ",".join(detail_cells)
        formula_items.append({
            "review_row": summary_row,
            "review_col": int(col),
            "review_cell": total_cell,
            "direct_formula": f"={total_cell}-SUM({sum_expr})",
        })
    return formula_items


def _build_internal_retained_earnings_table_formula_items(
    table_block: dict,
    row_metas: list[dict],
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    if data_start <= 0 or data_end <= 0 or data_end < data_start:
        return []

    def _find_year_rows(year_text: str) -> dict:
        return {
            "begin": _internal_find_row_by_keywords(row_metas, (year_text, "年初余额")),
            "increase": _internal_find_row_by_keywords(row_metas, (year_text, "增加额")),
            "decrease": _internal_find_row_by_keywords(row_metas, (year_text, "减少额")),
            "end": _internal_find_row_by_keywords(row_metas, (year_text, "年末余额")),
        }

    year_rows = {
        "end": _find_year_rows("本年"),
        "begin": _find_year_rows("上年"),
    }
    if not all(all(int(v or 0) > 0 for v in rows.values()) for rows in year_rows.values()):
        return []

    end_col_idx = int(table_block.get("end_col_idx", 0) or 0)
    begin_col_idx = int(table_block.get("begin_col_idx", 0) or 0)
    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, data_end)
    end_col = end_col_idx if end_col_idx > 0 else (max(numeric_cols) if numeric_cols else 0)
    begin_col = begin_col_idx if begin_col_idx > 0 else 0
    if begin_col <= 0:
        remain_cols = [c for c in numeric_cols if c != end_col]
        begin_col = min(remain_cols) if remain_cols else 0

    col_map = {
        "end": end_col,
        "begin": begin_col,
    }
    formula_items = []
    for period, rows in col_map.items():
        col = int(rows or 0)
        if col <= 0:
            continue
        row_info = year_rows.get(period, {})
        begin_row = int(row_info.get("begin", 0) or 0)
        increase_row = int(row_info.get("increase", 0) or 0)
        decrease_row = int(row_info.get("decrease", 0) or 0)
        end_row = int(row_info.get("end", 0) or 0)
        if min(begin_row, increase_row, decrease_row, end_row) <= 0:
            continue

        refs = [_a1(begin_row, col), _a1(increase_row, col), _a1(decrease_row, col), _a1(end_row, col)]
        if any(normalize_numeric_value(ws.Cells(r, col).Value) is None for r in (begin_row, increase_row, decrease_row, end_row)):
            continue
        formula_items.append({
            "review_row": end_row,
            "review_col": col,
            "review_cell": _a1(end_row, col),
            "direct_formula": f"={refs[0]}+{refs[1]}-{refs[2]}-{refs[3]}",
        })
    return formula_items


def _build_internal_consolidated_cashflow_operating_formula_items(
    table_block: dict,
    row_metas: list[dict],
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    if data_start <= 0 or data_end <= 0 or data_end < data_start:
        return []

    section_start = _internal_find_row_by_keywords(
        row_metas,
        ("将净利润调节为经营活动现金流量",),
    )
    if section_start <= 0:
        section_start = _internal_find_row_by_keywords(
            row_metas,
            ("净利润调节为经营活动现金流量",),
        )
    net_row = _internal_find_row_by_keywords(
        row_metas,
        ("经营活动产生的现金流量净额",),
        row_min=(section_start + 1) if section_start > 0 else 0,
    )
    if section_start <= 0 or net_row <= 0 or net_row <= section_start:
        return []

    # 仅收集“1、将净利润调节为经营活动现金流量”这一段中，net_row 上方全部有效明细行
    detail_rows = []
    dash_only_re = re.compile(r"^[\-\—\－\─\—\s]+$")
    section_title_re = re.compile(r"^\s*(?:[一二三四五六七八九十]+|[123])\s*[、.．]\s*")
    for meta in row_metas:
        row = int(meta.get("row", 0) or 0)
        if row <= section_start or row >= net_row:
            continue
        if row < data_start or row > data_end:
            continue
        if bool(meta.get("is_blank", False)):
            continue
        first_text = str(meta.get("first_text_no_space", "") or "")
        row_text = str(meta.get("row_text_no_space", "") or "")
        if not row_text:
            continue
        if dash_only_re.match(first_text) or dash_only_re.match(row_text):
            continue
        if section_title_re.match(first_text):
            continue
        detail_rows.append(row)

    if not detail_rows:
        return []

    formula_items = []
    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, data_end)
    for col in numeric_cols:
        net_value = normalize_numeric_value(ws.Cells(net_row, col).Value)
        if net_value is None:
            continue
        detail_cells = []
        for row in detail_rows:
            if normalize_numeric_value(ws.Cells(row, col).Value) is None:
                continue
            detail_cells.append(_a1(row, col))
        if not detail_cells:
            continue
        net_cell = _a1(net_row, col)
        formula_items.append({
            "review_row": net_row,
            "review_col": int(col),
            "review_cell": net_cell,
            "direct_formula": f"=SUM({','.join(detail_cells)})-{net_cell}",
        })
    return formula_items


def _internal_find_row_by_first_text_patterns(
    row_metas: list[dict],
    patterns: tuple[re.Pattern, ...],
) -> int:
    for meta in row_metas:
        row = int(meta.get("row", 0) or 0)
        if row <= 0:
            continue
        first_text = str(meta.get("first_text_no_space", "") or "")
        if not first_text:
            continue
        if any(p.search(first_text) for p in patterns):
            return row
    return 0


def _build_internal_deferred_tax_asset_liability_formula_items(
    table_block: dict,
    row_metas: list[dict],
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    if data_start <= 0 or data_end <= 0 or data_end < data_start:
        return []

    asset_row = _internal_find_row_by_first_text_patterns(
        row_metas,
        (re.compile(r"^\s*一\s*、\s*递延所得税资产"), re.compile(r"^\s*1\s*[、.．]\s*递延所得税资产")),
    )
    liability_row = _internal_find_row_by_first_text_patterns(
        row_metas,
        (re.compile(r"^\s*二\s*、\s*递延所得税负债"), re.compile(r"^\s*2\s*[、.．]\s*递延所得税负债")),
    )
    if asset_row <= 0 or liability_row <= 0 or liability_row <= asset_row:
        return []

    asset_items = [
        "资产减值准备",
        "信用减值准备",
        "未实现内部损益抵销",
        "计入其他综合收益的其他权益工具投资公允价值变动",
        "预收房款预计毛利",
        "其他",
        "租赁负债",
        "可抵扣亏损",
        "折旧与摊销",
        "政府补助",
        "预提费用",
    ]
    liability_items = [
        "非同一控制下企业合并资产评估增值",
        "投资性房地产公允价值变动",
        "计入其他综合收益的金融资产公允价值变动",
        "使用权资产",
        "其他",
    ]

    def _find_item_row(item_name: str, row_min: int, row_max: int) -> int:
        if normalize_subject_name(item_name) == normalize_subject_name("其他"):
            for meta in row_metas:
                row = int(meta.get("row", 0) or 0)
                if row < row_min or row > row_max:
                    continue
                if normalize_subject_name(str(meta.get("first_text_no_space", "") or "")) == normalize_subject_name("其他"):
                    return row
            return 0
        return _internal_find_row_by_keywords(
            row_metas,
            (item_name,),
            row_min=row_min,
            row_max=row_max,
        )

    asset_component_rows = []
    for item in asset_items:
        row = _find_item_row(item, asset_row + 1, liability_row - 1)
        if row <= 0:
            return []
        asset_component_rows.append(row)

    liability_component_rows = []
    for item in liability_items:
        row = _find_item_row(item, liability_row + 1, data_end)
        if row <= 0:
            return []
        liability_component_rows.append(row)

    header_row = int(table_block.get("header_row", 0) or 0)
    start_col = int(table_block.get("start_col", 1) or 1)
    end_col = int(table_block.get("end_col", start_col) or start_col)
    two_level = detect_two_level_header_columns(ws, header_row, start_col, end_col) if header_row > 0 else {}
    special_cols = {
        int(two_level.get("end_col", 0) or 0),
        int(two_level.get("begin_col", 0) or 0),
    }
    special_cols = {c for c in special_cols if c > 0}

    formula_items = []
    numeric_cols = _iter_internal_numeric_columns(table_block, data_start, data_end)
    for col in numeric_cols:
        if col in special_cols:
            continue
        expr_parts = []
        if normalize_numeric_value(ws.Cells(asset_row, col).Value) is not None:
            asset_sum_cells = ",".join(_a1(r, col) for r in asset_component_rows)
            expr_parts.append(f"{_a1(asset_row, col)}-SUM({asset_sum_cells})")
        if normalize_numeric_value(ws.Cells(liability_row, col).Value) is not None:
            liab_sum_cells = ",".join(_a1(r, col) for r in liability_component_rows)
            expr_parts.append(f"{_a1(liability_row, col)}-SUM({liab_sum_cells})")
        if not expr_parts:
            continue
        if len(expr_parts) == 1:
            direct_formula = f"={expr_parts[0]}"
        else:
            direct_formula = f"=({expr_parts[0]})+({expr_parts[1]})"
        formula_items.append({
            "review_row": liability_row,
            "review_col": int(col),
            "review_cell": _a1(liability_row, col),
            "direct_formula": direct_formula,
        })
    return formula_items


def _build_internal_deferred_tax_liability_cross_sheet_formula_items(
    table_block: dict,
    row_metas: list[dict],
) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []
    workbook = getattr(ws, "Parent", None)
    if workbook is None:
        return []

    liability_row = _internal_find_row_by_first_text_patterns(
        row_metas,
        (re.compile(r"^\s*二\s*、\s*递延所得税负债"), re.compile(r"^\s*2\s*[、.．]\s*递延所得税负债")),
    )
    if liability_row <= 0:
        return []

    header_row = int(table_block.get("header_row", 0) or 0)
    start_col = int(table_block.get("start_col", 1) or 1)
    end_col = int(table_block.get("end_col", start_col) or start_col)
    two_level = detect_two_level_header_columns(ws, header_row, start_col, end_col) if header_row > 0 else {}
    end_col_idx = int(two_level.get("end_col", 0) or 0)
    begin_col_idx = int(two_level.get("begin_col", 0) or 0)
    if end_col_idx <= 0:
        end_col_idx = int(table_block.get("end_col_idx", 0) or 0)
    if begin_col_idx <= 0:
        begin_col_idx = int(table_block.get("begin_col_idx", 0) or 0)
    if end_col_idx <= 0 and begin_col_idx <= 0:
        return []

    ws_stmt = _find_sheet_by_name_keep_suffix(
        workbook,
        ["合并负债表"],
        require_consolidated=True,
    )
    if ws_stmt is None:
        ws_stmt = _find_sheet_by_target_name(workbook, "合并负债表", require_consolidated=True)
    if ws_stmt is None:
        return []

    target_subject = normalize_subject_name("递延所得税负债")
    stmt_rows = extract_statement_rows_from_sheet(ws_stmt, ws_stmt.Name)
    candidates = [x for x in stmt_rows if x.get("subject_norm", "") == target_subject]
    if not candidates:
        candidates = [x for x in stmt_rows if target_subject in x.get("subject_norm", "")]
    if not candidates:
        return []
    stmt = sorted(candidates, key=lambda x: int(x.get("row", 999999)))[0]
    stmt_ref = _sheet_ref_for_formula(ws_stmt.Name)

    formula_items = []
    if end_col_idx > 0 and stmt.get("end_cell", ""):
        if normalize_numeric_value(ws.Cells(liability_row, end_col_idx).Value) is not None:
            review_cell = _a1(liability_row, end_col_idx)
            formula_items.append({
                "review_row": liability_row,
                "review_col": int(end_col_idx),
                "review_cell": review_cell,
                "direct_formula": f"={review_cell}-{stmt_ref}{stmt.get('end_cell', '')}",
            })
    if begin_col_idx > 0 and stmt.get("begin_cell", ""):
        if normalize_numeric_value(ws.Cells(liability_row, begin_col_idx).Value) is not None:
            review_cell = _a1(liability_row, begin_col_idx)
            formula_items.append({
                "review_row": liability_row,
                "review_col": int(begin_col_idx),
                "review_cell": review_cell,
                "direct_formula": f"={review_cell}-{stmt_ref}{stmt.get('begin_cell', '')}",
            })
    return formula_items


def _merge_internal_formula_items_by_col(formula_items: list[dict]) -> list[dict]:
    merged = {}
    ordered_cols = []
    for item in formula_items or []:
        col = int(item.get("review_col", 0) or 0)
        direct_formula = str(item.get("direct_formula", "") or "")
        if col <= 0 or not direct_formula:
            continue
        if col not in merged:
            ordered_cols.append(col)
        merged[col] = item
    return [merged[c] for c in ordered_cols if c in merged]


def _build_internal_bad_debt_disclosure_formula_items(
    table_block: dict,
    row_metas: list[dict],
    is_other_receivable: bool,
) -> list[dict]:
    total_row = _internal_pick_last_total_main_row(row_metas)
    if total_row <= 0:
        return []

    if is_other_receivable:
        single_row = _internal_find_row_by_keywords(
            row_metas,
            ("单项", "计提", "坏账准备", "其他应收款"),
        )
        combo_row = _internal_find_row_by_keywords(
            row_metas,
            ("信用风险特征", "组合", "计提", "坏账准备", "其他应收款"),
        )
    else:
        single_row = _internal_find_row_by_keywords(
            row_metas,
            ("单项", "计提", "坏账准备", "应收账款"),
        )
        combo_row = _internal_find_row_by_keywords(
            row_metas,
            ("信用风险特征", "组合", "计提", "坏账准备", "应收账款"),
        )

    if single_row <= 0 or combo_row <= 0:
        return []
    return _build_internal_formula_items_from_row_ops(
        table_block,
        row_ops=[(total_row, "+"), (single_row, "-"), (combo_row, "-")],
        review_row=total_row,
    )


def _build_internal_finance_expense_formula_items(table_block: dict, row_metas: list[dict]) -> list[dict]:
    total_row = _internal_pick_last_total_main_row(row_metas)
    if total_row <= 0:
        return []

    expense_row = _internal_find_row_by_keywords(
        row_metas,
        ("利息支出",),
        prefer_last=True,
    )
    income_row = _internal_find_row_by_keywords(
        row_metas,
        ("利息收入",),
        prefer_last=True,
    )
    other_row = _internal_find_row_by_keywords(
        row_metas,
        ("其他",),
        exclude_keywords=("合计", "总计", "小计", "其中"),
        prefer_last=True,
    )
    exchange_row = _internal_find_row_by_keywords(
        row_metas,
        ("汇兑损益",),
        prefer_last=True,
    )
    if exchange_row <= 0:
        exchange_row = _internal_find_row_by_keywords(
            row_metas,
            ("汇兑", "损益"),
            prefer_last=True,
        )
    if exchange_row <= 0:
        exchange_row = _internal_find_row_by_keywords(
            row_metas,
            ("汇兑收益",),
            prefer_last=True,
        )
    if exchange_row <= 0:
        exchange_row = _internal_find_row_by_keywords(
            row_metas,
            ("汇兑损失",),
            prefer_last=True,
        )

    if expense_row <= 0 or income_row <= 0 or other_row <= 0:
        return []

    row_ops = [
        (expense_row, "+"),
        (income_row, "-"),
    ]
    if exchange_row > 0:
        row_ops.append((exchange_row, "+"))
    row_ops.extend([
        (other_row, "+"),
        (total_row, "-"),
    ])

    return _build_internal_formula_items_from_row_ops(
        table_block,
        row_ops=row_ops,
        review_row=total_row,
    )


def build_internal_arithmetic_check_results(table_blocks: list[dict]) -> list[dict]:
    results = []
    for block in table_blocks or []:
        row_metas = _build_internal_arithmetic_row_metas(block)
        if not row_metas:
            continue
        is_long_term_equity_detail = _is_internal_long_term_equity_detail_table(block)
        is_retained_earnings_table = (
            _is_internal_retained_earnings_table(block)
            and _internal_find_row_by_keywords(row_metas, ("本年", "年初余额")) > 0
            and _internal_find_row_by_keywords(row_metas, ("本年", "年末余额")) > 0
        )
        is_deferred_tax_asset_liability_table = (
            _is_internal_deferred_tax_asset_liability_table(block)
            and _internal_find_row_by_keywords(row_metas, ("递延所得税资产",)) > 0
            and _internal_find_row_by_keywords(row_metas, ("递延所得税负债",)) > 0
        )
        is_consolidated_cashflow_table = (
            _is_internal_consolidated_cashflow_table(block)
            and _internal_find_row_by_keywords(row_metas, ("经营活动产生的现金流量净额",)) > 0
        )
        if (
            (not any(m.get("is_total_like", False) for m in row_metas))
            and (not is_long_term_equity_detail)
            and (not is_retained_earnings_table)
            and (not is_deferred_tax_asset_liability_table)
            and (not is_consolidated_cashflow_table)
        ):
            continue

        # 优先级 1：长期股权投资明细（顶部“合：xxx” - 下方明细和，忽略分组标题）
        if is_long_term_equity_detail:
            formula_items = _build_internal_long_term_equity_detail_formula_items(block, row_metas)
            rule_name = "internal_arithmetic_long_term_equity_detail_group_summary_minus_details"
        # 优先级 2：未分配利润（表内复核）
        elif is_retained_earnings_table:
            formula_items = _build_internal_retained_earnings_table_formula_items(block, row_metas)
            rule_name = "internal_arithmetic_retained_earnings_table_inner_check"
        # 优先级 3：递延所得税资产和递延所得税负债（表内复核 + 负债跨表勾稽）
        elif is_deferred_tax_asset_liability_table:
            formula_items = _build_internal_deferred_tax_asset_liability_formula_items(block, row_metas)
            cross_items = _build_internal_deferred_tax_liability_cross_sheet_formula_items(block, row_metas)
            formula_items = _merge_internal_formula_items_by_col((formula_items or []) + (cross_items or []))
            rule_name = "internal_arithmetic_deferred_tax_asset_liability_special"
        # 优先级 4：财务费用特例（含汇兑损益）
        elif _internal_title_matches_all(block, ("财务费用",)):
            formula_items = _build_internal_finance_expense_formula_items(block, row_metas)
            rule_name = "internal_arithmetic_finance_expense_special"
        # 优先级 5：现金流量表（完整调节清单 - 经营活动产生的现金流量净额）
        elif is_consolidated_cashflow_table:
            formula_items = _build_internal_consolidated_cashflow_operating_formula_items(block, row_metas)
            rule_name = "internal_arithmetic_cashflow_operating_net_from_full_components"
        # 优先级 6：坏账准备计提方法分类披露（应收账款 / 其他应收款项）
        elif _internal_title_matches_all(block, ("按坏账准备计提方法分类披露", "应收账款")):
            formula_items = _build_internal_bad_debt_disclosure_formula_items(
                block,
                row_metas,
                is_other_receivable=False,
            )
            rule_name = "internal_arithmetic_bad_debt_receivable_dual_category"
        elif _internal_title_matches_all(block, ("按坏账准备计提方法分类披露", "其他应收款项")):
            formula_items = _build_internal_bad_debt_disclosure_formula_items(
                block,
                row_metas,
                is_other_receivable=True,
            )
            rule_name = "internal_arithmetic_bad_debt_other_receivable_dual_category"
        # 优先级 7：短期薪酬列示（仅带序号主项目）
        elif _internal_title_matches_all(block, ("短期薪酬列示",)):
            formula_items = _build_internal_short_term_salary_formula_items(block, row_metas)
            rule_name = "internal_arithmetic_short_term_salary_numbered_items"
        # 优先级 8：小计 + 减项 + 合计/总计
        else:
            rule2_pattern = _find_internal_rule2_pattern(row_metas)
            if rule2_pattern:
                formula_items = _build_internal_rule2_formula_items(block, rule2_pattern)
                rule_name = "internal_arithmetic_subtotal_deduction_total"
            # 优先级 9：普通合计/总计 - 项目和（支持合计在顶部）
            else:
                formula_items = _build_internal_rule1_formula_items(block, row_metas)
                rule_name = "internal_arithmetic_total_minus_items"
        if not formula_items:
            continue

        table_end_row = int(block.get("table_end_row", 0) or 0)
        results.append({
            "table_block": block,
            "table_title_raw": block.get("table_title_raw", ""),
            "table_title_norm": block.get("table_title_norm", ""),
            "result_mode": _INTERNAL_ARITHMETIC_RESULT_MODE,
            "write_row": table_end_row + 2 if table_end_row > 0 else 0,
            "special_rule": rule_name,
            "formula_items": formula_items,
        })
    return results


def resolve_special_statement_subject(table_title_norm, total_label_norm):
    """
    固定资产特殊规则：
    - 固定资产 → 主表科目固定匹配“固定资产”
    - 固定资产情况 → 主表科目也固定匹配“固定资产”
    """
    fixed_asset_norm = normalize_subject_name("固定资产")
    fixed_asset_detail_norm = normalize_subject_name("固定资产情况")
    deferred_tax_asset_norm = normalize_subject_name("递延所得税资产")
    deferred_tax_liab_norm = normalize_subject_name("递延所得税负债")
    receivable_norm = normalize_subject_name("应收账款")
    prepay_item_norm = normalize_subject_name("预付款项")
    prepay_account_norm = normalize_subject_name("预付账款")
    other_receivable_norm = normalize_subject_name("其他应收款")
    other_receivable_item_norm = normalize_subject_name("其他应收款项")
    other_receivable_combo_norm = normalize_subject_name("按信用风险特征组合计提坏账准备的其他应收款项")
    title = table_title_norm or ""
    label = total_label_norm or ""
    explicit_subject = _resolve_explicit_subject_by_title(title)
    if explicit_subject:
        return explicit_subject

    if title == fixed_asset_norm or title == fixed_asset_detail_norm:
        return fixed_asset_norm
    if fixed_asset_norm in title and "情况" in title:
        return fixed_asset_norm
    if fixed_asset_norm in title and ("账面价值" in label or "账面净值" in label):
        return fixed_asset_norm
    if deferred_tax_asset_norm in title:
        return deferred_tax_asset_norm
    if deferred_tax_liab_norm in title:
        return deferred_tax_liab_norm
    if other_receivable_combo_norm in title:
        return other_receivable_norm
    if other_receivable_norm in title or other_receivable_item_norm in title:
        return other_receivable_norm
    if prepay_item_norm in title or prepay_account_norm in title:
        return prepay_item_norm
    if receivable_norm in title:
        return receivable_norm
    return title


_TITLE_TAIL_NORMALIZE_RULES = (
    ("基本情况", ""),
    ("投资情况", "投资"),
    ("借款分类", "借款"),
    ("票据分类", "票据"),
    ("账龄情况", ""),
    ("账龄列示", ""),
    ("列示", ""),
    ("情况", ""),
    ("分类", ""),
    ("构成", ""),
)


_EXPLICIT_SUBJECT_TITLE_ALIAS_MAP = {
    normalize_subject_name("一般风险准备"): (
        normalize_subject_name("一般风险准备"),
        normalize_subject_name("一般风险准备情况"),
        normalize_subject_name("一般风险准备明细"),
    ),
    normalize_subject_name("营业外收入"): (
        normalize_subject_name("营业外收入"),
        normalize_subject_name("营业外收入情况"),
        normalize_subject_name("营业外收入明细"),
    ),
}


def _resolve_explicit_subject_by_title(*title_texts: str) -> str:
    title_norms = [normalize_subject_name(t or "") for t in title_texts if t]
    if not title_norms:
        return ""
    for subject_norm, aliases in _EXPLICIT_SUBJECT_TITLE_ALIAS_MAP.items():
        for title_norm in title_norms:
            if any(alias and alias in title_norm for alias in aliases):
                return subject_norm
    return ""


def _normalize_title_tail_for_subject_candidate(text: str) -> str:
    """
    仅用于标题候选构建：去掉标题尾部说明词，不改动主体名。
    """
    base = normalize_subject_name(text or "")
    if not base:
        return ""
    for suffix, replacement in _TITLE_TAIL_NORMALIZE_RULES:
        if base.endswith(suffix) and len(base) > len(suffix):
            trimmed = (base[: -len(suffix)] + replacement).strip()
            if trimmed:
                return trimmed
    return base


def _build_subject_norm_candidates(table_title_raw: str, subject_norm: str) -> list[str]:
    """
    构建科目名候选（最小扩展）：
    1) 原始标准化结果
    2) 若末尾是“表”，额外补一个去掉末尾“表”的候选
    """
    candidates = []

    def _add(val: str):
        if val and val not in candidates:
            candidates.append(val)

    _add(subject_norm or "")
    _add(_normalize_title_tail_for_subject_candidate(subject_norm or ""))
    _add(normalize_subject_name(table_title_raw or ""))
    _add(_normalize_title_tail_for_subject_candidate(table_title_raw or ""))
    explicit_subject = _resolve_explicit_subject_by_title(table_title_raw, subject_norm)
    if explicit_subject:
        _add(explicit_subject)

    base = candidates[0] if candidates else ""
    if base.endswith("表") and len(base) > 1:
        _add(base[:-1])

    return candidates


def _log_match_debug(message: str):
    print(f"[匹配调试] {message}")


def find_matching_value_cells_in_table_block(table_block, statement_end_value, statement_begin_value):
    """
    当表内无合计类行时，扫描整张表块数值区域，
    寻找与主表年末/年初余额相等的单元格。
    """
    ws_review = table_block.get("ws")
    if ws_review is None:
        return {}

    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))
    end_col_idx = int(table_block.get("end_col_idx", 0))
    begin_col_idx = int(table_block.get("begin_col_idx", 0))

    matched_end = {}
    matched_begin = {}

    for r in range(data_start, data_end + 1):
        if end_col_idx and not matched_end:
            cur_end = normalize_numeric_value(ws_review.Cells(r, end_col_idx).Value)
            if _numeric_equal(cur_end, statement_end_value):
                matched_end = {
                    "review_row": r,
                    "review_col": end_col_idx,
                    "review_cell": _a1(r, end_col_idx),
                    "review_value": cur_end,
                }
        if begin_col_idx and not matched_begin:
            cur_begin = normalize_numeric_value(ws_review.Cells(r, begin_col_idx).Value)
            if _numeric_equal(cur_begin, statement_begin_value):
                matched_begin = {
                    "review_row": r,
                    "review_col": begin_col_idx,
                    "review_cell": _a1(r, begin_col_idx),
                    "review_value": cur_begin,
                }

        if (matched_end or not end_col_idx) and (matched_begin or not begin_col_idx):
            break

    return {
        "end_match": matched_end,
        "begin_match": matched_begin,
    }


def _sheet_role(sheet_name: str) -> str:
    name_norm = normalize_subject_name(sheet_name)
    for target in STATEMENT_SHEET_TARGETS:
        t_norm = normalize_subject_name(target)
        if name_norm == t_norm or t_norm in name_norm:
            return target
    return ""


def _subject_preferred_roles(subject_norm: str) -> list[str]:
    cash_keywords = ("现金", "现金流", "收到", "支付", "净额")
    profit_keywords = ("收入", "成本", "费用", "利润", "收益", "损失", "所得税")
    liability_keywords = ("负债", "应付", "借款", "合同负债", "应交税费", "预计负债")
    asset_keywords = ("资产", "应收", "预付", "存货", "固定资产", "无形资产", "货币资金", "投资")

    if any(k in subject_norm for k in cash_keywords):
        return ["现金流量表", "利润表", "资产表", "负债表"]
    if any(k in subject_norm for k in profit_keywords):
        return ["利润表", "现金流量表", "资产表", "负债表"]
    if any(k in subject_norm for k in liability_keywords):
        return ["负债表", "资产表", "利润表", "现金流量表"]
    if any(k in subject_norm for k in asset_keywords):
        return ["资产表", "负债表", "利润表", "现金流量表"]
    return STATEMENT_SHEET_TARGETS[:]


def _is_profit_like_title(title_norm: str) -> bool:
    if not title_norm:
        return False
    profit_hints = ("收入", "成本", "利润", "费用", "收益", "损失", "税金")
    return any(h in title_norm for h in profit_hints)


def _iter_block_row_value_candidates(table_block):
    ws = table_block.get("ws")
    if ws is None:
        return []
    start_col = int(table_block.get("start_col", 1))
    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))
    end_col_idx = int(table_block.get("end_col_idx", 0))
    begin_col_idx = int(table_block.get("begin_col_idx", 0))

    rows = []
    for r in range(data_start, data_end + 1):
        label_raw = _to_text(ws.Cells(r, start_col).Value)
        label_norm = normalize_subject_name(label_raw)
        if not label_norm or is_total_like_subject(label_raw):
            continue
        end_value = normalize_numeric_value(ws.Cells(r, end_col_idx).Value) if end_col_idx else None
        begin_value = normalize_numeric_value(ws.Cells(r, begin_col_idx).Value) if begin_col_idx else None
        if end_value is None and begin_value is None:
            continue
        rows.append({
            "row": r,
            "label_raw": label_raw,
            "label_norm": label_norm,
            "end_col": end_col_idx,
            "begin_col": begin_col_idx,
            "end_value": end_value,
            "begin_value": begin_value,
            "end_cell": _a1(r, end_col_idx) if end_col_idx else "",
            "begin_cell": _a1(r, begin_col_idx) if begin_col_idx else "",
        })
    return rows


def _find_row_in_table_block_by_keywords(
    table_block,
    include_keywords: tuple[str, ...],
    exclude_keywords: tuple[str, ...] = (),
) -> int:
    ws = table_block.get("ws")
    if ws is None:
        return 0

    start_col = int(table_block.get("start_col", 1))
    end_col = int(table_block.get("end_col", start_col))
    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))

    include_norm = [normalize_subject_name(x) for x in include_keywords if x]
    exclude_norm = [normalize_subject_name(x) for x in exclude_keywords if x]
    if not include_norm:
        return 0

    for r in range(data_start, data_end + 1):
        row_norm = ""
        for c in range(start_col, end_col + 1):
            txt = _to_text(ws.Cells(r, c).Value)
            if not txt:
                continue
            row_norm += normalize_subject_name(txt)
        if not row_norm:
            continue
        if any(k not in row_norm for k in include_norm):
            continue
        if any(k in row_norm for k in exclude_norm):
            continue
        return r
    return 0


def extract_net_balance_values(
    table_block,
    forced_total_row: int = 0,
    require_total_contains_heji: bool = False,
    preferred_value_keywords: tuple[str, ...] = (),
    fallback_to_balance_minus_allowance: bool = True,
):
    """
    应收账款/预付账款特殊规则（按“合计行 + 指定列”取数）：
    年末净额 = 合计行(年末账面余额列) - 合计行(年末坏账准备列)
    年初净额 = 合计行(年初账面余额列) - 合计行(年初坏账准备列)
    """
    ws = table_block.get("ws")
    if ws is None:
        return {}

    start_col = int(table_block.get("start_col", 1))
    end_col = int(table_block.get("end_col", start_col))
    header_row = int(table_block.get("header_row", 0))
    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))
    end_col_idx = int(table_block.get("end_col_idx", 0))
    begin_col_idx = int(table_block.get("begin_col_idx", 0))
    if not end_col_idx and not begin_col_idx:
        return {}

    # 1) 先找“合计”行（可强制指定）
    total_row = int(forced_total_row or 0)
    if not total_row:
        fallback_total_row = 0
        total_kw = normalize_subject_name("合计")
        for r in range(data_start, data_end + 1):
            _, total_label = _pick_total_label_in_row(ws, r, start_col, end_col)
            if not total_label:
                continue
            label_norm = normalize_subject_name(total_label)
            if label_norm == total_kw or total_kw in label_norm:
                total_row = r
                break
            if not fallback_total_row:
                fallback_total_row = r
        if not total_row:
            if require_total_contains_heji:
                return {}
            total_row = fallback_total_row
    if not total_row:
        return {}

    # 2) 定位“年末/年初”起始列（优先表头别名）
    alias_row = header_row
    alias_positions = _collect_header_alias_positions(ws, alias_row, start_col, end_col)
    if not alias_positions:
        scan_alias_end = min(max(data_start, header_row + 2), data_end)
        for rr in range(header_row, scan_alias_end + 1):
            alias_positions = _collect_header_alias_positions(ws, rr, start_col, end_col)
            if alias_positions:
                alias_row = rr
                break

    end_period_cols = [c for c, t, _ in alias_positions if t == "end"]
    begin_period_cols = [c for c, t, _ in alias_positions if t == "begin"]
    end_period_start = min(end_period_cols) if end_period_cols else (end_col_idx or 0)
    begin_period_start = min(begin_period_cols) if begin_period_cols else (begin_col_idx or 0)
    all_period_starts = sorted(
        {c for c in (end_period_start, begin_period_start) if c and start_col <= c <= end_col}
    )

    def _period_right_bound(period_start: int) -> int:
        if not period_start:
            return 0
        right = end_col
        for c in all_period_starts:
            if c > period_start:
                right = c - 1
                break
        if right < period_start:
            right = period_start
        return right

    # 3) 在各期间区域里找“账面余额列”和“坏账/减值准备列”
    balance_kw = normalize_subject_name("账面余额")
    allowance_kw = normalize_subject_name("坏账准备")
    impairment_kw = normalize_subject_name("减值准备")
    prep_kw = normalize_subject_name("准备")
    preferred_kws = [normalize_subject_name(x) for x in (preferred_value_keywords or ()) if x]
    header_scan_end = min(max(data_start + 1, alias_row + 1), data_end)

    def _column_header_norm(col_idx: int) -> str:
        text = ""
        for rr in range(alias_row, header_scan_end + 1):
            t = normalize_subject_name(_to_text(ws.Cells(rr, col_idx).Value))
            if t:
                text += t
        return text

    def _pick_balance_and_allowance_cols(period_start: int, period_end: int):
        if not period_start or period_end < period_start:
            return 0, 0
        balance_col = 0
        allowance_col = 0

        for c in range(period_start, period_end + 1):
            h = _column_header_norm(c)
            if not h:
                continue
            if not balance_col and (balance_kw in h) and (allowance_kw not in h) and (impairment_kw not in h):
                balance_col = c
            if not allowance_col and (allowance_kw in h or impairment_kw in h):
                allowance_col = c

        # 兜底：账面余额列默认用期间起始列；坏账准备列优先“准备”字样，再尝试后一列
        if not balance_col:
            balance_col = period_start
        if not allowance_col:
            for c in range(period_start, period_end + 1):
                h = _column_header_norm(c)
                if prep_kw in h and c != balance_col:
                    allowance_col = c
                    break
        if not allowance_col and balance_col < period_end:
            allowance_col = balance_col + 1
        return balance_col, allowance_col

    def _find_first_numeric_col(left: int, right: int, exclude_cols: set[int] | None = None):
        excludes = exclude_cols or set()
        for c in range(left, right + 1):
            if c in excludes:
                continue
            v = normalize_numeric_value(ws.Cells(total_row, c).Value)
            if v is not None:
                return c, v
        return 0, None

    def _build_period(period_start: int):
        if not period_start:
            return {}
        period_end = _period_right_bound(period_start)

        if preferred_kws:
            preferred_col = 0
            for c in range(period_start, period_end + 1):
                h = _column_header_norm(c)
                if h and any(kw in h for kw in preferred_kws):
                    preferred_col = c
                    break
            if preferred_col:
                preferred_value = normalize_numeric_value(ws.Cells(total_row, preferred_col).Value)
                if preferred_value is not None:
                    preferred_cell = _a1(total_row, preferred_col)
                    return {
                        "review_row": total_row,
                        "review_col": preferred_col,
                        "review_cell": preferred_cell,
                        "net_value": preferred_value,
                    }
            if not fallback_to_balance_minus_allowance:
                return {}

        balance_col, allowance_col = _pick_balance_and_allowance_cols(period_start, period_end)

        balance_value = normalize_numeric_value(ws.Cells(total_row, balance_col).Value) if balance_col else None
        if balance_value is None:
            balance_col, balance_value = _find_first_numeric_col(period_start, period_end)
        if balance_value is None or not balance_col:
            return {}

        allowance_value = normalize_numeric_value(ws.Cells(total_row, allowance_col).Value) if allowance_col else None
        allowance_cell = _a1(total_row, allowance_col) if allowance_col else "0"
        if not allowance_col:
            allowance_col, allowance_value = _find_first_numeric_col(
                period_start, period_end, exclude_cols={balance_col}
            )
            if allowance_col:
                allowance_cell = _a1(total_row, allowance_col)
            else:
                allowance_cell = "0"
                allowance_value = Decimal("0")
        elif allowance_value is None:
            # 明确识别到坏账准备列但值为空时按 0 处理
            allowance_value = Decimal("0")
        if allowance_value is None:
            allowance_value = Decimal("0")

        balance_cell = _a1(total_row, balance_col)
        return {
            "review_row": total_row,
            "review_col": balance_col,
            "review_cell": f"({balance_cell}-{allowance_cell})",
            "net_value": balance_value - allowance_value,
        }

    end_item = _build_period(end_period_start)
    begin_item = _build_period(begin_period_start)
    if not end_item and not begin_item:
        return {}
    return {"end": end_item, "begin": begin_item}


def match_profit_detail_rows(target, statement_data, sheet_pos: dict):
    """
    利润表附注多科目块兜底：
    允许按行项目名（如营业收入/营业成本）匹配利润表主表。
    """
    table_block = target.get("table_block", {})
    subject_index = (statement_data or {}).get("subject_index", {})
    sheet_order = (statement_data or {}).get("sheet_order", [])
    sheet_pos = sheet_pos or {name: idx for idx, name in enumerate(sheet_order)}

    matches = []
    for row_item in _iter_block_row_value_candidates(table_block):
        row_subject = row_item.get("label_norm", "")
        candidates = subject_index.get(row_subject, [])
        if not candidates:
            continue
        profit_candidates = [x for x in candidates if _sheet_role(x.get("sheet_name", "")) == "利润表"]
        if profit_candidates:
            candidates = profit_candidates

        def _rank(c):
            return (
                0 if _sheet_role(c.get("sheet_name", "")) == "利润表" else 1,
                sheet_pos.get(c.get("sheet_name", ""), 999),
                c.get("row", 999999),
            )

        best = sorted(candidates, key=_rank)[0]
        end_equal = _numeric_equal(row_item.get("end_value"), best.get("end_value"))
        begin_equal = _numeric_equal(row_item.get("begin_value"), best.get("begin_value"))
        if not end_equal and not begin_equal:
            continue

        formula_items = []
        if end_equal and row_item.get("end_cell") and best.get("end_cell"):
            formula_items.append({
                "period": "end",
                "review_row": int(row_item.get("row", 0)),
                "review_col": int(row_item.get("end_col", 0)),
                "review_cell": row_item.get("end_cell", ""),
                "statement_cell": best.get("end_cell", ""),
            })
        if begin_equal and row_item.get("begin_cell") and best.get("begin_cell"):
            formula_items.append({
                "period": "begin",
                "review_row": int(row_item.get("row", 0)),
                "review_col": int(row_item.get("begin_col", 0)),
                "review_cell": row_item.get("begin_cell", ""),
                "statement_cell": best.get("begin_cell", ""),
            })
        if not formula_items:
            continue

        matches.append({
            "table_block": table_block,
            "table_title_raw": target.get("table_title_raw", ""),
            "statement_sheet": best.get("sheet_name", ""),
            "formula_items": formula_items,
        })

    return matches


def match_cashflow_net_operating(target, statement_data, sheet_pos: dict):
    """
    现金流量表收口：
    仅识别“经营活动产生的现金流量净额”。
    """
    table_block = target.get("table_block", {})
    subject_index = (statement_data or {}).get("subject_index", {})
    net_norm = normalize_subject_name("经营活动产生的现金流量净额")

    candidates = subject_index.get(net_norm, [])
    if not candidates:
        return []
    cash_candidates = [x for x in candidates if _sheet_role(x.get("sheet_name", "")) == "现金流量表"]
    if cash_candidates:
        candidates = cash_candidates

    def _rank(c):
        return (
            0 if _sheet_role(c.get("sheet_name", "")) == "现金流量表" else 1,
            sheet_pos.get(c.get("sheet_name", ""), 999),
            c.get("row", 999999),
        )

    best = sorted(candidates, key=_rank)[0]

    # 先在合计类目标中找“经营活动产生的现金流量净额”
    review_points = []
    for t in target.get("total_targets", []):
        label_norm = t.get("total_label_norm", "")
        if label_norm == net_norm or net_norm in label_norm:
            review_points.append({
                "row": int(t.get("row", 0)),
                "end_col": int(t.get("end_col", 0)),
                "begin_col": int(t.get("begin_col", 0)),
                "end_value": t.get("end_value"),
                "begin_value": t.get("begin_value"),
                "end_cell": t.get("end_cell", ""),
                "begin_cell": t.get("begin_cell", ""),
            })

    # 若合计目标中没有，则按行项目名扫描
    if not review_points:
        for row_item in _iter_block_row_value_candidates(table_block):
            if row_item.get("label_norm", "") == net_norm:
                review_points.append({
                    "row": int(row_item.get("row", 0)),
                    "end_col": int(row_item.get("end_col", 0)),
                    "begin_col": int(row_item.get("begin_col", 0)),
                    "end_value": row_item.get("end_value"),
                    "begin_value": row_item.get("begin_value"),
                    "end_cell": row_item.get("end_cell", ""),
                    "begin_cell": row_item.get("begin_cell", ""),
                })
                break

    if not review_points:
        return []

    p = review_points[0]
    end_equal = _numeric_equal(p.get("end_value"), best.get("end_value"))
    begin_equal = _numeric_equal(p.get("begin_value"), best.get("begin_value"))
    if not end_equal and not begin_equal:
        return []

    formula_items = []
    if end_equal and p.get("end_cell") and best.get("end_cell"):
        formula_items.append({
            "period": "end",
            "review_row": int(p.get("row", 0)),
            "review_col": int(p.get("end_col", 0)),
            "review_cell": p.get("end_cell", ""),
            "statement_cell": best.get("end_cell", ""),
        })
    if begin_equal and p.get("begin_cell") and best.get("begin_cell"):
        formula_items.append({
            "period": "begin",
            "review_row": int(p.get("row", 0)),
            "review_col": int(p.get("begin_col", 0)),
            "review_cell": p.get("begin_cell", ""),
            "statement_cell": best.get("begin_cell", ""),
        })

    if not formula_items:
        return []

    return [{
        "table_block": table_block,
        "table_title_raw": target.get("table_title_raw", ""),
        "statement_sheet": best.get("sheet_name", ""),
        "formula_items": formula_items,
    }]


def _extract_revenue_cost_combined_values(table_block, forced_total_row: int = 0):
    """
    营业收入、营业成本合并表（仅合计行）：
    - 本年发生额-收入 / 本年发生额-成本
    - 上年发生额-收入 / 上年发生额-成本
    """
    ws = table_block.get("ws")
    if ws is None:
        return {}

    start_col = int(table_block.get("start_col", 1))
    end_col = int(table_block.get("end_col", start_col))
    header_row = int(table_block.get("header_row", 0))
    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))
    end_col_idx = int(table_block.get("end_col_idx", 0))
    begin_col_idx = int(table_block.get("begin_col_idx", 0))

    total_row = int(forced_total_row or 0)
    if total_row <= 0:
        total_row = _find_row_in_table_block_by_keywords(
            table_block,
            include_keywords=("合计",),
        )
    if total_row <= 0:
        return {}

    alias_row = header_row
    alias_positions = _collect_header_alias_positions(ws, alias_row, start_col, end_col)
    if not alias_positions:
        scan_alias_end = min(max(data_start, header_row + 2), data_end)
        for rr in range(header_row, scan_alias_end + 1):
            alias_positions = _collect_header_alias_positions(ws, rr, start_col, end_col)
            if alias_positions:
                alias_row = rr
                break

    end_period_cols = [c for c, t, _ in alias_positions if t == "end"]
    begin_period_cols = [c for c, t, _ in alias_positions if t == "begin"]
    end_period_start = min(end_period_cols) if end_period_cols else (end_col_idx or 0)
    begin_period_start = min(begin_period_cols) if begin_period_cols else (begin_col_idx or 0)

    all_period_starts = sorted(
        {c for c in (end_period_start, begin_period_start) if c and start_col <= c <= end_col}
    )

    def _period_right_bound(period_start: int) -> int:
        if not period_start:
            return 0
        right = end_col
        for c in all_period_starts:
            if c > period_start:
                right = c - 1
                break
        if right < period_start:
            right = period_start
        return right

    header_scan_end = min(max(data_start + 1, alias_row + 1), data_end)
    revenue_kw = normalize_subject_name("收入")
    cost_kw = normalize_subject_name("成本")

    def _column_header_norm(col_idx: int) -> str:
        text = ""
        for rr in range(alias_row, header_scan_end + 1):
            t = normalize_subject_name(_to_text(ws.Cells(rr, col_idx).Value))
            if t:
                text += t
        return text

    def _pick_revenue_cost_cols(period_start: int):
        if not period_start:
            return 0, 0
        period_end = _period_right_bound(period_start)
        if period_end < period_start:
            return 0, 0

        revenue_col = 0
        cost_col = 0
        for c in range(period_start, period_end + 1):
            h = _column_header_norm(c)
            if not h:
                continue
            if not revenue_col and revenue_kw in h:
                revenue_col = c
            if not cost_col and cost_kw in h:
                cost_col = c

        numeric_cols = []
        for c in range(period_start, period_end + 1):
            v = normalize_numeric_value(ws.Cells(total_row, c).Value)
            if v is not None:
                numeric_cols.append(c)
        if not revenue_col and numeric_cols:
            revenue_col = numeric_cols[0]
        if not cost_col and numeric_cols:
            for cc in numeric_cols:
                if cc != revenue_col:
                    cost_col = cc
                    break

        return revenue_col, cost_col

    def _build_item(col_idx: int):
        if not col_idx:
            return {}
        value = normalize_numeric_value(ws.Cells(total_row, col_idx).Value)
        if value is None:
            return {}
        return {
            "review_row": total_row,
            "review_col": col_idx,
            "review_cell": _a1(total_row, col_idx),
            "value": value,
        }

    end_revenue_col, end_cost_col = _pick_revenue_cost_cols(end_period_start)
    begin_revenue_col, begin_cost_col = _pick_revenue_cost_cols(begin_period_start)

    return {
        "end_revenue": _build_item(end_revenue_col),
        "end_cost": _build_item(end_cost_col),
        "begin_revenue": _build_item(begin_revenue_col),
        "begin_cost": _build_item(begin_cost_col),
    }


def match_revenue_cost_combined_table(target, statement_data, sheet_pos: dict):
    """
    营业收入、营业成本合并表专用复核：
    仅取“合计”行四个值，分别匹配利润表“营业收入/营业成本”本年与上年金额。
    """
    table_block = target.get("table_block", {})
    table_title_raw = target.get("table_title_raw", "")
    total_targets = target.get("total_targets", [])
    subject_index = (statement_data or {}).get("subject_index", {})

    total_kw = normalize_subject_name("合计")
    revenue_norm = normalize_subject_name("营业收入")
    cost_norm = normalize_subject_name("营业成本")

    total_row = 0
    for t in total_targets:
        lbl = t.get("total_label_norm", "")
        if lbl and (lbl == total_kw or total_kw in lbl):
            total_row = int(t.get("row", 0))
            break
    if total_row <= 0:
        total_row = _find_row_in_table_block_by_keywords(
            table_block,
            include_keywords=("合计",),
        )
    if total_row <= 0:
        return []

    values = _extract_revenue_cost_combined_values(table_block, forced_total_row=total_row)
    if not values:
        return []

    def _pick_profit_statement_row(subject_norm: str):
        candidates = subject_index.get(subject_norm, [])
        if not candidates:
            return {}
        profit_candidates = [x for x in candidates if _sheet_role(x.get("sheet_name", "")) == "利润表"]
        if profit_candidates:
            candidates = profit_candidates
        return sorted(
            candidates,
            key=lambda x: (
                0 if _sheet_role(x.get("sheet_name", "")) == "利润表" else 1,
                sheet_pos.get(x.get("sheet_name", ""), 999),
                x.get("row", 999999),
            ),
        )[0]

    revenue_stmt = _pick_profit_statement_row(revenue_norm)
    cost_stmt = _pick_profit_statement_row(cost_norm)

    matches = []

    if revenue_stmt:
        formula_items = []
        end_item = values.get("end_revenue", {})
        begin_item = values.get("begin_revenue", {})
        if (
            end_item
            and _numeric_equal(end_item.get("value"), revenue_stmt.get("end_value"))
            and end_item.get("review_cell")
            and revenue_stmt.get("end_cell")
        ):
            formula_items.append({
                "period": "end",
                "review_row": int(end_item.get("review_row", 0)),
                "review_col": int(end_item.get("review_col", 0)),
                "review_cell": end_item.get("review_cell", ""),
                "statement_cell": revenue_stmt.get("end_cell", ""),
            })
        if (
            begin_item
            and _numeric_equal(begin_item.get("value"), revenue_stmt.get("begin_value"))
            and begin_item.get("review_cell")
            and revenue_stmt.get("begin_cell")
        ):
            formula_items.append({
                "period": "begin",
                "review_row": int(begin_item.get("review_row", 0)),
                "review_col": int(begin_item.get("review_col", 0)),
                "review_cell": begin_item.get("review_cell", ""),
                "statement_cell": revenue_stmt.get("begin_cell", ""),
            })
        if formula_items:
            matches.append({
                "table_block": table_block,
                "table_title_raw": table_title_raw,
                "statement_sheet": revenue_stmt.get("sheet_name", ""),
                "formula_items": formula_items,
            })

    if cost_stmt:
        formula_items = []
        end_item = values.get("end_cost", {})
        begin_item = values.get("begin_cost", {})
        if (
            end_item
            and _numeric_equal(end_item.get("value"), cost_stmt.get("end_value"))
            and end_item.get("review_cell")
            and cost_stmt.get("end_cell")
        ):
            formula_items.append({
                "period": "end",
                "review_row": int(end_item.get("review_row", 0)),
                "review_col": int(end_item.get("review_col", 0)),
                "review_cell": end_item.get("review_cell", ""),
                "statement_cell": cost_stmt.get("end_cell", ""),
            })
        if (
            begin_item
            and _numeric_equal(begin_item.get("value"), cost_stmt.get("begin_value"))
            and begin_item.get("review_cell")
            and cost_stmt.get("begin_cell")
        ):
            formula_items.append({
                "period": "begin",
                "review_row": int(begin_item.get("review_row", 0)),
                "review_col": int(begin_item.get("review_col", 0)),
                "review_cell": begin_item.get("review_cell", ""),
                "statement_cell": cost_stmt.get("begin_cell", ""),
            })
        if formula_items:
            matches.append({
                "table_block": table_block,
                "table_title_raw": table_title_raw,
                "statement_sheet": cost_stmt.get("sheet_name", ""),
                "formula_items": formula_items,
            })

    return matches


def _extract_period_value_cells_for_target_row(
    table_block,
    row_include_keywords: tuple[str, ...],
    value_keyword: str,
):
    ws = table_block.get("ws")
    if ws is None:
        return {}

    start_col = int(table_block.get("start_col", 1))
    end_col = int(table_block.get("end_col", start_col))
    header_row = int(table_block.get("header_row", 0))
    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))
    end_col_idx = int(table_block.get("end_col_idx", 0))
    begin_col_idx = int(table_block.get("begin_col_idx", 0))

    target_row = _find_row_in_table_block_by_keywords(
        table_block,
        include_keywords=row_include_keywords,
    )
    if target_row <= 0:
        return {}

    alias_row = header_row
    alias_positions = _collect_header_alias_positions(ws, alias_row, start_col, end_col)
    if not alias_positions:
        scan_alias_end = min(max(data_start, header_row + 2), data_end)
        for rr in range(header_row, scan_alias_end + 1):
            alias_positions = _collect_header_alias_positions(ws, rr, start_col, end_col)
            if alias_positions:
                alias_row = rr
                break

    end_period_cols = [c for c, t, _ in alias_positions if t == "end"]
    begin_period_cols = [c for c, t, _ in alias_positions if t == "begin"]
    end_period_start = min(end_period_cols) if end_period_cols else (end_col_idx or 0)
    begin_period_start = min(begin_period_cols) if begin_period_cols else (begin_col_idx or 0)
    all_period_starts = sorted(
        {c for c in (end_period_start, begin_period_start) if c and start_col <= c <= end_col}
    )
    header_scan_end = min(max(data_start + 1, alias_row + 1), data_end)
    value_kw = normalize_subject_name(value_keyword)

    def _period_right_bound(period_start: int) -> int:
        if not period_start:
            return 0
        right = end_col
        for c in all_period_starts:
            if c > period_start:
                right = c - 1
                break
        if right < period_start:
            right = period_start
        return right

    def _column_header_norm(col_idx: int) -> str:
        text = ""
        for rr in range(alias_row, header_scan_end + 1):
            t = normalize_subject_name(_to_text(ws.Cells(rr, col_idx).Value))
            if t:
                text += t
        return text

    def _build_period(period_start: int):
        if not period_start:
            return {}
        period_end = _period_right_bound(period_start)
        value_col = 0
        for c in range(period_start, period_end + 1):
            h = _column_header_norm(c)
            if h and value_kw in h:
                value_col = c
                break
        if not value_col:
            value_col = period_start
        value = normalize_numeric_value(ws.Cells(target_row, value_col).Value)
        if value is None:
            return {}
        return {
            "review_row": target_row,
            "review_col": value_col,
            "review_cell": _a1(target_row, value_col),
            "review_value": value,
        }

    end_item = _build_period(end_period_start)
    begin_item = _build_period(begin_period_start)
    if not end_item and not begin_item:
        return {}
    return {"end": end_item, "begin": begin_item}


def match_parent_company_oci_total(target, statement_data, sheet_pos: dict):
    table_title_norm = target.get("table_title_norm", "")
    if normalize_subject_name("归属于母公司所有者的其他综合收益") not in table_title_norm:
        return []

    table_block = target.get("table_block", {})
    review_points = _extract_period_value_cells_for_target_row(
        table_block,
        row_include_keywords=("其他综合收益合计",),
        value_keyword="税后净额",
    )
    if not review_points:
        return []

    subject_index = (statement_data or {}).get("subject_index", {})
    stmt_subject_norm = normalize_subject_name("其他综合收益的税后净额")
    candidates = subject_index.get(stmt_subject_norm, [])
    if not candidates:
        return []

    profit_candidates = [x for x in candidates if _sheet_role(x.get("sheet_name", "")) == "利润表"]
    if profit_candidates:
        candidates = profit_candidates

    best = sorted(
        candidates,
        key=lambda x: (
            0 if _sheet_role(x.get("sheet_name", "")) == "利润表" else 1,
            sheet_pos.get(x.get("sheet_name", ""), 999),
            x.get("row", 999999),
        ),
    )[0]

    end_item = review_points.get("end", {})
    begin_item = review_points.get("begin", {})
    formula_items = []
    if (
        end_item
        and _numeric_equal(end_item.get("review_value"), best.get("end_value"))
        and end_item.get("review_cell")
        and best.get("end_cell")
    ):
        formula_items.append({
            "period": "end",
            "review_row": int(end_item.get("review_row", 0)),
            "review_col": int(end_item.get("review_col", 0)),
            "review_cell": end_item.get("review_cell", ""),
            "statement_cell": best.get("end_cell", ""),
        })
    if (
        begin_item
        and _numeric_equal(begin_item.get("review_value"), best.get("begin_value"))
        and begin_item.get("review_cell")
        and best.get("begin_cell")
    ):
        formula_items.append({
            "period": "begin",
            "review_row": int(begin_item.get("review_row", 0)),
            "review_col": int(begin_item.get("review_col", 0)),
            "review_cell": begin_item.get("review_cell", ""),
            "statement_cell": best.get("begin_cell", ""),
        })

    if not formula_items:
        return []

    return [{
        "table_block": table_block,
        "table_title_raw": target.get("table_title_raw", ""),
        "statement_sheet": best.get("sheet_name", ""),
        "formula_items": formula_items,
    }]


def _sheet_name_key_keep_suffix(text: str) -> str:
    if text is None:
        return ""
    trans = str.maketrans({
        "（": "(",
        "）": ")",
        "：": ":",
        "　": " ",
    })
    return re.sub(r"\s+", "", str(text).translate(trans)).lower()


def _find_sheet_by_name_keep_suffix(workbook, target_names: list[str], require_consolidated: bool | None = None):
    keys = [_sheet_name_key_keep_suffix(x) for x in (target_names or []) if x]
    if not keys:
        return None
    exact = None
    contains = None
    for i in range(1, workbook.Sheets.Count + 1):
        ws = workbook.Sheets(i)
        is_consolidated = _is_consolidated_sheet_name(ws.Name)
        if require_consolidated is True and not is_consolidated:
            continue
        if require_consolidated is False and is_consolidated:
            continue
        ws_key = _sheet_name_key_keep_suffix(ws.Name)
        if ws_key in keys:
            exact = ws
            break
        for key in keys:
            if key and key in ws_key and contains is None:
                contains = ws
                break
    return exact or contains


def _retained_earnings_sheet_targets_for_mode(report_mode: str):
    mode = _normalize_report_mode(report_mode)
    if mode == "consolidated":
        return (
            ["合并所有者权益变动表"],
            ["合并所有者权益变动表(续)", "合并所有者权益变动表（续）"],
            True,
        )
    return (
        ["所有者权益变动表"],
        ["所有者权益变动表(续)", "所有者权益变动表（续）"],
        False,
    )


def _find_retained_earnings_column(ws) -> int:
    if ws is None:
        return 0
    try:
        start_row, end_row, start_col, end_col = _get_used_range_bounds(ws)
    except Exception:
        return 0
    target_norm = normalize_subject_name(_RETAINED_EARNINGS_TITLE)
    scan_end = min(end_row, start_row + 30)
    for r in range(start_row, scan_end + 1):
        for c in range(start_col, end_col + 1):
            text_norm = normalize_subject_name(_to_text(ws.Cells(r, c).Value))
            if not text_norm:
                continue
            if text_norm == target_norm or target_norm in text_norm:
                return c
    return 0


def _find_owner_equity_row_by_label(ws, label_text: str, target_col: int = 0) -> int:
    if ws is None:
        return 0
    try:
        start_row, end_row, start_col, end_col = _get_used_range_bounds(ws)
    except Exception:
        return 0
    label_norm = normalize_subject_name(label_text)
    if not label_norm:
        return 0

    scan_left_end = min(end_col, max(start_col + 8, (target_col - 1) if target_col > 0 else start_col + 8))
    for r in range(start_row, end_row + 1):
        row_norm = ""
        for c in range(start_col, scan_left_end + 1):
            t = normalize_subject_name(_to_text(ws.Cells(r, c).Value))
            if t:
                row_norm += t
        if row_norm and label_norm in row_norm:
            return r

    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            t = normalize_subject_name(_to_text(ws.Cells(r, c).Value))
            if t and label_norm in t:
                return r
    return 0


def _extract_retained_earnings_note_rows(table_block):
    ws = table_block.get("ws")
    if ws is None:
        return {}
    start_col = int(table_block.get("start_col", 1))
    end_col = int(table_block.get("end_col", start_col))
    data_start = int(table_block.get("data_start_row", 0))
    data_end = int(table_block.get("table_end_row", 0))
    end_col_idx = int(table_block.get("end_col_idx", 0))
    begin_col_idx = int(table_block.get("begin_col_idx", 0))

    wanted_labels = [
        "上年年末余额",
        "本年年初余额",
        "本年增加额",
        "本年减少额",
        "本年年末余额",
    ]
    wanted_norms = [normalize_subject_name(x) for x in wanted_labels]
    rows = {}
    for r in range(data_start, data_end + 1):
        label_text = ""
        for c in range(start_col, min(end_col, start_col + 3) + 1):
            t = _to_text(ws.Cells(r, c).Value)
            if t:
                label_text += t
        label_norm = normalize_subject_name(label_text)
        if not label_norm:
            continue
        matched_norm = ""
        for wn in wanted_norms:
            if wn in label_norm:
                matched_norm = wn
                break
        if not matched_norm:
            continue
        rows[matched_norm] = {
            "row": r,
            "end_cell": _a1(r, end_col_idx) if end_col_idx else "",
            "begin_cell": _a1(r, begin_col_idx) if begin_col_idx else "",
        }
    return rows


def _is_cashflow_statement_target(target: dict) -> bool:
    cashflow_norm = normalize_subject_name(_CASHFLOW_STATEMENT_TITLE)
    table_title_norm = target.get("table_title_norm", "")
    parent_title_norm = normalize_subject_name(target.get("table_block", {}).get("main_title_norm", ""))
    return bool(
        (cashflow_norm and cashflow_norm in table_title_norm)
        or (cashflow_norm and cashflow_norm in parent_title_norm)
    )


def _iter_cashflow_special_review_rows(table_block: dict) -> list[dict]:
    ws = table_block.get("ws")
    if ws is None:
        return []

    start_col = int(table_block.get("start_col", 1) or 1)
    data_start = int(table_block.get("data_start_row", 0) or 0)
    data_end = int(table_block.get("table_end_row", 0) or 0)
    end_col_idx = int(table_block.get("end_col_idx", 0) or 0)
    begin_col_idx = int(table_block.get("begin_col_idx", 0) or 0)
    if data_start <= 0 or data_end <= 0 or data_end < data_start:
        return []
    if end_col_idx <= 0 and begin_col_idx <= 0:
        return []

    rows = []
    for r in range(data_start, data_end + 1):
        label_raw = _to_text(ws.Cells(r, start_col).Value)
        label_norm = normalize_subject_name(label_raw)
        if not label_norm:
            continue
        if is_total_like_subject(label_raw):
            continue
        rows.append({
            "row": r,
            "label_raw": label_raw,
            "label_norm": label_norm,
            "end_col": end_col_idx,
            "begin_col": begin_col_idx,
            "end_cell": _a1(r, end_col_idx) if end_col_idx else "",
            "begin_cell": _a1(r, begin_col_idx) if begin_col_idx else "",
        })
    return rows


def _pick_cashflow_review_row_by_aliases(review_rows: list[dict], aliases: tuple[str, ...]) -> dict:
    alias_norms = [normalize_subject_name(x) for x in aliases if x]
    if not alias_norms:
        return {}

    for row in review_rows:
        if row.get("label_norm", "") in alias_norms:
            return row

    for row in review_rows:
        row_norm = row.get("label_norm", "")
        if not row_norm:
            continue
        if any((a in row_norm) or (row_norm in a) for a in alias_norms):
            return row
    return {}


def _pick_cashflow_profit_statement_row(
    subject_index: dict,
    subject_name: str,
    sheet_pos: dict,
    prefer_consolidated: bool,
    expected_sheet_role: str = "利润表",
) -> dict:
    subject_norm = normalize_subject_name(subject_name)
    candidates = subject_index.get(subject_norm, [])
    if not candidates:
        return {}

    def _rank(item: dict):
        sheet_name = item.get("sheet_name", "")
        is_cons = _is_consolidated_sheet_name(sheet_name)
        cons_rank = 0 if is_cons == prefer_consolidated else 1
        return (
            0 if _sheet_role(sheet_name) == expected_sheet_role else 1,
            cons_rank,
            sheet_pos.get(sheet_name, 999),
            int(item.get("row", 999999)),
        )

    return sorted(candidates, key=_rank)[0]


def build_cashflow_profit_special_results(review_targets, statement_data):
    """
    现金流量表/合并现金流量表专项（右侧贴近写入）：
    1) 净利润 -> 复核单元格 - 利润表净利润
    2) 信用资产减值损失/信用减值损失 -> 复核单元格 + 利润表信用减值损失
    3) 资产减值损失 -> 复核单元格 + 利润表资产减值损失
    4) 公允价值变动损失/收益 -> 复核单元格 + 利润表公允价值变动收益
    5) 现金的年末余额 -> 复核单元格 - 现金流量表期末现金及现金等价物余额
    6) 减：现金的年初余额 -> 复核单元格 - 现金流量表期初现金及现金等价物余额
    7) 现金及现金等价物净增加额 -> 复核单元格 - 现金流量表现金及现金等价物净增加额
    """
    subject_index = (statement_data or {}).get("subject_index", {})
    sheet_order = (statement_data or {}).get("sheet_order", [])
    sheet_pos = {name: idx for idx, name in enumerate(sheet_order)}
    if not subject_index:
        return []

    consolidated_norm = normalize_subject_name("合并")
    mappings = [
        # --- 利润表映射 ---
        {
            "aliases": ("净利润",),
            "statement_subject": "净利润",
            "operator": "-",
            "sheet_role": "利润表",
        },
        {
            "aliases": ("信用资产减值损失", "信用减值损失"),
            "statement_subject": "信用减值损失",
            "operator": "+",
            "sheet_role": "利润表",
        },
        {
            "aliases": (
                "资产减值损失",
                "资产减值损失（损失以\u201c-\u201d号填列）",
            ),
            "statement_subject": "资产减值损失",
            "operator": "+",
            "sheet_role": "利润表",
        },
        {
            "aliases": (
                "投资损失",
                "投资损失（收益以“－”号填列）",
                "投资损失（收益以“-”号填列）",
            ),
            "statement_subject": "投资收益",
            "operator": "+",
            "sheet_role": "利润表",
        },
        {
            "aliases": (
                "公允价值变动收益",
                "公允价值变动损失",
                "公允价值变动损失（收益以\u201c-\u201d号填列）",
                "公允价值变动收益（损失以\u201c-\u201d号填列）",
            ),
            "statement_subject": "公允价值变动收益",
            "operator": "+",
            "sheet_role": "利润表",
        },
        # --- 现金流量表 sheet 映射 ---
        {
            "aliases": ("现金的年末余额",),
            "statement_subject": "期末现金及现金等价物余额",
            "operator": "-",
            "sheet_role": "现金流量表",
        },
        {
            "aliases": ("减：现金的年初余额", "现金的年初余额"),
            "statement_subject": "期初现金及现金等价物余额",
            "operator": "-",
            "sheet_role": "现金流量表",
        },
        {
            "aliases": ("现金及现金等价物净增加额",),
            "statement_subject": "现金及现金等价物净增加额",
            "operator": "-",
            "sheet_role": "现金流量表",
        },
    ]

    _CASHFLOW_COMPOSITION_SKIP_NORM = normalize_subject_name("现金和现金等价物的构成")

    results = []
    for target in review_targets or []:
        if not _is_cashflow_statement_target(target):
            continue

        # 跳过"现金和现金等价物的构成"表，不需要复核
        _title_norm = target.get("table_title_norm", "")
        _parent_norm = normalize_subject_name(target.get("table_block", {}).get("main_title_norm", ""))
        _raw_norm = normalize_subject_name(target.get("table_title_raw", ""))
        if (_CASHFLOW_COMPOSITION_SKIP_NORM in _title_norm
                or _CASHFLOW_COMPOSITION_SKIP_NORM in _parent_norm
                or _CASHFLOW_COMPOSITION_SKIP_NORM in _raw_norm):
            continue

        table_block = target.get("table_block", {})
        review_rows = _iter_cashflow_special_review_rows(table_block)
        if not review_rows:
            continue

        table_title_norm = target.get("table_title_norm", "")
        parent_title_norm = normalize_subject_name(table_block.get("main_title_norm", ""))
        prefer_consolidated = (consolidated_norm in table_title_norm) or (consolidated_norm in parent_title_norm)

        for mapping in mappings:
            review_row = _pick_cashflow_review_row_by_aliases(review_rows, mapping.get("aliases", ()))
            if not review_row:
                continue

            statement_row = _pick_cashflow_profit_statement_row(
                subject_index=subject_index,
                subject_name=mapping.get("statement_subject", ""),
                sheet_pos=sheet_pos,
                prefer_consolidated=prefer_consolidated,
                expected_sheet_role=mapping.get("sheet_role", "利润表"),
            )
            if not statement_row:
                continue

            operator = mapping.get("operator", "-")
            sheet_ref = _sheet_ref_for_formula(statement_row.get("sheet_name", ""))
            if not sheet_ref:
                continue

            formula_items = []
            for period in ("end", "begin"):
                review_col = int(review_row.get(f"{period}_col", 0) or 0)
                review_row_num = int(review_row.get("row", 0) or 0)
                if review_col <= 0 or review_row_num <= 0:
                    continue
                review_cell = review_row.get(f"{period}_cell", "") or _a1(review_row_num, review_col)
                statement_cell = statement_row.get(f"{period}_cell", "")
                if not review_cell or not statement_cell:
                    continue
                formula_items.append({
                    "period": period,
                    "review_row": review_row_num,
                    "review_col": review_col,
                    "formula": f"={review_cell}{operator}{sheet_ref}{statement_cell}",
                })

            if not formula_items:
                continue

            results.append({
                "table_block": table_block,
                "table_title_raw": target.get("table_title_raw", ""),
                "statement_sheet": statement_row.get("sheet_name", ""),
                "formula_items": formula_items,
                "special_rule": "cashflow_profit_right_result",
            })

    return results


def build_retained_earnings_special_results(review_targets, workbook, default_mode: str = ""):
    retained_title_norm = normalize_subject_name(_RETAINED_EARNINGS_TITLE)
    rules = [
        ("上年年末余额", "上年年末余额"),
        ("本年年初余额", "本年年初余额"),
        ("本年增加额", "综合收益总额"),
        ("本年减少额", "利润分配"),
        ("本年年末余额", "本年年末余额"),
    ]
    decrease_norm = normalize_subject_name("本年减少额")
    results = []

    for target in review_targets:
        table_block = target.get("table_block", {})
        table_title_norm = target.get("table_title_norm", "")
        parent_title_norm = normalize_subject_name(table_block.get("main_title_norm", ""))
        if retained_title_norm not in table_title_norm and retained_title_norm not in parent_title_norm:
            continue

        mode = _normalize_report_mode(table_block.get("report_mode", "") or default_mode)
        current_targets, prev_targets, require_consolidated = _retained_earnings_sheet_targets_for_mode(mode)
        ws_current = _find_sheet_by_name_keep_suffix(
            workbook, current_targets, require_consolidated=require_consolidated
        )
        ws_prev = _find_sheet_by_name_keep_suffix(
            workbook, prev_targets, require_consolidated=require_consolidated
        )
        if ws_prev is None:
            ws_prev = ws_current

        current_col = _find_retained_earnings_column(ws_current)
        prev_col = _find_retained_earnings_column(ws_prev)
        current_ref = _sheet_ref_for_formula(ws_current.Name) if ws_current is not None else ""
        prev_ref = _sheet_ref_for_formula(ws_prev.Name) if ws_prev is not None else ""

        note_rows = _extract_retained_earnings_note_rows(table_block)
        formula_items = []
        for note_label, stmt_label in rules:
            note_norm = normalize_subject_name(note_label)
            row_info = note_rows.get(note_norm, {})
            review_row = int(row_info.get("row", 0))
            if review_row <= 0:
                continue

            end_note_cell = row_info.get("end_cell", "")
            if end_note_cell:
                stmt_row = _find_owner_equity_row_by_label(ws_current, stmt_label, current_col)
                stmt_cell = _a1(stmt_row, current_col) if (stmt_row > 0 and current_col > 0) else ""
                rhs = f"{current_ref}{stmt_cell}" if (current_ref and stmt_cell) else "0"
                if note_norm == decrease_norm:
                    formula = f"={end_note_cell}+{rhs}"
                else:
                    formula = f"={end_note_cell}-{rhs}"
                formula_items.append({
                    "period": "end",
                    "review_row": review_row,
                    "formula": formula,
                })

            begin_note_cell = row_info.get("begin_cell", "")
            if begin_note_cell:
                stmt_row = _find_owner_equity_row_by_label(ws_prev, stmt_label, prev_col)
                stmt_cell = _a1(stmt_row, prev_col) if (stmt_row > 0 and prev_col > 0) else ""
                rhs = f"{prev_ref}{stmt_cell}" if (prev_ref and stmt_cell) else "0"
                if note_norm == decrease_norm:
                    formula = f"={begin_note_cell}+{rhs}"
                else:
                    formula = f"={begin_note_cell}-{rhs}"
                formula_items.append({
                    "period": "begin",
                    "review_row": review_row,
                    "formula": formula,
                })

        if formula_items:
            results.append({
                "table_block": table_block,
                "table_title_raw": target.get("table_title_raw", ""),
                "formula_items": formula_items,
            })

    return results


def _find_right_write_base_col_by_row(
    ws_review,
    table_block,
    review_row: int,
    needed_cols: int = 2,
) -> int:
    end_col = int(table_block.get("end_col", int(table_block.get("start_col", 1))))
    base_col = end_col + 1
    row = int(review_row)
    if row <= 0:
        return base_col
    for c in range(base_col, base_col + 30):
        ok = True
        for offset in range(max(1, needed_cols)):
            if not _is_cell_blank_and_unmerged(ws_review, row, c + offset):
                ok = False
                break
        if ok:
            return c
    return base_col


def write_retained_earnings_results_on_right(ws_review, special_results, error_state: dict | None = None):
    if error_state is None:
        error_state = {}
    error_state.setdefault("had_com_error", False)
    error_state.setdefault("failed_items", 0)

    written = 0
    for item in special_results:
        table_block = item.get("table_block", {})
        formula_items = item.get("formula_items", [])
        if not formula_items:
            continue
        row_items_map = {}
        for f in formula_items:
            row = int(f.get("review_row", 0))
            if row <= 0:
                continue
            row_items_map.setdefault(row, []).append(f)

        for row, row_items in row_items_map.items():
            sorted_items = sorted(
                row_items,
                key=lambda x: (
                    0 if x.get("period", "") == "end" else 1 if x.get("period", "") == "begin" else 2
                ),
            )
            base_col = _find_right_write_base_col_by_row(
                ws_review,
                table_block,
                review_row=row,
                needed_cols=max(1, len(sorted_items)),
            )
            for idx, f in enumerate(sorted_items):
                formula = f.get("formula", "")
                if not formula:
                    continue
                col = base_col + idx
                try:
                    cell = ws_review.Cells(row, col)
                    cell.Formula = formula
                    cell.NumberFormat = "0.00"
                    cell.HorizontalAlignment = -4152
                    written += 1
                except Exception as exc:
                    error_state["had_com_error"] = True
                    error_state["failed_items"] = int(error_state.get("failed_items", 0)) + 1
                    print(f"[警告] 未分配利润复核结果写入失败，已跳过单条：{exc}")
                    continue
    return written


def write_cashflow_profit_results_on_right(ws_review, special_results, error_state: dict | None = None):
    if error_state is None:
        error_state = {}
    error_state.setdefault("had_com_error", False)
    error_state.setdefault("failed_items", 0)

    written = 0
    for item in special_results or []:
        table_block = item.get("table_block", {})
        formula_items = item.get("formula_items", [])
        if not formula_items:
            continue

        row_items_map = {}
        for f in formula_items:
            row = int(f.get("review_row", 0))
            if row <= 0:
                continue
            row_items_map.setdefault(row, []).append(f)

        for row, row_items in row_items_map.items():
            sorted_items = sorted(
                row_items,
                key=lambda x: (
                    0 if x.get("period", "") == "end" else 1 if x.get("period", "") == "begin" else 2
                ),
            )
            base_col = _find_right_write_base_col_by_row(
                ws_review,
                table_block,
                review_row=row,
                needed_cols=max(1, len(sorted_items)),
            )
            for idx, f in enumerate(sorted_items):
                formula = f.get("formula", "")
                if not formula:
                    continue
                col = base_col + idx
                try:
                    cell = ws_review.Cells(row, col)
                    cell.Formula = formula
                    cell.NumberFormat = "0.00"
                    cell.HorizontalAlignment = -4152
                    written += 1
                except Exception as exc:
                    error_state["had_com_error"] = True
                    error_state["failed_items"] = int(error_state.get("failed_items", 0)) + 1
                    print(f"[警告] 现金流量表专项结果写入失败，已跳过单条：{exc}")
                    continue
    return written


def match_review_targets_with_statements(review_targets, statement_data):
    """
    表块级匹配：
    - 优先用合计类行做相等核对
    - 无合计类行时，启用整表数值兜底匹配
    """
    subject_index = (statement_data or {}).get("subject_index", {})
    sheet_order = (statement_data or {}).get("sheet_order", [])
    sheet_pos = {name: idx for idx, name in enumerate(sheet_order)}
    net_cashflow_norm = normalize_subject_name("经营活动产生的现金流量净额")
    receivable_norm = normalize_subject_name("应收账款")
    interest_receivable_norm = normalize_subject_name("应收利息")
    prepay_item_norm = normalize_subject_name("预付款项")
    prepay_account_norm = normalize_subject_name("预付账款")
    pre_received_norm = normalize_subject_name("预收款项")
    contract_liability_norm = normalize_subject_name("合同负债")
    inventory_norm = normalize_subject_name("存货")
    other_receivable_norm = normalize_subject_name("其他应收款")
    other_receivable_item_norm = normalize_subject_name("其他应收款项")
    revenue_cost_combined_title_norm = normalize_subject_name("营业收入、营业成本")
    other_receivable_combo_norm = normalize_subject_name("按信用风险特征组合计提坏账准备的其他应收款项")
    other_receivable_classify_norm = normalize_subject_name("按坏账准备计提方法分类披露其他应收款项")
    low_risk_combo_norm = normalize_subject_name("低风险组合")
    related_party_combo_norm = normalize_subject_name("合并范围内关联方组合")
    trading_fin_asset_norm = normalize_subject_name("交易性金融资产")
    notes_receivable_norm = normalize_subject_name("应收票据")
    contract_asset_norm = normalize_subject_name("合同资产")
    long_term_receivable_norm = normalize_subject_name("长期应收款")
    preferred_fair_value_subjects = {trading_fin_asset_norm}
    preferred_book_value_subjects = {
        inventory_norm,
        notes_receivable_norm,
        contract_asset_norm,
        long_term_receivable_norm,
    }
    period_only_title_norms = {
        normalize_subject_name("年初余额"),
        normalize_subject_name("年末余额"),
        normalize_subject_name("年初数"),
        normalize_subject_name("年末数"),
        normalize_subject_name("期初余额"),
        normalize_subject_name("期末余额"),
        normalize_subject_name("期初数"),
        normalize_subject_name("期末数"),
    }
    special_net_subjects = {
        receivable_norm,
        prepay_item_norm,
        prepay_account_norm,
        other_receivable_norm,
    }

    matches = []
    other_receivable_sub_combo_buckets = {}
    other_receivable_classify_done_keys = set()
    other_receivable_detail_rows = {}
    for rt in review_targets:
        rt_title_norm = rt.get("table_title_norm", "")
        rt_parent_norm = normalize_subject_name(rt.get("table_block", {}).get("main_title_norm", ""))
        is_other_receivable_parent_table = (
            (
                other_receivable_norm in rt_title_norm
                or other_receivable_item_norm in rt_title_norm
                or other_receivable_norm in rt_parent_norm
                or other_receivable_item_norm in rt_parent_norm
            )
            and ("分类" not in rt_title_norm)
            and ("组合" not in rt_title_norm)
            and ("坏账准备" not in rt_title_norm)
        )
        if not is_other_receivable_parent_table:
            continue
        for row_item in _iter_block_row_value_candidates(rt.get("table_block", {})):
            row_norm = row_item.get("label_norm", "")
            if row_norm and row_norm not in other_receivable_detail_rows:
                ws_obj = rt.get("table_block", {}).get("ws")
                other_receivable_detail_rows[row_norm] = {
                    **row_item,
                    "sheet_name": getattr(ws_obj, "Name", ""),
                }

    for target in review_targets:
        table_block = target.get("table_block", {})
        table_title_raw = target.get("table_title_raw", "")
        table_title_norm = target.get("table_title_norm", "")
        is_parent_oci_table = (
            normalize_subject_name("归属于母公司所有者的其他综合收益") in table_title_norm
        )
        table_parent_norm = normalize_subject_name(table_block.get("main_title_norm", ""))
        _log_match_debug(
            f"表块标题: table_title_raw='{table_title_raw}' | table_title_norm='{table_title_norm}' | main_title_norm='{table_parent_norm}'"
        )
        total_targets = target.get("total_targets", [])
        first_total_label_norm = total_targets[0].get("total_label_norm", "") if total_targets else ""
        inherited_subject_norm = ""
        if table_parent_norm in {prepay_item_norm, other_receivable_norm}:
            inherited_subject_norm = table_parent_norm
        elif (prepay_item_norm in table_parent_norm) or (prepay_account_norm in table_parent_norm):
            inherited_subject_norm = prepay_item_norm

        other_receivable_context = any(
            key and ((key in table_parent_norm) or (key in table_title_norm))
            for key in (other_receivable_norm, other_receivable_item_norm, other_receivable_combo_norm)
        )
        if other_receivable_context:
            inherited_subject_norm = other_receivable_norm

        is_other_receivable_sub_combo = (
            (low_risk_combo_norm in table_title_norm)
            or (related_party_combo_norm in table_title_norm)
        )
        is_period_only_title = table_title_norm in period_only_title_norms
        is_other_receivable_classify_context = (
            (other_receivable_classify_norm in table_title_norm)
            or (other_receivable_classify_norm in table_parent_norm)
            or (is_period_only_title and (other_receivable_classify_norm in table_parent_norm))
            or (
                other_receivable_context
                and ("坏账准备" in table_title_norm)
                and ("分类" in table_title_norm)
                and ((other_receivable_norm in table_title_norm) or (other_receivable_item_norm in table_title_norm))
            )
        )
        is_other_receivable_combo_context = (
            (other_receivable_combo_norm in table_title_norm)
            or (other_receivable_combo_norm in table_parent_norm)
            or (is_period_only_title and other_receivable_context)
        ) and (not is_other_receivable_classify_context)

        special_subject_from_title = ""
        if receivable_norm in table_title_norm:
            special_subject_from_title = receivable_norm
        elif (prepay_item_norm in table_title_norm) or (prepay_account_norm in table_title_norm):
            special_subject_from_title = prepay_item_norm
        elif (other_receivable_norm in table_title_norm) or (other_receivable_item_norm in table_title_norm):
            special_subject_from_title = other_receivable_norm
        else:
            explicit_title_subject = _resolve_explicit_subject_by_title(
                table_title_raw,
                table_title_norm,
                table_parent_norm,
            )
            if explicit_title_subject:
                special_subject_from_title = explicit_title_subject

        # 现金流量表收口：只识别“经营活动产生的现金流量净额”
        is_cashflow_block = (
            ("现金流量" in table_title_norm)
            or (net_cashflow_norm in table_title_norm)
            or any((net_cashflow_norm in t.get("total_label_norm", "")) for t in total_targets)
        )
        if is_cashflow_block:
            cashflow_matches = match_cashflow_net_operating(target, statement_data, sheet_pos)
            if cashflow_matches:
                matches.extend(cashflow_matches)
            continue

        # 营业收入、营业成本（双科目合并表）专用规则：仅合计行四值分别匹配利润表两科目
        is_revenue_cost_combined_table = (
            ("营业收入、营业成本" in (table_title_raw or ""))
            or (revenue_cost_combined_title_norm in table_title_norm)
        )
        if is_revenue_cost_combined_table:
            revenue_cost_matches = match_revenue_cost_combined_table(target, statement_data, sheet_pos)
            if revenue_cost_matches:
                matches.extend(revenue_cost_matches)
            continue

        if is_parent_oci_table:
            oci_matches = match_parent_company_oci_total(target, statement_data, sheet_pos)
            if oci_matches:
                matches.extend(oci_matches)
            # 该标题仅走专用规则，不回落到通用同名匹配
            continue

        special_subject_norm = resolve_special_statement_subject(table_title_norm, first_total_label_norm)
        subject_norm = special_subject_norm or table_title_norm
        if inherited_subject_norm:
            # 子表继承父科目（预付款项/其他应收款）
            subject_norm = inherited_subject_norm
        elif special_subject_from_title:
            # 标题包含别名时归一到主表科目
            subject_norm = special_subject_from_title
        if not subject_norm:
            continue

        # 先用科目候选命中；一旦命中即进入比对
        subject_norm_candidates = _build_subject_norm_candidates(table_title_raw, subject_norm)
        priority_subjects = []
        if inherited_subject_norm:
            priority_subjects.append(inherited_subject_norm)
        if special_subject_from_title and special_subject_from_title not in priority_subjects:
            priority_subjects.append(special_subject_from_title)
        if prepay_item_norm in priority_subjects and prepay_account_norm not in priority_subjects:
            priority_subjects.append(prepay_account_norm)
        if subject_norm == prepay_item_norm and prepay_account_norm not in priority_subjects:
            priority_subjects.append(prepay_account_norm)
        for pri in reversed(priority_subjects):
            if pri and pri not in subject_norm_candidates:
                subject_norm_candidates.insert(0, pri)
        _log_match_debug(f"科目候选 subject_norm_candidates={subject_norm_candidates}")
        candidates = []
        chosen_subject_norm = ""
        for cand in subject_norm_candidates:
            hit = subject_index.get(cand, [])
            if hit:
                candidates = hit
                chosen_subject_norm = cand
                break

        if not candidates and pre_received_norm in subject_norm_candidates:
            contract_liability_hits = subject_index.get(contract_liability_norm, [])
            if contract_liability_hits:
                candidates = contract_liability_hits
                chosen_subject_norm = contract_liability_norm

        if not candidates and (
            interest_receivable_norm in subject_norm_candidates or interest_receivable_norm in table_title_norm
        ):
            parent_interest_row = other_receivable_detail_rows.get(interest_receivable_norm, {})
            current_interest_row = {}
            current_rows = _iter_block_row_value_candidates(table_block)
            for row_item in current_rows:
                row_norm = row_item.get("label_norm", "")
                if row_norm == interest_receivable_norm or interest_receivable_norm in row_norm:
                    current_interest_row = row_item
                    break
            if not current_interest_row and current_rows:
                current_interest_row = current_rows[0]

            formula_items = []
            if (
                current_interest_row
                and parent_interest_row
                and _numeric_equal(current_interest_row.get("end_value"), parent_interest_row.get("end_value"))
                and current_interest_row.get("end_cell")
                and parent_interest_row.get("end_cell")
            ):
                formula_items.append({
                    "period": "end",
                    "review_row": int(current_interest_row.get("row", 0)),
                    "review_col": int(current_interest_row.get("end_col", 0)),
                    "review_cell": current_interest_row.get("end_cell", ""),
                    "statement_cell": parent_interest_row.get("end_cell", ""),
                })
            if (
                current_interest_row
                and parent_interest_row
                and _numeric_equal(current_interest_row.get("begin_value"), parent_interest_row.get("begin_value"))
                and current_interest_row.get("begin_cell")
                and parent_interest_row.get("begin_cell")
            ):
                formula_items.append({
                    "period": "begin",
                    "review_row": int(current_interest_row.get("row", 0)),
                    "review_col": int(current_interest_row.get("begin_col", 0)),
                    "review_cell": current_interest_row.get("begin_cell", ""),
                    "statement_cell": parent_interest_row.get("begin_cell", ""),
                })

            if formula_items:
                ws_obj = table_block.get("ws")
                matches.append({
                    "table_block": table_block,
                    "table_title_raw": table_title_raw,
                    "statement_sheet": parent_interest_row.get("sheet_name", "") or getattr(ws_obj, "Name", ""),
                    "formula_items": formula_items,
                })
                continue

        if is_other_receivable_combo_context and total_targets:
            value_total_kw = normalize_subject_name("账面价值合计")
            total_targets = sorted(
                total_targets,
                key=lambda x: 0 if value_total_kw in (x.get("total_label_norm", "")) else 1
            )

        # 利润表多科目块：标题包含多个科目时按行项目名匹配（仅在未命中科目候选时）
        is_multi_subject_title = any(sep in table_title_raw for sep in ("、", "，", ",", "和", "及", "/"))
        if not candidates and _is_profit_like_title(table_title_norm) and is_multi_subject_title:
            profit_matches = match_profit_detail_rows(target, statement_data, sheet_pos)
            if profit_matches:
                _log_match_debug(
                    f"候选科目未命中，改走利润表明细匹配成功：{len(profit_matches)} 条"
                )
                matches.extend(profit_matches)
                continue

        if not candidates:
            if _is_profit_like_title(table_title_norm):
                profit_matches = match_profit_detail_rows(target, statement_data, sheet_pos)
                if profit_matches:
                    _log_match_debug(
                        f"候选科目未命中，利润表明细兜底匹配成功：{len(profit_matches)} 条"
                    )
                    matches.extend(profit_matches)
                    continue
            _log_match_debug("未命中原因：候选科目未在主表索引命中")
            continue

        subject_norm = chosen_subject_norm or subject_norm
        is_special_net_subject = (
            (subject_norm in special_net_subjects)
            or (inherited_subject_norm in special_net_subjects)
            or (special_subject_from_title in special_net_subjects)
        )
        is_prefer_fair_value_subject = subject_norm in preferred_fair_value_subjects
        is_prefer_book_value_subject = subject_norm in preferred_book_value_subjects
        role_order = _subject_preferred_roles(subject_norm)
        role_pos = {role: i for i, role in enumerate(role_order)}

        def _candidate_rank(item):
            role = _sheet_role(item.get("sheet_name", ""))
            return (
                role_pos.get(role, len(role_order)),
                sheet_pos.get(item.get("sheet_name", ""), 999),
                item.get("row", 999999),
            )

        # 固定资产 / 固定资产情况：优先且尽量只用资产表
        if subject_norm == normalize_subject_name("固定资产"):
            asset_candidates = [x for x in candidates if _sheet_role(x.get("sheet_name", "")) == "资产表"]
            if asset_candidates:
                candidates = asset_candidates

        # 应收账款 / 预付账款：仅与资产表勾稽
        if is_special_net_subject:
            asset_candidates = [x for x in candidates if _sheet_role(x.get("sheet_name", "")) == "资产表"]
            if asset_candidates:
                candidates = asset_candidates

        best = sorted(candidates, key=_candidate_rank)[0]
        _log_match_debug(
            f"命中主表科目='{subject_norm}' | statement_sheet='{best.get('sheet_name', '')}' | statement_row={best.get('row', 0)} | end_cell='{best.get('end_cell', '')}' | begin_cell='{best.get('begin_cell', '')}'"
        )
        stmt_key = (best.get("sheet_name", ""), best.get("end_cell", ""), best.get("begin_cell", ""))
        if is_other_receivable_classify_context:
            # 命中分类披露表后，不再允许组合表替代同一主表科目
            other_receivable_classify_done_keys.add(stmt_key)

        if inherited_subject_norm == other_receivable_norm and is_other_receivable_sub_combo:
            # 子组合不单独核主表总额，先汇总净额后再核对
            net_values = extract_net_balance_values(table_block)
            end_net = net_values.get("end", {})
            begin_net = net_values.get("begin", {})

            bucket_key = (
                best.get("sheet_name", ""),
                best.get("end_cell", ""),
                best.get("begin_cell", ""),
                table_parent_norm or other_receivable_norm,
            )
            bucket = other_receivable_sub_combo_buckets.setdefault(
                bucket_key,
                {
                    "table_block": table_block,
                    "statement_sheet": best.get("sheet_name", ""),
                    "statement_end_cell": best.get("end_cell", ""),
                    "statement_begin_cell": best.get("begin_cell", ""),
                    "statement_end_value": best.get("end_value"),
                    "statement_begin_value": best.get("begin_value"),
                    "end_sum": Decimal("0"),
                    "begin_sum": Decimal("0"),
                    "end_cells": [],
                    "begin_cells": [],
                    "end_anchor_row": 0,
                    "end_anchor_col": 0,
                    "begin_anchor_row": 0,
                    "begin_anchor_col": 0,
                },
            )
            if end_net and end_net.get("net_value") is not None:
                bucket["end_sum"] += end_net.get("net_value")
                bucket["end_cells"].append(end_net.get("review_cell", ""))
                if not bucket["end_anchor_row"]:
                    bucket["end_anchor_row"] = int(end_net.get("review_row", 0))
                    bucket["end_anchor_col"] = int(end_net.get("review_col", 0))
            if begin_net and begin_net.get("net_value") is not None:
                bucket["begin_sum"] += begin_net.get("net_value")
                bucket["begin_cells"].append(begin_net.get("review_cell", ""))
                if not bucket["begin_anchor_row"]:
                    bucket["begin_anchor_row"] = int(begin_net.get("review_row", 0))
                    bucket["begin_anchor_col"] = int(begin_net.get("review_col", 0))
            continue

        end_hit = {}
        begin_hit = {}

        if is_prefer_fair_value_subject or is_prefer_book_value_subject:
            pref_keywords = ("公允价值",) if is_prefer_fair_value_subject else ("账面价值",)
            pref_values = extract_net_balance_values(
                table_block,
                preferred_value_keywords=pref_keywords,
                fallback_to_balance_minus_allowance=is_prefer_book_value_subject,
            )
            pref_end = pref_values.get("end", {})
            pref_begin = pref_values.get("begin", {})
            if (
                pref_end
                and _numeric_equal(pref_end.get("net_value"), best.get("end_value"))
                and pref_end.get("review_cell")
                and best.get("end_cell")
            ):
                end_hit = {
                    "review_row": pref_end.get("review_row", 0),
                    "review_col": pref_end.get("review_col", 0),
                    "review_cell": pref_end.get("review_cell", ""),
                    "statement_cell": best.get("end_cell", ""),
                }
            if (
                pref_begin
                and _numeric_equal(pref_begin.get("net_value"), best.get("begin_value"))
                and pref_begin.get("review_cell")
                and best.get("begin_cell")
            ):
                begin_hit = {
                    "review_row": pref_begin.get("review_row", 0),
                    "review_col": pref_begin.get("review_col", 0),
                    "review_cell": pref_begin.get("review_cell", ""),
                    "statement_cell": best.get("begin_cell", ""),
                }

        if is_special_net_subject:
            if is_other_receivable_classify_context:
                # 分类披露表：强制只用本表“合计”行做 账面余额-坏账准备 核验
                total_kw = normalize_subject_name("合计")
                classify_total_row = 0
                for t in total_targets:
                    lbl = t.get("total_label_norm", "")
                    if lbl and (lbl == total_kw or total_kw in lbl):
                        classify_total_row = int(t.get("row", 0))
                        break
                if classify_total_row <= 0:
                    classify_total_row = _find_row_in_table_block_by_keywords(
                        table_block,
                        include_keywords=("合计",),
                    )
                if classify_total_row > 0:
                    net_values = extract_net_balance_values(
                        table_block,
                        forced_total_row=classify_total_row,
                        require_total_contains_heji=True,
                    )
                    end_net = net_values.get("end", {})
                    begin_net = net_values.get("begin", {})
                    if (
                        end_net
                        and _numeric_equal(end_net.get("net_value"), best.get("end_value"))
                        and end_net.get("review_cell")
                        and best.get("end_cell")
                    ):
                        end_hit = {
                            "review_row": end_net.get("review_row", 0),
                            "review_col": end_net.get("review_col", 0),
                            "review_cell": end_net.get("review_cell", ""),
                            "statement_cell": best.get("end_cell", ""),
                        }
                    if (
                        begin_net
                        and _numeric_equal(begin_net.get("net_value"), best.get("begin_value"))
                        and begin_net.get("review_cell")
                        and best.get("begin_cell")
                    ):
                        begin_hit = {
                            "review_row": begin_net.get("review_row", 0),
                            "review_col": begin_net.get("review_col", 0),
                            "review_cell": begin_net.get("review_cell", ""),
                            "statement_cell": best.get("begin_cell", ""),
                        }
            else:
                # 第一优先：合计数直接与主表勾稽
                for t in total_targets:
                    if not end_hit and _numeric_equal(t.get("end_value"), best.get("end_value")) and t.get("end_cell"):
                        end_hit = {
                            "review_row": t.get("row", 0),
                            "review_col": t.get("end_col", 0),
                            "review_cell": t.get("end_cell", ""),
                            "statement_cell": best.get("end_cell", ""),
                        }
                    if not begin_hit and _numeric_equal(t.get("begin_value"), best.get("begin_value")) and t.get("begin_cell"):
                        begin_hit = {
                            "review_row": t.get("row", 0),
                            "review_col": t.get("begin_col", 0),
                            "review_cell": t.get("begin_cell", ""),
                            "statement_cell": best.get("begin_cell", ""),
                        }
                    if end_hit and begin_hit:
                        break

            if not is_other_receivable_classify_context:
                # 第二优先：直比不成立时，回退到账面余额-坏账准备
                need_end_net = not bool(end_hit)
                need_begin_net = not bool(begin_hit)
                if need_end_net or need_begin_net:
                    net_values = extract_net_balance_values(table_block)
                    end_net = net_values.get("end", {})
                    begin_net = net_values.get("begin", {})

                    if (
                        need_end_net
                        and end_net
                        and _numeric_equal(end_net.get("net_value"), best.get("end_value"))
                        and end_net.get("review_cell")
                        and best.get("end_cell")
                    ):
                        end_hit = {
                            "review_row": end_net.get("review_row", 0),
                            "review_col": end_net.get("review_col", 0),
                            "review_cell": end_net.get("review_cell", ""),
                            "statement_cell": best.get("end_cell", ""),
                        }
                    if (
                        need_begin_net
                        and begin_net
                        and _numeric_equal(begin_net.get("net_value"), best.get("begin_value"))
                        and begin_net.get("review_cell")
                        and best.get("begin_cell")
                    ):
                        begin_hit = {
                            "review_row": begin_net.get("review_row", 0),
                            "review_col": begin_net.get("review_col", 0),
                            "review_cell": begin_net.get("review_cell", ""),
                            "statement_cell": best.get("begin_cell", ""),
                        }
        else:
            # 第一层：优先合计类行
            for t in total_targets:
                if not end_hit and _numeric_equal(t.get("end_value"), best.get("end_value")) and t.get("end_cell"):
                    end_hit = {
                        "review_row": t.get("row", 0),
                        "review_col": t.get("end_col", 0),
                        "review_cell": t.get("end_cell", ""),
                        "statement_cell": best.get("end_cell", ""),
                    }
                if not begin_hit and _numeric_equal(t.get("begin_value"), best.get("begin_value")) and t.get("begin_cell"):
                    begin_hit = {
                        "review_row": t.get("row", 0),
                        "review_col": t.get("begin_col", 0),
                        "review_cell": t.get("begin_cell", ""),
                        "statement_cell": best.get("begin_cell", ""),
                    }
                if end_hit and begin_hit:
                    break

            # 第二层：无合计行时的兜底
            if not total_targets:
                fallback_hits = find_matching_value_cells_in_table_block(
                    table_block,
                    best.get("end_value"),
                    best.get("begin_value"),
                )
                end_hit = end_hit or fallback_hits.get("end_match", {})
                begin_hit = begin_hit or fallback_hits.get("begin_match", {})
                if end_hit and "statement_cell" not in end_hit:
                    end_hit["statement_cell"] = best.get("end_cell", "")
                if begin_hit and "statement_cell" not in begin_hit:
                    begin_hit["statement_cell"] = best.get("begin_cell", "")

        if not end_hit and not begin_hit:
            _log_match_debug(
                f"未命中原因：已命中科目但 statement_row 无可用匹配值（sheet='{best.get('sheet_name', '')}', row={best.get('row', 0)}）"
            )
            continue

        formula_items = []
        if end_hit.get("review_cell") and end_hit.get("statement_cell"):
            formula_items.append({
                "period": "end",
                "review_row": int(end_hit.get("review_row", 0)),
                "review_col": int(end_hit.get("review_col", 0)),
                "review_cell": end_hit.get("review_cell", ""),
                "statement_cell": end_hit.get("statement_cell", ""),
            })
        if begin_hit.get("review_cell") and begin_hit.get("statement_cell"):
            formula_items.append({
                "period": "begin",
                "review_row": int(begin_hit.get("review_row", 0)),
                "review_col": int(begin_hit.get("review_col", 0)),
                "review_cell": begin_hit.get("review_cell", ""),
                "statement_cell": begin_hit.get("statement_cell", ""),
            })

        if not formula_items:
            _log_match_debug(
                f"未命中原因：statement_row 已找到，但 statement_cell/end_cell/begin_cell 不完整（sheet='{best.get('sheet_name', '')}'）"
            )
            continue

        _log_match_debug(
            f"匹配成功：statement_sheet='{best.get('sheet_name', '')}' | statement_end_cell='{best.get('end_cell', '')}' | statement_begin_cell='{best.get('begin_cell', '')}'"
        )
        matches.append({
            "table_block": table_block,
            "table_title_raw": table_title_raw,
            "statement_sheet": best.get("sheet_name", ""),
            "formula_items": formula_items,
        })

    for bucket in other_receivable_sub_combo_buckets.values():
        bucket_stmt_key = (
            bucket.get("statement_sheet", ""),
            bucket.get("statement_end_cell", ""),
            bucket.get("statement_begin_cell", ""),
        )
        if bucket_stmt_key in other_receivable_classify_done_keys:
            # 分类披露表已完成同一主表科目核验时，不再用组合子表汇总替代
            continue
        formula_items = []
        if (
            bucket.get("statement_end_cell")
            and len(bucket.get("end_cells", [])) >= 2
            and _numeric_equal(bucket.get("end_sum"), bucket.get("statement_end_value"))
        ):
            end_expr = "+".join([x for x in bucket.get("end_cells", []) if x])
            if end_expr:
                formula_items.append({
                    "period": "end",
                    "review_row": int(bucket.get("end_anchor_row", 0)),
                    "review_col": int(bucket.get("end_anchor_col", 0)),
                    "review_cell": f"({end_expr})",
                    "statement_cell": bucket.get("statement_end_cell", ""),
                })
        if (
            bucket.get("statement_begin_cell")
            and len(bucket.get("begin_cells", [])) >= 2
            and _numeric_equal(bucket.get("begin_sum"), bucket.get("statement_begin_value"))
        ):
            begin_expr = "+".join([x for x in bucket.get("begin_cells", []) if x])
            if begin_expr:
                formula_items.append({
                    "period": "begin",
                    "review_row": int(bucket.get("begin_anchor_row", 0)),
                    "review_col": int(bucket.get("begin_anchor_col", 0)),
                    "review_cell": f"({begin_expr})",
                    "statement_cell": bucket.get("statement_begin_cell", ""),
                })
        if not formula_items:
            continue
        matches.append({
            "table_block": bucket.get("table_block", {}),
            "table_title_raw": "其他应收款组合汇总",
            "statement_sheet": bucket.get("statement_sheet", ""),
            "formula_items": formula_items,
        })

    return matches


def find_safe_formula_write_cell(ws, base_row, col, max_row: int = 1048576):
    """
    找到可写单元格：优先正下方；若非空则向下找最近空白。
    不覆盖原内容，不写入合并单元格区域。
    返回行号；找不到返回 0。
    """
    row = int(base_row) + 1
    while row <= max_row:
        cell = ws.Cells(row, col)
        try:
            if bool(cell.MergeCells):
                row += 1
                continue
        except Exception:
            pass

        val = cell.Value
        if val is None or (isinstance(val, str) and not val.strip()):
            return row
        row += 1

    return 0


def find_outside_result_anchor(ws_review, table_block):
    """
    找到表格外写入锚点：
    - 优先表格下方空白区域
    - 若下一表很近，则优先右侧空白
    - 仍不满足时，再继续向下搜索
    """
    start_row = int(table_block.get("header_row", 1))
    end_row = int(table_block.get("table_end_row", start_row))
    start_col = int(table_block.get("start_col", 1))
    end_col = int(table_block.get("end_col", start_col))
    next_start = int(table_block.get("next_table_start_row", 0))
    used_end_row = _get_used_range_bounds(ws_review)[1]

    below_start = end_row + 1
    below_end = (next_start - 1) if next_start else min(used_end_row + 20, 1048576)
    gap_rows = max(below_end - below_start + 1, 0)

    def _try_below():
        if gap_rows <= 0:
            return None
        for r in range(below_start, below_end + 1):
            if _row_blank_in_range(ws_review, r, start_col, end_col):
                return {"mode": "below", "row": r, "col": 0}
        return None

    def _try_right():
        base_col = end_col + 2
        for c in range(base_col, base_col + 10):
            if _is_cell_blank_and_unmerged(ws_review, start_row, c) and _is_cell_blank_and_unmerged(ws_review, start_row + 1, c):
                return {"mode": "right", "row": start_row, "col": c}
        return None

    if gap_rows >= 2:
        anchor = _try_below()
        if anchor:
            return anchor
    else:
        anchor = _try_right()
        if anchor:
            return anchor
        anchor = _try_below()
        if anchor:
            return anchor

    anchor = _try_right()
    if anchor:
        return anchor

    # 最终兜底：继续往下找空白行
    search_start = (next_start + 1) if next_start else (end_row + 1)
    for r in range(search_start, min(search_start + 300, 1048576)):
        if _row_blank_in_range(ws_review, r, start_col, end_col):
            return {"mode": "below", "row": r, "col": 0}

    return {"mode": "below", "row": min(used_end_row + 2, 1048576), "col": 0}


def write_zero_check_results_outside_table(ws_review, match_results, error_state: dict | None = None):
    """
    仅针对相等项写入公式，且写在“表格外”的空白区域。
    """
    if error_state is None:
        error_state = {}
    error_state.setdefault("had_com_error", False)
    error_state.setdefault("failed_items", 0)

    written = 0
    below_mode_base_rows = {}
    direct_anchor_subjects = {normalize_subject_name(x) for x in _BELOW_ANCHOR_DIRECT_SUBJECTS}
    for item in match_results:
        try:
            table_block = item.get("table_block", {})
            result_mode = str(item.get("result_mode", "") or "")
            formula_items = item.get("formula_items", [])
            if not formula_items:
                continue

            if result_mode == _INTERNAL_ARITHMETIC_RESULT_MODE:
                table_end_row = int(table_block.get("table_end_row", 0) or 0)
                next_start = int(table_block.get("next_table_start_row", 0) or 0)
                preferred_row = int(item.get("write_row", 0) or 0)
                if preferred_row <= 0 and table_end_row > 0:
                    preferred_row = table_end_row + 2
                max_row = (next_start - 1) if next_start else 1048576
                if max_row <= 0:
                    max_row = 1048576

                for formula_item in formula_items:
                    direct_formula = str(formula_item.get("direct_formula", "") or "")
                    review_col = int(formula_item.get("review_col", 0) or 0)
                    if not direct_formula or review_col <= 0:
                        continue

                    write_row = preferred_row
                    if write_row <= table_end_row or write_row > max_row:
                        write_row = 0
                    if write_row > 0 and (not _is_cell_blank_and_unmerged(ws_review, write_row, review_col)):
                        write_row = 0
                    if write_row <= 0:
                        base_row = table_end_row if table_end_row > 0 else max(1, int(table_block.get("header_row", 1)))
                        write_row = find_safe_formula_write_cell(
                            ws_review,
                            base_row,
                            review_col,
                            max_row=max_row,
                        )
                    if write_row <= 0 or write_row <= table_end_row or write_row > max_row:
                        continue
                    try:
                        cell = ws_review.Cells(write_row, review_col)
                        cell.Formula = direct_formula
                        cell.NumberFormat = "0.00"
                        written += 1
                    except Exception as exc:
                        error_state["had_com_error"] = True
                        error_state["failed_items"] = int(error_state.get("failed_items", 0)) + 1
                        print(
                            f"[匹配调试] 写入失败：表标题='{item.get('table_title_raw', '')}' | review_col='{review_col}' | 原因={exc}"
                        )
                        continue
                continue

            statement_sheet = item.get("statement_sheet", "")
            if not statement_sheet:
                continue
            sheet_ref = _sheet_ref_for_formula(statement_sheet)

            anchor = find_outside_result_anchor(ws_review, table_block)
            mode = anchor.get("mode", "below")
            anchor_row = int(anchor.get("row", 1))
            anchor_col = int(anchor.get("col", 0))
            base_write_row = 0
            if mode == "below":
                table_key = (
                    int(table_block.get("table_start_row", 0)),
                    int(table_block.get("table_end_row", 0)),
                    int(table_block.get("next_table_start_row", 0)),
                )
                cached_row = int(below_mode_base_rows.get(table_key, 0))
                if cached_row > 0:
                    base_write_row = cached_row
                else:
                    table_title_norm = normalize_subject_name(
                        table_block.get("table_title_norm", "") or item.get("table_title_raw", "")
                    )
                    table_end_row = int(table_block.get("table_end_row", 0))
                    is_direct_anchor_subject = table_title_norm in direct_anchor_subjects
                    if (
                        is_direct_anchor_subject
                        and anchor_row == table_end_row + 1
                        and _row_blank_in_range(
                            ws_review,
                            anchor_row,
                            int(table_block.get("start_col", 1)),
                            int(table_block.get("end_col", int(table_block.get("start_col", 1)))),
                        )
                    ):
                        base_write_row = anchor_row
                    else:
                        next_start = int(table_block.get("next_table_start_row", 0))
                        max_row = (next_start - 1) if next_start else 1048576
                        first_valid_col = 0
                        for formula_item in formula_items:
                            review_cell = formula_item.get("review_cell", "")
                            statement_cell = formula_item.get("statement_cell", "")
                            if not review_cell or not statement_cell:
                                continue
                            cand_col = int(formula_item.get("review_col", 0))
                            if cand_col > 0:
                                first_valid_col = cand_col
                                break
                        if first_valid_col > 0:
                            base_write_row = find_safe_formula_write_cell(
                                ws_review, anchor_row - 1, first_valid_col, max_row=max_row
                            )
                    if base_write_row > 0:
                        below_mode_base_rows[table_key] = base_write_row

            for idx, formula_item in enumerate(formula_items):
                review_cell = formula_item.get("review_cell", "")
                statement_cell = formula_item.get("statement_cell", "")
                if not review_cell or not statement_cell:
                    continue

                formula = f"={review_cell}-{sheet_ref}{statement_cell}"

                try:
                    if mode == "below":
                        preferred_col = int(formula_item.get("review_col", 0))
                        if preferred_col <= 0:
                            continue
                        write_row = base_write_row
                        if write_row and write_row > int(table_block.get("table_end_row", 0)):
                            cell = ws_review.Cells(write_row, preferred_col)
                            cell.Formula = formula
                            cell.NumberFormat = "0.00"
                            written += 1
                    else:
                        write_col = anchor_col
                        write_row = find_safe_formula_write_cell(ws_review, anchor_row + idx - 1, write_col)
                        if write_row:
                            cell = ws_review.Cells(write_row, write_col)
                            cell.Formula = formula
                            cell.NumberFormat = "0.00"
                            written += 1
                except Exception as exc:
                    error_state["had_com_error"] = True
                    error_state["failed_items"] = int(error_state.get("failed_items", 0)) + 1
                    print(
                        f"[匹配调试] 写入失败：表标题='{item.get('table_title_raw', '')}' | statement_sheet='{statement_sheet}' | review_cell='{review_cell}' | statement_cell='{statement_cell}' | 原因={exc}"
                    )
                    continue
        except Exception as exc:
            error_state["had_com_error"] = True
            error_state["failed_items"] = int(error_state.get("failed_items", 0)) + 1
            print(
                f"[匹配调试] 写入失败：表标题='{item.get('table_title_raw', '')}' | 原因=定位锚点失败({exc})"
            )
            continue

    return written


def extract_review_total_targets(ws_review):
    """
    兼容保留：返回“第一层合计类目标”扁平列表。
    """
    blocks = extract_review_table_blocks(ws_review)
    check_targets = extract_review_check_targets(ws_review, blocks)
    flattened = []
    for item in check_targets:
        for t in item.get("total_targets", []):
            flattened.append({
                "row": t.get("row"),
                "table_title_raw": item.get("table_title_raw", ""),
                "table_title_norm": item.get("table_title_norm", ""),
                "total_label_raw": t.get("total_label_raw", ""),
                "total_label_norm": t.get("total_label_norm", ""),
                "end_col": t.get("end_col", 0),
                "begin_col": t.get("begin_col", 0),
                "end_value": t.get("end_value"),
                "begin_value": t.get("begin_value"),
                "end_cell": t.get("end_cell", ""),
                "begin_cell": t.get("begin_cell", ""),
            })
    return flattened


def write_zero_check_formulas_to_review_sheet(ws_review, match_results):
    """
    兼容保留：旧接口改为调用新“表外写入”逻辑。
    """
    return write_zero_check_results_outside_table(ws_review, match_results)


# ============================ Office 格式转换 ============================
def _require_pywin32():
    try:
        import win32com.client  # noqa: F401
        import pythoncom  # noqa: F401
    except ImportError:
        print("=" * 60)
        print("[错误] 处理 .doc/.xls 文件需要安装 pywin32：")
        print("       pip install pywin32")
        print("=" * 60)
        sys.exit(1)


def _converted_path_in_source_dir(source_path: str, target_ext: str) -> str:
    return str(Path(source_path).with_suffix(target_ext))


def _should_reuse_converted_file(source_path: str, converted_path: str) -> bool:
    if not os.path.exists(converted_path):
        return False
    try:
        source_mtime = os.path.getmtime(source_path)
        converted_mtime = os.path.getmtime(converted_path)
    except OSError:
        return False
    if converted_mtime >= source_mtime:
        print(f"[信息] 检测到可复用的转换文件（时间更新）：{converted_path}")
        return True
    print(f"[信息] 检测到旧转换文件但已过期，将重新转换：{converted_path}")
    return False


def convert_doc_to_docx(doc_path: str) -> str:
    _require_pywin32()
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        app = win32com.client.Dispatch("Word.Application")
        app.Visible = False
        app.DisplayAlerts = False
        out = _converted_path_in_source_dir(doc_path, ".docx")
        doc = app.Documents.Open(os.path.abspath(doc_path))
        doc.SaveAs2(os.path.abspath(out), FileFormat=16)
        print(f"[信息] 已将 .doc 转换为 .docx: {out}")
        return out
    except Exception as exc:
        print(f"[错误] .doc 转 .docx 失败: {exc}")
        sys.exit(1)
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def convert_xls_to_xlsx(xls_path: str) -> str:
    _require_pywin32()
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = None
    wb = None
    try:
        app = win32com.client.Dispatch("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        wb = app.Workbooks.Open(os.path.abspath(xls_path))
        out = _converted_path_in_source_dir(xls_path, ".xlsx")
        wb.SaveAs(os.path.abspath(out), FileFormat=51)
        print(f"[信息] 已将 .xls 转换为 .xlsx: {out}")
        return out
    except Exception as exc:
        print(f"[错误] .xls 转 .xlsx 失败: {exc}")
        sys.exit(1)
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


# ============================ Word XML 解析 ============================
def _get_para_text(element):
    runs_text = []
    for run in element.findall(_qn("w:r")):
        for txt in run.findall(_qn("w:t")):
            if txt.text:
                runs_text.append(txt.text)
    return "".join(runs_text)


def _get_para_style_id(element):
    ppr = element.find(_qn("w:pPr"))
    if ppr is not None:
        pstyle = ppr.find(_qn("w:pStyle"))
        if pstyle is not None:
            return pstyle.get(_qn("w:val"), "")
    return ""


def _is_para_bold(element):
    ppr = element.find(_qn("w:pPr"))
    if ppr is not None:
        rpr = ppr.find(_qn("w:rPr"))
        if rpr is not None:
            b = rpr.find(_qn("w:b"))
            if b is not None:
                val = b.get(_qn("w:val"), "true")
                if val.lower() not in ("false", "0"):
                    return True

    runs = element.findall(_qn("w:r"))
    if not runs:
        return False
    bold_count = 0
    for run in runs:
        rpr = run.find(_qn("w:rPr"))
        if rpr is None:
            continue
        b = rpr.find(_qn("w:b"))
        if b is not None:
            val = b.get(_qn("w:val"), "true")
            if val.lower() not in ("false", "0"):
                bold_count += 1
    return bold_count > 0 and bold_count >= len(runs) / 2


def _get_para_alignment(element):
    ppr = element.find(_qn("w:pPr"))
    if ppr is not None:
        jc = ppr.find(_qn("w:jc"))
        if jc is not None:
            return jc.get(_qn("w:val"), None)
    return None


def _is_toc_paragraph(element, style_id: str, text: str) -> bool:
    sid = (style_id or "").strip().lower()
    if "toc" in sid or "目录" in sid:
        return True

    joined = _normalize_no_space(text)
    if joined == "目录" or joined.startswith("目录"):
        return True

    instr_text_nodes = element.findall(".//" + _qn("w:instrText"))
    for node in instr_text_nodes:
        node_text = (node.text or "").upper()
        if "TOC" in node_text:
            return True

    return False


def _resolve_target_heading_keywords_for_doc(body) -> tuple[str, ...]:
    mode = _normalize_report_mode(REPORT_MODE)
    if mode != "auto":
        return _target_heading_keywords_for_mode(mode)

    consolidated_norm = _normalize_no_space(TARGET_KEYWORD_CONSOLIDATED)
    for element in body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag
        if tag != "p":
            continue
        full_text = _get_para_text(element)
        style_id = _get_para_style_id(element)
        if _is_toc_paragraph(element, style_id, full_text):
            continue
        if consolidated_norm in _normalize_no_space(full_text):
            return (TARGET_KEYWORD_CONSOLIDATED,)

    return (TARGET_KEYWORD_SINGLE,)


def _report_mode_from_heading_text(text: str, fallback_mode: str = "single") -> str:
    text_norm = _normalize_no_space(text)
    if not text_norm:
        return _normalize_report_mode(fallback_mode)
    if _normalize_no_space(TARGET_KEYWORD_CONSOLIDATED) in text_norm:
        return "consolidated"
    if _normalize_no_space(TARGET_KEYWORD_SINGLE) in text_norm:
        return "single"
    return _normalize_report_mode(fallback_mode)


def _parse_word_table(tbl_element):
    grid_cols = tbl_element.findall(_qn("w:tblGrid") + "/" + _qn("w:gridCol"))
    total_cols = len(grid_cols) if grid_cols else 0
    trs = tbl_element.findall(_qn("w:tr"))
    total_rows = len(trs)
    if total_rows == 0:
        return {"rows": [], "merges": [], "row_count": 0, "col_count": 0}

    grid: list[list[object]] = [[None for _ in range(max(total_cols, 1) + 20)] for _ in range(total_rows)]
    merges = []

    for row_idx, tr in enumerate(trs):
        col_cursor = 0
        tcs = tr.findall(_qn("w:tc"))
        for tc in tcs:
            while col_cursor < len(grid[row_idx]) and grid[row_idx][col_cursor] is not None:
                col_cursor += 1

            cell_text = "\n".join(_get_para_text(p) for p in tc.findall(_qn("w:p")))
            tcpr = tc.find(_qn("w:tcPr"))
            h_span = 1
            v_merge_type = None

            if tcpr is not None:
                grid_span = tcpr.find(_qn("w:gridSpan"))
                if grid_span is not None:
                    try:
                        h_span = int(grid_span.get(_qn("w:val"), "1"))
                    except (ValueError, TypeError):
                        h_span = 1

                v_merge = tcpr.find(_qn("w:vMerge"))
                if v_merge is not None:
                    val = v_merge.get(_qn("w:val"), "")
                    v_merge_type = "restart" if val == "restart" else "continue"

            needed = col_cursor + h_span
            for r in range(total_rows):
                while len(grid[r]) < needed:
                    grid[r].append(None)

            if v_merge_type == "continue":
                for c_offset in range(h_span):
                    grid[row_idx][col_cursor + c_offset] = ""
            else:
                grid[row_idx][col_cursor] = cell_text
                for c_offset in range(1, h_span):
                    grid[row_idx][col_cursor + c_offset] = ""
                if h_span > 1:
                    merges.append((row_idx, col_cursor, row_idx, col_cursor + h_span - 1))

                if v_merge_type == "restart":
                    merge_end_row = row_idx
                    for future_row_idx in range(row_idx + 1, total_rows):
                        future_tr = trs[future_row_idx]
                        future_col_cursor = 0
                        found_continue = False
                        for future_tc in future_tr.findall(_qn("w:tc")):
                            future_tcpr = future_tc.find(_qn("w:tcPr"))
                            future_h_span = 1
                            if future_tcpr is not None:
                                gs = future_tcpr.find(_qn("w:gridSpan"))
                                if gs is not None:
                                    try:
                                        future_h_span = int(gs.get(_qn("w:val"), "1"))
                                    except (ValueError, TypeError):
                                        future_h_span = 1

                            if future_col_cursor == col_cursor:
                                if future_tcpr is not None:
                                    vm = future_tcpr.find(_qn("w:vMerge"))
                                    if vm is not None and vm.get(_qn("w:val"), "") != "restart":
                                        merge_end_row = future_row_idx
                                        found_continue = True
                                break
                            future_col_cursor += future_h_span

                        if not found_continue:
                            break

                    if merge_end_row > row_idx:
                        for c_offset in range(h_span):
                            merges.append((row_idx, col_cursor + c_offset, merge_end_row, col_cursor + c_offset))

            col_cursor += h_span

    actual_max_col = 0
    for row_data in grid:
        for c_idx in range(len(row_data) - 1, -1, -1):
            if row_data[c_idx] is not None and row_data[c_idx] != "":
                actual_max_col = max(actual_max_col, c_idx + 1)
                break
    actual_max_col = max(actual_max_col, total_cols, 1)

    trimmed = []
    for row_data in grid:
        trimmed.append([
            row_data[c] if c < len(row_data) and row_data[c] is not None else ""
            for c in range(actual_max_col)
        ])

    return {
        "rows": trimmed,
        "merges": merges,
        "row_count": total_rows,
        "col_count": actual_max_col,
    }


def extract_chapter_from_docx(
    docx_path: str,
    target_heading_keywords: tuple[str, ...] | None = None,
    forced_report_mode: str = "",
) -> tuple[list, str]:
    doc = _load_docx_document(docx_path)
    body = doc.element.body
    target_keywords = tuple(target_heading_keywords or ())
    if not target_keywords:
        target_keywords = _resolve_target_heading_keywords_for_doc(body)

    fallback_mode = _report_mode_from_heading_text(target_keywords[0] if target_keywords else "", REPORT_MODE)
    forced_mode_norm = _normalize_report_mode(forced_report_mode)
    if forced_mode_norm in {"single", "consolidated"}:
        fallback_mode = forced_mode_norm
    found_target = False
    content = []
    target_heading_text = ""
    target_heading_style_id = ""
    selected_mode = fallback_mode
    parent_heading_norm = _normalize_no_space(TARGET_KEYWORD_PARENT_COMPANY)
    reset_section_numbering = any(
        parent_heading_norm in _normalize_no_space(k)
        for k in target_keywords
        if k
    )
    level1_counter = 0
    level2_counter = 0
    last_main_title_norm = ""

    heading1_indices = {}
    pre_counter = 0
    for elem in body:
        tag_name = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
        if tag_name != "p":
            continue
        sid = _get_para_style_id(elem)
        txt = _get_para_text(elem).strip()
        if is_level1_heading_by_style(sid) or (txt and is_level1_heading_by_text(txt)):
            pre_counter += 1
            heading1_indices[id(elem)] = pre_counter

    for element in body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag

        if tag == "p":
            full_text = _get_para_text(element)
            style_id = _get_para_style_id(element)
            display_text = full_text.strip()

            is_h1_by_style = is_level1_heading_by_style(style_id)
            is_h1_by_text = is_level1_heading_by_text(display_text) if display_text else False
            if is_h1_by_style and display_text and not is_h1_by_text:
                if reset_section_numbering and found_target:
                    seq = max(level1_counter, 1)
                    display_text = f"{_int_to_chinese_num(seq)}、{_strip_existing_prefix(display_text)}"
                    level1_counter = seq + 1
                    level2_counter = 0
                    last_main_title_norm = _normalize_special_title(display_text)
                else:
                    seq = heading1_indices.get(id(element), 0)
                    if seq > 0:
                        display_text = f"{_int_to_chinese_num(seq)}、{display_text}"

            if not found_target:
                if is_target_heading(full_text, style_id, target_keywords) and not _is_toc_paragraph(element, style_id, full_text):
                    found_target = True
                    if reset_section_numbering:
                        level1_counter = 1
                        level2_counter = 0
                        last_main_title_norm = ""
                        if is_h1_by_style and display_text and not is_h1_by_text:
                            display_text = f"{_int_to_chinese_num(level1_counter)}、{_strip_existing_prefix(display_text)}"
                            level1_counter += 1
                            last_main_title_norm = _normalize_special_title(display_text)
                    target_heading_text = display_text or full_text
                    target_heading_style_id = style_id
                    selected_mode = _report_mode_from_heading_text(full_text, fallback_mode)
                    if forced_mode_norm in {"single", "consolidated"}:
                        selected_mode = forced_mode_norm
                    content.append(
                        {
                            "type": "paragraph",
                            "text": display_text,
                            "heading_level": 0,
                            "bold": True,
                            "alignment": _get_para_alignment(element),
                            "report_mode": selected_mode,
                        }
                    )
                    print(f"[信息] 找到目标章节: {display_text[:60]}")
            else:
                if should_stop_after_target_heading(
                    display_text,
                    style_id,
                    target_heading_text,
                    target_heading_style_id,
                    target_keywords,
                ):
                    print(f"[信息] 遇到下一个一级标题，停止提取: {display_text[:60]}")
                    break

                content.append(
                    {
                        "type": "paragraph",
                        "text": display_text,
                        "heading_level": get_heading_level(display_text, style_id),
                        "bold": _is_para_bold(element) or get_heading_level(display_text, style_id) >= 0,
                        "alignment": _get_para_alignment(element),
                        "report_mode": selected_mode,
                    }
                )
                if reset_section_numbering and is_level1_heading_by_text(display_text):
                    level2_counter = 0
                    last_main_title_norm = _normalize_special_title(display_text)

        elif tag == "tbl" and found_target:
            table_data = _parse_word_table(element)
            table_data["type"] = "table"
            table_data["report_mode"] = selected_mode
            content.append(table_data)

    return content, selected_mode


# ============================ 分块识别 ============================
def _is_descriptive_table_title_text(pure_text: str) -> bool:
    text = (pure_text or "").strip()
    if not text:
        return False
    if any(pattern.match(text) for pattern in _SUB_BLOCK_DESCRIPTIVE_PATTERNS):
        return True
    hit_count = sum(1 for kw in _SUB_BLOCK_TITLE_KEYWORDS if kw in text)
    return hit_count >= 1 and len(text) <= 90 and all(p not in text for p in ("。", "；", ";"))


def _is_forced_sub_block_title_text(text: str) -> bool:
    pure_text = _strip_existing_prefix(text)
    normalized = _normalize_no_space(pure_text)
    if not normalized:
        return False
    if is_fixed_asset_full_table_title(pure_text):
        return True
    if normalized in _FORCED_SUB_BLOCK_TIME_TITLES:
        return True
    if _matches_any_pattern(pure_text, _SUB_TITLE_PATTERNS[1:4]):
        return True
    if len(normalized) <= 30 and any(kw in normalized for kw in _FORCED_SUB_BLOCK_SHORT_KEYWORDS):
        return True
    return any(normalized.startswith(prefix) for prefix in _FORCED_SUB_BLOCK_PHRASE_PREFIXES)


def is_fixed_asset_full_table_title(text: str) -> bool:
    normalized = _normalize_no_space(_strip_existing_prefix(text))
    return normalized == _FIXED_ASSET_FULL_TABLE_TITLE


def _extract_sub_block_section_title(items: list) -> str:
    for item in items:
        if item.get("type") != "paragraph":
            continue
        text = (item.get("text") or "").strip()
        if not text:
            continue
        if is_fixed_asset_full_table_title(text):
            return _FIXED_ASSET_FULL_TABLE_TITLE
        if _is_sub_block_title(item):
            return _strip_existing_prefix(text)
    return ""


def _is_obvious_sub_title_text(pure_text: str) -> bool:
    if _is_forced_sub_block_title_text(pure_text):
        return True
    if _matches_any_pattern(pure_text, _SUB_TITLE_PATTERNS):
        return True
    if "基本情况" in pure_text:
        return True
    if any(kw in pure_text for kw in _SUB_BLOCK_TITLE_KEYWORDS) and len(pure_text) <= 90:
        return True
    return _is_descriptive_table_title_text(pure_text)


def _is_main_title(item: dict) -> bool:
    if item.get("type") != "paragraph":
        return False
    text = (item.get("text") or "").strip()
    if not text:
        return False

    heading_level = item.get("heading_level", -1)
    if heading_level in (0, 2, 3):
        return False

    pure_text = _strip_existing_prefix(text)
    if heading_level == 1:
        if _is_obvious_sub_title_text(pure_text):
            return False
        return True

    if heading_level != -1:
        return False

    if any(kw in pure_text for kw in _NON_MAIN_TITLE_KEYWORDS):
        return False

    return item.get("bold", False) and len(pure_text) <= 20 and "。" not in pure_text and "，" not in pure_text


def _is_sub_block_title(item: dict) -> bool:
    if item.get("type") != "paragraph":
        return False
    text = (item.get("text") or "").strip()
    if not text:
        return False
    if _is_main_title(item):
        return False

    pure_text = _strip_existing_prefix(text)
    heading_level = item.get("heading_level", -1)

    if heading_level in (1, 2, 3):
        return True
    if _is_obvious_sub_title_text(pure_text):
        return True
    return item.get("bold", False) and len(pure_text) <= 50 and all(p not in pure_text for p in ("。", "；", ";"))


def _is_new_sub_block_start(curr: dict, prev: dict) -> bool:
    if curr.get("type") == "paragraph":
        text = (curr.get("text") or "").strip()
        return bool(text) and (_is_forced_sub_block_title_text(text) or _is_sub_block_title(curr))
    return curr.get("type") == "table" and prev.get("type") == "table"


def _split_main_block_into_sub_blocks(main_items: list) -> list:
    if not main_items:
        return []
    main_title_norm = ""
    if main_items and main_items[0].get("type") == "paragraph":
        main_title_norm = normalize_subject_name((main_items[0].get("text") or "").strip())
    goodwill_main_norm = normalize_subject_name(_GOODWILL_TITLE)

    def _match_goodwill_subtitle(item: dict) -> str:
        if item.get("type") != "paragraph":
            return ""
        text = (item.get("text") or "").strip()
        if not text:
            return ""
        pure = _strip_existing_prefix(text)
        if _is_goodwill_subtable_title(pure):
            return pure
        return ""

    if len(main_items) == 1:
        section_title = _extract_sub_block_section_title(main_items)
        if not section_title and main_title_norm == goodwill_main_norm:
            section_title = _match_goodwill_subtitle(main_items[0])
        is_fixed_asset = is_fixed_asset_full_table_title(section_title)
        is_goodwill_subtable = (
            main_title_norm == goodwill_main_norm
            and _is_goodwill_subtable_title(section_title)
        )
        return [{
            "items": main_items,
            "section_title": section_title,
            "preserve_as_single_table": (is_fixed_asset or is_goodwill_subtable),
            "no_internal_gap": (is_fixed_asset or is_goodwill_subtable),
            "group_key": (
                f"{_FIXED_ASSET_FULL_TABLE_GROUP_PREFIX}_1"
                if is_fixed_asset else _goodwill_subtable_group_key(section_title)
            ) if (is_fixed_asset or is_goodwill_subtable) else "",
        }]

    tail = main_items[1:]
    starts = [0]
    for idx in range(1, len(tail)):
        curr = tail[idx]
        prev = tail[idx - 1]
        if (
            main_title_norm == goodwill_main_norm
            and _match_goodwill_subtitle(curr)
        ):
            starts.append(idx)
            continue
        if _is_new_sub_block_start(curr, prev):
            starts.append(idx)

    starts = sorted(set(starts))
    sub_blocks = []
    for i, start in enumerate(starts):
        end = starts[i + 1] if i + 1 < len(starts) else len(tail)
        items = tail[start:end]
        if i == 0:
            items = [main_items[0]] + items
        if items:
            sub_blocks.append({"items": items})

    sub_blocks = sub_blocks or [{"items": main_items}]

    fixed_asset_group_seq = 0
    active_fixed_asset_group_key = ""
    for sub_block in sub_blocks:
        items = sub_block.get("items", [])
        section_title = _extract_sub_block_section_title(items)
        if not section_title and main_title_norm == goodwill_main_norm:
            for it in items:
                section_title = _match_goodwill_subtitle(it)
                if section_title:
                    break
        starts_fixed_asset_group = is_fixed_asset_full_table_title(section_title)
        is_goodwill_subtable = (
            main_title_norm == goodwill_main_norm
            and _is_goodwill_subtable_title(section_title)
        )

        if starts_fixed_asset_group:
            fixed_asset_group_seq += 1
            active_fixed_asset_group_key = f"{_FIXED_ASSET_FULL_TABLE_GROUP_PREFIX}_{fixed_asset_group_seq}"
        elif active_fixed_asset_group_key and section_title:
            active_fixed_asset_group_key = ""

        if is_goodwill_subtable:
            sub_block["section_title"] = section_title
            sub_block["preserve_as_single_table"] = True
            sub_block["no_internal_gap"] = True
            sub_block["group_key"] = _goodwill_subtable_group_key(section_title)
            continue

        is_fixed_asset_group = bool(active_fixed_asset_group_key)
        sub_block["section_title"] = section_title or (
            _FIXED_ASSET_FULL_TABLE_TITLE if is_fixed_asset_group else ""
        )
        sub_block["preserve_as_single_table"] = is_fixed_asset_group
        sub_block["no_internal_gap"] = is_fixed_asset_group
        sub_block["group_key"] = active_fixed_asset_group_key if is_fixed_asset_group else ""

    return sub_blocks


def _group_content_into_blocks(content: list) -> list:
    if not content:
        return []

    main_indices = [i for i, item in enumerate(content) if _is_main_title(item)]
    if not main_indices:
        print("[警告] 未识别到任何主科目标题，将整章内容作为一个整体写入。")
        return [{
            "is_header_block": True,
            "items": content,
            "sub_blocks": [{
                "items": content,
                "section_title": "",
                "preserve_as_single_table": False,
                "no_internal_gap": False,
                "group_key": "",
            }],
        }]

    blocks = []
    first_main = main_indices[0]
    if first_main > 0:
        header_items = content[:first_main]
        blocks.append({
            "is_header_block": True,
            "items": header_items,
            "sub_blocks": [{
                "items": header_items,
                "section_title": "",
                "preserve_as_single_table": False,
                "no_internal_gap": False,
                "group_key": "",
            }],
        })

    for idx, start in enumerate(main_indices):
        end = main_indices[idx + 1] if idx + 1 < len(main_indices) else len(content)
        main_items = content[start:end]
        blocks.append(
            {
                "is_header_block": False,
                "items": main_items,
                "sub_blocks": _split_main_block_into_sub_blocks(main_items),
            }
        )

    print(f"[信息] 识别到 {len(main_indices)} 个主科目标题")
    return blocks


# ============================ 表格内部切分 ============================
def _normalize_row(row: list) -> list:
    return [re.sub(r"\s+", "", str(c or "")) for c in row]


def _row_signature(row: list) -> tuple:
    return tuple(_normalize_row(row))


def _is_blank_row(row: list) -> bool:
    return all(not c.strip() for c in _normalize_row(row))


def _is_section_split_row(row: list) -> bool:
    norm = _normalize_row(row)
    non_empty = [c for c in norm if c]
    if not non_empty:
        return False
    if len(non_empty) == 1 and non_empty[0] in _TABLE_SECTION_SPLIT_MARKERS:
        return True

    joined = "".join(non_empty)
    if joined in _TABLE_SECTION_SPLIT_MARKERS:
        return True

    if len(joined) <= 18:
        for marker in _TABLE_SECTION_SPLIT_MARKERS:
            if joined.startswith(marker):
                return True
    return False


def _is_probable_header_row(row: list) -> bool:
    norm = _normalize_row(row)
    non_empty = [c for c in norm if c]
    if len(non_empty) < 2:
        return False

    hit = 0
    for cell in non_empty:
        if any(hint in cell for hint in _TABLE_HEADER_HINTS):
            hit += 1
    if hit >= 2:
        return True

    short_text_cells = sum(1 for cell in non_empty if len(cell) <= 8)
    return short_text_cells >= max(2, len(non_empty) - 1)


def _table_split_indices(rows: list) -> list:
    if len(rows) <= 1:
        return [0]

    first_non_blank = next((i for i, row in enumerate(rows) if not _is_blank_row(row)), 0)
    base_header_sig = _row_signature(rows[first_non_blank])
    seen_header_sigs = {base_header_sig}
    starts = [0]

    for idx in range(1, len(rows)):
        row = rows[idx]
        if _is_blank_row(row):
            continue

        sig = _row_signature(row)
        repeated_base_header = sig == base_header_sig and len([c for c in _normalize_row(row) if c]) >= 2
        repeated_seen_header = _is_probable_header_row(row) and sig in seen_header_sigs
        section_break = _is_section_split_row(row)

        if idx not in starts and (repeated_base_header or repeated_seen_header or section_break):
            starts.append(idx)

        if _is_probable_header_row(row):
            seen_header_sigs.add(sig)

    return sorted(set(starts))


def _slice_table_item(table_item: dict, start_row: int, end_row: int) -> dict:
    rows = table_item.get("rows", [])[start_row:end_row]
    merges = []
    for r1, c1, r2, c2 in table_item.get("merges", []):
        if start_row <= r1 and r2 < end_row:
            merges.append((r1 - start_row, c1, r2 - start_row, c2))

    col_count = table_item.get("col_count", 0)
    if not col_count and rows:
        col_count = max(len(r) for r in rows)

    return {
        "type": "table",
        "rows": rows,
        "merges": merges,
        "row_count": len(rows),
        "col_count": col_count,
        "report_mode": table_item.get("report_mode", ""),
    }


def split_table_into_subtables(table_item: dict, preserve_as_single_table: bool = False) -> list:
    """
    将一张 Word 表格按“视觉子表”切分为多个独立表：
    1) 重复表头行
    2) 明显分段行（年初/年末、本年/上年等）
    3) 列标题再次出现（标题形态重复）
    """
    if preserve_as_single_table:
        return [table_item]

    rows = table_item.get("rows", [])
    if len(rows) <= 1:
        return [table_item]

    starts = _table_split_indices(rows)
    if len(starts) <= 1:
        return [table_item]

    subtables = []
    for idx, start in enumerate(starts):
        end = starts[idx + 1] if idx + 1 < len(starts) else len(rows)
        if start < end:
            subtables.append(_slice_table_item(table_item, start, end))

    return subtables or [table_item]


def _expand_items_by_table_splits(items: list, preserve_as_single_table: bool = False) -> list:
    """将同一块中的“单表多子表”拆成多个独立块。"""
    if preserve_as_single_table:
        merged_items = []
        for item in items:
            if item.get("type") == "paragraph" and not (item.get("text") or "").strip():
                continue
            merged_items.append(item)
        return [merged_items] if merged_items else []

    independent_chunks = []
    chunk = []

    for item in items:
        if item.get("type") != "table":
            if item.get("type") == "paragraph" and not (item.get("text") or "").strip():
                continue
            chunk.append(item)
            continue

        subtables = split_table_into_subtables(item, preserve_as_single_table=preserve_as_single_table)
        if len(subtables) == 1:
            chunk.append(subtables[0])
            continue

        chunk.append(subtables[0])
        independent_chunks.append(chunk)
        chunk = []

        for sub in subtables[1:-1]:
            independent_chunks.append([sub])
        chunk = [subtables[-1]]

    if chunk:
        independent_chunks.append(chunk)

    if not independent_chunks and items:
        return [items]
    return independent_chunks


def build_independent_blocks(content: list) -> tuple[list, int, int]:
    def _chunk_report_mode(items: list, fallback_mode: str = "") -> str:
        for it in items:
            mode = _normalize_report_mode((it or {}).get("report_mode", ""))
            if mode in {"single", "consolidated"}:
                return mode
        return _normalize_report_mode(fallback_mode or REPORT_MODE)

    blocks = _group_content_into_blocks(content)
    independent_blocks = []
    main_seq = 0
    total_sub_blocks = 0
    prev_main_title_norm = ""

    for block in blocks:
        if block["is_header_block"]:
            for chunk in _expand_items_by_table_splits(block.get("items", [])):
                if chunk:
                    independent_blocks.append({
                        "items": chunk,
                        "main_seq": None,
                        "main_title_norm": "",
                        "section_title": "",
                        "preserve_as_single_table": False,
                        "no_internal_gap": False,
                        "group_key": "",
                        "no_gap_before": False,
                        "suppress_main_number": False,
                        "report_mode": _chunk_report_mode(chunk),
                    })
            continue

        first_para = next(
            (
                it for it in block.get("items", [])
                if it.get("type") == "paragraph" and (it.get("text") or "").strip()
            ),
            None,
        )
        if bool((first_para or {}).get("reset_main_seq", False)):
            main_seq = 0
            prev_main_title_norm = ""
        first_title_norm = _normalize_special_title((first_para or {}).get("text", ""))
        inherit_parent_seq = (
            first_title_norm == _SPECIAL_NO_NUMBER_TITLE
            and prev_main_title_norm == _SPECIAL_PARENT_TITLE
        )
        if not inherit_parent_seq:
            main_seq += 1
            prev_main_title_norm = first_title_norm
        current_main_title_norm = prev_main_title_norm
        current_block_mode = _chunk_report_mode(block.get("items", []))

        sub_blocks = block.get("sub_blocks") or [{
            "items": block.get("items", []),
            "section_title": "",
            "preserve_as_single_table": False,
            "no_internal_gap": False,
            "group_key": "",
        }]
        total_sub_blocks += len(sub_blocks)
        for sub_block in sub_blocks:
            section_title = sub_block.get("section_title", "")
            preserve_as_single_table = bool(sub_block.get("preserve_as_single_table", False))
            no_internal_gap = bool(sub_block.get("no_internal_gap", False))
            group_key = sub_block.get("group_key", "")
            if group_key:
                group_key = f"main_{main_seq}:{group_key}"
            chunks = _expand_items_by_table_splits(
                sub_block.get("items", []),
                preserve_as_single_table=preserve_as_single_table,
            )
            for chunk_idx, chunk in enumerate(chunks):
                if chunk:
                    # 仅针对“其他应收款项坏账准备计提情况”内部被切分出来的后续片段取消间隔；
                    # 首段（含标题）仍保留原有块间 3 行空白。
                    special_no_gap_before = (
                        _normalize_special_title(section_title) == _SPECIAL_NO_GAP_TITLE
                        and chunk_idx > 0
                    )
                    independent_blocks.append({
                        "items": chunk,
                        "main_seq": main_seq,
                        "main_title_norm": current_main_title_norm,
                        "section_title": section_title,
                        "preserve_as_single_table": preserve_as_single_table,
                        "no_internal_gap": no_internal_gap,
                        "group_key": group_key,
                        "no_gap_before": special_no_gap_before,
                        "suppress_main_number": inherit_parent_seq,
                        "report_mode": _chunk_report_mode(chunk, current_block_mode),
                    })

    return independent_blocks, main_seq, total_sub_blocks


# ============================ 数据准备（内存中组装待写入数据） ============================
@dataclass
class CellData:
    """单个单元格的数据与样式描述（不依赖 openpyxl 对象）。"""
    row: int
    col: int
    value: object = None
    font_name: str = "等线"
    font_size: int = 10
    font_bold: bool = False
    font_italic: bool = False
    fill_color: str = ""          # 例如 "RRGGBB"，空串=无填充
    h_align: str = ""             # left / center / right / ""
    v_align: str = "top"
    wrap_text: bool = True
    indent: int = 0
    border: bool = False          # True = 四边细线


@dataclass
class MergeRange:
    r1: int; c1: int; r2: int; c2: int


@dataclass
class TableRegion:
    """记录一张表在 sheet 中的布局位置。"""
    start_row: int
    end_row: int      # inclusive —— 表格最后一行的行号
    start_col: int
    end_col: int      # inclusive
    block_idx: int    # 属于第几个独立块
    section_title: str = ""
    preserve_as_single_table: bool = False
    no_internal_gap: bool = False
    group_key: str = ""
    main_title_norm: str = ""
    report_mode: str = ""


@dataclass
class SheetPayload:
    """一整个待写入 sheet 的数据包。"""
    sheet_name: str
    cells: list            # list[CellData]
    merges: list           # list[MergeRange]
    col_widths: dict       # {col_index: width}
    table_regions: list = None  # list[TableRegion]
    freeze_row: int = 0
    freeze_col: int = 0
    stats: dict = None     # 统计信息，用于日志


def _build_sheet_payload(content: list, existing_sheet_names: set) -> SheetPayload:
    """
    将提取到的 content 组装为 SheetPayload（纯数据，不涉及任何 Excel 库）。
    """
    # ---- 确定 sheet 名称 ----
    sheet_name = SHEET_BASE_NAME
    if sheet_name in existing_sheet_names:
        idx = 1
        while f"{sheet_name}_{idx}" in existing_sheet_names:
            idx += 1
        sheet_name = f"{sheet_name}_{idx}"

    cells: list[CellData] = []
    merges: list[MergeRange] = []
    table_regions: list[TableRegion] = []
    col_max_widths: dict[int, float] = {}

    def _update_col_width(col_idx, text):
        if text is None or text == "":
            return
        w = sum(2.2 if ord(ch) > 127 else 1.1 for ch in str(text))
        w = min(w, 55)
        col_max_widths[col_idx] = max(col_max_widths.get(col_idx, 0), w)

    def _parse_number(cell_value):
        if cell_value in (None, ""):
            return None
        cleaned = str(cell_value).replace(",", "").replace("，", "").strip()
        if not _NUMBER_RE.fullmatch(cleaned):
            return None
        try:
            num = float(cleaned)
        except (ValueError, OverflowError):
            return None
        return int(num) if num == int(num) else num

    # ---- 空内容处理 ----
    if not content:
        cells.append(CellData(
            row=START_ROW, col=START_COL,
            value="【未找到章节：财务报表重要项目的说明】",
            font_name="微软雅黑", font_size=14, font_bold=True,
        ))
        return SheetPayload(
            sheet_name=sheet_name, cells=cells, merges=merges,
            col_widths={c: max(v + 2, 8) for c, v in col_max_widths.items()},
            freeze_row=0, freeze_col=0,
            stats={"total_rows": 0, "para_count": 0, "table_count": 0,
                   "main_seq_count": 0, "total_sub_blocks": 0},
        )

    # ---- 字体/样式映射表 ----
    _HEADING_FONT = {
        0: ("微软雅黑", 14, True, False),
        1: ("微软雅黑", 12, True, False),
        2: ("微软雅黑", 11, True, False),
        3: ("微软雅黑", 11, True, True),
    }

    def _para_font(heading_level, is_bold, number_main_seq):
        if number_main_seq:
            return ("微软雅黑", 13, True, False)
        if heading_level in _HEADING_FONT:
            return _HEADING_FONT[heading_level]
        return ("等线", 10, True, False) if is_bold else ("等线", 10, False, False)

    current_row = START_ROW
    max_col_used = START_COL

    def _add_paragraph(item, number_main_seq=None):
        nonlocal current_row, max_col_used
        text = (item.get("text") or "").strip()
        if not text:
            return
        heading_level = item.get("heading_level", -1)
        is_bold = item.get("bold", False)
        alignment = item.get("alignment", None)
        if number_main_seq:
            text = f"{_int_to_chinese_num(number_main_seq)}、{_strip_existing_prefix(text)}"
        fn, fs, fb, fi = _para_font(heading_level, is_bold, number_main_seq)
        h_align = ""
        indent = 0
        if alignment == "center":
            h_align = "center"
        elif alignment == "right":
            h_align = "right"
        elif not number_main_seq and heading_level in (2, 3):
            indent = 2 if heading_level == 2 else 4
        cells.append(CellData(
            row=current_row, col=START_COL, value=text,
            font_name=fn, font_size=fs, font_bold=fb, font_italic=fi,
            h_align=h_align, indent=indent,
        ))
        _update_col_width(START_COL, text)
        max_col_used = max(max_col_used, START_COL)
        current_row += 1

    def _add_table(
        item,
        block_idx=0,
        section_title="",
        preserve_as_single_table=False,
        no_internal_gap=False,
        group_key="",
        main_title_norm="",
        report_mode="",
    ):
        nonlocal current_row, max_col_used
        rows_data = item.get("rows", [])
        if not rows_data:
            return
        merge_list = item.get("merges", [])
        col_count = item.get("col_count", 0)
        table_start_row = current_row
        table_start_col = START_COL
        table_end_col = table_start_col + (col_count - 1) if col_count else table_start_col
        if col_count:
            max_col_used = max(max_col_used, table_end_col)
        for row_idx, row_data in enumerate(rows_data):
            is_header = (row_idx == 0)
            is_summary = _is_summary_or_label_row(row_data)
            for col_idx, cell_value in enumerate(row_data):
                col = table_start_col + col_idx
                val = cell_value
                h_align = ""
                if is_header:
                    fn, fs, fb = "等线", 10, True
                    fill = ""
                    h_align = "center"
                elif is_summary:
                    fn, fs, fb = "等线", 10, True
                    fill = ""
                else:
                    fn, fs, fb = "等线", 10, False
                    fill = ""
                if not is_header:
                    parsed = _parse_number(cell_value)
                    if parsed is not None:
                        val = parsed
                        h_align = "right"
                cells.append(CellData(
                    row=current_row, col=col, value=val,
                    font_name=fn, font_size=fs, font_bold=fb,
                    fill_color=fill, h_align=h_align, border=True,
                ))
                _update_col_width(col, cell_value)
            current_row += 1
        # 记录表格区域元数据
        tr = TableRegion(
            start_row=table_start_row,
            end_row=current_row - 1,
            start_col=table_start_col,
            end_col=table_end_col,
            block_idx=block_idx,
            section_title=section_title,
            preserve_as_single_table=preserve_as_single_table,
            no_internal_gap=no_internal_gap,
            group_key=group_key,
            main_title_norm=normalize_subject_name(main_title_norm or ""),
            report_mode=_normalize_report_mode(report_mode or ""),
        )
        table_regions.append(tr)
        for r1, c1, r2, c2 in merge_list:
            ar1 = table_start_row + r1
            ar2 = table_start_row + r2
            ac1 = table_start_col + c1
            ac2 = table_start_col + c2
            if ar1 == ar2 and ac1 == ac2:
                continue
            merges.append(MergeRange(ar1, ac1, ar2, ac2))

    independent_blocks, main_seq_count, total_sub_blocks = build_independent_blocks(content)
    for idx, block in enumerate(independent_blocks):
        main_seq = block.get("main_seq")
        section_title = block.get("section_title", "")
        preserve_as_single_table = bool(block.get("preserve_as_single_table", False))
        no_internal_gap = bool(block.get("no_internal_gap", False))
        group_key = block.get("group_key", "")
        main_title_written = False
        block_items = block.get("items", [])
        for item_idx, item in enumerate(block_items):
            if item.get("type") == "paragraph":
                normalized_title = _normalize_special_title(item.get("text", ""))
                if normalized_title == _SPECIAL_FINANCE_TITLE:
                    prev_non_blank = None
                    for j in range(item_idx - 1, -1, -1):
                        pit = block_items[j]
                        if pit.get("type") == "paragraph" and not (pit.get("text") or "").strip():
                            continue
                        prev_non_blank = pit
                        break
                    next_non_blank = None
                    for j in range(item_idx + 1, len(block_items)):
                        nit = block_items[j]
                        if nit.get("type") == "paragraph" and not (nit.get("text") or "").strip():
                            continue
                        next_non_blank = nit
                        break
                    if (
                        prev_non_blank is not None
                        and next_non_blank is not None
                        and prev_non_blank.get("type") == "table"
                        and next_non_blank.get("type") == "table"
                    ):
                        current_row += BLOCK_GAP_ROWS

                should_number = (
                    bool(main_seq)
                    and (not main_title_written)
                    and _is_main_title(item)
                    and not bool(block.get("suppress_main_number", False))
                    and normalized_title != _SPECIAL_NO_NUMBER_TITLE
                )
                _add_paragraph(item, number_main_seq=main_seq if should_number else None)
                if should_number:
                    main_title_written = True
            elif item.get("type") == "table":
                _add_table(
                    item,
                    block_idx=idx,
                    section_title=section_title,
                    preserve_as_single_table=preserve_as_single_table,
                    no_internal_gap=no_internal_gap,
                    group_key=group_key,
                    main_title_norm=block.get("main_title_norm", ""),
                    report_mode=block.get("report_mode", ""),
                )
        if idx < len(independent_blocks) - 1:
            next_block = independent_blocks[idx + 1]
            same_no_gap_group = bool(group_key) and (
                group_key == next_block.get("group_key", "")
                and no_internal_gap
                and bool(next_block.get("no_internal_gap", False))
            )
            if (
                not same_no_gap_group
                and not bool(next_block.get("no_gap_before", False))
            ):
                current_row += BLOCK_GAP_ROWS

    col_widths_final = {}
    for c in range(START_COL, max_col_used + 1):
        w = col_max_widths.get(c, 10)
        col_widths_final[c] = max(w + 2, 8)

    para_count = sum(1 for it in content if it.get("type") == "paragraph")
    table_count = sum(1 for it in content if it.get("type") == "table")
    return SheetPayload(
        sheet_name=sheet_name, cells=cells, merges=merges,
        col_widths=col_widths_final,
        table_regions=table_regions,
        freeze_row=0, freeze_col=0,
        stats={"total_rows": max(current_row - START_ROW, 0),
               "para_count": para_count, "table_count": table_count,
               "main_seq_count": main_seq_count, "total_sub_blocks": total_sub_blocks},
    )


# ============================ 最终间距校验（兜底） ============================
def _enforce_min_gap_between_tables(payload: SheetPayload, min_gap_rows: int = 3):
    """
    在 SheetPayload 生成后、写入 Excel 前，检查所有相邻表格区域之间的间距。
    如果两张表之间空白行不足 min_gap_rows，则将后一张表及其之后的所有内容
    （cells / merges / table_regions）整体下移，直到满足间距要求。
    """
    regions = payload.table_regions
    if not regions or len(regions) < 2:
        return

    # 按 start_row 排序
    regions.sort(key=lambda r: r.start_row)

    total_shift = 0  # 累计下移量
    shifts_applied = 0

    for i in range(1, len(regions)):
        prev_region = regions[i - 1]
        curr_region = regions[i]
        if _normalize_special_title(curr_region.section_title or "") == _SPECIAL_NO_GAP_TITLE:
            continue
        same_no_gap_group = bool(prev_region.group_key) and (
            prev_region.group_key == curr_region.group_key
            and prev_region.no_internal_gap
            and curr_region.no_internal_gap
        )
        if same_no_gap_group:
            continue

        prev_end = regions[i - 1].end_row
        curr_start = regions[i].start_row
        gap = curr_start - prev_end - 1  # 两表之间的空白行数

        if gap < min_gap_rows:
            delta = min_gap_rows - gap
            total_shift += delta
            shifts_applied += 1

            # 将第 i 张表及其之后的所有 table_region 下移 delta
            threshold_row = regions[i].start_row
            for j in range(i, len(regions)):
                regions[j].start_row += delta
                regions[j].end_row += delta

            # cells: 行号 >= threshold_row 的全部下移 delta
            for cd in payload.cells:
                if cd.row >= threshold_row:
                    cd.row += delta

            # merges: 涉及到的行号 >= threshold_row 的全部下移 delta
            for m in payload.merges:
                if m.r1 >= threshold_row:
                    m.r1 += delta
                if m.r2 >= threshold_row:
                    m.r2 += delta

    if shifts_applied > 0:
        print(f"[信息] 最终间距校验：修正了 {shifts_applied} 处表间距不足，"
              f"累计下移 {total_shift} 行")
        # 更新统计中的 total_rows
        if payload.stats:
            max_row = max((cd.row for cd in payload.cells), default=START_ROW)
            payload.stats["total_rows"] = max(max_row - START_ROW + 1, 0)


# ============================ Excel COM 写入引擎（批量优化版 · 防御式） ============================
_COLOR_CACHE: dict[str, int] = {}

# ---- Excel 计算模式常量（优先用 constants，回退到魔法数字） ----
_XL_CALC_MANUAL = -4135
_XL_CALC_AUTOMATIC = -4105
try:
    from win32com.client import constants as _xl_constants
    _XL_CALC_MANUAL = getattr(_xl_constants, "xlCalculationManual", -4135)
    _XL_CALC_AUTOMATIC = getattr(_xl_constants, "xlCalculationAutomatic", -4105)
except Exception:
    pass


def _rgb_int(hex_color: str) -> int:
    """将 'RRGGBB' 转为 Excel COM 使用的 BGR 整数（带缓存）。"""
    cached = _COLOR_CACHE.get(hex_color)
    if cached is not None:
        return cached
    r = int(hex_color[0:2], 16)
    g = int(hex_color[2:4], 16)
    b = int(hex_color[4:6], 16)
    val = r + (g << 8) + (b << 16)
    _COLOR_CACHE[hex_color] = val
    return val


def _safe_set_calculation(app, mode_value, mode_name: str = "") -> bool:
    """
    安全设置 Excel Application.Calculation 属性。
    设置成功返回 True 并打印信息；失败返回 False 并打印警告，绝不抛异常。
    """
    label = mode_name or str(mode_value)
    try:
        app.Calculation = mode_value
        print(f"[信息] 已切换 Excel 计算模式为{label}")
        return True
    except Exception as exc:
        print(f"[警告] 无法设置 Excel 计算模式为{label}，已跳过: {exc}")
        return False


def _safe_calculate(app, wb) -> bool:
    """
    安全触发 Excel 公式重新计算。
    优先 CalculateFull → Calculate → wb.Save（至少保存数据）。
    所有失败只警告，绝不 raise。
    """
    # 尝试 CalculateFull
    try:
        app.CalculateFull()
        print("[信息] 已触发 Excel 公式完整计算")
        return True
    except Exception as exc:
        print(f"[警告] CalculateFull 失败: {exc}")

    # 回退：尝试 Calculate
    try:
        app.Calculate()
        print("[信息] 已触发 Excel Calculate 回退计算")
        return True
    except Exception as exc2:
        print(f"[警告] Calculate 也失败: {exc2}")

    # 最终回退：确保至少保存了
    print("[警告] 无法触发公式计算，数据已写入但公式结果可能未刷新")
    return False


def _safe_set_app_property(app, prop_name: str, value):
    """安全设置 Application 的任意属性，失败只警告。"""
    try:
        setattr(app, prop_name, value)
    except Exception:
        pass


def _write_via_com(output_path: str, payload: SheetPayload, existing_sheet_names: set = None, report_mode: str = ""):
    """
    使用 Excel COM (win32com) 向已存在的 output_path 文件中添加新 sheet 并写入数据。
    ★ 不会碰原有 sheet 的任何内容 ★
    性能优化：批量写入值、按区域设置样式、手动计算模式（安全降级）。
    返回从 COM 读取的 sheet 名称集合（供调用方使用）。
    """
    import pythoncom
    import win32com.client

    abs_path = os.path.abspath(output_path)
    pythoncom.CoInitialize()
    app = None
    wb = None
    com_sheet_names = set()
    try:
        # 使用 DispatchEx 创建隔离的 Excel 实例，避免复用已有实例的脏状态
        app = win32com.client.DispatchEx("Excel.Application")
        _safe_set_app_property(app, "Visible", False)
        _safe_set_app_property(app, "DisplayAlerts", False)
        _safe_set_app_property(app, "ScreenUpdating", False)
        _safe_set_app_property(app, "EnableEvents", False)

        # 先打开工作簿，再尝试切换计算模式（更稳定）
        wb = app.Workbooks.Open(abs_path)

        # 打开后再安全切换为手动计算
        _safe_set_calculation(app, _XL_CALC_MANUAL, "手动")

        # ---- 读取现有 sheet 名称（取代 openpyxl） ----
        for i in range(1, wb.Sheets.Count + 1):
            com_sheet_names.add(wb.Sheets(i).Name)

        # ---- 新增 sheet（放在最后） ----
        ws = wb.Sheets.Add(After=wb.Sheets(wb.Sheets.Count))
        ws.Name = payload.sheet_name
        print(f"[信息] (COM) 在输出文件中创建新 sheet: {payload.sheet_name}")

        # ============ 批量写入值 ============
        # 将 cells 按行组织，找出连续矩形区域，用 Range.Value = 2D 数组批量写入
        if payload.cells:
            # 构建 {row: {col: value}} 映射
            row_col_val: dict[int, dict[int, object]] = {}
            for cd in payload.cells:
                row_col_val.setdefault(cd.row, {})[cd.col] = cd.value

            # 找到整体边界
            all_rows = sorted(row_col_val.keys())
            min_row, max_row = all_rows[0], all_rows[-1]
            all_cols_set = set()
            for cols_dict in row_col_val.values():
                all_cols_set.update(cols_dict.keys())
            min_col = min(all_cols_set)
            max_col = max(all_cols_set)

            num_rows = max_row - min_row + 1
            num_cols = max_col - min_col + 1

            # 组装二维数组（tuple of tuples，COM 要求）
            grid = []
            for r in range(min_row, max_row + 1):
                row_data = []
                cols_dict = row_col_val.get(r, {})
                for c in range(min_col, max_col + 1):
                    row_data.append(cols_dict.get(c))
                grid.append(tuple(row_data))

            # 一次写入全部值
            rng = ws.Range(
                ws.Cells(min_row, min_col),
                ws.Cells(max_row, max_col),
            )
            try:
                # 先锁定为通用格式，避免 Excel 将数字自动按日期样式显示
                rng.NumberFormat = "General"
            except Exception:
                pass
            rng.Value = tuple(grid)
            print(f"[信息] (COM) 批量写入 {num_rows}×{num_cols} 值矩阵")

        # ============ 按区域设置样式 ============
        # 先对整个写入区域设置默认样式（减少逐单元格操作）
        if payload.cells:
            full_rng = ws.Range(ws.Cells(min_row, min_col), ws.Cells(max_row, max_col))
            full_rng.Font.Name = "等线"
            full_rng.Font.Size = 10
            full_rng.VerticalAlignment = -4160    # xlTop
            full_rng.WrapText = True

        # 按样式分组，对相同样式的单元格批量设置
        # 分为：表头区域、汇总行区域、段落区域（各标题级别）、普通数据区域
        if payload.table_regions:
            for tr in payload.table_regions:
                # 表头行（第一行）
                header_rng = ws.Range(
                    ws.Cells(tr.start_row, tr.start_col),
                    ws.Cells(tr.start_row, tr.end_col),
                )
                header_rng.Font.Bold = True
                header_rng.HorizontalAlignment = -4108  # xlCenter

                # 整个表区域加边框（按区域一次设置，远快于逐格）
                table_rng = ws.Range(
                    ws.Cells(tr.start_row, tr.start_col),
                    ws.Cells(tr.end_row, tr.end_col),
                )
                for edge in range(7, 13):  # xlEdgeLeft(7)..xlInsideVertical(12)
                    try:
                        bdr = table_rng.Borders(edge)
                        bdr.LineStyle = 1    # xlContinuous
                        bdr.Weight = 2       # xlThin
                    except Exception:
                        pass

        # 对汇总行设置样式（需逐行检测，但按行设置而非逐格）
        if payload.table_regions:
            for tr in payload.table_regions:
                for r in range(tr.start_row + 1, tr.end_row + 1):
                    cols_dict = row_col_val.get(r, {})
                    row_vals = [cols_dict.get(c, "") for c in range(tr.start_col, tr.end_col + 1)]
                    if _is_summary_or_label_row(row_vals):
                        summary_rng = ws.Range(
                            ws.Cells(r, tr.start_col),
                            ws.Cells(r, tr.end_col),
                        )
                        summary_rng.Font.Bold = True

        # 对数值单元格设置右对齐（按单元格，但只处理有数值的格子）
        for cd in payload.cells:
            if cd.h_align == "right":
                cell = ws.Cells(cd.row, cd.col)
                cell.HorizontalAlignment = -4152  # xlRight
                if isinstance(cd.value, (int, float)) and not isinstance(cd.value, bool):
                    # 普通数据单元格统一保持数值格式，防止显示为日期/年份
                    cell.NumberFormat = "0.############"

        # 对段落标题设置特殊字体（这些数量远少于表格单元格）
        for cd in payload.cells:
            if not cd.border:  # 段落单元格没有 border
                needs_special = (
                    cd.font_name != "等线" or cd.font_size != 10 or
                    cd.font_bold or cd.font_italic or cd.indent > 0
                )
                if needs_special:
                    cell = ws.Cells(cd.row, cd.col)
                    if cd.font_name != "等线":
                        cell.Font.Name = cd.font_name
                    if cd.font_size != 10:
                        cell.Font.Size = cd.font_size
                    if cd.font_bold:
                        cell.Font.Bold = True
                    if cd.font_italic:
                        cell.Font.Italic = True
                    if cd.h_align == "center":
                        cell.HorizontalAlignment = -4108
                    if cd.indent:
                        cell.IndentLevel = cd.indent

        # ---- 合并单元格 ----
        for m in payload.merges:
            try:
                ws.Range(
                    ws.Cells(m.r1, m.c1),
                    ws.Cells(m.r2, m.c2),
                ).MergeCells = True
            except Exception:
                pass

        # ---- 列宽 ----
        for col_idx, width in payload.col_widths.items():
            ws.Columns(col_idx).ColumnWidth = width

        # ---- 复核记录x 与四张主表勾稽（仅相等时写“表格外复核公式”）----
        formula_stage_has_com_error = False
        try:
            table_blocks = extract_review_table_blocks(ws, payload.table_regions or [])
            review_targets = extract_review_check_targets(ws, table_blocks)
            default_mode = _normalize_report_mode(report_mode or REPORT_MODE)
            statement_data_cache = {}
            retained_title_norm = normalize_subject_name(_RETAINED_EARNINGS_TITLE)
            cashflow_title_norm = normalize_subject_name(_CASHFLOW_STATEMENT_TITLE)

            retained_targets = []
            cashflow_targets = []
            normal_targets = []
            for target in review_targets:
                title_norm = target.get("table_title_norm", "")
                parent_norm = normalize_subject_name(target.get("table_block", {}).get("main_title_norm", ""))
                if retained_title_norm in title_norm or retained_title_norm in parent_norm:
                    retained_targets.append(target)
                if cashflow_title_norm in title_norm or cashflow_title_norm in parent_norm:
                    cashflow_targets.append(target)
                normal_targets.append(target)

            def _get_statement_data_by_mode(mode: str):
                m = _normalize_report_mode(mode or default_mode)
                if m not in statement_data_cache:
                    statement_data_cache[m] = collect_statement_subjects(wb, report_mode=m)
                return statement_data_cache[m]

            retained_written = 0
            retained_results_count = 0
            if retained_targets:
                retained_results = build_retained_earnings_special_results(
                    retained_targets,
                    wb,
                    default_mode=default_mode,
                )
                retained_results_count = len(retained_results)
                retained_error_state = {}
                retained_written = write_retained_earnings_results_on_right(
                    ws,
                    retained_results,
                    error_state=retained_error_state,
                )
                if retained_error_state.get("had_com_error", False):
                    formula_stage_has_com_error = True
                retained_failed_items = int(retained_error_state.get("failed_items", 0))
                if retained_failed_items > 0:
                    print(f"[警告] 未分配利润复核写入失败 {retained_failed_items} 条，已跳过失败项")

            cashflow_written = 0
            cashflow_results_count = 0
            if cashflow_targets:
                cashflow_results = []
                cashflow_targets_by_mode = {}
                for target in cashflow_targets:
                    t_mode = _normalize_report_mode(
                        target.get("table_block", {}).get("report_mode", "") or default_mode
                    )
                    cashflow_targets_by_mode.setdefault(t_mode, []).append(target)
                for t_mode, mode_targets in cashflow_targets_by_mode.items():
                    mode_statement_data = _get_statement_data_by_mode(t_mode)
                    cashflow_results.extend(
                        build_cashflow_profit_special_results(mode_targets, mode_statement_data)
                    )
                cashflow_results_count = len(cashflow_results)
                cashflow_error_state = {}
                cashflow_written = write_cashflow_profit_results_on_right(
                    ws,
                    cashflow_results,
                    error_state=cashflow_error_state,
                )
                if cashflow_error_state.get("had_com_error", False):
                    formula_stage_has_com_error = True
                cashflow_failed_items = int(cashflow_error_state.get("failed_items", 0))
                if cashflow_failed_items > 0:
                    print(f"[警告] 现金流量表专项结果写入失败 {cashflow_failed_items} 条，已跳过失败项")

            internal_results = build_internal_arithmetic_check_results(table_blocks)
            internal_results_count = len(internal_results)

            targets_by_mode = {}
            for target in normal_targets:
                t_mode = _normalize_report_mode(
                    target.get("table_block", {}).get("report_mode", "") or default_mode
                )
                targets_by_mode.setdefault(t_mode, []).append(target)

            match_results = []
            for t_mode, mode_targets in targets_by_mode.items():
                mode_statement_data = _get_statement_data_by_mode(t_mode)
                match_results.extend(
                    match_review_targets_with_statements(mode_targets, mode_statement_data)
                )
            # 现金流量表右侧专项结果改为主流程直接构建并写入，这里显式剔除 facade 补丁返回的 right_result。
            match_results = [
                x for x in match_results
                if str(x.get("result_mode", "") or "") != "right_result"
            ]
            all_outside_results = match_results + internal_results
            formula_error_state = {}
            formula_written = write_zero_check_results_outside_table(
                ws,
                all_outside_results,
                error_state=formula_error_state,
            )
            formula_stage_has_com_error = (
                formula_stage_has_com_error or bool(formula_error_state.get("had_com_error", False))
            )
            failed_formula_items = int(formula_error_state.get("failed_items", 0))
            total_formula_written = retained_written + cashflow_written + formula_written
            total_match_count = (
                retained_results_count
                + cashflow_results_count
                + len(match_results)
                + internal_results_count
            )
            print(
                f"[信息] 勾稽完成：识别表块 {len(table_blocks)} 个，"
                f"复核目标 {len(review_targets)} 个，匹配成功 {total_match_count} 个，"
                f"写入公式 {total_formula_written} 个（表格外）"
            )
            if failed_formula_items > 0:
                print(f"[警告] 勾稽阶段有 {failed_formula_items} 条公式写入失败，已跳过失败项")
        except Exception as exc:
            formula_stage_has_com_error = True
            print(f"[警告] 勾稽公式写入失败，已跳过：{exc}")

        # ---- 安全恢复自动计算并触发一次完整计算（仅在勾稽阶段未出现 COM/OLE 异常时）----
        if not formula_stage_has_com_error:
            _safe_set_calculation(app, _XL_CALC_AUTOMATIC, "自动")
            _safe_calculate(app, wb)
        else:
            print("[警告] 勾稽阶段出现 COM/OLE 异常，跳过公式完整计算，直接保存并关闭。")

        try:
            wb.Save()
        except Exception as exc:
            print(f"[警告] 保存工作簿失败：{exc}")
        try:
            wb.Close()
            wb = None
        except Exception as exc:
            print(f"[警告] 关闭工作簿失败：{exc}")
        print("[信息] (COM) 输出文件保存完成")

    except Exception as exc:
        print(f"[错误] (COM) 写入失败: {exc}")
        raise
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            _safe_set_app_property(app, "EnableEvents", True)
            _safe_set_app_property(app, "DisplayAlerts", True)
            _safe_set_app_property(app, "ScreenUpdating", True)
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return com_sheet_names


# ============================ 高层写入入口（替代旧 write_content_to_excel） ============================
def _create_backup(source_path: str) -> str:
    """为原始 Excel 创建带时间戳的备份文件，返回备份路径。"""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = Path(source_path).stem
    ext = Path(source_path).suffix
    backup_path = os.path.join(os.path.dirname(source_path), f"{stem}_backup_{ts}{ext}")
    shutil.copy2(source_path, backup_path)
    print(f"[信息] 已创建原始文件备份: {backup_path}")
    return backup_path


def _get_existing_sheet_names_via_com(excel_path: str) -> set:
    """用 Excel COM 快速获取 sheet 名称列表（替代 openpyxl，减少一次文件 I/O）。"""
    import pythoncom
    import win32com.client

    abs_path = os.path.abspath(excel_path)
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx("Excel.Application")
        _safe_set_app_property(app, "Visible", False)
        _safe_set_app_property(app, "DisplayAlerts", False)
        _safe_set_app_property(app, "ScreenUpdating", False)
        wb = app.Workbooks.Open(abs_path)
        names = set()
        for i in range(1, wb.Sheets.Count + 1):
            names.add(wb.Sheets(i).Name)
        wb.Close(SaveChanges=False)
        return names
    except Exception as exc:
        print(f"[警告] COM 读取 sheet 名称失败: {exc}，尝试 openpyxl 回退")
        try:
            from openpyxl import load_workbook
            wb2 = load_workbook(excel_path, read_only=True, data_only=True)
            names = set(wb2.sheetnames)
            wb2.close()
            return names
        except Exception:
            return set()
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def write_content_to_excel(excel_path: str, content: list, output_path: str, report_mode: str = ""):
    """
    安全写入流程：
    1) 用 shutil.copy2 将原始 Excel 复制为输出文件
    2) 在内存中组装待写入数据（SheetPayload）
    3) 执行最终间距校验（_enforce_min_gap_between_tables）
    4) 用 Excel COM 打开输出文件，仅新增 sheet 写入数据
    5) 原有 sheet 完全不做任何操作
    """
    # ---- Step 1: 复制原始文件到输出路径 ----
    abs_src = os.path.abspath(excel_path)
    abs_out = os.path.abspath(output_path)

    # 创建备份
    _create_backup(abs_src)

    # 如果输出文件已存在，先删除旧的输出文件
    if os.path.exists(abs_out):
        try:
            os.remove(abs_out)
            print(f"[信息] 已删除旧输出文件: {abs_out}")
        except Exception as exc:
            print(f"[警告] 删除旧输出文件失败 ({exc})，将尝试覆盖")

    # 复制原始 Excel → 输出文件（保留全部元数据）
    shutil.copy2(abs_src, abs_out)
    print(f"[信息] 已复制原始 Excel 到输出文件: {abs_out}")

    # ---- Step 2: 获取已有 sheet 名称（用 COM 替代 openpyxl） ----
    existing_names = _get_existing_sheet_names_via_com(abs_out)

    # ---- Step 3: 组装 payload ----
    payload = _build_sheet_payload(content, existing_names)

    # ---- Step 4: 最终间距校验（兜底：确保任意两张表之间至少空 3 行） ----
    _enforce_min_gap_between_tables(payload, min_gap_rows=BLOCK_GAP_ROWS)

    # ---- Step 5: 用 COM 写入 ----
    _write_via_com(abs_out, payload, report_mode=report_mode)

    # ---- 输出统计日志 ----
    st = payload.stats or {}
    print(f"[成功] 内容已写入 Excel 新 sheet '{payload.sheet_name}'")
    print(f"[信息] 共 {st.get('total_rows', 0)} 行, {st.get('para_count', 0)} 个段落, {st.get('table_count', 0)} 个表格")
    print(f"[信息] 共识别 {st.get('main_seq_count', 0)} 个主科目标题并已编号")
    print(f"[信息] 共识别 {st.get('total_sub_blocks', 0)} 个主科目内部子块")
    print(f"[信息] 输出文件: {output_path}")


# ============================ 主流程 ============================
def _prepare_word_path(word_file: str):
    ext = Path(word_file).suffix.lower()
    if ext == ".doc":
        sibling_docx = _converted_path_in_source_dir(word_file, ".docx")
        if _should_reuse_converted_file(word_file, sibling_docx):
            return sibling_docx, False
        print("[信息] 检测到 .doc 格式，正在转换为 .docx ...")
        return convert_doc_to_docx(word_file), False
    if ext == ".docx":
        print("[信息] 检测到 .docx 格式，直接处理。")
        return word_file, False
    print(f"[错误] 不支持的 Word 文件格式: {ext}")
    sys.exit(1)


def _prepare_excel_path(excel_file: str):
    ext = Path(excel_file).suffix.lower()
    if ext == ".xls":
        sibling_xlsx = _converted_path_in_source_dir(excel_file, ".xlsx")
        if _should_reuse_converted_file(excel_file, sibling_xlsx):
            return sibling_xlsx, False
        print("[信息] 检测到 .xls 格式，正在转换为 .xlsx ...")
        return convert_xls_to_xlsx(excel_file), False
    if ext == ".xlsx":
        print("[信息] 检测到 .xlsx 格式，直接处理。")
        return excel_file, False
    print(f"[错误] 不支持的 Excel 文件格式: {ext}")
    sys.exit(1)


def _resolve_output_path(excel_file: str, output_file: str) -> str:
    if output_file:
        return output_file
    excel_dir = os.path.dirname(os.path.abspath(excel_file))
    excel_stem = Path(excel_file).stem
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = f"{excel_stem}_含附注_{timestamp}"
    out_path = os.path.join(excel_dir, f"{base_name}.xlsx")
    seq = 1
    while os.path.exists(out_path):
        out_path = os.path.join(excel_dir, f"{base_name}_{seq:02d}.xlsx")
        seq += 1
    return out_path


def _cleanup_temp_file(path: str, is_temp: bool):
    if not is_temp:
        return
    if os.path.exists(path):
        try:
            os.remove(path)
            os.rmdir(os.path.dirname(path))
        except Exception:
            pass


def _get_base_dir() -> str:
    """获取脚本所在目录（兼容 py / pyinstaller 打包）。"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def auto_detect_files(base_dir: str) -> tuple[str, str]:
    """在 base_dir 中按关键词自动识别唯一的"财务报表附注"Word 文件和"财务报表"Excel 文件。"""
    import inspect

    # A. 来源信息
    print("[硬日志] auto_detect_files 来源文件: " + str(inspect.getsourcefile(auto_detect_files) or __file__))
    print(f"[硬日志] auto_detect_files 起始行号: {auto_detect_files.__code__.co_firstlineno}")

    scan_dir = os.path.abspath(base_dir)
    exists = os.path.exists(scan_dir)
    is_dir = os.path.isdir(scan_dir)
    # B. 目录有效性
    print(f"[硬日志] 扫描目录: {scan_dir}")
    print(f"[硬日志] 扫描目录 exists={exists}, is_dir={is_dir}")
    if not exists or not is_dir:
        print("[错误] 扫描目录不存在或不是目录，无法继续自动识别。")
        sys.exit(1)

    def _list_entries(path: str) -> list[dict]:
        names = sorted(os.listdir(path))
        entries = []
        for name in names:
            full_path = os.path.join(path, name)
            entries.append(
                {
                    "name": name,
                    "full_path": full_path,
                    "is_file": os.path.isfile(full_path),
                    "is_dir": os.path.isdir(full_path),
                    "suffix": os.path.splitext(name)[1].lower(),
                }
            )
        return entries

    entries = _list_entries(scan_dir)
    # C. 扫描目录全部条目
    print("[硬日志] 扫描目录全部条目（文件+文件夹）：")
    if entries:
        for entry in entries:
            print(
                f"       - 名称={entry['name']} | is_file={entry['is_file']} | "
                f"is_dir={entry['is_dir']} | suffix={entry['suffix']}"
            )
    else:
        print("       - (空目录)")

    def _normalize_name_for_match(fname: str) -> str:
        name = str(fname or "")
        stem = os.path.splitext(name)[0]
        stem = stem.replace(" ", "").replace("　", "")
        # 兼容序号前缀（4、 3. 3． (3) （3） 一、等）
        stem = re.sub(
            r"^[（(【\[]?\s*(?:\d+|[一二三四五六七八九十]+)\s*[）)】\]]?\s*[、,，\.．:：\-—_]*\s*",
            "",
            stem,
        )
        return stem

    def _collect_file_names(current_entries: list[dict]) -> list[str]:
        return [e["name"] for e in current_entries if e["is_file"]]

    all_files = _collect_file_names(entries)
    detected_word_files = [
        f for f in all_files
        if (not f.startswith("~$")) and os.path.splitext(f)[1].lower() in (".doc", ".docx")
    ]
    # D. 先打印识别为 .doc/.docx 的条目
    print("[硬日志] 识别为 .doc/.docx 的条目：")
    if detected_word_files:
        for fname in detected_word_files:
            print(f"       - {fname}")
    else:
        print("       - (无)")

    # 若首层未识别到 Word，同时存在唯一下一层子目录且其中包含 Word/Excel，明确提示并切换目录重扫
    if not detected_word_files:
        child_dirs = [e for e in entries if e["is_dir"]]
        child_hits = []
        for child in child_dirs:
            child_entries = _list_entries(child["full_path"])
            child_files = _collect_file_names(child_entries)
            child_word = [
                f for f in child_files
                if (not f.startswith("~$")) and os.path.splitext(f)[1].lower() in (".doc", ".docx")
            ]
            child_excel = [
                f for f in child_files
                if (not f.startswith("~$")) and os.path.splitext(f)[1].lower() in (".xls", ".xlsx", ".xlsm")
            ]
            if child_word or child_excel:
                child_hits.append((child, child_word, child_excel))

        if len(child_hits) == 1 and child_hits[0][1] and child_hits[0][2]:
            child, child_word, child_excel = child_hits[0]
            print("[硬日志] 首层目录未识别到 Word，但发现唯一下一层子目录含 Word/Excel。")
            print(f"[硬日志] 自动切换扫描目录到: {child['full_path']}")
            print("[硬日志] 该子目录内 Word 文件：")
            for f in child_word:
                print(f"       - {f}")
            print("[硬日志] 该子目录内 Excel 文件：")
            for f in child_excel:
                print(f"       - {f}")

            scan_dir = child["full_path"]
            entries = _list_entries(scan_dir)
            all_files = _collect_file_names(entries)
            detected_word_files = [
                f for f in all_files
                if (not f.startswith("~$")) and os.path.splitext(f)[1].lower() in (".doc", ".docx")
            ]

            print(f"[硬日志] 切换后扫描目录: {scan_dir}")
            print("[硬日志] 切换后目录全部条目（文件+文件夹）：")
            if entries:
                for entry in entries:
                    print(
                        f"       - 名称={entry['name']} | is_file={entry['is_file']} | "
                        f"is_dir={entry['is_dir']} | suffix={entry['suffix']}"
                    )
            else:
                print("       - (空目录)")
            print("[硬日志] 切换后识别为 .doc/.docx 的条目：")
            if detected_word_files:
                for fname in detected_word_files:
                    print(f"       - {fname}")
            else:
                print("       - (无)")
        elif child_hits:
            print("[硬日志] 首层目录未识别到 Word，检测到下一层存在含 Word/Excel 的子目录，但不唯一或不完整：")
            for child, child_word, child_excel in child_hits:
                print(
                    f"       - 子目录={child['name']} | Word数={len(child_word)} | Excel数={len(child_excel)}"
                )
        else:
            print("[硬日志] 首层目录未识别到 Word，且下一层子目录也未发现可用 Word/Excel。")

    # ---- Word: 文件名须含 "财务报表附注" 或 "报表附注"（标准化后包含匹配）----
    _WORD_KEYWORDS = ("财务报表附注", "报表附注")
    _WORD_KEYWORDS_NORM = tuple(_normalize_name_for_match(kw) for kw in _WORD_KEYWORDS)
    word_scan_debug = []
    word_candidates = []
    for fname in detected_word_files:
        norm_name = _normalize_name_for_match(fname)
        word_scan_debug.append((fname, norm_name))
        if any(kw in norm_name for kw in _WORD_KEYWORDS_NORM):
            word_candidates.append(fname)

    # E. 标准化文件名
    print("[硬日志] Word 标准化文件名：")
    if word_scan_debug:
        for raw_name, norm_name in word_scan_debug:
            print(f"       - {raw_name} -> {norm_name}")
    else:
        print("       - (无)")

    # F. 附注候选文件
    print("[硬日志] Word 附注候选文件：")
    if word_candidates:
        for f in word_candidates:
            print(f"       - {f}")
    else:
        print("       - (无)")

    # ---- Excel: 文件名须含 "财务报表"，且排除产物/复核记录 ----
    _EXCEL_KEYWORD = "财务报表"
    _EXCEL_EXCLUDE = ("_含附注", "复核记录", "提取结果")
    excel_candidates = []
    for fname in all_files:
        if fname.startswith('~$'):  # Office 临时文件
            continue
        lower = fname.lower()
        if not lower.endswith(('.xls', '.xlsx', '.xlsm')):
            continue
        if _EXCEL_KEYWORD not in fname:
            continue
        if any(ex in fname for ex in _EXCEL_EXCLUDE):
            continue
        excel_candidates.append(fname)

    # ---- Word 文件校验 ----
    if len(word_candidates) == 0:
        print("[错误] 当前目录中未找到「财务报表附注」Word 文件（.doc / .docx）！")
        print(f"       目录: {base_dir}")
        print("       提示: 文件名中须包含「财务报表附注」或「报表附注」关键词。")
        sys.exit(1)
    if len(word_candidates) > 1:
        print("[错误] 当前目录中找到多个「财务报表附注」Word 文件，无法自动选择：")
        for f in word_candidates:
            print(f"       - {f}")
        print("       请只保留一个后重新运行。")
        sys.exit(1)

    # ---- Excel 文件校验 ----
    if len(excel_candidates) == 0:
        print("[错误] 当前目录中未找到「财务报表」Excel 文件（.xls / .xlsx）！")
        print(f"       目录: {base_dir}")
        print("       提示: 文件名中须包含「财务报表」关键词，且不含「_含附注」「复核记录」「提取结果」。")
        sys.exit(1)
    if len(excel_candidates) > 1:
        print("[错误] 当前目录中找到多个「财务报表」Excel 文件，无法自动选择：")
        for f in excel_candidates:
            print(f"       - {f}")
        print("       请只保留一个后重新运行。")
        sys.exit(1)

    word_path = os.path.abspath(os.path.join(scan_dir, word_candidates[0]))
    excel_path = os.path.abspath(os.path.join(scan_dir, excel_candidates[0]))
    return word_path, excel_path


def main():
    print("=" * 60)
    print("  财务报表附注提取工具（自动识别版 · COM 安全写入）")
    print("  提取章节：财务报表重要项目的说明")
    print("=" * 60)

    base_dir = _get_base_dir()
    print(f"[信息] 工作目录: {base_dir}")

    try:
        word_file, excel_file = auto_detect_files(base_dir)
    except SystemExit:
        raise
    except Exception as exc:
        print(f"[错误] 自动识别文件失败: {exc}")
        sys.exit(1)

    print(f"[信息] Word 文件: {word_file}")
    print(f"[信息] Excel 文件: {excel_file}")

    try:
        docx_path, temp_docx = _prepare_word_path(word_file)
    except SystemExit:
        raise
    except Exception as exc:
        print(f"[错误] 处理 Word 文件时失败: {exc}")
        sys.exit(1)

    try:
        xlsx_path, temp_xlsx = _prepare_excel_path(excel_file)
    except SystemExit:
        raise
    except Exception as exc:
        print(f"[错误] 处理 Excel 文件时失败: {exc}")
        sys.exit(1)

    out_path = _resolve_output_path(excel_file, "")
    print(f"[信息] 输出文件: {out_path}")

    print("\n[信息] 正在从 Word 中提取目标章节...")
    try:
        content, chapter_mode = extract_chapter_from_docx(docx_path)
        if chapter_mode == "consolidated":
            parent_content, _ = extract_chapter_from_docx(
                docx_path,
                target_heading_keywords=(TARGET_KEYWORD_PARENT_COMPANY,),
                forced_report_mode="single",
            )
            if parent_content:
                for parent_item in parent_content:
                    parent_item["report_mode"] = "single"
                    parent_item["source_scope"] = "parent_company"
                for parent_item in parent_content:
                    if parent_item.get("type") == "paragraph" and _is_main_title(parent_item):
                        parent_item["reset_main_seq"] = True
                        break
                content.extend(parent_content)
                print(f"[信息] 已附加母公司章节: {TARGET_KEYWORD_PARENT_COMPANY}")
    except Exception as exc:
        print(f"[错误] 从 Word 提取内容时失败: {exc}")
        sys.exit(1)

    if content:
        para_count = sum(1 for it in content if it.get("type") == "paragraph")
        table_count = sum(1 for it in content if it.get("type") == "table")
        print(f"[信息] 提取完成: {para_count} 个段落, {table_count} 个表格")
        print(f"[信息] 本次章节模式: {chapter_mode}")
    else:
        print("[警告] 未在 Word 中找到包含「财务报表重要项目的说明」的章节标题！")

    print("\n[信息] 正在写入 Excel ...")
    try:
        write_content_to_excel(xlsx_path, content, out_path, report_mode=chapter_mode)
    except PermissionError:
        print(f"[错误] 无法保存 Excel 文件，请关闭占用该文件的程序后重试: {out_path}")
        sys.exit(1)
    except Exception as exc:
        print(f"[错误] 写入 Excel 时失败: {exc}")
        sys.exit(1)

    _cleanup_temp_file(docx_path, temp_docx)
    _cleanup_temp_file(xlsx_path, temp_xlsx)

    print("\n" + "=" * 60)
    print("  处理完成！")
    print("=" * 60)


if __name__ == "__main__":
    main()
