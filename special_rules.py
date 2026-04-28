# -*- coding: utf-8 -*-
"""Special subject/business rules plus cashflow right-side result rules."""

from __future__ import annotations

from legacy_bridge import legacy as _legacy


resolve_special_statement_subject = _legacy.resolve_special_statement_subject
extract_net_balance_values = _legacy.extract_net_balance_values
match_cashflow_net_operating = _legacy.match_cashflow_net_operating
match_revenue_cost_combined_table = _legacy.match_revenue_cost_combined_table
match_profit_detail_rows = _legacy.match_profit_detail_rows
match_parent_company_oci_total = _legacy.match_parent_company_oci_total
build_retained_earnings_special_results = _legacy.build_retained_earnings_special_results
write_retained_earnings_results_on_right = _legacy.write_retained_earnings_results_on_right


def _normalize_subject(text: str = "") -> str:
    return _legacy.normalize_subject_name(text or "")


def _sheet_role(sheet_name: str) -> str:
    return _legacy._sheet_role(sheet_name)


def _is_consolidated_sheet(sheet_name: str) -> bool:
    checker = getattr(_legacy, "_is_consolidated_sheet_name", None)
    if callable(checker):
        try:
            return bool(checker(sheet_name))
        except Exception:
            pass
    return _normalize_subject("合并") in _normalize_subject(sheet_name)


_CASHFLOW_TITLE_NORM = _normalize_subject("现金流量表")
_CONSOLIDATED_TAG_NORM = _normalize_subject("合并")


def _cashflow_block_kind(target: dict) -> str:
    table_title_norm = target.get("table_title_norm", "")
    if not table_title_norm:
        table_title_norm = _normalize_subject(target.get("table_title_raw", ""))
    title_norm = _normalize_subject(table_title_norm)
    if not title_norm:
        return ""
    if _CASHFLOW_TITLE_NORM not in title_norm:
        return ""
    if _CONSOLIDATED_TAG_NORM in title_norm:
        return "consolidated"
    return "single"


def is_cashflow_statement_block(target: dict) -> bool:
    return bool(_cashflow_block_kind(target))


def is_consolidated_cashflow_block(target: dict) -> bool:
    return _cashflow_block_kind(target) == "consolidated"


_PROFIT_SHEET_ROLE = "利润表"
_CASHFLOW_SHEET_ROLE = "现金流量表"

_CASHFLOW_PROFIT_MAPPINGS = (
    {
        "review_aliases": ("净利润",),
        "statement_subject": "净利润",
        "sheet_role": _PROFIT_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_minus_statement",
    },
    {
        "review_aliases": ("信用资产减值损失", "信用减值损失"),
        "statement_subject": "信用减值损失",
        "sheet_role": _PROFIT_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_plus_statement",
    },
    {
        "review_aliases": (
            "公允价值变动收益",
            "公允价值变动损失",
            "公允价值变动损失（收益以“-”号填列）",
            "公允价值变动收益（损失以“-”号填列）",
        ),
        "statement_subject": "公允价值变动收益",
        "sheet_role": _PROFIT_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_plus_statement",
    },
    {
        "review_aliases": (
            "资产减值损失",
            "资产减值损失（损失以“-”号填列）",
        ),
        "statement_subject": "资产减值损失",
        "sheet_role": _PROFIT_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_plus_statement",
    },
    {
        "review_aliases": (
            "投资损失",
            "投资损失（收益以“-”号填列）",
        ),
        "statement_subject": "投资收益",
        "sheet_role": _PROFIT_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_plus_statement",
    },
    {
        "review_aliases": (
            "资产处置收益",
            "处置固定资产、无形资产和其他长期资产的损失（收益以“-”号填列）",
        ),
        "statement_subject": "资产处置收益",
        "sheet_role": _PROFIT_SHEET_ROLE,
        "invert_statement": True,
    },
)

_CASHFLOW_SHEET_MAPPINGS = (
    {
        "review_aliases": ("现金的年末余额",),
        "statement_subject": "期末现金及现金等价物余额",
        "sheet_role": _CASHFLOW_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_minus_statement",
    },
    {
        "review_aliases": ("减：现金的年初余额", "现金的年初余额"),
        "statement_subject": "期初现金及现金等价物余额",
        "sheet_role": _CASHFLOW_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_minus_statement",
    },
    {
        "review_aliases": ("现金及现金等价物净增加额",),
        "statement_subject": "现金及现金等价物净增加额",
        "sheet_role": _CASHFLOW_SHEET_ROLE,
        "invert_statement": False,
        "formula_pattern": "review_minus_statement",
    },
)


def _build_sheet_pos(statement_data: dict) -> dict:
    sheet_order = (statement_data or {}).get("sheet_order", [])
    return {name: idx for idx, name in enumerate(sheet_order)}


def _iter_cashflow_review_rows(table_block: dict) -> list[dict]:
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
        label_raw = _legacy._to_text(ws.Cells(r, start_col).Value)
        label_norm = _normalize_subject(label_raw)
        if not label_norm:
            continue
        if _legacy.is_total_like_subject(label_raw):
            continue

        rows.append(
            {
                "row": r,
                "label_raw": label_raw,
                "label_norm": label_norm,
                "end_col": end_col_idx,
                "begin_col": begin_col_idx,
                "end_cell": _legacy._a1(r, end_col_idx) if end_col_idx else "",
                "begin_cell": _legacy._a1(r, begin_col_idx) if begin_col_idx else "",
            }
        )
    return rows


def _pick_review_row(review_rows: list[dict], aliases: tuple[str, ...]) -> dict:
    alias_norms = [_normalize_subject(x) for x in aliases if x]
    if not alias_norms:
        return {}

    for row in review_rows:
        row_norm = row.get("label_norm", "")
        if row_norm in alias_norms:
            return row

    for row in review_rows:
        row_norm = row.get("label_norm", "")
        if not row_norm:
            continue
        if any((a in row_norm) or (row_norm in a) for a in alias_norms):
            return row

    return {}


def _pick_statement_row(
    subject_index: dict,
    statement_subject: str,
    expected_sheet_role: str,
    sheet_pos: dict,
    prefer_consolidated: bool,
) -> dict:
    subject_norm = _normalize_subject(statement_subject)
    candidates = subject_index.get(subject_norm, [])
    if not candidates:
        return {}

    def _rank(item: dict):
        sheet_name = item.get("sheet_name", "")
        role = _sheet_role(sheet_name)
        is_cons = _is_consolidated_sheet(sheet_name)
        if prefer_consolidated:
            cons_rank = 0 if is_cons else 1
        else:
            cons_rank = 0 if not is_cons else 1
        return (
            0 if role == expected_sheet_role else 1,
            cons_rank,
            sheet_pos.get(sheet_name, 999),
            int(item.get("row", 999999)),
        )

    return sorted(candidates, key=_rank)[0]


def _build_formula_item(
    review_row: dict,
    statement_row: dict,
    period: str,
    invert_statement: bool,
    formula_pattern: str = "",
) -> dict:
    col_key = f"{period}_col"
    cell_key = f"{period}_cell"

    review_col = int(review_row.get(col_key, 0) or 0)
    review_row_num = int(review_row.get("row", 0) or 0)
    review_cell = review_row.get(cell_key, "")
    statement_cell = statement_row.get(cell_key, "")
    statement_sheet = statement_row.get("sheet_name", "")

    if review_col <= 0 or review_row_num <= 0 or not statement_cell or not statement_sheet:
        return {}

    if not review_cell:
        review_cell = _legacy._a1(review_row_num, review_col)

    sheet_ref = _legacy._sheet_ref_for_formula(statement_sheet)
    if formula_pattern == "review_minus_statement":
        direct_formula = f"={review_cell}-{sheet_ref}{statement_cell}"
    elif formula_pattern == "review_plus_statement":
        direct_formula = f"={review_cell}+{sheet_ref}{statement_cell}"
    else:
        direct_formula = f"=-{sheet_ref}{statement_cell}" if invert_statement else f"={sheet_ref}{statement_cell}"

    return {
        "period": period,
        "review_row": review_row_num,
        "review_col": review_col,
        "review_cell": review_cell,
        "statement_cell": statement_cell,
        "direct_formula": direct_formula,
    }


def _build_match_for_mapping(
    target: dict,
    review_rows: list[dict],
    subject_index: dict,
    mapping: dict,
    sheet_pos: dict,
    prefer_consolidated: bool,
) -> dict:
    review_row = _pick_review_row(review_rows, mapping.get("review_aliases", ()))
    if not review_row:
        return {}

    statement_row = _pick_statement_row(
        subject_index,
        statement_subject=mapping.get("statement_subject", ""),
        expected_sheet_role=mapping.get("sheet_role", ""),
        sheet_pos=sheet_pos,
        prefer_consolidated=prefer_consolidated,
    )
    if not statement_row:
        return {}

    invert_statement = bool(mapping.get("invert_statement", False))
    formula_pattern = str(mapping.get("formula_pattern", "") or "")
    formula_items = []
    for period in ("end", "begin"):
        formula_item = _build_formula_item(
            review_row=review_row,
            statement_row=statement_row,
            period=period,
            invert_statement=invert_statement,
            formula_pattern=formula_pattern,
        )
        if formula_item:
            formula_items.append(formula_item)

    if not formula_items:
        return {}

    return {
        "table_block": target.get("table_block", {}),
        "table_title_raw": target.get("table_title_raw", ""),
        "statement_sheet": statement_row.get("sheet_name", ""),
        "formula_items": formula_items,
        "result_mode": "right_result",
        "special_rule": "cashflow_right_result",
    }


def build_cashflow_right_result_special_results(
    target: dict,
    statement_data: dict,
    sheet_pos: dict | None = None,
) -> list[dict]:
    """Build right-side formulas for cashflow/consolidated cashflow blocks.

    This mode does not require review values to be pre-filled or pre-equal.
    """
    block_kind = _cashflow_block_kind(target)
    if not block_kind:
        return []

    table_block = target.get("table_block", {})
    review_rows = _iter_cashflow_review_rows(table_block)
    if not review_rows:
        return []

    subject_index = (statement_data or {}).get("subject_index", {})
    if not subject_index:
        return []

    prefer_consolidated = block_kind == "consolidated"
    sheet_pos = sheet_pos or _build_sheet_pos(statement_data)
    mappings = _CASHFLOW_PROFIT_MAPPINGS + _CASHFLOW_SHEET_MAPPINGS

    matches = []
    for mapping in mappings:
        matched = _build_match_for_mapping(
            target=target,
            review_rows=review_rows,
            subject_index=subject_index,
            mapping=mapping,
            sheet_pos=sheet_pos,
            prefer_consolidated=prefer_consolidated,
        )
        if matched:
            matches.append(matched)

    return matches


__all__ = [
    "resolve_special_statement_subject",
    "extract_net_balance_values",
    "match_cashflow_net_operating",
    "match_revenue_cost_combined_table",
    "match_profit_detail_rows",
    "match_parent_company_oci_total",
    "build_retained_earnings_special_results",
    "write_retained_earnings_results_on_right",
    "is_cashflow_statement_block",
    "is_consolidated_cashflow_block",
    "build_cashflow_right_result_special_results",
]
