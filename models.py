# -*- coding: utf-8 -*-
"""Core data structures (safe typed layer).

This module adds dataclass structures without changing existing dict-based runtime behavior.
"""

from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class StatementRow:
    sheet_name: str = ""
    row: int = 0
    subject_raw: str = ""
    subject_norm: str = ""
    end_value: object = None
    begin_value: object = None
    end_col: int = 0
    begin_col: int = 0
    end_cell: str = ""
    begin_cell: str = ""


@dataclass
class TableBlock:
    block_idx: int = 0
    table_title_raw: str = ""
    table_title_norm: str = ""
    main_title_norm: str = ""
    report_mode: str = ""
    source_scope: str = ""
    header_row: int = 0
    data_start_row: int = 0
    table_end_row: int = 0
    start_col: int = 0
    end_col: int = 0
    end_col_idx: int = 0
    begin_col_idx: int = 0
    next_table_start_row: int = 0
    ws: object = None


@dataclass
class FormulaItem:
    period: str = ""
    review_row: int = 0
    review_col: int = 0
    review_cell: str = ""
    statement_cell: str = ""
    formula: str = ""


@dataclass
class MatchResult:
    table_block: dict = field(default_factory=dict)
    table_title_raw: str = ""
    statement_sheet: str = ""
    formula_items: list[dict] = field(default_factory=list)


def statement_row_from_dict(data: dict) -> StatementRow:
    return StatementRow(
        sheet_name=str(data.get("sheet_name", "") or ""),
        row=int(data.get("row", 0) or 0),
        subject_raw=str(data.get("subject_raw", "") or ""),
        subject_norm=str(data.get("subject_norm", "") or ""),
        end_value=data.get("end_value"),
        begin_value=data.get("begin_value"),
        end_col=int(data.get("end_col", 0) or 0),
        begin_col=int(data.get("begin_col", 0) or 0),
        end_cell=str(data.get("end_cell", "") or ""),
        begin_cell=str(data.get("begin_cell", "") or ""),
    )


def statement_row_to_dict(data: StatementRow) -> dict:
    return {
        "sheet_name": data.sheet_name,
        "row": data.row,
        "subject_raw": data.subject_raw,
        "subject_norm": data.subject_norm,
        "end_value": data.end_value,
        "begin_value": data.begin_value,
        "end_col": data.end_col,
        "begin_col": data.begin_col,
        "end_cell": data.end_cell,
        "begin_cell": data.begin_cell,
    }


def table_block_from_dict(data: dict) -> TableBlock:
    return TableBlock(
        block_idx=int(data.get("block_idx", 0) or 0),
        table_title_raw=str(data.get("table_title_raw", "") or ""),
        table_title_norm=str(data.get("table_title_norm", "") or ""),
        main_title_norm=str(data.get("main_title_norm", "") or ""),
        report_mode=str(data.get("report_mode", "") or ""),
        source_scope=str(data.get("source_scope", "") or ""),
        header_row=int(data.get("header_row", 0) or 0),
        data_start_row=int(data.get("data_start_row", 0) or 0),
        table_end_row=int(data.get("table_end_row", 0) or 0),
        start_col=int(data.get("start_col", 0) or 0),
        end_col=int(data.get("end_col", 0) or 0),
        end_col_idx=int(data.get("end_col_idx", 0) or 0),
        begin_col_idx=int(data.get("begin_col_idx", 0) or 0),
        next_table_start_row=int(data.get("next_table_start_row", 0) or 0),
        ws=data.get("ws"),
    )


def table_block_to_dict(data: TableBlock) -> dict:
    return {
        "block_idx": data.block_idx,
        "table_title_raw": data.table_title_raw,
        "table_title_norm": data.table_title_norm,
        "main_title_norm": data.main_title_norm,
        "report_mode": data.report_mode,
        "source_scope": data.source_scope,
        "header_row": data.header_row,
        "data_start_row": data.data_start_row,
        "table_end_row": data.table_end_row,
        "start_col": data.start_col,
        "end_col": data.end_col,
        "end_col_idx": data.end_col_idx,
        "begin_col_idx": data.begin_col_idx,
        "next_table_start_row": data.next_table_start_row,
        "ws": data.ws,
    }


def formula_item_from_dict(data: dict) -> FormulaItem:
    return FormulaItem(
        period=str(data.get("period", "") or ""),
        review_row=int(data.get("review_row", 0) or 0),
        review_col=int(data.get("review_col", 0) or 0),
        review_cell=str(data.get("review_cell", "") or ""),
        statement_cell=str(data.get("statement_cell", "") or ""),
        formula=str(data.get("formula", "") or ""),
    )


def formula_item_to_dict(data: FormulaItem) -> dict:
    return {
        "period": data.period,
        "review_row": data.review_row,
        "review_col": data.review_col,
        "review_cell": data.review_cell,
        "statement_cell": data.statement_cell,
        "formula": data.formula,
    }


def match_result_from_dict(data: dict) -> MatchResult:
    return MatchResult(
        table_block=data.get("table_block", {}) or {},
        table_title_raw=str(data.get("table_title_raw", "") or ""),
        statement_sheet=str(data.get("statement_sheet", "") or ""),
        formula_items=list(data.get("formula_items", []) or []),
    )


def match_result_to_dict(data: MatchResult) -> dict:
    return {
        "table_block": data.table_block,
        "table_title_raw": data.table_title_raw,
        "statement_sheet": data.statement_sheet,
        "formula_items": data.formula_items,
    }


__all__ = [
    "StatementRow",
    "TableBlock",
    "FormulaItem",
    "MatchResult",
    "statement_row_from_dict",
    "statement_row_to_dict",
    "table_block_from_dict",
    "table_block_to_dict",
    "formula_item_from_dict",
    "formula_item_to_dict",
    "match_result_from_dict",
    "match_result_to_dict",
]

