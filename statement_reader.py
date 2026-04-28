# -*- coding: utf-8 -*-
"""Statement reader facade."""

from __future__ import annotations

from legacy_bridge import legacy as _legacy
from models import StatementRow, statement_row_from_dict


detect_statement_columns = _legacy.detect_statement_columns
extract_statement_rows_from_sheet = _legacy.extract_statement_rows_from_sheet
collect_statement_subjects = _legacy.collect_statement_subjects
_find_sheet_by_target_name = _legacy._find_sheet_by_target_name
_statement_sheet_targets_for_mode = _legacy._statement_sheet_targets_for_mode


def extract_statement_rows_from_sheet_dc(ws, sheet_name: str) -> list[StatementRow]:
    """Typed adapter; legacy dict behavior unchanged."""
    return [statement_row_from_dict(x) for x in extract_statement_rows_from_sheet(ws, sheet_name)]


__all__ = [
    "StatementRow",
    "detect_statement_columns",
    "extract_statement_rows_from_sheet",
    "extract_statement_rows_from_sheet_dc",
    "collect_statement_subjects",
    "_find_sheet_by_target_name",
    "_statement_sheet_targets_for_mode",
]
