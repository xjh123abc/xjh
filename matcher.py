# -*- coding: utf-8 -*-
"""Matching layer facade with cashflow right-side-result special rules."""

from __future__ import annotations

from legacy_bridge import legacy as _legacy
from models import MatchResult, match_result_from_dict
from special_rules import (
    build_cashflow_right_result_special_results,
    is_cashflow_statement_block,
)


_ORIGINAL_LEGACY_MATCHER = _legacy.match_review_targets_with_statements


def _build_sheet_pos(statement_data: dict) -> dict:
    sheet_order = (statement_data or {}).get("sheet_order", [])
    return {name: idx for idx, name in enumerate(sheet_order)}


def _formula_item_key(formula_item: dict) -> tuple:
    return (
        formula_item.get("period", ""),
        int(formula_item.get("review_row", 0) or 0),
        int(formula_item.get("review_col", 0) or 0),
    )


def _dedupe_legacy_results(special_results: list[dict], legacy_results: list[dict]) -> list[dict]:
    occupied_keys = set()
    for result in special_results:
        for formula_item in result.get("formula_items", []):
            occupied_keys.add(_formula_item_key(formula_item))

    if not occupied_keys:
        return legacy_results

    filtered = []
    for result in legacy_results:
        formula_items = []
        for formula_item in result.get("formula_items", []):
            if _formula_item_key(formula_item) in occupied_keys:
                continue
            formula_items.append(formula_item)
        if not formula_items:
            continue
        copied = dict(result)
        copied["formula_items"] = formula_items
        filtered.append(copied)
    return filtered


def match_review_targets_special_rules(review_targets, statement_data):
    """Special entry: right-side formulas for cashflow blocks."""
    sheet_pos = _build_sheet_pos(statement_data)
    special_results = []

    for target in review_targets or []:
        if not is_cashflow_statement_block(target):
            continue
        target_results = build_cashflow_right_result_special_results(
            target,
            statement_data,
            sheet_pos=sheet_pos,
        )
        if target_results:
            special_results.extend(target_results)

    return special_results


def match_review_targets_normal_rules(review_targets, statement_data):
    """Normal-rules entry (legacy matcher)."""
    return _ORIGINAL_LEGACY_MATCHER(review_targets, statement_data)


def match_review_targets_with_statements(review_targets, statement_data):
    """Compatibility API with cashflow-special priority."""
    special_results = match_review_targets_special_rules(review_targets, statement_data)
    legacy_results = _ORIGINAL_LEGACY_MATCHER(review_targets, statement_data)
    legacy_results = _dedupe_legacy_results(special_results, legacy_results)
    return special_results + legacy_results


def match_review_targets_with_statements_dc(review_targets, statement_data) -> list[MatchResult]:
    """Typed adapter; behavior preserved with special-rule extension."""
    return [match_result_from_dict(x) for x in match_review_targets_with_statements(review_targets, statement_data)]


if not getattr(_legacy, "_codex_cashflow_right_result_matcher_patched", False):
    _legacy.match_review_targets_with_statements = match_review_targets_with_statements
    _legacy._codex_cashflow_right_result_matcher_patched = True


__all__ = [
    "MatchResult",
    "match_review_targets_special_rules",
    "match_review_targets_normal_rules",
    "match_review_targets_with_statements",
    "match_review_targets_with_statements_dc",
]